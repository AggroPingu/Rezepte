// OneDrive-Anbindung über Microsoft Graph (Anmeldung mit privatem Microsoft-Konto, PKCE).
// Es werden keine fremden Bibliotheken verwendet.

const AUTH = "https://login.microsoftonline.com/consumers/oauth2/v2.0";
const GRAPH = "https://graph.microsoft.com/v1.0";
const SCOPES = "Files.ReadWrite User.Read offline_access";
const LS = "rezepte-onedrive";

function load() { try { return JSON.parse(localStorage.getItem(LS) || "{}"); } catch { return {}; } }
function save(cfg) { try { localStorage.setItem(LS, JSON.stringify(cfg)); } catch {} }

export const config = load();
if (!config.folder) config.folder = "Rezepte";
if (config.auto === undefined) config.auto = true;
export function setConfig(patch) { Object.assign(config, patch); save(config); }

export const redirectUri = () => location.origin + location.pathname.replace(/index\.html$/, "");
export const isConfigured = () => !!config.clientId;
export const isConnected = () => !!config.refresh;

const b64url = (buf) => btoa(String.fromCharCode(...new Uint8Array(buf))).replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/, "");
function randomString(n = 64) {
  const a = new Uint8Array(n); crypto.getRandomValues(a);
  return b64url(a).slice(0, n);
}

/** Leitet zur Microsoft-Anmeldung weiter. */
export async function login() {
  const verifier = randomString(64);
  const challenge = b64url(await crypto.subtle.digest("SHA-256", new TextEncoder().encode(verifier)));
  const state = randomString(24);
  setConfig({ verifier, state });
  const p = new URLSearchParams({
    client_id: config.clientId, response_type: "code", redirect_uri: redirectUri(), response_mode: "query",
    scope: SCOPES, code_challenge: challenge, code_challenge_method: "S256", state,
  });
  location.href = `${AUTH}/authorize?${p}`;
}

/** Nach der Rückkehr von Microsoft: Code gegen Token tauschen. Gibt true zurück, wenn eine Anmeldung abgeschlossen wurde. */
export async function handleRedirect() {
  const q = new URLSearchParams(location.search);
  if (!q.has("code") && !q.has("error")) return false;
  const clean = () => history.replaceState(history.state, "", redirectUri() + location.hash);
  if (q.get("error")) { clean(); throw new Error(q.get("error_description") || q.get("error")); }
  if (q.get("state") !== config.state) { clean(); throw new Error("Anmeldung ungültig (state). Bitte nochmals verbinden."); }
  const body = new URLSearchParams({
    client_id: config.clientId, grant_type: "authorization_code", code: q.get("code"),
    redirect_uri: redirectUri(), code_verifier: config.verifier, scope: SCOPES,
  });
  clean();
  await tokenRequest(body);
  setConfig({ verifier: undefined, state: undefined });
  try { const me = await graph("/me?$select=displayName,userPrincipalName"); setConfig({ user: me.displayName || me.userPrincipalName }); } catch {}
  return true;
}

async function tokenRequest(body) {
  const r = await fetch(`${AUTH}/token`, { method: "POST", headers: { "Content-Type": "application/x-www-form-urlencoded" }, body });
  const j = await r.json().catch(() => ({}));
  if (!r.ok) {
    const err = new Error(j.error_description?.split("\r\n")[0] || j.error || "Anmeldung fehlgeschlagen");
    err.code = j.error;
    throw err;
  }
  setConfig({ access: j.access_token, expires: Date.now() + (j.expires_in - 60) * 1000, refresh: j.refresh_token || config.refresh });
}

export class AuthExpired extends Error {}

async function token() {
  if (config.access && config.expires > Date.now()) return config.access;
  if (!config.refresh) throw new AuthExpired("Nicht verbunden");
  try {
    await tokenRequest(new URLSearchParams({ client_id: config.clientId, grant_type: "refresh_token", refresh_token: config.refresh, scope: SCOPES }));
  } catch (e) {
    if (e.code === "invalid_grant" || e.code === "interaction_required") { setConfig({ access: undefined, refresh: undefined }); throw new AuthExpired("Anmeldung abgelaufen"); }
    throw e;
  }
  return config.access;
}

export function logout() { setConfig({ access: undefined, refresh: undefined, expires: undefined, user: undefined }); }

async function graph(path, opts = {}) {
  const r = await fetch(path.startsWith("http") ? path : GRAPH + path, {
    ...opts, headers: { Authorization: `Bearer ${await token()}`, ...(opts.headers || {}) },
  });
  if (r.status === 401) { setConfig({ access: undefined }); throw new AuthExpired("Anmeldung abgelaufen"); }
  if (!r.ok) {
    const j = await r.json().catch(() => ({}));
    const e = new Error(j.error?.message || `OneDrive-Fehler ${r.status}`);
    e.status = r.status;
    throw e;
  }
  return r.status === 204 ? null : r.json();
}

const folderPath = () => config.folder.split("/").map(encodeURIComponent).join("/");

/** Dateien im Rezepte-Ordner: [{name, modified, size, url}] */
export async function listFolder() {
  let next = `/me/drive/root:/${folderPath()}:/children?$top=999`;
  const out = [];
  while (next) {
    const j = await graph(next);
    for (const it of j.value || []) {
      if (!it.file) continue;
      out.push({ name: it.name, modified: it.lastModifiedDateTime, size: it.size, url: it["@microsoft.graph.downloadUrl"] });
    }
    next = j["@odata.nextLink"] || null;
  }
  return out;
}

export async function download(item) {
  const r = await fetch(item.url);
  if (!r.ok) throw new Error(`Download von ${item.name} fehlgeschlagen`);
  return new File([await r.blob()], item.name, { type: r.headers.get("Content-Type") || "" });
}

/** Lädt eine Datei in den Rezepte-Ordner hoch (bestehende Datei wird ersetzt). Gibt lastModifiedDateTime zurück. */
export async function upload(name, blob) {
  const path = `/me/drive/root:/${folderPath()}/${encodeURIComponent(name)}`;
  if (blob.size < 4 * 1024 * 1024) {
    const it = await graph(`${path}:/content`, { method: "PUT", body: blob, headers: { "Content-Type": blob.type || "application/octet-stream" } });
    return it.lastModifiedDateTime;
  }
  const s = await graph(`${path}:/createUploadSession`, {
    method: "POST", headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ item: { "@microsoft.graph.conflictBehavior": "replace" } }),
  });
  const CH = 320 * 1024 * 12;
  let last = null;
  for (let start = 0; start < blob.size; start += CH) {
    const end = Math.min(start + CH, blob.size);
    const r = await fetch(s.uploadUrl, { method: "PUT", body: blob.slice(start, end), headers: { "Content-Range": `bytes ${start}-${end - 1}/${blob.size}` } });
    if (!r.ok && r.status !== 202) throw new Error(`Upload fehlgeschlagen (${r.status})`);
    last = await r.json().catch(() => null);
  }
  return last?.lastModifiedDateTime || new Date().toISOString();
}
