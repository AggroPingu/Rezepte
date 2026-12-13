import { readWorkbook } from "./xlsx.js";
import { importRecipes } from "./importer.js";
import * as db from "./db.js";
import * as od from "./onedrive.js";

const state = {
  recipes: [],
  warnings: [],
  lastImport: null,
  tagGroups: {},      // tag (klein) → Gruppen-Nr. 1..n
  tagIcons: {},       // tag (klein) → Icon (Emoji) aus dem Blatt «Tags»
  groupNames: [],     // Namen der Gruppen in Reihenfolge
  photos: new Map(),  // Rezept-ID → [1, 2, 3 …]
  search: "",
  sel: new Set(),     // gewählte Filter-Tags (klein)
  timers: [],
  favs: new Set(),    // Favoriten (Rezept-IDs)
  onlyFav: false,
  layout: "rows",     // rows | tiles | text | cards
};
const urlCache = new Map();
const originals = new Map(); // frisch aufgenommene Originalfotos, zum Sichern in OneDrive
const app = document.getElementById("app");
const importInput = document.getElementById("importInput");
const photoInput = document.getElementById("photoInput");

// ---------- Hilfsfunktionen ----------

const esc = (s) =>
  String(s ?? "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
const lc = (s) => String(s).toLowerCase();

function fmtAmount(v, unit = "") {
  if (!isFinite(v) || v <= 0) return "";
  if (/^(mg|g|kg|ml|cl|dl|l)$/i.test(unit)) return v.toLocaleString("de-CH", { maximumFractionDigits: v < 100 ? 1 : 0 });
  if (v >= 50) return String(Math.round(v));
  const whole = Math.floor(v), frac = v - whole;
  if (frac < 0.01) return String(whole);
  if (frac > 0.99) return String(whole + 1);
  if (whole < 10) {
    for (const [f, sym] of [[0.25, "¼"], [1 / 3, "⅓"], [0.5, "½"], [2 / 3, "⅔"], [0.75, "¾"]]) {
      if (Math.abs(frac - f) < 0.02) return whole ? `${whole}${sym}` : sym;
    }
  }
  return v.toLocaleString("de-CH", { maximumFractionDigits: v < 10 ? 2 : 1 });
}

const UNIT_SHORT = [[/^(min|minute)/i, "′"], [/^(std|stunde)/i, "h"], [/^sek/i, "″"], [/^tag/i, " Tg."], [/^woche/i, " Wo."], [/^monat/i, " Mt."], [/^n(a|ä)cht/i, " Nacht"]];
/** «30 Min.» → «30′», «1½ Std. köcheln» → «1½h», «7–10 Tage pökeln» → «7–10 Tg.» */
function shortTime(part) {
  part = part.trim();
  if (/^\d+([.,]\d+)?$/.test(part)) return part + "′";
  const m = /([\d½][\d½.,]*(?:\s*[–-]\s*[\d½][\d½.,]*)?)\s*(Minuten|Min\.?|Stunden|Std\.?|Sekunden|Sek\.?|Tagen?|Tage|Wochen?|Monaten?|Monate|Nacht|Nächte)/i.exec(part);
  if (!m) return part;
  const u = UNIT_SHORT.find(([re]) => re.test(m[2]));
  return m[1].replace(/\s+/g, "") + (u ? u[1] : " " + m[2]);
}
function timeHTML(time) {
  if (!time) return "";
  const parts = String(time).split(/\s*\+\s*/).map(shortTime).filter(Boolean);
  if (!parts.length) return "";
  return `<span class="time" title="${esc(time)}">${pic("uhr")}<b>${esc(parts[0])}</b>${parts.length > 1 ? `<sup>+${esc(parts.slice(1).join(" +"))}</sup>` : ""}</span>`;
}
const subHTML = (r) => [r.category ? `<span class="cat">${esc(r.category)}</span>` : "", timeHTML(r.time)].filter(Boolean).join(' <span class="sep">·</span> ');

function matches(r, q) {
  q = q.trim().toLowerCase();
  if (!q) return true;
  const has = (s) => lc(s).includes(q);
  return has(r.title) || has(r.category) || r.tags.some(has) || r.ingredients.some((i) => has(i.name));
}

// ---------- Flaggen ----------

// ---------- Piktogramme (eigene, einheitliche Zeichnungen) ----------
// Name aus der Spalte «Icon» im Blatt «Tags» → Zeichnung. Alte Emojis werden ebenfalls übersetzt.
const PIC_SVG = {
  blaetter: `<path class="f" d="M3.6 8.6c4.3-.6 7.6 1.8 8 6.4-4.3.3-7.3-2-8-6.4z"/><path class="f" d="M20.6 3.4c.6 5.6-2.7 9.8-8 10.4-.1-5.3 3-9.5 8-10.4z"/><path d="M12.2 21c-.3-5.3.4-10 5-14.3M11.7 15.2c-1.3-2.2-3.6-3.8-6-4.6"/>`,
  vegan: `<circle cx="12" cy="12" r="9.6"/><path class="v" d="M7.4 7.6c2.3 2.2 3.6 5.5 4.5 9.4M11.9 17c.7-3 1.7-5.4 3.2-7.2"/><path class="f" d="M14.3 11.2c-.7-3.1 1.2-5 4.3-5.2.2 3.2-1.4 5.1-4.3 5.2z"/><path class="thin" d="M14.6 10.8c.9-1.4 1.9-2.4 3.1-3.3"/>`,
  steak: `<path class="f2" d="M2.6 10.4c.2 4.2 4.2 6.6 9.8 6.4 5.2-.2 9-2.8 9-6.4v2.6c0 3.6-3.8 6.2-9 6.4-5.6.2-9.6-2.2-9.8-6.4z"/><path class="f" d="M2.6 10.4C2.4 7 5.4 4.8 9.6 5.2c2.6.2 4 1.4 6 1.2 3-.4 5.8 1 5.8 4 0 3.6-3.8 6.2-9 6.4-5.6.2-9.6-2.2-9.8-6.4z"/><path class="fat" d="M4.4 11.4c.8 2.4 3.8 3.8 8 3.7 3.9-.1 6.6-1.6 7.3-3.8"/><path class="fat" d="M11.4 9.6c-1.6.6-3.6.8-5.4.4M13.4 10.6c.8 1.2 2.4 1.8 4.4 1.8"/><ellipse class="eye" cx="12.6" cy="9.4" rx="1.5" ry="1.1"/>`,
  fisch: `<path class="f" d="M2.8 12c3-4.8 9.6-5.8 13.6-2.6L21 6.6l-1 5.4 1 5.4-4.6-2.8c-4 3.2-10.6 2.2-13.6-2.6z"/><path d="M10.2 7.4l2.6-1.8 1.6 2.6M11 16.2l1.8 2 1.2-2.2"/><path class="thin" d="M8.6 9.4c.9 1.6.9 3.6 0 5.2M11.4 11c.6.4.6 1.6 0 2M13.6 10.8c.6.5.6 1.9 0 2.4"/><circle cx="6" cy="11.2" r=".8" fill="currentColor" stroke="none"/>`,
  crevette: `<path class="f" d="M5.41 7.85 L5.95 7.10 L6.56 6.42 L7.24 5.81 L7.98 5.28 L8.77 4.84 L9.60 4.49 L10.47 4.24 L11.35 4.09 L12.23 4.03 L13.12 4.08 L13.99 4.22 L14.83 4.46 L15.64 4.79 L16.41 5.20 L17.12 5.70 L17.77 6.26 L18.34 6.90 L18.85 7.59 L19.26 8.32 L19.60 9.10 L19.84 9.91 L19.99 10.73 L20.05 11.56 L20.02 12.39 L19.89 13.20 L19.68 14.00 L19.38 14.76 L19.00 15.48 L18.55 16.14 L18.02 16.76 L17.44 17.30 L16.80 17.78 L16.11 18.18 L15.39 18.49 L14.64 18.73 L13.87 18.88 L13.10 18.94 L12.33 18.92 L11.57 18.81 L10.83 18.62 L11.47 16.20 L11.95 16.26 L12.43 16.27 L12.91 16.23 L13.37 16.13 L13.81 15.99 L14.23 15.80 L14.62 15.56 L14.99 15.28 L15.31 14.97 L15.60 14.63 L15.84 14.26 L16.04 13.87 L16.19 13.46 L16.30 13.04 L16.36 12.62 L16.36 12.20 L16.33 11.78 L16.24 11.37 L16.12 10.98 L15.95 10.61 L15.74 10.27 L15.50 9.95 L15.23 9.66 L14.93 9.41 L14.61 9.20 L14.26 9.03 L13.91 8.89 L13.55 8.80 L13.18 8.75 L12.81 8.74 L12.45 8.78 L12.10 8.85 L11.76 8.96 L11.44 9.10 L11.15 9.28 L10.88 9.49 L10.63 9.72 L10.42 9.98 L10.24 10.26 L10.09 10.55Z"/><path class="f" d="M5.41 7.85 Q4.14 9.57 6.46 11.14 Q8.80 10.76 10.09 10.55Z"/><path class="f" d="M10.83 18.62 L7.55 20.21 L9.75 21.01 L6.95 17.61 L11.47 16.20Z"/><path class="thin" d="M12.33 4.33L12.48 8.47M16.88 5.89L14.75 8.94M19.49 9.76L16.36 10.78M19.26 14.29L16.53 13.35M16.82 17.40L15.28 15.43M13.53 18.62L13.23 16.48M10.17 4.52C9.69 6.53 10.35 7.76 11.57 8.82"/><path class="thin" d="M11.06 9.34L12.12 10.93M12.05 8.86L12.51 10.72M13.46 8.79L13.11 10.67M15.07 9.53L13.84 10.99M16.14 11.05L14.35 11.72M6.02 9.07C5.46 7.14 10.46 2.64 16.46 3.74M6.40 9.74C4.06 9.14 3.86 5.64 5.66 2.94"/><circle cx="7.12" cy="9.56" r=".75" fill="currentColor" stroke="none"/>`,
  blitz: `<path class="f" d="M13.6 2.6L5.4 13.4h5.8l-1.6 8 8.2-10.8h-5.8z"/>`,
  glas: `<path class="f" d="M7 8.4h10c.9 0 1.6.7 1.6 1.6v8.6c0 1.6-1.3 2.9-2.9 2.9H8.3c-1.6 0-2.9-1.3-2.9-2.9V10c0-.9.7-1.6 1.6-1.6z"/>
<path d="M6.4 5.6h11.2v2.8H6.4z"/><path d="M8.2 3.4h7.6v2.2H8.2z"/>
<path class="thin" d="M5.4 12.6c2.2-.9 4.4.9 6.6 0s4.4-.9 6.6 0"/><path class="thin" d="M8.2 10.6v3.2"/>
<path d="M5.6 9.6L4.6 5.2M18.4 9.6l1-4.4"/>`,
  schneeflocke: `<path d="M12 2.8v18.4M4 7.4l16 9.2M4 16.6l16-9.2M9.6 3.8L12 6l2.4-2.2M9.6 20.2L12 18l2.4 2.2M3.2 10.4l3.1-1 -.7-3.1M20.8 13.6l-3.1 1 .7 3.1M3.2 13.6l3.1 1-.7 3.1M20.8 10.4l-3.1-1 .7-3.1"/>`,
  uhr: `<circle cx="12" cy="13.6" r="7.6"/><path d="M10.2 2.6h3.6M12 2.6V6M18.2 6.4l.9-.9M5.8 6.4l-.9-.9"/><path class="ticks" d="M12 7.3v1.2M15.2 8.1l-.6 1M17.5 10.4l-1 .6M18.3 13.6h-1.2M17.5 16.8l-1-.6M15.2 19.1l-.6-1M12 19.9v-1.2M8.8 19.1l.6-1M6.5 16.8l1-.6M5.7 13.6h1.2M6.5 10.4l1 .6M8.8 8.1l.6 1"/><path d="M12 13.6l3.3-3.6"/><circle cx="12" cy="13.6" r=".9" fill="currentColor" stroke="none"/>`,
};
const PIC_ALIAS = { "🌱": "vegan", "🥕": "blaetter", "🥩": "steak", "🐟": "fisch", "🦐": "crevette", "⚡": "blitz", "⏳": "glas", "🫙": "glas", "❄️": "schneeflocke", "❄": "schneeflocke",
  "blätter": "blaetter", blatt: "blaetter", vegetarisch: "blaetter", fleisch: "steak", shrimp: "crevette", sanduhr: "glas", einmachglas: "glas",
  schnell: "blitz", schnee: "schneeflocke", clock: "uhr" };
function pic(name, cls = "") {
  const k = PIC_SVG[name] ? name : PIC_ALIAS[name];
  return k ? `<svg class="pic pic-${k}${cls ? " " + cls : ""}" viewBox="0 0 24 24" aria-hidden="true">${PIC_SVG[k]}</svg>` : null;
}

const FLAGS = {
  schweiz: "CH", italien: "IT", spanien: "ES", frankreich: "FR", griechenland: "GR", türkei: "TR", libanon: "LB",
  mexiko: "MX", peru: "PE", japan: "JP", china: "CN", indien: "IN", belgien: "BE", ukraine: "UA", norwegen: "NO",
  portugal: "PT", deutschland: "DE", österreich: "AT", usa: "US", thailand: "TH", vietnam: "VN", korea: "KR",
  marokko: "MA", schweden: "SE", dänemark: "DK", finnland: "FI", island: "IS", polen: "PL", ungarn: "HU",
  grossbritannien: "GB", england: "GB", schottland: "GB", irland: "IE", niederlande: "NL", brasilien: "BR",
  argentinien: "AR", chile: "CL", kolumbien: "CO", ecuador: "EC", kuba: "CU", jamaika: "JM", kanada: "CA",
  israel: "IL", iran: "IR", persien: "IR", syrien: "SY", georgien: "GE", russland: "RU", bulgarien: "BG",
  albanien: "AL", kroatien: "HR", serbien: "RS", rumänien: "RO", tschechien: "CZ", ägypten: "EG", äthiopien: "ET",
  tunesien: "TN", australien: "AU", neuseeland: "NZ", indonesien: "ID", philippinen: "PH", malaysia: "MY",
  singapur: "SG", taiwan: "TW", afghanistan: "AF", pakistan: "PK", nepal: "NP", "sri lanka": "LK", tibet: "CN",
};
function flag(name) {
  const c = FLAGS[lc(name)];
  return c ? String.fromCodePoint(...[...c].map((ch) => 0x1f1e6 + ch.charCodeAt(0) - 65)) : null;
}
/** Icon eines Tags: eingebautes Piktogramm, sonst Emoji aus der Excel, sonst Flagge. */
const iconOf = (t) => {
  const v = state.tagIcons[lc(t)];
  if (v) return pic(lc(v)) || pic(v) || (/^[a-zäöü-]+$/i.test(v) ? null : v);
  return flag(t);
};
function tagChip(t) {
  const ic = iconOf(t);
  if (ic) return `<span class="tag icon" title="${esc(t)}">${ic}</span>`;
  return `<span class="tag g${state.tagGroups[lc(t)] || 0}">${esc(t)}</span>`;
}
/** Icons zuerst (eine Zeile), danach die Text-Tags. */
function splitTags(tags) {
  const icons = [], seen = new Set(), texts = [];
  for (const t of tags) {
    const ic = iconOf(t);
    if (ic) { if (!seen.has(ic)) { seen.add(ic); icons.push(t); } }
    else texts.push(t);
  }
  return { icons, texts };
}

// ---------- Tags & Filter ----------

function tagSet(r) {
  const s = new Set(r.tags.map(lc));
  if (r.category) s.add(lc(r.category));
  return s;
}
function displayNames() {
  const m = new Map();
  for (const r of state.recipes) {
    for (const t of [r.category, ...r.tags]) if (t && !m.has(lc(t))) m.set(lc(t), t);
  }
  return m;
}
function filterRecipes(sel = state.sel, q = state.search) {
  return state.recipes.filter((r) => {
    if (state.onlyFav && !state.favs.has(r.id)) return false;
    if (!matches(r, q)) return false;
    const ts = tagSet(r);
    for (const s of sel) if (!ts.has(s)) return false;
    return true;
  });
}
function saveSel() {
  try {
    localStorage.setItem("rezepte-filter", JSON.stringify([...state.sel]));
    localStorage.setItem("rezepte-onlyfav", state.onlyFav ? "1" : "");
  } catch {}
}
function loadSel() {
  try {
    state.sel = new Set(JSON.parse(localStorage.getItem("rezepte-filter") || "[]"));
    state.onlyFav = localStorage.getItem("rezepte-onlyfav") === "1";
  } catch {}
}
async function toggleFav(id) {
  if (state.favs.has(id)) state.favs.delete(id); else state.favs.add(id);
  await db.setKV("favorites", [...state.favs]);
}
const LAYOUTS = ["rows", "tiles", "text"];
const LAYOUT_NAMES = { rows: "Zeilen", tiles: "Kacheln", text: "Nur Text", cards: "Grosse Karten" };
function loadLayout() {
  let l = "";
  try { l = localStorage.getItem("rezepte-layout") || ""; } catch {}
  if (!l) l = getComputedStyle(document.documentElement).getPropertyValue("--list-default").trim().replace(/"/g, "");
  state.layout = LAYOUT_NAMES[l] ? l : "rows";
}

// ---------- Kleine UI-Helfer ----------

function toast(msg, ms = 3500) {
  const el = document.getElementById("toast");
  el.textContent = msg;
  el.classList.add("show");
  clearTimeout(toast.t);
  toast.t = setTimeout(() => el.classList.remove("show"), ms);
}
function busy(on, text = "Wird importiert …") {
  const el = document.getElementById("busy");
  el.querySelector("span").textContent = text;
  el.classList.toggle("show", on);
}
function openSheet(html, onClick) {
  closeSheet();
  const el = document.createElement("div");
  el.className = "sheet";
  el.innerHTML = `<div class="sheet-panel" role="dialog" aria-modal="true">${html}</div>`;
  el.addEventListener("click", (e) => { if (e.target === el) closeSheet(); else onClick?.(e); });
  document.body.appendChild(el);
  return el;
}
function closeSheet() { document.querySelector(".sheet")?.remove(); }

// ---------- Fotos ----------

const photoKey = (id, n) => `${id}|${n}`;
function photoFileName(id, n, orig = "") {
  const m = /\.(jpe?g|png|heic|heif|webp)$/i.exec(orig);
  const ext = m ? lc(m[1]) : "jpg";
  return `${n === 1 ? id : `${id}_${String(n).padStart(2, "0")}`}.${ext}`;
}
const photoList = (id) => state.photos.get(id) || [];

async function photoURL(id, n, kind) {
  const key = `${id}|${n}|${kind}`;
  if (urlCache.has(key)) return urlCache.get(key);
  const p = await db.getPhoto(photoKey(id, n));
  if (!p) return null;
  const url = URL.createObjectURL(p[kind]);
  urlCache.set(key, url);
  return url;
}
function forgetURLs(id, n) {
  for (const kind of ["thumb", "full"]) {
    const key = `${id}|${n}|${kind}`;
    if (urlCache.has(key)) { URL.revokeObjectURL(urlCache.get(key)); urlCache.delete(key); }
  }
}

async function resizeImage(file, maxPx) {
  const url = URL.createObjectURL(file);
  try {
    const img = new Image();
    img.src = url;
    await img.decode();
    const scale = Math.min(1, maxPx / Math.max(img.naturalWidth, img.naturalHeight));
    const canvas = document.createElement("canvas");
    canvas.width = Math.round(img.naturalWidth * scale);
    canvas.height = Math.round(img.naturalHeight * scale);
    canvas.getContext("2d").drawImage(img, 0, 0, canvas.width, canvas.height);
    return await new Promise((res) => canvas.toBlob(res, "image/jpeg", 0.85));
  } finally {
    URL.revokeObjectURL(url);
  }
}

async function storePhoto(id, n, file) {
  const full = await resizeImage(file, 1600);
  const thumb = await resizeImage(file, 700);
  await db.setPhoto(photoKey(id, n), { full, thumb });
  forgetURLs(id, n);
  const list = new Set(photoList(id));
  list.add(n);
  state.photos.set(id, [...list].sort((a, b) => a - b));
}
async function deletePhoto(id, n) {
  await db.deletePhoto(photoKey(id, n));
  await db.delKV("orig|" + photoKey(id, n));
  forgetURLs(id, n);
  state.photos.set(id, photoList(id).filter((x) => x !== n));
  originals.delete(photoKey(id, n));
}

/** Datei eines Fotos mit richtigem Namen (Original, falls noch vorhanden). */
async function photoFile(id, n) {
  let blob = originals.get(photoKey(id, n)) || (await db.getKV("orig|" + photoKey(id, n)));
  const name = photoFileName(id, n, blob?.name || (blob ? "x.jpg" : ""));
  if (!blob) blob = (await db.getPhoto(photoKey(id, n)))?.full;
  return blob ? new File([blob], name, { type: blob.type || "image/jpeg" }) : null;
}
const savedNames = async () => new Set((await db.getKV("savedNames")) || []);
async function markSaved(names) {
  const s = await savedNames();
  names.forEach((x) => s.add(x));
  await db.setKV("savedNames", [...s]);
}

/** Öffnet das Teilen-Menü von iOS, damit Fotos mit dem richtigen Namen in OneDrive landen. */
async function shareFiles(files) {
  files = files.filter(Boolean);
  if (!files.length) return false;
  if (navigator.canShare && navigator.canShare({ files })) {
    try { await navigator.share({ files }); return true; }
    catch (e) { if (e.name !== "AbortError") toast("Teilen hat nicht geklappt."); return false; }
  }
  for (const file of files) {
    const a = document.createElement("a");
    a.href = URL.createObjectURL(file);
    a.download = file.name;
    a.click();
    setTimeout(() => URL.revokeObjectURL(a.href), 5000);
  }
  return true;
}
async function sharePhoto(id, n) {
  const file = await photoFile(id, n);
  if (await shareFiles([file])) { await markSaved([file.name]); return true; }
  return false;
}
/** Alle Fotos, die noch nicht gesichert sind. */
async function unsavedPhotos() {
  const saved = await savedNames();
  const out = [];
  for (const [id, ns] of state.photos) for (const n of ns) {
    const file = await photoFile(id, n);
    if (file && !saved.has(file.name)) out.push(file);
  }
  return out;
}

// ---------- Laden & Import ----------

async function load() {
  state.recipes = (await db.getKV("recipes")) || [];
  state.warnings = (await db.getKV("warnings")) || [];
  state.lastImport = (await db.getKV("lastImport")) || null;
  state.tagGroups = (await db.getKV("tagGroups")) || {};
  state.groupNames = (await db.getKV("groupNames")) || [];
  state.tagIcons = (await db.getKV("tagIcons")) || {};
  // Fotos: alte Schlüssel ("R001") auf das neue Format ("R001|1") umstellen
  for (const key of await db.photoKeys()) {
    let id = key, n = 1;
    if (key.includes("|")) { [id, n] = key.split("|"); n = Number(n); }
    else { const v = await db.getPhoto(key); await db.setPhoto(photoKey(key, 1), v); await db.deletePhoto(key); }
    state.photos.set(id, [...new Set([...photoList(id), n])].sort((a, b) => a - b));
  }
  loadSel();
  loadLayout();
  state.favs = new Set((await db.getKV("favorites")) || []);
  try { state.timers = JSON.parse(localStorage.getItem("rezepte-timers") || "[]"); } catch { state.timers = []; }
}

async function saveRecipes() {
  linkIndex = null; // Verweise neu aufbauen
  await db.setKV("recipes", state.recipes);
  await db.setKV("warnings", state.warnings);
  await db.setKV("lastImport", state.lastImport);
  await db.setKV("tagGroups", state.tagGroups);
  await db.setKV("groupNames", state.groupNames);
  await db.setKV("tagIcons", state.tagIcons);
}

/** Ordnet einen Dateinamen einem Rezept zu: R001.jpg → (R001, 1), R001_02.jpg → (R001, 2). */
function parsePhotoName(name) {
  if (!/\.(jpe?g|png|heic|heif|webp)$/i.test(name)) return null;
  const b = baseName(name);
  const r = state.recipes.find((x) => lc(x.id) === b);
  if (r) return { r, id: r.id, n: 1 };
  const m = /^(.+?)[_-](\d{1,3})$/.exec(b);
  if (m) { const r2 = state.recipes.find((x) => lc(x.id) === m[1]); if (r2) return { r: r2, id: r2.id, n: Number(m[2]) || 1 }; }
  const r3 = state.recipes.find((x) => x.photoFile && baseName(x.photoFile) === b);
  return r3 ? { r: r3, id: r3.id, n: 1 } : null;
}
const isImage = (f) => f.type.startsWith("image/") || /\.(jpe?g|png|heic|heif|webp)$/i.test(f.name);
const baseName = (n) => lc(n).replace(/\.[^.]+$/, "");

/** Liest Excel und Fotos ein und gibt eine kurze Zusammenfassung zurück. */
async function importFiles(files) {
    const excel = files.filter((f) => /\.xlsx$/i.test(f.name) && !f.name.startsWith("~$"));
    const images = files.filter(isImage);
    const notes = [];

    if (excel.length) {
      const result = importRecipes(await readWorkbook(await excel[0].arrayBuffer()));
      Object.assign(state, {
        recipes: result.recipes, warnings: result.warnings, tagGroups: result.tagGroups, tagIcons: result.tagIcons || {},
        groupNames: result.groups, lastImport: Date.now(),
      });
      await saveRecipes();
      const ids = new Set(state.recipes.map((r) => r.id));
      for (const [id, ns] of [...state.photos]) {
        if (!ids.has(id)) { for (const n of ns) await deletePhoto(id, n); state.photos.delete(id); }
      }
      // Filter, die es nicht mehr gibt, entfernen
      const known = displayNames();
      for (const s of [...state.sel]) if (!known.has(s)) state.sel.delete(s);
      saveSel();
      notes.push(`${state.recipes.length} Rezepte importiert`);
    }

    if (images.length) {
      const byId = new Map(state.recipes.map((r) => [lc(r.id), r]));
      let used = 0;
      for (const f of images) {
        const hit = parsePhotoName(f.name);
        if (!hit) continue;
        const { r, n } = hit;
        busy(true, `Foto für «${r.title}» …`);
        await storePhoto(r.id, n, f);
        await markSaved([photoFileName(r.id, n, f.name)]);
        used++;
      }
      notes.push(`${used} Fotos zugeordnet`);
      if (images.length - used) notes.push(`${images.length - used} Fotos ohne passendes Rezept`);
    }
    if (!excel.length && !images.length) notes.push("Keine Excel-Datei oder Fotos gewählt");
    if (state.warnings.length && excel.length) notes.push(`${state.warnings.length} Hinweise (siehe Einstellungen)`);
    return notes;
}

async function handleImport(files) {
  if (!files.length) return;
  busy(true);
  try {
    toast((await importFiles(files)).join(" · "), 5000);
  } catch (e) {
    console.error(e);
    toast("Fehler: " + e.message, 6000);
  } finally {
    busy(false);
    render();
  }
}

importInput.addEventListener("change", () => {
  const files = [...importInput.files];
  importInput.value = "";
  handleImport(files);
});

// ---------- OneDrive ----------

let syncing = false, lastSync = 0;
async function syncOneDrive({ manual = false } = {}) {
  if (!od.isConnected() || syncing) return;
  syncing = true;
  lastSync = Date.now();
  try {
    const remote = await od.listFolder();
    const st = (await db.getKV("remoteState")) || {};
    const xl = remote.filter((f) => /\.xlsx$/i.test(f.name) && !f.name.startsWith("~$"));
    const xlsx = xl.find((f) => lc(f.name) === "rezepte.xlsx") || xl[0];
    const todo = [];
    if (xlsx && st[xlsx.name] !== xlsx.modified) todo.push(xlsx);
    for (const f of remote) if (/\.(jpe?g|png|heic|heif|webp)$/i.test(f.name) && st[f.name] !== f.modified) todo.push(f);
    // In OneDrive gelöschte Fotos auch hier entfernen
    const names = new Set(remote.map((f) => f.name));
    let removed = 0;
    for (const name of Object.keys(st)) {
      if (names.has(name)) continue;
      const p = parsePhotoName(name);
      if (p) { await deletePhoto(p.id, p.n); removed++; }
      delete st[name];
    }
    let notes = [];
    if (todo.length) {
      const files = [];
      for (const f of todo) { busy(true, `OneDrive: ${f.name} …`); files.push(await od.download(f)); }
      notes = await importFiles(files);
      for (const f of todo) st[f.name] = f.modified;
    }
    await db.setKV("remoteState", st);
    if (removed) notes.push(`${removed} Fotos entfernt`);
    if (notes.length) toast("OneDrive: " + notes.join(" · "), 5000);
    else if (manual) toast("OneDrive: alles aktuell");
  } catch (e) {
    console.error(e);
    toast(e instanceof od.AuthExpired ? "OneDrive: Anmeldung abgelaufen. Oben auf «Neu verbinden» tippen." : "OneDrive: " + e.message, 6000);
  } finally {
    syncing = false;
    busy(false);
    render();
    processUploads();
  }
}

async function enqueueUpload(name, blob) {
  await db.setKV("up|" + name, blob);
  const q = (await db.getKV("uploadQueue")) || [];
  if (!q.includes(name)) q.push(name);
  await db.setKV("uploadQueue", q);
}
let uploading = false;
async function processUploads() {
  if (uploading || !od.isConnected()) return;
  uploading = true;
  let done = 0;
  try {
    let q = (await db.getKV("uploadQueue")) || [];
    const st = (await db.getKV("remoteState")) || {};
    for (const name of [...q]) {
      const blob = await db.getKV("up|" + name);
      if (blob) { st[name] = await od.upload(name, blob); await db.setKV("remoteState", st); done++; }
      q = q.filter((x) => x !== name);
      await db.setKV("uploadQueue", q);
      await db.delKV("up|" + name);
    }
    if (done) toast(`${done} Foto${done > 1 ? "s" : ""} in OneDrive gespeichert`);
  } catch (e) {
    toast(e instanceof od.AuthExpired ? "Foto wartet: OneDrive neu verbinden." : "Upload später nochmals: " + e.message, 5000);
  } finally {
    uploading = false;
    if (document.querySelector(".sheet .pgrid")) refreshPhotoSheet?.();
  }
}
let refreshPhotoSheet = null;

let photoTarget = null;
photoInput.addEventListener("change", async () => {
  const file = photoInput.files[0];
  photoInput.value = "";
  if (!file || !photoTarget) return;
  const id = photoTarget;
  const n = Math.max(0, ...photoList(id)) + 1;
  busy(true, "Foto wird gespeichert …");
  try {
    await storePhoto(id, n, file);
    originals.set(photoKey(id, n), file);
    await db.setKV("orig|" + photoKey(id, n), file);
    if (od.isConfigured()) await enqueueUpload(photoFileName(id, n, file.name), file);
    render();
    openPhotoSheet(id, n);
    processUploads();
  } catch (e) {
    toast("Foto konnte nicht gelesen werden.");
  } finally {
    busy(false);
  }
});

// ---------- Ansichten ----------

function route() {
  const h = location.hash;
  if (h.startsWith("#/r/")) return { view: "detail", id: decodeURIComponent(h.slice(4)) };
  if (h === "#/einstellungen") return { view: "settings" };
  return { view: "list" };
}
function goBack() {
  if (history.state?.fromList) history.back();
  else location.hash = "";
}

function render() {
  const r = route();
  document.querySelector(".cook")?.remove();
  document.body.classList.remove("cooking");
  releaseWakeLock();
  if (r.view === "detail") {
    const recipe = state.recipes.find((x) => x.id === r.id);
    if (recipe) return renderDetail(recipe);
    location.hash = "";
    return;
  }
  if (r.view === "settings") return renderSettings();
  renderList();
}

function renderList() {
  const names = displayNames();
  app.innerHTML = `
    <header class="bar">
      <h1>Rezepte</h1>
      <div class="bar-actions">
        <button class="icon-btn" id="btnLayout" aria-label="Ansicht wechseln">${icons["layout_" + state.layout] || icons.layout_rows}</button>
        <button class="icon-btn" id="btnImport" aria-label="Importieren">${icons.import}</button>
        <a class="icon-btn" href="#/einstellungen" aria-label="Einstellungen">${icons.gear}</a>
      </div>
    </header>
    ${od.isConfigured() && !od.isConnected() ? `<button class="od-banner" id="odRelogin">OneDrive getrennt · neu verbinden</button>` : ""}
    ${state.recipes.length ? `
      <div class="search-wrap">
        <input id="search" type="search" placeholder="Rezept oder Zutat suchen" value="${esc(state.search)}" autocomplete="off">
      </div>
      <div class="chiprows" id="chips"></div>
      <ul class="list" id="list"></ul>
    ` : `
      <div class="empty">
        <div class="empty-icon">${icons.book}</div>
        <h2>Willkommen</h2>
        <p>Tippe auf «Importieren» und wähle im Ordner «Rezepte» die <b>Rezepte.xlsx</b> und die Fotos (R001.jpg, R001_02.jpg …) aus. Mehrere Dateien auf einmal sind möglich.</p>
        <button class="primary" id="btnImport2">Importieren</button>
      </div>
    `}
  `;
  document.getElementById("btnImport").onclick = () => importInput.click();
  document.getElementById("btnImport2")?.addEventListener("click", () => importInput.click());
  document.getElementById("btnLayout").onclick = () => {
    const i = LAYOUTS.indexOf(state.layout);
    state.layout = LAYOUTS[(i + 1) % LAYOUTS.length];
    try { localStorage.setItem("rezepte-layout", state.layout); } catch {}
    document.getElementById("btnLayout").innerHTML = icons["layout_" + state.layout];
    toast(`Ansicht: ${LAYOUT_NAMES[state.layout]}`, 1500);
    renderItems();
  };
  document.getElementById("odRelogin")?.addEventListener("click", () => od.login());
  const search = document.getElementById("search");
  if (search) search.oninput = () => { state.search = search.value; renderChips(); renderItems(); };
  document.getElementById("chips")?.addEventListener("click", (e) => {
    const b = e.target.closest("button");
    if (!b) return;
    if (b.dataset.open) return openFilterSheet();
    if (b.dataset.fav) { state.onlyFav = !state.onlyFav; saveSel(); renderChips(); renderItems(); return; }
    const t = b.dataset.t;
    if (state.sel.has(t)) state.sel.delete(t); else state.sel.add(t);
    saveSel(); renderChips(); renderItems();
  });
  renderChips(names);
  renderItems();
}

/** Drei Zeilen unter der Suche: 1) Filter, Favoriten, Gang · 2) Ernährung · 3) alles andere zum Wischen.
 *  Es erscheinen nur Tags, die bei der aktuellen Auswahl noch Treffer haben. */
function renderChips(names = displayNames()) {
  const el = document.getElementById("chips");
  if (!el) return;
  const gi = (name, fallback) => { const k = state.groupNames.findIndex((g) => lc(g) === name); return k >= 0 ? k + 1 : fallback; };
  const gGang = gi("gang", 1), gErn = gi("ernährung", -1);
  const cur = filterRecipes();
  const avail = (t) => state.sel.has(t) || cur.some((r) => tagSet(r).has(t));
  const ordered = [...Object.keys(state.tagGroups), ...[...names.keys()].filter((t) => !(t in state.tagGroups))].filter((t) => names.has(t));
  const chip = (t) => {
    const nm = names.get(t) || t, ic = iconOf(nm);
    return `<button class="chip${state.sel.has(t) ? " active" : ""}" data-t="${esc(t)}">${ic ? ic + " " : ""}${esc(nm)}</button>`;
  };
  const row1 = ordered.filter((t) => state.tagGroups[t] === gGang && avail(t));
  const row2 = ordered.filter((t) => state.tagGroups[t] === gErn && avail(t));
  const rest = ordered.filter((t) => state.tagGroups[t] !== gGang && state.tagGroups[t] !== gErn && avail(t))
    .sort((a, b) => state.sel.has(b) - state.sel.has(a));
  const n = state.sel.size + (state.onlyFav ? 1 : 0);
  el.innerHTML =
    `<div class="chips">` +
      `<button class="chip filter-chip${n ? " active" : ""}" data-open="1">${icons.filter}<span>Filter${n ? ` · ${n}` : ""}</span></button>` +
      (state.favs.size || state.onlyFav ? `<button class="chip fav-chip${state.onlyFav ? " active" : ""}" data-fav="1">${icons.starFill}<span>Favoriten</span></button>` : "") +
      row1.map(chip).join("") +
    `</div>` +
    (row2.length ? `<div class="chips">${row2.map(chip).join("")}</div>` : "") +
    (rest.length ? `<div class="chips">${rest.map(chip).join("")}</div>` : "");
}

function renderItems() {
  const list = document.getElementById("list");
  if (!list) return;
  const items = filterRecipes().sort((a, b) => a.title.localeCompare(b.title, "de"));
  list.className = `list l-${state.layout}`;
  if (!items.length) {
    list.innerHTML = `<li class="none">Keine Rezepte gefunden.</li>`;
    return;
  }
  let lastLetter = "";
  list.innerHTML = items.map((r) => {
    const first = photoList(r.id)[0];
    const letter = r.title.normalize("NFD").replace(/[\u0300-\u036f]/g, "").charAt(0).toUpperCase();
    const head = state.layout === "text" && letter !== lastLetter ? `<li class="letter">${esc(letter)}</li>` : "";
    lastLetter = letter;
    const extra = r.tags.filter((t) => lc(t) !== lc(r.category));
    return `${head}
    <li>
      <a class="row" href="#/r/${encodeURIComponent(r.id)}">
        <div class="thumb">${first ? `<img alt="" data-id="${esc(r.id)}" data-n="${first}">` : icons.fork}</div>
        <div class="row-text">
          <div class="row-title">${esc(r.title)}${state.favs.has(r.id) ? `<span class="star-mini">${icons.starFill}</span>` : ""}</div>
          ${subHTML(r) ? `<div class="row-sub">${subHTML(r)}</div>` : ""}
          ${extra.length ? (() => { const sp = splitTags(extra); return `<div class="row-tags">${[...sp.icons, ...sp.texts].map((t) => tagChip(t)).join("")}</div>`; })() : ""}
        </div>
        <div class="chev">›</div>
      </a>
    </li>`;
  }).join("");
  list.querySelectorAll("a.row").forEach((a) => {
    a.addEventListener("click", (e) => {
      e.preventDefault();
      history.pushState({ fromList: true }, "", a.getAttribute("href"));
      render();
      window.scrollTo(0, 0);
    });
  });
  list.querySelectorAll("img[data-id]").forEach(async (img) => {
    img.src = (await photoURL(img.dataset.id, Number(img.dataset.n), "thumb")) || "";
  });
}

/** Filter nach Gruppen; zeigt nur Tags, die mit der aktuellen Auswahl noch Treffer haben. */
function openFilterSheet() {
  const draw = () => {
    const names = displayNames();
    const groups = state.groupNames.length ? [...state.groupNames] : [];
    const byGroup = new Map(groups.map((g) => [g, []]));
    byGroup.set("Weitere", []);
    for (const t of names.keys()) {
      const g = groups[(state.tagGroups[t] || 0) - 1] || "Weitere";
      byGroup.get(g).push(t);
    }
    const total = filterRecipes().length;
    let body = "";
    for (const [g, tags] of byGroup) {
      const shown = tags.map((t) => {
        const on = state.sel.has(t);
        const cnt = on ? total : filterRecipes(new Set([...state.sel, t])).length;
        return { t, on, cnt };
      }).filter((x) => x.on || x.cnt > 0)
        .sort((a, b) => (b.on - a.on) || (names.get(a.t) || a.t).localeCompare(names.get(b.t) || b.t, "de"));
      if (!shown.length) continue;
      body += `<section class="fgroup"><h3>${esc(g)}</h3><div class="fchips">${shown.map(({ t, on, cnt }) =>
        `<button class="fchip${on ? " on" : ""}" data-t="${esc(t)}">${iconOf(names.get(t) || t) ? iconOf(names.get(t) || t) + " " : ""}${esc(names.get(t) || t)}${on ? "" : ` <small>${cnt}</small>`}</button>`).join("")}</div></section>`;
    }
    return { body, total };
  };
  const { body, total } = draw();
  const sheet = openSheet(`
    <header class="sheet-head"><button class="text-btn" data-a="reset">Zurücksetzen</button><h2>Filter</h2><button class="text-btn right" data-a="done">Fertig</button></header>
    <div class="sheet-body" id="fbody">${body}</div>
    <footer class="sheet-foot"><button class="primary full" data-a="done" id="fshow">${total} Rezepte anzeigen</button></footer>
  `, (e) => {
    const b = e.target.closest("button");
    if (!b) return;
    if (b.dataset.a === "done") { closeSheet(); renderChips(); renderItems(); return; }
    if (b.dataset.a === "reset") state.sel.clear();
    if (b.dataset.t) { const t = b.dataset.t; if (state.sel.has(t)) state.sel.delete(t); else state.sel.add(t); }
    saveSel();
    const scroll = sheet.querySelector("#fbody").scrollTop;
    const d = draw();
    sheet.querySelector("#fbody").innerHTML = d.body;
    sheet.querySelector("#fbody").scrollTop = scroll;
    sheet.querySelector("#fshow").textContent = `${d.total} Rezepte anzeigen`;
    renderChips(); renderItems();
  });
}

// ---------- Timer ----------

const TIME_RE = /(\d+(?:[.,]\d+)?½?|½)(?:\s*[–-]\s*(\d+(?:[.,]\d+)?½?|½))?\s*(Sekunden|Sek\.?|Minuten|Min\.?|min|Stunden|Std\.?|h)(?![a-zäöüA-ZÄÖÜ])/g;
const num = (s) => Number(s.replace(",", ".").replace(/^½$/, "0.5").replace("½", ".5"));
function unitSeconds(u) {
  u = lc(u);
  if (u.startsWith("sek")) return 1;
  if (u.startsWith("min")) return 60;
  return 3600;
}
/** Schritt-Text mit antippbaren Zeitangaben. */
// ---------- Verweise auf andere Rezepte ----------
// Ein Rezept wird über seinen Titel gefunden (der Teil vor einer Klammer oder einem Komma,
// Bindestriche/Leerzeichen egal) oder ausdrücklich mit [[Titel]] bzw. [[R024]] in der Excel.
let linkIndex = null, linkSelf = "";
const normKey = (t) => lc(t).normalize("NFC").replace(/[-\s]+/g, " ").trim();
function buildLinkIndex() {
  const keys = [];
  // Kurzname vor « mit … » (z. B. «Pizzateig mit Lievito Madre» → «Pizzateig»), nur wenn eindeutig und lang genug
  const before = (t) => t.split(/\s+(mit)\s+/)[0].trim();
  const cnt = new Map();
  for (const r of state.recipes) { const b = lc(before(r.title.split(/\s*[(,]/)[0])); cnt.set(b, (cnt.get(b) || 0) + 1); }
  for (const r of state.recipes) {
    const full = r.title.trim(), short = full.split(/\s*[(,]/)[0].trim(), mini = before(short);
    const set = new Set([full, short]);
    if (mini.length >= 6 && cnt.get(lc(mini)) === 1) set.add(mini);
    for (const k of set) if (k.length >= 4) keys.push({ k, id: r.id });
  }
  keys.sort((a, b) => b.k.length - a.k.length);
  const pat = keys.map(({ k }) => k.replace(/[.*+?^${}()|[\]\\]/g, "\\$&").replace(/[-\s]+/g, "[-\\s]?")).join("|");
  linkIndex = {
    re: pat ? new RegExp(`\\[\\[([^\\]]+)\\]\\]|(?<![\\p{L}\\d])(${pat})(?![\\p{L}\\d])`, "giu") : null,
    byKey: new Map(keys.map(({ k, id }) => [normKey(k), id])),
  };
}
function findRecipeId(name) {
  const n = name.trim();
  if (state.recipes.some((r) => r.id === n)) return n;
  return linkIndex.byKey.get(normKey(n)) || linkIndex.byKey.get(normKey(n.split(/\s*[(,]/)[0])) || null;
}
/** Text escapen und Rezeptnamen verlinken (nicht das aktuelle Rezept selbst). */
function linkText(text) {
  if (!text) return "";
  if (!linkIndex) buildLinkIndex();
  if (!linkIndex.re) return esc(text);
  let out = "", last = 0;
  for (const m of text.matchAll(linkIndex.re)) {
    const label = m[1] ?? m[2], id = findRecipeId(label);
    out += esc(text.slice(last, m.index));
    out += id && id !== linkSelf ? `<a class="rlink" href="#/r/${encodeURIComponent(id)}">${esc(label)}</a>` : esc(label);
    last = m.index + m[0].length;
  }
  return out + esc(text.slice(last));
}

function stepHTML(text) {
  let out = "", last = 0;
  for (const m of text.matchAll(TIME_RE)) {
    const secs = Math.round(num(m[1]) * unitSeconds(m[3]));
    out += linkText(text.slice(last, m.index));
    if (secs > 0 && secs <= 12 * 3600) {
      out += `<button class="tmr" data-s="${secs}" data-l="${esc(m[0])}">${icons.clock}${esc(m[0])}</button>`;
    } else out += esc(m[0]);
    last = m.index + m[0].length;
  }
  return out + linkText(text.slice(last));
}

// ---------- Klingel wie bei einer Eieruhr ----------
let audioCtx = null, ringBuf = null, ringSrc = null;
function unlockAudio() {
  try {
    audioCtx = audioCtx || new (window.AudioContext || window.webkitAudioContext)();
    if (audioCtx.state !== "running") audioCtx.resume();
  } catch {}
}
// iOS gibt Ton erst nach einer Berührung frei – darum bei jeder Berührung entsperren
document.addEventListener("pointerdown", unlockAudio, { passive: true });

/** Mechanische Glocke: ein Klöppel schlägt ~22× pro Sekunde auf eine Metallschale.
 *  Gerechnet als Resonatoren (Glocken-Teiltöne), die bei jedem Schlag angestossen werden. */
function makeRing() {
  const sr = audioCtx.sampleRate, ringSec = 2.4, pause = 0.7, bursts = 3;
  const len = Math.round(sr * (ringSec + pause) * bursts);
  const buf = audioCtx.createBuffer(1, len, sr), d = buf.getChannelData(0);
  const f0 = 1520, partials = [[1, 1, 0.9], [2.43, 0.55, 0.55], [3.98, 0.35, 0.38], [5.72, 0.22, 0.25], [0.5, 0.18, 1.6]];
  const st = partials.map(([r, a, tau]) => ({ w: 2 * Math.PI * f0 * r / sr, a, k: Math.exp(-1 / (tau * 0.32 * sr)), amp: 0, ph: Math.random() * 6 }));
  let seed = 7; const rnd = () => ((seed = (seed * 16807) % 2147483647) / 2147483647);
  const hit = Math.round(sr / 22);
  let click = 0;
  for (let n = 0; n < len; n++) {
    const t = n / sr, cyc = t % (ringSec + pause), on = cyc < ringSec;
    if (on && n % hit === 0) {
      const v = 0.75 + 0.25 * rnd();
      for (const p of st) p.amp = Math.min(p.amp + p.a * v * 0.55, p.a * 1.4);
      click = 0.35 * v;
    }
    let y = 0;
    for (const p of st) { y += p.amp * Math.sin(p.ph += p.w); p.amp *= p.k; }
    y += click * (rnd() * 2 - 1); click *= 0.9;
    d[n] = y;
  }
  let peak = 0; for (let n = 0; n < len; n++) peak = Math.max(peak, Math.abs(d[n]));
  const g = 0.85 / (peak || 1);
  for (let n = 0; n < len; n++) d[n] *= g;
  return buf;
}
function stopRing() {
  try { ringSrc?.stop(); } catch {}
  ringSrc = null;
  try { if (navigator.audioSession) navigator.audioSession.type = "auto"; } catch {}
}
function beep() {
  unlockAudio();
  navigator.vibrate?.([400, 150, 400, 150, 400]);
  if (!audioCtx) return;
  try { if (navigator.audioSession) navigator.audioSession.type = "playback"; } catch {} // klingelt auch bei Lautlos-Schalter
  ringBuf = ringBuf || makeRing();
  stopRing();
  const src = audioCtx.createBufferSource(), g = audioCtx.createGain();
  g.gain.value = 0.9;
  src.buffer = ringBuf; src.connect(g); g.connect(audioCtx.destination);
  src.onended = () => { if (ringSrc === src) stopRing(); };
  src.start();
  ringSrc = src;
}
function saveTimers() { try { localStorage.setItem("rezepte-timers", JSON.stringify(state.timers)); } catch {} }
function startTimer(seconds, label) {
  unlockAudio();
  state.timers.push({ id: Date.now() + Math.random(), label, end: Date.now() + seconds * 1000, rang: false });
  saveTimers();
  renderTimers();
  requestWakeLock();
}
const fmtLeft = (ms) => {
  const s = Math.max(0, Math.ceil(ms / 1000));
  const h = Math.floor(s / 3600), m = Math.floor((s % 3600) / 60), sec = s % 60;
  return h ? `${h}:${String(m).padStart(2, "0")}:${String(sec).padStart(2, "0")}` : `${m}:${String(sec).padStart(2, "0")}`;
};
function renderTimers() {
  let tray = document.getElementById("timers");
  if (!tray) {
    tray = document.createElement("div");
    tray.id = "timers";
    tray.className = "timers";
    tray.addEventListener("click", (e) => {
      const b = e.target.closest("button");
      if (!b) return;
      const t = state.timers.find((x) => String(x.id) === b.dataset.id);
      if (!t) return;
      if (b.dataset.a === "plus") { t.end = Math.max(t.end, Date.now()) + 60000; t.rang = false; }
      if (b.dataset.a === "stop") state.timers = state.timers.filter((x) => x !== t);
      stopRing();
      saveTimers(); renderTimers();
    });
    document.body.appendChild(tray);
  }
  const now = Date.now();
  tray.innerHTML = state.timers.map((t) => {
    const left = t.end - now, done = left <= 0;
    return `<div class="timer${done ? " done" : ""}">
      <span class="tl">${esc(t.label)}</span>
      <span class="tt">${done ? "Fertig!" : fmtLeft(left)}</span>
      <button data-a="plus" data-id="${t.id}" aria-label="1 Minute mehr">+1</button>
      <button data-a="stop" data-id="${t.id}" aria-label="Timer beenden">✕</button>
    </div>`;
  }).join("");
  document.body.style.paddingBottom = state.timers.length ? `calc(env(safe-area-inset-bottom) + ${state.timers.length * 64 + 16}px)` : "";
}
setInterval(() => {
  if (!state.timers.length) return;
  const now = Date.now();
  for (const t of state.timers) if (!t.rang && t.end <= now) { t.rang = true; saveTimers(); beep(); }
  renderTimers();
}, 1000);

function openTimerSheet(recipeTitle) {
  const presets = [1, 3, 5, 8, 10, 15, 20, 30, 45, 60, 90, 120];
  openSheet(`
    <header class="sheet-head"><span></span><h2>Timer</h2><button class="text-btn right" data-a="close">Schliessen</button></header>
    <div class="sheet-body"><div class="tgrid">${presets.map((m) => `<button data-m="${m}">${m < 60 ? m + " Min." : (m / 60) + " Std."}</button>`).join("")}</div>
    <p class="fine">Tipp: Zeitangaben in den Schritten antippen startet direkt einen Timer.</p>
    <button class="text-btn ring-test" data-a="test">🔔 Klingel testen</button></div>
  `, (e) => {
    const b = e.target.closest("button");
    if (!b) return;
    if (b.dataset.a === "test") { if (ringSrc) stopRing(); else beep(); return; }
    if (b.dataset.m) { const m = Number(b.dataset.m); startTimer(m * 60, `${recipeTitle} · ${m < 60 ? m + " Min." : m / 60 + " Std."}`); }
    closeSheet();
  });
}

// ---------- Rezeptseite ----------

function renderDetail(r) {
  linkSelf = r.id;
  // Ein Faktor für alles: per Portionen-Knopf oder durch Eingabe einer Zutatenmenge
  let f = 1;
  const base = r.servings || 0;
  const stepSize = r.unit ? 0.5 : 1;
  const checked = new Set();
  const factor = () => f;
  const ns = photoList(r.id);

  const groups = [];
  r.ingredients.forEach((ing, i) => {
    const last = groups[groups.length - 1];
    if (last && last.name === ing.group) last.items.push({ i, ing });
    else groups.push({ name: ing.group, items: [{ i, ing }] });
  });
  const amount = (ing) => {
    const a = ing.amount != null ? fmtAmount(ing.amount * factor(), ing.unit) : ing.amountText;
    return [a, ing.unit].filter(Boolean).join(" ");
  };
  const isLink = /^https?:\/\//i.test(r.source);
  // Antippbar: in Excel als «Anpassbar» markierte Zutaten; ohne Markierung alle Gewichts- und Volumenangaben
  const anyMain = r.ingredients.some((i) => i.main);
  const canEdit = (ing) => ing.amount != null && (anyMain ? ing.main : /^(mg|g|kg|ml|cl|dl|l)$/i.test(ing.unit));

  app.innerHTML = `
    <div class="detail">
      <div class="hero ${ns.length ? "" : "no-photo"}">
        ${ns.length ? `<div class="gallery" id="gallery">${ns.map((n) => `<img alt="" data-n="${n}">`).join("")}</div>
          ${ns.length > 1 ? `<div class="dots" id="dots">${ns.map((_, i) => `<i class="${i ? "" : "on"}"></i>`).join("")}</div>` : ""}`
        : `<div class="hero-placeholder">${icons.fork}</div>`}
        <button class="hero-btn back" id="btnBack" aria-label="Zurück">‹</button>
        <button class="hero-btn photo" id="btnPhoto" aria-label="Fotos">${icons.camera}${ns.length > 1 ? `<b class="pcount">${ns.length}</b>` : ""}</button>
      </div>
      <div class="content">
        <div class="title-row">
          <h1 class="title">${esc(r.title)}</h1>
          <button class="fav-btn${state.favs.has(r.id) ? " on" : ""}" id="btnFav" aria-label="Favorit">${state.favs.has(r.id) ? icons.starFill : icons.star}</button>
        </div>
        ${subHTML(r) ? `<p class="sub">${subHTML(r)}</p>` : ""}
        ${(() => {
          const sp = splitTags(r.tags);
          return (sp.icons.length ? `<p class="tags icons">${sp.icons.map((t) => `<button class="tag icon" data-name="${esc(t)}" aria-label="${esc(t)}">${iconOf(t)}</button>`).join("")}</p>` : "")
            + (sp.texts.length ? `<p class="tags">${sp.texts.map((t) => tagChip(t)).join("")}</p>` : "");
        })()}
        <div class="tools-row">
          ${r.servings ? `<div class="servings">
            <button class="step" id="minus" aria-label="Weniger">−</button>
            <span id="servText"></span>
            <button class="step" id="plus" aria-label="Mehr">+</button>
          </div>` : ""}
          <button class="reset-btn" id="btnReset" hidden>↺ Original</button>
          ${r.steps.length ? `<button class="cook-btn" id="btnCook">${icons.play}Kochen</button>` : ""}
          <button class="timer-btn" id="btnTimer">${icons.clock}Timer</button>
        </div>

        ${r.ingredients.length ? `
          <section>
            <h2>Zutaten</h2>
            ${r.ingredients.some(canEdit) ? `<p class="fine left">Tipp: ${anyMain ? `Die Menge von ${esc(r.ingredients.filter(canEdit).map((i) => i.name.split(",")[0]).slice(0, 2).join(" oder "))}` : "Eine Menge"} antippen und die eigene eingeben, dann rechnet sich alles um.</p>` : ""}
            ${groups.map((g) => `
              ${g.name ? `<h3>${esc(g.name)}</h3>` : ""}
              <ul class="ingredients">
                ${g.items.map(({ i, ing }) => `
                  <li data-i="${i}">
                    <span class="check"></span>
                    <span class="amt${canEdit(ing) ? " edit" : ""}" data-amt="${i}">${esc(amount(ing))}</span>
                    <span class="name">${linkText(ing.name)}</span>
                  </li>`).join("")}
              </ul>`).join("")}
          </section>` : ""}

        ${r.steps.length ? `
          <section>
            <h2>Zubereitung</h2>
            <ol class="steps">
              ${r.steps.map((s, i) => `<li><span class="num">${i + 1}</span><p>${stepHTML(s)}</p></li>`).join("")}
            </ol>
          </section>` : ""}

        ${r.notes ? `<section><h2>Notizen</h2><p class="pre">${linkText(r.notes)}</p></section>` : ""}
        ${r.source ? `<section><h2>Quelle</h2><p class="source">${isLink
          ? `<a href="${esc(r.source)}" target="_blank" rel="noopener">${esc(r.source)}</a>`
          : esc(r.source)}</p></section>` : ""}
      </div>
    </div>
  `;

  app.querySelectorAll("#gallery img").forEach(async (img) => {
    img.src = (await photoURL(r.id, Number(img.dataset.n), "full")) || "";
  });
  const gal = document.getElementById("gallery"), dots = document.getElementById("dots");
  if (gal && dots) gal.addEventListener("scroll", () => {
    const i = Math.round(gal.scrollLeft / gal.clientWidth);
    dots.querySelectorAll("i").forEach((d, k) => d.classList.toggle("on", k === i));
  }, { passive: true });

  app.querySelectorAll(".tags.icons .tag.icon").forEach((b) => { b.onclick = () => toast(b.dataset.name, 1800); });
  document.getElementById("btnBack").onclick = goBack;
  document.getElementById("btnPhoto").onclick = () => openPhotoSheet(r.id);
  document.getElementById("btnTimer").onclick = () => openTimerSheet(r.title);
  document.getElementById("btnCook")?.addEventListener("click", () => openCook(r, () => f));
  document.getElementById("btnFav").onclick = async () => {
    await toggleFav(r.id);
    const on = state.favs.has(r.id), b = document.getElementById("btnFav");
    b.classList.toggle("on", on);
    b.innerHTML = on ? icons.starFill : icons.star;
    toast(on ? "Zu Favoriten hinzugefügt" : "Aus Favoriten entfernt", 1500);
  };

  const updateServings = () => {
    const t = document.getElementById("servText");
    const sv = base * f;
    if (t) t.textContent = r.unit ? `${fmtAmount(sv)} ${r.unit}` : `${fmtAmount(sv)} ${Math.abs(sv - 1) < 0.01 ? "Portion" : "Portionen"}`;
    r.ingredients.forEach((ing, i) => {
      const el = app.querySelector(`[data-amt="${i}"]`);
      if (el) el.textContent = amount(ing);
    });
    const rb = document.getElementById("btnReset");
    rb.hidden = Math.abs(f - 1) < 0.001;
    rb.textContent = base ? "↺ Original" : `×${fmtAmount(f)} · ↺ Original`;
  };
  // Portionen-Knopf: auf ganze Schritte runden, ausgehend von der aktuellen Menge
  const stepTo = (dir) => {
    const sv = base * f;
    let next = dir > 0 ? Math.floor(sv / stepSize + 1e-9) * stepSize + stepSize : Math.ceil(sv / stepSize - 1e-9) * stepSize - stepSize;
    if (next < stepSize || next > 999) return;
    f = next / base;
    updateServings();
  };
  document.getElementById("minus")?.addEventListener("click", () => stepTo(-1));
  document.getElementById("plus")?.addEventListener("click", () => stepTo(1));
  document.getElementById("btnReset").addEventListener("click", () => { f = 1; updateServings(); });
  updateServings();

  // Menge einer Zutat direkt eingeben
  app.querySelectorAll(".amt.edit").forEach((el) => {
    el.addEventListener("click", (e) => {
      e.stopPropagation();
      const ing = r.ingredients[Number(el.dataset.amt)];
      const now = ing.amount * f;
      const shown = /^(mg|g|kg|ml|cl|dl|l)$/i.test(ing.unit) ? String(+now.toFixed(1)) : String(+now.toFixed(2));
      const sheet = openSheet(`
        <header class="sheet-head"><button class="text-btn" data-a="close">Abbrechen</button><h2>Menge anpassen</h2><button class="text-btn right" data-a="ok">Fertig</button></header>
        <div class="sheet-body">
          <p class="hint">${esc(ing.name)}: im Rezept ${esc(amount({ ...ing, amount: ing.amount / f * f }))}${Math.abs(f - 1) > 0.001 ? ` (Original ${esc([fmtAmount(ing.amount, ing.unit), ing.unit].filter(Boolean).join(" "))})` : ""}</p>
          <form class="amt-form" id="amtForm">
            <input id="amtInput" type="text" inputmode="decimal" value="${esc(shown)}" aria-label="Neue Menge" autocomplete="off">
            <span>${esc(ing.unit)}</span>
          </form>
          <p class="fine left">Alle anderen Zutaten${base ? " und die Portionen" : ""} werden im gleichen Verhältnis umgerechnet.</p>
        </div>
      `, (ev) => {
        const b = ev.target.closest("button");
        if (!b) return;
        if (b.dataset.a === "close") return closeSheet();
        if (b.dataset.a === "ok") apply();
      });
      const input = sheet.querySelector("#amtInput");
      const apply = () => {
        const v = num(input.value.trim());
        if (!(v > 0)) { input.focus(); return; }
        f = v / ing.amount;
        closeSheet();
        updateServings();
      };
      sheet.querySelector("#amtForm").addEventListener("submit", (ev) => { ev.preventDefault(); apply(); });
      setTimeout(() => { input.focus(); input.select(); }, 50);
    });
  });

  app.querySelectorAll(".ingredients li").forEach((li) => {
    li.onclick = (e) => {
      if (e.target.closest("a")) return; // Rezept-Link: nicht abhaken
      const i = Number(li.dataset.i);
      if (checked.has(i)) checked.delete(i); else checked.add(i);
      li.classList.toggle("done", checked.has(i));
    };
  });
  app.querySelectorAll(".tmr").forEach((b) => {
    b.onclick = () => { startTimer(Number(b.dataset.s), `${r.title} · ${b.dataset.l}`); toast(`Timer ${b.dataset.l} läuft`); };
  });

  requestWakeLock();
}

// ---------- Kochmodus ----------

const STOP = new Set("frisch frische frischer grosse grosser grosses kleine kleiner kleines ganze ganzen gerieben geriebener gehackt gehackte gewürfelt geschnitten weich weiche lauwarm kalte kalt eiskalt etwas wenig oder und mit ohne für zum zur nach belieben gekocht gekochte fein feine grob grobe halbiert entkernt optional stück scheiben dunkle dunkler weisse weisser schwarzer rote roter grüne grüner gelbe gelber mageres magerer".split(" "));
/** Suchwörter einer Zutat: Wortanfang (und Wortende bei langen Wörtern), z. B. «Schweinsschnitzel» → schwein, nitzel */
function keyTokens(name) {
  const words = lc(name).replace(/\([^)]*\)/g, " ").split(",")[0].split(/[^a-zäöüéèàçß]+/).filter((w) => w.length >= 4 && !STOP.has(w));
  const out = [];
  for (const w of words) {
    const stem = w.replace(/(en|n|e|s)$/, "");
    out.push(stem.slice(0, Math.min(stem.length, 7)));
    if (w.length >= 8) out.push(w.slice(-6), stem.slice(-4)); // z. B. Weiss-wein, Zitronen-saft
  }
  return out;
}
/** Welche Zutaten gehören zu einem Schritt? Über den Namen oder den Gruppennamen (z. B. «Teig», «Sud»). */
function stepIngredients(r, text) {
  const t = lc(text), out = [];
  r.ingredients.forEach((ing, i) => {
    if (ing.group && ing.group.length >= 3 && t.includes(lc(ing.group))) out.push(i);
    else if (keyTokens(ing.name).some((k) => t.includes(k))) out.push(i);
  });
  return out;
}

function openCook(r, getF) {
  let i = 0;
  const n = r.steps.length;
  const amount = (ing) => [ing.amount != null ? fmtAmount(ing.amount * getF(), ing.unit) : ing.amountText, ing.unit].filter(Boolean).join(" ");
  const ingList = (idx) => `<ul class="cook-ing">${idx.map((k) => { const ing = r.ingredients[k]; return `<li><b>${esc(amount(ing))}</b><span>${linkText(ing.name)}</span></li>`; }).join("")}</ul>`;
  const el = document.createElement("div");
  el.className = "cook";
  document.body.appendChild(el);
  document.body.classList.add("cooking");
  const page = () => {
    if (i === 0) return `<p class="cook-kicker">Bereitlegen</p><h2 class="cook-title">Zutaten</h2>${ingList(r.ingredients.map((_, k) => k))}`;
    const s = r.steps[i - 1], idx = stepIngredients(r, s);
    return `<p class="cook-kicker">Schritt ${i} von ${n}</p><p class="cook-step">${stepHTML(s)}</p>${idx.length ? `<div class="cook-need"><h3>Dafür</h3>${ingList(idx)}</div>` : ""}`;
  };
  const draw = () => {
    el.innerHTML = `
      <header class="cook-head"><button class="cook-x" data-a="x" aria-label="Kochmodus beenden">✕</button><span class="cook-name">${esc(r.title)}</span><span class="cook-count">${i}/${n}</span></header>
      <div class="cook-bar"><i style="width:${n ? (i / n) * 100 : 0}%"></i></div>
      <main class="cook-body">${page()}</main>
      <footer class="cook-foot">
        <button class="cook-nav" data-a="prev"${i === 0 ? " disabled" : ""}>‹ Zurück</button>
        <button class="cook-nav next" data-a="next">${i === 0 ? "Los geht's ›" : i === n ? "Fertig" : "Weiter ›"}</button>
      </footer>`;
    el.querySelectorAll(".tmr").forEach((b) => {
      b.onclick = () => { startTimer(Number(b.dataset.s), `${r.title} · ${b.dataset.l}`); toast(`Timer ${b.dataset.l} läuft`); };
    });
  };
  const close = () => { el.remove(); document.body.classList.remove("cooking"); };
  el.addEventListener("click", (e) => {
    const b = e.target.closest("button[data-a]");
    if (!b) return;
    if (b.dataset.a === "x") close();
    if (b.dataset.a === "prev" && i > 0) { i--; draw(); }
    if (b.dataset.a === "next") { if (i === n) close(); else { i++; draw(); } }
  });
  let x0 = null;
  el.addEventListener("touchstart", (e) => { x0 = e.touches[0].clientX; }, { passive: true });
  el.addEventListener("touchend", (e) => {
    if (x0 == null) return;
    const dx = e.changedTouches[0].clientX - x0;
    x0 = null;
    if (Math.abs(dx) < 60) return;
    if (dx < 0 && i < n) { i++; draw(); } else if (dx > 0 && i > 0) { i--; draw(); }
  });
  draw();
  requestWakeLock();
}

/** Fotos eines Rezepts: hinzufügen, löschen, in OneDrive sichern. */
async function openPhotoSheet(id, highlight = null) {
  const r = state.recipes.find((x) => x.id === id);
  const ns = photoList(id);
  const linked = od.isConfigured();
  const origNames = new Map();
  for (const n of ns) { const o = await db.getKV("orig|" + photoKey(id, n)); if (o?.name) origNames.set(n, o.name); }
  const queue = new Set((await db.getKV("uploadQueue")) || []);
  const remote = (await db.getKV("remoteState")) || {};
  const saved = await savedNames();
  const fname = (n) => photoFileName(id, n, originals.get(photoKey(id, n))?.name || origNames.get(n));
  const status = (n) => queue.has(fname(n)) ? `<span class="pstat">${od.isConnected() ? "wird hochgeladen …" : "wartet auf Verbindung"}</span>`
    : remote[fname(n)] ? `<span class="pstat ok">✓ in OneDrive</span>`
    : linked ? `<button class="small-btn" data-a="upload" data-n="${n}">Hochladen</button>`
    : saved.has(fname(n)) ? `<button class="small-btn done" data-a="share" data-n="${n}">✓ gesichert</button>`
    : `<button class="small-btn" data-a="share" data-n="${n}">In OneDrive sichern</button>`;
  refreshPhotoSheet = () => { if (document.querySelector(".sheet .pgrid")) openPhotoSheet(id); };
  const sheet = openSheet(`
    <header class="sheet-head"><span></span><h2>Fotos</h2><button class="text-btn right" data-a="close">Fertig</button></header>
    <div class="sheet-body">
      <button class="primary full" data-a="add">${icons.camera} Foto hinzufügen</button>
      ${highlight ? `<p class="hint">Gespeichert als <b>${esc(fname(highlight))}</b>. ${linked ? "Es wird automatisch in OneDrive hochgeladen." : "Tippe «In OneDrive sichern» und wähle im Teilen-Menü <b>In Dateien sichern → OneDrive → Rezepte</b>. Oder später alle auf einmal in den Einstellungen."}</p>` : ""}
      <div class="pgrid">${ns.map((n) => `
        <div class="pitem${n === highlight ? " new" : ""}">
          <img alt="" data-n="${n}">
          <span class="pn">${esc(fname(n))}</span>
          <div class="pbtns">
            ${status(n)}
            <button class="small-btn del" data-a="del" data-n="${n}" aria-label="Löschen">✕</button>
          </div>
        </div>`).join("")}</div>
      ${ns.length ? "" : `<p class="fine">Noch keine Fotos für «${esc(r?.title || id)}».</p>`}
      <p class="fine">Weitere Fotos heissen ${esc(id)}_02.jpg, ${esc(id)}_03.jpg … Löschen entfernt das Foto nur aus der App, nicht aus OneDrive. Lösch es in OneDrive, wenn es überall weg soll.</p>
    </div>
  `, async (e) => {
    const b = e.target.closest("button");
    if (!b) return;
    const a = b.dataset.a, n = Number(b.dataset.n);
    if (a === "close") { closeSheet(); return; }
    if (a === "add") { photoTarget = id; photoInput.click(); return; }
    if (a === "share") { if (await sharePhoto(id, n)) openPhotoSheet(id); return; }
    if (a === "upload") {
      const blob = originals.get(photoKey(id, n)) || (await db.getPhoto(photoKey(id, n)))?.full;
      if (blob) { await enqueueUpload(fname(n), blob); openPhotoSheet(id); processUploads(); }
      return;
    }
    if (a === "del") {
      if (b.dataset.confirm) { await deletePhoto(id, n); closeSheet(); render(); openPhotoSheet(id); }
      else { b.dataset.confirm = "1"; b.textContent = "Löschen?"; b.classList.add("wide"); }
    }
  });
  sheet.querySelectorAll(".pitem img").forEach(async (img) => {
    img.src = (await photoURL(id, Number(img.dataset.n), "thumb")) || "";
  });
}

function renderSettings() {
  const date = state.lastImport ? new Date(state.lastImport).toLocaleString("de-CH", { dateStyle: "medium", timeStyle: "short" }) : "–";
  const photoCount = [...state.photos.values()].reduce((s, a) => s + a.length, 0);
  app.innerHTML = `
    <header class="bar">
      <button class="text-btn" id="btnBack">‹ Rezepte</button>
      <h1 class="small">Einstellungen</h1>
      <span></span>
    </header>
    <div class="settings">
      <section class="card">
        <div class="kv"><span>Rezepte</span><b>${state.recipes.length}</b></div>
        <div class="kv"><span>Fotos</span><b>${photoCount}</b></div>
        <div class="kv"><span>Letzter Import</span><b>${esc(date)}</b></div>
        <button class="primary full" id="btnImport">Excel und Fotos importieren</button>
      </section>
      <section class="card">
        <h2>Fotos sichern</h2>
        <p class="help-p" id="unsavedInfo">Wird geprüft …</p>
        <button class="primary full" id="btnSaveAll" disabled>Neue Fotos in OneDrive sichern</button>
        <p class="fine left">Öffnet das Teilen-Menü mit allen noch nicht gesicherten Fotos, schon richtig benannt. Dort «In Dateien sichern» → OneDrive → Rezepte wählen.</p>
      </section>
      ${od.isConfigured() ? `<section class="card" id="odCard">
        <h2>OneDrive</h2>
        ${od.isConnected() ? `
          <div class="kv"><span>Verbunden als</span><b>${esc(od.config.user || "Microsoft-Konto")}</b></div>
          <div class="kv"><span>Ordner</span><b>${esc(od.config.folder)}</b></div>
          <label class="switch"><input type="checkbox" id="odAuto" ${od.config.auto ? "checked" : ""}> Beim Öffnen automatisch abgleichen</label>
          <button class="primary full" id="odSync">Jetzt abgleichen</button>
          <button class="text-btn full" id="odLogout">Trennen</button>
        ` : `
          <p class="help-p">${od.isConfigured() ? "Die Anmeldung ist abgelaufen oder noch nicht erfolgt." : "Mit OneDrive verbunden holt die App Excel und Fotos selbst und lädt neue Fotos direkt hoch."}</p>
          <label class="field">Anwendungs-ID (Client-ID) von Microsoft<input type="text" id="odClient" value="${esc(od.config.clientId || "")}" placeholder="z. B. 1a2b3c4d-…" autocomplete="off" autocapitalize="off" spellcheck="false"></label>
          <label class="field">Ordner in OneDrive<input type="text" id="odFolder" value="${esc(od.config.folder)}" autocomplete="off"></label>
          <p class="field">Umleitungs-URI für die Registrierung<code class="uri" id="odUri">${esc(od.redirectUri())}</code></p>
          <button class="primary full" id="odConnect">Mit OneDrive verbinden</button>
        `}
      </section>` : ""}
      <section class="card help">
        <h2>So aktualisierst du</h2>
        <p>Rezepte in Excel bearbeiten und speichern. Dann «Importieren», im OneDrive-Ordner «Rezepte» die <b>Rezepte.xlsx</b> antippen. Neue Fotos (R001.jpg, R001_02.jpg …) gleich mit auswählen. Fotos, die schon in der App sind, bleiben beim Import erhalten.</p>
        <p>Fotos, die du in der App aufnimmst, sicherst du oben mit «Neue Fotos in OneDrive sichern», dann sind sie auch für einen späteren Import im Ordner.</p>
      </section>
      ${state.warnings.length ? `
        <section class="card">
          <h2>Hinweise zur Excel-Datei</h2>
          <ul class="warnings">${state.warnings.map((w) => `<li>${esc(w)}</li>`).join("")}</ul>
        </section>` : ""}
      <section class="card">
        <button class="danger full" id="btnClear">Alle Rezepte und Fotos aus der App löschen</button>
        <p class="fine">Deine Excel-Datei und die Fotos in OneDrive bleiben davon unberührt.</p>
      </section>
    </div>
  `;
  document.getElementById("btnBack").onclick = () => { location.hash = ""; };
  document.getElementById("btnImport").onclick = () => importInput.click();
  document.getElementById("odConnect")?.addEventListener("click", () => {
    const clientId = document.getElementById("odClient").value.trim();
    const folder = document.getElementById("odFolder").value.trim().replace(/^\/+|\/+$/g, "") || "Rezepte";
    if (!/^[0-9a-f-]{36}$/i.test(clientId)) { toast("Die Client-ID sieht so aus: 8 4 4 4 12 Zeichen mit Bindestrichen."); return; }
    od.setConfig({ clientId, folder });
    od.login();
  });
  document.getElementById("odUri")?.addEventListener("click", async () => {
    try { await navigator.clipboard.writeText(od.redirectUri()); toast("Umleitungs-URI kopiert"); } catch {}
  });
  unsavedPhotos().then((files) => {
    const info = document.getElementById("unsavedInfo"), btn = document.getElementById("btnSaveAll");
    if (!info) return;
    info.textContent = files.length ? `${files.length} Foto${files.length > 1 ? "s" : ""} noch nicht gesichert: ${files.map((f) => f.name).join(", ")}` : "Alle Fotos sind gesichert.";
    btn.disabled = !files.length;
    btn.onclick = async () => {
      const list = await unsavedPhotos();
      if (await shareFiles(list)) { await markSaved(list.map((f) => f.name)); toast(`${list.length} Fotos übergeben`); renderSettings(); }
    };
  });
  document.getElementById("odSync")?.addEventListener("click", () => syncOneDrive({ manual: true }));
  document.getElementById("odAuto")?.addEventListener("change", (e) => od.setConfig({ auto: e.target.checked }));
  document.getElementById("odLogout")?.addEventListener("click", () => { od.logout(); renderSettings(); });
  document.getElementById("btnClear").onclick = async () => {
    if (!confirm("Wirklich alle Rezepte und Fotos aus der App löschen?")) return;
    await db.clearAll();
    for (const [id, ns] of state.photos) for (const n of ns) forgetURLs(id, n);
    Object.assign(state, { recipes: [], warnings: [], lastImport: null, photos: new Map(), sel: new Set() });
    saveSel();
    location.hash = "";
  };
}

// ---------- Bildschirm anlassen beim Kochen ----------

let wakeLock = null;
async function requestWakeLock() {
  if (wakeLock) return;
  try { wakeLock = await navigator.wakeLock?.request("screen"); wakeLock?.addEventListener?.("release", () => { wakeLock = null; }); } catch { wakeLock = null; }
}
function releaseWakeLock() {
  if (state.timers.length) return; // bei laufenden Timern anlassen
  wakeLock?.release().catch(() => {});
  wakeLock = null;
}
document.addEventListener("visibilitychange", () => {
  if (document.visibilityState === "visible") {
    if (route().view === "detail" || state.timers.length) requestWakeLock();
    renderTimers();
    if (od.isConnected() && od.config.auto && Date.now() - lastSync > 120000) syncOneDrive();
  }
});

// ---------- Symbole ----------

const icons = {
  import: `<svg viewBox="0 0 24 24"><path d="M12 3v12m0 0-4.5-4.5M12 15l4.5-4.5M4 17v2a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2v-2"/></svg>`,
  gear: `<svg viewBox="0 0 24 24"><circle cx="12" cy="12" r="3"/><path d="M19.4 15a1.7 1.7 0 0 0 .3 1.8l.1.1a2 2 0 1 1-2.8 2.8l-.1-.1a1.7 1.7 0 0 0-1.8-.3 1.7 1.7 0 0 0-1 1.5V21a2 2 0 1 1-4 0v-.1a1.7 1.7 0 0 0-1.1-1.5 1.7 1.7 0 0 0-1.8.3l-.1.1a2 2 0 1 1-2.8-2.8l.1-.1a1.7 1.7 0 0 0 .3-1.8 1.7 1.7 0 0 0-1.5-1H3a2 2 0 1 1 0-4h.1a1.7 1.7 0 0 0 1.5-1.1 1.7 1.7 0 0 0-.3-1.8l-.1-.1a2 2 0 1 1 2.8-2.8l.1.1a1.7 1.7 0 0 0 1.8.3H9a1.7 1.7 0 0 0 1-1.5V3a2 2 0 1 1 4 0v.1a1.7 1.7 0 0 0 1 1.5 1.7 1.7 0 0 0 1.8-.3l.1-.1a2 2 0 1 1 2.8 2.8l-.1.1a1.7 1.7 0 0 0-.3 1.8V9a1.7 1.7 0 0 0 1.5 1H21a2 2 0 1 1 0 4h-.1a1.7 1.7 0 0 0-1.5 1z"/></svg>`,
  book: `<svg viewBox="0 0 24 24"><path d="M4 19.5A2.5 2.5 0 0 1 6.5 17H20V3H6.5A2.5 2.5 0 0 0 4 5.5v14zM4 19.5A2.5 2.5 0 0 0 6.5 22H20v-5"/></svg>`,
  fork: `<svg viewBox="0 0 24 24"><path d="M7 2v9a2 2 0 0 0 2 2h0a2 2 0 0 0 2-2V2M9 13v9M17 2c-1.7 1.2-3 3.6-3 7v4h3v9"/></svg>`,
  camera: `<svg viewBox="0 0 24 24"><path d="M3 8a2 2 0 0 1 2-2h2.5l1.5-2h6l1.5 2H19a2 2 0 0 1 2 2v10a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2z"/><circle cx="12" cy="13" r="3.5"/></svg>`,
  filter: `<svg viewBox="0 0 24 24"><path d="M4 6h16M7 12h10M10 18h4"/></svg>`,
  clock: `<svg viewBox="0 0 24 24"><circle cx="12" cy="13" r="8"/><path d="M12 9v4l2.5 2M9.5 2h5"/></svg>`,
  star: `<svg viewBox="0 0 24 24"><path d="m12 3.5 2.6 5.3 5.9.9-4.3 4.1 1 5.8-5.2-2.7-5.2 2.7 1-5.8-4.3-4.1 5.9-.9z"/></svg>`,
  starFill: `<svg viewBox="0 0 24 24" class="filled"><path d="m12 3.5 2.6 5.3 5.9.9-4.3 4.1 1 5.8-5.2-2.7-5.2 2.7 1-5.8-4.3-4.1 5.9-.9z"/></svg>`,
  play: `<svg viewBox="0 0 24 24"><path d="M8 5.5v13l10-6.5z"/></svg>`,
  layout_rows: `<svg viewBox="0 0 24 24"><rect x="3.5" y="4.5" width="5" height="5" rx="1"/><rect x="3.5" y="14.5" width="5" height="5" rx="1"/><path d="M11.5 7h9M11.5 17h9"/></svg>`,
  layout_tiles: `<svg viewBox="0 0 24 24"><rect x="3.5" y="3.5" width="7" height="7" rx="1.5"/><rect x="13.5" y="3.5" width="7" height="7" rx="1.5"/><rect x="3.5" y="13.5" width="7" height="7" rx="1.5"/><rect x="13.5" y="13.5" width="7" height="7" rx="1.5"/></svg>`,
  layout_text: `<svg viewBox="0 0 24 24"><path d="M4 6h16M4 10h16M4 14h16M4 18h11"/></svg>`,
  layout_cards: `<svg viewBox="0 0 24 24"><rect x="3.5" y="3.5" width="17" height="10" rx="1.5"/><path d="M4 17h16M4 20.5h10"/></svg>`,
};

// ---------- Start ----------

window.addEventListener("hashchange", render);
window.addEventListener("popstate", render);

(async () => {
  try { await navigator.storage?.persist?.(); } catch {}
  await load();
  let justConnected = false;
  try { justConnected = await od.handleRedirect(); } catch (e) { toast("OneDrive-Anmeldung: " + e.message, 7000); }
  render();
  renderTimers();
  if (justConnected) { toast("Mit OneDrive verbunden"); syncOneDrive({ manual: true }); }
  else if (od.isConnected() && od.config.auto) syncOneDrive();
  else processUploads();
  if ("serviceWorker" in navigator) navigator.serviceWorker.register("./sw.js").catch(() => {});
})();
