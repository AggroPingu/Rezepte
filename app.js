import { readWorkbook } from "./xlsx.js";
import { importRecipes } from "./importer.js";
import * as db from "./db.js";

const state = {
  recipes: [],
  warnings: [],
  lastImport: null,
  photoIds: new Set(),
  search: "",
  category: null,
};
const thumbURLs = new Map();
const app = document.getElementById("app");
const importInput = document.getElementById("importInput");
const photoInput = document.getElementById("photoInput");

// ---------- Hilfsfunktionen ----------

const esc = (s) =>
  String(s ?? "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));

function fmtAmount(v) {
  if (!isFinite(v) || v <= 0) return "";
  if (v >= 50) return String(Math.round(v));
  const whole = Math.floor(v);
  const frac = v - whole;
  if (frac < 0.01) return String(whole);
  if (frac > 0.99) return String(whole + 1);
  if (whole < 10) {
    for (const [f, sym] of [[0.25, "¼"], [1 / 3, "⅓"], [0.5, "½"], [2 / 3, "⅔"], [0.75, "¾"]]) {
      if (Math.abs(frac - f) < 0.02) return whole ? `${whole}${sym}` : sym;
    }
  }
  return v.toLocaleString("de-CH", { maximumFractionDigits: v < 10 ? 2 : 1 });
}

const timeText = (r) => (!r.time ? "" : /^\d+([.,]\d+)?$/.test(r.time) ? `${r.time} Min.` : r.time);
const subtitle = (r) => [r.category, timeText(r)].filter(Boolean).join(" · ");

function matches(r, q) {
  q = q.trim().toLowerCase();
  if (!q) return true;
  const has = (s) => String(s).toLowerCase().includes(q);
  return has(r.title) || has(r.category) || r.tags.some(has) || r.ingredients.some((i) => has(i.name));
}

function categories() {
  return [...new Set(state.recipes.map((r) => r.category).filter(Boolean))].sort((a, b) => a.localeCompare(b, "de"));
}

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

async function photoURL(id, kind) {
  const key = `${id}|${kind}`;
  if (thumbURLs.has(key)) return thumbURLs.get(key);
  const p = await db.getPhoto(id);
  if (!p) return null;
  const url = URL.createObjectURL(p[kind]);
  thumbURLs.set(key, url);
  return url;
}

function forgetPhotoURLs(id) {
  for (const kind of ["thumb", "full"]) {
    const key = `${id}|${kind}`;
    if (thumbURLs.has(key)) { URL.revokeObjectURL(thumbURLs.get(key)); thumbURLs.delete(key); }
  }
}

async function resizeImage(file, maxPx) {
  const url = URL.createObjectURL(file);
  try {
    const img = new Image();
    img.src = url;
    await img.decode();
    const scale = Math.min(1, maxPx / Math.max(img.naturalWidth, img.naturalHeight));
    const w = Math.round(img.naturalWidth * scale);
    const h = Math.round(img.naturalHeight * scale);
    const canvas = document.createElement("canvas");
    canvas.width = w;
    canvas.height = h;
    canvas.getContext("2d").drawImage(img, 0, 0, w, h);
    return await new Promise((res) => canvas.toBlob(res, "image/jpeg", 0.85));
  } finally {
    URL.revokeObjectURL(url);
  }
}

async function storePhoto(id, file) {
  const full = await resizeImage(file, 1600);
  const thumb = await resizeImage(file, 300);
  await db.setPhoto(id, { full, thumb });
  forgetPhotoURLs(id);
  state.photoIds.add(id);
}

// ---------- Laden & Import ----------

async function load() {
  state.recipes = (await db.getKV("recipes")) || [];
  state.warnings = (await db.getKV("warnings")) || [];
  state.lastImport = (await db.getKV("lastImport")) || null;
  state.photoIds = new Set(await db.photoKeys());
}

async function saveRecipes() {
  await db.setKV("recipes", state.recipes);
  await db.setKV("warnings", state.warnings);
  await db.setKV("lastImport", state.lastImport);
}

const isImage = (f) => f.type.startsWith("image/") || /\.(jpe?g|png|heic|heif|webp)$/i.test(f.name);
const baseName = (n) => n.toLowerCase().replace(/\.[^.]+$/, "");

async function handleImport(files) {
  if (!files.length) return;
  busy(true);
  try {
    const excel = files.filter((f) => /\.xlsx$/i.test(f.name) && !f.name.startsWith("~$"));
    const images = files.filter(isImage);
    const notes = [];

    if (excel.length) {
      const sheets = await readWorkbook(await excel[0].arrayBuffer());
      const result = importRecipes(sheets);
      state.recipes = result.recipes;
      state.warnings = result.warnings;
      state.lastImport = Date.now();
      await saveRecipes();
      // Fotos von gelöschten Rezepten entfernen
      const ids = new Set(state.recipes.map((r) => r.id));
      for (const id of [...state.photoIds]) {
        if (!ids.has(id)) { await db.deletePhoto(id); state.photoIds.delete(id); forgetPhotoURLs(id); }
      }
      notes.push(`${state.recipes.length} Rezepte importiert`);
    }

    if (images.length) {
      const byBase = new Map(images.map((f) => [baseName(f.name), f]));
      const used = new Set();
      for (const r of state.recipes) {
        const f = (r.photoFile && byBase.get(baseName(r.photoFile))) || byBase.get(r.id.toLowerCase());
        if (f) {
          busy(true, `Foto für «${r.title}» …`);
          await storePhoto(r.id, f);
          used.add(f);
        }
      }
      notes.push(`${used.size} Fotos zugeordnet`);
      const unused = images.length - used.size;
      if (unused) notes.push(`${unused} Fotos ohne passendes Rezept`);
    }
    if (!excel.length && !images.length) notes.push("Keine Excel-Datei oder Fotos gewählt");
    toast(notes.join(" · "));
    if (state.warnings.length && excel.length) toast(notes.join(" · ") + ` · ${state.warnings.length} Hinweise (siehe Einstellungen)`, 5000);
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

let photoTarget = null;
photoInput.addEventListener("change", async () => {
  const file = photoInput.files[0];
  photoInput.value = "";
  if (!file || !photoTarget) return;
  busy(true, "Foto wird gespeichert …");
  try {
    await storePhoto(photoTarget, file);
  } catch (e) {
    toast("Foto konnte nicht gelesen werden.");
  } finally {
    busy(false);
    render();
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
  const cats = categories();
  if (state.category && !cats.includes(state.category)) state.category = null;

  app.innerHTML = `
    <header class="bar">
      <h1>Rezepte</h1>
      <div class="bar-actions">
        <button class="icon-btn" id="btnImport" aria-label="Importieren">${icons.import}</button>
        <a class="icon-btn" href="#/einstellungen" aria-label="Einstellungen">${icons.gear}</a>
      </div>
    </header>
    ${state.recipes.length ? `
      <div class="search-wrap">
        <input id="search" type="search" placeholder="Rezept oder Zutat suchen" value="${esc(state.search)}" autocomplete="off">
      </div>
      ${cats.length ? `<div class="chips">
        <button class="chip ${state.category ? "" : "active"}" data-cat="">Alle</button>
        ${cats.map((c) => `<button class="chip ${c === state.category ? "active" : ""}" data-cat="${esc(c)}">${esc(c)}</button>`).join("")}
      </div>` : ""}
      <ul class="list" id="list"></ul>
    ` : `
      <div class="empty">
        <div class="empty-icon">${icons.book}</div>
        <h2>Willkommen</h2>
        <p>Tippe auf «Importieren» und wähle in der Dateien-App deine <b>Rezepte.xlsx</b> und die Fotos aus dem Ordner «Fotos» – mehrere Dateien auf einmal sind möglich.</p>
        <button class="primary" id="btnImport2">Importieren</button>
      </div>
    `}
  `;

  document.getElementById("btnImport").onclick = () => importInput.click();
  document.getElementById("btnImport2")?.addEventListener("click", () => importInput.click());

  const search = document.getElementById("search");
  if (search) {
    search.oninput = () => { state.search = search.value; renderItems(); };
  }
  app.querySelectorAll(".chip").forEach((b) => {
    b.onclick = () => {
      state.category = b.dataset.cat || null;
      app.querySelectorAll(".chip").forEach((x) => x.classList.toggle("active", x === b));
      renderItems();
    };
  });
  renderItems();
}

function renderItems() {
  const list = document.getElementById("list");
  if (!list) return;
  const items = state.recipes
    .filter((r) => (!state.category || r.category === state.category) && matches(r, state.search))
    .sort((a, b) => a.title.localeCompare(b.title, "de"));

  if (!items.length) {
    list.innerHTML = `<li class="none">Keine Rezepte gefunden.</li>`;
    return;
  }
  list.innerHTML = items.map((r) => `
    <li>
      <a class="row" href="#/r/${encodeURIComponent(r.id)}" data-id="${esc(r.id)}">
        <div class="thumb">${state.photoIds.has(r.id) ? `<img alt="" data-photo="${esc(r.id)}">` : icons.fork}</div>
        <div class="row-text">
          <div class="row-title">${esc(r.title)}</div>
          ${subtitle(r) ? `<div class="row-sub">${esc(subtitle(r))}</div>` : ""}
        </div>
        <div class="chev">›</div>
      </a>
    </li>`).join("");

  list.querySelectorAll("a.row").forEach((a) => {
    a.addEventListener("click", (e) => {
      e.preventDefault();
      history.pushState({ fromList: true }, "", a.getAttribute("href"));
      render();
      window.scrollTo(0, 0);
    });
  });
  list.querySelectorAll("img[data-photo]").forEach(async (img) => {
    img.src = (await photoURL(img.dataset.photo, "thumb")) || "";
  });
}

function renderDetail(r) {
  let servings = r.servings || 1;
  const checked = new Set();
  const factor = () => (r.servings ? servings / r.servings : 1);
  const hasPhoto = state.photoIds.has(r.id);

  const groups = [];
  r.ingredients.forEach((ing, i) => {
    const last = groups[groups.length - 1];
    if (last && last.name === ing.group) last.items.push({ i, ing });
    else groups.push({ name: ing.group, items: [{ i, ing }] });
  });

  const amount = (ing) => {
    const a = ing.amount != null ? fmtAmount(ing.amount * factor()) : ing.amountText;
    return [a, ing.unit].filter(Boolean).join(" ");
  };

  const isLink = /^https?:\/\//i.test(r.source);

  app.innerHTML = `
    <div class="detail">
      <div class="hero ${hasPhoto ? "" : "no-photo"}">
        ${hasPhoto ? `<img id="heroImg" alt="">` : `<div class="hero-placeholder">${icons.fork}</div>`}
        <button class="hero-btn back" id="btnBack" aria-label="Zurück">‹</button>
        <button class="hero-btn photo" id="btnPhoto" aria-label="Foto ändern">${icons.camera}</button>
      </div>
      <div class="content">
        <h1 class="title">${esc(r.title)}</h1>
        ${subtitle(r) ? `<p class="sub">${esc(subtitle(r))}</p>` : ""}
        ${r.tags.length ? `<p class="tags">${r.tags.map((t) => `<span>#${esc(t)}</span>`).join(" ")}</p>` : ""}

        ${r.servings ? `
          <div class="servings">
            <button class="step" id="minus" aria-label="Weniger">−</button>
            <span id="servText"></span>
            <button class="step" id="plus" aria-label="Mehr">+</button>
          </div>` : ""}

        ${r.ingredients.length ? `
          <section>
            <h2>Zutaten</h2>
            ${groups.map((g) => `
              ${g.name ? `<h3>${esc(g.name)}</h3>` : ""}
              <ul class="ingredients">
                ${g.items.map(({ i, ing }) => `
                  <li data-i="${i}">
                    <span class="check"></span>
                    <span class="amt" data-amt="${i}">${esc(amount(ing))}</span>
                    <span class="name">${esc(ing.name)}</span>
                  </li>`).join("")}
              </ul>`).join("")}
          </section>` : ""}

        ${r.steps.length ? `
          <section>
            <h2>Zubereitung</h2>
            <ol class="steps">
              ${r.steps.map((s, i) => `<li><span class="num">${i + 1}</span><p>${esc(s)}</p></li>`).join("")}
            </ol>
          </section>` : ""}

        ${r.notes ? `<section><h2>Notizen</h2><p class="pre">${esc(r.notes)}</p></section>` : ""}
        ${r.source ? `<section><h2>Quelle</h2><p class="source">${isLink
          ? `<a href="${esc(r.source)}" target="_blank" rel="noopener">${esc(r.source)}</a>`
          : esc(r.source)}</p></section>` : ""}
      </div>
    </div>
  `;

  if (hasPhoto) photoURL(r.id, "full").then((u) => { const img = document.getElementById("heroImg"); if (img && u) img.src = u; });

  document.getElementById("btnBack").onclick = goBack;
  document.getElementById("btnPhoto").onclick = () => { photoTarget = r.id; photoInput.click(); };

  const updateServings = () => {
    const t = document.getElementById("servText");
    if (t) t.textContent = `${fmtAmount(servings)} ${servings === 1 ? "Portion" : "Portionen"}`;
    r.ingredients.forEach((ing, i) => {
      const el = app.querySelector(`[data-amt="${i}"]`);
      if (el) el.textContent = amount(ing);
    });
  };
  document.getElementById("minus")?.addEventListener("click", () => { if (servings > 1) { servings -= 1; updateServings(); } });
  document.getElementById("plus")?.addEventListener("click", () => { if (servings < 99) { servings += 1; updateServings(); } });
  updateServings();

  app.querySelectorAll(".ingredients li").forEach((li) => {
    li.onclick = () => {
      const i = Number(li.dataset.i);
      if (checked.has(i)) checked.delete(i); else checked.add(i);
      li.classList.toggle("done", checked.has(i));
    };
  });

  requestWakeLock();
}

function renderSettings() {
  const date = state.lastImport ? new Date(state.lastImport).toLocaleString("de-CH", { dateStyle: "medium", timeStyle: "short" }) : "–";
  app.innerHTML = `
    <header class="bar">
      <button class="text-btn" id="btnBack">‹ Rezepte</button>
      <h1 class="small">Einstellungen</h1>
      <span></span>
    </header>
    <div class="settings">
      <section class="card">
        <div class="kv"><span>Rezepte</span><b>${state.recipes.length}</b></div>
        <div class="kv"><span>Mit Foto</span><b>${state.recipes.filter((r) => state.photoIds.has(r.id)).length}</b></div>
        <div class="kv"><span>Letzter Import</span><b>${esc(date)}</b></div>
        <button class="primary full" id="btnImport">Excel und Fotos importieren</button>
      </section>
      <section class="card help">
        <h2>So aktualisierst du</h2>
        <p>Rezepte in Excel bearbeiten und speichern. Dann hier «Importieren», in der Dateien-App den Ordner «Rezepte» öffnen und die <b>Rezepte.xlsx</b> antippen. Neue oder geänderte Fotos kannst du gleich mit auswählen – Fotos, die schon in der App sind, bleiben erhalten.</p>
        <p>Ein Foto kannst du auch direkt im Rezept mit dem Kamera-Knopf setzen.</p>
      </section>
      ${state.warnings.length ? `
        <section class="card">
          <h2>Hinweise zur Excel-Datei</h2>
          <ul class="warnings">${state.warnings.map((w) => `<li>${esc(w)}</li>`).join("")}</ul>
        </section>` : ""}
      <section class="card">
        <button class="danger full" id="btnClear">Alle Rezepte und Fotos aus der App löschen</button>
        <p class="fine">Deine Excel-Datei und die Fotos in iCloud bleiben davon unberührt.</p>
      </section>
    </div>
  `;
  document.getElementById("btnBack").onclick = () => { location.hash = ""; };
  document.getElementById("btnImport").onclick = () => importInput.click();
  document.getElementById("btnClear").onclick = async () => {
    if (!confirm("Wirklich alle Rezepte und Fotos aus der App löschen?")) return;
    await db.clearAll();
    for (const id of state.photoIds) forgetPhotoURLs(id);
    Object.assign(state, { recipes: [], warnings: [], lastImport: null, photoIds: new Set() });
    location.hash = "";
  };
}

// ---------- Bildschirm anlassen beim Kochen ----------

let wakeLock = null;
async function requestWakeLock() {
  try { wakeLock = await navigator.wakeLock?.request("screen"); } catch { wakeLock = null; }
}
function releaseWakeLock() {
  wakeLock?.release().catch(() => {});
  wakeLock = null;
}
document.addEventListener("visibilitychange", () => {
  if (document.visibilityState === "visible" && route().view === "detail") requestWakeLock();
});

// ---------- Symbole ----------

const icons = {
  import: `<svg viewBox="0 0 24 24"><path d="M12 3v12m0 0-4.5-4.5M12 15l4.5-4.5M4 17v2a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2v-2"/></svg>`,
  gear: `<svg viewBox="0 0 24 24"><circle cx="12" cy="12" r="3"/><path d="M19.4 15a1.7 1.7 0 0 0 .3 1.8l.1.1a2 2 0 1 1-2.8 2.8l-.1-.1a1.7 1.7 0 0 0-1.8-.3 1.7 1.7 0 0 0-1 1.5V21a2 2 0 1 1-4 0v-.1a1.7 1.7 0 0 0-1.1-1.5 1.7 1.7 0 0 0-1.8.3l-.1.1a2 2 0 1 1-2.8-2.8l.1-.1a1.7 1.7 0 0 0 .3-1.8 1.7 1.7 0 0 0-1.5-1H3a2 2 0 1 1 0-4h.1a1.7 1.7 0 0 0 1.5-1.1 1.7 1.7 0 0 0-.3-1.8l-.1-.1a2 2 0 1 1 2.8-2.8l.1.1a1.7 1.7 0 0 0 1.8.3H9a1.7 1.7 0 0 0 1-1.5V3a2 2 0 1 1 4 0v.1a1.7 1.7 0 0 0 1 1.5 1.7 1.7 0 0 0 1.8-.3l.1-.1a2 2 0 1 1 2.8 2.8l-.1.1a1.7 1.7 0 0 0-.3 1.8V9a1.7 1.7 0 0 0 1.5 1H21a2 2 0 1 1 0 4h-.1a1.7 1.7 0 0 0-1.5 1z"/></svg>`,
  book: `<svg viewBox="0 0 24 24"><path d="M4 19.5A2.5 2.5 0 0 1 6.5 17H20V3H6.5A2.5 2.5 0 0 0 4 5.5v14zM4 19.5A2.5 2.5 0 0 0 6.5 22H20v-5"/></svg>`,
  fork: `<svg viewBox="0 0 24 24"><path d="M7 2v9a2 2 0 0 0 2 2h0a2 2 0 0 0 2-2V2M9 13v9M17 2c-1.7 1.2-3 3.6-3 7v4h3v9"/></svg>`,
  camera: `<svg viewBox="0 0 24 24"><path d="M3 8a2 2 0 0 1 2-2h2.5l1.5-2h6l1.5 2H19a2 2 0 0 1 2 2v10a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2z"/><circle cx="12" cy="13" r="3.5"/></svg>`,
};

// ---------- Start ----------

window.addEventListener("hashchange", render);
window.addEventListener("popstate", render);

(async () => {
  try { await navigator.storage?.persist?.(); } catch {}
  await load();
  render();
  if ("serviceWorker" in navigator) navigator.serviceWorker.register("./sw.js").catch(() => {});
})();
