// Wandelt die Blätter «Rezepte», «Zutaten», «Schritte» in Rezepte um.
// Spalten werden über die Überschrift gefunden – die Reihenfolge ist egal.

export const norm = (s) =>
  String(s).toLowerCase().normalize("NFD").replace(/[̀-ͯ]/g, "").replace(/[^a-z0-9]/g, "");

export function parseAmount(s) {
  const t = String(s || "").trim();
  if (!t) return null;
  const uni = { "½": 0.5, "¼": 0.25, "¾": 0.75, "⅓": 1 / 3, "⅔": 2 / 3 };
  if (t in uni) return uni[t];
  const n = t.replace(",", ".");
  if (/^-?\d+(\.\d+)?$/.test(n)) return Number(n);
  let total = 0;
  for (const part of n.split(/\s+/)) {
    if (/^\d+(\.\d+)?$/.test(part)) total += Number(part);
    else if (/^\d+\/\d+$/.test(part)) {
      const [a, b] = part.split("/").map(Number);
      if (!b) return null;
      total += a / b;
    } else return null;
  }
  return total > 0 ? total : null;
}

function table(raw) {
  const header = {};
  const rows = [];
  const hi = raw.findIndex((r) => r && r.some((c) => c));
  if (hi < 0) return { rows, value: () => "" };
  raw[hi].forEach((h, i) => { if (h) header[norm(h)] = i; });
  for (let r = hi + 1; r < raw.length; r++) {
    if (raw[r] && raw[r].some((c) => c)) rows.push({ line: r + 1, cells: raw[r] });
  }
  const value = (cells, keys) => {
    for (const k of keys) {
      const i = header[norm(k)];
      if (i !== undefined && cells[i]) return cells[i];
    }
    return "";
  };
  return { rows, value };
}

function findSheet(sheets, names) {
  const wanted = names.map(norm);
  const key = Object.keys(sheets).find((k) => wanted.includes(norm(k)));
  return key ? sheets[key] : null;
}

export function importRecipes(sheets) {
  const rezepte = findSheet(sheets, ["Rezepte", "Rezept"]);
  if (!rezepte) throw new Error("Das Blatt «Rezepte» fehlt in der Excel-Datei.");
  const warnings = [];
  const recipes = [];
  const byId = new Map();
  const byTitle = new Map();

  const rt = table(rezepte);
  for (const { line, cells } of rt.rows) {
    const title = rt.value(cells, ["Titel", "Name", "Rezept"]);
    let id = rt.value(cells, ["ID", "Nr", "Rezept-ID"]);
    if (!id && !title) continue;
    if (!title) warnings.push(`Rezepte, Zeile ${line}: Titel fehlt.`);
    if (!id) id = title;
    if (byId.has(norm(id))) {
      warnings.push(`Rezepte, Zeile ${line}: ID «${id}» kommt doppelt vor – übersprungen.`);
      continue;
    }
    const recipe = {
      id,
      title: title || id,
      category: rt.value(cells, ["Kategorie"]),
      servings: parseAmount(rt.value(cells, ["Portionen", "Personen"])),
      unit: rt.value(cells, ["Portionen-Einheit", "Einheit Portionen", "Mengenbasis"]),
      time: rt.value(cells, ["Zeit", "Zubereitungszeit", "Dauer"]),
      photoFile: rt.value(cells, ["Foto", "Bild", "Fotodatei"]),
      tags: rt.value(cells, ["Tags", "Stichworte", "Schlagworte"]).split(/[,;]/).map((s) => s.trim()).filter(Boolean),
      source: rt.value(cells, ["Quelle", "Link"]),
      notes: rt.value(cells, ["Notizen", "Bemerkungen", "Tipps"]),
      ingredients: [],
      steps: [],
    };
    byId.set(norm(id), recipe);
    byTitle.set(norm(recipe.title), recipe);
    recipes.push(recipe);
  }
  const find = (ref) => byId.get(norm(ref)) || byTitle.get(norm(ref));

  const zt = findSheet(sheets, ["Zutaten"]);
  if (zt) {
    const t = table(zt);
    for (const { line, cells } of t.rows) {
      const ref = t.value(cells, ["Rezept-ID", "RezeptID", "ID", "Rezept"]);
      const name = t.value(cells, ["Zutat", "Zutaten", "Name"]);
      if (!ref && !name) continue;
      const r = find(ref);
      if (!r) { warnings.push(`Zutaten, Zeile ${line}: Rezept «${ref}» nicht gefunden.`); continue; }
      const amountText = t.value(cells, ["Menge", "Anzahl"]);
      r.ingredients.push({
        group: t.value(cells, ["Gruppe", "Abschnitt"]),
        amount: parseAmount(amountText),
        amountText,
        unit: t.value(cells, ["Einheit"]),
        name,
        main: !!t.value(cells, ["Anpassbar", "Hauptzutat"]),
      });
    }
  }

  const st = findSheet(sheets, ["Schritte", "Zubereitung"]);
  if (st) {
    const t = table(st);
    const collected = new Map();
    for (const { line, cells } of t.rows) {
      const ref = t.value(cells, ["Rezept-ID", "RezeptID", "ID", "Rezept"]);
      const text = t.value(cells, ["Schritt", "Beschreibung", "Anleitung", "Text"]);
      if (!ref && !text) continue;
      const r = find(ref);
      if (!r) { warnings.push(`Schritte, Zeile ${line}: Rezept «${ref}» nicht gefunden.`); continue; }
      const nr = Number(t.value(cells, ["Nr", "Nummer", "Reihenfolge"]));
      if (!collected.has(r)) collected.set(r, []);
      collected.get(r).push({ order: isFinite(nr) && nr ? nr : line, line, text });
    }
    for (const [r, steps] of collected) {
      r.steps = steps.sort((a, b) => a.order - b.order || a.line - b.line).map((s) => s.text).filter(Boolean);
    }
  }
  // Optionales Blatt «Tags»: Gruppe → Tag (für die Farben in der App)
  const tagGroups = {};
  const groups = [];
  const tg = findSheet(sheets, ["Tags"]);
  if (tg) {
    const t = table(tg);
    for (const { cells } of t.rows) {
      const g = t.value(cells, ["Gruppe"]);
      const tag = t.value(cells, ["Tag"]);
      if (!g || !tag) continue;
      if (!groups.includes(g)) groups.push(g);
      tagGroups[tag.toLowerCase()] = groups.indexOf(g) + 1;
    }
  }
  return { recipes, warnings, tagGroups, groups };
}
