// Liest .xlsx-Dateien ohne Fremd-Bibliotheken.
// Eine .xlsx ist ein ZIP-Archiv mit XML-Dateien.

async function unzip(buffer) {
  const bytes = new Uint8Array(buffer);
  const dv = new DataView(buffer);
  const u16 = (o) => dv.getUint16(o, true);
  const u32 = (o) => dv.getUint32(o, true);

  let eocd = -1;
  for (let i = bytes.length - 22; i >= Math.max(0, bytes.length - 22 - 65535); i--) {
    if (u32(i) === 0x06054b50) { eocd = i; break; }
  }
  if (eocd < 0) throw new Error("Die Datei ist keine gültige Excel-Datei (.xlsx).");

  const count = u16(eocd + 10);
  let p = u32(eocd + 16);
  const entries = {};
  const dec = new TextDecoder();
  for (let n = 0; n < count; n++) {
    if (u32(p) !== 0x02014b50) throw new Error("Excel-Datei ist beschädigt.");
    const method = u16(p + 10), csize = u32(p + 20);
    const nameLen = u16(p + 28), extraLen = u16(p + 30), commentLen = u16(p + 32);
    const offset = u32(p + 42);
    const name = dec.decode(bytes.subarray(p + 46, p + 46 + nameLen));
    entries[name.replace(/^\//, "")] = { method, csize, offset };
    p += 46 + nameLen + extraLen + commentLen;
  }

  return {
    has: (name) => name.replace(/^\//, "") in entries,
    async text(name) {
      const e = entries[name.replace(/^\//, "")];
      if (!e) throw new Error("In der Excel-Datei fehlt: " + name);
      const start = e.offset + 30 + u16(e.offset + 26) + u16(e.offset + 28);
      const raw = bytes.slice(start, start + e.csize);
      if (e.method === 0) return dec.decode(raw);
      if (e.method !== 8) throw new Error("Nicht unterstützte Komprimierung.");
      const stream = new Blob([raw]).stream().pipeThrough(new DecompressionStream("deflate-raw"));
      return await new Response(stream).text();
    },
  };
}

function parseXML(text) {
  return new DOMParser().parseFromString(text, "application/xml");
}

// Elemente nach lokalem Namen (unabhängig von Namespace-Präfixen)
function els(node, local) {
  return Array.from(node.getElementsByTagNameNS("*", local));
}
function kids(node, local) {
  return Array.from(node.children).filter((c) => c.localName === local);
}
function textOf(node) {
  // Text aller <t>, ohne Lautschrift <rPh>
  if (!node) return "";
  if (node.localName === "t") return node.textContent;
  let s = "";
  for (const c of node.children) if (c.localName !== "rPh") s += textOf(c);
  return s;
}

function colIndex(ref) {
  const m = /^[A-Za-z]+/.exec(ref || "");
  if (!m) return null;
  let n = 0;
  for (const ch of m[0].toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n - 1;
}

function normNumber(s) {
  const d = Number(s);
  if (s === "" || !isFinite(d)) return s;
  if (Number.isInteger(d)) return String(d);
  return String(parseFloat(d.toFixed(6)));
}

/** Liefert { Blattname: [[Zellen als Text]] } */
export async function readWorkbook(buffer) {
  const zip = await unzip(buffer);

  let shared = [];
  if (zip.has("xl/sharedStrings.xml")) {
    const doc = parseXML(await zip.text("xl/sharedStrings.xml"));
    shared = els(doc, "si").map(textOf);
  }

  const targets = {};
  if (zip.has("xl/_rels/workbook.xml.rels")) {
    const rels = parseXML(await zip.text("xl/_rels/workbook.xml.rels"));
    for (const r of els(rels, "Relationship")) targets[r.getAttribute("Id")] = r.getAttribute("Target");
  }

  const wb = parseXML(await zip.text("xl/workbook.xml"));
  const RNS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  const sheets = {};
  const sheetEls = els(wb, "sheet");
  for (let i = 0; i < sheetEls.length; i++) {
    const s = sheetEls[i];
    const name = s.getAttribute("name");
    const rid = s.getAttributeNS(RNS, "id") || s.getAttribute("r:id");
    let path = `xl/worksheets/sheet${i + 1}.xml`;
    const t = rid && targets[rid];
    if (t) path = t.startsWith("/") ? t.slice(1) : "xl/" + t;
    if (!zip.has(path)) continue;
    sheets[name] = readSheet(parseXML(await zip.text(path)), shared);
  }
  return sheets;
}

function readSheet(doc, shared) {
  const rows = [];
  let nextRow = 0;
  for (const row of els(doc, "row")) {
    const r = (parseInt(row.getAttribute("r"), 10) || nextRow + 1) - 1;
    nextRow = r + 1;
    let nextCol = 0;
    for (const c of kids(row, "c")) {
      const col = colIndex(c.getAttribute("r")) ?? nextCol;
      nextCol = col + 1;
      const type = c.getAttribute("t") || "n";
      const v = kids(c, "v")[0];
      let value;
      if (type === "s") value = shared[parseInt(v?.textContent, 10)] ?? "";
      else if (type === "inlineStr") value = textOf(kids(c, "is")[0]);
      else if (type === "b") value = v?.textContent === "1" ? "WAHR" : "FALSCH";
      else if (type === "str" || type === "e") value = v?.textContent ?? "";
      else value = normNumber((v?.textContent ?? "").trim());
      value = value.replace(/_x000D_/g, "").trim();
      if (value) {
        rows[r] = rows[r] || [];
        rows[r][col] = value;
      }
    }
  }
  return Array.from(rows, (r) => Array.from(r || [], (x) => x ?? ""));
}
