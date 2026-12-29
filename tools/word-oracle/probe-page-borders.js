// probe-page-borders.js — gdzie prawdziwy Word stawia ramkę strony (w:pgBorders): PDF z Worda → położenie
// i grubość linii w punktach, liczone z pikseli (288 dpi = 4 px na punkt). Wzór dla app/page-borders.js.
//   WORD_DIR=<folder ze zgodą Worda> node tools/word-oracle/probe-page-borders.js [przypadek …]
const fs = require("fs");
const path = require("path");
const { execFile } = require("child_process");
const { promisify } = require("util");
const JSZip = require("jszip");
const { buildDocx, W } = require("./build-docx");
const { withDocument, DIR } = require("./word");

const DPI = 288, PX = DPI / 72;
const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const CT = "application/vnd.openxmlformats-officedocument.wordprocessingml";
const side = (s, o) => `<w:${s} w:val="${o.val || "single"}" w:sz="${o.sz ?? 8}" w:space="${o.space ?? 24}" w:color="${o.color || "FF0000"}"${o.extra || ""}/>`;
const borders = (attrs, o = {}, sides = ["top", "left", "bottom", "right"]) => `<w:pgBorders ${attrs}>${sides.map((s) => side(s, o)).join("")}</w:pgBorders>`;
const sect = (inner, bdr, type = "", first = false) => `<w:sectPr>${inner}${type ? `<w:type w:val="${type}"/>` : ""}<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1417" w:right="1417" w:bottom="1417" w:left="1417" w:header="708" w:footer="708" w:gutter="0"/>${bdr}${first ? "<w:titlePg/>" : ""}</w:sectPr>`;
const brk = '<w:p><w:r><w:br w:type="page"/></w:r></w:p>';
const endSect = (s) => `<w:p><w:pPr>${s}</w:pPr></w:p>`;
const table = () => `<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="9000"/></w:tblGrid>${Array.from({ length: 22 }, (_, i) => `<w:tr><w:trPr><w:cantSplit/><w:trHeight w:val="900" w:hRule="exact"/></w:trPr><w:tc><w:tcPr><w:tcW w:w="9000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>Wiersz ${i + 1}</w:t></w:r></w:p></w:tc></w:tr>`).join("")}</w:tbl>`;
const PAGE = 'w:offsetFrom="page"', TEXT = 'w:offsetFrom="text"';
const hf = { headerX: 1 };
const CASES = {
  "page-24": { bdr: borders(PAGE) },
  "page-0": { bdr: borders(PAGE, { space: 0 }) },
  "page-24-sz48": { bdr: borders(PAGE, { sz: 48 }) },
  "page-24-double-sz4": { bdr: borders(PAGE, { val: "double", sz: 4 }) },
  "page-24-double-sz24": { bdr: borders(PAGE, { val: "double", sz: 24 }) },
  "page-24-dashed-sz12": { bdr: borders(PAGE, { val: "dashed", sz: 12 }) },
  "page-24-dotted-sz12": { bdr: borders(PAGE, { val: "dotted", sz: 12 }) },
  "text-0": { bdr: borders(TEXT, { space: 0 }) },
  "text-24-sz48": { bdr: borders(TEXT, { sz: 48 }) },
  "text-domyslne": { bdr: borders('w:display="allPages"', { space: 4 }) },
  "text-4-hf": { bdr: borders(TEXT, { space: 4 }), hf },
  "text-4-hf-nie-otaczaj": { plik: 2, bdr: borders(TEXT, { space: 4 }), hf, settings: '<w:bordersDoNotSurroundHeader/><w:bordersDoNotSurroundFooter/>' },
  "page-24-hf": { bdr: borders(PAGE), hf },
  "gora-lewa": { bdr: borders(PAGE, {}, ["top", "left"]) },
  "cien": { bdr: borders(PAGE, { sz: 16, extra: ' w:shadow="1"' }) },
  "pierwsza": { bdr: borders(`${PAGE} w:display="firstPage"`), body: ["A", brk, "B", brk, "C"] },
  "bez-pierwszej": { bdr: borders(`${PAGE} w:display="notFirstPage"`), body: ["A", brk, "B", brk, "C"] },
  "sekcje": { bdr: "", body: ["A", brk, "B", endSect(sect("", borders(PAGE))), "C", brk, "D"] },
  "sekcja2-pierwsza": { bdr: borders(`${PAGE} w:display="firstPage"`), body: ["A", brk, "B", endSect(sect("", "")), "C", brk, "D"] },
  "ciagla": { bdr: borders(PAGE, { color: "0000FF" }), type: "continuous", body: ["A", endSect(sect("", borders(PAGE))), "B", brk, "C"] },
  "ciagla-pierwsza": { plik: 2, bdr: borders(`${PAGE} w:display="firstPage"`), type: "continuous", body: ["A", endSect(sect("", "")), "B", brk, "C", brk, "D"] },
  "ciagla-bez-pierwszej": { plik: 2, bdr: borders(`${PAGE} w:display="notFirstPage"`), type: "continuous", body: ["A", endSect(sect("", "")), "B", brk, "C", brk, "D"] },
  "cien-tekst": { plik: 2, bdr: borders(TEXT, { sz: 16, space: 4, extra: ' w:shadow="1"' }) },
  "cien-podwojna": { plik: 2, bdr: borders(PAGE, { val: "double", sz: 16, extra: ' w:shadow="1"' }) },
  "cien-gora-dol": { plik: 2, bdr: borders(PAGE, { sz: 16, extra: ' w:shadow="1"' }, ["top", "bottom"]) },
  // sekcja ciągła od tabeli: jej wiersze przechodzą na stronę 2, a sekcja zaczęła się na 1
  "ciagla-tabela-pierwsza": { plik: 3, stron: 2, bdr: borders(`${PAGE} w:display="firstPage"`), type: "continuous", body: ["A", endSect(sect("", "")), table()] },
  "ciagla-tabela-bez-pierwszej": { plik: 3, stron: 2, bdr: borders(`${PAGE} w:display="notFirstPage"`), type: "continuous", body: ["A", endSect(sect("", "")), table()] },
  // inna pierwsza strona: pusty nagłówek i stopka na 1, z tekstem od 2
  "inna-pierwsza-text-4": { plik: 3, stron: 2, bdr: borders(TEXT, { space: 4 }), hf: { ...hf, first: true }, body: ["A", brk, "B"] },
  "ciagla-bez-w-pierwszej": { bdr: borders(PAGE), type: "continuous", body: ["A", endSect(sect("", "")), "B", brk, "C"] },
};

const part = (tag, txt) => `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:${tag} ${W}><w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:t>${txt}</w:t></w:r></w:p></w:${tag}>`;
const HF = { "header1.xml": { type: `${CT}.header+xml`, rel: `${REL}/header`, xml: part("hdr", "Naglowek") }, "footer1.xml": { type: `${CT}.footer+xml`, rel: `${REL}/footer`, xml: part("ftr", "Stopka") },
  "header2.xml": { type: `${CT}.header+xml`, rel: `${REL}/header`, xml: part("hdr", "") }, "footer2.xml": { type: `${CT}.footer+xml`, rel: `${REL}/footer`, xml: part("ftr", "") } };
const REFS = '<w:headerReference w:type="default" r:id="rIdX0"/><w:footerReference w:type="default" r:id="rIdX1"/>';
const REFS_FIRST = '<w:headerReference w:type="first" r:id="rIdX2"/><w:footerReference w:type="first" r:id="rIdX3"/>';

// Przypadki jako kolejne sekcje jednego pliku: Word otwiera i zapisuje go raz (~2 s zamiast 2 s na przypadek).
// Przypadki z nagłówkiem idą na końcu, bo sekcja bez własnego nagłówka dziedziczy go po poprzedniej.
async function makeAll(names) {
  const order = names.slice().sort((x, y) => Number(!!CASES[x].hf) - Number(!!CASES[y].hf));
  const pages = [];
  let body = "";
  let last = "";
  order.forEach((name, i) => {
    const c = CASES[name];
    const items = c.body || ["Tekst strony."];
    if (c.stron) pages.push(...Array(c.stron).fill(name));
    else items.forEach((x) => { if (x === brk || /<w:type w:val="nextPage"|<w:sectPr>(?!.*w:type)/.test(x)) pages.push(name); });
    // ostatnia część przypadku "ciagla": jej sekcja nie zaczyna nowej strony
    if (!c.stron && c.type !== "continuous") pages.push(name);
    body += items.map((x) => (x.startsWith("<") ? x : `<w:p><w:r><w:t>${x}</w:t></w:r></w:p>`)).join("");
    last = sect(c.hf ? REFS + (c.hf.first ? REFS_FIRST : "") : "", c.bdr, c.type || "nextPage", c.hf?.first);
    if (i < order.length - 1) body += endSect(last);
  });
  const bytes = await buildDocx({ body: ["x"], settings: names.map((n) => CASES[n].settings || "").join(""), extraParts: HF });
  const zip = await JSZip.loadAsync(bytes);
  const xml = await zip.file("word/document.xml").async("string");
  zip.file("word/document.xml", xml.replace(/<w:body>[\s\S]*<\/w:body>/, () => `<w:body>${body}${last}</w:body>`));
  return { bytes: await zip.generateAsync({ type: "nodebuffer" }), pages };
}

// Kolorowe (nie szare) piksele: pasma od każdej krawędzi kartki na środku boku → [od, do] w punktach od tej krawędzi
async function lines(png) {
  const sharp = require("sharp"); // tylko tu: testy biorą z tego pliku same przypadki
  const { data, info } = await sharp(png).removeAlpha().raw().toBuffer({ resolveWithObject: true });
  const { width: w, height: h } = info;
  const ink = (x, y) => { const i = (y * w + x) * 3; return Math.max(data[i], data[i + 1], data[i + 2]) - Math.min(data[i], data[i + 1], data[i + 2]) > 90; };
  // linia przerywana: piksel liczy się, gdy jest kolorowy w którymś z 60 pt wzdłuż boku
  const bands = (len, hit) => { const out = []; let a = -1; for (let i = 0; i <= len; i++) { const on = i < len && hit(i); if (on && a < 0) a = i; if (!on && a >= 0) { out.push([a / PX, i / PX]); a = -1; } } return out; };
  const along = (n, f) => { for (let k = 0; k < 60 * PX; k++) if (f(Math.round(n / 2) + k)) return true; return false; };
  const half = (n) => Math.floor(n / 2);
  return {
    top: bands(half(h), (y) => along(w, (x) => ink(x, y))), bottom: bands(half(h), (y) => along(w, (x) => ink(x, h - 1 - y))),
    left: bands(half(w), (x) => along(h, (y) => ink(x, y))), right: bands(half(w), (x) => along(h, (y) => ink(w - 1 - x, y))),
  };
}
const show = (b) => b.map(([a, z]) => `${a.toFixed(2)}–${z.toFixed(2)}`).join(" + ") || "—";

const pagesOf = (dir, name) => Promise.all(fs.readdirSync(dir).filter((f) => f.startsWith(`${name}-w-`) && f.endsWith(".png")).sort().map((f) => lines(path.join(dir, f))));

async function probe(bytes, name, reuse = false) {
  const dir = path.resolve(__dirname, "../../output/page-borders");
  if (reuse) return pagesOf(dir, name);
  const pdf = path.join(DIR, "_out.pdf");
  fs.rmSync(pdf, { force: true }); // na istniejącym pliku Word staje z pytaniem o nadpisanie
  withDocument(bytes, `save as it file name "${pdf.replace(/\\/g, "\\\\").replace(/"/g, '\\"')}" file format format PDF`);
  fs.mkdirSync(dir, { recursive: true });
  for (const f of fs.readdirSync(dir)) if (f.startsWith(`${name}-w`)) fs.rmSync(path.join(dir, f));
  const copy = path.join(dir, `${name}-w.pdf`);
  fs.copyFileSync(pdf, copy);
  await promisify(execFile)("pdftoppm", ["-r", String(DPI), "-png", copy, path.join(dir, `${name}-w`)]);
  return pagesOf(dir, name);
}
const FILES = { razem: 1, osobno: 2, sekcje: 3 }; // CASES[…].plik
module.exports = { CASES, makeAll, lines, probe, show };

//   node … probe-page-borders.js razem|osobno|sekcje   — jeden z trzech plików; READ=1 — licz z PDF z poprzedniego razu
if (require.main === module) (async () => {
  const file = /** @type {keyof typeof FILES} */ (process.argv[2] || "razem");
  // „nie otaczaj nagłówka” to ustawienie całego pliku, więc osobny dokument
  const { bytes, pages } = await makeAll(Object.keys(CASES).filter((n) => (CASES[n].plik || 1) === FILES[file]));
  const got = await probe(bytes, file, !!process.env.READ);
  if (got.length !== pages.length) throw new Error(`${file}: Word ma ${got.length} stron, plan ${pages.length} — czy Word otworzył właściwy plik?`);
  const out = path.join(__dirname, "expected-page-borders.json");
  const all = fs.existsSync(out) ? JSON.parse(fs.readFileSync(out, "utf8")) : {};
  new Set(pages).forEach((n) => { all[n] = got.filter((_, i) => pages[i] === n); });
  for (const n of new Set(pages)) all[n].forEach((p, i) => console.log(`${n} s${i + 1}: góra ${show(p.top)} | dół ${show(p.bottom)} | lewo ${show(p.left)} | prawo ${show(p.right)}`));
  fs.writeFileSync(out, `${JSON.stringify(all)}\n`);
})().catch((e) => { console.error(e.message); process.exit(1); });
