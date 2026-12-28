// @ts-check
// notes-doc-helpers.js — wspólne dla testów przypisów dolnych (notes-long, notes-random): dokumenty z przypisami,
// otwarcie w apce i odczyt, które słowa przypisów naprawdę widać w Edycji, w podglądzie wydruku i w PDF.
const { APP_URL } = require("./docx-test-helpers");
const { buildDocx } = require("../tools/word-oracle/build-docx");

const DOCX = "application/vnd.openxmlformats-officedocument.wordprocessingml.";
const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';

const LINE = "W niniejszym rozdziale omówiono zasady sporządzania dokumentacji projektowej oraz sposób weryfikacji jej zgodności.";
const words = (tag, n) => Array.from({ length: n }, (_, i) => `${tag}${String(i).padStart(3, "0")} przykładowy tekst przypisu do sprawdzenia`).join(" ");
const run = (t) => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`;
const ref = (id, kind = "footnote") => `<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:${kind}Reference w:id="${id}"/></w:r>`;
const para = (t, refs = "") => `<w:p>${run(t)}${refs}</w:p>`;
const lines = (n, tag, refs = {}) => Array.from({ length: n }, (_, i) => para(`${tag}${i}. ${LINE}`, refs[i] || ""));
// mark = false: przypis bez własnego numeru w treści (inny program) — numeruje go lista
const notesPart = (list, kind = "footnote", mark = true) => ({
  [`${kind}s.xml`]: {
    type: `${DOCX}${kind}s+xml`, rel: `${REL}${kind}s`,
    xml: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:${kind}s ${W}>`
      + `<w:${kind} w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:${kind}><w:${kind} w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:${kind}>`
      + list.map((paras, i) => `<w:${kind} w:id="${i + 1}">${[paras].flat().map((t, j) => `<w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>${j || !mark ? "" : `<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:${kind}Ref/></w:r>`}<w:r><w:rPr><w:sz w:val="20"/></w:rPr><w:t xml:space="preserve"> ${t}</w:t></w:r></w:p>`).join("")}</w:${kind}>`).join("")
      + `</w:${kind}s>`,
  },
});
const PG = '<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1417" w:right="1417" w:bottom="1417" w:left="1417" w:header="708" w:footer="708" w:gutter="0"/>';
const sect = (inner) => `<w:p><w:pPr><w:sectPr>${inner}</w:sectPr></w:pPr></w:p>`;
const cell = (inner) => `<w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr>${inner}</w:tc>`;

// Czcionka dokumentu z innymi metrykami (inny system, inna czcionka zastępcza): scale — szerokość i rozmiar liter,
// ascent/descent — wysokość; w ułamkach rozmiaru pisma. Zwraca CSS do openDoc.
const fontMetrics = ({ scale, ascent, descent }) => ["r-core", "r-ext"].map((f) => `@font-face { font-family: "Calibri"; font-weight: 400; src: url("${new URL(`assets/fonts/doc/carlito-${f}-1.woff2`, APP_URL)}") format("woff2"); size-adjust: ${scale * 100}%; ascent-override: ${ascent * 100}%; descent-override: ${descent * 100}%; line-gap-override: 0%; ${f === "r-ext" ? "unicode-range: U+0180-024F;" : ""} }`).join("\n");

async function openDoc(browser, name, bytes, css = "") {
  const context = await browser.newContext({ serviceWorkers: "block", viewport: { width: 1280, height: 900 } });
  await context.addInitScript(() => sessionStorage.setItem("introPlayed", "true"));
  if (css) await context.addInitScript((css) => document.addEventListener("DOMContentLoaded", () => document.head.appendChild(Object.assign(document.createElement("style"), { textContent: css }))), css);
  const page = await context.newPage();
  const errors = [];
  page.on("pageerror", (e) => errors.push(e.message));
  await page.goto(APP_URL, { waitUntil: "load" });
  await page.evaluate(() => document.getElementById("heroSplash")?.remove());
  await page.locator("#fileInput").setInputFiles({ name: `${name}.docx`, mimeType: `${DOCX}document`, buffer: bytes });
  await page.waitForFunction(() => document.getElementById("loadingOverlay")?.classList.contains("hidden") && document.querySelector(".docx-preview-host ol.dwb-notes") && !inlineLocksPending, null, { timeout: 30000 });
  await page.evaluate(() => appFrame.setReadOnly(false));
  await settle(page);
  return { context, page, errors };
}
// układ stron ustalony: dwa kolejne odczyty co 400 ms (dłużej niż opóźnienie przeliczania) takie same
async function settle(page) {
  let prev = "";
  for (let i = 0; i < 25; i++) {
    await page.waitForTimeout(400);
    const now = await page.evaluate(() => `${document.querySelectorAll(".dwb-page-gap-band").length}|${[...document.querySelectorAll(".docx-preview-host .dwb-page-gap, .docx-preview-host .dwb-page-gap-band, .docx-preview-host ol.dwb-notes")].map((g) => g.style.height + g.style.top + g.children.length).join()}`);
    if (now === prev && (i > 2 || !now.startsWith("0|"))) return;
    prev = now;
  }
  throw new Error(`układ stron się nie ustala: ${prev.slice(0, 200)}`);
}

// Edycja: które słowa przypisów widać na kartce (poza pasami przerw i marginesami stron), bez nachodzenia na treść
const editState = (page) => page.evaluate(() => {
  const range = document.createRange();
  const seen = [], bad = [];
  let pages = 0;
  document.querySelectorAll(".docx-preview-host section.docx").forEach((sec) => {
    const sr = sec.getBoundingClientRect(), k = sr.height / /** @type {HTMLElement} */ (sec).offsetHeight || 1;
    const bands = [...sec.querySelectorAll(":scope > .dwb-page-gap-band")].map((b) => b.getBoundingClientRect());
    pages += bands.length + 1;
    const pad = parseFloat(getComputedStyle(sec).paddingBottom) * k;
    const boxes = [...sec.querySelectorAll(":scope > article p")].flatMap((p) => { range.selectNodeContents(p); return [...range.getClientRects()]; });
    sec.querySelectorAll("ol.dwb-notes > li").forEach((li) => {
      if (getComputedStyle(li).visibility !== "visible") return;
      const w = document.createTreeWalker(li, NodeFilter.SHOW_TEXT);
      for (let n = /** @type {any} */ (w.nextNode()); n; n = w.nextNode()) {
        for (const m of n.data.matchAll(/\b[a-h]\d{3}\b/g)) {
          range.setStart(n, m.index); range.setEnd(n, m.index + 4);
          const r = range.getBoundingClientRect();
          if (!r.height) continue;
          seen.push(m[0]);
          const mid = (r.top + r.bottom) / 2;
          if (bands.some((b) => mid > b.top - pad + 2 && mid < b.bottom + 2) || mid > sr.bottom - pad + 2) bad.push(`${m[0]} na marginesie`);
          else if (boxes.some((b) => b.left < r.right - 1 && b.right > r.left + 1 && b.top < mid && b.bottom > mid)) bad.push(`${m[0]} na treści`);
        }
      }
    });
  });
  return { seen, bad, pages, seams: document.querySelectorAll(".docx-preview-host .dwb-page-break").length };
});
// podgląd wydruku: które słowa leżą w widocznym oknie swojej kartki (2 px: okno ma pełne piksele, a pole litery bywa wyższe od wiersza)
const printState = (page) => page.evaluate(() => {
  const range = document.createRange();
  const seen = [], bad = [];
  const sheets = [...document.querySelectorAll(".pp-sheet")];
  sheets.forEach((sheet) => {
    const clip = sheet.querySelector(".pp-clip").getBoundingClientRect(), sr = sheet.getBoundingClientRect();
    const boxes = [...sheet.querySelectorAll(".pp-clip article p")].flatMap((p) => { range.selectNodeContents(p); return [...range.getClientRects()]; }).filter((b) => b.bottom > clip.top + 1 && b.top < clip.bottom - 1);
    const pad = parseFloat(getComputedStyle(sheet).paddingBottom);
    const w = document.createTreeWalker(sheet, NodeFilter.SHOW_TEXT);
    for (let n = /** @type {any} */ (w.nextNode()); n; n = w.nextNode()) {
      const box = n.parentElement.closest(".pp-clip") ? clip : sr;
      for (const m of n.data.matchAll(/\b[a-h]\d{3}\b/g)) {
        range.setStart(n, m.index); range.setEnd(n, m.index + 4);
        const r = range.getBoundingClientRect();
        if (!r.height || r.top < box.top - 2 || r.bottom > box.bottom + 2) continue;
        seen.push(m[0]);
        const mid = (r.top + r.bottom) / 2;
        if (mid > sr.bottom - pad + 2) bad.push(`${m[0]} na marginesie`);
        else if (boxes.some((b) => b.left < r.right - 1 && b.right > r.left + 1 && b.top < mid && b.bottom > mid)) bad.push(`${m[0]} na treści`);
      }
    }
  });
  return { seen, bad, pages: sheets.length };
});
// Numery i liczba wystąpień przypisów w Edycji (root = podgląd) albo na kartkach wydruku (root = nakładka):
// przypis stoi raz na każdej stronie z jego odnośnikiem, a pod tekstem (dwb-notes-tail) raz w sekcji.
const noteFacts = (page, print) => page.evaluate((print) => {
  const out = { refs: [], nums: [], tail: [] };
  const shown = (el, box) => { const r = el.getBoundingClientRect(), m = (r.top + r.bottom) / 2; return r.height && getComputedStyle(el).visibility === "visible" && m > box.top - 2 && m < box.bottom + 2; };
  const note = (li) => { const m = li.querySelector("sup.note-mark"); return [li.dataset.dwbNote, m ? m.textContent.trim() : String(li.value), (/\b[a-h]\d{3}\b/.exec(li.textContent) || [""])[0]]; };
  if (print) {
    [...document.querySelectorAll(".pp-sheet")].forEach((sheet, page) => {
      const clip = sheet.querySelector(".pp-clip").getBoundingClientRect();
      sheet.querySelectorAll(".pp-clip article sup[data-dwb-note]").forEach((s) => { if (shown(s, clip)) out.refs.push([s.dataset.dwbNote, page, s.textContent.trim()]); });
      sheet.querySelectorAll(".pp-clip li[data-dwb-note]:not(.pp-dup)").forEach((li) => { out.tail.push(li.dataset.dwbNote); out.nums.push(note(li)); });
      sheet.querySelectorAll(".pp-page-notes > li").forEach((li) => out.nums.push(note(li)));
    });
    return out;
  }
  let base = 0;
  document.querySelectorAll(".docx-preview-host section.docx").forEach((sec) => {
    const all = sec.getBoundingClientRect(), bands = [...sec.querySelectorAll(":scope > .dwb-page-gap-band")].map((b) => b.getBoundingClientRect().top).sort((a, b) => a - b);
    sec.querySelectorAll(":scope > article sup[data-dwb-note]").forEach((s) => { if (shown(s, all)) out.refs.push([s.dataset.dwbNote, base + bands.filter((b) => b < s.getBoundingClientRect().top).length, s.textContent.trim()]); });
    sec.querySelectorAll(":scope > ol.dwb-notes > li").forEach((li) => {
      if (!shown(li, all)) return;
      out.nums.push(note(li));
      if (li.closest(".dwb-notes-tail")) out.tail.push(li.dataset.dwbNote);
    });
    base += bands.length + 1;
  });
  return out;
}, print);
const missing = (want, seen) => want.filter((t) => !seen.includes(t));
const twice = (seen) => seen.filter((t, i) => seen.indexOf(t) !== i);

async function pdfTokens(browser, page) {
  const bytes = [...(await page.pdf({ preferCSSPageSize: true }))];
  const reader = await browser.newPage(); // tekst z PDF czyta pdf.js aplikacji
  try {
    await reader.goto(APP_URL, { waitUntil: "load" });
    return await reader.evaluate(async (data) => {
      const pdfjs = await import(new URL("lib/pdfjs/pdf.min.mjs", document.baseURI).href);
      pdfjs.GlobalWorkerOptions.workerSrc = new URL("lib/pdfjs/pdf.worker.min.mjs", document.baseURI).href;
      const pdf = await pdfjs.getDocument({ data: new Uint8Array(data) }).promise;
      const texts = [];
      for (let i = 1; i <= pdf.numPages; i++) texts.push((await (await pdf.getPage(i)).getTextContent()).items.map((x) => x.str).join(" "));
      const text = texts.join(" ");
      return { texts, seen: [...text.matchAll(/\b[a-h]\d{3}\b/g)].map((m) => m[0]), pages: pdf.numPages };
    }, bytes);
  } finally { await reader.close(); }
}
// Zarzuty do jednego widoku. tokens: { "footnote:1": ["a000", …] }; pusta lista = każde słowo każdego przypisu
// widać tyle razy, ile trzeba, z numerem jego odnośnika i bez nachodzenia.
const faults = (tokens, state, facts) => {
  const out = [...new Set(state.bad)].slice(0, 4);
  const count = new Map();
  state.seen.forEach((t) => count.set(t, (count.get(t) || 0) + 1));
  for (const [id, list] of Object.entries(tokens)) {
    // zapis rozdziela drugi odnośnik do tego samego przypisu na osobny przypis z tą samą treścią — liczą się razem
    const ids = new Set([id, ...facts.nums.filter((n) => n[2] && n[2][0] === list[0][0]).map((n) => n[0])]);
    let want = 0;
    ids.forEach((one) => {
      const refs = facts.refs.filter((r) => r[0] === one);
      want += facts.tail.includes(one) ? 1 : new Set(refs.map((r) => r[1])).size;
      const nums = [...new Set(facts.nums.filter((n) => n[0] === one).map((n) => n[1]))];
      if (refs.length && nums.some((n) => n !== refs[0][2])) out.push(`${one}: numer ${nums} zamiast ${refs[0][2]}`);
    });
    want = Math.max(1, want);
    const wrong = list.filter((t) => (count.get(t) || 0) !== want);
    if (wrong.length) out.push(`${id}: ${wrong.length} z ${list.length} słów nie ${want}× (${wrong[0]} ${count.get(wrong[0]) || 0}×)`);
  }
  return out;
};
// pole tekstowe Worda (rysunek + kopia VML) z podaną treścią akapitu, przy akapicie kotwicy
const textBox = (inner, id = 1) => {
  const content = `<w:txbxContent><w:p>${inner}</w:p></w:txbxContent>`;
  return `<w:r><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" Requires="wps"><w:drawing><wp:anchor xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="251659264" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="margin"><wp:posOffset>3600000</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>100000</wp:posOffset></wp:positionV><wp:extent cx="1440000" cy="540000"/><wp:wrapNone/><wp:docPr id="${id}" name="Pole tekstowe ${id}"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1440000" cy="540000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr><wps:txbx>${content}</wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></mc:Choice><mc:Fallback><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml" id="p${id}" type="#_x0000_t202" style="position:absolute;margin-left:283pt;margin-top:8pt;width:113pt;height:42pt"><v:textbox>${content}</v:textbox></v:shape></w:pict></mc:Fallback></mc:AlternateContent></w:r>`;
};
async function openPrint(page) {
  await page.evaluate(async () => { await ensureLazyFeature("print-preview"); await dwbPrint.open(); });
  await page.waitForSelector(".pp-overlay .pp-sheet", { timeout: 30000 });
}

module.exports = { DOCX, REL, W, buildDocx, LINE, words, run, ref, para, lines, notesPart, PG, sect, cell, fontMetrics, openDoc, settle, editState, printState, noteFacts, faults, textBox, openPrint, pdfTokens, missing, twice };
