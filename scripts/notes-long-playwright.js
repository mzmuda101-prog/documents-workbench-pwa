// @ts-check
// notes-long-playwright.js — przypis dolny, który nie mieści się na dole żadnej strony, jest widoczny W CAŁOŚCI
// (Edycja, podgląd wydruku, PDF) i stoi pod tekstem swojej sekcji (page-breaks.js: arrangeTail).
// Dawniej znikał z wydruku i PDF. Przypadki: przypis na 1,5 strony, wiersz tabeli z wieloma przypisami,
// dwie kolumny i kilka sekcji z przypisami końcowymi, zwykłe przypisy (bez zmian), pisanie w długim przypisie
// z przeliczaniem stron, przejście tam i z powrotem przez próg strony, Cofnij, zapis.
//   node scripts/notes-long-playwright.js        ENGINE=webkit node scripts/notes-long-playwright.js
const pw = require("playwright");
const { APP_URL } = require("./docx-test-helpers");
const { buildDocx } = require("../tools/word-oracle/build-docx");

const ENGINE = process.env.ENGINE === "webkit" ? "webkit" : "chromium";
const SHOT = process.env.SHOT; // przedrostek zrzutów, np. output/tmp/dlugi
const DOCX = "application/vnd.openxmlformats-officedocument.wordprocessingml.";
const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
/** @type {{ name: string, ok: boolean, detail?: any }[]} */
const results = [];
const check = (name, ok, detail) => results.push({ name, ok: !!ok, detail });

const LINE = "W niniejszym rozdziale omówiono zasady sporządzania dokumentacji projektowej oraz sposób weryfikacji jej zgodności.";
const words = (tag, n) => Array.from({ length: n }, (_, i) => `${tag}${String(i).padStart(3, "0")} przykładowy tekst przypisu do sprawdzenia`).join(" ");
const run = (t) => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`;
const ref = (id, kind = "footnote") => `<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:${kind}Reference w:id="${id}"/></w:r>`;
const para = (t, refs = "") => `<w:p>${run(t)}${refs}</w:p>`;
const lines = (n, tag, refs = {}) => Array.from({ length: n }, (_, i) => para(`${tag}${i}. ${LINE}`, refs[i] || ""));
const notesPart = (list, kind = "footnote") => ({
  [`${kind}s.xml`]: {
    type: `${DOCX}${kind}s+xml`, rel: `${REL}${kind}s`,
    xml: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:${kind}s ${W}>`
      + `<w:${kind} w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:${kind}><w:${kind} w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:${kind}>`
      + list.map((paras, i) => `<w:${kind} w:id="${i + 1}">${[paras].flat().map((t, j) => `<w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>${j ? "" : `<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:${kind}Ref/></w:r>`}<w:r><w:rPr><w:sz w:val="20"/></w:rPr><w:t xml:space="preserve"> ${t}</w:t></w:r></w:p>`).join("")}</w:${kind}>`).join("")
      + `</w:${kind}s>`,
  },
});
const PG = '<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1417" w:right="1417" w:bottom="1417" w:left="1417" w:header="708" w:footer="708" w:gutter="0"/>';
const sect = (inner) => `<w:p><w:pPr><w:sectPr>${inner}</w:sectPr></w:pPr></w:p>`;
const cell = (inner) => `<w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr>${inner}</w:tc>`;

const DOCS = {
  dlugi: () => buildDocx({ body: lines(30, "p", { 3: ref(1), 20: ref(2) }), extraParts: notesPart([[words("a", 95), words("b", 95)], "krótki przypis drugi c000"]) }),
  wiersz: () => buildDocx({
    body: [...lines(4, "p"), `<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid><w:tr>${cell(para("Lewa", [1, 2, 3, 4].map((i) => ref(i)).join("")))}${cell(para("Prawa", [5, 6, 7, 8].map((i) => ref(i)).join("")))}</w:tr></w:tbl>`, ...lines(12, "k")],
    extraParts: notesPart([..."abcdefgh"].map((c) => words(c, 16))),
  }),
  // sekcja 1: długi przypis + końcowy; sekcja 2 (nowa strona) w dwóch kolumnach z krótkim przypisem; sekcja 3 ciągła
  sekcje: () => buildDocx({
    body: [...lines(12, "p", { 2: ref(1) + ref(1, "endnote") }), sect(PG), ...lines(40, "k", { 25: ref(2) }), sect(`<w:type w:val="continuous"/>${PG}<w:cols w:num="2" w:space="708"/>`), ...lines(10, "z", { 2: ref(3) })],
    sectPr: '<w:type w:val="continuous"/>',
    extraParts: { ...notesPart([words("a", 190), "przypis w kolumnach c000", "przypis zwykły d000"]), ...notesPart(["przypis końcowy e000"], "endnote") },
  }),
  zwykly: () => buildDocx({ body: lines(60, "p", { 3: ref(1), 40: ref(2) }), extraParts: notesPart(["pierwszy a000", "drugi b000"]) }),
};
const TOKENS = {
  dlugi: [...words("a", 95).matchAll(/a\d{3}/g), ...words("b", 95).matchAll(/b\d{3}/g)].map(String).concat("c000"),
  wiersz: [..."abcdefgh"].flatMap((c) => Array.from({ length: 16 }, (_, i) => `${c}${String(i).padStart(3, "0")}`)),
  sekcje: Array.from({ length: 190 }, (_, i) => `a${String(i).padStart(3, "0")}`).concat("c000", "d000", "e000"),
  zwykly: ["a000", "b000"],
};

async function openDoc(browser, name) {
  const context = await browser.newContext({ serviceWorkers: "block", viewport: { width: 1280, height: 900 } });
  await context.addInitScript(() => sessionStorage.setItem("introPlayed", "true"));
  const page = await context.newPage();
  const errors = [];
  page.on("pageerror", (e) => errors.push(e.message));
  await page.goto(APP_URL, { waitUntil: "load" });
  await page.evaluate(() => document.getElementById("heroSplash")?.remove());
  await page.locator("#fileInput").setInputFiles({ name: `${name}.docx`, mimeType: `${DOCX}document`, buffer: await DOCS[name]() });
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
    if (now === prev && !now.startsWith("0|")) return;
    prev = now;
  }
  check("układ stron się ustala", false, prev.slice(0, 200));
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
  const seen = [];
  const sheets = [...document.querySelectorAll(".pp-sheet")];
  sheets.forEach((sheet) => {
    const clip = sheet.querySelector(".pp-clip").getBoundingClientRect(), sr = sheet.getBoundingClientRect();
    const w = document.createTreeWalker(sheet, NodeFilter.SHOW_TEXT);
    for (let n = /** @type {any} */ (w.nextNode()); n; n = w.nextNode()) {
      const box = n.parentElement.closest(".pp-clip") ? clip : sr;
      for (const m of n.data.matchAll(/\b[a-h]\d{3}\b/g)) {
        range.setStart(n, m.index); range.setEnd(n, m.index + 4);
        const r = range.getBoundingClientRect();
        if (r.height && r.top >= box.top - 2 && r.bottom <= box.bottom + 2) seen.push(m[0]);
      }
    }
  });
  return { seen, pages: sheets.length };
});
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
      let text = "";
      for (let i = 1; i <= pdf.numPages; i++) text += ` ${(await (await pdf.getPage(i)).getTextContent()).items.map((x) => x.str).join(" ")}`;
      return { seen: [...text.matchAll(/\b[a-h]\d{3}\b/g)].map((m) => m[0]), pages: pdf.numPages };
    }, bytes);
  } finally { await reader.close(); }
}

async function layoutCase(browser, name) {
  const { context, page, errors } = await openDoc(browser, name);
  const want = TOKENS[name];
  const ed = await editState(page);
  check(`${name}: Edycja — cały tekst przypisów widoczny, raz, nie na marginesie ani na treści`, !missing(want, ed.seen).length && !twice(ed.seen).length && !ed.bad.length, JSON.stringify({ brak: missing(want, ed.seen).slice(0, 5), dubel: twice(ed.seen).slice(0, 5), zle: ed.bad.slice(0, 5) }));
  if (SHOT) {
    await page.evaluate(() => document.querySelector(".docx-preview-host .dwb-notes-tail, .docx-preview-host ol.dwb-notes")?.scrollIntoView({ block: "center" }));
    await page.screenshot({ path: `${SHOT}-${ENGINE}-${name}-edycja.png` });
  }
  const same = await page.evaluate(async () => {
    const z = async (b) => { const x = await JSZip.loadAsync(b); return (await Promise.all(["document", "footnotes"].map((f) => x.file(`word/${f}.xml`).async("string")))).join("\n"); };
    return (await z(originalFileBytes)) === (await z(await buildDocumentForSave()));
  });
  check(`${name}: układ nie zmienia pliku (treść i przypisy co do znaku)`, same);
  if (name === "zwykly") check("zwykly: krótkie przypisy dalej na dole swoich stron", await page.evaluate(() => !document.querySelector(".dwb-notes-tail") && document.querySelectorAll("ol.dwb-page-notes").length === 2));
  await page.evaluate(async () => { await ensureLazyFeature("print-preview"); await dwbPrint.open(); });
  await page.waitForSelector(".pp-overlay .pp-sheet", { timeout: 30000 });
  const pr = await printState(page);
  check(`${name}: podgląd wydruku — cały tekst przypisów, raz`, !missing(want, pr.seen).length && !twice(pr.seen).length, JSON.stringify({ brak: missing(want, pr.seen).slice(0, 5), dubel: twice(pr.seen).slice(0, 5) }));
  check(`${name}: Edycja i wydruk mają tyle samo stron, bez awaryjnych kresek`, ed.pages === pr.pages && !ed.seams, `${ed.pages} / ${pr.pages}, kreski ${ed.seams}`);
  if (SHOT) {
    await page.evaluate(() => document.querySelector(".pp-shift > .dwb-notes-tail li, .pp-page-notes")?.scrollIntoView({ block: "center" }));
    await page.screenshot({ path: `${SHOT}-${ENGINE}-${name}-druk.png` });
  }
  if (ENGINE === "chromium") { // page.pdf jest tylko w Chromium
    const pdf = await pdfTokens(browser, page);
    check(`${name}: PDF — cały tekst przypisów, tyle stron co w podglądzie`, !missing(want, pdf.seen).length && pdf.pages === pr.pages, JSON.stringify({ brak: missing(want, pdf.seen).slice(0, 5), strony: [pdf.pages, pr.pages] }));
  }
  check(`${name}: bez błędów na stronie`, !errors.length, errors.join(" | "));
  await context.close();
}

async function typingCase(browser) {
  const { context, page, errors } = await openDoc(browser, "dlugi");
  const caretIn = () => page.evaluate(() => { const p = getSelection().anchorNode?.parentElement?.closest("p[data-note-key]"); return p ? p.dataset.noteKey : ""; });
  const noteText = () => page.evaluate(async () => { const x = await (await JSZip.loadAsync(await buildDocumentForSave())).file("word/footnotes.xml").async("string"); return new DOMParser().parseFromString(x, "application/xml").querySelectorAll("*|footnote")[2].textContent; });
  const before = await noteText();
  // w środku długiego przypisu, za granicą strony
  await page.evaluate(() => { const p = document.querySelectorAll('li[data-dwb-note="footnote:1"] > p')[1]; p.scrollIntoView({ block: "center" }); placeCaret(p, p.textContent.length); });
  await page.keyboard.type(` DOPISANE ${words("g", 12)}`);
  await settle(page);
  check("pisanie w długim przypisie: kursor zostaje w przypisie", (await caretIn()) === "footnote:1", await caretIn());
  const st = await editState(page);
  check("pisanie w długim przypisie: strony przeliczone, wszystko widoczne", !missing([...TOKENS.dlugi, "g000", "g011"], st.seen).length && !st.bad.length && !st.seams, JSON.stringify({ brak: missing(TOKENS.dlugi, st.seen).slice(0, 5), zle: st.bad.slice(0, 5), kreski: st.seams }));
  check("pisanie w długim przypisie: plik ma dopisek, reszta bez zmian", (await noteText()).startsWith(before) && (await noteText()).includes("DOPISANE"));
  // spokój po pisaniu: żadnych zmian w kartce (brak zapętlenia)
  const idle = await page.evaluate(async () => {
    let n = 0;
    const mo = new MutationObserver((ms) => { n += ms.length; });
    mo.observe(document.querySelector(".docx-preview-host section.docx"), { childList: true, subtree: true, characterData: true, attributes: true, attributeFilter: ["style"] });
    await new Promise((r) => setTimeout(r, 1200));
    mo.disconnect();
    return n;
  });
  check("po pisaniu żadnych zmian w kartce (bez pętli przeliczania)", idle === 0, String(idle));
  // Backspace na początku drugiego akapitu przypisu skleja akapity, Cofnij rozdziela
  const paras = () => page.evaluate(() => document.querySelectorAll('li[data-dwb-note="footnote:1"] > p').length);
  await page.evaluate(() => placeCaret(document.querySelectorAll('li[data-dwb-note="footnote:1"] > p')[1], 0));
  await page.keyboard.press("Backspace");
  await settle(page);
  check("Backspace na początku akapitu długiego przypisu skleja akapity", (await paras()) === 1, await paras());
  for (let i = 0; i < 60 && (await noteText()) !== before; i++) { await page.evaluate(() => dwbUndo.undo()); await page.waitForFunction(() => document.getElementById("loadingOverlay")?.classList.contains("hidden") && !inlineLocksPending); }
  await settle(page);
  const back = await editState(page);
  check("Cofnij wraca do pliku sprzed pisania, przypis dalej cały na ekranie", (await noteText()) === before && !missing(TOKENS.dlugi, back.seen).length && !back.bad.length, JSON.stringify({ akapity: await paras(), brak: missing(TOKENS.dlugi, back.seen).slice(0, 5), zle: back.bad.slice(0, 5) }));

  // próg strony tam i z powrotem: krótki przypis rośnie ponad stronę → pod tekst; skrócony → na dół strony
  const inTail = () => page.evaluate(() => !!document.querySelector('.dwb-notes-tail > li[data-dwb-note="footnote:2"]'));
  await page.evaluate(() => { const p = document.querySelector('li[data-dwb-note="footnote:2"] > p'); p.scrollIntoView({ block: "center" }); placeCaret(p, p.textContent.length); });
  await page.evaluate((t) => { document.execCommand("insertText", false, t); }, ` ${words("h", 130)}`);
  await page.evaluate(() => getSelection().anchorNode.parentElement.closest("p").scrollIntoView({ block: "end" })); // jak przy zwykłym pisaniu: kursor na ekranie
  await settle(page);
  const grown = { tail: await inTail(), caret: await caretIn(), y: await page.evaluate(() => { const c = getSelection().getRangeAt(0), r = document.createRange(); r.setStart(c.endContainer.parentElement.closest("li") || c.endContainer, 0); r.setEnd(c.endContainer, c.endOffset); return [...r.getClientRects()].pop()?.top; }) }; // ostatni wiersz przed kursorem: WebKit nie mierzy samego kursora
  check("przypis rosnący ponad stronę przechodzi pod tekst, kursor dalej w nim i na ekranie", grown.tail && grown.caret === "footnote:2" && grown.y > 0 && grown.y < 900, JSON.stringify(grown));
  await page.evaluate(() => {
    const p = document.querySelector('li[data-dwb-note="footnote:2"] > p');
    const w = document.createTreeWalker(p, NodeFilter.SHOW_TEXT);
    let n = /** @type {any} */ (w.nextNode());
    while (n && !n.data.includes("h010")) n = w.nextNode();
    const r = document.createRange();
    r.setStart(n, n.data.indexOf("h010"));
    r.setEnd(p, p.childNodes.length);
    getSelection().removeAllRanges();
    getSelection().addRange(r);
    document.execCommand("delete");
  });
  await settle(page);
  const short = await editState(page);
  check("skrócony wraca na dół swojej strony", !(await inTail()) && short.seen.includes("h009") && !short.bad.length, JSON.stringify(short.bad.slice(0, 5)));
  check("pisanie: bez błędów na stronie", !errors.length, errors.join(" | "));
  await context.close();
}

(async () => {
  const browser = await pw[ENGINE].launch({ headless: true });
  // osobne karty tej samej przeglądarki — naraz, żeby bramka nie czekała
  await Promise.all([...Object.keys(DOCS).map((name) => layoutCase(browser, name)), typingCase(browser)]);
  await browser.close();
  const bad = results.filter((r) => !r.ok);
  results.forEach((r) => console.log(`${r.ok ? "ok  " : "BŁĄD"} ${r.name}${r.ok ? "" : `  ${String(r.detail).slice(0, 350)}`}`));
  console.log(`Długie przypisy [${ENGINE}]: ${results.length - bad.length}/${results.length}`);
  process.exit(bad.length ? 1 : 0);
})().catch((e) => { console.error(e); process.exit(1); });
