// @ts-check
// notes-long-playwright.js — przypis dolny, który nie mieści się na dole żadnej strony, jest widoczny W CAŁOŚCI
// (Edycja, podgląd wydruku, PDF) i stoi pod tekstem swojej sekcji (page-breaks.js: arrangeTail).
// Dawniej znikał z wydruku i PDF. Przypadki: przypis na 1,5 strony, wiersz tabeli z wieloma przypisami,
// dwie kolumny i kilka sekcji z przypisami końcowymi, zwykłe przypisy (bez zmian), pisanie w długim przypisie
// z przeliczaniem stron, przejście tam i z powrotem przez próg strony, Cofnij, zapis.
//   node scripts/notes-long-playwright.js        ENGINE=webkit node scripts/notes-long-playwright.js
const pw = require("playwright");
const { buildDocx, words, ref, para, lines, notesPart, PG, sect, cell, openDoc: openBytes, settle, editState, printState, noteFacts, faults, openPrint, pdfTokens, missing, twice } = require("./notes-doc-helpers");

const ENGINE = process.env.ENGINE === "webkit" ? "webkit" : "chromium";
const SHOT = process.env.SHOT; // przedrostek zrzutów, np. output/tmp/dlugi
/** @type {{ name: string, ok: boolean, detail?: any }[]} */
const results = [];
const check = (name, ok, detail) => results.push({ name, ok: !!ok, detail });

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

const openDoc = async (browser, name) => openBytes(browser, name, await DOCS[name]());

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
  await openPrint(page);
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

// Układy, w których przypis kiedyś znikał, wieszał kartę albo dostawał zły numer: każde słowo widać tyle razy,
// ile trzeba (raz na stronie z odnośnikiem, pod tekstem raz), z numerem odnośnika, bez nachodzenia.
// n — liczba słów kolejnych przypisów (a…, b…), jak w words().
const note = (l, n) => (n > 1 ? words(l, n) : `${l}000 krótki`);
const notes = (n, mark = true) => notesPart(n.map((k, i) => note("abcdefgh"[i], k)), "footnote", mark);
const COLS = '<w:cols w:num="2" w:space="708"/>';
const EDGE = {
  "dwa odnośniki do długiego": { n: [190, 1], doc: (n) => ({ body: lines(20, "p", { 2: ref(1), 6: ref(1), 9: ref(2) }), extraParts: notes(n) }) },
  "dwa odnośniki do krótkiego, różne strony": { n: [1, 1], doc: (n) => ({ body: lines(60, "p", { 2: ref(1) + ref(1), 40: ref(1), 41: ref(2) }), extraParts: notes(n) }) },
  "dwa odnośniki na jednej stronie": { n: [1], doc: (n) => ({ body: lines(6, "p", { 2: ref(1), 4: ref(1) }), extraParts: notes(n) }) },
  "numer z listy, pierwszy pod tekstem": { n: [190, 1], doc: (n) => ({ body: lines(20, "p", { 2: ref(1), 6: ref(2) }), extraParts: notes(n, false) }) },
  "krótki w kolumnach, jedna strona": { n: [1], pages: 1, doc: (n) => ({ body: lines(10, "k", { 5: ref(1) }), sectPr: COLS, extraParts: notes(n) }) },
  "krótki w kolumnach przed sekcją ciągłą": { n: [1], pages: 1, doc: (n) => ({ body: [...lines(10, "k", { 5: ref(1) }), sect(`<w:type w:val="continuous"/>${PG}${COLS}`), ...lines(4, "z")], sectPr: '<w:type w:val="continuous"/>', extraParts: notes(n) }) },
  "długi w kolumnach, jedna strona tekstu": { n: [190, 1], doc: (n) => ({ body: lines(10, "k", { 5: ref(1), 8: ref(2) }), sectPr: COLS, extraParts: notes(n) }) },
};
async function edgeCase(browser, name) {
  const { n, doc, pages } = EDGE[name];
  const tokens = Object.fromEntries(n.map((k, i) => [`footnote:${i + 1}`, note("abcdefgh"[i], k).match(/[a-h]\d{3}/g)]));
  const { context, page, errors } = await openBytes(browser, "brzeg", await buildDocx(doc(n)));
  const ed = await editState(page);
  const inEdit = faults(tokens, ed, await noteFacts(page, false));
  const order = await page.evaluate(async () => { await ensureLazyFeature("export"); return collectExportFootnotes().map((x) => x.num).join(); });
  check(`${name}: eksport po numerach`, order === n.map((_, i) => i + 1).join(), order);
  await openPrint(page);
  const pr = await printState(page);
  const inPrint = faults(tokens, pr, await noteFacts(page, true));
  // kreska nad przypisami pod tekstem: 5 pt nad pierwszym przypisem, w oknie swojej kartki
  const cutLine = await page.evaluate(() => { const li = document.querySelector(".pp-clip li.dwb-tail-first:not(.pp-dup)"); return li ? li.closest(".pp-clip").getBoundingClientRect().top - (li.getBoundingClientRect().top + parseFloat(getComputedStyle(li, "::before").top)) : 0; });
  check(`${name}: kreska nad przypisami nie jest ucięta`, cutLine < 0.5, cutLine);
  check(`${name}: Edycja`, !inEdit.length, inEdit.join("; "));
  check(`${name}: podgląd wydruku, tyle samo stron`, !inPrint.length && pr.pages === ed.pages && (!pages || pr.pages === pages), `${inPrint.join("; ")} strony ${ed.pages} / ${pr.pages}`);
  if (ENGINE === "chromium") {
    const pdf = await pdfTokens(browser, page);
    check(`${name}: PDF jak podgląd`, pdf.pages === pr.pages && !missing(Object.values(tokens).flat(), pdf.seen).length, JSON.stringify({ brak: missing(Object.values(tokens).flat(), pdf.seen).slice(0, 5), strony: [pdf.pages, pr.pages] }));
  }
  check(`${name}: bez błędów na stronie`, !errors.length, errors.join(" | "));
  await context.close();
}

// kasuje w Edycji koniec przypisu od słowa tok (jak zaznaczenie i Delete)
const cutNote = (page, id, tok) => page.evaluate(([id, tok]) => {
  const p = [...document.querySelectorAll(`li[data-dwb-note="${id}"] > p`)].pop();
  p.scrollIntoView({ block: "center" });
  const w = document.createTreeWalker(p, NodeFilter.SHOW_TEXT);
  let n = /** @type {any} */ (w.nextNode());
  while (n && !n.data.includes(tok)) n = w.nextNode();
  const r = document.createRange();
  r.setStart(n, n.data.indexOf(tok));
  r.setEnd(p, p.childNodes.length);
  getSelection().removeAllRanges();
  getSelection().addRange(r);
  document.execCommand("delete");
}, [id, tok]);
// skrócenie długiego przypisu w Edycji: po nim każdy przypis dalej widać i nic na siebie nie nachodzi
const SHRINK = {
  "skrócony, obok krótkie i kolumny": { n: [1, 1, 190], id: 3, left: 4, doc: (n) => ({ body: [...lines(6, "k", { 4: ref(1) }), sect(`<w:type w:val="continuous"/>${PG}${COLS}`), ...lines(4, "z", { 1: ref(2), 2: ref(3) })], sectPr: '<w:type w:val="continuous"/>', extraParts: notes(n) }) },
  // przypis 2 dzielił się między strony; przypis końcowy trzyma liczbę stron, więc nic nie wymusza przeliczenia
  "skrócony podzielony, tyle samo stron": { n: [40, 95], id: 2, left: 5, doc: (n) => ({
    body: [...lines(4, "p"), `<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4500"/></w:tblGrid><w:tr>${cell(para("Wiersz", ref(1) + ref(2)))}</w:tr></w:tbl>`, ...lines(38, "q", { 37: ref(1, "endnote") })],
    extraParts: { ...notes(n), ...notesPart([`końcowy ${"tekst ".repeat(300)}`], "endnote") } }) },
};
async function shrinkCase(browser, name) {
  const { n, id, left, doc } = SHRINK[name];
  const { context, page, errors } = await openBytes(browser, "skrot", await buildDocx(doc(n)));
  const letter = "abcdefgh"[id - 1];
  await cutNote(page, `footnote:${id}`, `${letter}${String(left).padStart(3, "0")}`);
  await settle(page);
  const tokens = Object.fromEntries(n.map((k, i) => [`footnote:${i + 1}`, note("abcdefgh"[i], k).match(/[a-h]\d{3}/g).slice(0, i + 1 === id ? left : k)]));
  const bad = faults(tokens, await editState(page), await noteFacts(page, false));
  check(`${name}: wszystkie przypisy widać, bez nachodzenia`, !bad.length, bad.join("; "));
  check(`${name}: bez błędów na stronie`, !errors.length, errors.join(" | "));
  await context.close();
}

// odnośnik w tekście ukrytym: Word nie drukuje ani jego, ani przypisu
async function hiddenRefCase(browser) {
  const hidden = '<w:r><w:rPr><w:vanish/></w:rPr><w:footnoteReference w:id="1"/></w:r>';
  const { context, page } = await openBytes(browser, "ukryty", await buildDocx({ body: lines(6, "p", { 2: hidden, 3: ref(2) }), extraParts: notes([1, 1]) }));
  await openPrint(page);
  const { seen } = await printState(page);
  check("odnośnik w tekście ukrytym: przypis nie idzie do druku", seen.join() === "b000", seen.join());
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
  await Promise.all(Object.keys(EDGE).map((name) => edgeCase(browser, name)));
  await Promise.all([...Object.keys(SHRINK).map((name) => shrinkCase(browser, name)), hiddenRefCase(browser)]);
  await browser.close();
  const bad = results.filter((r) => !r.ok);
  results.forEach((r) => console.log(`${r.ok ? "ok  " : "BŁĄD"} ${r.name}${r.ok ? "" : `  ${String(r.detail).slice(0, 350)}`}`));
  console.log(`Długie przypisy [${ENGINE}]: ${results.length - bad.length}/${results.length}`);
  process.exit(bad.length ? 1 : 0);
})().catch((e) => { console.error(e); process.exit(1); });
