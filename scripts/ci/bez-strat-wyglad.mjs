// @ts-check
// Plik otwarty przy innym otwartym pliku wygląda tak samo jak otwarty osobno (interlinia, wysokości, liczba stron), a dokument,
// w którym człowiek jeszcze pisze, nie zmienia wyglądu, gdy obok rysuje się następny. ONLY=słowo, ENGINE=webkit.
import { suite, sample } from "../bez-strat-helpers.mjs";
import notesDoc from "../notes-doc-helpers.js";

await suite("bez-strat-wyglad", async ({ page, js, until, idle, pick, ready, open, tab, test }) => {
  // przewodnik ma inne style niż reszta: to po nim widać było cudzą interlinię
  // Wysokości bez odstępów stron: odstęp stoi w środku dzielonego akapitu i wlicza się do niego, a apka celowo nie poprawia go
  // o ułamek piksela (page-breaks.js, „same”), więc na wolnym komputerze ten sam akapit miał raz 289, raz 290 px.
  const LOOK = `(() => { const gaps = [...docCanvasEl.querySelectorAll(".dwb-page-gap, .dwb-page-gap-spacer")], was = gaps.map((g) => g.style.display); const out = { strony: docCanvasEl.querySelectorAll(".dwb-page-gap").length, wysokosc: docCanvasEl.scrollHeight, akapity: (gaps.forEach((g) => { g.style.display = "none"; }), collectPreviewParagraphElements(docCanvasEl.querySelector(".docx-preview-host")).map((p) => { const c = getComputedStyle(p), s = getComputedStyle(p.querySelector("span") || p); return [Math.round(p.offsetHeight), c.lineHeight, c.marginTop, c.marginBottom, c.textIndent, s.fontSize, s.fontFamily, s.color].join("|"); })) }; gaps.forEach((g, i) => { g.style.display = was[i]; }); return out; })()`;
  const settled = async () => { await idle(); await page.waitForTimeout(700); return js(LOOK); };
  const diff = (/** @type {any} */ a, /** @type {any} */ b) => {
    const at = a.akapity.findIndex((/** @type {string} */ x, /** @type {number} */ i) => x !== b.akapity[i]);
    return { same: a.strony === b.strony && a.wysokosc === b.wysokosc && at < 0 && a.akapity.length === b.akapity.length,
      strony: [a.strony, b.strony], wysokosc: [a.wysokosc, b.wysokosc], rozne: a.akapity.filter((/** @type {string} */ x, /** @type {number} */ i) => x !== b.akapity[i]).length, np: [a.akapity[at], b.akapity[at]] };
  };
  const long = () => js(`(async () => { await ensureDocLibs(); const z = await JSZip.loadAsync(await (await fetch("docs/samples/headings-sample.docx")).arrayBuffer()); const x = await z.file("word/document.xml").async("string"); const a = x.indexOf(">", x.indexOf("<w:body")) + 1, b = x.lastIndexOf("<w:sectPr") > a ? x.lastIndexOf("<w:sectPr") : x.lastIndexOf("</w:body>"); z.file("word/document.xml", x.slice(0, a) + x.slice(a, b).repeat(8) + x.slice(b)); const o = await z.generateAsync({ type: "uint8array" }); let s = ""; o.forEach((c) => { s += String.fromCharCode(c); }); return btoa(s); })()`).then((/** @type {string} */ s) => Buffer.from(s, "base64"));
  const layout = (/** @type {string} */ to) => js(`(() => { window.__done = false; Promise.resolve(setViewLayoutPref("${to}")).then(() => { window.__done = true; }); })()`);

  await test("długi plik: sam, po innym pliku i po powrocie na kartę ma tyle samo stron i tę samą interlinię", async () => {
    const file = await long();
    await pick("dlugi.docx", file); await ready("dlugi.docx");
    const alone = await settled();
    await page.reload({ waitUntil: "load" });
    await until(`typeof dwbOpenDocs !== "undefined"`);
    await pick("stary.docx", sample("przewodnik.docx")); await until(`currentFileName === "stary.docx"`); await idle();
    await pick("dlugi.docx", file); await ready("dlugi.docx");
    const after = diff(alone, await settled());
    await tab("stary.docx"); await tab("dlugi.docx");
    const back = diff(alone, await settled());
    return [alone.strony > 5 && after.same && back.same, { stron: alone.strony, after, back }];
  });
  // plik otwiera się w Czytaniu: zablokowany akapit przypisu liczył się jako jedna linijka wyższa niż strona i brakowało strony
  await test("długi przypis pod tekstem w kolumnach ma w Czytaniu tyle samo stron co w Edycji", async () => {
    const { buildDocx, lines, ref, notesPart, words } = notesDoc;
    await pick("kolumny.docx", await buildDocx({ body: lines(10, "k", { 5: ref(1), 8: ref(2) }), sectPr: '<w:cols w:num="2" w:space="708"/>', extraParts: notesPart([words("a", 190), "b000 krótki"]) })); await ready("kolumny.docx");
    const pages = async (/** @type {boolean} */ read) => { await js(`appFrame.setReadOnly(${read})`); await idle(); await js(`waitDocFontsSettled(docCanvasEl)`); await js(`dwbPageBreaks.compute()`); return js(`[docCanvasEl.querySelectorAll(".dwb-page-gap-band").length + 1, docCanvasEl.querySelectorAll(".dwb-page-break").length].join("/")`); };
    const czytanie = await pages(true), edycja = await pages(false);
    return [czytanie === edycja && edycja === "3/0", { czytanie, edycja }];
  });
  await test("wzory z różnymi stylami: po otwarciu przy innym pliku wyglądają jak osobno", async () => {
    const bad = [];
    for (const name of ["sample", "forms-sample", "notes-sample", "styled-sample", "headings-sample"]) {
      const clean = () => js(`(async () => { while (originalFileBytes) { clearDocumentState(); await dwbOpenDocs._idle(); } })()`);
      await clean(); await pick(`${name}.docx`, sample(`${name}.docx`)); await ready(`${name}.docx`);
      const alone = await settled();
      await clean(); await pick("stary.docx", sample("przewodnik.docx")); await ready("stary.docx");
      await pick(`${name}.docx`, sample(`${name}.docx`)); await ready(`${name}.docx`);
      const d = diff(alone, await settled());
      if (!d.same) bad.push({ name, ...d });
    }
    return [!bad.length, bad];
  });
  for (const at of ["repairDocxFontNames", "loadFallbackDocFont", "applyImageAltTexts"]) await test(`stary dokument nie zmienia wyglądu, gdy obok rysuje się nowy (${at})`, async () => {
    await open("umowa.docx");
    const was = await settled();
    // najgorsza chwila: od pierwszych stylów nowego pliku w stronie do podmiany
    await js(`(() => { window.__seen = []; new MutationObserver(() => { const p = collectPreviewParagraphElements(docCanvasEl.querySelector(".docx-preview-host"))[2]; if (currentFileName === "umowa.docx" && p) requestAnimationFrame(() => { if (p.isConnected && currentFileName === "umowa.docx") __seen.push(p.offsetHeight + "|" + getComputedStyle(p).lineHeight); }); }).observe(document.body, { childList: true, subtree: true }); })()`);
    await js(`__hold("${at}")`);
    await pick("nowy.docx", sample("przewodnik.docx")); await until(`window.__at`);
    await page.waitForTimeout(200);
    const d = diff(was, await js(LOOK));
    await js(`__release()`); await ready("nowy.docx");
    const seen = await js(`[...new Set(__seen)]`);
    return [d.same && seen.length <= 1, { ...d, seen }];
  });
  await test("widok mobilny: pierwszy rysunek, następny i powrót do tej samej szerokości okna wyglądają tak samo", async () => {
    await js(`setViewLayoutPref("mobile")`); await page.setViewportSize({ width: 700, height: 900 });
    await pick("nowy.docx", sample("przewodnik.docx")); await ready("nowy.docx");
    const first = await settled();
    await js(`rerenderKeepingEdits()`);
    const again = diff(first, await settled());
    await page.setViewportSize({ width: 420, height: 900 }); await settled();
    const narrow = await js(LOOK); await js(`rerenderKeepingEdits()`);
    const narrowAgain = diff(narrow, await settled());
    await page.setViewportSize({ width: 700, height: 900 });
    const back = diff(first, await settled());
    await page.setViewportSize({ width: 1280, height: 900 });
    return [again.same && narrowAgain.same && back.same, { again, narrowAgain, back }];
  });
  // wzór: ten sam plik otwarty osobno, od razu w tym układzie i oknie
  const WIDE = { width: 1280, height: 900 }, NARROW = { width: 700, height: 900 };
  for (const [what, from, to, size] of /** @type {[string, string, string, typeof WIDE][]} */ ([["układ zmieniony na mobilny", "desktop", "mobile", WIDE], ["układ zmieniony na strony", "mobile", "desktop", WIDE], ["okno zwężone", "mobile", "mobile", NARROW]])) await test(`${what} w trakcie otwierania: nowy plik jest ułożony jak trzeba`, async () => {
    await js(`setViewLayoutPref("${to}")`); await page.setViewportSize(size);
    await pick("nowy.docx", sample("przewodnik.docx")); await ready("nowy.docx");
    const alone = await settled();
    await js(`(async () => { clearDocumentState(); await dwbOpenDocs._idle(); await setViewLayoutPref("${from}"); })()`); await page.setViewportSize(WIDE);
    await open("umowa.docx");
    await js(`__hold("applyImageAltTexts")`);
    await pick("nowy.docx", sample("przewodnik.docx")); await until(`window.__at`);
    if (from !== to) { await layout(to); await until(`window.__done`); }
    await page.setViewportSize(size); await page.waitForTimeout(500);
    await js(`__release()`); await ready("nowy.docx");
    const d = diff(alone, await settled());
    await page.setViewportSize(WIDE);
    return [d.same, d];
  });
});
