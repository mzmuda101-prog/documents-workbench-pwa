// @ts-check
// Plik otwarty przy innym otwartym pliku wygląda tak samo jak otwarty osobno (interlinia, wysokości, liczba stron), a dokument,
// w którym człowiek jeszcze pisze, nie zmienia wyglądu, gdy obok rysuje się następny. ONLY=słowo, ENGINE=webkit.
import { suite, sample } from "../bez-strat-helpers.mjs";

await suite("bez-strat-wyglad", async ({ page, js, until, idle, pick, ready, open, tab, test }) => {
  // przewodnik ma inne style niż reszta: to po nim widać było cudzą interlinię
  const LOOK = `(() => ({ strony: docCanvasEl.querySelectorAll(".dwb-page-gap").length, wysokosc: docCanvasEl.scrollHeight, akapity: collectPreviewParagraphElements(docCanvasEl.querySelector(".docx-preview-host")).map((p) => { const c = getComputedStyle(p), s = getComputedStyle(p.querySelector("span") || p); return [Math.round(p.offsetHeight), c.lineHeight, c.marginTop, c.marginBottom, c.textIndent, s.fontSize, s.fontFamily, s.color].join("|"); }) }))()`;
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
  // wzór: ten sam plik otwarty osobno, od razu w tym układzie i oknie
  const WIDE = { width: 1280, height: 900 }, NARROW = { width: 700, height: 900 };
  for (const [what, from, to, size] of /** @type {[string, string, string, typeof WIDE][]} */ ([["układ zmieniony na mobilny", "desktop", "mobile", WIDE], ["układ zmieniony na strony", "mobile", "desktop", WIDE], ["okno zwężone", "mobile", "mobile", NARROW]])) await test(`${what} w trakcie otwierania: nowy plik jest ułożony jak trzeba`, async () => {
    await js(`setViewLayoutPref("${to}")`); await page.setViewportSize(size);
    await pick("nowy.docx", sample("przewodnik.docx")); await ready("nowy.docx");
    await settled(); await js(`rerenderKeepingEdits()`); // WebKit: pierwszy rysunek i każdy następny różnią się o 2-3 px, na main też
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
