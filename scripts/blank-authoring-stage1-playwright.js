// blank-authoring-stage1-playwright.js — weryfikacja Etapu 1 tworzenia od pustej kartki:
//   1. Równania OMML (wstaw, podgląd MathML, edycja po kliknięciu, pisanie obok, Enter, Backspace, Cofnij)
//   2. Obramowanie i cieniowanie akapitu (w:pBdr, w:shd)
//   3. Paginacja akapitu (keepNext, keepLines, pageBreakBefore, widowControl) i w:cantSplit tabeli
//   4. Odsyłacze (REF, PAGEREF, NOTEREF) jako edytowalne wyspy z automatyczną zakładką _Ref…
//   5. Walidacja wynikowego .docx przez ooxml-validate.js (ECMA-376 / Open XML SDK)

const fs = require("fs");
const os = require("os");
const path = require("path");
const { execFileSync } = require("child_process");
const pw = require("playwright");
const { APP_URL } = require("./docx-test-helpers");

const ENGINE = process.env.ENGINE === "webkit" ? "webkit" : "chromium";
const results = [];
const check = (name, ok, detail) => results.push({ name, ok: !!ok, detail });
const idle = (page) =>
  page
    .waitForFunction(() => document.getElementById("loadingOverlay")?.classList.contains("hidden") && !inlineLocksPending, null, { timeout: 20000 })
    .then(() => page.waitForTimeout(350));

async function run() {
  const browser = await pw[ENGINE].launch({ headless: true });
  const context = await browser.newContext({ serviceWorkers: "block", viewport: { width: 1280, height: 900 } });
  await context.addInitScript(() => sessionStorage.setItem("introPlayed", "true"));
  const page = await context.newPage();
  const errors = [];
  page.on("pageerror", (e) => errors.push(e.message));
  page.on("dialog", (d) => d.accept());
  await page.addInitScript(() => { window.__dwbAutoDialog = "accept"; });

  await page.goto(APP_URL, { waitUntil: "load" });
  await page.evaluate(() => document.getElementById("heroSplash")?.remove());
  await page.evaluate(() => composeUi.createNew("blank"));
  await page.waitForSelector(".docx-preview-host p.docx-editable-p", { timeout: 20000 });
  await idle(page);

  // ── 1. Równania OMML ────────────────────────────────────────────────────────
  await page.keyboard.type("Wzór: ");
  await idle(page);
  await page.evaluate(() => {
    dwbRibbon.select("insert");
    document.querySelector('[data-rb-act="math"]').click();
  });
  await page.waitForSelector(".compose-pop-math .math-input", { timeout: 8000 });
  // klik szablonu ułamka + dopisanie pierwiastka
  await page.click('.compose-pop-math .math-tpl-btn:first-child');
  await page.fill(".compose-pop-math .math-input", "\\frac{a+b}{2} + \\sqrt{x^2 + 1}");
  const previewHasMfrac = await page.evaluate(() => !!document.querySelector(".compose-pop-math .math-preview mfrac") && !!document.querySelector(".compose-pop-math .math-preview msqrt"));
  check("math: podgląd MathML na żywo (mfrac + msqrt)", previewHasMfrac);

  await page.click(".compose-pop-math .math-ok");
  await idle(page);
  const afterMath = await page.evaluate(() => {
    const p = document.querySelector(".docx-preview-host p");
    const isl = p?.querySelector(".dwb-math-island");
    return { editable: p?.classList.contains("docx-editable-p"), locked: p?.dataset.lock || "", hasIsl: !!isl, hasMath: !!isl?.querySelector("math") };
  });
  check("math: akapit z równaniem jest edytowalny (wyspa, bez lockObject)", afterMath.editable && !afterMath.locked && afterMath.hasIsl && afterMath.hasMath, JSON.stringify(afterMath));

  // klik w istniejące równanie → otwiera edycję z zapisem liniowym
  await page.click(".dwb-math-island");
  await page.waitForSelector(".compose-pop-math .math-input", { timeout: 8000 });
  const loadedExpr = await page.inputValue(".compose-pop-math .math-input");
  check("math: klik w równanie ładuje zapis liniowy do edycji", loadedExpr.includes("\\frac") && loadedExpr.includes("\\sqrt"), loadedExpr);

  await page.fill(".compose-pop-math .math-input", "\\lim_{x \\to 0} \\frac{\\sin x}{x} = 1");
  await page.click(".compose-pop-math .math-ok");
  await idle(page);

  // dopisz tekst obok równania i naciśnij Enter
  await page.evaluate(() => {
    const p = document.querySelector(".docx-preview-host p.docx-editable-p");
    const r = document.createRange();
    r.selectNodeContents(p);
    r.collapse(false);
    p.closest(".docx-edit-root").focus({ preventScroll: true });
    getSelection().removeAllRanges();
    getSelection().addRange(r);
  });
  await page.keyboard.type(" koniec");
  await page.keyboard.press("Enter");
  await page.keyboard.type("Rozdział pierwszy");
  await idle(page);

  const mathSaved = await page.evaluate(async () => {
    const z = await JSZip.loadAsync(await buildDocumentForSave());
    const xml = await z.file("word/document.xml").async("string");
    return { hasLimLow: xml.includes("<m:limLow>"), hasFrac: xml.includes("<m:f>"), hasTail: xml.includes("koniec") };
  });
  check("math: edycja + pisanie obok + Enter zachowują OMML i tekst", mathSaved.hasLimLow && mathSaved.hasFrac && mathSaved.hasTail, JSON.stringify(mathSaved));

  // ── 2. Obramowanie i cieniowanie akapitu ───────────────────────────────────
  await page.evaluate(() => {
    dwbRibbon.select("home");
    document.querySelector('[data-rb-act="paraBorder"]').click();
  });
  await page.waitForSelector(".compose-pop-pborder", { timeout: 8000 });
  await page.click('.compose-pop-pborder [data-preset="box"]');
  await page.selectOption(".compose-pop-pborder .pb-style", "dashed");
  await page.click('.compose-pop-pborder .pb-bdr-colors [data-val="1F5FBF"]');
  await page.click('.compose-pop-pborder .pb-shd-colors [data-val="EEF3FB"]');
  await page.click(".compose-pop-pborder .pb-ok");
  await idle(page);

  const bdrSaved = await page.evaluate(async () => {
    const z = await JSZip.loadAsync(await buildDocumentForSave());
    const doc = new DOMParser().parseFromString(await z.file("word/document.xml").async("string"), "application/xml");
    const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    const p = [...doc.getElementsByTagNameNS(W, "p")].find((x) => x.textContent.includes("Rozdział pierwszy"));
    const pBdr = p?.getElementsByTagNameNS(W, "pBdr")[0];
    const shd = p?.getElementsByTagNameNS(W, "shd")[0];
    return {
      sides: pBdr ? [...pBdr.childNodes].map((n) => n.localName) : [],
      val: pBdr?.getElementsByTagNameNS(W, "top")[0]?.getAttributeNS(W, "val"),
      color: pBdr?.getElementsByTagNameNS(W, "top")[0]?.getAttributeNS(W, "color"),
      fill: shd?.getAttributeNS(W, "fill"),
    };
  });
  check("pBdr/shd: 4 boki w kolejności OOXML + styl + kolor + tło", bdrSaved.sides.join(",") === "top,left,bottom,right" && bdrSaved.val === "dashed" && bdrSaved.color === "1F5FBF" && bdrSaved.fill === "EEF3FB", JSON.stringify(bdrSaved));

  // nadaj styl Nagłówek 1, żeby przetestować też odsyłacz do nagłówka
  await page.evaluate(() => composeUi.applyStyle("h1"));
  await idle(page);

  // ── 3. Paginacja akapitu (keepNext, keepLines, pageBreakBefore, widowControl) ──
  await page.keyboard.press("End");
  await page.keyboard.press("Enter");
  await page.keyboard.type("Akapit z paginacją");
  await idle(page);
  await page.evaluate(() => {
    dwbRibbon.select("layout");
    document.querySelector('[data-rb-act="layoutForm"]').click();
  });
  await page.waitForSelector(".compose-pop-layout .lf-keep-next", { timeout: 8000 });
  await page.check(".compose-pop-layout .lf-keep-next");
  await page.check(".compose-pop-layout .lf-keep-lines");
  await page.check(".compose-pop-layout .lf-break-before");
  await page.uncheck(".compose-pop-layout .lf-widow");
  await page.click(".compose-pop-layout .lf-ok");
  await idle(page);

  const pagSaved = await page.evaluate(async () => {
    const z = await JSZip.loadAsync(await buildDocumentForSave());
    const doc = new DOMParser().parseFromString(await z.file("word/document.xml").async("string"), "application/xml");
    const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    const p = [...doc.getElementsByTagNameNS(W, "p")].find((x) => x.textContent.includes("Akapit z paginacją"));
    const pPr = p && [...p.childNodes].find((n) => n.localName === "pPr");
    const kid = (k) => pPr && [...pPr.childNodes].find((n) => n.localName === k);
    return {
      keepNext: !!kid("keepNext"),
      keepLines: !!kid("keepLines"),
      pageBreakBefore: !!kid("pageBreakBefore"),
      widowVal: kid("widowControl")?.getAttributeNS(W, "val") || "",
    };
  });
  check("paginacja akapitu: keepNext + keepLines + pageBreakBefore + widowControl=0", pagSaved.keepNext && pagSaved.keepLines && pagSaved.pageBreakBefore && pagSaved.widowVal === "0", JSON.stringify(pagSaved));

  // ── 4. Odsyłacze (REF + PAGEREF + NOTEREF) ─────────────────────────────────
  await page.keyboard.press("End");
  await page.keyboard.press("Enter");
  await page.keyboard.type("Przypis test");
  await idle(page);
  await page.evaluate(() => composeUi.insertNote("footnote"));
  await idle(page);

  await page.evaluate(() => {
    const ps = [...document.querySelectorAll(".docx-preview-host section.docx > article p.docx-editable-p")];
    const p = ps[ps.length - 1];
    const r = document.createRange();
    r.selectNodeContents(p);
    r.collapse(false);
    p.closest(".docx-edit-root").focus({ preventScroll: true });
    getSelection().removeAllRanges();
    getSelection().addRange(r);
  });
  await page.keyboard.press("Enter");
  await page.keyboard.type("Patrz: ");
  await idle(page);

  await page.evaluate(() => {
    dwbRibbon.select("insert");
    document.querySelector('[data-rb-act="xref"]').click();
  });
  await page.waitForSelector(".compose-pop-xref .xr-ok:not([disabled])", { timeout: 8000 });
  await page.click(".compose-pop-xref .xr-ok");
  await idle(page);

  await page.keyboard.type(" str. ");
  await idle(page);
  await page.evaluate(() => document.querySelector('[data-rb-act="xref"]').click());
  await page.waitForSelector(".compose-pop-xref .xr-as", { timeout: 8000 });
  await page.selectOption(".compose-pop-xref .xr-as", "PAGEREF");
  await page.click(".compose-pop-xref .xr-ok");
  await idle(page);

  await page.keyboard.type(" nota ");
  await idle(page);
  await page.evaluate(() => document.querySelector('[data-rb-act="xref"]').click());
  await page.waitForSelector(".compose-pop-xref .xr-type", { timeout: 8000 });
  await page.selectOption(".compose-pop-xref .xr-type", "footnote");
  await page.click(".compose-pop-xref .xr-ok");
  await idle(page);

  const xrefState = await page.evaluate(async () => {
    const anchors = [...document.querySelectorAll("a.doc-xref")];
    const p = anchors[0]?.closest("p");
    const z = await JSZip.loadAsync(await buildDocumentForSave());
    const xml = await z.file("word/document.xml").async("string");
    return {
      domCount: anchors.length,
      editable: p?.classList.contains("docx-editable-p"),
      locked: p?.dataset.lock || "",
      hasRef: /w:instr=" REF _Ref\d+ \\h "/.test(xml),
      hasPageRef: /w:instr=" PAGEREF _Ref\d+ \\h "/.test(xml),
      hasNoteRef: /w:instr=" NOTEREF _Ref\d+ \\f \\h "/.test(xml),
      flds: xml.match(/<w:fldSimple[^>]*>/g) || [],
    };
  });
  check("odsyłacze: REF + PAGEREF + NOTEREF w XML, klikalne i edytowalne", xrefState.domCount >= 3 && xrefState.editable && !xrefState.locked && xrefState.hasRef && xrefState.hasPageRef && xrefState.hasNoteRef, JSON.stringify(xrefState));

  // ── 5. Tabela + w:cantSplit ─────────────────────────────────────────────────
  await page.keyboard.press("End");
  await page.keyboard.press("Enter");
  await idle(page);
  await page.evaluate(() => composeUi.insertTable(2, 2));
  await idle(page);
  await page.evaluate(() => composeUi.tableAction("cantSplit"));
  await idle(page);

  const cantSplitOk = await page.evaluate(async () => {
    const z = await JSZip.loadAsync(await buildDocumentForSave());
    const xml = await z.file("word/document.xml").async("string");
    return xml.includes("<w:cantSplit");
  });
  check("tabela: w:cantSplit zapisany w trPr", cantSplitOk);

  // ── 6. Walidacja OOXML zapisanego dokumentu ────────────────────────────────
  const savedB64 = await page.evaluate(async () => {
    const u8 = await buildDocumentForSave();
    let s = "";
    for (let i = 0; i < u8.length; i++) s += String.fromCharCode(u8[i]);
    return btoa(s);
  });
  const tmpFile = path.join(os.tmpdir(), `dwb-stage1-${ENGINE}.docx`);
  fs.writeFileSync(tmpFile, Buffer.from(savedB64, "base64"));
  let ooxmlOk = false;
  let ooxmlOut = "";
  try {
    ooxmlOut = execFileSync("node", ["scripts/ooxml-validate.js", tmpFile], { encoding: "utf8" });
    ooxmlOk = true;
  } catch (e) {
    ooxmlOut = (e.stdout || "") + (e.stderr || "") || e.message;
  } finally {
    try { fs.unlinkSync(tmpFile); } catch (_) {}
  }
  check("ooxml:validate: 0 błędów schematu", ooxmlOk, ooxmlOut.trim().slice(0, 300));
  check("brak błędów JS na stronie", errors.length === 0, errors.join("; "));

  await browser.close();
  let failed = 0;
  for (const r of results) {
    console.log(`${r.ok ? "PASS" : "FAIL"} [${ENGINE}] ${r.name}${r.detail ? " — " + r.detail : ""}`);
    if (!r.ok) failed++;
  }
  process.exit(failed ? 1 : 0);
}

run().catch((e) => { console.error(e); process.exit(1); });
