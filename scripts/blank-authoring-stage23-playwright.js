// blank-authoring-stage23-playwright.js — weryfikacja Etapu 2 i 3 tworzenia od pustej kartki:
//   - luka 5: pola formularza (comboBox, multiLine, label, checked, lock) + wskazówka pustego panelu
//   - luka 6: numeracja przypisów (w:footnotePr / w:endnotePr)
//   - luka 7: obraz dekoracyjny (adec:decorative)
//   - luka 8: znaki specjalne (NBSP, softHyphen, noBreakHyphen) + edytowalny noBreakHyphen
//   - luka 9: pole tekstowe (kursywa, podkreślenie, kolor tekstu, pion, kolory ramki/tła)
//   - luka 10: Wstążka Klasyczna (Utwórz/Zaktualizuj styl, poprawne strzałki dd)
//   - luka 11: Telefon 390 px (karta Korespondencja, czcionka/indeksy/malarz/równanie/tabela + brak overflow)
//   - luka 12: Metadane (subject, description) + scanPlaceholders w nagłówku
//   - luka 13: Tabela > 8×8 (10×4), wymiary z okna, podział kolumny, Backstage Porównaj, .needs-doc
//   - break-ui: najgorsze dane (długie nazwy przy 390 px) + walidacja OOXML (0 błędów)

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

// Minimalny poprawny PNG 1×1 px
const TINY_PNG = new Uint8Array([
  137, 80, 78, 71, 13, 10, 26, 10, 0, 0, 0, 13, 73, 72, 68, 82, 0, 0, 0, 1, 0, 0, 0, 1, 8, 2, 0, 0, 0, 144, 119, 83,
  222, 0, 0, 0, 12, 73, 68, 65, 84, 8, 215, 99, 248, 207, 192, 0, 0, 3, 1, 1, 0, 24, 221, 141, 176, 0, 0, 0, 0, 73, 69,
  78, 68, 174, 66, 96, 130,
]);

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

  // ── Luka 13 (menu bez dokumentu): .needs-doc + Backstage Porównaj ──────────
  const menuMeta = await page.evaluate(() => ({
    psNeedsDoc: document.getElementById("pageSetupMenuItem")?.classList.contains("needs-doc"),
    ppNeedsDoc: document.getElementById("printPreviewMenuItem")?.classList.contains("needs-doc"),
    bsCompareBtn: !!document.querySelector('.bs-nav [data-bs-go="compare"]'),
  }));
  check("menu/backstage: .needs-doc na Układ/Wydruk + przycisk Porównaj w Backstage", menuMeta.psNeedsDoc && menuMeta.ppNeedsDoc && menuMeta.bsCompareBtn, JSON.stringify(menuMeta));

  await page.evaluate(() => composeUi.createNew("blank"));
  await page.waitForSelector(".docx-preview-host p.docx-editable-p", { timeout: 20000 });
  await idle(page);

  // ── Luka 5: Formularze (comboBox + multiLine + label + checked + lock) ─────
  const emptyFormHint = await page.evaluate(() => t("formsNone"));
  check("formularz: pusty komunikat wskazuje Wstaw → Pole formularza", /Wstaw|Insert/.test(emptyFormHint), emptyFormHint);

  await page.keyboard.type("Pole: ");
  await idle(page);
  await page.evaluate(() => composeUi.openFormFieldDialog(document.getElementById("insertMenuBtn"), "comboBox"));
  await page.waitForSelector(".compose-pop-ffield .ff-kind", { timeout: 8000 });
  await page.fill(".compose-pop-ffield .ff-label", "Aleksandra Wiśniewska-Kowalczyk");
  await page.fill(".compose-pop-ffield .lf-options", "Opcja A\nOpcja B");
  await page.selectOption(".compose-pop-ffield .ff-lock", "sdtLocked");
  await page.click(".compose-pop-ffield .lf-ok");
  await idle(page);

  await page.evaluate(() => composeUi.openFormFieldDialog(document.getElementById("insertMenuBtn"), "text"));
  await page.waitForSelector(".compose-pop-ffield .ff-multi", { timeout: 8000 });
  await page.fill(".compose-pop-ffield .ff-label", "Uwagi");
  await page.check(".compose-pop-ffield .ff-multi");
  await page.click(".compose-pop-ffield .lf-ok");
  await idle(page);

  await page.evaluate(() => composeUi.openFormFieldDialog(document.getElementById("insertMenuBtn"), "checkbox"));
  await page.waitForSelector(".compose-pop-ffield .ff-checked", { timeout: 8000 });
  await page.fill(".compose-pop-ffield .ff-label", "Zgoda");
  await page.check(".compose-pop-ffield .ff-checked");
  await page.click(".compose-pop-ffield .lf-ok");
  await idle(page);

  const formXml = await page.evaluate(async () => {
    const z = await JSZip.loadAsync(await buildDocumentForSave());
    const xml = await z.file("word/document.xml").async("string");
    return {
      hasCombo: xml.includes("<w:comboBox>"),
      hasLock: xml.includes('w:val="sdtLocked"'),
      hasAlias: xml.includes('w:alias w:val="Aleksandra Wiśniewska-Kowalczyk"'),
      hasMulti: xml.includes('w:multiLine="1"'),
      hasChecked: xml.includes('w14:checked w14:val="1"'),
    };
  });
  check("formularze: comboBox + lock + alias + multiLine + checkbox checked", Object.values(formXml).every(Boolean), JSON.stringify(formXml));

  // ── Luka 8: Znaki specjalne (NBSP, softHyphen, noBreakHyphen) ──────────────
  await page.keyboard.press("End");
  await page.keyboard.press("Enter");
  await page.keyboard.type("e");
  await page.evaluate(() => {
    dwbRibbon.select("insert");
    document.querySelector('[data-rb-act="symbol"]').click();
  });
  await page.waitForSelector('.symbol-sets button[data-set="special"]', { timeout: 8000 });
  await page.click('.symbol-sets button[data-set="special"]');
  // 3. przycisk w Specjalne to niełamliwy łącznik U+2011, 2. to SHY, 1. to NBSP
  await page.click('.compose-pop-symbols .symbol-sets + .symbol-pick button[data-i="2"]');
  await page.keyboard.type("mail");
  await page.evaluate(() => document.querySelector('[data-rb-act="symbol"]').click());
  await page.waitForSelector('.symbol-sets button[data-set="special"]', { timeout: 8000 });
  await page.click('.symbol-sets button[data-set="special"]');
  await page.click('.compose-pop-symbols .symbol-sets + .symbol-pick button[data-i="0"]');
  await page.keyboard.type("słowo");
  await page.evaluate(() => document.querySelector('[data-rb-act="symbol"]').click());
  await page.waitForSelector('.symbol-sets button[data-set="special"]', { timeout: 8000 });
  await page.click('.symbol-sets button[data-set="special"]');
  await page.click('.compose-pop-symbols .symbol-sets + .symbol-pick button[data-i="1"]');
  await page.keyboard.type("koniec");
  await idle(page);

  // przeładuj zapisane bajty i sprawdź, że akapit z noBreakHyphen NIE jest zablokowany!
  const specCheck = await page.evaluate(async () => {
    const bytes = await buildDocumentForSave();
    const z = await JSZip.loadAsync(bytes);
    const xml = await z.file("word/document.xml").async("string");
    await reloadFromBytes(bytes);
    return { hasNbh: xml.includes("<w:noBreakHyphen"), hasShy: xml.includes("<w:softHyphen"), hasNbsp: xml.includes("\u00a0") };
  });
  await idle(page);
  const nbhEditable = await page.evaluate(() => {
    const p = [...document.querySelectorAll(".docx-preview-host p")].find((x) => x.textContent.includes("mail"));
    return { editable: p?.classList.contains("docx-editable-p"), lock: p?.dataset.lock || "", hasGlyph: p?.textContent.includes("\u2011") };
  });
  check("znaki specjalne: NBSP + softHyphen + noBreakHyphen w XML i edytowalny po otwarciu", specCheck.hasNbh && specCheck.hasShy && specCheck.hasNbsp && nbhEditable.editable && !nbhEditable.lock && nbhEditable.hasGlyph, JSON.stringify({ specCheck, nbhEditable }));

  // ── Luka 6: Numeracja przypisów (w:footnotePr / w:endnotePr) ───────────────
  await page.evaluate(() => composeUi.openNotesNumberingForm(document.getElementById("insertMenuBtn")));
  await page.waitForSelector(".compose-pop-notesnum .nn-f-fmt", { timeout: 8000 });
  await page.selectOption(".compose-pop-notesnum .nn-f-fmt", "upperRoman");
  await page.fill(".compose-pop-notesnum .nn-f-start", "3");
  await page.selectOption(".compose-pop-notesnum .nn-f-rest", "eachSect");
  await page.selectOption(".compose-pop-notesnum .nn-e-fmt", "lowerLetter");
  await page.click(".compose-pop-notesnum .nn-ok");
  await idle(page);

  const notesPr = await page.evaluate(async () => {
    const z = await JSZip.loadAsync(await buildDocumentForSave());
    const xml = await z.file("word/document.xml").async("string");
    return {
      fnFmt: xml.includes("<w:footnotePr>") && xml.includes('w:val="upperRoman"') && xml.includes('w:val="3"') && xml.includes('w:val="eachSect"'),
      enFmt: xml.includes("<w:endnotePr>") && xml.includes('w:val="lowerLetter"'),
    };
  });
  check("numeracja przypisów: w:footnotePr (upperRoman, start=3, eachSect) + w:endnotePr", notesPr.fnFmt && notesPr.enFmt, JSON.stringify(notesPr));

  // ── Luka 7: Obraz dekoracyjny (adec:decorative) ────────────────────────────
  await page.evaluate(async (pngArr) => {
    const p = [...document.querySelectorAll(".docx-preview-host p.docx-editable-p")].pop();
    const r = document.createRange();
    r.selectNodeContents(p);
    r.collapse(false);
    p.closest(".docx-edit-root").focus({ preventScroll: true });
    getSelection().removeAllRanges();
    getSelection().addRange(r);
    const file = new File([new Uint8Array(pngArr)], "dot.png", { type: "image/png" });
    await composeUi.insertImageFile(file);
  }, [...TINY_PNG]);
  await idle(page);
  await page.evaluate(() => composeUi.openImageAlt(0));
  await page.waitForSelector(".compose-pop-form .alt-deco", { timeout: 8000 });
  await page.check(".compose-pop-form .alt-deco");
  await page.click(".compose-pop-form .lf-ok");
  await page.waitForSelector('.docx-preview-host img[data-dwb-decorative="1"]', { timeout: 6000 }).catch(() => {});
  await idle(page);

  const decoCheck = await page.evaluate(async () => {
    const z = await JSZip.loadAsync(await buildDocumentForSave());
    const xml = await z.file("word/document.xml").async("string");
    const img = document.querySelector(".docx-preview-host img");
    return { xmlDeco: xml.includes("adec:decorative") && xml.includes('val="1"'), domDeco: img?.dataset.dwbDecorative === "1", ariaHidden: img?.getAttribute("aria-hidden") === "true" };
  });
  check("obraz dekoracyjny: adec:decorative w XML + aria-hidden w DOM", decoCheck.xmlDeco && decoCheck.domDeco && decoCheck.ariaHidden, JSON.stringify(decoCheck));

  // ── Luka 9: Pole tekstowe (I, U, kolor tekstu, pion, kolory ramki/tła) ────
  await page.evaluate(async () => { await dwbTextbox.insert(); });
  await idle(page);
  const tbSaved = await page.evaluate(async () => {
    await applyDocumentEdit({ op: "textbox", action: "format", index: 0, nth: 0, italic: true, underline: true, color: "C00000", vAnchor: "ctr", border: "1F5FBF", fill: "EEF3FB" });
    const z = await JSZip.loadAsync(await buildDocumentForSave());
    const xml = await z.file("word/document.xml").async("string");
    return {
      italic: xml.includes("<w:i/>"),
      underline: xml.includes('<w:u w:val="single"/>'),
      color: xml.includes('<w:color w:val="C00000"/>'),
      vAnchor: xml.includes('anchor="ctr"'),
      borderCol: xml.includes('<a:srgbClr val="1F5FBF"/>'),
      fillCol: xml.includes('<a:srgbClr val="EEF3FB"/>'),
    };
  });
  await idle(page);
  check("pole tekstowe: kursywa + podkreślenie + kolor tekstu + pion + kolory ramki/tła", Object.values(tbSaved).every(Boolean), JSON.stringify(tbSaved));

  // ── Luka 12: Metadane (subject, description) + scanPlaceholders w nagłówku ─
  await page.evaluate(async () => {
    if (typeof ensureLazyFeature === "function") await ensureLazyFeature("metadata");
    await applyDocumentEdit({ op: "headerFooter", header: { text: "Nagłówek {{klient_naglowek}}", align: "left" }, footer: { text: "", align: "left" } });
    document.getElementById("metaTitle").value = "Raport roczny";
    document.getElementById("metaCreator").value = "Mateusz";
    document.getElementById("metaSubject").value = "Finanse";
    document.getElementById("metaKeywords").value = "q4, raport";
    document.getElementById("metaDescription").value = "Opis dokumentu testowego";
    await applyMetadataEdit();
  });
  await idle(page);
  const metaAndPh = await page.evaluate(async () => {
    const bytes = await buildDocumentForSave();
    const meta = await extractCoreMetadataFromDocx(bytes);
    const ph = await scanPlaceholders(bytes);
    return { meta, phNames: ph.fields.map((f) => f.name) };
  });
  check("metadane + placeholdery: subject/description zapisane + {{klient_naglowek}} wykryty w nagłówku", metaAndPh.meta.subject === "Finanse" && metaAndPh.meta.description === "Opis dokumentu testowego" && metaAndPh.phNames.includes("klient_naglowek"), JSON.stringify(metaAndPh));

  // ── Luka 13: Tabela > 8×8 (10×4), wymiary z okna, podział kolumny ─────────
  await page.evaluate(() => {
    const ps = [...document.querySelectorAll(".docx-preview-host section.docx > article > p.docx-editable-p")];
    const p = ps[ps.length - 1];
    const r = document.createRange();
    r.selectNodeContents(p);
    r.collapse(false);
    p.closest(".docx-edit-root").focus({ preventScroll: true });
    getSelection().removeAllRanges();
    getSelection().addRange(r);
    dwbRibbon.select("insert");
    document.querySelector('[data-rb-act="table"]').click();
  });
  await page.waitForSelector('.compose-pop-table [data-tbl-custom="1"]', { timeout: 8000 });
  await page.click('.compose-pop-table [data-tbl-custom="1"]');
  await page.waitForSelector(".tc-cols", { timeout: 8000 });
  await page.fill(".tc-cols", "4");
  await page.fill(".tc-rows", "10");
  await page.click(".tc-ok");
  await idle(page);
  await page.evaluate(() => {
    const tdP = document.querySelector(".docx-preview-host table td p.docx-editable-p");
    if (tdP) {
      const r = document.createRange();
      r.selectNodeContents(tdP);
      r.collapse(true);
      tdP.closest(".docx-edit-root").focus({ preventScroll: true });
      getSelection().removeAllRanges();
      getSelection().addRange(r);
    }
    dwbRibbon.select("table");
    document.querySelector('[data-rb-act="tblSize"]').click();
  });
  await page.waitForSelector(".ts-colw", { timeout: 8000 });
  await page.fill(".ts-colw", "5");
  await page.fill(".ts-rowh", "1.5");
  await page.click(".ts-ok");
  await idle(page);

  await page.evaluate(async () => {
    const ps = [...document.querySelectorAll(".docx-preview-host section.docx > article > p.docx-editable-p")];
    const p = ps[ps.length - 1];
    const r = document.createRange();
    r.selectNodeContents(p);
    r.collapse(false);
    p.closest(".docx-edit-root").focus({ preventScroll: true });
    getSelection().removeAllRanges();
    getSelection().addRange(r);
    await composeUi.insertColumnBreak();
  });
  await idle(page);

  const tblAndCol = await page.evaluate(async () => {
    const z = await JSZip.loadAsync(await buildDocumentForSave());
    const doc = new DOMParser().parseFromString(await z.file("word/document.xml").async("string"), "application/xml");
    const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    const tbl = doc.getElementsByTagNameNS(W, "tbl")[0];
    const rows = tbl ? [...tbl.childNodes].filter((n) => n.localName === "tr").length : 0;
    const cols = tbl ? tbl.getElementsByTagNameNS(W, "gridCol").length : 0;
    const trHeight = !!tbl?.getElementsByTagNameNS(W, "trHeight").length;
    const colBr = [...doc.getElementsByTagNameNS(W, "br")].some((b) => (b.getAttributeNS(W, "type") || b.getAttribute("w:type")) === "column");
    return { rows, cols, trHeight, colBr };
  });
  check("tabela 10×4 + wymiary z okna + podział kolumny", tblAndCol.rows === 10 && tblAndCol.cols === 4 && tblAndCol.trHeight && tblAndCol.colBr, JSON.stringify(tblAndCol));

  // ── Luka 10: Wstążka Klasyczna (strzałki dd + Utwórz/Zaktualizuj styl) ─────
  const classicCheck = await page.evaluate(() => {
    document.querySelector('[data-rb-layout="classic"]')?.click();
    dwbRibbon.select("insert");
    const imgDd = !!document.querySelector('.rb-panel.rb-cl[data-rtab="insert"] [data-rb-act="image"] .rb-dd');
    const ffDd = !!document.querySelector('.rb-panel.rb-cl[data-rtab="insert"] [data-rb-act="formFields"] .rb-dd');
    dwbRibbon.select("home");
    const moreBtn = document.querySelector('.rb-panel.rb-cl .rb-sty-more button:last-child');
    moreBtn?.click();
    const labels = [...document.querySelectorAll(".compose-pop .compose-item-label")].map((x) => x.textContent.trim());
    document.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
    document.querySelector('[data-rb-layout="simple"]')?.click();
    return { imgDd, ffDd, hasNewStyle: labels.some((l) => /Nowy styl|Utwórz styl|New style/i.test(l)), hasUpdStyle: labels.some((l) => /Zaktualizuj|Update/i.test(l)) };
  });
  check("wstążka klasyczna: brak dd na Obraz, dd na Pole formularza, Utwórz/Zaktualizuj styl w menu", !classicCheck.imgDd && classicCheck.ffDd && classicCheck.hasNewStyle && classicCheck.hasUpdStyle, JSON.stringify(classicCheck));

  // ── Walidacja OOXML wygenerowanego dokumentu (wszystkie elementy naraz!) ───
  const savedB64 = await page.evaluate(async () => {
    const u8 = await buildDocumentForSave();
    let s = "";
    for (let i = 0; i < u8.length; i++) s += String.fromCharCode(u8[i]);
    return btoa(s);
  });
  const tmpFile = path.join(os.tmpdir(), `dwb-stage23-${ENGINE}.docx`);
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
  check("ooxml:validate: 0 błędów schematu (cały dokument Etapu 2+3)", ooxmlOk, ooxmlOut.trim().slice(0, 300));

  // ── Podgląd wydruku dokumentu ze wszystkimi nowymi elementami ──────────────
  await page.evaluate(() => document.getElementById("printPreviewMenuItem")?.click());
  await page.waitForSelector(".pp-overlay .pp-pages .pp-sheet, .pp-overlay .pp-pages section", { timeout: 15000 }).catch(() => {});
  const ppCheck = await page.evaluate(() => {
    const pages = document.querySelectorAll(".pp-overlay .pp-pages .pp-sheet, .pp-overlay .pp-pages section.docx");
    const host = document.querySelector(".pp-overlay .pp-pages");
    return {
      open: !!document.querySelector(".pp-overlay"),
      pageCount: pages.length,
      hasTable: !!host?.querySelector("table"),
      hasImg: !!host?.querySelector("img"),
    };
  });
  await page.keyboard.press("Escape");
  await page.waitForFunction(() => !document.querySelector(".pp-overlay"), { timeout: 8000 }).catch(() => {});
  const ppClosed = await page.evaluate(() => !document.querySelector(".pp-overlay"));
  check("podgląd wydruku: renderuje dokument z nowymi elementami i zamyka Esc", ppCheck.open && ppCheck.pageCount >= 1 && ppCheck.hasTable && ppCheck.hasImg && ppClosed, JSON.stringify({ ...ppCheck, ppClosed }));

  // ── Luka 11 + break-ui: Telefon 390 px ────────────────────────────────────
  await page.setViewportSize({ width: 390, height: 844 });
  await page.waitForTimeout(350);
  const phoneCheck = await page.evaluate(async () => {
    const bar = document.getElementById("phCmd");
    bar?.querySelector(".ph-tsw")?.click();
    await new Promise((r) => setTimeout(r, 120));
    const chips = [...(bar?.querySelectorAll(".ph-chip") || [])].map((c) => c.dataset.tab);
    const homeActs = [...(bar?.querySelectorAll(".ph-sheet-b .ph-item") || [])].map((b) => b.dataset.act);
    bar?.querySelector('.ph-chip[data-tab="mail"]')?.click();
    await new Promise((r) => setTimeout(r, 80));
    const mailActs = [...(bar?.querySelectorAll(".ph-sheet-b .ph-item") || [])].map((b) => b.dataset.act);
    bar?.querySelector('.ph-chip[data-tab="insert"]')?.click();
    await new Promise((r) => setTimeout(r, 80));
    const insActs = [...(bar?.querySelectorAll(".ph-sheet-b .ph-item") || [])].map((b) => b.dataset.act);
    bar?.querySelector(".ph-done")?.click();
    return {
      hasMailTab: chips.includes("mail"),
      hasHomeExtras: ["fontForm", "click:#fmtSub", "click:#fmtSuper", "click:#fmtPainterBtn", "paraBorder"].every((a) => homeActs.includes(a)),
      hasMailActs: ["panel:panel-placeholders", "panel:panel-forms", "click:#mmPickBtn"].every((a) => mailActs.includes(a)),
      hasInsExtras: ["math", "xref", "notesNum"].every((a) => insActs.includes(a)),
      noOverflow: document.documentElement.scrollWidth <= window.innerWidth + 2,
    };
  });
  check("telefon 390 px: karta Korespondencja + brakujące akcje + brak overflow", Object.values(phoneCheck).every(Boolean), JSON.stringify(phoneCheck));

  // break-ui: okno równania przy 390 px z długim wzorem nie wystaje poza ekran
  const mathMobileOk = await page.evaluate(async () => {
    const p = document.querySelector(".docx-preview-host p.docx-editable-p");
    if (p) {
      const r = document.createRange();
      r.selectNodeContents(p);
      r.collapse(false);
      p.closest(".docx-edit-root").focus({ preventScroll: true });
      getSelection().removeAllRanges();
      getSelection().addRange(r);
    }
    composeUi.openMathForm(document.getElementById("insertMenuBtn"));
    await new Promise((r) => setTimeout(r, 150));
    const pop = document.querySelector(".compose-pop-math");
    const inp = pop?.querySelector(".math-input");
    if (inp) {
      inp.value = "\\sum_{i=1}^{1284} \\frac{\\sqrt{x_i^2 + y_i^2 + z_i^2}}{\\alpha_i + \\beta_i + \\gamma_i} + \\int_{0}^{\\infty} e^{-t^2} dt";
      inp.dispatchEvent(new Event("input", { bubbles: true }));
    }
    await new Promise((r) => setTimeout(r, 100));
    const pr = pop?.getBoundingClientRect();
    const okr = pop?.querySelector(".math-ok")?.getBoundingClientRect();
    return {
      fitsWidth: !!pr && pr.left >= 0 && pr.right <= window.innerWidth + 1,
      okVisible: !!okr && okr.bottom <= window.innerHeight + 1 && okr.right <= window.innerWidth + 1,
    };
  });
  check("break-ui (390 px): okno równania z długim wzorem mieści się w ekranie", mathMobileOk.fitsWidth && mathMobileOk.okVisible, JSON.stringify(mathMobileOk));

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
