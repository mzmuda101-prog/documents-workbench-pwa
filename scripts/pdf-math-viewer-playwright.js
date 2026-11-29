// pdf-math-viewer-playwright.js — testy regresyjne Etapu 1 (wzory matematyczne 2D w PDF -> DOCX)
// i Etapu 2 (okno wyboru otwierania PDF + natywny podgląd PDF bez konwersji).
// Używa wyłącznie syntetycznego 2-stronicowego PDF-a budowanego w pamięci.

const fs = require("fs");
const os = require("os");
const path = require("path");
const { execFileSync } = require("child_process");
const pw = require("playwright");
const { APP_URL } = require("./docx-test-helpers");

const ENGINE = process.env.ENGINE === "webkit" ? "webkit" : "chromium";

// Minimalny poprawny 2-stronicowy PDF (612x792) z 2 wzorami 2D (lim + ułamek) na str. 1
// oraz zwykłym akapitem z podkreśleniem na str. 2 (strażnik braku fałszywych wykryć).
function buildSyntheticMathPdf() {
  const H = 792;
  const y = (top) => (H - top).toFixed(2);
  const esc = (s) => s.replace(/[\\()]/g, "\\$&");
  const txt = (font, sz, x, top, str) => `BT /${font} ${sz} Tf 1 0 0 1 ${x} ${y(top)} Tm (${esc(str)}) Tj ET`;
  const hline = (x0, x1, top, w = 0.5) => `q ${w} w 0 0 0 RG ${x0} ${y(top)} m ${x1} ${y(top)} l S Q`;

  const p1 = [
    txt("F2", 16, 60, 60, "Zadania matematyczne"),
    txt("F1", 12, 60, 96, "1. Obliczyc granice ciagu:"),
    // (a) lim_{n->inf} (2n + 1) / (5n + 3)
    txt("F1", 12, 76, 136, "(a)"),
    txt("F1", 12, 102, 136, "lim"),
    txt("F1", 8, 99, 143, "n->inf"),
    hline(132, 210, 132.8, 0.5),
    txt("F1", 12, 146, 127, "2n + 1"),
    txt("F1", 12, 146, 144, "5n + 3"),
    // (b) lim_{n->inf} (n + 4) / (3n + 2)
    txt("F1", 12, 76, 178, "(b)"),
    txt("F1", 12, 102, 178, "lim"),
    txt("F1", 8, 99, 185, "n->inf"),
    hline(132, 210, 174.8, 0.5),
    txt("F1", 12, 150, 169, "n + 4"),
    txt("F1", 12, 146, 186, "3n + 2"),
  ].join("\n");

  const p2 = [
    txt("F1", 12, 60, 80, "To jest zwykly akapit z podkreslonym slowem."),
    hline(188, 256, 82.2, 0.5),
    txt("F1", 12, 60, 94, "Druga linijka tekstu bezposrednio pod podkresleniem."),
    txt("F1", 12, 60, 128, "Trzeci wiersz tekstu testowego dla wyszukiwarki."),
  ].join("\n");

  const objs = [
    "1 0 obj << /Type /Catalog /Pages 2 0 R >> endobj",
    "2 0 obj << /Type /Pages /Kids [3 0 R 4 0 R] /Count 2 >> endobj",
    "3 0 obj << /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /Font << /F1 5 0 R /F2 6 0 R >> >> /Contents 7 0 R >> endobj",
    "4 0 obj << /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /Font << /F1 5 0 R /F2 6 0 R >> >> /Contents 8 0 R >> endobj",
    "5 0 obj << /Type /Font /Subtype /Type1 /BaseFont /Helvetica >> endobj",
    "6 0 obj << /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold >> endobj",
    `7 0 obj << /Length ${Buffer.byteLength(p1, "ascii")} >> stream\n${p1}\nendstream endobj`,
    `8 0 obj << /Length ${Buffer.byteLength(p2, "ascii")} >> stream\n${p2}\nendstream endobj`,
  ];

  let out = "%PDF-1.4\n";
  const offsets = [0];
  for (const o of objs) {
    offsets.push(Buffer.byteLength(out, "ascii"));
    out += o + "\n";
  }
  const xrefAt = Buffer.byteLength(out, "ascii");
  out += `xref\n0 ${objs.length + 1}\n0000000000 65535 f \n`;
  for (let i = 1; i <= objs.length; i++) {
    out += String(offsets[i]).padStart(10, "0") + " 00000 n \n";
  }
  out += `trailer << /Size ${objs.length + 1} /Root 1 0 R >>\nstartxref\n${xrefAt}\n%%EOF\n`;
  return Buffer.from(out, "ascii");
}

(async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "dwb-pdf-mv-"));
  const pdfPath = path.join(tmpDir, "synthetic-math.pdf");
  const docxPath = path.join(tmpDir, "converted-math.docx");
  fs.writeFileSync(pdfPath, buildSyntheticMathPdf());

  const fails = [];
  const check = (cond, msg) => { if (!cond) fails.push(msg); };
  const browser = await pw[ENGINE].launch({ headless: true });

  try {
    // ── 1) Desktop: okno wyboru, natywny podgląd PDF, szukanie, zoom, konwersja, karty ──
    const ctx = await browser.newContext({ serviceWorkers: "block", viewport: { width: 1280, height: 900 } });
    await ctx.addInitScript(() => sessionStorage.setItem("introPlayed", "true"));
    const page = await ctx.newPage();
    const errors = [];
    page.on("pageerror", (e) => errors.push(e.message));
    await page.goto(APP_URL, { waitUntil: "load" });
    await page.evaluate(() => document.getElementById("heroSplash")?.remove());

    // 1a) Otwarcie PDF bez zapamiętanego wyboru -> pokazuje okno wyboru; Anuluj zamyka czysto
    await page.setInputFiles("#fileInput", pdfPath);
    await page.waitForSelector("#pdfOpenChoiceDialog[open]", { timeout: 10000 });
    await page.click("#pdfChoiceCancel");
    await page.waitForFunction(() => !document.querySelector("#pdfOpenChoiceDialog[open]"), null, { timeout: 5000 });
    const afterCancel = await page.evaluate(() => ({
      hasDoc: document.body.classList.contains("has-document"),
      isPdf: document.body.classList.contains("is-pdf-view"),
    }));
    check(!afterCancel.hasDoc && !afterCancel.isPdf, `Anuluj zostawiło stan dokumentu: ${JSON.stringify(afterCancel)}`);

    // 1b) Ponowne otwarcie -> wybór "Otwórz jako PDF (podgląd)"
    await page.setInputFiles("#fileInput", pdfPath);
    await page.waitForSelector("#pdfOpenChoiceDialog[open]", { timeout: 10000 });
    await page.click("#pdfChoiceView");
    await page.waitForSelector(".pdfv-page canvas", { timeout: 20000 });
    await page.waitForFunction(() => {
      const c = document.querySelector(".pdfv-page canvas");
      return c && c.width > 100 && c.height > 100 && document.querySelectorAll(".pdfv-text-layer span").length > 0;
    }, null, { timeout: 20000 });

    const pdfViewState = await page.evaluate(() => ({
      isPdf: document.body.classList.contains("is-pdf-view"),
      barVisible: !document.getElementById("pdfViewBar")?.hidden,
      pageCountText: document.getElementById("pdfPageCount")?.textContent?.trim(),
      pages: document.querySelectorAll(".pdfv-page").length,
      textLayerText: [...document.querySelectorAll(".pdfv-text-layer span")].map((s) => s.textContent).join(" "),
      editHidden: getComputedStyle(document.querySelector(".rb-edit")).display === "none",
    }));
    check(pdfViewState.isPdf && pdfViewState.barVisible, `Tryb podglądu PDF nieaktywny: ${JSON.stringify(pdfViewState)}`);
    check(pdfViewState.pages === 2 && /1 \/ 2/.test(pdfViewState.pageCountText || ""), `Zły licznik stron PDF: ${pdfViewState.pageCountText}`);
    check(/Zadania/.test(pdfViewState.textLayerText), `Brak tekstu w TextLayer: ${pdfViewState.textLayerText.slice(0, 80)}`);
    check(pdfViewState.editHidden, "Przycisk Edytuj (Word) nie został ukryty w podglądzie PDF");

    // 1c) Szukanie w natywnym PDF (fraza ze str. 2!)
    await page.fill("#searchQuery", "wyszukiwarki");
    await page.waitForFunction(() => document.getElementById("searchPos")?.textContent?.trim() === "1 / 1", null, { timeout: 10000 });
    const hlCount = await page.locator(".pdfv-hl.is-active").count();
    check(hlCount >= 1, `Brak aktywnego podświetlenia wyszukiwania w PDF (${hlCount})`);
    await page.fill("#searchQuery", "");

    // 1d) Powiększanie w natywnym PDF
    const z0 = await page.evaluate(() => dwbPdfViewer.getZoom());
    await page.click("#pdfZoomInBtn");
    const z1 = await page.evaluate(() => dwbPdfViewer.getZoom());
    await page.click("#pdfZoomOutBtn");
    const z2 = await page.evaluate(() => dwbPdfViewer.getZoom());
    check(z1 > z0 + 0.05 && Math.abs(z2 - z0) < 0.05, `Zoom PDF nie zadziałał: ${z0} -> ${z1} -> ${z2}`);

    // 1e) Kliknięcie "Konwertuj na Word (.docx)" z paska PDF -> konwersja 2D math + nowa karta .docx
    await page.evaluate(() => {
      window.__conv = null;
      window.addEventListener("dwb:pdf-converted", (e) => (window.__conv = e.detail), { once: true });
    });
    await page.click("#pdfConvertBtn");
    await page.waitForFunction(() => window.__conv && document.querySelectorAll("section.docx p").length > 0, null, { timeout: 45000 });
    await page.waitForTimeout(300);

    const convInfo = await page.evaluate(async () => {
      const imgs = [...document.querySelectorAll("section.docx img")];
      const paras = [...document.querySelectorAll("section.docx p")].map((p) => p.textContent.replace(/\s+/g, " ").trim()).filter(Boolean);
      let docxB64 = null;
      if (originalFileBytes) {
        const u8 = new Uint8Array(originalFileBytes);
        let bin = "";
        for (let i = 0; i < u8.length; i += 8192) bin += String.fromCharCode(...u8.subarray(i, i + 8192));
        docxB64 = btoa(bin);
      }
      return {
        isPdf: document.body.classList.contains("is-pdf-view"),
        report: window.__conv?.report,
        imgCount: imgs.length,
        alts: imgs.map((im) => im.getAttribute("alt") || ""),
        imgSizes: imgs.map((im) => ({ w: Math.round(im.getBoundingClientRect().width), h: Math.round(im.getBoundingClientRect().height) })),
        paras,
        tabs: dwbOpenDocs.list(),
        docxB64,
      };
    });
    check(!convInfo.isPdf, "Po konwersji do Worda nadal aktywna klasa is-pdf-view");
    check(convInfo.report?.mathFormulas === 2, `Oczekiwano 2 wzorów 2D, wykryto: ${convInfo.report?.mathFormulas}`);
    check(!convInfo.report?.vectorPages, `Kreski ułamkowe nie powinny zostać w vectorLayer (vectorPages=${convInfo.report?.vectorPages})`);
    check(convInfo.imgCount === 2, `Oczekiwano 2 obrazów inline wzorów (bez podkreślenia ze str. 2!), jest: ${convInfo.imgCount}`);
    check(convInfo.alts.every((a) => /lim/.test(a) && /\//.test(a)), `Brak czytelnego ALT na wzorach: ${JSON.stringify(convInfo.alts)}`);
    check(convInfo.imgSizes.every((s) => s.w > 40 && s.h > 18), `Zbyt małe rozmiary obrazów wzorów: ${JSON.stringify(convInfo.imgSizes)}`);
    check(convInfo.paras.some((p) => /Zadania matematyczne/.test(p)) && convInfo.paras.some((p) => /podkreslonym/.test(p)), `Brak edytowalnego tekstu prozy: ${JSON.stringify(convInfo.paras)}`);
    check(convInfo.tabs.length === 2, `Oczekiwano 2 kart (PDF + DOCX), jest: ${JSON.stringify(convInfo.tabs)}`);

    // Walidacja OOXML wygenerowanego pliku .docx
    if (convInfo.docxB64) {
      fs.writeFileSync(docxPath, Buffer.from(convInfo.docxB64, "base64"));
      try {
        execFileSync(process.execPath, [path.join(__dirname, "ooxml-validate.js"), docxPath], { stdio: "pipe" });
      } catch (e) {
        fails.push(`Walidacja OOXML nie przeszła: ${e.stdout?.toString() || e.message}`);
      }
    }

    // 1f) Przełączenie karty z powrotem na natywny PDF i z powrotem na DOCX
    const pdfTab = convInfo.tabs.find((t) => /\.pdf$/i.test(t.name));
    const docxTab = convInfo.tabs.find((t) => /\.docx$/i.test(t.name));
    if (pdfTab && docxTab) {
      await page.evaluate((id) => dwbOpenDocs.switchTo(id), pdfTab.id);
      await page.waitForSelector(".pdfv-page canvas", { timeout: 15000 });
      const backPdf = await page.evaluate(() => document.body.classList.contains("is-pdf-view"));
      check(backPdf, "Powrót na kartę PDF nie przywrócił trybu podglądu PDF");
      await page.evaluate((id) => dwbOpenDocs.switchTo(id), docxTab.id);
      await page.waitForSelector("section.docx p", { timeout: 15000 });
      const backDocx = await page.evaluate(() => !document.body.classList.contains("is-pdf-view"));
      check(backDocx, "Powrót na kartę DOCX nie wyłączył trybu podglądu PDF");
    }

    // 1g) Zapamiętaj wybór + reset w menu ⋯
    await page.setInputFiles("#fileInput", pdfPath);
    await page.waitForSelector("#pdfOpenChoiceDialog[open]", { timeout: 10000 });
    await page.check("#pdfChoiceRemember");
    await page.click("#pdfChoiceView");
    await page.waitForSelector(".pdfv-page canvas", { timeout: 15000 });
    const savedPref = await page.evaluate(() => localStorage.getItem("dwb-pdf-open-mode-v1"));
    check(savedPref === "view", `Nie zapamiętano wyboru otwierania PDF (${savedPref})`);
    const resetVisible = await page.evaluate(() => !document.getElementById("pdfModeResetMenuItem")?.hidden);
    check(resetVisible, "Pozycja zmiany zapamiętanego wyboru PDF w menu ⋯ pozostała ukryta");
    await page.evaluate(() => document.getElementById("pdfModeResetMenuItem")?.click());
    const afterReset = await page.evaluate(() => localStorage.getItem("dwb-pdf-open-mode-v1"));
    check(afterReset === null, `Reset zapamiętanego wyboru nie wyczyścił klucza (${afterReset})`);

    check(!errors.length, `Błędy JS na desktopie: ${errors.join(" | ")}`);
    await ctx.close();

    // ── 2) Telefon 390 px: natywny podgląd PDF bez ucinania i bez poziomego przewijania ──
    const mCtx = await browser.newContext({ serviceWorkers: "block", viewport: { width: 390, height: 844 }, hasTouch: true, isMobile: true });
    await mCtx.addInitScript(() => {
      sessionStorage.setItem("introPlayed", "true");
      localStorage.setItem("dwb-pdf-open-mode-v1", "view");
    });
    const mPage = await mCtx.newPage();
    const mErrors = [];
    mPage.on("pageerror", (e) => mErrors.push(e.message));
    await mPage.goto(APP_URL, { waitUntil: "load" });
    await mPage.evaluate(() => document.getElementById("heroSplash")?.remove());
    await mPage.setInputFiles("#fileInput", pdfPath);
    await mPage.waitForSelector(".pdfv-page canvas", { timeout: 20000 });
    await mPage.waitForTimeout(250);
    const mob = await mPage.evaluate(() => {
      const btn = document.getElementById("pdfConvertBtn")?.getBoundingClientRect();
      return {
        overflow: document.documentElement.scrollWidth - window.innerWidth,
        btnW: btn ? Math.round(btn.width) : 0,
        btnH: btn ? Math.round(btn.height) : 0,
        btnRight: btn ? Math.round(btn.right) : 0,
      };
    });
    check(mob.overflow <= 2, `Poziome przewijanie na telefonie 390 px: ${mob.overflow}px`);
    check(mob.btnW > 180 && mob.btnH >= 36 && mob.btnRight <= 390, `Przycisk konwersji ucięty na 390 px: ${JSON.stringify(mob)}`);
    check(!mErrors.length, `Błędy JS na telefonie: ${mErrors.join(" | ")}`);
    await mCtx.close();
  } finally {
    await browser.close();
    fs.rmSync(tmpDir, { recursive: true, force: true });
  }

  if (fails.length) {
    console.log(`❌ pdf-math-viewer (${ENGINE}): ${fails.length} błędów`);
    fails.forEach((f) => console.log("  ✗", f));
    process.exit(1);
  }
  console.log(`✅ pdf-math-viewer (${ENGINE}): wszystko przeszło`);
})().catch((e) => { console.error(e); process.exit(1); });
