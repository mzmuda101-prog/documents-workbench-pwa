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

// OLD_SAFARI=1: udaje Safari 18 (iPad 7. gen., iPadOS 18.7) — usuwa funkcje, których nie ma, a których
// używa pdf.js 6 (na stronie i w workerze). Bez łatek z app/pdfjs-polyfills.js PDF się nie otwiera.
// Usunięcie raz na świat (flaga): plik łatek ładuje się przed workerem i musi je potem przywrócić.
const OLD_SAFARI_KILL = `if (!self.__dwbOldSafari) { self.__dwbOldSafari = 1;
for (const C of [Map, WeakMap]) { delete C.prototype.getOrInsertComputed; delete C.prototype.getOrInsert; }
delete Math.sumPrecise;
if (typeof ReadableStream !== "undefined") { delete ReadableStream.prototype.values; delete ReadableStream.prototype[Symbol.asyncIterator]; } }
`;
async function emulateOldSafari(ctx) {
  if (!process.env.OLD_SAFARI) return;
  await ctx.addInitScript(OLD_SAFARI_KILL);
  // w workerze nie ma addInitScript — dokładamy to samo na początek plików, które worker ładuje
  await ctx.route(/\/(app\/pdfjs-polyfills\.js|lib\/pdfjs\/pdf\.worker\.min\.mjs)/, async (route) => {
    const res = await route.fetch();
    route.fulfill({ response: res, body: OLD_SAFARI_KILL + (await res.text()) });
  });
}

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
  return pdfFromObjects(objs);
}

// Slajd w stylu LaTeX-a (FoilTeX/dvips): font Type 3 z macierzą 0,004 (glif 250 jedn. = 1 em) i tekst
// 30 pt. Osobna kropka dawniej wychodziła jako 120 pt i wciągała sąsiednie wiersze w indeksy;
// ułamek 30 pt z licznikiem 22 pt nad kreską nie mieścił się w progach liczonych pod tekst 11 pt.
function buildSlideMathPdf() {
  const H = 595;
  const y = (top) => (H - top).toFixed(2);
  const t3 = (top, x, str) => `BT /T3 30 Tf 1 0 0 1 ${x} ${y(top)} Tm (${str}) Tj ET`;
  const hel = (top, x, str) => `BT /F1 30 Tf 1 0 0 1 ${x} ${y(top)} Tm (${str}) Tj ET`;
  const p = [
    t3(100, 60, "aaaa aaa"), t3(100, 300, "."),
    t3(150, 60, "aaa aaaa"), t3(150, 300, "."),
    hel(222, 120, "n + 1"),
    `q 1.2 w 0 0 0 RG 110 ${y(244)} m 220 ${y(244)} l S Q`,
    hel(276, 140, "2n"),
    // e^{3/2} = x: ułamek w wykładniku (16 pt, kreska wysoko nad linią bazową) — ma być indeksem górnym
    hel(400, 110, "e"),
    `BT /F1 16 Tf 1 0 0 1 130 ${y(370)} Tm (3) Tj ET`,
    `q 0.8 w 0 0 0 RG 128 ${y(375)} m 142 ${y(375)} l S Q`,
    `BT /F1 16 Tf 1 0 0 1 130 ${y(388)} Tm (2) Tj ET`,
    hel(400, 160, "= x"),
  ].join("\n");
  const widths = Array(52).fill(0);
  widths[0] = 60; // kropka (kod 46)
  widths[51] = 150; // a (kod 97)
  const procA = "150 0 10 0 140 180 d1 10 0 130 180 re f";
  const procDot = "60 0 10 0 50 40 d1 10 0 40 40 re f";
  return pdfFromObjects([
    "1 0 obj << /Type /Catalog /Pages 2 0 R >> endobj",
    "2 0 obj << /Type /Pages /Kids [3 0 R] /Count 1 >> endobj",
    "3 0 obj << /Type /Page /Parent 2 0 R /MediaBox [0 0 842 595] /Resources << /Font << /F1 4 0 R /T3 5 0 R >> >> /Contents 6 0 R >> endobj",
    "4 0 obj << /Type /Font /Subtype /Type1 /BaseFont /Helvetica >> endobj",
    `5 0 obj << /Type /Font /Subtype /Type3 /FontBBox [0 0 250 250] /FontMatrix [0.004 0 0 0.004 0 0] /CharProcs << /a 7 0 R /period 8 0 R >> /Encoding << /Type /Encoding /Differences [46 /period 97 /a] >> /FirstChar 46 /LastChar 97 /Widths [${widths.join(" ")}] /Resources << >> >> endobj`,
    `6 0 obj << /Length ${p.length} >> stream\n${p}\nendstream endobj`,
    `7 0 obj << /Length ${procA.length} >> stream\n${procA}\nendstream endobj`,
    `8 0 obj << /Length ${procDot.length} >> stream\n${procDot}\nendstream endobj`,
  ]);
}

function pdfFromObjects(objs) {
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
    await emulateOldSafari(ctx);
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

    // 1d) Powiększanie w natywnym PDF (przyciski + Ctrl+kółko myszy z płynnym podglądem)
    const z0 = await page.evaluate(() => dwbPdfViewer.getZoom());
    await page.click("#pdfZoomInBtn");
    const z1 = await page.evaluate(() => dwbPdfViewer.getZoom());
    await page.click("#pdfZoomOutBtn");
    const z2 = await page.evaluate(() => dwbPdfViewer.getZoom());
    check(z1 > z0 + 0.05 && Math.abs(z2 - z0) < 0.05, `Zoom PDF nie zadziałał: ${z0} -> ${z1} -> ${z2}`);

    await page.evaluate(() => {
      const vp = document.getElementById("docViewport");
      const r = vp.getBoundingClientRect();
      vp.dispatchEvent(new WheelEvent("wheel", {
        bubbles: true, cancelable: true, ctrlKey: true, deltaY: -100, deltaMode: 0,
        clientX: r.left + r.width / 2, clientY: r.top + 200,
      }));
    });
    await page.waitForFunction((prev) => {
      const tr = document.getElementById("docZoomShell")?.style.transform || "";
      return tr === "" && dwbPdfViewer.getZoom() > prev + 0.05;
    }, z2, { timeout: 3000 }).catch(() => {});
    const zWheel = await page.evaluate(() => ({
      z: dwbPdfViewer.getZoom(),
      lbl: document.getElementById("pdfZoomLabel")?.textContent?.trim(),
      tr: document.getElementById("docZoomShell")?.style.transform || "",
    }));
    check(zWheel.z > z2 + 0.05 && zWheel.tr === "", `Ctrl+kółko w PDF nie zadziałało: ${JSON.stringify(zWheel)}`);
    await page.click("#pdfZoomFitBtn");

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
      const maths = [...document.querySelectorAll("section.docx math")];
      const xml = await (await JSZip.loadAsync(originalFileBytes)).file("word/document.xml").async("string");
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
        maths: maths.map((m) => ({ text: m.textContent, ms: m.querySelectorAll("ms").length, h: Math.round(m.getBoundingClientRect().height) })),
        omml: [...xml.matchAll(/<m:oMath>[\s\S]*?<\/m:oMath>/g)].map((m) => m[0]),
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
    // oba wzory jako edytowalne równania Worda (lim z podpisem, ułamek), nie obrazki; bez podkreślenia ze str. 2
    check(convInfo.imgCount === 0, `Wzory powinny być równaniami Worda, a jest ${convInfo.imgCount} obrazków`);
    check(convInfo.omml.length === 2 && convInfo.omml.every((x) => /<m:limLow>/.test(x) && /<m:f>/.test(x)), `Oczekiwano 2 równań z lim i ułamkiem: ${JSON.stringify(convInfo.omml.map((x) => x.replace(/<[^>]+>/g, "")))}`);
    // podgląd: MathML bez <ms> (stały rozmiar rozpychał wiersze), wzór widoczny
    check(convInfo.maths.length === 2 && convInfo.maths.every((m) => /lim/.test(m.text) && !m.ms && m.h > 18), `Podgląd równań: ${JSON.stringify(convInfo.maths)}`);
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

    // ── 2) Telefon 390 px: natywny podgląd PDF — swobodny kanwas (pinch 25%–400%, pełny pan bez ucinania lewej, double-tap) ──
    const mCtx = await browser.newContext({
      serviceWorkers: "block",
      viewport: { width: 390, height: 844 },
      hasTouch: true,
      ...(ENGINE === "chromium" ? { isMobile: true } : {}),
    });
    await mCtx.addInitScript(() => {
      sessionStorage.setItem("introPlayed", "true");
      localStorage.setItem("dwb-pdf-open-mode-v1", "view");
    });
    await emulateOldSafari(mCtx);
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
      const vp = document.getElementById("docViewport");
      return {
        overflow: document.documentElement.scrollWidth - window.innerWidth,
        vpOverflowX: vp.scrollWidth - vp.clientWidth,
        btnW: btn ? Math.round(btn.width) : 0,
        btnH: btn ? Math.round(btn.height) : 0,
        btnRight: btn ? Math.round(btn.right) : 0,
        zFit: dwbPdfViewer.getZoom(),
      };
    });
    check(mob.overflow <= 2, `Poziome przewijanie strony na telefonie 390 px: ${mob.overflow}px`);
    check(mob.vpOverflowX <= 2, `Niechciany poziomy pasek PDF przy Dopasuj na 390 px: ${mob.vpOverflowX}px`);
    check(mob.btnW > 180 && mob.btnH >= 36 && mob.btnRight <= 390, `Przycisk konwersji ucięty na 390 px: ${JSON.stringify(mob)}`);

    // 2a) Szczypanie 2 palcami w PDF: przybliżenie ~3x -> pełny kanwas bez ucinania lewej i prawej krawędzi
    const pinchPdf = async (fromD, toD, cx = 195, cy = 420) => {
      await mPage.evaluate(([f, t, x, y]) => {
        const vp = document.getElementById("docViewport");
        const fire = (type, d) => {
          const ev = new Event(type, { bubbles: true, cancelable: true });
          const touches = type === "touchend" ? [] : [{ clientX: x - d / 2, clientY: y }, { clientX: x + d / 2, clientY: y }];
          Object.defineProperty(ev, "touches", { value: touches });
          vp.dispatchEvent(ev);
        };
        fire("touchstart", f);
        for (let i = 1; i <= 4; i++) fire("touchmove", f + ((t - f) * i) / 4);
        fire("touchend", t);
      }, [fromD, toD, cx, cy]);
      await mPage.waitForTimeout(120);
    };

    await pinchPdf(80, 240); // ~3x od zFit (~0.6 -> ~1.8)
    const zoomedPan = await mPage.evaluate(() => {
      const vp = document.getElementById("docViewport");
      const pg = document.querySelector(".pdfv-page");
      const vpR = vp.getBoundingClientRect();
      vp.scrollLeft = 0;
      const leftAtZero = pg.getBoundingClientRect().left - vpR.left;
      const maxScroll = vp.scrollWidth - vp.clientWidth;
      vp.scrollLeft = maxScroll;
      const rightAtMax = pg.getBoundingClientRect().right - vpR.right;
      return {
        z: dwbPdfViewer.getZoom(),
        tr: document.getElementById("docZoomShell")?.style.transform || "",
        maxScroll,
        leftAtZero: Math.round(leftAtZero),
        rightAtMax: Math.round(rightAtMax),
        docOverflow: document.documentElement.scrollWidth - window.innerWidth,
      };
    });
    check(zoomedPan.z > mob.zFit * 2.2 && zoomedPan.tr === "", `Pinch-zoom w PDF nie przybliżył: ${JSON.stringify(zoomedPan)}`);
    check(zoomedPan.maxScroll > 200, `Brak swobodnego przewijania w poziomie po powiększeniu PDF: ${JSON.stringify(zoomedPan)}`);
    check(zoomedPan.leftAtZero >= 0 && zoomedPan.rightAtMax <= 2, `Powiększona strona PDF ucina lewą lub prawą krawędź: ${JSON.stringify(zoomedPan)}`);
    check(zoomedPan.docOverflow <= 2, `Powiększenie PDF rozepchnęło całą stronę poza viewport: ${zoomedPan.docOverflow}px`);

    // 2b) Oddalenie poniżej 50% (swobodny zakres od 25%)
    await pinchPdf(240, 40);
    const zoomedOut = await mPage.evaluate(() => dwbPdfViewer.getZoom());
    check(zoomedOut <= 0.45 && zoomedOut >= 0.25, `Oddalenie poniżej 50% w PDF nie zadziałało: ${zoomedOut}`);

    // 2c) Dwukrotne stuknięcie: przybliża, a kolejne wraca do Dopasuj
    await mPage.click("#pdfZoomFitBtn");
    await mPage.waitForTimeout(100);
    const doubleTapPdf = async () => {
      await mPage.evaluate(() => {
        const pg = document.querySelector(".pdfv-page");
        const r = pg.getBoundingClientRect();
        const x = r.left + r.width * 0.65;
        const y = r.top + Math.min(180, r.height * 0.35);
        const tap = () => {
          const s = new Event("touchstart", { bubbles: true, cancelable: true });
          Object.defineProperty(s, "touches", { value: [{ clientX: x, clientY: y }] });
          pg.dispatchEvent(s);
          const e = new Event("touchend", { bubbles: true, cancelable: true });
          Object.defineProperty(e, "touches", { value: [] });
          Object.defineProperty(e, "changedTouches", { value: [{ clientX: x, clientY: y }] });
          pg.dispatchEvent(e);
        };
        tap();
        tap();
      });
      await mPage.waitForTimeout(120);
    };
    await doubleTapPdf();
    const zAfterDt1 = await mPage.evaluate(() => dwbPdfViewer.getZoom());
    await doubleTapPdf();
    const zAfterDt2 = await mPage.evaluate(() => dwbPdfViewer.getZoom());
    check(zAfterDt1 >= 1.5, `Dwukrotne stuknięcie w PDF nie przybliżyło: ${zAfterDt1}`);
    check(Math.abs(zAfterDt2 - mob.zFit) < 0.05, `Drugie dwukrotne stuknięcie w PDF nie wróciło do Dopasuj (${mob.zFit} vs ${zAfterDt2})`);

    check(!mErrors.length, `Błędy JS na telefonie: ${mErrors.join(" | ")}`);
    await mCtx.close();

    // ── 3) Slajd LaTeX (Type 3, 30 pt): bez olbrzymich kropek i z ułamkiem jako wzorem ──
    const slidePath = path.join(tmpDir, "synthetic-slide.pdf");
    fs.writeFileSync(slidePath, buildSlideMathPdf());
    const sCtx = await browser.newContext({ serviceWorkers: "block", viewport: { width: 1280, height: 900 } });
    await emulateOldSafari(sCtx);
    await sCtx.addInitScript(() => {
      sessionStorage.setItem("introPlayed", "true");
      localStorage.setItem("dwb-pdf-open-mode-v1", "convert");
      window.addEventListener("dwb:pdf-converted", (e) => (window.__conv = e.detail), { once: true });
    });
    const sPage = await sCtx.newPage();
    const sErrors = [];
    sPage.on("pageerror", (e) => sErrors.push(e.message));
    await sPage.goto(APP_URL, { waitUntil: "load" });
    await sPage.evaluate(() => document.getElementById("heroSplash")?.remove());
    await sPage.setInputFiles("#fileInput", slidePath);
    await sPage.waitForFunction(() => window.__conv && originalFileBytes && window.JSZip, null, { timeout: 45000 });
    const slide = await sPage.evaluate(async () => {
      const xml = await (await JSZip.loadAsync(originalFileBytes)).file("word/document.xml").async("string");
      return {
        // tekst poza równaniami — w równaniu licznik ma celowo większy rozmiar (Word zmniejsza go do ~73%)
        sizes: [...xml.replace(/<m:oMath>[\s\S]*?<\/m:oMath>/g, "").matchAll(/<w:sz w:val="(\d+)"/g)].map((m) => +m[1]),
        text: [...xml.matchAll(/<w:t[^>]*>([^<]*)</g)].map((m) => m[1]).join(""),
        math: window.__conv.report?.mathFormulas || 0,
        omml: [...xml.matchAll(/<m:oMath>[\s\S]*?<\/m:oMath>/g)].map((m) => m[0]),
      };
    });
    // 30 pt = 60 półpunktów; z dopasowaniem szerokości zastępczego fontu zostaje zapas do 35 pt
    check(slide.sizes.length && Math.max(...slide.sizes) <= 70, `Type 3: tekst powyżej 35 pt (kropka 120 pt?): ${JSON.stringify([...new Set(slide.sizes)])}`);
    check(/aaaa aaa/.test(slide.text) && /aaa aaaa/.test(slide.text), `Type 3: wiersze tekstu sklejone lub zgubione: ${slide.text}`);
    check(slide.math >= 1, `Ułamek 30 pt nie został rozpoznany jako wzór (mathFormulas=${slide.math})`);
    check(slide.omml.some((x) => /<m:sSup>[\s\S]*<m:sup><m:f>/.test(x)), `Ułamek w wykładniku (e^{3/2}) nie jest indeksem górnym: ${JSON.stringify(slide.omml.map((x) => x.replace(/<w:rPr>[\s\S]*?<\/w:rPr>/g, "")))}`);
    check(!sErrors.length, `Błędy JS (slajd): ${sErrors.join(" | ")}`);
    await sCtx.close();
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
