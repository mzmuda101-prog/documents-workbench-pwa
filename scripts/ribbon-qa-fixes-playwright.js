// @ts-check
// ribbon-qa-fixes-playwright.js — regresja poprawek po wieloosobowym audycie wstążek (K1–K4, C1–C5, W1–W11, D1–D13).
// Uruchamia się na Chromium i WebKit (ENGINE=webkit).
/* global composeUi, dwbRibbon, dwbBackstage, dwbRail, dwbPhoneBar, appFrame, applyDocumentEdit,
   ensureLazyFeature, collectPreviewParagraphElements, focusParagraphAtOffset, extractRunsFromPreviewParagraph,
   inlineStructuralChain, mergeInlineEditsIntoBytes, originalFileBytes, ingestFile, applyFontSizePt */

const pw = require("playwright");
const fs = require("fs");
const os = require("os");
const path = require("path");
const { execFileSync } = require("child_process");
const { APP_URL } = require("./docx-test-helpers");

const ENGINE = process.env.ENGINE === "webkit" ? "webkit" : "chromium";
/** @type {Array<{ name: string, ok: boolean, detail?: string }>} */
const results = [];
const check = (name, ok, detail = "") => results.push({ name, ok: !!ok, detail });
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
/** @type {string[]} */
const errors = [];

/** @param {import('playwright').Page} page */
async function idle(page) {
  await page.waitForFunction(() => document.getElementById("loadingOverlay")?.classList.contains("hidden"), null, { timeout: 25000 });
  await sleep(300);
}

/** @param {import('playwright').Page} page */
async function newBlank(page) {
  await page.evaluate(() => composeUi.createNew("blank"));
  await page.waitForSelector(".docx-preview-host p.docx-editable-p", { timeout: 20000 });
  await idle(page);
}

async function run() {
  const browser = await pw[ENGINE].launch({ headless: true });

  // ── 1. Desktop 1440×900 ──────────────────────────────────────────────────
  const ctx = await browser.newContext({ serviceWorkers: "block", viewport: { width: 1440, height: 900 } });
  await ctx.addInitScript(() => sessionStorage.setItem("introPlayed", "true"));
  const page = await ctx.newPage();
  page.on("pageerror", (e) => errors.push(`[desk] ${e.message}`));
  await page.addInitScript(() => { /** @type {any} */ (window).__dwbAutoDialog = "accept"; });
  await page.goto(APP_URL, { waitUntil: "load" });
  await page.evaluate(() => document.getElementById("heroSplash")?.remove());
  await newBlank(page);

  // K1: podział sekcji (Nowa strona) + Wyrównanie w pionie (Środek) bez zawieszenia
  await page.keyboard.type("Sekcja 1");
  await page.evaluate(() => applyDocumentEdit({ op: "sectionBreak", index: 0, type: "nextPage" }));
  await idle(page);
  await page.evaluate(() => applyDocumentEdit({ op: "pageVAlign", index: 0, scope: "section", val: "center" }));
  await idle(page);
  const k1 = await page.evaluate(() => ({
    secs: document.querySelectorAll(".docx-preview-host section.docx").length,
    valign: document.querySelector(".docx-preview-host section.docx")?.getAttribute("data-dwb-v-align"),
  }));
  check("K1: podział sekcji + vAlign center nie zawiesza karty", k1.secs >= 2 && k1.valign === "center", JSON.stringify(k1));

  // K2: Wstaw → Odsyłacz → Zakładka widzi utworzone zakładki
  await newBlank(page);
  await page.keyboard.type("Tekst zakladki");
  await page.evaluate(() => applyDocumentEdit({ op: "bookmark", action: "add", name: "ZakladkaQA", from: { index: 0, offset: 0 }, to: { index: 0, offset: 5 } }));
  await idle(page);
  await page.evaluate(() => {
    focusParagraphAtOffset(0, 0);
    dwbRibbon.select("insert");
    composeUi.openXrefForm(document.querySelector('[data-rb-act="xref"]'));
  });
  await page.waitForSelector(".compose-pop .xr-type", { timeout: 8000 });
  await page.selectOption(".compose-pop .xr-type", "bookmark");
  await sleep(300);
  const k2 = await page.evaluate(() => ({
    opts: [...document.querySelectorAll(".compose-pop .xr-target option")].map((o) => o.textContent),
    okDisabled: /** @type {HTMLButtonElement | null} */ (document.querySelector(".compose-pop .xr-ok"))?.disabled,
  }));
  check("K2: Odsyłacz → Zakładka pokazuje istniejącą zakładkę", k2.opts.includes("ZakladkaQA") && k2.okDisabled === false, JSON.stringify(k2));
  await page.keyboard.press("Escape");

  // K3: Korespondencja → Seria z CSV/XLSX obecna w Uproszczonej i doczytuje moduł na zimno
  const k3HasBtn = await page.evaluate(() => !!document.querySelector('#rbPanel-mail [data-rb-act="click:#mmPickBtn"]'));
  await page.evaluate(async () => {
    dwbRibbon.select("mail");
    if (typeof ensureLazyFeature === "function") await ensureLazyFeature("placeholders");
  });
  const k3Loaded = await page.evaluate(() => !!document.getElementById("mmPickBtn"));
  check("K3: Seria z CSV/XLSX obecna w Uproszczonej i doczytuje panel", k3HasBtn && k3Loaded, JSON.stringify({ k3HasBtn, k3Loaded }));
  await page.evaluate(() => dwbRibbon.select("home"));

  // K4 + C1 + C2 + C4 + C5 + W1: stały kolor w pustych komórkach, dzielone przyciski, Automatyczny w H1, OOXML
  await newBlank(page);
  await page.evaluate(() => composeUi.insertTable(2, 2));
  await idle(page);
  const tblIdx = await page.evaluate(() => {
    const ps = collectPreviewParagraphElements(document.querySelector(".docx-preview-host"));
    return {
      cells: ps.map((p, i) => (p.closest("td, th") ? i : -1)).filter((i) => i >= 0),
      tail: ps.findLastIndex((p) => !p.closest("td, th")),
    };
  });
  const [c0, c1, c2, c3] = tblIdx.cells;
  const tailIdx = tblIdx.tail;

  // C1: pusta komórka -> czerwony -> Tab dalej -> powrót -> pisanie
  await page.evaluate((i) => focusParagraphAtOffset(i, 0), c0);
  await page.click("#fmtColorBtn");
  await page.waitForSelector('.compose-pop-color .color-swatch[aria-label="Czerwony"]');
  await page.click('.compose-pop-color .color-swatch[aria-label="Czerwony"] >> nth=0');
  await sleep(300);
  await page.keyboard.press("Tab");
  await sleep(120);
  await page.evaluate((i) => focusParagraphAtOffset(i, 0), c0);
  await page.keyboard.type("Czerw");
  await sleep(250);
  const c1Res = await page.evaluate((i) => {
    const p = collectPreviewParagraphElements(document.querySelector(".docx-preview-host"))[i];
    return { html: p.innerHTML, rpr: p.dataset.dwbParaRpr || "" };
  }, c0);
  check("C1: kolor ustawiony w pustej komórce zostaje po Tab i powrocie", /#FF0000|rgb\(255,\s*0,\s*0\)/i.test(c1Res.html) && c1Res.rpr.includes("#FF0000"), JSON.stringify(c1Res));

  // K4: <font color> z przeglądarki zachowuje kolor w modelu zapisu
  const k4Res = await page.evaluate(() => {
    const p = document.createElement("p");
    p.innerHTML = '<font color="#c00000">WXYZ</font>';
    return extractRunsFromPreviewParagraph(p);
  });
  check("K4: <font color> zachowuje kolor przy zapisie", k4Res.length === 1 && /c00000/i.test(k4Res[0].color || ""), JSON.stringify(k4Res));

  // C2: zaznaczenie pustych komórek c1..c3 -> Niebieski -> pisanie w c2 + trwałość c3 po zapisie i otwarciu
  await page.evaluate(([a, b]) => {
    const ps = collectPreviewParagraphElements(document.querySelector(".docx-preview-host"));
    const r = document.createRange();
    r.setStart(ps[a], 0);
    r.setEnd(ps[b], ps[b].childNodes.length);
    const s = getSelection();
    s?.removeAllRanges();
    s?.addRange(r);
  }, [c1, c3]);
  await page.click("#fmtColorBtn");
  await page.waitForSelector('.compose-pop-color .color-swatch[aria-label="Niebieski"]');
  await page.click('.compose-pop-color .color-swatch[aria-label="Niebieski"] >> nth=0');
  await idle(page);
  await page.evaluate((i) => focusParagraphAtOffset(i, 0), c2);
  await page.keyboard.type("Nieb");
  await sleep(250);
  const c2Res = await page.evaluate(([a, b, c]) => {
    const ps = collectPreviewParagraphElements(document.querySelector(".docx-preview-host"));
    return { aRpr: ps[a].dataset.dwbParaRpr || "", bHtml: ps[b].innerHTML, cRpr: ps[c].dataset.dwbParaRpr || "" };
  }, [c1, c2, c3]);
  check("C2: zaznaczenie kilku pustych komórek zapisuje kolor we wszystkich", c2Res.aRpr.includes("#4472C4") && /#4472C4|rgb\(68,\s*114,\s*196\)/i.test(c2Res.bHtml) && c2Res.cRpr.includes("#4472C4"), JSON.stringify(c2Res));

  // C5: przycisk dzielony A (#fmtColorApplyBtn) nakłada ostatni kolor w 1 klik bez otwierania menu
  await page.evaluate((i) => focusParagraphAtOffset(i, 0), tailIdx);
  await page.keyboard.type("TestSplit");
  await sleep(150);
  await page.evaluate((i) => {
    const ps = collectPreviewParagraphElements(document.querySelector(".docx-preview-host"));
    const r = document.createRange();
    r.selectNodeContents(ps[i]);
    const s = getSelection();
    s?.removeAllRanges();
    s?.addRange(r);
  }, tailIdx);
  await page.click("#fmtColorApplyBtn");
  await idle(page);
  const c5Res = await page.evaluate((i) => {
    const p = collectPreviewParagraphElements(document.querySelector(".docx-preview-host"))[i];
    return { html: p.innerHTML, popOpen: !!document.querySelector(".compose-pop") };
  }, tailIdx);
  check("C5: klik w A nakłada ostatni kolor jednym klikiem bez menu", /rgb\(68,\s*114,\s*196\)|#4472C4/i.test(c5Res.html) && !c5Res.popOpen, JSON.stringify(c5Res));

  // W1: wyróżnienie dzielone — menu kolorów + toggle OFF
  await page.evaluate((i) => {
    const ps = collectPreviewParagraphElements(document.querySelector(".docx-preview-host"));
    const r = document.createRange();
    r.selectNodeContents(ps[i]);
    const s = getSelection();
    s?.removeAllRanges();
    s?.addRange(r);
  }, tailIdx);
  await page.click('[data-rb-act="highlightMenu"]');
  await page.waitForSelector('.compose-pop-hl .color-swatch[aria-label="Turkusowy"]');
  await page.click('.compose-pop-hl .color-swatch[aria-label="Turkusowy"]');
  await idle(page);
  const w1On = await page.evaluate(() => ({
    pressed: document.querySelector('[data-rb-act="highlight"]')?.getAttribute("aria-pressed"),
    bar: getComputedStyle(/** @type {Element} */ (document.querySelector('[data-rb-act="highlight"] .rb-hl-bar'))).backgroundColor,
  }));
  await page.click('[data-rb-act="highlight"]');
  await idle(page);
  const w1Off = await page.evaluate((i) => ({
    pressed: document.querySelector('[data-rb-act="highlight"]')?.getAttribute("aria-pressed"),
    html: collectPreviewParagraphElements(document.querySelector(".docx-preview-host"))[i].innerHTML,
  }), tailIdx);
  check("W1: menu wyróżnienia (Turkusowy) + wyłączenie jednym klikiem", w1On.pressed === "true" && w1On.bar === "rgb(0, 255, 255)" && w1Off.pressed === "false" && !/background-color:\s*cyan/i.test(w1Off.html), JSON.stringify({ w1On, w1Off }));

  // C4: Automatyczny bez zaznaczenia w Nagłówku 1 nie wstawia #000000
  await page.evaluate((i) => focusParagraphAtOffset(i, 0), tailIdx);
  await page.evaluate(() => composeUi.applyStyle("h1"));
  await idle(page);
  await page.evaluate((i) => focusParagraphAtOffset(i, 0), tailIdx);
  await page.click("#fmtColorBtn");
  await page.waitForSelector('.compose-pop-color .color-swatch[aria-label="Czerwony"]');
  await page.click('.compose-pop-color .color-swatch[aria-label="Czerwony"] >> nth=0');
  await page.keyboard.type("Red");
  await page.click("#fmtColorBtn");
  await page.waitForSelector(".compose-pop-color .color-auto");
  await page.click(".compose-pop-color .color-auto");
  await page.keyboard.type("Auto");
  await sleep(250);
  const c4Runs = await page.evaluate((i) => {
    const p = collectPreviewParagraphElements(document.querySelector(".docx-preview-host"))[i];
    return extractRunsFromPreviewParagraph(p);
  }, tailIdx);
  const autoRun = c4Runs.find((r) => String(r.text || "").includes("Auto"));
  check("C4: Automatyczny bez zaznaczenia w Nagłówku 1 nie narzuca #000000", !!autoRun && !autoRun.color, JSON.stringify(c4Runs));

  // Zapis -> walidator OOXML -> ponowne otwarcie: pusta komórka c3 nadal pamięta kolor!
  const b64 = await page.evaluate(async () => {
    await inlineStructuralChain;
    await mergeInlineEditsIntoBytes();
    const bytes = originalFileBytes;
    let bin = "";
    for (let i = 0; i < bytes.length; i++) bin += String.fromCharCode(bytes[i]);
    return btoa(bin);
  });
  const tmpDocx = path.join(os.tmpdir(), `dwb-qa-fixes-${ENGINE}-${Date.now()}.docx`);
  fs.writeFileSync(tmpDocx, Buffer.from(b64, "base64"));
  let ooxmlOk = false;
  let ooxmlMsg = "";
  try {
    ooxmlMsg = execFileSync(process.execPath, [path.join(__dirname, "ooxml-validate.js"), tmpDocx], { encoding: "utf8" }).trim();
    ooxmlOk = true;
  } catch (e) {
    ooxmlMsg = String(e.stdout || e.stderr || e.message);
  } finally {
    try { fs.unlinkSync(tmpDocx); } catch (_) {}
  }
  check("OOXML: zapisany plik z kolorem pustych komórek jest poprawny wg schematu", ooxmlOk, ooxmlMsg);

  await page.evaluate(async (b64str) => {
    const bin = atob(b64str);
    const bytes = new Uint8Array(bin.length);
    for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
    await ingestFile(new File([bytes], "qa-reopen.docx", { type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document" }));
  }, b64);
  await idle(page);
  await page.evaluate(() => appFrame.setReadOnly(false));
  await sleep(300);
  await page.evaluate((i) => focusParagraphAtOffset(i, 0), c3);
  await page.keyboard.type("PoZapisie");
  await sleep(250);
  const reopenHtml = await page.evaluate((i) => collectPreviewParagraphElements(document.querySelector(".docx-preview-host"))[i].innerHTML, c3);
  check("C1/C2: pusta komórka zachowuje kolor po zapisie i ponownym otwarciu", /#4472C4|rgb\(68,\s*114,\s*196\)/i.test(reopenHtml), reopenHtml);

  // W5 + W6: Karta Tabela zostaje aktywna po edycji tabeli + stany przycisków (headerRow, bullets, sectionStrip)
  await page.evaluate((i) => focusParagraphAtOffset(i, 0), c0);
  await sleep(200);
  await page.evaluate(() => dwbRibbon.select("table"));
  await sleep(150);
  await page.click('#rbPanel-table [data-rb-act="tbl:headerRow"]');
  await idle(page);
  await sleep(200);
  const w5w6 = await page.evaluate(() => ({
    tab: dwbRibbon.current(),
    headerPressed: document.querySelector('#rbPanel-table [data-rb-act="tbl:headerRow"]')?.getAttribute("aria-pressed"),
  }));
  check("W5+W6: karta Tabela zostaje aktywna po edycji i podświetla Wiersz nagłówka", w5w6.tab === "table" && w5w6.headerPressed === "true", JSON.stringify(w5w6));

  // W3: A4 -> A5 zmniejsza tabelę do szerokości kolumny A5
  await page.evaluate(() => applyDocumentEdit({ op: "pageSetup", index: 0, scope: "section", size: { w: 8391, h: 11906 } }));
  await idle(page);
  const w3 = await page.evaluate(() => {
    const sec = document.querySelector(".docx-preview-host section.docx");
    const tbl = sec?.querySelector("table");
    if (!sec || !tbl) return { ok: false };
    const sr = sec.getBoundingClientRect(), tr = tbl.getBoundingClientRect();
    const contentR = sr.right - (parseFloat(getComputedStyle(sec).paddingRight) || 0);
    return { overflow: Math.round(tr.right - contentR), ok: tr.right <= contentR + 2 };
  });
  check("W3: zmiana strony na A5 dopasowuje tabelę do kolumny", !!w3.ok, JSON.stringify(w3));

  // W6: bullets / sectionStrip + D1 / D2 (Klasyczna) + D7 (odmiana tabeli) + D9 (walidacja rozmiaru) + D13 (copy bez zaznaczenia)
  await page.evaluate((i) => focusParagraphAtOffset(i, 0), tailIdx);
  await page.evaluate(() => dwbRibbon.select("home"));
  await page.click('#rbPanel-home [data-rb-act="bullets"]');
  await idle(page);
  await sleep(150);
  const bulletsOn = await page.evaluate(() => document.querySelector('#rbPanel-home [data-rb-act="bullets"]')?.getAttribute("aria-pressed"));
  check("W6: przycisk Punktory pokazuje stan aktywny", bulletsOn === "true", String(bulletsOn));

  const d7 = await page.evaluate(() => {
    const b = document.querySelector('#rbPanel-insert [data-rb-act="table"]');
    composeUi.openTablePicker(b);
    const l11 = document.querySelector('.table-pick button[data-r="1"][data-c="1"]')?.getAttribute("aria-label") || "";
    const l32 = document.querySelector('.table-pick button[data-r="3"][data-c="2"]')?.getAttribute("aria-label") || "";
    const l55 = document.querySelector('.table-pick button[data-r="5"][data-c="5"]')?.getAttribute("aria-label") || "";
    return { l11, l32, l55 };
  });
  check("D7: poprawna polska odmiana siatki tabeli", d7.l11 === "1 kolumna × 1 wiersz" && d7.l32 === "2 kolumny × 3 wiersze" && d7.l55 === "5 kolumn × 5 wierszy", JSON.stringify(d7));
  await page.keyboard.press("Escape");

  const d1d2 = await page.evaluate(() => {
    dwbRibbon.setLayout("classic");
    const pasteDd = !!document.querySelector('.rb-panel.rb-cl [data-rb-act="paste"] .rb-dd');
    const langDd = !!document.querySelector('.rb-panel.rb-cl [data-rb-act="lang"] .rb-dd');
    const paraLaunch = document.querySelectorAll('.rb-panel.rb-cl[data-rtab="layout"] .rb-launch[data-rb-act="layoutForm"]').length;
    const styTitle = document.querySelector(".rb-sty-i")?.getAttribute("title") || "";
    const secStripOn = document.querySelector('.rb-panel.rb-cl [data-rb-act="sectionStrip"]')?.classList.contains("is-on");
    dwbRibbon.setLayout("simple");
    return { pasteDd, langDd, paraLaunch, styTitle, secStripOn };
  });
  check("D1+D2+W6: Klasyczna bez fałszywych strzałek, bez dubla launchera, ma title i stan Paska sekcji", !d1d2.pasteDd && !d1d2.langDd && d1d2.paraLaunch === 0 && !!d1d2.styTitle && d1d2.secStripOn === true, JSON.stringify(d1d2));

  // W7: Backstage Statystyki odświeża się przy kolejnym otwarciu
  await page.evaluate(() => dwbBackstage.open("info"));
  await sleep(250);
  const w7a = await page.evaluate(() => document.getElementById("stGrid")?.textContent || "");
  await page.evaluate(() => dwbBackstage.close());
  await sleep(150);
  await page.evaluate((i) => focusParagraphAtOffset(i, 0), tailIdx);
  await page.keyboard.type(" dodatkowe slowa do statystyk");
  await sleep(200);
  await page.evaluate(() => dwbBackstage.open("info"));
  await sleep(250);
  const w7b = await page.evaluate(() => document.getElementById("stGrid")?.textContent || "");
  await page.evaluate(() => dwbBackstage.close());
  check("W7: Plik → Informacje odświeża Statystyki przy drugim otwarciu", w7a !== w7b && w7b.length > 0, JSON.stringify({ w7a: w7a.slice(0, 40), w7b: w7b.slice(0, 40) }));

  // W8: #panel-ask nie przycina przycisku Zapytaj
  await page.evaluate(() => dwbRail.open("panel-ask"));
  await sleep(250);
  const w8 = await page.evaluate(() => {
    const btn = document.getElementById("docAskBtn");
    const panel = document.getElementById("panel-ask");
    if (!btn || !panel) return { clipped: true };
    const br = btn.getBoundingClientRect(), pr = panel.getBoundingClientRect();
    return { clipped: br.right > pr.right + 1 };
  });
  check("W8: przycisk Zapytaj w panelu Asystenta nie jest ucinany", !w8.clipped, JSON.stringify(w8));

  // D9: niepoprawny rozmiar czcionki daje komunikat
  await page.evaluate(() => {
    document.querySelectorAll(".toast").forEach((n) => n.remove());
    applyFontSizePt("abc");
  });
  await sleep(150);
  const d9 = await page.evaluate(() => document.querySelector(".toast")?.textContent || "");
  check("D9: niepoprawny rozmiar czcionki wyświetla ostrzeżenie", d9.length > 5, d9);

  // D13: Kopiuj bez zaznaczenia daje komunikat
  await page.evaluate(() => {
    document.querySelectorAll(".toast").forEach((n) => n.remove());
    getSelection()?.removeAllRanges();
    dwbRibbon.run("copy");
  });
  await sleep(150);
  const d13Copy = await page.evaluate(() => document.querySelector(".toast")?.textContent || "");
  check("D13: Kopiuj bez zaznaczenia pokazuje podpowiedź", d13Copy.length > 5, d13Copy);

  await ctx.close();

  // ── 2. iPad 820×1024 (dotyk / W11) ───────────────────────────────────────
  const ipadCtx = await browser.newContext({ serviceWorkers: "block", viewport: { width: 820, height: 1024 }, hasTouch: true });
  await ipadCtx.addInitScript(() => sessionStorage.setItem("introPlayed", "true"));
  const ip = await ipadCtx.newPage();
  ip.on("pageerror", (e) => errors.push(`[ipad] ${e.message}`));
  await ip.goto(APP_URL, { waitUntil: "load" });
  await ip.evaluate(() => document.getElementById("heroSplash")?.remove());
  await newBlank(ip);
  await ip.evaluate(() => dwbRibbon.setDens("touch"));
  await sleep(200);
  const w11 = await ip.evaluate(() => {
    const fileH = Math.round(document.querySelector(".rb-file")?.getBoundingClientRect().height || 0);
    const modeH = Math.round(document.querySelector(".rb-mode")?.getBoundingClientRect().height || 0);
    const ddW = Math.round(document.querySelector("#rbPanel-home .rb-dd-btn")?.getBoundingClientRect().width || 0);
    return { fileH, modeH, ddW };
  });
  check("W11: iPad dotyk — powiększone cele rzędu 1 i przycisków dzielonych", w11.fileH >= 36 && w11.modeH >= 36 && w11.ddW >= 26, JSON.stringify(w11));
  await ipadCtx.close();

  // ── 3. Telefon 390×844 (W9) ──────────────────────────────────────────────
  const phCtx = await browser.newContext({ serviceWorkers: "block", viewport: { width: 390, height: 844 }, hasTouch: true });
  await phCtx.addInitScript(() => sessionStorage.setItem("introPlayed", "true"));
  const ph = await phCtx.newPage();
  ph.on("pageerror", (e) => errors.push(`[phone] ${e.message}`));
  await ph.goto(APP_URL, { waitUntil: "load" });
  await ph.evaluate(() => document.getElementById("heroSplash")?.remove());
  await newBlank(ph);
  await ph.evaluate(() => composeUi.insertTable(2, 2));
  await idle(ph);
  await ph.evaluate(() => focusParagraphAtOffset(0, 0));
  await sleep(200);
  await ph.evaluate(() => dwbPhoneBar.openSheet(true));
  await sleep(250);
  const w9 = await ph.evaluate(() => {
    const hasTableChip = !!document.querySelector('.ph-chip[data-tab="table"]');
    const itemSpan = document.querySelector(".ph-item span");
    const ws = itemSpan ? getComputedStyle(itemSpan).whiteSpace : "";
    const hlAct = document.querySelector('.ph-item[data-act="menu:fmtHighlightBtn"]') ? "menu:fmtHighlightBtn" : "";
    /** @type {HTMLButtonElement | null} */ (document.querySelector('.ph-chip[data-tab="table"]'))?.click();
    const tblAlign = !!document.querySelector('.ph-item[data-act="tblp:align"]');
    /** @type {HTMLButtonElement | null} */ (document.querySelector('.ph-chip[data-tab="home"]'))?.click();
    /** @type {HTMLButtonElement | null} */ (document.querySelector('.ph-item[data-act="fontForm"]'))?.click();
    const fontOpen = !!document.querySelector(".compose-pop-font");
    return { hasTableChip, ws, hlAct, tblAlign, fontOpen };
  });
  check("W9: telefon 390px — Wyrównanie w Tabeli, paleta Wyróżnienia, Czcionka i zawijanie etykiet", w9.hasTableChip && w9.tblAlign && w9.hlAct === "menu:fmtHighlightBtn" && w9.fontOpen && w9.ws !== "nowrap", JSON.stringify(w9));
  await phCtx.close();

  await browser.close();

  check("brak błędów strony (pageerror)", errors.length === 0, errors.join(" | "));
  for (const r of results) console.log(`${r.ok ? "[OK]" : "[FAIL]"} ${r.name}${r.ok ? "" : `  (${r.detail})`}`);
  const pass = results.filter((r) => r.ok).length;
  console.log(`\n${pass === results.length ? "[OK]" : "[FAIL]"} ribbon-qa-fixes [${ENGINE}]: ${pass}/${results.length}`);
  process.exit(pass === results.length ? 0 : 1);
}

run().catch((err) => { console.error(err); process.exit(1); });
