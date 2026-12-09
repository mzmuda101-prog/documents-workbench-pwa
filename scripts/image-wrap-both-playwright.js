// image-wrap-both-playwright.js — pełny cykl oblewania obrazów i tekstu (Przyległe bothSides / left / right / largest,
// Góra i dół w środku akapitu i nad ramką, akapit nad kotwicą, edycja/Backspace/Delete/Enter/strzałki/Kopiuj-Wklej/
// Cofnij-Ponów obok obrazu, wyśrodkowany inline → Przyległe, distL/R z kotwicy 0, karta obrazu, zapis + OOXML +
// ponowne otwarcie, Podgląd wydruku, telefon 390 px). Chromium + WebKit.
//   node scripts/image-wrap-both-playwright.js
//   ENGINE=webkit node scripts/image-wrap-both-playwright.js

const fs = require("fs");
const os = require("os");
const path = require("path");
const pw = require("playwright");
const { APP_URL } = require("./docx-test-helpers");
const ooxml = require("./ooxml-validate");

const ENGINE = process.env.ENGINE === "webkit" ? "webkit" : "chromium";
const DOCX_MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
const results = [];
const check = (name, ok, detail = "") => results.push({ name, ok: !!ok, detail });
const idle = (page) =>
  page
    .waitForFunction(() => document.getElementById("loadingOverlay")?.classList.contains("hidden") && !inlineLocksPending, null, { timeout: 25000 })
    .then(() => page.waitForTimeout(450));

async function makePng(page, color, name, w = 240, h = 240) {
  return page.evaluateHandle(
    async ({ c0, nm, ww, hh }) => {
      const c = document.createElement("canvas");
      c.width = ww;
      c.height = hh;
      const g = c.getContext("2d");
      g.fillStyle = c0;
      g.fillRect(0, 0, ww, hh);
      const b = await new Promise((r) => c.toBlob(r, "image/png"));
      return new File([b], nm, { type: "image/png" });
    },
    { c0: color, nm: name, ww: w, hh: h },
  );
}

// Pomiar geometrii słów akapitu względem prostokąta obrazu (współrzędne ekranowe).
async function measureParaAroundImg(page, paraSelectorOrIdx, imgIdx = 0, scopeSel = ".docx-preview-host") {
  return page.evaluate(({ pArg, iIdx, scope }) => {
    const root = document.querySelector(scope);
    if (!root) return null;
    const imgs = [...root.querySelectorAll("img")].filter((im) => im.getBoundingClientRect().width > 5);
    const im = imgs[iIdx];
    const p = typeof pArg === "number"
      ? [...root.querySelectorAll("section.docx p")].filter((el) => !el.closest("td, header, footer"))[pArg]
      : root.querySelector(pArg);
    if (!im || !p) return null;
    const ir = im.getBoundingClientRect();
    const pr = p.getBoundingClientRect();
    const range = document.createRange();
    const words = [];
    const tw = document.createTreeWalker(p, NodeFilter.SHOW_TEXT);
    for (let t = tw.nextNode(); t; t = tw.nextNode()) {
      if (t.parentElement?.closest(".dwb-anchor-abs, .dwb-anchor-wrap, .dwb-wrap-hole, .dwb-anchor-slot, .cm-mark")) continue;
      for (const m of t.data.matchAll(/\S+/g)) {
        range.setStart(t, m.index);
        range.setEnd(t, m.index + m[0].length);
        const r = range.getBoundingClientRect();
        if (r.width > 0.5 && r.height > 0.5) {
          words.push({ text: m[0], L: r.left, R: r.right, T: r.top, B: r.bottom });
        }
      }
    }
    const above = words.filter((w) => w.B <= ir.top + 2);
    const mid = words.filter((w) => w.B > ir.top + 2 && w.T < ir.bottom - 2);
    const below = words.filter((w) => w.T >= ir.bottom - 2);
    const leftOf = mid.filter((w) => w.R <= ir.left + 2);
    const rightOf = mid.filter((w) => w.L >= ir.right - 2);
    const overlapping = mid.filter((w) => w.R > ir.left + 2 && w.L < ir.right - 2);
    const aboveSpanW = above.length ? Math.max(...above.map((w) => w.R)) - Math.min(...above.map((w) => w.L)) : 0;
    return {
      img: { L: Math.round(ir.left), R: Math.round(ir.right), T: Math.round(ir.top), B: Math.round(ir.bottom), W: Math.round(ir.width), H: Math.round(ir.height) },
      para: { L: Math.round(pr.left), R: Math.round(pr.right), T: Math.round(pr.top), B: Math.round(pr.bottom), W: Math.round(pr.width) },
      aboveCount: above.length,
      aboveSpanW: Math.round(aboveSpanW),
      aboveMinL: above.length ? Math.round(Math.min(...above.map((w) => w.L)) - pr.left) : null,
      leftCount: leftOf.length,
      rightCount: rightOf.length,
      belowCount: below.length,
      overlapCount: overlapping.length,
      overlaps: overlapping.slice(0, 3).map((w) => w.text),
      holes: p.querySelectorAll(".dwb-wrap-hole").length,
      floats: p.querySelectorAll(".dwb-anchor-wrap").length,
    };
  }, { pArg: paraSelectorOrIdx, iIdx: imgIdx, scope: scopeSel });
}

async function run() {
  const browser = await pw[ENGINE].launch({ headless: true });

  // ── 1. Scenariusz ze zrzutu: przewodnik.docx — Przyległe na środku ramki „Spróbuj” i akapitu poniżej ──
  {
    const ctx = await browser.newContext({ serviceWorkers: "block", viewport: { width: 1360, height: 920 } });
    await ctx.addInitScript(() => {
      sessionStorage.setItem("introPlayed", "true");
      window.__dwbAutoDialog = "accept";
    });
    const page = await ctx.newPage();
    const errors = [];
    page.on("pageerror", (e) => errors.push(e.message));
    await page.goto(APP_URL, { waitUntil: "load" });
    await page.evaluate(() => document.getElementById("heroSplash")?.remove());
    const guideBuf = fs.readFileSync(path.join(__dirname, "../docs/samples/przewodnik.docx"));
    await page.locator("#fileInput").setInputFiles({ name: "przewodnik.docx", mimeType: DOCX_MIME, buffer: guideBuf });
    await idle(page);
    await page.evaluate(() => appFrame.setReadOnly(false));
    await idle(page);

    // Zmień obraz przewodnika na 30%, Przyległe i przesuń na środek ramki „Spróbuj: najedź myszą…”
    await page.evaluate(async () => {
      const tg = docImageTargets(document.querySelector(".docx-preview-host"))[0];
      await composeUi.imageEdit(tg.paraIndex, { action: "size", widthPct: 30 }, true, tg.img);
    });
    await idle(page);
    await page.evaluate(async () => {
      const tg = docImageTargets(document.querySelector(".docx-preview-host"))[0];
      await composeUi.imageEdit(tg.paraIndex, { action: "wrap", wrap: "square" }, true, tg.img);
    });
    await idle(page);
    const moveInfo = await page.evaluate(async () => {
      const host = document.querySelector(".docx-preview-host");
      const tg3 = docImageTargets(host)[0];
      const ps = [...host.querySelectorAll("section.docx p")].filter((p) => !p.closest("td, header, footer"));
      const calloutIdx = ps.findIndex((p) => /Spróbuj:\s*najedź myszą/.test(p.textContent || ""));
      const callout = ps[calloutIdx];
      const sec = callout.closest("section.docx");
      const sr = sec.getBoundingClientRect();
      const s = sr.width / sec.offsetWidth || 1;
      const cr = callout.getBoundingClientRect();
      const sheet = window.dwbSnap.sheetAt(sec, (cr.top - sr.top) / s);
      const iw = tg3.img.getBoundingClientRect().width / s;
      const xDoc = (cr.left - sr.left) / s + ((cr.width / s) - iw) / 2;
      // 18 px niżej niż góra ramki: 1. linijka ramki na pełnej szerokości nad obrazem, a 2.–3. opływają z OBU stron!
      const yDoc = (cr.top - sr.top) / s + 18 - (sheet?.top || 0);
      const toIndex = resolveParaIndex(callout);
      const xPt = Math.round(xDoc * 0.75 * 100) / 100;
      const yPt = Math.round(yDoc * 0.75 * 100) / 100;
      await composeUi.imageEdit(tg3.paraIndex, { action: "move", xPt, yPt, toIndex }, true, tg3.img);
      return { calloutIdx, nextIdx: calloutIdx + 1, xPt, yPt };
    });
    await idle(page);

    const calloutGeom = await measureParaAroundImg(page, moveInfo.calloutIdx, 0);
    const nextGeom = await measureParaAroundImg(page, moveInfo.nextIdx, 0);
    const cleanEdits = await page.evaluate(() => collectInlineParagraphEdits().length);

    check(
      "przewodnik (zrzut): pierwsze linijki ramki „Spróbuj” nad obrazem idą na pełną szerokość (bez pustej dziury po lewej)",
      calloutGeom && calloutGeom.aboveCount >= 6 && calloutGeom.aboveSpanW > calloutGeom.para.W * 0.65 && calloutGeom.aboveMinL < 35,
      JSON.stringify(calloutGeom),
    );
    check(
      "przewodnik (zrzut): ramka „Spróbuj” na wysokości obrazu opływa z OBU stron bez nachodzenia",
      calloutGeom && calloutGeom.leftCount >= 3 && calloutGeom.rightCount >= 3 && calloutGeom.overlapCount === 0,
      JSON.stringify(calloutGeom),
    );
    check(
      "przewodnik (zrzut): akapit „Obraz w dokumencie…” pod ramką też opływa z OBU stron bez nachodzenia",
      nextGeom && nextGeom.leftCount >= 3 && nextGeom.rightCount >= 3 && nextGeom.overlapCount === 0,
      JSON.stringify(nextGeom),
    );
    check("przewodnik (zrzut): opływanie nie brudzi modelu edycji (0 fałszywych zmian)", cleanEdits === 0, String(cleanEdits));

    // Podgląd wydruku zachowuje dwustronne opływanie i wiersze nad obrazem
    if (process.env.SAVE_SHOT) {
      await page.evaluate(() => {
        const im = document.querySelector(".docx-preview-host img");
        im?.scrollIntoView({ block: "center" });
      });
      await page.waitForTimeout(250);
      await page.screenshot({ path: process.env.SAVE_SHOT });
    }
    await page.evaluate(() => dwbPrint.open());
    await page.waitForSelector(".pp-sheet", { timeout: 25000 });
    await page.waitForTimeout(400);
    const ppCheck = await page.evaluate(() => {
      const sheets = [...document.querySelectorAll(".pp-sheet")];
      let callout = null;
      let img = null;
      for (const sh of sheets) {
        const p = [...sh.querySelectorAll("p")].find((x) => /Spróbuj:\s*najedź myszą/.test(x.textContent || ""));
        if (p) {
          callout = p;
          img = [...sh.querySelectorAll("img")].find((im) => im.getBoundingClientRect().width > 10);
          break;
        }
      }
      if (!callout || !img) return null;
      const ir = img.getBoundingClientRect();
      const range = document.createRange();
      const words = [];
      const tw = document.createTreeWalker(callout, NodeFilter.SHOW_TEXT);
      for (let t = tw.nextNode(); t; t = tw.nextNode()) {
        if (t.parentElement?.closest(".dwb-anchor-abs, .dwb-anchor-wrap, .dwb-wrap-hole")) continue;
        for (const m of t.data.matchAll(/\S+/g)) {
          range.setStart(t, m.index);
          range.setEnd(t, m.index + m[0].length);
          const r = range.getBoundingClientRect();
          if (r.width > 0.5 && r.height > 0.5) words.push({ L: r.left, R: r.right, T: r.top, B: r.bottom });
        }
      }
      const above = words.filter((w) => w.B <= ir.top + 2);
      const mid = words.filter((w) => w.B > ir.top + 2 && w.T < ir.bottom - 2);
      return {
        above: above.length,
        left: mid.filter((w) => w.R <= ir.left + 2).length,
        right: mid.filter((w) => w.L >= ir.right - 2).length,
        overlap: mid.filter((w) => w.R > ir.left + 2 && w.L < ir.right - 2).length,
      };
    });
    check(
      "Podgląd wydruku: ramka „Spróbuj” ma wiersze nad obrazem i opływanie z OBU stron bez nachodzenia",
      ppCheck && ppCheck.above >= 6 && ppCheck.left >= 3 && ppCheck.right >= 3 && ppCheck.overlap === 0,
      JSON.stringify(ppCheck),
    );
    await page.keyboard.press("Escape");
    await page.waitForTimeout(200);
    check("przewodnik: bez błędów konsoli", errors.length === 0, errors.join(" | "));
    await ctx.close();
  }

  // ── 2. Pełny cykl edycji, trybów, akapitu nad kotwicą, Góra i dół, schowka, OOXML i 390 px ──
  {
    const ctx = await browser.newContext({ serviceWorkers: "block", viewport: { width: 1360, height: 920 } });
    await ctx.addInitScript(() => {
      sessionStorage.setItem("introPlayed", "true");
      window.__dwbAutoDialog = "accept";
    });
    const page = await ctx.newPage();
    const errors = [];
    page.on("pageerror", (e) => errors.push(e.message));
    await page.goto(APP_URL, { waitUntil: "load" });
    await page.evaluate(() => document.getElementById("heroSplash")?.remove());
    await page.evaluate(() => composeUi.createNew("blank"));
    await page.waitForSelector(".docx-preview-host p.docx-editable-p", { timeout: 20000 });
    await idle(page);

    const longP1 = "Akapit pierwszy leżący nad kotwicą obrazu: zawiera dość dużo słów w kilku pełnych linijkach tekstu, żeby sprawdzić opływanie gdy obraz wchodzi na niego od dołu z kolejnego akapitu.";
    const longP2 = "Akapit drugi ze środka strony: tekst tutaj powinien płynąć z obu boków wyśrodkowanego obrazu, a pierwsze wiersze nad obrazem powinny rozciągać się na pełną szerokość kolumny bez pustej dziury po lewej.";
    const longP3 = "Akapit trzeci pod spodem do sprawdzenia dalszego oblewania, wklejania ze schowka i przełączania trybu Góra i dół bez zniekształcania tekstu.";
    // Wstaw obraz w dokumencie (insertImageFile wstawia nowy akapit na końcu — więc dodamy longP2 i longP3 po obrazie,
    // a obraz będzie dokładnie nad longP2 i pod longP1!)
    await page.keyboard.type(longP1);
    const pic = await makePng(page, "#1e4e8c", "kwadrat.png", 260, 220);
    await page.evaluate((f) => composeUi.insertImageFile(f), pic);
    await idle(page);
    await page.keyboard.type(longP2);
    await page.keyboard.press("Enter");
    await page.keyboard.type(longP3);
    await idle(page);

    // Wyśrodkuj obraz W linii, zmniejsz do 30%, przełącz na Przyległe
    await page.evaluate(async () => {
      const tg = docImageTargets(document.querySelector(".docx-preview-host"))[0];
      await composeUi.imageEdit(tg.paraIndex, { action: "align", align: "center" }, true, tg.img);
    });
    await idle(page);
    await page.evaluate(async () => {
      const tg = docImageTargets(document.querySelector(".docx-preview-host"))[0];
      await composeUi.imageEdit(tg.paraIndex, { action: "size", widthPct: 30 }, true, tg.img);
    });
    await idle(page);
    await page.evaluate(async () => {
      const tg = docImageTargets(document.querySelector(".docx-preview-host"))[0];
      await composeUi.imageEdit(tg.paraIndex, { action: "wrap", wrap: "square" }, true, tg.img);
    });
    await idle(page);

    // Akapit z tekstem longP2 stoi zaraz za obrazem (idx 2): wstaw kotwicę w longP2 (jak w Wordzie) albo zmierz akapit 2!
    const p2Idx = await page.evaluate(() => {
      const ps = [...document.querySelectorAll(".docx-preview-host section.docx > article > p")];
      return ps.findIndex((p) => (p.textContent || "").includes("Akapit drugi"));
    });

    const centerCardCheck = await page.evaluate(async () => {
      const xml = await getDocumentXmlString(await buildDocumentForSave());
      const a = (xml.match(/<wp:anchor\b[\s\S]*?<\/wp:anchor>/) || [""])[0];
      const alignCenterActive = document.querySelector('.image-card [data-align="center"]')?.classList.contains("active");
      const wrapSvg = document.querySelector(".image-card .ic-wrap svg")?.innerHTML || "";
      return { hasCenterAlign: /<wp:align>center<\/wp:align>/.test(a), alignCenterActive, hasWrapSvg: wrapSvg.length > 20 };
    });
    check(
      "wyśrodkowany obraz W linii → Przyległe: zostaje na środku (<wp:align>center</wp:align>) i podświetla przycisk środka na karcie",
      centerCardCheck.hasCenterAlign && centerCardCheck.alignCenterActive && centerCardCheck.hasWrapSvg,
      JSON.stringify(centerCardCheck),
    );

    const p2Both = await measureParaAroundImg(page, p2Idx, 0);
    check(
      "wyśrodkowany Przyległe: tekst opływa z OBU boków (lewo i prawo) bez nachodzenia",
      p2Both && p2Both.leftCount >= 3 && p2Both.rightCount >= 3 && p2Both.overlapCount === 0,
      JSON.stringify(p2Both),
    );

    // Wyrównanie do lewej zapisuje <wp:align>left</wp:align> i podświetla przycisk lewej
    await page.click('.image-card [data-align="left"]');
    await idle(page);
    const leftAlignCheck = await page.evaluate(async () => {
      const xml = await getDocumentXmlString(await buildDocumentForSave());
      const a = (xml.match(/<wp:anchor\b[\s\S]*?<\/wp:anchor>/) || [""])[0];
      return {
        hasLeftAlign: /<wp:align>left<\/wp:align>/.test(a),
        btnActive: document.querySelector('.image-card [data-align="left"]')?.classList.contains("active"),
      };
    });
    check("wyrównanie do lewej pływającego obrazu zapisuje <wp:align>left</wp:align> i podświetla przycisk", leftAlignCheck.hasLeftAlign && leftAlignCheck.btnActive, JSON.stringify(leftAlignCheck));

    // Przywróć wyśrodkowanie i przesuń obraz w GÓRĘ na akapit 0 (nad kotwicą — ujemne vo!)
    await page.evaluate(async () => {
      const zip = await JSZip.loadAsync(originalFileBytes);
      let xml = await zip.file("word/document.xml").async("string");
      xml = xml.replace(/<wp:align>left<\/wp:align>/, "<wp:align>center</wp:align>");
      xml = xml.replace(/<wp:positionV relativeFrom="paragraph"><wp:posOffset>[^<]*<\/wp:posOffset><\/wp:positionV>/, `<wp:positionV relativeFrom="paragraph"><wp:posOffset>${-Math.round(52 * 12700)}</wp:posOffset></wp:positionV>`);
      zip.file("word/document.xml", xml);
      await reloadFromBytes(new Uint8Array(await zip.generateAsync({ type: "uint8array" })));
      await appFrame.setReadOnly(false);
    });
    await idle(page);

    const p1AboveAnchor = await measureParaAroundImg(page, 0, 0);
    check(
      "obraz wystający NAD kotwicę (ujemne vo): akapit powyżej kotwicy też opływa z OBU stron bez nachodzenia",
      p1AboveAnchor && p1AboveAnchor.leftCount >= 2 && p1AboveAnchor.rightCount >= 2 && p1AboveAnchor.overlapCount === 0,
      JSON.stringify(p1AboveAnchor),
    );

    // Przełącz na kotwicę z distL=0, distR=0 (jak z PDF) i przełącz na Przyległe → dostaje 114300 EMU
    await page.evaluate(async () => {
      const zip = await JSZip.loadAsync(originalFileBytes);
      let xml = await zip.file("word/document.xml").async("string");
      xml = xml.replace(/distL="\d+"/, 'distL="0"').replace(/distR="\d+"/, 'distR="0"').replace(/<wp:wrapSquare[^>]*\/>/, "<wp:wrapNone/>");
      zip.file("word/document.xml", xml);
      await reloadFromBytes(new Uint8Array(await zip.generateAsync({ type: "uint8array" })));
      await appFrame.setReadOnly(false);
    });
    await idle(page);
    await page.evaluate(async () => {
      const tg = docImageTargets(document.querySelector(".docx-preview-host"))[0];
      await composeUi.imageEdit(tg.paraIndex, { action: "wrap", wrap: "square" }, true, tg.img);
    });
    await idle(page);
    const distRestored = await page.evaluate(async () => {
      const xml = await getDocumentXmlString(await buildDocumentForSave());
      const m = xml.match(/<wp:anchor\b[^>]*distL="(\d+)"[^>]*distR="(\d+)"/);
      return m ? { dl: +m[1], dr: +m[2] } : null;
    });
    check("przełączenie kotwicy z distL=0, distR=0 na Przyległe ustawia odstęp 114300 EMU", distRestored && distRestored.dl === 114300 && distRestored.dr === 114300, JSON.stringify(distRestored));

    // Przełącz na Góra i dół w środku akapitu longP2 (przesuwamy kotwicę do longP2 i dajemy vo = +28pt!)
    await page.evaluate(async () => {
      const tg = docImageTargets(document.querySelector(".docx-preview-host"))[0];
      await composeUi.imageEdit(tg.paraIndex, { action: "wrap", wrap: "topBottom" }, true, tg.img);
    });
    await idle(page);
    await page.evaluate(async (idx) => {
      const zip = await JSZip.loadAsync(originalFileBytes);
      const doc = new DOMParser().parseFromString(await zip.file("word/document.xml").async("string"), "application/xml");
      const ps = collectParagraphElements(doc.documentElement, "all");
      const drawR = [...doc.getElementsByTagNameNS(W_NS, "r")].find((r) => r.getElementsByTagNameNS(W_NS, "drawing").length);
      if (drawR && ps[idx]) ps[idx].insertBefore(drawR, ps[idx].firstChild);
      let xml = new XMLSerializer().serializeToString(doc);
      xml = xml.replace(/<wp:positionV relativeFrom="paragraph"><wp:posOffset>[^<]*<\/wp:posOffset><\/wp:positionV>/, `<wp:positionV relativeFrom="paragraph"><wp:posOffset>${Math.round(28 * 12700)}</wp:posOffset></wp:positionV>`);
      zip.file("word/document.xml", xml);
      await reloadFromBytes(new Uint8Array(await zip.generateAsync({ type: "uint8array" })));
      await appFrame.setReadOnly(false);
    }, p2Idx);
    await idle(page);
    const tbMid = await measureParaAroundImg(page, p2Idx, 0);
    check(
      "Góra i dół w środku akapitu (vo=+28pt): linijki nad obrazem na pełnej szerokości, reszta pod obrazem (0 nachodzenia)",
      tbMid && tbMid.aboveCount >= 6 && tbMid.belowCount >= 6 && tbMid.leftCount === 0 && tbMid.rightCount === 0 && tbMid.overlapCount === 0,
      JSON.stringify(tbMid),
    );

    // Wróć na Przyległe (bothSides, vo=0) w akapicie longP2 i przetestuj PEŁNY cykl edycji obok obrazu
    await page.evaluate(async () => {
      const tg = docImageTargets(document.querySelector(".docx-preview-host"))[0];
      await composeUi.imageEdit(tg.paraIndex, { action: "wrap", wrap: "square" }, true, tg.img);
    });
    await idle(page);
    await page.evaluate(async () => {
      const zip = await JSZip.loadAsync(originalFileBytes);
      let xml = await zip.file("word/document.xml").async("string");
      xml = xml.replace(/<wp:positionV relativeFrom="paragraph"><wp:posOffset>[^<]*<\/wp:posOffset><\/wp:positionV>/, `<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>`);
      zip.file("word/document.xml", xml);
      await reloadFromBytes(new Uint8Array(await zip.generateAsync({ type: "uint8array" })));
      await appFrame.setReadOnly(false);
    });
    await idle(page);

    // a) Backspace tuż ZA .dwb-wrap-hole usuwa znak sprzed dziury (nie samą dziurę)
    const bsResult = await page.evaluate((idx) => {
      const p = document.querySelectorAll(".docx-preview-host section.docx > article > p")[idx];
      const hole = p.querySelector(".dwb-wrap-hole");
      if (!hole) return { ok: false, reason: "no-hole" };
      const beforeText = previewRunsToPlainText(extractRunsFromPreviewParagraph(p));
      p.closest(".docx-edit-root").focus();
      const r = document.createRange();
      r.setStartAfter(hole);
      r.collapse(true);
      const sel = window.getSelection();
      sel.removeAllRanges();
      sel.addRange(r);
      return { ok: true, beforeLen: beforeText.length };
    }, p2Idx);
    if (bsResult.ok) {
      await page.keyboard.press("Backspace");
      await page.waitForTimeout(250);
    }
    const bsAfter = await page.evaluate((idx) => {
      const p = document.querySelectorAll(".docx-preview-host section.docx > article > p")[idx];
      return { len: previewRunsToPlainText(extractRunsFromPreviewParagraph(p)).length, holes: p.querySelectorAll(".dwb-wrap-hole").length };
    }, p2Idx);
    check(
      "Backspace tuż za .dwb-wrap-hole usuwa prawdziwy znak i odbudowuje opływanie",
      bsResult.ok && bsAfter.len === bsResult.beforeLen - 1 && bsAfter.holes > 0,
      JSON.stringify({ bsResult, bsAfter }),
    );

    // a2) Delete tuż PRZED .dwb-wrap-hole usuwa prawdziwy znak za dziurą + ArrowRight przeskakuje dziurę w 1 kroku
    const delSetup = await page.evaluate((idx) => {
      const p = document.querySelectorAll(".docx-preview-host section.docx > article > p")[idx];
      const hole = p.querySelector(".dwb-wrap-hole");
      if (!hole) return { ok: false };
      const beforeLen = previewRunsToPlainText(extractRunsFromPreviewParagraph(p)).length;
      p.closest(".docx-edit-root").focus();
      const r = document.createRange();
      r.setStartBefore(hole);
      r.collapse(true);
      const sel = window.getSelection();
      sel.removeAllRanges();
      sel.addRange(r);
      return { ok: true, beforeLen };
    }, p2Idx);
    if (delSetup.ok) {
      await page.keyboard.press("Delete");
      await page.waitForTimeout(250);
    }
    const delAfter = await page.evaluate((idx) => {
      const p = document.querySelectorAll(".docx-preview-host section.docx > article > p")[idx];
      return { len: previewRunsToPlainText(extractRunsFromPreviewParagraph(p)).length, holes: p.querySelectorAll(".dwb-wrap-hole").length };
    }, p2Idx);
    check(
      "Delete tuż przed .dwb-wrap-hole usuwa prawdziwy znak i odbudowuje opływanie",
      delSetup.ok && delAfter.len === delSetup.beforeLen - 1 && delAfter.holes > 0,
      JSON.stringify({ delSetup, delAfter }),
    );

    // a3) wrapText="left", "right" i "largest" działają zgodnie z atrybutem z pliku (jak Word)
    const wtChecks = {};
    for (const wt of ["left", "right", "largest"]) {
      await page.evaluate(async (mode) => {
        const zip = await JSZip.loadAsync(originalFileBytes);
        let xml = await zip.file("word/document.xml").async("string");
        xml = xml.replace(/<wp:wrapSquare[^>]*\/>/, `<wp:wrapSquare wrapText="${mode}"/>`);
        zip.file("word/document.xml", xml);
        await reloadFromBytes(new Uint8Array(await zip.generateAsync({ type: "uint8array" })));
        await appFrame.setReadOnly(false);
      }, wt);
      await idle(page);
      wtChecks[wt] = await measureParaAroundImg(page, p2Idx, 0);
    }
    check(
      "wrapText=left: tekst wyłącznie po lewej stronie obrazu (0 po prawej, 0 nachodzenia)",
      wtChecks.left && wtChecks.left.leftCount >= 4 && wtChecks.left.rightCount === 0 && wtChecks.left.overlapCount === 0,
      JSON.stringify(wtChecks.left),
    );
    check(
      "wrapText=right: tekst wyłącznie po prawej stronie obrazu (0 po lewej, 0 nachodzenia)",
      wtChecks.right && wtChecks.right.rightCount >= 4 && wtChecks.right.leftCount === 0 && wtChecks.right.overlapCount === 0,
      JSON.stringify(wtChecks.right),
    );
    check(
      "wrapText=largest: tekst wyłącznie po jednej (szerszej) stronie obrazu (0 nachodzenia)",
      wtChecks.largest && ((wtChecks.largest.leftCount >= 4 && wtChecks.largest.rightCount === 0) || (wtChecks.largest.rightCount >= 4 && wtChecks.largest.leftCount === 0)) && wtChecks.largest.overlapCount === 0,
      JSON.stringify(wtChecks.largest),
    );
    // Przywróć bothSides przed dalszymi testami edycji
    await page.evaluate(async () => {
      const zip = await JSZip.loadAsync(originalFileBytes);
      let xml = await zip.file("word/document.xml").async("string");
      xml = xml.replace(/<wp:wrapSquare[^>]*\/>/, '<wp:wrapSquare wrapText="bothSides"/>');
      zip.file("word/document.xml", xml);
      await reloadFromBytes(new Uint8Array(await zip.generateAsync({ type: "uint8array" })));
      await appFrame.setReadOnly(false);
    });
    await idle(page);

    // a4) Podświetlony (tło) tekst opływający środek obrazu nie maluje kolorowego paska pod obrazem
    const hlCheck = await page.evaluate(async (idx) => {
      const p = document.querySelectorAll(".docx-preview-host section.docx > article > p")[idx];
      const len = previewRunsToPlainText(extractRunsFromPreviewParagraph(p)).length;
      await applyDocumentEdit({ op: "runStyle", index: resolveParaIndex(p), start: 0, end: Math.min(len, 120), highlight: "yellow" });
      return true;
    }, p2Idx);
    await idle(page);
    const hlGeom = await page.evaluate((idx) => {
      const p = document.querySelectorAll(".docx-preview-host section.docx > article > p")[idx];
      const holes = [...p.querySelectorAll(".dwb-wrap-hole")];
      const holeInsideBg = holes.some((h) => {
        for (let a = h.parentElement; a && a !== p; a = a.parentElement) {
          const bg = getComputedStyle(a).backgroundColor;
          if (bg && !/^(transparent|rgba\(0,\s*0,\s*0,\s*0\))$/.test(bg)) return true;
        }
        return false;
      });
      return { holes: holes.length, holeInsideBg, cleanEdits: collectInlineParagraphEdits().length };
    }, p2Idx);
    check(
      "podświetlony tekst przy obrazie bothSides: .dwb-wrap-hole stoi poza kolorowym tłem (brak paska pod obrazem) i 0 fałszywych zmian",
      hlCheck && hlGeom.holes > 0 && !hlGeom.holeInsideBg && hlGeom.cleanEdits === 0,
      JSON.stringify(hlGeom),
    );
    await page.evaluate(() => dwbUndo.undo());
    await idle(page);

    // b) Pisanie tekstu obok obrazu + Enter w środku akapitu z bothSides
    await page.evaluate((idx) => {
      const p = document.querySelectorAll(".docx-preview-host section.docx > article > p")[idx];
      p.closest(".docx-edit-root").focus();
      placeCaret(p, 15);
    }, p2Idx);
    await page.keyboard.type(" TEST");
    await page.waitForTimeout(200);
    const paraCountBeforeEnter = await page.evaluate(() => document.querySelectorAll(".docx-preview-host section.docx > article > p").length);
    await page.keyboard.press("Enter");
    await idle(page);
    const enterCheck = await page.evaluate(() => {
      const ps = [...document.querySelectorAll(".docx-preview-host section.docx > article > p")];
      return {
        count: ps.length,
        hasOrphanSplit: !!document.querySelector(".docx-preview-host [data-dwb-wrap-split]"),
        hasTestText: ps.some((p) => (p.textContent || "").includes("TEST")),
      };
    });
    check(
      "pisanie i Enter obok obrazu bothSides dzieli akapit czysto i zachowuje tekst",
      enterCheck.count === paraCountBeforeEnter + 1 && enterCheck.hasTestText,
      JSON.stringify({ paraCountBeforeEnter, enterCheck }),
    );

    // c) Cofnij po Enter
    await page.evaluate(() => dwbUndo.undo());
    await idle(page);
    const afterUndoCount = await page.evaluate(() => document.querySelectorAll(".docx-preview-host section.docx > article > p").length);
    check("Cofnij przywraca akapit sprzed Entera", afterUndoCount === paraCountBeforeEnter, `${afterUndoCount} vs ${paraCountBeforeEnter}`);

    // d) Kopiuj fragment przez .dwb-wrap-hole i sprawdź czystość schowka (brak .dwb-wrap-hole / .dwb-anchor-wrap)
    const clipClean = await page.evaluate((idx) => {
      const p = document.querySelectorAll(".docx-preview-host section.docx > article > p")[idx];
      const r = document.createRange();
      r.selectNodeContents(p);
      const sel = window.getSelection();
      sel.removeAllRanges();
      sel.addRange(r);
      const dt = new DataTransfer();
      const ev = new ClipboardEvent("copy", { clipboardData: dt, bubbles: true, cancelable: true });
      p.dispatchEvent(ev);
      const html = dt.getData("text/html") || "";
      return { hasHtml: html.length > 0, hasWrapArtifacts: /dwb-wrap-hole|dwb-anchor-wrap|dwb-wrap-split/.test(html) };
    }, p2Idx);
    check("Kopiuj z akapitu opływającego nie przenosi .dwb-wrap-hole ani .dwb-anchor-wrap", !clipClean.hasWrapArtifacts, JSON.stringify(clipClean));

    // e) Zapis → walidacja OOXML (0 błędów) → ponowne otwarcie
    const savedB64 = await page.evaluate(async () => {
      const b = await buildDocumentForSave();
      let s = "";
      b.forEach((x) => { s += String.fromCharCode(x); });
      return btoa(s);
    });
    const savedBuf = Buffer.from(savedB64, "base64");
    const tmpFile = path.join(os.tmpdir(), `dwb-wrap-both-${ENGINE}.docx`);
    fs.writeFileSync(tmpFile, savedBuf);
    try {
      if (ooxml.available()) {
        const [valRes] = ooxml.validate([tmpFile]);
        check("zapisany plik przechodzi walidację OOXML (0 błędów)", valRes.ok && (!valRes.errors || !valRes.errors.length), (valRes.errors || []).slice(0, 3).map(ooxml.short).join(" | "));
      }
    } finally {
      fs.rmSync(tmpFile, { force: true });
    }

    await page.locator("#fileInput").setInputFiles({ name: "po-zapisie.docx", mimeType: DOCX_MIME, buffer: savedBuf });
    await idle(page);
    const reopenedGeom = await measureParaAroundImg(page, p2Idx, 0);
    check(
      "po zapisie i ponownym otwarciu obraz Przyległe na środku dalej opływa z OBU stron",
      reopenedGeom && reopenedGeom.leftCount >= 2 && reopenedGeom.rightCount >= 2 && reopenedGeom.overlapCount === 0,
      JSON.stringify(reopenedGeom),
    );
    check("cykl edycji: bez błędów konsoli", errors.length === 0, errors.join(" | "));
    await ctx.close();
  }

  // ── 3. Telefon 390 px (Widok mobilny): szeroki Przyległe w bloku, mały Za tekstem widoczny, brak sztucznego 100% ──
  {
    const ctx = await browser.newContext({ serviceWorkers: "block", viewport: { width: 390, height: 844 }, hasTouch: true, isMobile: true });
    await ctx.addInitScript(() => {
      sessionStorage.setItem("introPlayed", "true");
      window.__dwbAutoDialog = "accept";
    });
    const page = await ctx.newPage();
    const errors = [];
    page.on("pageerror", (e) => errors.push(e.message));
    await page.goto(APP_URL, { waitUntil: "load" });
    await page.evaluate(() => document.getElementById("heroSplash")?.remove());
    const guideBuf = fs.readFileSync(path.join(__dirname, "../docs/samples/przewodnik.docx"));
    await page.locator("#fileInput").setInputFiles({ name: "przewodnik.docx", mimeType: DOCX_MIME, buffer: guideBuf });
    await idle(page);

    // Przełącz obraz na mały (25%) Za tekstem (page anchor) oraz sprawdź w Widoku mobilnym
    await page.evaluate(async () => {
      await appFrame.setReadOnly(false);
    });
    await idle(page);
    await page.evaluate(async () => {
      const tg = docImageTargets(document.querySelector(".docx-preview-host"))[0];
      await composeUi.imageEdit(tg.paraIndex, { action: "size", widthPct: 25 }, true, tg.img);
      const tg2 = docImageTargets(document.querySelector(".docx-preview-host"))[0];
      await composeUi.imageEdit(tg2.paraIndex, { action: "wrap", wrap: "behind" }, true, tg2.img);
      const tg3 = docImageTargets(document.querySelector(".docx-preview-host"))[0];
      await composeUi.imageEdit(tg3.paraIndex, { action: "move", xPt: 100, yPt: 140 }, true, tg3.img);
    });
    await idle(page);
    const mobileBehind = await page.evaluate(() => {
      const im = document.querySelector(".docx-preview-host img");
      if (!im) return null;
      const r = im.getBoundingClientRect();
      const visible = getComputedStyle(im.closest(".dwb-page-anchor") || im).display !== "none" && r.width > 10 && r.height > 10;
      const holes = document.querySelectorAll(".docx-preview-host .dwb-wrap-hole, .docx-preview-host .dwb-anchor-wrap").length;
      return { visible, w: Math.round(r.width), holes, reflow: document.getElementById("docCanvas")?.classList.contains("doc-reflow-mode") };
    });
    check(
      "telefon 390 px: mały obraz Za tekstem pozostaje widoczny (nie jest chowany jak pełnostronicowe tło) i nie rozciąga się na 100%",
      mobileBehind && mobileBehind.visible && mobileBehind.w < 300,
      JSON.stringify(mobileBehind),
    );
    check("telefon 390 px: bez błędów konsoli", errors.length === 0, errors.join(" | "));
    await ctx.close();
  }

  await browser.close();
  let failed = 0;
  for (const r of results) {
    console.log(`${r.ok ? "✅" : "❌"} ${r.name}${!r.ok && r.detail ? `\n   ${r.detail}` : ""}`);
    if (!r.ok) failed++;
  }
  console.log(`\n[${ENGINE}] ${results.length - failed}/${results.length} ${failed ? "FAIL" : "OK"}`);
  process.exit(failed ? 1 : 0);
}

run().catch((e) => { console.error(e); process.exit(1); });
