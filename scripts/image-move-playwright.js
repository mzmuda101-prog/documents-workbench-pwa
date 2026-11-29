// image-move-playwright.js — pełny cykl swobodnego przesuwania obrazów i silnika przyciągania
// (app/snap-guides.js, compose-ui.js, docx-compose.js, docx-render-fixes.js, print-preview.js):
//   - obraz „W linii”: próba przeciągnięcia → dymek + „Przełącz na Przyległe”,
//   - przeciąganie w trybach square / front (quiet) / behind (prawy klik) / topBottom,
//   - przyciąganie do środka kartki, wyłączenie z Alt, równe odstępy (equal spacing),
//   - przesuwanie strzałkami (1 pt / Shift 10 pt) jako jeden krok Cofnij + Cofnij/Ponów,
//   - wielostronicowa sekcja: przeciągnięcie na 2. stronę, zapis → walidacja OOXML → ponowne otwarcie,
//   - Podgląd wydruku (obraz przysunięty w margines nie jest przycinany przez .pp-clip),
//   - telefon 390 px (niezaznaczony obraz przepuszcza przewijanie, zaznaczony pływający daje się przesunąć).
//   node scripts/image-move-playwright.js        ENGINE=webkit node scripts/image-move-playwright.js
const fs = require("fs");
const os = require("os");
const path = require("path");
const pw = require("playwright");
const { APP_URL } = require("./docx-test-helpers");
const ooxml = require("./ooxml-validate");

const ENGINE = process.env.ENGINE === "webkit" ? "webkit" : "chromium";
const results = [];
const check = (name, ok, detail = "") => results.push({ name, ok: !!ok, detail });
const idle = (page) =>
  page
    .waitForFunction(() => document.getElementById("loadingOverlay")?.classList.contains("hidden") && !inlineLocksPending, null, { timeout: 20000 })
    .then(() => page.waitForTimeout(450));

async function makePngFile(page, color, name, w = 240, h = 160) {
  return page.evaluateHandle(
    async ({ color: c0, name: nm, w: ww, h: hh }) => {
      const c = document.createElement("canvas");
      c.width = ww;
      c.height = hh;
      const g = c.getContext("2d");
      g.fillStyle = c0;
      g.fillRect(0, 0, ww, hh);
      const blob = await new Promise((r) => c.toBlob(r, "image/png"));
      return new File([blob], nm, { type: "image/png" });
    },
    { color, name, w, h },
  );
}

async function readAnchors(page) {
  return page.evaluate(async () => {
    const xml = await getDocumentXmlString(await buildDocumentForSave());
    const doc = new DOMParser().parseFromString(xml, "application/xml");
    const ps = [...doc.getElementsByTagNameNS("http://schemas.openxmlformats.org/wordprocessingml/2006/main", "p")];
    const out = [];
    ps.forEach((p, paraIndex) => {
      const draws = [...p.getElementsByTagNameNS("http://schemas.openxmlformats.org/wordprocessingml/2006/main", "drawing")];
      draws.forEach((dr, nth) => {
        const box = [...dr.childNodes].find((n) => n.nodeType === 1 && (n.localName === "anchor" || n.localName === "inline"));
        if (!box) return;
        const kid = (name) => [...box.childNodes].find((n) => n.nodeType === 1 && n.localName === name);
        const ph = kid("positionH");
        const pv = kid("positionV");
        const wrapEl = [...box.childNodes].find((n) => n.nodeType === 1 && /^wrap/.test(n.localName));
        const xEmu = ph?.getElementsByTagNameNS("*", "posOffset")[0]?.textContent;
        const yEmu = pv?.getElementsByTagNameNS("*", "posOffset")[0]?.textContent;
        const pctH = [...box.childNodes].some((n) => n.localName === "pctPosHOffset");
        const pctV = [...box.childNodes].some((n) => n.localName === "pctPosVOffset");
        out.push({
          paraIndex,
          nth,
          kind: box.localName,
          wrap: wrapEl?.localName || "",
          behind: box.getAttribute("behindDoc") || "0",
          hr: ph?.getAttribute("relativeFrom") || "",
          vr: pv?.getAttribute("relativeFrom") || "",
          xPt: xEmu != null ? Math.round((parseInt(xEmu, 10) / 12700) * 100) / 100 : null,
          yPt: yEmu != null ? Math.round((parseInt(yEmu, 10) / 12700) * 100) / 100 : null,
          pct: pctH || pctV,
        });
      });
    });
    return out;
  });
}

(async () => {
  const browser = await pw[ENGINE].launch({ headless: true });
  const ctx = await browser.newContext({ serviceWorkers: "block", viewport: { width: 1280, height: 900 } });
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

  await page.keyboard.type("Akapit wprowadzajacy przed obrazem do testow przesuwania.");
  const f1 = await makePngFile(page, "#2b6cb0", "one.png", 320, 200);
  await page.evaluate((f) => composeUi.insertImageFile(f), f1);
  await idle(page);
  for (let i = 0; i < 3; i++) {
    await page.keyboard.type(`Tekst akapitu numer ${i + 1}, wystarczajaco dlugi aby utworzyc kilka wierszy obok obrazu.`);
    await page.keyboard.press("Enter");
  }
  await idle(page);

  const selectImg = async (idx = 0) => {
    const info = await page.evaluate((k) => {
      const imgs = [...document.querySelectorAll(".docx-preview-host img")];
      const im = imgs[k];
      if (!im) return null;
      const vp = document.getElementById("docViewport");
      if (vp) {
        const r0 = im.getBoundingClientRect();
        const vr = vp.getBoundingClientRect();
        if (r0.top < vr.top + 40 || r0.bottom > vr.bottom - 40) {
          vp.scrollTop += r0.top - vr.top - (vr.height - r0.height) / 2;
        }
      } else {
        im.scrollIntoView({ block: "center" });
      }
      const r = im.getBoundingClientRect();
      const top = document.elementFromPoint(r.left + r.width / 2, r.top + r.height / 2);
      return { x: r.left + r.width / 2, y: r.top + r.height / 2, w: r.width, h: r.height, onTop: top === im };
    }, idx);
    if (!info) throw new Error(`Brak obrazu #${idx}`);
    if (info.onTop) {
      await page.mouse.click(info.x, info.y);
    } else {
      await page.mouse.click(info.x, info.y, { button: "right" });
      await page.waitForSelector(".doc-menu");
      await page.locator(".doc-menu button", { hasText: /Zaznacz obraz|Select picture/ }).click();
    }
    await page.waitForSelector(".image-card");
    await page.waitForTimeout(200);
    return info;
  };

  // Zmniejsz obraz do 25%, zeby mial swobode ruchu po kartce
  await selectImg(0);
  await page.evaluate(() => {
    const r = document.querySelector(".image-card input[type=range]");
    r.value = "25";
    r.dispatchEvent(new Event("input", { bubbles: true }));
    r.dispatchEvent(new Event("change", { bubbles: true }));
    r.blur();
  });
  await page.waitForTimeout(1100);
  await idle(page);

  // 1. Obraz "W linii": próba przeciągnięcia → dymek + przycisk "Przełącz na Przyległe"
  const cInline = await selectImg(0);
  const inlineClass = await page.evaluate(() => {
    const im = document.querySelector(".docx-preview-host img");
    return { selected: im.classList.contains("img-selected"), movable: im.classList.contains("img-movable") };
  });
  check("obraz W linii: zaznaczony, ale nie ma klasy img-movable", inlineClass.selected && !inlineClass.movable, JSON.stringify(inlineClass));
  await page.mouse.move(cInline.x, cInline.y);
  await page.mouse.down();
  await page.mouse.move(cInline.x + 35, cInline.y + 15, { steps: 6 });
  await page.mouse.up();
  await page.waitForSelector(".toast .toast-action", { timeout: 5000 });
  const toastInfo = await page.evaluate(() => {
    const act = document.querySelector(".toast .toast-action");
    const box = act?.closest(".toast");
    return {
      msg: box?.querySelector(".toast-msg")?.textContent || "",
      act: act?.textContent || "",
    };
  });
  check("przeciagniecie obrazu W linii pokazuje dymek z przyciskiem przelaczenia", /linii|in line/i.test(toastInfo.msg) && /Przyleg|Square/i.test(toastInfo.act), JSON.stringify(toastInfo));
  await page.click(".toast .toast-action");
  await idle(page);
  let anchors = await readAnchors(page);
  const movableAfterUnlock = await page.evaluate(() => document.querySelector(".docx-preview-host img")?.classList.contains("img-movable"));
  check("klik w dymku przelacza obraz na Przylegle i odblokowuje ruch", anchors[0]?.wrap === "wrapSquare" && movableAfterUnlock, JSON.stringify({ a: anchors[0], movableAfterUnlock }));

  // 2. Przeciągnięcie w trybie square z przyciąganiem do środka kartki + weryfikacja Alt
  const secInfo = await page.evaluate(() => {
    const sec = document.querySelector(".docx-preview-host section.docx");
    const sr = sec.getBoundingClientRect();
    const s = sr.width / sec.offsetWidth;
    const im = document.querySelector(".docx-preview-host img");
    const ir = im.getBoundingClientRect();
    return { srLeft: sr.left, srTop: sr.top, secW: sec.offsetWidth, s, cx: ir.left + ir.width / 2, cy: ir.top + ir.height / 2, w: ir.width / s, h: ir.height / s };
  });
  const pageCenterScreenX = secInfo.srLeft + (secInfo.secW / 2) * secInfo.s;
  await page.mouse.move(secInfo.cx, secInfo.cy);
  await page.mouse.down();
  await page.mouse.move(secInfo.cx + 18, secInfo.cy + 12, { steps: 3 });
  await page.mouse.move(pageCenterScreenX + 2.5, secInfo.cy + 40, { steps: 8 });
  const snapDuring = await page.evaluate(() => ({
    centerGuide: !!document.querySelector(".dwb-tb-guide.is-center"),
    badge: document.querySelector(".dwb-snap-badge")?.textContent || "",
  }));
  await page.mouse.up();
  await idle(page);
  anchors = await readAnchors(page);
  const expectedCenterXPt = Math.round(((secInfo.secW - secInfo.w) / 2) * 0.75 * 100) / 100;
  check("square: prowadnica srodka i etykieta widoczne w trakcie ruchu", snapDuring.centerGuide && /rodek|Center/i.test(snapDuring.badge), JSON.stringify(snapDuring));
  check("square: obraz przyciagniety do srodka kartki i zapisany jako relativeFrom=page", anchors[0]?.hr === "page" && anchors[0]?.vr === "page" && !anchors[0]?.pct && Math.abs(anchors[0].xPt - expectedCenterXPt) < 1.5, JSON.stringify({ got: anchors[0], expectedCenterXPt }));

  // Alt wyłącza przyciąganie
  const c2 = await selectImg(0);
  await page.keyboard.down("Alt");
  await page.mouse.move(c2.x, c2.y);
  await page.mouse.down();
  await page.mouse.move(c2.x + 25, c2.y, { steps: 3 });
  await page.mouse.move(pageCenterScreenX + 3.5, c2.y + 8, { steps: 6 });
  const guidesWithAlt = await page.evaluate(() => document.querySelectorAll(".dwb-tb-guide, .dwb-snap-badge").length);
  await page.mouse.up();
  await page.keyboard.up("Alt");
  await idle(page);
  anchors = await readAnchors(page);
  check("Alt wylacza przyciaganie i nie pokazuje prowadnic", guidesWithAlt === 0 && Math.abs(anchors[0].xPt - expectedCenterXPt) > 1.0, JSON.stringify({ guidesWithAlt, xPt: anchors[0]?.xPt, expectedCenterXPt }));

  // 3. Tryby front (w tym quiet save), behind (prawy klik) i topBottom
  const pickWrap = async (mode) => {
    await selectImg(0);
    await page.click(".image-card .ic-wrap");
    await page.waitForSelector(".compose-pop-wrap");
    if (mode === "front") {
      const clipped = await page.evaluate(() => [...document.querySelectorAll(".compose-pop-wrap .compose-item-desc")].filter((d) => d.scrollWidth > d.clientWidth + 1).map((d) => d.textContent));
      check("menu Zawijanie tekstu: zaden opis nie jest uciety", clipped.length === 0, JSON.stringify(clipped));
    }
    await page.click(`.compose-pop-wrap [data-wrap="${mode}"]`);
    await idle(page);
  };
  await pickWrap("front");
  const cFront = await selectImg(0);
  await page.evaluate(() => { window.__dwbQuietTestImg = document.querySelector(".docx-preview-host img"); });
  await page.mouse.move(cFront.x, cFront.y);
  await page.mouse.down();
  await page.mouse.move(cFront.x + 45, cFront.y + 30, { steps: 6 });
  await page.mouse.up();
  await idle(page);
  const quietResult = await page.evaluate(() => ({
    sameEl: document.querySelector(".docx-preview-host img") === window.__dwbQuietTestImg,
    isPageAnchor: !!document.querySelector(".docx-preview-host .dwb-page-anchor > img"),
  }));
  anchors = await readAnchors(page);
  check("front: zapis w obrebie tej samej kartki (wrapNone, behindDoc=0, quiet bez przerysowania)", anchors[0]?.wrap === "wrapNone" && anchors[0]?.behind === "0" && quietResult.isPageAnchor && quietResult.sameEl, JSON.stringify({ a: anchors[0], quietResult }));

  // Tekst alternatywny (ALT): zapis → okienko pokazuje wczytany opis z pliku (wp:docPr descr → <img alt>)
  await selectImg(0);
  await page.click(".image-card .ic-alt");
  await page.waitForSelector(".compose-pop-form textarea");
  await page.fill(".compose-pop-form textarea", "Niebieski wykres testowy");
  await page.click(".compose-pop-form .lf-ok");
  await idle(page);
  await selectImg(0);
  await page.click(".image-card .ic-alt");
  await page.waitForSelector(".compose-pop-form textarea");
  const altCheck = await page.evaluate(() => ({
    imgAlt: document.querySelector(".docx-preview-host img")?.getAttribute("alt") || "",
    taVal: document.querySelector(".compose-pop-form textarea")?.value || "",
  }));
  await page.click(".compose-pop-form .lf-cancel");
  check("ALT obrazu plywajacego trafia na <img alt> i wczytuje sie ponownie w okienku ALT", altCheck.imgAlt === "Niebieski wykres testowy" && altCheck.taVal === "Niebieski wykres testowy", JSON.stringify(altCheck));

  await pickWrap("behind");
  const cBehind = await selectImg(0);
  await page.mouse.move(cBehind.x, cBehind.y);
  await page.mouse.down();
  await page.mouse.move(cBehind.x - 30, cBehind.y + 20, { steps: 6 });
  await page.mouse.up();
  await idle(page);
  anchors = await readAnchors(page);
  check("behind: obraz za tekstem daje sie zaznaczyc i przesunac (behindDoc=1)", anchors[0]?.wrap === "wrapNone" && anchors[0]?.behind === "1" && anchors[0]?.hr === "page", JSON.stringify(anchors[0]));

  await pickWrap("topBottom");
  const cTB = await selectImg(0);
  await page.mouse.move(cTB.x, cTB.y);
  await page.mouse.down();
  await page.mouse.move(cTB.x + 25, cTB.y + 18, { steps: 6 });
  await page.mouse.up();
  await idle(page);
  const tbState = await page.evaluate(() => {
    const ph = document.querySelector(".docx-preview-host .dwb-anchor-wrap-tb");
    return ph ? { clear: getComputedStyle(ph).clear, w: ph.getBoundingClientRect().width } : null;
  });
  anchors = await readAnchors(page);
  check("topBottom: pelnoszerokosciowy blok rezerwacji i zapis polozenia", anchors[0]?.wrap === "wrapTopAndBottom" && tbState?.clear === "both" && tbState.w > 200, JSON.stringify({ a: anchors[0], tbState }));

  // 4. Przesuwanie strzałkami (1 pt i Shift 10 pt) jako jeden krok Cofnij + Cofnij / Ponów
  await selectImg(0);
  const beforeNudge = (await readAnchors(page))[0];
  await page.keyboard.press("ArrowRight");
  await page.keyboard.press("Shift+ArrowDown");
  await page.waitForTimeout(1100);
  await idle(page);
  const afterNudge = (await readAnchors(page))[0];
  check("strzalki przesuwaja o 1 pt / Shift 10 pt", Math.abs(afterNudge.xPt - (beforeNudge.xPt + 1)) < 0.3 && Math.abs(afterNudge.yPt - (beforeNudge.yPt + 10)) < 0.3, JSON.stringify({ beforeNudge, afterNudge }));
  await page.evaluate(() => document.getElementById("undoBtn").click());
  await idle(page);
  const afterUndo = (await readAnchors(page))[0];
  check("Cofnij cofa cala serie strzalek w jednym kroku", Math.abs(afterUndo.xPt - beforeNudge.xPt) < 0.3 && Math.abs(afterUndo.yPt - beforeNudge.yPt) < 0.3, JSON.stringify({ beforeNudge, afterUndo }));
  await page.evaluate(() => document.getElementById("redoBtn").click());
  await idle(page);
  const afterRedo = (await readAnchors(page))[0];
  check("Ponow przywraca pozycje po strzalkach", Math.abs(afterRedo.xPt - afterNudge.xPt) < 0.3 && Math.abs(afterRedo.yPt - afterNudge.yPt) < 0.3, JSON.stringify({ afterNudge, afterRedo }));

  // 5. Silnik równych odstępów (dwbSnap.snapSpacing) + live klamry między 2 obiektami
  const spacingUnit = await page.evaluate(() => {
    const A = { L: 50, R: 150, T: 100, B: 200 };
    const B = { L: 310, R: 410, T: 100, B: 200 };
    const mid = { L: 183, R: 283, T: 100, B: 200 }; // rowny odstep = 30 px -> target L = 180 (d = -3)
    const rMid = window.dwbSnap.snapSpacing(mid, [A, B], 6, "x", null);
    const C = { L: 190, R: 290, T: 100, B: 200 }; // gap(A,C) = 40
    const right = { L: 332, R: 432, T: 100, B: 200 }; // target L = 330 (d = -2)
    const rRight = window.dwbSnap.snapSpacing(right, [A, C], 6, "x", null);
    return { rMid, rRight };
  });
  check("dwbSnap.snapSpacing wykrywa rowne odstepy [A,box,B] i [A,B,box] z etykieta mm", spacingUnit.rMid && Math.abs(spacingUnit.rMid.d - -3) < 0.1 && /mm/.test(spacingUnit.rMid.label) && spacingUnit.rRight && Math.abs(spacingUnit.rRight.d - -2) < 0.1, JSON.stringify(spacingUnit));

  // 6. Kolejność nth przy 2 obrazach w tym samym akapicie (.dwb-page-anchor + wrapSquare)
  //    oraz zachowanie cichego zapisu (quiet: true) po dopisaniu tekstu w akapicie kotwicy
  await pickWrap("front");
  const f2 = await makePngFile(page, "#c53030", "two.png", 120, 90);
  await page.evaluate(async (f) => {
    const anc = document.querySelector(".docx-preview-host .dwb-page-anchor");
    const p = anc?.__dwbAnchorP;
    const idx = p ? resolveParaIndex(p) : -1;
    if (!p || idx < 0) return;
    await composeUi.insertImageFile(f, p);
  }, f2);
  await idle(page);
  // 2. obraz wpadł do akapitu idx+1 — przełączamy go na Przyległe i przenosimy kotwicę do tego samego <p> (idx)
  const pIdx0 = await page.evaluate(() => {
    const anc = document.querySelector(".docx-preview-host .dwb-page-anchor");
    return anc?.__dwbAnchorP ? resolveParaIndex(anc.__dwbAnchorP) : -1;
  });
  await page.evaluate(async (idx) => {
    const targets = docImageTargets(document.querySelector(".docx-preview-host"));
    const second = targets.find((x) => x.paraIndex !== idx);
    if (!second) return;
    await composeUi.imageEdit(second.paraIndex, { action: "wrap", wrap: "square" }, false, second.img);
  }, pIdx0);
  await idle(page);
  await page.evaluate(async (idx) => {
    const targets = docImageTargets(document.querySelector(".docx-preview-host"));
    const second = targets.find((x) => x.paraIndex !== idx);
    if (!second) return;
    await composeUi.imageEdit(second.paraIndex, { action: "move", xPt: 40, yPt: 40, toIndex: idx }, false, second.img);
  }, pIdx0);
  await idle(page);
  const multiCheck = await page.evaluate(() => {
    const anc = document.querySelector(".docx-preview-host .dwb-page-anchor");
    const p = anc?.__dwbAnchorP;
    const idx = p ? resolveParaIndex(p) : -1;
    const targets = docImageTargets(document.querySelector(".docx-preview-host")).filter((x) => x.paraIndex === idx);
    return {
      idx,
      len: targets.length,
      firstIsAnchor: targets[0]?.img === anc?.querySelector("img"),
      secondInP: !!targets[1]?.img?.closest("p"),
      nths: targets.map((t) => `${t.nth}/${t.count}`),
    };
  });
  check("docImageTargets zwraca 2 obrazy w 1 akapicie (.dwb-page-anchor + wrapSquare) w kolejnosci XML (0/2, 1/2)", multiCheck.len === 2 && multiCheck.firstIsAnchor && multiCheck.secondInP && multiCheck.nths.join(",") === "0/2,1/2", JSON.stringify(multiCheck));
  await page.evaluate(async (idx) => {
    const imgs = docImageTargets(document.querySelector(".docx-preview-host")).filter((x) => x.paraIndex === idx);
    if (imgs[1]) await composeUi.imageEdit(idx, { action: "delete" }, false, imgs[1].img);
  }, multiCheck.idx);
  await idle(page);
  const leftAnc = await readAnchors(page);
  check("usuniecie 2. obrazu w tym samym akapicie zostawia 1. (.dwb-page-anchor) nietkniety", leftAnc.length === 1 && leftAnc[0].wrap === "wrapNone", JSON.stringify(leftAnc));

  // Cichy ruch (quiet: true) + pisanie w akapicie kotwicy: nowa pozycja musi przetrwać edycję tekstu!
  const cQuiet = await selectImg(0);
  await page.mouse.move(cQuiet.x, cQuiet.y);
  await page.mouse.down();
  await page.mouse.move(cQuiet.x + 28, cQuiet.y + 18, { steps: 5 });
  await page.mouse.up();
  await idle(page);
  const afterQuiet = (await readAnchors(page))[0];
  await page.evaluate(async () => {
    const anc = document.querySelector(".docx-preview-host .dwb-page-anchor");
    const p = anc?.__dwbAnchorP;
    if (!p) return;
    p.closest(".docx-edit-root")?.focus({ preventScroll: true });
    const r = document.createRange();
    r.selectNodeContents(p);
    r.collapse(false);
    const s = window.getSelection();
    s.removeAllRanges();
    s.addRange(r);
  });
  await page.keyboard.type("dopisany tekst");
  await page.evaluate(async () => {
    document.activeElement?.blur?.();
    if (typeof mergeInlineEditsIntoBytesNow === "function") await mergeInlineEditsIntoBytesNow();
  });
  await idle(page);
  const afterQuietEdit = (await readAnchors(page))[0];
  check("quiet save: pisanie w akapicie kotwicy zachowuje nowa pozycje obrazu", Math.abs(afterQuietEdit.xPt - afterQuiet.xPt) < 0.5 && Math.abs(afterQuietEdit.yPt - afterQuiet.yPt) < 0.5, JSON.stringify({ afterQuiet, afterQuietEdit }));

  // 7. Jedna wielostronicowa sekcja section.docx (bez podziału sekcji!): przepełnienie akapitami na 2. kartkę,
  //    przeciągnięcie obrazu na 2. kartkę, zapis → walidacja OOXML → ponowne otwarcie
  await page.evaluate(async () => {
    const host = document.querySelector(".docx-preview-host");
    const ps = [...host.querySelectorAll("section.docx > article > p")];
    const lastIdx = resolveParaIndex(ps[ps.length - 1]);
    const paras = Array.from({ length: 48 }, (_, k) => ({
      runs: [{ text: `Wiersz wypelniajacy ${k + 1} do przejscia na druga strone jednej sekcji dokumentu.` }],
      mark: true,
    }));
    await applyDocumentEdit({ op: "pasteParas", index: lastIdx, paras });
  });
  await idle(page);
  await page.evaluate(() => dwbPageBreaks.compute());
  await page.waitForTimeout(300);
  const sheetsInfo = await page.evaluate(() => {
    const secs = [...document.querySelectorAll(".docx-preview-host section.docx")];
    const guides = [...(secs[0]?.querySelectorAll(":scope > .dwb-page-margin-guide") || [])];
    return {
      secs: secs.length,
      guides: guides.map((g) => ({ top: parseFloat(g.style.top) || 0, h: parseFloat(g.style.height) || 0 })),
    };
  });
  check("pojedyncza wielostronicowa sekcja ma >= 2 kartki (.dwb-page-margin-guide)", sheetsInfo.secs === 1 && sheetsInfo.guides.length >= 2, JSON.stringify(sheetsInfo));

  // Przeciągnij obraz na 2. kartkę tej samej sekcji (celując w górną strefę 2. kartki)
  await selectImg(0);
  const dragP2 = await page.evaluate(() => {
    const im = document.querySelector(".docx-preview-host img");
    const ir = im.getBoundingClientRect();
    return { sx: ir.left + ir.width / 2, sy: ir.top + ir.height / 2 };
  });
  await page.mouse.move(dragP2.sx, dragP2.sy);
  await page.mouse.down();
  await page.mouse.move(dragP2.sx + 10, dragP2.sy + 15, { steps: 3 });
  // Przewiń widok na 2. kartkę tej samej sekcji w trakcie przeciągania i puść obraz na 2. kartce
  const dropP2 = await page.evaluate(() => {
    const sec = document.querySelector(".docx-preview-host section.docx");
    const g2 = sec.querySelectorAll(":scope > .dwb-page-margin-guide")[1];
    const vp = document.getElementById("docViewport");
    if (vp && g2) {
      const gr0 = g2.getBoundingClientRect();
      const vr = vp.getBoundingClientRect();
      vp.scrollTop += gr0.top - vr.top - 20;
    }
    const gr = g2.getBoundingClientRect();
    return { x: gr.left + gr.width * 0.45, y: gr.top + 280 };
  });
  await page.mouse.move(dropP2.x, dropP2.y, { steps: 10 });
  await page.mouse.up();
  await idle(page);
  await page.evaluate(() => dwbPageBreaks.compute());
  await page.waitForTimeout(250);

  const afterP2 = await readAnchors(page);
  const visualP2 = await page.evaluate(() => {
    const sec = document.querySelector(".docx-preview-host section.docx");
    const im = document.querySelector(".docx-preview-host img");
    const s = sec.getBoundingClientRect().width / sec.offsetWidth;
    const sr = sec.getBoundingClientRect();
    const ir = im.getBoundingClientRect();
    const g2 = sec.querySelectorAll(":scope > .dwb-page-margin-guide")[1];
    return {
      imTop: (ir.top - sr.top) / s,
      g2Top: g2 ? parseFloat(g2.style.top) : 0,
      paraIdx: resolveParaIndex(im.closest(".dwb-page-anchor")?.__dwbAnchorP || im.closest("p")),
    };
  });
  check("przeciagniecie na 2. kartke pojedynczej sekcji przepina kotwice i zostawia obraz na 2. kartce", afterP2[0]?.paraIndex > 5 && visualP2.g2Top > 500 && visualP2.imTop >= visualP2.g2Top - 5 && afterP2[0].yPt < 500, JSON.stringify({ afterP2: afterP2[0], visualP2 }));

  // Zapis do pliku → walidacja OOXML → ponowne otwarcie
  const savedArr = await page.evaluate(async () => Array.from(new Uint8Array(await buildDocumentForSave())));
  const savedBuf = Buffer.from(savedArr);
  const tmpFile = path.join(os.tmpdir(), `dwb-img-move-${ENGINE}-${Date.now()}.docx`);
  fs.writeFileSync(tmpFile, savedBuf);
  try {
    if (ooxml.available()) {
      const [vres] = ooxml.validate([tmpFile]);
      check("zapisany .docx przechodzi walidacje OOXML (0 bledow)", vres.ok && (!vres.errors || vres.errors.length === 0), (vres.errors || []).slice(0, 3).map(ooxml.short).join(" | "));
    } else {
      check("walidator OOXML pominiety (brak dotnet)", true);
    }

    // Ponowne otwarcie zapisanego pliku: obraz nadal na 2. stronie w tym samym miejscu
    await page.setInputFiles("#fileInput", tmpFile);
    await idle(page);
    await page.evaluate(() => dwbPageBreaks.compute());
    await page.waitForTimeout(300);
    const reopenedP2 = await page.evaluate(() => {
      const secs = [...document.querySelectorAll(".docx-preview-host section.docx")];
      const im = document.querySelector(".docx-preview-host img");
      const sec = im?.closest("section.docx");
      if (!sec || !im) return null;
      const s = sec.getBoundingClientRect().width / sec.offsetWidth;
      const sr = sec.getBoundingClientRect();
      const ir = im.getBoundingClientRect();
      const g2 = sec.querySelectorAll(":scope > .dwb-page-margin-guide")[1];
      return { secIdx: secs.indexOf(sec), imTop: (ir.top - sr.top) / s, g2Top: g2 ? parseFloat(g2.style.top) : 0 };
    });
    check("po zapisie i ponownym otwarciu obraz zostaje na 2. stronie w tym samym miejscu", reopenedP2 && Math.abs(reopenedP2.imTop - visualP2.imTop) < 3, JSON.stringify({ visualP2, reopenedP2 }));

    // 8. Podgląd wydruku: obraz blisko lewego marginesu (wrapSquare) widoczny i nieprzycięty przez .pp-clip
    await selectImg(0);
    await page.click(".image-card .ic-wrap");
    await page.waitForSelector(".compose-pop-wrap");
    await page.click('.compose-pop-wrap [data-wrap="square"]');
    await idle(page);
    const nearEdge = await selectImg(0);
    const secLeftScreen = await page.evaluate(() => document.querySelector(".docx-preview-host img").closest("section.docx").getBoundingClientRect().left);
    await page.mouse.move(nearEdge.x, nearEdge.y);
    await page.mouse.down();
    await page.mouse.move(nearEdge.x - 15, nearEdge.y, { steps: 3 });
    await page.mouse.move(secLeftScreen + nearEdge.w / 2 + 8, nearEdge.y, { steps: 8 });
    await page.mouse.up();
    await idle(page);

    await page.evaluate(() => dwbPrint.open());
    await page.waitForSelector(".pp-sheet", { timeout: 15000 });
    await page.waitForTimeout(400);
    const ppCheck = await page.evaluate(() => {
      const sheets = [...document.querySelectorAll(".pp-sheet")];
      const sheet2 = sheets[1];
      const hoisted = sheet2?.querySelector(":scope > .dwb-anchor-abs img, :scope > .dwb-page-anchor img");
      const r = hoisted?.getBoundingClientRect();
      const sr = sheet2?.getBoundingClientRect();
      const inClipVisible = [...(sheet2?.querySelectorAll(".pp-clip img") || [])].filter((im) => getComputedStyle(im.closest(".dwb-anchor-abs") || im).display !== "none").length;
      return { sheets: sheets.length, hoisted: !!hoisted, w: r?.width || 0, h: r?.height || 0, leftInSheet: r && sr ? r.left - sr.left : null, inClipVisible };
    });
    check("Podglad wydruku: obraz przy krawedzi kartki na 2. stronie, poza .pp-clip i bez duplikatu", ppCheck.sheets >= 2 && ppCheck.hoisted && ppCheck.w > 20 && ppCheck.h > 20 && ppCheck.inClipVisible === 0, JSON.stringify(ppCheck));
    await page.evaluate(() => dwbPrint.close());
    await page.waitForTimeout(200);

    // 9. Telefon 390 px: niezaznaczony obraz przepuszcza dotyk/przewijanie, zaznaczony ma touch-action:none
    const mobCtx = await browser.newContext({ serviceWorkers: "block", viewport: { width: 390, height: 844 }, hasTouch: true, isMobile: true });
    await mobCtx.addInitScript(() => {
      sessionStorage.setItem("introPlayed", "true");
      window.__dwbAutoDialog = "accept";
    });
    const mPage = await mobCtx.newPage();
    mPage.on("pageerror", (e) => errors.push(`mobile: ${e.message}`));
    await mPage.goto(APP_URL, { waitUntil: "load" });
    await mPage.evaluate(() => document.getElementById("heroSplash")?.remove());
    await mPage.setInputFiles("#fileInput", tmpFile);
    await idle(mPage);
    await mPage.evaluate(async () => {
      if (typeof appFrame !== "undefined") appFrame.setReadOnly(false);
      if (typeof setViewLayoutPref === "function") await setViewLayoutPref("desktop");
    });
    await idle(mPage);
    const mobUnselected = await mPage.evaluate(() => {
      const im = document.querySelector(".docx-preview-host img");
      return im ? { movable: im.classList.contains("img-movable"), ta: getComputedStyle(im).touchAction } : null;
    });
    check("telefon 390 px: niezaznaczony obraz pływajacy nie blokuje przewijania (brak touch-action:none)", mobUnselected && !mobUnselected.movable && mobUnselected.ta !== "none", JSON.stringify(mobUnselected));

    await mPage.evaluate(() => {
      const im = document.querySelector(".docx-preview-host img");
      im?.scrollIntoView({ block: "center" });
      im?.click();
    });
    await mPage.waitForSelector(".image-card", { timeout: 10000 });
    const mobSelected = await mPage.evaluate(() => {
      const im = document.querySelector(".docx-preview-host img");
      return im ? { movable: im.classList.contains("img-movable"), ta: getComputedStyle(im).touchAction } : null;
    });
    check("telefon 390 px: zaznaczony obraz pływajacy dostaje img-movable i touch-action:none", mobSelected && mobSelected.movable && mobSelected.ta === "none", JSON.stringify(mobSelected));
    // Rzeczywisty gest touch pointerdown/pointermove/pointerup na zaznaczonym obrazie przesuwa go
    const beforeMob = (await readAnchors(mPage))[0];
    await mPage.evaluate(() => {
      const im = document.querySelector(".docx-preview-host img");
      const r = im.getBoundingClientRect();
      const sx = r.left + r.width / 2, sy = r.top + r.height / 2;
      im.dispatchEvent(new PointerEvent("pointerdown", { bubbles: true, cancelable: true, pointerId: 7, pointerType: "touch", button: 0, clientX: sx, clientY: sy }));
      window.dispatchEvent(new PointerEvent("pointermove", { bubbles: true, cancelable: true, pointerId: 7, pointerType: "touch", button: 0, clientX: sx + 10, clientY: sy + 10 }));
      window.dispatchEvent(new PointerEvent("pointermove", { bubbles: true, cancelable: true, pointerId: 7, pointerType: "touch", button: 0, clientX: sx + 34, clientY: sy + 24 }));
      window.dispatchEvent(new PointerEvent("pointerup", { bubbles: true, cancelable: true, pointerId: 7, pointerType: "touch", button: 0, clientX: sx + 34, clientY: sy + 24 }));
    });
    await idle(mPage);
    const afterMob = (await readAnchors(mPage))[0];
    check("telefon 390 px: gest dotyku na zaznaczonym obrazie przesuwa go i zapisuje pozycje", afterMob && beforeMob && (Math.abs(afterMob.xPt - beforeMob.xPt) > 5 || Math.abs(afterMob.yPt - beforeMob.yPt) > 5), JSON.stringify({ beforeMob, afterMob }));
    await mobCtx.close();
  } finally {
    try { fs.unlinkSync(tmpFile); } catch (_) { /* ignore */ }
  }

  check("bez bledow strony", !errors.length, errors.join(" | "));
  await browser.close();

  let failed = 0;
  for (const r of results) {
    console.log(`${r.ok ? "[OK]" : "[FAIL]"} ${r.name}${!r.ok && r.detail ? `\n   ${r.detail}` : ""}`);
    if (!r.ok) failed++;
  }
  console.log(`\n[${ENGINE}] ${results.length - failed}/${results.length} ${failed ? "FAIL" : "OK"}`);
  process.exit(failed ? 1 : 0);
})().catch((e) => {
  console.error(e);
  process.exit(1);
});
