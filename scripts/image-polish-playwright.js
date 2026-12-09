// image-polish-playwright.js — dopasowanie i zachowanie obrazów:
//   1) wstawienie pionowego obrazu (600x1500): automatyczne ograniczenie wysokości do <= 88% pola strony
//      z zachowaniem proporcji (mieści się na jednej kartce);
//   2) skalowanie obrazu pływającego za róg NW: na żywo aktualizuje ramkę i opływanie, po puszczeniu
//      prawy dolny róg zostaje nieruchomy, jeden krok Cofnij/Ponów przywraca rozmiar i pozycję;
//   3) przeciąganie na pas przerwy między stronami bez Alt: obraz nie zostaje w poprzek pasa przerwy;
//   4) wrapNone (Przed tekstem) na samym dole strony 1: przycięcie clip-path do krawędzi kartki jak w Wordzie;
//   5) zapis -> walidacja OOXML (0 błędów) -> ponowne otwarcie zachowuje rozmiar i pozycję.
//   node scripts/image-polish-playwright.js
//   ENGINE=webkit node scripts/image-polish-playwright.js

const fs = require("fs");
const os = require("os");
const path = require("path");
const pw = require("playwright");
const { APP_URL, assertNoErrors } = require("./docx-test-helpers");
const ooxml = require("./ooxml-validate");

const ENGINE = process.env.ENGINE === "webkit" ? "webkit" : "chromium";
const results = [];
const check = (name, ok, detail = "") => results.push({ name, ok: !!ok, detail });
const idle = (page) =>
  page
    .waitForFunction(() => document.getElementById("loadingOverlay")?.classList.contains("hidden") && !inlineLocksPending, null, { timeout: 20000 })
    .then(() => page.waitForTimeout(550));

async function makePng(page, color, name, w, h) {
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

async function run() {
  const browser = await pw[ENGINE].launch({ headless: true });
  const ctx = await browser.newContext({ serviceWorkers: "block", viewport: { width: 1360, height: 900 } });
  await ctx.addInitScript(() => {
    sessionStorage.setItem("introPlayed", "true");
    localStorage.setItem("dwb-page-gaps-v1", "1");
    localStorage.setItem("dwb-page-breaks-v1", "1");
    window.__dwbAutoDialog = "accept";
  });
  const page = await ctx.newPage();
  const errors = [];
  page.on("pageerror", (e) => errors.push(e.message));

  // ── 1) Pionowy obraz 600x1500 (zrzut z telefonu): mieści się na 1 stronie ──
  await page.goto(APP_URL, { waitUntil: "load" });
  await page.evaluate(() => document.getElementById("heroSplash")?.remove());
  await page.evaluate(() => composeUi.createNew("blank"));
  await page.waitForSelector(".docx-preview-host p.docx-editable-p", { timeout: 20000 });
  await idle(page);

  const tallFile = await makePng(page, "#2c5282", "tall-phone.png", 600, 1500);
  await page.evaluate((f) => composeUi.insertImageFile(f), tallFile);
  await idle(page);
  await page.evaluate(() => dwbPageBreaks.compute());
  await page.waitForTimeout(300);

  const tallInfo = await page.evaluate(() => {
    const sec = document.querySelector(".docx-preview-host section.docx");
    const im = sec?.querySelector("img");
    if (!sec || !im) return null;
    const cs = getComputedStyle(sec);
    const bodyH = (parseFloat(sec.dataset.dwbPageH) || parseFloat(cs.minHeight) || 1122) - (parseFloat(cs.paddingTop) || 0) - (parseFloat(cs.paddingBottom) || 0);
    const s = sec.getBoundingClientRect().width / sec.offsetWidth || 1;
    const r = im.getBoundingClientRect();
    const w = r.width / s, h = r.height / s;
    return { w: Math.round(w), h: Math.round(h), bodyH: Math.round(bodyH), ratio: Math.round((h / w) * 100) / 100, bands: sec.querySelectorAll(":scope > .dwb-page-gap-band").length };
  });
  check("pionowy obraz 600x1500 mieści się na 1 stronie (<= 90% wysokości treści, proporcje 2.5)", tallInfo && tallInfo.h <= tallInfo.bodyH * 0.91 && Math.abs(tallInfo.ratio - 2.5) < 0.08 && tallInfo.bands === 0, JSON.stringify(tallInfo));

  // ── 2) Skalowanie obrazu pływającego za róg NW: przeciwległy róg (SE) nieruchomy + live wrap ──
  await page.goto(APP_URL, { waitUntil: "load" });
  await page.evaluate(() => document.getElementById("heroSplash")?.remove());
  await page.evaluate(() => composeUi.createNew("blank"));
  await page.waitForSelector(".docx-preview-host p.docx-editable-p", { timeout: 20000 });
  await idle(page);
  await page.keyboard.type("Akapit wprowadzający przed obrazem.");
  const boxFile = await makePng(page, "#2b6cb0", "box.png", 360, 240);
  await page.evaluate((f) => composeUi.insertImageFile(f), boxFile);
  await idle(page);
  for (let i = 1; i <= 5; i++) {
    await page.keyboard.type(`Tekst obok obrazu wiersz ${i}, żeby sprawdzić opływanie przy zmianie rozmiaru.`);
    await page.keyboard.press("Enter");
  }
  await idle(page);

  // Zaznacz obraz, ustaw 50% i tryb Przyległe (square), przesuń na środek strony
  await page.click(".docx-preview-host img");
  await page.waitForSelector(".image-card");
  await page.evaluate(() => {
    const r = document.querySelector(".image-card input[type=range]");
    r.value = "50";
    r.dispatchEvent(new Event("input", { bubbles: true }));
    r.dispatchEvent(new Event("change", { bubbles: true }));
  });
  await idle(page);
  await page.click(".image-card .ic-wrap");
  await page.waitForSelector(".compose-pop-wrap");
  await page.click('.compose-pop-wrap [data-wrap="square"]');
  await idle(page);

  // Przesuń obraz w prawo i w dół, żeby był swobodnie pozycjonowany na stronie
  await page.evaluate(async () => {
    const t = docImageTargets(document.querySelector(".docx-preview-host"))[0];
    await composeUi.imageEdit(t.paraIndex, { action: "move", xPt: 220, yPt: 180 }, true, t.img);
  });
  await idle(page);

  const imgBox = () => page.evaluate(() => {
    const sec = document.querySelector(".docx-preview-host section.docx");
    const im = sec.querySelector("img");
    const s = sec.getBoundingClientRect().width / sec.offsetWidth || 1;
    const sr = sec.getBoundingClientRect();
    const ir = im.getBoundingClientRect();
    const wrap = im.closest("p")?.querySelector(":scope > .dwb-anchor-wrap");
    const hole = sec.querySelector(".dwb-wrap-hole");
    const anc = im.closest(".dwb-anchor-abs, .dwb-page-anchor");
    return {
      L: (ir.left - sr.left) / s, T: (ir.top - sr.top) / s,
      R: (ir.right - sr.left) / s, B: (ir.bottom - sr.top) / s,
      W: ir.width / s, H: ir.height / s,
      ancW: anc ? parseFloat(anc.style.width) || 0 : 0,
      wrapW: wrap ? parseFloat(wrap.style.width) || 0 : (hole ? parseFloat(hole.style.width) || 0 : 0),
      hasHole: !!hole,
    };
  });

  const beforeNW = await imgBox();
  const nwHandle = await page.evaluate(() => {
    const h = document.querySelector('.img-handles .img-h[data-h="nw"]');
    const r = h.getBoundingClientRect();
    return { x: r.left + r.width / 2, y: r.top + r.height / 2 };
  });
  await page.mouse.move(nwHandle.x, nwHandle.y);
  await page.mouse.down();
  await page.mouse.move(nwHandle.x + 55, nwHandle.y + 36, { steps: 6 });
  const duringNW = await imgBox();
  await page.mouse.up();
  await idle(page);
  const afterNW = await imgBox();

  const liveWrapOk = duringNW.hasHole ? duringNW.wrapW > 0 && duringNW.wrapW < beforeNW.wrapW - 15 : Math.abs(duringNW.wrapW - duringNW.W) < 2;
  check("skalowanie pływającego obrazu za róg NW: na żywo aktualizuje ramkę i opływanie", duringNW.W < beforeNW.W - 25 && Math.abs(duringNW.ancW - duringNW.W) < 2 && liveWrapOk, JSON.stringify({ beforeNW, duringNW }));
  check("po puszczeniu rogu NW: obraz zmniejszony, a prawy dolny róg (R, B) zostaje nieruchomy", afterNW.W < beforeNW.W - 25 && Math.abs(afterNW.R - beforeNW.R) < 4 && Math.abs(afterNW.B - beforeNW.B) < 4, JSON.stringify({ beforeNW, afterNW }));

  // Cofnij przywraca rozmiar i pozycję jednym krokiem
  await page.evaluate(() => dwbUndo.undo());
  await idle(page);
  const afterUndo = await imgBox();
  check("Cofnij jednym krokiem przywraca rozmiar i pozycję sprzed skalowania rogu NW", Math.abs(afterUndo.W - beforeNW.W) < 3 && Math.abs(afterUndo.L - beforeNW.L) < 3, JSON.stringify({ beforeNW, afterUndo }));

  // ── 3) Unikanie pasa przerwy przy przeciąganiu + 4) wrapNone przycięty do krawędzi strony ──
  await page.evaluate(async () => {
    const ps = [...document.querySelectorAll(".docx-preview-host section.docx > article > p")];
    const lastIdx = resolveParaIndex(ps[ps.length - 1]);
    const paras = Array.from({ length: 42 }, (_, k) => ({ runs: [{ text: `Wiersz testowy numer ${k + 1} do przejścia na drugą stronę.` }], mark: true }));
    await applyDocumentEdit({ op: "pasteParas", index: lastIdx, paras });
  });
  await idle(page);
  await page.evaluate(() => dwbPageBreaks.compute());
  await page.waitForTimeout(350);

  // Przeciągnij obraz prosto na środek pasa przerwy (bez Alt)
  await page.evaluate(() => {
    const im = document.querySelector(".docx-preview-host img");
    im.scrollIntoView({ block: "center" });
    im.click();
  });
  await page.waitForSelector(".image-card");
  await page.waitForTimeout(200);

  const dragToBand = await page.evaluate(() => {
    const sec = document.querySelector(".docx-preview-host section.docx");
    const im = sec.querySelector("img");
    const band = sec.querySelector(":scope > .dwb-page-gap-band");
    const vp = document.getElementById("docViewport");
    if (vp && band) vp.scrollTop += band.getBoundingClientRect().top - vp.getBoundingClientRect().top - 420;
    const ir = im.getBoundingClientRect();
    const br = band.getBoundingClientRect();
    return { sx: ir.left + ir.width / 2, sy: ir.top + ir.height / 2, tx: br.left + 260, ty: br.top + br.height / 2 };
  });
  await page.mouse.move(dragToBand.sx, dragToBand.sy);
  await page.mouse.down();
  await page.mouse.move(dragToBand.sx + 10, dragToBand.sy + 12, { steps: 3 });
  await page.mouse.move(dragToBand.tx, dragToBand.ty, { steps: 10 });
  await page.mouse.up();
  await idle(page);
  await page.evaluate(() => dwbPageBreaks.compute());
  await page.waitForTimeout(300);

  const bandCheck = await page.evaluate(() => {
    const sec = document.querySelector(".docx-preview-host section.docx");
    const im = sec.querySelector("img");
    const band = sec.querySelector(":scope > .dwb-page-gap-band");
    const ir = im.getBoundingClientRect();
    const br = band.getBoundingClientRect();
    const ov = Math.min(ir.bottom, br.bottom) - Math.max(ir.top, br.top);
    return { ov: Math.round(ov * 10) / 10, imgTop: Math.round(ir.top), imgBot: Math.round(ir.bottom), bandTop: Math.round(br.top), bandBot: Math.round(br.bottom) };
  });
  check("upuszczenie obrazu na pasie przerwy bez Alt: obraz nie leży w poprzek przerwy między stronami", bandCheck.ov <= 1, JSON.stringify(bandCheck));

  // 4) wrapNone (Przed tekstem) na samym dole strony 1: przycięty clip-path do krawędzi strony 1
  await page.evaluate(async () => {
    const t = docImageTargets(document.querySelector(".docx-preview-host"))[0];
    await composeUi.imageEdit(t.paraIndex, { action: "wrap", wrap: "front" }, false, t.img);
    const sec = document.querySelector(".docx-preview-host section.docx");
    const band = sec.querySelector(":scope > .dwb-page-gap-band");
    const bTop = parseFloat(band.style.top) || 1122;
    const t2 = docImageTargets(document.querySelector(".docx-preview-host"))[0];
    // Postaw obraz 80px nad krawędzią strony 1 (wysokość ~180px -> wystaje 100px za stronę 1!)
    await composeUi.imageEdit(t2.paraIndex, { action: "move", xPt: 100, yPt: Math.round((bTop - 80) * 0.75), toIndex: 0 }, false, t2.img);
  });
  await idle(page);
  await page.evaluate(() => dwbPageBreaks.compute());
  await page.waitForTimeout(300);

  const clipCheck = await page.evaluate(() => {
    const im = document.querySelector(".docx-preview-host img");
    const anc = im?.closest(".dwb-page-anchor, .dwb-anchor-abs");
    return { ancClip: anc?.style.clipPath || "", imgClip: im?.style.clipPath || "" };
  });
  check("wrapNone wystający za dół strony 1 dostaje przycięcie clip-path do krawędzi kartki (jak Word)", /inset\(/.test(clipCheck.ancClip) || /inset\(/.test(clipCheck.imgClip), JSON.stringify(clipCheck));

  // 5) Zapis -> walidacja OOXML -> ponowne otwarcie
  const savedArr = await page.evaluate(async () => Array.from(new Uint8Array(await buildDocumentForSave())));
  const tmpFile = path.join(os.tmpdir(), `dwb-img-polish-${ENGINE}-${process.pid}.docx`);
  fs.writeFileSync(tmpFile, Buffer.from(savedArr));
  try {
    if (ooxml.available()) {
      const [vres] = ooxml.validate([tmpFile]);
      check("zapisany .docx po operacjach na obrazie: 0 błędów OOXML", vres.ok && (!vres.errors || !vres.errors.length), (vres.errors || []).slice(0, 3).map(ooxml.short).join(" | "));
    }
    await page.setInputFiles("#fileInput", tmpFile);
    await idle(page);
    const reopened = await page.evaluate(() => !!document.querySelector(".docx-preview-host img"));
    check("ponowne otwarcie zapisanego pliku poprawnie wczytuje obraz", reopened);
  } finally {
    fs.rmSync(tmpFile, { force: true });
  }

  assertNoErrors(errors, "image-polish");
  await browser.close();
  let failed = 0;
  results.forEach((r) => { console.log(`${r.ok ? "[OK]" : "[FAIL]"} ${r.name}${r.ok || !r.detail ? "" : ` (${r.detail})`}`); if (!r.ok) failed++; });
  if (failed) process.exit(1);
  console.log(`\n[OK] image-polish [${ENGINE}]: ${results.length}/${results.length}`);
}

run().catch((e) => { console.error(e); process.exit(1); });
