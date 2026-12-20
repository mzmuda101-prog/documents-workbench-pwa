// quick-wheel-scroll-playwright.js — przewijanie długiego opisu w środku koła poleceń (app/quick-wheel.js).
//
// Opis, który nie mieści się w 4 wierszach środka koła (np. „Sugerowanie”, „Nagłówki”), przewija się: kółko myszy i touchpad
// (płynnie), dotyk (przeciągnięcie palcem w środku). Czcionka stoi, a przy krawędzi, za którą jest jeszcze tekst, opis zanika
// (data-fade="b" / "t" / "tb"). Przewijanie nie zamyka koła, nie zmienia ani nie uruchamia polecenia, strona pod spodem stoi,
// a krótki opis wygląda jak dawniej. „Ogranicz ruch” = przewijanie od razu. ENGINE=webkit — Safari.
const pw = require("playwright");
const path = require("path");
const { APP_URL } = require("./docx-test-helpers");

const ENGINE = process.env.ENGINE === "webkit" ? "webkit" : "chromium";
const SAMPLE = path.join(__dirname, "..", "docs", "samples", "przewodnik.docx");
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

async function boot(browser, { reduced = false } = {}) {
  const context = await browser.newContext({ serviceWorkers: "block", viewport: { width: 1280, height: 800 }, reducedMotion: reduced ? "reduce" : "no-preference" });
  await context.addInitScript(() => sessionStorage.setItem("introPlayed", "true"));
  const page = await context.newPage();
  const errors = [];
  page.on("pageerror", (e) => errors.push("pageerror: " + e.message));
  await page.goto(APP_URL, { waitUntil: "load" });
  await page.evaluate(() => { document.getElementById("heroSplash")?.remove(); localStorage.removeItem("dwb-quick-wheel-v1"); });
  await page.setInputFiles("#fileInput", [SAMPLE]);
  await page.waitForFunction(() => document.getElementById("loadingOverlay")?.classList.contains("hidden"), null, { timeout: 30000 });
  await page.evaluate(() => document.querySelectorAll(".toast").forEach((t) => t.remove()));
  await sleep(400);
  return { context, page, errors };
}

const openWheel = async (page) => { await page.mouse.move(700, 450); await page.mouse.down({ button: "middle" }); await sleep(60); await page.mouse.up({ button: "middle" }); await sleep(350); };
const geo = (page) => page.evaluate(() => { const r = document.querySelector(".qw-disc").getBoundingClientRect(); return { cx: (r.left + r.right) / 2, cy: (r.top + r.bottom) / 2, R: r.width / 2 }; });
const tip = (page) => page.evaluate(() => {
  const d = document.querySelector(".qw-tip-desc");
  return { on: document.querySelector(".qw-center").hasAttribute("data-tip"), top: Math.round(d.scrollTop), max: d.scrollHeight - d.clientHeight, fade: d.dataset.fade || "", active: document.querySelector(".qw-item[data-active]")?.dataset.id || "", open: document.querySelector(".qw")?.dataset.state, text: d.textContent,
    mask: getComputedStyle(d).maskImage || getComputedStyle(d).webkitMaskImage || "none", fs: getComputedStyle(d).fontSize, page: document.getElementById("docViewport")?.scrollTop ?? window.scrollY };
});
/** Najeżdża po kolei na 8 wycinków i zwraca kąt pierwszego, którego opis się nie mieści (long) albo mieści (short). */
async function findWedge(page, long) {
  const g = await geo(page);
  for (let i = 0; i < 8; i++) {
    const a = (i * Math.PI) / 4;
    await page.mouse.move(g.cx + 0.7 * g.R * Math.sin(a), g.cy - 0.7 * g.R * Math.cos(a), { steps: 3 });
    await sleep(520);
    const t = await tip(page);
    if (t.on && (t.max > 2) === long) return i;
  }
  return -1;
}
const hoverWedge = async (page, i) => { const g = await geo(page); const a = (i * Math.PI) / 4; await page.mouse.move(g.cx + 0.7 * g.R * Math.sin(a), g.cy - 0.7 * g.R * Math.cos(a), { steps: 3 }); };

async function run() {
  const browser = await pw[ENGINE].launch({ headless: true });
  const results = [];
  const check = (name, ok, detail = "") => results.push({ name, ok: !!ok, detail: typeof detail === "string" ? detail : JSON.stringify(detail) });
  const hist = (page) => page.evaluate(() => localStorage.getItem("dwb-quick-wheel-v1") || "");

  {
    const { context, page, errors } = await boot(browser);
    await openWheel(page);
    const shortI = await findWedge(page, false);
    let t = await tip(page);
    check("krótki opis: bez zanikania, od góry, kółko w środku niczego nie zmienia", shortI >= 0 && t.fade === "" && t.top === 0 && t.max <= 2, t);
    const g = await geo(page);
    const base = t;
    await page.mouse.wheel(0, 300); await sleep(300);
    t = await tip(page);
    check("krótki opis: kółko go nie rusza, koło otwarte, ten sam wycinek, tekst bez zmian", t.top === 0 && t.fade === "" && t.open === "open" && t.active === base.active && t.text === base.text && t.page === base.page, t);

    const longI = await findWedge(page, true);
    t = await tip(page);
    check("długi opis: widać go od góry, na dole zanika (maska), czcionka bez zmian", longI >= 0 && t.top === 0 && t.fade === "b" && t.mask !== "none" && t.fs === "10.5px", t);
    const long0 = t;
    const hist0 = await hist(page);
    const g2 = await geo(page);
    // kółko poza środkiem (na wycinku) nie przewija opisu
    await page.mouse.wheel(0, 100); await sleep(250);
    check("kółko poza środkiem nie przewija opisu", (await tip(page)).top === 0);
    // do środka: opis zostaje (nie znika razem z wycinkiem), kółko go przewija płynnie
    await page.mouse.move(g2.cx, g2.cy + 4, { steps: 4 }); await sleep(200);
    t = await tip(page);
    check("po wejściu kursora do środka opis zostaje i można go przewijać", t.on && t.active === long0.active && t.max > 2, t);
    await page.mouse.wheel(0, 30);
    await sleep(40);
    const mid = await tip(page);
    await sleep(500);
    t = await tip(page);
    check("kółko: przewija opis płynnie (po 40 ms jeszcze w drodze, potem na miejscu)", mid.top < t.top && t.top >= 25 && t.top <= 31 || (t.top > 0 && mid.top < t.top), { mid: mid.top, end: t.top });
    check("w środku przewiniętego opisu zanika z obu stron", (await (async () => { await page.mouse.wheel(0, 8); await sleep(400); const x = await tip(page); return x.fade === "tb" || x.fade === "t"; })()), await tip(page));
    await page.mouse.wheel(0, 2000); await sleep(700);
    t = await tip(page);
    check("do końca: widać ostatni wiersz, zanika tylko u góry", t.top === t.max && t.fade === "t", t);
    await page.mouse.wheel(0, -2000); await sleep(700);
    t = await tip(page);
    check("w górę do początku: zanika tylko na dole", t.top === 0 && t.fade === "b", t);
    check("przewijanie nie zamknęło koła, nie zmieniło wycinka, niczego nie uruchomiło, strona stoi",
      t.open === "open" && t.active === long0.active && (await hist(page)) === hist0 && t.page === long0.page, { t, hist0 });
    // touchpad: wiele małych zdarzeń
    for (let i = 0; i < 12; i++) { await page.mouse.wheel(0, 6); await sleep(16); }
    await sleep(500);
    t = await tip(page);
    check("touchpad (seria drobnych zdarzeń): opis przesunął się o ok. 72 px lub do końca", t.top >= Math.min(t.max, 60) - 2, t);
    // zmiana polecenia: nowy opis od góry
    const other = (longI + 3) % 8;
    await hoverWedge(page, other); await sleep(520);
    t = await tip(page);
    check("po zmianie polecenia opis nowego zaczyna się od góry", t.top === 0 && t.active !== long0.active, t);
    await page.keyboard.press("Escape"); await sleep(350);
    check("bez błędów strony", errors.length === 0, errors);
    await context.close();
  }

  // dotyk: przeciągnięcie palcem w środku
  {
    const { context, page, errors } = await boot(browser);
    await openWheel(page);
    const longI = await findWedge(page, true);
    await page.mouse.move(5, 5); await sleep(50);
    const g = await geo(page);
    const hist0 = await hist(page);
    const a = (longI * Math.PI) / 4;
    const ev = (type, x, y) => page.evaluate(([ty, xx, yy]) => (document.elementFromPoint(xx, yy) || document.body).dispatchEvent(new PointerEvent(ty, { pointerId: 7, pointerType: "touch", isPrimary: true, clientX: xx, clientY: yy, button: ty === "pointermove" ? -1 : 0, buttons: ty === "pointerup" ? 0 : 1, bubbles: true, cancelable: true })), [type, x, y]);
    await ev("pointerdown", g.cx + 0.7 * g.R * Math.sin(a), g.cy - 0.7 * g.R * Math.cos(a));
    await ev("pointermove", g.cx + 0.7 * g.R * Math.sin(a), g.cy - 0.7 * g.R * Math.cos(a));
    await sleep(520);
    let t = await tip(page);
    check("dotyk: palec na wycinku pokazuje długi opis", t.on && t.max > 2 && t.top === 0, t);
    await ev("pointermove", g.cx, g.cy + 14); await sleep(60);
    for (let k = 1; k <= 4; k++) { await ev("pointermove", g.cx, g.cy + 14 - k * 8); await sleep(30); }
    t = await tip(page);
    check("dotyk: przeciągnięcie palcem w górę przewija opis 1:1 (ok. 32 px lub do końca)", t.top >= Math.min(t.max, 30) - 2 && t.top <= Math.min(t.max, 34), t);
    await ev("pointerup", g.cx, g.cy - 18); await sleep(200);
    const t2 = await tip(page);
    check("dotyk: puszczenie palca w środku nie zamyka koła i niczego nie wybiera", t2.open === "open" && (await hist(page)) === hist0 && t2.top === t.top, t2);
    check("dotyk: bez błędów strony", errors.length === 0, errors);
    await context.close();
  }

  // ogranicz ruch: przewijanie od razu
  {
    const { context, page, errors } = await boot(browser, { reduced: true });
    await openWheel(page);
    const longI = await findWedge(page, true);
    const g = await geo(page);
    await page.mouse.move(g.cx, g.cy + 4, { steps: 4 }); await sleep(150);
    await page.mouse.wheel(0, 2000); await sleep(80);
    const t = await tip(page);
    check("ogranicz ruch: opis przeskakuje od razu na koniec (bez płynnego ruchu)", longI >= 0 && t.top === t.max && t.max > 2, t);
    check("ogranicz ruch: bez błędów strony", errors.length === 0, errors);
    await context.close();
  }

  await browser.close();
  let bad = 0;
  for (const r of results) { if (!r.ok) bad++; console.log(`${r.ok ? "OK  " : "FAIL"} ${r.name}${r.ok ? "" : "  -> " + r.detail}`); }
  console.log(`\nquick-wheel-scroll (${ENGINE}): ${results.length - bad}/${results.length}`);
  if (bad) process.exit(1);
}
run().catch((e) => { console.error(e); process.exit(1); });
