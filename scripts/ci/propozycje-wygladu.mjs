// @ts-check
// Wspólne pole szukania w pasku i w „Znajdź i zamień”, menu Tryb przy stukniętym przycisku (telefon), lupa na iPadzie w pionie.
import path from "node:path";
import { fileURLToPath } from "node:url";
import pw from "playwright";
import "../evaluate-reply.cjs";

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../..");
let failed = 0;
const check = (/** @type {string} */ name, /** @type {boolean} */ ok, /** @type {unknown} */ info) => { if (!ok) failed++; console.log(`${ok ? "OK  " : "FAIL"} ${name}${ok ? "" : ` ${JSON.stringify(info)}`}`); };
const browser = await pw.webkit.launch();
const open = async (/** @type {number} */ width, /** @type {number} */ height, touch = true) => {
  const context = await browser.newContext({ serviceWorkers: "block", locale: "pl-PL", viewport: { width, height }, screen: { width, height }, hasTouch: touch, isMobile: touch });
  await context.addInitScript(() => { sessionStorage.setItem("introPlayed", "true"); Object.assign(window, { __dwbAutoDialog: "accept" }); });
  const page = await context.newPage();
  page.setDefaultTimeout(8000);
  page.on("pageerror", (e) => check("bez błędów JavaScriptu", false, e.message));
  await page.goto(process.env.APP_URL || "http://127.0.0.1:7823/", { waitUntil: "load" });
  await page.evaluate(() => document.getElementById("heroSplash")?.remove());
  await page.setInputFiles("#fileInput", path.join(ROOT, "docs/samples/headings-sample.docx"));
  await page.waitForSelector("section.docx p");
  await page.waitForTimeout(800);
  return page;
};
const js = (/** @type {import("playwright").Page} */ p, /** @type {string} */ code) => p.evaluate(code);

// 1. jedno pole szukania w dwóch miejscach
let page = await open(1280, 900, false);
await js(page, `appFrame.setReadOnly(false)`);
await js(page, `dwbShortcuts.openReplace()`);
await page.waitForSelector("#frFind", { state: "visible" });
await page.fill("#frFind", "najemca");
check("fraza z panelu od razu w pasku", await page.inputValue("#searchQuery") === "najemca", await page.inputValue("#searchQuery"));
await page.press("#frFind", "Enter");
const pos = page.locator("#searchPos");
const waitPos = (/** @type {RegExp} */ re) => page.waitForFunction((s) => new RegExp(s).test(document.getElementById("searchPos")?.textContent || ""), re.source).then(() => true, () => false);
check("Enter w panelu szuka, licznik w pasku", await waitPos(/^1 \/ \d+$/), await pos.textContent());
await page.press("#frFind", "Enter");
check("drugi Enter: następne trafienie", await waitPos(/^2 \/ \d+$/), await pos.textContent());
await page.fill("#searchQuery", "czynsz");
check("fraza z paska od razu w panelu", await page.inputValue("#frFind") === "czynsz", await page.inputValue("#frFind"));
await page.press("#searchQuery", "Enter");
await waitPos(/^1 \/ \d+$/);
const xml = () => js(page, `buildDocumentForSave().then(getDocumentXmlString).then((x) => x.replace(/<[^>]+>/g, ""))`);
const before = await xml();
await page.fill("#frReplace", "opłata");
await page.click("#frReplaceAllBtn");
await page.waitForFunction(() => /opłata/i.test(document.querySelector("section.docx")?.textContent || ""));
const after = await xml();
check("Zamień wszystkie trafia do pliku", /opłata/i.test(after) && !/czynsz/i.test(after), after.slice(0, 80));
await js(page, `dwbUndo.undo()`);
check("Cofnij przywraca tekst", (await xml()) === before, "");
await page.context().close();

// 2. menu Tryb przy przycisku, w widocznym obszarze także z klawiaturą
for (const [w, h] of [[390, 844], [320, 640]]) {
  page = await open(w, h);
  for (const [name, sel, keyboard] of /** @type {const} */ ([["na dole", "#phIslandMode", false], ["u góry", "#phModeBtn", false], ["na dole, z klawiaturą", "#phIslandMode", true]])) {
    if (keyboard) await page.evaluate(() => Object.defineProperty(window.visualViewport, "height", { configurable: true, get: () => 380 }));
    const r = await page.evaluate((s) => {
      const b = /** @type {HTMLElement} */ (document.querySelector(s));
      b.click();
      const m = /** @type {HTMLElement} */ (document.querySelector(".compose-pop")), a = b.getBoundingClientRect();
      const top = parseFloat(m.style.top), left = parseFloat(m.style.left);
      return { gap: Math.max(a.top - top - m.offsetHeight, top - a.bottom), top, bottom: top + m.offsetHeight, left, right: left + m.offsetWidth };
    }, sel);
    check(`${w} px, Tryb ${name}: menu ${keyboard ? "nad klawiaturą" : "przy przycisku"}, całe na ekranie`, (keyboard ? r.bottom <= 380 : r.gap >= 0 && r.gap < 12 && r.bottom <= h) && r.top >= 0 && r.left >= 0 && r.right <= w, r);
    await page.evaluate((s) => /** @type {HTMLElement} */ (document.querySelector(s)).click(), sel);
  }
  await page.context().close();
}

// 3. iPad w pionie: lupa, dopóki nie ma frazy; w poziomie pole jak zwykle
const state = () => page.evaluate(() => ({ pole: document.querySelector(".doc-search")?.getBoundingClientRect().width || 0, strzalki: !!document.querySelector("#frNextBtn")?.getClientRects().length, fokus: document.activeElement?.id, licznik: document.getElementById("searchPos")?.textContent, widac: !!document.getElementById("searchPos")?.getClientRects().length }));
page = await open(820, 1180);
let s = await state();
check("iPad w pionie, bez frazy: sama lupa", s.pole > 30 && s.pole < 50 && !s.strzalki, s);
const off = await page.evaluate(() => {
  const [b, i] = [".doc-search", ".doc-search > svg"].map((q) => /** @type {Element} */ (document.querySelector(q)).getBoundingClientRect());
  return { x: i.x + i.width / 2 - b.x - b.width / 2, y: i.y + i.height / 2 - b.y - b.height / 2 };
});
check("lupa na środku przycisku", Math.abs(off.x) <= 0.5 && Math.abs(off.y) <= 0.5, off);
await page.keyboard.press("ControlOrMeta+f");
await page.waitForTimeout(400);
s = await state();
check("⌘F rozwija pole i ustawia w nim kursor", s.pole > 150 && s.fokus === "searchQuery", s);
await page.keyboard.type("najemca");
await page.keyboard.press("Enter");
await waitPos(/^1 \/ \d+$/);
await page.evaluate(() => /** @type {HTMLElement} */ (document.activeElement)?.blur());
s = await state();
check("fraza, licznik i strzałki zostają po wyjściu z pola", s.pole > 150 && s.strzalki && s.widac && /^1 \/ \d+$/.test(s.licznik || ""), s);
await page.fill("#searchQuery", "");
await page.evaluate(() => /** @type {HTMLElement} */ (document.activeElement)?.blur());
await page.locator(".doc-search").tap();
s = await state();
check("po wyczyszczeniu lupa, stuknięcie ją rozwija", s.pole > 150 && s.fokus === "searchQuery", s);
await page.context().close();
page = await open(1180, 820);
s = await state();
check("iPad w poziomie: pole bez zmian", s.pole > 200 && s.strzalki, s);

await browser.close();
console.log(failed ? `propozycje-wygladu: PADŁO ${failed}` : "propozycje-wygladu: OK");
process.exit(failed ? 1 : 0);
