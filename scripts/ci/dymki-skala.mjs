// Dymek śledzonej zmiany (telefon) rośnie z przybliżeniem dokładnie tak jak karta komentarza.
import { createRequire } from "node:module";

const require = createRequire(import.meta.url);
const pw = require("playwright");
const { APP_URL } = require("../docx-test-helpers");

let failed = 0;
const check = (name, ok, detail) => { if (!ok) failed++; console.log(`${ok ? "OK  " : "FAIL"} ${name}${ok ? "" : ` — ${detail}`}`); };

const browser = await pw.webkit.launch();
for (const width of [390, 320]) {
  const context = await browser.newContext({ serviceWorkers: "block", viewport: { width, height: 844 }, isMobile: true, hasTouch: true });
  await context.addInitScript(() => sessionStorage.setItem("introPlayed", "true"));
  const page = await context.newPage();
  await page.goto(APP_URL, { waitUntil: "load" });
  await page.evaluate(() => { document.getElementById("heroSplash")?.remove(); setSidebarOpen(false); });
  await page.locator("#fileInput").setInputFiles("docs/samples/review-sample.docx");
  await page.waitForFunction(() => document.querySelector(".mk-change.is-compact") && !inlineLocksPending);

  const measure = async (zoom) => {
    await page.evaluate((z) => commitDocZoom(z), zoom);
    // karta komentarza liczy skalę sama; dymek zmiany otwieramy po niej (nachodzą na siebie)
    await page.evaluate(() => { dwbMargin.focusItem(null); composeUi.showCommentById(composeUi.commentRanges()[0].id); });
    await page.waitForSelector(".comment-card");
    // najpierw spokój: skala obu dymków przeliczona, a kursor postawiony przez kartę komentarza już obsłużony (margines robi to po 60 ms)
    await page.waitForFunction((z) => {
      const cards = [document.querySelector(".mk-change.is-compact"), document.querySelector(".comment-card")];
      return cards.every((el) => el && Math.abs(parseFloat(/** @type {HTMLElement} */ (el).style.getPropertyValue("--cc-z")) - z) < 0.001);
    }, zoom, { timeout: 10000 });
    await page.waitForTimeout(300);
    // jedno otwarcie, a pomiar chwilę później: dymek, który sam się zamyka, ma tu paść
    await page.evaluate(() => { dwbMargin.focusItem(dwbMargin._items().find((i) => i.kind === "change").key); });
    await page.waitForTimeout(300);
    return page.evaluate(() => {
      const card = document.querySelector(".mk-card.is-compact:not([hidden])");
      if (!card) throw new Error("dymek zmiany zamknął się sam");
      const px = (s) => parseFloat(getComputedStyle(document.querySelector(s)).fontSize);
      const r = card.getBoundingClientRect();
      return {
        comment: [px(".cc-head"), px(".cc-ro-note")],
        change: [px(".mk-card.is-compact:not([hidden]) .mk-who b"), px(".mk-card.is-compact:not([hidden]) .mk-row")],
        left: r.left, right: r.right, view: innerWidth,
      };
    });
  };
  const base = await measure(1);
  for (const zoom of [1.43, 2.5]) {
    const m = await measure(zoom);
    const ratios = [...m.comment.map((v, i) => v / base.comment[i]), ...m.change.map((v, i) => v / base.change[i])];
    check(`${width}px, ${zoom * 100}%: oba dymki w tej samej skali`, ratios.every((x) => Math.abs(x - zoom) < 0.02), JSON.stringify(ratios));
    check(`${width}px, ${zoom * 100}%: dymek zmiany mieści się w ekranie`, m.left >= 0 && m.right <= m.view, JSON.stringify(m));
  }
  await context.close();
}
await browser.close();
process.exit(failed ? 1 : 0);
