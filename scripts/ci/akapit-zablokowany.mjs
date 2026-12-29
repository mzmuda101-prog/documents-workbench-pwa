// Akapit z podziałem strony w środku (notes-sample.docx, „Koniec pierwszej części…”) i przypis z tabelą są tylko do odczytu. Stuknięcie na telefonie
// od razu mówi dlaczego, pisanie też, a treść i Cofnij zostają nietknięte. Zwykły akapit obok i Czytanie: bez wyjaśnień.
// Chromium i WebKit, telefon 390x844 i komputer.
import { createRequire } from "node:module";
import { fileURLToPath } from "node:url";

const { createTestPage, bootApp, waitDocReady } = createRequire(import.meta.url)("../docx-test-helpers.js");
const SAMPLE = fileURLToPath(new URL("../../docs/samples/notes-sample.docx", import.meta.url));
let failed = 0;

/** @param {string} engine @param {boolean} phone */
async function run(engine, phone) {
  const { browser, page, errors } = await createTestPage(phone ? { width: 390, height: 844 } : { width: 1280, height: 900 }, { engine, context: phone ? { isMobile: true, hasTouch: true } : {} });
  /** @param {string} name @param {boolean} ok @param {any} [detail] */
  const check = (name, ok, detail) => { if (!ok) failed++; console.log(`${ok ? "OK  " : "FAIL"} [${engine}, ${phone ? "telefon" : "komputer"}] ${name}${ok ? "" : ` ${JSON.stringify(detail)}`}`); };
  try {
    await bootApp(page);
    await page.setInputFiles("#fileInput", SAMPLE);
    await waitDocReady(page);
    const press = async (/** @type {string} */ start, inside = false) => {
      const at = await page.evaluate(async ([start, inside]) => {
        const p = [...document.querySelectorAll("section.docx > article p, ol.dwb-notes p")].find((x) => x.textContent?.trim().replace(/^\d+\s*/, "").startsWith(start));
        if (!p) throw new Error(`nie ma akapitu „${start}”`);
        p.scrollIntoView({ block: "center" });
        await new Promise((r) => setTimeout(r, 300));
        const r = document.createRange();
        r.selectNodeContents(p);
        const b = [...r.getClientRects()].filter((x) => x.width).at(-1);
        return b ? [inside ? b.left + b.width / 2 : b.right + 1, b.top + b.height / 2] : [0, 0];
      }, /** @type {const} */ ([start, inside]));
      if (phone) await page.touchscreen.tap(at[0], at[1]); else await page.mouse.click(at[0], at[1]);
      await page.waitForTimeout(300);
    };
    const look = () => page.evaluate(() => ({
      hint: document.querySelector(".cursor-hint.is-visible")?.textContent?.trim() || "",
      toasts: [...document.querySelectorAll(".toast:not(.out) .toast-msg")].map((x) => x.textContent),
      text: collectPreviewParagraphElements(docPreviewHost()).map((p) => p.textContent).join("¶"),
      undo: dwbUndo.canUndo(),
    }));
    for (const [what, start, key, inside] of /** @type {const} */ ([["podział strony", "Koniec pierwszej", "lockPageBreak", false], ["przypis z tabelą", "Kody finansowania", "lockNoteText", true]])) {
      const why = await page.evaluate((key) => t(key), key);
      await page.evaluate(() => appFrame.setReadOnly(true));
      await press(start, inside);
      check(`${what}, Czytanie: bez wyjaśnienia`, (await look()).hint === "", await look());
      await page.evaluate(() => appFrame.setReadOnly(false));
      await page.waitForTimeout(500);
      const before = await look();
      await press(start, inside);
      if (phone) {
        const s = await look();
        check(`${what}: stuknięcie mówi, czemu nie da się pisać`, s.hint === why, s);
        await page.keyboard.type("Q");
        check(`${what}: widoczna podpowiedź nie dubluje się dymkiem`, !(await look()).toasts.includes(why), await look());
        await page.waitForFunction(() => !document.querySelector(".cursor-hint.is-visible"), null, { timeout: 8000 });
      }
      await page.keyboard.type("QQ");
      await page.keyboard.press("Backspace");
      await page.waitForTimeout(200);
      const s = await look();
      check(`${what}: pisanie mówi, czemu litery nie wchodzą`, phone ? s.toasts.includes(why) : s.toasts.includes(why) || s.hint === why, s);
      check(`${what}: treść i Cofnij nietknięte`, s.text === before.text && !s.undo, s);
      await page.waitForFunction((why) => !document.querySelector(".cursor-hint.is-visible") && ![...document.querySelectorAll(".toast .toast-msg")].some((x) => x.textContent === why), why, { timeout: 30000 });
    }
    // otwarte okno albo podgląd wydruku: klawisze nie są dla dokumentu pod spodem
    await press("Koniec pierwszej");
    await page.waitForFunction(() => !document.querySelector(".cursor-hint.is-visible"), null, { timeout: 8000 });
    const quiet = await page.evaluate(() => {
      const why = t("lockPageBreak"), shown = () => [...document.querySelectorAll(".toast .toast-msg")].some((x) => x.textContent === why);
      const press = () => document.body.dispatchEvent(new KeyboardEvent("keydown", { key: " ", bubbles: true, cancelable: true }));
      const d = document.body.appendChild(document.createElement("dialog"));
      d.showModal(); press();
      const dialog = shown();
      d.remove();
      document.body.classList.add("pp-open"); press();
      const print = shown();
      document.body.classList.remove("pp-open"); press();
      return { dialog, print, after: shown() };
    });
    check("pod oknem i podglądem wydruku bez dymka", !quiet.dialog && !quiet.print && quiet.after, quiet);
    const why = await page.evaluate(() => t("lockPageBreak"));
    await page.waitForFunction((why) => ![...document.querySelectorAll(".toast .toast-msg")].some((x) => x.textContent === why), why, { timeout: 30000 });
    const before = await look();
    await press("Akapit bez przypisu");
    await page.keyboard.type("QQ");
    const plain = await look();
    check("zwykły akapit: litery wchodzą, bez wyjaśnień", plain.text === before.text.replace("zwykły tekst.", "zwykły tekst.QQ") && !plain.toasts.includes(why) && plain.hint === "", plain);
    check("bez błędów strony", !errors.length, errors);
  } finally { await browser.close(); }
}

await Promise.all(["chromium", "webkit"].flatMap((e) => [run(e, true), run(e, false)]));
if (failed) process.exit(1);
