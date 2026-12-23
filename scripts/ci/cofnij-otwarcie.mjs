// @ts-check
// Cofnij jeszcze trwa, a otwiera się inny plik albo dokument się zamyka: cofnięty stan nie może wejść do nowego pliku.
import path from "node:path";
import { fileURLToPath } from "node:url";
import pw from "playwright";

const SAMPLES = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../../docs/samples");
let failed = 0;
for (const engine of /** @type {const} */ (["chromium", "webkit"])) {
  const check = (/** @type {string} */ name, /** @type {boolean} */ ok, /** @type {unknown} */ info) => { if (!ok) failed++; console.log(`${ok ? "OK  " : "FAIL"} [${engine}] ${name}${ok ? "" : ` ${JSON.stringify(info)}`}`); };
  const browser = await pw[engine].launch();
  const context = await browser.newContext({ serviceWorkers: "block", locale: "pl-PL", viewport: { width: 1280, height: 900 } });
  await context.addInitScript(() => { sessionStorage.setItem("introPlayed", "true"); Object.assign(window, { __dwbAutoDialog: "accept" }); });
  const page = await context.newPage();
  page.on("pageerror", (e) => check("bez błędów JavaScriptu", false, e.message));
  await page.goto(process.env.APP_URL || "http://127.0.0.1:7823/", { waitUntil: "load" });
  const js = (/** @type {string} */ code) => page.evaluate(code);
  // CSP apki nie wpuszcza waitForFunction z tekstem, a zmienne apki nie mają typów
  const until = async (/** @type {string} */ code) => { for (let i = 0; !(await js(code)); i++) { if (i > 200) throw new Error(`nie doczekano: ${code}`); await page.waitForTimeout(50); } };
  const text = () => js(`getDocumentXmlString(originalFileBytes).then((x) => x.replace(/<[^>]+>/g, ""))`);
  const undoSlowly = async () => {
    await js(`appFrame.setReadOnly(false)`);
    await page.waitForSelector(".docx-edit-root .docx-editable-p");
    await js(`applyDocumentEdit({ op: "replace", find: "a", replace: "Q", all: true })`);
    // Cofnij celowo wolne, jak przy dużym pliku albo słabym komputerze
    await js(`(() => { const o = changedParagraphIndices; window.changedParagraphIndices = async (...a) => { window.changedParagraphIndices = o; window.__slow = true; await new Promise((r) => setTimeout(r, 1200)); window.__slow = false; return o(...a); }; dwbUndo.undo(); })()`);
    await until("window.__slow === true");
  };

  await page.setInputFiles("#fileInput", path.join(SAMPLES, "headings-sample.docx"));
  await page.waitForSelector("section.docx p");
  const first = await text();
  await undoSlowly();
  await page.setInputFiles("#fileInput", path.join(SAMPLES, "sample.docx"));
  await until(`currentFileName === "sample.docx" && window.__slow === false && !dwbUndo.isBusy()`);
  await js(`dwbOpenDocs._idle()`);
  const want = await js(`fetch("docs/samples/sample.docx").then((r) => r.arrayBuffer()).then((b) => getDocumentXmlString(new Uint8Array(b))).then((x) => x.replace(/<[^>]+>/g, ""))`);
  const got = await text();
  check("otwarty plik ma swoją treść, nie cofnięty stan poprzedniego", got === want, got.slice(0, 80));
  await js(`dwbOpenDocs.switchTo(dwbOpenDocs.list().find((d) => !d.active).id)`);
  const back = await text();
  check("poprzedni dokument po powrocie na kartę jest cofnięty", back === first, back.slice(0, 80));

  await js(`dwbOpenDocs.list().filter((d) => !d.active).forEach((d) => dwbOpenDocs.closeTab(d.id))`);
  await undoSlowly();
  await js(`clearDocumentState()`);
  await until("window.__slow === false && !dwbUndo.isBusy()");
  const closed = await js(`({ plik: !!originalFileBytes, zmiany: hasUnsavedChanges, akapity: document.querySelectorAll("section.docx p").length })`);
  check("zamknięty dokument nie wraca po Cofnij", !closed.plik && !closed.zmiany && !closed.akapity, closed);
  await browser.close();
}
console.log(failed ? `cofnij-otwarcie: PADŁO ${failed}` : "cofnij-otwarcie: OK");
process.exit(failed ? 1 : 0);
