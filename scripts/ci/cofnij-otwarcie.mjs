// @ts-check
// Cofnij jeszcze trwa, a otwiera się inny plik albo dokument się zamyka: cofnięty stan nie może wejść do nowego pliku
// ani do karty, która wchodzi na wierzch.
import { readFileSync } from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";
import pw from "playwright";
import "../evaluate-reply.cjs";

const SAMPLES = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../../docs/samples");
let failed = 0;
for (const engine of /** @type {const} */ (["chromium", "webkit"])) {
  const check = (/** @type {string} */ name, /** @type {boolean} */ ok, /** @type {unknown} */ info) => { if (!ok) failed++; console.log(`${ok ? "OK  " : "FAIL"} [${engine}] ${name}${ok ? "" : ` ${JSON.stringify(info)}`}`); };
  const browser = await pw[engine].launch();
  const context = await browser.newContext({ serviceWorkers: "block", locale: "pl-PL", viewport: { width: 1280, height: 900 } });
  await context.addInitScript(() => { sessionStorage.setItem("introPlayed", "true"); Object.assign(window, { __dwbAutoDialog: "accept" }); });
  const page = await context.newPage();
  page.on("pageerror", (e) => { if (!e.message.includes("celowy")) check("bez błędów JavaScriptu", false, e.message); });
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

  // Druga karta z niezapisaną zmianą czeka pod spodem: po zamknięciu wierzchniej w trakcie Cofnij ma być nietknięta.
  const screen = () => js(`[...document.querySelectorAll("section.docx p")].map((p) => p.textContent).join("|")`);
  const twoTabs = async (/** @type {string} */ find) => {
    for (const [name, mark, what] of [["sample.docx", "Z", "a"], ["headings-sample.docx", "Q", find]]) {
      await page.setInputFiles("#fileInput", path.join(SAMPLES, name));
      await until(`currentFileName === ${JSON.stringify(name)} && !!document.querySelector("section.docx p")`);
      await js(`dwbOpenDocs._idle()`);
      await js(`appFrame.setReadOnly(false)`);
      await page.waitForSelector(".docx-edit-root .docx-editable-p");
      await js(`applyDocumentEdit({ op: "replace", find: "${what}", replace: "${mark}", all: true })`);
      if (mark === "Z") under = { screen: await screen(), file: await text() };
    }
  };
  let under = { screen: "", file: "" };
  for (const redraw of ["cały dokument", "same akapity"]) for (const [how, close] of [["krzyżyk", `document.querySelector("#closeDocBtn").click()`], ["bez czekania", `clearDocumentState()`]]) {
    await twoTabs(redraw === "cały dokument" ? "a" : "przykład z nagłówkami");
    await js(`(() => {
      window.askSaveChanges = async () => "discard";
      if (${redraw === "cały dokument"}) { const c = changedParagraphIndices; window.changedParagraphIndices = async () => { window.changedParagraphIndices = c; return null; }; }
      const o = renderDocxPreview; window.renderDocxPreview = async (...a) => { window.renderDocxPreview = o; window.__inPlace = a[1].classList.contains("dwb-pp-src"); window.__slow = true; await new Promise((r) => setTimeout(r, 900)); window.__slow = false; return o(...a); };
      dwbUndo.undo();
    })()`);
    await until("window.__slow === true");
    if ((await js("window.__inPlace")) !== (redraw === "same akapity")) check(`próba idzie właściwą drogą (${redraw})`, false, null);
    await js(close);
    await until(`window.__slow === false && !dwbUndo.isBusy() && currentFileName === "sample.docx" && !!document.querySelector("section.docx p")`);
    await js(`dwbOpenDocs._idle()`);
    await page.waitForTimeout(300); // spóźnione przerysowanie zdążyłoby wejść
    const now = { screen: await screen(), file: await text(), dirty: await js(`hasUnsavedChanges`), tabs: await js(`dwbOpenDocs.list().length`) };
    check(`zamknięcie w trakcie Cofnij (${redraw}, ${how}): następna karta nietknięta i dalej niezapisana`, now.screen === under.screen && now.file === under.file && now.dirty && now.tabs === 1, { ...now, screen: now.screen.slice(0, 60), file: now.file.slice(0, 60) });
    await js(`clearDocumentState()`);
  }

  // Litery wpisane w trakcie przerysowania i od razu otwarty inny plik: mają zostać w swoim dokumencie
  await page.setInputFiles("#fileInput", path.join(SAMPLES, "headings-sample.docx"));
  await until(`currentFileName === "headings-sample.docx" && !!document.querySelector("section.docx p")`);
  await js(`dwbOpenDocs._idle()`);
  await js(`appFrame.setReadOnly(false)`);
  await page.waitForSelector(".docx-edit-root .docx-editable-p");
  await js(`focusParagraphAtOffset(0, 0)`);
  await js(`(() => { const o = renderDocxPreview; window.renderDocxPreview = async (...a) => { window.renderDocxPreview = o; await new Promise((r) => setTimeout(r, 900)); return o(...a); }; pendingInlineCursor = { paraIndex: 0, offset: 0 }; reloadFromBytes(originalFileBytes); })()`);
  await page.keyboard.type("Trzymane");
  const held = await js(`typingHeld()`);
  await page.setInputFiles("#fileInput", path.join(SAMPLES, "sample.docx"));
  await until(`currentFileName === "sample.docx" && !!document.querySelector("section.docx p") && !typingHeld()`);
  await js(`dwbOpenDocs._idle()`);
  const inNew = (await text()).includes("Trzymane");
  await js(`dwbOpenDocs.switchTo(dwbOpenDocs.list().find((d) => !d.active).id)`);
  const inOld = (await text()).includes("Trzymane");
  check("litery wpisane w trakcie przerysowania zostają w swoim dokumencie", held && !inNew && inOld, { held, inNew, inOld });
  await js(`clearDocumentState()`);
  await js(`dwbOpenDocs._idle()`);
  await js(`clearDocumentState()`);

  // Cofnij, które się nie udało, nie blokuje otwarcia następnego pliku
  await page.setInputFiles("#fileInput", path.join(SAMPLES, "headings-sample.docx"));
  await until(`currentFileName === "headings-sample.docx" && !!document.querySelector("section.docx p")`);
  await js(`dwbOpenDocs._idle()`);
  await js(`applyDocumentEdit({ op: "replace", find: "a", replace: "Q", all: true })`);
  await js(`(() => { const o = dwbTextbox.settle; dwbTextbox.settle = () => { dwbTextbox.settle = o; return new Promise((r) => setTimeout(() => { const c = captureDocScrollAnchor; window.captureDocScrollAnchor = () => { window.captureDocScrollAnchor = c; throw new Error("celowy"); }; r(); }, 600)); }; dwbUndo.undo().then(() => { window.__undo = "ok"; }, () => { window.__undo = "blad"; }); })()`);
  await page.setInputFiles("#fileInput", path.join(SAMPLES, "sample.docx"));
  await page.waitForTimeout(2500);
  const failedUndo = await js(`({ cofnij: window.__undo, plik: currentFileName, karty: dwbOpenDocs.list().length })`);
  check("nieudane Cofnij nie blokuje otwarcia pliku", failedUndo.cofnij === "blad" && failedUndo.plik === "sample.docx" && failedUndo.karty === 2, failedUndo);

  // Dokument już widać, ale wczytywanie jeszcze się kończy (pierwszy plik rysuje się na miejscu): zmiana z tej chwili ma swój krok Cofnij
  for (let i = 0; i < 2; i++) { await js(`clearDocumentState()`); await js(`dwbOpenDocs._idle()`); }
  await js(`(() => { const o = readHeadingStyleClasses; window.readHeadingStyleClasses = async (...a) => { window.readHeadingStyleClasses = o; const r = await o(...a); await new Promise((done) => setTimeout(done, 900)); return r; }; window.__loaded = false; document.addEventListener("dwb:doc-loaded", () => { window.__loaded = true; }, { once: true }); })()`);
  await page.setInputFiles("#fileInput", { name: "wczesna.docx", mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document", buffer: readFileSync(path.join(SAMPLES, "headings-sample.docx")) });
  await until(`currentFileName === "wczesna.docx" && !!document.querySelector("section.docx p")`);
  const early = await js(`(async () => { const przed = !window.__loaded; return { przed, n: await applyDocumentEdit({ op: "replace", find: "a", replace: "Q", all: true }) }; })()`);
  await until("window.__loaded === true");
  await js(`dwbOpenDocs._idle()`);
  const steps = await js(`dwbUndo._debug().undo.length`);
  await js(`dwbUndo.undo()`);
  const undone = await text();
  check("zmiana zrobiona pod koniec wczytywania daje się cofnąć", early.n > 0 && early.przed && steps === 1 && undone === first, { ...early, steps, undone: undone.slice(0, 80) });
  await browser.close();
}
console.log(failed ? `cofnij-otwarcie: PADŁO ${failed}` : "cofnij-otwarcie: OK");
process.exit(failed ? 1 : 0);
