// @ts-check
// Czynność jeszcze trwa, a w aplikacji jest już inny dokument (otwarty, zamknięty, nowy): nic z niej nie może trafić do
// nowego pliku ani na jego listę Cofnij. Gdy ręczna czynność przepadła, człowiek dostaje jeden dymek.
// ONLY=słowo — tylko pasujące czynności, ENGINE=webkit — jedna przeglądarka.
import { readFileSync } from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";
import pw from "playwright";
import "../evaluate-reply.cjs";

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../..");
const SAMPLES = path.join(ROOT, "docs/samples");
const PHOTO = path.join(ROOT, "docs/testerzy/zdjecie-testowe.jpg");
const MOVED = "Nie dokończono: w trakcie otwarto inny plik albo zamknięto dokument";
const engines = /** @type {("chromium" | "webkit")[]} */ (process.env.ENGINE ? [process.env.ENGINE] : ["chromium", "webkit"]);

// slow: funkcja apki, która ten jeden raz (za `skip` wywołaniami) trwa 700 ms — wtedy zmieniamy dokument
// quiet: praca w tle, bez dymka; before: przygotowanie; after: dodatkowe sprawdzenie w nowym dokumencie (prawda = dobrze)
/** @type {{ name: string, run: string, slow: string, skip?: number, before?: string, after?: string, quiet?: boolean }[]} */
const ACTIONS = [
  { name: "spis treści, drugi przebieg", slow: "dwbPageBreaks.compute", skip: 1, run: `composeUi.insertToc()` },
  { name: "spis treści, liczenie stron", slow: "dwbPageBreaks.compute", run: `composeUi.insertToc()` },
  { name: "spis treści, wpisanie numerów stron", slow: "buildPatchedDocx", skip: 1, run: `composeUi.insertToc()` },
  { name: "nagłówek i stopka", slow: "readHeaderFooterState", run: `composeUi.openHeaderFooterForm()`, after: `!document.querySelector(".compose-pop-hf")` },
  { name: "wstawienie obrazu", slow: "createImageBitmap", run: `composeUi.insertImageFile(__photo)` },
  { name: "wklejenie listy", slow: "buildPatchedDocx", run: `(() => { const dt = new DataTransfer(); dt.setData("text/html", "<h2>Wklejka</h2><ul><li>raz</li><li>dwa</li></ul>"); dt.setData("text/plain", "Wklejka raz dwa"); document.activeElement.dispatchEvent(new ClipboardEvent("paste", { clipboardData: dt, bubbles: true, cancelable: true })); })()` },
  { name: "zamień wszystkie", slow: "getDocumentXmlDom", before: `await ensureLazyFeature("find-replace"); searchQueryEl.value = "a"; document.getElementById("frReplace").value = "Q"`, run: `replaceFrAll()` },
  { name: "Korekta: popraw wszystko", slow: "extractParagraphTextsFromDocx", before: `await ensureLazyFeature("grammar"); grammarSpellEl.checked = false; await runGrammarScan(); grammarScan.hits.push({ id: "x", ruleId: "x", paraIndex: 0, fixedParagraph: "POPRAWKA" }); window.buildGrammarBatchItems = () => [{ index: 0, text: "POPRAWKA" }]`, run: `applyGrammarAll()` },
  { name: "Korekta: skan", slow: "scanDocument", before: `await ensureLazyFeature("grammar"); grammarSpellEl.checked = false`, run: `runGrammarScan()`, after: `!grammarScan` },
  { name: "Pola: skan", slow: "scanPlaceholders", before: `await ensureLazyFeature("placeholders")`, run: `phScanBtn.click()`, after: `!placeholderScan && !phFormEl.childElementCount` },
  { name: "Skróty: skan", slow: "scanSnippetTriggers", before: `await ensureLazyFeature("snippets-panel")`, run: `snScanBtn.click()`, after: `!snippetScan` },
  { name: "asystent AI", slow: "LocalAI.ensure", before: `focusParagraphAtOffset(0, 0); LocalAI.ensure = async () => true; LocalAI.generate = async () => "Tekst od asystenta"; await dwbRewrite.open()`, run: `document.querySelector('dialog[open] [data-mode="formal"]').click()`, after: `!document.querySelector("dialog[open]")` },
  { name: "akceptuj wszystkie zmiany", slow: "buildPatchedDocx", before: `await ensureLazyFeature("review"); await applyDocumentEdit({ op: "rewriteTracked", items: [{ index: 1, text: "Zmienione" }], author: "Test" })`, run: `rvApply({ action: "accept", ids: null })` },
  { name: "włączenie Sugerowania", slow: "getDocumentXmlDom", run: `dwbTrack.toggle()`, after: `!dwbTrack.isOn()` },
  { name: "przypis dolny", slow: "loadDocxZipCached", run: `composeUi.insertNote("footnote")` },
  { name: "tabela", slow: "buildPatchedDocx", run: `composeUi.insertTable(2, 2)` },
  { name: "poziom listy w kolejce", slow: "buildPatchedDocx", quiet: true, run: `applyInlineStructuralEdit({ op: "runStyle", ranges: [{ index: 0, start: 0, end: 3 }], emptyIndices: [], color: "#FF0000" })` },
  { name: "wpisany tekst dopisywany w tle", slow: "buildPatchedDocx", quiet: true, before: `document.execCommand("insertText", false, "Dopisane")`, run: `mergeInlineEditsIntoBytes()` },
  { name: "przerysowanie w tle", slow: "buildPatchedDocx", quiet: true, before: `document.execCommand("insertText", false, "Dopisane")`, run: `rerenderKeepingEdits()` },
];

const SHELL = `(() => {
  // wszystkie części pliku oprócz dat we właściwościach
  window.__parts = async (bytes) => { const z = await JSZip.loadAsync(bytes); const out = []; for (const n of Object.keys(z.files).sort()) if (!z.files[n].dir && !n.startsWith("docProps/")) out.push(n + "\\n" + await z.file(n).async("base64")); return out.join("\\n"); };
  window.__delay = (name, skip) => {
    const [a, b] = name.split(".");
    const own = b ? { LocalAI: () => LocalAI, dwbPageBreaks: () => dwbPageBreaks }[a]() : window, key = b || a, o = own[key];
    window.__slow = false;
    own[key] = async function (...x) { if (skip-- > 0) return o.apply(this, x); own[key] = o; window.__slow = true; await new Promise((r) => setTimeout(r, 700)); window.__slow = false; return o.apply(this, x); };
    window.__undelay = () => { own[key] = o; };
  };
  window.__toasts = [];
  new MutationObserver((l) => l.forEach((m) => m.addedNodes.forEach((n) => n.querySelector && window.__toasts.push(n.querySelector(".toast-msg")?.textContent)))).observe(document.getElementById("toastContainer"), { childList: true, subtree: true });
})()`;

let failed = 0;
for (const engine of engines) {
  const check = (/** @type {string} */ name, /** @type {boolean} */ ok, /** @type {unknown} */ info = "") => { if (!ok) failed++; console.log(`${ok ? "OK  " : "FAIL"} [${engine}] ${name}${ok ? "" : ` ${JSON.stringify(info)}`}`); };
  const wanted = (/** @type {string} */ name) => !process.env.ONLY || name.includes(process.env.ONLY);
  const browser = await pw[engine].launch();
  const context = await browser.newContext({ serviceWorkers: "block", locale: "pl-PL", viewport: { width: 1280, height: 900 } });
  await context.addInitScript(() => { sessionStorage.setItem("introPlayed", "true"); Object.assign(window, { __dwbAutoDialog: "accept" }); });
  const page = await context.newPage();
  /** @type {string[]} */ let errors = [];
  page.on("pageerror", (e) => errors.push(e.message));
  const js = (/** @type {string} */ code) => page.evaluate(code);
  const until = async (/** @type {string} */ code, max = 160) => { for (let i = 0; !(await js(code)); i++) { if (i > max) throw new Error(`nie doczekano: ${code}`); await page.waitForTimeout(50); } };
  const start = async () => { await page.goto(process.env.APP_URL || "http://127.0.0.1:7823/", { waitUntil: "load" }); await js(SHELL); };
  const pick = (/** @type {string} */ name) => page.setInputFiles("#fileInput", path.join(SAMPLES, name));
  const opened = async (/** @type {string} */ name) => { await until(`currentFileName === ${JSON.stringify(name)} && !!document.querySelector("section.docx p") && !inlineLocksPending`); await js(`dwbOpenDocs._idle()`); };
  const first = async (/** @type {string} */ name = "headings-sample.docx") => {
    await pick(name);
    await opened(name);
    await js(`appFrame.setReadOnly(false)`);
    await until(`!inlineLocksPending && !!document.querySelector(".docx-edit-root .docx-editable-p")`);
    await js(`focusParagraphAtOffset(1, 0)`);
  };
  // „zamknięcie, nowy dokument” idzie bez czekania na trwającą czynność — tak zamyka np. awaryjne czyszczenie
  /** @type {Record<string, () => Promise<unknown>>} */
  const CHANGE = {
    "inny plik": async () => { await pick("sample.docx"); await opened("sample.docx"); },
    "zamknięcie": () => js(`clearDocumentState()`),
    "nowy dokument": async () => { await js(`clearDocumentState()`); await js(`composeUi.createNew("blank")`); await until(`!!document.querySelector("section.docx p") && !inlineLocksPending`); },
  };
  const state = () => js(`(async () => ({ parts: originalFileBytes ? await __parts(await buildDocumentForSave()) : "", dirty: hasUnsavedChanges, undo: dwbUndo.canUndo(), track: dwbTrack.isOn() }))()`);

  /** @type {Record<string, any>} */
  const clean = {};
  for (const how of Object.keys(CHANGE)) { await start(); await first(); await CHANGE[how](); await page.waitForTimeout(300); clean[how] = await state(); }

  for (const a of ACTIONS.filter((x) => wanted(x.name))) for (const how of Object.keys(CHANGE)) {
    const label = `${a.name} / ${how}`;
    errors = [];
    try {
      await start();
      await first();
      if (a.run.includes("__photo")) await js(`fetch("docs/testerzy/zdjecie-testowe.jpg").then((r) => r.blob()).then((b) => { window.__photo = new File([b], "zdjecie.jpg", { type: "image/jpeg" }); })`);
      if (a.before) await js(`(async () => { ${a.before}; })()`);
      const before = await js(`__parts(originalFileBytes)`);
      await js(`__toasts.length = 0; __delay(${JSON.stringify(a.slow)}, ${a.skip || 0}); window.__done = false; Promise.resolve(${a.run}).catch(() => {}).finally(() => { window.__done = true; }); 0`);
      await until("window.__slow === true");
      await CHANGE[how]();
      await until("window.__slow === false && window.__done === true");
      await page.waitForTimeout(500); // spóźniona zmiana zdążyłaby wejść
      const now = await state();
      const told = await js(`__toasts.filter((x) => x === ${JSON.stringify(MOVED)}).length`);
      const extra = a.after ? await js(a.after) : true;
      const same = now.parts === clean[how].parts;
      // przy „innym pliku” czynność bywa dokończona u siebie, zanim plik się otworzy — wtedy bez dymka
      let kept = false;
      if (how === "inny plik") { await js(`dwbOpenDocs.switchTo(dwbOpenDocs.list().find((d) => !d.active).id)`); kept = (await js(`__parts(originalFileBytes)`)) !== before; }
      const tellOk = told === (a.quiet || kept ? 0 : 1);
      check(label, same && !now.dirty && !now.undo && !now.track && extra && tellOk && !errors.length, { same, dirty: now.dirty, undo: now.undo, track: now.track, extra, told, kept, errors });
    } catch (e) { check(label, false, String(e).slice(0, 200)); }
  }

  /** @type {[string, () => Promise<[boolean, unknown]>][]} */
  const MORE = [
    ["okno wyboru zdjęcia otwarte, a dokument zmieniony", async () => {
      await first();
      const [chooser] = await Promise.all([page.waitForEvent("filechooser"), js(`composeUi.pickImage()`)]);
      await CHANGE["inny plik"]();
      await chooser.setFiles(PHOTO);
      await until(`__toasts.includes(${JSON.stringify(MOVED)}) || hasUnsavedChanges`);
      const now = await state();
      return [now.parts === clean["inny plik"].parts && !now.undo, { undo: now.undo }];
    }],
    ["poprawki z listy Korekty nie zostają dla nowego dokumentu", async () => {
      await first();
      await js(`(async () => { await ensureLazyFeature("grammar"); grammarSpellEl.checked = false; await runGrammarScan(); grammarScan.hits = [{ id: "x", ruleId: "x", paraIndex: 0, start: 0, end: 1, fixedParagraph: "POPRAWKA", paragraphText: "a", match: "a", replacement: "b" }]; })()`);
      await CHANGE["inny plik"]();
      await js(`applyGrammarAll()`);
      const now = await state();
      return [now.parts === clean["inny plik"].parts && !(await js(`!!grammarScan`)), { undo: now.undo }];
    }],
    ["lista ułatwień dostępu znika razem z dokumentem", async () => {
      await first();
      await js(`(async () => { await ensureLazyFeature("grammar"); await renderA11y(); })()`);
      const had = await js(`a11yResultsEl.childElementCount`);
      await CHANGE["inny plik"]();
      const left = await js(`a11yResultsEl.childElementCount`);
      return [had > 0 && left === 0, { had, left }];
    }],
    ["zmiana zrobiona, gdy następny plik już się czyta, zostaje w swoim dokumencie", async () => {
      await first();
      await js(`__toasts.length = 0; __delay("ensureDocLibs", 0)`);
      await pick("sample.docx");
      await until("window.__slow === true");
      await js(`applyDocumentEdit({ op: "replace", find: "a", replace: "Q", all: true }); 0`);
      await opened("sample.docx");
      await page.waitForTimeout(300);
      const now = await state();
      const told = await js(`__toasts.filter((x) => x === ${JSON.stringify(MOVED)}).length`);
      await js(`dwbOpenDocs.switchTo(dwbOpenDocs.list().find((d) => !d.active).id)`);
      const kept = await js(`getDocumentXmlString(originalFileBytes).then((x) => hasUnsavedChanges && x.includes("Q") && !x.replace(/<[^>]+>/g, "").includes("a"))`);
      return [now.parts === clean["inny plik"].parts && !now.undo && !now.dirty && !told && kept, { undo: now.undo, dirty: now.dirty, told, kept }];
    }],
    ["Sugerowanie wyłączone, gdy następny plik już się czyta: nowy dokument nie dostaje cudzej bazy", async () => {
      await first();
      await js(`(async () => { await dwbTrack.start({ silent: true }); dwbTrack._state.author = "Test"; __delay("ensureDocLibs", 0); })()`);
      await pick("sample.docx");
      await until("window.__slow === true");
      await js(`dwbTrack.toggle(); 0`);
      await opened("sample.docx");
      await page.waitForTimeout(300);
      const base = await js(`!!dwbTrack.snapshot()`);
      await js(`appFrame.setReadOnly(false)`);
      await until(`!inlineLocksPending && !!document.querySelector(".docx-edit-root .docx-editable-p")`);
      await js(`applyDocumentEdit({ op: "replace", find: "a", replace: "Q", all: true })`);
      await js(`dwbUndo.undo()`);
      const now = await state();
      await js(`dwbOpenDocs.switchTo(dwbOpenDocs.list().find((d) => !d.active).id)`);
      const old = await js(`dwbTrack.isOn()`); // wyłączone w starej karcie, zanim nowy plik wszedł na wierzch
      return [!base && !now.track && now.parts === clean["inny plik"].parts && !old, { base, track: now.track, old }];
    }],
    ["Sugerowanie wyłączone, gdy nowy plik już się rysuje: poprawki nie liczą się względem starego", async () => {
      await first();
      await js(`(async () => { await dwbTrack.start({ silent: true }); dwbTrack._state.author = "Test"; __delay("renderDocxPreview", 0); })()`);
      await pick("sample.docx");
      await until("window.__slow === true");
      await js(`dwbTrack._state.on ? (dwbTrack.toggle(), 0) : 0`); // Ctrl+Shift+E: wyłącz
      await opened("sample.docx");
      await page.waitForTimeout(500);
      const base = await js(`!!dwbTrack.snapshot()`);
      const now = await state();
      return [!base && now.parts === clean["inny plik"].parts && !now.undo && !now.track, { base, same: now.parts === clean["inny plik"].parts, undo: now.undo, track: now.track }];
    }],
    ["wartości pól wpisane w panelu nie wypełniają nowego dokumentu", async () => {
      await first("sample.docx");
      await js(`(async () => { await ensureLazyFeature("placeholders"); await runPlaceholderScan(); phFormEl.querySelector("input").value = "ACME"; })()`);
      await page.setInputFiles("#fileInput", { name: "kopia.docx", mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document", buffer: readFileSync(path.join(SAMPLES, "sample.docx")) });
      await opened("kopia.docx");
      const left = await js(`({ pola: phFormEl.childElementCount, przycisk: !phFillBtn.disabled, status: phStatusEl.textContent })`);
      await js(`applyPlaceholderFill()`);
      const now = await state();
      return [now.parts === clean["inny plik"].parts && !now.undo && !left.pola && !left.przycisk && !left.status, { ...left, undo: now.undo }];
    }],
    ["lista trafień i stan skrótów znikają razem z dokumentem", async () => {
      await first();
      const seen = `({ trafienia: frPreviewEl.childElementCount, znajdz: frStatusEl.textContent, skroty: snStatusEl.textContent })`;
      await js(`(async () => { await ensureLazyFeature("find-replace"); await ensureLazyFeature("snippets-panel"); searchQueryEl.value = "a"; await runFindReplaceScan(); await runSnippetScan(); document.addEventListener("dwb:doc-replaced", () => { window.__left = ${seen}; }); })()`);
      const had = await js(seen);
      await CHANGE["inny plik"]();
      const left = await js(`window.__left`);
      return [had.trafienia > 0 && !!had.znajdz && !!had.skroty && !left.trafienia && !left.znajdz && !left.skroty, { had, left }];
    }],
    ["plik, który się nie otworzył, nie blokuje zmian w bieżącym", async () => {
      await first();
      await js(`(() => { const o = ensureDocLibs; window.ensureDocLibs = async () => { window.ensureDocLibs = o; window.__slow = true; await new Promise((r) => setTimeout(r, 700)); return false; }; window.__slow = false; })()`);
      await pick("sample.docx");
      await until("window.__slow === true");
      const n = await js(`applyDocumentEdit({ op: "replace", find: "a", replace: "Q", all: true })`);
      return [n > 0 && (await js(`currentFileName === "headings-sample.docx" && dwbUndo.canUndo()`)), { n }];
    }],
    ["Zapisz: plik na dysku i uchwyt zostają przy swoim dokumencie", async () => {
      await first();
      await js(`(() => { window.__disk = []; window.__h = { name: "stary.docx", kind: "file", queryPermission: async () => "granted", requestPermission: async () => "granted", getFile: async () => new File([], "stary.docx"), createWritable: async () => ({ write: async (b) => { window.__disk.push(b); }, close: async () => {}, abort: async () => {} }) }; fileHandle = window.__h; })()`);
      await js(`applyDocumentEdit({ op: "replace", find: "a", replace: "Q", all: true })`);
      await js(`__toasts.length = 0; __delay("buildDocumentForSaveNow", 0); window.__done = false; saveDocument().finally(() => { window.__done = true; }); 0`);
      await until("window.__slow === true");
      await CHANGE["nowy dokument"]();
      await until("window.__done === true");
      const now = await state();
      const s = await js(`({ wpisane: __disk.length, uchwyt: !!fileHandle, dymki: __toasts.filter((x) => x === ${JSON.stringify(MOVED)}).length })`);
      return [now.parts === clean["nowy dokument"].parts && !s.wpisane && !s.uchwyt && s.dymki === 1, s];
    }],
    ["Zapisz jako: nazwa i uchwyt nie trafiają do nowego dokumentu", async () => {
      await first();
      await js(`window.showSaveFilePicker = async () => { window.__slow = true; await new Promise((r) => setTimeout(r, 700)); window.__slow = false; return { name: "wybrany.docx", kind: "file", getFile: async () => new File([], "wybrany.docx"), createWritable: async () => ({ write: async () => { window.__wrote = true; }, close: async () => {}, abort: async () => {} }) }; }; window.__done = false; __toasts.length = 0; saveDocumentAs().finally(() => { window.__done = true; }); 0`);
      await until("window.__slow === true");
      await CHANGE["nowy dokument"]();
      await until("window.__done === true");
      const s = await js(`({ nazwa: currentFileName, uchwyt: !!fileHandle, wpisane: !!window.__wrote, dymki: __toasts.filter((x) => x === ${JSON.stringify(MOVED)}).length })`);
      return [s.nazwa !== "wybrany.docx" && !s.uchwyt && !s.wpisane && s.dymki === 1, s];
    }],
    ["zapis skończony po zamknięciu dokumentu: „Poprzednie wersje” mają zapisany plik i ten sprzed zapisu", async () => {
      const seen = [];
      for (const how of ["Zapisz", "Zapisz jako", "pobranie"]) {
        await start();
        await first();
        const name = `${how}.docx`;
        // plik na dysku ma inną treść niż otwarty: tylko kopia sprzed zapisu może ją jeszcze oddać
        await js(`(async () => {
          const old = new Uint8Array(await (await fetch("docs/samples/sample.docx")).arrayBuffer());
          const slowly = async () => { window.__slow = true; await new Promise((r) => setTimeout(r, 700)); window.__slow = false; };
          const h = { name: ${JSON.stringify(name)}, kind: "file", queryPermission: async () => "granted", requestPermission: async () => "granted", getFile: async () => new File([old], ${JSON.stringify(name)}), createWritable: async () => ({ write: slowly, close: async () => {}, abort: async () => {} }) };
          if (${how === "Zapisz"}) fileHandle = h;
          window.showSaveFilePicker = ${how === "pobranie"} ? undefined : async () => h;
          if (${how === "pobranie"}) { window.appPrompt = async () => ${JSON.stringify(name)}; window.downloadBytes = slowly; }
          await applyDocumentEdit({ op: "replace", find: "a", replace: "Q", all: true });
          window.__slow = false; window.__done = false;
          ${how === "Zapisz" ? "saveDocument" : "saveDocumentAs"}().finally(() => { window.__done = true; });
        })()`);
        await until("window.__slow === true");
        await CHANGE["nowy dokument"]();
        await until("window.__done === true");
        await js(`composeUi.insertTable(1, 1)`);
        seen.push(await js(`(async () => {
          await dwbVersions._idle();
          const tr = (await dwbComfort.db()).transaction("versions");
          const docs = await new Promise((ok) => { const q = tr.objectStore("versions").getAll(); q.onsuccess = () => ok(q.result); });
          return { kopie: docs.filter((d) => d.name === ${JSON.stringify(name)}).map((d) => d.list.map((v) => v.kind).join("+")).join("|"), obcy: !!dwbVersions.snapshot().id };
        })()`));
      }
      return [seen.every((s) => s.kopie === "before+save" && !s.obcy), seen];
    }],
    ["wpisany tekst nie trafia do pliku, który się właśnie otwiera", async () => {
      await first();
      await js(`document.execCommand("insertText", false, "Dopisane")`);
      await js(`__delay("renderDocxPreview", 0)`);
      await pick("sample.docx");
      await until("window.__slow === true");
      // do podmiany na wierzchu jest stary dokument: nazwa i treść zawsze z tego samego
      const during = await js(`buildDocumentForSave().then(getDocumentXmlString).then((x) => x.includes("Dopisane") !== (currentFileName === "headings-sample.docx"))`);
      await opened("sample.docx");
      const now = await state();
      return [!during && now.parts === clean["inny plik"].parts, { during }];
    }],
    ["szkic w tle: treść i nazwa z tego samego dokumentu", async () => {
      await first();
      const had = (await js(`dwbDrafts.recoverable()`)).length;
      await js(`applyDocumentEdit({ op: "replace", find: "a", replace: "Q", all: true })`);
      await js(`(() => { fileHandle = { name: "stary.docx", getFile: async () => { window.__slow = true; await new Promise((r) => setTimeout(r, 700)); window.__slow = false; return new File(["x"], "stary.docx"); } }; window.__slow = false; dwbDrafts.saveImmediately(); })()`);
      await until("window.__slow === true");
      await js(`clearDocumentState()`);
      await js(`composeUi.createNew("blank")`);
      await js(`dwbDrafts._flush()`);
      await page.waitForTimeout(900);
      const list = await js(`dwbDrafts.recoverable().then((l) => l.map((r) => r.fileName))`);
      return [list.length === had, { had, list }];
    }],
    ["seria zmian przerwana nową kartą: Cofnij w nowym dokumencie działa", async () => {
      await first();
      await js(`dwbUndo.group("undoOpEdit", () => new Promise((r) => setTimeout(r, 900))); 0`);
      await js(`clearDocumentState()`);
      await js(`composeUi.createNew("blank")`);
      await until(`!!document.querySelector("section.docx p") && !inlineLocksPending`);
      await js(`composeUi.insertTable(2, 2)`);
      return [await js(`dwbUndo.canUndo()`), ""];
    }],
  ];
  for (const [name, run] of MORE.filter(([n]) => wanted(n))) {
    errors = [];
    try { await start(); const [ok, info] = await run(); check(name, ok && !errors.length, { info, errors }); } catch (e) { check(name, false, String(e).slice(0, 200)); }
  }
  await browser.close();
}
console.log(failed ? `inny-plik: PADŁO ${failed}` : "inny-plik: OK");
process.exit(failed ? 1 : 0);
