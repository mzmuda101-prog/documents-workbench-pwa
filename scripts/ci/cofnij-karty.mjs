// @ts-check
// Cofnij i Ponów zostają przy swojej karcie: przejście na inny dokument i z powrotem niczego z nich nie zabiera, a kroki
// jednego dokumentu nie trafiają do drugiego. ONLY=słowo — tylko pasujące przypadki, ENGINE=webkit — jedna przeglądarka.
import { suite } from "../bez-strat-helpers.mjs";

await suite("cofnij-karty", async ({ page, js, until, idle, pick, ready, open, edit, damaged, type, undoKey, tab, test }) => {
  const screen = () => js(`__screen()`);
  const file = () => js(`__file()`);
  const away = async () => { await pick("drugi.docx"); await ready("drugi.docx"); await tab("umowa.docx"); await edit(); };
  const undo = async (redo = false) => { await undoKey(redo); await idle(); };

  await test("pisanie, Enter i polecenie: po powrocie na kartę cofa się wszystko po kolei, a potem wraca", async () => {
    await open("umowa.docx");
    const steps = [await screen()];
    await type("Raz. "); await js(`dwbUndo.breakTyping()`); steps.push(await screen());
    await page.keyboard.press("Enter"); await idle(); await js(`dwbUndo.breakTyping()`); steps.push(await screen());
    await js(`applyDocumentEdit({ op: "replace", find: "a", replace: "Q", all: true })`); await idle(); steps.push(await screen());
    await js(`focusParagraphAtOffset(0, 0)`); await type("Dwa. "); steps.push(await screen());
    await away();
    const bad = [];
    const at = async (/** @type {number} */ i, /** @type {string} */ how) => { const e = await screen(), f = await file(); if (e !== steps[i] || f !== steps[i]) bad.push({ how, i, ekran: e.slice(0, 60), plik: f.slice(0, 60), ma: steps[i].slice(0, 60) }); };
    await at(4, "powrót");
    for (let i = 3; i >= 0; i--) { await undo(); await at(i, "Cofnij"); }
    const clean = await js(`({ zmiany: hasUnsavedChanges, cofnij: dwbUndo.canUndo() })`);
    await away(); // także Ponów
    for (let i = 1; i <= 4; i++) { await undo(true); await at(i, "Ponów"); }
    return [!bad.length && !clean.zmiany && !clean.cofnij && (await js(`hasUnsavedChanges && !dwbUndo.canRedo()`)), { bad, clean }];
  });
  await test("każda karta ma swoje kroki", async () => {
    await open("umowa.docx"); const a = await screen(); await type("Pierwszy. ");
    await open("drugi.docx", "sample.docx");
    const fresh = await js(`dwbUndo.canUndo()`), b = await screen(); await type("Drugi. ");
    await tab("umowa.docx"); await edit(); await undo(); const a2 = await screen();
    await tab("drugi.docx"); await edit(); const b1 = await screen(); await undo(); const b2 = await screen();
    return [!fresh && a2 === a && b1 === `Drugi. ${b}` && b2 === b && !(await js(`dwbUndo.canUndo()`)), { fresh, a2: a2.slice(0, 40), b1: b1.slice(0, 40), b2: b2.slice(0, 40) }];
  });
  await test("zapisane, potem zmienione: Cofnij po powrocie wraca do stanu z dysku i gasi „niezapisane”, dalej znów świeci", async () => {
    await js(`(async () => { const b = new Uint8Array(await (await fetch("docs/samples/headings-sample.docx")).arrayBuffer()); window.__d = __disk("umowa.docx", b); openDocumentFiles([{ file: await __d.getFile(), handle: __d }]); })()`);
    await ready("umowa.docx"); await edit();
    await type("Zapisane. "); await page.keyboard.press("Control+s"); await until(`__d.saves === 1`); await idle();
    const disk = await js(`__text(__d.written)`);
    await type("Nowe. ");
    await away();
    const was = await js(`hasUnsavedChanges`);
    await undo(); const saved = await js(`hasUnsavedChanges`), text = await screen();
    await undo(); const before = await js(`hasUnsavedChanges`);
    return [was && !saved && text === disk && before, { was, saved, before, text: text.slice(0, 50) }];
  });
  await test("litery wpisane, gdy drugi plik już się rysuje, też mają swój krok", async () => {
    await open("umowa.docx"); const zero = await screen();
    await js(`__hold("renderDocxPreview")`); await pick("drugi.docx"); await until(`window.__at`);
    await type("W trakcie. "); await js(`__release()`); await ready("drugi.docx");
    await tab("umowa.docx"); await edit();
    const kept = await screen(); await undo();
    return [kept === `W trakcie. ${zero}` && (await screen()) === zero, { kept: kept.slice(0, 40) }];
  });
  await test("Cofnij działa po powrocie na kartę w Sugerowaniu", async () => {
    await open("umowa.docx"); await js(`dwbTrack.toggle()`); await idle(); await edit(); const zero = await screen();
    await type("Propozycja. "); await away();
    const on = await js(`dwbTrack.isOn()`), kept = await screen(); await undo();
    return [on && kept === `Propozycja. ${zero}` && (await screen()) === zero && (await js(`dwbTrack.isOn()`)), { on, kept: kept.slice(0, 40), po: (await screen()).slice(0, 40) }];
  });
  await test("uszkodzona karta nie zabiera kroków dokumentu, który zostaje", async () => {
    await open("umowa.docx"); const zero = await screen(); await type("Praca. ");
    await js(`__toasts.length = 0`); await pick("zly.docx", await damaged("treść urwana w połowie")); await until(`__toasts.length > 0`); await idle();
    await undo();
    return [(await screen()) === zero, ""];
  });

  // ── pamięć: karta w tle trzyma najwyżej 50 MB kroków, a najnowsze zostają ──
  // plik z dużym obrazkiem: każde polecenie daje nowy plik tej wielkości; __kept = to, co karta zabrała ze sobą przy odejściu
  const LIMIT = 50e6;
  const big = async (/** @type {number} */ mb) => {
    await js(`(async () => {
      await ensureDocLibs();
      const make = async (n) => { const z = await JSZip.loadAsync(await (await fetch("docs/samples/headings-sample.docx")).arrayBuffer()), b = new Uint8Array(n); let x = 7; for (let i = 0; i < n; i++) { x = (x * 1103515245 + 12345) & 0x7fffffff; b[i] = x >> 16; } z.file("word/media/duzy.bin", b, { compression: "STORE" }); return z.generateAsync({ type: "uint8array" }); };
      window.__small = await make(10);
      const h = window.__d = __disk("umowa.docx", await make(${mb} * 1e6));
      const keep = dwbUndo.keep; dwbUndo.keep = () => { const k = keep(); window.__kept ||= k; return k; };
      openDocumentFiles([{ file: await h.getFile(), handle: h }]);
    })()`);
    await ready("umowa.docx"); await edit();
  };
  const change = async (/** @type {number} */ i) => { await js(`applyDocumentEdit({ op: "replace", find: ${JSON.stringify(i ? `Lokal${i - 1}` : "najmu")}, replace: "Lokal${i}", all: true })`); await idle(); };
  const memory = () => js(`(() => { const all = [...__kept.undo, ...__kept.redo], files = new Set(all.map((e) => e.state.at.bytes)); return { undo: __kept.undo.length, redo: __kept.redo.length, porzucone: all.filter((e) => e.redo?.length).length, MB: Math.round([...files].reduce((n, b) => n + b.byteLength, 0) / 1e5) / 10 }; })()`);
  await test("duży plik podmieniony na mały: odłożone Cofnij i Ponów mają razem najwyżej 50 MB, najnowsze kroki działają", async () => {
    await big(12);
    for (let i = 0; i < 6; i++) await change(i);
    await js(`dwbUndo.record("undoOpImage", () => {})`); await idle();
    await js(`reloadFromBytes(__small)`); await idle(); // jak po skasowaniu dużego obrazka: plik mały, kroki dalej duże
    await change(0);
    await undo(); await undo(); await undo();
    const before = await js(`dwbUndo._debug()`), was = await screen();
    await undo(true); const next = await screen(); await undo();
    await away();
    const m = await memory(), back = await screen();
    await undo(true); const redone = await screen();
    return [before.undo.length === 5 && before.redo.length === 3 && m.MB * 1e6 <= LIMIT && m.MB > 20 && m.undo > 0 && m.redo > 0 && back === was && redone === next, { before, m }];
  });
  await test("porzucone Ponów nie idzie z kartą", async () => {
    await open("umowa.docx");
    await js(`(() => { const keep = dwbUndo.keep; dwbUndo.keep = () => { const k = keep(); window.__kept ||= k; return k; }; })()`);
    for (let i = 0; i < 3; i++) await change(i);
    await undo(); await undo();
    await js(`focusParagraphAtOffset(0, 0)`); await type("Nowe. ");
    const top = await js(`dwbUndo.top().redo?.length || 0`);
    await away();
    const m = await memory();
    return [m.undo === 2 && m.redo === 0 && m.porzucone === 0, { m, top }];
  });
  await test("zapisany stan wypadł z Ponów przez limit: karta wie, że nie da się do niego wrócić", async () => {
    await big(20);
    for (let i = 0; i < 3; i++) await change(i);
    await page.keyboard.press("Control+s"); await until(`__d.saves === 1`); await idle();
    for (let i = 0; i < 3; i++) await undo();
    const before = await js(`dwbUndo._debug()`);
    await away();
    const m = await memory(), after = await js(`dwbUndo._debug()`), dirty = await js(`hasUnsavedChanges`);
    while (await js(`dwbUndo.canRedo()`)) await undo(true);
    return [before.savedPos === 3 && m.MB * 1e6 <= LIMIT && m.redo < 3 && m.redo > 0 && after.savedPos === -1 && dirty && (await js(`hasUnsavedChanges`)), { before, after, m, dirty }];
  });
});
