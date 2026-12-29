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
});
