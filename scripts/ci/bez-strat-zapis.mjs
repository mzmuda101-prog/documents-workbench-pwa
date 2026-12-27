// @ts-check
// Pisanie tuż po zapisie i w jego trakcie: strażnik spójności nie alarmuje fałszywie, na dysku jest to, co było na ekranie,
// a prawdziwa strata dalej wstrzymuje zapis. ONLY=słowo, ENGINE=webkit.
import { suite } from "../bez-strat-helpers.mjs";

await suite("bez-strat-zapis", async ({ page, js, until, idle, ready, edit, type, undoKey, test }) => {
  const open = async (src = "headings-sample") => {
    await js(`(async () => { const b = await (await fetch("docs/samples/${src}.docx")).arrayBuffer(); window.__h = __disk("umowa.docx", new Uint8Array(b)); await ingestFile(new File([b], "umowa.docx"), { handle: __h }); })()`);
    await ready("umowa.docx"); await edit();
    return js(`__screen()`);
  };
  const saveKey = () => page.keyboard.press("Control+s");
  const saves = async (/** @type {number} */ n) => { await until(`__h.saves >= ${n} || (window.__alarms || []).length > 0`); };
  const state = () => js(`(async () => ({ dysk: __h.written ? await __text(__h.written) : "", ekran: __screen(), zmiany: hasUnsavedChanges, alarmy: window.__alarms || [], saves: __h.saves }))()`);
  const short = (/** @type {any} */ s) => ({ ...s, dysk: s.dysk.slice(0, 100), ekran: s.ekran.slice(0, 100) });

  // funkcja apki, w której zapis (albo zmiana przed nim) stoi, gdy człowiek pisze dalej
  const WINDOWS = [
    ["plik się składa", "buildPatchedDocx"],
    ["strażnik sprawdza", "dwbSelfCheck"],
    ["plik zapisany, apka odświeża swoją kopię", "extractParagraphRunsFromDocx"],
  ];
  for (const [when, fn] of WINDOWS) for (const [what, act, want] of /** @type {[string, () => Promise<void>, string][]} */ ([
    ["litery", async () => { await type("Dwa. "); }, "Raz. Dwa. "],
    ["skasowanie tego, co właśnie się zapisuje", async () => { for (let i = 0; i < 5; i++) await page.keyboard.press("Backspace"); }, ""],
    ["litery i Cofnij", async () => { await type("Dwa. "); await undoKey(); }, null],
  ])) await test(`${when}, a człowiek dalej pracuje: ${what}`, async () => {
    const zero = await open();
    await type("Raz. ");
    await js(`__hold(${JSON.stringify(fn)})`);
    await saveKey();
    await until(`window.__at`);
    await act();
    await js(`__release()`);
    await saves(1); await idle(); await page.waitForTimeout(100);
    const a = await state();
    const honest = a.zmiany === (a.dysk !== a.ekran); // „niezapisane” dokładnie wtedy, gdy na dysku jest co innego
    if (!a.zmiany) return [!a.alarmy.length && honest && (want === null || a.ekran === want + zero), { a: short(a) }];
    await saveKey(); await saves(2); await idle();
    const b = await state();
    return [!b.alarmy.length && honest && a.dysk === `Raz. ${zero}` && b.dysk === b.ekran && !b.zmiany && (want === null || b.ekran === want + zero), { a: short(a), b: short(b) }];
  });
  await test("zapis w chwili, gdy zmiana jest już w pliku, a ekran dopiero się przerysowuje", async () => {
    await open();
    await type("Raz. ");
    await js(`__hold("renderDocxPreview")`);
    await js(`(() => { applyDocumentEdit({ op: "pageBreak", index: 1 }); })()`);
    await until(`window.__at`);
    await saveKey();
    await page.waitForTimeout(400);
    await js(`__release()`);
    await saves(1); await idle();
    const s = await state();
    return [!s.alarmy.length && s.saves === 1 && s.dysk === s.ekran && !s.zmiany, short(s)];
  });
  await test("zapis w trakcie Cofnij", async () => {
    const zero = await open();
    await type("Raz. "); await js(`mergeInlineEditsIntoBytes()`); await js(`dwbUndo.breakTyping()`); await type("Dwa. "); await js(`mergeInlineEditsIntoBytes()`);
    await js(`__hold("renderDocxPreview")`);
    await undoKey();
    await until(`window.__at`);
    await saveKey(); await page.waitForTimeout(400);
    await js(`__release()`);
    await saves(1); await idle();
    const s = await state();
    return [!s.alarmy.length && s.dysk === `Raz. ${zero}` && s.ekran === s.dysk && !s.zmiany, short(s)];
  });
  await test("zapis, dalsze pisanie, Cofnij: znika tylko to, co wpisane po zapisie", async () => {
    const zero = await open();
    await type("Raz. "); await saveKey(); await saves(1); await idle();
    await type("Dwa. "); await undoKey(); await idle();
    const a = await state();
    await undoKey(); await idle();
    const b = await state();
    await undoKey(true); await undoKey(true); await idle();
    const c = await state();
    return [a.ekran === `Raz. ${zero}` && !a.zmiany && b.ekran === zero && b.zmiany && c.ekran === `Raz. Dwa. ${zero}` && c.zmiany, { a: short(a), b: short(b), c: short(c) }];
  });
  await test("zdanie pisane bez przerwy, zapis co kilka liter", async () => {
    const zero = await open();
    const sentence = "Pchnąć w tę łódź jeża lub ośm skrzyń fig; 1. to nie lista, a 2. też nie. ";
    for (let i = 0; i < sentence.length; i++) { await type(sentence[i], 0); if (i % 6 === 3) await saveKey(); }
    await idle(); await until(`loadingOverlayEl.classList.contains("hidden")`); await page.waitForTimeout(200);
    const n = (await state()).saves; await type("Koniec. "); await saveKey(); await saves(n + 1); await idle();
    const s = await state();
    return [!s.alarmy.length && s.dysk === `${sentence}Koniec. ${zero}` && !s.zmiany, short(s)];
  });
  await test("prawdziwa strata tuż po zapisie i pisaniu dalej wstrzymuje zapis", async () => {
    await open();
    await type("Raz. "); await saveKey(); await saves(1);
    await type("Dwa. ");
    // zepsuta operacja: tekst wpisany na ekranie nie trafia do pliku
    await js(`(() => { const o = applyEditToXml; window.applyEditToXml = function (...a) { const r = o.apply(this, a); window.applyEditToXml = o; if (!r.xml.includes("Dwa.")) throw new Error("przykład nic nie zepsuł"); return { ...r, xml: r.xml.replace("Dwa.", "Dw") }; }; })()`);
    await saveKey(); await until(`(window.__alarms || []).length > 0`);
    const s = await state();
    return [s.alarmy.length === 1 && s.saves === 1 && !s.dysk.includes("Dw") && s.zmiany, short(s)];
  });
});
