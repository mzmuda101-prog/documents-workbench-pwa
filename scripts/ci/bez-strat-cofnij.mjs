// @ts-check
// Szybkie klikanie: Cofnij i Ponów wciśnięte, gdy poprzedni krok jeszcze trwa, wykonują się po kolei razem z literami, a litery
// wpisane w trakcie zmiany układu strony trafiają tam, gdzie stał kursor. ONLY=słowo, ENGINE=webkit.
import { suite } from "../bez-strat-helpers.mjs";

await suite("bez-strat-cofnij", async ({ device, page, js, until, idle, open, type, undoKey, test }) => {
  // krok „treść w pliku” (przerysowanie) i na nim dwa kroki pisania; Cofnij zatrzymuje się w połowie
  const scene = async () => {
    await open("umowa.docx");
    const zero = await js(`__screen()`);
    await type("Raz. "); await js(`dwbUndo.breakTyping()`);
    await type("Dwa. "); await js(`mergeInlineEditsIntoBytes()`); await js(`dwbUndo.breakTyping()`);
    await type("Trzy. ");
    return zero;
  };
  // Cofnij staje na pierwszym oczekiwaniu, jeszcze przed zdjęciem kroku ze stosu
  const HOLD = `(() => { const o = dwbTextbox.settle; let go; const gate = new Promise((r) => { go = r; }); window.__at = false;
    dwbTextbox.settle = () => { dwbTextbox.settle = o; window.__at = true; return gate; }; window.__release = () => go(); })()`;
  const state = () => js(`(async () => ({ ekran: __screen(), plik: await __file(), zmiany: hasUnsavedChanges }))()`);
  /** @type {[string, (go: () => Promise<void>) => Promise<void>, string][]} */
  const CASES = [
    ["Cofnij, od razu Ponów", async () => { await undoKey(true); }, "Raz. Dwa. Trzy. "],
    ["Cofnij, od razu Cofnij", async () => { await undoKey(); }, "Raz. "],
    ["Cofnij, Cofnij, Ponów, Ponów", async () => { await undoKey(); await undoKey(true); await undoKey(true); }, "Raz. Dwa. Trzy. "],
    ["Cofnij, Ponów, litery", async () => { await undoKey(true); await type("Zażółć. "); }, "Raz. Dwa. Trzy. Zażółć. "],
    ["Cofnij, litery, Cofnij", async () => { await type("Gęśl. "); await undoKey(); }, "Raz. Dwa. "],
    ["Cofnij, litery, Cofnij, Ponów, litery", async () => { await type("Gęśl. "); await undoKey(); await undoKey(true); await type("Jaźń. "); }, "Raz. Dwa. Gęśl. Jaźń. "],
    ["Cofnij, litery, Ponów nie wskrzesza porzuconej gałęzi", async () => { await type("Gęśl. "); await undoKey(true); }, "Raz. Dwa. Gęśl. "],
  ];
  // iPad idzie tą samą drogą co telefon: tam tylko układ strony
  for (const [name, more, want] of device === "iPad" ? [] : CASES) await test(`w trakcie kroku: ${name}`, async () => {
    const zero = await scene();
    await js(HOLD);
    await undoKey();
    await until(`window.__at`);
    await more(async () => {});
    await js(`__release()`);
    await idle();
    const s = await state();
    return [s.ekran === want + zero && s.plik === want + zero && s.zmiany, { ekran: s.ekran.slice(0, 60), plik: s.plik.slice(0, 60), want }];
  });
  if (device === "komputer") await test("Cofnij w trakcie polecenia, które nic nie zmienia: cofa prawdziwy krok i nie zabiera Ponów", async () => {
    await open("umowa.docx");
    const zero = await js(`__screen()`);
    for (const w of ["Raz. ", "Dwa. ", "Trzy. "]) { await type(w); await js(`dwbUndo.breakTyping()`); }
    await undoKey(); await idle();
    await js(`__hold("buildPatchedDocx", (_b, e) => e.some((x) => x.op === "replace"))`);
    await js(`(() => { window.__n = null; applyDocumentEdit({ op: "replace", find: "nie ma takiego tekstu", replace: "x", regex: false, scope: "all" }).then((n) => { window.__n = n; }); })()`);
    await until(`window.__at`);
    await undoKey();
    await js(`__release()`); await until(`window.__n !== null`); await idle();
    const n = await js(`window.__n`), a = await state();
    await undoKey(true); await undoKey(true); await idle();
    const b = await state();
    return [n === 0 && a.ekran === `Raz. ${zero}` && b.ekran === `Raz. Dwa. Trzy. ${zero}`, { n, a: a.ekran.slice(0, 40), b: b.ekran.slice(0, 40) }];
  });
  if (device === "komputer") await test("strzałki na pasku: dwa szybkie kliknięcia Cofnij i dwa Ponów", async () => {
    const zero = await scene();
    await js(HOLD);
    await js(`(() => { undoBtn.click(); undoBtn.click(); redoBtn.click(); redoBtn.click(); })()`);
    await until(`window.__at`); await js(`__release()`); await idle();
    const s = await state();
    return [s.ekran === `Raz. Dwa. Trzy. ${zero}`, s.ekran.slice(0, 60)];
  });

  // ── układ strony ──
  for (const at of ["na początku", "w środku drugiego akapitu"]) await test(`litery wpisane w trakcie zmiany układu strony (${at})`, async () => {
    await open("umowa.docx");
    const paras = (await js(`__screen()`)).split("\n");
    const [i, k] = at === "na początku" ? [0, 0] : [1, 9];
    await js(`focusParagraphAtOffset(${i}, ${k})`);
    await type("Przed. ");
    await js(`__hold("renderDocxPreview")`);
    await js(`(() => { window.__done = false; setViewLayoutPref(getViewLayout() === "mobile" ? "desktop" : "mobile").then(() => { window.__done = true; }); })()`);
    await until(`window.__at`);
    await type("Zażółć gęślą jaźń. ");
    await page.keyboard.press("Enter");
    await type("Nowy. ");
    await undoKey();
    await type("Koniec. ");
    await js(`__release()`);
    await until(`window.__done`); await idle();
    await type("Dalej. "); // kursor dalej w tekście
    // Cofnij zabiera to, co wpisane po zmianie układu jednym ciągiem albo razem z „Przed.”: to ten sam krok pisania
    const [left, right] = [paras[i].slice(0, k), paras[i].slice(k)];
    const s = await state();
    const want = [...paras]; want[i] = `${left}Koniec. Dalej. ${right}`;
    return [s.ekran === want.join("\n") && s.plik === s.ekran && s.zmiany, { ekran: s.ekran.slice(0, 160), want: want.join("\n").slice(0, 160) }];
  });
  if (device === "komputer") await test("klik w układ strony na pasku: kursor zostaje, można pisać od razu", async () => {
    await open("umowa.docx");
    const zero = await js(`__screen()`);
    await js(`focusParagraphAtOffset(0, 0)`);
    await type("Raz. ");
    await page.click("#zoomNow");
    await page.click(".view-pop .view-layout-opt[aria-checked='false']");
    await type("Dwa. ", 0);
    await idle(); await page.waitForTimeout(300); await idle();
    await type("Trzy. ");
    const s = await state();
    return [s.ekran === `Raz. Dwa. Trzy. ${zero}` && s.plik === s.ekran, s.ekran.slice(0, 80)];
  });
  await test("zmiana układu, gdy kursor jest poza ekranem: widok zostaje na miejscu, a litera trafia do kursora", async () => {
    await open("umowa.docx");
    const zero = await js(`__screen()`);
    const flip = async () => { await js(`setViewLayoutPref(getViewLayout() === "mobile" ? "desktop" : "mobile")`); await idle(); await page.waitForTimeout(600); return js(`[captureDocScrollAnchor().index, pageZoom]`); };
    const round = async () => { await js(`(() => { docViewportEl.scrollTop = docViewportEl.scrollHeight / 3; })()`); await page.waitForTimeout(300); return String([await flip(), await flip()]); };
    // wzór: te same dwie zmiany bez kursora w tekście (pierwsza runda rozgrzewa: dochodzą odstępy stron)
    await js(`document.activeElement.blur()`); await round();
    const want = await round();
    await js(`focusParagraphAtOffset(0, 0)`); await page.waitForTimeout(600);
    const got = await round();
    await type("Raz. "); await idle();
    const s = await state();
    return [parseInt(want) > 3 && got === want && s.ekran === `Raz. ${zero}`, { want, got, ekran: s.ekran.slice(0, 60) }];
  });
  await test("trzy szybkie zmiany układu w trakcie pisania zdania", async () => {
    await open("umowa.docx");
    const zero = await js(`__screen()`);
    const sentence = "Pchnąć w tę łódź jeża lub ośm skrzyń fig, a potem spokojnie pisać dalej. ";
    for (let i = 0; i < sentence.length; i++) {
      if (i % 20 === 10) await js(`(() => { setViewLayoutPref(getViewLayout() === "mobile" ? "desktop" : "mobile"); })()`);
      await type(sentence[i], 0);
    }
    await idle();
    await until(`dwbUndo.changesSinceSave() > 0`);
    const s = await state();
    return [s.ekran === sentence + zero && s.plik === sentence + zero, s.ekran.slice(0, 120)];
  });
}, ["komputer", "telefon", "iPad"]);
