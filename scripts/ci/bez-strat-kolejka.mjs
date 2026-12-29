// @ts-check
// Praca w chwili, gdy dokument właśnie się przerysowuje (zmiana układu strony, Cofnij, polecenie): wklejanie, wycinanie, składane
// litery, autokorekta, kasowanie z klawiatury ekranowej, pisanie w przypisie i wolny telefon. Nic nie ginie i nic nie wchodzi
// do innego dokumentu. ONLY=słowo, ENGINE=webkit.
import { suite } from "../bez-strat-helpers.mjs";
import notesDoc from "../notes-doc-helpers.js";

await suite("bez-strat-kolejka", async ({ engine, page, js, until, idle, pick, ready, edit, open, type, undoKey, duringLayout, test }) => {
  const key = (/** @type {string} */ k) => page.keyboard.press(k);
  const paste = (/** @type {string} */ text) => js(`__clip("paste", ${JSON.stringify(text)})`);
  const soft = (/** @type {any[]} */ ...a) => js(`__soft(...${JSON.stringify(a)})`);
  const state = () => js(`(async () => ({ ekran: __screen(), plik: await __file() }))()`);
  /** @type {any} */ let cdp;
  const compose = async (/** @type {string[]} */ steps) => { cdp = await page.context().newCDPSession(page); for (const w of steps) await cdp.send("Input.imeSetComposition", { text: w, selectionStart: w.length, selectionEnd: w.length }); };
  const commit = (/** @type {string} */ text) => cdp.send("Input.insertText", { text });
  // klawiatura składająca słowo w WebKit (Playwright nie umie jej włączyć): litery wchodzą do dokumentu bez pytania apki
  const composeByHand = (/** @type {string} */ word) => js(`(() => {
    const el = document.activeElement, r = getSelection().getRangeAt(0).cloneRange(), fire = (type, data) => el.dispatchEvent(new CompositionEvent(type, { data, bubbles: true }));
    fire("compositionstart", ""); r.deleteContents(); const n = document.createTextNode(""); r.insertNode(n);
    for (let i = 1; i <= ${word.length}; i++) { n.data = ${JSON.stringify(word)}.slice(0, i); getSelection().collapse(n, i); fire("compositionupdate", n.data); el.dispatchEvent(new InputEvent("input", { inputType: "insertCompositionText", data: n.data, isComposing: true, bubbles: true })); }
    fire("compositionend", ${JSON.stringify(word)});
  })()`);
  // „Raz. ” już w pliku i kursor za nim: od tego zaczyna każdy przypadek
  const scene = async () => {
    await open("umowa.docx");
    const zero = await js(`__screen()`);
    await type("Raz. "); await js(`mergeInlineEditsIntoBytes()`); await js(`dwbUndo.breakTyping()`);
    return zero;
  };

  /** @type {[string, () => Promise<unknown>, (zero: string) => string][]} */
  const CASES = [
    ["wklejenie między literami", async () => { await type("a "); await paste("WKLEJ "); await type("b "); }, (z) => `Raz. a WKLEJ b ${z}`],
    ["wklejenie dwóch akapitów między literami", async () => { await type("a "); await paste("X1\nX2"); await type(" c "); }, (z) => `Raz. a X1\nX2 c ${z}`],
    ["wycięcie zaznaczonego słowa", async () => { await js(`__select(0, 0, 5)`); const got = await js(`__clip("cut")`); if (got !== "Raz. ") throw new Error(`w schowku: ${got}`); await type("Dwa. "); }, (z) => `Dwa. ${z}`],
    ["składane słowo", async () => { await type("a "); await composeByHand("zdanie"); await type(" b "); }, (z) => `Raz. a zdanie b ${z}`],
    ["autokorekta podmienia słowo", async () => { await type("a "); await soft("insertReplacementText", "Trzy", [0, 3]); await type("b "); }, (z) => `Trzy. a b ${z}`],
    ["dyktowanie", async () => { await soft("insertFromDictation", "dyktando "); }, (z) => `Raz. dyktando ${z}`],
    ["Backspace z klawiatury ekranowej", async () => { await type("ab"); await soft("deleteContentBackward"); await soft("deleteContentBackward"); await soft("deleteContentBackward"); }, (z) => `Raz.${z}`],
    ["kasowanie słowa z klawiatury ekranowej", async () => { await type("ala kot"); await soft("deleteWordBackward"); }, (z) => `Raz. ala ${z}`],
    ["kasowanie w przód", async () => { await key("Delete"); await soft("deleteContentForward"); }, (z) => `Raz. ${z.slice(2)}`],
    ["Enter z klawiatury ekranowej", async () => { await type("a"); await soft("insertParagraph"); await type("b "); }, (z) => `Raz. a\nb ${z}`],
    ["potrząśnięcie telefonem (Cofnij)", async () => { await type("a "); await soft("historyUndo"); await type("b "); }, (z) => `Raz. b ${z}`],
    ["wklejenie na zaznaczenie, które zdążyło zniknąć po Cofnij", async () => { await js(`__select(0, 0, 5)`); await undoKey(); await paste("WKLEJ "); }, (z) => `WKLEJ ${z}`],
    ["litery zastępują zaznaczenie", async () => { await js(`__select(0, 0, 5)`); await type("Nowe "); }, (z) => `Nowe ${z}`],
    ["litera na zaznaczeniu i Backspace", async () => { await js(`__select(0, 0, 5)`); await type("x"); await key("Backspace"); }, (z) => z],
    ["Enter na zaznaczeniu", async () => { await js(`__select(0, 0, 5)`); await key("Enter"); await type("b "); }, (z) => `\nb ${z}`],
    ["dyktowanie na zaznaczeniu", async () => { await js(`__select(0, 0, 5)`); await soft("insertFromDictation", "dyktando "); }, (z) => `dyktando ${z}`],
    ["składane słowo na zaznaczeniu", async () => { await js(`__select(0, 0, 5)`); await composeByHand("zdanie"); await type(" b "); }, (z) => `zdanie b ${z}`],
    ["kasowanie słowa, gdy jest zaznaczenie", async () => { await js(`__select(0, 1, 5)`); await soft("deleteWordBackward"); }, (z) => `R${z}`],
    ["Cofnij przy zaznaczeniu, potem litery", async () => { await js(`__select(0, 7, 9)`); await undoKey(); await type("b "); }, (z) => `b ${z}`],
    ["autokorekta słowa w innym akapicie niż kursor", async () => { await type("a"); await key("Enter"); await type("b "); await soft("insertReplacementText", "Trzydzieści", [0, 3]); await type("c "); }, (z) => `Trzydzieści. a\nb c ${z}`],
    ["polecenie zaraz po wklejeniu", async () => { await paste("X1\nX2"); await undoKey(); await type("b "); }, (z) => `Raz. b ${z}`],
  ];
  for (const [name, go, want] of CASES) await test(`w trakcie zmiany układu: ${name}`, async () => {
    const zero = await scene();
    await duringLayout(go);
    await page.waitForTimeout(100); await idle();
    const s = await state();
    return [s.ekran === want(zero) && s.plik === s.ekran, { ekran: s.ekran.slice(0, 80), plik: s.plik.slice(0, 80), want: want(zero).slice(0, 80) }];
  });
  await test("w trakcie zmiany układu: Shift+Enter to dalej nowy wiersz, nie nowy akapit", async () => {
    const run = async (/** @type {any} */ go) => { await scene(); await go(async () => { await type("a"); await key("Shift+Enter"); await type("b "); }); await idle(); return js(`[__screen(), collectPreviewParagraphElements(docCanvasEl.querySelector(".docx-preview-host")).length].join("|")`); };
    const want = await run((/** @type {any} */ act) => act()), got = await run(duringLayout);
    return [got === want && want.includes("a"), { got: got.slice(0, 60), want: want.slice(0, 60) }];
  });

  for (const [name, at, word, text, want] of /** @type {[string, number, [number, number], string, (z: string) => string][]} */ ([
    ["za kursorem", 0, [0, 3], "Trzydzieści", (z) => `!Trzydzieści. ${z}`],
    ["w którym stoi kursor", 1, [0, 3], "Trzy", (z) => `Trzy!. ${z}`],
  ])) await test(`w trakcie zmiany układu: autokorekta słowa ${name}`, async () => {
    const zero = await scene();
    await js(`focusParagraphAtOffset(0, ${at})`);
    await duringLayout(async () => { await soft("insertReplacementText", text, word); await type("!"); });
    const s = await state();
    return [s.ekran === want(zero) && s.plik === s.ekran, { ekran: s.ekran.slice(0, 80), want: want(zero).slice(0, 80) }];
  });
  for (const k of ["Tab", "Shift+Enter"]) await test(`w trakcie zmiany układu: ${k} na zaznaczeniu jak przy zwykłym pisaniu`, async () => {
    const run = async (/** @type {any} */ go) => { await scene(); await go(async () => { await js(`__select(0, 0, 5)`); await key(k); await type("b "); }); await idle(); return js(`__screen()`); };
    const want = await run((/** @type {any} */ act) => act()), got = await run(duringLayout);
    return [got === want && !want.startsWith("Raz. "), { got: got.slice(0, 60), want: want.slice(0, 60) }];
  });

  // Tab czyta z pliku tabulatory akapitu: zapis wciśnięty w tym czasie czeka na znak, a dalsze litery stoją za nim
  for (const [what, before] of [["na zaznaczeniu", `__select(0, 0, 5)`], ["przy kursorze", `focusParagraphAtOffset(0, 0)`]]) await test(`Tab ${what} i od razu zapis: tabulator jest w pliku, przed dalszymi literami`, async () => {
    const zero = await scene();
    await js(before); await js(`__hold("composeTabsFromBytes")`);
    await key("Tab"); await until(`window.__at`); await type("b ");
    await js(`(() => { window.__saved = buildDocumentForSave(); })()`); await page.waitForTimeout(300); await js(`__release()`);
    const plik = await js(`(async () => { const p = (await getDocumentXmlDom(await window.__saved)).getElementsByTagName("w:p")[0]; return [...p.querySelectorAll("*")].filter((n) => n.parentNode.localName === "r" && /^(t|tab)$/.test(n.localName)).map((n) => (n.localName === "tab" ? "\\t" : n.textContent)).join(""); })()`);
    await idle();
    const ekran = (await js(`__screen()`)).split("\n")[0], want = `\tb ${what === "na zaznaczeniu" ? "" : "Raz. "}${zero.split("\n")[0]}`;
    return [ekran === want && plik === want, { ekran, plik, want }];
  });

  // te same rzeczy w trakcie Cofnij i w trakcie polecenia, które przerysowuje dokument
  /** @type {[string, () => Promise<unknown>][]} */
  const OTHER = [
    ["Cofnij", async () => { await type("Dwa. "); await js(`mergeInlineEditsIntoBytes()`); await js(`__hold("renderDocxPreview")`); await undoKey(); }],
    ["polecenia z panelu", async () => { await js(`__hold("renderDocxPreview")`); await js(`(() => { applyDocumentEdit({ op: "pageBreak", index: 5 }); })()`); }],
  ];
  for (const [when, start] of OTHER) await test(`w trakcie ${when}: wklejenie, składane słowo i kasowanie`, async () => {
    const zero = await scene();
    await start(); await until(`window.__at`);
    await type("a "); await paste("WKLEJ "); await composeByHand("słowo"); await soft("deleteContentBackward"); await type("! ");
    await js(`__release()`); await idle(); await page.waitForTimeout(100); await idle();
    const s = await state();
    const want = `Raz. a WKLEJ słow! ${zero}`;
    return [s.ekran.split("\n")[0] === want.split("\n")[0] && s.plik === s.ekran, { ekran: s.ekran.slice(0, 80), want: want.slice(0, 80) }];
  });
  if (engine === "chromium") for (const when of ["zmiany układu", "Cofnij"]) {
    const hold = async (/** @type {() => Promise<unknown>} */ go) => {
      if (when === "zmiany układu") return duringLayout(go);
      await js(`__hold("renderDocxPreview")`); await js(`(() => { dwbUndo.undo(); })()`); await until(`window.__at`); await go(); await js(`__release()`); await idle();
    };
    const undone = async () => { if (when === "Cofnij") { await type("Dwa. "); await js(`mergeInlineEditsIntoBytes()`); await js(`dwbUndo.breakTyping()`); } };
    await test(`prawdziwe składanie słowa w trakcie ${when}`, async () => {
      const zero = await scene(); await undone();
      await hold(async () => { await type("a "); await compose(["z", "zd", "zdanie"]); await commit("zdanie"); await type(" b "); });
      const s = await state();
      return [s.ekran === `Raz. a zdanie b ${zero}` && s.plik === s.ekran, { ekran: s.ekran.slice(0, 80) }];
    });
    await test(`dokument przerysował się w połowie składania słowa, w trakcie ${when}`, async () => {
      const zero = await scene(); await undone();
      await hold(async () => { await compose(["z", "zd"]); });
      await commit("anie "); // apka zamknęła składanie, klawiatura zaczyna dalszy ciąg od nowa
      const s = await state();
      return [s.ekran === `Raz. zdanie ${zero}` && s.plik === s.ekran, { ekran: s.ekran.slice(0, 80) }];
    });
  }
  if (engine === "chromium") await test("słowo składane w chwili, gdy zaczyna się zmiana układu", async () => {
    const zero = await scene();
    await compose(["z", "zd"]);
    await duringLayout(async () => { await compose(["a", "anie"]); await commit("anie "); });
    const s = await state();
    return [s.ekran === `Raz. zdanie ${zero}` && s.plik === s.ekran, { ekran: s.ekran.slice(0, 80) }];
  });

  // ── przypisy ──
  const { buildDocx, lines, ref, notesPart, words } = notesDoc;
  const longNote = () => buildDocx({ body: lines(30, "p", { 3: ref(1), 20: ref(2) }), extraParts: notesPart([[words("a", 190), words("b", 95)], "krótki przypis"]) });
  // długi: dłuższy niż strona, w Edycji dzielą go odstępy stron i stoi poza zwykłą listą
  for (const [what, file] of /** @type {[string, Buffer | null][]} */ ([["przypisie", null], ["długim przypisie", await longNote()]])) for (const when of ["zmiany układu", "Cofnij"]) await test(`pisanie w ${what} w trakcie ${when}`, async () => {
    const NOTE = `[...docCanvasEl.querySelectorAll("p[data-note-key]")].find((p) => p.textContent.includes("${file ? "a000" : ""}"))`;
    if (file) { await js(`setViewLayoutPref("desktop")`); await pick("przypisy.docx", file); await ready("przypisy.docx"); await edit(); await page.waitForTimeout(1200); if (!await js(`!!docCanvasEl.querySelector(".dwb-notes-tail p[data-note-key] .dwb-page-gap-spacer, .dwb-notes-tail .dwb-page-gap")`)) return [false, "przypis nie jest podzielony"]; }
    else await open("przypisy.docx", "notes-sample.docx");
    const zero = await js(`${NOTE}.textContent`);
    await js(`(() => { const p = ${NOTE}; focusDocParagraph(p); placeCaret(p, 1e6); })()`);
    await type(" Raz."); await js(`mergeInlineEditsIntoBytes()`); await js(`dwbUndo.breakTyping()`);
    if (when === "Cofnij") {
      await type(" Dwa.");
      await js(`__hold("renderDocxPreview")`); await undoKey(); await until(`window.__at`); await type(" Trzy."); await js(`__release()`); await idle();
    } else await duringLayout(() => type(" Trzy."));
    await type(" Cztery."); await idle();
    const s = await js(`({ przypis: ${NOTE}.textContent, tresc: __screen() })`);
    await js(`mergeInlineEditsIntoBytes()`); await js(`rerenderKeepingEdits()`); await idle();
    const saved = await js(`${NOTE}.textContent`);
    const want = `${zero} Raz. Trzy. Cztery.`;
    return [s.przypis === want && !/Raz\.|Trzy\.|Cztery\./.test(s.tresc) && saved === want, { przypis: s.przypis.slice(-60), tresc: s.tresc.slice(0, 60), saved: saved.slice(-60), want: want.slice(-60) }];
  });

  // wolne urządzenie: układ telefonu jest już wybrany, a przerysowanie dopiero się zacznie. Przypis wraca wtedy spod tekstu na swoją
  // listę i przeglądarka gubiła kursor: dalsze litery szły donikąd (WebKit na GitHubie).
  await test("pisanie w długim przypisie, gdy zmiana układu zaczyna się z opóźnieniem", async () => {
    await js(`setViewLayoutPref("desktop")`); await pick("przypisy.docx", await longNote()); await ready("przypisy.docx"); await edit(); await page.waitForTimeout(1200);
    const NOTE = `dwbNotes.paras("footnote:1").at(-1)`, zero = await js(`${NOTE}.textContent`);
    await js(`(() => { const real = document.startViewTransition; if (real) document.startViewTransition = (fn) => { document.startViewTransition = real; return real.call(document, async () => { await new Promise((r) => { window.__go = r; }); return fn(); }); }; })()`);
    await js(`placeCaret(${NOTE}, 1e6)`); await type(" Raz.");
    await js(`(() => { window.__done = false; Promise.resolve(setViewLayoutPref("mobile")).then(() => { window.__done = true; }); })()`);
    await type(" Dwa."); await js(`dwbPageBreaks.compute()`); await type(" Trzy.");
    await js(`(async () => { while (document.startViewTransition && !window.__go) await new Promise((r) => setTimeout(r, 10)); window.__go?.(); })()`);
    await until(`window.__done`); await type(" Cztery."); await idle();
    const got = await js(`${NOTE}.textContent`);
    return [got === `${zero} Raz. Dwa. Trzy. Cztery.`, got.slice(-60)];
  });
  // apka uznawała za zapisane to, co na ekranie po zapisie, a nie to, co trafiło do pliku
  await test("litery dopisane w przypisie w trakcie zapisu zostają niezapisane i trafiają do następnego", async () => {
    await open("przypisy.docx", "notes-sample.docx");
    const NOTE = `docCanvasEl.querySelector("p[data-note-key]")`, zero = await js(`${NOTE}.textContent`);
    await js(`(() => { focusDocParagraph(${NOTE}); placeCaret(${NOTE}, 1e6); })()`); await type(" Raz.");
    await js(`__hold("buildPatchedDocx")`); await js(`(() => { window.__merge = mergeInlineEditsIntoBytes(); })()`); await until(`window.__at`);
    await type(" Dwa."); await key("Enter"); await type("Trzy."); await js(`__release()`); await js(`window.__merge.then(() => 0)`);
    const left = await js(`collectInlineParagraphEdits().length`);
    await js(`rerenderKeepingEdits()`); await idle();
    const got = await js(`dwbNotes.paras(${NOTE}.dataset.noteKey).map((p) => p.textContent).join("|")`);
    return [left === 1 && got === `${zero} Raz. Dwa.|Trzy.`, { left, got: got.slice(-60) }];
  });
  await test("Cofnij po zapisie nie blokuje przypisów i nie dokłada drugiego numeru", async () => {
    await open("przypisy.docx", "notes-sample.docx");
    const NOTE = `docCanvasEl.querySelector("p[data-note-key]")`, zero = await js(`${NOTE}.textContent`);
    await type("Raz. "); await js(`mergeInlineEditsIntoBytes()`); await js(`dwbUndo.breakTyping()`); await undoKey(); await idle();
    const s = await js(`({ numerow: ${NOTE}.querySelectorAll("sup.note-mark").length, pisanie: ${NOTE}.isContentEditable, tekst: ${NOTE}.textContent })`);
    return [s.numerow === 1 && s.pisanie && s.tekst === zero, s];
  });

  // ── wolny telefon i duży plik: przygotowanie dokumentu trwa dłużej niż 5 s ──
  await test("przerysowanie trwa ponad 5 s: litery i zapis czekają na koniec", async () => {
    await js(`(async () => { const b = await (await fetch("docs/samples/headings-sample.docx")).arrayBuffer(); window.__h = __disk("umowa.docx", new Uint8Array(b)); await ingestFile(new File([b], "umowa.docx"), { handle: __h }); appFrame.setReadOnly(false); })()`);
    await ready("umowa.docx"); await js(`focusParagraphAtOffset(0, 0)`);
    const zero = await js(`__screen()`);
    await type("Raz. ");
    await duringLayout(async () => { await type("Dwa. "); await page.keyboard.press("Control+s"); await page.waitForTimeout(5600); await type("Trzy. "); }, "markLockedParagraphs");
    await until(`__h.saves > 0 || (window.__alarms || []).length > 0`); await idle();
    const s = await js(`(async () => ({ ekran: __screen(), dysk: __h.written ? await __text(__h.written) : "", alarmy: window.__alarms || [] }))()`);
    return [!s.alarmy.length && s.ekran === `Raz. Dwa. Trzy. ${zero}` && s.dysk.startsWith("Raz. Dwa. "), { ekran: s.ekran.slice(0, 60), dysk: s.dysk.slice(0, 60), alarmy: s.alarmy }];
  });

  // ── inny dokument na wierzchu, zanim przerysowanie się skończyło ──
  await test("dokument zamknięty w trakcie przerysowania: jego litery i Cofnij nie wchodzą do następnego", async () => {
    await scene();
    await js(`__hold("renderDocxPreview")`);
    await js(`(() => { rerenderKeepingEdits(); })()`); await until(`window.__at`);
    await type("STARE "); await paste("WKLEJONE"); await undoKey();
    await js(`clearDocumentState()`);
    await pick("nowy.docx"); await ready0();
    await js(`__release()`); await idle(); await page.waitForTimeout(300);
    const s = await js(`({ ekran: __screen(), cofnij: dwbUndo.canUndo(), powiedziane: ["STARE", "WKLEJONE"].every((w) => __toasts.some((x) => x.includes(w))) })`);
    return [!/STARE|WKLEJONE/.test(s.ekran) && !s.cofnij && s.powiedziane, { ...s, ekran: s.ekran.slice(0, 60), dymki: await js(`__toasts`) }];
    async function ready0() { await until(`currentFileName === "nowy.docx" && !!docCanvasEl.querySelector(".docx-preview-host p") && !inlineLocksPending`); await js(`focusParagraphAtOffset(0, 0)`); }
  });
});
