// @ts-check
// undo.js — Cofnij / Ponów dla dokumentu (Ctrl/⌘+Z, Ctrl/⌘+Shift+Z, Ctrl+Y, przyciski ↶ ↷).
// Paczka D (2026-09-28), ta sama rodzina co sheet-workbench-pwa/app/undo.js — ale inny model.
//
// W arkuszu każda zmiana to komórka, więc Sheet zapisuje różnice komórek. Tu dokument to
// plik .docx (originalFileBytes) + niezapisane poprawki akapitów w podglądzie. Każda
// operacja na pliku tworzy NOWE bajty (stare zostają nietknięte), więc krok cofania to
// MIGAWKA: odwołanie do bajtów sprzed zmiany (bez kopiowania) + lista akapitów zmienionych
// w podglądzie względem tych bajtów. Cofnięcie = wróć do tych bajtów, nałóż te akapity,
// narysuj dokument od nowa, oddaj kursor i miejsce przewinięcia.
//
// Kroki:
//   - każda operacja z panelu (applyDocumentEdit: zamiana, korekta, placeholdery, snippety,
//     metadane, narzędzia edycji, szybka edycja w Strukturze) — jeden krok, z nazwą,
//   - formatowanie B / I / U / rozmiar — jeden krok,
//   - pisanie w podglądzie (litery, Enter, Backspace, Tab) — grupowane jak w Wordzie:
//     krok zamyka przerwa ≥ 1,5 s, kliknięcie/tapnięcie w dokument albo inna operacja.
//
// Spójność z kolejką Enter/Backspace (docx-inline-edit.js): migawka czyta bajty dopiero
// po operacjach zakolejkowanych PRZED nią (then na ogonie kolejki — wywołania na tej samej
// obietnicy idą w kolejności rejestracji), a listę akapitów liczy od razu, względem
// lustra bazy, które już te operacje uwzględnia. Czyli bajty i akapity opisują ten sam stan.

const UNDO_TYPING_PAUSE_MS = 1500;
const UNDO_OP_LABEL = {
  replace: "undoOpReplace",
  case: "undoOpCase",
  trim: "undoOpTrim",
  affix: "undoOpAffix",
  clearOcrMarks: "undoOpOcrMarks",
  paragraphBatch: "undoOpParagraphs",
  textbox: "undoOpTextbox",
  coreMetadata: "undoOpMetadata",
  revisions: "undoOpReview",
  formFill: "undoOpForm",
  placeholderFill: "undoOpPlaceholders",
  snippetExpand: "undoOpSnippets",
  paraFormat: "undoOpParaFormat",
  styleCreate: "undoOpStyle",
  styleUpdate: "undoOpStyle",
  tabStop: "undoOpParaFormat",
  tabsSet: "undoOpTabs",
  pageBreak: "undoOpPageBreak",
  sectionBreak: "undoOpSectionBreak",
  columns: "undoOpColumns",
  hrule: "undoOpHrule",
  link: "undoOpLink",
  bookmark: "undoOpBookmark",
  list: "undoOpList",
  listRestart: "undoOpList",
  listContinue: "undoOpList",
  toc: "undoOpToc",
  formInsert: "undoOpFormInsert",
  snippetInsert: "undoOpSnippet",
  pasteBlocks: "undoOpPaste",
  pasteParas: "undoOpPaste",
  pageVAlign: "undoOpFormat",
  pageSetup: "undoOpPageSetup",
  pageBorders: "undoOpPageBorders",
  noteInsert: "undoOpNote",
  tableInsert: "undoOpTable",
  table: "undoOpTable",
  imageInsert: "undoOpImage",
  imageReplace: "undoOpImage",
  image: "undoOpImage",
  runStyle: "undoOpFormat",
  commentAdd: "undoOpComment",
  commentReply: "undoOpComment",
  commentDone: "undoOpComment",
  commentEdit: "undoOpComment",
  headerFooter: "undoOpHeaderFooter",
  redline: "undoOpTrack",
  rewriteTracked: "undoOpRewrite",
};

const dwbUndo = (() => {
  const undoBtn = document.getElementById("undoBtn");
  const redoBtn = document.getElementById("redoBtn");
  let undoStack = []; // { state, label }
  let redoStack = [];
  let savedPos = 0; // długość undoStack w chwili zapisu/wczytania; -1 = stan zapisany nieosiągalny
  let applying = false;
  /** @type {Promise<any> | null} */
  let busy = null; // trwa cofanie/ponawianie — kolejne kliknięcia czekają
  let running = ""; // "undo" / "redo" trwającego kroku: drugi kierunek zaraz będzie możliwy
  /** @type {{ lastAt: number } | null} */
  let burst = null; // { lastAt } — trwający krok „Pisanie”

  function limit() {
    // Każdy krok trzyma odwołanie do bajtów sprzed zmiany. Przy dużych plikach mniej kroków.
    const size = originalFileBytes?.byteLength || 0;
    return size > 20 * 1024 * 1024 ? 10 : size > 5 * 1024 * 1024 ? 25 : 60;
  }

  function captureState() {
    const tail = typeof waitInlineStructuralIdle === "function" ? waitInlineStructuralIdle() : Promise.resolve();
    /** @type {{ bytes: Uint8Array | null }} */
    const at = { bytes: null }; // plik tego kroku; keep() wpisuje go sam, gdy karta odchodzi przed końcem kolejki
    return {
      at,
      bytesP: tail.then(() => (at.bytes ||= originalFileBytes)),
      inline: typeof collectInlineParagraphEdits === "function" ? collectInlineParagraphEdits() : [],
      track: typeof dwbTrack !== "undefined" ? dwbTrack.snapshot() : null, // Sugerowanie: plik „przed” z tej samej chwili
      caret: caretPlace(),
      scrollTop: docViewportEl?.scrollTop || 0,
      anchor: typeof captureDocScrollAnchor === "function" ? captureDocScrollAnchor() : null, // akapit u góry (scrollTop zależy od odstępów stron)
    };
  }

  let grouped = 0; // trwa group(): operacje w środku nie dokładają własnych kroków
  function push(label) {
    if (applying || grouped || !originalFileBytes) return null;
    // redo: zapamiętany — operacja bez zmian (drop) oddaje go (chaos: zapis pustego pola po Cofnij
    // kasował całe „Ponów”)
    const entry = { state: captureState(), label, redo: /** @type {typeof redoStack | null} */ (redoStack), savedPos };
    undoStack.push(entry);
    if (savedPos >= undoStack.length) savedPos = -1; // zapisany stan był na porzuconej gałęzi (po Cofnij)
    redoStack = [];
    const max = limit();
    while (undoStack.length > max) {
      undoStack.shift();
      savedPos = savedPos > 0 ? savedPos - 1 : -1;
    }
    sync();
    return entry;
  }

  function drop(entry) {
    const i = undoStack.lastIndexOf(entry);
    if (i < 0) return;
    undoStack.splice(i, 1);
    if (i === undoStack.length && entry.redo && !redoStack.length) { redoStack = entry.redo; savedPos = entry.savedPos; } // ostatni krok bez zmian — „Ponów” jak przed nim
    else if (savedPos > i) savedPos -= 1;
    sync();
  }

  function endBurst() { burst = null; }

  // Operacja w podglądzie spoza klawiatury (wstawienie z panelu, wklejenie) = JEDEN osobny
  // krok. Dawniej doklejała się do poprzedniego pisania i ↶ zabierało oba naraz.
  let opInProgress = false;
  function record(label, fn) {
    endBurst();
    push(label);
    opInProgress = true;
    try { return fn(); } finally { opInProgress = false; endBurst(); }
  }

  // Kilka zmian (też asynchronicznych, z przerysowaniem) jako JEDEN krok — np. autoformatowanie
  // „1. ” → lista (autocorrect.js): skasowanie znacznika + zmiana w pliku, a Cofnij wraca do „1. ”.
  async function group(label, fn) {
    endBurst();
    push(label);
    const serial = dwbDocSerial;
    grouped += 1;
    // w trakcie otwarto inny plik: licznik już wyzerowany (dwb:doc-replaced), a zmiany nowego pliku mają własne kroki
    try { return await fn(); } finally { if (serial === dwbDocSerial) grouped -= 1; endBurst(); }
  }

  function typing() {
    if (applying || opInProgress || !originalFileBytes || readOnlyMode) return;
    const now = Date.now();
    if (!burst || now - burst.lastAt > UNDO_TYPING_PAUSE_MS) {
      push("undoOpTyping");
      burst = { lastAt: now };
    } else {
      burst.lastAt = now;
    }
  }

  // → false: w trakcie otwarto inny dokument, a stan był dla poprzedniego (dawniej zastępował treść nowego pliku)
  async function restore(state) {
    const serial = dwbDocSerial;
    if (typeof waitInlineStructuralIdle === "function") await waitInlineStructuralIdle();
    const bytes = await state.bytesP;
    if (serial !== dwbDocSerial) return false;
    // krok bez zapamiętanego kursora (zmiana z panelu): zostaje tam, gdzie jest — inaczej litery
    // wpisane w trakcie nie miałyby dokąd wrócić
    const caret = state.caret || caretPlace();
    // Szybka ścieżka (paczka F): plik ten sam, zmieniło się tylko pisanie → podmieniamy
    // treść akapitów zamiast rysować cały dokument (przy ~300 stronach 5 s → ułamek).
    if (bytes === originalFileBytes && typeof restoreInlineParagraphs === "function" && restoreInlineParagraphs(state.inline)) {
      if (caret && !readOnlyMode) focusParagraphAtOffset(caret.paraIndex, caret.offset, caret.note);
      if (!restoreDocScrollAnchor(state.anchor) && docViewportEl) docViewportEl.scrollTop = state.scrollTop;
      return true;
    }
    let target = bytes;
    if (state.inline.length) {
      target = (await buildPatchedDocx(bytes, [{ op: "paragraphBatch", items: state.inline }])).bytes;
    }
    // przypis, który zaraz zniknie, może czekać w schowku, a jego numeru nie może dostać inny (doc-notes.js)
    await rememberNotes(originalFileBytes, dwbNotes.collectEdits(), dwbGoneNotes).catch((e) => log(`Cofnij: ${e.message || e}`, "warning"));
    if (serial !== dwbDocSerial) return false;
    pendingDocEdits = [];
    // syncInlineEditMode (po odświeżeniu bazy) ustawi kursor tam, gdzie był
    if (caret && !readOnlyMode) pendingInlineCursor = caret;
    // operacja zmieniła tylko treść kilku akapitów (wyrównanie, Akceptuj, link…) — tylko je od nowa
    const current = originalFileBytes;
    let idx = typeof changedParagraphIndices === "function" ? await changedParagraphIndices(current, target).catch(() => null) : null;
    if (serial !== dwbDocSerial) return false;
    // akapity z pisaniem jeszcze nie w pliku — na ekranie inne niż w pliku: też od nowa (pełny render by je wyrównał)
    // (pisanie w przypisach ma własną numerację — wtedy pełny render)
    if (idx && typeof collectBodyParagraphEdits === "function") {
      const notesDirty = typeof dwbNotes !== "undefined" && dwbNotes.collectEdits().length;
      idx = notesDirty ? null : [...new Set([...idx, ...collectBodyParagraphEdits().map((e) => e.index)])];
    }
    if (idx?.length && idx.length <= 50) {
      originalFileBytes = target;
      const patched = await patchParagraphsInPlace(idx, { content: true }).catch(() => false);
      if (serial !== dwbDocSerial) return false;
      if (patched) {
        if (!restoreDocScrollAnchor(state.anchor) && docViewportEl) docViewportEl.scrollTop = state.scrollTop;
        return true;
      }
    }
    await reloadFromBytes(target, { anchor: state.anchor });
    if (serial !== dwbDocSerial) return false;
    if (!state.anchor && docViewportEl) docViewportEl.scrollTop = state.scrollTop;
    return true;
  }

  function changesSinceSave() {
    return savedPos < 0 ? Math.max(1, undoStack.length) : Math.abs(undoStack.length - savedPos);
  }

  // Litery wpisane w trakcie Cofnij / Ponów są trzymane (holdTypingWhile) i dopisane po nim, już jako
  // własny krok. Dawniej trafiały do akapitu, który zaraz był podmieniany, i ginęły.
  // Kolejne Cofnij / Ponów staje w tej samej kolejce co litery: dawniej wciśnięte w trakcie kroku przepadało.
  function step(direction) {
    finishOutsideField(); // wpis z panelu to osobna, nowsza zmiana: ma wejść do historii przed krokiem, nie w jego trakcie
    if (typingHeld() && !heldTyping?.length && !canStep(direction)) return Promise.resolve(false); // nie ma czego cofać: zaznaczenie zostaje
    if (typingHeld()) return new Promise((resolve) => { hold([{ run: () => { resolve(step(direction)); }, cancel: () => resolve(false) }], null); });
    // kursor stanie tam, gdzie cofnięta zmiana: klawisze wciśnięte zaraz po Cofnij nie dotyczą już zaznaczenia ze starego widoku
    if (canStep(direction) && heldSelection()) window.getSelection()?.collapseToStart();
    running = direction;
    const mine = holdTypingWhile(() => stepNow(direction), -1).finally(() => { if (busy === mine) { busy = null; running = ""; } sync(); });
    busy = mine;
    sync();
    return mine;
  }

  // Przed podmianą dokumentu: Cofnij / Ponów skończone (też nieudane), a litery wpisane w trakcie
  // przerysowania już w tekście. Inaczej weszłyby do następnego pliku albo przepadły.
  async function idle() {
    while (busy || typingHeld()) await Promise.all([Promise.resolve(busy).catch(() => {}), heldTypingDone]);
  }

  async function stepNow(direction) {
    // otwarte pisanie w polu tekstowym: najpierw jego tekst do pliku (własny krok) — jak w Wordzie
    // Cofnij cofa najpierw to pisanie. Wcześniej zapis szedł po przerysowaniu (blur) do złego stanu.
    // (też zapis już w toku — klik w ↶ kończy pisanie przez blur tuż przed tym wywołaniem)
    const serial = dwbDocSerial;
    const tbPending = typeof dwbTextbox !== "undefined" ? dwbTextbox.settle?.() : null;
    if (tbPending) await tbPending.catch(() => {});
    const imgPending = typeof composeUi !== "undefined" ? composeUi.flushImageNudge?.() : null;
    if (imgPending) await imgPending.catch(() => {});
    if (typeof formFillQueue !== "undefined") await formFillQueue; // wpis w polu formularza zapisuje się w tle
    const tabPending = typeof dwbTabLeaders !== "undefined" ? dwbTabLeaders.flush?.() : null;
    if (tabPending) await tabPending.catch(() => {});
    await waitInlineStructuralIdle(); // zapis w toku kończy się przed krokiem: inaczej uznałby cofnięty tekst za zapisany
    if (docMoved(serial)) return false;
    const from = direction === "undo" ? undoStack : redoStack;
    if (!originalFileBytes || !from.length) {
      toast(t(direction === "undo" ? "undoNothing" : "redoNothing"), "info");
      return false;
    }
    endBurst();
    // „Zgłoś błąd” (bug-report.js): każdy krok Cofnij/Ponów — przycisk, skrót, menu — w dzienniku
    document.dispatchEvent(new CustomEvent("dwb:undo-step", { detail: { direction } }));
    const entry = from.pop();
    // stan „teraz” — trafia na drugi stos, żeby dało się wrócić
    const now = { state: captureState(), label: entry.label };
    (direction === "undo" ? redoStack : undoStack).push(now);
    applying = true;
    try {
      // nakładka „Cofam…” tylko gdy trwa dłużej (szybka ścieżka nie powinna mrugać)
      const slowTimer = setTimeout(() => setLoading(true, t(direction === "undo" ? "undoWorking" : "redoWorking")), 150);
      let done;
      try { done = await restore(entry.state); } finally { clearTimeout(slowTimer); }
      if (!done) return false;
      // Wyłączenie Sugerowania to krok „redline”: Cofnij włącza je z powrotem, Ponów wyłącza. Krok sprzed
      // włączenia nie wyłącza go — cofnięta wtedy zmiana jest po prostu kolejną propozycją.
      if (typeof dwbTrack !== "undefined" && (entry.state.track || entry.label === UNDO_OP_LABEL.redline)) dwbTrack.resume(entry.state.track).catch(() => {});
      const dirty = changesSinceSave() > 0;
      // przez window.setDirtyState: inne moduły (szkic w drafts.js) też muszą wiedzieć, że
      // cofnięcie wróciło do stanu z pliku; własna obsługa tu pomija zapis (applying=true)
      window.setDirtyState(dirty);
      toast(t(direction === "undo" ? "undoDone" : "redoDone", { what: t(entry.label) }), "info");
      return true;
    } catch (err) {
      log(`Cofnij/Ponów: ${err.message || err}`, "error");
      toast(t("undoFailed"), "error", { details: err?.message });
      return false;
    } finally {
      setLoading(false);
      applying = false;
    }
  }

  // tekst wpisany w otwarte pole tekstowe nie jest jeszcze krokiem: robi go stepNow (settle)
  const canStep = (direction) => (direction === "undo" ? undoStack : redoStack).length > 0 || (!!running && running !== direction) || (direction === "undo" && typeof dwbTextbox !== "undefined" && dwbTextbox.typed());

  function sync() {
    const has = !!originalFileBytes;
    const nextUndo = undoStack[undoStack.length - 1];
    const nextRedo = redoStack[redoStack.length - 1];
    if (undoBtn) {
      /** @type {HTMLButtonElement} */ (undoBtn).disabled = !has || !canStep("undo");
      undoBtn.setAttribute("aria-label", undoBtn.dataset.hint = nextUndo ? t("undoWhat", { what: t(nextUndo.label) }) : t("undoLabel")); // hint dla cursor-hint: ten sam, żywy opis
    }
    if (redoBtn) {
      /** @type {HTMLButtonElement} */ (redoBtn).disabled = !has || !canStep("redo");
      redoBtn.setAttribute("aria-label", redoBtn.dataset.hint = nextRedo ? t("redoWhat", { what: t(nextRedo.label) }) : t("redoLabel"));
    }
    if (typeof appFrame !== "undefined") appFrame.syncSave();
  }

  function clear() {
    undoStack = [];
    redoStack = [];
    savedPos = 0;
    burst = null;
    sync();
  }

  // Ekranu nie ma na dysku w żadnym zapamiętanym kroku (karta albo szkic z niezapisaną pracą, litery dopisane w trakcie
  // zapisu): Cofnij do końca nie może ogłosić „zapisane”. onDisk — bajty z dysku, jeśli je znamy.
  /** @param {Uint8Array<ArrayBuffer> | null} [onDisk] */
  function unsaved(onDisk = null) { endBurst(); savedPos = -1; cleanBytes = onDisk; sync(); }

  // ── historia odłożonej karty (open-docs.js) ────────────────────────────────
  // keep: tuż przed podmianą dokumentu; adopt: zaraz po podmianie na treść tej karty. Kroki mają własne pliki, więc po
  // powrocie działają bez zmian. Karta w tle trzyma Cofnij i Ponów razem na najwyżej KEEP_BYTES różnych plików, od kroków
  // najbliższych temu, co na ekranie (żeby kilka dużych kart nie zapchało pamięci telefonu). Ostatni krok Cofnij zostaje
  // zawsze, także gdy sam plik jest większy.
  const KEEP_BYTES = 50e6;
  function keep() {
    endBurst();
    // porzucone „Ponów” (redo przy kroku) oddaje tylko drop() trwającej operacji, a tu żadna już nie trwa
    [...undoStack, ...redoStack].forEach((e) => { e.state.at.bytes ||= originalFileBytes; e.redo = null; });
    const files = new Set(); // kroki pisania dzielą jeden plik: liczy się raz
    let room = KEEP_BYTES;
    /** @param {{ state: any } | undefined} e @param {boolean} [always] */
    const fits = (e, always) => {
      if (!e) return false;
      const bytes = e.state.at.bytes, size = files.has(bytes) ? 0 : bytes?.byteLength || 0;
      if (size > room && !always) return false;
      files.add(bytes);
      room -= size;
      return true;
    };
    let nUndo = 0, nRedo = 0;
    for (let moreUndo = true, moreRedo = true; moreUndo || moreRedo;) {
      if (moreUndo && (moreUndo = fits(undoStack[undoStack.length - 1 - nUndo], !nUndo))) nUndo++;
      if (moreRedo && (moreRedo = fits(redoStack[redoStack.length - 1 - nRedo]))) nRedo++;
    }
    const cut = undoStack.length - nUndo;
    const undo = undoStack.slice(cut), redo = redoStack.slice(redoStack.length - nRedo);
    let pos = savedPos >= cut ? savedPos - cut : -1;
    if (pos > undo.length + redo.length) pos = -1; // zapisany stan był w uciętym Ponów
    if (hasUnsavedChanges && pos === undo.length) pos = -1; // zmiana bez własnego kroku: tego stanu nie ma na dysku
    return { undo, redo, savedPos: pos, cleanBytes: hasUnsavedChanges ? cleanBytes : null };
  }
  /** @param {ReturnType<typeof keep>} kept */
  function adopt(kept) {
    undoStack = kept.undo;
    redoStack = kept.redo;
    savedPos = kept.savedPos;
    if (kept.cleanBytes || savedPos !== undoStack.length) cleanBytes = kept.cleanBytes;
    sync();
  }

  // ── punkty zaczepienia ─────────────────────────────────────────────────────
  // Operacje z panelu: jeden krok z nazwą; brak zmian = krok znika.
  const origApplyEdit = window.applyDocumentEdit;
  window.applyDocumentEdit = async function applyDocumentEditUndoable(edit, xmlOpts, serial = dwbDocSerial) {
    if (docMoved(serial)) return 0; // czynność z poprzedniego dokumentu: bez kroku Cofnij w nowym
    // pusty krok znika, zanim ruszą trzymane klawisze: Cofnij wciśnięte w trakcie cofałoby jego i gubiło „Ponów”
    return holdTypingWhile(async () => {
      endBurst();
      const entry = push(UNDO_OP_LABEL[edit?.op || "replace"] || "undoOpEdit");
      const n = await origApplyEdit.call(this, edit, xmlOpts, serial);
      if (entry && n > 0) entry.redo = null; // dawnego „Ponów” nikt już nie odda: zwolnij jego pliki
      else if (entry) drop(entry);
      return n;
    }, -1);
  };
  // Formatowanie zaznaczenia: osobny krok. Bez zaznaczenia (format dla dalszego pisania) nic
  // się w dokumencie nie zmienia — kroku nie ma (dawniej pusty krok „Formatowanie”).
  ["execInlineFormat", "applyFontSizePt", "applyFontFamily", "stepFontSize", "toggleVertAlign", "clearTextFormatting", "changeTextCase"].forEach((name) => {
    const orig = window[name];
    if (typeof orig !== "function") return;
    window[name] = function formatUndoable(...args) {
      // wyczyść formatowanie i wielkość liter zmieniają tekst także bez zaznaczenia (akapit / słowo)
      const changes = name === "execInlineFormat" || name === "clearTextFormatting" || name === "changeTextCase" || typeof docSelectionIsRange !== "function" || docSelectionIsRange();
      if (!readOnlyMode && changes) { endBurst(); push("undoOpFormat"); endBurst(); }
      return orig.apply(this, args);
    };
  });
  // Pisanie: PRZED zmianą w DOM. Enter/Backspace/Tab/Delete mają własną obsługę w keydown
  // (preventDefault), więc łapiemy je w keydown w fazie capture; resztę — beforeinput.
  docCanvasEl?.addEventListener("keydown", (e) => {
    if (e.isComposing || e.ctrlKey || e.metaKey || e.altKey) return;
    if (!docCaretParagraph(e.target)) return;
    if (!["Enter", "Backspace", "Delete", "Tab"].includes(e.key)) return;
    if (dwbFields.selected()) endBurst(); // skasowane pole to osobny krok, nie ciąg dalszy poprzedniego
    typing();
  }, true);
  docCanvasEl?.addEventListener("beforeinput", (e) => {
    if (!docCaretParagraph(e.target)) return;
    if (e.inputType === "historyUndo" || e.inputType === "historyRedo") {
      // menu Edycja → Cofnij, potrząśnięcie iPhone'em: cofanie aplikacji, nie przeglądarki
      e.preventDefault();
      step(e.inputType === "historyUndo" ? "undo" : "redo");
      return;
    }
    if (e.inputType.startsWith("format")) return; // execCommand B/I/U — krok już jest
    if (e.inputType.startsWith("insert") && dwbFields.selected()) endBurst(); // każde pole osobno
    typing();
  }, true);
  // Kliknięcie/tapnięcie w dokument = nowy krok przy następnym pisaniu.
  docCanvasEl?.addEventListener("pointerdown", endBurst, true);

  // Zapis/wczytanie: setDirtyState(false) poza cofaniem = „ten stan jest zapisany”.
  /** @type {Uint8Array<ArrayBuffer> | null} */
  let cleanBytes = null; // bajty pliku w chwili zapisu/wczytania (bez poprawek w podglądzie)
  document.addEventListener("dwb:dirty", (e) => {
    if (!/** @type {CustomEvent} */ (e).detail?.dirty && !applying) { savedPos = undoStack.length; endBurst(); cleanBytes = originalFileBytes; }
    sync();
  });

  // Powrót do zapisanej treści BEZ Cofnij (zgłoszenie 2026-10-17): wpisane i skasowane słowo,
  // Enter + Backspace, pogrubienie włączone i wyłączone — dawniej licznik pokazywał np.
  // „13 zmian”, bo liczy kroki cofania od zapisu, a „Zapisz” świeciło, choć plik byłby taki sam.
  // Teraz po pauzie sprawdzamy, czy dokument = zapisany plik; jeśli tak, stan jest czysty (jak po
  // cofnięciu wszystkiego ↶). Najpierw tanio: te same bajty i brak zmian w podglądzie; po
  // operacjach na pliku (nowe bajty) — porównanie zawartości części .docx, też w tle.
  async function sameZipContent(a, b) {
    if (a === b) return true;
    const fast = window.DwbWasm?.zipCompare?.(a, b, 0);
    if (fast === 1) return true;
    if (fast === 0) return false;
    if (!window.JSZip) return false; // biblioteka dociągana z plikiem .docx — bez niej nie porównamy
    const [za, zb] = await Promise.all([window.JSZip.loadAsync(a), window.JSZip.loadAsync(b)]);
    const names = (z) => Object.keys(z.files).filter((n) => !z.files[n].dir).sort();
    const na = names(za);
    const nb = names(zb);
    if (na.length !== nb.length || na.some((n, i) => n !== nb[i])) return false;
    for (const n of na) {
      const [x, y] = await Promise.all([za.file(n).async("uint8array"), zb.file(n).async("uint8array")]);
      if (x.length !== y.length) return false;
      for (let i = 0; i < x.length; i++) if (x[i] !== y[i]) return false;
    }
    return true;
  }
  let cleanTimer = 0;
  let cleanRun = 0;
  function scheduleCleanCheck() {
    clearTimeout(cleanTimer);
    cleanTimer = setTimeout(checkBackToSaved, 600);
  }
  async function checkBackToSaved() {
    if (!hasUnsavedChanges || applying || busy || !cleanBytes || !originalFileBytes || readOnlyMode) return;
    const run = ++cleanRun;
    if (typeof waitInlineStructuralIdle === "function") await waitInlineStructuralIdle();
    const bytes = originalFileBytes;
    const quiet = () => run === cleanRun && !applying && !busy && hasUnsavedChanges && originalFileBytes === bytes
      && !(typeof pendingDocEdits !== "undefined" && pendingDocEdits.length)
      && !(typeof collectInlineParagraphEdits === "function" && collectInlineParagraphEdits().length);
    if (!quiet()) return;
    if (bytes !== cleanBytes) {
      let same = false;
      try { same = await sameZipContent(bytes, cleanBytes); } catch (_) { same = false; }
      if (!same || !quiet()) return;
    }
    window.setDirtyState(false); // = zapisany stan (licznik 0, szkic niepotrzebny)
  }
  docCanvasEl?.addEventListener("input", scheduleCleanCheck, true);
  docCanvasEl?.addEventListener("keyup", (e) => { if (["Backspace", "Delete", "Enter"].includes(e.key)) scheduleCleanCheck(); }, true);
  // Bez sprawdzania zaraz po operacjach z panelu (applyDocumentEdit): w teście chaosu (ziarno
  // 102) sprawdzanie tuż po przerysowaniu dawało niestabilne „Execution context was destroyed”.
  // B / I / U, rozmiar itd. — zmiana w podglądzie bez zdarzenia „input”
  document.addEventListener("selectionchange", () => { if (hasUnsavedChanges) scheduleCleanCheck(); });
  // Nowy dokument = nowa historia, od chwili podmiany. Po wczytaniu (dwb:doc-loaded) byłoby za późno: zmiana zrobiona,
  // gdy dokument już widać, a wczytywanie się kończy, traciła swój krok i nie dało się jej cofnąć.
  document.addEventListener("dwb:doc-replaced", () => { grouped = 0; clear(); });
  document.addEventListener("dwb:doc-cleared", () => { clear(); });

  for (const b of [undoBtn, redoBtn]) b?.addEventListener("mousedown", (e) => e.preventDefault()); // kursor zostaje w tekście
  undoBtn?.addEventListener("click", () => step("undo"));
  redoBtn?.addEventListener("click", () => step("redo"));

  // Skróty. W polach formularzy (szukanie, panel) zostaje natywne cofanie PISANIA.
  document.addEventListener("keydown", (e) => {
    if (!(e.ctrlKey || e.metaKey) || e.altKey) return;
    const key = String(e.key).toLowerCase();
    const isZ = e.code === "KeyZ" || key === "z";
    const isY = (e.code === "KeyY" || key === "y") && !e.metaKey;
    if (!isZ && !isY) return;
    if (!originalFileBytes) return;
    const a = document.activeElement;
    const tag = String(a?.tagName || "").toLowerCase();
    const inDoc = !!a?.closest?.(".docx-editable-p, .docx-edit-root");
    const ae = /** @type {HTMLElement | null} */ (a);
    if (!inDoc && (ae?.isContentEditable || tag === "textarea" || (tag === "input" && !["checkbox", "radio", "button", "range"].includes(/** @type {HTMLInputElement} */ (a).type)) || tag === "select")) return;
    e.preventDefault();
    step(isY || e.shiftKey ? "redo" : "undo");
  }, true);

  sync();
  // breakTyping: koniec bieżącego kroku „Pisanie” — to samo, co przerwa dłuższa niż
  // UNDO_TYPING_PAUSE_MS (testy rozdzielają kroki bez czekania 1,5 s; dla użytkownika bez zmian)
  return { record, group, isBusy: () => !!busy, idle, undo: () => step("undo"), redo: () => step("redo"), clear, changesSinceSave, unsaved, keep, adopt, sync, breakTyping: endBurst, canUndo: () => canStep("undo"), top: () => undoStack[undoStack.length - 1] || null, canRedo: () => canStep("redo"), _debug: () => ({ undo: undoStack.map((e) => e.label), redo: redoStack.map((e) => e.label), savedPos }) };
})();
