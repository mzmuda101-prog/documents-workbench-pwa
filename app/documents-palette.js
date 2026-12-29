// @ts-check
// documents-palette.js — adapter wspólnej palety poleceń (app/command-palette.js) dla Documents Workbench.
//
// Jedno źródło prawdy: nie dublujemy logiki narzędzi — wywołujemy istniejące funkcje,
// akcje wstążki (dwbRibbon.run), panele (dwbShortcuts.openToolPanel) i przyciski aplikacji.
//
// Skróty klawiszowe:
//   - Ctrl/⌘+K: otwiera Paletę poleceń zawsze poza edycją tekstu (ekran startowy, Czytanie, PDF,
//     poza akapitem). Gdy kursor stoi w akapicie w trybie Edycja, Ctrl/⌘+K zostaje przy „Wstaw link”
//     jak w Wordzie (app/compose-ui.js).
//   - Ctrl/⌘+Shift+P: bezkolizyjny skrót zapasowy — otwiera Paletę poleceń zawsze, również w trakcie pisania.
//
// 2 sekcje wyników (+ Ostatnio używane w localStorage):
//   1. Narzędzia i polecenia (nazwa, ścieżka w menu/wstążce, skrót, synonimy PL/EN bez diakrytyków)
//   2. Nagłówki otwartego dokumentu (natychmiastowy skok do wybranego nagłówka, bezpieczne textContent)

const dwbCommandPalette = (() => {
  if (typeof SwbCommandPalette === "undefined") return null;

  const tr = (/** @type {string} */ k, /** @type {Record<string, string | number> | undefined} */ params = undefined) =>
    (typeof t === "function" ? t(k, params) : k);
  const byId = (/** @type {string} */ id) => /** @type {HTMLElement | null} */ (document.getElementById(id));
  const btn = (/** @type {string} */ id) => /** @type {HTMLButtonElement | null} */ (document.getElementById(id));
  const hasDoc = () => typeof originalFileBytes !== "undefined" && !!originalFileBytes;
  const isDocx = () => hasDoc() && (typeof currentFileType === "undefined" || currentFileType !== "pdf");
  const isReading = () => typeof readOnlyMode !== "undefined" && !!readOnlyMode;
  const canEdit = () => isDocx() && !isReading();
  const needsDoc = () => !hasDoc();
  const needsDocx = () => !isDocx();
  const needsEdit = () => !canEdit();
  const isEn = () => typeof currentLang === "string" && currentLang === "en";

  const clickId = (/** @type {string} */ id) => () => {
    const el = byId(id);
    if (el) el.click();
  };

  // Niewidoczna kotwica w górnej-środkowej części ekranu: okienka wstążki (tabela, link, symbol…)
  // wywołane z palety otwierają się na środku zamiast w rogu (8, 8) przy ukrytej karcie wstążki.
  /** @type {HTMLElement | null} */
  let anchorEl = null;
  function centerAnchor() {
    if (!anchorEl) {
      anchorEl = document.createElement("span");
      anchorEl.setAttribute("aria-hidden", "true");
      anchorEl.style.cssText = "position:fixed;width:2px;height:2px;pointer-events:none;opacity:0;";
      document.body.append(anchorEl);
    }
    anchorEl.style.left = `${Math.round(window.innerWidth / 2)}px`;
    anchorEl.style.top = `${Math.round(Math.min(180, window.innerHeight * 0.24))}px`;
    return anchorEl;
  }

  const runRibbon = (/** @type {string} */ act, useAnchor = false) => () => {
    if (typeof dwbRibbon !== "undefined" && dwbRibbon?.run) {
      dwbRibbon.run(act, useAnchor ? centerAnchor() : undefined);
    }
  };
  const openPanel = (/** @type {string} */ panelId) => () => {
    if (typeof dwbShortcuts !== "undefined" && dwbShortcuts?.openToolPanel) {
      dwbShortcuts.openToolPanel(panelId);
    }
  };
  const sc = (/** @type {string} */ id) =>
    (typeof dwbShortcuts !== "undefined" && dwbShortcuts?.label ? dwbShortcuts.label(id) : "");

  // Ikony SVG 24×24 (spójne ze wstążką i kołem poleceń)
  const IC = {
    open: '<path d="M3 7a2 2 0 0 1 2-2h4l2 2h8a2 2 0 0 1 2 2v9a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2z"/>',
    newDoc: '<path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><path d="M14 2v6h6M12 12v6M9 15h6"/>',
    file: '<path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><path d="M14 2v6h6"/>',
    save: '<path d="M19 21H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h11l5 5v11a2 2 0 0 1-2 2z"/><path d="M17 21v-8H7v8M7 3v5h8"/>',
    export: '<path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><path d="m7 10 5 5 5-5M12 15V3"/>',
    print: '<path d="M6 9V2h12v7"/><path d="M6 18H4a2 2 0 0 1-2-2v-5a2 2 0 0 1 2-2h16a2 2 0 0 1 2 2v5a2 2 0 0 1-2 2h-2"/><rect x="6" y="14" width="12" height="8"/>',
    camera: '<path d="M14.5 4h-5L7 7H4a2 2 0 0 0-2 2v9a2 2 0 0 0 2 2h16a2 2 0 0 0 2-2V9a2 2 0 0 0-2-2h-3z"/><circle cx="12" cy="13" r="3"/>',
    search: '<circle cx="11" cy="11" r="7"/><path d="m21 21-4.3-4.3"/>',
    replace: '<path d="M3 7h13l-3-3"/><path d="M21 17H8l3 3"/>',
    nav: '<path d="M8 6h13M8 12h13M8 18h13"/><path d="M3 6h.01M3 12h.01M3 18h.01"/>',
    heading: '<path d="M6 4v16M18 4v16M6 12h12"/>',
    edit: '<path d="M12 20h9"/><path d="M16.5 3.5a2.1 2.1 0 0 1 3 3L7 19l-4 1 1-4Z"/>',
    read: '<path d="M2 12s3.5-7 10-7 10 7 10 7-3.5 7-10 7S2 12 2 12Z"/><circle cx="12" cy="12" r="3"/>',
    suggest: '<path d="M21 15a2 2 0 0 1-2 2H7l-4 4V5a2 2 0 0 1 2-2h14a2 2 0 0 1 2 2z"/><path d="M12 6.5v4M10 8.5h4M10 13h4"/>',
    comment: '<path d="M21 15a2 2 0 0 1-2 2H7l-4 4V5a2 2 0 0 1 2-2h14a2 2 0 0 1 2 2z"/>',
    compare: '<path d="M8 3H5a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h3"/><path d="M16 3h3a2 2 0 0 1 2 2v14a2 2 0 0 1-2 2h-3"/><path d="M12 2v20"/>',
    check: '<path d="m9 11 3 3L22 4"/><path d="M21 12v7a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h11"/>',
    stats: '<path d="M18 20V10M12 20V4M6 20v-6"/>',
    undo: '<path d="M3 7v6h6"/><path d="M21 17a9 9 0 0 0-9-9 9 9 0 0 0-6 2.3L3 13"/>',
    redo: '<path d="M21 7v6h-6"/><path d="M3 17a9 9 0 0 1 9-9 9 9 0 0 1 6 2.3l3 2.7"/>',
    table: '<rect x="3" y="4" width="18" height="16" rx="2"/><path d="M3 10h18M3 15h18M9 4v16M15 4v16"/>',
    image: '<rect x="3" y="3" width="18" height="18" rx="2"/><circle cx="9" cy="9" r="2"/><path d="m21 15-3.1-3.1a2 2 0 0 0-2.8 0L6 21"/>',
    link: '<path d="M10 13a5 5 0 0 0 7.5.5l3-3a5 5 0 0 0-7-7l-1.7 1.7"/><path d="M14 11a5 5 0 0 0-7.5-.5l-3 3a5 5 0 0 0 7 7l1.7-1.7"/>',
    pageBreak: '<path d="M6 8V3h12v5M6 16v5h12v-5"/><path d="M3 12h3m4 0h4m4 0h3"/>',
    toc: '<path d="M3 5h18M3 10h12M3 15h18M3 20h12"/>',
    pageBorders: '<rect x="4" y="3" width="16" height="18" stroke-width="3"/><path d="M8.5 9.5h7M8.5 13h7M8.5 16.5h3.5" stroke-width="1.5"/>',
    pageSetup: '<rect x="5" y="3" width="14" height="18" rx="1"/><path d="M2 8h3M2 16h3M19 8h3M19 16h3"/>',
    bullets: '<path d="M9 6h12M9 12h12M9 18h12"/><path d="M4 6h.01M4 12h.01M4 18h.01"/>',
    numbering: '<path d="M10 6h11M10 12h11M10 18h11"/><path d="M4 6h1v4M4 10h2M4 14.5c1-.7 2-.4 2 .5 0 1-2 1.5-2 3h2"/>',
    highlight: '<path d="m9 11-6 6v3h9l3-3"/><path d="m22 12-4.6 4.6a2 2 0 0 1-2.8 0l-5.2-5.2a2 2 0 0 1 0-2.8L14 4"/>',
    format: '<path d="M6 4h8a4 4 0 0 1 0 8H6zM6 12h9a4 4 0 0 1 0 8H6z"/>',
    mail: '<rect x="2" y="4" width="20" height="16" rx="2"/><path d="m22 7-10 6L2 7"/>',
    code: '<path d="m16 18 6-6-6-6M8 6l-6 6 6 6"/>',
    math: '<path d="M4 17l5-5-5-5M12 19h8M13 6h6l-4 7h5"/>',
    spark: '<path d="M12 3l1.8 5.4L19 10l-5.2 1.6L12 17l-1.8-5.4L5 10l5.2-1.6L12 3z"/>',
    wheel: '<circle cx="12" cy="12" r="9"/><circle cx="12" cy="12" r="3"/><path d="M12 3v6M12 15v6M3 12h6M15 12h6"/>',
    theme: '<circle cx="12" cy="12" r="4"/><path d="M12 2v2M12 20v2M4.93 4.93l1.41 1.41M17.66 17.66l1.41 1.41M2 12h2M20 12h2M6.34 17.66l-1.41 1.41M19.07 4.93l-1.41 1.41"/>',
    globe: '<circle cx="12" cy="12" r="9"/><path d="M2 12h20M12 3a14 14 0 0 1 0 18M12 3a14 14 0 0 0 0 18"/>',
    keys: '<rect x="2" y="6" width="20" height="12" rx="2"/><path d="M6 10h.01M10 10h.01M14 10h.01M18 10h.01M7 14h10"/>',
    zoomIn: '<circle cx="11" cy="11" r="7"/><path d="m21 21-4.3-4.3M11 8v6M8 11h6"/>',
    zoomOut: '<circle cx="11" cy="11" r="7"/><path d="m21 21-4.3-4.3M8 11h6"/>',
    fit: '<path d="M8 3H5a2 2 0 0 0-2 2v3M21 8V5a2 2 0 0 0-2-2h-3M3 16v3a2 2 0 0 0 2 2h3M16 21h3a2 2 0 0 0 2-2v-3"/>',
    close: '<path d="M18 6 6 18M6 6l12 12"/>',
    bookmark: '<path d="M19 21l-7-5-7 5V5a2 2 0 0 1 2-2h10a2 2 0 0 1 2 2z"/>',
    calendar: '<rect x="3" y="5" width="18" height="16" rx="2"/><path d="M3 10h18M8 3v4M16 3v4"/>',
    line: '<path d="M3 12h18"/>',
    help: '<circle cx="12" cy="12" r="9"/><path d="M9.1 9a3 3 0 0 1 5.8 1c0 2-3 3-3 3M12 17h.01"/>',
    accept: '<path d="M20 6 9 17l-5-5"/>',
  };

  function getCommands() {
    const needDocMsg = tr("cpNeedDoc");
    const needDocxMsg = tr("cpNeedDocx");
    const needEditMsg = tr("cpNeedEdit");
    const enLang = isEn();
    const readingNow = isReading();
    const suggestingNow = typeof dwbTrack !== "undefined" && !!dwbTrack?.isOn?.();
    const focusNow = document.documentElement.classList.contains("focus-mode");

    return [
      // ── Plik ──
      {
        id: "open-file",
        label: tr("cpCmdOpen"),
        path: tr("cpPathFile"),
        shortcut: sc("open"),
        icon: IC.open,
        starter: true,
        keywords: ["otworz", "wczytaj", "plik", "word", "docx", "pdf", "import", "open", "load", "file"],
        run: () => { if (typeof openFilePicker === "function") openFilePicker(); else clickId("fileInput")(); },
      },
      {
        id: "new-doc",
        label: tr("cpCmdNew"),
        path: tr("cpPathFile"),
        shortcut: sc("newDoc"),
        icon: IC.newDoc,
        starter: true,
        keywords: ["nowy", "pusty", "dokument", "utworz", "szablon", "pismo", "notatka", "new", "blank", "document", "template"],
        run: () => {
          if (typeof composeUi !== "undefined" && composeUi?.openNewDialog) composeUi.openNewDialog();
          else clickId("newDocMenuItem")();
        },
      },
      {
        id: "photo-ocr",
        label: tr("cpCmdPhotoOcr"),
        path: tr("cpPathFile"),
        icon: IC.camera,
        starter: true,
        keywords: ["skan", "skaner", "zdjecie", "aparat", "kamera", "foto", "ocr", "rozpoznawanie tekstu", "sfotografuj", "scan", "photo", "camera", "ocr"],
        run: clickId("photoDocBtn"),
      },
      {
        id: "save",
        label: tr("cpCmdSave"),
        path: tr("cpPathFile"),
        shortcut: sc("save"),
        icon: IC.save,
        starter: true,
        disabled: needsDoc,
        disabledReason: needDocMsg,
        keywords: ["zapisz", "zachowaj", "nadpisz", "docx", "save", "download"],
        run: () => { if (typeof saveDocument === "function") saveDocument(); },
      },
      {
        id: "save-as",
        label: tr("cpCmdSaveAs"),
        path: tr("cpPathFile"),
        shortcut: sc("saveAs"),
        icon: IC.save,
        disabled: needsDoc,
        disabledReason: needDocMsg,
        keywords: ["zapisz jako", "kopia", "pobierz", "save as", "copy"],
        run: () => { if (typeof saveDocumentAs === "function") saveDocumentAs(); },
      },
      {
        id: "print-pdf",
        label: tr("cpCmdPrintPdf"),
        path: tr("cpPathFile"),
        shortcut: sc("print"),
        icon: IC.print,
        starter: true,
        disabled: needsDoc,
        disabledReason: needDocMsg,
        keywords: ["druk", "drukuj", "wydruk", "podglad wydruku", "pdf", "zapisz jako pdf", "eksport pdf", "print", "print preview", "export pdf"],
        run: clickId("printPreviewMenuItem"),
      },
      {
        id: "export-doc",
        label: tr("cpCmdExport"),
        path: tr("cpPathFile"),
        icon: IC.export,
        disabled: needsDoc,
        disabledReason: needDocMsg,
        keywords: ["eksport", "eksportuj", "html", "txt", "markdown", "md", "pdf", "pobierz", "export"],
        run: openPanel("panel-export"),
      },
      {
        id: "metadata",
        label: tr("cpCmdMetadata"),
        path: tr("cpPathFile"),
        icon: IC.file,
        disabled: needsDoc,
        disabledReason: needDocMsg,
        keywords: ["metadane", "informacje", "wlasciwosci", "autor", "tytul", "temat", "info", "metadata", "properties"],
        run: openPanel("panel-metadata"),
      },
      {
        id: "close-doc",
        label: tr("cpCmdCloseDoc"),
        path: tr("cpPathFile"),
        icon: IC.close,
        disabled: needsDoc,
        disabledReason: needDocMsg,
        keywords: ["zamknij dokument", "zamknij plik", "close document", "close file"],
        run: clickId("closeDocBtn"),
      },

      // ── Szukanie i nawigacja ──
      {
        id: "find",
        label: tr("cpCmdFind"),
        path: tr("cpPathHome"),
        shortcut: sc("find"),
        icon: IC.search,
        starter: true,
        disabled: needsDoc,
        disabledReason: needDocMsg,
        keywords: ["szukaj", "znajdz", "wyszukaj tekst", "fraza", "find", "search text"],
        run: runRibbon("find"),
      },
      {
        id: "replace",
        label: tr("cpCmdReplace"),
        path: tr("cpPathHome"),
        shortcut: sc("replace"),
        icon: IC.replace,
        starter: true,
        disabled: needsDocx,
        disabledReason: needDocxMsg,
        keywords: ["zamien", "znajdz i zamien", "podmien", "zamiana", "replace", "find and replace", "substitute"],
        run: () => { if (typeof dwbShortcuts !== "undefined" && dwbShortcuts?.openReplace) dwbShortcuts.openReplace(); },
      },
      {
        id: "structure",
        label: tr("cpCmdStructure"),
        path: tr("cpPathView"),
        icon: IC.nav,
        starter: true,
        disabled: needsDoc,
        disabledReason: needDocMsg,
        keywords: ["nawigacja", "konspekt", "struktura", "naglowki", "rozdzialy", "spis", "outline", "navigation", "headings"],
        run: openPanel("panel-structure"),
      },
      {
        id: "semantic-search",
        label: tr("cpCmdSemantic"),
        path: tr("cpPathAi"),
        icon: IC.spark,
        disabled: needsDoc,
        disabledReason: needDocMsg,
        keywords: ["szukaj po znaczeniu", "semantyczne", "znajdz sens", "sens", "ai szukanie", "semantic search", "meaning"],
        run: openPanel("panel-semantic-search"),
      },
      {
        id: "go-to-page",
        label: tr("cpCmdGoToPage"),
        path: tr("cpPathView"),
        shortcut: sc("goToPage"),
        icon: IC.file,
        disabled: needsDoc,
        disabledReason: needDocMsg,
        keywords: ["przejdz do strony", "skocz do strony", "numer strony", "go to page", "jump to page"],
        run: clickId("statusPage"),
      },

      // ── Tryb pracy, recenzja, porównywanie, korekta, statystyki ──
      {
        id: "toggle-mode",
        label: readingNow ? tr("cpCmdSwitchEdit") : tr("cpCmdSwitchRead"),
        path: tr("cpPathMode"),
        shortcut: sc("mode"),
        icon: readingNow ? IC.edit : IC.read,
        starter: true,
        disabled: needsDocx,
        disabledReason: needDocxMsg,
        keywords: ["tryb", "czytanie", "edycja", "edytuj", "tylko odczyt", "odblokuj", "edit mode", "read mode", "reading"],
        run: runRibbon(readingNow ? "edit" : "read"),
      },
      {
        id: "suggest-mode",
        label: suggestingNow ? tr("cpCmdSuggestOff") : tr("cpCmdSuggestOn"),
        path: tr("cpPathReview"),
        shortcut: sc("track"),
        icon: IC.suggest,
        starter: true,
        disabled: needsDocx,
        disabledReason: needDocxMsg,
        keywords: ["recenzja", "sugerowanie", "sledz zmiany", "sledzenie zmian", "poprawki", "propozycje", "track changes", "suggesting", "redline", "review"],
        run: runRibbon("suggest"),
      },
      {
        id: "compare-docs",
        label: tr("cpCmdCompare"),
        path: tr("cpPathReview"),
        icon: IC.compare,
        starter: true,
        disabled: needsDocx,
        disabledReason: needDocxMsg,
        keywords: ["porownaj", "porownanie", "diff", "roznice", "dwie wersje", "compare", "differences", "versions"],
        run: openPanel("panel-compare"),
      },
      {
        id: "review-panel",
        label: tr("cpCmdReviewPanel"),
        path: tr("cpPathReview"),
        icon: IC.comment,
        disabled: needsDocx,
        disabledReason: needDocxMsg,
        keywords: ["zmiany i komentarze", "panel recenzji", "lista zmian", "komentarze", "review panel", "changes and comments"],
        run: openPanel("panel-review"),
      },
      {
        id: "comment",
        label: tr("cpCmdComment"),
        path: tr("cpPathReview"),
        shortcut: sc("comment"),
        icon: IC.comment,
        disabled: needsEdit,
        disabledReason: needEditMsg,
        keywords: ["komentarz", "dodaj komentarz", "uwaga", "dopisek", "notatka", "comment", "add comment"],
        run: runRibbon("comment", true),
      },
      {
        id: "review-walk",
        label: tr("cpCmdWalk"),
        path: tr("cpPathReview"),
        icon: IC.check,
        disabled: needsDocx,
        disabledReason: needDocxMsg,
        keywords: ["przejrzyj po kolei", "przeglad zmian", "nastepna zmiana", "review one by one", "walk changes"],
        run: runRibbon("walk"),
      },
      {
        id: "accept-all",
        label: tr("cpCmdAcceptAll"),
        path: tr("cpPathReview"),
        icon: IC.accept,
        disabled: needsDocx,
        disabledReason: needDocxMsg,
        keywords: ["akceptuj wszystkie", "przyjmij zmiany", "zatwierdz zmiany", "accept all"],
        run: runRibbon("acceptAll"),
      },
      {
        id: "reject-all",
        label: tr("cpCmdRejectAll"),
        path: tr("cpPathReview"),
        icon: IC.close,
        disabled: needsDocx,
        disabledReason: needDocxMsg,
        keywords: ["odrzuc wszystkie", "cofnij poprawki", "reject all"],
        run: runRibbon("rejectAll"),
      },
      {
        id: "remove-comments",
        label: tr("cpCmdRemoveComments"),
        path: tr("cpPathReview"),
        icon: IC.close,
        disabled: needsDocx,
        disabledReason: needDocxMsg,
        keywords: ["usun komentarze", "skasuj komentarze", "wyczysc komentarze", "remove comments", "delete comments"],
        run: runRibbon("removeComments"),
      },
      {
        id: "grammar",
        label: tr("cpCmdGrammar"),
        path: tr("cpPathReview"),
        icon: IC.check,
        disabled: needsDocx,
        disabledReason: needDocxMsg,
        keywords: ["korekta", "pisownia", "ortografia", "gramatyka", "bledy", "literowki", "styl", "spellcheck", "grammar", "proofing"],
        run: openPanel("panel-grammar"),
      },
      {
        id: "a11y-check",
        label: tr("cpCmdA11y"),
        path: tr("cpPathReview"),
        icon: IC.check,
        disabled: needsDocx,
        disabledReason: needDocxMsg,
        keywords: ["dostepnosc", "wcag", "a11y", "alt", "kontrast", "accessibility", "check accessibility"],
        run: runRibbon("a11y"),
      },
      {
        id: "stats",
        label: tr("cpCmdStats"),
        path: tr("cpPathReview"),
        icon: IC.stats,
        disabled: needsDoc,
        disabledReason: needDocMsg,
        keywords: ["statystyki", "slowa", "wyrazy", "znaki", "liczba slow", "strony", "czas czytania", "word count", "statistics"],
        run: openPanel("panel-stats"),
      },

      // ── Edycja i narzędzia seryjne ──
      {
        id: "undo",
        label: tr("cpCmdUndo"),
        path: tr("cpPathHome"),
        shortcut: sc("undo"),
        icon: IC.undo,
        disabled: () => typeof dwbUndo === "undefined" || !dwbUndo?.canUndo?.(),
        disabledReason: () => (hasDoc() ? "" : needDocMsg),
        keywords: ["cofnij", "wstecz", "anuluj", "undo"],
        run: () => { if (typeof dwbUndo !== "undefined" && dwbUndo?.undo) dwbUndo.undo(); },
      },
      {
        id: "redo",
        label: tr("cpCmdRedo"),
        path: tr("cpPathHome"),
        shortcut: sc("redo"),
        icon: IC.redo,
        disabled: () => typeof dwbUndo === "undefined" || !dwbUndo?.canRedo?.(),
        disabledReason: () => (hasDoc() ? "" : needDocMsg),
        keywords: ["ponow", "przywroc", "redo"],
        run: () => { if (typeof dwbUndo !== "undefined" && dwbUndo?.redo) dwbUndo.redo(); },
      },
      {
        id: "edit-tools",
        label: tr("cpCmdEditTools"),
        path: tr("cpPathHome"),
        icon: IC.edit,
        disabled: needsDocx,
        disabledReason: needDocxMsg,
        keywords: ["narzedzia edycji", "seria", "wielkosc liter", "przytnij", "spacje", "prefiks", "sufiks", "editing tools", "batch", "trim"],
        run: openPanel("panel-edit-tools"),
      },
      {
        id: "mail-merge",
        label: tr("cpCmdMailMerge"),
        path: tr("cpPathMail"),
        icon: IC.mail,
        disabled: needsDocx,
        disabledReason: needDocxMsg,
        keywords: ["korespondencja seryjna", "seria", "csv", "xlsx", "excel", "szablon", "pola", "mail merge", "batch"],
        run: runRibbon("click:#mmPickBtn"),
      },
      {
        id: "placeholders",
        label: tr("cpCmdPlaceholders"),
        path: tr("cpPathMail"),
        icon: IC.code,
        disabled: needsDocx,
        disabledReason: needDocxMsg,
        keywords: ["pola szablonu", "zmienne", "nawiasy", "wypelnij pola", "placeholdery", "placeholders", "template tokens"],
        run: openPanel("panel-placeholders"),
      },
      {
        id: "snippets",
        label: tr("cpCmdSnippets"),
        path: tr("cpPathInsert"),
        icon: IC.code,
        disabled: needsDocx,
        disabledReason: needDocxMsg,
        keywords: ["snippety", "snippet", "fragmenty", "gotowe teksty", "klauzule", "wstawki", "snippets", "reusable text"],
        run: openPanel("panel-snippets"),
      },
      {
        id: "forms-panel",
        label: tr("cpCmdForms"),
        path: tr("cpPathInsert"),
        icon: IC.file,
        disabled: needsDocx,
        disabledReason: needDocxMsg,
        keywords: ["formularze", "pola formularza", "wypelnianie", "checkbox", "forms", "form fields"],
        run: openPanel("panel-forms"),
      },

      // ── Wstawianie ──
      {
        id: "insert-table",
        label: tr("cpCmdTable"),
        path: tr("cpPathInsert"),
        icon: IC.table,
        disabled: needsEdit,
        disabledReason: needEditMsg,
        keywords: ["tabela", "wstaw tabele", "siatka", "wiersze", "kolumny", "table", "insert table"],
        run: runRibbon("table", true),
      },
      {
        id: "insert-image",
        label: tr("cpCmdImage"),
        path: tr("cpPathInsert"),
        icon: IC.image,
        disabled: needsEdit,
        disabledReason: needEditMsg,
        keywords: ["obraz", "obrazek", "zdjecie", "grafika", "ilustracja", "wstaw obraz", "image", "picture", "insert image"],
        run: runRibbon("image"),
      },
      {
        id: "insert-link",
        label: tr("cpCmdLink"),
        path: tr("cpPathInsert"),
        shortcut: sc("link"),
        icon: IC.link,
        disabled: needsEdit,
        disabledReason: needEditMsg,
        keywords: ["link", "hiperlacze", "lacze", "adres url", "odnosnik", "hyperlink", "insert link"],
        run: runRibbon("link", true),
      },
      {
        id: "insert-page-break",
        label: tr("cpCmdPageBreak"),
        path: tr("cpPathInsert"),
        shortcut: sc("pageBreak"),
        icon: IC.pageBreak,
        disabled: needsEdit,
        disabledReason: needEditMsg,
        keywords: ["podzial strony", "nowa strona", "lamanie strony", "page break", "new page"],
        run: runRibbon("pageBreak"),
      },
      {
        id: "insert-toc",
        label: tr("cpCmdToc"),
        path: tr("cpPathInsert"),
        icon: IC.toc,
        disabled: needsEdit,
        disabledReason: needEditMsg,
        keywords: ["spis tresci", "wstaw spis", "aktualizuj spis", "table of contents", "toc"],
        run: runRibbon("toc"),
      },
      {
        id: "insert-hf",
        label: tr("cpCmdHf"),
        path: tr("cpPathInsert"),
        icon: IC.file,
        disabled: needsEdit,
        disabledReason: needEditMsg,
        keywords: ["naglowek i stopka", "stopka", "numer strony", "numeracja stron", "header", "footer", "page number"],
        run: runRibbon("hf"),
      },
      {
        id: "insert-footnote",
        label: tr("cpCmdFootnote"),
        path: tr("cpPathInsert"),
        shortcut: sc("footnote"),
        icon: IC.file,
        disabled: needsEdit,
        disabledReason: needEditMsg,
        keywords: ["przypis dolny", "przypis", "odnośnik na dole", "footnote"],
        run: runRibbon("footnote"),
      },
      {
        id: "insert-endnote",
        label: tr("cpCmdEndnote"),
        path: tr("cpPathInsert"),
        shortcut: sc("endnote"),
        icon: IC.file,
        disabled: needsEdit,
        disabledReason: needEditMsg,
        keywords: ["przypis koncowy", "przypisy na koncu", "endnote"],
        run: runRibbon("endnote"),
      },
      {
        id: "insert-bookmark",
        label: tr("cpCmdBookmark"),
        path: tr("cpPathInsert"),
        shortcut: sc("bookmark"),
        icon: IC.bookmark,
        disabled: needsEdit,
        disabledReason: needEditMsg,
        keywords: ["zakladka", "wstaw zakladke", "kotwica", "bookmark"],
        run: runRibbon("bookmark", true),
      },
      {
        id: "insert-xref",
        label: tr("cpCmdXref"),
        path: tr("cpPathInsert"),
        icon: IC.link,
        disabled: needsEdit,
        disabledReason: needEditMsg,
        keywords: ["odsylacz", "odwolanie", "cross reference", "xref"],
        run: runRibbon("xref", true),
      },
      {
        id: "insert-math",
        label: tr("cpCmdMath"),
        path: tr("cpPathInsert"),
        icon: IC.math,
        disabled: needsEdit,
        disabledReason: needEditMsg,
        keywords: ["rownanie", "wzor", "matematyka", "ulamek", "pierwiastek", "equation", "formula", "math"],
        run: runRibbon("math", true),
      },
      {
        id: "insert-textbox",
        label: tr("cpCmdTextbox"),
        path: tr("cpPathInsert"),
        icon: IC.file,
        disabled: needsEdit,
        disabledReason: needEditMsg,
        keywords: ["pole tekstowe", "ramka tekstowa", "text box", "textbox"],
        run: runRibbon("textbox"),
      },
      {
        id: "insert-symbol",
        label: tr("cpCmdSymbol"),
        path: tr("cpPathInsert"),
        icon: IC.spark,
        disabled: needsEdit,
        disabledReason: needEditMsg,
        keywords: ["symbol", "znak specjalny", "twarda spacja", "myslnik", "euro", "paragraf", "special character"],
        run: runRibbon("symbol", true),
      },
      {
        id: "insert-hrule",
        label: tr("cpCmdHrule"),
        path: tr("cpPathInsert"),
        icon: IC.line,
        disabled: needsEdit,
        disabledReason: needEditMsg,
        keywords: ["linia", "linia pozioma", "separator", "kreska", "horizontal line", "rule"],
        run: runRibbon("hrule"),
      },
      {
        id: "insert-date",
        label: tr("cpCmdDate"),
        path: tr("cpPathInsert"),
        icon: IC.calendar,
        disabled: needsEdit,
        disabledReason: needEditMsg,
        keywords: ["data", "dzisiejsza data", "wstaw date", "today", "insert date"],
        run: runRibbon("date"),
      },
      {
        id: "insert-form-field",
        label: tr("cpCmdFormField"),
        path: tr("cpPathInsert"),
        icon: IC.check,
        disabled: needsEdit,
        disabledReason: needEditMsg,
        keywords: ["pole formularza", "pole wyboru", "lista wyboru", "form field", "dropdown", "checkbox"],
        run: runRibbon("formFields", true),
      },

      // ── Formatowanie i układ ──
      {
        id: "page-setup",
        label: tr("cpCmdPageSetup"),
        path: tr("cpPathLayout"),
        icon: IC.pageSetup,
        disabled: needsEdit,
        disabledReason: needEditMsg,
        keywords: ["marginesy", "uklad strony", "orientacja", "poziomo", "pionowo", "a4", "rozmiar strony", "kolumny", "page setup", "margins", "orientation"],
        run: runRibbon("pageSetup"),
      },
      {
        id: "page-borders",
        label: tr("pageBorders"),
        path: tr("cpPathLayout"),
        icon: IC.pageBorders,
        disabled: needsEdit,
        disabledReason: needEditMsg,
        keywords: ["obramowanie strony", "ramka strony", "ramka wokol strony", "page borders", "page border", "frame"],
        run: runRibbon("ps:borders"),
      },
      {
        id: "fmt-bold",
        label: tr("cpCmdBold"),
        path: tr("cpPathHome"),
        shortcut: sc("bold"),
        icon: IC.format,
        disabled: needsEdit,
        disabledReason: needEditMsg,
        keywords: ["pogrubienie", "gruby", "bold"],
        run: clickId("fmtBold"),
      },
      {
        id: "fmt-italic",
        label: tr("cpCmdItalic"),
        path: tr("cpPathHome"),
        shortcut: sc("italic"),
        icon: IC.format,
        disabled: needsEdit,
        disabledReason: needEditMsg,
        keywords: ["kursywa", "pochylenie", "italic"],
        run: clickId("fmtItalic"),
      },
      {
        id: "fmt-underline",
        label: tr("cpCmdUnderline"),
        path: tr("cpPathHome"),
        shortcut: sc("underline"),
        icon: IC.format,
        disabled: needsEdit,
        disabledReason: needEditMsg,
        keywords: ["podkreslenie", "underline"],
        run: clickId("fmtUnderline"),
      },
      {
        id: "fmt-strike",
        label: tr("cpCmdStrike"),
        path: tr("cpPathHome"),
        icon: IC.format,
        disabled: needsEdit,
        disabledReason: needEditMsg,
        keywords: ["przekreslenie", "strikethrough"],
        run: clickId("fmtStrike"),
      },
      {
        id: "fmt-highlight",
        label: tr("cpCmdHighlight"),
        path: tr("cpPathHome"),
        icon: IC.highlight,
        disabled: needsEdit,
        disabledReason: needEditMsg,
        keywords: ["wyroznienie", "zakreslacz", "podswietlenie", "marker", "highlight"],
        run: runRibbon("highlight"),
      },
      {
        id: "fmt-bullets",
        label: tr("cpCmdBullets"),
        path: tr("cpPathHome"),
        icon: IC.bullets,
        disabled: needsEdit,
        disabledReason: needEditMsg,
        keywords: ["punktory", "lista punktowana", "kropki", "wypunktowanie", "bullets", "bulleted list"],
        run: runRibbon("bullets"),
      },
      {
        id: "fmt-numbering",
        label: tr("cpCmdNumbering"),
        path: tr("cpPathHome"),
        icon: IC.numbering,
        disabled: needsEdit,
        disabledReason: needEditMsg,
        keywords: ["numerowanie", "numeracja", "lista numerowana", "numbering", "numbered list"],
        run: runRibbon("numbering"),
      },
      {
        id: "fmt-para-layout",
        label: tr("cpCmdParaLayout"),
        path: tr("cpPathLayout"),
        icon: IC.nav,
        disabled: needsEdit,
        disabledReason: needEditMsg,
        keywords: ["odstepy", "wciecia", "interlinia", "akapit", "spacing", "indents", "line spacing"],
        run: runRibbon("layoutForm", true),
      },
      {
        id: "fmt-para-border",
        label: tr("cpCmdParaBorder"),
        path: tr("cpPathHome"),
        icon: IC.table,
        disabled: needsEdit,
        disabledReason: needEditMsg,
        keywords: ["obramowanie", "ramka", "tlo akapitu", "cieniowanie", "border", "shading"],
        run: runRibbon("paraBorder", true),
      },
      {
        id: "fmt-tabs",
        label: tr("cpCmdTabs"),
        path: tr("cpPathLayout"),
        icon: IC.line,
        disabled: needsEdit,
        disabledReason: needEditMsg,
        keywords: ["tabulatory", "kropki", "tab stops", "leaders"],
        run: runRibbon("tabsForm", true),
      },
      {
        id: "fmt-font-dialog",
        label: tr("cpCmdFontDialog"),
        path: tr("cpPathHome"),
        shortcut: typeof dwbShortcuts !== "undefined" && dwbShortcuts?.comboText ? dwbShortcuts.comboText("Mod+D") : "",
        icon: IC.format,
        disabled: needsEdit,
        disabledReason: needEditMsg,
        keywords: ["czcionka", "okno czcionki", "kroj pisma", "rozmiar", "kapitaliki", "font dialog"],
        run: runRibbon("fontForm", true),
      },
      {
        id: "fmt-clear",
        label: tr("cpCmdClearFmt"),
        path: tr("cpPathHome"),
        icon: IC.close,
        disabled: needsEdit,
        disabledReason: needEditMsg,
        keywords: ["wyczysc formatowanie", "usun format", "clear formatting"],
        run: clickId("fmtClearBtn"),
      },
      {
        id: "format-marks",
        label: tr("cpCmdFormatMarks"),
        path: tr("cpPathHome"),
        icon: IC.nav,
        disabled: needsDocx,
        disabledReason: needDocxMsg,
        keywords: ["znaki formatowania", "pilcrow", "niewidoczne znaki", "spacje", "akapity", "formatting marks"],
        run: clickId("formatMarksBtn"),
      },

      // ── Widok, powiększenie, AI, aplikacja ──
      {
        id: "zoom-in",
        label: tr("cpCmdZoomIn"),
        path: tr("cpPathView"),
        icon: IC.zoomIn,
        disabled: needsDoc,
        disabledReason: needDocMsg,
        keywords: ["powieksz", "przybliz", "wieksze litery", "zoom in", "larger"],
        run: clickId("zoomInBtn"),
      },
      {
        id: "zoom-out",
        label: tr("cpCmdZoomOut"),
        path: tr("cpPathView"),
        icon: IC.zoomOut,
        disabled: needsDoc,
        disabledReason: needDocMsg,
        keywords: ["pomniejsz", "oddal", "mniejsze litery", "zoom out", "smaller"],
        run: clickId("zoomOutBtn"),
      },
      {
        id: "zoom-fit",
        label: tr("cpCmdZoomFit"),
        path: tr("cpPathView"),
        icon: IC.fit,
        disabled: needsDoc,
        disabledReason: needDocMsg,
        keywords: ["dopasuj", "szerokosc", "powiekszenie 100", "resetuj zoom", "fit width", "zoom fit"],
        run: clickId("zoomFitBtn"),
      },
      {
        id: "focus-mode",
        label: focusNow ? tr("cpCmdFocusOff") : tr("cpCmdFocusOn"),
        path: tr("cpPathView"),
        shortcut: sc("focusMode"),
        icon: IC.fit,
        disabled: needsDoc,
        disabledReason: needDocMsg,
        keywords: ["skupienie", "tryb skupienia", "pelny widok", "ukryj pasek", "focus mode", "zen"],
        run: clickId("focusModeMenuItem"),
      },
      {
        id: "view-settings",
        label: tr("cpCmdViewSettings"),
        path: tr("cpPathView"),
        icon: IC.read,
        keywords: ["ustawienia widoku", "widok mobilny", "widok desktopowy", "autokorekta", "view settings"],
        run: openPanel("panel-view"),
      },
      {
        id: "ask-doc",
        label: tr("cpCmdAskDoc"),
        path: tr("cpPathAi"),
        icon: IC.spark,
        disabled: needsDoc,
        disabledReason: needDocMsg,
        keywords: ["zapytaj", "asystent", "ai", "streszczenie", "podsumuj", "czat z dokumentem", "ask document", "ai assistant"],
        run: openPanel("panel-ask"),
      },
      {
        id: "ai-settings",
        label: tr("cpCmdAiSettings"),
        path: tr("cpPathMenu"),
        icon: IC.spark,
        keywords: ["asystent ai", "ustawienia ai", "model lokalny", "llm", "ai settings", "local ai"],
        run: clickId("aiMenuItem"),
      },
      {
        id: "wheel-editor",
        label: tr("cpCmdWheelEditor"),
        path: tr("cpPathWheel"),
        shortcut: "Q",
        icon: IC.wheel,
        disabled: () => typeof dwbQuickWheel === "undefined" || !dwbQuickWheel?.openEditor,
        keywords: ["kolo polecen", "kolko", "szybkie menu", "edytor kola", "radial", "pie", "quick wheel", "customize wheel"],
        run: () => { if (typeof dwbQuickWheel !== "undefined" && dwbQuickWheel?.openEditor) dwbQuickWheel.openEditor(); },
      },
      {
        id: "toggle-theme",
        label: tr("cpCmdTheme"),
        path: tr("cpPathMenu"),
        icon: IC.theme,
        starter: true,
        keywords: ["motyw", "ciemny", "nocny", "jasny", "tryb ciemny", "tryb jasny", "dark mode", "light mode", "theme", "appearance"],
        run: () => { if (typeof toggleTheme === "function") toggleTheme(); },
      },
      {
        id: "toggle-lang",
        label: enLang ? tr("cpCmdLangPl") : tr("cpCmdLangEn"),
        path: tr("cpPathMenu"),
        icon: IC.globe,
        keywords: ["jezyk", "polski", "angielski", "tlumaczenie", "zmien jezyk", "language", "english", "polish"],
        run: () => { if (typeof setLanguage === "function") setLanguage(enLang ? "pl" : "en"); },
      },
      {
        id: "shortcuts",
        label: tr("cpCmdShortcuts"),
        path: tr("cpPathMenu"),
        shortcut: sc("shortcuts"),
        icon: IC.keys,
        keywords: ["skroty klawiszowe", "klawiatura", "sciagawka", "pomoc", "shortcuts", "hotkeys", "keyboard"],
        run: () => { if (typeof dwbShortcuts !== "undefined" && dwbShortcuts?.open) dwbShortcuts.open(); },
      },
      {
        id: "guide",
        label: tr("cpCmdGuide"),
        path: tr("cpPathMenu"),
        icon: IC.help,
        keywords: ["przewodnik", "przyklad", "pomoc", "instrukcja", "demo", "guide", "sample", "help"],
        run: clickId("guideMenuItem"),
      },
      {
        id: "whats-new",
        label: tr("cpCmdWhatsNew"),
        path: tr("cpPathMenu"),
        icon: IC.spark,
        keywords: ["co nowego", "wersja", "zmiany", "nowosci", "aktualizacje", "changelog", "whats new", "version"],
        run: clickId("whatsNewMenuItem"),
      },
      {
        id: "bug-report",
        label: tr("cpCmdBugReport"),
        path: tr("cpPathMenu"),
        shortcut: sc("bugReport"),
        icon: IC.file,
        keywords: ["zglos blad", "dziennik", "logi", "diagnostyka", "report bug", "logs"],
        run: clickId("bugReportMenuItem"),
      },
    ];
  }

  // ── Sekcja 2: Nagłówki otwartego dokumentu (H1–H6 / spis treści) ──
  function collectHeadings() {
    if (!hasDoc()) return [];
    if (typeof documentStructure !== "undefined" && documentStructure?.outline?.length) {
      const fromOutline = documentStructure.outline.filter((it) => it && it.type === "heading" && it.label);
      if (fromOutline.length) return fromOutline;
    }
    if (typeof documentStructure !== "undefined" && Array.isArray(documentStructure?.headings) && documentStructure.headings.length) {
      return documentStructure.headings;
    }
    return [];
  }

  function jumpToHeading(item) {
    if (!item) return;
    if (typeof jumpToStructureItem === "function" && item.el?.isConnected) {
      jumpToStructureItem(item, { silentSelect: true });
      return;
    }
    if (item.el?.isConnected && typeof item.el.scrollIntoView === "function") {
      item.el.scrollIntoView({ behavior: typeof dwbScrollBehavior === "function" ? dwbScrollBehavior() : "auto", block: "center" });
    }
  }

  function buildHeadingsSection(normQ) {
    const headings = collectHeadings();
    if (!headings.length) return null;

    const qWords = normQ ? normQ.split(/\s+/) : [];
    const asksForHeadings = qWords.some((w) =>
      w === "naglowek" || w === "naglowki" || w === "rozdzial" || w === "rozdzialy" ||
      w === "sekcja" || w === "sekcje" || w === "spis" || w === "heading" || w === "headings" || w === "section"
    );

    const matched = [];
    for (let i = 0; i < headings.length; i++) {
      const h = headings[i];
      const text = String(h.label || h.preview || "").replace(/\s+/g, " ").trim();
      if (!text) continue;
      if (normQ) {
        const normText = SwbCommandPalette.normalizeText(text);
        if (!normText.includes(normQ) && !asksForHeadings) continue;
      }
      const lvl = Number.isFinite(h.level) && h.level >= 1 && h.level <= 6 ? h.level : 1;
      matched.push({
        id: `heading:${h.id || i}`,
        label: text,
        path: tr("cpHeadingJump"),
        badge: `H${lvl}`,
        icon: IC.heading,
        remember: false,
        run: () => jumpToHeading(h),
      });
    }
    if (!matched.length) return null;
    const items = normQ ? matched.slice(0, 12) : matched.slice(0, 8);
    return { id: "headings", title: tr("cpSectionHeadings"), items };
  }

  // ── Utworzenie instancji palety ──
  const paletteText = (/** @type {string} */ k, /** @type {Record<string, string | number>} */ params) => {
    const key = `cp${k.charAt(0).toUpperCase()}${k.slice(1)}`;
    const v = tr(key, params);
    return v === key ? undefined : v;
  };

  function isBlockedByOverlay() {
    if (document.querySelector("dialog[open]")) return true;
    if (document.querySelector('.qwe[data-state="open"]')) return true;
    if (document.querySelector(".image-viewer:not([hidden])")) return true;
    return false;
  }

  // W trybie Edycji z kursorem w akapicie Ctrl/⌘+K należy do „Wstaw link” (app/compose-ui.js),
  // dokładnie jak w Wordzie. Poza tekstem / w Czytaniu / w PDF / bez dokumentu Ctrl/⌘+K otwiera paletę.
  function isLinkShortcutContext(e) {
    if (!e || e.type !== "keydown") return false;
    if (e.defaultPrevented) return true;
    if (isReading() || !hasDoc()) return false;
    return typeof docCaretParagraph === "function" && !!docCaretParagraph(e.target);
  }

  /** @type {boolean} */
  let openedFromEditor = false;
  /** @type {HTMLElement | null} */
  let savedExternalFocus = null;
  /** @type {Range | null} */
  let savedExternalRange = null;
  /** @type {HTMLElement | null} */
  let triggerPrevFocus = null;
  /** @type {HTMLElement | null} */
  let menuPrevFocus = null;

  function isInEditor(/** @type {Element | null} */ el) {
    return !!(el && el.closest?.(".docx-edit-root, .docx-editable-p"));
  }

  const palette = SwbCommandPalette.createCommandPalette({
    storageKey: "dwb-cmd-palette-recent-v1",
    maxRecent: 5,
    t: paletteText,
    label: () => tr("cpLabel"),
    placeholder: () => tr("cpPlaceholder"),
    getCommands,
    getExtraSections: (_rawQ, normQ) => {
      const headings = buildHeadingsSection(normQ);
      return headings ? [headings] : [];
    },
    canOpen: (e) => {
      if (isBlockedByOverlay()) return false;
      if (isLinkShortcutContext(e)) return false;
      return true;
    },
    onOpen: ({ prevFocus }) => {
      const origin = triggerPrevFocus || prevFocus;
      triggerPrevFocus = null;
      openedFromEditor = canEdit() && isInEditor(origin);
      savedExternalFocus = !openedFromEditor && origin && origin !== document.body && origin !== document.documentElement
        ? origin
        : null;
      savedExternalRange = null;
      if (savedExternalFocus?.isContentEditable) {
        const sel = window.getSelection?.();
        if (sel?.rangeCount && savedExternalFocus.contains(sel.anchorNode)) {
          savedExternalRange = sel.getRangeAt(0).cloneRange();
        }
      }
    },
    onClose: ({ restoreFocus, prevFocus }) => {
      if (!restoreFocus) return false;
      if (openedFromEditor && canEdit() && typeof returnFocusToEditor === "function") {
        return returnFocusToEditor(prevFocus);
      }
      if (savedExternalFocus && savedExternalFocus.isConnected && typeof savedExternalFocus.focus === "function") {
        try { savedExternalFocus.focus({ preventScroll: true }); } catch (_) {}
        if (savedExternalRange && savedExternalRange.startContainer?.isConnected) {
          const sel = window.getSelection?.();
          if (sel) {
            sel.removeAllRanges();
            try { sel.addRange(savedExternalRange.cloneRange()); } catch (_) {}
          }
        }
        return true;
      }
      return false;
    },
    onRun: (item) => {
      if (!openedFromEditor || !canEdit() || typeof returnFocusToEditor !== "function") return;
      if (String(item?.id || "").startsWith("heading:")) return;
      if (isBlockedByOverlay() || document.querySelector(".compose-pop")) return;
      if (typeof dwbBackstage !== "undefined" && dwbBackstage?.isOpen?.()) return;
      if (typeof pendingInlineCursor !== "undefined" && pendingInlineCursor) return;
      const active = document.activeElement;
      if (active && active !== document.body && active !== document.documentElement && !active.closest?.("#cmdPaletteBackdrop")) {
        if (active.matches?.("input, textarea, select, [contenteditable='true']") || active.closest?.(".docx-edit-root, dialog[open], .compose-pop")) return;
      }
      returnFocusToEditor(null);
    },
  });

  // Bezkolizyjny skrót zapasowy Ctrl/⌘+Shift+P — działa ZAWSZE, również gdy kursor stoi w tekście (Edycja)
  document.addEventListener("keydown", (e) => {
    if (e.isComposing || e.altKey || !e.shiftKey) return;
    const isApple = typeof dwbShortcuts !== "undefined" && dwbShortcuts?.isApple;
    const mod = isApple ? (e.metaKey && !e.ctrlKey) : (e.ctrlKey || e.metaKey);
    if (!mod) return;
    if (e.code !== "KeyP") return;
    if (palette.isOpen()) {
      e.preventDefault();
      e.stopPropagation();
      palette.close({ restoreFocus: true });
      return;
    }
    if (isBlockedByOverlay()) return;
    e.preventDefault();
    e.stopPropagation();
    palette.open();
  }, true);

  // ── Podpięcie wyzwalaczy UI (wstążka desktop/iPad + menu ⋯ na telefonie 390 px) ──
  function syncTriggerLabels() {
    const triggerBtn = byId("cmdPaletteBtn");
    if (triggerBtn) {
      triggerBtn.setAttribute("aria-label", tr("cpTriggerAria"));
      const kbd = triggerBtn.querySelector("kbd");
      if (kbd && typeof dwbShortcuts !== "undefined" && dwbShortcuts?.comboText) {
        kbd.textContent = dwbShortcuts.comboText("Mod+K");
      }
    }
    const menuItem = byId("cmdPaletteMenuItem");
    if (menuItem) {
      const txt = byId("cmdPaletteMenuText");
      if (txt) txt.textContent = tr("cpMenuLabel");
    }
  }

  function wireTriggers() {
    syncTriggerLabels();
    const captureActive = () => (document.activeElement instanceof HTMLElement ? document.activeElement : null);
    byId("cmdPaletteBtn")?.addEventListener("pointerdown", () => { triggerPrevFocus = captureActive(); }, true);
    byId("cmdPaletteBtn")?.addEventListener("click", () => palette.open());
    byId("appMenuBtn")?.addEventListener("pointerdown", () => { menuPrevFocus = captureActive(); }, true);
    byId("cmdPaletteMenuItem")?.addEventListener("click", () => {
      triggerPrevFocus = menuPrevFocus;
      menuPrevFocus = null;
      if (typeof appFrame !== "undefined" && appFrame?.setMenuOpen) appFrame.setMenuOpen(false);
      else {
        const menu = byId("appMenu");
        if (menu) menu.hidden = true;
        byId("appMenuBtn")?.setAttribute("aria-expanded", "false");
      }
      palette.open();
    });
  }

  if (document.readyState === "loading") {
    document.addEventListener("DOMContentLoaded", wireTriggers);
  } else {
    wireTriggers();
  }

  document.addEventListener("dwb:lang", () => {
    syncTriggerLabels();
    palette.refresh();
  });

  return palette;
})();
