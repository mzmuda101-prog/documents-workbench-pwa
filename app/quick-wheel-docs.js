// @ts-check
// quick-wheel-docs.js — wpięcie wspólnego koła poleceń (quick-wheel.js) w Documents Workbench.
// Koło to SKRÓT do istniejących poleceń (te same funkcje co wstążka: dwbRibbon.run, panele, skróty) — niczego
// nowego tu nie ma. Wzór: quick-wheel-sheet.js w Sheet Workbench.
//
// Otwarcie: środkowy przycisk myszy albo przytrzymane Q (touchpad Maca / iPad z klawiaturą; krótkie stuknięcie Q
// pisze jak zawsze; w Edycji z kursorem w tekście Q pisze literę); na tablecie dotykowym bez myszy także stuknięcie
// dwoma palcami. Na TELEFONIE koła nie ma (decyzja Mateusza). Środkowy przycisk na kartach dokumentów nadal je zamyka.
// Wycinki (8, co 45° od góry zgodnie z ruchem wskazówek): góra i dół = 2 kotwice (domyślnie Znajdź, Zapisz; wspólne dla wszystkich
// miejsc), dolne skosy = 2 „ostatnio użyte” (dopóki historia jest pusta, koło podpowiada pierwsze z puli: Zamień, Sugerowanie),
// a prawy górny skos, prawo, lewo i lewy górny skos = 4 polecenia ZALEŻNE OD MIEJSCA, w którym kliknięto (CONTEXTS niżej: tekst,
// zaznaczenie, nagłówek, tabela, obraz, Czytanie…). Miejsce rozpoznaje contextOf() z elementu pod kursorem i stanu dokumentu.
// To ustawienia DOMYŚLNE: zębatka pod kołem otwiera edytor (moduł quick-wheel.js), w którym każde z 11 miejsc (PLACES) ma własne
// 4 polecenia z boków, a obie kotwice da się zmienić; zapis w localStorage (dwb-quick-wheel-layout-v1).
// Źródła poleceń: ALL niżej to NADPISANIA (opis, skrót, miejsca `places`, `danger`, wiarygodna ikona) i polecenia spoza wstążki;
// resztę wykrywa discoverRibbon() z przycisków wstążki `[data-rb-act]` (wykryte = „auto”: koło je uruchamia, szybki ruch nie).
// Przy dodaniu przycisku do wstążki zwykle nic tu nie zmieniasz. Patrz AGENTS.md. Historię „ostatnich” trzyma moduł koła
// (localStorage), tu tylko zgłaszamy użycia spoza koła (kliknięcia we wstążce; niszczące pomijamy). Polecenia otwierające
// okienko przy przycisku (tabela, link, komentarz…) dostają niewidoczną kotwicę w miejscu koła.

const dwbWheelCommands = (() => {
  const ribbon = (/** @type {string} */ act) => () => {
    if (typeof dwbRibbon !== "undefined" && dwbRibbon) dwbRibbon.run(act, anchorAt());
  };
  const hasDoc = () => typeof originalFileBytes !== "undefined" && !!originalFileBytes;
  const isDocx = () => hasDoc() && currentFileType !== "pdf";
  const canEdit = () => isDocx() && !readOnlyMode;
  const reading = () => typeof readOnlyMode !== "undefined" && readOnlyMode;
  const noDoc = () => !hasDoc();
  const noDocx = () => !isDocx();
  const noEdit = () => !canEdit();
  const clickId = (/** @type {string} */ id) => () => document.getElementById(id)?.click();
  const sc = (/** @type {string} */ id) => (typeof dwbShortcuts !== "undefined" && dwbShortcuts ? dwbShortcuts.label(id) : "");
  const en = () => typeof currentLang !== "undefined" && currentLang === "en";
  const lbl = (/** @type {string} */ pl, /** @type {string} */ e) => () => (en() ? e : pl);

  // środek koła (zapamiętany przy otwarciu) — kotwica dla okienek wstążki (compose-ui openPop liczy położenie z kotwicy)
  let at = { x: innerWidth / 2, y: innerHeight / 2 };
  /** @type {HTMLElement | null} */
  let anchorEl = null;
  function anchorAt() {
    if (!anchorEl) {
      anchorEl = document.createElement("span");
      anchorEl.setAttribute("aria-hidden", "true");
      anchorEl.style.cssText = "position:fixed;width:2px;height:2px;pointer-events:none;opacity:0;";
      document.body.append(anchorEl);
    }
    anchorEl.style.left = `${Math.round(at.x)}px`;
    anchorEl.style.top = `${Math.round(at.y)}px`;
    return anchorEl;
  }

  const ICON = {
    undo: '<path d="M3 7v6h6"/><path d="M21 17a9 9 0 0 0-9-9 9 9 0 0 0-6 2.3L3 13"/>',
    redo: '<path d="M21 7v6h-6"/><path d="M3 17a9 9 0 0 1 9-9 9 9 0 0 1 6 2.3l3 2.7"/>',
    find: '<circle cx="11" cy="11" r="7"/><path d="m21 21-4.3-4.3"/>',
    replace: '<path d="M3 7h13l-3-3"/><path d="M21 17H8l3 3"/>',
    save: '<path d="M19 21H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h11l5 5v11a2 2 0 0 1-2 2z"/><path d="M17 21v-8H7v8M7 3v5h8"/>',
    read: '<path d="M2 12s3.5-7 10-7 10 7 10 7-3.5 7-10 7S2 12 2 12Z"/><circle cx="12" cy="12" r="3"/>',
    edit: '<path d="M12 20h9"/><path d="M16.5 3.5a2.1 2.1 0 0 1 3 3L7 19l-4 1 1-4Z"/>',
    print: '<path d="M6 9V2h12v7"/><path d="M6 18H4a2 2 0 0 1-2-2v-5a2 2 0 0 1 2-2h16a2 2 0 0 1 2 2v5a2 2 0 0 1-2 2h-2"/><rect x="6" y="14" width="12" height="8"/>',
    nav: '<path d="M8 6h13M8 12h13M8 18h13"/><path d="M3 6h.01M3 12h.01M3 18h.01"/>',
    table: '<rect x="3" y="4" width="18" height="16" rx="2"/><path d="M3 10h18M3 15h18M9 4v16M15 4v16"/>',
    image: '<rect x="3" y="3" width="18" height="18" rx="2"/><circle cx="9" cy="9" r="2"/><path d="m21 15-3.1-3.1a2 2 0 0 0-2.8 0L6 21"/>',
    link: '<path d="M10 13a5 5 0 0 0 7.5.5l3-3a5 5 0 0 0-7-7l-1.7 1.7"/><path d="M14 11a5 5 0 0 0-7.5-.5l-3 3a5 5 0 0 0 7 7l1.7-1.7"/>',
    comment: '<path d="M21 15a2 2 0 0 1-2 2H7l-4 4V5a2 2 0 0 1 2-2h14a2 2 0 0 1 2 2z"/>',
    suggest: '<path d="M21 15a2 2 0 0 1-2 2H7l-4 4V5a2 2 0 0 1 2-2h14a2 2 0 0 1 2 2z"/><path d="M12 6.5v4M10 8.5h4M10 13h4"/>',
    bullets: '<path d="M9 6h12M9 12h12M9 18h12"/><path d="M4 6h.01M4 12h.01M4 18h.01"/>',
    numbering: '<path d="M10 6h11M10 12h11M10 18h11"/><path d="M4 6h1v4M4 10h2M4 14.5c1-.7 2-.4 2 .5 0 1-2 1.5-2 3h2"/>',
    pageBreak: '<path d="M6 8V3h12v5M6 16v5h12v-5"/><path d="M3 12h3m4 0h4m4 0h3"/>',
    toc: '<path d="M3 5h18M3 10h12M3 15h18M3 20h12"/>',
    pageSetup: '<rect x="5" y="3" width="14" height="18" rx="1"/><path d="M2 8h3M2 16h3M19 8h3M19 16h3"/>',
    exportDoc: '<path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><path d="m7 10 5 5 5-5M12 15V3"/>',
    open: '<path d="M3 7a2 2 0 0 1 2-2h4l2 2h8a2 2 0 0 1 2 2v9a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2z"/>',
    newDoc: '<path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><path d="M14 2v6h6M12 12v6M9 15h6"/>',
    accept: '<path d="M20 6 9 17l-5-5"/>',
    reject: '<path d="M18 6 6 18M6 6l12 12"/>',
    walk: '<path d="m9 18 6-6-6-6"/>',
    stats: '<path d="M18 20V10M12 20V4M6 20v-6"/>',
    fit: '<path d="M8 3H5a2 2 0 0 0-2 2v3M21 8V5a2 2 0 0 0-2-2h-3M3 16v3a2 2 0 0 0 2 2h3M16 21h3a2 2 0 0 0 2-2v-3"/>',
    mail: '<rect x="2" y="4" width="20" height="16" rx="2"/><path d="m22 7-10 6L2 7"/>',
    highlight: '<path d="m9 11-6 6v3h9l3-3"/><path d="m22 12-4.6 4.6a2 2 0 0 1-2.8 0l-5.2-5.2a2 2 0 0 1 0-2.8L14 4"/>',
    copy: '<rect x="9" y="9" width="12" height="12" rx="2"/><path d="M5 15a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h8a2 2 0 0 1 2 2"/>',
    xref: '<path d="M5 12h14M13 6l6 6-6 6"/><path d="M3 5v14"/>',
    tblInsert: '<rect x="3" y="3" width="14" height="14" rx="2"/><path d="M3 10h14M10 3v14M20 17v6M17 20h6"/>',
    tblDelete: '<rect x="3" y="3" width="14" height="14" rx="2"/><path d="M3 10h14M10 3v14M17 20h6"/>',
    tblMerge: '<rect x="3" y="4" width="18" height="16" rx="2"/><path d="M3 12h4m10 0h4M9 9l-3 3 3 3M15 9l3 3-3 3"/>',
    tblBorders: '<path d="M3 3h18v18H3z"/><path d="M12 3v18M3 12h18" stroke-dasharray="2 2"/>',
    zoom: '<circle cx="11" cy="11" r="7"/><path d="m21 21-4.3-4.3M11 8v6M8 11h6"/>',
    imageReplace: '<rect x="3" y="5" width="13" height="11" rx="1.5"/><path d="m3 14 4-4 3 3"/><path d="M14 20h5a2 2 0 0 0 2-2v-5"/>',
    alt: '<path d="M4 7V5a1 1 0 0 1 1-1h14a1 1 0 0 1 1 1v2"/><path d="M12 4v16M9 20h6"/>',
    wrap: '<rect x="3" y="3" width="8" height="8" rx="1"/><path d="M14 4h7M14 8h7M3 15h18M3 19h18"/>',
    guide: '<circle cx="12" cy="12" r="10"/><path d="M9.1 9a3 3 0 0 1 5.8 1c0 2-3 3-3 3M12 17h.01"/>',
    keyboard: '<rect x="2" y="6" width="20" height="12" rx="2"/><path d="M6 10h.01M10 10h.01M14 10h.01M18 10h.01M7 14h10"/>',
    uncomment: '<path d="M21 15a2 2 0 0 1-2 2H7l-4 4V5a2 2 0 0 1 2-2h14a2 2 0 0 1 2 2z"/><path d="m9 8 6 6M15 8l-6 6"/>',
    compare: '<path d="M8 3H5a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h3"/><path d="M16 3h3a2 2 0 0 1 2 2v14a2 2 0 0 1-2 2h-3"/><path d="M12 2v20"/>',
  };

  /**
   * id · label (PL/EN) · icon · run · disabled · hint (skrót) · act (akcja przycisku wstążki, który to polecenie opisuje: kliknięcie go
   * poza kołem liczy się jako „użyte”, a discoverRibbon go pomija) · track (selektor kontrolki spoza wstążki, jak act) ·
   * places (miejsca, w których polecenie ma sens; brak = wszędzie) · danger (nadpisuje albo usuwa treść: szybki ruch ich nie
   * uruchamia, a kliknięcie ich na wstążce nie trafia do „ostatnich”).
   * @typedef {{ id: string, label: () => string, icon: string, iconFn?: () => string, run: () => unknown, disabled?: () => boolean, hintId?: string, track?: string, desc?: () => string, danger?: boolean, act?: string, places?: string[] }} WheelCmd
   * @param {string} id @param {string} pl @param {string} e @param {keyof typeof ICON} icon @param {() => unknown} run @param {Partial<WheelCmd>} [extra]
   * @returns {WheelCmd}
   */
  const cmd = (id, pl, e, icon, run, extra = {}) => ({ id, label: lbl(pl, e), icon: ICON[icon], run, ...extra });

  // ── miejsce kliknięcia ────────────────────────────────────────────────────
  // Element pod kursorem w chwili otwarcia koła; polecenia obrazu i tabeli działają na NIM, nie na kursorze tekstu.
  /** @type {Element | null} */
  let target = null;
  const cu = () => (typeof composeUi !== "undefined" ? composeUi : null);
  const targetImg = () => /** @type {HTMLImageElement | null} */ (target?.closest?.(SEL.image) || null);
  // kliknięcie przycisku karty obrazu (ta sama funkcja co karta po kliknięciu w obraz; karta pojawia się najpierw)
  const imageCard = (/** @type {string} */ btn) => () => {
    const img = targetImg();
    if (!img) return;
    cu()?.showImageCard(img);
    /** @type {HTMLElement | null} */ (document.querySelector(`.image-card ${btn}`))?.click();
  };
  // Środkowy przycisk nie przenosi kursora (mousedown ma preventDefault), a polecenia dokumentu (lista, podział strony,
  // spis treści, tabela, obraz, odsyłacz) działają tam, gdzie stoi kursor. Dlatego tuż przed wykonaniem ustawiamy kursor
  // w miejscu otwarcia koła; zaznaczenie obejmujące to miejsce zostaje nietknięte. Pozycję liczymy PRZY OTWARCIU
  // (items), bo potem nad miejscem leży już koło i caretPositionFromPoint trafiłby w nie.
  /** @type {Range | null} */
  let caretAt = null;
  /** @param {number} x @param {number} y */
  const rangeFromPoint = (x, y) => {
    const d = /** @type {any} */ (document);
    try {
      if (d.caretPositionFromPoint) {
        const p = d.caretPositionFromPoint(x, y);
        if (!p) return null;
        const r = document.createRange();
        r.setStart(p.offsetNode, p.offset);
        r.collapse(true);
        return r;
      }
      return d.caretRangeFromPoint ? d.caretRangeFromPoint(x, y) : null;
    } catch (_) { return null; }
  };
  const editableAt = (/** @type {Node | null | undefined} */ n) => /** @type {HTMLElement | null} */ ((n && n.nodeType === 1 ? /** @type {Element} */ (n) : n?.parentElement)?.closest?.(".docx-editable-p") || null);
  const placeCaretAtTarget = () => {
    const sel = window.getSelection();
    const block = target?.closest?.(SEL.block);
    if (!sel || !block) return;
    if (sel.rangeCount && !sel.isCollapsed && sel.getRangeAt(0).intersectsNode(block)) return; // zaznaczenie obejmuje to miejsce
    let r = caretAt;
    let p = editableAt(r?.startContainer);
    if (!r || !p || !block.contains(p) && !p.contains(block)) { // brak trafienia (puste pole, margines): koniec akapitu pod kołem
      p = editableAt(target);
      if (!p) return;
      r = document.createRange();
      r.selectNodeContents(p);
      r.collapse(false);
    }
    p.focus({ preventScroll: true });
    sel.removeAllRanges();
    sel.addRange(r);
  };
  const atTarget = (/** @type {() => unknown} */ run) => () => { placeCaretAtTarget(); return run(); };
  // polecenia tabeli działają na komórce pod kołem (też gdy kursor stoi w innej komórce tej samej tabeli)
  const inCell = (/** @type {() => unknown} */ run) => () => { placeCaretAtTarget(); return run(); };

  /** @type {WheelCmd[]} */
  const ALL = [
    // kotwice (góra, dół)
    cmd("find", "Znajdź", "Find", "find", ribbon("find"), { disabled: noDoc, hintId: "find", act: "find" }),
    cmd("save", "Zapisz", "Save", "save", () => saveDocument(), { disabled: noDoc, hintId: "save" }),
    // dokument
    {
      // ikona i napis zależą od stanu: w Czytaniu ołówek → „Edycja”, w Edycji oko → „Czytanie”
      id: "mode", label: () => (reading() ? (en() ? "Edit" : "Edycja") : (en() ? "Read" : "Czytanie")), icon: ICON.edit, iconFn: () => (reading() ? ICON.edit : ICON.read),
      run: () => ribbon(reading() ? "edit" : "read")(), disabled: noDocx, hintId: "mode",
    },
    cmd("nav", "Nawigacja", "Navigation", "nav", ribbon("panel:panel-structure"), { disabled: noDoc, act: "panel:panel-structure" }),
    cmd("print", "Drukuj / PDF", "Print / PDF", "print", clickId("printPreviewMenuItem"), { disabled: noDoc, hintId: "print", track: "#printPreviewMenuItem" }),
    cmd("suggest", "Sugerowanie", "Suggesting", "suggest", ribbon("suggest"), { disabled: noDocx, hintId: "track", act: "suggest" }),
    cmd("stats", "Statystyki", "Statistics", "stats", ribbon("panel:panel-stats"), { disabled: noDoc, act: "panel:panel-stats" }),
    cmd("export", "Eksportuj", "Export", "exportDoc", ribbon("panel:panel-export"), { disabled: noDoc, act: "panel:panel-export" }),
    // tekst
    cmd("bullets", "Punktory", "Bullets", "bullets", atTarget(ribbon("bullets")), { disabled: noEdit, act: "bullets" }),
    cmd("table", "Tabela", "Table", "table", atTarget(ribbon("table")), { disabled: noEdit, act: "table" }),
    cmd("image", "Obraz", "Image", "image", atTarget(ribbon("image")), { disabled: noEdit, act: "image" }),
    // zaznaczenie
    cmd("comment", "Komentarz", "Comment", "comment", ribbon("comment"), { disabled: noEdit, hintId: "comment", act: "comment" }),
    cmd("link", "Link", "Link", "link", ribbon("link"), { disabled: noEdit, hintId: "link", act: "link" }),
    cmd("highlight", "Wyróżnienie", "Text highlight", "highlight", ribbon("highlight"), { disabled: noEdit, act: "highlight" }),
    cmd("copy", "Kopiuj", "Copy", "copy", ribbon("copy"), { disabled: noDoc, act: "copy" }),
    // nagłówek
    cmd("toc", "Spis treści", "Table of contents", "toc", atTarget(ribbon("toc")), { disabled: noEdit, act: "toc" }),
    cmd("pageBreak", "Podział strony", "Page break", "pageBreak", atTarget(ribbon("pageBreak")), { disabled: noEdit, hintId: "pageBreak", act: "pageBreak" }),
    cmd("xref", "Odsyłacz", "Cross-reference", "xref", atTarget(ribbon("xref")), { disabled: noEdit, act: "xref" }),
    // tabela
    cmd("tblInsert", "Wstaw w tabeli", "Insert in table", "tblInsert", inCell(ribbon("tblp:insert")), { places: ["table"], disabled: noEdit, act: "tblp:insert" }),
    cmd("tblDelete", "Usuń w tabeli", "Delete in table", "tblDelete", inCell(ribbon("tblp:delete")), { places: ["table"], danger: true, disabled: noEdit, act: "tblp:delete" }),
    cmd("tblMerge", "Scal komórki", "Merge cells", "tblMerge", inCell(ribbon("tblp:merge")), { places: ["table"], disabled: noEdit, act: "tblp:merge" }),
    cmd("tblBorders", "Ramki tabeli", "Table borders", "tblBorders", inCell(ribbon("tblp:borders")), { places: ["table"], disabled: noEdit, act: "tblp:borders" }),
    // obraz (Podgląd działa też w Czytaniu — viewer nie wymaga Edycji)
    cmd("imgView", "Podgląd", "Preview", "zoom", () => { const i = targetImg(); if (i && typeof imageViewer !== "undefined") imageViewer.open(i); }, { places: ["image", "readImage"], disabled: noDoc }),
    cmd("imgReplace", "Zastąp obraz", "Replace image", "imageReplace", imageCard(".ic-replace"), { places: ["image"], disabled: noEdit }),
    cmd("imgAlt", "Opis ALT", "Alt text", "alt", imageCard(".ic-alt"), { places: ["image"], disabled: noEdit }),
    cmd("imgWrap", "Zawijanie", "Text wrapping", "wrap", imageCard(".ic-wrap"), { places: ["image"], disabled: noEdit }),
    // bez dokumentu
    cmd("open", "Otwórz plik", "Open file", "open", () => openFilePicker(), { hintId: "open" }),
    cmd("newDoc", "Nowy dokument", "New document", "newDoc", clickId("newDocMenuItem"), { track: "#newDocMenuItem" }),
    cmd("guide", "Przewodnik", "Guide", "guide", clickId("guideMenuItem")),
    cmd("shortcuts", "Skróty", "Shortcuts", "keyboard", clickId("shortcutsMenuItem")),
    // tylko jako „ostatnio użyte” (bez stałego miejsca w żadnym miejscu koła)
    cmd("undo", "Cofnij", "Undo", "undo", () => dwbUndo.undo(), { disabled: () => typeof dwbUndo === "undefined" || !dwbUndo.canUndo(), hintId: "undo" }),
    cmd("redo", "Ponów", "Redo", "redo", () => dwbUndo.redo(), { disabled: () => typeof dwbUndo === "undefined" || !dwbUndo.canRedo(), track: "#redoBtn" }),
    cmd("replace", "Zamień", "Replace", "replace", ribbon("replace"), { disabled: noDoc, act: "replace" }),
    cmd("numbering", "Numeracja", "Numbering", "numbering", atTarget(ribbon("numbering")), { disabled: noEdit, act: "numbering" }),
    cmd("pageSetup", "Marginesy i układ", "Margins and layout", "pageSetup", ribbon("pageSetup"), { disabled: noEdit, act: "pageSetup" }),
    cmd("acceptAll", "Akceptuj wszystkie", "Accept all", "accept", ribbon("acceptAll"), { danger: true, disabled: noDocx, act: "acceptAll" }),
    cmd("rejectAll", "Odrzuć wszystkie", "Reject all", "reject", ribbon("rejectAll"), { danger: true, disabled: noDocx, act: "rejectAll" }),
    cmd("removeComments", "Usuń komentarze", "Remove comments", "uncomment", ribbon("removeComments"), { danger: true, disabled: noDocx, act: "removeComments" }),
    cmd("walk", "Przejrzyj po kolei", "Review one by one", "walk", ribbon("walk"), { disabled: noDocx, act: "walk" }),
    cmd("compare", "Porównaj wersje", "Compare versions", "compare", ribbon("panel:panel-compare"), { disabled: noDocx, act: "panel:panel-compare" }),
    cmd("mailMerge", "Seria z CSV/XLSX", "Merge from CSV/XLSX", "mail", ribbon("click:#mmPickBtn"), { disabled: noDocx, act: "click:#mmPickBtn" }),
  ];

  // Opis w środku koła po 400 ms nad wycinkiem: JEDNO zdanie, PL / EN.
  /** @type {Record<string, [string, string]>} */
  const DESC = {
    find: ["Znajduje tekst w całym dokumencie.", "Finds text in the whole document."],
    save: ["Zapisuje dokument do pliku.", "Saves the document to a file."],
    mode: ["Przełącza dokument między Czytaniem a Edycją.", "Switches the document between reading and editing."],
    nav: ["Otwiera panel z nagłówkami, z którego przeskoczysz w dowolne miejsce.", "Opens the headings panel so you can jump anywhere."],
    print: ["Pokazuje podgląd wydruku i pozwala zapisać PDF.", "Shows the print preview and lets you save a PDF."],
    suggest: ["Włącza Sugerowanie: Twoje poprawki zostają widoczne jako propozycje.", "Turns on Suggesting: your edits stay visible as suggestions."],
    stats: ["Pokazuje liczbę słów, znaków i stron.", "Shows word, character and page counts."],
    export: ["Zapisuje dokument w innym formacie.", "Saves the document in another format."],
    bullets: ["Zamienia akapit w listę punktowaną.", "Turns the paragraph into a bulleted list."],
    table: ["Wstawia tabelę w miejscu kursora.", "Inserts a table at the cursor."],
    image: ["Wstawia obraz z pliku w miejscu kursora.", "Inserts an image from a file at the cursor."],
    comment: ["Dodaje komentarz do zaznaczonego tekstu.", "Adds a comment to the selected text."],
    link: ["Zamienia zaznaczony tekst w link.", "Turns the selected text into a link."],
    highlight: ["Wyróżnia zaznaczony tekst kolorem.", "Marks the selected text with a color."],
    copy: ["Kopiuje zaznaczony tekst do schowka.", "Copies the selected text to the clipboard."],
    toc: ["Wstawia spis treści zbudowany z nagłówków.", "Inserts a table of contents built from the headings."],
    pageBreak: ["Zaczyna nową stronę w tym miejscu.", "Starts a new page here."],
    xref: ["Wstawia odsyłacz do nagłówka lub zakładki.", "Inserts a reference to a heading or bookmark."],
    tblInsert: ["Dodaje wiersz lub kolumnę w tej tabeli.", "Adds a row or column to this table."],
    tblDelete: ["Usuwa wiersz, kolumnę lub całą tabelę.", "Deletes a row, a column or the whole table."],
    tblMerge: ["Scala zaznaczone komórki w jedną.", "Merges the selected cells into one."],
    tblBorders: ["Zmienia obramowanie i wygląd tabeli.", "Changes the table borders and look."],
    imgView: ["Powiększa obraz w podglądzie.", "Enlarges the image in a viewer."],
    imgReplace: ["Podmienia obraz na inny plik.", "Replaces the image with another file."],
    imgAlt: ["Dodaje opis obrazu dla czytników ekranu.", "Adds an image description for screen readers."],
    imgWrap: ["Ustawia, jak tekst opływa obraz.", "Sets how the text wraps around the image."],
    open: ["Otwiera dokument z dysku.", "Opens a document from your device."],
    newDoc: ["Tworzy pusty dokument.", "Creates a blank document."],
    guide: ["Otwiera przewodnik po aplikacji.", "Opens the guide to the app."],
    shortcuts: ["Pokazuje listę skrótów klawiszowych.", "Shows the list of keyboard shortcuts."],
    undo: ["Cofa ostatnią zmianę.", "Reverts the last change."],
    redo: ["Przywraca cofniętą zmianę.", "Brings back the change you undid."],
    replace: ["Zamienia znalezione fragmenty tekstu na inne.", "Replaces found pieces of text with others."],
    numbering: ["Zamienia akapit w listę numerowaną.", "Turns the paragraph into a numbered list."],
    pageSetup: ["Ustawia rozmiar strony, marginesy i orientację.", "Sets the page size, margins and orientation."],
    acceptAll: ["Akceptuje wszystkie zmiany w dokumencie.", "Accepts all changes in the document."],
    rejectAll: ["Odrzuca wszystkie zmiany w dokumencie.", "Rejects all changes in the document."],
    removeComments: ["Usuwa wszystkie komentarze z dokumentu.", "Removes all comments from the document."],
    walk: ["Przechodzi po zmianach jedna po drugiej.", "Steps through the changes one by one."],
    compare: ["Porównuje dokument z innym plikiem.", "Compares the document with another file."],
    mailMerge: ["Wypełnia szablon danymi z tabeli CSV lub XLSX.", "Fills the template with data from a CSV or XLSX table."],
  };
  for (const c of ALL) { const d = DESC[c.id]; if (d) c.desc = () => (en() ? d[1] : d[0]); }
  const BY_ID = new Map(ALL.map((c) => [c.id, c]));

  // ── konteksty: 4 polecenia na miejsce, w kolejności prawy górny skos, prawo, lewo, lewy górny skos ──
  // Zasada: PRAWO = główne polecenie miejsca; LEWO = tryb dokumentu (Czytanie/Edycja) wszędzie, gdzie ma sens,
  // żeby ręka zapamiętała jedno miejsce. Kotwice (Szukaj, Zapisz) i polecenia z kotwic nie powtarzają się w listach.
  const ANCHORS = ["find", "save"];
  /** @type {Record<string, string[]>} */
  const CONTEXTS = {
    none: ["open", "newDoc", "guide", "shortcuts"], // brak dokumentu: nie ma w czym szukać ani czego zapisać
    pdf: ["nav", "print", "export", "stats"], // PDF jest tylko do oglądania: bez poleceń edycji
    default: ["nav", "print", "mode", "suggest"], // Edycja, kliknięcie poza tekstem (pole między stronami, margines)
    text: ["bullets", "table", "mode", "image"], // Edycja, zwykły akapit bez zaznaczenia: wstawianie
    selection: ["comment", "link", "highlight", "copy"], // Edycja, zaznaczony tekst
    heading: ["nav", "toc", "pageBreak", "xref"], // Edycja, nagłówek: struktura dokumentu
    table: ["tblInsert", "tblMerge", "tblBorders", "tblDelete"], // Edycja, komórka tabeli; Usuń (niszczące) na skosie, nie po drodze
    image: ["imgView", "imgReplace", "imgAlt", "imgWrap"], // Edycja, obraz
    reading: ["nav", "print", "mode", "stats"], // Czytanie
    readSel: ["copy", "print", "mode", "stats"], // Czytanie, zaznaczony tekst
    readImage: ["imgView", "print", "mode", "stats"], // Czytanie, obraz
  };
  // Miejsca dla edytora koła (zębatka): id = klucz CONTEXTS, domyślne 4 boki = CONTEXTS[id]. Kolejność = kolejność w edytorze;
  // OSTATNIE jest zapasowe (moduł bierze je, gdy placeOf zwróci coś nieznanego), więc „poza tekstem” stoi na końcu.
  const PLACE_LABELS = /** @type {[string, string, string][]} */ ([
    ["text", "Akapit (Edycja)", "Paragraph (Edit)"], ["selection", "Zaznaczony tekst (Edycja)", "Selected text (Edit)"],
    ["heading", "Nagłówek (Edycja)", "Heading (Edit)"], ["table", "Tabela (Edycja)", "Table (Edit)"], ["image", "Obraz (Edycja)", "Image (Edit)"],
    ["reading", "Czytanie", "Reading"], ["readSel", "Czytanie: zaznaczony tekst", "Reading: selected text"], ["readImage", "Czytanie: obraz", "Reading: image"],
    ["pdf", "Dokument PDF", "PDF document"], ["none", "Bez dokumentu", "No document"], ["default", "Poza tekstem (Edycja)", "Outside the text (Edit)"],
  ]);
  const PLACES = PLACE_LABELS.map(([id, pl, e]) => ({ id, label: lbl(pl, e), items: CONTEXTS[/** @type {string} */ (id)] }));

  // selektory miejsc w dokumencie (podgląd stron: .docx-preview-host)
  const SEL = {
    image: ".docx-preview-host img",
    cell: ".docx-preview-host td, .docx-preview-host th",
    block: ".docx-preview-host p, .docx-preview-host h1, .docx-preview-host h2, .docx-preview-host h3, .docx-preview-host h4, .docx-preview-host h5, .docx-preview-host h6, .docx-preview-host td, .docx-preview-host th",
    para: ".docx-preview-host p, .docx-preview-host h1, .docx-preview-host h2, .docx-preview-host h3, .docx-preview-host h4, .docx-preview-host h5, .docx-preview-host h6",
  };

  /**
   * Miejsce kliknięcia → klucz z CONTEXTS. Czysta funkcja: stan dokumentu i zaznaczenia dostaje w `s`
   * (testy w scripts/quick-wheel-docs-test.js), element tylko pyta o `closest`.
   * Pierwszeństwo: brak dokumentu, PDF, [Czytanie: obraz, zaznaczenie] albo [Edycja: obraz, zaznaczenie
   * (obejmujące kilka komórek = tabela), komórka, nagłówek, akapit], reszta = domyślne.
   * @param {{ closest?: (sel: string) => any } | null | undefined} el
   * @param {{ hasDoc: boolean, docx: boolean, reading: boolean, selectionIn: (block: any) => boolean, multiCell: (cell: any) => boolean, isHeading: (p: any) => boolean }} s
   */
  const contextOf = (el, s) => {
    if (!s.hasDoc) return "none";
    if (!s.docx) return "pdf";
    const img = el?.closest?.(SEL.image);
    const block = el?.closest?.(SEL.block);
    const picked = !!block && s.selectionIn(block);
    if (s.reading) return img ? "readImage" : picked ? "readSel" : "reading";
    if (img) return "image";
    const cell = el?.closest?.(SEL.cell);
    if (picked) return cell && s.multiCell(cell) ? "table" : "selection";
    if (cell) return "table";
    const p = el?.closest?.(SEL.para);
    return p ? (s.isHeading(p) ? "heading" : "text") : "default";
  };

  // stan dokumentu i zaznaczenia z prawdziwej strony
  const liveState = () => ({
    hasDoc: hasDoc(),
    docx: isDocx(),
    reading: reading(),
    selectionIn: (/** @type {Node} */ block) => {
      const sel = window.getSelection();
      return !!sel && sel.rangeCount > 0 && !sel.isCollapsed && sel.getRangeAt(0).intersectsNode(block);
    },
    // zaznaczenie obejmuje co najmniej dwie komórki tej samej tabeli (scalanie, obramowanie): koło tabeli
    multiCell: (/** @type {Element} */ cell) => {
      const sel = window.getSelection();
      if (!sel || !sel.rangeCount) return false;
      const r = sel.getRangeAt(0);
      let n = 0;
      for (const c of cell.closest("table")?.querySelectorAll("td, th") || []) if (r.intersectsNode(c) && ++n > 1) return true;
      return false;
    },
    isHeading: (/** @type {Element} */ p) => /^H[1-6]$/.test(p.tagName) || (typeof styleHeadingLevel === "function" && styleHeadingLevel(p) > 0),
  });

  /**
   * Miejsce otwarcia liczone RAZ na otwarcie (zapamiętane w ctx.docs): zapisuje element pod kursorem, środek koła i pozycję kursora
   * tekstu dla poleceń, które działają na tym miejscu. Podgląd w edytorze (ctx.preview) niczego nie ustawia.
   * @param {{ target?: Element | null, x?: number, y?: number, preview?: boolean, place?: string, docs?: string } | undefined} ctx  kontekst z modułu koła
   */
  const contextFor = (ctx) => {
    if (ctx?.preview) return ctx.place || "default";
    if (ctx?.docs) return ctx.docs;
    target = ctx?.target || null;
    if (typeof ctx?.x === "number") at = { x: ctx.x, y: ctx.y ?? at.y }; // szybki ruch (tryb ekspercki) nie woła onOpen: kotwicę okienek ustawiamy tu
    caretAt = typeof ctx?.x === "number" ? rangeFromPoint(ctx.x, ctx.y) : null;
    const key = contextOf(target, liveState());
    if (ctx) ctx.docs = key; // onPick i testy widzą, jaki zestaw wybrano
    return key;
  };

  /** Polecenie dla modułu: ikona i podpowiedź skrótu liczone przy każdym otwarciu (język, tryb, miejsce). */
  const forWheel = (/** @type {string} */ id) => {
    const c = /** @type {WheelCmd} */ (BY_ID.get(id));
    return { ...c, icon: c.iconFn ? c.iconFn() : c.icon, hint: c.hintId ? sc(c.hintId) : undefined };
  };

  // Kolejność = kolejność „ostatnich” przy pustej historii: Zamień i Sugerowanie (działają także w Czytaniu, w którym apka startuje),
  // reszta po kolei. Kotwice i polecenia stojące na kole moduł wyklucza z puli sam.
  const HINT_FIRST = ["replace", "suggest"];
  const COMMANDS = [...HINT_FIRST.map((id) => /** @type {WheelCmd} */ (BY_ID.get(id))), ...ALL.filter((c) => !HINT_FIRST.includes(c.id))];
  /** Wszystkie polecenia ręczne (nadpisania i polecenia spoza wstążki), te same w każdym miejscu; `places` ogranicza do miejsc, gdzie mają sens. */
  const commandsFor = () => COMMANDS.map((c) => forWheel(c.id));

  // ── polecenia wykryte automatycznie: przyciski wstążki są jedynym źródłem prawdy ──
  // Wstążka (#ribbon, przyciski z data-rb-act) ma polecenia z podpisem i ikoną; koło czyta je stąd, więc nowy przycisk dodany do
  // wstążki sam trafia do edytora i do „ostatnich”, bez zmian w kole. Wykryte = „auto”: wybierzesz je w edytorze i uruchomisz
  // z koła, ale szybki ruch (tryb ekspercki) ich nie uruchamia, dopóki nie opiszemy ich w ALL (pole `act` = akcja przycisku).
  // Polecenie niszczące (kasuje albo nadpisuje treść) dostaje `danger: true`: DANGER_ACTS niżej albo słowo „usuń/odrzuć…” w podpisie.
  const SKIP_ACTS = new Set(["file", "edit", "read"]); // Plik (backstage) i tryby mają własne miejsca (Czytanie/Edycja = polecenie „mode”)
  const RB_SKIP = ".rb-nudge, .rb-tab, .rb-launch"; // przewijanie wstążki i „Więcej ustawień” (zawsze to samo słowo) to nie polecenia
  const RB_NOICON = '<rect x="4" y="4" width="16" height="16" rx="4"/><circle cx="12" cy="12" r="1.6"/>';
  const DANGER_ACTS = new Set(["paste", "cut", "acceptAll", "rejectAll", "removeComments", "tblp:delete"]);
  const DANGER_WORDS = /usuń|usun|odrzuć|odrzuc|wyczyść|wyczysc|delete|remove|reject|clear|discard/i;
  // działają bez Edycji (Czytanie, PDF): panele, widok, kopiowanie, Szukaj; reszta wymaga dokumentu docx w Edycji
  const READ_OK = /^(panel:|fullscreen$|sectionStrip$|aiSettings$|copy$|find$|zoom|a11y$|lang$|suggest$)/;
  const NEEDS_NO_DOC = /^(fullscreen$|aiSettings$)/;
  const rbLabel = (/** @type {HTMLElement} */ b) => (b.getAttribute("aria-label") || b.querySelector("span:not([aria-hidden])")?.textContent || b.textContent || "").replace(/\s+/g, " ").replace(/[▾▸]/g, "").trim();
  /** Opis i skrót z podpowiedzi przycisku „Wklej (Ctrl/⌘+V)”: skrót w nawiasie na końcu idzie do `hint`, reszta do opisu (jeśli różni się od podpisu). */
  const rbHint = (/** @type {HTMLElement} */ b, /** @type {string} */ label) => {
    const raw = ((en() ? b.dataset.hintEn : b.dataset.hintPl) || "").replace(/\s+/g, " ").trim();
    const m = raw.match(/^(.*?)\s*\(((?:[^()]*(?:Ctrl|⌘|Alt|Shift|F\d+)[^()]*))\)\s*$/);
    const text = (m ? m[1] : raw).trim().slice(0, 140);
    return { desc: text && text.toLowerCase() !== label.toLowerCase() ? text : "", hint: m ? m[2].trim() : "" };
  };
  const rbIcon = (/** @type {HTMLElement} */ b) => { const v = b.querySelector("svg"); return v && v.getAttribute("viewBox") === "0 0 24 24" ? v.innerHTML : RB_NOICON; };
  const rbActs = new Set(ALL.map((c) => c.act).filter(Boolean)); // przyciski opisane w ALL: nie wykrywamy ich drugi raz
  const isDangerAct = (/** @type {string} */ a, /** @type {string} */ label) => DANGER_ACTS.has(a) || DANGER_WORDS.test(label);
  /** Polecenia wstążki, których nie opisuje ALL (kolejność jak na wstążce, klony Klasycznej pomijane). Wyjątek albo brak wstążki = pusta lista. */
  const discoverRibbon = () => {
    const seen = new Set(), out = [];
    for (const b of /** @type {NodeListOf<HTMLElement>} */ (document.querySelectorAll("#ribbon [data-rb-act]"))) {
      const a = b.dataset.rbAct || "", label = rbLabel(b);
      if (!a || !label || seen.has(a) || SKIP_ACTS.has(a) || rbActs.has(a) || b.matches(RB_SKIP)) continue;
      seen.add(a);
      const { desc, hint } = rbHint(b, label);
      out.push({
        id: `rb-act-${a}`, label, desc, hint, icon: rbIcon(b), danger: isDangerAct(a, label) || undefined,
        disabled: () => (NEEDS_NO_DOC.test(a) ? false : noDoc() || (!READ_OK.test(a) && !canEdit()) || !b.isConnected || /** @type {HTMLButtonElement} */ (b).disabled),
        run: atTarget(ribbon(a)),
      });
    }
    return out;
  };

  return {
    ALL, COMMANDS, CONTEXTS, ANCHORS, PLACES, SEL, contextOf, contextFor, forWheel, commandsFor, discoverRibbon, isDangerAct, rbActs, rbLabel,
    setCenter: (/** @type {{x:number,y:number}} */ p) => { at = p; },
  };
})();

const dwbQuickWheel = (() => {
  if (typeof SwbQuickWheel === "undefined") return null;
  const { ALL, ANCHORS, PLACES, commandsFor, discoverRibbon, contextFor, isDangerAct, rbLabel: rbLabelOf, setCenter } = dwbWheelCommands;
  // Telefon (dotyk jako główne wejście i krótszy bok ekranu < 700 px) = koła nie ma. Tablet = krótszy bok ≥ 700 px —
  // niezależnie od myszy, gładzika czy klawiatury (iPad z Magic Keyboard zgłasza (any-pointer: fine), a dwa dotknięcia
  // i tak są typu touch; wcześniejszy warunek „bez myszy” wyłączał gest na takim iPadzie).
  const coarseMq = matchMedia("(pointer: coarse)");
  const shortSide = () => Math.min(screen.width, screen.height);
  const isPhone = () => coarseMq.matches && shortSide() < 700;
  const isTablet = () => shortSide() >= 700;

  // Tryb ekspercki (Widok → pole „Szybki ruch w kole poleceń”, domyślnie wyłączony): szybki ruch uruchamia polecenie bez
  // rysowania koła. Na telefonie koła nie ma, więc pole też jest ukryte.
  const EXPERT_KEY = "dwb-quick-wheel-expert-v1";
  const expertBox = /** @type {HTMLInputElement | null} */ (document.getElementById("qwExpert"));
  let expert = false;
  try { expert = localStorage.getItem(EXPERT_KEY) === "1"; } catch (_) { /* tryb prywatny */ }
  if (expertBox) {
    expertBox.checked = expert;
    expertBox.addEventListener("change", () => {
      expert = expertBox.checked;
      try { localStorage.setItem(EXPERT_KEY, expert ? "1" : "0"); } catch (_) { /* pełny zapis */ }
    });
    const field = expertBox.closest("label");
    const sync = () => { if (field) field.hidden = isPhone(); };
    sync();
    addEventListener("resize", sync);
  }

  // Teksty edytora (moduł ma angielskie zapasowe): klucz „title” → qweTitle w language.js; brak = undefined = zapasowy
  const editorText = (/** @type {string} */ k) => { const key = `qwe${k.charAt(0).toUpperCase()}${k.slice(1)}`; const v = t(key); return v === key ? undefined : v; };
  const en = () => typeof currentLang !== "undefined" && currentLang === "en";

  const wheel = SwbQuickWheel.createQuickWheel({
    expert: () => expert && !isPhone(),
    anchors: ANCHORS,
    commands: commandsFor,
    discover: discoverRibbon,
    places: PLACES,
    placeOf: contextFor,
    storageKey: "dwb-quick-wheel-v1",
    layoutKey: "dwb-quick-wheel-layout-v1",
    t: editorText,
    customizeLabel: () => (en() ? "Customize wheel" : "Dostosuj koło"),
    label: () => (en() ? "Quick commands" : "Szybkie polecenia"),
    twoFingerTap: isTablet,
    // „pole edycji” dla klawisza Q: akapit/komórka w trybie Edycja (isContentEditable obejmuje też pola w nich); w Czytaniu Q jest wolne
    isEditable: (/** @type {Element} */ el) => !!(/** @type {HTMLElement} */ (el).isContentEditable || el.closest?.(".docx-editable-p[contenteditable], .docx-edit-root[contenteditable]")),
    // nie otwieramy: na telefonie; nad kartami dokumentów (środkowy przycisk zamyka kartę); przy oknie (dialog) i okienku
    // wstążki (.compose-pop); nad linkiem (środkowy przycisk = zwykłe zachowanie przeglądarki)
    canOpen: (/** @type {Event} */ e) => !isPhone()
      && !document.querySelector("dialog[open]")
      && !(e.target instanceof Element && e.target.closest("#docTabs, .compose-pop, a[href]")),
    onOpen: (/** @type {{x:number,y:number}} */ p) => setCenter({ x: p.x, y: p.y }),
    onPick: (/** @type {any} */ item) => { item.run(); },
  });

  // Polecenie użyte poza kołem (wstążka Uproszczona i Klasyczna, Cofnij/Ponów) też trafia do „ostatnich”. Wyjątek: polecenie, które
  // nadpisuje albo usuwa treść (danger: Wklej, Wytnij, Usuń w tabeli, Akceptuj/Odrzuć wszystkie…) — takie nigdy nie ląduje w „ostatnich”,
  // bo jedno puszczenie gestu na dolnym skosie uruchomiłoby je bez potwierdzenia.
  document.addEventListener("click", (e) => {
    const target = e.target instanceof Element ? e.target : null;
    if (!target || target.closest(".qw")) return;
    const rb = /** @type {HTMLElement | null} */ (target.closest("#ribbon [data-rb-act]"));
    if (rb) {
      const a = rb.dataset.rbAct || "";
      const own = ALL.find((c) => c.act === a);
      if (own ? own.danger : isDangerAct(a, rbLabelOf(rb))) return;
      if (a !== "edit" && a !== "read" && a !== "file") wheel.noteUsed(own ? own.id : `rb-act-${a}`);
      return;
    }
    for (const c of ALL) {
      if (c.track && target.closest(c.track)) { if (!c.danger) wheel.noteUsed(c.id); break; }
    }
  }, true);

  return wheel;
})();
