// @ts-check
// quick-wheel-docs.js — wpięcie wspólnego koła poleceń (quick-wheel.js) w Documents Workbench.
// Koło to SKRÓT do istniejących poleceń (te same funkcje co wstążka: dwbRibbon.run, panele, skróty) — niczego
// nowego tu nie ma. Wzór: quick-wheel-sheet.js w Sheet Workbench.
//
// Otwarcie: środkowy przycisk myszy albo przytrzymane Q (touchpad Maca / iPad z klawiaturą; krótkie stuknięcie Q
// pisze jak zawsze; w Edycji z kursorem w tekście Q pisze literę); na tablecie dotykowym bez myszy także stuknięcie
// dwoma palcami. Na TELEFONIE koła nie ma (decyzja Mateusza). Środkowy przycisk na kartach dokumentów nadal je zamyka.
// Wycinki (8, co 45° od góry zgodnie z ruchem wskazówek): 6 stałych + 2 „ostatnio użyte” (dolne skosy; dopóki historia
// jest pusta, koło podpowiada pierwsze z puli: Zamień, Sugerowanie). Historię trzyma moduł koła (localStorage),
// tu tylko zgłaszamy użycia spoza koła (kliknięcia we wstążce). Polecenia otwierające okienko przy przycisku
// (tabela, link, komentarz…) dostają niewidoczną kotwicę w miejscu koła.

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
    compare: '<path d="M8 3H5a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h3"/><path d="M16 3h3a2 2 0 0 1 2 2v14a2 2 0 0 1-2 2h-3"/><path d="M12 2v20"/>',
  };

  /**
   * id · label (PL/EN) · icon · run · disabled · hint (skrót) · track (selektor kontrolki, której kliknięcie
   * poza kołem liczy się jako „użyte”). Kolejność w FIXED = kolejność wycinków (góra, NE, E, [ostatnie], S, [ostatnie], W, NW).
   * @typedef {{ id: string, label: () => string, icon: string, iconFn?: () => string, run: () => unknown, disabled?: () => boolean, hintId?: string, track?: string }} WheelCmd
   * @param {string} id @param {string} pl @param {string} e @param {keyof typeof ICON} icon @param {() => unknown} run @param {Partial<WheelCmd>} [extra]
   * @returns {WheelCmd}
   */
  const cmd = (id, pl, e, icon, run, extra = {}) => ({ id, label: lbl(pl, e), icon: ICON[icon], run, ...extra });
  const act = (/** @type {string} */ a) => `[data-rb-act="${a}"]`;

  /** @type {WheelCmd[]} */
  const FIXED = [
    cmd("find", "Szukaj", "Find", "find", ribbon("find"), { disabled: noDoc, hintId: "find" }),
    {
      // ikona i napis zależą od stanu: w Czytaniu ołówek → „Edycja”, w Edycji oko → „Czytanie”
      id: "mode", label: () => (reading() ? (en() ? "Edit" : "Edycja") : (en() ? "Read" : "Czytanie")), icon: ICON.edit, iconFn: () => (reading() ? ICON.edit : ICON.read),
      run: () => ribbon(reading() ? "edit" : "read")(), disabled: noDocx, hintId: "mode",
    },
    cmd("nav", "Nawigacja", "Navigation", "nav", ribbon("panel:panel-structure"), { disabled: noDoc }),
    cmd("print", "Drukuj / PDF", "Print / PDF", "print", clickId("printPreviewMenuItem"), { disabled: noDoc, hintId: "print" }),
    cmd("save", "Zapisz", "Save", "save", () => saveDocument(), { disabled: noDoc, hintId: "save" }),
    cmd("undo", "Cofnij", "Undo", "undo", () => dwbUndo.undo(), { disabled: () => typeof dwbUndo === "undefined" || !dwbUndo.canUndo(), hintId: "undo" }),
  ];

  // Pula „ostatnich”: kolejność = podpowiedź przy pustej historii (Zamień i Sugerowanie — działają także w Czytaniu, w którym apka startuje; Tabela i Komentarz dopiero w Edycji).
  /** @type {WheelCmd[]} */
  const POOL = [
    ...FIXED,
    cmd("replace", "Zamień", "Replace", "replace", ribbon("replace"), { disabled: noDoc, track: act("replace") }),
    cmd("suggest", "Sugerowanie", "Suggesting", "suggest", ribbon("suggest"), { disabled: noDocx, track: act("suggest") }),
    cmd("table", "Tabela", "Table", "table", ribbon("table"), { disabled: noEdit, track: act("table") }),
    cmd("comment", "Komentarz", "Comment", "comment", ribbon("comment"), { disabled: noEdit, track: act("comment") }),
    cmd("image", "Obraz", "Image", "image", ribbon("image"), { disabled: noEdit, track: act("image") }),
    cmd("link", "Link", "Link", "link", ribbon("link"), { disabled: noEdit, track: act("link") }),
    cmd("redo", "Ponów", "Redo", "redo", () => dwbUndo.redo(), { disabled: () => typeof dwbUndo === "undefined" || !dwbUndo.canRedo(), track: "#redoBtn" }),
    cmd("bullets", "Punkty", "Bullets", "bullets", ribbon("bullets"), { disabled: noEdit, track: act("bullets") }),
    cmd("numbering", "Numeracja", "Numbering", "numbering", ribbon("numbering"), { disabled: noEdit, track: act("numbering") }),
    cmd("pageBreak", "Podział strony", "Page break", "pageBreak", ribbon("pageBreak"), { disabled: noEdit, track: act("pageBreak") }),
    cmd("toc", "Spis treści", "Table of contents", "toc", ribbon("toc"), { disabled: noEdit, track: act("toc") }),
    cmd("pageSetup", "Układ strony", "Page setup", "pageSetup", ribbon("pageSetup"), { disabled: noEdit, track: act("pageSetup") }),
    cmd("acceptAll", "Akceptuj zmiany", "Accept changes", "accept", ribbon("acceptAll"), { disabled: noDocx, track: act("acceptAll") }),
    cmd("rejectAll", "Odrzuć zmiany", "Reject changes", "reject", ribbon("rejectAll"), { disabled: noDocx, track: act("rejectAll") }),
    cmd("walk", "Przejrzyj zmiany", "Review changes", "walk", ribbon("walk"), { disabled: noDocx, track: act("walk") }),
    cmd("stats", "Statystyki", "Statistics", "stats", ribbon("panel:panel-stats"), { disabled: noDoc, track: act("panel:panel-stats") }),
    cmd("compare", "Porównaj", "Compare", "compare", ribbon("panel:panel-compare"), { disabled: noDocx, track: act("panel:panel-compare") }),
    cmd("mailMerge", "Korespondencja", "Mail merge", "mail", ribbon("click:#mmPickBtn"), { disabled: noDocx, track: act("click:#mmPickBtn") }),
    cmd("export", "Eksportuj", "Export", "exportDoc", ribbon("panel:panel-export"), { disabled: noDoc }),
    cmd("open", "Otwórz plik", "Open file", "open", () => openFilePicker(), { hintId: "open" }),
    cmd("newDoc", "Nowy dokument", "New document", "newDoc", clickId("newDocMenuItem"), { track: "#newDocMenuItem" }),
  ];

  // pozycje dla modułu koła: ikona i podpowiedź skrótu liczone przy każdym otwarciu (język, tryb)
  const items = () => FIXED.map((c) => ({ ...c, icon: c.iconFn ? c.iconFn() : c.icon, hint: c.hintId ? sc(c.hintId) : undefined }));

  return { FIXED, POOL, items, setCenter: (/** @type {{x:number,y:number}} */ p) => { at = p; } };
})();

const dwbQuickWheel = (() => {
  if (typeof SwbQuickWheel === "undefined") return null;
  const { POOL, items, setCenter } = dwbWheelCommands;
  // Telefon (dotyk jako główne wejście i krótszy bok ekranu < 700 px) = koła nie ma. Tablet = krótszy bok ≥ 700 px —
  // niezależnie od myszy, gładzika czy klawiatury (iPad z Magic Keyboard zgłasza (any-pointer: fine), a dwa dotknięcia
  // i tak są typu touch; wcześniejszy warunek „bez myszy” wyłączał gest na takim iPadzie).
  const coarseMq = matchMedia("(pointer: coarse)");
  const shortSide = () => Math.min(screen.width, screen.height);
  const isPhone = () => coarseMq.matches && shortSide() < 700;
  const isTablet = () => shortSide() >= 700;

  const wheel = SwbQuickWheel.createQuickWheel({
    items,
    pool: () => POOL,
    storageKey: "dwb-quick-wheel-v1",
    label: () => (typeof currentLang !== "undefined" && currentLang === "en" ? "Quick commands" : "Szybkie polecenia"),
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

  // polecenie użyte poza kołem (wstążka Uproszczona i Klasyczna, Cofnij/Ponów) też trafia do „ostatnich”
  document.addEventListener("click", (e) => {
    const target = e.target instanceof Element ? e.target : null;
    if (!target || target.closest(".qw")) return;
    for (const c of POOL) {
      if (c.track && target.closest(c.track)) { wheel.noteUsed(c.id); break; }
    }
  }, true);

  return wheel;
})();
