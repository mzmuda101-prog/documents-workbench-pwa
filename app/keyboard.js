// keyboard.js — obsługa z klawiatury + podpowiedzi (paczka E). Wzór: Sheet Workbench
// (tura klawiaturowa 2026-09-02) i zasady Mateusza dla klawiatur tabletowych:
//   - główne skróty na Ctrl/⌘ (+Alt) z cyfrą albo literą; F-klawisze tylko jako alias
//     (na klawiaturach typu Logitech rzędu F często nie ma albo siedzi pod Fn),
//   - NIGDY gołe Alt+litera (polskie AltGr: ą ę ś ł ó ż ź ć ń),
//   - przy Alt rozpoznajemy po e.code (macOS: Option+litera daje inny znak w e.key).
//
// Skróty (poza polami formularzy — tam zostaje zwykłe pisanie):
//   Ctrl/⌘+F            szukaj w dokumencie (pole na pasku)
//   Enter / Shift+Enter  w polu szukania: następne / poprzednie trafienie
//   F3 / Shift+F3, Ctrl/⌘+G / Ctrl/⌘+Shift+G  następne / poprzednie trafienie (wszędzie)
//   Ctrl/⌘+Alt+1 / 2 / 3 panel / pasek / dokument   (F6 / Shift+F6 — po kolei); w tekście — Nagłówek 1/2/3
//   Ctrl/⌘+Alt+E        Czytanie ⇄ Edycja
//   Ctrl/⌘+Alt+F        tryb skupienia
//   Ctrl/⌘+Alt+N        nowy dokument (okno szablonów)
//   Ctrl/⌘+Enter        podział strony (w tekście, compose-ui.js)
//   Esc (stopniowo)     wyjście z pisania → panel-nakładka → podświetlenia szukania → tryb skupienia
//   (Ctrl/⌘+S — app-frame.js, Ctrl/⌘+Z / Shift+Z / Y — undo.js)

(() => {
  const isMac = /Mac|iPhone|iPad/.test(navigator.platform || "") || /Mac OS X/.test(navigator.userAgent);
  const sidebar = /** @type {HTMLElement | null} */ (document.querySelector(".sidebar"));
  const chipsEl = document.getElementById("sectionChips");

  function inFormField(el) {
    const tag = String(el?.tagName || "").toLowerCase();
    if (el?.closest?.(".docx-editable-p, .docx-edit-root")) return false;
    return !!el && (el.isContentEditable || tag === "textarea" || tag === "select"
      || (tag === "input" && !["checkbox", "radio", "button", "range", "submit"].includes(el.type)));
  }

  // ── obszary ekranu ─────────────────────────────────────────────────────────
  function focusPanel() {
    // wstążka: obszar paneli to szyna (rail.js) — fokus na wybranym albo pierwszym panelu, Enter otwiera
    const rail = document.getElementById("rbRail");
    if (document.body.classList.contains("rb-on") && rail) {
      /** @type {HTMLElement | null} */ (rail.querySelector('[aria-pressed="true"]') || rail.querySelector("button"))?.focus();
      return;
    }
    if (!isSidebarOpen()) toggleSidebar();
    setTimeout(() => document.getElementById("sidebarFinder")?.focus(), 60);
  }
  function focusToolbar() {
    const s = /** @type {HTMLInputElement | null} */ (document.getElementById("searchQuery"));
    if (s && s.offsetParent) { s.focus(); s.select(); return; }
    document.getElementById("appMenuBtn")?.focus();
  }
  function focusDocument() {
    if (!originalFileBytes) { document.getElementById("emptyOpenBtn")?.focus(); return; }
    if (!readOnlyMode) {
      // w Edycji: kursor w pierwszym widocznym akapicie
      const vp = docViewportEl.getBoundingClientRect();
      const p = [...docCanvasEl.querySelectorAll(".docx-editable-p")].find((el) => el.getBoundingClientRect().bottom > vp.top + 8);
      if (p) { placeCaret(p, 0); return; }
    }
    docViewportEl.focus({ preventScroll: true });
  }
  const REGIONS = [
    { el: () => document.querySelector(".hero"), focus: () => document.getElementById("appMenuBtn")?.focus() },
    { el: () => document.getElementById("docToolbar"), focus: focusToolbar },
    // telefon: szukanie i narzędzia są w wyspie u dołu (app-frame.js)
    { el: () => document.getElementById("docIsland"), focus: focusToolbar, skip: () => !!document.getElementById("docIsland")?.hidden },
    { el: () => docViewportEl, focus: focusDocument },
    { el: () => toastBox, focus: focusToasts, skip: () => !toastBox.childElementCount }, // dymki, gdy jakiś jest
    { el: () => sidebar, focus: focusPanel, skip: () => !originalFileBytes && !isSidebarOpen() },
  ];
  function cycleRegion(dir) {
    const a = document.activeElement;
    let i = REGIONS.findIndex((r) => r.el()?.contains(a));
    for (let n = 0; n < REGIONS.length; n++) {
      i = (i + dir + REGIONS.length) % REGIONS.length;
      const r = REGIONS[i];
      const el = r.el();
      if (r.skip?.() || !el || (el !== sidebar && el !== toastBox && !/** @type {HTMLElement} */ (el).offsetParent)) continue;
      r.focus();
      return;
    }
  }

  // ── szukanie ───────────────────────────────────────────────────────────────
  function stepSearch(dir) {
    if (currentFileType === "pdf" && window.dwbPdfViewer?.isActive?.()) {
      window.dwbPdfViewer.stepSearch(dir);
      return;
    }
    const q = searchQueryEl?.value.trim();
    if (!q) { focusToolbar(); return; }
    ensureLazyFeature("find-replace").then(() => {
      if (typeof frMatches !== "undefined" && frMatches.length) stepFrMatch(dir);
      else runFindReplaceScan();
    }).catch(() => {});
  }
  // Enter w polu: po zmianie frazy — nowe szukanie; ta sama fraza — następne trafienie
  // (dawniej każdy Enter szukał od nowa i stał na 1. trafieniu). Shift+Enter — poprzednie.
  let lastScanQuery = "";
  searchQueryEl?.addEventListener("keydown", (e) => {
    if (e.key !== "Enter" || e.isComposing) return;
    if (currentFileType === "pdf" && window.dwbPdfViewer?.isActive?.()) {
      e.preventDefault();
      e.stopImmediatePropagation();
      window.dwbPdfViewer.stepSearch(e.shiftKey ? -1 : 1);
      return;
    }
    const q = searchQueryEl.value.trim();
    const loaded = typeof lazyFeatureLoaded !== "undefined" && lazyFeatureLoaded.has("find-replace");
    const sameQuery = q && q === lastScanQuery && loaded && typeof frMatches !== "undefined" && frMatches.length;
    if (sameQuery || e.shiftKey) {
      e.preventDefault();
      e.stopImmediatePropagation();
      stepSearch(e.shiftKey ? -1 : 1);
      return;
    }
    lastScanQuery = q; // pierwsze Enter — obsłuży moduł Znajdź i zamień (skan)
  }, true);
  searchQueryEl?.addEventListener("input", () => { lastScanQuery = ""; });

  function clearSearchHighlights() {
    const hl = docCanvasEl?.querySelectorAll(".search-hit");
    const precise = !!window.CSS?.highlights?.has?.("dwb-find"); // dokładne podświetlenie trafień (Znajdź i zamień)
    if (!hl?.length && !precise) return false;
    hl?.forEach((el) => el.classList.remove("search-hit", "search-hit-active"));
    if (precise) { CSS.highlights.delete("dwb-find"); CSS.highlights.delete("dwb-find-active"); }
    rootEl.classList.remove("find-precise");
    if (typeof frMatches !== "undefined") { frMatches = []; frActiveIndex = -1; }
    if (typeof appFrame !== "undefined") appFrame.syncPanelCounts();
    // fraza zostaje w polu, ale bez „0” — to nie brak wyników, tylko schowane podświetlenia
    const pos = document.getElementById("searchPos");
    if (pos) { pos.textContent = ""; pos.classList.remove("is-empty"); }
    lastScanQuery = "";
    return true;
  }

  // Escape is a genuine exit from a result: it must work even when focus is still in the
  // search field or inside an editable paragraph. CSS Highlights are not a native text
  // selection, so clear both kinds of visual selection here.
  function dismissDocumentSelection() {
    const clearedSearch = clearSearchHighlights();
    const selection = window.getSelection?.();
    const hasDocumentSelection = !!selection?.rangeCount && !selection.isCollapsed && !!docCanvasEl?.contains(selection.anchorNode);
    if (hasDocumentSelection) selection.removeAllRanges();
    return clearedSearch || hasDocumentSelection;
  }

  // ── główna obsługa klawiszy ────────────────────────────────────────────────
  document.addEventListener("keydown", (e) => {
    if (e.defaultPrevented || e.isComposing) return;
    const mod = e.ctrlKey || e.metaKey;
    const a = document.activeElement;

    // Ctrl/⌘+Alt+… (po e.code)
    if (mod && e.altKey && !e.shiftKey) {
      const map = {
        Digit1: focusPanel, Numpad1: focusPanel,
        Digit2: focusToolbar, Numpad2: focusToolbar,
        Digit3: focusDocument, Numpad3: focusDocument,
        KeyE: () => originalFileBytes && currentFileType !== "pdf" && appFrame.setReadOnly(!readOnlyMode),
        KeyF: () => originalFileBytes && dwbView.toggle(),
        KeyN: () => typeof composeUi !== "undefined" && composeUi.openNewDialog(),
      };
      // kursor w tekście dokumentu (Edycja): Ctrl/⌘+Alt+1/2/3 = Nagłówek 1/2/3 jak w Wordzie;
      // poza tekstem — obszary ekranu (jak Ctrl/⌘+Alt+F: przypis w tekście, skupienie poza nim)
      const head = { Digit1: "h1", Numpad1: "h1", Digit2: "h2", Numpad2: "h2", Digit3: "h3", Numpad3: "h3" }[e.code];
      const sel = window.getSelection?.();
      const inText = !readOnlyMode && sel?.rangeCount && /** @type {Element | null} */ (sel.anchorNode?.nodeType === 1 ? sel.anchorNode : sel.anchorNode?.parentElement)?.closest?.(".docx-editable-p") && docCanvasEl?.contains(document.activeElement);
      if (head && inText && typeof composeUi !== "undefined") { e.preventDefault(); composeUi.applyStyle(head); return; }
      const fn = map[e.code];
      if (fn) { e.preventDefault(); fn(); }
      return;
    }
    if (e.key === "F6") { e.preventDefault(); cycleRegion(e.shiftKey ? -1 : 1); return; }
    // Backspace poza polem tekstowym: WebKit (Playwright, starsze Safari z włączoną opcją) cofa
    // wtedy historię — strona wychodzi na poprzedni adres i otwarty dokument znika bez pytania
    // (beforeunload z dialogiem da się przeklikać). W apce taki Backspace nic nie robi.
    if (e.key === "Backspace" && !e.altKey && !mod) {
      const t = /** @type {Node | null} */ (e.target)?.nodeType === 1 ? e.target : a;
      // lista (<select>, np. styl na pasku po Tab) nie ma tekstu do kasowania — też cofała historię
      if (!/** @type {HTMLElement | null} */ (t)?.isContentEditable && (!inFormField(t) || /** @type {Element} */ (t).tagName === "SELECT")) { e.preventDefault(); return; }
    }
    if (!originalFileBytes) return;

    // Ctrl/⌘+D — okno „Czcionka…” (jak w Wordzie), gdy kursor stoi w tekście (Edycja)
    if (mod && !e.altKey && !e.shiftKey && e.code === "KeyD" && !readOnlyMode && typeof composeUi !== "undefined" && docCanvasEl?.contains(document.activeElement)) {
      e.preventDefault();
      composeUi.openFontForm();
      return;
    }
    if (mod && !e.altKey && e.code === "KeyF") {
      e.preventDefault();
      focusToolbar();
      return;
    }
    if (e.key === "F3" || (mod && !e.altKey && e.code === "KeyG")) {
      e.preventDefault();
      stepSearch(e.shiftKey ? -1 : 1);
      return;
    }
    if (e.key === "Escape") {
      if (document.querySelector(".app-menu:not([hidden])")) return; // menu ⋯ ma własne Esc
      if (document.querySelector("dialog[open]")) return; // okno na wierzchu (appDialog, skróty…) — Esc należy do niego
      if (typeof clearSemanticHighlights === "function" && clearSemanticHighlights()) { e.preventDefault(); return; }
      if (a?.closest?.(".docx-editable-p, .docx-edit-root")) {
        e.preventDefault();
        docViewportEl.focus({ preventScroll: true });
        // WebKit: zaznaczenie zostawało w tekście i Enter / Shift+Enter / litery dalej zmieniały
        // dokument (poza obsługą Edycji — akapit podzielony tylko w podglądzie, nie w pliku)
        const s = window.getSelection();
        if (s?.rangeCount && docCanvasEl.contains(s.anchorNode)) s.removeAllRanges();
        return;
      }
      // Znajdź → Enter → Esc: zachowaj trafienie zanim dismissDocumentSelection wyczyści podświetlenia
      const activeFindMatch = a === searchQueryEl && typeof frJumpedMatch === "function" ? frJumpedMatch() : null;
      const dismissed = dismissDocumentSelection();
      if (a === searchQueryEl) {
        e.preventDefault();
        if (activeFindMatch) {
          if (!readOnlyMode && activeFindMatch.el?.isConnected && activeFindMatch.el.classList.contains("docx-editable-p")) {
            if (typeof focusDocParagraph === "function") focusDocParagraph(activeFindMatch.el);
            const s = window.getSelection?.();
            if (s && activeFindMatch.range && activeFindMatch.range.startContainer?.isConnected) {
              const r = activeFindMatch.range.cloneRange();
              r.collapse(true);
              s.removeAllRanges();
              s.addRange(r);
            } else if (typeof placeCaret === "function") {
              placeCaret(activeFindMatch.el, activeFindMatch.start || 0);
            }
          } else {
            docViewportEl?.focus({ preventScroll: true });
          }
          return;
        }
        if (typeof returnFocusToEditor === "function") returnFocusToEditor(docViewportEl);
        else docViewportEl?.focus({ preventScroll: true });
        return;
      }
      if (dismissed) { e.preventDefault(); return; }
      if (inFormField(a)) return; // pola: Esc należy do nich (np. czyszczenie szukajki ustawień)
      if (!rootEl.classList.contains("sidebar-docked") && isSidebarOpen()) { e.preventDefault(); setSidebarOpen(false); panelToggle?.focus(); return; }
      if (dwbView.isActive()) { e.preventDefault(); dwbView.set(false); }
    }
  });

  // ── skróty sekcji: strzałki (jeden przystanek Tab na cały rząd) ─────────────
  function chipList() { return chipsEl ? [...chipsEl.querySelectorAll(".section-chip")] : []; }
  function syncChipTabindex() {
    const chips = chipList();
    const cur = chips.find((c) => c.classList.contains("is-current")) || chips[0];
    chips.forEach((c) => { /** @type {HTMLElement} */ (c).tabIndex = c === cur ? 0 : -1; });
  }
  chipsEl?.addEventListener("keydown", (e) => {
    const chips = chipList();
    const i = chips.indexOf(document.activeElement);
    if (i < 0) return;
    let next = -1;
    if (e.key === "ArrowRight" || e.key === "ArrowDown") next = Math.min(chips.length - 1, i + 1);
    else if (e.key === "ArrowLeft" || e.key === "ArrowUp") next = Math.max(0, i - 1);
    else if (e.key === "Home") next = 0;
    else if (e.key === "End") next = chips.length - 1;
    if (next < 0) return;
    e.preventDefault();
    chips.forEach((c, k) => { /** @type {HTMLElement} */ (c).tabIndex = k === next ? 0 : -1; });
    /** @type {HTMLElement} */ (chips[next]).focus();
  });
  if (chipsEl && typeof MutationObserver === "function") {
    new MutationObserver(syncChipTabindex).observe(chipsEl, { childList: true, subtree: true, attributes: true, attributeFilter: ["class"] });
  }

  // ── panel schowany = poza kolejnością Tab (inert) ───────────────────────────
  // Zamknięty panel jest tylko odsunięty transformem — bez inert Tab wędrował po
  // kilkudziesięciu niewidocznych kontrolkach (ta sama lekcja co w Sheet).
  function syncInert() {
    if (!sidebar) return;
    const open = isSidebarOpen();
    sidebar.inert = !open;
    sidebar.setAttribute("aria-hidden", open ? "false" : "true");
  }
  document.addEventListener("dwb:sidebar", syncInert);

  // skip-link: Enter → dokument (a nie samo przewinięcie do kotwicy)
  document.getElementById("skipToDoc")?.addEventListener("click", (e) => { e.preventDefault(); focusDocument(); });

  // ── podpowiedzi (cursor-hint z Sheet) — dogrywane w wolnej chwili ───────────
  // Opisy z data-hint-pl / data-hint-en; na dotyku tylko elementy z data-hint-touch
  // (przytrzymanie). Ładowane leniwie — to 25 KB, które nie są potrzebne do startu.
  const loadHints = () => loadLazyScript("app/cursor-hint.js")
    .then(() => window.MateuszCursorHint?.initCursorHints({ fallbackHint: "" }))
    .catch(() => {});
  (window.requestIdleCallback ? (fn) => requestIdleCallback(fn, { timeout: 2500 }) : (fn) => setTimeout(fn, 1200))(loadHints);

  syncInert();
  syncChipTabindex();
  // podświetlenia akapitów i trafień (Korekta, Struktura, szukanie, po znaczeniu) — to samo co Esc;
  // na dotyku przycisk „Odznacz” (touch.js)
  function clearHighlights() {
    const semantic = typeof clearSemanticHighlights === "function" && clearSemanticHighlights();
    return dismissDocumentSelection() || semantic;
  }
  window.dwbKeyboard = { focusPanel, focusToolbar, focusDocument, cycleRegion, isMac, clearHighlights };
})();
