// ribbon.js — wstążka jak w Wordzie (docs/WSTAZKA.md; makieta docs/makiety/wstazka-v4.html).
//
// Od 769 px nagłówek i pasek nad dokumentem zamieniają się w dwa rzędy:
//   1. logo · Plik · karty · Szukaj · tryb (menu) · Zapisz · ⋯
//   2. Cofnij/Ponów · polecenia wybranej karty w jednej linii.
// Kontrolki to TE SAME elementy (te same id) — przenoszą się do gniazd [data-rb] wstążki, a na
// telefonie wracają na swoje miejsca (jak wyspa u dołu w app-frame.js), więc moduły i testy ich
// nie gubią. Nowe przyciski kart wołają istniejące funkcje (composeUi, dwbShortcuts) — bez kopii.
//
// Rząd, który się nie mieści, przewija się w bok (zasada Mateusza: nic nie chowa się do list ani
// pod „⋯”): krawędź wygasa, strzałka pokazuje, ile jest dalej („+3”), a za pierwszym razem w sesji
// rząd lekko drgnie w bok i wróci, żeby było widać, że się da (bez ruchu przy „ogranicz ruch”).

const dwbRibbon = (() => {
  const root = document.getElementById("ribbon");
  if (!root) return null;
  const deskMq = matchMedia("(min-width: 769px)");
  const reduceMq = matchMedia("(prefers-reduced-motion: reduce)");
  const HINT_KEY = "dwb-rb-hinted-v1";
  // ?debug — dziennik techniczny na dolnym pasku (przy wstążce domyślnie schowany)
  if (new URLSearchParams(location.search).has("debug")) document.documentElement.classList.add("dwb-debug");

  // ── przenoszenie kontrolek ────────────────────────────────────────────────
  const moves = Array.from(/** @type {NodeListOf<HTMLElement>} */ (document.querySelectorAll("[data-rb]"))).map((slot) => {
    const el = document.querySelector(slot.dataset.rb);
    return el ? { el, slot, mark: document.createComment("dwb-rb") } : null;
  }).filter(Boolean);
  let on = false;
  function place(desk) {
    if (desk === on) return;
    on = desk;
    for (const m of moves) {
      if (desk) { m.el.before(m.mark); m.slot.append(m.el); }
      else if (m.mark.parentNode) { m.mark.replaceWith(m.el); }
    }
    root.hidden = !desk;
    document.body.classList.toggle("rb-on", desk);
    applyLayout();
    closeModeMenu();
    if (desk) requestAnimationFrame(() => strips.forEach((s) => s.sync(true)));
    requestAnimationFrame(() => {
      if (typeof appFrame !== "undefined") appFrame.syncDock();
      if (typeof onViewportChange === "function") onViewportChange();
    });
  }
  // panel przypięty obok dokumentu liczy swoją górę od obszaru dokumentu — wstążka zmienia wysokość
  // (karta kontekstowa, Czytanie, wczytanie pliku), więc przelicz przy każdej zmianie
  if (typeof ResizeObserver === "function") {
    let rq = 0; // w następnej klatce — zmiana układu w samym wywołaniu to „ResizeObserver loop” w Safari
    new ResizeObserver(() => {
      cancelAnimationFrame(rq);
      rq = requestAnimationFrame(() => {
        if (!on) return;
        const sidebarOpen = typeof isSidebarOpen === "function" ? isSidebarOpen() : true;
        if (sidebarOpen && typeof appFrame !== "undefined") appFrame.syncDock();
        // Przy klawiaturze ekranowej (kb-open) wysokość dalej liczy JS; w zwykłym trybie wstążki robi to CSS flex.
        if (document.body.classList.contains("kb-open") && typeof syncDocViewportHeight === "function") syncDocViewportHeight();
      });
    }).observe(root);
  }

  // ── układ Klasyczna / Uproszczona (ribbon-classic.js buduje panele Klasycznej) ──
  // Kontrolki z id stoją w Klasycznej w gniazdach [data-rbc] — przy przełączeniu przenoszą się
  // między gniazdami obu układów (jak na telefon i z powrotem); na telefonie wracają na miejsce.
  const clSlots = (typeof dwbRibbonClassic !== "undefined" && dwbRibbonClassic?.slots) || [];
  let classicNow = false;
  function applyLayout() {
    const want = on && prefsLayout() === "classic" && clSlots.length > 0;
    document.body.classList.toggle("rb-classic", want);
    if (want !== classicNow) {
      classicNow = want;
      for (const s of clSlots) {
        const el = document.querySelector(s.dataset.rbc);
        if (!el) continue;
        if (want) s.append(el);
        else if (el.parentNode === s) root.querySelector(`.rb-panel:not(.rb-cl) [data-rb="${CSS.escape(s.dataset.rbc)}"]`)?.append(el);
      }
    }
    if (typeof select === "function" && typeof current !== "undefined") select(current);
    if (typeof syncExtras === "function") syncExtras();
  }
  function prefsLayout() { return typeof prefs !== "undefined" ? prefs.layout : "simple"; }

  // ── karty ─────────────────────────────────────────────────────────────────
  const tabs = Array.from(root.querySelectorAll(".rb-tab"));
  const panels = Array.from(root.querySelectorAll(".rb-panel"));
  let current = "home";
  function select(id, { focus = false } = {}) {
    const tab = tabs.find((t) => /** @type {HTMLElement} */ (t).dataset.rtab === id && !/** @type {HTMLElement} */ (t).hidden);
    if (!tab) return;
    current = id;
    tabs.forEach((t) => {
      const sel = t === tab;
      t.setAttribute("aria-selected", String(sel));
      /** @type {HTMLElement} */ (t).tabIndex = sel ? 0 : -1;
    });
    const cl = document.body.classList.contains("rb-classic");
    panels.forEach((p) => { /** @type {HTMLElement} */ (p).hidden = /** @type {HTMLElement} */ (p).dataset.rtab !== id || p.classList.contains("rb-cl") !== cl; });
    const cmds = strips.find((s) => s.key === "cmds");
    if (cmds) { cmds.sc.scrollLeft = 0; cmds.sync(true); }
    tabStrip?.reveal(tab);
    if (focus) /** @type {HTMLElement} */ (tab).focus();
  }
  tabs.forEach((t) => t.addEventListener("click", () => onTabClick(/** @type {HTMLElement} */ (t).dataset.rtab)));
  root.querySelector('[role="tablist"]')?.addEventListener("keydown", (e) => {
    if (!["ArrowLeft", "ArrowRight", "Home", "End"].includes(/** @type {KeyboardEvent} */ (e).key)) return;
    const vis = tabs.filter((t) => !/** @type {HTMLElement} */ (t).hidden);
    const i = vis.indexOf(document.activeElement);
    if (i < 0) return;
    e.preventDefault();
    const n = /** @type {KeyboardEvent} */ (e).key === "Home" ? 0 : /** @type {KeyboardEvent} */ (e).key === "End" ? vis.length - 1 : (i + (/** @type {KeyboardEvent} */ (e).key === "ArrowRight" ? 1 : -1) + vis.length) % vis.length;
    select(/** @type {HTMLElement} */ (vis[n]).dataset.rtab, { focus: true });
  });

  // Karta kontekstowa „Tabela” (jak w Wordzie): jest, gdy kursor stoi w tabeli — compose-ui
  // pokazuje wtedy przycisk #tableToolsBtn. Nie przełącza się sama; za pojawieniem się mignie.
  const tableTab = tabs.find((t) => /** @type {HTMLElement} */ (t).dataset.rtab === "table");
  const tableBtn = document.getElementById("tableToolsBtn");
  function syncTableTab() {
    if (!tableTab || !tableBtn) return;
    const show = !tableBtn.hidden;
    if (show === !/** @type {HTMLElement} */ (tableTab).hidden) return;
    /** @type {HTMLElement} */ (tableTab).hidden = !show;
    if (show && !reduceMq.matches) {
      tableTab.classList.remove("is-fresh");
      void /** @type {HTMLElement} */ (tableTab).offsetWidth;
      tableTab.classList.add("is-fresh");
    }
    if (!show && current === "table") select("home");
    tabStrip?.sync();
  }
  if (tableBtn) new MutationObserver(syncTableTab).observe(tableBtn, { attributes: true, attributeFilter: ["hidden"] });

  // Esc w polu Szukaj (wstążka): wyjście z pola do dokumentu — pole wraca do zwykłej szerokości.
  // Po obsłudze z keyboard.js (czyszczenie podświetleń trafień), dlatego w następnym takcie; jak w Sheet.
  const searchEl = document.getElementById("searchQuery");
  searchEl?.addEventListener("keydown", (e) => {
    if (e.key !== "Escape" || !on || e.isComposing) return;
    setTimeout(() => {
      if (document.activeElement !== searchEl) return; // coś innego już przeniosło fokus
      if (typeof returnFocusToEditor === "function" && returnFocusToEditor(typeof docViewportEl !== "undefined" ? docViewportEl : null)) return;
      if (typeof docViewportEl !== "undefined" && docViewportEl) docViewportEl.focus({ preventScroll: true });
      else searchEl.blur();
    }, 0);
  });

  // ── przewijany rząd z podpowiedzią ───────────────────────────────────────
  function hinted() { try { return JSON.parse(sessionStorage.getItem(HINT_KEY) || "[]"); } catch (_) { return []; } }
  function markHinted(key) { try { sessionStorage.setItem(HINT_KEY, JSON.stringify([...hinted(), key])); } catch (_) {} }
  function makeStrip(el) {
    const sc = el.querySelector(".rb-sc, .doc-tabs-row"); // karty dokumentów: dolny pasek (open-docs.js)
    const left = el.querySelector(".rb-nudge-l");
    const right = el.querySelector(".rb-nudge-r");
    const cnt = right?.querySelector(".rb-cnt");
    const key = el.dataset.strip;
    const items = () => Array.from(sc.querySelectorAll(key === "tabs" ? ".rb-tab:not([hidden])" : key === "docs" ? ".doc-tab" : ".rb-panel:not([hidden]) > .rb-g > *, .rb-panel:not([hidden]) > .rb-cg"));
    function sync(first) {
      if (!on) return;
      const max = sc.scrollWidth - sc.clientWidth;
      const L = max > 1 && sc.scrollLeft > 2;
      const R = max > 1 && sc.scrollLeft < max - 2;
      el.classList.toggle("has-l", L);
      el.classList.toggle("has-r", R);
      const edge = sc.getBoundingClientRect().right;
      const n = R ? items().filter((c) => c.getBoundingClientRect().right > edge + 1 && c.offsetParent).length : 0;
      if (cnt) cnt.textContent = n ? `+${n}` : "";
      if (right) right.dataset.hintPl = right.dataset.hintEn = t("rbHidden", { n });
      if (first && R && !hinted().includes(key)) {
        markHinted(key);
        right.classList.add("is-hint");
        setTimeout(() => right.classList.remove("is-hint"), 1100);
        if (!reduceMq.matches) {
          sc.scrollBy({ left: 36, behavior: "smooth" });
          setTimeout(() => sc.scrollBy({ left: -36, behavior: "smooth" }), 420);
        }
      }
    }
    // z prostokątów, nie offsetLeft: kontrolka w gnieździe .rb-slot (display: contents) ma
    // offsetLeft 0 — rząd skakał wtedy na początek przy każdym kliknięciu (np. ¶)
    function reveal(node) {
      if (!node) return;
      const r = node.getBoundingClientRect(), S = sc.getBoundingClientRect();
      if (!r.width) return;
      if (r.left < S.left) sc.scrollLeft += r.left - S.left - 24;
      else if (r.right > S.right) sc.scrollLeft += r.right - S.right + 40;
    }
    sc.addEventListener("scroll", () => sync(), { passive: true });
    // pionowe kółko przewija rząd w bok (Shift+kółko działa natywnie)
    if (!sc._dwbFade) sc.addEventListener("wheel", (e) => { // rząd z attachOverflowFade ma już własne
      if (Math.abs(e.deltaY) <= Math.abs(e.deltaX) || sc.scrollWidth <= sc.clientWidth + 1) return;
      sc.scrollLeft += e.deltaY;
      e.preventDefault();
    }, { passive: false });
    left?.addEventListener("click", () => sc.scrollBy({ left: -sc.clientWidth * 0.7, behavior: dwbScrollBehavior() }));
    right?.addEventListener("click", () => sc.scrollBy({ left: sc.clientWidth * 0.7, behavior: dwbScrollBehavior() }));
    // fokus z klawiatury na schowanym przycisku — rząd sam do niego dojeżdża
    sc.addEventListener("focusin", (e) => { reveal(e.target.closest(".rb-tab") || e.target); });
    let rq = 0;
    const later = () => { cancelAnimationFrame(rq); rq = requestAnimationFrame(() => sync()); };
    if (typeof ResizeObserver === "function") new ResizeObserver(later).observe(sc);
    if (key === "docs") new MutationObserver(later).observe(sc, { childList: true }); // karta doszła/odeszła
    return { key, sc, sync, reveal };
  }
  const strips = Array.from(document.querySelectorAll(".rb-strip")).map(makeStrip);
  const tabStrip = strips.find((s) => s.key === "tabs");

  // ── tryb: Czytanie / Edycja / Sugerowanie ──────────────────────────────────
  const modeBtn = document.getElementById("rbModeBtn");
  const modeMenu = document.getElementById("rbModeMenu");
  const readModeEl = /** @type {HTMLInputElement | null} */ (document.getElementById("readMode"));
  const MODE_ICONS = {
    read: '<path d="M2 12s3.5-7 10-7 10 7 10 7-3.5 7-10 7S2 12 2 12Z"/><circle cx="12" cy="12" r="3"/>',
    edit: '<path d="M12 20h9"/><path d="M16.5 3.5a2.1 2.1 0 0 1 3 3L7 19l-4 1 1-4Z"/>',
    suggest: '<path d="M21 15a2 2 0 0 1-2 2H7l-4 4V5a2 2 0 0 1 2-2h14a2 2 0 0 1 2 2z"/><path d="M12 6.5v4M10 8.5h4M10 13h4"/>',
  };
  const MODE_KEYS = { read: "modeRead", edit: "modeEdit", suggest: "modeSuggest" };
  function currentMode() {
    if (readModeEl?.checked) return "read";
    return typeof dwbTrack !== "undefined" && dwbTrack.isOn() ? "suggest" : "edit";
  }
  function syncMode() {
    const m = currentMode();
    if (modeBtn) {
      modeBtn.dataset.mode = m;
      modeBtn.querySelector(".rb-mode-ico").innerHTML = `<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">${MODE_ICONS[m]}</svg>`;
      modeBtn.querySelector(".rb-mode-txt").textContent = t(MODE_KEYS[m]);
      modeBtn.setAttribute("aria-label", t("rbModeAria", { mode: t(MODE_KEYS[m]) }));
    }
    document.body.classList.toggle("rb-reading", m === "read");
    root.querySelectorAll('[data-rb-act="suggest"]').forEach((b) => { b.classList.toggle("is-on", m === "suggest"); b.setAttribute("aria-pressed", String(m === "suggest")); });
  }
  function closeModeMenu(refocus) {
    if (!modeMenu || modeMenu.hidden) return;
    modeMenu.hidden = true;
    dwbOverlays.close("mode");
    modeBtn?.setAttribute("aria-expanded", "false");
    if (refocus) {
      if (typeof returnFocusToEditor === "function") returnFocusToEditor(modeBtn);
      else modeBtn?.focus();
    }
  }
  function openModeMenu() {
    if (!modeMenu || !modeBtn || !dwbOverlays.open("mode", () => closeModeMenu())) return;
    modeMenu.hidden = false;
    modeBtn.setAttribute("aria-expanded", "true");
    const r = modeBtn.getBoundingClientRect();
    const R = root.getBoundingClientRect();
    modeMenu.style.top = `${r.bottom - R.top + 6}px`;
    modeMenu.style.right = `${Math.max(8, R.right - r.right)}px`;
    /** @type {HTMLElement | null} */ (modeMenu.querySelector(".mode-btn.is-active") || modeMenu.querySelector(".mode-btn"))?.focus();
  }
  modeBtn?.addEventListener("click", () => (modeMenu.hidden ? openModeMenu() : closeModeMenu()));
  modeMenu?.addEventListener("click", (e) => { if (/** @type {Element} */ (e.target).closest(".mode-btn")) setTimeout(() => closeModeMenu(true), 0); });
  modeMenu?.addEventListener("keydown", (e) => {
    const items = Array.from(modeMenu.querySelectorAll(".mode-btn"));
    const i = items.indexOf(document.activeElement);
    if (e.key === "Escape") { e.preventDefault(); e.stopPropagation(); closeModeMenu(true); }
    else if (e.key === "ArrowDown") { e.preventDefault(); /** @type {HTMLElement | null} */ (items[(i + 1) % items.length])?.focus(); }
    else if (e.key === "ArrowUp") { e.preventDefault(); /** @type {HTMLElement | null} */ (items[(i - 1 + items.length) % items.length])?.focus(); }
    else if (e.key === "Tab") closeModeMenu();
  });
  document.addEventListener("pointerdown", (e) => {
    if (!modeMenu?.hidden && !/** @type {Element} */ (e.target).closest("#rbModeMenu, #rbModeBtn")) closeModeMenu();
  }, true);
  readModeEl?.addEventListener("change", syncMode);
  document.addEventListener("dwb:track", syncMode);
  const clickMode = (m) => /** @type {HTMLElement | null} */ (document.querySelector(`.mode-btn[data-mode="${m}"]`))?.click();

  // ── polecenia kart ────────────────────────────────────────────────────────
  const cu = () => (typeof composeUi !== "undefined" ? composeUi : null);
  const TABLE_PARTS = {
    insert: [["tableInsertGroup"]],
    delete: [["tableDeleteGroup"]],
    merge: [["tableMergeGroup"]],
    borders: [["tableLookGroup"], ["tableHeaderRow", "tableCantSplit", "tableEvenCols", "tableSizeMore"]],
    shade: [["tableShadeGroup"]],
    align: [["tableAlignGroup"]],
    textdir: [["tableTextDir"]],
    sort: [["tableSortGroup"]],
  };
  const MARKUP_ICONS = {
    all: '<path d="M21 15a2 2 0 0 1-2 2H7l-4 4V5a2 2 0 0 1 2-2h14a2 2 0 0 1 2 2z"/>',
    simple: '<path d="M4 6h16M4 12h9M4 18h12"/><path d="M2 4v16"/>',
    none: '<path d="M2 12s3.5-7 10-7 10 7 10 7-3.5 7-10 7S2 12 2 12Z"/><circle cx="12" cy="12" r="3"/>',
  };
  const ACT = {
    file: () => {
      if (typeof dwbBackstage === "undefined" || !dwbBackstage) { dwbShortcuts?.openToolPanel("panel-file"); return; }
      if (dwbBackstage.isOpen()) dwbBackstage.close(); else dwbBackstage.open();
    },
    pageBreak: () => cu()?.insertPageBreak(),
    hf: (b) => cu()?.openHeaderFooterForm({ anchor: b }),
    hrule: () => cu()?.insertHrule(),
    table: (b) => cu()?.openTablePicker(b),
    image: () => cu()?.pickImage(),
    textbox: () => { if (typeof dwbTextbox !== "undefined") dwbTextbox.insert(); },
    link: (b) => cu()?.openLinkForm(b),
    bookmark: (b) => cu()?.openBookmarkForm(b),
    xref: (b) => cu()?.openXrefForm(b),
    comment: (b) => cu()?.openCommentForm(b),
    footnote: () => cu()?.insertNote("footnote"),
    endnote: () => cu()?.insertNote("endnote"),
    notesNum: (b) => cu()?.openNotesNumberingForm(b),
    date: () => cu()?.insertToday(),
    symbol: (b) => cu()?.openSymbolPicker(b),
    math: (b) => cu()?.openMathForm(b),
    paraBorder: (b) => cu()?.openParaBorderForm(b),
    toc: () => cu()?.insertToc(),
    pageSetup: (b) => cu()?.openPageSetup(b),
    read: () => clickMode("read"),
    edit: () => clickMode("edit"),
    fullscreen: () => document.getElementById("fullscreenMenuItem")?.click(),
    aiSettings: () => document.getElementById("aiMenuItem")?.click(),
    sectionStrip: () => document.getElementById("showSectionChips")?.click(),
    zoomOut: () => document.getElementById("zoomOutBtn")?.click(),
    paste: () => pasteFromClipboard(),
    cut: () => {
      const sel = window.getSelection();
      if (!sel || sel.isCollapsed || !sel.toString()) { toast(t("rbCopyNoSel"), "info"); return; }
      document.execCommand("cut");
    },
    copy: () => {
      const sel = window.getSelection();
      if (!sel || sel.isCollapsed || !sel.toString()) { toast(t("rbCopyNoSel"), "info"); return; }
      document.execCommand("copy");
    },
    highlight: () => cu()?.toggleHighlight(),
    highlightMenu: (b) => cu()?.openHighlightMenu(b),
    bullets: () => cu()?.applyList("bullet"),
    numbering: () => cu()?.applyList("number"),
    outdent: () => cu()?.stepIndentAtCaret(-1),
    indent: () => cu()?.stepIndentAtCaret(1),
    layoutForm: (b) => cu()?.openLayoutForm(b),
    formFields: (b) => cu()?.openFormFieldMenu(b),
    tabsForm: (b) => cu()?.openTabsForm(b),
    tblSize: (b) => cu()?.openTableSizeForm(b),
    markupMenu: (b) => {
      // te same przyciski co w panelu Recenzja (#rvMarkup: Wszystkie / Proste / Bez)
      const opt = (v) => document.querySelector(`#rvMarkup [data-markup="${v}"]`);
      cu()?.openMenu(b, ["all", "simple", "none"].map((v) => ({
        label: t({ all: "markupAll", simple: "markupSimple", none: "markupNone" }[v]),
        desc: t({ all: "rbMarkupAllDesc", simple: "rbMarkupSimpleDesc", none: "rbMarkupNoneDesc" }[v]),
        icon: `<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">${MARKUP_ICONS[v]}</svg>`,
        checked: opt(v)?.getAttribute("aria-checked") === "true",
        onPick: () => /** @type {HTMLElement | null} */ (opt(v))?.click(),
      })));
    },
    acceptAll: () => proxy("rvAcceptAllBtn"),
    rejectAll: () => proxy("rvRejectAllBtn"),
    walk: () => proxy("rvWalkBtn"),
    removeComments: () => proxy("rvRemoveCommentsBtn"),
    zoomIn: () => document.getElementById("zoomInBtn")?.click(),
    // wstążka Klasyczna (ribbon-classic.js): przyciski, których Uproszczona nie ma
    fontForm: (b) => cu()?.openFontForm(b),
    find: () => dwbShortcuts?.openToolPanel("panel-search", document.getElementById("frFind")),
    replace: () => dwbShortcuts?.openReplace(),
    a11y: async () => {
      dwbShortcuts?.openToolPanel("panel-grammar");
      if (typeof ensureLazyFeature === "function") await ensureLazyFeature("grammar");
      document.getElementById("a11yScanBtn")?.click();
    },
    lang: async () => {
      dwbShortcuts?.openToolPanel("panel-grammar");
      if (typeof ensureLazyFeature === "function") await ensureLazyFeature("grammar");
      document.getElementById("grammarLang")?.focus();
    },
    suggest: () => clickMode(currentMode() === "suggest" ? "edit" : "suggest"),
    zoomFit: () => document.getElementById("zoomFitBtn")?.click(),
  };
  // przycisk z panelu Recenzja (ta sama akcja); nieaktywny = nie ma czego przeglądać
  async function proxy(id) {
    const el = /** @type {HTMLButtonElement | null} */ (document.getElementById(id));
    // panel Recenzja jeszcze nieotwarty: jego moduł ładuje się leniwie (lazy-features.js), a przyciski
    // czekają na skan — przycisk bez obsługi nic nie robił (błąd od etapu 1b). Najpierw moduł i skan.
    const serial = dwbDocSerial;
    if (typeof ensureLazyFeature === "function") await ensureLazyFeature("review");
    if (typeof runReviewScan === "function" && (el?.disabled || typeof reviewScan === "undefined" || !reviewScan)) await runReviewScan();
    if (docMoved(serial)) return; // „Akceptuj wszystkie” było dla poprzedniego dokumentu
    if (!el || el.disabled || el.hidden) { toast(t("rbNoChanges"), "info"); return; }
    el.click();
  }
  // Wklej: schowek z formatowaniem trafia do TEJ SAMEJ obsługi co Ctrl/⌘+V (zdarzenie „paste” na
  // dokumencie — compose-ui / paste-rich), więc przycisk wkleja dokładnie jak skrót. Chrome pyta
  // raz o zgodę, Safari pokazuje dymek „Wklej”; odmowa lub brak API = podpowiedź o skrócie.
  async function pasteFromClipboard() {
    const target = document.activeElement?.closest?.("[contenteditable='true'], .docx-edit-root") || docCanvasEl;
    const serial = dwbDocSerial;
    let dt = null;
    try {
      dt = new DataTransfer();
      if (navigator.clipboard?.read) {
        for (const item of await navigator.clipboard.read()) {
          for (const type of item.types) {
            const blob = await item.getType(type);
            if (type === "text/html" || type === "text/plain") dt.setData(type, await blob.text());
            else if (type.startsWith("image/")) dt.items.add(new File([blob], `obraz.${type.split("/")[1] || "png"}`, { type }));
          }
        }
      } else if (navigator.clipboard?.readText) {
        dt.setData("text/plain", await navigator.clipboard.readText());
      } else throw new Error("no clipboard API");
    } catch (_) {
      toast(t("rbPasteDenied"), "info");
      return;
    }
    if (docMoved(serial) || !dt.types.length) return; // pytanie o schowek czekało, a dokument się zmienił
    const ev = new ClipboardEvent("paste", { clipboardData: dt, bubbles: true, cancelable: true });
    target?.dispatchEvent(ev);
    // nikt nie obsłużył (zwykły tekst w polu) — wstaw jak przeglądarka
    if (!ev.defaultPrevented) document.execCommand("insertText", false, dt.getData("text/plain"));
  }
  root.addEventListener("click", (e) => {
    const b = /** @type {HTMLButtonElement | null} */ (/** @type {Element} */ (e.target).closest("[data-rb-act]"));
    if (!b || b.disabled) return;
    run(b.dataset.rbAct, b);
  });
  // Korespondencja seryjna (#mmPickBtn): moduł mail-merge.js ładuje się leniwie razem z panel-placeholders.
  // Bez doczytania pierwszy klik był martwy (Uproszczona, Klasyczna i telefon).
  async function clickMailMerge() {
    if (typeof ensureLazyFeature === "function") await ensureLazyFeature("placeholders");
    document.getElementById("mmPickBtn")?.click();
  }
  // jedno wykonanie polecenia dla wstążki i rzędu poleceń telefonu (phone-bar.js)
  function run(a, b) {
    if (a.startsWith("panel:")) {
      if (b?.classList.contains("is-on") && b.getAttribute("aria-expanded") === "true") setSidebarOpen(false); // drugi klik = zamknij
      else dwbShortcuts?.openToolPanel(a.slice(6));
      return;
    }
    if (a.startsWith("align:")) { cu()?.applyAlign(a.slice(6)); return; }
    if (a === "click:#mmPickBtn") { clickMailMerge(); return; }
    if (a.startsWith("click:")) { document.querySelector(a.slice(6))?.click(); return; }
    if (a.startsWith("ps:")) { cu()?.openPageSetupPart(b, a.slice(3)); return; }
    // karta Tabela: polecenie wprost albo część menu tabeli (te same pozycje, bez dubli z przyciskami)
    if (a.startsWith("tbl:")) { cu()?.tableAction(a.slice(4)); return; }
    if (a.startsWith("tblp:")) { const [caps, drop] = TABLE_PARTS[a.slice(5)]; cu()?.openTablePart(b, caps, drop); return; }
    ACT[a]?.(b);
  }
  // przyciski kart nie zabierają kursora z dokumentu (jak pasek formatowania)
  root.addEventListener("mousedown", (e) => {
    if (/** @type {Element} */ (e.target).closest(".tb-btn, .rb-btn, .rb-tab, .rb-nudge, .rb-file, .rb-edit, .rb-launch, .rb-cl-lbl, .rb-sty-more button")) { finishOutsideField(); e.preventDefault(); }
  });
  const fsItem = document.getElementById("fullscreenMenuItem");
  const fsBtn = /** @type {HTMLElement | null} */ (root.querySelector('[data-rb-act="fullscreen"]'));
  function syncExtras() {
    if (fsBtn && fsItem) fsBtn.hidden = fsItem.hidden;
    const strip = /** @type {HTMLInputElement | null} */ (document.getElementById("showSectionChips"));
    const stripOn = !!strip?.checked;
    root.querySelectorAll('[data-rb-act="sectionStrip"]').forEach((b) => {
      b.classList.toggle("is-on", stripOn);
      b.setAttribute("aria-pressed", String(stripOn));
    });
  }
  if (fsItem) new MutationObserver(syncExtras).observe(fsItem, { attributes: true, attributeFilter: ["hidden"] });
  document.getElementById("showSectionChips")?.addEventListener("change", syncExtras);

  // ── opcje wyświetlania (etap 6): Zawsze / Chowaj przy przewijaniu / Tylko karty, gęstość ──
  // Przycisk na końcu rzędu poleceń (menu jak w makiecie) i Plik → Opcje; zapamiętane na urządzeniu.
  const PREFS_KEY = "dwb-rb-prefs-v1";
  const SHOWS = ["pin", "auto", "tabs"];
  const SHOW_ICONS = {
    pin: '<path d="M12 17v5M9 10.8V5h6v5.8l2.8 3.2a1 1 0 0 1-.8 1.7H7a1 1 0 0 1-.8-1.7z"/><path d="M8 5h8"/>',
    auto: '<path d="m6 9 6 6 6-6"/>',
    tabs: '<path d="m18 15-6-6-6 6"/>',
  };
  const defaultDens = () => (window.matchMedia?.("(pointer: coarse)").matches ? "touch" : "mouse");
  const prefs = (() => {
    try { const p = JSON.parse(localStorage.getItem(PREFS_KEY) || "{}"); return { show: SHOWS.includes(p.show) ? p.show : "pin", dens: p.dens === "touch" || p.dens === "mouse" ? p.dens : defaultDens(), layout: p.layout === "classic" ? "classic" : "simple" }; }
    catch (_) { return { show: "pin", dens: defaultDens(), layout: "simple" }; }
  })();
  const optsBtn = document.getElementById("rbOptsBtn");
  const r2 = /** @type {HTMLElement | null} */ (root.querySelector(".rb-r2"));
  let peek = false;
  function savePrefs() { try { localStorage.setItem(PREFS_KEY, JSON.stringify(prefs)); } catch (_) {} }
  function syncPrefs() {
    const b = document.body;
    SHOWS.forEach((v) => b.classList.toggle(`rb-show-${v}`, prefs.show === v));
    b.classList.toggle("rb-touch", prefs.dens === "touch");
    b.classList.toggle("rb-peek", prefs.show === "tabs" && peek);
    if (prefs.show !== "auto") b.classList.remove("rb-tucked");
    optsBtn?.querySelector("svg") && (optsBtn.querySelector("svg").innerHTML = SHOW_ICONS[prefs.show]);
    /** @type {NodeListOf<HTMLElement>} */ (document.querySelectorAll("#rbShowSeg [data-rb-show]")).forEach((x) => { const on = x.dataset.rbShow === prefs.show; x.classList.toggle("is-on", on); x.setAttribute("aria-pressed", String(on)); });
    /** @type {NodeListOf<HTMLElement>} */ (document.querySelectorAll("#rbLayoutSeg [data-rb-layout]")).forEach((x) => { const on = x.dataset.rbLayout === prefs.layout; x.classList.toggle("is-on", on); x.setAttribute("aria-pressed", String(on)); });
    /** @type {NodeListOf<HTMLElement>} */ (document.querySelectorAll("#rbDensSeg [data-rb-dens]")).forEach((x) => { const on = x.dataset.rbDens === prefs.dens; x.classList.toggle("is-on", on); x.setAttribute("aria-pressed", String(on)); });
    requestAnimationFrame(() => strips.forEach((st) => st.sync()));
  }
  function setShow(v) { prefs.show = v; peek = false; savePrefs(); syncPrefs(); }
  function setDens(v) { prefs.dens = v; savePrefs(); syncPrefs(); }
  function setLayout(v) { prefs.layout = v; savePrefs(); applyLayout(); syncPrefs(); }
  function setPeek(v) {
    if (peek === v) return;
    peek = v;
    syncPrefs();
    if (v) requestAnimationFrame(() => { const c = strips.find((x) => x.key === "cmds"); c?.sync(true); });
  }
  function onTabClick(id) {
    if (prefs.show === "tabs") setPeek(!(peek && current === id)); // ta sama karta drugi raz = zwiń
    if (document.body.classList.contains("rb-tucked")) {
      travel = 0;
      if (!isOverlayAuto()) tuckLockUntil = performance.now() + 260;
      document.body.classList.remove("rb-tucked");
    }
    select(id);
  }
  optsBtn?.addEventListener("click", () => {
    const icon = (v) => `<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">${SHOW_ICONS[v]}</svg>`;
    const KEYS = { pin: ["rbShowPin", "rbShowPinDesc"], auto: ["rbShowAuto", "rbShowAutoDesc"], tabs: ["rbShowTabs", "rbShowTabsDesc"] };
    const LAY = { simple: ["rbLayoutSimple", "rbLayoutSimpleDesc", '<path d="M3 12h18"/><rect x="3" y="8" width="18" height="8" rx="2"/>'], classic: ["rbLayoutClassic", "rbLayoutClassicDesc", '<rect x="3" y="4" width="18" height="16" rx="2"/><path d="M3 15h18M9 4v11M15 4v11"/>'] };
    cu()?.openMenu(optsBtn, [
      { cap: t("rbLayoutLabel") },
      ...["simple", "classic"].map((v) => ({ label: t(LAY[v][0]), desc: t(LAY[v][1]), icon: `<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">${LAY[v][2]}</svg>`, checked: prefs.layout === v, onPick: () => setLayout(v) })),
      { cap: t("rbShowLabel") },
      ...SHOWS.map((v) => ({ label: t(KEYS[v][0]), desc: t(KEYS[v][1]), icon: icon(v), checked: prefs.show === v, onPick: () => setShow(v) })),
    ]);
  });
  document.getElementById("rbShowSeg")?.addEventListener("click", (e) => { const b = /** @type {HTMLElement | null} */ (/** @type {Element} */ (e.target).closest("[data-rb-show]")); if (b) setShow(b.dataset.rbShow); });
  document.getElementById("rbLayoutSeg")?.addEventListener("click", (e) => { const b = /** @type {HTMLElement | null} */ (/** @type {Element} */ (e.target).closest("[data-rb-layout]")); if (b) setLayout(b.dataset.rbLayout); });
  document.getElementById("rbDensSeg")?.addEventListener("click", (e) => { const b = /** @type {HTMLElement | null} */ (/** @type {Element} */ (e.target).closest("[data-rb-dens]")); if (b) setDens(b.dataset.rbDens); });
  // Ctrl/⌘+F1: tylko karty ↔ zawsze (jak w Wordzie)
  document.addEventListener("keydown", (e) => {
    if (!on) return;
    if (e.key === "F1" && (e.ctrlKey || e.metaKey) && !e.altKey && !e.shiftKey) {
      e.preventDefault();
      setShow(prefs.show === "tabs" ? "pin" : "tabs");
    } else if (e.key === "Escape" && peek) setPeek(false);
  });
  // wysunięte polecenia (Tylko karty) chowa klik poza wstążką — nie w menu, które z niej wyszło
  document.addEventListener("pointerdown", (e) => {
    if (!peek || /** @type {Element} */ (e.target).closest("#ribbon, .compose-pop, .cursor-hint")) return;
    if (document.querySelector(".compose-pop-form, dialog.app-dialog[open]")) return; // okienko pyta o zapis: po „Anuluj” rząd dalej stoi nad nim
    setPeek(false);
  }, true);
  // Tylko karty: wydane polecenie zwija wysunięty rząd (jak w Wordzie). Przycisk z menu czeka na wybór w okienku;
  // Malarz zostaje, bo dwuklik (tryb ciągły) trafiłby drugim kliknięciem w kartkę.
  function tuckAfterCommand(e) {
    if (!peek || (e.type === "keydown" && e.key !== "Enter")) return;
    const el = /** @type {Element} */ (e.target);
    const from = /** @type {Element | undefined} */ (e.composedPath().find((n) => n instanceof Element && n.classList.contains("compose-pop")));
    if (from ? from.isConnected : e.type === "keydown" || !el.closest(e.type === "change"
      ? ".rb-panel select" : '.rb-panel button:not(:disabled, #fmtPainterBtn, .rb-sty-more button, [aria-haspopup]:not([data-rb-act^="panel:"]))')) return;
    if (document.querySelector(".compose-pop")) return; // „Więcej…” otworzyło następne okienko przy tym samym przycisku
    const hadFocus = r2?.contains(document.activeElement);
    setPeek(false);
    if (hadFocus && typeof returnFocusToEditor === "function") returnFocusToEditor(root.querySelector('.rb-tab[aria-selected="true"]'));
  }
  for (const type of ["click", "change", "keydown"]) document.addEventListener(type, tuckAfterCommand);
  // Chowaj przy przewijaniu: na myszy płynny akordeon (tuckLockUntil tłumi wtórny scroll animacji),
  // na dotyku pływająca warstwa (transform, 0 px skoku tekstu pod palcem). Progi 24 px, ochrona
  // przed sprężynowaniem na dole (iOS) i powiększaniem jak w app-frame.js (tb-float).
  const vpEl = document.getElementById("docViewport");
  const TUCK_DOWN = 24;
  const SHOW_UP = 24;
  let lastTop = 0;
  let travel = 0;
  let tuckLockUntil = 0;
  let pinching = false;
  let zoomUntil = 0;
  let r2ExpandedH = 0;
  const isOverlayAuto = () => !!(r2 && getComputedStyle(r2).position === "absolute");
  const pauseZoom = (ms) => { zoomUntil = Math.max(zoomUntil, performance.now() + ms); travel = 0; };
  vpEl?.addEventListener("touchstart", (e) => { if (e.touches.length > 1) { pinching = true; pauseZoom(600); } }, { passive: true });
  const endPinch = (e) => { if (!e.touches.length && pinching) { pinching = false; pauseZoom(600); } };
  vpEl?.addEventListener("touchend", endPinch, { passive: true });
  vpEl?.addEventListener("touchcancel", endPinch, { passive: true });
  vpEl?.addEventListener("wheel", (e) => { if (e.ctrlKey) pauseZoom(450); }, { passive: true });
  document.getElementById("docCanvas")?.addEventListener("dwb-zoom", () => pauseZoom(450));
  vpEl?.addEventListener("scroll", () => {
    const top = vpEl.scrollTop, d = top - lastTop;
    lastTop = top;
    if (!on || prefs.show !== "auto") return;
    const now = performance.now();
    if (now < tuckLockUntil) return; // ignoruj wtórny scroll wywołany animacją akordeonu na desktopie
    const b = document.body;
    const tucked = b.classList.contains("rb-tucked");
    const rh = r2?.offsetHeight || r2ExpandedH || (prefs.layout === "classic" ? 98 : prefs.dens === "touch" ? 52 : 44);
    if (rh > 0) r2ExpandedH = rh;
    // na samej górze wstążka zawsze wraca (bez pustego pasa nad pierwszą stroną)
    if (top <= Math.max(rh, 12)) {
      travel = 0;
      if (tucked) {
        if (!isOverlayAuto()) tuckLockUntil = now + 260;
        b.classList.remove("rb-tucked");
      }
      return;
    }
    // sprężynowanie na dole w Safari (iOS) odbija w górę — to nie jest prośba o wysunięcie paska
    const maxScroll = vpEl.scrollHeight - vpEl.clientHeight;
    if (top >= maxScroll - 2) { travel = 0; return; }
    if (pinching || now < zoomUntil) { travel = 0; return; }
    if (d === 0) return;
    if ((d > 0) !== (travel > 0)) travel = 0;
    travel += d;
    if (!tucked && travel > TUCK_DOWN && top > rh + 8) {
      if (maxScroll < rh + 48) return;
      travel = 0;
      if (!isOverlayAuto()) tuckLockUntil = now + 260;
      b.classList.add("rb-tucked");
    } else if (tucked && travel < -SHOW_UP) {
      travel = 0;
      if (!isOverlayAuto()) tuckLockUntil = now + 260;
      b.classList.remove("rb-tucked");
    }
  }, { passive: true });
  r2?.addEventListener("focusin", () => {
    if (document.body.classList.contains("rb-tucked")) {
      travel = 0;
      if (!isOverlayAuto()) tuckLockUntil = performance.now() + 260;
      document.body.classList.remove("rb-tucked");
    }
  }); // Tab do poleceń

  // ── start ─────────────────────────────────────────────────────────────────
  syncPrefs();
  place(deskMq.matches);
  deskMq.addEventListener("change", (e) => place(e.matches));
  syncMode();
  syncTableTab();
  syncExtras();
  cu()?.syncHighlightBar?.();
  // zmiana języka: napis trybu i podpowiedzi strzałek
  document.addEventListener("dwb:lang", () => {
    syncMode();
    strips.forEach((s) => s.sync());
  });

  // przełącza na kartę, na której stoi kontrolka (np. skrót klawiszowy otwiera jej okienko)
  function reveal(target) {
    const el = typeof target === "string" ? document.querySelector(target) : target;
    const p = el?.closest?.(".rb-panel");
    if (p) select(p.dataset.rtab);
    return !!p;
  }

  return { select, reveal, run, isOn: () => on, current: () => current, prefs: () => ({ ...prefs, peek }), setShow, setDens, setLayout };
})();
