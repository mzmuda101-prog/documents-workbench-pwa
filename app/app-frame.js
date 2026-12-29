// app-frame.js — „rama ekranu” wokół dokumentu (paczka B, makieta zaakceptowana 2026-09-28).
// Wzór: sheet-workbench-pwa/app/app-frame.js — ta sama rodzina zachowań.
//
// Co tu jest i dlaczego:
// - Nagłówek pokazuje, CO jest otwarte: nazwę pliku + jedną linię o nim (słowa, akapity,
//   czy zapis idzie w miejscu, czy jako nowy plik).
// - „Zapisz” na wierzchu: szary bez zmian, akcent + liczba zmian po edycji. Klik robi
//   dokładnie to, co „Zapisz” w panelu (albo „Zapisz jako”, gdy „Zapisz” jest niedostępne).
// - Menu ⋯: język, motyw, odświeżenie, zamknięcie dokumentu, inne aplikacje, stan PWA.
// - Panel OBOK dokumentu od 1024 px (bez nakładki i rozmytego tła), niżej — wysuwany.
// - „Znajdź ustawienie…” filtruje sekcje panelu.
// - Pasek nad dokumentem: szukanie, Czytanie/Edycja, B/I/U (tylko w Edycji), zoom.
// - Skróty sekcji z nagłówków dokumentu (da się schować — prośba Mateusza).
// - Telefon: nagłówek zwija się przy przewijaniu dokumentu.
// - Bezpiecznik przepełnienia: rzędy o zmiennej długości przewijają się w bok, a krawędź
//   miękko wygasa TYLKO wtedy, gdy faktycznie jest co przewinąć (zasada Mateusza).

const DOCK_KEY = "dwb-panel-docked-open-v1";
const SECTION_STRIP_KEY = "dwb-section-strip-v1";
const SECTION_CHIPS_MAX = 40;

// ── bezpiecznik przepełnienia ─────────────────────────────────────────────────
function attachOverflowFade(el) {
  if (!el || el._dwbFade) return;
  el._dwbFade = true;
  el.classList.add("overflow-fade");
  const sync = () => {
    const max = el.scrollWidth - el.clientWidth;
    el.classList.toggle("more-l", max > 1 && el.scrollLeft > 2);
    el.classList.toggle("more-r", max > 1 && el.scrollLeft < max - 2);
  };
  // Pionowe kółko myszy przewija rząd w bok (Shift+kółko działa natywnie).
  el.addEventListener("wheel", (e) => {
    if (Math.abs(e.deltaY) <= Math.abs(e.deltaX)) return;
    if (el.scrollWidth <= el.clientWidth + 1) return;
    el.scrollLeft += e.deltaY;
    e.preventDefault();
  }, { passive: false });
  el.addEventListener("scroll", sync, { passive: true });
  if (typeof ResizeObserver === "function") new ResizeObserver(sync).observe(el);
  // Zmiana treści rzędu → odczyt szerokości raz na klatkę (w rAF), nie w mikrozadaniu
  // zaraz po mutacji: tam scrollWidth wymuszał synchroniczny układ CAŁEJ strony (z tabelą)
  // w środku pracy, która za chwilę i tak znów go unieważni — kilka razy na jedną akcję.
  let syncQueued = false;
  const syncSoon = () => {
    if (syncQueued) return;
    syncQueued = true;
    requestAnimationFrame(() => { syncQueued = false; sync(); });
  };
  if (typeof MutationObserver === "function") new MutationObserver(syncSoon).observe(el, { childList: true, subtree: true, characterData: true });
  el._dwbFadeSync = sync;
  sync();
}

function formatChangesCount(n) {
  if (n === 1) return t("changesOne");
  const mod10 = n % 10;
  const mod100 = n % 100;
  const few = mod10 >= 2 && mod10 <= 4 && (mod100 < 12 || mod100 > 14);
  return t(few ? "changesFew" : "changesMany", { n });
}

// Tab / Shift+Tab w kółko po widocznych kontrolkach okna (podgląd wydruku, ekran Plik).
function dwbTrapTab(e, root) {
  const items = [...root.querySelectorAll("a[href], button, input, select, textarea, summary, [tabindex], [contenteditable='true']")]
    .filter((n) => n.tabIndex >= 0 && !n.disabled && !n.closest("[inert]")
      && (n.checkVisibility ? n.checkVisibility({ visibilityProperty: true }) : n.getClientRects().length));
  if (!items.length) return;
  // zawsze sami: Safari pomija przyciski przy zwykłym Tabie i wyskakiwał poza okno
  const i = items.indexOf(document.activeElement);
  e.preventDefault();
  items[i < 0 ? (e.shiftKey ? items.length - 1 : 0) : (i + (e.shiftKey ? -1 : 1) + items.length) % items.length].focus();
}

const appFrame = (() => {
  const heroEl = document.querySelector(".hero");
  const heroTitleEl = document.getElementById("heroTitle");
  const heroMetaEl = document.getElementById("heroMeta");
  const heroSaveBtn = document.getElementById("heroSaveBtn");
  const heroSaveCount = document.getElementById("heroSaveCount");
  const heroGrip = document.getElementById("heroGrip");
  const menuBtn = document.getElementById("appMenuBtn");
  const menuEl = document.getElementById("appMenu");
  const buildEl = document.getElementById("appMenuBuild");
  const panelCountEl = document.getElementById("panelToggleCount");
  const sidebarNode = document.querySelector(".sidebar");
  const mainNode = document.querySelector(".main");
  const statusWordsEl = document.getElementById("statusWords");
  const statusDirtyEl = document.getElementById("statusDirty");
  const searchPosEl = document.getElementById("searchPos");
  const stripEl = document.getElementById("sectionStrip");
  const chipsEl = document.getElementById("sectionChips");
  const stripHideBtn = document.getElementById("sectionStripHide");
  const stripOpt = /** @type {HTMLInputElement | null} */ (document.getElementById("showSectionChips"));
  const narrowMq = matchMedia("(max-width: 768px)");
  const dockMq = matchMedia("(min-width: 1024px)");
  const tabletDockMq = matchMedia("(min-width: 769px)");

  // ── nagłówek: plik ─────────────────────────────────────────────────────────
  function syncFile() {
    const hasFile = !!originalFileBytes;
    heroEl?.classList.toggle("has-file", hasFile);
    if (heroTitleEl) {
      heroTitleEl.textContent = hasFile ? currentFileName : "Documents Workbench";
      // pełna nazwa, gdy ucięta: „title” pod myszą, przytrzymanie na dotyku (cursor-hint.js; bez dotyku
      // bez data-hint, żeby nie było dwóch dymków naraz)
      if (hasFile) {
        if (matchMedia("(any-pointer: coarse)").matches) Object.assign(heroTitleEl.dataset, { hint: currentFileName, hintTouch: "on" });
        heroTitleEl.setAttribute("title", currentFileName);
      } else {
        delete heroTitleEl.dataset.hint;
        delete heroTitleEl.dataset.hintTouch;
        heroTitleEl.removeAttribute("title");
      }
    }
    const s = documentStructure;
    const words = hasFile && s ? t("metaWords", { n: s.words.toLocaleString(I18N[currentLang].locale), w: countWord("words", s.words) }) : "";
    if (heroMetaEl) {
      const parts = [];
      if (hasFile && s) {
        parts.push(words, t("metaParas", { n: s.paragraphs.toLocaleString(I18N[currentLang].locale), w: countWord("paras", s.paragraphs) }));
      }
      if (hasFile) parts.push(fileHandle ? t("metaInPlace") : t("metaSaveAs"));
      heroMetaEl.replaceChildren(...parts.map((txt, i) => {
        const span = document.createElement("span");
        span.textContent = txt;
        if (i) span.className = "hero-meta-sep";
        return span;
      }));
    }
    if (statusWordsEl) statusWordsEl.textContent = hasFile && s ? wordsLabel(s.words) : "";
    const closeDoc = document.getElementById("closeDocBtn");
    if (closeDoc) closeDoc.classList.toggle("hidden", !hasFile);
    syncSave();
  }

  // ── Zapisz + liczba zmian ──────────────────────────────────────────────────
  // Zmiana = jedna operacja (zamień, korekta, placeholdery, Enter/Backspace w podglądzie…)
  // albo jeden akapit poprawiony wpisywaniem. Liczymy tanio (bez porównywania całego
  // dokumentu przy każdym klawiszu): zbiór dotkniętych akapitów + licznik operacji.
  let opCount = 0;
  const touchedParas = new Set();
  function pendingCount() {
    // Z historią cofania (undo.js) liczymy DOKŁADNIE kroki od ostatniego zapisu — po
    // Cofnij licznik maleje, a powrót do zapisanego stanu gasi „Zapisz”.
    if (typeof dwbUndo !== "undefined") return dwbUndo.changesSinceSave();
    return opCount + touchedParas.size;
  }
  let saveSyncQueued = false;
  function syncSave() {
    if (saveSyncQueued) return;
    saveSyncQueued = true;
    requestAnimationFrame(() => {
      saveSyncQueued = false;
      if (!heroSaveBtn) return;
      const hasFile = !!originalFileBytes;
      heroSaveBtn.hidden = !hasFile;
      const dirty = hasFile && !!hasUnsavedChanges;
      const n = dirty ? Math.max(1, pendingCount()) : 0;
      heroSaveBtn.classList.toggle("is-dirty", dirty);
      if (heroSaveCount) {
        heroSaveCount.hidden = !dirty;
        heroSaveCount.dataset.count = String(n);
        heroSaveCount.textContent = n > 99 ? "99+" : String(n);
      }
      heroSaveBtn.setAttribute("aria-label", dirty ? t("heroSaveDirty", { changes: formatChangesCount(n) }) : t("heroSave"));
      if (statusDirtyEl) {
        statusDirtyEl.hidden = !dirty;
        statusDirtyEl.textContent = dirty ? `● ${t("statusUnsaved", { changes: formatChangesCount(n) })}` : "";
      }
    });
  }
  function clickSave() {
    if (saveBtn && !saveBtn.disabled) saveBtn.click();
    else if (saveAsBtn && !saveAsBtn.disabled) saveAsBtn.click();
  }
  heroSaveBtn?.addEventListener("click", clickSave);

  // Wpisywanie w podglądzie → dotknięty akapit (delegacja, bez ruszania docx-inline-edit.js).
  // Licznik słów w nagłówku opiera się na documentStructure, które podczas zwykłego
  // pisania nie jest przebudowywane. Odświeżamy je po krótkiej pauzie: licznik jest
  // aktualny, a długi dokument nie jest skanowany po każdym klawiszu.
  let liveMetaTimer = 0;
  function scheduleLiveMetaSync() {
    clearTimeout(liveMetaTimer);
    liveMetaTimer = setTimeout(() => {
      liveMetaTimer = 0;
      if (!originalFileBytes || !docCanvasEl) return;
      documentStructure = analyzeDocumentDom(docCanvasEl);
      syncFile();
    }, 180);
  }
  docCanvasEl?.addEventListener("input", (e) => {
    const p = docCaretParagraph(e.target);
    if (p && p.dataset.paraIndex != null) {
      touchedParas.add(p.dataset.paraIndex);
      syncSave();
      scheduleLiveMetaSync();
    }
  }, true);

  // Jedno miejsce „stan zmian”: zdarzenie dwb:dirty. false = zapisane / nowy plik → zeruj licznik.
  document.addEventListener("dwb:dirty", (e) => {
    if (!/** @type {CustomEvent} */ (e).detail?.dirty) { opCount = 0; touchedParas.clear(); }
    syncSave();
  });
  // Operacje na dokumencie przechodzą przez applyDocumentEdit albo (Enter/Backspace/Tab
  // w podglądzie) applyInlineStructuralEdit — tam liczymy +1 za udaną operację.
  ["applyDocumentEdit", "applyInlineStructuralEdit"].forEach((name) => {
    const orig = window[name];
    if (typeof orig !== "function") return;
    window[name] = async function countedEdit(...args) {
      const n = await orig.apply(this, args);
      if (n > 0) { opCount += 1; syncSave(); }
      return n;
    };
  });

  // Ctrl/⌘+S = Zapisz (jak w Sheet). Tylko gdy jest dokument — inaczej zostaw przeglądarce.
  document.addEventListener("keydown", (e) => {
    if (!(e.ctrlKey || e.metaKey) || e.altKey || e.shiftKey) return;
    if (e.code !== "KeyS") return;
    if (!originalFileBytes) return;
    e.preventDefault();
    clickSave();
  });

  // ── menu ⋯ ─────────────────────────────────────────────────────────────────
  function menuItems() {
    return Array.from(/** @type {NodeListOf<HTMLButtonElement>} */ (menuEl.querySelectorAll("button, a[href]"))).filter((el) => !el.disabled && el.offsetParent !== null);
  }
  // Menu mieszka w <body>, nie w nagłówku: nagłówek ma backdrop-filter (to tworzy własny
  // układ odniesienia dla position:fixed) — menu w środku byłoby przycięte.
  if (menuEl && menuEl.parentElement !== document.body) document.body.appendChild(menuEl);
  function placeMenu() {
    const r = menuBtn.getBoundingClientRect();
    const vw = document.documentElement.clientWidth;
    const width = Math.min(268, vw - 16);
    menuEl.style.width = `${width}px`;
    menuEl.style.top = `${Math.round(r.bottom + 8)}px`;
    menuEl.style.left = `${Math.round(Math.max(8, Math.min(vw - width - 8, r.right - width)))}px`;
    menuEl.style.maxHeight = `${Math.max(160, window.innerHeight - r.bottom - 20)}px`;
  }
  function setMenuOpen(open, opts = {}) {
    if (!menuEl || !menuBtn) return;
    if (!open) dwbOverlays.close("appMenu");
    else if (!dwbOverlays.open("appMenu", () => setMenuOpen(false))) return;
    menuEl.hidden = !open;
    menuBtn.setAttribute("aria-expanded", String(open));
    if (open) {
      placeMenu();
      // wskaźnik PL/EN liczy się z rozmiarów przycisków — w ukrytym menu było 0
      if (typeof syncLangSwitchPill === "function") syncLangSwitchPill();
      if (buildEl && typeof APP_BUILD_VERSION !== "undefined") buildEl.textContent = t("versionLabel", { v: APP_BUILD_VERSION });
      if (opts.focusFirst) { const first = menuItems()[0]; if (first) /** @type {HTMLElement} */ (first).focus(); }
    } else if (opts.returnFocus) {
      if (menuFromText) returnFocusToEditor(menuBtn);
      else menuBtn.focus();
    }
  }
  // kursor stał w tekście, gdy sięgnięto po menu: tylko wtedy Esc oddaje fokus dokumentowi (nie np. z pola Szukaj)
  let menuFromText = false;
  if (menuBtn && menuEl) {
    menuBtn.addEventListener("pointerdown", () => { menuFromText = !!docCaretParagraph(document.activeElement); });
    menuBtn.addEventListener("click", (e) => {
      e.stopPropagation();
      if (e.detail === 0) menuFromText = false; // otwarte klawiaturą: fokus był na przycisku
      setMenuOpen(menuEl.hidden, { focusFirst: e.detail === 0 }); // klawiatura → fokus w menu
    });
    document.addEventListener("pointerdown", (e) => {
      if (menuEl.hidden || menuEl.contains(/** @type {Node} */ (e.target)) || menuBtn.contains(/** @type {Node} */ (e.target))) return;
      tapOnlyCloses(e);
      setMenuOpen(false);
    });
    // Esc zamyka menu zawsze, gdy jest otwarte (faza capture — przed innymi Esc).
    document.addEventListener("keydown", (e) => {
      if (e.key !== "Escape" || menuEl.hidden) return;
      e.preventDefault();
      e.stopPropagation();
      setMenuOpen(false, { returnFocus: menuEl.contains(document.activeElement) || document.activeElement === menuBtn
        || (menuFromText && document.activeElement === document.body) }); // Safari nie daje fokusu klikniętemu przyciskowi
    }, true);
    menuEl.addEventListener("keydown", (e) => {
      if (e.key !== "ArrowDown" && e.key !== "ArrowUp") return;
      const items = menuItems();
      const i = items.indexOf(/** @type {HTMLButtonElement} */ (document.activeElement));
      const next = items[(i + (e.key === "ArrowDown" ? 1 : -1) + items.length) % items.length];
      if (next) { e.preventDefault(); /** @type {HTMLElement} */ (next).focus(); }
    });
    window.addEventListener("resize", () => { if (!menuEl.hidden) placeMenu(); }, { passive: true });
    // okno otwarte z menu po zamknięciu oddaje fokus temu, co miało go przed nim — ma to być ⋯, nie schowana pozycja
    menuEl.addEventListener("click", (e) => {
      if (/** @type {Element} */ (e.target).closest(".app-menu-item") && menuEl.contains(document.activeElement)) menuBtn.focus({ preventScroll: true });
    }, true);
    // Akcje w menu (odśwież, zamknij dokument, link) — menu niech się zamknie.
    menuEl.querySelectorAll(".app-menu-item").forEach((el) => el.addEventListener("click", () => setMenuOpen(false)));
  }

  // ── Czytanie / Edycja ──────────────────────────────────────────────────────
  const modeBtns = Array.from(document.querySelectorAll(".mode-switch .mode-btn"));
  // Wskaźnik pod aktywnym przyciskiem przesuwa się jak w nowym Wordzie. Tylko transform
  // (kompozytor): przełączenie trybu przelicza style całego dokumentu (~50 ms na długim pliku),
  // a ruch wskaźnika ma zostać płynny mimo to. Różna szerokość „Czytanie”/„Edycja” = scaleX.
  const modeSwitchEl = document.querySelector(".mode-switch");
  const modePill = modeSwitchEl ? document.createElement("span") : null;
  if (modePill) {
    modePill.className = "mode-pill";
    modePill.setAttribute("aria-hidden", "true");
    modeSwitchEl.prepend(modePill);
    modeSwitchEl.classList.add("has-pill");
  }
  let modePillAt = null; // { x, w } — ostatnie położenie (punkt startu animacji)
  function placeModePill(animate) {
    const btn = modeBtns.find((b) => b.classList.contains("is-active"));
    if (!modePill || !btn || !/** @type {HTMLElement} */ (btn).offsetWidth) return; // pasek ukryty (pusty start) — RO poprawi
    const at = { x: /** @type {HTMLElement} */ (btn).offsetLeft, w: /** @type {HTMLElement} */ (btn).offsetWidth };
    modePill.style.width = `${at.w}px`;
    modePill.style.transform = `translateX(${at.x}px)`;
    const from = modePillAt;
    modePillAt = at;
    if (!animate || !from || (from.x === at.x && from.w === at.w) || !modePill.animate) return;
    if (matchMedia("(prefers-reduced-motion: reduce)").matches) return;
    modePill.getAnimations().forEach((a) => a.cancel());
    modePill.animate([
      { transform: `translateX(${from.x}px) scaleX(${from.w / at.w})` },
      { transform: `translateX(${at.x}px)` },
    ], { duration: 200, easing: "cubic-bezier(0.23, 1, 0.32, 1)" });
  }
  if (modePill && typeof ResizeObserver === "function") {
    // pokazanie paska, zmiana języka (inna szerokość napisów), układ telefonu — bez animacji
    new ResizeObserver(() => placeModePill(false)).observe(modeSwitchEl);
  }
  function syncModeSwitch() {
    const ro = !!readModeEl?.checked;
    const mode = ro ? "read" : typeof dwbTrack !== "undefined" && dwbTrack.isOn() ? "suggest" : "edit";
    modeBtns.forEach((b) => {
      const on = /** @type {HTMLElement} */ (b).dataset.mode === mode;
      b.classList.toggle("is-active", on);
      b.setAttribute("aria-pressed", String(on));
    });
    placeModePill(true);
  }
  function setReadOnly(ro) {
    if (!readModeEl || readModeEl.checked === !!ro) { syncModeSwitch(); return; }
    readModeEl.checked = !!ro;
    readModeEl.dispatchEvent(new Event("change", { bubbles: true }));
  }
  // Sugerowanie = Edycja + śledzenie zmian; Edycja z Sugerowania kończy śledzenie (poprawki zostają
  // w dokumencie — jak przełączenie z Recenzowania na Edycję w Wordzie); Czytanie śledzenia nie rusza
  modeBtns.forEach((b) => b.addEventListener("click", async () => {
    const m = /** @type {HTMLElement} */ (b).dataset.mode;
    setReadOnly(m === "read");
    if (typeof dwbTrack === "undefined" || m === "read") return;
    if (m === "suggest" && !dwbTrack.isOn()) await dwbTrack.start();
    else if (m === "edit" && dwbTrack.isOn()) await dwbTrack.stop();
    syncModeSwitch();
  }));
  readModeEl?.addEventListener("change", syncModeSwitch);
  document.addEventListener("dwb:track", syncModeSwitch);

  // ── zoom na pasku ──────────────────────────────────────────────────────────
  // Procent + ikonka widoku (telefon = Widok mobilny, monitor = desktopowy); stuknięcie
  // otwiera wybór widoku (mobile-doc-zoom.js).
  const zoomNowEl = document.getElementById("zoomNowText");
  function syncZoomNow() {
    if (!zoomNowEl) return;
    zoomNowEl.textContent = `${Math.round((parseFloat(zoomLevelEl?.value) || 1) * 100)}%`;
    const btn = document.getElementById("zoomNow");
    if (btn && typeof getViewLayout === "function") btn.dataset.layout = getViewLayout();
  }
  function stepZoom(dir) {
    if (!zoomLevelEl) return;
    const { min, max } = typeof getZoomLimits === "function" ? getZoomLimits() : { min: 0.5, max: 2 };
    const cur = parseFloat(zoomLevelEl.value) || 1;
    // kroki jak w Wordzie: co 10 %, z „przyciąganiem” do okrągłych wartości
    const next = Math.round((cur + dir * 0.1) * 10) / 10;
    zoomLevelEl.value = String(Math.max(min, Math.min(max, next)));
    zoomLevelEl.dispatchEvent(new Event("input", { bubbles: true }));
  }
  document.getElementById("zoomInBtn")?.addEventListener("click", () => stepZoom(1));
  document.getElementById("zoomOutBtn")?.addEventListener("click", () => stepZoom(-1));
  const origApplyZoom = window.applyZoom;
  window.applyZoom = function applyZoomAndShow(...args) {
    const r = origApplyZoom.apply(this, args);
    syncZoomNow();
    return r;
  };

  // ── szukanie na pasku (moduł Znajdź i zamień ładuje się leniwie) ────────────
  // Pole i ↑↓ są na wierzchu od razu, a find-replace-workbench.js dociąga się przy
  // pierwszym użyciu. Pierwszy Enter/↑↓ przed załadowaniem nie może przepaść.
  const FR = "find-replace";
  const frLoaded = () => typeof lazyFeatureLoaded !== "undefined" && lazyFeatureLoaded.has(FR);
  searchQueryEl?.addEventListener("focus", () => { ensureLazyFeature(FR).catch(() => {}); }, { once: true });
  searchQueryEl?.addEventListener("keydown", (e) => {
    if (frLoaded() || (e.key !== "Enter" && e.key !== "F3")) return;
    e.preventDefault();
    e.stopImmediatePropagation();
    ensureLazyFeature(FR).then(() => runFindReplaceScan()).catch(() => {});
  });
  /** @type {[string, number][]} */ ([["frPrevBtn", -1], ["frNextBtn", 1]]).forEach(([id, d]) => {
    document.getElementById(id)?.addEventListener("click", (e) => {
      if (frLoaded()) return;
      e.stopImmediatePropagation();
      ensureLazyFeature(FR).then(() => stepFrMatch(d)).catch(() => {});
    });
  });
  // Telefon: ↑ ↓ tylko przy wpisanej frazie — puste pole szukania dostaje ich miejsce.
  const docToolbarEl = document.getElementById("docToolbar");
  // przyciski paska nie zabierają kursora z dokumentu; pola i listy dostają fokus jak zwykle
  docToolbarEl?.addEventListener("mousedown", (e) => { if (/** @type {Element} */ (e.target).closest("button")) { finishOutsideField(); e.preventDefault(); } });
  const syncHasQuery = () => docToolbarEl?.classList.toggle("has-query", !!searchQueryEl?.value.trim());
  // „Znajdź” w panelu to drugie okienko na to samo pole: fraza, wyniki i Enter idą przez pole na pasku.
  const frFindEl = /** @type {HTMLInputElement | null} */ (document.getElementById("frFind"));
  frFindEl?.addEventListener("input", () => {
    if (!searchQueryEl) return;
    searchQueryEl.value = frFindEl.value;
    searchQueryEl.dispatchEvent(new Event("input", { bubbles: true }));
  });
  frFindEl?.addEventListener("keydown", (e) => {
    if ((e.key !== "Enter" && e.key !== "F3") || e.isComposing) return;
    e.preventDefault();
    e.stopPropagation();
    searchQueryEl?.dispatchEvent(new KeyboardEvent("keydown", { key: e.key, shiftKey: e.shiftKey, bubbles: true, cancelable: true }));
  });
  searchQueryEl?.addEventListener("input", () => {
    if (frFindEl && frFindEl.value !== searchQueryEl.value) frFindEl.value = searchQueryEl.value;
    if (!searchQueryEl.value.trim()) {
      if (searchPosEl) searchPosEl.textContent = "";
      document.getElementById("frStatus")?.replaceChildren(); // „Brak trafień” nie dotyczy pustego pola
    }
    syncHasQuery();
  });
  syncHasQuery();

  // ── liczniki: przy sekcjach panelu i na ⚙ ──────────────────────────────────
  function setSummaryCount(panelId, n) {
    const summary = document.querySelector(`#${panelId} > summary`);
    if (!summary) return;
    let badge = summary.querySelector(".panel-count");
    if (!n) { badge?.remove(); return; }
    if (!badge) {
      badge = document.createElement("span");
      badge.className = "panel-count";
      summary.querySelector(".chevron")?.before(badge);
    }
    badge.textContent = n > 999 ? "999+" : String(n);
  }
  // ── dolny pasek przy wstążce: błędy (po sprawdzeniu w Korekcie) i język sprawdzania ─────────
  const statusProofEl = document.getElementById("statusProof");
  const statusProofNEl = document.getElementById("statusProofN");
  const statusLangEl = document.getElementById("statusLang");
  const grammarLangSel = /** @type {HTMLSelectElement | null} */ (document.getElementById("grammarLang"));
  function syncStatusProof(n) {
    if (!statusProofEl) return;
    statusProofNEl.textContent = n ? fmtNum(n) : "";
    statusProofEl.classList.toggle("has-n", !!n);
    statusProofEl.setAttribute("aria-label", n ? t("statusProofN", { n }) : t("statusProof"));
  }
  function syncStatusLang() {
    if (!statusLangEl) return;
    const lang = t(grammarLangSel?.value === "en" ? "statusLangEn" : "statusLangPl");
    document.getElementById("statusLangTxt").textContent = lang;
    statusLangEl.setAttribute("aria-label", t("statusLang", { lang }));
  }
  const openProof = (focusEl) => { if (typeof dwbShortcuts !== "undefined") dwbShortcuts.openToolPanel("panel-grammar", focusEl); };
  statusProofEl?.addEventListener("click", () => openProof());
  statusLangEl?.addEventListener("click", () => openProof(grammarLangSel));
  grammarLangSel?.addEventListener("change", syncStatusLang);
  syncStatusLang();

  function syncPanelCounts() {
    const hits = typeof frMatches !== "undefined" ? frMatches.length : 0;
    const pos = typeof frActiveIndex !== "undefined" ? frActiveIndex : -1;
    const grammar = typeof grammarScan !== "undefined" && grammarScan?.hits ? grammarScan.hits.length + (grammarScan.spelling?.length || 0) : 0;
    const fields = typeof placeholderScan !== "undefined" && placeholderScan?.fields ? placeholderScan.fields.length : 0;
    setSummaryCount("panel-search", hits);
    setSummaryCount("panel-grammar", grammar);
    setSummaryCount("panel-placeholders", fields);
    const review = typeof docReviewCounts !== "undefined" && originalFileBytes ? docReviewCounts.changes + docReviewCounts.comments : 0;
    setSummaryCount("panel-review", review);
    setSummaryCount("panel-forms", typeof docFormCounts !== "undefined" && originalFileBytes ? docFormCounts.fields : 0);
    if (searchPosEl) {
      const q = searchQueryEl?.value.trim();
      searchPosEl.textContent = !q ? "" : hits ? `${pos + 1} / ${hits}` : "0";
      searchPosEl.classList.toggle("is-empty", !!q && !hits);
    }
    syncStatusProof(grammar);
    // ⚙: to, co czeka w panelu (sugestie korekty + pola do wypełnienia); trafienia są na pasku
    const waiting = grammar + fields;
    if (panelCountEl) {
      panelCountEl.hidden = !waiting;
      panelCountEl.textContent = waiting > 99 ? "99+" : String(waiting);
    }
  }

  // ── panel OBOK dokumentu (≥1024 px) ────────────────────────────────────────
  // Poniżej 1024 px panel zostaje wysuwany (nakładka / arkusz od dołu na telefonie).
  // Od 1024 px staje obok: .main dostaje lewy margines = szerokość panelu, a panel
  // (dalej position:fixed — własne przewijanie) stoi na wysokości obszaru dokumentu.
  // Otwarty/zamknięty — zapamiętane (tylko świadome kliknięcia, nie start aplikacji).
  // wstążka (rail.js): panel obok dokumentu tylko przypięty pinezką — inaczej kładzie się na marginesie.
  // Na tablecie (769–1023 px, np. iPad pionowo 820 px) nie ma wolnego marginesu przy kartce, więc
  // przypięcie pinezką działa już od 769 px, a panel „Znajdź i zamień” staje obok dokumentu sam,
  // żeby podświetlone trafienia w tekście nie były zasłonięte (AUDYT-MOBILE #12).
  const railPinned = () => { try { return localStorage.getItem("dwb-rail-pin-v1") === "1"; } catch (_) { return false; } };
  function isDocked() {
    if (!document.body.classList.contains("rb-on")) return dockMq.matches;
    if (!tabletDockMq.matches) return false;
    if (railPinned()) return true;
    return !dockMq.matches && isSidebarOpen() && !!document.getElementById("panel-search")?.classList.contains("rb-active");
  }
  function syncDock() {
    const docked = isDocked();
    rootEl.classList.toggle("sidebar-docked", docked);
    if (!sidebarNode) return;
    if (!docked) { rootEl.style.removeProperty("--dock-top"); return; }
    rootEl.style.setProperty("--sidebar-w", `${Math.round(sidebarNode.getBoundingClientRect().width) || 320}px`);
    if (mainNode) {
      const top = Math.round(mainNode.getBoundingClientRect().top + (window.scrollY || 0));
      rootEl.style.setProperty("--dock-top", `${top}px`);
    }
  }
  function dockedInitialOpen() {
    if (!isDocked()) return false;
    try { return localStorage.getItem(DOCK_KEY) !== "0"; } catch (_) { return true; }
  }
  const origToggle = window.toggleSidebar;
  window.toggleSidebar = function toggleSidebarAndRemember(...args) {
    const r = origToggle.apply(this, args);
    if (isDocked()) { try { localStorage.setItem(DOCK_KEY, isSidebarOpen() ? "1" : "0"); } catch (_) {} }
    return r;
  };
  let inDockChange = false;
  document.addEventListener("dwb:sidebar-before", () => { if (!inDockChange) syncDock(); });
  document.addEventListener("dwb:sidebar", (e) => {
    const open = !!/** @type {CustomEvent} */ (e).detail?.open;
    panelToggle?.setAttribute("aria-expanded", String(open));
    panelToggle?.classList.toggle("is-on", open);
    // Szerokość dokumentu zmienia się bez zmiany okna — przelicz dopasowanie po przejściu.
    if (isDocked()) setTimeout(() => { if (typeof onViewportChange === "function") onViewportChange(); }, 320);
  });
  document.getElementById("sidebarCloseBtn")?.addEventListener("click", () => {
    if (isSidebarOpen()) window.toggleSidebar();
    panelToggle?.focus();
  });
  const onDockChange = () => {
    inDockChange = true;
    try {
      syncDock();
      if (!isDocked() && isSidebarOpen()) setSidebarOpen(false);
    } finally {
      inDockChange = false;
    }
  };
  dockMq.addEventListener("change", onDockChange);
  tabletDockMq.addEventListener("change", onDockChange);
  window.addEventListener("resize", () => syncDock(), { passive: true });
  if (typeof ResizeObserver === "function" && heroEl) new ResizeObserver(() => syncDock()).observe(heroEl);

  // ── „Znajdź ustawienie…” ───────────────────────────────────────────────────
  // Filtruje sekcje panelu po tekście (tytuł, etykiety pól, przyciski, opisy). Pasujące
  // rozwija, resztę chowa; po wyczyszczeniu przywraca poprzedni stan otwarcia.
  const finder = /** @type {HTMLInputElement | null} */ (document.getElementById("sidebarFinder"));
  const finderClear = document.getElementById("sidebarFinderClear");
  const finderEmpty = document.getElementById("sidebarFinderEmpty");
  const normTxt = (x) => String(x || "").toLowerCase().normalize("NFD").replace(/[̀-ͯ]/g, "").replace(/ł/g, "l");
  let finderSnapshot = null; // Map<details, open> sprzed szukania
  function sectionText(det) {
    if (det._dwbFindText) return det._dwbFindText;
    const parts = [det.textContent, det.dataset.find || ""]; // data-find: dawna nazwa panelu
    det.querySelectorAll("[placeholder],[aria-label]").forEach((el) => {
      parts.push(el.getAttribute("placeholder") || "", el.getAttribute("aria-label") || "");
    });
    det._dwbFindText = normTxt(parts.join(" "));
    return det._dwbFindText;
  }
  function runFinder() {
    if (!finder || !sidebarNode) return;
    const q = normTxt(finder.value.trim());
    const panels = Array.from(sidebarNode.querySelectorAll("details.panel"));
    if (finderClear) finderClear.hidden = !q;
    sidebarNode.querySelectorAll(".finder-hit").forEach((el) => el.classList.remove("finder-hit"));
    if (!q) {
      panels.forEach((d) => { /** @type {HTMLElement} */ (d).hidden = false; });
      /** @type {NodeListOf<HTMLElement>} */ (sidebarNode.querySelectorAll(".sidebar-group")).forEach((g) => { g.hidden = false; });
      if (finderSnapshot) { finderSnapshot.forEach((open, d) => { d.open = open; }); finderSnapshot = null; }
      if (finderEmpty) finderEmpty.hidden = true;
      return;
    }
    if (!finderSnapshot) finderSnapshot = new Map(panels.map((d) => [d, /** @type {HTMLDetailsElement} */ (d).open]));
    const words = q.split(/\s+/).filter(Boolean);
    let any = 0;
    panels.forEach((d) => {
      const hit = words.every((w) => sectionText(d).includes(w));
      /** @type {HTMLElement} */ (d).hidden = !hit;
      if (!hit) return;
      any++;
      /** @type {HTMLDetailsElement} */ (d).open = true;
      d.querySelectorAll("label, button, .hint").forEach((el) => {
        if (words.every((w) => normTxt(`${el.textContent} ${el.getAttribute("aria-label") || ""}`).includes(w))) el.classList.add("finder-hit");
      });
    });
    /** @type {NodeListOf<HTMLElement>} */ (sidebarNode.querySelectorAll(".sidebar-group")).forEach((g) => {
      g.hidden = !g.querySelector("details.panel:not([hidden])");
    });
    if (finderEmpty) finderEmpty.hidden = any > 0;
  }
  if (finder) {
    finder.addEventListener("input", runFinder);
    finder.addEventListener("keydown", (e) => {
      if (e.key === "Escape" && finder.value) { e.preventDefault(); e.stopPropagation(); finder.value = ""; runFinder(); }
      if (e.key === "Enter") {
        e.preventDefault();
        const hit = sidebarNode.querySelector(".finder-hit") || sidebarNode.querySelector("details.panel:not([hidden]) summary");
        if (!hit) return;
        hit.scrollIntoView({ block: "center" });
        const f = hit.matches("label") ? hit.querySelector("input,select,textarea,button") : hit;
        if (f) /** @type {HTMLElement} */ (f).focus();
      }
    });
  }
  finderClear?.addEventListener("click", () => { finder.value = ""; runFinder(); finder.focus(); });

  // ── skróty sekcji (z nagłówków dokumentu) ──────────────────────────────────
  let sectionItems = []; // [{ el, chip }]
  function stripEnabled() {
    try { return localStorage.getItem(SECTION_STRIP_KEY) !== "0"; } catch (_) { return true; }
  }
  function setStripEnabled(on, opts = {}) {
    try { localStorage.setItem(SECTION_STRIP_KEY, on ? "1" : "0"); } catch (_) {}
    if (stripOpt) stripOpt.checked = on;
    renderSectionChips();
    if (!on && opts.announce) toast(t("sectionStripHidden"), "info");
  }
  function pickSectionHeadings(headings) {
    // tylko prawdziwe nagłówki (styl z pliku / znacznik) — zgadywane akapity to szum
    const list = (headings || []).filter((h) => h.el && h.label && h.source !== "guess");
    if (!list.length) return [];
    // Poziom najwyższy w dokumencie; jeśli sekcji jest mało — dołóż jeden poziom niżej.
    const top = Math.min(...list.map((h) => h.level || 2));
    let picked = list.filter((h) => (h.level || 2) === top);
    if (picked.length < 3) picked = list.filter((h) => (h.level || 2) <= top + 1);
    return picked.slice(0, SECTION_CHIPS_MAX);
  }
  function renderSectionChips() {
    if (!stripEl || !chipsEl) return;
    const picked = originalFileBytes && stripEnabled() ? pickSectionHeadings(documentStructure?.headings) : [];
    sectionItems = [];
    // Jedna sekcja to żadna nawigacja — pasek pokazujemy od dwóch.
    stripEl.hidden = picked.length < 2;
    if (stripEl.hidden) { chipsEl.replaceChildren(); syncDocViewportHeight(); return; }
    chipsEl.replaceChildren(...picked.map((h) => {
      const chip = document.createElement("button");
      chip.type = "button";
      chip.className = "section-chip";
      const label = h.label.replace(/\s+/g, " ").trim();
      chip.textContent = label.length > 42 ? `${label.slice(0, 41)}…` : label;
      if (label.length > 42) chip.setAttribute("aria-label", label);
      chip.addEventListener("click", () => scrollDocTo(h.el));
      sectionItems.push({ el: h.el, chip });
      return chip;
    }));
    attachOverflowFade(chipsEl);
    syncCurrentSection();
    syncDocViewportHeight();
  }
  // Skok do sekcji. Płynne przewijanie bywa przerwane albo „przestrzelone”, gdy w trakcie zmienia
  // się układ (dociągnięte czcionki, odstępy stron) — na wolnym urządzeniu sekcja lądowała setki px
  // niżej. Po animacji sprawdzamy i dociągamy bez animacji (chyba że użytkownik sam przewija).
  let jumpToken = 0;
  ["wheel", "touchstart", "keydown", "pointerdown"].forEach((type) => docViewportEl?.addEventListener(type, () => { jumpToken++; }, { passive: true }));
  function scrollDocTo(el) {
    if (!docViewportEl || !el) return;
    // pod pasek, który na telefonie leży nad dokumentem (dwbDocTopInset)
    const offset = () => el.getBoundingClientRect().top - docViewportEl.getBoundingClientRect().top - (window.dwbDocTopInset?.() || 0) - 12;
    const smooth = !matchMedia("(prefers-reduced-motion: reduce)").matches;
    docViewportEl.scrollTo({ top: Math.max(0, docViewportEl.scrollTop + offset()), behavior: smooth ? "smooth" : "auto" });
    if (!smooth) return;
    const token = ++jumpToken;
    const settle = () => {
      if (token !== jumpToken || !el.isConnected) return;
      const d = offset();
      if (Math.abs(d) > 24) docViewportEl.scrollTo({ top: Math.max(0, docViewportEl.scrollTop + d), behavior: "auto" });
    };
    setTimeout(settle, 900);
    setTimeout(settle, 1800);
  }
  let currentChip = null;
  function syncCurrentSection() {
    if (!sectionItems.length || !docViewportEl) return;
    const limit = docViewportEl.getBoundingClientRect().top + (window.dwbDocTopInset?.() || 0) + 90;
    let cur = sectionItems[0];
    for (const it of sectionItems) {
      if (it.el.getBoundingClientRect().top <= limit) cur = it; else break;
    }
    if (cur.chip === currentChip) return;
    currentChip?.classList.remove("is-current");
    currentChip?.removeAttribute("aria-current");
    currentChip = cur.chip;
    currentChip.classList.add("is-current");
    currentChip.setAttribute("aria-current", "true");
    if (document.body.classList.contains("tb-tucked")) syncPeek();
    // widoczny w rzędzie, ale bez scrollIntoView (ruszałby też stronę)
    const c = currentChip;
    const left = c.offsetLeft - chipsEl.offsetLeft;
    if (left < chipsEl.scrollLeft + 24 || left + c.offsetWidth > chipsEl.scrollLeft + chipsEl.clientWidth - 24) {
      chipsEl.scrollTo({ left: Math.max(0, left - 32), behavior: dwbScrollBehavior() });
    }
  }
  stripHideBtn?.addEventListener("click", () => setStripEnabled(false, { announce: true }));
  if (stripOpt) {
    stripOpt.checked = stripEnabled();
    stripOpt.addEventListener("change", () => setStripEnabled(stripOpt.checked));
  }

  // Każdy render dokumentu kończy się zdarzeniem dwb:structure — tu odświeżamy nagłówek i skróty sekcji.
  document.addEventListener("dwb:structure", () => {
    renderSectionChips();
    syncFile();
    syncToolbarFloat();
    if (typeof refreshReviewCounts === "function") refreshReviewCounts();
  });
  document.addEventListener("dwb:doc-cleared", () => {
    manualExpandAt = null;
    if (!originalFileBytes) setHeroCollapsed(false);
    renderSectionChips();
    syncFile();
    syncToolbarFloat();
    syncPanelCounts();
  });

  // ── telefon: nagłówek zwija się przy przewijaniu dokumentu ─────────────────
  // Zwija się po zjechaniu w dół. Rozwija się TYLKO świadomie (jak w Sheet Workbench,
  // decyzja Mateusza 2026-09-24 / tu 2026-09-28): tapnięcie uchwytu albo pociągnięcie
  // palcem DALEJ w dół na samej górze dokumentu („na siłę”, jak pull-to-refresh).
  // Samo dojechanie do góry nie rozwija — dawniej rozwijało się przy każdym powrocie.
  let heroCollapsed = false;
  let manualExpandAt = null; // scrollTop, przy którym ktoś rozwinął ręcznie
  function setHeroCollapsed(on) {
    if (heroCollapsed === on) return;
    heroCollapsed = on;
    document.body.classList.toggle("hero-collapsed", on);
    heroGrip?.setAttribute("aria-expanded", String(!on));
    syncDocViewportHeight(true);
  }
  let scrollQueued = false;
  docViewportEl?.addEventListener("scroll", () => {
    if (scrollQueued) return;
    scrollQueued = true;
    requestAnimationFrame(() => {
      scrollQueued = false;
      syncCurrentSection();
      if (!narrowMq.matches || !originalFileBytes) return;
      const y = docViewportEl.scrollTop;
      if (manualExpandAt != null) {
        if (Math.abs(y - manualExpandAt) < 80) return;
        manualExpandAt = null;
      }
      // Krótki 1-stronicowy dokument: zwinięcie nagłówka (+ paska kart) zjadłoby cały zapas
      // przewijania, przez co na iOS #docViewport tracił przewijanie z uciętą górą treści.
      const collapseGain = (/** @type {HTMLElement | null} */ (document.querySelector(".hero"))?.offsetHeight || 0)
        + (document.getElementById("docTabs")?.offsetHeight || 0);
      const maxScroll = docViewportEl.scrollHeight - docViewportEl.clientHeight;
      if (!heroCollapsed && y > 48 && maxScroll > collapseGain + 80) setHeroCollapsed(true);
    });
  }, { passive: true });

  // „Pociągnij, żeby rozwinąć” (port z Sheet): punkt odniesienia = gdzie był palec, gdy
  // dokument dotarł do góry — więc jeden ruch „z dołu do góry i jeszcze trochę” też działa,
  // ale samo dojechanie (ani rozpęd po puszczeniu) nie. Nasłuchy pasywne, bez
  // preventDefault: ingerencja w przewijanie w trakcie gestu zrywa go na iOS.
  // Uchwyt rośnie razem z pociągnięciem, żeby było widać, że gest „łapie”.
  const HERO_AT_TOP = 6;
  const HERO_PULL_TO_EXPAND = 72;   // px palcem PONAD górę dokumentu
  const HERO_WHEEL_TO_EXPAND = 160; // to samo kółkiem/gładzikiem (wąskie okno na komputerze)
  function setHeroPull(p) {
    if (!heroGrip) return;
    heroGrip.classList.toggle("pulling", p > 0);
    heroGrip.style.setProperty("--pull", p > 0 ? p.toFixed(3) : "0");
  }
  function expandByGesture() {
    setHeroPull(0);
    setHeroCollapsed(false);
    manualExpandAt = docViewportEl?.scrollTop || 0; // nie zwijaj od razu przy drobnym ruchu
  }
  if (docViewportEl) {
    let anchorY = null;
    let fired = false;
    const reset = () => { anchorY = null; fired = false; setHeroPull(0); };
    docViewportEl.addEventListener("touchstart", (e) => {
      reset();
      if (e.touches.length === 1 && docViewportEl.scrollTop <= HERO_AT_TOP) anchorY = e.touches[0].clientY;
    }, { passive: true });
    docViewportEl.addEventListener("touchmove", (e) => {
      if (fired || e.touches.length !== 1 || !heroCollapsed || !narrowMq.matches) return; // 2 palce = pinch
      const y = e.touches[0].clientY;
      if (docViewportEl.scrollTop > HERO_AT_TOP) { anchorY = null; setHeroPull(0); return; }
      if (anchorY == null || y < anchorY) anchorY = y; // palec w górę = nowy punkt odniesienia
      const pull = y - anchorY;
      setHeroPull(Math.min(1, pull / HERO_PULL_TO_EXPAND));
      if (pull >= HERO_PULL_TO_EXPAND) { fired = true; expandByGesture(); }
    }, { passive: true });
    docViewportEl.addEventListener("touchend", reset, { passive: true });
    docViewportEl.addEventListener("touchcancel", reset, { passive: true });
    let wheelPull = 0;
    let wheelTimer = null;
    docViewportEl.addEventListener("wheel", (e) => {
      if (!heroCollapsed || !narrowMq.matches) return;
      if (docViewportEl.scrollTop > HERO_AT_TOP || e.deltaY >= 0) { wheelPull = 0; return; }
      wheelPull += -e.deltaY * (e.deltaMode === 1 ? 16 : 1);
      clearTimeout(wheelTimer);
      wheelTimer = setTimeout(() => { wheelPull = 0; }, 300);
      if (wheelPull >= HERO_WHEEL_TO_EXPAND) { wheelPull = 0; expandByGesture(); }
    }, { passive: true });
  }
  heroGrip?.addEventListener("click", () => {
    const expand = heroCollapsed;
    setHeroCollapsed(!expand);
    manualExpandAt = expand ? docViewportEl?.scrollTop || 0 : null;
  });
  narrowMq.addEventListener("change", () => { if (!narrowMq.matches) setHeroCollapsed(false); });

  // ── telefon: pasek nad dokumentem chowa się przy przewijaniu (jak Safari / Word na iPhonie) ──
  // Pasek LEŻY NAD dokumentem (body.tb-float: position absolute), a dokument ma u góry odstęp
  // równy jego wysokości (--tb-h). Schowanie to sam transform — układ się nie zmienia, więc
  // tekst nie skacze (zmiana wysokości obszaru przesuwałaby treść o wysokość paska) i ruch
  // idzie na kompozytorze. Liczy się tylko przewijanie PALCEM albo kółkiem: skoki programu
  // (trafienia szukania, sekcje, kursor nad klawiaturą) zostawiają pasek w spokoju.
  // Pokazuje się: ruch w górę ≥ TB_SHOW_UP, dojechanie pod sam pasek, pigułka, fokus w pasku
  // (Tab, Ctrl/⌘+F) i zaznaczenie tekstu w Edycji (do formatowania trzeba paska).
  // Wyspa u dołu (body.tb-float): 1. rząd paska (szukanie, ↑ ↓, narzędzia, skupienie) i wskaźniki
  // z paska stanu PRZENOSZĄ SIĘ do #docIsland (te same elementy i id — moduły ich nie gubią),
  // szeroko wracają na swoje miejsca. Pasek stanu na telefonie znika. Wyspa chowa się razem
  // z paskiem i przy pisaniu w dokumencie z klawiaturą (zostaje, gdy fokus jest w szukaniu).
  const toolbarEl = document.getElementById("docToolbar");
  const islandEl = document.getElementById("docIsland");
  const islandMainEl = document.getElementById("docIslandMain");
  const islandStatusEl = document.getElementById("docIslandStatus");
  const searchRowEl = toolbarEl?.querySelector(":scope > .doc-toolbar-row:not(.doc-toolbar-row-2)");
  const islandMoves = [
    [searchRowEl, islandMainEl],
    [statusDirtyEl, islandStatusEl],
    [document.getElementById("statusTrack"), islandStatusEl],
  ].filter(([el, to]) => el && to).map(([el, to]) => ({ el, to, mark: document.createComment("dwb-island") }));
  const ISLAND_GAP = 10; // odstęp wyspy od dołu obszaru dokumentu (CSS: bottom)
  let islandH = 0;
  const peekBtn = document.getElementById("tbPeek");
  const peekTextEl = document.getElementById("tbPeekText");
  const TB_TUCK_DOWN = 32;
  const TB_SHOW_UP = 48;
  const TB_PEEK_COVER = 44; // tyle zasłania pigułka (6 px odstępu + 32 px + zapas)
  let tbFloat = false;
  let tbTucked = false;
  let tbH = 0;
  let tbTouching = false;
  let tbUserUntil = 0;
  let tbLastY = 0;
  let tbTravel = 0;
  let tbPinching = false;
  let tbZoomUntil = 0;
  function setTbCover() {
    docPanelEl?.style.setProperty("--tb-cover", `${tbFloat ? (tbTucked ? TB_PEEK_COVER : tbH) : 0}px`);
  }
  // ile px u góry obszaru dokumentu zasłania pasek / pigułka / pływający rząd wstążki — dla kodu, który sam liczy przewinięcie
  window.dwbDocTopInset = () => {
    if (tbFloat) return tbTucked ? TB_PEEK_COVER : tbH;
    const b = document.body;
    if (b.classList.contains("rb-on") && b.classList.contains("rb-show-auto") && !b.classList.contains("rb-tucked") && !b.classList.contains("rb-reading") && b.classList.contains("has-document") && !document.documentElement.classList.contains("focus-mode")) {
      const r2 = /** @type {HTMLElement | null} */ (document.querySelector(".rb-r2"));
      if (r2 && getComputedStyle(r2).position === "absolute") return Math.max(0, r2.offsetHeight - 8);
    }
    return 0;
  };
  // …i u dołu wyspa (0, gdy schowana: przewinięcie, pisanie z klawiaturą)
  function islandShown() {
    if (!tbFloat || tbTucked || !islandEl || document.body.classList.contains("ph-no-island")) return false;
    return !document.body.classList.contains("kb-open") || islandEl.contains(document.activeElement);
  }
  window.dwbDocBottomInset = () => (islandShown() ? islandH + ISLAND_GAP : 0);
  function measureIsland() {
    const h = tbFloat && islandEl ? islandEl.offsetHeight : 0;
    if (h === islandH) return;
    islandH = h;
    docPanelEl?.style.setProperty("--island-h", `${h}px`);
  }
  function placeIsland(on) {
    for (const m of islandMoves) {
      if (on && m.el.parentNode !== m.to) { m.el.before(m.mark); m.to.append(m.el); }
      else if (!on && m.mark.parentNode) { m.mark.replaceWith(m.el); }
    }
    if (islandEl) islandEl.hidden = !on;
    syncIslandQuery();
  }
  function syncIslandQuery() {
    islandEl?.classList.toggle("has-query", !!searchQueryEl?.value.trim());
    fitIslandQuery();
  }
  // Fraza ma mieć co najmniej 60 px: gdy brakuje miejsca (320 px, długi licznik, widoczne Zapisz), chowa się klucz i lupa.
  function fitIslandQuery() {
    if (!islandEl || !searchQueryEl) return;
    islandEl.classList.remove("is-tight");
    if (!islandEl.classList.contains("has-query") || !searchQueryEl.offsetWidth) return;
    islandEl.classList.toggle("is-tight", searchQueryEl.clientWidth - 20 < 60); // 20 px: krzyżyk w polu
  }
  searchQueryEl?.addEventListener("input", syncIslandQuery);
  window.addEventListener("resize", fitIslandQuery);
  if (searchPosEl) new MutationObserver(fitIslandQuery).observe(searchPosEl, { childList: true, characterData: true, subtree: true });
  { const save = document.getElementById("phIslandSave"); if (save) new MutationObserver(fitIslandQuery).observe(save, { attributes: true, attributeFilter: ["class"] }); }
  // strzałki trafień nie zabierają fokusu z pola: klawiatura i rozwinięte pole zostają (dotyk)
  for (const id of ["frPrevBtn", "frNextBtn"]) document.getElementById(id)?.addEventListener("mousedown", (e) => { if (tbFloat) e.preventDefault(); });
  function measureToolbar() {
    const h = tbFloat && toolbarEl ? toolbarEl.offsetHeight : 0;
    if (h === tbH) return;
    const old = tbH;
    tbH = h;
    docPanelEl?.style.setProperty("--tb-h", `${h}px`);
    setTbCover();
    // pasek urósł / zmalał (Edycja dokłada rząd, skróty sekcji) — treść zostaje w tym samym miejscu
    if (old && h && docViewportEl && docViewportEl.scrollTop > 0) docViewportEl.scrollTop += h - old;
  }
  function syncPeek() {
    if (!peekTextEl) return;
    const label = currentChip?.getAttribute("aria-label") || currentChip?.textContent || currentFileName || "";
    if (peekTextEl.textContent !== label) peekTextEl.textContent = label;
  }
  function setToolbarTucked(on) {
    if (on === tbTucked) return;
    tbTucked = on;
    document.body.classList.toggle("tb-tucked", on);
    if (peekBtn) peekBtn.hidden = !on;
    if (on) syncPeek();
    setTbCover();
  }
  function syncToolbarFloat() {
    const on = narrowMq.matches && !!originalFileBytes;
    if (on === tbFloat) { if (on) measureToolbar(); return; }
    tbFloat = on;
    if (!on) setToolbarTucked(false);
    document.body.classList.toggle("tb-float", on);
    placeIsland(on);
    tbH = 0;
    islandH = 0;
    if (!on) { docPanelEl?.style.removeProperty("--tb-h"); docPanelEl?.style.removeProperty("--island-h"); }
    measureToolbar();
    measureIsland();
    setTbCover();
    tbLastY = docViewportEl?.scrollTop || 0;
    syncDocViewportHeight(); // pasek stanu znika / wraca
  }
  function canTuck() {
    if (!toolbarEl) return false;
    // pisze w szukaniu / wybiera krój — sam kliknięty przycisk (Edycja, B) nie trzyma paska
    const a = document.activeElement;
    const inBars = (el) => toolbarEl.contains(el) || !!islandEl?.contains(el);
    if (a && inBars(a) && a.matches("input, select, textarea, [contenteditable]")) return false;
    // otwarte menu z paska (Wstaw, lista…)
    return !toolbarEl.querySelector('[aria-expanded="true"]') && !islandEl?.querySelector('[aria-expanded="true"]');
  }
  function revealToolbar() { tbTravel = 0; setToolbarTucked(false); }
  if (docViewportEl && toolbarEl) {
    const userFor = (ms) => { tbUserUntil = Math.max(tbUserUntil, performance.now() + ms); };
    // powiększanie (dwa palce, Ctrl+kółko / gładzik, −/+) samo przesuwa przewinięcie, żeby
    // akapit został na miejscu — to nie jest przewijanie, pasek ma stać
    const zoomFor = (ms) => { tbZoomUntil = Math.max(tbZoomUntil, performance.now() + ms); tbTravel = 0; };
    docViewportEl.addEventListener("touchstart", (e) => {
      if (e.touches.length > 1) { tbPinching = true; tbTouching = false; zoomFor(600); } else if (!tbPinching) tbTouching = true;
    }, { passive: true });
    const endTouch = (e) => {
      if (e.touches.length) return;
      if (tbPinching) { tbPinching = false; tbTouching = false; zoomFor(600); return; }
      tbTouching = false;
      userFor(250);
    };
    docViewportEl.addEventListener("touchend", endTouch, { passive: true });
    docViewportEl.addEventListener("touchcancel", endTouch, { passive: true });
    docViewportEl.addEventListener("wheel", (e) => { if (e.ctrlKey) zoomFor(450); else userFor(250); }, { passive: true });
    docCanvasEl?.addEventListener("dwb-zoom", () => zoomFor(450));
    let queued = false;
    docViewportEl.addEventListener("scroll", () => {
      if (queued || !tbFloat) return;
      queued = true;
      requestAnimationFrame(() => {
        queued = false;
        const y = docViewportEl.scrollTop;
        const dy = y - tbLastY;
        tbLastY = y;
        // pod samym paskiem: schowany zostawiłby pusty pas nad tekstem (bez paska sekcji: na górze)
        if (y <= Math.max(tbH, 8)) { revealToolbar(); return; }
        // sprężynowanie na dole (iOS) wraca w górę — to nie jest „chcę pasek”
        if (y >= docViewportEl.scrollHeight - docViewportEl.clientHeight - 2) { tbTravel = 0; return; }
        if (tbPinching || performance.now() < tbZoomUntil) { tbTravel = 0; return; }
        const user = tbTouching || performance.now() < tbUserUntil;
        if (!user) { tbTravel = 0; return; }
        if (!tbTouching) userFor(140); // rozpęd po puszczeniu palca to dalej ruch użytkownika
        if (dy === 0) return;
        if ((dy > 0) !== (tbTravel > 0)) tbTravel = 0;
        tbTravel += dy;
        if (!tbTucked && tbTravel > TB_TUCK_DOWN && canTuck()) { tbTravel = 0; setToolbarTucked(true); }
        else if (tbTucked && tbTravel < -TB_SHOW_UP) revealToolbar();
      });
    }, { passive: true });
    peekBtn?.addEventListener("click", revealToolbar);
    toolbarEl.addEventListener("focusin", revealToolbar);
    islandEl?.addEventListener("focusin", revealToolbar);
    document.addEventListener("selectionchange", () => {
      if (!tbTucked || readOnlyMode) return;
      const sel = window.getSelection?.();
      if (!sel || sel.isCollapsed || !sel.rangeCount) return;
      if (docCanvasEl?.contains(sel.getRangeAt(0).commonAncestorContainer)) revealToolbar();
    });
    // pomiar w następnej klatce: zmiana odstępu w samym wywołaniu obserwatora budziła inne
    // obserwatory obszaru w tej samej klatce (Safari: „ResizeObserver loop…”)
    let measureQueued = false;
    const tbRo = typeof ResizeObserver === "function" && new ResizeObserver(() => {
      if (!tbFloat || measureQueued) return;
      measureQueued = true;
      requestAnimationFrame(() => { measureQueued = false; measureToolbar(); measureIsland(); });
    });
    if (typeof ResizeObserver === "function") { tbRo.observe(toolbarEl); if (islandEl) tbRo.observe(islandEl); }
    narrowMq.addEventListener("change", syncToolbarFloat);
  }
  syncToolbarFloat();

  // ── upuszczenie pliku w dowolnym miejscu okna ──────────────────────────────
  let dragDepth = 0;
  const hasFiles = (e) => Array.from(e.dataTransfer?.types || []).includes("Files");
  window.addEventListener("dragenter", (e) => {
    if (!hasFiles(e)) return;
    dragDepth++;
    document.body.classList.add("drag-active");
  });
  window.addEventListener("dragleave", () => {
    dragDepth = Math.max(0, dragDepth - 1);
    if (!dragDepth) document.body.classList.remove("drag-active");
  });
  window.addEventListener("dragover", (e) => { if (hasFiles(e)) e.preventDefault(); });
  window.addEventListener("drop", (e) => {
    dragDepth = 0;
    document.body.classList.remove("drag-active");
    if (e.defaultPrevented || !hasFiles(e)) return; // pole w panelu obsłużyło już upuszczenie
    e.preventDefault();
    const files = Array.from(e.dataTransfer.files || []);
    const file = files[0];
    if (!file) return;
    const handle = droppedFileHandle(e); // synchronicznie, zanim zdarzenie się skończy
    // Karty dokumentów (open-docs.js): bieżący dokument zostaje w swojej karcie, więc bez
    // pytania „odrzucić zmiany?”; upuszczone kilka plików — każdy w swojej karcie (jak w polu panelu)
    if (typeof openDocumentFiles === "function") {
      (async () => {
        const h = files.length === 1 ? await handle : null;
        openDocumentFiles(files.map((f, i) => ({ file: f, handle: i === 0 && h?.kind === "file" ? h : undefined })));
      })();
      return;
    }
    (async () => {
      if (hasUnsavedChanges) {
        const answer = await askSaveChanges(currentFileName);
        if (!answer) return;
        if (answer === "save") { await saveDocument(); if (hasUnsavedChanges) return; }
      }
      ingestDroppedFile(file, handle);
    })();
  });

  // ── pusty start ────────────────────────────────────────────────────────────
  document.getElementById("emptyOpenBtn")?.addEventListener("click", () => openFilePicker());
  document.getElementById("emptySampleBtn")?.addEventListener("click", () => loadSampleDocument("przewodnik"));

  // ── sekcje panelu: treść wsuwa się przy rozwinięciu (opacity + transform, bez animowania
  // wysokości — to przeliczałoby układ panelu co klatkę) ───────────────────────
  sidebarNode?.querySelectorAll("details.panel").forEach((/** @type {HTMLDetailsElement} */ d) => {
    d.addEventListener("toggle", () => {
      if (!d.open || !rootEl.classList.contains("frame-ready")) return; // start apki — bez ruchu
      d.classList.remove("is-revealing");
      void d.offsetWidth; // szybkie zamknij/otwórz — animacja od nowa
      d.classList.add("is-revealing");
    });
    d.addEventListener("animationend", (e) => {
      if (/** @type {Node} */ (e.target).parentElement === d) d.classList.remove("is-revealing");
    });
  });

  function onLanguageChange() {
    sidebarNode?.querySelectorAll("details.panel").forEach((/** @type {HTMLDetailsElement & { _dwbFindText?: string | null }} */ d) => { d._dwbFindText = null; });
    placeModePill(false);
    syncFile();
    syncZoomNow();
    syncPanelCounts();
    syncStatusLang();
    renderSectionChips();
  }

  // ── szeroki panel (≥ 860 px treści) → pasek w jednym ciągu (styles/app.css) ────────
  // Zamiast @container: zapytanie kontenerowe na przodku dokumentu wymuszało układ całego
  // panelu przy każdym getComputedStyle akapitu. Pierwszy pomiar od razu (bez mignięcia
  // wąskiego paska), dalej ResizeObserver — ta sama szerokość treści, co w zapytaniu.
  const docPanelNode = document.querySelector(".doc-panel");
  if (docPanelNode) {
    const setWide = (w) => docPanelNode.classList.toggle("dwb-panel-wide", w >= 860);
    const cs = getComputedStyle(docPanelNode);
    setWide(docPanelNode.clientWidth - (parseFloat(cs.paddingLeft) || 0) - (parseFloat(cs.paddingRight) || 0));
    if (typeof ResizeObserver === "function") {
      new ResizeObserver((entries) => { const e = entries[entries.length - 1]; if (e) setWide(e.contentRect.width); }).observe(docPanelNode);
    } else {
      window.addEventListener("resize", () => setWide(docPanelNode.clientWidth));
    }
  }

  // ── start ──────────────────────────────────────────────────────────────────
  syncDock();
  syncModeSwitch();
  syncZoomNow();
  syncFile();

  return { syncFile, syncSave, syncPanelCounts, setMenuOpen, syncDock, isDocked, dockedInitialOpen, runFinder, renderSectionChips, setReadOnly, onLanguageChange, setHeroCollapsed, isHeroCollapsed: () => heroCollapsed };
})();
