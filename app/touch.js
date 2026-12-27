// @ts-check
// touch.js — dotyk i klawiatura ekranowa (paczka C, lekcje z Sheet Workbench).
//
// Wszystko za bramką (pointer: coarse): mysz i gładzik zachowują się jak dotąd.
//
// 1) Enter w polu szukania chowa klawiaturę — inaczej zasłania wynik, a do kolejnych
//    trafień są ↑ ↓ na pasku.
// 2) Kursor przy edycji dokumentu nie może zniknąć pod klawiaturą. Dokument przewija się
//    WEWNĄTRZ #docViewport (strona stoi), więc iOS nie zawsze sam go dosuwa.
//    GOTCHA (Sheet, 2026-09-19): getBoundingClientRect() jest liczone względem WIDOCZNEGO
//    obszaru (visual viewport) — widać 0 … visualViewport.height, a nie offsetTop … .
//    Część ruchów (animacja klawiatury) nie daje żadnego zdarzenia → sprawdzamy jeszcze
//    raz w kolejnych klatkach.

(() => {
  const coarse = matchMedia("(pointer: coarse)");
  const vv = window.visualViewport;
  const curVv = () => window.visualViewport || vv;
  const isPdfActive = () => document.body.classList.contains("is-pdf-view");

  // ── 0) Dotyk: ochrona przed natywnym zoomem Safari + zawsze łatwe wyjście ──
  // 1) Gdy Safari ma przybliżoną stronę (visualViewport.scale > 1.05): ustawiamy klasę
  //    html.dwb-browser-zoomed (app.css odblokowuje touch-action: manipulation, a pinch-zoom.js
  //    nie przechwytuje gestu 2 palców), pokazujemy przycisk „Oddal 100%” w rogu widocznego
  //    ekranu i automatycznie resetujemy skalę po wyjściu z pisania.
  // 2) Przy stuknięciu w edytowalny tekst (opcja #autoEditZoomOpt, domyślnie włączona):
  //    chwilowo blokujemy focus-zoom Safari w meta viewport (potem od razu przywracamy czyste
  //    meta viewport, bez trwałego maximum-scale=1), a w Widoku desktopowym (gdzie kartka A4
  //    ma 6–7 px) dodatkowo powiększamy dokument własnym zoomem i wracamy do dopasowania po „Gotowe”.
  const viewportMeta = document.querySelector('meta[name="viewport"]');
  const origViewportContent = viewportMeta?.getAttribute("content") || "width=device-width, initial-scale=1, viewport-fit=cover";
  let vpRestoreTimer = 0;

  function lockViewportScaleBriefly(ms = 500, force = false) {
    if (!coarse.matches || !viewportMeta) return;
    clearTimeout(vpRestoreTimer);
    if (force || !/maximum-scale/i.test(viewportMeta.getAttribute("content") || "")) {
      viewportMeta.setAttribute("content", `${origViewportContent}, maximum-scale=1`);
    }
    vpRestoreTimer = setTimeout(() => {
      vpRestoreTimer = 0;
      viewportMeta.setAttribute("content", origViewportContent);
      syncBrowserZoom();
    }, ms);
  }

  function resetBrowserZoom() {
    const v = curVv();
    if (!coarse.matches || !v || (v.scale || 1) <= 1.05) return;
    lockViewportScaleBriefly(90, true);
    setTimeout(() => {
      window.scrollTo(0, 0);
      syncBrowserZoom();
      syncKeyboard();
      syncDocViewportHeight(true);
      if (typeof dwbPhoneBar !== "undefined" && dwbPhoneBar?.place) dwbPhoneBar.place();
    }, 110);
    setTimeout(() => {
      syncBrowserZoom();
      syncKeyboard();
      if (typeof dwbPhoneBar !== "undefined" && dwbPhoneBar?.place) dwbPhoneBar.place();
    }, 320);
  }

  const zoomResetBtn = document.createElement("button");
  zoomResetBtn.type = "button";
  zoomResetBtn.className = "browser-zoom-reset";
  zoomResetBtn.hidden = true;
  let zoomResetHandledAt = 0;
  const triggerZoomReset = (e) => {
    if (e.cancelable) e.preventDefault();
    const now = Date.now();
    if (now - zoomResetHandledAt < 250) return;
    zoomResetHandledAt = now;
    resetBrowserZoom();
  };
  zoomResetBtn.addEventListener("mousedown", (e) => e.preventDefault());
  zoomResetBtn.addEventListener("touchend", triggerZoomReset, { passive: false });
  zoomResetBtn.addEventListener("click", triggerZoomReset);
  document.body.appendChild(zoomResetBtn);

  function syncBrowserZoom() {
    const v = curVv();
    const scale = v?.scale || 1;
    const zoomed = coarse.matches && scale > 1.05;
    document.documentElement.classList.toggle("dwb-browser-zoomed", zoomed);
    if (!zoomed) {
      if (!zoomResetBtn.hidden) zoomResetBtn.hidden = true;
      return;
    }
    const label = typeof t === "function" ? t("browserZoomReset") : "Oddal 100%";
    if (zoomResetBtn.textContent !== label) zoomResetBtn.textContent = label;
    if (zoomResetBtn.hidden) zoomResetBtn.hidden = false;
    const inv = 1 / scale;
    const rightEdge = (v.offsetLeft || 0) + (v.width || window.innerWidth) - 10 * inv;
    const topEdge = (v.offsetTop || 0) + 52 * inv;
    const btnW = zoomResetBtn.offsetWidth || 96;
    zoomResetBtn.style.left = `${Math.max(0, Math.round(rightEdge - btnW))}px`;
    zoomResetBtn.style.top = `${Math.max(0, Math.round(topEdge))}px`;
    zoomResetBtn.style.transform = `scale(${inv.toFixed(4)})`;
  }
  vv?.addEventListener("resize", syncBrowserZoom);
  vv?.addEventListener("scroll", syncBrowserZoom);
  document.addEventListener("dwb:lang", syncBrowserZoom);
  syncBrowserZoom();

  /** @type {{ mode: string } | null} */
  let autoEditRestore = null;
  let autoEditZoomSeq = -1;
  let editTap = null;

  function rangeAtPoint(x, y) {
    try {
      if (document.caretRangeFromPoint) return document.caretRangeFromPoint(x, y);
      const pos = document.caretPositionFromPoint?.(x, y);
      if (!pos) return null;
      const r = document.createRange();
      r.setStart(pos.offsetNode, pos.offset);
      r.collapse(true);
      return r;
    } catch (_) { return null; }
  }

  function effectiveFontSizeAt(p, range, fallbackEl) {
    let el = null;
    if (range?.startContainer) {
      const n = range.startContainer;
      const cand = n.nodeType === 1 ? /** @type {Element} */ (n) : n.parentElement;
      if (cand && p.contains(cand)) el = cand;
    }
    if (!el && fallbackEl && p.contains(fallbackEl)) el = fallbackEl;
    if (!el) {
      const sel = window.getSelection?.();
      if (sel?.rangeCount && p.contains(sel.anchorNode)) {
        const n = sel.anchorNode;
        const cand = n.nodeType === 1 ? /** @type {Element} */ (n) : n.parentElement;
        if (cand && p.contains(cand)) el = cand;
      }
    }
    if (!el || el === p) {
      const span = p.querySelector("span");
      if (span) el = span;
    }
    const fs = el ? parseFloat(getComputedStyle(el).fontSize) : 0;
    return fs > 0 ? fs : (parseFloat(getComputedStyle(p).fontSize) || 0);
  }

  function scrollViewportToCaret(fallbackEl) {
    if (!docViewportEl) return;
    const cr = caretRect() || fallbackEl?.getBoundingClientRect?.();
    if (!cr) return;
    const vpR = docViewportEl.getBoundingClientRect();
    const topInset = window.dwbDocTopInset?.() || 0;
    const usableH = Math.max(120, vpR.height - topInset);
    const targetY = vpR.top + topInset + Math.min(120, usableH * 0.28);
    docViewportEl.scrollTop = Math.max(0, docViewportEl.scrollTop + (cr.top - targetY));
    const maxX = Math.max(0, docViewportEl.scrollWidth - docViewportEl.clientWidth);
    if (maxX > 0) {
      const targetX = vpR.left + vpR.width * 0.35;
      const nextX = docViewportEl.scrollLeft + (cr.left - targetX);
      docViewportEl.scrollLeft = Math.max(0, Math.min(maxX, nextX));
    }
  }

  function ensureDesktopEditZoom(p, range, fallbackEl) {
    if (!coarse.matches || readOnlyMode || isPdfActive() || !p?.isConnected) return false;
    if (typeof autoEditZoomOn === "function" && !autoEditZoomOn()) return false;
    if (typeof shouldUseMobileReflow !== "function" || shouldUseMobileReflow()) return false;
    if (typeof getDocZoom !== "function" || typeof commitDocZoom !== "function") return false;
    const fs = effectiveFontSizeAt(p, range, fallbackEl);
    const curZoom = getDocZoom();
    if (!(fs > 0) || fs * curZoom >= 16) return false;
    const needZoom = Math.min(2.2, Math.ceil((16.5 / fs) * 20) / 20);
    if (needZoom <= curZoom + 0.01) return false;
    if (!autoEditRestore && typeof getPageFitMode === "function") {
      const mode = getPageFitMode();
      if (mode === "fit" || mode === "auto") autoEditRestore = { mode };
    }
    commitDocZoom(needZoom, { autoEdit: true });
    if (typeof getDocZoomManualSeq === "function") autoEditZoomSeq = getDocZoomManualSeq();
    return true;
  }

  function restoreAutoEditZoomIfNeeded() {
    if (!autoEditRestore) return;
    const saved = autoEditRestore;
    const seq = autoEditZoomSeq;
    autoEditRestore = null;
    autoEditZoomSeq = -1;
    if (isPdfActive() || (typeof shouldUseMobileReflow === "function" && shouldUseMobileReflow())) return;
    if (typeof getDocZoomManualSeq === "function" && getDocZoomManualSeq() !== seq) return;
    if (typeof restoreAutoEditFit === "function") restoreAutoEditFit(saved.mode);
    else if (typeof applyFitToWidth === "function") applyFitToWidth();
  }

  let focusLockTap = false;
  docViewportEl?.addEventListener("touchstart", (e) => {
    focusLockTap = false;
    if (!coarse.matches || readOnlyMode || isPdfActive() || e.touches.length !== 1) {
      editTap = null;
      return;
    }
    if (typeof autoEditZoomOn === "function" && !autoEditZoomOn()) {
      editTap = null;
      return;
    }
    const target = e.target instanceof Element ? e.target : null;
    if (!target || target.closest("button, a, input, textarea, select, img, svg, canvas, .dwb-math-island, [data-cm-kind='math'], [contenteditable='false'], .docx-locked-p")) {
      editTap = null;
      return;
    }
    // Chwilowo zablokuj auto-zoom Safari przy dotknięciu dowolnego miejsca na kartce w Edycji
    // (także obok tekstu / marginesu akapitu, gdzie doc-caret-nav stawia fokus w click).
    if (docCanvasEl?.contains(target)) {
      focusLockTap = true;
      lockViewportScaleBriefly(650);
    }
    const p = target.closest(".docx-editable-p");
    if (!p || !/** @type {HTMLElement} */ (p).isContentEditable) {
      editTap = null;
      return;
    }
    // Własny auto-zoom kartki tylko w Widoku desktopowym (kartka A4 ~0,47); w mobilnym tekst ma już normalną skalę
    if (typeof shouldUseMobileReflow === "function" && shouldUseMobileReflow()) {
      editTap = null;
      return;
    }
    const pt = e.touches[0];
    editTap = { x: pt.clientX, y: pt.clientY, t: Date.now(), moved: false, p: /** @type {HTMLElement} */ (p), el: target };
  }, { passive: true });

  docViewportEl?.addEventListener("touchmove", (e) => {
    if (!editTap) return;
    if (e.touches.length !== 1) { editTap = null; return; }
    const pt = e.touches[0];
    if (Math.hypot(pt.clientX - editTap.x, pt.clientY - editTap.y) >= 10) editTap.moved = true;
  }, { passive: true });

  docViewportEl?.addEventListener("touchcancel", () => { editTap = null; focusLockTap = false; }, { passive: true });

  docViewportEl?.addEventListener("touchend", (e) => {
    // Odśwież blokadę focus-zoomu Safari od momentu podniesienia palca (kiedy iOS odpala fokus),
    // także w Widoku mobilnym i po dłuższym przytrzymaniu palca (> 400 ms).
    if (focusLockTap && e.touches.length === 0 && !readOnlyMode && !isPdfActive() && (typeof autoEditZoomOn !== "function" || autoEditZoomOn())) {
      lockViewportScaleBriefly(500);
      setTimeout(syncBrowserZoom, 180);
      setTimeout(syncBrowserZoom, 450);
    }
    focusLockTap = false;
    if (!editTap) return;
    const tap = editTap;
    editTap = null;
    if (tap.moved || e.touches.length > 0 || Date.now() - tap.t >= 450) return;
    if (!coarse.matches || readOnlyMode || isPdfActive()) return;
    if (typeof autoEditZoomOn === "function" && !autoEditZoomOn()) return;
    if (typeof shouldUseMobileReflow === "function" && shouldUseMobileReflow()) return;
    if (!tap.p.isConnected || !tap.p.isContentEditable) return;
    const pt = e.changedTouches?.[0];
    const x = pt ? pt.clientX : tap.x;
    const y = pt ? pt.clientY : tap.y;
    if (Math.hypot(x - tap.x, y - tap.y) >= 10) return;
    const range = rangeAtPoint(x, y);
    const fs = effectiveFontSizeAt(tap.p, range, tap.el);
    if (!(fs > 0) || fs * getDocZoom() >= 16) return;
    const field = dwbFields.fieldAtPoint(tap.p, x, y); // przed powiększeniem — potem tekst jest gdzie indziej
    if (e.cancelable) e.preventDefault();
    lockViewportScaleBriefly(500);
    if (!ensureDesktopEditZoom(tap.p, range, tap.el)) return;
    const editRoot = tap.p.getAttribute("contenteditable") === "true"
      ? tap.p
      : /** @type {HTMLElement | null} */ (tap.p.closest(".docx-edit-root"));
    editRoot?.focus({ preventScroll: true });
    const sel = window.getSelection?.();
    if (sel) {
      const r = range && tap.p.contains(range.startContainer) ? range : (() => {
        const fb = document.createRange();
        fb.selectNodeContents(tap.p);
        fb.collapse(false);
        return fb;
      })();
      r.collapse(true);
      sel.removeAllRanges();
      sel.addRange(r);
    }
    if (field) dwbFields.pick(field); // „click” tu nie przyjdzie (preventDefault)
    scrollViewportToCaret(tap.p);
    queueDismissSync();
    checkSoon();
  }, { passive: false });

  document.getElementById("readMode")?.addEventListener("change", () => {
    if (readOnlyMode) restoreAutoEditZoomIfNeeded();
  });

  // ── 1) Enter w szukaniu → schowaj klawiaturę ──────────────────────────────
  searchQueryEl?.addEventListener("keydown", (e) => {
    if (e.key !== "Enter" || !coarse.matches || e.isComposing) return;
    // po tym, jak moduł Znajdź i zamień obsłuży Enter (ten sam event, później w kolejce)
    setTimeout(() => searchQueryEl.blur(), 0);
  });

  // ── 2) kursor nad klawiaturą ──────────────────────────────────────────────
  const MARGIN = 16;
  function caretRect() {
    const sel = window.getSelection?.();
    if (!sel || !sel.rangeCount) return null;
    const range = sel.getRangeAt(0);
    const node = range.startContainer.nodeType === 1 ? /** @type {Element} */ (range.startContainer) : range.startContainer.parentElement;
    if (!node || !docCanvasEl?.contains(node) || !node.closest(".docx-editable-p")) return null;
    const rects = range.getClientRects();
    const r = rects.length ? rects[rects.length - 1] : range.getBoundingClientRect();
    if (r && (r.height || r.width)) return r;
    return node.closest(".docx-editable-p").getBoundingClientRect();
  }
  function keepCaretVisible() {
    if (!coarse.matches || !docViewportEl || readOnlyMode) return;
    const r = caretRect();
    if (!r) return;
    const visibleBottom = vv ? vv.height : window.innerHeight;
    const vpRect = docViewportEl.getBoundingClientRect();
    const shortScreen = window.innerHeight <= 500;
    const margin = shortScreen ? 8 : MARGIN;
    // dolna granica = niższa z: dół okna dokumentu, górna krawędź klawiatury
    // pływające „Gotowe” w rogu nie może przykryć kursora
    // …ani pod wyspę u dołu (telefon, bez klawiatury — przy pisaniu wyspa się chowa)
    const dismissReserve = dismissShown() ? (shortScreen ? 32 : 52) : 0;
    const limit = Math.min(vpRect.bottom - (window.dwbDocBottomInset?.() || 0), visibleBottom) - margin - dismissReserve;
    // na telefonie pasek leży NAD dokumentem (app-frame.js) — kursor nie może wejść pod niego
    const topCover = window.dwbDocTopInset?.() || 0;
    const nudge = shortScreen ? 10 : 24;
    if (r.bottom > limit) {
      docViewportEl.scrollTop += r.bottom - limit + nudge;
    } else if (r.top < vpRect.top + topCover + margin) {
      docViewportEl.scrollTop -= vpRect.top + topCover + margin - r.top + nudge;
    }
  }
  // Kursor odtworzony po zmianie układu strony (rerenderKeepingEdits) nie przewija ani nie przybliża: widok zostaje tam,
  // gdzie był, aż do następnej litery albo dotknięcia.
  let placeKept = false;
  ["pointerdown", "keydown", "beforeinput"].forEach((type) => window.addEventListener(type, () => { placeKept = false; }, true));
  let queued = false;
  function queueCheck() {
    if (queued || placeKept) return;
    queued = true;
    requestAnimationFrame(() => {
      queued = false;
      keepCaretVisible();
    });
  }
  // animacja klawiatury trwa ~250–400 ms i nie zawsze daje resize — dopilnuj kilka razy
  function checkSoon() {
    queueCheck();
    setTimeout(queueCheck, 120);
    setTimeout(queueCheck, 400);
  }
  vv?.addEventListener("resize", checkSoon);
  document.addEventListener("focusin", (e) => {
    const p = docCaretParagraph(e.target);
    if (!p || placeKept) return;
    if (typeof autoEditZoomOn !== "function" || autoEditZoomOn()) lockViewportScaleBriefly(350);
    if (ensureDesktopEditZoom(p, null, null)) scrollViewportToCaret(p);
    setTimeout(syncBrowserZoom, 150);
    setTimeout(syncBrowserZoom, 400);
    checkSoon();
  });
  docCanvasEl?.addEventListener("input", queueCheck);
  document.addEventListener("selectionchange", () => { if (!readOnlyMode && docCaretParagraph(document.activeElement)) queueCheck(); });

  // ── 3) po zamknięciu klawiatury strona wraca na miejsce ────────────────────
  // iOS przy otwieraniu klawiatury przewija CAŁĄ stronę, żeby pokazać pole, i po jej
  // zamknięciu tak zostaje (odtworzone na symulatorze: nagłówek pod paskiem statusu,
  // pusty pas na dole). Z dokumentem układ mieści się w oknie — strona nie ma czego
  // przewijać, więc wracamy na górę.
  const EDITABLE = "input, textarea, select, [contenteditable='true']";
  function restorePageScroll() {
    if (!coarse.matches || !document.body.classList.contains("has-document")) return;
    if (document.activeElement?.matches?.(EDITABLE)) return; // klawiatura dalej potrzebna
    if ((window.scrollY || document.documentElement.scrollTop) > 0) window.scrollTo(0, 0);
  }
  document.addEventListener("focusout", () => setTimeout(restorePageScroll, 80));
  vv?.addEventListener("resize", () => {
    // klawiatura schowana = widoczny obszar (w skali układu) znów prawie tak wysoki jak okno
    const layoutH = vv.height * (vv.scale || 1);
    if (layoutH > window.innerHeight - 40) {
      setTimeout(() => {
        restorePageScroll();
        syncDocViewportHeight();
      }, 80);
    }
  });

  // ── 4) pisanie w dokumencie z otwartą klawiaturą ───────────────────────────
  // Odtworzone na symulatorze: iOS dosuwał kursor, przesuwając CAŁĄ stronę — nagłówek
  // i pasek (B/I/U, Zapisz) uciekały za ekran na cały czas pisania. Teraz: klasa
  // kb-open, obszar dokumentu = widoczna część ekranu (core.js syncDocViewportHeight),
  // strona wraca na górę, a kursor dosuwa przewijanie WEWNĄTRZ dokumentu. Nagłówek zwija
  // się do uchwytu (tap = rozwiń), skróty sekcji i pasek stanu chowają się na ten czas.
  let heroWasCollapsed = null;
  // też okienko nad dokumentem (komentarz, link…): pisanie w nim to dalej praca nad dokumentem —
  // układ stoi (dawniej przejście z tekstu do okienka komentarza pokazywało z powrotem skróty
  // sekcji i dokument zjeżdżał o ich wysokość; pole imienia przesuwało całą stronę)
  function editingInDoc() {
    return !!docCaretParagraph(document.activeElement) || !!document.activeElement?.closest?.(".compose-pop");
  }
  function syncKeyboard() {
    const v = curVv();
    if (!coarse.matches || !v) return;
    const minDrop = window.innerHeight <= 500 ? 90 : 120;
    // vv.height maleje też przy przybliżeniu całej strony (pinch-zoom Safari, vv.scale > 1) —
    // mnożymy przez vv.scale, żeby przybliżenie bez klawiatury nie udawało kb-open i nie ścinało
    // dokumentu do połowy ekranu (nagranie iPhone 2026-12-07).
    const layoutVvH = v.height * (v.scale || 1);
    const open = layoutVvH < window.innerHeight - minDrop && editingInDoc();
    const was = document.body.classList.contains("kb-open");
    if (open === was) {
      if (open) { syncDocViewportHeight(); checkSoon(); }
      else if (/** @type {HTMLElement | null} */ (docPanelEl)?.style.getPropertyValue("--doc-panel-height")) syncDocViewportHeight();
      return;
    }
    document.body.classList.toggle("kb-open", open);
    // górny pasek telefonu (phone-bar.js: ↶, tryb) zostaje przy klawiaturze — jak w makiecie v4
    if (open && document.body.classList.contains("ph-bar-on")) {
      heroWasCollapsed = null;
    } else if (open) {
      heroWasCollapsed = appFrame.isHeroCollapsed();
      appFrame.setHeroCollapsed(true);
    } else if (heroWasCollapsed === false) {
      appFrame.setHeroCollapsed(false);
    }
    syncDocViewportHeight(!open);
    if (!open && (v.scale || 1) > 1.05) resetBrowserZoom();
    requestAnimationFrame(() => {
      if (open && (window.scrollY || document.documentElement.scrollTop) > 0) window.scrollTo(0, 0);
      checkSoon();
    });
  }
  let kbRecheck1 = 0;
  let kbRecheck2 = 0;
  function scheduleKeyboardRecheck() {
    clearTimeout(kbRecheck1);
    clearTimeout(kbRecheck2);
    // Klawiatura iOS/SwiftKey potrafi schować się bez focusout, a vv.resize przychodzi tylko w połowie
    // animacji — dopilnuj po jej zakończeniu, żeby kb-open i #phCmd zjechały na dół (nagranie 22:38).
    kbRecheck1 = setTimeout(() => { syncKeyboard(); syncBrowserZoom(); }, 180);
    kbRecheck2 = setTimeout(() => { syncKeyboard(); syncBrowserZoom(); if (typeof dwbPhoneBar !== "undefined" && dwbPhoneBar?.place) dwbPhoneBar.place(); }, 450);
  }
  vv?.addEventListener("resize", () => { syncKeyboard(); scheduleKeyboardRecheck(); });
  vv?.addEventListener("scroll", () => {
    // iOS potrafi przesunąć widok także bez zmiany rozmiaru — przy pisaniu cofnij to
    if (document.body.classList.contains("kb-open") && ((window.scrollY || document.documentElement.scrollTop) > 0)) window.scrollTo(0, 0);
    if (document.body.classList.contains("kb-open")) scheduleKeyboardRecheck();
  });
  document.addEventListener("focusin", () => setTimeout(syncKeyboard, 60));
  document.addEventListener("focusout", () => {
    // natychmiastowy powrót dolnego paska (np. po „Anuluj” w oknie równania): w następnej klatce
    // activeElement jest już poza dokumentem/.compose-pop — zdejmujemy kb-open bez czekania 120 ms
    requestAnimationFrame(() => {
      if (document.body.classList.contains("kb-open") && !editingInDoc()) {
        syncKeyboard();
        if (document.body.classList.contains("kb-open")) document.body.classList.remove("kb-open");
        syncDocViewportHeight(true);
        if (typeof dwbPhoneBar !== "undefined" && dwbPhoneBar?.place) dwbPhoneBar.place();
      }
    });
    setTimeout(syncKeyboard, 150);
    setTimeout(() => { syncKeyboard(); syncDocViewportHeight(); }, 350);
  });

  // ── 5) „Gotowe” / „Odznacz” — to, co na klawiaturze robi Esc ─────────────────
  // Bez klawiatury zewnętrznej nie dało się zdjąć podświetlenia: akapitu z kursorem (cały
  // dokument to jedno pole edycji, iPad po schowaniu klawiatury zostawia fokus) ani akapitów
  // wskazanych z panelu (Korekta, Struktura, szukanie — także w Czytaniu). Pasek bywa
  // przewijany w bok, a w widoku mobilnym nie ma szarego tła do stuknięcia — dlatego jeden
  // pływający przycisk w rogu dokumentu, widoczny tylko wtedy, gdy jest co zdjąć:
  // „Gotowe” przy pisaniu (wychodzi z pisania i gasi podświetlenia), inaczej „Odznacz”.
  const dismissBtn = document.getElementById("docDismissBtn");
  const dismissLabel = document.getElementById("docDismissLabel");
  function typingInDoc() {
    const a = document.activeElement;
    return !readOnlyMode && !!a?.closest?.(".docx-edit-root, .docx-editable-p") && !!docCanvasEl?.contains(a);
  }
  function hasHighlights() {
    return !!docCanvasEl?.querySelector(".search-hit, .semantic-hit") || !!window.CSS?.highlights?.has?.("dwb-find");
  }
  function dismissEditing() {
    const a = document.activeElement;
    if (a instanceof HTMLElement && a.closest(".docx-edit-root, .docx-editable-p") && docCanvasEl?.contains(a)) a.blur();
    const sel = window.getSelection?.();
    if (sel?.rangeCount && docCanvasEl?.contains(sel.anchorNode)) sel.removeAllRanges();
    window.dwbKeyboard?.clearHighlights?.();
    restoreAutoEditZoomIfNeeded();
    resetBrowserZoom();
    syncDismiss();
  }
  function dismissShown() { return !!dismissBtn && !dismissBtn.hidden; }
  function syncDismiss() {
    if (!dismissBtn) return;
    const typing = typingInDoc();
    const show = coarse.matches && document.body.classList.contains("has-document") && (typing || hasHighlights());
    if (show) {
      dismissBtn.classList.toggle("is-done", typing);
      const label = t(typing ? "doneEditing" : "dismissHighlights");
      if (dismissLabel.textContent !== label) dismissLabel.textContent = label;
      // w rogu OBSZARU dokumentu (pod nim w panelu stoi pasek stanu, przy pisaniu — klawiatura)
      // nie offsetParent: przy pierwszym pokazaniu przycisk jest jeszcze ukryty (offsetParent = null)
      const panel = dismissBtn.closest(".doc-panel");
      if (panel && docViewportEl) {
        const gap = panel.getBoundingClientRect().bottom - docViewportEl.getBoundingClientRect().bottom;
        // nad wyspą u dołu (telefon), gdy jest widoczna
        const island = window.dwbDocBottomInset?.() || 0;
        dismissBtn.style.setProperty("--dismiss-bottom", `${Math.max(0, Math.round(gap)) + (island ? island + 8 : 12)}px`);
      }
    }
    if (dismissBtn.hidden === show) dismissBtn.hidden = !show;
  }
  let dismissQueued = false;
  function queueDismissSync() {
    if (dismissQueued) return;
    dismissQueued = true;
    requestAnimationFrame(() => { dismissQueued = false; syncDismiss(); });
  }
  // mousedown bez domyślnej akcji: przycisk nie zabiera fokusu (Android) — dokument oddaje go w click
  dismissBtn?.addEventListener("mousedown", (e) => e.preventDefault());
  dismissBtn?.addEventListener("click", dismissEditing);
  document.addEventListener("focusin", queueDismissSync);
  document.addEventListener("focusout", () => {
    setTimeout(() => {
      queueDismissSync();
      if (!editingInDoc() && !document.querySelector("#phCmd.is-sheet")) {
        if (autoEditRestore) restoreAutoEditZoomIfNeeded();
        if ((curVv()?.scale || 1) > 1.05) resetBrowserZoom();
      }
    }, 0);
  });
  vv?.addEventListener("resize", queueDismissSync);
  // podświetlenia z paneli to klasy w dokumencie; dokładne trafienia szukania — klasa na <html>
  if (docCanvasEl) new MutationObserver(queueDismissSync).observe(docCanvasEl, { attributes: true, attributeFilter: ["class"], subtree: true });
  new MutationObserver(queueDismissSync).observe(document.documentElement, { attributes: true, attributeFilter: ["class"] });
  new MutationObserver(queueDismissSync).observe(document.body, { attributes: true, attributeFilter: ["class"] });

  // Szare tło = obszar dokumentu poza kartkami: sam pojemnik (odstępy nad/pod/między sekcjami),
  // pasy przerw między stronami i pole wokół. Przez mousedown, NIE pointerdown (w Safari/iOS
  // preventDefault na pointerdown kasuje kliknięcie); bez domyślnej akcji tło nie stawia kursora.
  function isBackdrop(t) {
    if (!t || t.nodeType !== 1) return false;
    if (t === docViewportEl || t === docCanvasEl) return true;
    return t.matches(".doc-zoom-shell, .docx-preview-host, .docx-wrapper, .docx-edit-root") || !!t.closest(".dwb-page-gap-band");
  }
  const backdropTap = (e) => coarse.matches && e.button === 0 && isBackdrop(e.target);
  docViewportEl?.addEventListener("mousedown", (e) => {
    if (!backdropTap(e)) return;
    e.preventDefault();
    dismissEditing();
  });
  // klik obok tekstu stawia kursor w najbliższym akapicie (doc-caret-nav.js) — dla myszy tak,
  // ale na dotyku stuknięcie w szare tło ma wyjść z pisania, więc ten klik nie idzie dalej
  docViewportEl?.addEventListener("click", (e) => { if (backdropTap(e)) e.stopPropagation(); }, true);

  window.dwbTouch = { keepPlace: () => { placeKept = true; }, keepCaretVisible, restorePageScroll, syncKeyboard, dismissEditing, syncDismiss, syncBrowserZoom, resetBrowserZoom, restoreAutoEditZoom: restoreAutoEditZoomIfNeeded };
})();
