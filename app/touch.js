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
  let queued = false;
  function queueCheck() {
    if (queued) return;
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
  document.addEventListener("focusin", (e) => { if (docCaretParagraph(e.target)) checkSoon(); });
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
    if (!coarse.matches || !vv) return;
    const minDrop = window.innerHeight <= 500 ? 90 : 120;
    // vv.height maleje też przy przybliżeniu całej strony (pinch-zoom Safari, vv.scale > 1) —
    // mnożymy przez vv.scale, żeby przybliżenie bez klawiatury nie udawało kb-open i nie ścinało
    // dokumentu do połowy ekranu (nagranie iPhone 2026-12-07).
    const layoutVvH = vv.height * (vv.scale || 1);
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
    syncDocViewportHeight();
    requestAnimationFrame(() => {
      if (open && (window.scrollY || document.documentElement.scrollTop) > 0) window.scrollTo(0, 0);
      checkSoon();
    });
  }
  vv?.addEventListener("resize", syncKeyboard);
  vv?.addEventListener("scroll", () => {
    // iOS potrafi przesunąć widok także bez zmiany rozmiaru — przy pisaniu cofnij to
    if (document.body.classList.contains("kb-open") && ((window.scrollY || document.documentElement.scrollTop) > 0)) window.scrollTo(0, 0);
  });
  document.addEventListener("focusin", () => setTimeout(syncKeyboard, 60));
  document.addEventListener("focusout", () => {
    setTimeout(syncKeyboard, 120);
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
  document.addEventListener("focusout", () => setTimeout(queueDismissSync, 0));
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

  window.dwbTouch = { keepCaretVisible, restorePageScroll, syncKeyboard, dismissEditing, syncDismiss };
})();
