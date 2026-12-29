// backstage.js — ekran „Plik” jak w Wordzie (etap 2 wstążki; docs/WSTAZKA.md, makieta v4).
//
// Wjeżdża pod rzędem kart tym samym ruchem co dawny panel boczny (280 ms, --ease-drawer).
// Po lewej lista: Wróć, Nowy, Otwórz, Zdjęcie, Informacje, Zapisz jako, Eksportuj, Drukuj,
// Porównaj, Zamknij · Opcje, Pomoc, Zgłoś błąd. Akcje klikają TE SAME przyciski co dawne menu ⋯
// (ich obsługa zostaje jedna); sekcje przejmują istniejące panele i przełączniki przez gniazda
// [data-rb] (ribbon.js je przenosi — na telefonie wracają na swoje miejsca).

const dwbBackstage = (() => {
  const el = document.getElementById("backstage");
  if (!el) return null;
  const nav = el.querySelector(".bs-nav");
  const secs = Array.from(el.querySelectorAll(".bs-sec"));
  const recentHost = document.getElementById("bsRecent");
  let current = "new";
  let opener = null;

  function place() {
    const r1 = document.querySelector(".rb-r1");
    if (r1) el.style.top = `${Math.round(r1.getBoundingClientRect().bottom)}px`;
  }
  function show(sec) {
    if (!secs.some((s) => /** @type {HTMLElement} */ (s).dataset.bsSec === sec)) sec = "new";
    current = sec;
    secs.forEach((s) => { /** @type {HTMLElement} */ (s).hidden = /** @type {HTMLElement} */ (s).dataset.bsSec !== sec; });
    /** @type {NodeListOf<HTMLElement>} */ (nav.querySelectorAll("[data-bs-go]")).forEach((b) => {
      const on = b.dataset.bsGo === sec;
      b.classList.toggle("is-on", on);
      if (on) b.setAttribute("aria-current", "page"); else b.removeAttribute("aria-current");
    });
    syncPanelButtons(!el.hidden);
    // panele przeniesione do sekcji: zawsze rozwinięte (nagłówek <summary> schowany w CSS)
    secs.find((s) => /** @type {HTMLElement} */ (s).dataset.bsSec === sec)?.querySelectorAll("details.panel").forEach((/** @type {HTMLDetailsElement} */ d) => { d.open = true; });
    if (sec === "new" && recentHost && typeof dwbComfort !== "undefined") dwbComfort.renderRecent(recentHost);
    // Statystyki i Metadane: details.open jest już true przy kolejnym otwarciu, więc zdarzenie „toggle” nie odpala się ponownie
    if (sec === "info") {
      dwbVersions.render();
      if (originalFileBytes && typeof renderDocumentStats === "function") renderDocumentStats();
      if (originalFileBytes && typeof loadMetadataFromDocument === "function") loadMetadataFromDocument().catch(() => {});
    }
    // wskaźnik języka liczy się z wymiarów — w schowanym miejscu były zerowe
    if (sec === "opts" && typeof syncLangSwitchPill === "function") requestAnimationFrame(syncLangSwitchPill);
  }
  // przyciski wstążki prowadzące do sekcji (Statystyki, Porównaj wersje): otwarte, gdy ta sekcja jest na ekranie
  function syncPanelButtons(openNow) {
    document.querySelectorAll('#ribbon [data-rb-act^="panel:"]').forEach((b) => {
      const sec = /** @type {HTMLElement | null | undefined} */ (document.getElementById(b.getAttribute("data-rb-act").slice(6))?.closest("[data-bs-sec]"));
      if (sec) b.setAttribute("aria-expanded", String(openNow && sec.dataset.bsSec === current));
    });
  }
  // „is-open” (wjazd ekranu) dochodzi klatkę później: szybki drugi klik w „Plik” otwierał go wtedy od nowa, zamiast zamknąć
  function isOpen() { return document.body.classList.contains("bs-open"); }
  function open(sec = "new") {
    if (typeof dwbRibbon !== "undefined" && dwbRibbon && !dwbRibbon.isOn()) return false;
    if (!dwbOverlays.open("backstage", () => close({ refocus: false }))) return true; // okienko pyta o zapis; false otworzyłoby panel boczny
    // fokus wraca tam, skąd przyszedł — przy kliknięciu „Plik” (bez fokusu: mousedown) na „Plik”
    opener = document.activeElement && document.activeElement !== document.body ? document.activeElement : document.querySelector(".rb-file");
    document.body.classList.toggle("bs-has-doc", !!originalFileBytes);
    place();
    clearTimeout(hideTimer); // zegar niedawnego zamknięcia schowałby ekran, zanim dostanie „is-open”
    el.hidden = false;
    document.querySelector(".rb-file")?.setAttribute("aria-expanded", "true");
    show(sec);
    document.body.classList.add("bs-open");
    cancelAnimationFrame(openFrame);
    openFrame = requestAnimationFrame(() => {
      el.classList.add("is-open");
      /** @type {HTMLElement | null} */ (nav.querySelector(".is-on") || nav.querySelector("button"))?.focus({ preventScroll: true });
    });
    return true;
  }
  let hideTimer = 0;
  let openFrame = 0;
  function close({ refocus = true } = {}) {
    if (el.hidden) return;
    dwbOverlays.close("backstage");
    cancelAnimationFrame(openFrame); // zamknięte, zanim zdążyło wjechać: spóźnione „is-open” zostawiało ekran na wierzchu
    el.classList.remove("is-open");
    document.body.classList.remove("bs-open");
    document.querySelector(".rb-file")?.setAttribute("aria-expanded", "false");
    syncPanelButtons(false);
    clearTimeout(hideTimer);
    hideTimer = setTimeout(() => { if (!el.classList.contains("is-open")) el.hidden = true; }, 300);
    if (refocus) (opener?.isConnected ? opener : document.querySelector(".rb-file"))?.focus?.({ preventScroll: true });
  }

  el.addEventListener("click", (e) => {
    const go = /** @type {HTMLElement | null} */ (/** @type {Element} */ (e.target).closest("[data-bs-go]"));
    if (go) { show(go.dataset.bsGo); return; }
    const d = /** @type {HTMLElement | null} */ (/** @type {Element} */ (e.target).closest("[data-bs-do]"));
    if (!d) return;
    const id = d.dataset.bsDo;
    if (id === "back") { close(); return; }
    // akcja dawnego menu ⋯ / ekranu startowego (ta sama obsługa) — ekran Plik się zamyka
    close({ refocus: false });
    document.getElementById(id)?.click();
  });
  el.addEventListener("keydown", (e) => {
    if (e.key === "Escape" && !/** @type {Element} */ (e.target).closest("input, select, textarea, [contenteditable='true']")) {
      e.preventDefault();
      e.stopPropagation();
      close();
      return;
    }
    // strzałki w liście po lewej (jak w menu)
    if ((e.key === "ArrowDown" || e.key === "ArrowUp") && /** @type {Element} */ (e.target).closest(".bs-nav")) {
      const items = Array.from(/** @type {NodeListOf<HTMLElement>} */ (nav.querySelectorAll("button:not([hidden])"))).filter((b) => b.offsetParent);
      const i = items.indexOf(/** @type {HTMLElement} */ (document.activeElement));
      e.preventDefault();
      /** @type {HTMLElement | null} */ (items[(i + (e.key === "ArrowDown" ? 1 : -1) + items.length) % items.length])?.focus();
    }
  });
  // Tab nie ucieka pod ekran Plik; fokus w innym otwartym oknie albo w rzędzie kart zostaje w spokoju
  document.addEventListener("keydown", (e) => {
    if (e.key !== "Tab" || !isOpen()) return;
    const at = document.activeElement;
    if (at === document.body || el.contains(at)) dwbTrapTab(e, el);
  }, true);
  window.addEventListener("resize", () => { if (!el.hidden) place(); }, { passive: true });
  // wczytanie / zamknięcie pliku albo przejście na telefon — ekran Plik się zamyka
  document.getElementById("fileInput")?.addEventListener("change", () => close({ refocus: false }));
  matchMedia("(min-width: 769px)").addEventListener("change", (e) => { if (!e.matches) close({ refocus: false }); });

  return { open, close, show, isOpen, current: () => current };
})();
