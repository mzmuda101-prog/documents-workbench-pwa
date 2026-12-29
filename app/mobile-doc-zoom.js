// Układ podglądu dokumentu — dwa widoki jak w Wordzie (sam podgląd, zapis pliku bez zmian):
//
// • Widok mobilny — tekst zawija się do szerokości ekranu (bez podziału na strony,
//   nagłówków i stopek); dwa palce / − + zmieniają wielkość liter („reflowScale”).
// • Widok desktopowy — prawdziwe strony; przybliżanie jak zdjęcie („pageZoom”). Na starcie
//   strona mieści się w szerokości (najwyżej 100%), dopóki ktoś nie ustawi zoomu ręcznie.
//
// Przełącznik ma trzy pozycje: Auto / Widok mobilny / Widok desktopowy. Wybór pamiętany
// OSOBNO dla trzech sytuacji: ekran dotykowy w pionie, w poziomie i komputer (mysz) —
// np. „desktopowy” ustawiony na iPadzie w pionie nie zmienia poziomu. „Auto”: mobilny na
// dotyku w pionie i na każdym wąskim oknie (≤768 px, też komputer i iPad z dwiema apkami
// obok siebie); poza tym desktopowy.
//
// Zmiana widoku = ponowne ułożenie podglądu przez rerenderKeepingEdits (najpierw wkłada do
// pliku tekst wpisany w podglądzie — niezapisane zmiany nie giną) i powrót do tego samego
// akapitu (captureDocScrollAnchor), a nie do proporcji przewinięcia.

const MOBILE_MQ = window.matchMedia("(max-width: 768px)");
const COARSE_MQ = window.matchMedia("(pointer: coarse)");
const PORTRAIT_MQ = window.matchMedia("(orientation: portrait)");
// Zakres zoomu zależy od widoku: tekst w Widoku mobilnym poniżej 50% to już ściana drobnego
// druku (dalsze zsuwanie palców przechodzi na strony — pinch-zoom.js), a strony w Widoku
// desktopowym schodzą do 25%, żeby cała kartka zmieściła się nawet na telefonie w poziomie.
const ZOOM_MIN_REFLOW = 0.5;
const ZOOM_MIN_PAGES = 0.25;
const ZOOM_MAX = 3;
const VIEW_LAYOUT_KEY = "dwb-view-layout-v1"; // { "touch-portrait": "mobile", ... }
const VIEW_AUTO_TIP_KEY = "dwb-view-auto-tip-v1";
const VIEW_LAYOUTS = ["auto", "mobile", "desktop"];

const docZoomShellEl = document.getElementById("docZoomShell");
const zoomFitBtnEl = document.getElementById("zoomFitBtn");
const zoomResetBtnEl = document.getElementById("zoomResetBtn");
const zoomSliderFieldEl = document.getElementById("zoomSliderField");
const zoomReflowHintEl = document.getElementById("zoomReflowHint");
const viewLayoutPanelEl = document.getElementById("viewLayoutPanel");

let reflowScale = 1; // [PL] skala tekstu w Widoku mobilnym (tekst dalej zawija się do szerokości)
let pageZoom = 1; // [PL] zoom stron w Widoku desktopowym
let pageFitMode = "auto"; // auto = dopasuj, najwyżej 100% · fit = „Dopasuj” (też >100%) · manual
let docZoomManualSeq = 0; // rośnie przy każdej ręcznej zmianie zoomu / widoku (touch.js: powrót po auto-zoomie edycji)
let lastFitWidth = 0;
let appliedLayout = null; // widok, w którym podgląd jest teraz ułożony
let lastScrollAnchor = null; // akapit u góry po ostatnim przewinięciu (nie liczą się te od zmiany rozmiaru)
let scrollAnchorBeforeChange = null;
let lastResizeAt = 0;

function isMobileViewport() {
  return MOBILE_MQ.matches;
}

// ── wybór widoku ─────────────────────────────────────────────────────────────
function viewContext() {
  if (!COARSE_MQ.matches) return "desktop";
  return PORTRAIT_MQ.matches ? "touch-portrait" : "touch-landscape";
}

function readViewLayoutPrefs() {
  try {
    const v = JSON.parse(localStorage.getItem(VIEW_LAYOUT_KEY) || "{}");
    return v && typeof v === "object" ? v : {};
  } catch (_) { return {}; }
}

function getViewLayoutPref(ctx = viewContext()) {
  const v = readViewLayoutPrefs()[ctx];
  return v === "mobile" || v === "desktop" ? v : "auto";
}

function autoViewLayout() {
  return isMobileViewport() || viewContext() === "touch-portrait" ? "mobile" : "desktop";
}

function getViewLayout() {
  const pref = getViewLayoutPref();
  return pref === "auto" ? autoViewLayout() : pref;
}

function shouldUseMobileReflow() {
  return getViewLayout() === "mobile";
}

// zgodność ze starszym API (testy, app-frame): fit = Widok mobilny, manual = desktopowy
function getZoomMode() {
  return shouldUseMobileReflow() ? "fit" : "manual";
}

function setViewLayoutPref(pref) {
  const value = VIEW_LAYOUTS.includes(pref) ? pref : "auto";
  const prefs = readViewLayoutPrefs();
  if (value === "auto") delete prefs[viewContext()];
  else prefs[viewContext()] = value;
  try { localStorage.setItem(VIEW_LAYOUT_KEY, JSON.stringify(prefs)); } catch (_) {}
  // przebudowa podglądu za zdjęciem starego widoku (core.js withViewTransition) — bez mignięcia
  // nakładki i skoku; obrót / zmiana okna idą bez tego (zmienia się sam ekran)
  const rebuilds = !!originalFileBytes && appliedLayout !== null && appliedLayout !== getViewLayout();
  return rebuilds ? withViewTransition(() => applyViewLayout({ quiet: true })) : applyViewLayout();
}

// Ułóż podgląd w bieżącym widoku. Zwraca Promise (przebudowa podglądu trwa chwilę).
function applyViewLayout(opts = {}) {
  const layout = getViewLayout();
  const changed = appliedLayout !== null && appliedLayout !== layout;
  if (changed) docZoomManualSeq++;
  // Klasa widoku od razu przekłada tekst (i przewinięcie), więc miejsce bierzemy PRZED nią.
  // Po obrocie / zmianie okna przeglądarka już przełożyła tekst — wtedy ostatnie miejsce
  // zapamiętane przy przewijaniu.
  scrollAnchorBeforeChange = changed ? (opts.auto ? lastScrollAnchor : captureScrollAnchorNow()) : null;
  syncViewportClass();
  syncZoomSliderLimits();
  syncMobileZoomUi();
  if (changed && opts.auto && originalFileBytes) maybeShowAutoViewTip(layout);
  if (changed && originalFileBytes && typeof rerenderKeepingEdits === "function") {
    appliedLayout = layout;
    // nie gub tekstu wpisanego w podglądzie; wróć do akapitu sprzed zmiany układu
    // (po przywróceniu zapisz miejsce od razu — przewinięcie tuż po obrocie jest pomijane)
    return rerenderKeepingEdits({ anchor: scrollAnchorBeforeChange, quiet: opts.quiet }).then(() => { lastScrollAnchor = captureScrollAnchorNow(); });
  }
  appliedLayout = layout;
  // obrót / inna szerokość okna: przeglądarka już przełożyła tekst — wracamy do akapitu
  // zapamiętanego przy ostatnim przewinięciu
  if (opts.auto && originalFileBytes) keepPlaceWhile(applyZoomForLayout, lastScrollAnchor || captureScrollAnchorNow());
  else applyZoomForLayout();
  return Promise.resolve();
}

function maybeShowAutoViewTip(layout) {
  try {
    if (localStorage.getItem(VIEW_AUTO_TIP_KEY)) return;
    localStorage.setItem(VIEW_AUTO_TIP_KEY, "1");
  } catch (_) { return; }
  toast(t("viewAutoTip", { view: t(layout === "mobile" ? "viewLayoutMobile" : "viewLayoutDesktop") }));
}

// ── Widok mobilny: nagłówek/stopka i linie kropek (panel Widok) ─────────────
// Domyślnie jak Word na iPhonie (Widok mobilny): bez nagłówka i stopki, linie kropek łamane.
// Przełączniki zostawiają do porównania dawny wygląd aplikacji (klasy na <html>, app.css).
const REFLOW_HF_KEY = "dwb-reflow-hf-v1";
const REFLOW_FILL_KEY = "dwb-reflow-fill-v1";
// Tabele w Widoku mobilnym: domyślnie dopasowane do ekranu (jak dotąd); włączone = pełny rozmiar
// z pliku, tabela przewija się w bok we własnym pasku (prośba Mateusza 2026-11-16)
const REFLOW_TABLES_KEY = "dwb-reflow-tables-keep-v1";
function reflowPref(key) {
  try { return localStorage.getItem(key) === "1"; } catch (_) { return false; }
}
function syncReflowOptions() {
  rootEl.classList.toggle("dwb-reflow-show-hf", reflowPref(REFLOW_HF_KEY));
  rootEl.classList.toggle("dwb-reflow-fill-one", reflowPref(REFLOW_FILL_KEY));
}
[["reflowShowHeaderFooter", REFLOW_HF_KEY], ["reflowFillOneLine", REFLOW_FILL_KEY]].forEach(([id, key]) => {
  const box = /** @type {HTMLInputElement | null} */ (document.getElementById(id));
  if (!box) return;
  box.checked = reflowPref(key);
  box.addEventListener("change", () => {
    try { localStorage.setItem(key, box.checked ? "1" : "0"); } catch (_) { /* tryb prywatny: tylko do odświeżenia */ }
    syncReflowOptions();
  });
});
syncReflowOptions();
(() => {
  const box = /** @type {HTMLInputElement | null} */ (document.getElementById("reflowKeepTables"));
  if (!box) return;
  box.checked = reflowPref(REFLOW_TABLES_KEY);
  box.addEventListener("change", () => {
    try { localStorage.setItem(REFLOW_TABLES_KEY, box.checked ? "1" : "0"); } catch (_) { /* tryb prywatny: tylko do odświeżenia */ }
    // szerokości tabel ustawia przebudowa podglądu (applyMobileReflowLayout) — przebuduj w miejscu
    if (shouldUseMobileReflow() && originalFileBytes && typeof rerenderKeepingEdits === "function") {
      rerenderKeepingEdits({ anchor: captureScrollAnchorNow(), quiet: true });
    }
  });
})();

// Auto-zoom przy pisaniu małego tekstu (< 16 px) na dotyku: zapobiega natywnemu zoomowi Safari
// (w Widoku desktopowym i mobilnym); użytkownik może wyłączyć w panelu Widok.
const AUTO_EDIT_ZOOM_KEY = "dwb-auto-edit-zoom-v1";
function autoEditZoomOn() {
  try { return localStorage.getItem(AUTO_EDIT_ZOOM_KEY) !== "0"; } catch (_) { return true; }
}
(() => {
  const box = /** @type {HTMLInputElement | null} */ (document.getElementById("autoEditZoomOpt"));
  if (!box) return;
  box.checked = autoEditZoomOn();
  box.addEventListener("change", () => {
    try { localStorage.setItem(AUTO_EDIT_ZOOM_KEY, box.checked ? "1" : "0"); } catch (_) { /* tryb prywatny */ }
  });
})();

// Konwersja PDF: pola formularza z PDF jako kontrolki Worda (domyślnie tak; pdf-import.js czyta przy
// konwersji). Wyłączone = dawny wynik: wartość pola jako zwykły tekst między kropkami.
const PDF_FIELDS_KEY = "dwb-pdf-form-fields-v1";
function pdfFormFieldsOn() {
  try { return localStorage.getItem(PDF_FIELDS_KEY) !== "0"; } catch (_) { return true; }
}
(() => {
  const box = /** @type {HTMLInputElement | null} */ (document.getElementById("pdfFormFields"));
  if (!box) return;
  box.checked = pdfFormFieldsOn();
  box.addEventListener("change", () => {
    try { localStorage.setItem(PDF_FIELDS_KEY, box.checked ? "1" : "0"); } catch (_) { /* tryb prywatny: tylko do odświeżenia */ }
  });
})();

// ── zoom w obu widokach ─────────────────────────────────────────────────────
function syncViewportClass() {
  rootEl.classList.toggle("is-mobile", isMobileViewport());
  docCanvasEl?.classList.toggle("doc-reflow-mode", shouldUseMobileReflow());
  // text-size-adjust: none na <html> (app.css) — klasą, bo starszy Safari nie zna :has()
  rootEl.classList.toggle("dwb-reflow-text", !!docCanvasEl && shouldUseMobileReflow());
  rootEl.classList.toggle("dwb-zoom-transform", !!docCanvasEl && shouldUseMobileReflow() && !cssZoomScalesText());
  syncPageScaleBox();
}

// Safari 18 na iPadzie (tryb komputerowy, sprawdzone sondą na iPadzie 8. gen., iPadOS 18.7):
// CSS zoom NIE powiększa liter przy żadnym text-size-adjust — rosną tylko odstępy i ramki.
// iOS 26+ i inne przeglądarki są w porządku (z text-size-adjust: none). Sprawdzamy raz, na
// żywo: tekst pod zoom 2 ma urosnąć tak jak pasek obok. Gdy nie rośnie, Widok mobilny skaluje
// płótno transformem (jak Widok desktopowy), a tekst zawija się do szerokości ekranu / zoom.
// Błąd dotyczy tylko tekstu z WŁASNYM font-size wewnątrz bloku z zoom (Safari dzieli go przez
// zoom: 16 px → 8 px) — czcionka odziedziczona po samym bloku rośnie normalnie. Tekst z Worda
// zawsze ma własne rozmiary, więc próbka też musi je mieć (inaczej nie widzi błędu: 20261021-02).
let _cssZoomScalesText = null;
function cssZoomScalesText() {
  if (_cssZoomScalesText !== null) return _cssZoomScalesText;
  const box = (zoom) => {
    const el = document.createElement("div");
    el.style.cssText = `position:absolute;left:-9999px;top:0;visibility:hidden;zoom:${zoom};white-space:nowrap`;
    el.innerHTML = '<p style="margin:0;font:16px sans-serif"><span>Ala ma kota 123</span></p><div style="width:60px;height:4px"></div>';
    document.body.appendChild(el);
    return el;
  };
  const a = box(1), b = box(2);
  const tw = (el) => el.querySelector("span").getBoundingClientRect().width;
  const bw = (el) => el.lastChild.getBoundingClientRect().width;
  const textRatio = tw(b) / (tw(a) || 1), barRatio = bw(b) / (bw(a) || 1);
  a.remove(); b.remove();
  // getBoundingClientRect z zoom różni się między wersjami (×2 albo ×1) — liczy się stosunek
  _cssZoomScalesText = !(textRatio > 0) || textRatio / (barRatio || 1) > 0.75;
  return _cssZoomScalesText;
}

function getZoomLimits() {
  return { min: shouldUseMobileReflow() ? ZOOM_MIN_REFLOW : ZOOM_MIN_PAGES, max: ZOOM_MAX };
}

function clampZoom(z) {
  const { min, max } = getZoomLimits();
  return Math.round(Math.max(min, Math.min(max, z)) * 100) / 100;
}

function syncZoomSliderLimits() {
  if (!zoomLevelEl) return;
  const { min, max } = getZoomLimits();
  zoomLevelEl.min = String(min);
  zoomLevelEl.max = String(max);
  const val = parseFloat(zoomLevelEl.value) || 1;
  if (val < min) zoomLevelEl.value = String(min);
  if (val > max) zoomLevelEl.value = String(max);
}

function applyZoomForLayout() {
  if (shouldUseMobileReflow()) {
    reflowScale = clampZoom(reflowScale);
    if (zoomLevelEl) zoomLevelEl.value = String(reflowScale);
    applyZoom();
    const host = docCanvasEl?.querySelector(".docx-preview-host");
    if (host) applyMobileReflowLayout(host);
    if (rootEl.classList.contains("dwb-zoom-transform")) syncPageScaleBox();
    else if (docZoomShellEl) docZoomShellEl.style.height = "";
    return;
  }
  if (pageFitMode !== "manual" && docCanvasEl?.querySelector(".docx-preview-host section.docx")) {
    const fit = computeFitZoom();
    pageZoom = pageFitMode === "fit" ? fit : Math.min(1, fit);
    lastFitWidth = docViewportEl?.clientWidth || 0;
  }
  if (zoomLevelEl) zoomLevelEl.value = String(clampZoom(pageZoom));
  applyZoom();
}

function syncMobileZoomUi() {
  const reflow = shouldUseMobileReflow();
  if (zoomReflowHintEl) {
    zoomReflowHintEl.hidden = !reflow;
    if (reflow) zoomReflowHintEl.textContent = t("zoomReflowHint");
  }
  zoomSliderFieldEl?.classList.remove("hidden"); // suwak działa w obu widokach
  syncZoomFitButtonState();
  syncViewLayoutUi();
}

// krawędź tabeli wygasa, gdy jest co przewinąć w bok (bez attachOverflowFade: ten zamienia pionowe
// kółko na przewijanie w bok, a nad tabelą w dokumencie kółko ma przewijać stronę)
function fadeKeptTable(table) {
  if (table._dwbFade) return;
  table._dwbFade = true;
  table.classList.add("overflow-fade");
  const sync = () => {
    const max = table.scrollWidth - table.clientWidth;
    table.classList.toggle("more-l", max > 1 && table.scrollLeft > 2);
    table.classList.toggle("more-r", max > 1 && table.scrollLeft < max - 2);
  };
  table.addEventListener("scroll", sync, { passive: true });
  if (typeof ResizeObserver === "function") new ResizeObserver(() => requestAnimationFrame(sync)).observe(table);
  requestAnimationFrame(sync);
}

function applyMobileReflowLayout(host) {
  if (!host || !shouldUseMobileReflow()) return;
  const section = host.querySelector("section.docx") || host.querySelector(".docx");
  if (!section) return;
  const vpW = docViewportEl?.clientWidth || window.innerWidth;
  const toPx = (v) => (/pt$/.test(v) ? parseFloat(v) * (4 / 3) : parseFloat(v));
  // WSZYSTKIE kartki: po podziale strony docx-preview robi kolejne <section> — dawniej tylko
  // pierwsza dopasowywała się do ekranu, następne zostawały szerokie (strona przewijała się w bok)
  const sections = [...host.querySelectorAll("section.docx")];
  if (!sections.length) sections.push(section);

  [host, ...sections, ...host.querySelectorAll(".docx-wrapper, article")].forEach((el) => {
    el.style.width = "100%";
    el.style.maxWidth = "100%";
    el.style.minWidth = "0";
    el.style.margin = "0";
    el.style.boxSizing = "border-box";
  });

  const keepTables = reflowPref(REFLOW_TABLES_KEY);
  const inKept = (el) => keepTables && !!el.closest("table");
  host.querySelectorAll("[style]").forEach((el) => {
    if (inKept(el)) return;
    const w = el.style.width;
    const mw = el.style.maxWidth;
    const ml = el.style.marginLeft;
    const mr = el.style.marginRight;
    if (w && w.endsWith("px") && parseFloat(w) > vpW * 0.5) el.style.width = "100%";
    if (mw && mw.endsWith("px")) el.style.maxWidth = "100%";
    if (ml === "auto" || mr === "auto") {
      el.style.marginLeft = "0";
      el.style.marginRight = "0";
    }
  });

  const readPad = Math.max(10, Math.min(14, Math.round(vpW * 0.028)));
  // boczny odstęp jak wcięcia: rośnie jak √zoom (softenReflowIndents)
  sections.forEach((sec) => {
    sec.style.paddingLeft = `calc(${readPad}px * var(--dwb-ik, 1))`;
    sec.style.paddingRight = `calc(${readPad}px * var(--dwb-ik, 1))`;
    sec.style.paddingTop = "10px";
    sec.style.paddingBottom = "16px";
  });

  const borderRules = tableBorderRules(host);
  host.querySelectorAll("table").forEach((table) => {
    table.classList.toggle("dwb-table-keep", keepTables);
    // Linie cieńsze niż piksel WebKit na telefonie gubił — wiersze bez ramek (testerzy AI 2026-11-27).
    // Jak Word na telefonie: linia co najmniej 1 px.
    markTableHairlines(table, borderRules, 1);
    if (keepTables) {
      // tylko zewnętrzna tabela przewija się w bok (zagnieżdżona jedzie razem z nią)
      if (!table.parentElement?.closest("table")) fadeKeptTable(table);
      // szerokości kolumn z pliku jako najmniejsze szerokości komórek — inaczej tabela w środku
      // przewijanego bloku i tak ściska się do ekranu
      const colW = [...table.querySelectorAll(":scope > colgroup > col")].map((c) => c.style.width);
      table.querySelectorAll(":scope > tbody > tr, :scope > tr").forEach((tr) => {
        let ci = 0;
        for (const c of tr.children) {
          if (!/^T[DH]$/.test(c.tagName)) continue;
          const span = c.colSpan || 1;
          const ws = colW.slice(ci, ci + span).filter((w) => /(pt|px)$/.test(w));
          const own = /(pt|px)$/.test(c.style.width) ? c.style.width : "";
          if (ws.length === span) c.style.minWidth = span > 1 ? `calc(${ws.join(" + ")})` : ws[0];
          else if (own) c.style.minWidth = own;
          ci += span;
        }
      });
      return;
    }
    table.style.width = "100%";
    table.style.maxWidth = "100%";
    table.style.tableLayout = "fixed";
    // Szerokości kolumn w pt (tabele z PDF, „stałe” tabele Worda) → procenty: suma szerokości
    // komórek ponad ekran rozpychała całą stronę w bok.
    const cols = table.querySelectorAll(":scope > colgroup > col");
    const colW = [...cols].map((c) => parseFloat(c.style.width) || 0);
    const colSum = colW.reduce((a, b) => a + b, 0);
    if (colSum > 0) cols.forEach((c, i) => (c.style.width = `${(colW[i] / colSum) * 100}%`));
    table.querySelectorAll(":scope > tbody > tr, :scope > tr").forEach((tr) => {
      const cells = [...tr.children].filter((c) => /^T[DH]$/.test(c.tagName));
      const ws = cells.map((c) => (/(pt|px)$/.test(c.style.width) ? parseFloat(c.style.width) : 0));
      const sum = ws.reduce((a, b) => a + b, 0);
      if (sum > 0) cells.forEach((c, i) => ws[i] && (c.style.width = `${(ws[i] / sum) * 100}%`));
    });
  });

  host.querySelectorAll("img").forEach((img) => {
    img.style.maxWidth = "100%";
    img.style.height = "auto";
    // ramka obrazu z docx-preview ma wysokość z pliku — zmniejszony obraz zostawiał pod sobą pustkę
    // (testerzy AI 2026-11-27). Ramka z przycięciem (obraz przesunięty w środku) zostaje.
    const box = img.parentElement;
    if (box?.tagName === "DIV" && box.children.length === 1 && box.style.height && !parseFloat(img.style.left || 0) && !parseFloat(img.style.top || 0)) box.style.height = "auto";
  });
  // Linia do wypełnienia (akapit z samych kropek / podkreślników — formularze, podania): Word na
  // iPhonie łamie ją na pełną linię i krótki ogonek. Z opcją „Linie kropek w jednej linijce”
  // (panel Widok) — jedna linijka na szerokość ekranu, przycięta (app.css; tylko Czytanie).
  host.querySelectorAll("p").forEach((p) => {
    const t = p.textContent;
    p.classList.toggle("dwb-fill-line", t.length >= 12 && /^[\s.…_\-–·]+$/.test(t) && /[.…_]{8}/.test(t));
  });

  host.querySelectorAll("p, div, span, td").forEach((el) => {
    if (inKept(el)) return;
    const w = el.style.width;
    if (!w || w.endsWith("%")) return;
    if (parseFloat(w) > 120) {
      el.style.width = "";
      el.style.maxWidth = "100%";
    }
  });
  // Ujemne wcięcie (zapas na prawo przy akapitach z PDF) wychodziłoby poza wąski ekran.
  // Bardzo duże wcięcie (tekst z prawej połowy kartki, np. podpis „Propozycję przygotowała…”)
  // robiło akapit szerszy niż ekran — przycinamy do 15% szerokości.
  host.querySelectorAll("p").forEach((p) => {
    // w komórce tabeli wcięcie liczone od szerokości komórki: wcięcia z PDF (41 + 28 px) w komórce
    // 87 px zostawiały 13 px na tekst — litera pod literą (testerzy AI 2026-11-27)
    const cell = p.closest("td, th");
    const cap = cell ? cell.clientWidth * 0.1 : vpW * 0.15;
    // wysunięcie pierwszego wiersza (numer punktu listy) potrzebuje swojego miejsca — lewe wcięcie
    // w komórce nie schodzi poniżej niego, inaczej numer wychodził na ramkę
    // (listy: numer w ::before przesunięty o --dwb-hang; inne: ujemne wcięcie pierwszego wiersza)
    const hang = cell ? Math.max(0, parseFloat(p.style.getPropertyValue("--dwb-hang")) || 0, -(parseFloat(getComputedStyle(p).textIndent) || 0)) : 0;
    for (const side of ["marginLeft", "marginRight", "marginInlineStart", "marginInlineEnd"]) {
      const v = p.style[side];
      if (!v || !/(pt|px)$/.test(v)) continue;
      const px = toPx(v);
      const lim = /Left|Start/.test(side) ? Math.max(cap, Math.min(px, hang)) : cap;
      if (px < 0) p.style[side] = "0";
      else if (px > lim) p.style[side] = `${Math.ceil(lim)}px`; // w górę: numer listy nie wystaje o ułamek piksela
    }
    // Wysunięcie pierwszego wiersza (ujemne text-indent) zostawało po przycięciu wcięcia: akapit
    // z wcięciem 200 pt i wysunięciem 150 pt (pliki z PDF — tytuł „Wskazówki dotyczące stoisk…”)
    // zaczynał pierwszą linijkę za lewą krawędzią ekranu. Pierwsza linijka najwyżej od krawędzi.
    const cs = getComputedStyle(p);
    const ti = parseFloat(cs.textIndent) || 0;
    const ml = parseFloat(cs.marginLeft) || 0;
    if (ti < 0 && ml + ti < 0) p.style.textIndent = `${-ml}px`;
  });
  // Obrazy pływające w Widoku mobilnym (390 px):
  // - pełnostronicowe tła „Za tekstem” (np. skan z PDF ≥ 80% kartki) na stronie z tekstem chowamy;
  // - mniejsze obrazy „Za tekstem” i „Przed tekstem” idą w biegu tekstu bez sztucznego rozciągania na 100%;
  // - szerokie obrazy „Przyległe” (> 45% ekranu) albo wyśrodkowane / przeciągnięte stają w bloku nad tekstem,
  //   żeby nie dusić tekstu w wąskim pasku na telefonie; małe przy krawędzi opływają obok.
  const pxLen = (v) => {
    const m = /^(-?[\d.]+)(pt|px|cm|in)$/.exec(String(v || "").trim());
    if (!m) return 0;
    const n = parseFloat(m[1]);
    return m[2] === "pt" ? n * 96 / 72 : m[2] === "cm" ? n * 96 / 2.54 : m[2] === "in" ? n * 96 : n;
  };
  host.querySelectorAll("section.docx").forEach((sec) => {
    const csSec = getComputedStyle(sec);
    const secContentW = Math.max(180, sec.clientWidth - (parseFloat(csSec.paddingLeft) || 0) - (parseFloat(csSec.paddingRight) || 0));
    const pageW = pxLen(sec.style.width) || 794;
    const pageH = pxLen(sec.style.minHeight) || 1122;
    const hasText = (sec.textContent || "").replace(/\s+/g, "").length > 40;
    sec.querySelectorAll(":scope > .dwb-page-anchor").forEach((a) => {
      const img = a.querySelector("img");
      const iw = pxLen(img?.style.width) || pxLen(a.style.width) || img?.naturalWidth || 0;
      const ih = pxLen(img?.style.height) || pxLen(a.style.height) || img?.naturalHeight || 0;
      const fullBg = iw >= pageW * 0.8 && ih >= pageH * 0.8;
      if (hasText && a.style.zIndex === "-1" && fullBg) {
        a.style.display = "none";
      } else {
        a.style.position = "static";
        a.style.zIndex = "auto";
        a.style.height = "auto";
        a.style.margin = hasText ? "6px 0 8px" : "0";
        if (!hasText) {
          a.style.width = "100%";
          a.querySelectorAll("img").forEach((im) => { im.style.width = "100%"; im.style.height = "auto"; });
        } else {
          a.style.width = "auto";
          a.style.maxWidth = "100%";
          a.querySelectorAll("img").forEach((im) => { im.style.maxWidth = "100%"; im.style.height = "auto"; });
        }
      }
    });
    sec.querySelectorAll("[data-dwb-anchor]").forEach((el) => {
      if (el.closest("td, th, header, footer") || el.classList.contains("dwb-page-anchor")) return;
      let d = null;
      try { d = JSON.parse(el.dataset.dwbAnchor); } catch (_) { return; }
      if (!d) return;
      const img = el.querySelector("img, svg");
      const iw = pxLen(img?.style.width) || pxLen(el.style.width) || img?.offsetWidth || 0;
      if (d.w === "wrapTopAndBottom") {
        el.style.position = "static";
        el.style.float = "none";
        el.style.display = "block";
        el.style.width = "auto";
        el.style.height = "auto";
        el.style.margin = "6px 0";
      } else if (/^wrap(Square|Tight|Through)$/.test(d.w)) {
        const canFloat = (d.ha === "left" || d.ha === "right") && iw > 0 && iw <= secContentW * 0.45;
        el.style.position = "static";
        el.style.height = "auto";
        if (canFloat) {
          el.style.float = d.ha;
          el.style.display = "block";
          el.style.width = `${Math.round(iw)}px`;
          el.style.maxWidth = "45%";
          el.style.margin = d.ha === "left" ? "2px 10px 6px 0" : "2px 0 6px 10px";
        } else {
          el.style.float = "none";
          el.style.display = "block";
          el.style.width = "auto";
          el.style.maxWidth = "100%";
          el.style.margin = "6px 0";
        }
      }
    });
  });
  if (!keepTables) host.querySelectorAll("table").forEach(fitColumnsToWords);
  softenReflowIndents(host);
}

// Tabela ściśnięta do ekranu (kolumny w procentach z pliku): wąska kolumna łamała słowa w środku
// („BRYGADZI/STA”, „uczestnikó/w”), a szeroka obok miała zapas. Kolumna dostaje co najmniej
// szerokość swojego najdłuższego słowa kosztem kolumn z zapasem (proporcje z pliku zostają,
// gdzie się da). Gdy zapasu brak, tabela wychodzi poza ekran i przewija się w bok we własnym pasku
// (klasa dwb-table-wide); łamie się tylko słowo dłuższe niż WORD_MAX ekranu. Testerzy AI 2026-11-27.
const WORD_MAX = 0.8;
function fitColumnsToWords(table) {
  if (table.classList.contains("dwb-table-wide")) {
    // mierzymy od nowa w układzie dopasowanym do ekranu (obrót, inny zoom)
    table.classList.remove("dwb-table-wide");
    for (const tr of table.rows) for (const td of tr.cells) td.style.minWidth = "";
  }
  const cols = [...table.querySelectorAll(":scope > colgroup > col")];
  const W = table.clientWidth;
  if (cols.length < 2 || !W) return;
  const pct = cols.map((c) => parseFloat(c.style.width) || 0);
  if (pct.some((x) => !x)) return;
  const scale = (table.offsetWidth && table.getBoundingClientRect().width / table.offsetWidth) || 1;
  const need = cols.map(() => 0);
  const locked = cols.map(() => false);
  const measured = cols.map(() => false);
  const range = document.createRange();
  for (const tr of table.rows) {
    let ci = 0;
    for (const td of tr.cells) {
      const span = td.colSpan || 1;
      if (span === 1 && ci < cols.length) {
        if (td.querySelector("table, img, svg")) locked[ci] = true;
        else {
          measured[ci] = true;
          const cs = getComputedStyle(td);
          const extra = (parseFloat(cs.paddingLeft) || 0) + (parseFloat(cs.paddingRight) || 0) + (parseFloat(cs.borderLeftWidth) || 0) + (parseFloat(cs.borderRightWidth) || 0) + 2;
          let word = 0;
          td.querySelectorAll("p").forEach((p) => {
            const pcs = getComputedStyle(p);
            const pe = (parseFloat(pcs.marginLeft) || 0) + (parseFloat(pcs.marginRight) || 0);
            const tw = document.createTreeWalker(p, NodeFilter.SHOW_TEXT);
            for (let t = tw.nextNode(); t; t = tw.nextNode()) {
              const re = /\S+/g;
              for (let m = re.exec(t.data); m; m = re.exec(t.data)) {
                range.setStart(t, m.index);
                range.setEnd(t, m.index + m[0].length);
                const w = [...range.getClientRects()].reduce((a, r) => a + r.width, 0) / scale + pe;
                if (w > word) word = w;
              }
            }
          });
          need[ci] = Math.max(need[ci], word + extra);
        }
      }
      ci += span;
    }
  }
  const w = pct.map((x) => (x / 100) * W);
  for (let i = 0; i < cols.length; i++) {
    if (locked[i] || !measured[i]) need[i] = w[i];
    else need[i] = Math.max(need[i], Math.min(w[i], 36));
  }
  const least = need.map((x, i) => (locked[i] || !measured[i] ? x : Math.min(x, W * WORD_MAX)));
  if (least.reduce((a, b) => a + b, 0) > W + 1) {
    const min = w.map((x, i) => Math.max(x, least[i]));
    for (const tr of table.rows) {
      let ci = 0;
      for (const td of tr.cells) {
        const span = td.colSpan || 1;
        td.style.minWidth = `${Math.ceil(min.slice(ci, ci + span).reduce((a, b) => a + b, 0))}px`;
        ci += span;
      }
    }
    table.classList.add("dwb-table-wide");
    fadeKeptTable(table);
    return;
  }
  const deficit = w.reduce((a, x, i) => a + Math.max(0, need[i] - x), 0);
  if (deficit < 1) return;
  const surplus = w.map((x, i) => Math.max(0, x - need[i]));
  const total = surplus.reduce((a, b) => a + b, 0);
  if (total < 1) return;
  // zapasu za mało: kolumny z zapasem oddają go cały, brakujące dostają proporcjonalnie
  const give = Math.min(total, deficit);
  const nw = w.map((x, i) => (need[i] > x ? x + ((need[i] - x) * give) / deficit : x - (surplus[i] * give) / total));
  const np = nw.map((x) => (x / W) * 100);
  cols.forEach((c, i) => (c.style.width = `${np[i]}%`));
  for (const tr of table.rows) {
    let ci = 0;
    for (const td of tr.cells) {
      const span = td.colSpan || 1;
      if (/%$/.test(td.style.width)) td.style.width = `${np.slice(ci, ci + span).reduce((a, b) => a + b, 0)}%`;
      ci += span;
    }
  }
}

// Wcięcia w Widoku mobilnym rosną wolniej niż litery (jak Word: tekst ma wypełniać ekran).
// Przy CSS zoom wcięcie 36 pt przy 200% zajmowało dwa razy więcej wąskiego ekranu — ramka
// „Spróbuj”, listy i spis treści zostawiały pusty pas, a tekst rósł „mniej niż puste miejsce”.
// Oryginał każdego akapitu trzymamy w zmiennych (--dwb-ml0 …), a skalę --dwb-ik ustawia
// applyZoom: 1 do 100%, powyżej 1/√zoom (na ekranie wcięcie rośnie jak √zoom, litery jak zoom).
// Mierzone przy zoomie 1 — WebKit potrafi podać wartości już przemnożone przez zoom.
const INDENT_PROPS = [["marginLeft", "margin-left", "--dwb-ml0"], ["marginRight", "margin-right", "--dwb-mr0"],
  ["paddingLeft", "padding-left", "--dwb-pl0"], ["textIndent", "text-indent", "--dwb-ti0"]];
function softenReflowIndents(host) {
  const paras = [...host.querySelectorAll("section.docx > article p")].filter((p) => !p.dataset.dwbInd);
  if (!paras.length) return;
  const prevZoom = docCanvasEl.style.getPropertyValue("--doc-zoom") || "1";
  docCanvasEl.style.setProperty("--doc-zoom", "1");
  const read = paras.map((p) => { const cs = getComputedStyle(p); return INDENT_PROPS.map(([k]) => parseFloat(cs[k]) || 0); });
  docCanvasEl.style.setProperty("--doc-zoom", prevZoom);
  paras.forEach((p, i) => {
    p.dataset.dwbInd = "1";
    INDENT_PROPS.forEach(([, css, v], j) => {
      if (!read[i][j]) return;
      p.style.setProperty(v, `${read[i][j]}px`);
      p.style.setProperty(css, `calc(var(${v}) * var(--dwb-ik, 1))`);
    });
  });
}

// Zmiana poziomu listy aktualizuje klasę docx-preview od razu, żeby Tab dawał natychmiastową
// odpowiedź. W widoku mobilnym poprzedni poziom był jednak już zapisany jako style inline przez
// softenReflowIndents, więc nowa klasa nie mogła zmienić jego margin-left. Odsłaniamy reguły
// nowego poziomu, a następnie ponownie zapamiętujemy je jako wcięcia reflow.
function refreshMobileReflowIndent(p) {
  if (!p || !shouldUseMobileReflow()) return;
  const host = p.closest?.(".docx-preview-host");
  if (!host) return;
  INDENT_PROPS.forEach(([, css, variable]) => {
    p.style.removeProperty(css);
    p.style.removeProperty(variable);
  });
  delete p.dataset.dwbInd;
  softenReflowIndents(host);
}

// ── miejsce w dokumencie (akapit u góry) — na zmianę widoku i obrót ────────────
// Zmiana zoomu przyciskiem / suwakiem / „Dopasuj” zostaje w tym samym miejscu dokumentu,
// jak w Wordzie (gest palcami trzyma punkt pod palcami sam — pinch-zoom.js). W poziomie
// trzymamy środek widoku.
function keepPlaceWhile(change, anchor = captureScrollAnchorNow()) {
  const vp = docViewportEl;
  const cx = vp && vp.scrollWidth > vp.clientWidth ? (vp.scrollLeft + vp.clientWidth / 2) / vp.scrollWidth : null;
  change();
  if (!vp) return;
  if (anchor && typeof restoreDocScrollAnchor === "function") restoreDocScrollAnchor(anchor);
  if (cx != null && vp.scrollWidth > vp.clientWidth) vp.scrollLeft = cx * vp.scrollWidth - vp.clientWidth / 2;
}

function captureScrollAnchorNow() {
  const vp = docViewportEl;
  if (!vp || vp.scrollTop < 1 || typeof captureDocScrollAnchor !== "function") return null;
  return captureDocScrollAnchor();
}

function trackScrollAnchor() {
  if (!docViewportEl) return;
  let timer = 0;
  window.addEventListener("resize", () => { lastResizeAt = performance.now(); }, { capture: true, passive: true });
  docViewportEl.addEventListener("scroll", () => {
    // przewinięcie wymuszone przez nowy układ (obrót, węższe okno) to nie wybór użytkownika
    if (performance.now() - lastResizeAt < 500 || rootEl.classList.contains("is-pinching")) return;
    clearTimeout(timer);
    timer = setTimeout(() => {
      if (performance.now() - lastResizeAt < 500) return;
      lastScrollAnchor = captureScrollAnchorNow();
    }, 120);
  }, { passive: true });
}

let _docReflowObserver = null;
let _refitRaf = 0;
function ensureMobileReflowObserver() {
  if (!docViewportEl || _docReflowObserver) return;
  let boxRaf = 0;
  let reflowRaf = 0;
  let lastObsW = docViewportEl.clientWidth || 0;
  _docReflowObserver = new ResizeObserver((entries) => {
    const w = entries[entries.length - 1]?.contentRect?.width ?? (docViewportEl.clientWidth || 0);
    // Zmiana samej wysokości (np. chowanie wstążki) nie wpływa na szerokość stron ani łamanie wierszy —
    // pomijamy ją, żeby przy 100+ stronach animacja wstążki nie mierzyła całego dokumentu co klatkę.
    if (Math.abs(w - lastObsW) < 1) return;
    lastObsW = w;
    if (shouldUseMobileReflow()) {
      // w następnej klatce — przebudowa w środku obserwatora wracała jako kolejna zmiana rozmiaru
      // („ResizeObserver loop completed with undelivered notifications” w Safari, np. po wczytaniu obrazu)
      if (!reflowRaf) reflowRaf = requestAnimationFrame(() => {
        reflowRaf = 0;
        const host = docCanvasEl?.querySelector(".docx-preview-host");
        if (host && shouldUseMobileReflow()) applyMobileReflowLayout(host);
        syncPageScaleBox(); // Widok mobilny z transformem: szerokość płótna = ekran / zoom
      });
      return;
    }
    // inna szerokość obszaru → płótno i obszar przewijania od nowa (w następnej klatce — patrz wyżej)
    if (!boxRaf) boxRaf = requestAnimationFrame(() => { boxRaf = 0; syncPageScaleBox(); });
    // Widok desktopowy z dopasowaniem: panel obok / węższe okno → strona dalej się mieści.
    // Próg 20 px: pasek przewijania (pojawia się po zmianie zoomu) nie rozkręca pętli.
    if (pageFitMode === "manual" || _refitRaf) return;
    if (Math.abs((docViewportEl.clientWidth || 0) - lastFitWidth) < 20) return;
    _refitRaf = requestAnimationFrame(() => { _refitRaf = 0; keepPlaceWhile(applyZoomForLayout); });
  });
  _docReflowObserver.observe(docViewportEl);
}

// Szerokość najszerszej strony + boczne odstępy obszaru, przy zoomie 100%.
function measureNaturalPageWidth() {
  const host = /** @type {HTMLElement | null} */ (docCanvasEl?.querySelector(".docx-preview-host"));
  if (!host) return 0;
  const prevZoom = docCanvasEl.style.getPropertyValue("--doc-zoom") || "1";
  docCanvasEl.style.setProperty("--doc-zoom", "1");
  let w = 0;
  host.querySelectorAll(".docx-wrapper > section.docx").forEach((s) => { w = Math.max(w, s.getBoundingClientRect().width); });
  if (!w) w = host.getBoundingClientRect().width || host.offsetWidth;
  const cs = getComputedStyle(docCanvasEl);
  const padX = (parseFloat(cs.paddingLeft) || 0) + (parseFloat(cs.paddingRight) || 0);
  docCanvasEl.style.setProperty("--doc-zoom", prevZoom);
  return w + padX;
}

function computeFitZoom() {
  if (!docViewportEl || !docCanvasEl || shouldUseMobileReflow()) return 1;
  const naturalW = measureNaturalPageWidth();
  if (!naturalW) return 1;
  const vpStyle = getComputedStyle(docViewportEl);
  const padX = (parseFloat(vpStyle.paddingLeft) || 0) + (parseFloat(vpStyle.paddingRight) || 0);
  const avail = Math.max(120, docViewportEl.clientWidth - padX - 4);
  return clampZoom(Math.floor((avail / naturalW) * 100) / 100);
}

// applyZoom (core.js) woła to po każdej zmianie zoomu
function updateZoomShellHeight(_zoom) {
  syncPageScaleBox();
}

// Widok desktopowy: płótno ma naturalny rozmiar (strona + odstępy), a na ekranie jest
// przeskalowane transformem. Obszar przewijania = rozmiar PO skalowaniu (shell). Płótno jest
// co najmniej tak szerokie, żeby po przeskalowaniu wypełniło obszar — strony zostają na środku.
function syncPageScaleBox() {
  const shell = docZoomShellEl;
  const canvas = docCanvasEl;
  if (!shell || !canvas || !docViewportEl) return;
  const host = canvas.querySelector(".docx-preview-host");
  // Widok mobilny ze skalowaniem transformem (cssZoomScalesText): płótno o szerokości ekranu / zoom
  const reflowT = shouldUseMobileReflow() && rootEl.classList.contains("dwb-zoom-transform");
  if ((shouldUseMobileReflow() && !reflowT) || !host || canvas.classList.contains("hidden")) {
    if (shell.classList.contains("is-page-scaled")) {
      shell.classList.remove("is-page-scaled");
      shell.style.width = "";
      shell.style.height = "";
      canvas.style.width = "";
    }
    return;
  }
  const z = parseFloat(canvas.style.getPropertyValue("--doc-zoom")) || 1;
  const cs = getComputedStyle(canvas);
  const padX = (parseFloat(cs.paddingLeft) || 0) + (parseFloat(cs.paddingRight) || 0);
  let pageW = 0;
  /** @type {NodeListOf<HTMLElement>} */ (host.querySelectorAll(".docx-wrapper > section.docx")).forEach((sec) => { pageW = Math.max(pageW, sec.offsetWidth); });
  const vpW = docViewportEl.clientWidth;
  const w = reflowT ? Math.floor(vpW / z) : Math.max(pageW + padX, Math.floor(vpW / z));
  if (canvas.style.width !== `${w}px`) canvas.style.width = `${w}px`;
  shell.classList.add("is-page-scaled");
  shell.style.width = `${Math.floor(w * z)}px`;
  shell.style.height = `${Math.ceil(canvas.offsetHeight * z)}px`;
}

// Wysokość obszaru przewijania = wysokość płótna (po skalowaniu) — od razu, bez czekania na
// obserwator. Przed przewinięciem na zapamiętane miejsce po zmianie wysokości (odstępy stron
// dołożone po przerysowaniu): obserwator poprawia ją dopiero klatkę później, więc przewinięcie
// lądowało na dole starego, krótszego obszaru — przy końcu dokumentu widok uciekał o strony
// w górę (Enter/Backspace w pustym punkcie listy, zgłoszenie 2026-10-05).
function syncPageScaleHeightNow() {
  const shell = docZoomShellEl;
  if (!shell?.classList.contains("is-page-scaled") || !docCanvasEl) return;
  const z = parseFloat(docCanvasEl.style.getPropertyValue("--doc-zoom")) || 1;
  const h = `${Math.ceil(docCanvasEl.offsetHeight * z)}px`;
  if (shell.style.height !== h) shell.style.height = h;
}

// Wysokość płótna zmienia się sama (pisanie, obrazy, przebudowa) — obszar przewijania za nią.
let _pageBoxObserver = null;
function ensurePageBoxObserver() {
  if (!docCanvasEl || _pageBoxObserver) return;
  // w następnej klatce, nie w środku obserwatora — inaczej zmiana obszaru (pasek przewijania)
  // wraca jako kolejna zmiana rozmiaru w tej samej klatce („ResizeObserver loop” w Safari)
  let raf = 0;
  _pageBoxObserver = new ResizeObserver(() => {
    if (raf) return;
    raf = requestAnimationFrame(() => {
      raf = 0;
      syncPageScaleHeightNow();
    });
  });
  _pageBoxObserver.observe(docCanvasEl);
}

function syncZoomFitButtonState() {
  if (!zoomFitBtnEl) return;
  const mobile = shouldUseMobileReflow();
  const active = mobile ? Math.abs(reflowScale - 1) < 0.005 : pageFitMode === "fit";
  zoomFitBtnEl.classList.toggle("primary", active);
  zoomFitBtnEl.setAttribute("aria-pressed", active ? "true" : "false");
  zoomFitBtnEl.dataset.hintPl = mobile ? "Tekst w zwykłej wielkości (dopasowany do ekranu)" : "Dopasuj stronę do szerokości";
  zoomFitBtnEl.dataset.hintEn = mobile ? "Text at normal size (fitted to the screen)" : "Fit the page to the width";
}

// Widok mobilny: tekst wraca do 100%. Widok desktopowy: strona dokładnie na szerokość.
function applyFitToWidth() {
  docZoomManualSeq++;
  if (shouldUseMobileReflow()) reflowScale = 1;
  else pageFitMode = "fit";
  keepPlaceWhile(applyZoomForLayout);
  syncZoomFitButtonState();
}

function resetZoomTo100() {
  docZoomManualSeq++;
  if (shouldUseMobileReflow()) reflowScale = 1;
  else { pageFitMode = "manual"; pageZoom = 1; }
  keepPlaceWhile(applyZoomForLayout);
  syncZoomFitButtonState();
}

function getPageFitMode() {
  return pageFitMode;
}

function getDocZoomManualSeq() {
  return docZoomManualSeq;
}

function restoreAutoEditFit(mode) {
  if (shouldUseMobileReflow()) return;
  pageFitMode = mode === "auto" ? "auto" : "fit";
  keepPlaceWhile(applyZoomForLayout);
  syncZoomFitButtonState();
}

// Zsunięcie palców poniżej dołu Widoku mobilnego (pinch-zoom.js): strony, cała szerokość
// kartki na ekranie — jak oddalenie do całej strony. To zwykły wybór widoku (pamiętany).
function switchToPagesFromPinch() {
  pageFitMode = "auto";
  const res = setViewLayoutPref("desktop");
  if (typeof toast === "function") {
    toast(t("viewLayoutDesktop"), "info", {
      action: t("viewLayoutMobile"),
      onAction: () => setViewLayoutPref("mobile"),
    });
  }
  return res;
}

function syncMobileDocZoomAfterRender() {
  appliedLayout = getViewLayout();
  lastScrollAnchor = null; // nowy podgląd (też inny plik) — miejsce zapisze następne przewinięcie
  syncZoomSliderLimits();
  syncViewportClass();
  syncMobileZoomUi();
  applyZoomForLayout();
  if (typeof dwbPageBreaks !== "undefined") dwbPageBreaks.schedule(0); // nowy podgląd / inny widok
}

// Inny zoom = inna szerokość ekranu w pikselach dokumentu: słowa w tabelach mogą się już nie mieścić (albo znów mieścić).
function refitTables() {
  if (!shouldUseMobileReflow() || reflowPref(REFLOW_TABLES_KEY)) return;
  docCanvasEl?.querySelectorAll(".docx-preview-host table").forEach(fitColumnsToWords);
  if (rootEl.classList.contains("dwb-zoom-transform")) syncPageScaleBox();
}

function onZoomSliderInput() {
  docZoomManualSeq++;
  const z = clampZoom(parseFloat(zoomLevelEl?.value) || 1);
  if (shouldUseMobileReflow()) reflowScale = z; // [PL] +/− w Widoku mobilnym skalują tekst
  else { pageZoom = z; pageFitMode = "manual"; }
  keepPlaceWhile(() => { applyZoom(); refitTables(); });
  syncZoomFitButtonState();
}

function onViewportChange() {
  syncDocViewportHeight();
  applyViewLayout({ auto: true });
  if (typeof syncSidebarHandle === "function") syncSidebarHandle();
}

function closeMobileSidebarIfOpen() {
  if (isMobileViewport() && isSidebarOpen()) setSidebarOpen(false);
}

// [PL] Dla pinch-zoom.js: jedno miejsce, gdzie gest zatwierdza nowy zoom.
function getDocZoom() {
  return shouldUseMobileReflow() ? reflowScale : parseFloat(zoomLevelEl?.value) || 1;
}

function commitDocZoom(zoom, opts = {}) {
  if (!opts?.autoEdit) docZoomManualSeq++;
  const z = clampZoom(zoom);
  if (shouldUseMobileReflow()) reflowScale = z;
  else { pageZoom = z; pageFitMode = "manual"; }
  if (zoomLevelEl) zoomLevelEl.value = String(z);
  applyZoom();
  refitTables();
  syncZoomFitButtonState();
  return z;
}

function isReflowScaled() {
  return shouldUseMobileReflow() && Math.abs(reflowScale - 1) > 0.005;
}

// ── przełącznik: panel Widok + dymek z paska (stuknięcie w procent) ──────────
const VIEW_LAYOUT_ICONS = {
  auto: '<path d="M12 3v3M12 18v3M3 12h3M18 12h3"/><circle cx="12" cy="12" r="4"/>',
  mobile: '<rect x="7" y="2.5" width="10" height="19" rx="2"/><path d="M11 18.5h2"/>',
  desktop: '<rect x="2.5" y="4" width="19" height="12" rx="1.5"/><path d="M8 20h8M12 16v4"/>',
};
const VIEW_CONTEXT_KEYS = { "touch-portrait": "viewCtxTouchPortrait", "touch-landscape": "viewCtxTouchLandscape", desktop: "viewCtxDesktop" };

function viewLayoutIcon(key) {
  return `<svg class="vl-icon" viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">${VIEW_LAYOUT_ICONS[key]}</svg>`;
}

function renderViewLayoutChoices(host) {
  if (!host) return;
  const pref = getViewLayoutPref();
  const autoNow = t(autoViewLayout() === "mobile" ? "viewLayoutMobile" : "viewLayoutDesktop");
  const desc = { auto: t("viewLayoutAutoDesc", { view: autoNow }), mobile: t("viewLayoutMobileDesc"), desktop: t("viewLayoutDesktopDesc") };
  const name = { auto: t("viewLayoutAuto"), mobile: t("viewLayoutMobile"), desktop: t("viewLayoutDesktop") };
  const hadFocus = host.contains(document.activeElement);
  host.innerHTML = "";
  const group = document.createElement("div");
  group.className = "view-layout-opts";
  group.setAttribute("role", "radiogroup");
  group.setAttribute("aria-label", t("viewLayoutLabel"));
  for (const key of VIEW_LAYOUTS) {
    const b = document.createElement("button");
    b.type = "button";
    b.className = "view-layout-opt";
    b.dataset.layout = key;
    b.setAttribute("role", "radio");
    b.setAttribute("aria-checked", String(key === pref));
    b.tabIndex = key === pref ? 0 : -1;
    b.innerHTML = `${viewLayoutIcon(key)}<span class="vl-text"><span class="vl-name"></span><span class="vl-desc"></span></span>`;
    b.querySelector(".vl-name").textContent = name[key];
    b.querySelector(".vl-desc").textContent = desc[key];
    group.append(b);
  }
  const note = document.createElement("p");
  note.className = "hint view-layout-note";
  note.textContent = t("viewLayoutRemembered", { ctx: t(VIEW_CONTEXT_KEYS[viewContext()]) });
  host.append(group, note);
  if (hadFocus) /** @type {HTMLElement | null} */ (group.querySelector('[aria-checked="true"]'))?.focus();
}

// dolny pasek przy wstążce: te same trzy widoki co w dymku, same ikony (nazwa i opis w podpowiedzi)
const viewLayoutBarEl = document.getElementById("viewLayoutBar");
function renderViewLayoutBar() {
  const host = viewLayoutBarEl;
  if (!host) return;
  const pref = getViewLayoutPref();
  const autoNow = t(autoViewLayout() === "mobile" ? "viewLayoutMobile" : "viewLayoutDesktop");
  const hadFocus = host.contains(document.activeElement);
  host.setAttribute("role", "radiogroup");
  host.setAttribute("aria-label", t("viewLayoutLabel"));
  host.replaceChildren(...VIEW_LAYOUTS.map((key) => {
    const b = document.createElement("button");
    b.type = "button";
    b.className = "view-layout-opt";
    b.dataset.layout = key;
    b.setAttribute("role", "radio");
    b.setAttribute("aria-checked", String(key === pref));
    b.tabIndex = key === pref ? 0 : -1;
    const name = t({ auto: "viewLayoutAuto", mobile: "viewLayoutMobile", desktop: "viewLayoutDesktop" }[key]);
    const tip = key === "auto" ? `${name} — ${autoNow}` : name;
    b.setAttribute("aria-label", tip);
    b.dataset.hint = "";
    b.dataset.hintPl = b.dataset.hintEn = tip;
    b.dataset.hintDelay = "0.6";
    b.innerHTML = viewLayoutIcon(key);
    return b;
  }));
  if (hadFocus) /** @type {HTMLElement | null} */ (host.querySelector('[aria-checked="true"]'))?.focus();
}

function bindViewLayoutChoices(host) {
  if (!host || host.dataset.bound) return;
  host.dataset.bound = "1";
  host.addEventListener("mousedown", (e) => e.preventDefault()); // kursor zostaje w dokumencie, można pisać dalej
  host.addEventListener("click", (e) => {
    const b = e.target.closest(".view-layout-opt");
    if (!b || !host.contains(b)) return;
    setViewLayoutPref(b.dataset.layout);
    if (viewPopEl?.contains(host)) setViewPopOpen(false); // dymek jak menu: wybór zamyka
  });
  host.addEventListener("keydown", (e) => {
    if (!["ArrowDown", "ArrowUp", "ArrowLeft", "ArrowRight"].includes(e.key)) return;
    const opts = [...host.querySelectorAll(".view-layout-opt")];
    const i = opts.indexOf(document.activeElement);
    if (i < 0) return;
    e.preventDefault();
    const next = opts[(i + (e.key === "ArrowDown" || e.key === "ArrowRight" ? 1 : -1) + opts.length) % opts.length];
    setViewLayoutPref(next.dataset.layout);
    host.querySelector(`[data-layout="${next.dataset.layout}"]`)?.focus();
  });
}

let viewPopEl = null;
function ensureViewPop() {
  if (viewPopEl) return viewPopEl;
  viewPopEl = document.createElement("div");
  viewPopEl.className = "view-pop";
  viewPopEl.id = "viewPop";
  viewPopEl.setAttribute("role", "dialog");
  viewPopEl.hidden = true;
  viewPopEl.innerHTML = '<div class="view-pop-title"></div><div class="view-pop-body"></div>';
  document.body.append(viewPopEl);
  bindViewLayoutChoices(viewPopEl.querySelector(".view-pop-body"));
  return viewPopEl;
}

function placeViewPop() {
  const btn = document.getElementById("zoomNow");
  if (!viewPopEl || !btn) return;
  const r = btn.getBoundingClientRect();
  const vw = document.documentElement.clientWidth;
  const width = Math.min(320, vw - 16);
  viewPopEl.style.width = `${width}px`;
  // pod przyciskiem, a gdy tam brak miejsca (procent na dolnym pasku — wstążka, ribbon.js) — nad nim
  const h = viewPopEl.offsetHeight;
  const up = r.bottom + 6 + h > window.innerHeight - 8 && r.top - 6 - h >= 8;
  viewPopEl.style.top = `${Math.round(up ? r.top - 6 - h : r.bottom + 6)}px`;
  viewPopEl.style.left = `${Math.round(Math.max(8, Math.min(vw - width - 8, r.left + r.width / 2 - width / 2)))}px`;
}

function setViewPopOpen(open, opts = {}) {
  const btn = document.getElementById("zoomNow");
  const pop = ensureViewPop();
  if (!open) dwbOverlays.close("view");
  else if (!dwbOverlays.open("view", () => setViewPopOpen(false))) return;
  pop.hidden = !open;
  btn?.setAttribute("aria-expanded", String(open));
  if (open) {
    syncViewLayoutUi();
    placeViewPop();
    if (opts.focus) pop.querySelector('.view-layout-opt[aria-checked="true"]')?.focus();
  } else if (opts.returnFocus) btn?.focus();
}

function syncViewLayoutUi() {
  if (viewLayoutPanelEl) renderViewLayoutChoices(viewLayoutPanelEl);
  renderViewLayoutBar();
  if (viewPopEl) {
    viewPopEl.setAttribute("aria-label", t("viewLayoutLabel"));
    viewPopEl.querySelector(".view-pop-title").textContent = t("viewLayoutLabel");
    if (!viewPopEl.hidden) renderViewLayoutChoices(viewPopEl.querySelector(".view-pop-body"));
  }
  const btn = document.getElementById("zoomNow");
  if (btn) btn.dataset.layout = getViewLayout();
  if (typeof dwbPhoneBar !== "undefined" && dwbPhoneBar?.syncView) dwbPhoneBar.syncView();
}

function initViewLayoutSwitch() {
  bindViewLayoutChoices(viewLayoutPanelEl);
  bindViewLayoutChoices(viewLayoutBarEl);
  renderViewLayoutBar();
  const btn = document.getElementById("zoomNow");
  if (!btn) return;
  btn.addEventListener("mousedown", (e) => e.preventDefault());
  btn.addEventListener("click", (e) => {
    e.stopPropagation();
    setViewPopOpen(ensureViewPop().hidden, { focus: e.detail === 0 });
  });
  document.addEventListener("pointerdown", (e) => {
    if (!viewPopEl || viewPopEl.hidden || viewPopEl.contains(/** @type {Node} */ (e.target)) || btn.contains(/** @type {Node} */ (e.target))) return;
    tapOnlyCloses(e);
    setViewPopOpen(false);
  });
  document.addEventListener("keydown", (e) => {
    if (e.key !== "Escape" || !viewPopEl || viewPopEl.hidden) return;
    e.preventDefault();
    e.stopPropagation();
    setViewPopOpen(false, { returnFocus: true });
  }, true);
  window.addEventListener("resize", () => { if (viewPopEl && !viewPopEl.hidden) placeViewPop(); }, { passive: true });
}

function initMobileDocZoom() {
  appliedLayout = getViewLayout();
  syncViewportClass();
  syncZoomSliderLimits();
  initViewLayoutSwitch();
  syncMobileZoomUi();
  if (typeof syncSidebarHandle === "function") syncSidebarHandle();

  if (zoomFitBtnEl) zoomFitBtnEl.addEventListener("click", applyFitToWidth);
  if (zoomResetBtnEl) zoomResetBtnEl.addEventListener("click", resetZoomTo100);

  ensureMobileReflowObserver();
  ensurePageBoxObserver();
  trackScrollAnchor();
  for (const mq of [MOBILE_MQ, COARSE_MQ, PORTRAIT_MQ]) mq.addEventListener("change", onViewportChange);
  window.addEventListener("orientationchange", () => setTimeout(onViewportChange, 120));
}
