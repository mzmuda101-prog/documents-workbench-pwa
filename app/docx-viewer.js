// @ts-check
// DOCX preview rendering via docx-preview (lazy-loaded global).

// Aptos (domyślny krój Word 365): na urządzeniu zwykle go nie ma — wtedy zamiennik z app.css
// (Arial/Arimo przeskalowany do szerokości Aptosa, blok doc-fonts). Gdy prawdziwy Aptos JEST
// (Office udostępnił go systemowi), dokładamy go jako ostatnią regułę rodziny „Aptos” — wygrywa
// z zamiennikiem, a size-adjust go nie dotyczy.
(function useLocalAptos() {
  if (typeof FontFace !== "function" || !document.fonts?.add) return;
  [["Aptos", "Aptos", "normal", "400"], ["Aptos Bold", "Aptos-Bold", "normal", "700"], ["Aptos Italic", "Aptos-Italic", "italic", "400"], ["Aptos Bold Italic", "Aptos-BoldItalic", "italic", "700"]]
    .forEach(([full, ps, style, weight]) => {
      new FontFace("Aptos", `local("${full}"), local("${ps}")`, { style, weight }).load().then((f) => document.fonts.add(f)).catch(() => {});
    });
})();

// Plik bez kroju (brak w:rFonts w docDefaults): tekst dostaje krój zastępczy kartki jak w Wordzie
// 365 — Aptos (app.css). Font dociągany dopiero przy pierwszym użyciu przestawiał tekst PO
// pomiarach — granice stron i powrót na to samo miejsce (zmiana widoku, gest szczypania)
// liczyły się na starych wymiarach. Wczytujemy go od razu (lokalnie, z limitem czasu).
async function loadFallbackDocFont(wrapper) {
  const span = [...wrapper.querySelectorAll("section.docx span")].find((s) => s.textContent.trim());
  if (!span || !document.fonts?.load || !/^"?Aptos/.test(getComputedStyle(span).fontFamily)) return;
  const faces = ["normal 400", "normal 700", "italic 400", "italic 700"].map((v) => document.fonts.load(`${v} 16px Aptos`, "AaĄąŻż").catch(() => null));
  await Promise.race([Promise.all(faces), new Promise((r) => setTimeout(r, 1500))]);
}

// Czcionki z dokumentu (osadzone w pliku, zamienniki Office) przeglądarka zaczyna wczytywać
// dopiero przy przeliczeniu stylów — document.fonts.ready wołane zaraz po rysowaniu kończyło się
// od razu i pomiary (podgląd wydruku) szły na kroju zastępczym: ten sam plik raz 98 %, raz 58 %
// zgodności z Wordem (word:compare, „CO-23”, 2026-10-09). Wymuszamy ułożenie i czekamy na to,
// co się wczytuje (z limitem czasu — brak kroju nie może zatrzymać podglądu).
async function waitDocFontsSettled(el, timeout = 4000) {
  if (!document.fonts || !el) return;
  void el.offsetHeight;
  // Każdą odmianę kroju użytą w dokumencie (rodzina × grubość × pochylenie, z próbką tekstu)
  // zamawiamy wprost — samo czekanie na „loading” nie wystarczało: Chrome czasem zaczynał pobierać
  // dopiero w następnej klatce, a pomiar szedł na kroju zastępczym (linijki o 1 px wyższe —
  // „CO-23”: 1 na 3 podglądy wydruku z inną zgodnością).
  const want = new Map();
  for (const sp of el.querySelectorAll("section.docx span, section.docx p")) {
    if (want.size > 60) break;
    const t = sp.firstChild?.nodeType === 3 ? sp.firstChild.data.trim() : "";
    if (!t) continue;
    const cs = getComputedStyle(sp);
    const fam = cs.fontFamily.split(",")[0].trim();
    const key = `${cs.fontStyle} ${cs.fontWeight} 16px ${fam}`;
    if (!want.has(key)) want.set(key, t.slice(0, 40));
  }
  const loads = [...want].map(([font, text]) => document.fonts.load(font, text).catch(() => null));
  const deadline = new Promise((r) => setTimeout(r, timeout));
  await Promise.race([Promise.all(loads), deadline]);
  await new Promise((r) => requestAnimationFrame(() => r(undefined)));
  const pending = [...document.fonts].filter((f) => f.status === "loading").map((f) => f.loaded.catch(() => null));
  if (pending.length) await Promise.race([Promise.all(pending), new Promise((r) => setTimeout(r, 1500))]);
  await document.fonts.ready;
  void el.offsetHeight;
}

// docx-preview tworzy adresy blob: dla obrazów i osadzonych czcionek przy każdym pełnym renderze.
// Bez ich zwolnienia kilkadziesiąt przerysowań dokumentu ze zdjęciami trzyma setki MB w pamięci.
function collectPreviewBlobUrls(root) {
  const urls = new Set();
  if (!root || typeof root.querySelectorAll !== "function") return urls;
  root.querySelectorAll('img[src^="blob:"]').forEach((el) => {
    const src = el.getAttribute("src");
    if (src) urls.add(src);
  });
  root.querySelectorAll("image").forEach((el) => {
    const href = el.getAttribute("href") || el.getAttribute("xlink:href");
    if (href?.startsWith("blob:")) urls.add(href);
  });
  root.querySelectorAll("style").forEach((el) => {
    const css = el.textContent || "";
    if (!css.includes("blob:")) return;
    const re = /url\(\s*["']?(blob:[^"')]+)["']?\s*\)/g;
    let m = re.exec(css);
    while (m) {
      urls.add(m[1]);
      m = re.exec(css);
    }
  });
  return urls;
}

/** @param {Element | Set<string>} rootOrSet @param {Set<string> | null} [keepSet] */
function revokePreviewBlobUrls(rootOrSet, keepSet = null) {
  const urls = rootOrSet instanceof Set ? rootOrSet : collectPreviewBlobUrls(rootOrSet);
  if (!urls.size) return;
  const toDrop = [];
  for (const u of urls) {
    if (!keepSet || !keepSet.has(u)) toDrop.push(u);
  }
  if (!toDrop.length) return;
  // Krótka zwłoka po odłączeniu starego DOM, żeby trwający odczyt obrazu (np. podgląd / schowek) zdążył skończyć.
  setTimeout(() => {
    for (const u of toDrop) {
      try { URL.revokeObjectURL(u); } catch (_) {}
    }
  }, 1500);
}

// Reguły stylów z pliku działają tylko w jego własnym podglądzie. Dwa dokumenty bywają w stronie naraz (otwierany rysuje się obok
// starego) i mają te same klasy: bez tego nowy mierzył się z cudzą interlinią (inna liczba stron), a stary zmieniał wygląd.
let previewSeq = 0;
function scopePreviewStyles(wrapper) {
  const own = `:where([data-dwb-css="${wrapper.dataset.dwbCss}"]) `; // :where: waga reguł bez zmian
  wrapper.querySelectorAll(":scope > style:not([data-dwb-own])").forEach((el) => {
    for (const rule of el.sheet?.cssRules || []) if (rule.type === 1 && rule.selectorText) rule.selectorText = rule.selectorText.split(",").map((s) => own + s.trim()).join(", ");
    el.dataset.dwbOwn = "1";
  });
}

// Widok mobilny łamie wiersze do szerokości ekranu: dodatek linijek z symbolami zależy od tego, w ilu linijkach stoją, więc liczymy
// go po ułożeniu marginesów i przy każdej zmianie szerokości (obrót, węższe okno), a nie raz przy rysowaniu.
/** @param {HTMLElement} wrapper */
function keepSymbolLines(wrapper) {
  addFallbackSymbolLines(wrapper);
  let width = wrapper.clientWidth;
  const ro = new ResizeObserver(() => requestAnimationFrame(() => {
    if (!wrapper.isConnected) { ro.disconnect(); return; }
    if (wrapper.clientWidth === width) return;
    width = wrapper.clientWidth;
    addFallbackSymbolLines(wrapper);
  }));
  ro.observe(wrapper);
}

// opts.pages: zawsze układ stron (podgląd wydruku rysuje osobny render także w Widoku mobilnym)
async function renderDocxPreview(bytes, container, opts = {}) {
  if (!container) return;
  revokePreviewBlobUrls(container);
  container.replaceChildren();
  const wrapper = document.createElement("div");
  wrapper.className = "docx-preview-host";
  wrapper.dataset.dwbCss = String(++previewSeq);
  container.appendChild(wrapper);

  const mobileReflow = !opts.pages && typeof shouldUseMobileReflow === "function" && shouldUseMobileReflow();
  // pola tekstowe (textboxes.js): docx-preview ich nie rysuje — wycinamy, rysujemy po ułożeniu stron
  const boxes = typeof dwbTextbox !== "undefined" ? await dwbTextbox.prepare(bytes) : null;
  if (boxes) bytes = boxes.bytes;
  const ab = bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength);
  let styled = false;
  const ownStyles = () => {
    if (!styled) {
      styled = true;
      addGenericFontFallbacks(wrapper); // brak kroju na urządzeniu → systemowy bezszeryfowy/szeryfowy z prawdziwym pogrubieniem
      applyRunDefaultsToParagraphs(wrapper); // pusty / nowy akapit: krój i rozmiar dokumentu, nie aplikacji
      lowerTableStylePrecedence(wrapper); // styl akapitu wygrywa ze stylem tabeli (kolejność Worda)
    }
    scopePreviewStyles(wrapper);
  };
  // od razu po wstawieniu stylów do strony, przed pierwszą klatką: obrazy i kroje pliku wczytują się jeszcze chwilę
  const watch = new MutationObserver(ownStyles);
  watch.observe(wrapper, { childList: true });
  await window.docx.renderAsync(ab, wrapper, null, {
    className: "docx",
    inWrapper: true,
    ignoreWidth: mobileReflow,
    ignoreHeight: mobileReflow,
    ignoreFonts: false,
    breakPages: !mobileReflow,
    renderHeaders: true,
    renderFooters: true, // Widok mobilny: schowana CSS-em, opcja w panelu Widok (syncReflowOptions)
    renderFootnotes: true,
    renderEndnotes: true,
    // blob: bez narzutu Base64 (+33%), ale stare adresy zwalniamy w revokePreviewBlobUrls przy każdej podmianie DOM
    useBase64URL: false,
    // w:altChunk = HTML z pliku w ramce srcdoc (ten sam origin) — nie wykonujemy cudzego HTML (audyt 6.11)
    renderAltChunks: false,
    dwbAltHeaderFooter: !!opts.altHeaderFooter, // strony i wydruk: wszystkie wersje nagłówka/stopki (łatka 23)
  });
  watch.disconnect();
  ownStyles();
  fixMathRuns(wrapper); // równania: litery/liczby/znaki zamiast <ms> o stałym rozmiarze
  applyContextualSpacing(wrapper); // listy bez odstępów między punktami (styl „Akapit z listą”)
  applyCellAutospacing(wrapper); // odstęp automatyczny (Normal (Web)) zdjęty na brzegach komórki tabeli (Word)
  if (!mobileReflow) applyParagraphBorders(wrapper); // ramka akapitu: pole z grupy, grubość + odstęp od tekstu (Word); widok mobilny skaluje wcięcia sam
  applyWordSuperscripts(wrapper); // indeksy: 2/3 rozmiaru w dół do pół punktu (Word)
  addTrailingBreakLines(wrapper); // Shift+Enter na końcu akapitu = jeszcze jedna linijka (Word)
  await loadFallbackDocFont(wrapper); // plik bez kroju: zamiennik wczytany przed pomiarami
  fixDocxBulletRendering(wrapper);
  if (typeof dwbListNum !== "undefined") await dwbListNum.apply(wrapper, bytes); // numery list jak w Wordzie
  await restoreSoftHyphens(wrapper, bytes); // miękkie dywizy Worda (<w:softHyphen/> → U+00AD w DOM)
  fixPageAnchoredDrawings(wrapper);
  await applyImageAltTexts(wrapper, bytes); // wp:docPr descr → <img alt> (okienko ALT, czytniki, podgląd, linki)
  applyJustifySpaceCompression(wrapper); // wyjustowane: łamanie jak Word (spacja ściskana o ¼)
  applyWordLineMetrics(wrapper); // odstępy między wierszami jak w Wordzie (też granice stron)
  zeroWhitespaceRuns(wrapper); // spacje/tabulatory bez tekstu nie podnoszą linijki (Word)
  if (!mobileReflow) addFallbackSymbolLines(wrapper); // ✓ ✗ ＋ — linijka w wysokości kroju zastępczego Worda (po zerowaniu spacji); widok mobilny: keepSymbolLines niżej
  hangTrailingSpaces(wrapper); // spacje na końcu akapitu do prawej/środka za marginesem (Word)
  if (!mobileReflow) {
    applyMergedCellFirstLine(wrapper); // scalenie w pionie: 1. wiersz ≥ pierwsza linijka (Word)
    addCellMarginsToRowMinimum(wrapper); // marginesy komórek ponad minimum wysokości wiersza (Word)
    addTableBorderHeights(wrapper, !opts.pages); // linie tabeli ponad wysokość wiersza (Word)
    applyLegacyTableIndent(wrapper, await docxCompatMode(bytes)); // wcięcie tabeli do tekstu komórki w starszym trybie zgodności (Word)
    applySectionStartSpacing(wrapper); // odstęp „przed” na początku sekcji minus „po” z poprzedniej strony (Word)
    positionAnchoredDrawings(wrapper); // logotypy / zdjęcia z oblewaniem — miejsce jak w Wordzie (po układzie akapitów)
    applyScreenLastLines(wrapper); // ostatnia linijka wyjustowanego: zwykłe spacje (Word), już po oblewaniu obrazów
  }
  if (mobileReflow) markReflowBlankTabs(wrapper); // linie do wpisywania widoczne też na telefonie
  if (!mobileReflow) {
    layoutTabStops(wrapper); // tabulatory na pozycjach z akapitu (spis treści, formularze)
    // Czcionki osadzone w pliku (np. z PDF) docx-preview wczytuje z opóźnieniem — po ich
    // dojściu szerokości tekstu się zmieniają: liczymy tabulatory jeszcze raz.
    if (document.fonts) {
      const again = () => {
        if (!wrapper.isConnected) return;
        applyJustifySpaceCompression(wrapper);
        if (typeof relayoutSectionWrapsInHost === "function") relayoutSectionWrapsInHost(wrapper);
        layoutTabStops(wrapper);
        hangTrailingSpaces(wrapper);
        applyScreenLastLines(wrapper);
      };
      document.fonts.ready.then(again).catch(() => {});
      let t = 0;
      const onDone = () => { clearTimeout(t); t = setTimeout(again, 60); };
      document.fonts.addEventListener("loadingdone", onDone);
      setTimeout(() => document.fonts.removeEventListener("loadingdone", onDone), 8000);
    }
  }
  if (mobileReflow && typeof applyMobileReflowLayout === "function") applyMobileReflowLayout(wrapper);
  if (mobileReflow) keepSymbolLines(wrapper);
  if (boxes) dwbTextbox.render(wrapper, boxes, { reflow: mobileReflow });
  watchParagraphLayout(wrapper); // Edycja: nowe/usunięte akapity → odstępy list i puste akapity od nowa
}
