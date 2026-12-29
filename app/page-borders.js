// page-borders.js — obramowanie strony (w:pgBorders): odczyt z sekcji i położenie ramki na kartce. Jedno miejsce
// dla Edycji i Czytania (page-breaks.js), wydruku i PDF (print-preview.js) i okienka (compose-ui.js).
//
// Położenie zmierzone w prawdziwym Wordzie (tools/word-oracle/probe-page-borders.js):
//   „od strony” — zewnętrzna krawędź linii stoi w odległości w:space od krawędzi kartki, linia rośnie do środka;
//   „od tekstu” — wewnętrzna krawędź stoi w:space przed polem tekstu (z nagłówkiem / stopką: przed nimi, chyba że
//   plik ma w:bordersDoNotSurroundHeader / Footer), linia rośnie na zewnątrz;
//   cień — czarny pas grubości całej linii z prawej i z dołu; „od strony” ramka odsuwa się o niego od krawędzi;
//   bok bez linii — sąsiednie linie dochodzą do krawędzi kartki („od strony”) albo do pola tekstu („od tekstu”).

/** @typedef {"top" | "left" | "bottom" | "right"} PageSide */
/** @typedef {{ val: string, sz: number, space: number, color: string, shadow: boolean, art: boolean }} PageBorderSide */
/** @typedef {{ display: string, from: "page" | "text", back: boolean, sides: Partial<Record<PageSide, PageBorderSide>>, n?: number }} PageBorders */
/** @typedef {{ top: number, right: number, bottom: number, left: number }} Insets */

const dwbPageBorders = (() => {
  const PX_PER_PT = 96 / 72;
  /** @type {PageSide[]} */
  const SIDES = ["top", "left", "bottom", "right"]; // kolejność z OOXML
  // Style linii Worda → najbliższa linia CSS i ile grubości w:sz zajmuje całość. Wszystko spoza listy to ramka artystyczna.
  // shortcut: potrójne, falowane i kreska-kropka są przybliżone; dokładniej dopiero, gdy trafi się taki plik.
  /** @type {Record<string, [string, number]>} */
  const LINES = {
    single: ["solid", 1], thick: ["solid", 1], double: ["double", 3], dotted: ["dotted", 1], dashed: ["dashed", 1],
    dotDash: ["dashed", 1], dotDotDash: ["dashed", 1], dashSmallGap: ["dashed", 1], dashDotStroked: ["dashed", 1],
    wave: ["solid", 1], doubleWave: ["double", 3], triple: ["double", 5], threeDEmboss: ["solid", 1], threeDEngrave: ["solid", 1],
    outset: ["solid", 1], inset: ["solid", 1],
  };
  for (const a of ["thinThick", "thickThin", "thinThickThin"]) for (const b of ["Small", "Medium", "Large"]) LINES[`${a}${b}Gap`] = ["double", 3];

  /** @param {Element} el @param {string} name */
  const attr = (el, name) => el.getAttributeNS(el.namespaceURI, name) || "";
  /** @param {string} v */
  const on = (v) => !!v && !/^(0|false|off)$/i.test(v);

  const hex = (/** @type {string} */ v) => (/^[0-9a-f]{6}$/i.test(v) ? v.toUpperCase() : "auto"); // pliki bywają z małymi literami
  /** Ustawienia z elementu w:pgBorders; null = sekcja bez ramki. @param {Element | null | undefined} el @returns {PageBorders | null} */
  function read(el) {
    if (!el) return null;
    /** @type {PageBorders} */
    const out = { display: attr(el, "display") || "allPages", from: attr(el, "offsetFrom") === "page" ? "page" : "text", back: attr(el, "zOrder") === "back", sides: {} };
    for (const s of SIDES) {
      const c = [...el.childNodes].find((n) => /** @type {Element} */ (n).localName === s);
      const val = c ? attr(/** @type {Element} */ (c), "val") : "";
      if (!c || !val || val === "nil" || val === "none") continue;
      const b = /** @type {Element} */ (c);
      out.sides[s] = { val, sz: parseInt(attr(b, "sz"), 10) || 4, space: parseInt(attr(b, "space"), 10) || 0, color: hex(attr(b, "color")), shadow: on(attr(b, "shadow")), art: !LINES[val] };
    }
    return Object.keys(out.sides).length ? out : null;
  }
  // Znacznik na <article> sekcji (docx-preview, łatka 33). `n` odróżnia sekcje o tej samej ramce.
  let serial = 0;
  /** @param {Element} el */
  function stamp(el) {
    const b = read(el);
    return b ? JSON.stringify({ ...b, n: ++serial }) : "";
  }
  /** @param {Element | null | undefined} article @returns {PageBorders | null} */
  function ofArticle(article) {
    const raw = /** @type {HTMLElement | null | undefined} */ (article)?.dataset.dwbPgb;
    return raw ? JSON.parse(raw) : null;
  }

  /** Czy ramka jest na tej stronie sekcji. @param {PageBorders | null} b @param {boolean} first */
  const shownOn = (b, first) => !!b && (b.display === "firstPage" ? first : b.display !== "notFirstPage" || !first);
  /** @param {PageBorders | null | undefined} b */
  const hasArt = (b) => !!b && Object.values(b.sides).some((s) => s.art);

  /** Grubość całej linii boku w px (podwójna: dwie kreski i przerwa; CSS rysuje je dopiero od 3 px). @param {PageBorderSide | undefined} s */
  function thick(s) {
    if (!s || s.art) return 0;
    const [css, k] = LINES[s.val] || ["solid", 1];
    return Math.max(css === "double" ? 3 : 0, s.sz / 8 * k * PX_PER_PT);
  }

  /**
   * Odległości zewnętrznych krawędzi ramki od krawędzi kartki (px).
   * @param {PageBorders} b
   * @param {Insets} text pole, które obejmuje ramka „od tekstu”: tekst strony, a z nagłówkiem / stopką także one
   * @returns {Insets}
   */
  function insets(b, text) {
    /** @type {Insets} */
    const out = { top: 0, right: 0, bottom: 0, left: 0 };
    for (const k of SIDES) {
      const s = b.sides[k];
      const gap = s ? s.space * PX_PER_PT : 0;
      if (b.from === "page") out[k] = s && !s.art ? gap + (s.shadow ? thick(s) : 0) : 0;
      else out[k] = Math.max(0, text[k] - gap - thick(s));
    }
    return out;
  }

  /**
   * Ramka jednej strony: sam rysunek, bez wpływu na układ, tekst i zapis. null = nic do narysowania.
   * @param {PageBorders | null} b
   * @param {{ top: number, height: number, text: Insets, seamTop?: boolean, seamBottom?: boolean, openTop?: boolean, openBottom?: boolean }} page
   *   top / height — strona w kartce; seamTop / seamBottom — tu strona jest przecięta („Ukryj biały obszar”), więc ramka
   *   sięga do przecięcia; openTop / openBottom — bez linii w poprzek, bo ta sama ramka idzie dalej na sąsiedniej stronie
   * @returns {HTMLDivElement | null}
   */
  function frame(b, page) {
    if (!b || !SIDES.some((s) => thick(b.sides[s]))) return null;
    const at = insets(b, page.text);
    if (page.seamTop) at.top = 0;
    if (page.seamBottom) at.bottom = 0;
    const el = document.createElement("div");
    el.className = "dwb-page-frame";
    el.setAttribute("aria-hidden", "true");
    const px = (/** @type {number} */ v) => `${Math.round(v * 100) / 100}px`;
    Object.assign(el.style, { top: px(page.top + at.top), left: px(at.left), right: px(at.right), height: px(page.height - at.top - at.bottom), zIndex: b.back ? "-1" : "1" });
    for (const k of SIDES) {
      const s = b.sides[k];
      if (!s || s.art || k === "top" && page.openTop || k === "bottom" && page.openBottom) continue;
      const color = s.color === "auto" ? "#000" : `#${s.color}`;
      el.style.setProperty(`border-${k}`, `${px(thick(s))} ${(LINES[s.val] || ["solid"])[0]} ${color}`);
    }
    const shade = (/** @type {PageBorderSide | undefined} */ s) => (s?.shadow ? thick(s) : 0);
    const right = shade(b.sides.right), bottom = page.openBottom ? 0 : shade(b.sides.bottom);
    if (right || bottom) el.style.boxShadow = `${px(right)} ${px(bottom)} 0 #000`;
    return el;
  }

  /** Czy któraś linia leży bliżej krawędzi kartki niż `zone` px (tam większość drukarek nie drukuje). @param {PageBorders | null} b @param {Insets} text @param {number} zone */
  function nearEdge(b, text, zone) {
    if (!b) return false;
    const at = insets(b, text);
    return SIDES.some((k) => { const s = b.sides[k]; return !!s && !s.art && at[k] - (s.shadow && (k === "right" || k === "bottom") ? thick(s) : 0) < zone - 0.5; });
  }

  return { SIDES, LINES, PX_PER_PT, read, stamp, ofArticle, shownOn, hasArt, frame, nearEdge };
})();
