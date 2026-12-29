// Post-render fixes for docx-preview output (Symbol bullets, visual tofu, etc.).

// Cały podgląd (wszystkie strony/sekcje). Dawniej poprawki list brały tylko PIERWSZĄ sekcję —
// listy od drugiej strony (podział strony / sekcji, PDF → DOCX) zostawały nienaprawione.
function getPreviewRoot(host) {
  const root = host?.querySelector?.(".docx-preview-host") || host;
  return root?.querySelector(".docx-wrapper") || root;
}

function isNumberedListMarker(beforeStyle) {
  const content = beforeStyle?.content || "";
  return content.includes("counter(");
}

function isImageBullet(beforeStyle) {
  const bg = beforeStyle?.backgroundImage || "";
  return bg && bg !== "none";
}

function usesLegacyBulletFont(beforeStyle) {
  const font = beforeStyle?.fontFamily || "";
  return /Symbol|Wingdings|Webdings|MT Extra|Marlett/i.test(font);
}

function fixDocxBulletRendering(host) {
  const section = getPreviewRoot(host);
  if (!section) return 0;
  let fixed = 0;
  section.querySelectorAll('p[class*="docx-num-"]').forEach((p) => {
    const paraStyle = getComputedStyle(p);
    if (paraStyle.display !== "list-item") return;
    const before = getComputedStyle(p, "::before");
    if (isImageBullet(before)) return;

    // Jak w Wordzie: numer / punktor na początku wcięcia wiszącego, tekst (po tabulatorze) ZAWSZE
    // na lewym wcięciu. docx-preview pisał „1.\t” w tekście, a tabulator zwijał się do spacji —
    // tekst punktu zaczynał się kilka-kilkanaście px za wcześnie (listy z Worda i z PDF → DOCX).
    // Znacznik wychodzi z biegu tekstu (absolutnie) — kursor przy edycji stoi na początku tekstu.
    const hang = -(parseFloat(paraStyle.textIndent) || 0);
    if (hang > 0.5 && before.content !== "none" && !usesLegacyBulletFont(before)) {
      p.classList.add("dwb-list-hang");
      p.style.setProperty("--dwb-hang", `${hang}px`);
      fixed++;
      return;
    }

    if (isNumberedListMarker(before)) {
      p.classList.add("docx-list-numbered-fixed");
      fixed++;
      return;
    }
    if (!usesLegacyBulletFont(before) && before.content === "none") return;

    const levelMatch = p.className.match(/docx-num-\d+-(\d+)/);
    const level = levelMatch ? parseInt(levelMatch[1], 10) : 0;
    p.classList.add("docx-bullet-fixed", `docx-bullet-l${level % 3}`);
    // punktor na POCZĄTKU wysunięcia (lewe wcięcie − wysunięcie), jak w Wordzie — znacznik listy
    // przeglądarki (::marker) stał tuż przed tekstem, ~11 px za daleko w prawo (stopka podania:
    // Word 18 px od marginesu, u nas 29 px)
    if (hang > 0.5) {
      p.classList.add("dwb-bullet-hang");
      p.style.setProperty("--dwb-hang", `${hang}px`);
    }
    fixed++;
  });
  return fixed;
}

function auditDocxVisualIssues(host) {
  const section = getPreviewRoot(host);
  const issues = [];
  if (!section) return { issues, bulletsFixed: 0, brokenBullets: 0, numberedFixed: 0 };

  let brokenBullets = 0;
  let bulletsFixed = 0;
  let numberedFixed = 0;
  section.querySelectorAll('p[class*="docx-num-"]').forEach((p) => {
    const before = getComputedStyle(p, "::before");
    if (isImageBullet(before)) return;

    if (isNumberedListMarker(before)) {
      if (p.classList.contains("docx-list-numbered-fixed")) {
        numberedFixed++;
        const ti = parseFloat(getComputedStyle(p).textIndent) || 0;
        if (ti < 0) issues.push({ type: "numbered-indent", className: p.className, textIndent: ti });
      }
      return;
    }

    if (!usesLegacyBulletFont(before) && before.content === "none") return;
    if (p.classList.contains("docx-bullet-fixed")) {
      bulletsFixed++;
      const ti = parseFloat(getComputedStyle(p).textIndent) || 0;
      if (ti < 0) issues.push({ type: "bullet-indent", className: p.className, textIndent: ti });
      return;
    }
    brokenBullets++;
    issues.push({
      type: "bullet-tofu",
      className: p.className,
      font: before.fontFamily,
      content: before.content,
    });
  });

  return { issues, bulletsFixed, brokenBullets, numberedFixed };
}

// Odstęp między wierszami jak w Wordzie. W Wordzie „1,15” (w:spacing line=276 auto) znaczy
// 1,15 × NATURALNA wysokość wiersza czcionki (dla Arial ok. 1,15 em, Calibri 1,22 em), a
// docx-preview pisze `line-height: 1.15` = 1,15 em — wiersze wychodziły o kilka procent
// ciaśniej, a do tego akapit miał 16 px dziedziczone z aplikacji, więc jego „strut” narzucał
// 18,4 px niezależnie od liter (Arial 11 pt w Wordzie ≈ 19,3 px). Skutek: strona mieściła
// więcej tekstu niż w Wordzie, granice stron (page-breaks.js) wypadały za późno.
// Poprawka: akapit dostaje wielkość liter swojego pierwszego fragmentu tekstu (jak znak
// akapitu w Wordzie) i line-height = mnożnik × współczynnik czcionki. Dokładny odstęp
// (exact/atLeast, w pt) zostaje bez zmian — rozpoznajemy go po tym, że NIE skaluje się
// z wielkością liter.
const WORD_LINE_FACTORS = {
  arial: 1.149, helvetica: 1.149, "liberation sans": 1.149, "arial narrow": 1.149,
  calibri: 1.2207, "calibri light": 1.2207, cambria: 1.1724, aptos: 1.2, "aptos display": 1.2,
  "times new roman": 1.149, times: 1.149, georgia: 1.1362, garamond: 1.12, "book antiqua": 1.17,
  verdana: 1.2153, tahoma: 1.2075, "segoe ui": 1.33, "trebuchet ms": 1.1641,
  "courier new": 1.1328, consolas: 1.1709, "century gothic": 1.2251,
};

// Obrazy zakotwiczone do STRONY (łatka w vendor-libs: position:absolute, „za tekstem” = z-index −1)
// przenosimy wprost do strony: w komórce tabeli czy akapicie z position:relative liczyłyby się
// od tamtego elementu, nie od rogu kartki.
function fixPageAnchoredDrawings(host) {
  const root = host?.querySelector?.(".docx-wrapper") || host;
  if (!root) return 0;
  let moved = 0;
  root.querySelectorAll("section.docx").forEach((section) => {
    section.querySelectorAll("div").forEach((d) => {
      if (d.style.position !== "absolute" || d.parentElement === section) return;
      if (!d.querySelector("img")) return;
      d.classList.add("dwb-page-anchor");
      const anchorP = d.closest("p") || d.parentElement;
      d.__dwbAnchorP = anchorP; // akapit kotwicy — strona obrazu w druku i relayout
      d.__dwbBaseTop = cssLengthPx(d.style.top) ?? 0;
      let ancMeta = null;
      try { if (d.dataset.dwbAnchor) ancMeta = JSON.parse(d.dataset.dwbAnchor); } catch (_) { ancMeta = null; }
      if (!d.style.zIndex || d.style.zIndex === "auto") d.style.zIndex = ancMeta?.b ? "-1" : "1";
      if (!section.style.isolation) section.style.isolation = "isolate";
      // Znacznik kolejności w akapicie: docImageTargets zachowuje dokładne nth jak w XML
      if (d.parentElement && anchorP?.tagName === "P") {
        const slot = document.createElement("span");
        slot.className = "dwb-anchor-slot";
        slot.hidden = true;
        slot.setAttribute("aria-hidden", "true");
        slot.__dwbAnchorEl = d;
        d.parentElement.insertBefore(slot, d);
      }
      section.insertBefore(d, section.firstChild);
      moved++;
    });
  });
  return moved;
}

// Opis alternatywny obrazu (wp:docPr descr / title, pic:cNvPr descr) oraz flaga dekoracyjności
// (adec:decorative): docx-preview ich nie przenosi na <img alt>, przez co okienko ALT otwierało się
// puste, a czytniki ekranu, podgląd pełnoekranowy i linki do obrazów nie widziały opisu z pliku.
async function applyImageAltTexts(host, bytes) {
  if (!host || !bytes || typeof getDocumentXmlDom !== "function" || typeof docImageTargets !== "function" || typeof composeImageRuns !== "function") return 0;
  const targets = docImageTargets(host);
  if (!targets.length) return 0;
  const doc = await getDocumentXmlDom(bytes).catch(() => null);
  if (!doc) return 0;
  const xParas = collectParagraphElements(doc.documentElement, "all");
  const WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
  const PIC = "http://schemas.openxmlformats.org/drawingml/2006/picture";
  let n = 0;
  targets.forEach(({ img, paraIndex, nth }) => {
    const xmlP = xParas[paraIndex];
    const run = xmlP ? composeImageRuns(xmlP)[nth] : null;
    if (!run) return;
    const docPr = run.getElementsByTagNameNS(WP, "docPr")[0];
    const cNvPr = run.getElementsByTagNameNS(PIC, "cNvPr")[0];
    const decorative = !!docPr && [...docPr.getElementsByTagName("*")].some((el) => el.localName === "decorative" && /^(1|true)$/.test(el.getAttribute("val") || ""));
    const descr = (docPr?.getAttribute("descr") || cNvPr?.getAttribute("descr") || docPr?.getAttribute("title") || cNvPr?.getAttribute("title") || "").trim();
    if (decorative) {
      img.setAttribute("alt", "");
      img.setAttribute("aria-hidden", "true");
      img.dataset.dwbDecorative = "1";
      n++;
    } else if (descr) {
      img.setAttribute("alt", descr);
      img.removeAttribute("aria-hidden");
      delete img.dataset.dwbDecorative;
      n++;
    }
  });
  return n;
}

// Tabulatory jak w Wordzie: docx-preview rysuje każdy tabulator jako stałą spację, a łatka w
// vendor-libs zostawia na <span class="docx-tab"> pozycje tabulatorów akapitu. Tu liczymy
// szerokość każdego: lewy (do pozycji), prawy/środkowy (tekst za nim kończy się/centruje na
// pozycji), domyślna siatka co data-dt pt, wcięcie wiszące = ukryty tabulator (punktory).
// Wypełnienie kropkami/kreską (spis treści, „Miejscowość: ……”). Współrzędne bez skali widoku
// (powiększenie robi transform). Przebiegi: najpierw wszystkie 1. tabulatory akapitów, potem 2.…
// — jedno przeliczenie układu na przebieg, nie na każdy tabulator.
// Widok mobilny (tekst do szerokości telefonu) nie liczy pozycji tabulatorów, więc linia do wpisywania
// („recover ________ energy”, arkusze z PDF) znikała — zostawała pusta przerwa. Tabulator, którego
// akapit ma tylko tabulatory z podkreśleniem, dostaje linię o stałej szerokości.
function markReflowBlankTabs(host) {
  const root = host?.querySelector?.(".docx-wrapper") || host;
  if (!root) return 0;
  let n = 0;
  for (const sp of root.querySelectorAll("span.docx-tab")) {
    let stops = [];
    try { stops = JSON.parse(sp.dataset.stops || "[]").filter(([, , style]) => style !== "clear"); } catch (_) { stops = []; }
    if (!stops.length || !stops.every(([, leader]) => leader === "underscore")) continue;
    sp.style.display = "inline-block";
    sp.style.width = "5em";
    sp.style.overflow = "hidden"; // jak w layoutTabStops: dół pola = linia bazowa (CSS .docx-tab-laid)
    if (sp.textContent !== "\u00a0") sp.innerHTML = "&nbsp;";
    sp.classList.add("docx-tab-laid", "tab-line");
    n++;
  }
  return n;
}

function layoutTabStops(host) {
  const root = host?.querySelector?.(".docx-wrapper") || host;
  if (!root) return 0;
  const spans = [...root.querySelectorAll("span.docx-tab")];
  if (!spans.length) return 0;
  const byPara = new Map();
  for (const sp of spans) {
    const p = sp.closest("p");
    if (!p) continue;
    if (!byPara.has(p)) byPara.set(p, []);
    byPara.get(p).push(sp);
  }
  const PX2PT = 0.75;
  // ponowne liczenie (np. po dojściu czcionki): najpierw zerujemy szerokości — tabulator z
  // poprzedniego liczenia mógł zepchnąć resztę wiersza do nowej linijki i stamtąd byśmy mierzyli
  for (const sp of spans) if (sp.classList.contains("docx-tab-laid")) sp.style.width = "0pt";
  let done = 0;
  for (let pass = 0; ; pass++) {
    const jobs = [];
    for (const [p, list] of byPara) if (list[pass]) jobs.push([p, list[pass], list[pass + 1] || null]);
    if (!jobs.length || pass > 40) break;
    // odczyt
    const plans = jobs.map(([p, sp, next]) => {
      const pr = p.getBoundingClientRect();
      const scale = p.offsetWidth ? pr.width / p.offsetWidth : 1;
      if (!scale) return null;
      const cs = getComputedStyle(p);
      const ml = parseFloat(cs.marginLeft) || 0, pl = parseFloat(cs.paddingLeft) || 0;
      const originPx = pr.left - ml * scale;
      const r = sp.getBoundingClientRect();
      const x = ((r.left - originPx) / scale) * PX2PT;
      const indent = (ml + pl) * PX2PT;
      const hanging = (parseFloat(cs.textIndent) || 0) < -0.5;
      let stops = [];
      try {
        stops = JSON.parse(sp.dataset.stops || "[]").map(([pos, leader, style]) => ({ pos, leader, style }));
      } catch (_) { stops = []; }
      stops = stops.filter((t) => t.style !== "clear").sort((a, b) => a.pos - b.pos);
      if (hanging && indent > x + 0.5 && !stops.some((t) => t.pos > x + 0.5 && t.pos < indent)) stops.push({ pos: indent, leader: "none", style: "left" });
      stops.sort((a, b) => a.pos - b.pos);
      const dt = parseFloat(sp.dataset.dt) || 36;
      // Domyślne tabulatory stoją co defaultTabStop OD MARGINESU (wyrocznia Worda 2026-11-06,
      // tools/word-oracle/probe-tab-after-last.js: własny na 99,25 pt, odstęp 35,4 → za nim 141,5 =
      // 4 × 35,4, nie 99,25 + 35,4). Dawniej liczone od ostatniego własnego tabulatora (lista 3.11).
      const nextDefault = (from) => {
        let pos = (Math.floor((from + 0.5) / dt) + 1) * dt;
        if (pos <= from + 0.5) pos += dt;
        return { pos, leader: "none", style: "left" };
      };
      let stop = stops.find((t) => t.pos > x + 0.5);
      // Za ostatnim tabulatorem akapitu, a domyślny wypada za prawym wcięciem: Word przenosi
      // tabulator do nowej linijki i liczy go od jej początku („Miejscowość: …… Teren nr:⇥” —
      // pod spodem cała linijka kropek do tego samego tabulatora; karty z PDF). Szerokość od
      // początku nowej linijki — w bieżącej się nie mieści, więc przeglądarka sama go tam przeniesie.
      let wrapX = null;
      if (!stop) {
        stop = nextDefault(x);
        const right = (ml + p.offsetWidth - (parseFloat(cs.paddingRight) || 0)) * PX2PT;
        const x0 = indent;
        const again = stops.find((t) => t.pos > x0 + 0.5);
        // Word przenosi też wtedy, gdy domyślny tabulator jeszcze się mieści, ale słowo za nim już
        // nie (wyrocznia 2026-11-06, tools/word-oracle/probe-tab-wrap.js: odstęp 36 pt → domyślny na
        // 252 pt, prawa krawędź 253,6 pt, „X” za nim → kropki i „X” w nowej linijce)
        const nextW = (() => {
          const range = document.createRange();
          const tw = document.createTreeWalker(p, NodeFilter.SHOW_TEXT);
          tw.currentNode = sp;
          let w = 0;
          for (let t = tw.nextNode(); t; t = tw.nextNode()) {
            if (sp.contains(t)) continue;
            if (t.parentElement.closest("span.docx-tab")) break;
            const m = /^[^\s\u00a0]*/.exec(t.data)[0];
            if (m) { range.setStart(t, 0); range.setEnd(t, m.length); w += range.getBoundingClientRect().width; }
            if (m.length < t.data.length) break;
          }
          return (w / scale) * PX2PT;
        })();
        if (stop.pos + nextW > right + 0.5 && x > x0 + 0.5 && again && again.pos <= right + 0.5) { stop = again; wrapX = x0; }
      }
      let after = 0;
      if (stop.style === "right" || stop.style === "center" || stop.style === "decimal") {
        const range = document.createRange();
        range.setStartAfter(sp);
        if (next) range.setEndBefore(next);
        else range.setEndAfter(p.lastChild || p);
        // dziesiętny: do pozycji dochodzi separator, nie koniec tekstu (dawniej jak prawy — „12,50”
        // kończyło się na pozycji). Jak Word (tools/word-oracle/probe-tab-decimal.js): PIERWSZY przecinek
        // albo kropka przed cyfrą („1.234,50” — kropka); bez separatora — koniec tekstu
        if (stop.style === "decimal") {
          const at = range.toString().search(/[.,](?=\d)/);
          if (at >= 0) {
            const tw = document.createTreeWalker(p, NodeFilter.SHOW_TEXT);
            let left = at;
            for (let t = tw.nextNode(); t; t = tw.nextNode()) {
              if (!range.intersectsNode(t) || sp.contains(t)) continue;
              const from = t === range.startContainer ? range.startOffset : 0;
              const len = t.data.length - from;
              if (left <= len) { range.setEnd(t, from + left); break; }
              left -= len;
            }
          }
        }
        after = (range.getBoundingClientRect().width / scale) * PX2PT;
        if (stop.style === "center") after /= 2;
      }
      // tabulator prawy na samym prawym brzegu tekstu (spis treści): numer kończył się co do ułamka
      // piksela na krawędzi i przy wcięciu (poziom 3) zawijał się do nowej linii — pół punktu zapasu
      let pos = stop.pos;
      if (stop.style !== "left") {
        const edge = (ml + p.offsetWidth - (parseFloat(cs.paddingRight) || 0)) * PX2PT;
        if (pos <= edge + 1) pos = Math.min(pos, edge - 0.5);
      }
      return { sp, width: Math.max(0, pos - (wrapX ?? x) - after), leader: stop.leader };
    });
    // zapis
    for (const pl of plans) {
      if (!pl) continue;
      const st = pl.sp.style;
      st.display = "inline-block";
      st.width = `${pl.width.toFixed(2)}pt`;
      st.whiteSpace = "pre";
      st.overflow = "hidden"; // wyrównanie w pionie: CSS (.docx-tab-laid, p.dwb-exact)
      if (pl.sp.textContent !== "\u00a0") pl.sp.innerHTML = "&nbsp;"; // ponowne liczenie przy pisaniu — bez zbędnej zmiany węzłów
      pl.sp.classList.add("docx-tab-laid");
      pl.sp.classList.toggle("tab-dot", pl.leader === "dot" || pl.leader === "middleDot");
      pl.sp.classList.toggle("tab-line", pl.leader === "underscore" || pl.leader === "heavy" || pl.leader === "hyphen");
      // Kropki / linia są widoczne — nie chowamy ich do góry linijki (zeroWhitespaceRun liczy przed
      // nami, gdy klasy tab-dot jeszcze nie ma: kropki za większym krojem, np. „PILECKIEGO 23” Arial
      // 10,5 pt w akapicie Times 10 pt, stały ~2,5 px wyżej niż pozostałe)
      if (pl.sp.classList.contains("tab-dot") || pl.sp.classList.contains("tab-line")) {
        for (let a = pl.sp; a && a.tagName === "SPAN"; a = a.parentElement) if (a.classList.contains("dwb-ws-hide")) a.classList.remove("dwb-ws-hide");
      }
      done++;
    }
  }
  return done;
}

// docx-preview daje domyślny krój i rozmiar dokumentu (docDefaults, style akapitów) tylko
// fragmentom tekstu: „.docx span { font-family: Calibri; font-size: 11pt }”,
// „p.docx_heading1 span { … }”. Sam akapit dziedziczył krój APLIKACJI — pusty akapit, nowy po
// Enterze i tekst wpisany w nim bez fragmentu wyglądały jak „Space Grotesk 12 pt” (pasek też tak
// pokazywał), choć w pliku i w Wordzie to Calibri 11 pt; puste akapity miały też inną wysokość
// niż w Wordzie (granice stron). Te same cechy kopiujemy na akapit — tuż za oryginałem, żeby
// kolejność (styl domyślny → style akapitów) się nie zmieniła.
const RUN_DEFAULT_PROPS = ["font-family", "font-size", "font-weight", "font-style", "color"];
function applyRunDefaultsToParagraphs(host) {
  if (!host) return 0;
  let n = 0;
  host.querySelectorAll("style").forEach((el) => {
    let sheet;
    try { sheet = el.sheet; } catch (_) { sheet = null; }
    if (!sheet?.cssRules) return;
    for (let i = sheet.cssRules.length - 1; i >= 0; i--) {
      const rule = sheet.cssRules[i];
      if (rule.type !== 1 || !rule.selectorText) continue;
      const sels = rule.selectorText.split(",").map((s) => s.trim());
      // tylko „X span” (nie „span.docx_hyperlink” — styl znakowy) — X = .docx albo p.<styl akapitu>
      if (!sels.every((s) => / span$/.test(s))) continue;
      const targets = sels.map((s) => {
        const base = s.slice(0, -" span".length).trim();
        return /(^|\s)p\.[\w-]+$/.test(base) ? base : /^\.[\w-]+$/.test(base) ? `${base} p` : null;
      });
      if (targets.some((s) => !s)) continue;
      const decl = RUN_DEFAULT_PROPS.map((prop) => {
        const v = rule.style.getPropertyValue(prop);
        return v ? `${prop}: ${v};` : "";
      }).join(" ").trim();
      if (!decl) continue;
      try { sheet.insertRule(`${targets.join(", ")} { ${decl} }`, i + 1); n++; } catch (_) { /* nieznany selektor */ }
    }
  });
  return n;
}

// „Nie dodawaj odstępu między akapitami tego samego stylu” (w:contextualSpacing; łatka 13 w
// vendor-libs daje takiemu akapitowi data-dwb-ctx). Jak w Wordzie: akapit z tą cechą traci własny
// odstęp przed, gdy poprzedni akapit ma ten sam styl, i odstęp po, gdy następny ma ten sam styl.
// Styl = klasa docx_<id> (akapit bez stylu: brak klasy = styl domyślny). Sąsiad tylko w tym samym
// pojemniku (komórka tabeli, strona) — jak w Wordzie.
const PAGE_LAYOUT_OWN = ".dwb-page-frame, .dwb-page-gap, .dwb-page-gap-spacer, .dwb-page-break, .dwb-page-gap-band, .dwb-page-margin-guide, .dwb-page-repeat, .dwb-page-notes, .dwb-notes-tail";
function docxParagraphStyleKey(el) {
  return [...el.classList].find((c) => c.startsWith("docx_")) || "";
}

function applyContextualSpacing(host) {
  if (!host) return 0;
  let n = 0;
  const set = (p, prop, zero, orig) => {
    const want = zero ? "0px" : orig;
    if (p.style[prop] !== want) { p.style[prop] = want; n++; }
  };
  host.querySelectorAll("section.docx p[data-dwb-ctx]").forEach((p) => {
    // własne marginesy akapitu z pliku (docx-preview: w:spacing wprost) — do przywrócenia, gdy
    // sąsiad przestanie mieć ten sam styl (Enter, koniec listy, sklejenie akapitów w Edycji)
    if (p.dataset.dwbCtxOrig == null) p.dataset.dwbCtxOrig = JSON.stringify([p.style.marginTop, p.style.marginBottom]);
    let orig = ["", ""];
    try { orig = JSON.parse(p.dataset.dwbCtxOrig); } catch (_) { /* uszkodzony atrybut — bez własnych marginesów */ }
    const key = docxParagraphStyleKey(p);
    // odstępy między stronami w Edycji (page-breaks.js) to nie sąsiedzi — granica strony w środku
    // listy nie może przywracać odstępów (przesunięcie układu → kolejne przeliczenie stron)
    let prev = p.previousElementSibling;
    while (prev?.matches(PAGE_LAYOUT_OWN)) prev = prev.previousElementSibling;
    let next = p.nextElementSibling;
    while (next?.matches(PAGE_LAYOUT_OWN)) next = next.nextElementSibling;
    // sąsiadem akapitu przy tabeli jest akapit w tabeli (Word: nagłówek z „bez odstępu…” nad tabelą
    // w tym samym stylu nie ma odstępu — „Zapotrzebowanie”: tabele o 8 pt niżej)
    if (next?.tagName === "TABLE") next = next.querySelector("td p");
    if (prev?.tagName === "TABLE") { const ps = prev.querySelectorAll("td p"); prev = ps[ps.length - 1] || null; }
    set(p, "marginTop", prev?.tagName === "P" && docxParagraphStyleKey(prev) === key, orig[0]);
    set(p, "marginBottom", next?.tagName === "P" && docxParagraphStyleKey(next) === key, orig[1]);
  });
  return n;
}

// Pusty akapit dodany w Edycji (Enter, wklejka) nie przeszedł przez applyWordLineMetrics — bez
// wysokości linijki po przerysowaniu podskakiwałby o kilka px. Wysokość = jego interlinia.
function fixEmptyParagraphHeights(host) {
  host?.querySelectorAll("section.docx p").forEach((p) => {
    // „0px” to wyzerowane minimum akapitu z treścią (applyWordLineMetrics) — klon po Enterze je dziedziczy
    if ((p.style.minHeight && p.style.minHeight !== "0px") || p.textContent.length || p.querySelector(EMPTY_P_CONTENT)) return;
    const cs = getComputedStyle(p);
    const fs = parseFloat(cs.fontSize);
    const lh = p.style.lineHeight;
    if (!fs) return;
    if (/^[\d.]+$/.test(lh)) p.style.minHeight = `${Math.round(fs * parseFloat(lh) * 100) / 100}px`;
    else if (/(pt|px)$/.test(lh)) p.style.minHeight = lh;
    else p.style.minHeight = `${Math.round(fs * wordLineFactor(cs.fontFamily) * 100) / 100}px`;
  });
}

// Po zmianach akapitów w podglądzie (Edycja) — odstępy list i puste akapity jak po narysowaniu.
function watchParagraphLayout(wrapper) {
  if (!wrapper || typeof MutationObserver !== "function") return;
  // w następnej klatce, nie w trakcie operacji edycji (natychmiast psuło kotwiczenie widoku przy
  // Enter/Backspace w pustym punkcie listy — test page-gaps-edit)
  let pending = false;
  const touched = new Set(); // akapity z pisaniem — spacje na końcu liczone tylko dla nich
  const mo = new MutationObserver((list) => {
    if (window.__dwbWrapBusy) return;
    const own = (n) => n.nodeType === 1 && n.matches?.(".dwb-page-frame, .dwb-page-gap, .dwb-page-gap-spacer, .dwb-page-gap-band, .dwb-page-break, .dwb-page-repeat, .dwb-page-notes, .dwb-notes-tail, .dwb-anchor-wrap, .dwb-wrap-hole");
    for (const m of list) {
      // przerwy stron (page-breaks.js) i znaczniki oblewania to nie pisanie — inaczej przeliczenia się nakręcały
      if (m.type === "childList" && [...m.addedNodes, ...m.removedNodes].every(own)) continue;
      if (m.target?.nodeType === 1 && /** @type {Element} */ (m.target).closest?.(".dwb-anchor-wrap, .dwb-wrap-hole")) continue;
      const p = /** @type {Element | null} */ (m.target.nodeType === 1 ? m.target : m.target.parentElement)?.closest?.("p"); if (p) touched.add(p);
    }
    if (pending) return;
    pending = true;
    requestAnimationFrame(() => {
      pending = false;
      if (!wrapper.isConnected) { mo.disconnect(); return; }
      applyContextualSpacing(wrapper);
      if (touched.size) applyParagraphBorders(wrapper, touched); // grupa ramki: akapit i jego sąsiedzi
      if (touched.size) applyCellAutospacing(wrapper, touched); // nowy pierwszy / ostatni akapit komórki
      fixEmptyParagraphHeights(wrapper);
      touched.forEach((p) => { if (p.isConnected) { zeroWhitespaceRun(p); hangTrailingSpace(p); addFallbackSymbolLine(p); } });
      if (touched.size && !imeComposing() && !wrapper.closest?.(".doc-reflow-mode")) {
        const secs = new Set();
        touched.forEach((p) => {
          const sec = p.isConnected ? p.closest("section.docx") : null;
          if (sec && sec.querySelector(".dwb-anchor-abs[data-dwb-anchor], [data-dwb-wrapped], [data-dwb-wrap-mt]")) secs.add(sec);
        });
        secs.forEach((sec) => { if (typeof layoutSectionWraps === "function") layoutSectionWraps(sec); });
      }
      const just = [...touched].filter((p) => p.isConnected && p.classList.contains("dwb-justify"));
      if (just.length) applyScreenLastLines(wrapper, just);
      touched.clear();
    });
  });
  mo.observe(wrapper, { childList: true, subtree: true, characterData: true });
}

// Linie poziome tabeli dokładane do wysokości wiersza — jak w Wordzie. W Wordzie wiersz
// „co najmniej 17 pt” z linią 0,5 pt ma 17,5 pt (PDF z Worda, „S-99_P”: 23,3 px na wiersz),
// a przeglądarka mieści linię w 17 pt (22,7 px) — przy 30 wierszach strona kończyła się 18 px
// wcześniej; wiersz z treścią (bez minimum) też był o linię niższy. Grubość z DEKLARACJI
// (styl komórki albo reguła tabeli): obliczona jest zaokrąglona do 1 px. Tabele bez linii — bez zmian.
const PT_PX = 96 / 72;

// Indeks górny/dolny: rozmiar jak w Wordzie = 2/3 tekstu zaokrąglone w dół do pół punktu
// (pomiar w Wordzie, 13 rozmiarów — app.css). Odnośniki przypisów też (styl z vertAlign).
// Wyjustowany akapit: Word łamie linijkę tak, jakby każda spacja mogła się ścisnąć o ¼ swojej
// szerokości (wyrocznia Worda 2026-10-30, output/word-oracle/jx-*.docx: ten sam tekst z prawym
// wcięciem co 1 pt — Arial 10,5 pt przyjęte 0,249 / odrzucone 0,272 spacji, Times 12 pt 0,236 /
// 0,246; akapit do lewej bez ściskania). Przeglądarka nie ściska — łamała słowo wcześniej i na
// dłuższym tekście rozjeżdżały się strony („sample-docx-file…”: 11 stron zamiast 10). Ujemny
// odstęp między słowami = ¼ spacji kroju akapitu (--dwb-spw, em); wyjustowanie i tak rozciąga
// linijkę do pełnej szerokości, więc łamanie jest jak w Wordzie, a wygląd linijek — bez zmian.
const SPACE_EM = new Map();
/** @type {CanvasRenderingContext2D | null} */
let spaceEmCtx = null;
function spaceEm(family) {
  if (SPACE_EM.has(family)) return SPACE_EM.get(family);
  let em = 0.25;
  try {
    const c = (spaceEmCtx ||= document.createElement("canvas").getContext("2d"));
    c.font = `100px ${family}`;
    em = c.measureText(" ").width / 100 || 0.25;
    // krój osadzony w pliku jeszcze się wczytuje (docx-preview ładuje go później): pomiar jest dla
    // kroju zastępczego — bez zapamiętania, ponowny przebieg po fonts.ready zmierzy właściwy
    if (document.fonts && !document.fonts.check(c.font)) return em;
  } catch (_) { /* bez canvasa — przeciętna spacja */ }
  SPACE_EM.set(family, em);
  return em;
}
function applyJustifySpaceCompression(host) {
  const root = host?.querySelector?.(".docx-wrapper") || host;
  if (!root) return 0;
  const canvas = root.closest?.(".doc-canvas.doc-reflow-mode");
  if (canvas) canvas.classList.add("dwb-measure-align");
  let n = 0;
  try {
    root.querySelectorAll("section.docx p, section.docx li, section.docx .dwb-tb-p").forEach((p) => {
      const on = getComputedStyle(p).textAlign === "justify";
      if (!on) {
        if (p.classList.contains("dwb-justify")) { p.classList.remove("dwb-justify"); p.style.removeProperty("--dwb-spw"); }
        return;
      }
      const run = [...p.querySelectorAll("span")].find((x) => x.firstChild?.nodeType === 3 && /\S/.test(x.firstChild.data)) || p;
      const em = spaceEm(getComputedStyle(run).fontFamily).toFixed(4);
      if (p.style.getPropertyValue("--dwb-spw") !== em) p.style.setProperty("--dwb-spw", em);
      if (!p.classList.contains("dwb-justify")) p.classList.add("dwb-justify");
      n++;
    });
  } finally {
    if (canvas) canvas.classList.remove("dwb-measure-align");
  }
  return n;
}

// Wydruk (osobna kopia): ostatnie słowo linijki wyjustowanego akapitu Word wciąga ściskaniem
// spacji tylko wtedy, gdy wystaje za margines o ≤ 0,345 × (spacja + to słowo) — poza granicą
// ¼ spacji na każdą spację (wyrocznia 2026-10-30, output/word-oracle/jw-limit.docx: „i” ~1,9 pt,
// „ab” 5,0, „tym.” 7,9, „abcd” 8,9; dłuższe słowa — tylko ¼ spacji; to samo w ostatniej linijce).
// CSS ściska do ¼ bez tej drugiej granicy — za długie wciągnięcie cofamy: słowo sklejamy twardą
// spacją z następnym (przechodzi do nowej linijki, poprzednia zostaje wyjustowana), a w ostatniej
// linijce akapitu — niewidocznym marginesem za jego ostatnią literą.
function wordJustifyBreaks(host) {
  const range = document.createRange();
  const SEP = /[ \t\n]/; // granica słowa (twarda spacja skleja — jak w Wordzie)
  // granica Worda na spację: Times 12 pt 0,236–0,246, Arial 10,5 pt 0,249–0,257 (wyrocznia jx/jy);
  // CSS ściska do ¼ — co ponad, cofamy tutaj
  const BUDGET = 0.245;
  host.querySelectorAll("p.dwb-justify").forEach((p) => {
    const cs = getComputedStyle(p);
    const spw = parseFloat(p.style.getPropertyValue("--dwb-spw")) || 0.25;
    const prevAlign = p.style.textAlign;
    p.style.textAlign = "left"; // te same linijki, spacje ściśnięte, bez rozciągania
    const right = p.getBoundingClientRect().right - (parseFloat(cs.paddingRight) || 0);
    for (let guard = 0; guard < 60; guard++) {
      // słowa: początek (węzeł, indeks) i koniec, prostokąty, ściśnięcie spacji przed nim (px)
      // słowa — też część słowa do łącznika („star-” | „szym”: tam Word może złamać); gap =
      // szerokość zwykłych spacji przed nim (tylko one się ściskają)
      const words = [];
      const walker = document.createTreeWalker(p, NodeFilter.SHOW_TEXT);
      // ściśnięcie spacji liczone od jej WŁASNEGO kroju (spacja bywa w osobnym fragmencie, np.
      // wyzerowanym przez zeroWhitespaceRuns — CSS ściska ją od jej rozmiaru)
      let cur = null, gap = 0;
      for (let t = walker.nextNode(); t; t = walker.nextNode()) {
        const fs = parseFloat(getComputedStyle(t.parentElement).fontSize) || 0;
        for (let i = 0; i < t.data.length; i++) {
          const ch = t.data[i];
          if (SEP.test(ch)) {
            const prev = words[words.length - 1];
            if (prev && !prev.sepT) { prev.sepT = t; prev.sepI = i; } // pierwszy odstęp za słowem
            cur = null;
            if (ch === " ") gap += spw * fs;
            continue;
          }
          if (ch === "\u00ad") { cur = null; continue; } // miękki dywiz ma czasem height=0 w Range, ale to nadal granica łamania
          range.setStart(t, i);
          range.setEnd(t, i + 1);
          const r = range.getBoundingClientRect();
          if (!r.height) continue;
          if (!cur || Math.abs(r.top - cur.y) > 2) { cur = { t, i, x: r.left, y: r.top, end: r.right, endT: t, endI: i, sp: spw * fs, nb: 0, gap }; words.push(cur); gap = 0; }
          else { cur.end = r.right; cur.endT = t; cur.endI = i; }
          if (ch === "\u00a0") cur.nb += 1; // twardą spację CSS też ściska — Word nie
          if (/[-\u2010]/.test(ch)) cur = null; // za łącznikiem można złamać
        }
      }
      let fixed = false;
      for (let k = 0, start = 0; k < words.length && !fixed; k++) {
        const lastOfLine = k + 1 === words.length || Math.abs(words[k + 1].y - words[k].y) > 2;
        if (!lastOfLine) continue;
        const w = words[k];
        if (k > start) {
          // bez ściskania: każda spacja przed tym słowem i każda twarda spacja w linijce szersza
          // o ¼ spacji; Word ściska tylko zwykłe spacje (twarda ma stałą szerokość)
          let shrink = 0, budget = 0;
          for (let j = start; j <= k; j++) {
            if (j > start) { shrink += 0.25 * words[j].gap; budget += BUDGET * words[j].gap; }
            shrink += 0.25 * words[j].sp * words[j].nb;
          }
          const over = w.end + shrink - right;
          const width = w.end - w.x + 0.25 * w.sp * w.nb;
          if (over > budget + 0.1 || over > 0.345 * (w.sp + width) + 0.1) {
            // za słowem pojedyncza zwykła spacja (też w osobnym fragmencie), a dalej następne słowo
            // → twarda spacja: idzie razem z następnym do nowej linijki, bez śladu w jej szerokości.
            // Inaczej (koniec akapitu, złamanie wiersza) — niewidoczny margines za ostatnią literą
            // (dalej nic nie ma, więc nie przesuwa następnej linijki)
            const nx = words[k + 1];
            const one = w.sepT && w.sepT.data[w.sepI] === " " && nx && (nx.t === w.sepT ? nx.i === w.sepI + 1 : !/[ \t\n]/.test(w.sepT.data.slice(w.sepI + 1)));
            if (one) {
              w.sepT.data = `${w.sepT.data.slice(0, w.sepI)}\u00a0${w.sepT.data.slice(w.sepI + 1)}`;
              fixed = true;
            } else {
              const tail = w.endT.splitText(w.endI);
              // tylko ostatnia litera słowa — reszta węzła (podwójna spacja, „\n”, dalszy tekst) zostaje
              // obok; inaczej margines stał za CAŁĄ resztą, słowo się nie ruszało, a pętla zagnieżdżała push
              if (tail.data.length > 1) tail.splitText(1);
              const push = document.createElement("dwb-push");
              push.style.marginRight = `${Math.ceil(right - w.x) + 2}px`;
              tail.before(push);
              push.appendChild(tail);
              fixed = true;
            }
          }
        }
        start = k + 1;
      }
      if (!fixed) break;
    }
    p.style.textAlign = prevAlign;
  });
}

// Wydruk (osobna kopia): ostatnia linijka wyjustowanego akapitu ma w Wordzie zwykłe spacje, a
// ściśnięte tylko wtedy, gdy inaczej by się nie zmieściła (wyrocznia: jednolinijkowe akapity
// output/word-oracle/jl-last.docx — ta sama granica ¼ spacji). <dwb-last> ze zwykłym odstępem,
// a gdy linijka by się przez to złamała — z powrotem ściśnięta.
function relaxJustifyLastLines(host) {
  const range = document.createRange();
  host.querySelectorAll("p.dwb-justify").forEach((p) => {
    // wydruk ma własne <dwb-last> — dopełnienie z ekranu (screenLastLineFill) byłoby drugi raz
    if (p.style.getPropertyValue("--dwb-last-fill")) p.style.removeProperty("--dwb-last-fill");
    range.selectNodeContents(p);
    const rects = [...range.getClientRects()].filter((r) => r.width > 0 && r.height > 0);
    if (rects.length < 2) return;
    const lastTop = Math.max(...rects.map((r) => r.top));
    // pierwszy znak ostatniej linijki
    const walker = document.createTreeWalker(p, NodeFilter.SHOW_TEXT);
    let at = null;
    for (let t = walker.nextNode(); t && !at; t = walker.nextNode()) {
      for (let i = 0; i < t.data.length; i++) {
        range.setStart(t, i);
        range.setEnd(t, i + 1);
        const r = range.getBoundingClientRect();
        if (r.height && r.top >= lastTop - 1) { at = { t, i }; break; }
      }
    }
    if (!at) return;
    const h0 = p.getBoundingClientRect().height;
    // każdy kawałek tekstu w osobnym znaczniku WEWNĄTRZ swojego fragmentu (ten sam krój — wspólny
    // span na całą linijkę miałby krój akapitu i podnosiłby ją)
    const first = at.i > 0 ? at.t.splitText(at.i) : at.t;
    const texts = [];
    const w2 = document.createTreeWalker(p, NodeFilter.SHOW_TEXT);
    w2.currentNode = first;
    for (let t = first; t; t = w2.nextNode()) if (t.data) texts.push(t);
    const wraps = texts.map((t) => {
      const w = document.createElement("dwb-last"); // nie <span>: reguły fragmentów (wysokość linijki) by go łapały
      w.className = "dwb-justify-last";
      t.before(w);
      w.appendChild(t);
      return w;
    });
    // bez ściskania się nie mieści — zostaje ściśnięta (Word ściska i ostatnią linijkę)
    if (p.getBoundingClientRect().height > h0 + 0.5) wraps.forEach((w) => w.classList.add("dwb-justify-tight"));
  });
}

// Ekran (Edycja/Podgląd, DOM bez zmian): ostatnia linijka wyjustowanego akapitu ma w Wordzie
// ZWYKŁE spacje (lista 3.11: u nas była ściśnięta o ¼ — CSS ściska wszystkie linijki, a wydruk
// poprawia to znacznikami <dwb-last>, których w edytowanym akapicie być nie może). Liczymy, ile
// miejsca zostaje w ostatniej linijce przy zwykłych spacjach → --dwb-last-fill; puste ::after
// tej szerokości + text-align-last: justify rozciąga ściśnięte spacje dokładnie do zwykłych
// (app.css). Gdy przy zwykłych spacjach linijka by się nie zmieściła — zostaje ściśnięta (Word
// też ściska). Akapity z miękkim złamaniem (Shift+Enter) — bez zmian (justify-last rozciągnąłby
// linijki przed złamaniem). Zwraca { p, fill } do zapisu albo null (pomiar osobno od zapisu).
function screenLastLineFill(p) {
  if (!p.classList.contains("dwb-justify") || p.querySelector("br") || p.closest(".dwb-print-host")) return null;
  const range = document.createRange();
  range.selectNodeContents(p);
  const rects = [...range.getClientRects()].filter((r) => r.width > 0 && r.height > 0);
  if (!rects.length) return null;
  const lastTop = Math.max(...rects.map((r) => r.top));
  // od końca: znaki ostatniej linijki (koniec ostatniej litery, spacje w linijce)
  const texts = [];
  const tw = document.createTreeWalker(p, NodeFilter.SHOW_TEXT);
  for (let t = tw.nextNode(); t; t = tw.nextNode()) if (t.data && !t.parentElement.closest("[contenteditable=false]")) texts.push(t);
  const spw = parseFloat(p.style.getPropertyValue("--dwb-spw")) || 0.25;
  let lastRight = null, extra = 0, trailing = 0, chars = 0;
  outer: for (let k = texts.length - 1; k >= 0; k--) {
    const t = texts[k];
    const fs = parseFloat(getComputedStyle(t.parentElement).fontSize) || 0;
    for (let i = t.data.length - 1; i >= 0; i--) {
      range.setStart(t, i); range.setEnd(t, i + 1);
      const r = range.getBoundingClientRect();
      const ch = t.data[i];
      if (r.height && r.top < lastTop - 2) break outer; // poprzednia linijka
      if (++chars > 600) return null;
      if (ch === " " || ch === "\u00a0") {
        // ile spacja straciła na ściśnięciu: word-spacing jej fragmentu (prostokąty pojedynczych spacji
        // w WebKit są zaokrąglone do pełnych pikseli — nie nadają się do pomiaru)
        extra += Math.max(0, -parseFloat(getComputedStyle(t.parentElement).wordSpacing) || 0.25 * spw * fs);
        if (lastRight == null) trailing += r.width; // spacje za ostatnią literą — przed ::after mają szerokość
      } else if (/\S/.test(ch) && r.height && lastRight == null) lastRight = r.right;
    }
  }
  if (lastRight == null || extra < 0.5) return null;
  const cs = getComputedStyle(p);
  const right = p.getBoundingClientRect().right - (parseFloat(cs.paddingRight) || 0) - (parseFloat(cs.borderRightWidth) || 0);
  const fill = right - lastRight - trailing - extra - 1; // 1 px zapasu: nigdy nie złamać linijki
  return { p, fill: fill > 1 ? Math.floor(fill * 10) / 10 : 0 };
}
function applyScreenLastLines(root, only) {
  if (!root) return 0;
  const list = only ? [...only] : [...root.querySelectorAll("section.docx p.dwb-justify")];
  // Widok mobilny na wąskim ekranie wyświetla wyjustowane akapity do lewej — bez sztucznego ::after
  if (document.documentElement.classList.contains("is-mobile") && root.closest?.(".doc-reflow-mode")) {
    list.forEach((p) => { if (p.style.getPropertyValue("--dwb-last-fill")) p.style.removeProperty("--dwb-last-fill"); });
    return 0;
  }
  // 1. pomiar wszystkiego (bez dopełnienia — inaczej mierzylibyśmy już rozciągnięte spacje)
  list.forEach((p) => { if (p.style.getPropertyValue("--dwb-last-fill")) p.style.removeProperty("--dwb-last-fill"); });
  const plan = list.map((p) => ({ p, h: p.getBoundingClientRect().height, m: screenLastLineFill(p) }));
  // 2. zapis; 3. bezpiecznik: akapit urósł (linijka się złamała) → bez dopełnienia
  plan.forEach((x) => { if (x.m && x.m.fill > 0) x.p.style.setProperty("--dwb-last-fill", `${x.m.fill}px`); });
  let n = 0;
  plan.forEach((x) => {
    if (!(x.m && x.m.fill > 0)) return;
    if (x.p.getBoundingClientRect().height > x.h + 0.5) x.p.style.removeProperty("--dwb-last-fill"); else n++;
  });
  return n;
}

function applyWordSuperscripts(host) {
  if (!host) return 0;
  let n = 0;
  host.querySelectorAll("section.docx sup, section.docx sub").forEach((el) => {
    const base = parseFloat(getComputedStyle(el.parentElement).fontSize) * 0.75; // pt
    if (!base) return;
    el.style.fontSize = `${Math.floor(base * 4 / 3) / 2}pt`;
    n++;
  });
  return n;
}
function cssLengthPx(v) {
  const m = /^(-?[\d.]+)(pt|px)$/.exec(String(v || "").trim());
  return m ? parseFloat(m[1]) * (m[2] === "pt" ? PT_PX : 1) : null;
}
// Minimum wysokości wiersza (w:trHeight „co najmniej”) w Wordzie dotyczy TREŚCI — marginesy komórki
// (w:tblCellMar / w:tcMar, góra i dół) dochodzą ponad nie (wyrocznia 2026-10-25: minimum 17 pt +
// margines 200 tw = 36,7 px, minimum 1000 tw + 200 tw = 80,7 px). W CSS dopełnienie komórki mieści się
// w wysokości wiersza — „Program konserwacji” (margines górny 28 tw): każdy wiersz 1,9 px za niski.
// Wiersz „dokładnie” (hRule exact, łatka 19) bez zmian. Wołać PRZED addTableBorderHeights.
function addCellMarginsToRowMinimum(host) {
  if (!host) return 0;
  let n = 0;
  host.querySelectorAll("section.docx table tr").forEach((tr) => {
    const h = cssLengthPx(tr.style.height);
    if (!h || tr.dataset.dwbHrule === "exact" || tr.dataset.dwbMarH) return;
    let pad = 0;
    for (const td of tr.cells) {
      const cs = getComputedStyle(td);
      pad = Math.max(pad, (parseFloat(cs.paddingTop) || 0) + (parseFloat(cs.paddingBottom) || 0));
    }
    if (!(pad > 0.05)) return;
    tr.style.height = `${Math.round((h + pad) * 100) / 100}px`;
    tr.dataset.dwbMarH = String(Math.round(pad * 100) / 100); // przerysowanie nie dolicza drugi raz
    n++;
  });
  return n;
}

// Cienkie linie tabel na ekranie telefonu: WebKit rysuje 0,5 pt jako 1/3 px, a 0,25 pt jako 0. Komórka dostaje tylko
// znacznik boków, grubość daje app.css — styl komórki zostaje z grubością z pliku (kopiowanie zdejmuje znacznik: doc-selection.js).
const HAIR_SIDES = { t: "Top", r: "Right", b: "Bottom", l: "Left" };
function tableBorderRules(host) {
  const rules = [];
  host.querySelectorAll("style").forEach((el) => {
    let list;
    try { list = el.sheet?.cssRules; } catch (_) { list = null; }
    for (const r of list || []) if (r.type === 1 && /\btd\b/.test(r.selectorText) && Object.values(HAIR_SIDES).some((s) => r.style[`border${s}Width`])) rules.push(r);
  });
  return rules;
}
// grubość linii z deklaracji: styl komórki, inaczej ostatnia pasująca reguła
function declaredBorderWidth(td, prop, rules) {
  if (td.style[prop]) return td.style[prop];
  for (let i = rules.length - 1; i >= 0; i--) if (rules[i].style[prop] && td.matches(rules[i].selectorText)) return rules[i].style[prop];
  return "";
}
function markTableHairlines(table, rules, below) {
  const marks = [];
  for (const tr of table.rows) for (const td of tr.cells) {
    const cs = getComputedStyle(td);
    const sides = Object.keys(HAIR_SIDES).filter((k) => {
      const s = HAIR_SIDES[k], st = cs[`border${s}Style`];
      if (st === "none" || st === "hidden" || !(parseFloat(cs[`border${s}Width`]) < below)) return false;
      return parseFloat(declaredBorderWidth(td, `border${s}Width`, rules)) > 0; // zero z pliku zostaje zerem
    });
    if (sides.length) marks.push([td, sides.join(" ")]);
  }
  marks.forEach(([td, v]) => { td.dataset.dwbHair = v; });
}
function addTableBorderHeights(host, screen) {
  if (!host) return 0;
  const rules = tableBorderRules(host);
  const declared = (td, side) => {
    const prop = side === "top" ? "borderTopWidth" : "borderBottomWidth";
    const styleProp = side === "top" ? "borderTopStyle" : "borderBottomStyle";
    const cs = getComputedStyle(td);
    if (cs[styleProp] === "none" || cs[styleProp] === "hidden" || !parseFloat(cs[prop])) return 0;
    return cssLengthPx(declaredBorderWidth(td, prop, rules)) ?? parseFloat(cs[prop]);
  };
  let n = 0;
  host.querySelectorAll("section.docx table").forEach((table) => {
    if (getComputedStyle(table).borderCollapse !== "collapse") return;
    if (screen && window.devicePixelRatio > 2) markTableHairlines(table, rules, 0.5);
    const rows = [...table.rows];
    const extras = rows.map((tr, i) => Math.max(0, ...[...tr.cells].map((td) => declared(td, "bottom")), ...(rows[i + 1] ? [...rows[i + 1].cells].map((td) => declared(td, "top")) : [])));
    rows.forEach((tr, i) => {
      const cells = [...tr.cells];
      if (!cells.length) return;
      const extra = extras[i];
      // górna linia tabeli NIE dochodzi do pierwszego wiersza (wyrocznia 2026-10-25: pierwszy wiersz
      // z minimum 17 pt tej samej wysokości co kolejne, linia–linia)
      if (!(extra > 0.05)) return;
      // Word dolicza linię do CAŁEGO wiersza; przeglądarka (border-collapse) tylko do komórek, które
      // ją mają. Komórka z własną linią — bez dopełnienia (dawniej liczona drugi raz: wyrocznia
      // 2026-10-25 Word 16,0 px, my 16,97; „Program konserwacji” +8 px na tabelę). Komórka bez linii
      // po danej stronie (S-99: tekst pytania bez linii, kratki obok z liniami) — pół linii dopełnienia.
      cells.forEach((td) => {
        const cs = getComputedStyle(td);
        const none = (side) => /^(none|hidden)$/.test(cs[`border${side}Style`]) || !parseFloat(cs[`border${side}Width`]);
        if (none("Top")) td.style.paddingTop = `${(parseFloat(cs.paddingTop) || 0) + extra / 2}px`;
        if (none("Bottom")) td.style.paddingBottom = `${(parseFloat(cs.paddingBottom) || 0) + extra / 2}px`;
      });
      // minimum wiersza (w:trHeight) + linia; wiersz „dokładnie” (data-dwb-hrule, łatka 19): linia mieści się w podanej wysokości (wyrocznia: 1000 tw = 66,7 px)
      const h = tr.dataset.dwbHrule === "exact" ? 0 : cssLengthPx(tr.style.height);
      if (h) tr.style.height = `${Math.round((h + extra) * 100) / 100}px`;
      // Wiersz bez minimum (wysokość z treści): przeglądarka dokłada do wiersza linię zaokrągloną
      // do pikseli ekranu — Chrome 0,5 pt = 1 px (też na Retinie), Safari na Retinie 0,5 px — a Word
      // 0,67 px. Kolokwium 18.11: Chrome +0,33 px na wiersz (wiersz tabeli mniej na stronie), Safari
      // 2× −0,17 px (podziały stron o setki px dalej). Różnicę w obie strony wyrównuje pusty blok
      // ::after (app.css): ujemny margines zlewa się z odstępem po akapicie, dodatnia wysokość dokłada.
      else if (tr.dataset.dwbHrule !== "exact") cells.forEach((td) => {
        const cs = getComputedStyle(td);
        const over = ((parseFloat(cs.borderTopWidth) || 0) + (parseFloat(cs.borderBottomWidth) || 0)) / 2 - extra;
        if (Math.abs(over) > 0.05 && Math.abs(over) < 1) td.style.setProperty("--dwb-row-over", `${-Math.round(over * 1000) / 1000}px`);
      });
      n++;
    });
  });
  return n;
}

// Ramka akapitu (w:pBdr) jak w Wordzie (wyrocznia probe-para-border.js, probe-para-group.js 2026-11-18):
// • sąsiednie akapity z tą samą ramką i tymi samymi wcięciami to JEDNO pole — góra nad pierwszym,
//   dół pod ostatnim, między nimi tylko linia „między” (w:between), jeśli jest;
// • każda linia dokłada do wysokości grubość + odstęp od tekstu (w:space; „między”: grubość + 2 ×
//   odstęp); lewa/prawa stoją na marginesie — tekst zostaje na swoim wcięciu;
// • grubość dokładna: przeglądarka zaokrągla ramkę CSS do pikseli (4,25 pt → 5 px, 0,5 pt → 1 px;
//   laboratorium: −1 pt na każdy blok kodu). Linie rysujemy tłem (gradient), wysokość robi padding.
// docx-preview dawał każdemu akapitowi pełną ramkę CSS bez odstępów. Opis boków: --dwb-pbdr (łatka 28).
// Tylko linie ciągłe (styl solid); kreskowane / podwójne zostają ramką CSS jak dawniej.
const PBDR_PROPS = ["--dwb-bdr-pt", "--dwb-bdr-pb", "--dwb-bdr-ps", "--dwb-bdr-pe", "--dwb-bdr-ms", "--dwb-bdr-me", "--dwb-bdr-mt", "--dwb-bdr-mb", "--dwb-bdr-img", "--dwb-bdr-pos", "--dwb-bdr-size"];
function parsePBdr(v) {
  const sides = {};
  for (const part of String(v || "").trim().replace(/^["']|["']$/g, "").split("|")) {
    const m = /^(\w+):(.*)\/([\d.]+)$/.exec(part.trim());
    if (!m) continue;
    const val = m[2].trim();
    if (val === "none") continue;
    const w = /^([\d.]+)pt\s+(\S+)\s+(.+)$/.exec(val);
    if (!w) return null;
    sides[m[1]] = { w: parseFloat(w[1]) * PT_PX, style: w[2], color: w[3], sp: parseFloat(m[3]) * PT_PX };
  }
  return sides;
}
function applyParagraphBorders(host, scope) {
  // widok mobilny (tekst do szerokości telefonu): stron nie ma, wcięcia skaluje własna reguła — bez zmian
  if (!host || host.closest?.(".doc-reflow-mode")) return 0;
  const ps = scope ? [...new Set([...scope].filter((p) => p.isConnected).map((p) => p.parentElement))].flatMap((par) => [...par.children].filter((c) => c.tagName === "P"))
    : [...host.querySelectorAll("section.docx p")];
  // najpierw stan bez naszych zmian (przerysowanie, edycja, inne poprawki zmieniły marginesy)
  for (const p of ps) if (p.hasAttribute("data-dwb-bdr")) { p.removeAttribute("data-dwb-bdr"); PBDR_PROPS.forEach((k) => p.style.removeProperty(k)); }
  const info = new Map();
  for (const p of ps) {
    const raw = getComputedStyle(p).getPropertyValue("--dwb-pbdr");
    if (!raw.trim()) continue;
    const sides = parsePBdr(raw);
    if (!sides) continue;
    const cs = getComputedStyle(p);
    // bok zdjęty w podglądzie (Enter w linii poziomej: nowy akapit bez ramki) — nie rysujemy go
    for (const s of ["top", "bottom", "left", "right"]) if (sides[s] && cs[`border${s[0].toUpperCase()}${s.slice(1)}Style`] === "none") delete sides[s];
    if (!sides.top && !sides.bottom && !sides.left && !sides.right) continue;
    if (Object.values(sides).some((s) => s.style !== "solid")) continue;
    info.set(p, { sides, key: `${raw.trim()}#${cs.marginLeft}#${cs.marginRight}`, cs });
  }
  let n = 0;
  const dpr = typeof devicePixelRatio === "number" && devicePixelRatio > 0 ? devicePixelRatio : 1;
  const px = (v) => `${Math.round(v * 1000) / 1000}px`;
  for (const [p, it] of info) {
    const prev = p.previousElementSibling, next = p.nextElementSibling;
    const first = !(prev && info.get(prev)?.key === it.key);
    const last = !(next && info.get(next)?.key === it.key);
    const { top, bottom, left, right, between } = it.sides;
    const cs = it.cs;
    const num = (k) => parseFloat(cs[k]) || 0;
    // dopełnienie symbolu (--dwb-sym-pad) reguła z app.css dolicza osobno — tu bez niego
    let pt = num("paddingTop"), pb = p.hasAttribute("data-dwb-sym-pad") ? parseFloat(p.style.paddingBottom) || 0 : num("paddingBottom");
    const imgs = [], pos = [], size = [];
    const line = (s, x, y, w, h) => { imgs.push(`linear-gradient(${s.color}, ${s.color})`); pos.push(`${x} ${y}`); size.push(`${w} ${h}`); };
    const thick = (w) => Math.max(w, 1 / dpr); // rysunek co najmniej 1 piksel ekranu; wysokość liczy grubość z pliku
    if (first && top) { line(top, "0", "0", "100%", px(thick(top.w))); pt += top.w + top.sp; }
    if (!first && between) { line(between, "0", px(between.sp), "100%", px(thick(between.w))); pt += between.w + 2 * between.sp; }
    if (last && bottom) { line(bottom, "0", "100%", "100%", px(thick(bottom.w))); pb += bottom.w + bottom.sp; }
    // pole ciągłe w środku grupy z liniami bocznymi: odstęp między akapitami w środku pola (jak Word)
    let mt = null, mb = null;
    if (left || right) {
      if (!last) { const gap = Math.max(num("marginBottom"), parseFloat(getComputedStyle(next).marginTop) || 0); pb += gap; mb = 0; }
      if (!first) mt = 0;
    }
    let ms = num("marginLeft"), me = num("marginRight"), pl = num("paddingLeft"), pr = num("paddingRight");
    if (left) { line(left, "0", "0", px(thick(left.w)), "100%"); ms -= left.w + left.sp; pl += left.w + left.sp; }
    if (right) { line(right, "100%", "0", px(thick(right.w)), "100%"); me -= right.w + right.sp; pr += right.w + right.sp; }
    p.style.setProperty("--dwb-bdr-pt", px(pt));
    p.style.setProperty("--dwb-bdr-pb", px(pb));
    p.style.setProperty("--dwb-bdr-ps", px(pl));
    p.style.setProperty("--dwb-bdr-pe", px(pr));
    p.style.setProperty("--dwb-bdr-ms", px(ms));
    p.style.setProperty("--dwb-bdr-me", px(me));
    if (mt != null) p.style.setProperty("--dwb-bdr-mt", px(mt));
    if (mb != null) p.style.setProperty("--dwb-bdr-mb", px(mb));
    p.style.setProperty("--dwb-bdr-img", imgs.length ? imgs.join(", ") : "none");
    p.style.setProperty("--dwb-bdr-pos", pos.join(", ") || "0 0");
    p.style.setProperty("--dwb-bdr-size", size.join(", ") || "auto");
    p.setAttribute("data-dwb-bdr", "");
    n++;
  }
  return n;
}

// Odstęp „automatyczny” (Normal (Web), łatka 29: 14 pt) w komórce tabeli: Word zdejmuje go przed
// PIERWSZYM akapitem komórki i po OSTATNIM (wyrocznia probe-autospacing.js 2026-11-18: jedyny akapit
// w komórce = jak zwykły tekst, dwa — 14 pt tylko między nimi). Sprawozdanie_zadanie_3: wiersze
// tabeli z opisami w Normal (Web) o 7,5 pt wyższe niż w Wordzie. Scope: komórki edytowanych akapitów.
function applyCellAutospacing(host, scope) {
  if (!host) return 0;
  const cells = scope ? new Set([...scope].map((p) => p.isConnected && p.closest?.("td, th")).filter(Boolean)) : host.querySelectorAll("section.docx td, section.docx th");
  let n = 0;
  for (const td of cells) {
    const kids = [...td.children].filter((c) => c.tagName === "P");
    kids.forEach((p) => { p.removeAttribute("data-dwb-as-first"); p.removeAttribute("data-dwb-as-last"); });
    const first = td.firstElementChild?.tagName === "P" ? td.firstElementChild : null;
    const last = td.lastElementChild?.tagName === "P" ? td.lastElementChild : null;
    if (first && getComputedStyle(first).getPropertyValue("--dwb-asb").trim() === "1") { first.setAttribute("data-dwb-as-first", ""); n++; }
    if (last && getComputedStyle(last).getPropertyValue("--dwb-asa").trim() === "1") { last.setAttribute("data-dwb-as-last", ""); n++; }
  }
  return n;
}

// Tryb zgodności pliku (w:compat/w:compatSetting compatibilityMode): 15 = Word 2013+. Brak ustawień
// albo brak wpisu — Word otwiera plik w trybie starszym (wyrocznia probe-table-indent.js: jak 14).
async function docxCompatMode(bytes) {
  try {
    const zip = await loadDocxZipCached(bytes);
    const xml = await zip.file("word/settings.xml")?.async("string");
    const m = xml && /compatibilityMode"[^>]*w:val="(\d+)"|w:val="(\d+)"[^>]*compatibilityMode"/.exec(xml);
    return m ? parseInt(m[1] || m[2], 10) || 0 : 0;
  } catch (_) { return 15; } // nie wiemy — bez zmian w układzie
}

// Wcięcie tabeli w trybie zgodności < 15 (wyrocznia probe-table-indent.js 2026-11-18): podane
// w:tblInd (wprost albo ze stylu, np. „Normal Table” 0 dxa) Word liczy do TEKSTU pierwszej komórki —
// lewa linia tabeli wychodzi przed margines o lewy margines komórki; w trybie 15 do linii. Bez
// tblInd linia stoi na marginesie w każdym trybie. Kolokwium 18.11 (bez settings.xml): tekst komórek
// 7,2 px dalej w prawo niż w Wordzie. --dwb-tblind z łatki 7 (vendor-libs.mjs).
function applyLegacyTableIndent(host, compat) {
  if (!host || compat >= 15) return 0;
  let n = 0;
  host.querySelectorAll("section.docx table").forEach((table) => {
    if (table.dataset.dwbTind != null || getComputedStyle(table).getPropertyValue("--dwb-tblind").trim() !== "1") return;
    const cell = table.rows[0]?.cells[0];
    if (!cell) return;
    // tekst komórki (za linią i marginesem komórki, jak je rysuje przeglądarka) staje tam, gdzie
    // stała lewa krawędź tabeli
    const ccs = getComputedStyle(cell);
    const scale = table.offsetWidth ? table.getBoundingClientRect().width / table.offsetWidth : 1;
    // lewa krawędź treści komórki zmierzona na pierwszym bloku (Chrome i Safari różnie liczą pół linii
    // przy border-collapse); bez bloku — z linii i marginesu komórki
    const blk = cell.firstElementChild;
    const contentLeft = blk ? blk.getBoundingClientRect().left - (parseFloat(getComputedStyle(blk).marginLeft) || 0) * scale
      : cell.getBoundingClientRect().left + (cell.clientLeft + (parseFloat(ccs.paddingLeft) || 0)) * scale;
    const shift = (contentLeft - table.getBoundingClientRect().left) / scale;
    if (!(shift > 0.05)) return;
    const ml = parseFloat(getComputedStyle(table).marginLeft) || 0;
    table.dataset.dwbTind = String(Math.round(shift * 1000) / 1000);
    table.style.marginLeft = `${Math.round((ml - shift) * 1000) / 1000}px`;
    n++;
  });
  return n;
}

// Pierwsza strona nowej sekcji (nie po jawnym podziale — tam odstęp znika całkiem, app.css): Word
// rysuje odstęp „przed” pierwszego akapitu pomniejszony o odstęp „po” ostatniego akapitu poprzedniej
// strony — łączenie odstępów jak między sąsiednimi akapitami (wyrocznia probe-before-top.js
// 2026-11-18: przed 16 pt, po 0 / 8 / 20 pt → 16 / 8 / 0 pt). Przez zmienną + regułę w app.css.
function applySectionStartSpacing(host) {
  if (!host) return 0;
  let n = 0;
  const pages = [...host.querySelectorAll(".docx-wrapper > section.docx")];
  pages.forEach((sec, i) => {
    const first = sec.querySelector(":scope > article:first-of-type > p:first-child");
    if (!first) return;
    first.style.removeProperty("--dwb-sect-mt");
    if (i === 0 || sec.hasAttribute("data-dwb-break-start")) return;
    const last = pages[i - 1].querySelector(":scope > article:last-of-type > :last-child");
    const after = last ? Math.max(0, parseFloat(getComputedStyle(last).marginBottom) || 0) : 0;
    const before = Math.max(0, parseFloat(getComputedStyle(first).marginTop) || 0);
    if (!(after > 0.05 && before > 0.05)) return;
    first.style.setProperty("--dwb-sect-mt", `${Math.round(Math.max(0, before - after) * 100) / 100}px`);
    n++;
  });
  return n;
}

// Komórka scalona w pionie (w:vMerge → rowspan): w Wordzie PIERWSZY wiersz scalenia ma co
// najmniej wysokość pierwszej linijki jej tekstu (bez odstępu przed), dalsze wiersze swoje minima,
// a całość rośnie, gdy treść jest wyższa. Przeglądarka rozkłada komórkę tylko na minima wierszy.
// Zmierzone w Wordzie na plikach testowych (2026-10-09): linijka 9,4 pt, minima 3,5 + 9,95 pt →
// Word 19,4 pt, przeglądarka 13,45 („ubezp” z konwersji PDF: tabele o 30 % za niskie, 4 strony
// zamiast 7). Wysokość linijki = interlinia pierwszego akapitu komórki.
// TYLKO wiersz, w którym KAŻDA komórka zaczyna scalenie w pionie (wyrocznia 2026-10-28): jedna
// zwykła komórka obok (też pusta) albo kontynuacja scalenia z wiersza wyżej — wiersz trzyma swoje
// minimum, a scalona treść rozkłada się na kolejne wiersze. Tabele z konwersji PDF („ubezp”: kwoty
// obok scalonego opisu) rosły w podglądzie o linijkę na scalenie, w Wordzie nie (pdf:score 93 → 79 %).
function rowsOfMergeStartsOnly(table) {
  const occ = [];
  [...table.rows].forEach((tr, r) => {
    let col = 0;
    for (const td of tr.cells) {
      while (occ[r]?.[col]) col++;
      for (let dr = 0; dr < Math.max(1, td.rowSpan); dr++) for (let dc = 0; dc < Math.max(1, td.colSpan); dc++) (occ[r + dr] ||= [])[col + dc] = { td, r0: r };
      col += Math.max(1, td.colSpan);
    }
  });
  const out = new Set();
  [...table.rows].forEach((tr, r) => {
    const slots = occ[r] || [];
    if (slots.length && [...slots].every((s) => s && s.r0 === r && s.td.rowSpan >= 2)) out.add(tr);
  });
  return out;
}
function applyMergedCellFirstLine(host) {
  if (!host) return 0;
  let n = 0;
  const onlyStarts = new Map(); // tabela → wiersze z samymi początkami scaleń
  host.querySelectorAll("section.docx td[rowspan]").forEach((td) => {
    if (td.rowSpan < 2) return;
    const p = td.querySelector("p");
    const tr = td.parentElement;
    if (!p || !p.textContent.trim() || tr?.tagName !== "TR") return;
    const table = tr.closest("table");
    if (!onlyStarts.has(table)) onlyStarts.set(table, rowsOfMergeStartsOnly(table));
    if (!onlyStarts.get(table).has(tr)) return;
    const cs = getComputedStyle(p);
    const lh = parseFloat(cs.lineHeight);
    if (!lh) return;
    const tcs = getComputedStyle(td);
    const need = lh + (parseFloat(tcs.paddingTop) || 0) + (parseFloat(tcs.paddingBottom) || 0);
    const cur = cssLengthPx(tr.style.height) || 0;
    if (need > cur + 0.1) { tr.style.height = `${Math.round(need * 100) / 100}px`; n++; }
  });
  return n;
}

// Obrazy zakotwiczone (łatka 15: data-dwb-anchor) — miejsce jak w Wordzie: poziomo względem
// strony / marginesu / kolumny, pionowo względem strony / marginesu / akapitu, przesunięciem albo
// wyrównaniem. Obraz zostaje w swoim akapicie (edycja i zapis go widzą) i stoi bezwzględnie
// WZGLĘDEM AKAPITU (position: relative na <p> — ten sam punkt odniesienia w podglądzie i w podglądzie
// wydruku, gdzie akapity są przenoszone na kartki). Oblewanie tekstem (wrapSquare/Tight/Through):
// niewidoczne „rezerwacje” (span.dwb-anchor-wrap, float) na początku akapitu, ułożone od skrajnego
// — kilka obrazów po jednej stronie też stoi na swoich miejscach; ujemny margin-top = obraz
// wystający nad akapit zabiera miejsce tylko tam, gdzie zachodzi na tekst. Liczenie stron pomija
// obraz (.dwb-anchor-abs) i rezerwacje. Strona akapitu w długiej sekcji: z jego położenia.
// Kotwica w nagłówku/stopce: pion zostaje z docx-preview (względem akapitu), ale poziom liczymy
// od kolumny/marginesu/strony jak Word — docx-preview przesuwał od wcięcia akapitu (logo w
// nagłówku podania: o lewe wcięcie 5,5 pt za daleko w prawo; przy „do lewej marginesu” też).
function alignHeaderAnchorX(el, d) {
  if (d.w !== "wrapNone" && !/^wrap(Square|Tight|Through|TopAndBottom)$/.test(d.w)) return;
  const sec = el.closest("section.docx");
  if (!sec) return;
  const scale = sec.getBoundingClientRect().height / sec.offsetHeight || 1;
  const cs = getComputedStyle(sec);
  const padL = parseFloat(cs.paddingLeft) || 0, padR = parseFloat(cs.paddingRight) || 0;
  const pageW = sec.offsetWidth;
  const img = el.querySelector("img, svg");
  const w = cssLengthPx(el.style.width) || cssLengthPx(img?.style.width) || (img ? img.getBoundingClientRect().width / scale : 0);
  const hF = d.hr === "page" ? [0, pageW] : d.hr === "leftMargin" ? [0, padL] : d.hr === "rightMargin" ? [pageW - padR, pageW] : [padL, pageW - padR];
  let x = hF[0] + (cssLengthPx(d.ho) ?? 0);
  if (d.ha === "right" || d.ha === "outside") x = hF[1] - w;
  else if (d.ha === "center") x = (hF[0] + hF[1] - w) / 2;
  else if (d.ha === "left" || d.ha === "inside") x = hF[0];
  const now = cssLengthPx(el.style.left) ?? 0;
  const left = (el.getBoundingClientRect().left - sec.getBoundingClientRect().left) / scale;
  const next = Math.round((now + x - left) * 100) / 100;
  if (Math.abs(next - now) > 0.2) el.style.left = `${next}px`;
}

// Minimalna szerokość paska tekstu obok obrazu w Wordzie (wyrocznia Worda: 16 pt pominięte,
// 21 pt opływane → 18 pt = 0,25 cala = 24 px przy 96 dpi).
const DWB_WRAP_MIN_STRIP = 24;
const DWB_WRAP_IGNORE_SEL = ".dwb-anchor-abs, .dwb-anchor-wrap, .dwb-wrap-hole, .dwb-anchor-slot, .cm-mark, br[data-dwb-ph]";

function anchorDistPx(v, fallback) {
  if (v === 0 || v === "0") return 0;
  const px = cssLengthPx(v);
  return px != null ? px : fallback;
}

function wrapRound2(v) {
  return Math.round(v * 100) / 100;
}

function withWrapGuard(fn) {
  window.__dwbWrapBusy = (window.__dwbWrapBusy || 0) + 1;
  try {
    return fn();
  } finally {
    queueMicrotask(() => { window.__dwbWrapBusy = Math.max(0, (window.__dwbWrapBusy || 1) - 1); });
  }
}

function isWrapIgnoredNode(node) {
  return node?.nodeType === 1 && !!node.matches?.(DWB_WRAP_IGNORE_SEL);
}

function isWrapAtomicEl(el) {
  if (!el || el.nodeType !== 1) return false;
  const tag = el.tagName;
  if (tag === "IMG" || tag === "SVG" || tag === "CANVAS" || tag === "BR") return true;
  if (el.classList?.contains("docx-tab") || el.classList?.contains("ff-field")) return true;
  const cm = el.dataset?.cmKind;
  return cm === "math" || cm === "note" || cm === "sym" || cm === "obj";
}

function paraCaretOffset(p, targetNode, targetOffset) {
  if (!p || !targetNode || !p.contains(targetNode)) return null;
  let total = 0;
  let found = false;
  function walk(node) {
    if (found) return;
    if (node === targetNode) {
      if (node.nodeType === 3) { total += targetOffset; found = true; return; }
      if (node.nodeType === 1) {
        const lim = Math.min(targetOffset, node.childNodes.length);
        for (let i = 0; i < lim; i++) walk(node.childNodes[i]);
        found = true;
        return;
      }
    }
    if (isWrapIgnoredNode(node)) return;
    if (node.nodeType === 3) { total += node.data.length; return; }
    if (node.nodeType !== 1) return;
    if (node.tagName === "BR") { total += 1; return; }
    if (isWrapAtomicEl(node)) { total += 1; return; }
    for (let c = node.firstChild; c; c = c.nextSibling) {
      walk(c);
      if (found) return;
    }
  }
  walk(p);
  return found ? total : null;
}

function locateParaCaret(p, target) {
  let pos = 0;
  let last = null;
  function walk(node) {
    if (isWrapIgnoredNode(node)) return null;
    if (node.nodeType === 3) {
      const len = node.data.length;
      if (target <= pos + len) return { node, offset: Math.max(0, target - pos) };
      pos += len;
      last = { node, offset: len };
      return null;
    }
    if (node.nodeType !== 1) return null;
    if (node.tagName === "BR" || isWrapAtomicEl(node)) {
      const idx = Array.prototype.indexOf.call(node.parentNode.childNodes, node);
      if (target <= pos) return { node: node.parentNode, offset: idx };
      pos += 1;
      last = { node: node.parentNode, offset: idx + 1 };
      return null;
    }
    for (let c = node.firstChild; c; c = c.nextSibling) {
      const hit = walk(c);
      if (hit) return hit;
    }
    return null;
  }
  const hit = walk(p);
  return hit || last || { node: p, offset: 0 };
}

function saveSectionSelection(sec) {
  const sel = window.getSelection?.();
  if (!sel || !sel.rangeCount || !sec) return null;
  const aP = /** @type {Element | null} */ (sel.anchorNode?.nodeType === 1 ? sel.anchorNode : sel.anchorNode?.parentElement)?.closest?.("p");
  const fP = /** @type {Element | null} */ (sel.focusNode?.nodeType === 1 ? sel.focusNode : sel.focusNode?.parentElement)?.closest?.("p");
  if ((!aP || !sec.contains(aP)) && (!fP || !sec.contains(fP))) return null;
  return {
    aP: aP && sec.contains(aP) ? aP : null,
    aOff: aP && sec.contains(aP) ? paraCaretOffset(aP, sel.anchorNode, sel.anchorOffset) : null,
    fP: fP && sec.contains(fP) ? fP : null,
    fOff: fP && sec.contains(fP) ? paraCaretOffset(fP, sel.focusNode, sel.focusOffset) : null,
    aNode: sel.anchorNode,
    aNodeOff: sel.anchorOffset,
    fNode: sel.focusNode,
    fNodeOff: sel.focusOffset,
  };
}

function restoreSectionSelection(saved) {
  if (!saved) return;
  const sel = window.getSelection?.();
  if (!sel) return;
  try {
    const a = saved.aP && saved.aOff != null ? locateParaCaret(saved.aP, saved.aOff) : { node: saved.aNode, offset: saved.aNodeOff };
    const f = saved.fP && saved.fOff != null ? locateParaCaret(saved.fP, saved.fOff) : { node: saved.fNode, offset: saved.fNodeOff };
    if (!a?.node?.isConnected || !f?.node?.isConnected) return;
    if (typeof sel.setBaseAndExtent === "function") sel.setBaseAndExtent(a.node, a.offset, f.node, f.offset);
    else {
      const r = document.createRange();
      r.setStart(a.node, a.offset);
      r.setEnd(f.node, f.offset);
      sel.removeAllRanges();
      sel.addRange(r);
    }
  } catch (_) { /* zaznaczenie mogło zniknąć przy zmianie DOM */ }
}

function mergeSplitSiblings(leftEl, rightEl) {
  if (!leftEl || !rightEl || leftEl.nodeType !== 1 || rightEl.nodeType !== 1 || leftEl.tagName !== rightEl.tagName) return;
  const boundaryLeft = leftEl.lastChild;
  const boundaryRight = rightEl.firstChild;
  while (rightEl.firstChild) leftEl.appendChild(rightEl.firstChild);
  rightEl.remove();
  if (boundaryLeft?.nodeType === 3 && boundaryRight?.nodeType === 3) {
    boundaryLeft.appendData(boundaryRight.data);
    boundaryRight.remove();
  } else if (boundaryLeft?.nodeType === 1 && boundaryRight?.nodeType === 1 && boundaryRight.dataset?.dwbWrapSplit === "1") {
    mergeSplitSiblings(boundaryLeft, boundaryRight);
  }
}

function clearParagraphWrap(p) {
  if (!p) return;
  withWrapGuard(() => {
    p.querySelectorAll(".dwb-anchor-wrap").forEach((x) => x.remove());
    const holes = [...p.querySelectorAll(".dwb-wrap-hole")];
    for (let i = holes.length - 1; i >= 0; i--) {
      const h = holes[i];
      const prev = h.previousSibling;
      const next = h.nextSibling;
      h.remove();
      if (next?.nodeType === 1 && next.dataset?.dwbWrapSplit === "1" && prev?.nodeType === 1 && prev.tagName === next.tagName) {
        mergeSplitSiblings(prev, next);
      } else if (prev?.nodeType === 3 && next?.nodeType === 3) {
        prev.appendData(next.data);
        next.remove();
      }
    }
    // gdyby jakiś rozdzielony span został po zewnętrznej edycji — scal bez śladu
    const splits = [...p.querySelectorAll('[data-dwb-wrap-split="1"]')];
    for (let i = splits.length - 1; i >= 0; i--) {
      const s = splits[i];
      delete s.dataset.dwbWrapSplit;
      if (s.previousSibling?.nodeType === 1 && s.previousSibling.tagName === s.tagName) mergeSplitSiblings(s.previousSibling, s);
    }
    if (p.dataset.dwbWrapMt != null) {
      delete p.dataset.dwbWrapMt;
      p.style.removeProperty("--dwb-wrap-mt");
    }
    delete p.dataset.dwbWrapped;
  });
}

function isDecoratedInlineAncestor(el) {
  if (!el || el.nodeType !== 1) return false;
  const cs = getComputedStyle(el);
  if (cs.backgroundColor && !/^(transparent|rgba\(0,\s*0,\s*0,\s*0\))$/.test(cs.backgroundColor)) return true;
  if (cs.textDecorationLine && cs.textDecorationLine !== "none") return true;
  if ((parseFloat(cs.borderTopWidth) || 0) > 0 || (parseFloat(cs.borderBottomWidth) || 0) > 0
    || (parseFloat(cs.borderLeftWidth) || 0) > 0 || (parseFloat(cs.borderRightWidth) || 0) > 0) return true;
  return false;
}

function makeWrapSpan(cls, css) {
  const sp = document.createElement("span");
  sp.className = cls;
  sp.setAttribute("contenteditable", "false");
  sp.setAttribute("aria-hidden", "true");
  if (css) sp.style.cssText = css;
  return sp;
}

function insertWrapHoleAt(targetNode, targetOffset, holeCss, extraClass, p, atoms, fromIdx) {
  const hole = makeWrapSpan(extraClass ? `dwb-wrap-hole ${extraClass}` : "dwb-wrap-hole", holeCss);
  let origText = null;
  let rightText = null;
  let splitOff = 0;
  let refNode = targetNode;
  if (targetNode.nodeType === 3) {
    if (targetOffset > 0 && targetOffset < targetNode.data.length) {
      origText = targetNode;
      splitOff = targetOffset;
      rightText = targetNode.splitText(targetOffset);
      refNode = rightText;
      for (let k = fromIdx; k < atoms.length; k++) {
        if (atoms[k].node === origText && atoms[k].start >= splitOff) {
          atoms[k].node = rightText;
          atoms[k].start -= splitOff;
          atoms[k].end -= splitOff;
        }
      }
    } else if (targetOffset >= targetNode.data.length) {
      refNode = targetNode.nextSibling;
    }
  }

  // Jeśli miejsce wstawienia leży wewnątrz podświetlonego / podkreślonego spanu albo linku,
  // rozcinamy tymczasowo tylko ten dekorowany element, żeby tło/podkreślenie nie przecinało obrazu.
  const parentStart = targetNode.parentElement;
  let topDecor = null;
  for (let a = parentStart; a && a !== p; a = a.parentElement) {
    if (isDecoratedInlineAncestor(a)) topDecor = a;
  }
  const splitClones = [];
  if (topDecor) {
    let cur = refNode;
    let curParent = parentStart;
    while (curParent && curParent !== topDecor.parentElement) {
      const clone = curParent.cloneNode(false);
      clone.removeAttribute("id");
      clone.dataset.dwbWrapSplit = "1";
      while (cur) {
        const nxt = cur.nextSibling;
        clone.appendChild(cur);
        cur = nxt;
      }
      curParent.parentNode.insertBefore(clone, curParent.nextSibling);
      splitClones.push({ orig: curParent, clone });
      cur = clone;
      curParent = curParent.parentElement;
    }
    const topClone = splitClones[splitClones.length - 1].clone;
    topClone.parentNode.insertBefore(hole, topClone);
  } else if (refNode) {
    refNode.parentNode.insertBefore(hole, refNode);
  } else {
    parentStart.appendChild(hole);
  }
  return { hole, origText, rightText, splitOff, splitClones };
}

function undoWrapHole(ins, atoms, fromIdx) {
  if (!ins) return;
  const oldLen = ins.origText ? ins.origText.data.length : 0;
  ins.hole?.remove();
  for (let i = ins.splitClones.length - 1; i >= 0; i--) {
    const { orig, clone } = ins.splitClones[i];
    if (orig?.isConnected && clone?.isConnected) mergeSplitSiblings(orig, clone);
  }
  if (ins.origText && ins.rightText) {
    if (ins.origText.isConnected && ins.rightText.isConnected) {
      ins.origText.appendData(ins.rightText.data);
      ins.rightText.remove();
    }
    for (let k = fromIdx; k < atoms.length; k++) {
      if (atoms[k].node === ins.rightText) {
        atoms[k].node = ins.origText;
        atoms[k].start += oldLen;
        atoms[k].end += oldLen;
      }
    }
  }
}

function collectWrapAtoms(p) {
  const atoms = [];
  function walk(node) {
    if (isWrapIgnoredNode(node)) return;
    if (node.nodeType === 3) {
      const data = node.data;
      let i = 0;
      while (i < data.length) {
        if (data[i] === "\n") {
          atoms.push({ node, start: i, end: i + 1, isSpace: false, isBreak: true });
          i++;
          continue;
        }
        if (data[i] === " " || data[i] === "\t") {
          let j = i + 1;
          while (j < data.length && (data[j] === " " || data[j] === "\t")) j++;
          atoms.push({ node, start: i, end: j, isSpace: true, isBreak: false });
          i = j;
          continue;
        }
        let j = i;
        while (j < data.length && data[j] !== " " && data[j] !== "\t" && data[j] !== "\n") {
          j++;
          if (data[j - 1] === "-" || data[j - 1] === "\u00AD") break;
        }
        atoms.push({ node, start: i, end: j, isSpace: false, isBreak: false });
        i = j;
      }
      return;
    }
    if (node.nodeType !== 1) return;
    if (node.tagName === "BR") {
      atoms.push({ el: node, isSpace: false, isBreak: true });
      return;
    }
    if (isWrapAtomicEl(node)) {
      atoms.push({ el: node, isSpace: false, isBreak: false });
      return;
    }
    for (let c = node.firstChild; c; c = c.nextSibling) walk(c);
  }
  walk(p);
  return atoms;
}

function measureParaTextBottom(p, secRect, scale) {
  const range = document.createRange();
  let maxB = null;
  function walk(node) {
    if (isWrapIgnoredNode(node)) return;
    if (node.nodeType === 3) {
      if (!node.data || !node.data.replace(/\uFEFF/g, "")) return;
      range.selectNodeContents(node);
      for (const r of range.getClientRects()) {
        if (r.height > 0.5) {
          const b = (r.bottom - secRect.top) / scale;
          if (maxB === null || b > maxB) maxB = b;
        }
      }
      return;
    }
    if (node.nodeType !== 1) return;
    if (isWrapAtomicEl(node) && node.tagName !== "BR") {
      const inner = getComputedStyle(node).display === "inline" ? node.querySelector("img, svg, canvas") : null;
      const r = (inner || node).getBoundingClientRect();
      if (r.height > 0.5 && r.width > 0.5) {
        const b = (r.bottom - secRect.top) / scale;
        if (maxB === null || b > maxB) maxB = b;
      }
      return;
    }
    for (let c = node.firstChild; c; c = c.nextSibling) walk(c);
  }
  walk(p);
  return maxB;
}

function applyLineWrapHoles(p, boxes, secRect, scale, cL, cR) {
  const atoms = collectWrapAtoms(p);
  if (!atoms.length) return;
  const sorted = [...boxes].sort((a, b) => a.blockL - b.blockL || a.exT - b.exT);
  const maxExB = Math.max(...sorted.map((b) => b.exB));
  const justified = getComputedStyle(p).textAlign === "justify";
  const range = document.createRange();

  const measure = (a) => {
    if (!a) return null;
    if (a.el) {
      const inner = getComputedStyle(a.el).display === "inline" ? a.el.querySelector("img, svg, canvas") : null;
      const r = (inner || a.el).getBoundingClientRect();
      return r.width > 0 || r.height > 0
        ? { L: (r.left - secRect.left) / scale, T: (r.top - secRect.top) / scale, R: (r.right - secRect.left) / scale, B: (r.bottom - secRect.top) / scale }
        : null;
    }
    if (!a.node?.isConnected) return null;
    range.setStart(a.node, a.start);
    range.setEnd(a.node, a.end);
    const rects = range.getClientRects();
    if (!rects.length) return null;
    const r0 = rects[0];
    const r1 = rects[rects.length - 1];
    return {
      L: (r0.left - secRect.left) / scale,
      T: (r0.top - secRect.top) / scale,
      R: (r1.right - secRect.left) / scale,
      B: (r1.bottom - secRect.top) / scale,
    };
  };

  const hitBox = (r) => {
    for (const b of sorted) {
      if (b.exT < r.B - 1.5 && b.exB > r.T + 1.5 && r.R > b.blockL + 0.5 && r.L < b.blockR - 0.5) return b;
    }
    return null;
  };

  const MAX_HOLES = 180;
  let holes = 0;
  let prevIdx = -1;
  let prevLineT = -Infinity;
  let prevWordR = cL;
  let lastHandledKey = "";

  for (let i = 0; i < atoms.length && holes < MAX_HOLES;) {
    const a = atoms[i];
    if (a.isSpace || a.isBreak) {
      if (a.isBreak) prevIdx = -1;
      i++;
      continue;
    }
    const r = measure(a);
    if (!r) { i++; continue; }
    if (r.T >= maxExB + 2) break;
    if (prevIdx >= 0 && Math.abs(r.T - prevLineT) > 4) prevIdx = -1;

    const b = hitBox(r);
    if (!b) {
      prevIdx = i;
      prevLineT = r.T;
      prevWordR = r.R;
      lastHandledKey = "";
      i++;
      continue;
    }

    const key = `${i}:${Math.round(r.T)}:${Math.round(b.blockL)}:${Math.round(b.blockR)}`;
    if (key === lastHandledKey) { i++; continue; }
    lastHandledKey = key;

    const wordW = r.R - r.L;
    const targetL = b.blockR;
    const targetNode = a.el || a.node;
    const targetOff = a.el ? 0 : a.start;

    // 1) Słowo mieści się po prawej stronie przeszkody w tej samej linijce
    if (targetL < cR - 2 && targetL + wordW <= cR + 1.5) {
      const gapW = Math.max(0, wrapRound2(targetL - r.L));
      const ins = insertWrapHoleAt(targetNode, targetOff, `width:${gapW}px;`, "", p, atoms, i);
      holes++;
      const r2 = measure(a);
      if (r2 && r2.T <= r.T + 4) {
        // Wyrównanie wyjustowane: jeśli rozciągnięcie spacji wypchnęło poprzednie słowo w obraz, cofnij na poprzednie słowo
        if (justified && prevIdx >= 0) {
          const pr2 = measure(atoms[prevIdx]);
          if (pr2 && pr2.R > b.blockL + 1.5) {
            undoWrapHole(ins, atoms, i);
            i = prevIdx;
            prevIdx = -1;
            continue;
          }
        }
        if (Math.abs(r2.L - targetL) > 0.75) {
          const adj = Math.max(0, wrapRound2(gapW + targetL - r2.L));
          ins.hole.style.width = `${adj}px`;
          const r3 = measure(a);
          if (r3 && r3.T > r.T + 4) ins.hole.style.width = `${gapW}px`;
        }
        const rFinal = measure(a) || r2;
        prevIdx = i;
        prevLineT = rFinal.T;
        prevWordR = rFinal.R;
        const bNext = hitBox(rFinal);
        if (bNext && bNext !== b) continue; // kolejne zdjęcie dalej w prawo w tej samej linijce
        i++;
        continue;
      }
      // Słowo jednak zawinęło się do nowej linijki — cofnij próbny dystans i przejdź do przypadku 2/3
      undoWrapHole(ins, atoms, i);
    }

    // 2) Słowo nie mieści się już po prawej, ale przed nim w tej linijce jest tekst — dokończ linijkę, żeby słowo zeszło niżej
    if (prevIdx >= 0) {
      const pa = atoms[prevIdx];
      const fillW = Math.max(1, wrapRound2(cR - prevWordR - 0.5));
      if (pa.el) {
        const hole = makeWrapSpan("dwb-wrap-hole", `width:${fillW}px;`);
        pa.el.parentNode.insertBefore(hole, pa.el.nextSibling);
      } else {
        insertWrapHoleAt(pa.node, pa.end, `width:${fillW}px;`, "", p, atoms, prevIdx + 1);
      }
      holes++;
      prevIdx = -1;
      const r2 = measure(a);
      if (r2 && r2.T > r.T + 2) continue; // oceń to samo słowo w nowej linijce
      i++;
      continue;
    }

    // 3) Pierwsze słowo w linijce nie mieści się ani z lewej, ani z prawej — zsuń pod przeszkodę
    const skipH = Math.max(1, Math.ceil(b.exB - r.T));
    insertWrapHoleAt(targetNode, targetOff, `width:100%;height:${skipH}px;`, "dwb-wrap-hole-skip", p, atoms, i);
    holes++;
    prevIdx = -1;
    const r2 = measure(a);
    if (r2 && r2.T > r.T + 2) continue;
    i++;
  }
}

function classifyBoxesForPara(boxes, cL, cR) {
  const out = [];
  for (const b of boxes) {
    if (b.kind === "tb") {
      out.push({ ...b, eff: "tb", blockL: cL, blockR: cR });
      continue;
    }
    const leftAvail = Math.max(0, b.exL - cL);
    const rightAvail = Math.max(0, cR - b.exR);
    const wt = b.wt || "bothSides";
    if (wt === "left") {
      if (leftAvail >= DWB_WRAP_MIN_STRIP) out.push({ ...b, eff: "right", blockL: b.exL, blockR: cR });
      else out.push({ ...b, eff: "tb", blockL: cL, blockR: cR });
    } else if (wt === "right") {
      if (rightAvail >= DWB_WRAP_MIN_STRIP) out.push({ ...b, eff: "left", blockL: cL, blockR: b.exR });
      else out.push({ ...b, eff: "tb", blockL: cL, blockR: cR });
    } else if (wt === "largest") {
      if (Math.max(leftAvail, rightAvail) < DWB_WRAP_MIN_STRIP) out.push({ ...b, eff: "tb", blockL: cL, blockR: cR });
      else if (leftAvail > rightAvail) out.push({ ...b, eff: "right", blockL: b.exL, blockR: cR });
      else out.push({ ...b, eff: "left", blockL: cL, blockR: b.exR });
    } else {
      // bothSides (domyślne w Wordzie)
      if (leftAvail >= DWB_WRAP_MIN_STRIP && rightAvail >= DWB_WRAP_MIN_STRIP) {
        out.push({ ...b, eff: "both", blockL: b.exL, blockR: b.exR });
      } else if (leftAvail >= DWB_WRAP_MIN_STRIP) {
        out.push({ ...b, eff: "right", blockL: b.exL, blockR: cR });
      } else if (rightAvail >= DWB_WRAP_MIN_STRIP) {
        out.push({ ...b, eff: "left", blockL: cL, blockR: b.exR });
      } else {
        out.push({ ...b, eff: "tb", blockL: cL, blockR: cR });
      }
    }
  }
  return out;
}

function canUsePureFloatWrap(classified) {
  if (classified.some((b) => b.eff === "both")) return false;
  const tbs = classified.filter((b) => b.eff === "tb");
  if (tbs.length > 1) return false;
  if (tbs.length === 1 && classified.length > 1) return false;
  for (const side of ["left", "right"]) {
    const arr = classified.filter((b) => b.eff === side).sort((a, b) => a.exT - b.exT);
    for (let i = 1; i < arr.length; i++) {
      if (arr[i].exT < arr[i - 1].exB - 1) return false; // dwa obrazy na tej samej wysokości po tej samej stronie
    }
  }
  return true;
}

function applyPureFloatWrap(p, classified, secRect, scale, pBoxTop, cL, cR, cT) {
  // Przypadek „Góra i dół” (jeden blok pełnej szerokości)
  if (classified.length === 1 && classified[0].eff === "tb") {
    const b = classified[0];
    const topOff = Math.max(0, wrapRound2(b.exT - cT));
    const hTB = Math.max(0, wrapRound2(b.exB - Math.max(cT, b.exT)));
    if (hTB <= 0.5) return false;
    const textBot = measureParaTextBottom(p, secRect, scale);
    // Cały niepusty akapit zaczyna się już w strefie obrazu → zsuwamy cały akapit margin-top,
    // żeby tło/ramka (np. ramka „Spróbuj”) nie rozciągała się na pusty obszar nad tekstem.
    if (topOff <= 1 && textBot !== null) {
      const curMt = parseFloat(getComputedStyle(p).marginTop) || 0;
      const wantTop = b.exB;
      const delta = wantTop - pBoxTop;
      if (delta > 0.5) {
        p.dataset.dwbWrapMt = "1";
        p.style.setProperty("--dwb-wrap-mt", `${wrapRound2(curMt + delta)}px`);
        // Kompensacja zapadania marginesów CSS (margin collapsing) z poprzednim akapitem
        const actualTop = (p.getBoundingClientRect().top - secRect.top) / scale;
        const err = wantTop - actualTop;
        if (Math.abs(err) > 0.75) {
          p.style.setProperty("--dwb-wrap-mt", `${wrapRound2(Math.max(0, curMt + delta + err))}px`);
        }
        return true;
      }
      return false;
    }
    if (textBot === null) {
      // Pusty akapit kotwicy — zachowujemy rezerwację wysokości wewnątrz akapitu
      const ph = makeWrapSpan("dwb-anchor-wrap dwb-anchor-wrap-tb", `display:block;clear:both;width:100%;height:${wrapRound2(topOff + hTB)}px;`);
      p.prepend(ph);
      return true;
    }
    // Akapit ma tekst NAD obrazem: dwuelementowy spacer CSS (wiersze nad exT na pełną szerokość!)
    const els = [];
    if (topOff > 0.5) els.push(makeWrapSpan("dwb-anchor-wrap dwb-anchor-wrap-spacer", `float:left;width:0;height:${topOff}px;`));
    els.push(makeWrapSpan("dwb-anchor-wrap dwb-anchor-wrap-tb", `float:left;${topOff > 0.5 ? "clear:left;" : ""}width:100%;height:${hTB}px;`));
    p.prepend(...els);
    const afterBot = measureParaTextBottom(p, secRect, scale);
    if (afterBot !== null && afterBot <= cT + topOff + 1) {
      els.forEach((x) => x.remove());
      return false;
    }
    return true;
  }

  // Przypadek jednostronnego opływania (lewo i/lub prawo, z opcjonalnym odsunięciem od góry bez blokowania wierszy nad obrazem)
  const created = [];
  for (const side of ["left", "right"]) {
    const arr = classified.filter((b) => b.eff === side).sort((a, b) => a.exT - b.exT);
    if (!arr.length) continue;
    let curY = cT;
    let hasPrev = false;
    for (const b of arr) {
      const startY = Math.max(curY, b.exT);
      const hVis = Math.max(0, wrapRound2(b.exB - startY));
      if (hVis <= 0.5) continue;
      const topGap = Math.max(0, wrapRound2(startY - curY));
      const blockW = side === "left" ? Math.max(0, wrapRound2(b.exR - cL)) : Math.max(0, wrapRound2(cR - b.exL));
      if (blockW <= 0.5) continue;
      let sp = null;
      if (topGap > 0.5) {
        sp = makeWrapSpan("dwb-anchor-wrap dwb-anchor-wrap-spacer", `float:${side};${hasPrev ? `clear:${side};` : ""}width:0;height:${topGap}px;`);
        created.push({ el: sp, isSpacer: true, side });
        hasPrev = true;
      }
      const fl = makeWrapSpan("dwb-anchor-wrap", `float:${side};${hasPrev ? `clear:${side};` : ""}width:${blockW}px;height:${hVis}px;`);
      created.push({ el: fl, isSpacer: false, side, startY, hVis, spacer: sp });
      hasPrev = true;
      curY = b.exB;
    }
  }
  if (!created.length) return false;
  p.prepend(...created.map((x) => x.el));

  // Przycinamy floaty do końca rzeczywistego tekstu tego akapitu, żeby float z ramki z paddingiem
  // nie wylewał się z błędnym przesunięciem w kolejny akapit — kolejny akapit policzy własne opływanie.
  const textBot = measureParaTextBottom(p, secRect, scale);
  let kept = 0;
  for (const item of created) {
    if (item.isSpacer) continue;
    if (textBot === null || textBot <= item.startY + 1) {
      item.el.remove();
      item.spacer?.remove();
    } else {
      const maxH = Math.max(1, Math.ceil(textBot - item.startY));
      if (item.hVis > maxH + 1) item.el.style.height = `${maxH}px`;
      kept++;
    }
  }
  // Gdyby został samotny spacer bez floatu po nim na danej stronie, usuwamy
  for (const item of created) {
    if (item.isSpacer && item.el.isConnected) {
      let hasFollowing = false;
      for (const other of created) {
        if (!other.isSpacer && other.side === item.side && other.el.isConnected) { hasFollowing = true; break; }
      }
      if (!hasFollowing) item.el.remove();
    }
  }
  return kept > 0;
}

function syncAnchorAbsEl(box, secRect, scale) {
  if (!box.anchorEl?.isConnected || !box.anchorP?.isConnected) return;
  const pr = box.anchorP.getBoundingClientRect();
  const pcs = getComputedStyle(box.anchorP);
  const pPadL = (pr.left - secRect.left) / scale + (parseFloat(pcs.borderLeftWidth) || 0);
  const pPadT = (pr.top - secRect.top) / scale + (parseFloat(pcs.borderTopWidth) || 0);
  const nextL = wrapRound2(box.x - pPadL);
  const nextT = wrapRound2(box.y - pPadT);
  if (Math.abs((cssLengthPx(box.anchorEl.style.left) ?? 0) - nextL) > 0.25) box.anchorEl.style.left = `${nextL}px`;
  if (Math.abs((cssLengthPx(box.anchorEl.style.top) ?? 0) - nextT) > 0.25) box.anchorEl.style.top = `${nextT}px`;
}

function sheetIndexForY(sec, y) {
  if (typeof window.dwbSnap === "undefined") return 0;
  const sh = window.dwbSnap.sheetAt(sec, y);
  return sh ? Math.round(sh.top) : 0;
}

// Wspólny silnik oblewania dla jednej sekcji (Edycja, Czytanie, Podgląd wydruku, skalowanie na żywo).
function layoutSectionWraps(sec, opts = {}) {
  if (!sec || !sec.isConnected) return 0;
  const pageRel = /^(page|margin|topMargin|bottomMargin)$/;
  const off = (v) => cssLengthPx(v) ?? 0;
  const savedSel = opts.preserveSelection === false ? null : saveSectionSelection(sec);

  return withWrapGuard(() => {
    const scale = sec.getBoundingClientRect().height / sec.offsetHeight || 1;
    const cs = getComputedStyle(sec);
    const padL = parseFloat(cs.paddingLeft) || 0, padR = parseFloat(cs.paddingRight) || 0;
    const padT = parseFloat(cs.paddingTop) || 0, padB = parseFloat(cs.paddingBottom) || 0;
    const pageW = sec.offsetWidth;
    const pageH = parseFloat(cs.minHeight) || pageW * Math.SQRT2;
    const bodyH = Math.max(1, pageH - padT - padB);

    // 1) Najpierw sprzątamy stare opływanie w całej sekcji, żeby pomiar akapitów był czysty
    const paras = opts.paragraphs
      ? [...opts.paragraphs]
      : [...sec.querySelectorAll(":scope > article p, :scope > ol p, :scope > ul p")].filter((p) => !p.closest("td, th, header, footer"));
    paras.forEach((p) => {
      if (p.dataset.dwbWrapped || p.dataset.dwbWrapMt || p.querySelector(".dwb-anchor-wrap, .dwb-wrap-hole")) {
        clearParagraphWrap(p);
      }
    });

    const sr = sec.getBoundingClientRect();
    let boxes = [];

    if (opts.boxes) {
      boxes = opts.boxes.map((b) => ({ ...b }));
    } else {
      const computeX = (d, w) => {
        const hF = d.hr === "page" ? [0, pageW] : d.hr === "leftMargin" ? [0, padL] : d.hr === "rightMargin" ? [pageW - padR, pageW] : [padL, pageW - padR];
        if (d.ha === "right" || d.ha === "outside") return hF[1] - w;
        if (d.ha === "center") return (hF[0] + hF[1] - w) / 2;
        if (d.ha === "left" || d.ha === "inside") return hF[0];
        return hF[0] + off(d.ho);
      };
      const computeY = (d, sheetTop, sheetH, sPt, sPb, pTop, pH, h) => {
        const vF = d.vr === "page" ? [sheetTop, sheetTop + sheetH]
          : d.vr === "margin" ? [sheetTop + sPt, sheetTop + sheetH - sPb]
          : d.vr === "topMargin" ? [sheetTop, sheetTop + sPt]
          : d.vr === "bottomMargin" ? [sheetTop + sheetH - sPb, sheetTop + sheetH]
          : [pTop, pTop + pH];
        if (d.va === "bottom" || d.va === "outside") return vF[1] - h;
        if (d.va === "center") return (vF[0] + vF[1] - h) / 2;
        if (d.va === "top" || d.va === "inside") return vF[0];
        return vF[0] + off(d.vo);
      };

      const anchors = [...sec.querySelectorAll("[data-dwb-anchor]")];
      for (const el of anchors) {
        if (el.classList.contains("is-dragging")) continue;
        let d;
        try { d = JSON.parse(el.dataset.dwbAnchor); } catch (_) { continue; }
        const wrapText = /^wrap(Square|Tight|Through)$/.test(d.w);
        const wrapTB = d.w === "wrapTopAndBottom";
        if (!wrapText && !wrapTB && !(d.w === "wrapNone" && !(d.hr === "page" && d.vr === "page"))) continue;
        if (el.closest("header, footer") && !el.closest("td")) { alignHeaderAnchorX(el, d); continue; }
        if (el.closest("td, header, footer")) continue;
        const p = el.closest("p");
        if (!p) continue;
        if (getComputedStyle(p).position === "static") p.style.position = "relative";

        const pr = p.getBoundingClientRect();
        const pcs = getComputedStyle(p);
        const pTop = (pr.top - sr.top) / scale;
        const pH = pr.height / scale;
        const pPadL = (pr.left - sr.left) / scale + (parseFloat(pcs.borderLeftWidth) || 0);
        const pPadT = pTop + (parseFloat(pcs.borderTopWidth) || 0);
        const sheet = opts.sheetForY
          ? opts.sheetForY(pTop)
          : (typeof window.dwbSnap !== "undefined" ? window.dwbSnap.sheetAt(sec, pTop) : null);
        const sheetTop = sheet ? sheet.top : Math.max(0, Math.floor((pTop - padT) / bodyH)) * pageH;
        const sheetH = (sheet && sheet.H) || pageH;
        const sPt = (sheet && sheet.pt) || padT;
        const sPb = (sheet && sheet.pb) || padB;

        const img = el.querySelector("img, svg");
        let w, h, x, y;
        if (opts.live && el.classList.contains("dwb-anchor-abs")) {
          const ir = (img || el).getBoundingClientRect();
          w = ir.width / scale;
          h = ir.height / scale;
          x = (ir.left - sr.left) / scale;
          y = (ir.top - sr.top) / scale;
        } else {
          w = (wrapTB ? 0 : cssLengthPx(el.style.width)) || cssLengthPx(img?.style.width) || (img ? img.getBoundingClientRect().width / scale : 0);
          h = (wrapTB ? 0 : cssLengthPx(el.style.height)) || cssLengthPx(img?.style.height) || (img ? img.getBoundingClientRect().height / scale : 0);
          x = computeX(d, w);
          y = computeY(d, sheetTop, sheetH, sPt, sPb, pTop, pH, h);
          el.style.position = "absolute";
          el.style.float = "none";
          el.style.margin = "0";
          el.style.left = `${wrapRound2(x - pPadL)}px`;
          el.style.top = `${wrapRound2(y - pPadT)}px`;
          el.style.zIndex = d.b ? "-1" : "1";
          el.classList.add("dwb-anchor-abs");
          el.__dwbPageY = y - sheetTop;
          if (wrapText || wrapTB) { el.style.width = `${wrapRound2(w)}px`; el.style.height = `${wrapRound2(h)}px`; }
        }
        if (wrapText || wrapTB) {
          const dl = anchorDistPx(d.dl, 12);
          const dr = anchorDistPx(d.dr, 12);
          const dt = anchorDistPx(d.dt, 0);
          const db = anchorDistPx(d.db, 0);
          boxes.push({
            kind: wrapTB ? "tb" : "sq",
            wt: d.wt || "bothSides",
            x, y, w, h,
            dl, dr, dt, db,
            exL: x - dl, exR: x + w + dr,
            exT: y - dt, exB: y + h + db,
            anchorEl: el,
            anchorP: p,
            d,
            vrPage: pageRel.test(d.vr || ""),
            sheetKey: sheet ? Math.round(sheet.top) : 0,
          });
        }
      }
    }

    if (!boxes.length) {
      restoreSectionSelection(savedSel);
      return 0;
    }

    const hasGapBands = !opts.boxes && !!sec.querySelector(":scope > .dwb-page-gap-band");
    const hasSheets = hasGapBands || (!opts.boxes && !!opts.sheetForY);
    let wrappedCount = 0;

    // 2) Przechodzimy po wszystkich akapitach od góry do dołu: każdy nachodzący akapit dostaje własne opływanie
    for (const p of paras) {
      const pr = p.getBoundingClientRect();
      if (!pr.width) continue;
      const pcs = getComputedStyle(p);
      const bL = parseFloat(pcs.borderLeftWidth) || 0;
      const bR = parseFloat(pcs.borderRightWidth) || 0;
      const bT = parseFloat(pcs.borderTopWidth) || 0;
      const padPL = parseFloat(pcs.paddingLeft) || 0;
      const padPR = parseFloat(pcs.paddingRight) || 0;
      const padPT = parseFloat(pcs.paddingTop) || 0;
      const pBoxTop = (pr.top - sr.top) / scale;
      const pBoxBottom = (pr.bottom - sr.top) / scale;
      const cL = (pr.left - sr.left) / scale + bL + padPL;
      const cR = (pr.right - sr.left) / scale - bR - padPR;
      const cT = pBoxTop + bT + padPT;

      // Jeśli wcześniejszy akapit zmienił wysokość, aktualizujemy pozycję obrazów zakotwiczonych w tym akapicie
      for (const box of boxes) {
        if (box.anchorP !== p || opts.live || opts.boxes) continue;
        if (box.vrPage) {
          syncAnchorAbsEl(box, sr, scale);
        } else {
          const pH = pr.height / scale;
          const vF = [pBoxTop, pBoxTop + pH];
          let ny = vF[0] + off(box.d.vo);
          if (box.d.va === "bottom" || box.d.va === "outside") ny = vF[1] - box.h;
          else if (box.d.va === "center") ny = (vF[0] + vF[1] - box.h) / 2;
          else if (box.d.va === "top" || box.d.va === "inside") ny = vF[0];
          if (Math.abs(ny - box.y) > 0.5) {
            box.y = ny;
            box.exT = ny - box.dt;
            box.exB = ny + box.h + box.db;
            syncAnchorAbsEl(box, sr, scale);
          }
        }
      }

      const pSheet = hasSheets ? (opts.sheetForY ? Math.round((opts.sheetForY(pBoxTop + 2)?.top) || 0) : sheetIndexForY(sec, pBoxTop + 2)) : 0;
      // Bez fizycznych odstępów między stronami (print-preview src) obrazy zakotwiczone do akapitu (!b.vrPage)
      // płyną ciurkiem z tekstem — nie wolno ich odfiltrować po starym sheetKey sprzed zdjęcia dziur
      const candidates = boxes.filter((b) => (!(hasGapBands || (hasSheets && b.vrPage)) || b.sheetKey === pSheet) && b.exB > cT + 0.5 && b.exT < pBoxBottom + 600);
      if (!candidates.length) continue;
      if (candidates.every((b) => b.exT >= pBoxBottom - 1)) continue;

      const classified = classifyBoxesForPara(candidates, cL, cR);
      if (canUsePureFloatWrap(classified)) {
        if (applyPureFloatWrap(p, classified, sr, scale, pBoxTop, cL, cR, cT)) {
          p.dataset.dwbWrapped = "1";
          wrappedCount++;
        }
      } else {
        applyLineWrapHoles(p, classified, sr, scale, cL, cR);
        p.dataset.dwbWrapped = "1";
        wrappedCount++;
      }

      // Po ewentualnym przesunięciu tego akapitu (np. wrapTopAndBottom margin-top) trzymamy obraz w miejscu
      for (const box of boxes) {
        if (box.anchorP === p && !opts.live && !opts.boxes) syncAnchorAbsEl(box, sr, scale);
      }
    }

    // 3) Końcowa synchronizacja obrazów zakotwiczonych do strony (gdy wcześniejszy akapit się rozciągnął)
    if (!opts.live && !opts.boxes) {
      for (const box of boxes) {
        if (box.vrPage) syncAnchorAbsEl(box, sr, scale);
      }
    }

    restoreSectionSelection(savedSel);
    return wrappedCount;
  });
}

function relayoutSectionWrapsInHost(host) {
  if (!host) return 0;
  let n = 0;
  host.querySelectorAll("section.docx").forEach((sec) => {
    if (sec.querySelector(".dwb-anchor-abs[data-dwb-anchor], [data-dwb-wrapped], [data-dwb-wrap-mt]")) {
      n += layoutSectionWraps(sec);
    }
  });
  return n;
}

function positionAnchoredDrawings(host) {
  if (!host) return 0;
  let n = 0;
  host.querySelectorAll("section.docx").forEach((sec) => {
    const anchors = sec.querySelectorAll("[data-dwb-anchor]");
    if (!anchors.length) return;
    n += layoutSectionWraps(sec, { preserveSelection: false });
  });
  return n;
}

// Po ułożeniu stron (page-breaks.js): obrazy zakotwiczone do strony / marginesu w wielostronicowej
// sekcji section.docx dostają przesunięcie o górę kartki akapitu kotwicy (sheetAt) oraz aktualne
// opływanie tekstu na wszystkich nachodzących akapitach.
function relayoutAnchoredDrawings(wrapper) {
  if (!wrapper || typeof window.dwbSnap === "undefined") return 0;
  let n = 0;
  const pageRel = /^(page|margin|topMargin|bottomMargin)$/;
  const off = (v) => cssLengthPx(v) ?? 0;
  const computeX = (d, pageW, padL, padR, w) => {
    const hF = d.hr === "page" ? [0, pageW] : d.hr === "leftMargin" ? [0, padL] : d.hr === "rightMargin" ? [pageW - padR, pageW] : [padL, pageW - padR];
    if (d.ha === "right" || d.ha === "outside") return hF[1] - w;
    if (d.ha === "center") return (hF[0] + hF[1] - w) / 2;
    if (d.ha === "left" || d.ha === "inside") return hF[0];
    return hF[0] + off(d.ho);
  };
  const computeY = (d, sheetTop, sheetH, padT, padB, h) => {
    const vF = d.vr === "page" ? [sheetTop, sheetTop + sheetH]
      : d.vr === "margin" ? [sheetTop + padT, sheetTop + sheetH - padB]
      : d.vr === "topMargin" ? [sheetTop, sheetTop + padT]
      : [sheetTop + sheetH - padB, sheetTop + sheetH];
    if (d.va === "bottom" || d.va === "outside") return vF[1] - h;
    if (d.va === "center") return (vF[0] + vF[1] - h) / 2;
    if (d.va === "top" || d.va === "inside") return vF[0];
    return vF[0] + off(d.vo);
  };

  wrapper.querySelectorAll("section.docx > .dwb-page-anchor:not(.is-dragging)").forEach((el) => {
    const sec = el.parentElement;
    const p = el.__dwbAnchorP;
    if (!sec?.matches("section.docx") || !p?.isConnected) return;
    const s = window.dwbSnap.scaleOf(sec);
    const sr = sec.getBoundingClientRect();
    const pTop = (p.getBoundingClientRect().top - sr.top) / s;
    const sheet = window.dwbSnap.sheetAt(sec, pTop);
    const cs = getComputedStyle(sec);
    const sheetTop = sheet ? sheet.top : 0;
    const sheetH = (sheet && sheet.H) || parseFloat(cs.minHeight) || sec.offsetHeight;
    const padT = (sheet && sheet.pt) || parseFloat(cs.paddingTop) || 0;
    const padB = (sheet && sheet.pb) || parseFloat(cs.paddingBottom) || 0;
    const padL = parseFloat(cs.paddingLeft) || 0;
    const padR = parseFloat(cs.paddingRight) || 0;
    let d = null;
    try { if (el.dataset.dwbAnchor) d = JSON.parse(el.dataset.dwbAnchor); } catch (_) { d = null; }
    const img = el.querySelector("img, svg");
    const w = cssLengthPx(img?.style.width) || (img ? img.getBoundingClientRect().width / s : 0);
    const h = cssLengthPx(img?.style.height) || (img ? img.getBoundingClientRect().height / s : 0);
    const targetTop = d && pageRel.test(d.vr)
      ? computeY(d, sheetTop, sheetH, padT, padB, h)
      : (el.__dwbBaseTop ?? (cssLengthPx(el.style.top) || 0)) + sheetTop;
    const curTop = cssLengthPx(el.style.top) ?? 0;
    if (Math.abs(targetTop - curTop) > 0.5) {
      el.style.top = `${wrapRound2(targetTop)}px`;
      n++;
    }
    if (d && (d.ha || (d.hr && d.hr !== "page"))) {
      const targetLeft = computeX(d, sec.offsetWidth, padL, padR, w);
      const curLeft = cssLengthPx(el.style.left) ?? 0;
      if (Math.abs(targetLeft - curLeft) > 0.5) {
        el.style.left = `${wrapRound2(targetLeft)}px`;
        n++;
      }
    }
    el.__dwbPageY = targetTop - sheetTop;
  });

  if (!wrapper.closest?.(".doc-reflow-mode")) {
    wrapper.querySelectorAll("section.docx").forEach((sec) => {
      if (sec.querySelector(".dwb-anchor-abs:not(.is-dragging)[data-dwb-anchor]")) {
        n += layoutSectionWraps(sec);
      }
    });
  }

  // Obrazy „Przed tekstem / Za tekstem” (wrapNone) w wielostronicowej sekcji: jak w prawdziwym
  // Wordzie nie przechodzą przez przerwę na następną kartkę — przycinamy je równo do krawędzi strony.
  wrapper.querySelectorAll("section.docx").forEach((sec) => {
    const hasBands = !!sec.querySelector(":scope > .dwb-page-gap-band");
    const sr = sec.getBoundingClientRect();
    const s = window.dwbSnap.scaleOf(sec);
    const clearClip = (node) => {
      if (node.style.clipPath) node.style.clipPath = "";
      const inner = node.querySelector("img, svg");
      if (inner?.style.clipPath) inner.style.clipPath = "";
    };
    sec.querySelectorAll(".dwb-anchor-abs:not(.is-dragging), :scope > .dwb-page-anchor:not(.is-dragging)").forEach((el) => {
      if (el.closest("td, header, footer")) return;
      let d = null;
      try { if (el.dataset.dwbAnchor) d = JSON.parse(el.dataset.dwbAnchor); } catch (_) { d = null; }
      if (!d || d.w !== "wrapNone") { clearClip(el); return; }
      if (!hasBands) { clearClip(el); return; }
      const p = el.__dwbAnchorP || el.closest("p");
      const refY = p?.isConnected ? (p.getBoundingClientRect().top - sr.top) / s : (el.getBoundingClientRect().top - sr.top) / s;
      const sheet = window.dwbSnap.sheetAt(sec, refY);
      if (!sheet || !(sheet.H > 0)) { clearClip(el); return; }
      const er0 = el.getBoundingClientRect();
      const clipTarget = er0.height > 2 ? el : el.querySelector("img, svg");
      if (!clipTarget) return;
      if (clipTarget !== el && el.style.clipPath) el.style.clipPath = "";
      const er = clipTarget.getBoundingClientRect();
      const top = (er.top - sr.top) / s;
      const bottom = (er.bottom - sr.top) / s;
      const clipTop = Math.max(0, sheet.top - top);
      const clipBot = Math.max(0, bottom - (sheet.top + sheet.H));
      const nextClip = clipTop > 0.5 || clipBot > 0.5 ? `inset(${Math.ceil(clipTop)}px 0px ${Math.ceil(clipBot)}px 0px)` : "";
      if (clipTarget.style.clipPath !== nextClip) clipTarget.style.clipPath = nextClip;
    });
  });

  return n;
}

// Akapit kończący się ręcznym końcem wiersza (w:br, Shift+Enter): w Wordzie znak akapitu stoi w
// NASTĘPNEJ linijce, więc „tekst⏎(Shift+Enter)” to dwie linijki, a dwa same w:br — trzy. Przeglądarka
// nie robi linijki za <br> na końcu bloku („Podsumowanie dla porządkowych”: akapit z dwoma
// łamaniami pod tytułem o linijkę niższy niż w Wordzie, cała strona przesunięta). Dokładamy
// <br data-dwb-ph> — ten sam znacznik „pusty wiersz tylko dla oka”, którego używa Edycja (zapis go
// pomija, docx-run-styles.js).
function addTrailingBreakLines(host) {
  if (!host) return 0;
  let n = 0;
  host.querySelectorAll("section.docx p").forEach((p) => { if (addTrailingBreakLine(p)) n++; });
  return n;
}

// Jeden akapit (też po Enterze za łamaniem wiersza: znacznik przechodzi do nowego akapitu, a w starym
// „⏎” zostawało jedną linijką zamiast dwóch — docx-inline-edit.js splitParagraphDomAtCaret).
function addTrailingBreakLine(p) {
  let last = p.lastChild;
  while (last) {
    if (last.nodeType === 3 && !last.data.length) { last = last.previousSibling; continue; }
    if (last.nodeType === 1 && last.tagName !== "BR" && !last.matches?.("[contenteditable=false], img, svg")) {
      if (last.lastChild) { last = last.lastChild; continue; }
      if (last.previousSibling) { last = last.previousSibling; continue; } // pusty <span> po podziale akapitu
    }
    break;
  }
  if (last?.nodeType !== 1 || last.tagName !== "BR" || last.dataset.dwbPh || last.closest(".dwb-page-break")) return false;
  const ph = document.createElement("br");
  ph.dataset.dwbPh = "1";
  last.after(ph);
  return true;
}

// Spacje na końcu akapitu wyrównanego do prawej / do środka „wiszą” za marginesem — jak w Wordzie
// (PDF z Worda, podanie do dziekana: „Dziekan  ”, „Dziekanat ”, „PODANIE ” równo z marginesem).
// Przeglądarka (white-space: pre-wrap) wiesza tylko spacje w środkowych linijkach, a w OSTATNIEJ
// liczy je do wyrównania: tekst stał 3–9 px w lewo (do środka o połowę). Szerokość spacji z
// ostatniej linijki → --dwb-trail, a puste ::after z ujemnym marginesem skraca linijkę o tyle (app.css).
// Bez zmian w DOM-ie przebiegów (zapis ich nie widzi).
const TRAIL_WS = /[ \u2002\u2003\u2009]+$/; // spacje zwykłe/drukarskie; twarda (U+00A0) w Wordzie nie wisi
function hangTrailingSpaces(host) {
  if (!host) return 0;
  let n = 0;
  host.querySelectorAll("section.docx p").forEach((p) => { if (hangTrailingSpace(p)) n++; });
  return n;
}

function hangTrailingSpace(p) {
  // Zapis TYLKO przy zmianie: przeliczanie granic stron słucha zmian stylu akapitów, a samo wstawia
  // do nich przerwy — dawne „zdejmij i ustaw” przy każdej mutacji kręciło się z nim w kółko
  // (przewodnik w Edycji: granice stron przeskakiwały, menu „Układ” zamykało się od przewijania).
  const cur = parseFloat(p.style.getPropertyValue("--dwb-trail")) || 0;
  const set = (w) => {
    if (w > 0.5) { if (Math.abs(w - cur) > 0.3) p.style.setProperty("--dwb-trail", `${Math.round(w * 100) / 100}px`); return true; }
    if (cur) p.style.removeProperty("--dwb-trail");
    return false;
  };
  const al = p.style.textAlign || getComputedStyle(p).textAlign;
  const trail = p.textContent.match(TRAIL_WS);
  if (!trail || !/^(right|end|center)$/.test(al)) return set(0);
  // Miara z WYNIKU, nie z szerokości spacji: WebKit część spacji końcowych sam wiesza (prostokąt
  // spacji bywa ucięty), Chromium żadnej — liczy się, gdzie naprawdę kończy się ostatnia litera.
  const tw = document.createTreeWalker(p, NodeFilter.SHOW_TEXT);
  let lastNode = null, lastIdx = -1;
  for (let t; (t = tw.nextNode());) {
    if (t.parentElement.closest("[contenteditable=false]")) continue;
    for (let i = t.data.length - 1; i >= 0; i--) if (/\S/.test(t.data[i]) && t.data[i] !== "\u00a0") { lastNode = t; lastIdx = i; break; }
  }
  if (!lastNode) return set(0);
  const range = document.createRange();
  range.setStart(lastNode, lastIdx);
  range.setEnd(lastNode, lastIdx + 1);
  const end = [...range.getClientRects()].pop();
  if (!end) return set(cur);
  const cs = getComputedStyle(p);
  const box = p.getBoundingClientRect();
  const scale = p.offsetWidth ? box.width / p.offsetWidth : 1;
  const right = box.right - (parseFloat(cs.paddingRight) + parseFloat(cs.borderRightWidth)) * scale;
  let w = (right - end.right) / scale;
  if (al === "center") {
    // do środka: przesunięcie o połowę — luka z prawej minus luka z lewej ostatniej linijki
    range.selectNodeContents(p);
    const line = [...range.getClientRects()].filter((r) => r.width && Math.abs(r.bottom - end.bottom) < 2);
    const lineLeft = Math.min(...line.map((r) => r.left));
    const oneLine = [...range.getClientRects()].every((r) => !r.width || Math.abs(r.bottom - end.bottom) < 2);
    const left = box.left + (parseFloat(cs.paddingLeft) + parseFloat(cs.borderLeftWidth) + (oneLine ? parseFloat(cs.textIndent) || 0 : 0)) * scale;
    w = ((right - end.right) - (lineLeft - left)) / scale;
  }
  // pomiar z obecnym przesunięciem: bez niego luka byłaby większa dokładnie o nie (do prawej
  // tekst stoi o cur w prawo, do środka o cur/2 — w obu wzorach wychodzi + cur)
  w += cur;
  // nie więcej niż te spacje mogą zająć (tekst odsunięty od krawędzi z innego powodu zostaje)
  const cap = trail[0].length * parseFloat(cs.fontSize) * 0.7 + 1;
  return set(Math.min(w, cap * 2));
}

// Przebieg bez znaków (same spacje, tabulatory albo pusty) nie buduje wysokości linijki — w Wordzie
// liczą się tylko fragmenty z tekstem (wyrocznia: tabulator / spacja / pusty przebieg Calibri 28 pt
// obok tekstu Arial 8 pt — linijka dalej 12,33 px; u nas 36–55 px). Podanie do dziekana: tabulator
// w kroju akapitu (Calibri 11) przed podpisem 8 pt i spacja 10 pt w nagłówku podnosiły linijki.
// Akapit z samych spacji też (jego linijkę daje znak akapitu — applyWordLineMetrics: wsOnly).
function zeroWhitespaceRuns(host) {
  if (!host) return 0;
  let n = 0;
  host.querySelectorAll("section.docx p").forEach((p) => { n += zeroWhitespaceRun(p); });
  return n;
}

function zeroWhitespaceRun(p) {
  // z tekstem — linijkę budują fragmenty z literami; z samych spacji — znak akapitu (applyWordLineMetrics)
  const hasText = p.textContent.length > 0;
  let n = 0;
  p.querySelectorAll("span").forEach((sp) => {
    // rysunek pływający (kotwica, positionAnchoredDrawings) nie należy do linijki — przebieg z samym
    // logo w nagłówku też jej nie podnosi (Word); obiekt w tekście (inline) już tak
    const anchorOnly = sp.querySelector("[data-dwb-anchor]") && ![...sp.querySelectorAll(EMPTY_P_CONTENT)].some((el) => !el.closest("[data-dwb-anchor]"));
    const ws = hasText && !/\S/.test(sp.textContent) && !sp.matches("[contenteditable=false]") && (anchorOnly || !sp.querySelector(EMPTY_P_CONTENT));
    if (ws !== sp.classList.contains("dwb-ws-run")) sp.classList.toggle("dwb-ws-run", ws);
    // niewidoczny (bez podkreślenia, tła, kropek tabulatora): pudełko przypięte do góry linijki —
    // zerowe pudełko na linii bazowej stoi w połowie wysokości swoich liter i duży krój dalej
    // podnosił linijkę o kilka px; widoczny zostaje na linii bazowej (podkreślnik formularza)
    // Tylko krój WIĘKSZY niż tekst akapitu — mniejszy i tak nie podnosi linijki, a przypięta spacja
    // na łamaniu wiersza zostawiała kursor ↓ w poprzedniej linijce (test caret, punkt listy).
    // Tabulator też — jego pudełko stoi wtedy od góry linijki w rozmiarze tekstu akapitu (app.css),
    // więc dalej da się w nie kliknąć (kursor przed/za tabulatorem w Edycji, test tab-caret).
    let hide = false;
    const cs = ws && !anchorOnly ? getComputedStyle(sp) : null;
    if (cs && parseFloat(cs.fontSize) > (parseFloat(p.style.fontSize) || parseFloat(getComputedStyle(p).fontSize)) + 0.5) {
      hide = cs.textDecorationLine === "none" && /^(transparent|rgba\(0, 0, 0, 0\))$/.test(cs.backgroundColor) && !sp.matches(".tab-dot, .tab-line") && !sp.querySelector(".tab-dot, .tab-line");
    }
    if (hide !== sp.classList.contains("dwb-ws-hide")) sp.classList.toggle("dwb-ws-hide", hide);
    if (ws) n++;
  });
  // rozłożony tabulator (inline-block, app.css) mierzy pudełko w rozmiarze AKAPITU, nie swoim
  const fs = n ? getComputedStyle(p).fontSize : "";
  if (fs && p.style.getPropertyValue("--dwb-fs") !== fs) p.style.setProperty("--dwb-fs", fs);
  else if (!fs && p.style.getPropertyValue("--dwb-fs")) p.style.removeProperty("--dwb-fs");
  return n;
}

// Symbol spoza kroju tekstu: Word rysuje go krojem zastępczym i linijka bierze JEGO wysokość
// (wyrocznia 2026-10-25, Arial 11 pt, interlinia 1,15 = 19,33 px): ✓ ✗ ☐ ⛶ (Segoe UI Symbol) +2,7–3 px,
// ＋ (pełna szerokość, MS Mincho) +2,3 px. Strzałki, operatory i znaki techniczne (U+2190–23FF) spoza
// zestawu zwykłych krojów (WGL4: ← → ↔ ≤ ≠ ∑ √ ⌂ … są w Arialu, Times i Calibri — bez zmian):
// ⌘ ↶ ⇄ ⋯ — krój zastępczy 1,172 em (wyrocznia probe-sym-pitch.js 2026-11-18: Arial i Times 11 pt,
// 1,15: +0,287 pt na akapit; Calibri 1,221 em wyższy sam — bez zmian). Dawniej wpisane jako ~0:
// tabela skrótów „przewodnika” 1,4 pt niższa niż w Wordzie.
// Przeglądarka przy interlinii liczbowej metryk kroju zastępczego nie bierze — linijki z symbolami
// były niższe („przewodnik”: −6 px na stronie). Dodatek liczymy na każdą linijkę z takim symbolem
// (metryka kroju w em × rozmiar × mnożnik interlinii akapitu − wysokość linijki) i dokładamy akapitowi
// jako dopełnienie od dołu: wysokość akapitu jak w Wordzie, bez zmian w DOM-ie tekstu. Dawniej
// <span> z większą interlinią przy znaku — pudełko w środku linijki rozjeżdżało się z pomiarem
// granic stron po literach i w Edycji granice przeskakiwały (test przewodnika, menu „Układ”).
const FALLBACK_SYM = /[\u2190-\u23FF\u2600-\u27BF\u2B00-\u2BFF]|[\u3000-\u9FFF\uAC00-\uD7AF\uFF00-\uFFEF]|[\uD83C-\uD83E][\uDC00-\uDFFF]/g;
const FALLBACK_CJK = /[\u3000-\u9FFF\uAC00-\uD7AF\uFF00-\uFFEF]/;
const FALLBACK_TECH = /[\u2190-\u23FF]/;
// U+2190–23FF obecne w zwykłych krojach (WGL4) — rysowane krojem tekstu, linijka bez zmian
const WGL4_TECH = new Set("←↑→↓↔↕↨∂∆∏∑−∕∙√∞∟∩∫≈≠≡≤≥⌂⌐⌠⌡");
const FALLBACK_EM = { seg: 1.315, cjk: 1.284, tech: 1.172 }; // Segoe UI Symbol, MS Mincho, ⌘ ⇄ ⋯ (wyrocznia)
const OWN_SYMBOL_FONT = /symbol|segoe|wingdings|webdings|dingbat|emoji|mincho|gothic|simsun|mingliu|yahei|malgun|batang|gulim|meiryo|hiragino|pingfang|noto sans cjk|noto serif cjk/i;
function addFallbackSymbolLines(host) {
  if (!host) return 0;
  let n = 0;
  host.querySelectorAll("section.docx p").forEach((p) => { if (addFallbackSymbolLine(p)) n++; });
  return n;
}

function addFallbackSymbolLine(p) {
  const had = p.dataset.dwbSymPad != null;
  const base = had ? parseFloat(p.dataset.dwbSymBase) || 0 : null;
  let extra = 0;
  FALLBACK_SYM.lastIndex = 0;
  const ratio = parseFloat(p.style.lineHeight);
  if (FALLBACK_SYM.test(p.textContent) && ratio > 0 && !/(pt|px)$/.test(p.style.lineHeight) && !p.classList.contains("dwb-exact")) { // „dokładnie”: Word nie podnosi
    const pcs = getComputedStyle(p);
    const m = ratio / wordLineFactor(pcs.fontFamily);
    const lineH = parseFloat(pcs.lineHeight) || 0;
    const scale = p.offsetHeight ? p.getBoundingClientRect().height / p.offsetHeight : 1;
    const perLine = new Map(); // góra linijki (px, zaokr.) → największa wysokość linijki z symbolem
    const range = document.createRange();
    const tw = document.createTreeWalker(p, NodeFilter.SHOW_TEXT);
    for (let t; (t = tw.nextNode());) {
      const el = t.parentElement;
      if (el.closest("[contenteditable=false], .docx-tab, sup, sub, .dwb-page-gap, .dwb-page-gap-spacer")) continue;
      const ecs = getComputedStyle(el);
      if (OWN_SYMBOL_FONT.test(ecs.fontFamily.split(",")[0])) continue;
      FALLBACK_SYM.lastIndex = 0;
      for (let mt; (mt = FALLBACK_SYM.exec(t.data));) {
        range.setStart(t, mt.index);
        range.setEnd(t, mt.index + mt[0].length);
        const r = range.getClientRects()[0];
        if (!r) continue;
        const tech = FALLBACK_TECH.test(mt[0]);
        if (tech && WGL4_TECH.has(mt[0])) continue;
        const h = parseFloat(ecs.fontSize) * FALLBACK_EM[tech ? "tech" : FALLBACK_CJK.test(mt[0]) ? "cjk" : "seg"] * m;
        const key = [...perLine.keys()].find((k) => Math.abs(k - r.top / scale) < 4) ?? r.top / scale;
        perLine.set(key, Math.max(perLine.get(key) || 0, h));
      }
    }
    perLine.forEach((h) => { extra += Math.max(0, h - lineH); });
  }
  // Dopełnienie przez zmienne + regułę w app.css (nie wprost w padding — reguła zostaje w jednym miejscu;
  // granice stron w punkcie granicznym trzyma histereza w page-breaks.js).
  if (extra < 0.3) {
    if (had) { p.style.removeProperty("--dwb-sym-pad"); p.style.removeProperty("--dwb-sym-b0"); delete p.dataset.dwbSymPad; delete p.dataset.dwbSymBase; }
    return false;
  }
  if (!had || Math.abs(parseFloat(p.dataset.dwbSymPad) - extra) > 0.2) {
    // dopełnienie wpisane w akapit (punktor, addMarkerLineSpace) — nie obliczone: ramka akapitu
    // (applyParagraphBorders) dokłada swoje regułą i liczy dopełnienie symbolu sama
    const b0 = had ? base : parseFloat(p.style.paddingBottom) || 0;
    p.dataset.dwbSymBase = String(b0);
    p.dataset.dwbSymPad = String(Math.round(extra * 100) / 100);
    p.style.setProperty("--dwb-sym-b0", `${b0}px`);
    p.style.setProperty("--dwb-sym-pad", `${Math.round(extra * 100) / 100}px`);
  }
  return true;
}

// Coś, co daje akapitowi linijkę mimo braku tekstu (obraz, wyspa, przerwa wiersza, pole).
const EMPTY_P_CONTENT = "img, svg, canvas, video, object, iframe, br, input, select, textarea, [contenteditable=false]";

// Krój „szkieletu” linijki = krój tekstu. Przeglądarka buduje linijkę także z niewidocznego
// szkieletu w kroju AKAPITU (styl domyślny, np. Calibri), gdy tekst jest w innym (Arial): różne
// proporcje góra/dół podnosiły linijkę o ~1 px — i tylko wtedy, gdy krój akapitu był już wczytany
// („CO-23”: raz 98 %, raz 58 % zgodności podglądu wydruku). Word liczy linijkę z samego tekstu.
// Punktor/numer listy bez własnego kroju zostaje przy dotychczasowym (--dwb-p-font, app.css).
// Fragment wzorcowy linijki: największy tekst, przy równym rozmiarze — najdłuższy; kroje symboli
// (punktor „” w Symbol/Wingdings jako pierwszy fragment akapitu z PDF) tylko, gdy nie ma innych.
const SYMBOL_FONT = /^["']?(symbol|wingdings( \d)?|webdings|zapf ?dingbats|marlett)["']?$/i;
function dominantRun(p) {
  let best = null, bestFs = 0, bestLen = 0, bestSym = true;
  p.querySelectorAll("span").forEach((sp) => {
    // tekst fragmentu: jego własne węzły tekstu i indeks górny/dolny w nim (podpis cały w <sup>)
    const own = [...sp.childNodes].map((n) => (n.nodeType === 3 ? n.data : n.nodeType === 1 && /^(SUP|SUB)$/.test(n.tagName) ? n.textContent : "")).join("").trim();
    if (!own || sp.closest("sup, sub")) return;
    const cs = getComputedStyle(sp);
    const fs = parseFloat(cs.fontSize);
    const sym = SYMBOL_FONT.test(cs.fontFamily.split(",")[0].trim());
    const better = (bestSym && !sym) || (sym === bestSym && (fs > bestFs + 0.01 || (Math.abs(fs - bestFs) <= 0.01 && own.length > bestLen)));
    if (!best || better) { best = sp; bestFs = fs; bestLen = own.length; bestSym = sym; }
  });
  return best;
}

function matchStrutFont(p, runFamily) {
  const own = getComputedStyle(p).fontFamily;
  if (!runFamily || own === runFamily) return;
  if (!p.style.getPropertyValue("--dwb-p-font")) p.style.setProperty("--dwb-p-font", own);
  p.style.fontFamily = runFamily;
}

// Punktor/numer listy w Wordzie ma cechy ZNAKU AKAPITU (gdy definicja listy ich nie podaje), nie
// tekstu: „WYKŁAD” — tekst 5 pt, znak akapitu (styl) 11 pt → punktor 11 pt i to on wyznacza
// wysokość linijki. Akapit dostaje rozmiar tekstu (applyWordLineMetrics), więc punktor zachowuje
// swój przez --dwb-p-size / --dwb-p-font (app.css, najniższa ważność — rozmiar z listy wygrywa).
function keepMarkerFont(p) {
  if (!/(^|\s)docx-num-/.test(p.className) || p.style.getPropertyValue("--dwb-p-size")) return;
  p.style.setProperty("--dwb-p-size", p.dataset.dwbMarkSize || getComputedStyle(p).fontSize);
  if (p.dataset.dwbMarkFont) p.style.setProperty("--dwb-p-font", withGenericFontFallback(`"${p.dataset.dwbMarkFont}"`) || `"${p.dataset.dwbMarkFont}"`);
}

// Kolejność stylów jak w Wordzie (OOXML): ustawienia domyślne → STYL TABELI → styl akapitu → styl
// znakowy → wprost. docx-preview pisze styl tabeli jako „table.docx_X span” — ważniejszy w CSS niż
// styl akapitu Normalny („.docx :where(p) span”, łatka 10), więc w tabeli wygrywał krój tabeli
// („Zapotrzebowanie”: Table Grid = Calibri, Normalny = Arial — Word pokazuje Arial, my Calibri).
// Reguły tekstu stylów tabel i ustawień domyślnych dostają najniższą ważność (:where) — kolejność
// w arkuszu (domyślne → style) zostaje, więc styl tabeli dalej wygrywa z domyślnymi.
// To samo dla odstępów/interlinii AKAPITU: „table.docx_X p” (0,1,2) wygrywał ze stylem akapitu
// „p.docx_normalny” / „.docx p, p.docx_normalny” (0,1,1) — w „Programie konserwacji” Normalny ma
// interlinię 250, Word ją bierze w komórkach, my brali pojedynczą ze stylu tabeli (wiersze niższe).
// Same ustawienia domyślne („.docx p” jako JEDYNY selektor reguły) → :where(.docx p) (0,0,0), styl
// tabeli → :where(table.docx_X) p (0,0,1): domyślne < tabela < styl akapitu, jak w Wordzie (podanie:
// Normalny bez odstępów — w komórkach pojedyncza interlinia stylu tabeli, nie 1,08 z domyślnych).
// Wołać PO applyRunDefaultsToParagraphs (szuka „.docx span”).
function lowerTableStylePrecedence(host) {
  if (!host) return 0;
  let n = 0;
  host.querySelectorAll("style").forEach((el) => {
    let rules;
    try { rules = el.sheet?.cssRules; } catch (_) { rules = null; }
    for (const rule of rules || []) {
      if (rule.type !== 1 || !rule.selectorText) continue;
      const parts = rule.selectorText.split(",").map((x) => x.trim());
      let changed = false;
      const out = parts.map((sel) => {
        let m = /^(\.[\w-]+) span$/.exec(sel); // ustawienia domyślne: „.docx span”
        if (m) { changed = true; return `:where(${m[1]}) span`; }
        m = /^(table\.[\w-]+(?:[ >][^,]*)?) span$/.exec(sel); // styl tabeli (też warunkowy: pierwszy wiersz…)
        if (m && !/:where\(/.test(m[1])) { changed = true; return `:where(${m[1]}) span`; }
        m = /^(table\.[\w-]+(?:[ >][^,]*)?) p$/.exec(sel); // akapit w stylu tabeli
        if (m && !/:where\(/.test(m[1])) { changed = true; return `:where(${m[1]}) p`; }
        m = /^(\.[\w-]+) p$/.exec(sel); // ustawienia domyślne akapitu — tylko reguła z tym jednym selektorem
        if (m && parts.length === 1) { changed = true; return `:where(${m[1]} p)`; }
        return sel;
      });
      if (changed) { try { rule.selectorText = out.join(", "); n++; } catch (_) { /* nieobsługiwany selektor */ } }
    }
  });
  return n;
}

// Punktor większy niż tekst (11 pt przy tekście 5 pt) w Wordzie podnosi pierwszą linijkę akapitu
// do swojej wysokości. U nas punktor stoi poza tekstem (absolute, .dwb-list-hang) — dokładamy
// różnicę jako dopełnienie (≈ 80 % nad tekstem, 20 % pod, jak wysokość nad/pod linią bazową),
// a punktor podnosimy o górne dopełnienie (--dwb-mk-top), żeby trzymał linię bazową tekstu.
// Interlinia „dokładnie” — bez zmian (Word też trzyma stałą wysokość).
let markerCanvas = null;
function markerGlyphHeight(b, mfs) {
  try {
    markerCanvas = markerCanvas || document.createElement("canvas").getContext("2d");
    markerCanvas.font = `${b.fontStyle} ${b.fontWeight} ${mfs}px ${b.fontFamily}`;
    const m = markerCanvas.measureText("•");
    const h = (m.fontBoundingBoxAscent || 0) + (m.fontBoundingBoxDescent || 0);
    if (h > 0) return h;
  } catch (_) { /* brak canvas — współczynnik kroju */ }
  return mfs * wordLineFactor(b.fontFamily);
}

function addMarkerLineSpace(p) {
  // Obniżony obrazek inline (<w:position>, np. wzór matematyczny): w Wordzie nie dokłada zejścia
  // czcionki pod dolną krawędzią rysunku (w CSS <span> dokładał ~4 px descender pod każdym wzorem).
  let maxInlineAbove = 0;
  const pfs0 = parseFloat(getComputedStyle(p).fontSize) || 0;
  for (const img of p.querySelectorAll(":scope > span img")) {
    const sp = img.closest("span");
    const box = sp ? [...sp.children].find((el) => el.tagName === "DIV") : null;
    if (box && getComputedStyle(box).position === "absolute") continue;
    const va = sp ? parseFloat(getComputedStyle(sp).verticalAlign) : 0;
    if (sp && va < -0.5 && box && sp.contains(box) && !sp.textContent?.trim()) {
      box.style.verticalAlign = sp.style.verticalAlign;
      sp.style.verticalAlign = "baseline";
      sp.style.fontSize = "0";
      sp.style.lineHeight = "0";
    }
    const h = parseFloat(img.style.height) ? img.getBoundingClientRect().height : 0;
    if (pfs0 && h > pfs0 * 1.15) {
      const above = h + (Number.isFinite(va) ? va : 0);
      if (above > maxInlineAbove) maxInlineAbove = above;
    }
  }
  if (!p.style.getPropertyValue("--dwb-p-size") || p.classList.contains("dwb-exact")) return;
  const b = getComputedStyle(p, "::before");
  if (!b.content || b.content === "none") return;
  const cs = getComputedStyle(p);
  const mfs = parseFloat(b.fontSize), pfs = parseFloat(cs.fontSize), plh = parseFloat(cs.lineHeight);
  // Wysoki obrazek inline w punkcie listy: Word trzyma punktor na linii bazowej pierwszej linijki.
  if (pfs && p.classList.contains("dwb-list-hang") && maxInlineAbove > pfs * 0.88 + 1) {
    p.style.setProperty("--dwb-mk-top", `${Math.round((maxInlineAbove - pfs * 0.88) * 100) / 100}px`);
    return;
  }
  if (!(mfs > pfs * 1.05) || !plh || !pfs) return;
  // wysokość punktora = zasięg liter JEGO kroju nad i pod linią bazową (bez odstępu kroju i bez
  // mnożnika interlinii) − linijka tekstu („WYKŁAD”: punktor Arial 11 pt przy tekście 5 pt i
  // interlinii 1,08 → Word 12,1 pt na punkt; Arial: 0,905 + 0,212 = 1,117 × 11 = 12,3)
  const extra = markerGlyphHeight(b, mfs) - plh;
  if (extra < 0.5) return;
  const top = Math.round(extra * 0.8 * 100) / 100;
  p.style.paddingTop = `${top}px`;
  p.style.paddingBottom = `${Math.round(extra * 0.2 * 100) / 100}px`;
  p.style.setProperty("--dwb-mk-top", `${-top}px`);
}

function wordLineFactor(fontFamily) {
  const first = String(fontFamily || "").split(",")[0].trim().replace(/^["']|["']$/g, "").toLowerCase();
  return WORD_LINE_FACTORS[first] || 1.17;
}

function applyWordLineMetrics(host) {
  const root = host?.querySelector?.(".docx-wrapper") || host;
  if (!root) return 0;
  const multiplierCache = new Map(); // klasa + inline line-height → mnożnik albo null (dokładny)
  let fixed = 0;
  root.querySelectorAll("section.docx p").forEach((p) => {
    // Pusty akapit (bez tekstu i obiektów) nie ma w przeglądarce żadnej linijki — jego wysokość
    // brała się z min-height = sam rozmiar czcionki stylu. W Wordzie to jedna linijka: rozmiar ×
    // interlinia × współczynnik kroju, gdzie rozmiar = fragmentu, jeśli akapit jakiś ma (np. z
    // kształtem, którego podgląd nie rysuje — linie do wypełnienia w „umowie najmu”), a bez
    // fragmentów = ZNAKU KOŃCA akapitu (w:pPr/w:rPr/w:sz, łatka 12).
    // Akapit z samych spacji/tabulatorów = pusty: linijka w rozmiarze ZNAKU akapitu, nie spacji
    // (wyrocznia: spacja 12 pt + znak 5 pt → 7,67 px; spacje 28 pt + znak 8 pt → 12 px; u nas
    // 18 i 43 px). Prodziekan: pusty wiersz-odstęp przed „Bardzo proszę…” o 5 px za wysoki.
    const wsOnly = p.textContent.length > 0 && !/\S/.test(p.textContent) && !p.querySelector(EMPTY_P_CONTENT);
    const empty = wsOnly || (!p.textContent.length && !p.querySelector(EMPTY_P_CONTENT));
    const emptyRun = empty && !wsOnly ? p.querySelector("span[style*='font-size']") : null;
    if (empty && !emptyRun && p.dataset.dwbMarkSize) p.style.fontSize = p.dataset.dwbMarkSize;
    if (empty && !emptyRun && p.dataset.dwbMarkFont) p.style.fontFamily = withGenericFontFallback(`"${p.dataset.dwbMarkFont}"`) || `"${p.dataset.dwbMarkFont}"`;
    // + klasa tabeli: styl tabeli ma własną interlinię („table.docx_tablegrid p { line-height: 1 }”) —
    // akapit bez klasy w komórce dostawał z pamięci mnożnik zwykłego akapitu (1,08 z docDefaults;
    // podanie do dziekana: każda linijka w tabeli o 1–1,5 px za wysoka)
    const key = `${p.className}|${p.style.lineHeight}|${p.closest("table")?.className || ""}`;
    let m = multiplierCache.get(key);
    if (m === undefined) {
      const prevFs = p.style.fontSize;
      p.style.fontSize = "100px";
      const a = parseFloat(getComputedStyle(p).lineHeight);
      p.style.fontSize = "200px";
      const b = parseFloat(getComputedStyle(p).lineHeight);
      p.style.fontSize = prevFs;
      m = Number.isFinite(a) && Number.isFinite(b) && Math.abs(b - 2 * a) < 1 ? a / 100 : null;
      multiplierCache.set(key, m);
    }
    if (!m && getComputedStyle(p).lineHeight === "normal") {
      // Bez interlinii w pliku (brak w:spacing w akapicie, stylu i docDefaults) = pojedyncza, jak w
      // Wordzie: rozmiar × współczynnik kroju. Przeglądarka brała „normal” z metryk swojego kroju
      // i z rozmiaru AKAPITU (stylu), nie tekstu — podpis 8 pt pod linią miał linijkę 12 pt, a
      // zwykły wiersz Times 13,5 pt zamiast 13,8 („A-RAVI-PROJEKT”: 15 pt dryfu na stronie).
      if (empty) {
        const cs = getComputedStyle(emptyRun || p);
        const fs = parseFloat(cs.fontSize);
        if (fs) p.style.minHeight = `${Math.round(fs * wordLineFactor(cs.fontFamily) * 100) / 100}px`;
        return;
      }
      // rozmiar linijki = największy tekst w akapicie (Word liczy linijkę z fragmentów)
      const big = dominantRun(p);
      const bigFs = big ? parseFloat(getComputedStyle(big).fontSize) : 0;
      if (big) keepMarkerFont(p);
      if (!big) {
        // bez tekstu, same łamania wiersza: linijki w kroju i rozmiarze znaku akapitu (Word)
        if (!p.querySelector("br")) return;
        if (p.dataset.dwbMarkSize) p.style.fontSize = p.dataset.dwbMarkSize;
        if (p.dataset.dwbMarkFont) p.style.fontFamily = withGenericFontFallback(`"${p.dataset.dwbMarkFont}"`) || `"${p.dataset.dwbMarkFont}"`;
        p.style.lineHeight = String(wordLineFactor(getComputedStyle(p).fontFamily));
        fixed++;
        return;
      }
      p.style.fontSize = `${bigFs}px`;
      p.style.lineHeight = String(wordLineFactor(getComputedStyle(big).fontFamily));
      matchStrutFont(p, getComputedStyle(big).fontFamily);
      addMarkerLineSpace(p);
      fixed++;
      return;
    }
    if (!m) {
      // Interlinia „dokładnie” (wartość w pt): wysokość linijki w przeglądarce bierze się też
      // z czcionki SAMEGO akapitu (domyślnej z dokumentu), nie tylko tekstu. Gdy tekst jest
      // mniejszy, każda linijka rosła o 1–2 pt (tabela z PDF „puchła” o 90 pt na stronie).
      // Word liczy tylko podaną wysokość — ustawiamy akapitowi rozmiar jego tekstu.
      if (/(pt|px)$/.test(p.style.lineHeight)) {
        p.classList.add("dwb-exact"); // fragmenty tekstu nie podnoszą linijki (CSS niżej)
        // docx-preview daje akapitowi min-height z domyślnej czcionki dokumentu — mały tekst
        // (podpis 6 pt przy domyślnych 10 pt) zajmował więcej miejsca niż w Wordzie. Wysokość
        // = podana wysokość linijki (pusty akapit-odstęp też ją ma — bez min-height miałby 0).
        if (p.style.minHeight || empty) p.style.minHeight = p.style.lineHeight;
        // pusty akapit zmniejszony do ~1 pt (pusta strona za tabelą, docx-inline-edit.js) — CSS
        // daje mu większe pole kliknięcia, pisanie w nim przywraca zwykłą wysokość
        const px = parseFloat(p.style.lineHeight) * (p.style.lineHeight.endsWith("pt") ? 4 / 3 : 1);
        p.classList.toggle("dwb-tiny-para", empty && px <= 3);
        const run = [...p.querySelectorAll("span")].find((sp) => sp.textContent.trim());
        if (run) {
          const fs = parseFloat(getComputedStyle(run).fontSize);
          if (fs && Math.abs(fs - parseFloat(getComputedStyle(p).fontSize)) > 0.1) {
            p.style.fontSize = `${fs}px`;
            fixed++;
          }
        }
      }
      return;
    }
    const run = empty ? emptyRun || p : dominantRun(p) || p.querySelector("span") || p;
    const cs = getComputedStyle(run);
    const fs = parseFloat(cs.fontSize);
    if (!fs) return;
    const ratio = Math.round(m * wordLineFactor(cs.fontFamily) * 1000) / 1000;
    if (!empty) keepMarkerFont(p);
    p.style.fontSize = `${fs}px`;
    p.style.lineHeight = String(ratio);
    if (!empty) { matchStrutFont(p, cs.fontFamily); addMarkerLineSpace(p); }
    if (empty) p.style.minHeight = `${Math.round(fs * ratio * 100) / 100}px`;
    fixed++;
  });
  return fixed;
}

// Brakujący krój → właściwy RODZAJ zastępczy. docx-preview pisze „font-family: Calibri” bez
// niczego dalej, więc gdy kroju (albo jego pogrubionej odmiany) nie ma na urządzeniu, przeglądarka
// brała czcionkę domyślną — na Androidzie szeryfową — a odmiana pogrubiona zastępnika Calibri
// potrafiła trafić w ZWYKŁY plik Roboto (pogrubienie znikało; zgłoszenie Mateusza z Androida,
// 2026-10-03). Dopisujemy „sans-serif” / „serif” / „monospace”: system wybiera wtedy swoją
// czcionkę danego rodzaju z prawdziwym pogrubieniem. Tam, gdzie krój jest, nic się nie zmienia.
const DOC_FONT_SANS = /^(calibri( light)?|aptos( display| narrow)?|arial( narrow| black)?|arial mt|helvetica( neue)?|verdana|tahoma|segoe ui( light| semibold)?|trebuchet ms|century gothic|franklin gothic( book| medium| demi)?|candara|corbel|gill sans( mt)?|open sans|roboto|lato|bahnschrift|carlito|liberation sans|dejavu sans|noto sans|source sans pro|montserrat|lucida sans( unicode)?|microsoft sans serif|ms sans serif)$/i;
const DOC_FONT_SERIF = /^(cambria|times new roman|times|georgia|garamond|book antiqua|palatino( linotype)?|constantia|caladea|century schoolbook|century|liberation serif|dejavu serif|noto serif|baskerville( old face)?|bookman old style|cambria math)$/i;
const DOC_FONT_MONO = /^(consolas|courier new|courier|lucida console|menlo|monaco|liberation mono|dejavu sans mono|cascadia (code|mono))$/i;

function withGenericFontFallback(value) {
  const v = String(value || "").trim();
  if (!v || v.includes(",") || v.includes("var(")) return null;
  const name = v.replace(/^["']|["']$/g, "").trim();
  const generic = DOC_FONT_SANS.test(name) ? "sans-serif" : DOC_FONT_SERIF.test(name) ? "serif" : DOC_FONT_MONO.test(name) ? "monospace" : "";
  return generic ? `${v}, ${generic}` : null;
}

// Równania (m:oMath): docx-preview robi z każdego m:r element <ms> ze stałym rozmiarem i min-height,
// więc licznik/mianownik/indeksy się nie zmniejszają, a wzór rozpycha wiersz. Jak w Wordzie: litery
// <mi> (kursywa), liczby <mn>, reszta <mo>; rozmiar i krój raz na <math>, niżej zmniejsza MathML.
function fixMathRuns(host) {
  if (!host) return 0;
  const NS = "http://www.w3.org/1998/Math/MathML";
  let n = 0;
  host.querySelectorAll("math").forEach((m) => {
    const runs = [...m.querySelectorAll("ms")];
    const first = runs[0];
    if (!first) return;
    // rozmiar bazowy: znak poza ułamkiem/indeksem (tam MathML zmniejsza sam, jak Word we wzorze w tekście)
    const top = runs.find((r) => !r.parentElement?.closest("mfrac, msub, msup, msubsup, munder, mover, munderover, mroot")) || first;
    const base = parseFloat(top.style.fontSize);
    if (!m.style.fontSize) m.style.fontSize = top.style.fontSize;
    m.style.fontFamily = `${first.style.fontFamily || '"Cambria Math"'}, "STIX Two Math", math`;
    // <mn> jako pojemnik indeksu (docx-preview) — w MathML to znacznik na sam tekst
    for (const c of [...m.querySelectorAll("mn")]) {
      if (!c.children.length) continue;
      const row = document.createElementNS(NS, "mrow");
      row.append(...c.childNodes);
      c.replaceWith(row);
    }
    for (const ms of runs) {
      const t = ms.textContent || "";
      const el = document.createElementNS(NS, /^[\d.,]+$/.test(t) ? "mn" : /^\p{L}+$/u.test(t) ? "mi" : "mo");
      el.textContent = t;
      // inny rozmiar przebiegu (pdf-layout buildOmml wyrównuje zmniejszenie Worda) — względem rodzica
      const fs = parseFloat(ms.style.fontSize);
      if (base && fs && Math.abs(fs - base) > 0.1) el.style.fontSize = `${+(fs / base).toFixed(3)}em`;
      ms.replaceWith(el);
      n++;
    }
    // w indeksach i podpisach (n→∞ pod lim) Word nie dodaje odstępów wokół znaków działań
    for (const mo of m.querySelectorAll("mo")) {
      const s = mo.parentElement?.closest("msub, msup, msubsup, munder, mover, munderover");
      if (s && !s.firstElementChild?.contains(mo)) { mo.setAttribute("lspace", "0"); mo.setAttribute("rspace", "0"); }
    }
  });
  return n;
}

function addGenericFontFallbacks(host) {
  if (!host) return 0;
  let n = 0;
  // reguły z <style> docx-preview (style akapitów/znaków, motyw); @font-face pomijamy
  host.querySelectorAll("style").forEach((el) => {
    let rules;
    try { rules = el.sheet?.cssRules; } catch (_) { rules = null; }
    if (!rules) return;
    for (const rule of rules) {
      if (!rule.style || rule.type !== 1) continue; // tylko CSSStyleRule
      const ff = withGenericFontFallback(rule.style.fontFamily);
      if (ff) { rule.style.fontFamily = ff; n++; }
      for (let i = 0; i < rule.style.length; i++) {
        const prop = rule.style[i];
        if (!/^--docx-.*-font$/.test(prop)) continue;
        const fv = withGenericFontFallback(rule.style.getPropertyValue(prop));
        if (fv) { rule.style.setProperty(prop, fv); n++; }
      }
    }
  });
  // style w treści (fragmenty z własnym krojem)
  host.querySelectorAll('[style*="font-family"], [style*="--docx-"]').forEach((el) => {
    const ff = withGenericFontFallback(el.style.fontFamily);
    if (ff) { el.style.fontFamily = ff; n++; }
    for (let i = 0; i < el.style.length; i++) {
      const prop = el.style[i];
      if (!/^--docx-.*-font$/.test(prop)) continue;
      const fv = withGenericFontFallback(el.style.getPropertyValue(prop));
      if (fv) { el.style.setProperty(prop, fv); n++; }
    }
  });
  return n;
}

// docx-preview pomija <w:softHyphen/> podczas rysowania — wstawiamy U+00AD w te same miejsca DOM,
// żeby łamanie wyrazów (np. z konwersji PDF → Word) działało jak w Wordzie: dywiz na końcu linii,
// sklejony wyraz w środku i po edycji, bez blokowania akapitu.
async function restoreSoftHyphens(host, bytes) {
  if (!host || !bytes || typeof getDocumentXmlDom !== "function" || typeof collectParagraphElements !== "function" || typeof collectPreviewParagraphElements !== "function") return 0;
  // docx-preview rysuje <w:noBreakHyphen/> jako <wbr> — zamieniamy na rzeczywisty twardy łącznik U+2011
  let restored = 0;
  host.querySelectorAll("section.docx wbr").forEach((wbr) => {
    wbr.replaceWith(document.createTextNode("\u2011"));
    restored++;
  });
  const doc = await getDocumentXmlDom(bytes);
  if (!doc || !doc.getElementsByTagNameNS(W_NS, "softHyphen").length) return restored;
  const xmlPs = collectParagraphElements(doc.documentElement, "all");
  const domPs = collectPreviewParagraphElements(host);
  const allArtP = Array.from(host.querySelectorAll("section.docx > article p"));
  xmlPs.forEach((xp, i) => {
    const el = domPs[i];
    if (!el || !xp.getElementsByTagNameNS(W_NS, "softHyphen").length) return;
    let xmlText = "";
    const marks = [];
    const walkXml = (node) => {
      for (const n of Array.from(node.childNodes)) {
        if (n.nodeType !== 1 || n.namespaceURI !== W_NS) continue;
        if (n.localName === "p" || n.localName === "del" || n.localName === "moveFrom" || n.localName === "instrText" || n.localName === "fldChar") continue;
        if (n.localName === "r") {
          const rPr = Array.from(n.childNodes).find((c) => c.nodeType === 1 && c.localName === "rPr");
          if (rPr && Array.from(rPr.childNodes).some((c) => c.localName === "vanish" && c.getAttributeNS(W_NS, "val") !== "0" && c.getAttributeNS(W_NS, "val") !== "false")) continue;
          for (const c of Array.from(n.childNodes)) {
            if (c.nodeType !== 1 || c.namespaceURI !== W_NS) continue;
            if (c.localName === "t") xmlText += c.textContent || "";
            else if (c.localName === "softHyphen") marks.push(xmlText.length);
          }
          continue;
        }
        walkXml(n);
      }
    };
    walkXml(xp);
    if (!marks.length) return;
    // Jeśli akapit został rozcięty podziałem strony (data-dwb-cont), zbieramy obie części po kolei.
    const parts = [el];
    const idxArt = allArtP.indexOf(el);
    if (idxArt >= 0) {
      for (let k = idxArt + 1; k < allArtP.length && allArtP[k].dataset.dwbCont; k++) parts.push(allArtP[k]);
    }
    const nodes = [];
    let domText = "";
    for (const part of parts) {
      const w = document.createTreeWalker(part, NodeFilter.SHOW_TEXT);
      for (let tn = w.nextNode(); tn; tn = w.nextNode()) {
        const pe = tn.parentElement;
        if (pe?.closest(".docx-tab, [data-dwb-note], sup.docx-footnote-ref")) continue;
        if (pe && pe.style?.display === "none") continue;
        const len = tn.data.length;
        if (!len) continue;
        nodes.push({ node: tn, start: domText.length, len });
        domText += tn.data;
      }
    }
    if (!nodes.length) return;
    for (let m = marks.length - 1; m >= 0; m--) {
      const pos = marks[m];
      let at = domText.length === xmlText.length ? pos : -1;
      if (at < 0) {
        const before = xmlText.slice(Math.max(0, pos - 3), pos);
        const after = xmlText.slice(pos, pos + 3);
        const hit = before + after ? domText.indexOf(before + after, Math.max(0, pos - 12)) : -1;
        if (hit >= 0) at = hit + before.length;
      }
      if (at < 0 || at > domText.length) continue;
      // Na styku dwóch fragmentów wstawiamy na końcu wcześniejszego (tam leżał <w:softHyphen/> w XML).
      const target = nodes.find((x) => at >= x.start && at <= x.start + x.len);
      if (!target) continue;
      const local = at - target.start;
      const d = target.node.data;
      if (d[local] === "\u00ad" || d[local - 1] === "\u00ad") continue;
      target.node.data = `${d.slice(0, local)}\u00ad${d.slice(local)}`;
      restored++;
    }
  });
  return restored;
}
