// Inline WYSIWYG — contenteditable paragraphs synced back to word/document.xml on save.

let baselineParagraphTexts = [];
let baselineParagraphRuns = [];
/** @type {{ paraIndex: number, offset: any, note?: any } | null} */
let pendingInlineCursor = null;
let inlineKeyboardBound = false;
let activeTypingStyle = null;

function normalizePreviewText(s) {
  return String(s || "").replace(/\r\n/g, "\n");
}

function collapseSpacesKeepNewlines(s) {
  return normalizePreviewText(s).replace(/[^\S\n]+/g, " ").trim();
}

// Akapity TREŚCI w kolejności pliku (= collectParagraphElements w XML). docx-preview rysuje
// każdą stronę/sekcję jako <section class="docx"> z <header>, <article> (treść), <footer> i
// <ol> przypisów. Dawniej brane było każde <p> z PIERWSZEJ sekcji — z nagłówkiem i
// przypisami, bez dalszych sekcji — więc numery akapitów przesuwały się względem pliku
// i zapis edycji trafiał w cudze akapity (np. nagłówek „Poufne” wpisany w treść).
// Druga połówka akapitu podzielonego podziałem strony (data-dwb-cont, łatka nr 6 docx-preview)
// to dalej TEN SAM akapit pliku — nie liczy się jako osobny.
function collectPreviewParagraphElements(host) {
  if (!host) return [];
  const body = host.querySelectorAll("section.docx > article p:not([data-dwb-cont])");
  if (body.length) return Array.from(body);
  const docxRoot = host.querySelector(".docx") || host;
  return Array.from(docxRoot.querySelectorAll("p"));
}

// ── jedno pole edycji na cały dokument ──────────────────────────────────────────
// W Edycji edytowalny jest pojemnik CAŁEGO dokumentu (.docx-wrapper), a nie każdy akapit osobno —
// zaznaczanie przez wiele akapitów (przeciąganie, Shift+klik, Shift+strzałki, Ctrl/⌘+A, uchwyty
// zaznaczenia na dotyku) działa jak w Wordzie. Dawniej każdy akapit był osobnym polem edycji:
// zaznaczenie zatrzymywało się na granicy akapitu, a Ctrl+A nie zaznaczał nic.
// Fokus (document.activeElement) i cel zdarzeń klawiatury to teraz pojemnik — akapit z kursorem
// wyznacza zaznaczenie (docCaretParagraph). Nieedytowalne w środku: akapity tylko do odczytu,
// nagłówki i stopki stron, znaczniki granic stron. Tekst przypisów to osobne pola (w Wordzie też
// osobna część — zaznaczenie nie przechodzi z treści do przypisów). Operacje na zaznaczeniu
// kilku akapitów (usuwanie, pisanie w miejsce, wycinanie, wklejanie) — doc-selection.js.
function docEditRoot(host = docCanvasEl?.querySelector(".docx-preview-host")) {
  return host?.querySelector(":scope > .docx-wrapper") || host || null;
}

// Akapit z kursorem dla elementu z fokusem albo celu zdarzenia: pole przypisu to dalej akapit,
// a w pojemniku dokumentu — akapit, w którym stoi ruchomy koniec zaznaczenia (kursor).
function docCaretParagraph(el) {
  if (!el?.closest) return null;
  const direct = el.closest(".docx-editable-p");
  if (direct) return direct;
  if (!el.classList?.contains("docx-edit-root")) return null;
  const sel = window.getSelection?.();
  if (!sel?.rangeCount) return null;
  const n = sel.focusNode;
  const node = n?.nodeType === 1 ? n : n?.parentElement;
  const p = /** @type {Element | null} */ (node)?.closest?.(".docx-editable-p");
  return p && el.contains(p) ? p : null;
}

// Fokus do pola, w którym leży akapit (pojemnik dokumentu albo akapit przypisu).
function focusDocParagraph(p) {
  if (!p) return;
  const host = p.getAttribute("contenteditable") === "true" ? p : p.closest(".docx-edit-root");
  if (host && document.activeElement !== host) host.focus({ preventScroll: true });
}

// Akapity, których edycja w podglądzie zgubiłaby coś z pliku: zapis akapitu przepisuje jego
// fragmenty tekstu od nowa (applyRunsToParagraphXml), więc przypis, obraz, pole, link czy
// śledzona zmiana w środku by przepadły. Takie akapity są tylko do odczytu, z wyjaśnieniem.
// Odnośnik do przypisu NIE blokuje — jest „wyspą” (doc-notes.js), jak znacznik komentarza.
const INLINE_LOCK_TAGS = [
  // śledzone wstawki/usunięcia — paragraphRevisionLock (edytowalne, gdy da się je zachować);
  // zmiana formatowania fragmentu (w:rPrChange) zawsze blokuje
  ["rPrChange", "lockTracked"],
  ["drawing", "lockObject"], ["pict", "lockObject"], ["object", "lockObject"],
  ["fldChar", "lockField"], ["fldSimple", "lockField"],
  // model akapitu zna w:t / w:br / w:tab / w:softHyphen / w:noBreakHyphen; ptab zostaje chroniony
  ["ptab", "lockSpecialChar"],
];
// Równanie (m:oMath / m:oMathPara) jako wyspa w akapicie: bezpośrednie dzieci akapitu dostają
// opakowanie <span class="dwb-math-island" data-cm data-cm-kind="math">, więc można pisać obok
// wzoru i klikać wzór, żeby go edytować. Zagnieżdżone (np. w polu/hiperłączu) blokują akapit.
function paragraphMathLock(xp) {
  const om = Array.from(xp.getElementsByTagNameNS(MATH_NS, "oMath"));
  const omp = Array.from(xp.getElementsByTagNameNS(MATH_NS, "oMathPara"));
  if (!om.length && !omp.length) return null;
  for (const el of omp) {
    if (el.parentNode !== xp) return "lockObject";
    const inner = Array.from(el.childNodes).filter((c) => c.nodeType === 1 && c.namespaceURI === MATH_NS && c.localName === "oMath");
    if (inner.length !== 1) return "lockObject";
  }
  for (const el of om) {
    const par = el.parentNode;
    if (par !== xp && !(par?.namespaceURI === MATH_NS && par.localName === "oMathPara" && par.parentNode === xp)) return "lockObject";
  }
  return null;
}

function stampMathIslands(xp, el, nextKey) {
  const mathParts = Array.from(xp.childNodes).filter((n) => n.nodeType === 1 && n.namespaceURI === MATH_NS && (n.localName === "oMath" || n.localName === "oMathPara"));
  if (!mathParts.length) return null;
  const mathEls = Array.from(el.querySelectorAll("math")).filter((m) => !m.parentElement?.closest("math"));
  if (mathEls.length !== mathParts.length) return "lockObject";
  mathParts.forEach((part, idx) => {
    const m = mathEls[idx];
    const key = nextKey();
    docIslandXml.set(key, new XMLSerializer().serializeToString(part));
    let wrap = m.parentElement?.classList?.contains("dwb-math-island") ? m.parentElement : null;
    if (!wrap) {
      wrap = document.createElement("span");
      wrap.className = "dwb-math-island";
      if (part.localName === "oMathPara") wrap.classList.add("is-display");
      m.replaceWith(wrap);
      wrap.appendChild(m);
    }
    wrap.dataset.cm = key;
    wrap.dataset.cmKind = "math";
    wrap.dataset.mathIdx = String(idx);
    wrap.contentEditable = "false";
    wrap.title = typeof t === "function" ? t("mathEditHint") : "";
  });
  return null;
}
// Linki (w:hyperlink) z samym tekstem są edytowalne — model akapitu je zachowuje
// (docx-run-styles.js). Fragment tekstu GŁĘBIEJ niż akapit/link (np. w smartTag, customXml,
// kontrolce) zapis akapitu by zgubił — taki akapit zostaje tylko do odczytu.
// Znaczniki komentarza głębiej niż w akapicie (np. w linku) — zapis akapitu by je zgubił.
function paragraphCommentLock(xp) {
  const deep = ["commentRangeStart", "commentRangeEnd"].some((tag) => Array.from(xp.getElementsByTagNameNS(W_NS, tag)).some((m) => m.parentNode !== xp))
    // zakładka w linku — zapis akapitu buduje linki od nowa (zgubiłby ją)
    || ["bookmarkStart", "bookmarkEnd"].some((tag) => Array.from(xp.getElementsByTagNameNS(W_NS, tag)).some((m) => m.parentNode?.localName === "hyperlink"))
    || Array.from(xp.getElementsByTagNameNS(W_NS, "commentReference")).some((m) => m.parentNode?.parentNode !== xp);
  return deep ? "lockField" : null;
}

// Rysunki w akapicie jako „wyspy” (jak przypisy i komentarze): fragment z samym rysunkiem wraca
// przy zapisie akapitu dokładnie taki, jak w pliku — pisanie obok go nie gubi. Dawniej każdy akapit
// z rysunkiem był tylko do odczytu (np. tytuł strony z PDF → DOCX, bo warstwa grafiki strony jest
// przypięta do pierwszego akapitu; logo przypięte do akapitu w piśmie z Worda).
// Blokada zostaje, gdy wyspa mogłaby coś zgubić: rysunek we wspólnym fragmencie z tekstem, w linku
// albo polu (fragment nie jest bezpośrednio w akapicie), z polem tekstowym (jego akapity mają
// własną edycję — stara kopia z wyspy nadpisałaby zmiany).
const OBJECT_TAGS = ["drawing", "pict", "object"];
const OBJECT_RUN_KIDS = new Set(["rPr", "drawing", "pict", "object", "AlternateContent", "lastRenderedPageBreak"]);
function objectRunOf(o) {
  let n = o.parentNode;
  while (n && !(n.localName === "r" && n.namespaceURI === W_NS)) n = n.parentNode;
  return n;
}
function isObjectRun(r) {
  return r?.localName === "r" && OBJECT_TAGS.some((tag) => r.getElementsByTagNameNS(W_NS, tag).length);
}
function paragraphObjectLock(xp) {
  const objs = OBJECT_TAGS.flatMap((tag) => Array.from(xp.getElementsByTagNameNS(W_NS, tag)));
  if (!objs.length) return null;
  for (const o of objs) {
    const r = objectRunOf(o);
    if (!r || r.parentNode !== xp) return "lockObject";
    if (Array.from(r.childNodes).some((n) => n.nodeType === 1 && !OBJECT_RUN_KIDS.has(n.localName))) return "lockObject";
    // pole tekstowe Worda (textboxes.js) — edycja przez operacje na pliku, wyspa zawsze świeża
    if (r.getElementsByTagNameNS(W_NS, "txbxContent").length && !(typeof textboxRunSupported === "function" && textboxRunSupported(r))) return "lockObject";
  }
  return null;
}
// Rysunek „w linii tekstu” (wp:inline) — w podglądzie leży w akapicie i płynie z tekstem.
function isInlineObjectRun(r) {
  return Array.from(r.getElementsByTagNameNS("*", "inline")).some((n) => /wordprocessingDrawing/.test(n.namespaceURI || ""))
    && !Array.from(r.getElementsByTagNameNS("*", "anchor")).some((n) => /wordprocessingDrawing/.test(n.namespaceURI || ""));
}
// Rysunki w linii w podglądzie (po kolei): najwyższy element akapitu z obrazem, bez pływających.
function previewInlineObjects(el) {
  const out = [];
  el.querySelectorAll("img, svg, canvas").forEach((m) => {
    if (m.closest("svg") && m.tagName.toLowerCase() !== "svg") return; // wnętrze rysunku SVG
    let w = m;
    while (w.parentElement && w.parentElement !== el) w = w.parentElement;
    if (w.parentElement !== el || out.includes(w)) return;
    for (let a = m; a && a !== el; a = a.parentElement) if (/absolute|fixed/.test(getComputedStyle(a).position)) return;
    out.push(w);
  });
  return out;
}

function stampXrefIslands(xp, el, nextKey) {
  const xfs = Array.from(xp.childNodes).filter((n) => typeof isXrefFldSimple === "function" && isXrefFldSimple(n));
  if (!xfs.length) return null;
  const anchors = Array.from(el.querySelectorAll("a.doc-xref"));
  let at = 0;
  for (const xf of xfs) {
    const txt = ffText(xf);
    while (at < anchors.length && (anchors[at].dataset.cm || (anchors[at].textContent || "") !== txt)) at++;
    if (at >= anchors.length) return "lockField";
    const a = anchors[at++];
    const key = nextKey();
    docIslandXml.set(key, new XMLSerializer().serializeToString(xf));
    a.dataset.cm = key;
    a.dataset.cmKind = "xref";
    a.contentEditable = "false";
  }
  return null;
}

// Symbole (w:sym) jako wyspy: <span> ze znakiem w podglądzie dostaje XML fragmentu z pliku.
// Kolejność i znaki muszą się zgadzać — inaczej akapit tylko do odczytu (bezpiecznie).
function stampSymbolIslands(xp, el, nextKey) {
  const runs = paragraphXmlParts(xp).filter(isSymRun);
  if (!runs.length) return null;
  const spans = [];
  const walker = document.createTreeWalker(el, NodeFilter.SHOW_TEXT);
  for (let n = walker.nextNode(); n; n = walker.nextNode()) {
    const sp = n.parentElement;
    if (sp && sp !== el && sp.childNodes.length === 1 && sp.style?.fontFamily && !sp.dataset.cm && !sp.closest("sup[data-dwb-note]")) spans.push(sp);
  }
  let at = 0;
  for (const r of runs) {
    const ch = symRunText(r);
    while (at < spans.length && spans[at].textContent !== ch) at++;
    if (at >= spans.length) return "lockSymbol";
    const sp = spans[at++];
    const key = nextKey();
    docIslandXml.set(key, new XMLSerializer().serializeToString(r));
    sp.dataset.cm = key;
    sp.dataset.cmKind = "sym";
    sp.contentEditable = "false";
  }
  return null;
}

// Miejsce w podglądzie dla położenia w tekście akapitu LICZONEGO JAK ZAPIS (model akapitu:
// łamanie wiersza = 1 znak). formDomRange liczy tylko węzły tekstu, a docx-preview rysuje
// <w:br/> z pliku jako <br> (bez tekstu) — znacznik zakładki/komentarza za łamaniem wiersza lądował
// o tyle znaków dalej, ile łamań było przed nim, a następny zapis przenosił go w pliku
// (znalezione testem chaos: klik w słowo → zakładka → Shift+Enter → Cofnij/Ponów).
function modelDomRange(el, at) {
  let pos = 0;
  const walker = document.createTreeWalker(el, NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT);
  for (let n = walker.nextNode(); n; n = walker.nextNode()) {
    if (n.nodeType === 1) {
      if (/** @type {Element} */ (n).tagName !== "BR" || /** @type {HTMLElement} */ (n).dataset.dwbPh) continue; // znacznik Shift+Enter tylko dla oka
      if (pos === at) { const r = document.createRange(); r.setStartBefore(n); r.collapse(true); return r; }
      pos += 1;
      continue;
    }
    if (n.parentElement?.closest('[data-cm-kind="math"], .dwb-anchor-abs, .dwb-anchor-wrap, .dwb-wrap-hole, .dwb-anchor-slot')) continue;
    const len = /** @type {Text} */ (n).data.length;
    if (at <= pos + len) { const r = document.createRange(); r.setStart(n, at - pos); r.collapse(true); return r; }
    pos += len;
  }
  return null;
}

// Znaczniki komentarza w podglądzie: puste <span data-cm> w tych samych miejscach tekstu co w pliku
// (podgląd ich nie rysuje). Zapis akapitu oddaje je jako „wyspy” — komentarz nie ginie przy pisaniu.
// noteLabels — długości numerów przypisów (odnośnik / numer na początku przypisu) w kolejności:
// w pliku mają zerową długość, a w podglądzie numer to tekst — przesuwa położenia za nim.
function stampCommentMarks(xp, el, nextKey, noteLabels = []) {
  const parts = paragraphXmlParts(xp);
  if (!parts.some((n) => n.localName !== "r" || isCommentReferenceRun(n) || isObjectRun(n))) return;
  el.querySelectorAll('span[data-cm]:not([data-cm-kind="note"]):not([data-cm-kind="obj"]):not([data-cm-kind="sym"]):not([data-cm-kind="math"]):not([data-cm-kind="xref"])').forEach((x) => x.remove());
  // rysunki w linii: wyspą jest sam obraz w podglądzie (usunięcie go usuwa go z pliku, jak w Wordzie),
  // o ile liczba się zgadza; inaczej pusty znacznik w miejscu fragmentu (rysunek zostaje w pliku)
  const inlineRuns = parts.filter((n) => isObjectRun(n) && isInlineObjectRun(n));
  const inlineEls = inlineRuns.length ? previewInlineObjects(el) : [];
  const bindInline = inlineRuns.length && inlineEls.length === inlineRuns.length;
  let inlineAt = 0;
  let offset = 0;
  let noteAt = 0;
  const groups = new Map(); // przesunięcie → [znaczniki po kolei]
  // Znaczniki o zerowej długości tuż przy obrazie w linii (zakładka-cel linku „do obrazu”, zakres
  // komentarza na obrazie) idą obok TEGO obrazu, nie na położenie w tekście — przy obrazach po
  // łamaniu wiersza położenie wypadało po drugiej stronie obrazu, akapit wychodził „zmieniony”
  // i zapis przenosił zakładkę za obraz (link do obrazu prowadził w złe miejsce).
  let afterObj = null; // { el: ostatni węzeł za obrazem, offset }
  parts.forEach((n) => {
    if (n.namespaceURI === MATH_NS) return; // wyspa-równanie (stampMathIslands)
    if (typeof isXrefFldSimple === "function" && isXrefFldSimple(n)) { offset += ffText(n).length; return; }
    if (n.localName === "sdt") { offset += ffText(ffKid(n, "sdtContent")).length; return; }
    if (noteRunKind(n)) { offset += noteLabels[noteAt++] || 0; return; }
    if (isSymRun(n)) { offset += symRunText(n).length; return; } // wyspa-symbol (stampSymbolIslands)
    if (isObjectRun(n)) {
      const key = nextKey();
      docIslandXml.set(key, new XMLSerializer().serializeToString(n));
      if (bindInline && isInlineObjectRun(n)) {
        const w = inlineEls[inlineAt++];
        w.dataset.cm = key;
        w.dataset.cmKind = "obj";
        w.contentEditable = "false";
        (groups.get(offset) || []).forEach((sp) => w.before(sp)); // znaczniki przed obrazem w pliku
        groups.delete(offset);
        afterObj = { el: w, offset };
        return;
      }
      const span = document.createElement("span");
      span.dataset.cm = key;
      span.dataset.cmKind = "obj-mark";
      span.contentEditable = "false";
      span.className = "cm-mark";
      // tuż za obrazem w linii (ten sam punkt tekstu) — za NIM, nie na początku miejsca: obraz pływający
      // po obrazie w linii lądował przed nim i zapis akapitu zamieniał je miejscami (przegląd 2026-11-14)
      if (afterObj?.offset === offset) { afterObj.el.after(span); afterObj.el = span; return; }
      if (!groups.has(offset)) groups.set(offset, []);
      groups.get(offset).push(span);
      return;
    }
    if (n.localName !== "r" || isCommentReferenceRun(n)) {
      const key = nextKey();
      docIslandXml.set(key, new XMLSerializer().serializeToString(n));
      const span = document.createElement("span");
      span.dataset.cm = key;
      span.dataset.cmId = n.getAttributeNS(W_NS, "id") || n.getElementsByTagNameNS(W_NS, "commentReference")[0]?.getAttributeNS(W_NS, "id") || "";
      span.dataset.cmKind = n.localName === "r" ? "ref" : n.localName === "commentRangeStart" ? "start" : n.localName === "commentRangeEnd" ? "end"
        : n.localName === "bookmarkStart" ? "bm-start" : n.localName === "bookmarkEnd" ? "bm-end" : "rev"; // zakładka / usunięcie (wyspa)
      span.contentEditable = "false";
      span.className = "cm-mark";
      if (afterObj?.offset === offset) { afterObj.el.after(span); afterObj.el = span; return; }
      if (!groups.has(offset)) groups.set(offset, []);
      groups.get(offset).push(span);
      return;
    }
    afterObj = null;
    Array.from(n.childNodes).forEach((c) => {
      if (c.localName === "t") offset += (c.textContent || "").length;
      else if (c.localName === "br" || c.localName === "tab" || c.localName === "softHyphen") offset += 1;
    });
  });
  groups.forEach((spans, at) => {
    const frag = document.createDocumentFragment();
    spans.forEach((sp) => frag.appendChild(sp));
    const range = at > 0 ? modelDomRange(el, at) : null;
    // tuż za numerem przypisu położenie wypada W JEGO tekście — znacznik idzie za wyspę
    const inNote = range && /** @type {Element | null} */ (range.startContainer.nodeType === 1 ? range.startContainer : range.startContainer.parentElement)?.closest?.('[data-cm-kind="note"]');
    if (inNote && el.contains(inNote)) { range.setStartAfter(inNote); range.collapse(true); }
    // na granicy pola formularza (wyspa w:sdt) położenie wypada W jego tekście — znacznik obok pola
    // (z wnętrza pola zapis go nie bierze: koniec zakładki-celu linku do nagłówka z kontrolką z PDF ginął)
    const inField = range && /** @type {Element | null} */ (range.startContainer.nodeType === 1 ? range.startContainer : range.startContainer.parentElement)?.closest?.(".ff-field");
    if (inField && el.contains(inField)) {
      const head = document.createRange();
      head.selectNodeContents(inField);
      head.setEnd(range.startContainer, range.startOffset);
      if (head.toString().length) range.setStartAfter(inField); else range.setStartBefore(inField);
      range.collapse(true);
    }
    if (range) range.insertNode(frag);
    else if (at === 0) el.insertBefore(frag, el.firstChild);
    else el.appendChild(frag);
  });
}

// Podział strony / kolumny W akapicie: model akapitu zna tylko złamanie wiersza — zapis zamieniłby
// podział strony na zwykłe złamanie (a podgląd dzieli taki akapit na dwa). Tylko do odczytu.
// Akapit z SAMYM podziałem strony (bez tekstu) — jak „Podział strony” w Wordzie: nie pisze się
// w nim, ale usuwa się go Backspace na początku następnego / Delete na końcu poprzedniego akapitu
// (doc-selection.js removeBreakParagraph).
function paragraphPageBreakLock(xp) {
  const hasBreak = Array.from(xp.getElementsByTagNameNS(W_NS, "br")).some((br) => /^(page|column)$/.test(br.getAttributeNS(W_NS, "type") || br.getAttribute("w:type") || ""));
  if (!hasBreak) return null;
  const onlyBreak = !Array.from(xp.getElementsByTagNameNS(W_NS, "t")).some((t) => t.textContent)
    && !["drawing", "pict", "object", "tab", "sym", "fldChar", "footnoteReference", "endnoteReference"].some((tag) => xp.getElementsByTagNameNS(W_NS, tag).length);
  return onlyBreak ? "lockPageBreakOnly" : "lockPageBreak";
}

// Śledzone zmiany w akapicie (Word pozwala w nim pisać): usunięcie = wyspa (niewidoczna w podglądzie,
// zapis oddaje ją bez zmian w tym samym miejscu), wstawka = fragmenty z cechą „rev” (zapis odtwarza
// opakowanie z tym samym autorem i datą). Blokada, gdy czegoś nie da się tak zachować: zmiana
// głębiej niż w akapicie (w linku, polu), wstawka z czymś innym niż zwykły tekst / tabulator,
// przeniesienie z zakresem (moveFromRangeStart…). Przy włączonym „Śledź zmiany” taki akapit też
// jest edytowalny — różnica plików (docx-redline.js keepRevisions) zachowuje cudze zmiany jak Word.
const REV_WRAP = new Set(["ins", "del", "moveFrom", "moveTo"]);
function paragraphRevisionLock(xp) {
  let any = false;
  for (const tag of REV_WRAP) {
    for (const el of Array.from(xp.getElementsByTagNameNS(W_NS, tag))) {
      const parent = el.parentNode;
      if (parent?.localName === "rPr" && parent.parentNode?.localName === "pPr") { any = true; continue; } // znak akapitu
      if (parent !== xp) return "lockTracked";
      any = true;
      if (tag === "ins" || tag === "moveTo") {
        const ok = Array.from(el.childNodes).every((r) => r.nodeType !== 1 || (r.namespaceURI === W_NS && r.localName === "r"
          && Array.from(r.childNodes).every((c) => c.nodeType !== 1 || (c.namespaceURI === W_NS && ["rPr", "t", "tab"].includes(c.localName)))));
        if (!ok) return "lockTracked";
      }
    }
  }
  if (!any) return null;
  if (["moveFromRangeStart", "moveToRangeStart", "moveFromRangeEnd", "moveToRangeEnd"].some((tag) => xp.getElementsByTagNameNS(W_NS, tag).length)) return "lockTracked";
  return null;
}
// Wstawki w podglądzie: tekst z w:ins / w:moveTo owinięty w <span data-dwb-rev="klucz"> — pisanie
// w środku zostaje w wstawce, odczyt podglądu (extractRunsFromPreviewParagraph) zna jej granice.
// Tekst podglądu ≠ tekst pliku (numer przypisu, symbol…) — bez owijania i akapit tylko do odczytu.
function stampRevisionWraps(xp, el) {
  el.querySelectorAll("span[data-dwb-rev]").forEach((w) => w.replaceWith(...w.childNodes));
  el.normalize();
  const spans = [];
  let pos = 0;
  paragraphXmlParts(xp).forEach((n) => {
    if (n.localName !== "r") return;
    const rev = n.parentNode?.localName === "ins" || n.parentNode?.localName === "moveTo" ? revKey(n.parentNode) : null;
    Array.from(n.childNodes).forEach((c) => {
      const len = c.localName === "t" ? (c.textContent || "").length : c.localName === "tab" || c.localName === "br" || c.localName === "softHyphen" ? 1 : 0;
      if (rev && len) spans.push({ start: pos, end: pos + len, rev });
      pos += len;
    });
  });
  if (!spans.length) return true;
  const nodes = [];
  const walker = document.createTreeWalker(el, NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT);
  for (let n = walker.nextNode(); n; n = walker.nextNode()) {
    // tekst wysp (numer przypisu, symbol) nie jest tekstem fragmentów — w pliku ma zero znaków w w:t
    // „\uFEFF” — miejsce na kursor za odnośnikiem przypisu (doc-notes.js), nie treść
    if (n.nodeType === 3) {
      if (n.parentElement?.closest(".docx-tab, [data-cm], .dwb-anchor-abs, .dwb-anchor-wrap, .dwb-wrap-hole, .dwb-anchor-slot") || /^\uFEFF*$/.test(/** @type {Text} */ (n).data)) continue;
      if (/** @type {Text} */ (n).data.includes("\uFEFF")) return false;
      nodes.push(n);
    }
    else if (/** @type {Element} */ (n).classList?.contains("docx-tab") || (/** @type {Element} */ (n).tagName === "BR" && !/** @type {HTMLElement} */ (n).dataset.dwbPh)) nodes.push(n);
  }
  const textOf = (n) => (n.nodeType === 3 ? n.data : n.tagName === "BR" ? "\n" : "\t");
  if (nodes.map(textOf).join("").length !== pos) return false;
  // od końca — dzielenie węzłów nie przesuwa wcześniejszych położeń
  let off = 0;
  const at = nodes.map((n) => { const o = off; off += n.nodeType === 3 ? /** @type {Text} */ (n).data.length : 1; return o; });
  for (let i = nodes.length - 1; i >= 0; i--) {
    const n = nodes[i], s0 = at[i], l = n.nodeType === 3 ? /** @type {Text} */ (n).data.length : 1;
    for (let k = spans.length - 1; k >= 0; k--) {
      const sp = spans[k];
      const a = Math.max(sp.start, s0), b = Math.min(sp.end, s0 + l);
      if (a >= b) continue;
      if (n.nodeType !== 3) { /** @type {HTMLElement} */ (n).dataset.dwbRev = sp.rev; continue; } // tabulator w wstawce
      let piece = n;
      if (b - s0 < /** @type {Text} */ (piece).data.length) piece.splitText(b - s0);
      if (a - s0 > 0) piece = piece.splitText(a - s0);
      const w = document.createElement("span");
      w.dataset.dwbRev = sp.rev;
      piece.replaceWith(w);
      w.appendChild(piece);
    }
  }
  return true;
}

function paragraphNestedRunLock(xp) {
  const runs = xp.getElementsByTagNameNS(W_NS, "r");
  for (let i = 0; i < runs.length; i++) {
    const parent = runs[i].parentNode;
    if (parent === xp) continue;
    if (isInsideTextbox(runs[i], xp)) continue; // tekst pola tekstowego (wyspa, textboxes.js)
    if (parent.localName === "hyperlink" && parent.parentNode === xp) continue;
    if (REV_WRAP.has(parent.localName) && parent.parentNode === xp) continue; // śledzona zmiana — paragraphRevisionLock
    const sdt = parent.localName === "sdtContent" ? parent.parentNode : null;
    if (sdt && sdt.parentNode === xp && typeof formIslandSdt === "function" && formIslandSdt(sdt)) continue; // pole-wyspa
    if (typeof isXrefFldSimple === "function" && isXrefFldSimple(parent) && parent.parentNode === xp) continue; // odsyłacz-wyspa
    return parent.localName === "hyperlink" ? "lockLink" : "lockField";
  }
  return null;
}

// Etykietka ekranowa linku (w:tooltip, Word: „Etykietka ekranowa…”) — podgląd jej nie rysuje;
// <a> dostaje ją do podpowiedzi po najechaniu i do okienka „Zmień link”. Każdy akapit, też tylko do odczytu.
function stampLinkTips(xp, el) {
  const links = Array.from(xp.getElementsByTagNameNS(W_NS, "hyperlink")).filter((n) => n.getElementsByTagNameNS(W_NS, "t").length);
  const anchors = Array.from(el.querySelectorAll("a[href]:not(.doc-xref)"));
  if (!links.length || links.length !== anchors.length) return;
  links.forEach((h, i) => {
    const tip = h.getAttributeNS(W_NS, "tooltip") || "";
    const a = anchors[i];
    if (!tip) { delete a.dataset.dwbTip; return; }
    a.dataset.dwbTip = tip;
    if (!a.dataset.dwbImgLink) { a.dataset.hint = ""; a.dataset.hintPl = tip; a.dataset.hintEn = tip; }
  });
}

// Linki w podglądzie ↔ w pliku (w tej samej kolejności): <a> dostaje odwołanie z pliku,
// żeby zapis akapitu odtworzył DOKŁADNIE ten link. Gdy się nie zgadzają — tylko do odczytu.
function stampParagraphLinks(xp, el) {
  const links = Array.from(xp.childNodes).filter((n) => n.localName === "hyperlink" && n.namespaceURI === W_NS && n.getElementsByTagNameNS(W_NS, "t").length);
  const anchors = Array.from(el.querySelectorAll("a[href]:not(.doc-xref)"));
  if (!links.length && !anchors.length) return true;
  if (links.length !== anchors.length) return false;
  links.forEach((h, i) => {
    const ref = hyperlinkRef(h);
    anchors[i].dataset.dwbLink = ref;
    if (ref.startsWith("rel:")) docLinkHrefs.set(ref, anchors[i].getAttribute("href") || "");
  });
  return true;
}
async function markLockedParagraphs(bytes) {
  const host = docCanvasEl?.querySelector(".docx-preview-host");
  if (!host || !bytes) return;
  const doc = await getDocumentXmlDom(bytes);
  if (!doc || bytes !== originalFileBytes) return; // w międzyczasie inny plik/wersja
  // pola-wyspy: XML każdej kontrolki pod jej kluczem („s<N>” = N-te w:sdt, jak w docx-forms.js),
  // a opakowania pól w podglądzie muszą już być (paintFormFields) — inaczej akapit tylko do odczytu
  docIslandXml.clear();
  const sdts = Array.from(doc.getElementsByTagNameNS(W_NS, "sdt"));
  const islandKey = new Map();
  sdts.forEach((sdt, n) => {
    if (typeof formIslandSdt !== "function" || !formIslandSdt(sdt)) return;
    docIslandXml.set(`s${n}`, new XMLSerializer().serializeToString(sdt));
    islandKey.set(sdt, `s${n}`);
  });
  if (islandKey.size && typeof refreshFormScan === "function") {
    await refreshFormScan().catch(() => {});
    if (bytes !== originalFileBytes) return;
  }
  // przypisy: numery jak w Wordzie i treść do dymków — PRZED oznaczaniem (długości numerów)
  if (typeof dwbNotes !== "undefined") {
    await dwbNotes.prepare(bytes).catch((e) => log(`Przypisy: ${e.message || e}`, "error"));
    if (bytes !== originalFileBytes) return;
  }
  // odsyłacze-pola (doc-links.js): opakowanie <a class="doc-xref"> PRZED stampXrefIslands
  if (typeof paintDocLinks === "function") {
    await paintDocLinks().catch(() => {});
    if (bytes !== originalFileBytes) return;
  }
  const previews = collectPreviewParagraphElements(host);
  const boxes = new Map(); // rodzic akapitu w pliku → numer „pojemnika”
  let commentKey = 0;
  const nextKey = () => `c${commentKey++}`;
  collectParagraphElements(doc.documentElement, "all").forEach((xp, i) => {
    const el = previews[i];
    if (!el) return;
    if (!boxes.has(xp.parentNode)) boxes.set(xp.parentNode, String(boxes.size));
    el.dataset.box = boxes.get(xp.parentNode);
    // rysunki: wyspy, gdy się da (paragraphObjectLock) — wtedy blokują tylko inne powody
    const objLock = paragraphObjectLock(xp);
    const hasLockedFldSimple = Array.from(xp.getElementsByTagNameNS(W_NS, "fldSimple")).some((fs) => !(fs.parentNode === xp && typeof isXrefFldSimple === "function" && isXrefFldSimple(fs)));
    const hit = INLINE_LOCK_TAGS.find(([tag, why]) => {
      if (why === "lockObject" && !objLock) return false;
      if (tag === "fldSimple") return hasLockedFldSimple;
      return xp.getElementsByTagNameNS(W_NS, tag).length;
    });
    const mathLock = paragraphMathLock(xp);
    let lock = formParagraphLock(xp) || hit?.[1] || paragraphRevisionLock(xp) || mathLock || paragraphSymbolLock(xp) || paragraphPageBreakLock(xp) || paragraphNestedRunLock(xp) || paragraphCommentLock(xp); // pole formularza Worda: docx-forms.js
    stampLinkTips(xp, el);
    if (!lock && !stampParagraphLinks(xp, el)) lock = "lockLink";
    if (!lock) {
      const keys = Array.from(xp.childNodes).filter((n) => islandKey.has(n)).map((n) => islandKey.get(n));
      if (keys.some((k) => !el.querySelector(`.ff-field[data-ff="${k}"]`))) lock = "lockForm";
    }
    const hasRef = xp.getElementsByTagNameNS(W_NS, "footnoteReference").length || xp.getElementsByTagNameNS(W_NS, "endnoteReference").length;
    if (!lock && hasRef) lock = typeof dwbNotes !== "undefined" ? dwbNotes.stampRefs(xp, el, nextKey) : "lockNote";
    if (!lock) lock = stampMathIslands(xp, el, nextKey);
    if (!lock) lock = stampXrefIslands(xp, el, nextKey);
    if (!lock) lock = stampSymbolIslands(xp, el, nextKey);
    if (!lock) stampCommentMarks(xp, el, nextKey, hasRef ? dwbNotes.refLabelLengths(el) : []);
    if (!lock && !stampRevisionWraps(xp, el)) lock = "lockTracked";
    if (lock) el.dataset.lock = lock;
    else delete el.dataset.lock;
    // domyślny format znaku pustego akapitu / komórki (<w:pPr><w:rPr> — jak w Wordzie):
    // pisanie w pustej komórce po ustawieniu koloru/wyróżnienia/czcionki dziedziczy go też po przejściu dalej i zapisie
    const pPr = Array.from(xp.childNodes).find((n) => n.localName === "pPr" && n.namespaceURI === W_NS);
    const paraRpr = pPr && typeof xmlRunStyle === "function" ? xmlRunStyle(pPr) : null;
    if (paraRpr && Object.keys(paraRpr).length) el.dataset.dwbParaRpr = JSON.stringify(paraRpr);
    else delete el.dataset.dwbParaRpr;
  });
  // druga połówka akapitu z podziałem strony — ta sama blokada co pierwsza
  let owner = null;
  /** @type {NodeListOf<HTMLElement>} */ (host.querySelectorAll("section.docx > article p")).forEach((p) => {
    if (!p.dataset.dwbCont) { owner = p; return; }
    p.dataset.lock = owner?.dataset.lock || "lockPageBreak";
  });
  if (typeof dwbNotes !== "undefined") dwbNotes.setupList(nextKey); // tekst przypisów na dole strony
  if (typeof composeUi !== "undefined") {
    composeUi.paintCommentHighlights(); // podświetlenie komentowanego tekstu
    composeUi.fixPreviewPageNumbers(); // numery stron w nagłówkach/stopkach podglądu
  }
}

async function refreshInlineEditBaseline(bytes) {
  if (!bytes) {
    baselineParagraphTexts = [];
    baselineParagraphRuns = [];
    return;
  }
  const serial = dwbDocSerial;
  const texts = await extractParagraphTextsFromDocx(bytes);
  const runs = await extractParagraphRunsFromDocx(bytes);
  if (serial !== dwbDocSerial) return;
  baselineParagraphTexts = texts;
  baselineParagraphRuns = runs;
}

// ── które akapity mogły się zmienić (paczka F) ─────────────────────────────────
// Dawniej każde „co się zmieniło?” (początek pisania = migawka cofania, zapis, operacje
// z panelu) porównywało WSZYSTKIE akapity z bazą — przy ~6000 akapitach dziesiątki ms
// przy klawiszu. Teraz obserwator zmian DOM zapisuje akapity, których cokolwiek dotknęło
// (tekst, węzły, atrybut style — dokładnie to, z czego czytamy formatowanie), bez względu
// na to, która ścieżka to zrobiła: pisanie, wklejanie, B/I/U, snippety, placeholdery.
// Zbiór jest ZACHOWAWCZY: nadmiar tylko kosztuje porównanie, nigdy nie gubi zmiany.
// Zerujemy go wyłącznie wtedy, gdy wiemy, że podgląd = plik (świeży render).
const inlineDirtyParas = new Set();
let inlineDirtyValid = false; // false = nie wiemy → pełne porównanie
let pristineParas = new WeakMap(); // akapit → kopia dzieci z renderu (dokładne cofnięcie)

function inlineDirtyAdd(node) {
  const el = node?.nodeType === 1 ? node : node?.parentElement;
  const p = el?.closest?.("p");
  if (p && docCanvasEl?.contains(p)) inlineDirtyAdd._set.add(p);
}
inlineDirtyAdd._set = inlineDirtyParas;
const inlineDirtyObserver = typeof MutationObserver === "function"
  ? new MutationObserver((records) => records.forEach((r) => inlineDirtyAdd(r.target)))
  : null;
function flushInlineDirty() {
  if (inlineDirtyObserver) inlineDirtyObserver.takeRecords().forEach((r) => inlineDirtyAdd(r.target));
}
// Wołane zaraz po renderze (podgląd dokładnie = plik) — przed jakimkolwiek pisaniem.
function resetInlineDirtyAfterRender() {
  if (!inlineDirtyObserver || !docCanvasEl) { inlineDirtyValid = false; return; }
  inlineDirtyObserver.disconnect();
  inlineDirtyParas.clear();
  pristineParas = new WeakMap();
  const host = docCanvasEl.querySelector(".docx-preview-host");
  collectPreviewParagraphElements(host).forEach((p) => {
    const frag = document.createDocumentFragment();
    p.childNodes.forEach((n) => frag.appendChild(n.cloneNode(true)));
    pristineParas.set(p, frag);
  });
  inlineDirtyObserver.observe(docCanvasEl, { subtree: true, childList: true, characterData: true, attributes: true, attributeFilter: ["style"] });
  inlineDirtyValid = true;
}

// Zmiany do zapisu: akapity treści ({ index, runs }) + przypisy ({ note, paras }, doc-notes.js).
// Wszyscy odbiorcy (Zapisz, Cofnij, szkic, karty, przerysowanie) podają listę dalej jako
// op „paragraphBatch” — buildPatchedDocx kieruje przypisy do footnotes.xml / endnotes.xml.
function collectInlineParagraphEdits() {
  const body = collectBodyParagraphEdits();
  if (inlineLocksPending || typeof dwbNotes === "undefined") return body;
  const notes = dwbNotes.collectEdits();
  return notes.length ? [...body, ...notes] : body;
}

// Akapit z pliku tak, jak go RYSUJE podgląd: pola tekstowe (kształt z w:txbxContent) wycina warstwa
// textboxes.js przed renderem — w akapicie na ekranie ich nie ma. Porównanie z pełnym akapitem
// z pliku widziało więc „zmianę” w nietkniętym akapicie z polem tekstowym (przewodnik: „Miejscowość”),
// a przez nią Cofnij pisania zawsze przerysowywał cały dokument (szybka ścieżka odmawiała).
// Zapis i tak zostawia kształt w akapicie (applyRunsToParagraphXml) — to tylko porównanie.
function shownBaselineRuns(i) {
  const runs = baselineParagraphRuns[i];
  return runs?.some((r) => r.island && r.island.includes("txbxContent")) ? runs.filter((r) => !(r.island && r.island.includes("txbxContent"))) : runs;
}

function collectBodyParagraphEdits() {
  const host = docCanvasEl?.querySelector(".docx-preview-host");
  if (!host || !baselineParagraphRuns.length || inlineLocksPending) return [];
  const previews = collectPreviewParagraphElements(host);
  const edits = [];
  if (inlineDirtyValid && previews.length === baselineParagraphRuns.length) {
    flushInlineDirty();
    const indexOf = new Map(previews.map((p, i) => [p, i]));
    inlineDirtyParas.forEach((p) => {
      const i = indexOf.get(p);
      if (i === undefined) { inlineDirtyParas.delete(p); return; } // odłączony (np. scalony)
      if (p.dataset.lock) { inlineDirtyParas.delete(p); return; } // tylko do odczytu (znaczek pola itp.)
      const domRuns = extractRunsFromPreviewParagraph(p);
      if (runsEqual(domRuns, shownBaselineRuns(i))) inlineDirtyParas.delete(p); // wrócił do stanu z pliku
      else edits.push({ index: i, runs: domRuns });
    });
    return edits.sort((a, b) => a.index - b.index);
  }
  const len = Math.min(previews.length, baselineParagraphRuns.length);
  for (let i = 0; i < len; i++) {
    // Akapit tylko do odczytu: podgląd nie ma w nim pełnej treści pliku (np. tekst kontrolki
    // formularza), więc porównanie z bazą zawsze wyszłoby „zmieniony” — i zapis by go rozbił.
    if (previews[i].dataset.lock) continue;
    const domRuns = extractRunsFromPreviewParagraph(previews[i]);
    if (!runsEqual(domRuns, shownBaselineRuns(i))) edits.push({ index: i, runs: domRuns });
  }
  return edits;
}

// Cofnięcie samego pisania BEZ przerysowania dokumentu (undo.js): gdy plik się nie
// zmienił, wystarczy podmienić treść akapitów. Akapit z migawki → jej formatowanie;
// akapit, który w migawce był jak w pliku → dokładna kopia z renderu (albo baza).
// Zwraca false, gdy szybka ścieżka nie ma sensu (wtedy undo rysuje od nowa).
function restoreInlineParagraphs(snapshotEdits) {
  if (typingHeld()) finishComposition();
  const host = docCanvasEl?.querySelector(".docx-preview-host");
  if (!host || !inlineDirtyValid || inlineStructuralPending) return false;
  const previews = collectPreviewParagraphElements(host);
  if (previews.length !== baselineParagraphRuns.length) return false;
  // przypisy — pełna ścieżka (przebudowa pliku), szybka zna tylko akapity treści
  if ((snapshotEdits || []).some((e) => e.note) || (typeof dwbNotes !== "undefined" && dwbNotes.collectEdits().length)) return false;
  const want = new Map((snapshotEdits || []).map((e) => [e.index, e.runs]));
  const touch = new Set([...collectInlineParagraphEdits().map((e) => e.index), ...want.keys()]);
  // akapit z polem formularza: odbudowa z fragmentów zgubiłaby opakowanie pola — rysujemy od nowa
  for (const i of touch) {
    const runs = want.has(i) ? want.get(i) : pristineParas.get(previews[i]) ? null : baselineParagraphRuns[i];
    // akapit z wyspą (pole, komentarz, przypis): kopia z renderu nie ma oznaczeń wysp — rysujemy od nowa
    if (runs?.some((r) => r.island || r.tab) || baselineParagraphRuns[i]?.some((r) => r.island || r.tab)) return false;
  }
  touch.forEach((i) => {
    const p = previews[i];
    if (!p) return;
    if (want.has(i)) { applyRunsToPreviewParagraph(p, want.get(i)); return; }
    const pristine = pristineParas.get(p);
    if (pristine) p.replaceChildren(...[...pristine.childNodes].map((n) => n.cloneNode(true)));
    else applyRunsToPreviewParagraph(p, baselineParagraphRuns[i]);
  });
  return true;
}

// Kasowanie pola / tabulatora na końcu wiersza: przeglądarka dokłada na koniec akapitu zastępczy
// <br> (żeby kursor miał gdzie stać). Odczyt akapitu brał go za łamanie wiersza (do pliku szło
// w:br), a Delete tuż przed nim obsługiwała sama przeglądarka — sklejała akapity poza Edycją
// (podgląd o akapit krótszy niż plik; test chaos: kropki → Backspace ×4 → Delete). Usuwamy taki
// <br>, gdy go nie było w akapicie z renderu, a przed nim jest tekst.
function dropBrowserTrailingBr(e) {
  const p = docCaretParagraph(e.target);
  if (!p || !(/^delete/.test(e.inputType || "") || (e.inputType === "insertCompositionText" && !p.textContent))) return; // też skasowane składane słowo
  // Pusty akapit: jeden znacznik pustej linijki, reszta <br> od przeglądarki znika. WebKit zostawiał dwa, gdy w akapicie
  // były kawałki z różnym formatem, i skasowany tekst zapisywał się jako łamanie wiersza.
  if (deletedFormat && !p.textContent.replace(/\uFEFF/g, "")) {
    let ph = p.querySelector("br[data-dwb-ph]");
    p.querySelectorAll("br:not([data-dwb-ph])").forEach((br) => {
      if (deletedFormat.brs.has(br)) return; // prawdziwe łamanie wiersza
      if (ph) { br.remove(); return; }
      ph = /** @type {HTMLElement} */ (br);
      ph.dataset.dwbPh = "1";
    });
    return;
  }
  let last = p.lastChild;
  for (;;) {
    while (last && ((last.nodeType === 3 && !last.data) || (last.nodeType === 1 && last.localName !== "br" && !last.textContent && !last.querySelector("br, img, svg, canvas, [contenteditable='false']")))) last = last.previousSibling;
    if (last?.nodeType === 1 && last.localName !== "br" && last.getAttribute("contenteditable") !== "false" && last.lastChild) { last = last.lastChild; continue; }
    break;
  }
  if (last?.localName !== "br" || last.dataset.dwbPh) return;
  const pristine = pristineParas.get(p);
  const before = pristine ? pristine.querySelectorAll("br:not([data-dwb-ph])").length : 0;
  if (p.querySelectorAll("br:not([data-dwb-ph])").length <= before) return;
  const head = document.createRange();
  head.setStart(p, 0);
  head.setEndBefore(last);
  // pusty akapit — <br> trzyma wysokość linijki, ale to znacznik „dla oka”, nie łamanie wiersza:
  // bez oznaczenia Delete/Backspace uznawały, że za kursorem jest treść, i sklejanie robiła sama
  // przeglądarka — tylko w podglądzie; zapis przesuwał wtedy tekst dalszych akapitów o jeden
  // (testerzy AI 2026-11-27: tabela z PDF z treścią w złych komórkach)
  if (!head.toString().replace(/\uFEFF/g, "").trim()) { last.dataset.dwbPh = "1"; return; }
  const sel = window.getSelection();
  const caretAtBr = sel?.rangeCount && sel.isCollapsed && sel.getRangeAt(0).comparePoint(last, 0) >= 0;
  const parent = last.parentNode;
  const at = Array.prototype.indexOf.call(parent.childNodes, last);
  last.remove();
  if (caretAtBr) { const r = document.createRange(); r.setStart(parent, Math.min(at, parent.childNodes.length)); r.collapse(true); sel.removeAllRanges(); sel.addRange(r); }
}

function onInlineParagraphInput() {
  if (!readOnlyMode) setDirtyState(true);
}

// Zamiana słowa przez przeglądarkę: podpowiedź z paska klawiatury (iPhone, Android), poprawka
// pisowni z menu pod prawym przyciskiem, autokorekta. Nowe słowo jest w e.dataTransfer (e.data
// bywa puste), a zamieniany zakres w e.getTargetRanges() — kursor może stać gdzie indziej.
// Dawniej brany był e.data → pusty tekst wstawiany w miejsce zaznaczonego słowa: słowo znikało,
// zostawała dziura (zgłoszenie Mateusza 2026-10-05, telefon i komputer). Teraz: zakres z
// przeglądarki, stare słowo usunięte, nowe w formacie tego miejsca (jak przy pisaniu).
function replaceWordFromInput(e, p) {
  const text = e.data || e.dataTransfer?.getData("text/plain") || "";
  if (!text) return; // nie wiemy, co wstawić — niech zrobi to przeglądarka
  const target = e.getTargetRanges?.()?.[0];
  const sel = window.getSelection();
  let range = null;
  if (target && p.contains(target.startContainer) && p.contains(target.endContainer)) {
    range = document.createRange();
    range.setStart(target.startContainer, target.startOffset);
    range.setEnd(target.endContainer, target.endOffset);
  } else if (sel?.rangeCount && !sel.isCollapsed && p.contains(sel.getRangeAt(0).startContainer)) {
    range = sel.getRangeAt(0).cloneRange(); // bez zakresu od przeglądarki — zaznaczone słowo
  }
  // bez zakresu i bez zaznaczenia nie wiemy, które słowo zamienić — robi to przeglądarka (wie)
  if (!range) return;
  e.preventDefault();
  sel.removeAllRanges();
  sel.addRange(range);
  const style = getInheritedRunStyleAtCaret(p); // zaznaczone słowo: format jego pierwszego znaku, nie spacji przed nim
  if (runStyleHasProps(style)) insertStyledTextAtCaret(text, style, p);
  else insertTextAtCaret(text);
  onInlineParagraphInput();
  p.dispatchEvent(new Event("input", { bubbles: true })); // jak po zwykłym pisaniu (granice stron, szkic)
}

// Sąsiedni niewidoczny dystans oblewania (.dwb-wrap-hole / .dwb-anchor-wrap) przy zwiniętym kursorze.
function adjacentWrapGap(p, range, dir) {
  if (!p || !range || !range.collapsed) return null;
  let node = range.startContainer;
  let off = range.startOffset;
  while (node && node !== p) {
    if (node.nodeType === 3) {
      if (dir < 0 && off > 0) return null;
      if (dir > 0 && off < node.data.length) return null;
      const sib = dir < 0 ? node.previousSibling : node.nextSibling;
      if (sib) {
        if (sib.nodeType === 1 && sib.matches?.(".dwb-wrap-hole, .dwb-anchor-wrap")) return sib;
        return null;
      }
      const par = node.parentNode;
      off = Array.prototype.indexOf.call(par.childNodes, node) + (dir > 0 ? 1 : 0);
      node = par;
      continue;
    }
    const idx = dir < 0 ? off - 1 : off;
    if (idx >= 0 && idx < node.childNodes.length) {
      const sib = node.childNodes[idx];
      if (sib.nodeType === 1 && sib.matches?.(".dwb-wrap-hole, .dwb-anchor-wrap")) return sib;
      return null;
    }
    const par = node.parentNode;
    if (!par || par === p.parentNode) return null;
    off = Array.prototype.indexOf.call(par.childNodes, node) + (dir > 0 ? 1 : 0);
    node = par;
  }
  if (node === p) {
    const idx = dir < 0 ? off - 1 : off;
    const sib = idx >= 0 && idx < p.childNodes.length ? p.childNodes[idx] : null;
    if (sib?.nodeType === 1 && sib.matches?.(".dwb-wrap-hole, .dwb-anchor-wrap")) return sib;
  }
  return null;
}

function unwrapParaWrapKeepingCaret(p) {
  if (!p || typeof clearParagraphWrap !== "function" || !p.querySelector(".dwb-wrap-hole")) return;
  const sel = window.getSelection?.();
  const off = sel?.rangeCount && sel.isCollapsed && typeof paraCaretOffset === "function"
    ? paraCaretOffset(p, sel.anchorNode, sel.anchorOffset)
    : null;
  clearParagraphWrap(p);
  if (off != null && typeof locateParaCaret === "function") {
    const pt = locateParaCaret(p, off);
    const r = document.createRange();
    r.setStart(pt.node, pt.offset);
    r.collapse(true);
    sel.removeAllRanges();
    sel.addRange(r);
  }
  const sec = p.closest("section.docx");
  if (sec && typeof layoutSectionWraps === "function") {
    requestAnimationFrame(() => {
      if (sec.isConnected && !imeComposing()) layoutSectionWraps(sec);
    });
  }
}

function onParagraphBeforeInput(e) {
  if (readOnlyMode || e.defaultPrevented) return; // już obsłużone
  // zaznaczenie przez kilka akapitów, Backspace na granicy akapitów itp. (doc-selection.js)
  if (typeof dwbSel !== "undefined" && dwbSel.beforeInput(e)) return;
  if (e.isComposing) return;
  if (e.inputType === "deleteContentBackward" || e.inputType === "deleteContentForward") {
    const pDel = docCaretParagraph(e.target);
    const selDel = window.getSelection?.();
    if (pDel && selDel?.rangeCount && selDel.isCollapsed && adjacentWrapGap(pDel, selDel.getRangeAt(0), e.inputType === "deleteContentBackward" ? -1 : 1)) {
      unwrapParaWrapKeepingCaret(pDel);
    }
    return;
  }
  if (e.inputType !== "insertText" && e.inputType !== "insertReplacementText") return;
  const p = docCaretParagraph(e.target);
  if (!p) return;
  if (e.inputType === "insertReplacementText") { replaceWordFromInput(e, p); return; }
  const ch = e.data || "";
  // zaznaczone pole {{...}}: pisanie (i wklejony tekst) wchodzi w jego miejsce (field-fill.js)
  if (ch && dwbFields.replaceSelected(ch)) {
    e.preventDefault();
    onInlineParagraphInput();
    announceTypedChar(p, ch);
    return;
  }

  if (ch && getSnippetExpandMode() === "auto" && SNIPPET_EXPAND_DELIMITER_RE.test(ch)) {
    const before = getTextBeforeCaret(p);
    const m = before.match(SNIPPET_TRIGGER_AT_END_RE);
    const sn = m ? getSnippetByName(m[1]) : null;
    if (sn) {
      e.preventDefault();
      // wspólna droga (snippet-suggest.js): pola {{…}}, {cursor}, osobny krok cofania
      expandSnippetAtCaret(p, sn, m[0].length, ch);
      return;
    }
    // iOS zjadł spację przed „!” (snippet-suggest.js) — wyzwalacz mimo to, spacja wraca
    const eaten = !m && typeof window.snippetEatenSpaceQuery === "function" ? window.snippetEatenSpaceQuery(p, before) : null;
    const sn2 = eaten ? getSnippetByName(eaten) : null;
    if (sn2) {
      e.preventDefault();
      expandSnippetAtCaret(p, sn2, eaten.length + 1, ch, " ");
      return;
    }
  }

  if (ch && !currentTypingStyle() && dwbFields.typeOn(ch)) {
    e.preventDefault();
    onInlineParagraphInput();
    announceTypedChar(p, ch);
    return;
  }

  // litera wpisana z kursorem w środku pola/symbolu — obok wyspy, nie w niej
  const selNow = window.getSelection();
  if (selNow?.rangeCount && selNow.isCollapsed && caretOutOfIsland(selNow.getRangeAt(0), p) && !runStyleHasProps(mergeRunStyles(getInheritedRunStyleAtCaret(p), currentTypingStyle()))) {
    e.preventDefault();
    insertTextAtCaret(ch);
    onInlineParagraphInput();
    announceTypedChar(p, ch);
    return;
  }
  if (typeStyledText(p, ch)) e.preventDefault();
}

// Tekst z formatem miejsca i formatem włączonym dla dalszego pisania; false: nie ma żadnego, wstawia przeglądarka.
function typeStyledText(p, text) {
  const inherited = getInheritedRunStyleAtCaret(p);
  const typing = currentTypingStyle();
  const style = mergeRunStyles(inherited, typing);
  if (runStyleHasProps(style)) insertStyledTextAtCaret(text, style, p, { turnOff: typing });
  else if (caretAtLinkEdge(p) || (!hasOwnText(p) && window.getSelection()?.anchorNode === p)) insertTextAtCaret(text); // przeglądarka dopisałaby go do linku albo do pustego fragmentu po skasowanym tekście
  else return false;
  if (activeTypingStyle) typingStyleAt = caretPoint(); // kursor poszedł za wpisaną literą — format dalej obowiązuje
  onInlineParagraphInput();
  announceTypedChar(p, text);
  return true;
}

/** @param {Element} p */
function caretAtLinkEdge(p) {
  const sel = window.getSelection();
  return !!sel?.rangeCount && !!linkEdgeAt(p, sel.getRangeAt(0));
}

// Zwykły tekst z panelu albo schowka. Chromium przy execCommand nie wysyła „beforeinput”, więc ominąłby go włączony format
// i format pustego akapitu.
function insertPlainText(p, text) {
  return ((!!currentTypingStyle() || !hasOwnText(p) || caretAtLinkEdge(p)) && typeStyledText(p, text)) || document.execCommand("insertText", false, text);
}

// Znak wstawiony przez nas (preventDefault w beforeinput) — przeglądarka nie wyśle „input”.
// Dawniej pisanie w tekście z formatem (krój/rozmiar z pliku — większość dokumentów) omijało
// słuchaczy „input”: autolink, autokorekta (autocorrect.js), licznik zmian, szkic.
function announceTypedChar(p, ch) {
  p.dispatchEvent(new InputEvent("input", { bubbles: true, inputType: "insertText", data: ch }));
}

// ── format „dla dalszego pisania” ────────────────────────────────────────────
// Rozmiar/krój/kolor wybrany BEZ zaznaczenia obowiązuje tylko w tym miejscu kursora (jak
// w Wordzie): wpisany tam tekst go dostaje, a przestawienie kursora go porzuca. Dawniej zostawał
// na zawsze — rozmiar 9 ustawiony w jednym zdaniu „przyklejał się” do pisania w każdym innym
// akapicie, choć lista rozmiarów pokazywała już rozmiar nowego miejsca.
let typingStyleAt = null; // { node, offset } — miejsce, w którym obowiązuje activeTypingStyle

function caretPoint() {
  const sel = window.getSelection?.();
  if (!sel?.rangeCount) return null;
  const r = sel.getRangeAt(0);
  return { node: r.startContainer, offset: r.startOffset, range: !r.collapsed };
}

document.addEventListener("dwb:doc-replaced", () => { clearTypingStyle(); forgetImeWord(); }); // wybrany dla poprzedniego dokumentu

function setTypingStyle(props) {
  const kept = { ...currentTypingStyle() }; // z innego miejsca — porzucony
  Object.keys(props).forEach((k) => delete kept[k]); // null zdejmuje cechę
  activeTypingStyle = mergeRunStyles(kept, props);
  typingStyleAt = caretPoint();
}

// Zmiana formatu znaku akapitu (w:pPr/w:rPr) z formatu dalszego pisania: null zdejmuje cechę. Podgląd akapitu od razu,
// zwracany kształt idzie do pliku (applyRunStyleToParaRPr).
/** @param {HTMLElement} p @param {Record<string, any>} props */
function patchParaMark(p, props) {
  const keep = withoutIdleOffs(props, p);
  const patch = Object.fromEntries(Object.keys(props).map((k) => [k, keep[k] ?? null]));
  if ("underline" in patch && !patch.underline) patch.uStyle = null;
  const next = { ...paraRprOf(p), ...patch };
  Object.keys(next).forEach((k) => { if (next[k] == null) delete next[k]; });
  if (Object.keys(next).length) p.dataset.dwbParaRpr = JSON.stringify(next);
  else delete p.dataset.dwbParaRpr;
  const { color, highlight, ...font } = patch;
  return { font, color, highlight };
}

// Cecha zdjęta w oknie „Czcionka…” (null) ma być dla dalszego pisania wyłączona, a nie pominięta.
/** @type {Record<string, any>} */
const TYPING_OFF = { bold: false, italic: false, underline: false, strike: false, vertAlign: "baseline" };

// Format przełączony bez zaznaczenia. W pustym akapicie dostaje go też znak akapitu (jak w Wordzie): format jest po powrocie
// kursora, po Enterze i w pliku. stepped: krok Cofnij już jest.
/** @param {Record<string, any>} props @param {{ stepped?: boolean }} [opts] */
function setTypingFormat(props, { stepped = false } = {}) {
  props = Object.fromEntries(Object.entries(props).map(([k, v]) => [k, v ?? TYPING_OFF[k] ?? null]));
  setTypingStyle(props);
  const p = paragraphOfNode(typingStyleAt?.node);
  const index = p && !p.textContent.replace(/\uFEFF/g, "") && !p.dataset.lock && !p.dataset.noteKey && !imeComposing() ? resolveParaIndex(p) : -1;
  if (index < 0) return;
  const patch = () => patchParaMark(p, props);
  const mark = stepped ? patch() : asUndoStep("undoOpFormat", patch);
  applyInlineStructuralEdit({ op: "runStyle", ranges: [], emptyIndices: [index], ...mark });
}

function clearTypingStyle() {
  activeTypingStyle = null;
  typingStyleAt = null;
}

// ── format po skasowaniu liter ───────────────────────────────────────────────
// Przeglądarka sama pamięta format skasowanego tekstu i nakłada go na następną literę. Apka o tym nie wiedziała: „B” gasło,
// a litera wchodziła gruba, także po wyłączeniu „B” (iPhone, 2026-12-27). Teraz format trzyma apka, a pamięć przeglądarki
// jest zerowana. Zasada Worda (sprawdzona): dalej pisze się formatem PIERWSZEGO skasowanego znaku. Świadomie inaczej: format
// przełączony przed skasowaniem ostatniej litery akapitu zostaje przełączony (Word wraca do formatu skasowanej litery).
// Format, akapit, z którego pochodzi, i łamania wiersza sprzed skasowania trzymamy razem. Zeruje je następne „beforeinput”,
// zużycie (keepDeletedFormat) i forgetImeWord (nowe składane słowo, inny dokument).
/** @typedef {{ look: any, link: boolean, pending: any, p: Element | null, ime: boolean, brs: Set<Element> }} DeletedFormat */
/** @type {DeletedFormat | null} */
let deletedFormat = null;

const paragraphOfNode = (n) => (n?.nodeType === 1 ? n : n?.parentElement)?.closest(".docx-editable-p") || null;
// Tekst akapitu bez znaczników, których nie da się skasować literą po literze (numer przypisu stoi w każdym przypisie).
const hasOwnText = (p) => /[^\uFEFF]/.test([...p.childNodes].map((n) => (n.nodeType === 1 && n.matches(".note-mark") ? "" : n.textContent)).join(""));

/** @returns {DeletedFormat} */
function formatOfDeleted(range) {
  let node = null;
  if (range && !range.collapsed) {
    const root = range.commonAncestorContainer;
    const walker = document.createTreeWalker(root.nodeType === 1 ? root : root.parentNode, NodeFilter.SHOW_TEXT);
    for (let n = walker.currentNode.nodeType === 3 ? /** @type {Text} */ (walker.currentNode) : walker.nextNode(); n && !node; n = walker.nextNode()) {
      if (!range.intersectsNode(n) || !isDocTextNode(n)) continue;
      const island = n.parentElement.closest('[contenteditable="false"]');
      if (island && paragraphOfNode(n)?.contains(island)) continue; // przypisy leżą na liście, która sama jest „false”
      const text = n.data.slice(n === range.startContainer ? range.startOffset : 0, n === range.endContainer ? range.endOffset : n.length);
      if (/[^\uFEFF]/.test(text)) node = n;
    }
  }
  const link = node?.parentElement.closest("a[href]"); // tekst po skasowanym linku: bez jego wyglądu
  // klawiatura Androida zaznacza kasowany znak: włączony format obowiązuje na końcu tego zaznaczenia
  const sel = window.getSelection();
  const r = sel?.rangeCount ? sel.getRangeAt(0) : null;
  const p = paragraphOfNode(r?.endContainer);
  const at = typingStyleAt;
  const here = activeTypingStyle && r && p?.contains(at?.node) && textOffsetIn(p, at.node, at.offset) === textOffsetIn(p, r.endContainer, r.endOffset);
  const from = paragraphOfNode(node) || p;
  return { look: node && !link ? painterLookOf(node) : null, link: !!link, pending: here ? activeTypingStyle : null, p: from, ime: false, brs: new Set(from?.querySelectorAll("br:not([data-dwb-ph])")) };
}

/** @param {DeletedFormat | null} format */
function keepDeletedFormat(format) {
  deletedFormat = null;
  const sel = window.getSelection();
  const p = sel?.isCollapsed ? paragraphOfNode(sel.anchorNode) : null;
  if (!p) return;
  const caret = sel.getRangeAt(0).cloneRange();
  const empty = !hasOwnText(p);
  const keep = {};
  const own = format?.p === p; // kursor wylądował w innym akapicie albo komórce: tam obowiązuje format tego miejsca
  const look = own ? format.look : null;
  if (look) {
    /** @type {Record<string, any>} */
    const rpr = paraRprOf(p) || {}; // własny format pustego akapitu (np. komórki): następna litera dostałaby go zamiast skasowanego
    /** @type {Record<string, any>[]} */
    const now = [painterLookOf(caretStyleSourceNode(p, caret.startContainer, caret.startOffset)) || {}];
    if (empty) { // kursor bywa jeszcze w pustym fragmencie po skasowanym tekście, a wklejka wchodzi już poza nim
      const bare = p.appendChild(document.createElement("span")); // sam akapit ma w podglądzie rozmiar największej litery, nie swojego stylu
      now.push(painterLookOf(bare) || {});
      bare.remove();
    }
    ["bold", "italic", "underline", "strike", "color", "highlight", "vertAlign"].forEach((k) => {
      const off = { color: "auto", highlight: "none", vertAlign: "baseline" }[k] || false;
      if (rpr[k] != null || now.some((n) => (look[k] || off) !== (n[k] || off))) keep[k] = look[k] || off;
    });
    if (rpr.fontFamily || now.some((n) => look.family !== n.family)) keep.fontFamily = look.family;
    if (rpr.fontSize || now.some((n) => look.sizePt !== n.sizePt)) keep.fontSize = `${look.sizePt}pt`;
  }
  if (own && (empty || format.ime)) Object.assign(keep, format.pending);
  clearTypingStyle();
  scheduleFormatSync();
  if (!empty && !Object.keys(keep).length && !format?.ime && !format?.link) return; // skasowana litera wyglądała jak tekst obok
  sel.removeAllRanges(); // przeglądarka zapomina format skasowanego tekstu
  sel.addRange(caret);
  if (Object.keys(keep).length) setTypingStyle(keep);
}

function onDeleteBeforeInput(e) {
  deletedFormat = null;
  const composed = e.inputType === "insertCompositionText"; // też skasowane składane słowo
  if (!(/^delete/.test(e.inputType || "") || (composed && !e.data)) || readOnlyMode) return;
  const target = e.getTargetRanges?.()?.[0];
  const range = target ? document.createRange() : null;
  range?.setStart(target.startContainer, target.startOffset);
  range?.setEnd(target.endContainer, target.endOffset);
  deletedFormat = { ...formatOfDeleted(range), ime: composed || e.isComposing };
}

function onDeleteInput(e) {
  if (!/^delete/.test(e.inputType || "") || e.isComposing || deletedFormat?.ime) return; // składane słowo: onImeEnd
  keepDeletedFormat(deletedFormat);
}

// ── słowo składane przez klawiaturę (Android, klawisze martwe, japoński) ─────
// Składane litery wstawia sama przeglądarka („insertCompositionText” nie da się zatrzymać), więc omijały
// insertStyledTextAtCaret i pogrubienie włączone przed pisaniem gasło po pierwszej literze (Samsung, 2026-12-26).
// Przed literą zapamiętujemy, od którego znaku akapitu obowiązuje format. W trakcie słowa litery dostają go
// na miejscu (previewImeZone), po złożeniu słowa przechodzą zwykłą drogą pisania (finishImeZone).
/** @typedef {{ typing: any, base: any, link: Element | null, start: number, el?: Element | null }} ImeZone */
/** @type {{ p: HTMLElement, start: number, tail: number, len: number, zones: ImeZone[], previews: HTMLElement[] } | null} */
let imeWord = null; // słowo od znaku start, za nim stoi tail znaków; zones: odcinki z formatem, każdy do początku następnego
let imeNode = null; // węzeł składanego słowa
// Safari i Firefox: składania nie da się sprawdzić testem, więc tam słowo dostaje format dopiero w całości
const imeInChromium = /Chrome\//.test(navigator.userAgent);

function forgetImeWord() {
  imeWord = null;
  imeNode = null;
  deletedFormat = null;
}

// Wyliczane, a nie zapamiętane: Cofnij, inny dokument i Czytanie zdejmują słowo bez „compositionend”.
function imeComposing() {
  return !readOnlyMode && !!imeNode?.isConnected && !!docCaretParagraph(document.activeElement)?.contains(imeNode);
}

function textOffsetIn(p, node, offset) {
  const r = document.createRange();
  r.setStart(p, 0);
  r.setEnd(node, Math.min(offset, node.nodeType === 3 ? node.length : node.childNodes.length));
  return r.toString().length;
}

// Cofnij i Ponów wymieniają węzły akapitu: słowo, którego węzła już nie ma, jest nieważne, nawet gdy tekst ma tę samą długość.
function imeWordValid() {
  if (imeWord && !(imeNode?.isConnected && imeWord.p.isConnected && imeWord.p.textContent.length === imeWord.len)) imeWord = null;
  return !!imeWord;
}

// Apka po wstawieniu znaku zostawia kursor ZA węzłem („Ala”, „ ” |). Gdy to koniec akapitu, Chromium gubi składanie po
// pierwszej literze i klawiatura wpisuje ją drugi raz („kkota”), więc słowo zaczynamy zawsze z kursorem w tekście.
function onImeStart() {
  forgetImeWord();
  const sel = window.getSelection();
  const typing = sel?.isCollapsed ? currentTypingStyle() : null; // zaznaczone słowo: klawiatura podjęła gotowe, format czeka na jego końcu
  let n = imeInChromium && sel?.isCollapsed && sel.anchorNode?.nodeType === 1 ? sel.anchorNode.childNodes[sel.anchorOffset - 1] : null;
  while (n?.lastChild && /** @type {Element} */ (n).getAttribute("contenteditable") !== "false") n = n.lastChild;
  if (n && docCaretParagraph(document.activeElement)?.contains(n)) {
    if (n.nodeType === 3) sel.collapse(n, /** @type {Text} */ (n).length);
    else if (/** @type {Element} */ (n).hasAttribute?.("data-dwb-ph")) sel.collapse(n.parentNode, [...n.parentNode.childNodes].indexOf(n)); // pusta linia po miękkim Enterze: przed <br>, który ją trzyma
  }
  if (typing) typingStyleAt = caretPoint();
  imeNode = caretPoint()?.node || null;
}

function onImeBeforeInput(e) {
  if (e.inputType !== "insertCompositionText" || readOnlyMode) return;
  const p = docCaretParagraph(e.target);
  const sel = window.getSelection();
  const r = p && sel?.rangeCount ? sel.getRangeAt(0).cloneRange() : null;
  if (!r || !p.contains(r.endContainer)) return;
  const start = textOffsetIn(p, r.startContainer, r.startOffset);
  r.collapse(false); // zaznaczone jest całe zaczęte słowo
  if (!(activeTypingStyle || imeWord || paraRprOf(p) || linkEdgeAt(p, r))) return;
  const end = textOffsetIn(p, r.endContainer, r.endOffset);
  if (!imeWordValid() || imeWord.p !== p || end !== imeWord.len - imeWord.tail) imeWord = null;
  const at = typingStyleAt;
  const typing = activeTypingStyle && p.contains(at?.node) && textOffsetIn(p, at.node, at.offset) === end ? activeTypingStyle : null;
  if (imeWord ? !typing || typing === imeWord.zones.at(-1).typing : !typing && !paraRprOf(p) && !linkEdgeAt(p, r)) return;
  if (!imeWord) {
    const len = p.textContent.length;
    imeWord = { p, start, tail: len - end, len, zones: [], previews: [] };
  }
  const src = caretStyleSourceNode(p, r.endContainer, r.endOffset); // tekst, po którym słowo dziedziczy wygląd
  const link = (src.nodeType === 1 ? src : src.parentElement).closest("a[href]");
  imeWord.zones.push({ typing, base: getInheritedRunStyleAtCaret(p, r), link, start: end });
}

function onImeInput(e) {
  if (!imeWord && !/Composition/.test(e.inputType || "")) return; // skasowane całe słowo przychodzi jako „deleteContentBackward”
  if (imeWord?.p.isConnected) {
    imeWord.len = imeWord.p.textContent.length;
    const end = Math.max(0, imeWord.len - imeWord.tail);
    imeWord.zones.forEach((z) => { z.start = Math.min(z.start, end); }); // skasowane litery słowa
    imeWord.zones = imeWord.zones.filter((z, i, all) => i === all.length - 1 || z.start < all[i + 1].start);
    if (imeInChromium) styleImeWord(previewImeZone);
    if (activeTypingStyle) typingStyleAt = caretPoint();
  }
  const at = caretPoint();
  imeNode = at?.node.nodeType === 1 ? at.node.childNodes[at.offset - 1] || at.node : at?.node || null;
}

function onImeEnd() {
  if (imeWordValid()) {
    styleImeWord(finishImeZone);
    if (imeWord.len - imeWord.tail === imeWord.start) { // skasowano całe słowo: Chromium pamięta jego styl i nałożyłby go z następną literą na resztę akapitu
      const sel = window.getSelection();
      const caret = sel.rangeCount ? sel.getRangeAt(0).cloneRange() : null;
      sel.removeAllRanges();
      if (caret) sel.addRange(caret);
    }
    // stuknięto już gdzie indziej: format zostaje przy słowie, nie idzie za kursorem
    if (activeTypingStyle && imeWord.p.contains(caretPoint()?.node) && getCaretOffset(imeWord.p) === imeWord.len - imeWord.tail) typingStyleAt = caretPoint();
  }
  const format = deletedFormat;
  forgetImeWord();
  // klawiatura skasowała całe słowo; format przełączony przed jego skasowaniem jest na końcu słowa
  if (format?.ime && format.p === paragraphOfNode(caretPoint()?.node)) keepDeletedFormat({ ...format, pending: currentTypingStyle() || format.pending });
}

// Kursor (albo zaznaczenie zrobione przez klawiaturę) mieści się w składanym słowie.
function caretInImeWord() {
  if (!imeWordValid()) return false;
  const { p, start, len, tail } = imeWord;
  const r = window.getSelection().getRangeAt(0);
  return p.contains(r.startContainer) && p.contains(r.endContainer)
    && textOffsetIn(p, r.startContainer, r.startOffset) >= start && textOffsetIn(p, r.endContainer, r.endOffset) <= len - tail;
}

function styleImeWord(apply) {
  const { p, zones, previews, len, tail } = imeWord;
  const sel = window.getSelection();
  const away = sel?.rangeCount && !p.contains(sel.anchorNode) ? sel.getRangeAt(0).cloneRange() : null; // stuknięto już gdzie indziej
  const caret = getCaretOffset(p);
  let changed = false;
  if (apply === finishImeZone) {
    changed = previews.some((el) => p.contains(el));
    previews.forEach((el) => el.replaceWith(...el.childNodes));
  }
  zones.forEach((zone, i) => {
    const end = zones[i + 1]?.start ?? len - tail;
    if (end <= zone.start) return;
    const first = resolveTextPosition(p, zone.start + 1).node;
    const last = resolveTextPosition(p, end).node;
    const range = document.createRange();
    range.setStart(first, zone.start - textOffsetIn(p, first, 0));
    range.setEnd(last, end - textOffsetIn(p, last, 0));
    const style = mergeRunStyles(zone.link && !zone.link.contains(first) ? {} : zone.base, zone.typing); // obok linku: bez jego wyglądu
    if (apply(zone, range, style)) changed = true;
  });
  if (!changed) return;
  if (away) { sel.removeAllRanges(); sel.addRange(away); return; }
  const zone = zones.find((z, i) => z.start === caret && caret < (zones[i + 1]?.start ?? len - tail)); // kursor klawiatury na początku słowa
  const at = zone ? { node: resolveTextPosition(p, caret + 1).node, offset: 0 } : resolveTextPosition(p, caret);
  if (at) sel.collapse(at.node, at.offset); // null: skasowano jedyne słowo akapitu
}

// Format od pierwszej litery, bez przerywania składania. Chromium trzyma słowo w żywym zakresie DOM, więc liter
// nie wolno skasować ani wyjąć: zakres by się zapadł, a klawiatura wpisałaby je drugi raz. splitText (także od
// zera) zostawia początek zakresu przed literami, a fragment wstawiony tuż PRZED nimi zostawia koniec za sobą.
function previewImeZone(zone, range, style) {
  const node = range.startContainer;
  if (zone.el?.contains(node) || node !== range.endContainer) return false;
  const el = document.createElement("span");
  // Wyłączone podkreślenie widać dopiero po złożeniu słowa: styl dziecka go nie zdejmie, a inline-block jest dla Chromium
  // osobnym blokiem, więc skasowanie litery zabierało podkreślenie także tekstowi obok.
  el.style.cssText = runStyleToCss(style);
  if (!el.style.length && !zone.typing) return false;
  imePreviewStyles.set(el, { ...style, color: style.color === "auto" ? "" : style.color, highlight: style.highlight === "none" ? "" : style.highlight, vertAlign: style.vertAlign === "baseline" ? "" : style.vertAlign });
  const { startOffset, endOffset } = range;
  if (node.length > endOffset) node.splitText(endOffset);
  const letters = node.splitText(startOffset);
  letters.before(el);
  el.append(letters);
  zone.el = el;
  imeWord.previews.push(el);
  return true;
}

// Zaraz znikną wszystkie litery odcinka (skasowane albo zastąpione podpowiedzią). Chromium, kasując cały fragment z własnym stylem, zdejmuje pogrubienie i rozmiar
// także z tekstu obok, więc litery wracają wcześniej do tekstu przed nimi. Od pierwszego odcinka zaczyna się zakres
// składania (patrz previewImeZone), dlatego on oddaje tylko styl.
// Osobny nasłuch, po undo.js: Cofnij zapamiętuje jeszcze literę z jej formatem.
function dropEmptiedImePreviews(e) {
  if (e.inputType !== "insertCompositionText" || !imeWord) return;
  const word = imeWord.p.textContent.slice(imeWord.start, imeWord.len - imeWord.tail);
  let same = 0; // tyle początkowych liter zostaje na miejscu
  while (same < word.length && word[same] === e.data?.[same]) same++;
  imeWord.zones.forEach((zone) => {
    const { el } = zone;
    if (!el || imeWord.start + same > zone.start) return;
    if (zone.start > imeWord.start) { el.before(...el.childNodes); el.remove(); } else el.removeAttribute("style");
    imePreviewStyles.delete(el);
    zone.el = null;
  });
}

// Słowo złożone: ten sam wynik co przy zwykłym pisaniu (doklejone do poprzedniego fragmentu, bez zbędnych „nie”).
function finishImeZone(zone, range, style) {
  const text = range.toString();
  range.deleteContents();
  const sel = window.getSelection();
  sel.removeAllRanges();
  sel.addRange(range);
  insertStyledTextAtCaret(text, style, imeWord.p, { turnOff: zone.typing });
  return true;
}

function onTypingStyleSelectionChange() {
  if (!activeTypingStyle || !typingStyleAt) return;
  const now = caretPoint();
  if (!now || !docCanvasEl?.contains(now.node)) return; // fokus w pasku/liście — kursor w tekście ten sam
  if (caretInImeWord()) return; // kursor chodzi za składanym słowem
  if (now.range || now.node !== typingStyleAt.node || now.offset !== typingStyleAt.offset) clearTypingStyle();
}

// Format dla pisania w BIEŻĄCYM miejscu — sprawdzany w chwili użycia: „selectionchange” przychodzi
// z opóźnieniem, a litera wpisana zaraz po strzałce dostawała jeszcze format starego miejsca.
function currentTypingStyle() {
  onTypingStyleSelectionChange();
  return activeTypingStyle;
}

// ── krój i rozmiar w miejscu kursora (pasek formatu + pasek stanu) ─────────────
// Jak pola kroju i rozmiaru na wstążce Worda: zawsze to, co naprawdę jest w miejscu kursora
// (z dziedziczeniem po stylu akapitu), puste przy zaznaczeniu z kilkoma różnymi.
// Dawniej lista rozmiarów zmieniała się tylko przy fragmencie z WŁASNYM rozmiarem — w akapicie
// z rozmiarem ze stylu zostawała poprzednia wartość (np. 9 z innego zdania).
const WORD_FONT_SIZES = [8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72];
const COMMON_FONT_FAMILIES = ["Aptos", "Arial", "Calibri", "Calibri Light", "Cambria", "Courier New", "Garamond", "Georgia", "Segoe UI", "Tahoma", "Times New Roman", "Trebuchet MS", "Verdana"];

function docPreviewHost() {
  return docCanvasEl?.querySelector(".docx-preview-host") || null;
}

// Zakres zaznaczenia/kursora w dokumencie; gdy fokus uciekł do paska — ostatni zapamiętany.
function docSelectionRange({ remembered = true } = {}) {
  const host = docPreviewHost();
  if (!host) return null;
  const sel = window.getSelection?.();
  if (sel?.rangeCount) {
    const r = sel.getRangeAt(0);
    if (host.contains(r.startContainer)) return r;
  }
  if (remembered && lastDocCaret?.p?.isConnected && host.contains(lastDocCaret.p)) return lastDocCaret.range;
  return null;
}

function docSelectionIsRange() {
  const r = docSelectionRange();
  return !!r && !r.collapsed;
}

// Tekst treści (bez nagłówka/stopki strony i znaczków list) — liczy się do kroju/rozmiaru.
function isDocTextNode(n) {
  const el = n?.parentElement;
  return !!el && !!el.closest("p") && !el.closest("header, footer, .dwb-page-break");
}

function paraRprOf(p) {
  if (!p?.dataset?.dwbParaRpr || (p.textContent || "").replace(/\uFEFF/g, "")) return null;
  try { return JSON.parse(p.dataset.dwbParaRpr); } catch (_) { return null; }
}

function currentTextFormat() {
  const range = docSelectionRange();
  if (!range) return null;
  const fmt = textFormatOfRange(range, isDocTextNode);
  if (!fmt) return null;
  const p = range.collapsed ? (range.startContainer.nodeType === 1 ? range.startContainer : range.startContainer.parentElement)?.closest?.(".docx-editable-p") : null;
  const rpr = p ? paraRprOf(p) : null;
  if (rpr) {
    if (rpr.fontSize) fmt.sizePt = cssFontSizeToPt(rpr.fontSize) || fmt.sizePt;
    if (rpr.fontFamily) fmt.family = rpr.fontFamily;
    fmt.families = [fmt.family];
    fmt.sizes = [fmt.sizePt];
  }
  const pending = range.collapsed ? currentTypingStyle() : null;
  if (pending) {
    if (pending.fontSize) fmt.sizePt = cssFontSizeToPt(pending.fontSize) || fmt.sizePt;
    if (pending.fontFamily) fmt.family = pending.fontFamily;
    fmt.families = [fmt.family];
    fmt.sizes = [fmt.sizePt];
  }
  return fmt;
}

function fmtPt(pt) {
  return String(pt).replace(".", currentLang === "pl" ? "," : ".");
}

// Wyróżnienie akapitu z kursorem (dawniej :focus akapitu-pola; teraz polem jest cały dokument).
// Przy zaznaczeniu przez kilka akapitów bez wyróżnienia — widać samo zaznaczenie, jak w Wordzie.
let caretParaEl = null;
function markCaretParagraph() {
  const sel = window.getSelection?.();
  let p = null;
  if (sel?.rangeCount && !readOnlyMode) {
    const r = sel.getRangeAt(0);
    const at = (n) => (n?.nodeType === 1 ? n : n?.parentElement)?.closest?.(".docx-editable-p");
    const a = at(r.startContainer);
    if (a && a === at(r.endContainer) && a.closest(".docx-edit-root")) p = a;
  }
  if (p === caretParaEl) return;
  caretParaEl?.classList.remove("dwb-caret-p");
  caretParaEl = p;
  p?.classList.add("dwb-caret-p");
  if (p) fixHangingBox(p); // ramka akapitu z wysuniętym 1. wierszem (dawniej przy fokusie akapitu)
}

let formatSyncRaf = 0;
function scheduleFormatSync() {
  if (formatSyncRaf) return;
  formatSyncRaf = requestAnimationFrame(() => { formatSyncRaf = 0; syncFormatIndicators(); });
}

function syncFormatIndicators() {
  syncBiuButtons();
  const fmt = originalFileBytes ? currentTextFormat() : null;
  const sizeSel = /** @type {HTMLSelectElement | null} */ (document.getElementById("fmtFontSize"));
  const famSel = /** @type {HTMLSelectElement | null} */ (document.getElementById("fmtFontFamily"));
  if (sizeSel && document.activeElement !== sizeSel) {
    const pt = fmt?.sizePt || 0;
    let cur = /** @type {HTMLOptionElement | null} */ (sizeSel.querySelector('option[data-cur]'));
    if (pt && !WORD_FONT_SIZES.includes(pt)) {
      if (!cur) { cur = document.createElement("option"); cur.dataset.cur = "1"; sizeSel.insertBefore(cur, sizeSel.querySelector('option[value="__custom"]')); }
      cur.value = String(pt); cur.textContent = fmtPt(pt);
    } else cur?.remove();
    sizeSel.value = pt ? String(pt) : "";
  }
  if (famSel && document.activeElement !== famSel) {
    const fam = fmt?.family || "";
    let cur = /** @type {HTMLOptionElement | null} */ (famSel.querySelector('option[data-cur]'));
    if (fam && ![...famSel.options].some((o) => o.value === fam && !o.dataset.cur)) {
      // tuż za pustą pozycją (pozostałe są w grupach <optgroup> — nie dzieci listy)
      if (!cur) { cur = document.createElement("option"); cur.dataset.cur = "1"; famSel.insertBefore(cur, famSel.firstElementChild?.nextSibling || null); }
      cur.value = fam; cur.textContent = fam;
    } else cur?.remove();
    famSel.value = fam;
    famSel.style.fontFamily = fam ? `"${fam}", var(--font-ui, system-ui)` : "";
  }
  const status = document.getElementById("statusFont");
  if (status) {
    if (!fmt) { status.textContent = ""; status.hidden = true; return; }
    const fams = fmt.families.filter(Boolean);
    const famText = fmt.family || (fams.length > 1 ? t("fontMixed", { n: fams.length }) : fams[0] || "");
    const sizes = fmt.sizes.filter(Boolean);
    const sizeText = fmt.sizePt ? `${fmtPt(fmt.sizePt)} pt` : sizes.length > 1 ? `${fmtPt(sizes[0])}–${fmtPt(sizes[sizes.length - 1])} pt` : "";
    status.textContent = [famText, sizeText].filter(Boolean).join(" · ");
    status.hidden = !status.textContent;
  }
}

// Lista krojów: najpierw te z dokumentu (word/fontTable.xml i użyte w podglądzie), potem popularne.
let fontListKey = "";
async function refreshFontFamilyList() {
  const famSel = document.getElementById("fmtFontFamily");
  if (!famSel || !originalFileBytes) return;
  const docFonts = new Set();
  try {
    const zip = await loadDocxZipCached(originalFileBytes);
    const xml = await zip.file("word/fontTable.xml")?.async("string");
    if (xml) for (const m of xml.matchAll(/<w:font\b[^>]*\bw:name="([^"]+)"/g)) docFonts.add(m[1].replace(/&amp;/g, "&").replace(/&quot;/g, '"'));
  } catch (_) { /* bez listy z pliku */ }
  // kroje symboli i dalekowschodnie z tabeli Worda nie są do pisania tekstu
  const skip = /^(symbol|wingdings.*|webdings|ms mincho|ms gothic|simsun|mangal|batang|mingliu.*|ms ?pmincho|yu .*|dengxian.*|times new roman cyr)$/i;
  const docList = [...docFonts].filter((f) => !skip.test(f)).sort((a, b) => a.localeCompare(b));
  const key = `${currentLang}|${docList.join("|")}`;
  if (key === fontListKey) return;
  fontListKey = key;
  famSel.replaceChildren();
  const blank = new Option("", "");
  blank.hidden = true;
  famSel.appendChild(blank);
  const group = (label, list) => {
    if (!list.length) return;
    const g = document.createElement("optgroup");
    g.label = label;
    list.forEach((f) => { const o = new Option(f, f); o.style.fontFamily = `"${f}"`; g.appendChild(o); });
    famSel.appendChild(g);
  };
  group(t("fontGroupDoc"), docList);
  group(t("fontGroupCommon"), COMMON_FONT_FAMILIES.filter((f) => !docFonts.has(f)));
  famSel.appendChild(new Option(t("fontOther"), "__custom"));
  syncFormatIndicators();
}

function resolveParaIndex(p) {
  // Kolejność w DOM, nie data-para-index: po Enterze/Backspace (kolejka niżej) indeksy
  // w atrybutach są nieaktualne aż do następnego syncInlineEditMode.
  const idx = collectPreviewParagraphElements(p?.closest(".docx-preview-host")).indexOf(p);
  if (idx >= 0) return idx;
  const stored = Number(p?.dataset?.paraIndex);
  return Number.isFinite(stored) && stored >= 0 ? stored : -1;
}

function isListParagraph(p) {
  if (!p) return false;
  return p.classList.contains("docx-bullet-fixed")
    || p.classList.contains("docx-list-numbered-fixed")
    || /docx-num-\d+-\d+/.test(p.className || "");
}

function getCaretOffset(el) {
  const sel = window.getSelection();
  if (!sel?.rangeCount) return (el.innerText || "").length;
  const range = sel.getRangeAt(0);
  if (!el.contains(range.startContainer)) return (el.innerText || "").length;
  const pre = range.cloneRange();
  pre.selectNodeContents(el);
  pre.setEnd(range.startContainer, range.startOffset);
  return pre.toString().length;
}

// Miejsce kursora do odtworzenia po przerysowaniu. Akapit przypisu nie ma numeru w treści: klucz przypisu i kolejność w nim.
function caretPlace(p = docCaretParagraph(document.activeElement)) {
  if (!p || !docCanvasEl?.contains(p)) return null;
  const note = p.dataset.noteKey;
  return { paraIndex: note ? dwbNotes.paras(note).indexOf(p) : resolveParaIndex(p), offset: getCaretOffset(p), note };
}

// ── pamięć kursora w dokumencie ──────────────────────────────────────────────
// Przyciski i pola w panelu („Wstaw placeholder”, „Wstaw treść” snippetu, rozmiar czcionki)
// zabierają fokus — w chwili kliknięcia activeElement to już pole/przycisk, a na iPhonie
// zaznaczenie w tekście znika. Dawniej wynik: „Ustaw kursor w akapicie”, choć kursor był.
// Pamiętamy ostatnie położenie kursora/zaznaczenia w edytowalnym akapicie i przywracamy je.
let lastDocCaret = null; // { p, range }
let restoringDocCaret = false;
function rememberDocCaret() {
  if (restoringDocCaret) return;
  const sel = window.getSelection?.();
  if (!sel?.rangeCount) return;
  const range = sel.getRangeAt(0);
  const pick = (n) => (n?.nodeType === 1 ? n : n?.parentElement)?.closest?.(".docx-editable-p, .docx-locked-p") || null;
  const p = pick(range.startContainer) || pick(range.endContainer);
  if (p && docCanvasEl?.contains(p)) lastDocCaret = { p, range: range.cloneRange() };
}
document.addEventListener("selectionchange", rememberDocCaret);
// „selectionchange” przychodzi z opóźnieniem: paleta albo Szukaj otwarte tuż po pisaniu zapamiętywały kursor
// sprzed ostatnich liter. Fokus wychodzi z tekstu = ostatnia chwila na prawdziwe miejsce.
docCanvasEl?.addEventListener("focusout", rememberDocCaret);

// Zablokowany akapit pod bieżącym albo ostatnim zaznaczeniem — nie wracamy po cichu do
// poprzedniego edytowalnego akapitu (testerzy AI 2026-11-27, AUDYT-MOBILE #9).
function lockedDocCaret() {
  const sel = window.getSelection?.();
  if (sel?.rangeCount) {
    const r = sel.getRangeAt(0);
    const pick = (n) => (n?.nodeType === 1 ? n : n?.parentElement)?.closest?.(".docx-locked-p") || null;
    const cur = pick(r.startContainer) || pick(r.endContainer);
    if (cur && docCanvasEl?.contains(cur)) return cur;
  }
  return lastDocCaret?.p?.isConnected && lastDocCaret.p.classList.contains("docx-locked-p") ? lastDocCaret.p : null;
}

// Wyjaśnienie przy akapicie tylko do odczytu: po najechaniu myszą, a na dotyku już po stuknięciu (dawniej dopiero po długim
// przytrzymaniu, więc na telefonie klawiatura „nie działała” bez słowa). null zdejmuje je.
/** @param {HTMLElement} p @param {string | null | undefined} lock */
function setLockHint(p, lock) {
  ["hint", "hintPl", "hintEn", "hintTouch", "hintTap", "hintDuration", "lockWhy"].forEach((k) => delete p.dataset[k]);
  if (!lock) return;
  Object.assign(p.dataset, { hint: "", hintPl: I18N.pl[lock], hintEn: I18N.en[lock], hintTouch: lock === "lockForm" ? "off" : "on", lockWhy: lock });
  if (lock === "lockForm") return; // pola formularza działają normalnie
  p.dataset.hintTap = "";
  if (matchMedia("(any-pointer: coarse)").matches) p.dataset.hintDuration = "5"; // zdanie do przeczytania, nie nazwa przycisku
}

// Pisanie z kursorem w takim akapicie: powiedz, czemu litery nie wchodzą.
document.addEventListener("keydown", (e) => {
  if (readOnlyMode || e.defaultPrevented || e.ctrlKey || e.metaKey || e.altKey || !(e.key.length === 1 || ["Enter", "Backspace", "Delete"].includes(e.key))) return;
  const el = /** @type {HTMLElement} */ (e.target);
  if (el !== document.body && (!docCanvasEl?.contains(el) || el.matches("input, textarea, select, button"))) return;
  if (document.body.classList.contains("pp-open") || document.querySelector("dialog[open]")) return; // klawisz nie jest dla dokumentu pod spodem
  const lock = lockedDocCaret()?.dataset.lockWhy;
  if (!lock || lock === "lockForm") return;
  if (e.key === "Backspace") e.preventDefault(); // poza polem edycji WebKit cofa nim stronę w przeglądarce
  if (!document.querySelector(".cursor-hint.is-visible")) toast(t(lock), "info"); // widoczna podpowiedź mówi to samo
});

// Akapit z kursorem: bieżący, a gdy fokus uciekł do panelu — ostatni zapamiętany (przywrócony).
function restoreDocCaret(opts) {
  if (readOnlyMode) return null;
  const force = !!opts?.force;
  const active = docCaretParagraph(document.activeElement);
  if (active && !force) return active;
  if (lockedDocCaret()) return null;
  const saved = lastDocCaret;
  if (!saved || !saved.p.isConnected || !saved.p.classList.contains("docx-editable-p")) return null;
  restoringDocCaret = true;
  try {
    focusDocParagraph(saved.p);
    const sel = window.getSelection();
    sel.removeAllRanges();
    try { sel.addRange(saved.range.cloneRange()); } catch (_) {
      const r = document.createRange(); r.selectNodeContents(saved.p); r.collapse(false); sel.addRange(r);
    }
  } finally {
    restoringDocCaret = false;
  }
  return saved.p;
}

// Wspólny powrót fokusu do dokumentu po zamknięciu nakładek (paleta, szukanie, okienka, menu).
// W Edycji przywraca dokładny kursor lub zaznaczenie; poza Edycją albo bez kursora — fallback.
function returnFocusToEditor(fallbackEl) {
  if (restoreDocCaret({ force: true })) return true;
  if (fallbackEl && fallbackEl.isConnected && typeof fallbackEl.focus === "function") {
    try { fallbackEl.focus({ preventScroll: true }); } catch (_) {}
    return true;
  }
  return false;
}

// Wstawienie z panelu jako osobny krok cofania (undo.js ładuje się później — sprawdzamy w chwili użycia).
function asUndoStep(label, fn) {
  return typeof dwbUndo !== "undefined" && dwbUndo.record ? dwbUndo.record(label, fn) : fn();
}

// Wklejanie: czysty tekst w formacie miejsca kursora (jak „Zachowaj tylko tekst” w Wordzie).
// Bez tego przeglądarka wklejała surowy HTML z Worda/strony — obce style, a akapity z
// wklejanego tekstu jako <p> w środku akapitu (rozjeżdżało numerację akapitów z plikiem).
// Jeden wiersz — w miejscu kursora, bez przerysowania. Kilka wierszy — jak w Wordzie każdy to
// osobny akapit z formatem akapitu, w który wklejamy (w liście: kolejne punkty), puste wiersze
// = puste akapity (decyzja Mateusza 2026-10-05; dawniej łamania wiersza w jednym akapicie).
// Całość = jeden krok cofania.
function onDocPaste(e) {
  if (readOnlyMode) return;
  // Linux (X11): środkowy przycisk otwierający koło poleceń potrafi przy mouseup wysłać wklejenie
  // zaznaczenia podstawowego (PRIMARY) w aktywny akapit — ignorujemy wklejenie przy otwartym kole.
  if (document.body.classList.contains("qw-open")) {
    e.preventDefault();
    return;
  }
  // wklejenie w miejsce zaznaczenia kilku akapitów: najpierw usuwamy zaznaczenie (doc-selection.js).
  // Odmowa (część tabeli i tekst obok niej — komunikat selPartialTable) = nic nie wklejamy, jak przy
  // pisaniu. Dawniej wklejanie szło dalej na nietkniętym zaznaczeniu: przeglądarka sklejała akapit spod
  // tabeli z komórką, plik tego nie umiał — o akapit więcej i zdublowana zakładka (chaos, ziarno 23).
  if (typeof dwbSel !== "undefined" && dwbSel.collapseForInsert() === false) {
    e.preventDefault();
    return;
  }
  const p = docCaretParagraph(e.target);
  if (!p) return;
  // nasz schowek (Kopiuj/Wytnij w tym dokumencie): formatowanie źródła, jak w Wordzie
  const clip = dwbClip.get(e.clipboardData?.getData("application/x-dwb-clip") || "");
  const inNote = !!p.dataset.noteKey; // w treści przypisu nie może stać ani przypis, ani komentarz
  if (clip && !inNote && clipFits(clip)) {
    if (clip.pPrs) {
      e.preventDefault();
      pasteClipParagraphs(p, clip);
      return;
    }
    if (clip.html && insertInternalCommentFragment(clip.html, { own: true, sb: clip.sb, eb: clip.eb })) {
      e.preventDefault();
      onInlineParagraphInput();
      composeUi?.paintCommentHighlights?.();
      return;
    }
  }
  const fragment = dwbCommentFrags.get(e.clipboardData?.getData("application/x-dwb-comment-fragment") || "");
  if (fragment && !inNote && clipFits(fragment) && insertInternalCommentFragment(fragment.html)) {
    e.preventDefault();
    onInlineParagraphInput();
    // CSS Highlight API trzyma obiekty Range, nie obserwuje wstawienia markerów do DOM.
    // Bez tego kotwica była już poprawna w pliku, ale jej podświetlenie/karta wracały dopiero
    // po Cofnij lub innym ruchu kursora, który przypadkiem odświeżał zakresy.
    composeUi?.paintCommentHighlights?.();
    return;
  }
  // Apple Notes, Markdown, strony WWW, Google Docs, Word: struktura i proste style (paste-rich.js).
  // Zwykły tekst bez formatowania — dalej niżej, jak dawniej.
  const from = clip || dwbCopied;
  const own = clipFromHere(from) && (!!clip || from.text === clipLetters(e.clipboardData?.getData("text/plain")));
  // dalej idzie już sam tekst: numer przypisu zostałby w nim zwykłą cyfrą
  const cleaned = dwbPaste.withoutMarks(e.clipboardData);
  const data = cleaned || e.clipboardData;
  if (cleaned?.what) toast(t(!own ? `pasteForeign_${cleaned.what}` : inNote && cleaned.what !== "comments" ? "noteInNote" : `pastePlain_${cleaned.what}`), "info");
  const rich = typeof dwbPaste !== "undefined" ? dwbPaste.parse(data) : null;
  if (rich) {
    e.preventDefault();
    dwbPaste.apply(p, rich).catch((err) => log(`Wklejanie: ${err.message || err}`, "error"));
    return;
  }
  const text = data?.getData("text/plain");
  if (text == null) return;
  e.preventDefault();
  pastePlainText(p, text.replace(/\uFEFF/g, ""));
}

// Zwykły tekst w miejscu kursora (też „Zachowaj tylko tekst” z opcji wklejania — paste-rich.js).
function pastePlainText(p, text) {
  const lines = text.replace(/\r\n?/g, "\n").replace(/\n+$/, "").split("\n");
  if (lines.length > 1 && typeof dwbPaste !== "undefined") {
    const blocks = lines.map((line) => ({ type: "p", runs: line ? [{ text: line }] : [] }));
    dwbPaste.apply(p, blocks, { keepPara: true }).catch((err) => log(`Wklejanie: ${err.message || err}`, "error"));
    return;
  }
  if (lines.length === 1 && lines[0]) {
    // inteligentne wklejanie (Word): słowo przy słowie dostaje spację, bez podwójnej spacji
    const sel = window.getSelection();
    const [left, right] = sel?.rangeCount ? textAroundCaret(p, sel.getRangeAt(0)) : ["", ""];
    const sm = smartPasteEdges(left, right, lines[0]);
    lines[0] = sm.lead + sm.text + sm.trail;
  }
  asUndoStep("undoOpPaste", () => {
    lines.forEach((line, i) => {
      if (i) document.execCommand("insertLineBreak");
      if (line && !dwbFields.replaceSelected(line)) insertPlainText(p, line);
    });
  });
  onInlineParagraphInput();
}

// Komentarze wycięte w całości (doc-selection.js, Wytnij) — są w schowku, więc przebudowa pliku
// przed wklejeniem NIE kasuje ich treści z comments.xml (buildPatchedDocx usuwa komentarze bez
// odwołania w tekście). Wklejenie zdejmuje je z listy; niewklejone znikają przy zapisie
// (buildDocumentForSave) — jak w Wordzie. Dawniej: po Wklej samo podświetlenie, bez komentarza.
const dwbClipComments = new Set();
// Rekordy schowka z Kopiuj/Wytnij (doc-selection.js rememberClip) i numer otwartego dokumentu —
// wklejamy z formatowaniem tylko w tym samym dokumencie (obrazy i komentarze to jego części).
const dwbClip = new Map();
const dwbClipNotes = new Set(); // „footnote:N” wyciętych przypisów — jak dwbClipComments
// Fragmenty z komentarzami (Kopiuj/Wytnij): HTML zostaje w pamięci, w schowku tylko losowy klucz.
// Dawniej HTML szedł typem application/x-dwb-comment-fragment, a ten typ może ustawić dowolna
// strona (Chromium) — wklejenie wstawiało jej surowy HTML do dokumentu (audyt bezpieczeństwa 6.11).
const dwbCommentFrags = new Map();
const activeDocTab = () => dwbOpenDocs.list().find((d) => d.active)?.id;
// Ostatnie Kopiuj/Wytnij w dokumencie: przycisk „Wklej” i zwykłe kopiowanie w Czytaniu znają tylko tekst i HTML, bez naszych kluczy
const clipLetters = (s) => String(s || "").replace(/\s+/g, "");
/** @type {{ doc: number, tab?: string, text: string }} */
let dwbCopied = { doc: -1, text: "" };
for (const type of ["copy", "cut"]) docCanvasEl?.addEventListener(type, () => { dwbCopied = { doc: dwbDocSerial, tab: activeDocTab(), text: clipLetters(window.getSelection()) }; }, true);
// Numery komentarzy i przypisów znaczą coś tylko w swoim dokumencie. Po powrocie na jego kartę (tab) wklejka z nimi przechodzi, gdy
// jej komentarze dalej są w tekście (wycięte zniknęły z pliku), a przypisy czekają odłożone (dwbGoneNotes).
const clipFromHere = (rec) => rec.doc === dwbDocSerial || (!!rec.tab && rec.tab === activeDocTab());
const clipFits = (rec) => rec.doc === dwbDocSerial || (clipFromHere(rec) && rec.marks.every((key) => (key.startsWith("comment:")
  ? !!docCanvasEl.querySelector(`[data-cm-kind="ref"][data-cm-id="${CSS.escape(key.slice(8))}"]`) : dwbGoneNotes.has(key))));
function rememberCommentFragment(html, marks) {
  const id = `cf-${crypto.getRandomValues(new Uint32Array(4)).join("-")}`;
  dwbCommentFrags.set(id, { html, marks, doc: dwbDocSerial, tab: activeDocTab() });
  while (dwbCommentFrags.size > 20) dwbCommentFrags.delete(dwbCommentFrags.keys().next().value);
  return id;
}
let dwbDocSerial = 0; // numer dokumentu w aplikacji; po czekaniu sprawdza go docMoved (core.js)

// Własny fragment ze schowka po Wytnij: markerom komentarza odpowiada XML w docIslandXml,
// więc można je bezpiecznie przenieść wyłącznie wewnątrz tego samego otwartego dokumentu.
// Nie używamy go dla zwykłego HTML-a z systemowego schowka — zewnętrzna treść nadal przechodzi
// przez sanitizację w paste-rich.js.
// opts.own — kawałek tekstu z naszego schowka (bez znacznika akapitu): fragmenty niosą własne
// formatowanie, więc wstawiamy je na poziomie akapitu (rozcięty fragment w miejscu kursora) —
// pogrubienie miejsca wklejenia nie „zarazi” wklejonego tekstu (Word: formatowanie źródła).
function insertInternalCommentFragment(html, opts = {}) {
  const sel = window.getSelection();
  if (!sel?.rangeCount) return false;
  const template = document.createElement("template");
  template.innerHTML = html;
  template.content.querySelectorAll("br[data-dwb-ph], .dwb-page-break, .dwb-page-frame, .dwb-page-gap, .dwb-page-gap-spacer, .dwb-page-gap-band, .dwb-anchor-slot, .dwb-anchor-wrap, .dwb-wrap-hole, .dwb-anchor-abs").forEach((x) => x.remove());
  template.content.querySelectorAll("[data-dwb-wrap-split]").forEach((x) => x.removeAttribute("data-dwb-wrap-split"));
  template.content.querySelectorAll("[id]").forEach((x) => x.removeAttribute("id"));
  const marks = [...template.content.querySelectorAll("[data-cm]")];
  // XML znacznika z fragmentu (doc-selection.js fragmentHtml); stary klucz tylko awaryjnie
  const xmlOf = (mark) => mark.dataset.cmXml || docIslandXml.get(mark.dataset.cm);
  if ((!marks.length && !opts.own) || marks.some((mark) => !xmlOf(mark))) return false;
  return asUndoStep("undoOpPaste", () => placeInternalFragment(sel, template, marks, xmlOf, opts));
}
function placeInternalFragment(sel, template, marks, xmlOf, opts) {
  if (opts.own) {
    const p = docCaretParagraph(sel.anchorNode?.nodeType === 1 ? sel.anchorNode : sel.anchorNode?.parentElement);
    const r = sel.getRangeAt(0);
    r.deleteContents();
    if (p) {
      // inteligentne wklejanie (Word): całe słowa wklejone tuż przy słowie dostają spację
      const [left, right] = textAroundCaret(p, r);
      // Spacja należy do tekstu MIEJSCA wklejenia (jak w Wordzie: przy czerwonym pogrubionym zdaniu
      // spacja jest czerwona pogrubiona), nie do wklejonego fragmentu.
      const pasted = template.content.textContent.replace(/\uFEFF/g, "");
      const near = (dir) => {
        const w = document.createTreeWalker(p, NodeFilter.SHOW_TEXT);
        let best = null;
        for (let n = w.nextNode(); n; n = w.nextNode()) {
          if (!n.data.replace(/\uFEFF/g, "") || n.parentElement?.closest('[contenteditable="false"]')) continue;
          if (n === r.startContainer) { best = n; if (dir > 0) break; continue; } // kursor w tym węźle
          const pos = r.comparePoint(n, dir < 0 ? n.length : 0);
          if (dir < 0 && pos <= 0) best = n;
          if (dir > 0 && pos >= 0) { best = n; break; }
        }
        return best;
      };
      // Word: schowek to „całe słowa” tylko z granicą słowa po OBU stronach („Ala” skopiowane
      // z „Alakota” wkleja się bez spacji)
      const smart = smartCutPasteOn("copy") && opts.sb && opts.eb;
      if (smart && opts.sb && (SMART_WORD.test(left) || SMART_CLOSE.test(left)) && SMART_WORD.test(pasted.charAt(0))) {
        const t = near(-1);
        if (t && t === r.startContainer) { t.insertData(r.startOffset, " "); r.setStart(t, r.startOffset + 1); r.collapse(true); }
        else if (t) t.appendData(" ");
      }
      if (smart && opts.eb && SMART_WORD.test(right) && SMART_WORD.test(pasted.slice(-1))) {
        const t = near(1);
        if (t && t === r.startContainer) t.insertData(r.startOffset, " ");
        else if (t) t.insertData(0, " ");
      }
    }
    if (p && p.contains(r.startContainer)) {
      const at = splitToParagraphLevel(p, r.startContainer, r.startOffset);
      const q = document.createRange();
      q.setStart(at.node, at.offset);
      q.collapse(true);
      sel.removeAllRanges();
      sel.addRange(q);
    }
  }
  marks.forEach((mark) => {
    const key = `paste${++pastedIslandSeq}`;
    docIslandXml.set(key, xmlOf(mark));
    mark.dataset.cm = key;
    delete mark.dataset.cmXml;
    mark.contentEditable = "false";
    if (mark.dataset.cmKind === "math") mark.classList.add("dwb-math-island");
    else if (mark.dataset.cmKind === "xref") mark.classList.add("doc-xref");
    else mark.className = "cm-mark";
    if (mark.dataset.cmKind === "ref") dwbClipComments.delete(mark.dataset.cmId);
  });
  const range = sel.getRangeAt(0);
  range.deleteContents();
  const last = template.content.lastChild;
  const notes = marks.flatMap((m) => [...(docIslandXml.get(m.dataset.cm) || "").matchAll(/<w:(footnote|endnote)Reference\b[^>]*\bw:id="(\d+)"/g)].map((x) => `${x[1]}:${x[2]}`));
  const objects = marks.some((m) => /<w:(footnote|endnote)Reference\b|<w:drawing\b|<w:pict\b|<m:oMath/.test(docIslandXml.get(m.dataset.cm) || ""));
  range.insertNode(template.content);
  renumberCopiedComments(marks);
  notes.forEach((key) => dwbClipNotes.delete(key));
  // przypis / obraz we wklejce: plik nadaje kopii nowy numer (dedupeNoteRefsInZip, dedupeDocPrIds) —
  // przerysowanie, żeby numer przypisu i treść na dole strony zgadzały się z plikiem od razu
  if (objects) queueMicrotask(() => refreshAfterObjectPaste());
  if (last) {
    range.setStartAfter(last);
    range.collapse(true);
    sel.removeAllRanges();
    sel.addRange(range);
  }
  return true;
}

const SMART_WORD = /[\p{L}\p{N}]/u;
// Znak tuż przed i tuż za kursorem w akapicie (bez pomocników kursora).
function textAroundCaret(p, r) {
  const a = document.createRange();
  a.selectNodeContents(p);
  a.setEnd(r.startContainer, r.startOffset);
  const b = document.createRange();
  b.selectNodeContents(p);
  b.setStart(r.endContainer, r.endOffset);
  return [a.toString().replace(/\uFEFF/g, "").slice(-1), b.toString().replace(/\uFEFF/g, "").charAt(0)];
}

// ── inteligentne wycinanie i wklejanie (Word: Preferencje → Edycja → „Use smart cut and paste”) ──
// Reguły zaobserwowane w Wordzie 16 (2026-10-17, AppleScript + prawdziwa mysz/klawiatura):
//  • Wytnij / Usuń zaznaczone CAŁE słowo (zaczyna się i kończy literą/cyfrą, jest w nim litera —
//    samo „5” Word zostawia): „Ala ma kota.” − „ma” → „Ala kota.” (spacja z dwóch zostaje jedna),
//    „Ala ma kota.” − „kota” → „Ala ma.” (bez spacji przed . , ; : ! ? ) itp.), na początku akapitu
//    znika spacja za słowem; na końcu akapitu spacja przed słowem ZOSTAJE (tak robi Word).
//  • Wklej całe słowa (zwykły tekst z innego programu albo całe słowa skopiowane tutaj): spacja
//    przed, gdy przed kursorem litera/cyfra albo . , ; : ! ? ) ; spacja za, gdy za kursorem
//    litera/cyfra; spacja na brzegu wklejki przy spacji w tekście — bez podwójnej.
//  • Dwuklik zaznacza słowo razem ze spacją za nim („ma ”; przed kropką samo „kota”).
// Wyłącznik: Narzędzia edycji → „Inteligentne wycinanie i wklejanie” (localStorage).
const SMART_CUT_KEY = "dwb-smart-cut-v1";
const SMART_SPACE = /[ \u00A0]/;
const SMART_CLOSE = /[.,;:!?)\]}…»”]/; // znak, przed którym nie zostaje spacja / po którym wklejka dostaje spację
// part: "copy" — spacja przy wklejaniu z własnego schowka (było przed wyłącznikiem, testy na niej
// stoją); reszta pod automatem testowym (navigator.webdriver) domyślnie WYŁ., jak autokorekta —
// pozostałe testy wycinają i wklejają dosłowny tekst. test smart-paste włącza ją przez localStorage.
function smartCutPasteOn(part) {
  try {
    const v = localStorage.getItem(SMART_CUT_KEY);
    if (v != null) return v === "1";
  } catch (_) { /* bez pamięci — domyślnie */ }
  return part === "copy" || !navigator.webdriver;
}

// wyłącznik w Narzędziach edycji (index.html #smartCutPaste)
document.addEventListener("DOMContentLoaded", () => {
  const box = /** @type {HTMLInputElement | null} */ (document.getElementById("smartCutPaste"));
  if (!box) return;
  box.checked = smartCutPasteOn("cut");
  box.addEventListener("change", () => {
    try { localStorage.setItem(SMART_CUT_KEY, box.checked ? "1" : "0"); } catch (_) { /* bez pamięci */ }
  });
});

// Najbliższy widoczny znak przed (dir < 0) / za (dir > 0) miejscem w akapicie: { node, offset, ch }.
// Pomocniki kursora (U+FEFF) pomijane; tekst wysp (odnośnik przypisu, pole) = „obiekt”, nie spacja.
function smartCharNear(p, node, offset, dir) {
  const at = document.createRange();
  try { at.setStart(node, offset); } catch (_) { return null; }
  at.collapse(true);
  const w = document.createTreeWalker(p, NodeFilter.SHOW_TEXT);
  let best = null;
  for (let n = w.nextNode(); n; n = w.nextNode()) {
    const island = !!n.parentElement?.closest('[contenteditable="false"]');
    let from = 0;
    let to = n.length;
    if (n === node) { if (dir < 0) to = offset; else from = offset; }
    else {
      const pos = at.comparePoint(n, 0); // -1: węzeł zaczyna się przed miejscem, 0/1: w nim / za nim
      if (dir < 0 && pos >= 0) break;
      if (dir > 0 && pos < 0) continue;
    }
    if (dir < 0) {
      for (let i = to - 1; i >= from; i--) if (n.data[i] !== "\uFEFF") { best = { node: n, offset: i, ch: island ? "\uFFFC" : n.data[i] }; break; }
    } else {
      for (let i = from; i < to; i++) if (n.data[i] !== "\uFEFF") return { node: n, offset: i, ch: island ? "\uFFFC" : n.data[i] };
    }
  }
  return dir < 0 ? best : null;
}

// Zakres do usunięcia przy Wytnij / Delete zaznaczonego słowa — zaznaczenie poszerzone o jedną
// spację (Word) albo null, gdy nic do poprawienia.
function smartCutRange(range) {
  if (!range || range.collapsed || readOnlyMode || !smartCutPasteOn("cut")) return null;
  const startEl = range.startContainer.nodeType === 1 ? range.startContainer : range.startContainer.parentElement;
  const p = startEl?.closest?.(".docx-editable-p");
  if (!p || !p.contains(range.endContainer)) return null;
  const text = range.toString().replace(/\uFEFF/g, "");
  if (!SMART_WORD.test(text.charAt(0)) || !SMART_WORD.test(text.slice(-1)) || !/\p{L}/u.test(text)) return null;
  const before = smartCharNear(p, range.startContainer, range.startOffset, -1);
  const after = smartCharNear(p, range.endContainer, range.endOffset, 1);
  if ((before && SMART_WORD.test(before.ch)) || (after && SMART_WORD.test(after.ch))) return null; // kawałek słowa
  const wider = range.cloneRange();
  if (after && SMART_SPACE.test(after.ch) && (!before || SMART_SPACE.test(before.ch))) wider.setEnd(after.node, after.offset + 1);
  else if (before && SMART_SPACE.test(before.ch) && after && SMART_CLOSE.test(after.ch)) wider.setStart(before.node, before.offset);
  else return null;
  return wider;
}

// Wklejany jeden wiersz przy słowach: { text, lead, trail, cutStart, cutEnd } — lead/trail = spacja
// do dołożenia (w formacie MIEJSCA wklejenia); cutStart/cutEnd = spacje zdjęte z brzegu wklejki,
// które dałyby podwójną spację. left/right — znak tuż przed i tuż za miejscem (textAroundCaret).
function smartPasteEdges(left, right, text) {
  const out = { text, lead: "", trail: "", cutStart: 0, cutEnd: 0 };
  if (!text || /\n/.test(text) || !smartCutPasteOn("paste")) return out;
  let s = text;
  if (left && SMART_SPACE.test(left)) { const t = s.replace(/^[ \u00A0]+/, ""); out.cutStart = s.length - t.length; s = t; }
  if (right && SMART_SPACE.test(right)) { const t = s.replace(/[ \u00A0]+$/, ""); out.cutEnd = s.length - t.length; s = t; }
  if (!s) return { text, lead: "", trail: "", cutStart: 0, cutEnd: 0 };
  out.text = s;
  if (left && (SMART_WORD.test(left) || SMART_CLOSE.test(left)) && SMART_WORD.test(s.charAt(0))) out.lead = " ";
  if (right && SMART_WORD.test(right) && SMART_WORD.test(s.slice(-1))) out.trail = " ";
  return out;
}

// Dwuklik w słowo: zaznaczenie obejmuje też spacje za nim (Word „When selecting, automatically
// select entire word”) — wtedy Wytnij/Delete zabiera słowo ze spacją, bez podwójnej spacji.
function onSmartWordDblClick(e) {
  if (readOnlyMode || e.detail !== 2 || !smartCutPasteOn("select")) return;
  const sel = window.getSelection();
  if (!sel?.rangeCount || sel.isCollapsed) return;
  const r = sel.getRangeAt(0);
  const p = docCaretParagraph(r.startContainer.nodeType === 1 ? r.startContainer : r.startContainer.parentElement);
  if (!p || !p.contains(r.endContainer)) return;
  const text = r.toString().replace(/\uFEFF/g, "");
  if (!text || /\s/.test(text) || !/\p{L}|\p{N}/u.test(text)) return; // Chrome w Windows sam dokleja spację
  let end = null;
  for (let c = smartCharNear(p, r.endContainer, r.endOffset, 1); c && SMART_SPACE.test(c.ch); c = smartCharNear(p, c.node, c.offset + 1, 1)) end = c;
  if (!end) return;
  sel.setBaseAndExtent(r.startContainer, r.startOffset, end.node, end.offset + 1);
}

async function refreshAfterObjectPaste() {
  const p = typeof restoreDocCaret === "function" ? restoreDocCaret() : null;
  const caret = p ? { paraIndex: resolveParaIndex(p), offset: getCaretOffset(p) } : null;
  const serial = dwbDocSerial;
  await mergeInlineEditsIntoBytes();
  if (docMoved(serial, false)) return;
  if (caret) pendingInlineCursor = caret;
  await reloadFromBytes(originalFileBytes);
}

// Pozycja (node, offset) w akapicie p przeniesiona na poziom dzieci p: elementy po drodze
// (fragment ze stylem, link) rozcięte na dwa w tym miejscu.
function splitToParagraphLevel(p, node, offset) {
  while (node !== p && p.contains(node)) {
    const parent = node.parentNode;
    if (node.nodeType === 3) {
      if (offset <= 0) { offset = [...parent.childNodes].indexOf(node); }
      else if (offset >= node.length) { offset = [...parent.childNodes].indexOf(node) + 1; }
      else { node.splitText(offset); offset = [...parent.childNodes].indexOf(node) + 1; }
      node = parent;
      continue;
    }
    if (node.matches?.('[contenteditable="false"]')) { offset = [...parent.childNodes].indexOf(node) + 1; node = parent; continue; }
    const idx = [...parent.childNodes].indexOf(node);
    if (offset <= 0) { offset = idx; node = parent; continue; }
    if (offset >= node.childNodes.length) { offset = idx + 1; node = parent; continue; }
    const tail = node.cloneNode(false);
    while (node.childNodes.length > offset) tail.appendChild(node.childNodes[offset]);
    parent.insertBefore(tail, node.nextSibling);
    offset = idx + 1;
    node = parent;
  }
  return { node, offset };
}

// Wklejenie akapitów z naszego schowka (jak „Zachowaj formatowanie źródła” w Wordzie, sprawdzone
// w Wordzie 2026-10-12): tekst przed kursorem + 1. wklejony akapit → akapit z formatowaniem
// wklejonego (np. punkt listy); kolejne akapity — każdy swoje; ostatni kawałek bez znacznika
// akapitu + tekst za kursorem → akapit z formatowaniem miejsca wklejenia. Jeden krok Cofnij.
function pasteClipParagraphs(p, clip) {
  const sel = window.getSelection();
  if (!sel?.rangeCount) return;
  const caret = sel.getRangeAt(0);
  const part = (fromStart) => {
    const r = document.createRange();
    r.selectNodeContents(p);
    if (fromStart) r.setEnd(caret.startContainer, caret.startOffset); else r.setStart(caret.startContainer, caret.startOffset);
    const tmp = document.createElement("p");
    tmp.appendChild(r.cloneContents());
    return extractRunsFromPreviewParagraph(tmp);
  };
  const beforeRuns = part(true);
  const afterRuns = part(false);
  const index = resolveParaIndex(p);
  if (index < 0) return;
  const serial = dwbDocSerial;
  (async () => {
    const pPrs = await clip.pPrs;
    if (docMoved(serial)) return;
    const paras = clip.paras.map((q, i) => ({ runs: q.runs.map((r) => ({ ...r })), mark: q.mark, pPr: pPrs[i] || "" }));
    // inteligentne wklejanie (Word): całe słowa przy słowie — spacja na styku
    // (spacja w tekście miejsca wklejenia — jego formatowanie, jak w Wordzie)
    const plain = (runs) => previewRunsToPlainText(runs);
    const textRun = (runs, fromEnd) => (fromEnd ? [...runs].reverse() : runs).find((r) => !r.island && !r.break && r.text);
    const pastedText = plain(paras.flatMap((q) => q.runs));
    const beforeRun = textRun(beforeRuns, true);
    const smart = smartCutPasteOn("copy") && clip.sb && clip.eb; // całe słowa — granica po obu stronach
    const leftCh = plain(beforeRuns).slice(-1);
    if (smart && clip.sb && beforeRun && (SMART_WORD.test(leftCh) || SMART_CLOSE.test(leftCh)) && SMART_WORD.test(pastedText.charAt(0))) beforeRun.text += " ";
    const tail = paras[paras.length - 1];
    const afterRun = textRun(afterRuns, false);
    if (smart && !tail.mark && clip.eb && afterRun && SMART_WORD.test(plain(afterRuns).charAt(0)) && SMART_WORD.test(plain(tail.runs).slice(-1))) afterRun.text = ` ${afterRun.text}`;
    const added = paras.filter((q) => q.mark).length;
    const last = paras[paras.length - 1];
    pendingInlineCursor = { paraIndex: index + added, offset: last.mark ? 0 : previewRunsToPlainText(last.runs).length };
    paras.forEach((q) => q.runs.forEach((r) => {
      const m = r.island && /<w:commentReference\b[^>]*\bw:id="(\d+)"/.exec(r.island);
      if (m) dwbClipComments.delete(m[1]);
      for (const n of (r.island || "").matchAll(/<w:(footnote|endnote)Reference\b[^>]*\bw:id="(\d+)"/g)) dwbClipNotes.delete(`${n[1]}:${n[2]}`);
    }));
    await applyDocumentEdit({ op: "pasteParas", index, beforeRuns, afterRuns, paras });
  })().catch((err) => log(`Wklejanie: ${err.message || err}`, "error"));
}

// Wklejona KOPIA komentarza (oryginał dalej w tekście): nowy numer i własny wpis w pliku, jak
// w Wordzie — ten sam numer dwa razy to plik, którego Word nie odczyta. Numer z comments.xml
// (z osieroconymi też) i z poprzednich wklejeń; wpis dokłada op „commentClone” w kolejce.
let pastedIslandSeq = 0;
let lastClonedCommentId = -1;
function renumberCopiedComments(marks) {
  const host = docCanvasEl?.querySelector(".docx-preview-host");
  const refs = marks.filter((m) => m.dataset.cmKind === "ref");
  const dup = [...new Set(refs.map((m) => m.dataset.cmId))].filter((id) => host?.querySelectorAll(`span[data-cm-kind="ref"][data-cm-id="${CSS.escape(id)}"]`).length > 1);
  if (!dup.length || !originalFileBytes) return;
  const serial = dwbDocSerial;
  (async () => {
    const zip = await loadDocxZipCached(originalFileBytes);
    const cXml = (await zip.file("word/comments.xml")?.async("string")) || "";
    if (docMoved(serial)) return;
    let next = Math.max(lastClonedCommentId, ...[...cXml.matchAll(/<w:comment\b[^>]*\bw:id="(\d+)"/g)].map((m) => +m[1]), -1) + 1;
    const pairs = dup.map((from) => ({ from, to: String(next++) }));
    lastClonedCommentId = next - 1;
    pairs.forEach(({ from, to }) => {
      marks.filter((m) => m.dataset.cmId === from && m.isConnected).forEach((m) => {
        const xml = docIslandXml.get(m.dataset.cm) || "";
        docIslandXml.set(m.dataset.cm, xml.replace(/(<w:comment(?:RangeStart|RangeEnd|Reference)\b[^>]*\bw:id=")-?\d+(")/g, `$1${to}$2`));
        m.dataset.cmId = to;
      });
    });
    await applyInlineStructuralEdit({ op: "commentClone", pairs });
    composeUi?.paintCommentHighlights?.();
  })().catch((err) => log(`Kopia komentarza: ${err.message || err}`, "error"));
}

function insertTextAtCaret(text) {
  const sel = window.getSelection();
  if (!sel?.rangeCount) return false;
  const range = sel.getRangeAt(0);
  caretOutOfLink(range);
  range.deleteContents();
  range.insertNode(document.createTextNode(text));
  range.collapse(false);
  sel.removeAllRanges();
  sel.addRange(range);
  return true;
}

// Shift+Enter = JEDNO łamanie wiersza. execCommand("insertLineBreak") przy white-space: pre-wrap
// wstawiał na końcu akapitu (i tuż przed znacznikiem zakładki/komentarza) DWA znaki „\n” — żeby
// nowy wiersz był widoczny — i oba szły do pliku: w Wordzie pusty wiersz za dużo (test chaos).
// Tu: jeden „\n”, a gdy za nim nie ma nic widocznego — znacznik <br data-dwb-ph> tylko dla oka
// (pomijany przy zapisie: extractRunsFromPreviewParagraph, modelDomRange).
function insertLineBreakAtCaret(p) {
  const sel = window.getSelection();
  if (!sel?.rangeCount) return false;
  const range = sel.getRangeAt(0);
  if (!range.collapsed) { rangeOutOfIslands(range, p); if (!range.collapsed) range.deleteContents(); }
  caretOutOfIsland(range, p);
  let tn;
  let at;
  if (range.startContainer.nodeType === 3) {
    tn = range.startContainer;
    at = range.startOffset;
    tn.insertData(at, "\n");
  } else {
    tn = document.createTextNode("\n");
    at = 0;
    range.insertNode(tn);
  }
  const caret = document.createRange();
  caret.setStart(tn, at + 1);
  caret.collapse(true);
  const tail = document.createRange();
  tail.setStart(tn, at + 1);
  tail.setEnd(p, p.childNodes.length);
  const frag = tail.cloneContents();
  const visibleAfter = (frag.textContent || "").length > 0 || !!frag.querySelector?.("img, svg, canvas, br:not([data-dwb-ph]), .docx-tab, [data-cm-kind='obj'], [data-cm-kind='math']");
  if (!visibleAfter && !frag.querySelector?.("br[data-dwb-ph]")) {
    const ph = document.createElement("br");
    ph.dataset.dwbPh = "1";
    if (at + 1 < /** @type {Text} */ (tn).length) tn.splitText(at + 1);
    tn.parentNode.insertBefore(ph, tn.nextSibling);
  }
  sel.removeAllRanges();
  sel.addRange(caret);
  return true;
}

function focusParagraphAtOffset(paraIndex, offset, note) {
  const host = docCanvasEl?.querySelector(".docx-preview-host");
  const el = (note ? dwbNotes.paras(note) : collectPreviewParagraphElements(host))[paraIndex];
  if (!el) return;
  focusDocParagraph(el);
  const range = document.createRange();
  const sel = window.getSelection();
  let remaining = Math.max(0, offset);
  const walker = document.createTreeWalker(el, NodeFilter.SHOW_TEXT);
  let node = walker.nextNode();
  while (node) {
    const len = node.length;
    // pole formularza (nieedytowalna „wyspa”) — kursor przed albo za nim, nigdy w środku
    const island = node.parentElement?.closest('[contenteditable="false"]');
    if (island && el.contains(island) && remaining <= len) {
      if (remaining === 0) range.setStartBefore(island); else range.setStartAfter(island);
      range.collapse(true); sel?.removeAllRanges(); sel?.addRange(range); return;
    }
    // Na granicy końca linku kursor stoi ZA linkiem (jak w Wordzie: pisanie nie wydłuża linku)
    if (remaining === len && node.parentElement?.closest("a")) {
      const next = walker.nextNode();
      if (next && !next.parentElement?.closest("a")) { range.setStart(next, 0); range.collapse(true); sel?.removeAllRanges(); sel?.addRange(range); return; }
      if (next) { remaining -= len; node = next; continue; }
      walker.previousNode();
    }
    if (remaining <= len) {
      range.setStart(node, remaining);
      range.collapse(true);
      sel?.removeAllRanges();
      sel?.addRange(range);
      return;
    }
    remaining -= len;
    node = walker.nextNode();
  }
  range.selectNodeContents(el);
  range.collapse(offset <= 0);
  sel?.removeAllRanges();
  sel?.addRange(range);
}

function focusParagraphStart(paraIndex) {
  focusParagraphAtOffset(paraIndex, 0);
}

function getHeadingParaIndices() {
  const structure = documentStructure || (docCanvasEl ? analyzeDocumentDom(docCanvasEl) : null);
  if (!structure?.headings?.length) return [];
  const indices = structure.headings
    .map((h) => (Number.isFinite(h.paraIndex) ? h.paraIndex : collectPreviewParagraphElements(docCanvasEl?.querySelector(".docx-preview-host")).indexOf(h.el)))
    .filter((i) => i >= 0);
  return [...new Set(indices)].sort((a, b) => a - b);
}

function jumpToHeading(delta) {
  const headings = getHeadingParaIndices();
  if (!headings.length) return false;
  const host = docCanvasEl?.querySelector(".docx-preview-host");
  const paras = collectPreviewParagraphElements(host);
  const active = docCaretParagraph(document.activeElement);
  let current = active ? resolveParaIndex(active) : -1;
  if (current < 0) current = 0;
  let targetIdx = 0;
  if (delta > 0) {
    targetIdx = headings.find((i) => i > current) ?? headings[0];
  } else {
    const prev = headings.filter((i) => i < current);
    targetIdx = prev.length ? prev[prev.length - 1] : headings[headings.length - 1];
  }
  const el = paras[targetIdx];
  if (!el) return false;
  focusParagraphStart(targetIdx);
  el.scrollIntoView({ behavior: dwbScrollBehavior(), block: "center" });
  return true;
}

// Kursor (albo początek zaznaczenia) W ŚRODKU wyspy — pola formularza, symbolu, odnośnika
// przypisu, rysunku (contenteditable=false) — wychodzi przed nią (na samym początku jej tekstu)
// albo za nią. Strzałkami da się wejść kursorem w tekst pola; Enter rozcinał wtedy pole na dwa
// (zdublowana kontrolka, przesunięta numeracja pól i cudze pola w następnych akapitach).
// Zaznaczenie zaczynające się / kończące W wyspie (pole formularza, obraz, znacznik) — końce na
// zewnątrz, zanim zaznaczenie zostanie usunięte. Dawniej Enter / Shift+Enter na części tekstu pola
// („5/4” z „5/41 - 50”) obcinał tekst w podglądzie, a plik zostawiał całe pole (podgląd ≠ plik).
function rangeOutOfIslands(range, p) {
  const outer = (n) => {
    let isl = (n.nodeType === 1 ? n : n.parentElement)?.closest?.('[contenteditable="false"]');
    if (!isl || isl === p || !p.contains(isl)) return null;
    for (let up = isl.parentElement?.closest('[contenteditable="false"]'); up && up !== p && p.contains(up); up = up.parentElement?.closest('[contenteditable="false"]')) isl = up;
    return isl;
  };
  const a = outer(range.startContainer);
  const b = outer(range.endContainer);
  if (a) range.setStartAfter(a);
  if (b && !range.collapsed) range.setEndBefore(b);
  if (range.collapsed || range.compareBoundaryPoints(Range.START_TO_END, range) <= 0) range.collapse(true);
}

function caretOutOfIsland(range, p) {
  const n = range.startContainer;
  const el = n.nodeType === 1 ? n : n.parentElement;
  let isl = el?.closest?.('[contenteditable="false"]');
  if (!isl || isl === p || !p.contains(isl)) return false;
  // najbardziej zewnętrzna wyspa w akapicie (pole w polu, znaczek w opakowaniu)
  for (let up = isl.parentElement?.closest('[contenteditable="false"]'); up && up !== p && p.contains(up); up = up.parentElement?.closest('[contenteditable="false"]')) isl = up;
  const atStart = document.createRange();
  atStart.setStart(isl, 0);
  atStart.setEnd(range.startContainer, range.startOffset);
  if (atStart.toString().replace(/\uFEFF/g, "").length === 0) range.setStartBefore(isl);
  else range.setStartAfter(isl);
  range.collapse(true);
  const sel = window.getSelection();
  sel.removeAllRanges();
  sel.addRange(range);
  return true;
}

function splitParagraphDomAtCaret(p) {
  const sel = window.getSelection();
  if (!sel?.rangeCount) return null;
  const range = sel.getRangeAt(0);
  if (!range.collapsed) { rangeOutOfIslands(range, p); if (!range.collapsed) range.deleteContents(); }
  caretOutOfIsland(range, p);
  const tailRange = document.createRange();
  tailRange.setStart(range.startContainer, range.startOffset);
  // koniec TREŚCI akapitu. Dawniej setEndAfter(p.lastChild || p): w pustym akapicie (bez węzłów —
  // puste akapity z pliku, akapit po przerysowaniu) zakres kończył się ZA akapitem i wycinał jego
  // kopię → akapit w akapicie; podgląd miał o akapit więcej niż plik, a wpisany dalej tekst
  // był w podglądzie dwa razy (zgłoszenie 2026-10-05: Enter po wyjściu z listy na końcu dokumentu)
  tailRange.setEnd(p, p.childNodes.length);
  const tail = tailRange.extractContents();
  const newP = p.cloneNode(false);
  newP.className = p.className;
  newP.removeAttribute("data-inline-bound");
  newP.removeAttribute("data-para-index");
  newP.appendChild(tail);
  p.parentNode.insertBefore(newP, p.nextSibling);
  // podział tuż ZA łamaniem wiersza: znacznik pustej linijki odszedł z resztą akapitu — „⏎” na końcu
  // starego musi dalej mieć swoją linijkę (Word: „Tekst⏎” = dwie linijki)
  if (typeof addTrailingBreakLine === "function") addTrailingBreakLine(p);
  return newP;
}

function mergeParagraphDom(prev, curr) {
  // <br data-dwb-ph> = pusta linijka „tylko dla oka” za łamaniem wiersza NA KOŃCU akapitu. Za nią
  // dochodzi teraz treść — w środku akapitu rysowałaby drugą, nieistniejącą w pliku linijkę
  // (akapit „⏎” sklejony z „Wstęp” był o linijkę wyższy niż w Wordzie, zgłoszenie 2026-10-09).
  const tail = curr.textContent.replace(/\uFEFF/g, "") || curr.querySelector("img, svg, canvas, br:not([data-dwb-ph]), [contenteditable=false]");
  // Pusty akapit (np. linia pozioma) + akapit z treścią: wynik ma formatowanie akapitu z treścią,
  // tak samo jak w pliku (mergeParagraphInXml) — dawniej linia przeskakiwała pod doklejony akapit.
  // Oba puste — zostaje poprzedni ze swoim formatowaniem (Backspace w pustej linijce pod linią).
  const prevBare = !prev.textContent.replace(/\uFEFF/g, "") && !prev.querySelector("img, svg, canvas, [contenteditable=false]");
  if (prevBare && tail) {
    Array.from(prev.attributes).forEach((at) => prev.removeAttribute(at.name));
    Array.from(curr.attributes).forEach((at) => prev.setAttribute(at.name, at.value));
  }
  if (tail) prev.querySelectorAll("br[data-dwb-ph]").forEach((ph) => ph.remove());
  while (curr.firstChild) prev.appendChild(curr.firstChild);
  curr.remove();
}

// Kursor w miejscu sklejenia akapitów — przed pierwszym przeniesionym węzłem (join), a gdy
// doklejony akapit był pusty: na końcu poprzedniego (przed znacznikiem pustej linijki).
// Dawniej placeCaret(prev, długość tekstu prev): długość liczona jak zapis (łamanie wiersza = 1
// znak), a placeCaret liczy tylko węzły tekstu — po „pustym” akapicie z samym Shift+Enter kursor
// stawał ZA pierwszą literą, a następny Backspace ją kasował („Wstęp” → „stęp”, 2026-10-09).
function placeCaretAtJoin(prev, join) {
  focusDocParagraph(prev);
  const range = document.createRange();
  let tn = null;
  if (join?.isConnected && prev.contains(join)) {
    // pierwszy tekst doklejonego akapitu; przed nim nic, co zajmuje miejsce (np. <br> z pliku)
    const walker = document.createTreeWalker(join, NodeFilter.SHOW_TEXT | NodeFilter.SHOW_ELEMENT);
    for (let n = join; n; n = walker.nextNode()) {
      if (n.nodeType === 3) { tn = n; break; }
      if (n.matches("br, img, svg, canvas, [contenteditable=false]")) break;
    }
    if (tn) range.setStart(tn, 0);
    else range.setStartBefore(join);
  } else {
    const ph = [...prev.querySelectorAll("br[data-dwb-ph]")].pop();
    if (ph) range.setStartBefore(ph);
    else { range.selectNodeContents(prev); range.collapse(false); }
  }
  range.collapse(true);
  const sel = window.getSelection();
  sel?.removeAllRanges();
  sel?.addRange(range);
}

// Położenie kursora liczone jak zapis: tekst + łamania wiersza <br> z pliku (po 1 znaku).
// getCaretOffset (Range.toString) <br> nie widzi — Backspace tuż za łamaniem wiersza brał się za
// „początek akapitu” i sklejał z poprzednim, zamiast skasować łamanie (Word kasuje łamanie).
function getCaretModelOffset(p) {
  const sel = window.getSelection();
  const offset = getCaretOffset(p);
  if (!sel?.rangeCount || !p.contains(sel.getRangeAt(0).startContainer)) return offset;
  const pre = document.createRange();
  pre.selectNodeContents(p);
  pre.setEnd(sel.getRangeAt(0).startContainer, sel.getRangeAt(0).startOffset);
  return offset + pre.cloneContents().querySelectorAll("br:not([data-dwb-ph]), [data-cm-kind='math']").length;
}

function placeCaret(el, offset) {
  if (!el) return;
  focusDocParagraph(el);
  const sel = window.getSelection();
  const range = document.createRange();
  let remaining = Math.max(0, offset);
  const walker = document.createTreeWalker(el, NodeFilter.SHOW_TEXT);
  let node = walker.nextNode();
  while (node) {
    // wyspa (numer przypisu, pole) — kursor przed albo za nią, nigdy w środku (tam nie da się pisać)
    const island = node.parentElement?.closest('[contenteditable="false"]');
    if (island && island !== el && el.contains(island) && remaining <= node.length) {
      if (remaining === 0) range.setStartBefore(island); else range.setStartAfter(island);
      range.collapse(true);
      sel?.removeAllRanges();
      sel?.addRange(range);
      return;
    }
    if (remaining <= node.length) {
      range.setStart(node, remaining);
      range.collapse(true);
      sel?.removeAllRanges();
      sel?.addRange(range);
      return;
    }
    remaining -= node.length;
    node = walker.nextNode();
  }
  range.selectNodeContents(el);
  range.collapse(offset <= 0);
  sel?.removeAllRanges();
  sel?.addRange(range);
}

async function handleInlineEnter(p, paraIndex, e) {
  if (e.shiftKey) {
    e.preventDefault();
    insertLineBreakAtCaret(p);
    onInlineParagraphInput();
    return;
  }
  e.preventDefault();
  // Enter w PUSTYM punkcie listy kończy listę (jak w Wordzie), zamiast robić kolejny pusty punkt
  if (isListParagraph(p) && !previewRunsToPlainText(extractRunsFromPreviewParagraph(p)) && typeof composeUi !== "undefined" && composeUi.endListAt(p)) return;
  // Enter w PUSTYM akapicie „wyróżnionym” (ramka, cytat) — akapit wraca do Normalnego (wyjście
  // jak z listy); dawniej powstawał kolejny pusty w ramce i nie było jak z niej wyjść
  if (!previewRunsToPlainText(extractRunsFromPreviewParagraph(p)) && typeof composeUi !== "undefined" && composeUi.plainStyleAt?.(p)) return;
  restoreTinyParagraph(p); // Enter w akapicie 1 pt za tabelą — oba akapity w zwykłej wysokości
  // format „dla dalszego pisania” (np. pogrubienie wyłączone ⌘/Ctrl+B tuż przed Enterem) przechodzi
  // do nowego akapitu, jak w Wordzie; dawniej nowy kursor go porzucał i pisało się znów pogrubionym
  const typing = window.getSelection()?.isCollapsed ? currentTypingStyle() : null;
  // linia (sama dolna krawędź z pliku) — po podziale tylko przy części z tekstem, jak w pliku
  // (splitParagraphInXml); pusta ramka (kilka krawędzi) — nowy akapit bez niej
  const wasRule = !p.textContent.replace(/\uFEFF/g, "") && getComputedStyle(p).borderBottomStyle !== "none";
  const lineOnly = !!p.style.borderBottomStyle && p.style.borderBottomStyle !== "none" && !p.style.borderTopStyle && !p.style.borderLeftStyle && !p.style.borderRightStyle;
  const newP = splitParagraphDomAtCaret(p);
  if (!newP) return;
  if (lineOnly && newP.textContent.replace(/\uFEFF/g, "")) p.style.borderBottom = "none";
  else if (lineOnly || wasRule) newP.style.border = "none";
  prepareEditableParagraph(newP);
  // Pusty nowy akapit (Enter na końcu): WebKit nie stawia kursora w pustym <span> — pierwsza
  // wpisana litera szła na początek NASTĘPNEGO akapitu (punkt listy: numer rysuje ::before, więc
  // linijka jest, ale miejsca na kursor nie ma). Pusta linijka „dla oka” (zapis jej nie widzi).
  // Kursor tuż przed nią, w kawałku tekstu (format dalej ten sam), bez pustych węzłów tekstu —
  // wpisany tekst jest jedynym węzłem akapitu, jak przy zwykłym pisaniu.
  let phHolder = null;
  if (!newP.textContent.replace(/\uFEFF/g, "") && !newP.querySelector("br, img, svg, canvas, [contenteditable=false]")) {
    const ph = document.createElement("br");
    ph.dataset.dwbPh = "1";
    phHolder = newP.lastElementChild?.localName === "span" ? newP.lastElementChild : newP;
    const empties = [];
    const tw = document.createTreeWalker(newP, NodeFilter.SHOW_TEXT);
    for (let t = tw.nextNode(); t; t = tw.nextNode()) if (!t.data) empties.push(t);
    empties.forEach((t) => t.remove());
    phHolder.appendChild(ph);
  }
  // Kursor w nowym akapicie OD RAZU — dawniej przeskakiwał dopiero po przebudowie pliku,
  // a wszystko wpisane w tym czasie trafiało do starego akapitu.
  placeCaret(newP, 0);
  if (phHolder) {
    const r = document.createRange();
    r.setStart(phHolder, 0);
    r.collapse(true);
    window.getSelection()?.removeAllRanges();
    window.getSelection()?.addRange(r);
  }
  if (typing) setTypingStyle(typing);
  const beforeRuns = extractRunsFromPreviewParagraph(p);
  const afterRuns = extractRunsFromPreviewParagraph(newP);
  // Enter na końcu nagłówka → dalej zwykły tekst (docx-compose.js)
  const nextNormal = !previewRunsToPlainText(afterRuns) && typeof composeStripNextStyle === "function" && composeStripNextStyle(newP);
  const mark = typing && !newP.textContent.replace(/\uFEFF/g, "") ? patchParaMark(newP, typing) : null; // włączony format zostaje też po odejściu i powrocie
  pristineParas.delete(p); // w pliku ten akapit będzie już inny niż przy renderze
  mirrorBaseline(paraIndex, 1, beforeRuns, afterRuns);
  await applyInlineStructuralEdit({
    op: "splitParagraph",
    index: paraIndex,
    before: previewRunsToPlainText(beforeRuns),
    after: previewRunsToPlainText(afterRuns),
    beforeRuns,
    afterRuns,
    nextNormal,
    mark,
  });
}

// Backspace tuż za wyspą (pole formularza, znacznik — contenteditable=false): usuwa samą wyspę.
// Przeglądarka robiła to sama, a Chromium przy polu będącym całą treścią akapitu usuwał też akapit
// (podgląd o akapit krótszy niż plik; test chaos: podział strony → Backspace ×3 przy „2/11 - 20”).
function removeIslandBeforeCaret(p, sel, e) {
  const r = sel.getRangeAt(0);
  let n = r.startContainer;
  let off = r.startOffset;
  // kursor W tekście wyspy (np. po sklejeniu akapitów stoi na końcu tekstu pola) — liczy się wyspa
  let inIsl = (n.nodeType === 1 ? n : n.parentElement)?.closest?.('[contenteditable="false"]');
  if (inIsl && inIsl !== p && p.contains(inIsl)) {
    for (let up = inIsl.parentElement?.closest('[contenteditable="false"]'); up && up !== p && p.contains(up); up = up.parentElement?.closest('[contenteditable="false"]')) inIsl = up;
    const tail = document.createRange();
    tail.setStart(n, off);
    tail.setEnd(inIsl, inIsl.childNodes.length);
    if (tail.toString().replace(/\uFEFF/g, "")) return; // w środku pola — nic (pole jest całością)
    n = inIsl.parentNode;
    off = Array.prototype.indexOf.call(n.childNodes, inIsl) + 1;
  } else if (n.nodeType === 3) { if (n.data.slice(0, off).replace(/\uFEFF/g, "")) return; off = Array.prototype.indexOf.call(n.parentNode.childNodes, n); n = n.parentNode; }
  // węzeł tuż przed kursorem (przez puste teksty i domknięcia fragmentów)
  let prev = n.childNodes[off - 1] || null;
  for (let up = n; !prev && up && up !== p; up = up.parentNode) prev = up.previousSibling;
  // w głąb ostatnich dzieci fragmentów (<span style> wokół pola), pomijając puste teksty
  for (;;) {
    while (prev && prev.nodeType === 3 && !prev.data.replace(/\uFEFF/g, "")) prev = prev.previousSibling;
    if (prev?.nodeType === 1 && prev.getAttribute("contenteditable") !== "false" && prev.lastChild) { prev = prev.lastChild; continue; }
    break;
  }
  if (prev?.nodeType !== 1) return;
  const isl = prev.getAttribute("contenteditable") === "false" ? prev : prev.closest?.('[contenteditable="false"]');
  if (!isl || !p.contains(isl) || isl === p || !isl.matches(".ff-field, .dwb-math-island, .doc-xref")) return;
  e.preventDefault();
  const at = document.createRange();
  at.setStartBefore(isl);
  at.collapse(true);
  isl.remove();
  sel.removeAllRanges();
  sel.addRange(at);
  onInlineParagraphInput();
}

function removeIslandAfterCaret(p, sel, e) {
  const r = sel.getRangeAt(0);
  let n = r.startContainer;
  let off = r.startOffset;
  if (n.nodeType === 3) {
    if (n.data.slice(off).replace(/\uFEFF/g, "")) return;
    off = Array.prototype.indexOf.call(n.parentNode.childNodes, n) + 1;
    n = n.parentNode;
  }
  let next = n.childNodes[off] || null;
  for (let up = n; !next && up && up !== p; up = up.parentNode) next = up.nextSibling;
  for (;;) {
    while (next && next.nodeType === 3 && !next.data.replace(/\uFEFF/g, "")) next = next.nextSibling;
    if (next?.nodeType === 1 && next.getAttribute("contenteditable") !== "false" && next.firstChild) { next = next.firstChild; continue; }
    break;
  }
  if (next?.nodeType !== 1) return;
  const isl = next.getAttribute("contenteditable") === "false" ? next : next.closest?.('[contenteditable="false"]');
  if (!isl || !p.contains(isl) || isl === p || !isl.matches(".ff-field, .dwb-math-island, .doc-xref")) return;
  e.preventDefault();
  const at = document.createRange();
  at.setStartBefore(isl);
  at.collapse(true);
  isl.remove();
  sel.removeAllRanges();
  sel.addRange(at);
  onInlineParagraphInput();
}

async function handleInlineBackspace(p, paraIndex, e) {
  const sel = window.getSelection();
  // Zaznaczenie (np. od początku akapitu myszą) — Backspace kasuje ZAZNACZENIE, nie znak akapitu.
  // Dawniej liczył się tylko początek zaznaczenia: „kursor na początku” → sklejenie z poprzednim
  // akapitem, a zaznaczony tekst zostawał (zgłoszenie 2026-10-04; zaznaczanie od końca działało).
  if (sel?.rangeCount && !sel.isCollapsed && !e.fromDelete) return;
  // Delete na końcu poprzedniego: zawsze sklejenie z całym tym akapitem — placeCaret(p, 0) stawia
  // kursor w pierwszym węźle TEKSTU, czyli za ewentualnym łamaniem wiersza na początku akapitu
  if (!e.fromDelete && getCaretModelOffset(p) !== 0) {
    if (sel?.isCollapsed) removeIslandBeforeCaret(p, sel, e);
    return;
  }
  // Backspace na początku punktu listy najpierw zdejmuje numerację (jak w Wordzie); kolejny skleja
  if (isListParagraph(p) && sel?.isCollapsed && !e.fromDelete && typeof composeUi !== "undefined") {
    e.preventDefault();
    composeUi.endListAt(p, { keepIndent: true });
    return;
  }
  // pusty akapit „wyróżniony” (ramka, cytat) — najpierw zwykły tekst, kolejny Backspace skleja
  if (sel?.isCollapsed && !e.fromDelete && !previewRunsToPlainText(extractRunsFromPreviewParagraph(p)) && typeof composeUi !== "undefined" && composeUi.isBoxParagraph?.(p)) {
    e.preventDefault();
    composeUi.plainStyleAt(p);
    return;
  }
  // wcięty akapit — najpierw wcięcie do zera (jak w Wordzie), kolejny Backspace skleja
  if (sel?.isCollapsed && !e.fromDelete && typeof composeUi !== "undefined" && composeUi.clearIndentAt?.(p)) {
    e.preventDefault();
    return;
  }
  if (paraIndex <= 0) {
    if (!p.textContent.replace(/\uFEFF/g, "") && !p.querySelector("img, svg, canvas, br:not([data-dwb-ph]), [contenteditable='false']")) e.preventDefault(); // WebKit usuwał pusty pierwszy akapit z dokumentu i dalsze litery przepadały
    return;
  }
  e.preventDefault();
  const host = docCanvasEl?.querySelector(".docx-preview-host");
  const paras = collectPreviewParagraphElements(host);
  const prev = paras[paraIndex - 1];
  // poprzedni akapit to sam podział strony — Backspace go usuwa (jak w Wordzie)
  if (prev?.dataset.lock === "lockPageBreakOnly" && typeof dwbSel !== "undefined") {
    dwbSel.removeBreakParagraph(paraIndex - 1, p, "after");
    return;
  }
  // poprzedni akapit tylko do odczytu (pole, link, przypis…) — sklejenie przepisałoby go i zgubiło zawartość
  if (!prev || prev.dataset.lock) {
    if (prev) toast(t(prev.dataset.lock), "info");
    return;
  }
  // różne „pojemniki” w pliku (komórka tabeli, blok kontrolki, treść główna): sklejenie
  // przeniosłoby akapit z jednego do drugiego i zostawiło pusty pojemnik (Word też tu nie skleja).
  // Także PUSTY akapit pod tabelą zostaje — Word nic tu nie robi (tools/word-oracle/run-keys.js,
  // decyzja 2026-11-09; dawniej Backspace go usuwał albo zmniejszał do 1 pt — zgłoszenie 2026-10-11)
  if ((prev.dataset.box || "") !== (p.dataset.box || "")) {
    toast(t("mergeAcross"), "info");
    return;
  }
  const join = p.firstChild;
  const fields = !!(prev.querySelector(".ff-field") || p.querySelector(".ff-field"));
  mergeParagraphDom(prev, p);
  placeCaretAtJoin(prev, join);
  const mergedRuns = extractRunsFromPreviewParagraph(prev);
  pristineParas.delete(prev);
  mirrorBaseline(paraIndex - 1, 2, mergedRuns);
  const serial = dwbDocSerial;
  await applyInlineStructuralEdit({ op: "mergeParagraph", index: paraIndex, mergedRuns });
  // pola formularza w sklejanych akapitach: numeracja pól i akapitów przesuwa się — przerysowanie
  // z pliku (inaczej pole doklejonego akapitu znikało z podglądu, a w pliku zostawało; test pdf-fields)
  if (fields && !inlineStructuralPending && !docMoved(serial, false)) {
    const caret = { paraIndex: paraIndex - 1, offset: getCaretOffset(prev) };
    await mergeInlineEditsIntoBytes();
    if (docMoved(serial, false)) return;
    pendingInlineCursor = caret;
    await reloadFromBytes(originalFileBytes);
  }
}

// Pisanie (albo Enter) w zmniejszonym pustym akapicie: akapit wraca do zwykłej wysokości —
// w podglądzie od razu, w pliku w kolejce (bez przerysowania, litery się nie gubią).
function restoreTinyParagraph(p) {
  if (!p?.classList.contains("dwb-tiny-para")) return false;
  const index = resolveParaIndex(p);
  if (index < 0) return false;
  p.classList.remove("dwb-tiny-para", "dwb-tiny-active", "dwb-exact");
  ["line-height", "min-height", "margin-top", "margin-bottom"].forEach((k) => p.style.removeProperty(k));
  pristineParas.delete(p);
  applyInlineStructuralEdit({ op: "paraFormat", indices: [index], spacing: { before: null, after: null, line: null, lineRule: null } });
  return true;
}
// Tekst wpisany wprost w akapit (bez fragmentu) dziedziczy\u0142 rozmiar ZNAKU akapitu. Akapit z obrazem
// z PDF \u2192 DOCX ma znak 1 pt (\u017Ceby pod mapk\u0105 nie by\u0142o p\u00F3\u0142 wiersza zapasu) \u2014 pisanie obok mapki
// dawa\u0142o mikroskopijne literki, cho\u0107 w pliku zapisuj\u0105 si\u0119 w zwyk\u0142ym rozmiarze (fragment bez
// w:sz = styl). Rozmiar techniczny (< 3 pt) zdejmujemy: podgl\u0105d = rozmiar ze stylu, jak w pliku.
function restoreTechnicalMarkSize(p) {
  if (!p?.style.fontSize || !(parseFloat(getComputedStyle(p).fontSize) < 4)) return;
  const bare = [...p.childNodes].some((n) => n.nodeType === 3 && n.data.replace(/\uFEFF/g, "").trim());
  if (!bare) return;
  p.style.removeProperty("font-size");
  p.style.removeProperty("--dwb-p-size");
}
docCanvasEl?.addEventListener("input", (e) => {
  if (readOnlyMode) return;
  const p = docCaretParagraph(e.target);
  if (p?.classList.contains("dwb-tiny-para") && p.textContent.replace(/\uFEFF/g, "")) restoreTinyParagraph(p);
  restoreTechnicalMarkSize(p);
});
// Akapit 1 pt jest za niski, żeby trafić w niego kliknięciem — klik pod tabelą (do ~1,5 cm
// niżej, w szerokości akapitu) stawia w nim kursor, jak w Wordzie.
docCanvasEl?.addEventListener("click", (e) => {
  if (readOnlyMode || e.button !== 0 || e.shiftKey || !window.getSelection()?.isCollapsed) return;
  if (/** @type {Element} */ (e.target).closest?.(".docx-editable-p:not(.dwb-tiny-para), td, th, img, a")) return;
  const hit = [...docCanvasEl.querySelectorAll(".docx-edit-root p.dwb-tiny-para")].find((p) => {
    const r = p.getBoundingClientRect();
    return e.clientY >= r.top - 4 && e.clientY <= r.bottom + 56 && e.clientX >= r.left - 8 && e.clientX <= r.right + 8;
  });
  if (hit) placeCaret(hit, 0);
});
// kreska kursora przy akapicie 1 pt (CSS .dwb-tiny-active)
document.addEventListener("selectionchange", () => {
  const sel = window.getSelection();
  const n = sel?.rangeCount && sel.isCollapsed ? sel.anchorNode : null;
  const p = /** @type {Element | null} */ (n?.nodeType === 1 ? n : n?.parentElement)?.closest?.("p.dwb-tiny-para") || null;
  docCanvasEl?.querySelectorAll("p.dwb-tiny-active").forEach((x) => { if (x !== p) x.classList.remove("dwb-tiny-active"); });
  p?.classList.add("dwb-tiny-active");
});

// Wstawienie tabulatora w akapicie: gdy akapit ma własne pozycje tabulatorów (np. prawy 16 cm
// ustawiony w Układ → Tabulatory…), wstawiamy <span class="docx-tab"> i od razu liczymy układ
// (layoutTabStops), więc tekst pisany za Tab od razu jedzie na właściwą pozycję — bez czekania
// na przerysowanie dokumentu (AUDYT-MOBILE #12).
// Odczyt tabulatorów z pliku trwa chwilę: zapis, Cofnij i przerysowanie czekają na wstawiony znak (kolejka zmian pliku).
/** @param {HTMLElement | null} p @param {number} paraIndex */
function insertTabAtCaret(p, paraIndex) {
  const done = insertTabNow(p, paraIndex), before = inlineStructuralChain;
  inlineStructuralChain = Promise.allSettled([before, done]).then(() => {});
  return done;
}
async function insertTabNow(p, paraIndex) {
  let stopsJson = p?.querySelector("span.docx-tab[data-stops]")?.dataset.stops || null;
  let dt = p?.querySelector("span.docx-tab[data-dt]")?.dataset.dt || null;
  let after = null; // koniec liter, które wyprzedziły tabulator
  if (!stopsJson && p && paraIndex >= 0 && typeof composeTabsFromBytes === "function" && originalFileBytes) {
    const place = window.getSelection()?.rangeCount ? window.getSelection().getRangeAt(0).cloneRange() : null;
    const stops = await composeTabsFromBytes(originalFileBytes, paraIndex).catch(() => []);
    if (stops.length) stopsJson = JSON.stringify(stops.map((x) => [x.pos / 20, x.leader || "none", x.align || "left"]));
    // litery wpisane w trakcie odczytu (szybkie pisanie, litery z kolejki) stoją za tabulatorem, nie przed nim
    const sel = window.getSelection();
    if (place?.startContainer.isConnected && sel?.rangeCount) {
      const typed = document.createRange();
      typed.setStart(place.startContainer, place.startOffset);
      if (sel.isCollapsed && typed.comparePoint(sel.focusNode, sel.focusOffset) > 0) typed.setEnd(sel.focusNode, sel.focusOffset);
      if (typed.toString()) { after = sel.getRangeAt(0).cloneRange(); sel.collapse(place.startContainer, place.startOffset); }
    }
  }
  const typedEnd = () => { if (after) { window.getSelection().removeAllRanges(); window.getSelection().addRange(after); } };
  if (!stopsJson || stopsJson === "[]") {
    insertTextAtCaret("\t");
    typedEnd();
    return;
  }
  const sel = window.getSelection();
  if (!sel?.rangeCount) return;
  const range = sel.getRangeAt(0);
  range.deleteContents();
  const host = p.closest(".docx-preview-host");
  if (!dt) dt = String(parseFloat(getComputedStyle(host || document.documentElement).getPropertyValue("--dwb-tab-stop")) || 36);
  const sp = document.createElement("span");
  sp.className = "docx-tab";
  sp.contentEditable = "false";
  sp.dataset.stops = stopsJson;
  sp.dataset.dt = dt;
  sp.textContent = "\u00a0";
  const next = document.createTextNode("");
  range.insertNode(next);
  range.insertNode(sp);
  range.setStart(next, 0);
  range.collapse(true);
  sel.removeAllRanges();
  sel.addRange(range);
  typedEnd();
  if (typeof layoutTabStops === "function") layoutTabStops(p);
}

async function handleInlineTab(p, paraIndex, e) {
  // w tabeli Tab / Shift+Tab chodzi po komórkach (compose-ui.js), jak w Wordzie
  if (p.closest("td, th") && typeof composeUi !== "undefined") {
    e.preventDefault();
    composeUi.tableTab(p, e.shiftKey);
    return;
  }
  if (e.shiftKey) {
    if (!isListParagraph(p)) return;
    e.preventDefault();
    applyDomListLevel({ index: paraIndex, delta: -1 });
    await applyInlineStructuralEdit({ op: "listLevel", index: paraIndex, delta: -1 });
    return;
  }
  if (isListParagraph(p)) {
    e.preventDefault();
    applyDomListLevel({ index: paraIndex, delta: 1 });
    await applyInlineStructuralEdit({ op: "listLevel", index: paraIndex, delta: 1 });
    return;
  }
  e.preventDefault();
  await insertTabAtCaret(p, paraIndex);
  onInlineParagraphInput();
}

function getListLevelFromDom(p) {
  const m = (p.className || "").match(/docx-num-\d+-(\d+)/);
  return m ? parseInt(m[1], 10) : 0;
}

function setListLevelOnDom(p, level) {
  const cls = p.className || "";
  const idMatch = cls.match(/docx-num-(\d+)-\d+/);
  if (!idMatch) return;
  const numId = idMatch[1];
  p.className = cls.replace(/docx-num-\d+-\d+/, `docx-num-${numId}-${level}`);
  if (p.classList.contains("docx-bullet-fixed")) {
    p.classList.remove("docx-bullet-l0", "docx-bullet-l1", "docx-bullet-l2");
    p.classList.add(`docx-bullet-l${level % 3}`);
  }
  // W mobilnym reflow wcięcie jest przeliczone na styl inline. Po zmianie klasy poziomu
  // odświeżamy ten pojedynczy punkt, aby Tab / „Głębiej” było widoczne bez czekania na render.
  if (typeof refreshMobileReflowIndent === "function") refreshMobileReflowIndent(p);
}

function applyDomListLevel(edit) {
  const host = docCanvasEl?.querySelector(".docx-preview-host");
  const p = collectPreviewParagraphElements(host)[edit.index];
  if (!p) return;
  const next = Math.max(0, Math.min(8, getListLevelFromDom(p) + edit.delta));
  setListLevelOnDom(p, next);
}

// ── Enter / Backspace / Tab: kolejka operacji na pliku ──────────────────────
// Podgląd i kursor zmieniają się OD RAZU (synchronicznie w keydown), a przebudowa
// pliku (buildPatchedDocx — rozpakowanie i spakowanie całego .docx) idzie w tle,
// JEDNA PO DRUGIEJ. Dwa warunki poprawności:
//  1) baza porównań (baselineParagraphRuns = „co będzie w pliku”) zmienia się w tej
//     samej chwili co podgląd (mirrorBaseline), więc akapity podglądu i bazy zawsze
//     stoją na tych samych indeksach — collectInlineParagraphEdits nie może wpisać
//     treści akapitu w sąsiedni;
//  2) operacje trafiają do pliku w kolejności wciśnięć, a indeks każdej liczony był
//     po wszystkich poprzednich — więc zgadza się z plikiem w chwili wykonania.
// Dawniej (2026-09-28, odtworzone): szybkie pisanie po Enterze → tekst w złym akapicie,
// a zapisany plik różnił się od podglądu (34 akapity na ekranie, 33 w pliku).
let inlineStructuralChain = Promise.resolve();
let inlineStructuralPending = 0;
// Każda zmiana podziału akapitów w podglądzie (mirrorBaseline) podbija licznik — scalanie i zapis
// wiedzą wtedy, że baza z ich pliku byłaby już nieaktualna (podgląd ma akapit więcej / mniej).
let inlineStructuralGen = 0;
// Kształt operacji w kolejce (który zakres akapitów podglądu zastąpił który w pliku), dopóki
// plik jej nie potwierdzi — po nieudanej operacji tym logiem cofamy indeksy podglądu do pliku.
let structuralShapeNext = null;
let structuralLog = [];
let structuralBroken = false;

function mirrorBaseline(index, removeCount, ...runsList) {
  inlineStructuralGen++;
  structuralShapeNext = { index, remove: removeCount, insert: runsList.length };
  if (!baselineParagraphRuns.length) return;
  baselineParagraphRuns.splice(index, removeCount, ...runsList);
  baselineParagraphTexts.splice(index, removeCount, ...runsList.map((r) => previewRunsToPlainText(r)));
}

function waitInlineStructuralIdle() {
  return inlineStructuralChain;
}

// Wyłączny dostęp do pliku dla scalania wpisanego tekstu, zapisu i operacji z panelu — ta sama
// kolejka co Enter/Backspace. Dawniej budowały plik OBOK kolejki: Enter wciśnięty w trakcie
// budował na starym pliku i wygrywał ten, kto skończył później (ginął podział albo tekst),
// a baza akapitów rozjeżdżała się z podglądem. Czekamy, aż w kolejce nie ma NIC (także
// dopisanego w trakcie czekania) — wtedy indeksy akapitów podglądu = indeksy w pliku, a fn
// zbiera zmiany SYNCHRONICZNIE na starcie. Enter w trakcie fn: podział widać od razu,
// a jego przebudowa pliku czeka na koniec fn (i liczy już na pliku z fn).
// UWAGA: fn nie może czekać na mergeInlineEditsIntoBytes / buildDocumentForSave /
// applyDocumentEdit (zakleszczenie) — do tego są wersje *Now.
async function withQuietFile(fn) {
  for (;;) {
    const c = inlineStructuralChain;
    await c;
    if (!inlineStructuralPending && inlineStructuralChain === c) break;
  }
  let release;
  inlineStructuralChain = new Promise((r) => { release = r; });
  if (typingHeld()) finishComposition(); // fn zbierze zmiany z ekranu: połowa składanego słowa nie może trafić i do pliku, i do kolejki
  try {
    return await fn();
  } finally {
    release();
  }
}

// Jak withQuietFile, ale czeka też, aż ekran = plik + wpisane litery: skończone Cofnij / Ponów i każde przerysowanie,
// litery trzymane w ich trakcie już w tekście. Bez tego zapis i odłożenie karty brały stary widok i nowy plik naraz.
// Nie wołać z wnętrza holdTypingWhile ani Cofnij (czekałoby na siebie).
async function withSettledDocument(fn) {
  for (;;) {
    await dwbUndo.idle();
    await waitDocReady();
    let ran = false;
    const r = await withQuietFile(async () => {
      if (typingHeld() || dwbUndo.isBusy() || inlineLocksPending || rendering) return undefined;
      ran = true;
      return fn();
    });
    if (ran) return r;
  }
}

// Baza akapitów z pliku — tylko gdy od `gen` podgląd nie zmienił podziału akapitów (Enter
// w trakcie budowy). Inaczej zostaje lustro z mirrorBaseline, a odświeży ją kolejka po sobie.
async function refreshBaselineIfUnmoved(bytes, gen) {
  const serial = dwbDocSerial;
  const [texts, runs] = await Promise.all([extractParagraphTextsFromDocx(bytes), extractParagraphRunsFromDocx(bytes)]);
  if (serial !== dwbDocSerial || gen !== inlineStructuralGen || inlineStructuralPending) return false;
  baselineParagraphTexts = texts;
  baselineParagraphRuns = runs;
  dropDeadCommentMarks(runs);
  return true;
}

// Skasowany tekst z komentarzem: plik gubi cały komentarz, a WebKit zostawia na ekranie znacznik początku (zaznaczenie
// zaczyna się za nim). Bez sprzątnięcia ekran różni się od pliku i „Zapisz” świeci się bez końca.
function dropDeadCommentMarks(runs) {
  const marks = /** @type {HTMLElement[]} */ ([...(docCanvasEl?.querySelectorAll("[data-cm-kind='start'], [data-cm-kind='end'], [data-cm-kind='ref']") || [])]);
  const alive = new Set(marks.filter((m) => m.dataset.cmKind === "ref").map((m) => m.dataset.cmId));
  const dead = marks.filter((m) => !alive.has(m.dataset.cmId));
  if (!dead.length) return;
  const inFile = JSON.stringify(runs);
  dead.forEach((m) => { if (!inFile.includes(JSON.stringify(docIslandXml.get(m.dataset.cm) || "").slice(1, -1))) m.remove(); });
}

// ── klawisze w trakcie przerysowania ─────────────────────────────────────────
// Część zmian z klawiatury idzie przez plik i przerysowanie dokumentu (Enter w pustym punkcie
// listy / w pustej ramce, autoformatowanie „1. ” → lista w autocorrect.js). Dawniej litery
// i Enter wciśnięte w tym czasie trafiały do starego widoku i znikały (szybkie „Enter Enter * …”,
// „* punkt” → „pu”; przy dużym pliku przerysowanie trwa sekundy). Teraz są trzymane i po
// przerysowaniu dopisane zwykłą drogą pisania (format miejsca, autokorekta, Enter, Backspace).
let heldTypingDone = Promise.resolve(); // spełniona, gdy trzymane znaki są już w dokumencie
/** @typedef {{ run: () => void, cancel?: () => void, text?: string, erase?: boolean, keepCaret?: boolean }} HeldAction text: litera do pokazania, gdy nie ma jej gdzie wpisać; erase: tylko kasuje; keepCaret: kursor zostaje, gdzie był; cancel: gdy dokumentu już nie ma */
/** @type {(string | HeldAction)[] | null} */
/** @type {any[] | null} */
let heldTyping = null; // null = nie trzymamy; inaczej znaki, klawisze (HELD_KEYS) i czynności w kolejności wciśnięcia
const HELD_KEYS = { Enter: "\n", Backspace: "\b", Tab: "\t", Delete: "\x7f" };
const SOFT_ENTER = "\v";
// w dokumencie albo na <body> — WebKit na czas przerysowania zdejmuje fokus z tekstu
const heldTypingTarget = (t) => t === document.body || !!docCanvasEl?.contains(t);
const typingTarget = () => document.activeElement || document.body;
function typingHeld() { return !!heldTyping; }
const HELD_ERASE = ["\b", "\x7f"];
const heldSelection = () => { const s = window.getSelection(); return s?.rangeCount && !s.isCollapsed && docCanvasEl?.contains(s.anchorNode) ? s.getRangeAt(0) : null; };
// Jedyne wejście do kolejki. Zaznaczenia ze starego widoku po przerysowaniu nie ma, więc pierwszy wpis (litera, Enter, wklejenie,
// Backspace…) pamięta jego miejsce i zadziała na nim jak przy zwykłym pisaniu, a następne już przy kursorze.
// spot: inny fragment niż zaznaczenie; null: wpis nie dotyczy zaznaczenia (Cofnij).
/** @param {(string | HeldAction)[]} entries @param {ReturnType<typeof heldSpot> | null} [spot] */
function hold([first, ...rest], spot) {
  if (!heldTyping || first === undefined) return;
  const selected = heldSelection();
  const at = spot === undefined && selected ? heldSpot(selected) : spot;
  if (selected) window.getSelection().collapseToEnd();
  heldTyping.push(at ? atHeldSpot(at, first) : first, ...rest);
}
function holdKeyEvent(e) { // true = klawisz zatrzymany do dopisania po przerysowaniu
  // ą, ł, ń… to litera z Option (Mac) albo AltGr: w chwili podmiany widoku fokus jest na <body>, „beforeinput” nie przychodzi i ginęła
  const letter = e.key.length === 1 && (e.getModifierState?.("AltGraph") || (e.altKey && !e.ctrlKey && e.key > "\x7f"));
  if (!heldTyping || e.isComposing || e.metaKey || ((e.ctrlKey || e.altKey) && !letter) || !heldTypingTarget(e.target)) return false;
  const k = e.key.length === 1 ? e.key : e.key === "Enter" && e.shiftKey ? SOFT_ENTER : HELD_KEYS[e.key];
  if (!k || (e.key === "Tab" && e.shiftKey)) return false;
  e.preventDefault();
  e.stopImmediatePropagation();
  hold([k]);
  return true;
}
window.addEventListener("keydown", holdKeyEvent, true);
// Klawiatura ekranowa, autokorekta, dyktowanie i menu przeglądarki nie wysyłają klawiszy, tylko zamiar zmiany.
window.addEventListener("beforeinput", (e) => {
  if (!heldTyping || e.isComposing || /Composition/.test(e.inputType || "") || !heldTypingTarget(e.target)) return; // składane litery: niżej
  e.preventDefault();
  e.stopImmediatePropagation();
  const type = e.inputType || "";
  const text = e.data ?? e.dataTransfer?.getData("text/plain") ?? "";
  const back = !type.endsWith("Forward");
  if (type === "insertParagraph") hold(["\n"]);
  else if (type === "insertLineBreak") hold([SOFT_ENTER]);
  else if (type === "historyUndo") dwbUndo.undo();
  else if (type === "historyRedo") dwbUndo.redo();
  else if (/^delete(Content|ByCut)/.test(type)) hold([back ? "\b" : "\x7f"]);
  else if (/^delete(Word|SoftLine|HardLine)/.test(type)) hold([{ erase: true, run: () => {
    const sel = window.getSelection();
    if (sel.isCollapsed) sel.modify("extend", back ? "backward" : "forward", type.includes("Word") ? "word" : "lineboundary");
    pressHeldKey(back ? "\b" : "\x7f");
  } }]);
  else if (type === "insertReplacementText" && text) {
    const t = e.getTargetRanges?.()[0];
    const range = document.createRange();
    if (t) { range.setStart(t.startContainer, t.startOffset); range.setEnd(t.endContainer, t.endOffset); }
    if (range.collapsed) { hold([...text]); return; }
    const run = () => { typingTarget().dispatchEvent(new InputEvent("beforeinput", { inputType: type, data: text, bubbles: true, cancelable: true })); };
    hold([{ run, erase: true, keepCaret: !heldSelection() }], heldSpot(range)); // erase: słowa już nie ma, nie ma czego poprawić
  } else if ((!type || type.startsWith("insert")) && type !== "insertFromDrop" && text) hold([...text]);
}, true);
// Wklejanie: schowek jest dostępny tylko w trakcie zdarzenia, więc jego treść czeka w kolejce razem z literami.
window.addEventListener("paste", (e) => {
  if (!heldTyping || !heldTypingTarget(e.target)) return;
  e.preventDefault();
  e.stopImmediatePropagation();
  const from = e.clipboardData, data = new DataTransfer();
  for (const type of from?.types || []) if (type !== "Files") data.setData(type, from.getData(type));
  for (const file of from?.files || []) data.items.add(file);
  const lost = () => tellLostTyping([data.getData("text/plain")]);
  const paste = () => { if (docCaretParagraph(document.activeElement)) sendClipboard("paste", data); else lost(); };
  hold([{ run: paste, cancel: lost }]);
}, true);
const sendClipboard = (type, clipboardData) => typingTarget().dispatchEvent(new ClipboardEvent(type, { clipboardData, bubbles: true, cancelable: true }));

// Miejsce fragmentu starego widoku: po przerysowaniu węzłów z `range` już nie ma.
/** @param {Range} range */
function heldSpot(range) {
  const place = (node, offset) => {
    const p = (node.nodeType === 1 ? node : node.parentElement).closest(".docx-editable-p");
    if (!p) return null;
    const r = document.createRange();
    r.setStart(p, 0);
    r.setEnd(node, offset);
    return { ...caretPlace(p), offset: r.toString().length, length: p.textContent.length };
  };
  return { from: place(range.startContainer, range.startOffset), to: place(range.endContainer, range.endOffset), text: range.toString() };
}

// Wpis wykonany na zapamiętanym fragmencie. Litery wpisane wcześniej mogły go przesunąć; gdy nie ma tam już tego samego tekstu,
// kasowania nie robimy (lepiej zostawić słowo, niż skasować inne), a litery i wklejenie wchodzą przy kursorze.
/** @param {ReturnType<typeof heldSpot>} spot @param {string | HeldAction} entry @returns {HeldAction} */
function atHeldSpot({ from, to, text }, entry) {
  const { run, erase, keepCaret, cancel } = typeof entry === "string" ? { run: () => replayHeldTyping([entry]), erase: HELD_ERASE.includes(entry), keepCaret: false, cancel: undefined } : entry;
  return { cancel, text: typeof entry === "string" ? entry : undefined, run: () => {
    const sel = window.getSelection();
    const caret = caretPlace();
    const focus = (at, shift) => { focusParagraphAtOffset(at.paraIndex, at.offset + shift, at.note); return sel.rangeCount ? sel.getRangeAt(0).cloneRange() : null; };
    const para = from && (from.note ? dwbNotes.paras(from.note) : collectPreviewParagraphElements(docCanvasEl?.querySelector(".docx-preview-host")))[from.paraIndex];
    const grown = para ? para.textContent.length - from.length : 0;
    const here = !!caret && !!from && caret.paraIndex === from.paraIndex && caret.note === from.note;
    // kursor przed fragmentem: litery dopisane przed nim odsunęły go; za nim albo w innym akapicie: stoi, gdzie stał
    for (const shift of from && to ? new Set(here && caret.offset <= from.offset + grown ? [grown, 0] : [0, grown]) : []) {
      const a = focus(from, shift), b = focus(to, shift);
      if (!a || !b) continue;
      a.setEnd(b.startContainer, b.startOffset);
      if (a.toString() !== text) continue;
      sel.removeAllRanges();
      sel.addRange(a);
      const p = docCaretParagraph(document.activeElement), before = p?.textContent.length || 0;
      run();
      if (keepCaret && caret && p) {
        const delta = p.textContent.length - before, end = to.offset + shift;
        const moved = !here || caret.offset <= from.offset + shift ? caret.offset : Math.max(caret.offset, end) + delta; // w środku słowa: na jego koniec
        focusParagraphAtOffset(caret.paraIndex, moved, caret.note);
      }
      return;
    }
    if (caret) focusParagraphAtOffset(caret.paraIndex, caret.offset, caret.note);
    if (!erase) run();
  } };
}

// ── składane litery (klawiatura Androida, znaki z akcentem, pismo chińskie) ──
// Przeglądarka wpisuje je do dokumentu sama i nie da się jej zatrzymać. Złożone w trakcie przerysowania wyjmujemy ze starego
// widoku i dokładamy do kolejki.
/** @type {{ text: string, held: boolean, spot: ReturnType<typeof heldSpot> | null } | null} */
let composition = null;
window.addEventListener("compositionstart", (e) => {
  const range = typingHeld() ? heldSelection() : null; // przeglądarka zaraz sama je skasuje w starym widoku
  composition = docCanvasEl?.contains(/** @type {Node} */ (e.target)) ? { text: "", held: typingHeld(), spot: range && heldSpot(range) } : null;
}, true);
window.addEventListener("compositionupdate", (e) => { if (composition) composition.text = e.data || ""; }, true);
window.addEventListener("compositionend", (e) => { if (composition) composition.text = e.data || ""; endComposition(); }, true);
function endComposition() {
  const word = composition;
  composition = null;
  if (!word?.held || !word.text || !heldTyping) return; // zaczęte przed trzymaniem: jest w dokumencie i trafi do pliku
  const p = docCaretParagraph(document.activeElement);
  const end = p ? getCaretOffset(p) : 0;
  const a = end >= word.text.length ? resolveTextPosition(p, end - word.text.length) : null, b = a && resolveTextPosition(p, end);
  if (b) {
    const r = document.createRange();
    r.setStart(a.node, a.offset);
    r.setEnd(b.node, b.offset);
    if (r.toString() === word.text) r.deleteContents();
  }
  hold([...word.text], word.spot);
}
// Widok zaraz się podmieni albo zmiany z ekranu idą do pliku: zaczęte słowo kończy się tu, a jego dalszy ciąg klawiatura
// zaczyna od nowa. Chromium zamyka składanie dopiero po zdjęciu fokusu; samo przestawienie zaznaczenia go nie kończy.
function finishComposition() {
  if (!composition) return;
  const sel = window.getSelection();
  const range = sel?.rangeCount ? sel.getRangeAt(0).cloneRange() : null;
  const el = /** @type {HTMLElement | null} */ (document.activeElement);
  el?.blur();
  el?.focus({ preventScroll: true });
  if (range) { sel.removeAllRanges(); sel.addRange(range); }
  if (composition) endComposition(); // przeglądarka nie powiedziała o końcu: bierzemy to, co widać
}

function waitDocReady() {
  return new Promise((resolve) => {
    const tick = () => {
      // nie po nakładce „Wczytywanie…”: ta należy też do otwieranego obok pliku i do zapisu; nie requestAnimationFrame:
      // stoi w trakcie przejścia między układami strony (withViewTransition) i w karcie w tle. Bez limitu czasu: po 5 s duży
      // plik na telefonie bywał jeszcze niegotowy i litery ginęły, a oba znaczniki zawsze schodzą (finally), także po błędzie.
      if (!inlineLocksPending && !rendering) resolve(undefined); else setTimeout(tick, 16);
    };
    tick();
  });
}
function pressHeldKey(k) {
  const key = k === SOFT_ENTER ? "Enter" : Object.keys(HELD_KEYS).find((x) => HELD_KEYS[x] === k);
  const ev = new KeyboardEvent("keydown", { key, code: key, shiftKey: k === SOFT_ENTER, bubbles: true, cancelable: true });
  if (!typingTarget().dispatchEvent(ev)) return;
  if (k === "\b") document.execCommand("delete", false);
  if (k === "\x7f") document.execCommand("forwardDelete", false);
}
function replayHeldTyping(keys) {
  const lost = [];
  keys.forEach((k) => {
    // Cofnij albo Enter z tej listy zaczęły kolejne przerysowanie: reszta czeka na nie, w tej samej kolejności
    if (heldTyping) { heldTyping.push(k); return; } // (wpis z kolejki wraca do kolejki; nowe tylko przez hold)
    if (typeof k !== "string") { k.run(); return; }
    if (!readOnlyMode && !docCaretParagraph(document.activeElement)) { lost.push(k); return; }
    if (k === SOFT_ENTER || Object.values(HELD_KEYS).includes(k)) { pressHeldKey(k); return; }
    // Chromium przy execCommand nie wysyła „beforeinput” (WebKit tak) — bez niego dopisane litery
    // nie miały kroku Cofnij ani formatu miejsca
    const ev = new InputEvent("beforeinput", { inputType: "insertText", data: k, bubbles: true, cancelable: true });
    if (typingTarget().dispatchEvent(ev)) document.execCommand("insertText", false, k);
  });
  tellLostTyping(lost);
}
// Liter nie ma gdzie dopisać (dokument zamknięty, akapit zablokowany): człowiek ma je zobaczyć, a nie stracić po cichu.
function tellLostTyping(keys) {
  const text = keys.map((k) => (typeof k === "string" ? k : k.text || "")).filter((k) => !HELD_ERASE.includes(k)).join("").trim();
  if (text) toast(t("heldTypingLost", { text: text.length > 200 ? `${text.slice(0, 200)}…` : text }), "warning");
}
// fn — operacja z przerysowaniem; paraIndex — akapit, w którym ma stać kursor przed dopisaniem
async function holdTypingWhile(fn, paraIndex) {
  if (heldTyping) return fn(); // już trzymamy (zagnieżdżone) — klawisze dopisze zewnętrzne wywołanie
  finishComposition();
  const serial = dwbDocSerial;
  const was = caretPlace();
  heldTyping = [];
  let done = () => {};
  heldTypingDone = new Promise((r) => { done = () => r(undefined); });
  try {
    const r = await fn();
    await waitDocReady();
    return r;
  } finally {
    finishComposition();
    const keys = heldTyping;
    heldTyping = null;
    try {
      if (keys.length && serial !== dwbDocSerial) { // na wierzchu jest już inny dokument: nic z tej kolejki do niego nie należy
        keys.forEach((k) => { if (typeof k !== "string") k.cancel?.(); });
        tellLostTyping(keys);
      } else if (keys.length) {
        // WebKit stawia kursor po przerysowaniu o chwilę później — bez tego pierwsza litera ginęła
        const at = docCaretParagraph(document.activeElement);
        if (paraIndex >= 0 && (!at || resolveParaIndex(at) !== paraIndex)) focusParagraphAtOffset(paraIndex, 0);
        else if (!at && was) focusParagraphAtOffset(was.paraIndex, was.offset, was.note);
        replayHeldTyping(keys);
      }
    } finally { done(); }
  }
}

function applyInlineStructuralEdit(edit) {
  const shape = structuralShapeNext; // zmiana podziału akapitów (Enter, Backspace, usunięcie) albo null
  structuralShapeNext = null;
  if (!originalFileBytes) return Promise.resolve(0);
  if (shape) structuralLog.push(shape);
  inlineStructuralPending++;
  setDirtyState(true);
  const serial = dwbDocSerial;
  // (nowy akapit przygotowuje handleInlineEnter; indeksy liczymy z kolejności w DOM)
  const job = inlineStructuralChain.then(async () => {
    try {
      if (serial !== dwbDocSerial) return 0; // czekała w kolejce, a otwarto inny plik
      // po nieudanej operacji plik jest akapit „za” podglądem — indeksy kolejnych trafiłyby obok
      if (structuralBroken) return 0;
      const { bytes, changeCount } = await buildPatchedDocx(originalFileBytes, [edit]);
      if (serial !== dwbDocSerial) return 0;
      if (changeCount) originalFileBytes = bytes;
      if (shape) {
        if (changeCount) structuralLog.splice(structuralLog.indexOf(shape), 1);
        else structuralBroken = true; // podział / scalenie nie trafiło do pliku
      }
      return changeCount;
    } catch (err) {
      log(`Enter/Backspace: ${err.message || err}`, "error");
      if (shape && serial === dwbDocSerial) structuralBroken = true;
      return 0;
    } finally {
      inlineStructuralPending--;
      if (serial !== dwbDocSerial) {
        if (shape && structuralLog.includes(shape)) structuralLog.splice(structuralLog.indexOf(shape), 1);
      } else if (!inlineStructuralPending && structuralBroken) {
        await recoverStructuralDesync();
      } else if (!inlineStructuralPending) {
        structuralLog = [];
        // kolejka pusta — baza z pliku (kontrola spójności) i odświeżona struktura.
        // Przypisujemy tylko, gdy w trakcie odczytu nie padł kolejny Enter/Backspace —
        // inaczej nadpisalibyśmy lustro bazy sprzed tej operacji.
        const snapshot = originalFileBytes;
        const [texts, runs] = await Promise.all([extractParagraphTextsFromDocx(snapshot), extractParagraphRunsFromDocx(snapshot)]);
        if (!inlineStructuralPending && originalFileBytes === snapshot) {
          baselineParagraphTexts = texts;
          baselineParagraphRuns = runs;
        }
        if (docCanvasEl && !inlineStructuralPending && serial === dwbDocSerial) {
          documentStructure = analyzeDocumentDom(docCanvasEl);
          renderStructurePanel(documentStructure);
        }
      }
    }
  });
  inlineStructuralChain = job.then(() => {}, () => {});
  return job;
}

// Operacja na podziale akapitów nie trafiła do pliku (wyjątek, nie znaleziono akapitu): podgląd ma
// inny podział niż plik. Dawniej zapis porównywał wtedy akapity po indeksach i wpisywał treść
// w sąsiedni. Odrysowanie z pliku zgubiłoby wpisany, jeszcze niescalony tekst — więc najpierw
// cofamy indeksy podglądu do pliku logiem operacji (od ostatniej): akapity spoza operacji
// trafiają 1:1, części akapitu, którego podział się nie udał, skleja się z powrotem w jeden.
// Ginie tylko sam podział/scalenie — reszta pisania zostaje. Potem rysujemy od nowa z pliku.
async function recoverStructuralDesync() {
  const shapes = structuralLog;
  structuralLog = [];
  structuralBroken = false;
  inlineStructuralGen++;
  const host = docCanvasEl?.querySelector(".docx-preview-host");
  if (!host || !originalFileBytes) return;
  const caretP = docCaretParagraph(document.activeElement);
  const caretIndex = caretP ? resolveParaIndex(caretP) : -1;
  const serial = dwbDocSerial;
  await holdTypingWhile(async () => {
    const fileRuns = await extractParagraphRunsFromDocx(originalFileBytes);
    if (serial !== dwbDocSerial) return;
    const groups = new Map(); // indeks w pliku → fragmenty z podglądu (w kolejności)
    collectPreviewParagraphElements(host).forEach((p, j) => {
      let k = j;
      for (let i = shapes.length - 1; i >= 0 && k !== null; i--) {
        const e = shapes[i];
        if (k < e.index) continue;
        if (k < e.index + e.insert) k = e.remove === 1 ? e.index : null; // scalenia nie rozdzielimy
        else k = k - e.insert + e.remove;
      }
      if (k === null || k < 0 || k >= fileRuns.length || p.dataset.lock) return;
      if (!groups.has(k)) groups.set(k, []);
      groups.get(k).push(...extractRunsFromPreviewParagraph(p));
    });
    const items = [];
    groups.forEach((runs, index) => { if (!runsEqual(runs, fileRuns[index])) items.push({ index, runs }); });
    const notes = typeof dwbNotes !== "undefined" ? dwbNotes.collectEdits() : [];
    if (items.length || notes.length) {
      const { bytes } = await buildPatchedDocx(originalFileBytes, [{ op: "paragraphBatch", items: [...items, ...notes] }]);
      if (serial !== dwbDocSerial) return;
      originalFileBytes = bytes;
    }
    log("Enter/Backspace: podział akapitów nie trafił do pliku — dokument odrysowany, wpisany tekst zachowany", "warning");
    toast(t("structuralRecovered"), "warning");
    await reloadFromBytes(originalFileBytes);
    if (serial === dwbDocSerial) setDirtyState(true);
  }, caretIndex);
}

function execInlineFormat(command) {
  if (readOnlyMode) return;
  if (!restoreDocCaret()) return; // przycisk na pasku / w panelu — wracamy do zaznaczenia w tekście
  // Bez zaznaczenia (jak w Wordzie): przełącza format DALSZEGO pisania w tym miejscu. Dawniej szło
  // przez execCommand, którego stan przeglądarki nasze wstawianie liter ignorowało — za pogrubionym
  // słowem nie dało się zacząć pisać bez pogrubienia (Ctrl/⌘+B „nic nie robiło”).
  const range = docSelectionRange({ remembered: false });
  // kursor W ŚRODKU słowa (litera przed i za nim): jak w Wordzie format dostaje całe słowo, kursor
  // zostaje w tym samym miejscu; na brzegu słowa / na spacji — format dalszego pisania (niżej)
  // (nie w trakcie składania: zmiana słowa pod klawiaturą kończy je i litery wpisują się drugi raz)
  if (range?.collapsed && range.startContainer.nodeType === 3 && command !== "strike" && !imeComposing()) {
    const tn = range.startContainer, at = range.startOffset, txt = tn.data;
    const W = /[\p{L}\p{N}_'’-]/u;
    const p = tn.parentElement?.closest(".docx-editable-p");
    if (p && at > 0 && at < txt.length && W.test(txt[at - 1]) && W.test(txt[at])) {
      let a = at, b = at;
      while (a > 0 && W.test(txt[a - 1])) a--;
      while (b < txt.length && W.test(txt[b])) b++;
      const caret = getCaretOffset(p);
      const r = document.createRange();
      r.setStart(tn, a);
      r.setEnd(tn, b);
      const sel = window.getSelection();
      sel.removeAllRanges();
      sel.addRange(r);
      document.execCommand(command, false, null);
      onInlineParagraphInput();
      placeCaret(p, caret);
      syncFormatIndicators();
      return;
    }
  }
  if (range?.collapsed && (range.startContainer.nodeType === 1 ? range.startContainer : range.startContainer.parentElement)?.closest?.(".docx-editable-p")) {
    const on = formatFlagsAt(range)[command];
    setTypingFormat({ [command]: !on }, { stepped: true });
    syncFormatIndicators();
    return;
  }
  document.execCommand(command === "strike" ? "strikeThrough" : command, false, null);
  onInlineParagraphInput();
  syncFormatIndicators();
}

// Pogrubienie/kursywa/podkreślenie tak, jak WIDAĆ (styl obliczony — też ze stylu akapitu, np.
// nagłówek): przy kursorze — znak, którego format dostanie pisanie, + format dalszego pisania;
// przy zaznaczeniu — włączone, gdy obejmuje CAŁY zaznaczony tekst (jak przyciski w Wordzie).
function decoratedEl(el, kind) {
  for (let a = el; a && !a.classList?.contains("docx-editable-p"); a = a.parentElement) {
    if (new RegExp(kind).test(getComputedStyle(a).textDecorationLine || "")) return true;
    if (a.localName === "p") break;
  }
  return false;
}
function flagsOfEl(el) {
  if (!el) return { bold: false, italic: false, underline: false, strike: false };
  const cs = getComputedStyle(el);
  const w = cs.fontWeight === "bold" ? 700 : parseInt(cs.fontWeight, 10) || 400;
  return { bold: w >= 600, italic: /italic|oblique/.test(cs.fontStyle), underline: decoratedEl(el, "underline"), strike: decoratedEl(el, "line-through") };
}
function formatFlagsAt(range) {
  if (!range) return { bold: false, italic: false, underline: false, strike: false };
  const elOf = (n) => (n?.nodeType === 1 ? n : n?.parentElement);
  if (range.collapsed) {
    const p = elOf(range.startContainer)?.closest(".docx-editable-p");
    const src = p ? caretStyleSourceNode(p, range.startContainer, range.startOffset) : range.startContainer;
    const f = flagsOfEl(elOf(src));
    const rpr = p ? paraRprOf(p) : null;
    if (rpr) ["bold", "italic", "underline", "strike"].forEach((k) => { if (rpr[k] != null) f[k] = !!rpr[k]; });
    const pending = currentTypingStyle();
    ["bold", "italic", "underline", "strike"].forEach((k) => { if (pending && pending[k] != null) f[k] = !!pending[k]; });
    return f;
  }
  const out = { bold: true, italic: true, underline: true, strike: true };
  let any = false;
  const root = range.commonAncestorContainer.nodeType === 1 ? range.commonAncestorContainer : range.commonAncestorContainer.parentElement;
  const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT);
  for (let n = walker.nextNode(); n; n = walker.nextNode()) {
    if (!range.intersectsNode(n) || !/\S/.test(n.data) || !isDocTextNode(n)) continue;
    if (n === range.endContainer && range.endOffset === 0) continue;
    if (n === range.startContainer && range.startOffset >= n.length) continue;
    any = true;
    const f = flagsOfEl(n.parentElement);
    ["bold", "italic", "underline", "strike"].forEach((k) => { if (!f[k]) out[k] = false; });
  }
  return any ? out : { bold: false, italic: false, underline: false, strike: false };
}

// Przyciski B / I / U „wciśnięte”, gdy format jest włączony (kursor, zaznaczenie, Ctrl/⌘+B).
// W karcie komentarza — stan edytora komentarza (execCommand).
function syncBiuButtons() {
  const ids = { bold: "fmtBold", italic: "fmtItalic", underline: "fmtUnderline", strike: "fmtStrike" };
  const ed = document.activeElement?.closest?.(".cf-rich");
  let flags = null;
  if (ed) {
    flags = {};
    Object.keys(ids).forEach((k) => { try { flags[k] = document.queryCommandState(k === "strike" ? "strikeThrough" : k); } catch (_) { flags[k] = false; } });
  } else if (originalFileBytes && !readOnlyMode) flags = formatFlagsAt(docSelectionRange());
  Object.entries(ids).forEach(([k, id]) => {
    const b = document.getElementById(id);
    if (!b) return;
    const on = !!flags?.[k];
    b.classList.toggle("is-on", on);
    b.setAttribute("aria-pressed", on ? "true" : "false");
  });
  // x² / x₂ — wciśnięty, gdy cały zaznaczony tekst (albo dalsze pisanie) ma ten indeks
  const va = !ed && originalFileBytes && !readOnlyMode ? vertAlignAt(docSelectionRange()) : "baseline";
  [["fmtSuper", "superscript"], ["fmtSub", "subscript"]].forEach(([id, kind]) => {
    const b = document.getElementById(id);
    if (!b) return;
    b.classList.toggle("is-on", va === kind);
    b.setAttribute("aria-pressed", va === kind ? "true" : "false");
  });
  // Wyróżnienie (wstążka Uproszczona i Klasyczna): wciśnięty, gdy kursor / zaznaczenie ma wyróżnienie
  const hlOn = !ed && originalFileBytes && !readOnlyMode && !!highlightAt(docSelectionRange());
  document.querySelectorAll('[data-rb-act="highlight"]').forEach((b) => {
    b.classList.toggle("is-on", hlOn);
    b.setAttribute("aria-pressed", hlOn ? "true" : "false");
  });
}

function highlightOfNode(n, rootEl) {
  for (let a = n?.nodeType === 1 ? n : n?.parentElement; a && a !== rootEl && !a.classList?.contains("docx-editable-p"); a = a.parentElement) {
    const st = a.getAttribute?.("style");
    if (st) {
      const h = parseSpanStyle(st).highlight;
      if (h) return h;
    }
  }
  return "";
}

function highlightAt(range) {
  if (!range) return "";
  if (range.collapsed) {
    const pending = currentTypingStyle()?.highlight;
    if (pending === "none") return "";
    if (pending) return pending;
    const p = (range.startContainer.nodeType === 1 ? range.startContainer : range.startContainer.parentElement)?.closest?.(".docx-editable-p");
    const rpr = p ? paraRprOf(p) : null;
    if (rpr?.highlight) return rpr.highlight;
    const src = p ? caretStyleSourceNode(p, range.startContainer, range.startOffset) : null;
    return src ? highlightOfNode(src, p) : "";
  }
  let hl = "";
  let any = false;
  const root = range.commonAncestorContainer.nodeType === 1 ? range.commonAncestorContainer : range.commonAncestorContainer.parentElement;
  const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT);
  for (let n = walker.nextNode(); n; n = walker.nextNode()) {
    if (!range.intersectsNode(n) || !/\S/.test(n.data) || !isDocTextNode(n)) continue;
    if (n === range.endContainer && range.endOffset === 0) continue;
    if (n === range.startContainer && range.startOffset >= n.length) continue;
    const h = highlightOfNode(n, null);
    if (!h) return "";
    any = true;
    hl = h;
  }
  if (any) return hl;
  // zaznaczenie obejmujące same puste komórki/akapity z wyróżnieniem w pPr/rPr
  const host = docPreviewHost();
  const paras = host ? collectPreviewParagraphElements(host).filter((p) => range.intersectsNode(p) && p.classList.contains("docx-editable-p")) : [];
  if (paras.length && paras.every((p) => paraRprOf(p)?.highlight)) return paraRprOf(paras[0]).highlight;
  return "";
}

function vertAlignAt(range) {
  if (!range) return "baseline";
  if (range.collapsed) {
    const pending = currentTypingStyle()?.vertAlign;
    if (pending) return pending;
    const p = (range.startContainer.nodeType === 1 ? range.startContainer : range.startContainer.parentElement)?.closest?.(".docx-editable-p");
    const src = p ? caretStyleSourceNode(p, range.startContainer, range.startOffset) : null;
    if (p && paraRprOf(p)?.vertAlign) return paraRprOf(p).vertAlign;
    return src?.nodeType === 3 ? vertAlignOfNode(src) : "baseline";
  }
  let kind = null;
  const root = range.commonAncestorContainer.nodeType === 1 ? range.commonAncestorContainer : range.commonAncestorContainer.parentElement;
  const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT);
  for (let n = walker.nextNode(); n; n = walker.nextNode()) {
    if (!range.intersectsNode(n) || !/\S/.test(n.data) || !isDocTextNode(n)) continue;
    if (n === range.endContainer && range.endOffset === 0) continue;
    if (n === range.startContainer && range.startOffset >= n.length) continue;
    const v = vertAlignOfNode(n);
    if (kind && kind !== v) return "mixed";
    kind = v;
  }
  return kind || "baseline";
}

// Format znakowy dla zaznaczenia (też przez kilka akapitów) albo — bez zaznaczenia — dla dalszego
// pisania w miejscu kursora. props: { fontSize } / { fontFamily } albo funkcja (węzeł tekstu →
// cechy) — Powiększ/Pomniejsz czcionkę zmienia każdy rozmiar w zaznaczeniu osobno, jak Word.
function applyRunFormat(props) {
  if (readOnlyMode) return false;
  restoreDocCaret(); // lista/przycisk zabrał fokus — wracamy do zaznaczenia w tekście
  const range = docSelectionRange({ remembered: false });
  if (!range) return false;
  if (range.collapsed) {
    const p = (range.startContainer.nodeType === 1 ? range.startContainer : range.startContainer.parentElement)?.closest?.(".docx-editable-p");
    if (!p) return false;
    setTypingFormat(typeof props === "function" ? props(null) : props);
    syncFormatIndicators();
    return true;
  }
  const editableText = (n) => !!n.parentElement?.closest(".docx-editable-p") && isDocTextNode(n);
  const out = applyRunPropsToRange(range, props, editableText);
  if (!out) return false;
  const sel = window.getSelection();
  sel.removeAllRanges();
  sel.addRange(out);
  onInlineParagraphInput();
  syncFormatIndicators();
  return true;
}

function applyFontSizePt(pt) {
  if (readOnlyMode) return;
  const raw = String(pt ?? "").trim();
  const n = parseFloat(raw.replace(",", "."));
  if (!(n >= 1 && n <= 1638)) {
    if (raw) toast(t("fontBad"), "info");
    syncFormatIndicators();
    return;
  } // Word: 1–1638 pt
  applyRunFormat({ fontSize: `${Math.round(n * 2) / 2}pt` });
}

function applyFontFamily(name) {
  if (readOnlyMode) return;
  const fam = String(name || "").trim().replace(/["';{}<>]/g, "");
  if (!fam) { syncFormatIndicators(); return; }
  applyRunFormat({ fontFamily: fam });
}

// Ctrl/⌘+Shift+> / < — następny / poprzedni rozmiar z listy Worda; Ctrl/⌘+] / [ — o 1 pt.
function stepFontSize(dir, byPoint) {
  const next = (pt) => {
    if (byPoint) return Math.max(1, Math.min(1638, Math.round(pt) + dir));
    if (dir > 0) return WORD_FONT_SIZES.find((s) => s > pt) || Math.min(1638, Math.ceil((pt + 1) / 10) * 10);
    return [...WORD_FONT_SIZES].reverse().find((s) => s < pt) || Math.max(1, Math.floor(pt - 1));
  };
  const fmt = currentTextFormat();
  const base = fmt?.sizePt || fmt?.sizes?.[0] || 11;
  applyRunFormat((n) => {
    const pt = n ? textFormatOfElement(n.parentElement)?.sizePt || base : base;
    return { fontSize: `${next(pt)}pt` };
  });
}

// ── indeks górny / dolny, wyczyść formatowanie, wielkość liter (Narzędzia główne w Wordzie) ──
// Wszystko na kawałkach tekstu w zaznaczeniu (też przez kilka akapitów), bez przerysowania —
// jak B / I / U. Format reszty fragmentu zostaje.

// Kawałki tekstu w zakresie: węzły rozcięte na granicach, tylko edytowalny tekst dokumentu
// (bez wysp, tabulatorów, znaków kursora).
function selectedTextPieces(range) {
  if (!range || range.collapsed) return [];
  const root = range.commonAncestorContainer.nodeType === 1 ? range.commonAncestorContainer : range.commonAncestorContainer.parentElement;
  const found = [];
  const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT);
  for (let n = walker.nextNode(); n; n = walker.nextNode()) {
    if (!range.intersectsNode(n) || !n.length) continue;
    const el = n.parentElement;
    if (!el?.closest(".docx-editable-p") || el.closest('[contenteditable="false"], .docx-tab') || !isDocTextNode(n)) continue;
    const from = n === range.startContainer ? range.startOffset : 0;
    const to = n === range.endContainer ? range.endOffset : n.length;
    if (to > from) found.push({ n, from, to });
  }
  return found.map(({ n, from, to }) => {
    let node = n;
    if (to < node.length) node.splitText(to);
    if (from > 0) node = node.splitText(from);
    return node;
  }).filter((n) => /[^\uFEFF]/.test(n.data));
}

function selectPieces(pieces) {
  if (!pieces.length) return;
  const r = document.createRange();
  r.setStart(pieces[0], 0);
  const last = pieces[pieces.length - 1];
  r.setEnd(last, last.length);
  const sel = window.getSelection();
  sel.removeAllRanges();
  sel.addRange(r);
}

// Najwyższy element formatu nad tekstem w akapicie (link, wyspa i sam akapit — granica).
function formatChainTop(node) {
  let top = null;
  for (let a = node.parentElement; a && !a.classList.contains("docx-editable-p") && a.localName !== "p"; a = a.parentElement) {
    if (a.localName === "a" || a.getAttribute("contenteditable") === "false" || a.dataset.cm || a.dataset.ff) break;
    top = a;
  }
  return top;
}

// Kawałek dostaje WŁASNĄ kopię łańcucha formatu: tekst przed nim i za nim w tym łańcuchu
// przechodzi do klonów (ten sam format). Wtedy zmiana formatu łańcucha dotyczy tylko kawałka.
function isolatePiece(node) {
  const top = formatChainTop(node);
  if (!top) return null;
  const move = (range, where) => {
    if (range.collapsed) return;
    const frag = range.extractContents();
    if (!frag.textContent.replace(/\uFEFF/g, "")) return;
    const box = top.cloneNode(false);
    box.removeAttribute("id");
    box.appendChild(frag);
    if (where === "before") top.before(box); else top.after(box);
  };
  const pre = document.createRange();
  pre.setStart(top, 0);
  pre.setEndBefore(node);
  move(pre, "before");
  const post = document.createRange();
  post.setStartAfter(node);
  post.setEnd(top, top.childNodes.length);
  move(post, "after");
  return top;
}

function vertAlignOfNode(n) {
  for (let a = n.parentElement; a && !a.classList.contains("docx-editable-p"); a = a.parentElement) {
    if (a.localName === "sup") return "superscript";
    if (a.localName === "sub") return "subscript";
    const va = a.style?.verticalAlign;
    if (va === "super") return "superscript";
    if (va === "sub") return "subscript";
    if (va === "baseline") return "baseline";
  }
  return "baseline";
}

// x² / x₂ — drugi klik w ten sam zdejmuje (jak w Wordzie); górny ↔ dolny wzajemnie się wyłączają.
function toggleVertAlign(kind) {
  if (readOnlyMode) return false;
  restoreDocCaret();
  const range = docSelectionRange({ remembered: false });
  if (!range) return false;
  if (range.collapsed) {
    const p = (range.startContainer.nodeType === 1 ? range.startContainer : range.startContainer.parentElement)?.closest?.(".docx-editable-p");
    if (!p) return false;
    setTypingFormat({ vertAlign: vertAlignAt(range) === kind ? "baseline" : kind });
    syncFormatIndicators();
    return true;
  }
  const pieces = selectedTextPieces(range);
  if (!pieces.length) return false;
  const want = pieces.every((n) => vertAlignOfNode(n) === kind) ? "baseline" : kind;
  pieces.forEach((n) => {
    const top = isolatePiece(n);
    // <sup>/<sub> z podglądu Worda → zwykły fragment (indeks niesie styl vertical-align)
    for (let a = n.parentElement; a && top && a !== top.parentElement && !a.classList.contains("docx-editable-p"); a = a.parentElement) {
      if (a.localName === "sup" || a.localName === "sub") {
        const span = document.createElement("span");
        while (a.firstChild) span.appendChild(a.firstChild);
        a.replaceWith(span);
        a = span;
      }
      a.style?.removeProperty("vertical-align");
    }
    let holder = n.parentElement;
    if (holder.localName !== "span" || holder.childNodes.length !== 1 || holder.classList.contains("docx-editable-p")) {
      holder = document.createElement("span");
      n.before(holder);
      holder.appendChild(n);
    }
    if (want !== "baseline") holder.style.verticalAlign = VERT_ALIGN_CSS[want];
    else if (!holder.getAttribute("style")) holder.removeAttribute("style");
  });
  selectPieces(pieces);
  onInlineParagraphInput();
  syncFormatIndicators();
  return true;
}

// „Wyczyść formatowanie” (gumka w Wordzie): tekst w zaznaczeniu traci format znaków (pogrubienie,
// kolor, wyróżnienie, krój, rozmiar, indeks) — zostaje sam styl akapitu. Linki zostają linkami.
// Bez zaznaczenia — cały akapit z kursorem. Jak w Wordzie 16.114 (sprawdzone 2026-10-17): KAŻDY
// akapit dotknięty zaznaczeniem — także tylko w części, np. nagłówek zaznaczony od połowy —
// wraca do stylu „Normalny” i traci bezpośrednie formatowanie akapitu (wyrównanie, wcięcia,
// odstępy, numerację listy). Dawniej tylko akapity zaznaczone w całości i tylko styl.
function clearTextFormatting() {
  if (readOnlyMode) return false;
  const p0 = restoreDocCaret();
  let range = docSelectionRange({ remembered: false });
  if (!range) return false;
  const host = docPreviewHost();
  if (range.collapsed) {
    const p = p0 || (range.startContainer.nodeType === 1 ? range.startContainer : range.startContainer.parentElement)?.closest?.(".docx-editable-p");
    if (!p) return false;
    range = document.createRange();
    range.selectNodeContents(p);
  }
  const paras = collectPreviewParagraphElements(host).filter((p) => range.intersectsNode(p) && p.classList.contains("docx-editable-p"));
  paras.forEach((p) => { delete p.dataset.dwbParaRpr; });
  const pieces = selectedTextPieces(range);
  pieces.forEach((n) => {
    const top = isolatePiece(n);
    if (top) top.replaceWith(n);
  });
  clearTypingStyle();
  selectPieces(pieces);
  onInlineParagraphInput();
  syncFormatIndicators();
  const touched = paras.filter((p) => !p.dataset.noteKey).map((p) => resolveParaIndex(p)).filter((i) => i >= 0);
  if (touched.length && typeof applyDocumentEdit === "function") {
    const caretP = docCaretParagraph(document.activeElement) || paras[0];
    const cursor = { paraIndex: resolveParaIndex(caretP), offset: getCaretOffset(caretP) };
    // tylko akapity, w których jest co czyścić (styl / cechy akapitu) — inaczej przebudowa podglądu
    // bez potrzeby (zaznaczenie zostaje na tekście, jak w Wordzie)
    const serial = dwbDocSerial;
    paragraphsWithDirectFormat(touched).then((need) => {
      if (!need.length || docMoved(serial)) return;
      pendingInlineCursor = cursor;
      applyDocumentEdit({ op: "paraFormat", indices: need, style: "normal", clearDirect: true });
    });
  }
  return true;
}

// ── Malarz formatów (pędzel w Wordzie) ─────────────────────────────────────────────────────
// Klik = format znaków z miejsca kursora (albo początku zaznaczenia) czeka na następne zaznaczenie;
// dwuklik = pędzel zostaje na wiele zaznaczeń (Esc albo ponowny klik kończy). Klik w tekst bez
// zaznaczenia maluje całe słowo. Ctrl/⌘+Shift+C / Ctrl/⌘+Shift+V — kopiuj / wklej format (Word).
// Na dotyku: zaznacz cel uchwytami i stuknij pędzel jeszcze raz.
// Przenosi to, co WIDAĆ (pogrubienie i kursywa także ze stylu nagłówka, krój, rozmiar, kolor,
// podkreślenie, wyróżnienie, indeks). Cel najpierw traci własny format (jak gumka), potem dostaje
// tylko cechy różne od jego akapitu — bez zbędnych „wyłączeń” w pliku. Format akapitu zostaje.
let painterFormat = null; // { bold, italic, underline, strike, color, highlight, vertAlign, family, sizePt }
let painterMode = 0;      // 0 = wyłączony, 1 = jeden raz, 2 = przyklejony (dwuklik)

function firstDocTextNodeIn(range) {
  if (!range) return null;
  const p = (range.startContainer.nodeType === 1 ? range.startContainer : range.startContainer.parentElement)?.closest?.(".docx-editable-p");
  if (range.collapsed) return p ? caretStyleSourceNode(p, range.startContainer, range.startOffset) : null;
  const root = range.commonAncestorContainer.nodeType === 1 ? range.commonAncestorContainer : range.commonAncestorContainer.parentElement;
  const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT);
  for (let n = walker.nextNode(); n; n = walker.nextNode()) {
    if (!range.intersectsNode(n) || !/[^﻿\s]/.test(n.data) || !isDocTextNode(n) || !n.parentElement?.closest(".docx-editable-p")) continue;
    if (n === range.startContainer && range.startOffset >= n.length) continue;
    return n;
  }
  return null;
}

// Wygląd znaków węzła tekstu: B/I/rozmiar/krój z obliczonego stylu, reszta z łańcucha fragmentu.
function painterLookOf(n) {
  const el = n?.nodeType === 3 ? n.parentElement : n;
  const p = el?.closest?.(".docx-editable-p");
  if (!el || !p) return null;
  const chain = {};
  const els = [];
  for (let a = el; a && a !== p; a = a.parentElement) els.push(a);
  for (let i = els.length - 1; i >= 0; i--) accumulateElementStyle(els[i], chain);
  const cs = getComputedStyle(el);
  /** @type {{ family?: string, sizePt?: number }} */
  const fmt = textFormatOfElement(el) || {};
  const va = n.nodeType === 3 ? vertAlignOfNode(n) : "baseline";
  return {
    bold: (parseInt(cs.fontWeight, 10) || 400) >= 600,
    italic: /italic|oblique/.test(cs.fontStyle),
    underline: !!chain.underline,
    strike: !!chain.strike,
    color: chain.color || null,
    highlight: chain.highlight || null,
    vertAlign: va && va !== "baseline" ? va : null,
    family: fmt.family || null,
    sizePt: fmt.sizePt || null,
  };
}

function copyFormatForPainter() {
  const n = firstDocTextNodeIn(docSelectionRange());
  const look = n ? painterLookOf(n) : null;
  if (!look) { toast(t("painterNoSource"), "info"); return false; }
  painterFormat = look;
  return true;
}

function setPainterMode(mode) {
  painterMode = mode;
  document.body.classList.toggle("dwb-painting", mode > 0);
  const b = document.getElementById("fmtPainterBtn");
  b?.classList.toggle("is-on", mode > 0);
  b?.setAttribute("aria-pressed", mode > 0 ? "true" : "false");
}

// Kursor w słowie bez zaznaczenia → zakres całego słowa (litery, cyfry, łącznik, apostrof).
function wordRangeAtCaret(range) {
  const c = range?.startContainer;
  if (!c || c.nodeType !== 3) return null;
  const isW = (ch) => /[\p{L}\p{N}'’-]/u.test(ch);
  let a = range.startOffset, b = range.startOffset;
  while (a > 0 && isW(c.data[a - 1])) a--;
  while (b < c.length && isW(c.data[b])) b++;
  if (a === b) return null;
  const r = document.createRange();
  r.setStart(c, a);
  r.setEnd(c, b);
  return r;
}

function paintFormat() {
  if (readOnlyMode || !painterFormat) return false;
  let range = docSelectionRange({ remembered: false });
  if (!range) return false;
  if (range.collapsed) range = wordRangeAtCaret(range);
  if (!range) return false;
  // osobny krok Cofnij — inaczej malowanie tuż po innej zmianie doklejało się do niej (krok „pisanie”)
  return asUndoStep("undoOpFormat", () => paintFormatOn(range));
}

function paintFormatOn(range) {
  const pieces = selectedTextPieces(range);
  if (!pieces.length) return false;
  pieces.forEach((n) => {
    const top = isolatePiece(n);
    if (top) top.replaceWith(n);
  });
  selectPieces(pieces);
  const src = painterFormat;
  const diff = (n) => {
    /** @type {Record<string, any>} */
    const base = painterLookOf(n) || {};
    const out = {};
    if (src.bold !== base.bold) out.bold = src.bold;
    if (src.italic !== base.italic) out.italic = src.italic;
    if (src.underline) out.underline = true;
    if (src.strike) out.strike = true;
    if (src.color) out.color = src.color;
    if (src.highlight) out.highlight = src.highlight;
    if (src.vertAlign) out.vertAlign = src.vertAlign;
    if (src.family && src.family !== base.family) out.fontFamily = src.family;
    if (src.sizePt && src.sizePt !== base.sizePt) out.fontSize = `${src.sizePt}pt`;
    return out;
  };
  const sel = window.getSelection();
  const editableText = (n) => !!n.parentElement?.closest(".docx-editable-p") && isDocTextNode(n);
  const out = applyRunPropsToRange(sel.getRangeAt(0), diff, editableText);
  if (out) { sel.removeAllRanges(); sel.addRange(out); }
  clearTypingStyle();
  onInlineParagraphInput();
  syncFormatIndicators();
  return true;
}

// Zmiany w dokumencie tylko przy fokusie w nim. WebKit edytuje zaznaczenie w contenteditable także
// wtedy, gdy fokus jest gdzie indziej (np. po Esc na obszarze przewijania) — Enter dzielił akapit
// poza obsługą Edycji (podgląd ≠ plik, test chaos). Chromium tego nie robi.
function guardDetachedEditing() {
  docCanvasEl?.addEventListener("beforeinput", (e) => {
    const a = document.activeElement;
    if (a && docCanvasEl.contains(a)) return;
    e.preventDefault();
  }, true);
}

function wireFormatPainter() {
  const btn = document.getElementById("fmtPainterBtn");
  let clickTimer = 0;
  btn?.addEventListener("mousedown", (e) => e.preventDefault()); // zaznaczenie w tekście zostaje
  btn?.addEventListener("click", (e) => {
    if (readOnlyMode) return;
    if (e.detail >= 2) { // dwuklik: pędzel przyklejony (pierwszy klik już skopiował format)
      clearTimeout(clickTimer);
      if (painterFormat) { setPainterMode(2); toast(t("painterSticky"), "info"); }
      return;
    }
    if (painterMode) {
      // dotyk: zaznaczony cel + ponowne stuknięcie pędzla = maluj
      if (docSelectionIsRange() && paintFormat() && painterMode === 2) return;
      setPainterMode(0);
      return;
    }
    if (!copyFormatForPainter()) return;
    setPainterMode(1);
    clickTimer = setTimeout(() => { if (painterMode === 1) toast(t("painterArmed"), "info"); }, 280);
  });
  // mysz / palec puszczony w dokumencie = cel gotowy (zaznaczenie albo klik w słowo)
  docCanvasEl?.addEventListener("pointerup", (e) => {
    if (!painterMode || e.button > 0) return;
    if (!docPreviewHost()?.contains(/** @type {Node} */ (e.target))) return;
    setTimeout(() => {
      if (!painterMode || !paintFormat()) return;
      if (painterMode === 1) setPainterMode(0);
    }, 0);
  });
  document.addEventListener("keydown", (e) => {
    if (painterMode && e.key === "Escape") { setPainterMode(0); return; }
    const mod = e.ctrlKey || e.metaKey;
    if (!mod || !e.shiftKey || e.altKey || (e.code !== "KeyC" && e.code !== "KeyV") || readOnlyMode) return;
    if (!docSelectionRange({ remembered: false })) return;
    if (e.code === "KeyC") {
      e.preventDefault();
      if (copyFormatForPainter()) toast(t("painterCopied"), "success");
    } else if (painterFormat) { // bez skopiowanego formatu Ctrl/⌘+Shift+V zostaje przeglądarce
      e.preventDefault();
      paintFormat();
    }
  });
}

// indeksy akapitów z bezpośrednim formatowaniem akapitu (w:pPr poza końcem sekcji i śledzeniem zmian)
async function paragraphsWithDirectFormat(indices) {
  try {
    await inlineStructuralChain;
    const doc = await getDocumentXmlDom(originalFileBytes);
    const paragraphs = collectParagraphElements(doc.documentElement, "all");
    const keep = new Set(["sectPr", "pPrChange", "pageBreakBefore"]);
    const revMark = new Set(["ins", "del", "moveFrom", "moveTo", "rPrChange"]);
    return indices.filter((i) => {
      const pPr = Array.from(paragraphs[i]?.childNodes || []).find((c) => c.localName === "pPr");
      return !!pPr && Array.from(pPr.children).some((c) => !keep.has(c.localName) && !(c.localName === "rPr" && Array.from(c.children).every((r) => revMark.has(r.localName))));
    });
  } catch (_) {
    return indices;
  }
}

// Zmiana wielkości liter zaznaczenia (Aa w Wordzie). Bez zaznaczenia — słowo przy kursorze.
// Format zostaje (zmienia się tylko tekst w tych samych fragmentach).
// Reguły z Worda 16.114 (tools/word-oracle/run-case.js, 140 przypadków, 2026-10-17):
//   • „Jak w zdaniu” / „Jak Nazwy Własne” NIE ruszają słów pisanych samymi wielkimi (USA, ŁÓDŹ,
//     A, 3D, DON'T), a „Jak w zdaniu” także słów z wielkiej litery (Kowalski; „iPhone” → „iphone”)
//     — chyba że całe zaznaczenie jest wielkimi literami (wtedy wszystko),
//   • początek słowa liczy się z tekstem PRZED zaznaczeniem: zaznaczenie od środka słowa nie
//     robi wielkiej litery w środku („białO”), granica formatowania (red|**bold**) też nie,
//   • słowo = litery, cyfry i apostrof („O'neil”, „3d”); łącznik dzieli („Biało-Czerwony”).
const CASE_MODES = ["sentence", "lower", "upper", "title", "toggle"];
const CASE_WORD_CH = /[\p{L}\p{N}'’]/u;
// before/after = tekst akapitu obok zaznaczenia (kontekst słów i zdań); zwraca tablicę wyjść znaków
function caseTransformChars(mode, chars, before, after, keepCaps, sentenceStart) {
  const loc = currentLang === "en" ? "en-US" : "pl-PL";
  const lo = (c) => c.toLocaleLowerCase(loc);
  const up = (c) => c.toLocaleUpperCase(loc);
  if (mode === "lower") return chars.map(lo);
  if (mode === "upper") return chars.map(up);
  if (mode === "toggle") return chars.map((c) => (c === up(c) ? lo(c) : up(c)));
  const full = [...before, ...chars, ...after];
  const off = [...before].length;
  // słowa bez małych liter (skrótowce) zostają, gdy w zaznaczeniu są małe litery
  const caps = new Array(full.length).fill(false);
  if (keepCaps) {
    for (let i = 0; i < full.length;) {
      if (!CASE_WORD_CH.test(full[i])) { i++; continue; }
      let j = i;
      while (j < full.length && CASE_WORD_CH.test(full[j])) j++;
      const w = full.slice(i, j).join("");
      // skrótowiec (USA) — zostaje; w „Jak w zdaniu” także słowo z wielkiej litery (Kowalski)
      if ((/\p{Lu}/u.test(w) && !/\p{Ll}/u.test(w)) || (mode === "sentence" && /^[^\p{L}]*\p{Lu}[^\p{Lu}]*$/u.test(w))) caps.fill(true, i, j);
      i = j;
    }
  }
  let atStart = sentenceStart;
  return chars.map((c, k) => {
    const g = off + k;
    const letter = /\p{L}/u.test(c);
    let out = caps[g] ? c : lo(c);
    if (mode === "title") {
      if (letter && !caps[g] && (g === 0 || !CASE_WORD_CH.test(full[g - 1]))) out = up(c);
    } else if (letter) {
      if (atStart && !caps[g]) out = up(c);
      atStart = false;
    } else if (/[.!?]/.test(c)) atStart = true;
    return out;
  });
}
function changeTextCase(mode) {
  if (readOnlyMode || !CASE_MODES.includes(mode)) return false;
  restoreDocCaret();
  let range = docSelectionRange({ remembered: false });
  if (!range) return false;
  if (range.collapsed) {
    const n = range.startContainer;
    const at = range.startOffset;
    if (n.nodeType !== 3) return false;
    const before = n.data.slice(0, at).match(/[\p{L}\p{N}'’-]*$/u)[0].length;
    const after = n.data.slice(at).match(/^[\p{L}\p{N}'’-]*/u)[0].length;
    if (!before && !after) return false;
    range = document.createRange();
    range.setStart(n, at - before);
    range.setEnd(n, at + after);
  }
  const pieces = selectedTextPieces(range);
  if (!pieces.length) return false;
  // akapity po kolei: zaznaczony tekst + tekst akapitu przed i za nim (kontekst słów i zdań)
  const groups = [];
  pieces.forEach((n) => {
    const p = n.parentElement.closest(".docx-editable-p");
    if (groups[groups.length - 1]?.p !== p) groups.push({ p, pieces: [] });
    groups[groups.length - 1].pieces.push(n);
  });
  const textAround = (p, first, last) => {
    const pre = document.createRange();
    pre.selectNodeContents(p);
    pre.setEnd(first, 0);
    const post = document.createRange();
    post.selectNodeContents(p);
    post.setStart(last, last.length);
    return [pre.toString().replace(/\uFEFF/g, ""), post.toString().replace(/\uFEFF/g, "")];
  };
  // całe zaznaczenie wielkimi literami → zmieniamy wszystko (Word), inaczej skrótowce zostają
  const keepCaps = /\p{Ll}/u.test(pieces.map((n) => n.data).join(""));
  groups.forEach((g) => {
    const [before, after] = textAround(g.p, g.pieces[0], g.pieces[g.pieces.length - 1]);
    const tagged = [];
    g.pieces.forEach((n, i) => [...n.data].forEach((c) => tagged.push([c, i])));
    const trimmed = before.trimEnd();
    const out = caseTransformChars(mode, tagged.map(([c]) => c), before, after, keepCaps, !trimmed || /[.!?]$/.test(trimmed));
    const texts = g.pieces.map(() => "");
    out.forEach((c, k) => { texts[tagged[k][1]] += c; });
    g.pieces.forEach((n, i) => { if (texts[i] !== n.data) n.data = texts[i]; });
  });
  selectPieces(pieces);
  onInlineParagraphInput();
  return true;
}

function handleFormatShortcut(e) {
  if (!(e.ctrlKey || e.metaKey) || e.altKey) return false;
  // rozmiar czcionki jak w Wordzie (e.code — niezależnie od układu klawiatury)
  if (docCaretParagraph(e.target)) {
    const grow = e.shiftKey && e.code === "Period" ? [1, false] : e.shiftKey && e.code === "Comma" ? [-1, false]
      : !e.shiftKey && e.code === "BracketRight" ? [1, true] : !e.shiftKey && e.code === "BracketLeft" ? [-1, true] : null;
    if (grow) { e.preventDefault(); stepFontSize(...grow); return true; }
    // indeks górny / dolny jak w Wordzie: Ctrl/⌘+Shift+= / Ctrl/⌘+= (e.code — klawisz „=”, też
    // na polskim układzie); bez zaznaczenia przełącza format dalszego pisania
    if (e.code === "Equal") { e.preventDefault(); toggleVertAlign(e.shiftKey ? "superscript" : "subscript"); return true; }
  }
  // wyrównanie jak w Wordzie: Ctrl/⌘+L / E / R / J (tylko z kursorem w tekście dokumentu —
  // poza nim przeglądarka zostaje przy swoich skrótach)
  const align = !e.shiftKey && { KeyL: "left", KeyE: "center", KeyR: "right", KeyJ: "both" }[e.code];
  if (align && docCaretParagraph(e.target) && typeof composeUi !== "undefined") {
    e.preventDefault();
    composeUi.applyAlign(align);
    return true;
  }
  const cmd = { b: "bold", i: "italic", u: "underline" }[e.key.toLowerCase()];
  if (!cmd || !docCaretParagraph(e.target)) return false;
  e.preventDefault();
  execInlineFormat(cmd);
  return true;
}

function syncFormatToolbar() {
  const bar = document.getElementById("formatToolbar");
  if (!bar) return;
  const editable = !readOnlyMode && !!originalFileBytes;
  bar.classList.toggle("hidden", !editable);
}

function handleInlineHeadingNav(e) {
  if (!e.ctrlKey && !e.metaKey) return false;
  if (e.key !== "Tab") return false;
  if (!docCanvasEl?.classList.contains("edit-mode")) return false;
  e.preventDefault();
  jumpToHeading(e.shiftKey ? -1 : 1);
  return true;
}

async function onDocCanvasKeydown(e) {
  if (readOnlyMode || e.isComposing) return;
  if (handleFormatShortcut(e)) return;
  if (handleInlineHeadingNav(e)) return;
  // Ctrl/⌘+A, Enter/Backspace/Delete/Tab przy zaznaczeniu kilku akapitów (doc-selection.js)
  if (typeof dwbSel !== "undefined" && dwbSel.keydown(e)) return;

  const p = docCaretParagraph(e.target);
  if (!p) return;
  if (p.dataset.noteKey) { dwbNotes.keydown(p, e); return; } // tekst przypisu (doc-notes.js)

  const paraIndex = resolveParaIndex(p);
  if (paraIndex < 0) return;

  if (e.key === "ArrowLeft" || e.key === "ArrowRight") {
    if (!e.ctrlKey && !e.metaKey && !e.altKey) {
      const sel = window.getSelection?.();
      if (sel?.rangeCount && sel.isCollapsed && p.querySelector(".dwb-wrap-hole")) {
        const dir = e.key === "ArrowLeft" ? -1 : 1;
        const hole = adjacentWrapGap(p, sel.getRangeAt(0), dir);
        if (hole?.classList?.contains("dwb-wrap-hole")) {
          const r = document.createRange();
          if (dir > 0) r.setStartAfter(hole); else r.setStartBefore(hole);
          r.collapse(true);
          sel.removeAllRanges();
          sel.addRange(r);
        }
      }
    }
    return;
  }

  if (e.key === "Enter") {
    unwrapParaWrapKeepingCaret(p);
    await handleInlineEnter(p, paraIndex, e);
    return;
  }
  if (e.key === "Backspace") {
    const sel = window.getSelection?.();
    if (sel?.rangeCount && sel.isCollapsed && adjacentWrapGap(p, sel.getRangeAt(0), -1)) {
      unwrapParaWrapKeepingCaret(p);
    }
    await handleInlineBackspace(p, paraIndex, e);
    return;
  }
  if (e.key === "Delete") {
    const sel = window.getSelection();
    if (sel?.rangeCount && sel.isCollapsed) {
      if (adjacentWrapGap(p, sel.getRangeAt(0), 1)) unwrapParaWrapKeepingCaret(p);
      removeIslandAfterCaret(p, sel, e);
    }
    return;
  }
  if (e.key === "Tab") {
    await handleInlineTab(p, paraIndex, e);
  }
}

// Akapit z wysuniętym pierwszym wierszem (wcięcie wiszące — np. spis treści): ramka akapitu
// zaczyna się tam, gdzie KOLEJNE wiersze, a pierwszy wystaje w lewo. Podświetlenie edytowanego
// akapitu, pasek i obrys wyniku szukania zaczynały się więc w środku pierwszego słowa
// („N|agłe zdarzenia”). Ramkę wydłużamy w lewo o wysunięcie (margines −x, odstęp +x) — tekst
// zostaje co do piksela na miejscu. Leniwie (pierwsze najechanie / fokus / skok), bez list.
function fixHangingBox(p) {
  if (!p || p.tagName !== "P" || p.dataset.hang) return;
  p.dataset.hang = "0";
  if (isListParagraph(p)) return; // listy mają znacznik w wysunięciu — osobny styl
  // Widok mobilny: wcięcia akapitu skalowane zmiennymi (softenReflowIndents) — przestawiamy
  // oryginały, żeby wcięcie dalej reagowało na zoom
  const ti0 = parseFloat(p.style.getPropertyValue("--dwb-ti0"));
  if (ti0 < -1) {
    const ml0 = parseFloat(p.style.getPropertyValue("--dwb-ml0")) || 0;
    const pl0 = parseFloat(p.style.getPropertyValue("--dwb-pl0")) || 0;
    p.style.setProperty("--dwb-ml0", `${ml0 + ti0}px`);
    p.style.setProperty("--dwb-pl0", `${pl0 - ti0}px`);
    p.style.setProperty("margin-left", "calc(var(--dwb-ml0) * var(--dwb-ik, 1))");
    p.style.setProperty("padding-left", "calc(var(--dwb-pl0) * var(--dwb-ik, 1))");
    p.dataset.hang = "1";
    return;
  }
  const cs = getComputedStyle(p);
  const hang = -(parseFloat(cs.textIndent) || 0);
  if (!(hang > 1)) return;
  p.style.marginLeft = `${(parseFloat(cs.marginLeft) || 0) - hang}px`;
  p.style.paddingLeft = `${(parseFloat(cs.paddingLeft) || 0) + hang}px`;
  p.dataset.hang = "1";
}
function onHangingProbe(e) {
  const p = e.target.closest?.("p") || docCaretParagraph(e.target);
  if (p && docCanvasEl.contains(p)) fixHangingBox(p);
}

function bindInlineEditKeyboard() {
  if (!docCanvasEl || inlineKeyboardBound) return;
  inlineKeyboardBound = true;
  docCanvasEl.addEventListener("keydown", onDocCanvasKeydown);
  docCanvasEl.addEventListener("paste", onDocPaste);
  docCanvasEl.addEventListener("dblclick", onSmartWordDblClick);
  // input/beforeinput przychodzą do POLA edycji (pojemnik dokumentu albo akapit przypisu) — delegacja
  docCanvasEl.addEventListener("input", (e) => { if (docCaretParagraph(e.target) || /** @type {Element | null} */ (e.target)?.classList?.contains("docx-edit-root")) onInlineParagraphInput(); });
  // Zaznaczenie skasowane, zanim przyszło „selectionchange” (wolny telefon, szybkie klawisze): format przełączony w poprzednim miejscu
  // kursora już nie obowiązuje. Klawisz 229 pomijamy: klawiatura Androida sama zaznacza kasowany znak.
  docCanvasEl.addEventListener("keydown", (e) => { if (e.keyCode !== 229) onTypingStyleSelectionChange(); }, true);
  docCanvasEl.addEventListener("beforeinput", onDeleteBeforeInput, true); // przed pozostałymi: format sprzed skasowania
  docCanvasEl.addEventListener("beforeinput", onParagraphBeforeInput);
  docCanvasEl.addEventListener("input", dropBrowserTrailingBr);
  docCanvasEl.addEventListener("input", onDeleteInput);
  docCanvasEl.addEventListener("compositionstart", onImeStart);
  docCanvasEl.addEventListener("beforeinput", onImeBeforeInput, true);
  docCanvasEl.addEventListener("beforeinput", dropEmptiedImePreviews);
  docCanvasEl.addEventListener("input", onImeInput, true); // przed pozostałymi: czytają już gotowy akapit
  docCanvasEl.addEventListener("compositionend", (e) => {
    onImeEnd();
    const sec = /** @type {Element | null} */ (/** @type {Node | null} */ (e.target)?.nodeType === 1 ? e.target : /** @type {Node | null} */ (e.target)?.parentElement)?.closest?.("section.docx");
    if (sec && typeof layoutSectionWraps === "function" && !docCanvasEl.classList.contains("doc-reflow-mode")) {
      requestAnimationFrame(() => { if (sec.isConnected) layoutSectionWraps(sec); });
    }
  });
  docCanvasEl.addEventListener("pointerover", onHangingProbe, { passive: true });
  docCanvasEl.addEventListener("focusin", onHangingProbe);
}

// Jeden akapit (nowy po Enterze) — zamiast syncInlineEditMode() na WSZYSTKICH akapitach
// (przy ~6000 akapitach to ~150 ms opóźnienia widocznego Entera, paczka F).
function prepareEditableParagraph(p) {
  if (!p) return;
  // w pojemniku dokumentu akapit dziedziczy edytowalność (bez własnego pola — inaczej zaznaczenie
  // znów kończyłoby się na nim); akapit przypisu (w nieedytowalnej liście) jest osobnym polem
  if (p.parentElement?.isContentEditable) p.removeAttribute("contenteditable");
  else p.contentEditable = "true";
  p.classList.add("docx-editable-p");
  p.classList.toggle("docx-editable-list", isListParagraph(p));
  p.spellcheck = true;
  // docx-preview rysuje <w:tab/> jako szeroki span z techniczną spacją. Bez wyspy przeglądarka
  // wpuszczała kursor DO tej spacji: klik w prawą stronę wcięcia wyglądał jak kursor przy innej
  // literze. Pojedynczy tabulator zachowuje się jak w Wordzie — kursor stoi tylko przed albo za.
  p.querySelectorAll(".docx-tab").forEach((tab) => { tab.contentEditable = "false"; });
}

function syncInlineEditMode() {
  const host = docCanvasEl?.querySelector(".docx-preview-host");
  if (!host) return;
  const editable = !readOnlyMode && !!originalFileBytes;
  const root = docEditRoot(host);
  if (root) {
    root.classList.toggle("docx-edit-root", editable);
    if (editable) { /** @type {HTMLElement} */ (root).contentEditable = "true"; /** @type {HTMLElement} */ (root).spellcheck = true; } else root.removeAttribute("contenteditable");
    // części, w których się nie pisze: nagłówek/stopka strony (osobne okienko), listy przypisów
    // (ich akapity to osobne pola — doc-notes.js), znaczniki granic stron
    /** @type {NodeListOf<HTMLElement>} */ (root.querySelectorAll(":scope > section.docx > header, :scope > section.docx > footer, :scope > section.docx > ol, .dwb-page-break")).forEach((el) => {
      if (editable) el.contentEditable = "false"; else el.removeAttribute("contenteditable");
    });
  }
  if (readOnlyMode) { onImeEnd(); clearTypingStyle(); }
  const paragraphs = collectPreviewParagraphElements(host);
  paragraphs.forEach((p, i) => {
    p.dataset.paraIndex = String(i);
    const locked = editable && !!p.dataset.lock;
    p.classList.toggle("docx-locked-p", locked);
    if (locked) {
      p.contentEditable = "false";
      p.classList.remove("docx-editable-p", "docx-editable-list");
      setLockHint(p, p.dataset.lock);
      if (p.dataset.lock === "lockPageBreakOnly") p.dataset.pbLabel = t("pageBreakOnlyLabel");
      p.dataset.lockHint = "1";
      return;
    }
    if (p.dataset.lockHint) { // blokada zdjęta (np. zmiany zaakceptowane) albo tryb Czytanie
      setLockHint(p, null);
      delete p.dataset.lockHint;
    }
    p.removeAttribute("contenteditable"); // edytowalność z pojemnika dokumentu
    p.classList.toggle("docx-editable-p", editable);
    p.classList.toggle("docx-editable-list", editable && isListParagraph(p));
    p.spellcheck = editable;
    p.querySelectorAll(".docx-tab").forEach((tab) => {
      if (editable) tab.contentEditable = "false";
      else tab.removeAttribute("contenteditable");
    });
  });
  if (editable) {
    bindInlineEditKeyboard();
  }
  // druga połówka akapitu z podziałem strony: nigdy edytowalna, wyjaśnienie jak przy blokadzie
  /** @type {NodeListOf<HTMLElement>} */ (host.querySelectorAll("p[data-dwb-cont]")).forEach((p) => {
    p.contentEditable = "false";
    p.classList.toggle("docx-locked-p", editable);
    setLockHint(p, editable ? p.dataset.lock : null);
  });
  if (typeof dwbNotes !== "undefined") dwbNotes.sync(editable);
  docCanvasEl?.classList.toggle("edit-mode", editable);
  docCanvasEl?.classList.toggle("read-only", readOnlyMode);
  syncFormatToolbar();
  if (pendingInlineCursor) {
    focusParagraphAtOffset(pendingInlineCursor.paraIndex, pendingInlineCursor.offset, pendingInlineCursor.note);
    pendingInlineCursor = null;
  }
}

// Od świeżego renderu do oznaczenia akapitów tylko do odczytu podgląd nie jest edytowalny,
// więc nie ma w nim zmian — a porównanie w tej chwili wzięłoby np. znaczek ☐ starego pola
// (docx-forms.js dorysowuje go do podglądu) za zmianę i przepisało akapit, gubiąc pole
// (odtworzone 2026-10-01: trzy szybkie kliknięcia w ☐ kasowały pole FORMTEXT obok).
let inlineLocksPending = false;
let inlineSetupSeq = 0;

function setupInlineEditingAfterRender() {
  if (!originalFileBytes) return;
  const bytes = originalFileBytes;
  const seq = ++inlineSetupSeq;
  inlineLocksPending = true;
  // „gotowe” dopiero PO włączeniu edycji i ustawieniu kursora (syncInlineEditMode) — dawniej znacznik
  // schodził mikrozadanie wcześniej: waitDocReady widziało gotowy dokument bez pola edycji i klawisze
  // trzymane w trakcie przerysowania (holdTypingWhile) szły donikąd (autokorekta „1. n…” → „Umer”)
  refreshInlineEditBaseline(bytes)
    .then(() => markLockedParagraphs(bytes))
    .then(() => { syncInlineEditMode(); refreshFontFamilyList(); })
    .finally(() => { if (seq === inlineSetupSeq) inlineLocksPending = false; }); // tylko ostatni render zdejmuje
}

function mergeInlineEditsIntoBytes() {
  return withQuietFile(mergeInlineEditsIntoBytesNow);
}

// Te akapity trafiają do pliku (scalenie, zapis) — ich kopia „z renderu” przestaje być stanem pliku. Bez tego Cofnij po
// zapisie wracało do niej i zabierało także tekst już zapisany.
function forgetPristine(edits) {
  const previews = collectPreviewParagraphElements(docCanvasEl?.querySelector(".docx-preview-host"));
  edits.forEach((e) => { if (!e.note && previews[e.index]) pristineParas.delete(previews[e.index]); });
}

// tylko pod withQuietFile (wyłączny dostęp do pliku)
async function mergeInlineEditsIntoBytesNow() {
  const serial = dwbDocSerial;
  const gen = inlineStructuralGen;
  const inlineEdits = collectInlineParagraphEdits();
  forgetPristine(inlineEdits);
  if (!inlineEdits.length) return 0;
  const { bytes, changeCount } = await buildPatchedDocx(originalFileBytes, [{ op: "paragraphBatch", items: inlineEdits }]);
  if (serial !== dwbDocSerial) return 0; // w trakcie otwarto inny plik
  originalFileBytes = bytes;
  await refreshBaselineIfUnmoved(bytes, gen);
  if (serial !== dwbDocSerial) return 0;
  if (typeof dwbNotes !== "undefined") dwbNotes.rebase(inlineEdits);
  if (changeCount > 0) setDirtyState(true);
  return changeCount;
}

bindInlineEditKeyboard();

function wireFormatToolbar() {
  [
    ["fmtBold", "bold"],
    ["fmtItalic", "italic"],
    ["fmtUnderline", "underline"],
    ["fmtStrike", "strike"],
  ].forEach(([id, cmd]) => {
    const btn = document.getElementById(id);
    // jak w Wordzie: przycisk formatu nie zabiera fokusu (zaznaczenie w tekście zostaje,
    // na iPhonie klawiatura się nie chowa)
    btn?.addEventListener("mousedown", (e) => e.preventDefault());
    btn?.addEventListener("click", () => execInlineFormat(cmd));
  });
  /** @type {[string, () => any][]} */ ([["fmtSuper", () => toggleVertAlign("superscript")], ["fmtSub", () => toggleVertAlign("subscript")], ["fmtClearBtn", () => clearTextFormatting()]]).forEach(([id, fn]) => {
    const b = document.getElementById(id);
    b?.addEventListener("mousedown", (e) => e.preventDefault()); // zaznaczenie w tekście zostaje
    b?.addEventListener("click", () => { if (!readOnlyMode) fn(); });
  });
  const askOther = async (sel, key, apply) => {
    // „Inny…” — dowolna wartość jak w polu Worda (np. 10,5 pt albo krój spoza listy). Własne okienko
    // zamiast prompt() (audyt D15): zabiera fokus, więc zaznaczenie w tekście zapamiętujemy i oddajemy.
    const s = window.getSelection();
    const range = s?.rangeCount && docCanvasEl?.contains(s.anchorNode) ? s.getRangeAt(0).cloneRange() : null;
    sel.blur();
    const v = await appPrompt(t(key), "");
    if (range) {
      const host = /** @type {HTMLElement | null} */ (range.startContainer.parentElement?.closest?.(".docx-editable-p, .docx-edit-root"));
      try { host?.focus({ preventScroll: true }); } catch (_) {}
      const s2 = window.getSelection();
      s2.removeAllRanges();
      s2.addRange(range);
    }
    if (v && v.trim()) apply(v.trim()); else syncFormatIndicators();
  };
  // A+ / A− — o stopień z listy Worda, każdy rozmiar w zaznaczeniu osobno (stepFontSize)
  /** @type {[string, number][]} */ ([["fmtGrow", 1], ["fmtShrink", -1]]).forEach(([id, dir]) => {
    const b = document.getElementById(id);
    b?.addEventListener("mousedown", (e) => e.preventDefault()); // zaznaczenie w tekście zostaje
    b?.addEventListener("click", () => { if (!readOnlyMode) stepFontSize(dir, false); });
  });
  const sizeSel = document.getElementById("fmtFontSize");
  sizeSel?.addEventListener("change", (e) => {
    if (/** @type {HTMLInputElement} */ (e.target).value === "__custom") askOther(sizeSel, "fontSizeOther", applyFontSizePt);
    else { applyFontSizePt(/** @type {HTMLInputElement} */ (e.target).value); sizeSel.blur(); }
  });
  const famSel = document.getElementById("fmtFontFamily");
  famSel?.addEventListener("change", (e) => {
    if (/** @type {HTMLInputElement} */ (e.target).value === "__custom") askOther(famSel, "fontFamilyOther", applyFontFamily);
    else { applyFontFamily(/** @type {HTMLInputElement} */ (e.target).value); famSel.blur(); }
  });
  // pasek formatu i pasek stanu nadążają za kursorem; format „dla dalszego pisania” znika po przestawieniu
  document.addEventListener("selectionchange", () => { onTypingStyleSelectionChange(); scheduleFormatSync(); markCaretParagraph(); });
}
wireFormatToolbar();
wireFormatPainter();
guardDetachedEditing();
