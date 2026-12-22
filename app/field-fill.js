// @ts-check
// field-fill.js — pola {{...}} wypełniane prosto w tekście (Edycja i Sugerowanie).
//
// Pierwsze kliknięcie / stuknięcie w pole zaznacza je całe z klamrami, drugie stawia zwykły kursor.
// Pisanie zastępuje pole i dostaje format jego pierwszego znaku — jak zaznaczony tekst w Wordzie
// i jak „Wypełnij” w panelu Pola. Tab / Shift+Tab: następne / poprzednie pole. Hurtem wypełnia panel.

const dwbFields = (() => {
  /** @typedef {{ n: Text, o: number }} Pt */
  /** @typedef {{ p: HTMLElement, token: string, name: string, at: number, start: Pt, end: Pt }} Field */

  // Pola akapitu. Pole pocięte na kilka fragmentów to dalej jedno pole; wyspy (numer przypisu,
  // tabulator, kontrolka) i łamania wierszy je rozdzielają.
  /** @returns {Field[]} */
  function fieldsOf(p) {
    if (!p?.textContent.includes("{{")) return [];
    let text = "";
    /** @type {(Pt | null)[]} */
    const chars = [];
    const walk = (node) => {
      for (const c of node.childNodes) {
        if (c.nodeType === 3) {
          for (let o = 0; o < c.data.length; o++) if (c.data[o] !== "\uFEFF") { text += c.data[o]; chars.push({ n: c, o }); }
        } else if (c.nodeType === 1) {
          if (c.localName === "br" || c.getAttribute("contenteditable") === "false") { text += "\uFFFC"; chars.push(null); } else walk(c);
        }
      }
    };
    walk(p);
    return scanPlaceholdersInText(text).map((h) => ({ p, token: h.token, name: h.name, at: h.start, start: chars[h.start], end: chars[h.end - 1] }));
  }

  function rangeOf(f) {
    const r = document.createRange();
    r.setStart(f.start.n, f.start.o);
    r.setEnd(f.end.n, f.end.o + 1);
    return r;
  }
  const same = (a, b) => !!a && !!b && a.p === b.p && a.at === b.at && a.token === b.token;

  function selection() {
    const sel = window.getSelection();
    if (readOnlyMode || !sel?.rangeCount) return null;
    const r = sel.getRangeAt(0);
    const c = r.commonAncestorContainer;
    const p = /** @type {HTMLElement | null} */ ((c.nodeType === 1 ? /** @type {Element} */ (c) : c.parentElement)?.closest(".docx-editable-p"));
    return p && docCanvasEl?.contains(p) ? { r, p } : null;
  }
  // Pole, które jest teraz zaznaczone w całości (i nic poza nim)
  /** @returns {Field | null} */
  function selected() {
    const s = selection();
    if (!s || s.r.collapsed) return null;
    const text = s.r.toString().replace(/\uFEFF/g, "");
    if (!text.startsWith("{{")) return null;
    return fieldsOf(s.p).find((f) => f.token === text && s.r.comparePoint(f.start.n, f.start.o) === 0 && s.r.comparePoint(f.end.n, f.end.o + 1) === 0) || null;
  }
  // Pole, z którym już pracujemy: zaznaczone albo z kursorem w środku — następny klik to zwykły kursor
  function current() {
    const s = selection();
    if (!s) return null;
    if (!s.r.collapsed) return selected();
    return fieldsOf(s.p).find((f) => {
      const r = rangeOf(f);
      if (r.comparePoint(s.r.startContainer, s.r.startOffset) !== 0) return false;
      r.setEnd(s.r.startContainer, s.r.startOffset);
      const before = r.toString().length;
      return before > 0 && before < f.token.length;
    }) || null;
  }

  /** @type {Field | null} */
  let picked = null; // pole zaznaczone przez nas (klik, Tab) — bez paska i „⋯” nad zaznaczeniem
  /** @type {HTMLElement | null} */
  let filled = null; // akapit, w którym właśnie wypełniono pole — Tab prowadzi do następnego

  /** @type {Text | null} */
  let filledIn = null; // fragment, do którego trafia wpisywana wartość

  function pick(f) {
    picked = f;
    filled = null;
    focusDocParagraph(f.p);
    window.getSelection()?.setBaseAndExtent(f.start.n, f.start.o, f.end.n, f.end.o + 1);
  }

  // ── klik / stuknięcie ───────────────────────────────────────────────────────
  function fieldAtPoint(p, x, y) {
    const slop = down?.touch ? 4 : 1;
    return fieldsOf(p).find((f) => Array.from(rangeOf(f).getClientRects())
      .some((r) => x >= r.left - slop && x <= r.right + slop && y >= r.top - slop && y <= r.bottom + slop)) || null;
  }
  function caretAtPoint(x, y) {
    if (document.caretRangeFromPoint) { const r = document.caretRangeFromPoint(x, y); return r ? { n: r.startContainer, o: r.startOffset } : null; }
    const c = document.caretPositionFromPoint?.(x, y);
    return c ? { n: c.offsetNode, o: c.offset } : null;
  }

  /** @type {{ field: Field | null, touch: boolean, range: Range | null, x: number, y: number, time: number, backAt?: number } | null} */
  let down = null;
  /** @type {{ n: Node, o: number } | null} */
  let clickCaret = null; // gdzie kursor postawił klik, zanim zaznaczyliśmy pole
  let keep = null; // iOS ustawia kursor jeszcze chwilę PO kliknięciu — wtedy przywracamy swoje zaznaczenie
  function hold(apply, isOk) {
    apply();
    keep = down?.touch ? { apply, isOk, until: performance.now() + 500, left: 3 } : null;
  }
  document.addEventListener("selectionchange", () => {
    if (!keep) return;
    if (performance.now() > keep.until || keep.left <= 0) { keep = null; return; }
    if (keep.isOk()) return;
    keep.left -= 1;
    keep.apply();
  });

  let typed = false;
  // pisanie / klawisz tuż po stuknięciu: zaznaczenie zmienił już człowiek
  for (const type of ["beforeinput", "keydown"]) docCanvasEl?.addEventListener(type, () => { keep = null; typed = true; }, true);

  docCanvasEl?.addEventListener("pointerdown", (e) => {
    const sel = window.getSelection();
    down = { field: current(), touch: e.pointerType === "touch", range: sel?.rangeCount ? sel.getRangeAt(0).cloneRange() : null, x: e.clientX, y: e.clientY, time: e.timeStamp };
    keep = null;
    typed = false;
    filled = null;
    if (down.touch && e.isPrimary && same(picked, selected())) caretOnTouch(e.clientX, e.clientY);
  }, true);
  // iOS: stuknięcie w zaznaczenie pokazuje systemowe „Wytnij / Kopiuj”, a strona nie dostaje ani końca
  // dotyku, ani „click” — kursor stawiamy więc od razu. Brzegi zostają dla uchwytów zaznaczenia.
  function caretOnTouch(x, y) {
    const f = down.field;
    const box = Array.from(rangeOf(f).getClientRects());
    const first = box[0], last = box[box.length - 1];
    const edge = Math.min(10, f.token.length * 1.5);
    if (!same(f, fieldAtPoint(f.p, x, y)) || (first.top <= y && y <= first.bottom && x < first.left + edge) || (last.top <= y && y <= last.bottom && x > last.right - edge)) return;
    const at = caretAtPoint(x, y);
    if (!at || rangeOf(f).comparePoint(at.n, at.o) !== 0) return;
    window.getSelection()?.collapse(at.n, at.o);
    down.backAt = performance.now() + 400;
  }
  // z dotknięcia wyszło przewijanie: pole dalej zaznaczone
  docCanvasEl?.addEventListener("pointercancel", () => {
    if (!down?.backAt || performance.now() > down.backAt || !window.getSelection()?.isCollapsed) return;
    const f = fieldsOf(down.field.p).find((x) => same(x, down.field));
    if (f) pick(f);
  }, true);
  // Dwuklik zaznacza słowo jak dotąd: przeglądarka nie zmienia istniejącego zaznaczenia, więc przed
  // drugim naciśnięciem oddajemy kursor z pierwszego.
  docCanvasEl?.addEventListener("mousedown", (e) => {
    if (e.detail === 2 && clickCaret?.n.isConnected && same(picked, selected())) window.getSelection()?.collapse(clickCaret.n, clickCaret.o);
    clickCaret = null;
  }, true);
  docCanvasEl?.addEventListener("click", (e) => {
    clearTimeout(lateTap);
    if (e.button !== 0 || e.detail > 1 || e.shiftKey || e.ctrlKey || e.metaKey || e.altKey) return;
    tapAt(e.target, e.clientX, e.clientY);
  });
  // iOS z wysuniętą klawiaturą nieraz sam przestawia kursor i „click” nie przychodzi wcale (zwykle jest
  // do 300 ms po dotyku) — wtedy liczy się samo krótkie stuknięcie
  let lateTap = 0;
  docCanvasEl?.addEventListener("touchend", (e) => {
    clearTimeout(lateTap);
    const t = e.changedTouches[0];
    if (e.touches.length || !down?.touch || down.backAt || e.timeStamp - down.time > 400) return;
    const mine = down;
    lateTap = window.setTimeout(() => { if (down === mine && !typed && !e.defaultPrevented) tapAt(t.target, t.clientX, t.clientY); }, 350);
  });
  function tapAt(target, x, y) {
    if (readOnlyMode || painterMode) return;
    if (down && Math.hypot(x - down.x, y - down.y) > 8) return; // przeciąganie, nie klik
    const p = /** @type {HTMLElement | null} */ (/** @type {Element} */ (target).closest?.(".docx-editable-p"));
    const f = p && fieldAtPoint(p, x, y);
    const sel = window.getSelection();
    if (!f || !sel?.rangeCount) return;
    const r = sel.getRangeAt(0);
    const stale = !!down?.touch && !!down.range && r.compareBoundaryPoints(Range.START_TO_START, down.range) === 0 && r.compareBoundaryPoints(Range.END_TO_END, down.range) === 0;
    if (!sel.isCollapsed && !stale) return; // zaznaczanie przeciąganiem
    if (!same(f, down?.field)) {
      clickCaret = { n: r.startContainer, o: r.startOffset };
      hold(() => pick(f), () => !f.p.isConnected || same(f, selected()));
      return;
    }
    if (!down?.touch) return; // mysz: kursor postawiła już przeglądarka
    // dotyk: stuknięcie w zaznaczenie na iOS go nie zdejmuje — kursor stawiamy sami, między klamrami
    const at = caretAtPoint(x, y);
    const inner = fieldsOf(f.p).find((x) => same(x, f));
    if (!at || !inner) return;
    const box = rangeOf(inner);
    if (box.comparePoint(at.n, at.o) !== 0) return;
    hold(() => { picked = null; focusDocParagraph(f.p); window.getSelection()?.collapse(at.n, at.o); }, () => !at.n.isConnected || !selected());
  }

  // ── pisanie w miejsce pola ──────────────────────────────────────────────────
  // Tekst wchodzi do fragmentu, w którym pole się zaczyna: format zostaje, a po reszcie kawałków
  // nie ma śladu. (Usunięcie całego zakresu naraz stawiało kursor poza fragmentem.)
  function replaceSelected(text) {
    const f = selected();
    if (!f) return false;
    const { n, o } = f.start;
    const r = rangeOf(f);
    if (n === f.end.n) n.replaceData(o, f.end.o + 1 - o, text);
    else { r.deleteContents(); n.insertData(o, text); }
    window.getSelection()?.collapse(n, o + text.length);
    picked = null;
    filled = f.p;
    filledIn = n;
    return true;
  }
  // Dalsze litery do tego samego fragmentu: wartość zostaje w jednym kawałku (link z adresu, autokorekta)
  function typeOn(text) {
    const r = window.getSelection()?.rangeCount ? window.getSelection().getRangeAt(0) : null;
    if (!r?.collapsed || r.startContainer !== filledIn || !filling()) return false;
    const at = r.startOffset;
    filledIn.insertData(at, text);
    window.getSelection().collapse(filledIn, at + text.length);
    return true;
  }
  // litery składane (klawisz martwy, klawiatury z podpowiedziami): pole zastępuje sama przeglądarka
  docCanvasEl?.addEventListener("compositionstart", () => { const f = selected(); if (f) filled = f.p; }, true);
  const filling = () => !!filled?.isConnected && docCaretParagraph(document.activeElement) === filled;

  // ── Tab / Shift+Tab ─────────────────────────────────────────────────────────
  function all() {
    /** @type {NodeListOf<HTMLElement> | undefined} */
    const ps = docCanvasEl?.querySelectorAll(".docx-preview-host .docx-editable-p");
    return [...(ps || [])].flatMap(fieldsOf);
  }
  /** @returns {Field | null} */
  function neighbour(dir) {
    const list = all();
    if (!list.length) return null;
    const sel = selected();
    if (sel) return list[(list.findIndex((f) => same(f, sel)) + dir + list.length) % list.length];
    const s = selection();
    if (!s) return null;
    const after = (f) => s.r.comparePoint(f.start.n, f.start.o) >= 0;
    return dir > 0 ? list.find(after) || list[0] : list.filter((f) => !after(f)).pop() || list[list.length - 1];
  }
  document.addEventListener("keydown", (e) => {
    if (readOnlyMode || e.isComposing) return;
    if (/^(Arrow|Page|Home|End|Enter|Escape)/.test(e.key)) { filled = null; return; }
    if (e.key !== "Tab" || e.defaultPrevented || e.ctrlKey || e.metaKey || e.altKey || !docCaretParagraph(document.activeElement)) return;
    // tuż po wypełnieniu — poza tabelą i listą, gdzie Tab ma swoje zadanie (komórka, poziom)
    const after = filling() && !filled.closest("td, th") && !isListParagraph(filled);
    const popup = document.querySelector(".sn-suggest:not([hidden])"); // Tab przyjmuje podpowiedź snippetu
    // Tab w tabeli zaznacza treść komórki. Gdy jest nią samo pole, to dalej chodzenie po komórkach,
    // chyba że pole wybrał klik albo Tab z innego pola.
    const cur = selected();
    const onField = cur && (!cur.p.closest("td, th") || same(picked, cur));
    if (popup || !(onField || after)) { filled = null; picked = null; return; }
    const next = neighbour(e.shiftKey ? -1 : 1);
    if (!next) { filled = null; return; }
    e.preventDefault();
    e.stopPropagation();
    pick(next);
    next.start.n.parentElement?.scrollIntoView({ block: "nearest", inline: "nearest" });
  }, true);
  document.addEventListener("dwb:undo-step", () => { filled = null; });

  // ── okienko „Nagłówek i stopka” ─────────────────────────────────────────────
  // Nagłówek i stopkę wypełnia się w okienku (zwykłe pola tekstowe) — tak samo: pierwsze kliknięcie
  // zaznacza {{pole}}, drugie stawia kursor, Tab idzie do następnego.
  /** @type {{ el: HTMLInputElement, at: number } | null} */
  let inputDown = null;
  const hfInput = (t) => /** @type {HTMLInputElement | null} */ (t instanceof HTMLInputElement && t.matches(".compose-pop-hf input[type=text]") ? t : null);
  const inputHit = (el, edges) => scanPlaceholdersInText(el.value).find((h) => {
    const a = el.selectionStart, b = el.selectionEnd;
    return (a === h.start && b === h.end) || (a === b && (edges ? a >= h.start && a <= h.end : a > h.start && a < h.end));
  });
  document.addEventListener("pointerdown", (e) => {
    const el = hfInput(e.target);
    const h = el && el === document.activeElement ? inputHit(el, false) : null;
    inputDown = h ? { el, at: h.start } : null;
  }, true);
  document.addEventListener("click", (e) => {
    const el = hfInput(e.target);
    if (!el || e.detail > 1 || e.shiftKey) return;
    const h = inputHit(el, matchMedia("(pointer: coarse)").matches); // iOS stawia kursor na brzegu słowa
    if (h && !(inputDown?.el === el && inputDown.at === h.start)) el.setSelectionRange(h.start, h.end);
  });
  document.addEventListener("keydown", (e) => {
    const el = hfInput(e.target);
    if (!el || e.key !== "Tab" || e.ctrlKey || e.metaKey || e.altKey || e.isComposing) return;
    const cur = inputHit(el, false);
    if (!cur || el.selectionStart !== cur.start || el.selectionEnd !== cur.end) return;
    /** @type {NodeListOf<HTMLInputElement>} */
    const boxes = el.closest(".compose-pop-hf").querySelectorAll("input[type=text]");
    const inputs = [...boxes].filter((x) => x.offsetParent);
    const list = inputs.flatMap((x) => scanPlaceholdersInText(x.value).map((h) => ({ x, h })));
    const i = list.findIndex((q) => q.x === el && q.h.start === cur.start) + (e.shiftKey ? -1 : 1);
    if (!list[i]) return; // dalej zwykły Tab po okienku
    e.preventDefault();
    e.stopPropagation();
    list[i].x.focus();
    list[i].x.setSelectionRange(list[i].h.start, list[i].h.end);
  }, true);

  return { fieldAtPoint, pick, selected, replaceSelected, typeOn, filling, isPicked: () => !!picked && same(picked, selected()) };
})();
