// @ts-check
// track-changes.js — „Śledź zmiany” jak w Wordzie (Recenzja → Śledź zmiany, Ctrl/⌘+Shift+E).
//
// Model: po włączeniu zapamiętujemy plik „przed” (baseline). Pisze się normalnie — w aplikacji
// stan zostaje czysty (każdy akapit edytowalny), a zmienione akapity mają pasek na marginesie
// jak „Proste znaczniki” w Wordzie. Poprawki (w:ins / w:del) powstają z różnicy (docx-redline.js):
//   - przy zapisie do pliku — na dysk idzie dokument z poprawkami i w:trackRevisions (Word po
//     otwarciu dalej śledzi), a w aplikacji zostaje czysty stan i śledzenie trwa dalej,
//   - przy wyłączeniu albo „Pokaż poprawki w dokumencie” — poprawki trafiają do dokumentu w
//     aplikacji (jeden krok Cofnij); takie akapity są do przejrzenia w Recenzji (Akceptuj/Odrzuć).
// Akceptuj/Odrzuć w trakcie śledzenia dotyczy też pliku „przed” — nie tworzy nowych poprawek.
// Plik zapisany z w:trackRevisions (Word ze śledzeniem) — po otwarciu śledzenie włącza się samo.

const dwbTrack = (() => {
  const AUTHOR_KEY = "dwb.authorName";
  const state = { on: false, baseline: null, author: "", baseKeys: null };
  const toggleEl = () => document.getElementById("rvTrack");
  const infoEl = () => document.getElementById("rvTrackInfo");
  const showBtn = () => document.getElementById("rvTrackShowBtn");
  const statusEl = () => document.getElementById("statusTrack");

  // Imię autora — raz, we własnym okienku (systemowy prompt() na iOS przykrywał klawiaturę, audyt D15);
  // to samo imię podpisuje komentarze (pole „Autor” w okienku komentarza — tam też je zmienisz).
  async function authorName() {
    let name = "";
    try { name = localStorage.getItem(AUTHOR_KEY) || ""; } catch (_) {}
    if (!name) {
      name = ((await appPrompt(t("trackAuthorAsk"), "", { title: t("trackAuthorTitle"), placeholder: t("trackAuthorDefault") })) || "").trim();
      if (name) try { localStorage.setItem(AUTHOR_KEY, name); } catch (_) {}
    }
    return name || t("trackAuthorDefault");
  }

  function sync() {
    const tg = toggleEl();
    if (tg) /** @type {HTMLInputElement} */ (tg).checked = state.on;
    const st = statusEl();
    if (st) st.hidden = !state.on;
    const btn = showBtn();
    if (btn) btn.hidden = !state.on;
    document.documentElement.classList.toggle("track-on", state.on);
    document.dispatchEvent(new CustomEvent("dwb:track", { detail: { on: state.on } })); // przełącznik trybu (app-frame.js)
    if (!state.on) {
      if (infoEl()) infoEl().textContent = t("trackOffHint");
      clearMarks();
      if (typeof dwbMargin !== "undefined") dwbMargin.schedule();
    } else scheduleMarks();
  }

  async function start({ silent = false } = {}) {
    if (!originalFileBytes || state.on) return false;
    window.DwbWasm?.preload?.();
    await mergeInlineEditsIntoBytes();
    if (pendingDocEdits?.length) {
      const { bytes } = await buildPatchedDocx(originalFileBytes, pendingDocEdits);
      pendingDocEdits = [];
      originalFileBytes = bytes;
    }
    state.author = await authorName();
    state.baseline = originalFileBytes;
    state.baseKeys = await baselineKeys(state.baseline);
    state.on = true;
    sync();
    if (!silent) toast(t("trackOnToast", { name: state.author }), "info");
    return true;
  }

  // Poprawki do dokumentu w aplikacji (jeden krok Cofnij). keepOn — śledzenie trwa dalej od tego stanu.
  async function bake({ keepOn = false, patch = null } = {}) {
    if (!state.on || !state.baseline) return 0;
    const baseline = state.baseline;
    state.on = false; // na czas wpisywania — zapis nie liczy różnicy drugi raz
    const n = await applyDocumentEdit({ op: "redline", baseline, author: state.author, trackOn: keepOn, patch });
    state.baseline = null;
    state.baseKeys = null;
    if (keepOn) await start({ silent: true });
    else sync();
    return n;
  }

  async function stop() {
    if (!state.on) return 0;
    const n = await bake({ keepOn: false });
    toast(n ? t("trackOffToast", { n }) : t("trackOffNone"), "info");
    return n;
  }

  function toggle() { return state.on ? stop() : start(); }

  // „Zaproponuj zmianę…” (menu kontekstowe, jak propozycja w Dokumentach Google): zaznaczony tekst
  // w jednym akapicie → okienko z nowym tekstem (puste = propozycja usunięcia) → śledzona zmiana
  // z imieniem autora, bez włączania trybu Sugerowanie. Jeden krok Cofnij. Przy włączonym
  // śledzeniu to po prostu zamiana tekstu (różnica policzy się sama).
  async function suggest(range) {
    if (!range || range.collapsed || readOnlyMode || !originalFileBytes) return false;
    const host = docCanvasEl?.querySelector(".docx-preview-host");
    const paraOf = (n) => (n?.nodeType === 1 ? n : n?.parentElement)?.closest?.("p");
    const p = paraOf(range.startContainer);
    if (!p || p !== paraOf(range.endContainer) || !p.classList.contains("docx-editable-p")) { toast(t("suggestOnePara"), "info"); return false; }
    const old = range.toString();
    const index = collectPreviewParagraphElements(host).indexOf(p);
    const pre = document.createRange();
    pre.selectNodeContents(p);
    pre.setEnd(range.startContainer, range.startOffset);
    const at = pre.toString().length;
    const val = await appPrompt(t("suggestMsg", { text: old.length > 80 ? `${old.slice(0, 79)}…` : old }), old, { title: t("suggestTitle"), ok: t("suggestOk") });
    if (val == null || val === old) return false;
    await dwbUndo.group("undoOpSuggest", async () => {
      const wasOn = state.on;
      if (!wasOn && !(await start({ silent: true }))) return;
      // po włączeniu śledzenia akapit bywa oznaczony od nowa — zakres liczony od nowa z położeń
      const q = collectPreviewParagraphElements(docCanvasEl?.querySelector(".docx-preview-host"))[index];
      const r = q && formDomRange(q, at, at + old.length);
      if (!r || r.toString() !== old) { if (!wasOn) await bake({ keepOn: false }); toast(t("suggestOnePara"), "info"); return; }
      focusDocParagraph(q);
      const sel = window.getSelection();
      sel.removeAllRanges();
      sel.addRange(r);
      if (val) { if (!document.execCommand("insertText", false, val)) insertTextAtCaret(val); }
      else document.execCommand("delete");
      onInlineParagraphInput();
      if (!wasOn) {
        await bake({ keepOn: false, patch: [index] }); // tylko ten akapit od nowa (document.js)
        toast(t("suggestDone", { name: state.author || authorNameCached() }), "info");
      }
    });
    return true;
  }
  function authorNameCached() { try { return localStorage.getItem(AUTHOR_KEY) || ""; } catch (_) { return ""; } }

  // Do zapisu na dysk: czysty stan z aplikacji → plik z poprawkami (gdy śledzenie włączone).
  async function bytesForDisk(clean) {
    if (!state.on || !state.baseline || !clean) return clean;
    const { bytes } = await dwbRedline(state.baseline, clean, { author: state.author, trackOn: true, keepRevisions: true });
    return bytes;
  }

  // Akceptuj/Odrzuć w trakcie śledzenia — to samo na pliku „przed”
  async function mirrorRevisions(edit) {
    if (!state.on || !state.baseline || edit?.op !== "revisions") return;
    const { bytes } = await buildPatchedDocx(state.baseline, [edit]);
    state.baseline = bytes;
    state.baseKeys = await baselineKeys(bytes);
  }

  // ── „Proste znaczniki”: pasek przy zmienionych akapitach ──────────────────
  // Tekst akapitów „jak po przyjęciu” — tak rysuje go podgląd: wstawione (w:ins) się liczy,
  // usunięte (w:delText) nie; łamanie wiersza = „\n”, tabulator = „\t” (jak klucze z podglądu).
  function acceptedText(p) {
    let out = "";
    const walk = (el) => {
      for (const n of Array.from(el.childNodes)) {
        if (n.nodeType !== 1 || n.namespaceURI !== W_NS) continue;
        if (n.localName === "pPr" || n.localName === "rPr" || n.localName === "del" || n.localName === "moveFrom") continue;
        if (n.localName === "t") out += n.textContent;
        else if (n.localName === "tab") out += "\t";
        else if (n.localName === "br") out += "\n";
        else walk(n);
      }
    };
    walk(p);
    return out;
  }
  async function baselineKeys(bytes) {
    const doc = await getDocumentXmlDom(bytes).catch(() => null);
    return doc ? collectParagraphElements(doc.documentElement, "all").map(acceptedText) : [];
  }
  function clearMarks() {
    state.live = [];
    docCanvasEl?.querySelectorAll(".dwb-tracked, .dwb-tracked-gap").forEach((p) => p.classList.remove("dwb-tracked", "dwb-tracked-gap"));
    docCanvasEl?.querySelectorAll(".dwb-track-bar").forEach((b) => b.remove());
  }
  // Pasek na marginesie strony obok akapitu (jak w Wordzie): osobny element w kartce — cień ani
  // pseudo-element akapitu tu nie pasują (pseudo-elementy mają listy i znaki ¶, cień zanika przy
  // jednowierszowym akapicie). Nieedytowalny, niewidoczny dla czytników ekranu, bez druku.
  function placeBar(p) {
    const sec = p.closest("section.docx") || p.parentElement;
    if (!sec) return;
    if (getComputedStyle(sec).position === "static") sec.style.position = "relative";
    const sr = sec.getBoundingClientRect(), pr = p.getBoundingClientRect();
    const k = sec.offsetWidth ? sr.width / sec.offsetWidth : 1; // powiększenie widoku (transform)
    const bar = document.createElement("div");
    bar.className = "dwb-track-bar";
    bar.contentEditable = "false";
    bar.setAttribute("aria-hidden", "true");
    bar.style.top = `${(pr.top - sr.top) / k}px`;
    bar.style.height = `${Math.max(4, pr.height / k)}px`;
    // lewy margines strony (jak w Wordzie), nie brzeg akapitu — w tabeli pasek stał między kolumnami
    const textX = Math.min((pr.left - sr.left) / k, parseFloat(getComputedStyle(sec).paddingLeft) || 0);
    bar.style.left = `${Math.max(2, textX - 14)}px`;
    sec.appendChild(bar);
  }
  let markTimer = null;
  function scheduleMarks() {
    clearTimeout(markTimer);
    markTimer = setTimeout(paintMarks, 350);
  }
  function paintMarks() {
    if (!state.on || !state.baseKeys) return;
    const host = docCanvasEl?.querySelector(".docx-preview-host");
    const paras = host ? collectPreviewParagraphElements(host) : [];
    if (!window.DwbWasm?.isReady?.() && (paras.length + 1) * (state.baseKeys.length + 1) > 6_000_000) return; // bardzo długi dokument — bez pasków (gdy brak WASM)
    const keys = paras.map((p) => previewRunsToPlainText(extractRunsFromPreviewParagraph(p)));
    const rows = rlAlign(state.baseKeys, keys);
    clearMarks();
    let changed = 0, gapNext = false, removedText = [];
    const live = [];
    rows.forEach((r) => {
      if (r.kind === "removed") { gapNext = true; changed++; removedText.push(state.baseKeys[r.o] ?? ""); return; }
      const p = r.n != null ? paras[r.n] : null;
      if (!p) return;
      if (r.kind === "changed" || r.kind === "added") {
        p.classList.add("dwb-tracked");
        changed++;
        live.push({ n: r.n, p, ...(r.kind === "added" ? { ins: keys[r.n] ? [{ start: 0, end: keys[r.n].length }] : [], dels: [], added: true } : liveDiff(state.baseKeys[r.o] ?? "", keys[r.n])) });
      }
      if (gapNext) {
        p.classList.add("dwb-tracked-gap");
        live.push({ n: r.n, p, ins: [], dels: removedText.filter((x) => x.trim()).map((text) => ({ at: 0, text, para: true })) });
        gapNext = false;
        removedText = [];
      }
    });
    state.live = live;
    docCanvasEl?.querySelectorAll("p.dwb-tracked").forEach(placeBar);
    if (infoEl()) infoEl().textContent = t("trackOnInfo", { name: state.author, n: changed });
    if (typeof dwbMargin !== "undefined") dwbMargin.schedule();
  }
  // Różnica słów w akapicie (to samo cięcie co docx-redline.js) → wstawione zakresy w tekście
  // „po” i usunięte kawałki z miejscem, z którego zniknęły — do podkreślenia i dymków.
  function liveDiff(before, after) {
    const toks = (s) => {
      const out = [];
      let pos = 0;
      (String(s).match(/\s+|[\p{L}\p{N}_'’]+|[^\s\p{L}\p{N}_'’]/gu) || []).forEach((text) => { out.push({ key: text, text, pos }); pos += text.length; });
      return out;
    };
    const a = toks(before), b = toks(after);
    const ops = rlDiffTokens(a, b);
    const ins = [], dels = [];
    let at = 0;
    ops.forEach((o) => {
      if (o.kind === "same") { at = o.tok.pos + o.tok.text.length; return; }
      if (o.kind === "ins") {
        const last = ins[ins.length - 1];
        if (last && last.end === o.tok.pos) last.end += o.tok.text.length; else ins.push({ start: o.tok.pos, end: o.tok.pos + o.tok.text.length });
        at = o.tok.pos + o.tok.text.length;
        return;
      }
      const last = dels[dels.length - 1];
      if (last && last.at === at && last.open) last.text += o.tok.text; else dels.push({ at, text: o.tok.text, open: true });
    });
    dels.forEach((d) => delete d.open);
    // słowo poprawione, nie zastąpione („Workbench” → „Workbenc”): wspólny początek i koniec
    // usuniętego i wstawionego kawałka w tym samym miejscu zostają — zmienione tylko znaki między
    dels.forEach((d) => {
      const x = ins.find((i) => i.start === d.at);
      if (!x) return;
      const put = after.slice(x.start, x.end);
      let k = 0;
      while (k < put.length && k < d.text.length && put[k] === d.text[k]) k++;
      let m = 0;
      while (m < put.length - k && m < d.text.length - k && put[put.length - 1 - m] === d.text[d.text.length - 1 - m]) m++;
      x.start += k; x.end -= m; d.at += k;
      d.text = d.text.slice(k, d.text.length - m);
    });
    return { ins: ins.filter((x) => x.end > x.start), dels: dels.filter((d) => d.text.trim()) };
  }

  // Po otwarciu pliku: stan z karty (restore) albo — Word zapisał plik ze śledzeniem — włącz.
  async function onDocumentLoaded(restore) {
    state.on = false; state.baseline = null; state.baseKeys = null;
    if (restore?.baseline) {
      window.DwbWasm?.preload?.();
      // od razu (zapis tuż po przełączeniu karty też ma poprawki); klucze pasków — w tle
      state.baseline = restore.baseline;
      state.author = restore.author || t("trackAuthorDefault");
      state.on = true;
      sync();
      const keys = await baselineKeys(state.baseline);
      if (state.baseline === restore.baseline) { state.baseKeys = keys; scheduleMarks(); }
      return;
    }
    sync();
    if (!originalFileBytes) return;
    try {
      const zip = await JSZip.loadAsync(originalFileBytes);
      const f = zip.file("word/settings.xml");
      const s = f ? new DOMParser().parseFromString(await f.async("string"), "application/xml") : null;
      const el = /** @type {Element | undefined} */ (s && Array.from(s.documentElement.childNodes).find((n) => n.nodeType === 1 && /** @type {Element} */ (n).localName === "trackRevisions"));
      const val = el && (el.getAttributeNS(W_NS, "val") || el.getAttribute("w:val") || "");
      if (el && !/^(0|false|off)$/i.test(val)) {
        await start({ silent: true });
        toast(t("trackAutoOn"), "info");
      }
    } catch (_) {}
  }
  // Odłożenie karty (open-docs.js): plik „przed” i autor jadą razem z kartą.
  function snapshot() { return state.on && state.baseline ? { baseline: state.baseline, author: state.author } : null; }

  function init() {
    toggleEl()?.addEventListener("change", (e) => { if (/** @type {HTMLInputElement} */ (e.target).checked !== state.on) toggle(); });
    showBtn()?.addEventListener("click", () => bake({ keepOn: true }));
    statusEl()?.addEventListener("click", () => {
      if (typeof setSidebarOpen === "function") setSidebarOpen(true);
      const panel = /** @type {HTMLDetailsElement | null} */ (document.getElementById("panel-review"));
      if (panel) { panel.open = true; panel.scrollIntoView({ block: "start", behavior: dwbScrollBehavior() }); }
    });
    // Ctrl/⌘+Shift+E — jak w Wordzie
    document.addEventListener("keydown", (e) => {
      if (!(e.ctrlKey || e.metaKey) || !e.shiftKey || e.altKey || e.code !== "KeyE" || !originalFileBytes || readOnlyMode) return;
      e.preventDefault();
      toggle();
    });
    docCanvasEl?.addEventListener("input", () => { if (state.on) scheduleMarks(); });
    window.addEventListener("resize", () => { if (state.on) scheduleMarks(); });
    docCanvasEl?.addEventListener("dwb-zoom", () => { if (state.on) scheduleMarks(); });
    // przerysowanie dokumentu (Enter, operacje z paska) — paski od nowa
    if (docCanvasEl && typeof MutationObserver === "function") new MutationObserver(() => { if (state.on) scheduleMarks(); }).observe(docCanvasEl, { childList: true });
    sync();
  }

  return { init, start, stop, toggle, suggest, bake, bytesForDisk, mirrorRevisions, onDocumentLoaded, snapshot, scheduleMarks, liveChanges: () => (state.on ? state.live || [] : []), author: () => state.author, isOn: () => state.on, _state: state, _liveDiff: liveDiff };
})();

document.addEventListener("DOMContentLoaded", () => dwbTrack.init());
