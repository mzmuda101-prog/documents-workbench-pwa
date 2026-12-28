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
// Plik „przed” i autor jadą razem ze szkicem (drafts.js), kartą (open-docs.js) i krokiem Cofnij
// (undo.js) — bez nich zmiany przestawałyby być propozycjami. Czego Word nie umie zapisać jako
// poprawki, tego w Sugerowaniu nie robimy (refuse) i mówimy dlaczego.

const dwbTrack = (() => {
  const AUTHOR_KEY = "dwb.authorName";
  // author "" = jeszcze nie wiadomo, kto poprawia: pytanie dopiero przy pierwszej zmianie
  /** @type {{ on: boolean, baseline: Uint8Array<ArrayBuffer> | null, author: string, baseKeys: string[] | null, baking: any, warned: any, live?: any[] }} */
  const state = { on: false, baseline: null, author: "", baseKeys: null, baking: null, warned: null };
  const toggleEl = () => document.getElementById("rvTrack");
  const infoEl = () => document.getElementById("rvTrackInfo");
  const setInfo = (text) => { const el = infoEl(); if (el) el.textContent = text; };
  const showBtn = () => document.getElementById("rvTrackShowBtn");
  const statusEl = () => document.getElementById("statusTrack");

  // Imię autora — raz, we własnym okienku (systemowy prompt() na iOS przykrywał klawiaturę, audyt D15);
  // to samo imię podpisuje komentarze (pole „Autor” w okienku komentarza — tam też je zmienisz).
  // Bez imienia (Anuluj) poprawki podpisuje „Autor”; o ten sam dokument nie pytamy drugi raz.
  /** @type {Promise<void> | null} */
  let asking = null;
  function ensureAuthor() {
    if (!state.author) state.author = authorNameCached();
    if (state.author) return Promise.resolve();
    asking ||= (async () => {
      const baseline = state.baseline;
      const name = ((await appPrompt(t("trackAuthorAsk"), "", { title: t("trackAuthorTitle"), placeholder: t("trackAuthorDefault") })) || "").trim();
      if (name) try { localStorage.setItem(AUTHOR_KEY, name); } catch (_) {}
      if (state.baseline === baseline) { state.author = name || t("trackAuthorDefault"); saveDraft(); scheduleMarks(); }
    })().finally(() => { asking = null; });
    return asking;
  }
  // Pierwsza zmiana: pytanie, gdy pisanie na chwilę ustanie (okienko nie przerywa słowa)
  let askTimer = 0;
  function askAuthorSoon() {
    clearTimeout(askTimer);
    if (!state.author && !asking) askTimer = setTimeout(() => { if (state.on) ensureAuthor(); }, 900);
  }
  const author = () => state.author || authorNameCached() || t("trackAuthorDefault");

  // Stan śledzenia zmienił się bez zmiany w dokumencie — szkic ma to wiedzieć
  const saveDraft = () => { if (hasUnsavedChanges && typeof dwbDrafts !== "undefined") dwbDrafts.save(); };
  function sync() {
    saveDraft();
    const tg = toggleEl();
    if (tg) /** @type {HTMLInputElement} */ (tg).checked = state.on;
    const st = statusEl();
    if (st) st.hidden = !state.on;
    const btn = showBtn();
    if (btn) btn.hidden = !state.on;
    document.documentElement.classList.toggle("track-on", state.on);
    document.dispatchEvent(new CustomEvent("dwb:track", { detail: { on: state.on } })); // przełącznik trybu (app-frame.js)
    if (!state.on) {
      setInfo(t("trackOffHint"));
      clearMarks();
      if (typeof dwbMargin !== "undefined") dwbMargin.schedule();
    } else scheduleMarks();
  }

  async function start({ silent = false } = {}) {
    if (!originalFileBytes || state.on) return false;
    const serial = dwbDocSerial;
    window.DwbWasm?.preload?.();
    await mergeInlineEditsIntoBytes();
    if (docMoved(serial, !silent)) return false;
    if (pendingDocEdits?.length) {
      const { bytes } = await buildPatchedDocx(originalFileBytes, pendingDocEdits);
      if (docMoved(serial, !silent)) return false;
      pendingDocEdits = [];
      originalFileBytes = bytes;
    }
    state.author = authorNameCached();
    state.baseline = originalFileBytes;
    state.warned = null;
    const keys = await baselineKeys(state.baseline);
    if (docMoved(serial, !silent)) return false; // Sugerowanie włączone dla poprzedniego dokumentu
    state.baseKeys = keys;
    state.on = true;
    sync();
    if (!silent) toast(state.author ? t("trackOnToast", { name: state.author }) : t("trackOnToastPlain"), "info");
    return true;
  }

  // Poprawki do dokumentu w aplikacji (jeden krok Cofnij). keepOn — śledzenie trwa dalej od tego stanu.
  async function bake({ keepOn = false, patch = null } = /** @type {{ keepOn?: boolean, patch?: number[] | null }} */ ({})) {
    if (!state.on || !state.baseline) return 0;
    const serial = dwbDocSerial;
    await ensureChangedAuthor();
    if (docMoved(serial)) return 0;
    const baseline = state.baseline;
    const mine = state.baking = snapshot(); // Cofnij po wyłączeniu wraca do Sugerowania z tym samym plikiem „przed”
    state.on = false; // na czas wpisywania — zapis nie liczy różnicy drugi raz
    let n = 0;
    try { n = await applyDocumentEdit({ op: "redline", baseline, author: author(), trackOn: keepOn, patch }); }
    catch (e) { if (serial === dwbDocSerial) { state.on = true; sync(); } throw e; } finally { if (state.baking === mine) state.baking = null; }
    if (docMoved(serial)) return 0; // stan śledzenia należy już do nowego dokumentu
    state.baseline = null;
    state.baseKeys = null;
    if (keepOn) await start({ silent: true });
    else sync();
    return n;
  }

  async function stop() {
    if (!state.on) return 0;
    const serial = dwbDocSerial;
    const n = await bake({ keepOn: false });
    if (docMoved(serial)) return 0;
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
    const serial = dwbDocSerial;
    const val = await appPrompt(t("suggestMsg", { text: old.length > 80 ? `${old.slice(0, 79)}…` : old }), old, { title: t("suggestTitle"), ok: t("suggestOk") });
    if (docMoved(serial) || val == null || val === old) return false;
    await dwbUndo.group("undoOpSuggest", async () => {
      const wasOn = state.on;
      if (!wasOn && !(await start({ silent: true }))) return;
      if (docMoved(serial)) return;
      // po włączeniu śledzenia akapit bywa oznaczony od nowa — zakres liczony od nowa z położeń
      const q = collectPreviewParagraphElements(docCanvasEl?.querySelector(".docx-preview-host"))[index];
      const r = q && formDomRange(q, at, at + old.length);
      if (!r || r.toString() !== old) { if (!wasOn) await bake({ keepOn: false }); toast(t("suggestOnePara"), "info"); return; }
      focusDocParagraph(q);
      const sel = window.getSelection();
      sel?.removeAllRanges();
      sel?.addRange(r);
      if (val) { if (!document.execCommand("insertText", false, val)) insertTextAtCaret(val); }
      else document.execCommand("delete");
      onInlineParagraphInput();
      if (!wasOn) {
        await bake({ keepOn: false, patch: [index] }); // tylko ten akapit od nowa (document.js)
        if (docMoved(serial)) return;
        toast(t("suggestDone", { name: author() }), "info");
      }
    });
    return true;
  }
  function authorNameCached() { try { return localStorage.getItem(AUTHOR_KEY) || ""; } catch (_) { return ""; } }

  // Do zapisu na dysk: czysty stan z aplikacji → plik z poprawkami (gdy śledzenie włączone).
  async function bytesForDisk(clean) {
    if (!state.on || !state.baseline || !clean) return clean;
    const baseline = state.baseline;
    await ensureChangedAuthor(clean);
    const { bytes, untracked } = await dwbRedline(baseline, clean, { author: author(), trackOn: true, keepRevisions: true });
    if (untracked && state.warned !== state.baseline) { state.warned = state.baseline; warnUntracked(untracked); }
    return bytes;
  }
  // Imię jest potrzebne dopiero, gdy jest co podpisać
  async function ensureChangedAuthor(clean = null) {
    if (state.author) return;
    const now = clean || (await buildDocumentForSave());
    const [a, b] = await Promise.all([getDocumentXmlString(state.baseline), getDocumentXmlString(now)]);
    if (a !== b) await ensureAuthor();
  }
  const UNTRACKED = { styles: "trackNoStyles", lists: "trackNoLists", headers: "trackNoHeaders", settings: "trackNoSettings", forms: "trackNoForms" };
  function warnUntracked(why) { toast(t("trackUntracked", { what: t(UNTRACKED[why] || "trackNoContent") }), "warning"); }

  // Operacja, której nie da się zapisać jako poprawki: true = nie wykonuj (człowiek już wie dlaczego)
  async function refuse(before, after) {
    if (!state.on) return false;
    const why = await dwbUntrackable(before, after);
    // chwilę później: przycisk, który nic nie zmienił, sam mówi „bez zmian” — powód ma być na wierzchu
    if (why) setTimeout(() => toast(t("trackRefused", { what: t(UNTRACKED[why]) }), "warning"), 80);
    return !!why;
  }

  // Akceptuj/Odrzuć w trakcie śledzenia — to samo na pliku „przed”
  async function mirrorRevisions(edit, before) {
    if (!state.on || !state.baseline || edit?.op !== "revisions") return;
    // nic jeszcze nie zmienione: po decyzji to dalej ten sam plik (inaczej wyglądał na zmieniony i pytał o imię)
    const serial = dwbDocSerial;
    const bytes = state.baseline === before ? originalFileBytes : (await buildPatchedDocx(state.baseline, [edit])).bytes;
    if (serial !== dwbDocSerial) return;
    state.baseline = bytes;
    const keys = await baselineKeys(bytes);
    if (state.baseline === bytes) state.baseKeys = keys;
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
  // Zmiany, których nie widać w samym tekście: wygląd akapitu i liter, obrazy i przypisy
  const NO_REL = { rel: (x) => x, note: (_k, x) => x };
  const lookCache = new WeakMap();
  async function looks(bytes) {
    if (!lookCache.has(bytes)) {
      const doc = await getDocumentXmlDom(bytes).catch(() => null);
      lookCache.set(bytes, doc ? collectParagraphElements(doc.documentElement, "all").map((p) => {
        const count = (...tags) => tags.reduce((n, tag) => n + p.getElementsByTagNameNS(W_NS, tag).length, 0);
        return { fmt: `${rlCanonProps(rlKid(p, "pPr"), NO_REL)}|${rlCanonInline(p, NO_REL, true)}`, images: count("drawing", "pict"), notes: count("footnoteReference", "endnoteReference") };
      }) : []);
    }
    return lookCache.get(bytes);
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
  let markTimer = 0;
  function scheduleMarks() {
    clearTimeout(markTimer);
    markTimer = setTimeout(paintMarks, 350);
  }
  async function paintMarks() {
    if (!state.on || !state.baseKeys) return;
    const serial = dwbDocSerial;
    const [was, now] = await Promise.all([looks(state.baseline), looks(originalFileBytes)]);
    if (!state.on || !state.baseKeys || serial !== dwbDocSerial) return;
    const host = docCanvasEl?.querySelector(".docx-preview-host");
    const paras = host ? collectPreviewParagraphElements(host) : [];
    if (!window.DwbWasm?.isReady?.() && (paras.length + 1) * (state.baseKeys.length + 1) > 6_000_000) return; // bardzo długi dokument — bez pasków (gdy brak WASM)
    const keys = paras.map((p) => previewRunsToPlainText(extractRunsFromPreviewParagraph(p)));
    // nic jeszcze nie zmienione: tekst „przed” bierzemy z ekranu — akapit z twardym podziałem strony
    // rysuje się w dwóch kawałkach i wyglądał na zmieniony od razu po włączeniu
    const typed = new Set(collectInlineParagraphEdits().map((e) => e.index));
    const touched = originalFileBytes !== state.baseline || typed.size > 0;
    if (!touched && keys.length === state.baseKeys.length) state.baseKeys = keys;
    const baseKeys = state.baseKeys;
    const rows = rlAlign(baseKeys, keys);
    clearMarks();
    let changed = 0, gapNext = false, removedText = [];
    const live = [];
    rows.forEach((r) => {
      if (r.kind === "removed") { gapNext = true; changed++; removedText.push(baseKeys[r.o] ?? ""); return; }
      const p = r.n != null ? paras[r.n] : null;
      if (!p) return;
      const a = r.o != null ? was[r.o] : null, b = now.length === paras.length ? now[r.n] : null;
      // ten sam akapit w pliku, tylko narysowany w kawałkach (twardy podział strony) — to nie zmiana
      if (r.kind === "changed" && a && b && a.fmt === b.fmt && !typed.has(r.n)) r.kind = "same";
      const lost = [];
      if (a && b && a.images > b.images) lost.push({ at: 0, text: t("trackLostImage") });
      if (a && b && a.notes > b.notes) lost.push({ at: 0, text: t("trackLostNote") });
      const look = r.kind === "same" && !lost.length && a && b && a.fmt !== b.fmt;
      if (r.kind === "changed" || r.kind === "added" || lost.length || look) {
        p.classList.add("dwb-tracked");
        changed++;
        const d = r.kind === "added" ? { ins: keys[r.n] ? [{ start: 0, end: keys[r.n].length }] : [], dels: [], added: true } : r.kind === "same" ? { ins: [], dels: [] } : liveDiff(baseKeys[r.o] ?? "", keys[r.n]);
        live.push({ n: r.n, p, ...d, dels: [...d.dels, ...lost], look });
      }
      if (gapNext) {
        p.classList.add("dwb-tracked-gap");
        live.push({ n: r.n, p, ins: [], dels: removedText.filter((x) => x.trim()).map((text) => ({ at: 0, text, para: true })) });
        gapNext = false;
        removedText = [];
      }
    });
    if (gapNext && paras.length) { // usunięty koniec dokumentu — przy ostatnim akapicie
      const n = paras.length - 1;
      paras[n].classList.add("dwb-tracked-gap");
      live.push({ n, p: paras[n], ins: [], dels: removedText.filter((x) => x.trim()).map((text) => ({ at: keys[n].length, text, para: true })) });
    }
    state.live = live;
    if (touched) askAuthorSoon();
    docCanvasEl?.querySelectorAll("p.dwb-tracked").forEach(placeBar);
    setInfo(t("trackOnInfo", { name: author(), n: changed }));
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
    state.on = false; state.baseline = null; state.baseKeys = null; state.author = "";
    if (restore?.baseline) return resume(restore);
    sync();
    if (!originalFileBytes) return;
    const serial = dwbDocSerial;
    try {
      const zip = await JSZip.loadAsync(originalFileBytes);
      const f = zip.file("word/settings.xml");
      const s = f ? new DOMParser().parseFromString(await f.async("string"), "application/xml") : null;
      const el = /** @type {Element | undefined} */ (s && Array.from(s.documentElement.childNodes).find((n) => n.nodeType === 1 && /** @type {Element} */ (n).localName === "trackRevisions"));
      const val = el && (el.getAttributeNS(W_NS, "val") || el.getAttribute("w:val") || "");
      if (el && !/^(0|false|off)$/i.test(val || "") && serial === dwbDocSerial) {
        if (await start({ silent: true })) toast(t("trackAutoOn"), "info");
      }
    } catch (_) {}
  }
  // Stan śledzenia wraca (karta, szkic, Cofnij / Ponów). null = Sugerowanie wyłączone.
  async function resume(track) {
    if (!track?.baseline) {
      state.on = false; state.baseline = null; state.baseKeys = null;
      sync();
      return;
    }
    if (state.on && state.baseline === track.baseline) { scheduleMarks(); return; }
    window.DwbWasm?.preload?.();
    // od razu (zapis tuż po przełączeniu karty też ma poprawki); klucze pasków — w tle
    state.baseline = track.baseline;
    state.author = track.author || "";
    state.on = true;
    sync();
    const keys = await baselineKeys(track.baseline);
    if (state.baseline === track.baseline) { state.baseKeys = keys; scheduleMarks(); }
  }
  // Plik „przed” i autor: do karty, szkicu i kroku Cofnij
  function snapshot() { return state.on && state.baseline ? { baseline: state.baseline, author: state.author } : state.baking; }

  function init() {
    document.addEventListener("dwb:doc-replaced", () => { // śledzenie poprzedniego dokumentu (karta ma już swoją kopię)
      state.on = false; state.baseline = null; state.baseKeys = null; state.baking = null;
    });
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

  return { init, start, stop, toggle, suggest, bake, bytesForDisk, mirrorRevisions, onDocumentLoaded, snapshot, scheduleMarks, resume, refuse, warnUntracked, liveChanges: () => (state.on ? state.live || [] : []), author, isOn: () => state.on, _state: state, _liveDiff: liveDiff };
})();

document.addEventListener("DOMContentLoaded", () => dwbTrack.init());
