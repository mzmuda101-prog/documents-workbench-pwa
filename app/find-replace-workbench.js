// Znajdź i zamień v2 — trafienia liczone z PLIKU (ten sam silnik co zamiana, docx-patch.js),
// podświetlane dokładnie (samo trafienie, nie cały akapit), opcje: wielkość liter, całe
// słowa, wyrażenia ($1 w zamianie), tylko nagłówki sekcji, też nagłówki/stopki/przypisy;
// historia ostatnich fraz.

let frMatches = []; // [{ paraIndex, occurrence, start, end, text, context, el }]
let frScannedFind = ""; // fraza, dla której są frMatches — ↑↓ po zmianie frazy szukają od nowa
let frActiveIndex = -1;
let frJumpFrom = null; // miejsce kursora w tekście w chwili przejścia do trafienia
const frCaretMark = () => [lastDocCaret?.range.startContainer, lastDocCaret?.range.startOffset];
// Trafienie, przy którym jest teraz użytkownik. Kursor postawiony potem gdzie indziej = już go tam nie ma
// (trafienie zostaje podświetlone, ale Esc z pola Szukaj ma wtedy wrócić do kursora).
function frJumpedMatch() {
  const at = frCaretMark();
  return frJumpFrom && frJumpFrom[0] === at[0] && frJumpFrom[1] === at[1] ? frMatches[frActiveIndex] || null : null;
}
let frOtherCount = 0; // trafienia poza treścią (nagłówki, stopki, przypisy)

const frReplaceEl = /** @type {HTMLInputElement | null} */ (document.getElementById("frReplace"));
const frRegexEl = /** @type {HTMLInputElement | null} */ (document.getElementById("frRegex"));
const frMatchCaseEl = /** @type {HTMLInputElement | null} */ (document.getElementById("frMatchCase"));
const frWholeWordEl = /** @type {HTMLInputElement | null} */ (document.getElementById("frWholeWord"));
const frOtherPartsEl = /** @type {HTMLInputElement | null} */ (document.getElementById("frOtherParts"));
const frPrevBtn = document.getElementById("frPrevBtn");
const frNextBtn = document.getElementById("frNextBtn");
const frScanBtn = document.getElementById("frScanBtn");
const frReplaceOneBtn = document.getElementById("frReplaceOneBtn");
const frReplaceAllBtn = document.getElementById("frReplaceAllBtn");
const frPreviewEl = document.getElementById("frPreview");
const frStatusEl = document.getElementById("frStatus");

const FR_HISTORY_KEY = "documents-workbench-fr-history";
const FR_HISTORY_MAX = 10;
const FR_LIST_MAX = 60;
const FR_HIGHLIGHT_MAX = 3000;
const frHighlightApi = typeof CSS !== "undefined" && CSS.highlights && typeof Highlight === "function";

function buildFrEdit() {
  return {
    op: "replace",
    // same spacje zostają (Word: „  ” → „ ” sprząta podwójne spacje); inaczej bez spacji na brzegach
    find: (searchQueryEl?.value || "").trim() || (searchQueryEl?.value || ""),
    replace: frReplaceEl?.value ?? "",
    regex: !!frRegexEl?.checked,
    matchCase: !!frMatchCaseEl?.checked,
    wholeWord: !!frWholeWordEl?.checked,
    scope: searchScopeEl?.value === "headings" ? "headings" : "all",
    otherParts: !!frOtherPartsEl?.checked,
    wordLike: true, // reguły szukania Worda (cudzysłowy, twarda spacja, całe wyrazy, wielkość liter zamiany)
  };
}

function validateFrFind(edit) {
  if (!edit.find) return { ok: false, err: "editErrNoFind" };
  if (!buildFindRegex(edit)) return { ok: false, err: "editErrBadRegex" };
  return { ok: true };
}

// ── historia fraz (lokalnie, podpowiedzi w polach) ────────────────────────────
function frLoadHistory() {
  try {
    const h = JSON.parse(localStorage.getItem(FR_HISTORY_KEY) || "{}");
    return { find: Array.isArray(h.find) ? h.find : [], replace: Array.isArray(h.replace) ? h.replace : [] };
  } catch (_) { return { find: [], replace: [] }; }
}
function frRemember(kind, value) {
  const v = String(value || "").trim();
  if (!v || dwbPass.lock()) return; // frazy z dokumentu z hasłem nie zostają na urządzeniu
  const h = frLoadHistory();
  h[kind] = [v, ...h[kind].filter((x) => x !== v)].slice(0, FR_HISTORY_MAX);
  try { localStorage.setItem(FR_HISTORY_KEY, JSON.stringify(h)); } catch (_) { /* prywatne okno */ }
  frRenderHistory();
}
function frRenderHistory() {
  const h = frLoadHistory();
  [["frFindHistory", h.find, searchQueryEl], ["frReplaceHistory", h.replace, frReplaceEl]].forEach(([id, list, input]) => {
    let dl = document.getElementById(id);
    if (!dl) {
      dl = document.createElement("datalist");
      dl.id = id;
      document.body.appendChild(dl);
      input?.setAttribute("list", id);
    }
    dl.replaceChildren(...list.map((v) => Object.assign(document.createElement("option"), { value: v })));
  });
}

// ── podświetlenie ────────────────────────────────────────────────────────────
function clearFrHighlights() {
  docCanvasEl?.querySelectorAll(".search-hit").forEach((el) => {
    el.classList.remove("search-hit", "search-hit-active");
  });
  if (frHighlightApi) { CSS.highlights.delete("dwb-find"); CSS.highlights.delete("dwb-find-active"); }
  rootEl.classList.remove("find-precise");
}

// Zakres DOM trafienia: szukamy w tekście akapitu z podglądu tym samym wyrażeniem i bierzemy
// to samo wystąpienie. Gdy podgląd ma inny tekst niż plik (np. numer przypisu) — null,
// wtedy podświetlamy cały akapit.
function frDomRange(match, re) {
  const el = match.el;
  if (!el) return null;
  const raw = el.textContent || "";
  // Miękki dywiz (U+00AD z <w:softHyphen/>) w DOM jest niewidoczny w szukaniu jak w Wordzie:
  // dopasowujemy bez niego, a zakres podświetlenia mapujemy z powrotem na surowe przesunięcia DOM.
  let text = raw;
  let posMap = null;
  if (raw.includes("\u00ad")) {
    posMap = [];
    let stripped = "";
    for (let i = 0; i < raw.length; i++) {
      if (raw[i] === "\u00ad") continue;
      posMap.push(i);
      stripped += raw[i];
    }
    text = stripped;
  }
  const dom = findAllMatches(text, re);
  let hit = dom[match.occurrence];
  if (!hit || text.slice(hit.start, hit.end) !== match.text) hit = dom.find((d) => text.slice(d.start, d.end) === match.text && Math.abs(d.start - match.start) < 8);
  if (!hit) return null;
  const hitStart = posMap ? posMap[hit.start] : hit.start;
  const hitEnd = posMap ? posMap[hit.end - 1] + 1 : hit.end;
  const range = document.createRange();
  let pos = 0;
  let startSet = false;
  const walker = document.createTreeWalker(el, NodeFilter.SHOW_TEXT);
  let n = walker.nextNode();
  while (n) {
    const len = n.textContent.length;
    if (!startSet && hitStart < pos + len) { range.setStart(n, hitStart - pos); startSet = true; }
    if (startSet && hitEnd <= pos + len) { range.setEnd(n, hitEnd - pos); return range; }
    pos += len;
    n = walker.nextNode();
  }
  return null;
}

function paintFrHighlights() {
  clearFrHighlights();
  if (!frMatches.length) return;
  const re = buildFindRegex(buildFrEdit());
  if (frHighlightApi && re) {
    const all = new Highlight();
    frMatches.slice(0, FR_HIGHLIGHT_MAX).forEach((m) => {
      m.range = frDomRange(m, re);
      if (m.range) all.add(m.range);
      else m.el?.classList.add("search-hit");
    });
    CSS.highlights.set("dwb-find", all);
    rootEl.classList.add("find-precise");
  } else {
    frMatches.forEach((m) => m.el?.classList.add("search-hit"));
  }
}

// opts.scroll === false — zaznacz bez przewijania (odświeżenie po zmianie dokumentu)
function focusFrMatch(index, opts = {}) {
  if (!frMatches.length) return;
  const scroll = opts.scroll !== false;
  const i = ((index % frMatches.length) + frMatches.length) % frMatches.length;
  docCanvasEl?.querySelectorAll(".search-hit-active").forEach((el) => el.classList.remove("search-hit-active"));
  frActiveIndex = i;
  activeSearchIndex = i;
  if (scroll) frJumpFrom = frCaretMark();
  searchMatches = frMatches.map((m) => m.el);
  const m = frMatches[i];
  if (frHighlightApi && m.range) {
    CSS.highlights.set("dwb-find-active", new Highlight(m.range));
    const r = m.range.getBoundingClientRect();
    const vr = docViewportEl.getBoundingClientRect();
    if (scroll && (r.top < vr.top + 40 || r.bottom > vr.bottom - 40)) {
      docViewportEl.scrollTo({ top: docViewportEl.scrollTop + r.top - vr.top - vr.height / 2, behavior: "auto" });
    }
  } else {
    if (frHighlightApi) CSS.highlights.delete("dwb-find-active");
    m.el?.classList.add("search-hit", "search-hit-active");
    if (scroll) m.el?.scrollIntoView({ behavior: "auto", block: "center" });
  }
  frPreviewEl?.querySelectorAll(".fr-preview-item").forEach((/** @type {HTMLElement} */ b) => b.classList.toggle("is-active", Number(b.dataset.index) === i));
  syncFrStatus();
  if (searchCountEl) searchCountEl.textContent = frStatusEl ? "" : t("searchMatches", { count: frMatches.length });
}

// ── lista trafień z kontekstem ───────────────────────────────────────────────
function renderFrPreview() {
  if (!frPreviewEl) return;
  frPreviewEl.replaceChildren();
  if (!frMatches.length) return;
  const list = document.createElement("div");
  list.className = "fr-preview-list";
  frMatches.slice(0, FR_LIST_MAX).forEach((m, i) => {
    const row = document.createElement("button");
    row.type = "button";
    row.className = "fr-preview-item";
    row.dataset.index = String(i);
    const snip = document.createElement("span");
    snip.className = "fr-preview-snippet";
    const a = Math.max(0, m.start - 32);
    const b = Math.min(m.context.length, m.end + 40);
    const mark = document.createElement("mark");
    mark.textContent = m.text;
    snip.append(`${a > 0 ? "…" : ""}${m.context.slice(a, m.start)}`, mark, `${m.context.slice(m.end, b)}${b < m.context.length ? "…" : ""}`);
    row.append(snip);
    row.addEventListener("click", () => focusFrMatch(i));
    list.appendChild(row);
  });
  if (frMatches.length > FR_LIST_MAX) {
    const more = document.createElement("p");
    more.className = "hint";
    more.textContent = t("frListMore", { count: frMatches.length - FR_LIST_MAX });
    list.appendChild(more);
  }
  frPreviewEl.appendChild(list);
}

function syncFrStatus() {
  if (typeof appFrame !== "undefined") appFrame.syncPanelCounts(); // licznik na pasku i przy sekcji
  if (!frStatusEl) return;
  const parts = [];
  if (frMatches.length) parts.push(t("frMatchPos", { pos: frActiveIndex >= 0 ? frActiveIndex + 1 : 0, total: frMatches.length }));
  else if (searchQueryEl?.value.trim()) parts.push(t("searchNoMatches"));
  if (frOtherCount) parts.push(t(frOtherPartsEl?.checked ? "frOtherFoundOn" : "frOtherFoundOff", { count: frOtherCount }));
  frStatusEl.textContent = parts.join(" · ");
}

// opts.keepView — odświeżenie wyników po zmianie dokumentu (przerysowanie, łatka akapitów): to samo
// trafienie co przed zmianą, bez przewijania. Dawniej skok do pierwszego trafienia przewijał dokument
// płynnie po każdej zmianie formatu przy wpisanym szukaniu (i zamykał otwarte okienka).
async function runFindReplaceScan(opts = {}) {
  const prevActive = frActiveIndex;
  clearFrHighlights();
  frMatches = [];
  frActiveIndex = -1;
  frOtherCount = 0;
  searchMatches = [];
  activeSearchIndex = -1;
  if (frPreviewEl) frPreviewEl.replaceChildren();

  const edit = buildFrEdit();
  const valid = validateFrFind(edit);
  if (!valid.ok || !originalFileBytes) {
    if (searchCountEl) searchCountEl.textContent = "";
    syncFrStatus();
    if (edit.find && !valid.ok) toast(t(valid.err), "warning");
    return;
  }
  const serial = dwbDocSerial;
  await ensureDocLibs(false);
  // Tekst wpisany w podglądzie, a jeszcze nie w pliku: te akapity liczymy z podglądu.
  // (Scalanie z plikiem przed każdym szukaniem kosztowało ~1 s przy dużym dokumencie;
  // zamiana i tak scala najpierw — applyDocumentEdit — więc numeracja się zgadza.)
  // plik i tekst z podglądu z tej samej chwili (Enter w kolejce przesunąłby numerację akapitów)
  const read = async () => {
    const pending = typeof collectInlineParagraphEdits === "function" ? collectInlineParagraphEdits() : [];
    return { pending, bytes: originalFileBytes };
  };
  const snap = typeof withQuietFile === "function" ? await withQuietFile(read) : await read();
  const override = new Map(snap.pending.filter((e) => !e.note).map((e) => [e.index, previewRunsToPlainText(e.runs).replace(/[\n\u00ad]/g, "")]));
  const doc = await getDocumentXmlDom(snap.bytes);
  if (docMoved(serial, false)) return; // po otwarciu pliku szukanie rusza od nowa samo
  const paras = docBodyParagraphs(docCanvasEl);
  frMatches = doc ? scanFindMatchesInDoc(doc, edit, edit.scope, override).map((m) => ({ ...m, el: paras[m.paraIndex] })) : [];
  const other = edit.scope === "all" ? await countInOtherParts(snap.bytes, edit) : 0;
  if (docMoved(serial, false)) return;
  frOtherCount = other;
  frRemember("find", edit.find);
  frScannedFind = edit.find;

  if (searchCountEl) searchCountEl.textContent = frStatusEl ? "" : (frMatches.length ? t("searchMatches", { count: frMatches.length }) : t("searchNoMatches"));
  paintFrHighlights();
  renderFrPreview();
  if (frMatches.length) focusFrMatch(opts.keepView ? Math.max(0, Math.min(prevActive, frMatches.length - 1)) : 0, { scroll: !opts.keepView });
  else syncFrStatus();
}

function runDocumentSearch(opts) {
  return runFindReplaceScan(opts);
}

function stepFrMatch(delta) {
  if (!frMatches.length || buildFrEdit().find !== frScannedFind) { runFindReplaceScan(); return; }
  focusFrMatch(frActiveIndex + delta);
}

async function replaceFrOne() {
  if (!originalFileBytes) { toast(t("noFileToSave"), "warning"); return; }
  const edit = buildFrEdit();
  const valid = validateFrFind(edit);
  if (!valid.ok) { toast(t(valid.err), "warning"); return; }
  const serial = dwbDocSerial;
  if (!frMatches.length) {
    await runFindReplaceScan();
    if (docMoved(serial) || !frMatches.length) return;
  }
  const idx = Math.max(0, frActiveIndex);
  const m = frMatches[idx];
  const count = await applyDocumentEdit(edit, { target: { paraIndex: m.paraIndex, occurrence: m.occurrence } });
  if (docMoved(serial)) return;
  if (count > 0) {
    frRemember("replace", edit.replace);
    toast(t("frReplacedOne"), "success");
    await runFindReplaceScan();
    if (frMatches.length && !docMoved(serial, false)) focusFrMatch(Math.min(idx, frMatches.length - 1)); // następne w kolejności
  } else toast(t("editNothing"), "info");
}

async function replaceFrAll() {
  if (!originalFileBytes) { toast(t("noFileToSave"), "warning"); return; }
  const edit = buildFrEdit();
  const valid = validateFrFind(edit);
  if (!valid.ok) { toast(t(valid.err), "warning"); return; }
  const serial = dwbDocSerial;
  if (!frMatches.length && !frOtherCount) await runFindReplaceScan();
  if (docMoved(serial)) return;
  const other = edit.otherParts ? frOtherCount : 0;
  const hits = frMatches.length + other;
  if (!hits) { toast(t("searchNoMatches"), "info"); return; }
  // Zamień wszystkie = jeden krok Cofnij: bez pytania przed, „Cofnij” w dymku (kontrakt UX §3, audyt D14)
  const count = await applyDocumentEdit(edit);
  if (docMoved(serial)) return;
  if (count > 0) {
    frRemember("replace", edit.replace);
    toastUndoable(t("frReplacedAll", { count }));
  } else toast(t("editNothing"), "info");
  await runFindReplaceScan();
}

function wireFindReplaceWorkbench() {
  document.addEventListener("dwb:doc-replaced", (e) => { // miejsca z poprzedniego dokumentu
    if (/** @type {CustomEvent} */ (e).detail?.locked && frReplaceEl) frReplaceEl.value = ""; // tekst z pliku z hasłem nie trafia do podpowiedzi przy następnym
    frMatches = []; frActiveIndex = -1; frOtherCount = 0;
    clearFrHighlights();
    frPreviewEl?.replaceChildren();
    syncFrStatus();
    if (frStatusEl) frStatusEl.textContent = ""; // nowy plik jeszcze nieprzeszukany, więc nie „Brak trafień”
  });
  frScanBtn?.addEventListener("click", () => {
    if (!buildFrEdit().find) toast(t("frErrNoFind"), "warning");
    runFindReplaceScan(); // także bez frazy: czyści stare trafienia
  });
  frPrevBtn?.addEventListener("click", () => stepFrMatch(-1));
  frNextBtn?.addEventListener("click", () => stepFrMatch(1));
  frReplaceOneBtn?.addEventListener("click", () => replaceFrOne());
  frReplaceAllBtn?.addEventListener("click", () => replaceFrAll());
  // zmiana opcji = od razu nowe trafienia (gdy jest czego szukać)
  [frMatchCaseEl, frWholeWordEl, frRegexEl, searchScopeEl].forEach((el) => el?.addEventListener("change", () => {
    if (searchQueryEl?.value.trim() && originalFileBytes) runFindReplaceScan();
  }));
  frOtherPartsEl?.addEventListener("change", syncFrStatus);
  searchQueryEl?.addEventListener("keydown", (e) => {
    if (e.key === "Enter") runFindReplaceScan();
    if (e.key === "F3") { e.preventDefault(); stepFrMatch(e.shiftKey ? -1 : 1); }
  });
  frRenderHistory();
}

wireFindReplaceWorkbench();
