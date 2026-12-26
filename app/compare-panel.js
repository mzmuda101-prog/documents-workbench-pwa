// @ts-check
// Local, read-only counterpart of Word's Compare Documents.  The opened document is the
// current side; a picked .docx is the reference side.  Nothing is uploaded or patched.
// Which side is newer is the user's choice (#compareNewer, like Word's original → revised):
// „Dodane” always means text of the newer version, „Usunięte” — of the older one.

const compareFileEl = /** @type {HTMLInputElement | null} */ (document.getElementById("compareFile"));
const compareRunBtn = /** @type {HTMLButtonElement | null} */ (document.getElementById("compareRunBtn"));
const compareStatusEl = document.getElementById("compareStatus");
const compareSummaryEl = document.getElementById("compareSummary");
const compareResultsEl = document.getElementById("compareResults");
const compareNewerEl = document.getElementById("compareNewer");
const compareRedlineBtn = /** @type {HTMLButtonElement | null} */ (document.getElementById("compareRedlineBtn"));
const COMPARE_RENDER_LIMIT = 220;
let compareLast = null; // { current, reference, rows } — wyrównanie po stronie „otwarty = nowszy”
function compareNewerSide() {
  return /** @type {HTMLElement | null} */ (compareNewerEl?.querySelector("button.is-on"))?.dataset.newer === "reference" ? "reference" : "current";
}

function compareSetStatus(message) { if (compareStatusEl) compareStatusEl.textContent = message || ""; }
function compareCell(label, value, tone) {
  const el = document.createElement("div"); el.className = `compare-cell ${tone || ""}`;
  el.append(Object.assign(document.createElement("strong"), { textContent: value }), Object.assign(document.createElement("span"), { textContent: label }));
  return el;
}
function compareTextLine(text, kind) {
  const el = document.createElement("div"); el.className = `compare-line compare-${kind}`;
  el.textContent = text; return el;
}
function compareChangedLine(before, after) {
  const el = document.createElement("div"); el.className = "compare-line compare-changed";
  dwbCompareWords(before, after).forEach((part) => {
    const node = document.createElement(part.kind === "same" ? "span" : "mark");
    node.className = `compare-word compare-${part.kind}`; node.textContent = part.text; el.append(node);
  });
  return el;
}

function renderComparison(current, reference, result) {
  compareSummaryEl?.replaceChildren(); compareResultsEl?.replaceChildren();
  const counts = result.rows.reduce((out, r) => { out[r.kind] = (out[r.kind] || 0) + 1; return out; }, {});
  compareSummaryEl?.append(
    compareCell(t("compareAdded"), String(counts.added || 0), "added"),
    compareCell(t("compareRemoved"), String(counts.removed || 0), "removed"),
    compareCell(t("compareChanged"), String(counts.changed || 0), "changed")
  );
  const shown = result.rows.filter((r) => r.kind !== "same");
  if (!shown.length) {
    compareResultsEl?.append(Object.assign(document.createElement("p"), { className: "hint", textContent: t("compareSame") }));
    return;
  }
  // starsza → nowsza: przy „nowszy = drugi plik” zmiana idzie od otwartego do drugiego
  const newerIsCurrent = compareNewerSide() === "current";
  const textOf = (row, side) => (side === "current" ? current[row.left] : reference[row.right]);
  shown.slice(0, COMPARE_RENDER_LIMIT).forEach((row) => {
    const item = document.createElement("article"); item.className = `compare-item compare-item-${row.kind}`;
    item.append(Object.assign(document.createElement("span"), { className: "compare-kind", textContent: t(`compareKind${row.kind[0].toUpperCase()}${row.kind.slice(1)}`) }));
    if (row.kind === "changed") item.append(newerIsCurrent ? compareChangedLine(reference[row.right], current[row.left]) : compareChangedLine(current[row.left], reference[row.right]));
    else item.append(compareTextLine(textOf(row, row.side), row.kind));
    compareResultsEl?.append(item);
  });
  if (shown.length > COMPARE_RENDER_LIMIT) compareResultsEl?.append(Object.assign(document.createElement("p"), { className: "hint", textContent: t("compareTruncated", { shown: COMPARE_RENDER_LIMIT, total: shown.length }) }));
}

async function runDocumentComparison() {
  if (!originalFileBytes) { compareSetStatus(t("noFileToSave")); return; }
  const file = compareFileEl?.files?.[0];
  if (!file) { compareSetStatus(t("comparePickFile")); return; }
  if (!/\.docx$/i.test(file.name)) { compareSetStatus(t("compareBadFile")); return; }
  compareRunBtn.disabled = true; compareSetStatus(t("compareWorking"));
  try {
    // Include local, unsaved edits without mutating app state or the original package.
    const name = currentFileName;
    const serial = dwbDocSerial;
    let lock = dwbPass.lock(); // „Dokument z poprawkami” ma treść obu plików, więc dostaje hasło
    const source = await buildDocumentForSave();
    if (docMoved(serial)) { compareSetStatus(""); return; } // treść byłaby z innego pliku niż hasło
    let refBytes = new Uint8Array(await file.arrayBuffer());
    const notDocx = notDocxReason(refBytes);
    if (notDocx === "docxPassword") {
      compareSetStatus("");
      const opened = await dwbPass.unlock(refBytes, file.name, compareSetStatus, { docBound: true });
      if (docMoved(serial) || !opened) return;
      refBytes = opened.bytes;
      lock ||= opened.lock;
      compareSetStatus(t("compareWorking"));
    } else if (notDocx) { compareSetStatus(t(notDocx)); return; }
    const [current, reference] = await Promise.all([dwbCompareParagraphs(source), dwbCompareParagraphs(refBytes)]);
    if (lock && docMoved(serial)) { compareSetStatus(""); return; }
    const result = dwbCompareAlign(current, reference);
    compareLast = { current, reference, result, source, refBytes, name, refName: file.name, lock };
    renderCompareLast();
  } catch (err) {
    compareSetStatus(t("compareFailed"));
  } finally { compareRunBtn.disabled = false; }
}

// „Porównaj” przy poprzedniej wersji (doc-versions.js): plik wskazany za użytkownika; newer = która strona jest nowsza
async function compareWithFile(file, newer) {
  const dt = new DataTransfer();
  dt.items.add(file);
  compareFileEl.files = dt.files;
  /** @type {HTMLElement | null} */ (compareNewerEl?.querySelector(`button[data-newer="${newer}"]`))?.click();
  await runDocumentComparison();
}

// Alignment names additions relative to its right side (the picked reference): „added” = only in
// the open document. Each one-sided row remembers its side; the kind follows the chosen direction.
function renderCompareLast() {
  if (!compareLast) return;
  const { current, reference, result } = compareLast;
  const newer = compareNewerSide();
  const rows = result.rows.map((row) => {
    if (row.kind !== "added" && row.kind !== "removed") return row;
    const side = row.kind === "added" ? "reference" : "current";
    return { ...row, side, kind: side === newer ? "added" : "removed" };
  });
  renderComparison(current, reference, { ...result, rows });
  renderCompareDescription(current, reference, rows, newer);
  if (compareRedlineBtn) compareRedlineBtn.hidden = !rows.some((r) => r.kind !== "same");
  compareSetStatus(t(result.approximate ? "compareDoneApprox" : "compareDone", { current: current.length, reference: reference.length }));
}

// ── Opis zmian (compare-describe.js) ─────────────────────────────────────────
const compareDescribeEl = document.getElementById("compareDescribe");
const compareDescribeBodyEl = document.getElementById("compareDescribeBody");
const compareDescribeAiEl = document.getElementById("compareDescribeAi");
const compareDescribeCopyBtn = document.getElementById("compareDescribeCopy");
const compareDescribeAiBtn = /** @type {HTMLButtonElement | null} */ (document.getElementById("compareDescribeAiBtn"));
let compareDescribeText = "";

function renderCompareDescription(current, reference, rows, newer) {
  if (!compareDescribeEl || typeof dwbDescribeChanges !== "function") return;
  // wiersze w kierunku starsza → nowsza: o = akapit starszej, n = akapit nowszej
  const newerIsCurrent = newer === "current";
  const older = newerIsCurrent ? reference : current;
  const newerTexts = newerIsCurrent ? current : reference;
  const oriented = rows.map((r) => {
    const curIdx = r.left, refIdx = r.right;
    if (r.kind === "changed" || r.kind === "same") return { kind: r.kind, o: newerIsCurrent ? refIdx : curIdx, n: newerIsCurrent ? curIdx : refIdx };
    const idx = r.side === "current" ? curIdx : refIdx;
    return r.kind === "added" ? { kind: "added", n: idx } : { kind: "removed", o: idx };
  });
  const desc = dwbDescribeChanges(older, newerTexts, oriented);
  const total = desc.stats.changed + desc.stats.added + desc.stats.removed;
  compareDescribeEl.hidden = !total;
  compareDescribeAiEl.hidden = true;
  compareDescribeAiEl.replaceChildren();
  if (!total) return;
  compareDescribeText = dwbDescribeText(desc);
  compareDescribeBodyEl.replaceChildren();
  compareDescribeBodyEl.append(Object.assign(document.createElement("p"), { className: "compare-describe-stats", textContent: t("describeStats", desc.stats) }));
  const group = (title, items, fmt, cls) => {
    if (!items.length) return;
    compareDescribeBodyEl.append(Object.assign(document.createElement("h4"), { textContent: title }));
    const ul = document.createElement("ul");
    ul.className = `compare-describe-list ${cls || ""}`;
    items.slice(0, DWB_DESCRIBE_MAX).forEach((it) => ul.append(Object.assign(document.createElement("li"), { textContent: fmt(it) })));
    if (items.length > DWB_DESCRIBE_MAX) ul.append(Object.assign(document.createElement("li"), { className: "hint", textContent: t("describeMore", { n: items.length - DWB_DESCRIBE_MAX }) }));
    compareDescribeBodyEl.append(ul);
  };
  group(t("describeNumbers"), desc.numbers, dwbDescribePairText, "is-numbers");
  group(t("describeWording"), desc.wording, dwbDescribePairText);
  group(t("describeAddedTitle"), desc.added, (it) => `„${it.text}”`);
  group(t("describeRemovedTitle"), desc.removed, (it) => `„${it.text}”`);
}

compareDescribeCopyBtn?.addEventListener("click", async () => {
  const text = [compareDescribeAiEl?.hidden ? "" : compareDescribeAiEl.dataset.text || "", compareDescribeText].filter(Boolean).join("\n\n");
  try { await navigator.clipboard.writeText(text); toast(t("describeCopied"), "success"); }
  catch (_) { toast(t("describeCopyFailed"), "warning"); }
});

compareDescribeAiBtn?.addEventListener("click", async () => {
  if (!compareDescribeText || typeof LocalAI === "undefined") return;
  if (!(await LocalAI.ensure({ reason: t("describeAiReason") }))) return;
  compareDescribeAiBtn.disabled = true;
  compareDescribeAiEl.hidden = false;
  compareDescribeAiEl.replaceChildren();
  const badge = Object.assign(document.createElement("span"), { className: "ai-badge", textContent: t("aiBadge") });
  const body = Object.assign(document.createElement("p"), { className: "compare-describe-ai-text" });
  compareDescribeAiEl.append(badge, body);
  try {
    const { text, check } = await dwbDescribeWithAi(compareDescribeText, { onPartial: (s) => { body.textContent = s; } });
    if (!check.ok) {
      body.textContent = t("describeAiRejected", { nums: check.unknown.join(", ") });
      body.classList.add("is-rejected");
      compareDescribeAiEl.dataset.text = "";
    } else {
      body.textContent = text;
      compareDescribeAiEl.dataset.text = text;
    }
  } catch (err) {
    body.textContent = t("aiFailed", { msg: err.message || err });
  } finally { compareDescribeAiBtn.disabled = false; }
});

// Dokument z poprawkami (w:ins / w:del) — starsza → nowsza, w nowej karcie: przegląd w Recenzji
// (Akceptuj/Odrzuć), zapis jak zwykłego pliku. Żaden z porównywanych plików się nie zmienia.
async function createRedlineDocument() {
  if (!compareLast?.source || !compareLast?.refBytes) return;
  compareRedlineBtn.disabled = true;
  compareSetStatus(t("compareRedlineWorking"));
  try {
    const newerIsCurrent = compareNewerSide() === "current";
    const older = newerIsCurrent ? compareLast.refBytes : compareLast.source;
    const newer = newerIsCurrent ? compareLast.source : compareLast.refBytes;
    let author = "";
    try { author = localStorage.getItem("dwb.authorName") || ""; } catch (_) {}
    const { lock } = compareLast;
    const { bytes, stats, untracked } = await dwbRedline(older, newer, { author: author || t("compareRedlineAuthor") });
    const base = ((newerIsCurrent ? compareLast.name : compareLast.refName) || "dokument").replace(/\.docx$/i, "");
    const name = `${base} (${t("compareRedlineSuffix")}).docx`;
    const ok = await openDocumentFiles([{ file: new File([bytes], name, { type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document" }), fresh: true, lock }]);
    if (ok && untracked) dwbTrack.warnUntracked(untracked); // coś nie wróci po „Odrzuć” — człowiek ma to wiedzieć
    compareSetStatus(ok ? t("compareRedlineDone", { n: stats.changed + stats.added + stats.removed }) : t("compareFailed"));
  } catch (err) {
    log(`Porównanie: ${err.message || err}`, "error");
    compareSetStatus(t("compareFailed"));
  } finally { compareRedlineBtn.disabled = false; }
}

// Wynik z pliku z hasłem trzyma jego treść i hasło, więc znika razem z dokumentem
document.addEventListener("dwb:doc-replaced", () => {
  if (!compareLast?.lock) return;
  compareLast = null;
  compareDescribeText = "";
  [compareSummaryEl, compareResultsEl, compareDescribeBodyEl, compareDescribeAiEl].forEach((el) => el?.replaceChildren());
  if (compareDescribeEl) compareDescribeEl.hidden = true;
  if (compareRedlineBtn) compareRedlineBtn.hidden = true;
  compareSetStatus("");
});

compareRunBtn?.addEventListener("click", runDocumentComparison);
compareRedlineBtn?.addEventListener("click", createRedlineDocument);
compareNewerEl?.addEventListener("click", (e) => {
  const b = /** @type {Element | null} */ (e.target)?.closest("button[data-newer]");
  if (!b || b.classList.contains("is-on")) return;
  compareNewerEl.querySelectorAll("button[data-newer]").forEach((x) => { const on = x === b; x.classList.toggle("is-on", on); x.setAttribute("aria-checked", String(on)); });
  renderCompareLast();
});
