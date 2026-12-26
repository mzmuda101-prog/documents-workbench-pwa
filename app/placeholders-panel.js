// @ts-check
// Placeholders panel — scan {{field}} tokens, form fill, apply to XML.

let placeholderScan = null;

const phScanBtn = document.getElementById("phScanBtn");
const phFillBtn = /** @type {HTMLButtonElement | null} */ (document.getElementById("phFillBtn"));
const phClearBtn = document.getElementById("phClearBtn");
const phScopeEl = /** @type {HTMLSelectElement | null} */ (document.getElementById("phScope"));
const phStatusEl = document.getElementById("placeholdersStatus") || document.getElementById("phStatus");
const phFormEl = document.getElementById("phForm");
const phInsertNameEl = /** @type {HTMLInputElement | null} */ (document.getElementById("phInsertName"));
const phExportBtn = document.getElementById("phExportBtn");
const phImportBtn = document.getElementById("phImportBtn");
const phImportFile = document.getElementById("phImportFile");
const phInsertBtn = document.getElementById("phInsertBtn");

function syncPlaceholderStatus() {
  if (typeof appFrame !== "undefined") appFrame.syncPanelCounts();
  if (!phStatusEl) return;
  if (!placeholderScan?.fields?.length) {
    phStatusEl.textContent = placeholderScan ? t("placeholdersNoFields") : "";
    return;
  }
  phStatusEl.textContent = t("placeholdersFound", {
    count: fmtNum(placeholderScan.fields.length),
    fw: countWord("fields", placeholderScan.fields.length),
    total: fmtNum(placeholderScan.total),
    ow: countWord("occurrences", placeholderScan.total),
  });
}

function renderPlaceholderForm() {
  if (!phFormEl) return;
  phFormEl.replaceChildren();
  if (!placeholderScan?.fields?.length) return;

  placeholderScan.fields.forEach((field) => {
    const label = document.createElement("label");
    label.className = "field";
    const title = document.createElement("span");
    title.textContent = `${t("placeholdersFieldLabel")}: ${placeholderFieldLabel(field.name)}`;
    const input = document.createElement("input");
    input.type = "text";
    input.dataset.phName = field.name;
    input.placeholder = field.samples[0]?.token || `{{${field.name}}}`;
    input.autocomplete = "off";
    input.disabled = field.blocked === field.count;
    label.append(title, input);
    phFormEl.appendChild(label);

    if (field.samples.length) {
      const hint = document.createElement("p");
      hint.className = "hint ph-field-hint";
      hint.textContent = `${field.count}× · ${field.samples.map((s) => s.token).join(", ")}`;
      phFormEl.appendChild(hint);
    }
    if (field.blocked) {
      const note = document.createElement("p");
      note.className = "hint ph-field-blocked";
      note.textContent = t("placeholdersBlocked", { n: field.blocked, total: field.count });
      phFormEl.appendChild(note);
    }
  });
}

function collectPlaceholderValues() {
  const values = {};
  /** @type {NodeListOf<HTMLInputElement> | undefined} */ (phFormEl?.querySelectorAll("input[data-ph-name]"))?.forEach((input) => {
    const name = input.dataset.phName;
    const val = input.value.trim();
    if (name && val) values[name] = val;
  });
  return values;
}

async function runPlaceholderScan() {
  if (!originalFileBytes) {
    toast(t("noFileToSave"), "error");
    return;
  }
  // tekst wpisany w podglądzie (np. właśnie wstawione {{pole}}) musi być w pliku, zanim go przeczytamy
  const serial = dwbDocSerial;
  if (typeof mergeInlineEditsIntoBytes === "function") await mergeInlineEditsIntoBytes();
  if (docMoved(serial)) return;
  const scan = await scanPlaceholders(originalFileBytes);
  if (docMoved(serial)) return;
  placeholderScan = scan;
  syncPlaceholderStatus();
  renderPlaceholderForm();
  if (phFillBtn) phFillBtn.disabled = !placeholderScan.fields.length;
}

// Pole wypełnione w tekście (field-fill.js), Cofnij, pisanie: lista w panelu idzie za dokumentem.
// Czyta kopię pliku z poprawkami z ekranu — sam dokument i kroki Cofnij zostają nietknięte.
let phRefreshTimer = 0;
let phStale = false;
// lista narysowana od nowa zabrałaby fokus i dalsze litery — czeka, aż pisanie w formularzu się skończy
const phFormBusy = () => !!phFormEl?.contains(document.activeElement);
function queuePlaceholderRefresh() {
  if (!placeholderScan) return;
  phStale = true;
  clearTimeout(phRefreshTimer);
  phRefreshTimer = setTimeout(refreshPlaceholderScan, 500);
}
async function refreshPlaceholderScan() {
  if (!placeholderScan || !phStale || !phScanBtn?.offsetParent) return; // schowany panel odświeży się po otwarciu
  if (phFormBusy()) return;
  if (dwbUndo.isBusy()) { queuePlaceholderRefresh(); return; }
  phStale = false;
  await waitInlineStructuralIdle();
  const base = originalFileBytes;
  if (!base) return;
  const edits = collectInlineParagraphEdits();
  const bytes = edits.length ? (await buildPatchedDocx(base, [{ op: "paragraphBatch", items: edits }])).bytes : base;
  const scan = await scanPlaceholders(bytes);
  if (phStale || base !== originalFileBytes || !placeholderScan) return; // w trakcie przyszła nowa zmiana
  if (phFormBusy()) { phStale = true; return; }
  const key = (s) => s.fields.map((f) => `${f.name}:${f.count}:${f.blocked}`).join("|");
  if (key(scan) === key(placeholderScan)) return;
  const values = collectPlaceholderValues();
  placeholderScan = scan;
  syncPlaceholderStatus();
  renderPlaceholderForm();
  /** @type {NodeListOf<HTMLInputElement> | undefined} */ (phFormEl?.querySelectorAll("input[data-ph-name]"))?.forEach((input) => {
    if (values[input.dataset.phName]) input.value = values[input.dataset.phName];
  });
  if (phFillBtn) phFillBtn.disabled = !scan.fields.length;
}

function clearPlaceholderPanel() {
  placeholderScan = null;
  syncPlaceholderStatus();
  if (phFormEl) phFormEl.replaceChildren();
  if (phFillBtn) phFillBtn.disabled = true;
}

async function applyPlaceholderFill() {
  if (!originalFileBytes || !placeholderScan?.fields?.length) return;
  const values = collectPlaceholderValues();
  const keys = Object.keys(values);
  if (!keys.length) {
    toast(t("placeholdersEmptyValues"), "error");
    return;
  }
  // jeden krok Cofnij — bez pytania przed, „Cofnij” w dymku (kontrakt UX §3)
  const scope = phScopeEl?.value || "all";
  const left = placeholderScan.fields.filter((f) => f.blocked && values[f.name]).map((f) => `{{${f.name}}}`).join(", ");
  const serial = dwbDocSerial;
  const count = await applyDocumentEdit({ op: "placeholderFill", values, scope, otherParts: scope === "all" });
  if (docMoved(serial)) return;
  if (count > 0) {
    toastUndoable(t("placeholdersApplied", { count }) + (left ? `. ${t("placeholdersLeft", { list: left })}` : ""));
    await runPlaceholderScan();
    if (typeof closeMobileSidebarIfOpen === "function") closeMobileSidebarIfOpen();
  } else {
    toast(t("editNothing"), "info");
  }
}

function insertPlaceholderAtCaret() {
  if (readOnlyMode) {
    toast(t("readModeOn"), "info");
    return;
  }
  const name = normalizePlaceholderName(phInsertNameEl?.value);
  if (!name) {
    toast(t("placeholdersInsertInvalid"), "error");
    return;
  }
  const p = restoreDocCaret(); // kliknięcie w pole/przycisk zabrało fokus — wracamy do kursora
  if (!p) {
    toast(t("snippetsInsertNoCaret"), "info");
    return;
  }
  const token = formatPlaceholderToken(name);
  const style = mergeRunStyles(getInheritedRunStyleAtCaret(p), currentTypingStyle());
  asUndoStep("undoOpInsert", () => {
    if (runStyleHasProps(style)) insertStyledTextAtCaret(token, style, p);
    else insertTextAtCaret(token);
  });
  onInlineParagraphInput();
  toast(t("placeholdersInserted", { token }), "success");
}

async function exportPlaceholderValues() {
  const values = collectPlaceholderValues();
  if (!Object.keys(values).length) { toast(t("placeholdersEmptyValues"), "error"); return; }
  if (dwbPass.lock() && !(await dwbPass.okPlain())) return;
  downloadJsonFile({ app: "documents-workbench", type: "placeholder-values", version: 1, values }, "wartosci-pol.json");
  toast(t("phExported", { count: Object.keys(values).length }), "success");
}

// Wartości z pliku trafiają do pól formularza (nie do dokumentu) — resztę robi „Wypełnij”.
async function importPlaceholderValues() {
  const serial = dwbDocSerial;
  const data = await pickJsonFile(phImportFile);
  if (data === null || docMoved(serial)) return;
  const values = data && data.type === "placeholder-values" && typeof data.values === "object" ? data.values : null;
  if (!values) { toast(t("importBadFile"), "error"); return; }
  if (!placeholderScan && originalFileBytes) await runPlaceholderScan();
  if (docMoved(serial)) return;
  let filled = 0;
  /** @type {NodeListOf<HTMLInputElement> | undefined} */ (phFormEl?.querySelectorAll("input[data-ph-name]"))?.forEach((input) => {
    const v = values[input.dataset.phName];
    if (v != null && String(v) !== "") { input.value = String(v); filled++; }
  });
  toast(t("phImported", { filled, total: Object.keys(values).length }), filled ? "success" : "info");
}

function wirePlaceholdersPanel() {
  phExportBtn?.addEventListener("click", exportPlaceholderValues);
  phImportBtn?.addEventListener("click", () => { importPlaceholderValues().catch(() => {}); });
  phScanBtn?.addEventListener("click", runPlaceholderScan);
  phFillBtn?.addEventListener("click", applyPlaceholderFill);
  phClearBtn?.addEventListener("click", clearPlaceholderPanel);
  phInsertBtn?.addEventListener("click", insertPlaceholderAtCaret);
  if (phFillBtn) phFillBtn.disabled = true;
  document.addEventListener("dwb:doc-replaced", clearPlaceholderPanel); // pola i wpisane wartości poprzedniego dokumentu
  document.addEventListener("dwb:dirty", queuePlaceholderRefresh);
  phFormEl?.addEventListener("focusout", () => { if (phStale) queuePlaceholderRefresh(); });
  if (phScanBtn) new IntersectionObserver((es) => { if (es.some((e) => e.isIntersecting)) refreshPlaceholderScan(); }).observe(phScanBtn);
}

wirePlaceholdersPanel();
