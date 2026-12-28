// @ts-check
// Metadata panel — read/edit docProps/core.xml (title, author, keywords).

const metaTitleEl = /** @type {HTMLInputElement | null} */ (document.getElementById("metaTitle"));
const metaCreatorEl = /** @type {HTMLInputElement | null} */ (document.getElementById("metaCreator"));
const metaSubjectEl = /** @type {HTMLInputElement | null} */ (document.getElementById("metaSubject"));
const metaKeywordsEl = /** @type {HTMLInputElement | null} */ (document.getElementById("metaKeywords"));
const metaDescriptionEl = /** @type {HTMLTextAreaElement | null} */ (document.getElementById("metaDescription"));
const metaReloadBtn = document.getElementById("metaReloadBtn");
const metaApplyBtn = document.getElementById("metaApplyBtn");
const metaScrubBtn = document.getElementById("metaScrubBtn");
const metaStatusEl = document.getElementById("metaStatus");

/** @type {Record<string, any> | null} */
let metadataBaseline = null;

function collectMetadataForm() {
  return {
    title: metaTitleEl?.value?.trim() ?? "",
    creator: metaCreatorEl?.value?.trim() ?? "",
    subject: metaSubjectEl?.value?.trim() ?? "",
    keywords: metaKeywordsEl?.value?.trim() ?? "",
    description: metaDescriptionEl?.value?.trim() ?? "",
  };
}

function metadataEquals(a, b) {
  if (!a || !b) return false;
  return a.title === b.title && a.creator === b.creator && (a.subject ?? "") === (b.subject ?? "") && a.keywords === b.keywords && (a.description ?? "") === (b.description ?? "");
}

function fillMetadataForm(data) {
  if (metaTitleEl) metaTitleEl.value = data?.title ?? "";
  if (metaCreatorEl) metaCreatorEl.value = data?.creator ?? "";
  if (metaSubjectEl) metaSubjectEl.value = data?.subject ?? "";
  if (metaKeywordsEl) metaKeywordsEl.value = data?.keywords ?? "";
  if (metaDescriptionEl) metaDescriptionEl.value = data?.description ?? "";
}

function syncMetadataStatus() {
  if (!metaStatusEl) return;
  if (!originalFileBytes) {
    metaStatusEl.textContent = "";
    return;
  }
  const current = collectMetadataForm();
  if (!metadataBaseline) {
    metaStatusEl.textContent = t("metadataHint");
    return;
  }
  metaStatusEl.textContent = metadataEquals(current, metadataBaseline)
    ? t("metadataSynced")
    : t("metadataDirty");
}

async function loadMetadataFromDocument() {
  if (!originalFileBytes) {
    metadataBaseline = null;
    fillMetadataForm({ title: "", creator: "", subject: "", keywords: "", description: "" });
    syncMetadataStatus();
    return;
  }
  const serial = dwbDocSerial;
  const data = await extractCoreMetadataFromDocx(originalFileBytes);
  if (docMoved(serial, false)) return; // starszy odczyt nie nadpisuje metadanych nowego dokumentu
  metadataBaseline = { ...data };
  fillMetadataForm(data);
  syncMetadataStatus();
}

async function applyMetadataEdit() {
  if (!originalFileBytes) {
    toast(t("noFileToSave"), "warning");
    return;
  }
  const fields = collectMetadataForm();
  if (metadataBaseline && metadataEquals(fields, metadataBaseline)) {
    toast(t("editNothing"), "info");
    return;
  }
  const serial = dwbDocSerial;
  const count = await applyDocumentEdit({ op: "coreMetadata", fields });
  if (docMoved(serial)) return;
  if (count > 0) {
    metadataBaseline = { ...fields };
    syncMetadataStatus();
    toast(t("metadataApplied"), "success");
    if (typeof closeMobileSidebarIfOpen === "function") closeMobileSidebarIfOpen();
  } else {
    metadataBaseline = { ...fields };
    syncMetadataStatus();
    toast(t("editNothing"), "info");
  }
}

// „Usuń dane osobowe”: autor, ostatnio zmieniający, opis, temat — przed wysłaniem pliku dalej.
async function scrubPersonalMetadata() {
  if (!originalFileBytes) { toast(t("noFileToSave"), "warning"); return; }
  // operacja jest jednym krokiem Cofnij — bez pytania przed, „Cofnij” w dymku (kontrakt UX §3)
  const serial = dwbDocSerial;
  const count = await applyDocumentEdit({
    op: "coreMetadata",
    fields: { creator: "", lastModifiedBy: "", description: "", subject: "" },
  });
  if (docMoved(serial)) return;
  await loadMetadataFromDocument();
  if (docMoved(serial, false)) return;
  if (count > 0) toastUndoable(t("metadataScrubbed"));
  else toast(t("metadataScrubNothing"), "info");
}

function wireMetadataPanel() {
  metaScrubBtn?.addEventListener("click", () => { scrubPersonalMetadata().catch(() => {}); });
  metaReloadBtn?.addEventListener("click", () => { loadMetadataFromDocument().catch(() => {}); });
  metaApplyBtn?.addEventListener("click", () => { applyMetadataEdit().catch(() => {}); });
  [metaTitleEl, metaCreatorEl, metaSubjectEl, metaKeywordsEl, metaDescriptionEl].forEach((el) => {
    el?.addEventListener("input", syncMetadataStatus);
  });
}

wireMetadataPanel();
