// @ts-check
// Document IO: lazy libs, load/save orchestration.

// Ile ms czekamy na coś, co może nie odpowiedzieć nigdy (sieć „z kreską”, plik w chmurze): potem komunikat, a nie wieczne „Wczytywanie…”.
// recent krócej: jest jeszcze własna kopia pliku. read długo: duży plik z chmury system najpierw pobiera.
const OPEN_LIMITS = { libs: 20000, read: 45000, recent: 15000, store: 10000 };

async function ensureDocLibs(showFeedback = false) {
  window.DwbWasm?.preload?.();
  try {
    await dwbVersions.within((async () => {
      if (!window.JSZip) await loadLazyScript("lib/jszip.min.js"); // docx-preview bierze go przy wczytaniu, więc po kolei
      if (!window.docx?.renderAsync) await loadLazyScript("lib/docx-preview.bundle.js");
    })(), OPEN_LIMITS.libs);
  } catch (_) { /* offline bez pamięci albo milcząca sieć */ }

  const ok = !!(window.JSZip && window.docx && window.docx.renderAsync);
  if (!ok && showFeedback) {
    setStatus(t("libsMissingStatus"));
    toast(t("libsMissingToast"), "error");
    log("Brak bibliotek DOCX (JSZip / docx-preview).", "error");
  }
  return ok;
}

function setFileUi(name, size) {
  if (!fileNameEl || !fileNameTextEl) return;
  fileNameEl.classList.remove("hidden");
  fileNameTextEl.textContent = `${name} (${formatFileSize(size)})`;
  if (typeof syncActionButtons === "function") syncActionButtons();
}

// Ochrona przed zip-bombą: sprawdzamy sumę rozmiarów po rozpakowaniu zanim rozpakujemy XML.
const MAX_DOCX_UNCOMPRESSED_BYTES = 300 * 1024 * 1024;
const MAX_DOCX_COMPRESSION_RATIO = 120;
const MAX_DOCX_ZIP_ENTRIES = 20000;

// „.docx”, który nie jest paczką ZIP, tylko starym pojemnikiem OLE: Word tak zapisuje plik z hasłem
// (strumienie EncryptionInfo + EncryptedPackage), a stary .doc ma tam strumień WordDocument. "docxPassword" = otwiera go doc-password.js,
// "docOldFormat" = klucz komunikatu, null = nic z tych dwóch.
function notDocxReason(bytes) {
  if (![0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1].every((b, i) => bytes[i] === b)) return null;
  const names = new Set();
  // wpisy katalogu OLE: co 128 bajtów, nazwa UTF-16 (do 64 bajtów, wielkość liter bez znaczenia), za nią jej długość
  // razem z zerem na końcu i rodzaj wpisu (2 = strumień)
  for (let at = 512; at + 128 <= bytes.length; at += 128) {
    const len = bytes[at + 64] | (bytes[at + 65] << 8);
    if (bytes[at + 66] === 2 && len >= 4 && len <= 64) names.add(String.fromCharCode(...bytes.subarray(at, at + len - 2).filter((_, i) => i % 2 === 0)).toLowerCase());
  }
  if (names.has("encryptioninfo") && names.has("encryptedpackage")) return "docxPassword";
  return names.has("worddocument") ? "docOldFormat" : null;
}

async function checkDocxZipSafety(bytes) {
  if (!bytes) return;
  await dwbVersions.within(window.DwbWasm?.ready?.()).catch(() => {}); // tylko przyspiesza: bez niego sprawdza JSZip
  const fast = window.DwbWasm?.zipCheckSafety?.(bytes);
  if (fast) {
    if (fast.count > MAX_DOCX_ZIP_ENTRIES || fast.totalUncompressed > MAX_DOCX_UNCOMPRESSED_BYTES) throw new Error("DOCX_ZIP_LIMIT");
    if (fast.totalUncompressed > 20 * 1024 * 1024 && bytes.byteLength > 0 && fast.totalUncompressed / bytes.byteLength > MAX_DOCX_COMPRESSION_RATIO) {
      throw new Error("DOCX_ZIP_LIMIT");
    }
    return;
  }
  if (typeof window.JSZip === "undefined") return;
  const zip = await window.JSZip.loadAsync(bytes);
  let totalUncompressed = 0;
  let entryCount = 0;
  for (const entry of Object.values(zip.files)) {
    entryCount++;
    if (entryCount > MAX_DOCX_ZIP_ENTRIES) throw new Error("DOCX_ZIP_LIMIT");
    const u = Number(entry?._data?.uncompressedSize) || 0;
    if (u > 0) totalUncompressed += u;
    if (totalUncompressed > MAX_DOCX_UNCOMPRESSED_BYTES) throw new Error("DOCX_ZIP_LIMIT");
  }
  if (totalUncompressed > 20 * 1024 * 1024 && bytes.byteLength > 0 && totalUncompressed / bytes.byteLength > MAX_DOCX_COMPRESSION_RATIO) {
    throw new Error("DOCX_ZIP_LIMIT");
  }
}

// Treść wskazanego pliku albo null (z komunikatem): plik zniknął, zmienił się albo telefon go nie oddaje.
/** @param {File} file @returns {Promise<ArrayBuffer | null>} */
async function readPicked(file) {
  try {
    return await dwbVersions.within(file.arrayBuffer(), OPEN_LIMITS.read);
  } catch (e) {
    fileNoAnswer(file.name, e);
    return null;
  }
}
/** @param {string} name @param {any} e */
function fileNoAnswer(name, e) {
  log(`Odczyt pliku: ${e?.message || e}`, "error");
  toast(t("fileNoAnswer", { name }), "error", { action: t("openFile"), onAction: openFilePicker });
}

// Pliki spod uchwytów („Otwórz plik…”, „Otwórz za pomocą”). Ten, który nie odpowiada, odpada z komunikatem, reszta się otwiera.
/** @param {any[]} handles @returns {Promise<{ file: File, handle?: any }[]>} */
async function filesFromHandles(handles) {
  setLoading(true, t("loadingFile"));
  try {
    const items = await Promise.all(handles.map(async (handle) => {
      try {
        const file = await dwbVersions.within(handle.getFile(), OPEN_LIMITS.read);
        // PDF/zdjęcie zamienia się w nowy .docx — jego uchwyt nie może służyć do „Zapisz”
        return detectFileType(file.name, file.type) !== "docx" ? { file } : { file, handle };
      } catch (e) { fileNoAnswer(handle.name, e); return null; }
    }));
    return items.filter((it) => it !== null);
  } finally { setLoading(false); }
}

async function ingestFile(file, options = {}) {
  if (!file) return false;
  document.dispatchEvent(new CustomEvent("dwb:doc-loading", { detail: { file, options } }));
  const ok = await ingestFileCore(file, options);
  document.dispatchEvent(new CustomEvent("dwb:doc-loaded", { detail: { file, options, ok: !!ok } }));
  return ok;
}

async function ingestFileCore(file, options = {}) {
  const type = detectFileType(file.name, file.type);
  if (type === "pdf") {
    let mode = options.pdfMode || (options.photo ? "convert" : null);
    if (!mode && window.dwbPdfViewer?.askPdfOpenMode) {
      mode = await window.dwbPdfViewer.askPdfOpenMode(file.name);
      if (!mode) return false;
    }
    if (mode === "view" && window.dwbPdfViewer?.openFile) {
      return window.dwbPdfViewer.openFile(file, options);
    }
    // PDF → DOCX na urządzeniu (app/pdf-import.js, ładowany dopiero teraz)
    try {
      await loadLazyScript("app/pdf-import.js");
    } catch (_) {
      toast(t("libsMissingToast"), "error");
      return false;
    }
    return window.dwbPdfImport.convertFile(file, options);
  }
  if (type === "image") {
    // Zdjęcie(a) dokumentu: kartka wykryta, perspektywa wyprostowana, tło wybielone → PDF w pamięci
    // → ta sama konwersja co PDF (z pytaniem o OCR). file._photos = kilka zdjęć jako jeden dokument.
    const photos = file._photos || [file];
    try {
      await Promise.all([loadLazyScript("app/pdf-import.js"), loadLazyScript("app/photo-import.js")]);
    } catch (_) {
      toast(t("libsMissingToast"), "error");
      return false;
    }
    setLoading(true, t("photoPreparing", { n: photos.length }));
    let made;
    try {
      const base = (file.name || "zdjecie").replace(/\.[^.]+$/, "");
      made = await window.dwbPhotoImport.toPdf(photos, `${base}.pdf`);
    } catch (e) {
      log(String(e?.message || e), "error");
      toast(t(/heic|heif/i.test(photos.map((f) => f.name).join(" ")) ? "photoHeicUnsupported" : "photoDecodeFailed"), "error", { details: e?.message });
      return false;
    } finally {
      setLoading(false);
    }
    return window.dwbPdfImport.convertFile(made.file, { ...options, handle: null, photo: { pages: made.pages, cropped: made.cropped, name: file.name } });
  }
  if (type !== "docx") {
    if (/\.doc$/i.test(file.name || "")) toast(t("docOldFormat"), "warning");
    else toast(t("unsupportedType"), "warning");
    return false;
  }

  setLoading(true, t("loadingFile"));
  /** @type {{ buffer: HTMLElement, view: string, parts: any[] } | null} */
  let drawn = null;
  try {
    const ok = await ensureDocLibs(true);
    if (!ok) return false;

    const buf = await readPicked(file);
    if (!buf) return false;
    let incomingBytes = new Uint8Array(buf);
    let lock = options.lock || null; // karta w tle i szkic: treść już odszyfrowana, hasło idzie razem z nią
    const notDocx = notDocxReason(incomingBytes);
    if (notDocx === "docxPassword") {
      setLoading(false); // pod oknem hasła ma być widać dokument, który zostaje po „Anuluj”
      const opened = await dwbPass.unlock(incomingBytes, file.name, (why) => toast(why, "warning"));
      if (!opened) return false;
      ({ bytes: incomingBytes, lock } = opened);
      setLoading(true, t("loadingFile"));
    } else if (notDocx) { toast(t(notDocx), "warning"); return false; }
    await checkDocxZipSafety(incomingBytes);
    // zepsute nazwy krojów ze starszych wersji (naprawa w pamięci; trafi do pliku przy zapisie) — przed podmianą, żeby
    // bajty, nazwa i uchwyt pliku zmieniły się naraz („Zapisz” w tej przerwie nadpisałby poprzedni plik nowym)
    const opened = typeof repairDocxFontNames === "function" ? await repairDocxFontNames(incomingBytes) : incomingBytes;
    drawn = await drawAside(opened);
    let shown;
    await dwbOpenDocs.handOver(() => {
      window.dwbPdfViewer?.cleanup?.();
      documentReplaced(opened, lock);
      if (options.goneNotes) dwbGoneNotes = options.goneNotes;
      if (typeof reviewNoticePending !== "undefined") reviewNoticePending = true;
      if (typeof dwbClipComments !== "undefined") dwbClipComments.clear(); // schowek komentarzy dotyczył poprzedniego pliku
      if (typeof dwbClipNotes !== "undefined") dwbClipNotes.clear();
      pendingDocEdits = [];
      currentFileName = file.name || "document.docx";
      currentFileFresh = !!options.fresh;
      currentFileFromLocked = !!options.fromLocked;
      currentFileType = "docx";
      fileHandle = options.handle || null;
      currentFileStamp = !fileHandle ? null : options.stamp === undefined ? diskStamp(file) : options.stamp;

      setFileUi(currentFileName, opened.byteLength);
      setDirtyState(false);
      if (options.undo) dwbUndo.adopt(options.undo); // powrót na kartę

      if (typeof dwbWalk !== "undefined") dwbWalk.stop(); // przegląd zmian po kolei — dotyczył poprzedniego pliku
      shown = renderCurrentDocument({ newFile: true, drawn });
    });
    await shown;
    if (drawn && drawn.view !== drawnFor()) await rerenderKeepingEdits({ quiet: true }); // w trakcie otwierania zmieniono układ albo szerokość okna
    if (typeof dwbBugReport !== "undefined") dwbBugReport.startSession(originalFileBytes, currentFileName); // „Zgłoś błąd”: początek sesji
    // śledzenie zmian: stan z karty (open-docs) albo z ustawień pliku (Word ze śledzeniem).
    // Bez await: wczytanie nie może się wydłużać — kursor dla nowego dokumentu (createNew) jest
    // ustawiany tuż po powrocie i zużywany przez przygotowanie akapitów do edycji.
    if (typeof dwbTrack !== "undefined") dwbTrack.onDocumentLoaded(options.track || null).catch(() => {});
    setStatus(t("docLoaded"));
    if (options.stale) toast(options.stale, "warning", { action: t("openFile"), onAction: openFilePicker }); // kopia zamiast pliku (doc-comfort.js)
    else if (!options.silent) toast(t("docLoaded"), "success");
    if (typeof loadMetadataFromDocument === "function") loadMetadataFromDocument().catch(() => {});
    if (typeof closeMobileSidebarIfOpen === "function") closeMobileSidebarIfOpen();
    syncDocumentShellClass();
    return true;
  } catch (e) {
    if (drawn?.buffer.isConnected) dropRenderBuffer(drawn.buffer);
    log(String(e.message || e), "error");
    if (e?.message === "DOCX_ZIP_LIMIT") {
      toast(typeof currentLang !== "undefined" && currentLang === "en"
        ? "This file is damaged or too large after unpacking."
        : "Plik jest uszkodzony lub zbyt duży po rozpakowaniu.", "error");
    } else if (!window.JSZip || !window.docx?.renderAsync) {
      toast(t("libsMissingToast"), "error");
    } else {
      toast(t("docxOpenFailed"), "error");
    }
    return false;
  } finally {
    setLoading(false);
  }
}

// name: plik z docs/samples/ (bez rozszerzenia). Tylko [a-z0-9-] — adres ?sample=… nie może
// wskazać niczego poza tym katalogiem.
async function loadSampleDocument(name = "sample") {
  if (typeof confirmDiscardChanges === "function" && !confirmDiscardChanges()) return false;
  const safe = /^[a-z0-9-]{1,40}$/.test(String(name)) ? name : "sample";
  setLoading(true, t("loadingFile"));
  try {
    const buf = await dwbVersions.within(fetch(`docs/samples/${safe}.docx`).then((res) => {
      if (!res.ok) throw new Error("sample missing");
      return res.arrayBuffer();
    }), OPEN_LIMITS.libs);
    const file = new File([buf], `${safe}.docx`, {
      type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    });
    await ingestFile(file, { silent: true });
    toast(t("sampleLoaded"), "success");
  } catch (e) {
    log(String(e.message || e), "error");
    toast(t("libsMissingToast"), "error");
  } finally {
    setLoading(false);
  }
}

// Przerysowanie po zmianie w pliku (komentarz, tabela, kolor, Cofnij…): na ekranie zostaje to samo
// miejsce — akapit u góry obszaru dokumentu, nie surowe scrollTop. Świeży render nie ma jeszcze
// odstępów między stronami (page-breaks.js dokłada je ~200 ms później), więc ta sama liczba
// pikseli pokazywała tekst o sumę odstępów niżej, a page-breaks zakotwiczał już przesunięty widok
// (zgłoszenie Mateusza: po dodaniu komentarza strona „podjeżdża” i trzeba wrócić).
// opts.anchor — miejsce zapamiętane wcześniej (np. stan Cofnij); null = bez przywracania.
/** @type {{ anchor: any, until: number } | null} */
let renderScrollAnchor = null; // { anchor, until } — dla pierwszego przeliczenia odstępów stron
async function reloadFromBytes(bytes, opts = {}) {
  // stary widok zostaje na ekranie w trakcie renderu w tle — klawisze z tego czasu trzymamy i dopisujemy
  // po przerysowaniu (holdTypingWhile; wewnątrz applyDocumentEdit już trzymane — wtedy bez zmian)
  if (typeof holdTypingWhile === "function" && typeof typingHeld === "function" && !typingHeld()) return holdTypingWhile(() => reloadFromBytesNow(bytes, opts), -1);
  return reloadFromBytesNow(bytes, opts);
}
async function reloadFromBytesNow(bytes, opts = {}) {
  originalFileBytes = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
  const shown = !!docCanvasEl?.querySelector(".docx-preview-host p");
  const anchor = opts.anchor !== undefined ? opts.anchor : shown ? captureDocScrollAnchor() : null;
  const serial = dwbDocSerial;
  await renderCurrentDocument();
  if (serial !== dwbDocSerial || !anchor || !restoreDocScrollAnchor(anchor)) return;
  renderScrollAnchor = { anchor, until: performance.now() + 2500 };
}

// Zmiana ramy nad dokumentem (pasek formatowania Edycji znika / wraca przy Czytanie ⇄ Edycja):
// tekst zostaje w tym samym miejscu ekranu — przesunięcie obszaru oddaje przewinięcie.
function keepDocTextInPlace(fn) {
  const vp = docViewportEl;
  const a = vp && vp.scrollTop > 0 ? captureDocScrollAnchor() : null;
  const p = a ? docBodyParagraphs(docCanvasEl)[a.index] : null;
  const before = p ? p.getBoundingClientRect().top : 0;
  fn();
  if (!p?.isConnected) return;
  const d = p.getBoundingClientRect().top - before;
  if (Math.abs(d) > 0.5) vp.scrollTop += d;
}

// page-breaks.js: odstępy stron po przerysowaniu mają zostawić na miejscu akapit sprzed
// przerysowania (nie ten, który chwilowo — bez odstępów — wypadł u góry). Raz; własne
// przewinięcie użytkownika kasuje zapamiętane miejsce.
function takeRenderScrollAnchor() {
  const r = renderScrollAnchor;
  renderScrollAnchor = null;
  return r && performance.now() < r.until ? r.anchor : null;
}
["wheel", "touchstart", "keydown", "pointerdown"].forEach((type) => {
  docViewportEl?.addEventListener(type, () => { renderScrollAnchor = null; }, { passive: true, capture: true });
});

// Ciche przerysowanie (np. po kliknięciu pola formularza): nakładka „Renderowanie…” tylko,
// gdy trwa to dłużej — przy małym dokumencie to ~10 ms i rozmyty ekran byłby samym mignięciem.
// Tak samo każda zmiana w już pokazanym dokumencie (lista, styl, wyrównanie, „1.⇥”, Enter w
// pustym punkcie — nagranie Mateusza 2026-10-30: ekran rozmywał się przy każdym kroku; Word nie
// miga). Nakładka jest od razu (łapie kliknięcia w trakcie przerysowania, a „hidden” nadal
// znaczy „gotowe”), ale przez pierwsze 0,4 s niewidoczna (.loading-quiet).
let quietRenderOnce = false;

// opts.newFile — pierwszy render świeżo otwartego pliku: na ekranie jest jeszcze POPRZEDNI dokument,
// więc nakładka „Wczytywanie…” ma być widoczna od razu (dawniej znikała na 0,4 s bez śladu).
// Żółte „do sprawdzenia” z OCR w dokumencie? (menu pod prawym przyciskiem: „Usuń żółte zaznaczenia
// OCR”) — liczone po każdym przerysowaniu z pliku w pamięci, menu czyta gotową odpowiedź.
let ocrMarksPresent = false;
function refreshOcrMarksState() {
  const bytes = originalFileBytes;
  getDocumentXmlString(bytes).then((xml) => { if (bytes === originalFileBytes) ocrMarksPresent = documentHasOcrMarks(xml); }).catch(() => {});
}
// Zdejmuje tylko zaznaczenia z OCR (styl „Do sprawdzenia (OCR)”), własne wyróżnienia zostają; jeden krok Cofnij.
async function clearOcrMarks() {
  const serial = dwbDocSerial;
  const n = await applyDocumentEdit({ op: "clearOcrMarks" });
  if (docMoved(serial)) return 0;
  if (n) toastUndoable(t("ocrMarksCleared", { n }));
  else toast(t("ocrMarksNone"), "info");
  return n;
}

// Niewidoczna kopia płótna do renderu w tle (renderCurrentDocument): poza ekranem, bez wpływu na
// przewijanie (fixed), ta sama szerokość układu co płótno.
function makeRenderBuffer() {
  const b = document.createElement("div");
  b.className = `${docCanvasEl.className} dwb-render-buffer`;
  b.style.cssText = docCanvasEl.style.cssText;
  b.style.width = `${docCanvasEl.offsetWidth}px`;
  // Widok mobilny skaluje przez CSS zoom, a WebKit nie schodzi poniżej ~9 px liter: przy 45% (dopasowanie
  // z widoku desktopowego) tekst 14,67 px mierzył się jako 20 px i zostawał w interlinii i numerach list.
  if (b.classList.contains("doc-reflow-mode")) b.style.setProperty("--doc-zoom", "1");
  b.setAttribute("aria-hidden", "true");
  /** @type {HTMLElement} */ (docCanvasEl.parentElement).appendChild(b);
  return b;
}

// Rysunek dokumentu z bajtów + klasy stylów, których potrzebuje reszta aplikacji.
const drawInto = (bytes, el) => Promise.all([
  renderDocxPreview(bytes, el, { altHeaderFooter: true }), // strony 2… mają swoje wersje nagłówka i stopki, jak na wydruku
  typeof readHeadingStyleClasses === "function" ? readHeadingStyleClasses(bytes) : new Map(),
  typeof readComposeStyleClasses === "function" ? readComposeStyleClasses(bytes) : new Map(),
]);

// Otwierany plik rysuje się obok, zanim zastąpi dokument z ekranu: gdy się nie narysuje, poprzedni zostaje nietknięty,
// a do chwili podmiany można w nim dalej pisać. null = na ekranie nie ma dokumentu Worda, nowy rysuje się na miejscu.
// Od czego zależy ułożenie rysunku: układ strony, a w Widoku mobilnym także szerokość.
const drawnFor = () => (shouldUseMobileReflow() ? `mobilny ${docCanvasEl.offsetWidth}` : "strony");
async function drawAside(bytes) {
  if (currentFileType !== "docx" || !docCanvasEl?.querySelector(".docx-preview-host")) return null;
  setLoading(true, t("renderingDoc"));
  const buffer = makeRenderBuffer();
  const view = drawnFor();
  try {
    return { buffer, view, parts: await drawInto(bytes, buffer) };
  } catch (e) {
    dropRenderBuffer(buffer);
    throw e;
  }
}
function dropRenderBuffer(buffer) {
  if (typeof revokePreviewBlobUrls === "function") revokePreviewBlobUrls(buffer);
  buffer.remove();
}

let rendering = 0; // ile przerysowań trwa (waitDocReady)
async function renderCurrentDocument(opts = {}) {
  if (!originalFileBytes || currentFileType !== "docx") return;
  const serial = dwbDocSerial;
  const quiet = !opts.newFile && (quietRenderOnce || !!docCanvasEl?.querySelector(".docx-preview-host p"));
  quietRenderOnce = false;
  loadingOverlayEl.classList.toggle("loading-quiet", quiet);
  setLoading(true, t("renderingDoc"));
  const overlayTimer = quiet ? setTimeout(() => loadingOverlayEl.classList.remove("loading-quiet"), 400) : undefined;
  // Przerysowanie POKAZANEGO dokumentu (Cofnij, lista, linia, komentarz, nagłówek…) rysuje się w tle,
  // w niewidocznej kopii płótna (te same klasy, styl i szerokość, ten sam rodzic — te same reguły CSS
  // i pomiary). Stary widok zostaje na ekranie do końca; potem w jednym kroku (bez klatki pomiędzy):
  // podmiana, odstępy stron i przewinięcie. Dawniej przez ~0,2–0,5 s widać było dokument bez odstępów
  // stron (przeskok o ~200 px) i bez kursora (reload-bench, 2026-11-18).
  const buffer = opts.drawn ? opts.drawn.buffer : quiet && !opts.newFile && !window.__dwbNoRenderBuffer && docCanvasEl?.parentElement && docCanvasEl.querySelector(".docx-preview-host p") ? makeRenderBuffer() : null; // __dwbNoRenderBuffer: render na miejscu (porównanie, awaria)
  // stary widok na ekranie, ale zaraz zostanie podmieniony: czytniki ekranu i testy wiedzą, że trwa zmiana
  if (buffer) docCanvasEl.setAttribute("aria-busy", "true");
  rendering++;
  try {
    hideEmptyState();
    // narysowany wcześniej: bez czekania, żeby podmiana treści i widoku była jednym krokiem (handOver)
    const [, headingStyles, composeStyles] = opts.drawn ? opts.drawn.parts : (await Promise.all([
      drawInto(originalFileBytes, buffer || docCanvasEl),
      buffer && typeof dwbPageBreaks !== "undefined" ? dwbPageBreaks.prepare?.().catch(() => {}) : null, // (wynik pomijany)
    ]))[0];
    if (serial !== dwbDocSerial) return; // w trakcie otwarto inny plik: jego widoku nie ruszamy
    if (typingHeld()) finishComposition();
    if (buffer) {
      // arkusze <style> po przeniesieniu budują się od nowa z TEKSTU elementu — reguły dopisane przez
      // CSSOM (insertRule: krój dokumentu na akapicie, kolejność stylów tabeli…) by przepadły
      buffer.querySelectorAll("style").forEach((el) => {
        try { if (el.sheet?.cssRules) el.textContent = [...el.sheet.cssRules].map((r) => r.cssText).join("\n"); } catch (_) { /* obcy arkusz */ }
      });
      const oldBlobs = typeof collectPreviewBlobUrls === "function" ? collectPreviewBlobUrls(docCanvasEl) : null;
      const newBlobs = typeof collectPreviewBlobUrls === "function" ? collectPreviewBlobUrls(buffer) : null;
      docCanvasEl.replaceChildren(...buffer.childNodes); // stary widok znika dopiero teraz
      if (oldBlobs?.size && typeof revokePreviewBlobUrls === "function") revokePreviewBlobUrls(oldBlobs, newBlobs);
      if (opts.newFile && docViewportEl) docViewportEl.scrollTop = docViewportEl.scrollLeft = 0;
    }
    docHeadingStyleClasses = headingStyles;
    if (typeof docComposeStyleClasses !== "undefined") docComposeStyleClasses = composeStyles;
    // podgląd = plik: od teraz śledzimy tylko akapity, które coś zmieni (paczka F)
    if (typeof resetInlineDirtyAfterRender === "function") resetInlineDirtyAfterRender();
    documentStructure = analyzeDocumentDom(docCanvasEl);
    renderStructurePanel(documentStructure);
    if (typeof semanticDocumentRendered === "function") semanticDocumentRendered();
    // Nowy plik: nie przenosimy starej frazy i podświetleń z poprzedniego dokumentu (AUDYT-MOBILE #12/#14);
    // przerysowanie tego samego dokumentu: odśwież trafienia bez przewijania.
    if (opts.newFile) {
      if (typeof clearFrHighlights === "function") clearFrHighlights();
      else if (window.CSS?.highlights) { CSS.highlights.delete("dwb-find"); CSS.highlights.delete("dwb-find-active"); }
      if (searchQueryEl && searchQueryEl.value) { searchQueryEl.value = ""; searchQueryEl.dispatchEvent(new Event("input", { bubbles: true })); }
      if (searchCountEl) searchCountEl.textContent = "";
    } else if (searchQueryEl?.value.trim() && typeof runDocumentSearch === "function") {
      runDocumentSearch({ keepView: true });
    }
    setupInlineEditingAfterRender();
    refreshOcrMarksState();
    if (typeof restoreFormatMarks === "function") restoreFormatMarks();
    if (typeof syncMobileDocZoomAfterRender === "function") syncMobileDocZoomAfterRender();
    // odstępy stron od razu (ustawienia stylów wczytane w trakcie renderu — tylko mikrozadania, bez
    // klatki z dokumentem bez odstępów); przewinięcie przywraca potem reloadFromBytes
    if (buffer && !opts.newFile && typeof dwbPageBreaks !== "undefined") await dwbPageBreaks.compute();
  } finally {
    rendering--;
    if (buffer) {
      dropRenderBuffer(buffer);
      docCanvasEl.removeAttribute("aria-busy");
    }
    clearTimeout(overlayTimer);
    setLoading(false);
    loadingOverlayEl.classList.remove("loading-quiet");
    syncDocViewportHeight();
  }
}

// Przerysowanie TEGO SAMEGO pliku, bo zmienił się układ (telefon ⇄ komputer przy przeciąganiu
// okna na inny monitor, obrót iPada, „Dopasuj” na telefonie). Tekst wpisany w podglądzie żyje
// tylko w podglądzie, dopóki nie trafi do pliku — zwykłe renderCurrentDocument() rysowało plik
// bez niego: zmiany znikały z ekranu, „Zapisz” dalej świeciło, a zapis byłby BEZ nich
// (zgłoszenie Mateusza, Windows, 2026-10-01). Najpierw wpisane zmiany do pliku, potem rysowanie;
// kolejne wywołania czekają na poprzednie (szybkie zmiany rozmiaru okna).
let relayoutJob = Promise.resolve();
// opts.anchor — miejsce zapamiętane wcześniej (zmiana widoku: zanim zmieni się układ)
function rerenderKeepingEdits(opts = {}) {
  // Litery i Cofnij z czasu przerysowania czekają na nowy widok (dawniej szły do starego i ginęły). Obietnica spełnia się
  // już po narysowaniu, przed dopisaniem liter: na nią czeka zdjęcie starego widoku (withViewTransition).
  return new Promise((drawn) => {
    relayoutJob = relayoutJob
      .then(() => dwbUndo.idle())
      .then(() => holdTypingWhile(() => rerenderKeepingEditsNow(opts).finally(() => drawn(undefined)), -1))
      .catch((e) => { log(String(e?.message || e), "error"); drawn(undefined); });
  });
}
async function rerenderKeepingEditsNow(opts) {
  if (!originalFileBytes || currentFileType !== "docx") return;
  const serial = dwbDocSerial;
  if (typeof mergeInlineEditsIntoBytes === "function") await mergeInlineEditsIntoBytes();
  if (docMoved(serial, false)) return; // nowy dokument rysuje się sam, już w tym układzie
  const vp = docViewportEl;
  const ratio = vp && vp.scrollHeight > vp.clientHeight ? vp.scrollTop / (vp.scrollHeight - vp.clientHeight) : 0;
  const anchor = opts.anchor !== undefined ? opts.anchor : ratio ? captureDocScrollAnchor() : null;
  if (opts.quiet) quietRenderOnce = true; // nakładka tylko przy długim renderze
  const caret = caretPlace();
  if (caret && !readOnlyMode) {
    pendingInlineCursor = caret;
    window.dwbTouch?.keepPlace();
  }
  await renderCurrentDocument();
  if (!vp || (!ratio && !anchor) || docMoved(serial, false)) return;
  // to samo miejsce w dokumencie: ten sam akapit u góry (Widok mobilny ⇄ desktopowy
  // zawija tekst inaczej, więc sama proporcja przewinięcia potrafiła odjechać o strony)
  if (!restoreDocScrollAnchor(anchor)) vp.scrollTop = ratio * Math.max(0, vp.scrollHeight - vp.clientHeight);
  // świeży render nie ma jeszcze odstępów między stronami — bez nich krótki dokument (albo
  // miejsce przy końcu) obcinał przewinięcie; page-breaks wraca do tego akapitu po ich dołożeniu
  // (jak po reloadFromBytes; zmiana widoku gestem szczypania na krótkim dokumencie, 2026-10-05)
  else renderScrollAnchor = { anchor, until: performance.now() + 2500 };
}

// Pierwszy akapit treści widoczny u góry obszaru dokumentu + jaka jego część jest już nad
// krawędzią. Akapity idą z góry na dół, więc wystarczy wyszukiwanie binarne.
function captureDocScrollAnchor() {
  const vp = docViewportEl;
  if (!vp || typeof docBodyParagraphs !== "function") return null;
  const paras = docBodyParagraphs(docCanvasEl);
  if (!paras.length) return null;
  const top = vp.getBoundingClientRect().top;
  let lo = 0;
  let hi = paras.length - 1;
  while (lo < hi) {
    const mid = (lo + hi) >> 1;
    if (paras[mid].getBoundingClientRect().bottom <= top + 1) lo = mid + 1;
    else hi = mid;
  }
  const r = paras[lo].getBoundingClientRect();
  return { index: lo, frac: r.height ? Math.max(0, Math.min(1, (top - r.top) / r.height)) : 0, gap: Math.max(0, r.top - top) };
}

function restoreDocScrollAnchor(anchor) {
  const vp = docViewportEl;
  if (!vp || !anchor || typeof docBodyParagraphs !== "function") return false;
  const p = docBodyParagraphs(docCanvasEl)[anchor.index];
  if (!p) return false;
  if (typeof syncPageScaleHeightNow === "function") syncPageScaleHeightNow(); // obszar już tak wysoki jak płótno
  const r = p.getBoundingClientRect();
  vp.scrollTop += r.top + anchor.frac * r.height - anchor.gap - vp.getBoundingClientRect().top;
  return true;
}

// Plik do zapisu = plik + zmiany z panelu + wpisany tekst. Pod wyłącznym dostępem do pliku
// (withQuietFile): Enter/Backspace w trakcie nie przebudowuje pliku obok tej budowy.
// Zapis tekstu pola tekstowego w toku (klik w Zapisz/Eksport kończy pisanie przez blur tuż przed
// tym wywołaniem) — najpierw on, inaczej plik szedł bez ostatnio wpisanego tekstu pola.
async function buildDocumentForSave() {
  const tb = typeof dwbTextbox !== "undefined" ? dwbTextbox.pending?.() : null;
  if (tb) await tb.catch(() => {});
  return typeof withQuietFile === "function" ? withQuietFile(buildDocumentForSaveNow) : buildDocumentForSaveNow();
}

// tylko pod withQuietFile — zmiany zbierane synchronicznie na starcie (indeksy = plik)
async function buildDocumentForSaveNow() {
  if (!originalFileBytes) return null;
  const inlineEdits = collectInlineParagraphEdits();
  const edits = [...pendingDocEdits];
  if (inlineEdits.length) edits.push({ op: "paragraphBatch", items: inlineEdits });
  // komentarze wycięte i niewklejone (docx-inline-edit.js, dwbClipComments) — w zapisanym pliku
  // ich nie ma (jak w Wordzie); w otwartym dokumencie dalej czekają na wklejenie
  const clipIds = typeof dwbClipComments !== "undefined" ? [...dwbClipComments] : [];
  // przypisy wycięte i niewklejone (dwbClipNotes) — przy zapisie znikają (forcePrune)
  const clipNotes = typeof dwbClipNotes !== "undefined" && dwbClipNotes.size;
  if (!edits.length && clipNotes) edits.push({ op: "paragraphBatch", items: [] });
  let bytes = edits.length ? (await buildPatchedDocx(originalFileBytes, edits, { forcePrune: true })).bytes : originalFileBytes;
  if (clipIds.length) {
    const refs = commentRefIds(await getDocumentXmlString(bytes));
    const gone = clipIds.filter((id) => !refs.has(id));
    if (gone.length) bytes = (await buildPatchedDocx(bytes, [{ op: "revisions", action: "removeComments", ids: gone }])).bytes;
  }
  return bytes;
}

// Scalenie wpisanego tekstu i zmiana pliku pod wyłącznym dostępem (jedna przebudowa naraz —
// dawniej Enter w trakcie budował na starym pliku obok); odrysowanie już poza nim.
// Klawisze wciśnięte w trakcie zmiany pliku i przerysowania (np. Enter tuż po ◀ ▶ kropek, pisanie
// zaraz po zmianie pola tekstowego) — trzymane i dopisane po przerysowaniu (holdTypingWhile).
// Dawniej trafiały do starego widoku: akapit podzielony w pliku, a w podglądzie nie (test chaos).
// serial — dokument, dla którego zaczęła się czynność; podaje go ten, kto przed tym wywołaniem na coś czekał (docMoved).
function applyDocumentEdit(edit, xmlOpts = {}, serial = dwbDocSerial) {
  if (docMoved(serial) || !originalFileBytes) return Promise.resolve(0);
  return typeof holdTypingWhile === "function" ? holdTypingWhile(() => applyDocumentEditHeld(edit, xmlOpts, serial), -1) : applyDocumentEditHeld(edit, xmlOpts, serial);
}
/** @type {Uint8Array<ArrayBuffer> | null} */
let docEditBaseBytes = null; // plik tuż przed operacją (po scaleniu pisania) — dla łatki z różnicy
async function applyDocumentEditHeld(edit, xmlOpts, serial) {
  docEditBaseBytes = null;
  const res = typeof withQuietFile === "function" ? await withQuietFile(() => applyDocumentEditNow(edit, xmlOpts, serial)) : await applyDocumentEditNow(edit, xmlOpts, serial);
  if (docMoved(serial)) return 0; // w trakcie otwarto inny plik
  if (!res.reload) {
    if (res.quiet && res.n > 0) {
      setDirtyState(true); // zmiana zapisana bez przerysowania (ekran już ją pokazuje)
      // miejsce kursora dla przerysowania (runFileEdit) — przerysowania nie było, kursor stoi, gdzie stał;
      // zostawione czekałoby i przestawiło kursor przy następnym, niezwiązanym przerysowaniu
      if (typeof pendingInlineCursor !== "undefined") pendingInlineCursor = null;
      afterQuietDocumentEdit(edit);
    }
    return res.n;
  }
  if (res.n > 0 && paraPatchable(edit) && await patchParagraphsInPlace(edit.indices).catch(() => false)) {
    if (docMoved(serial)) return 0;
    setDirtyState(true);
    if (typeof pendingInlineCursor !== "undefined") pendingInlineCursor = null; // kursor nietknięty
    return res.n;
  }
  // Akceptuj / Odrzuć pojedynczą zmianę, „Zaproponuj zmianę” — zmienia TREŚĆ kilku akapitów: te
  // akapity od nowa (render w tle), reszta dokumentu stoi (bez mignięcia i skoku przewinięcia)
  if (res.n > 0 && res.patch?.length && await patchParagraphsInPlace(res.patch, { content: true }).catch(() => false)) {
    if (docMoved(serial)) return 0;
    setDirtyState(true);
    return res.n;
  }
  // każda inna zmiana, która tylko PRZEPISAŁA akapity (koniec Sugerowania, Akceptuj wszystkie, link,
  // zakładka, tabulator…): te akapity od nowa, reszta stoi — gdy plik pozwala (patchFromDiff)
  if (res.n > 0 && docEditBaseBytes && await patchFromDiff(docEditBaseBytes, originalFileBytes)) {
    if (docMoved(serial)) return 0;
    setDirtyState(true);
    return res.n;
  }
  if (docMoved(serial)) return 0;
  await reloadFromBytes(originalFileBytes);
  if (docMoved(serial)) return 0;
  if (res.n > 0) setDirtyState(true);
  return res.n;
}

// ── przerysowanie tylko zmienionych akapitów ─────────────────────────────────
// Wyrównanie, wcięcie, odstępy nie zmieniają TREŚCI akapitu, tylko jego wygląd. Dawniej każda taka
// zmiana przerysowywała cały dokument (0,6 s / 8 stron, 1,6 s / 100 stron przy CPU ×4; chwilowy
// przeskok widoku — scripts/reload-bench.js). Teraz: te akapity (z sąsiadami — odstępy zależą od
// sąsiadów) jako mały plik, render w tle TYM SAMYM torem (docx-preview + poprawki), a do żywego
// akapitu przechodzi tylko wygląd: styl, klasy z renderu, atrybuty data-dwb-*. Treść akapitu
// zostaje nietknięta — kursor, zaznaczenie, pola, komentarze i przypisy nie mają jak zginąć.
// Pomiary zależne od miejsca (spacje na końcu, justowanie, ostatnia linijka) — od nowa na miejscu.
// Wszystko inne (styl akapitu — nowe reguły CSS, listy, tabele, kolumny) — pełne przerysowanie.
// Widok mobilny też szybko: jego poprawki (applyMobileReflowLayout, skalowanie wcięć) działają
// wewnątrz renderDocxPreview, więc render w tle ma je tak samo. Pilnuje test
// scripts/para-patch-playwright.js (łatka = pełny render; MOBILE=1 — telefon).
const PARA_PATCH_KEYS = new Set(["op", "indices", "align", "ind", "indentDelta", "spacing"]);
function paraPatchable(edit) {
  return edit?.op === "paraFormat" && Array.isArray(edit.indices) && edit.indices.length > 0 && edit.indices.length <= 50
    && Object.keys(edit).every((k) => PARA_PATCH_KEYS.has(k));
}
// klasy, które dokłada Edycja (nie render) — zostają na żywym akapicie
const PARA_APP_CLASSES = new Set(["docx-editable-p", "dwb-caret-p", "ff-para", "docx-locked-p", "dwb-tiny-active"]);

// content: treść akapitu też z renderu w tle (zmienił się tekst — Akceptuj / Odrzuć, propozycja
// zmiany); potem od nowa znaczniki-wyspy, blokady i baza porównań (jak po pełnym renderze), bez
// rysowania reszty dokumentu. Tylko gdy liczba akapitów w pliku = na ekranie; akapity z przypisem —
// pełny render (numery przypisów liczy cały dokument).
async function patchParagraphsInPlace(indices, { content = false } = {}) {
  const host = docCanvasEl?.querySelector(".docx-preview-host");
  if (!host) return false;
  const serial = dwbDocSerial;
  const previews = collectPreviewParagraphElements(host);
  const sorted = [...new Set(indices)].sort((a, b) => a - b);
  const live = sorted.map((i) => previews[i]);
  if (live.some((p) => !p || (!content && p.dataset.lock) || p.dataset.dwbCont || p.nextElementSibling?.dataset?.dwbCont
    || p.closest("td, th, .dwb-tb, header, footer") || isListParagraph(p) || p.classList.contains("dwb-tiny-para"))) return false;
  // akapity w pliku: wprost w treści, jedna sekcja, kolejne po sobie
  const doc = new DOMParser().parseFromString(await getDocumentXmlString(originalFileBytes), "application/xml");
  const body = doc.getElementsByTagNameNS(W_NS, "body")[0];
  const all = collectParagraphElements(doc.documentElement, "all");
  const xps = sorted.map((i) => all[i]);
  if (!body || xps.some((x) => !x || x.parentNode !== body)) return false;
  if (content && (all.length !== previews.length || xps.some((x) => x.getElementsByTagNameNS(W_NS, "footnoteReference").length || x.getElementsByTagNameNS(W_NS, "endnoteReference").length))) return false;
  if (body.getElementsByTagNameNS(W_NS, "sectPr").length !== 1) return false; // kilka sekcji (kolumny, strony)
  const kids = [...body.childNodes].filter((n) => n.nodeType === 1);
  const lo = kids.indexOf(xps[0]);
  const hi = kids.indexOf(xps[xps.length - 1]);
  if (hi - lo !== xps.length - 1) return false; // nie po kolei (między nimi tabela albo inny akapit)
  const isP = (n) => n?.localName === "p" && n.namespaceURI === W_NS;
  const prev = isP(kids[lo - 1]) ? kids[lo - 1] : null;
  const next = isP(kids[hi + 1]) ? kids[hi + 1] : null;
  const sect = kids.find((n) => /** @type {Element} */ (n).localName === "sectPr");
  const ser = new XMLSerializer();
  const part = [prev, ...xps, next].filter(Boolean).map((n) => ser.serializeToString(n)).join("") + (sect ? ser.serializeToString(sect) : "");
  const xml = await getDocumentXmlString(originalFileBytes);
  const open = xml.indexOf(">", xml.indexOf("<w:body")) + 1;
  const close = xml.lastIndexOf("</w:body>");
  if (open <= 0 || close < open) return false;
  const miniXml = xml.slice(0, open) + part + xml.slice(close);
  let mini = await window.DwbWasm?.zipPatch?.(originalFileBytes, [{ name: "word/document.xml", data: miniXml, store: true }]);
  if (!mini) {
    const zip = await JSZip.loadAsync(originalFileBytes);
    zip.file("word/document.xml", miniXml);
    mini = new Uint8Array(await zip.generateAsync({ type: "uint8array" }));
  }
  // render w tle: te same klasy płótna (tryb, zoom), ta sama szerokość
  const src = document.createElement("div");
  src.className = `${docCanvasEl.className} dwb-pp-src`;
  src.style.width = `${docCanvasEl.clientWidth}px`;
  src.setAttribute("aria-hidden", "true");
  document.body.appendChild(src);
  try {
    await renderDocxPreview(mini, src);
    if (serial !== dwbDocSerial) return false;
    const rendered = collectPreviewParagraphElements(src.querySelector(".docx-preview-host"));
    const off = prev ? 1 : 0;
    if (rendered.length !== xps.length + off + (next ? 1 : 0)) return false;
    if (typingHeld()) finishComposition();
    live.forEach((p, k) => {
      copyParagraphLook(p, rendered[off + k]);
      if (content) {
        const oldBlobs = typeof collectPreviewBlobUrls === "function" ? collectPreviewBlobUrls(p) : null;
        p.replaceChildren(...rendered[off + k].childNodes);
        // kopia „z renderu” dla Cofnij idzie za plikiem — stara oddawała treść sprzed tej zmiany
        const pristine = document.createDocumentFragment();
        pristine.append(...[...p.childNodes].map((n) => n.cloneNode(true)));
        pristineParas.set(p, pristine);
        delete p.dataset.lock;
        if (oldBlobs?.size && typeof revokePreviewBlobUrls === "function") revokePreviewBlobUrls(oldBlobs);
      }
    });
  } finally {
    if (typeof revokePreviewBlobUrls === "function") revokePreviewBlobUrls(src);
    src.remove();
  }
  // poprawki zależne od sąsiadów i od miejsca — na żywym dokumencie
  if (typeof applyContextualSpacing === "function") applyContextualSpacing(host);
  if (typeof applyJustifySpaceCompression === "function") applyJustifySpaceCompression(host);
  live.forEach((p) => { if (typeof hangTrailingSpace === "function") hangTrailingSpace(p); });
  if (typeof applyScreenLastLines === "function") applyScreenLastLines(host, live.filter((p) => p.classList.contains("dwb-justify")));
  if (typeof dwbPageBreaks !== "undefined") dwbPageBreaks.schedule(0); // wysokość akapitu mogła się zmienić
  if (typeof composeUi !== "undefined") composeUi.syncState?.(); // przyciski wyrównania / wcięcia
  // nowa treść: baza porównań, wyspy (komentarze, zakładki, usunięcia), blokady, dymki — jak po renderze
  if (content && typeof setupInlineEditingAfterRender === "function") setupInlineEditingAfterRender();
  if (content) {
    // jak po renderCurrentDocument: nagłówki w panelu Struktura, wyniki wyszukiwania, znaki ¶, OCR
    documentStructure = analyzeDocumentDom(docCanvasEl);
    renderStructurePanel(documentStructure);
    if (searchQueryEl?.value.trim() && typeof runDocumentSearch === "function") runDocumentSearch({ keepView: true });
    refreshOcrMarksState();
    if (typeof restoreFormatMarks === "function") restoreFormatMarks();
  }
  return true;
}

// Które akapity zmieniła operacja: indeksy akapitów (jak collectParagraphElements „all”), gdy
// poza nimi plik jest TEN SAM — ta sama liczba akapitów, reszta word/document.xml co do znaku,
// pozostałe części paczki (style, numeracja, przypisy, obrazy, relacje) bez zmian; metadane
// (docProps) mogą się różnić. Inaczej null — pełne przerysowanie.
async function changedParagraphIndices(before, after) {
  if (!before || !after || before === after) return null;
  let xa = null, xb = null;
  // Szybka ścieżka Rust/WASM: porównuje wszystkie wpisy poza document.xml i docProps/ bez dekompresji mediów
  if (window.DwbWasm?.zipCompare?.(before, after, 1) === 1) {
    const readFast = (buf) => {
      const cached = typeof getCachedDocumentXmlString === "function" ? getCachedDocumentXmlString(buf) : null;
      if (cached) return cached;
      return window.DwbWasm?.zipReadBytes
        ? window.DwbWasm.zipReadBytes(buf, "word/document.xml").then((r) => r || getDocumentXmlString(buf))
        : getDocumentXmlString(buf);
    };
    [xa, xb] = await Promise.all([readFast(before), readFast(after)]);
  } else {
    const [za, zb] = await Promise.all([JSZip.loadAsync(before), JSZip.loadAsync(after)]);
    const names = (z) => Object.keys(z.files).filter((n) => !z.files[n].dir && n !== "word/document.xml" && !n.startsWith("docProps/")).sort();
    const na = names(za), nb = names(zb);
    if (na.join("\n") !== nb.join("\n")) return null;
    for (const n of na) {
      const [a, b] = await Promise.all([za.file(n).async("uint8array"), zb.file(n).async("uint8array")]);
      if (a.length === b.length && a.every((x, i) => x === b[i])) continue;
      // relacje treści: dopisane / zdjęte, wspólne bez zmian (relsCompatible)
      if (n === "word/_rels/document.xml.rels" && relsCompatible(new TextDecoder().decode(a), new TextDecoder().decode(b))) continue;
      return null;
    }
    const mode = window.DwbWasm?.isReady?.() ? "uint8array" : "string";
    [xa, xb] = await Promise.all([za.file("word/document.xml")?.async(mode), zb.file("word/document.xml")?.async(mode)]);
  }
  if (!xa || !xb) return null;
  const paraBreakSig = (p) => {
    const pPr = Array.from(p.childNodes).find((c) => c.nodeType === 1 && c.namespaceURI === W_NS && c.localName === "pPr");
    const pbb = pPr ? Array.from(pPr.childNodes).find((c) => c.nodeType === 1 && c.namespaceURI === W_NS && c.localName === "pageBreakBefore") : null;
    const pbbVal = pbb ? (pbb.getAttributeNS(W_NS, "val") || "1") : "";
    const sect = pPr ? Array.from(pPr.childNodes).some((c) => c.nodeType === 1 && c.namespaceURI === W_NS && c.localName === "sectPr") : false;
    const brs = Array.from(p.getElementsByTagNameNS(W_NS, "br")).map((b) => b.getAttributeNS(W_NS, "type") || "").filter((t) => t === "page" || t === "column").join(",");
    return `${pbbVal}|${sect ? 1 : 0}|${brs}`;
  };
  const hasBreakMarkup = (sa, sb) =>
    /<w:pageBreakBefore\b|<w:br\b[^>]*\bw:type="(?:page|column)"/.test(sa)
    || /<w:pageBreakBefore\b|<w:br\b[^>]*\bw:type="(?:page|column)"/.test(sb)
    || sa.split("<w:sectPr").length !== sb.split("<w:sectPr").length;
  const fastIdx = window.DwbWasm?.xmlChangedParagraphs?.(xa, xb);
  if (fastIdx !== undefined) {
    if (!fastIdx || !fastIdx.length) return fastIdx;
    const sa = typeof xa === "string" ? xa : new TextDecoder().decode(xa);
    const sb = typeof xb === "string" ? xb : new TextDecoder().decode(xb);
    if (!hasBreakMarkup(sa, sb)) return fastIdx;
    const da = new DOMParser().parseFromString(sa, "application/xml"), db = new DOMParser().parseFromString(sb, "application/xml");
    const pa = collectParagraphElements(da.documentElement, "all"), pb = collectParagraphElements(db.documentElement, "all");
    if (fastIdx.some((i) => !pa[i] || !pb[i] || paraBreakSig(pa[i]) !== paraBreakSig(pb[i]))) return null;
    return fastIdx;
  }
  const sa = typeof xa === "string" ? xa : new TextDecoder().decode(xa);
  const sb = typeof xb === "string" ? xb : new TextDecoder().decode(xb);
  const da = new DOMParser().parseFromString(sa, "application/xml"), db = new DOMParser().parseFromString(sb, "application/xml");
  const pa = collectParagraphElements(da.documentElement, "all"), pb = collectParagraphElements(db.documentElement, "all");
  if (pa.length !== pb.length) return null;
  const ser = new XMLSerializer();
  const changed = [];
  pa.forEach((p, i) => { if (ser.serializeToString(p) !== ser.serializeToString(pb[i])) changed.push(i); });
  // obiekty rysowane po ułożeniu stron (pola tekstowe, kształty, obrazy pływające) — tylko pełny render
  const drawn = (p) => ["drawing", "pict", "object"].some((tag) => p.getElementsByTagNameNS(W_NS, tag).length) || p.getElementsByTagName("mc:AlternateContent").length;
  if (changed.some((i) => drawn(pa[i]) || drawn(pb[i]) || paraBreakSig(pa[i]) !== paraBreakSig(pb[i]))) return null;
  // reszta dokumentu (tabele, sekcje, kolejność) — ta sama: zmienione akapity zastąpione znacznikiem
  changed.forEach((i) => { pa[i].parentNode.replaceChild(da.createComment("p"), pa[i]); pb[i].parentNode.replaceChild(db.createComment("p"), pb[i]); });
  if (ser.serializeToString(da) !== ser.serializeToString(db)) return null;
  return changed;
}

function relsCompatible(before, after) {
  const map = (xml) => new Map(Array.from(new DOMParser().parseFromString(xml, "application/xml").getElementsByTagName("Relationship"))
    .map((r) => [r.getAttribute("Id"), `${r.getAttribute("Type")}|${r.getAttribute("Target")}|${r.getAttribute("TargetMode") || ""}`]));
  // wspólne relacje bez zmian; dopisane (nowy link) albo zdjęte (Cofnij link) — niezmienione akapity ich nie używają
  const a = map(before), b = map(after);
  return [...a].every(([id, v]) => !b.has(id) || b.get(id) === v);
}

// Łatka z różnicy plików: zmienione akapity od nowa (patchParagraphsInPlace content), gdy to bezpieczne
async function patchFromDiff(before, after) {
  const idx = await changedParagraphIndices(before, after).catch(() => null);
  if (!idx || !idx.length || idx.length > 50) return false;
  return patchParagraphsInPlace(idx, { content: true }).catch(() => false);
}

function copyParagraphLook(p, from) {
  p.setAttribute("style", from.getAttribute("style") || "");
  [...p.classList].forEach((c) => { if (!PARA_APP_CLASSES.has(c)) p.classList.remove(c); });
  from.classList.forEach((c) => { if (!PARA_APP_CLASSES.has(c)) p.classList.add(c); });
  Object.keys(p.dataset).forEach((k) => { if (k.startsWith("dwb") && k !== "dwbParaRpr" && !(k in from.dataset)) delete p.dataset[k]; }); // format znaku akapitu nadaje edycja, nie podgląd
  Object.keys(from.dataset).forEach((k) => { if (k.startsWith("dwb")) p.dataset[k] = from.dataset[k]; });
  delete p.dataset.hang; // wysunięcie (fixHangingBox) policzy się od nowa przy najechaniu
}

// Operacje, po których STRONA wygląda tak samo — zmieniają tylko części pliku poza treścią
// (komentarze: comments.xml, metadane: docProps/core.xml). Dawniej każda przerysowywała cały
// dokument: 0,6 s na 8 stronach, 1,6 s na 100 (CPU ×4), mignięcie i zgubiony kursor (pomiar
// scripts/reload-bench.js, 2026-11-10). Teraz: zapis do pliku + odświeżenie tego, co od nich zależy.
// Bez odpowiedzi na komentarz: odpowiedź ma w treści WŁASNE znaczniki (commentRangeStart,
// commentReference) — bez przerysowania widok ich nie miał i pisanie w akapicie je gubiło
// (compose4: „pisanie i Enter w akapicie z komentarzem”). Bezpiecznik niżej: cicho tylko wtedy,
// gdy word/document.xml się nie zmienił — każda operacja, która jednak dotknie treści, przerysowuje.
const QUIET_DOC_OPS = new Set(["commentEdit", "commentDone"]);
function docEditIsQuiet(edit) {
  if (QUIET_DOC_OPS.has(edit.op)) return true;
  // metadane — chyba że pole formularza w treści jest powiązane z nimi (pokazuje np. tytuł)
  if (edit.op === "coreMetadata") {
    const core = typeof FORM_STORE_CORE !== "undefined" ? FORM_STORE_CORE.toUpperCase() : null;
    return !(typeof formScan !== "undefined" && formScan?.fields?.some((f) => String(f.binding?.store || "").toUpperCase() === core));
  }
  return false;
}
function afterQuietDocumentEdit(edit) {
  if (QUIET_DOC_OPS.has(edit.op)) {
    if (typeof composeUi !== "undefined") composeUi.paintCommentHighlights?.(); // nowe dane komentarzy → podświetlenia i karty
    if (typeof refreshReviewCounts === "function") refreshReviewCounts(); // licznik i otwarty panel Recenzja
  }
}

async function applyDocumentEditNow(edit, xmlOpts, serial) {
  if (serial !== dwbDocSerial) return { n: 0, reload: false }; // czekała w kolejce, a otwarto inny plik
  if (typeof mergeInlineEditsIntoBytesNow === "function") await mergeInlineEditsIntoBytesNow();
  const stale = { n: 0, reload: false }; // w trakcie otwarto inny plik — wynik był dla poprzedniego
  if (serial !== dwbDocSerial) return stale;
  docEditBaseBytes = originalFileBytes;
  const normalized = edit.op ? edit : { ...edit, op: "replace" };
  // poprawki z różnicy „przed” → teraz (track-changes.js) — cały plik naraz, nie operacja na XML
  if (normalized.op === "redline") {
    const merged = pendingDocEdits.length ? (await buildPatchedDocx(originalFileBytes, pendingDocEdits)).bytes : originalFileBytes;
    const { bytes, stats, untracked } = await dwbRedline(normalized.baseline, merged, { author: normalized.author, trackOn: normalized.trackOn, keepRevisions: true });
    if (serial !== dwbDocSerial) return stale;
    pendingDocEdits = [];
    if (untracked) dwbTrack.warnUntracked(untracked);
    originalFileBytes = bytes;
    // propozycja zmiany w jednym akapicie (track-changes.js suggest): tylko ten akapit od nowa
    const onlyChanged = !stats.added && !stats.removed && Array.isArray(normalized.patch);
    return { n: stats.changed + stats.added + stats.removed, reload: true, patch: onlyChanged ? normalized.patch : null };
  }
  // „✦ Przepisz” (doc-rewrite.js): nowy tekst akapitu (albo kilku) jako poprawka (w:ins / w:del) — zmiana
  // i poprawka w jednym kroku Cofnij. Przy włączonym śledzeniu zmiana idzie zwykłą drogą
  // (track-changes.js sam zrobi z niej poprawkę przy zapisie / „Pokaż poprawki”).
  if (normalized.op === "rewriteTracked") {
    const before = pendingDocEdits.length ? (await buildPatchedDocx(originalFileBytes, pendingDocEdits)).bytes : originalFileBytes;
    const items = normalized.items || [{ index: normalized.index, text: normalized.text }]; // kilka akapitów naraz
    const batch = { op: "paragraphBatch", items };
    const { bytes: after, changeCount: n } = await buildPatchedDocx(before, [batch]);
    const tracking = typeof dwbTrack !== "undefined" && dwbTrack.isOn();
    const bytes = !n ? before : tracking ? after : (await dwbRedline(before, after, { author: normalized.author })).bytes;
    if (serial !== dwbDocSerial) return stale;
    pendingDocEdits = [];
    originalFileBytes = bytes;
    if (!n) return { n: 0, reload: false };
    return { n, reload: true };
  }
  // Akceptuj / Odrzuć wskazanych zmian w treści (nie znaków akapitu, wierszy ani przeniesień):
  // akapity, w których są — do przerysowania tylko ich (applyDocumentEditHeld)
  /** @type {number[] | null} */
  let patch = null;
  if (normalized.op === "revisions" && (normalized.action === "accept" || normalized.action === "reject") && Array.isArray(normalized.ids) && normalized.ids.length && typeof scanDocxRevisions === "function") {
    const scan = await scanDocxRevisions(originalFileBytes).catch(() => null);
    const hit = scan ? scan.changes.filter((c) => normalized.ids.includes(c.id)) : [];
    if (hit.length && hit.every((c) => c.part === "body" && Number.isFinite(c.paraIndex) && /^(ins|del|format|paraFormat)$/.test(c.kind))) {
      // skan liczy akapity treści („body”), łatka — wszystkie (jak podgląd): ta sama skala
      const d = await getDocumentXmlDom(originalFileBytes).catch(() => null);
      const bodyPs = d ? collectParagraphElements(d.documentElement, "body") : [];
      const allPs = d ? collectParagraphElements(d.documentElement, "all") : [];
      const idx = [...new Set(hit.map((c) => allPs.indexOf(bodyPs[c.paraIndex])))];
      if (idx.length && idx.every((i) => i >= 0)) patch = idx;
    }
  }
  if (serial !== dwbDocSerial) return stale;
  const pendingBefore = [...pendingDocEdits];
  recordPendingEdit(normalized);
  const beforeEdit = originalFileBytes;
  const { bytes, changeCount } = await buildPatchedDocx(originalFileBytes, pendingDocEdits, xmlOpts);
  if (serial !== dwbDocSerial) return stale;
  // Sugerowanie: czego nie da się zapisać jako poprawki, tego nie robimy (track-changes.js mówi dlaczego)
  // (Akceptuj / Odrzuć to decyzja o zmianach, które już są w pliku — działa zawsze)
  const refused = changeCount > 0 && normalized.op !== "revisions" && typeof dwbTrack !== "undefined" && await dwbTrack.refuse(beforeEdit, bytes);
  if (serial !== dwbDocSerial) return stale;
  if (refused) {
    pendingDocEdits = pendingBefore;
    return { n: 0, reload: false, refused: true };
  }
  pendingDocEdits = [];
  originalFileBytes = bytes;
  // Akceptuj/Odrzuć podczas śledzenia — to samo w pliku „przed” (bez nowych poprawek)
  if (normalized.op === "revisions" && typeof dwbTrack !== "undefined") await dwbTrack.mirrorRevisions(normalized, pendingBefore.length ? null : beforeEdit);
  // quiet: operacja, którą ekran już pokazuje (np. przesunięta ramka pola tekstowego) — bez przerysowania
  if (normalized.quiet && changeCount > 0) return { n: changeCount, reload: false, quiet: true };
  if (docEditIsQuiet(normalized) && changeCount > 0
    && (await getDocumentXmlString(beforeEdit)) === (await getDocumentXmlString(bytes))) return { n: changeCount, reload: false, quiet: true };
  return { n: changeCount, reload: true, patch };
}
