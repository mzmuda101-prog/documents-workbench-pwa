// UI controls: theme, sidebar, file pickers, save, network, SW updates.

function syncLangSwitchPill() {
  const switchEl = document.getElementById("langSwitch");
  if (!switchEl) return;
  const active = switchEl.querySelector(".lang-button.is-active");
  if (!active) return;
  const switchRect = switchEl.getBoundingClientRect();
  const rect = active.getBoundingClientRect();
  const pad = 4;
  const x = Math.max(0, rect.left - switchRect.left - pad);
  const maxX = switchRect.width - rect.width - pad * 2;
  switchEl.style.setProperty("--lang-pill-x", `${Math.min(x, Math.max(0, maxX))}px`);
  switchEl.style.setProperty("--lang-pill-width", `${rect.width}px`);
  switchEl.classList.add("is-ready");
}

// Zamykanie z niezapisanymi zmianami: Zapisz / Nie zapisuj / Anuluj — jak Word (audyt D13).
// Zwraca true, gdy dokument zamknięto.
let closeWaits = false;
async function requestCloseDocument() {
  if (!originalFileBytes || closeWaits) return false;
  // trwające Cofnij / Ponów należy do tego dokumentu: dokończone później trafiłoby do następnej karty
  const serial = dwbDocSerial;
  closeWaits = true;
  await dwbUndo.idle();
  closeWaits = false;
  if (serial !== dwbDocSerial) return false;
  if (hasUnsavedChanges) {
    const answer = await askSaveChanges(currentFileName);
    if (!answer || docMoved(serial)) return false; // w trakcie pytania na wierzch wszedł inny plik: ten zostaje, a pytany czeka na swojej karcie
    if (answer === "save") {
      await saveDocument();
      if (docMoved(serial) || hasUnsavedChanges) return false; // zapis anulowany / nieudany — dokument zostaje
    }
  }
  clearDocumentState();
  setStatus(t("noFile"));
  toast(t("docClosed"), "info");
  return true;
}

// ── motyw: Systemowy / Jasny / Ciemny (kontrakt UX §1) ─────────────────────────────────────
// Systemowy = brak klucza + nasłuch prefers-color-scheme na żywo. Dawniej pierwsze kliknięcie
// zapisywało motyw na stałe i apka przestawała iść za systemem (audyt D9).
const themeMq = window.matchMedia ? window.matchMedia("(prefers-color-scheme: dark)") : null;
function getThemePref() {
  /** @type {string | null} */
  let v = null;
  try { v = localStorage.getItem(THEME_KEY); } catch (_) {}
  return v === "dark" || v === "light" ? v : "system";
}
function applyThemePref() {
  const pref = getThemePref();
  const dark = pref === "dark" || (pref === "system" && !!themeMq?.matches);
  rootEl.setAttribute("data-theme", dark ? "dark" : "light");
  document.querySelectorAll('meta[name="theme-color"]').forEach((m) => m.setAttribute("content", dark ? "#0b1018" : "#e8ecf4"));
  /** @type {NodeListOf<HTMLElement>} */ (document.querySelectorAll("#themeSeg [data-theme-pref]")).forEach((b) => {
    const on = b.dataset.themePref === pref;
    b.classList.toggle("is-on", on);
    b.setAttribute("aria-pressed", String(on));
  });
}
function setThemePref(pref) {
  try {
    if (pref === "light" || pref === "dark") localStorage.setItem(THEME_KEY, pref);
    else localStorage.removeItem(THEME_KEY);
  } catch (_) {}
  applyThemePref();
}
function initTheme() {
  applyThemePref();
  document.getElementById("themeSeg")?.addEventListener("click", (e) => {
    const b = /** @type {HTMLElement | null} */ (/** @type {Element} */ (e.target).closest("[data-theme-pref]"));
    if (b) setThemePref(b.dataset.themePref);
  });
  const onSys = () => { if (getThemePref() === "system") applyThemePref(); };
  if (themeMq?.addEventListener) themeMq.addEventListener("change", onSys);
  else if (themeMq?.addListener) themeMq.addListener(onSys);
}

function initIntroSplash() {
  const splash = document.getElementById("heroSplash");
  const vid = /** @type {HTMLVideoElement | null} */ (document.getElementById("introVideo"));
  if (!splash) return;

  // film wisiał w pamięci do końca sesji, a na telefonie liczy się każdy dekoder
  const freeSplash = () => {
    if (vid) { vid.pause(); vid.removeAttribute("src"); vid.load(); }
    splash.remove();
    document.body.classList.remove("splashing");
  };
  if (rootEl.classList.contains("no-intro")) { // decyzja zapadła w theme-boot.js
    freeSplash();
    return;
  }

  document.body.classList.add("splashing");

  // Intro znika dopiero, gdy OBA warunki są spełnione: film się skończył i aplikacja pod spodem
  // jest gotowa (load + czcionki + 2 klatki). Pomiar 2026-10-01: gotowość ≤ 0,05 s po starcie
  // filmu nawet przy CPU ×6 i wolnym 4G. Film trwa INTRO_MS (prośba Mateusza: 2 s, nie krócej).
  // Od 2026-10-01 plik (mateusz-intro-2s.mp4) MA już 2 s przy 60 kl./s — dawniej 5,6 s grane
  // 2,8× szybciej: przeglądarka dekodowała ~168 kl./s i wyrzucała klatki nierówno (2–3 naraz),
  // co wyglądało jak przycinanie (zgłoszenie Mateusza). Tempo niżej zostaje jako zabezpieczenie
  // dla dłuższego pliku. Gdyby ładowanie trwało dłużej, zostaje ostatnia klatka aż do gotowości.
  const INTRO_MS = 2000;
  const introRate = () => (vid && vid.duration > 0 && Number.isFinite(vid.duration) ? Math.min(4, Math.max(1, (vid.duration * 1000) / INTRO_MS)) : 2.8);
  const INTRO_MAX_MS = 15000; // bezpiecznik: nigdy nie wisi na intro
  let videoDone = !vid;
  let appReady = false;
  let maxTimer = 0;

  const hideSplash = () => {
    if (!splash || splash.classList.contains("hide")) return;
    clearTimeout(maxTimer);
    splash.classList.add("hide");
    // bez pamięci przeglądarki intro zagra znowu; każda pamięć osobno, bo zablokowana bywa tylko jedna
    try { sessionStorage.setItem(INTRO_PLAYED_KEY, "true"); } catch (_) {}
    try { localStorage.setItem(INTRO_AT_KEY, String(Date.now())); } catch (_) {}
    // ekran startowy wchodzi raz, gdy intro gaśnie (CSS .intro-reveal); potem klasa znika,
    // żeby powrót do pustego ekranu po zamknięciu dokumentu nie powtarzał wejścia
    const empty = document.getElementById("emptyState");
    empty?.classList.add("intro-reveal");
    setTimeout(() => {
      freeSplash();
      empty?.classList.remove("intro-reveal");
    }, 700);
  };
  const maybeHide = () => { if (videoDone && appReady) hideSplash(); };
  const finishVideo = () => { videoDone = true; maybeHide(); };

  const markReady = () => {
    const fonts = document.fonts?.ready || Promise.resolve();
    fonts.catch(() => {}).then(() => requestAnimationFrame(() => requestAnimationFrame(() => { appReady = true; maybeHide(); })));
  };
  if (document.readyState === "complete") markReady();
  else window.addEventListener("load", markReady, { once: true });
  maxTimer = setTimeout(hideSplash, INTRO_MAX_MS);

  if (vid) {
    vid.addEventListener("ended", finishVideo, { once: true });
    try {
      vid.currentTime = 0;
      vid.muted = true;
      vid.defaultPlaybackRate = introRate();
      vid.playbackRate = introRate();
      // długość filmu znana dopiero z metadanych — wtedy tempo dokładnie na INTRO_MS
      vid.addEventListener("loadedmetadata", () => { vid.playbackRate = introRate(); }, { once: true });
      const playPromise = vid.play();
      // autoodtwarzanie zablokowane (np. tryb oszczędzania energii) — bez filmu, ale dalej
      // zakrywamy ładowanie aż do gotowości aplikacji
      if (playPromise && typeof playPromise.catch === "function") playPromise.catch(finishVideo);
    } catch {
      finishVideo();
    }
  }
}

// szybkie przełączenie (np. z listy skrótów / testów) — zapisuje wybór jasny/ciemny
function toggleTheme() {
  setThemePref(rootEl.getAttribute("data-theme") === "dark" ? "light" : "dark");
}

function syncNetworkBadge() {
  if (!networkBadge) return;
  const online = navigator.onLine;
  networkBadge.textContent = online ? t("online") : t("offline");
  networkBadge.classList.toggle("offline", !online);
}

function syncSidebarHandle() {
  if (!panelHandle) return;
  const sidebar = document.querySelector(".sidebar");
  const open = isSidebarOpen();
  panelHandle.textContent = "";
  panelHandle.setAttribute("aria-expanded", open ? "true" : "false");
  panelHandle.setAttribute("aria-label", open ? t("sidebarCloseAria") : t("sidebarOpenAria"));
  panelHandle.setAttribute("data-hint-pl", open ? "Schowaj sidebar" : "Wysuń sidebar");
  panelHandle.setAttribute("data-hint-en", open ? "Hide the sidebar" : "Open the sidebar");
  panelHandle.style.setProperty("--handle-open-label", `"${t("sidebarHandleLabel")}"`);
  panelHandle.style.setProperty("--handle-close-label", `"${t("sidebarHandleCloseLabel")}"`);
  panelHandle.style.setProperty("--handle-hide-panel-label", `"${t("sidebarHandleHideLabel")}"`);
  if (open && sidebar) {
    const rect = sidebar.getBoundingClientRect();
    const overlap = 8; // [EN] sit on the sidebar’s right edge, same as Sheet
    panelHandle.style.left = `${Math.max(8, Math.round(rect.right - overlap))}px`;
  } else {
    panelHandle.style.removeProperty("left");
  }
}

async function downloadBytes(bytes, name) {
  const blob = new Blob([bytes], {
    type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  });
  downloadBlob(blob, name);
}

// Prawo zapisu do otwartego pliku. Tylko gdy mamy jego uchwyt (Chrome/Edge: „Otwórz” albo
// przeciągnięcie pliku) — inaczej null i „Zapisz” idzie w „Zapisz jako” (okno ZAPISU).
// Dawniej bez uchwytu otwierało się okno OTWIERANIA („wskaż plik do nadpisania”) — mylące:
// wyglądało jak otwieranie od nowa (zgłoszenie Mateusza, Windows, 2026-10-01).
async function ensureWriteAccess() {
  if (!fileHandle || typeof fileHandle.createWritable !== "function") return null;
  try {
    let perm = await fileHandle.queryPermission({ mode: "readwrite" });
    if (perm !== "granted") perm = await fileHandle.requestPermission({ mode: "readwrite" });
    return perm === "granted" ? fileHandle : null;
  } catch (_) {
    return null; // np. wygasła aktywacja użytkownika — wtedy zapis kopii
  }
}

let overwriteConfirmedFor = null; // „Nadpisać oryginalny plik?” — raz na plik, nie przy każdym zapisie

// Pisanie do wskazanego pliku; przeglądarka podmienia plik dopiero przy close(), więc przerwany zapis nic nie psuje
async function writeToHandle(handle, disk, serial) {
  const writable = await handle.createWritable();
  try {
    if (docMoved(serial)) { await writable.abort?.().catch(() => {}); return false; }
    await writable.write(disk);
    await writable.close();
  } catch (writeErr) {
    await writable.abort?.().catch(() => {});
    throw writeErr;
  }
  return true;
}

// Strażnik znalazł wadę albo stratę, której w pliku nie było: oryginał zostaje, człowiek decyduje
async function askStoppedSave(found, serial) {
  const answer = await appDialog({
    title: t("guardTitle"),
    message: `${found.what.join(" ")}\n\n${t("guardMsg")}`,
    docBound: true,
    actions: [
      { label: t("guardSaveCopy"), value: "copy", kind: "primary" },
      { label: t("guardSaveAnyway"), value: "anyway", kind: "secondary" },
      { label: t("dlgCancel"), value: null, kind: "secondary" },
    ],
  });
  if (!answer || docMoved(serial)) return;
  if (answer === "copy") await saveDocumentAs({ copy: true });
  else await saveDocument({ force: true });
}

// emptied — nazwa pliku wskazanego w oknie zapisu, który przeglądarka zdążyła wyczyścić
// Dokument wrócił sam z kopii albo człowiek zostawił swoje zmiany, choć plik na dysku jest już inny:
// przed nadpisaniem porównaj odcisk i zapytaj. Pytamy też, gdy pliku nie da się odczytać: brak odpowiedzi to nie zgoda.
/** @param {any} handle @param {{ size: number, lastModified: number }} stamp @param {number} serial */
async function mayOverwriteChanged(handle, stamp, serial) {
  const now = await readDisk(handle);
  if (docMoved(serial)) return false;
  if (sameDisk(now, stamp)) return true;
  const answer = await appDialog({
    title: t(now ? "diskChangedTitle" : "diskUnknownTitle"), message: t(now ? "diskChangedMsg" : "diskUnknownMsg", { name: handle.name || currentFileName }), docBound: true,
    actions: [
      { label: t("guardSaveCopy"), value: "copy", kind: "primary" },
      { label: t("diskChangedOverwrite"), value: "over", kind: "danger" },
      { label: t("dlgCancel"), value: null, kind: "secondary" },
    ],
  });
  if (!answer || docMoved(serial)) return false;
  if (answer === "copy") await saveDocumentAs({ copy: true });
  return answer === "over";
}
/** Odcisk pliku na dysku albo null, gdy nie da się go odczytać. @param {any} handle */
async function readDisk(handle) {
  try { return diskStamp(await dwbVersions.within(handle.getFile())); } catch (_) { return null; }
}
// Po zapisie: od teraz z tym porównujemy plik na dysku. Dysk nie odpowiedział = nie wiadomo, więc następny zapis zapyta
/** @param {any} handle @param {number} serial @param {number} size */
async function noteDisk(handle, serial, size) {
  const now = (await readDisk(handle)) || { size, lastModified: 0, unsure: true };
  if (serial === dwbDocSerial) currentFileStamp = now;
}

function saveFailed(e, emptied = "") {
  log(String(e?.message || e), "error");
  if (e?.seal) toast(emptied ? t("passSaveEmptied", { name: emptied }) : t("passSaveFailed"), "error");
  else toast(t("saveFailed"), "error", { details: e?.message });
}

// force — „Zapisz mimo to” po ostrzeżeniu strażnika
async function saveDocument({ force = false } = {}) {
  if (!originalFileBytes) {
    toast(t("noFileToSave"), "warning");
    return;
  }
  if (currentFileType === "pdf") {
    downloadBlob(new Blob([originalFileBytes], { type: "application/pdf" }), currentFileName || "dokument.pdf");
    return;
  }
  const serial = dwbDocSerial;
  const tbText = typeof dwbTextbox !== "undefined" ? dwbTextbox.settle?.() : null; // pisanie w polu tekstowym — do pliku
  if (tbText) await tbText.catch(() => {});
  const imgNudgePending = typeof composeUi !== "undefined" ? composeUi.flushImageNudge?.() : null;
  if (imgNudgePending) await imgNudgePending.catch(() => {});
  if (docMoved(serial)) return; // „Zapisz” dotyczyło poprzedniego dokumentu
  // Uprawnienie PRZED budowaniem pliku: requestPermission wymaga świeżego kliknięcia,
  // a przy dużym dokumencie budowanie trwa — przeglądarka odrzuciłaby pytanie.
  const handle = await ensureWriteAccess();
  if (docMoved(serial)) return;
  if (!handle) {
    await saveDocumentAs();
    return;
  }
  if (currentFileStamp?.unsure && !(await mayOverwriteChanged(handle, currentFileStamp, serial))) return;
  if (overwriteConfirmedFor !== handle) {
    const ok = await appConfirm(t("saveInPlaceWarn", { name: handle.name || currentFileName || "" }), { title: t("saveInPlaceTitle"), ok: t("saveInPlaceOk"), docBound: true });
    if (docMoved(serial) || !ok) return;
    overwriteConfirmedFor = handle;
  }
  setLoading(true, t("savingFile"));
  /** @type {{ what: string[] } | null} */
  let found = null;
  try {
    const before = await dwbVersions.beforeOverwrite(handle);
    const name = handle.name || currentFileName;
    const res = await withSavedFile((disk) => writeToHandle(handle, disk, serial), serial, force ? "skip" : "stop");
    found = res.ok ? null : res.found;
    if (!res.ok) return;
    toast(t("saveDone"), "success");
    dwbVersions.saved(res.disk, { name, handle, before, open: res.open, doc: res.doc });
    if (serial !== dwbDocSerial) return; // plik zapisany, ale na wierzchu jest już inny dokument
    await noteDisk(handle, serial, res.disk.byteLength);
    if (typeof closeMobileSidebarIfOpen === "function") closeMobileSidebarIfOpen();
  } catch (e) {
    saveFailed(e);
  } finally {
    setLoading(false);
    if (found && !docMoved(serial)) await askStoppedSave(found, serial); // po zwolnieniu pliku: „kopia” zapisuje od nowa
  }
}

// Zapis pod wyłącznym dostępem do pliku, gdy ekran = plik + wpisane litery (withSettledDocument; w trakcie Cofnij albo
// przerysowania strażnik porównywał nowy plik ze starym widokiem i alarmował bez powodu): budowa → strażnik → write(disk) → stan po zapisie.
// Enter/Backspace w trakcie widać od razu, a jego przebudowa czeka i liczy już na zapisanym pliku
// (dawniej budowała obok na starym, a zapis nadpisywał jej wynik — podgląd i plik rozjeżdżały się).
// „Zapisano” gasi „Zapisz” tylko, gdy od zbudowania pliku nic się nie zmieniło — tekst wpisany
// w trakcie zapisu dalej czeka (dawniej znikało ostrzeżenie przy zamykaniu, a szkic był kasowany).
// write zwraca false = nic nie zapisano (np. Anuluj w pytaniu o nazwę). serial — dokument, który zapisujemy:
// gdy w trakcie otwarto inny, do pliku nie trafia nic z nowego, a stan nowego (bajty, „zapisane”) zostaje.
// disk — bajty na dysk: przy śledzeniu zmian z poprawkami, w aplikacji zostaje czysty stan (dalej śledzimy).
// Strażnik (dwbGuard) sprawdza je PRZED zapisem; guard: "stop" = znalezisko wstrzymuje zapis, "warn" = tylko wraca
// w found (nowy plik niczego nie nadpisuje), "skip" = człowiek już wie i chce zapisać.
async function withSavedFile(write, serial, guard) {
  /** @type {{ ok: boolean, found: { what: string[] } | null, disk: any, open: any, doc: any }} */
  const res = { ok: false, found: null, disk: null, open: null, doc: null };
  await withSettledDocument(async () => {
    if (docMoved(serial)) return;
    const lock = dwbPass.lock();
    const gen = inlineStructuralGen;
    const shot = dwbGuard.shot(); // ta sama chwila, w której budowa zbiera zmiany z ekranu
    dwbUndo.breakTyping(); // dopisane w trakcie zapisu to osobny krok: Cofnij zabierze tylko to, czego nie ma na dysku
    const inlineEdits = collectInlineParagraphEdits(); // to samo, co za chwilę weźmie budowa pliku
    forgetPristine(inlineEdits);
    const bytes = await buildDocumentForSaveNow();
    if (docMoved(serial) || !bytes) return;
    res.disk = typeof dwbTrack !== "undefined" ? await dwbTrack.bytesForDisk(bytes) : bytes;
    if (docMoved(serial)) return;
    if (guard !== "skip") res.found = await dwbGuard.check(res.disk, bytes, shot);
    if (docMoved(serial) || (res.found && guard === "stop")) return;
    const open = res.disk;
    res.disk = await dwbPass.seal(open, lock); // ostatni krok: dalej (dysk, pobranie, „Poprzednie wersje”) idzie już tylko plik z hasłem
    if (lock && docMoved(serial)) return;
    if (lock) res.open = open;
    res.doc = dwbVersions.snapshot();
    if (!(await write(res.disk))) return;
    res.ok = true;
    if (serial !== dwbDocSerial) return;
    dwbGuard.saved(open, bytes);
    pendingDocEdits = [];
    originalFileBytes = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
    await refreshBaselineIfUnmoved(originalFileBytes, gen);
    if (serial !== dwbDocSerial) return;
    if (typeof dwbNotes !== "undefined") dwbNotes.rebase(inlineEdits);
    const changedSince = gen !== inlineStructuralGen || collectInlineParagraphEdits().length > 0;
    setDirtyState(changedSince);
    if (changedSince) dwbUndo.unsaved(originalFileBytes);
  });
  return res;
}

// Odpowiedź dysku albo null, gdy nie przyszła na czas: zerwany dysk sieciowy potrafi nie odpowiedzieć nigdy.
/** @template T @param {Promise<T>} answer @param {number} ms @returns {Promise<T | null>} */
function withinTime(answer, ms) {
  return Promise.race([answer, new Promise((r) => { setTimeout(() => r(null), ms); })]);
}

// Czy w oknie „Zapisz jako kopię” wskazano sam oryginał. Przeglądarka czyści istniejący plik już przy wyborze, więc jego
// treść sprzed okna (kept, może się jeszcze czytać) wraca na miejsce. Fałsz także wtedy, gdy nie ma czego oddać: odczyt się
// nie udał, trwa za długo albo skończył się po wyczyszczeniu i dał 0 bajtów (to nie jest dawna treść).
async function pickedOriginal(original, handle, kept) {
  try {
    if (!original || !(await original.isSameEntry(handle))) return false;
    if ((await handle.getFile()).size) return true;
    const old = await withinTime(kept, 4000);
    return !!old?.byteLength && await writeToHandle(handle, old, dwbDocSerial);
  } catch (e) {
    log(String(e?.message || e), "error");
    return false;
  }
}

// copy — „Zapisz jako kopię” po ostrzeżeniu strażnika: nazwa na pewno inna niż oryginału, ostrzeżenie już było
async function saveDocumentAs({ copy = false } = {}) {
  if (!originalFileBytes) {
    toast(t("noFileToSave"), "warning");
    return;
  }
  if (currentFileType === "pdf") {
    downloadBlob(new Blob([originalFileBytes], { type: "application/pdf" }), currentFileName || "dokument.pdf");
    return;
  }
  const serial = dwbDocSerial;
  const tbText = typeof dwbTextbox !== "undefined" ? dwbTextbox.settle?.() : null; // pisanie w polu tekstowym — do pliku
  if (tbText) await tbText.catch(() => {});
  const imgNudgePending = typeof composeUi !== "undefined" ? composeUi.flushImageNudge?.() : null;
  if (imgNudgePending) await imgNudgePending.catch(() => {});
  if (docMoved(serial)) return;
  const base = (currentFileName || "document.docx").replace(/\.docx$/i, "");
  // „_edited” tylko przy pliku z dysku (żeby nie nadpisać oryginału) i bez dublowania;
  // dokument nowy / z PDF-a / ze zdjęcia nie ma oryginału — sama nazwa
  const suggested = copy ? `${base}${t("guardCopySuffix")}.docx` : currentFileFresh || /_edited$/i.test(base) ? `${base}.docx` : `${base}_edited.docx`;
  // Budowa pliku PO oknie wyboru: na dużym dokumencie trwa sekundy, a showSaveFilePicker
  // wymaga świeżego gestu użytkownika — inaczej SecurityError i ciche przejście na prompt().
  // Nowy plik niczego nie nadpisuje, więc strażnik nie wstrzymuje zapisu, tylko mówi, co jest nie tak
  const done = (msg, found) => {
    if (found && !copy) toast(t("guardSavedWarn", { what: found.what.join(" ") }), "warning");
    else toast(msg, "success");
  };

  if (window.showSaveFilePicker) {
    let handle;
    const own = copy || dwbPass.lock() ? fileHandle : null; // zapis z hasłem może paść już po wyczyszczeniu wskazanego pliku
    const original = copy ? own : null;
    const kept = own ? own.getFile().then((f) => f.arrayBuffer()).then((b) => new Uint8Array(b)).catch(() => null) : null;
    // Najwyżej sekunda czekania: okno zapisu wymaga świeżego kliknięcia (Chrome: 5 s), a z wolnego dysku sieciowego plik czyta
    // się dłużej i zamiast okna było zwykłe pobranie. Reszta doczyta się, gdy człowiek wybiera miejsce.
    const old = kept && await withinTime(kept, 1000);
    // Kopia po ostrzeżeniu strażnika bez dawnej treści oryginału w ręku: wskazanie go w oknie zapisu zniszczyłoby go na dobre,
    // więc bez okna. Pobranie (niżej) nigdy niczego nie nadpisuje.
    const safe = !original || !!old?.byteLength;
    if (safe) try {
      handle = await window.showSaveFilePicker({
        suggestedName: suggested,
        types: [{
          description: "Word Document",
          accept: { "application/vnd.openxmlformats-officedocument.wordprocessingml.document": [".docx"] },
        }],
      });
    } catch (e) {
      if (e && e.name === "AbortError") return;
      handle = null; // brak gestu użytkownika itp. — niżej pobranie
    }
    if (handle && await pickedOriginal(original, handle, kept)) {
      if (docMoved(serial)) return;
      const again = await appConfirm(t("guardPickedOriginal"), { title: t("guardTitle"), ok: t("guardPickOther"), docBound: true });
      if (again && !docMoved(serial)) await saveDocumentAs({ copy: true });
      return;
    }
    if (docMoved(serial)) return; // w oknie wyboru wskazano plik dla poprzedniego dokumentu
    if (handle) {
      /** @type {Record<string, any> | null} */
      let res = null;
      const before = await dwbVersions.beforeOverwrite(handle); // Chrome czyści istniejący plik już w oknie wyboru, wtedy null
      try {
        res = await withSavedFile((disk) => writeToHandle(handle, disk, serial), serial, "warn");
        if (!res.ok) return;
      } catch (e) {
        if (e?.seal) { // bez hasła nie ma czego ratować pobraniem
          const empty = (await withinTime(handle.getFile().then((f) => !f.size).catch(() => false), 4000)) !== false; // brak odpowiedzi: przeglądarka już go wyczyściła
          const back = empty && await pickedOriginal(own, handle, kept); // wskazany własny plik: wraca jego dawna treść
          saveFailed(e, empty && !back ? handle.name || suggested : "");
          return;
        }
        // zapis przez okno wyboru nie wyszedł (np. wadliwe File System Access) — ratunek: pobranie
        log(String(e?.message || e), "error");
        res = null;
      }
      if (res) dwbVersions.saved(res.disk, { name: handle.name || suggested, handle, before, saveAs: true, open: res.open, doc: res.doc });
      if (serial !== dwbDocSerial) { if (res) done(t("saveDone"), res.found); else docMoved(serial); return; } // uchwyt i nazwa nie dla nowego dokumentu
      if (res) {
        fileHandle = handle;
        overwriteConfirmedFor = handle; // sam wybrał ten plik w oknie zapisu — kolejne „Zapisz” bez pytania
        currentFileName = handle.name || suggested;
        currentFileFresh = false; // jest już na dysku
        setFileUi(currentFileName, res.disk.byteLength);
        done(t("saveDone"), res.found);
        if (typeof closeMobileSidebarIfOpen === "function") closeMobileSidebarIfOpen();
        await noteDisk(handle, serial, res.disk.byteLength);
        return;
      }
    }
  }

  // Bez okna zapisu (Safari, iPhone): nazwa we własnym okienku PRZED budową pliku — systemowy
  // prompt() na iOS przykrywał klawiaturę i wyglądał obco (audyt D15).
  const nameRaw = ((await appPrompt(t("saveAsPrompt"), suggested, { title: t("saveAsTitle"), ok: t("saveAsOk") })) || "").trim();
  if (docMoved(serial) || !nameRaw) return;
  const name = nameRaw.toLowerCase().endsWith(".docx") ? nameRaw : `${nameRaw}.docx`;
  let res;
  try {
    res = await withSavedFile(async (disk) => {
      await downloadBytes(disk, name);
      return true;
    }, serial, "warn");
    if (!res.ok) return;
  } catch (e) {
    saveFailed(e);
    return;
  }
  dwbVersions.saved(res.disk, { name, saveAs: true, open: res.open, doc: res.doc });
  if (serial !== dwbDocSerial) { done(t("saveDownloaded", { name }), res.found); return; }
  fileHandle = null; // „Zapisz” ma dotyczyć pobranego pliku, a nie wracać do oryginału
  currentFileName = name;
  currentFileFresh = false;
  // pobranie: przeglądarka (Safari/iPhone) jeszcze pyta „Pobrać?” — nie mówimy „zapisano”
  done(t("saveDownloaded", { name }), res.found);
  if (typeof closeMobileSidebarIfOpen === "function") closeMobileSidebarIfOpen();
}

// Nowy plik w miejsce dokumentu: z kartami (open-docs.js nadpisuje tę funkcję) bieżący dokument
// zostaje w swojej karcie, więc nie ma czego porzucać — tu tylko zapas bez modułu kart.
function confirmDiscardChanges() {
  return true;
}

async function openFilePicker() {
  if (!confirmDiscardChanges()) return;
  if (window.showOpenFilePicker) {
    try {
      const handles = await window.showOpenFilePicker({
        mode: "readwrite",
        types: [{
          description: "Word / PDF / zdjęcie",
          accept: { "application/vnd.openxmlformats-officedocument.wordprocessingml.document": [".docx"], "application/pdf": [".pdf"], "image/*": [".jpg", ".jpeg", ".png", ".webp", ".heic", ".heif"] },
        }],
        multiple: true, // kilka plików = kilka kart (app/open-docs.js)
      });
      const items = [];
      for (const handle of handles) {
        const file = await handle.getFile();
        // PDF/zdjęcie zamienia się w nowy .docx — jego uchwyt nie może służyć do „Zapisz”
        items.push(detectFileType(file.name, file.type) !== "docx" ? { file } : { file, handle });
      }
      if (typeof openDocumentFiles === "function") await openDocumentFiles(items);
      else await ingestFile(items[0].file, items[0].handle ? { handle: items[0].handle } : {});
      return;
    } catch (e) {
      if (e && e.name === "AbortError") return;
    }
  }
  fileInput?.click();
}

function syncActionButtons() {
  const hasDoc = !!originalFileBytes;
  if (saveBtn) {
    saveBtn.disabled = !hasDoc;
    saveBtn.classList.toggle("primary", hasDoc && hasUnsavedChanges);
  }
  if (saveAsBtn) saveAsBtn.disabled = !hasDoc;
}

function wireFileDrop() {
  if (!dropZone) return;
  dropZone.addEventListener("click", (e) => {
    if (/** @type {Element} */ (e.target).closest("#fileInput")) return;
    openFilePicker();
  });
  ["dragenter", "dragover"].forEach((ev) => {
    dropZone.addEventListener(ev, (e) => {
      e.preventDefault();
      dropZone.classList.add("drag-over");
    });
  });
  ["dragleave", "drop"].forEach((ev) => {
    dropZone.addEventListener(ev, (e) => {
      e.preventDefault();
      dropZone.classList.remove("drag-over");
    });
  });
  dropZone.addEventListener("drop", (e) => {
    const files = Array.from(e.dataTransfer?.files || []);
    if (files.length > 1 && typeof openDocumentFiles === "function") openDocumentFiles(files.map((file) => ({ file })));
    else if (files[0]) ingestDroppedFile(files[0], droppedFileHandle(e));
  });
}

// Upuszczony plik: w Chrome/Edge da się z niego wziąć uchwyt (jak z „Otwórz”), więc późniejsze
// „Zapisz” nadpisze ten plik. Wołać SYNCHRONICZNIE w zdarzeniu drop (potem dane znikają).
function droppedFileHandle(e) {
  const item = Array.from(e.dataTransfer?.items || []).find((i) => i.kind === "file");
  return item && typeof item.getAsFileSystemHandle === "function" ? item.getAsFileSystemHandle().catch(() => null) : Promise.resolve(null);
}
async function ingestDroppedFile(file, handlePromise) {
  const handle = await handlePromise;
  return ingestFile(file, handle?.kind === "file" ? { handle } : {});
}

// Przeładowanie (Aktualizuj / Odśwież aplikację) przy niezapisanych zmianach (audyt D12):
// praca idzie do szkicu (drafts.js) i po starcie nowej wersji wraca SAMA — bez karty „Niezapisana
// praca” i bez straszenia, że przepadnie. Pytamy tylko, gdy szkicu nie da się zapisać (PDF
// w trakcie, tryb prywatny). Po zgodzie przeglądarka nie pyta drugi raz (beforeunload w bootstrap.js).
let reloadConfirmed = false;
async function confirmReloadWithUnsaved() {
  if (!hasUnsavedChanges || reloadConfirmed) return true;
  if (typeof dwbDrafts !== "undefined" && dwbDrafts.carryOverReload && (await dwbDrafts.carryOverReload())) {
    reloadConfirmed = true;
    toast(t("reloadCarry"), "info");
    return true;
  }
  const ok = await appConfirm(t("reloadUnsavedWarn"), { title: t("reloadUnsavedTitle"), ok: t("reloadUnsavedOk"), danger: true });
  if (!ok) return false;
  reloadConfirmed = true;
  return true;
}

async function hardRefreshApp() {
  if (!(await confirmReloadWithUnsaved())) return;
  // Sygnał NATYCHMIAST po kliknięciu — czyszczenie cache i update() potrafią na
  // telefonie trwać sekundę i dłużej, a bez toastu klik wyglądał na niezłapany.
  toast(t("cacheRefresh"), "info");
  try {
    if ("serviceWorker" in navigator) {
      const registrations = await navigator.serviceWorker.getRegistrations();
      await Promise.all(registrations.map((registration) => registration.update().catch(() => {})));
      // Czekająca nowa wersja NIE włącza się sama przy przeładowaniu (stara dalej trzyma
      // stronę) — bez tego po przeładowaniu znów było „Aktualizuj”. Każemy jej przejąć
      // i chwilę czekamy, aż przejmie.
      const waiting = registrations.map((r) => r.waiting).filter(Boolean);
      if (waiting.length) {
        const took = new Promise((resolve) => navigator.serviceWorker.addEventListener("controllerchange", resolve, { once: true }));
        waiting.forEach((w) => w?.postMessage({ type: "SKIP_WAITING" }));
        await Promise.race([took, new Promise((r) => setTimeout(r, 3000))]);
      }
    }
    if ("caches" in window) {
      const keys = await caches.keys();
      // tylko kod aplikacji: kroje dokumentów (pobrane, mają przetrwać aktualizacje — sw.js) i plik
      // udostępniony do apki, jeszcze nieotwarty (launch-files.js), zostają
      const keepCaches = new Set(["docs-wb-docfonts-1", "docs-wb-share"]);
      await Promise.all(keys.filter((key) => key.startsWith("docs-wb-") && !keepCaches.has(key)).map((key) => caches.delete(key).catch(() => false)));
    }
  } catch {
    // cache/SW nie dały się posprzątać — i tak przeładuj, toast już poszedł
  }
  window.location.reload();
}

function registerServiceWorker() {
  if (!("serviceWorker" in navigator)) return;
  /** @type {ServiceWorker | null} */
  let waitingServiceWorker = null;
  let refreshingForUpdate = false;

  const showAppUpdate = (worker) => {
    waitingServiceWorker = worker;
    if (!appUpdateBtn) return;
    appUpdateBtn.classList.remove("hidden");
    toast(t("updateAvailable"), "info");
  };

  if (appUpdateBtn) {
    appUpdateBtn.addEventListener("click", async () => {
      if (appUpdateBtn.classList.contains("is-busy")) return;
      if (!(await confirmReloadWithUnsaved())) return;
      // Najpierw WIDOCZNA zmiana stanu, dopiero potem robota — aktywacja nowego workera
      // i przeładowanie trwają od kilkuset ms do paru sekund.
      appUpdateBtn.classList.add("is-busy");
      appUpdateBtn.setAttribute("aria-busy", "true");
      appUpdateBtn.disabled = true;
      appUpdateBtn.textContent = t("refreshingApp");
      if (!waitingServiceWorker) {
        hardRefreshApp();
        return;
      }
      // Przeładowanie robi controllerchange (niżej) — dopiero gdy nowy SW przejął stronę.
      // Dawniej reload szedł od razu i strona wstawała jeszcze pod starym workerem.
      waitingServiceWorker.postMessage({ type: "SKIP_WAITING" });
      // Bezpiecznik: gdyby nowy worker nie przejął kontroli, nie zostawiaj wiecznego
      // „Odświeżam…" — po 4 s twarda ścieżka (czyszczenie cache + reload).
      window.setTimeout(() => {
        if (!refreshingForUpdate) hardRefreshApp();
      }, 4000);
    });
  }

  // Strona była JUŻ kontrolowana przy starcie → późniejszy controllerchange = aktualizacja
  // → przeładuj. Przy pierwszym wejściu controllerchange pochodzi z clients.claim() — to
  // nie aktualizacja, więc bez zbędnego mignięcia.
  const hadControllerAtStart = !!navigator.serviceWorker.controller;
  navigator.serviceWorker.addEventListener("controllerchange", () => {
    if (refreshingForUpdate || !hadControllerAtStart) return;
    // Aktualizację kliknięto w INNYM oknie aplikacji (np. drugi plik z „Otwórz za pomocą”),
    // a tu są niezapisane zmiany — nie przeładowuj sam; „Aktualizuj” zostaje na później.
    if (hasUnsavedChanges && !reloadConfirmed) {
      waitingServiceWorker = null; // nowa wersja już działa — „Aktualizuj” = zwykłe przeładowanie
      if (appUpdateBtn) {
        appUpdateBtn.classList.remove("hidden", "is-busy");
        appUpdateBtn.disabled = false;
        appUpdateBtn.removeAttribute("aria-busy");
        appUpdateBtn.textContent = t("updateApp");
      }
      toast(t("updateWaitsForSave"), "info");
      return;
    }
    refreshingForUpdate = true;
    window.location.reload();
  });

  // Stały adres: nowe wydanie wykrywa porównanie treści sw.js (update() omija pamięć przeglądarki).
  // Dawniej ?v= w adresie: po „Aktualizuj” strona nowej wersji rejestrowała NOWY adres, a ten
  // instalował się drugi raz i „Aktualizuj” wracało, choć wersja była już nowa.
  navigator.serviceWorker.register("./sw.js").then((registration) => {
    if (registration.waiting && navigator.serviceWorker.controller) showAppUpdate(registration.waiting);
    registration.addEventListener("updatefound", () => {
      const worker = registration.installing;
      if (!worker) return;
      worker.addEventListener("statechange", () => {
        if (worker.state === "installed" && navigator.serviceWorker.controller) showAppUpdate(worker);
      });
    });
    // PWA wznowiona z tła / trzymana otwarta: sprawdzaj nową wersję przy powrocie na
    // pierwszy plan i co 30 min — inaczej z ikony siedzi się na starym buildzie.
    const checkForUpdate = () => registration.update().catch(() => {});
    document.addEventListener("visibilitychange", () => {
      if (document.visibilityState === "visible") checkForUpdate();
    });
    window.setInterval(checkForUpdate, 30 * 60 * 1000);
  }).catch(() => { window.dispatchEvent(new Event("dwb:sw-failed")); }); // offline-status.js: „nie zadziała bez internetu”
}

if (brandRefresh) brandRefresh.addEventListener("click", hardRefreshApp);
if (closeDocBtn) closeDocBtn.addEventListener("click", requestCloseDocument);
const closeDocPanelBtn = document.getElementById("closeDocPanelBtn");
if (closeDocPanelBtn) closeDocPanelBtn.addEventListener("click", requestCloseDocument);
if (loadBtn) loadBtn.addEventListener("click", openFilePicker);
if (loadSampleBtn) loadSampleBtn.addEventListener("click", () => loadSampleDocument("przewodnik"));
// „Zdjęcie dokumentu”: aparat na telefonie/tablecie (capture), na komputerze wybór zdjęć.
// Kilka zdjęć naraz = jeden dokument z kilkoma stronami (open-docs.js groupPhotos).
const photoDocBtn = document.getElementById("photoDocBtn");
const photoInput = /** @type {HTMLInputElement | null} */ (document.getElementById("photoInput"));
if (photoDocBtn && photoInput) {
  photoDocBtn.addEventListener("click", () => {
    if (typeof confirmDiscardChanges === "function" && !confirmDiscardChanges()) return;
    photoInput.click();
  });
  photoInput.addEventListener("change", () => {
    const files = Array.from(photoInput.files || []);
    photoInput.value = "";
    if (!files.length) return;
    if (typeof openDocumentFiles === "function") openDocumentFiles(files.map((file) => ({ file })));
    else ingestFile(files[0]);
  });
}
if (saveBtn) saveBtn.addEventListener("click", () => saveDocument());
if (saveAsBtn) saveAsBtn.addEventListener("click", () => saveDocumentAs());
if (fileInput) {
  fileInput.addEventListener("change", () => {
    const files = Array.from(fileInput.files || []);
    fileInput.value = "";
    if (files.length > 1 && typeof openDocumentFiles === "function") openDocumentFiles(files.map((file) => ({ file })));
    else if (files[0]) (typeof openDocumentFiles === "function" ? openDocumentFiles([{ file: files[0] }]) : ingestFile(files[0]));
  });
}
const frWorkbenchActive = !!document.getElementById("frScanBtn");
if (searchHighlightBtn && !frWorkbenchActive) {
  searchHighlightBtn.addEventListener("click", runDocumentSearch);
}
if (searchQueryEl && !frWorkbenchActive) {
  searchQueryEl.addEventListener("keydown", (e) => {
    if (e.key === "Enter") runDocumentSearch();
  });
}
if (zoomLevelEl) zoomLevelEl.addEventListener("input", typeof onZoomSliderInput === "function" ? onZoomSliderInput : applyZoom);
if (readModeEl) {
  readModeEl.addEventListener("change", () => {
    readOnlyMode = readModeEl.checked;
    keepDocTextInPlace(syncInlineEditMode); // pasek Edycji znika / wraca nad dokumentem
  });
  docCanvasEl?.classList.add("read-only");
}

/** @type {NodeListOf<HTMLElement>} */ (document.querySelectorAll(".lang-button")).forEach((btn) => {
  btn.addEventListener("click", () => setLanguage(btn.dataset.lang));
});

window.addEventListener("online", syncNetworkBadge);
window.addEventListener("offline", syncNetworkBadge);
window.addEventListener("resize", () => {
  syncDocViewportHeight();
  syncLangSwitchPill();
  if (typeof onViewportChange === "function") onViewportChange();
  if (typeof syncSidebarHandle === "function") syncSidebarHandle();
});

wireFileDrop();
initIntroSplash();
initTheme();
syncNetworkBadge();
syncActionButtons();
registerServiceWorker();
