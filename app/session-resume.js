// @ts-check
// session-resume.js — powrót z tła na telefonie: ciche wznowienie ostatniego dokumentu i zwalnianie pamięci.
//
// iOS i Android ubijają aplikację w tle bez uprzedzenia. Szkic (drafts.js) ratuje niezapisane zmiany, ale czysty dokument
// i PDF nie wracały wcale. Tutaj zostaje migawka dokumentu na wierzchu; start w ciągu 12 h otwiera go bez pytania.
//
// Dwie części: znacznik w localStorage (mały, zapisywany od ręki: miejsce, tryb, zoom, numer szkicu) i plik w IndexedDB
// (tylko czysty dokument, tylko gdy się zmienił). Pasują do siebie po `rev`. Czego pilnujemy:
//   - dokument z hasłem (DOCX i PDF) i plik ponad SESSION_MAX_BYTES nie zostawia tu nic,
//   - szkic zawsze wygrywa z czystą kopią; gdy szkicu brak albo jest nowszy pod innym numerem, zostaje ekran startowy,
//   - przed próbą stawiamy bezpiecznik (TRY_KEY); gdy aplikacja padnie w trakcie, następny start już nie próbuje,
//   - zamknięcie dokumentu od razu kasuje znacznik.
// Karty w tle nie wracają same (osobny etap): ich szkice czekają na ekranie startowym.

const SESSION_KEEP_MS = 12 * 60 * 60 * 1000;
const SESSION_MAX_BYTES = 25 * 1024 * 1024;

/** @typedef {{ win: string, rev: string, at: number, draft: string, dirty: boolean, read?: boolean, anchor?: any, zoom?: number | null, reflow?: boolean, top?: number, fit?: boolean }} SessionMark */
/** @typedef {{ win: string, rev: string, at: number, name: string, type: string, bytes: Uint8Array<ArrayBuffer>, handle: any, stamp: { size: number, lastModified: number } | null, versionsId: string | null, track: any, fresh: boolean }} SessionFile */

const dwbSession = (() => {
  const MARK_KEY = "dwb-session-v1";
  const TRY_KEY = "dwb-session-try-v1";
  const SETTLE_MS = 3000; // tyle ma przeżyć wznowiony dokument, zanim bezpiecznik zniknie
  const newId = () => `${Date.now().toString(36)}${Math.random().toString(36).slice(2, 8)}`;
  // adres czytany teraz: launch-files.js zaraz go czyści, a plik z zewnątrz ma pierwszeństwo
  const cameWithFile = /[?&](?:open|sample)=/.test(location.search);
  let win = newId(); // to okno; po wznowieniu przejmuje numer okna, które zginęło
  let timer = 0;
  let trying = false;
  /** @type {{ bytes: any, name: string, handle: any, rev: string } | null} */
  let stored = null; // co z dokumentu na wierzchu już leży w IndexedDB
  /** @type {Promise<any>} */
  let job = Promise.resolve();
  const inLine = (/** @type {() => Promise<any>} */ fn) => (job = job.then(fn, fn));

  // ── znacznik ───────────────────────────────────────────────────────────────
  /** @param {string} key */
  const lsGet = (key) => { try { return localStorage.getItem(key); } catch (_) { return null; } };
  /** @param {string} key */
  const lsDel = (key) => { try { localStorage.removeItem(key); } catch (_) { /* brak pamięci */ } };
  /** @param {string} key @param {string} value */
  const lsSet = (key, value) => { try { localStorage.setItem(key, value); return true; } catch (_) { return false; } };
  /** @returns {SessionMark | null} */
  function readMark() {
    try { return JSON.parse(lsGet(MARK_KEY) || "null"); } catch (_) { return null; }
  }
  // znacznik innego, żyjącego okna zostaje
  const dropMark = () => { if (readMark()?.win === win) lsDel(MARK_KEY); };

  // ── IndexedDB ──────────────────────────────────────────────────────────────
  /** @type {Promise<IDBDatabase> | null} */
  let dbPromise = null;
  function db() {
    dbPromise ||= /** @type {Promise<IDBDatabase>} */ (new Promise((resolve, reject) => {
      const req = indexedDB.open("dwb-session", 1); // bez indexedDB: wyjątek = odrzucona obietnica
      req.onupgradeneeded = () => { req.result.createObjectStore("files", { keyPath: "win" }); };
      req.onsuccess = () => resolve(req.result);
      req.onerror = () => reject(req.error);
    })).catch((e) => { dbPromise = null; throw e; });
    return dbPromise;
  }
  /** @template T @param {IDBTransactionMode} mode @param {(s: IDBObjectStore) => IDBRequest<T>} fn @returns {Promise<T>} */
  async function tx(mode, fn) {
    const d = await db();
    return new Promise((resolve, reject) => {
      const tr = d.transaction("files", mode);
      const req = fn(tr.objectStore("files"));
      tr.oncomplete = () => resolve(req.result);
      tr.onerror = tr.onabort = () => reject(tr.error);
    });
  }
  /** @param {string} id */
  const delFile = (id) => tx("readwrite", (s) => s.delete(id)).catch(() => {});

  // ── migawka ────────────────────────────────────────────────────────────────
  const pdf = () => currentFileType === "pdf";
  const mayKeep = () => !!originalFileBytes && (pdf() || currentFileType === "docx") && originalFileBytes.byteLength <= SESSION_MAX_BYTES
    && !dwbPass.lock() && !(pdf() && window.dwbPdfViewer.getPassword());
  const isStored = () => !!stored && stored.bytes === originalFileBytes && stored.name === currentFileName && stored.handle === fileHandle;

  /** @returns {Partial<SessionMark>} */
  function place() {
    if (pdf()) return { top: docViewportEl.scrollTop, zoom: window.dwbPdfViewer.getZoom(), fit: window.dwbPdfViewer.isFitMode() };
    const reflow = shouldUseMobileReflow();
    return { read: readOnlyMode, anchor: captureDocScrollAnchor(), reflow, zoom: reflow || getPageFitMode() === "manual" ? getDocZoom() : null };
  }

  function snapshot() {
    clearTimeout(timer);
    timer = 0;
    if (!originalFileBytes) return;
    if (!mayKeep()) { forget(); return; }
    if (!hasUnsavedChanges && !isStored()) { keepFile(); return; } // znacznik dopiero, gdy plik już leży
    /** @type {SessionMark} */
    const mark = { win, rev: stored?.rev || "", at: Date.now(), draft: dwbDrafts._id(), dirty: hasUnsavedChanges, ...place() };
    lsSet(MARK_KEY, JSON.stringify(mark));
  }
  function snapshotSoon() {
    clearTimeout(timer);
    timer = setTimeout(snapshot, 400);
  }

  function keepFile() {
    const serial = dwbDocSerial;
    const same = () => serial === dwbDocSerial && mayKeep() && !hasUnsavedChanges;
    return inLine(async () => {
      const bytes = originalFileBytes;
      if (!bytes || !same()) return;
      if (isStored()) { snapshot(); return; }
      const now = { bytes, name: currentFileName, handle: fileHandle, rev: newId() };
      /** @type {SessionFile} */
      const rec = {
        win, rev: now.rev, at: Date.now(), name: now.name, type: pdf() ? "application/pdf" : DOCX_MIME, bytes: now.bytes, handle: now.handle || null, stamp: null,
        versionsId: dwbVersions.snapshot().id || null, track: dwbTrack.snapshot(), fresh: currentFileFresh,
      };
      if (now.handle) {
        try { const f = await dwbVersions.within(now.handle.getFile()); rec.stamp = { size: f.size, lastModified: f.lastModified }; } catch (_) { rec.handle = null; }
        if (!same()) return;
      }
      await tx("readwrite", (s) => { try { return s.put(rec); } catch (_) { return s.put({ ...rec, handle: null }); } }); // Safari nie zapisze uchwytu
      if (!same()) return;
      stored = now;
      snapshot();
    }).catch(() => { forget(); }); // tryb prywatny, brak miejsca: aplikacja działa dalej, tylko bez wznowienia
  }

  function forget() {
    clearTimeout(timer);
    stored = null;
    dropMark();
    const id = win;
    inLine(() => delFile(id));
  }

  // ── wznowienie ─────────────────────────────────────────────────────────────
  const channel = typeof BroadcastChannel === "function" ? new BroadcastChannel("dwb-session") : null;
  channel?.addEventListener("message", (e) => { if (e.data?.who === win && originalFileBytes) channel.postMessage({ alive: win }); });
  /** Czy okno o tym numerze dalej działa (wtedy dokument nie zginął). @param {string} id @returns {Promise<boolean>} */
  function isAlive(id) {
    if (!channel) return Promise.resolve(false);
    return new Promise((resolve) => {
      channel.addEventListener("message", (e) => { if (e.data?.alive === id) resolve(true); });
      channel.postMessage({ who: id });
      setTimeout(() => resolve(false), 250);
    });
  }

  /** Plik do otwarcia: z dysku, gdy wolno i jest nowszy; inaczej kopia, a uchwyt tylko przy niezmienionym oryginale. @param {SessionFile} rec */
  async function source(rec) {
    const copy = new File([rec.bytes], rec.name, { type: rec.type });
    try {
      if (!rec.handle || (await rec.handle.queryPermission({ mode: "readwrite" })) !== "granted") return { file: copy, handle: null, own: true };
      const f = await rec.handle.getFile();
      const own = !!rec.stamp && f.size === rec.stamp.size && f.lastModified === rec.stamp.lastModified;
      if (own) return { file: copy, handle: rec.handle, own };
      return f.size <= SESSION_MAX_BYTES ? { file: f, handle: rec.handle, own } : { file: copy, handle: null, own: true };
    } catch (_) { return { file: copy, handle: null, own: true }; }
  }

  /** @param {SessionMark} mark @returns {Promise<boolean>} */
  async function reopen(mark) {
    const drafts = await dwbDrafts.recoverable();
    const draft = drafts.find((/** @type {any} */ d) => d.id === mark.draft);
    const busy = async () => { await dwbOpenDocs._idle(); return !!originalFileBytes; }; // człowiek zdążył otworzyć coś sam
    if (draft) return !draft.locked && !(await busy()) && dwbDrafts.restore(draft.id, { auto: true, quiet: true });
    if (mark.dirty) return false; // zmiany były, a szkicu nie ma: nie udawaj, że czysta kopia to ostatni stan
    const rec = await tx("readonly", (/** @type {IDBObjectStore} */ s) => /** @type {IDBRequest<SessionFile | undefined>} */ (s.get(mark.win)));
    if (!rec || rec.rev !== mark.rev || drafts.some((/** @type {any} */ d) => d.fileName === rec.name && d.savedAt > rec.at)) return false;
    const { file, handle, own } = await source(rec);
    if (await busy()) return false;
    if (rec.type === "application/pdf") return window.ingestFile(file, { silent: true, pdfMode: "view", scrollTop: mark.top, zoom: mark.zoom, fitMode: mark.fit });
    return window.ingestFile(file, { silent: true, fresh: rec.fresh, versions: { id: rec.versionsId }, track: own ? rec.track : null, ...(handle ? { handle } : {}) });
  }

  // drafts.js woła to raz, przy starcie. true = dokument wrócił.
  async function resume() {
    const mark = readMark();
    const crashed = !!lsGet(TRY_KEY);
    const fits = !!mark && Date.now() - mark.at >= 0 && Date.now() - mark.at < SESSION_KEEP_MS;
    if (mark && (crashed || !fits)) {
      lsDel(MARK_KEY);
      inLine(() => delFile(mark.win));
    }
    lsDel(TRY_KEY);
    sweep(fits && !crashed ? mark.win : "");
    if (!mark || !fits || crashed || cameWithFile || window.__dwbNoResume || originalFileBytes) return false;
    if (await isAlive(mark.win) || originalFileBytes) return false;
    if (!lsSet(TRY_KEY, "1")) return false; // bez bezpiecznika nie próbujemy
    trying = true;
    setLoading(true, t("loadingFile"));
    let ok = false;
    try { ok = await reopen(mark); } catch (e) { log(`Wznowienie: ${/** @type {any} */ (e)?.message || e}`, "warn"); }
    if (!ok) {
      settle();
      setLoading(false);
      if (readMark()?.win === mark.win) lsDel(MARK_KEY);
      inLine(() => delFile(mark.win));
      return !!originalFileBytes;
    }
    win = mark.win;
    if (!pdf()) {
      appFrame.setReadOnly(!!mark.read);
      if (mark.zoom && mark.reflow === shouldUseMobileReflow()) commitDocZoom(mark.zoom);
      if (mark.anchor) dwbComfort.goBackTo(mark.anchor);
    }
    snapshotSoon();
    setTimeout(settle, SETTLE_MS);
    const others = (await dwbDrafts.recoverable()).length;
    if (others) toast(t("resumeOthers", { n: others }), "info", { duration: 8000 });
    return true;
  }
  function settle() {
    if (trying) lsDel(TRY_KEY);
    trying = false;
  }
  /** Pliki po oknach, które dawno zniknęły. @param {string} keep */
  function sweep(keep) {
    inLine(async () => {
      const all = /** @type {SessionFile[]} */ (await tx("readonly", (s) => s.getAll()));
      for (const r of all) if (r.win !== keep && r.win !== win && !(Date.now() - r.at < SESSION_KEEP_MS)) await delFile(r.win);
    }).catch(() => {});
  }

  // ── zejście w tło ──────────────────────────────────────────────────────────
  // Bezczynne modele i słowniki oddają pamięć (każdy moduł sam wie, czy skończył), a przy następnym użyciu wstają same.
  // Telefon: od razu, bo zaraz może nas uśpić. Komputer: po 5 min, żeby zmiana karty nie wczytywała modelu od nowa.
  let idleTimer = 0;
  function releaseIdle() {
    if (document.querySelector("dialog[open]") || !loadingOverlayEl.classList.contains("hidden")) return; // konwersja, OCR, pytanie w toku
    document.dispatchEvent(new CustomEvent("dwb:release-idle"));
  }
  function leave() {
    if (trying && originalFileBytes) settle(); // dożył zejścia w tło, więc to nie on wywraca aplikację
    snapshot();
  }

  document.addEventListener("visibilitychange", () => {
    clearTimeout(idleTimer);
    if (document.visibilityState !== "hidden") return;
    leave();
    if (window.matchMedia("(pointer: coarse)").matches) releaseIdle();
    else idleTimer = setTimeout(releaseIdle, 5 * 60 * 1000);
  });
  window.addEventListener("pagehide", leave);
  document.addEventListener("dwb:doc-replaced", () => { stored = null; dropMark(); }); // od tej chwili stary dokument już nie wraca
  document.addEventListener("dwb:doc-cleared", forget);
  document.addEventListener("dwb:doc-loaded", snapshotSoon);
  document.addEventListener("dwb:dirty", snapshotSoon);
  readModeEl?.addEventListener("change", snapshotSoon);
  docViewportEl?.addEventListener("scroll", snapshotSoon, { passive: true }); // awaria na pierwszym planie nie daje znać

  return { resume, snapshot, _flush: () => job };
})();
