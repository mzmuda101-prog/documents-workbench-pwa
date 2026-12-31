// @ts-check
// session-resume.js — powrót z tła na telefonie: ciche wznowienie ostatniego dokumentu i zwalnianie pamięci.
//
// iOS i Android ubijają aplikację w tle bez uprzedzenia. Szkic (drafts.js) ratuje niezapisane zmiany, ale czysty dokument
// i PDF nie wracały wcale. Tutaj zostaje migawka dokumentu na wierzchu; start w ciągu 12 h otwiera go bez pytania.
//
// Dwie części: znacznik w localStorage (mały, zapisywany od ręki: miejsce, tryb, zoom, numer szkicu) i plik w IndexedDB
// (tylko czysty dokument, tylko gdy się zmienił). Pasują do siebie po `rev`. Czego pilnujemy:
//   - dokument z hasłem (DOCX i PDF), treść wyjęta z PDF-a z hasłem i plik ponad SESSION_MAX_BYTES nie zostawia tu nic,
//   - szkic zawsze wygrywa z czystą kopią; gdy szkicu brak albo jest nowszy pod innym numerem, zostaje ekran startowy,
//   - każda próba podbija licznik (TRY_KEY), a zeruje go dopiero spokojna praca albo zejście w tło już po wczytaniu;
//     po MAX_TRIES próbach bez tego następny start pokazuje ekran startowy (plik, który wywraca aplikację, nie wraca w kółko),
//   - zamknięcie dokumentu od razu kasuje znacznik,
//   - numer okna ma blokadę (dwbClaim w core.js): dokumentu okna, które istnieje, choćby uśpionego, nikt nie przejmie ani nie skasuje.
// Karty w tle nie wracają same (osobny etap): ich szkice czekają na ekranie startowym.

const SESSION_KEEP_MS = 12 * 60 * 60 * 1000;
const SESSION_MAX_BYTES = 25 * 1024 * 1024;

/** @typedef {{ win: string, rev: string, at: number, draft: string, dirty: boolean, read?: boolean, anchor?: any, zoom?: number | null, reflow?: boolean, top?: number, fit?: boolean }} SessionMark */
/** @typedef {{ win: string, rev: string, at: number, name: string, type: string, bytes: Uint8Array<ArrayBuffer>, handle: any, stamp: { size: number, lastModified: number, unsure?: boolean } | null, versionsId: string | null, track: any, fresh: boolean, modified: number }} SessionFile */

const dwbSession = (() => {
  const MARK_KEY = "dwb-session-v1";
  const TRY_KEY = "dwb-session-try-v1";
  const SETTLE_MS = 60 * 1000; // tyle spokojnej pracy po wznowieniu zeruje licznik prób
  const MAX_TRIES = 2;
  const newId = () => `${Date.now().toString(36)}${Math.random().toString(36).slice(2, 8)}`;
  // adres czytany teraz: launch-files.js zaraz go czyści, a plik z zewnątrz ma pierwszeństwo
  const cameWithFile = /[?&](?:open|sample)=/.test(location.search);
  let win = newId(); // to okno; po wznowieniu przejmuje numer okna, które zginęło
  let winLock = claimWin(win);
  let timer = 0;
  let calm = 0;
  /** @type {"" | "opening" | "open" | "silent"} */
  let trying = ""; // opening = wznawianie trwa, open = dokument stoi, ale licznik prób jeszcze nie wyzerowany, silent = pamięć nie odpowiedziała
  let unloading = false;
  /** @type {{ bytes: any, name: string, handle: any, stamp: any, rev: string, baseline: any, author: string | undefined } | null} */
  let stored = null; // co z dokumentu na wierzchu już leży w IndexedDB
  /** @type {any} */
  let refused = null; // bajty, których przeglądarka nie przyjęła (brak miejsca): bez ponawiania przy każdym przewinięciu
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
  // znacznik innego okna zostaje; czy ono jeszcze istnieje, sprawdza dropDead
  const dropMark = () => { if (readMark()?.win === win) lsDel(MARK_KEY); };

  // ── czyje jest okno ────────────────────────────────────────────────────────
  /** @param {string} id @param {number} [waitMs] */
  function claimWin(id, waitMs) { return dwbClaim(`dwb-win-${id}`, waitMs); }
  /** Numer okna, które zniknęło; null = ono dalej istnieje. @param {string} id @param {number} [waitMs] */
  async function takeWin(id, waitMs) {
    const claim = claimWin(id, waitMs);
    if (navigator.locks && !waitMs) return claim;
    // żyjące okno odpowiada od razu; na zamykane, które jeszcze nie oddało blokady, warto poczekać
    const release = await Promise.race([claim, isAlive(id).then((yes) => (yes ? null : claim))]);
    if (!release) { claim.then((late) => late?.()); return null; }
    if (navigator.locks || !(await isAlive(id))) return release;
    return null;
  }
  // W tym oknie stanął inny dokument (albo go zamknięto): to, co zostało po oknie, które zniknęło, też już nie wraca
  async function dropDead() {
    const mark = readMark();
    if (!mark || mark.win === win) return;
    const release = await takeWin(mark.win);
    if (!release) return;
    if (readMark()?.win === mark.win) lsDel(MARK_KEY);
    await delFile(mark.win);
    release();
  }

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
    && !dwbPass.lock() && !currentFileFromLocked && !(pdf() && window.dwbPdfViewer.getPassword());
  // Sugerowanie włącza się bez zmiany pliku, a po powrocie ma dalej działać
  const now = () => { const track = dwbTrack.snapshot(); return { bytes: originalFileBytes, name: currentFileName, handle: fileHandle, stamp: currentFileStamp, baseline: track?.baseline, author: track?.author }; };
  const isStored = () => { const was = /** @type {any} */ (stored); return !!was && Object.entries(now()).every(([key, value]) => was[key] === value); };

  /** @returns {Partial<SessionMark>} */
  function place() {
    if (pdf()) return { top: docViewportEl.scrollTop, zoom: window.dwbPdfViewer.getZoom(), fit: window.dwbPdfViewer.isFitMode() };
    const reflow = shouldUseMobileReflow();
    return { read: readOnlyMode, anchor: captureDocScrollAnchor(), reflow, zoom: reflow || getPageFitMode() === "manual" ? getDocZoom() : null };
  }

  function snapshot() {
    clearTimeout(timer);
    timer = 0;
    if (!originalFileBytes || trying === "opening") return; // w trakcie wznawiania ważny jest dalej stary znacznik
    if (!mayKeep()) { forget(); return; }
    if (!hasUnsavedChanges && !isStored()) { if (refused !== originalFileBytes) keepFile(); return; } // znacznik dopiero, gdy plik już leży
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
      if (!bytes || bytes === refused || !same()) return;
      if (isStored()) { snapshot(); return; }
      const next = { ...now(), bytes, rev: newId() };
      const versions = dwbVersions.snapshot();
      /** @type {SessionFile} */
      const rec = {
        win, rev: next.rev, at: Date.now(), name: next.name, type: pdf() ? "application/pdf" : DOCX_MIME, bytes: next.bytes, handle: next.handle || null, stamp: next.stamp,
        versionsId: versions.id || null, track: dwbTrack.snapshot(), fresh: currentFileFresh, modified: versions.base?.at || Date.now(),
      };
      await winLock;
      if (!same()) return;
      await tx("readwrite", (s) => { try { return s.put(rec); } catch (_) { return s.put({ ...rec, handle: null }); } }) // Safari nie zapisze uchwytu
        .catch((e) => { refused = bytes; throw e; });
      if (!same()) return;
      stored = next;
      if (isStored()) snapshot(); else snapshotSoon();
    }).catch(() => { forget(); }); // tryb prywatny, brak miejsca: aplikacja działa dalej, tylko bez wznowienia
  }

  function forget() {
    clearTimeout(timer);
    stored = null;
    settle();
    dropMark();
    const id = win;
    inLine(async () => { await delFile(id); await dropDead(); });
  }

  // ── wznowienie ─────────────────────────────────────────────────────────────
  const channel = typeof BroadcastChannel === "function" ? new BroadcastChannel("dwb-session") : null;
  channel?.addEventListener("message", (e) => { if (e.data?.who === win && (originalFileBytes || trying)) channel.postMessage({ alive: win }); });
  /** Bez blokad (stare Safari): czy okno o tym numerze odpowiada. @param {string} id @returns {Promise<boolean>} */
  function isAlive(id) {
    if (!channel) return Promise.resolve(false);
    return new Promise((resolve) => {
      const done = (/** @type {boolean} */ yes) => { clearTimeout(limit); channel.removeEventListener("message", heard); resolve(yes); };
      const heard = (/** @type {MessageEvent} */ e) => { if (e.data?.alive === id) done(true); };
      const limit = setTimeout(() => done(false), 250);
      channel.addEventListener("message", heard);
      channel.postMessage({ who: id });
    });
  }

  /**
   * Plik do otwarcia: z dysku, gdy wolno i jest nowszy; inaczej kopia. Bez zgody (zwykły stan po restarcie przeglądarki) albo
   * bez odpowiedzi dysku kopia zachowuje powiązanie z plikiem, a „Zapisz” sprawdzi, czy się nie zmienił (stamp.unsure).
   * null = na dysku jest nowszy plik, ale za duży, żeby otwierać go bez pytania. @param {SessionFile} rec
   */
  async function source(rec) {
    const copy = new File([rec.bytes], rec.name, { type: rec.type, lastModified: rec.modified });
    if (!rec.handle || !rec.stamp) return { file: copy, handle: null, stamp: null, own: true };
    const unsure = { file: copy, handle: rec.handle, stamp: { ...rec.stamp, unsure: true }, own: true };
    try {
      if ((await dwbVersions.within(rec.handle.queryPermission({ mode: "readwrite" }))) !== "granted") return unsure;
      const f = /** @type {File} */ (await dwbVersions.within(rec.handle.getFile()));
      if (sameDisk(f, rec.stamp)) return { file: copy, handle: rec.handle, stamp: diskStamp(f), own: true };
      if (f.size > SESSION_MAX_BYTES) return null;
      const bytes = await dwbVersions.within(f.arrayBuffer(), OPEN_LIMITS.recent); // sam opis pliku nie znaczy, że treść przyjdzie
      return { file: new File([bytes], f.name, { type: f.type, lastModified: f.lastModified }), handle: rec.handle, stamp: diskStamp(f), own: false };
    } catch (_) { return unsure; }
  }

  let reused = ""; // numer kopii, z której dokument właśnie wrócił: leży już na miejscu, nie trzeba jej zapisywać drugi raz
  /** @param {SessionMark} mark @returns {Promise<boolean>} */
  async function reopen(mark) {
    /** @type {any[]} */
    const drafts = await dwbVersions.within(dwbDrafts.recoverable(), OPEN_LIMITS.store);
    const draft = drafts.find((d) => d.id === mark.draft);
    const busy = async () => { await dwbOpenDocs._idle(); return !!originalFileBytes; }; // człowiek zdążył otworzyć coś sam
    if (draft) return !draft.locked && !draft.fromLocked && !(await busy()) && dwbDrafts.restore(draft.id, { auto: true, quiet: true });
    const rec = await dwbVersions.within(tx("readonly", (/** @type {IDBObjectStore} */ s) => /** @type {IDBRequest<SessionFile | undefined>} */ (s.get(mark.win))), OPEN_LIMITS.store);
    if (!rec) return false;
    // Plik zapisuje się przed znacznikiem, więc awaria pomiędzy zostawia kopię nowszą od znacznika: to dalej ten sam dokument
    // (inny zaczyna od skasowania znacznika). Poza tym: zmiany były, a szkicu nie ma, więc czysta kopia nie udaje ostatniego stanu.
    if (rec.at <= mark.at && (mark.dirty || rec.rev !== mark.rev)) return false;
    if (drafts.some((d) => d.fileName === rec.name && d.savedAt > rec.at)) return false;
    const from = await source(rec);
    if (!from) { toast(t("resumeTooBig", { name: rec.name }), "warning"); return false; }
    if (await busy()) return false;
    const { file, handle, stamp, own } = from;
    const opts = { silent: true, onlyIfEmpty: true, ...(handle ? { handle, stamp } : {}) };
    const ok = rec.type === "application/pdf"
      ? await window.ingestFile(file, { ...opts, pdfMode: "view", scrollTop: mark.top, zoom: mark.zoom, fitMode: mark.fit })
      : await window.ingestFile(file, { // to dalej plik z dysku, więc „Poprzednie wersje” dostają go jak przy zwykłym otwarciu
        ...opts, track: own ? rec.track : null,
        ...(rec.fresh ? { fresh: true } : { versions: { ...(rec.versionsId ? { id: rec.versionsId } : {}), base: { file, at: file.lastModified, name: file.name } } }),
      });
    if (ok && own) reused = rec.rev;
    if (ok && stamp && "unsure" in stamp) toast(t("resumeCopy", { time: new Date(rec.at).toLocaleTimeString([], { hour: "2-digit", minute: "2-digit" }) }), "info", { duration: 8000 });
    return ok;
  }

  // drafts.js woła to raz, przy starcie. true = dokument wrócił.
  async function resume() {
    const mark = readMark();
    // okno z dokumentem dalej istnieje albo właśnie go wznawia: nie ruszaj ani znacznika, ani licznika, ani pliku
    const release = mark && await takeWin(mark.win, 2000);
    if (!mark || !release) { sweep(); return false; }
    const [who, count] = (lsGet(TRY_KEY) || "").split(":");
    const tries = who === mark.win ? Number(count) || 0 : 0;
    const age = Date.now() - mark.at;
    const usable = age >= 0 && age < SESSION_KEEP_MS && tries < MAX_TRIES;
    if (!usable) {
      if (readMark()?.win === mark.win) lsDel(MARK_KEY);
      lsDel(TRY_KEY);
    }
    // bez zapisanego licznika nie próbujemy
    if (!usable || cameWithFile || window.__dwbNoResume || originalFileBytes || !lsSet(TRY_KEY, `${mark.win}:${tries + 1}`)) { release(); sweep(); return false; }
    // numer okna przejęty przed otwieraniem: migawki od pierwszej chwili trafiają pod właściwy numer
    winLock.then((free) => free?.());
    win = mark.win;
    winLock = Promise.resolve(release);
    trying = "opening";
    setLoading(true, t("loadingFile"));
    let ok = false;
    let serial = -1; // wczytany dokument; zaraz po nim mógł wejść następny z kolejki
    const loaded = (/** @type {Event} */ e) => { if (serial < 0 && /** @type {CustomEvent} */ (e).detail?.ok) serial = dwbDocSerial; };
    document.addEventListener("dwb:doc-loaded", loaded);
    let opening = 0; // plik otwierany w tym czasie przez człowieka: jego spinner zostaje
    const watch = (/** @type {Event} */ e) => { opening += e.type === "dwb:doc-loading" ? 1 : -1; };
    document.addEventListener("dwb:doc-loading", watch);
    document.addEventListener("dwb:doc-loaded", watch);
    let silent = false;
    try { ok = await reopen(mark); } catch (e) { silent = /** @type {any} */ (e)?.name === "TimeoutError"; log(`Wznowienie: ${/** @type {any} */ (e)?.message || e}`, "warn"); }
    document.removeEventListener("dwb:doc-loaded", loaded);
    document.removeEventListener("dwb:doc-loading", watch);
    document.removeEventListener("dwb:doc-loaded", watch);
    trying = "open";
    if (!ok) {
      if (!opening) setLoading(false);
      // Pamięć przeglądarki nie odpowiedziała: to nie znaczy, że sesji nie ma. Zostaje na następny start, a licznik prób dalej ją ogranicza.
      if (silent && !originalFileBytes) trying = "silent";
      else forget();
      snapshotSoon();
      sweep();
      return !!originalFileBytes;
    }
    if (serial === dwbDocSerial) {
      if (reused) stored = { ...now(), rev: reused };
      if (!pdf()) {
        appFrame.setReadOnly(!!mark.read);
        if (mark.zoom && mark.reflow === shouldUseMobileReflow()) commitDocZoom(mark.zoom);
        if (mark.anchor) dwbComfort.goBackTo(mark.anchor);
      }
      calm = setTimeout(settle, SETTLE_MS);
    } else settle(); // na wierzchu jest już inny plik, z własnym trybem i miejscem
    snapshotSoon();
    sweep();
    const others = (await dwbDrafts.recoverable()).length;
    if (others) toast(t("resumeOthers", { n: others }), "info", { duration: 8000 });
    return true;
  }
  function settle() {
    clearTimeout(calm);
    if (trying) lsDel(TRY_KEY);
    trying = "";
  }
  // Pliki po oknach, których już nie ma, poza tym, który ma jeszcze wrócić
  function sweep() {
    inLine(async () => {
      const ids = /** @type {string[]} */ (await tx("readonly", (s) => s.getAllKeys()));
      const open = await dwbHeld("dwb-win-");
      for (const id of ids) {
        if (id === win || id === readMark()?.win || open?.has(id)) continue;
        // bez blokad uśpione okno wygląda jak zamknięte: jego plik zostaje przez 12 h
        if (!open && Date.now() - ((await tx("readonly", (s) => s.get(id)))?.at || 0) < SESSION_KEEP_MS) continue;
        const release = await takeWin(id); // okno mogło w tej chwili właśnie po ten plik sięgnąć
        if (!release) continue;
        if (id !== readMark()?.win) await delFile(id);
        release();
      }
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
    // wczytany do końca dożył zejścia w tło, więc to nie on wywraca aplikację. Zamykanie strony też zgłasza „w tło”, ale nic nie dowodzi
    if (trying === "open" && !unloading) settle();
    snapshot();
  }

  document.addEventListener("visibilitychange", () => {
    clearTimeout(idleTimer);
    if (document.visibilityState !== "hidden") return;
    leave();
    if (window.matchMedia("(pointer: coarse)").matches) releaseIdle();
    else idleTimer = setTimeout(releaseIdle, 5 * 60 * 1000);
  });
  window.addEventListener("pagehide", () => { unloading = true; leave(); });
  window.addEventListener("pageshow", () => { unloading = false; });
  document.addEventListener("dwb:doc-replaced", () => { // od tej chwili stary dokument już nie wraca
    stored = null;
    if (trying === "opening") return;
    settle();
    dropMark();
    inLine(dropDead);
  });
  document.addEventListener("dwb:doc-cleared", forget);
  document.addEventListener("dwb:doc-loaded", snapshotSoon);
  document.addEventListener("dwb:dirty", snapshotSoon);
  document.addEventListener("dwb:track", snapshotSoon);
  document.addEventListener("dwb:pdf-zoom", snapshotSoon);
  docCanvasEl?.addEventListener("dwb-zoom", snapshotSoon);
  readModeEl?.addEventListener("change", snapshotSoon);
  docViewportEl?.addEventListener("scroll", snapshotSoon, { passive: true }); // awaria na pierwszym planie nie daje znać

  return { resume, snapshot, _flush: () => job };
})();
