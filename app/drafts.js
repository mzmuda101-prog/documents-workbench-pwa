// @ts-check
// drafts.js — automatyczny szkic niezapisanej pracy + odzyskiwanie po zamknięciu aplikacji.
//
// iOS / Android potrafią zamknąć aplikację w tle (brak pamięci) bez żadnego zdarzenia
// „zamykam się”; na komputerze — awaria przeglądarki, prąd, restart. Wtedy niezapisane
// zmiany przepadały. Tu: szkic w IndexedDB (tylko na tym urządzeniu), przy następnym
// otwarciu karta „Niezapisana praca … [Przywróć] [Odrzuć]” na ekranie startowym. Szkic dokumentu,
// który był na wierzchu, w ciągu 12 h wraca sam (session-resume.js).
//
// Co i kiedy:
//   - bajty pliku (originalFileBytes) — tylko gdy się zmieniły (otwarcie, operacja z panelu),
//   - lista zmian z podglądu (akapity) + oczekujące operacje — mała, ~1,5 s po zmianie,
//   - NATYCHMIAST przy przejściu w tło (visibilitychange → hidden, pagehide) — to ostatnia
//     chwila przed ewentualnym zabiciem karty przez system.
// Szkic znika: po zapisie (brak niezapisanych zmian), po „Odrzuć”, po świadomym zamknięciu
// dokumentu / otwarciu innego (wtedy aplikacja już zapytała o porzucenie zmian) i sam po 7 dniach.
// Każde okno ma własny szkic (id sesji). Żyjące okna odpowiadają na BroadcastChannel — ich
// szkice nie są pokazywane do odzyskania (to nie jest zgubiona praca). Uśpione okno nie odpowie, więc każdy szkic ma też
// blokadę (dwbClaim w core.js): dopóki okno istnieje, inne nie przejmie jego szkicu.
// Dokument z hasłem (doc-password.js): plik, plik „przed” i lista zmian leżą tu zaszyfrowane tym samym hasłem,
// jawne są tylko nazwa, czas i liczba zmian. „Przywróć” pyta o hasło; gdy szyfrowanie zawiedzie, szkicu nie ma.
// Uchwyt pliku (Chrome/Edge) też trafia do szkicu: po odzyskaniu „Zapisz” może zapisać do
// oryginału — chyba że plik na dysku zmienił się od czasu szkicu (wtedy zapis = kopia).

const DRAFT_DB = "dwb-drafts";
const DRAFT_STORE = "drafts"; // opis + lista zmian (małe, zapisywane często)
const DRAFT_BYTES = "bytes"; // bajty pliku (duże, zapisywane tylko gdy się zmieniły)
const DRAFT_MAX_AGE_MS = 7 * 24 * 60 * 60 * 1000; // prośba Mateusza: 7 dni, nie 14
const DRAFT_DEBOUNCE_MS = 1500;
const DOCX_MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";

const dwbDrafts = (() => {
  let sessionId = newDraftId();
  let timer = 0;
  /** @type {Promise<any>} */
  let saving = Promise.resolve(); // zapisy i kasowanie szkicu po kolei: szyfrowanie trwa, a starszy zapis nie może skończyć po nowszym
  const inLine = (/** @type {() => Promise<any>} */ fn) => (saving = saving.then(fn, fn));
  let storedBytes = null; // bajty, które już leżą w szkicu tej sesji
  let storedBase = null; // jw. plik „przed” z trybu Sugerowanie (track-changes.js)
  /** @type {{ size: number, lastModified: number } | null} */
  let stamp = null; // { size, lastModified } oryginału na dysku, gdy szkic powstał
  let persistAsked = false;
  let sealFails = 0; // nieudane szyfrowania z rzędu
  let suspended = 0; // >0 = trwa przywracanie (ingestFile nie kasuje szkicu)
  const channel = typeof BroadcastChannel === "function" ? new BroadcastChannel("dwb-drafts") : null;

  /** @type {Map<string, () => void>} */
  const holding = new Map(); // blokady szkiców tego okna, do jego końca
  /** @param {string} id */
  const lockName = (id) => `dwb-draft-${id}`;
  /** @param {string} id */
  function hold(id) {
    if (holding.has(id)) return;
    holding.set(id, () => {});
    dwbClaim(lockName(id)).then((release) => { if (release) holding.set(id, release); });
  }

  function newDraftId() {
    return `d${Date.now().toString(36)}${Math.random().toString(36).slice(2, 8)}`;
  }

  // ── IndexedDB ──────────────────────────────────────────────────────────────
  /** @type {Promise<IDBDatabase> | null} */
  let dbPromise = null;
  function db() {
    if (!dbPromise) {
      dbPromise = new Promise((resolve, reject) => {
        if (typeof indexedDB === "undefined") { reject(new Error("no indexedDB")); return; }
        const req = indexedDB.open(DRAFT_DB, 1);
        req.onupgradeneeded = () => {
          req.result.createObjectStore(DRAFT_STORE, { keyPath: "id" });
          req.result.createObjectStore(DRAFT_BYTES);
        };
        req.onsuccess = () => resolve(req.result);
        req.onerror = () => reject(req.error);
      }).catch((e) => { dbPromise = null; throw e; });
    }
    return dbPromise;
  }
  async function tx(mode, fn) {
    const d = await db();
    return new Promise((resolve, reject) => {
      const t = d.transaction([DRAFT_STORE, DRAFT_BYTES], mode);
      const store = t.objectStore(DRAFT_STORE);
      let result;
      Promise.resolve(fn(store, t.objectStore(DRAFT_BYTES))).then((r) => { result = r; });
      t.oncomplete = () => resolve(result);
      t.onerror = (ev) => reject(t.error || /** @type {IDBRequest} */ (ev.target).error); // t.error jest puste do chwili wycofania
      t.onabort = () => reject(t.error);
    });
  }
  const reqP = (r) => new Promise((resolve, reject) => { r.onsuccess = () => resolve(r.result); r.onerror = () => reject(r.error); });
  const getRec = (id) => tx("readonly", async (s, b) => {
    const rec = await reqP(s.get(id));
    if (rec) rec.bytes = await reqP(b.get(id));
    if (rec?.track) rec.track.baseline = rec.track.same ? rec.bytes : await reqP(b.get(baseKey(id)));
    return rec;
  });
  const allRecs = () => tx("readonly", (s) => reqP(s.getAll()));
  const baseKey = (id) => `${id}|przed`;
  const delRec = (id) => tx("readwrite", (s, b) => { s.delete(id); b.delete(id); b.delete(baseKey(id)); }).catch(() => {});

  // ── zapis szkicu ───────────────────────────────────────────────────────────
  // Plik i lista zmian z TEJ SAMEJ chwili (withQuietFile): dawniej plik brany był przed czekaniem
  // na kolejkę Enter/Backspace, a zmiany po — szkic odtworzony po awarii wpisywał tekst w złe akapity.
  async function collect() {
    if (typeof withQuietFile === "function") return withQuietFile(async () => snap());
    return snap();
  }
  const snap = () => ({ bytes: originalFileBytes, data: collectNow(), track: typeof dwbTrack !== "undefined" ? dwbTrack.snapshot() : null });
  function collectNow() {
    return {
      inline: typeof collectInlineParagraphEdits === "function" ? collectInlineParagraphEdits() : [],
      pending: Array.isArray(pendingDocEdits) ? pendingDocEdits.map((e) => ({ ...e })) : [],
      changes: typeof dwbUndo !== "undefined" && dwbUndo.changesSinceSave ? dwbUndo.changesSinceSave() : 0,
    };
  }

  // Czyj to szkic: wszystko z jednej chwili, bo zanim plik się zapisze, na wierzchu może być inny dokument
  // Odcisk z chwili otwarcia, nie z teraz: plik mógł się na dysku zmienić, zanim padła pierwsza litera
  const owner = () => ({ id: sessionId, name: currentFileName || "dokument.docx", handle: fileHandle || null, versionsId: dwbVersions.snapshot().id || null, lock: dwbPass.lock(), fromLocked: currentFileFromLocked, stamp: currentFileStamp || stamp });

  async function writeNow() {
    clearTimeout(timer);
    timer = 0;
    if (!originalFileBytes || currentFileType !== "docx" || !hasUnsavedChanges) return false;
    const own = owner();
    const serial = dwbDocSerial;
    const { bytes, data, track } = await collect();
    if (!bytes || serial !== dwbDocSerial) return false;
    return put(own, bytes, data, track, () => serial === dwbDocSerial);
  }

  // still() = false: dokument tymczasem zamknięto, szkic nie jest już potrzebny
  async function put(own, bytes, data, track, still) {
    const { id, lock } = own;
    hold(id);
    if (!own.stamp && own.handle) {
      /** @type {{ size: number, lastModified: number } | null} */
      let seen = null;
      try { const f = await dwbVersions.within(own.handle.getFile()); seen = { size: f.size, lastModified: f.lastModified }; } catch (_) { /* brak zgody — bez odcisku */ }
      if (!still()) return false;
      own.stamp = seen;
      if (id === sessionId) stamp = seen;
    }
    const rec = {
      id, fileName: own.name, savedAt: Date.now(), data, stamp: own.stamp,
      handle: own.handle,
      fromLocked: own.fromLocked, // treść z PDF-a z hasłem: wraca tylko po kliknięciu „Przywróć”
      versionsId: own.versionsId, // do którego dokumentu należą „Poprzednie wersje”
      track: track ? { author: track.author, same: track.baseline === bytes } : null,
    };
    const base = rec.track?.same ? null : track?.baseline || null; // plik „przed” taki sam jak bieżący — zapisany raz
    // plik (MB) tylko gdy się zmienił; lista zmian zawsze. „Już zapisany” sprawdzamy w bazie: bez blokad drugie okno
    // mogło skasować wspólny wpis, a sama lista zmian bez pliku jest nie do odzyskania
    const kept = storedBytes === bytes ? await tx("readonly", async (_s, b) => [await reqP(b.getKey(id)), await reqP(b.getKey(baseKey(id)))]).catch(() => []) : [];
    const writeBytes = !kept[0];
    const writeBase = !!base && (storedBase !== base || !kept[1]);
    let bytesOut = bytes;
    let baseOut = base;
    const write = () => tx("readwrite", (s, b) => {
      if (writeBytes) b.put(bytesOut, id);
      if (!base) b.delete(baseKey(id));
      else if (writeBase) b.put(baseOut, baseKey(id));
      try { s.put(rec); } catch (_) { s.put({ ...rec, handle: null }); } // uchwytu nie da się zapisać (np. Safari) — bez niego
    });
    try {
      if (lock) {
        const secret = await dwbPass.sealData({ data, author: track?.author }, lock);
        if (writeBytes) bytesOut = await dwbPass.seal(bytes, lock);
        if (writeBase) baseOut = await dwbPass.seal(base, lock);
        Object.assign(rec, { locked: true, secret, data: { changes: data.changes }, track: rec.track && { same: rec.track.same } });
      }
      await write().catch(async (e) => {
        // brak miejsca: szkic ważniejszy niż stare kopie z „Poprzednich wersji”, jedna ponowna próba
        if (e?.name !== "QuotaExceededError" || !(await dwbVersions.freeSpace(bytes.byteLength + (base?.byteLength || 0)))) throw e;
        await write();
      });
      sealFails = 0;
      if (id === sessionId) {
        storedBytes = bytes;
        storedBase = base;
      }
      if (!persistAsked) {
        persistAsked = true;
        // „trwałe” miejsce: Safari / Chrome nie czyszczą wtedy danych przy braku miejsca
        navigator.storage?.persisted?.().then((p) => (p ? undefined : navigator.storage.persist?.())).catch(() => {});
      }
      return true;
    } catch (e) {
      // tryb prywatny / brak miejsca — aplikacja działa dalej, tylko bez szkicu
      if (typeof log === "function") log(`Szkic niezapisany: ${e?.message || e}`, "warn");
      // szyfrowanie potrafi paść na chwilę (stanął Worker), a bez następnej litery nikt by szkicu nie ponowił: do 5 prób, coraz rzadziej
      if (e?.seal && id === sessionId && still() && ++sealFails <= 5) save(sealFails * 2000);
      return false;
    }
  }

  function save(delay = DRAFT_DEBOUNCE_MS) {
    if (suspended) return;
    clearTimeout(timer);
    timer = setTimeout(() => inLine(writeNow), delay);
  }
  function saveImmediately() {
    if (suspended || !hasUnsavedChanges || !originalFileBytes) return;
    inLine(writeNow);
  }

  function dropOwn() {
    const id = sessionId; // karta dokumentu mogła już przejąć inny szkic (unpark) — kasujemy TEN
    clearTimeout(timer);
    timer = 0;
    return inLine(async () => {
      if (id === sessionId) { storedBytes = storedBase = null; stamp = null; }
      await delRec(id);
    });
  }

  // ── kilka otwartych dokumentów (open-docs.js) ──────────────────────────────
  // Przełączenie na inną kartę: szkic bieżącego dokumentu zapisany TERAZ i odłożony (zostaje
  // w bazie pod swoim id), sesja dostaje nowe id. Powrót na kartę = unpark (dalsze zmiany
  // nadpisują ten sam wpis). Czysty dokument nie zostawia szkicu.
  /** @type {() => any[]} */
  let heldIds = () => [];
  // whole — obietnica całego pliku (z wpisanym tekstem). Numer sesji zmienia się od razu, zapis idzie w tle.
  function park(whole) {
    clearTimeout(timer);
    timer = 0;
    /** @type {ReturnType<typeof owner> | null} */
    let out = null;
    if (hasUnsavedChanges) {
      out = owner();
      const track = typeof dwbTrack !== "undefined" ? dwbTrack.snapshot() : null;
      const data = { inline: [], pending: [], changes: collectNow().changes };
      inLine(async () => put(out, await whole, data, track, () => true));
    } else dropOwn();
    sessionId = newDraftId();
    storedBytes = storedBase = null;
    stamp = null;
    return out;
  }
  function unpark(p) {
    if (!p?.id) return;
    const between = sessionId; // numer z park(): karta mogła przez ten czas zejść w tło i zapisać szkic pod nim
    if (between !== p.id) inLine(() => delRec(between));
    sessionId = p.id;
    storedBytes = storedBase = null;
    stamp = p.stamp || null;
  }
  const drop = (p) => (p?.id ? inLine(() => delRec(p.id)) : Promise.resolve()); // w kolejce: zapis z park() mógł jeszcze nie dojść

  // ── odzyskiwanie ───────────────────────────────────────────────────────────
  // Okna, które żyją (np. drugi plik otwarty w osobnym oknie), odpowiadają — ich szkice
  // to nie jest zgubiona praca.
  function aliveIds(timeoutMs = 250) {
    if (!channel) return Promise.resolve(new Set());
    const ids = new Set();
    const onMsg = (e) => { if (e.data?.type === "alive" && e.data.id) ids.add(e.data.id); };
    channel.addEventListener("message", onMsg);
    channel.postMessage({ type: "who" });
    return new Promise((r) => setTimeout(() => { channel.removeEventListener("message", onMsg); r(ids); }, timeoutMs));
  }
  channel?.addEventListener("message", (e) => {
    if (e.data?.type !== "who") return;
    if (originalFileBytes) channel.postMessage({ type: "alive", id: sessionId });
    for (const id of heldIds()) channel.postMessage({ type: "alive", id }); // karty w tle tego okna
  });

  let lookedAgain = false;
  /** @returns {Promise<any[]>} */
  async function recoverable() {
    let recs;
    try { recs = await allRecs(); } catch (_) { return []; }
    const now = Date.now();
    const expired = recs.filter((r) => !r.savedAt || now - r.savedAt > DRAFT_MAX_AGE_MS);
    expired.forEach((r) => delRec(r.id));
    const alive = await aliveIds(); // w tym czasie zamykane właśnie okno oddaje też blokady
    const held = (await dwbHeld(lockName(""))) || [];
    // milczące okno jest uśpione albo właśnie się zamyka: karta szkicu nie może przez to przepaść, więc raz sprawdzamy ponownie
    if (!lookedAgain && recs.some((r) => !alive.has(r.id) && !holding.has(r.id) && [...held].includes(r.id))) { lookedAgain = true; setTimeout(renderRecovery, 2000); }
    for (const id of held) alive.add(id);
    return recs
      .filter((r) => !expired.includes(r) && r.id !== sessionId && !alive.has(r.id) && !heldIds().includes(r.id))
      .sort((a, b) => b.savedAt - a.savedAt);
  }

  // Szkic bierze to okno, które zdobędzie jego blokadę; nieudane przywracanie ją oddaje, żeby karta czekała dalej.
  /** @param {string} id @param {{ auto?: boolean, quiet?: boolean }} [opts] */
  async function restore(id, opts = {}) {
    const release = await dwbClaim(lockName(id), 2000);
    if (!release) { if (!opts.auto) toast(t("draftElsewhere"), "info"); renderRecovery(); return false; }
    let ok = false;
    try { ok = await restoreHeld(id, opts); } finally { if (ok) holding.set(id, release); else release(); }
    return ok;
  }
  /** @param {string} id @param {{ auto?: boolean, quiet?: boolean }} opts */
  async function restoreHeld(id, { auto = false, quiet = false }) {
    const rec = await getRec(id);
    if (!rec?.bytes) { if (!auto) toast(t("draftGone"), "info"); renderRecovery(); return false; }
    // uchwyt oryginału: zgoda (to kliknięcie „Przywróć” = gest użytkownika) + czy plik się nie zmienił.
    // Bez gestu (powrót po aktualizacji) tylko sprawdzamy, czy zgoda jeszcze trwa — prośba bez
    // kliknięcia i tak zostałaby odrzucona.
    if (auto && rec.fromLocked) return false; // treść z pliku z hasłem nie pokazuje się sama
    let handle = null;
    let unsure = false;
    if (rec.handle && typeof rec.handle.requestPermission === "function") {
      try {
        const perm = auto ? await dwbVersions.within(rec.handle.queryPermission({ mode: "readwrite" })) : await rec.handle.requestPermission({ mode: "readwrite" });
        if (perm === "granted") {
          const f = await dwbVersions.within(rec.handle.getFile()); // zerwany dysk sieciowy nie odpowie nigdy
          if (rec.stamp && (f.size !== rec.stamp.size || f.lastModified !== rec.stamp.lastModified)) toast(t("draftOriginalChanged", { name: rec.fileName }), "warning");
          else handle = rec.handle;
        } else unsure = auto;
      } catch (_) { handle = null; unsure = auto; }
      // bez kliknięcia przeglądarka nie da zgody: „Zapisz” o nią poprosi i wtedy sprawdzi, czy plik się nie zmienił
      if (unsure && rec.stamp) handle = rec.handle;
    }
    // biblioteki .docx dociągają się po starcie — szybkie „Przywróć” nie może ich wyprzedzić
    if (typeof ensureDocLibs === "function" && !(await ensureDocLibs(true))) return false;
    /** @type {DocLock | null} */
    let lock = null;
    const serial = dwbDocSerial;
    if (rec.locked) {
      const opened = await dwbPass.unlock(rec.bytes, rec.fileName, (why) => toast(why, "warning"), { docBound: true });
      if (!opened) { docMoved(serial); renderRecovery(); return false; } // szkic czeka dalej
      lock = opened.lock;
      const secret = await dwbPass.openData(rec.secret, lock);
      rec.data = secret.data;
      if (rec.track) Object.assign(rec.track, { author: secret.author, baseline: rec.track.same ? opened.bytes : await dwbPass.open(rec.track.baseline, lock) });
      rec.bytes = opened.bytes;
    }
    const edits = [...(rec.data?.pending || [])];
    if (rec.data?.inline?.length) edits.push({ op: "paragraphBatch", items: rec.data.inline });
    let bytes = rec.bytes instanceof Uint8Array ? rec.bytes : new Uint8Array(rec.bytes);
    if (edits.length) bytes = (await buildPatchedDocx(bytes, edits)).bytes;
    if (rec.locked) { // w trakcie pytania o hasło mógł wejść inny plik: szkic nie zajmuje jego miejsca, tylko czeka
      await dwbOpenDocs._idle();
      if (docMoved(serial)) { renderRecovery(); return false; }
    }
    suspended++;
    try {
      const ok = await ingestFile(new File([bytes], rec.fileName, { type: DOCX_MIME }), { silent: true, track: rec.track?.baseline ? rec.track : null, versions: { id: rec.versionsId }, lock, fromLocked: !!rec.fromLocked, onlyIfEmpty: auto, ...(handle ? { handle, stamp: rec.stamp && { ...rec.stamp, unsure } } : {}) });
      if (!ok) return false;
      // Sugerowanie trwa dalej — bez tego dokument wracał w Czytaniu, a przycisk „Edycja” kończył śledzenie
      if (rec.track?.baseline && typeof appFrame !== "undefined") appFrame.setReadOnly(false);
    } finally { suspended--; }
    // ta sesja przejmuje szkic (dalsze zmiany nadpisują ten sam wpis)
    sessionId = rec.id;
    storedBytes = storedBase = null;
    stamp = handle ? rec.stamp : null;
    setDirtyState(true);
    dwbUndo.unsaved(); // odzyskana treść to niezapisana praca, nie stan z dysku
    if (!quiet) toast(t(auto ? "draftRestoredAfterUpdate" : "draftRestored", { name: rec.fileName }), "success");
    saveImmediately();
    renderRecovery();
    return true;
  }

  async function discard(id, name) {
    if (!(await appConfirm(t("draftDiscardConfirm", { name }), { title: t("draftDiscardTitle"), ok: t("draftDiscard"), danger: true }))) return;
    await delRec(id);
    renderRecovery();
  }

  // ── aktualizacja aplikacji z niezapisaną pracą (audyt D12) ─────────────────
  // Przed przeładowaniem: szkic zapisany TERAZ + jego id w sessionStorage (przeżywa przeładowanie
  // tej karty, nie wycieka do innych okien). Po starcie nowej wersji szkic wraca sam.
  const CARRY_KEY = "dwb-carry-draft-v1";
  async function carryOverReload() {
    if (!originalFileBytes || currentFileType !== "docx" || !hasUnsavedChanges) return false;
    try {
      clearTimeout(timer);
      timer = 0;
      if (!(await inLine(writeNow))) return false;
      const rec = await getRec(sessionId);
      if (!rec?.bytes) return false;
      sessionStorage.setItem(CARRY_KEY, sessionId);
      return true;
    } catch (_) {
      return false;
    }
  }
  async function resumeCarried() {
    /** @type {string | null} */
    let id = null;
    try { id = sessionStorage.getItem(CARRY_KEY); sessionStorage.removeItem(CARRY_KEY); } catch (_) {}
    if (!id || originalFileBytes) return false;
    try { return await restore(id, { auto: true }); } catch (e) { log(String(e?.message || e), "error"); return false; }
  }

  // ── karta na ekranie startowym ─────────────────────────────────────────────
  function when(ts) {
    const d = new Date(ts);
    if (Number.isNaN(d.getTime())) return "";
    const loc = (typeof I18N !== "undefined" && I18N[currentLang]?.locale) || "pl-PL";
    const time = d.toLocaleTimeString(loc, { hour: "2-digit", minute: "2-digit" });
    const today = new Date();
    const y = new Date(); y.setDate(today.getDate() - 1);
    if (d.toDateString() === today.toDateString()) return t("draftToday", { time });
    if (d.toDateString() === y.toDateString()) return t("draftYesterday", { time });
    return `${d.toLocaleDateString(loc, { day: "numeric", month: "long" })}, ${time}`;
  }

  let renderJob = 0;
  async function renderRecovery() {
    const job = ++renderJob;
    const host = document.getElementById("draftRecovery");
    if (!host) return;
    if (originalFileBytes) { host.replaceChildren(); host.hidden = true; return; }
    const recs = await recoverable();
    if (job !== renderJob || originalFileBytes) return;
    host.replaceChildren();
    host.hidden = !recs.length;
    // Pełna karta tylko dla najnowszego szkicu; reszta pod zwijanym „Pozostałe (N)” z własnym
    // przewijaniem — dawniej do 5 pełnych kart jedna pod drugą zasłaniało ekran startowy
    // (zgłoszenie Mateusza 2026-10-05). Szkice nie obciążają aplikacji (czytane raz przy starcie).
    const cardFor = (r) => {
      const card = document.createElement("div");
      card.className = "draft-card";
      card.setAttribute("role", "group");
      const head = document.createElement("div");
      head.className = "draft-head";
      head.textContent = t("draftTitle");
      const name = document.createElement("div");
      name.className = "draft-name";
      name.textContent = r.fileName;
      const meta = document.createElement("div");
      meta.className = "draft-meta";
      const n = r.data?.changes || 0;
      meta.textContent = [t("draftChangedAt", { when: when(r.savedAt) }), n ? t("draftChanges", { count: n }) : ""].filter(Boolean).join(" · ");
      const actions = document.createElement("div");
      actions.className = "draft-actions";
      const ok = Object.assign(document.createElement("button"), { type: "button", className: "btn primary", textContent: t("draftRestore") });
      ok.addEventListener("click", async () => {
        ok.disabled = true;
        try { await restore(r.id); } catch (e) { log(String(e?.message || e), "error"); toast(t("draftRestoreFailed"), "error", { details: e?.message }); ok.disabled = false; }
      });
      const no = Object.assign(document.createElement("button"), { type: "button", className: "btn", textContent: t("draftDiscard") });
      no.addEventListener("click", () => discard(r.id, r.fileName));
      actions.append(ok, no);
      card.append(head, name, meta, actions);
      return card;
    };
    if (recs[0]) host.append(cardFor(recs[0]));
    if (recs.length > 1) {
      const more = document.createElement("details");
      more.className = "draft-more";
      const sum = document.createElement("summary");
      sum.textContent = t("draftMore", { count: recs.length - 1 });
      const list = document.createElement("div");
      list.className = "draft-more-list";
      recs.slice(1, 12).forEach((r) => list.append(cardFor(r)));
      more.append(sum, list);
      host.append(more);
    }
    if (recs.length) {
      const note = document.createElement("p");
      note.className = "draft-note";
      note.textContent = t("draftNote");
      host.append(note);
    }
  }

  // ── podpięcie pod aplikację ────────────────────────────────────────────────
  /** @type {Promise<any>} */
  let ready = Promise.resolve(); // start zakończony: dokument wrócił albo stoi ekran startowy
  function init() {
    document.addEventListener("dwb:dirty", (e) => {
      if (/** @type {CustomEvent} */ (e).detail?.dirty) save();
      else if (!suspended) dropOwn(); // zapisane / cofnięte do stanu z pliku / nowy dokument
    });
    document.addEventListener("dwb:doc-cleared", () => {
      dropOwn().then(() => { sessionId = newDraftId(); renderRecovery(); });
    });
    // pisanie w podglądzie (bez setDirtyState przy każdej literze)
    docCanvasEl?.addEventListener("input", () => { if (hasUnsavedChanges) save(); }, true);
    // ostatnia chwila przed ewentualnym zabiciem karty przez system
    document.addEventListener("visibilitychange", () => { if (document.visibilityState === "hidden") saveImmediately(); });
    window.addEventListener("pagehide", saveImmediately);
    ready = resumeCarried().then(async (ok) => (await dwbSession.resume()) || ok).then((ok) => (ok ? undefined : renderRecovery()));
  }

  return {
    init, save, saveImmediately, renderRecovery, restore, recoverable, park, unpark, drop, carryOverReload,
    setHeldIds(fn) { heldIds = typeof fn === "function" ? fn : () => []; },
    _id: () => sessionId, _flush: () => saving, _ready: () => ready,
  };
})();

document.addEventListener("DOMContentLoaded", () => dwbDrafts.init());
