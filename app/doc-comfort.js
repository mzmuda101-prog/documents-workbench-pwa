// @ts-check
// doc-comfort.js — wygody wokół dokumentu (audyt QoL Docs 2026-11-06):
//   D1  Czytanie: pierwsza próba pisania (albo dwuklik w akapit) → podpowiedź „Edytuj (Ctrl/⌘+Alt+E)”
//       przy tekście; przycisk przełącza tryb i stawia kursor tam, gdzie kliknięto (jak „Edytuj
//       dokument” w Wordzie na telefonie). Dawniej pisanie w Czytaniu nie robiło nic, bez sygnału.
//   D24 tryb Czytanie/Edycja pamiętany osobno dla dotyku i komputera.
//   D4  pasek stanu przy zaznaczeniu: „57 z 3415 słów” (jak Word).
//   D16 „Strona 3 z 12” w pasku stanu (z granic stron page-breaks.js) + Przejdź do strony (klik, Ctrl/⌘+Alt+G).
//   D10 ponowne otwarcie tego samego pliku: dymek „Wróć do miejsca, w którym skończyłeś” + Przejdź.
//   D17 „Ostatnio otwierane” na ekranie startowym (kopie ostatnich plików w IndexedDB, tylko na tym urządzeniu).
//   D23 rozwinięte sekcje panelu pamiętane między uruchomieniami.

const dwbComfort = (() => {
  const statusWordsEl = document.getElementById("statusWords");
  const statusPageEl = document.getElementById("statusPage");
  const coarse = () => !!window.matchMedia?.("(pointer: coarse)").matches;
  const lsGet = (k) => { try { return localStorage.getItem(k); } catch (_) { return null; } };
  const lsSet = (k, v) => { try { localStorage.setItem(k, v); } catch (_) {} };

  // ── D1: podpowiedź w Czytaniu ──────────────────────────────────────────────
  let hintEl = null;
  let hintTimer = 0;
  let lastPoint = null; // { x, y } ostatniego stuknięcia/kliknięcia w tekst
  let dblHintShown = false; // dwuklik = zwykle zaznaczanie słowa; podpowiedź tylko raz na sesję

  function hideReadHint() {
    clearTimeout(hintTimer);
    hintEl?.remove();
    hintEl = null;
  }
  function caretPointFallback() {
    const s = window.getSelection?.();
    if (s?.rangeCount && docCanvasEl?.contains(s.anchorNode)) {
      const r = s.getRangeAt(0).getClientRects()[0] || s.getRangeAt(0).getBoundingClientRect();
      if (r && (r.width || r.height)) return { x: r.left, y: r.top + r.height / 2 };
    }
    return null;
  }
  function showReadHint(point) {
    if (!originalFileBytes || !readOnlyMode) return;
    // telefon: bez pływającego „Edytuj” — tryb zmienia się u góry (makieta v4, phone-bar.js)
    if (matchMedia("(max-width: 768px)").matches) return;
    hideReadHint();
    const at = point || lastPoint || caretPointFallback();
    hintEl = document.createElement("div");
    hintEl.className = "read-hint";
    hintEl.setAttribute("role", "status");
    const txt = document.createElement("span");
    txt.className = "read-hint-text";
    txt.textContent = t("readHintText");
    const btn = document.createElement("button");
    btn.type = "button";
    btn.className = "read-hint-btn";
    btn.textContent = t("readHintEdit");
    const kbd = document.createElement("span");
    kbd.className = "read-hint-kbd";
    kbd.textContent = typeof dwbShortcuts !== "undefined" ? dwbShortcuts.label("mode") : "Ctrl/⌘+Alt+E";
    btn.append(kbd);
    btn.addEventListener("pointerdown", (e) => e.preventDefault()); // nie zabieraj zaznaczenia
    btn.addEventListener("click", () => { const p = at; hideReadHint(); enterEditAt(p); });
    const close = document.createElement("button");
    close.type = "button";
    close.className = "read-hint-close";
    close.textContent = "✕";
    close.setAttribute("aria-label", t("toastClose"));
    close.addEventListener("click", hideReadHint);
    hintEl.append(txt, btn, close);
    document.body.append(hintEl);
    // przy tekście (nad punktem), a bez punktu — u dołu obszaru dokumentu
    const vp = docViewportEl.getBoundingClientRect();
    const w = hintEl.offsetWidth;
    const h = hintEl.offsetHeight;
    const vw = document.documentElement.clientWidth;
    let x = at ? at.x - w / 2 : vp.left + vp.width / 2 - w / 2;
    let y = at ? at.y - h - 14 : vp.bottom - h - 16;
    if (at && y < vp.top + 6) y = at.y + 18;
    x = Math.max(8, Math.min(vw - w - 8, x));
    y = Math.max(8, Math.min(window.innerHeight - h - 8, y));
    hintEl.style.left = `${Math.round(x)}px`;
    hintEl.style.top = `${Math.round(y)}px`;
    if (lastInputModality === "keyboard") btn.focus({ preventScroll: true });
    hintTimer = setTimeout(hideReadHint, 7000);
  }

  // Edycja + kursor w miejscu kliknięcia (albo w zaznaczeniu / pierwszym widocznym akapicie)
  function enterEditAt(point) {
    const s = window.getSelection?.();
    const keep = s?.rangeCount && docCanvasEl?.contains(s.anchorNode) ? s.getRangeAt(0).cloneRange() : null;
    appFrame.setReadOnly(false);
    const place = () => {
      let range = null;
      if (point) {
        if (document.caretRangeFromPoint) range = document.caretRangeFromPoint(point.x, point.y);
        else if (document.caretPositionFromPoint) {
          const pos = document.caretPositionFromPoint(point.x, point.y);
          if (pos) { range = document.createRange(); range.setStart(pos.offsetNode, pos.offset); range.collapse(true); }
        }
      }
      if (!range || !docCanvasEl.contains(range.startContainer)) range = keep;
      const host = range && /** @type {Element | null} */ (range.startContainer.nodeType === 1 ? range.startContainer : range.startContainer.parentElement)?.closest?.(".docx-editable-p, .docx-edit-root");
      if (!host) { window.dwbKeyboard?.focusDocument(); return; }
      try { /** @type {HTMLElement} */ (host).focus({ preventScroll: true }); } catch (_) {}
      const sel = window.getSelection();
      sel.removeAllRanges();
      sel.addRange(range);
    };
    // przełączenie trybu przebudowuje akapity do edycji (synchronicznie albo w następnej klatce)
    requestAnimationFrame(() => requestAnimationFrame(place));
  }

  const PRINTABLE = (e) => e.key && e.key.length === 1 && !e.ctrlKey && !e.metaKey;
  function inField(el) {
    const tag = String(el?.tagName || "").toLowerCase();
    return tag === "input" || tag === "textarea" || tag === "select" || (el?.isContentEditable && !docCanvasEl?.contains(el));
  }
  document.addEventListener("keydown", (e) => {
    if (!readOnlyMode || !originalFileBytes || currentFileType === "pdf" || e.isComposing || e.defaultPrevented) return;
    if (e.key === "Escape") { hideReadHint(); return; }
    if (!PRINTABLE(e) && e.key !== "Enter" && e.key !== "Backspace" && e.key !== "Delete") return;
    if (e.altKey && !PRINTABLE(e)) return;
    const a = document.activeElement;
    if (inField(a) || document.querySelector("dialog[open]")) return;
    if (!(docViewportEl?.contains(a) || a === document.body || a === document.documentElement)) return;
    if (hintEl) return;
    // spacja w Czytaniu to przewijanie albo szybki podgląd linku (jak na Macu) — nie pisanie;
    // podpowiedź pokaże pierwsza litera
    if (e.key === " ") return;
    showReadHint(null);
  });
  docCanvasEl?.addEventListener("pointerdown", (e) => { lastPoint = { x: e.clientX, y: e.clientY }; }, true);
  docCanvasEl?.addEventListener("dblclick", (e) => {
    if (!readOnlyMode || dblHintShown || !/** @type {Element | null} */ (e.target)?.closest?.("p, li, td")) return;
    dblHintShown = true;
    showReadHint({ x: e.clientX, y: e.clientY });
  });
  docViewportEl?.addEventListener("scroll", () => { if (hintEl) hideReadHint(); }, { passive: true });
  readModeEl?.addEventListener("change", hideReadHint);

  // ── D24: tryb pamiętany osobno dla dotyku i komputera ──────────────────────
  const MODE_KEY = "dwb-read-mode-v1";
  function modeStore() { try { return JSON.parse(lsGet(MODE_KEY) || "{}") || {}; } catch (_) { return {}; } }
  readModeEl?.addEventListener("change", () => {
    const m = modeStore();
    m[coarse() ? "touch" : "desktop"] = readModeEl.checked ? "read" : "edit";
    lsSet(MODE_KEY, JSON.stringify(m));
  });
  function applySavedMode() {
    const want = modeStore()[coarse() ? "touch" : "desktop"];
    if (want === "edit" && readOnlyMode) appFrame.setReadOnly(false);
  }

  // ── D4: słowa zaznaczenia ─────────────────────────────────────────────────
  let selQueued = false;
  function syncSelectionWords() {
    selQueued = false;
    if (!statusWordsEl || !originalFileBytes || !documentStructure) return;
    const sel = window.getSelection?.();
    const total = documentStructure.words.toLocaleString(I18N[currentLang].locale);
    const inDoc = sel && !sel.isCollapsed && sel.rangeCount && docCanvasEl?.contains(sel.anchorNode);
    const n = inDoc && typeof wordTextStats === "function" ? wordTextStats(sel.toString().split("\n")).words : 0;
    statusWordsEl.textContent = n ? t("statusWordsSel", { n: n.toLocaleString(I18N[currentLang].locale), total }) : wordsLabel(documentStructure.words);
  }
  document.addEventListener("selectionchange", () => {
    if (selQueued) return;
    selQueued = true;
    requestAnimationFrame(syncSelectionWords);
  });

  // ── D16: strona X z Y ─────────────────────────────────────────────────────
  // Strony = kartki (section.docx, jawne podziały) + granice z page-breaks.js (pas przerwy albo kreska).
  function pageStarts() {
    const host = docCanvasEl?.querySelector(".docx-preview-host");
    if (!host || docCanvasEl.classList.contains("doc-reflow-mode")) return [];
    const out = [];
    host.querySelectorAll("section.docx").forEach((sec) => {
      const r = sec.getBoundingClientRect();
      if (!r.height) return;
      out.push({ y: r.top, el: sec });
      sec.querySelectorAll(":scope > .dwb-page-gap-band, :scope > .dwb-page-break").forEach((m) => {
        const mr = m.getBoundingClientRect();
        out.push({ y: m.classList.contains("dwb-page-gap-band") ? mr.bottom : mr.top, el: m });
      });
    });
    return out.sort((a, b) => a.y - b.y);
  }
  let pageQueued = false;
  function syncPage() {
    pageQueued = false;
    if (!statusPageEl) return;
    const starts = originalFileBytes ? pageStarts() : [];
    if (starts.length < 1) { statusPageEl.hidden = true; return; }
    const vr = docViewportEl.getBoundingClientRect();
    // 35% wysokości widoku (maks. 240 px): na 2-stronicowym dokumencie strona 2 często nie dochodzi
    // do samej góry ekranu przy końcu przewijania, a mimo to wypełnia widok (AUDYT-MOBILE #14).
    const ref = vr.top + Math.min(vr.height * 0.35, 240);
    let cur = 1;
    starts.forEach((s, i) => { if (s.y <= ref) cur = i + 1; });
    statusPageEl.hidden = false;
    statusPageEl.textContent = t("statusPage", { n: cur, total: starts.length });
    statusPageEl.dataset.total = String(starts.length);
  }
  function schedulePage() {
    if (pageQueued) return;
    pageQueued = true;
    requestAnimationFrame(syncPage);
  }
  async function goToPage() {
    if (!originalFileBytes) return;
    const starts = pageStarts();
    if (!starts.length) { toast(t("goToPageNoPages"), "info"); return; }
    const v = await appPrompt(t("goToPageAsk", { total: starts.length }), "", { title: t("goToPageTitle"), ok: t("goToPageOk") });
    if (v == null) return;
    const n = parseInt(String(v).trim(), 10);
    if (!Number.isFinite(n) || n < 1 || n > starts.length) { toast(t("goToPageBad", { total: starts.length }), "warning"); return; }
    const target = pageStarts()[n - 1];
    docViewportEl.scrollTop += target.y - docViewportEl.getBoundingClientRect().top - 8;
    schedulePage();
  }
  docViewportEl?.addEventListener("scroll", schedulePage, { passive: true });
  window.addEventListener("resize", schedulePage);
  statusPageEl?.addEventListener("click", goToPage);
  document.addEventListener("keydown", (e) => {
    if (!(e.ctrlKey || e.metaKey) || !e.altKey || e.shiftKey || e.code !== "KeyG" || !originalFileBytes) return;
    e.preventDefault();
    goToPage();
  });
  // granice stron rysują się/zmieniają po przebudowie — patrzymy tylko na znaczniki stron
  if (docCanvasEl && typeof MutationObserver === "function") {
    const isMark = (n) => n.nodeType === 1 && (n.classList.contains("dwb-page-gap-band") || n.classList.contains("dwb-page-break") || n.matches("section.docx, .docx-preview-host, .docx-wrapper"));
    new MutationObserver((recs) => {
      for (const r of recs) {
        if ([...r.addedNodes].some(isMark) || [...r.removedNodes].some(isMark)) { schedulePage(); return; }
      }
    }).observe(docCanvasEl, { childList: true, subtree: true });
  }

  // ── D10: wróć do miejsca, w którym skończyłeś ─────────────────────────────
  const RESUME_KEY = "dwb-resume-v1";
  const RESUME_MAX = 30;
  let resumeId = null;
  function resumeList() { try { return JSON.parse(lsGet(RESUME_KEY) || "[]") || []; } catch (_) { return []; } }
  let resumeTimer = 0;
  function rememberPlace() {
    clearTimeout(resumeTimer);
    resumeTimer = 0;
    if (!resumeId || !originalFileBytes || dwbPass.lock()) return; // miejsce w dokumencie z hasłem nie zostaje na urządzeniu
    const a = typeof captureDocScrollAnchor === "function" ? captureDocScrollAnchor() : null;
    if (!a) return;
    const list = resumeList().filter((x) => x.id !== resumeId);
    list.unshift({ id: resumeId, index: a.index, frac: Math.round(a.frac * 1000) / 1000, at: Date.now() });
    lsSet(RESUME_KEY, JSON.stringify(list.slice(0, RESUME_MAX)));
  }
  docViewportEl?.addEventListener("scroll", () => {
    if (!resumeId) return;
    clearTimeout(resumeTimer);
    resumeTimer = setTimeout(rememberPlace, 800);
  }, { passive: true });
  window.addEventListener("pagehide", rememberPlace);
  document.addEventListener("visibilitychange", () => { if (document.visibilityState === "hidden") rememberPlace(); });
  function offerResume(file) {
    resumeId = `${file.name}|${file.size}`;
    const saved = resumeList().find((x) => x.id === resumeId);
    if (!saved || saved.index < 3) return;
    toast(t("resumeAsk"), "info", {
      action: t("resumeGo"),
      duration: 8000,
      onAction: () => goBackTo({ index: saved.index, frac: saved.frac || 0, gap: 0 }),
    });
  }
  function goBackTo(anchor) {
    if (typeof restoreDocScrollAnchor !== "function") return;
    const serial = dwbDocSerial;
    restoreDocScrollAnchor(anchor);
    // tuż po otwarciu układ jeszcze dojeżdża (granice stron, kroje, obrazy, płynne przewinięcie
    // po wczytaniu) — dwie poprawki, o ile użytkownik sam w tym czasie nie przewijał
    let userMoved = false;
    const mark = () => { userMoved = true; };
    const evs = ["wheel", "touchstart", "keydown", "pointerdown"];
    evs.forEach((ev) => docViewportEl.addEventListener(ev, mark, { passive: true, once: true }));
    const fix = () => {
      if (userMoved || serial !== dwbDocSerial) return;
      const cur = captureDocScrollAnchor();
      if (!cur || Math.abs(cur.index - anchor.index) > 1) restoreDocScrollAnchor(anchor);
    };
    setTimeout(fix, 450);
    setTimeout(() => { fix(); evs.forEach((ev) => docViewportEl.removeEventListener(ev, mark)); }, 1200);
  }

  // ── D17: ostatnio otwierane ───────────────────────────────────────────────
  // Kopia pliku (do 15 MB) + uchwyt (Chrome/Edge — wtedy otwieramy świeżą wersję z dysku).
  const RECENT_DB = "dwb-recent";
  const RECENT_MAX = 6; // różnych nazw
  const RECENT_OLDER_MAX = 3; // starszych wersji pliku o tej samej nazwie (lista je zwija)
  const RECENT_MAX_BYTES = 15 * 1024 * 1024;
  const RECENT_TOTAL_BYTES = 60 * 1024 * 1024; // ponad to starsze wersje wypadają pierwsze
  /** @type {Promise<IDBDatabase> | null} */
  let recentDb = null;
  let recentBlocked = false; // starsze okno apki trzyma bazę
  /** @returns {Promise<IDBDatabase>} */
  function rdb() {
    if (!recentDb) {
      recentDb = new Promise((resolve, reject) => {
        if (typeof indexedDB === "undefined") { reject(new Error("no indexedDB")); return; }
        const req = indexedDB.open(RECENT_DB, 2);
        req.onupgradeneeded = (e) => {
          if (e.oldVersion < 1) req.result.createObjectStore("files", { keyPath: "id" });
          req.result.createObjectStore("versions", { keyPath: "id" }); // „Poprzednie wersje” (doc-versions.js)
          req.result.createObjectStore("version-bytes");
        };
        req.onsuccess = () => {
          req.result.onversionchange = () => { req.result.close(); recentDb = null; }; // nowsza apka w innym oknie
          recentDb = Promise.resolve(req.result); // także po odblokowaniu
          resolve(req.result);
          if (!recentBlocked) return;
          recentBlocked = false;
          renderRecent();
          const inFile = document.getElementById("bsRecent");
          if (inFile?.offsetParent) renderRecent(inFile);
          document.dispatchEvent(new CustomEvent("dwb:store-ready")); // „Poprzednie wersje”
        };
        req.onerror = () => { recentDb = null; reject(req.error); };
        // Stare okno apki trzyma bazę. Odmowa zostaje, dopóki to żądanie nie ruszy: następne open()
        // czekałoby za nim bez żadnego zdarzenia, a z nim zapis kopii i lista. Tak samo czeka drugie
        // nowe okno (kolejka jest wspólna, „blocked” dostaje tylko pierwsze), stąd limit czasu.
        const blocked = () => {
          if (req.readyState === "done") return;
          recentBlocked = true;
          reject(new DOMException("dwb-recent: otwarte w starszym oknie", "BlockedError"));
        };
        req.onblocked = blocked;
        setTimeout(blocked, 2500);
      });
      recentDb.catch(() => {});
    }
    return recentDb;
  }
  async function rtx(mode, fn) {
    const d = await rdb();
    return new Promise((resolve, reject) => {
      const tr = d.transaction("files", mode);
      let out;
      const r = fn(tr.objectStore("files"));
      if (r && "onsuccess" in r) r.onsuccess = () => { out = r.result; };
      tr.oncomplete = () => resolve(out);
      tr.onerror = () => reject(tr.error);
      tr.onabort = () => reject(tr.error);
    });
  }
  const recentAll = () => rtx("readonly", (s) => s.getAll()).then((l) => (l || []).sort((a, b) => b.openedAt - a.openedAt)).catch(() => []);
  /** @type {File | null} */
  let staleCopy = null; // otwarta kopia pliku, który nie odpowiedział: jego wpis na liście zostaje, z datą kopii i powiązaniem z plikiem
  async function rememberRecent(file, handle) {
    if (!file || file === staleCopy || file.size > RECENT_MAX_BYTES) return;
    try {
      const bytes = new Uint8Array(await file.arrayBuffer());
      const id = `${file.name}|${file.size}`;
      const rec = { id, name: file.name, size: file.size, type: file.type || "", lastModified: file.lastModified, openedAt: Date.now(), bytes, handle: handle || null };
      await rtx("readwrite", (s) => { try { s.put(rec); } catch (_) { s.put({ ...rec, handle: null }); } });
      const all = await recentAll();
      const extra = recentOverflow(all);
      if (extra.length) await rtx("readwrite", (s) => { extra.forEach((x) => s.delete(x.id)); });
    } catch (_) { /* tryb prywatny / brak miejsca — bez listy */ }
  }
  // Co wypada z listy (all: od najnowszego): ponad RECENT_MAX nazw, ponad RECENT_OLDER_MAX starszych
  // wersji jednej nazwy, a ponad RECENT_TOTAL_BYTES — starsze wersje (najnowszej nie ruszamy).
  function recentOverflow(all) {
    const perName = new Map();
    let bytes = 0;
    return all.filter((rec) => {
      const n = perName.get(rec.name);
      if (n === undefined && perName.size >= RECENT_MAX) return true;
      if (n !== undefined && (n >= RECENT_OLDER_MAX + 1 || bytes + rec.size > RECENT_TOTAL_BYTES)) return true;
      perName.set(rec.name, (n || 0) + 1);
      bytes += rec.size;
      return false;
    });
  }
  const hasRecent = (names) => recentAll().then((l) => l.some((r) => names.includes(r.name)));
  async function openRecent(rec) {
    let file = null;
    let handle = null;
    let lost = false;
    if (rec.handle && typeof rec.handle.requestPermission === "function") {
      try {
        if ((await rec.handle.requestPermission({ mode: "readwrite" })) === "granted") {
          lost = true;
          setLoading(true, t("loadingFile"));
          try { file = await dwbVersions.within(readWhole(rec.handle), OPEN_LIMITS.recent); } finally { setLoading(false); }
          handle = rec.handle;
          lost = false;
        }
      } catch (e) { log(`Ostatnio otwierane: ${e?.message || e}`, "warn"); }
    }
    if (!file) file = new File([rec.bytes], rec.name, { lastModified: rec.lastModified || rec.openedAt, type: rec.type || (/\.pdf$/i.test(rec.name) ? "application/pdf" : "application/vnd.openxmlformats-officedocument.wordprocessingml.document") });
    if (lost) staleCopy = file;
    const item = handle && /\.docx$/i.test(rec.name) ? { file, handle } : { file };
    const ok = typeof openDocumentFiles === "function" ? await openDocumentFiles([item]) : await ingestFile(item.file, item.handle ? { handle: item.handle } : {});
    if (ok && lost) toast(t("recentCopy", { name: rec.name, time: whenText(rec.openedAt, true) }), "warning", { action: t("openFile"), onAction: openFilePicker });
  }
  // Od razu cała treść: getFile() oddaje sam opis pliku, a plik przeniesiony albo w chmurze zawodzi (lub milczy) dopiero przy czytaniu.
  async function readWhole(handle) {
    const f = await handle.getFile();
    return new File([await f.arrayBuffer()], f.name, { type: f.type, lastModified: f.lastModified });
  }
  function whenText(ts, withTime) {
    const d = new Date(ts);
    if (Number.isNaN(d.getTime())) return "";
    const loc = I18N[currentLang]?.locale || "pl-PL";
    const today = new Date();
    const time = d.toLocaleTimeString(loc, { hour: "numeric", minute: "2-digit" });
    const yesterday = new Date(today.getFullYear(), today.getMonth(), today.getDate() - 1);
    if (d.toDateString() === today.toDateString()) return t("recentToday", { t: time });
    if (d.toDateString() === yesterday.toDateString()) return withTime ? t("recentYesterdayAt", { t: time }) : t("recentYesterday");
    // starszy niż ten rok — z rokiem, inaczej „9 paź” sprzed roku wygląda jak tegoroczny
    const date = d.toLocaleDateString(loc, d.getFullYear() === today.getFullYear() ? { day: "numeric", month: "short" } : { day: "numeric", month: "short", year: "numeric" });
    return withTime ? `${date}, ${time}` : date;
  }
  const svgX = '<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" aria-hidden="true"><path d="M18 6 6 18M6 6l12 12"/></svg>';
  async function openRecentFrom(btn, rec) {
    btn.disabled = true;
    try { await openRecent(rec); } catch (e) { log(String(e?.message || e), "error"); toast(t("recentOpenFailed"), "error", { details: e?.message }); }
    btn.disabled = false;
  }
  let recentJob = 0;
  // target: inne miejsce na listę (ekran Plik — backstage.js) — tam lista jest też przy otwartym pliku
  // Pliki o tej samej nazwie = jedna pozycja (najnowsza), starsze wersje zwinięte pod nią.
  async function renderRecent(target) {
    const host = target || document.getElementById("recentFiles");
    if (!host) return;
    const job = target ? 0 : ++recentJob;
    if (!target && originalFileBytes) { host.hidden = true; return; }
    const list = await recentAll();
    if (!target && (job !== recentJob || originalFileBytes)) return;
    host.replaceChildren();
    host.hidden = !list.length && !recentBlocked;
    if (host.hidden) return;
    const groups = new Map();
    list.forEach((rec) => { if (!groups.has(rec.name)) groups.set(rec.name, []); groups.get(rec.name).push(rec); });
    const h = document.createElement("h3");
    h.className = "recent-title";
    h.textContent = t("recentTitle");
    if (recentBlocked) {
      const p = document.createElement("p");
      p.className = "recent-blocked";
      p.setAttribute("role", "status");
      p.textContent = t("storeBlocked");
      host.append(h, p);
      return;
    }
    const ul = document.createElement("ul");
    ul.className = "recent-list";
    groups.forEach((recs, fileName) => {
      const [rec, ...older] = recs;
      const li = document.createElement("li");
      li.className = "recent-item";
      const type = document.createElement("span");
      const isPdf = /\.pdf$/i.test(fileName);
      type.className = `recent-type${isPdf ? " is-pdf" : ""}`;
      type.setAttribute("aria-hidden", "true");
      type.textContent = isPdf ? "PDF" : "DOCX";
      const body = document.createElement("div");
      body.className = "recent-body";
      const open = document.createElement("button");
      open.type = "button";
      open.className = "recent-open";
      const name = document.createElement("span");
      name.className = "recent-name";
      name.dir = "auto"; // nazwa po arabsku/hebrajsku: „.docx” po właściwej stronie
      name.textContent = rec.name;
      open.title = rec.name; // pełna nazwa, gdy dwie linie nie wystarczą
      const meta = document.createElement("span");
      meta.className = "recent-meta";
      meta.textContent = `${whenText(rec.openedAt)} · ${formatFileSize(rec.size)}`;
      meta.id = `recentMeta${ul.childElementCount}${target ? "b" : ""}`;
      open.setAttribute("aria-describedby", meta.id);
      open.append(name);
      open.addEventListener("click", () => openRecentFrom(open, rec));
      body.append(open, meta); // data w jednej linii z „+3 starsze wersje”
      if (older.length) {
        const label = () => (versions.hidden ? t(older.length === 1 ? "recentOlderOne" : "recentOlderFew", { n: older.length }) : t("recentOlderHide"));
        const more = document.createElement("button");
        more.type = "button";
        more.className = "recent-older";
        const versions = document.createElement("ul");
        versions.className = "recent-versions";
        versions.hidden = true;
        versions.id = `recentVer${ul.childElementCount}${target ? "b" : ""}`;
        more.setAttribute("aria-controls", versions.id);
        more.setAttribute("aria-expanded", "false");
        more.textContent = label();
        more.addEventListener("click", () => {
          versions.hidden = !versions.hidden;
          more.setAttribute("aria-expanded", String(!versions.hidden));
          more.textContent = label();
        });
        older.forEach((v) => {
          const vli = document.createElement("li");
          const vb = document.createElement("button");
          vb.type = "button";
          vb.className = "recent-version";
          const when = document.createElement("span");
          when.textContent = whenText(v.openedAt, true);
          const size = document.createElement("span");
          size.textContent = formatFileSize(v.size);
          vb.append(when, size);
          vb.setAttribute("aria-label", t("recentOpenVersion", { name: v.name, when: when.textContent }));
          vb.addEventListener("click", () => openRecentFrom(vb, v));
          vli.append(vb);
          versions.append(vli);
        });
        body.append(more, versions);
      }
      const del = document.createElement("button");
      del.type = "button";
      del.className = "recent-del";
      del.innerHTML = svgX;
      del.setAttribute("aria-label", t("recentRemove", { name: rec.name }));
      del.dataset.hint = "";
      del.dataset.hintPl = "Usuń z listy (plik na dysku zostaje)";
      del.dataset.hintEn = "Remove from the list (the file on disk stays)";
      del.addEventListener("click", async () => {
        await rtx("readwrite", (s) => { recs.forEach((r) => s.delete(r.id)); }).catch(() => {});
        renderRecent(target);
        toast(t("recentRemoved", { name: rec.name }), "success", {
          action: t("undoAction"),
          onAction: () => rtx("readwrite", (s) => { recs.forEach((r) => s.put(r)); }).catch(() => {}).then(() => renderRecent(target)),
        });
      });
      li.append(type, body, del);
      ul.append(li);
    });
    host.append(h, ul);
  }

  // wczytanie pliku przez użytkownika (nie przełączenie karty, nie szkic, nie przykład — te są „silent”)
  document.addEventListener("dwb:doc-loading", () => {
    rememberPlace(); // poprzedni dokument: zapamiętaj, gdzie skończyłeś
  });
  document.addEventListener("dwb:doc-loaded", (e) => {
    const { file, options = {}, ok } = /** @type {CustomEvent} */ (e).detail || {};
    if (ok && !options.silent && file) {
      const type = detectFileType(file.name, file.type);
      if (type === "docx") {
        if (dwbPass.lock()) resumeId = null;
        else offerResume(file);
        if (!options.lock) rememberRecent(file, options.handle); // lock = treść już odszyfrowana; plik z hasłem z dysku zostaje na liście zaszyfrowany
      } else if (type === "pdf") rememberRecent(file, null);
    } else if (ok && options.silent) {
      resumeId = file && !dwbPass.lock() ? `${file.name}|${file.size}` : null;
    }
    schedulePage();
  });
  document.addEventListener("dwb:doc-clearing", () => {
    rememberPlace();
    resumeId = null;
    hideReadHint();
  });
  document.addEventListener("dwb:doc-cleared", () => {
    if (statusPageEl) statusPageEl.hidden = true;
    renderRecent();
  });

  // ── D23: rozwinięte sekcje panelu ──────────────────────────────────────────
  const PANELS_KEY = "dwb-panel-open-v1";
  function restorePanels() {
    let ids = null;
    try { ids = JSON.parse(lsGet(PANELS_KEY) || "null"); } catch (_) {}
    if (!Array.isArray(ids)) return;
    /** @type {NodeListOf<HTMLDetailsElement>} */ (document.querySelectorAll(".sidebar details.panel")).forEach((d) => {
      const want = ids.includes(d.id);
      if (d.open !== want) d.open = want;
    });
  }
  function watchPanels() {
    document.querySelectorAll(".sidebar details.panel").forEach((d) => d.addEventListener("toggle", () => {
      const open = [.../** @type {NodeListOf<HTMLDetailsElement>} */ (document.querySelectorAll(".sidebar details.panel"))].filter((x) => x.open).map((x) => x.id);
      lsSet(PANELS_KEY, JSON.stringify(open));
    }));
  }

  function init() {
    restorePanels();
    watchPanels();
    applySavedMode();
    renderRecent();
    document.addEventListener("dwb:lang", () => {
      syncSelectionWords();
      schedulePage();
      renderRecent();
    });
  }
  document.addEventListener("DOMContentLoaded", init);

  return { showReadHint, hideReadHint, goToPage, syncPage, renderRecent, rememberPlace, goBackTo, enterEditAt, db: rdb, hasRecent, whenText, svgX };
})();
