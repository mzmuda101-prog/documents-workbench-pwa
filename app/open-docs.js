// @ts-check
// open-docs.js — kilka otwartych dokumentów naraz: karty nad dokumentem (prośba Mateusza
// 2026-10-03: „otwieranie wielu dokumentów”).
//
// Dlaczego karty („oddzielnie”), a nie sklejanie w jeden plik: każdy .docx ma własne style,
// numerację list, sekcje i obrazy — sklejony plik zapisywałby się jako NOWY dokument, a zmiany
// nie wracałyby do oryginałów. Karty: każdy plik zostaje sobą, „Zapisz” zapisuje ten na wierzchu.
//
// Jak to działa:
//   - Na wierzchu zawsze JEDEN dokument (cała aplikacja tak działa: podgląd, panele, Cofnij).
//     Dokumenty w tle to bajty pliku zbudowane jak przy „Zapisz” (z niezapisanymi zmianami),
//     nazwa, uchwyt pliku (zapis do oryginału), stan „niezapisane”, miejsce w dokumencie i Cofnij.
//   - Przełączenie = odłożenie bieżącego (buildDocumentForSave) + wczytanie wybranego. Cofnij
//     i Ponów zostają przy swojej karcie (dwbUndo.keep / adopt), przy dużych plikach najnowsze kroki.
//   - Otwarcie pliku, gdy coś jest otwarte, DOKŁADA kartę (dawniej podmieniało dokument po
//     pytaniu o porzucenie zmian). Kilka plików naraz (wybór wielu, upuszczenie, „Otwórz za
//     pomocą”): pierwszy się otwiera, pozostałe czekają jako karty i wczytują się po stuknięciu
//     (PDF konwertuje się dopiero wtedy — telefon nie mieli wszystkiego naraz).
//   - Szkic odzyskiwania (drafts.js): każdy niezapisany dokument w tle ma własny wpis — gdy
//     system zabije aplikację, karta „Niezapisana praca” pokaże każdy z nich osobno.
//   - Ten sam .docx drugi raz → przełączenie na jego kartę, bez duplikatu. PDF drugi raz =
//     konwersja od nowa w nowej karcie (np. ponownie, tym razem z rozpoznawaniem tekstu).

const OPEN_DOCS_MAX = 12;
const OPEN_DOCS_MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";

const dwbOpenDocs = (() => {
  // { id, name, handle, stamp:{name,size,lastModified}|null, file (czeka na wczytanie) | null,
  //   bytes (w tle) | null, dirty, draft:{id,stamp}|null, anchor, pdf }
  const docs = [];
  /** @type {string | null} */
  let activeId = null;
  let seq = 0;
  /** @type {Promise<any>} */
  let job = Promise.resolve();
  const ingest = window.ingestFile; // samo wczytanie, bez kart
  // _dwbFadeSync dopisuje attachOverflowFade (app-frame.js)
  let /** @type {HTMLElement | null} */ tabsEl = null, /** @type {(HTMLElement & { _dwbFadeSync?: () => void }) | null} */ rowEl = null, /** @type {HTMLElement | null} */ addBtn = null;
  const deskMq = matchMedia("(min-width: 769px)"); // ten sam próg co wstążka (ribbon.js)

  const active = () => docs.find((d) => d.id === activeId) || null;
  const byId = (id) => docs.find((d) => d.id === id) || null;
  const fileStamp = (f) => (f ? { name: f.name, size: f.size, lastModified: f.lastModified } : null);
  const sameStamp = (a, b) => !!(a && b && a.name === b.name && a.size === b.size && a.lastModified === b.lastModified);
  const queue = (fn) => (job = job.then(fn, fn));

  // PDF i zdjęcia nie są otwierane „w miejscu” — za każdym razem powstaje z nich nowy .docx
  const CONVERTED = new Set(["pdf", "image"]);
  const OPENABLE = new Set(["docx", "pdf", "image"]);

  // Kilka zdjęć wybranych naraz = strony JEDNEGO dokumentu (tak się fotografuje wielostronicowe
  // pismo). Plik-zastępca niesie zdjęcia w _photos (document.js ingestFile).
  function groupPhotos(list) {
    const photos = list.filter((it) => detectFileType(it.file.name, it.file.type) === "image");
    if (photos.length < 2) return list;
    const first = photos[0].file;
    const base = (first.name || "zdjecie").replace(/\.[^.]+$/, "");
    const set = new File([], `${base} (${photos.length} ${t("photoPagesShort")}).jpg`, { type: "image/jpeg", lastModified: first.lastModified });
    set._photos = photos.map((it) => it.file);
    const out = [];
    for (const it of list) {
      if (it === photos[0]) out.push({ file: set });
      else if (!photos.includes(it)) out.push(it);
    }
    return out;
  }

  async function sameHandle(a, b) {
    if (!a || !b || typeof a.isSameEntry !== "function") return false;
    try { return await a.isSameEntry(b); } catch (_) { return false; }
  }
  async function findOpen(file, handle) {
    if (CONVERTED.has(detectFileType(file?.name, file?.type))) return null;
    for (const d of docs) {
      if (d.pdf) continue;
      if (handle && (await sameHandle(handle, d.handle))) return d;
      if (!handle && !d.handle && sameStamp(fileStamp(file), d.stamp)) return d;
    }
    return null;
  }

  // ── odłożenie dokumentu z wierzchu ─────────────────────────────────────────
  // Bez ani jednego „await” przed końcem: treść, zmiany z ekranu i reszta stanu są z tej samej chwili, a zaraz potem
  // wchodzi nowy dokument (handOver). Sam plik składa się już w tle (d.ready).
  function park(d) {
    d.name = currentFileName || d.name;
    d.handle = fileHandle || null;
    d.disk = currentFileStamp;
    d.file = null;
    if (currentFileType === "pdf") {
      d.pdfRawBytes = originalFileBytes;
      d.pdfView = true;
      d.pdfScrollTop = docViewportEl?.scrollTop || 0;
      d.pdfZoom = window.dwbPdfViewer?.getZoom?.() || 1;
      d.pdfFitMode = !!window.dwbPdfViewer?.isFitMode?.();
      d.pdfPassword = window.dwbPdfViewer?.getPassword?.() || ""; // w pamięci, razem z treścią: powrót na kartę nie pyta drugi raz
      d.dirty = false;
      return;
    }
    d.pdfView = false;
    d.pdfRawBytes = null;
    d.anchor = typeof captureDocScrollAnchor === "function" ? captureDocScrollAnchor() : null;
    d.track = typeof dwbTrack !== "undefined" ? dwbTrack.snapshot() : null; // śledzenie zmian tej karty
    d.versions = dwbVersions.snapshot(); // do którego dokumentu dokładać „Poprzednie wersje”
    d.goneNotes = dwbGoneNotes; // przypisy ze schowka: po powrocie wkleją się dalej (doc-notes.js)
    d.lock = dwbPass.lock(); // hasło tej karty: w pamięci, razem z jej treścią
    d.undo = dwbUndo.keep(); // Cofnij i Ponów tej karty
    d.reading = readOnlyMode;
    d.fresh = currentFileFresh;
    d.fromLocked = currentFileFromLocked;
    d.dirty = !!hasUnsavedChanges;
    d.bytes = originalFileBytes;
    const whole = buildDocumentForSaveNow().then((bytes) => { d.bytes = bytes; return bytes; }, (e) => { log(String(e?.message || e), "error"); return d.bytes; });
    const guard = dwbGuard.snapshot(whole); // z czym porównać plik przy zapisie (self-check.js)
    d.ready = guard.then((g) => { d.guard = g; });
    d.draft = typeof dwbDrafts !== "undefined" ? dwbDrafts.park(whole) : null;
  }
  const parked = (d) => !!(d?.bytes || d?.pdfRawBytes);

  // Karta, której miejsce ma zająć otwierany plik. Do ostatniej chwili jest zwykłym dokumentem: można w niej pisać,
  // cofać i zapisywać, a gdy plik się nie otworzy, nic się w niej nie zmienia.
  let leaving = null;
  // replace — podmiana treści i widoku na nowy dokument, bez „await” (document.js, pdf-viewer.js)
  async function handOver(replace) {
    const d = leaving;
    if (!originalFileBytes || currentFileType === "pdf") { if (d && d === active()) park(d); replace(); return; }
    for (let done = false, tries = 1; !done; tries++) {
      if (typeof dwbTextbox !== "undefined") await dwbTextbox.settle?.()?.catch?.(() => {}); // pisanie w polu tekstowym należy do tej karty
      await withSettledDocument(async () => {
        await mergeInlineEditsIntoBytesNow(); // błąd składania pliku ma wyjść teraz, gdy dokument jest jeszcze na ekranie
        if (inlineStructuralPending || typingHeld() || dwbUndo.isBusy()) return; // Enter albo Cofnij w trakcie składania: jeszcze raz
        // litery z czasu składania też. shortcut: do 5 prób, bo pisanie bez przerwy w dużym pliku nie dałoby się otworzyć następnemu;
        // ostatnie litery składa wtedy park() w tle
        if (tries < 5 && collectInlineParagraphEdits().length) return;
        done = true;
        if (d && d === active() && originalFileBytes) park(d);
        replace();
      });
    }
  }
  // Otwarcie czegoś w miejsce karty `from`. Nieudane: zostaje ona (albo wraca), a gdy jej nie było, ekran startowy.
  async function inPlaceOf(from, run) {
    const serial = dwbDocSerial;
    leaving = from;
    let ok = false;
    try { ok = await run(); } finally {
      leaving = null;
      if (!ok && serial !== dwbDocSerial) {
        if (!parked(from) || !docs.includes(from) || !(await load(from))) {
          activeId = null; // karta z odłożoną treścią zostaje na pasku
          if (originalFileBytes) clearDocumentState();
        }
      }
    }
    return ok;
  }

  // Wczytanie karty na wierzch (z bajtów albo z pliku, który jeszcze czekał).
  async function load(d) {
    await d.ready;
    let ok;
    if (d.pdfView && d.pdfRawBytes) {
      ok = await ingest(new File([d.pdfRawBytes], d.name, { type: "application/pdf" }), {
        silent: true,
        pdfMode: "view",
        scrollTop: d.pdfScrollTop,
        zoom: d.pdfZoom,
        fitMode: d.pdfFitMode,
        password: d.pdfPassword,
        ...(d.handle ? { handle: d.handle, stamp: d.disk } : {}),
      });
    } else if (d.bytes) {
      ok = await ingest(new File([d.bytes], d.name, { type: OPEN_DOCS_MIME }), { silent: true, track: d.track || null, versions: d.versions, guard: d.guard, undo: d.undo, goneNotes: d.goneNotes, lock: d.lock, fresh: !!d.fresh, fromLocked: !!d.fromLocked, ...(d.handle ? { handle: d.handle, stamp: d.disk } : {}) });
      if (ok) {
        if (d.dirty) {
          if (typeof dwbDrafts !== "undefined") dwbDrafts.unpark(d.draft);
          setDirtyState(true);
        }
        // Sugerowanie wraca jako Sugerowanie, choć druga karta była w Czytaniu (tryb jest wspólny dla okna);
        // w Czytaniu kliknięcie „Edycja” kończyłoby śledzenie
        if (d.track?.baseline && !d.reading && typeof appFrame !== "undefined") appFrame.setReadOnly(false);
        if (d.anchor && typeof restoreDocScrollAnchor === "function") restoreDocScrollAnchor(d.anchor);
      }
    } else if (d.file) {
      ok = await ingest(d.file, { ...(d.handle && !d.pdf ? { handle: d.handle } : {}), ...(d.fresh ? { fresh: true } : {}), ...(d.lock ? { lock: d.lock } : {}) });
    }
    if (ok) {
      d.bytes = null;
      d.pdfRawBytes = null;
      d.file = null;
      d.draft = null;
      d.undo = null;
      d.pdfPassword = ""; // hasło ma teraz otwarty dokument; do karty wraca przy odłożeniu
      d.lock = null;
      d.pdfView = currentFileType === "pdf";
      d.name = currentFileName || d.name;
      d.handle = fileHandle || null;
      activeId = d.id;
    }
    return !!ok;
  }

  function switchTo(id) {
    return queue(async () => {
      const target = byId(id);
      const cur = active();
      if (!target || target === cur) return false;
      const ok = await inPlaceOf(cur, () => load(target));
      const waits = !ok && !!target.file && dwbPass.gaveUp(); // „Anuluj” w oknie hasła: karta czeka dalej
      if (!ok) {
        if (!waits) toast(t("docTabSwitchFailed", { name: target.name }), "error");
        if (!target.bytes && !waits) docs.splice(docs.indexOf(target), 1); // plik nie do otwarcia — bez martwej karty
      }
      render();
      return ok;
    });
  }

  // Po zamknięciu karty z wierzchu
  async function openNext(d) {
    if (active() || !docs.includes(d)) return; // w międzyczasie wszedł inny plik
    const ok = await inPlaceOf(null, () => load(d));
    const i = docs.indexOf(d);
    if (!ok && d.file && !dwbPass.gaveUp()) { // plik nie do otwarcia: bez martwej karty, na wierzch kolejna
      docs.splice(i, 1);
      if (docs.length) await openNext(docs[Math.max(0, i - 1)]);
    }
    render();
  }

  // Ten sam plik otwarty drugi raz („Otwórz za pomocą” trafia do działającego okna): czy na dysku jest już coś innego.
  // Sama data nie wystarcza (kopia w chmurze zmienia ją bez zmiany treści), więc czysty dokument porównujemy z treścią.
  /** @param {any} d @param {File} file */
  async function changedOnDisk(d, file) {
    const on = d === active();
    const was = on ? currentFileStamp : d.file ? diskStamp(d.file) : d.disk;
    if (sameDisk(was, file)) return false;
    if (d.file) return true;
    if (on ? hasUnsavedChanges : d.dirty) return !!was;
    const mine = on ? originalFileBytes : d.bytes;
    if (!mine || mine.byteLength !== file.size) return true;
    setLoading(true, t("loadingFile"));
    const buf = await readPicked(file).finally(() => setLoading(false)); // bez limitu milczący plik zatrzymywał kolejkę otwierania
    if (!buf) return false; // zostaje karta; jej data z dysku się nie zmienia, więc „Zapisz” jeszcze to sprawdzi
    const disk = new Uint8Array(buf);
    if (disk.some((b, i) => b !== mine[i])) return true;
    // zmieniła się sama data: od teraz z nią porównujemy, inaczej po dopisaniu litery padłoby pytanie bez powodu
    if (d !== active()) d.disk = diskStamp(file);
    else if (originalFileBytes === mine) currentFileStamp = diskStamp(file);
    return false;
  }
  /** Karta dostaje nowszą treść z dysku, w tym samym miejscu dokumentu. @param {any} d @param {File} file */
  async function reread(d, file) {
    const dirty = d === active() ? !!hasUnsavedChanges : d.dirty;
    if (dirty && !(await appConfirm(t("diskNewerMsg", { name: d.name }), { title: t("diskChangedTitle"), ok: t("diskNewerLoad"), cancel: t("diskNewerKeep"), danger: true }))) {
      // zostają zmiany z karty: „Zapisz” jeszcze raz zapyta, zanim nadpisze tamten plik
      if (d === active()) currentFileStamp = currentFileStamp && { ...currentFileStamp, unsure: true };
      else d.disk = d.disk && { ...d.disk, unsure: true };
      return d.id === activeId || switchTo(d.id);
    }
    const ok = await queue(async () => {
      if (!docs.includes(d)) return false;
      await d.ready;
      if (d !== active()) {
        const was = { ...d };
        Object.assign(d, { file, bytes: null, dirty: false, draft: null, undo: null, track: null, lock: null, ready: null });
        const done = await inPlaceOf(active(), () => load(d));
        if (!done) Object.assign(d, was); // plik z dysku nie do otwarcia: karta zostaje ze swoją pracą i szkicem
        else if (was.draft) dwbDrafts.drop(was.draft);
        if (done && was.anchor) restoreDocScrollAnchor(was.anchor);
        return done;
      }
      if (hasUnsavedChanges && !dirty) return false; // zdążył coś dopisać: jego treść zostaje
      const anchor = captureDocScrollAnchor();
      const done = await inPlaceOf(d, () => ingest(file, { silent: true, handle: d.handle })); // nieudane: wraca treść karty
      if (!done) return false;
      if (d.draft && (dirty || !d.dirty)) dwbDrafts.drop(d.draft); // litery dopisane w trakcie wczytywania zostają w szkicu
      Object.assign(d, { bytes: null, dirty: false, draft: null, undo: null, track: null, lock: null });
      if (anchor) restoreDocScrollAnchor(anchor);
      return true;
    });
    render();
    if (ok) toast(t("diskReloaded", { name: d.name }), "info");
    return ok;
  }

  // ── nowe pliki ─────────────────────────────────────────────────────────────
  // Jedno otwieranie naraz: dwa szybkie „Otwórz za pomocą” tego samego pliku nie robią dwóch kart, bo drugie
  // sprawdza karty dopiero, gdy pierwsza już stoi.
  /** @type {Promise<any>} */
  let gate = Promise.resolve();
  /** @param {any[]} items */
  const openFiles = (items) => (gate = gate.then(() => openNow(items), () => openNow(items)));
  // items: [{ file, handle?, lock?, stale? }]; stale = tekst ostrzeżenia: file to kopia, bo plik spod handle nie odpowiedział.
  // Uchwyt służy wtedy tylko do znalezienia karty, w której ten plik już jest. Pierwszy otwiera się od razu, reszta czeka jako karty.
  async function openNow(items) {
    const list = groupPhotos((items || []).filter((it) => it && it.file));
    if (!list.length) return false;
    if (list.length === 1) {
      const type = detectFileType(list[0].file.name, list[0].file.type);
      if (!OPENABLE.has(type)) return window.ingestFile(list[0].file); // komunikat „nieobsługiwany”
    }
    /** @type {any} */
    let first = null;
    const waiting = [];
    let room = OPEN_DOCS_MAX - docs.length;
    for (const it of list) {
      const known = await findOpen(it.file, it.handle) || (it.stale && await findOpen(it.file, null));
      if (known) {
        if (it.handle && !it.stale && await changedOnDisk(known, it.file)) {
          if (list.length === 1) return reread(known, it.file);
          await reread(known, it.file);
        }
        if (!first) first = known;
        if (list.length === 1) toast(t("docTabAlready", { name: known.name }), "info");
        continue;
      }
      const type = detectFileType(it.file.name, it.file.type);
      if (!OPENABLE.has(type)) continue;
      if (room <= 0) {
        toast(t("docTabsLimit", { n: OPEN_DOCS_MAX }), "warning");
        break;
      }
      room--;
      const d = { id: `t${++seq}`, name: it.file.name, handle: (!it.stale && it.handle) || null, stale: it.stale, stamp: fileStamp(it.file), file: it.file, bytes: null, dirty: false, draft: null, anchor: null, pdf: CONVERTED.has(type), fresh: !!it.fresh, lock: it.lock || null };
      if (!first) first = d;
      else waiting.push(d);
    }
    if (!first) { render(); return false; }
    let ok = true;
    if (first.file && !docs.includes(first)) {
      // pierwszy nowy plik: przez zwykłe ingestFile (karta powstaje w opakowaniu niżej)
      ok = await window.ingestFile(first.file, { ...(first.handle && !first.pdf ? { handle: first.handle } : {}), ...(first.fresh ? { fresh: true } : {}), ...(first.lock ? { lock: first.lock } : {}), ...(first.stale ? { stale: first.stale } : {}) });
    } else if (first.id !== activeId) {
      ok = await switchTo(first.id);
    }
    await job;
    const added = waiting.length;
    docs.push(...waiting);
    render();
    if (added && docs.length > 1) {
      const n = docs.length;
      const few = n % 10 >= 2 && n % 10 <= 4 && (n % 100 < 12 || n % 100 > 14);
      toast(t(few ? "docTabsAdded" : "docTabsAddedMany", { n }), "info");
    }
    return ok;
  }

  // ── zamykanie ──────────────────────────────────────────────────────────────
  function closeTab(id) {
    const d = byId(id);
    if (!d) return;
    if (d.id === activeId) {
      if (typeof requestCloseDocument === "function") requestCloseDocument();
      return;
    }
    if (d.dirty) {
      // karta w tle z niezapisanymi zmianami: Zapisz / Nie zapisuj / Anuluj (jak Word);
      // „Zapisz” przenosi na tę kartę i zamyka ją po zapisie
      askSaveChanges(d.name).then(async (answer) => {
        if (!answer || !docs.includes(d)) return;
        if (answer === "save") {
          if (!(await switchTo(d.id))) return;
          if (typeof requestCloseDocument === "function") await requestCloseDocument();
          return;
        }
        if (typeof dwbDrafts !== "undefined") dwbDrafts.drop(d.draft);
        docs.splice(docs.indexOf(d), 1);
        render();
      });
      return;
    }
    if (typeof dwbDrafts !== "undefined") dwbDrafts.drop(d.draft);
    docs.splice(docs.indexOf(d), 1);
    render();
  }

  // ── karty (UI) ─────────────────────────────────────────────────────────────
  function render() {
    if (!tabsEl || !rowEl) return;
    const cur = active();
    // Tuż po podmianie na ekranie jest już NOWY plik, a karta na wierzchu to jeszcze
    // odłożony — nie przepisuj jej nazwy ani „niezapisane” ze stanu ekranu.
    if (cur && !parked(cur)) {
      cur.name = currentFileName || cur.name;
      cur.dirty = !!hasUnsavedChanges;
    }
    // przy wstążce (dolny pasek, jak w Wordzie) karta jest zawsze, też przy jednym pliku
    // (na telefonie także wtedy, gdy nic nie jest otwarte, a po „Anuluj” w oknie hasła czeka ostatnia karta)
    const show = docs.length > (deskMq.matches || (!activeId && dwbPass.gaveUp()) ? 0 : 1);
    if (tabsEl.hidden === show) {
      tabsEl.hidden = !show;
      document.body.classList.toggle("has-doc-tabs", show);
      // rząd kart przesuwa obszar dokumentu: panel obok (≥1024 px) i wysokość dokumentu w dół
      if (typeof appFrame !== "undefined") appFrame.syncDock?.();
      if (typeof syncDocViewportHeight === "function") syncDocViewportHeight();
    }
    if (!show) { rowEl.replaceChildren(); return; }
    const frag = document.createDocumentFragment();
    for (const d of docs) {
      const on = d.id === activeId;
      const wrap = document.createElement("div");
      wrap.className = "doc-tab" + (on ? " is-active" : "") + (d.dirty ? " is-dirty" : "") + (d.file ? " is-waiting" : "");
      wrap.dataset.tab = d.id;
      const btn = document.createElement("button");
      btn.type = "button";
      btn.className = "doc-tab-btn";
      btn.setAttribute("role", "tab");
      btn.setAttribute("aria-selected", on ? "true" : "false");
      btn.tabIndex = on ? 0 : -1;
      const extra = [d.dirty ? t("docTabUnsaved") : "", d.file ? t("docTabNotLoaded") : ""].filter(Boolean).join(", ");
      const fullLabel = extra ? `${d.name} — ${extra}` : d.name;
      btn.setAttribute("aria-label", fullLabel);
      btn.title = fullLabel;
      btn.setAttribute("data-hint", "");
      btn.setAttribute("data-hint-pl", fullLabel);
      btn.setAttribute("data-hint-en", fullLabel);
      btn.setAttribute("data-hint-delay", "0.6");
      const dot = document.createElement("span");
      dot.className = "doc-tab-dot";
      dot.setAttribute("aria-hidden", "true");
      const name = document.createElement("span");
      name.className = "doc-tab-name";
      name.dir = "auto";
      const ext = d.name.match(/\.(docx|pdf|jpe?g|png|webp|heic|heif)$/i);
      const baseName = ext ? d.name.slice(0, -ext[0].length) : d.name;
      name.textContent = typeof dwbMiddleTruncate === "function" ? dwbMiddleTruncate(baseName, 26) : baseName;
      // rozszerzenie i ikona pliku widać tylko na dolnym pasku przy wstążce (makieta)
      const ico = document.createElement("span");
      ico.className = "doc-tab-ico";
      ico.setAttribute("aria-hidden", "true");
      ico.innerHTML = '<svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M14 3H6a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V9z"/><path d="M14 3v6h6"/></svg>';
      btn.append(ico, dot, name);
      if (ext) {
        const e = document.createElement("span");
        e.className = "doc-tab-ext";
        e.textContent = ext[0];
        btn.append(e);
      }
      if ((d.pdf && d.file) || d.pdfView) {
        const badge = document.createElement("span");
        badge.className = "doc-tab-kind";
        badge.textContent = d.pdfView ? "PDF" : (detectFileType(d.name, d.file?.type) === "image" ? "FOTO" : "PDF");
        badge.setAttribute("aria-hidden", "true");
        btn.append(badge);
      }
      const x = document.createElement("button");
      x.type = "button";
      x.className = "doc-tab-close";
      x.tabIndex = -1;
      x.setAttribute("aria-label", t("docTabClose", { name: d.name }));
      x.innerHTML = '<svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.4" stroke-linecap="round" aria-hidden="true"><path d="M6 6l12 12M18 6L6 18"/></svg>';
      wrap.append(btn, x);
      frag.append(wrap);
    }
    rowEl.replaceChildren(frag);
    rowEl.setAttribute("aria-label", t("docTabsAria"));
    addBtn?.setAttribute("aria-label", t("docTabAdd"));
    // karta na wierzchu widoczna w przewijanym rzędzie
    const onEl = rowEl.querySelector(".doc-tab.is-active");
    if (onEl) {
      const r = onEl.getBoundingClientRect(), rr = rowEl.getBoundingClientRect();
      if (r.left < rr.left || r.right > rr.right) rowEl.scrollLeft += r.left < rr.left ? r.left - rr.left - 12 : r.right - rr.right + 12;
    }
    rowEl._dwbFadeSync?.();
  }
  let renderQueued = false;
  function renderSoon() {
    if (renderQueued) return;
    renderQueued = true;
    requestAnimationFrame(() => { renderQueued = false; render(); });
  }

  function initUi() {
    tabsEl = document.getElementById("docTabs");
    rowEl = document.getElementById("docTabsRow");
    addBtn = document.getElementById("docTabAdd");
    if (!tabsEl || !rowEl) return;
    const row = rowEl;
    if (typeof attachOverflowFade === "function") attachOverflowFade(rowEl);
    deskMq.addEventListener("change", renderSoon);
    rowEl.addEventListener("click", (e) => {
      const wrap = /** @type {HTMLElement | null} */ (/** @type {Element} */ (e.target).closest(".doc-tab"));
      if (!wrap) return;
      if (/** @type {Element} */ (e.target).closest(".doc-tab-close")) closeTab(wrap.dataset.tab);
      else if (wrap.dataset.tab !== activeId) switchTo(wrap.dataset.tab);
    });
    // środkowy przycisk myszy zamyka kartę (jak w przeglądarce)
    rowEl.addEventListener("auxclick", (e) => {
      const wrap = e.button === 1 && /** @type {Element} */ (e.target).closest(".doc-tab");
      if (wrap) { e.preventDefault(); closeTab(/** @type {HTMLElement} */ (wrap).dataset.tab); }
    });
    // ←/→ między kartami (role=tablist), Delete zamyka
    rowEl.addEventListener("keydown", (e) => {
      const wrap = /** @type {HTMLElement | null} */ (/** @type {Element} */ (e.target).closest(".doc-tab"));
      if (!wrap) return;
      const tabs = [...row.querySelectorAll(".doc-tab")];
      const i = tabs.indexOf(wrap);
      /** @type {Element | null} */
      let next = null;
      if (e.key === "ArrowRight") next = tabs[(i + 1) % tabs.length];
      else if (e.key === "ArrowLeft") next = tabs[(i - 1 + tabs.length) % tabs.length];
      else if (e.key === "Home") next = tabs[0];
      else if (e.key === "End") next = tabs[tabs.length - 1];
      else if (e.key === "Delete") { e.preventDefault(); closeTab(wrap.dataset.tab); return; }
      if (!next) return;
      e.preventDefault();
      /** @type {HTMLElement | null} */ (next.querySelector(".doc-tab-btn"))?.focus();
    });
    addBtn?.addEventListener("click", () => { if (typeof openFilePicker === "function") openFilePicker(); });
    placeTabs();
  }

  // Szeroki ekran (≥1024 px — jak panel obok dokumentu): karty stoją W nagłówku, między nazwą
  // pliku a „Zapisz” (tam jest wolne miejsce) — dokument nie traci całego pasa wysokości.
  // Węziej: osobny, niski rząd pod nagłówkiem (telefon: chowa się razem z nagłówkiem).
  // Bez chowania „do najechania myszką” — na tablecie/telefonie nie ma najechania.
  const HERO_TABS_MQ = "(min-width: 1024px)";
  /** @type {Comment | null} */
  let tabsHome = null;
  function placeTabs() {
    const hero = document.querySelector(".hero");
    const right = hero?.querySelector(".hero-right");
    if (!tabsEl || !right) return;
    if (document.body.classList.contains("rb-on")) return; // wstążka (ribbon.js): karty stoją na dolnym pasku
    if (!tabsHome) {
      tabsHome = document.createComment(" miejsce kart pod nagłówkiem ");
      tabsEl.before(tabsHome);
      window.matchMedia(HERO_TABS_MQ).addEventListener?.("change", placeTabs);
    }
    const inHero = window.matchMedia(HERO_TABS_MQ).matches;
    if (inHero === (tabsEl.parentElement === hero)) return;
    if (inHero) hero?.insertBefore(tabsEl, right);
    else tabsHome.after(tabsEl);
    tabsEl.classList.toggle("in-hero", inHero);
    if (!tabsEl.hidden) {
      if (typeof appFrame !== "undefined") appFrame.syncDock?.();
      if (typeof syncDocViewportHeight === "function") syncDocViewportHeight();
      rowEl?._dwbFadeSync?.();
    }
  }

  // ── podpięcie pod aplikację ────────────────────────────────────────────────
  function init() {
    initUi();
    if (typeof dwbDrafts !== "undefined") dwbDrafts.setHeldIds(() => docs.filter((d) => d.draft).map((d) => d.draft.id));

    // Otwieranie nie porzuca już bieżącego dokumentu (zostaje w karcie) — bez pytania.
    window.confirmDiscardChanges = function confirmDiscardChangesTabs() {
      if (docs.length >= OPEN_DOCS_MAX && originalFileBytes) {
        toast(t("docTabsLimit", { n: OPEN_DOCS_MAX }), "warning");
        return false;
      }
      return true;
    };

    // Każdy nowy dokument (Otwórz, upuszczenie, przykład, nowy z szablonu, odzyskany szkic,
    // PDF po konwersji) przechodzi przez ingestFile — tu bieżący idzie do karty w tle.
    window.ingestFile = function ingestFileTabs(file, options = {}) {
      if (options.nested) return ingest(file, options); // PDF albo zdjęcie po zamianie na .docx: ciąg dalszy tego samego otwierania
      return queue(async () => {
        if (options.onlyIfEmpty && originalFileBytes) return false; // samo wznowienie ustępuje plikowi, który człowiek zdążył otworzyć
        if (originalFileBytes && docs.length >= OPEN_DOCS_MAX) {
          toast(t("docTabsLimit", { n: OPEN_DOCS_MAX }), "warning");
          return false;
        }
        if (originalFileBytes && !active()) {
          // dokument otwarty zanim moduł ruszył (nie powinno się zdarzyć) — dopisz go
          docs.push({ id: `t${++seq}`, name: currentFileName, handle: fileHandle || null, stamp: null, file: null, bytes: null, dirty: !!hasUnsavedChanges, draft: null, anchor: null, pdf: false });
          activeId = docs[docs.length - 1].id;
        }
        const prev = active(); // dopiero teraz: plik otwierany przed tym mógł zmienić kartę na wierzchu
        const ok = await inPlaceOf(prev, () => ingest(file, options));
        if (ok) {
          const type = detectFileType(file?.name, file?.type);
          const d = { id: `t${++seq}`, name: currentFileName, handle: fileHandle || null, stamp: options.handle || CONVERTED.has(type) ? null : fileStamp(file), file: null, bytes: null, pdfRawBytes: null, pdfView: currentFileType === "pdf", dirty: false, draft: null, anchor: null, pdf: CONVERTED.has(type) };
          const at = prev ? docs.indexOf(prev) + 1 : docs.length;
          docs.splice(at, 0, d);
          activeId = d.id;
        }
        render();
        return ok;
      });
    };

    // Zamknięcie dokumentu na wierzchu: jego karta znika, na wierzch wchodzi poprzednia.
    document.addEventListener("dwb:doc-cleared", () => {
      const cur = active();
      if (cur) {
        const i = docs.indexOf(cur);
        docs.splice(i, 1);
        activeId = null;
        const next = docs[Math.max(0, i - 1)];
        if (next) queue(() => openNext(next));
      }
      render();
    });

    // „niezapisane” na karcie na bieżąco i zmiana języka
    document.addEventListener("dwb:dirty", renderSoon);
    document.addEventListener("dwb:lang", renderSoon);
  }

  return { init, openFiles, switchTo, closeTab, handOver, list: () => docs.map((d) => ({ id: d.id, name: d.name, dirty: d.id === activeId ? !!hasUnsavedChanges : d.dirty, active: d.id === activeId, waiting: !!d.file })), _idle: () => job };
})();

// Wiele plików naraz (wybór wielu, upuszczenie, „Otwórz za pomocą”).
function openDocumentFiles(items) {
  return dwbOpenDocs.openFiles(items);
}

document.addEventListener("DOMContentLoaded", () => dwbOpenDocs.init());
