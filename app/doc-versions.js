// @ts-check
// doc-versions.js — „Poprzednie wersje” (Plik > Informacje): każdy „Zapisz” / „Zapisz jako” zostawia
// w tej przeglądarce kopię pliku; pierwszy zapis dokłada też plik sprzed zapisu.
//
// Magazyn: ta sama baza co „Ostatnio otwierane” (doc-comfort.js), dwa składy:
//   versions      { id, name, handle, lastFp, list: [{ key, at, storedAt, size, fp, kind, name }] } bez treści
//                 oraz wpis GONE { fps }: odciski usuniętych kopii, żeby następny zapis ich nie przywrócił
//   version-bytes key → bajty (czytane dopiero przy Otwórz / Porównaj)
// Ten sam dokument to: ten sam plik na dysku (uchwyt), a bez uchwytu (Safari, iPhone) ta sama nazwa
// ORAZ treść taka jak przy ostatnim zapisie. Sama nazwa nie wystarcza: takie kopie stoją osobno,
// w „Podobne dokumenty”, żeby dwie różne „umowa.docx” nie zlały się w jedną historię.
// Zapis kopii idzie po właściwym „Zapisz” (przed nim tylko odczyt starego pliku, z limitem czasu)
// i nigdy go nie zatrzymuje; błąd = krótki dymek.

const dwbVersions = (() => {
  const MB = 1024 * 1024;
  const limits = { perDoc: 20, total: 100 * MB, file: 25 * MB };
  const READ_MS = 1500; // dysk sieciowy / plik w chmurze może nie odpowiedzieć
  const GONE = "gone";
  const hostEl = document.getElementById("verBody");
  /** @typedef {{ bytes?: Uint8Array, file?: File, at: number, name: string, fp?: string }} Base */
  /** @type {{ id?: string, base?: Base | null }} */
  let state = {}; // dokument na wierzchu; karty w tle i szkice noszą swój (snapshot)
  /** @type {Promise<any>} */
  let queue = Promise.resolve();
  const told = new Set();

  // fn dostaje składy i może czekać tylko na żądania tej transakcji; błąd = wszystko wycofane
  async function tx(mode, fn) {
    const d = await dwbComfort.db();
    return new Promise((resolve, reject) => {
      const tr = d.transaction(["versions", "version-bytes"], mode);
      let out, err = null;
      tr.oncomplete = () => resolve(out);
      tr.onabort = () => reject(err || tr.error || new Error("abort"));
      fn(tr.objectStore("versions"), tr.objectStore("version-bytes")).then((r) => { out = r; }, (e) => { err = e; try { tr.abort(); } catch (_) { reject(e); } });
    });
  }
  const req = (r) => new Promise((resolve, reject) => { r.onsuccess = () => resolve(r.result); r.onerror = () => reject(r.error); });
  const docsIn = async (s) => (await req(s.getAll())).filter((d) => d.id !== GONE);
  const allDocs = () => tx("readonly", docsIn);
  const goneIn = async (s) => (await req(s.get(GONE)))?.fps || [];
  // Zmiany po kolei, także między oknami: dwa okna z tym samym plikiem nie zakładają dwóch historii.
  async function locked(fn) {
    if (!navigator.locks) return fn();
    let started = false;
    try {
      return await navigator.locks.request("dwb-versions", { signal: AbortSignal.timeout(3000) }, () => { started = true; return fn(); });
    } catch (e) {
      if (started) throw e;
      return fn(); // uśpione okno trzyma kolejkę: lepsza osobna historia niż brak kopii
    }
  }
  function enqueue(fn) {
    const run = queue.then(() => locked(fn));
    queue = run.catch(() => {});
    return run;
  }
  /** @param {Promise<any>} p @param {number} [ms] @returns {Promise<any>} */
  const within = (p, ms = READ_MS) => Promise.race([p, new Promise((_, reject) => { setTimeout(() => reject(new DOMException("brak odpowiedzi", "TimeoutError")), ms); })]);

  // Odcisk treści: części pliku z sumami CRC. Bez dat w zipie, więc ten sam dokument zbudowany drugi raz ma ten sam odcisk.
  // Plik z hasłem ma przy każdym zapisie inne bajty i nie da się zajrzeć do środka: odcisk całego pliku.
  async function fingerprint(bytes) {
    if (notDocxReason(bytes) === "docxPassword") return crypto.subtle ? hex(await crypto.subtle.digest("SHA-256", bytes)) : `${bytes.length}:${bytes.slice(-64)}`;
    const zip = await window.JSZip.loadAsync(bytes);
    const parts = Object.values(zip.files).filter((f) => !f.dir).map((f) => `${f.name}:${f._data?.crc32}:${f._data?.uncompressedSize}`).sort().join("|");
    if (!crypto.subtle) return parts; // http poza localhost
    return hex(await crypto.subtle.digest("SHA-256", new TextEncoder().encode(parts)));
  }
  const hex = (sum) => [...new Uint8Array(sum)].map((x) => x.toString(16).padStart(2, "0")).join("");
  async function readBase(base) {
    if (!base) return null;
    if (!base.bytes && base.file) base.bytes = new Uint8Array(await within(base.file.arrayBuffer()));
    if (!base.fp) base.fp = await fingerprint(base.bytes);
    return base;
  }
  async function sameHandle(a, b) {
    try { return !!(await a.isSameEntry(b)); } catch (_) { return false; }
  }
  async function findDoc(docs, { id, name, handle, fp }) {
    const free = [];
    for (const d of docs) {
      if (handle && d.handle) { if (await sameHandle(handle, d.handle)) return d; }
      else if (d.name === name) free.push(d);
    }
    return free.find((d) => d.id === id) || free.find((d) => fp && d.lastFp === fp) || null;
  }

  // ── zapis ──────────────────────────────────────────────────────────────────
  // Plik na dysku tuż przed nadpisaniem (także zmieniony w międzyczasie w innym programie).
  async function beforeOverwrite(handle) {
    try {
      return await within((async () => {
        const f = await handle.getFile();
        return f.size && f.size <= limits.file ? { bytes: new Uint8Array(await f.arrayBuffer()), at: f.lastModified, name: f.name } : null;
      })());
    } catch (_) { return null; }
  }
  // saveAs: „Zapisz jako”, cel może być innym, już znanym dokumentem
  // open: treść pliku z hasłem przed zaszyfrowaniem, tylko do porównania w pamięci
  // doc: snapshot() z chwili zapisu na dysk — dokument mógł się od tego czasu zamknąć albo ustąpić innemu
  function saved(bytes, { name, handle = null, before = null, saveAs = false, open = null, doc: st = state }) {
    const at = Date.now();
    return enqueue(() => store(st, new Uint8Array(bytes), { name, handle, before, saveAs, open, at })).catch((e) => {
      log(`Poprzednie wersje: ${e?.message || e}`, "warn");
      tell(e?.name === "QuotaExceededError" ? "verFailFull" : e?.name === "BlockedError" ? "verFailBlocked" : "verFailStore");
    }).then(renderIfOpen);
  }
  function tell(key) {
    if (told.has(key)) return; // raz na sesję, nie przy każdym zapisie
    told.add(key);
    toast(t(key, { mb: limits.file / MB }), "warning");
  }
  async function store(st, bytes, { name, handle, before, saveAs, open, at }) {
    const base = saveAs || !before ? await readBase(st.base).catch(() => null) : null; // plik zniknął albo nie da się go odczytać
    const old = await readBase(before).catch(() => null);
    const fp = await fingerprint(bytes);
    const found = await findDoc(await allDocs(), { id: st.id, name, handle, fp: (saveAs ? base : old || base)?.fp });
    // „Zapisz jako” na inny znany dokument: poprzedni dokument z tej karty nie należy do jego historii
    const prev = old || (saveAs && found && found.id !== st.id ? null : base);
    const id = found?.id || newId();
    const tooBig = bytes.byteLength > limits.file;
    // Plik z hasłem ma po każdym zapisie inne bajty: to, że treść jest ta sama, widać tylko przed zaszyfrowaniem.
    // Ten odcisk zostaje w pamięci, na urządzenie nie trafia.
    const openFp = open ? await fingerprint(open).catch(() => null) : null;
    const was = openFp ? await readBase(st.base).catch(() => null) : null;
    const same = !!was && (await was.openFp) === openFp && (!prev || prev.fp === was.fp);
    st.id = id;
    st.base = tooBig ? null : { bytes, at, name, fp, openFp };
    const lost = await tx("readwrite", async (s, b) => {
      const docs = await docsIn(s);
      const gone = await goneIn(s);
      const doc = docs.find((d) => d.id === id) || { id, list: [], lastFp: "" };
      if (!docs.includes(doc)) docs.push(doc);
      const add = (v, kind) => {
        const key = newId();
        b.put(v.bytes, key);
        doc.list.push({ key, at: v.at, storedAt: at, size: v.bytes.byteLength, fp: v.fp, kind, name: v.name });
      };
      const last = doc.list[doc.list.length - 1];
      if (same && !tooBig && last?.fp === was.fp) { // ta sama treść w nowym szyfrowaniu: podmiana, żeby kopia dalej pasowała do pliku na dysku
        b.put(bytes, last.key);
        Object.assign(last, { fp, size: bytes.byteLength });
      }
      if (prev && !same && prev.fp !== fp && !gone.includes(prev.fp) && prev.bytes.byteLength <= limits.file && !doc.list.some((v) => v.fp === prev.fp)) add(prev, "before");
      if (!tooBig && doc.list[doc.list.length - 1]?.fp !== fp) add({ bytes, at, name, fp }, "save");
      Object.assign(doc, { name, lastFp: fp, handle: handle || doc.handle || null });
      while (doc.list.length > limits.perDoc) b.delete(doc.list.shift().key);
      const others = dropUntil(docs, b, (total) => total <= limits.total, doc);
      put(s, doc);
      others.forEach((d) => put(s, d));
      return others.length;
    });
    if (tooBig) tell("verFailBig");
    if (lost) toast(t("verOthersLost"), "info");
  }
  function put(s, d) {
    if (!d.list.length) { s.delete(d.id); return; }
    try { s.put(d); } catch (_) { s.put({ ...d, handle: null }); } // uchwytu nie da się zapisać
  }
  // Zwalnia miejsce, aż done(razem, zwolnione). Kolejność: starsze kopie dokumentu, który właśnie rośnie,
  // potem starsze kopie innych, na końcu ostatnie kopie innych; zawsze od najstarszej. Najnowsza kopia
  // rosnącego zostaje. Zwraca inne dokumenty, które coś straciły.
  /** @type {(docs: any[], b: IDBObjectStore, done: (total: number, freed: number) => boolean, growing?: any) => any[]} */
  function dropUntil(docs, b, done, growing = null) {
    const lost = new Set();
    const oldest = (min) => docs.filter((d) => d !== growing && d.list.length > min).sort((x, y) => x.list[0].storedAt - y.list[0].storedAt)[0];
    let total = docs.reduce((n, d) => n + d.list.reduce((m, v) => m + v.size, 0), 0);
    let freed = 0;
    while (!done(total, freed)) {
      const d = growing && growing.list.length > 1 ? growing : oldest(1) || oldest(0);
      if (!d) break;
      const v = d.list.shift();
      b.delete(v.key);
      total -= v.size;
      freed += v.size;
      if (d !== growing) lost.add(d);
    }
    return [...lost];
  }
  // Szkic niezapisanej pracy jest ważniejszy niż stare kopie (drafts.js, gdy brakuje miejsca)
  async function freeSpace(bytes) {
    const lost = await tx("readwrite", async (s, b) => {
      const out = dropUntil(await docsIn(s), b, (_, freed) => freed >= bytes);
      out.forEach((d) => put(s, d));
      return out.length;
    });
    if (lost) { toast(t("verFreedForDraft"), "info"); renderIfOpen(); }
    return lost > 0;
  }
  const newId = () => `${Date.now().toString(36)}${Math.random().toString(36).slice(2, 8)}`;

  // ── lista ──────────────────────────────────────────────────────────────────
  // docId = null: wszystkie kopie na urządzeniu
  /** @type {(docId: string | null, keys?: any[] | null) => Promise<any>} */
  function removeVersions(docId, keys = null) {
    return enqueue(() => tx("readwrite", async (s, b) => {
      const docs = (await docsIn(s)).filter((d) => !docId || d.id === docId);
      const gone = await goneIn(s);
      docs.forEach((d) => {
        const out = d.list.filter((v) => !keys || keys.includes(v.key));
        out.forEach((v) => { b.delete(v.key); gone.push(v.fp); });
        d.list = d.list.filter((v) => !out.includes(v));
        put(s, d);
      });
      s.put({ id: GONE, fps: gone.slice(-500) });
    }));
  }
  function putBack(doc, v, bytes) {
    return enqueue(() => tx("readwrite", async (s, b) => {
      const now = (await req(s.get(doc.id))) || { ...doc, list: [] };
      b.put(bytes, v.key);
      now.list = [...now.list, v].sort((x, y) => x.storedAt - y.storedAt || (x.kind === "before" ? -1 : 1));
      put(s, now);
      s.put({ id: GONE, fps: (await goneIn(s)).filter((fp) => fp !== v.fp) });
    }));
  }
  // Kopia jako plik z datą w nazwie: w karcie i w „Porównaj” widać, która to wersja
  async function versionFile(v) {
    const bytes = await tx("readonly", (_, b) => req(b.get(v.key)));
    if (!bytes) throw new Error("brak kopii");
    const d = new Date(v.at);
    const two = (n) => String(n).padStart(2, "0");
    const when = `${d.getFullYear()}-${two(d.getMonth() + 1)}-${two(d.getDate())} ${two(d.getHours())}.${two(d.getMinutes())}`;
    return new File([bytes], `${v.name.replace(/\.docx$/i, "")} (${t("verSuffix", { when })}).docx`, { type: DOCX_MIME });
  }
  async function openVersion(v) {
    const file = await versionFile(v);
    // skąd ta treść: w nowej karcie panel dalej pokazuje pozostałe wersje tego dokumentu
    if (!(await ingestFile(file, { silent: true, fresh: true, versions: { base: { file, at: v.at, name: v.name, fp: v.fp } } }))) return;
    if (typeof dwbBackstage !== "undefined") dwbBackstage?.close({ refocus: false });
    toast(t("verOpened", { when: dwbComfort.whenText(v.at, true) }), "success");
  }
  async function compareVersion(doc, v) {
    const file = await versionFile(v);
    // otwarta i niezmieniona starsza kopia: nowsza jest ta z listy
    const open = hasUnsavedChanges ? null : dwbPass.lock() ? state.base?.fp : await fingerprint(originalFileBytes);
    const at = doc.list.findIndex((x) => x.fp === open);
    await ensureLazyFeature("compare");
    dwbShortcuts.openToolPanel("panel-compare");
    await compareWithFile(file, at >= 0 && at < doc.list.indexOf(v) ? "reference" : "current");
  }
  async function removeOne(doc, v, btn) {
    if (!hostEl) return;
    const bytes = await tx("readonly", (_, b) => req(b.get(v.key)));
    const at = [...hostEl.querySelectorAll(".recent-del")].indexOf(btn);
    await removeVersions(doc.id, [v.key]);
    await render();
    const left = /** @type {NodeListOf<HTMLElement>} */ (hostEl.querySelectorAll(".recent-del"));
    focusOr(left[Math.min(at, left.length - 1)]);
    toast(t("verRemoved", { when: dwbComfort.whenText(v.at, true) }), "success", bytes && {
      action: t("undoAction"),
      onAction: () => putBack(doc, v, bytes).catch(() => toast(t("verActionFailed"), "error")).then(render),
    });
  }
  // Przycisk zniknął razem z wierszem: fokus zostaje w panelu, nie ucieka na początek strony
  function focusOr(target) {
    if (!hostEl) return;
    hostEl.tabIndex = -1;
    (target || hostEl).focus({ preventScroll: true });
  }
  async function removeAll(doc) {
    const recent = await dwbComfort.hasRecent([doc.name, ...doc.list.map((v) => v.name)]);
    if (!(await appConfirm(`${t("verRemoveAllAsk", { name: doc.name, n: doc.list.length })}${recent ? ` ${t("verRemoveAllRecent")}` : ""}`, { title: t("verRemoveAllTitle"), ok: t("verRemoveAll"), danger: true }))) return;
    await removeVersions(doc.id);
    await render();
    focusOr();
  }
  async function removeEverything() {
    if (!(await appConfirm(t("verRemoveDeviceAsk"), { title: t("verRemoveDeviceTitle"), ok: t("verRemoveDevice"), danger: true }))) return;
    await removeVersions(null);
    await render();
    focusOr();
  }

  function el(tag, className, text) {
    const n = document.createElement(tag);
    if (className) n.className = className;
    if (text) n.textContent = text;
    return n;
  }
  function button(className, text, label, fn) {
    const b = /** @type {HTMLButtonElement} */ (el("button", className, text));
    b.type = "button";
    if (label) b.setAttribute("aria-label", label);
    b.addEventListener("click", async () => {
      b.disabled = true;
      try { await fn(b); } catch (e) { log(String(e?.message || e), "error"); toast(t("verActionFailed"), "error", { details: e?.message }); }
      b.disabled = false;
    });
    return b;
  }
  const sizeOf = (d) => formatFileSize(d.list.reduce((n, v) => n + v.size, 0));
  // Dokument z listy bez otwartego pliku: zwinięty, żeby kilkanaście dokumentów mieściło się na ekranie
  function docFold(doc) {
    const box = /** @type {HTMLDetailsElement} */ (el("details", "ver-doc"));
    box.dataset.doc = doc.id;
    box.open = !!hostEl?.querySelector(`.ver-doc[data-doc="${doc.id}"][open]`); // po usunięciu kopii zostaje rozwinięty
    const head = el("summary");
    const name = el("span", "ver-name", doc.name);
    name.dir = "auto";
    head.append(name, el("span", "ver-meta", `${t("verCount", { n: doc.list.length })} · ${sizeOf(doc)}`));
    box.append(head, ...docList(doc, false));
    return box;
  }
  function docList(doc, canCompare = true) {
    const ul = el("ul", "ver-list");
    [...doc.list].reverse().forEach((v, i) => {
      const li = el("li", "ver-item");
      const when = dwbComfort.whenText(v.at, true);
      const body = el("div", "ver-when");
      const time = el("strong", "", when);
      time.title = new Date(v.at).toLocaleString(I18N[currentLang]?.locale || "pl-PL");
      const tag = v.kind === "before" ? t("verTagBefore") : i === 0 ? t("verTagLast") : "";
      body.append(time, el("span", "ver-meta", [formatFileSize(v.size), v.name !== doc.name ? t("verTagFrom", { name: v.name }) : "", tag].filter(Boolean).join(" · ")));
      const del = button("recent-del", "", t("verRemoveAria", { when }), (btn) => removeOne(doc, v, btn));
      del.innerHTML = dwbComfort.svgX;
      const acts = el("div", "ver-acts");
      acts.append(button("btn", t("verOpen"), t("verOpenAria", { when }), () => openVersion(v)));
      if (canCompare) acts.append(button("btn", t("verCompare"), t("verCompareAria", { when }), () => compareVersion(doc, v)));
      acts.append(del);
      li.append(body, acts);
      ul.append(li);
    });
    return [ul, button("btn ver-all", t("verRemoveAll"), t("verRemoveAllAria", { name: doc.name }), () => removeAll(doc))];
  }
  let job = 0;
  async function render() {
    if (!hostEl) return;
    const my = ++job;
    const out = [];
    try {
      await queue;
      const docs = await allDocs();
      if (!originalFileBytes || currentFileType !== "docx") {
        out.push(el("p", "ver-empty", t(docs.length ? "verNoDoc" : "verNone")));
        docs.sort((a, b) => b.list[b.list.length - 1].storedAt - a.list[a.list.length - 1].storedAt).forEach((d) => out.push(docFold(d)));
        if (docs.length) out.push(button("btn ver-all", t("verRemoveDevice"), "", removeEverything));
      } else {
        const st = state;
        const base = await readBase(st.base).catch(() => null);
        const mine = await findDoc(docs, { id: st.id, name: currentFileName, handle: fileHandle, fp: base?.fp });
        const similar = docs.filter((d) => d !== mine && d.list.length && (d.name === currentFileName || (base && d.list.some((v) => v.fp === base.fp))));
        if (mine?.list.length) out.push(...docList(mine));
        else out.push(el("p", "ver-empty", t("verEmpty")));
        if (similar.length) {
          out.push(el("h4", "ver-similar", t("verSimilar")), el("p", "hint", t("verSimilarHint")));
          similar.forEach((d) => {
            const name = el("p", "ver-name", d.name);
            name.dir = "auto";
            out.push(name, ...docList(d));
          });
        }
        if (docs.some((d) => d !== mine && !similar.includes(d))) out.push(el("p", "hint", t("verOthersHint")));
      }
    } catch (e) {
      log(String(e?.message || e), "warn");
      out.push(el("p", "ver-empty", t(e?.name === "BlockedError" ? "storeBlocked" : "verNoStore")));
    }
    if (my === job) hostEl.replaceChildren(...out);
  }
  function renderIfOpen() { if (hostEl?.offsetParent) render(); }

  document.addEventListener("dwb:doc-loaded", (e) => {
    const { file, options = {}, ok } = /** @type {CustomEvent} */ (e).detail || {};
    if (!ok || !file || detectFileType(file.name, file.type) !== "docx") return;
    // karta z tła i szkic mają treść z niezapisanymi zmianami: to nie jest wersja z dysku
    state = options.versions || (options.fresh ? {} : { base: { file, at: file.lastModified, name: file.name, openFp: dwbPass.lock() ? fingerprint(originalFileBytes).catch(() => null) : null } });
    identify(state, file.name).catch(() => {});
    renderIfOpen();
  });
  // Który to dokument, wiadomo już po otwarciu: szkic zabiera ten numer ze sobą, więc po „Przywróć”
  // na iPhonie (bez uchwytu pliku) zapis trafia do tej samej historii.
  async function identify(st, name) {
    const handle = fileHandle;
    if (st.base?.openFp) await readBase(st.base); // odcisk pliku z dysku, zanim zapis go nadpisze
    const docs = st.id ? [] : await allDocs();
    if (!docs.some((d) => d.name === name)) return;
    const base = await readBase(st.base);
    const found = await findDoc(docs, { id: null, name, handle, fp: base?.fp });
    if (found && !st.id) st.id = found.id;
  }
  document.addEventListener("dwb:store-ready", renderIfOpen);
  document.addEventListener("dwb:doc-replaced", () => { state = {}; }); // zapis w trakcie wczytywania nie dopisuje się do poprzedniego
  document.addEventListener("dwb:doc-cleared", renderIfOpen);
  document.addEventListener("dwb:lang", renderIfOpen);
  document.getElementById("panel-versions")?.addEventListener("toggle", renderIfOpen);

  return { saved, within, beforeOverwrite, freeSpace, render, snapshot: () => state, limits, _idle: () => queue };
})();
