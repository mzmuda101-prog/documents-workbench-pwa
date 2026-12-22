// @ts-check
// doc-versions.js — „Poprzednie wersje” (Plik > Informacje): każdy „Zapisz” / „Zapisz jako” zostawia
// w tej przeglądarce kopię pliku; pierwszy zapis dokłada też plik sprzed zapisu.
//
// Magazyn: ta sama baza co „Ostatnio otwierane” (doc-comfort.js), dwa składy:
//   versions      { id, name, handle, lastFp, list: [{ key, at, storedAt, size, fp, kind, name }] } — bez treści
//   version-bytes key → bajty (czytane dopiero przy Otwórz / Porównaj)
// Ten sam dokument to: ten sam plik na dysku (uchwyt), a bez uchwytu (Safari, iPhone) ta sama nazwa
// ORAZ treść taka jak przy ostatnim zapisie. Sama nazwa nie wystarcza: takie kopie stoją osobno,
// w „Podobne dokumenty”, żeby dwie różne „umowa.docx” nie zlały się w jedną historię.
// Zapis kopii idzie po właściwym „Zapisz” i nigdy go nie zatrzymuje (błąd = krótki dymek).

const dwbVersions = (() => {
  const MB = 1024 * 1024;
  const limits = { perDoc: 20, total: 100 * MB, file: 25 * MB };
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
  const allDocs = () => tx("readonly", (s) => req(s.getAll()));

  // Odcisk treści: części pliku z sumami CRC. Bez dat w zipie, więc ten sam dokument zbudowany drugi raz ma ten sam odcisk.
  async function fingerprint(bytes) {
    const zip = await window.JSZip.loadAsync(bytes);
    return Object.values(zip.files).filter((f) => !f.dir).map((f) => `${f.name}:${f._data?.crc32}:${f._data?.uncompressedSize}`).sort().join("|");
  }
  async function readBase(base) {
    if (!base) return null;
    if (!base.bytes && base.file) base.bytes = new Uint8Array(await base.file.arrayBuffer());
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
      const f = await handle.getFile();
      return f.size && f.size <= limits.file ? { bytes: new Uint8Array(await f.arrayBuffer()), at: f.lastModified, name: f.name } : null;
    } catch (_) { return null; }
  }
  function saved(bytes, { name, handle = null, before = null }) {
    const st = state; // zapis dotyczy tej karty, nawet gdy zaraz ktoś przełączy na inną
    const at = Date.now();
    queue = queue.then(() => store(st, new Uint8Array(bytes), { name, handle, before, at })).catch((e) => {
      log(`Poprzednie wersje: ${e?.message || e}`, "warn");
      tell(e?.name === "QuotaExceededError" ? "verFailFull" : "verFailStore");
    }).then(renderIfOpen);
    return queue;
  }
  function tell(key) {
    if (told.has(key)) return; // raz na sesję, nie przy każdym zapisie
    told.add(key);
    toast(t(key, { mb: limits.file / MB }), "warning");
  }
  async function store(st, bytes, { name, handle, before, at }) {
    const prev = await readBase(before || st.base).catch(() => null); // plik zniknął albo nie da się go odczytać
    const fp = await fingerprint(bytes);
    const found = await findDoc(await allDocs(), { id: st.id, name, handle, fp: prev?.fp });
    const id = found?.id || newId();
    const tooBig = bytes.byteLength > limits.file;
    st.id = id;
    st.base = tooBig ? null : { bytes, at, name, fp };
    await tx("readwrite", async (s, b) => {
      const docs = await req(s.getAll());
      const doc = docs.find((d) => d.id === id) || { id, list: [], lastFp: "" };
      if (!docs.includes(doc)) docs.push(doc);
      const add = (v, kind) => {
        const key = newId();
        b.put(v.bytes, key);
        doc.list.push({ key, at: v.at, storedAt: at, size: v.bytes.byteLength, fp: v.fp, kind, name: v.name });
      };
      if (prev && prev.fp !== fp && prev.fp !== doc.lastFp && prev.bytes.byteLength <= limits.file && !doc.list.some((v) => v.fp === prev.fp)) add(prev, "before");
      if (!tooBig && doc.list[doc.list.length - 1]?.fp !== fp) add({ bytes, at, name, fp }, "save");
      Object.assign(doc, { name, lastFp: fp, handle: handle || doc.handle || null });
      const touched = trim(docs, b).add(doc);
      touched.forEach((d) => {
        if (!d.list.length && d !== doc) { s.delete(d.id); return; }
        try { s.put(d); } catch (_) { s.put({ ...d, handle: null }); } // uchwytu nie da się zapisać
      });
    });
    if (tooBig) tell("verFailBig");
  }
  // Ponad limit: najstarsze kopie wypadają pierwsze, najnowsza zostaje. Zwraca zmienione dokumenty.
  function trim(docs, b) {
    const touched = new Set();
    const drop = (d) => { b.delete(d.list.shift().key); touched.add(d); };
    docs.forEach((d) => { while (d.list.length > limits.perDoc) drop(d); });
    let total = docs.reduce((n, d) => n + d.list.reduce((m, v) => m + v.size, 0), 0);
    while (total > limits.total) {
      const withList = docs.filter((d) => d.list.length);
      if (withList.reduce((n, d) => n + d.list.length, 0) < 2) break;
      const oldest = withList.reduce((a, d) => (d.list[0].storedAt < a.list[0].storedAt ? d : a));
      total -= oldest.list[0].size;
      drop(oldest);
    }
    return touched;
  }
  const newId = () => `${Date.now().toString(36)}${Math.random().toString(36).slice(2, 8)}`;

  // ── lista ──────────────────────────────────────────────────────────────────
  async function removeVersions(docId, keys) {
    await tx("readwrite", async (s, b) => {
      const doc = await req(s.get(docId));
      if (!doc) return;
      keys.forEach((k) => b.delete(k));
      doc.list = doc.list.filter((v) => !keys.includes(v.key));
      if (doc.list.length) s.put(doc); else s.delete(docId);
    });
  }
  async function putBack(doc, v, bytes) {
    await tx("readwrite", async (s, b) => {
      const now = (await req(s.get(doc.id))) || { ...doc, list: [] };
      b.put(bytes, v.key);
      now.list = [...now.list, v].sort((x, y) => x.storedAt - y.storedAt || (x.kind === "before" ? -1 : 1));
      s.put(now);
    });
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
    if (!(await ingestFile(await versionFile(v), { silent: true, fresh: true }))) return;
    if (typeof dwbBackstage !== "undefined") dwbBackstage?.close({ refocus: false });
    toast(t("verOpened", { when: dwbComfort.whenText(v.at, true) }), "success");
  }
  async function compareVersion(v) {
    const file = await versionFile(v);
    await ensureLazyFeature("compare");
    dwbShortcuts.openToolPanel("panel-compare");
    await compareWithFile(file);
  }
  async function removeOne(doc, v) {
    const bytes = await tx("readonly", (_, b) => req(b.get(v.key)));
    await removeVersions(doc.id, [v.key]);
    render();
    toast(t("verRemoved", { when: dwbComfort.whenText(v.at, true) }), "success", bytes && {
      action: t("undoAction"),
      onAction: () => putBack(doc, v, bytes).catch(() => toast(t("verActionFailed"), "error")).then(render),
    });
  }
  async function removeAll(doc) {
    if (!(await appConfirm(t("verRemoveAllAsk", { name: doc.name, n: doc.list.length }), { title: t("verRemoveAllTitle"), ok: t("verRemoveAll"), danger: true }))) return;
    await removeVersions(doc.id, doc.list.map((v) => v.key));
    render();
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
      try { await fn(); } catch (e) { log(String(e?.message || e), "error"); toast(t("verActionFailed"), "error"); }
      b.disabled = false;
    });
    return b;
  }
  function docList(doc) {
    const ul = el("ul", "ver-list");
    [...doc.list].reverse().forEach((v, i) => {
      const li = el("li", "ver-item");
      const when = dwbComfort.whenText(v.at, true);
      const body = el("div", "ver-when");
      const time = el("strong", "", when);
      time.title = new Date(v.at).toLocaleString(I18N[currentLang]?.locale || "pl-PL");
      const tag = v.kind === "before" ? t("verTagBefore") : i === 0 ? t("verTagLast") : "";
      body.append(time, el("span", "ver-meta", [formatFileSize(v.size), tag].filter(Boolean).join(" · ")));
      const del = button("recent-del", "", t("verRemoveAria", { when }), () => removeOne(doc, v));
      del.innerHTML = dwbComfort.svgX;
      const acts = el("div", "ver-acts");
      acts.append(button("btn", t("verOpen"), t("verOpenAria", { when }), () => openVersion(v)), button("btn", t("verCompare"), t("verCompareAria", { when }), () => compareVersion(v)), del);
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
    if (!originalFileBytes || currentFileType !== "docx") out.push(el("p", "hint", t("verNoDoc")));
    else {
      const st = state;
      try {
        await queue;
        const docs = await allDocs();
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
      } catch (e) {
        log(String(e?.message || e), "warn");
        out.push(el("p", "ver-empty", t("verNoStore")));
      }
    }
    if (my === job) hostEl.replaceChildren(...out);
  }
  function renderIfOpen() { if (hostEl?.offsetParent) render(); }

  document.addEventListener("dwb:doc-loaded", (e) => {
    const { file, options = {}, ok } = /** @type {CustomEvent} */ (e).detail || {};
    if (!ok || !file || detectFileType(file.name, file.type) !== "docx") return;
    // karta z tła i szkic mają treść z niezapisanymi zmianami: to nie jest wersja z dysku
    state = options.versions || (options.fresh ? {} : { base: { file, at: file.lastModified, name: file.name } });
    renderIfOpen();
  });
  document.addEventListener("dwb:doc-cleared", () => { state = {}; renderIfOpen(); });
  document.addEventListener("dwb:lang", renderIfOpen);
  document.getElementById("panel-versions")?.addEventListener("toggle", renderIfOpen);

  return { saved, beforeOverwrite, render, snapshot: () => state, limits, _idle: () => queue };
})();
