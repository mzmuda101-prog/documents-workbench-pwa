// @ts-check
// wasm-core.js — ładowanie i cienkie wywołania modułu Rust/WebAssembly (lib/dwb-wasm/dwb-core.wasm).
// Przyspiesza: przygotowanie obrazu pod OCR, skaner zdjęć i liniowy diff Myersa.
// Gdy WASM niedostępny albo jeszcze się wczytuje — wszystkie wywołujące mają cichy fallback na JS.
(function () {
  "use strict";

  const WASM_PATH = "lib/dwb-wasm/dwb-core.wasm";
  const WORKER_PATH = "app/wasm-worker.js";
  const ALREADY_COMPRESSED_RE = /\.(?:jpe?g|png|gif|webp|mp4|webm|woff2|zip|gz|br)$/i;
  const utf8Enc = new TextEncoder();
  const utf8Dec = new TextDecoder();
  let inst = null;
  let loadPromise = null;
  let _hasDeflateRaw = null;
  /** @type {Worker | null} */
  let worker = null;
  let workerReady = false;
  let workerFailed = false;
  /** @type {Promise<Worker | null> | null} */
  let workerPromise = null;
  let workerSeq = 1;
  /** @type {Map<number, { resolve: (v: any) => void, reject: (e: any) => void }>} */
  const workerPending = new Map();

  function assetVersion() {
    return typeof lazyAssetVersion === "function" ? lazyAssetVersion() : (typeof APP_BUILD_VERSION === "string" ? APP_BUILD_VERSION : "1");
  }

  function wasmUrl() {
    return new URL(`${WASM_PATH}?v=${encodeURIComponent(assetVersion())}`, document.baseURI).href;
  }

  function workerUrl() {
    return new URL(`${WORKER_PATH}?v=${encodeURIComponent(assetVersion())}`, document.baseURI).href;
  }

  function hasDeflateRaw() {
    if (_hasDeflateRaw !== null) return _hasDeflateRaw;
    try {
      new CompressionStream("deflate-raw");
      new DecompressionStream("deflate-raw");
      _hasDeflateRaw = true;
    } catch (_) {
      _hasDeflateRaw = false;
    }
    return _hasDeflateRaw;
  }

  async function deflateRaw(bytes) {
    const cs = new CompressionStream("deflate-raw");
    const w = cs.writable.getWriter();
    w.write(bytes);
    w.close();
    return new Uint8Array(await new Response(cs.readable).arrayBuffer());
  }

  async function inflateRaw(bytes) {
    const ds = new DecompressionStream("deflate-raw");
    const w = ds.writable.getWriter();
    w.write(bytes);
    w.close();
    return new Uint8Array(await new Response(ds.readable).arrayBuffer());
  }

  // Uniwersalny szybki zapis dla JSZip: media już skompresowane (JPG/PNG/WOFF2…) jako STORE,
  // XML/rels/odttf jako DEFLATE level 6 — 6-7x szybciej na plikach ze zdjęciami i bez wzrostu rozmiaru.
  function generateDocxZip(zip) {
    for (const [name, entry] of Object.entries(zip.files)) {
      if (entry.dir) continue;
      entry.options = {
        ...entry.options,
        compression: ALREADY_COMPRESSED_RE.test(name) ? "STORE" : "DEFLATE",
        compressionOptions: { level: 6 },
      };
    }
    return zip.generateAsync({ type: "uint8array" });
  }

  async function instantiateUrl(url) {
    const res = await fetch(url);
    if (!res.ok) throw new Error(`wasm fetch ${res.status}: ${url}`);
    // instantiateStreaming wymaga MIME application/wasm; fallback na arrayBuffer działa zawsze (np. lokalny Python/SW)
    if (typeof WebAssembly.instantiateStreaming === "function") {
      try {
        const ct = res.headers.get("content-type") || "";
        if (ct.includes("application/wasm")) {
          const { instance } = await WebAssembly.instantiateStreaming(res.clone());
          return instance.exports;
        }
      } catch (_) { /* fallback niżej */ }
    }
    const buf = await res.arrayBuffer();
    const { instance } = await WebAssembly.instantiate(buf);
    return instance.exports;
  }

  async function ready() {
    if (window.__dwbWasmMode === "off") return null;
    if (inst) return inst;
    if (loadPromise) return loadPromise;
    loadPromise = dwbVersions.within(instantiateUrl(wasmUrl()), OPEN_LIMITS.libs).then((exp) => {
      inst = exp;
      return exp;
    }).catch((err) => {
      loadPromise = null;
      if (typeof console !== "undefined" && console.warn) console.warn("DwbWasm:", err?.message || err);
      return null;
    });
    return loadPromise;
  }

  function failWorker(reason) {
    workerFailed = true;
    workerReady = false;
    workerPromise = null;
    if (worker) {
      try { worker.terminate(); } catch (_) { /* ignoruj */ }
      worker = null;
    }
    for (const p of workerPending.values()) p.reject(reason);
    workerPending.clear();
  }

  /** @param {Worker} wkr @param {any} payload @param {Transferable[]} [transfer] */
  function callWorker(wkr, payload, transfer = []) {
    return new Promise((resolve, reject) => {
      const id = workerSeq++;
      workerPending.set(id, { resolve, reject });
      try {
        wkr.postMessage({ ...payload, id, wasmUrl: wasmUrl() }, transfer);
      } catch (err) {
        workerPending.delete(id);
        reject(err);
      }
    });
  }

  async function ensureWorker() {
    if (window.__dwbWasmMode === "off" || window.__dwbWasmWorker === "off") return null;
    if (workerFailed || typeof Worker !== "function") return null;
    if (worker && workerReady) return worker;
    if (workerPromise) return workerPromise;
    workerPromise = (async () => {
      try {
        const wkr = new Worker(workerUrl(), { name: "dwb-wasm" });
        wkr.onmessage = (e) => {
          const msg = e.data;
          if (!msg || typeof msg.id !== "number") return;
          const entry = workerPending.get(msg.id);
          if (!entry) return;
          workerPending.delete(msg.id);
          entry.resolve(msg);
        };
        wkr.onerror = (err) => failWorker(err);
        wkr.onmessageerror = (err) => failWorker(err);
        worker = wkr;
        const res = await callWorker(wkr, { cmd: "ping" });
        if (!res?.ok) throw new Error(res?.error || "wasm worker init failed");
        workerReady = true;
        return wkr;
      } catch (err) {
        failWorker(err);
        return null;
      }
    })();
    return workerPromise;
  }

  // aplikacja zeszła w tło (session-resume.js): następne zdjęcie albo OCR uruchomi go od nowa
  document.addEventListener("dwb:release-idle", () => {
    if (!worker || !workerReady || workerPending.size) return;
    worker.terminate();
    worker = null;
    workerReady = false;
    workerPromise = null;
  });

  async function readyWorker() {
    if (window.__dwbWasmMode === "off") return false;
    const wkr = await ensureWorker();
    if (wkr) return true;
    return !!(await ready());
  }

  /** @param {Uint8Array | Uint8ClampedArray} view */
  function toOwnedBuffer(view) {
    if (view.byteOffset === 0 && view.byteLength === view.buffer.byteLength) return view.buffer;
    return view.slice().buffer;
  }

  function preload() {
    void ready();
  }

  function getExports() {
    if (window.__dwbWasmMode === "off") return null;
    return inst;
  }

  function unpackSegs(mem, pSegs, count) {
    const rawSegs = new Int32Array(mem, pSegs, count * 6);
    const segs = [];
    const shortH = [];
    for (let i = 0; i < count; i++) {
      const o = i * 6;
      const item = { horiz: rawSegs[o + 1] !== 0, x0: rawSegs[o + 2], x1: rawSegs[o + 3], y0: rawSegs[o + 4], y1: rawSegs[o + 5] };
      if (rawSegs[o] === 0) segs.push(item);
      else shortH.push(item);
    }
    return { segs, shortH };
  }

  // ── OCR: orientacja (grayOf + inkPoints + findAngle + upsideDown + typicalLineHeight) ──
  function ocrDetectOrientation(rgba, w, h, straighten) {
    const ex = getExports();
    if (!ex) return null;
    const nBytes = w * h * 4;
    const pIn = ex.dwb_alloc(nBytes);
    const pOut = ex.dwb_alloc(10 * 4);
    if (!pIn || !pOut) {
      if (pIn) ex.dwb_dealloc(pIn, nBytes);
      if (pOut) ex.dwb_dealloc(pOut, 40);
      return null;
    }
    try {
      new Uint8Array(ex.memory.buffer, pIn, nBytes).set(rgba);
      const ok = ex.ocr_detect_orientation(pIn, w, h, straighten ? 1 : 0, pOut);
      if (!ok) return null;
      const out = new Float32Array(ex.memory.buffer, pOut, 10);
      return {
        paper: [Math.round(out[0]), Math.round(out[1]), Math.round(out[2])],
        deg: out[3],
        letterH: out[4],
        typLineH: out[5],
        nPts: Math.round(out[6]),
        base0: out[7],
        bestSc: out[8],
        s90: out[9],
      };
    } finally {
      ex.dwb_dealloc(pIn, nBytes);
      ex.dwb_dealloc(pOut, 40);
    }
  }

  // ── OCR: obrót dwuliniowy pełnej kanwy ──
  function ocrRotateRgba(srcRgba, dstRgba, w, h, deg, paper) {
    const ex = getExports();
    if (!ex) return false;
    const nBytes = w * h * 4;
    const pSrc = ex.dwb_alloc(nBytes);
    const pDst = ex.dwb_alloc(nBytes);
    if (!pSrc || !pDst) {
      if (pSrc) ex.dwb_dealloc(pSrc, nBytes);
      if (pDst) ex.dwb_dealloc(pDst, nBytes);
      return false;
    }
    try {
      new Uint8Array(ex.memory.buffer, pSrc, nBytes).set(srcRgba);
      ex.ocr_rotate_rgba(pSrc, pDst, w, h, deg, paper[0] | 0, paper[1] | 0, paper[2] | 0);
      dstRgba.set(new Uint8Array(ex.memory.buffer, pDst, nBytes));
      return true;
    } finally {
      ex.dwb_dealloc(pSrc, nBytes);
      ex.dwb_dealloc(pDst, nBytes);
    }
  }

  // ── OCR: normalizacja + unsharp + wykrywanie/wymazywanie linii (in-place na rgba) ──
  function ocrProcessInput(rgba, w, h, textPx, sharp, doLines) {
    const ex = getExports();
    if (!ex) return null;
    const nPix = w * h;
    const nBytes = nPix * 4;
    const maxSegs = 4096;
    const segBytes = maxSegs * 6 * 4;
    const pRgba = ex.dwb_alloc(nBytes);
    const pGray = ex.dwb_alloc(nPix);
    const pSegs = ex.dwb_alloc(segBytes);
    if (!pRgba || !pGray || !pSegs) {
      if (pRgba) ex.dwb_dealloc(pRgba, nBytes);
      if (pGray) ex.dwb_dealloc(pGray, nPix);
      if (pSegs) ex.dwb_dealloc(pSegs, segBytes);
      return null;
    }
    try {
      new Uint8Array(ex.memory.buffer, pRgba, nBytes).set(rgba);
      const count = ex.ocr_process_input(pRgba, w, h, textPx, sharp, doLines ? 1 : 0, pGray, pSegs, maxSegs);
      rgba.set(new Uint8Array(ex.memory.buffer, pRgba, nBytes));
      const gray = new Uint8Array(nPix);
      gray.set(new Uint8Array(ex.memory.buffer, pGray, nPix));
      const { segs, shortH } = unpackSegs(ex.memory.buffer, pSegs, count);
      return { gray, segs, shortH };
    } finally {
      ex.dwb_dealloc(pRgba, nBytes);
      ex.dwb_dealloc(pGray, nPix);
      ex.dwb_dealloc(pSegs, segBytes);
    }
  }

  // ── OCR: złączony obrót + przetworzenie wejścia OCR (bez pośredniego getImageData 24 MB) ──
  function ocrRotateAndProcessInput(srcRgba, uprightDst, ocrDst, w, h, deg, paper, textPx, sharp, doLines) {
    const ex = getExports();
    if (!ex) return null;
    const nPix = w * h;
    const nBytes = nPix * 4;
    const maxSegs = 4096;
    const segBytes = maxSegs * 6 * 4;
    const pSrc = ex.dwb_alloc(nBytes);
    const pUp = ex.dwb_alloc(nBytes);
    const pOcr = ex.dwb_alloc(nBytes);
    const pGray = ex.dwb_alloc(nPix);
    const pSegs = ex.dwb_alloc(segBytes);
    if (!pSrc || !pUp || !pOcr || !pGray || !pSegs) {
      if (pSrc) ex.dwb_dealloc(pSrc, nBytes);
      if (pUp) ex.dwb_dealloc(pUp, nBytes);
      if (pOcr) ex.dwb_dealloc(pOcr, nBytes);
      if (pGray) ex.dwb_dealloc(pGray, nPix);
      if (pSegs) ex.dwb_dealloc(pSegs, segBytes);
      return null;
    }
    try {
      new Uint8Array(ex.memory.buffer, pSrc, nBytes).set(srcRgba);
      const count = ex.ocr_rotate_and_process_input(pSrc, pUp, pOcr, w, h, deg, paper[0] | 0, paper[1] | 0, paper[2] | 0, textPx, sharp, doLines ? 1 : 0, pGray, pSegs, maxSegs);
      uprightDst.set(new Uint8Array(ex.memory.buffer, pUp, nBytes));
      ocrDst.set(new Uint8Array(ex.memory.buffer, pOcr, nBytes));
      const gray = new Uint8Array(nPix);
      gray.set(new Uint8Array(ex.memory.buffer, pGray, nPix));
      const { segs, shortH } = unpackSegs(ex.memory.buffer, pSegs, count);
      return { gray, segs, shortH };
    } finally {
      ex.dwb_dealloc(pSrc, nBytes);
      ex.dwb_dealloc(pUp, nBytes);
      ex.dwb_dealloc(pOcr, nBytes);
      ex.dwb_dealloc(pGray, nPix);
      ex.dwb_dealloc(pSegs, segBytes);
    }
  }

  // ── Skaner zdjęć: wykrycie 4 narożników kartki ──
  function photoFindPage(rgba, w, h) {
    const ex = getExports();
    if (!ex) return undefined;
    const nBytes = w * h * 4;
    const pIn = ex.dwb_alloc(nBytes);
    const pOut = ex.dwb_alloc(8 * 4);
    if (!pIn || !pOut) {
      if (pIn) ex.dwb_dealloc(pIn, nBytes);
      if (pOut) ex.dwb_dealloc(pOut, 32);
      return undefined;
    }
    try {
      new Uint8Array(ex.memory.buffer, pIn, nBytes).set(rgba);
      const found = ex.photo_find_page(pIn, w, h, pOut);
      if (!found) return null;
      const q = new Float32Array(ex.memory.buffer, pOut, 8);
      return [[q[0], q[1]], [q[2], q[3]], [q[4], q[5]], [q[6], q[7]]];
    } finally {
      ex.dwb_dealloc(pIn, nBytes);
      ex.dwb_dealloc(pOut, 32);
    }
  }

  // ── Skaner zdjęć: prostowanie perspektywy (opcjonalnie od razu z wybieleniem) ──
  function photoWarpRgba(srcRgba, sw, sh, dstRgba, dw, dh, h8, alsoWhiten = false) {
    const ex = getExports();
    if (!ex) return false;
    const srcBytes = sw * sh * 4;
    const dstBytes = dw * dh * 4;
    const pSrc = ex.dwb_alloc(srcBytes);
    const pDst = ex.dwb_alloc(dstBytes);
    const pH8 = ex.dwb_alloc(8 * 8);
    if (!pSrc || !pDst || !pH8) {
      if (pSrc) ex.dwb_dealloc(pSrc, srcBytes);
      if (pDst) ex.dwb_dealloc(pDst, dstBytes);
      if (pH8) ex.dwb_dealloc(pH8, 64);
      return false;
    }
    try {
      new Uint8Array(ex.memory.buffer, pSrc, srcBytes).set(srcRgba);
      new Float64Array(ex.memory.buffer, pH8, 8).set(h8);
      if (alsoWhiten) ex.photo_warp_and_whiten_rgba(pSrc, sw, sh, pDst, dw, dh, pH8);
      else ex.photo_warp_rgba(pSrc, sw, sh, pDst, dw, dh, pH8);
      dstRgba.set(new Uint8Array(ex.memory.buffer, pDst, dstBytes));
      return true;
    } finally {
      ex.dwb_dealloc(pSrc, srcBytes);
      ex.dwb_dealloc(pDst, dstBytes);
      ex.dwb_dealloc(pH8, 64);
    }
  }

  // ── Skaner zdjęć: morfologiczne wybielanie tła in-place ──
  function photoWhitenRgba(rgba, w, h) {
    const ex = getExports();
    if (!ex) return false;
    const nBytes = w * h * 4;
    const pBuf = ex.dwb_alloc(nBytes);
    if (!pBuf) return false;
    try {
      new Uint8Array(ex.memory.buffer, pBuf, nBytes).set(rgba);
      ex.photo_whiten_rgba(pBuf, w, h);
      rgba.set(new Uint8Array(ex.memory.buffer, pBuf, nBytes));
      return true;
    } finally {
      ex.dwb_dealloc(pBuf, nBytes);
    }
  }

  // ── Liniowy diff Myersa na tablicach stringów (zwraca Uint8Array: 0=same, 1=del, 2=ins) ──
  function diffStrings(aKeys, bKeys) {
    const ex = getExports();
    if (!ex) return null;
    const aLen = aKeys.length;
    const bLen = bKeys.length;
    if (aLen === 0 && bLen === 0) return new Uint8Array(0);
    const map = new Map();
    let nextId = 1;
    const aBytes = aLen * 4;
    const bBytes = bLen * 4;
    const outCap = aLen + bLen;
    const pA = aBytes ? ex.dwb_alloc(aBytes) : 0;
    const pB = bBytes ? ex.dwb_alloc(bBytes) : 0;
    const pOut = ex.dwb_alloc(outCap);
    if ((aBytes && !pA) || (bBytes && !pB) || !pOut) {
      if (pA) ex.dwb_dealloc(pA, aBytes);
      if (pB) ex.dwb_dealloc(pB, bBytes);
      if (pOut) ex.dwb_dealloc(pOut, outCap);
      return null;
    }
    try {
      if (aLen) {
        const aView = new Uint32Array(ex.memory.buffer, pA, aLen);
        for (let i = 0; i < aLen; i++) {
          const s = aKeys[i];
          let id = map.get(s);
          if (id === undefined) { id = nextId++; map.set(s, id); }
          aView[i] = id;
        }
      }
      if (bLen) {
        const bView = new Uint32Array(ex.memory.buffer, pB, bLen);
        for (let i = 0; i < bLen; i++) {
          const s = bKeys[i];
          let id = map.get(s);
          if (id === undefined) { id = nextId++; map.set(s, id); }
          bView[i] = id;
        }
      }
      const nOps = ex.diff_u32(pA, aLen, pB, bLen, pOut, outCap);
      if (nOps < 0) return null;
      const out = new Uint8Array(nOps);
      out.set(new Uint8Array(ex.memory.buffer, pOut, nOps));
      return out;
    } finally {
      if (pA) ex.dwb_dealloc(pA, aBytes);
      if (pB) ex.dwb_dealloc(pB, bBytes);
      ex.dwb_dealloc(pOut, outCap);
    }
  }

  // ── ZIP: CRC-32 ──
  function zipCrc32(bytes) {
    const ex = getExports();
    if (!ex) return null;
    if (!bytes.length) return 0;
    const p = ex.dwb_alloc(bytes.length);
    if (!p) return null;
    try {
      new Uint8Array(ex.memory.buffer, p, bytes.length).set(bytes);
      return ex.zip_crc32(p, bytes.length) >>> 0;
    } finally {
      ex.dwb_dealloc(p, bytes.length);
    }
  }

  // ── ZIP: szybkie sprawdzenie limitów zip-bomby (tylko Central Directory, bez dekompresji) ──
  function zipCheckSafety(bytes) {
    const ex = getExports();
    if (!ex || !bytes?.length) return null;
    const pBuf = ex.dwb_alloc(bytes.length);
    const pOut = ex.dwb_alloc(12);
    if (!pBuf || !pOut) {
      if (pBuf) ex.dwb_dealloc(pBuf, bytes.length);
      if (pOut) ex.dwb_dealloc(pOut, 12);
      return null;
    }
    try {
      new Uint8Array(ex.memory.buffer, pBuf, bytes.length).set(bytes);
      if (!ex.zip_check_safety(pBuf, bytes.length, pOut)) return null;
      const out = new Uint32Array(ex.memory.buffer, pOut, 3);
      return { count: out[0], totalUncompressed: out[1] + out[2] * 4294967296 };
    } finally {
      ex.dwb_dealloc(pBuf, bytes.length);
      ex.dwb_dealloc(pOut, 12);
    }
  }

  // ── ZIP: zlokalizuj wpis bez rozpakowywania ──
  function zipFindEntry(bytes, name) {
    const ex = getExports();
    if (!ex || !bytes?.length) return null;
    const nameBytes = new TextEncoder().encode(name);
    const pBuf = ex.dwb_alloc(bytes.length);
    const pName = ex.dwb_alloc(nameBytes.length);
    const pOut = ex.dwb_alloc(20);
    if (!pBuf || !pName || !pOut) {
      if (pBuf) ex.dwb_dealloc(pBuf, bytes.length);
      if (pName) ex.dwb_dealloc(pName, nameBytes.length);
      if (pOut) ex.dwb_dealloc(pOut, 20);
      return null;
    }
    try {
      new Uint8Array(ex.memory.buffer, pBuf, bytes.length).set(bytes);
      new Uint8Array(ex.memory.buffer, pName, nameBytes.length).set(nameBytes);
      if (!ex.zip_find_entry(pBuf, bytes.length, pName, nameBytes.length, pOut)) return null;
      const out = new Uint32Array(ex.memory.buffer, pOut, 5);
      return { dataStart: out[0], compSize: out[1], uncompSize: out[2], method: out[3], crc: out[4] };
    } finally {
      ex.dwb_dealloc(pBuf, bytes.length);
      ex.dwb_dealloc(pName, nameBytes.length);
      ex.dwb_dealloc(pOut, 20);
    }
  }

  // ── ZIP: szybki odczyt surowych bajtów pojedynczego wpisu (Rust Central Directory + natywny inflate-raw) ──
  async function zipReadBytes(bytes, name) {
    const ex = getExports();
    if (!ex || !bytes?.length) return null;
    const info = zipFindEntry(bytes, name);
    if (!info) return null;
    const raw = bytes.subarray(info.dataStart, info.dataStart + info.compSize);
    if (info.method === 0) return raw;
    if (info.method === 8 && hasDeflateRaw()) {
      try {
        return await inflateRaw(raw);
      } catch (_) {
        return null;
      }
    }
    return null;
  }

  // ── ZIP: szybki odczyt pojedynczego pliku tekstowego (Rust Central Directory + natywny inflate-raw) ──
  async function zipReadText(bytes, name) {
    const plain = await zipReadBytes(bytes, name);
    return plain ? utf8Dec.decode(plain) : null;
  }

  /** @param {Uint8Array | string} input */
  function toUtf8Bytes(input) {
    if (input instanceof Uint8Array) return input;
    if (typeof input === "string") return utf8Enc.encode(input);
    return null;
  }

  // ── XML: szybka ekstrakcja tekstów akapitów dla dwbCompareParagraphs (bez DOMParser) ──
  // Zwraca string[] przy poprawnym XML, lub null gdy potrzebny fallback na JS DOMParser.
  function xmlCompareParagraphs(xmlInput) {
    const ex = getExports();
    if (!ex || typeof ex.xml_compare_paragraphs !== "function") return null;
    const bytes = toUtf8Bytes(xmlInput);
    if (!bytes?.length) return null;
    const pXml = ex.dwb_alloc(bytes.length);
    const pOutLen = ex.dwb_alloc(4);
    if (!pXml || !pOutLen) {
      if (pXml) ex.dwb_dealloc(pXml, bytes.length);
      if (pOutLen) ex.dwb_dealloc(pOutLen, 4);
      return null;
    }
    let pRes = 0;
    let resLen = 0;
    try {
      new Uint8Array(ex.memory.buffer, pXml, bytes.length).set(bytes);
      pRes = ex.xml_compare_paragraphs(pXml, bytes.length, pOutLen);
      const outLen = new Int32Array(ex.memory.buffer, pOutLen, 1)[0];
      if (outLen < 0) return null;
      if (outLen === 0) return [];
      resLen = outLen;
      return utf8Dec.decode(new Uint8Array(ex.memory.buffer, pRes, outLen)).split("\0");
    } finally {
      if (pRes && resLen > 0) ex.dwb_dealloc(pRes, resLen);
      ex.dwb_dealloc(pXml, bytes.length);
      ex.dwb_dealloc(pOutLen, 4);
    }
  }

  // ── XML: szybkie wykrywanie zmienionych indeksów akapitów dla changedParagraphIndices ──
  // Zwraca number[] (indeksy), null (pełny render), lub undefined (fallback na JS DOMParser).
  function xmlChangedParagraphs(aInput, bInput) {
    const ex = getExports();
    if (!ex || typeof ex.xml_changed_paragraphs !== "function") return undefined;
    const aBytes = toUtf8Bytes(aInput);
    const bBytes = toUtf8Bytes(bInput);
    if (!aBytes?.length || !bBytes?.length) return undefined;
    const pA = ex.dwb_alloc(aBytes.length);
    const pB = ex.dwb_alloc(bBytes.length);
    const pOutCount = ex.dwb_alloc(4);
    if (!pA || !pB || !pOutCount) {
      if (pA) ex.dwb_dealloc(pA, aBytes.length);
      if (pB) ex.dwb_dealloc(pB, bBytes.length);
      if (pOutCount) ex.dwb_dealloc(pOutCount, 4);
      return undefined;
    }
    let pRes = 0;
    let resBytes = 0;
    try {
      new Uint8Array(ex.memory.buffer, pA, aBytes.length).set(aBytes);
      new Uint8Array(ex.memory.buffer, pB, bBytes.length).set(bBytes);
      pRes = ex.xml_changed_paragraphs(pA, aBytes.length, pB, bBytes.length, pOutCount);
      const count = new Int32Array(ex.memory.buffer, pOutCount, 1)[0];
      if (count === -2) return undefined;
      if (count === -1) return null;
      if (count === 0) return [];
      resBytes = count * 4;
      return Array.from(new Uint32Array(ex.memory.buffer, pRes, count));
    } finally {
      if (pRes && resBytes > 0) ex.dwb_dealloc(pRes, resBytes);
      ex.dwb_dealloc(pA, aBytes.length);
      ex.dwb_dealloc(pB, bBytes.length);
      ex.dwb_dealloc(pOutCount, 4);
    }
  }

  // ── ZIP: porównanie 2 archiwów bez dekompresji (mode 0 = całość, mode 1 = bez document.xml i docProps/) ──
  // Zwraca: 1=identyczne, 0=różne, 2=niepewne (wymaga dekompresji), -1=fallback JSZip
  function zipCompare(aBytes, bBytes, mode = 0) {
    const ex = getExports();
    if (!ex || !aBytes?.length || !bBytes?.length) return -1;
    const pA = ex.dwb_alloc(aBytes.length);
    const pB = ex.dwb_alloc(bBytes.length);
    if (!pA || !pB) {
      if (pA) ex.dwb_dealloc(pA, aBytes.length);
      if (pB) ex.dwb_dealloc(pB, bBytes.length);
      return -1;
    }
    try {
      new Uint8Array(ex.memory.buffer, pA, aBytes.length).set(aBytes);
      new Uint8Array(ex.memory.buffer, pB, bBytes.length).set(bBytes);
      return ex.zip_compare_archives(pA, aBytes.length, pB, bBytes.length, mode | 0);
    } finally {
      ex.dwb_dealloc(pA, aBytes.length);
      ex.dwb_dealloc(pB, bBytes.length);
    }
  }

  // ── ZIP: zero-copy patcher (niezmienione wpisy kopiowane surowo w Rust, zmienione kompresowane natywnym C++ deflate-raw) ──
  async function zipPatch(origBytes, patches) {
    const ex = getExports();
    if (!ex || !origBytes?.length || !Array.isArray(patches)) return null;
    const enc = new TextEncoder();
    const prepared = [];
    let blobLen = 4;
    for (const item of patches) {
      const nameBytes = enc.encode(item.name);
      if (item.delete) {
        prepared.push({ nameBytes, comp: new Uint8Array(0), uncompLen: 0, crc: 0, method: 0, flags: 1 });
        blobLen += 20 + nameBytes.length;
        continue;
      }
      const plain = typeof item.data === "string" ? enc.encode(item.data) : (item.data instanceof Uint8Array ? item.data : new Uint8Array(item.data));
      const crc = zipCrc32(plain);
      if (crc === null) return null;
      const shouldStore = !!item.store || plain.length < 64 || ALREADY_COMPRESSED_RE.test(item.name);
      let method = 0;
      let comp = plain;
      if (!shouldStore) {
        if (!hasDeflateRaw()) return null;
        try {
          comp = await deflateRaw(plain);
          method = 8;
        } catch (_) {
          return null;
        }
      }
      prepared.push({ nameBytes, comp, uncompLen: plain.length, crc, method, flags: 0 });
      blobLen += 20 + nameBytes.length + comp.length;
    }

    const blob = new Uint8Array(blobLen);
    const dv = new DataView(blob.buffer);
    dv.setUint32(0, prepared.length, true);
    let off = 4;
    for (const p of prepared) {
      dv.setUint32(off, p.nameBytes.length, true);
      dv.setUint32(off + 4, p.comp.length, true);
      dv.setUint32(off + 8, p.uncompLen, true);
      dv.setUint32(off + 12, p.crc, true);
      dv.setUint16(off + 16, p.method, true);
      dv.setUint16(off + 18, p.flags, true);
      off += 20;
      blob.set(p.nameBytes, off);
      off += p.nameBytes.length;
      blob.set(p.comp, off);
      off += p.comp.length;
    }

    const pOrig = ex.dwb_alloc(origBytes.length);
    const pBlob = ex.dwb_alloc(blobLen);
    const pOutLen = ex.dwb_alloc(4);
    if (!pOrig || !pBlob || !pOutLen) {
      if (pOrig) ex.dwb_dealloc(pOrig, origBytes.length);
      if (pBlob) ex.dwb_dealloc(pBlob, blobLen);
      if (pOutLen) ex.dwb_dealloc(pOutLen, 4);
      return null;
    }
    let pRes = 0;
    let resLen = 0;
    try {
      new Uint8Array(ex.memory.buffer, pOrig, origBytes.length).set(origBytes);
      new Uint8Array(ex.memory.buffer, pBlob, blobLen).set(blob);
      pRes = ex.zip_patch_archive(pOrig, origBytes.length, pBlob, blobLen, pOutLen);
      if (!pRes) return null;
      resLen = new Uint32Array(ex.memory.buffer, pOutLen, 1)[0];
      const out = new Uint8Array(resLen);
      out.set(new Uint8Array(ex.memory.buffer, pRes, resLen));
      return out;
    } finally {
      if (pRes && resLen) ex.dwb_dealloc(pRes, resLen);
      ex.dwb_dealloc(pOrig, origBytes.length);
      ex.dwb_dealloc(pBlob, blobLen);
      ex.dwb_dealloc(pOutLen, 4);
    }
  }

  // ── Async (Web Worker) wersje ciężkich operacji obrazowych (0 blokady UI na telefonie) ──
  // Gdy Worker jest niedostępny (albo wyłączony przez __dwbWasmWorker = "off"), cichy fallback
  // na synchroniczny WASM na wątku głównym; przy __dwbWasmMode = "off" fallback na JS.

  async function ocrDetectOrientationAsync(rgba, w, h, straighten) {
    if (window.__dwbWasmMode === "off") return null;
    const wkr = await ensureWorker();
    if (wkr) {
      try {
        const buf = toOwnedBuffer(rgba);
        const res = await callWorker(wkr, { cmd: "ocrDetectOrientation", rgbaBuf: buf, w, h, straighten: !!straighten }, [buf]);
        if (res?.ok) return res.result;
      } catch (_) { /* fallback poniżej */ }
    }
    if (!getExports()) await ready();
    return rgba.byteLength ? ocrDetectOrientation(rgba, w, h, straighten) : null;
  }

  async function ocrRotateRgbaAsync(srcRgba, w, h, deg, paper) {
    if (window.__dwbWasmMode === "off") return null;
    const wkr = await ensureWorker();
    if (wkr) {
      try {
        const buf = toOwnedBuffer(srcRgba);
        const res = await callWorker(wkr, { cmd: "ocrRotateRgba", srcBuf: buf, w, h, deg, paper }, [buf]);
        if (res?.ok && res.dstBuf) return new Uint8ClampedArray(res.dstBuf);
      } catch (_) { /* fallback poniżej */ }
    }
    if (!srcRgba.byteLength) return null;
    if (!getExports()) await ready();
    const dst = new Uint8ClampedArray(w * h * 4);
    return ocrRotateRgba(srcRgba, dst, w, h, deg, paper) ? dst : null;
  }

  async function ocrProcessInputAsync(rgba, w, h, textPx, sharp, doLines) {
    if (window.__dwbWasmMode === "off") return null;
    const wkr = await ensureWorker();
    if (wkr) {
      try {
        const buf = toOwnedBuffer(rgba);
        const res = await callWorker(wkr, { cmd: "ocrProcessInput", rgbaBuf: buf, w, h, textPx, sharp, doLines: !!doLines }, [buf]);
        if (res?.ok && res.rgbaBuf && res.grayBuf) {
          return {
            rgba: new Uint8ClampedArray(res.rgbaBuf),
            gray: new Uint8Array(res.grayBuf),
            segs: res.segs,
            shortH: res.shortH,
          };
        }
      } catch (_) { /* fallback poniżej */ }
    }
    if (!rgba.byteLength) return null;
    if (!getExports()) await ready();
    const r = ocrProcessInput(rgba, w, h, textPx, sharp, doLines);
    return r ? { rgba, ...r } : null;
  }

  async function ocrRotateAndProcessInputAsync(srcRgba, w, h, deg, paper, textPx, sharp, doLines) {
    if (window.__dwbWasmMode === "off") return null;
    const wkr = await ensureWorker();
    if (wkr) {
      try {
        const buf = toOwnedBuffer(srcRgba);
        const res = await callWorker(
          wkr,
          { cmd: "ocrRotateAndProcessInput", srcBuf: buf, w, h, deg, paper, textPx, sharp, doLines: !!doLines },
          [buf]
        );
        if (res?.ok && res.upBuf && res.ocrBuf && res.grayBuf) {
          return {
            upright: new Uint8ClampedArray(res.upBuf),
            ocr: new Uint8ClampedArray(res.ocrBuf),
            gray: new Uint8Array(res.grayBuf),
            segs: res.segs,
            shortH: res.shortH,
          };
        }
      } catch (_) { /* fallback poniżej */ }
    }
    if (!srcRgba.byteLength) return null;
    if (!getExports()) await ready();
    const nBytes = w * h * 4;
    const upDst = new Uint8ClampedArray(nBytes);
    const ocrDst = new Uint8ClampedArray(nBytes);
    const r = ocrRotateAndProcessInput(srcRgba, upDst, ocrDst, w, h, deg, paper, textPx, sharp, doLines);
    return r ? { upright: upDst, ocr: ocrDst, ...r } : null;
  }

  async function photoFindPageAsync(rgba, w, h) {
    if (window.__dwbWasmMode === "off") return undefined;
    const wkr = await ensureWorker();
    if (wkr) {
      try {
        const buf = toOwnedBuffer(rgba);
        const res = await callWorker(wkr, { cmd: "photoFindPage", rgbaBuf: buf, w, h }, [buf]);
        if (res?.ok) return res.quad;
      } catch (_) { /* fallback poniżej */ }
    }
    if (!rgba.byteLength) return undefined;
    if (!getExports()) await ready();
    return photoFindPage(rgba, w, h);
  }

  async function photoWarpRgbaAsync(srcRgba, sw, sh, dw, dh, h8, alsoWhiten = false) {
    if (window.__dwbWasmMode === "off") return null;
    const wkr = await ensureWorker();
    if (wkr) {
      try {
        const buf = toOwnedBuffer(srcRgba);
        const res = await callWorker(wkr, { cmd: "photoWarpRgba", srcBuf: buf, sw, sh, dw, dh, h8, alsoWhiten: !!alsoWhiten }, [buf]);
        if (res?.ok && res.dstBuf) return new Uint8ClampedArray(res.dstBuf);
      } catch (_) { /* fallback poniżej */ }
    }
    if (!srcRgba.byteLength) return null;
    if (!getExports()) await ready();
    const dst = new Uint8ClampedArray(dw * dh * 4);
    return photoWarpRgba(srcRgba, sw, sh, dst, dw, dh, h8, alsoWhiten) ? dst : null;
  }

  async function photoWhitenRgbaAsync(rgba, w, h) {
    if (window.__dwbWasmMode === "off") return null;
    const wkr = await ensureWorker();
    if (wkr) {
      try {
        const buf = toOwnedBuffer(rgba);
        const res = await callWorker(wkr, { cmd: "photoWhitenRgba", rgbaBuf: buf, w, h }, [buf]);
        if (res?.ok && res.rgbaBuf) return new Uint8ClampedArray(res.rgbaBuf);
      } catch (_) { /* fallback poniżej */ }
    }
    if (!rgba.byteLength) return null;
    if (!getExports()) await ready();
    return photoWhitenRgba(rgba, w, h) ? rgba : null;
  }

  window.DwbWasm = {
    ready,
    readyWorker,
    preload,
    isReady: () => !!getExports(),
    isWorkerReady: () => !!worker && workerReady,
    canFastZip: () => !!getExports() && hasDeflateRaw(),
    ocrDetectOrientation,
    ocrRotateRgba,
    ocrProcessInput,
    ocrRotateAndProcessInput,
    ocrDetectOrientationAsync,
    ocrRotateRgbaAsync,
    ocrProcessInputAsync,
    ocrRotateAndProcessInputAsync,
    photoFindPage,
    photoWarpRgba,
    photoWhitenRgba,
    photoFindPageAsync,
    photoWarpRgbaAsync,
    photoWhitenRgbaAsync,
    diffStrings,
    zipCrc32,
    zipCheckSafety,
    zipFindEntry,
    zipReadBytes,
    zipReadText,
    zipCompare,
    zipPatch,
    xmlCompareParagraphs,
    xmlChangedParagraphs,
    generateDocxZip,
  };
})();
