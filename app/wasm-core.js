// @ts-check
// wasm-core.js — ładowanie i cienkie wywołania modułu Rust/WebAssembly (lib/dwb-wasm/dwb-core.wasm).
// Przyspiesza: przygotowanie obrazu pod OCR, skaner zdjęć i liniowy diff Myersa.
// Gdy WASM niedostępny albo jeszcze się wczytuje — wszystkie wywołujące mają cichy fallback na JS.
(function () {
  "use strict";

  const WASM_PATH = "lib/dwb-wasm/dwb-core.wasm";
  let inst = null;
  let loadPromise = null;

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
    const v = typeof lazyAssetVersion === "function" ? lazyAssetVersion() : (typeof APP_BUILD_VERSION === "string" ? APP_BUILD_VERSION : "1");
    const url = new URL(`${WASM_PATH}?v=${encodeURIComponent(v)}`, document.baseURI).href;
    loadPromise = instantiateUrl(url).then((exp) => {
      inst = exp;
      return exp;
    }).catch((err) => {
      loadPromise = null;
      if (typeof console !== "undefined" && console.warn) console.warn("DwbWasm:", err?.message || err);
      return null;
    });
    return loadPromise;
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

  window.DwbWasm = {
    ready,
    preload,
    isReady: () => !!getExports(),
    ocrDetectOrientation,
    ocrRotateRgba,
    ocrProcessInput,
    ocrRotateAndProcessInput,
    photoFindPage,
    photoWarpRgba,
    photoWhitenRgba,
    diffStrings,
  };
})();
