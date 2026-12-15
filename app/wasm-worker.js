// @ts-check
// wasm-worker.js — dedykowany Web Worker dla ciężkich operacji obrazowych Rust/WASM
// (przygotowanie skanu pod OCR i prostowanie/wybielanie zdjęć z aparatu).
// Działa w osobnym wątku z zero-copy transferem ArrayBuffer, więc nie blokuje UI na telefonie.
(function () {
  "use strict";

  /** @type {any} */
  let inst = null;
  /** @type {Promise<any> | null} */
  let loadPromise = null;

  /** @param {string} url */
  async function instantiateUrl(url) {
    const res = await fetch(url);
    if (!res.ok) throw new Error(`wasm fetch ${res.status}: ${url}`);
    if (typeof WebAssembly.instantiateStreaming === "function") {
      try {
        const ct = res.headers.get("content-type") || "";
        if (ct.includes("application/wasm")) {
          const { instance } = await WebAssembly.instantiateStreaming(res.clone());
          return instance.exports;
        }
      } catch (_) { /* fallback poniżej */ }
    }
    const buf = await res.arrayBuffer();
    const { instance } = await WebAssembly.instantiate(buf);
    return instance.exports;
  }

  /** @param {string} wasmUrl */
  function ensureWasm(wasmUrl) {
    if (inst) return Promise.resolve(inst);
    if (!loadPromise) {
      loadPromise = instantiateUrl(wasmUrl).then((exp) => {
        inst = exp;
        return exp;
      }).catch((err) => {
        loadPromise = null;
        throw err;
      });
    }
    return loadPromise;
  }

  /** @param {ArrayBuffer} mem @param {number} pSegs @param {number} count */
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

  /** @param {any} ex @param {any} msg */
  function handleCommand(ex, msg) {
    switch (msg.cmd) {
      case "ping":
        return { reply: { id: msg.id, ok: true }, transfer: [] };

      case "ocrDetectOrientation": {
        const src = new Uint8Array(msg.rgbaBuf);
        const nBytes = msg.w * msg.h * 4;
        const pIn = ex.dwb_alloc(nBytes);
        const pOut = ex.dwb_alloc(40);
        if (!pIn || !pOut) {
          if (pIn) ex.dwb_dealloc(pIn, nBytes);
          if (pOut) ex.dwb_dealloc(pOut, 40);
          return { reply: { id: msg.id, ok: false }, transfer: [] };
        }
        try {
          new Uint8Array(ex.memory.buffer, pIn, nBytes).set(src);
          const ok = ex.ocr_detect_orientation(pIn, msg.w, msg.h, msg.straighten ? 1 : 0, pOut);
          if (!ok) return { reply: { id: msg.id, ok: false }, transfer: [] };
          const out = new Float32Array(ex.memory.buffer, pOut, 10);
          return {
            reply: {
              id: msg.id,
              ok: true,
              result: {
                paper: [Math.round(out[0]), Math.round(out[1]), Math.round(out[2])],
                deg: out[3],
                letterH: out[4],
                typLineH: out[5],
                nPts: Math.round(out[6]),
                base0: out[7],
                bestSc: out[8],
                s90: out[9],
              },
            },
            transfer: [],
          };
        } finally {
          ex.dwb_dealloc(pIn, nBytes);
          ex.dwb_dealloc(pOut, 40);
        }
      }

      case "ocrRotateRgba": {
        const src = new Uint8Array(msg.srcBuf);
        const nBytes = msg.w * msg.h * 4;
        const pSrc = ex.dwb_alloc(nBytes);
        const pDst = ex.dwb_alloc(nBytes);
        if (!pSrc || !pDst) {
          if (pSrc) ex.dwb_dealloc(pSrc, nBytes);
          if (pDst) ex.dwb_dealloc(pDst, nBytes);
          return { reply: { id: msg.id, ok: false }, transfer: [] };
        }
        try {
          new Uint8Array(ex.memory.buffer, pSrc, nBytes).set(src);
          ex.ocr_rotate_rgba(pSrc, pDst, msg.w, msg.h, msg.deg, msg.paper[0] | 0, msg.paper[1] | 0, msg.paper[2] | 0);
          // Recykling bufora wejściowego (srcBuf nie jest już potrzebny) — zero alokacji 24 MB.
          src.set(new Uint8Array(ex.memory.buffer, pDst, nBytes));
          return { reply: { id: msg.id, ok: true, dstBuf: msg.srcBuf }, transfer: [msg.srcBuf] };
        } finally {
          ex.dwb_dealloc(pSrc, nBytes);
          ex.dwb_dealloc(pDst, nBytes);
        }
      }

      case "ocrProcessInput": {
        const rgba = new Uint8Array(msg.rgbaBuf);
        const nPix = msg.w * msg.h;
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
          return { reply: { id: msg.id, ok: false }, transfer: [] };
        }
        try {
          new Uint8Array(ex.memory.buffer, pRgba, nBytes).set(rgba);
          const count = ex.ocr_process_input(pRgba, msg.w, msg.h, msg.textPx, msg.sharp, msg.doLines ? 1 : 0, pGray, pSegs, maxSegs);
          rgba.set(new Uint8Array(ex.memory.buffer, pRgba, nBytes));
          const gray = new Uint8Array(nPix);
          gray.set(new Uint8Array(ex.memory.buffer, pGray, nPix));
          const { segs, shortH } = unpackSegs(ex.memory.buffer, pSegs, count);
          return {
            reply: { id: msg.id, ok: true, rgbaBuf: msg.rgbaBuf, grayBuf: gray.buffer, segs, shortH },
            transfer: [msg.rgbaBuf, gray.buffer],
          };
        } finally {
          ex.dwb_dealloc(pRgba, nBytes);
          ex.dwb_dealloc(pGray, nPix);
          ex.dwb_dealloc(pSegs, segBytes);
        }
      }

      case "ocrRotateAndProcessInput": {
        const src = new Uint8Array(msg.srcBuf);
        const nPix = msg.w * msg.h;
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
          return { reply: { id: msg.id, ok: false }, transfer: [] };
        }
        try {
          new Uint8Array(ex.memory.buffer, pSrc, nBytes).set(src);
          const count = ex.ocr_rotate_and_process_input(
            pSrc, pUp, pOcr, msg.w, msg.h, msg.deg,
            msg.paper[0] | 0, msg.paper[1] | 0, msg.paper[2] | 0,
            msg.textPx, msg.sharp, msg.doLines ? 1 : 0, pGray, pSegs, maxSegs
          );
          // Recykling srcBuf na obraz wyprostowany (upright) — oszczędza alokację ~24-35 MB.
          src.set(new Uint8Array(ex.memory.buffer, pUp, nBytes));
          const ocr = new Uint8Array(nBytes);
          ocr.set(new Uint8Array(ex.memory.buffer, pOcr, nBytes));
          const gray = new Uint8Array(nPix);
          gray.set(new Uint8Array(ex.memory.buffer, pGray, nPix));
          const { segs, shortH } = unpackSegs(ex.memory.buffer, pSegs, count);
          return {
            reply: { id: msg.id, ok: true, upBuf: msg.srcBuf, ocrBuf: ocr.buffer, grayBuf: gray.buffer, segs, shortH },
            transfer: [msg.srcBuf, ocr.buffer, gray.buffer],
          };
        } finally {
          ex.dwb_dealloc(pSrc, nBytes);
          ex.dwb_dealloc(pUp, nBytes);
          ex.dwb_dealloc(pOcr, nBytes);
          ex.dwb_dealloc(pGray, nPix);
          ex.dwb_dealloc(pSegs, segBytes);
        }
      }

      case "photoFindPage": {
        const src = new Uint8Array(msg.rgbaBuf);
        const nBytes = msg.w * msg.h * 4;
        const pIn = ex.dwb_alloc(nBytes);
        const pOut = ex.dwb_alloc(32);
        if (!pIn || !pOut) {
          if (pIn) ex.dwb_dealloc(pIn, nBytes);
          if (pOut) ex.dwb_dealloc(pOut, 32);
          return { reply: { id: msg.id, ok: false }, transfer: [] };
        }
        try {
          new Uint8Array(ex.memory.buffer, pIn, nBytes).set(src);
          const found = ex.photo_find_page(pIn, msg.w, msg.h, pOut);
          if (!found) return { reply: { id: msg.id, ok: true, quad: null }, transfer: [] };
          const q = new Float32Array(ex.memory.buffer, pOut, 8);
          return {
            reply: { id: msg.id, ok: true, quad: [[q[0], q[1]], [q[2], q[3]], [q[4], q[5]], [q[6], q[7]]] },
            transfer: [],
          };
        } finally {
          ex.dwb_dealloc(pIn, nBytes);
          ex.dwb_dealloc(pOut, 32);
        }
      }

      case "photoWarpRgba": {
        const src = new Uint8Array(msg.srcBuf);
        const srcBytes = msg.sw * msg.sh * 4;
        const dstBytes = msg.dw * msg.dh * 4;
        const pSrc = ex.dwb_alloc(srcBytes);
        const pDst = ex.dwb_alloc(dstBytes);
        const pH8 = ex.dwb_alloc(64);
        if (!pSrc || !pDst || !pH8) {
          if (pSrc) ex.dwb_dealloc(pSrc, srcBytes);
          if (pDst) ex.dwb_dealloc(pDst, dstBytes);
          if (pH8) ex.dwb_dealloc(pH8, 64);
          return { reply: { id: msg.id, ok: false }, transfer: [] };
        }
        try {
          new Uint8Array(ex.memory.buffer, pSrc, srcBytes).set(src);
          new Float64Array(ex.memory.buffer, pH8, 8).set(msg.h8);
          if (msg.alsoWhiten) ex.photo_warp_and_whiten_rgba(pSrc, msg.sw, msg.sh, pDst, msg.dw, msg.dh, pH8);
          else ex.photo_warp_rgba(pSrc, msg.sw, msg.sh, pDst, msg.dw, msg.dh, pH8);
          const dst = srcBytes === dstBytes ? src : new Uint8Array(dstBytes);
          dst.set(new Uint8Array(ex.memory.buffer, pDst, dstBytes));
          return { reply: { id: msg.id, ok: true, dstBuf: dst.buffer }, transfer: [dst.buffer] };
        } finally {
          ex.dwb_dealloc(pSrc, srcBytes);
          ex.dwb_dealloc(pDst, dstBytes);
          ex.dwb_dealloc(pH8, 64);
        }
      }

      case "photoWhitenRgba": {
        const rgba = new Uint8Array(msg.rgbaBuf);
        const nBytes = msg.w * msg.h * 4;
        const pBuf = ex.dwb_alloc(nBytes);
        if (!pBuf) return { reply: { id: msg.id, ok: false }, transfer: [] };
        try {
          new Uint8Array(ex.memory.buffer, pBuf, nBytes).set(rgba);
          ex.photo_whiten_rgba(pBuf, msg.w, msg.h);
          rgba.set(new Uint8Array(ex.memory.buffer, pBuf, nBytes));
          return { reply: { id: msg.id, ok: true, rgbaBuf: msg.rgbaBuf }, transfer: [msg.rgbaBuf] };
        } finally {
          ex.dwb_dealloc(pBuf, nBytes);
        }
      }

      default:
        return { reply: { id: msg.id, ok: false, error: "unknown_cmd" }, transfer: [] };
    }
  }

  self.onmessage = async (e) => {
    const msg = e.data;
    if (!msg || typeof msg.id !== "number") return;
    try {
      const ex = await ensureWasm(msg.wasmUrl);
      const { reply, transfer } = handleCommand(ex, msg);
      /** @type {any} */ (self).postMessage(reply, transfer);
    } catch (err) {
      self.postMessage({ id: msg.id, ok: false, error: err?.message || String(err) });
    }
  };
})();
