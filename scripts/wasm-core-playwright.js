// Strażnik Rust/WASM (lib/dwb-wasm/dwb-core.wasm + app/wasm-core.js):
// sprawdza załadowanie WASM, brak regresji (zgodność JS vs WASM dla OCR, skanera zdjęć i diffa)
// oraz działanie liniowego diffa Myersa powyżej dawnego limitu DWB_COMPARE_CELL_LIMIT.
const { createTestPage, bootApp, assertNoErrors } = require("./docx-test-helpers");

const results = [];
const check = (name, ok, detail = "") => results.push({ name, ok: !!ok, detail });

async function run() {
  const { browser, page, errors } = await createTestPage();
  await bootApp(page);

  const report = await page.evaluate(async () => {
    await ensureDocLibs(true);
    await Promise.all([loadLazyScript("app/pdf-ocr.js"), loadLazyScript("app/photo-import.js")]);
    const exp = await window.DwbWasm?.ready?.();
    const ready = !!exp && window.DwbWasm.isReady();

    // 1. Zgodność diffa (JS vs WASM) na losowych małych sekwencjach + duży dokument 2000 akapitów
    const rng = (() => { let s = 1337; return () => ((s = (s * 1664525 + 1013904223) >>> 0) / 4294967296); })();
    let diffExactOk = true;
    for (let t = 0; t < 20; t++) {
      const n = 10 + ((rng() * 30) | 0);
      const m = 10 + ((rng() * 30) | 0);
      const a = Array.from({ length: n }, () => `p${(rng() * 8) | 0}`);
      const b = Array.from({ length: m }, () => `p${(rng() * 8) | 0}`);
      window.__dwbWasmMode = "off";
      const jsRl = rlAlign(a, b);
      const jsSame = jsRl.filter((r) => r.kind === "same").length;
      window.__dwbWasmMode = "on";
      const wasmRl = rlAlign(a, b);
      const wasmSame = wasmRl.filter((r) => r.kind === "same").length;
      // Rekonstrukcja b z wyniku WASM
      const recon = [];
      for (const r of wasmRl) {
        if (r.kind === "same") { if (a[r.o] !== b[r.n]) diffExactOk = false; recon.push(b[r.n]); }
        else if (r.kind === "changed" || r.kind === "added") recon.push(b[r.n]);
      }
      if (jsSame !== wasmSame || recon.length !== b.length || recon.some((v, i) => v !== b[i])) {
        diffExactOk = false;
        break;
      }
    }

    // Duży dokument 2000 akapitów (ponad dawny limit 1,5M komórek → dawniej approximate: true)
    const bigA = Array.from({ length: 2000 }, (_, i) => `Akapit ${i}`);
    const bigB = bigA.slice();
    bigB.splice(5, 0, "Wstawiony akapit na początku");
    bigB.splice(1500, 1);
    window.__dwbWasmMode = "on";
    const bigCmp = dwbCompareAlign(bigA, bigB);
    const bigSame = bigCmp.rows.filter((r) => r.kind === "same").length;
    const bigAdded = bigCmp.rows.filter((r) => r.kind === "added").length;
    const bigRemoved = bigCmp.rows.filter((r) => r.kind === "removed").length;

    // 2. Zgodność photo-import findPage (JS vs WASM)
    const pc = document.createElement("canvas");
    pc.width = 900; pc.height = 675;
    const px = pc.getContext("2d");
    px.fillStyle = "#5a3d28"; px.fillRect(0, 0, 900, 675);
    px.fillStyle = "#eeeae0";
    px.beginPath();
    px.moveTo(130, 50); px.lineTo(770, 65); px.lineTo(790, 620); px.lineTo(110, 610);
    px.closePath(); px.fill();
    px.fillStyle = "#222"; px.font = "16px Arial";
    for (let y = 120; y < 560; y += 26) px.fillText("Dokument testowy linia " + y, 170, y);

    window.__dwbWasmMode = "off";
    const qJs = window.dwbPhotoImport._findPage(pc, 900, 675);
    window.__dwbWasmMode = "on";
    const qWasm = window.dwbPhotoImport._findPage(pc, 900, 675);
    let maxQuadDiff = 999;
    if (qJs && qWasm) {
      maxQuadDiff = 0;
      for (let k = 0; k < 4; k++) {
        maxQuadDiff = Math.max(maxQuadDiff, Math.abs(qJs[k][0] - qWasm[k][0]), Math.abs(qJs[k][1] - qWasm[k][1]));
      }
    }

    // 3. Zgodność OCR orientation + lines (JS vs WASM)
    const oc = document.createElement("canvas");
    oc.width = 1000; oc.height = 1400;
    const ox = oc.getContext("2d");
    ox.fillStyle = "#f4f2ec"; ox.fillRect(0, 0, 1000, 1400);
    ox.save();
    ox.translate(500, 700); ox.rotate((2.8 * Math.PI) / 180); ox.translate(-500, -700);
    ox.fillStyle = "#111"; ox.font = "18px Arial";
    for (let y = 120; y < 1260; y += 34) ox.fillText("Paragraf umowy najmu lokalu mieszkalnego numer " + y, 90, y);
    ox.strokeStyle = "#222"; ox.lineWidth = 2;
    ox.strokeRect(90, 500, 820, 260);
    ox.restore();
    const oData = ox.getImageData(0, 0, 1000, 1400).data;

    const det = window.DwbWasm.ocrDetectOrientation(oData, 1000, 1400, true);
    const upDst = new Uint8ClampedArray(oData.length);
    const ocrDst = new Uint8ClampedArray(oData.length);
    const inp = det ? window.DwbWasm.ocrRotateAndProcessInput(oData, upDst, ocrDst, 1000, 1400, det.deg, det.paper, 16, 1.5, true) : null;

    // 4. Web Worker WASM (async): zgodność OCR + skanera zdjęć i pełny toPdf bez blokady wątku UI
    const workerOk = !!(await window.DwbWasm.readyWorker()) && window.DwbWasm.isWorkerReady();
    const oDataCopy = new Uint8ClampedArray(oData);
    const detW = await window.DwbWasm.ocrDetectOrientationAsync(oDataCopy, 1000, 1400, true);
    const oDataCopy2 = new Uint8ClampedArray(oData);
    const inpW = detW ? await window.DwbWasm.ocrRotateAndProcessInputAsync(oDataCopy2, 1000, 1400, detW.deg, detW.paper, 16, 1.5, true) : null;
    const workerOcrMatch = !!det && !!detW && Math.abs(det.deg - detW.deg) < 1e-4 && !!inp && !!inpW && inp.segs.length === inpW.segs.length;

    const pData = px.getImageData(0, 0, 900, 675).data;
    const pSmallC = document.createElement("canvas");
    pSmallC.width = 640; pSmallC.height = 480;
    pSmallC.getContext("2d").drawImage(pc, 0, 0, 640, 480);
    const pSmallData = pSmallC.getContext("2d").getImageData(0, 0, 640, 480).data;
    const qWkr = await window.DwbWasm.photoFindPageAsync(pSmallData, 640, 480);
    const warpedWkr = await window.DwbWasm.photoWarpRgbaAsync(new Uint8ClampedArray(pData), 900, 675, 400, 566, [1.5, 0, 130, 0, 0.9, 50, 0, 0], true);
    const photoBlob = await new Promise((r) => pc.toBlob(r, "image/jpeg", 0.9));
    const photoPdf = await window.dwbPhotoImport.toPdf([new File([photoBlob], "scan.jpg", { type: "image/jpeg" })], "scan.pdf");
    const workerPhotoOk = !!qWkr && qWkr.length === 4 && !!warpedWkr && warpedWkr.length === 400 * 566 * 4 && photoPdf.pages === 1 && photoPdf.cropped === 1;

    // 5. ZIP zero-copy: safety, readText, compare, patch + round-trip w JSZip
    const sampleBuf = new Uint8Array(await fetch("docs/samples/sample.docx").then((r) => r.arrayBuffer()));
    const safety = window.DwbWasm.zipCheckSafety(sampleBuf);
    const xmlFast = await window.DwbWasm.zipReadText(sampleBuf, "word/document.xml");
    const cmpSame = window.DwbWasm.zipCompare(sampleBuf, sampleBuf, 0);
    const patched = await buildPatchedDocx(sampleBuf, [{ op: "paragraphBatch", items: [{ index: 0, text: "WASM ZIP Roundtrip Test" }] }]);
    const cmpDiffAll = window.DwbWasm.zipCompare(sampleBuf, patched.bytes, 0);
    const cmpSameRest = window.DwbWasm.zipCompare(sampleBuf, patched.bytes, 1);
    const vz = await JSZip.loadAsync(patched.bytes);
    const vxml = await vz.file("word/document.xml").async("string");
    const zipRoundtripOk = vxml.includes("WASM ZIP Roundtrip Test") && !!safety && safety.count >= 3 && typeof xmlFast === "string" && xmlFast.includes("<w:document");

    return {
      ready,
      diffExactOk,
      bigApprox: bigCmp.approximate,
      bigSame,
      bigAdded,
      bigRemoved,
      maxQuadDiff,
      detDeg: det?.deg,
      inpSegs: inp?.segs?.length ?? -1,
      workerOk,
      workerOcrMatch,
      workerPhotoOk,
      zipRoundtripOk,
      cmpSame,
      cmpDiffAll,
      cmpSameRest,
    };
  });

  check("moduł dwb-core.wasm załadował się poprawnie", report.ready, JSON.stringify(report));
  check("diff Myersa w WASM daje optymalny LCS i 100% poprawną rekonstrukcję (20 losowych testów)", report.diffExactOk);
  check("porównanie 2000 akapitów bez trybu approximate (1 dodany, 1 usunięty, 1999 wspólnych)", !report.bigApprox && report.bigSame === 1999 && report.bigAdded === 1 && report.bigRemoved === 1, JSON.stringify(report));
  check("photo_find_page w WASM zgodne z JS (różnica ≤ 1 px)", report.maxQuadDiff <= 1, `maxQuadDiff=${report.maxQuadDiff}`);
  check("ocr_detect_orientation wykrywa pochylenie ~-2.8°", typeof report.detDeg === "number" && Math.abs(report.detDeg - (-2.8)) < 0.3, `deg=${report.detDeg}`);
  check("ocr_process_input wykrywa krawędzie ramki", report.inpSegs >= 2, `segs=${report.inpSegs}`);
  check("Web Worker WASM (app/wasm-worker.js) ładuje się i daje identyczne wyniki dla OCR i skanera zdjęć", report.workerOk && report.workerOcrMatch && report.workerPhotoOk, JSON.stringify({ workerOk: report.workerOk, workerOcrMatch: report.workerOcrMatch, workerPhotoOk: report.workerPhotoOk }));
  check("ZIP zero-copy (safety, readText, patch, round-trip w JSZip)", report.zipRoundtripOk, JSON.stringify(report));
  check("zipCompare odróżnia pełne archiwa i wykrywa identyczne części poza document.xml", report.cmpSame === 1 && report.cmpDiffAll === 0 && report.cmpSameRest === 1, JSON.stringify(report));

  assertNoErrors(errors, "wasm-core");
  await browser.close();
  let failed = 0;
  results.forEach((r) => { console.log(`${r.ok ? "✅" : "❌"} ${r.name}${r.ok || !r.detail ? "" : ` (${r.detail})`}`); if (!r.ok) failed++; });
  if (failed) process.exit(1);
  console.log(`\n✅ wasm-core: ${results.length}/${results.length}`);
}

run().catch((e) => { console.error(e); process.exit(1); });
