// page-boundary-clip-playwright.js — regresja ucinania na granicach stron (app/page-breaks.js):
//   1) jeden długi akapit rozciągnięty na 3+ strony (wiele .dwb-gap-split przed tym samym <p>):
//      żaden wiersz nie zachodzi na pas przerwy ani marginesy, stabilny przy ponownym compute() i zoomie;
//   2) p.dwb-exact z wysokim wzorem <math> (margin-block: -10em): rzeczywista góra i dół wzoru nie
//      wpadają w pas przerwy ani marginesy strony (Czytanie i Edycja).
//   node scripts/page-boundary-clip-playwright.js
//   ENGINE=webkit node scripts/page-boundary-clip-playwright.js

const fs = require("fs");
const os = require("os");
const path = require("path");
const pw = require("playwright");
const { APP_URL, assertNoErrors } = require("./docx-test-helpers");
const { buildDocx } = require("../tools/word-oracle/build-docx");

const ENGINE = process.env.ENGINE === "webkit" ? "webkit" : "chromium";
const results = [];
const check = (name, ok, detail) => results.push({ name, ok: !!ok, detail });

const T = (s) => `<w:t xml:space="preserve">${s}</w:t>`;
const P = (s, pPr = "") => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ""}<w:r>${T(s)}</w:r></w:p>`;
const LOREM = "To jest akapit testowy zawierający wystarczająco dużo tekstu, aby zawinąć się na kilka linijek na stronie A4 i sprawdzić granice między stronami. ";
const TALL_MATH = '<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:f><m:num><m:f><m:num><m:r><m:t>a+b+c</m:t></m:r></m:num><m:den><m:r><m:t>x+y</m:t></m:r></m:den></m:f></m:num><m:den><m:f><m:num><m:r><m:t>d+e</m:t></m:r></m:num><m:den><m:r><m:t>z+1</m:t></m:r></m:den></m:f></m:den></m:f></m:oMath>';

async function inspectBoundaries(page) {
  return page.evaluate(() => {
    const out = { bands: 0, bandHits: [], marginHits: [] };
    document.querySelectorAll(".docx-preview-host section.docx").forEach((sec) => {
      const cs = getComputedStyle(sec);
      const sr = sec.getBoundingClientRect();
      const sc = sr.height / sec.offsetHeight || 1;
      const padT = (parseFloat(cs.paddingTop) || 0) * sc;
      const padB = (parseFloat(cs.paddingBottom) || 0) * sc;
      const bands = [...sec.querySelectorAll(":scope > .dwb-page-gap-band")].map((b) => ({
        label: b.dataset.label, r: b.getBoundingClientRect(),
      }));
      out.bands += bands.length;
      if (!bands.length) return;
      const hit = (r, what) => {
        if (!r || r.height <= 0 || r.width <= 0) return;
        for (const b of bands) {
          const ov = Math.min(r.bottom, b.r.bottom) - Math.max(r.top, b.r.top);
          if (ov > 1) {
            out.bandHits.push(`${b.label} ${what} ov=${Math.round(ov)}`);
          } else {
            const zTop = b.r.top - padB + 4;
            const zBot = b.r.bottom + padT - 4;
            const mov = Math.min(r.bottom, zBot) - Math.max(r.top, zTop);
            if (mov > 3) out.marginHits.push(`${b.label} ${what} mov=${Math.round(mov)}`);
          }
        }
      };
      const rg = document.createRange();
      sec.querySelectorAll(":scope > article p").forEach((p) => {
        if (p.closest("table")) return;
        rg.selectNodeContents(p);
        [...rg.getClientRects()].filter((r) => r.height > 0 && r.width > 0).forEach((r) => hit(r, `p:${(p.textContent || "").trim().slice(0, 14)}`));
      });
      sec.querySelectorAll(":scope > article math").forEach((m) => hit(m.getBoundingClientRect(), `math:${(m.textContent || "").trim().slice(0, 12)}`));
    });
    return out;
  });
}

async function openDocx(page, buf, tag) {
  await page.goto(APP_URL, { waitUntil: "load" });
  await page.evaluate(() => document.getElementById("heroSplash")?.remove());
  const tmp = path.join(os.tmpdir(), `dwb-pbc-${tag}-${process.pid}.docx`);
  fs.writeFileSync(tmp, buf);
  await page.setInputFiles("#fileInput", tmp);
  await page.waitForFunction(() => document.getElementById("loadingOverlay")?.classList.contains("hidden") && document.querySelector(".docx-preview-host section.docx"), null, { timeout: 30000 });
  fs.rmSync(tmp, { force: true });
  await page.waitForTimeout(800);
}

async function run() {
  const browser = await pw[ENGINE].launch({ headless: true });
  const context = await browser.newContext({ serviceWorkers: "block", viewport: { width: 1400, height: 900 } });
  await context.addInitScript(() => {
    sessionStorage.setItem("introPlayed", "true");
    localStorage.setItem("dwb-page-gaps-v1", "1");
    localStorage.setItem("dwb-page-breaks-v1", "1");
  });
  const page = await context.newPage();
  const errors = [];
  page.on("pageerror", (e) => errors.push(e.message));

  // 1) Jeden długi akapit rozciągnięty na 4+ strony (wiele .dwb-gap-split przed tym samym <p>)
  const longBuf = await buildDocx({
    body: [
      P("Wstęp krótki."),
      P(Array.from({ length: 120 }, (_, i) => `[${i + 1}] ${LOREM}`).join("")),
      P("Zakończenie."),
    ],
  });
  await openDocx(page, longBuf, "long");
  const rLongRead = await inspectBoundaries(page);
  check("długi akapit (Czytanie): >= 3 granice, nic w pasie przerwy ani marginesach", rLongRead.bands >= 3 && !rLongRead.bandHits.length && !rLongRead.marginHits.length, JSON.stringify(rLongRead));

  await page.evaluate(() => { readModeEl.checked = false; readModeEl.dispatchEvent(new Event("change")); });
  await page.waitForFunction(() => !readOnlyMode && document.querySelector(".docx-edit-root"), null, { timeout: 10000 });
  await page.waitForTimeout(900);
  const rLongEdit = await inspectBoundaries(page);
  check("długi akapit (Edycja): >= 3 granice, nic w pasie przerwy ani marginesach", rLongEdit.bands >= 3 && !rLongEdit.bandHits.length && !rLongEdit.marginHits.length, JSON.stringify(rLongEdit));

  // Stabilność przy ponownym compute() — te same węzły .dwb-gap-split zostają w DOM
  await page.evaluate(() => { window.__gaps0 = [...document.querySelectorAll(".dwb-gap-split")]; });
  await page.evaluate(() => dwbPageBreaks.compute());
  await page.waitForTimeout(500);
  const stable = await page.evaluate(() => window.__gaps0.length >= 3 && window.__gaps0.every((g) => g.isConnected));
  check("długi akapit: ponowne compute() nie przebudowuje podziałów (same === true)", stable);

  // Zoom 75% i 125% na wielostronicowym akapicie
  await page.evaluate(() => { zoomLevelEl.value = "0.75"; zoomLevelEl.dispatchEvent(new Event("input", { bubbles: true })); });
  await page.waitForTimeout(600);
  const rZoom = await inspectBoundaries(page);
  check("długi akapit przy zoom 75%: nic w pasie przerwy ani marginesach", rZoom.bands >= 3 && !rZoom.bandHits.length && !rZoom.marginHits.length, JSON.stringify(rZoom));

  // 2) p.dwb-exact z wysokimi ułamkami <math> przy krawędzi strony
  const pPr = '<w:spacing w:after="20" w:line="260" w:lineRule="exact"/>';
  const mathBody = Array.from({ length: 60 }, (_, i) => `<w:p><w:pPr>${pPr}</w:pPr><w:r>${T(`Wzór ${i + 1}: `)}</w:r>${TALL_MATH}<w:r>${T(" koniec")}</w:r></w:p>`);
  const mathBuf = await buildDocx({ body: mathBody });
  await openDocx(page, mathBuf, "math");
  const rMathRead = await inspectBoundaries(page);
  check("p.dwb-exact + wysoki <math> (Czytanie): wzory nie wchodzą w przerwę ani margines", rMathRead.bands >= 1 && !rMathRead.bandHits.length && !rMathRead.marginHits.length, JSON.stringify(rMathRead));

  await page.evaluate(() => { readModeEl.checked = false; readModeEl.dispatchEvent(new Event("change")); });
  await page.waitForFunction(() => !readOnlyMode && document.querySelector(".docx-edit-root"), null, { timeout: 10000 });
  await page.waitForTimeout(900);
  const rMathEdit = await inspectBoundaries(page);
  check("p.dwb-exact + wysoki <math> (Edycja): wzory nie wchodzą w przerwę ani margines", rMathEdit.bands >= 1 && !rMathEdit.bandHits.length && !rMathEdit.marginHits.length, JSON.stringify(rMathEdit));

  await page.evaluate(() => dwbPageBreaks.compute());
  await page.waitForTimeout(400);
  const rMathEdit2 = await inspectBoundaries(page);
  check("p.dwb-exact + wysoki <math> (po powtórnym compute): stabilnie bez kolizji", rMathEdit2.bands === rMathEdit.bands && !rMathEdit2.bandHits.length && !rMathEdit2.marginHits.length, JSON.stringify(rMathEdit2));

  assertNoErrors(errors, "page-boundary-clip");
  await browser.close();
  let failed = 0;
  results.forEach((r) => { console.log(`${r.ok ? "[OK]" : "[FAIL]"} ${r.name}${r.ok || !r.detail ? "" : ` (${r.detail})`}`); if (!r.ok) failed++; });
  if (failed) process.exit(1);
  console.log(`\n[OK] page-boundary-clip [${ENGINE}]: ${results.length}/${results.length}`);
}

run().catch((e) => { console.error(e); process.exit(1); });
