// Strażnik geometrii podświetlenia równań matematycznych (.dwb-math-island > math):
// sprawdza w Chromium i WebKit, że podświetlenie (inline, display i w akapicie p.dwb-exact z PDF)
// pokrywa się z rzeczywistym obrysem wzoru, nie rozlewa się na całą szerokość kartki w trybie display
// i nie rozpycha interlinii p.dwb-exact.
const { createTestPage, bootApp, assertNoErrors } = require("./docx-test-helpers");

const results = [];
const check = (name, ok, detail = "") => results.push({ name, ok: !!ok, detail });

async function run() {
  const { browser, page, errors } = await createTestPage();
  await bootApp(page);

  // Zbuduj .docx z 3 równaniami: (1) inline, (2) display (oMathPara), (3) inline w p.dwb-exact (exact line spacing jak z PDF)
  await page.evaluate(async () => {
    await ensureDocLibs(true);
    const M = "http://schemas.openxmlformats.org/officeDocument/2006/math";
    const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    const fInline = mathLinearToOmml("\\frac{a^2 + b^2}{c + 1}", { display: false, fontSizePt: 12 });
    const fDisplay = mathLinearToOmml("\\lim_{n \\to \\infty} \\frac{a_n}{b_n}", { display: true, fontSizePt: 14 });
    const fExact = mathLinearToOmml("\\frac{x^2 + 1}{y - 1} = \\sqrt{z}", { display: false, fontSizePt: 12 });
    const docXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="${W}" xmlns:m="${M}">
  <w:body>
    <w:p><w:r><w:t xml:space="preserve">Wzór w linii: </w:t></w:r>${fInline}<w:r><w:t xml:space="preserve"> koniec.</w:t></w:r></w:p>
    <w:p>${fDisplay}</w:p>
    <w:p><w:pPr><w:spacing w:line="320" w:lineRule="exact"/></w:pPr><w:r><w:t xml:space="preserve">\u200B</w:t></w:r>${fExact}</w:p>
    <w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1417" w:right="1417" w:bottom="1417" w:left="1417"/></w:sectPr>
  </w:body>
</w:document>`;
    const zip = new JSZip();
    zip.file("[Content_Types].xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`);
    zip.file("_rels/.rels", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`);
    zip.file("word/document.xml", docXml);
    const bytes = await zip.generateAsync({ type: "uint8array" });
    await ingestFile(new File([bytes], "math-highlight.docx", { type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document" }));
  });

  await page.waitForFunction(() => document.querySelectorAll(".dwb-math-island > math").length === 3, null, { timeout: 10000 });
  await page.evaluate(() => { readModeEl.checked = false; readModeEl.dispatchEvent(new Event("change")); });
  await page.waitForTimeout(200);

  const geom = await page.evaluate(() => {
    const unionLeaves = (mathEl) => {
      const leaves = [...mathEl.querySelectorAll("mi, mn, mo, mtext, ms")];
      let l = Infinity, t = Infinity, r = -Infinity, b = -Infinity;
      for (const el of leaves) {
        const rc = el.getBoundingClientRect();
        if (rc.width <= 0 && rc.height <= 0) continue;
        l = Math.min(l, rc.left); t = Math.min(t, rc.top);
        r = Math.max(r, rc.right); b = Math.max(b, rc.bottom);
      }
      return { left: l, top: t, right: r, bottom: b, width: r - l, height: b - t };
    };
    const isls = [...document.querySelectorAll(".dwb-math-island")];
    return isls.map((isl) => {
      const p = isl.closest("p");
      const m = isl.querySelector("math");
      const pr = p.getBoundingClientRect();
      const ir = isl.getBoundingClientRect();
      const mr = m.getBoundingClientRect();
      const lr = unionLeaves(m);
      return {
        isDisplay: isl.classList.contains("is-display"),
        isExact: p.classList.contains("dwb-exact"),
        pH: Math.round(pr.height),
        pW: Math.round(pr.width),
        islRect: { w: Math.round(ir.width), h: Math.round(ir.height), t: Math.round(ir.top), b: Math.round(ir.bottom) },
        mathRect: { w: Math.round(mr.width), h: Math.round(mr.height), t: Math.round(mr.top), b: Math.round(mr.bottom), l: Math.round(mr.left), r: Math.round(mr.right) },
        leavesRect: { w: Math.round(lr.width), h: Math.round(lr.height), t: Math.round(lr.top), b: Math.round(lr.bottom), l: Math.round(lr.left), r: Math.round(lr.right) },
      };
    });
  });

  for (let idx = 0; idx < geom.length; idx++) {
    const g = geom[idx];
    const tag = g.isDisplay ? "display" : g.isExact ? "exact" : "inline";
    // <math> musi dokładnie obejmować wszystkie swoje znaki i nie być dużo szersze/wyższe od nich
    const coversLeaves = g.mathRect.l <= g.leavesRect.l + 2 && g.mathRect.r >= g.leavesRect.r - 2
      && g.mathRect.t <= g.leavesRect.t + 2 && g.mathRect.b >= g.leavesRect.b - 2;
    const tightWidth = Math.abs(g.mathRect.w - g.leavesRect.w) <= 14;
    const tightHeight = Math.abs(g.mathRect.h - g.leavesRect.h) <= 16;
    check(`[${tag}] prostokąt <math> dokładnie opina wizualny obrys wzoru`, coversLeaves && tightWidth && tightHeight, JSON.stringify(g));
    if (g.isDisplay) {
      check("[display] podświetlenie <math> nie rozlewa się na całą szerokość strony", g.mathRect.w < g.pW * 0.6, JSON.stringify(g));
    }
    if (g.isExact) {
      // 320 twipów = 16 pt ≈ 21,3 px; akapit exact nie może się rozpychać do wysokości ułamka
      check("[exact] wysokość akapitu p.dwb-exact nie jest rozpychana przez równanie", g.pH <= 26, JSON.stringify(g));
    }
  }

  // Klik w <math> w akapicie p.dwb-exact otwiera edytor równań i zapala klasę .is-on na <math>
  const exactMath = page.locator("p.dwb-exact .dwb-math-island > math").first();
  await exactMath.click();
  await page.waitForSelector(".math-input", { timeout: 5000 });
  const activeOn = await exactMath.evaluate((el) => el.classList.contains("is-on"));
  check("klik w równanie p.dwb-exact otwiera edytor i podświetla <math> (.is-on)", activeOn);
  await page.click(".math-cancel");
  const activeOff = await exactMath.evaluate((el) => !el.classList.contains("is-on"));
  check("zamknięcie edytora zdejmuje podświetlenie .is-on", activeOff);

  assertNoErrors(errors, "math-highlight");
  await browser.close();
  let failed = 0;
  results.forEach((r) => { console.log(`${r.ok ? "[OK]" : "[FAIL]"} ${r.name}${r.ok || !r.detail ? "" : ` (${r.detail})`}`); if (!r.ok) failed++; });
  if (failed) process.exit(1);
  console.log(`\n[OK] math-highlight: ${results.length}/${results.length}`);
}

run().catch((e) => { console.error(e); process.exit(1); });
