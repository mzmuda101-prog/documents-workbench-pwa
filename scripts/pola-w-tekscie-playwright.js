// pola-w-tekscie-playwright.js — pola {{...}} wypełniane prosto w tekście (app/field-fill.js)
// i litery wpisane w trakcie Cofnij / Ponów (app/undo.js).
// ENGINE=webkit — Safari. Test czeka na stan, nie na czas.

const fs = require("fs");
const os = require("os");
const path = require("path");
const { createTestPage, bootApp, loadDocxFile, assertNoErrors } = require("./docx-test-helpers");

const ENGINE = process.env.ENGINE === "webkit" ? "webkit" : "chromium";
const OUT = process.env.OUT || ""; // folder na zrzuty i zapisany plik (dowód, walidacja)
const FILE = path.join(OUT || os.tmpdir(), `pola-${ENGINE}-${process.pid}.docx`);
let MOD = "Control";
let failed = 0;
const check = (name, ok, detail) => {
  if (!ok) failed++;
  console.log(ok ? "PASS" : "FAIL", name, ok ? "" : `— ${JSON.stringify(detail)}`);
};

const run = (text, rpr = "") => `<w:r>${rpr ? `<w:rPr>${rpr}</w:rPr>` : ""}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const RED = '<w:b/><w:color w:val="C00000"/><w:sz w:val="28"/>';
// pole „Adresat” pocięte na trzy fragmenty o różnym wyglądzie, tuż za zwykłym tekstem
const BODY = [
  `<w:p>${run("Dla:")}${run("{{Adre", RED)}${run("sat", "<w:i/>")}${run("}}")}${run(" i {{Miasto}} koniec.")}</w:p>`,
  `<w:p>${run("Zwykły akapit.")}</w:p>`,
  `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid><w:tr>${["Suma {{Kwota}}", "obok"].map((x) => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p>${run(x)}</w:p></w:tc>`).join("")}</w:tr></w:tbl>`,
  `<w:p>${run("Punkt {{Punkt}}")}</w:p>`,
  `<w:p>${run("Podstawa")}<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteReference w:id="1"/></w:r></w:p>`,
  `<w:p>${run("Kaucja płatna z góry.")}</w:p>`,
].join("");

// hf: treść nagłówka i stopki jako XML (z wyglądem); bez niej zwykły tekst
async function makeFile(page, body = BODY, hf = null, file = FILE) {
  const b64 = await page.evaluate(async ({ body, hf }) => {
    await ensureDocLibs(false);
    const zip = await JSZip.loadAsync(await (await fetch("docs/samples/notes-sample.docx")).arrayBuffer());
    const doc = await zip.file("word/document.xml").async("string");
    zip.file("word/document.xml", doc.replace(/(<w:body>)[\s\S]*(<w:sectPr>)/, `$1${body}$2`));
    const notes = await zip.file("word/footnotes.xml").async("string");
    zip.file("word/footnotes.xml", notes.replace(" Brak ujęcia zakupu w Planie nie oznacza odmowy.", " Zobacz {{Akt}}."));
    const raw = await zip.generateAsync({ type: "uint8array" });
    const { bytes } = await buildPatchedDocx(raw, [{ op: "headerFooter", lang: "pl", total: 1, header: { text: "Firma {{Firma}}", align: "left" }, footer: { text: "Stopka {{Stopka}}", align: "left" }, number: { fmt: null, align: "center", numFmt: "decimal", start: null }, firstDifferent: false, section: 0, linked: false, evenOdd: false, even: { header: { text: "", align: "left" }, footer: { text: "", align: "left" } } }]);
    let out = bytes;
    if (hf) {
      const z = await JSZip.loadAsync(bytes);
      for (const f of Object.keys(z.files).filter((n) => /^word\/(header|footer)\d*\.xml$/.test(n))) {
        const x = await z.file(f).async("string");
        const inner = x.includes("{{Firma}}") ? hf.header : x.includes("{{Stopka}}") ? hf.footer : "";
        if (inner) z.file(f, x.replace(/<w:p[ >][\s\S]*<\/w:p>/, inner));
      }
      out = await z.generateAsync({ type: "uint8array" });
    }
    let s = "";
    out.forEach((b) => { s += String.fromCharCode(b); });
    return btoa(s);
  }, { body, hf });
  fs.writeFileSync(file, Buffer.from(b64, "base64"));
}

const idle = (page) => page.waitForFunction(() => document.getElementById("loadingOverlay")?.classList.contains("hidden")
  && !inlineLocksPending && !inlineStructuralPending && !typingHeld() && !dwbUndo.isBusy(), null, { timeout: 20000 });
async function open(page, file = FILE) {
  await loadDocxFile(page, file);
  await page.evaluate(() => appFrame.setReadOnly(false));
  await page.waitForSelector(".docx-edit-root .docx-editable-p");
  await idle(page);
}
const sel = (page) => page.evaluate(() => getSelection().toString().replace(/\uFEFF/g, ""));
const waitSel = async (page, want) => {
  await page.waitForFunction((w) => getSelection().toString().replace(/\uFEFF/g, "") === w, want, { timeout: 4000 }).catch(() => {});
  return (await sel(page)) === want;
};
const para = (page, needle) => page.evaluate((n) => [...document.querySelectorAll(".docx-preview-host .docx-editable-p")].map((p) => p.textContent.replace(/\uFEFF/g, "")).find((s) => s.includes(n)) || "", needle);
// środek litery `letter` w pierwszym wystąpieniu `text` (na ekranie)
const spot = (page, text, letter) => page.evaluate(({ text, letter }) => {
  const p = [...document.querySelectorAll(".docx-preview-host p, .docx-preview-host header p, .docx-preview-host footer p")].find((q) => q.textContent.includes(text));
  p.scrollIntoView({ block: "center" });
  let i = p.textContent.indexOf(text) + letter;
  const w = document.createTreeWalker(p, NodeFilter.SHOW_TEXT);
  for (let n = w.nextNode(); n; n = w.nextNode()) {
    if (i < n.length) { const r = document.createRange(); r.setStart(n, i); r.setEnd(n, i + 1); const b = r.getBoundingClientRect(); return { x: b.left + b.width / 2, y: b.top + b.height / 2 }; }
    i -= n.length;
  }
  return null;
}, { text, letter });
// czeka, aż widok stanie (zamykany panel, przewijanie): dwa razy z rzędu to samo miejsce
const point = async (page, text, letter = 4) => {
  let was = await spot(page, text, letter);
  for (let i = 0; i < 50; i++) {
    const now = await spot(page, text, letter);
    if (now.x === was.x && now.y === was.y) return now;
    was = now;
  }
  return was;
};
const click = async (page, text, letter, opts) => { const c = await point(page, text, letter); await page.mouse.click(c.x, c.y, opts); };
const tap = async (page, text, letter) => { const c = await point(page, text, letter); await page.touchscreen.tap(c.x, c.y); };
// nowy krok kliknięcia: bez tego drugi klik zaraz po pierwszym byłby dwuklikiem
const singleClickGap = (page) => page.waitForTimeout(600);
const undo = async (page) => { await page.keyboard.press(`${MOD}+z`); await idle(page); };
const styleOf = (page, text) => page.evaluate((x) => {
  const w = document.createTreeWalker(document.querySelector(".docx-preview-host"), NodeFilter.SHOW_TEXT);
  for (let n = w.nextNode(); n; n = w.nextNode()) if (n.data.includes(x)) { const c = getComputedStyle(n.parentElement); return `${c.fontWeight >= 600} ${c.color} ${c.fontStyle}`; }
  return null;
}, text);
const savedXml = (page) => page.evaluate(async () => {
  const zip = await JSZip.loadAsync(await dwbTrack.bytesForDisk(await buildDocumentForSave()));
  const out = {};
  for (const f of Object.keys(zip.files).filter((n) => /^word\/(document|header\d*|footer\d*|footnotes)\.xml$/.test(n))) out[f] = await zip.file(f).async("string");
  return out;
});

async function desktop() {
  const { browser, page, errors } = await createTestPage(undefined, { engine: ENGINE });
  await bootApp(page);
  MOD = (await page.evaluate(() => dwbShortcuts.isApple)) ? "Meta" : "Control";
  await makeFile(page);
  await open(page);

  // ── klik, drugi klik, dwuklik, przeciąganie ─────────────────────────────────
  await click(page, "{{Adresat}}");
  check("klik zaznacza całe pole z klamrami (pocięte na 3 fragmenty)", await waitSel(page, "{{Adresat}}"), await sel(page));
  check("bez paska formatowania nad polem", await page.evaluate(() => !dwbMiniBar.isShown()), "");
  if (OUT) await page.screenshot({ path: path.join(OUT, `komputer-${ENGINE}-pole.png`) });
  await singleClickGap(page);
  await click(page, "{{Adresat}}");
  const inside = await page.evaluate(() => { const s = getSelection(); return s.isCollapsed && getCaretOffset(docCaretParagraph(document.activeElement)); });
  check("drugi klik stawia kursor w środku pola", inside > 6 && inside < 15, inside);
  await click(page, "koniec");
  await singleClickGap(page);
  const w = await point(page, "{{Miasto}}", 4);
  await page.mouse.dblclick(w.x, w.y);
  check("dwuklik zaznacza słowo", (await sel(page)).trim() === "Miasto", await sel(page));
  await click(page, "koniec");
  await singleClickGap(page);
  const a = await point(page, "{{Miasto}}", 3), b = await point(page, "{{Miasto}}", 6);
  await page.mouse.move(Math.round(a.x), Math.round(a.y));
  await page.mouse.down();
  for (let x = Math.round(a.x); x <= Math.round(b.x); x++) await page.mouse.move(x, Math.round(a.y)); // co piksel, jak prawdziwa mysz (ułamki gubią zaznaczenie w Chromium)
  await page.mouse.up();
  const dragged = await sel(page);
  check("przeciąganie zaznacza fragment pola", dragged.length >= 2 && dragged.length <= 4 && "Miasto".includes(dragged), dragged);

  // ── pisanie, format, Cofnij jednym krokiem ──────────────────────────────────
  await singleClickGap(page);
  await click(page, "{{Adresat}}");
  await waitSel(page, "{{Adresat}}");
  await page.keyboard.type("Jan Kos");
  check("tekst zastępuje pole", (await para(page, "Dla:")) === "Dla:Jan Kos i {{Miasto}} koniec.", await para(page, "Dla:"));
  check("format pierwszego znaku pola", (await styleOf(page, "Kos")) === "true rgb(192, 0, 0) normal", await styleOf(page, "Kos"));
  await undo(page);
  check("Cofnij przywraca pole jednym krokiem", (await para(page, "Dla:")) === "Dla:{{Adresat}} i {{Miasto}} koniec.", await para(page, "Dla:"));

  // ── Tab ─────────────────────────────────────────────────────────────────────
  await click(page, "{{Adresat}}");
  await waitSel(page, "{{Adresat}}");
  await page.keyboard.press("Tab");
  check("Tab: następne pole", (await sel(page)) === "{{Miasto}}", await sel(page));
  await page.keyboard.press("Shift+Tab");
  check("Shift+Tab: poprzednie pole", (await sel(page)) === "{{Adresat}}", await sel(page));
  // e-mail + Tab: adres staje się linkiem jak dotąd, a Tab dalej prowadzi do następnego pola
  await page.keyboard.type("a@firma.pl");
  await page.keyboard.press("Tab");
  check("e-mail w polu + Tab: link i następne pole", (await sel(page)) === "{{Miasto}}" && await page.evaluate(() => !!document.querySelector('.docx-editable-p a[href="mailto:a@firma.pl"]')), await sel(page));
  await undo(page);
  await undo(page);
  await click(page, "{{Adresat}}");
  await waitSel(page, "{{Adresat}}");
  if (ENGINE === "chromium") { // litery składane (klawisz martwy, klawiatura Androida)
    const cdp = await page.context().newCDPSession(page);
    await cdp.send("Input.imeSetComposition", { text: "Ż", selectionStart: 1, selectionEnd: 1 });
    await cdp.send("Input.insertText", { text: "Żak" });
    check("składanie liter zastępuje pole i trzyma format", (await para(page, "Dla:")).startsWith("Dla:Żak i ") && (await styleOf(page, "Żak")) === "true rgb(192, 0, 0) normal", [await para(page, "Dla:"), await styleOf(page, "Żak")]);
    await undo(page);
    await click(page, "{{Adresat}}");
    await waitSel(page, "{{Adresat}}");
  }
  await page.keyboard.type("Anna");
  await page.keyboard.press("Tab");
  check("Tab po wypełnieniu: następne pole", (await sel(page)) === "{{Miasto}}", await sel(page));
  await page.keyboard.type("Gdynia");
  await undo(page);
  check("każde pole to osobny krok Cofnij", (await para(page, "Dla:")) === "Dla:Anna i {{Miasto}} koniec.", await para(page, "Dla:"));
  await click(page, "{{Miasto}}");
  await page.keyboard.press("Tab");
  check("Tab wchodzi do pola w tabeli", (await sel(page)) === "{{Kwota}}", await sel(page));
  await page.keyboard.type("5 zł");
  await page.keyboard.press("Tab");
  check("w tabeli Tab po wypełnieniu = następna komórka", (await para(page, "Suma")) === "Suma 5 zł" && (await sel(page)) === "obok", [await para(page, "Suma"), await sel(page)]);

  // lista: po wypełnieniu Tab zmienia poziom, z zaznaczonego pola idzie dalej
  await click(page, "Punkt {{", 2);
  await page.evaluate(() => composeUi.applyList("bullet"));
  await idle(page);
  await click(page, "{{Punkt}}");
  await waitSel(page, "{{Punkt}}");
  await page.keyboard.type("Raz");
  await page.keyboard.press("Tab");
  await idle(page);
  const li = await page.evaluate(() => { const p = [...document.querySelectorAll(".docx-editable-p")].find((q) => q.textContent.includes("Punkt ")); return `${p.textContent.replace(/\uFEFF/g, "")}|${getListLevelFromDom(p)}`; });
  check("na liście Tab po wypełnieniu = poziom niżej", li === "Punkt Raz|1", li);

  // ── przypis, panel ──────────────────────────────────────────────────────────
  await page.evaluate(async () => { dwbShortcuts.openToolPanel("panel-placeholders"); await ensureLazyFeature("placeholders"); await runPlaceholderScan(); });
  const names = () => page.evaluate(() => [...document.querySelectorAll("#phForm input")].map((i) => i.dataset.phName).join());
  check("panel „Pola” widzi to, co zostało w tekście", (await names()) === "Akt,Firma,Miasto,Stopka", await names());
  await page.fill('#phForm input[data-ph-name="Miasto"]', "Sopot");
  await click(page, "{{Akt}}");
  check("przypis: klik zaznacza pole", await waitSel(page, "{{Akt}}"), await sel(page));
  await page.keyboard.type("ustawa");
  await page.waitForFunction(() => !document.querySelector('#phForm input[data-ph-name="Akt"]'), null, { timeout: 8000 }).catch(() => {});
  check("panel idzie za tekstem, wpisane wartości zostają", (await names()) === "Firma,Miasto,Stopka" && (await page.inputValue('#phForm input[data-ph-name="Miasto"]')) === "Sopot", await names());
  await page.evaluate(() => setSidebarOpen(false));

  // ── nagłówek i stopka (okienko) ─────────────────────────────────────────────
  await click(page, "{{Firma}}");
  await page.waitForSelector(".compose-pop-hf .hf-h");
  const hfSel = () => page.evaluate(() => { const i = document.activeElement; return i.value?.slice(i.selectionStart, i.selectionEnd); });
  check("nagłówek: klik w pole otwiera okienko z zaznaczonym polem", (await hfSel()) === "{{Firma}}", await hfSel());
  await page.keyboard.type("ACME");
  await page.locator(".compose-pop-hf .hf-f").click({ position: { x: 90, y: 12 } });
  check("stopka: klik w okienku zaznacza pole", (await hfSel()) === "{{Stopka}}", await hfSel());
  await page.keyboard.type("str.");
  await page.click(".compose-pop-hf .lf-ok");
  await page.waitForFunction(() => document.querySelector(".docx-preview-host section.docx > header")?.textContent.includes("ACME"), null, { timeout: 15000 });
  await idle(page);

  // ── zapis ───────────────────────────────────────────────────────────────────
  await click(page, "{{Miasto}}");
  await waitSel(page, "{{Miasto}}");
  await page.evaluate(() => { const d = new DataTransfer(); d.setData("text/plain", "Gdynia"); document.activeElement.dispatchEvent(new ClipboardEvent("paste", { clipboardData: d, bubbles: true, cancelable: true })); });
  await idle(page);
  check("wklejenie zastępuje pole", (await para(page, "Dla:")) === "Dla:Anna i Gdynia koniec.", await para(page, "Dla:"));
  const xml = await savedXml(page);
  const all = Object.values(xml).join("");
  check("w pliku nie zostają klamry", !/[{}]{2}/.test(all) && /ACME/.test(all) && /ustawa/.test(all), Object.keys(xml));
  check("w pliku format pola", /<w:rPr>(?:(?!<\/w:rPr>).)*<w:b\/>(?:(?!<\/w:rPr>).)*C00000(?:(?!<\/w:rPr>).)*<\/w:rPr><w:t[^>]*>Anna</.test(xml["word/document.xml"]), xml["word/document.xml"].slice(0, 900));
  if (OUT) {
    const b64 = await page.evaluate(async () => { let s = ""; new Uint8Array(await buildDocumentForSave()).forEach((x) => { s += String.fromCharCode(x); }); return btoa(s); });
    fs.writeFileSync(path.join(OUT, `wypelniony-${ENGINE}.docx`), Buffer.from(b64, "base64"));
  }

  // ── litery w trakcie Cofnij / Ponów na spowolnionej aplikacji ───────────────
  await click(page, "Kaucja", 3);
  await page.evaluate(() => applyDocumentEdit({ op: "replace", find: "Kaucja", replace: "Depozyt", scope: "all" }));
  await idle(page);
  await page.evaluate(() => {
    const real = window.changedParagraphIndices;
    window.changedParagraphIndices = async (...x) => { window.__slow = (window.__slow || 0) + 1; await new Promise((r) => setTimeout(r, 500)); return real(...x); };
  });
  const busyType = async (key, text) => {
    await page.keyboard.press(key);
    await page.keyboard.type(text);
    const during = await page.evaluate(() => dwbUndo.isBusy());
    await idle(page);
    return during;
  };
  const u = await busyType(`${MOD}+z`, "UU");
  const t1 = await para(page, "płatna");
  check("litery w trakcie Cofnij zostają", u && /UU/.test(t1) && /Kaucja/.test(t1.replace("UU", "")), [u, t1]);
  await undo(page);
  check("…i mają własny krok Cofnij", (await para(page, "płatna")) === "Kaucja płatna z góry.", await para(page, "płatna"));
  await page.evaluate(() => applyDocumentEdit({ op: "replace", find: "Kaucja", replace: "Depozyt", scope: "all" }));
  await idle(page);
  await click(page, "Depozyt", 3);
  await undo(page);
  await click(page, "Kaucja", 3);
  const r = await busyType(`${MOD}+Shift+z`, "ZZ");
  const t2 = await para(page, "płatna");
  check("litery w trakcie Ponów zostają", r && /ZZ/.test(t2) && /Depozyt/.test(t2.replace("ZZ", "")), [r, t2]);
  await undo(page);
  check("…i mają własny krok Cofnij (Ponów)", (await para(page, "płatna")) === "Depozyt płatna z góry.", await para(page, "płatna"));

  // ── Sugerowanie: wypełnienie to propozycja ──────────────────────────────────
  await page.reload(); // czysta apka: ten sam plik otwarty drugi raz wróciłby do swojej karty
  await bootApp(page);
  await open(page);
  await page.evaluate(async () => { localStorage.setItem("dwb-comment-author", "Test"); await dwbTrack.resume({ baseline: originalFileBytes, author: "Test" }); });
  await click(page, "{{Miasto}}");
  await waitSel(page, "{{Miasto}}");
  await page.keyboard.type("Hel");
  const sug = (await savedXml(page))["word/document.xml"];
  const plain = (keep) => sug.replace(new RegExp(`<w:${keep === "ins" ? "del" : "ins"} [\\s\\S]*?</w:${keep === "ins" ? "del" : "ins"}>`, "g"), "").replace(/<[^>]+>/g, "");
  check("Sugerowanie: Akceptuj daje wartość, Odrzuć pole", plain("ins").includes(" i Hel koniec") && plain("del").includes(" i {{Miasto}} koniec"), [plain("ins").slice(0, 80), plain("del").slice(0, 80)]);

  assertNoErrors(errors, "pola w tekście");
  await browser.close();
}

// Poprawki po recenzji PR #39: tabela, kroki Cofnij, panel w trakcie pisania, nagłówek, polskie nazwy pól
async function review() {
  const { browser, page, errors } = await createTestPage(undefined, { engine: ENGINE });
  await bootApp(page);
  MOD = (await page.evaluate(() => dwbShortcuts.isApple)) ? "Meta" : "Control";
  const file = FILE.replace(".docx", "-2.docx");
  const cell = (x) => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p>${run(x)}</w:p></w:tc>`;
  const body = [
    `<w:p>${run("Dla: {{Miasto}} koniec. {{Drugie}}")}</w:p>`,
    `<w:p>${run("Osoba: {{Imię i ")}${run("nazwisko}}", RED)}${run(" oraz {{Żona}}.")}</w:p>`,
    `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid><w:tr>${cell("{{Kwota}}")}${cell("obok")}</w:tr><w:tr>${cell("dol")}${cell("{{Rog}}")}</w:tr></w:tbl>`,
    ...Array.from({ length: 40 }, (_, i) => `<w:p>${run(`Akapit ${i}.`)}</w:p>`),
  ].join("");
  const page1 = ["begin", "", "separate", "1", "end"].map((x) => `<w:r><w:rPr><w:i/></w:rPr>${x === "" ? '<w:instrText xml:space="preserve"> PAGE </w:instrText>' : x === "1" ? "<w:t>1</w:t>" : `<w:fldChar w:fldCharType="${x}"/>`}</w:r>`).join("");
  await makeFile(page, body, {
    header: `<w:p><w:pPr><w:spacing w:after="240"/></w:pPr>${run("Firma ", "<w:i/>")}${run("{{Fir", RED)}${run("ma}}", "<w:u w:val=\"single\"/>")}${run(" sp. z o.o., {{NIP}}", '<w:color w:val="00B050"/>')}</w:p><w:p>${run("Drugi wiersz", "<w:b/>")}</w:p>`,
    footer: `<w:p>${run("Stopka ", "<w:b/>")}${run("{{Stopka}}", RED)}</w:p><w:p><w:pPr><w:jc w:val="right"/></w:pPr>${page1}</w:p>`,
  }, file);
  await open(page, file);
  if (!OUT) fs.rmSync(file, { force: true });

  // ── tabela: Tab chodzi po komórkach także tam, gdzie jest samo pole ─────────
  await click(page, "obok", 1);
  await page.keyboard.press("Shift+Tab");
  const cellSel = await sel(page);
  await page.keyboard.press("Tab");
  check("Tab z komórki z samym polem = następna komórka", cellSel === "{{Kwota}}" && (await sel(page)) === "obok", [cellSel, await sel(page)]);
  await click(page, "dol", 1);
  await page.keyboard.press("Tab");
  await page.keyboard.press("Tab");
  await idle(page);
  const rows = await page.evaluate(() => document.querySelectorAll(".docx-preview-host table tr").length);
  check("Tab w ostatniej komórce z samym polem dodaje wiersz", rows === 3, rows);
  await undo(page);

  // ── Cofnij: po przerwie w pisaniu to już następny krok ──────────────────────
  await click(page, "{{Miasto}}");
  await waitSel(page, "{{Miasto}}");
  await page.keyboard.type("Hel");
  await page.waitForTimeout(1700); // przerwa dłuższa niż krok „Pisanie” (1,5 s)
  await page.keyboard.type(" Raz.");
  await undo(page);
  check("Cofnij po wypełnieniu zabiera tylko ostatni dopisek", (await para(page, "Dla:")).startsWith("Dla: Hel koniec."), await para(page, "Dla:"));
  await undo(page);
  check("…a następne przywraca pole", (await para(page, "Dla:")).startsWith("Dla: {{Miasto}} koniec."), await para(page, "Dla:"));
  await click(page, "{{Miasto}}");
  await waitSel(page, "{{Miasto}}");
  await page.keyboard.type("Hel");
  await page.keyboard.press("Tab");
  await page.keyboard.press("Backspace");
  await undo(page);
  check("skasowane pole to osobny krok Cofnij", (await para(page, "Dla:")) === "Dla: Hel koniec. {{Drugie}}", await para(page, "Dla:"));

  // ── nazwy z polskimi literami i spacją ──────────────────────────────────────
  const LONG = "{{Imię i nazwisko}}";
  await click(page, LONG, 5);
  check("pole ze spacją i polskimi literami: klik zaznacza całe", await waitSel(page, LONG), await sel(page));
  await page.keyboard.press("Tab");
  check("Tab do pola z polską literą na początku", (await sel(page)) === "{{Żona}}", await sel(page));
  const merged = await page.evaluate(async () => {
    await ensureLazyFeature("placeholders");
    mailMergeData = mmTableFromRows([["Imię i nazwisko", "ŻONA", "Kwota"], ["Żaneta Łoś", "Ewa", "5"]], "dane.csv");
    const { map, missing } = await mmMatch();
    const texts = await extractParagraphTextsFromDocx(await mmMergeOne(originalFileBytes, mmValuesForRow(mailMergeData.rows[0], map)));
    return { missing, text: texts.find((x) => x.startsWith("Osoba")), kwota: texts.includes("5") };
  });
  check("korespondencja seryjna wypełnia te pola", merged.text === "Osoba: Żaneta Łoś oraz Ewa." && merged.kwota && !merged.missing.some((x) => /Imię|Żona|Kwota/.test(x)), merged);
  const scan = await page.evaluate(() => {
    const names = (x) => scanPlaceholdersInText(x).map((h) => h.name);
    return { old: names("{{imie}} {{ a.b-c_1 }} {{}} {{a:b}} {{a,b}} {{ }}"), hard: names("{{Imię i\u00a0nazwisko}}"), insert: ["Imię i nazwisko", "{{ Żona }}", "a:b", " "].map(normalizePlaceholderName) };
  });
  check("dotychczasowe nazwy bez zmian, twarda spacja jak zwykła", scan.old.join() === "imie,a.b-c_1" && scan.hard[0] === "Imię i nazwisko" && scan.insert.join() === "Imię i nazwisko,Żona,,", scan);

  // ── panel: odświeżenie listy nie zabiera fokusu w trakcie pisania ───────────
  await page.evaluate(async () => { dwbShortcuts.openToolPanel("panel-placeholders"); await ensureLazyFeature("placeholders"); await runPlaceholderScan(); });
  await click(page, "{{Kwota}}");
  await waitSel(page, "{{Kwota}}");
  await page.keyboard.type("7");
  await page.click('#phForm input[data-ph-name="Firma"]');
  await page.keyboard.type("ACME Budownictwo", { delay: 90 }); // dłużej niż opóźnienie odświeżenia (0,5 s)
  const typed = await page.inputValue('#phForm input[data-ph-name="Firma"]');
  check("panel: litery wpisywane w trakcie odświeżania zostają", typed === "ACME Budownictwo", typed);
  await page.click("#phInsertName");
  await page.waitForFunction(() => !document.querySelector('#phForm input[data-ph-name="Kwota"]'), null, { timeout: 8000 }).catch(() => {});
  const after = await page.evaluate(() => ({ kwota: !!document.querySelector('#phForm input[data-ph-name="Kwota"]'), firma: /** @type {any} */ (document.querySelector('#phForm input[data-ph-name="Firma"]')).value }));
  check("panel: po wyjściu z pola lista się odświeża, wartość zostaje", !after.kwota && after.firma === "ACME Budownictwo", after);
  await page.fill('#phForm input[data-ph-name="Imię i nazwisko"]', "Jan Łoś").catch(() => {});
  await page.fill('#phForm input[data-ph-name="Firma"]', "");
  await page.click("#phFillBtn");
  await page.waitForFunction(() => [...document.querySelectorAll(".docx-editable-p")].some((p) => p.textContent.includes("Jan Łoś")), null, { timeout: 8000 }).catch(() => {});
  await idle(page);
  check("panel wypełnia pole z polskimi literami i spacją", (await para(page, "Osoba")) === "Osoba: Jan Łoś oraz {{Żona}}.", await para(page, "Osoba"));
  await page.evaluate(() => setSidebarOpen(false));

  // ── nagłówek: przewijanie nie zamyka okienka, wygląd zostaje ────────────────
  const scroll = () => page.evaluate(() => new Promise((r) => { docViewportEl.addEventListener("scroll", () => requestAnimationFrame(r), { once: true }); docViewportEl.scrollTop += 120; }));
  const header = () => page.evaluate(() => /** @type {any} */ (document.querySelector(".compose-pop-hf .hf-h"))?.value ?? null);
  await click(page, "{{Firma}}");
  await page.waitForSelector(".compose-pop-hf .hf-h");
  await scroll(); // przewijanie z bezwładem kończy się już po otwarciu okienka
  check("nagłówek: przewinięcie tuż po otwarciu nie zamyka okienka", (await header()) !== null, await header());
  if ((await header()) !== null) await page.keyboard.type("ACME");
  await page.evaluate(() => docCanvasEl.dispatchEvent(new PointerEvent("pointerdown", { pointerType: "touch", isPrimary: true, bubbles: true }))); // palec na dokumencie
  await scroll();
  check("nagłówek: przewinięcie dokumentu nie wyrzuca wpisanego tekstu", (await header()) === "Firma ACME sp. z o.o., {{NIP}}", await header());
  if (OUT) await page.screenshot({ path: path.join(OUT, `komputer-${ENGINE}-naglowek.png`) });
  if ((await header()) !== null) {
    await page.click(".compose-pop-hf .lf-ok");
    await page.waitForFunction(() => document.querySelector(".docx-preview-host section.docx > header")?.textContent.includes("ACME"), null, { timeout: 15000 });
    await idle(page);
  }
  const partOf = async (needle) => (Object.entries(await savedXml(page)).find(([f, x]) => /header|footer/.test(f) && x.includes(needle)) || ["", ""])[1];
  // przebiegi jako „tekst|cechy”
  const looks = (xml) => [...xml.matchAll(/<w:r>(?:<w:rPr>(.*?)<\/w:rPr>)?((?:(?!<\/w:r>).)*)<\/w:r>/gs)].map((m) => [m[2].replace(/<[^>]+>/g, ""), (m[1] || "").match(/<w:(b|i|u|color)\b[^>]*>/g)?.map((x) => x.replace(/<w:|w:val=|[/">]/g, "").trim()).join("+") || ""].join("|")).filter((x) => !x.startsWith("|"));
  const h = await partOf("Drugi wiersz");
  check("nagłówek: pole bierze swój wygląd, reszta tekstu zostaje", looks(h).join(" / ") === "Firma |i / ACME|b+color C00000 /  sp. z o.o., {{NIP}}|color 00B050 / Drugi wiersz|b" && /w:after="240"/.test(h), looks(h));
  const f = await partOf("{{Stopka}}");
  check("nietknięta stopka i numer strony bez zmian", looks(f).join(" / ") === "Stopka |b / {{Stopka}}|b+color C00000 /  PAGE |i / 1|i", looks(f));
  await click(page, "{{Stopka}}");
  await page.waitForSelector(".compose-pop-hf .hf-f");
  await page.keyboard.type("Gdynia");
  await page.click(".compose-pop-hf .lf-ok");
  await page.waitForFunction(() => document.querySelector(".docx-preview-host section.docx > footer")?.textContent.includes("Gdynia"), null, { timeout: 15000 }).catch(() => {});
  await idle(page);
  const f2 = await partOf("Gdynia");
  check("stopka: wypełnione pole i numer strony zachowują wygląd", looks(f2).join(" / ") === "Stopka |b / Gdynia|b+color C00000 /  PAGE |i / 1|i" && /w:val="right"/.test(f2), looks(f2));
  await click(page, "{{NIP}}");
  await page.waitForSelector(".compose-pop-hf .hf-h");
  await click(page, "Akapit 3.", 2);
  check("nagłówek: klik obok dalej zamyka okienko", (await header()) === null, await header());
  const split = await page.evaluate(() => typeof composeFieldValues === "function" && [
    ["{{A}} {{B}}", "Jan Kos {{B}}"], ["{{A}}{{B}}", "Jan{{B}}"], ["{{A b}} {{B}}", "{{A b}} Jan"], ["x {{A}} y", "x  y"], ["x {{A}} y", "z {{A}} y"],
  ].map(([was, now]) => composeFieldValues(was, now)?.join("|") ?? null));
  check("podział nowego tekstu na wartości pól", JSON.stringify(split) === JSON.stringify(["Jan Kos|{{B}}", "Jan|{{B}}", "{{A b}}|Jan", "", null]), split);

  assertNoErrors(errors, "poprawki po recenzji");
  await browser.close();
}

async function touch(name, viewport) {
  const { browser, page, errors } = await createTestPage(viewport, { engine: ENGINE, context: { hasTouch: true, isMobile: true, deviceScaleFactor: 2 } });
  await bootApp(page);
  await open(page);
  await page.waitForFunction(() => typeof dwbTouch !== "undefined");
  await tap(page, "{{Miasto}}");
  check(`${name}: stuknięcie zaznacza pole`, await waitSel(page, "{{Miasto}}"), await sel(page));
  const st = await page.evaluate(() => { const b = getSelection().getRangeAt(0).getBoundingClientRect(); return { focus: document.activeElement?.isContentEditable, x: scrollX, y: scrollY, top: b.top, bottom: b.bottom, h: innerHeight, wide: document.documentElement.scrollWidth - innerWidth }; });
  check(`${name}: fokus w tekście (klawiatura), pole widać, strona stoi`, st.focus && !st.x && !st.y && st.top > 0 && st.bottom < st.h && st.wide <= 0, st);
  if (OUT) await page.screenshot({ path: path.join(OUT, `${name}-${ENGINE}-pole.png`) });
  const before = await page.evaluate(() => docViewportEl.scrollTop);
  await singleClickGap(page);
  const c = await page.evaluate(() => { const b = getSelection().getRangeAt(0).getClientRects()[0]; return { x: b.left + b.width / 2, y: b.top + b.height / 2 }; });
  // prawdziwy iOS po stuknięciu w zaznaczenie wysyła samo „pointerdown” (bez „click”); przewijanie kończy „pointercancel”
  const ios = await page.evaluate(({ x, y }) => {
    const fire = (type) => document.elementFromPoint(x, y).dispatchEvent(new PointerEvent(type, { pointerType: "touch", isPrimary: true, bubbles: true, clientX: x, clientY: y }));
    fire("pointerdown"); const caret = getSelection().isCollapsed;
    fire("pointercancel"); return { caret, back: getSelection().toString() };
  }, c);
  check(`${name}: iOS — kursor już przy dotknięciu, po przewijaniu pole dalej zaznaczone`, ios.caret && ios.back === "{{Miasto}}", ios);
  await page.touchscreen.tap(c.x, c.y);
  await page.waitForFunction(() => getSelection().isCollapsed, null, { timeout: 4000 }).catch(() => {});
  check(`${name}: drugie stuknięcie stawia kursor, widok stoi`, await page.evaluate((y) => getSelection().isCollapsed && Math.abs(docViewportEl.scrollTop - y) < 2, before), "");
  // iOS z wysuniętą klawiaturą nieraz nie wysyła „click” wcale
  await page.evaluate(() => { const stop = (e) => { e.stopImmediatePropagation(); window.removeEventListener("click", stop, true); }; window.addEventListener("click", stop, true); });
  await tap(page, "{{Kwota}}");
  await waitSel(page, "{{Kwota}}");
  await page.keyboard.type("12 zł");
  check(`${name}: pisanie zastępuje pole w tabeli`, (await para(page, "Suma")) === "Suma 12 zł", await para(page, "Suma"));
  if (OUT) await page.screenshot({ path: path.join(OUT, `${name}-${ENGINE}-wypelnione.png`) });
  if (viewport.width < 500) {
    // widok desktopowy na telefonie: stuknięcie w drobny tekst najpierw go powiększa (touch.js)
    await page.evaluate(() => { document.activeElement.blur(); switchToPagesFromPinch(); });
    await page.waitForFunction(() => !shouldUseMobileReflow() && getDocZoom() < 0.7 && !document.documentElement.className.includes("dwb-vt"), null, { timeout: 8000 });
    await tap(page, "{{Miasto}}");
    check(`${name}, widok desktopowy: stuknięcie powiększa i zaznacza pole`, (await waitSel(page, "{{Miasto}}")) && (await page.evaluate(() => getDocZoom())) > 1, await sel(page));
  }
  assertNoErrors(errors, name);
  await browser.close();
}

(async () => {
  const part = (x) => (process.env.ONLY || "desktop,review,touch").includes(x); // ONLY=review: jedna część
  if (part("desktop")) await desktop();
  if (part("review")) await review();
  if (part("touch")) {
    await touch("telefon", { width: 390, height: 844 });
    await touch("ipad", { width: 820, height: 1180 });
  }
  if (!OUT) fs.rmSync(FILE, { force: true });
  console.log(failed ? `❌  pola-w-tekscie (${ENGINE}): ${failed} porażek` : `✅  pola-w-tekscie (${ENGINE})`);
  process.exit(failed ? 1 : 0);
})().catch((err) => { console.error("❌  pola-w-tekscie:", err.message || err); process.exit(1); });
