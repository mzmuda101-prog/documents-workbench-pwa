// naglowek-stopka-playwright.js — nagłówek i stopka tak pewne jak reszta tekstu: panel „Pola” wypełnia je
// (kilka sekcji, inna pierwsza strona, numer strony), obrót i zmiana rozmiaru okna nie wyrzucają tekstu
// z okienka, a na iPadzie w widoku dopasowanym do ekranu stuknięcie otwiera okienko: dokładnie tego
// nagłówka, w który stuknięto (pierwsza i parzyste strony). Okienka nie przeżywają zmiany dokumentu.
//   ENGINE=webkit — Safari; ONLY=panel|okno|ipad|strony|zmiana — jedna część; OUT=folder — zrzuty i zapisany plik.
const fs = require("fs");
const os = require("os");
const path = require("path");
const { createTestPage, bootApp, loadDocxFile, assertNoErrors } = require("./docx-test-helpers");
const { buildDocx, W } = require("../tools/word-oracle/build-docx");
const ooxml = require("./ooxml-validate");

const ENGINE = process.env.ENGINE === "webkit" ? "webkit" : "chromium";
const OUT = process.env.OUT || "";
const FILE = path.join(OUT || os.tmpdir(), `naglowek-${ENGINE}-${process.pid}.docx`);
let failed = 0;
const check = (name, ok, detail) => {
  if (!ok) failed++;
  console.log(ok ? "PASS" : "FAIL", name, ok ? "" : `— ${JSON.stringify(detail)}`);
};

const run = (text, rpr = "") => `<w:r>${rpr ? `<w:rPr>${rpr}</w:rPr>` : ""}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const RED = '<w:b/><w:color w:val="C00000"/>';
const field = (instr, result) => `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ${instr} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>${run(result, "<w:i/>")}<w:r><w:fldChar w:fldCharType="end"/></w:r>`;
const bound = (text) => `<w:sdt><w:sdtPr><w:id w:val="77"/><w:dataBinding w:prefixMappings="xmlns:ns0='http://purl.org/dc/elements/1.1/' xmlns:ns1='http://schemas.openxmlformats.org/package/2006/metadata/core-properties'" w:xpath="/ns1:coreProperties[1]/ns0:title[1]" w:storeItemID="{6C3C8BC8-F283-45AE-878A-BAB7291924A1}"/><w:text/></w:sdtPr><w:sdtContent>${run(text)}</w:sdtContent></w:sdt>`;
const PDF = path.join(__dirname, "fixtures/pdf-osobne-pozycje.pdf");
const PARTS = {
  "header1.xml": `<w:p><w:pPr><w:spacing w:after="240"/></w:pPr>${run("Firma ", "<w:i/>")}${run("{{Fir", RED)}${run("ma}}", '<w:u w:val="single"/>')}${run(" strona ")}${field("PAGE", "1")}</w:p><w:p>${run("Drugi wiersz", "<w:b/>")}</w:p>`,
  "header2.xml": `<w:p>${run("Start {{Firma}}")}</w:p>`,
  "header3.xml": `<w:p>${run("Dział {{Dział}}, {{Firma}} ")}${bound("{{Tytuł}}")}${run(" ")}${field("TITLE", "{{Firma}}")}</w:p>`,
  "footer1.xml": `<w:p>${run("Stopka ", "<w:b/>")}${run("{{Stopka}}", RED)}</w:p><w:p><w:pPr><w:jc w:val="right"/></w:pPr>${field("PAGE", "1")}</w:p>`,
};
// strony: osobny nagłówek pierwszej strony i stron parzystych; druga sekcja dziedziczy nagłówek pierwszej strony
const PAGES = {
  "header1.xml": `<w:p>${run("Zwykły")}</w:p>`,
  "header2.xml": `<w:p>${run("Pierwsza", RED)}</w:p>`,
  "header3.xml": `<w:p>${run("Parzysta", "<w:i/>")}</w:p>`,
  "footer1.xml": `<w:p>${run("Stopka pierwszej ")}${field("PAGE", "1")}</w:p>`,
};
async function pagesFile(file, secondFirst) {
  const refs = '<w:headerReference w:type="default" r:id="rIdX0"/><w:headerReference w:type="first" r:id="rIdX1"/><w:headerReference w:type="even" r:id="rIdX2"/><w:footerReference w:type="first" r:id="rIdX3"/>';
  fs.writeFileSync(file, await buildDocx({
    body: ["Umowa.", `<w:p><w:pPr><w:sectPr>${refs}${PAGE_XML}<w:titlePg/></w:sectPr></w:pPr>${run("Koniec sekcji.")}</w:p>`, "Druga sekcja.",
      ...(secondFirst ? [`<w:p><w:pPr><w:sectPr>${PAGE_XML}<w:titlePg/></w:sectPr></w:pPr>${run("Koniec drugiej.")}</w:p>`, "Trzecia sekcja."] : [])],
    settings: "", settingsTail: "<w:evenAndOddHeaders/>", sectPr: "", extraParts: hfParts(PAGES),
  }));
}
const PAGE_XML = '<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1417" w:right="1417" w:bottom="1417" w:left="1417" w:header="708" w:footer="708" w:gutter="0"/>';
function hfParts(parts) {
  const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
  return Object.fromEntries(Object.entries(parts).map(([name, xml]) => {
    const kind = name.replace(/\d.*/, "");
    const tag = kind === "header" ? "hdr" : "ftr";
    return [name, { type: `application/vnd.openxmlformats-officedocument.wordprocessingml.${kind}+xml`, rel: REL + kind, xml: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:${tag} ${W}>${xml}</w:${tag}>` }];
  }));
}
async function makeFile() {
  const lines = (n, x) => Array.from({ length: n }, (_, i) => `${x} ${i}.`);
  fs.writeFileSync(FILE, await buildDocx({
    body: ["Umowa w {{Miasto}}.", ...lines(45, "Akapit"),
      `<w:p><w:pPr><w:sectPr><w:headerReference w:type="default" r:id="rIdX0"/><w:headerReference w:type="first" r:id="rIdX1"/><w:footerReference w:type="default" r:id="rIdX3"/>${PAGE_XML}<w:titlePg/></w:sectPr></w:pPr>${run("Koniec pierwszej sekcji.")}</w:p>`,
      "Druga sekcja.", ...lines(20, "Punkt")],
    sectPr: '<w:headerReference w:type="default" r:id="rIdX2"/>',
    extraParts: hfParts(PARTS),
  }));
}

const idle = (page) => page.waitForFunction(() => document.getElementById("loadingOverlay")?.classList.contains("hidden")
  && !inlineLocksPending && !inlineStructuralPending && !typingHeld() && !dwbUndo.isBusy(), null, { timeout: 20000 });
async function start(viewport, context, file = FILE) {
  const t = await createTestPage(viewport, { engine: ENGINE, context });
  await bootApp(t.page);
  await loadDocxFile(t.page, file);
  await t.page.evaluate(() => appFrame.setReadOnly(false));
  await t.page.waitForSelector(".docx-edit-root .docx-editable-p");
  await idle(t.page);
  return t;
}
const parts = (page) => page.evaluate(async () => {
  const zip = await JSZip.loadAsync(await buildDocumentForSave());
  const out = {};
  for (const f of Object.keys(zip.files).filter((n) => /^word\/(document|header\d|footer\d)\.xml$/.test(n))) out[f.slice(5, -4)] = await zip.file(f).async("string");
  return out;
});
// przebiegi jako „tekst|cechy”
const looks = (xml) => [...xml.matchAll(/<w:r>(?:<w:rPr>(.*?)<\/w:rPr>)?((?:(?!<\/w:r>).)*)<\/w:r>/gs)]
  .map((m) => [m[2].replace(/<[^>]+>/g, ""), (m[1] || "").match(/<w:(b|i|u|color)\b/g)?.map((x) => x.slice(3)).join("+") || ""].join("|")).filter((x) => !x.startsWith("|")).join(" / ");
const inHeaders = (page, text) => page.waitForFunction((x) => [...document.querySelectorAll(".docx-preview-host section.docx > header")].some((h) => h.textContent.includes(x)), text, { timeout: 10000 }).then(() => true, () => false);

async function panel() {
  const { browser, page, errors } = await start({ width: 1280, height: 900 });
  const before = await parts(page);
  await page.evaluate(async () => { dwbShortcuts.openToolPanel("panel-placeholders"); await ensureLazyFeature("placeholders"); await runPlaceholderScan(); });
  const form = () => page.evaluate(() => Object.fromEntries([...document.querySelectorAll("#phForm input")].map((i) => {
    const near = [];
    for (let n = i.closest("label").nextElementSibling; n && n.localName !== "label"; n = n.nextElementSibling) near.push(n.className);
    return [i.dataset.phName, `${i.disabled ? "wyłączone" : "czynne"}${near.join().includes("ph-field-blocked") ? ", uwaga" : ""}`];
  })));
  const f1 = await form();
  check("panel mówi wprost, czego nie wypełni", f1["Tytuł"] === "wyłączone, uwaga" && f1.Firma === "czynne, uwaga" && f1.Stopka === "czynne", f1);
  for (const [k, v] of [["Firma", "ACME & Syn"], ["Miasto", "Gdynia"], ["Stopka", "ul. Długa"]]) await page.fill(`#phForm input[data-ph-name="${k}"]`, v);
  if (OUT) await page.screenshot({ path: path.join(OUT, `komputer-${ENGINE}-panel.png`) });
  await page.click("#phFillBtn");
  check("wypełniony nagłówek widać na stronie", await inHeaders(page, "ACME & Syn"), "");
  await idle(page);
  check("dymek wymienia pole wypełnione nie wszędzie", await page.evaluate(() => [...document.querySelectorAll(".toast")].some((x) => x.textContent.includes("{{Firma}}"))), "");
  const x = await parts(page);
  check("nagłówek: wygląd, numer strony i drugi wiersz zostają", looks(x.header1) === "Firma |i / ACME &amp; Syn|b+color /  strona | /  PAGE | / 1|i / Drugi wiersz|b" && /w:after="240"/.test(x.header1), looks(x.header1));
  check("nagłówek pierwszej strony", looks(x.header2) === "Start ACME &amp; Syn|", looks(x.header2));
  check("nagłówek drugiej sekcji; tekst wstawiany przez Worda nietknięty", looks(x.header3) === "Dział {{Dział}}, ACME &amp; Syn | / {{Tytuł}}| /  | /  TITLE | / {{Firma}}|i", looks(x.header3));
  check("stopka: wygląd i numer strony zostają", looks(x.footer1) === "Stopka |b / ul. Długa|b+color /  PAGE | / 1|i" && /w:val="right"/.test(x.footer1), looks(x.footer1));
  check("treść wypełniona tym samym krokiem", x.document.includes("Gdynia"), "");
  if (OUT) await page.screenshot({ path: path.join(OUT, `komputer-${ENGINE}-po.png`) });
  const saved = path.join(OUT || os.tmpdir(), `naglowek-zapis-${ENGINE}-${process.pid}.docx`);
  fs.writeFileSync(saved, Buffer.from(await page.evaluate(async () => { let s = ""; new Uint8Array(await buildDocumentForSave()).forEach((b) => { s += String.fromCharCode(b); }); return btoa(s); }), "base64"));
  if (ooxml.available()) {
    const [r] = ooxml.validate([saved]);
    check("zapisany plik zgodny ze schematem Office", r.errors.length === 0 && !r.error, r);
  } else console.log("POMINIĘTE schemat Office (brak .NET)");
  if (!OUT) fs.rmSync(saved, { force: true });
  await page.evaluate(() => dwbUndo.undo());
  await inHeaders(page, "Start {{Firma}}");
  await idle(page);
  const back = await parts(page);
  check("jedno Cofnij przywraca treść, nagłówki i stopkę", Object.keys(before).every((k) => looks(before[k]) === looks(back[k])), Object.keys(before).filter((k) => looks(before[k]) !== looks(back[k])));
  // pole {{...}} z numerem strony w środku: wartość skasowałaby numer
  const odd = await page.evaluate((xml) => otherPartPlaceholders(new DOMParser().parseFromString(xml, "application/xml").documentElement.firstChild).map((f) => f.blocked), `<w:hdr ${W}><w:p>${run("{{Str ")}${field("PAGE", "1")}${run("}} {{A}}")}</w:p></w:hdr>`).catch((e) => String(e));
  check("pole z numerem strony w środku nie jest wypełniane", JSON.stringify(odd) === "[true,false]", odd);
  assertNoErrors(errors, "panel");
  await browser.close();
}

const box = (page) => page.evaluate(() => {
  const el = document.querySelector(".compose-pop-hf");
  if (!el) return null;
  const r = el.getBoundingClientRect();
  return { text: /** @type {any} */ (el.querySelector(".hf-h")).value, focus: document.activeElement?.className, inside: r.left >= 0 && r.top >= 0 && r.right <= innerWidth && r.bottom <= innerHeight, r: [r.left, r.top, r.right, r.bottom].map(Math.round), win: [innerWidth, innerHeight] };
});
async function okno() {
  for (const [name, a, b, touch] of [
    ["telefon, obrót", { width: 390, height: 844 }, { width: 844, height: 390 }, true],
    ["telefon, klawiatura zmniejsza okno", { width: 390, height: 844 }, { width: 390, height: 480 }, true],
    ["komputer, węższe okno", { width: 1280, height: 900 }, { width: 900, height: 700 }, false],
  ]) {
    const { browser, page, errors } = await start(a, touch ? { hasTouch: true, isMobile: true } : {});
    await page.evaluate(() => composeUi.openHeaderFooterForm());
    await page.waitForSelector(".compose-pop-hf .hf-h");
    await page.fill(".compose-pop-hf .hf-h", "Wpisany tekst");
    const resized = page.evaluate(() => new Promise((r) => { addEventListener("resize", () => requestAnimationFrame(() => requestAnimationFrame(r)), { once: true }); }));
    await page.setViewportSize(b);
    await resized;
    await page.waitForFunction(() => { const r = document.querySelector(".compose-pop-hf")?.getBoundingClientRect(); return !r || (r.right <= innerWidth && r.bottom <= innerHeight); }, null, { timeout: 4000 }).catch(() => {});
    const s = await box(page);
    check(`${name}: tekst i fokus zostają, okienko mieści się na ekranie`, s?.text === "Wpisany tekst" && s.focus === "hf-h" && s.inside, s);
    if (OUT) await page.screenshot({ path: path.join(OUT, `${name.replace(/[ ,]+/g, "-")}-${ENGINE}.png`) });
    if (s) {
      await page.click(".compose-pop-hf .lf-ok");
      check(`${name}: Zapisz działa`, await inHeaders(page, "Wpisany tekst"), "");
    }
    assertNoErrors(errors, name);
    await browser.close();
  }
}

async function ipad() {
  const { browser, page, errors } = await start({ width: 820, height: 1180 }, { hasTouch: true, isMobile: true, deviceScaleFactor: 2 });
  check("iPad w pionie: widok dopasowany do ekranu", await page.evaluate(() => shouldUseMobileReflow() && !document.documentElement.classList.contains("is-mobile")), "");
  const spot = (kind, n) => page.evaluate(({ kind, n }) => {
    const p = document.querySelectorAll(".docx-preview-host section.docx")[n].querySelector(`:scope > ${kind}:not(.dwb-hf-alt) p`);
    p.scrollIntoView({ block: "center" });
    const r = document.createRange();
    r.selectNodeContents(p);
    const b = r.getBoundingClientRect();
    return { x: b.left + Math.min(b.width, 120) / 2, y: b.top + b.height / 2 };
  }, { kind, n });
  // okienko pokazuje tekst bez akapitu z numerem strony, stąd „Drugi wiersz”
  for (const [kind, n, want] of [["header", 1, "Dział"], ["header", 0, "Drugi wiersz"], ["footer", 0, "Drugi wiersz"]]) {
    const c = await spot(kind, n);
    if (OUT && kind === "header") await page.screenshot({ path: path.join(OUT, `ipad-${ENGINE}-sekcja${n + 1}.png`) });
    await page.touchscreen.tap(c.x, c.y);
    await page.waitForSelector(".compose-pop-hf", { timeout: 4000 }).catch(() => {});
    const s = await box(page);
    check(`iPad: stuknięcie w ${kind === "header" ? "nagłówek" : "stopkę"} sekcji ${n + 1} otwiera jej okienko`, !!s?.text.startsWith(want), s);
    if (OUT) await page.screenshot({ path: path.join(OUT, `ipad-${ENGINE}-${kind}${n + 1}.png`) });
    if (s) await page.click(".compose-pop-hf .lf-cancel");
  }
  if (ENGINE === "chromium") { // prawdziwe gesty palcem na nagłówku — tylko CDP
    const cdp = await page.context().newCDPSession(page);
    // surowy dotyk, nie synthesizeScrollGesture: ten na Linuksie (CI) nie ruszał strony wcale
    const swipe = async ({ x, y }) => {
      const touch = (type, dy) => cdp.send("Input.dispatchTouchEvent", { type, touchPoints: dy == null ? [] : [{ x: Math.round(x), y: Math.round(y + dy) }] });
      const top = await page.evaluate(() => {
        window.__touch = [];
        for (const t of ["touchstart", "touchmove", "touchend", "touchcancel", "pointercancel", "click"]) docViewportEl.addEventListener(t, () => __touch.push(t), { capture: true, passive: true });
        return docViewportEl.scrollTop;
      });
      await touch("touchStart", 0);
      for (let dy = 25; dy <= 250; dy += 25) await touch("touchMove", dy);
      await touch("touchEnd");
      const moved = await page.waitForFunction((t) => docViewportEl.scrollTop < t - 100, top, { timeout: 4000 }).then(() => true, () => false);
      return { moved, top, now: await page.evaluate(() => docViewportEl.scrollTop), events: await page.evaluate(() => __touch.join(" ")) };
    };
    const onHeader = await swipe(await spot("header", 1));
    const opened = await box(page);
    // przy porażce to samo od zwykłego tekstu: gdy i ono stoi, winne jest środowisko, nie nagłówek
    const onText = onHeader.moved ? null : await swipe({ x: 400, y: 800 });
    check("iPad: przewijanie zaczęte na nagłówku przewija, nie otwiera okienka", onHeader.moved && !opened, { onHeader, opened, onText });
    const d = await spot("header", 1);
    await cdp.send("Input.synthesizePinchGesture", { x: Math.round(d.x), y: Math.round(d.y), scaleFactor: 1.6, gestureSourceType: "touch" });
    const zoom = await page.waitForFunction(() => getDocZoom() > 1.1, null, { timeout: 4000 }).then(() => true, () => false);
    check("iPad: powiększanie dwoma palcami na nagłówku działa, nie otwiera okienka", zoom && !(await box(page)), await page.evaluate(() => getDocZoom()));
  }
  assertNoErrors(errors, "iPad");
  await browser.close();
}

// tekst nagłówków i stopek w zapisanym pliku; pierwsze widoczne pole okienka
const texts = async (page) => Object.fromEntries(Object.entries(await parts(page)).filter(([k]) => k !== "document").map(([k, xml]) => [k, xml.replace(/<w:instrText.*?<\/w:instrText>/g, "").replace(/<[^>]+>/g, "").trim()]));
const topField = (page) => page.evaluate(() => { const i = /** @type {any} */ ([...document.querySelectorAll(".compose-pop-hf input[type=text]")].find((x) => x.offsetParent)); return i && { cls: i.className, value: i.value, note: document.querySelector(".hf-note")?.textContent, noteFirst: !!document.querySelector(".compose-cap + .hf-note") }; });
const tapPart = async (page, n, kind) => {
  const c = await page.evaluate(([n, kind]) => {
    const p = document.querySelectorAll(".docx-preview-host section.docx")[n].querySelector(`:scope > ${kind}:not(.dwb-hf-alt) p`);
    p.scrollIntoView({ block: "center" });
    const r = document.createRange(); r.selectNodeContents(p);
    const b = r.getBoundingClientRect();
    return { x: b.left + Math.min(b.width, 60) / 2, y: b.top + b.height / 2 };
  }, [n, kind]);
  await page.touchscreen.tap(c.x, c.y);
  await page.waitForSelector(".compose-pop-hf", { timeout: 4000 }).catch(() => {});
  return topField(page);
};
async function strony() {
  const file = FILE.replace(".docx", "-strony.docx");
  const ipadCtx = { hasTouch: true, isMobile: true, deviceScaleFactor: 2 };
  const save = async (page, field, text) => {
    if (await page.locator(field).isVisible()) await page.fill(field, text); else await page.fill(".compose-pop-hf .hf-h", text);
    await page.click(".compose-pop-hf .lf-ok");
    await inHeaders(page, text);
    await idle(page);
  };
  await pagesFile(file, false);
  let t = await start({ width: 820, height: 1180 }, ipadCtx, file);
  const first = await tapPart(t.page, 0, "header");
  if (OUT) await t.page.screenshot({ path: path.join(OUT, `ipad-${ENGINE}-pierwsza-strona.png`) });
  check("iPad: stuknięcie w nagłówek pierwszej strony otwiera ten nagłówek", first?.value === "Pierwsza", first);
  await save(t.page, ".compose-pop-hf .hf-1h", "Nowa pierwsza");
  let x = await texts(t.page);
  check("zapis zmienia tylko nagłówek pierwszej strony, z jego wyglądem", x.header1 === "Zwykły" && x.header2 === "Nowa pierwsza" && x.header3 === "Parzysta" && x.footer1 === "Stopka pierwszej 1" && looks((await parts(t.page)).header2) === "Nowa pierwsza|b+color", x);
  const even = await tapPart(t.page, 1, "header");
  if (OUT) await t.page.screenshot({ path: path.join(OUT, `ipad-${ENGINE}-parzysta-strona.png`) });
  check("iPad: stuknięcie w nagłówek strony parzystej otwiera ten nagłówek", even?.value === "Parzysta", even);
  await save(t.page, ".compose-pop-hf .hf-eh", "Nowa parzysta");
  x = await texts(t.page);
  check("zapis zmienia tylko nagłówek stron parzystych", x.header1 === "Zwykły" && x.header2 === "Nowa pierwsza" && x.header3 === "Nowa parzysta", x);
  const foot = await tapPart(t.page, 0, "footer");
  check("stopka pierwszej strony: okienko mówi, że tekstu przy numerze strony nie zmieni", foot?.cls === "hf-1h" && /numer/.test(foot.note) && /nie pokazuje/.test(foot.note) && !/usunie/.test(foot.note) && foot.noteFirst, foot);
  assertNoErrors(t.errors, "strony");
  await t.browser.close();
  // druga sekcja dziedziczy nagłówek pierwszej strony: zapis go nie czyści, zmiana trafia do źródła (jak w Wordzie)
  await pagesFile(file, true);
  t = await start({ width: 820, height: 1180 }, ipadCtx, file);
  const inherited = await tapPart(t.page, 1, "header");
  check("odziedziczony nagłówek pierwszej strony: ten sam tekst w okienku", inherited?.value === "Pierwsza", inherited);
  await save(t.page, ".compose-pop-hf .hf-1h", "Wspólna");
  x = await texts(t.page);
  check("odziedziczony nagłówek pierwszej strony: zmiana w źródle, bez pustej kopii", x.header1 === "Zwykły" && x.header2 === "Wspólna" && x.header3 === "Parzysta" && !x.header4, x);
  assertNoErrors(t.errors, "strony, sekcje");
  await t.browser.close();
  if (!OUT) fs.rmSync(file, { force: true });
  // telefon: w Edycji tak samo jak w Czytaniu, wg przełącznika w panelu Widok; pokazany stoi na kartce
  t = await start({ width: 390, height: 844 }, ipadCtx);
  const shown = () => t.page.evaluate(() => { const h = document.querySelector(".docx-preview-host section.docx > header"); const r = h.getBoundingClientRect(); return r.height ? Math.round(r.top - h.parentElement.getBoundingClientRect().top) : null; });
  const off = await shown();
  await t.page.evaluate(() => { const c = /** @type {any} */ (document.getElementById("reflowShowHeaderFooter")); c.checked = true; c.dispatchEvent(new Event("change", { bubbles: true })); });
  const on = await shown();
  check("telefon, Edycja: nagłówek wg przełącznika w panelu Widok, pokazany mieści się na kartce", off === null && on >= 0, [off, on]);
  const phone = await tapPart(t.page, 0, "header");
  check("telefon: stuknięcie w pokazany nagłówek pierwszej strony otwiera ten nagłówek", phone?.value === "Start {{Firma}}", phone);
  assertNoErrors(t.errors, "telefon");
  await t.browser.close();
}

// Każda droga do innego dokumentu: okienko znika, a jego tekst nie trafia do nowego pliku.
async function zmiana() {
  const { browser, page, errors } = await start({ width: 1280, height: 900 });
  const b64 = (f) => fs.readFileSync(f).toString("base64");
  await page.evaluate(([docx, pdf]) => {
    const bytes = (x) => Uint8Array.from(atob(x), (c) => c.charCodeAt(0));
    /** @type {any} */ (window).__file = (name) => new File([bytes(/pdf$/.test(name) ? pdf : docx)], name, { type: /pdf$/.test(name) ? "application/pdf" : "application/vnd.openxmlformats-officedocument.wordprocessingml.document" });
  }, [b64(FILE), b64(PDF)]);
  const settled = async () => { await page.evaluate(() => dwbOpenDocs._idle()); await idle(page); };
  const ways = {
    "upuszczenie pliku": () => page.evaluate(() => { const dt = new DataTransfer(); dt.items.add(/** @type {any} */ (window).__file("drugi.docx")); document.body.dispatchEvent(new DragEvent("drop", { dataTransfer: dt, bubbles: true, cancelable: true })); }),
    "karta z klawiatury": () => page.evaluate(() => dwbOpenDocs.switchTo(dwbOpenDocs.list().find((d) => !d.active).id)),
    "plik z systemu": () => page.evaluate(() => window.ingestFile(/** @type {any} */ (window).__file("trzeci.docx"))),
    "nowy dokument": () => page.evaluate(() => composeUi.createNew("blank")),
    "przykład": () => page.evaluate(() => loadSampleDocument("sample")),
    "PDF do czytania": () => page.evaluate(() => window.ingestFile(/** @type {any} */ (window).__file("plik.pdf"), { pdfMode: "view" })),
    "zamknięcie": () => page.evaluate(() => clearDocumentState()),
  };
  for (const [name, go] of Object.entries(ways)) {
    await page.evaluate(() => appFrame.setReadOnly(false));
    await idle(page);
    const before = await page.evaluate(() => currentFileName);
    await page.evaluate(() => composeUi.openHeaderFooterForm());
    await page.waitForSelector(".compose-pop-hf .hf-h");
    await page.fill(".compose-pop-hf .hf-h", "TEKST POPRZEDNIEGO");
    const asked = name === "zamknięcie" ? null : page.evaluate(() => appPrompt("Nazwa", "stara").then((v) => ({ v })));
    await go();
    await page.waitForFunction((b) => currentFileName !== b, before, { timeout: 20000 });
    await settled();
    const left = await page.evaluate(() => { const p = !!document.querySelector(".compose-pop-hf"); /** @type {any} */ (document.querySelector(".compose-pop-hf .lf-ok"))?.click(); return p; });
    await page.waitForFunction(() => !document.querySelector(".compose-pop-hf"));
    await settled();
    const leaked = await page.evaluate(() => currentFileType === "docx") && Object.values(await texts(page)).some((v) => v.includes("POPRZEDNIEGO"));
    check(`${name}: okienko nagłówka znika i nic nie trafia do nowego dokumentu`, !left && !leaked, { left, leaked });
    if (asked) {
      const answer = await Promise.race([asked, page.waitForFunction(() => !document.querySelector("dialog.app-dialog"), null, { timeout: 1500 }).then(() => asked, () => "otwarte")]);
      check(`${name}: pytanie o poprzedni dokument znika bez odpowiedzi`, answer?.v === null, answer);
      if (answer === "otwarte") await page.evaluate(() => document.querySelector("dialog.app-dialog").dispatchEvent(new Event("cancel", { cancelable: true })));
    }
    if (name === "PDF do czytania" || name === "przykład") { // z powrotem do pliku .docx, miejsce na karty
      await page.evaluate(async () => { for (const d of dwbOpenDocs.list()) if (!d.active) dwbOpenDocs.closeTab(d.id); clearDocumentState(); });
      await page.evaluate(() => window.ingestFile(/** @type {any} */ (window).__file("kolejny.docx")));
      await settled();
    }
  }
  // pisanie w polu tekstowym: zostaje w swoim dokumencie, nie ginie i nie przechodzi do nowego
  await page.evaluate(() => window.ingestFile(/** @type {any} */ (window).__file("pole.docx")));
  await settled();
  await page.evaluate(() => { const p = document.querySelector(".docx-editable-p"); /** @type {any} */ (p.closest(".docx-edit-root")).focus(); placeCaret(p, 0); document.dispatchEvent(new Event("selectionchange")); });
  await page.evaluate(() => dwbTextbox.insert());
  await page.waitForFunction(() => document.activeElement?.classList.contains("dwb-tb-editor"), null, { timeout: 8000 });
  await page.keyboard.type("W ramce");
  await page.evaluate(() => window.ingestFile(/** @type {any} */ (window).__file("po-polu.docx")));
  await settled();
  const body = async () => (await parts(page)).document.includes("W ramce");
  const inNew = await body();
  await page.evaluate(() => dwbOpenDocs.switchTo(dwbOpenDocs.list().find((d) => d.name === "pole.docx").id));
  await settled();
  const inOld = await body();
  check("pole tekstowe: wpisany tekst zostaje w swoim dokumencie", !inNew && inOld, { inNew, inOld });
  assertNoErrors(errors, "zmiana");
  await browser.close();
}

(async () => {
  await makeFile();
  const part = (x) => (process.env.ONLY || "panel,okno,ipad,strony,zmiana").includes(x);
  if (part("panel")) await panel();
  if (part("okno")) await okno();
  if (part("ipad")) await ipad();
  if (part("strony")) await strony();
  if (part("zmiana")) await zmiana();
  if (!OUT) fs.rmSync(FILE, { force: true });
  console.log(failed ? `❌  naglowek-stopka (${ENGINE}): ${failed} porażek` : `✅  naglowek-stopka (${ENGINE})`);
  process.exit(failed ? 1 : 0);
})().catch((e) => { console.error("❌  naglowek-stopka:", e.message || e); process.exit(1); });
