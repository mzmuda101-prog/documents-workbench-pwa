// @ts-check
// Przegląd wyglądu 2026-12-23: linie tabeli i rozmiar tekstu na telefonie, wyspa szukania, wygaszone Cofnij/Ponów, cele dotykowe.
// Tylko WebKit na ekranie 3x: linie znikały i tekst rósł tylko tam. Nie dubluje tabele-telefon.mjs (ekran 2x, bez tych miar).
import path from "node:path";
import { fileURLToPath } from "node:url";
import pw from "playwright";

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../..");
const APP_URL = process.env.APP_URL || "http://127.0.0.1:7823/";
let failed = 0;
const check = (/** @type {string} */ name, /** @type {boolean} */ ok, /** @type {unknown} */ info) => { if (!ok) failed++; console.log(`${ok ? "OK  " : "FAIL"} ${name}${ok ? "" : ` ${JSON.stringify(info)}`}`); };

const browser = await pw.webkit.launch();
const context = await browser.newContext({ serviceWorkers: "block", locale: "pl-PL", viewport: { width: 390, height: 844 }, screen: { width: 390, height: 844 }, hasTouch: true, isMobile: true, deviceScaleFactor: 3 });
await context.addInitScript(() => { sessionStorage.setItem("introPlayed", "true"); Object.assign(window, { __dwbAutoDialog: "accept" }); });
const page = await context.newPage();
page.setDefaultTimeout(8000);
page.on("pageerror", (e) => check("bez błędów JavaScriptu", false, e.message));
await page.goto(APP_URL, { waitUntil: "load" });
await page.evaluate(() => document.getElementById("heroSplash")?.remove());
const visible = (/** @type {string} */ sel) => page.locator(sel).isVisible();

// tekst nie zmienia rozmiaru po przejściu na kartki i z powrotem
await page.setInputFiles("#fileInput", path.join(ROOT, "docs/samples/przewodnik.docx"));
await page.waitForSelector("section.docx table");
await page.waitForTimeout(1500);
const sizes = () => page.evaluate(() => [...document.querySelectorAll("section.docx p")].filter((p) => p.textContent?.trim()).slice(0, 80).map((p) => /** @type {HTMLElement} */ (p).style.fontSize).join());
const before = await sizes();
await page.tap("#phIslandView");
await page.waitForTimeout(1500);
await page.tap("#phIslandView");
await page.waitForTimeout(1500);
check("Widok desktopowy i z powrotem: te same rozmiary akapitów", (await sizes()) === before, "");

// linie tabeli ze stylu w obu widokach: 0,5 pt, 0,25 pt, linia wyłączona, brak linii
await page.evaluate(async () => {
  const cell = "<w:tc><w:p><w:r><w:t>a</w:t></w:r></w:p></w:tc>";
  const line = (/** @type {string} */ s, /** @type {number} */ sz) => `<w:${s} w:val="${sz ? "single" : "nil"}" w:sz="${sz}" w:space="0" w:color="000000"/>`;
  const kinds = [4, 2, 0, -1]; // 0: linie wyłączone (nil), -1: tabela bez stylu
  const zip = new (/** @type {any} */ (window).JSZip)();
  const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
  zip.file("[Content_Types].xml", '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>');
  zip.file("_rels/.rels", '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>');
  zip.file("word/_rels/document.xml.rels", '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>');
  zip.file("word/styles.xml", `<w:styles ${W}>${kinds.filter((k) => k >= 0).map((k) => `<w:style w:type="table" w:styleId="S${k}"><w:name w:val="S${k}"/><w:tblPr><w:tblBorders>${["top", "left", "bottom", "right", "insideH", "insideV"].map((x) => line(x, k)).join("")}</w:tblBorders></w:tblPr></w:style>`).join("")}</w:styles>`);
  zip.file("word/document.xml", `<w:document ${W}><w:body>${kinds.map((k) => `<w:p><w:r><w:t>akapit</w:t></w:r></w:p><w:tbl><w:tblPr>${k >= 0 ? `<w:tblStyle w:val="S${k}"/>` : ""}<w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid><w:tr>${cell}${cell}</w:tr><w:tr>${cell}${cell}</w:tr></w:tbl>`).join("")}<w:p/><w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1417" w:right="1417" w:bottom="1417" w:left="1417" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr></w:body></w:document>`);
  const dt = new DataTransfer();
  dt.items.add(new File([await zip.generateAsync({ type: "blob" })], "linie.docx"));
  const input = /** @type {HTMLInputElement} */ (document.getElementById("fileInput"));
  input.files = dt.files;
  input.dispatchEvent(new Event("change", { bubbles: true }));
});
await page.waitForFunction(() => document.querySelectorAll("section.docx td").length === 16);
await page.waitForTimeout(800);
// [najcieńsza, najgrubsza] linia każdej tabeli
const widths = () => page.evaluate(() => [...document.querySelectorAll("section.docx table")].map((t) => {
  const w = [...t.querySelectorAll("td")].flatMap((td) => { const s = getComputedStyle(td); return [s.borderTopWidth, s.borderRightWidth, s.borderBottomWidth, s.borderLeftWidth].map(parseFloat); });
  return [Math.min(...w), Math.max(...w)];
}));
// prawdziwy schowek: Kopiuj całą tabelę i odczyt przy wklejaniu do pola poza dokumentem
const copied = async () => {
  await page.evaluate(() => {
    const t = /** @type {Element} */ (document.querySelector("section.docx table")), p = t.querySelectorAll("p"), r = document.createRange();
    /** @type {HTMLElement | null} */ (t.closest("[contenteditable=true]"))?.focus();
    r.setStart(/** @type {Node} */ (t.previousElementSibling), 0);
    r.setEnd(p[p.length - 1], p[p.length - 1].childNodes.length);
    getSelection()?.removeAllRanges(); getSelection()?.addRange(r);
  });
  await page.keyboard.press("ControlOrMeta+c");
  await page.waitForTimeout(100);
  const marks = await page.locator("[data-dwb-hair]").count();
  await page.evaluate(() => {
    const d = document.createElement("div");
    d.contentEditable = "true"; d.id = "schowek"; d.textContent = "x";
    d.addEventListener("paste", (e) => { e.preventDefault(); e.stopPropagation(); Object.assign(window, { __html: e.clipboardData?.getData("text/html") }); });
    document.body.append(d); d.focus(); getSelection()?.selectAllChildren(d);
  });
  await page.keyboard.press("ControlOrMeta+v");
  await page.waitForTimeout(100);
  const html = await page.evaluate(() => { document.getElementById("schowek")?.remove(); return String(/** @type {any} */ (window).__html || ""); });
  return { marks, table: /<td/.test(html), bad: html.match(/border[^;"]*: ?(1px|0\.68px|0\.6\d+px)[^;"]*|dwb-hair/)?.[0] || "", pt: /0\.50?pt/.test(html) };
};
const setMode = async (/** @type {string} */ name) => { await page.tap("#phIslandMode"); await page.getByText(name, { exact: true }).last().tap(); await page.waitForTimeout(900); };
for (const [view, min] of /** @type {const} */ ([["Widok mobilny", 1], ["kartki na telefonie", 0.6]])) {
  if (min < 1) { await page.tap("#phIslandView"); await page.waitForTimeout(1200); }
  const w = await widths();
  check(`${view}: widać linie 0,5 i 0,25 pt`, w[0][0] >= min && w[1][0] >= min, w);
  check(`${view}: linie wyłączone i ich brak dalej niewidoczne`, w[2][1] === 0 && w[3][1] === 0, w);
  const read = await copied();
  check(`${view}, Czytanie: schowek bez grubości ekranowej`, read.table && !read.bad && read.marks > 0, read);
  await setMode("Edycja");
  const edit = await copied();
  check(`${view}, Edycja: w schowku 0,5 pt z pliku`, edit.table && !edit.bad && edit.pt && edit.marks > 0, edit);
  await setMode("Czytanie");
}
await page.tap("#phIslandView");
await page.waitForTimeout(1000);

// zadeklarowane zero nie dostaje znacznika pogrubienia (docx-preview podnosi sz=0 z pliku do 0,25 pt, stąd własna tabela)
const zero = await page.evaluate(() => {
  const host = /** @type {Element} */ (document.querySelector(".docx-preview-host")), t = document.createElement("table");
  t.innerHTML = '<tr><td style="border: 0pt solid">a</td><td style="border: 0.25pt solid">b</td></tr>';
  host.append(t);
  /** @type {any} */ (window).eval("markTableHairlines")(t, [], 1);
  const r = [...t.querySelectorAll("td")].map((td) => td.dataset.dwbHair || "");
  t.remove();
  return r;
});
check("zadeklarowane zero zostaje zerem", zero[0] === "" && zero[1] === "t r b l", zero);

// ikony na środku przycisków
const off = await page.evaluate(() => ["#phIslandView", "#phIslandMode", "#panelToggle"].map((s) => {
  const b = /** @type {Element} */ (document.querySelector(s)), i = /** @type {Element} */ (b.querySelector("svg"));
  const a = b.getBoundingClientRect(), c = i.getBoundingClientRect();
  return Math.abs(a.top + a.height / 2 - c.top - c.height / 2);
}));
check("ikony wyspy na środku przycisków", off.every((d) => d < 1), off);

// Znajdź bez wpisanego tekstu mówi, czego brakuje
await page.tap("#panelToggle");
await page.locator("#panel-search > summary").tap();
await page.waitForTimeout(800);
await page.tap("#frScanBtn");
await page.waitForTimeout(300);
const msg = await page.locator("#toastContainer").textContent();
check("Znajdź bez tekstu: komunikat, gdzie wpisać", /wpisz tekst/.test(msg || ""), msg);
await page.tap(".sidebar-handle");
await page.waitForTimeout(500);

// wpisana fraza: widać ją, licznik i strzałki, także po Enter; po wyczyszczeniu przyciski wracają
const search = () => page.evaluate(() => {
  const v = (/** @type {string} */ q) => !!document.querySelector(q)?.getClientRects().length;
  const f = /** @type {HTMLInputElement} */ (document.getElementById("searchQuery"));
  return { fraza: f.clientWidth - 20, licznik: document.getElementById("searchPos")?.textContent, strzalki: v("#frPrevBtn") && v("#frNextBtn"), narzedzia: v("#panelToggle"), widok: v("#phIslandView"), tryb: v("#phIslandMode"), zapisz: v("#phIslandSave"), nakladka: document.documentElement.scrollWidth > innerWidth };
});
const find = async () => { await page.tap("#searchQuery"); await page.keyboard.type("akapit"); await page.keyboard.press("Enter"); await page.waitForTimeout(900); return search(); };
const clear = async () => { await page.fill("#searchQuery", ""); await page.evaluate(() => /** @type {HTMLElement} */ (document.activeElement).blur()); return search(); };
let f = await find();
check("390 px po Enter: fraza, licznik, strzałki i Narzędzia; bez Widoku i Trybu", f.fraza >= 60 && f.licznik === "1 / 4" && f.strzalki && f.narzedzia && !f.widok && !f.tryb, f);
f = await clear();
check("po wyczyszczeniu frazy przyciski wracają", f.narzedzia && f.widok && f.tryb && f.zapisz, f);

// „Szukaj” bez frazy czyści też stare trafienia
await find();
await page.tap("#panelToggle");
await page.waitForTimeout(500);
await page.evaluate(() => { const q = /** @type {HTMLInputElement} */ (document.getElementById("searchQuery")); q.value = ""; q.dispatchEvent(new Event("input", { bubbles: true })); });
await page.locator("#frScanBtn").tap();
await page.waitForTimeout(400);
const left = await page.evaluate(() => ({ hl: document.querySelectorAll(".search-hit").length, css: /** @type {any} */ (CSS).highlights?.has("dwb-find"), n: document.getElementById("searchPos")?.textContent }));
check("„Szukaj” bez frazy: stare trafienia znikają", !left.hl && !left.css && !left.n, left);
await page.tap(".sidebar-handle");
await page.waitForTimeout(500);
await clear();

// Edycja: Cofnij/Ponów wygaszone, dopóki nie ma czego cofnąć; Zapisz widoczne przy szukaniu
await page.tap("#phIslandMode");
await page.getByText("Edycja", { exact: true }).last().tap();
await page.waitForSelector("#phCmd:not([hidden])");
await page.waitForTimeout(500);
const undoState = () => page.locator('.ph-strip [data-act="click:#undoBtn"]').getAttribute("aria-disabled");
const st = await undoState();
await page.locator("section.docx td p").first().tap();
await page.keyboard.type("x");
await page.waitForTimeout(1200);
check("Cofnij wygaszone na starcie, aktywne po zmianie", st === "true" && (await undoState()) === "false", [st, await undoState()]);
await page.evaluate(() => /** @type {HTMLElement} */ (document.activeElement).blur());
await page.waitForTimeout(600);
f = await find();
check("390 px, niezapisane zmiany: Zapisz widoczne, fraza dalej czytelna", f.zapisz && f.fraza >= 60 && f.strzalki, f);
await page.setViewportSize({ width: 320, height: 640 });
await page.waitForTimeout(500);
f = await search();
check("320 px, niezapisane zmiany: Zapisz i strzałki widoczne, Narzędzia schowane", f.zapisz && f.strzalki && !f.narzedzia && f.fraza >= 45 && !f.nakladka, f);
await page.setViewportSize({ width: 390, height: 844 });
await clear();

// pola dotyku: 40 px wokół środka trafia w ten sam przycisk
await page.tap("#appMenuBtn");
await page.waitForTimeout(500);
const bad = await page.evaluate(() => [...document.querySelectorAll(".app-menu .lang-button, .app-menu .theme-seg button")].filter((b) => b.getClientRects().length).filter((b) => {
  const r = b.getBoundingClientRect(), x = r.left + r.width / 2, y = r.top + r.height / 2;
  return ![-18, 0, 18].every((d) => b.contains(document.elementFromPoint(x, y + d)));
}).map((b) => b.textContent));
check("menu: język i motyw mają pole dotyku ok. 40 px", !bad.length, bad);

// iPad: przypięty panel bez prześwitu
const tablet = await browser.newContext({ serviceWorkers: "block", locale: "pl-PL", viewport: { width: 1180, height: 820 }, screen: { width: 1180, height: 820 }, hasTouch: true, isMobile: true, deviceScaleFactor: 2 });
await tablet.addInitScript(() => sessionStorage.setItem("introPlayed", "true"));
const ipad = await tablet.newPage();
await ipad.goto(APP_URL, { waitUntil: "load" });
await ipad.setInputFiles("#fileInput", path.join(ROOT, "docs/samples/headings-sample.docx"));
await ipad.waitForSelector("section.docx p");
const panelBg = await ipad.evaluate(() => { document.documentElement.classList.add("sidebar-docked", "sidebar-open"); return getComputedStyle(/** @type {Element} */ (document.getElementById("toolsPanel"))).backgroundColor; });
check("iPad: przypięty panel ma pełne tło", /^rgb\(/.test(panelBg), panelBg);

await browser.close();
if (failed) { console.log(`${failed} FAIL`); process.exit(1); }
console.log("Poprawki przeglądu: OK");
