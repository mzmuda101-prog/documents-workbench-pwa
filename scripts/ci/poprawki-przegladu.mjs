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

// linie tabeli ze stylu (0,5 pt), w obu widokach
await page.evaluate(async () => {
  const cell = "<w:tc><w:p><w:r><w:t>a</w:t></w:r></w:p></w:tc>";
  const line = (/** @type {string} */ s) => `<w:${s} w:val="single" w:sz="4" w:space="0" w:color="000000"/>`;
  const zip = new (/** @type {any} */ (window).JSZip)();
  const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
  zip.file("[Content_Types].xml", '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>');
  zip.file("_rels/.rels", '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>');
  zip.file("word/_rels/document.xml.rels", '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>');
  zip.file("word/styles.xml", `<w:styles ${W}><w:style w:type="table" w:styleId="Siatka"><w:name w:val="Table Grid"/><w:tblPr><w:tblBorders>${["top", "left", "bottom", "right", "insideH", "insideV"].map(line).join("")}</w:tblBorders></w:tblPr></w:style></w:styles>`);
  zip.file("word/document.xml", `<w:document ${W}><w:body><w:tbl><w:tblPr><w:tblStyle w:val="Siatka"/><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid><w:tr>${cell}${cell}</w:tr><w:tr>${cell}${cell}</w:tr></w:tbl><w:p/><w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1417" w:right="1417" w:bottom="1417" w:left="1417" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr></w:body></w:document>`);
  const dt = new DataTransfer();
  dt.items.add(new File([await zip.generateAsync({ type: "blob" })], "linie.docx"));
  const input = /** @type {HTMLInputElement} */ (document.getElementById("fileInput"));
  input.files = dt.files;
  input.dispatchEvent(new Event("change", { bubbles: true }));
});
await page.waitForFunction(() => document.querySelectorAll("section.docx td").length === 4);
await page.waitForTimeout(800);
const thinnest = () => page.evaluate(() => Math.min(...[...document.querySelectorAll("section.docx td")].flatMap((td) => { const s = getComputedStyle(td); return [s.borderTopWidth, s.borderRightWidth, s.borderBottomWidth, s.borderLeftWidth].map(parseFloat); })));
let w = await thinnest();
check("Widok mobilny: linie tabeli co najmniej 1 px", w >= 1, w);
await page.tap("#phIslandView");
await page.waitForTimeout(1200);
w = await thinnest();
check("kartki na telefonie: linie tabeli co najmniej 2/3 px", w > 0.6, w);
await page.tap("#phIslandView");
await page.waitForTimeout(1000);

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

// szukanie: pole dostaje miejsce, po skończeniu przyciski wracają
const field = () => page.evaluate(() => document.getElementById("searchQuery")?.getBoundingClientRect().width || 0);
await page.tap("#searchQuery");
await page.keyboard.type("umowa");
check("szukanie: pole mieści frazę, inne przyciski schowane", (await field()) > 110 && !(await visible("#phIslandMode")) && !(await visible("#phIslandSave")), await field());
await page.evaluate(() => /** @type {HTMLElement} */ (document.activeElement).blur());
check("po zamknięciu klawiatury przyciski wracają", (await visible("#phIslandMode")) && (await visible("#phIslandSave")), "");
await page.tap("#searchQuery");
await page.fill("#searchQuery", "");
check("po wyczyszczeniu pola przyciski wracają", (await visible("#phIslandMode")) && (await visible("#phIslandSave")), "");
await page.evaluate(() => /** @type {HTMLElement} */ (document.activeElement).blur());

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
await page.tap("#searchQuery");
await page.keyboard.type("a");
check("niezapisane zmiany: Zapisz widoczne także przy szukaniu", (await visible("#phIslandSave")) && !(await visible("#phIslandMode")), "");
await page.evaluate(() => /** @type {HTMLElement} */ (document.activeElement).blur());

// pola dotyku: 40 px wokół środka trafia w ten sam przycisk
await page.tap("#appMenuBtn");
await page.waitForTimeout(500);
const bad = await page.evaluate(() => [...document.querySelectorAll(".app-menu .lang-button, .app-menu .theme-seg button")].filter((b) => b.getClientRects().length).filter((b) => {
  const r = b.getBoundingClientRect(), x = r.left + r.width / 2, y = r.top + r.height / 2;
  return ![-18, 0, 18].every((d) => b.contains(document.elementFromPoint(x, y + d)));
}).map((b) => b.textContent));
check("menu: język i motyw mają pole dotyku ok. 40 px", !bad.length, bad);

await browser.close();
if (failed) { console.log(`${failed} FAIL`); process.exit(1); }
console.log("Poprawki przeglądu: OK");
