// „Poprzednie wersje” (app/doc-versions.js): kopia przy każdym zapisie, lista po ponownym otwarciu, Otwórz / Porównaj / Usuń,
// limity i błąd magazynu, który nie psuje „Zapisz”. Chromium: prawdziwe uchwyty plików (OPFS), WebKit: telefon i pobieranie jak w Safari.
import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";
import pw from "playwright";

const APP_URL = process.env.APP_URL || "http://127.0.0.1:7823/";
const SAMPLE = [...fs.readFileSync(path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../../docs/samples/headings-sample.docx"))];
let failed = 0;
let label = "";
const check = (name, ok, info) => { if (!ok) failed++; console.log(`${ok ? "OK  " : "FAIL"} [${label}] ${name}${ok ? "" : ` ${JSON.stringify(info)}`}`); };

async function boot(page) {
  await page.goto(APP_URL, { waitUntil: "load" });
  await page.evaluate(() => document.getElementById("heroSplash")?.remove());
}
async function newPage(browser, options) {
  const context = await browser.newContext({ serviceWorkers: "block", locale: "pl-PL", acceptDownloads: true, ...options });
  await context.addInitScript(() => { sessionStorage.setItem("introPlayed", "true"); window.__dwbAutoDialog = "accept"; });
  const page = await context.newPage();
  page.on("pageerror", (e) => check("bez błędów JavaScriptu", false, e.message));
  await boot(page);
  return page;
}
const quiet = (page) => page.evaluate(() => dwbVersions._idle());
const edit = (page, text) => page.evaluate((x) => applyDocumentEdit({ op: "affix", prefix: "", suffix: x, scope: "all" }), text);
const save = async (page) => { await page.evaluate(() => saveDocument()); await quiet(page); };
const openPanel = async (page) => {
  await page.evaluate(async () => { dwbShortcuts.openToolPanel("panel-versions"); await dwbVersions.render(); });
  await page.locator("#verBody > *").first().waitFor({ state: "visible" });
};
// [{ name: null | nazwa podobnego dokumentu, rows: [...] }]
const lists = async (page) => {
  await openPanel(page);
  return page.evaluate(() => [...document.querySelectorAll("#verBody .ver-list")].map((ul) => ({
    name: ul.previousElementSibling?.classList.contains("ver-name") ? ul.previousElementSibling.textContent : null,
    rows: [...ul.children].map((li) => li.querySelector(".ver-when").textContent),
  })));
};
const text = (page) => page.evaluate(() => document.querySelector(".docx-preview-host").textContent);

async function computer(browser) {
  label = "chromium";
  const page = await newPage(browser, { viewport: { width: 1280, height: 900 } });
  const openDisk = (dir) => page.evaluate(async (d) => {
    const h = await (await (await navigator.storage.getDirectory()).getDirectoryHandle(d)).getFileHandle("umowa.docx");
    await openDocumentFiles([{ file: await h.getFile(), handle: h }]);
  }, dir);
  const onDisk = (dir) => page.evaluate(async (d) => {
    const h = await (await (await navigator.storage.getDirectory()).getDirectoryHandle(d)).getFileHandle("umowa.docx");
    return (await (await JSZip.loadAsync(await (await h.getFile()).arrayBuffer())).file("word/document.xml").async("string"));
  }, dir);
  await page.evaluate(async (bytes) => {
    const root = await navigator.storage.getDirectory();
    for (const d of ["a", "b"]) {
      const w = await (await (await root.getDirectoryHandle(d, { create: true })).getFileHandle("umowa.docx", { create: true })).createWritable();
      await w.write(new Uint8Array(bytes)); await w.close();
    }
  }, SAMPLE);

  await openDisk("a");
  await edit(page, " PIERWSZA");
  await save(page);
  let l = await lists(page);
  check("po „Zapisz” jest zapis i plik sprzed zapisu, z godziną i rozmiarem", l.length === 1 && l[0].rows.length === 2 && l[0].rows.every((r) => /\d{1,2}:\d{2}.*(KB|MB|B)/.test(r)) && /sprzed zapisu/.test(l[0].rows[1]), l);
  await save(page);
  l = await lists(page);
  check("zapis bez zmian nie dodaje kopii", l[0].rows.length === 2, l);
  await edit(page, " DRUGA");
  await save(page);

  await boot(page); // zamknięta i otwarta aplikacja
  await openDisk("a");
  l = await lists(page);
  check("lista jest po ponownym otwarciu", l.length === 1 && l[0].name === null && l[0].rows.length === 3, l);

  await page.locator(".ver-item").nth(1).getByRole("button", { name: /^Otwórz/ }).click();
  await page.waitForFunction(() => /wersja/.test(currentFileName) && dwbOpenDocs.list().length === 2);
  const v = await text(page);
  const tabs = await page.evaluate(() => ({ names: dwbOpenDocs.list().map((d) => d.name), handle: !!fileHandle }));
  check("wersja otwiera się w nowej karcie, bez dostępu do pliku", v.includes("PIERWSZA") && !v.includes("DRUGA") && tabs.names.length === 2 && tabs.names[0] === "umowa.docx" && !tabs.handle, tabs);
  check("plik na dysku bez zmian", (await onDisk("a")).includes("DRUGA"));
  await page.evaluate(() => dwbOpenDocs.switchTo(dwbOpenDocs.list()[0].id));

  await edit(page, " NIEZAPISANE");
  await openPanel(page);
  await page.locator(".ver-item").nth(1).getByRole("button", { name: /^Porównaj/ }).click();
  await page.locator("#compareResults .compare-item").first().waitFor();
  const cmp = await page.evaluate(() => document.getElementById("compareResults").textContent);
  check("Porównaj: istniejący panel, wersja kontra otwarty dokument z niezapisanymi zmianami", /DRUGA/.test(cmp) && /NIEZAPISANE/.test(cmp), cmp.slice(0, 200));

  await openDisk("b");
  l = await lists(page);
  check("inny plik o tej samej nazwie: kopie osobno, podpisane", l.length === 1 && l[0].name === "umowa.docx" && (await page.locator(".ver-similar").count()) === 1, l);
  await edit(page, " INNA");
  await save(page);
  l = await lists(page);
  check("jego zapis ma własną listę", l.length === 2 && l[0].name === null && l[0].rows.length === 2 && l[1].rows.length === 3, l);

  await page.locator(".ver-item .recent-del").first().click();
  await page.waitForFunction(() => document.querySelector("#verBody .ver-list").children.length === 1);
  await page.locator(".toast-action").last().click();
  await page.waitForFunction(() => document.querySelector("#verBody .ver-list").children.length === 2);
  check("usunięcie wersji i „Cofnij”", true);
  await page.locator(".ver-all").first().click();
  await page.locator(".ver-empty").waitFor();
  l = await lists(page);
  check("„Usuń wszystkie” czyści tylko ten dokument", l.length === 1 && l[0].name === "umowa.docx" && l[0].rows.length === 3, l);

  // limity: najstarsze pierwsze, także kopie innych dokumentów
  await page.evaluate(() => { dwbVersions.limits.perDoc = 2; });
  for (const x of [" C1", " C2", " C3"]) { await edit(page, x); await save(page); }
  l = await lists(page);
  check("limit liczby wersji", l[0].rows.length === 2 && !/sprzed/.test(l[0].rows.join()), l);
  await page.evaluate(() => { dwbVersions.limits.total = 1; });
  await edit(page, " C4");
  await save(page);
  l = await lists(page);
  check("limit rozmiaru: zostaje najnowsza", l.length === 1 && l[0].rows.length === 1, l);
  const left = await page.evaluate(async () => {
    const s = (await dwbComfort.db()).transaction("version-bytes").objectStore("version-bytes").count();
    return new Promise((r) => { s.onsuccess = () => r(s.result); });
  });
  check("usunięte kopie nie zajmują miejsca", left === 1, left);

  // magazyn odmawia: plik i tak zapisany, krótka informacja, jeden raz
  await page.evaluate(() => {
    Object.assign(dwbVersions.limits, { perDoc: 20, total: 1e8 });
    window.__put = IDBObjectStore.prototype.put;
    IDBObjectStore.prototype.put = () => { throw new DOMException("pełno", "QuotaExceededError"); };
  });
  await edit(page, " MIMO-BLEDU");
  await save(page);
  check("pełny magazyn: „Zapisz” działa i jest informacja", (await onDisk("b")).includes("MIMO-BLEDU") && !(await page.evaluate(() => hasUnsavedChanges)) && (await page.locator(".toast", { hasText: "brakuje miejsca" }).count()) === 1);
  await page.evaluate(() => { IDBObjectStore.prototype.put = window.__put; });
  l = await lists(page);
  check("nieudany zapis kopii nie kasuje starych", l[0]?.rows.length === 1, l);
  await page.context().close();
}

// Baza sprzed tej funkcji (wersja 1): „Ostatnio otwierane” zostają, a stare okno apki nie wiesza zapisu
async function upgrade(browser) {
  label = "stara baza";
  const context = await browser.newContext({ serviceWorkers: "block", locale: "pl-PL", acceptDownloads: true });
  await context.addInitScript(() => { sessionStorage.setItem("introPlayed", "true"); window.__dwbAutoDialog = "accept"; delete window.showSaveFilePicker; });
  const old = await context.newPage();
  await old.goto(new URL("manifest.json", APP_URL).href);
  await old.evaluate(() => new Promise((done, fail) => {
    const r = indexedDB.open("dwb-recent", 1);
    r.onupgradeneeded = () => r.result.createObjectStore("files", { keyPath: "id" }).put({ id: "x|1", name: "stary.docx", size: 1, type: "", openedAt: Date.now(), bytes: new Uint8Array(1) });
    r.onsuccess = () => { window.__db = r.result; done(); };
    r.onerror = fail;
  }));
  const page = await context.newPage();
  await boot(page);
  await page.setInputFiles("#fileInput", { name: "umowa.docx", mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document", buffer: Buffer.from(SAMPLE) });
  await page.waitForFunction(() => !!document.querySelector(".docx-preview-host p") && document.getElementById("loadingOverlay").classList.contains("hidden"));
  await edit(page, " X");
  await save(page);
  check("apka otwarta w starszym oknie: zapis działa, jest informacja", !(await page.evaluate(() => hasUnsavedChanges)) && (await page.locator(".toast", { hasText: "bez kopii" }).count()) === 1);
  await old.close();
  await edit(page, " Y");
  await save(page);
  const l = await lists(page);
  check("po zamknięciu starego okna kopie powstają", l.length === 1 && l[0].rows.length >= 1, l);
  await boot(page);
  check("„Ostatnio otwierane” zostały", await page.locator(".recent-name", { hasText: "stary.docx" }).waitFor({ timeout: 5000 }).then(() => true, () => false));
  await context.close();
}

async function phone(browser) {
  label = "webkit 390";
  const page = await newPage(browser, { viewport: { width: 390, height: 844 }, hasTouch: true, isMobile: true });
  const open = async (name, bytes) => {
    await page.setInputFiles("#fileInput", { name, mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document", buffer: Buffer.from(bytes) });
    await page.waitForFunction((n) => currentFileName === n && !!document.querySelector(".docx-preview-host p") && document.getElementById("loadingOverlay").classList.contains("hidden"), name);
  };
  const download = async () => {
    const [dl] = await Promise.all([page.waitForEvent("download"), save(page)]);
    return { name: dl.suggestedFilename(), bytes: fs.readFileSync(await dl.path()) };
  };
  await open("umowa.docx", SAMPLE);
  await edit(page, " RAZ");
  await download();
  await edit(page, " DWA");
  const file = await download();
  let l = await lists(page);
  check("pobrania też zostawiają kopie", file.name === "umowa_edited.docx" && l.length === 1 && l[0].rows.length === 3, { file: file.name, l });

  await boot(page);
  await open(file.name, file.bytes);
  l = await lists(page);
  check("ten sam plik po zamknięciu aplikacji", l.length === 1 && l[0].name === null && l[0].rows.length === 3, l);
  const ui = await page.evaluate(() => {
    const box = document.getElementById("panel-versions");
    const small = [...box.querySelectorAll("#verBody button")].filter((b) => b.getBoundingClientRect().height < 44).length;
    return { small, wide: box.scrollWidth - box.clientWidth, page: document.documentElement.scrollWidth, hint: box.querySelector(".hint").textContent };
  });
  check("390 px: nic nie wystaje, przyciski na palec, uczciwy opis", !ui.small && ui.wide <= 0 && ui.page <= 390 && /tylko w tej przeglądarce/.test(ui.hint) && /nie jest kopia zapasowa/.test(ui.hint), ui);

  await page.evaluate(() => { setLanguage("en"); });
  await page.locator("#verBody .btn", { hasText: "Compare" }).first().waitFor();
  check("po angielsku", /not a backup/.test(await page.locator("#panel-versions .hint").first().textContent()));

  // obcy plik o tej samej nazwie i innej treści
  await boot(page);
  await open(file.name, [...fs.readFileSync(path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../../docs/samples/sample.docx"))]);
  l = await lists(page);
  check("inny dokument o tej samej nazwie nie przejmuje listy", l.length === 1 && l[0].name === file.name, l);
  await page.context().close();
}

for (const [engine, run] of [["chromium", computer], ["chromium", upgrade], ["webkit", phone]]) {
  if (process.env.ENGINE && process.env.ENGINE !== engine) continue;
  const browser = await pw[engine].launch();
  try { await run(browser); } catch (e) { check("test dobiegł końca", false, e.message); }
  await browser.close();
}
process.exit(failed ? 1 : 0);
