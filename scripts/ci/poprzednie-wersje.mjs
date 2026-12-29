// „Poprzednie wersje” (app/doc-versions.js): kopia przy każdym zapisie, lista po ponownym otwarciu, Otwórz / Porównaj / Usuń,
// limity i błąd magazynu, który nie psuje „Zapisz”. Chromium: prawdziwe uchwyty plików (OPFS), WebKit: telefon i pobieranie jak w Safari.
import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";
import pw from "playwright";
import "../evaluate-reply.cjs";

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
  context.setDefaultTimeout(10000);
  await context.addInitScript(() => { sessionStorage.setItem("introPlayed", "true"); window.__dwbAutoDialog = "accept"; });
  await context.addInitScript(tasks);
  const page = await context.newPage();
  page.on("pageerror", (e) => check("bez błędów JavaScriptu", false, e.message));
  await boot(page);
  return page;
}
// Dłuższa praca: start, potem czekanie na znacznik końca. evaluate() czekające na obietnicę bywa pod obciążeniem
// zrywane przez Chrome („Promise was collected” = w Playwright „Execution context was destroyed”), choć praca się skończyła.
const tasks = () => { window.__task = (p) => { window.__done = ""; p.then(() => { window.__done = "ok"; }, (e) => { window.__done = String(e); }); }; };
const finished = async (page) => {
  const how = await (await page.waitForFunction(() => window.__done, null, { timeout: 20000 })).jsonValue();
  if (how !== "ok") throw new Error(how);
};
const edit = async (page, text) => { await page.evaluate((x) => __task(applyDocumentEdit({ op: "affix", prefix: "", suffix: x, scope: "all" })), text); await finished(page); };
const save = async (page) => { await page.evaluate(() => __task(saveDocument().then(() => dwbVersions._idle()))); await finished(page); };
const saveAs = async (page) => { await page.evaluate(() => __task(saveDocumentAs().then(() => dwbVersions._idle()))); await finished(page); };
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

// zapisane w bazie: [{ name, n, names }] i liczba kopii z treścią
const store = (page) => page.evaluate(async () => {
  await dwbVersions._idle();
  const tr = (await dwbComfort.db()).transaction(["versions", "version-bytes"]);
  const get = (q) => new Promise((ok) => { q.onsuccess = () => ok(q.result); });
  const [docs, bytes] = await Promise.all([get(tr.objectStore("versions").getAll()), get(tr.objectStore("version-bytes").count())]);
  return { bytes, docs: docs.filter((d) => d.list).map((d) => ({ name: d.name, n: d.list.length, names: d.list.map((v) => v.name) })) };
});
const toasts = (page, hasText) => page.locator(".toast", { hasText }).count();
// pliki na dysku (OPFS): disk.write / disk.read / disk.open
const installDisk = (page, bytes) => page.evaluate(async (b) => {
  await ensureDocLibs(true); // JSZip dociąga się w wolnej chwili po starcie, a seed() używa go przed otwarciem pliku
  const at = async (n) => (await navigator.storage.getDirectory()).getFileHandle(n, { create: true });
  const xmlOf = async (data) => (await JSZip.loadAsync(data)).file("word/document.xml").async("string");
  window.disk = {
    at,
    put: async (n, data) => { const w = await (await at(n)).createWritable(); await w.write(data); await w.close(); },
    seed: async (n, word) => {
      const zip = await JSZip.loadAsync(new Uint8Array(b));
      zip.file("word/document.xml", (await zip.file("word/document.xml").async("string")).replace("</w:t>", ` ${word}</w:t>`));
      await disk.put(n, await zip.generateAsync({ type: "uint8array" }));
    },
    read: async (n) => xmlOf(await (await FileSystemFileHandle.prototype.getFile.call(await at(n))).arrayBuffer()),
    open: async (n) => { const h = await at(n); await openDocumentFiles([{ file: await h.getFile(), handle: h }]); },
    has: async (word) => { // w ilu kopiach jest to słowo
      const q = (await dwbComfort.db()).transaction("version-bytes").objectStore("version-bytes").getAll();
      const all = await new Promise((ok) => { q.onsuccess = () => ok(q.result); });
      return (await Promise.all(all.map(xmlOf))).filter((x) => x.includes(word)).length;
    },
  };
}, bytes);

// Poprawki po recenzji PR #36
async function review(browser) {
  label = "recenzja";
  let page = await newPage(browser, { viewport: { width: 1280, height: 900 } });
  const seed = (n, w) => page.evaluate(([a, b]) => disk.seed(a, b), [n, w]);
  const open = async (n) => { await page.evaluate((a) => __task(disk.open(a)), n); await finished(page); };
  const change = async (x) => { await edit(page, x); await save(page); };
  const count = (s, n) => s.docs.find((d) => d.name === n)?.n || 0;
  await installDisk(page, SAMPLE);
  for (const n of ["a.docx", "b.docx", "c.docx"]) await seed(n, `PLIK-${n[0]}`);

  // 1. wspólny limit: najpierw oddaje dokument, który rośnie
  await open("a.docx"); await change(" 1"); await change(" 2");
  await open("b.docx"); await change(" 1"); await change(" 2");
  await page.evaluate(async () => {
    const q = (await dwbComfort.db()).transaction("versions").objectStore("versions").getAll();
    const docs = await new Promise((ok) => { q.onsuccess = () => ok(q.result); });
    dwbVersions.limits.total = docs.flatMap((d) => d.list || []).reduce((n, v) => n + v.size, 0) + 10;
  });
  await change(" 3"); await change(" 4");
  let s = await store(page);
  check("limit: rosnący dokument oddaje swoje stare kopie, cudze zostają", count(s, "a.docx") === 3 && count(s, "b.docx") >= 2 && !(await toasts(page, "innych dokumentów")), s);
  await page.evaluate(async () => { // miejsca na jedną kopię każdego dokumentu
    const q = (await dwbComfort.db()).transaction("versions").objectStore("versions").getAll();
    const docs = await new Promise((ok) => { q.onsuccess = () => ok(q.result); });
    dwbVersions.limits.total = docs.reduce((n, d) => n + (d.list ? d.list[d.list.length - 1].size : 0), 0) + 500;
  });
  await change(" 5");
  s = await store(page);
  check("limit: innemu zostaje najnowsza kopia i jest informacja", count(s, "a.docx") === 1 && count(s, "b.docx") === 1 && (await toasts(page, "innych dokumentów")) >= 1, s);
  await page.evaluate(() => { dwbVersions.limits.total = 1e8; });

  // 2. „Zapisz jako” na istniejący plik
  await seed("a.docx", "ZEWNATRZ"); // zmieniony w innym programie
  await open("c.docx");
  await page.evaluate(() => { window.showSaveFilePicker = () => disk.at("a.docx"); });
  await edit(page, " Z-C");
  await saveAs(page);
  s = await store(page);
  const a = s.docs.find((d) => d.name === "a.docx");
  check("„Zapisz jako”: kopią „przed” jest treść nadpisanego pliku, nie obcy dokument", a?.n === 3 && a.names.every((n) => n === "a.docx") && (await page.evaluate(() => disk.has("ZEWNATRZ"))) === 1, s);
  await seed("d.docx", "PLIK-d");
  await open("d.docx");
  // prawdziwe okno Chrome czyści wybrany plik, zanim aplikacja go zobaczy
  await page.evaluate(() => { window.showSaveFilePicker = async () => { await disk.put("a.docx", new Uint8Array()); return disk.at("a.docx"); }; });
  await edit(page, " Z-D");
  await saveAs(page);
  s = await store(page);
  check("„Zapisz jako” na plik wyczyszczony przez Chrome: bez obcego dokumentu", count(s, "a.docx") === 4 && s.docs.find((d) => d.name === "a.docx").names.every((n) => n === "a.docx"), s);
  await open("c.docx");
  await page.evaluate(() => { window.showSaveFilePicker = () => disk.at("nowy.docx"); });
  await edit(page, " NOWY");
  await saveAs(page);
  const l = await lists(page);
  check("kopia o innej nazwie pokazuje swoją nazwę", /z pliku c\.docx/.test(l[0].rows[1]) && !/z pliku/.test(l[0].rows[0]), l);

  // 3. dysk nie odpowiada
  await edit(page, " BEZ-ODPOWIEDZI");
  await page.evaluate(() => { window.__get = FileSystemFileHandle.prototype.getFile; FileSystemFileHandle.prototype.getFile = () => new Promise(() => {}); });
  const done = await page.evaluate(() => Promise.race([saveDocument().then(() => true), new Promise((r) => { setTimeout(() => r(false), 4000); })]));
  await page.evaluate(() => { FileSystemFileHandle.prototype.getFile = window.__get; disk.read = async (n) => (await JSZip.loadAsync(await (await (await disk.at(n)).getFile()).arrayBuffer())).file("word/document.xml").async("string"); });
  check("stary plik się nie odczytuje: „Zapisz” i tak zapisuje", done && (await page.evaluate(() => disk.read("nowy.docx"))).includes("BEZ-ODPOWIEDZI"), done);

  // 5. usunięta treść nie wraca, a okno mówi o „Ostatnio otwieranych”
  await seed("t.docx", "ZZTAJNE");
  await open("t.docx"); await change(" 1");
  await page.evaluate(() => { window.__dwbAutoDialog = (o) => { window.__asked = o.message; return true; }; });
  await openPanel(page);
  await page.locator(".ver-all").first().click();
  await page.locator(".ver-empty").waitFor();
  check("„Usuń wszystkie”: mówi, że kopia zostaje w „Ostatnio otwieranych”", /Ostatnio otwieranych/.test(await page.evaluate(() => window.__asked)));
  check("po usunięciu klawiatura zostaje w panelu", await page.evaluate(() => document.getElementById("verBody").contains(document.activeElement)));
  await boot(page); await installDisk(page, SAMPLE); // także po zamknięciu aplikacji
  await open("t.docx");
  await page.evaluate(async () => { // ten sam dokument bez usuniętego słowa
    const zip = await JSZip.loadAsync(originalFileBytes);
    zip.file("word/document.xml", (await zip.file("word/document.xml").async("string")).replaceAll("ZZTAJNE", "x"));
    await reloadFromBytes(await zip.generateAsync({ type: "uint8array" })); setDirtyState(true);
  });
  await save(page);
  s = await store(page);
  check("usunięta treść nie wraca przy następnym zapisie", count(s, "t.docx") === 1 && (await page.evaluate(() => disk.has("ZZTAJNE"))) === 0, s);

  // 4. bez otwartego dokumentu
  await boot(page); await installDisk(page, SAMPLE);
  await openPanel(page);
  const names = await page.locator(".ver-doc .ver-name").allTextContents();
  check("bez dokumentu: lista wszystkich dokumentów z kopiami", s.docs.length === names.length && names.includes("a.docx") && names[0] === "t.docx" && !(await page.locator("#panel-stats").isVisible()), names);
  await page.locator(".ver-doc", { hasText: "a.docx" }).locator("summary").click();
  await page.locator(".ver-doc", { hasText: "a.docx" }).locator(".recent-del").first().click();
  await page.locator(".toast-action").last().click(); // Cofnij
  await page.waitForFunction(() => [...document.querySelectorAll(".ver-doc")].some((d) => d.open && d.querySelectorAll(".ver-item").length === 4));
  check("lista zamkniętego dokumentu: usunięcie i „Cofnij” jej nie zwijają", true);
  await page.locator(".ver-doc", { hasText: "a.docx" }).getByRole("button", { name: /^Otwórz/ }).nth(2).click();
  await page.waitForFunction(() => /^a \(wersja/.test(currentFileName) && dwbOpenDocs.list().length === 1);
  check("wersja zamkniętego dokumentu się otwiera", (await text(page)).includes("ZEWNATRZ"));

  // drobiazg 4: otwarta starsza kopia, na liście nowsza
  await openPanel(page);
  await page.locator(".ver-item").first().getByRole("button", { name: /^Porównaj/ }).click();
  await page.locator("#compareResults .compare-item").first().waitFor();
  check("Porównaj z nowszą wersją: kierunek właściwy", (await page.evaluate(() => document.querySelector("#compareNewer .is-on").dataset.newer)) === "reference");

  await boot(page);
  await openPanel(page);
  await page.getByRole("button", { name: "Usuń wszystkie kopie z tego urządzenia" }).click();
  await page.locator(".ver-doc").first().waitFor({ state: "detached" });
  s = await store(page);
  check("„Usuń wszystkie kopie z tego urządzenia” nie zostawia nic", s.bytes === 0 && !s.docs.length, s);

  // drobiazg 2: pierwszy zapis tego samego pliku w dwóch oknach naraz
  await installDisk(page, SAMPLE);
  await seed("okna.docx", "OKNA");
  const other = await page.context().newPage();
  await boot(other); await installDisk(other, SAMPLE);
  for (const [i, p] of [page, other].entries()) { await p.evaluate(() => disk.open("okna.docx")); await edit(p, ` OKNO${i}`); }
  await Promise.all([page, other].map((p) => p.evaluate(async () => {
    const h = await disk.at("okna.docx");
    dwbVersions.saved(await buildDocumentForSave(), { name: "okna.docx", handle: h });
    await dwbVersions._idle();
  })));
  s = await store(page);
  check("dwa okna naraz: jedna historia", s.docs.length === 1 && s.docs[0].n === 3, s);
  await other.close();

  // 7. brak miejsca na szkic: ustępują stare kopie
  await page.evaluate(() => {
    const put = IDBObjectStore.prototype.put, del = IDBObjectStore.prototype.delete;
    let free = false;
    IDBObjectStore.prototype.delete = function (k) { if (this.name === "version-bytes") free = true; return del.call(this, k); };
    IDBObjectStore.prototype.put = function (...x) { if (this.name === "bytes" && !free) throw new DOMException("pełno", "QuotaExceededError"); return put.apply(this, x); };
  });
  await edit(page, " SZKIC-WAZNY");
  const kept = await page.evaluate(() => dwbDrafts.carryOverReload());
  const after = await store(page);
  check("brak miejsca: szkic zapisany kosztem najstarszej kopii, jest informacja", kept && after.docs[0].n < 3 && (await toasts(page, "szkic")) >= 1, { kept, after });

  // drobiazg 3: „sprzed zapisu” z „Ostatnio otwieranych” ma datę pliku
  await page.context().close();
  page = await newPage(browser, { viewport: { width: 1280, height: 900 } });
  await page.evaluate(async (b) => { delete window.showSaveFilePicker; await openDocumentFiles([{ file: new File([new Uint8Array(b)], "dawny.docx", { lastModified: Date.UTC(2020, 4, 5, 12) }) }]); }, SAMPLE);
  await page.waitForFunction(() => dwbComfort.hasRecent(["dawny.docx"]));
  await boot(page);
  await page.locator(".recent-open", { hasText: "dawny.docx" }).click();
  await page.waitForFunction(() => currentFileName === "dawny.docx" && document.getElementById("loadingOverlay").classList.contains("hidden"));
  await page.evaluate(() => { delete window.showSaveFilePicker; window.showSaveFilePicker = undefined; });
  await change(" X");
  const old = await lists(page);
  check("plik z „Ostatnio otwieranych”: prawdziwa data", /2020/.test(old[0].rows[1]), old);
  await page.context().close();
}

async function computer(browser) {
  label = "chromium";
  const page = await newPage(browser, { viewport: { width: 1280, height: 900 } });
  const openDisk = async (dir) => {
    await page.evaluate((d) => __task((async () => {
      const h = await (await (await navigator.storage.getDirectory()).getDirectoryHandle(d)).getFileHandle("umowa.docx");
      await openDocumentFiles([{ file: await h.getFile(), handle: h }]);
    })()), dir);
    await finished(page);
  };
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

  // ekran Plik otwarty tuż po zamknięciu: zegar chowania z zamknięcia wypada przed najbliższą klatką (zajęta maszyna)
  const shown = await page.evaluate(async () => {
    const wait = (ms) => new Promise((r) => { setTimeout(r, ms); });
    const raf = window.requestAnimationFrame;
    dwbBackstage.open("info");
    await wait(100);
    dwbBackstage.close();
    window.requestAnimationFrame = (f) => setTimeout(() => raf(f), 400);
    dwbBackstage.open("info");
    window.requestAnimationFrame = raf;
    await wait(700);
    return dwbBackstage.isOpen();
  });
  check("ekran Plik otwarty zaraz po zamknięciu zostaje na ekranie", shown);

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
  await context.addInitScript(tasks);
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
  const second = await context.newPage();
  await boot(second);
  const recent = second.locator("#recentFiles");
  check("„Ostatnio otwierane” wyjaśnia, dlaczego listy nie ma", await recent.getByText("w drugim oknie").waitFor({ timeout: 5000 }).then(() => true, () => false));
  await old.close();
  check("lista wraca sama po zamknięciu starego okna", await recent.locator(".recent-name", { hasText: "stary.docx" }).waitFor({ timeout: 5000 }).then(() => true, () => false));
  await second.close();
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
    // WebKit liczy wysokość w ułamkach i ten sam przycisk ma raz 44,00006, raz 43,99997 px: porównujemy z dokładnością do 0,01 px
    const small = [...box.querySelectorAll("#verBody button")].map((b) => Math.round(b.getBoundingClientRect().height * 100) / 100).filter((h) => h < 44);
    return { small, wide: box.scrollWidth - box.clientWidth, page: document.documentElement.scrollWidth, hint: box.querySelector(".hint").textContent };
  });
  check("390 px: nic nie wystaje, przyciski na palec, uczciwy opis", !ui.small.length && ui.wide <= 0 && ui.page <= 390 && /tylko w tej przeglądarce/.test(ui.hint) && /nie jest kopia zapasowa/.test(ui.hint), ui);

  // „Przywróć” szkic bez zapisu w tej sesji: dalej ta sama historia
  await edit(page, " PO-SZKICU");
  await page.waitForFunction(() => !!dwbVersions.snapshot().id, null, { timeout: 4000 }).catch(() => {});
  await page.evaluate(() => dwbDrafts.carryOverReload());
  await boot(page);
  await page.waitForFunction((n) => currentFileName === n && hasUnsavedChanges, file.name);
  await download();
  l = await lists(page);
  check("odzyskany szkic zapisuje się do tej samej historii", l.length === 1 && l[0].name === null && l[0].rows.length === 4, l);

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

for (const [engine, run] of [["chromium", computer], ["chromium", upgrade], ["chromium", review], ["webkit", phone]]) {
  if (process.env.ENGINE && process.env.ENGINE !== engine) continue;
  if (process.env.PART && process.env.PART !== run.name) continue; // PART=review: jedna część
  const browser = await pw[engine].launch();
  try { await run(browser); } catch (e) { check("test dobiegł końca", false, e.message); }
  await browser.close();
}
process.exit(failed ? 1 : 0);
