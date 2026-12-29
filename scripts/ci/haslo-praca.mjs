// @ts-check
// Praca z plikiem .docx z hasłem od otwarcia do ponownego otwarcia, przez prawdziwe okno hasła. Pilnuje dwóch rzeczy:
// plik wraca na dysk dalej z hasłem, a na urządzeniu nie zostaje ani treść dokumentu, ani hasło (każdy zapis do IndexedDB,
// localStorage, sessionStorage i Cache Storage jest sprawdzany w chwili zapisu, a na końcu przeglądane jest wszystko, co leży).
import { readFileSync, writeFileSync, mkdtempSync, rmSync } from "node:fs";
import { createRequire } from "node:module";
import os from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";
import pw from "playwright";
import { loadOfficeCrypt } from "../../lib/office-crypt/office-crypt.mjs";
import "../evaluate-reply.cjs";

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../..");
const at = (/** @type {string} */ p) => path.join(ROOT, p);
const JSZip = createRequire(import.meta.url)("../../lib/jszip.min.js");
const APP_URL = process.env.APP_URL || "http://127.0.0.1:7823/";
const PASS = "Zażółć gęślą 1ż";
const SECRET = "Tajnatresc7731"; // jest w pliku od początku
const TYPED = "Wpisanesekretnie"; // dopisane w aplikacji
const NEEDLES = [SECRET, TYPED, PASS, "Zażółć"];
const dir = mkdtempSync(path.join(os.tmpdir(), "dwb-haslo-"));

let failed = 0;
const checker = (/** @type {string} */ label) => (/** @type {string} */ name, /** @type {unknown} */ ok, /** @type {unknown} */ info = "") => { if (!ok) failed++; console.log(`${ok ? "OK  " : "FAIL"} [${label}] ${name}${ok ? "" : ` ${JSON.stringify(info)}`}`); };

// ── klocek i pliki próbne ───────────────────────────────────────────────────
for (const f of ["office-crypt.wasm", "office-crypt.mjs"]) checker("node")(`lib/ i rust/ mają ten sam ${f}`, readFileSync(at(`lib/office-crypt/${f}`)).equals(readFileSync(at(`rust/office-crypt/${f}`))));
const crypt = await loadOfficeCrypt(readFileSync(at("lib/office-crypt/office-crypt.wasm")));
const docXml = async (/** @type {Uint8Array} */ zip) => (await JSZip.loadAsync(zip)).file("word/document.xml").async("string");
const plain = await (async () => {
  const zip = await JSZip.loadAsync(readFileSync(at("docs/samples/headings-sample.docx")));
  const xml = await zip.file("word/document.xml").async("string");
  zip.file("word/document.xml", xml.replace(/(<w:t(?: [^>]*)?>)/, `$1${SECRET} `));
  return new Uint8Array(await zip.generateAsync({ type: "uint8array", compression: "DEFLATE" }));
})();
const put = (/** @type {string} */ name, /** @type {Uint8Array} */ bytes) => { const p = path.join(dir, name); writeFileSync(p, bytes); return p; };
const LOCKED = put("umowa.docx", await crypt.encrypt(plain, PASS));
const SECOND = put("aneks.docx", await crypt.encrypt(plain, "drugie"));
const PLAIN = at("docs/samples/sample.docx");
const PICTURE = put("zdjecie.docx", await crypt.encrypt(new Uint8Array(readFileSync(at("docs/samples/przewodnik.docx"))), PASS));
const STANDARD = at("rust/office-crypt/fixtures/standard_password.docx"); // stary format Worda 2007, bez sumy kontrolnej
// jeden zmieniony bajt, przy którym odszyfrowanie „się udaje”, a dopiero suma w ZIP pokazuje, że treść jest inna
const TAMPERED = await (async () => {
  const good = new Uint8Array(readFileSync(STANDARD));
  for (let i = good.length - 1500; i > 1000; i -= 16) {
    const bad = good.slice();
    bad[i] ^= 1;
    const zip = await crypt.decrypt(bad, "Password1234_").catch(() => null);
    if (!zip || Buffer.from(zip).equals(Buffer.from(await crypt.decrypt(good, "Password1234_")))) continue;
    if (!(await JSZip.loadAsync(zip).then(() => true, () => false))) continue;
    if (await JSZip.loadAsync(zip, { checkCRC32: true }).then(() => false, () => true)) return put("zepsuty-2007.docx", bad);
  }
  throw new Error("nie udało się przygotować uszkodzonego pliku");
})();
const isLocked = (/** @type {ArrayLike<number>} */ b) => b[0] === 0xd0 && b[1] === 0xcf;

// ── strażnik wycieków (w stronie) ───────────────────────────────────────────
function guard(/** @type {string[]} */ needles) {
  const w = /** @type {any} */ (window);
  sessionStorage.setItem("introPlayed", "true");
  /** @type {string[]} */
  const leaks = [];
  /** @type {[string, Uint8Array][]} */
  const zips = []; // dokumenty bez hasła: czy w środku jest szukany tekst
  const dec = new TextDecoder("latin1");
  const utf8 = needles.map((n) => dec.decode(new TextEncoder().encode(n)));
  const utf16 = needles.map((n) => dec.decode(new Uint8Array(Uint16Array.from(n, (c) => c.charCodeAt(0)).buffer)));
  const b64 = needles.map((n) => { const s = String.fromCharCode(...new TextEncoder().encode(n)); return btoa(s.slice(0, s.length - (s.length % 3))); });
  const inText = (/** @type {string} */ s) => needles.some((n, i) => s.includes(n) || s.includes(encodeURIComponent(n)) || s.includes(b64[i]));
  // co znaleziono: tekst wprost albo dokument .docx bez hasła
  const look = (/** @type {any} */ v, seen = new Set()) => {
    if (typeof v === "string") return inText(v) ? "tekst" : "";
    if (!v || typeof v !== "object" || seen.has(v)) return "";
    seen.add(v);
    if (v instanceof ArrayBuffer || ArrayBuffer.isView(v)) {
      const b = v instanceof ArrayBuffer ? new Uint8Array(v) : new Uint8Array(v.buffer, v.byteOffset, v.byteLength);
      if (b[0] === 0x50 && b[1] === 0x4b) { zips.push([w.__where, b.slice()]); return ""; }
      const s = dec.decode(b);
      return utf8.some((n) => s.includes(n)) || utf16.some((n) => s.includes(n)) ? "tekst w bajtach" : "";
    }
    if (v instanceof Blob) return "plik zamiast bajtów";
    if (v instanceof Map || v instanceof Set) return look([...v], seen);
    for (const k of Object.keys(v)) { const r = inText(k) ? "tekst" : look(v[k], seen); if (r) return `${k}: ${r}`; }
    return "";
  };
  const unzip = async () => {
    const out = [];
    for (const [where, b] of zips.splice(0)) for (const f of Object.values((await w.JSZip.loadAsync(b)).files)) {
      const s = dec.decode(await /** @type {any} */ (f).async("uint8array"));
      if (utf8.some((n) => s.includes(n))) { out.push(`${where}: dokument bez hasła (${/** @type {any} */ (f).name})`); break; }
    }
    return out;
  };
  w.__leaks = async () => [...leaks, ...(await unzip())];
  const note = (/** @type {string} */ where, /** @type {any} */ v) => { w.__where = where; const r = look(v); if (r) leaks.push(`${where}: ${r}`); };
  for (const m of /** @type {const} */ (["put", "add"])) {
    const orig = IDBObjectStore.prototype[m];
    IDBObjectStore.prototype[m] = function (/** @type {any[]} */ ...a) { note(`IndexedDB ${this.name}`, a); return /** @type {any} */ (orig).apply(this, a); };
  }
  const set = Storage.prototype.setItem;
  Storage.prototype.setItem = function (k, v) { note(`${this === sessionStorage ? "sessionStorage" : "localStorage"} ${k}`, [k, v]); return set.call(this, k, v); };
  w.__scan = async () => {
    const out = [];
    let seen = 0;
    const hit = (/** @type {string} */ where, /** @type {any} */ v) => { seen++; w.__where = where; const r = look(v); if (r) out.push(`${where}: ${r}`); };
    for (const s of [localStorage, sessionStorage]) for (let i = 0; i < s.length; i++) hit(`storage ${s.key(i)}`, [s.key(i), s.getItem(/** @type {string} */ (s.key(i)))]);
    for (const { name } of await indexedDB.databases()) {
      const db = await new Promise((ok, no) => { const r = indexedDB.open(/** @type {string} */ (name)); r.onsuccess = () => ok(r.result); r.onerror = () => no(r.error); });
      for (const s of db.objectStoreNames) {
        const all = await new Promise((ok) => { const r = db.transaction(s).objectStore(s).getAll(); r.onsuccess = () => ok(r.result); });
        all.forEach((/** @type {any} */ v) => hit(`IndexedDB ${name}/${s}`, v));
      }
      db.close();
    }
    for (const k of await caches.keys()) {
      const c = await caches.open(k);
      for (const r of await c.keys()) hit(`cache ${k} ${r.url}`, [r.url, await (await c.match(r))?.arrayBuffer()]);
    }
    return { out: [...out, ...(await unzip())], seen };
  };
}

/** @param {import("playwright").Browser} browser @param {boolean} phone @param {ReturnType<typeof checker>} check */
async function session(browser, phone, check) {
  const context = await browser.newContext({ locale: "pl-PL", acceptDownloads: true, ...(phone ? { viewport: { width: 390, height: 844 }, hasTouch: true, isMobile: true } : { viewport: { width: 1280, height: 900 } }) });
  context.setDefaultTimeout(15000);
  await context.addInitScript(guard, NEEDLES);
  const page = await context.newPage();
  page.on("pageerror", (e) => check("bez błędów JavaScriptu", false, e.message));
  /** @type {import("playwright").Download[]} */
  const downloads = [];
  page.on("download", (d) => downloads.push(d));
  const js = (/** @type {string} */ code) => page.evaluate(code);
  const until = async (/** @type {string} */ code) => { for (let i = 0; !(await js(code)); i++) { if (i > 300) throw new Error(`nie doczekano: ${code}`); await page.waitForTimeout(50); } };
  /** @type {string[]} */
  const leaks = []; // z całej sesji: przeładowanie strony czyści listę w stronie
  const collect = async () => { leaks.push(...(await js(`window.__leaks ? __leaks() : []`))); return leaks; };
  const boot = async () => { await collect(); await page.goto(APP_URL, { waitUntil: "load" }); await js(`document.getElementById("heroSplash")?.remove()`); };
  const dlg = page.locator("dialog.app-dialog[open]").last();
  const field = dlg.locator("input[type=password]");
  const main = dlg.locator(".btn.primary, .btn.danger").first();
  const cancel = dlg.locator(".app-dialog-btn").last();
  const pass = async (/** @type {string} */ p) => { await field.waitFor(); await field.fill(p); await main.click(); };
  const isOpen = (/** @type {string} */ name) => until(`currentFileName === ${JSON.stringify(name)} && !document.querySelector("dialog.app-dialog[open]") && !!document.querySelector(".docx-preview-host p")`).then(() => js(`dwbOpenDocs._idle().then(() => true)`));
  const open = async (/** @type {string} */ file, p = "") => { await page.setInputFiles("#fileInput", file); if (p) await pass(p); await isOpen(path.basename(file)); };
  // plik z uchwytem, jak „Otwórz” w Chrome; to, co trafia na dysk, zostaje w __h[nazwa].written
  const openHandle = async (/** @type {string} */ file, p = "") => {
    const name = path.basename(file);
    await page.evaluate(([name, bytes]) => {
      const w = /** @type {any} */ (window);
      let b = new Uint8Array(/** @type {number[]} */ (bytes));
      w.__h = w.__h || {};
      const h = w.__h[/** @type {string} */ (name)] = { kind: "file", name, written: null, opened: 0, queryPermission: async () => "granted", requestPermission: async () => "granted", isSameEntry: async (/** @type {any} */ o) => o === h,
        getFile: async () => new File([b], /** @type {string} */ (name)),
        clear: () => { b = h.written = new Uint8Array(0); }, // jak Chrome po wskazaniu istniejącego pliku w oknie zapisu
        createWritable: async () => { h.opened++; let x = /** @type {any} */ (null); return { write: async (/** @type {any} */ y) => { x = y; }, close: async () => { b = new Uint8Array(x); h.written = b; }, abort: async () => {} }; } };
      void h.getFile().then((f) => w.openDocumentFiles([{ file: f, handle: h }]));
    }, /** @type {const} */ ([name, [...readFileSync(file)]]));
    if (p) await pass(p);
    await isOpen(name);
  };
  const written = async (/** @type {string} */ name) => new Uint8Array(await js(`[...(__h[${JSON.stringify(name)}].written || [])]`));
  const editable = async () => { await js(`appFrame.setReadOnly(false)`); await until(`!inlineLocksPending && !!document.querySelector(".docx-edit-root .docx-editable-p")`); };
  const type = async (/** @type {string} */ text) => {
    await editable();
    await js(`focusParagraphAtOffset(0, 0)`);
    await page.keyboard.type(text);
    await until(`!!hasUnsavedChanges`);
  };
  // polecenie, które po drodze pyta (np. „Nadpisać oryginalny plik?”): każde pytanie dostaje główny przycisk
  const run = async (/** @type {string} */ code, answer = main) => {
    await js(`(() => { window.__done = ""; Promise.resolve(${code}).then(() => { window.__done = "ok"; }, (e) => { window.__done = String(e); }); })()`);
    const asked = [];
    for (let i = 0; !(await js(`window.__done`)); i++) {
      if (i > 300) throw new Error(`stoi: ${code}`);
      if (await dlg.isVisible()) { asked.push(await dlg.innerText()); await answer.click(); }
      await page.waitForTimeout(50);
    }
    return asked.join(" | ");
  };
  const save = () => run(`saveDocument().then(() => dwbVersions._idle())`);
  const shown = () => js(`document.querySelector(".docx-preview-host")?.textContent || ""`);
  const toasts = () => js(`[...document.querySelectorAll("#toastContainer .toast-msg")].map((n) => n.textContent).join(" | ")`);
  const hush = () => js(`document.querySelectorAll("#toastContainer > *").forEach((n) => n.remove())`);
  const download = async (/** @type {string} */ code, answer = main) => { // [co zapytano, pobrany plik albo null]
    const n = downloads.length;
    const asked = await run(code, answer);
    await page.waitForTimeout(400);
    return /** @type {const} */ ([asked, downloads.length > n ? new Uint8Array(readFileSync(/** @type {string} */ (await downloads[n].path()))) : null]);
  };
  return { context, collect, page, js, until, boot, dlg, field, main, cancel, pass, isOpen, open, openHandle, written, editable, type, run, save, shown, toasts, hush, download, downloads };
}
const opens = async (/** @type {Uint8Array} */ bytes, /** @type {string} */ p) => crypt.decrypt(bytes, p).then(docXml).catch((/** @type {any} */ e) => `(${e.code || e})`);

// ── plik podmieniony w trakcie, zapisy naraz, klawiatura ekranowa (osobne okna, więc idą równolegle) ──
/** @param {Awaited<ReturnType<typeof session>>} s */
function tools(s) {
  const { page, js, until } = s;
  const drafts = () => js(`new Promise((r) => { const q = indexedDB.open("dwb-drafts"); q.onsuccess = () => { const g = q.result.transaction("drafts").objectStore("drafts").getAll(); g.onsuccess = () => { q.result.close(); r(g.result.map((d) => d.fileName)); }; }; })`);
  const stored = () => js(`JSON.stringify({ ...localStorage })`);
  // zwykły plik wchodzi na wierzch, gdy coś jeszcze stoi otwarte (jak plik otwarty z systemu)
  const plainOnTop = () => page.evaluate((b) => { void (/** @type {any} */ (window)).openDocumentFiles([{ file: new File([new Uint8Array(b)], "zwykly.docx") }]); }, [...readFileSync(PLAIN)]);
  const plainIsOpen = () => until(`currentFileName === "zwykly.docx" && !!document.querySelector(".docx-preview-host p")`).then(() => js(`dwbOpenDocs._idle().then(() => true)`));
  const slowSeal = (/** @type {number} */ ms) => js(`(() => { window.__post ||= Worker.prototype.postMessage; Worker.prototype.postMessage = function (m, ...a) { if (m?.op === "encrypt") setTimeout(() => __post.call(this, m, ...a), ${ms}); else __post.call(this, m, ...a); }; })()`);
  const normalSeal = () => js(`(() => { Worker.prototype.postMessage = __post; })()`);
  return { drafts, stored, plainOnTop, plainIsOpen, slowSeal, normalSeal };
}
/** @typedef {Awaited<ReturnType<typeof session>>} S @typedef {ReturnType<typeof checker>} Check */

/** @param {S} s @param {boolean} phone @param {Check} check */
async function swaps(s, phone, check) {
  const { page, js, until, dlg } = s;
  const { stored, plainOnTop, plainIsOpen } = tools(s);
  // miejsce czytania
  await s.boot();
  await s.open(LOCKED, PASS);
  await js(`dwbComfort.rememberPlace()`);
  check("miejsce czytania pliku z hasłem nie zostaje na urządzeniu", !(await stored()).includes("umowa.docx"), await stored());

  // fraza szukana w pliku z hasłem, potem zwykły plik: szukanie rusza tam samo
  await js(`ensureLazyFeature("find-replace").then(() => { searchQueryEl.value = "Frazatajna"; searchQueryEl.dispatchEvent(new Event("input", { bubbles: true })); return runFindReplaceScan(); }).then(() => true)`);
  await page.evaluate(() => { const el = /** @type {HTMLInputElement} */ (document.getElementById("frReplace")); el.value = "Zamianatajna"; el.dispatchEvent(new Event("input", { bubbles: true })); });
  // okna i podglądy otwarte przy pliku z hasłem
  await js(`(() => { window.print = () => { window.__printed = (window.__printed || 0) + 1; }; return dwbPrint.open(); })()`);
  await js(`window.dispatchEvent(new ErrorEvent("error", { message: "blad przy ${SECRET}" }))`);
  await js(`document.addEventListener("dwb:doc-replaced", () => { void dwbBugReport.save(); }, { once: true })`);
  const [, mid] = await s.download(`(async () => { window.__plain = 1; })()`).then(async (r) => { await plainOnTop(); await plainIsOpen(); await page.waitForTimeout(500); return r; });
  void mid;
  check("podgląd wydruku pliku z hasłem znika, gdy wchodzi inny plik", !(await js(`dwbPrint.isOpen()`)));
  await js(`dwbPrint.close()`);
  const bug = JSON.parse(readFileSync(/** @type {string} */ (await s.downloads.at(-1)?.path())).toString());
  check("zgłoszenie błędu w chwili podmiany pliku: bez dokumentu z hasłem", !bug.start && !bug.end, Object.keys(bug));
  await js(`runFindReplaceScan()`);
  check("fraza z pliku z hasłem nie zostaje zapamiętana przy następnym pliku", !(await stored()).includes("Frazatajna"));
  await js(`(() => { searchQueryEl.value = "zwyklafraza"; searchQueryEl.dispatchEvent(new Event("input", { bubbles: true })); return runFindReplaceScan(); })()`);
  check("  a fraza ze zwykłego pliku dalej tak", (await stored()).includes("zwyklafraza"));
  await js(`(() => { searchQueryEl.value = "dokument"; return runFindReplaceScan().then(() => replaceFrAll()).then(() => true); })()`);
  check("tekst zamiany z pliku z hasłem nie przechodzi do następnego pliku", !(await stored()).includes("Zamianatajna") && !(await s.shown()).includes("Zamianatajna"));
  await js(`(() => { const el = document.getElementById("frReplace"); el.value = "zwyklazamiana"; searchQueryEl.value = "przykładowy"; return runFindReplaceScan().then(() => replaceFrAll()).then(() => true); })()`);
  check("  a tekst zamiany ze zwykłego pliku dalej jest pamiętany", (await stored()).includes("zwyklazamiana"));
  const [, later] = await s.download(`dwbBugReport.save()`);
  check("zgłoszenie przy zwykłym pliku nie ma błędów z sesji pliku z hasłem", later && !Buffer.from(later).toString().includes(SECRET));

  // treść i hasło zmieniają się razem: kto słucha podmiany, nie widzi jednego pliku z hasłem drugiego
  await s.boot();
  await js(`window.addEventListener("dwb:doc-replaced", () => { window.__at = [dwbPass.lock()?.password ?? null, originalFileBytes?.length ?? null]; }, true)`);
  await s.open(PLAIN);
  await js(`document.addEventListener("dwb:doc-replaced", () => { window.__report = dwbBugReport.save(); }, { once: true })`);
  const before = s.downloads.length;
  await s.open(LOCKED, PASS);
  await js(`__report.then(() => true)`);
  for (let i = 0; i < 50 && s.downloads.length === before; i++) await page.waitForTimeout(100);
  const report = JSON.parse(readFileSync(/** @type {string} */ (await s.downloads.at(-1)?.path())).toString());
  check("zwykły plik, potem plik z hasłem: zgłoszenie w chwili podmiany bez treści", report.protected === true && !report.start && !report.end, Object.keys(report));
  const together = async (/** @type {string} */ what, /** @type {string | null} */ password) => {
    const [seen, now] = await js(`[__at, [dwbPass.lock()?.password ?? null, originalFileBytes?.length ?? null]]`);
    check(`${what}: treść i hasło zmieniają się razem`, seen[0] === password && JSON.stringify(seen) === JSON.stringify(now), [seen, now]);
  };
  await together("zwykły, potem z hasłem", PASS);
  await s.open(put("inne-haslo.docx", readFileSync(PICTURE)), PASS);
  await together("z hasłem, potem inny z hasłem", PASS);
  await plainOnTop();
  await plainIsOpen();
  await together("z hasłem, potem zwykły", null);
  await js(`dwbOpenDocs.switchTo(dwbOpenDocs.list().find((d) => d.name === "umowa.docx").id).then(() => true)`);
  await together("powrót na kartę z hasłem", PASS);
  check("  zamknięcie: razem znikają", (await js(`(() => { clearDocumentState(); return JSON.stringify(__at); })()`)) === "[null,null]");
  await js(`dwbOpenDocs._idle().then(() => true)`);

  // pola fragmentu i podgląd obrazu
  await s.boot();
  await s.open(PICTURE, PASS);
  await s.editable();
  await js(`saveSnippetFieldValues({ imie: "Imietajne" })`);
  check("wartość pola fragmentu: podpowiadana w tym dokumencie, ale nie na urządzeniu", (await js(`loadSnippetFieldValues().imie`)) === "Imietajne" && !(await stored()).includes("Imietajne"));
  await js(`(() => { focusParagraphAtOffset(0, 0); const p = document.activeElement.closest(".docx-editable-p") || document.querySelector(".docx-editable-p"); void expandSnippetAtCaret(p, { name: "proba", body: "Pan {{imie}}" }); })()`);
  await page.locator("dialog.sn-dialog[open] input").first().fill("Imietajne");
  await js(`imageViewer.open(document.querySelector(".docx-preview-host img"))`);
  check("  (próba: podgląd obrazu otwarty)", await js(`imageViewer.isOpen()`));
  await plainOnTop();
  await plainIsOpen();
  check("podgląd obrazu z pliku z hasłem znika, gdy wchodzi inny plik", !(await js(`imageViewer.isOpen()`)));
  check("okno pól fragmentu nie zapamiętuje wartości z pliku z hasłem", !(await js(`!!document.querySelector("dialog.sn-dialog[open]")`)) && !(await stored()).includes("Imietajne") && !(await js(`loadSnippetFieldValues().imie`)));

  // porównanie: plik z hasłem wchodzi, zanim zbierze się treść
  await js(`ensureLazyFeature("compare").then(() => true)`);
  await page.setInputFiles("#compareFile", PLAIN);
  await js(`(() => { const orig = window.buildDocumentForSave; window.buildDocumentForSave = async (...a) => { window.buildDocumentForSave = orig; await new Promise((r) => { window.__go = r; }); return orig(...a); }; compareLast = null; void runDocumentComparison(); })()`);
  await until(`!!window.__go`);
  await s.open(LOCKED, PASS);
  await js(`__go()`);
  await until(`document.getElementById("compareRunBtn").disabled === false`);
  check("porównanie przerwane, gdy w trakcie wszedł inny plik", await js(`compareLast === null`));

  // wynik porównania pliku z hasłem znika razem z dokumentem
  await js(`void runDocumentComparison()`);
  await until(`!!compareLast && document.getElementById("compareRunBtn").disabled === false`);
  check("  (próba: porównanie pliku z hasłem jest w panelu)", await js(`!!compareLast.lock && !!document.getElementById("compareSummary").children.length`));
  await plainOnTop();
  await plainIsOpen();
  check("porównanie: po zmianie dokumentu nie ma w pamięci hasła ani wyników", await js(`compareLast === null && !document.getElementById("compareSummary").children.length && !document.getElementById("compareResults").children.length && document.getElementById("compareDescribe").hidden && document.getElementById("compareRedlineBtn").hidden`));
  await js(`(() => { const orig = window.dwbCompareParagraphs; window.dwbCompareParagraphs = async (...a) => { window.dwbCompareParagraphs = orig; await new Promise((r) => { window.__go2 = r; }); return orig(...a); }; })()`);
  await js(`dwbOpenDocs.switchTo(dwbOpenDocs.list().find((d) => d.name === "umowa.docx").id).then(() => true)`);
  await js(`void runDocumentComparison()`);
  await until(`!!window.__go2`);
  await plainOnTop();
  await plainIsOpen();
  await js(`__go2()`);
  await until(`document.getElementById("compareRunBtn").disabled === false`);
  check("  także gdy liczenie skończyło się już przy innym dokumencie", await js(`compareLast === null`));

  // plik podmieniony, zanim okno hasła zdąży się pokazać
  await js(`(() => { window.__post = Worker.prototype.postMessage; Worker.prototype.postMessage = function (m, ...a) { setTimeout(() => __post.call(this, m, ...a), 1500); }; })()`);
  await page.setInputFiles("#compareFile", LOCKED);
  await js(`(() => { compareLast = null; void runDocumentComparison(); })()`);
  await page.waitForTimeout(300);
  await plainOnTop();
  await plainIsOpen();
  await until(`document.getElementById("compareRunBtn").disabled === false || !!document.querySelector("dialog.app-dialog[open]")`);
  check("porównanie: bez pytania o hasło nad innym plikiem", !(await dlg.count()) && (await js(`compareLast === null`)));
  await js(`(() => { Worker.prototype.postMessage = __post; })()`);

  // ⌘P: podgląd, drugie ⌘P drukuje z tą samą uwagą; klawisze należą do pytania, a nie do podglądu pod nim
  await s.boot();
  await s.open(PICTURE, PASS);
  await js(`(() => { window.__printed = 0; window.print = () => { __printed++; }; document.activeElement?.blur?.(); })()`);
  const focused = () => js(`(() => { const d = document.querySelector("dialog.app-dialog[open]"); return d?.contains(document.activeElement) ? [...d.querySelectorAll("button")].indexOf(document.activeElement) : -1; })()`);
  /** @param {string} what @param {string} isOpen */
  const keysBelong = async (what, isOpen) => {
    await page.keyboard.press("Tab");
    const one = await focused();
    await page.keyboard.press("Tab");
    const two = await focused();
    // Safari pomija przyciski przy zwykłym Tabie (każde okienko aplikacji): co drugi Tab nie stoi na żadnym
    const below = await js(`!!document.activeElement?.closest(".pp-overlay, .image-viewer")`);
    check(`${what}: Tab chodzi po przyciskach pytania`, !below && one !== two && (phone ? Math.max(one, two) >= 0 : one >= 0 && two >= 0), [one, two, below]);
    await page.keyboard.press("Escape");
    await page.waitForTimeout(100);
    check(`${what}: Esc zamyka pytanie, a podgląd zostaje`, !(await dlg.count()) && (await js(isOpen)), [await dlg.count(), await js(isOpen)]);
    if (await dlg.count()) await s.cancel.click();
  };
  await page.keyboard.press("Control+p");
  await until(`dwbPrint.isOpen()`);
  await page.keyboard.press("Control+p");
  await dlg.waitFor();
  check("⌘P: ostrzega „kopia bez hasła”, zanim coś wydrukuje", /bez hasła/.test(await dlg.innerText()) && (await js(`__printed`)) === 0);
  await page.keyboard.press("Control+p");
  await keysBelong("druk", `dwbPrint.isOpen()`);
  check("  nic się nie wydrukowało", (await js(`__printed`)) === 0);
  await js(`dwbPrint.close()`);
  await js(`imageViewer.open(document.querySelector(".docx-preview-host img"))`);
  await js(`void document.querySelector('[data-iv="save"], [data-act="save"], [data-iv="download"], [data-act="download"]').click()`);
  await dlg.waitFor();
  await keysBelong("obraz", `imageViewer.isOpen()`);
  await js(`imageViewer.close()`);
}

/** @param {S} s @param {boolean} phone @param {Check} check */
async function saves(s, phone, check) {
  const { page, js, until, field } = s;
  const { drafts, plainOnTop, plainIsOpen, slowSeal, normalSeal } = tools(s);
  // ── zapisy naraz ──────────────────────────────────────────────────────────
  await s.boot();
  await s.openHandle(LOCKED, PASS);
  await s.type("Pierwsze ");
  await s.save(); // odpowiedź „nadpisać?” już padła
  // drugi szkic rusza przed końcem pierwszego, a „Zapisz” kończy się między nimi
  await slowSeal(600);
  await s.type("Drugie ");
  await js(`(() => { dwbDrafts.saveImmediately(); setTimeout(() => dwbDrafts.saveImmediately(), 600); setTimeout(() => { window.__s1 = saveDocument(); }, 800); })()`);
  await page.waitForTimeout(1000);
  await js(`__s1.then(() => true)`);
  await page.waitForTimeout(2500);
  check("szkice zapisywane naraz: po „Zapisz” nie zostaje zbędny szkic", (await js(`!hasUnsavedChanges`)) && (await drafts()).length === 0, await drafts());
  // pisanie w trakcie szyfrowania, potem drugi zapis, który pada
  await slowSeal(400);
  await s.type("Trzecie ");
  await js(`(() => { window.__s1 = saveDocument(); })()`);
  await page.waitForTimeout(250);
  await page.keyboard.type("Czwarte ");
  await js(`(() => { window.__s2 = __s1.then(() => { const p = Worker.prototype.postMessage; Worker.prototype.postMessage = function (m, ...a) { if (m?.op === "encrypt") throw new Error("proba awarii"); return p.call(this, m, ...a); }; return saveDocument(); }); })()`);
  await js(`__s2.then(() => true)`);
  const xml = await opens(await s.written("umowa.docx"), PASS);
  check("zmiana w trakcie szyfrowania: na dysku pierwszy zapis, a nowsza dalej niezapisana", xml.includes("Trzecie") && !xml.includes("Czwarte") && (await js(`!!hasUnsavedChanges`)) && (await s.shown()).includes("Czwarte"));
  await page.waitForTimeout(1800); // szkic (po 1,5 s) trafia jeszcze na awarię szyfrowania i ma ponowić się sam
  await normalSeal();
  let kept = await drafts();
  for (let i = 0; i < 200 && !kept.includes("umowa.docx"); i++) { await page.waitForTimeout(50); kept = await drafts(); }
  check("  i ma swój szkic", kept.includes("umowa.docx"), kept);
  // podwójne ⌘S ze zmianą pomiędzy
  await slowSeal(300);
  await js(`(() => { focusParagraphAtOffset(0, 0); window.__s1 = saveDocument(); })()`);
  await page.waitForTimeout(150);
  await page.keyboard.type("Piate ");
  await js(`Promise.all([__s1, saveDocument()]).then(() => dwbDrafts._flush()).then(() => true)`);
  await normalSeal();
  await page.waitForTimeout(2200);
  const last = await opens(await s.written("umowa.docx"), PASS);
  check("podwójne ⌘S: na dysku jest nowsza treść, nic nie czeka i nie ma szkicu", last.includes("Czwarte") && last.includes("Piate") && (await js(`!hasUnsavedChanges`)) && (await drafts()).length === 0, [await drafts(), await js(`hasUnsavedChanges`)]);

  // ── „Przywróć”, a w trakcie pytania wchodzi inny plik ─────────────────────
  await s.type("Szoste ");
  await js(`dwbDrafts.saveImmediately(); dwbDrafts._flush().then(() => true)`);
  await s.boot();
  await page.locator("#draftRecovery .btn.primary").first().click();
  await field.waitFor();
  await plainOnTop();
  await plainIsOpen();
  if (await field.count()) await s.pass(PASS);
  await page.waitForTimeout(1500);
  check("„Przywróć” nie wchodzi na wierzch pliku otwartego w trakcie pytania o hasło", (await js(`currentFileName`)) === "zwykly.docx" && (await drafts()).includes("umowa.docx"), [await js(`currentFileName`), await drafts()]);

  // ── znak dopisany w polu, gdy hasło jest już sprawdzane ───────────────────
  await s.boot();
  await js(`(() => { window.__post = Worker.prototype.postMessage; Worker.prototype.postMessage = function (m, ...a) { setTimeout(() => __post.call(this, m, ...a), m?.op === "decrypt" && m.password ? 2000 : 0); }; })()`);
  const opening = s.openHandle(LOCKED);
  await field.waitFor();
  await field.fill(PASS);
  await field.press("Enter");
  await page.waitForTimeout(150);
  await field.pressSequentially("x");
  await opening;
  await normalSeal();
  await s.type("Dopisane ");
  await s.save();
  check("znak dopisany w trakcie sprawdzania: zapis dalej otwiera się wpisanym hasłem", (await opens(await s.written("umowa.docx"), PASS)).includes("Dopisane"), await opens(await s.written("umowa.docx"), PASS).then((x) => x.slice(0, 60)));

  // ── zapis bez zmian nie zapełnia „Poprzednich wersji” ─────────────────────
  const versions = () => js(`dwbVersions._idle().then(() => new Promise((r) => { const q = indexedDB.open("dwb-recent"); q.onsuccess = () => { const g = q.result.transaction("versions").objectStore("versions").getAll(); g.onsuccess = () => { q.result.close(); r(g.result.filter((d) => d.name === "wersje.docx").flatMap((d) => d.list.map((v) => v.kind))); }; }; }))`);
  await s.openHandle(put("wersje.docx", new Uint8Array(readFileSync(LOCKED))), PASS);
  await s.type("Wersja ");
  for (let i = 0; i < 4; i++) await s.save();
  check("jedna zmiana i cztery zapisy: dwie wersje, jak przy zwykłym pliku", (await versions()).join() === "before,save", await versions());
  const onDisk = put("wersje.docx", await s.written("wersje.docx"));
  await s.boot();
  await s.openHandle(onDisk, PASS);
  await s.save();
  await s.save();
  check("  po ponownym otwarciu zapis bez zmian też nic nie dokłada", (await versions()).join() === "before,save", await versions());
  await s.type("Kolejna ");
  await s.save();
  check("  a prawdziwa zmiana dokłada", (await versions()).join() === "before,save,save", await versions());
  const newest = await js(`new Promise((r) => { const q = indexedDB.open("dwb-recent"); q.onsuccess = () => { const t = q.result.transaction(["versions", "version-bytes"]); t.objectStore("versions").getAll().onsuccess = (e) => { const d = e.target.result.find((x) => x.name === "wersje.docx"); const all = d.list.map((v) => new Promise((ok) => { t.objectStore("version-bytes").get(v.key).onsuccess = (z) => ok([...z.target.result]); })); Promise.all(all).then((x) => { q.result.close(); r(x); }); }; }; })`);
  const texts = await Promise.all(newest.map((/** @type {number[]} */ b) => opens(new Uint8Array(b), PASS)));
  check("  każda kopia otwiera się hasłem i ma swoją treść", !texts[0].includes("Wersja") && texts[1].includes("Wersja") && !texts[1].includes("Kolejna") && texts[2].includes("Kolejna"), texts.map((x) => x.length));

  // ── „Anuluj” w oknie hasła po zejściu karty w tło ─────────────────────────
  await s.boot();
  await s.openHandle(put("praca.docx", new Uint8Array(readFileSync(PLAIN))));
  await s.type("Robota ");
  await page.setInputFiles("#fileInput", LOCKED);
  await field.waitFor();
  await js(`(() => { Object.defineProperty(document, "visibilityState", { value: "hidden", configurable: true }); document.dispatchEvent(new Event("visibilitychange")); delete document.visibilityState; return dwbDrafts._flush().then(() => true); })()`);
  await s.cancel.click();
  await js(`dwbOpenDocs._idle().then(() => dwbDrafts._flush()).then(() => true)`);
  check("po „Anuluj” zostaje jeden szkic poprzedniego dokumentu", (await drafts()).filter((/** @type {string} */ n) => n === "praca.docx").length === 1, await drafts());
  await s.save();
  await js(`dwbDrafts._flush().then(() => true)`);
  check("  a po zapisie żaden", !(await drafts()).includes("praca.docx"), await drafts());

  // ── ostatnia karta czeka na hasło: po „Anuluj” dalej ją widać ─────────────
  await s.boot();
  await page.setInputFiles("#fileInput", [at("docs/samples/links-sample.docx"), put("czeka.docx", readFileSync(LOCKED))]);
  await until(`dwbOpenDocs.list().some((d) => d.name === "czeka.docx" && d.waiting) && currentFileName === "links-sample.docx"`);
  await js(`dwbOpenDocs._idle().then(() => { clearDocumentState(); return true; })`);
  await field.waitFor();
  await s.cancel.click();
  await js(`dwbOpenDocs._idle().then(() => true)`);
  const tab = page.locator(".doc-tab-btn", { hasText: "czeka.docx" });
  check("„Anuluj” przy ostatniej karcie: karta z hasłem jest na ekranie", await tab.isVisible());
  if (process.env.SHOTS) await page.screenshot({ path: path.join(process.env.SHOTS, `czeka-${phone ? "telefon" : "komputer"}.png`) });
  if (await tab.isVisible()) {
    await tab.click();
    await s.pass(PASS);
    await s.isOpen("czeka.docx");
    check("  stuknięcie w nią pyta o hasło i otwiera plik", (await s.shown()).includes(SECRET));
    if (phone) check("  jeden otwarty plik na telefonie: bez paska kart, jak zwykle", !(await tab.isVisible()));
  }

  // ── klocek milknie ────────────────────────────────────────────────────────
  await s.boot();
  await s.openHandle(LOCKED, PASS);
  await s.type("Szoste ");
  await s.save();
  await s.type("Siodme ");
  await s.hush();
  await js(`(() => { window.__post = Worker.prototype.postMessage; Worker.prototype.postMessage = function (m, ...a) { if (m?.op !== "encrypt") __post.call(this, m, ...a); }; window.__int = window.setInterval; window.setInterval = (f, ms, ...a) => __int(f, ms / 100, ...a); window.__done = 0; void saveDocument().then(() => { __done = 1; }); })()`);
  await until(`__done === 1`).catch(() => {});
  check("klocek nie odpowiada: zapis kończy się komunikatem, praca zostaje", (await js(`__done === 1 && !!hasUnsavedChanges`)) && /nic nie zapisaliśmy/.test(await s.toasts()), await s.toasts());
  await normalSeal();
  await js(`(() => { window.setInterval = __int; })()`);
}

// Wolny dysk, a w oknie zapisu wskazany TEN SAM plik: Chrome czyści go od razu, zanim skończy się odczyt dawnej treści.
/** @param {S} s @param {boolean} phone @param {Check} check */
async function slowDisk(s, phone, check) {
  void phone;
  const { js } = s;
  // odczyt oryginału skończy się dopiero po `ms` i odda to, co wtedy jest na dysku (po wyczyszczeniu: 0 B), odrzuci albo nigdy nie odpowie
  const slow = (/** @type {string} */ name, /** @type {"pusty" | "odrzuca" | "wisi"} */ how, ms = 2500) => js(`(() => {
    const h = __h[${JSON.stringify(name)}], read = h.getFile; let first = true; window.__picked = 0;
    h.getFile = async () => { const f = await read(); if (!first) return f; first = false;
      f.arrayBuffer = () => new Promise((ok, no) => { if (${how !== "wisi"}) setTimeout(() => ${how === "odrzuca"} && window.__picked ? no(new DOMException("plik się zmienił", "NotReadableError")) : ok(read().then((x) => new Response(x).arrayBuffer())), ${ms}); }); return f; };
    window.showSaveFilePicker = async () => { window.__picked++; h.clear(); return h; };
  })()`);
  // (a) „Zapisz jako kopię” po ostrzeżeniu strażnika: oryginał nietknięty, praca ląduje w pobranym pliku
  for (const how of /** @type {const} */ (["pusty", "odrzuca", "wisi"])) {
    await s.boot();
    await s.openHandle(PLAIN);
    await s.type("Kopia ");
    await slow("sample.docx", how);
    const [, copy] = await s.download(`saveDocumentAs({ copy: true })`).catch((e) => /** @type {const} */ ([String(e), null]));
    const disk = await js(`__h["sample.docx"].getFile().then((f) => f.size)`);
    check(`kopia po ostrzeżeniu, wolny dysk (odczyt: ${how}): oryginał bez zmian, praca w pobranym pliku`, disk === readFileSync(PLAIN).length && (await js(`__h["sample.docx"].opened`)) === 0 && (await js(`__picked`)) === 0 && copy && (await docXml(copy)).includes("Kopia"), { disk, picked: await js(`__picked`), pobrany: copy?.length });
  }
  // (b) plik z hasłem i awaria szyfrowania: dawnej treści nie ma skąd wziąć, więc komunikat mówi wprost, że plik jest pusty
  for (const how of /** @type {const} */ (["pusty", "odrzuca", "wisi"])) {
    await s.boot();
    await s.openHandle(LOCKED, PASS);
    await s.type("Praca ");
    await slow("umowa.docx", how);
    await js(`(() => { const p = Worker.prototype.postMessage; Worker.prototype.postMessage = function (m, ...a) { if (m?.op === "encrypt") throw new Error("proba awarii"); return p.call(this, m, ...a); }; })()`);
    await s.hush();
    const [, none] = await s.download(`saveDocumentAs()`).catch((e) => /** @type {const} */ ([String(e), null]));
    const told = await s.toasts();
    check(`awaria szyfrowania, wolny dysk (odczyt: ${how}), wskazany własny plik: komunikat mówi, że plik jest pusty, praca zostaje`, (await js(`__picked`)) === 1 && none === null && /umowa\.docx.*pusty.*jeszcze raz/.test(told) && !/nic nie zapisaliśmy/.test(told) && (await js(`!!hasUnsavedChanges`)) && (await s.shown()).includes("Praca"), told);
  }
}

/** @param {S} s @param {boolean} phone @param {Check} check */
async function keyboard(s, phone, check) {
  const { page, js, until, field } = s;
  // ── klawiatura ekranowa ───────────────────────────────────────────────────
  for (const [what, w, h, seen, ...more] of /** @type {[string, number, number, number, number?][]} */ (phone ? [["iPhone", 390, 844, 400, 59], ["iPad pionowo", 820, 1180, 760], ["iPad poziomo", 1180, 820, 390]] : [["okno 1280", 1280, 900, 900]])) {
    const notch = more[0] || 0; // --safe-top: pasek stanu nad oknem aplikacji z ekranu początkowego
    await page.setViewportSize({ width: w, height: h });
    await s.boot();
    await page.setInputFiles("#fileInput", LOCKED);
    await field.waitFor();
    if (notch) await js(`document.documentElement.style.setProperty("--safe-top", "${notch}px")`);
    await js(`(() => { const vv = new EventTarget(); Object.assign(vv, { width: ${w}, height: ${seen}, offsetTop: 0, offsetLeft: 0, pageTop: 0, pageLeft: 0, scale: 1 }); const real = window.visualViewport; Object.defineProperty(window, "visualViewport", { value: vv, configurable: true }); real.dispatchEvent(new Event("resize")); vv.dispatchEvent(new Event("resize")); window.__pass = document.querySelector("dialog.app-dialog[open] input[type=password]"); })()`);
    await field.fill("zle");
    if (phone) await s.main.tap(); else await s.main.click();
    await until(`!!document.querySelector("dialog.app-dialog[open] [role=alert]")?.textContent.includes("nie pasuje")`);
    await page.waitForTimeout(300);
    const box = await js(`[...document.querySelectorAll("dialog.app-dialog[open] :is(h2, input, [role=alert], .btn)")].map((e) => { const r = e.getBoundingClientRect(); return [e.textContent || e.type, Math.round(r.top), Math.round(r.bottom), Math.round(r.height)]; })`);
    check(`${what}: pole, komunikat i przyciski nad klawiaturą`, box.every((/** @type {any[]} */ b) => b[1] >= notch && b[2] <= seen), box);
    check("  przyciski co najmniej 36 px", box.slice(-2).every((/** @type {any[]} */ b) => b[3] >= (phone ? 44 : 36)), box);
    if (process.env.SHOTS) await page.screenshot({ path: path.join(process.env.SHOTS, `klawiatura-${what.replace(/ /g, "-")}.png`), clip: { x: 0, y: 0, width: w, height: seen } });
    await page.keyboard.type(PASS);
    check("  po złym haśle można od razu pisać od nowa", (await field.inputValue()) === PASS, await field.inputValue());
    await page.keyboard.press("Enter");
    await s.isOpen("umowa.docx");
    check("  po zamknięciu okna hasła nie ma go już w polu", (await js(`__pass.value`)) === "");
  }
}

const ONLY = process.env.ENGINE; // np. ENGINE=webkit
await Promise.all(/** @type {const} */ ([["chromium", false], ["webkit", true]]).filter(([e]) => !ONLY || e === ONLY).map(async ([engine, phone]) => {
  const check = checker(`${engine}${phone ? " telefon" : ""}`);
  const browser = await pw[engine].launch();

  // Próbka kontrolna: strażnik widzi treść, gdy naprawdę zostaje na urządzeniu
  {
    const s = await session(browser, phone, check);
    await s.boot();
    await s.open(put("jawny.docx", plain));
    // lista „Ostatnio” zapisuje się w tle, na zajętym komputerze dłużej niż pół sekundy; __leaks() i __scan() zabierają to, co znalazły, więc pytamy po kolei
    const found = async (/** @type {string} */ code) => s.until(code).then(() => true, () => false);
    check("strażnik wycieków łapie zwykły plik w „Ostatnio otwierane”", (await found(`__leaks().then((x) => x.length > 0)`)) && (await found(`__scan().then((x) => x.out.length > 0)`)));
    // service worker przy włączaniu kasuje obce pamięci: na zajętym komputerze zabierał też tę próbną
    await s.until(`navigator.serviceWorker.getRegistration().then((r) => r?.active?.state === "activated")`);
    await s.page.evaluate(async (b) => { await (await caches.open("proba")).put("./jawny", new Response(new Uint8Array(b))); }, [...plain]);
    check("  i spakowany dokument w Cache Storage", (await s.js(`__scan()`)).out.some((/** @type {string} */ o) => o.startsWith("cache proba")));
    await s.context.close();
  }

  const PART = process.env.PART; // np. PART=saves: tylko jedna z części niżej
  const more = Promise.all([swaps, saves, slowDisk, keyboard].filter((f) => !PART || f.name === PART).map(async (part) => {
    const s = await session(browser, phone, check);
    await part(s, phone, check).catch((e) => check(`${part.name}: doszło do końca`, false, String(e?.stack || e).slice(0, 500)));
    const leaks = await s.collect();
    check(`${part.name}: żaden zapis na urządzeniu nie miał treści ani hasła`, leaks.length === 0, leaks);
    await s.context.close();
  }));
  if (PART) { await more; await browser.close(); return; }

  const s = await session(browser, phone, check);
  const { page, js, until, dlg, field, main, cancel } = s;
  await s.boot();

  // ── otwieranie ────────────────────────────────────────────────────────────
  await page.setInputFiles("#fileInput", LOCKED);
  await field.waitFor();
  check("okno mówi, o który plik chodzi", (await dlg.innerText()).includes("umowa.docx"), await dlg.innerText());
  const size = await field.evaluate((el) => ({ font: parseFloat(getComputedStyle(el).fontSize), h: /** @type {HTMLElement} */ (el).offsetHeight, side: document.documentElement.scrollWidth - innerWidth }));
  check("pole: 16 px, wysokość pod palec, bez przewijania w bok", size.font >= 16 && size.h >= (phone ? 44 : 32) && size.side <= 0, size);
  await main.click();
  check("puste hasło: okno zostaje i mówi co zrobić", await field.isVisible() && /Wpisz hasło/.test(await dlg.innerText()), await dlg.innerText());
  await s.pass("Zazolc gesla 1z");
  await until(`!!document.querySelector("dialog.app-dialog[open] [role=alert]")?.textContent.includes("nie pasuje")`);
  check("złe hasło: komunikat w tym samym oknie, nic nie otwarte", await field.isVisible() && !(await js(`!!originalFileBytes`)));
  check("  czytnik ekranu dowiaduje się, że pole jest błędne", (await field.getAttribute("aria-invalid")) === "true");
  await field.fill(PASS);
  await field.press("Enter");
  await s.isOpen("umowa.docx");
  check("dobre hasło z polskimi znakami otwiera dokument", (await s.shown()).includes(SECRET));

  // ── anulowanie i uszkodzony plik nie ruszają otwartego dokumentu ──────────
  await s.type(`${TYPED} `);
  const state = () => js(`({ name: currentFileName, dirty: !!hasUnsavedChanges, tabs: dwbOpenDocs.list().length, text: [...document.querySelectorAll("section.docx p")].map((p) => p.textContent).join("|") })`);
  const before = await state();
  await page.setInputFiles("#fileInput", SECOND);
  await field.waitFor();
  await cancel.click();
  await js(`dwbOpenDocs._idle().then(() => true)`);
  check("Anuluj w oknie hasła: otwarty dokument bez zmian", JSON.stringify(await state()) === JSON.stringify(before) && !(await s.toasts()).includes("uszkodz"), [await state(), await s.toasts()]);
  await s.hush();
  await page.setInputFiles("#fileInput", TAMPERED);
  await s.pass("Password1234_");
  await until(`!!document.querySelector("#toastContainer .toast-msg")`);
  await js(`dwbOpenDocs._idle().then(() => true)`);
  check("plik z 2007 z podmienionym bajtem: odrzucony jako uszkodzony", /uszkodzon/.test(await s.toasts()), await s.toasts());
  check("  otwarty dokument bez zmian", JSON.stringify(await state()) === JSON.stringify(before), await state());

  // ── szkic: aktualizacja, zamknięcie, „Przywróć” ───────────────────────────
  await js(`dwbDrafts.saveImmediately(); dwbDrafts._flush().then(() => true)`);
  await until(`dwbDrafts._flush().then(() => new Promise((r) => { const q = indexedDB.open("dwb-drafts"); q.onsuccess = () => { const g = q.result.transaction("drafts").objectStore("drafts").count(); g.onsuccess = () => { q.result.close(); r(g.result > 0); }; }; }))`);
  const drafted = await js(`__scan()`);
  check("szkic leżący na urządzeniu nie ma treści ani hasła", drafted.out.length === 0 && drafted.seen > 0, drafted);
  await js(`confirmReloadWithUnsaved()`);
  await s.boot();
  await field.waitFor();
  check("po przeładowaniu apka prosi o hasło", (await dlg.innerText()).includes("umowa.docx"));
  await cancel.click();
  await page.locator("#draftRecovery .draft-card").first().waitFor();
  check("Anuluj zostawia szkic na ekranie startowym", !(await js(`!!originalFileBytes`)));
  await page.locator("#draftRecovery .btn.primary").first().click();
  await s.pass("zle");
  await until(`!!document.querySelector("dialog.app-dialog[open] [role=alert]")?.textContent.includes("nie pasuje")`);
  await s.pass(PASS);
  await s.isOpen("umowa.docx");
  check("„Przywróć” oddaje wpisany tekst", (await s.shown()).includes(TYPED) && (await js(`!!hasUnsavedChanges`)));

  // ── zapis przez pobranie (Safari) i ponowne otwarcie ──────────────────────
  await js(`(() => { window.__picker = window.showSaveFilePicker; delete window.showSaveFilePicker; window.showSaveFilePicker = undefined; })()`);
  const [, copy] = await s.download(`saveDocumentAs()`);
  check("pobrany plik ma hasło i dopisany tekst", copy && isLocked(copy) && (await opens(copy, PASS)).includes(TYPED), copy?.length);
  check("  a złe hasło go nie otwiera", copy && (await opens(copy, "Zazolc")) === "(wrong-password)");
  await s.open(put("ponownie.docx", /** @type {Uint8Array} */ (copy)), PASS);
  check("zapisany plik otwiera się ponownie", (await s.shown()).includes(TYPED));

  // ── zapis do pliku, Cofnij, dwie karty ────────────────────────────────────
  await s.openHandle(SECOND, "drugie");
  await s.type(`${TYPED} `);
  await s.save();
  let out = await s.written("aneks.docx");
  check("„Zapisz” nadpisuje plik z hasłem", isLocked(out) && (await opens(out, "drugie")).includes(TYPED), [out.length, await s.toasts()]);
  await js(`dwbUndo.undo()`);
  await until(`!document.querySelector(".docx-preview-host").textContent.includes(${JSON.stringify(TYPED)})`);
  await s.save();
  out = await s.written("aneks.docx");
  check("po Cofnij i Zapisz: bez dopisanego tekstu, dalej z hasłem", isLocked(out) && !(await opens(out, "drugie")).includes(TYPED) && (await opens(out, "drugie")).includes(SECRET), out.length);
  await s.openHandle(PLAIN);
  await s.type("Zwykly ");
  await s.save();
  out = await s.written("sample.docx");
  check("karta obok, plik bez hasła: zapis bez hasła", !isLocked(out) && (await docXml(out)).includes("Zwykly"));
  await js(`dwbOpenDocs.switchTo(dwbOpenDocs.list().find((d) => d.name === "aneks.docx").id)`);
  await s.isOpen("aneks.docx");
  await s.type("Znowu ");
  await s.save();
  out = await s.written("aneks.docx");
  check("powrót na kartę z hasłem: bez pytania, zapis dalej tym samym hasłem", isLocked(out) && (await opens(out, "drugie")).includes("Znowu"));

  // ── szyfrowanie pada: nic nie wychodzi, także awaryjnie ───────────────────
  await s.type(`${TYPED} `);
  await js(`(() => { window.__post = Worker.prototype.postMessage; Worker.prototype.postMessage = function (m, ...a) { if (m?.op === "encrypt") throw new Error("proba awarii"); return __post.call(this, m, ...a); }; __h["aneks.docx"].opened = 0; })()`);
  await s.hush();
  await s.save();
  check("awaria szyfrowania: plik nietknięty, praca dalej niezapisana", (await js(`__h["aneks.docx"].opened === 0 && !!hasUnsavedChanges`)) && Buffer.from(await s.written("aneks.docx")).equals(Buffer.from(out)) && /nic nie zapisaliśmy/.test(await s.toasts()), await s.toasts());
  const [, none] = await s.download(`saveDocumentAs()`);
  check("  „Zapisz jako” też nic nie pobiera", none === null);
  check("  bez okna wyboru komunikat nie mówi o pustym pliku", !/pusty/.test(await s.toasts()), await s.toasts());
  await s.hush();
  // jak w Chrome: wskazanie istniejącego pliku w oknie zapisu od razu go czyści
  await js(`(() => { window.showSaveFilePicker = async () => ({ ...__h["aneks.docx"], name: "nowy.docx", getFile: async () => new File([], "nowy.docx"), isSameEntry: async () => false }); })()`);
  const [, rescue] = await s.download(`saveDocumentAs()`);
  check("  zapis przez okno wyboru nie ratuje się pobraniem bez hasła", rescue === null && (await js(`__h["aneks.docx"].opened === 0`)));
  check("  komunikat mówi, że wskazany plik jest teraz pusty", /nowy\.docx.*pusty.*jeszcze raz/.test(await s.toasts()) && !/nic nie zapisaliśmy/.test(await s.toasts()), await s.toasts());
  // wskazany ten sam plik, z którego jest dokument: jego dawna treść wraca
  await s.hush();
  await js(`(() => { window.showSaveFilePicker = async () => { __h["aneks.docx"].clear(); return __h["aneks.docx"]; }; })()`);
  const [, own] = await s.download(`saveDocumentAs()`);
  check("  wskazany własny plik: dawna treść wraca, a komunikat mówi, że nic nie zapisano", own === null && Buffer.from(await s.written("aneks.docx")).equals(Buffer.from(out)) && /nic nie zapisaliśmy/.test(await s.toasts()), [(await s.written("aneks.docx")).length, await s.toasts()]);
  // wolny dysk sieciowy: stary plik czyta się 7 s, a okno zapisu (jak w Chrome) otwiera się tylko do 5 s od kliknięcia
  await s.hush();
  await js(`(() => { const h = __h["aneks.docx"], read = h.getFile; h.getFile = async () => { const f = await read(); f.arrayBuffer = () => new Promise((r) => setTimeout(() => r(new Response(f).arrayBuffer()), 7000)); return f; };
    const t0 = performance.now(); window.__pickerAfter = 0; window.showSaveFilePicker = async () => { window.__pickerAfter = performance.now() - t0; if (__pickerAfter > 5000) throw new DOMException("brak świeżego kliknięcia", "SecurityError"); h.getFile = read; throw new DOMException("Anuluj", "AbortError"); }; })()`);
  const [slowAsked, slowFile] = await s.download(`saveDocumentAs()`);
  check("„Zapisz jako” z hasłem na wolnym dysku otwiera okno zapisu, a nie pobiera", (await js(`__pickerAfter > 0 && __pickerAfter < 5000`)) && !slowAsked && slowFile === null, [await js(`__pickerAfter`), slowAsked]);
  await js(`(() => { window.showSaveFilePicker = undefined; })()`);
  await js(`dwbDrafts.saveImmediately(); dwbDrafts._flush().then(() => true)`);
  await js(`(() => { Worker.prototype.postMessage = __post; })()`);
  await s.save();
  check("  po awarii kolejny „Zapisz” działa", (await opens(await s.written("aneks.docx"), "drugie")).includes(TYPED));

  // ── Ostatnio otwierane, Poprzednie wersje, Porównaj ───────────────────────
  await js(`dwbShortcuts.openToolPanel("panel-versions"); dwbVersions.render()`);
  await page.locator("#verBody .ver-item").first().waitFor();
  check("„Poprzednie wersje” mają kopie zapisów", (await page.locator("#verBody .ver-item").count()) >= 2);
  await js(`document.querySelector("#verBody .ver-item:last-child .ver-acts .btn").click()`);
  await s.pass("drugie");
  await until(`/aneks \\(/.test(currentFileName) && !!document.querySelector(".docx-preview-host p")`);
  check("starsza wersja otwiera się po podaniu hasła", (await s.shown()).includes(SECRET));
  await js(`dwbOpenDocs._idle().then(() => ensureLazyFeature("compare")).then(() => true)`);
  await page.setInputFiles("#compareFile", LOCKED);
  await js(`void runDocumentComparison()`);
  await s.pass(PASS);
  await until(`compareLast && document.getElementById("compareRunBtn").disabled === false`);
  await js(`void createRedlineDocument()`);
  await until(`!document.getElementById("compareRedlineBtn").disabled && /oprawk/.test(currentFileName)`);
  const [, red] = await s.download(`saveDocumentAs()`);
  check("dokument z poprawkami z pliku z hasłem też ma hasło", red && isLocked(red) && (await opens(red, "drugie")).includes(SECRET), red?.length);

  // ── świadome kopie bez hasła ──────────────────────────────────────────────
  await js(`dwbOpenDocs.switchTo(dwbOpenDocs.list().find((d) => d.name === "aneks.docx").id)`);
  await s.isOpen("aneks.docx");
  await js(`ensureLazyFeature("export").then(() => ensureLazyFeature("placeholders")).then(() => true)`);
  for (const kind of ["txt", "md", "html"]) {
    const [asked, no] = await s.download(`runExport("${kind}")`, cancel);
    check(`eksport ${kind}: ostrzega, a Anuluj nic nie pobiera`, /bez hasła/.test(asked) && no === null, asked);
  }
  const [, txt] = await s.download(`runExport("txt")`);
  check("  po zgodzie eksport działa", txt && Buffer.from(txt).toString().includes(SECRET));
  await js(`(() => { window.collectPlaceholderValues = () => ({ imie: "x" }); mailMergeData = { headers: ["imie"], rows: [["Ala"]] }; window.mmMatch = async () => ({ map: { imie: 0 }, missing: [] }); window.__printed = 0; window.print = () => { __printed++; }; })()`);
  for (const [what, code] of [["wartości pól", `exportPlaceholderValues()`], ["korespondencja seryjna", `mmRun()`]]) {
    const [asked, no] = await s.download(code, cancel);
    check(`${what}: ostrzega, a Anuluj nic nie pobiera`, /bez hasła/.test(asked) && no === null, asked);
  }
  await run_print();
  async function run_print() {
    await js(`dwbPrint.open()`);
    await page.locator(".pp-print").click();
    await dlg.waitFor();
    const said = await dlg.innerText();
    await cancel.click();
    const held = await js(`__printed`);
    await page.locator(".pp-print").click();
    await main.click();
    await until(`__printed === 1`);
    check("druk i PDF: ostrzega, Anuluj nie drukuje, zgoda drukuje", /bez hasła/.test(said) && held === 0, said);
    await js(`dwbPrint.close()`);
  }

  // ── zgłoszenie błędu ──────────────────────────────────────────────────────
  await s.type("Klawisze ");
  const [, bug] = await s.download(`dwbBugReport.save()`);
  const report = JSON.parse(Buffer.from(/** @type {Uint8Array} */ (bug)).toString());
  check("zgłoszenie błędu bez dokumentu, wpisanych liter i hasła", report.protected === true && !report.start && !report.end && report.actions.length > 0 && !NEEDLES.concat("drugie", "Klawisze").some((n) => JSON.stringify(report).includes(n)), Object.keys(report));

  // ── to, co aplikacja pamięta między sesjami ───────────────────────────────
  await js(`ensureLazyFeature("find-replace").then(() => { frRemember("find", ${JSON.stringify(SECRET)}); saveSnippetFieldValues({ imie: ${JSON.stringify(SECRET)} }); return true; })`);
  await editable_link();
  async function editable_link() {
    await s.editable();
    await js(`(() => { focusParagraphAtOffset(0, 0); const d = new DataTransfer(); d.setData("text/plain", "https://przyklad.pl/${SECRET}"); document.activeElement.dispatchEvent(new ClipboardEvent("paste", { clipboardData: d, bubbles: true, cancelable: true })); })()`);
    await page.waitForTimeout(300);
  }

  // ── Sugerowanie: szkic trzyma też plik „przed” ────────────────────────────
  await js(`(() => { localStorage.setItem("dwb.authorName", "Ala"); return dwbTrack.start({ silent: true }); })()`);
  await s.type(`${TYPED} `);
  await js(`dwbDrafts.saveImmediately(); dwbDrafts._flush().then(() => true)`);
  await s.boot();
  await page.locator("#draftRecovery .draft-card", { hasText: "aneks.docx" }).first().locator(".btn.primary").click();
  await s.pass("drugie");
  await s.isOpen("aneks.docx");
  check("szkic z Sugerowania wraca z włączonym śledzeniem", (await js(`dwbTrack.isOn()`)) && (await s.shown()).includes(TYPED));
  await js(`window.showSaveFilePicker = undefined`);
  const [, tracked] = await s.download(`saveDocumentAs()`);
  check("  a zapis ma poprawki i hasło", tracked && isLocked(tracked) && /<w:ins [^>]*w:author="Ala"/.test(await opens(tracked, "drugie")), tracked?.length);

  // ── stary format 2007 ─────────────────────────────────────────────────────
  await s.openHandle(STANDARD, "Password1234_");
  await s.type("Po nowemu ");
  await s.save();
  out = await s.written("standard_password.docx");
  const info = Buffer.from(out).includes(Buffer.from('spinCount="100000"')) && Buffer.from(out).includes(Buffer.from("AES"));
  check("plik z Worda 2007 otwiera się, a zapisuje w nowym formacie", info && (await opens(out, "Password1234_")).includes("Po nowemu"), await s.toasts());

  // ── kilka plików naraz: rezygnacja z hasła zostawia czekającą kartę ───────
  await page.setInputFiles("#fileInput", [at("docs/samples/links-sample.docx"), put("trzeci.docx", readFileSync(LOCKED))]);
  await until(`dwbOpenDocs.list().some((d) => d.name === "trzeci.docx" && d.waiting)`);
  await s.hush();
  await js(`void dwbOpenDocs.switchTo(dwbOpenDocs.list().find((d) => d.name === "trzeci.docx").id)`);
  await field.waitFor();
  await cancel.click();
  await s.isOpen("links-sample.docx");
  check("Anuluj na czekającej karcie: karta czeka dalej, bez komunikatu o błędzie", await js(`dwbOpenDocs.list().some((d) => d.name === "trzeci.docx" && d.waiting)`) && !(await s.toasts()), await s.toasts());

  // ── wycieki ───────────────────────────────────────────────────────────────
  await js(`dwbOpenDocs._idle().then(() => dwbVersions._idle()).then(() => true)`);
  await page.waitForTimeout(500);
  const leaks = await s.collect();
  check("ani jeden zapis w sesji nie miał treści ani hasła", leaks.length === 0, leaks);
  const left = await js(`__scan()`);
  check(`na urządzeniu nie zostało nic z treści ani hasła (przejrzane: ${left.seen})`, left.out.length === 0 && left.seen > 10, left);
  await s.boot();
  await page.locator("#recentFiles .recent-open", { hasText: "umowa.docx" }).first().click();
  await s.pass(PASS);
  await s.isOpen("umowa.docx");
  check("„Ostatnio otwierane”: plik jest na liście i pyta o hasło", (await s.shown()).includes(SECRET));
  await more;
  await browser.close();
}));
rmSync(dir, { recursive: true });
process.exit(failed ? 1 : 0);
