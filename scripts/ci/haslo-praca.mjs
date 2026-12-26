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
      for (const r of await c.keys()) { seen++; const s = dec.decode(await (await c.match(r))?.arrayBuffer()); if (inText(r.url) || utf8.some((n) => s.includes(n))) out.push(`cache ${k} ${r.url}`); }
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
  return { context, collect, page, js, until, boot, dlg, field, main, cancel, pass, isOpen, open, openHandle, written, editable, type, run, save, shown, toasts, hush, download };
}
const opens = async (/** @type {Uint8Array} */ bytes, /** @type {string} */ p) => crypt.decrypt(bytes, p).then(docXml).catch((/** @type {any} */ e) => `(${e.code || e})`);

const ONLY = process.env.ENGINE; // np. ENGINE=webkit
await Promise.all(/** @type {const} */ ([["chromium", false], ["webkit", true]]).filter(([e]) => !ONLY || e === ONLY).map(async ([engine, phone]) => {
  const check = checker(`${engine}${phone ? " telefon" : ""}`);
  const browser = await pw[engine].launch();

  // Próbka kontrolna: strażnik widzi treść, gdy naprawdę zostaje na urządzeniu
  {
    const s = await session(browser, phone, check);
    await s.boot();
    await s.open(put("jawny.docx", plain));
    await s.page.waitForTimeout(500);
    check("strażnik wycieków łapie zwykły plik w „Ostatnio otwierane”", (await s.js(`__leaks()`)).length > 0 && (await s.js(`__scan()`)).out.length > 0);
    await s.context.close();
  }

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
  await js(`(() => { window.showSaveFilePicker = async () => ({ ...__h["aneks.docx"], name: "nowy.docx", isSameEntry: async () => false }); })()`);
  const [, rescue] = await s.download(`saveDocumentAs()`);
  check("  zapis przez okno wyboru nie ratuje się pobraniem bez hasła", rescue === null && (await js(`__h["aneks.docx"].opened === 0`)));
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
  await browser.close();
}));
rmSync(dir, { recursive: true });
process.exit(failed ? 1 : 0);
