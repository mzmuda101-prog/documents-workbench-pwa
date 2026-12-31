// @ts-check
// „Wczytywanie dokumentu…” nie może kręcić się bez końca (nagranie z Samsunga, 2026-12-31): plik z „Ostatnio otwierane”,
// zgoda na edycję, a potem milczy sieć (biblioteki po „Aktualizuj”) albo sam plik. Każdy przypadek to jedno „to nie może się stać”.
// Własny serwer, bo service worker ma zobaczyć nowe wydanie i zawieszoną sieć. APP_DIR=folder: inna kopia aplikacji,
// ONLY=słowo: tylko pasujące przypadki, ENGINE=webkit: jedna przeglądarka.
import { createReadStream, existsSync, readFileSync } from "node:fs";
import http from "node:http";
import path from "node:path";
import { fileURLToPath } from "node:url";
import pw from "playwright";
import { DEVICES, engines, sample } from "../bez-strat-helpers.mjs";
import { pdf } from "../probny-pdf.mjs";

const ROOT = path.resolve(process.env.APP_DIR || path.join(path.dirname(fileURLToPath(import.meta.url)), "../.."));
/** @type {Record<string, string>} */
const TYPES = { ".html": "text/html; charset=utf-8", ".js": "text/javascript", ".mjs": "text/javascript", ".wasm": "application/wasm", ".css": "text/css", ".json": "application/json" };
const DOCX = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";

/** Serwer jednego przypadku: silent = na te adresy nie odpowiada nigdy, newSw = nowe wydanie. */
async function serve() {
  const state = { silent: /** @type {RegExp | null} */ (null), newSw: "", url: "" };
  const server = http.createServer((req, res) => {
    const { pathname } = new URL(req.url || "/", "http://x");
    if (state.silent?.test(pathname)) return;
    const file = path.join(ROOT, pathname === "/" ? "index.html" : decodeURIComponent(pathname));
    if (!file.startsWith(ROOT) || !existsSync(file)) { res.writeHead(404).end(); return; }
    res.writeHead(200, { "Content-Type": TYPES[path.extname(file)] || "application/octet-stream", "Cache-Control": "no-store" });
    if (pathname === "/sw.js" && state.newSw) res.end(state.newSw); else createReadStream(file).pipe(res);
  });
  await new Promise((r) => { server.listen(0, "127.0.0.1", () => r(null)); });
  state.url = `http://127.0.0.1:${/** @type {import("node:net").AddressInfo} */ (server.address()).port}/`;
  return { state, stop: () => { server.closeAllConnections(); server.close(); } };
}

// Uchwyt pliku jak na Androidzie. Prawdziwego nie da się tu udawać w pamięci przeglądarki (IndexedDB nie przyjmie funkcji, a Safari
// uchwytów nie ma), więc lista „Ostatnio otwierane” dostaje go przy odczycie. window.__disk mówi, jak plik się zachowuje.
const init = () => {
  const w = /** @type {any} */ (window);
  localStorage.setItem("dwb-intro-at", String(Date.now()));
  w.__dwbNoResume = !localStorage.getItem("test-wznow");
  const never = () => new Promise(() => {});
  const handle = {
    kind: "file", name: "umowa.docx", isSameEntry: async (/** @type {any} */ o) => o === handle,
    queryPermission: async () => "granted",
    requestPermission: async () => { await w.__disk.dialog?.(); return w.__disk.answer || "granted"; },
    getFile: async () => {
      const d = w.__disk;
      if (d.getFile === "milczy") return never();
      if (d.getFile === "nie ma") throw new DOMException("gone", "NotFoundError");
      const f = new File([d.bytes], d.name || "umowa.docx", { lastModified: 1767000000000 });
      if (d.read === "milczy") f.arrayBuffer = /** @type {any} */ (never);
      if (d.read === "zmieniony") f.arrayBuffer = async () => { throw new DOMException("changed", "NotReadableError"); };
      return f;
    },
  };
  const result = /** @type {PropertyDescriptor} */ (Object.getOwnPropertyDescriptor(IDBRequest.prototype, "result"));
  Object.defineProperty(IDBRequest.prototype, "result", { ...result, get() {
    const r = result.get?.call(this);
    if (w.__disk && Array.isArray(r)) for (const x of r) if (x?.openedAt && x.bytes) x.handle = handle;
    return r;
  } });
};

let failed = 0;
await Promise.all(engines.map(async (engine) => {
  const browser = await pw[engine].launch();
  /** @type {(() => Promise<void>)[]} */ const cases = [];
  /** @param {string} name @param {(x: any) => Promise<[any, unknown]>} fn @param {{ sw?: boolean }} [opts] */
  const test = (name, fn, { sw = false } = {}) => cases.push(async () => {
    if (process.env.ONLY && !name.includes(process.env.ONLY)) return;
    const { state: net, stop } = await serve();
    const context = await browser.newContext({ serviceWorkers: sw ? "allow" : "block", locale: "pl-PL", ...DEVICES.telefon });
    await context.addInitScript(init);
    context.setDefaultTimeout(10000);
    const page = await context.newPage();
    /** @type {string[]} */ const errors = [];
    page.on("pageerror", (e) => errors.push(e.message));
    const js = (/** @type {string} */ code) => page.evaluate(code);
    // krótkie limity, żeby test nie czekał tyle, co człowiek; stary kod ich nie ma i wtedy kręci się dalej
    const load = async () => { await page.goto(net.url, { waitUntil: "domcontentloaded" }); // zawieszona biblioteka wstrzymuje „load”
      await js(`typeof OPEN_LIMITS === "undefined" ? 0 : (Object.assign(OPEN_LIMITS, { libs: 1500, read: 1500, recent: 1000, store: 1000 }), 1)`); };
    const pick = (/** @type {string} */ name, /** @type {Buffer} */ buffer) => page.setInputFiles("#fileInput", { name, mimeType: name.endsWith(".pdf") ? "application/pdf" : DOCX, buffer });
    /** Koniec wczytywania: spinner zniknął i coś widać (dokument albo komunikat). */
    const settled = () => page.waitForFunction(() => loadingOverlayEl.classList.contains("hidden") && (!!originalFileBytes || !!document.querySelector(".toast.error, .toast.warning")), null, { timeout: 7000 }).then(() => true, () => false);
    const look = () => page.evaluate(() => ({
      spinner: loadingOverlayEl.classList.contains("hidden") ? "" : loadingTextEl.textContent, name: currentFileName, handle: !!fileHandle, text: docCanvasEl.innerText.slice(0, 40).trim(),
      tabs: dwbOpenDocs.list().length, toast: [...document.querySelectorAll(".toast.error, .toast.warning")].map((el) => /** @type {HTMLElement} */ (el).innerText.replace(/\s+/g, " ")).join(" | "),
    }));
    /** Plik już raz otwarty, aplikacja uruchomiona od nowa, na dysku to, co mówi disk. */
    const recent = async (disk = "{}", name = "umowa.docx", buffer = sample("sample.docx")) => {
      await load(); await pick(name, buffer);
      if (name.endsWith(".pdf")) await page.click("#pdfChoiceView");
      await page.waitForFunction(() => !!originalFileBytes && loadingOverlayEl.classList.contains("hidden"));
      await js(`(async () => { while (!(await dwbComfort.hasRecent([${JSON.stringify(name)}]))) await new Promise((r) => setTimeout(r, 50)); })()`); // waitForFunction nie czeka na obietnicę
      net.silent = null; await load();
      await js(`(async () => { window.__disk = Object.assign({ bytes: new Uint8Array(await (await fetch("docs/samples/headings-sample.docx")).arrayBuffer()) }, ${disk}); await dwbComfort.renderRecent(); })()`);
    };
    const tap = () => page.locator(".recent-open").first().click();
    let ok = false; /** @type {unknown} */ let got;
    try { [ok, got] = await fn({ page, net, js, load, pick, settled, look, recent, tap }); } catch (e) { got = /** @type {Error} */ (e).message.split("\n").slice(0, 3).join(" "); }
    if (errors.length) { ok = false; got = { got, errors }; }
    if (!ok) failed++;
    console.log(`${ok ? "OK  " : "FAIL"} ${engine}: ${name}${ok ? "" : ` ${JSON.stringify(got)}`}`);
    await context.close(); stop();
  });

  // ── sieć milczy ────────────────────────────────────────────────────────────
  test("tuż po „Aktualizuj” sieć milczy: plik z „Ostatnio otwierane” i tak się otwiera", async ({ page, net, js, load, recent, tap, settled, look }) => {
    await load(); await js(`navigator.serviceWorker.ready.then(() => 0)`); await recent();
    const sw = readFileSync(path.join(ROOT, "sw.js"), "utf8"), version = /CACHE_VERSION = ("[^"]+")/.exec(sw)?.[1] || "";
    net.newSw = sw.replace("ASSET_V = CACHE_VERSION", `ASSET_V = ${version}`).replace(`CACHE_VERSION = ${version}`, 'CACHE_VERSION = "v9.99.99"');
    await js(`navigator.serviceWorker.getRegistration().then((r) => r.update()).then(() => 0)`);
    await js(`(async () => { while (!(await navigator.serviceWorker.getRegistration()).waiting) await new Promise((r) => setTimeout(r, 50)); })()`);
    net.silent = /^\/lib\//;
    await Promise.all([page.waitForEvent("load"), js(`navigator.serviceWorker.getRegistration().then((r) => { r.waiting.postMessage({ type: "SKIP_WAITING" }); })`)]);
    await page.waitForFunction(() => typeof dwbComfort !== "undefined" && document.readyState === "complete");
    await page.locator("dialog[open] .app-dialog-btn.primary").click({ timeout: 1500 }).catch(() => {});
    await tap(); const done = await settled(), s = await look();
    return [done && s.name === "umowa.docx" && !!s.text && !s.toast, { done, s }];
  }, { sw: true });
  test("biblioteki nie przychodzą: komunikat zamiast spinnera, a gdy sieć wróci, ten sam plik się otwiera", async ({ page, net, recent, load, js, tap, settled, look }) => {
    await recent(); net.silent = /jszip|docx-preview/; await load();
    await js(`(window.__disk = { answer: "denied" }, dwbComfort.renderRecent())`);
    await tap(); const done = await settled(), s = await look();
    net.silent = null; await page.waitForTimeout(100); await tap();
    const again = await page.waitForFunction(() => !!originalFileBytes && loadingOverlayEl.classList.contains("hidden")).then(() => true, () => false);
    return [done && !s.name && s.toast.includes("Sprawdź internet") && again, { done, s, again }];
  });
  test("sam przyspieszacz (WASM) nie przychodzi: dokument otwiera się bez niego", async ({ net, load, pick, settled, look }) => {
    net.silent = /dwb-core\.wasm/; await load(); await pick("umowa.docx", sample("sample.docx"));
    const done = await settled(), s = await look(); return [done && s.name === "umowa.docx" && !s.toast, { done, s }];
  });
  test("silnik PDF nie przychodzi: komunikat, a następny plik się otwiera", async ({ page, net, load, pick, settled, look }) => {
    net.silent = /pdf\.(worker\.)?min\.mjs/; await load(); await pick("skan.pdf", pdf({ pages: 2 })); await page.click("#pdfChoiceView");
    const done = await settled(), s = await look(); await pick("umowa.docx", sample("sample.docx"));
    const next = await page.waitForFunction(() => currentFileName === "umowa.docx" && loadingOverlayEl.classList.contains("hidden")).then(() => true, () => false);
    return [done && !s.name && s.toast.includes("PDF") && next, { done, s, next }];
  });
  test("milknie tylko wątek silnika PDF: komunikat zamiast spinnera", async ({ page, net, load, pick, settled, look }) => {
    net.silent = /pdf\.worker\.min\.mjs/; await load(); await pick("skan.pdf", pdf({ pages: 2 })); await page.click("#pdfChoiceView");
    const done = await settled(), s = await look(); return [done && !s.name && s.toast.includes("PDF"), { done, s }];
  });

  // ── plik milczy ────────────────────────────────────────────────────────────
  for (const [what, disk] of [["nie oddaje treści", `{ read: "milczy" }`], ["nie odpowiada wcale", `{ getFile: "milczy" }`], ["zniknął", `{ getFile: "nie ma" }`], ["zmienił się w trakcie czytania", `{ read: "zmieniony" }`]])
    test(`po „Zezwalaj” plik ${what}: otwiera się kopia, z ostrzeżeniem i bez powiązania z plikiem`, async ({ recent, tap, settled, look }) => {
      await recent(disk); await tap(); const done = await settled(), s = await look();
      return [done && s.name === "umowa.docx" && !!s.text && !s.handle && s.toast.includes("Otwarto kopię z: dziś") && s.toast.includes("Otwórz plik"), { done, s }];
    });
  test("po otwarciu kopii wpis na liście dalej prowadzi do pliku: następnym razem otwiera się świeży", async ({ page, js, recent, tap, settled, look }) => {
    // zapis do listy z uchwytem: przeglądarka testowa go nie przyjmie, więc liczymy same zapisy
    await recent(`{ read: "milczy" }`); await js(`(() => { window.__puts = 0; const put = IDBObjectStore.prototype.put; IDBObjectStore.prototype.put = function (v, ...a) { if (v?.openedAt) window.__puts++; return put.call(this, v, ...a); }; })()`);
    await tap(); await settled(); await page.waitForTimeout(500); const puts = await js(`window.__puts`), s = await look();
    await js(`requestCloseDocument()`); await js(`(window.__disk.read = "", dwbComfort.renderRecent())`); await tap();
    const fresh = await page.waitForFunction(() => !!fileHandle && loadingOverlayEl.classList.contains("hidden")).then(() => true, () => false);
    const noted = await page.waitForFunction(() => /** @type {any} */ (window).__puts > 0, null, { timeout: 3000 }).then(() => true, () => false); // świeży plik już trafia na listę
    return [puts === 0 && s.name === "umowa.docx" && fresh && noted, { puts, s, fresh, noted }];
  });
  test("PDF z listy, który milczy: otwiera się kopia", async ({ page, recent, tap, settled, look }) => {
    await recent(`{ read: "milczy" }`, "skan.pdf", pdf({ pages: 2 })); await tap(); await page.click("#pdfChoiceView"); const done = await settled(), s = await look();
    return [done && s.name === "skan.pdf" && s.toast.includes("Otwarto kopię z: dziś"), { done, s }];
  });
  test("plik wskazany przyciskiem milczy: komunikat z „Otwórz plik…”, a następny się otwiera", async ({ page, load, js, pick, settled, look }) => {
    await load(); await js(`(() => { const f = new File(["x"], "chmura.docx"); f.arrayBuffer = () => new Promise(() => {}); openDocumentFiles([{ file: f }]); })()`);
    const done = await settled(), s = await look(); await pick("umowa.docx", sample("sample.docx"));
    const next = await page.waitForFunction(() => currentFileName === "umowa.docx" && loadingOverlayEl.classList.contains("hidden")).then(() => true, () => false);
    return [done && !s.name && s.toast.includes("chmura.docx") && s.toast.includes("Otwórz plik") && next, { done, s, next }];
  });
  test("otwarty dokument z niezapisaną zmianą zostaje nietknięty, gdy następny plik milczy", async ({ page, load, js, pick, look }) => {
    await load(); await pick("umowa.docx", sample("sample.docx")); await page.waitForFunction(() => !!originalFileBytes && loadingOverlayEl.classList.contains("hidden"));
    await js(`setDirtyState(true)`); await js(`(() => { window.__was = originalFileBytes; const f = new File(["x"], "chmura.docx"); f.arrayBuffer = () => new Promise(() => {}); openDocumentFiles([{ file: f }]); })()`);
    const done = await page.waitForFunction(() => loadingOverlayEl.classList.contains("hidden") && !!document.querySelector(".toast.error"), null, { timeout: 7000 }).then(() => true, () => false);
    const s = await look(), same = await js(`window.__was === originalFileBytes && hasUnsavedChanges`);
    return [done && same && s.name === "umowa.docx" && s.tabs === 1, { done, same, s }];
  });

  // ── bez regresji ───────────────────────────────────────────────────────────
  test("okno zgody chowa i pokazuje aplikację: otwiera się raz świeży plik z dysku, z powiązaniem do zapisu", async ({ recent, js, tap, settled, look }) => {
    await recent();
    await js(`window.__disk.dialog = async () => { for (const s of ["hidden", "visible"]) { Object.defineProperty(document, "visibilityState", { configurable: true, get: () => s }); document.dispatchEvent(new Event("visibilitychange")); await new Promise((r) => setTimeout(r, 150)); } }`);
    await tap(); const done = await settled(), s = await look(), stamp = await js(`currentFileStamp?.lastModified`), fresh = await js(`originalFileBytes.length === __disk.bytes.length`);
    return [done && s.handle && s.tabs === 1 && !s.toast && stamp === 1767000000000 && fresh, { done, s, stamp, fresh }];
  });
  test("ciche wznowienie, gdy pamięć przeglądarki milczy: ekran startowy zamiast spinnera", async ({ page, net, load, pick, js, look }) => {
    await load(); await pick("umowa.docx", sample("sample.docx")); await page.waitForFunction(() => !!originalFileBytes && loadingOverlayEl.classList.contains("hidden"));
    await js(`dwbSession.snapshot()`); await page.waitForFunction(() => !!localStorage.getItem("dwb-session-v1")); await js(`localStorage.setItem("test-wznow", "1")`);
    await page.context().addInitScript(() => document.addEventListener("DOMContentLoaded", () => { if (typeof OPEN_LIMITS !== "undefined") OPEN_LIMITS.store = 1000; }, { capture: true }));
    // baza sesji przyjmuje zapytanie i nie odpowiada
    await page.context().addInitScript(() => { const get = IDBObjectStore.prototype.get; IDBObjectStore.prototype.get = function (/** @type {any} */ k) { if (this.transaction.db.name !== "dwb-session") return get.call(this, k); /** @type {any} */ (window).__asked = true; return get.call(this, k); };
      const on = /** @type {any} */ (Object.getOwnPropertyDescriptor(IDBTransaction.prototype, "oncomplete")); Object.defineProperty(IDBTransaction.prototype, "oncomplete", { ...on, set(fn) { if (this.db.name !== "dwb-session") on.set.call(this, fn); } }); });
    await page.goto(net.url, { waitUntil: "load" }); await page.waitForFunction(() => /** @type {any} */ (window).__asked === true);
    const done = await page.waitForFunction(() => loadingOverlayEl.classList.contains("hidden"), null, { timeout: 5000 }).then(() => true, () => false);
    const s = await look(); return [done && !s.name, { done, s }];
  });

  const line = [...cases];
  await Promise.all(Array.from({ length: 3 }, async () => { for (let next = line.shift(); next; next = line.shift()) await next(); }));
  await browser.close();
}));
console.log(failed ? `Porażki: ${failed}` : "Wszystko przeszło");
process.exit(failed ? 1 : 0);
