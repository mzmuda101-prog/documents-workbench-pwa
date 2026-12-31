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

const LIMITS = { libs: 1500, read: 1500, recent: 1000, store: 1000 }; // krótkie, żeby test nie czekał tyle, co człowiek; stary kod limitów nie ma i kręci się dalej

/**
 * Serwer jednego przypadku: silent = na te adresy nie odpowiada (odpowiedzi czekają w held), broken = błąd 503, newSw = nowe wydanie,
 * log = o co pytano. Service worker działa jak na produkcji: na 127.0.0.1 inaczej obsługuje pliki z ?v=.
 */
async function serve() {
  const state = { silent: /** @type {RegExp | null} */ (null), broken: /** @type {RegExp | null} */ (null), newSw: "", url: "", log: /** @type {string[]} */ ([]), held: /** @type {{ url: string, answer: () => void, drop: () => void }[]} */ ([]) };
  const server = http.createServer((req, res) => {
    const url = req.url || "/", { pathname } = new URL(url, "http://x");
    state.log.push(url);
    if (state.broken?.test(url)) { res.writeHead(503).end(); return; }
    if (state.silent?.test(url)) { state.held.push({ url, answer: () => send(pathname, res), drop: () => { res.writeHead(503).end(); } }); return; }
    send(pathname, res);
  });
  const send = (/** @type {string} */ pathname, /** @type {http.ServerResponse} */ res) => {
    const file = path.join(ROOT, pathname === "/" ? "index.html" : decodeURIComponent(pathname));
    if (!file.startsWith(ROOT) || !existsSync(file)) { res.writeHead(404).end(); return; }
    res.writeHead(200, { "Content-Type": TYPES[path.extname(file)] || "application/octet-stream", "Cache-Control": "no-store" });
    if (pathname === "/sw.js") res.end((state.newSw || readFileSync(file, "utf8")).replace(/DEV_HOST = .*;/, "DEV_HOST = false;"));
    else if (pathname === "/app/document.js") res.end(readFileSync(file, "utf8").replace(/(OPEN_LIMITS\s*=\s*)\{[^}]*\}/, `$1${JSON.stringify(LIMITS)}`));
    else createReadStream(file).pipe(res);
  };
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
    requestPermission: async () => { w.__asked = (w.__asked || 0) + 1; await w.__disk.dialog?.(); if (w.__disk.answer === "wyjątek") throw new DOMException("revoked", "SecurityError"); return w.__disk.answer || "granted"; },
    getFile: async () => {
      const d = w.__disk;
      if (d.getFile === "milczy") return never();
      if (d.getFile === "nie ma") throw new DOMException("gone", "NotFoundError");
      const f = new File([d.bytes], d.name || "umowa.docx", { lastModified: d.at || 1767000000000 });
      if (d.read === "milczy") f.arrayBuffer = /** @type {any} */ (never);
      if (d.read === "zmieniony") f.arrayBuffer = async () => { throw new DOMException("changed", "NotReadableError"); };
      return f;
    },
  };
  const result = /** @type {PropertyDescriptor} */ (Object.getOwnPropertyDescriptor(IDBRequest.prototype, "result"));
  w.__handle = handle;
  const put = IDBObjectStore.prototype.put; // zapisy na listę „Ostatnio otwierane”: uchwytu przeglądarka testowa nie przyjmie, więc liczymy same zapisy
  w.__puts = 0;
  IDBObjectStore.prototype.put = function (/** @type {any} */ v, /** @type {any[]} */ ...a) { if (v?.openedAt) w.__puts++; return put.call(this, v, ...a); };
  Object.defineProperty(IDBRequest.prototype, "result", { ...result, get() {
    const r = result.get?.call(this);
    if (w.__disk && Array.isArray(r)) for (const x of r) if (x?.openedAt && x.bytes && !x.name.endsWith(".pdf")) x.handle = handle; // PDF leży na liście bez uchwytu
    if (w.__disk && r?.win && r.bytes) Object.assign(r, { handle, stamp: { size: 1, lastModified: 1 } }); // sesja do wznowienia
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
    const load = () => page.goto(net.url, { waitUntil: "domcontentloaded" }); // zawieszona biblioteka wstrzymuje „load”
    /** Otwarty dokument o tej nazwie, bez spinnera. */
    const opened = (/** @type {string} */ name, ms = 7000) => page.waitForFunction((n) => currentFileName === n && !!originalFileBytes && loadingOverlayEl.classList.contains("hidden"), name, { timeout: ms }).then(() => true, () => false);
    const toasted = (/** @type {string} */ text) => page.waitForFunction((x) => loadingOverlayEl.classList.contains("hidden") && [...document.querySelectorAll(".toast")].some((el) => (el.textContent || "").includes(x)), text, { timeout: 7000 }).then(() => true, () => false);
    const hush = () => js(`document.querySelectorAll(".toast").forEach((el) => el.remove())`);
    /** Bez cichego wczytywania bibliotek w tle: liczą się tylko próby z testu. */
    const noPreload = () => context.addInitScript(() => Object.defineProperty(navigator, "connection", { configurable: true, value: { saveData: true } }));
    /** Z pliku na liście w ekranie startowym, także gdy na wierzchu stoi dokument. */
    const tapAny = (n = 0) => js(`document.querySelectorAll(".recent-open")[${n}].click()`);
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
    try { [ok, got] = await fn({ page, net, js, load, pick, settled, look, recent, tap, opened, toasted, hush, tapAny, noPreload }); } catch (e) { got = /** @type {Error} */ (e).message.split("\n").slice(0, 3).join(" "); }
    if (errors.length) { ok = false; got = { got, errors }; }
    if (!ok) failed++;
    console.log(`${ok ? "OK  " : "FAIL"} ${engine}: ${name}${ok ? "" : ` ${JSON.stringify(got)}`}`);
    await context.close(); stop();
  });

  // ── sieć milczy ────────────────────────────────────────────────────────────
  test("tuż po „Aktualizuj” sieć milczy: plik z „Ostatnio otwierane” i tak się otwiera", async ({ page, net, js, load, recent, tap, settled, look, pick, opened }) => {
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
    await pick("skan.pdf", pdf({ pages: 2 })); await page.click("#pdfChoiceView"); const alsoPdf = await opened("skan.pdf");
    return [done && s.name === "umowa.docx" && !!s.text && !s.toast && alsoPdf, { done, s, alsoPdf }];
  }, { sw: true });
  test("biblioteki raz zawiodły, potem są w pamięci, a sieć milczy: Word i PDF otwierają się z pamięci", async ({ page, net, js, load, pick, opened, toasted, hush }) => {
    net.broken = /^\/lib\//; await load(); await pick("umowa.docx", sample("sample.docx")); const word = await toasted("Sprawdź internet"); await hush();
    await pick("skan.pdf", pdf({ pages: 2 })); await page.click("#pdfChoiceView"); const view = await toasted("PDF"); await hush();
    net.broken = null; await js(`navigator.serviceWorker.register("sw.js").then(() => navigator.serviceWorker.ready).then(() => 0)`); await page.waitForFunction(() => !!navigator.serviceWorker.controller);
    net.silent = /./; net.log.length = 0;
    await pick("umowa.docx", sample("sample.docx")); const a = await opened("umowa.docx");
    await pick("skan.pdf", pdf({ pages: 2 })); await page.click("#pdfChoiceView"); const b = await opened("skan.pdf");
    return [word && view && a && b, { word, view, a, b, log: net.log }];
  }, { sw: true });
  test("ponowna próba zapisuje w pamięci pliki pod zwykłym adresem", async ({ page, net, js, load, pick, opened, toasted }) => {
    await load(); await page.waitForFunction(() => !!navigator.serviceWorker.controller);
    await js(`caches.keys().then((all) => Promise.all(all.map((k) => caches.open(k).then(async (c) => { for (const q of await c.keys()) if (q.url.includes("/lib/")) await c.delete(q); }))))`);
    net.broken = /jszip|docx-preview/; await page.reload({ waitUntil: "domcontentloaded" }); await pick("umowa.docx", sample("sample.docx")); const failedOnce = await toasted("Sprawdź internet");
    net.broken = null; await pick("umowa.docx", sample("sample.docx")); const a = await opened("umowa.docx"); await page.waitForTimeout(300);
    const keys = await js(`caches.keys().then((all) => Promise.all(all.map((k) => caches.open(k).then((c) => c.keys()))).then((l) => l.flat().map((q) => new URL(q.url)).filter((u) => /jszip|docx-preview/.test(u.pathname)).map((u) => u.search.replace(/v=v[\\d.]+/, "v"))))`);
    return [failedOnce && a && net.log.some((/** @type {string} */ u) => /jszip.*r=/.test(u)) && keys.length === 2 && keys.every((/** @type {string} */ k) => k === "?v"), { failedOnce, a, keys }];
  }, { sw: true });
  test("spóźniona biblioteka z pierwszej próby nie wchodzi drugi raz", async ({ page, net, js, load, pick, opened, toasted, noPreload }) => {
    await noPreload(); net.silent = /jszip[^&]*$/; await load(); await pick("umowa.docx", sample("sample.docx")); const first = await toasted("Sprawdź internet");
    await pick("umowa.docx", sample("sample.docx")); const a = await opened("umowa.docx"); await js(`(window.__zip = JSZip, window.__docx = docx, 0)`);
    for (const h of net.held) h.answer(); await page.waitForTimeout(700);
    const same = await js(`window.__zip === JSZip && window.__docx === docx && document.querySelectorAll('script[src*="docx-preview"]').length === 1`), asked = net.log.filter((/** @type {string} */ u) => u.includes("docx-preview")).length;
    return [first && a && same && asked === 1, { first, a, same, asked }];
  });
  test("spóźniony błąd pierwszej próby nie przerywa drugiej", async ({ page, net, load, pick, opened, toasted, noPreload }) => {
    await noPreload(); net.silent = /jszip/; await load(); await pick("umowa.docx", sample("sample.docx")); const first = await toasted("Sprawdź internet");
    const old = [...net.held]; await pick("umowa.docx", sample("sample.docx"));
    while (net.held.length === old.length) await page.waitForTimeout(20);
    for (const h of old) h.drop(); await page.waitForTimeout(300); net.silent = null; for (const h of net.held.slice(old.length)) h.answer();
    const a = await opened("umowa.docx"), asked = net.log.filter((/** @type {string} */ u) => u.includes("jszip")).length;
    return [first && a && asked === 2, { first, a, asked }];
  });
  test("ciche wczytywanie w tle zawisło, a sieć wróciła: jedno stuknięcie wystarcza", async ({ page, net, js, load, pick, opened, look }) => {
    net.silent = /jszip/; await load(); await js(`(ensureDocLibs(false), 0)`); await page.waitForTimeout(900); net.silent = null;
    await pick("umowa.docx", sample("sample.docx")); const a = await opened("umowa.docx"), s = await look(); return [a && !s.toast, { a, s }];
  });
  for (const file of ["pdf.min.mjs", "pdfjs-polyfills.js", "pdfjs-worker.mjs", "pdf.worker.min.mjs"])
    test(`PDF: ${file} milczy, a potem sieć wraca: ten sam plik się otwiera`, async ({ page, net, load, pick, opened, toasted, hush }) => {
      net.silent = new RegExp(file.replaceAll(".", "\\.")); await load(); const open = async () => { await pick("skan.pdf", pdf({ pages: 2 })); await page.click("#pdfChoiceView"); };
      await open(); const first = await toasted("Sprawdź internet"); await hush(); net.silent = null; await open(); const a = await opened("skan.pdf");
      const drawn = await page.waitForFunction(() => (document.querySelector(".pdfv-text-layer")?.textContent || "").includes("Strona 1")).then(() => true, () => false);
      return [first && a && drawn, { first, a, drawn }];
    });
  for (const file of ["pdf.min.mjs", "pdf-extract.js", "pdf-import.js", "pdf.worker.min.mjs"])
    test(`PDF na Word: ${file} milczy: komunikat, a gdy sieć wróci, konwersja się udaje`, async ({ page, net, load, pick, opened, toasted, hush }) => {
      net.silent = new RegExp(file.replaceAll(".", "\\.")); await load(); const convert = async () => { await pick("skan.pdf", pdf({ pages: 1 })); await page.click("#pdfChoiceConvert"); };
      await convert(); const first = await toasted("Sprawdź internet"), shut = await page.evaluate(() => !document.querySelector("dialog[open]")); await hush();
      net.silent = null; await convert(); const a = await opened("skan.docx"); return [first && shut && a, { first, shut, a }];
    });
  test("PDF na Word: „Anuluj” przy milczącym silniku, sieć wraca, następna konwersja się udaje", async ({ page, net, load, pick, opened, toasted }) => {
    net.silent = /pdf\.min\.mjs/; await load(); const convert = async () => { await pick("skan.pdf", pdf({ pages: 1 })); await page.click("#pdfChoiceConvert"); };
    await convert(); await page.waitForTimeout(300); await page.click("#pdfConvCancel"); const off = await toasted("anulowano"); net.silent = null; await convert(); const a = await opened("skan.docx"); return [off && a, { off, a }];
  });
  for (const [what, code, text] of [["nie oddaje strony", `Object.getPrototypeOf(doc).getPage = never`, "Nie udało się otworzyć pliku PDF"], ["nie rysuje strony", `Object.getPrototypeOf(await doc.getPage(1)).render = () => ({ promise: never(), cancel() {} })`, "rysuje się dłużej"]])
    test(`silnik PDF odpowiada, ale ${what}: spinner znika i jest komunikat`, async ({ page, load, js, pick, toasted, look }) => {
      await load(); await js(`(async () => { const never = () => new Promise(() => {}); const { doc } = await dwbPdfViewer.openPdf(new Uint8Array(${JSON.stringify([...pdf({ pages: 1 })])}), { onTask() {}, ask: async () => null, stopped: () => false }); ${code}; })()`);
      await pick("skan.pdf", pdf({ pages: 2 })); await page.click("#pdfChoiceView"); const a = await toasted(text), s = await look(); return [a && !s.spinner, { a, s }];
    });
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
    await recent(`{ read: "milczy" }`);
    await tap(); await settled(); await page.waitForTimeout(500); const puts = await js(`window.__puts`), s = await look();
    await js(`requestCloseDocument()`); await js(`(window.__disk.read = "", dwbComfort.renderRecent())`); await tap();
    const fresh = await page.waitForFunction(() => !!fileHandle && loadingOverlayEl.classList.contains("hidden")).then(() => true, () => false);
    const noted = await page.waitForFunction(() => /** @type {any} */ (window).__puts > 0, null, { timeout: 3000 }).then(() => true, () => false); // świeży plik już trafia na listę
    return [puts === 0 && s.name === "umowa.docx" && fresh && noted, { puts, s, fresh, noted }];
  });
  for (const [what, answer] of [["„Nie zezwalaj”", "denied"], ["wyjątek przy pytaniu o zgodę", "wyjątek"]])
    test(`${what}: otwiera się kopia z ostrzeżeniem, wpis zostaje, a następne stuknięcie znowu pyta`, async ({ page, js, recent, tap, settled, look }) => {
      await recent(`{ answer: ${JSON.stringify(answer)} }`); await tap(); const done = await settled(), s = await look(); await page.waitForTimeout(500);
      const puts = await js(`window.__puts`), green = await js(`[...document.querySelectorAll(".toast.success")].length`);
      await js(`requestCloseDocument()`); await js(`(window.__disk.answer = "granted", dwbComfort.renderRecent())`); await tap();
      const fresh = await page.waitForFunction(() => !!fileHandle && loadingOverlayEl.classList.contains("hidden")).then(() => true, () => false), asked = await js(`window.__asked`);
      return [done && s.name === "umowa.docx" && !s.handle && s.toast.includes("Otwarto kopię z: dziś") && !green && puts === 0 && fresh && asked === 2, { done, s, green, puts, fresh, asked }];
    });
  test("dwie kopie otwarte jedna po drugiej: żaden wpis na liście nie traci powiązania z plikiem", async ({ page, js, load, pick, opened, recent, tapAny }) => {
    await load(); await pick("aneks.docx", sample("headings-sample.docx")); await opened("aneks.docx"); await page.waitForFunction(() => /** @type {any} */ (window).__puts > 0); await recent(`{ read: "milczy" }`);
    const n = await js(`document.querySelectorAll(".recent-open").length`); await tapAny(0); await tapAny(1);
    const both = await page.waitForFunction(() => dwbOpenDocs.list().length === 2 && loadingOverlayEl.classList.contains("hidden")).then(() => true, () => false); await page.waitForTimeout(500);
    const puts = await js(`window.__puts`); return [n === 2 && both && puts === 0, { n, both, puts }];
  });
  test("plik z listy milczy, a jest już w karcie z niezapisaną zmianą: zostaje ta karta, bez starej kopii obok", async ({ js, recent, tap, opened, look, tapAny, toasted, hush }) => {
    await recent(); await tap(); await opened("umowa.docx"); await js(`setDirtyState(true)`); await hush(); await js(`(window.__disk.read = "milczy", 0)`); await tapAny();
    const told = await toasted("umowa.docx"), s = await look(), dirty = await js(`hasUnsavedChanges`);
    return [told && s.tabs === 1 && s.handle && dirty && !s.toast.includes("Otwarto kopię"), { told, s, dirty }];
  });
  test("otwarty plik, wskazany drugi raz, milczy: kolejka się nie zatrzymuje i następny plik się otwiera", async ({ js, recent, tap, opened, pick, toasted, look }) => {
    await recent(); await tap(); await opened("umowa.docx");
    await js(`(async () => { Object.assign(window.__disk, { at: 1767000009000, read: "milczy" }); openDocumentFiles([{ file: await window.__handle.getFile(), handle: window.__handle }]); })()`);
    const told = await toasted("Nie udało się odczytać pliku"), s = await look(); await pick("inny.docx", sample("sample.docx")); const next = await opened("inny.docx");
    return [told && s.name === "umowa.docx" && s.handle && next, { told, s, next }];
  });
  for (const [what, setup, go] of [["„Otwórz plik…”", `window.showOpenFilePicker = async () => [window.__handle]`, `openFilePicker()`], ["„Otwórz za pomocą”", `0`, `window.__launch({ files: [window.__handle] })`]])
    test(`${what}: plik milczy, potem odpowiada za późno: komunikat, a na wierzchu zostaje to, co otwarto w międzyczasie`, async ({ page, js, load, pick, opened, toasted, look }) => {
      await page.context().addInitScript(() => { const w = /** @type {any} */ (window); w.LaunchParams ||= class { get files() { return []; } }; Object.defineProperty(w, "launchQueue", { configurable: true, value: { setConsumer: (/** @type {any} */ fn) => { w.__launch = fn; } } }); });
      await load(); await js(`(async () => { const b = new Uint8Array(await (await fetch("docs/samples/headings-sample.docx")).arrayBuffer()); window.__disk = {}; window.__handle.getFile = () => new Promise((r) => { window.__late = () => r(new File([b], "umowa.docx")); }); ${setup}; })()`);
      await js(`(${go}, 0)`); const spin = await js(`!loadingOverlayEl.classList.contains("hidden")`), told = await toasted("umowa.docx"); await pick("inny.docx", sample("sample.docx")); const next = await opened("inny.docx");
      await js(`window.__late()`); await page.waitForTimeout(500); const s = await look();
      return [spin && told && next && s.name === "inny.docx" && s.tabs === 1, { spin, told, next, s }];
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
  test("ciche wznowienie, gdy pamięć przeglądarki milczy: ekran startowy zamiast spinnera, a przy następnym starcie dokument wraca", async ({ page, net, load, pick, js, look, opened }) => {
    await load(); await pick("umowa.docx", sample("sample.docx")); await page.waitForFunction(() => !!originalFileBytes && loadingOverlayEl.classList.contains("hidden"));
    await js(`dwbSession.snapshot()`); await page.waitForFunction(() => !!localStorage.getItem("dwb-session-v1")); await js(`localStorage.setItem("test-wznow", "1")`);
    // baza sesji przyjmuje zapytanie i nie odpowiada
    await page.context().addInitScript(() => { if (localStorage.getItem("test-odpowiada")) return; const get = IDBObjectStore.prototype.get; IDBObjectStore.prototype.get = function (/** @type {any} */ k) { if (this.transaction.db.name !== "dwb-session") return get.call(this, k); /** @type {any} */ (window).__asked = true; return get.call(this, k); };
      const on = /** @type {any} */ (Object.getOwnPropertyDescriptor(IDBTransaction.prototype, "oncomplete")); Object.defineProperty(IDBTransaction.prototype, "oncomplete", { ...on, set(fn) { if (this.db.name !== "dwb-session") on.set.call(this, fn); } }); });
    await page.goto(net.url, { waitUntil: "load" }); await page.waitForFunction(() => /** @type {any} */ (window).__asked === true);
    const done = await page.waitForFunction(() => loadingOverlayEl.classList.contains("hidden"), null, { timeout: 5000 }).then(() => true, () => false);
    const s = await look(), kept = await js(`!!localStorage.getItem("dwb-session-v1")`);
    await js(`localStorage.setItem("test-odpowiada", "1")`); await load(); const back = await opened("umowa.docx"); return [done && !s.name && kept && back, { done, s, kept, back }];
  });
  test("ciche wznowienie, gdy na dysku jest nowszy plik, ale milczy: wraca kopia, bez błędu", async ({ page, load, pick, js, look, opened }) => {
    await load(); await pick("umowa.docx", sample("sample.docx")); await opened("umowa.docx");
    await js(`dwbSession.snapshot()`); await page.waitForFunction(() => !!localStorage.getItem("dwb-session-v1")); await js(`localStorage.setItem("test-wznow", "1")`);
    await page.context().addInitScript(() => { /** @type {any} */ (window).__disk = { bytes: new Uint8Array(9), read: "milczy" }; });
    await load(); const back = await opened("umowa.docx"), s = await look(), kept = await js(`!!localStorage.getItem("dwb-session-v1")`);
    return [back && !!s.text && s.handle && !s.toast && kept, { back, s, kept }];
  });

  const line = [...cases];
  await Promise.all(Array.from({ length: 3 }, async () => { for (let next = line.shift(); next; next = line.shift()) await next(); }));
  await browser.close();
}));
console.log(failed ? `Porażki: ${failed}` : "Wszystko przeszło");
process.exit(failed ? 1 : 0);
