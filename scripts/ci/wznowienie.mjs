// @ts-check
// Powrót z tła po ubiciu aplikacji: intro najwyżej raz na 12 h, ciche wznowienie dokumentu i zwalnianie pamięci
// (app/session-resume.js, theme-boot.js, pdf-viewer.js). Każdy przypadek to jedno „to nie może się stać”.
// Ubicie = zamknięcie karty bez pytania i nowa karta w tej samej przeglądarce (sessionStorage ginie, reszta zostaje).
// ONLY=słowo — tylko pasujące przypadki, ENGINE=webkit — jedna przeglądarka, NARAZ=4 — więcej przypadków naraz w każdym zestawie (szybszy komputer).
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import pw from "playwright";
import { loadOfficeCrypt } from "../../lib/office-crypt/office-crypt.mjs";
import { DEVICES, engines, sample } from "../bez-strat-helpers.mjs";
import { pdf } from "../probny-pdf.mjs";

const APP_URL = process.env.APP_URL || "http://127.0.0.1:7823/";
const DOCX = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
const H = 3600 * 1000;
const crypt = await loadOfficeCrypt(readFileSync(new URL("../../lib/office-crypt/office-crypt.wasm", import.meta.url)));
let failed = 0;
// Plik ponad limit z dysku, jak u człowieka: 26 MB przesyłane w pamięci przez Playwright nie mieściło się na wolnym CI w 15 s
const dir = mkdtempSync(path.join(os.tmpdir(), "dwb-wznowienie-"));
const BIG = path.join(dir, "duzy.pdf");
writeFileSync(BIG, Buffer.concat([pdf({ pages: 2 }), Buffer.alloc(26 * 1024 * 1024, 10)]));

// Cztery zestawy (przeglądarka x urządzenie) naraz: każdy ma własną przeglądarkę i własną pamięć.
const sets = engines.flatMap((engine) => /** @type {const} */ (["telefon", "komputer"]).map((device) => ({ engine, device })));
await Promise.all(sets.map(async ({ engine, device }) => {
  const browser = await pw[engine].launch();
  // po dwa przypadki naraz (osobne konteksty): większość czasu to czekanie, nie praca procesora
  /** @type {(() => Promise<void>)[]} */ const cases = [];
  /** @param {string} name @param {(x: any) => Promise<[any, unknown]>} fn @param {{ intro?: boolean, init?: () => void }} [opts] */
  const test = (name, fn, opts) => { cases.push(() => runCase(name, fn, opts)); };
  /** @param {string} name @param {(x: any) => Promise<[any, unknown]>} fn @param {{ intro?: boolean, init?: () => void }} [opts] */
  const runCase = async (name, fn, { intro = false, init } = {}) => {
    if (process.env.ONLY && !process.env.ONLY.split("|").some((w) => name.includes(w))) return;
    const context = await browser.newContext({ serviceWorkers: "block", locale: "pl-PL", ...DEVICES[device] });
    await context.addInitScript(() => { /** @type {any} */ (window).__dwbNoResume = false; });
    context.setDefaultTimeout(15000);
    if (!intro) await context.addInitScript(() => { try { localStorage.setItem("dwb-intro-at", String(Date.now())); } catch (_) { /* bez pamięci */ } });
    if (init) await context.addInitScript(init);
    /** @type {string[]} */ const errors = [];
    /** @type {string[]} */ const asked = [];
    context.on("request", (r) => asked.push(r.url()));
    /** @type {import("playwright").Page} */ let page;
    const js = (/** @type {string} */ code) => page.evaluate(code);
    const until = async (/** @type {string} */ code, max = 15000) => { for (const end = Date.now() + max; !(await js(code));) { if (Date.now() > end) throw new Error(`nie doczekano: ${code}`); await page.waitForTimeout(30); } };
    const start = async (query = "") => { page = await context.newPage(); page.on("pageerror", (e) => errors.push(e.message)); await page.goto(APP_URL + query, { waitUntil: "load" }); };
    const idle = async () => { await js(`dwbOpenDocs._idle()`); await until(`loadingOverlayEl.classList.contains("hidden")`); };
    const open = async (/** @type {string} */ file, /** @type {Buffer | string} */ from, how = "") => {
      await page.setInputFiles("#fileInput", typeof from === "string" ? from : { name: file, mimeType: file.endsWith(".pdf") ? "application/pdf" : DOCX, buffer: from });
      if (file.endsWith(".pdf")) await page.click("#pdfChoiceView");
      if (how) { await page.fill("dialog[open] input", how); await page.keyboard.press("Enter"); }
      await until(`currentFileName === ${JSON.stringify(file)}`); await idle();
    };
    const seen = (/** @type {string} */ state) => js(`(() => { Object.defineProperty(document, "visibilityState", { configurable: true, get: () => "${state}" }); document.dispatchEvent(new Event("visibilitychange")); })()`);
    const saved = async () => { await js(`dwbSession._flush()`); await js(`dwbDrafts._flush()`); await js(`dwbSession._flush()`); };
    const kill = async () => { await seen("hidden"); await saved(); await page.close({ runBeforeUnload: false }); };
    const again = async (query = "") => { await start(query); await js(`dwbDrafts._ready()`); await idle(); if (query) await until(`!!currentFileName`); };
    // kod w tej samej pamięci przeglądarki, ale bez działającej aplikacji (nic nie nadpisze znacznika)
    const aside = async (/** @type {any} */ fn, /** @type {any} */ arg) => { const p = await context.newPage(); await p.goto(`${APP_URL}manifest.json`); const r = await p.evaluate(fn, arg); await p.close(); return r; };
    // nowa karta (osobny proces) musi już widzieć zmianę, dlatego sprawdzamy ją z kolejnej strony
    const setMark = async (/** @type {string} */ m) => {
      for (let i = 0; i < 20; i++) {
        await aside((/** @type {string} */ m) => localStorage.setItem("dwb-session-v1", m), m);
        if (await aside(() => localStorage.getItem("dwb-session-v1"), null) === m) return;
      }
      throw new Error("znacznik się nie zapisał");
    };
    const mark = () => aside(() => localStorage.getItem("dwb-session-v1"), null);
    const files = () => js(`(async () => { const d = await new Promise((r) => { const q = indexedDB.open("dwb-session", 1); q.onsuccess = () => r(q.result); }); const n = await new Promise((r) => { const q = d.transaction("files").objectStore("files").count(); q.onsuccess = () => r(q.result); }); d.close(); return n; })()`);
    // awaria: strona znika bez żadnego zdarzenia
    const crash = async () => { await js(`for (const [w, n] of [[window, "pagehide"], [document, "visibilitychange"]]) w.addEventListener(n, (e) => e.stopImmediatePropagation(), true)`); await page.close({ runBeforeUnload: false }); };
    const use = (/** @type {import("playwright").Page} */ p) => { page = p; };
    const state = () => js(`({ name: currentFileName, dirty: hasUnsavedChanges, read: readOnlyMode, cards: document.querySelectorAll("#draftRecovery .draft-card").length, dialog: !!document.querySelector("dialog[open]"), mark: localStorage.getItem("dwb-session-v1"), tried: localStorage.getItem("dwb-session-try-v1") })`);
    const type = async (/** @type {string} */ text) => { await js(`appFrame.setReadOnly(false)`); await until(`!inlineLocksPending && !!document.querySelector(".docx-edit-root .docx-editable-p")`); await js(`focusParagraphAtOffset(0, 0)`); await page.keyboard.type(text); };
    const view = () => js(`docCanvasEl.textContent`);
    let ok = false, /** @type {unknown} */ info = "";
    try { [ok, info] = await fn({ context, js, until, start, idle, open, seen, saved, kill, again, state, type, view, asked, setMark, mark, files, crash, use, page: () => page }); } catch (e) { info = String(e).slice(0, 700); }
    if (!ok || errors.length) failed++;
    console.log(`${ok && !errors.length ? "OK  " : "FAIL"} [${engine}, ${device}] ${name}${ok && !errors.length ? "" : ` ${JSON.stringify({ info, errors }).slice(0, 1200)}`}`);
    await context.close();
  };

  // ── wznowienie ─────────────────────────────────────────────────────────────
  test("czysty DOCX wraca sam: Edycja, zoom i miejsce, bez pytania i bez „niezapisane”", async ({ js, until, start, open, seen, kill, again, state }) => {
    await start(); await open("umowa.docx", sample("przewodnik.docx"));
    await js(`appFrame.setReadOnly(false)`); await js(`commitDocZoom(1.2)`); await until(`Math.abs(getDocZoom() - 1.2) < 0.01`);
    await until(`(restoreDocScrollAnchor({ index: 25, frac: 0, gap: 0 }), captureDocScrollAnchor().index > 20)`);
    const before = await js(`captureDocScrollAnchor()`);
    await kill(); await again();
    await until(`Math.abs(captureDocScrollAnchor().index - ${before.index}) <= 1`); // miejsce dojeżdża razem z układem
    const early = (await state()).tried; await seen("hidden"); await seen("visible"); // licznik prób stoi, aż dokument dożyje zejścia w tło
    const s = await state(), after = await js(`captureDocScrollAnchor()`), zoom = await js(`getDocZoom()`);
    return [/:1$/.test(early) && s.name === "umowa.docx" && !s.dirty && !s.read && !s.dialog && !s.tried && Math.abs(after.index - before.index) <= 1 && before.index > 20 && Math.abs(zoom - 1.2) < 0.01, { early, s, before, after, zoom }];
  });
  test("PDF wraca sam na tej samej stronie i w tym samym powiększeniu", async ({ js, until, start, open, kill, again, state }) => {
    await start(); await open("skan.pdf", pdf({ pages: 12 }));
    await js(`dwbPdfViewer.setZoom(0.8)`); await js(`docViewportEl.scrollTop = 3000`); await until(`dwbPdfViewer.getCurrentPage() > 1`);
    const at = await js(`[docViewportEl.scrollTop, dwbPdfViewer.getCurrentPage(), dwbPdfViewer.getZoom()]`);
    await kill(); await again();
    await until(`dwbPdfViewer.getCurrentPage() === ${at[1]}`); const s = await state(), now = await js(`[docViewportEl.scrollTop, dwbPdfViewer.getCurrentPage(), dwbPdfViewer.getZoom()]`);
    return [s.name === "skan.pdf" && !s.dialog && at[0] > 1000 && Math.abs(at[0] - now[0]) < 3 && at[1] === now[1] && at[2] === now[2], { s, at, now }];
  });
  test("awaria na pierwszym planie, bez zdarzenia „w tło”: PDF i tak wraca na oglądaną stronę", async ({ js, until, start, open, page, again }) => {
    await start(); await open("skan.pdf", pdf({ pages: 12 })); await js(`docViewportEl.scrollTop = 3000`);
    await until(`JSON.parse(localStorage.getItem("dwb-session-v1") || "{}").top > 2000`);
    // żadne zdarzenie przy zamykaniu nie dopisuje już miejsca
    await js(`window.addEventListener("pagehide", (e) => e.stopImmediatePropagation(), true)`); const top = await js(`docViewportEl.scrollTop`);
    await page().close({ runBeforeUnload: false }); await again();
    const now = await js(`docViewportEl.scrollTop`);
    return [Math.abs(now - top) < 3, { top, now }];
  });
  test("niezapisane zmiany wracają same i dalej świeci „Zapisz”", async ({ start, open, type, kill, again, state, view }) => {
    await start(); await open("umowa.docx", sample("sample.docx")); await type("Nowezdanie ");
    await kill(); await again();
    const s = await state();
    return [s.name === "umowa.docx" && s.dirty && (await view()).includes("Nowezdanie"), s];
  });
  test("po powrocie i drugim ubiciu dalej wraca najnowsza wersja", async ({ start, open, type, kill, again, state, view }) => {
    await start(); await open("umowa.docx", sample("sample.docx")); await type("Raz "); await kill();
    await again(); await type("Dwa "); await kill(); await again();
    const text = await view();
    return [text.includes("Raz") && text.includes("Dwa") && (await state()).dirty, text.slice(0, 80)];
  });

  // ── starsza kopia kontra nowszy szkic ──────────────────────────────────────
  test("awaria bez zejścia w tło: znacznik mówi „czysty”, a wraca nowszy szkic", async ({ js, start, open, type, saved, again, page, view, state, setMark }) => {
    await start(); await open("umowa.docx", sample("sample.docx")); await js(`dwbSession.snapshot()`); await saved(); await js(`dwbSession.snapshot()`);
    const clean = await js(`localStorage.getItem("dwb-session-v1")`);
    await type("Nowszezdanie "); await js(`dwbDrafts.saveImmediately()`); await saved();
    await page().close({ runBeforeUnload: false }); await setMark(clean); await again();
    const s = await state();
    return [JSON.parse(clean).dirty === false && s.dirty && (await view()).includes("Nowszezdanie"), { s, clean }];
  });
  test("nowszy szkic tego pliku pod innym numerem: kopia się nie otwiera, czeka karta „Przywróć”", async ({ js, start, open, type, saved, again, page, state, setMark }) => {
    await start(); await open("umowa.docx", sample("sample.docx")); await js(`dwbSession.snapshot()`); await saved(); await js(`dwbSession.snapshot()`);
    const clean = JSON.parse(await js(`localStorage.getItem("dwb-session-v1")`));
    await type("Nowszezdanie "); await js(`dwbDrafts.saveImmediately()`); await saved();
    await page().close({ runBeforeUnload: false }); await setMark(JSON.stringify({ ...clean, draft: "inny" })); await again();
    const s = await state();
    return [!s.name && s.cards === 1, s];
  });
  test("zmiany były, a szkic zginął: czysta kopia nie udaje ostatniego stanu", async ({ start, open, type, kill, again, page, state }) => {
    await start(); await open("umowa.docx", sample("sample.docx")); await type("Zguba "); await kill();
    const p = await page().context().newPage(); await p.goto(`${APP_URL}manifest.json`);
    const mark = await p.evaluate(() => new Promise((r) => { const q = indexedDB.open("dwb-drafts", 1); q.onsuccess = () => { const tr = q.result.transaction("drafts", "readwrite"); tr.objectStore("drafts").clear(); tr.oncomplete = () => { q.result.close(); r(localStorage.getItem("dwb-session-v1") || ""); }; }; }));
    await p.close();
    await again(); const s = await state();
    return [JSON.parse(/** @type {string} */ (mark)).dirty && !s.name, s];
  });

  // ── hasło ──────────────────────────────────────────────────────────────────
  for (const [name, make] of /** @type {[string, () => Promise<Buffer>][]} */ ([
    ["tajne.docx", async () => Buffer.from(await crypt.encrypt(new Uint8Array(sample("sample.docx")), "haslo1"))],
    ["tajne.pdf", async () => pdf({ password: "haslo1" })],
  ])) test(`${name} z hasłem: po ubiciu nic nie zostaje, nie wraca ani on, ani plik otwarty przed nim`, async ({ js, start, open, saved, kill, again, state }) => {
    await start(); await open("jawny.docx", sample("sample.docx")); await js(`dwbSession.snapshot()`); await saved();
    await open(name, await make(), "haslo1"); await js(`dwbSession.snapshot()`); await saved();
    const left = await js(`(async () => { const d = await new Promise((r) => { const q = indexedDB.open("dwb-session", 1); q.onsuccess = () => r(q.result); }); const n = await new Promise((r) => { const q = d.transaction("files").objectStore("files").count(); q.onsuccess = () => r(q.result); }); d.close(); return n; })()`);
    await kill(); await again(); const s = await state();
    return [left === 0 && !s.name && !s.dialog && !s.mark, { left, s }];
  });
  test("DOCX z hasłem i niezapisaną zmianą: karta „Przywróć” czeka, treści ani okna hasła nie widać", async ({ start, open, type, kill, again, state, view }) => {
    await start(); await open("tajne.docx", Buffer.from(await crypt.encrypt(new Uint8Array(sample("sample.docx")), "haslo1")), "haslo1"); await type("Sekret ");
    await kill(); await again(); const s = await state();
    return [!s.name && !s.dialog && s.cards === 1 && !(await view()).trim(), s];
  });

  test("PDF z hasłem zamieniony na Word: nie wraca sam ani jako szkic, ani po zapisaniu; czeka karta „Przywróć”", async ({ js, page, until, idle, start, open, saved, kill, again, state, files }) => {
    await start(); await open("tajne.pdf", pdf({ password: "haslo1" }), "haslo1");
    await js(`dwbPdfViewer.convertToDocx ? (dwbPdfViewer.convertToDocx(), 0) : document.getElementById("pdfConvertBtn").click()`);
    await until(`!!document.querySelector("dialog[open] input[type=password]")`); await page().fill("dialog[open] input[type=password]", "haslo1"); await page().keyboard.press("Enter");
    await until(`currentFileName === "tajne.docx"`, 30000); await idle(); await js(`dwbDrafts.saveImmediately()`); await js(`dwbSession.snapshot()`); await saved();
    const draftOnly = await files(); await kill(); await again(); const s = await state();
    await page().click("#draftRecovery .btn.primary"); await until(`currentFileName === "tajne.docx"`); await idle();
    await js(`setDirtyState(false)`); await js(`dwbSession.snapshot()`); await saved(); const clean = await files();
    await kill(); await again(); const s2 = await state();
    return [draftOnly === 0 && !s.name && s.cards === 1 && !s.mark && clean === 0 && !s2.name && !s2.mark, { draftOnly, s, clean, s2 }];
  });
  for (const [what, name, make, how] of /** @type {[string, string, () => Promise<Buffer | string>, string][]} */ ([
    ["z hasłem", "tajne.docx", async () => Buffer.from(await crypt.encrypt(new Uint8Array(sample("sample.docx")), "haslo1")), "haslo1"],
    ["ponad limit", "duzy.pdf", async () => BIG, ""],
  ])) test(`plik z zewnątrz, a po nim plik ${what}: dokument z poprzedniego okna już nie wraca`, async ({ js, until, start, open, saved, kill, again, state, files }) => {
    await start(); await open("jawny.docx", sample("sample.docx")); await kill();
    await start("?open=file"); await js(`dwbDrafts._ready()`); const kept = !!(await state()).mark;
    await open(name, await make(), how); await js(`dwbSession.snapshot()`); await saved(); await until(`!localStorage.getItem("dwb-session-v1")`); const left = await files();
    await kill(); await again(); const s = await state();
    return [kept && left === 0 && !s.name && !s.mark, { kept, left, s }];
  });

  // ── pętla restartów ────────────────────────────────────────────────────────
  // wolne rysowanie: tyle trwa większy plik na telefonie
  const slow = () => document.addEventListener("DOMContentLoaded", () => {
    const w = /** @type {any} */ (window), draw = w.renderCurrentDocument;
    w.renderCurrentDocument = async (/** @type {any[]} */ ...a) => { await new Promise((r) => setTimeout(r, Number(localStorage.getItem("test-wolno") || 0))); return draw(...a); };
  });
  test("aplikacja pada w trakcie wznawiania: po dwóch próbach trzeci start pokazuje ekran startowy", async ({ context, start, open, until, seen, crash, kill, again, state, files }) => {
    await start(); await open("umowa.docx", sample("sample.docx")); await kill();
    // otwieranie utyka na dobre od chwili, gdy rusza licznik (wcześniej open-docs.js podmieniłby atrapę)
    await context.addInitScript(() => {
      const set = Storage.prototype.setItem;
      Storage.prototype.setItem = function (/** @type {string} */ k, /** @type {string} */ v) {
        if (k === "dwb-session-try-v1") /** @type {any} */ (window).ingestFile = () => { /** @type {any} */ (window).__stuck = true; return new Promise(() => {}); };
        return set.call(this, k, v);
      };
    });
    /** @type {any[]} */ const tried = [];
    for (let i = 0; i < 2; i++) { await start(); await until(`window.__stuck === true`); await seen("hidden"); tried.push((await state()).tried); await crash(); }
    await again(); const s = await state(), left = await files();
    return [/:1$/.test(tried[0]) && /:2$/.test(tried[1]) && !s.name && !s.mark && !s.tried && left === 0, { tried, s, left }];
  });
  test("plik wywraca aplikację dopiero po wczytaniu: też najwyżej dwie próby", async ({ start, open, kill, again, crash, state }) => {
    await start(); await open("umowa.docx", sample("sample.docx")); await kill();
    /** @type {string[]} */ const names = [];
    for (let i = 0; i < 3; i++) { await again(); names.push((await state()).name); await crash(); }
    return [names.join() === "umowa.docx,umowa.docx,", names];
  });
  test("awaria między zapisem pliku a znacznika: dokument dalej wraca", async ({ start, open, kill, again, state, mark, setMark }) => {
    await start(); await open("umowa.docx", sample("sample.docx")); await kill(); const m = JSON.parse(await mark());
    await setMark(JSON.stringify({ ...m, rev: "poprzedni", at: m.at - 60000, dirty: true, draft: "zapisany" })); await again(); const s = await state();
    return [s.name === "umowa.docx" && !s.dirty, s];
  });
  test("zejście w tło w trakcie wczytywania nie zeruje licznika prób, a po wczytaniu zeruje", async ({ js, until, start, open, kill, again, seen, state }) => {
    await start(); await open("umowa.docx", sample("sample.docx")); await js(`localStorage.setItem("test-wolno", "1200")`); await kill();
    await start(); await until(`!!originalFileBytes`); await seen("hidden"); await seen("visible"); const during = (await state()).tried;
    await js(`dwbDrafts._ready()`); await seen("hidden"); const s = await state();
    return [/:1$/.test(during) && s.name === "umowa.docx" && !s.tried, { during, s }];
  }, { init: slow });
  test("wolno rysowany dokument wraca za każdym razem i zostawia najwyżej jedną kopię", async ({ js, start, open, saved, kill, again, state, files }) => {
    await start(); await open("umowa.docx", sample("sample.docx")); await js(`localStorage.setItem("test-wolno", "1200")`); await kill();
    /** @type {any[]} */ const got = [];
    for (let i = 0; i < 3; i++) { await again(); got.push((await state()).name, await files()); await kill(); }
    await again(); await js(`requestCloseDocument()`); await saved(); const left = await files();
    return [got.join() === "umowa.docx,1,umowa.docx,1,umowa.docx,1" && left === 0, { got, left }];
  }, { init: slow });
  test("brak miejsca: przewijanie nie ponawia zapisu tego samego pliku", async ({ js, until, start, open, state }) => {
    await start(); await open("skan.pdf", pdf({ pages: 6 })); await until(`window.__puts > 0`); await js(`dwbSession._flush()`); const first = await js(`window.__puts`);
    for (let i = 1; i < 4; i++) { await js(`docViewportEl.scrollTop = ${i * 300}`); await js(`dwbSession.snapshot()`); await js(`dwbSession._flush()`); }
    const puts = await js(`window.__puts`); return [puts === first && !(await state()).mark, { first, puts }];
  }, { init: () => {
    const put = IDBObjectStore.prototype.put; /** @type {any} */ (window).__puts = 0;
    IDBObjectStore.prototype.put = function (/** @type {any[]} */ ...a) { if (!a[0]?.win) return /** @type {any} */ (put).apply(this, a); /** @type {any} */ (window).__puts++; throw new DOMException("pełno", "QuotaExceededError"); };
  } });
  test("zepsuta kopia: ekran startowy, a następny start już jej nie rusza", async ({ js, start, open, kill, again, page, state }) => {
    await start(); await open("umowa.docx", sample("sample.docx")); await kill();
    const p = await page().context().newPage(); await p.goto(`${APP_URL}manifest.json`);
    await p.evaluate(async () => {
      const d = await new Promise((r) => { const q = indexedDB.open("dwb-session", 1); q.onsuccess = () => r(q.result); });
      const s = /** @type {any} */ (d).transaction("files", "readwrite").objectStore("files");
      await new Promise((r) => { s.getAll().onsuccess = (/** @type {any} */ e) => { const f = e.target.result[0]; s.put({ ...f, bytes: f.bytes.slice(0, 900) }).onsuccess = r; }; });
      /** @type {any} */ (d).close();
    });
    await p.close();
    await again(); const s = await state(); await page().close({ runBeforeUnload: false });
    await again(); const toasts = await js(`document.querySelectorAll("#toastContainer .toast.error").length`), s2 = await state();
    return [!s.name && !s.mark && !s.tried && !s2.name && !toasts, { s, s2, toasts }];
  });
  test("plik ponad limit nie zostawia migawki", async ({ js, start, open, saved, kill, again, state }) => {
    await start(); await open("duzy.pdf", BIG); await js(`dwbSession.snapshot()`); await saved();
    await kill(); await again(); const s = await state();
    return [!s.name && !s.mark, s];
  });

  // ── zamknięcie celowe, czas, inne okna ─────────────────────────────────────
  test("dokument zamknięty celowo nie wraca", async ({ js, start, open, saved, kill, again, state }) => {
    await start(); await open("umowa.docx", sample("sample.docx")); await js(`dwbSession.snapshot()`); await saved(); await js(`dwbSession.snapshot()`);
    const had = await js(`!!localStorage.getItem("dwb-session-v1")`);
    await js(`requestCloseDocument()`); await kill(); await again(); const s = await state();
    return [had && !s.name && !s.mark, { had, s }];
  });
  test("po 12 h zostaje ekran startowy, tuż przed 12 h dokument wraca", async ({ start, open, kill, again, state, mark, setMark }) => {
    await start(); await open("umowa.docx", sample("sample.docx")); await kill();
    const shift = async (/** @type {number} */ ms) => setMark(JSON.stringify({ ...JSON.parse(await mark()), at: Date.now() - ms }));
    await shift(12 * H - 60000); await again(); const near = await state(); await kill();
    await shift(12 * H + 1000); await again(); const late = await state();
    return [near.name === "umowa.docx" && !late.name, { near, late }];
  });
  test("drugie okno nie przejmuje dokumentu, gdy pierwsze dalej działa", async ({ js, start, open, seen, saved, again, state }) => {
    await start(); await open("umowa.docx", sample("sample.docx")); await seen("hidden"); await saved(); await js(`dwbSession.snapshot()`);
    await again(); const s = await state();
    return [!s.name && !!s.mark, s];
  });
  // uśpiona karta nie odpowiada na BroadcastChannel, choć dalej ma dokument
  const mute = () => { BroadcastChannel.prototype.postMessage = () => {}; };
  test("uśpione okno z niezapisaną pracą: drugie jej nie przejmuje ani nie proponuje, a nic nie ginie", async ({ js, start, open, type, seen, saved, kill, again, state, view, page, use }) => {
    await start(); await open("umowa.docx", sample("sample.docx")); await type("Raz "); await seen("hidden"); await saved(); const first = page();
    await again(); const s = await state(); const taken = await js(`dwbDrafts.restore(${JSON.stringify(JSON.parse(s.mark).draft)})`); const second = page();
    use(first); await seen("visible"); await type("Dwa "); await second.close(); await kill(); await again(); const text = await view();
    return [!s.name && s.cards === 0 && !!s.mark && taken === false && text.includes("Raz") && text.includes("Dwa"), { s, taken, text: text.slice(0, 60) }];
  }, { init: mute });
  test("poprzednie okno zamyka się powoli: dokument i karta szkicu i tak wracają", async ({ until, start, open, type, seen, saved, again, state, page, kill }) => {
    await start(); await open("umowa.docx", sample("sample.docx")); await seen("hidden"); await saved(); const first = page();
    const closing = new Promise((r) => { setTimeout(() => r(first.close({ runBeforeUnload: false })), 1300); }); await again(); await closing; const s = await state(); await kill();
    // karta szkicu bez wznowienia (dokument z hasłem nie ma znacznika)
    await start(); await open("tajne.docx", Buffer.from(await crypt.encrypt(new Uint8Array(sample("sample.docx")), "haslo1")), "haslo1"); await type("Sekret "); await seen("hidden"); await saved(); const second = page();
    const closing2 = new Promise((r) => { setTimeout(() => r(second.close({ runBeforeUnload: false })), 1300); }); await start(); await until(`document.querySelectorAll("#draftRecovery .draft-card").length === 1`); await closing2;
    return [s.name === "umowa.docx", s];
  }, { init: mute });
  test("bez blokad przeglądarki: zapis w jednym oknie nie zabiera szkicu z drugiego", async ({ js, start, open, type, seen, saved, kill, again, state, view, page, use }) => {
    await start(); await open("umowa.docx", sample("sample.docx")); await type("Raz "); await seen("hidden"); await saved(); const first = page();
    await again(); const took = (await state()).name; await type("Dwa "); await js(`dwbDrafts.saveImmediately()`); await saved(); const second = page();
    use(first); await js(`setDirtyState(false)`); await saved(); use(second);
    await type("Trzy "); await kill(); use(first); await kill(); await again(); const text = await view();
    return [took === "umowa.docx" && ["Raz", "Dwa", "Trzy"].every((w) => text.includes(w)), { took, text: text.slice(0, 60) }];
  }, { init: () => { BroadcastChannel.prototype.postMessage = () => {}; Object.defineProperty(navigator, "locks", { value: undefined }); } });
  test("drugie okno otwarte w trakcie wznawiania nie kasuje znacznika ani kopii pierwszego", async ({ js, until, start, open, kill, again, state, files, page, use }) => {
    await start(); await open("umowa.docx", sample("sample.docx")); await js(`localStorage.setItem("test-wolno", "2500")`); await kill();
    await start(); await until(`!!localStorage.getItem("dwb-session-try-v1")`); const first = page();
    await again(); const s = await state(), left = await files(); await page().close(); use(first);
    await js(`dwbDrafts._ready()`); const back = (await state()).name; await kill(); await again(); const later = (await state()).name;
    return [!s.name && !!s.mark && /:1$/.test(s.tried) && left === 1 && back === "umowa.docx" && later === "umowa.docx", { s, left, back, later }];
  }, { init: slow });
  test("plik otwarty tuż po wznowionym zachowuje swój tryb i miejsce", async ({ context, js, until, start, open, kill, again, state }) => {
    await start(); await open("umowa.docx", sample("przewodnik.docx")); await js(`appFrame.setReadOnly(false)`);
    await until(`(restoreDocScrollAnchor({ index: 25, frac: 0, gap: 0 }), captureDocScrollAnchor().index > 20)`); await kill();
    // następny plik stoi już na wierzchu, zanim wznowienie zdąży nałożyć tryb i miejsce
    await context.addInitScript(() => { const set = Storage.prototype.setItem; let once = false; Storage.prototype.setItem = function (/** @type {string} */ k, /** @type {string} */ v) {
      set.call(this, k, v); if (k !== "dwb-session-try-v1" || once) return; once = true; // open-docs.js ma już swoje opakowanie
      const w = /** @type {any} */ (window), open = w.ingestFile;
      w.ingestFile = async (/** @type {any[]} */ ...a) => { const ok = await open(...a); if (a[1]?.onlyIfEmpty) { const b = await (await fetch("docs/samples/przewodnik.docx")).arrayBuffer(); await open(new File([b], "drugi.docx"), { silent: true }); appFrame.setReadOnly(true); } return ok; };
    }; });
    await again(); await js(`new Promise((r) => requestAnimationFrame(() => setTimeout(r, 0)))`); const s = await state(), index = await js(`captureDocScrollAnchor()?.index`), tabs = await js(`dwbOpenDocs.list().length`);
    return [s.name === "drugi.docx" && s.read && index < 5 && tabs === 2, { s, index, tabs }];
  });
  test("plik otwarty w trakcie szykowania szkicu ma pierwszeństwo, a szkic czeka", async ({ context, js, start, open, type, kill, again, state }) => {
    await start(); await open("umowa.docx", sample("sample.docx")); await type("Raz "); await kill();
    await context.addInitScript(() => document.addEventListener("DOMContentLoaded", () => {
      const w = /** @type {any} */ (window), build = w.buildPatchedDocx; let once = false;
      w.buildPatchedDocx = async (/** @type {any[]} */ ...a) => { if (!once) { once = true; const b = await (await fetch("docs/samples/headings-sample.docx")).arrayBuffer(); await w.ingestFile(new File([b], "drugi.docx"), { silent: true }); } return build(...a); };
    }));
    await again(); const s = await state(), left = await js(`dwbDrafts.recoverable().then((r) => r.length)`), tabs = await js(`dwbOpenDocs.list().length`);
    return [s.name === "drugi.docx" && left === 1 && tabs === 1, { s, left, tabs }];
  });
  test("włączone Sugerowanie wraca jako Sugerowanie", async ({ js, until, start, open, saved, kill, again, state }) => {
    await start(); await open("umowa.docx", sample("sample.docx")); await js(`localStorage.setItem("dwb-author", "Test")`); await js(`appFrame.setReadOnly(false)`); await js(`dwbSession.snapshot()`); await saved();
    await js(`dwbTrack.start({ silent: true })`); await kill(); await again(); await until(`dwbTrack.isOn()`); const s = await state();
    return [!s.read && !s.dirty, s];
  });
  test("wznowiony plik zachowuje w „Poprzednich wersjach” treść sprzed zapisu", async ({ js, start, open, kill, again }) => {
    await start(); await open("umowa.docx", sample("sample.docx")); await kill(); await again();
    const n = await js(`(async () => { const b = (await buildPatchedDocx(originalFileBytes, [{ op: "affix", prefix: "", suffix: "!", scope: "all" }])).bytes; await dwbVersions.saved(b, { name: "umowa_2.docx", saveAs: true }); const d = await dwbComfort.db(); return new Promise((r) => { const q = d.transaction("versions").objectStore("versions").getAll(); q.onsuccess = () => r(q.result.flatMap((x) => (x.list || []).map((v) => v.kind))); }); })()`);
    return [n.length === 2, n];
  });

  // ── plik na dysku ──────────────────────────────────────────────────────────
  // prawdziwy uchwyt z prywatnego dysku przeglądarki (da się go zapisać w IndexedDB); zgodę i odpowiedź dysku udajemy
  const disk = () => {
    const H = /** @type {any} */ (window).FileSystemFileHandle?.prototype; if (!H) return;
    const get = H.getFile, is = (/** @type {string} */ k) => localStorage.getItem("test-dysk") === k;
    H.queryPermission = async () => (is("pyta") ? "prompt" : "granted"); H.requestPermission = async () => "granted";
    H.getFile = function () { if (is("blad")) return Promise.reject(new DOMException("x", "NotReadableError")); return is("milczy") ? new Promise(() => {}) : get.call(this); };
    /** @type {any} */ (window).__put = async (/** @type {string} */ from, extra = 0) => { const h = await (await navigator.storage.getDirectory()).getFileHandle("umowa.docx", { create: true }); const b = new Uint8Array(await (await fetch(from)).arrayBuffer()); const w = await h.createWritable(); await w.write(b); if (extra) await w.write(new Uint8Array(extra)); await w.close(); return h; };
    /** @type {any} */ (window).__open = async () => { const h = await (await navigator.storage.getDirectory()).getFileHandle("umowa.docx"); return dwbOpenDocs.openFiles([{ file: await get.call(h), handle: h }]); };
  };
  const A = "docs/samples/sample.docx", B = "docs/samples/headings-sample.docx";
  if (engine === "chromium") {
    const onDisk = async (/** @type {any} */ x) => { await x.start(); await x.js(`__put("${A}")`); await x.js(`__open()`); await x.idle(); await x.js(`dwbSession.snapshot()`); await x.saved(); };
    test("brak zgody po restarcie: kopia z powiązaniem i dymkiem, a „Zapisz” pyta, gdy plik na dysku jest już inny", async (x) => {
      await onDisk(x); await x.js(`localStorage.setItem("test-dysk", "pyta")`); await x.kill(); await x.again();
      const s = await x.state(), linked = await x.js(`!!fileHandle && !!currentFileStamp?.unsure`), toast = await x.js(`document.getElementById("toastContainer").textContent`);
      const size = await x.js(`__put("${B}").then((h) => h.getFile()).then((f) => f.size)`);
      x.js(`void saveDocument()`); await x.until(`!!document.querySelector("dialog[open]")`); const asks = await x.js(`document.querySelector("dialog[open]").textContent`);
      await x.page().keyboard.press("Escape"); await x.until(`!document.querySelector("dialog[open]")`);
      const after = await x.js(`navigator.storage.getDirectory().then((d) => d.getFileHandle("umowa.docx")).then((h) => h.getFile()).then((f) => f.size)`);
      return [s.name === "umowa.docx" && linked && /To kopia z/.test(toast) && /zmienił się na dysku/.test(asks) && after === size, { s, linked, toast, asks, size, after }];
    }, { init: disk });
    test("dysk nie odpowiada: aplikacja nie wisi, otwiera kopię", async (x) => {
      await onDisk(x); await x.js(`localStorage.setItem("test-dysk", "milczy")`); await x.kill(); const t0 = Date.now(); await x.again();
      const s = await x.state(), ms = Date.now() - t0; return [s.name === "umowa.docx" && (await x.js(`!!currentFileStamp?.unsure`)) && ms < 12000, { s, ms }];
    }, { init: disk });
    test("szkic pliku z dysku: gdy dysk milczy, wraca i dalej jest z nim powiązany", async (x) => {
      await onDisk(x); await x.type("Raz "); await x.js(`dwbDrafts.saveImmediately()`); await x.saved(); await x.js(`localStorage.setItem("test-dysk", "milczy")`); await x.kill(); await x.again();
      const s = await x.state(); return [s.name === "umowa.docx" && s.dirty && (await x.js(`!!fileHandle && !!currentFileStamp?.unsure`)), s];
    }, { init: disk });
    test("plik na dysku nowszy: wraca nowy; nowszy i za duży: ekran startowy z dymkiem, nie stara kopia", async (x) => {
      await onDisk(x); await x.js(`__put("${B}")`); await x.kill(); await x.again(); const fresh = (await x.view()).slice(0, 4000), s = await x.state();
      await x.js(`dwbSession.snapshot()`); await x.saved(); await x.js(`__put("${A}", 26 * 1024 * 1024)`); await x.kill(); await x.again();
      const s2 = await x.state(), toast = await x.js(`document.getElementById("toastContainer").textContent`);
      const want = await x.js(`(async () => { await ensureDocLibs(); const b = await (await fetch("${B}")).arrayBuffer(); const z = await JSZip.loadAsync(b); return new DOMParser().parseFromString(await z.file("word/document.xml").async("string"), "application/xml").getElementsByTagName("w:t")[0].textContent; })()`);
      return [s.name === "umowa.docx" && fresh.includes(want) && !s2.name && /jest teraz duży/.test(toast), { s, want, s2, toast }];
    }, { init: disk });
    test("„Otwórz za pomocą” drugi raz: czysta karta bierze nową treść, przy zmianach pyta, a szybkie dwa razy to jedna karta", async (x) => {
      await x.start(); await x.js(`__put("${A}")`); await x.js(`Promise.all([__open(), __open()])`); await x.idle();
      const size = () => x.js(`originalFileBytes.byteLength`), tabs = () => x.js(`dwbOpenDocs.list().length`), one = await tabs(), old = await size();
      await x.js(`__put("${B}")`); await x.js(`__open()`); await x.idle(); const fresh = await size(), two = await tabs();
      await x.type("Moje "); await x.js(`__put("${A}")`); x.js(`void __open()`); await x.until(`!!document.querySelector("dialog[open]")`); await x.page().keyboard.press("Escape"); await x.js(`new Promise((r) => setTimeout(r, 0))`); await x.until(`!document.querySelector("dialog[open]")`); await x.idle();
      const kept = (await x.view()).includes("Moje"), unsure = await x.js(`!!currentFileStamp?.unsure`);
      x.js(`void __open()`); await x.until(`!!document.querySelector("dialog[open]")`); await x.page().click("dialog[open] .danger"); await x.until(`originalFileBytes?.byteLength === ${old}`); await x.idle(); const s = await x.state();
      // karta w tle też dostaje nową treść
      await x.open("inny.docx", sample("przewodnik.docx")); await x.js(`__put("${B}")`); await x.js(`__open()`); await x.idle();
      return [one === 1 && two === 1 && fresh !== old && kept && unsure && !s.dirty && (await size()) === fresh && (await tabs()) === 2, { one, two, old, fresh, kept, unsure, s, last: await size(), tabs: await tabs() }];
    }, { init: disk });
    const onDiskSize = `navigator.storage.getDirectory().then((d) => d.getFileHandle("umowa.docx")).then((h) => h.getFile()).then((f) => f.size)`;
    const asks = async (/** @type {any} */ x) => { await x.until(`!!document.querySelector("dialog[open]")`); const text = await x.js(`document.querySelector("dialog[open]").textContent`); await x.page().keyboard.press("Escape"); await x.until(`!document.querySelector("dialog[open]")`); return text; };
    test("plik zmieniony, gdy dysk milczał przy powrocie: szkic trzyma odcisk starej treści i nie wiąże się z nowszym plikiem", async (x) => {
      await onDisk(x); await x.js(`localStorage.setItem("test-dysk", "milczy")`); await x.kill(); await x.again();
      await x.js(`localStorage.removeItem("test-dysk")`); await x.js(`__put("${B}")`); await x.type("Stare "); await x.js(`dwbDrafts.saveImmediately()`); await x.saved();
      await x.kill(); await x.again(); const s = await x.state(), linked = await x.js(`!!fileHandle`), toast = await x.js(`document.getElementById("toastContainer").textContent`);
      return [s.dirty && !linked && /zmienił/.test(toast), { s, linked, toast }];
    }, { init: disk });
    test("„Zapisz”, gdy dysk nie daje sprawdzić pliku: pyta, a po zapisie bez odczytu pyta znowu", async (x) => {
      await onDisk(x); await x.js(`localStorage.setItem("test-dysk", "pyta")`); await x.kill(); await x.again(); await x.js(`localStorage.setItem("test-dysk", "blad")`);
      x.js(`void saveDocument()`); const first = await asks(x);
      await x.type("Moje "); await x.js(`currentFileStamp = { ...currentFileStamp, unsure: false }`); // znowu pewny odcisk, ale po zapisie dysk milknie
      x.js(`void (window.__s = saveDocument())`); await x.until(`!!document.querySelector("dialog[open]")`); await x.page().click("dialog[open] .primary, dialog[open] .danger"); await x.js(`__s.then(() => true)`);
      const saved = !(await x.state()).dirty; x.js(`void saveDocument()`); const second = await asks(x);
      return [/Nie udało się sprawdzić/.test(first) && saved && /Nie udało się sprawdzić/.test(second), { first, saved, second }];
    }, { init: disk });
    test("sama nowa data pliku nie robi z niego nowszej wersji, także po dopisaniu litery", async (x) => {
      await x.start(); await x.js(`__put("${A}")`); await x.js(`__open()`); await x.idle(); await x.js(`new Promise((r) => setTimeout(r, 20))`);
      await x.js(`__put("${A}")`); await x.js(`__open()`); await x.type("Moje "); await x.js(`__open()`); await x.idle();
      const s = await x.state(); return [s.dirty && !s.dialog && (await x.view()).includes("Moje"), s];
    }, { init: disk });
    for (const where of ["na wierzchu", "w tle"]) test(`nowsza wersja z dysku jest uszkodzona: karta ${where} zostaje ze swoją pracą, Cofnij i szkicem`, async (x) => {
      await x.start(); await x.js(`__put("${A}")`); await x.js(`__open()`); await x.idle(); await x.type("Moje "); await x.js(`dwbDrafts.saveImmediately()`); await x.saved();
      if (where === "w tle") await x.open("inny.docx", sample("przewodnik.docx"));
      await x.js(`navigator.storage.getDirectory().then((d) => d.getFileHandle("umowa.docx")).then((h) => h.createWritable()).then(async (w) => { await w.write("to nie jest dokument"); await w.close(); })`);
      x.js(`void __open()`); await x.until(`!!document.querySelector("dialog[open]")`); await x.page().click("dialog[open] .danger"); await x.until(`/nie |uszkodz/i.test(document.getElementById("toastContainer").textContent)`); await x.idle();
      if (where === "w tle") { await x.js(`dwbOpenDocs.switchTo(dwbOpenDocs.list().find((d) => d.name === "umowa.docx").id)`); await x.idle(); }
      const s = await x.state(), text = await x.view(), undo = await x.js(`dwbUndo.canUndo()`), size = await x.js(onDiskSize); await x.js(`dwbDrafts.saveImmediately()`); await x.saved(); await x.kill(); await x.again(); const back = await x.view();
      return [s.name === "umowa.docx" && s.dirty && text.includes("Moje") && undo && back.includes("Moje"), { s, text: text.slice(0, 60), undo, size, back: back.slice(0, 60) }];
    }, { init: disk });
  }

  test("plik otwierany z zewnątrz ma pierwszeństwo przed wznowieniem", async ({ start, open, kill, again, state }) => {
    await start(); await open("umowa.docx", sample("sample.docx")); await kill(); await again("?sample=headings-sample");
    const s = await state(); return [s.name === "headings-sample.docx", s];
  });
  test("niezapisana praca z innej karty: wraca dokument z wierzchu, a o reszcie mówi dymek", async ({ js, start, open, type, kill, again, state }) => {
    await start(); await open("jeden.docx", sample("sample.docx")); await type("Odlozone "); await open("dwa.docx", sample("headings-sample.docx"));
    await kill(); await again(); const s = await state(), toast = await js(`document.getElementById("toastContainer").textContent`);
    await js(`requestCloseDocument()`); await js(`new Promise((r) => setTimeout(r, 900))`);
    return [s.name === "dwa.docx" && /innych dokumentach \(1\)/.test(toast) && (await state()).cards === 1, { s, toast }];
  });

  // ── intro ──────────────────────────────────────────────────────────────────
  const watchIntro = () => {
    const w = /** @type {any} */ (window); w.__shown = 0;
    const look = () => { const s = document.getElementById("heroSplash"); if (s && getComputedStyle(s).display !== "none" && !s.classList.contains("hide")) w.__shown++; requestAnimationFrame(look); };
    requestAnimationFrame(look);
  };
  const film = (/** @type {string[]} */ urls) => urls.filter((u) => u.includes("mateusz-intro")).length;
  test("intro: gra raz, znika ze strony razem z filmem, a szybki powrót nie miga i nie pobiera filmu", async ({ js, until, start, kill, asked }) => {
    await start(); const first = [await js(`!!document.getElementById("introVideo")`), film(asked) > 0];
    await until(`!document.getElementById("introVideo") && !document.getElementById("heroSplash")`, 20000);
    const once = await js(`window.__shown`), busy = await js(`document.body.classList.contains("splashing")`); await kill(); asked.length = 0;
    await start(); await js(`new Promise((r) => setTimeout(r, 800))`);
    const again = await js(`({ shown: window.__shown, video: !!document.getElementById("introVideo") })`);
    return [first[0] && first[1] && once > 0 && !busy && again.shown === 0 && !again.video && film(asked) === 0, { first, once, busy, again, film: film(asked) }];
  }, { intro: true, init: watchIntro });
  test("intro: po 12 h i przy cofniętym zegarze gra znowu, minutę przed 12 h jeszcze nie", async ({ js, start, page }) => {
    /** @type {boolean[]} */ const got = [];
    for (const ago of [12 * H + 1000, -H, 12 * H - 60000]) {
      await start(); await page().close();
      const p = await page().context().newPage(); await p.goto(`${APP_URL}manifest.json`); await p.evaluate((a) => localStorage.setItem("dwb-intro-at", String(Date.now() - a)), ago); await p.close();
      await start(); got.push(!(await js(`document.documentElement.classList.contains("no-intro")`))); await page().close();
    }
    return [got.join() === "true,true,false", got];
  }, { intro: true });
  test("intro: zablokowany localStorage, ale ta karta już je pokazała: nie gra i nie pobiera filmu", async ({ js, start, asked }) => {
    await start(); const skip = await js(`document.documentElement.classList.contains("no-intro")`);
    return [skip && film(asked) === 0, { skip, film: film(asked) }];
  }, { intro: true, init: () => {
    sessionStorage.setItem("introPlayed", "true");
    const get = Storage.prototype.getItem; Storage.prototype.getItem = function (/** @type {string} */ k) { if (this === localStorage) throw new DOMException("zablokowane", "SecurityError"); return get.call(this, k); };
  } });
  test("bez pamięci przeglądarki: intro gra i znika, plik się otwiera, bez błędów", async ({ js, until, start, open, state }) => {
    await start(); const plays = await js(`!!document.getElementById("introVideo")`);
    await until(`!document.getElementById("heroSplash")`, 20000);
    await js(`Storage.prototype.setItem = function () { throw new DOMException("x", "QuotaExceededError"); }`);
    await open("umowa.docx", sample("sample.docx")); await js(`dwbSession.snapshot()`);
    return [plays && (await js(`currentFileName`)) === "umowa.docx", ""];
  }, { intro: true, init: () => {
    for (const m of /** @type {const} */ (["getItem", "setItem", "removeItem"])) { const o = Storage.prototype[m]; /** @type {any} */ (Storage.prototype)[m] = function (/** @type {any[]} */ ...a) { if (this === localStorage && String(a[0]).startsWith("dwb-")) throw new DOMException("zablokowane", "SecurityError"); return /** @type {any} */ (o).apply(this, a); }; }
    Object.defineProperty(window, "indexedDB", { value: undefined });
  } });

  // ── pamięć ─────────────────────────────────────────────────────────────────
  const inked = `(n) => { const c = document.querySelector('.pdfv-page[data-page="' + n + '"] canvas'); if (!c?.width) return false; const d = c.getContext("2d").getImageData(0, 0, c.width, c.height).data; for (let i = 0; i < d.length; i += 4) if (d[i] < 100) return true; return false; }`;
  const drawn = `[...document.querySelectorAll(".pdfv-canvas")].filter((c) => c.style.width && c.width > 0 && c.width !== 300).map((c) => +c.closest(".pdfv-page").dataset.page)`;
  test("PDF: obejrzane strony oddają pamięć, a po przewinięciu z powrotem są narysowane; zaznaczenie zostaje", async ({ js, until, start, open }) => {
    await start(); await open("skan.pdf", pdf({ pages: 40 })); await until(`(${inked})(1)`);
    await until(`!!document.querySelector('.pdfv-page[data-page="1"] .textLayer span')`);
    await js(`getSelection().selectAllChildren(document.querySelector('.pdfv-page[data-page="1"] .textLayer'))`);
    let most = 0;
    for (let y = 0; y < 20000; y += 900) { await js(`docViewportEl.scrollTop = ${y}`); await js(`new Promise((r) => setTimeout(r, 90))`); most = Math.max(most, (await js(drawn)).length); }
    const far = await js(`document.querySelector('.pdfv-page[data-page="1"] canvas').width`);
    await js(`docViewportEl.scrollTop = 0`); await until(`(${inked})(1)`);
    const sel = await js(`getSelection().toString()`);
    return [far === 0 && most > 1 && most < 22 && /Strona 1/.test(sel), { far, most, sel }];
  });
  test("PDF w tle: zostaje tylko widoczne, a po powrocie strony obok są narysowane", async ({ js, until, start, open, seen }) => {
    await start(); await open("skan.pdf", pdf({ pages: 20 })); await js(`docViewportEl.scrollTop = 4000`);
    await until(`dwbPdfViewer.getCurrentPage() > 1`); const cur = await js(`dwbPdfViewer.getCurrentPage()`);
    await until(`(${inked})(${cur}) && (${inked})(${cur} - 1) && (${inked})(${cur} + 1)`); // sąsiednie też już są
    const before = await js(drawn); await seen("hidden"); const inBack = await js(drawn), keeps = await js(`(${inked})(${cur})`);
    await seen("visible"); await until(`(${drawn}).length >= ${before.filter((/** @type {number} */ n) => Math.abs(n - cur) <= 1).length} && (${inked})(${cur})`);
    return [keeps && inBack.length < before.length && inBack.length <= 3, { cur, before, inBack }];
  });
  test("PDF: „w tło” zgłoszone przez okno drukowania nie zabiera stron, a zoom trafia do migawki", async ({ js, until, start, open, seen }) => {
    await start(); await open("skan.pdf", pdf({ pages: 3 })); await until(`(${inked})(1) && (${inked})(2)`);
    await js(`dwbPdfViewer.setZoom(0.7)`); await until(`JSON.parse(localStorage.getItem("dwb-session-v1") || "{}").zoom === 0.7`); await until(`(${drawn}).length === 3`); // po zmianie zoomu strony rysują się od nowa, po kolei
    const before = await js(drawn); await js(`window.print = () => { window.__printing = true; }`); await js(`dwbPdfViewer.print()`); await until(`window.__printing`);
    await seen("hidden"); const during = await js(drawn); await js(`window.dispatchEvent(new Event("afterprint"))`);
    return [before.length === 3 && during.length === before.length, { before, during }];
  });
  test("słownik w tle: bezczynny znika i wstaje przy następnym użyciu, pracujący zostaje", async ({ js, start, seen }) => {
    await start();
    await js(`ensureLazyFeature("grammar")`);
    await js(`(() => { window.__killed = 0; const t = Worker.prototype.terminate; Worker.prototype.terminate = function () { window.__killed++; return t.call(this); }; window.__idle = () => document.dispatchEvent(new CustomEvent("dwb:release-idle")); })()`);
    const first = js(`dwbSpell.scan(["Dobry dokumętt tekst"]).then((r) => r.map((x) => x.word))`);
    await js(`__idle()`); const during = await js(`window.__killed`), a = await first;
    await js(`__idle()`); const after = await js(`window.__killed`);
    const b = await js(`dwbSpell.scan(["Dobry dokumętt tekst"]).then((r) => r.map((x) => x.word))`);
    await seen("hidden"); const byPhone = await js(`window.__killed`);
    return [during === 0 && after === 1 && a.join() === "dokumętt" && b.join() === a.join() && byPhone === (device === "telefon" ? 2 : 1), { during, after, a, b, byPhone }];
  });
  // model waży gigabajty, więc Worker jest atrapą: sprawdzamy, kiedy apka go zamyka, budzi i co mu wysyła
  test("asystent AI i wyszukiwanie: w trakcie pracy zostają, bezczynne znikają, a następne pytanie samo je budzi", async ({ js, start, open, page }) => {
    await start(); await open("umowa.docx", sample("headings-sample.docx"));
    await js(`(() => {
      window.__log = []; window.__later = [];
      window.Worker = class extends EventTarget {
        constructor(url, o) { super(); this.n = o.name; __log.push(this.n + " start"); }
        terminate() { this.dead = true; __log.push(this.n + " koniec"); }
        say(data) { if (!this.dead) this.dispatchEvent(new MessageEvent("message", { data })); }
        postMessage(m) {
          if (m.type === "cache-status") return;
          __log.push(this.n + " " + m.type);
          const vec = () => new Float32Array(256).fill(0.1).buffer;
          const out = { load: () => ({ type: "ready" }), generate: () => ({ type: "done", id: m.id, text: "odpowiedź" }), warmup: () => ({ type: "ready" }),
            "embed-documents": () => ({ type: "document-vectors", requestId: m.requestId, vectors: m.passages.map(vec) }), "embed-query": () => ({ type: "query-vector", requestId: m.requestId, vector: vec() }) }[m.type];
          if (out) __later.push(() => this.say(out()));
        }
      };
      Object.defineProperty(navigator, "gpu", { configurable: true, value: { requestAdapter: async () => ({ features: new Set() }) } });
      window.__go = async () => { for (let i = 0; i < 60; i++) { __later.splice(0).forEach((f) => f()); await new Promise((r) => setTimeout(r, 10)); } };
      window.__idle = () => document.dispatchEvent(new CustomEvent("dwb:release-idle"));
      window.__ends = (n) => __log.filter((x) => x === n + " koniec").length;
    })()`);
    await js(`(async () => { LocalAI.openSettings(); await __go(); })()`); await page().click(".lai-dialog .lai-actions button");
    await js(`__idle()`); const aiLoading = await js(`__ends("local-ai")`); await js(`__go()`); await js(`document.querySelector(".lai-dialog").close()`);
    const ai = await js(`(async () => {
      const ask = async () => { const p = LocalAI.generate({ user: "x" }); __idle(); const during = __ends("local-ai"); await __go(); return [await p, during]; };
      const a = await ask(); __log.length = 0; __idle(); const slept = __ends("local-ai"), ready = LocalAI.isReady();
      const both = Promise.all([LocalAI.generate({ user: "y" }), LocalAI.generate({ user: "z" })]), name = LocalAI.readyName(); await __go();
      return { a, slept, ready, name, both: await both, log: __log.join() };
    })()`);
    const aiOk = aiLoading === 0 && ai.a.join() === "odpowiedź,0" && ai.slept === 1 && ai.ready && !!ai.name && ai.both.join() === "odpowiedź,odpowiedź" && ai.log === "local-ai koniec,local-ai start,local-ai load,local-ai generate,local-ai generate";
    await js(`(async () => { semanticGpuAdapter = true; semanticEnableBtn.disabled = false; semanticEnableBtn.click(); __idle(); await __go(); })()`);
    const loading = await js(`__ends("dwb-semantic-search")`);
    const one = await js(`(async () => { const p = semanticRetrieve("umowa"); __idle(); await __go(); return (await p)?.length; })()`), busy = await js(`__ends("dwb-semantic-search")`);
    await js(`__idle()`); const gone = await js(`__ends("dwb-semantic-search")`); await js(`__log.length = 0`);
    const two = await js(`(async () => { const p = semanticRetrieve("najem"); await __go(); return (await p)?.length; })()`), log = await js(`__log.join()`);
    return [aiOk && loading === 0 && busy === 0 && gone === 1 && one > 0 && two === one && log === "dwb-semantic-search start,dwb-semantic-search warmup,dwb-semantic-search embed-query", { loading, busy, gone, one, two, log, aiLoading, ai }];
  });
  test("asystent AI: kasowanie modelu dożywa odpowiedzi, „Zatrzymaj” działa też podczas budzenia, a praca modelu Chrome chroni worker", async ({ js, start }) => {
    await start();
    const got = await js(`(async () => {
      const made = [], last = () => made[made.length - 1], tick = () => new Promise((r) => setTimeout(r, 20)), out = {};
      window.Worker = class extends EventTarget { constructor() { super(); this.got = []; made.push(this); } terminate() { this.dead = true; } postMessage(m) { this.got.push(m.type); } say(data) { if (!this.dead) this.dispatchEvent(new MessageEvent("message", { data })); } };
      Object.defineProperty(navigator, "gpu", { configurable: true, value: { requestAdapter: async () => ({ features: new Set() }) } });
      const idle = () => document.dispatchEvent(new CustomEvent("dwb:release-idle")), button = (i) => document.querySelectorAll(".lai-dialog .lai-actions button")[i];
      await LocalAI.openSettings(); button(0).click(); await tick(); last().say({ type: "ready" }); await tick();
      idle(); out.slept = last().dead;
      const stop = new AbortController(), one = LocalAI.generate({ user: "a", signal: stop.signal }).catch((e) => e.name), two = LocalAI.generate({ user: "b" });
      await tick(); stop.abort(); out.stopped = await Promise.race([one, tick().then(() => "wisi")]); idle(); out.wakes = !last().dead;
      last().say({ type: "ready" }); await tick(); last().say({ type: "done", id: 1, text: "dalej" }); out.other = await two;
      await LocalAI.openSettings(); button(2).click(); idle(); out.deleting = !last().dead && last().got.includes("delete-cache"); last().say({ type: "deleted" }); out.deleted = last().dead;
      return out;
    })()`);
    // osobno: wbudowany model Chrome (nie wpisuje się do pending), a worker stoi, bo okno ustawień pytało o pobrane modele
    await start();
    const chrome = await js(`(async () => {
      const made = [], tick = () => new Promise((r) => setTimeout(r, 20)); let go; const gate = new Promise((r) => { go = r; });
      window.Worker = class extends EventTarget { constructor() { super(); made.push(this); } terminate() { this.dead = true; } postMessage() {} };
      Object.defineProperty(navigator, "gpu", { configurable: true, value: { requestAdapter: async () => ({ features: new Set() }) } });
      window.LanguageModel = { availability: async () => "available", create: async () => ({ destroy() {}, async *promptStreaming() { await gate; yield '{"a":1}'; } }) };
      await LocalAI.openSettings(); document.querySelector(".lai-dialog .lai-actions button").click(); await tick();
      const idle = () => document.dispatchEvent(new CustomEvent("dwb:release-idle")), job = LocalAI.json({ user: "x" });
      idle(); const during = !!made[0] && !made[0].dead; go(); const value = (await job).value?.a; idle(); return { during, value, after: made[0]?.dead };
    })()`);
    return [got.slept && got.stopped === "AbortError" && got.wakes && got.other === "dalej" && got.deleting && got.deleted && chrome.during && chrome.value === 1 && chrome.after, { got, chrome }];
  });
  test("wyszukiwanie znaczeniowe: błąd budzenia od razu oddaje pytanie, praca w toku nie ginie, a przyciski panelu działają", async ({ js, start, open }) => {
    await start(); await open("umowa.docx", sample("headings-sample.docx"));
    const got = await js(`(async () => {
      const made = []; const last = () => made[made.length - 1];
      window.Worker = class extends EventTarget {
        constructor() { super(); this.got = []; made.push(this); }
        terminate() { this.dead = true; }
        postMessage(m) { this.got.push(m); }
        say(data) { if (!this.dead) this.dispatchEvent(new MessageEvent("message", { data })); }
      };
      Object.defineProperty(navigator, "gpu", { configurable: true, value: { requestAdapter: async () => ({}) } }); semanticGpuAdapter = true;
      const idle = () => document.dispatchEvent(new CustomEvent("dwb:release-idle"));
      const quick = (p) => Promise.race([p, new Promise((r) => setTimeout(() => r("wisi"), 500))]);
      const out = {};
      refreshSemanticCacheStatus(); idle(); out.cacheKept = !last().dead; last().say({ type: "cache-status", variant: semanticVariant, cached: true }); out.canStart = !semanticEnableBtn.disabled;
      const wake = () => { semanticEnableBtn.disabled = false; semanticEnableBtn.click(); last().say({ type: "ready" }); };
      wake(); idle(); out.slept = last().dead;
      let p = semanticRetrieve("umowa"); last().say({ type: "error", message: "gpu lost" }); out.error = await quick(p);
      wake(); p = semanticRetrieve("umowa"); last().dispatchEvent(new Event("error")); out.crash = await quick(p); out.crashed = last().dead && !semanticWorker;
      wake(); idle(); semanticEmbed({ type: "embed-query", requestId: 901, query: "a" }); semanticEmbed({ type: "embed-query", requestId: 902, query: "b" }); last().say({ type: "ready" });
      last().say({ type: "query-vector", requestId: 901, vector: new Float32Array(256).buffer }); idle(); out.busy = !last().dead;
      last().say({ type: "query-vector", requestId: 902, vector: new Float32Array(256).buffer }); idle(); out.free = last().dead;
      out.canRelease = !semanticReleaseBtn.disabled; semanticReleaseBtn.click(); out.off = !semanticReady && !semanticEnableBtn.disabled && semanticReleaseBtn.disabled;
      return out;
    })()`);
    return [got.cacheKept && got.canStart && got.slept && got.error === null && got.crash === null && got.crashed && got.busy && got.free && got.canRelease && got.off, got];
  });
  await Promise.all(Array.from({ length: Number(process.env.NARAZ) || 2 }, async () => { for (let c = cases.shift(); c; c = cases.shift()) await c(); }));
  await browser.close();
}));
console.log(failed ? `wznowienie: PADŁO ${failed}` : "wznowienie: OK");
rmSync(dir, { recursive: true });
process.exit(failed ? 1 : 0);
