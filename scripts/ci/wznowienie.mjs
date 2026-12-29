// @ts-check
// Powrót z tła po ubiciu aplikacji: intro najwyżej raz na 12 h, ciche wznowienie dokumentu i zwalnianie pamięci
// (app/session-resume.js, theme-boot.js, pdf-viewer.js). Każdy przypadek to jedno „to nie może się stać”.
// Ubicie = zamknięcie karty bez pytania i nowa karta w tej samej przeglądarce (sessionStorage ginie, reszta zostaje).
// ONLY=słowo — tylko pasujące przypadki, ENGINE=webkit — jedna przeglądarka.
import { readFileSync } from "node:fs";
import pw from "playwright";
import { loadOfficeCrypt } from "../../lib/office-crypt/office-crypt.mjs";
import { DEVICES, engines, sample } from "../bez-strat-helpers.mjs";
import { pdf } from "../probny-pdf.mjs";

const APP_URL = process.env.APP_URL || "http://127.0.0.1:7823/";
const DOCX = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
const H = 3600 * 1000;
const crypt = await loadOfficeCrypt(readFileSync(new URL("../../lib/office-crypt/office-crypt.wasm", import.meta.url)));
let failed = 0;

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
    const open = async (/** @type {string} */ file, /** @type {Buffer} */ buffer, how = "") => {
      await page.setInputFiles("#fileInput", { name: file, mimeType: file.endsWith(".pdf") ? "application/pdf" : DOCX, buffer });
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
    const setMark = (/** @type {string} */ m) => aside((/** @type {string} */ m) => localStorage.setItem("dwb-session-v1", m), m);
    const state = () => js(`({ name: currentFileName, dirty: hasUnsavedChanges, read: readOnlyMode, cards: document.querySelectorAll("#draftRecovery .draft-card").length, dialog: !!document.querySelector("dialog[open]"), mark: localStorage.getItem("dwb-session-v1"), tried: localStorage.getItem("dwb-session-try-v1") })`);
    const type = async (/** @type {string} */ text) => { await js(`appFrame.setReadOnly(false)`); await until(`!inlineLocksPending && !!document.querySelector(".docx-edit-root .docx-editable-p")`); await js(`focusParagraphAtOffset(0, 0)`); await page.keyboard.type(text); };
    const view = () => js(`docCanvasEl.textContent`);
    let ok = false, /** @type {unknown} */ info = "";
    try { [ok, info] = await fn({ context, js, until, start, idle, open, seen, saved, kill, again, state, type, view, asked, setMark, page: () => page }); } catch (e) { info = String(e).slice(0, 700); }
    if (!ok || errors.length) failed++;
    console.log(`${ok && !errors.length ? "OK  " : "FAIL"} [${engine}, ${device}] ${name}${ok && !errors.length ? "" : ` ${JSON.stringify({ info, errors }).slice(0, 1200)}`}`);
    await context.close();
  };

  // ── wznowienie ─────────────────────────────────────────────────────────────
  test("czysty DOCX wraca sam: Edycja, zoom i miejsce, bez pytania i bez „niezapisane”", async ({ js, until, start, open, kill, again, state }) => {
    await start(); await open("umowa.docx", sample("przewodnik.docx"));
    await js(`appFrame.setReadOnly(false)`); await js(`commitDocZoom(1.2)`); await js(`new Promise((r) => setTimeout(r, 600))`);
    await js(`restoreDocScrollAnchor({ index: 25, frac: 0, gap: 0 })`);
    const before = await js(`captureDocScrollAnchor()`);
    await kill(); await again();
    await js(`new Promise((r) => setTimeout(r, 1300))`); // poprawki miejsca po dojechaniu układu
    const early = (await state()).tried; await until(`!localStorage.getItem("dwb-session-try-v1")`); // bezpiecznik stoi chwilę i znika po sukcesie
    const s = await state(), after = await js(`captureDocScrollAnchor()`), zoom = await js(`getDocZoom()`);
    return [early === "1" && s.name === "umowa.docx" && !s.dirty && !s.read && !s.dialog && !s.tried && Math.abs(after.index - before.index) <= 1 && before.index > 20 && Math.abs(zoom - 1.2) < 0.01, { s, before, after, zoom }];
  });
  test("PDF wraca sam na tej samej stronie i w tym samym powiększeniu", async ({ js, start, open, kill, again, state }) => {
    await start(); await open("skan.pdf", pdf({ pages: 12 }));
    await js(`dwbPdfViewer.setZoom(0.8)`); await js(`docViewportEl.scrollTop = 3000`); await js(`new Promise((r) => setTimeout(r, 300))`);
    const at = await js(`[docViewportEl.scrollTop, dwbPdfViewer.getCurrentPage(), dwbPdfViewer.getZoom()]`);
    await kill(); await again();
    const s = await state(), now = await js(`[docViewportEl.scrollTop, dwbPdfViewer.getCurrentPage(), dwbPdfViewer.getZoom()]`);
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

  // ── pętla restartów ────────────────────────────────────────────────────────
  test("aplikacja pada w trakcie wznawiania: druga próba już się nie odbywa", async ({ context, js, start, open, kill, again, page, until, state }) => {
    await start(); await open("umowa.docx", sample("sample.docx")); await kill();
    // otwieranie utyka na dobre od chwili, gdy staje bezpiecznik (wcześniej open-docs.js podmieniłby atrapę); tylko za pierwszym razem
    await context.addInitScript(() => {
      const set = Storage.prototype.setItem;
      Storage.prototype.setItem = function (/** @type {string} */ k, /** @type {string} */ v) {
        if (k === "dwb-session-try-v1" && !localStorage.getItem("test-utknelo")) {
          set.call(this, "test-utknelo", "1");
          /** @type {any} */ (window).ingestFile = () => new Promise(() => {});
        }
        return set.call(this, k, v);
      };
    });
    await start();
    await until(`!!localStorage.getItem("dwb-session-try-v1")`);
    await js(`new Promise((r) => setTimeout(r, 1500))`); const stuck = await state(); // naprawdę utknęło: pliku brak, bezpiecznik stoi
    await page().close({ runBeforeUnload: false });
    await again(); const s = await state();
    return [!stuck.name && stuck.tried === "1" && !s.name && !s.mark && !s.tried, { stuck, s }];
  });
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
    const big = pdf({ pages: 2 });
    await start(); await open("duzy.pdf", Buffer.concat([big, Buffer.alloc(26 * 1024 * 1024, 10)])); await js(`dwbSession.snapshot()`); await saved();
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
  test("po 12 h zostaje ekran startowy, tuż przed 12 h dokument wraca", async ({ start, open, kill, again, state, page }) => {
    await start(); await open("umowa.docx", sample("sample.docx")); await kill();
    const p = await page().context().newPage(); await p.goto(`${APP_URL}manifest.json`);
    const shift = (/** @type {number} */ ms) => p.evaluate((ms) => { const m = JSON.parse(localStorage.getItem("dwb-session-v1") || "{}"); m.at = Date.now() - ms; localStorage.setItem("dwb-session-v1", JSON.stringify(m)); }, ms);
    await shift(12 * H - 60000); await again(); const near = await state(); await kill();
    await shift(12 * H + 1000); await again(); const late = await state();
    return [near.name === "umowa.docx" && !late.name, { near, late }];
  });
  test("drugie okno nie przejmuje dokumentu, gdy pierwsze dalej działa", async ({ js, start, open, seen, saved, again, state }) => {
    await start(); await open("umowa.docx", sample("sample.docx")); await seen("hidden"); await saved(); await js(`dwbSession.snapshot()`);
    await again(); const s = await state();
    return [!s.name && !!s.mark, s];
  });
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
    const cur = await js(`new Promise((r) => setTimeout(() => r(dwbPdfViewer.getCurrentPage()), 700))`); await until(`(${inked})(${cur})`);
    const before = await js(drawn); await seen("hidden"); const inBack = await js(drawn), keeps = await js(`(${inked})(${cur})`);
    await seen("visible"); await until(`(${drawn}).length >= ${before.filter((/** @type {number} */ n) => Math.abs(n - cur) <= 1).length} && (${inked})(${cur})`);
    return [keeps && inBack.length < before.length && inBack.length <= 3, { cur, before, inBack }];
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
      const both = Promise.all([LocalAI.generate({ user: "y" }), LocalAI.generate({ user: "z" })]); await __go();
      return { a, slept, ready, both: await both, log: __log.join() };
    })()`);
    const aiOk = aiLoading === 0 && ai.a.join() === "odpowiedź,0" && ai.slept === 1 && ai.ready && ai.both.join() === "odpowiedź,odpowiedź" && ai.log === "local-ai koniec,local-ai start,local-ai load,local-ai generate,local-ai generate";
    await js(`(async () => { semanticGpuAdapter = true; semanticEnableBtn.disabled = false; semanticEnableBtn.click(); __idle(); await __go(); })()`);
    const loading = await js(`__ends("dwb-semantic-search")`);
    const one = await js(`(async () => { const p = semanticRetrieve("umowa"); __idle(); await __go(); return (await p)?.length; })()`), busy = await js(`__ends("dwb-semantic-search")`);
    await js(`__idle()`); const gone = await js(`__ends("dwb-semantic-search")`); await js(`__log.length = 0`);
    const two = await js(`(async () => { const p = semanticRetrieve("najem"); await __go(); return (await p)?.length; })()`), log = await js(`__log.join()`);
    return [aiOk && loading === 0 && busy === 0 && gone === 1 && one > 0 && two === one && log === "dwb-semantic-search start,dwb-semantic-search warmup,dwb-semantic-search embed-query", { loading, busy, gone, one, two, log, aiLoading, ai }];
  });
  await Promise.all([0, 1].map(async () => { for (let c = cases.shift(); c; c = cases.shift()) await c(); }));
  await browser.close();
}));
console.log(failed ? `wznowienie: PADŁO ${failed}` : "wznowienie: OK");
process.exit(failed ? 1 : 0);
