// pwa-offline-playwright.js — zachowanie service workera (sw.js) na PRAWDZIWYM SW.
// Przeniesione z Sheet Workbench (2026-09-28) + krok aktualizacji apki.
//
// Własny serwer z logiem żądań i trybem „zawieszonej sieci", adres pwa.localhost (nie
// localhost — tam SW celowo zostawia stale-while-revalidate dla wygody developmentu).
//
// Co musi być prawdą:
//   1. drugie otwarcie NIE pyta serwera o pliki z ?v= (są niezmienne, idą z cache),
//   2. „jest kreska, a nic nie przechodzi" (serwer nie odpowiada na nawigację):
//      apka startuje z cache po ~3 s, a nie wisi na białym ekranie,
//   3. pełny offline: apka startuje i otwiera przykładowy .docx (biblioteki z cache),
//      a plik z hasłem, otwarty pierwszy raz dopiero bez sieci, otwiera się i zapisuje z hasłem,
//   4. nowa wersja sw.js → przycisk „Aktualizuj” → klik → strona wstaje pod NOWYM workerem,
//   5. nowa wersja NIE wchodzi sama: przed klikiem przeładowanie dalej daje starą stronę (bez
//      „po części”), po kliku nowa strona, „Aktualizuj” nie wraca, a okno „Co nowego” zostaje
//      i da się je otworzyć z menu,
//   6. aktualizacja zostawia pobrane modele (wyszukiwanie i asystent AI), kasuje stary cache apki i nieznane cache,
//      a „Usuń pobrany model” dalej kasuje cały cache asystenta.

const { chromium } = require("playwright");
const http = require("http");
const fs = require("fs");
const path = require("path");

const REPO = path.join(__dirname, "..");
const ROOT = path.join(REPO, process.env.APP_DIR || ""); // APP_DIR=dist: to, co trafia na produkcję
const PORT = 4191;
const HOST = "pwa.localhost"; // *.localhost = bezpieczny kontekst (SW działa), ale nie „localhost" z sw.js
const ORIGIN = `http://${HOST}:${PORT}`;
// nazwa prosto z aplikacji: zmiana w local-ai.js bez zmiany w sw.js ma tu paść
const LOCAL_AI_CACHE = fs.readFileSync(path.join(REPO, "app/local-ai.js"), "utf8").match(/CACHE_KEY = "([^"]+)"/)[1];
const MODEL_CACHES = ["transformers-cache", "dwb-embeddinggemma-2-q8-v1", LOCAL_AI_CACHE];
const STALE_CACHES = ["docs-wb-shell-v0.00.01", "docs-wb-heavy-v0.00.01", "docs-wb-runtime-v0.00.01", "nieznany-cache", `${LOCAL_AI_CACHE}-kopia`];
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

const TYPES = { ".html": "text/html; charset=utf-8", ".js": "text/javascript", ".mjs": "text/javascript", ".wasm": "application/wasm", ".css": "text/css", ".json": "application/json", ".png": "image/png", ".webp": "image/webp", ".woff2": "font/woff2", ".mp4": "video/mp4", ".svg": "image/svg+xml", ".docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document" };
let log = [];
let hangNavigations = false;
let swOverride = null; // podmieniona treść sw.js (symulacja nowego wydania)
let indexOverride = null; // podmieniona strona startowa (nowe wydanie)
const hung = [];
const server = http.createServer((req, res) => {
  const url = new URL(req.url, ORIGIN);
  log.push(url.pathname + url.search);
  const isNav = url.pathname === "/" || url.pathname.endsWith(".html");
  if (hangNavigations && isNav) { hung.push(res); return; } // nigdy nie odpowiada
  if (url.pathname === "/sw.js" && swOverride) {
    res.writeHead(200, { "Content-Type": "text/javascript", "Cache-Control": "no-store" });
    res.end(swOverride);
    return;
  }
  if ((url.pathname === "/" || url.pathname === "/index.html") && indexOverride) {
    res.writeHead(200, { "Content-Type": TYPES[".html"], "Cache-Control": "no-store" });
    res.end(indexOverride);
    return;
  }
  let file = path.join(ROOT, decodeURIComponent(url.pathname));
  if (url.pathname === "/") file = path.join(ROOT, "index.html");
  if (!file.startsWith(ROOT) || !fs.existsSync(file) || fs.statSync(file).isDirectory()) { res.writeHead(404); res.end(); return; }
  res.writeHead(200, { "Content-Type": TYPES[path.extname(file)] || "application/octet-stream", "Cache-Control": "no-store" });
  fs.createReadStream(file).pipe(res);
});

async function run() {
  await new Promise((r) => server.listen(PORT, "127.0.0.1", r));
  const browser = await chromium.launch({
    headless: true,
    args: [`--host-resolver-rules=MAP ${HOST} 127.0.0.1`],
  });
  const context = await browser.newContext({ viewport: { width: 1100, height: 800 } });
  await context.addInitScript(() => {
    sessionStorage.setItem("introPlayed", "true");
    // okno asystenta pokazuje pobrane modele tylko przy karcie graficznej, a przeglądarka testowa jej nie ma
    Object.defineProperty(navigator, "gpu", { configurable: true, value: { requestAdapter: async () => ({ features: new Set(["shader-f16"]), limits: {}, info: {} }) } });
  });
  const page = await context.newPage();
  const errors = [];
  page.on("pageerror", (e) => errors.push("pageerror: " + e.message));

  const results = [];
  const check = (name, ok, detail) => results.push({ name, ok: !!ok, detail });
  const docRendered = () => page.evaluate(() => !!document.querySelector(".docx-preview-host p"));

  // Pierwsze wejście: instalacja SW + precache powłoki.
  await page.goto(ORIGIN + "/", { waitUntil: "load" });
  await page.evaluate(() => navigator.serviceWorker.ready);
  await page.reload({ waitUntil: "load" }); // teraz strona jest kontrolowana
  check("SW kontroluje stronę", await page.evaluate(() => !!navigator.serviceWorker.controller));
  // docx-preview/jszip + sample.docx trafiają do cache przy pierwszym użyciu
  await page.evaluate(() => loadSampleDocument());
  await page.waitForFunction(() => !!document.querySelector(".docx-preview-host p"), null, { timeout: 15000 });
  await sleep(1000);

  // 1) Drugie otwarcie: zero zapytań o pliki z ?v= (poza samym sw.js — to sprawdzanie aktualizacji)
  log = [];
  await page.reload({ waitUntil: "load" });
  await sleep(1500);
  const versioned = log.filter((u) => /[?&]v=/.test(u) && !u.startsWith("/sw.js"));
  check("ponowne otwarcie nie pyta sieci o pliki z ?v=", versioned.length === 0, versioned.slice(0, 5).join(", ") || `zapytań łącznie: ${log.length}`);

  // 2) Zawieszona sieć przy nawigacji → start z cache po limicie
  hangNavigations = true;
  const t0 = Date.now();
  await page.reload({ waitUntil: "load", timeout: 15000 });
  const waited = Date.now() - t0;
  const booted = await page.evaluate(() => !!document.getElementById("fileInput") && typeof ingestFile === "function");
  check("zawieszona sieć: start z cache w < 6 s", booted && waited < 6000, `${waited} ms`);
  hangNavigations = false;
  hung.splice(0).forEach((res) => { try { res.destroy(); } catch (_) {} });

  // 3) Pełny offline: start + otwarcie przykładowego dokumentu
  await context.setOffline(true);
  await page.reload({ waitUntil: "load" });
  check("offline: apka startuje", await page.evaluate(() => !!document.getElementById("fileInput")));
  await page.evaluate(() => document.getElementById("heroSplash")?.remove());
  await page.evaluate(() => loadSampleDocument());
  await page.waitForFunction(() => !!document.querySelector(".docx-preview-host p"), null, { timeout: 15000 }).catch(() => {});
  check("offline: przykładowy .docx się otwiera", await docRendered());
  const locked = [...fs.readFileSync(path.join(REPO, "rust/office-crypt/fixtures/example_password.docx"))];
  const protectedDoc = await page.evaluate(async (bytes) => {
    window.__dwbAutoDialog = () => "Password1234_";
    const opened = await ingestFile(new File([new Uint8Array(bytes)], "z hasłem.docx"));
    const sealed = opened && await dwbPass.seal(originalFileBytes, dwbPass.lock());
    window.__dwbAutoDialog = "accept";
    return { opened, name: currentFileName, sealed: !!sealed && notDocxReason(sealed) === "docxPassword" };
  }, locked).catch((e) => String(e));
  check("offline: plik z hasłem otwiera się i szyfruje pierwszy raz bez sieci", protectedDoc.opened && protectedDoc.sealed, JSON.stringify(protectedDoc));
  await context.setOffline(false);

  // 4) Nowe wydanie: inna treść sw.js pod tym samym adresem → przycisk → klik → nowy worker
  // Cache wag modelu nie jest cache'em powłoki i ma przetrwać aktualizację PWA.
  await page.evaluate(async ({ names, aiCache }) => {
    await Promise.all(names.map(async (cacheName) => {
      const cache = await caches.open(cacheName);
      await cache.put("./__model-cache-test", new Response("kept"));
    }));
    // asystent pobrany w całości: te same pliki, których szuka okno „Asystent AI”
    const ai = await caches.open(aiCache);
    for (const m of Object.values(window.LocalAI.MODELS)) for (const f of Object.values(m.files).flat()) await ai.put(`https://huggingface.co/${m.id}/resolve/main/onnx/${f}`, new Response(`wagi ${f}`));
  }, { names: [...MODEL_CACHES, ...STALE_CACHES], aiCache: LOCAL_AI_CACHE });
  const aiContent = () => page.evaluate(async (name) => {
    if (!(await caches.has(name))) return null;
    const cache = await caches.open(name);
    return Promise.all((await cache.keys()).map(async (r) => `${r.url} = ${await (await cache.match(r)).text()}`));
  }, LOCAL_AI_CACHE);
  const aiBefore = await aiContent();
  const oldAppCaches = await page.evaluate(async () => (await caches.keys()).filter((k) => /^docs-wb-(shell|heavy|runtime)-/.test(k)));
  const swSrc = fs.readFileSync(path.join(ROOT, "sw.js"), "utf8");
  swOverride = swSrc.replace(/CACHE_VERSION\s*=\s*"[^"]+"/, 'CACHE_VERSION = "29991231-99"');
  indexOverride = fs.readFileSync(path.join(ROOT, "index.html"), "utf8").replace("<head>", '<head><meta name="dwb-test-release" content="new">');
  const isNewPage = () => page.evaluate(() => !!document.querySelector('meta[name="dwb-test-release"]'));
  await page.reload({ waitUntil: "load" });
  check("przed „Aktualizuj”: start na starej stronie (nic nie wchodzi samo)", !(await isNewPage()));
  await page.evaluate(() => navigator.serviceWorker.getRegistration().then((r) => r && r.update()));
  const waitBtn = () => page.waitForFunction(() => !document.getElementById("appUpdateBtn")?.classList.contains("hidden"), null, { timeout: 10000 }).then(() => true).catch(() => false);
  let btnShown = await waitBtn();
  check("nowa wersja: przycisk „Aktualizuj” widoczny", btnShown);
  // nowy worker już czeka — kolejne otwarcie dalej na starej stronie, z przyciskiem
  await page.reload({ waitUntil: "load" });
  btnShown = await waitBtn();
  check("przeładowanie bez kliku: dalej stara strona i „Aktualizuj”", btnShown && !(await isNewPage()));
  if (btnShown) {
    // Panel zostaje OTWARTY (od 1024 px stoi obok dokumentu) — przycisk w nagłówku
    // musi być klikalny bez zamykania czegokolwiek (dawniej zasłaniał go scrim).
    // ostatnio widziana wersja starsza niż bieżąca → po aktualizacji ma wyjść „Co nowego”
    await page.evaluate(() => { window.__beforeUpdate = true; localStorage.setItem("documents-workbench-seen-version", "v1.01.28"); });
    const nav = page.waitForNavigation({ waitUntil: "load", timeout: 10000 }).then(() => true).catch(() => false);
    await page.click("#appUpdateBtn");
    const reloaded = await nav;
    await sleep(500);
    const state = await page.evaluate(async (cacheNames) => ({
      fresh: !window.__beforeUpdate,
      controlled: !!navigator.serviceWorker.controller,
      newCache: (await caches.keys()).some((k) => k.includes("29991231-99")),
      modelCachesKept: (await Promise.all(cacheNames.map(async (cacheName) =>
        !!(await (await caches.open(cacheName)).match("./__model-cache-test"))
      ))).every(Boolean),
    }), MODEL_CACHES);
    check("klik „Aktualizuj”: przeładowanie pod nowym workerem", reloaded && state.fresh && state.controlled && state.newCache, JSON.stringify(state));
    check("aktualizacja PWA zachowuje pobrane warianty modelu", state.modelCachesKept, JSON.stringify(state));
    const aiAfter = await aiContent();
    check("aktualizacja PWA nie rusza ani jednego pliku asystenta AI", aiBefore.length > 3 && JSON.stringify(aiAfter) === JSON.stringify(aiBefore), JSON.stringify({ przed: aiBefore.length, po: aiAfter?.length }));
    const left = (await page.evaluate(() => caches.keys())).filter((k) => oldAppCaches.includes(k) || STALE_CACHES.includes(k));
    check("aktualizacja PWA kasuje stare cache apki i nieznane cache", oldAppCaches.length > 3 && !left.length, JSON.stringify({ oldAppCaches, left }));
    check("po kliku: nowa strona", await isNewPage());
    const dlg = () => page.evaluate(() => {
      const d = document.querySelector("dialog.app-dialog .whats-new");
      return d ? { title: d.closest("dialog").querySelector(".app-dialog-title")?.textContent, items: d.querySelectorAll("li").length } : null;
    });
    await page.waitForSelector("dialog.app-dialog .whats-new", { timeout: 5000 }).catch(() => {});
    const shown = await dlg();
    check("po aktualizacji: okno „Co nowego” z listą zmian", shown && shown.items > 0, JSON.stringify(shown));
    await sleep(2500);
    check("po aktualizacji: „Aktualizuj” nie wraca", await page.evaluate(async () =>
      document.getElementById("appUpdateBtn")?.classList.contains("hidden") && !(await navigator.serviceWorker.getRegistration())?.waiting));
    await page.click("dialog.app-dialog .app-dialog-btn.primary");
    await page.reload({ waitUntil: "load" });
    await sleep(1200);
    check("kolejne otwarcie: „Co nowego” nie wyskakuje drugi raz", !(await dlg()));
    // przy wstążce: Plik → Pomoc i skróty → Co nowego (ten sam przycisk co w menu ⋯ na telefonie)
    await page.evaluate(() => document.querySelector('[data-bs-do="whatsNewMenuItem"]').click());
    const fromMenu = await page.waitForSelector("dialog.app-dialog .whats-new", { timeout: 3000 }).then(() => dlg()).catch(() => null);
    check("Pomoc → Co nowego: cała lista dalej dostępna", fromMenu && fromMenu.items >= 2, JSON.stringify(fromMenu));
  }
  swOverride = null;
  indexOverride = null;

  // 5) „Usuń pobrany model” w oknie asystenta kasuje cały cache modelu i tylko jego
  await page.reload({ waitUntil: "load" });
  await page.evaluate(() => window.LocalAI.openSettings());
  const removeBtn = page.locator(".lai-dialog .lai-actions button").nth(2);
  const offered = await page.waitForFunction(() => !(/** @type {HTMLButtonElement} */ (document.querySelectorAll(".lai-dialog .lai-actions button")[2]).disabled), null, { timeout: 10000 }).then(() => true).catch(() => false);
  check("okno asystenta po aktualizacji: model dalej pobrany", offered, await page.evaluate(() => document.querySelector(".lai-dialog")?.textContent));
  if (offered) {
    await removeBtn.click();
    await page.waitForFunction((name) => caches.has(name).then((has) => !has), LOCAL_AI_CACHE, { timeout: 10000 }).catch(() => {});
    await sleep(500);
    const after = await page.evaluate(async () => ({ keys: await caches.keys(), cached: window.LocalAI.status().cached }));
    check("„Usuń pobrany model”: cache asystenta znika w całości, reszta zostaje", !after.keys.includes(LOCAL_AI_CACHE) && MODEL_CACHES.every((k) => k === LOCAL_AI_CACHE || after.keys.includes(k)) && !Object.values(after.cached || {}).some(Boolean), JSON.stringify(after));
  }

  // 6) przerwane pobranie (2 z 3 plików) też przeżywa aktualizację, więc okno musi pozwolić je usunąć
  await page.evaluate(async (name) => {
    const cache = await caches.open(name);
    const m = window.LocalAI.MODELS["qwen3.5-2b"];
    for (const f of m.files.q4f16.slice(0, 2)) await cache.put(`https://huggingface.co/${m.id}/resolve/main/onnx/${f}`, new Response("część"));
  }, LOCAL_AI_CACHE);
  swOverride = swSrc.replace(/CACHE_VERSION\s*=\s*"[^"]+"/, 'CACHE_VERSION = "29991231-98"');
  await page.reload({ waitUntil: "load" });
  await page.evaluate(() => navigator.serviceWorker.getRegistration().then((r) => r && r.update()));
  await page.waitForFunction(() => caches.keys().then((k) => k.includes("docs-wb-shell-29991231-98")), null, { timeout: 10000 });
  await waitBtn();
  const nav2 = page.waitForNavigation({ waitUntil: "load", timeout: 10000 }).catch(() => {});
  await page.click("#appUpdateBtn");
  await nav2;
  await page.waitForFunction(() => caches.keys().then((k) => k.filter((x) => x.startsWith("docs-wb-shell-")).length === 1), null, { timeout: 10000 }).catch(() => {});
  const partKept = await aiContent();
  await page.evaluate(() => { document.querySelectorAll("dialog[open]").forEach((d) => /** @type {HTMLDialogElement} */ (d).close()); return window.LocalAI.openSettings(); });
  const partOffered = await page.waitForFunction(() => !(/** @type {HTMLButtonElement} */ (document.querySelectorAll(".lai-dialog .lai-actions button")[2]).disabled), null, { timeout: 10000 }).then(() => true).catch(() => false);
  const partState = await page.evaluate(() => window.LocalAI.status());
  check("przerwane pobranie po aktualizacji: „Usuń pobrany model” aktywny, model nie udaje pobranego", partKept?.length === 2 && partOffered && !Object.values(partState.cached).some(Boolean), JSON.stringify({ partKept, partOffered, cached: partState.cached }));
  if (partOffered) {
    await removeBtn.click();
    const gone = await page.waitForFunction((name) => caches.has(name).then((has) => !has), LOCAL_AI_CACHE, { timeout: 10000 }).then(() => true).catch(() => false);
    const off = await page.waitForFunction(() => /** @type {HTMLButtonElement} */ (document.querySelectorAll(".lai-dialog .lai-actions button")[2]).disabled, null, { timeout: 5000 }).then(() => true).catch(() => false);
    check("przerwane pobranie: po kliknięciu cały cache znika, przycisk gaśnie", gone && off, JSON.stringify({ gone, off }));
  }
  swOverride = null;

  check("brak błędów strony", errors.length === 0, errors.slice(0, 3).join(" | "));
  await browser.close();
  server.close();

  let failed = 0;
  for (const r of results) {
    console.log(`${r.ok ? "✅" : "❌"} ${r.name}${r.detail ? `  (${r.detail})` : ""}`);
    if (!r.ok) failed += 1;
  }
  if (failed) { console.error(`\n${failed} z ${results.length} nie przeszło`); process.exit(1); }
  console.log(`\n✅ PWA: ${results.length}/${results.length}`);
}

run().catch((e) => { console.error(e); server.close(); process.exit(1); });
