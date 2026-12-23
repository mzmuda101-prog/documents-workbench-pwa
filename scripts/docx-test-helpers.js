// Shared Playwright helpers for documents-workbench test scripts.

const pw = require("playwright");
require("./evaluate-reply.cjs");
const path = require("path");
const fs = require("fs");

const APP_URL = process.env.APP_URL || "http://127.0.0.1:7823/";
const FIXTURES_ROOT = path.resolve(__dirname, "../../test-fixtures");
const DOCX_FIXTURE = path.join(FIXTURES_ROOT, "sample-docx-file-for-testing.docx");
const BUILTIN_SAMPLE = path.resolve(__dirname, "../docs/samples/sample.docx");

function fixtureExists(filePath) {
  return fs.existsSync(filePath);
}

// opts.engine: "webkit" (domyślnie Chromium); opts.context: dodatkowe ustawienia, np. { hasTouch: true, isMobile: true }
// „Execution context was destroyed, most likely because of a navigation” Playwright pisze też wtedy, gdy strona się NIE
// przeładowała, a przeglądarka posprzątała z pamięci obietnicę, której nic już nie skończy (czyli czynność apki utknęła; fałszywy alarm
// przy obietnicy już spełnionej usuwa evaluate-reply.cjs).
// Błąd ma mówić, który to przypadek i w którym kroku.
function explainLostPromise(page) {
  const evaluate = page.evaluate.bind(page);
  let loads = 0;
  page.on("framenavigated", (f) => { if (f === page.mainFrame()) loads++; });
  page.evaluate = (fn, arg) => {
    const before = loads;
    return evaluate(fn, arg).catch(async (e) => {
      if (!/Execution context was destroyed/.test(e.message)) throw e;
      await new Promise((r) => setTimeout(r, 1000)); // wiadomość o przeładowaniu przychodzi po błędzie
      e.message += ` (${loads > before ? `strona przeładowana: ${page.url()}` : "bez przeładowania: porzucona obietnica"}; krok: ${String(fn).slice(0, 200)})`;
      throw e;
    });
  };
}

async function createTestPage(viewport = { width: 1280, height: 900 }, opts = {}) {
  const browser = await pw[opts.engine || "chromium"].launch({ headless: true });
  const context = await browser.newContext({ serviceWorkers: "block", viewport, ...opts.context });
  await context.addInitScript(() => sessionStorage.setItem("introPlayed", "true"));
  const page = await context.newPage();
  explainLostPromise(page);
  const errors = [];
  page.on("pageerror", (e) => errors.push(e.message));
  page.on("console", (m) => { if (m.type() === "error") errors.push(m.text()); });
  return { browser, page, errors };
}

async function bootApp(page) {
  await page.goto(APP_URL, { waitUntil: "load" });
  await page.evaluate(() => document.getElementById("heroSplash")?.remove());
  await page.evaluate(async () => {
    if (typeof setSidebarOpen === "function") setSidebarOpen(false);
    if (typeof ensureLazyFeature === "function") await ensureLazyFeature("find-replace");
  });
}

async function waitDocReady(page, timeout = 60000) {
  await page.waitForFunction(
    () => document.getElementById("loadingOverlay")?.classList.contains("hidden")
      && !!document.querySelector(".docx-preview-host"),
    { timeout }
  );
  await page.waitForTimeout(400);
}

async function loadDocxFile(page, filePath, timeout = 60000) {
  if (!fixtureExists(filePath)) throw new Error(`Brak pliku: ${filePath}`);
  await page.locator("#fileInput").setInputFiles(filePath);
  await waitDocReady(page, timeout);
}

async function loadBuiltinSample(page) {
  // Testy potrzebują małego, stałego pliku (sample.docx); przycisk „Przykład” otwiera przewodnik.
  await page.evaluate(() => loadSampleDocument("sample"));
  await page.waitForSelector(".docx-preview-host p", { timeout: 15000 });
  await page.waitForTimeout(300);
}

function assertNoErrors(errors, label) {
  if (errors.length) throw new Error(`${label} — błędy konsoli:\n${errors.join("\n")}`);
}

module.exports = {
  APP_URL,
  FIXTURES_ROOT,
  DOCX_FIXTURE,
  BUILTIN_SAMPLE,
  fixtureExists,
  createTestPage,
  explainLostPromise,
  bootApp,
  waitDocReady,
  loadDocxFile,
  loadBuiltinSample,
  assertNoErrors,
};
