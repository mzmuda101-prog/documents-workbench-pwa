// Przyciski otwierające panel, „Plik” i okienka: stan otwarty/zamknięty i drugi klik = zamknij.
import { createRequire } from "node:module";
const require = createRequire(import.meta.url);
const path = require("path");
const { createTestPage, bootApp, loadDocxFile } = require("../docx-test-helpers");

const t = await createTestPage({ width: 1440, height: 900 });
const page = t.page;
await bootApp(page);
await loadDocxFile(page, path.resolve("docs/samples/sample.docx"));
await page.evaluate(() => appFrame.setReadOnly(false));
await page.waitForSelector(".docx-edit-root .docx-editable-p");
let failed = 0;
async function toggles(tab, sel, caret) {
  await page.click(`#rbTab-${tab}`);
  if (caret) await page.locator(".docx-editable-p").nth(1).dblclick();
  for (const want of ["true", "false"]) {
    await page.click(sel);
    const ok = await page.waitForFunction(([s, w]) => document.querySelector(s).getAttribute("aria-expanded") === w, [sel, want], { timeout: 5000 }).then(() => true, () => false);
    if (!ok) failed++;
    console.log(ok ? "PASS" : "FAIL", sel, "aria-expanded =", want);
  }
}
await toggles("insert", '[data-rb-act="panel:panel-snippets"]');
await toggles("insert", ".rb-file");
await toggles("insert", '[data-rb-act="link"]', true);
await t.browser.close();
process.exit(failed ? 1 : 0);
