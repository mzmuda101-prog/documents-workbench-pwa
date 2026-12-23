// Robocze, nie scalać: który commit sprawia, że tekst pisany po wklejeniu tabeli ginie w WebKit na Linuksie.
import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";
import pw from "playwright";

const DIR = path.resolve(path.dirname(fileURLToPath(import.meta.url)), ".");
const HTML = `<table><thead><tr><th colspan="3">Plan tygodnia</th></tr><tr><th>Dzień</th><th>Godzina</th><th>Kwota</th></tr></thead>
  <tbody><tr><td rowspan="2">poniedziałek</td><td>8:00</td><td>100 zł</td></tr><tr><td>9:00</td><td>200 zł</td></tr>
  <tr><td>wtorek</td><td colspan="2" rowspan="2">wolne</td></tr><tr><td>środa</td></tr></tbody></table>`;
const browser = await pw.webkit.launch();
const place = (page) => page.evaluate(() => {
  const n = getSelection().anchorNode, a = document.activeElement;
  return { t: Math.round(performance.now()), fokus: `${a?.tagName}#${a?.id}.${a?.className}`.slice(0, 50), kursor: n && `${n.nodeName} „${n.textContent.slice(0, 20)}” ${(n.nodeType === 1 ? n : n.parentElement).closest("td") ? "komórka" : "tekst"}`, akapity: [...document.querySelectorAll("section.docx p")].slice(-3).map((p) => p.textContent), cofnij: dwbUndo._debug().undo, zajete: dwbUndo.isBusy() || typingHeld(), edycja: !readOnlyMode, plik: currentFileName };
});
async function once(variant, n) {
  const context = await browser.newContext({ serviceWorkers: "block", locale: "pl-PL", viewport: { width: 1280, height: 900 } });
  await context.addInitScript(() => { sessionStorage.setItem("introPlayed", "true"); window.__dwbAutoDialog = "accept"; });
  const page = await context.newPage();
  const errors = [];
  page.on("pageerror", (e) => errors.push(e.message));
  let swapped = 0;
  if (variant !== "teraz") await page.route("**/*", (route) => {
    const f = path.join(DIR, variant, new URL(route.request().url()).pathname);
    if (!fs.existsSync(f) || !fs.statSync(f).isFile()) return route.continue();
    swapped++;
    return route.fulfill({ path: f });
  });
  const trace = {};
  let ok = false;
  try {
    await page.goto(process.env.APP_URL, { waitUntil: "load" });
    await page.evaluate(() => document.getElementById("heroSplash")?.remove());
    await page.evaluate(() => { window.__ev = []; for (const k of ["keydown", "beforeinput", "input", "focusin", "focusout"]) document.addEventListener(k, (e) => window.__ev.push(`${Math.round(performance.now())} ${k} ${e.key || e.data || ""} ${e.target.tagName}.${String(e.target.className).slice(0, 20)}${e.defaultPrevented ? " !" : ""}`), true); });
    await page.getByRole("button", { name: "Nowy dokument" }).first().click();
    await page.getByRole("button", { name: /Pusty dokument/ }).click();
    await page.waitForSelector("section.docx p");
    await page.waitForTimeout(700);
    await page.keyboard.type("Przed");
    await page.keyboard.press("Enter");
    await page.evaluate((html) => {
      const e = new ClipboardEvent("paste", { bubbles: true, cancelable: true });
      const data = { "text/html": html, "text/plain": "x" };
      Object.defineProperty(e, "clipboardData", { value: { types: Object.keys(data), files: [], items: [], getData: (t) => data[t] || "" } });
      const n = getSelection().anchorNode;
      (n.nodeType === 1 ? n : n.parentElement).dispatchEvent(e);
    }, HTML);
    await page.waitForTimeout(1200);
    trace.poWklejeniu = await place(page);
    trace.trzymaneDo = null;
    page.evaluate(async () => { while (typingHeld()) await new Promise((r) => setTimeout(r, 20)); return Math.round(performance.now()); }).then((t) => { trace.trzymaneDo = t; }, () => {});
    await page.evaluate(() => { window.__ev.length = 0; });
    await page.keyboard.type("Po tabeli");
    trace.poPisaniu = await place(page);
    trace.zdarzenia = await page.evaluate(() => window.__ev.slice(0, 12));
    const s = await page.evaluate(async () => { const b = await buildDocumentForSave(); return { bytes: [...new Uint8Array(b)], text: (await getDocumentXmlString(new Uint8Array(b))).replace(/<[^>]+>/g, "|").replace(/\|+/g, "|").slice(-60) }; });
    trace.wPliku = s.text;
    await page.evaluate(() => { window.__ev.length = 0; });
    await page.keyboard.press("ControlOrMeta+z");
    trace.poCofnij = await place(page);
    await page.setInputFiles("#fileInput", { name: "scalenia.docx", mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document", buffer: Buffer.from(s.bytes) });
    for (let i = 0; i < 100 && !(await page.evaluate(() => currentFileName === "scalenia.docx" && !!document.querySelector("section.docx table"))); i++) await page.waitForTimeout(50);
    trace.gotowe = await place(page);
    await page.waitForTimeout(800);
    trace.po800 = await place(page);
    const last = await page.evaluate(() => [...document.querySelectorAll("section.docx p")].filter((p) => p.textContent.trim()).pop().textContent);
    trace.plikPo = await page.evaluate(async () => (await getDocumentXmlString(originalFileBytes)).replace(/<[^>]+>/g, "|").replace(/\|+/g, "|").slice(-60));
    trace.zdarzenia2 = await page.evaluate(() => window.__ev.slice(0, 12));
    ok = last === "Po tabeli";
  } catch (e) { trace.wyjatek = e.message.slice(0, 300); }
  console.log(`${ok ? "OK  " : "FAIL"} ${variant} ${n} podmienione=${swapped}${errors.length ? ` bledy=${JSON.stringify(errors)}` : ""}${ok && n ? "" : `\n${JSON.stringify(trace, null, 1)}`}`);
  await context.close();
  return ok;
}
const sum = {};
const all = ["teraz", "bez44", "bez9d", "bezobu"], first = Number(process.env.SONDA || 0);
for (let n = 0; n < 2; n++) for (const v of [...all.slice(first), ...all.slice(0, first)]) (sum[v] ||= []).push(await once(v, n) ? 1 : 0);
console.log("PODSUMOWANIE", JSON.stringify(sum));
await browser.close();
process.exit(1); // zawsze czerwone: to tylko dowód
