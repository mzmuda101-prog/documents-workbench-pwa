// @ts-check
// Pliki pod nazwą .docx, których nie da się otworzyć (uszkodzony plik z hasłem, stary .doc, zepsuty): jasny komunikat bez pytania
// o hasło, a otwarty dokument (treść, niezapisane zmiany, plik na dysku, karty) zostaje. Praca z dobrym plikiem: haslo-praca.mjs.
import { mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { createRequire } from "node:module";
import os from "node:os";
import path from "node:path";
import pw from "playwright";
import "../evaluate-reply.cjs";

const { CFB } = createRequire(import.meta.url)("../../lib/xlsx.full.min.js");
const dir = mkdtempSync(path.join(os.tmpdir(), "dwb-haslo-"));
const ole = (/** @type {string} */ file, /** @type {[string, Buffer][]} */ streams) => {
  const c = CFB.utils.cfb_new();
  for (const [name, body] of streams) CFB.utils.cfb_add(c, name, body);
  const to = path.join(dir, file);
  writeFileSync(to, CFB.write(c, { type: "buffer" }));
  return to;
};
// Pojemnik jak z pliku z hasłem, ale opis szyfru jest pusty: żadne hasło go nie otworzy
const LOCKED = ole("umowa z hasłem.docx", [["/EncryptionInfo", Buffer.concat([Buffer.from([4, 0, 4, 0, 0x40, 0, 0, 0]), Buffer.from('<?xml version="1.0"?><encryption/>')])], ["/EncryptedPackage", Buffer.alloc(9000, 0x5a)]]);
const OLD = ole("stary.docx", [["/WordDocument", Buffer.alloc(5000, 1)], ["/1Table", Buffer.alloc(5000, 2)]]);
const BROKEN = path.join(dir, "zepsuty.docx");
writeFileSync(BROKEN, "to nie jest dokument");

let failed = 0;
for (const engine of /** @type {const} */ (["chromium", "webkit"])) {
  const check = (/** @type {string} */ name, /** @type {boolean} */ ok, /** @type {unknown} */ info = "") => { if (!ok) failed++; console.log(`${ok ? "OK  " : "FAIL"} [${engine}] ${name}${ok ? "" : ` ${JSON.stringify(info)}`}`); };
  const browser = await pw[engine].launch();
  const context = await browser.newContext({ serviceWorkers: "block", locale: "pl-PL", viewport: { width: 1280, height: 900 } });
  await context.addInitScript(() => { sessionStorage.setItem("introPlayed", "true"); Object.assign(window, { __dwbAutoDialog: "accept", __asked: [], __dwbDialogSeen: (/** @type {string} */ q) => { /** @type {any} */ (window).__asked.push(q); } }); });
  const page = await context.newPage();
  page.on("pageerror", (e) => check("bez błędów JavaScriptu", false, e.message));
  await page.goto(process.env.APP_URL || "http://127.0.0.1:7823/", { waitUntil: "load" });
  const js = (/** @type {string} */ code) => page.evaluate(code);
  const until = async (/** @type {string} */ code) => { for (let i = 0; !(await js(code)); i++) { if (i > 200) throw new Error(`nie doczekano: ${code}`); await page.waitForTimeout(50); } };
  const said = async (/** @type {string} */ file) => {
    await js(`document.querySelectorAll("#toastContainer > *").forEach((n) => n.remove())`);
    await page.setInputFiles("#fileInput", file);
    await until(`!!document.querySelector("#toastContainer .toast-msg")`);
    await js(`dwbOpenDocs._idle()`);
    return js(`[...document.querySelectorAll("#toastContainer .toast-msg")].map((n) => n.textContent).join(" | ")`);
  };

  const cold = await said(LOCKED);
  check("bez otwartego dokumentu: mówi, że plik z hasłem jest uszkodzony, i nie pyta o hasło", /plik z hasłem jest uszkodzony/.test(cold) && !(await js(`!!originalFileBytes`)) && !(await js(`__asked.length`)), [cold, await js(`__asked`)]);

  await js(`(async () => {
    const b = new Uint8Array(await (await fetch("docs/samples/sample.docx")).arrayBuffer());
    window.__h = { kind: "file", name: "moja.docx", written: null, queryPermission: async () => "granted", requestPermission: async () => "granted", getFile: async () => new File([b], "moja.docx"),
      createWritable: async () => { let x = null; return { write: async (y) => { x = y; }, close: async () => { __h.written = x; }, abort: async () => {} }; } };
    await ingestFile(new File([b], "moja.docx"), { handle: __h }); await dwbOpenDocs._idle(); appFrame.setReadOnly(false);
  })()`);
  await until(`!inlineLocksPending && !!document.querySelector(".docx-edit-root .docx-editable-p")`);
  await js(`(() => { focusParagraphAtOffset(0, 0); document.execCommand("insertText", false, "Niezapisane "); })()`);
  const state = () => js(`({ name: currentFileName, handle: fileHandle === __h, dirty: !!hasUnsavedChanges, tabs: dwbOpenDocs.list().length, text: [...document.querySelectorAll("section.docx p")].map((p) => p.textContent).join("|") })`);
  const before = await state();
  for (const [what, file, want] of /** @type {const} */ ([["plik z hasłem", LOCKED, /plik z hasłem jest uszkodzony/], ["stary .doc pod nazwą .docx", OLD, /stary format \.doc/], ["zepsuty plik", BROKEN, /może być uszkodzony/]])) {
    const msg = await said(file);
    check(`${what}: właściwy komunikat`, want.test(msg), msg);
    const after = await state();
    check(`  otwarty dokument bez zmian: ${what}`, before.dirty && before.text.includes("Niezapisane") && JSON.stringify(after) === JSON.stringify(before), { before, after });
  }
  await js(`saveDocument()`);
  check("„Zapisz” trafia do swojego pliku z niezapisaną zmianą", await js(`(async () => !!__h.written && (await (await JSZip.loadAsync(__h.written)).file("word/document.xml").async("string")).includes("Niezapisane"))()`));

  await js(`(async () => { await ensureLazyFeature("compare"); })()`).catch(() => {});
  await page.setInputFiles("#compareFile", LOCKED);
  await js(`runDocumentComparison()`);
  check("„Porównaj” z uszkodzonym plikiem z hasłem mówi o tym w panelu", await js(`document.getElementById("compareStatus").textContent.includes("hasłem")`), await js(`document.getElementById("compareStatus")?.textContent`));
  await js(`setLanguage("en")`);
  check("po angielsku", /password-protected file is damaged/.test(await said(LOCKED)));
  await browser.close();
}
rmSync(dir, { recursive: true });
process.exit(failed ? 1 : 0);
