// @ts-check
// Zakreślacz (w:highlight) i cieniowanie (w:shd) w jednym fragmencie: na ekranie wygrywa zakreślacz, jak w Wordzie, a edycja
// akapitu, zapis i ponowne otwarcie zostawiają oba w pliku. Cieniowanie „auto” i niepoprawne nigdy nie stają się kolorem.
// ENGINE=webkit: jedna przeglądarka; SHOTS=<folder>: zrzuty.
import { createRequire } from "node:module";
import { suite, sample } from "../bez-strat-helpers.mjs";

const JSZip = createRequire(import.meta.url)("../../lib/jszip.min.js");
const shd = (/** @type {string} */ fill, more = "") => `<w:shd w:val="clear" w:color="auto" w:fill="${fill}"${more}/>`;
const hl = (/** @type {string} */ name) => `<w:highlight w:val="${name}"/>`;
const CLEAR = "", YELLOW = "rgb(255, 255, 0)";
// [nazwa, właściwości w pliku, tło na ekranie, highlight i shd w pliku po edycji]; „none” i samo „auto” znaczą to samo co brak
/** @type {[string, string, string, string][]} */
const CASES = [
  ["zakreślacz + auto", hl("yellow") + shd("auto"), YELLOW, "yellow auto"],
  ["zakreślacz + kolor", hl("green") + shd("FF0000"), "rgb(0, 255, 0)", "green FF0000"],
  ["odwrotna kolejność", shd("FF0000") + hl("yellow"), YELLOW, "yellow FF0000"],
  ["zakreślacz + kolor motywu", hl("yellow") + shd("DEEAF6", ' w:themeFill="accent1" w:themeFillTint="33"'), YELLOW, "yellow DEEAF6"],
  ["wyłączony zakreślacz + kolor", hl("none") + shd("FF0000"), "rgb(255, 0, 0)", "none FF0000"],
  ["kolor, potem wyłączony zakreślacz", shd("FF0000") + hl("none"), "rgb(255, 0, 0)", "none FF0000"],
  ["wyłączony zakreślacz", hl("none"), CLEAR, "- -"],
  ["samo auto", shd("auto"), CLEAR, "- -"],
  ["sam zakreślacz", hl("yellow"), YELLOW, "yellow -"],
  ["samo cieniowanie", shd("C6EFCE"), "rgb(198, 239, 206)", "- C6EFCE"],
  ["bez niczego", "<w:i/>", CLEAR, "- -"],
];
const zip = await JSZip.loadAsync(sample("sample.docx"));
const xml = await zip.file("word/document.xml").async("string");
const para = (/** @type {string} */ rpr, /** @type {number} */ i, pPr = "") => `<w:p>${pPr}<w:r><w:t xml:space="preserve">zwykły </w:t></w:r><w:r><w:rPr>${rpr}</w:rPr><w:t>tlo${i}</w:t></w:r><w:r><w:t xml:space="preserve"> koniec</w:t></w:r></w:p>`;
const cell = `<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="5000" w:type="dxa"/>${shd("DDEBF7")}</w:tcPr>${para(CASES[0][1], CASES.length)}</w:tc></w:tr></w:tbl>`;
const shaded = para(CASES[0][1], CASES.length + 1, `<w:pPr>${shd("FCE4D6")}</w:pPr>`);
const body = CASES.map(([, rpr], i) => para(rpr, i)).join("") + cell + shaded;
zip.file("word/document.xml", xml.replace(/(<w:body>)[^]*?(<w:sectPr[^]*<\/w:body>)/, `$1${body}$2`));
const FILE = await zip.generateAsync({ type: "nodebuffer" });
const ALL = [...CASES, ["w komórce", "", YELLOW, "yellow auto"], ["w cieniowanym akapicie", "", YELLOW, "yellow auto"]];
const same = (/** @type {unknown} */ a, /** @type {unknown} */ b) => JSON.stringify(a) === JSON.stringify(b);
const want = ALL.map((c) => c[2]), wantFile = ALL.map((c) => c[3]);

await suite("zakreslacz-cieniowanie", async ({ engine, page, js, pick, ready, edit, type, test, idle }) => {
  // tło fragmentów „tloN” na ekranie (bez tła akapitu i komórki)
  const seen = () => js(`collectPreviewParagraphElements(docCanvasEl.querySelector(".docx-preview-host")).map((p) => { const w = document.createTreeWalker(p, NodeFilter.SHOW_TEXT); for (let n = w.nextNode(); n; n = w.nextNode()) if (/tly?o/.test(n.data)) for (let e = n.parentElement; e && e !== p; e = e.parentElement) { const b = getComputedStyle(e).backgroundColor; if (e.style.backgroundColor !== "inherit" && b !== "rgba(0, 0, 0, 0)") return b; } return ""; })`);
  const inFile = () => js(`(async () => { const b = await buildDocumentForSave(); window.__saved = b; const d = await getDocumentXmlDom(b); const at = (r, tag, a) => r.getElementsByTagName(tag)[0]?.getAttribute(a) || "-";
    return { runs: [...d.getElementsByTagName("w:r")].filter((r) => /tly?o/.test(r.textContent)).map((r) => at(r, "w:highlight", "w:val") + " " + at(r, "w:shd", "w:fill")).map((x) => (/^(none -|- auto)$/.test(x) ? "- -" : x)), bold: [...d.getElementsByTagName("w:r")].filter((r) => /tly?o/.test(r.textContent) && r.getElementsByTagName("w:b")[0]).length,
      bad: [...d.getElementsByTagName("w:shd")].map((s) => s.getAttribute("w:fill")).filter((f) => !/^(auto|[0-9A-F]{6})$/i.test(f)), near: [...d.getElementsByTagName("w:r")].filter((r) => /zwyk|koniec/.test(r.textContent) && r.getElementsByTagName("w:rPr")[0]?.querySelector("*|highlight, *|shd")).length,
      other: [...d.getElementsByTagName("w:shd")].filter((s) => /^(tcPr|pPr)$/.test(s.parentNode.localName)).map((s) => s.getAttribute("w:fill")) }; })()`);
  const fine = (/** @type {any} */ f) => same(f.runs, wantFile) && !f.bad.length && !f.near && same(f.other, ["DDEBF7", "FCE4D6"]);
  const reopen = async () => {
    const b64 = await js(`(() => { let s = ""; window.__saved.forEach((x) => { s += String.fromCharCode(x); }); return btoa(s); })()`);
    await pick("znowu.docx", Buffer.from(b64, "base64")); await ready("znowu.docx");
  };
  const open = async () => { await pick("tlo.docx", FILE); await ready("tlo.docx"); };
  const each = async (/** @type {(i: number) => Promise<unknown>} */ fn) => { for (let i = 0; i < ALL.length; i++) await fn(i); await idle(); };

  await test("pisanie obok: ekran, plik i ponowne otwarcie bez zmian", async () => {
    await open();
    const shown = await seen();
    await edit();
    const untouched = await js(`collectPreviewParagraphElements(docCanvasEl.querySelector(".docx-preview-host")).length`);
    await each(async (i) => { await js(`focusParagraphAtOffset(${i}, 0)`); await type("x"); });
    const live = await seen(), file = await inFile();
    if (process.env.SHOTS) await page.screenshot({ path: `${process.env.SHOTS}/tlo-${engine}.png` });
    await reopen();
    const again = await seen(), second = await inFile();
    return [untouched === ALL.length && same(shown, want) && same(live, want) && same(again, want) && fine(file) && fine(second), { shown, live, again, file, second }];
  });
  await test("pisanie w środku fragmentu i Cofnij", async () => {
    await open(); await edit();
    await each(async (i) => { await js(`focusParagraphAtOffset(${i}, 9)`); await type("y"); });
    const file = await inFile(), text = await js(`__file()`);
    // „y” w każdym akapicie to osobny krok: Cofnij i Ponów przechodzą przez wszystkie
    const many = (/** @type {string} */ s, /** @type {RegExp} */ re) => (s.match(re) || []).length;
    const steps = async (/** @type {string} */ how, /** @type {RegExp} */ until) => { let s = ""; for (let i = 0; i < ALL.length && many(s, until) < ALL.length; i++) { await js(`dwbUndo.${how}()`); await idle(); s = await js(`__file()`); } return s; };
    const undone = await steps("undo", /tlo\d/g), back = await inFile();
    const redone = await steps("redo", /tlyo\d/g), forth = await inFile();
    return [fine(file) && fine(back) && fine(forth) && many(text, /tlyo\d/g) === ALL.length && many(undone, /tlo\d/g) === ALL.length && redone === text, { file, back, forth, text, undone, redone }];
  });
  await test("pogrubienie fragmentu zostawia zakreślacz i cieniowanie", async () => {
    await open(); await edit();
    await each(async (i) => { await js(`__select(${i}, 7, ${7 + 3 + String(i).length})`); await page.keyboard.press("Control+b"); await idle(); });
    const file = await inFile();
    return [fine(file) && file.bold === ALL.length, file];
  });
  await test("przezroczyste tło to brak koloru", async () => {
    const got = await js(`["rgba(0,0,0,0)", "rgba(255, 0, 0, 0)", "rgba(1, 2, 3, 0.00)", "rgba(255, 0, 0, 0.5)", "rgb(255, 0, 0)"].map(normHighlight)`);
    return [same(got, ["", "", "", "#ff0000", "#ff0000"]), got];
  });
  await test("„Bez wyróżnienia” zdejmuje oba, nowy kolor zastępuje oba", async () => {
    await open(); await edit();
    await js(`__select(0, 7, 11)`); await js(`composeUi.applyColor("highlight", "")`); await idle();
    await js(`__select(1, 7, 11)`); await js(`composeUi.applyColor("highlight", "cyan")`); await idle();
    const file = await inFile();
    return [same(file.runs, ["- -", "cyan -", ...wantFile.slice(2)]) && !file.bad.length, file];
  });
});
