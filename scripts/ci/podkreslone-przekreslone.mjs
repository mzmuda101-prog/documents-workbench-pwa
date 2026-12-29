// @ts-check
// Tekst naraz podkreślony i przekreślony (w:strike + w:u w jednym fragmencie): widać obie kreski, a zmiana w akapicie
// zostawia je w pliku. Także z kreską w innym stylu i gdy jedno z nich jest wyłączone. ENGINE=webkit — jedna przeglądarka.
import { createRequire } from "node:module";
import { suite, sample } from "../bez-strat-helpers.mjs";

const JSZip = createRequire(import.meta.url)("../../lib/jszip.min.js");
// [nazwa, właściwości w pliku, kreski na ekranie, kreski w pliku po edycji]
/** @type {[string, string, string, string][]} */
const CASES = [
  ["obie", '<w:strike/><w:u w:val="single"/>', "line-through underline", "strike u:single"],
  ["podwójne", '<w:strike/><w:u w:val="double"/>', "line-through underline", "strike u:double"],
  ["kropki", '<w:u w:val="dotted"/><w:strike/>', "line-through underline", "strike u:dotted"],
  ["bez podkreślenia", '<w:strike/><w:u w:val="none"/>', "line-through", "strike"],
  ["bez przekreślenia", '<w:strike w:val="0"/><w:u w:val="single"/>', "underline", "u:single"],
  ["samo przekreślenie", "<w:strike/>", "line-through", "strike"],
  ["samo podkreślenie", '<w:u w:val="single"/>', "underline", "u:single"],
];
const zip = await JSZip.loadAsync(sample("sample.docx"));
const xml = await zip.file("word/document.xml").async("string");
const body = CASES.map(([, rpr], i) => `<w:p><w:r><w:t xml:space="preserve">zwykły </w:t></w:r><w:r><w:rPr>${rpr}</w:rPr><w:t>kreski${i}</w:t></w:r></w:p>`).join("");
zip.file("word/document.xml", xml.replace(/(<w:body>)[^]*(<\/w:body>)/, `$1${body}$2`));
const FILE = await zip.generateAsync({ type: "nodebuffer" });

await suite("podkreslone-przekreslone", async ({ page, js, pick, ready, edit, type, test, idle }) => {
  const seen = () => js(`(() => { const w = document.createTreeWalker(docCanvasEl, NodeFilter.SHOW_TEXT), out = []; for (let n = w.nextNode(); n; n = w.nextNode()) if (/^kreski/.test(n.data)) { const d = new Set(); for (let e = n.parentElement; e && !e.matches("p"); e = e.parentElement) getComputedStyle(e).textDecorationLine.split(" ").forEach((x) => x !== "none" && d.add(x)); out.push([...d].sort().join(" ")); } return out; })()`);
  const inFile = () => js(`(async () => { const d = await getDocumentXmlDom(await buildDocumentForSave()); return [...d.getElementsByTagName("w:r")].filter((r) => /^kreski/.test(r.textContent)).map((r) => { const s = r.getElementsByTagName("w:strike")[0], u = r.getElementsByTagName("w:u")[0]; return [s && !/^(0|false)$/.test(s.getAttribute("w:val") || "") && "strike", u && u.getAttribute("w:val") !== "none" && "u:" + u.getAttribute("w:val")].filter(Boolean).join(" "); }); })()`);
  await test("oba formaty widać i zostają w pliku po zmianie akapitu", async () => {
    await pick("kreski.docx", FILE); await ready("kreski.docx");
    const shown = await seen();
    await edit();
    for (let i = 0; i < CASES.length; i++) { await js(`focusParagraphAtOffset(${i}, 0)`); await type("x"); }
    await idle();
    const live = await seen(), file = await inFile();
    await js(`rerenderKeepingEdits()`); await idle();
    const again = await seen();
    const want = CASES.map((c) => c[2]), wantFile = CASES.map((c) => c[3]);
    const same = (/** @type {string[]} */ a, /** @type {string[]} */ b) => JSON.stringify(a) === JSON.stringify(b);
    if (process.env.SHOTS) await page.screenshot({ path: `${process.env.SHOTS}/kreski.png` });
    return [same(shown, want) && same(live, want) && same(again, want) && same(file, wantFile), { shown, live, again, file }];
  });
});
