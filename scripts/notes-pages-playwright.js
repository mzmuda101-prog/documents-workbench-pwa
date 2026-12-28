// @ts-check
// notes-pages-playwright.js — przypisy „od nowa na każdej stronie” (w:numRestart="eachPage") po prawdziwych stronach
// i własne znaki (w:customMarkFollows): Czytanie, Edycja, wydruk, telefon, zapis i ponowne otwarcie.
// Same reguły numeracji są z Worda (tools/word-oracle/cases-notes.js, notes-numbering-playwright.js); tu pilnujemy, że
// numer zgadza się ze stroną, na której odnośnik NAPRAWDĘ stoi. ENGINE=webkit, ONLY=słowo, SAVED=folder (dla ooxml-validate.js).
const fs = require("fs");
const path = require("path");
const pw = require("playwright");
const JSZip = require("jszip");
const { APP_URL } = require("./docx-test-helpers");
const H = require("./notes-doc-helpers");
const { available, validate } = require("./ooxml-validate");

const ENGINE = process.env.ENGINE === "webkit" ? "webkit" : "chromium";
const PHONE = { viewport: { width: 390, height: 844 }, hasTouch: true, isMobile: true };
const results = [];
const check = (name, ok, detail) => { results.push(!!ok); console.log(`${ok ? "✅" : "❌"} ${name}${ok ? "" : ` — ${JSON.stringify(detail)}`}`); };

const SUP = '<w:rPr><w:vertAlign w:val="superscript"/></w:rPr>';
/** Odnośnik z własnym znakiem, jak zapisuje go Word: znak w tym samym fragmencie. @param {number} id @param {string} inner */
const own = (id, inner) => `<w:r>${SUP}<w:footnoteReference w:customMarkFollows="1" w:id="${id}"/>${inner}</w:r>`;
const T = (/** @type {string} */ s) => `<w:t>${s}</w:t>`;
/** Przypisy: tekst albo [znak XML, tekst] dla własnego znaku. @param {(string | [string, string])[]} list */
const notes = (list) => {
  const part = H.notesPart(list.map((x) => (Array.isArray(x) ? x[1] : x)));
  let n = 0;
  part["footnotes.xml"].xml = part["footnotes.xml"].xml.replace(/<w:footnoteRef\/>/g, () => { const x = list[n++]; return Array.isArray(x) ? x[0] : "<w:footnoteRef/>"; });
  return part;
};
const SET = (/** @type {string} */ x) => `<w:footnotePr>${x}</w:footnotePr>`;
const EACH = '<w:numRestart w:val="eachPage"/>';
/** Akapity po jednej linijce; refs: { numer akapitu: odnośnik }. @param {number} n @param {Record<number, string>} refs */
const short = (n, refs = {}, tag = "Akapit") => Array.from({ length: n }, (_, i) => H.para(`${tag} ${i}`, refs[i] || ""));
const doc = (/** @type {string[]} */ body, /** @type {any} */ list, sectPr = "") => H.buildDocx({ body, sectPr, extraParts: notes(list) });

// 110 krótkich akapitów = kilka stron; odnośniki rozrzucone tak, że strony mają po 1–3 przypisy
const AT = [2, 5, 45, 48, 50, 85, 88];
const eachPageDoc = (fmt = "") => doc(short(110, Object.fromEntries(AT.map((a, i) => [a, H.ref(i + 1)]))), AT.map((_, i) => `a00${i} przypis`), SET(fmt + EACH));
// 1, *, 2, †, **, 3 + znak z w:sym
const MARKS = ["1", "*", "2", "†", "**", "3"];
const marksBody = [H.para("Raz", H.ref(1)), H.para("Dwa", own(2, T("*")) + H.run(" dalej")), H.para("Trzy", H.ref(3)), H.para("Cztery", own(4, T("†"))), H.para("Piec", own(5, T("**"))), H.para("Szesc", H.ref(6)), H.para("Koniec")];
const marksNotes = ["a001 pierwszy", [T("*"), "a002 gwiazdka"], "a003 drugi", [T("†"), "a004 sztylet"], [T("**"), "a005 dwie"], "a006 trzeci"];
const marksDoc = (sectPr = "") => doc(marksBody, marksNotes, sectPr);

const letters = (/** @type {number} */ n) => String.fromCharCode(96 + n);
/** Numer każdego odnośnika powinien być kolejnym na swojej stronie. @param {any[]} refs @param {(n: number) => string} f */
const byPage = (refs, f = String) => { const c = new Map(); return refs.map(([, page]) => { c.set(page, (c.get(page) || 0) + 1); return f(c.get(page)); }); };
const labels = (/** @type {any[]} */ refs) => refs.map((r) => r[2]);
/** Etykiety na liście (numer albo własny znak na początku treści), po jednej na przypis, w kolejności odnośników. */
const listLabels = (/** @type {any} */ page, root = ".docx-preview-host ol.dwb-notes > li") => page.evaluate((/** @type {string} */ root) => {
  const out = new Map(), order = [...document.querySelectorAll(`${root.startsWith(".pp") ? ".pp-sheet" : ".docx-preview-host"} article sup[data-dwb-note]`)].map((/** @type {any} */ x) => x.dataset.dwbNote);
  document.querySelectorAll(root).forEach((/** @type {any} */ li) => {
    const text = li.textContent.replace(/[﻿\s]+/g, " ").trim(), m = /^(.*?) ?([a-h]\d{3})/.exec(text);
    const native = getComputedStyle(li).listStyleType !== "none" && li.classList.contains("dwb-note-native") ? `lista:${li.value}` : "";
    if (m && !li.closest(".pp-dup")) out.set(li.dataset.dwbNote, native + m[1]);
  });
  return [...out].sort((a, b) => order.indexOf(a[0]) - order.indexOf(b[0])).map((x) => x[1]);
}, root);
const supTexts = (/** @type {any} */ page, root = ".docx-preview-host article") => page.evaluate((/** @type {string} */ root) => [...document.querySelectorAll(`${root} sup[data-dwb-note]`)].map((s) => (s.textContent || "").trim()), root);

/** @type {import("playwright").Browser} */
let browser;
async function open(/** @type {string} */ name, /** @type {any} */ bytes, /** @type {any} */ { device = { viewport: { width: 1280, height: 900 } }, store = {}, edit = true } = {}) {
  const context = await browser.newContext({ serviceWorkers: "block", ...device });
  await context.addInitScript((store) => { sessionStorage.setItem("introPlayed", "true"); for (const [k, v] of Object.entries(store)) localStorage.setItem(k, /** @type {string} */ (v)); }, store);
  await context.addInitScript(() => { /** @type {any} */ (window).__dwbAutoDialog = (/** @type {any} */ d) => { (/** @type {any} */ (window).__dialogs ||= []).push(d.title || d.message); return true; }; });
  const page = await context.newPage();
  /** @type {string[]} */
  const errors = [];
  page.on("pageerror", (e) => errors.push(e.message));
  await page.goto(APP_URL, { waitUntil: "load" });
  await page.evaluate(() => document.getElementById("heroSplash")?.remove());
  await load(page, name, bytes);
  if (edit) await page.evaluate("appFrame.setReadOnly(false)");
  await H.settle(page);
  return { context, page, errors };
}
async function load(/** @type {any} */ page, /** @type {string} */ name, /** @type {any} */ bytes) {
  await page.locator("#fileInput").setInputFiles({ name: `${name}.docx`, mimeType: `${H.DOCX}document`, buffer: bytes });
  await ready(page);
}
const ready = (/** @type {any} */ page) => page.waitForFunction(() => document.getElementById("loadingOverlay")?.classList.contains("hidden") && document.querySelector(".docx-preview-host ol.dwb-notes") && !inlineLocksPending && !typingHeld(), null, { timeout: 30000 });
const idle = async (/** @type {any} */ page) => { await page.waitForTimeout(700); await ready(page); await H.settle(page); };
/** Czeka, aż numery będą takie, jak trzeba (widok bez stron liczy je w tle); oddaje ostatni odczyt. */
async function until(/** @type {() => Promise<string[]>} */ read, /** @type {string[]} */ want, ms = 12000) {
  const end = Date.now() + ms;
  let now = await read();
  while (now.join() !== want.join() && Date.now() < end) { await new Promise((r) => setTimeout(r, 200)); now = await read(); }
  return now;
}
/** Numery odnośników z podglądu wydruku pliku otwartego od nowa (każdy przypis raz). */
async function printLabels(/** @type {any} */ page, /** @type {Buffer} */ bytes) {
  await page.goto(APP_URL, { waitUntil: "load" });
  await page.evaluate(() => document.getElementById("heroSplash")?.remove());
  await load(page, "wzor", bytes);
  await H.openPrint(page);
  const out = labels((await H.noteFacts(page, true)).refs.filter((/** @type {any} */ r, /** @type {number} */ i, /** @type {any[]} */ all) => all.findIndex((x) => x[0] === r[0]) === i));
  await page.close();
  return out;
}
const saveBytes = async (/** @type {any} */ page) => Buffer.from(await page.evaluate(`buildDocumentForSave().then((b) => { let s = ""; b.forEach((x) => { s += String.fromCharCode(x); }); return btoa(s); })`), "base64");
const part = async (/** @type {Buffer} */ bytes, name = "document") => (await JSZip.loadAsync(bytes)).file(`word/${name}.xml`)?.async("string") || "";
const caret = (/** @type {any} */ page, /** @type {number} */ i, /** @type {number} */ at) => page.evaluate(`focusParagraphAtOffset(${i}, ${at})`);
/** @type {string[]} */
const saved = [];
const keep = (/** @type {string} */ name, /** @type {Buffer} */ bytes) => { const dir = process.env.SAVED || path.resolve(__dirname, "../output/notes-pages"); fs.mkdirSync(dir, { recursive: true }); const f = path.join(dir, `${ENGINE}-${name}.docx`); fs.writeFileSync(f, bytes); saved.push(f); };

/** @type {[string, () => Promise<void>][]} */
const TESTS = [
  ["eachPage: Czytanie, Edycja, wydruk", async () => {
    for (const [name, fmt, f] of /** @type {[string, string, any][]} */ ([["1, 2, 3", "", String], ["a, b (numStart 3 pomijany jak w Wordzie)", '<w:numFmt w:val="lowerLetter"/><w:numStart w:val="3"/>', letters]])) {
      const { context, page, errors } = await open("strony", await eachPageDoc(fmt), { edit: false });
      const read = (await H.noteFacts(page, false)).refs;
      check(`Czytanie ${name}: numer = kolejny na swojej stronie`, read.length === AT.length && new Set(read.map((r) => r[1])).size > 1 && labels(read).join() === byPage(read, f).join(), read);
      check(`Czytanie ${name}: lista ma te same numery`, (await listLabels(page)).join() === labels(read).join(), await listLabels(page));
      await page.evaluate("appFrame.setReadOnly(false)"); await H.settle(page);
      const edit = (await H.noteFacts(page, false)).refs;
      check(`Edycja ${name}: to samo`, JSON.stringify(edit) === JSON.stringify(read), edit);
      await H.openPrint(page);
      const print = await H.noteFacts(page, true);
      check(`wydruk ${name}: to samo co w Edycji`, JSON.stringify(print.refs) === JSON.stringify(read), print.refs);
      check(`wydruk ${name}: numery na dole kartek`, print.nums.length === AT.length && print.nums.every((n) => n[1] === (print.refs.find((r) => r[0] === n[0]) || [])[2]), print.nums);
      check(`${name}: bez błędów strony`, !errors.length, errors);
      await context.close();
    }
  }],
  ["eachPage: dopisane akapity przesuwają przypis, Cofnij i Ponów", async () => {
    const { context, page, errors } = await open("przesuwanie", await eachPageDoc());
    const facts = async () => (await H.noteFacts(page, false)).refs;
    const before = await facts();
    const first = before.filter((r) => r[1] === before[1][1]).length;
    await caret(page, 0, 8);
    for (let i = 0; i < 46; i++) await page.keyboard.press("Enter");
    await idle(page);
    const after = await facts();
    check("dopisane: odnośnik zmienił stronę", after[0][1] !== before[0][1] || after[1][1] !== before[1][1], { before, after });
    check("dopisane: numery idą za stronami", after.length === AT.length && labels(after).join() === byPage(after).join(), after);
    check("dopisane: lista za odnośnikami", (await listLabels(page)).join() === labels(after).join(), await listLabels(page));
    for (let i = 0; i < 60 && await page.evaluate("dwbUndo.canUndo()"); i++) { await page.keyboard.press("Control+z"); await page.waitForTimeout(20); }
    await idle(page);
    const undone = await facts();
    check("Cofnij: numery i strony jak na początku", JSON.stringify(undone) === JSON.stringify(before), { first, undone });
    await page.keyboard.press("Control+Shift+z"); await idle(page);
    const redone = await facts();
    check("Ponów: numery zgodne ze stronami", redone.length === AT.length && labels(redone).join() === byPage(redone).join(), redone);
    check("bez błędów strony", !errors.length, errors);
    await context.close();
  }],
  ["eachPage: bez pętli, gdy numer sam przestawia stronę", async () => {
    const { context, page } = await open("petla", await eachPageDoc());
    // układ, który za każdym razem odpowiada inną stroną: numeracja musi stanąć, i to zawsze na tym samym
    const got = await page.evaluate(`(() => {
      const host = document.querySelector(".docx-preview-host"), real = dwbPageBreaks.refPage;
      let flip = 0, runs = 0; const key = (s) => s.dataset.dwbNote;
      dwbPageBreaks.refPage = (s) => (key(s) === "footnote:2" ? (flip ? "0:0" : "0:9") : real(s));
      const go = () => { dwbNotes.numberByPages(host, () => { flip = 1 - flip; runs++; }); return [...host.querySelectorAll("article sup[data-dwb-note]")].map((s) => s.textContent).join(); };
      try { return { a: go(), b: go(), c: go(), runs }; } finally { dwbPageBreaks.refPage = real; }
    })()`);
    check("numeracja staje i jest stała", got.a === got.b && got.b === got.c && got.runs < 20, got);
    await context.close();
  }],
  ["eachPage: widoki bez stron liczą strony wydruku", async () => {
    const bytes = await eachPageDoc();
    const base = await open("wzor", bytes);
    await H.openPrint(base.page);
    const want = labels((await H.noteFacts(base.page, true)).refs);
    await base.context.close();
    for (const [name, opts] of /** @type {[string, any][]} */ ([["telefon 390", { device: PHONE }], ["podział stron wyłączony", { store: { "dwb-page-breaks-v1": "0" } }], ["ukryty biały obszar", { store: { "dwb-page-gaps-v1": "0" } }]])) {
      const { context, page, errors } = await open("bez-stron", bytes, { ...opts, edit: false });
      const got = await until(() => supTexts(page), want);
      check(`${name}: Czytanie jak wydruk`, got.join() === want.join(), { got, want });
      check(`${name}: lista jak odnośniki`, (await listLabels(page)).join() === want.join(), await listLabels(page));
      await page.evaluate("appFrame.setReadOnly(false)"); await ready(page);
      await caret(page, 0, 8);
      for (let i = 0; i < 46; i++) await page.keyboard.press("Enter");
      await ready(page);
      const text = await page.evaluate("collectPreviewParagraphElements(document.querySelector('.docx-preview-host')).length");
      const fresh = await context.newPage(); // wzór: ten sam zapisany plik otwarty od nowa, numery z wydruku
      const target = await printLabels(fresh, await saveBytes(page));
      const moved = await until(() => supTexts(page), target);
      await H.openPrint(page);
      // na telefonie kartki są pomniejszone: odnośnik przy samej krawędzi noteFacts widzi na dwóch kartkach, liczymy go raz
      const print = labels((await H.noteFacts(page, true)).refs.filter((r, i, all) => all.findIndex((x) => x[0] === r[0]) === i));
      check(`${name}: po dopisaniu akapitów numery dalej jak na wydruku`, text === 156 && print.join() === moved.join() && target.join() === moved.join() && print.join() !== want.join(), { text, moved, print, want });
      check(`${name}: bez błędów strony`, !errors.length, errors);
      await context.close();
    }
  }],
  ["PDF: numery i znaki jak w podglądzie", async () => {
    if (ENGINE !== "chromium") return; // page.pdf jest tylko w Chromium
    const one = await open("pdf", await eachPageDoc('<w:numFmt w:val="lowerLetter"/>'));
    await H.openPrint(one.page);
    const refs = (await H.noteFacts(one.page, true)).refs, want = byPage(refs, letters), { texts } = await H.pdfTokens(browser, one.page);
    const got = AT.map((a, i) => { const t = (texts[refs[i][1]] || "").replace(/\s+/g, " "); return [(new RegExp(`Akapit ${a} (\\S+) Akapit`).exec(t) || [])[1], (new RegExp(`(\\S+) a00${i} `).exec(t) || [])[1]?.replace(/\.$/, "")]; });
    check("PDF: odnośnik i przypis na tej samej stronie, z numerem od nowa", JSON.stringify(got) === JSON.stringify(want.map((w) => [w, w])), { got, want });
    await one.context.close();
    const two = await open("pdf-znaki", await marksDoc());
    await H.openPrint(two.page);
    const text = (await H.pdfTokens(browser, two.page)).texts.join(" ").replace(/\s+/g, " ");
    const seen = MARKS.map((_, i) => (new RegExp(`(\\S+) a00${i + 1} `).exec(text) || [])[1]?.replace(/\.$/, ""));
    check("PDF: własne znaki przy przypisach", JSON.stringify(seen) === JSON.stringify(MARKS), { seen, text: text.slice(-300) });
    await two.context.close();
  }],
  ["zwykły dokument na telefonie nie rysuje się drugi raz", async () => {
    const { context, page } = await open("zwykly", await marksDoc(), { device: PHONE });
    const n = await page.evaluate("previewSeq");
    await page.waitForTimeout(2500);
    check("telefon: bez dodatkowego rysowania w tle", await page.evaluate("previewSeq") === n, [n, await page.evaluate("previewSeq")]);
    await context.close();
  }],
  ["własne znaki: wygląd", async () => {
    for (const [name, opts] of /** @type {[string, any][]} */ ([["komputer", {}], ["telefon", { device: PHONE }]])) {
      const { context, page, errors } = await open("znaki", await marksDoc(), { ...opts, edit: false });
      check(`${name}: Czytanie, odnośniki`, (await supTexts(page)).join() === MARKS.join(), await supTexts(page));
      check(`${name}: znak nie jest powtórzony obok`, await page.evaluate(`collectPreviewParagraphElements(document.querySelector(".docx-preview-host"))[1].textContent.replace(/\\uFEFF/g, "")`) === "Dwa* dalej", await page.evaluate(`document.querySelectorAll(".docx-preview-host article p")[1].textContent`));
      check(`${name}: Czytanie, lista`, (await listLabels(page)).join() === MARKS.join(), await listLabels(page));
      await page.evaluate("appFrame.setReadOnly(false)"); await ready(page);
      check(`${name}: akapity ze znakiem da się edytować`, await page.evaluate(`[1, 3, 4].every((i) => collectPreviewParagraphElements(document.querySelector(".docx-preview-host"))[i].isContentEditable)`), "zablokowane");
      check(`${name}: nic nie wygląda na zmienione`, await page.evaluate("collectInlineParagraphEdits().length") === 0, await page.evaluate("collectInlineParagraphEdits()"));
      await H.openPrint(page);
      check(`${name}: wydruk, odnośniki`, (await supTexts(page, ".pp-sheet article")).join() === MARKS.join(), await supTexts(page, ".pp-sheet article"));
      check(`${name}: wydruk, lista`, (await listLabels(page, ".pp-page-notes > li")).join() === MARKS.join(), await listLabels(page, ".pp-page-notes > li"));
      check(`${name}: bez błędów strony`, !errors.length, errors);
      await context.close();
    }
  }],
  ["własne znaki: nietypowe pliki", async () => {
    const sym = '<w:sym w:font="Symbol" w:char="F02A"/>';
    const bytes = await doc([
      H.para("Raz", H.ref(1)), H.para("Symbol", own(2, sym) + H.run(" obok")),
      H.para("Osobno", `<w:r>${SUP}<w:footnoteReference w:customMarkFollows="1" w:id="3"/></w:r><w:r>${SUP}<w:t>#</w:t></w:r>` + H.run(" reszta")),
      H.para("Dwa", H.ref(4)), H.para("Wylaczony", `<w:r>${SUP}<w:footnoteReference w:customMarkFollows="0" w:id="5"/></w:r>`), H.para("Koniec"),
    ], ["a001 x", [sym, "a002 x"], [T("#"), "a003 x"], "a004 x", "a005 x"]);
    const { context, page, errors } = await open("nietypowe", bytes);
    const got = await supTexts(page);
    check("symbol i znak w osobnym fragmencie nie zajmują numeru", got[0] === "1" && got[1] === "\uF02A" && got[3] === "2" && got[4] === "3", got);
    check("znak z osobnego fragmentu widać raz", await page.evaluate(`collectPreviewParagraphElements(document.querySelector(".docx-preview-host"))[2].textContent.replace(/\\uFEFF/g, "")`) === "Osobno# reszta", got);
    check("akapit z symbolem edytowalny i niezmieniony", await page.evaluate(`collectPreviewParagraphElements(document.querySelector(".docx-preview-host"))[1].isContentEditable && !collectInlineParagraphEdits().length`), await page.evaluate(`collectPreviewParagraphElements(document.querySelector(".docx-preview-host"))[1].dataset.lock`));
    for (const [i, at] of [[1, 6], [2, 6]]) { await caret(page, i, at); await page.keyboard.type("XY"); }
    await page.waitForTimeout(300);
    const xml = await part(await saveBytes(page));
    check("po pisaniu obok oba znaki dalej w pliku", xml.includes(`w:id="2"/>${sym}</w:r>`) && /w:id="3"\/><\/w:r><w:r>(?:(?!<\/w:r>).)*#<\/w:t>/.test(xml) && xml.includes("SymbolXY") && xml.includes("OsobnoXY"), xml.slice(xml.indexOf("Symbol") - 100, xml.indexOf("Dwa")));
    check("bez błędów strony", !errors.length, errors);
    await context.close();
  }],
  ["własne znaki: pisanie, usuwanie, Cofnij, Ponów, zapis", async () => {
    const { context, page, errors } = await open("edycja", await marksDoc(SET('<w:numFmt w:val="decimal"/><w:numRestart w:val="eachPage"/>')));
    await caret(page, 1, 3); await page.keyboard.type("QQ"); await page.waitForTimeout(300);
    const li = `document.querySelector('ol.dwb-notes > li[data-dwb-note="footnote:4"] p')`;
    await page.evaluate(`placeCaret(${li}, 9999)`); await page.keyboard.type(" WW"); await page.waitForTimeout(300);
    const one = await saveBytes(page); keep("pisanie", one);
    const xml = await part(one);
    check("zapis: customMarkFollows i znaki zostają", [["2", "\\*"], ["4", "†"], ["5", "\\*\\*"]].every(([id, m]) => new RegExp(`<w:footnoteReference (?:w:customMarkFollows="1" w:id="${id}"|w:id="${id}" w:customMarkFollows="1")\\s*/><w:t[^>]*>${m}</w:t></w:r>`).test(xml)), xml.slice(xml.indexOf("Dwa") - 50, xml.indexOf("Szesc")));
    check("zapis: numRestart zostaje", /<w:footnotePr><w:numFmt w:val="decimal"\/><w:numRestart w:val="eachPage"\/><\/w:footnotePr>/.test(xml), xml.slice(-500));
    check("zapis: dopisany tekst i znak w treści przypisu", xml.includes("DwaQQ") && /†<\/w:t><\/w:r><w:r>(?:(?!<\/w:r>).)* a004 sztylet WW/.test(await part(one, "footnotes")), await part(one, "footnotes"));
    // usunięcie: Backspace za znakiem
    await caret(page, 3, 7); await page.keyboard.press("Backspace"); await idle(page);
    check("usunięty †: reszta bez zmian", (await supTexts(page)).join() === "1,*,2,**,3" && (await listLabels(page)).join() === "1,*,2,**,3", [await supTexts(page), await listLabels(page)]);
    await page.keyboard.press("Control+z"); await idle(page);
    check("Cofnij: † wraca z treścią", (await supTexts(page)).join() === MARKS.join() && (await listLabels(page)).join() === MARKS.join(), [await supTexts(page), await listLabels(page)]);
    await page.keyboard.press("Control+Shift+z"); await idle(page);
    check("Ponów: † znika", (await supTexts(page)).join() === "1,*,2,**,3", await supTexts(page));
    // usunięcie zwykłego: numery idą dalej, znaki stoją
    await caret(page, 0, 4); await page.keyboard.press("Backspace"); await idle(page);
    check("usunięty zwykły: *,1,**,2", (await supTexts(page)).join() === "*,1,**,2", await supTexts(page));
    await page.keyboard.press("Control+z"); await idle(page);
    // kopiuj i wklej akapit ze znakiem
    await page.evaluate(`(() => { const ps = collectPreviewParagraphElements(document.querySelector(".docx-preview-host")); focusParagraphAtOffset(1, 0); const s = getSelection(), r = s.getRangeAt(0).cloneRange(); r.selectNodeContents(ps[1]); s.removeAllRanges(); s.addRange(r);
      const dt = new DataTransfer(); document.activeElement.dispatchEvent(new ClipboardEvent("copy", { clipboardData: dt, bubbles: true, cancelable: true })); window.__dt = dt; focusParagraphAtOffset(6, 6);
      document.activeElement.dispatchEvent(new ClipboardEvent("paste", { clipboardData: dt, bubbles: true, cancelable: true })); })()`);
    await idle(page);
    check("wklejka: znak od razu na ekranie", (await supTexts(page)).join() === "1,*,2,**,3,*", await supTexts(page));
    const two = await saveBytes(page); keep("wklejka", two);
    const doc2 = await part(two), fn2 = await part(two, "footnotes");
    const ids = [...doc2.matchAll(/<w:footnoteReference\b[^>]*w:id="(\d+)"/g)].map((m) => m[1]);
    check("wklejka: drugi przypis * ma własną treść i numer w pliku", new Set(ids).size === ids.length && (doc2.match(/customMarkFollows="1"/g) || []).length === 3 && (fn2.match(/a002 gwiazdka/g) || []).length === 2, { ids, n: doc2.match(/customMarkFollows/g)?.length });
    check("strażnik milczy", !(await page.evaluate("window.__dialogs || []")).length, await page.evaluate("window.__dialogs"));
    // ponowne otwarcie
    await load(page, "ponownie", two); await H.settle(page);
    check("po otwarciu: 1, *, 2, **, 3, *", (await supTexts(page)).join() === "1,*,2,**,3,*", await supTexts(page));
    check("po otwarciu: lista", (await listLabels(page)).join() === "1,*,2,**,3,*", await listLabels(page));
    check("bez błędów strony", !errors.length, errors);
    await context.close();
  }],
  ["eachPage z własnymi znakami", async () => {
    const at = { 2: H.ref(1), 5: own(2, T("*")), 6: H.ref(3), 45: own(4, T("*")), 48: H.ref(5), 50: H.ref(6) };
    const { context, page } = await open("razem", await doc(short(110, at), ["a001 x", [T("*"), "a002 x"], "a003 x", [T("*"), "a004 x"], "a005 x", "a006 x"], SET(EACH)));
    const { refs } = await H.noteFacts(page, false);
    check("Edycja: znaki nie liczą się na stronie", labels(refs).join() === "1,*,2,*,1,2" && refs[3][1] > refs[2][1], refs);
    await H.openPrint(page);
    const print = await H.noteFacts(page, true);
    check("wydruk: to samo", JSON.stringify(print.refs) === JSON.stringify(refs), print.refs);
    check("wydruk: lista", (await listLabels(page, ".pp-page-notes > li")).join() === "1,*,2,*,1,2", await listLabels(page, ".pp-page-notes > li"));
    await context.close();
  }],
  ["widok bez stron: błąd i edycja w trakcie liczenia", async () => {
    const phone = await open("blad", await eachPageDoc(), { device: PHONE });
    const { page } = phone;
    await until(async () => (await supTexts(page)).slice(2, 3), ["1"]);
    // układ wydruku stale pada: jedna próba na zmianę treści, nie pętla co 800 ms
    await page.evaluate(`(() => { window.__real = renderDocxPreview; window.__runs = 0; renderDocxPreview = (b, el, o) => { if (!el?.classList.contains("dwb-pp-src")) return __real(b, el, o); __runs++; return Promise.reject(new Error("proba")); }; })()`);
    await caret(page, 0, 3); await page.keyboard.type("Q");
    await page.waitForFunction(() => /** @type {any} */ (window).__runs > 0, null, { timeout: 15000 });
    await page.waitForTimeout(3500); // pętla dałaby tu 4 próby
    check("błąd układu wydruku: jedna próba, bez pętli", await page.evaluate("window.__runs") === 1, await page.evaluate("window.__runs"));
    // potem układ działa, ale pierwszy wynik jest wstrzymany, a w tym czasie dochodzi 46 akapitów
    await page.evaluate(`(() => { window.__runs = 0; renderDocxPreview = async (b, el, o) => { if (el?.classList.contains("dwb-pp-src") && !__runs++) await new Promise((r) => { window.__go = r; }); return __real(b, el, o); }; })()`);
    await caret(page, 0, 3); await page.keyboard.type("Q");
    await page.waitForFunction(() => /** @type {any} */ (window).__go, null, { timeout: 15000 });
    for (let i = 0; i < 46; i++) await page.keyboard.press("Enter");
    await ready(page); await page.waitForTimeout(1500); // zapis akapitów i kolejne przeliczenie trafiają na trwające liczenie
    await page.evaluate("window.__go()");
    const fresh = await phone.context.newPage();
    const want = await printLabels(fresh, await saveBytes(page)), got = await until(() => supTexts(page), want);
    check("edycja w trakcie liczenia: numery dla nowej treści", got.join() === want.join(), { got, want });
    check("edycja w trakcie liczenia: lista", (await listLabels(page)).join() === want.join(), await listLabels(page));
    await page.waitForTimeout(2500);
    check("edycja w trakcie liczenia: jedno świeże przeliczenie", await page.evaluate("window.__runs") === 2, await page.evaluate("window.__runs"));
    check("bez błędów strony", !phone.errors.length, phone.errors);
    await phone.context.close();
  }],
  ["eachPage: inny dokument otwarty w trakcie liczenia", async () => {
    const bytes = await eachPageDoc(), other = await doc(short(60, { 1: H.ref(1), 2: H.ref(2), 3: H.ref(3), 50: H.ref(4) }), ["a001 x", "a002 x", "a003 x", "a004 x"], SET(EACH));
    const { context, page } = await open("pierwszy", bytes, { device: PHONE });
    await page.evaluate(`(() => { const real = renderDocxPreview; let n = 0; renderDocxPreview = async (b, el, o) => { if (el?.classList.contains("dwb-pp-src") && !n++) await new Promise((r) => { window.__go = r; }); return real(b, el, o); }; })()`);
    await caret(page, 0, 3); await page.keyboard.type("Q");
    await page.waitForFunction(() => /** @type {any} */ (window).__go, null, { timeout: 15000 });
    await load(page, "drugi", other);
    await page.waitForTimeout(1500);
    await page.evaluate("window.__go()");
    const got = await until(() => supTexts(page), ["1", "2", "3", "1"]);
    check("drugi dokument ma numery ze swoich stron", got.join() === "1,2,3,1", got);
    await context.close();
  }],
  ["eachPage: wiersz tabeli dzielony między strony", async () => {
    const table = (/** @type {string} */ inner) => `<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="9000"/></w:tblGrid><w:tr>${H.cell(inner).replace("4500", "9000")}</w:tr></w:tbl>`;
    // dolna połowa wiersza i akapit pod tabelą na tej samej stronie; drugi: jedna komórka na trzy strony
    for (const [name, body, n, want] of /** @type {[string, string[], number, string][]} */ ([
      ["na granicy strony", [...short(50, { 1: H.ref(1) }), table(short(20, { 17: H.ref(2) }, "Komorka").join("")), H.para("Pod tabela", H.ref(3))], 3, "0:1,2:1,2:2"],
      ["wyższy niż strona", [table(short(90, { 3: H.ref(1), 40: H.ref(2), 70: H.ref(3), 85: H.ref(4) }, "Komorka").join("")), H.para("Pod tabela")], 4, "0:1,1:1,2:1,2:2"],
    ])) {
      const { context, page, errors } = await open("wiersz", await doc(body, Array.from({ length: n }, (_, i) => `a00${i + 1} x`), SET(EACH)));
      const edit = (await H.noteFacts(page, false)).refs;
      await H.openPrint(page);
      const facts = await H.noteFacts(page, true), print = facts.refs.map((/** @type {any} */ r) => `${r[1]}:${r[2]}`).join();
      check(`wydruk, wiersz ${name}: numery od nowa na stronie`, print === want, { print, edit });
      check(`wydruk, wiersz ${name}: numery na liście jak odnośniki`, n === new Set(facts.nums.map((x) => x[0])).size && facts.nums.every((x) => x[1] === facts.refs.find((r) => r[0] === x[0])?.[2]), facts.nums);
      const state = await H.printState(page);
      check(`wydruk, wiersz ${name}: każdy przypis raz, bez nachodzenia`, !state.bad.length && state.seen.join() === [...new Set(state.seen)].join() && state.seen.length === n, state);
      if (ENGINE === "chromium" && name.startsWith("na")) {
        const { texts } = await H.pdfTokens(browser, page);
        check("PDF, wiersz na granicy strony: 1, 2 na trzeciej stronie", /1\.? a002.*2\.? a003/.test((texts[2] || "").replace(/\s+/g, " ")), texts[2]?.slice(-200));
      }
      check(`wiersz ${name}: bez błędów strony`, !errors.length, errors);
      await context.close();
    }
  }],
  ["eachPage: numer w treści przypisu z własnym znakiem", async () => {
    // znak w tekście bez zmian, a numer z <w:footnoteRef/> w treści zależy od strony: 1 na stronie 1, na stronie 2 znowu 1
    const bytes = await doc(short(60, { 2: H.ref(1), 45: own(2, T("*")) }), ["a001 x", "a002 x"], SET(EACH));
    for (const [name, opts] of /** @type {[string, any][]} */ ([["komputer", {}], ["telefon 390", { device: PHONE }]])) {
      const { context, page } = await open("numer-w-tresci", bytes, { ...opts, edit: false });
      const list = () => listLabels(page);
      check(`${name}: Czytanie`, (await until(list, ["1", "1"])).join() === "1,1" && (await supTexts(page)).join() === "1,*", await list());
      await page.evaluate("appFrame.setReadOnly(false)"); await ready(page);
      check(`${name}: Edycja`, (await until(list, ["1", "1"])).join() === "1,1", await list());
      check(`${name}: nic nie wygląda na zmienione`, await page.evaluate("collectInlineParagraphEdits().length") === 0, "zmiany");
      await H.openPrint(page);
      check(`${name}: wydruk`, (await listLabels(page, ".pp-page-notes > li")).join() === "1,1", await listLabels(page, ".pp-page-notes > li"));
      await context.close();
    }
  }],
  ["eksport: własny znak w osobnym fragmencie i znaki specjalne", async () => {
    const apart = (/** @type {number} */ id, /** @type {string} */ m) => `<w:r>${SUP}<w:footnoteReference w:customMarkFollows="1" w:id="${id}"/></w:r><w:r>${SUP}<w:t>${m}</w:t></w:r>`;
    const all = async (/** @type {any} */ bytes) => {
      const { context, page } = await open("eksport", bytes);
      const out = await page.evaluate(`ensureLazyFeature("export").catch(() => {}).then(() => { const m = buildExportModel(); return { md: exportToMarkdown(m), txt: exportToTxt(m), html: exportToHtmlBody(m) }; })`);
      await context.close();
      return out;
    };
    const a = await all(await doc([H.para("Raz", H.ref(1)), H.para("Osobno", apart(2, "#") + H.run(" reszta")), H.para("Dwa", H.ref(3))], ["a001 x", [T("#"), "a002 x"], "a003 x"]));
    check("TXT: znak raz w tekście i na liście", a.txt.includes("Osobno[#] reszta") && a.txt.includes("[#] a002 x") && a.txt.includes("[2] a003 x"), a.txt);
    check("Markdown: odnośnik i przypis połączone", a.md.includes("Osobno[^#] reszta") && a.md.includes("[^#]: a002 x"), a.md);
    check("HTML: znak raz w tekście i na liście", a.html.includes("Osobno<sup>#</sup> reszta") && a.html.includes("# a002 x"), a.html);
    const b = await all(await doc([H.para("Raz", own(1, T("[1]"))), H.para("Dwa", H.ref(2)), H.para("Koniec")], [[T("[1]"), "a001 x"], "a002 x"]));
    check("Markdown: znak z nawiasem dostaje bezpieczny numer", /Raz\[\^1\]\n/.test(b.md) && /Dwa\[\^2\]\n/.test(b.md) && b.md.includes("[^1]: a001 x") && b.md.includes("[^2]: a002 x"), b.md);
    // pusty przypis nie może wskazać cudzej treści: strona 1 = 1, 2 (pusty), strona 2 = 1; i odwrotnie: pusty jako jedyny powtórzony
    for (const [name, list, want] of /** @type {[string, (string | [string, string])[], number[]][]} */ ([["pusty w środku", ["a001 x", ["", ""], "a003 x"], [1, 3]], ["pusty na drugiej stronie", ["a001 x", "a002 x", ["", ""]], [1, 2]]])) {
      const { md } = await all(await doc(short(60, { 2: H.ref(1), 5: H.ref(2), 45: H.ref(3) }), list, SET(EACH)));
      const refs = [2, 5, 45].map((i) => new RegExp(`Akapit ${i}\\[\\^([^\\]]+)\\]`).exec(md)?.[1]), defs = [...md.matchAll(/^\[\^([^\]]+)\]: a00(\d)/gm)].map((m) => [m[1], +m[2]]);
      check(`Markdown, ${name}: każdy odnośnik ma swój znacznik`, new Set(refs).size === 3 && refs.every(Boolean) && JSON.stringify(defs) === JSON.stringify(want.map((n) => [refs[n - 1], n])), { refs, defs });
    }
  }],
  ["treść przypisu z symbolem: pisanie i zapis", async () => {
    const sym = '<w:sym w:font="Symbol" w:char="F02A"/>';
    const { context, page, errors } = await open("symbol", await doc([H.para("Raz", own(1, sym)), H.para("Dwa", H.ref(2)), H.para("Koniec")], [[sym, "a001 x"], "a002 x"]));
    const p = `document.querySelector('ol.dwb-notes > li[data-dwb-note="footnote:1"] p')`;
    check("treść przypisu da się edytować", await page.evaluate(`${p}.isContentEditable`), "zablokowana");
    await page.evaluate(`placeCaret(${p}, 9999)`); await page.keyboard.type(" WW"); await page.waitForTimeout(300);
    const bytes = await saveBytes(page); keep("symbol", bytes);
    const fn = await part(bytes, "footnotes");
    check("zapis: symbol i dopisany tekst", fn.includes(sym) && fn.includes("a001 x WW") && fn.split(sym).length === 2, fn);
    await load(page, "ponownie", bytes); await H.settle(page);
    check("po otwarciu: treść z symbolem raz", (await page.evaluate(`${p}.textContent`)).replace(/[\uFEFF\s]+/g, " ").trim() === "\uF02A a001 x WW", await page.evaluate(`${p}.textContent`));
    check("bez błędów strony", !errors.length, errors);
    await context.close();
  }],
  ["eksport: powtórzone numery nie mieszają przypisów", async () => {
    const { context, page } = await open("eksport", await eachPageDoc());
    const md = await page.evaluate(`ensureLazyFeature("export").catch(() => {}).then(() => exportToMarkdown(buildExportModel()))`);
    const ids = [...md.matchAll(/^\[\^([^\]]+)\]: a00(\d)/gm)].map((m) => [m[1], m[2]]);
    check("Markdown: każdy przypis ma swój znacznik", ids.length === AT.length && new Set(ids.map((x) => x[0])).size === AT.length && AT.every((a, i) => md.includes(`Akapit ${a}[^${(ids.find((x) => x[1] === String(i)) || [])[0]}]`)), ids);
    await context.close();
  }],
];

(async () => {
  browser = await pw[ENGINE].launch({ headless: true });
  const queue = TESTS.filter(([n]) => !process.env.ONLY || n.includes(process.env.ONLY));
  // trzy scenariusze naraz (osobne konteksty): całość mieści się w minucie
  await Promise.all(Array.from({ length: Number(process.env.JOBS_IN || 3) }, async () => {
    for (let x = queue.shift(); x; x = queue.shift()) { const [name, fn] = x; try { await fn(); } catch (e) { check(name, false, String(e).slice(0, 600)); } }
  }));
  await browser.close();
  if (saved.length && available()) for (const r of validate(saved)) check(`struktura pliku: ${path.basename(r.file)}`, r.ok === true, r.error || r.errors);
  const bad = results.filter((r) => !r).length;
  console.log(`\n[${ENGINE}] ${results.length - bad}/${results.length} OK`);
  process.exit(bad ? 1 : 0);
})();
