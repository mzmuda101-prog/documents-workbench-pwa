// @ts-check
// Strażnik zapisu: plik z nową wadą albo z cichą stratą (pole, obraz, kontrolka…) nie nadpisuje oryginału, a zwykłe zmiany
// człowieka (skasowany obraz, komentarz, akapit, przyjęte poprawki) i wady, które plik miał od początku, zapisują się bez pytania.
// ONLY=słowo — tylko pasujące przypadki, ENGINE=webkit — jedna przeglądarka.
import { readFileSync, readdirSync } from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";
import pw from "playwright";
import "../evaluate-reply.cjs";

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../..");
const SAMPLES = readdirSync(path.join(ROOT, "docs/samples")).filter((n) => n.endsWith(".docx"));
const PHOTO = readFileSync(path.join(ROOT, "docs/testerzy/zdjecie-testowe.jpg")).toString("base64");
const engines = /** @type {("chromium" | "webkit")[]} */ (process.env.ENGINE ? [process.env.ENGINE] : ["chromium", "webkit"]);
const FIELD = (/** @type {string} */ body) => `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ${body} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>`;

// Paczki popsute celowo: [nazwa, kod wady, zmiana w pliku (JS: z = JSZip, edit(część, funkcja))]
const DAMAGED = [
  ["pole bez końca", "FIELD_UNBALANCED", `edit("word/document.xml", (x) => x.replace("</w:p>", '<w:r><w:fldChar w:fldCharType="begin"/></w:r></w:p>'))`],
  ["koniec pola bez początku", "FIELD_UNBALANCED", `edit("word/document.xml", (x) => x.replace("</w:p>", '<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>'))`],
  ["przeniesienie bez końca", "RANGE_UNPAIRED", `edit("word/document.xml", (x) => x.replace("</w:p>", '<w:moveFromRangeStart w:id="900" w:name="m" w:author="a"/></w:p>'))`],
  ["uprawnienie bez początku", "RANGE_UNPAIRED", `edit("word/document.xml", (x) => x.replace("</w:p>", '<w:permEnd w:id="901"/></w:p>'))`],
  ["powiązanie z brakującą częścią", "REL_DANGLING", `edit("word/_rels/document.xml.rels", (x) => x.replace("</Relationships>", '<Relationship Id="rIdX" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/nie-ma.png"/></Relationships>'))`],
  ["powtórzone Id powiązania", "REL_DUP_ID", `edit("word/_rels/document.xml.rels", (x) => x.replace(/<Relationship [^>]*\\/>/, "$&$&"))`],
  ["użyte powiązanie, którego nie ma", "REL_MISSING", `edit("word/document.xml", (x) => x.replace("</w:p>", '<w:hyperlink r:id="rIdBrak" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/></w:p>'))`],
  ["powtórzone id zmian", "REVISION_DUP_ID", `edit("word/document.xml", (x) => x.replace("</w:p>", '<w:ins w:id="7" w:author="a"><w:r><w:t>q</w:t></w:r></w:ins><w:del w:id="7" w:author="a"/></w:p>'))`],
  ["styl, którego nie ma", "STYLE_MISSING", `edit("word/document.xml", (x) => x.replace("</w:p>", '<w:r><w:rPr><w:rStyle w:val="NieMaTakiego"/></w:rPr><w:t>q</w:t></w:r></w:p>'))`],
  ["XML, który się nie czyta", "XML_PARSE", `edit("word/styles.xml", (x) => x.replace("</w:styles>", ""))`],
  ["powtórzony wpis w paczce", "ZIP_DUP", `z.file("word/kopiaA.xml", "<a/>"), z.file("word/kopiaB.xml", "<a/>"), rename("word/kopiaB.xml", "word/kopiaA.xml")`],
  ["wpis różny tylko wielkością liter", "ZIP_DUP", `z.file("word/kopiaA.xml", "<a/>"), z.file("word/kopiaB.xml", "<a/>"), rename("word/kopiaB.xml", "word/KOPIAa.xml")`],
];

const SHELL = `(() => {
  window.__seen = []; window.__answer = null; window.__picked = 0;
  window.__dwbAutoDialog = (d) => { if (d.message === t("guardPickedOriginal")) { __picked++; return true; } if (d.title === t("guardTitle")) { __seen.push(d.message); return typeof __answer === "function" ? __answer() : __answer; } return d.input && window.__name ? __name : true; };
  // plik na „dysku”: written = zapisane bajty, null = nikt go nie ruszył
  window.__disk = (name, bytes) => { const h = { kind: "file", name, written: null, opened: 0, queryPermission: async () => "granted", requestPermission: async () => "granted", isSameEntry: async (o) => o === h,
    getFile: async () => new File([h.written || bytes], name), createWritable: async () => { h.opened++; let b = null; return { write: async (x) => { b = x; }, close: async () => { h.written = b; }, abort: async () => {} }; } }; return h; };
  window.__make = async (name, change) => {
    await ensureDocLibs();
    const z = await JSZip.loadAsync(await (await fetch("docs/samples/" + name)).arrayBuffer()); const names = [];
    const edit = async (part, fn) => { const a = await z.file(part).async("string"), b = fn(a); if (a === b) throw new Error("przykład nic nie zmienił: " + part); z.file(part, b); };
    await change(z, edit, (a, b) => names.push([a, b]));
    const u8 = await z.generateAsync({ type: "uint8array" });
    for (const [a, b] of names) { const from = new TextEncoder().encode(a), to = new TextEncoder().encode(b); for (let i = 0; i < u8.length; i++) if (from.every((c, k) => u8[i + k] === c)) u8.set(to, i); }
    return u8;
  };
  window.__open = async (bytes, name = "umowa.docx") => { window.__seen.length = 0; window.__answer = null; window.__h = __disk(name, bytes); const ok = await ingestFile(new File([bytes], name), { handle: __h }); await dwbOpenDocs._idle(); dwbOpenDocs.list().filter((d) => !d.active).forEach((d) => dwbOpenDocs.closeTab(d.id)); await dwbOpenDocs._idle(); appFrame.setReadOnly(false); return ok; };
  window.__type = async (text = "Dopisane ") => { focusParagraphAtOffset(0, 0); document.execCommand("insertText", false, text); };
  window.__xml = async (bytes) => (await JSZip.loadAsync(bytes)).file("word/document.xml").async("string");
  window.__enter = async () => { document.activeElement.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true, cancelable: true })); await new Promise((r) => setTimeout(r, 600)); };
  // kursor w akapicie, w którym jest pierwszy taki odnośnik
  window.__caretBy = async (tag) => { const d = await getDocumentXmlDom(originalFileBytes); const all = collectParagraphElements(d.documentElement, "all"); focusParagraphAtOffset(all.findIndex((p) => p.getElementsByTagName("w:" + tag).length), 0); };
  // zepsuta operacja: przy następnej zmianie pliku znika coś, czego nikt nie ruszał
  window.__breakNext = (from, to) => { const o = applyEditToXml; window.applyEditToXml = function (...a) { const r = o.apply(this, a); window.applyEditToXml = o; const x = r.xml.replace(from, to); if (x === r.xml) throw new Error("przykład nic nie zepsuł"); return { ...r, xml: x }; }; };
  window.__toasts = [];
  new MutationObserver((l) => l.forEach((m) => m.addedNodes.forEach((n) => n.querySelector && __toasts.push(n.querySelector(".toast-msg")?.textContent)))).observe(document.getElementById("toastContainer"), { childList: true, subtree: true });
})()`;

let failed = 0;
for (const engine of engines) {
  const check = (/** @type {string} */ name, /** @type {boolean} */ ok, /** @type {unknown} */ info = "") => { if (!ok) failed++; console.log(`${ok ? "OK  " : "FAIL"} [${engine}] ${name}${ok ? "" : ` ${JSON.stringify(info)}`}`); };
  const wanted = (/** @type {string} */ name) => !process.env.ONLY || name.includes(process.env.ONLY);
  const browser = await pw[engine].launch();
  const context = await browser.newContext({ serviceWorkers: "block", locale: "pl-PL", viewport: { width: 1280, height: 900 }, acceptDownloads: true });
  await context.addInitScript(() => { sessionStorage.setItem("introPlayed", "true"); });
  const page = await context.newPage();
  page.on("pageerror", (e) => check("bez błędów JavaScriptu", false, e.message));
  const js = (/** @type {string} */ code) => page.evaluate(code);
  const until = async (/** @type {string} */ code) => { for (let i = 0; !(await js(code)); i++) { if (i > 200) throw new Error(`nie doczekano: ${code}`); await page.waitForTimeout(50); } };
  const start = async () => { await page.goto(process.env.APP_URL || "http://127.0.0.1:7823/", { waitUntil: "load" }); await js(SHELL); await js(`(async () => { window.__photo = new File([Uint8Array.from(atob("${PHOTO}"), (c) => c.charCodeAt(0))], "zdjecie.jpg", { type: "image/jpeg" }); })()`); };
  const ready = () => until(`!inlineLocksPending && !!document.querySelector(".docx-edit-root .docx-editable-p")`);
  const open = async (/** @type {string} */ expr, name = "umowa.docx") => { await js(`(async () => __open(await ${expr}, ${JSON.stringify(name)}))()`); await ready(); };
  const sample = (/** @type {string} */ name, change = "") => `__make(${JSON.stringify(name)}, async (z, edit, rename) => { ${change ? `await (${change})` : ""} })`;
  const save = () => js(`(async () => { await saveDocument(); return { seen: __seen.slice(), written: !!__h.written, opened: __h.opened, dirty: !!hasUnsavedChanges, xml: __h.written ? await __xml(__h.written) : "" }; })()`);
  const clean = (/** @type {string} */ name, /** @type {any} */ r) => check(name, r.written && !r.seen.length && !r.dirty, { ...r, xml: r.xml.length });
  const run = async (/** @type {string} */ name, /** @type {() => Promise<void>} */ fn) => { if (!wanted(name)) return; try { await fn(); } catch (e) { check(name, false, String(e)); await start(); } };
  await start();

  // ── zwykły zapis ──
  for (const name of SAMPLES) await run(`zwykły zapis: ${name}`, async () => {
    await open(sample(name), name);
    await js(`__type()`);
    const r = await save();
    clean(`zwykły zapis: ${name}`, r);
    check(`  dopisany tekst jest w pliku: ${name}`, r.xml.includes("Dopisane"));
    const own = await js(`(async () => (await dwbSelfCheck({ bytes: new Uint8Array(await (await fetch("docs/samples/${name}")).arrayBuffer()) })).problems.filter((p) => p.level === "error"))()`);
    check(`  przykład bez wad: ${name}`, !own.filter((/** @type {any} */ p) => name !== "styled-sample.docx" || p.code !== "SPACE_NOT_PRESERVED").length, own); // styled-sample ma swoją starą wadę
  });

  // ── rozpoznawanie wad; wada z otwartego pliku nie blokuje zapisu ──
  for (const [name, code, change] of DAMAGED) await run(`wada: ${name}`, async () => {
    const codes = await js(`(async () => { window.__bad = await ${sample("przewodnik.docx", change)}; return (await dwbSelfCheck({ bytes: __bad })).problems.map((p) => p.code); })()`);
    check(`wada: ${name} → ${code}`, codes.includes(code), codes);
    if (code === "XML_PARSE") return;
    await open("__bad");
    await js(`__type()`);
    clean(`  plik z tą wadą od początku zapisuje się bez pytania: ${name}`, await save());
  });
  await run("wada: powtórzony komentarz", async () => {
    const codes = await js(`(async () => (await dwbSelfCheck({ bytes: await ${sample("review-sample.docx", `edit("word/comments.xml", (x) => x.replace(/<w:comment [\\s\\S]*?<\\/w:comment>/, "$&$&"))`)} })).problems.map((p) => p.code))()`);
    check("wada: powtórzony komentarz → COMMENT_DUP_ID", codes.includes("COMMENT_DUP_ID"), codes);
  });

  // ── świadome zmiany człowieka ──
  // [nazwa, plik, czynność, co ma być widać w zapisanym pliku, klawisze na końcu]
  /** @type {[string, string, string, (xml: string) => boolean, string?][]} */
  const LEGIT = [
    ["wstawiony obraz", "sample.docx", `focusParagraphAtOffset(0, 0); await composeUi.insertImageFile(__photo)`, (x) => x.includes("<w:drawing")],
    ["skasowany obraz", "+obraz", `await applyDocumentEdit({ op: "image", action: "delete", index: 1 })`, (x) => !x.includes("<w:drawing")],
    ["obraz skasowany klawiaturą", "+obraz", `focusParagraphAtOffset(1, 0)`, (x) => !x.includes("<w:drawing"), "Shift+ArrowRight Delete"],
    ["Enter po skasowaniu jedynego obrazu", "+obraz", `focusParagraphAtOffset(1, 0)`, (x) => !x.includes("<w:drawing"), "Shift+ArrowRight Delete Enter"],
    ["Backspace po skasowaniu jedynego obrazu", "+obraz", `focusParagraphAtOffset(1, 0)`, (x) => !x.includes("<w:drawing"), "Shift+ArrowRight Delete Backspace"],
    ["skasowany tekst z przypisem, w którym jest pole", "+pole w przypisie", `__caretBy("footnoteReference")`, (x) => (x.match(/<w:footnoteReference/g) || []).length < __notes, "Home Shift+End X"],
    ["skasowany tekst z komentarzem, w którym jest pole", "+pole w komentarzu", `__caretBy("commentReference")`, (x) => (x.match(/<w:commentReference/g) || []).length < __notes, "Home Shift+End X"],
    ["skasowany akapit z polem", "+pole", `await applyDocumentEdit({ op: "deleteRange", from: 0, to: 1, keep: "last", mergedRuns: [] })`, (x) => !x.includes("fldChar")],
    ["obraz zastąpiony wpisanym tekstem", "+obraz", `focusParagraphAtOffset(1, 0)`, (x) => !x.includes("<w:drawing") && x.includes("<w:t>B</w:t>"), "Shift+ArrowRight B"],
    ["skasowany komentarz", "review-sample.docx", `await applyDocumentEdit({ op: "revisions", action: "removeComments" })`, (x) => !x.includes("commentReference")],
    ["przyjęte wszystkie poprawki", "review-sample.docx", `await applyDocumentEdit({ op: "revisions", action: "accept" })`, (x) => !/<w:(ins|del) /.test(x)],
    ["przyjęte usunięcie tekstu z komentarzem", "+usunięty komentarz", `await applyDocumentEdit({ op: "revisions", action: "accept" })`, (x) => !/comment(Range|Reference)/.test(x)],
    ["odrzucone wszystkie poprawki", "review-sample.docx", `await applyDocumentEdit({ op: "revisions", action: "reject" })`, (x) => !/<w:(ins|del) /.test(x)],
    ["tabela", "sample.docx", `focusParagraphAtOffset(0, 0); await composeUi.insertTable(2, 2)`, (x) => x.includes("<w:tbl")],
    ["przypis", "sample.docx", `focusParagraphAtOffset(0, 0); await composeUi.insertNote("footnote")`, (x) => x.includes("footnoteReference")],
    ["spis treści", "headings-sample.docx", `focusParagraphAtOffset(0, 0); await composeUi.insertToc()`, (x) => /TOC /.test(x)],
    ["zamień wszystko", "forms-sample.docx", `await applyDocumentEdit({ op: "replace", find: "a", replace: "Q", all: true })`, (x) => x.includes("Q")],
    ["podział akapitu z obrazem", "+obraz", `focusParagraphAtOffset(1, 0); await __enter()`, (x) => x.includes("<w:drawing")],
  ];
  const withField = sample("sample.docx", `edit("word/document.xml", (x) => x.replace("</w:p>", '${FIELD("PAGE")}</w:p>'))`);
  let __notes = 0;
  const IN_NOTE = (/** @type {string} */ part) => `edit("word/${part}.xml", (x) => x.replace(/(<w:${part.slice(0, -1)} (?![^>]*w:type)[\\s\\S]*?)<\\/w:p>/g, '$1${FIELD("ADDIN ZOTERO_ITEM")}</w:p>'))`;
  for (const [name, file, code, expect, key] of LEGIT) await run(`na życzenie: ${name}`, async () => {
    if (/pole w (przypisie|komentarzu)/.test(file)) {
      const [src, part, ref] = file.includes("przypisie") ? ["notes-sample.docx", "footnotes", "footnoteReference"] : ["review-sample.docx", "comments", "commentReference"];
      await open(sample(src, IN_NOTE(part)));
      __notes = await js(`getDocumentXmlString(originalFileBytes).then((x) => (x.match(/<w:${ref}/g) || []).length)`);
    } else await open(file === "+pole" ? withField : file === "+usunięty komentarz" ? sample("review-sample.docx", `edit("word/document.xml", (x) => x.replace(/<w:r>(?:(?!<\\/w:r>)[\\s\\S])*<w:commentReference [^>]*>(?:(?!<\\/w:r>)[\\s\\S])*<\\/w:r>/g, '<w:del w:id="950" w:author="a">$&</w:del>'))`) : sample(file === "+obraz" ? "sample.docx" : file));
    if (file === "+obraz") {
      await js(`(async () => { focusParagraphAtOffset(0, 0); await composeUi.insertImageFile(__photo); await saveDocument(); __h.written = null; })()`);
      await ready();
    }
    await js(`(async () => { ${code}; })()`);
    for (const k of key ? key.split(" ") : []) await page.keyboard.press(k);
    const r = await save();
    clean(`na życzenie: ${name}`, r);
    check(`  skutek jest w pliku: ${name}`, expect(r.xml), r.xml.slice(r.xml.indexOf("<w:body>"), r.xml.indexOf("<w:body>") + 1500));
  });

  // ── liczba akapitów w podglądzie i w pliku różna z natury pliku ──
  const TABLE = (/** @type {string} */ row) => `<w:tbl><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid>${row}</w:tbl>`;
  const ROW = `<w:sdt><w:sdtContent><w:tr><w:tc><w:p><w:r><w:t>wiersz</w:t></w:r></w:p></w:tc></w:tr></w:sdtContent></w:sdt>`;
  const BOX = `<w:p><w:r><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="wps"><w:t>x</w:t></mc:Choice><mc:Fallback><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml"><v:textbox><w:txbxContent><w:p><w:r><w:t>a</w:t></w:r></w:p><w:p/></w:txbxContent></v:textbox></v:shape></w:pict></mc:Fallback></mc:AlternateContent></w:r></w:p>`;
  for (const [name, xml] of [["wiersz tabeli w kontrolce", TABLE(ROW)], ["pole tekstowe ze starego Worda", BOX]]) await run(`akapity: ${name}`, async () => {
    await open(sample("sample.docx", `edit("word/document.xml", (x) => x.replace(/<w:sectPr/, ${JSON.stringify(xml).replaceAll("`", "")} + "<w:sectPr"))`));
    const gap = await js(`(async () => { const d = await getDocumentXmlDom(originalFileBytes); return [await dwbGuard._gap(), collectPreviewParagraphElements(docCanvasEl.querySelector(".docx-preview-host")).length - collectParagraphElements(d.documentElement, "all").length]; })()`);
    check(`akapity: różnica policzona przy otwarciu: ${name}`, gap[0] !== 0 && gap[0] === gap[1], gap);
    await js(`applyDocumentEdit({ op: "replace", find: "dokument", replace: "plik", all: true })`);
    clean(`  zapisuje się bez pytania: ${name}`, await save());
  });
  await run("akapity: przybył akapit, którego nie widać", async () => {
    await open(sample("sample.docx"));
    await js(`(() => { __type("Umowa "); __breakNext("</w:p>", "</w:p><w:p/>"); })()`);
    const r = await save();
    check("akapity: akapit, którego nie widać na ekranie, wstrzymuje zapis", !r.written && r.seen.length === 1, { ...r, xml: 0 });
  });

  // ── cicha strata: aplikacja gubi coś, czego nikt nie ruszał ──
  const lossy = async () => {
    await open(sample("sample.docx", `edit("word/document.xml", (x) => x.replace("</w:p>", '${FIELD("PAGE")}</w:p>'))`));
    await js(`__breakNext(/<w:r>(<w:rPr>.*?<\\/w:rPr>)?<w:fldChar[\\s\\S]*fldCharType="end"\\/><\\/w:r>/, "")`);
    await js(`applyDocumentEdit({ op: "replace", find: "a", replace: "Q", all: true })`);
  };
  await run("strata: anuluj", async () => {
    await lossy();
    const r = await save();
    check("strata: oryginał nietknięty, pytanie z nazwą straty", !r.written && !r.opened && r.dirty && r.seen.length === 1 && /pola \(1\)/.test(r.seen[0]), { ...r, xml: 0 });
    const again = await save();
    check("  po Anuluj następny zapis pyta znowu", !again.written && again.seen.length === 2, { ...again, xml: 0 });
    await js(`dwbUndo.undo()`);
    await until(`!dwbUndo.isBusy()`);
    await js(`__seen.length = 0`);
    await js(`__type()`);
    clean("  po Cofnij zapis idzie bez pytania", await save());
  });
  await run("strata: zapisz mimo to", async () => {
    await lossy();
    await js(`__answer = "anyway"`);
    const r = await save();
    check("strata: „Zapisz mimo to” zapisuje oryginał", r.written && !r.dirty && r.seen.length === 1, { ...r, xml: 0 });
    await js(`__type()`);
    const next = await save();
    check("  następny zapis nie pyta o to samo", next.seen.length === 1 && next.xml.includes("Dopisane"), { ...next, xml: 0 });
  });
  await run("strata: kopia", async () => {
    await lossy();
    await js(`(() => { __answer = "copy"; window.__copy = __disk("umowa_kopia.docx", new Uint8Array()); window.showSaveFilePicker = async (o) => { window.__suggested = o.suggestedName; return __copy; }; })()`);
    const r = await save();
    const c = await js(`({ copy: !!__copy.written, suggested: __suggested, name: currentFileName, handle: fileHandle === __copy, dirty: !!hasUnsavedChanges })`);
    check("strata: kopia pod nową nazwą, oryginał nietknięty", !r.written && c.copy && c.suggested === "umowa_kopia.docx" && c.name === "umowa_kopia.docx" && c.handle && !c.dirty, { ...r, xml: 0, c });
    await js(`delete window.showSaveFilePicker`);
  });
  await run("strata: kopia wskazuje oryginał", async () => {
    await lossy();
    // przeglądarka czyści istniejący plik już przy wyborze; drugi wybór to inny plik
    await js(`(async () => { __answer = "copy"; __picked = 0; window.__orig = new Uint8Array(await (await __h.getFile()).arrayBuffer()); window.__copy = __disk("umowa.docx", new Uint8Array()); let n = 0;
      window.showSaveFilePicker = async () => { if (n++) return __copy; __h.written = new Uint8Array(); return __h; }; })()`);
    await js(`saveDocument()`);
    const c = await js(`(async () => { const now = new Uint8Array(await (await __h.getFile()).arrayBuffer()); return { same: now.length === __orig.length && now.every((b, i) => b === __orig[i]), asked: __picked, copy: !!__copy.written?.length, handle: fileHandle === __copy }; })()`);
    check("strata: wskazany oryginał odzyskuje swoją treść, kopia idzie gdzie indziej (nazwa może być ta sama)", c.same && c.asked === 1 && c.copy && c.handle, c);
    await js(`delete window.showSaveFilePicker`);
  });
  await run("okno zapisu zawiodło", async () => {
    await open(sample("sample.docx"));
    await js(`(() => { window.showSaveFilePicker = async () => { throw new DOMException("celowo", "SecurityError"); }; return __type(); })()`);
    await Promise.all([page.waitForEvent("download"), js(`saveDocumentAs()`)]);
    check("po pobraniu zamiast okna zapisu „Zapisz” nie wraca do oryginału", await js(`fileHandle === null && !__h.written`));
    await js(`delete window.showSaveFilePicker`);
  });
  await run("strata: dokument zmienił się przy pytaniu", async () => {
    await lossy();
    await js(`__answer = () => { dwbDocSerial++; return "anyway"; }`);
    const r = await save();
    check("strata: odpowiedź po zmianie dokumentu niczego nie zapisuje", !r.written && r.seen.length === 1, { ...r, xml: 0 });
  });
  await run("strata: kopia przez pobranie", async () => {
    await lossy();
    await js(`(() => { __answer = "copy"; window.showSaveFilePicker = undefined; })()`);
    const [d, r] = await Promise.all([page.waitForEvent("download"), save()]);
    check("strata: kopia przez pobranie (iPhone, Safari)", !r.written && d.suggestedFilename() === "umowa_kopia.docx" && await js(`fileHandle === null`), { ...r, xml: 0, name: d.suggestedFilename() });
  });
  await run("strata: zapisz jako", async () => {
    await lossy();
    await js(`(() => { window.showSaveFilePicker = undefined; __toasts.length = 0; })()`);
    const [d] = await Promise.all([page.waitForEvent("download"), js(`saveDocumentAs()`)]);
    check("„Zapisz jako” zapisuje nowy plik i mówi, czego brakuje", !!d && (await js(`__toasts.some((x) => x.includes("pola (1)"))`)) && !(await js(`__h.written`)), await js(`__toasts`));
  });
  await run("strata: karty", async () => {
    await lossy();
    await js(`window.__first = __h`);
    await js(`(async () => { const b = new Uint8Array(await (await fetch("docs/samples/headings-sample.docx")).arrayBuffer()); await openDocumentFiles([{ file: new File([b], "drugi.docx"), handle: __disk("drugi.docx", b) }]); await dwbOpenDocs._idle(); })()`);
    await until(`currentFileName === "drugi.docx" && !inlineLocksPending`);
    await js(`(async () => { appFrame.setReadOnly(false); })()`);
    await ready();
    await js(`(async () => { window.__h = fileHandle; await __type(); })()`);
    clean("druga karta zapisuje się bez pytania", await save());
    await js(`dwbOpenDocs.switchTo(dwbOpenDocs.list().find((d) => !d.active).id)`);
    await js(`(async () => { await dwbOpenDocs._idle(); window.__h = __first; })()`);
    await until(`!inlineLocksPending`);
    const r = await save();
    check("strata pamięta się po przełączeniu karty", !r.written && r.seen.length === 1, { ...r, xml: 0 });
  });

  // ── nowa wada i tekst inny niż na ekranie ──
  await run("nowa wada", async () => {
    await open(sample("sample.docx"));
    await js(`__breakNext("</w:p>", '<w:r><w:fldChar w:fldCharType="begin"/></w:r></w:p>')`);
    await js(`applyDocumentEdit({ op: "replace", find: "a", replace: "Q", all: true })`);
    const r = await save();
    check("nowa wada (pole bez końca) wstrzymuje zapis", !r.written && /Word mógłby nie otworzyć/.test(r.seen[0] || ""), { ...r, xml: 0 });
  });
  await run("nowa wada przy wielu starych", async () => {
    await open(sample("sample.docx", `edit("word/document.xml", (x) => x.replace("</w:p>", Array.from({ length: 70 }, (_, i) => '<w:commentRangeStart w:id="' + (500 + i) + '"/>').join("") + "</w:p>"))`));
    await js(`__type()`);
    clean("70 starych wad nie wstrzymuje zapisu", await save());
    await js(`(() => { __h.written = null; __breakNext("</w:pPr>", '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="999"/></w:numPr></w:pPr>'); })()`);
    await js(`applyDocumentEdit({ op: "replace", find: "a", replace: "Q", all: true })`);
    const r = await save();
    check("nowa wada obok 70 starych wstrzymuje zapis", !r.written && r.seen.length === 1, { ...r, xml: 0 });
  });
  await run("cofnij po zapisie", async () => {
    await open(sample("sample.docx", `edit("word/document.xml", (x) => x.replace("</w:p>", '<w:r><w:fldChar w:fldCharType="begin"/></w:r></w:p>'))`));
    await js(`applyDocumentEdit({ op: "deleteRange", from: 0, to: 1, keep: "last", mergedRuns: [] })`);
    clean("plik bez akapitu ze starą wadą", await save());
    await js(`(() => { __h.written = null; dwbUndo.undo(); })()`);
    await until(`!dwbUndo.isBusy()`);
    const r = await save();
    check("Cofnij przywraca starą wadę, a zapis idzie bez pytania", r.written && !r.seen.length && r.xml.includes("fldChar"), { ...r, xml: 0 });
  });
  await run("liczba komentarzy", async () => {
    const n = await js(`(async () => { const count = async (b) => (await buildPatchedDocx(b, [{ op: "revisions", action: "removeComments" }])).changeCount;
      return [await count(await ${sample("review-sample.docx")}), await count(await ${sample("review-sample.docx", `edit("word/header1.xml", (x) => x.replace("</w:p>", '<w:commentRangeStart w:id="77"/></w:p>'))`)})]; })()`);
    check("resztka zakresu nie zawyża liczby usuniętych komentarzy", n[0] > 0 && n[0] === n[1], n);
  });
  await run("tekst inny", async () => {
    await open(sample("sample.docx"));
    await js(`(() => { __type("Umowa najmu "); __breakNext("Umowa najmu ", "Umowa "); })()`);
    const r = await save();
    check("tekst w pliku inny niż na ekranie wstrzymuje zapis", !r.written && /różniłby się/.test(r.seen[0] || ""), { ...r, xml: 0 });
  });
  await run("awaria strażnika", async () => {
    await open(sample("sample.docx"));
    await js(`(() => { __type(); const o = window.dwbSelfCheck; window.dwbSelfCheck = async () => { window.dwbSelfCheck = o; throw new Error("celowo"); }; })()`);
    clean("awaria samego strażnika nie zatrzymuje zapisu", await save());
  });
  await browser.close();
}
process.exit(failed ? 1 : 0);
