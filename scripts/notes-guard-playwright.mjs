// @ts-check
// Przypisy dolne i końcowe: strażnik zapisu widzi przypis zgubiony po cichu, a zwykłe czynności nie budzą go nigdy; wklejka
// z innego dokumentu zostawia sam tekst i komunikat, a w tym samym dokumencie przenosi przypis z jego treścią.
// SEEDS=1,7 — ziarna losowych czynności, STEPS=40, ENGINE=webkit, DEVICE=telefon, ONLY=słowo, SHOTS=folder — zrzuty komunikatu,
// SAVED=folder — zapisane pliki (dla scripts/ooxml-validate.js).
import { writeFileSync } from "node:fs";
import JSZip from "jszip";
import { sample, suite } from "./bez-strat-helpers.mjs";

const SEEDS = (process.env.SEEDS || "1,2").split(",").map(Number);
const STEPS = Number(process.env.STEPS || 24);

/** notes-sample z komentarzem na akapicie z odnośnikami i/lub z własną treścią przypisów (słowo TAG) */
async function notesFile({ comment = -1, tag = "" }) {
  const z = await JSZip.loadAsync(sample("notes-sample.docx"));
  const edit = async (/** @type {string} */ part, /** @type {(x: string) => string} */ fn) => { const a = await /** @type {any} */ (z.file(part)).async("string"), b = fn(a); if (a === b) throw new Error(`nic nie zmieniono: ${part}`); z.file(part, b); };
  if (tag) for (const part of ["word/footnotes.xml", "word/endnotes.xml", "word/document.xml"]) await edit(part, (x) => x.replace(/(<w:t xml:space="preserve">)(?=[^<]*\p{L})/gu, `$1${tag} `));
  if (comment >= 0) {
    let i = -1;
    await edit("word/document.xml", (x) => x.replace(/<w:p>[\s\S]*?<\/w:p>/g, (p) => (++i !== comment ? p : p.replace(/^(<w:p>(?:<w:pPr>[\s\S]*?<\/w:pPr>)?)([\s\S]*)<\/w:p>$/, '$1<w:commentRangeStart w:id="0"/>$2<w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r></w:p>'))));
    z.file("word/comments.xml", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:comment w:id="0" w:author="Anna" w:date="2026-01-01T10:00:00Z" w:initials="A"><w:p><w:r><w:t>Komentarz Anny</w:t></w:r></w:p></w:comment></w:comments>');
    await edit("[Content_Types].xml", (x) => x.replace("</Types>", '<Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/></Types>'));
    await edit("word/_rels/document.xml.rels", (x) => x.replace("</Relationships>", '<Relationship Id="rIdKom" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/></Relationships>'));
  }
  return z.generateAsync({ type: "nodebuffer" });
}

const SHELL = `(() => {
  const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
  const read = async (bytes) => {
    const z = await JSZip.loadAsync(bytes), dom = async (n) => (z.file(n) ? new DOMParser().parseFromString(await z.file(n).async("string"), "application/xml") : null);
    const doc = await dom("word/document.xml"), out = { bad: [] };
    for (const kind of ["footnote", "endnote"]) {
      const part = await dom("word/" + kind + "s.xml");
      const notes = new Map([...(part?.getElementsByTagNameNS(W, kind) || [])].filter((n) => !n.getAttributeNS(W, "type")).map((n) => [n.getAttributeNS(W, "id"), n]));
      const refs = [...doc.getElementsByTagNameNS(W, kind + "Reference")].map((r) => r.getAttributeNS(W, "id"));
      if (new Set(refs).size !== refs.length || refs.some((id) => !notes.has(id)) || notes.size !== refs.length) out.bad.push(kind + ": numery " + refs + ", treści " + [...notes.keys()]);
      out[kind] = refs.map((id) => (notes.get(id)?.textContent || "BRAK").trim());
      out[kind + "Xml"] = refs.map((id) => (notes.get(id) ? new XMLSerializer().serializeToString(notes.get(id)) : ""));
    }
    out.comments = doc.getElementsByTagNameNS(W, "commentReference").length;
    out.text = [...doc.getElementsByTagNameNS(W, "p")].map((p) => [...p.getElementsByTagNameNS(W, "t")].map((x) => x.textContent).join("")).join("\\n");
    out.bad.push(...(await dwbSelfCheck({ bytes })).problems.filter((p) => p.level === "error").map((p) => p.code + " " + p.msg));
    return out;
  };
  window.__notes = async () => read(await buildDocumentForSave());
  window.__save = async () => { window.__alarms = []; const h = window.__h = __disk(currentFileName, originalFileBytes); fileHandle = h; await saveDocument(); return { alarms: __alarms.slice(), written: !!h.written, ...(h.written ? await read(h.written) : {}) }; };
  // zepsuta czynność: przy najbliższej zmianie pliku znika odnośnik, którego nikt nie ruszał
  window.__loseNext = (kind) => {
    const build = buildPatchedDocx, apply = applyEditToXml, re = new RegExp("<w:r>(?:(?!</w:r>)[\\\\s\\\\S])*<w:" + kind + "Reference[^>]*/></w:r>");
    window.buildPatchedDocx = async function (...x) {
      window.applyEditToXml = function (...y) { const r = apply.apply(this, y); if (!re.test(r.xml)) throw new Error("nic nie zgubiono"); return { ...r, xml: r.xml.replace(re, "") }; };
      try { return await build.apply(this, x); } finally { window.applyEditToXml = apply; window.buildPatchedDocx = build; }
    };
  };
  window.__paras = () => collectPreviewParagraphElements(docCanvasEl.querySelector(".docx-preview-host"));
  window.__pick = (a, b = a) => { const p = __paras(), r = document.createRange(); docEditRoot().focus({ preventScroll: true }); r.setStart(p[a], 0); r.setEnd(p[b], p[b].childNodes.length); getSelection().removeAllRanges(); getSelection().addRange(r); };
  window.__withRef = (kind) => { const s = docCanvasEl.querySelector('article sup[data-dwb-note^="' + (kind || "") + '"]'); return s ? __paras().indexOf(s.closest("p")) : -1; };
  window.__copy = (type = "copy") => { window.__dt = new DataTransfer(); document.activeElement.dispatchEvent(new ClipboardEvent(type, { clipboardData: __dt, bubbles: true, cancelable: true })); };
  // only: schowek z przycisku „Wklej” zna tylko tekst i HTML
  window.__paste = (only) => { let dt = __dt; if (only) { dt = new DataTransfer(); for (const x of only) if (__dt.getData(x)) dt.setData(x, __dt.getData(x)); } document.activeElement.dispatchEvent(new ClipboardEvent("paste", { clipboardData: dt, bubbles: true, cancelable: true })); };
})()`;

await suite("straznik-przypisy", async ({ engine, device, page, js, until, idle, pick, ready, edit, type, undoKey, tab, test }) => {
  const calm = async () => { await page.waitForTimeout(520); await idle(); await page.waitForTimeout(60); await idle(); }; // przypis bez odnośnika znika po 450 ms
  const open = async (/** @type {string} */ name, /** @type {any} */ file = sample("notes-sample.docx")) => { await pick(name, file); await ready(name); await js(SHELL); await edit(); };
  let nr = 0;
  const save = async () => {
    await idle();
    const r = await js(`__save()`);
    if (process.env.SAVED && r.written) writeFileSync(`${process.env.SAVED}/${engine}-${device}-${++nr}.docx`, Buffer.from(await js(`(() => { let s = ""; new Uint8Array(__h.written).forEach((x) => { s += String.fromCharCode(x); }); return btoa(s); })()`), "base64"));
    return r;
  };
  const quiet = (/** @type {any} */ r) => r.written && !r.alarms.length && !r.bad.length;

  // ── 1. zgubiony przypis ──
  const names = { footnote: /przypisy dolne \(1\)/, endnote: /przypisy końcowe \(1\)/ };
  for (const kind of /** @type {("footnote" | "endnote")[]} */ (["footnote", "endnote"])) {
    for (const [how, go] of [
      ["przy zapisie wpisanego tekstu", async () => { await type("Dopisane "); await js(`__loseNext("${kind}")`); }],
      ["przy zamianie tekstu", async () => { await js(`__loseNext("${kind}")`); await js(`applyDocumentEdit({ op: "replace", find: "zwykły", replace: "inny", all: true })`); }],
      ["przy pisaniu w treści przypisu", async () => { await js(`(() => { const p = dwbNotes.paras("footnote:1")[0]; placeCaret(p, 5); })()`); await type("abc"); await js(`focusParagraphAtOffset(3, 0)`); await type("x"); await js(`__loseNext("${kind}")`); }],
    ]) await test(`strata: ${kind} ${how} wstrzymuje zapis`, async () => {
      await open("umowa.docx");
      await /** @type {any} */ (go)();
      const r = await save();
      return [!r.written && r.alarms.length === 1 && names[kind].test(r.alarms[0]), { ...r, footnoteXml: 0, endnoteXml: 0 }];
    });
  }

  // ── 2. zwykłe czynności, jedna po drugiej, każda z zapisem ──
  /** @type {[string, () => Promise<void>, [number, number]][]} [czynność, kroki, ile ma być przypisów dolnych i końcowych] */
  const LEGIT = [
    ["skasowany numer (Backspace)", async () => { await js(`(() => { const p = __paras()[1], s = p.querySelector("sup[data-dwb-note]").closest("[data-cm-kind='note']"); docEditRoot().focus(); getSelection().collapse(p, [...p.childNodes].indexOf(s) + 1); })()`); await page.keyboard.press("Backspace"); }, [2, 1]],
    ["skasowany akapit z przypisami", async () => { await js(`__pick(5)`); await page.keyboard.press("Delete"); }, [2, 0]],
    ["skasowane kilka akapitów", async () => { await js(`__pick(1, 2)`); await page.keyboard.press("Delete"); }, [1, 1]],
    ["tekst wpisany w miejsce akapitu z przypisem", async () => { await js(`__pick(1)`); await page.keyboard.type("Q"); }, [2, 1]],
    ["wycięty i niewklejony", async () => { await js(`(() => { __pick(1); __copy("cut"); })()`); }, [2, 1]],
    ["wycięty i wklejony gdzie indziej", async () => { await js(`(() => { __pick(1); __copy("cut"); })()`); await calm(); await js(`(() => { focusParagraphAtOffset(2, 3); __paste(); })()`); }, [3, 1]],
    ["skopiowany i wklejony", async () => { await js(`(() => { __pick(5); __copy(); focusParagraphAtOffset(3, 5); __paste(); })()`); }, [4, 2]],
    ["skasowany i cofnięty", async () => { await js(`__pick(5)`); await page.keyboard.press("Delete"); await calm(); await undoKey(); }, [3, 1]],
    ["skasowany, cofnięty i ponowiony", async () => { await js(`__pick(5)`); await page.keyboard.press("Delete"); await calm(); await undoKey(); await calm(); await undoKey(true); }, [2, 0]],
    ["nowy przypis dolny i końcowy", async () => { await js(`(async () => { focusParagraphAtOffset(3, 4); await composeUi.insertNote("footnote"); })()`); await calm(); await type("nowy"); await js(`(async () => { focusParagraphAtOffset(3, 1); await composeUi.insertNote("endnote"); })()`); }, [4, 2]],
    ["Enter i Backspace obok numeru", async () => { await js(`focusParagraphAtOffset(1, 4)`); await page.keyboard.press("Enter"); await calm(); await page.keyboard.press("Backspace"); }, [3, 1]],
  ];
  for (const [name, go, [f, e]] of LEGIT) await test(`bez alarmu: ${name}`, async () => {
    await open("umowa.docx");
    const before = await js(`__notes()`);
    await go(); await calm();
    const r = await save();
    const locked = before.footnoteXml.find((/** @type {string} */ x) => x.includes("<w:tbl>"));
    const same = !r.footnote?.some((/** @type {string} */ x) => x.includes("Kody finansowania")) || r.footnoteXml.includes(locked);
    return [quiet(r) && r.footnote.length === f && r.endnote.length === e && same, { same, ...r, footnoteXml: 0, endnoteXml: 0 }];
  });

  // przypis, którego treść zniknęła już z pliku (zapis po Wytnij, skasowany oryginał), wraca z wklejką; nowy przypis nie zajmuje jego numeru
  for (const [name, away] of /** @type {[string, () => Promise<void>][]} */ ([
    ["Wytnij, zapis, Wklej", async () => { await js(`(() => { __pick(1); __copy("cut"); })()`); await calm(); await save(); }],
    ["Kopiuj, skasowany oryginał, Wklej", async () => { await js(`(() => { __pick(1); __copy(); })()`); await page.keyboard.press("Delete"); await calm(); }],
  ])) for (const extra of [false, true]) await test(`ten sam dokument: ${name}${extra ? " (w międzyczasie nowy przypis)" : ""}`, async () => {
    await open("umowa.docx");
    if (extra) await js(`(async () => { __pick(5); })()`), await page.keyboard.press("Delete"), await calm(); // zostają numery 1 i 2
    if (extra) await js(`(async () => { focusParagraphAtOffset(3, 4); await composeUi.insertNote("footnote"); })()`), await calm(), await type("trzeci"), await calm();
    if (extra) await js(`__pick(3)`);
    if (extra) await js(`__copy("cut")`), await calm(), await save(), await js(`(async () => { focusParagraphAtOffset(2, 4); await composeUi.insertNote("footnote"); })()`), await calm(), await type("czwarty"), await js(`focusParagraphAtOffset(5, 0)`);
    else { await away(); await js(`focusParagraphAtOffset(${/Kopiuj/.test(name) ? 3 : 2}, 5)`); }
    await calm();
    await js(`__paste()`); await calm();
    const r = await save();
    const want = extra ? ["Brak", "trzeci", "czwarty", "Jeżeli"] : ["Brak", "Jeżeli", "Kody"];
    return [quiet(r) && r.footnote.length === want.length && want.every((w) => r.footnote.filter((/** @type {string} */ x) => x.startsWith(w)).length === 1), { ...r, footnoteXml: 0, endnoteXml: 0 }];
  });

  // ── 3. wklejka z innego dokumentu ──
  const src = await notesFile({ comment: 1, tag: "OBCY" });
  const src5 = await notesFile({ comment: 5, tag: "OBCY" });
  /** @type {[string, any, [number, number], string[] | null, boolean][]} [nazwa, plik, akapity, co jest w schowku, z komentarzem] */
  const CROSS = [
    ["akapit z przypisem", await notesFile({ tag: "OBCY" }), [1, 1], null, false],
    ["kilka akapitów", await notesFile({ tag: "OBCY" }), [1, 2], null, false],
    ["komentarz i przypis naraz", src, [1, 1], null, true],
    ["komentarz, przypis dolny i końcowy", src5, [5, 5], null, true],
    ["kilka akapitów z komentarzem", src, [0, 3], null, true],
    ["schowek z przycisku Wklej", src, [1, 1], ["text/html", "text/plain"], true],
  ];
  for (const [name, file, [a, b], only, comment] of CROSS) for (const cut of only || device === "telefon" ? [false] : [false, true]) for (const into of device === "telefon" || cut ? ["notes-sample.docx"] : ["notes-sample.docx", "sample.docx"]) await test(`z innego dokumentu: ${name}${cut ? ", wycięte" : ""} → ${into}`, async () => {
    await open("obcy.docx", file);
    const wanted = await js(`(() => { __pick(${a}, ${b}); return __paras().slice(${a}, ${b + 1}).map((p) => { const c = p.cloneNode(true); c.querySelectorAll("sup[data-dwb-note]").forEach((x) => x.remove()); return c.textContent.replace(/[\\s\\uFEFF]+/g, ""); }); })()`);
    await js(`__copy(${cut ? '"cut"' : ""})`);
    await calm();
    await open("moj.docx", sample(into));
    const before = await js(`__notes()`);
    await js(`(() => { __toasts.length = 0; focusParagraphAtOffset(${into === "sample.docx" ? 1 : 3}, 3); __paste(${JSON.stringify(only)}); })()`);
    await calm();
    const toasts = await js(`__toasts.slice()`);
    if (process.env.SHOTS && into === "notes-sample.docx" && name === "komentarz i przypis naraz" && !cut) await page.screenshot({ path: `${process.env.SHOTS}/wklejka-${engine}-${device}.png` });
    const r = await save();
    const flat = r.text?.replace(/\s+/g, "") || "";
    const said = toasts.filter((/** @type {string} */ x) => /z innego dokumentu/.test(x) && /przypis/.test(x) && /komentarz/.test(x) === comment);
    const ok = quiet(r) && r.comments === before.comments && ["footnoteXml", "endnoteXml"].every((k) => JSON.stringify(r[k]) === JSON.stringify(before[k])) && wanted.every((/** @type {string} */ w) => flat.includes(w)) && said.length === 1;
    return [ok, { toasts, wanted, ...r, footnoteXml: 0, endnoteXml: 0 }];
  });
  await test("z innego dokumentu: komunikat po angielsku", async () => {
    await open("obcy.docx", src);
    await js(`(() => { __pick(1); __copy(); })()`);
    await open("moj.docx");
    await js(`(() => { currentLang = "en"; focusParagraphAtOffset(3, 3); __toasts.length = 0; __paste(); })()`); await calm();
    const toasts = await js(`__toasts.slice()`);
    if (process.env.SHOTS) await page.screenshot({ path: `${process.env.SHOTS}/wklejka-en-${engine}-${device}.png` });
    return [toasts.some((/** @type {string} */ x) => /from another document/.test(x) && /notes/i.test(x) && /comments/.test(x)), toasts];
  });
  await test("tekst z innego dokumentu bez przypisów wkleja się bez komunikatu", async () => {
    await open("obcy.docx", src);
    await js(`(() => { __pick(3); __copy(); })()`);
    await open("moj.docx");
    await js(`(() => { focusParagraphAtOffset(3, 3); __toasts.length = 0; __paste(); })()`); await calm();
    const r = await save();
    return [quiet(r) && !(await js(`__toasts.some((x) => /innego dokumentu/.test(x))`)) && /OBCY Akapit bez przypisu/.test(r.text), { t: await js(`__toasts`), ...r, footnoteXml: 0, endnoteXml: 0 }];
  });
  await test("ten sam dokument: komentarz i przypis naraz dalej przenoszą się razem", async () => {
    await open("umowa.docx", src);
    await js(`(() => { __pick(1); __copy("cut"); })()`); await calm();
    await js(`(() => { focusParagraphAtOffset(2, 0); __paste(); })()`); await calm();
    const r = await save();
    return [quiet(r) && r.comments === 1 && r.footnote.length === 3 && !(await js(`__toasts.some((x) => /innego dokumentu/.test(x))`)), { ...r, footnoteXml: 0, endnoteXml: 0 }];
  });
  await test("komentarz z przypisem wklejony w treść przypisu nie tworzy przypisu w przypisie", async () => {
    await open("umowa.docx", src);
    await js(`(() => { __pick(1); __copy(); placeCaret(dwbNotes.paras("footnote:2")[0], 5); __paste(); })()`); await calm();
    const r = await save();
    return [quiet(r) && r.footnote.length === 3 && !r.footnoteXml.some((/** @type {string} */ x) => /noteReference /.test(x)), { ...r, endnoteXml: 0 }];
  });

  // ── 4. po recenzji ──
  const insert = async (/** @type {string} */ kind, /** @type {number} */ para, /** @type {string} */ text) => { await js(`(async () => { focusParagraphAtOffset(${para}, 4); await composeUi.insertNote("${kind}"); })()`); await calm(); await type(text); };
  const undoTo = async (/** @type {string} */ kind, /** @type {number} */ count) => { for (let i = 0; i < 6 && (await js(`__notes()`))[kind].length > count; i++) { await undoKey(); await calm(); } };
  const short = (/** @type {any} */ r) => ({ ...r, footnoteXml: 0, endnoteXml: 0, text: 0 });
  const once = (/** @type {string[]} */ list, /** @type {string} */ text) => list.filter((x) => x === text).length === 1;
  for (const kind of /** @type {("footnote" | "endnote")[]} */ (["footnote", "endnote"])) for (const other of [false, true]) await test(`po recenzji 1: ${kind} skopiowany, cofnięty i wklejony${other ? " po wstawieniu innego" : ""}`, async () => {
    await open("umowa.docx");
    const had = (await js(`__notes()`))[kind].length;
    await insert(kind, 3, "PIERWSZY");
    await js(`(() => { __pick(3); __copy(); })()`); // bez czekania: treść przypisu jest jeszcze tylko na ekranie
    await undoTo(kind, had);
    if (other) { await insert(kind, 2, "DRUGI"); await calm(); }
    await js(`(() => { focusParagraphAtOffset(5, 0); __paste(); })()`); await calm();
    const r = await save();
    return [quiet(r) && r[kind].length === had + (other ? 2 : 1) && once(r[kind], "PIERWSZY") && (!other || once(r[kind], "DRUGI")), short(r)];
  });
  const onlyComment = await notesFile({ comment: 3 });
  await test("po recenzji 1: przypis z linkiem wraca z działającym adresem", async () => {
    const z = await JSZip.loadAsync(sample("notes-sample.docx"));
    const x = await /** @type {any} */ (z.file("word/footnotes.xml")).async("string");
    z.file("word/footnotes.xml", x.replace(/(<w:footnote w:id="1"[\s\S]*?)<\/w:p>/, '$1<w:hyperlink xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rIdLink9"><w:r><w:t>LINK</w:t></w:r></w:hyperlink></w:p>'));
    const rels = z.file("word/_rels/footnotes.xml.rels") ? await /** @type {any} */ (z.file("word/_rels/footnotes.xml.rels")).async("string") : '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>';
    z.file("word/_rels/footnotes.xml.rels", rels.replace("</Relationships>", '<Relationship Id="rIdLink9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com/link" TargetMode="External"/></Relationships>'));
    await open("umowa.docx", await z.generateAsync({ type: "nodebuffer" }));
    await js(`(() => { __pick(1); __copy(); })()`); await page.keyboard.press("Delete"); await calm();
    await js(`(() => { focusParagraphAtOffset(3, 5); __paste(); })()`); await calm();
    const r = await save();
    const link = r.footnoteXml?.find((/** @type {string} */ y) => y.includes("LINK")) || "";
    return [quiet(r) && r.footnote.length === 3 && /<w:hyperlink [^>]*r:id="/.test(link) && !link.includes("dwb-href"), { link, ...short(r) }];
  });
  for (const kind of ["footnote", "endnote"]) await test(`po recenzji 2: komentarz wklejony w treść przypisu (${kind}) zostawia sam tekst`, async () => {
    await open("umowa.docx", onlyComment);
    await js(`(() => { __pick(3); __copy(); __toasts.length = 0; placeCaret(dwbNotes.paras("${kind}:" + (("${kind}" === "footnote") ? 2 : 1))[0], 5); __paste(); })()`); await calm();
    const toasts = await js(`__toasts.slice()`);
    const r = await save();
    return [quiet(r) && r.comments === 1 && ![...r.footnoteXml, ...r.endnoteXml].some((x) => /<w:comment/.test(x)) && r[kind].some((/** @type {string} */ x) => /Akapit bez przypisu/.test(x)) && toasts.some((/** @type {string} */ x) => /^Wklejono sam tekst\. Pominięto komentarze\.$/.test(x)), { toasts, ...short(r) }];
  });
  await test("po recenzji 2: strażnik widzi komentarz w treści przypisu", async () => {
    await open("umowa.docx", onlyComment);
    const codes = await js(`(async () => { const z = await JSZip.loadAsync(originalFileBytes), x = await z.file("word/footnotes.xml").async("string"); z.file("word/footnotes.xml", x.replace(/<\\/w:p>(?![\\s\\S]*<\\/w:p>)/, '<w:r><w:commentReference w:id="0"/></w:r></w:p>')); return (await dwbSelfCheck({ bytes: await z.generateAsync({ type: "uint8array" }) })).problems.map((p) => p.code); })()`);
    return [codes.includes("COMMENT_ORPHAN"), codes];
  });
  for (const [name, file, gone] of /** @type {[string, any, string][]} */ ([["komentarz z przypisem", src, ""], ["sam przypis", sample("notes-sample.docx"), ""], ["sam przypis, skasowany oryginał", sample("notes-sample.docx"), "del"], ["wycięty komentarz z przypisem", src, "cut"]])) await test(`po recenzji 3: powrót na tę samą kartę, ${name}`, async () => {
    await open("umowa.docx", file);
    const was = await js(`__notes()`);
    await js(`(() => { __pick(1); __copy(${gone === "cut" ? '"cut"' : ""}); })()`);
    if (gone === "del") await page.keyboard.press("Delete");
    await calm();
    await open("inny.docx", sample("sample.docx"));
    await tab("umowa.docx"); await js(`appFrame.setReadOnly(false)`); await edit();
    await js(`(() => { __toasts.length = 0; focusParagraphAtOffset(3, 5); __paste(); })()`); await calm();
    const toasts = await js(`__toasts.slice()`);
    const r = await save();
    // wyciętego komentarza nie ma już w pliku karty: wkleja się sam tekst, bez uszkodzonego pliku
    const [f, c] = gone === "cut" ? [2, 0] : gone ? [3, 0] : [4, was.comments * 2];
    return [quiet(r) && r.footnote.length === f && r.comments === c && !toasts.some((/** @type {string} */ x) => /innego dokumentu/.test(x)), { toasts, ...short(r) }];
  });
  for (const kind of /** @type {("footnote" | "endnote")[]} */ (["footnote", "endnote"])) await test(`po recenzji 4: strata (${kind}) przy wstawianiu nowego przypisu tego samego rodzaju wstrzymuje zapis`, async () => {
    await open("umowa.docx");
    await js(`(async () => { const add = applyNoteInsertInZip; window.applyNoteInsertInZip = async (...a) => { window.applyNoteInsertInZip = add; const r = await add(...a); const xml = r.xml.replace(/<w:${kind}Reference[^>]*w:id="1"[^>]*\\/>/, ""); if (xml === r.xml) throw new Error("nic nie zgubiono"); return { ...r, xml }; }; focusParagraphAtOffset(3, 4); await composeUi.insertNote("${kind}"); })()`); await calm();
    const r = await save();
    return [!r.written && r.alarms.length === 1 && names[kind].test(r.alarms[0]), short(r)];
  });
  for (const only of [null, ["text/html", "text/plain"]]) await test(`po recenzji 5: przypis wklejony w treść przypisu${only ? " przyciskiem" : ""} nie zostawia cyfry`, async () => {
    await open("umowa.docx");
    await js(`(() => { __pick(1); __copy(); __toasts.length = 0; placeCaret(dwbNotes.paras("footnote:2")[0], 5); __paste(${JSON.stringify(only)}); })()`); await calm();
    const said = await js(`__toasts.includes(t("noteInNote"))`);
    const r = await save();
    return [quiet(r) && said && r.footnote.length === 3 && r.footnote.some((/** @type {string} */ x) => /Plan zakupów —/.test(x)) && !r.footnote.some((/** @type {string} */ x) => /zakupów\d/.test(x)), { said, ...short(r) }];
  });
  await test("po recenzji 5: tekst skopiowany z przypisu wkleja się bez jego numeru", async () => {
    await open("umowa.docx");
    await js(`(() => { const p = dwbNotes.paras("footnote:1")[0], r = document.createRange(); docEditRoot().focus(); r.selectNodeContents(p); getSelection().removeAllRanges(); getSelection().addRange(r); window.__with = !!r.cloneContents().querySelector("sup.note-mark"); })()`);
    await page.keyboard.press("Meta+c"); await page.keyboard.press("Control+c");
    await js(`(() => { __copy(); const s = getSelection().getRangeAt(0), b = document.createElement("div"); b.append(s.cloneContents()); if (!__dt.getData("text/html")) { __dt.setData("text/html", b.innerHTML); __dt.setData("text/plain", getSelection().toString()); } focusParagraphAtOffset(3, 0); __toasts.length = 0; __paste(); })()`); await calm();
    const [withMark, toasts] = await js(`[__with, __toasts.slice()]`);
    const r = await save();
    const line = r.text?.split("\n").find((/** @type {string} */ x) => /Brak ujęcia/.test(x)) || "";
    return [withMark && quiet(r) && /^\s*Brak ujęcia/.test(line) && !toasts.length, { withMark, toasts, line, ...short(r) }];
  });
  await test("po recenzji 5: tekst skopiowany w Czytaniu wkleja się bez cyfry przypisu", async () => {
    await open("umowa.docx");
    await js(`appFrame.setReadOnly(true)`); await idle();
    await js(`(() => { const p = __paras()[1], r = document.createRange(), b = document.createElement("div"); r.selectNodeContents(p); getSelection().removeAllRanges(); getSelection().addRange(r); b.append(r.cloneContents()); window.__dt = new DataTransfer(); p.dispatchEvent(new ClipboardEvent("copy", { clipboardData: __dt, bubbles: true, cancelable: true })); if (!__dt.getData("text/html")) { __dt.setData("text/html", b.innerHTML); __dt.setData("text/plain", getSelection().toString()); } })()`);
    await edit();
    await js(`(() => { __toasts.length = 0; focusParagraphAtOffset(3, 0); __paste(["text/html", "text/plain"]); })()`); await calm();
    const toasts = await js(`__toasts.slice()`);
    const r = await save();
    return [quiet(r) && !/zakupów\d/.test(r.text) && r.text.split("Plan zakupów").length === 3 && toasts.includes("Wklejono sam tekst. Pominięto przypisy."), { toasts, ...short(r), text: r.text }];
  });
  for (const [name, file, c] of /** @type {[string, any, number][]} */ ([["przypisem", sample("notes-sample.docx"), 0], ["przypisem i komentarzem", src, 1]])) await test(`po recenzji 6: wklejony w środku akapitu fragment z ${name} to jeden krok Cofnij`, async () => {
    await open("umowa.docx", file);
    await js(`focusParagraphAtOffset(3, 0)`); await type("AAA"); await calm();
    const was = await js(`__notes()`);
    await js(`(() => { __pick(1); const r = getSelection().getRangeAt(0); if (!${c}) r.setStart(document.createTreeWalker(__paras()[1], NodeFilter.SHOW_TEXT).nextNode(), 2); __copy(); focusParagraphAtOffset(3, 5); __paste(); })()`); await calm();
    const pasted = await js(`__notes()`);
    await undoKey(); await calm();
    const back = await js(`__notes()`);
    await undoKey(true); await calm();
    const again = await save();
    const sig = (/** @type {any} */ x) => JSON.stringify([x.text, x.footnote, x.endnote, x.comments]);
    return [pasted.footnote.length === 4 && sig(back) === sig(was) && /AAA/.test(back.text) && quiet(again) && sig(again) === sig(pasted), { was: sig(was), pasted: short(pasted), back: sig(back), again: short(again) }];
  });
  await test("po recenzji 7: pisanie w przypisie nie zakrywa pola zgubionego z tekstu", async () => {
    await open("umowa.docx");
    await js(`(async () => { const z = await JSZip.loadAsync(originalFileBytes), x = await z.file("word/document.xml").async("string"); z.file("word/document.xml", x.replace(/<\\/w:p>/, '<w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple></w:p>')); const out = await z.generateAsync({ type: "base64" }); window.__file64 = out; })()`);
    await open("pole.docx", Buffer.from(await js(`__file64`), "base64"));
    await js(`(() => { const apply = applyNoteEditsInZip; window.applyNoteEditsInZip = async (zip, items) => { window.applyNoteEditsInZip = apply; window.__lose = true; return apply(zip, items); }; const fin = finalizeComposeParts; window.finalizeComposeParts = async (zip, xml) => { const y = await fin(zip, xml); if (!window.__lose) return y; window.finalizeComposeParts = fin; return y.replace(/<w:fldSimple[\\s\\S]*?<\\/w:fldSimple>/, ""); }; placeCaret(dwbNotes.paras("footnote:1")[0], 5); })()`);
    await type("abc");
    const r = await save();
    return [!r.written && r.alarms.length === 1 && /pola/.test(r.alarms[0]), short(r)];
  });
  await test("po recenzji 7: zwykły tekst wklejki z tabelą nie gubi komórek", async () => {
    const text = await js(`(() => { const dt = new DataTransfer(); dt.setData("text/html", '<table><tr><td>Komórka A<sup class="note-mark">1</sup></td><td>Komórka B</td></tr></table><p>Pod tabelą</p>'); dt.setData("text/plain", "zupełnie co innego"); return dwbPaste.withoutMarks(dt).getData("text/plain"); })()`);
    return [/Komórka A[\s\S]*Komórka B[\s\S]*Pod tabelą/.test(text) && !/A1/.test(text), text];
  });

  // ── 5. losowe czynności: zero alarmów, numer zawsze ma treść, Cofnij + Ponów wraca do tego samego ──
  for (const seed of SEEDS) await test(`losowo: ziarno ${seed}`, async () => {
    let x = seed * 7919 + device.length;
    const rnd = (/** @type {number} */ n) => { x = (x * 1103515245 + 12345) % 2147483648; return Math.floor((x / 2147483648) * n); };
    const log = [];
    const sig = (/** @type {any} */ s) => JSON.stringify([s.footnote, s.endnote, s.text]);
    let files = 1, n = 0;
    await open("p1.docx");
    for (let step = 0; step < STEPS; step++) {
      const was = await js(`__notes()`);
      const count = was.footnote.length + was.endnote.length;
      const what = ["dodaj", "dodaj", "edytuj", "usuń", "wytnij", "kopiuj", "wklej", "wklej", "cofnij", "cofnij+ponów", "zapisz", "plik"][rnd(12)];
      const at = await js(`__paras().map((p, i) => (p.classList.contains("docx-editable-p") ? i : -1)).filter((i) => i >= 0)`);
      const para = at[rnd(at.length)];
      const withRef = await js(`__withRef()`);
      /** @type {number | null} */ let want = count;
      log.push(`${what}@${para}`);
      if (what === "dodaj") { await js(`(async () => { focusParagraphAtOffset(${para}, ${rnd(6)}); await composeUi.insertNote("${["footnote", "endnote"][rnd(2)]}"); })()`); await idle(); await type(`nowy${++n}`); want = count + 1; }
      else if (what === "edytuj") { const key = await js(`docCanvasEl.querySelector("p[data-note-key].docx-editable-p, ol.dwb-notes p[contenteditable='true'][data-note-key]")?.dataset.noteKey || ""`); if (key) { await js(`placeCaret(dwbNotes.paras(${JSON.stringify(key)})[0], 3)`); await type("ab"); } }
      else if (what === "usuń" && withRef >= 0) { await js(`__pick(${withRef})`); await page.keyboard.press("Backspace"); want = null; }
      else if (what === "wytnij" && withRef >= 0) { await js(`(() => { __pick(${withRef}); __copy("cut"); window.__from = dwbDocSerial; })()`); want = null; }
      else if (what === "kopiuj" && withRef >= 0) await js(`(() => { __pick(${withRef}); __copy(); window.__from = dwbDocSerial; })()`);
      else if (what === "wklej" && await js(`!!window.__dt`)) { const same = await js(`__from === dwbDocSerial`); await js(`(() => { focusParagraphAtOffset(${para}, 2); __paste(); })()`); if (same) want = null; }
      else if (what === "cofnij") { await undoKey(); want = null; }
      else if (what === "cofnij+ponów" && await js(`dwbUndo.canUndo()`)) { await undoKey(); await calm(); await undoKey(true); await calm(); const s = await js(`__notes()`); if (sig(s) !== sig(was)) throw new Error(`Cofnij + Ponów: ${JSON.stringify({ step, log, was: sig(was), s: sig(s) })}`); }
      else if (what === "zapisz") { const r = await save(); if (!quiet(r)) throw new Error(`zapis: ${JSON.stringify({ step, log, alarms: r.alarms, bad: r.bad })}`); }
      else if (what === "plik") { await save(); if (files > 1 && rnd(2)) { const to = await js(`dwbOpenDocs.list().find((d) => !d.active).name`); await tab(to); await js(`appFrame.setReadOnly(false)`); await edit(); } else if (files < 4) await open(`p${++files}.docx`, src); want = null; }
      await calm();
      const now = await js(`__notes()`);
      const alarms = await js(`(window.__alarms || []).slice()`);
      const have = now.footnote.length + now.endnote.length;
      if (now.bad.length || alarms.length || (want !== null && have !== want)) throw new Error(`krok ${step}: ${JSON.stringify({ log: log.slice(-10), bad: now.bad, alarms, have, want })}`);
    }
    const r = await save();
    return [quiet(r), { log, ...r, footnoteXml: 0, endnoteXml: 0 }];
  });
}, process.env.DEVICE ? [/** @type {any} */ (process.env.DEVICE)] : ["komputer", "telefon"]);
