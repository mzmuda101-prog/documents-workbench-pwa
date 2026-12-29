// @ts-check
// self-check.js — strażnik spójności dokumentu (2026-10-06).
//
// Błędy edytora rzadko widać od razu: zapis gubi poprawkę akapitu, link prowadzi do zakładki,
// której nie ma, obraz traci powiązanie, Word przy otwarciu „naprawia” plik. Strażnik sprawdza
// to, co MUSI się zgadzać — niezależnie od tego, jaką drogą użytkownik doszedł do stanu:
//
//   podgląd ↔ plik   — tyle samo akapitów; tekst każdego edytowalnego akapitu w podglądzie
//                      = tekst tego akapitu w zapisanym pliku (ten sam model co zapis);
//                      po zapisie nie zostają niezapisane poprawki
//   paczka .docx     — każda część XML się parsuje; każde r:id / r:embed ma powiązanie;
//                      każda część ma typ w [Content_Types].xml
//   zakładki         — id i nazwy bez powtórzeń, każdy początek ma koniec (i odwrotnie)
//   linki            — link „#zakładka” prowadzi do istniejącej zakładki (albo _top)
//   komentarze       — zakres i odwołanie mają komentarz w comments.xml
//   przypisy         — odnośnik ma przypis w footnotes/endnotes.xml
//   listy            — numId akapitu jest w numbering.xml
//   tekst            — <w:t> ze spacją na brzegu ma xml:space="preserve" (inaczej Word ją zjada)
//   obrazy           — wp:docPr id bez powtórzeń (Word naprawia plik przy duplikatach)
//
//   pola             — każde fldChar begin ma end (Word odmawia otwarcia pliku z niesparowanym)
//   przeniesienia    — moveFrom/moveTo/perm: początek zakresu ma koniec
//   zmiany i style   — powtórzone w:id zmian i komentarzy, style, których nie ma w styles.xml
//   .rels i ZIP      — powiązanie prowadzi do istniejącej części, Id i nazwy wpisów bez powtórzeń
//
// „error” = Word odmawia edycji, naprawia plik albo gubi treść; „warn” = Word otwiera bez słowa (tylko Log).
//
// Używają go: test „chaos” (scripts/chaos-playwright.js) po każdym losowym kroku użytkownika
// i aplikacja — PRZED każdym zapisem (dwbGuard niżej, withSavedFile w ui-controls.js), na dokładnie
// tych bajtach, które mają trafić na dysk.
//
// dwbSelfCheck({ bytes?, clean?, shot? }) → { problems: [{ level: "error"|"warn", code, msg }], counts, stats }
//   bytes — plik na dysk; clean + shot — ten sam dokument bez poprawek Sugerowania i tekst podglądu z chwili budowy

const SELF_CHECK_W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const SELF_CHECK_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

// Tekst akapitów na ekranie (null = tylko do odczytu); wołane w tej samej chwili, w której zapis zbiera zmiany
const selfCheckNorm = (s) => String(s || "").replace(/\u00A0/g, " ");
function selfCheckShot() {
  const host = typeof docCanvasEl !== "undefined" ? docCanvasEl?.querySelector(".docx-preview-host") : null;
  if (!host || inlineLocksPending) return null;
  return collectPreviewParagraphElements(host).map((p) => (p.classList.contains("docx-editable-p") ? selfCheckNorm(previewRunsToPlainText(extractRunsFromPreviewParagraph(p))) : null));
}

const SELF_CHECK_STORY = /^word\/(document|header\d*|footer\d*|footnotes|endnotes|comments)\.xml$/;
const selfCheckRepeats = (list) => [...new Set(list.filter((x, i) => list.indexOf(x) !== i))];

/** @param {{ bytes?: Uint8Array | null, clean?: Uint8Array | null, shot?: (string | null)[] | null }} opts */
async function dwbSelfCheck(opts = {}) {
  const problems = [];
  /** @type {Record<string, number>} ile sztuk danej wady (lista problems ma limit i skleja podobne) */
  const counts = {};
  const add = (level, code, msg, n = 1) => { 
    if (problems.length < 60 || !counts[code]) problems.push({ level, code, msg }); // każdy rodzaj wady choć raz, także gdy lista jest pełna
    counts[code] = (counts[code] || 0) + n;
  };
  const bytes = opts.bytes || (await buildDocumentForSave());
  if (!bytes || !window.JSZip) return { problems, counts, stats: {} };
  const zip = await JSZip.loadAsync(bytes);
  const parts = {};
  const parseErr = (d) => d.getElementsByTagName("parsererror").length > 0;
  for (const name of Object.keys(zip.files)) {
    if (zip.files[name].dir || !/\.(xml|rels)$/i.test(name)) continue;
    const text = await zip.file(name).async("string");
    const d = new DOMParser().parseFromString(text, "application/xml");
    if (parseErr(d)) { add("error", "XML_PARSE", `${name}: XML się nie parsuje`); continue; }
    parts[name] = d;
  }
  const doc = parts["word/document.xml"];
  if (!doc) { add("error", "NO_DOCUMENT", "brak word/document.xml"); return { problems, counts, stats: {} }; }

  // ── [Content_Types] ──
  const ct = parts["[Content_Types].xml"];
  if (ct) {
    const defaults = new Set([...ct.getElementsByTagName("Default")].map((e) => (e.getAttribute("Extension") || "").toLowerCase()));
    const overrides = new Set([...ct.getElementsByTagName("Override")].map((e) => (e.getAttribute("PartName") || "").replace(/^\//, "")));
    Object.keys(zip.files).forEach((name) => {
      if (zip.files[name].dir || name === "[Content_Types].xml") return;
      const ext = (name.split(".").pop() || "").toLowerCase();
      if (!overrides.has(name) && !defaults.has(ext)) add("error", "CONTENT_TYPE", `${name}: brak typu w [Content_Types].xml`);
    });
  }

  // ── wpisy ZIP: powtórzone, także różniące się tylko wielkością liter (JSZip widzi tylko ostatni) ──
  const entryNames = zipEntryList(bytes).map((e) => e.name.toLowerCase());
  const dupEntries = selfCheckRepeats(entryNames);
  if (dupEntries.length) add("error", "ZIP_DUP", `powtórzone wpisy w paczce: ${dupEntries.slice(0, 5).join(", ")}`, dupEntries.length);

  // ── .rels: cel istnieje, Id bez powtórzeń ──
  const have = new Set(Object.keys(zip.files).map((n) => n.toLowerCase()));
  Object.keys(parts).filter((name) => name.endsWith(".rels")).forEach((name) => {
    const rels = [...parts[name].getElementsByTagName("Relationship")];
    const dup = selfCheckRepeats(rels.map((r) => r.getAttribute("Id")));
    if (dup.length) add("error", "REL_DUP_ID", `${name}: powtórzone Id ${dup.slice(0, 5).join(", ")}`, dup.length);
    const gone = rels.filter((r) => r.getAttribute("TargetMode") !== "External" && !(r.getAttribute("Target") || "").startsWith("#"))
      .map((r) => relTargetPart(name, r.getAttribute("Target") || "")).filter((target) => !have.has(target.toLowerCase()));
    if (gone.length) add("error", "REL_DANGLING", `${name}: brak części ${gone.slice(0, 5).join(", ")}`, gone.length);
  });

  // ── powiązania (r:id, r:embed …) w każdej części z własnym .rels ──
  Object.keys(parts).forEach((name) => {
    if (!/^word\/[^/]+\.xml$/.test(name)) return;
    const relsName = name.replace(/^word\//, "word/_rels/") + ".rels";
    const rels = parts[relsName];
    const ids = new Set(rels ? [...rels.getElementsByTagName("Relationship")].map((r) => r.getAttribute("Id")) : []);
    const missing = new Set();
    const walk = parts[name].getElementsByTagName("*");
    for (let i = 0; i < walk.length; i++) {
      const el = walk[i];
      for (const a of ["id", "embed", "link", "pict", "dm", "lo", "qs", "cs"]) {
        const v = el.getAttributeNS(SELF_CHECK_R, a);
        if (v && !ids.has(v)) missing.add(`${el.localName}@r:${a}=${v}`);
      }
    }
    if (missing.size) add("error", "REL_MISSING", `${name}: odwołania bez powiązania: ${[...missing].slice(0, 5).join(", ")}`, missing.size);
  });

  // ── zakładki ──
  const W = SELF_CHECK_W;
  const bStarts = [...doc.getElementsByTagNameNS(W, "bookmarkStart")];
  const bEnds = [...doc.getElementsByTagNameNS(W, "bookmarkEnd")];
  const startIds = new Map();
  const names = new Map();
  bStarts.forEach((b) => {
    const id = b.getAttributeNS(W, "id");
    const name = b.getAttributeNS(W, "name");
    startIds.set(id, (startIds.get(id) || 0) + 1);
    names.set(name, (names.get(name) || 0) + 1);
  });
  const endIds = new Map();
  bEnds.forEach((e) => { const id = e.getAttributeNS(W, "id"); endIds.set(id, (endIds.get(id) || 0) + 1); });
  startIds.forEach((n, id) => {
    if (n > 1) add("error", "BOOKMARK_DUP_ID", `zakładka: id ${id} użyte ${n}×`);
    if (!endIds.has(id)) add("error", "BOOKMARK_NO_END", `zakładka id ${id}: brak końca`);
  });
  endIds.forEach((n, id) => { if (!startIds.has(id)) add("error", "BOOKMARK_NO_START", `koniec zakładki id ${id} bez początku`); });
  names.forEach((n, name) => { if (n > 1) add("error", "BOOKMARK_DUP_NAME", `zakładka „${name}” ${n}×`); });

  // ── pola: begin / separate / end w parach, osobno w każdej części ──
  Object.keys(parts).filter((name) => SELF_CHECK_STORY.test(name)).forEach((name) => {
    const open = []; // pola w toku; true = był już separate
    let bad = 0;
    [...parts[name].getElementsByTagNameNS(W, "fldChar")].forEach((f) => {
      const type = f.getAttributeNS(W, "fldCharType");
      if (type === "begin") open.push(false);
      else if (type === "separate" && open.length && !open[open.length - 1]) open[open.length - 1] = true;
      else if (type === "end" && open.length) open.pop();
      else bad++;
    });
    bad += open.length;
    if (bad) add("error", "FIELD_UNBALANCED", `${name}: pola bez pary: ${bad}`, bad);
  });

  // ── zakresy przeniesień i uprawnień (Word otwiera, ale gubi przeniesienie) ──
  ["moveFromRange", "moveToRange", "perm"].forEach((tag) => {
    const ids = (end) => [...doc.getElementsByTagNameNS(W, tag + end)].map((n) => n.getAttributeNS(W, "id"));
    const [from, to] = [ids("Start"), ids("End")];
    const alone = [...from.filter((id) => !to.includes(id)), ...to.filter((id) => !from.includes(id))];
    if (alone.length) add("warn", "RANGE_UNPAIRED", `${tag}: bez pary id ${alone.slice(0, 5).join(", ")}`, alone.length);
  });

  // ── numery zmian i brakujące style (Word otwiera bez słowa) ──
  const dupRev = selfCheckRepeats(["ins", "del"].flatMap((tag) => [...doc.getElementsByTagNameNS(W, tag)].map((n) => n.getAttributeNS(W, "id"))).filter((id) => id !== null));
  if (dupRev.length) add("warn", "REVISION_DUP_ID", `zmiany: powtórzone id ${dupRev.slice(0, 5).join(", ")}`, dupRev.length);
  const styles = parts["word/styles.xml"];
  if (styles) {
    const known = new Set([...styles.getElementsByTagNameNS(W, "style")].map((n) => n.getAttributeNS(W, "styleId")));
    const gone = [...new Set(["pStyle", "rStyle", "tblStyle"].flatMap((tag) => [...doc.getElementsByTagNameNS(W, tag)].map((n) => n.getAttributeNS(W, "val"))))].filter((id) => id && !known.has(id));
    if (gone.length) add("warn", "STYLE_MISSING", `style, których nie ma w styles.xml: ${gone.slice(0, 5).join(", ")}`, gone.length);
  }

  // ── linki do zakładek ──
  [...doc.getElementsByTagNameNS(W, "hyperlink")].forEach((h) => {
    const a = h.getAttributeNS(W, "anchor");
    if (a && a !== "_top" && !names.has(a)) add("warn", "LINK_BROKEN", `link „${(h.textContent || "").slice(0, 40)}” → #${a}: nie ma takiej zakładki`);
    if (!h.getElementsByTagNameNS(W, "r").length) add("warn", "LINK_EMPTY", "pusty link (bez tekstu)");
  });

  // ── komentarze ──
  const cDoc = parts["word/comments.xml"];
  const commentList = cDoc ? [...cDoc.getElementsByTagNameNS(W, "comment")].map((c) => c.getAttributeNS(W, "id")) : [];
  const commentIds = new Set(commentList);
  const dupComments = selfCheckRepeats(commentList);
  if (dupComments.length) add("error", "COMMENT_DUP_ID", `komentarze: powtórzone id ${dupComments.slice(0, 5).join(", ")}`, dupComments.length);
  ["commentRangeStart", "commentRangeEnd", "commentReference"].forEach((tag) => {
    [...doc.getElementsByTagNameNS(W, tag)].forEach((m) => {
      const id = m.getAttributeNS(W, "id");
      if (!commentIds.has(id)) add("error", "COMMENT_ORPHAN", `${tag} id ${id}: nie ma komentarza w comments.xml`);
    });
    // w przypisach: dodatkowo potrzebne jest powiązanie tej części z comments.xml
    ["footnotes", "endnotes"].forEach((part) => {
      const linked = [...(parts[`word/_rels/${part}.xml.rels`]?.getElementsByTagName("Relationship") || [])].some((r) => /\/comments$/.test(r.getAttribute("Type") || ""));
      [...(parts[`word/${part}.xml`]?.getElementsByTagNameNS(W, tag) || [])].forEach((m) => {
        const id = m.getAttributeNS(W, "id");
        if (!linked || !commentIds.has(id)) add("error", "COMMENT_ORPHAN", `word/${part}.xml: ${tag} id ${id} bez komentarza`);
      });
    });
  });

  // ── przypisy ──
  [["footnoteReference", "word/footnotes.xml", "footnote"], ["endnoteReference", "word/endnotes.xml", "endnote"]].forEach(([tag, part, el]) => {
    const refs = [...doc.getElementsByTagNameNS(W, tag)];
    if (!refs.length) return;
    const have = new Set(parts[part] ? [...parts[part].getElementsByTagNameNS(W, el)].map((n) => n.getAttributeNS(W, "id")) : []);
    refs.forEach((r) => { const id = r.getAttributeNS(W, "id"); if (!have.has(id)) add("error", "NOTE_ORPHAN", `${tag} id ${id}: brak przypisu w ${part}`); });
  });

  // ── listy ──
  const numDoc = parts["word/numbering.xml"];
  const numIds = new Set(numDoc ? [...numDoc.getElementsByTagNameNS(W, "num")].map((n) => n.getAttributeNS(W, "numId")) : []);
  const badNum = new Set();
  [...doc.getElementsByTagNameNS(W, "numId")].forEach((n) => {
    const v = n.getAttributeNS(W, "val");
    if (v && v !== "0" && !numIds.has(v)) badNum.add(v);
  });
  if (badNum.size) add("error", "NUMID_MISSING", `listy: numId ${[...badNum].join(", ")} nie ma w numbering.xml`, badNum.size);

  // ── spacje na brzegach <w:t> ──
  let lostSpaces = 0;
  let sample = "";
  Object.keys(parts).forEach((name) => {
    if (!SELF_CHECK_STORY.test(name)) return;
    [...parts[name].getElementsByTagNameNS(W, "t")].forEach((t) => {
      const v = t.textContent || "";
      if (/^\s|\s$/.test(v) && t.getAttribute("xml:space") !== "preserve") { lostSpaces++; if (!sample) sample = `${name}: „${v.slice(0, 30)}”`; }
    });
  });
  if (lostSpaces) add("error", "SPACE_NOT_PRESERVED", `${lostSpaces}× tekst ze spacją na brzegu bez xml:space="preserve" (Word zje spację), np. ${sample}`, lostSpaces);

  // ── obrazy: wp:docPr id ──
  const docPr = new Map();
  [...doc.getElementsByTagName("*")].forEach((el) => {
    if (el.localName !== "docPr") return;
    const id = el.getAttribute("id");
    docPr.set(id, (docPr.get(id) || 0) + 1);
  });
  const dupPr = [...docPr].filter(([, n]) => n > 1).map(([id]) => id);
  if (dupPr.length) add("warn", "DOCPR_DUP", `obrazy: powtórzone wp:docPr id ${dupPr.slice(0, 5).join(", ")}`, dupPr.length);

  // ── podgląd ↔ plik ──
  const cleanDoc = opts.clean && opts.clean !== opts.bytes ? await getDocumentXmlDom(opts.clean) : doc;
  const xmlParas = collectParagraphElements(cleanDoc.documentElement, "all");
  const shot = opts.shot || (opts.bytes ? null : selfCheckShot());
  let compared = 0;
  if (shot?.length) {
    if (shot.length !== xmlParas.length) {
      add("error", "PARA_COUNT", `akapity: podgląd ${shot.length}, plik ${xmlParas.length}`);
    } else {
      shot.forEach((a, i) => {
        if (a === null) return;
        compared++;
        const b = selfCheckNorm(previewRunsToPlainText(extractRunsFromParagraphXml(xmlParas[i])));
        if (a !== b) add("error", "TEXT_MISMATCH", `akapit ${i}: podgląd „${a.slice(0, 60)}” ≠ plik „${b.slice(0, 60)}”`);
      });
    }
  }
  return { problems, counts, stats: { paragraphs: xmlParas.length, compared, bookmarks: bStarts.length, parts: Object.keys(parts).length } };
}

// Katalog paczki prosto z bajtów: JSZip skleja wpisy o tej samej nazwie, więc sam ich nie pokaże.
function zipEntryList(bytes) {
  const u8 = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
  const dv = new DataView(u8.buffer, u8.byteOffset, u8.byteLength);
  let end = u8.length - 22;
  while (end >= 0 && dv.getUint32(end, true) !== 0x06054b50) end--;
  const list = [];
  if (end < 0) return list;
  const utf8 = new TextDecoder();
  let at = dv.getUint32(end + 16, true);
  for (let n = dv.getUint16(end + 10, true); n > 0 && at + 46 <= u8.length && dv.getUint32(at, true) === 0x02014b50; n--) {
    const len = dv.getUint16(at + 28, true);
    list.push({ name: utf8.decode(u8.subarray(at + 46, at + 46 + len)), crc: dv.getUint32(at + 16, true) });
    at += 46 + len + dv.getUint16(at + 30, true) + dv.getUint16(at + 32, true);
  }
  return list;
}

// „word/_rels/document.xml.rels” + „../media/a.png” → „media/a.png”
function relTargetPart(relsName, target) {
  const path = target.replace(/[?#].*$/, "");
  const out = path.startsWith("/") ? [] : relsName.replace(/_rels\/[^/]*$/, "").split("/").filter(Boolean);
  path.split("/").forEach((x) => { if (x === "..") out.pop(); else if (x && x !== ".") out.push(x); });
  try { return decodeURIComponent(out.join("/")); } catch (_) { return out.join("/"); }
}

// ── licznik strat ────────────────────────────────────────────────────────────
// Ile w pliku jest rzeczy, które łatwo zgubić po cichu. Porównanie samego początku z końcem nie odróżnia
// obrazka skasowanego przez człowieka od zgubionego przez aplikację, dlatego liczymy przy KAŻDEJ zmianie pliku
// (buildPatchedDocx, dwbRedline) i pamiętamy tylko ubytek, którego ta zmiana nie miała prawa zrobić.
// Ubytek idzie za bajtami (WeakMap), więc Cofnij do stanu sprzed straty sam go zdejmuje.
const LOSS_KINDS = ["field", "nested", "ffData", "drawing", "vml", "control", "footnote", "endnote", "part"];
const LOSS_TAGS = { "w:fldSimple": "field", "w:ffData": "ffData", "w:drawing": "drawing", "v:group": "vml", "w:pict": "vml", "w:control": "control", "w:object": "control" };
// Przypis = jego numer w tekście (numer bez treści to osobna wada, NOTE_ORPHAN). Porównujemy numery, a nie ich liczbę:
// nowy przypis nie może zakryć zgubionego.
const noteRefs = (xml) => [...xml.matchAll(/<w:(footnote|endnote)Reference\b[^>]*\bw:id="(-?\d+)"/g)].map((m) => `${m[1]}:${m[2]}`);
const refsOf = (kind, keys) => keys.filter((key) => key.startsWith(`${kind}:`)).length;
const NOTE_PARTS = /^word\/(footnotes|endnotes)\.xml$/;
const noLoss = () => /** @type {Record<string, number>} */ (Object.fromEntries(LOSS_KINDS.map((k) => [k, 0])));

function countObjects(xml) {
  const n = noLoss();
  let depth = 0;
  for (const m of xml.matchAll(/<(w:fldSimple|w:ffData|w:drawing|v:group|w:pict|w:control|w:object)[\s>/]|<w:fldChar\b[^>]*\bw:fldCharType="(begin|end)"/g)) {
    if (m[1]) n[LOSS_TAGS[m[1]]]++;
    else if (m[2] === "end") depth = Math.max(0, depth - 1);
    else { n.field++; if (depth++) n.nested++; }
  }
  return n;
}

// Operacje, które nie mają prawa niczego z tej listy usunąć. Reszta (usuwanie, wklejanie w miejsce zaznaczenia, tabela,
// spis treści, nagłówki, Akceptuj / Odrzuć…) robi to na życzenie człowieka: jej ubytku nie liczymy.
const KEEPING_OPS = new Set(["replace", "case", "trim", "affix", "clearOcrMarks", "paragraphBatch", "splitParagraph", "mergeParagraph", "paraFormat",
  "runStyle", "styleCreate", "styleUpdate", "list", "listLevel", "listRestart", "listContinue", "tabStop", "tabsSet", "pageSetup", "pageBorders", "pageVAlign", "columns",
  "bookmark", "coreMetadata", "placeholderFill", "snippetExpand", "commentAdd", "commentReply", "commentDone", "commentEdit", "commentClone",
  "noteInsert", "notesNumbering", "tableInsert", "imageInsert", "formInsert", "snippetInsert", "mathInsert", "mathUpdate", "xrefInsert", "image"]);
const keepsAll = (edit) => KEEPING_OPS.has(edit.op || "replace") && !(edit.op === "image" && edit.action === "delete");

const dwbGuard = (() => {
  const cache = new WeakMap(); // bajty → { names, parts: Map(nazwa → { crc, n, refs }) }
  const lostSoFar = new WeakMap(); // bajty → ubytki, których nikt nie zlecił
  /** @type {Promise<any>} */
  let tracing = Promise.resolve();
  // Pliki z otwarcia i z ostatniego zapisu: ich własne wady się nie liczą (obu, bo Cofnij wraca też sprzed zapisu).
  // counts — ile takich wad miały, liczone dopiero, gdy są potrzebne; gap — różnica liczby akapitów podgląd − plik z natury pliku
  /** @type {{ files: any[], counts: Record<string, number> | null, gap: number }} */
  let base = { files: [], counts: null, gap: 0 };

  async function partText(bytes, name) {
    const cached = name === "word/document.xml" ? await getCachedDocumentXmlString(bytes) : null;
    if (cached) return cached;
    const fast = await window.DwbWasm?.zipReadText?.(bytes, name);
    if (typeof fast === "string") return fast;
    return (await (await JSZip.loadAsync(bytes)).file(name)?.async("string")) || ""; // nie loadDocxZipCached: wypchnąłby z pamięci bieżący plik
  }
  /** @type {(bytes: any, like?: any) => Promise<any>} */
  async function objectsIn(bytes, like = null) {
    const known = cache.get(bytes);
    if (known) return known;
    const entries = zipEntryList(bytes).filter((e) => !e.name.endsWith("/"));
    const parts = new Map();
    for (const e of entries.filter((x) => SELF_CHECK_STORY.test(x.name))) {
      const same = like?.parts.get(e.name);
      if (same?.crc === e.crc) { parts.set(e.name, same); continue; }
      const xml = await partText(bytes, e.name);
      parts.set(e.name, { crc: e.crc, n: countObjects(xml), refs: noteRefs(xml) });
    }
    const out = { names: new Set(entries.map((e) => e.name)), parts, refs: new Set([...parts.values()].flatMap((x) => x.refs)) };
    cache.set(bytes, out);
    return out;
  }
  function lossBetween(a, b, only = /./) {
    const lost = noLoss();
    LOSS_KINDS.forEach((k) => {
      const sum = (side) => [...side.parts].reduce((n, [name, x]) => n + (only.test(name) ? x.n[k] : 0), 0);
      lost[k] = Math.max(0, sum(a) - sum(b));
    });
    const refs = [...a.refs].filter((key) => !b.refs.has(key));
    for (const k of ["footnote", "endnote"]) lost[k] = refsOf(k, refs);
    if (b.names.size) lost.part = [...a.names].filter((name) => !b.names.has(name)).length;
    return lost;
  }
  const any = (lost) => !!lost && LOSS_KINDS.some((k) => lost[k] > 0);

  const addUp = (a, b) => Object.fromEntries(LOSS_KINDS.map((k) => [k, a[k] + b[k]]));
  // Zawartość przypisów i komentarzy, które zniknęły razem z odnośnikiem. typed = człowiek pisał w tekście; inaczej liczy się
  // tylko odnośnik skasowany wcześniej (wycięty przypis czeka w schowku i znika z pliku przy którejś następnej zmianie).
  async function askedInNotes(before, after, typed, kinds = ["footnote", "endnote", "comment"]) {
    const refs = (xml, kind) => new Set([...xml.matchAll(new RegExp(`<w:${kind}Reference\\b[^>]*\\bw:id="(-?\\d+)"`, "g"))].map((m) => m[1]));
    const notes = (xml, kind) => new Map([...new DOMParser().parseFromString(xml, "application/xml").getElementsByTagNameNS(SELF_CHECK_W, kind)].map((n) => [n.getAttributeNS(SELF_CHECK_W, "id"), n]));
    const [was, now] = [await partText(before, "word/document.xml"), await partText(after, "word/document.xml")];
    const names = (await objectsIn(before)).names;
    let sum = noLoss();
    for (const kind of kinds) {
      const part = `word/${kind}s.xml`;
      if (!names.has(part)) continue;
      const [had, has, left, stay] = [refs(was, kind), refs(now, kind), notes(await partText(before, part), kind), notes(await partText(after, part), kind)];
      left.forEach((n, id) => { if (!stay.has(id) && !has.has(id) && (typed || !had.has(id))) sum = addUp(sum, countObjects(new XMLSerializer().serializeToString(n))); });
    }
    return sum;
  }
  // Ile z tego ubytku zlecił człowiek: przy pisaniu — „wyspy” (obraz, pole…), które akapit miał w modelu, a w nowej treści ich nie ma
  async function askedFor(lost, before, after, edits) {
    if (!edits.every(keepsAll)) return lost;
    // pusta lista też jest treścią: Enter po skasowaniu jedynego obrazu w akapicie
    const given = (e) => [e.beforeRuns, e.afterRuns, e.mergedRuns, ...(e.items || []).map((it) => it.runs)].filter(Array.isArray);
    if (!edits.some((e) => given(e).length || (e.items || []).some((it) => it.note))) return askedInNotes(before, after, false);
    if (edits.length > 1) return lost; // numery akapitów po kilku zmianach naraz już nie pasują
    const [e] = edits;
    const doc = new DOMParser().parseFromString(await partText(before, "word/document.xml"), "application/xml");
    const paras = collectParagraphElements(doc.documentElement, "all");
    const touched = e.items ? e.items.filter((it) => Array.isArray(it.runs)).map((it) => it.index) : e.op === "mergeParagraph" ? [e.index - 1, e.index] : [e.index];
    const islands = (runs) => runs.map((r) => r.island || "").join("");
    const was = islands(touched.flatMap((i) => (paras[i] ? extractRunsFromParagraphXml(paras[i]) : [])));
    const now = islands(given(e).flat());
    const [had, has, kept] = [countObjects(was), countObjects(now), new Set(noteRefs(now))];
    const mine = Object.fromEntries(LOSS_KINDS.map((k) => [k, Math.max(0, had[k] - has[k])]));
    const [a, b] = [await objectsIn(before), await objectsIn(after)];
    const refs = [...new Set(noteRefs(was))].filter((key) => !kept.has(key) && !b.refs.has(key));
    for (const k of ["footnote", "endnote"]) mine[k] = refsOf(k, refs);
    // pisanie w treści przypisu: co z niej zniknęło, tu nie wiadomo, więc oddajemy ubytek samych przypisów, a nie całego pliku
    if (!e.items?.some((it) => it.note)) return addUp(mine, await askedInNotes(before, after, true));
    const inNotes = { ...lossBetween(a, b, NOTE_PARTS), footnote: 0, endnote: 0, part: 0 };
    return addUp(addUp(mine, inNotes), await askedInNotes(before, after, true, ["comment"]));
  }
  function trace(before, after, edits) {
    if (before === after || !before || !after) return;
    const list = [...(edits || [])];
    tracing = tracing.then(async () => {
      const a = await objectsIn(before);
      const lost = lossBetween(a, await objectsIn(after, a));
      const asked = any(lost) ? await askedFor(lost, before, after, list) : noLoss();
      const old = lostSoFar.get(before) || noLoss();
      const sum = Object.fromEntries(LOSS_KINDS.map((k) => [k, old[k] + Math.max(0, lost[k] - asked[k])]));
      if (any(sum)) lostSoFar.set(after, sum);
    }).catch((e) => log(`Strażnik spójności: ${e.message || e}`, "warning"));
  }
  const origBuild = window.buildPatchedDocx;
  window.buildPatchedDocx = async function buildPatchedDocxTraced(bytes, edits, opts) {
    const res = await origBuild.call(this, bytes, edits, opts);
    trace(bytes, res.bytes, edits);
    return res;
  };
  const origRedline = window.dwbRedline; // poprawki dochodzą do nowej wersji, niczego z niej nie ujmują
  window.dwbRedline = async function dwbRedlineTraced(oldBytes, newBytes, opts) {
    const res = await origRedline.call(this, oldBytes, newBytes, opts);
    trace(newBytes, res.bytes, []);
    return res;
  };

  // ── przed zapisem ──
  const TEXT_CODES = new Set(["TEXT_MISMATCH", "PARA_COUNT", "SPACE_NOT_PRESERVED"]);
  // Nowe = wad tego rodzaju przybyło. Opisy się nie liczą: po skasowaniu akapitu te same stare wady mają inny opis,
  // a lista opisów jest ucinana. Różnica akapitów z natury pliku może maleć (skasowany taki akapit), byle nie rosła.
  async function fresh(res, gap) {
    if (!res.problems.length) return [];
    if (!base.counts) {
      const all = {};
      for (const bytes of base.files) Object.entries((await dwbSelfCheck({ bytes })).counts).forEach(([code, n]) => { all[code] = Math.max(all[code] || 0, n); });
      base.counts = all;
    }
    const old = base.counts;
    return res.problems.filter((p) => res.counts[p.code] > (old[p.code] || 0) && !(p.code === "PARA_COUNT" && Math.abs(gap) <= Math.abs(base.gap)));
  }
  // Nowe wady i straty w pliku, który zaraz pójdzie na dysk; null = można zapisywać.
  // Awaria samego strażnika nie może zatrzymać zapisu.
  async function check(disk, clean, shot) {
    try {
      await tracing;
      const res = await dwbSelfCheck({ bytes: disk, clean, shot });
      const problems = await fresh(res, shot ? shot.length - (res.stats.paragraphs ?? 0) : 0);
      problems.forEach((p) => log(`Strażnik spójności [${p.code}]: ${p.msg}`, p.level === "error" ? "error" : "warning"));
      const errors = problems.filter((p) => p.level === "error");
      const lost = lostSoFar.get(disk);
      const what = [];
      if (lost) {
        const list = LOSS_KINDS.filter((k) => lost[k]).map((k) => `${t(`guardLoss_${k}`)} (${lost[k]})`).join(", ");
        log(`Strażnik spójności [LOSS]: ${list}`, "error");
        what.push(t("guardLost", { list }));
      }
      if (errors.some((p) => TEXT_CODES.has(p.code))) what.push(t("guardText"));
      if (errors.some((p) => !TEXT_CODES.has(p.code))) what.push(t("guardBroken"));
      return what.length ? { what } : null;
    } catch (e) {
      log(`Strażnik spójności: ${e.message || e}`, "warning");
      return null;
    }
  }
  // Zapisany plik to nowy punkt odniesienia: o tym samym nie mówimy przy każdym następnym zapisie
  function saved(disk, clean) {
    base = { files: [...base.files.slice(0, 1), disk], counts: null, gap: base.gap };
    lostSoFar.delete(clean);
    lostSoFar.delete(disk);
  }
  // Karta w tle (open-docs.js) zabiera ze sobą punkt odniesienia i ubytki: po powrocie jej bajty to nowy obiekt
  // whole — obietnica bajtów: te składają się jeszcze, gdy na wierzch wchodzi inny dokument ze swoim punktem odniesienia
  async function snapshot(whole) {
    const own = base;
    const bytes = await whole;
    await tracing;
    return { base: own, lost: lostSoFar.get(bytes) };
  }
  document.addEventListener("dwb:doc-loaded", (e) => {
    const { ok, options } = /** @type {CustomEvent} */ (e).detail || {};
    if (!ok || currentFileType !== "docx") return;
    const bytes = originalFileBytes;
    const shown = collectPreviewParagraphElements(docCanvasEl.querySelector(".docx-preview-host")).length;
    const now = { files: [bytes], counts: null, gap: 0 };
    base = options?.guard?.base || now;
    if (bytes && options?.guard?.lost) lostSoFar.set(bytes, options.guard.lost);
    // w kolejce, na którą czeka zapis: różnica ma być policzona przed pierwszym sprawdzeniem
    tracing = tracing.then(async () => {
      const doc = await getDocumentXmlDom(bytes);
      if (doc && shown) now.gap = shown - collectParagraphElements(doc.documentElement, "all").length;
      await objectsIn(bytes);
    }).catch(() => {});
  });
  return { check, saved, snapshot, shot: selfCheckShot, _lost: (bytes) => tracing.then(() => lostSoFar.get(bytes) || null), _gap: () => tracing.then(() => base.gap) };
})();
