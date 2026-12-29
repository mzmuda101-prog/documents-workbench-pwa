// docx-compose.js — tworzenie dokumentu od zera (Etap 1, 2026-10-01): operacje na pliku.
//   - styl akapitu (Normalny, Tytuł, Podtytuł, Nagłówek 1–3, Cytat) — op "paraFormat",
//   - wyrównanie (do lewej / środek / do prawej / wyjustuj) — ta sama op,
//   - podział strony (Ctrl+Enter) — op "pageBreak", linia pozioma — op "hrule",
//   - nowy dokument z szablonu (pusty, pismo, notatka) — createComposeDocx.
// Interfejs (menu „＋ Wstaw”, lista stylów, wyrównanie, okno „Nowy dokument”) jest w compose-ui.js.
//
// Style szukamy w styles.xml po NAZWIE wbudowanej („heading 1”, „Title”…), nie po id —
// polski Word zapisuje Nagłówek 1 jako styleId „Nagwek1”, a nazwa zostaje „heading 1”.
// Brakujący styl dopisujemy (plik z generatora często ma tylko Normal albo nie ma styles.xml).
//
// Kolejność dzieci w:pPr jest narzucona przez schemat — Word przy złej kolejności potrafi
// zgłosić „nieczytelną zawartość”. Dlatego każdy element wstawiamy na swoje miejsce (PPR_ORDER).

const COMPOSE_PPR_ORDER = [
  "pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr", "widowControl", "numPr",
  "suppressLineNumbers", "pBdr", "shd", "tabs", "suppressAutoHyphens", "kinsoku", "wordWrap",
  "overflowPunct", "topLinePunct", "autoSpaceDE", "autoSpaceDN", "bidi", "adjustRightInd",
  "snapToGrid", "spacing", "ind", "contextualSpacing", "mirrorIndents", "suppressOverlap", "jc",
  "textDirection", "textAlignment", "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr",
  "sectPr", "pPrChange",
];

const COMPOSE_ALIGNS = ["left", "center", "right", "both"];

// key → nazwa wbudowana (małe litery) i definicja dopisywana, gdy w pliku jej nie ma.
// {NORMAL} = id stylu domyślnego w tym pliku (basedOn/next).
const COMPOSE_STYLE_DEFS = {
  normal: { name: "normal", id: "Normal" },
  title: {
    name: "title", id: "Title",
    body: `<w:basedOn w:val="{NORMAL}"/><w:next w:val="{NORMAL}"/><w:uiPriority w:val="10"/><w:qFormat/><w:pPr><w:spacing w:after="120" w:line="240" w:lineRule="auto"/><w:contextualSpacing/></w:pPr><w:rPr><w:spacing w:val="-10"/><w:kern w:val="28"/><w:sz w:val="56"/><w:szCs w:val="56"/></w:rPr>`,
  },
  subtitle: {
    name: "subtitle", id: "Subtitle",
    body: `<w:basedOn w:val="{NORMAL}"/><w:next w:val="{NORMAL}"/><w:uiPriority w:val="11"/><w:qFormat/><w:pPr><w:spacing w:after="240"/></w:pPr><w:rPr><w:color w:val="595959"/><w:spacing w:val="15"/><w:sz w:val="28"/><w:szCs w:val="28"/></w:rPr>`,
  },
  h1: {
    name: "heading 1", id: "Heading1",
    body: `<w:basedOn w:val="{NORMAL}"/><w:next w:val="{NORMAL}"/><w:uiPriority w:val="9"/><w:qFormat/><w:pPr><w:keepNext/><w:keepLines/><w:spacing w:before="360" w:after="120"/><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/><w:bCs/><w:color w:val="1F3864"/><w:sz w:val="32"/><w:szCs w:val="32"/></w:rPr>`,
  },
  h2: {
    name: "heading 2", id: "Heading2",
    body: `<w:basedOn w:val="{NORMAL}"/><w:next w:val="{NORMAL}"/><w:uiPriority w:val="9"/><w:unhideWhenUsed/><w:qFormat/><w:pPr><w:keepNext/><w:keepLines/><w:spacing w:before="240" w:after="80"/><w:outlineLvl w:val="1"/></w:pPr><w:rPr><w:b/><w:bCs/><w:color w:val="2F5496"/><w:sz w:val="26"/><w:szCs w:val="26"/></w:rPr>`,
  },
  h3: {
    name: "heading 3", id: "Heading3",
    body: `<w:basedOn w:val="{NORMAL}"/><w:next w:val="{NORMAL}"/><w:uiPriority w:val="9"/><w:unhideWhenUsed/><w:qFormat/><w:pPr><w:keepNext/><w:keepLines/><w:spacing w:before="200" w:after="60"/><w:outlineLvl w:val="2"/></w:pPr><w:rPr><w:b/><w:bCs/><w:color w:val="1F3763"/><w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr>`,
  },
  // Ramka: pasek z lewej i jasne tło (jak „Spróbuj:” w przewodniku) — wyróżniony akapit; Enter na
  // końcu → dalej zwykły tekst (w:next), pusty akapit w ramce + Enter/Backspace → Normalny
  callout: {
    name: "ramka", id: "DWBRamka", label: "Ramka",
    body: `<w:basedOn w:val="{NORMAL}"/><w:next w:val="{NORMAL}"/><w:uiPriority w:val="30"/><w:qFormat/><w:pPr><w:pBdr><w:left w:val="single" w:sz="18" w:space="8" w:color="1F5FBF"/></w:pBdr><w:shd w:val="clear" w:color="auto" w:fill="EEF3FB"/><w:spacing w:before="120" w:after="160"/><w:ind w:left="240" w:right="120"/></w:pPr>`,
  },
  quote: {
    name: "quote", id: "Quote",
    body: `<w:basedOn w:val="{NORMAL}"/><w:next w:val="{NORMAL}"/><w:uiPriority w:val="29"/><w:qFormat/><w:pPr><w:spacing w:before="200" w:after="160"/><w:ind w:left="864" w:right="864"/></w:pPr><w:rPr><w:i/><w:iCs/><w:color w:val="404040"/></w:rPr>`,
  },
};
// spis treści (nie ma ich na liście stylów — dopisywane przy wstawianiu spisu)
Object.assign(COMPOSE_STYLE_DEFS, {
  tocHeading: {
    name: "toc heading", id: "TOCHeading",
    body: `<w:basedOn w:val="{NORMAL}"/><w:next w:val="{NORMAL}"/><w:uiPriority w:val="39"/><w:unhideWhenUsed/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="240" w:after="120"/><w:outlineLvl w:val="9"/></w:pPr><w:rPr><w:b/><w:bCs/><w:color w:val="1F3864"/><w:sz w:val="32"/><w:szCs w:val="32"/></w:rPr>`,
  },
  toc1: { name: "toc 1", id: "TOC1", body: `<w:basedOn w:val="{NORMAL}"/><w:next w:val="{NORMAL}"/><w:uiPriority w:val="39"/><w:unhideWhenUsed/><w:pPr><w:spacing w:after="100"/></w:pPr>` },
  toc2: { name: "toc 2", id: "TOC2", body: `<w:basedOn w:val="{NORMAL}"/><w:next w:val="{NORMAL}"/><w:uiPriority w:val="39"/><w:unhideWhenUsed/><w:pPr><w:spacing w:after="100"/><w:ind w:left="220"/></w:pPr>` },
  toc3: { name: "toc 3", id: "TOC3", body: `<w:basedOn w:val="{NORMAL}"/><w:next w:val="{NORMAL}"/><w:uiPriority w:val="39"/><w:unhideWhenUsed/><w:pPr><w:spacing w:after="100"/><w:ind w:left="440"/></w:pPr>` },
});
const COMPOSE_STYLE_KEYS = ["normal", "title", "subtitle", "h1", "h2", "h3", "quote", "callout"];
const COMPOSE_TOC_KEYS = ["toc1", "toc2", "toc3"];

const COMPOSE_DOC_DEFAULTS = `<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Aptos" w:hAnsi="Aptos" w:eastAsia="Aptos" w:cs="Aptos"/><w:sz w:val="24"/><w:szCs w:val="24"/><w:lang w:val="pl-PL" w:eastAsia="en-US" w:bidi="ar-SA"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="160" w:line="259" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>`;
const COMPOSE_NORMAL_STYLE = `<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>`;

function composeEl(doc, localName, attrs) {
  const el = doc.createElementNS(W_NS, `w:${localName}`);
  Object.entries(attrs || {}).forEach(([k, v]) => el.setAttributeNS(W_NS, `w:${k}`, String(v)));
  return el;
}

function composeDirectChild(parent, localName) {
  for (let n = parent.firstChild; n; n = n.nextSibling) {
    if (n.nodeType === 1 && n.namespaceURI === W_NS && n.localName === localName) return n;
  }
  return null;
}

function composeEnsurePPr(p) {
  let pPr = composeDirectChild(p, "pPr");
  if (!pPr) {
    pPr = composeEl(p.ownerDocument, "pPr");
    p.insertBefore(pPr, p.firstChild);
  }
  return pPr;
}

// Ustaw (attrs = obiekt / gotowy element) albo usuń (null) dziecko w:pPr — na właściwym miejscu.
function composeSetPPrChild(pPr, localName, attrs) {
  const old = composeDirectChild(pPr, localName);
  if (old) pPr.removeChild(old);
  if (attrs == null) return;
  const el = attrs.nodeType === 1 ? attrs : composeEl(pPr.ownerDocument, localName, attrs);
  const rank = COMPOSE_PPR_ORDER.indexOf(localName);
  let before = null;
  for (let n = pPr.firstChild; n; n = n.nextSibling) {
    if (n.nodeType !== 1) continue;
    const r = COMPOSE_PPR_ORDER.indexOf(n.localName);
    if (r > rank) { before = n; break; }
  }
  pPr.insertBefore(el, before);
}

function composeParse(xml) {
  return new DOMParser().parseFromString(xml, "application/xml");
}

function composeSerialize(doc) {
  return new XMLSerializer().serializeToString(doc);
}

// ── style w styles.xml ───────────────────────────────────────────────────────
function composeStylesIndex(stylesDoc) {
  const out = { byName: new Map(), ids: new Set(), defaultId: null };
  if (!stylesDoc) return out;
  Array.from(stylesDoc.getElementsByTagNameNS(W_NS, "style")).forEach((st) => {
    const id = st.getAttributeNS(W_NS, "styleId");
    if (id) out.ids.add(id);
    if (st.getAttributeNS(W_NS, "type") !== "paragraph" || !id) return;
    const name = (composeDirectChild(st, "name")?.getAttributeNS(W_NS, "val") || "").trim().toLowerCase();
    if (name && !out.byName.has(name)) out.byName.set(name, id);
    const def = st.getAttributeNS(W_NS, "default");
    if (!out.defaultId && (def === "1" || def === "true")) out.defaultId = id;
  });
  if (!out.defaultId) out.defaultId = out.byName.get("normal") || null;
  return out;
}

// Style wbudowane Worda mają w pliku angielskie w:name („Intense Quote”), a polski Word pokazuje
// je po polsku — nazwy z Worda 16.114 (tools/word-oracle/probe-style-names.js).
const COMPOSE_BUILTIN_STYLE_PL = { "quote": "Cytat", "intense quote": "Cytat intensywny", "block text": "Tekst blokowy", "body text": "Tekst podstawowy", "body text 2": "Tekst podstawowy 2", "body text 3": "Tekst podstawowy 3", "body text indent": "Tekst podstawowy wcięty", "body text indent 2": "Tekst podstawowy wcięty 2", "body text indent 3": "Tekst podstawowy wcięty 3", "body text first indent": "Tekst podstawowy z wcięciem", "body text first indent 2": "Tekst podstawowy z wcięciem 2", "no spacing": "Bez odstępów", "caption": "Legenda", "footnote text": "Tekst przypisu dolnego", "endnote text": "Tekst przypisu końcowego", "header": "Nagłówek", "footer": "Stopka", "normal (web)": "Normalny (Web)", "plain text": "Zwykły tekst", "signature": "Podpis", "salutation": "Zwrot grzecznościowy", "closing": "Zwrot pożegnalny", "date": "Data", "list": "Lista", "list 2": "Lista 2", "list bullet": "Lista punktowana", "list bullet 2": "Lista punktowana 2", "list number": "Lista numerowana", "list number 2": "Lista numerowana 2", "list continue": "Lista - kontynuacja", "list continue 2": "Lista - kontynuacja 2", "heading 4": "Nagłówek 4", "heading 5": "Nagłówek 5", "heading 6": "Nagłówek 6", "heading 7": "Nagłówek 7", "heading 8": "Nagłówek 8", "heading 9": "Nagłówek 9", "title": "Tytuł", "subtitle": "Podtytuł", "balloon text": "Tekst dymka", "annotation text": "Tekst komentarza", "annotation subject": "Temat komentarza", "envelope address": "Adres na kopercie", "envelope return": "Adres zwrotny na kopercie", "html preformatted": "HTML - wstępnie sformatowany", "html address": "HTML - adres", "index 1": "Indeks 1", "index heading": "Nagłówek indeksu", "table of figures": "Spis ilustracji", "table of authorities": "Wykaz źródeł", "toa heading": "Nagłówek wykazu źródeł", "macro": "Tekst makra", "message header": "Nagłówek wiadomości", "note heading": "Nagłówek notatki", "e-mail signature": "Podpis e-mail", "normal indent": "Wcięcie normalne", "bibliography": "Bibliografia", "toc heading": "Nagłówek spisu treści", "document map": "Mapa dokumentu", "revision": "Poprawka" };
function composeStyleDisplayName(name) {
  return (typeof currentLang === "undefined" || currentLang === "pl") && COMPOSE_BUILTIN_STYLE_PL[String(name).trim().toLowerCase()] || name;
}

// Mapa klasa CSS akapitu (docx-preview) → klucz stylu — stan listy „Styl” na pasku.
async function readComposeStyleClasses(bytes) {
  /** @type {Map<any, any> & { quick?: Set<string> }} */
  const map = new Map();
  const quick = map.quick = new Set(); // style pliku z galerii Worda (w:qFormat) — lista stylów pokazuje je zawsze
  if (!bytes || !window.JSZip) return map;
  try {
    const zip = await loadDocxZipCached(bytes);
    const xml = await zip.file("word/styles.xml")?.async("string");
    if (!xml) return map;
    // Jeden DOM wystarcza dla indeksu, stylu numeru strony i pozostałych stylów.
    // Wcześniej te trzy odczyty parsowały ten sam styles.xml niezależnie przy każdym
    // otwarciu dokumentu, co przy dużych plikach dawało zbędną pracę na głównym wątku.
    const stylesDoc = composeParse(xml);
    const styles = Array.from(stylesDoc.getElementsByTagNameNS(W_NS, "style"));
    const idx = composeStylesIndex(stylesDoc);
    // styl znakowy numeru strony (pole PAGE w stopce) — podgląd podstawia w nim numer
    const pn = styles.find((st) => st.getAttributeNS(W_NS, "type") === "character"
      && (composeDirectChild(st, "name")?.getAttributeNS(W_NS, "val") || "").trim().toLowerCase() === "page number");
    if (pn) map.set(docxStyleClassName(pn.getAttributeNS(W_NS, "styleId")), "pagenum");
    [...COMPOSE_STYLE_KEYS, ...COMPOSE_TOC_KEYS].forEach((key) => {
      const id = key === "normal" ? idx.defaultId : idx.byName.get(COMPOSE_STYLE_DEFS[key].name);
      if (id && !map.has(docxStyleClassName(id))) map.set(docxStyleClassName(id), key);
    });
    // Pozostałe style akapitu z pliku („Wskazówka”, „Tekst podstawowy”…) — lista stylów pokazuje
    // ich nazwę. Dawniej pokazywała „Normalny”, więc wybranie „Normalny” nic nie robiło i z akapitu
    // w takim stylu (np. ramka z tłem) nie było jak wyjść. Akapit listy ma swój przycisk — pomijamy.
    styles.forEach((st) => {
      const id = st.getAttributeNS(W_NS, "styleId");
      if (st.getAttributeNS(W_NS, "type") !== "paragraph" || !id) return;
      const cls = docxStyleClassName(id);
      const name = (composeDirectChild(st, "name")?.getAttributeNS(W_NS, "val") || id).trim();
      if (map.has(cls) || /^(list paragraph|akapit z listą|toc|spis treści)/i.test(name)) return;
      if (typeof docHeadingStyleClasses !== "undefined" && docHeadingStyleClasses.get?.(cls)) return;
      map.set(cls, `custom:${name}`);
      if (composeDirectChild(st, "qFormat")) quick.add(`custom:${name}`); // galeria stylów Worda
    });
  } catch (_) { /* uszkodzony styles.xml — lista pokaże „Normalny” */ }
  return map;
}

async function composeEnsureStylesPart(zip) {
  const file = zip.file("word/styles.xml");
  if (file) return file.async("string");
  // Brak styles.xml (pliki z generatorów): dopisujemy część + typ + powiązanie.
  const xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:styles xmlns:w="${W_NS}">${COMPOSE_DOC_DEFAULTS}${COMPOSE_NORMAL_STYLE}</w:styles>`;
  const ctFile = zip.file("[Content_Types].xml");
  if (ctFile) {
    let ct = await ctFile.async("string");
    if (!/PartName="\/word\/styles\.xml"/.test(ct)) {
      ct = ct.replace("</Types>", `<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>`);
      zip.file("[Content_Types].xml", ct);
    }
  }
  const relsPath = "word/_rels/document.xml.rels";
  let rels = zip.file(relsPath) ? await zip.file(relsPath).async("string")
    : `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>`;
  if (!/relationships\/styles"/.test(rels)) {
    let n = 1;
    while (new RegExp(`Id="rId${n}"`).test(rels)) n++;
    rels = rels.replace("</Relationships>", `<Relationship Id="rId${n}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>`);
    zip.file(relsPath, rels);
  }
  return xml;
}

// Zwraca styleId dla klucza (dopisuje definicję, gdy trzeba) albo null = styl domyślny (bez w:pStyle).
async function composeEnsureStyle(zip, key, cache) {
  if (!COMPOSE_STYLE_DEFS[key]) return null;
  if (cache.has(key)) return cache.get(key);
  if (!cache.stylesXml) cache.stylesXml = await composeEnsureStylesPart(zip);
  const doc = composeParse(cache.stylesXml);
  const idx = composeStylesIndex(doc);
  if (key === "normal") { cache.set(key, null); return null; }
  const def = COMPOSE_STYLE_DEFS[key];
  let id = idx.byName.get(def.name);
  if (!id) {
    id = def.id;
    while (idx.ids.has(id)) id += "1";
    const normal = idx.defaultId;
    let body = def.body;
    body = normal ? body.replaceAll("{NORMAL}", normal) : body.replace(/<w:basedOn[^>]*\/>|<w:next[^>]*\/>/g, "");
    const frag = composeParse(`<w:styles xmlns:w="${W_NS}"><w:style w:type="paragraph" w:styleId="${id}"><w:name w:val="${def.label || def.name}"/>${body}</w:style></w:styles>`);
    doc.documentElement.appendChild(doc.importNode(/** @type {Element} */ (frag.documentElement.firstChild), true));
    cache.stylesXml = composeSerialize(doc);
    cache.stylesDirty = true;
  }
  cache.set(key, id);
  return id;
}

// ── op "paraFormat": styl i/lub wyrównanie akapitów ──────────────────────────
// ── odstępy i wcięcia akapitu (Word: Akapit → Wcięcia i odstępy) ──────────────
// Wartości jak w pliku: odstępy i wcięcia w twipach (1 pt = 20, 1 cm ≈ 567), interlinia
// „auto” w 240-tych częściach wiersza (1,15 = 276), „atLeast”/„exact” — w twipach.
// Efektywne wartości warstwami jak w Wordzie: ustawienia domyślne dokumentu → łańcuch stylów
// (basedOn) → poziom listy (numbering.xml) → sam akapit. Każda warstwa nadpisuje to, co podaje.
const COMPOSE_LAYOUT_ZERO = { before: 0, after: 0, line: 240, lineRule: "auto", left: 0, right: 0, firstLine: 0, hanging: 0, keepNext: false, keepLines: false, pageBreakBefore: false, widowControl: true, border: null, shading: "" };
const COMPOSE_PBDR_SIDES = ["top", "left", "bottom", "right", "between"];
const COMPOSE_PBDR_STYLES = ["single", "dashed", "dotted", "double"];
function composeWAttr(el, name) {
  if (!el) return null;
  const v = el.getAttributeNS(W_NS, name) ?? el.getAttribute(`w:${name}`);
  return v == null || v === "" ? null : v;
}
function composeWInt(el, name) {
  const v = composeWAttr(el, name);
  const n = v == null ? NaN : parseInt(v, 10);
  return Number.isFinite(n) ? n : null;
}
function composeLayoutLayer(pPr, out) {
  if (!pPr) return;
  const sp = composeDirectChild(pPr, "spacing");
  if (sp) {
    ["before", "after"].forEach((k) => { const v = composeWInt(sp, k); if (v != null) out[k] = v; });
    const line = composeWInt(sp, "line");
    if (line != null) { out.line = line; out.lineRule = composeWAttr(sp, "lineRule") || "auto"; }
  }
  const ind = composeDirectChild(pPr, "ind");
  if (ind) {
    const left = composeWInt(ind, "left") ?? composeWInt(ind, "start");
    const right = composeWInt(ind, "right") ?? composeWInt(ind, "end");
    if (left != null) out.left = left;
    if (right != null) out.right = right;
    const hanging = composeWInt(ind, "hanging");
    const first = composeWInt(ind, "firstLine");
    if (hanging != null) { out.hanging = hanging; out.firstLine = 0; } // oba podane — wygrywa wysunięcie
    else if (first != null) { out.firstLine = first; out.hanging = 0; }
  }
  const onOff = (el) => !/^(0|false|off)$/i.test(composeWAttr(el, "val") || "");
  ["keepNext", "keepLines", "pageBreakBefore", "widowControl"].forEach((k) => {
    const el = composeDirectChild(pPr, k);
    if (el) out[k] = onOff(el);
  });
  const pBdr = composeDirectChild(pPr, "pBdr");
  if (pBdr) {
    const sides = new Set(out.border?.sides || []);
    let style = out.border?.style || "single";
    let sz = out.border?.sz || 6;
    let color = out.border?.color || "auto";
    let space = out.border?.space ?? 4;
    let touched = false;
    COMPOSE_PBDR_SIDES.forEach((s) => {
      const el = composeDirectChild(pBdr, s);
      if (!el) return;
      touched = true;
      const val = composeWAttr(el, "val") || "single";
      if (val === "none" || val === "nil") { sides.delete(s); return; }
      sides.add(s);
      if (COMPOSE_PBDR_STYLES.includes(val)) style = val;
      const w = composeWInt(el, "sz");
      if (w != null && w > 0) sz = w;
      const c = composeWAttr(el, "color");
      if (c) color = c;
      const sp = composeWInt(el, "space");
      if (sp != null && sp >= 0) space = sp;
    });
    if (touched) out.border = sides.size ? { sides: COMPOSE_PBDR_SIDES.filter((s) => sides.has(s)), style, sz, color, space } : null;
  }
  const shd = composeDirectChild(pPr, "shd");
  if (shd) {
    const val = composeWAttr(shd, "val") || "clear";
    const fill = composeWAttr(shd, "fill") || "";
    if (val === "nil" || !fill || fill === "auto") out.shading = "";
    else if (/^[0-9A-F]{6}$/i.test(fill)) out.shading = fill.toUpperCase();
  }
}
function composeStyleById(stylesDoc, id) {
  if (!stylesDoc || !id) return null;
  return Array.from(stylesDoc.getElementsByTagNameNS(W_NS, "style")).find((st) => composeWAttr(st, "styleId") === id) || null;
}
function composeParaLayout(p, stylesDoc, numberingDoc) {
  const out = { ...COMPOSE_LAYOUT_ZERO };
  const def = stylesDoc?.getElementsByTagNameNS(W_NS, "pPrDefault")[0];
  composeLayoutLayer(def && composeDirectChild(def, "pPr"), out);
  const pPr = composeDirectChild(p, "pPr");
  const pStyle = pPr && composeDirectChild(pPr, "pStyle");
  let id = composeWAttr(pStyle, "val");
  if (!id && stylesDoc) {
    const d = Array.from(stylesDoc.getElementsByTagNameNS(W_NS, "style")).find((st) => composeWAttr(st, "type") === "paragraph" && /^(1|true|on)$/.test(composeWAttr(st, "default") || ""));
    id = d ? composeWAttr(d, "styleId") : null;
  }
  const chain = [];
  for (let i = 0, st = composeStyleById(stylesDoc, id); st && i < 12; i++, st = composeStyleById(stylesDoc, composeWAttr(composeDirectChild(st, "basedOn"), "val"))) chain.unshift(st);
  let numPr = null;
  chain.forEach((st) => {
    const sp = composeDirectChild(st, "pPr");
    composeLayoutLayer(sp, out);
    if (sp && composeDirectChild(sp, "numPr")) numPr = composeDirectChild(sp, "numPr");
  });
  if (pPr && composeDirectChild(pPr, "numPr")) numPr = composeDirectChild(pPr, "numPr");
  const numId = composeWAttr(numPr && composeDirectChild(numPr, "numId"), "val");
  if (numberingDoc && numId && numId !== "0") {
    const ilvl = composeWAttr(composeDirectChild(numPr, "ilvl"), "val") || "0";
    const num = Array.from(numberingDoc.getElementsByTagNameNS(W_NS, "num")).find((n) => composeWAttr(n, "numId") === numId);
    const absId = composeWAttr(num && composeDirectChild(num, "abstractNumId"), "val");
    const abs = Array.from(numberingDoc.getElementsByTagNameNS(W_NS, "abstractNum")).find((a) => composeWAttr(a, "abstractNumId") === absId);
    const lvl = abs && Array.from(abs.getElementsByTagNameNS(W_NS, "lvl")).find((l) => composeWAttr(l, "ilvl") === ilvl);
    composeLayoutLayer(lvl && composeDirectChild(lvl, "pPr"), out);
  }
  composeLayoutLayer(pPr, out);
  return out;
}
async function composeLayoutDocs(zip) {
  const read = async (name) => { const f = zip.file(name); return f ? composeParse(await f.async("string")) : null; };
  return { stylesDoc: await read("word/styles.xml"), numberingDoc: await read("word/numbering.xml") };
}
// Efektywne odstępy/wcięcia akapitów (indeksy jak w podglądzie) — do okienka „Odstępy i wcięcia”.
async function composeParaLayoutsFromBytes(bytes, indices) {
  const zip = await JSZip.loadAsync(bytes);
  const doc = composeParse(await zip.file("word/document.xml").async("string"));
  const { stylesDoc, numberingDoc } = await composeLayoutDocs(zip);
  const paragraphs = collectParagraphElements(doc.documentElement, "all");
  return indices.map((i) => (paragraphs[i] ? composeParaLayout(paragraphs[i], stylesDoc, numberingDoc) : null));
}
// Zapis: tylko podane cechy, reszta w:spacing / w:ind zostaje. Wcięcie pierwszego wiersza
// i wysunięcie wykluczają się (jak w Wordzie). edit.indentDelta — Zwiększ/Zmniejsz wcięcie:
// każdy akapit o krok od SWOJEGO wcięcia (efektywnego, z warstwami).
function composeApplyLayout(p, pPr, edit, layout) {
  const doc = p.ownerDocument;
  if (edit.spacing) {
    const sp = composeDirectChild(pPr, "spacing") || composeEl(doc, "spacing");
    Object.entries(edit.spacing).forEach(([k, v]) => {
      if (!["before", "after", "line", "lineRule"].includes(k)) return;
      if (v == null) { sp.removeAttributeNS(W_NS, k); sp.removeAttribute(`w:${k}`); return; }
      sp.setAttributeNS(W_NS, `w:${k}`, String(k === "lineRule" ? v : Math.max(0, Math.round(v))));
      if (k === "before" || k === "after") { // „auto” odstęp HTML wygrywałby z wartością
        sp.removeAttributeNS(W_NS, `${k}Autospacing`);
        sp.removeAttribute(`w:${k}Autospacing`);
      }
    });
    if (edit.spacing.line != null && edit.spacing.lineRule == null) sp.setAttributeNS(W_NS, "w:lineRule", "auto");
    composeSetPPrChild(pPr, "spacing", sp.attributes.length ? sp : null);
  }
  const indEdit = { ...(edit.ind || {}) };
  if (Number.isFinite(edit.indentDelta)) indEdit.left = Math.max(0, (layout?.left || 0) + edit.indentDelta);
  if (Object.keys(indEdit).length) {
    const ind = composeDirectChild(pPr, "ind") || composeEl(doc, "ind");
    const drop = (k) => { ind.removeAttributeNS(W_NS, k); ind.removeAttribute(`w:${k}`); };
    const set = (k, v) => ind.setAttributeNS(W_NS, `w:${k}`, String(Math.round(v)));
    if (indEdit.left != null) { drop("start"); set("left", indEdit.left); }
    if (indEdit.right != null) { drop("end"); set("right", Math.max(0, indEdit.right)); }
    if (indEdit.hanging != null && indEdit.hanging > 0) { drop("firstLine"); set("hanging", indEdit.hanging); }
    else if (indEdit.firstLine != null) { drop("hanging"); set("firstLine", Math.max(0, indEdit.firstLine)); }
    else if (indEdit.hanging === 0) { drop("hanging"); set("firstLine", 0); }
    composeSetPPrChild(pPr, "ind", ind);
  }
  if (edit.pagination) {
    const pg = edit.pagination;
    ["keepNext", "keepLines", "pageBreakBefore"].forEach((k) => {
      if (pg[k] === undefined) return;
      if (pg[k]) composeSetPPrChild(pPr, k, {});
      else composeSetPPrChild(pPr, k, layout?.[k] ? { val: "0" } : null);
    });
    if (pg.widowControl !== undefined) {
      if (!pg.widowControl) composeSetPPrChild(pPr, "widowControl", { val: "0" });
      else composeSetPPrChild(pPr, "widowControl", layout?.widowControl === false ? {} : null);
    }
  }
  if (edit.border !== undefined) {
    const b = edit.border;
    const want = Array.isArray(b?.sides) ? COMPOSE_PBDR_SIDES.filter((s) => b.sides.includes(s)) : [];
    const inherited = layout?.border?.sides || [];
    if (!want.length && !inherited.length) {
      composeSetPPrChild(pPr, "pBdr", null);
    } else {
      const pBdr = composeEl(doc, "pBdr");
      const style = COMPOSE_PBDR_STYLES.includes(b?.style) ? b.style : "single";
      const sz = Math.max(2, Math.min(96, Math.round(Number(b?.sz) || 6)));
      const space = Math.max(0, Math.min(31, Math.round(Number(b?.space ?? 4))));
      const color = /^[0-9A-F]{6}$/i.test(b?.color || "") ? b.color.toUpperCase() : "auto";
      COMPOSE_PBDR_SIDES.forEach((s) => {
        if (want.includes(s)) pBdr.appendChild(composeEl(doc, s, { val: style, sz, space, color }));
        else if (inherited.includes(s)) pBdr.appendChild(composeEl(doc, s, { val: "none", sz: 0, space: 0, color: "auto" }));
      });
      composeSetPPrChild(pPr, "pBdr", pBdr.firstChild ? pBdr : null);
    }
  }
  if (edit.shading !== undefined) {
    const fill = /^[0-9A-F]{6}$/i.test(edit.shading || "") ? edit.shading.toUpperCase() : "";
    if (fill) composeSetPPrChild(pPr, "shd", { val: "clear", color: "auto", fill });
    else composeSetPPrChild(pPr, "shd", layout?.shading ? { val: "clear", color: "auto", fill: "auto" } : null);
  }
}

// Nadanie stylu z listy (Word 16.114, sprawdzone wyrocznią tools/word-oracle/probe-style-apply.js
// i probe-style-runs.js): akapit traci CAŁE bezpośrednie formatowanie akapitu (ramka, cieniowanie,
// wcięcia, wyrównanie, odstępy, numeracja…) oraz te cechy znaków, które obejmują ponad połowę
// tekstu akapitu (pogrubienie, kolor, krój, rozmiar…). Zostają: język, wyróżnienie, cieniowanie
// znaków i styl znakowy — oraz cechy na mniejszej części tekstu.
const COMPOSE_STYLE_RESET_RPR = new Set(["b", "bCs", "i", "iCs", "u", "color", "sz", "szCs", "rFonts", "caps", "smallCaps", "strike", "dstrike", "spacing", "w", "position", "kern", "emboss", "imprint", "outline", "shadow"]);
// Cechy tekstu nadane wprost na ponad połowie znaków akapitu: klucz „nazwa|xml” → element (wzór).
function composeMajorityRunProps(p) {
  const runs = Array.from(p.getElementsByTagNameNS(W_NS, "r")).filter((r) => composeClosestPara(r) === p);
  const len = (r) => Array.from(r.childNodes).reduce((n, c) => n + (c.nodeType === 1 && c.localName === "t" ? c.textContent.length : c.nodeType === 1 && (c.localName === "tab" || c.localName === "sym") ? 1 : 0), 0);
  const total = runs.reduce((n, r) => n + len(r), 0);
  const out = new Map();
  if (!total) return { runs, out };
  const cover = new Map(); // "nazwa|xml" → [liczba znaków, element]
  runs.forEach((r) => {
    const rPr = composeDirectChild(r, "rPr");
    if (!rPr) return;
    Array.from(rPr.childNodes).forEach((c) => {
      if (c.nodeType !== 1 || !COMPOSE_STYLE_RESET_RPR.has(c.localName)) return;
      const k = `${c.localName}|${composeSerialize(c)}`;
      const cur = cover.get(k) || [0, c];
      cur[0] += len(r);
      cover.set(k, cur);
    });
  });
  cover.forEach(([n, el], k) => { if (n * 2 > total) out.set(k, el); });
  return { runs, out };
}
function composeDropMajorityRunProps(p) {
  const { runs, out } = composeMajorityRunProps(p);
  const drop = new Set(out.keys());
  if (!drop.size) return;
  runs.forEach((r) => {
    const rPr = composeDirectChild(r, "rPr");
    if (!rPr) return;
    Array.from(rPr.childNodes).forEach((c) => { if (c.nodeType === 1 && drop.has(`${c.localName}|${composeSerialize(c)}`)) rPr.removeChild(c); });
    if (!rPr.firstElementChild) r.removeChild(rPr);
  });
}
function composeClosestPara(n) {
  for (let x = n.parentNode; x; x = x.parentNode) if (x.nodeType === 1 && x.namespaceURI === W_NS && x.localName === "p") return x;
  return null;
}

// styl pliku po nazwie („custom:Wskazówka” z listy stylów)
async function composeCustomStyleId(zip, name, cache) {
  if (!cache.stylesXml) cache.stylesXml = await composeEnsureStylesPart(zip);
  return composeStylesIndex(composeParse(cache.stylesXml)).byName.get(String(name).trim().toLowerCase()) || null;
}

async function applyParaFormatInZip(zip, xml, edit) {
  const doc = composeParse(xml);
  const paragraphs = collectParagraphElements(doc.documentElement, "all");
  const targets = (edit.indices || []).map((i) => paragraphs[i]).filter(Boolean);
  if (!targets.length) return { xml, count: 0 };
  /** @type {Map<any, any> & { stylesDirty?: boolean, stylesXml?: string }} */
  const cache = new Map();
  let styleId;
  if (edit.style?.startsWith?.("custom:")) {
    styleId = await composeCustomStyleId(zip, edit.style.slice(7), cache);
    if (!styleId) return { xml, count: 0 };
  } else if (edit.style) styleId = await composeEnsureStyle(zip, edit.style, cache);
  const layoutDocs = (Number.isFinite(edit.indentDelta) || edit.pagination || edit.border !== undefined || edit.shading !== undefined) ? await composeLayoutDocs(zip) : null;
  let count = 0;
  targets.forEach((p) => {
    const layout = layoutDocs ? composeParaLayout(p, layoutDocs.stylesDoc, layoutDocs.numberingDoc) : null;
    const pPr = composeEnsurePPr(p);
    // „Wyczyść całe formatowanie” (Word 16.114): akapit traci WSZYSTKIE bezpośrednie cechy —
    // wyrównanie, wcięcia, odstępy, numerację listy, obramowanie… Zostają: koniec sekcji,
    // śledzone zmiany akapitu (pPrChange) i oznaczenia wstawienia/usunięcia znaku akapitu.
    if (edit.resetDirect) composeDropMajorityRunProps(p);
    if (edit.clearDirect || edit.resetDirect) {
      Array.from(pPr.childNodes).forEach((c) => {
        if (c.nodeType !== 1) return;
        if (c.localName === "sectPr" || c.localName === "pPrChange" || c.localName === "pageBreakBefore") return;
        if (c.localName === "rPr") {
          Array.from(c.childNodes).forEach((r) => { if (r.nodeType === 1 && !["ins", "del", "moveFrom", "moveTo", "rPrChange"].includes(r.localName)) c.removeChild(r); });
          if (c.firstElementChild) return;
        }
        pPr.removeChild(c);
      });
    }
    if (edit.spacing || edit.ind || Number.isFinite(edit.indentDelta) || edit.pagination || edit.border !== undefined || edit.shading !== undefined) composeApplyLayout(p, pPr, edit, layout);
    if (edit.style) {
      composeSetPPrChild(pPr, "pStyle", styleId ? { val: styleId } : null);
      // Nagłówek z listy stylów jest poziomem konspektu ze stylu — bezpośredni w:outlineLvl
      // akapitu (z importu) by go przesłaniał w spisie treści i nawigacji Worda.
      composeSetPPrChild(pPr, "outlineLvl", null);
    }
    if (edit.align && COMPOSE_ALIGNS.includes(edit.align)) composeSetPPrChild(pPr, "jc", { val: edit.align });
    // linia pozioma pod tekstem (dolna krawędź akapitu) — zdjęta; pozostałe krawędzie ramki zostają
    if (edit.clearRule) {
      const bdr = composeDirectChild(pPr, "pBdr");
      const bottom = bdr && composeDirectChild(bdr, "bottom");
      if (bottom) bdr.removeChild(bottom);
      if (bdr && !bdr.firstElementChild) pPr.removeChild(bdr);
    }
    if (!pPr.firstChild) p.removeChild(pPr);
    count++;
  });
  if (cache.stylesDirty) zip.file("word/styles.xml", cache.stylesXml);
  return { xml: composeSerialize(doc), count };
}

// ── op "styleCreate" / "styleUpdate": własne style jak w Wordzie ─────────────
// Utwórz styl z zaznaczenia (Word: Style → Utwórz styl; tools/word-oracle/probe-style-create.js):
// styl akapitu z bazowym = styl akapitu, w pPr — formatowanie akapitu nadane wprost, w rPr — cechy
// tekstu z ponad połowy znaków; bez w:next (Enter zostaje w tym stylu); styleId z liter ASCII nazwy
// („Mój styl” → „Mjstyl”). Akapit dostaje styl i traci formatowanie, które przeszło do stylu.
// Zaktualizuj styl do zaznaczenia: to samo formatowanie trafia do stylu akapitu (wszystkie akapity
// w tym stylu się zmieniają), z tego akapitu schodzi.
const COMPOSE_STYLE_PPR_KEEP = new Set(["pStyle", "numPr", "sectPr", "rPr", "pPrChange", "framePr", "cnfStyle", "divId", "outlineLvl"]);

function composeStyleIdFromName(name, ids) {
  const base = String(name).replace(/[^A-Za-z0-9]/g, "") || "Styl";
  let id = base;
  for (let n = 1; ids.has(id); n++) id = `${base}${n}`;
  return id;
}
function composeSetRPrChild(rPr, el) {
  const old = composeDirectChild(rPr, el.localName);
  if (old) rPr.removeChild(old);
  const rank = RPR_ORDER.indexOf(el.localName);
  let before = null;
  for (let n = rPr.firstChild; n; n = n.nextSibling) {
    if (n.nodeType === 1 && RPR_ORDER.indexOf(n.localName) > rank) { before = n; break; }
  }
  rPr.insertBefore(el, before);
}
// formatowanie akapitu nadane wprost (do stylu) — bez rzeczy, które nie są „wyglądem stylu”
function composeDirectParaLook(p) {
  const pPr = composeDirectChild(p, "pPr");
  return pPr ? Array.from(pPr.childNodes).filter((c) => c.nodeType === 1 && !COMPOSE_STYLE_PPR_KEEP.has(c.localName)) : [];
}
// akapit po przejściu formatowania do stylu: pStyle, bez tego formatowania wprost
function composeAbsorbIntoStyle(p, styleId) {
  const pPr = composeEnsurePPr(p);
  composeDirectParaLook(p).forEach((c) => pPr.removeChild(c));
  composeSetPPrChild(pPr, "pStyle", { val: styleId });
  composeDropMajorityRunProps(p);
}

async function applyStyleInZip(zip, xml, edit) {
  const doc = composeParse(xml);
  const p = collectParagraphElements(doc.documentElement, "all")[edit.index];
  if (!p) return { xml, count: 0 };
  const sdoc = composeParse(await composeEnsureStylesPart(zip));
  const root = sdoc.documentElement;
  const idx = composeStylesIndex(sdoc);
  const own = composeDirectChild(composeDirectChild(p, "pPr") || p, "pStyle")?.getAttributeNS(W_NS, "val") || null;
  const cur = own && idx.ids.has(own) ? own : idx.defaultId;
  const look = composeDirectParaLook(p);
  const runLook = [...composeMajorityRunProps(p).out.values()];
  const fill = (st) => {
    if (look.length) {
      let sp = composeDirectChild(st, "pPr");
      if (!sp) { sp = composeEl(sdoc, "pPr"); st.insertBefore(sp, composeDirectChild(st, "rPr") || composeDirectChild(st, "tblPr") || null); }
      look.forEach((c) => composeSetPPrChild(sp, c.localName, sdoc.importNode(c, true)));
    }
    if (runLook.length) {
      let sr = composeDirectChild(st, "rPr");
      if (!sr) { sr = composeEl(sdoc, "rPr"); st.insertBefore(sr, composeDirectChild(st, "tblPr") || null); }
      runLook.forEach((c) => composeSetRPrChild(sr, sdoc.importNode(c, true)));
    }
  };
  let styleId;
  if (edit.op === "styleCreate") {
    const name = String(edit.name || "").trim().slice(0, 100);
    if (!name || idx.byName.has(name.toLowerCase())) return { xml, count: 0 };
    styleId = composeStyleIdFromName(name, idx.ids);
    const st = composeEl(sdoc, "style", { type: "paragraph", customStyle: "1", styleId });
    st.appendChild(composeEl(sdoc, "name", { val: name }));
    if (cur) st.appendChild(composeEl(sdoc, "basedOn", { val: cur }));
    st.appendChild(composeEl(sdoc, "qFormat"));
    fill(st);
    root.appendChild(st);
  } else {
    // styl akapitu (bez w:pStyle — domyślny „Normalny”); brak definicji domyślnego — dopisz go
    styleId = cur;
    let st = Array.from(root.getElementsByTagNameNS(W_NS, "style")).find((x) => x.getAttributeNS(W_NS, "styleId") === styleId);
    if (!st) {
      styleId = "Normal";
      st = /** @type {Element} */ (composeParse(`<w:styles xmlns:w="${W_NS}">${COMPOSE_NORMAL_STYLE}</w:styles>`).documentElement.firstChild);
      st = sdoc.importNode(st, true);
      root.appendChild(st);
    }
    if (!look.length && !runLook.length) return { xml, count: 0 };
    fill(st);
  }
  zip.file("word/styles.xml", composeSerialize(sdoc));
  composeAbsorbIntoStyle(p, styleId);
  // domyślny styl bez w:pStyle (jak Word)
  if (edit.op === "styleUpdate" && styleId === (idx.defaultId || "Normal") && !own) composeSetPPrChild(composeEnsurePPr(p), "pStyle", null);
  const pPr = composeDirectChild(p, "pPr");
  if (pPr && !pPr.firstChild) p.removeChild(pPr);
  return { xml: composeSerialize(doc), count: 1 };
}

// ── op "pageBreak" / "hrule": nowe akapity ───────────────────────────────────
// Nowy pusty akapit „po” danym: styl domyślny, bez listy, bez znaczników sekcji.
function composeNewParagraphAfter(p) {
  const doc = p.ownerDocument;
  const np = composeEl(doc, "p");
  p.parentNode.insertBefore(np, p.nextSibling);
  return np;
}

// Znacznik końca sekcji (w:sectPr w akapicie) należy do OSTATNIEGO akapitu sekcji —
// przy dzieleniu przechodzi na nowy, drugi akapit (inaczej sekcja kończyłaby się za wcześnie).
function composeMoveSectPr(fromP, toP) {
  const pPr = composeDirectChild(fromP, "pPr");
  const sect = pPr && composeDirectChild(pPr, "sectPr");
  if (!sect) return;
  pPr.removeChild(sect);
  composeSetPPrChild(composeEnsurePPr(toP), "sectPr", sect);
}

// mode: "before" (kursor na początku akapitu) — akapit zaczyna się od nowej strony;
//       "after" (na końcu albo akapit tylko do odczytu) — nowy pusty akapit na nowej stronie;
//       "split" — tekst za kursorem przechodzi na nową stronę (jak Ctrl+Enter w Wordzie).
function applyPageBreakInXml(xml, edit) {
  const doc = composeParse(xml);
  const paragraphs = collectParagraphElements(doc.documentElement, "all");
  const p = paragraphs[edit.index];
  if (!p) return { xml, count: 0 };
  if (edit.mode === "before") {
    // Pierwszy akapit dokumentu: Word pomija „od nowej strony” na samym początku, więc
    // przed nim stawiamy pusty akapit (strona 1 zostaje pusta — jak Ctrl+Enter w Wordzie).
    if (paragraphs[0] === p) p.parentNode.insertBefore(composeEl(doc, "p"), p);
    composeSetPPrChild(composeEnsurePPr(p), "pageBreakBefore", {});
    return { xml: composeSerialize(doc), count: 1 };
  }
  let np;
  if (edit.mode === "split") {
    np = p.cloneNode(true);
    applyRunsToParagraphXml(p, edit.beforeRuns || []);
    applyRunsToParagraphXml(np, edit.afterRuns || []);
    p.parentNode.insertBefore(np, p.nextSibling);
    const pPr = composeDirectChild(p, "pPr");
    const sect = pPr && composeDirectChild(pPr, "sectPr");
    if (sect) pPr.removeChild(sect); // klon już go ma — zostaje na drugim akapicie
  } else {
    np = composeNewParagraphAfter(p);
    composeMoveSectPr(p, np);
  }
  composeSetPPrChild(composeEnsurePPr(np), "pageBreakBefore", {});
  return { xml: composeSerialize(doc), count: 1 };
}

// Podział kolumny (w:br w:type="column"): przenosi tekst za kursorem do następnej kolumny.
function applyColumnBreakInXml(xml, edit) {
  const doc = composeParse(xml);
  const paragraphs = collectParagraphElements(doc.documentElement, "all");
  const p = paragraphs[edit.index];
  if (!p) return { xml, count: 0 };
  const brP = composeEl(doc, "p");
  const r = composeEl(doc, "r");
  r.appendChild(composeEl(doc, "br", { type: "column" }));
  brP.appendChild(r);
  if (edit.mode === "before") {
    p.parentNode.insertBefore(brP, p);
  } else if (edit.mode === "split") {
    const np = p.cloneNode(true);
    applyRunsToParagraphXml(p, edit.beforeRuns || []);
    applyRunsToParagraphXml(np, edit.afterRuns || []);
    const pPr = composeDirectChild(p, "pPr");
    const sect = pPr && composeDirectChild(pPr, "sectPr");
    if (sect) pPr.removeChild(sect);
    p.parentNode.insertBefore(brP, p.nextSibling);
    p.parentNode.insertBefore(np, brP.nextSibling);
  } else {
    const np = composeNewParagraphAfter(p);
    composeMoveSectPr(p, np);
    p.parentNode.insertBefore(brP, np);
  }
  return { xml: composeSerialize(doc), count: 1 };
}

// ── op "sectionBreak": Układ → Podziały → Podział sekcji (następna strona / ciągły) ─────────────
// Jak Word (tools/word-oracle/probe-section-break.js): akapit dzielony w miejscu kursora (mode jak
// pageBreak: split / after / before); ostatni akapit NOWEJ (wcześniejszej) sekcji dostaje kopię
// ustawień bieżącej sekcji RAZEM z nagłówkami i stopkami, a sekcja dalej traci odwołania do nich
// (dziedziczy — „Połącz z poprzednim”) i dostaje rodzaj podziału (w:type, „następna strona” = bez).
function applySectionBreakInXml(xml, edit) {
  const kind = edit.kind === "continuous" ? "continuous" : "nextPage";
  const doc = composeParse(xml);
  const paragraphs = collectParagraphElements(doc.documentElement, "all");
  const p = paragraphs[edit.index];
  if (!p || p.parentNode?.localName !== "body") return { xml, count: 0 }; // w tabeli / polu tekstowym Word też nie wstawia
  let last; // ostatni akapit wcześniejszej sekcji
  if (edit.mode === "split") {
    const np = p.cloneNode(true);
    applyRunsToParagraphXml(p, edit.beforeRuns || []);
    applyRunsToParagraphXml(np, edit.afterRuns || []);
    p.parentNode.insertBefore(np, p.nextSibling);
    const pPr = composeDirectChild(p, "pPr");
    const own = pPr && composeDirectChild(pPr, "sectPr");
    if (own) pPr.removeChild(own); // zostaje na drugiej części (klon)
    last = p;
  } else if (edit.mode === "before") {
    last = composeEl(doc, "p");
    p.parentNode.insertBefore(last, p);
  } else {
    const np = composeNewParagraphAfter(p);
    composeMoveSectPr(p, np);
    last = p;
  }
  const at = collectParagraphElements(doc.documentElement, "all").indexOf(last);
  const later = composeSectionAt(doc, at + 1); // sekcja, która teraz zaczyna się za podziałem
  const earlier = later.cloneNode(true);
  Array.from(later.childNodes).filter((n) => n.nodeType === 1 && (n.localName === "headerReference" || n.localName === "footerReference")).forEach((n) => later.removeChild(n));
  const type = composeDirectChild(later, "type");
  if (type) later.removeChild(type);
  if (kind === "continuous") {
    const el = composeEl(doc, "type", { val: "continuous" });
    later.insertBefore(el, Array.from(later.childNodes).find((n) => n.nodeType === 1 && !["footnotePr", "endnotePr"].includes(n.localName)) || null);
  }
  composeSetPPrChild(composeEnsurePPr(last), "sectPr", earlier);
  return { xml: composeSerialize(doc), count: 1 };
}

// Linia pozioma = pusty akapit z dolną krawędzią (tak robi to Word: „---” + Enter),
// a za nim pusty akapit do dalszego pisania.
function applyHruleInXml(xml, edit) {
  const doc = composeParse(xml);
  const paragraphs = collectParagraphElements(doc.documentElement, "all");
  const p = paragraphs[edit.index];
  if (!p) return { xml, count: 0 };
  const line = composeNewParagraphAfter(p);
  const pBdr = composeEl(doc, "pBdr");
  pBdr.appendChild(composeEl(doc, "bottom", { val: "single", sz: 8, space: 1, color: "auto" }));
  const pPr = composeEnsurePPr(line);
  composeSetPPrChild(pPr, "pBdr", pBdr);
  composeSetPPrChild(pPr, "spacing", { before: 0, after: 240 });
  const next = composeNewParagraphAfter(line);
  composeMoveSectPr(p, next);
  return { xml: composeSerialize(doc), count: 1 };
}

// ── nowy dokument ────────────────────────────────────────────────────────────
// sanitizeXmlText: znaki sterujące (np. \x0B, który Office wkłada do schowka zamiast łamania
// wiersza) robią z części niepoprawny XML — Word nie otwiera pliku
function composeXmlText(s) {
  return escXml(s);
}

// Akapit z prostego opisu: { text, style, align, bold, size, pageBreak }.
function composeParagraphXml(spec, styleIds) {
  const pPr = [];
  if (spec.style && styleIds[spec.style]) pPr.push(`<w:pStyle w:val="${styleIds[spec.style]}"/>`);
  if (spec.spacingAfter != null) pPr.push(`<w:spacing w:after="${spec.spacingAfter}"/>`);
  if (spec.align) pPr.push(`<w:jc w:val="${spec.align}"/>`);
  const rPr = [];
  if (spec.bold) rPr.push("<w:b/><w:bCs/>");
  if (spec.size) rPr.push(`<w:sz w:val="${spec.size * 2}"/><w:szCs w:val="${spec.size * 2}"/>`);
  const runs = String(spec.text || "").split("\n").map((line, i) => {
    const br = i ? "<w:br/>" : "";
    const t = line ? `<w:t xml:space="preserve">${composeXmlText(line)}</w:t>` : "";
    return `<w:r>${rPr.length ? `<w:rPr>${rPr.join("")}</w:rPr>` : ""}${br}${t}</w:r>`;
  }).join("");
  return `<w:p>${pPr.length ? `<w:pPr>${pPr.join("")}</w:pPr>` : ""}${spec.text ? runs : ""}</w:p>`;
}

// Treść szablonów w języku interfejsu. Pola {{…}} wypełnia panel „Pola {{…}}”.
function composeTemplateBody(kind, lang) {
  const pl = lang !== "en";
  const today = new Date().toLocaleDateString(pl ? "pl-PL" : "en-GB", { day: "numeric", month: "long", year: "numeric" });
  if (kind === "letter") {
    return pl ? [
      { text: "{{Imię i nazwisko}}\n{{Adres}}\n{{Kod pocztowy}} {{Miejscowość}}", spacingAfter: 240 },
      { text: `{{Miejscowość}}, ${today}`, align: "right", spacingAfter: 240 },
      { text: "{{Odbiorca}}\n{{Adres odbiorcy}}", align: "right", bold: true, spacingAfter: 360 },
      { text: "Dotyczy: {{Temat}}", bold: true, spacingAfter: 240 },
      { text: "Szanowni Państwo," },
      { text: "Treść pisma." },
      { text: "Z poważaniem,", spacingAfter: 600 },
      { text: "{{Imię i nazwisko}}" },
    ] : [
      { text: "{{Full name}}\n{{Address}}\n{{City}} {{Postcode}}", spacingAfter: 240 },
      { text: `{{City}}, ${today}`, align: "right", spacingAfter: 240 },
      { text: "{{Recipient}}\n{{Recipient address}}", align: "right", bold: true, spacingAfter: 360 },
      { text: "Re: {{Subject}}", bold: true, spacingAfter: 240 },
      { text: "Dear Sir or Madam," },
      { text: "Body of the letter." },
      { text: "Yours faithfully,", spacingAfter: 600 },
      { text: "{{Full name}}" },
    ];
  }
  if (kind === "note") {
    return pl ? [
      { text: "Tytuł dokumentu", style: "title" },
      { text: today, style: "subtitle" },
      { text: "Wprowadzenie", style: "h1" },
      { text: "Krótko: czego dotyczy dokument i dla kogo jest." },
      { text: "Najważniejsze informacje", style: "h1" },
      { text: "Szczegóły", style: "h2" },
      { text: "Treść sekcji." },
      { text: "Podsumowanie", style: "h1" },
      { text: "Wnioski i dalsze kroki." },
    ] : [
      { text: "Document title", style: "title" },
      { text: today, style: "subtitle" },
      { text: "Introduction", style: "h1" },
      { text: "In short: what this document is about and who it is for." },
      { text: "Key information", style: "h1" },
      { text: "Details", style: "h2" },
      { text: "Section text." },
      { text: "Summary", style: "h1" },
      { text: "Conclusions and next steps." },
    ];
  }
  return [{ text: "" }];
}

async function createComposeDocx(kind = "blank", lang = "pl") {
  if (!window.JSZip) throw new Error("JSZip missing");
  const styleIds = { normal: "Normal" };
  const styleXml = [COMPOSE_NORMAL_STYLE];
  COMPOSE_STYLE_KEYS.filter((k) => k !== "normal").forEach((k) => {
    const def = COMPOSE_STYLE_DEFS[k];
    styleIds[k] = def.id;
    styleXml.push(`<w:style w:type="paragraph" w:styleId="${def.id}"><w:name w:val="${def.label || def.name}"/>${def.body.replaceAll("{NORMAL}", "Normal")}</w:style>`);
  });
  const langTag = lang === "en" ? "en-GB" : "pl-PL";
  const body = composeTemplateBody(kind, lang).map((s) => composeParagraphXml(s, styleIds)).join("");
  // A4, marginesy 2,5 cm (1418 twipów) — jak w polskim Wordzie.
  const sectPr = `<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1418" w:right="1418" w:bottom="1418" w:left="1418" w:header="709" w:footer="709" w:gutter="0"/><w:cols w:space="708"/></w:sectPr>`;
  const now = new Date().toISOString().replace(/\.\d+Z$/, "Z");
  const zip = new window.JSZip();
  zip.file("[Content_Types].xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/><Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/><Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/></Types>`);
  zip.file("_rels/.rels", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/></Relationships>`);
  zip.file("word/_rels/document.xml.rels", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/></Relationships>`);
  zip.file("word/document.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="${W_NS}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><w:body>${body}${sectPr}</w:body></w:document>`);
  zip.file("word/styles.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="${W_NS}">${COMPOSE_DOC_DEFAULTS.replace('w:val="pl-PL"', `w:val="${langTag}"`)}${styleXml.join("")}</w:styles>`);
  zip.file("word/settings.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:settings xmlns:w="${W_NS}"><w:defaultTabStop w:val="708"/><w:characterSpacingControl w:val="doNotCompress"/><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat><w:themeFontLang w:val="${langTag}"/></w:settings>`);
  zip.file("docProps/core.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:title></dc:title><dc:creator></dc:creator><dcterms:created xsi:type="dcterms:W3CDTF">${now}</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">${now}</dcterms:modified></cp:coreProperties>`);
  zip.file("docProps/app.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>Documents Workbench</Application></Properties>`);
  return zip.generateAsync({ type: "uint8array", compression: "DEFLATE", compressionOptions: { level: 6 } });
}

// ── stan podglądu ────────────────────────────────────────────────────────────
let docComposeStyleClasses = new Map(); // klasa CSS akapitu → klucz stylu (odświeżane przy renderze)

function composeStyleKeyOf(p) {
  if (!p) return "normal";
  for (const cls of p.classList) {
    const key = docComposeStyleClasses.get(cls);
    if (key && COMPOSE_STYLE_KEYS.includes(key)) return key;
  }
  for (const cls of p.classList) { // nagłówek w stylu własnym pliku (np. „Rozdział” z outlineLvl)
    const level = docHeadingStyleClasses?.get?.(cls);
    if (level) return level <= 3 ? `h${level}` : "h3";
  }
  for (const cls of p.classList) { // własny styl pliku („custom:Wskazówka”)
    const key = docComposeStyleClasses.get(cls);
    if (key?.startsWith("custom:")) return key;
  }
  return "normal";
}

// Nowy akapit po Enterze na końcu nagłówka/tytułu/cytatu: zdejmij klasę stylu w podglądzie.
// Zwraca true, gdy akapit miał taki styl (plik dostaje wtedy nextNormal).
function composeStripNextStyle(newP) {
  let had = false;
  Array.from(newP.classList).forEach((cls) => {
    const key = docComposeStyleClasses.get(cls);
    // własny styl pliku zostaje (jak w Wordzie bez „następnego stylu”) — wyjście: Enter w pustym akapicie
    if ((key && key !== "normal" && !key.startsWith("custom:")) || docHeadingStyleClasses?.get?.(cls)) {
      newP.classList.remove(cls);
      had = true;
    }
  });
  return had;
}

// ── domknięcie zapisu: nowe linki ────────────────────────────────────────────
// applyRunsToParagraphXml nie ma dostępu do paczki, więc nowy adres zostawia jako
// atrybut dwb-href, a styl znakowy linku jako „__DWB_HL__”. Tu: powiązanie (rels) + styl.
const COMPOSE_REL_HYPERLINK = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink";

async function composeReadRels(zip) {
  const path = "word/_rels/document.xml.rels";
  const xml = zip.file(path) ? await zip.file(path).async("string")
    : `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>`;
  return { path, doc: composeParse(xml) };
}

function composeAddRel(relsDoc, type, target, external) {
  const root = relsDoc.documentElement;
  const rels = Array.from(root.getElementsByTagName("Relationship"));
  const hit = rels.find((r) => r.getAttribute("Type") === type && r.getAttribute("Target") === target);
  if (hit) return hit.getAttribute("Id");
  const ids = new Set(rels.map((r) => r.getAttribute("Id")));
  let n = rels.length + 1;
  while (ids.has(`rId${n}`)) n++;
  const el = relsDoc.createElementNS(root.namespaceURI, "Relationship");
  el.setAttribute("Id", `rId${n}`);
  el.setAttribute("Type", type);
  el.setAttribute("Target", target);
  if (external) el.setAttribute("TargetMode", "External");
  root.appendChild(el);
  return `rId${n}`;
}

async function composeEnsureCharStyle(zip, name, id, body) {
  const xml = await composeEnsureStylesPart(zip);
  const doc = composeParse(xml);
  const found = Array.from(doc.getElementsByTagNameNS(W_NS, "style")).find((st) => st.getAttributeNS(W_NS, "type") === "character"
    && (composeDirectChild(st, "name")?.getAttributeNS(W_NS, "val") || "").trim().toLowerCase() === name.toLowerCase());
  if (found) { zip.file("word/styles.xml", xml); return found.getAttributeNS(W_NS, "styleId"); }
  const frag = composeParse(`<w:styles xmlns:w="${W_NS}"><w:style w:type="character" w:styleId="${id}"><w:name w:val="${name}"/>${body}</w:style></w:styles>`);
  doc.documentElement.appendChild(doc.importNode(/** @type {Element} */ (frag.documentElement.firstChild), true));
  zip.file("word/styles.xml", composeSerialize(doc));
  return id;
}

async function finalizeComposeParts(zip, xml) {
  if (!xml.includes("dwb-href") && !xml.includes("__DWB_HL__")) return xml;
  if (xml.includes("__DWB_HL__")) {
    const id = await composeEnsureCharStyle(zip, "Hyperlink", "Hyperlink",
      `<w:uiPriority w:val="99"/><w:unhideWhenUsed/><w:rPr><w:color w:val="0563C1"/><w:u w:val="single"/></w:rPr>`);
    xml = xml.replaceAll('"__DWB_HL__"', `"${id}"`);
  }
  if (xml.includes("dwb-href")) {
    const doc = composeParse(xml);
    const rels = await composeReadRels(zip);
    Array.from(doc.getElementsByTagNameNS(W_NS, "hyperlink")).forEach((h) => {
      const href = h.getAttribute("dwb-href");
      if (href == null) return;
      h.removeAttribute("dwb-href");
      h.setAttributeNS(R_NS, "r:id", composeAddRel(rels.doc, COMPOSE_REL_HYPERLINK, href, true));
    });
    zip.file(rels.path, composeSerialize(rels.doc));
    xml = composeSerialize(doc);
  }
  return xml;
}

// ── op "link": wstaw / zmień / usuń link w akapicie ──────────────────────────
// { index, start, end, href? | targetIndex?, text?, remove? } — przesunięcia w tekście akapitu
// (łamanie wiersza = 1 znak, jak previewRunsToPlainText). targetIndex = akapit-cel w dokumencie
// (nagłówek): dostaje zakładkę (istniejąca zostaje użyta), link prowadzi do „#zakładka”.
// targetImage = który obraz w akapicie-celu (od 0, jak docImageTargets w podglądzie): zakładka
// obejmuje fragment z TYM obrazem (Word: zaznacz obraz → Zakładka) — przy kilku obrazach w akapicie
// albo obrazie za podziałem strony link prowadzi do właściwego, nie do początku akapitu.
const composeIsBookmarkStart = (n) => n?.localName === "bookmarkStart" && n.namespaceURI === W_NS && !/^_GoBack$/.test(n.getAttributeNS(W_NS, "name"));
// Fragmenty (w:r) z obrazem w akapicie — w kolejności, bez akapitów zagnieżdżonych (pole tekstowe).
function composeImageRuns(p) {
  return Array.from(p.getElementsByTagNameNS(W_NS, "r")).filter((r) => {
    for (let a = r.parentNode; a && a !== p; a = a.parentNode) if (a.localName === "p" && a.namespaceURI === W_NS) return false;
    return Array.from(r.getElementsByTagName("*")).some((n) => n.localName === "blip" || n.localName === "imagedata");
  });
}
// Zakładka tuż przed fragmentem (pomijając inne znaczniki zakładek między nimi).
function composeBookmarkBefore(run) {
  for (let n = run.previousSibling; n; n = n.previousSibling) {
    if (n.nodeType !== 1) continue;
    if (composeIsBookmarkStart(n)) return n;
    if (!(n.namespaceURI === W_NS && /^bookmark(Start|End)$/.test(n.localName))) return null;
  }
  return null;
}
function composeNewBookmark(doc) {
  const all = Array.from(doc.getElementsByTagNameNS(W_NS, "bookmarkStart"));
  const names = new Set(all.map((b) => b.getAttributeNS(W_NS, "name")));
  const maxId = all.reduce((m, b) => Math.max(m, parseInt(b.getAttributeNS(W_NS, "id"), 10) || 0), 0);
  let name;
  do { name = `_Ref${String(Math.floor(1e8 + Math.random() * 9e8))}`; } while (names.has(name));
  const id = String(maxId + 1);
  return { name, start: composeEl(doc, "bookmarkStart", { id, name }), end: composeEl(doc, "bookmarkEnd", { id }) };
}
function composeEnsureBookmark(doc, p) {
  // zakładka akapitu — nie ta, która stoi przy obrazie (cel linku do obrazu)
  const imageRuns = new Set(composeImageRuns(p));
  const own = Array.from(p.childNodes).find((n) => composeIsBookmarkStart(n) && ![...imageRuns].some((r) => composeBookmarkBefore(r) === n));
  if (own) return own.getAttributeNS(W_NS, "name");
  const { name, start, end } = composeNewBookmark(doc);
  const pPr = composeDirectChild(p, "pPr");
  p.insertBefore(start, pPr ? pPr.nextSibling : p.firstChild);
  p.appendChild(end);
  return name;
}
function composeEnsureImageBookmark(doc, p, nth) {
  const run = composeImageRuns(p)[nth];
  if (!run) return composeEnsureBookmark(doc, p);
  const own = composeBookmarkBefore(run);
  if (own) return own.getAttributeNS(W_NS, "name");
  const { name, start, end } = composeNewBookmark(doc);
  run.parentNode.insertBefore(start, run);
  run.parentNode.insertBefore(end, run.nextSibling);
  return name;
}

// Rozcina fragmenty tak, żeby [start, end) było osobno; zwraca { before, mid, after }.
function composeSliceRuns(runs, start, end) {
  const before = []; const mid = []; const after = [];
  let pos = 0;
  (runs || []).forEach((run) => {
    const len = run.break ? 1 : (run.text || "").length;
    const a = pos; const b = pos + len;
    pos = b;
    if (run.break) { (b <= start ? before : a >= end ? after : mid).push(run); return; }
    if (run.island) { // pole formularza — niepodzielne
      if (b <= start || (start === end && a < start)) before.push(run);
      else if (a >= end || start === end) after.push(run);
      else mid.push(run);
      return;
    }
    const cut = (from, to) => ({ ...run, text: run.text.slice(from - a, to - a) });
    if (b <= start) before.push(run);
    else if (a >= end) after.push(run);
    else {
      if (a < start) before.push(cut(a, start));
      mid.push(cut(Math.max(a, start), Math.min(b, end)));
      if (b > end) after.push(cut(end, b));
    }
  });
  return { before, mid, after };
}

function applyLinkInXml(xml, edit) {
  const doc = composeParse(xml);
  const paragraphs = collectParagraphElements(doc.documentElement, "all");
  const p = paragraphs[edit.index];
  if (!p) return { xml, count: 0 };
  /** @type {string | null} */
  let link = null;
  if (!edit.remove) {
    // gotowa zakładka (Word: Miejsce w tym dokumencie → Zakładki) albo „_top” = Początek dokumentu
    if (edit.ref && /^rel:/.test(edit.ref)) {
      link = edit.ref; // niezmieniony adres — to samo powiązanie w pliku
    } else if (edit.anchor) {
      if (edit.anchor !== "_top" && !composeFindBookmark(doc, edit.anchor)) return { xml, count: 0 };
      link = `#${edit.anchor}`;
    } else if (Number.isInteger(edit.targetIndex)) {
      const target = paragraphs[edit.targetIndex];
      if (!target) return { xml, count: 0 };
      link = `#${Number.isInteger(edit.targetImage) ? composeEnsureImageBookmark(doc, target, edit.targetImage) : composeEnsureBookmark(doc, target)}`;
    } else {
      link = String(edit.href || "").trim();
    }
    if (!link) return { xml, count: 0 };
  }
  const runs = extractRunsFromParagraphXml(p);
  const total = previewRunsToPlainText(runs).length;
  const start = Math.max(0, Math.min(total, edit.start | 0));
  const end = Math.max(start, Math.min(total, edit.end | 0));
  const { before, mid, after } = composeSliceRuns(runs, start, end);
  let middle = mid;
  const curText = previewRunsToPlainText(mid);
  if (edit.text != null && edit.text !== curText) {
    // nowy tekst linku w formatowaniu miejsca (bez dawnego linku ani wysp obrazów/pól)
    const base = { ...(mid.find((r) => !r.break && !r.island && !r.tab) || before.filter((r) => !r.break && !r.island && !r.tab).pop() || {}) };
    delete base.break;
    delete base.island;
    delete base.tab;
    middle = edit.text ? [{ ...base, text: String(edit.text) }] : [];
  }
  middle = middle.map((r) => {
    if (r.break) return r;
    const out = { ...r };
    if (link) out.link = link; else delete out.link;
    return out;
  });
  applyRunsToParagraphXml(p, [...before, ...middle, ...after]);
  // etykietka ekranowa (Word: „Etykietka ekranowa…” → w:tooltip) — na linkach tego miejsca
  if (link && edit.tooltip != null) {
    const tip = String(edit.tooltip).trim().slice(0, 255);
    Array.from(p.getElementsByTagNameNS(W_NS, "hyperlink")).forEach((h) => {
      if (h._dwbLink !== link) return;
      if (tip) h.setAttributeNS(W_NS, "w:tooltip", tip); else h.removeAttributeNS(W_NS, "tooltip");
    });
  }
  return { xml: composeSerialize(doc), count: 1 };
}

// ── op "bookmark": zakładki (Word: Wstaw → Zakładka) ─────────────────────────
// { action: "add", name, from: { index, offset }, to: { index, offset } } — zakładka obejmuje
//   tekst od–do (kursor bez zaznaczenia = pusty punkt). Ta sama nazwa już jest → zakładka
//   przenosi się w nowe miejsce (jak w Wordzie: „Dodaj” z istniejącą nazwą).
// { action: "delete", name } — usuwa zakładkę (tekst zostaje). Linki do niej przestają działać —
//   okienko ostrzega wcześniej, ile ich jest.
// Nazwa jak w Wordzie: zaczyna się literą, dalej litery, cyfry i „_”, do 40 znaków.
const BOOKMARK_NAME_RE = /^[\p{L}][\p{L}\p{N}_]{0,39}$/u;
function composeFindBookmark(doc, name) {
  return Array.from(doc.getElementsByTagNameNS(W_NS, "bookmarkStart")).find((b) => b.getAttributeNS(W_NS, "name") === name) || null;
}
function composeRemoveBookmark(doc, name) {
  const start = composeFindBookmark(doc, name);
  if (!start) return false;
  const id = start.getAttributeNS(W_NS, "id");
  Array.from(doc.getElementsByTagNameNS(W_NS, "bookmarkEnd")).filter((e) => e.getAttributeNS(W_NS, "id") === id).forEach((e) => e.parentNode.removeChild(e));
  start.parentNode.removeChild(start);
  return true;
}
// Znacznik o zerowej długości w miejscu tekstu akapitu (jak zakres komentarza: model akapitu).
function composeInsertMarker(p, offset, markerXml) {
  const runs = extractRunsFromParagraphXml(p);
  const total = previewRunsToPlainText(runs).length;
  const at = Math.max(0, Math.min(total, offset | 0));
  const { before, after } = composeSliceRuns(runs, at, at);
  applyRunsToParagraphXml(p, [...before, { island: markerXml, text: "" }, ...after]);
}
function applyBookmarkInXml(xml, edit) {
  const doc = composeParse(xml);
  const name = String(edit.name || "");
  if (edit.action === "delete") return composeRemoveBookmark(doc, name) ? { xml: composeSerialize(doc), count: 1 } : { xml, count: 0 };
  if (edit.action !== "add" || !BOOKMARK_NAME_RE.test(name)) return { xml, count: 0 };
  const paragraphs = collectParagraphElements(doc.documentElement, "all");
  let from = edit.from || {};
  let to = edit.to || from;
  if (to.index < from.index || (to.index === from.index && to.offset < from.offset)) [from, to] = [to, from];
  const pFrom = paragraphs[from.index];
  const pTo = paragraphs[to.index];
  if (!pFrom || !pTo) return { xml, count: 0 };
  composeRemoveBookmark(doc, name); // ta sama nazwa = przeniesienie
  const all = Array.from(doc.getElementsByTagNameNS(W_NS, "bookmarkStart"));
  const id = String(all.reduce((m, b) => Math.max(m, parseInt(b.getAttributeNS(W_NS, "id") || "", 10) || 0), 0) + 1);
  const esc = escXml(name);
  if (edit.whole) {
    // akapit tylko do odczytu (pole, zmiany, …) — bez przepisywania: zakładka na całe akapity
    const start = composeEl(doc, "bookmarkStart", { id, name });
    const end = composeEl(doc, "bookmarkEnd", { id });
    const pPr = composeDirectChild(pFrom, "pPr");
    pFrom.insertBefore(start, pPr ? pPr.nextSibling : pFrom.firstChild);
    pTo.appendChild(end);
  } else if (pFrom === pTo) {
    const runs = extractRunsFromParagraphXml(pFrom);
    const total = previewRunsToPlainText(runs).length;
    const a = Math.max(0, Math.min(total, from.offset | 0));
    const b = Math.max(a, Math.min(total, to.offset | 0));
    const { before, mid, after } = composeSliceRuns(runs, a, b);
    applyRunsToParagraphXml(pFrom, [...before,
      { island: `<w:bookmarkStart xmlns:w="${W_NS}" w:id="${id}" w:name="${esc}"/>`, text: "" }, ...mid,
      { island: `<w:bookmarkEnd xmlns:w="${W_NS}" w:id="${id}"/>`, text: "" }, ...after]);
  } else {
    composeInsertMarker(pTo, to.offset, `<w:bookmarkEnd xmlns:w="${W_NS}" w:id="${id}"/>`);
    composeInsertMarker(pFrom, from.offset, `<w:bookmarkStart xmlns:w="${W_NS}" w:id="${id}" w:name="${esc}"/>`);
  }
  return { xml: composeSerialize(doc), count: 1 };
}

// ── op "list": lista punktowana / numerowana / bez listy ─────────────────────
// Definicje list (numbering.xml) dopisujemy własne, rozpoznawane po w:name „DWB …” —
// kolejne listy używają ich ponownie. Numerowana lista zaczyna od 1 (startOverride), chyba że
// akapit tuż wyżej jest w tej samej numeracji — wtedy ją kontynuuje (jak w Wordzie).
const COMPOSE_LIST_NAMES = { bullet: "DWB Bullets", number: "DWB Numbering" };
const COMPOSE_BULLETS = ["•", "◦", "▪"];
const COMPOSE_NUMFMT = [["decimal", "%L."], ["lowerLetter", "%L."], ["lowerRoman", "%L."]];

// Odmiana listy z autoformatowania (jak w Wordzie: „a) ” → a), b)…, „I. ” → I., II.…, „> ” → ➢):
// { fmt, punct } dla numerowanej, { char } dla punktowanej. Pierwszy poziom w tym formacie,
// głębsze — zwykły cykl. Każda odmiana to osobna definicja („DWB Numbering lowerLetter)”).
function composeListName(kind, variant) {
  if (!variant) return COMPOSE_LIST_NAMES[kind];
  if (variant.legal) return `${COMPOSE_LIST_NAMES[kind]} 1.1.1`;
  return `${COMPOSE_LIST_NAMES[kind]} ${kind === "bullet" ? variant.char : `${variant.fmt}${variant.punct}`}`;
}

/** @type {(kind: string, id: string | number, variant?: { fmt?: string, punct?: string, char?: string, legal?: boolean } | null) => string} */
function composeAbstractNumXml(kind, id, variant = null) {
  const nsid = Math.floor(Math.random() * 0xffffffff).toString(16).toUpperCase().padStart(8, "0");
  let lvls = "";
  for (let i = 0; i < 9; i++) {
    const ind = `<w:pPr><w:ind w:left="${720 * (i + 1)}" w:hanging="360"/></w:pPr>`;
    if (kind === "bullet") {
      const ch = i === 0 && variant?.char ? variant.char : COMPOSE_BULLETS[i % 3];
      lvls += `<w:lvl w:ilvl="${i}"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="${ch}"/><w:lvlJc w:val="left"/>${ind}<w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:hint="default"/></w:rPr></w:lvl>`;
    } else {
      let [fmt, text] = COMPOSE_NUMFMT[i % 3];
      // wielopoziomowa „1. / 1.1. / 1.1.1.” (biblioteka list Worda): każdy poziom z numerami wyższych
      if (variant?.legal) {
        const lvlText = Array.from({ length: i + 1 }, (_, k) => `%${k + 1}.`).join("");
        lvls += `<w:lvl w:ilvl="${i}"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="${lvlText}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="${360 + i * 432}" w:hanging="${360 + i * 72}"/></w:pPr></w:lvl>`;
        continue;
      }
      if (variant) {
        if (i === 0 && variant.fmt) fmt = variant.fmt;
        text = `%L${variant.punct}`;
      }
      lvls += `<w:lvl w:ilvl="${i}"><w:start w:val="1"/><w:numFmt w:val="${fmt}"/><w:lvlText w:val="${text.replace("L", String(i + 1))}"/><w:lvlJc w:val="left"/>${ind}</w:lvl>`;
    }
  }
  return `<w:abstractNum w:abstractNumId="${id}"><w:nsid w:val="${nsid}"/><w:multiLevelType w:val="${variant?.legal ? "multilevel" : "hybridMultilevel"}"/><w:name w:val="${composeListName(kind, variant)}"/>${lvls}</w:abstractNum>`;
}

// ── op "listRestart" / "listContinue": numerowanie od nowa / dalej (Word: prawy przycisk na
// numerze → „Rozpocznij od nowa od 1” / „Kontynuuj numerowanie”) ─────────────────────────────
// Od nowa: ten akapit i kolejne akapity tej listy (ten sam w:num) dostają nowy w:num z tą samą
// definicją i startOverride 1. Dalej: akapity tej listy od tego miejsca przechodzą do najbliższej
// wcześniejszej listy z tą samą definicją — numery liczą się dalej.
async function applyListNumberingInZip(zip, xml, edit) {
  const numPath = "word/numbering.xml";
  if (!zip.file(numPath)) return { xml, count: 0 };
  const doc = composeParse(xml);
  const paragraphs = collectParagraphElements(doc.documentElement, "all");
  const p = paragraphs[edit.index];
  const numId = p && composeNumIdOf(p);
  if (!numId) return { xml, count: 0 };
  const numDoc = composeParse(await zip.file(numPath).async("string"));
  const idx = composeNumberingIndex(numDoc);
  const absId = idx.nums.get(numId);
  if (absId == null) return { xml, count: 0 };
  const from = paragraphs.indexOf(p);
  const run = paragraphs.slice(from).filter((x) => composeNumIdOf(x) === numId);
  const ilvl = composeDirectChild(composeDirectChild(composeDirectChild(p, "pPr"), "numPr"), "ilvl")?.getAttributeNS(W_NS, "val") || "0";
  let target;
  if (edit.op === "listRestart") {
    target = String(Array.from(idx.nums.keys()).reduce((m, k) => Math.max(m, parseInt(k, 10) || 0), 0) + 1);
    const num = composeEl(numDoc, "num", { numId: target });
    num.appendChild(composeEl(numDoc, "abstractNumId", { val: absId }));
    const ov = composeEl(numDoc, "lvlOverride", { ilvl });
    ov.appendChild(composeEl(numDoc, "startOverride", { val: 1 }));
    num.appendChild(ov);
    composeNumberingInsert(numDoc.documentElement, num);
    zip.file(numPath, composeSerialize(numDoc));
  } else {
    const prev = paragraphs.slice(0, from).reverse().map(composeNumIdOf).find((id) => id && id !== numId && idx.nums.get(id) === absId);
    if (!prev) return { xml, count: 0 };
    target = prev;
  }
  run.forEach((x) => {
    const n = composeDirectChild(composeDirectChild(composeDirectChild(x, "pPr"), "numPr"), "numId");
    n.setAttributeNS(W_NS, "w:val", target);
  });
  return { xml: composeSerialize(doc), count: run.length };
}

async function composeEnsurePart(zip, path, rootXml, contentType, relType) {
  const file = zip.file(path);
  if (file) return file.async("string");
  const ctFile = zip.file("[Content_Types].xml");
  if (ctFile) {
    let ct = await ctFile.async("string");
    if (!ct.includes(`PartName="/${path}"`)) {
      ct = ct.replace("</Types>", `<Override PartName="/${path}" ContentType="${contentType}"/></Types>`);
      zip.file("[Content_Types].xml", ct);
    }
  }
  const rels = await composeReadRels(zip);
  composeAddRel(rels.doc, relType, path.replace(/^word\//, ""), false);
  zip.file(rels.path, composeSerialize(rels.doc));
  return rootXml;
}

// Miejsce w numbering.xml zgodne ze schematem: numPicBullet* → abstractNum* → num* → numIdMacAtCleanup.
// Dawniej w:num szło na sam koniec — w pliku z Worda na Macu (w:numIdMacAtCleanup na końcu) za
// tym elementem, czyli błąd schematu (walidator Open XML SDK, audyt prawdziwych plików 2026-10-05).
function composeNumberingInsert(root, el) {
  const before = el.localName === "abstractNum" ? (composeDirectChild(root, "num") || composeDirectChild(root, "numIdMacAtCleanup")) : composeDirectChild(root, "numIdMacAtCleanup");
  root.insertBefore(el, before || null);
}

function composeNumberingIndex(numDoc) {
  const abstracts = new Map(); // abstractNumId → { el, name }
  Array.from(numDoc.getElementsByTagNameNS(W_NS, "abstractNum")).forEach((a) => {
    abstracts.set(a.getAttributeNS(W_NS, "abstractNumId"), { el: a, name: composeDirectChild(a, "name")?.getAttributeNS(W_NS, "val") || "" });
  });
  const nums = new Map(); // numId → abstractNumId
  Array.from(numDoc.getElementsByTagNameNS(W_NS, "num")).forEach((n) => {
    nums.set(n.getAttributeNS(W_NS, "numId"), composeDirectChild(n, "abstractNumId")?.getAttributeNS(W_NS, "val"));
  });
  return { abstracts, nums };
}

// Rodzaj listy akapitu: "bullet" / "number" / null.
function composeParagraphListKind(p, idx) {
  const numPr = composeDirectChild(composeDirectChild(p, "pPr") || p, "numPr");
  if (!numPr) return null;
  const numId = composeDirectChild(numPr, "numId")?.getAttributeNS(W_NS, "val");
  if (!numId || numId === "0") return null;
  const ilvl = composeDirectChild(numPr, "ilvl")?.getAttributeNS(W_NS, "val") || "0";
  const abs = idx.abstracts.get(idx.nums.get(numId));
  const lvl = abs && Array.from(abs.el.getElementsByTagNameNS(W_NS, "lvl")).find((l) => l.getAttributeNS(W_NS, "ilvl") === ilvl);
  const fmt = lvl && composeDirectChild(lvl, "numFmt")?.getAttributeNS(W_NS, "val");
  return fmt === "bullet" ? "bullet" : fmt && fmt !== "none" ? "number" : "number";
}

const composeNumIdOf = (p) => composeDirectChild(composeDirectChild(composeDirectChild(p, "pPr") || p, "numPr") || p, "numId")?.getAttributeNS(W_NS, "val") || null;

// Ręcznie wpisany punktor na początku akapitu („• tekst”, „▪<tab>tekst”) — przy włączeniu listy Word
// go usuwa (zostaje numer / punktor listy, nie „1. • tekst”). Nagranie Mateusza 2026-11-17.
// Zwykle tylko znaki punktorów — „- ” i „1. ” bywają treścią. broad (Opcje wklejania → „Zamień na
// listę”, wyraźny wybór): też „1.”, „1)”, „a)”, „-”, „–”, „*”.
const COMPOSE_MANUAL_BULLET = /^[\u2022\u25E6\u25AA\u25AB\u25CF\u25CB\u25A0\u25A1\u25C6\u25C7\u25BA\u27A2\u2023\u2043\u00B7]/;
const COMPOSE_MANUAL_MARKER = /^(?:[\u2022\u25E6\u25AA\u25AB\u25CF\u25CB\u25A0\u25A1\u25C6\u25C7\u25BA\u27A2\u2023\u2043\u00B7*\-\u2013]|\d{1,3}[.)]|[a-zA-Z][.)])/;
function composeStripManualBullet(p, broad = false) {
  // tekst akapitu w kolejności: w:t (zwykły tekst) i w:tab; bez usuniętego tekstu (w:del)
  const inDel = (n) => { for (let a = n.parentNode; a && a !== p; a = a.parentNode) if (a.localName === "del" || a.localName === "moveFrom") return true; return false; };
  const nodes = Array.from(p.getElementsByTagNameNS(W_NS, "*")).filter((n) => (n.localName === "t" || n.localName === "tab") && n.parentNode?.localName === "r" && !inDel(n));
  const first = nodes.findIndex((n) => n.localName === "tab" || n.textContent.length);
  if (first < 0 || nodes[first].localName !== "t") return false;
  const t0 = nodes[first];
  const m = (broad ? COMPOSE_MANUAL_MARKER : COMPOSE_MANUAL_BULLET).exec(t0.textContent);
  if (!m) return false;
  // po znaczniku musi być odstęp (spacja albo tabulator) — „•tekst”, „1.5 m” to treść
  const rest = t0.textContent.slice(m[0].length);
  const nextTab = nodes[first + 1]?.localName === "tab" ? nodes[first + 1] : null;
  if (rest.length ? !/^[ \u00A0\t]/.test(rest) : !nextTab && !/^[ \u00A0]/.test(nodes[first + 1]?.textContent || "")) return false;
  t0.textContent = rest.replace(/^[ \u00A0\t]+/, "");
  if (!rest.length) {
    if (nextTab) nextTab.parentNode.removeChild(nextTab);
    else if (nodes[first + 1]) nodes[first + 1].textContent = nodes[first + 1].textContent.replace(/^[ \u00A0]+/, "");
  }
  return true;
}

async function applyListInZip(zip, xml, edit) {
  // kilka list naraz, jednym krokiem Cofnij (Opcje wklejania): każda grupa jak osobne włączenie listy
  if (Array.isArray(edit.groups)) {
    let out = xml, n = 0;
    for (const g of edit.groups) {
      const r = await applyListInZip(zip, out, { ...edit, groups: null, indices: g.indices, kind: g.kind || edit.kind });
      out = r.xml;
      n += r.count;
    }
    return { xml: out, count: n, kind: edit.kind };
  }
  const doc = composeParse(xml);
  const paragraphs = collectParagraphElements(doc.documentElement, "all");
  let targets = (edit.indices || []).map((i) => paragraphs[i]).filter(Boolean);
  if (!targets.length) return { xml, count: 0 };
  // format z biblioteki przy kursorze w liście: cała lista (wszystkie akapity tego w:num), jak w Wordzie
  const wholeId = edit.wholeList ? composeNumIdOf(targets[0]) : null;
  if (wholeId) targets = paragraphs.filter((p) => composeNumIdOf(p) === wholeId);
  const numPath = "word/numbering.xml";
  let numXml = zip.file(numPath) ? await zip.file(numPath).async("string") : null;
  const numDoc = composeParse(numXml || `<w:numbering xmlns:w="${W_NS}"/>`);
  const idx = composeNumberingIndex(numDoc);
  let kind = edit.kind;
  // przełącznik: wszystkie zaznaczone już są taką listą → zdejmij listę
  if (edit.toggle && kind !== "none" && targets.every((p) => composeParagraphListKind(p, idx) === kind)) kind = "none";
  if (kind === "none") {
    let n = 0;
    // keepIndent (Backspace na początku punktu): jak w Wordzie numer znika, a akapit zostaje
    // wcięty tam, gdzie zaczynał się tekst punktu — dopiero kolejny Backspace zdejmuje wcięcie
    // toMargin (Enter w pustym punkcie): od razu do lewego marginesu — też wcięcie stylu
    // „Akapit z listą” (Word tak robi; dawniej akapit zostawał wcięty o 1,27 cm)
    const needLayout = edit.keepIndent || edit.toMargin;
    const stylesDoc = needLayout && zip.file("word/styles.xml") ? composeParse(await zip.file("word/styles.xml").async("string")) : null;
    targets.forEach((p) => {
      const pPr = composeDirectChild(p, "pPr");
      const layout = needLayout ? composeParaLayout(p, stylesDoc, numDoc) : null;
      if (pPr && composeDirectChild(pPr, "numPr")) {
        composeSetPPrChild(pPr, "numPr", null);
        n++;
        if (edit.keepIndent) composeApplyLayout(p, pPr, { ind: { left: Math.max(0, layout?.left || 0), hanging: 0 } }, null);
        else if (edit.toMargin) {
          // wcięcie, które zostałoby bez numeracji (styl, bezpośrednie w:ind)
          const rest = composeParaLayout(p, stylesDoc, numDoc);
          if ((rest.left || 0) > 0 || (rest.hanging || 0) > 0 || (rest.firstLine || 0) > 0) composeApplyLayout(p, pPr, { ind: { left: 0, hanging: 0 } }, null);
        }
      }
      // styl „Akapit z listą” bez listy to tylko wcięcie — zostaje (jak w Wordzie)
    });
    return { xml: n ? composeSerialize(doc) : xml, count: n, kind };
  }
  // definicja (abstractNum) tego rodzaju
  const variant = edit.variant && (kind === "bullet" ? edit.variant.char : edit.variant.fmt || edit.variant.legal) ? edit.variant : null;
  const listName = composeListName(kind, variant);
  let absId = Array.from(idx.abstracts.entries()).find(([, a]) => a.name === listName)?.[0];
  const root = numDoc.documentElement;
  if (absId == null) {
    absId = String(Array.from(idx.abstracts.keys()).reduce((m, k) => Math.max(m, parseInt(k, 10) || 0), -1) + 1);
    const frag = composeParse(`<w:numbering xmlns:w="${W_NS}">${composeAbstractNumXml(kind, absId, variant)}</w:numbering>`);
    composeNumberingInsert(root, numDoc.importNode(/** @type {Element} */ (frag.documentElement.firstChild), true)); // abstractNum przed num (schemat)
  }
  const newNum = (restart) => {
    const id = String(Array.from(idx.nums.keys()).reduce((m, k) => Math.max(m, parseInt(k, 10) || 0), 0) + 1);
    const num = composeEl(numDoc, "num", { numId: id });
    num.appendChild(composeEl(numDoc, "abstractNumId", { val: absId }));
    if (restart) {
      const ov = composeEl(numDoc, "lvlOverride", { ilvl: 0 });
      ov.appendChild(composeEl(numDoc, "startOverride", { val: 1 }));
      num.appendChild(ov);
    }
    composeNumberingInsert(root, num);
    idx.nums.set(id, absId);
    return id;
  };
  // numer listy: kontynuacja akapitu wyżej (ta sama definicja) albo nowy
  const first = paragraphs.indexOf(targets[0]);
  const prev = first > 0 ? paragraphs[first - 1] : null;
  const prevNumId = prev && composeDirectChild(composeDirectChild(composeDirectChild(prev, "pPr") || prev, "numPr") || prev, "numId")?.getAttributeNS(W_NS, "val");
  let numId = !wholeId && prevNumId && idx.nums.get(prevNumId) === absId ? prevNumId : null;
  if (!numId && kind === "bullet") numId = Array.from(idx.nums.entries()).find(([, a]) => a === absId)?.[0] || null;
  if (!numId) numId = newNum(kind === "number" && !wholeId);
  targets.forEach((p) => {
    composeStripManualBullet(p, !!edit.stripMarkers);
    const pPr = composeEnsurePPr(p);
    const old = composeDirectChild(pPr, "numPr");
    const ilvl = old && composeDirectChild(old, "ilvl")?.getAttributeNS(W_NS, "val");
    const numPr = composeEl(doc, "numPr");
    numPr.appendChild(composeEl(doc, "ilvl", { val: ilvl || 0 }));
    numPr.appendChild(composeEl(doc, "numId", { val: numId }));
    composeSetPPrChild(pPr, "numPr", numPr);
  });
  numXml = await composeEnsurePart(zip, numPath, composeSerialize(numDoc),
    "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml",
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering");
  zip.file(numPath, composeSerialize(numDoc));
  return { xml: composeSerialize(doc), count: targets.length, kind };
}

// Czy w podglądzie jest spis treści (akapity w stylach „toc 1–3”).
function composeHasToc() {
  const host = docCanvasEl?.querySelector(".docx-preview-host");
  if (!host) return false;
  return collectPreviewParagraphElements(host).some((p) => Array.from(p.classList).some((c) => COMPOSE_TOC_KEYS.includes(docComposeStyleClasses.get(c))));
}

// ── op "toc": spis treści — wstaw albo zaktualizuj ───────────────────────────
// Prawdziwe pole Worda TOC \o "1-3" \h \z \u: wpisy z linkami do zakładek przy nagłówkach i
// numerami stron z podglądu (pages: { indeksAkapitu: strona }). Word i tak przelicza je przy
// „Aktualizuj pole”. Istniejący spis (pole TOC) jest podmieniany w miejscu — także ten z Worda.
function composeHeadingLevels(stylesDoc) {
  const styles = new Map();
  if (stylesDoc) Array.from(stylesDoc.getElementsByTagNameNS(W_NS, "style")).forEach((st) => {
    if (st.getAttributeNS(W_NS, "type") !== "paragraph") return;
    const id = st.getAttributeNS(W_NS, "styleId");
    const pPr = composeDirectChild(st, "pPr");
    const ol = pPr && composeDirectChild(pPr, "outlineLvl")?.getAttributeNS(W_NS, "val");
    styles.set(id, {
      name: (composeDirectChild(st, "name")?.getAttributeNS(W_NS, "val") || "").toLowerCase(),
      basedOn: composeDirectChild(st, "basedOn")?.getAttributeNS(W_NS, "val"),
      outline: ol == null ? null : Number(ol),
    });
  });
  const levelOf = (id, depth = 0) => {
    const st = styles.get(id);
    if (!st || depth > 12) return 0;
    if (Number.isFinite(st.outline)) return st.outline < 9 ? st.outline + 1 : 0;
    const m = st.name.match(/^heading\s*(\d)$/);
    if (m) return Number(m[1]);
    return st.basedOn ? levelOf(st.basedOn, depth + 1) : 0;
  };
  return (p) => {
    const pPr = composeDirectChild(p, "pPr");
    const direct = pPr && composeDirectChild(pPr, "outlineLvl")?.getAttributeNS(W_NS, "val");
    if (direct != null) { const n = Number(direct); return n < 9 ? n + 1 : 0; }
    const sid = pPr && composeDirectChild(pPr, "pStyle")?.getAttributeNS(W_NS, "val");
    return sid ? levelOf(sid) : 0;
  };
}

function composeFieldInstr(beginRun) {
  let instr = "";
  for (let n = beginRun.nextSibling; n; n = n.nextSibling) {
    if (n.nodeType !== 1) continue;
    if (composeDirectChild(n, "fldChar")) break;
    Array.from(n.getElementsByTagNameNS(W_NS, "instrText")).forEach((it) => { instr += it.textContent || ""; });
  }
  return instr.trim();
}

// [akapit z początkiem pola TOC, akapit z jego końcem] albo null.
function composeFindToc(paragraphs) {
  for (let i = 0; i < paragraphs.length; i++) {
    const begin = Array.from(paragraphs[i].getElementsByTagNameNS(W_NS, "fldChar")).find((fc) => fc.getAttributeNS(W_NS, "fldCharType") === "begin");
    if (!begin || !/^TOC\b/i.test(composeFieldInstr(begin.parentNode))) continue;
    let depth = 0;
    let started = false;
    for (let j = i; j < paragraphs.length; j++) {
      for (const fc of Array.from(paragraphs[j].getElementsByTagNameNS(W_NS, "fldChar"))) {
        if (!started) { if (fc === begin) started = true; else continue; }
        const type = fc.getAttributeNS(W_NS, "fldCharType");
        if (type === "begin") depth++;
        else if (type === "end" && --depth === 0) return [i, j];
      }
    }
    return null;
  }
  return null;
}

async function applyTocInZip(zip, xml, edit) {
  const doc = composeParse(xml);
  const body = doc.getElementsByTagNameNS(W_NS, "body")[0];
  const paragraphs = collectParagraphElements(doc.documentElement, "all");
  /** @type {Map<any, any> & { stylesDirty?: boolean, stylesXml?: string }} */
  const cache = new Map();
  const ids = {};
  for (const k of ["tocHeading", ...COMPOSE_TOC_KEYS]) ids[k] = await composeEnsureStyle(zip, k, cache);
  const stylesDoc = composeParse(cache.stylesXml);
  const levelOf = composeHeadingLevels(stylesDoc);
  const existing = composeFindToc(paragraphs);
  const inToc = (i) => existing && i >= existing[0] && i <= existing[1];
  const pages = edit.pages || {};
  const heads = [];
  paragraphs.forEach((p, i) => {
    if (inToc(i) || p.parentNode !== body) return; // nagłówki w tabelach pomijamy (jak domyślnie Word)
    const level = levelOf(p);
    const text = getParagraphText(p).replace(/\s+/g, " ").trim();
    if (level >= 1 && level <= 3 && text) heads.push({ p, i, level, text });
  });
  // tabulator do prawego marginesu z kropkami — marginesy SEKCJI, w której stoi spis (dawniej
  // zawsze ostatniej sekcji dokumentu: spis na pionowej stronie przed sekcją poziomą wyjeżdżał
  // numerami stron za margines)
  const sect = composeDirectChild(body, "sectPr");
  const tabPos = Math.max(2000, composeTextWidthTwips(doc, paragraphs[existing ? existing[0] : edit.index] || null));
  const run = (inner) => { const r = composeEl(doc, "r"); inner.forEach((c) => r.appendChild(c)); return r; };
  const text = (s) => { const t = composeEl(doc, "t"); t.setAttribute("xml:space", "preserve"); t.textContent = s; return t; };
  const fld = (type) => run([composeEl(doc, "fldChar", { fldCharType: type })]);
  const entries = heads.map((h) => {
    const bm = composeEnsureBookmark(doc, h.p);
    const p = composeEl(doc, "p");
    const pPr = composeEnsurePPr(p);
    composeSetPPrChild(pPr, "pStyle", { val: ids[`toc${h.level}`] });
    const tabs = composeEl(doc, "tabs");
    tabs.appendChild(composeEl(doc, "tab", { val: "right", leader: "dot", pos: tabPos }));
    composeSetPPrChild(pPr, "tabs", tabs);
    const hl = composeEl(doc, "hyperlink", { anchor: bm, history: 1 });
    hl.appendChild(run([text(h.text)]));
    hl.appendChild(run([composeEl(doc, "tab")]));
    hl.appendChild(run([text(pages[h.i] ? String(pages[h.i]) : "")]));
    p.appendChild(hl);
    return p;
  });
  if (!entries.length) {
    const p = composeEl(doc, "p");
    composeSetPPrChild(composeEnsurePPr(p), "pStyle", { val: ids.toc1 });
    p.appendChild(run([text(edit.emptyText || "—")]));
    entries.push(p);
  }
  // pole: początek w pierwszym wpisie, koniec w ostatnim
  const instr = composeEl(doc, "instrText");
  instr.setAttribute("xml:space", "preserve");
  instr.textContent = ' TOC \\o "1-3" \\h \\z \\u ';
  const first = entries[0];
  const afterPPr = composeDirectChild(first, "pPr")?.nextSibling || null;
  [fld("begin"), run([instr]), fld("separate")].forEach((r) => first.insertBefore(r, afterPPr));
  entries[entries.length - 1].appendChild(fld("end"));
  if (existing) {
    const [a, b] = existing;
    const anchor = paragraphs[a];
    entries.forEach((p) => anchor.parentNode.insertBefore(p, anchor));
    for (let i = a; i <= b; i++) {
      const old = paragraphs[i];
      composeMoveSectPr(old, entries[entries.length - 1]);
      old.parentNode.removeChild(old);
    }
  } else {
    const at = paragraphs[edit.index] || null;
    const parent = at ? at.parentNode : body;
    const before = at || sect;
    const title = composeEl(doc, "p");
    composeSetPPrChild(composeEnsurePPr(title), "pStyle", { val: ids.tocHeading });
    title.appendChild(run([text(edit.title || "Spis treści")]));
    [title, ...entries].forEach((p) => parent.insertBefore(p, before));
  }
  if (cache.stylesDirty) zip.file("word/styles.xml", cache.stylesXml);
  return { xml: composeSerialize(doc), count: 1, updated: !!existing };
}

// ── op "formInsert": nowe pole formularza w miejscu kursora ──────────────────
// Kontrolka zawartości jak z Worda (Deweloper → Formanty): tekst / lista / data / pole wyboru,
// z tekstem zastępczym w stylu „Tekst zastępczy”. Do akapitu trafia jako pole-wyspa.
const COMPOSE_W14 = "http://schemas.microsoft.com/office/word/2010/wordml";
const COMPOSE_PH = {
  pl: { text: "Kliknij lub naciśnij tutaj, aby wprowadzić tekst.", date: "Kliknij lub naciśnij, aby wprowadzić datę.", dropdown: "Wybierz element." },
  en: { text: "Click or tap here to enter text.", date: "Click or tap to enter a date.", dropdown: "Choose an item." },
};

function composeSdtXml(edit, phStyleId) {
  const ph = COMPOSE_PH[edit.lang === "en" ? "en" : "pl"];
  const id = String(Math.floor(1e8 + Math.random() * 9e8));
  const label = edit.label ? `<w:alias w:val="${escXml(edit.label)}"/><w:tag w:val="${escXml(edit.label)}"/>` : "";
  const lockVal = ["contentLocked", "sdtContentLocked", "sdtLocked"].includes(edit.lock) ? edit.lock : "";
  const lockXml = lockVal ? `<w:lock w:val="${lockVal}"/>` : "";
  const phRun = (text) => `<w:r><w:rPr><w:rStyle w:val="${phStyleId}"/></w:rPr><w:t xml:space="preserve">${composeXmlText(text)}</w:t></w:r>`;
  let pr = "";
  let content = "";
  if (edit.kind === "checkbox") {
    pr = `<w14:checkbox><w14:checked w14:val="${edit.checked ? 1 : 0}"/><w14:checkedState w14:val="2612" w14:font="MS Gothic"/><w14:uncheckedState w14:val="2610" w14:font="MS Gothic"/></w14:checkbox>`;
    content = `<w:r><w:rPr><w:rFonts w:ascii="MS Gothic" w:eastAsia="MS Gothic" w:hAnsi="MS Gothic" w:hint="eastAsia"/></w:rPr><w:t>${edit.checked ? "☒" : "☐"}</w:t></w:r>`;
    return `<w:sdt xmlns:w="${W_NS}" xmlns:w14="${COMPOSE_W14}"><w:sdtPr>${label}<w:id w:val="${id}"/>${lockXml}${pr}</w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`;
  }
  if (edit.kind === "date") {
    pr = `<w:date><w:dateFormat w:val="dd.MM.yyyy"/><w:lid w:val="${edit.lang === "en" ? "en-GB" : "pl-PL"}"/><w:storeMappedDataAs w:val="dateTime"/><w:calendar w:val="gregorian"/></w:date>`;
    content = phRun(ph.date);
  } else if (edit.kind === "dropdown" || edit.kind === "comboBox") {
    const tag = edit.kind === "comboBox" ? "comboBox" : "dropDownList";
    const items = (edit.options || []).map((o) => String(o).trim()).filter(Boolean);
    pr = `<w:${tag}><w:listItem w:displayText="${escXml(ph.dropdown)}" w:value=""/>${items.map((o) => `<w:listItem w:displayText="${escXml(o)}" w:value="${escXml(o)}"/>`).join("")}</w:${tag}>`;
    content = phRun(ph.dropdown);
  } else {
    pr = edit.multiLine ? '<w:text w:multiLine="1"/>' : "<w:text/>";
    content = phRun(ph.text);
  }
  return `<w:sdt xmlns:w="${W_NS}"><w:sdtPr>${label}<w:id w:val="${id}"/>${lockXml}<w:showingPlcHdr/>${pr}</w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`;
}

async function applyFormInsertInZip(zip, xml, edit) {
  const doc = composeParse(xml);
  const paragraphs = collectParagraphElements(doc.documentElement, "all");
  const p = paragraphs[edit.index];
  if (!p || !["text", "date", "dropdown", "comboBox", "checkbox"].includes(edit.kind)) return { xml, count: 0 };
  const phId = await composeEnsureCharStyle(zip, "Placeholder Text", "PlaceholderText",
    `<w:uiPriority w:val="99"/><w:semiHidden/><w:rPr><w:color w:val="666666"/></w:rPr>`);
  const sdtXml = composeSdtXml(edit, phId);
  const sdtEl = composeParse(sdtXml).documentElement;
  const runs = extractRunsFromParagraphXml(p);
  const total = previewRunsToPlainText(runs).length;
  const at = Math.max(0, Math.min(total, edit.offset | 0));
  const { before, after } = composeSliceRuns(runs, at, at);
  const island = { island: new XMLSerializer().serializeToString(sdtEl), text: ffText(ffKid(sdtEl, "sdtContent")) };
  applyRunsToParagraphXml(p, [...before, island, ...after]);
  return { xml: composeSerialize(doc), count: 1 };
}

// ── op "snippetInsert": snippet z polami formularza Worda (snippet-suggest.js) ─────────
// edit: { index, offset, deleteLen (wpisany „!nazwa” od offset), parts: [{ text } | { field:
// { kind, options, label } }], style (wygląd tekstu w miejscu kursora), lang }. Tekst → fragmenty
// (łamania wierszy z „\n”), pole → kontrolka jak z „Wstaw → pole formularza” (wyspa).
async function applySnippetInsertInZip(zip, xml, edit) {
  const doc = composeParse(xml);
  const paragraphs = collectParagraphElements(doc.documentElement, "all");
  const p = paragraphs[edit.index];
  if (!p || !Array.isArray(edit.parts)) return { xml, count: 0 };
  const needPh = edit.parts.some((x) => x.field && x.field.kind !== "checkbox");
  const phId = needPh ? await composeEnsureCharStyle(zip, "Placeholder Text", "PlaceholderText",
    `<w:uiPriority w:val="99"/><w:semiHidden/><w:rPr><w:color w:val="666666"/></w:rPr>`) : "PlaceholderText";
  const runs = extractRunsFromParagraphXml(p);
  const total = previewRunsToPlainText(runs).length;
  const at = Math.max(0, Math.min(total, edit.offset | 0));
  const { before } = composeSliceRuns(runs, at, at);
  const { after } = composeSliceRuns(runs, Math.min(total, at + Math.max(0, edit.deleteLen | 0)), Math.min(total, at + Math.max(0, edit.deleteLen | 0)));
  const style = edit.style || {};
  const mid = [];
  edit.parts.forEach((part) => {
    if (part.field) {
      const kind = ["text", "date", "dropdown", "checkbox"].includes(part.field.kind) ? part.field.kind : "text";
      const sdtEl = composeParse(composeSdtXml({ kind, options: part.field.options, label: part.field.label, lang: edit.lang }, phId)).documentElement;
      mid.push({ island: new XMLSerializer().serializeToString(sdtEl), text: ffText(ffKid(sdtEl, "sdtContent")) });
      return;
    }
    const text = String(part.text || "").split(edit.cursorMark || "\uE000").join("");
    text.split("\n").forEach((line, i) => {
      if (i) mid.push({ break: true });
      if (line) mid.push({ text: line, ...style });
    });
  });
  applyRunsToParagraphXml(p, [...before, ...mid, ...after]);
  return { xml: composeSerialize(doc), count: 1 };
}

// ── op "pageVAlign": wyrównanie strony w pionie (Word: Ustawienia strony → Układ) ─────────
// Sekcja akapitu z kursorem: w:vAlign top (domyślne — bez wpisu) / center / both / bottom.
function applyPageVAlignInXml(xml, edit) {
  const doc = composeParse(xml);
  const paragraphs = collectParagraphElements(doc.documentElement, "all");
  if (!["top", "center", "both", "bottom"].includes(edit.val)) return { xml, count: 0 };
  /** @type {any} */
  let sect = null;
  for (let i = Math.max(0, edit.index | 0); i < paragraphs.length && !sect; i++) {
    const pPr = composeDirectChild(paragraphs[i], "pPr");
    sect = pPr && composeDirectChild(pPr, "sectPr");
  }
  if (!sect) sect = composeDirectChild(doc.getElementsByTagNameNS(W_NS, "body")[0], "sectPr");
  if (!sect) return { xml, count: 0 };
  const old = composeDirectChild(sect, "vAlign");
  if (old) sect.removeChild(old);
  if (edit.val !== "top") {
    const after = ["noEndnote", "titlePg", "textDirection", "bidi", "rtlGutter", "docGrid", "printerSettings", "sectPrChange"].map((n) => composeDirectChild(sect, n)).find(Boolean);
    sect.insertBefore(composeEl(doc, "vAlign", { val: edit.val }), after || null);
  }
  return { xml: composeSerialize(doc), count: 1 };
}

// ── op "pageSetup": marginesy, orientacja, rozmiar papieru (Word: Układ → Marginesy / Orientacja / Rozmiar)
// Sekcja akapitu z kursorem (scope „section”, jak Word dla bieżącej sekcji) albo wszystkie
// (scope „all” — „Zastosuj do: cały dokument”). Wartości w twipach (1 cm = 567).
// margins: { top, bottom, left, right }; orient: "portrait" | "landscape" (zmiana obraca kartkę
// i marginesy: górny↔lewy, dolny↔prawy — jak Word); size: { w, h } w pionie.
const COMPOSE_SECTPR_AFTER_PGMAR = ["paperSrc", "pgBorders", "lnNumType", "pgNumType", "cols", "formProt", "vAlign", "noEndnote", "titlePg", "textDirection", "bidi", "rtlGutter", "docGrid", "printerSettings", "sectPrChange"];
function composeAllSections(doc) {
  const out = [];
  collectParagraphElements(doc.documentElement, "all").forEach((p) => {
    const pPr = composeDirectChild(p, "pPr");
    const s = pPr && composeDirectChild(pPr, "sectPr");
    if (s) out.push(s);
  });
  const body = composeDirectChild(doc.getElementsByTagNameNS(W_NS, "body")[0], "sectPr");
  if (body) out.push(body);
  return out;
}
function composeSectionAt(doc, index) {
  const paragraphs = collectParagraphElements(doc.documentElement, "all");
  for (let i = Math.max(0, index | 0); i < paragraphs.length; i++) {
    const pPr = composeDirectChild(paragraphs[i], "pPr");
    const s = pPr && composeDirectChild(pPr, "sectPr");
    if (s) return s;
  }
  const body = doc.getElementsByTagNameNS(W_NS, "body")[0];
  let s = composeDirectChild(body, "sectPr");
  if (!s) { s = doc.createElementNS(W_NS, "w:sectPr"); body.appendChild(s); }
  return s;
}
// Ustawienia strony sekcji (do zaznaczenia w menu); brak wpisów = A4 pionowo, marginesy 2,5 cm.
function composeSectionPageSetup(doc, index) {
  const sect = composeSectionAt(doc, index);
  const pgSz = composeDirectChild(sect, "pgSz");
  const mar = composeDirectChild(sect, "pgMar");
  const num = (el, a, d) => { const v = parseInt(el?.getAttributeNS(W_NS, a) || "", 10); return Number.isFinite(v) ? v : d; };
  const w = num(pgSz, "w", 11906), h = num(pgSz, "h", 16838);
  return {
    w, h, orient: pgSz?.getAttributeNS(W_NS, "orient") === "landscape" || w > h ? "landscape" : "portrait",
    top: num(mar, "top", 1418), bottom: num(mar, "bottom", 1418), left: num(mar, "left", 1418), right: num(mar, "right", 1418),
    sections: composeAllSections(doc).length || 1,
    cols: composeSectionCols(sect),
  };
}
// ── op "pageBorders": obramowanie strony (Word: Obramowanie i cieniowanie → Obramowanie strony) ─────────
// { index, scope: "section" | "all", display, from, sides: ["top", …], val, sz (1/8 pt), space (pt), color, shadow,
//   keep: ["val", "color", …] } — sides puste = bez ramki. `keep`: pola, których człowiek nie ruszył; istniejąca
// linia zachowuje w nich swoje wartości (boki bywają różne). Reszta atrybutów (w:zOrder…) i inne sekcje bez zmian.
function applyPageBordersInXml(xml, edit) {
  const doc = composeParse(xml);
  const targets = edit.scope === "all" ? composeAllSections(doc) : [composeSectionAt(doc, edit.index)];
  if (!targets.length) targets.push(composeSectionAt(doc, 0));
  const sides = dwbPageBorders.SIDES.filter((s) => (edit.sides || []).includes(s));
  const kept = new Set(edit.keep || []);
  let count = 0;
  for (const sect of targets) {
    let box = composeDirectChild(sect, "pgBorders");
    if (!sides.length) {
      if (box) { sect.removeChild(box); count++; }
      continue;
    }
    if (!box) {
      box = composeEl(doc, "pgBorders");
      const later = COMPOSE_SECTPR_ORDER.slice(COMPOSE_SECTPR_ORDER.indexOf("pgBorders") + 1);
      sect.insertBefore(box, later.map((n) => composeDirectChild(sect, n)).find(Boolean) || null);
    }
    const set = (el, name, v) => { if (v == null) el.removeAttributeNS(W_NS, name); else el.setAttributeNS(W_NS, `w:${name}`, String(v)); };
    set(box, "display", ["firstPage", "notFirstPage"].includes(edit.display) ? edit.display : null);
    set(box, "offsetFrom", edit.from === "page" ? "page" : "text");
    dwbPageBorders.SIDES.forEach((s, i) => {
      const old = composeDirectChild(box, s);
      if (!sides.includes(s)) { if (old) box.removeChild(old); return; }
      const line = old && dwbPageBorders.LINES[composeWAttr(old, "val") || ""] ? old : null;
      const el = line || composeEl(doc, s);
      const put = (name, v) => { if (!line || !kept.has(name)) set(el, name, v); };
      put("val", dwbPageBorders.LINES[edit.val] ? edit.val : "single");
      put("sz", Math.max(2, Math.min(96, Math.round(edit.sz) || 4)));
      put("space", Math.max(0, Math.min(31, Math.round(edit.space) || 0)));
      put("color", /^[0-9a-f]{6}$/i.test(edit.color || "") ? edit.color : "auto");
      if (line && !kept.has("color")) ["themeColor", "themeTint", "themeShade"].forEach((n) => { set(el, n, null); });
      put("shadow", edit.shadow ? "1" : null);
      if (line) return;
      if (old) box.replaceChild(el, old); // ramka artystyczna → zwykła linia
      else box.insertBefore(el, dwbPageBorders.SIDES.slice(i + 1).map((n) => composeDirectChild(box, n)).find(Boolean) || null);
    });
    count++;
  }
  return { xml: composeSerialize(doc), count };
}
// Ramka sekcji akapitu do okienka: { borders, art (ta sekcja), artAny (cały plik), header / footer (odległość w twipach albo null) }
function composeSectionPageBorders(doc, index, evenOdd = false) {
  const sects = composeSectPrs(doc);
  const si = composeSectionIndexAt(doc, sects, index);
  const all = sects.map((s) => dwbPageBorders.read(composeDirectChild(s, "pgBorders")));
  const mar = sects[si] && composeDirectChild(sects[si], "pgMar");
  const titlePg = sects[si] && composeDirectChild(sects[si], "titlePg");
  // wersje, które są na jakiejś stronie sekcji: „pierwsza” tylko przy w:titlePg, „parzysta” tylko gdy plik ją włącza
  const types = ["default", ...(titlePg && !/^(0|false|off)$/i.test(composeWAttr(titlePg, "val") || "") ? ["first"] : []), ...(evenOdd ? ["even"] : [])];
  const dist = (kind) => (types.some((type) => composeHfRefSeen(sects, si, kind, type)) ? composeWInt(mar, kind) ?? 709 : null);
  return { borders: all[si] || null, art: dwbPageBorders.hasArt(all[si]), artAny: all.some((b) => dwbPageBorders.hasArt(b)), header: dist("header"), footer: dist("footer") };
}

// Kolumny sekcji: { num, sep } (brak w:cols / w:num = jedna)
function composeSectionCols(sect) {
  const cols = composeDirectChild(sect, "cols");
  const n = parseInt(cols?.getAttributeNS(W_NS, "num") || "", 10);
  const sep = cols?.getAttributeNS(W_NS, "sep");
  return { num: n > 1 ? n : 1, sep: !!sep && !/^(0|false|off)$/i.test(sep) };
}

// ── op "columns": Układ → Kolumny jak w Wordzie ─────────────────────────────────────────────────
// { index, endIndex?, num, sep }: bez zaznaczenia — sekcja kursora; zaznaczenie kilku akapitów —
// podziały CIĄGŁE przed i za nim (Word robi tak samo), kolumny tylko w tym fragmencie. Kolumny równej
// szerokości (podgląd nie rysuje nierównych), odstęp 1,25 cm, w:sep = linia między kolumnami.
function applyColumnsInXml(xml, edit) {
  const doc = composeParse(xml);
  const paragraphs = collectParagraphElements(doc.documentElement, "all");
  const num = Math.max(1, Math.min(3, edit.num | 0 || 1));
  // koniec sekcji za akapitem i (jak podział sekcji „ciągły”; dalsza część dziedziczy nagłówki)
  const splitAfter = (i) => {
    const p = paragraphs[i];
    if (!p) return false;
    if (composeDirectChild(composeDirectChild(p, "pPr") || p, "sectPr")) return true; // już koniec sekcji
    if (p.parentNode?.localName !== "body") return false; // w tabeli / polu — Word też tam nie dzieli
    let next = p.nextSibling;
    while (next && (next.nodeType !== 1 || next.localName === "sectPr")) next = next.nextSibling;
    if (!next) return true; // ostatni akapit dokumentu — koniec sekcji i tak
    const later = composeSectionAt(doc, i);
    const earlier = later.cloneNode(true);
    Array.from(later.childNodes).filter((n) => n.nodeType === 1 && ["headerReference", "footerReference", "type"].includes(n.localName)).forEach((n) => later.removeChild(n));
    later.insertBefore(composeEl(doc, "type", { val: "continuous" }), Array.from(later.childNodes).find((n) => n.nodeType === 1 && !["footnotePr", "endnotePr"].includes(n.localName)) || null);
    composeSetPPrChild(composeEnsurePPr(p), "sectPr", earlier);
    return true;
  };
  let at = edit.index | 0;
  if (edit.endIndex != null && edit.endIndex > at) {
    const a = at, b = edit.endIndex | 0;
    // najpierw koniec fragmentu, potem jego początek (indeksy akapitów się nie zmieniają)
    if (!splitAfter(b) || (a > 0 && !splitAfter(a - 1))) return { xml, count: 0 };
    at = b;
  }
  const sect = composeSectionAt(doc, at);
  let cols = composeDirectChild(sect, "cols");
  if (!cols) {
    cols = composeEl(doc, "cols");
    sect.insertBefore(cols, COMPOSE_SECT_AFTER_PGNUM.slice(1).map((n) => composeDirectChild(sect, n)).find(Boolean) || null);
  }
  while (cols.firstChild) cols.removeChild(cols.firstChild); // nierówne szerokości (w:col) — teraz równe
  ["num", "sep", "equalWidth"].forEach((a) => cols.removeAttributeNS(W_NS, a));
  if (!cols.getAttributeNS(W_NS, "space")) cols.setAttributeNS(W_NS, "w:space", "708");
  if (num > 1) cols.setAttributeNS(W_NS, "w:num", String(num));
  if (num > 1 && edit.sep) cols.setAttributeNS(W_NS, "w:sep", "1");
  return { xml: composeSerialize(doc), count: 1 };
}
function composeEnsurePageEls(doc, sect) {
  let pgSz = composeDirectChild(sect, "pgSz");
  let mar = composeDirectChild(sect, "pgMar");
  const after = () => COMPOSE_SECTPR_AFTER_PGMAR.map((n) => composeDirectChild(sect, n)).find(Boolean) || null;
  if (!mar) {
    mar = composeEl(doc, "pgMar", { top: "1418", right: "1418", bottom: "1418", left: "1418", header: "709", footer: "709", gutter: "0" });
    sect.insertBefore(mar, after());
  }
  if (!pgSz) {
    pgSz = composeEl(doc, "pgSz", { w: "11906", h: "16838" });
    sect.insertBefore(pgSz, mar);
  }
  return { pgSz, mar };
}
function applyPageSetupInXml(xml, edit) {
  const doc = composeParse(xml);
  const targets = edit.scope === "all" ? composeAllSections(doc) : [composeSectionAt(doc, edit.index)];
  if (!targets.length) targets.push(composeSectionAt(doc, 0));
  const get = (el, a) => parseInt(el.getAttributeNS(W_NS, a) || "0", 10) || 0;
  const set = (el, a, v) => el.setAttributeNS(W_NS, `w:${a}`, String(Math.max(0, Math.round(v))));
  let count = 0;
  for (const sect of targets) {
    const { pgSz, mar } = composeEnsurePageEls(doc, sect);
    let w = get(pgSz, "w") || 11906;
    let h = get(pgSz, "h") || 16838;
    const landscape = pgSz.getAttributeNS(W_NS, "orient") === "landscape" || w > h;
    if (edit.size) {
      const a = Math.min(edit.size.w, edit.size.h), b = Math.max(edit.size.w, edit.size.h);
      [w, h] = landscape ? [b, a] : [a, b];
    }
    if (edit.orient && (edit.orient === "landscape") !== landscape) {
      [w, h] = [h, w];
      const m = { top: get(mar, "top"), bottom: get(mar, "bottom"), left: get(mar, "left"), right: get(mar, "right") };
      set(mar, "top", m.left); set(mar, "left", m.top); set(mar, "bottom", m.right); set(mar, "right", m.bottom);
    }
    set(pgSz, "w", w);
    set(pgSz, "h", h);
    if (w > h) pgSz.setAttributeNS(W_NS, "w:orient", "landscape"); else pgSz.removeAttributeNS(W_NS, "orient");
    if (edit.margins) ["top", "bottom", "left", "right"].forEach((k) => { if (Number.isFinite(edit.margins[k])) set(mar, k, edit.margins[k]); });
    const textW = Math.max(1440, w - get(mar, "left") - get(mar, "right"));
    composeFitTablesToWidth(doc, sect, textW);
    count++;
  }
  return { xml: composeSerialize(doc), count };
}

// Tabela szersza niż nowa szerokość tekstu sekcji (np. po zmianie A4 → A5 albo zwiększeniu marginesów)
// zwęża się proporcjonalnie do kolumny, żeby nie wystawała poza kartkę i margines druku.
function composeFitTablesToWidth(doc, sect, maxW) {
  const body = doc.getElementsByTagNameNS(W_NS, "body")[0];
  if (!body) return;
  const kids = Array.from(body.childNodes).filter((n) => n.nodeType === 1 && n.namespaceURI === W_NS);
  let curTables = [];
  let sectTables = [];
  for (const el of kids) {
    if (el.localName === "tbl") curTables.push(el);
    else if (el.localName === "p") {
      const sp = composeDirectChild(composeDirectChild(el, "pPr") || el, "sectPr");
      if (sp) {
        if (sp === sect) { sectTables = curTables; break; }
        curTables = [];
      }
    } else if (el.localName === "sectPr") {
      if (el === sect) { sectTables = curTables; break; }
    }
  }
  for (const tbl of sectTables) {
    const gridEl = composeDirectChild(tbl, "tblGrid");
    const gridCols = gridEl ? Array.from(gridEl.childNodes).filter((n) => n.localName === "gridCol") : [];
    const tblPr = composeDirectChild(tbl, "tblPr");
    const tblWEl = tblPr && composeDirectChild(tblPr, "tblW");
    const tblWType = tblWEl?.getAttributeNS(W_NS, "type") || "";
    const tblWVal = tblWType === "dxa" ? (parseInt(tblWEl.getAttributeNS(W_NS, "w"), 10) || 0) : 0;
    const gridSum = gridCols.reduce((s, g) => s + (parseInt(g.getAttributeNS(W_NS, "w"), 10) || 0), 0);
    const curW = Math.max(gridSum, tblWVal);
    if (!(curW > maxW + 10)) continue;
    const k = maxW / curW;
    let newSum = maxW;
    if (gridCols.length) {
      const scaled = gridCols.map((g) => Math.max(200, Math.round((parseInt(g.getAttributeNS(W_NS, "w"), 10) || 0) * k)));
      newSum = scaled.reduce((a, b) => a + b, 0);
      if (scaled.length * 200 <= maxW && newSum !== maxW) {
        scaled[scaled.length - 1] = Math.max(200, scaled[scaled.length - 1] + (maxW - newSum));
        newSum = scaled.reduce((a, b) => a + b, 0);
      }
      gridCols.forEach((g, idx) => g.setAttributeNS(W_NS, "w:w", String(scaled[idx])));
      composeRows(tbl).forEach((r) => composeCells(r).forEach((c) => {
        const st = composeGridStart(c);
        const cw = scaled.slice(st, st + composeSpan(c)).reduce((a, b) => a + b, 0);
        if (cw) composeSetCellWidth(c, cw);
      }));
    }
    if (tblWEl && tblWType === "dxa") tblWEl.setAttributeNS(W_NS, "w:w", String(newSum));
  }
}

// Wyrównanie strony w pionie w sekcji akapitu (do zaznaczenia w menu).
function composeSectionVAlign(doc, index) {
  const paragraphs = collectParagraphElements(doc.documentElement, "all");
  let sect = null;
  for (let i = Math.max(0, index | 0); i < paragraphs.length && !sect; i++) {
    const pPr = composeDirectChild(paragraphs[i], "pPr");
    sect = pPr && composeDirectChild(pPr, "sectPr");
  }
  if (!sect) sect = composeDirectChild(doc.getElementsByTagNameNS(W_NS, "body")[0], "sectPr");
  return composeDirectChild(sect, "vAlign")?.getAttributeNS(W_NS, "val") || "top";
}

// ── op "pasteBlocks": wklejka ze strukturą (paste-rich.js) ─────────────────────
// Plan wklejki — ten sam w zapisie i przy ustawianiu kursora (paste-rich.js): pozycje kolejnych
// elementów względem akapitu z kursorem. Zwykły akapit wklejki dokleja się do tekstu przed
// kursorem; nagłówek/punkt listy/cytat na początku pustego miejsca zamienia ten akapit; tekst za
// kursorem dołącza do ostatniego akapitu wklejki (po tabeli — nowy akapit).
// liczba komórek (= akapitów) wklejanej tabeli w pliku: scalenie w poziomie to jedna komórka na wiersz
const composePasteTableCells = (b) => b.rows.length * Math.max(...b.rows.map((r) => r.length)) - (b.merges || []).reduce((n, m) => n + m.rs * (m.cs - 1), 0);
const COMPOSE_PASTE_TEXT = ["p", "h", "li", "quote", "code"];
function composePastePlan(blocks, beforeEmpty) {
  const items = []; // { block | null (sam tekst przed kursorem), merge: true = z tekstem przed kursorem }
  blocks.forEach((b, i) => {
    if (i === 0) {
      if (b.type === "p") { items.push({ block: b, merge: true }); return; }
      if (!beforeEmpty) items.push({ block: null, merge: true });
    }
    items.push({ block: b, merge: false });
  });
  const lastText = [...items].reverse().find((it) => !it.block || COMPOSE_PASTE_TEXT.includes(it.block.type) || it.block.type === "hr");
  const last = items[items.length - 1];
  const tailItem = last.block && (last.block.type === "table" || last.block.type === "hr");
  if (tailItem) items.push({ block: null, tail: true });
  let off = 0;
  let lastParaOffset = 0;
  let lastTextLen = 0;
  items.forEach((it) => {
    if (it.block?.type === "table") { off += composePasteTableCells(it.block); return; }
    lastParaOffset = off;
    lastTextLen = it.block ? previewRunsToPlainText(it.block.runs || []).length + (it.block.type === "li" && it.block.checked !== undefined ? 2 : 0) : 0;
    off += 1;
  });
  return { items, lastParaOffset, lastTextLen, lastIsFirst: items.length === 1 && items[0].merge, lastText };
}

function composePasteListLevels(group) {
  // rodzaj każdego poziomu z pierwszego punktu na tym poziomie (numerowana / punktowana)
  const kinds = [];
  group.forEach((b) => { if (kinds[b.level] == null) kinds[b.level] = b.ordered ? "n" : "b"; });
  for (let i = 0; i < 9; i++) if (kinds[i] == null) kinds[i] = kinds[i - 1] || "b";
  return kinds;
}

async function applyPasteBlocksInZip(zip, xml, edit) {
  const doc = composeParse(xml);
  const paragraphs = collectParagraphElements(doc.documentElement, "all");
  const p = paragraphs[edit.index];
  const blocks = (edit.blocks || []).filter((b) => b && (b.type === "table" ? b.rows?.length : true));
  if (!p || !blocks.length) return { xml, count: 0 };
  /** @type {Map<any, any> & { stylesDirty?: boolean, stylesXml?: string }} */
  const cache = new Map();
  const runs = extractRunsFromParagraphXml(p);
  const total = previewRunsToPlainText(runs).length;
  const at = Math.max(0, Math.min(total, edit.offset | 0));
  const { before } = composeSliceRuns(runs, at, at);
  const { after } = composeSliceRuns(runs, at, at);
  const plan = composePastePlan(blocks, !previewRunsToPlainText(before).length);

  // wzór zwykłego akapitu: akapit z kursorem bez stylu nagłówka, listy, sekcji, podziału strony
  const origPPr = composeDirectChild(p, "pPr");
  // zwykły tekst w kilku wierszach (keepPara): format akapitu z kursorem zostaje (lista, styl), jak w Wordzie
  const plainPPr = () => {
    const np = origPPr ? origPPr.cloneNode(true) : null;
    if (np) (edit.keepPara ? ["sectPr", "pageBreakBefore"] : ["pStyle", "numPr", "sectPr", "pageBreakBefore", "outlineLvl", "pBdr", "keepNext"]).forEach((k) => composeSetPPrChild(np, k, null));
    return np;
  };
  // listy: kolejne punkty (bez list kontrolnych) = jedna lista z numeracją od 1
  /** @type {Document | null} */
  let numDoc = null;
  /** @type {{ abstracts: Map<any, any>, nums: Map<any, any> } | null} */
  let numIdx = null;
  const numPath = "word/numbering.xml";
  const listNum = new Map(); // blok → numId
  const groups = [];
  /** @type {any[] | null} */
  let g = null;
  blocks.forEach((b) => {
    if (b.type !== "li" || b.checked !== undefined) { g = null; return; }
    // punktowana zaraz po numerowanej (albo odwrotnie) na pierwszym poziomie = nowa lista
    const top = g && g.find((x) => !x.level);
    if (g && !b.level && top && !!top.ordered !== !!b.ordered) g = null;
    if (!g) groups.push((g = []));
    g.push(b);
  });
  if (groups.length) {
    const numXml = zip.file(numPath) ? await zip.file(numPath).async("string") : null;
    numDoc = composeParse(numXml || `<w:numbering xmlns:w="${W_NS}"/>`);
    numIdx = composeNumberingIndex(numDoc);
    const root = numDoc.documentElement;
    for (const group of groups) {
      const kinds = composePasteListLevels(group);
      const name = `DWB Paste ${kinds.join("")}`;
      let absId = Array.from(numIdx.abstracts.entries()).find(([, a]) => a.name === name)?.[0];
      if (absId == null) {
        absId = String(Array.from(numIdx.abstracts.keys()).reduce((m, k) => Math.max(m, parseInt(k, 10) || 0), -1) + 1);
        const nsid = Math.floor(Math.random() * 0xffffffff).toString(16).toUpperCase().padStart(8, "0");
        let lvls = "";
        kinds.forEach((k, i) => {
          const ind = `<w:pPr><w:ind w:left="${720 * (i + 1)}" w:hanging="360"/></w:pPr>`;
          if (k === "b") lvls += `<w:lvl w:ilvl="${i}"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="${COMPOSE_BULLETS[i % 3]}"/><w:lvlJc w:val="left"/>${ind}<w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:hint="default"/></w:rPr></w:lvl>`;
          else { const [fmt, text] = COMPOSE_NUMFMT[i % 3]; lvls += `<w:lvl w:ilvl="${i}"><w:start w:val="1"/><w:numFmt w:val="${fmt}"/><w:lvlText w:val="${text.replace("L", String(i + 1))}"/><w:lvlJc w:val="left"/>${ind}</w:lvl>`; }
        });
        const frag = composeParse(`<w:numbering xmlns:w="${W_NS}"><w:abstractNum w:abstractNumId="${absId}"><w:nsid w:val="${nsid}"/><w:multiLevelType w:val="hybridMultilevel"/><w:name w:val="${name}"/>${lvls}</w:abstractNum></w:numbering>`);
        composeNumberingInsert(root, numDoc.importNode(/** @type {Element} */ (frag.documentElement.firstChild), true));
        numIdx.abstracts.set(absId, { el: null, name });
      }
      const numId = String(Array.from(numIdx.nums.keys()).reduce((m, k) => Math.max(m, parseInt(k, 10) || 0), 0) + 1);
      const num = composeEl(numDoc, "num", { numId });
      num.appendChild(composeEl(numDoc, "abstractNumId", { val: absId }));
      const ov = composeEl(numDoc, "lvlOverride", { ilvl: 0 });
      ov.appendChild(composeEl(numDoc, "startOverride", { val: 1 }));
      num.appendChild(ov);
      composeNumberingInsert(root, num);
      numIdx.nums.set(numId, absId);
      group.forEach((b) => listNum.set(b, numId));
    }
  }

  const styleOf = async (b) => {
    if (b.type === "h") return composeEnsureStyle(zip, `h${Math.max(1, Math.min(3, b.level || 1))}`, cache);
    if (b.type === "quote") return composeEnsureStyle(zip, "quote", cache);
    return null;
  };
  const tableStyle = blocks.some((b) => b.type === "table") ? await composeEnsureTableStyle(zip) : null;

  const nodes = []; // elementy w kolejności
  let reused = false;
  for (const it of plan.items) {
    const b = it.block;
    if (b?.type === "table") {
      const cols = Math.max(...b.rows.map((r) => r.length));
      const totalW = composeTextWidthTwips(doc, p);
      const colW = Math.floor(totalW / cols);
      const tbl = composeEl(doc, "tbl");
      tbl.appendChild(composeParse(`<w:tblPr xmlns:w="${W_NS}"><w:tblStyle w:val="${tableStyle}"/><w:tblW w:w="${colW * cols}" w:type="dxa"/><w:tblLook w:val="04A0" w:firstRow="1" w:lastRow="0" w:firstColumn="1" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/></w:tblPr>`).documentElement);
      const grid = composeEl(doc, "tblGrid");
      for (let c = 0; c < cols; c++) grid.appendChild(composeEl(doc, "gridCol", { w: colW }));
      tbl.appendChild(grid);
      const mergeAt = new Map(); // "wiersz,kolumna" pierwszej komórki scalenia w danym wierszu → scalenie
      (b.merges || []).forEach((m) => { for (let y = 0; y < m.rs; y++) mergeAt.set(`${m.r + y},${m.c}`, m); });
      b.rows.forEach((row, ri) => {
        const tr = composeEl(doc, "tr");
        for (let c = 0, span = 1; c < cols; c += span) {
          const m = mergeAt.get(`${ri},${c}`);
          span = m ? m.cs : 1;
          const tc = composeEl(doc, "tc");
          const tcPr = composeEl(doc, "tcPr");
          tcPr.appendChild(composeEl(doc, "tcW", { w: colW * span, type: "dxa" }));
          if (span > 1) tcPr.appendChild(composeEl(doc, "gridSpan", { val: span }));
          if (m && m.rs > 1) tcPr.appendChild(composeEl(doc, "vMerge", ri === m.r ? { val: "restart" } : {}));
          const fill = b.shd?.[ri]?.[c];
          if (fill && /^[0-9A-F]{6}$/i.test(fill)) tcPr.appendChild(composeEl(doc, "shd", { val: "clear", color: "auto", fill: fill.toUpperCase() }));
          tc.appendChild(tcPr);
          const cp = composeEl(doc, "p");
          applyRunsToParagraphXml(cp, row[c] || []);
          tc.appendChild(cp);
          tr.appendChild(tc);
        }
        tbl.appendChild(tr);
      });
      nodes.push(tbl);
      continue;
    }
    // akapit: pierwszy z tekstem przed kursorem (albo zamieniony) = ten sam element w:p
    const reuse = !reused && (it.merge || plan.items.indexOf(it) === 0 || (plan.items[0].block?.type === "table" && !reused));
    const el = reuse ? p : composeEl(doc, "p");
    if (reuse) reused = true;
    if (!reuse || (b && !it.merge)) {
      // nowy akapit albo akapit zamieniony w nagłówek / punkt listy / cytat
      const old = composeDirectChild(el, "pPr");
      const sect = old && composeDirectChild(old, "sectPr");
      if (old) el.removeChild(old);
      const pPr = plainPPr();
      if (pPr) el.insertBefore(pPr, el.firstChild);
      if (sect) composeSetPPrChild(composeEnsurePPr(el), "sectPr", sect);
    }
    let content = [];
    if (it.merge) content = [...before];
    if (b) {
      const pPr = composeEnsurePPr(el);
      const sid = await styleOf(b);
      if (sid) composeSetPPrChild(pPr, "pStyle", { val: sid });
      if (b.type === "li" && b.checked === undefined) {
        const numPr = composeEl(doc, "numPr");
        numPr.appendChild(composeEl(doc, "ilvl", { val: Math.max(0, Math.min(8, b.level | 0)) }));
        numPr.appendChild(composeEl(doc, "numId", { val: listNum.get(b) }));
        composeSetPPrChild(pPr, "numPr", numPr);
      }
      if (b.type === "li" && b.checked !== undefined) {
        // lista kontrolna: prawdziwe pole wyboru Worda (klikane w aplikacji i w Wordzie)
        if (b.level) composeSetPPrChild(pPr, "ind", { left: 360 * b.level });
        const sdtEl = composeParse(composeSdtXml({ kind: "checkbox", checked: !!b.checked, lang: edit.lang }, "PlaceholderText")).documentElement;
        content.push({ island: new XMLSerializer().serializeToString(sdtEl), text: b.checked ? "☒" : "☐" }, { text: " " });
      }
      if (b.type === "hr") {
        const pBdr = composeEl(doc, "pBdr");
        pBdr.appendChild(composeEl(doc, "bottom", { val: "single", sz: 8, space: 1, color: "auto" }));
        composeSetPPrChild(pPr, "pBdr", pBdr);
      }
      if (!pPr.firstChild) el.removeChild(pPr);
      content.push(...(b.runs || []));
    }
    nodes.push({ el, content });
  }
  // tekst za kursorem → ostatni akapit
  const lastPara = [...nodes].reverse().find((n) => n.el);
  lastPara.content.push(...after);
  // na miejsce akapitu z kursorem, w kolejności
  const parent = p.parentNode;
  const anchor = p.nextSibling;
  parent.removeChild(p);
  nodes.forEach((n) => {
    const node = n.el || n;
    parent.insertBefore(node, anchor);
    if (n.el) applyRunsToParagraphXml(n.el, n.content);
    // kopia pPr akapitu z kursorem w nowym akapicie — śledzone zmiany z nowymi numerami (już w dokumencie)
    if (n.el && n.el !== p) { const pr = composeDirectChild(n.el, "pPr"); if (pr) freshRevisionIds(pr, doc); }
  });
  // znacznik końca sekcji należy do ostatniego akapitu
  if (lastPara.el !== p) composeMoveSectPr(p, lastPara.el);
  if (numDoc) {
    await composeEnsurePart(zip, numPath, composeSerialize(numDoc),
      "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml",
      "http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering");
    zip.file(numPath, composeSerialize(numDoc));
  }
  if (cache.stylesDirty) zip.file("word/styles.xml", cache.stylesXml);
  return { xml: composeSerialize(doc), count: blocks.length };
}

// ── tabele ───────────────────────────────────────────────────────────────────
// Szerokość tekstu (twipy) z sekcji akapitu (albo ostatniej w dokumencie): strona − marginesy.
function composeTextWidthTwips(doc, near) {
  let sect = null;
  if (near) {
    // sekcja akapitu = pierwszy w:sectPr w akapicie od tego miejsca w dół, inaczej sekcja dokumentu
    const paras = collectParagraphElements(doc.documentElement, "all");
    for (let i = Math.max(0, paras.indexOf(near)); i < paras.length && !sect; i++) {
      const pPr = composeDirectChild(paras[i], "pPr");
      sect = pPr && composeDirectChild(pPr, "sectPr");
    }
  }
  if (!sect) sect = composeDirectChild(doc.getElementsByTagNameNS(W_NS, "body")[0], "sectPr");
  const num = (el, a, d) => parseInt(el?.getAttributeNS(W_NS, a), 10) || d;
  const pgSz = sect && composeDirectChild(sect, "pgSz");
  const mar = sect && composeDirectChild(sect, "pgMar");
  const w = num(pgSz, "w", 11906);
  return Math.max(1440, w - num(mar, "left", 1418) - num(mar, "right", 1418));
}

function composeTextHeightTwips(doc, near) {
  let sect = null;
  if (near) {
    const paras = collectParagraphElements(doc.documentElement, "all");
    for (let i = Math.max(0, paras.indexOf(near)); i < paras.length && !sect; i++) {
      const pPr = composeDirectChild(paras[i], "pPr");
      sect = pPr && composeDirectChild(pPr, "sectPr");
    }
  }
  if (!sect) sect = composeDirectChild(doc.getElementsByTagNameNS(W_NS, "body")[0], "sectPr");
  const num = (el, a, d) => parseInt(el?.getAttributeNS(W_NS, a), 10) || d;
  const pgSz = sect && composeDirectChild(sect, "pgSz");
  const mar = sect && composeDirectChild(sect, "pgMar");
  const h = num(pgSz, "h", 16838);
  return Math.max(1440, h - num(mar, "top", 1418) - num(mar, "bottom", 1418));
}

function composeCellXml(widthTw) {
  return `<w:tc><w:tcPr><w:tcW w:w="${widthTw}" w:type="dxa"/></w:tcPr><w:p/></w:tc>`;
}

// op "tableInsert": { index, rows, cols } — tabela pod akapitem z kursorem (pusty akapit zostaje
// pod tabelą, żeby dało się pisać dalej; tabela nie może być ostatnim elementem treści).
async function applyTableInsertInZip(zip, xml, edit) {
  const doc = composeParse(xml);
  const paragraphs = collectParagraphElements(doc.documentElement, "all");
  const p = paragraphs[edit.index];
  if (!p) return { xml, count: 0 };
  const rows = Math.max(1, Math.min(50, edit.rows | 0));
  const cols = Math.max(1, Math.min(20, edit.cols | 0));
  const styleId = await composeEnsureTableStyle(zip);
  const total = composeTextWidthTwips(doc, p);
  const colW = Math.floor(total / cols);
  const grid = Array.from({ length: cols }, () => `<w:gridCol w:w="${colW}"/>`).join("");
  const row = `<w:tr>${Array.from({ length: cols }, () => composeCellXml(colW)).join("")}</w:tr>`;
  const tblXml = `<w:tbl xmlns:w="${W_NS}"><w:tblPr><w:tblStyle w:val="${styleId}"/><w:tblW w:w="${colW * cols}" w:type="dxa"/><w:tblLook w:val="04A0" w:firstRow="1" w:lastRow="0" w:firstColumn="1" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/></w:tblPr><w:tblGrid>${grid}</w:tblGrid>${row.repeat(rows)}</w:tbl>`;
  const tbl = doc.importNode(composeParse(tblXml).documentElement, true);
  const empty = !getParagraphText(p).trim() && !p.getElementsByTagNameNS(W_NS, "drawing").length;
  if (empty) {
    p.parentNode.insertBefore(tbl, p); // pusty akapit zostaje pod tabelą
  } else {
    p.parentNode.insertBefore(tbl, p.nextSibling);
    const next = composeEl(doc, "p");
    tbl.after(next);
    composeMoveSectPr(p, next);
  }
  return { xml: composeSerialize(doc), count: 1 };
}

async function composeEnsureTableStyle(zip) {
  const xml = await composeEnsureStylesPart(zip);
  const doc = composeParse(xml);
  const found = Array.from(doc.getElementsByTagNameNS(W_NS, "style")).find((st) => st.getAttributeNS(W_NS, "type") === "table"
    && (composeDirectChild(st, "name")?.getAttributeNS(W_NS, "val") || "").trim().toLowerCase() === "table grid");
  if (found) { zip.file("word/styles.xml", xml); return found.getAttributeNS(W_NS, "styleId"); }
  const b = (side) => `<w:${side} w:val="single" w:sz="4" w:space="0" w:color="auto"/>`;
  const frag = composeParse(`<w:styles xmlns:w="${W_NS}"><w:style w:type="table" w:styleId="TableGrid"><w:name w:val="Table Grid"/><w:uiPriority w:val="39"/><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:tblPr><w:tblBorders>${["top", "left", "bottom", "right", "insideH", "insideV"].map(b).join("")}</w:tblBorders><w:tblCellMar><w:left w:w="108" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style></w:styles>`);
  doc.documentElement.appendChild(doc.importNode(/** @type {Element} */ (frag.documentElement.firstChild), true));
  zip.file("word/styles.xml", composeSerialize(doc));
  return "TableGrid";
}

// Komórka z akapitem: { tbl, tr, tc, rowIndex, gridCol } (kolumna siatki z uwzględnieniem gridSpan).
function composeCellOf(p) {
  let tc = p.parentNode;
  while (tc && !(tc.localName === "tc" && tc.namespaceURI === W_NS)) tc = tc.parentNode;
  if (!tc) return null;
  const tr = tc.parentNode;
  const tbl = tr?.parentNode;
  if (!tr || tr.localName !== "tr" || !tbl || tbl.localName !== "tbl") return null;
  return { tbl, tr, tc, rowIndex: composeRows(tbl).indexOf(tr), gridCol: composeGridStart(tc) };
}
const composeRows = (tbl) => Array.from(tbl.childNodes).filter((n) => n.localName === "tr" && n.namespaceURI === W_NS);
const composeCells = (tr) => Array.from(tr.childNodes).filter((n) => n.localName === "tc" && n.namespaceURI === W_NS);
function composeSpan(tc) {
  const tcPr = composeDirectChild(tc, "tcPr");
  return parseInt(tcPr && composeDirectChild(tcPr, "gridSpan")?.getAttributeNS(W_NS, "val"), 10) || 1;
}
function composeGridStart(tc) {
  let col = 0;
  for (const c of composeCells(tc.parentNode)) { if (c === tc) return col; col += composeSpan(c); }
  return col;
}
// Komórka wiersza zajmująca kolumnę siatki col (albo null).
function composeCellAtCol(tr, col) {
  let at = 0;
  for (const c of composeCells(tr)) { const s = composeSpan(c); if (col >= at && col < at + s) return c; at += s; }
  return null;
}
// Pusta kopia komórki: te same właściwości (szerokość, tło), bez scalenia w pionie, jeden pusty akapit.
function composeBlankCell(doc, tc) {
  const nc = composeEl(doc, "tc");
  const tcPr = composeDirectChild(tc, "tcPr");
  if (tcPr) {
    const pr = tcPr.cloneNode(true);
    Array.from(pr.childNodes).filter((n) => n.localName === "vMerge").forEach((n) => pr.removeChild(n));
    nc.appendChild(pr);
  }
  const firstP = Array.from(tc.childNodes).find((n) => n.localName === "p");
  const np = composeEl(doc, "p");
  const pPr = firstP && composeDirectChild(firstP, "pPr");
  let npPr = null;
  if (pPr) {
    const copy = npPr = pPr.cloneNode(true);
    Array.from(copy.childNodes).filter((n) => ["sectPr", "numPr"].includes(n.localName)).forEach((n) => copy.removeChild(n));
    np.appendChild(copy);
    freshRevisionIds(copy, doc);
  }
  // Dziedziczenie kroju/rozmiaru/pogrubienia z poprzedniego wiersza (jak w Wordzie przy Tab / Wiersz poniżej):
  // jeśli wzorcowy akapit nie miał w:pPr/w:rPr, bierzemy w:rPr pierwszego przebiegu tekstu.
  if (firstP && !(npPr && composeDirectChild(npPr, "rPr"))) {
    const firstR = Array.from(firstP.childNodes).find((n) => n.localName === "r" && composeDirectChild(n, "rPr"));
    const srcRPr = firstR && composeDirectChild(firstR, "rPr");
    if (srcRPr) {
      const rPr = srcRPr.cloneNode(true);
      Array.from(rPr.childNodes).filter((n) => ["rPrChange", "ins", "del", "moveFrom", "moveTo"].includes(n.localName)).forEach((n) => rPr.removeChild(n));
      if (rPr.firstElementChild) {
        if (!npPr) { npPr = composeEl(doc, "pPr"); np.appendChild(npPr); }
        composeSetPPrChild(npPr, "rPr", rPr);
      }
    }
  }
  nc.appendChild(np);
  return nc;
}
// Scalenie w pionie: "restart" (początek), "continue" (ciąg dalszy) albo null.
function composeVMerge(tc) {
  const tcPr = tc && composeDirectChild(tc, "tcPr");
  const v = tcPr && composeDirectChild(tcPr, "vMerge");
  if (!v) return null;
  return v.getAttributeNS(W_NS, "val") === "restart" ? "restart" : "continue";
}
function composeSetVMerge(doc, tc, kind) {
  let tcPr = composeDirectChild(tc, "tcPr");
  if (!tcPr) { tcPr = composeEl(doc, "tcPr"); tc.insertBefore(tcPr, tc.firstChild); }
  const old = composeDirectChild(tcPr, "vMerge");
  if (old) tcPr.removeChild(old);
  if (!kind) return;
  const v = composeEl(doc, "vMerge", kind === "restart" ? { val: "restart" } : {});
  // kolejność w tcPr: tcW, gridSpan, (hMerge), vMerge, tcBorders… — za gridSpan/tcW
  const after = composeDirectChild(tcPr, "gridSpan") || composeDirectChild(tcPr, "tcW");
  tcPr.insertBefore(v, after ? after.nextSibling : tcPr.firstChild);
}

function composeSetCellWidth(tc, w) {
  const tcPr = composeDirectChild(tc, "tcPr");
  const tcW = tcPr && composeDirectChild(tcPr, "tcW");
  if (tcW && tcW.getAttributeNS(W_NS, "type") !== "pct") { tcW.setAttributeNS(W_NS, "w:w", String(Math.round(w))); tcW.setAttributeNS(W_NS, "w:type", "dxa"); }
}

// ── scalanie, dzielenie, nagłówek, cieniowanie, krawędzie (Word: Układ tabeli / Projekt tabeli) ──
const COMPOSE_TCPR_ORDER = ["cnfStyle", "tcW", "gridSpan", "hMerge", "vMerge", "tcBorders", "shd", "noWrap", "tcMar", "textDirection", "tcFitText", "vAlign", "hideMark", "headers", "cellIns", "cellDel", "cellMerge", "tcPrChange"];
const COMPOSE_TRPR_ORDER = ["cnfStyle", "divId", "gridBefore", "gridAfter", "wBefore", "wAfter", "cantSplit", "trHeight", "tblHeader", "tblCellSpacing", "jc", "hidden", "ins", "del", "trPrChange"];
const COMPOSE_TRPR_AFTER_HEADER = ["tblCellSpacing", "jc", "hidden", "ins", "del", "trPrChange"];
const COMPOSE_TBLPR_ORDER = ["tblStyle", "tblpPr", "tblOverlap", "bidiVisual", "tblStyleRowBandSize", "tblStyleColBandSize", "tblW", "jc", "tblCellSpacing", "tblInd", "tblBorders", "shd", "tblLayout", "tblCellMar", "tblLook", "tblCaption", "tblDescription", "tblPrChange"];
function composeOrderedChild(parent, el, order) {
  const rank = order.indexOf(el.localName);
  const after = Array.from(parent.childNodes).find((n) => n.nodeType === 1 && order.indexOf(n.localName) > rank);
  parent.insertBefore(el, after || null);
}
function composeTcPr(doc, tc) {
  let tcPr = composeDirectChild(tc, "tcPr");
  if (!tcPr) { tcPr = composeEl(doc, "tcPr"); tc.insertBefore(tcPr, tc.firstChild); }
  return tcPr;
}
function composeSetTcPrChild(doc, tc, name, attrs) {
  const tcPr = composeTcPr(doc, tc);
  const old = composeDirectChild(tcPr, name);
  if (old) tcPr.removeChild(old);
  if (attrs) composeOrderedChild(tcPr, composeEl(doc, name, attrs), COMPOSE_TCPR_ORDER);
}
function composeSetSpan(doc, tc, span) {
  composeSetTcPrChild(doc, tc, "gridSpan", span > 1 ? { val: span } : null);
}
// Treść komórki = akapity i tabele (bez tcPr). Pusta = sam akapit bez tekstu i obiektów.
const composeCellBlocks = (tc) => Array.from(tc.childNodes).filter((n) => n.nodeType === 1 && n.namespaceURI === W_NS && n.localName !== "tcPr");
function composeBlockEmpty(n) {
  if (n.localName !== "p") return false;
  const hasText = Array.from(n.getElementsByTagNameNS(W_NS, "t")).some((t) => t.textContent);
  return !hasText && !["drawing", "pict", "object", "sdt", "fldSimple", "instrText", "footnoteReference", "endnoteReference", "commentReference", "sym", "tab"].some((tag) => n.getElementsByTagNameNS(W_NS, tag).length);
}
// Komórka po scaleniu „w głąb” (ciąg dalszy) — jeden pusty akapit z formatem pierwszego.
function composeEmptyCellContent(doc, tc) {
  const first = composeCellBlocks(tc).find((n) => n.localName === "p");
  composeCellBlocks(tc).forEach((n) => tc.removeChild(n));
  const np = composeEl(doc, "p");
  const pPr = first && composeDirectChild(first, "pPr");
  if (pPr) { const c = pPr.cloneNode(true); Array.from(c.childNodes).filter((n) => ["sectPr", "numPr"].includes(n.localName)).forEach((n) => c.removeChild(n)); np.appendChild(c); }
  tc.appendChild(np);
}
const composeGridWidths = (tbl) => {
  const g = composeDirectChild(tbl, "tblGrid");
  return g ? Array.from(g.childNodes).filter((n) => n.localName === "gridCol").map((x) => parseInt(x.getAttributeNS(W_NS, "w"), 10) || 0) : [];
};
function composeFitCellWidths(tbl) {
  const widths = composeGridWidths(tbl);
  if (!widths.length) return;
  composeRows(tbl).forEach((r) => composeCells(r).forEach((c) => {
    const st = composeGridStart(c);
    const w = widths.slice(st, st + composeSpan(c)).reduce((x, y) => x + y, 0);
    if (w) composeSetCellWidth(c, w);
  }));
}
// Prostokąt komórek domknięty na istniejące scalenia (jak zaznaczenie w Wordzie): każda komórka
// zachodząca na prostokąt rozszerza go do swoich granic, scalenie pionowe — do swojego początku/końca.
function composeMergeRect(rows, r0, r1, c0, c1) {
  for (let changed = true, guard = 0; changed && guard < 50; guard++) {
    changed = false;
    for (let r = r0; r <= r1; r++) {
      for (const c of composeCells(rows[r])) {
        const st = composeGridStart(c), en = st + composeSpan(c) - 1;
        if (en < c0 || st > c1) continue;
        if (st < c0) { c0 = st; changed = true; }
        if (en > c1) { c1 = en; changed = true; }
        if (r === r0 && composeVMerge(c) === "continue" && r0 > 0) { r0--; changed = true; }
      }
    }
    const below = rows[r1 + 1];
    if (below && composeCells(below).some((c) => { const st = composeGridStart(c); return composeVMerge(c) === "continue" && st <= c1 && st + composeSpan(c) - 1 >= c0; })) { r1++; changed = true; }
  }
  return { r0, r1, c0, c1 };
}
function composeTableMerge(doc, tbl, rect) {
  const rows = composeRows(tbl);
  const { r0, r1, c0, c1 } = composeMergeRect(rows, rect.r0, rect.r1, rect.c0, rect.c1);
  const rowsCells = [];
  for (let r = r0; r <= r1; r++) {
    const cells = composeCells(rows[r]).filter((c) => { const st = composeGridStart(c); return st + composeSpan(c) - 1 >= c0 && st <= c1; });
    // wiersz bez komórki w którejś kolumnie (krótszy wiersz) — nie scalamy (jak Word: niedostępne)
    const covered = cells.reduce((s, c) => s + composeSpan(c), 0);
    if (!cells.length || covered !== c1 - c0 + 1) return false;
    rowsCells.push(cells);
  }
  if (rowsCells.length === 1 && rowsCells[0].length === 1) return false; // jedna komórka — nic do scalania
  const top = rowsCells[0][0];
  // treść w kolejności czytania (wiersz po wierszu, od lewej). Jak Word 16.114 (wyrocznia
  // tools/word-oracle/run-tables.js): pusta komórka nic nie wnosi, a niepusta — całą treść, razem
  // z pustymi akapitami między tekstem.
  const content = rowsCells.flat().map((c) => composeCellBlocks(c)).filter((bl) => bl.some((n) => !composeBlockEmpty(n))).flat();
  const keepFirst = composeCellBlocks(top).find((n) => n.localName === "p");
  const width = composeGridWidths(tbl).slice(c0, c1 + 1).reduce((x, y) => x + y, 0);
  rowsCells.forEach((cells, i) => {
    const first = cells[0];
    cells.slice(1).forEach((c) => c.parentNode.removeChild(c));
    composeSetSpan(doc, first, c1 - c0 + 1);
    if (width) composeSetCellWidth(first, width);
    if (i > 0) { composeEmptyCellContent(doc, first); composeSetVMerge(doc, first, "continue"); }
  });
  composeCellBlocks(top).forEach((n) => top.removeChild(n));
  if (content.length) content.forEach((n) => top.appendChild(n));
  else top.appendChild(keepFirst || composeEl(doc, "p"));
  composeSetVMerge(doc, top, r1 > r0 ? "restart" : null);
  composeCollapseGrid(tbl);
  return true;
}
// Word po scaleniu usuwa z siatki granice kolumn, na których nie zaczyna się już żadna komórka
// (scalenie dwóch kolumn na całej wysokości tabeli = jedna kolumna siatki, bez gridSpan).
// Wiersze z gridBefore/gridAfter — bez zmian (granice liczone inaczej).
function composeCollapseGrid(tbl) {
  const gridEl = composeDirectChild(tbl, "tblGrid");
  const rows = composeRows(tbl);
  if (!gridEl || rows.some((r) => { const pr = composeDirectChild(r, "trPr"); return pr && (composeDirectChild(pr, "gridBefore") || composeDirectChild(pr, "gridAfter")); })) return;
  const cols = Array.from(gridEl.childNodes).filter((n) => n.nodeType === 1 && n.localName === "gridCol");
  const used = new Set();
  rows.forEach((r) => composeCells(r).forEach((c) => used.add(composeGridStart(c))));
  const doc = tbl.ownerDocument;
  for (let k = cols.length - 1; k >= 1; k--) {
    if (used.has(k)) continue;
    const w = (parseInt(cols[k - 1].getAttributeNS(W_NS, "w"), 10) || 0) + (parseInt(cols[k].getAttributeNS(W_NS, "w"), 10) || 0);
    cols[k - 1].setAttributeNS(W_NS, "w:w", String(w));
    gridEl.removeChild(cols[k]);
    rows.forEach((r) => composeCells(r).forEach((c) => {
      const st = composeGridStart(c);
      if (st < k && st + composeSpan(c) - 1 >= k) composeSetSpan(doc, c, composeSpan(c) - 1);
    }));
  }
}
// Podziel: komórka scalona → rozdziel scalenie (każda kolumna/wiersz znów osobno); zwykła
// komórka → dwie kolumny (siatka dostaje kolumnę, sąsiednie wiersze — szerszą komórkę).
function composeTableSplit(doc, tbl, tc) {
  const rows = composeRows(tbl);
  const r0 = rows.indexOf(tc.parentNode);
  const c0 = composeGridStart(tc), span = composeSpan(tc);
  const widths = composeGridWidths(tbl);
  if (span > 1 || composeVMerge(tc) === "restart") {
    let r1 = r0;
    if (composeVMerge(tc) === "restart") while (rows[r1 + 1] && composeVMerge(composeCellAtCol(rows[r1 + 1], c0)) === "continue") r1++;
    for (let r = r0; r <= r1; r++) {
      const cell = composeCellAtCol(rows[r], c0);
      if (!cell) continue;
      composeSetVMerge(doc, cell, null);
      if (span > 1) {
        composeSetSpan(doc, cell, 1);
        let after = cell;
        for (let k = 1; k < span; k++) {
          const nc = composeBlankCell(doc, cell);
          composeSetSpan(doc, nc, 1);
          after.parentNode.insertBefore(nc, after.nextSibling);
          after = nc;
        }
      }
    }
    composeFitCellWidths(tbl);
    return true;
  }
  const gridEl = composeDirectChild(tbl, "tblGrid");
  if (!gridEl || !widths.length) return false;
  const cols = Array.from(gridEl.childNodes).filter((n) => n.localName === "gridCol");
  const w = widths[c0] || 0;
  const w2 = Math.max(200, Math.floor(w / 2));
  cols[c0].setAttributeNS(W_NS, "w:w", String(Math.max(200, w - w2)));
  gridEl.insertBefore(composeEl(doc, "gridCol", { w: w2 }), cols[c0 + 1] || null);
  rows.forEach((r) => {
    if (r === tc.parentNode) {
      const nc = composeBlankCell(doc, tc);
      composeSetSpan(doc, nc, 1);
      if (composeVMerge(tc)) composeSetVMerge(doc, nc, null);
      r.insertBefore(nc, tc.nextSibling);
      return;
    }
    const c = composeCellAtCol(r, c0);
    if (c) composeSetSpan(doc, c, composeSpan(c) + 1); // komórka w tej kolumnie innych wierszy — szersza
  });
  composeFitCellWidths(tbl);
  return true;
}
function composeTableHeaderRows(doc, tbl, tr) {
  const rows = composeRows(tbl);
  const at = rows.indexOf(tr);
  const isHeader = (r) => { const trPr = composeDirectChild(r, "trPr"); const h = trPr && composeDirectChild(trPr, "tblHeader"); return !!h && !/^(0|false|off)$/.test(composeWAttr(h, "val") || ""); };
  const on = !isHeader(tr);
  rows.forEach((r, i) => {
    const want = on ? i <= at : isHeader(r) && i < at; // włącz: wiersze od góry do tego; wyłącz: ten i niżej
    let trPr = composeDirectChild(r, "trPr");
    const old = trPr && composeDirectChild(trPr, "tblHeader");
    if (old) trPr.removeChild(old);
    if (want) {
      if (!trPr) { trPr = composeEl(doc, "trPr"); const ex = composeDirectChild(r, "tblPrEx"); r.insertBefore(trPr, ex ? ex.nextSibling : r.firstChild); }
      const h = composeEl(doc, "tblHeader");
      const after = COMPOSE_TRPR_AFTER_HEADER.map((n) => composeDirectChild(trPr, n)).find(Boolean);
      trPr.insertBefore(h, after || null);
    } else if (trPr && !trPr.firstChild) r.removeChild(trPr);
  });
  return true;
}
function composeTableCantSplit(doc, tr) {
  let trPr = composeDirectChild(tr, "trPr");
  const old = trPr && composeDirectChild(trPr, "cantSplit");
  const wasOn = !!old && !/^(0|false|off)$/i.test(composeWAttr(old, "val") || "");
  if (old) trPr.removeChild(old);
  if (!wasOn) {
    if (!trPr) { trPr = composeEl(doc, "trPr"); const ex = composeDirectChild(tr, "tblPrEx"); tr.insertBefore(trPr, ex ? ex.nextSibling : tr.firstChild); }
    composeOrderedChild(trPr, composeEl(doc, "cantSplit"), COMPOSE_TRPR_ORDER);
  } else if (trPr && !trPr.firstChild) {
    tr.removeChild(trPr);
  }
  return true;
}

// ── op "xrefInsert": odsyłacz (REF / PAGEREF / NOTEREF) z automatyczną zakładką _Ref… ──
function applyXrefInsertInXml(xml, edit) {
  const doc = composeParse(xml);
  const paragraphs = collectParagraphElements(doc.documentElement, "all");
  const p = paragraphs[edit.index];
  if (!p) return { xml, count: 0 };
  const kind = /^(REF|PAGEREF|NOTEREF)$/i.test(edit.kind || "") ? edit.kind.toUpperCase() : "REF";
  let bmName = String(edit.bookmark || "").trim();
  const existingStarts = Array.from(doc.getElementsByTagNameNS(W_NS, "bookmarkStart"));
  const usedNames = new Set(existingStarts.map((b) => (b.getAttributeNS(W_NS, "name") || b.getAttribute("w:name") || "").toLowerCase()));
  const maxBmId = existingStarts.reduce((m, b) => Math.max(m, parseInt(b.getAttributeNS(W_NS, "id") || b.getAttribute("w:id") || "0", 10) || 0), 0);

  if (!bmName || !usedNames.has(bmName.toLowerCase())) {
    if (!bmName) {
      do { bmName = `_Ref${Math.floor(1e8 + Math.random() * 9e8)}`; } while (usedNames.has(bmName.toLowerCase()));
    }
    const bmId = String(maxBmId + 1);
    if (edit.targetNoteId != null) {
      const refTag = edit.targetNoteKind === "endnote" ? "endnoteReference" : "footnoteReference";
      const refEl = Array.from(doc.getElementsByTagNameNS(W_NS, refTag)).find((n) => (n.getAttributeNS(W_NS, "id") || n.getAttribute("w:id")) === String(edit.targetNoteId));
      const run = refEl?.parentNode;
      if (!run || !run.parentNode) return { xml, count: 0 };
      const st = composeEl(doc, "bookmarkStart", { id: bmId, name: bmName });
      const en = composeEl(doc, "bookmarkEnd", { id: bmId });
      run.parentNode.insertBefore(st, run);
      run.parentNode.insertBefore(en, run.nextSibling);
    } else if (Number.isFinite(edit.targetParaIndex)) {
      const tp = paragraphs[edit.targetParaIndex];
      if (!tp) return { xml, count: 0 };
      const st = composeEl(doc, "bookmarkStart", { id: bmId, name: bmName });
      const en = composeEl(doc, "bookmarkEnd", { id: bmId });
      const pPr = composeDirectChild(tp, "pPr");
      tp.insertBefore(st, pPr ? pPr.nextSibling : tp.firstChild);
      tp.appendChild(en);
    } else {
      return { xml, count: 0 };
    }
  }

  const displayText = String(edit.text || bmName);
  const switches = kind === "NOTEREF" ? "\\f \\h" : "\\h";
  const instr = ` ${kind} ${bmName} ${switches} `;
  const fldXml = `<w:fldSimple xmlns:w="${W_NS}" w:instr="${escXml(instr)}"><w:r><w:t xml:space="preserve">${composeXmlText(displayText)}</w:t></w:r></w:fldSimple>`;
  const runs = extractRunsFromParagraphXml(p);
  const total = previewRunsToPlainText(runs).length;
  const at = Math.max(0, Math.min(total, edit.offset | 0));
  const { before, after } = composeSliceRuns(runs, at, at);
  applyRunsToParagraphXml(p, [...before, { island: fldXml, text: displayText }, ...after]);
  return { xml: composeSerialize(doc), count: 1 };
}

function composeTableBorders(doc, tbl, kind) {
  let tblPr = composeDirectChild(tbl, "tblPr");
  if (!tblPr) { tblPr = composeEl(doc, "tblPr"); tbl.insertBefore(tblPr, tbl.firstChild); }
  const old = composeDirectChild(tblPr, "tblBorders");
  if (old) tblPr.removeChild(old);
  const b = composeEl(doc, "tblBorders");
  const line = { val: "single", sz: 4, space: 0, color: "auto" };
  const none = { val: "none", sz: 0, space: 0, color: "auto" };
  ["top", "left", "bottom", "right", "insideH", "insideV"].forEach((side) => {
    const inside = side.startsWith("inside");
    b.appendChild(composeEl(doc, side, kind === "none" || (kind === "outside" && inside) ? none : line));
  });
  composeOrderedChild(tblPr, b, COMPOSE_TBLPR_ORDER);
  // krawędzie pojedynczych komórek przesłaniałyby wybór dla całej tabeli
  composeRows(tbl).forEach((r) => composeCells(r).forEach((c) => { const tcPr = composeDirectChild(c, "tcPr"); const tb = tcPr && composeDirectChild(tcPr, "tcBorders"); if (tb) tcPr.removeChild(tb); }));
  return true;
}
function composeTableEvenCols(tbl) {
  const gridEl = composeDirectChild(tbl, "tblGrid");
  const widths = composeGridWidths(tbl);
  if (!gridEl || widths.length < 2) return false;
  const each = Math.round(widths.reduce((x, y) => x + y, 0) / widths.length);
  Array.from(gridEl.childNodes).filter((n) => n.localName === "gridCol").forEach((g) => g.setAttributeNS(W_NS, "w:w", String(each)));
  composeFitCellWidths(tbl);
  return true;
}
// Szerokości kolumn z przeciągnięcia krawędzi (compose-ui.js): jedna wartość (twipy) na kolumnę
// siatki — siatka, szerokości komórek (ze scaleniami) i szerokość tabeli = suma (jak Word po
// przeciągnięciu krawędzi).
function composeTableSetWidths(doc, tbl, widths) {
  const gridEl = composeDirectChild(tbl, "tblGrid");
  const cols = gridEl ? Array.from(gridEl.childNodes).filter((n) => n.nodeType === 1 && n.localName === "gridCol") : [];
  if (!Array.isArray(widths) || !cols.length || widths.length !== cols.length || widths.some((w) => !Number.isFinite(w) || w < 120 || w > 40000)) return false;
  cols.forEach((g, i) => g.setAttributeNS(W_NS, "w:w", String(Math.round(widths[i]))));
  composeFitCellWidths(tbl);
  const tblPr = composeDirectChild(tbl, "tblPr");
  if (tblPr) {
    const total = String(Math.round(widths.reduce((x, y) => x + y, 0)));
    let tw = composeDirectChild(tblPr, "tblW");
    if (!tw) { tw = composeEl(doc, "tblW", { w: total, type: "dxa" }); composeOrderedChild(tblPr, tw, COMPOSE_TBLPR_ORDER); }
    else { tw.setAttributeNS(W_NS, "w:w", total); tw.setAttributeNS(W_NS, "w:type", "dxa"); }
  }
  return true;
}
function composeScopeCells(rows, tr, tc, scope) {
  const col = composeGridStart(tc);
  return scope === "row" ? composeCells(tr)
    : scope === "col" ? rows.map((r) => composeCellAtCol(r, col)).filter((c) => c && composeGridStart(c) <= col && col < composeGridStart(c) + composeSpan(c))
    : scope === "table" ? rows.flatMap((r) => composeCells(r))
    : [tc];
}

// Sortowanie wierszy jak w Wordzie (Układ tabeli → Sortuj; tools/word-oracle/probe-table-sort.js).
// edit.keys: [{ col (kolumna siatki), type: "text"|"num"|"date"|"auto", order: "asc"|"desc" }] — do 2
// kluczy (okno „Sortuj…”); bez keys: kolumna z kursorem, edit.order, rodzaj „auto” (szybkie przyciski).
// Liczby: „2,5”, „1.5”, „12 zł”, „(5)” = −5, „1 000” = 1 (jak Word); daty d.m.r, r-m-d, m/d/r; tekst po
// polsku bez wielkości liter; liczy się 1. akapit komórki. Komórki bez liczby/daty i puste na początku
// (malejąco na końcu), remisy w kolejności z pliku. „auto”: daty albo liczby, gdy taka jest ponad
// połowa niepustych komórek, inaczej tekst. Na górze zostają wiersze powtarzane (w:tblHeader — inaczej
// niż Word bez „wiersza nagłówka”) albo edit.header pierwszych; edit.noHeader — żaden.
// Tabela ze scaleniem pionowym w sortowanej części — bez zmian (false).
function composeTableSortKey(tc) {
  const p = tc && Array.from(tc.childNodes).find((n) => n.localName === "p" && n.namespaceURI === W_NS); // Word: tylko 1. akapit
  return p ? Array.from(p.getElementsByTagNameNS(W_NS, "t")).map((t) => t.textContent).join("") : "";
}
function composeSortNumber(s) {
  const m = /^\s*(\()?(-)?(\d+(?:[.,]\d+)?)/.exec(s);
  return m ? (m[1] || m[2] ? -1 : 1) * parseFloat(m[3].replace(",", ".")) : null;
}
function composeSortDate(s) {
  const t = s.trim();
  let m, y, mo, d;
  if ((m = /^(\d{1,2})\.(\d{1,2})\.(\d{4})$/.exec(t))) [d, mo, y] = m.slice(1).map(Number);
  else if ((m = /^(\d{4})-(\d{1,2})-(\d{1,2})$/.exec(t))) [y, mo, d] = m.slice(1).map(Number);
  else if ((m = /^(\d{1,2})\/(\d{1,2})\/(\d{4})$/.exec(t))) [mo, d, y] = m.slice(1).map(Number);
  else return null;
  const dt = new Date(Date.UTC(y, mo - 1, d));
  return dt.getUTCMonth() === mo - 1 && dt.getUTCDate() === d ? dt.getTime() : null;
}
// rodzaj kolumny z jej tekstów: daty przed liczbami („2024-03-05” ≠ 2024); „brak” w kolumnie kwot nie psuje
function composeSortGuess(texts) {
  const filled = texts.filter((k) => k.trim());
  const most = (f) => filled.length > 0 && filled.filter((k) => f(k) != null).length * 2 > filled.length;
  return most(composeSortDate) ? "date" : most(composeSortNumber) ? "num" : "text";
}
const composeRowIsHeader = (tr) => { const pr = composeDirectChild(tr, "trPr"); const h = pr && composeDirectChild(pr, "tblHeader"); return !!h && !/^(0|false|off)$/.test(composeWAttr(h, "val") || ""); };
// do okna „Sortuj…”: { cols: liczba kolumn siatki, texts: [wiersz][kolumna] (1. akapity), headRows: powtarzane na górze }
function composeTableSortInfo(tbl) {
  const rows = composeRows(tbl);
  const cols = rows.reduce((n, r) => Math.max(n, composeCells(r).reduce((k, c) => k + composeSpan(c), 0)), 0);
  let headRows = 0;
  while (headRows < rows.length && composeRowIsHeader(rows[headRows])) headRows++;
  return { cols, headRows, texts: rows.map((r) => Array.from({ length: cols }, (_, c) => composeTableSortKey(composeCellAtCol(r, c)))) };
}
function composeTableSort(tbl, col, edit) {
  const rows = composeRows(tbl);
  let head = 0;
  if (!edit.noHeader) {
    while (head < rows.length && composeRowIsHeader(rows[head])) head++;
    head = Math.max(head, Math.min(rows.length, edit.header | 0));
  }
  const body = rows.slice(head);
  if (body.length < 2 || body.some((r) => composeCells(r).some((c) => composeVMerge(c)))) return false;
  const coll = new Intl.Collator("pl", { sensitivity: "base" });
  const PARSE = { num: composeSortNumber, date: composeSortDate };
  const keys = (Array.isArray(edit.keys) && edit.keys.length ? edit.keys.slice(0, 3) : [{ col, type: "auto", order: edit.order }]).map((k) => {
    const texts = body.map((r) => composeTableSortKey(composeCellAtCol(r, k.col | 0)));
    const type = ["text", "num", "date"].includes(k.type) ? k.type : composeSortGuess(texts);
    const parse = PARSE[type];
    const vals = texts.map((x) => (parse ? (x.trim() ? parse(x) : null) : x));
    const cmp = (x, y) => (!parse ? coll.compare(x, y) : x == null || y == null ? Number(y == null) - Number(x == null) : x - y);
    return { vals, cmp, sign: k.order === "desc" ? -1 : 1 };
  });
  const order = body.map((r, i) => i).sort((i, j) => { // sort stabilny — remisy jak w pliku
    for (const k of keys) { const c = k.sign * k.cmp(k.vals[i], k.vals[j]); if (c) return c; }
    return 0;
  });
  if (order.every((v, i) => v === i)) return true;
  const after = rows[rows.length - 1].nextSibling;
  order.forEach((i) => tbl.insertBefore(body[i], after));
  return true;
}

// op "table": { index, action } — rowAbove / rowBelow / colLeft / colRight / delRow / delCol / delTable
function applyTableInXml(xml, edit) {
  const doc = composeParse(xml);
  const paragraphs = collectParagraphElements(doc.documentElement, "all");
  const p = paragraphs[edit.index];
  const cell = p && composeCellOf(p);
  if (!cell) return { xml, count: 0 };
  const { tbl, tr, tc, gridCol } = cell;
  const rows = composeRows(tbl);
  const gridEl = composeDirectChild(tbl, "tblGrid");
  const gridCols = gridEl ? Array.from(gridEl.childNodes).filter((n) => n.localName === "gridCol") : [];
  const a = edit.action;
  if (a === "rowAbove" || a === "rowBelow") {
    const nr = composeEl(doc, "tr");
    const trPr = composeDirectChild(tr, "trPr");
    if (trPr) nr.appendChild(trPr.cloneNode(true));
    // wiersz wstawiony w środek scalenia pionowego je przedłuża (jak w Wordzie)
    const below = a === "rowAbove" ? tr : rows[rows.indexOf(tr) + 1];
    composeCells(tr).forEach((c) => {
      const nc = composeBlankCell(doc, c);
      const under = below && composeCellAtCol(below, composeGridStart(c));
      if (composeVMerge(under) === "continue") composeSetVMerge(doc, nc, "continue");
      nr.appendChild(nc);
    });
    tbl.insertBefore(nr, a === "rowAbove" ? tr : tr.nextSibling);
  } else if (a === "colLeft" || a === "colRight") {
    const at = a === "colLeft" ? gridCol : gridCol + composeSpan(tc); // nowa kolumna siatki na tej pozycji
    const ref = gridCols[Math.min(gridCols.length - 1, a === "colLeft" ? gridCol : gridCol + composeSpan(tc) - 1)];
    const total = gridCols.reduce((s, g) => s + (parseInt(g.getAttributeNS(W_NS, "w"), 10) || 0), 0);
    const newW = parseInt(ref?.getAttributeNS(W_NS, "w"), 10) || Math.round(total / Math.max(1, gridCols.length));
    if (gridEl) {
      const g = composeEl(doc, "gridCol", { w: newW });
      gridEl.insertBefore(g, gridCols[at] || null);
      // ta sama szerokość tabeli: wszystkie kolumny proporcjonalnie węższe
      const all = Array.from(gridEl.childNodes).filter((n) => n.localName === "gridCol");
      const sum = all.reduce((s, x) => s + (parseInt(x.getAttributeNS(W_NS, "w"), 10) || 0), 0);
      const k = total > 0 && sum > 0 ? total / sum : 1;
      all.forEach((x) => x.setAttributeNS(W_NS, "w:w", String(Math.max(200, Math.round((parseInt(x.getAttributeNS(W_NS, "w"), 10) || 0) * k)))));
    }
    rows.forEach((r) => {
      // komórka scalona w poziomie PRZEZ miejsce nowej kolumny — tylko szersza (jak w Wordzie)
      const across = composeCells(r).find((c) => { const st = composeGridStart(c); return st < at && at < st + composeSpan(c); });
      if (across) {
        let tcPr = composeDirectChild(across, "tcPr");
        let span = tcPr && composeDirectChild(tcPr, "gridSpan");
        span.setAttributeNS(W_NS, "w:val", String(composeSpan(across) + 1));
        return;
      }
      const near = composeCellAtCol(r, a === "colLeft" ? at : at - 1) || composeCells(r).slice(-1)[0];
      if (!near) return;
      const nc = composeBlankCell(doc, near);
      const tcPr = composeDirectChild(nc, "tcPr");
      const span = tcPr && composeDirectChild(tcPr, "gridSpan");
      if (span) tcPr.removeChild(span);
      if (gridEl) composeSetCellWidth(nc, parseInt(Array.from(gridEl.childNodes).filter((n) => n.localName === "gridCol")[at]?.getAttributeNS(W_NS, "w"), 10) || newW);
      const start = composeGridStart(near);
      // wstaw przed komórką zaczynającą się na „at”, inaczej za komórką obejmującą at−1
      const before = composeCells(r).find((c) => composeGridStart(c) >= at);
      if (a === "colLeft" && start === at) r.insertBefore(nc, near);
      else if (before) r.insertBefore(nc, before);
      else r.appendChild(nc);
    });
    // szerokości komórek z nowej siatki (komórka scalona = suma swoich kolumn)
    if (gridEl) {
      const all = Array.from(gridEl.childNodes).filter((n) => n.localName === "gridCol").map((g) => parseInt(g.getAttributeNS(W_NS, "w"), 10) || 0);
      rows.forEach((r) => composeCells(r).forEach((c) => {
        const st = composeGridStart(c);
        const w = all.slice(st, st + composeSpan(c)).reduce((x, y) => x + y, 0);
        if (w) composeSetCellWidth(c, w);
      }));
    }
  } else if (a === "delRow") {
    if (rows.length <= 1) return applyTableInXml(xml, { ...edit, action: "delTable" });
    // usuwany wiersz zaczynał scalenie pionowe — jego ciąg dalszy staje się początkiem
    const next = rows[rows.indexOf(tr) + 1];
    if (next) composeCells(tr).forEach((c) => {
      if (composeVMerge(c) !== "restart") return;
      const under = composeCellAtCol(next, composeGridStart(c));
      if (composeVMerge(under) === "continue") composeSetVMerge(doc, under, "restart");
    });
    tbl.removeChild(tr);
  } else if (a === "delCol") {
    if (gridCols.length <= 1 || rows.every((r) => composeCells(r).length <= 1)) return applyTableInXml(xml, { ...edit, action: "delTable" });
    rows.forEach((r) => {
      const c = composeCellAtCol(r, gridCol);
      if (!c) return;
      const s = composeSpan(c);
      if (s > 1) { // komórka scalona w poziomie — tylko węższa
        const tcPr = composeDirectChild(c, "tcPr");
        composeDirectChild(tcPr, "gridSpan").setAttributeNS(W_NS, "w:val", String(s - 1));
      } else if (composeCells(r).length > 1) r.removeChild(c);
    });
    if (gridCols[gridCol]) gridEl.removeChild(gridCols[gridCol]);
  } else if (a === "align") {
    // Wyrównanie w komórce jak w Wordzie (Układ tabeli → Wyrównanie): poziomo = akapity komórki
    // (w:jc), pionowo = komórka (w:vAlign). Zakres: komórka / wiersz / kolumna / tabela.
    const col = composeGridStart(tc);
    const targets = edit.scope === "row" ? composeCells(tr)
      : edit.scope === "col" ? rows.map((r) => composeCellAtCol(r, col)).filter((c) => c && composeGridStart(c) <= col && col < composeGridStart(c) + composeSpan(c))
      : edit.scope === "table" ? rows.flatMap((r) => composeCells(r))
      : [tc];
    const TCPR_ORDER = COMPOSE_TCPR_ORDER;
    targets.forEach((cell) => {
      if (["top", "center", "bottom"].includes(edit.v)) {
        let tcPr = composeDirectChild(cell, "tcPr");
        if (!tcPr) { tcPr = composeEl(doc, "tcPr"); cell.insertBefore(tcPr, cell.firstChild); }
        const old = composeDirectChild(tcPr, "vAlign");
        if (old) tcPr.removeChild(old);
        if (edit.v !== "top") { // „góra” = domyślne w Wordzie — bez wpisu
          const el = composeEl(doc, "vAlign", { val: edit.v });
          const after = TCPR_ORDER.slice(TCPR_ORDER.indexOf("vAlign") + 1).map((n) => composeDirectChild(tcPr, n)).find(Boolean);
          tcPr.insertBefore(el, after || null);
        }
      }
      if (["left", "center", "right", "both"].includes(edit.h)) {
        Array.from(cell.childNodes).filter((n) => n.localName === "p" && n.namespaceURI === W_NS).forEach((p) => {
          composeSetPPrChild(composeEnsurePPr(p), "jc", { val: edit.h });
        });
      }
    });
  } else if (a === "merge") {
    // toIndex — akapit w drugim rogu zaznaczenia; dir — „z prawą” / „z dolną” (dotyk)
    let r0 = rows.indexOf(tr), r1 = r0, c0 = gridCol, c1 = gridCol + composeSpan(tc) - 1;
    if (Number.isFinite(edit.toIndex)) {
      const other = paragraphs[edit.toIndex] && composeCellOf(paragraphs[edit.toIndex]);
      if (!other || other.tbl !== tbl) return { xml, count: 0 };
      const or = rows.indexOf(other.tr);
      r0 = Math.min(r0, or); r1 = Math.max(r1, or);
      c0 = Math.min(c0, other.gridCol); c1 = Math.max(c1, other.gridCol + composeSpan(other.tc) - 1);
    } else if (edit.dir === "right") {
      const next = composeCells(tr)[composeCells(tr).indexOf(tc) + 1];
      if (!next) return { xml, count: 0 };
      c1 = composeGridStart(next) + composeSpan(next) - 1;
    } else if (edit.dir === "down") {
      while (rows[r1 + 1] && composeVMerge(composeCellAtCol(rows[r1 + 1], c0)) === "continue") r1++;
      if (!rows[r1 + 1]) return { xml, count: 0 };
      r1++;
    }
    if (!composeTableMerge(doc, tbl, { r0, r1, c0, c1 })) return { xml, count: 0 };
  } else if (a === "split") {
    if (!composeTableSplit(doc, tbl, tc)) return { xml, count: 0 };
  } else if (a === "headerRow") {
    composeTableHeaderRows(doc, tbl, tr);
  } else if (a === "cantSplit") {
    composeTableCantSplit(doc, tr);
  } else if (a === "shade") {
    const fill = /^[0-9A-F]{6}$/i.test(edit.fill || "") ? edit.fill.toUpperCase() : null;
    composeScopeCells(rows, tr, tc, edit.scope).forEach((c) => composeSetTcPrChild(doc, c, "shd", fill ? { val: "clear", color: "auto", fill } : null));
  } else if (a === "textDir") {
    // kierunek tekstu w komórce (Word: Układ tabeli → Kierunek tekstu): poziomo / w dół 90° / w górę 270°
    if (!["lrTb", "tbRl", "btLr"].includes(edit.dir)) return { xml, count: 0 };
    composeScopeCells(rows, tr, tc, edit.scope).forEach((c) => composeSetTcPrChild(doc, c, "textDirection", edit.dir === "lrTb" ? null : { val: edit.dir }));
  } else if (a === "borders") {
    if (!["all", "outside", "none"].includes(edit.kind)) return { xml, count: 0 };
    composeTableBorders(doc, tbl, edit.kind);
  } else if (a === "evenCols") {
    if (!composeTableEvenCols(tbl)) return { xml, count: 0 };
  } else if (a === "sort") {
    if (!composeTableSort(tbl, gridCol, edit)) return { xml, count: 0 };
  } else if (a === "rowHeight") {
    // wysokość wiersza (Word: przeciągnięcie dolnej krawędzi wiersza) — „co najmniej” (wiersz nie
    // staje się niższy niż jego tekst); wiersz z wysokością „dokładnie” zostaje „dokładnie”
    const h = Math.round(Number(edit.height));
    if (!(h >= 20 && h <= 31680)) return { xml, count: 0 };
    let trPr = composeDirectChild(tr, "trPr");
    if (!trPr) { trPr = composeEl(doc, "trPr"); tr.insertBefore(trPr, composeDirectChild(tr, "tblPrEx") ? composeDirectChild(tr, "tblPrEx").nextSibling : tr.firstChild); }
    const old = composeDirectChild(trPr, "trHeight");
    const rule = old?.getAttributeNS(W_NS, "hRule") === "exact" ? "exact" : "atLeast";
    const el = composeEl(doc, "trHeight", { val: h, hRule: rule });
    if (old) trPr.replaceChild(el, old);
    else trPr.insertBefore(el, Array.from(trPr.childNodes).find((n) => n.nodeType === 1 && ["jc", "hidden", "ins", "del", "trPrChange"].includes(n.localName)) || null);
  } else if (a === "colWidths") {
    if (!composeTableSetWidths(doc, tbl, edit.widths)) return { xml, count: 0 };
  } else if (a === "delTable") {
    const parent = tbl.parentNode;
    // tabela w komórce — komórka musi kończyć się akapitem
    if (parent.localName === "tc" && !Array.from(parent.childNodes).some((n) => n !== tbl && n.localName === "p")) parent.insertBefore(composeEl(doc, "p"), tbl.nextSibling);
    parent.removeChild(tbl);
  } else {
    return { xml, count: 0 };
  }
  return { xml: composeSerialize(doc), count: 1 };
}

// ── obrazy ───────────────────────────────────────────────────────────────────
const COMPOSE_NS = {
  wp: "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
  a: "http://schemas.openxmlformats.org/drawingml/2006/main",
  pic: "http://schemas.openxmlformats.org/drawingml/2006/picture",
  r: "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
};
const COMPOSE_EMU_PER_TWIP = 635;
const COMPOSE_EMU_PER_PX = 9525; // 96 dpi

async function composeAddMedia(zip, bytes, ext, mime) {
  let n = 1;
  while (zip.file(`word/media/image${n}.${ext}`)) n++;
  const name = `image${n}.${ext}`;
  zip.file(`word/media/${name}`, bytes);
  const ctFile = zip.file("[Content_Types].xml");
  if (ctFile) {
    let ct = await ctFile.async("string");
    if (!new RegExp(`Extension="${ext}"`, "i").test(ct)) {
      ct = ct.replace("<Default ", `<Default Extension="${ext}" ContentType="${mime}"/><Default `);
      zip.file("[Content_Types].xml", ct);
    }
  }
  const rels = await composeReadRels(zip);
  const rid = composeAddRel(rels.doc, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image", `media/${name}`, false);
  zip.file(rels.path, composeSerialize(rels.doc));
  return { rid, name };
}

function composeDrawingXml({ rid, cx, cy, id, name, descr }) {
  return `<w:r xmlns:w="${W_NS}"><w:drawing><wp:inline xmlns:wp="${COMPOSE_NS.wp}" distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${cx}" cy="${cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:docPr id="${id}" name="${escXml(name)}" descr="${escXml(descr)}"/><wp:cNvGraphicFramePr><a:graphicFrameLocks xmlns:a="${COMPOSE_NS.a}" noChangeAspect="1"/></wp:cNvGraphicFramePr><a:graphic xmlns:a="${COMPOSE_NS.a}"><a:graphicData uri="${COMPOSE_NS.pic}"><pic:pic xmlns:pic="${COMPOSE_NS.pic}"><pic:nvPicPr><pic:cNvPr id="0" name="${escXml(name)}" descr="${escXml(descr)}"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip xmlns:r="${COMPOSE_NS.r}" r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
}

// op "imageReplace": { index, nth, count, bytes (Uint8Array), ext, mime } — „Zamień obraz” (Word:
// Zmień obraz). Nowy plik w TYM SAMYM miejscu i rozmiarze: wp:extent, kotwica, oblewanie, opis
// zostają, zmienia się tylko r:embed (proporcje dopasowuje wcześniej przeglądarka — przycięcie albo
// białe pasy, compose-ui.js). Przycięcie z pliku (a:srcRect) i warianty SVG dotyczyły starego obrazu —
// usuwane. Stary plik z paczki znika, gdy nic już go nie używa. nth/count = który obraz w akapicie
// w podglądzie (docImageTargets) — gdy liczba się nie zgadza, tylko obrazy w linii tekstu.
async function applyImageReplaceInZip(zip, xml, edit) {
  const doc = composeParse(xml);
  const p = collectParagraphElements(doc.documentElement, "all")[edit.index];
  if (!p || !edit.bytes?.length) return { xml, count: 0 };
  let runs = composeImageRuns(p);
  if (edit.count != null && runs.length !== edit.count) {
    runs = runs.filter((r) => Array.from(r.getElementsByTagNameNS(COMPOSE_NS.wp, "inline")).length);
    if (runs.length !== edit.count) return { xml, count: 0 };
  }
  const run = runs[edit.nth | 0];
  const blip = run && Array.from(run.getElementsByTagNameNS(COMPOSE_NS.a, "blip")).find((b) => b.getAttributeNS(COMPOSE_NS.r, "embed"));
  if (!blip) return { xml, count: 0 };
  const oldRid = blip.getAttributeNS(COMPOSE_NS.r, "embed");
  const { rid } = await composeAddMedia(zip, edit.bytes, edit.ext, edit.mime);
  blip.setAttributeNS(COMPOSE_NS.r, "r:embed", rid);
  Array.from(blip.childNodes).filter((n) => n.localName === "extLst").forEach((n) => blip.removeChild(n));
  const fill = blip.parentNode;
  Array.from(fill?.childNodes || []).filter((n) => n.localName === "srcRect").forEach((n) => fill.removeChild(n));
  const out = composeSerialize(doc);
  if (oldRid && oldRid !== rid && !out.includes(`"${oldRid}"`)) await composeDropMediaRel(zip, oldRid);
  return { xml: out, count: 1 };
}

// Powiązanie z obrazem, którego nic już nie używa: wpis w rels i plik w word/media (o ile żaden
// inny rels — nagłówek, stopka — nie wskazuje tego samego pliku).
async function composeDropMediaRel(zip, rid) {
  const rels = await composeReadRels(zip);
  const rel = Array.from(rels.doc.documentElement.getElementsByTagName("Relationship")).find((r) => r.getAttribute("Id") === rid);
  if (!rel || !/\/image$/.test(rel.getAttribute("Type") || "") || rel.getAttribute("TargetMode") === "External") return;
  const target = rel.getAttribute("Target") || "";
  rel.remove();
  zip.file(rels.path, composeSerialize(rels.doc));
  const media = `word/${target.replace(/^\/?word\//, "").replace(/^\//, "")}`;
  const others = zip.file(/_rels\/.*\.rels$/).filter((f) => f.name !== rels.path);
  for (const f of others) if ((await f.async("string")).includes(target.split("/").pop())) return;
  if (zip.file(media)) zip.remove(media);
}

// op "imageInsert": { index, bytes (Uint8Array), ext, mime, width, height (px), descr }
// Obraz w osobnym akapicie (wyśrodkowany) pod akapitem z kursorem — albo w nim, gdy jest pusty.
// Szerszy niż tekst — zmniejszony do szerokości tekstu (proporcje zostają).
async function applyImageInsertInZip(zip, xml, edit) {
  const doc = composeParse(xml);
  const paragraphs = collectParagraphElements(doc.documentElement, "all");
  const p = paragraphs[edit.index];
  if (!p || !edit.bytes?.length) return { xml, count: 0 };
  const { rid, name } = await composeAddMedia(zip, edit.bytes, edit.ext, edit.mime);
  const maxCx = composeTextWidthTwips(doc, p) * COMPOSE_EMU_PER_TWIP;
  // pionowe zdjęcia / zrzuty ekranu: mieszczą się na jednej stronie z miejscem na podpis (~88% pola treści)
  const maxCy = Math.round(composeTextHeightTwips(doc, p) * COMPOSE_EMU_PER_TWIP * 0.88);
  let cx = Math.round((edit.width || 600) * COMPOSE_EMU_PER_PX);
  let cy = Math.round((edit.height || 400) * COMPOSE_EMU_PER_PX);
  if (cx > maxCx) { cy = Math.round(cy * maxCx / cx); cx = maxCx; }
  if (cy > maxCy) { cx = Math.round(cx * maxCy / cy); cy = maxCy; }
  const ids = Array.from(doc.getElementsByTagNameNS(COMPOSE_NS.wp, "docPr")).map((d) => parseInt(d.getAttribute("id") || "", 10) || 0);
  const id = Math.max(0, ...ids) + 1;
  const runEl = doc.importNode(composeParse(composeDrawingXml({ rid, cx, cy, id, name: edit.name || name, descr: edit.descr || "" })).documentElement, true);
  const empty = !getParagraphText(p).trim() && !p.getElementsByTagNameNS(W_NS, "drawing").length && !p.getElementsByTagNameNS(W_NS, "sdt").length;
  let target = p;
  if (!empty) {
    target = composeNewParagraphAfter(p);
    composeMoveSectPr(p, target);
  }
  const pPr = composeEnsurePPr(target);
  composeSetPPrChild(pPr, "jc", { val: "center" });
  target.appendChild(runEl);
  // pod obrazem musi być gdzie pisać dalej
  const after = target.nextSibling && target.nextSibling.nodeType === 1 ? target.nextSibling : null;
  if (!after || after.localName !== "p") {
    const np = composeNewParagraphAfter(target);
    composeMoveSectPr(target, np);
  }
  return { xml: composeSerialize(doc), count: 1 };
}

// op "tabStop": { index, from, to } (twipy) — przesunięcie tabulatora akapitu, np. końca kropek
// („Miejscowość: ………… Teren nr:”) — to samo, co przeciągnięcie znacznika na linijce Worda.
// Tabulator wprost w akapicie: nowa pozycja; ze stylu: „wyczyść” starą pozycję + nowy (jak Word).
function applyTabStopInXml(xml, edit) {
  const doc = composeParse(xml);
  const p = collectParagraphElements(doc.documentElement, "all")[edit.index];
  const from = Math.round(Number(edit.from)), to = Math.round(Number(edit.to));
  if (!p || !Number.isFinite(from) || !Number.isFinite(to) || to <= 0 || Math.abs(to - from) < 1) return { xml, count: 0 };
  const pPr = composeEnsurePPr(p);
  let tabs = composeDirectChild(pPr, "tabs");
  const pos = (t) => parseInt(t.getAttributeNS(W_NS, "pos"), 10);
  const own = tabs ? Array.from(tabs.childNodes).filter((n) => n.nodeType === 1 && n.localName === "tab") : [];
  let hit = own.find((t) => Math.abs(pos(t) - from) <= 3 && t.getAttributeNS(W_NS, "val") !== "clear");
  if (!tabs) { tabs = composeEl(doc, "tabs"); composeSetPPrChild(pPr, "tabs", tabs); }
  if (hit) {
    hit.setAttributeNS(W_NS, "w:pos", String(to));
  } else {
    if (!edit.leader) return { xml, count: 0 };
    tabs.appendChild(composeEl(doc, "tab", { val: "clear", pos: from }));
    hit = composeEl(doc, "tab", { val: edit.align || "left", leader: edit.leader, pos: to });
    tabs.appendChild(hit);
  }
  // rosnąco po pozycji (tak zapisuje Word)
  Array.from(tabs.childNodes).filter((n) => n.nodeType === 1).sort((a, b) => pos(a) - pos(b)).forEach((n) => tabs.appendChild(n));
  return { xml: composeSerialize(doc), count: 1 };
}

// ── tabulatory akapitu (okno „Tabulatory…”, jak w Wordzie: Akapit → Tabulatory) ─────────────
// Widoczne = ze stylu (łańcuch w:basedOn, styl domyślny gdy brak w:pStyle) + własne akapitu
// (własne „clear” wyłącza tabulator stylu). Zapis jak w Wordzie: w akapicie tylko różnica wobec
// stylu — własne pozycje i „clear” dla tabulatorów stylu, których nie ma być.
const COMPOSE_TAB_ALIGNS = ["left", "center", "right", "decimal"];
const COMPOSE_TAB_LEADERS = ["none", "dot", "hyphen", "underscore"];
const composeTabOf = (t) => ({ pos: parseInt(t.getAttributeNS(W_NS, "pos"), 10), align: t.getAttributeNS(W_NS, "val") || "left", leader: t.getAttributeNS(W_NS, "leader") || "none" });
function composeTabsApply(map, tabsEl) {
  if (!tabsEl) return;
  Array.from(tabsEl.childNodes).filter((n) => n.nodeType === 1 && n.localName === "tab").forEach((n) => {
    const tab = composeTabOf(n);
    if (!Number.isFinite(tab.pos)) return;
    [...map.keys()].filter((k) => Math.abs(k - tab.pos) <= 3).forEach((k) => map.delete(k));
    if (tab.align !== "clear") map.set(tab.pos, tab);
  });
}
function composeStyleTabs(stylesDoc, styleId) {
  const map = new Map();
  if (!stylesDoc) return map;
  const all = Array.from(stylesDoc.getElementsByTagNameNS(W_NS, "style"));
  const chain = [];
  for (let id = styleId, guard = 0; id && guard < 20; guard++) {
    const st = all.find((x) => x.getAttributeNS(W_NS, "styleId") === id && x.getAttributeNS(W_NS, "type") === "paragraph");
    if (!st) break;
    chain.unshift(st);
    id = composeDirectChild(st, "basedOn")?.getAttributeNS(W_NS, "val");
  }
  chain.forEach((st) => composeTabsApply(map, composeDirectChild(composeDirectChild(st, "pPr") || st, "tabs")));
  return map;
}
function composeParaStyleId(p, stylesDoc) {
  const own = composeDirectChild(composeDirectChild(p, "pPr") || p, "pStyle")?.getAttributeNS(W_NS, "val");
  return own || (stylesDoc ? composeStylesIndex(stylesDoc).defaultId : null);
}
function composeEffectiveTabs(p, stylesDoc) {
  const map = composeStyleTabs(stylesDoc, composeParaStyleId(p, stylesDoc));
  composeTabsApply(map, composeDirectChild(composeDirectChild(p, "pPr") || p, "tabs"));
  return [...map.values()].sort((a, b) => a.pos - b.pos);
}
async function composeTabsFromBytes(bytes, index) {
  const zip = await JSZip.loadAsync(bytes);
  const doc = composeParse(await zip.file("word/document.xml").async("string"));
  const p = collectParagraphElements(doc.documentElement, "all")[index];
  const stylesXml = await zip.file("word/styles.xml")?.async("string");
  return p ? composeEffectiveTabs(p, stylesXml ? composeParse(stylesXml) : null) : [];
}
// op "tabsSet": { indices, stops: [{ pos (twips), align, leader }] } — docelowa lista tabulatorów
async function applyTabsSetInZip(zip, xml, edit) {
  const doc = composeParse(xml);
  const paragraphs = collectParagraphElements(doc.documentElement, "all");
  const targets = (edit.indices || []).map((i) => paragraphs[i]).filter(Boolean);
  const stops = (edit.stops || []).map((x) => ({ pos: Math.round(Number(x.pos)), align: COMPOSE_TAB_ALIGNS.includes(x.align) ? x.align : "left", leader: COMPOSE_TAB_LEADERS.includes(x.leader) ? x.leader : "none" }))
    .filter((x) => x.pos > 0 && x.pos <= 31680).sort((a, b) => a.pos - b.pos);
  if (!targets.length) return { xml, count: 0 };
  const stylesXml = await zip.file("word/styles.xml")?.async("string");
  const stylesDoc = stylesXml ? composeParse(stylesXml) : null;
  let count = 0;
  targets.forEach((p) => {
    const before = JSON.stringify(composeEffectiveTabs(p, stylesDoc));
    const fromStyle = composeStyleTabs(stylesDoc, composeParaStyleId(p, stylesDoc));
    const own = [];
    stops.forEach((x) => {
      const st = [...fromStyle.values()].find((y) => Math.abs(y.pos - x.pos) <= 3);
      if (!st || st.align !== x.align || st.leader !== x.leader) own.push(x);
    });
    fromStyle.forEach((y) => { if (!stops.some((x) => Math.abs(x.pos - y.pos) <= 3)) own.push({ pos: y.pos, align: "clear", leader: "none" }); });
    own.sort((a, b) => a.pos - b.pos);
    const pPr = composeEnsurePPr(p);
    if (!own.length) composeSetPPrChild(pPr, "tabs", null);
    else {
      const tabs = composeEl(doc, "tabs");
      own.forEach((x) => tabs.appendChild(composeEl(doc, "tab", x.leader !== "none" ? { val: x.align, leader: x.leader, pos: x.pos } : { val: x.align, pos: x.pos })));
      composeSetPPrChild(pPr, "tabs", tabs);
    }
    if (!pPr.firstChild) p.removeChild(pPr);
    if (JSON.stringify(composeEffectiveTabs(p, stylesDoc)) !== before) count++;
  });
  return { xml: count ? composeSerialize(doc) : xml, count };
}

// ── zawijanie obrazu (op "image" action "wrap") ─────────────────────────────────────────────
const COMPOSE_ANCHOR_ORDER = ["simplePos", "positionH", "positionV", "extent", "effectExtent", "wrapNone", "wrapSquare", "wrapTight", "wrapThrough", "wrapTopAndBottom", "docPr", "cNvGraphicFramePr", "graphic"];
function composeWpEl(doc, name, attrs, text) {
  const el = doc.createElementNS(COMPOSE_NS.wp, `wp:${name}`);
  Object.entries(attrs || {}).forEach(([k, v]) => el.setAttribute(k, String(v)));
  if (text != null) el.textContent = String(text);
  return el;
}
function composeAnchorPositionH(doc, anchor, align) {
  const old = Array.from(anchor.childNodes).find((n) => n.nodeType === 1 && n.localName === "positionH");
  const ph = composeWpEl(doc, "positionH", { relativeFrom: "column" });
  if (align === "left" || align === "center" || align === "right") ph.appendChild(composeWpEl(doc, "align", null, align));
  else ph.appendChild(composeWpEl(doc, "posOffset", null, 0));
  if (old) anchor.replaceChild(ph, old);
  else anchor.insertBefore(ph, Array.from(anchor.childNodes).find((n) => n.nodeType === 1 && COMPOSE_ANCHOR_ORDER.indexOf(n.localName) > 1) || null);
}
function composeWrapDrawing(doc, p, box, mode) {
  const kids = Array.from(box.childNodes).filter((n) => n.nodeType === 1);
  const keep = (name) => kids.find((n) => n.localName === name);
  if (mode === "inline") {
    if (box.localName === "inline") return null;
    const inl = composeWpEl(doc, "inline", { distT: 0, distB: 0, distL: 0, distR: 0 });
    ["extent", "effectExtent", "docPr", "cNvGraphicFramePr", "graphic"].forEach((n) => { const x = keep(n); if (x) inl.appendChild(x); });
    box.parentNode.replaceChild(inl, box);
    return inl;
  }
  let anchor = box;
  if (box.localName === "inline") {
    const zs = Array.from(doc.getElementsByTagNameNS(COMPOSE_NS.wp, "anchor")).map((a) => parseInt(a.getAttribute("relativeHeight"), 10) || 0);
    anchor = composeWpEl(doc, "anchor", { distT: 0, distB: 0, distL: 114300, distR: 114300, simplePos: 0, relativeHeight: Math.max(251659264, ...zs) + 1, behindDoc: 0, locked: 0, layoutInCell: 1, allowOverlap: 1 });
    anchor.appendChild(composeWpEl(doc, "simplePos", { x: 0, y: 0 }));
    // obraz zostaje tam, gdzie stał: wyrównanie akapitu → wyrównanie w kolumnie (także wyśrodkowany w Przyległe, jak Word)
    const jc = composeDirectChild(composeDirectChild(p, "pPr") || p, "jc")?.getAttributeNS(W_NS, "val");
    const h = jc === "right" || jc === "end" ? "right" : jc === "center" ? "center" : "left";
    composeAnchorPositionH(doc, anchor, h);
    const pv = composeWpEl(doc, "positionV", { relativeFrom: "paragraph" });
    pv.appendChild(composeWpEl(doc, "posOffset", null, 0));
    anchor.appendChild(pv);
    ["extent", "effectExtent", "docPr", "cNvGraphicFramePr", "graphic"].forEach((n) => {
      let x = keep(n);
      if (!x && n === "effectExtent") x = composeWpEl(doc, "effectExtent", { l: 0, t: 0, r: 0, b: 0 });
      if (x) anchor.appendChild(x);
    });
    box.parentNode.replaceChild(anchor, box);
  } else if (mode === "square") {
    // kotwica z PDF / wrapNone miała distL=0, distR=0 — przy Przyległe dajemy domyślny odstęp Worda (0,32 cm)
    const dl = parseInt(anchor.getAttribute("distL") || "0", 10) || 0;
    const dr = parseInt(anchor.getAttribute("distR") || "0", 10) || 0;
    if (dl === 0 && dr === 0) {
      anchor.setAttribute("distL", "114300");
      anchor.setAttribute("distR", "114300");
    }
  }
  Array.from(anchor.childNodes).filter((n) => n.nodeType === 1 && /^wrap/.test(n.localName)).forEach((n) => anchor.removeChild(n));
  const wrap = mode === "square" ? composeWpEl(doc, "wrapSquare", { wrapText: "bothSides" }) : mode === "topBottom" ? composeWpEl(doc, "wrapTopAndBottom") : composeWpEl(doc, "wrapNone");
  anchor.insertBefore(wrap, Array.from(anchor.childNodes).find((n) => n.nodeType === 1 && COMPOSE_ANCHOR_ORDER.indexOf(n.localName) > COMPOSE_ANCHOR_ORDER.indexOf("wrapTopAndBottom")) || null);
  anchor.setAttribute("behindDoc", mode === "behind" ? "1" : "0");
  return anchor;
}

function composeSetAnchorPagePos(doc, box, xPt, yPt) {
  const xEmu = Math.round(xPt * 12700);
  const yEmu = Math.round(yPt * 12700);
  box.setAttribute("simplePos", "0");
  Array.from(box.childNodes).forEach((n) => {
    if (n.nodeType !== 1) return;
    if (n.localName === "positionH" || n.localName === "positionV" || n.localName === "pctPosHOffset" || n.localName === "pctPosVOffset") {
      box.removeChild(n);
    }
  });
  const firstEl = Array.from(box.childNodes).find((n) => n.nodeType === 1) || null;
  let sp = Array.from(box.childNodes).find((n) => n.nodeType === 1 && n.localName === "simplePos");
  if (!sp) {
    sp = composeWpEl(doc, "simplePos", { x: 0, y: 0 });
    box.insertBefore(sp, firstEl);
  }
  const insertOrdered = (el) => {
    const idx = COMPOSE_ANCHOR_ORDER.indexOf(el.localName);
    const before = Array.from(box.childNodes).find((n) => n.nodeType === 1 && COMPOSE_ANCHOR_ORDER.indexOf(n.localName) > idx) || null;
    box.insertBefore(el, before);
  };
  const ph = composeWpEl(doc, "positionH", { relativeFrom: "page" });
  ph.appendChild(composeWpEl(doc, "posOffset", null, xEmu));
  insertOrdered(ph);
  const pv = composeWpEl(doc, "positionV", { relativeFrom: "page" });
  pv.appendChild(composeWpEl(doc, "posOffset", null, yEmu));
  insertOrdered(pv);
}

// op "image": { index, nth, count, action: "size" (widthPct, xPt?, yPt?) | "align" (align) | "alt" (descr) | "delete" | "wrap" (wrap) | "move" (xPt, yPt, toIndex?) }
// Obraz akapitu nr nth (jak w podglądzie — docImageTargets; count = ile ich tam jest; bez nth —
// pierwszy). Dawniej zawsze pierwszy w:drawing akapitu: przy dwóch obrazach zmieniał się nie ten,
// a pole tekstowe przed obrazem dostawało jego rozmiar / zawijanie. Także z plików z Worda.
function applyImageInXml(xml, edit) {
  const doc = composeParse(xml);
  const paragraphs = collectParagraphElements(doc.documentElement, "all");
  const p = paragraphs[edit.index];
  const runs = p ? composeImageRuns(p) : [];
  if (edit.count != null && runs.length !== edit.count) return { xml, count: 0 }; // podgląd ≠ plik — nic nie zgadujemy
  const drawing = runs[edit.nth | 0]?.getElementsByTagNameNS(W_NS, "drawing")[0];
  const box = drawing && Array.from(drawing.childNodes).find((n) => n.nodeType === 1 && (n.localName === "inline" || n.localName === "anchor"));
  if (!box) return { xml, count: 0 };
  const extent = Array.from(box.childNodes).find((n) => n.localName === "extent");
  if (edit.action === "size") {
    const cx0 = parseInt(extent?.getAttribute("cx"), 10);
    const cy0 = parseInt(extent?.getAttribute("cy"), 10);
    if (!cx0 || !cy0) return { xml, count: 0 };
    const pct = Math.max(5, Math.min(100, Number(edit.widthPct) || 100));
    let cx = Math.round(composeTextWidthTwips(doc, p) * COMPOSE_EMU_PER_TWIP * pct / 100);
    let cy = Math.round(cy0 * cx / cx0);
    const maxCy = composeTextHeightTwips(doc, p) * COMPOSE_EMU_PER_TWIP;
    if (cy > maxCy) { cx = Math.round(cx * maxCy / cy); cy = maxCy; }
    extent.setAttribute("cx", String(cx));
    extent.setAttribute("cy", String(cy));
    Array.from(box.getElementsByTagNameNS(COMPOSE_NS.a, "ext")).forEach((e) => {
      if (e.parentNode?.localName === "xfrm" && e.getAttribute("cx")) { e.setAttribute("cx", String(cx)); e.setAttribute("cy", String(cy)); }
    });
    // skalowanie z górnego/lewego rogu obrazu pływającego: przeciwległy róg zostaje nieruchomy
    if (box.localName === "anchor" && edit.xPt != null && edit.yPt != null) {
      const xPt = Number(edit.xPt), yPt = Number(edit.yPt);
      if (Number.isFinite(xPt) && Number.isFinite(yPt)) composeSetAnchorPagePos(doc, box, xPt, yPt);
    }
  } else if (edit.action === "align") {
    if (!COMPOSE_ALIGNS.includes(edit.align)) return { xml, count: 0 };
    // obraz pływający: wyrównanie w kolumnie (jak Word: Położenie → Wyrównanie względem kolumny)
    if (box.localName === "anchor") composeAnchorPositionH(doc, box, edit.align);
    else composeSetPPrChild(composeEnsurePPr(p), "jc", { val: edit.align });
  } else if (edit.action === "wrap") {
    // Zawijanie tekstu (Word: Opcje układu; tools/word-oracle/probe-image-wrap.js): w linii = wp:inline;
    // inaczej wp:anchor względem kolumny (poziomo) i akapitu (pionowo), odstęp z boków 0,32 cm;
    // przyległe = wrapSquare, góra i dół = wrapTopAndBottom, za / przed tekstem = wrapNone + behindDoc
    const mode = edit.wrap;
    if (!["inline", "square", "topBottom", "behind", "front"].includes(mode)) return { xml, count: 0 };
    const out = composeWrapDrawing(doc, p, box, mode);
    if (!out) return { xml, count: 0 };
  } else if (edit.action === "alt") {
    const ADEC_URI = "{C183D7F6-B498-43B3-948B-1728B52AA6E4}";
    const ADEC_NS = "http://schemas.microsoft.com/office/drawing/2017/decorative";
    const descr = edit.decorative ? "" : String(edit.descr || "");
    Array.from(box.getElementsByTagNameNS(COMPOSE_NS.wp, "docPr")).forEach((d) => {
      d.setAttribute("descr", descr);
      if (edit.decorative !== undefined) {
        let extLst = Array.from(d.childNodes).find((n) => n.nodeType === 1 && n.localName === "extLst");
        const existing = extLst ? Array.from(extLst.childNodes).find((n) => n.nodeType === 1 && n.localName === "ext" && n.getAttribute("uri") === ADEC_URI) : null;
        if (edit.decorative) {
          if (!extLst) { extLst = doc.createElementNS(COMPOSE_NS.a, "a:extLst"); d.appendChild(extLst); }
          if (existing) extLst.removeChild(existing);
          const ext = doc.createElementNS(COMPOSE_NS.a, "a:ext");
          ext.setAttribute("uri", ADEC_URI);
          const dec = doc.createElementNS(ADEC_NS, "adec:decorative");
          dec.setAttributeNS("http://www.w3.org/2000/xmlns/", "xmlns:adec", ADEC_NS);
          dec.setAttribute("val", "1");
          ext.appendChild(dec);
          extLst.appendChild(ext);
        } else if (existing) {
          extLst.removeChild(existing);
          if (!extLst.firstElementChild) d.removeChild(extLst);
        }
      }
    });
    Array.from(box.getElementsByTagNameNS(COMPOSE_NS.pic, "cNvPr")).forEach((d) => d.setAttribute("descr", descr));
  } else if (edit.action === "move") {
    if (box.localName !== "anchor") return { xml, count: 0 };
    const xPt = Number(edit.xPt), yPt = Number(edit.yPt);
    if (!Number.isFinite(xPt) || !Number.isFinite(yPt)) return { xml, count: 0 };
    composeSetAnchorPagePos(doc, box, xPt, yPt);
    if (edit.toIndex != null && edit.toIndex !== edit.index && paragraphs[edit.toIndex]) {
      let run = drawing.parentNode;
      while (run && run.localName !== "r") run = run.parentNode;
      if (run) {
        const bmStart = typeof composeBookmarkBefore === "function" ? composeBookmarkBefore(run) : null;
        const bmId = bmStart?.getAttributeNS(W_NS, "id");
        const bmEnd = bmId && run.nextSibling?.nodeType === 1 && run.nextSibling.localName === "bookmarkEnd"
          && run.nextSibling.getAttributeNS(W_NS, "id") === bmId ? run.nextSibling : null;
        if (bmStart) paragraphs[edit.toIndex].appendChild(bmStart);
        paragraphs[edit.toIndex].appendChild(run);
        if (bmEnd) paragraphs[edit.toIndex].appendChild(bmEnd);
      }
    }
  } else if (edit.action === "delete") {
    let run = drawing.parentNode;
    while (run && run.localName !== "r") run = run.parentNode;
    if (!run) return { xml, count: 0 };
    run.parentNode.removeChild(run);
    // akapit był tylko obrazem — znika, jeśli coś zostaje w tym miejscu
    const parent = p.parentNode;
    const siblingsP = Array.from(parent.childNodes).filter((n) => n.localName === "p");
    if (!getParagraphText(p).trim() && !p.getElementsByTagNameNS(W_NS, "drawing").length && siblingsP.length > 1 && !composeDirectChild(composeDirectChild(p, "pPr") || p, "sectPr")) parent.removeChild(p);
  } else {
    return { xml, count: 0 };
  }
  return { xml: composeSerialize(doc), count: 1 };
}

// ── op "runStyle": kolor czcionki / wyróżnienie fragmentu akapitu ────────────
// { index, start, end, color?: "#RRGGBB" | "auto", highlight?: nazwa Worda | "#RRGGBB" | "" }
// Przez model akapitu (te same zasady co pisanie): linki i pola-wyspy zostają nietknięte.
// edit.ranges = [{ index, start, end }] — zaznaczenie przez kilka akapitów (jak w Wordzie);
// stara postać { index, start, end } = jeden akapit
const COMPOSE_FONT_KEYS = ["fontFamily", "fontSize", "bold", "italic", "underline", "uStyle", "strike", "vertAlign", "caps", "smallCaps", "spacing", "position", "color"];
const PARA_RPR_KEY_TAGS = {
  fontFamily: ["rFonts"], fontSize: ["sz", "szCs"], bold: ["b", "bCs"], italic: ["i", "iCs"],
  underline: ["u"], uStyle: ["u"], strike: ["strike"], vertAlign: ["vertAlign"],
  caps: ["caps"], smallCaps: ["smallCaps"], spacing: ["spacing"], position: ["position"],
  color: ["color"], highlight: ["highlight", "shd"],
};
function applyRunStyleToParaRPr(p, edit) {
  const doc = p.ownerDocument;
  const pPr = composeEnsurePPr(p);
  const cur = typeof xmlRunStyle === "function" ? xmlRunStyle(pPr) : {};
  /** @type {Record<string, any>} */
  const next = { ...cur };
  const touched = new Set();
  if (edit.color !== undefined) {
    touched.add("color");
    if (!edit.color || edit.color === "auto") delete next.color;
    else next.color = edit.color;
  }
  if (edit.highlight !== undefined) {
    touched.add("highlight");
    if (!edit.highlight || edit.highlight === "none") delete next.highlight;
    else next.highlight = edit.highlight;
  }
  Object.entries(edit.font || {}).forEach(([k, v]) => {
    if (!COMPOSE_FONT_KEYS.includes(k)) return;
    touched.add(k);
    if (v == null || v === "") delete next[k];
    else next[k] = v;
  });
  if (next.underline === false || !next.underline) {
    delete next.uStyle;
    if (touched.has("underline")) touched.add("uStyle");
  }
  if (next.vertAlign) {
    delete next.position;
    if (touched.has("vertAlign")) touched.add("position");
  }
  if (!touched.size) return false;
  let rPr = composeDirectChild(pPr, "rPr");
  if (!rPr) rPr = composeEl(doc, "rPr");
  const fresh = createRunElement(doc, { ...next, text: "" });
  const freshPr = composeDirectChild(fresh, "rPr");
  const tags = new Set();
  touched.forEach((k) => (PARA_RPR_KEY_TAGS[k] || []).forEach((tg) => tags.add(tg)));
  tags.forEach((tg) => {
    Array.from(rPr.childNodes).filter((c) => c.nodeType === 1 && c.localName === tg).forEach((c) => rPr.removeChild(c));
    if (freshPr) Array.from(freshPr.childNodes).filter((c) => c.nodeType === 1 && c.localName === tg).forEach((c) => rPr.appendChild(c.cloneNode(true)));
  });
  const paraOrder = ["ins", "del", "moveFrom", "moveTo", ...RPR_ORDER, "rPrChange"];
  const rankOf = (n) => {
    const idx = paraOrder.indexOf(n.localName);
    return idx >= 0 ? idx : paraOrder.length - 1;
  };
  Array.from(rPr.childNodes).sort((x, y) => rankOf(x) - rankOf(y)).forEach((c) => rPr.appendChild(c));
  if (rPr.firstElementChild) composeSetPPrChild(pPr, "rPr", rPr);
  else {
    composeSetPPrChild(pPr, "rPr", null);
    if (!pPr.firstChild) p.removeChild(pPr);
  }
  return true;
}
function applyRunStyleInXml(xml, edit) {
  const doc = composeParse(xml);
  const paragraphs = collectParagraphElements(doc.documentElement, "all");
  const ranges = Array.isArray(edit.ranges) ? edit.ranges : (edit.index != null ? [{ index: edit.index, start: edit.start, end: edit.end }] : []);
  const emptyIndices = Array.isArray(edit.emptyIndices) ? edit.emptyIndices : [];
  let count = 0;
  ranges.forEach((rg) => {
    const p = paragraphs[rg.index];
    if (!p) return;
    const runs = extractRunsFromParagraphXml(p);
    const total = previewRunsToPlainText(runs).length;
    const start = Math.max(0, Math.min(total, rg.start | 0));
    const end = Math.max(start, Math.min(total, rg.end | 0));
    if (end <= start) return;
    const { before, mid, after } = composeSliceRuns(runs, start, end);
    const styled = mid.map((r) => {
      if (r.break || r.island) return r;
      const out = { ...r };
      if (edit.color !== undefined) { if (!edit.color || edit.color === "auto") delete out.color; else out.color = edit.color; }
      if (edit.highlight !== undefined) { if (!edit.highlight || edit.highlight === "none") delete out.highlight; else out.highlight = edit.highlight; }
      // okno „Czcionka…”: tylko cechy zmienione w oknie; null = zdejmij (wraca do stylu akapitu)
      Object.entries(edit.font || {}).forEach(([k, v]) => {
        if (!COMPOSE_FONT_KEYS.includes(k)) return;
        if (v == null || v === "") delete out[k]; else out[k] = v;
      });
      if (out.underline === false || !out.underline) delete out.uStyle;
      if (out.vertAlign) delete out.position; // indeks górny / dolny wyklucza podniesienie
      return out;
    });
    applyRunsToParagraphXml(p, [...before, ...styled, ...after]);
    // cały akapit/komórka zaznaczone — zapisz format także na znaku akapitu (<w:pPr><w:rPr>),
    // jak w Wordzie (po skasowaniu tekstu kolor/czcionka zostaje dla dalszego pisania)
    if (start === 0 && end === total) applyRunStyleToParaRPr(p, edit);
    count++;
  });
  emptyIndices.forEach((idx) => {
    const p = paragraphs[idx];
    if (!p) return;
    if (applyRunStyleToParaRPr(p, edit)) count++;
  });
  return count ? { xml: composeSerialize(doc), count } : { xml, count: 0 };
}

// ── komentarze: dodaj / odpowiedz / rozwiąż ──────────────────────────────────
// comments.xml (treść) + znaczniki w treści (commentRangeStart / End + fragment z
// commentReference) + commentsExtended.xml (Word 2013+: odpowiedzi i „rozwiązany”, po w14:paraId).
const COMPOSE_W15 = "http://schemas.microsoft.com/office/word/2012/wordml";

function composeParaId(existing) {
  let id;
  do { id = Math.floor(Math.random() * 0x7fffffff).toString(16).toUpperCase().padStart(8, "0"); } while (existing?.has(id));
  existing?.add(id);
  return id;
}

async function composeCommentsParts(zip) {
  const cXml = await composeEnsurePart(zip, "word/comments.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:comments xmlns:w="${W_NS}" xmlns:w14="${COMPOSE_W14}"/>`,
    "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml",
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments");
  return composeParse(cXml);
}

async function composeCommentsExDoc(zip) {
  const xml = await composeEnsurePart(zip, "word/commentsExtended.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w15:commentsEx xmlns:w15="${COMPOSE_W15}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="w15"/>`,
    "application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtended+xml",
    "http://schemas.microsoft.com/office/2011/relationships/commentsExtended");
  return composeParse(xml);
}

// Treść komentarza: rich = akapity → fragmenty { text, b, i, u, s, color, hl } (jak revCommentRich),
// inaczej zwykły tekst (wiersze = akapity). Formatowanie jak w Wordzie: pogrubienie, kursywa,
// przekreślenie, kolor, wyróżnienie, podkreślenie — w:rPr w kolejności schematu.
function composeCommentRichOf(rich, text) {
  if (Array.isArray(rich) && rich.length) return rich.map((p) => (Array.isArray(p) ? p : []));
  return String(text || "").replace(/\r\n?/g, "\n").split("\n").map((line) => (line ? [{ text: line }] : []));
}
function composeCommentRun(cDoc, run) {
  const r = cDoc.createElementNS(W_NS, "w:r");
  const props = [];
  if (run.b) props.push(["b"]);
  if (run.i) props.push(["i"]);
  if (run.s) props.push(["strike"]);
  if (/^[0-9A-F]{6}$/i.test(run.color || "")) props.push(["color", String(run.color).toUpperCase()]);
  if (run.hl && /^[A-Za-z]+$/.test(run.hl)) props.push(["highlight", run.hl]);
  if (run.u) props.push(["u", "single"]);
  if (props.length) {
    const rPr = cDoc.createElementNS(W_NS, "w:rPr");
    props.forEach(([name, val]) => {
      const el = cDoc.createElementNS(W_NS, `w:${name}`);
      if (val) el.setAttributeNS(W_NS, "w:val", val);
      rPr.appendChild(el);
    });
    r.appendChild(rPr);
  }
  String(run.text || "").split("\t").forEach((part, k) => {
    if (k) r.appendChild(cDoc.createElementNS(W_NS, "w:tab"));
    if (!part) return;
    const t = cDoc.createElementNS(W_NS, "w:t");
    t.setAttributeNS("http://www.w3.org/XML/1998/namespace", "xml:space", "preserve");
    t.textContent = sanitizeXmlText(part);
    r.appendChild(t);
  });
  return r;
}
// Akapity komentarza; pierwszy z fragmentem-znacznikiem (annotationRef — „dymek” w Wordzie),
// ostatni z paraId (commentsExtended: odpowiedzi i „rozwiązany” wiążą się po nim).
// opts.pPr / opts.refRun — kopiowane z edytowanego komentarza (styl akapitu, styl znacznika).
function composeCommentParas(cDoc, paras, lastParaId, opts = {}) {
  return paras.map((runs, i) => {
    const p = cDoc.createElementNS(W_NS, "w:p");
    if (i === paras.length - 1) { p.setAttributeNS(COMPOSE_W14, "w14:paraId", lastParaId); p.setAttributeNS(COMPOSE_W14, "w14:textId", opts.textId || "77777777"); }
    if (opts.pPr) p.appendChild(opts.pPr.cloneNode(true));
    if (i === 0) {
      if (opts.refRun) p.appendChild(opts.refRun.cloneNode(true));
      else {
        const r = cDoc.createElementNS(W_NS, "w:r");
        r.appendChild(cDoc.createElementNS(W_NS, "w:annotationRef"));
        p.appendChild(r);
      }
    }
    runs.forEach((run) => { if (run?.text) p.appendChild(composeCommentRun(cDoc, run)); });
    return p;
  });
}

function composeCommentEl(cDoc, { id, author, initials, text, rich, paraIds }) {
  const c = cDoc.createElementNS(W_NS, "w:comment");
  c.setAttributeNS(W_NS, "w:id", String(id));
  c.setAttributeNS(W_NS, "w:author", author || "Autor");
  c.setAttributeNS(W_NS, "w:date", new Date().toISOString().replace(/\.\d+Z$/, "Z"));
  if (initials) c.setAttributeNS(W_NS, "w:initials", initials);
  const lastParaId = composeParaId(paraIds);
  composeCommentParas(cDoc, composeCommentRichOf(rich, text), lastParaId).forEach((p) => c.appendChild(p));
  cDoc.documentElement.appendChild(c);
  return lastParaId;
}

const composeRichText = (paras) => paras.map((runs) => runs.map((r) => r?.text || "").join("")).join("\n");

// op "commentEdit": { id, rich | text } — nowa treść komentarza (albo odpowiedzi). Autor, data,
// znaczniki w treści i powiązania (paraId ostatniego akapitu) zostają. Komentarza z czymś, czego
// model nie zapisze (link, pole, wzmianka, inny krój…), nie ruszamy — revCommentRich.editable.
async function applyCommentEditInZip(zip, xml, edit) {
  if (!zip.file("word/comments.xml")) return { xml, count: 0 };
  const paras = composeCommentRichOf(edit.rich, edit.text);
  if (!composeRichText(paras).trim()) return { xml, count: 0 };
  const cDoc = await composeCommentsParts(zip);
  const info = composeCommentInfo(cDoc);
  const c = info.comments.find((x) => x.getAttributeNS(W_NS, "id") === String(edit.id));
  if (!c || (typeof revCommentRich === "function" && !revCommentRich(c).editable)) return { xml, count: 0 };
  const old = Array.from(c.getElementsByTagNameNS(W_NS, "p"));
  const last = old[old.length - 1];
  const lastParaId = (last && last.getAttributeNS(COMPOSE_W14, "paraId")) || composeParaId(info.paraIds);
  const textId = last?.getAttributeNS(COMPOSE_W14, "textId") || undefined;
  const pPr = old[0] ? Array.from(old[0].childNodes).find((n) => n.nodeType === 1 && n.localName === "pPr") : null;
  const refRun = c.getElementsByTagNameNS(W_NS, "annotationRef")[0]?.parentNode || null;
  const fresh = composeCommentParas(cDoc, paras, lastParaId, { pPr, refRun: refRun?.localName === "r" ? refRun : null, textId });
  old.forEach((p) => p.parentNode.removeChild(p));
  fresh.forEach((p) => c.appendChild(p));
  zip.file("word/comments.xml", composeSerialize(cDoc));
  return { xml, count: 1 };
}

function composeCommentInfo(cDoc) {
  const comments = Array.from(cDoc.getElementsByTagNameNS(W_NS, "comment"));
  const ids = comments.map((c) => parseInt(c.getAttributeNS(W_NS, "id"), 10)).filter(Number.isFinite);
  const paraIds = new Set(Array.from(cDoc.getElementsByTagNameNS(W_NS, "p")).map((p) => (p.getAttributeNS(COMPOSE_W14, "paraId") || "").toUpperCase()).filter(Boolean));
  return { comments, nextId: (ids.length ? Math.max(...ids) : -1) + 1, paraIds };
}

// paraId ostatniego akapitu komentarza (dopisany, gdy go brak — potrzebny do odpowiedzi i „rozwiązany”)
function composeCommentParaId(cDoc, comment, paraIds) {
  const ps = Array.from(comment.getElementsByTagNameNS(W_NS, "p"));
  const last = ps[ps.length - 1];
  if (!last) return "";
  let pid = last.getAttributeNS(COMPOSE_W14, "paraId");
  if (!pid) { pid = composeParaId(paraIds); last.setAttributeNS(COMPOSE_W14, "w14:paraId", pid); }
  return pid.toUpperCase();
}

function composeCommentEx(exDoc, paraId) {
  let ex = Array.from(exDoc.getElementsByTagNameNS(COMPOSE_W15, "commentEx")).find((e) => (e.getAttributeNS(COMPOSE_W15, "paraId") || "").toUpperCase() === paraId);
  if (!ex) {
    ex = exDoc.createElementNS(COMPOSE_W15, "w15:commentEx");
    ex.setAttributeNS(COMPOSE_W15, "w15:paraId", paraId);
    ex.setAttributeNS(COMPOSE_W15, "w15:done", "0");
    exDoc.documentElement.appendChild(ex);
  }
  return ex;
}

// ── kopia komentarza (Kopiuj/Wklej fragmentu z komentarzem, jak w Wordzie) ───────────────────
// Ten sam numer komentarza dwa razy w treści to błąd pliku — Word: „zawartość, której nie można
// odczytać” (zgłoszenie 2026-10-12). Kopia dostaje nowy numer i własny wpis w comments.xml
// (nowe w14:paraId), w commentsExtended (stan „rozwiązany”) i w commentsIds, gdy jest.
const COMPOSE_W16CID = "http://schemas.microsoft.com/office/word/2016/wordml/cid";
async function composeCloneComments(zip, pairs) {
  if (!pairs.length || !zip.file("word/comments.xml")) return 0;
  const cDoc = await composeCommentsParts(zip);
  const info = composeCommentInfo(cDoc);
  const exDoc = zip.file("word/commentsExtended.xml") ? await composeCommentsExDoc(zip) : null;
  const idsXml = await zip.file("word/commentsIds.xml")?.async("string");
  const idsDoc = idsXml ? composeParse(idsXml) : null;
  let done = 0;
  for (const { from, to } of pairs) {
    const src = info.comments.find((c) => c.getAttributeNS(W_NS, "id") === String(from));
    if (!src || info.comments.some((c) => c.getAttributeNS(W_NS, "id") === String(to))) continue;
    const copy = src.cloneNode(true);
    copy.setAttributeNS(W_NS, "w:id", String(to));
    const ps = Array.from(copy.getElementsByTagNameNS(W_NS, "p"));
    const lastOld = ps.length ? (ps[ps.length - 1].getAttributeNS(COMPOSE_W14, "paraId") || "").toUpperCase() : "";
    let lastNew = "";
    ps.forEach((p) => {
      if (p.hasAttributeNS(COMPOSE_W14, "paraId")) { lastNew = composeParaId(info.paraIds); p.setAttributeNS(COMPOSE_W14, "w14:paraId", lastNew); }
      if (p.hasAttributeNS(COMPOSE_W14, "textId")) p.setAttributeNS(COMPOSE_W14, "w14:textId", "77777777");
    });
    src.parentNode.insertBefore(copy, src.nextSibling);
    info.comments.push(copy);
    if (exDoc && lastOld && lastNew) {
      const ex = Array.from(exDoc.getElementsByTagNameNS(COMPOSE_W15, "commentEx")).find((e) => (e.getAttributeNS(COMPOSE_W15, "paraId") || "").toUpperCase() === lastOld);
      if (ex) {
        const exCopy = ex.cloneNode(false);
        /** @type {Element} */ (exCopy).setAttributeNS(COMPOSE_W15, "w15:paraId", lastNew);
        ex.after(exCopy);
      }
    }
    if (idsDoc && lastNew) {
      const el = idsDoc.createElementNS(COMPOSE_W16CID, "w16cid:commentId");
      el.setAttributeNS(COMPOSE_W16CID, "w16cid:paraId", lastNew);
      el.setAttributeNS(COMPOSE_W16CID, "w16cid:durableId", composeParaId(new Set()));
      idsDoc.documentElement.appendChild(el);
    }
    done++;
  }
  if (!done) return 0;
  zip.file("word/comments.xml", composeSerialize(cDoc));
  if (exDoc) zip.file("word/commentsExtended.xml", composeSerialize(exDoc));
  if (idsDoc) zip.file("word/commentsIds.xml", composeSerialize(idsDoc));
  return done;
}

// op "commentClone": { pairs: [{ from, to }] } — znaczniki kopii (nowy numer) są już w treści
async function applyCommentCloneInZip(zip, xml, edit) {
  return { xml, count: await composeCloneComments(zip, edit.pairs || []) };
}

// Bezpiecznik przy każdej przebudowie pliku: komentarz, którego znaczniki występują w treści
// więcej niż raz (kopia z innej drogi, plik z zewnątrz), dostaje dla kolejnych wystąpień nowe
// numery i kopie wpisu — plik zawsze otworzy się w Wordzie bez naprawiania.
async function dedupeCommentIdsInZip(zip, xml) {
  const refs = [...String(xml).matchAll(/<w:commentReference\b[^>]*\bw:id="(-?\d+)"/g)].map((m) => m[1]);
  if (refs.length === new Set(refs).size || !zip.file("word/comments.xml")) return xml;
  const doc = composeParse(xml);
  const cDoc = await composeCommentsParts(zip);
  let next = composeCommentInfo(cDoc).nextId;
  const seen = new Map(); // id → { start, end, ref } — ile wystąpień każdego znacznika
  const remap = new Map(); // `${id}#${k}` → nowy numer
  const pairs = [];
  const tagKind = { commentRangeStart: "start", commentRangeEnd: "end", commentReference: "ref" };
  const marks = Array.from(doc.getElementsByTagNameNS(W_NS, "*")).filter((el) => tagKind[el.localName]);
  marks.forEach((el) => {
    const id = el.getAttributeNS(W_NS, "id");
    const kind = tagKind[el.localName];
    const cnt = seen.get(id) || { start: 0, end: 0, ref: 0 };
    const k = cnt[kind]++;
    seen.set(id, cnt);
    if (!k) return;
    const key = `${id}#${k}`;
    if (!remap.has(key)) { remap.set(key, String(next)); pairs.push({ from: id, to: String(next) }); next++; }
    el.setAttributeNS(W_NS, "w:id", remap.get(key));
  });
  if (!pairs.length) return xml;
  await composeCloneComments(zip, pairs);
  return composeSerialize(doc);
}

// op "commentAdd": { index, start, end, text | rich, author, initials }
async function applyCommentAddInZip(zip, xml, edit) {
  const doc = composeParse(xml);
  const p = collectParagraphElements(doc.documentElement, "all")[edit.index];
  if (!p || !composeRichText(composeCommentRichOf(edit.rich, edit.text)).trim()) return { xml, count: 0 };
  const cDoc = await composeCommentsParts(zip);
  const info = composeCommentInfo(cDoc);
  const id = info.nextId;
  const paraId = composeCommentEl(cDoc, { id, author: edit.author, initials: edit.initials, text: edit.text, rich: edit.rich, paraIds: info.paraIds });
  const runs = extractRunsFromParagraphXml(p);
  const total = previewRunsToPlainText(runs).length;
  const start = Math.max(0, Math.min(total, edit.start | 0));
  const end = Math.max(start, Math.min(total, edit.end | 0));
  const { before, mid, after } = composeSliceRuns(runs, start, end);
  const isl = (x) => ({ island: x, text: "" });
  applyRunsToParagraphXml(p, [
    ...before,
    isl(`<w:commentRangeStart xmlns:w="${W_NS}" w:id="${id}"/>`),
    ...mid,
    isl(`<w:commentRangeEnd xmlns:w="${W_NS}" w:id="${id}"/>`),
    isl(`<w:r xmlns:w="${W_NS}"><w:commentReference w:id="${id}"/></w:r>`),
    ...after,
  ]);
  zip.file("word/comments.xml", composeSerialize(cDoc));
  const exDoc = await composeCommentsExDoc(zip);
  composeCommentEx(exDoc, paraId);
  zip.file("word/commentsExtended.xml", composeSerialize(exDoc));
  return { xml: composeSerialize(doc), count: 1 };
}

// op "commentReply": { id (komentarz nadrzędny), text, author, initials }
// op "commentDone":  { id, done: true|false }
async function applyCommentThreadInZip(zip, xml, edit) {
  if (!zip.file("word/comments.xml")) return { xml, count: 0 };
  const cDoc = await composeCommentsParts(zip);
  const info = composeCommentInfo(cDoc);
  const parent = info.comments.find((c) => c.getAttributeNS(W_NS, "id") === String(edit.id));
  if (!parent) return { xml, count: 0 };
  const parentPid = composeCommentParaId(cDoc, parent, info.paraIds);
  const exDoc = await composeCommentsExDoc(zip);
  const parentEx = composeCommentEx(exDoc, parentPid);
  if (edit.op === "commentDone") {
    parentEx.setAttributeNS(COMPOSE_W15, "w15:done", edit.done ? "1" : "0");
    zip.file("word/comments.xml", composeSerialize(cDoc));
    zip.file("word/commentsExtended.xml", composeSerialize(exDoc));
    return { xml, count: 1 };
  }
  if (!composeRichText(composeCommentRichOf(edit.rich, edit.text)).trim()) return { xml, count: 0 };
  const id = info.nextId;
  const pid = composeCommentEl(cDoc, { id, author: edit.author, initials: edit.initials, text: edit.text, rich: edit.rich, paraIds: info.paraIds });
  const ex = composeCommentEx(exDoc, pid);
  ex.setAttributeNS(COMPOSE_W15, "w15:paraIdParent", parentPid);
  // znaczniki odpowiedzi tuż przy znacznikach komentarza nadrzędnego (tak robi Word)
  const doc = composeParse(xml);
  const pid0 = String(edit.id);
  const find = (tag) => Array.from(doc.getElementsByTagNameNS(W_NS, tag)).find((m) => m.getAttributeNS(W_NS, "id") === pid0);
  const s = find("commentRangeStart");
  const e = find("commentRangeEnd");
  const ref = find("commentReference");
  if (s) s.after(composeEl(doc, "commentRangeStart", { id }));
  if (e) e.after(composeEl(doc, "commentRangeEnd", { id }));
  const refRun = ref?.parentElement;
  if (refRun?.localName === "r") {
    const r = composeEl(doc, "r");
    r.appendChild(composeEl(doc, "commentReference", { id }));
    refRun.after(r);
  }
  zip.file("word/comments.xml", composeSerialize(cDoc));
  zip.file("word/commentsExtended.xml", composeSerialize(exDoc));
  return { xml: composeSerialize(doc), count: 1 };
}

// ── nagłówek i stopka (z numerem strony) ─────────────────────────────────────
// Prosty model, jak „Wstaw → Nagłówek/Stopka/Numer strony” w Wordzie: tekst nagłówka, tekst
// stopki, numer strony (format + wyrównanie, w stopce), „inna pierwsza strona” (bez nagłówka i
// stopki). Dotyczy wszystkich sekcji dokumentu. Numer = pole PAGE (i NUMPAGES dla „z N”) —
// Word liczy je sam; w podglądzie podstawia je fixPreviewPageNumbers (compose-ui.js).
const COMPOSE_REL_HEADER = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/header";
const COMPOSE_REL_FOOTER = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer";
const COMPOSE_PN_FORMATS = ["n", "page", "pageOf", "dash"];
// Rodzaj cyfr i początek numeracji (Word: Numer strony → Formatuj numery stron): w:pgNumType
const COMPOSE_PN_NUMFMTS = ["decimal", "lowerRoman", "upperRoman", "lowerLetter", "upperLetter"];
const COMPOSE_SECT_AFTER_PGNUM = ["cols", "formProt", "vAlign", "noEndnote", "titlePg", "textDirection", "bidi", "rtlGutter", "docGrid", "printerSettings", "sectPrChange"];
function composePageNumbering(sect) {
  const el = sect && composeDirectChild(sect, "pgNumType");
  const fmt = composeWAttr(el, "fmt");
  const start = composeWInt(el, "start");
  return { numFmt: COMPOSE_PN_NUMFMTS.includes(fmt) ? fmt : "decimal", start: start != null && start >= 0 ? start : null };
}
function composeSetPageNumbering(sect, numFmt, start) {
  let el = composeDirectChild(sect, "pgNumType");
  if (!el) {
    el = composeEl(sect.ownerDocument, "pgNumType");
    const after = COMPOSE_SECT_AFTER_PGNUM.map((n) => composeDirectChild(sect, n)).find(Boolean);
    sect.insertBefore(el, after || null);
  }
  const set = (k, v) => { if (v == null) { el.removeAttributeNS(W_NS, k); el.removeAttribute(`w:${k}`); } else el.setAttributeNS(W_NS, `w:${k}`, String(v)); };
  set("fmt", numFmt && numFmt !== "decimal" ? numFmt : null);
  set("start", start != null && start >= 0 ? start : null);
  if (!el.attributes.length) sect.removeChild(el);
}

function composeSectPrs(doc) {
  return Array.from(doc.getElementsByTagNameNS(W_NS, "sectPr")).filter((s) => s.parentNode?.localName === "body" || s.parentNode?.localName === "pPr");
}

function composeHfRef(sect, kind, type) {
  return Array.from(sect.childNodes).find((n) => n.localName === `${kind}Reference` && (n.getAttributeNS(W_NS, "type") || "default") === type) || null;
}

function composeFieldRuns(instr, cached, rStyle) {
  const rpr = rStyle ? `<w:rPr><w:rStyle w:val="${rStyle}"/></w:rPr>` : "";
  return `<w:r>${rpr}<w:fldChar w:fldCharType="begin"/></w:r><w:r>${rpr}<w:instrText xml:space="preserve"> ${instr} </w:instrText></w:r><w:r>${rpr}<w:fldChar w:fldCharType="separate"/></w:r><w:r>${rpr}<w:t>${cached}</w:t></w:r><w:r>${rpr}<w:fldChar w:fldCharType="end"/></w:r>`;
}

function composeHfParagraph(inner, align) {
  const jc = COMPOSE_ALIGNS.includes(align) && align !== "left" ? `<w:pPr><w:jc w:val="${align}"/></w:pPr>` : "";
  return `<w:p>${jc}${inner}</w:p>`;
}

function composeTextRun(text) {
  return text ? `<w:r><w:t xml:space="preserve">${composeXmlText(sanitizeXmlText(text))}</w:t></w:r>` : "";
}

function composePageNumberXml(fmt, lang, styleId, total) {
  const pl = lang !== "en";
  const page = composeFieldRuns("PAGE", "1", styleId);
  const pages = composeFieldRuns("NUMPAGES", String(total || 1), styleId);
  if (fmt === "page") return composeTextRun(pl ? "Strona " : "Page ") + page;
  if (fmt === "pageOf") return composeTextRun(pl ? "Strona " : "Page ") + page + composeTextRun(pl ? " z " : " of ") + pages;
  if (fmt === "dash") return composeTextRun("– ") + page + composeTextRun(" –");
  return page;
}

// Sekcja akapitu `index` jako numer w composeSectPrs (bez tworzenia brakującego w:sectPr —
// odczyt działa na DOM-ie z pamięci podręcznej); brak indeksu = ostatnia sekcja.
function composeSectionIndexAt(doc, sects, index) {
  if (index == null || index < 0) return sects.length - 1;
  const paragraphs = collectParagraphElements(doc.documentElement, "all");
  for (let i = index | 0; i < paragraphs.length; i++) {
    const pPr = composeDirectChild(paragraphs[i], "pPr");
    const s = pPr && composeDirectChild(pPr, "sectPr");
    if (s) return Math.max(0, sects.indexOf(s));
  }
  return sects.length - 1;
}
const composeRid = (ref) => ref && (ref.getAttributeNS(R_NS, "id") || ref.getAttribute("r:id"));
// Odwołanie widoczne w sekcji i: własne albo dziedziczone z wcześniejszej („Połącz z poprzednim”).
function composeHfRefSeen(sects, i, kind, type) {
  for (let k = i; k >= 0; k--) {
    const ref = composeHfRef(sects[k], kind, type);
    if (ref) return { ref, owner: k };
  }
  return null;
}
// Sekcja „połączona z poprzednią”: bez własnych nagłówków i stopek (albo — pliki z dawnych wersji
// aplikacji — z tymi samymi częściami co poprzednia).
function composeSectionLinked(sects, i) {
  if (i <= 0) return false;
  return ["header", "footer"].every((kind) => ["default", "even"].every((type) => {
    const own = composeHfRef(sects[i], kind, type);
    return !own || composeRid(own) === composeRid(composeHfRefSeen(sects, i - 1, kind, type)?.ref);
  }));
}

// Treść jednej części nagłówka/stopki do okienka: tekst, wyrównanie, numer strony, „złożona”.
async function composeReadHfPart(zip, rels, ref) {
  const st = { text: "", align: "left", complex: false, mixed: false, number: null, numAlign: "center" };
  const rid = composeRid(ref);
  const path = rid && Array.from(rels.documentElement.getElementsByTagName("Relationship")).find((r) => r.getAttribute("Id") === rid)?.getAttribute("Target");
  const file = path && zip.file(`word/${path.replace(/^\/?word\//, "")}`);
  if (!file) return st;
  return composeHfState(composeParse(await file.async("string")).documentElement);
}

// textP — akapit, którego tekst widać w okienku; numPs — akapity z numerem strony;
// mixed — w wierszu z numerem jest też inny tekst (okienko go nie pokazuje)
function composeHfState(root) {
  /** @type {{ text: string, align: string, complex: boolean, mixed: boolean, number: string | null, numAlign: string, textP: any, numPs: any[] }} */
  const st = { text: "", align: "left", complex: false, mixed: false, number: null, numAlign: "center", textP: null, numPs: [] };
  st.complex = ["tbl", "drawing", "pict", "sdt", "txbxContent"].some((tag) => root.getElementsByTagNameNS(W_NS, tag).length)
    || Array.from(root.childNodes).filter((n) => n.localName === "p").length > 2;
  Array.from(root.childNodes).filter((n) => n.localName === "p").forEach((p) => {
    const instr = Array.from(p.getElementsByTagNameNS(W_NS, "instrText")).map((x) => x.textContent).join(" ")
      + " " + Array.from(p.getElementsByTagNameNS(W_NS, "fldSimple")).map((x) => x.getAttributeNS(W_NS, "instr")).join(" ");
    const jc = composeDirectChild(composeDirectChild(p, "pPr") || p, "jc")?.getAttributeNS(W_NS, "val") || "left";
    const align = jc === "both" || jc === "start" ? "left" : jc === "end" ? "right" : jc;
    if (/\bPAGE\b/.test(instr)) {
      const plain = Array.from(p.childNodes).filter((r) => r.localName === "r" && !r.getElementsByTagNameNS(W_NS, "fldChar").length && !r.getElementsByTagNameNS(W_NS, "instrText").length).map((r) => Array.from(r.getElementsByTagNameNS(W_NS, "t")).map((x) => x.textContent).join("")).join("");
      st.number = /\bNUMPAGES\b/.test(instr) ? "pageOf" : /[–-]/.test(plain) ? "dash" : /\S/.test(plain) ? "page" : "n";
      st.numAlign = align;
      st.numPs.push(p);
      // wynik pola (między separate a end) to nie tekst obok numeru
      let depth = 0;
      const beside = Array.from(p.getElementsByTagNameNS(W_NS, "*")).map((n) => {
        if (n.localName === "fldChar") depth += { begin: 1, end: -1 }[n.getAttributeNS(W_NS, "fldCharType")] || 0;
        return n.localName === "t" && !depth && !n.parentElement?.closest?.("fldSimple") ? n.textContent : "";
      }).join("");
      if (!/^\s*(strona|page)?\s*[–-]?\s*(z|of|\/)?\s*[–-]?\s*$/i.test(beside)) st.mixed = true;
    } else {
      const text = getParagraphText(p).replace(/\n/g, " ");
      if (text.trim() && !st.text) { st.text = text; st.align = align; st.textP = p; }
    }
  });
  return st;
}

// Wartości pól {{...}} po zmianie tekstu w okienku: `was` z polami → `now`, gdy reszta tekstu jest ta sama.
// null = zmieniło się coś poza polami.
function composeFieldValues(was, now) {
  const hits = scanPlaceholdersInText(was);
  if (!hits.length || !now.startsWith(was.slice(0, hits[0].start))) return null;
  let pos = hits[0].start;
  const values = [];
  for (let i = 0; i < hits.length; i++) {
    const next = hits[i + 1];
    const gap = was.slice(hits[i].end, next?.start);
    let end = now.length - gap.length;
    if (next) {
      const from = pos + (now.startsWith(hits[i].token, pos) ? hits[i].token.length : 0);
      end = now.indexOf(gap + next.token, from); // następne pole jeszcze puste — pewna granica
      if (end < 0) end = now.indexOf(gap, from);
    } else if (!now.endsWith(gap)) return null;
    if (end < pos) return null;
    values.push(now.slice(pos, end));
    pos = end + gap.length;
  }
  return values;
}

// Nowy tekst akapitu nagłówka / stopki bez utraty wyglądu: wartość pola bierze format jego pierwszego
// znaku (jak w tekście, field-fill.js), a z reszty zmieniają się tylko różniące się znaki.
function composeSetHfText(p, text) {
  const shown = () => getParagraphText(p).replace(/\n/g, " ");
  const was = shown();
  const now = (was.match(/^\s*/)?.[0] ?? "") + text + (was.match(/\s*$/)?.[0] ?? ""); // okienko oddaje tekst bez spacji na brzegach
  const values = composeFieldValues(was, now);
  if (values) {
    const re = new RegExp(PLACEHOLDER_TOKEN_RE.source, "gu");
    const tokens = scanPlaceholdersInText(was).map((h) => h.token);
    for (let k = values.length - 1; k >= 0; k--) {
      if (values[k] !== tokens[k]) replaceInParagraphXml(p, re, { replace: values[k] }, (i) => i === k);
    }
  }
  if (shown() !== now && !setParagraphTextPreservingRuns(p, now)) setParagraphText(p, text);
}

async function composeEvenOddOn(zip) {
  const xml = zip.file("word/settings.xml") ? await zip.file("word/settings.xml").async("string") : "";
  return /<w:evenAndOddHeaders(?![^>]*w:val="(0|false|off)")/.test(xml);
}

// Stan do okienka dla sekcji akapitu `index`: { header, footer: {…, number, numAlign}, even i first: { header,
// footer }, evenOdd, firstDifferent, sections, section (od 1), linked, numFmt, start }
async function readHeaderFooterState(bytes, index) {
  const blank = () => ({ text: "", align: "left", complex: false, mixed: false });
  const out = { header: blank(), footer: { ...blank(), number: null, numAlign: "center" }, even: { header: blank(), footer: blank() }, first: { header: blank(), footer: blank() }, evenOdd: false, firstDifferent: false, sections: 1, section: 1, linked: false, numFmt: "decimal", start: null };
  if (!bytes || !window.JSZip) return out;
  const zip = await loadDocxZipCached(bytes);
  const doc = await getDocumentXmlDom(bytes);
  if (!doc) return out;
  const sects = composeSectPrs(doc);
  if (!sects.length) return out;
  out.sections = sects.length;
  const si = composeSectionIndexAt(doc, sects, index);
  out.section = si + 1;
  out.linked = composeSectionLinked(sects, si);
  out.firstDifferent = !!composeDirectChild(sects[si], "titlePg");
  out.evenOdd = await composeEvenOddOn(zip);
  Object.assign(out, composePageNumbering(sects[0])); // numeracja zaczyna się w pierwszej sekcji
  const rels = (await composeReadRels(zip)).doc;
  // treść widoczna w sekcji k (własna albo odziedziczona) — do pól formularza
  const readSection = async (k, dst) => {
    for (const type of ["default", "even", "first"]) {
      if (!dst[type] && type !== "default") continue;
      for (const kind of ["header", "footer"]) {
        const st = await composeReadHfPart(zip, rels, composeHfRefSeen(sects, k, kind, type)?.ref);
        Object.assign(type === "default" ? dst[kind] : dst[type][kind], { text: st.text, align: st.align, complex: st.complex, mixed: st.mixed });
        // numer strony (w nagłówku czy stopce) pokazujemy przy stopce stron nieparzystych / wszystkich
        if (type === "default" && st.number) { dst.footer.number = st.number; dst.footer.numAlign = st.numAlign; }
      }
    }
  };
  await readSection(si, out);
  // „Połącz z poprzednią” zaznaczone w formularzu — pola pokazują treść poprzedniej sekcji (jak Word)
  if (si > 0) {
    out.prev = { header: blank(), footer: { ...blank(), number: null, numAlign: "center" }, even: { header: blank(), footer: blank() } };
    await readSection(si - 1, out.prev);
  }
  return out;
}

// w:evenAndOddHeaders w settings.xml — w miejscu wg schematu (przed elementami, które idą po nim)
async function composeSetEvenOdd(zip, on) {
  const path = "word/settings.xml";
  if (!zip.file(path)) return;
  const doc = composeParse(await zip.file(path).async("string"));
  const root = doc.documentElement;
  const old = composeDirectChild(root, "evenAndOddHeaders");
  if (old) root.removeChild(old);
  if (on) {
    const later = RL_SETTINGS_AFTER_TRACK.slice(RL_SETTINGS_AFTER_TRACK.indexOf("evenAndOddHeaders") + 1);
    const at = Array.from(root.childNodes).find((n) => n.nodeType === 1 && later.includes(/** @type {Element} */ (n).localName));
    root.insertBefore(composeEl(doc, "evenAndOddHeaders"), at || null);
  }
  zip.file(path, composeSerialize(doc));
}

// ── numeracja przypisów (w:footnotePr / w:endnotePr w w:sectPr) ──────────────
const COMPOSE_NOTE_FMTS = ["decimal", "lowerRoman", "upperRoman", "lowerLetter", "upperLetter", "chicago"];
const COMPOSE_SECTPR_ORDER = [
  "headerReference", "footerReference", "footnotePr", "endnotePr", "type", "pgSz", "pgMar",
  "paperSrc", "pgBorders", "lnNumType", "pgNumType", "cols", "formProt", "vAlign", "noEndnote",
  "titlePg", "textDirection", "bidi", "rtlGutter", "docGrid", "printerSettings", "sectPrChange",
];

function composeNotesNumbering(doc, index) {
  const sects = composeSectPrs(doc);
  const si = Math.max(0, Math.min(sects.length - 1, composeSectionIndexAt(doc, sects, index)));
  const sect = sects[si];
  const readKind = (kind) => {
    const pr = sect && composeDirectChild(sect, `${kind}Pr`);
    const fmt = composeWAttr(pr && composeDirectChild(pr, "numFmt"), "val") || (kind === "endnote" ? "lowerRoman" : "decimal");
    const start = composeWInt(pr && composeDirectChild(pr, "numStart"), "val") ?? 1;
    const restart = composeWAttr(pr && composeDirectChild(pr, "numRestart"), "val") || "continuous";
    return { fmt, start: start >= 0 ? start : 1, restart };
  };
  return { section: si, sections: sects.length, footnote: readKind("footnote"), endnote: readKind("endnote") };
}

function applyNotesNumberingInXml(xml, edit) {
  const doc = composeParse(xml);
  const sects = composeSectPrs(doc);
  if (!sects.length) return { xml, count: 0 };
  const si = Math.max(0, Math.min(sects.length - 1, composeSectionIndexAt(doc, sects, edit.index ?? 0)));
  const targets = edit.scope === "section" ? [sects[si]] : sects;
  const writeKind = (sect, kind, conf) => {
    if (!conf) return;
    const tag = `${kind}Pr`;
    const old = composeDirectChild(sect, tag);
    const pos = old && composeDirectChild(old, "pos");
    if (old) sect.removeChild(old);
    const fmt = COMPOSE_NOTE_FMTS.includes(conf.fmt) ? conf.fmt : (kind === "endnote" ? "lowerRoman" : "decimal");
    const start = Math.max(1, Math.min(9999, parseInt(conf.start, 10) || 1));
    const restart = (conf.restart === "eachSect" || (conf.restart === "eachPage" && kind === "footnote")) ? conf.restart : "continuous";
    const defFmt = kind === "endnote" ? "lowerRoman" : "decimal";
    if (!pos && fmt === defFmt && start === 1 && restart === "continuous") return;
    const pr = composeEl(doc, tag);
    if (pos) pr.appendChild(pos.cloneNode(true));
    pr.appendChild(composeEl(doc, "numFmt", { val: fmt }));
    if (start !== 1) pr.appendChild(composeEl(doc, "numStart", { val: start }));
    if (restart !== "continuous") pr.appendChild(composeEl(doc, "numRestart", { val: restart }));
    composeOrderedChild(sect, pr, COMPOSE_SECTPR_ORDER);
  };
  targets.forEach((sect) => {
    writeKind(sect, "footnote", edit.footnote);
    writeKind(sect, "endnote", edit.endnote);
  });
  return { xml: composeSerialize(doc), count: 1 };
}

// op "headerFooter": { section (od 0; brak = ostatnia), linked, header: { text, align }, footer: { text, align },
// number: { fmt|null, align, numFmt, start }, evenOdd, even: { header, footer }, firstDifferent,
// first: { header, footer } (brak = treść pierwszej strony bez zmian), lang, total }
// Jak Word: każda sekcja ma własne nagłówki albo dziedziczy je z poprzedniej („Połącz z poprzednim”);
// zmiana w sekcji połączonej trafia do sekcji, z której pochodzi nagłówek. Strony parzyste —
// ustawienie całego dokumentu (settings.xml), osobne części „even”. Inna pierwsza strona — sekcji.
async function applyHeaderFooterInZip(zip, xml, edit) {
  const doc = composeParse(xml);
  const sects = composeSectPrs(doc);
  if (!sects.length) return { xml, count: 0 };
  const relsInfo = await composeReadRels(zip);
  const rels = relsInfo.doc;
  const relEls = () => Array.from(rels.documentElement.getElementsByTagName("Relationship"));
  const ct = zip.file("[Content_Types].xml") ? await zip.file("[Content_Types].xml").async("string") : "";
  let ctXml = ct;
  const numStyle = edit.number?.fmt ? await composeEnsureCharStyle(zip, "page number", "PageNumber", "<w:uiPriority w:val=\"99\"/><w:unhideWhenUsed/>") : null;
  const ns = `xmlns:w="${W_NS}" xmlns:r="${R_NS}"`;
  const newPart = (kind, inner, copy) => {
    let n = 1;
    while (zip.file(`word/${kind}${n}.xml`)) n++;
    const name = `${kind}${n}.xml`;
    zip.file(`word/${name}`, copy?.xml || `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:${kind === "header" ? "hdr" : "ftr"} ${ns}>${inner}</w:${kind === "header" ? "hdr" : "ftr"}>`);
    if (copy?.rels) zip.file(`word/_rels/${name}.rels`, copy.rels);
    if (!ctXml.includes(`PartName="/word/${name}"`)) ctXml = ctXml.replace("</Types>", `<Override PartName="/word/${name}" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${kind}+xml"/></Types>`);
    return composeAddRel(rels, kind === "header" ? COMPOSE_REL_HEADER : COMPOSE_REL_FOOTER, name, false);
  };
  const setRef = (sect, kind, type, rid) => {
    const old = composeHfRef(sect, kind, type);
    if (old) sect.removeChild(old);
    if (!rid) return;
    const ref = composeEl(doc, `${kind}Reference`, { type });
    ref.setAttributeNS(R_NS, "r:id", rid);
    // odwołania nagłówków/stopek są pierwsze w w:sectPr
    let at = sect.firstChild;
    while (at && (at.localName === "headerReference" || at.localName === "footerReference")) at = at.nextSibling;
    sect.insertBefore(ref, at);
  };
  const TYPES = ["default", "even", "first"];
  // 1) dawne wersje aplikacji wpisywały tę samą część do każdej sekcji — to jest „połączona z
  //    poprzednią” (wygląd ten sam), więc zostaje tylko pierwsze odwołanie
  for (let i = sects.length - 1; i > 0; i--) {
    for (const kind of ["header", "footer"]) for (const type of TYPES) {
      const own = composeHfRef(sects[i], kind, type);
      if (own && composeRid(own) === composeRid(composeHfRefSeen(sects, i - 1, kind, type)?.ref)) sects[i].removeChild(own);
    }
  }
  const si = Math.min(sects.length - 1, Math.max(0, edit.section ?? sects.length - 1));
  const unlinked = !edit.linked && composeSectionLinked(sects, si);
  // 2) połączona: bez własnych odwołań, treść idzie do sekcji, z której pochodzi nagłówek
  let target = si;
  if (edit.linked && si > 0) {
    for (const kind of ["header", "footer"]) for (const type of ["default", "even"]) setRef(sects[si], kind, type, null);
    target = composeHfRefSeen(sects, si - 1, "header", "default")?.owner ?? composeHfRefSeen(sects, si - 1, "footer", "default")?.owner ?? 0;
  }
  const usedElsewhere = (rid, k) => sects.some((s, j) => j !== k && Array.from(s.childNodes).some((n) => (n.localName === "headerReference" || n.localName === "footerReference") && composeRid(n) === rid));
  // 3) treść części sekcji `target`. Część, która już jest, zmieniamy w miejscu (tylko to, co zmieniono
  //    w okienku) — reszta zachowuje wygląd. Wspólna z inną sekcją — zmiana idzie do kopii.
  const seenPath = (kind, type, k = target) => {
    const rid = composeRid(composeHfRefSeen(sects, k, kind, type)?.ref);
    const tgt = rid && relEls().find((r) => r.getAttribute("Id") === rid)?.getAttribute("Target");
    const name = tgt && tgt.replace(/^\/?word\//, "");
    return name && zip.file(`word/${name}`) ? { rid, name, path: `word/${name}` } : null;
  };
  const numberIn = async (kind) => {
    const at = seenPath(kind, "default");
    const st = at && composeHfState(composeParse(await zip.file(at.path).async("string")).documentElement);
    return st?.number ? { fmt: st.number, align: st.numAlign } : null;
  };
  // numer strony pokazany w okienku (ze stopki, a gdy tam go nie ma — z nagłówka); nietknięty zostaje, gdzie jest
  const footerNumber = await numberIn("footer");
  const shownNumber = footerNumber || await numberIn("header");
  const wantNumber = edit.number?.fmt ? { fmt: edit.number.fmt, align: edit.number.align || "center" } : null;
  const sameNumber = wantNumber?.fmt === shownNumber?.fmt && wantNumber?.align === shownNumber?.align;
  const addNumber = !!wantNumber && !(sameNumber && !footerNumber);
  const textXml = (conf) => conf?.text ? composeHfParagraph(composeTextRun(conf.text), conf.align) : "";
  const numberXml = () => composeHfParagraph(composePageNumberXml(edit.number.fmt, edit.lang, numStyle, edit.total), edit.number.align || "center");
  const add = (root, inner, before) => Array.from(composeParse(`<x ${ns}>${inner}</x>`).documentElement.childNodes)
    .forEach((n) => root.insertBefore(root.ownerDocument.importNode(n, true), before || null));
  const patchPart = (root, st, kind, conf, keepNumber) => {
    const text = conf?.text || "";
    const drop = (keep) => Array.from(root.childNodes).forEach((n) => { if (!keep.includes(n)) root.removeChild(n); });
    if (!keepNumber) st.numPs.forEach((p) => root.removeChild(p));
    const numPs = keepNumber ? st.numPs : [];
    if (text && st.textP) {
      if (text !== st.text.trim()) composeSetHfText(st.textP, text);
      if (conf.align !== st.align) composeSetPPrChild(composeEnsurePPr(st.textP), "jc", { val: COMPOSE_ALIGNS.includes(conf.align) ? conf.align : "left" });
    } else if (text || st.textP) { // tekst wpisany w puste pole albo wyczyszczony
      drop(numPs);
      add(root, textXml(conf), root.firstChild);
    }
    if (kind === "footer" && wantNumber && !keepNumber) add(root, numberXml());
  };
  const writePart = async (kind, type, conf, k = target) => {
    const sect = sects[k];
    const own = !!composeHfRef(sect, kind, type);
    const at = seenPath(kind, type, k);
    const keepNumber = sameNumber || type === "first"; // numer z okienka nie dotyczy osobnej pierwszej strony
    if (at) {
      const part = composeParse(await zip.file(at.path).async("string"));
      const root = part.documentElement;
      const st = composeHfState(root);
      const same = keepNumber && (conf?.text || "") === st.text.trim() && (!st.textP || conf.align === st.align);
      if (same && (own || !unlinked)) return;
      patchPart(root, st, kind, conf, keepNumber);
      if (!root.firstElementChild) {
        // pusta, ale sekcja wcześniej ma nagłówek: bez odwołania odziedziczyłaby go — pusta część
        if (!(k > 0 && composeHfRefSeen(sects, k - 1, kind, type))) { setRef(sect, kind, type, null); return; }
        add(root, "<w:p/>");
      }
      const xmlOut = composeSerialize(part);
      if (own && !usedElsewhere(at.rid, k)) { zip.file(at.path, xmlOut); return; }
      const relsFile = zip.file(`word/_rels/${at.name}.rels`);
      setRef(sect, kind, type, newPart(kind, "", { xml: xmlOut, rels: relsFile && await relsFile.async("string") }));
      return;
    }
    const inner = textXml(conf) + (kind === "footer" && type !== "first" && addNumber ? numberXml() : "");
    setRef(sect, kind, type, inner ? newPart(kind, inner) : null);
  };
  for (const kind of ["header", "footer"]) await writePart(kind, "default", edit[kind]);
  // 4) strony parzyste: ustawienie dokumentu; wyłączone — bez części „even” (podgląd brał je i tak)
  if (edit.evenOdd !== undefined) {
    await composeSetEvenOdd(zip, !!edit.evenOdd);
    if (edit.evenOdd) for (const kind of ["header", "footer"]) await writePart(kind, "even", edit.even?.[kind]);
    else sects.forEach((s) => ["header", "footer"].forEach((kind) => setRef(s, kind, "even", null)));
  }
  // rodzaj cyfr na wszystkich sekcjach, początek — tylko w pierwszej (dalsze sekcje kontynuują)
  if (edit.number?.fmt && (edit.number.numFmt || edit.number.start !== undefined)) {
    sects.forEach((s, i) => composeSetPageNumbering(s, edit.number.numFmt || "decimal", i === 0 ? edit.number.start : composePageNumbering(s).start));
  }
  // 5) inna pierwsza strona — tej sekcji: titlePg + części „first” (odziedziczona zmienia się tam, skąd pochodzi, jak w Wordzie)
  {
    const s = sects[si];
    const tp = composeDirectChild(s, "titlePg");
    if (edit.firstDifferent) {
      for (const kind of ["header", "footer"]) {
        const owner = unlinked || composeHfRef(s, kind, "first") ? si : composeHfRefSeen(sects, si, kind, "first")?.owner ?? si;
        if (edit.first) await writePart(kind, "first", edit.first[kind], owner);
        if (!composeHfRefSeen(sects, si, kind, "first")) setRef(s, kind, "first", newPart(kind, "<w:p/>"));
      }
      if (!tp) {
        const el = composeEl(doc, "titlePg");
        const after = ["textDirection", "bidi", "rtlGutter", "docGrid", "printerSettings", "sectPrChange"].map((n) => composeDirectChild(s, n)).find(Boolean);
        s.insertBefore(el, after || null);
      }
    } else {
      if (tp) s.removeChild(tp);
      setRef(s, "header", "first", null);
      setRef(s, "footer", "first", null);
    }
  }
  // osierocone części nagłówków/stopek (nikt się do nich nie odwołuje) — precz z paczki
  const used = new Set(Array.from(doc.getElementsByTagNameNS(W_NS, "headerReference")).concat(Array.from(doc.getElementsByTagNameNS(W_NS, "footerReference"))).map(composeRid));
  relEls().forEach((r) => {
    const type = r.getAttribute("Type");
    if ((type !== COMPOSE_REL_HEADER && type !== COMPOSE_REL_FOOTER) || used.has(r.getAttribute("Id"))) return;
    const name = (r.getAttribute("Target") || "").replace(/^\/?word\//, "");
    zip.remove(`word/${name}`);
    ctXml = ctXml.replace(new RegExp(`<Override PartName="/word/${name.replace(/\./g, "\\.")}"[^>]*/>`), "");
    r.remove();
  });
  zip.file(relsInfo.path, composeSerialize(rels));
  if (ctXml) zip.file("[Content_Types].xml", ctXml);
  return { xml: composeSerialize(doc), count: 1 };
}
