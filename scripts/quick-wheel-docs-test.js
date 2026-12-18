// quick-wheel-docs-test.js — koło poleceń w Documents (app/quick-wheel-docs.js) w Node, bez przeglądarki:
// rozpoznawanie miejsca kliknięcia i listy 4 poleceń na miejsce (kotwice, brak dubli, polecenia dostępne w swoim miejscu).
const fs = require("fs");
const path = require("path");
const vm = require("vm");
const assert = require("assert");
// tablice z vm mają inny prototyp: porównujemy przez JSON
const same = (a, b, m) => assert.strictEqual(JSON.stringify(a), JSON.stringify(b), m);

const src = fs.readFileSync(path.join(__dirname, "..", "app", "quick-wheel-docs.js"), "utf8");
const sel = { rangeCount: 0, isCollapsed: true, getRangeAt: () => ({ intersectsNode: () => false }) };
const ctx = {
  innerWidth: 1280, innerHeight: 800,
  document: { elementFromPoint: () => null, getElementById: () => null, addEventListener() {}, createElement: () => ({ style: {}, setAttribute() {} }), body: { append() {} } },
  getSelection: () => sel,
  originalFileBytes: new Uint8Array(1), currentFileType: "docx", readOnlyMode: false, currentLang: "pl",
  dwbUndo: { canUndo: () => true, canRedo: () => true },
};
ctx.window = ctx;
vm.runInNewContext(`${src}\n;this.W = dwbWheelCommands;`, ctx);
const W = ctx.W;

// ── element udający DOM: odpowiada tylko na closest(selektor) ──
const el = (...kinds) => ({ closest: (s) => (kinds.find((k) => W.SEL[k] === s) ? { tagName: "P", kind: s } : null) });
const state = (o = {}) => ({ hasDoc: true, docx: true, reading: false, selectionIn: () => false, multiCell: () => false, isHeading: () => false, ...o });
const of = (e, o) => W.contextOf(e, state(o));

// ── rozpoznawanie ──
assert.strictEqual(of(el("para", "block"), { isHeading: () => false }), "text");
assert.strictEqual(of(el("para", "block"), { isHeading: () => true }), "heading");
assert.strictEqual(of(el("para", "block"), { selectionIn: () => true }), "selection", "zaznaczenie obejmujące akapit pod kursorem");
assert.strictEqual(of(el("para", "block", "cell")), "table", "komórka tabeli");
assert.strictEqual(of(el("para", "block", "cell"), { selectionIn: () => true }), "selection", "zaznaczenie w jednej komórce = zaznaczenie");
assert.strictEqual(of(el("para", "block", "cell"), { selectionIn: () => true, multiCell: () => true }), "table", "zaznaczenie kilku komórek = tabela");
assert.strictEqual(of(el("para", "block", "cell"), { isHeading: () => true }), "table", "nagłówek w komórce: wygrywa tabela");
assert.strictEqual(of(el("image", "para", "block"), { selectionIn: () => true }), "image", "obraz wygrywa z zaznaczeniem");
assert.strictEqual(of(el()), "default", "poza tekstem: pole między stronami");
assert.strictEqual(of(null), "default", "brak elementu (Q, dwa palce)");
assert.strictEqual(of(undefined), "default");
assert.strictEqual(of(el("para", "block"), { hasDoc: false }), "none", "brak dokumentu");
assert.strictEqual(of(el("image"), { hasDoc: false }), "none");
assert.strictEqual(of(el("para", "block"), { docx: false }), "pdf", "PDF nie ma poleceń edycji");
assert.strictEqual(of(el("para", "block"), { reading: true }), "reading");
assert.strictEqual(of(el("para", "block", "cell"), { reading: true }), "reading", "w Czytaniu tabela nie ma poleceń tabeli");
assert.strictEqual(of(el("para", "block"), { reading: true, selectionIn: () => true }), "readSel");
assert.strictEqual(of(el("image", "para", "block"), { reading: true, selectionIn: () => true }), "readImage");
assert.strictEqual(of(el(), { reading: true }), "reading");

// ── listy ──
const ids = W.ALL.map((c) => c.id);
assert.strictEqual(new Set(ids).size, ids.length, "id poleceń są unikalne");
same(W.ANCHORS, ["find", "save"], "kotwice: Szukaj u góry, Zapisz na dole");
const used = new Set(W.ANCHORS);
for (const [key, list] of Object.entries(W.CONTEXTS)) {
  assert.strictEqual(list.length, 4, `${key}: dokładnie 4 polecenia`);
  assert.strictEqual(new Set(list).size, 4, `${key}: bez powtórzeń`);
  for (const id of list) {
    assert.ok(ids.includes(id), `${key}: nieznane polecenie ${id}`);
    assert.ok(!W.ANCHORS.includes(id), `${key}: ${id} dubluje kotwicę`);
    used.add(id);
  }
  same(W.layout(key), list, `${key}: NE, E, W, NW`);
}
for (const k of ["none", "pdf", "default", "text", "selection", "heading", "table", "image", "reading", "readSel", "readImage"]) assert.ok(W.CONTEXTS[k], `jest kontekst ${k}`);
same(W.layout("nie-ma"), W.layout("default"), "nieznany kontekst = domyślny");
// w każdym miejscu, gdzie tryb ma sens, stoi on po lewej (pamięć ręki)
for (const k of ["default", "text", "reading", "readSel", "readImage"]) assert.strictEqual(W.CONTEXTS[k][2], "mode", `${k}: tryb po lewej`);

// ── napisy: PL/EN niepuste, nie za długie na wycinek ──
for (const lang of ["pl", "en"]) {
  ctx.currentLang = lang;
  for (const c of W.ALL) {
    const l = c.label();
    assert.ok(l && l.length <= 19, `${lang} ${c.id}: napis „${l}” (max 19 znaków)`);
  }
}
ctx.currentLang = "pl";
ctx.readOnlyMode = true; assert.strictEqual(W.ALL.find((c) => c.id === "mode").label(), "Edycja");
ctx.readOnlyMode = false; assert.strictEqual(W.ALL.find((c) => c.id === "mode").label(), "Czytanie");

// ── napisy zgodne z menu aplikacji (ribbon, okienka): te same nazwy, nie własne wymysły koła ──
const lab = (id, lang) => { ctx.currentLang = lang; return W.ALL.find((c) => c.id === id).label(); };
for (const [id, pl, en] of [["find", "Znajdź", "Find"], ["bullets", "Punktory", "Bullets"], ["numbering", "Numeracja", "Numbering"], ["highlight", "Wyróżnienie", "Text highlight"], ["mailMerge", "Seria z CSV/XLSX", "Merge from CSV/XLSX"], ["walk", "Przejrzyj po kolei", "Review one by one"], ["compare", "Porównaj wersje", "Compare versions"], ["acceptAll", "Akceptuj wszystkie", "Accept all"], ["rejectAll", "Odrzuć wszystkie", "Reject all"], ["suggest", "Sugerowanie", "Suggesting"]]) {
  assert.strictEqual(lab(id, "pl"), pl, `PL ${id}`);
  assert.strictEqual(lab(id, "en"), en, `EN ${id}`);
}
ctx.currentLang = "pl";
assert.ok(!/śledzeni|track/i.test(W.ALL.find((c) => c.id === "suggest").desc()), "Sugerowanie nie nazywa się Śledzenie zmian");
// polecenie niszczące (Usuń w tabeli) nie stoi na głównym kierunku (prawo, lewo): tylko na skosie
assert.ok(!["tblDelete"].some((id) => [W.CONTEXTS.table[1], W.CONTEXTS.table[2]].includes(id)), "Usuń w tabeli nie na prawo/lewo");
// prawdziwe nagłówki <h1>–<h6> są miejscem tekstu, nie „poza tekstem”
assert.ok(/h1/.test(W.SEL.block) && /h6/.test(W.SEL.block) && /h1/.test(W.SEL.para));

// ── pula „ostatnich”: wszystko, bez dubli; podpowiedź przy pustej historii: Zamień, Sugerowanie ──
const pool = W.POOL.map((c) => c.id);
assert.strictEqual(new Set(pool).size, pool.length);
same([...pool].sort(), [...ids].sort(), "pula = wszystkie polecenia");
same(pool.slice(0, 2), ["replace", "suggest"]);

// ── items(ctx): kolejność, miejsce z elementu, dostępność w swoim miejscu ──
const itemIds = (e) => W.items(e ? { target: e } : undefined).map((i) => i.id);
const setDoc = ({ doc = true, type = "docx", reading = false } = {}) => { ctx.originalFileBytes = doc ? new Uint8Array(1) : null; ctx.currentFileType = type; ctx.readOnlyMode = reading; };
const enabled = (items) => items.filter((i) => i.disabled?.()).map((i) => i.id);

setDoc();
same(itemIds(undefined), ["nav", "print", "mode", "suggest"], "bez kontekstu = domyślny");
same(itemIds(el("para", "block")), ["bullets", "table", "mode", "image"]);
same(itemIds(el("para", "block", "cell")), ["tblInsert", "tblMerge", "tblBorders", "tblDelete"]);
same(itemIds(el("image", "para", "block")), ["imgView", "imgReplace", "imgAlt", "imgWrap"]);
same(W.anchors().map((i) => i.id), ["find", "save"], "kotwice: Szukaj u góry, Zapisz na dole");
{ const c = { target: el("para", "block") }; W.items(c); assert.strictEqual(c.docs, "text", "ctx dostaje nazwę wybranego zestawu"); }

// polecenia danego miejsca są w nim dostępne (nic nie wyszarzone bez powodu); kotwice też
const cases = [
  ["none", { doc: false }, el(), []], // bez dokumentu cztery polecenia miejsca działają (kotwice są wyszarzone, osobny test niżej)
  ["pdf", { type: "pdf" }, el("para", "block"), []],
  ["default", {}, el(), []], ["text", {}, el("para", "block"), []], ["table", {}, el("para", "block", "cell"), []],
  ["image", {}, el("image"), []], ["reading", { reading: true }, el("para", "block"), []], ["readImage", { reading: true }, el("image"), []],
];
for (const [key, st, e, off] of cases) {
  setDoc(st);
  const items = W.items({ target: e });
  same(items.map((i) => i.id), W.layout(key), `${key}: ${items.map((i) => i.id)}`);
  same(enabled(items), off, `${key}: wyszarzone tylko to, co ma być`);
}
setDoc({ doc: false });
same(enabled(W.anchors()), ["find", "save"], "bez dokumentu kotwice wyszarzone");
setDoc();
same(enabled(W.anchors()), [], "z dokumentem kotwice aktywne");
// opisy w środku koła: jedno zdanie PL i EN dla każdego polecenia
for (const lang of ["pl", "en"]) {
  ctx.currentLang = lang;
  for (const c of W.ALL) { const d = c.desc?.(); assert.ok(d && /[.]$/.test(d) && !/[.].+[.]/.test(d), `${lang} ${c.id}: opis „${d}” (jedno zdanie)`); }
}
ctx.currentLang = "pl";
// PDF: Szukaj, Zapisz, Nawigacja, Drukuj, Eksport i Statystyki działają bez Edycji; edycja jest wyszarzona
setDoc({ type: "pdf" });
same(enabled(W.ALL.filter((c) => ["mode", "suggest", "bullets", "table", "tblInsert", "imgReplace"].includes(c.id))), ["mode", "suggest", "bullets", "table", "tblInsert", "imgReplace"]);
// Czytanie: polecenia edycji wyszarzone, zostają nawigacja, wydruk, tryb, statystyki, podgląd obrazu, kopiowanie
setDoc({ reading: true });
same(enabled(W.ALL.filter((c) => ["nav", "print", "mode", "stats", "imgView", "copy", "find", "save"].includes(c.id))), []);
same(enabled(W.ALL.filter((c) => ["bullets", "table", "comment", "tblInsert", "imgReplace", "imgAlt", "imgWrap"].includes(c.id))).length, 7);

// ikona trybu zależy od stanu
setDoc({ reading: true });
assert.ok(W.items({ target: el() }).find((i) => i.id === "mode").icon.includes("M12 20h9"), "w Czytaniu ołówek");
setDoc();
assert.ok(W.items({ target: el() }).find((i) => i.id === "mode").icon.includes("s3.5-7"), "w Edycji oko");

console.log(`quick-wheel-docs-test: OK (${Object.keys(W.CONTEXTS).length} miejsc, ${ids.length} poleceń)`);
