// quick-wheel-docs-test.js — koło poleceń w Documents (app/quick-wheel-docs.js) w Node, bez przeglądarki:
// rozpoznawanie miejsca kliknięcia, 11 miejsc edytora z domyślnymi 4 poleceniami (kotwice, brak dubli, polecenia dostępne w swoim miejscu),
// polecenia wspólne i ograniczone do miejsc, flagi danger i reguła „niszczące nie trafiają do ostatnich”.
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
  document: { elementFromPoint: () => null, getElementById: () => null, querySelectorAll: () => [], addEventListener() {}, createElement: () => ({ style: {}, setAttribute() {} }), body: { append() {} } },
  getSelection: () => sel,
  originalFileBytes: new Uint8Array(1), currentFileType: "docx", readOnlyMode: false, currentLang: "pl",
  dwbUndo: { canUndo: () => true, canRedo: () => true },
};
ctx.window = ctx;
vm.runInNewContext(`${src}\n;this.W = dwbWheelCommands;`, ctx);
const W = ctx.W;
// skróty testowe: 4 polecenia miejsca w kolejności NE, E, W, NW (jak w kole) i kotwice
W.layout = (k) => W.CONTEXTS[k] || W.CONTEXTS.default;
W.items = (c) => W.layout(W.contextFor(c || {})).map(W.forWheel);
W.anchors = () => W.ANCHORS.map(W.forWheel);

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

// ── polecenia dla koła: wszystkie ręczne w każdym miejscu, te same id; places tylko tam, gdzie polecenie ma sens ──
const cmdIds = W.commandsFor().map((c) => c.id);
assert.strictEqual(new Set(cmdIds).size, cmdIds.length);
same([...cmdIds].sort(), [...ids].sort(), "commands() = wszystkie polecenia ręczne");
same(cmdIds.slice(0, 2), ["replace", "suggest"], "pula „ostatnich” przy pustej historii zaczyna się od Zamień i Sugerowania");
const restricted = Object.fromEntries(W.commandsFor().filter((c) => c.places).map((c) => [c.id, c.places]));
same(restricted, { tblInsert: ["table"], tblDelete: ["table"], tblMerge: ["table"], tblBorders: ["table"], imgView: ["image", "readImage"], imgReplace: ["image"], imgAlt: ["image"], imgWrap: ["image"] }, "ograniczone do miejsc: tylko tabela i obraz");
// kotwice i wszystko, co ma stać w kotwicy, nie ma places (działa wszędzie); domyślne boki każdego miejsca mieszczą się w jego places
for (const a of W.ANCHORS) assert.ok(!restricted[a], `kotwica ${a} działa wszędzie`);
for (const p of W.PLACES) for (const id of p.items) assert.ok(!restricted[id] || restricted[id].includes(p.id), `${p.id}: ${id} stoi w miejscu, w którym ma sens`);
// 11 miejsc edytora: id = klucze CONTEXTS, ostatnie (zapasowe) = poza tekstem, etykiety PL/EN niepuste
same(W.PLACES.map((p) => p.id), ["text", "selection", "heading", "table", "image", "reading", "readSel", "readImage", "pdf", "none", "default"], "kolejność miejsc w edytorze; zapasowe ostatnie");
same(W.PLACES.map((p) => p.id).sort(), Object.keys(W.CONTEXTS).sort(), "miejsca = konteksty");
for (const lang of ["pl", "en"]) { ctx.currentLang = lang; for (const p of W.PLACES) assert.ok(p.label().length > 2, `${lang} ${p.id}: nazwa miejsca`); }
ctx.currentLang = "pl";
// flagi danger: niszczące (kasują albo nadpisują treść) w kodzie; kliknięcie na wstążce nie dodaje ich do „ostatnich”
same(W.ALL.filter((c) => c.danger).map((c) => c.id).sort(), ["acceptAll", "rejectAll", "removeComments", "tblDelete"], "danger w poleceniach opisanych ręcznie");
for (const a of ["paste", "cut", "acceptAll", "rejectAll", "removeComments", "tblp:delete"]) assert.ok(W.isDangerAct(a, ""), `${a}: danger`);
for (const l of ["Usuń w tabeli", "Wyczyść formatowanie", "Odrzuć wszystkie", "Delete row", "Clear formatting", "Remove comments"]) assert.ok(W.isDangerAct("x", l), `„${l}” z nazwy`);
for (const [a, l] of [["bullets", "Punktory"], ["table", "Tabela"], ["tblp:merge", "Scal i podziel"], ["pageBreak", "Podział strony"], ["highlight", "Wyróżnienie tekstu"]]) assert.ok(!W.isDangerAct(a, l), `${a}: bez danger`);
// każdy przycisk opisany w ALL (pole act) jest pomijany przez discoverRibbon: bez dubli z wykrywaniem
for (const c of W.ALL.filter((x) => x.act)) assert.ok(W.rbActs.has(c.act), `${c.id}: act ${c.act}`);
same([...W.rbActs].filter((a) => ["edit", "read", "file"].includes(a)), [], "tryby i Plik nie są poleceniami wykrywanymi");

// ── discoverRibbon na udawanej wstążce: etykieta, ikona, skrót z podpowiedzi, danger, wyłączenie, bez klonów i opisanych ręcznie ──
{
  const btn = (act, label, extra = {}) => ({ dataset: { rbAct: act, hintPl: extra.hint || "", hintEn: "" }, getAttribute: (n) => (n === "aria-label" ? label : null), querySelector: (s) => (s === "svg" ? { getAttribute: () => "0 0 24 24", innerHTML: "<path/>" } : null), matches: () => !!extra.skip, isConnected: true, disabled: !!extra.disabled, textContent: label });
  const rows = [btn("paste", "Wklej", { hint: "Wklej (Ctrl/⌘+V)" }), btn("outdent", "Zmniejsz wcięcie"), btn("bullets", "Punktory"), btn("edit", "Edytuj"), btn("file", "Plik"), btn("outdent", "Zmniejsz wcięcie"), btn("panel:panel-x", "Panel X"), btn("tbl:rowAbove", "Wiersz powyżej"), btn("zz", "Więcej ustawień", { skip: true }), btn("rmx", "Usuń coś")];
  ctx.document.querySelectorAll = () => rows;
  const found = W.discoverRibbon();
  same(found.map((c) => c.id), ["rb-act-paste", "rb-act-outdent", "rb-act-panel:panel-x", "rb-act-tbl:rowAbove", "rb-act-rmx"], "wykryte: bez opisanych ręcznie (bullets), trybów, Pliku, duplikatów i „Więcej ustawień”");
  const paste = found[0];
  assert.strictEqual(paste.label, "Wklej"); assert.strictEqual(paste.hint, "Ctrl/⌘+V"); assert.strictEqual(paste.desc, "", "opis równy podpisowi jest pomijany"); assert.strictEqual(paste.danger, true);
  assert.strictEqual(found[1].danger, undefined, "zwykłe polecenie bez danger"); assert.strictEqual(found[4].danger, true, "„Usuń…” w podpisie");
  assert.ok(found.every((c) => c.icon && typeof c.run === "function" && typeof c.disabled === "function"));
  // wyłączone w Czytaniu: edycja tak, panel nie; PDF i brak dokumentu
  ctx.readOnlyMode = true; assert.strictEqual(found[1].disabled(), true, "w Czytaniu edycja wyszarzona"); assert.strictEqual(found[2].disabled(), false, "panel działa w Czytaniu");
  ctx.readOnlyMode = false; assert.strictEqual(found[1].disabled(), false);
  ctx.originalFileBytes = null; assert.strictEqual(found[2].disabled(), true, "bez dokumentu wszystko wyszarzone"); ctx.originalFileBytes = new Uint8Array(1);
  rows[1].disabled = true; assert.strictEqual(found[1].disabled(), true, "wyłączony przycisk wstążki = wyszarzone"); rows[1].disabled = false;
  ctx.document.querySelectorAll = () => { throw new Error("brak wstążki"); };
  assert.throws(() => W.discoverRibbon(), /brak wstążki/); // moduł koła łapie wyjątek z discover (patrz README); tu tylko potwierdzamy, że nic go nie połyka po cichu
  ctx.document.querySelectorAll = () => [];
  same(W.discoverRibbon(), [], "pusta wstążka = brak poleceń");
}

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
