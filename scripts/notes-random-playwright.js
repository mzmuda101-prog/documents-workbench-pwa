// @ts-check
// notes-random-playwright.js — losowe dokumenty z przypisami dolnymi (kolumny, sekcje, tabele, pola tekstowe, krótkie
// i długie przypisy, dwa odnośniki do jednego): każde słowo każdego przypisu widać w Edycji i w podglądzie wydruku
// dokładnie tyle razy, ile trzeba (raz na stronie z odnośnikiem, pod tekstem raz), z numerem odnośnika, bez
// nachodzenia na tekst i marginesy; układ nie zmienia zapisywanego pliku.
//   node scripts/notes-random-playwright.js      SEEDS=7,19 ENGINE=webkit node scripts/notes-random-playwright.js
//   (SEEDS=1-60 — zakres; FONTS=1 — inne metryki czcionki; EACHPAGE=1 — numeracja od nowa na każdej stronie)
const pw = require("playwright");
const { buildDocx, words, run, ref, para, lines, notesPart, PG, sect, cell, fontMetrics, openDoc, editState, printState, noteFacts, faults, textBox, openPrint } = require("./notes-doc-helpers");

const ENGINE = process.env.ENGINE === "webkit" ? "webkit" : "chromium";
const SEEDS = (process.env.SEEDS || "1-16").split(",").flatMap((s) => { const [a, b = a] = s.split("-").map(Number); return Array.from({ length: b - a + 1 }, (_, i) => a + i); });

// Inne metryki czcionki (FONTS=1), stałe dla ziarna: łamanie wierszy i ułamki pikseli wypadają gdzie indziej,
// jak na innym systemie — słowo z końca przypisu ginęło tylko na Linuksie.
const FONTS = process.env.FONTS === "1";
const metrics = (seed) => { const part = (k) => ((seed * k) % 101) / 100; return fontMetrics({ scale: 0.94 + 0.12 * part(37), ascent: 0.72 + 0.35 * part(59), descent: 0.2 + 0.1 * part(83) }); };

// EACHPAGE=1: każdy numer ma być kolejnym na stronie, na której odnośnik widać (drugi odnośnik powtarza numer pierwszego)
const EACHPAGE = process.env.EACHPAGE === "1";
const NUM = EACHPAGE ? '<w:footnotePr><w:numRestart w:val="eachPage"/></w:footnotePr>' : "";
const pageFaults = (refs) => {
  const count = new Map(), want = new Map();
  return refs.filter(([id, page, label]) => {
    if (!want.has(id)) { count.set(page, (count.get(page) || 0) + 1); want.set(id, String(count.get(page))); }
    return label !== want.get(id);
  }).map(([id, page, label]) => `${id} na stronie ${page + 1} ma numer ${label}`);
};

/** @param {number} seed */
function makeDoc(seed) {
  let x = seed * 2654435761 >>> 0;
  const rnd = (n) => { x ^= x << 13; x >>>= 0; x ^= x >>> 17; x ^= x << 5; x >>>= 0; return x % n; };
  const lengths = Array.from({ length: 2 + rnd(5) }, () => [1, 1, 12, 45, 110, 190][rnd(6)]);
  const texts = lengths.map((n, i) => (n > 1 ? words("abcdefgh"[i], n) : `${"abcdefgh"[i]}000 krótki`));
  const refs = lengths.map((_, i) => i + 1);
  const twice = rnd(2);
  const what = [`przypisy ${lengths.join("/")} `];
  const body = [];
  const sections = 1 + rnd(3);
  const props = [];
  let boxes = 0;
  for (let s = 0; s < sections; s++) {
    const cols = rnd(3) === 0 ? '<w:cols w:num="2" w:space="708"/>' : "";
    props.push(`${s && rnd(2) ? '<w:type w:val="continuous"/>' : ""}${cols ? "|" + cols : ""}`);
    const mine = s === sections - 1 ? refs.splice(0) : refs.splice(0, rnd(refs.length + 1));
    if (twice && mine[0] === 1) mine.splice(1 + rnd(mine.length), 0, 1); // drugi odnośnik do przypisu 1
    const n = Math.max(mine.length, 3 + rnd(35));
    const at = new Map();
    mine.forEach((id, i) => { const k = Math.floor((i + rnd(2) / 2) * n / mine.length); at.set(k, [...(at.get(k) || []), id]); });
    for (let i = 0; i < n; i++) {
      const own = (at.get(i) || []).map((id) => ref(id));
      const kind = rnd(12);
      if (kind === 0 && !cols) { // wiersz tabeli z przypisami tego miejsca
        const row = (a, b) => `<w:tr>${cell(a)}${cell(b)}</w:tr>`;
        body.push(`<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid>${row(para("Lp"), para("Opis"))}${row(para(`s${s}w${i}`, own[0] || ""), lines(1 + rnd(3), "t").join("") + para("dalej", own.slice(1).join("")))}</w:tbl>`);
      } else if (kind === 1 && !cols) body.push(para(`s${s}p${i} z polem`, textBox(run("pole"), ++boxes) + own.join("")));
      else body.push(lines(1, `s${s}p${i}`, { 0: own.join("") })[0]);
    }
    what.push(`sekcja ${s + 1}${props[s].includes("continuous") ? " ciągła" : ""}${cols ? " 2 kolumny" : ""}: ${n} akapitów, przypisy ${mine.join(",") || "–"}`);
    if (s < sections - 1) body.push({ s });
  }
  const pr = (s) => { const [type, cols = ""] = props[s].split("|"); return { type, cols }; };
  return {
    twice,
    parts: [...(twice ? [] : ["footnotes"]), ...(twice || boxes ? [] : ["document"])],
    what: what.join("; "),
    tokens: Object.fromEntries(texts.map((t, i) => [`footnote:${i + 1}`, t.match(/[a-h]\d{3}/g)])),
    bytes: () => buildDocx({
      body: body.map((b) => (typeof b === "string" ? b : sect(`${NUM}${pr(b.s).type}${PG}${pr(b.s).cols}`))),
      sectPr: `${NUM}${pr(sections - 1).type}${pr(sections - 1).cols}`,
      extraParts: notesPart(texts, "footnote", rnd(4) > 0),
    }),
  };
}

async function seedCase(browser, seed) {
  const doc = makeDoc(seed);
  const bad = [];
  let context = null;
  try {
    const opened = await openDoc(browser, `losowy-${seed}`, await doc.bytes(), FONTS ? metrics(seed) : "");
    context = opened.context;
    const { page, errors } = opened;
    const ed = await editState(page);
    const facts = await noteFacts(page, false);
    [...faults(doc.tokens, ed, facts), ...(EACHPAGE ? pageFaults(facts.refs) : [])].forEach((f) => bad.push(`Edycja — ${f}`));
    // pole tekstowe i drugi odnośnik do przypisu zapis porządkuje sam (drugi odnośnik dostaje własny przypis, więc i stron
    // w druku bywa więcej) — wtedy porównujemy resztę
    const same = await page.evaluate(async (parts) => {
      const z = async (b) => { const x = await JSZip.loadAsync(b); return (await Promise.all(parts.map((f) => x.file(`word/${f}.xml`).async("string")))).join("\n"); };
      return (await z(originalFileBytes)) === (await z(await buildDocumentForSave()));
    }, doc.parts);
    if (!same) bad.push("układ zmienił zapisywany plik");
    await openPrint(page);
    const pr = await printState(page);
    const printed = await noteFacts(page, true);
    [...faults(doc.tokens, pr, printed), ...(EACHPAGE ? pageFaults(printed.refs) : [])].forEach((f) => bad.push(`druk — ${f}`));
    if (!doc.twice && ed.pages !== pr.pages) bad.push(`strony: Edycja ${ed.pages}, druk ${pr.pages}`);
    if (errors.length) bad.push(errors.join(" | "));
  } catch (e) { bad.push(String(e.message || e).split("\n")[0]); }
  await context?.close().catch(() => {});
  return { seed, bad, what: doc.what };
}

(async () => {
  const browser = await pw[ENGINE].launch({ headless: true });
  const queue = [...SEEDS], out = [];
  await Promise.all(Array.from({ length: 4 }, async () => { for (let s; (s = queue.shift()) != null;) out.push(await seedCase(browser, s)); }));
  out.sort((a, b) => a.seed - b.seed);
  out.filter((r) => r.bad.length).forEach((r) => console.log(`BŁĄD ziarno ${r.seed}: ${r.bad.join("; ").slice(0, 500)}\n       ${r.what}`));
  console.log(`Losowe przypisy [${ENGINE}${FONTS ? ", inne metryki" : ""}${EACHPAGE ? ", od nowa na stronie" : ""}]: ${out.filter((r) => !r.bad.length).length}/${out.length}`);
  process.exit(out.some((r) => r.bad.length) ? 1 : 0); // karta mogła się zawiesić — nie czekamy na zamknięcie przeglądarki
})().catch((e) => { console.error(e); process.exit(1); });
