// @ts-check
// Losowe pisanie w chwili, gdy apka jest zajęta: zapisuje, otwiera inny plik albo zmienia układ strony. Losowane są miejsce (akapit,
// przypis, przypis dłuższy niż strona), zaznaczenie albo sam kursor, czynności i chwila. Oczekiwany tekst liczy wzorzec w tym pliku,
// nie apka, a chwila „spokój” (nic się nie dzieje) sprawdza sam wzorzec. Po każdym losowaniu ekran, plik i znacznik „niezapisane”
// muszą się zgadzać. SEEDS=1,2 — ziarna, DRAWS=10 — losowań na ziarno, ENGINE=webkit.
import { suite } from "../bez-strat-helpers.mjs";
import notesDoc from "../notes-doc-helpers.js";

const SEEDS = (process.env.SEEDS || "1,3,4").split(",").map(Number);
const DRAWS = Number(process.env.DRAWS || 10);
const WORDS = "zażółć gęślą jaźń łódź jeża ośm skrzyń fig umowa najmu lokal kwota".split(" ");
const PLACES = { akapit: "body", przypis: "footnote:2", "długi przypis": "footnote:1" };
const { buildDocx, lines, ref, notesPart, words } = notesDoc;
const FILE = await buildDocx({ body: lines(30, "p", { 5: ref(1), 20: ref(2) }), extraParts: notesPart([[words("a", 190), words("b", 95)], words("c", 12)]) });

/** @typedef {{ parts: Record<string, string>, part: string, from: number, to: number }} State */
/** Wzorzec: treść i przypisy jako zwykłe napisy (akapity po "\n"), kursor albo zaznaczenie i kroki Cofnij. */
class Model {
  /** @param {Record<string, string>} parts */
  constructor(parts) { this.parts = { ...parts }; this.disk = { ...parts }; this.part = "body"; this.from = this.to = 0; /** @type {State[]} */ this.undo = []; this.burst = false; }
  get text() { return this.parts[this.part]; }
  now() { return { parts: { ...this.parts }, part: this.part, from: this.from, to: this.from }; }
  /** @param {number} from @param {number} to @param {string} text */
  swap(from, to, text) { this.parts[this.part] = this.text.slice(0, from) + text + this.text.slice(to); }
  /** Pisanie: ciąg liter, Enterów i kasowania to jeden krok; `own`: czynność jest osobnym krokiem (wklejenie, wycięcie); `at`: gdzie stanie kursor po Cofnij. @param {boolean} [own] @param {number} [at] */
  step(own, at = this.from) { if (own || !this.burst) this.undo.push({ ...this.now(), from: at, to: at }); this.burst = !own; }
  /** @param {string} text @param {boolean} [own] */
  put(text, own) { this.step(own); this.swap(this.from, this.to, text); this.from = this.to = this.from + text.length; }
  /** @param {-1 | 1} way */
  erase(way) { this.step(); if (this.from === this.to) { if (way < 0) this.from--; else this.to++; } this.swap(this.from, this.to, ""); this.to = this.from; }
  /** Autokorekta: kursor zostaje przy tym samym tekście, a Cofnij wraca do poprawionego słowa. @param {number} from @param {number} to @param {string} text @param {number} back */
  fix(from, to, text, back) { this.step(false, back); this.swap(from, to, text); if (this.from >= to) this.from = this.to = this.from + text.length - (to - from); }
  back() { const s = this.undo.pop(); this.burst = false; if (s) Object.assign(this, s, { parts: { ...s.parts } }); }
}

const SHELL = `(() => {
  const plain = (p) => previewRunsToPlainText(extractRunsFromPreviewParagraph(p));
  const paras = (part) => part === "body" ? collectPreviewParagraphElements(docCanvasEl.querySelector(".docx-preview-host")) : dwbNotes.paras(part);
  window.__parts = () => Object.fromEntries(["body", "footnote:1", "footnote:2"].map((k) => [k, paras(k).map(plain).join("\\n")]));
  window.__partsOf = async (bytes) => {
    const z = await JSZip.loadAsync(bytes), out = { body: await __text(bytes) };
    const d = new DOMParser().parseFromString(await z.file("word/footnotes.xml").async("string"), "application/xml");
    for (const n of d.getElementsByTagName("w:footnote")) if (+n.getAttribute("w:id") > 0) out["footnote:" + n.getAttribute("w:id")] = [...n.getElementsByTagName("w:p")].map((p) => [...p.getElementsByTagName("w:t")].map((x) => x.textContent).join("")).join("\\n");
    return out;
  };
  // kursor (from = to) albo zaznaczenie w części dokumentu, miejsca jak we wzorcu; numer przypisu stoi przed tekstem i się nie liczy
  window.__put = (part, from, to) => {
    const at = (off) => { const l = paras(part); let i = 0; for (; off > plain(l[i]).length; i++) off -= plain(l[i]).length + 1; focusParagraphAtOffset(i, off + l[i].textContent.length - plain(l[i]).length, part === "body" ? undefined : part); return getSelection().getRangeAt(0).cloneRange(); };
    const a = at(from); if (from === to) return; const b = at(to); a.setEnd(b.startContainer, b.startOffset); getSelection().removeAllRanges(); getSelection().addRange(a);
  };
  // wycięcie jak w przeglądarce: niezatrzymane (przypis) robi swoje samo
  window.__cut = () => { const text = getSelection().toString(), mine = __clip("cut"); if (mine) return mine; if (__soft("deleteByCut")) document.execCommand("delete"); return text; };
  // przejście między układami, które na wolnym urządzeniu zaczyna się późno
  const real = document.startViewTransition;
  window.__slowView = () => { let go; const gate = new Promise((r) => { go = r; }); window.__at = true; window.__release = () => { document.startViewTransition = real; go(); };
    document.startViewTransition = real && function (fn) { return real.call(document, async () => { await gate; return fn(); }); }; };
})()`;

await suite("bez-strat-trzymanie", async ({ page, js, until, idle, pick, ready, edit, type, undoKey, tab, test }) => {
  for (const seed of SEEDS) await test(`ziarno ${seed}`, async () => {
    let x = seed * 7919;
    const rnd = (/** @type {number} */ n) => { x = (x * 1103515245 + 12345) % 2147483648; return Math.floor((x / 2147483648) * n); };
    const one = (/** @type {any[]} */ list) => list[rnd(list.length)];
    const press = (/** @type {string} */ k) => page.keyboard.press(k);
    await js(SHELL);
    await js(`(() => { setViewLayoutPref("desktop"); const b = Uint8Array.from(atob(${JSON.stringify(FILE.toString("base64"))}), (c) => c.charCodeAt(0)); window.__h = __disk("pierwszy.docx", b); window.__opening = openDocumentFiles([{ file: new File([b], "pierwszy.docx"), handle: __h }]); })()`);
    await ready("pierwszy.docx"); await edit(); await page.waitForTimeout(900);
    const m = new Model(await js(`__parts()`));
    let second = false;

    const check = async (/** @type {string} */ what, clean = false) => {
      await idle(); await page.waitForTimeout(60); await idle();
      const s = await js(`(async () => ({ ekran: __parts(), plik: await __partsOf(await buildDocumentForSave()), zmiany: hasUnsavedChanges, alarmy: window.__alarms || [] }))()`);
      const dirty = Object.keys(m.parts).some((k) => m.parts[k] !== m.disk[k]);
      for (const where of ["ekran", "plik"]) for (const k of Object.keys(m.parts)) if (s[where][k] !== m.parts[k]) {
        const i = [...m.parts[k]].findIndex((c, j) => c !== s[where][k][j]);
        throw new Error(`${what}: ${where}, ${k}: jest ${JSON.stringify(s[where][k].slice(Math.max(0, i - 25), i + 35))}, ma być ${JSON.stringify(m.parts[k].slice(Math.max(0, i - 25), i + 35))}`);
      }
      if (s.alarmy.length || (dirty && !s.zmiany) || (clean && s.zmiany)) throw new Error(`${what}: niezapisane=${s.zmiany}, wzorzec=${dirty}, alarmy=${JSON.stringify(s.alarmy)}`);
    };

    for (let n = 0; n < DRAWS; n++) {
      // miejsce z zapasem od brzegów akapitu; zaznaczenie zaczyna się i kończy w środku słów (całe słowo Word wycina razem ze spacją)
      const place = one(Object.keys(PLACES)), when = one(["zapis", "otwieranie", "układ", "układ", "późny układ", "spokój"]);
      m.part = PLACES[/** @type {keyof typeof PLACES} */ (place)]; m.burst = false;
      const list = m.text.split("\n").map((t, i, l) => ({ t, at: l.slice(0, i).reduce((a, b) => a + b.length + 1, 0), i })).filter((p) => p.t.length > 60 && (m.part !== "body" || p.i < 4));
      const para = one(list), selected = rnd(2) === 1;
      const spots = [...para.t.matchAll(/(?<=\p{L}\p{L})(?=\p{L}\p{L})/gu)].map((s) => s.index).filter((i) => i > 12 && i < para.t.length - 12);
      m.from = m.to = para.at + one(spots);
      if (selected) { const after = spots.map((i) => i + para.at).filter((i) => i > m.from && i < m.from + 30); if (after.length) m.to = one(after); }
      await js(`dwbUndo.breakTyping()`);
      await js(`__put(${JSON.stringify(m.part)}, ${m.from}, ${m.to})`);
      const start = { from: m.from - para.at, to: m.to - para.at };
      const layout = when.includes("układ"), held = when === "układ"; // późny układ: do puszczenia przejścia widać jeszcze żywy dokument
      let saved = null, undone = false, split = false, fixed = false;
      const log = [`${place}, ${when}, ${m.from === m.to ? "kursor" : `zaznaczone ${JSON.stringify(m.text.slice(m.from, m.to))}`}`];

      const act = async () => {
        const had = m.from !== m.to;
        let what = one(["litery", "litery", "Enter", "Backspace", "Delete", "wklejenie", "wycięcie", "autokorekta przed", "autokorekta za", "Cofnij"]);
        const word = one(WORDS);
        // słowo do poprawienia: całe, z części akapitu, której nikt w tej chwili nie ruszał
        const fixes = [...para.t.matchAll(/(?<!\p{L})\p{L}{4,}(?!\p{L})/gu)].map((w) => ({ a: w.index, b: w.index + w[0].length })).filter((w) => (what === "autokorekta przed" ? w.b < start.from - 6 : w.a > start.to + 6));
        if (what === "wycięcie" && !had || what.startsWith("autokorekta") && (had || undone || (held && fixed) || !fixes.length || (split && (!held || what === "autokorekta za")))) what = "litery";
        log.push(what);
        if (what === "litery") { const s = one([word, `${word} `, "x", `. ${word}`]); await type(s, 0); for (const c of s) m.put(c); log.push(s); }
        if (what === "Enter") { await press("Enter"); m.put("\n"); split = true; }
        if (what === "Backspace") { await press("Backspace"); m.erase(-1); }
        if (what === "Delete") { await press("Delete"); m.erase(1); }
        if (what === "wklejenie") { const s = ` ${word} `; await js(`__clip("paste", ${JSON.stringify(s)})`); m.put(s, true); }
        if (what === "wycięcie") { const got = await js(`__cut()`), want = m.text.slice(m.from, m.to); if (got !== want) throw new Error(`w schowku ${got}, miało być ${want}`); m.put("", m.part === "body"); }
        if (what.startsWith("autokorekta")) {
          fixed = true; // druga w tym samym trzymaniu: miejsce sprzed pierwszej, przeglądarka zna tylko stary widok
          await fix(one(fixes), word, what === "autokorekta za");
        }
        if (what === "Cofnij") { await undoKey(); m.back(); undone = true; }
      };
      // miejsce słowa liczone od końca akapitu, gdy stoi za kursorem: tyle samo znaków jest za nim przed zmianami i po nich
      const fix = async (/** @type {{ a: number, b: number }} */ w, /** @type {string} */ word, /** @type {boolean} */ after) => {
        const end = m.text.indexOf("\n", m.from) < 0 ? m.text.length : m.text.indexOf("\n", m.from);
        const now = after ? { a: end - (para.t.length - w.a), b: end - (para.t.length - w.b) } : { a: para.at + w.a, b: para.at + w.b };
        // trzymane: przeglądarka widzi jeszcze stary akapit; na żywo: obecny
        const seen = held ? w : { a: now.a - para.at, b: now.b - para.at };
        const lead = await js(`(() => { const p = docCaretParagraph(document.activeElement); return p.textContent.length - previewRunsToPlainText(extractRunsFromPreviewParagraph(p)).length; })()`);
        await js(`__soft("insertReplacementText", ${JSON.stringify(word)}, [${seen.a + lead}, ${seen.b + lead}])`);
        m.fix(now.a, now.b, word, held ? now.a : m.from); // na żywo przeglądarka nie rusza kursora
        if (!held) await js(`__put(${JSON.stringify(m.part)}, ${m.from}, ${m.to})`); // na żywo kursor wraca na miejsce razem z klawiaturą
      };
      const acts = async () => { for (let i = 1 + rnd(4); i > 0; i--) await act(); };
      try {
        if (when === "spokój") await acts();
        if (layout) {
          await until(`!activeViewTransition`); // w trakcie poprzedniego przejścia apka przerysowuje od razu
          await js(when === "układ" ? `__hold("renderDocxPreview")` : `__slowView()`);
          await js(`(() => { window.__done = false; Promise.resolve(setViewLayoutPref(getViewLayout() === "mobile" ? "desktop" : "mobile")).then(() => { window.__done = true; }); })()`);
          await until(`window.__at`); if (when !== "układ") await page.waitForTimeout(rnd(2) * 300);
          await acts();
          await js(`__release()`); await until(`window.__done`);
        }
        if (when === "zapis") {
          const s = one(WORDS); await type(s, 0); for (const c of s) m.put(c); log.push(`${s}, zapis`);
          saved = { ...m.parts };
          const saves = await js(`__h.saves`);
          await js(`__hold(${JSON.stringify(one(["buildPatchedDocx", "writeToHandle", "refreshBaselineIfUnmoved"]))})`);
          await press("Control+s"); await until(`window.__at`); m.burst = false;
          await acts();
          await js(`__release()`); await until(`__h.saves > ${saves} || (window.__alarms || []).length > 0`); m.disk = saved;
        }
        if (when === "otwieranie") {
          await js(`__hold("renderDocxPreview", (b, el) => el.classList.contains("dwb-render-buffer"))`);
          if (!second) await pick("drugi.docx"); else await js(`(() => { dwbOpenDocs.switchTo(dwbOpenDocs.list().find((d) => d.name === "drugi.docx").id); })()`);
          second = true;
          await until(`window.__at`); await acts(); await js(`__release()`);
          await ready("drugi.docx"); await tab("pierwszy.docx"); await edit();
          m.undo = [];
        }
        await check(`losowanie ${n}`);
        if (saved) {
          const disk = await js(`__partsOf(__h.written)`);
          for (const k of Object.keys(saved)) if (disk[k] !== saved[k]) throw new Error(`na dysku co innego niż na ekranie w chwili zapisu, ${k}`);
        }
      } catch (e) { throw new Error(`${/** @type {Error} */ (e).message} [${log.join(" | ")}]`); }
    }
    // zapisane i nic więcej: znacznik gaśnie
    const saves = await js(`__h.saves`);
    m.part = "body"; m.from = m.to = 0; await js(`__put("body", 0, 0)`);
    await type("x", 0); m.put("x"); await press("Control+s"); await until(`__h.saves > ${saves} || (window.__alarms || []).length > 0`); m.disk = { ...m.parts };
    await check("po ostatnim zapisie", true);
    return [true, ""];
  });
});
