// „B” i pozostałe formaty mówią prawdę o następnej literze: zwykłe pisanie i Backspace (iPhone, komputer), wycinanie, wklejanie i kasowanie zaznaczenia.
// Tu Chromium, w pisanie-format-webkit.mjs WebKit: osobno, żeby CI puściło je na dwóch maszynach naraz.
// Niezależny wzorzec liczy tekst, format każdej litery i stan przycisków; po każdym kroku musi się zgadzać ekran, na końcu plik.
// Zasada z Worda (sprawdzona 2026-12-27): po skasowaniu pisze się dalej formatem pierwszego skasowanego znaku. Inaczej niż w Wordzie,
// decyzją Mateusza: format przełączony przed skasowaniem OSTATNIEJ litery akapitu zostaje przełączony, a format skasowanego tekstu
// nie przechodzi do innego akapitu.
// Dłużej: SEEDS=1-200 STEPS=60; jedna sekwencja: ENGINE=webkit SEEDS=17 ONLY=los TRACE=1; ONLY=zdania puszcza tylko ustalone; SLOW=6 udaje wolny telefon.
import { createRequire } from "node:module";

const { createTestPage, bootApp, waitDocReady } = createRequire(import.meta.url)("../docx-test-helpers.js");
const seeds = (process.env.SEEDS || "1-8").split(",").flatMap((s) => { const [a, b = a] = s.split("-").map(Number); return Array.from({ length: b - a + 1 }, (_, i) => a + i); });
const STEPS = +(process.env.STEPS || 45);
const WORKERS = +(process.env.WORKERS || 4); // kart na silnik
const ENGINES = (process.env.ENGINE || "chromium").split(",");
const ONLY = process.env.ONLY || "";
const SLOW = +(process.env.SLOW || 0); // ile razy wolniejszy procesor
const J = JSON.stringify;

// ── format: pogrubienie, kursywa, podkreślenie, przekreślenie, kolor, wyróżnienie, krój (Georgia), rozmiar (24 pt) ──
const N = { b: false, i: false, u: false, s: false, r: false, h: false, g: false, z: false, a: false }; // a: litera w linku
const key = (f) => Object.keys(N).filter((k) => f[k]).join("");
const START = [
  { text: "" }, { text: "abc def" }, { text: "", list: true }, { text: "punkt", list: true },
  { text: "", cell: 1 }, { text: "w komórce", cell: 2 }, { text: "gruby", f: { ...N, b: true } }, { text: "koniec" },
  { text: "Zobacz ", link: "strona" }, // link na końcu akapitu
  { text: "znak", f: { ...N, b: true }, mark: true }, // gruby jest też znak akapitu, inaczej niż w „gruby”
];
const [EMPTY, PLAIN, LIST, , CELL, , BOLD, , LINK, MARK] = START.keys();
const LINKED = { ...N, u: true, a: true };
const para = ({ text, f, link, mark }) => `<w:p>${mark ? "<w:pPr><w:rPr><w:b/></w:rPr></w:pPr>" : ""}${text ? `<w:r>${f?.b ? "<w:rPr><w:b/></w:rPr>" : ""}<w:t xml:space="preserve">${text}</w:t></w:r>` : ""}${link ? `<w:hyperlink w:anchor="cel"><w:r><w:rPr><w:color w:val="0563C1"/><w:u w:val="single"/></w:rPr><w:t>${link}</w:t></w:r></w:hyperlink>` : ""}</w:p>`;
const cells = START.filter((p) => p.cell);
const BODY = START.map((p) => (p.cell === 1 ? `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid>${"<w:gridCol w:w=\"3000\"/>".repeat(2)}</w:tblGrid><w:tr>${cells.map((c) => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${para(c)}</w:tc>`).join("")}</w:tr></w:tbl>` : p.cell ? "" : para(p))).join("");

// ── wzorzec ──
class Model {
  constructor(p, blank) {
    this.paras = (blank ? [{ text: "" }] : START).map(({ text, f, list, cell, link = "" }) => ({ chars: [...[...text].map((c) => ({ c, f: f || N })), ...[...link].map((c) => ({ c, f: LINKED }))], list, cell }));
    this.caret = { p, o: this.paras[p].chars.length };
    this.cur = this.at(); // format następnej litery; null = nieznany, trzeba go odczytać z przycisków
    this.past = [this.snap()];
    this.redo = [];
  }
  get para() { return this.paras[this.caret.p]; }
  snap() { return this.paras.map((p) => ({ ...p, chars: [...p.chars] })); }
  static show(paras) { return paras.map(({ chars }) => chars.map(({ c, f }) => [c, key(f)])); }
  // format miejsca, w którym postawiono kursor: znak przed nim, a na początku słowa po spacji to słowo
  at() {
    const { chars } = this.para, before = chars[this.caret.o - 1], after = chars[this.caret.o];
    if (!before && !after) return this.past ? null : N;
    if (!this.inLink() && (before?.f.a || after?.f.a)) return before && !before.f.a ? before.f : N; // brzeg linku: pisze się poza nim
    return (before && after && /\s/.test(before.c) && /\S/.test(after.c) ? after : before || after).f;
  }
  inLink() { const { chars } = this.para, { o } = this.caret; return !!(chars[o - 1]?.f.a && chars[o]?.f.a); }
  type(c) {
    const after = this.para.chars[this.caret.o];
    this.para.chars.splice(this.caret.o++, 0, { c, f: this.cur });
    this.word = /\s/.test(c) && after && /\S/.test(after.c) ? after.f : null; // spacja tuż przed słowem: bez włączonego formatu pisze się już jak to słowo
  }
  backspace() {
    const { p, o } = this.caret;
    if (o) {
      const [gone] = this.para.chars.splice(o - 1, 1);
      this.caret.o--;
      if (this.para.chars.length) this.cur = gone.f.a ? this.at() : gone.f; // ostatnia litera akapitu: przyciski zostają, jakie były
      return;
    }
    const prev = this.paras[p - 1];
    if (!prev || this.para.cell !== prev.cell) return; // początek dokumentu albo komórki: nic
    const [gone] = this.paras.splice(p, 1);
    this.caret = { p: p - 1, o: prev.chars.length };
    prev.chars.push(...gone.chars);
    this.cur = this.at();
  }
  // Zaznaczenie od znaku o1 akapitu p1 do o2 akapitu p2 znika. Format skasowanego tekstu zostaje tylko w akapicie, z którego pochodzi
  // pierwszy skasowany znak; w innym (cały akapit zniknął razem ze znacznikiem) obowiązuje format tamtego miejsca.
  remove(p1, o1, p2, o2) {
    const [a, b] = [this.paras[p1], this.paras[p2]];
    if (p1 === p2) {
      const [t, w] = [a.chars.map(({ c }) => c), (c) => !!c && /[\p{L}\p{N}]/u.test(c)];
      if (w(t[o1]) && w(t[o2 - 1]) && /\p{L}/u.test(t.slice(o1, o2).join("")) && /\s/.test(t[o2] || "") && !w(t[o1 - 1])) o2++; // całe słowo znika z jedną spacją za nim
    }
    const first = a.chars[o1]?.f;
    this.caret = { p: p1, o: o1 };
    this.cur = null;
    if (a.cell !== b.cell) { for (const p of this.paras) if (p.cell && p.cell >= a.cell && p.cell <= b.cell) p.chars = []; this.caret = { p: this.paras.findIndex((p) => p.cell === a.cell), o: 0 }; } // dwie komórki: czyszczą się całe, ze wszystkimi akapitami
    else if (p1 === p2) a.chars.splice(o1, o2 - o1);
    else if (o1) this.paras.splice(p1, p2 - p1 + 1, { ...a, chars: [...a.chars.slice(0, o1), ...b.chars.slice(o2)] });
    else {
      const own = o2 && this.paras.slice(p1, p2).every((p) => !p.chars.length) && !b.chars[0].f.a ? b.chars[0].f : null; // wyżej same puste: pierwszy skasowany znak jest z akapitu, który zostaje
      this.paras.splice(p1, p2 - p1 + 1, { ...b, chars: b.chars.slice(o2) });
      this.cur = own || this.at();
      return;
    }
    this.cur = first && !first.a ? first : this.at();
  }
  paste(text) {
    const lines = text.split("\n");
    if (lines.length > 1) { // każdy wiersz to akapit jak ten z kursorem, wszystkie litery w formacie, który pokazują przyciski
      const { p, o } = this.caret, tail = this.para.chars.splice(o), old = this.para;
      const paras = lines.map((l) => [...l].map((c) => ({ c, f: this.cur })));
      old.chars.push(...paras[0]);
      this.paras.splice(p + 1, 0, ...paras.slice(1).map((chars) => ({ ...old, chars })));
      this.caret = { p: p + lines.length - 1, o: paras.at(-1).length };
      this.para.chars.push(...tail);
      return;
    }
    const w = (c) => !!c && /[\p{L}\p{N}]/u.test(c.c), { chars } = this.para, { o } = this.caret;
    for (const c of `${w(chars[o - 1]) ? " " : ""}${text}${w(chars[o]) ? " " : ""}`) this.type(c); // spacja między słowami
    this.word = null;
  }
  enter() {
    const { p, o } = this.caret;
    this.paras.splice(p + 1, 0, { ...this.para, chars: this.para.chars.splice(o) });
    this.caret = { p: p + 1, o: 0 };
    this.cur = null; // co przechodzi do nowego akapitu, zależy od miejsca kursora: przycisk ma mówić prawdę
  }
}

const mulberry = (a) => () => { a = (a + 0x6d2b79f5) | 0; let t = Math.imul(a ^ (a >>> 15), 1 | a); t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t; return ((t ^ (t >>> 14)) >>> 0) / 4294967296; };
const WORDS = ["Ala", "ma", "kota", "i", "psa", "dom", "wieś", "a", "jutro", "raz", "to", "u", "babci", "kawa"];
const TOGGLE = { B: "b", I: "i", U: "u", S: "s", kolor: "r", tło: "h", krój: "g", rozmiar: "z" };

// ── przeglądarka ──
async function openPhone(engine, desktop) {
  const { browser, page, errors } = await createTestPage(desktop ? { width: 1280, height: 900 } : { width: 390, height: 844 }, { engine, context: desktop ? {} : { isMobile: true, hasTouch: true } });
  await bootApp(page);
  await page.evaluate(() => { composeUi.createNew("blank"); });
  await waitDocReady(page);
  await page.evaluate(() => { window.__busy = () => !document.getElementById("loadingOverlay")?.classList.contains("hidden") || inlineLocksPending || inlineStructuralPending || typingHeld() || dwbUndo.isBusy(); });
  const idle = () => page.waitForFunction(() => !window.__busy(), null, { timeout: 15000 });
  await page.evaluate(async ([body, lists]) => {
    appFrame.setReadOnly(false);
    window.__nowy = originalFileBytes;
    localStorage.setItem(SMART_CUT_KEY, "1"); // w testach wyłączone, u użytkownika działa
    const zip = await JSZip.loadAsync(originalFileBytes);
    const xml = await zip.file("word/document.xml").async("string");
    zip.file("word/document.xml", xml.replace(/(<w:body>)[\s\S]*?(<w:sectPr)/, `$1${body}$2`));
    await reloadFromBytes(await zip.generateAsync({ type: "uint8array" }));
    await applyDocumentEdit({ op: "list", indices: lists, kind: "bullet", toggle: false });
    window.__plik = originalFileBytes;
  }, [BODY, START.flatMap((p, i) => (p.list ? [i] : []))]);
  await idle();
  const base = await page.evaluate(() => { const cs = getComputedStyle(docPreviewHost().querySelector("p")); return { font: cs.fontFamily.split(",")[0].replace(/["']/g, ""), size: Math.round(parseFloat(cs.fontSize) * 0.75) }; });
  const cdp = engine === "chromium" ? await page.context().newCDPSession(page) : null;
  if (SLOW && cdp) await cdp.send("Emulation.setCPUThrottlingRate", { rate: SLOW });
  else if (SLOW) await page.evaluate((n) => { setInterval(() => { const t = performance.now(); while (performance.now() - t < 5 * (n - 1)); }, 5 * n); }, SLOW); // WebKit: zajęty wątek strony
  return {
    browser, page, errors, idle, cdp,
    reset: async (p, blank) => {
      await page.evaluate(async (b) => { pendingDocEdits = []; await reloadFromBytes(b ? window.__nowy : window.__plik); document.dispatchEvent(new CustomEvent("dwb:doc-replaced")); window.setDirtyState(false); }, blank);
      await idle();
      await page.evaluate((i) => placeCaret(collectPreviewParagraphElements(docPreviewHost())[i], 999), p);
    },
    // „B” palcem na pasku telefonu; gdy przycisku nie widać, ta sama funkcja co pod nim
    toggle: async (name, on, finger) => {
      const at = finger && name === "B" && await page.evaluate(() => {
        const b = [...document.querySelectorAll("button")].find((x) => { const r = x.getBoundingClientRect(); return r.width > 5 && /^Pogrub/.test(x.getAttribute("aria-label") || "") && x.contains(document.elementFromPoint(r.x + r.width / 2, r.y + r.height / 2)); });
        const r = b?.getBoundingClientRect();
        return r ? [r.x + r.width / 2, r.y + r.height / 2] : null;
      });
      if (at) { await (desktop ? page.mouse.click(...at) : page.touchscreen.tap(...at)); return; }
      await page.evaluate(async ([name, on, base]) => {
        const command = { B: "bold", I: "italic", U: "underline", S: "strike" }[name];
        if (command) execInlineFormat(command);
        else if (name === "krój") applyFontFamily(on ? "Georgia" : base.font);
        else if (name === "rozmiar") applyFontSizePt(on ? 24 : base.size);
        else await composeUi.applyColor(name === "kolor" ? "color" : "highlight", on ? (name === "kolor" ? "C00000" : "yellow") : "");
      }, [name, on, base]);
    },
    // late: „selectionchange” dochodzi do apki dopiero po skasowaniu, jak na wolnym telefonie
    late: (on) => page.evaluate((on) => {
      window.__cicho ||= (e) => e.stopImmediatePropagation();
      window[on ? "addEventListener" : "removeEventListener"]("selectionchange", window.__cicho, true);
    }, on),
    select: (...range) => page.evaluate(([p1, o1, p2, o2]) => {
      const ps = collectPreviewParagraphElements(docPreviewHost());
      const [a, b] = [[p1, o1], [p2, o2]].map(([p, o]) => (ps[p].textContent ? resolveTextPosition(ps[p], o) : { node: ps[p], offset: 0 }));
      getSelection().setBaseAndExtent(a.node, a.offset, b.node, b.offset);
    }, range),
    // zdarzenie zamiast klawisza: schowek systemu jest wspólny dla wszystkich kart
    clipboard: (type, text) => page.evaluate(([type, text]) => {
      const clipboardData = new DataTransfer();
      if (text) clipboardData.setData("text/plain", text);
      const n = getSelection().anchorNode;
      (n.nodeType === 1 ? n : n.parentElement).dispatchEvent(new ClipboardEvent(type, { clipboardData, bubbles: true, cancelable: true }));
    }, [type, text]),
    tapAt: async (p, o) => {
      const spot = await page.evaluate(async ([p, o]) => {
        const el = collectPreviewParagraphElements(docPreviewHost())[p];
        el.scrollIntoView({ block: "center" });
        await new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(() => r())));
        const at = o < el.textContent.length ? resolveTextPosition(el, o + 1) : null;
        const r = document.createRange();
        if (at) { r.setStart(at.node, at.offset - 1); r.setEnd(at.node, at.offset); } else r.selectNodeContents(el);
        const b = at ? r.getBoundingClientRect() : [...r.getClientRects()].at(-1) || el.getBoundingClientRect();
        const x = at ? b.left + 0.5 : el.textContent ? b.right + 3 : b.left + 4, y = b.top + b.height / 2;
        return document.elementFromPoint(x, y)?.closest(".docx-edit-root") ? [x, y] : null;
      }, [p, o]);
      if (spot) await page.mouse.click(...spot);
      return !!spot;
    },
    look: () => page.evaluate(async (base) => {
      // zmiana kursora dochodzi najpóźniej w następnej klatce i zamawia odświeżenie przycisków; czekamy, aż nie ma zamówionego
      const t0 = performance.now();
      do {
        await new Promise((r) => requestAnimationFrame(() => setTimeout(r)));
        if (performance.now() - t0 > 15000) throw new Error("apka nie skończyła pracy");
      } while (window.__busy() || formatSyncRaf);
      const ps = collectPreviewParagraphElements(docPreviewHost());
      const paras = ps.map((p) => {
        const out = [];
        const w = document.createTreeWalker(p, NodeFilter.SHOW_TEXT);
        for (let n = w.nextNode(); n; n = w.nextNode()) {
          const cs = getComputedStyle(n.parentElement);
          let deco = "", h = "";
          for (let a = n.parentElement; a && a !== p; a = a.parentElement) { const c = getComputedStyle(a); deco += c.textDecorationLine; if (c.backgroundColor === "rgb(255, 255, 0)") h = "h"; }
          const k = `${+cs.fontWeight >= 600 ? "b" : ""}${cs.fontStyle === "italic" ? "i" : ""}${/underline/.test(deco) ? "u" : ""}${/line-through/.test(deco) ? "s" : ""}${cs.color === "rgb(192, 0, 0)" ? "r" : ""}${h}${/^"?Georgia/.test(cs.fontFamily) ? "g" : ""}${Math.round(parseFloat(cs.fontSize) * 0.75) === 24 ? "z" : ""}${n.parentElement.closest("a[href]") ? "a" : ""}`;
          for (const c of n.data.replace(/\uFEFF/g, "").replace(/\u00A0/g, " ")) out.push([c, k]);
        }
        return out;
      });
      const s = getSelection();
      const p = ps.findIndex((x) => s.anchorNode && x.contains(s.anchorNode));
      let o = -1;
      if (p >= 0) { const r = document.createRange(); r.setStart(ps[p], 0); r.setEnd(s.anchorNode, s.anchorOffset); o = r.toString().replace(/\uFEFF/g, "").length; }
      const on = (id) => document.getElementById(id).classList.contains("is-on");
      return {
        paras, caret: { p, o }, range: !s.isCollapsed,
        on: { b: on("fmtBold"), i: on("fmtItalic"), u: on("fmtUnderline"), s: on("fmtStrike"), h: !!highlightAt(docSelectionRange()), g: document.getElementById("fmtFontFamily").value === "Georgia", z: document.getElementById("fmtFontSize").value !== String(base.size) },
        undo: !document.getElementById("undoBtn").disabled, redo: !document.getElementById("redoBtn").disabled,
      };
    }, base),
    saved: () => page.evaluate(async () => {
      const x = new DOMParser().parseFromString(await getDocumentXmlString(await buildDocumentForSave()), "application/xml");
      const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
      return [...x.getElementsByTagNameNS(W, "p")].map((p) => [...p.getElementsByTagNameNS(W, "r")].flatMap((r) => {
        const val = (t, a = "val") => { const e = r.getElementsByTagNameNS(W, t)[0]; return e ? e.getAttributeNS(W, a) || "1" : ""; };
        const on = (t) => !["", "0", "false", "none"].includes(val(t));
        const k = `${on("b") ? "b" : ""}${on("i") ? "i" : ""}${on("u") ? "u" : ""}${on("strike") ? "s" : ""}${val("color") === "C00000" ? "r" : ""}${val("highlight") === "yellow" ? "h" : ""}${val("rFonts", "ascii") === "Georgia" ? "g" : ""}${val("sz") === "48" ? "z" : ""}${r.parentNode.localName === "hyperlink" ? "a" : ""}`;
        return [...r.childNodes].flatMap((n) => (n.localName === "t" ? [...n.textContent].map((c) => [c, k]) : n.localName === "rPr" ? [] : [[`<${n.localName}>`, k]]));
      }));
    }),
  };
}

// ── jeden przebieg ──
class Mismatch extends Error {}
const line = (p) => p?.reduce((s, [c, k], i) => s + (i && p[i - 1][1] === k ? c : `${i ? "|" : ""}${k ? `${k}:` : ""}${c}`), "") ?? "brak";
const diff = (want, got) => { const i = want.findIndex((w, n) => J(w) !== J(got[n])); return i < 0 ? `akapitów ${got.length}, ma być ${want.length}` : `akapit ${i}: jest „${line(got[i])}”, ma być „${line(want[i])}”`; };

async function play(phone, start, blank, nextStep) {
  const { page } = phone;
  const m = new Model(start, blank);
  const log = [];
  await phone.reset(start, blank);
  const fail = (why) => { throw new Mismatch(`${why} | ${log.join(" ")}`); };
  // kolor nie ma wskaźnika na pasku, więc po odczycie z przycisków pokaże go dopiero litera (r: undefined)
  const check = async (what) => {
    const s = await phone.look();
    if (m.cur && m.cur.r === undefined) {
      const typed = m.para.chars.findIndex((x) => x.f === m.cur);
      if (typed >= 0) { m.cur.r = !!s.paras[m.caret.p]?.[typed]?.[1].includes("r"); }
    }
    const want = Model.show(m.paras);
    if (J(want) !== J(s.paras)) fail(`${what}: ${diff(want, s.paras)}`);
    if (s.range || J(s.caret) !== J(m.caret)) fail(`${what}: kursor ${J(s.caret)}, ma być ${J(m.caret)}`);
    if (m.word && Object.keys(s.on).every((k) => s.on[k] === m.word[k])) m.cur = m.word;
    m.word = null;
    if (!m.cur) m.cur = { ...N, ...s.on, r: undefined, a: m.inLink() };
    for (const k of Object.keys(s.on)) if (s.on[k] !== m.cur[k]) fail(`${what}: przycisk „${Object.keys(TOGGLE).find((n) => TOGGLE[n] === k)}” ${s.on[k] ? "zapalony" : "zgaszony"}, a następna litera ma być „${key(m.cur) || "zwykła"}”`);
  };
  const checkFile = async () => { const want = Model.show(m.paras), got = await phone.saved(); if (J(want) !== J(got)) fail(`plik: ${diff(want, got)}`); };
  const done = () => { m.past.push(m.snap()); m.redo = []; };
  const afterUndo = async (want, exact) => {
    const s = await phone.look();
    const same = (snap) => J(Model.show(snap)) === J(s.paras);
    const found = want ? (same(want) ? want : null) : m.past.findLast(same); // w losowych granice kroków pisania zależą od czasu
    const text = found?.[m.caret.p]?.chars.map(({ c }) => c).join("");
    if (exact != null && text !== exact) fail(`Cofnij: jest „${text}”, ma być „${exact}”`);
    if (!found) fail(want ? `Ponów: ${diff(Model.show(want), s.paras)}` : `Cofnij: takiego stanu nie było: „${line(s.paras[m.caret.p])}”`);
    m.paras = found.map((p) => ({ ...p, chars: [...p.chars] }));
    if (s.caret.p < 0) fail("Cofnij / Ponów: kursor poza dokumentem");
    m.caret = s.caret;
    m.cur = null; // format po Cofnij jest dowolny, byle przycisk mówił o nim prawdę
  };
  const ops = {
    pisz: async (text) => { for (const c of text) { await page.keyboard.type(c); m.type(c); done(); } },
    kasuj: async (n = 1) => { for (let i = 0; i < n; i++) { await page.keyboard.press("Backspace"); m.backspace(); } done(); },
    usuń: async (p1, o1, p2, o2) => { await phone.select(p1, o1, p2, o2); await page.keyboard.press("Backspace"); m.remove(p1, o1, p2, o2); done(); },
    wytnij: async (p1, o1, p2, o2) => {
      await phone.select(p1, o1, p2, o2);
      await phone.clipboard("cut");
      const [a, next] = [m.paras[p1], m.paras[p1 + 1]];
      if (p1 === p2 && !o1 && o2 === a.chars.length && !a.list && next && next.cell === a.cell) [p2, o2] = [p1 + 1, 0]; // cały akapit znika ze znacznikiem
      m.remove(p1, o1, p2, o2);
      done();
    },
    wklej: async (what) => { const text = String(what); await phone.clipboard("paste", text); m.paste(text); done(); },
    wszystko: () => ops.usuń(m.caret.p, 0, m.caret.p, m.para.chars.length),
    zaraz: async () => { await phone.late(true); await ops.wszystko(); await phone.late(false); },
    // Klawiatura Androida bierze słowo (od znaku o do końca akapitu) do składania i skraca je do zera; kursor strony stoi za słowem.
    // Tylko Chromium: WebKit nie ma tego w Playwright, tam zwykłe skasowanie zaznaczonego słowa.
    składane: async (o = 0) => {
      const { p } = m.caret, end = m.para.chars.length;
      if (!phone.cdp) return ops.usuń(p, o, p, end);
      await phone.late(true);
      await phone.select(p, o, p, end);
      await phone.cdp.send("Input.imeSetComposition", { text: "g", selectionStart: 1, selectionEnd: 1 });
      await phone.cdp.send("Input.imeSetComposition", { text: "", selectionStart: 0, selectionEnd: 0 });
      await phone.late(false);
      const [first] = m.para.chars.splice(o);
      m.caret.o = o;
      if (o) m.cur = first.f; // skasowane do zera: przyciski zostają, jakie były
      done();
    },
    enter: async () => { await page.keyboard.press("Enter"); m.enter(); done(); },
    format: async (name, finger) => { const k = TOGGLE[name]; m.cur = { ...m.cur, [k]: !m.cur[k] }; m.redo = []; await phone.toggle(name, m.cur[k], finger); },
    stuknij: async (p, o) => {
      const old = J(m.caret);
      if (!(await phone.tapAt(p, o))) return;
      const { caret } = await phone.look();
      if (J(caret) === old && caret.p !== p) return; // brzeg komórki: tam łapie się krawędź kolumny
      if (caret.p !== p) fail(`stuknięcie trafiło w ${J(caret)}`);
      m.caret = caret;
      m.cur = J(caret) === old ? null : m.at(); // w to samo miejsce: włączony format może zostać
    },
    przerwa: () => page.evaluate(() => { docCanvasEl.dispatchEvent(new PointerEvent("pointerdown")); }), // następne pisanie to osobny krok Cofnij
    cofnij: async (exact) => { if (!(await phone.look()).undo) { if (exact != null) fail("Cofnij jest nieczynne"); return; } m.redo.push(m.snap()); await page.evaluate(() => dwbUndo.undo()); await afterUndo(null, exact); },
    ponów: async () => { if (!m.redo.length) return; const want = m.redo.pop(); if (!(await phone.look()).redo) fail("Ponów jest nieczynne"); await page.evaluate(() => dwbUndo.redo()); await afterUndo(want); },
    zapis: checkFile,
    jest: (k = "") => { if (key(m.cur) !== k) fail(`przyciski pokazują „${key(m.cur)}”, ma być „${k}”`); },
  };
  for (let n = 0, step; (step = nextStep(m, n)); n++) {
    const [name, ...args] = step;
    log.push([name, ...args].join(":"));
    await ops[name](...args);
    if (process.env.TRACE) console.log(log.at(-1).padEnd(16), await page.evaluate((i) => `${collectPreviewParagraphElements(docPreviewHost())[i]?.innerHTML}  ${JSON.stringify(activeTypingStyle)}`, m.caret.p));
    await check(`po „${name}”`);
  }
  await checkFile();
  if (phone.errors.length) fail(`błędy strony: ${phone.errors.splice(0).join("; ")}`);
  return log.length;
}

// [cofnij:tekst] wymaga tego tekstu w akapicie z kursorem.
// Zapis skrócony: „B”, „I”, „kolor”… przełącza format („B!” palcem na pasku); „<3” trzy razy Backspace; [krok:arg]; reszta to tekst („_” = spacja)
function script(text) {
  const steps = text.split(" ").map((part) => {
    if (/^\[.*\]$/s.test(part)) { const [n, ...a] = part.slice(1, -1).split(":"); return [n, ...a.map((x) => (/^\d+$/.test(x) ? +x : x))]; }
    if (TOGGLE[part.replace("!", "")]) return ["format", part.replace("!", ""), part.endsWith("!")];
    if (part[0] === "<") return ["kasuj", +part.slice(1) || 1];
    return ["pisz", part.replace(/_/g, " ")];
  });
  return (_, n) => steps[n];
}

const PLACES = [["nowy dokument", 0, true], ["pusty akapit", EMPTY], ["punkt listy", LIST], ["komórka", CELL]];
const EACH = Object.keys(TOGGLE);
const CASES = [
  ...PLACES.flatMap(([place, p, blank], n) => [
    ["nagranie 1: skasowanie wszystkich liter", "B! H4h <1 <1 <1 J B! h"],
    ["nagranie 2: B wyłączone przed skasowaniem", "B! J B! <1 J ala B! <4 K"],
    ["B w pustym akapicie w obie strony", "B Ala <3 B x <1 B y B z"],
    ["każdy format: skasowane wszystko", EACH.map((k, i) => `${k} ab <2 c ${k} d [${(i + n) % 2 ? "zaraz" : "wszystko"}]`).join(" ")], // każdy format w obu odmianach
    ["każdy format: wyłączony przed skasowaniem", EACH.map((k) => `${k} a ${k} <1 b <1`).join(" ")],
    ["wszystkie formaty naraz", `${EACH.join(" ")} Ala_ma <6 k [wszystko] x ${EACH.join(" ")} y <2 z`],
  ].map(([name, s]) => [`${name}, ${place}`, p, blank, s])),
  ["przytrzymany Backspace, nowy dokument", 0, true, "B Ala_ma <12 kot <9 B x"],
  ["przytrzymany Backspace w świeżym dokumencie", 0, true, "<2 ab"],
  ["przytrzymany Backspace, komórka", CELL, false, "B Ala_ma <12 kot <9 B x"],
  ["format nie idzie do innego akapitu", EMPTY, false, `B Ala <3 [stuknij:${PLAIN}:7] x [stuknij:${EMPTY}:0] y`],
  ["kolejny akapit, Enter po skasowaniu", PLAIN, false, "[enter] B Ala <3 [enter] kot <3 B x"],
  ["sklejenie z poprzednim: format poprzedniego", PLAIN, false, "[enter] B Ala <4 x"],
  ["skasowana litera w innym formacie niż sąsiad", PLAIN, false, "B X <1 y <2 z I B k <1 l"],
  ["kawałki z różnym formatem skasowane po literze", 0, true, "bk B do krój to <6 x <1 y"],
  ["gruby tekst z pliku", BOLD, false, "<5 x [wszystko] y B <1 z"],
  ["całe słowo skasowane w trakcie składania", BOLD, false, "[składane] xy B z"],
  ["Cofnij i Ponów po skasowaniu", EMPTY, false, "B Ala [przerwa] <3 [przerwa] kot [cofnij:] [cofnij:Ala] [ponów] [ponów] x"],
  ["Cofnij po skasowaniu zaznaczonego: jeden krok", EMPTY, false, "B Ala [przerwa] [wszystko] [cofnij:Ala] [cofnij:] b"],
  ["skasowane składane słowo za zwykłym tekstem", PLAIN, false, "_ B gruby [składane:8] Z B y"],
  ["B wyłączone, składane słowo skasowane do zera", EMPTY, false, "B I gruby B [składane] x"],
  ["wycięty gruby akapit nad zwykłym", PLAIN, false, "[enter] B gruby [enter] B zwykły [wytnij:2:0:2:5] x"],
  ["wycięty jedyny akapit", 0, true, "B Ala [wytnij:0:0:0:3] x B y"],
  ["dwa akapity: gruby od początku i od środka", BOLD, false, `[usuń:${BOLD}:0:${BOLD + 1}:2] x [cofnij] [usuń:${BOLD}:2:${BOLD + 1}:2] y`],
  ["dwie komórki: pusta i gruba", CELL, false, `[stuknij:${CELL + 1}:9] [wszystko] B gruby [usuń:${CELL}:0:${CELL + 1}:3] x`],
  ["dwie komórki: gruba i zwykła", CELL, false, `B gruby [usuń:${CELL}:1:${CELL + 1}:3] x`],
  ...PLACES.map(([place, p, blank]) => [`kilka wierszy po skasowaniu, ${place}`, p, blank, "B I U Ala <3 [wklej:raz\ndwa\ntrzy] x B y [zapis] [cofnij] B z"]),
  ["kilka wierszy w środku i na końcu grubego", BOLD, false, `[wklej:raz\ndwa] x [stuknij:${BOLD}:2] kolor krój [wklej:jeden\n\ntrzy] y`],
  ["kilka wierszy po wyłączeniu B i koloru", PLAIN, false, "_ B kolor tło ab B kolor tło [wklej:raz\ndwa] x"],
  // wzorzec: tools/word-oracle/probe-enter-format.js (prawdziwy Word)
  ...[["pusty akapit", EMPTY], ["punkt listy", LIST], ["komórka", CELL]].map(([place, p]) => [`format opróżnionego akapitu po powrocie, ${place}`, p, false, `B I Ala <3 [stuknij:${PLAIN}:7] x [stuknij:${p}:0] [jest:bi] y [wszystko] [stuknij:${PLAIN}:7] [stuknij:${p}:0] B [stuknij:${PLAIN}:7] [stuknij:${p}:0] [jest:i] z`]),
  ["każdy format w pustym akapicie po powrocie", EMPTY, false, `${EACH.join(" ")} [stuknij:${PLAIN}:7] x [stuknij:${EMPTY}:0] y [jest:biusrhgz]`],
  ["Cofnij zdejmuje format ze znaku akapitu", EMPTY, false, `B [cofnij:] [stuknij:${PLAIN}:7] [stuknij:${EMPTY}:0] [jest] x`],
  ["włączony format przechodzi przez Enter i zostaje po powrocie", PLAIN, false, `_ B I gruby [enter] [stuknij:${EMPTY}:0] a [stuknij:${PLAIN + 1}:0] [jest:bi] y [enter] [enter] [stuknij:${EMPTY}:0] [stuknij:${PLAIN + 3}:0] [jest:bi] z`],
  ["Enter po grubym tekście z pliku: dalej zwykły", BOLD, false, `[enter] [jest] x <1 [stuknij:${EMPTY}:0] a [stuknij:${BOLD + 1}:0] [jest] y`],
  ["Enter po grubym tekście i grubym znaku akapitu", MARK, false, `[enter] [jest:b] x <1 [stuknij:${EMPTY}:0] a [stuknij:${MARK + 1}:0] [jest:b] y`],
  ["B wyłączone przed Enterem", MARK, false, `B [enter] [jest] [stuknij:${EMPTY}:0] a [stuknij:${MARK + 1}:0] [jest] y`],
  ["opróżniony gruby tekst z pliku po powrocie", BOLD, false, `<5 x <1 [stuknij:${EMPTY}:0] a [stuknij:${BOLD}:0] [jest] y`],
  ["opróżniony tekst z grubym znakiem akapitu po powrocie", MARK, false, `<4 x <1 [stuknij:${EMPTY}:0] a [stuknij:${MARK}:0] [jest:b] y`],
  ["koniec linku: pisanie", LINK, false, `[stuknij:${LINK}:13] ab B c <1 [zapis] d`],
  ["koniec linku: B i pisanie", LINK, false, `[stuknij:${LINK}:13] B ab B c`],
  ["koniec linku: wklejenie bez B", LINK, false, `[stuknij:${LINK}:13] [wklej:raz] x`],
  ["koniec linku: B i wklejenie", LINK, false, `[stuknij:${LINK}:13] B [wklej:raz] x B y`],
  ["koniec linku: B i kilka wierszy", LINK, false, `[stuknij:${LINK}:13] B [wklej:raz\ndwa] x [cofnij] z`],
  ["koniec linku: Enter, Backspace, pisanie", LINK, false, `[stuknij:${LINK}:13] [enter] ab <3 c`],
  ["link: środek i początek", LINK, false, `[stuknij:${LINK}:10] x [stuknij:${LINK}:7] B y`],
  ["link: skasowany koniec i cały", LINK, false, `[stuknij:${LINK}:13] <2 x <1 [usuń:${LINK}:7:${LINK}:11] y`],
  ...PLACES.map(([place, p, blank]) => [`wklejenie po skasowaniu, ${place}`, p, blank, "B Ala <3 [wklej:wklejony] x I [wklej:raz] [wszystko] [wklej:dwa] B [wklej:3]"]),
];

// ── losowanie ──
function randomSteps(seed) {
  const R = mulberry(seed * 7919);
  const pick = (l) => l[Math.floor(R() * l.length)];
  const weigh = (o) => { const e = Object.entries(o); let x = R() * e.reduce((s, [, w]) => s + w, 0); return e.find(([, w]) => (x -= w) < 0)[0]; };
  const start = pick([EMPTY, EMPTY, PLAIN, LIST, CELL, BOLD, LINK, MARK]);
  return [start, false, (m, n) => {
    if (n >= STEPS) return null;
    const { chars, list, made } = m.para, at = m.caret.o;
    const inWord = /\S/.test(chars[at - 1]?.c || " ") && /\S/.test(chars[at]?.c || " "); // „B” w środku słowa formatuje całe słowo (osobna funkcja)
    // po spacji tuż przed słowem w innym formacie litera wchodzi formatem sprzed spacji, a przycisk pokazuje format słowa (tak samo przed tą zmianą)
    const [b, a] = [chars[at - 1], chars[at]];
    if (b && a && /\s/.test(b.c) && /\S/.test(a.c) && key(b.f) !== key(a.f)) return ["stuknij", m.caret.p, chars.length];
    const op = weigh({
      pisz: 30, spacja: 8, format: inWord ? 0 : 22, kasuj: at || (made && !list) ? 12 : 0, doPusta: at && at === chars.length ? 10 : 0,
      wszystko: chars.length ? 1 : 0, zaraz: chars.length ? 1 : 0, usuń: 5, wytnij: 3, wklej: inWord ? 0 : 3, enter: chars.length && at === chars.length ? 4 : 0, stuknij: 5, przerwa: 3, cofnij: 4, ponów: m.redo.length ? 14 : 0, zapis: 2,
    });
    if (op === "pisz") return [op, R() < 0.5 ? pick(WORDS) : pick(WORDS)[0]];
    if (op === "spacja") return ["pisz", " "];
    if (op === "doPusta") return ["kasuj", at];
    if (op === "format") return [op, R() < 0.5 || m.inLink() ? "B" : pick(EACH)]; // podkreślenia linku nie da się zdjąć literze w środku
    if (op === "stuknij") { const p = R() < 0.4 ? m.caret.p : Math.floor(R() * m.paras.length); return [op, p, Math.floor(R() * (m.paras[p].chars.length + 1))]; }
    // podgląd pliku rysuje podkreślenie razem z przekreśleniem jako samo podkreślenie (docx-preview), więc kilka wierszy bez tej pary
    if (op === "wklej") return [op, R() < 0.6 || (m.cur?.u && m.cur.s) ? pick(WORDS) : `${pick(WORDS)}\n${pick(WORDS)}${R() < 0.3 ? "\n\n" : "\n"}${pick(WORDS)}`];
    if (op === "usuń" || op === "wytnij") {
      const p1 = Math.floor(R() * m.paras.length), len = (p) => m.paras[p].chars.length;
      let p2 = R() < 0.4 ? p1 : Math.min(m.paras.length - 1, p1 + 1 + Math.floor(R() * 2));
      if (!!m.paras[p1].cell !== !!m.paras[p2].cell) p2 = p1; // część tabeli z tekstem obok: apka odmawia
      const o1 = R() < 0.4 ? 0 : Math.floor(R() * (len(p1) + 1)), o2 = R() < 0.4 ? len(p2) : Math.floor(R() * (len(p2) + 1));
      return p1 === p2 && o1 >= o2 ? ["przerwa"] : [op, p1, o1, p2, o2];
    }
    return [op];
  }];
}

const t0 = Date.now();
const bad = [];
let steps = 0, total = 0;
await Promise.all(ENGINES.map(async (engine) => {
  const jobs = [
    ...(ONLY === "los" ? [] : CASES.map(([name, p, blank, s]) => [name, () => [p, blank, script(s)]])),
    ...(ONLY === "zdania" ? [] : seeds.map((seed) => [`ziarno ${seed}`, () => randomSteps(seed)])),
  ];
  total += jobs.length;
  await Promise.all(Array.from({ length: WORKERS }, async (_, w) => {
    let phone = await openPhone(engine, w % 2); // co druga karta: komputer
    for (let job; (job = jobs.shift());) {
      const [name, make] = job;
      try { const n = await play(phone, ...make()); steps += n; } catch (e) {
        bad.push(`${engine}, ${name}: ${e instanceof Mismatch ? e.message : e.stack || e}`);
        phone.errors.length = 0;
        if (!(e instanceof Mismatch)) { await phone.browser.close(); phone = await openPhone(engine, w % 2); }
      }
    }
    await phone.browser.close();
  }));
}));
if (bad.length) console.log(bad.map((b) => `FAIL ${b}`).join("\n"));
console.log(`${total - bad.length} z ${total} przebiegów dobrze (${ENGINES.join(", ")}), kroków w dobrych: ${steps}, ${Math.round((Date.now() - t0) / 1000)} s`);
if (bad.length) process.exit(1);
