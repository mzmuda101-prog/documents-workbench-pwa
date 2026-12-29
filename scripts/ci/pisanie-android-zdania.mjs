// Całe zdania z klawiatury Androida: model klawiatury (prawdziwa kompozycja przez CDP) + niezależny wzorzec dokumentu.
// Po każdym kroku ekran, a na końcu (i przy „zapis”) plik muszą mieć dokładnie te litery i ten format, co wzorzec.
// Najpierw zdania ustalone, potem losowe z ziarnem. Dłużej: SEEDS=1-200 STEPS=60 node scripts/ci/pisanie-android-zdania.mjs
// Jedna sekwencja: SEEDS=17 ONLY=los; ONLY=zdania puszcza tylko ustalone.
import { createRequire } from "node:module";
import fs from "node:fs";
import path from "node:path";

const { createTestPage, bootApp, loadDocxFile } = createRequire(import.meta.url)("../docx-test-helpers.js");
const UA = "Mozilla/5.0 (Linux; Android 12; SM-A515F) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/140.0.0.0 Mobile Safari/537.36";
const PHONE = [{ width: 390, height: 844 }, { context: { isMobile: true, hasTouch: true, deviceScaleFactor: 2, userAgent: UA } }];
const seeds = (process.env.SEEDS || "1-32").split(",").flatMap((s) => { const [a, b = a] = s.split("-").map(Number); return Array.from({ length: b - a + 1 }, (_, i) => a + i); });
const STEPS = +(process.env.STEPS || 36);
const WORKERS = +(process.env.WORKERS || 4);
const ONLY = process.env.ONLY || "";

// ── dokument: format litery to { b, i, u, r (czerwony), s (rozmiar w pt, 0 = zwykły) } ──
const N = { b: false, i: false, u: false, r: false, a: false, s: 0 }; // a: litera w linku
const key = (f) => ["b", "i", "u", "r", "a"].filter((k) => f[k]).join("") + (f.s || "");
const START = [
  { runs: [["abc def ghi", N]] },
  { runs: [["zwykły ", N], ["gruby", { ...N, b: true }], [" koniec", N]] },
  { runs: [] },
  { runs: [], cell: true },
  { runs: [["w komórce", N]], cell: true },
  { runs: [["punkt listy", N]], list: true },
  { runs: [], rpr: { ...N, s: 18 } },
  { runs: [["pod kreską", { ...N, u: true }]] },
  { runs: [["ostatni akapit", N]] },
  { runs: [["Zobacz ", N], ["strona", { ...N, u: true, a: true }]] }, // zawsze ostatni: losowanie go omija
];
const [PLAIN, MIX, EMPTY, CELL, , LIST, BIG, UNDER, , LINK] = START.keys();
const PLACES = [["pusty akapit", EMPTY, 0], ["początek", PLAIN, 0], ["środek", PLAIN, 4], ["koniec", PLAIN, 11], ["komórka", CELL, 0], ["lista", LIST, 11], ["za pogrubieniem", MIX, 12], ["pusty z rozmiarem", BIG, 0], ["podkreślone", UNDER, 10]];
const rprXml = (f) => `${f.b ? "<w:b/>" : ""}${f.i ? "<w:i/>" : ""}${f.r ? '<w:color w:val="C00000"/>' : ""}${f.s ? `<w:sz w:val="${f.s * 2}"/>` : ""}${f.u ? '<w:u w:val="single"/>' : ""}`;
const pXml = ({ runs, rpr }) => `<w:p>${rpr ? `<w:pPr><w:rPr>${rprXml(rpr)}</w:rPr></w:pPr>` : ""}${runs.map(([t, f]) => { const r = `<w:r><w:rPr>${rprXml(f)}</w:rPr><w:t xml:space="preserve">${t}</w:t></w:r>`; return f.a ? `<w:hyperlink w:anchor="cel">${r}</w:hyperlink>` : r; }).join("")}</w:p>`;
const cells = START.filter((p) => p.cell).map((p) => `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${pXml(p)}</w:tc>`).join("");
const BODY = START.map((p, i) => (p.cell ? (START[i - 1].cell ? "" : `<w:tbl><w:tblPr><w:tblW w:w="8000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid><w:tr>${cells}</w:tr></w:tbl>`) : pXml(p))).join("");

// ── wzorzec: co powinno być w dokumencie (nie zagląda do kodu apki) ──
const WS = /\s/;
const LETTER = /[\p{L}\p{N}_'’-]/u;
class Model {
  constructor(p, o) {
    this.paras = START.map(({ runs, rpr, list }) => ({ chars: runs.flatMap(([t, f]) => [...t].map((c) => ({ c, f }))), rpr: [rpr || N], list }));
    this.caret = { p, o };
    this.typing = null; // format włączony dla dalszego pisania, np. { b: true }
    this.word = null; // składane słowo: { start, len }
    this.gone = null; // formaty znaku skasowanego przed chwilą (albo sprzed Entera): Chromium daje je czasem następnej literze
    this.past = [this.snap()];
    this.redo = [];
  }
  get para() { return this.paras[this.caret.p]; }
  snap() { return this.paras.map((p) => ({ ...p, chars: p.chars.map((x) => ({ ...x })) })); }
  text(i = this.caret.p) { return this.paras[i].chars.map((x) => x.c).join(""); }
  wordText() { return this.word ? this.text().slice(this.word.start, this.word.start + this.word.len) : ""; }
  static show(paras) { return paras.map(({ chars }) => { const out = []; for (const { c, f } of chars) { const k = key(f); if (out.length && out.at(-1)[1] === k) out.at(-1)[0] += c; else out.push([c, k]); } return out; }); }
  // Format następnej litery. Kilka wyników tylko tam, gdzie kursor stoi na styku dwóch formatów (spacja | słowo)
  // albo w opróżnionym akapicie i nic nie włączono: wtedy decyduje przeglądarka, jak przed tą zmianą.
  next() {
    const { chars, rpr } = this.para;
    const before = chars[this.caret.o - 1], after = chars[this.caret.o];
    if (before?.f.a && !after?.f.a) return [{ ...N, ...this.typing }]; // za linkiem pisze się poza nim
    let set = before ? before.alt || [before.f] : after ? [after.f] : rpr;
    if (before && after && WS.test(before.c) && !WS.test(after.c)) set = [after.f, ...set];
    if (this.gone) set = [...set, ...this.gone];
    // na styku każda cecha bywa wzięta z innej strony, jak przed tą zmianą z klawiatury komputera
    if (set.length > 1) set = Object.keys(N).reduce((all, k) => all.flatMap((f) => [...new Set(set.map((g) => g[k]))].map((v) => ({ ...f, [k]: v }))), [set[0]]);
    if (this.typing) set = set.map((f) => ({ ...f, ...this.typing }));
    return set.filter((f, i) => set.findIndex((g) => key(g) === key(f)) === i);
  }
  put(c) { const set = this.next(); this.para.chars.splice(this.caret.o, 0, { c, f: set[0], ...(this.typing && set[1] ? { alt: set } : {}) }); this.caret.o++; this.gone = null; }
  // Słowo z włączonym formatem na styku formatów: włączony format ma zawsze, resztę cech apka bierze z jednej ze stron
  settle(shown, paras = this.paras) {
    for (const [i, p] of paras.entries()) {
      const keys = shown[i]?.flatMap(([t, k]) => [...t].map(() => k)) || [];
      p.chars.forEach((x, n) => { if (x.alt) { x.f = x.alt.find((f) => key(f) === keys[n]) || x.f; delete x.alt; } });
    }
  }
  setWord(text) { // klawiatura podaje zawsze całe słowo: litery na starych miejscach trzymają format
    this.word ||= { start: this.caret.o, len: 0 };
    const { start, len } = this.word;
    const kept = this.para.chars.splice(start, len).slice(0, text.length);
    this.para.chars.splice(start, 0, ...kept.map((x, i) => ({ ...x, c: text[i] })));
    this.caret.o = start + kept.length;
    for (const c of [...text].slice(kept.length)) this.put(c);
    this.word.len = text.length;
  }
  backspace() {
    const [gone] = this.para.chars.splice(--this.caret.o, 1);
    if (!this.para.chars.length) this.para.rpr = [...this.para.rpr, gone.f];
    else this.typing = null; // format przełączony przed skasowaniem ostatniej litery akapitu zostaje (pisanie-format.mjs)
    this.gone = [gone.f];
  }
  enter() {
    const { p, o } = this.caret;
    const old = this.para, typing = this.typing;
    const from = [...(this.gone || []), ...old.rpr, N]; // co nowy akapit dziedziczy, zależy od miejsca kursora, jak przed tą zmianą
    this.typing = this.gone = null;
    const near = this.next();
    from.unshift(...near);
    this.typing = typing;
    const rest = old.chars.splice(o);
    if (!old.chars.length) old.rpr = [...old.rpr, ...from];
    this.paras.splice(p + 1, 0, { chars: rest, rpr: from, list: old.list, made: true });
    this.caret = { p: p + 1, o: 0 };
    if (rest.length) this.gone = near; // pierwsza litera za Enterem w środku tekstu: format sprzed Entera albo tekstu za nim
  }
}

const mulberry = (a) => () => { a = (a + 0x6d2b79f5) | 0; let t = Math.imul(a ^ (a >>> 15), 1 | a); t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t; return ((t ^ (t >>> 14)) >>> 0) / 4294967296; };
const WORDS = ["Ala", "ma", "kota", "i", "psa", "dom", "żółw", "wieś", "a", "jutro", "koń", "raz", "łąka", "to", "zegar", "u", "babci", "kawa"];
const FMT = { B: ["b", "bold", "fmtBold"], I: ["i", "italic", "fmtItalic"], U: ["u", "underline", "fmtUnderline"] };

// ── przeglądarka + klawiatura ──
async function openPhone(file) {
  const { browser, page, errors } = await createTestPage(...PHONE);
  await bootApp(page);
  if (!fs.existsSync(file)) {
    const b64 = await page.evaluate(async (body) => {
      await ensureDocLibs(false);
      const zip = await JSZip.loadAsync(await (await fetch("docs/samples/notes-sample.docx")).arrayBuffer());
      const doc = await zip.file("word/document.xml").async("string");
      zip.file("word/document.xml", doc.replace(/(<w:body>)[\s\S]*(<w:sectPr>)/, `$1${body}$2`));
      return zip.generateAsync({ type: "base64" });
    }, BODY);
    fs.mkdirSync(path.dirname(file), { recursive: true });
    fs.writeFileSync(file, Buffer.from(b64, "base64"));
  }
  const cdp = await page.context().newCDPSession(page);
  const frame = () => page.evaluate(() => new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(() => r()))));
  const idle = () => page.waitForFunction(() => document.getElementById("loadingOverlay")?.classList.contains("hidden") && !inlineLocksPending && !inlineStructuralPending && !typingHeld() && !dwbUndo.isBusy(), null, { timeout: 20000 });
  await loadDocxFile(page, file);
  await page.evaluate(() => appFrame.setReadOnly(false));
  await page.waitForSelector(".docx-edit-root .docx-editable-p");
  await idle();
  await page.evaluate(async (i) => { await applyDocumentEdit({ op: "list", indices: [i], kind: "bullet", toggle: false }); window.__plik = originalFileBytes; }, LIST);
  await idle();
  const k229 = (extra = {}) => cdp.send("Input.dispatchKeyEvent", { type: "rawKeyDown", windowsVirtualKeyCode: 229, key: "Unidentified", ...extra });
  const quiet = (on) => page.evaluate((on) => { window.__cicho ||= (e) => e.stopImmediatePropagation(); window[on ? "addEventListener" : "removeEventListener"]("selectionchange", window.__cicho, true); if (!on) document.dispatchEvent(new Event("selectionchange")); }, on);
  let tapped = 0;
  return {
    browser, page, errors, frame, idle, k229,
    reset: async (p, o) => {
      await page.evaluate(async () => { pendingDocEdits = []; await reloadFromBytes(window.__plik); document.dispatchEvent(new CustomEvent("dwb:doc-replaced")); window.setDirtyState(false); });
      await idle();
      await page.evaluate(([p, o]) => placeCaret(collectPreviewParagraphElements(docPreviewHost())[p], o), [p, o]);
      await frame();
    },
    compose: (text) => cdp.send("Input.imeSetComposition", { text, selectionStart: text.length, selectionEnd: text.length }),
    insert: (text) => cdp.send("Input.insertText", { text }),
    // Klawiatura bierze do składania słowo, które już stoi przed kursorem (setComposingRegion): strona nie widzi zaznaczenia
    recompose: async (len, text) => {
      await quiet(true);
      await k229();
      await page.evaluate((n) => { for (let i = 0; i < n; i++) getSelection().modify("extend", "backward", "character"); const { anchorNode: a, anchorOffset: x, focusNode: f, focusOffset: y } = getSelection(); getSelection().setBaseAndExtent(f, y, a, x); }, len);
      await cdp.send("Input.imeSetComposition", { text, selectionStart: text.length, selectionEnd: text.length });
      await quiet(false);
    },
    // Kasowanie z klawiatury Androida: zaznaczenie znaku i skasowanie w jednym kroku
    backspace: async () => {
      await quiet(true);
      await k229();
      await page.evaluate(() => getSelection().modify("extend", "backward", "character"));
      await k229({ commands: ["deleteBackward"] });
      await quiet(false);
    },
    // Koniec składania na życzenie klawiatury (finishComposingText): „compositionend”, tekst i kursor bez zmian. CDP tego nie
    // umie, więc robi to utrata fokusu, której strona nie widzi (seen: klawiatura naprawdę schowana, strona widzi fokus)
    finish: (seen = false) => page.evaluate((seen) => {
      const hush = (e) => e.stopImmediatePropagation(), types = ["blur", "focus", "focusin", "focusout"];
      if (!seen) types.forEach((t) => window.addEventListener(t, hush, true));
      const a = /** @type {HTMLElement} */ (document.activeElement);
      a.blur(); a.focus({ preventScroll: true });
      types.forEach((t) => window.removeEventListener(t, hush, true));
    }, seen),
    tapAt: async (p, o) => { // palcem tuż przed znakiem o numerze o
      const spot = await page.evaluate(([p, o]) => {
        const el = collectPreviewParagraphElements(docPreviewHost())[p];
        el.scrollIntoView({ block: "center" });
        const at = o < el.textContent.length ? resolveTextPosition(el, o + 1) : null;
        const r = document.createRange();
        if (at) { r.setStart(at.node, at.offset - 1); r.setEnd(at.node, at.offset); } else r.selectNodeContents(el);
        const b = at ? r.getBoundingClientRect() : [...r.getClientRects()].at(-1) || el.getBoundingClientRect();
        const x = at ? b.left + 0.5 : el.textContent ? b.right + 6 : b.left + 4, y = b.top + b.height / 2;
        return document.elementFromPoint(x, y)?.closest(".docx-edit-root") ? [x, y] : null;
      }, [p, o]);
      if (!spot) return false;
      await page.waitForTimeout(Math.max(0, tapped + 600 - Date.now())); // dwa szybkie stuknięcia zaznaczają słowo
      await page.touchscreen.tap(...spot);
      tapped = Date.now();
      await page.waitForTimeout(30);
      return true;
    },
    // „B” palcem na pasku telefonu; gdy paska nie widać, ta sama funkcja co pod przyciskiem
    toggle: async (command, finger) => {
      const at = finger && await page.evaluate((id) => {
        const label = document.getElementById(id)?.getAttribute("aria-label")?.slice(0, 7) || "?";
        const b = [...document.querySelectorAll("button")].find((x) => { const r = x.getBoundingClientRect(); return r.width > 5 && (x.getAttribute("aria-label") || "").startsWith(label) && x.contains(document.elementFromPoint(r.x + r.width / 2, r.y + r.height / 2)); });
        const r = b?.getBoundingClientRect();
        return r ? [r.x + r.width / 2, r.y + r.height / 2] : null;
      }, Object.values(FMT).find((f) => f[1] === command)[2]);
      if (at) await page.touchscreen.tap(...at); else await page.evaluate((c) => execInlineFormat(c), command);
      return !!at;
    },
    // Ekran: akapity jako [tekst, format], kursor (numer akapitu, znak), zapalone przyciski, układ, którego „B” nie rusza
    look: () => page.evaluate(() => {
      const ps = collectPreviewParagraphElements(docPreviewHost());
      const s = getSelection();
      const paras = ps.map((p) => {
        const out = [];
        const w = document.createTreeWalker(p, NodeFilter.SHOW_TEXT);
        for (let n = w.nextNode(); n; n = w.nextNode()) {
          if (!n.data) continue;
          const cs = getComputedStyle(n.parentElement);
          let u = false;
          for (let a = n.parentElement; a && a !== p; a = a.parentElement) if (/underline/.test(getComputedStyle(a).textDecorationLine)) u = true;
          const size = Math.round(parseFloat(cs.fontSize) * 0.75);
          const k = `${+cs.fontWeight >= 600 ? "b" : ""}${cs.fontStyle === "italic" ? "i" : ""}${u ? "u" : ""}${cs.color === "rgb(192, 0, 0)" ? "r" : ""}${n.parentElement.closest("a[href]") ? "a" : ""}${[18, 20, 24].includes(size) ? size : ""}`;
          if (out.length && out.at(-1)[1] === k) out.at(-1)[0] += n.data; else out.push([n.data, k]);
        }
        return out;
      });
      const p = ps.findIndex((x) => s.anchorNode && x.contains(s.anchorNode));
      let o = -1;
      if (p >= 0) { const r = document.createRange(); r.setStart(ps[p], 0); r.setEnd(s.anchorNode, s.anchorOffset); o = r.toString().length; }
      const on = (id) => document.getElementById(id).classList.contains("is-on");
      return {
        paras, caret: { p, o, range: !s.isCollapsed }, on: { b: on("fmtBold"), i: on("fmtItalic"), u: on("fmtUnderline") },
        undo: !document.getElementById("undoBtn").disabled, redo: !document.getElementById("redoBtn").disabled,
        // znak PUSTEGO akapitu ma pamiętać włączony format (atrybut, jak w Wordzie); węzły i tekst pod klawiaturą zostają nietknięte
        still: JSON.stringify([ps.map((p) => p.textContent.replace(/\uFEFF/g, "") && p.dataset.dwbParaRpr), docPreviewHost().innerHTML.replace(/ data-dwb-para-rpr="[^"]*"/g, ""), docCanvasEl.scrollTop, docCanvasEl.scrollLeft, scrollY, getDocZoom(), document.activeElement.className]),
      };
    }),
    saved: () => page.evaluate(async () => {
      const x = new DOMParser().parseFromString(await getDocumentXmlString(await buildDocumentForSave()), "application/xml");
      const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
      return [...x.getElementsByTagNameNS(W, "p")].map((p) => {
        const out = [];
        for (const r of p.getElementsByTagNameNS(W, "r")) {
          const val = (t) => { const e = r.getElementsByTagNameNS(W, t)[0]; return e ? e.getAttributeNS(W, "val") || "1" : ""; };
          const on = (t) => !["", "0", "false", "none"].includes(val(t));
          const text = [...r.childNodes].map((n) => (n.localName === "t" ? n.textContent : n.localName === "rPr" ? "" : `<${n.localName}>`)).join("");
          if (!text) continue;
          const k = `${on("b") ? "b" : ""}${on("i") ? "i" : ""}${on("u") ? "u" : ""}${val("color") === "C00000" ? "r" : ""}${r.closest("hyperlink") ? "a" : ""}${["36", "40", "48"].includes(val("sz")) ? val("sz") / 2 : ""}`;
          if (out.length && out.at(-1)[1] === k) out.at(-1)[0] += text; else out.push([text, k]);
        }
        return out;
      });
    }),
  };
}

// ── jeden przebieg: kroki → klawiatura i wzorzec → porównanie ──
class Mismatch extends Error {}
const J = JSON.stringify;
const diff = (want, got) => { const i = want.findIndex((w, n) => J(w) !== J(got[n])); return i < 0 ? `akapitów ${got.length}, ma być ${want.length}` : `akapit ${i}: jest ${J(got[i])}, ma być ${J(want[i])}`; };

async function play(phone, start, nextStep) {
  const m = new Model(...start);
  const log = [];
  let lazy = false; // wyłączony kolor i podkreślenie widać dopiero po złożeniu słowa (opis PR)
  await phone.reset(...start);
  const fail = (why) => { throw new Mismatch(`${why} | ${log.join(" ")}`); };
  // na styku formatów wzorzec przyjmuje to, co pokazał ekran, ale tylko z dozwolonych
  const typeWith = async (write) => {
    const set = m.next(), at = m.caret.o;
    write();
    if (set.length < 2) return;
    const shown = (await phone.look()).paras[m.caret.p]?.flatMap(([t, k]) => [...t].map(() => k)) || [];
    if (m.typing) return; // rozstrzygnie Model.settle po złożeniu słowa
    const f = set.find((x) => key(x) === shown[at]);
    if (f) for (let i = at; i < m.caret.o; i++) m.para.chars[i].f = f;
  };
  const check = async (what) => {
    await phone.idle(); await phone.frame();
    const s = await phone.look();
    const edge = m.word && m.para.chars.some((x) => x.alt);
    if (!m.word) m.settle(s.paras);
    const want = Model.show(m.paras);
    const got = (edge || lazy) && m.word ? s.paras.map((p, i) => (i === m.caret.p && p.map(([t]) => t).join("") === m.text() ? want[i] : p)) : s.paras;
    if (J(want) !== J(got)) fail(`${what}: ${diff(want, got)}`);
    if (s.caret.range || s.caret.p !== m.caret.p || s.caret.o !== m.caret.o) fail(`${what}: kursor ${J(s.caret)}, ma być ${J(m.caret)}`);
    const set = m.next();
    for (const k of ["b", "i", "u"]) if (!edge && set.every((f) => f[k] === set[0][k]) && s.on[k] !== set[0][k]) fail(`${what}: przycisk ${k} ${s.on[k] ? "zapalony" : "zgaszony"}, a następna litera ma być „${key(set[0]) || "zwykła"}”`);
  };
  const checkFile = async () => { const want = Model.show(m.paras), got = await phone.saved(); if (m.word && m.para.chars.some((x) => x.alt)) want[m.caret.p] = got[m.caret.p]; if (J(want) !== J(got)) fail(`plik: ${diff(want, got)}`); };
  const typed = () => { m.past.push(m.snap()); m.redo = []; };
  const setFormat = (props) => { m.typing = { ...m.typing, ...props }; m.redo = []; };
  // włączony format może po Cofnij i po stuknięciu w to samo miejsce zostać albo zniknąć, byle przycisk mówił prawdę o następnej literze
  const truth = async () => { if (!(await phone.page.evaluate(() => !!currentTypingStyle()))) m.typing = null; };
  const afterUndo = async (want) => {
    await phone.idle(); await phone.frame();
    const s = await phone.look();
    const copy = (snap) => snap.map((p) => ({ ...p, chars: p.chars.map((x) => ({ ...x })) }));
    const same = (snap) => { const c = copy(snap); m.settle(s.paras, c); return J(Model.show(c)) === J(s.paras); };
    const found = want ? (same(want) ? want : null) : m.past.findLast(same);
    if (!found) fail(want ? `Ponów: ${diff(Model.show(want), s.paras)}` : `Cofnij: takiego stanu nie było: ${J(s.paras[m.caret.p])}`);
    const had = m.para.chars.map((x) => x.f); // opróżniony akapit pamięta format skasowanego tekstu, jak przed tą zmianą
    m.paras = copy(found).map((p) => ({ ...p, rpr: [...p.rpr, N, { ...p.rpr[0], ...m.typing }, ...had] }));
    m.settle(s.paras);
    m.word = m.gone = null;
    if (s.caret.p < 0) fail("Cofnij / Ponów: kursor poza dokumentem");
    m.caret = { p: s.caret.p, o: s.caret.o };
    await truth();
  };
  const ops = {
    // litera: klawiatura wysyła zawsze całe dotychczasowe słowo
    litera: async (c) => { const w = m.wordText() + c; await phone.k229(); await phone.compose(w); await typeWith(() => m.setWord(w)); typed(); },
    wraca: async (c) => {
      let n = 0;
      while (n < m.caret.o && LETTER.test(m.para.chars[m.caret.o - 1 - n].c)) n++;
      const w = m.text().slice(m.caret.o - n, m.caret.o) + c;
      await phone.recompose(n, w);
      m.word = { start: m.caret.o - n, len: n };
      m.setWord(w);
      typed();
    },
    skróć: async () => { const w = m.wordText().slice(0, -1); await phone.k229(); await phone.compose(w); m.setWord(w); if (!w) m.word = null; typed(); },
    zatwierdź: async () => { await phone.insert(m.wordText()); m.word = null; },
    spacja: async () => { if (m.word) await ops.zatwierdź(); await phone.k229(); await phone.insert(" "); await typeWith(() => m.put(" ")); typed(); },
    podpowiedź: async (w) => {
      const first = m.word && m.para.chars[m.word.start]?.f; // zastąpione gotowe słowo bez włączonego formatu: całe w formacie pierwszej litery
      await phone.insert(w);
      m.setWord(w);
      if (first && !m.typing) for (let i = m.word.start; i < m.caret.o; i++) { const x = m.para.chars[i]; x.alt = [...(x.alt || [x.f]), first]; }
      m.word = null;
      typed();
    },
    paczka: async (c) => { // szybkie pisanie: słowo, spacja i następna litera bez czekania na stronę
      await Promise.all([phone.insert(m.wordText()), phone.k229(), phone.insert(" "), phone.k229(), phone.compose(c)]);
      m.word = null;
      await typeWith(() => m.put(" "));
      await typeWith(() => m.setWord(c));
      typed();
    },
    kasuj: async () => { await phone.backspace(); m.backspace(); typed(); },
    enter: async () => { if (m.word) await ops.zatwierdź(); await phone.page.keyboard.press("Enter"); m.enter(); typed(); },
    format: async (name, finger) => {
      const [k, command] = FMT[name];
      await phone.frame();
      const { still: before, on } = await phone.look();
      const set = m.next();
      setFormat({ [k]: !(set.every((f) => f[k] === set[0][k]) ? set[0] : on)[k] });
      lazy ||= m.typing.u === false;
      await phone.toggle(command, finger);
      await phone.frame();
      if ((await phone.look()).still !== before) fail(`„${name}” zmieniło dokument, fokus, przewinięcie albo powiększenie`);
    },
    kolor: async (on) => { setFormat({ r: on }); lazy ||= !on; await phone.page.evaluate((v) => composeUi.applyColor("color", v), on ? "C00000" : ""); },
    rozmiar: async (s) => { setFormat({ s }); await phone.page.evaluate((v) => applyFontSizePt(v), s); },
    stuknij: async (p, o) => {
      const old = { ...m.caret };
      if (!(await phone.tapAt(p, o))) { log.push("(poza ekranem)"); return; }
      await phone.frame();
      const hit = (await phone.look()).caret;
      if (hit.p !== p) fail(`stuknięcie trafiło w ${J(hit)}`);
      await phone.finish(); // klawiatura widzi kursor gdzie indziej i kończy słowo; z PUSTEGO akapitu Chromium przenosi go wtedy do następnego tekstu
      await phone.frame();
      const { caret } = await phone.look();
      if (m.text(p) && J(caret) !== J(hit)) fail(`koniec słowa przestawił kursor z ${J(hit)} na ${J(caret)}`);
      m.word = m.gone = null;
      m.caret = { p: caret.p, o: caret.o };
      if (caret.p !== old.p || caret.o !== old.o) m.typing = null; else await truth();
    },
    przerwa: () => phone.page.evaluate(() => { docCanvasEl.dispatchEvent(new PointerEvent("pointerdown")); }), // następne pisanie to osobny krok Cofnij
    // Cofnij wraca do KTÓREGOŚ wcześniejszego stanu, Ponów dokładnie do stanu sprzed Cofnij
    cofnij: async () => { if (!(await phone.look()).undo) return; m.redo.push(m.snap()); await phone.page.evaluate(() => dwbUndo.undo()); await afterUndo(null); },
    ponów: async () => { if (!m.redo.length) return; const want = m.redo.pop(); if (!(await phone.look()).redo) fail("Ponów jest nieczynne"); await phone.page.evaluate(() => dwbUndo.redo()); await afterUndo(want); },
    schowaj: async () => { await phone.finish(true); m.word = null; }, // klawiatura znika i wraca
    zapis: checkFile,
  };
  for (let n = 0, step; (step = nextStep(m, n)); n++) {
    const [name, ...args] = step;
    const fast = args.at(-1) === "szybko" && args.pop();
    log.push([name, ...args].join(":"));
    await ops[name](...args);
    if (process.env.TRACE) console.log(log.at(-1).padEnd(16), await phone.page.evaluate((i) => { const s = getSelection(); return `${collectPreviewParagraphElements(docPreviewHost())[i]?.innerHTML}   [${s.anchorNode?.nodeType === 3 ? JSON.stringify(s.anchorNode.data) : s.anchorNode?.nodeName}@${s.anchorOffset}] B=${JSON.stringify(activeTypingStyle)}`; }, m.caret.p));
    if (!fast) await check(`po „${name}”`);
  }
  if (m.word) { log.push("koniec"); await ops.zatwierdź(); }
  await check("na końcu");
  await checkFile();
  if (phone.errors.length) fail(`błędy strony: ${phone.errors.splice(0).join("; ")}`);
  return log.length;
}

// Zapis skrócony: „B” palcem; „Ala_” słowo i spacja osobno; „Ala+” słowo ze spacją razem; „Ala” bez spacji; [krok:arg]
function script(text) {
  const steps = [];
  for (const part of text.split(" ")) {
    if (/^\[.*\]$/.test(part)) { const [n, ...a] = part.slice(1, -1).split(":"); steps.push([n, ...a.map((x) => (/^\d+$/.test(x) ? +x : x))]); continue; }
    if (FMT[part]) { steps.push(["format", part, true]); continue; }
    const [, word, end] = /^(.*?)([_+]?)$/.exec(part);
    [...word].forEach((c) => steps.push(["litera", c]));
    if (end === "_") steps.push(["spacja"]); else if (end === "+") steps.push(["podpowiedź", `${word} `]);
  }
  return (_, n) => steps[n];
}

const SENTENCES = [
  ["B na pierwsze słowo", "B Ala_ B ma_ kota_ i_ psa_ domowego"],
  ["B wyłączone przed spacją", "B Ala B _ ma_ kota_ i_ psa"],
  ["B w środku zdania", "Ala_ ma_ B kota_ B i_ psa_ u_ babci"],
  ["B i I na zmianę, spacja razem ze słowem", "B Ala+ I ma+ B kota+ I i+ psa+ dom"],
  ["bez formatu", "Ala_ ma_ kota_ i_ psa"],
];
const CASES = [
  ...PLACES.flatMap(([place, p, o]) => SENTENCES.map(([name, s]) => [`${name}, ${place}`, p, o, s])),
  ["stuknięcie w początek tego samego akapitu w trakcie słowa", PLAIN, 11, `B xy [stuknij:${PLAIN}:0] Zz_ dalej`],
  ["stuknięcie w środek tego samego akapitu w trakcie słowa", PLAIN, 11, `B xy [stuknij:${PLAIN}:4] Zz_ dalej`],
  ["stuknięcie w inny akapit w trakcie słowa", EMPTY, 0, `B Ala [stuknij:${PLAIN}:11] xy_ z`],
  ["Cofnij do tekstu tej samej długości, potem nowe słowo", PLAIN, 11, "[kasuj] [kasuj] [przerwa] B xy [cofnij] [cofnij] [cofnij] q_ w"],
  ["Cofnij do tekstu tej samej długości, klawiatura kończy słowo", PLAIN, 11, "[kasuj] [kasuj] [przerwa] B xy [cofnij] [cofnij] [cofnij] [schowaj]"],
  ["Cofnij i Ponów w trakcie słowa, potem nowe słowo", PLAIN, 11, "B a_ [przerwa] bc [cofnij] [ponów] de_ f"],
  ["dwa razy Cofnij i Ponów w trakcie słowa", BIG, 0, "[spacja] I [kasuj] ą [cofnij] [ponów] [cofnij] [ponów] b_ c"],
  ["B w trakcie słowa tuż przed literą", PLAIN, 4, "xy B z_ Ala"],
  ["dopisanie do gotowego słowa", PLAIN, 11, "B [wraca:x] yz_ dalej"],
  ["dopisanie do linku na końcu akapitu", LINK, 13, "[wraca:X] [zapis] [zatwierdź] [zapis] _ dalej"],
  ["dopisanie do linku z włączonym B", LINK, 13, "B [wraca:X] [zatwierdź] [zapis]"],
  ["skasowana litera z wyłączonym podkreśleniem nie zabiera go sąsiadom", UNDER, 10, "U [wraca:ż] [skróć] _ U ma_ kota"],
  ["skasowana litera z wyłączonym B nie zabiera go słowu, w którym stoi", MIX, 9, "ab B c [skróć] d_ e"],
  ["skasowana litera po zmianie formatu nie zabiera rozmiaru reszcie słowa", EMPTY, 0, "[rozmiar:24] a B b [skróć] c_ d"],
  ["Cofnij nie powiększa zwykłego tekstu obok większego słowa", PLAIN, 0, "[rozmiar:24] o [przerwa] [enter] [cofnij] ó B [cofnij]"],
  ["Cofnij oddaje skasowaną literę razem z jej kolorem", MIX, 12, "r [kolor:x] a B [skróć] [podpowiedź:łąka] [przerwa] b [cofnij] [cofnij]"],
  ["podpowiedź zastępuje literę inną: reszta akapitu nie rośnie", UNDER, 10, "[rozmiar:24] ż I [enter] [cofnij] [rozmiar:20] a [podpowiedź:i]"],
  ["zapis w środku słowa", EMPTY, 0, "B Al [zapis] a_ B m [zapis] a_ kota"],
  ["Enter między zdaniami", PLAIN, 11, "[spacja] B Ala [enter] B ma_ kota [enter] i_ psa"],
];

// ── losowanie: to, co człowiek robi na telefonie ──
function randomSteps(seed) {
  const R = mulberry(seed * 7919);
  const pick = (l) => l[Math.floor(R() * l.length)];
  const weigh = (o) => { const e = Object.entries(o); let x = R() * e.reduce((s, [, w]) => s + w, 0); return e.find(([, w]) => (x -= w) < 0)[0]; };
  const [, p, o] = pick(PLACES);
  let left = "";
  return [[p, o], (m, n) => {
    if (n >= STEPS) return null;
    const { chars } = m.para, at = m.caret.o;
    const letterBefore = LETTER.test(chars[at - 1]?.c || ""), letterAfter = LETTER.test(chars[at]?.c || "");
    // po skasowaniu ostatniej większej litery Chromium daje jej rozmiar całemu tekstowi obok (tak samo przed tą zmianą)
    const grown = at > 1 && chars[at - 1].f.s !== chars[at - 2].f.s;
    const op = weigh(m.word
      ? { litera: left ? 60 : 4, koniec: left ? 3 : 60, skróć: 6, format: 13, stuknij: 5, enter: 2, przerwa: 3, cofnij: 4, zapis: 3, schowaj: 1 }
      // „B” w środku gotowego słowa formatuje całe słowo (osobna funkcja), więc tu nie losujemy
      : { litera: 45, spacja: 5, wraca: letterBefore && !letterAfter ? 6 : 0, kasuj: at > 0 && !grown ? 7 : 0, format: letterBefore && letterAfter ? 0 : 13, stuknij: 5, enter: chars.length ? 3 : 0, przerwa: 3, cofnij: 4, ponów: m.redo.length ? 14 : 0, zapis: 3 });
    // styk dwóch rozmiarów: rozmiar litery na ekranie i w pliku bywa różny (tak samo przed tą zmianą), więc go wybieramy
    if (!m.word && m.typing?.s === undefined && new Set(m.next().map((f) => f.s)).size > 1) return ["rozmiar", 20];
    const fast = R() < 0.25 ? ["szybko"] : [];
    if (op === "litera" || op === "wraca") { left ||= pick(WORDS); const c = left[0]; left = left.slice(1); return [op, c, ...fast]; }
    if (op === "koniec") {
      left = "";
      return pick([["spacja", ...fast], ["spacja"], ["podpowiedź", `${m.wordText()} `], ["podpowiedź", `${m.wordText()}ek `], ["podpowiedź", `${pick(WORDS)} `], ["paczka", (left = pick(WORDS))[0]], ["zatwierdź"]]);
    }
    if (op === "format") return pick([["format", "B", R() < 0.5], ["format", "B", false], ["format", pick(["I", "U"]), false], ["kolor", R() < 0.6], ["rozmiar", pick([20, 24])]]);
    if (op !== "zapis" && op !== "przerwa") left = "";
    if (op === "stuknij") {
      let to = R() < 0.6 ? m.caret.p : Math.floor(R() * (m.paras.length - 1));
      if (m.paras[to].made && !m.paras[to].chars.length) to = LIST; // pusty akapit po Enterze: format po powrocie zależy od miejsca kursora, jak na main
      const o = Math.floor(R() * (m.paras[to].chars.length + 1));
      return m.typing && to === m.caret.p && o === at ? ["przerwa"] : ["stuknij", to, o]; // w to samo miejsce: format może zostać albo zgasnąć
    }
    return [op];
  }];
}

const FILE = path.join("output", `pisanie-zdania-${process.pid}.docx`);
const jobs = [
  ...(ONLY === "los" ? [] : CASES.map(([name, p, o, s]) => [name, () => [[p, o], script(s.replace(/ _ /g, " [spacja] "))]])),
  ...(ONLY === "zdania" ? [] : seeds.map((seed) => [`ziarno ${seed}`, () => randomSteps(seed)])),
];
const total = jobs.length;
const bad = [];
let steps = 0;
const work = async (phone) => {
  for (let job; (job = jobs.shift());) {
    const [name, make] = job;
    try { steps += await play(phone, ...make()); } catch (e) {
      bad.push(`${name}: ${e instanceof Mismatch ? e.message : e.stack || e}`);
      phone.errors.length = 0;
      if (!(e instanceof Mismatch)) { await phone.browser.close(); phone = await openPhone(FILE); }
    }
  }
  await phone.browser.close();
};
const first = await openPhone(FILE);
await Promise.all([work(first), ...Array.from({ length: WORKERS - 1 }, async () => work(await openPhone(FILE)))]);
fs.rmSync(FILE, { force: true });
if (bad.length) console.log(bad.map((b) => `FAIL ${b}`).join("\n"));
console.log(`${total - bad.length} z ${total} przebiegów dobrze (ustalone zdania i losowe), kroków w dobrych: ${steps}`);
if (bad.length) process.exit(1);
