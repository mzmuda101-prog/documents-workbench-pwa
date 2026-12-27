// @ts-check
// Zdania pisane litera po literze, a w środku losowe czynności: Cofnij, Ponów, układ strony, zapis, dobry i zepsuty plik,
// powrót na kartę. Oczekiwany tekst liczy wzorzec w tym pliku (tekst, kursor i kroki Cofnij), nie apka.
// SEEDS=1,7 — ziarna, STEPS=40, ENGINE=webkit.
import { suite } from "../bez-strat-helpers.mjs";

const SEEDS = (process.env.SEEDS || "1,2").split(",").map(Number);
const STEPS = Number(process.env.STEPS || 30);
const WORDS = "zażółć gęślą jaźń łódź jeża ośm skrzyń fig umowa najmu lokal kwota termin strona podpis Kraków że się nie i w".split(" ");

/** Wzorzec dokumentu: pisanie zawsze w miejscu kursora, krok Cofnij = ciąg liter bez innej czynności w środku (puste Cofnij / Ponów, gdy nie ma czego, nic nie robi). */
class Model {
  /** @param {string} text */
  constructor(text) { this.text = text; this.at = 0; this.undo = /** @type {{ text: string, at: number }[]} */ ([]); this.redo = /** @type {{ text: string, at: number }[]} */ ([]); this.burst = false; this.disk = text; }
  now() { return { text: this.text, at: this.at }; }
  /** @param {string} c */
  key(c) {
    if (!this.burst) { this.undo.push(this.now()); this.redo = []; this.burst = true; }
    if (c === "\b") { if (this.at) { this.text = this.text.slice(0, this.at - 1) + this.text.slice(this.at); this.at--; } } else { this.text = this.text.slice(0, this.at) + c + this.text.slice(this.at); this.at += c.length; }
  }
  /** @param {{ text: string, at: number }[]} from @param {{ text: string, at: number }[]} to */
  step(from, to) { const s = from.pop(); if (!s) return; this.burst = false; to.push(this.now()); this.text = s.text; this.at = s.at; }
  /** Wczytany od nowa (powrót na kartę): treść zostaje, Cofnij zaczyna się od zera. */
  reopened() { this.undo = []; this.redo = []; this.burst = false; }
}

await suite("bez-strat-losowo", async ({ device, page, js, until, idle, pick, ready, edit, damaged, type, undoKey, test }) => {
  for (const seed of SEEDS) await test(`ziarno ${seed}`, async () => {
    let x = seed * 7919 + device.length;
    const rnd = (/** @type {number} */ n) => { x = (x * 1103515245 + 12345) % 2147483648; return Math.floor((x / 2147483648) * n); };
    const bad = await damaged("treść urwana w połowie");
    /** @type {Map<string, Model>} */ const docs = new Map();
    const log = [];
    let top = "", files = 0;
    const openNew = async () => {
      const name = `plik${++files}.docx`;
      const src = ["headings-sample.docx", "sample.docx"][rnd(2)];
      await js(`(async () => { const b = await (await fetch("docs/samples/${src}")).arrayBuffer(); (window.__disks ||= {})[${JSON.stringify(name)}] = __disk(${JSON.stringify(name)}, new Uint8Array(b)); window.__opening = openDocumentFiles([{ file: new File([b], ${JSON.stringify(name)}), handle: __disks[${JSON.stringify(name)}] }]); })()`);
      return name;
    };
    const settle = async (/** @type {string} */ name) => { await ready(name); await js(`Promise.resolve(window.__opening).then(() => 0)`); await edit(); };
    const m = () => /** @type {Model} */ (docs.get(top));
    const press = async (/** @type {string} */ c) => { if (c === "\n") await page.keyboard.press("Enter"); else if (c === "\b") await page.keyboard.press("Backspace"); else await type(c, 0); m().key(c); };
    // apka = wzorzec, i na ekranie, i w pliku, który poszedłby na dysk
    const same = async (/** @type {string} */ where) => {
      await idle();
      const s = await js(`(async () => ({ plik: currentFileName, ekran: __screen(), doZapisu: await __file(), zmiany: hasUnsavedChanges, alarmy: (window.__alarms || []).length }))()`);
      const d = m();
      if (s.plik !== top || s.ekran !== d.text || s.doZapisu !== d.text || s.alarmy || (!s.zmiany && d.text !== d.disk)) {
        const i = [...d.text].findIndex((c, k) => c !== s.ekran[k]);
        throw new Error(`${where}: ${JSON.stringify({ plik: s.plik, top, zmiany: s.zmiany, alarmy: s.alarmy, ekran: s.ekran.slice(Math.max(0, i - 25), i + 40), ma: d.text.slice(Math.max(0, i - 25), i + 40), doZapisu: s.doZapisu === d.text, log: log.slice(-8).join(" | ") })}`);
      }
    };
    top = await openNew(); await settle(top); docs.set(top, new Model(await js(`__screen()`)));
    for (let step = 0; step < STEPS; step++) {
      const sentence = Array.from({ length: 2 + rnd(4) }, () => WORDS[rnd(WORDS.length)]).join(" ") + [". ", "? ", ".\n"][rnd(3)];
      const cut = rnd(sentence.length);
      for (const c of sentence.slice(0, cut)) await press(c);
      const what = ["cofnij", "cofnij", "ponów", "cofnij+ponów", "układ", "układ", "zapis", "zepsuty plik", "nowy plik", "karta", "skasuj"][rnd(11)];
      log.push(`${what}@${cut}`);
      if (what.startsWith("cofnij")) { await undoKey(); m().step(m().undo, m().redo); }
      if (what.endsWith("ponów")) { await undoKey(true); m().step(m().redo, m().undo); }
      if (what === "układ") await js(`(() => { setViewLayoutPref(getViewLayout() === "mobile" ? "desktop" : "mobile"); })()`);
      if (what === "skasuj") for (let i = 0; i < Math.min(3, cut); i++) await press("\b");
      if (what === "zepsuty plik") await pick("zepsuty.docx", bad);
      if (what === "zapis") {
        const n = await js(`__disks[currentFileName].saves`);
        await page.keyboard.press("Control+s");
        await until(`__disks[${JSON.stringify(top)}].saves > ${n} || (window.__alarms || []).length > 0`); await idle();
        m().disk = m().text; m().burst = false;
        const disk = await js(`__text(__disks[${JSON.stringify(top)}].written)`);
        if (disk !== m().text) { const i = [...m().text].findIndex((c, k) => c !== disk[k]); throw new Error(`na dysku co innego niż na ekranie po kroku ${step}: ${JSON.stringify({ dysk: disk.slice(Math.max(0, i - 25), i + 40), ma: m().text.slice(Math.max(0, i - 25), i + 40), ekran: (await js(`__screen()`)) === disk ? "jak dysk" : "inny", log: log.slice(-8).join(" | ") })}`); }
      }
      const back = [...docs.keys()].filter((n) => n !== top);
      if (what === "nowy plik" && docs.size < 6 || (what === "karta" && back.length)) {
        // nowy plik rysuje się, a człowiek pisze zdanie do końca w starym
        await js(`__hold("renderDocxPreview", (b, el) => el.classList.contains("dwb-render-buffer"))`);
        const next = what === "karta" ? back[rnd(back.length)] : await openNew();
        if (what === "karta") await js(`(() => { window.__opening = dwbOpenDocs.switchTo(dwbOpenDocs.list().find((d) => d.name === ${JSON.stringify(next)}).id); })()`);
        await until(`window.__at`);
        for (const c of sentence.slice(cut)) await press(c);
        await js(`__release()`);
        await settle(next);
        m().reopened();
        top = next;
        if (!docs.has(top)) docs.set(top, new Model(await js(`__screen()`)));
        m().at = 0; // edit() stawia kursor na początku
      } else for (const c of sentence.slice(cut)) await press(c);
      if (step % 4 === 3) await same(`krok ${step}`);
    }
    await same("koniec");
    for (const name of docs.keys()) if (name !== top) { await js(`dwbOpenDocs.switchTo(dwbOpenDocs.list().find((d) => d.name === ${JSON.stringify(name)}).id)`); top = name; await same(`karta ${name}`); }
    return [true, ""];
  });
}, ["komputer", "telefon"]);
