// probe-enter-format.js — Word: jaki format dostaje litera po Enterze na końcu grubego tekstu i po powrocie
// do pustego albo opróżnionego akapitu. node tools/word-oracle/probe-enter-format.js
const { buildDocx } = require("./build-docx");
const word = require("./word");
const SEL = '(get selection of application "Microsoft Word")';
const run = (t, b) => `<w:r>${b ? "<w:rPr><w:b/></w:rPr>" : ""}<w:t>${t}</w:t></w:r>`;
const FILE = ["Pierwszy", `<w:p>${run("gruby", true)}</w:p>`, `<w:p>${run("zwykły", false)}</w:p>`, "Ostatni", `<w:p><w:pPr><w:rPr><w:b/></w:rPr></w:pPr>${run("mocny", true)}</w:p>`, `<w:p>${run("Zobacz ", false)}__HL__</w:p>`];
const caret = (para, end) => `set r to text object of paragraph ${para}
    set c to ${end ? "(end of content of r) - 1" : "start of content of r"}
    select (create range it start c end c)`;
const type = (s) => `type text ${SEL} text "${s}"`;
const ENTER = `type paragraph ${SEL}`, BACK = `type backspace ${SEL}`;
const bold = (on) => `set bold of font object of ${SEL} to ${on}`;
const AWAY = caret(1, true);
const CASES = {
  "gruby, Enter, X": [caret(2, true), ENTER, type("X")],
  "gruby, Enter, gdzie indziej, powrót, X": [caret(2, true), ENTER, AWAY, caret(3), type("X")],
  "gruby, Enter, ab, skasowane, gdzie indziej, powrót, X": [caret(2, true), ENTER, type("ab"), BACK, BACK, AWAY, caret(3), type("X")],
  "gruby skasowany literami, X": [caret(2, true), ...Array(5).fill(BACK), type("X")],
  "gruby skasowany literami, gdzie indziej, powrót, X": [caret(2, true), ...Array(5).fill(BACK), AWAY, caret(2), type("X")],
  "zwykły, B, Enter, X": [caret(3, true), bold(true), ENTER, type("X")],
  "zwykły, B, Enter, gdzie indziej, powrót, X": [caret(3, true), bold(true), ENTER, AWAY, caret(4), type("X")],
  "gruby, bez B, Enter, X": [caret(2, true), bold(false), ENTER, type("X")],
  "gruby, bez B, Enter, gdzie indziej, powrót, X": [caret(2, true), bold(false), ENTER, AWAY, caret(3), type("X")],
  "gruby, Enter, Enter, X": [caret(2, true), ENTER, ENTER, type("X")],
  "gruby, Enter, Enter, powrót do pierwszego pustego, X": [caret(2, true), ENTER, ENTER, AWAY, caret(3), type("X")],
};
const STATE = `set res to res & "[B=" & ((bold of font object of ${SEL}) as text) & "]"`;
const HL = `<w:hyperlink w:anchor="zak"><w:r><w:rPr><w:color w:val="0563C1"/><w:u w:val="single"/></w:rPr><w:t>strona</w:t></w:r></w:hyperlink>`;
Object.assign(CASES, {
  "gruby + y, Enter (stan B), X": [caret(2, true), type("y"), ENTER, STATE, type("X")],
  "gruby, Enter jako znak, X": [caret(2, true), `type text ${SEL} text return`, STATE, type("X")],
  "gruby, B wyłączone i włączone, Enter, X": [caret(2, true), bold(false), bold(true), ENTER, STATE, type("X")],
  "pusty: B, Ala, skasowane, gdzie indziej, powrót, X": [caret(3, true), ENTER, bold(true), type("Ala"), BACK, BACK, BACK, AWAY, caret(4), STATE, type("X")],
  "zwykły, B, Ala, Enter, gdzie indziej, powrót, X": [caret(3, true), bold(true), type("Ala"), ENTER, AWAY, caret(4), STATE, type("X")],
  "gruby ze znakiem ¶ grubym, Enter, X": [caret(5, true), ENTER, STATE, type("X")],
  "gruby ze znakiem ¶ grubym, bez B, Enter, gdzie indziej, powrót, X": [caret(5, true), bold(false), ENTER, AWAY, caret(6), STATE, type("X")],
  "koniec linku, X": [caret(6, true), type("X")],
  "koniec linku, B, X": [caret(6, true), bold(true), type("X")],
});
const isBold = (s) => /<w:b\/>|<w:b w:val="1"\/>/.test(s);
const show = (xml) => (xml.match(/<w:p[ >][\s\S]*?<\/w:p>/g) || []).map((p) => {
  const mark = (p.match(/<w:pPr>[\s\S]*?<\/w:pPr>/) || [""])[0];
  const text = (p.replace(mark, "").match(/<w:r[ >][\s\S]*?<\/w:r>/g) || []).map((r) => (isBold(r) ? "b:" : "") + ((r.match(/<w:t[^>]*>([^<]*)/) || [])[1] || "")).join("|");
  return `${text}${isBold(mark) ? "¶b" : "¶"}`;
}).join(" ");
(async () => {
  const bytes = await buildDocx({ body: FILE.map((x) => x.replace("__HL__", HL)) });
  const only = process.argv[2] || "";
  for (const [name, steps] of Object.entries(CASES).filter(([n]) => n.includes(only))) {
    try { const r = word.saveDocx(bytes, steps.join("\n    ")); console.log(`${name}: ${r.res} ${show(r.parts["word/document.xml"])}`); if (/linku/.test(name)) console.log("   " + r.parts["word/document.xml"].match(/<w:hyperlink[\s\S]*?<\/w:p>/)[0].replace(/ w:rsid\w*="\w*"/g, "")); } catch (e) { console.log(`${name}: BŁĄD ${e.message}`); }
  }
})();
