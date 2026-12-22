// probe-track-safe.js — czy PRAWDZIWY Word czyta poprawki z aplikacji tak samo jak ona: „Odrzuć wszystkie”
// = plik sprzed zmiany, „Akceptuj wszystkie” = plik po zmianie (tekst, tabele, obrazy, przypisy, format akapitów).
// Najpierw pliki: OUT=output/suggest PART=engine node scripts/suggest-safe-playwright.js
// potem: node tools/word-oracle/probe-track-safe.js output/suggest [fragment nazwy]
// Zamknij wcześniej własne dokumenty w Wordzie — narzędzie zamyka go przy błędzie bez zapisu.
const fs = require("fs");
const path = require("path");
const { execFileSync } = require("child_process");
const word = require("./word");

const dir = process.argv[2], want = process.argv[3] || "";
let open = "";
try { execFileSync("pgrep", ["-x", "Microsoft Word"]); open = word.osa('tell application "Microsoft Word" to get (count of documents) as text'); } catch (_) { /* Word nie działa */ }
if (open && open !== "0") { console.error("Word ma otwarte dokumenty — zamknij je najpierw."); process.exit(2); }

const SIGN = `
    set res to "tabele " & (count of tables) & " obrazy " & (count of inline shapes) & " przypisy " & (count of footnotes) & " linki " & (count of hyperlink objects) & " pola " & (count of fields) & " sekcje " & (count of sections) & " poprawki " & (count of revisions) & linefeed
    repeat with i from 1 to count of tables
      set tb to table i
      set res to res & "T" & (count of rows of tb) & "x" & (count of columns of tb) & linefeed
    end repeat
    repeat with i from 1 to count of paragraphs
      set pp to paragraph i
      set res to res & (name local of style of pp) & "/" & (alignment of pp as text) & "/" & (list string of list format of text object of pp) & "/" & (bold of font object of text object of pp as text) & "/" & (content of text object of pp) & linefeed
    end repeat
    repeat with i from 1 to count of sections
      set res to res & my partSign("nagłówek", text object of (get header (section i) index header footer primary))
    end repeat
    repeat with i from 1 to count of footnotes
      set res to res & my partSign("przypis", text object of footnote i)
    end repeat
    repeat with i from 1 to count of Word comments
      set res to res & my partSign("komentarz", comment text of Word comment i)
    end repeat`;
// treść, obrazy i adresy linków części, która ma w pliku własne relacje
const PART_SIGN = `on partSign(what, rng)
  tell application "Microsoft Word"
    set res to what & ": " & (content of rng) & " obrazy " & (count of inline shapes of rng)
    repeat with k from 1 to count of hyperlink objects of rng
      set res to res & " -> " & (hyperlink address of hyperlink object k of rng)
    end repeat
    return res & linefeed
  end tell
end partSign
`;
// Plik otwiera system (jak dwuklik), nie AppleScript: piaskownica Worda nie pyta wtedy o zgodę na dostęp.
// Każde pytanie ma limit czasu, a na końcu zamyka się tylko ten jeden dokument.
const sleep = (ms) => execFileSync("sleep", [String(ms / 1000)]);
const quiet = (script) => { try { return word.osa(script, 5000); } catch (_) { return ""; } };
let serial = 0;
function sign(file, first = "") {
  const name = `sprawdzam-${process.pid}-${++serial}.docx`, copy = path.join(word.DIR, name);
  fs.copyFileSync(file, copy);
  try {
    execFileSync("open", ["-g", "-a", "Microsoft Word", copy]);
    for (let i = 0; quiet('tell application "Microsoft Word" to get name of active document') !== name; i++) { if (i > 160) throw new Error("Word nie otworzył pliku"); sleep(250); }
    return word.osa(`${PART_SIGN}tell application "Microsoft Word"
      set res to ""
      tell active document
        ${first}
        ${SIGN}
      end tell
      close active document saving no
      return res
    end tell`, 120000).split("\n");
  } catch (e) {
    quiet(`tell application "Microsoft Word" to if name of active document is "${name}" then close active document saving no`);
    throw new Error(String(e.stderr || e.message).trim().split("\n").pop());
  } finally { fs.unlinkSync(copy); }
}
const diff = (a, b) => {
  const bad = a.map((x, k) => [k, x, b[k]]).filter(([, x, y]) => x !== y);
  return bad.length || a.length !== b.length ? `${a.length}/${b.length} wierszy; ${bad.slice(0, 4).map(([k, x, y]) => `[${k}] jest ${JSON.stringify(x)}, ma być ${JSON.stringify(y)}`).join("; ")}` : "";
};

const base = sign(path.join(dir, "wzor.docx"));
let bad = 0;
for (const f of fs.readdirSync(dir).filter((x) => x.endsWith(".po.docx") && x.includes(want)).sort()) {
  const red = path.join(dir, f.replace(/po\.docx$/, "docx"));
  let rej, acc;
  const before = path.join(dir, f.replace(/po\.docx$/, "przed.docx")); // własny plik „przed”, także z cudzymi poprawkami
  try {
    rej = diff(sign(red, "reject all revisions"), fs.existsSync(before) ? sign(before, "reject all revisions") : base);
    acc = diff(sign(red, "accept all revisions"), sign(path.join(dir, f), "accept all revisions"));
  } catch (e) { rej = `BŁĄD WORDA: ${e.message}`; }
  if (rej || acc) bad++;
  console.log(`${rej || acc ? "RÓŻNICA" : "OK     "} ${f}${rej ? `\n   odrzuć: ${rej}` : ""}${acc ? `\n   akceptuj: ${acc}` : ""}`);
}
console.log(bad ? `${bad} różnic` : "Word czyta wszystko tak samo");
