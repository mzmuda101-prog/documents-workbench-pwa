// @ts-check
// Grammar / typography rules — offline scan on paragraph text from DOCX XML.

const NBSP = "\u00A0";

function grammarLocale(opts = {}) {
  return opts.lang === "en" ? "en-US" : "pl-PL";
}

// Skróty, po których kropka NIE kończy zdania („sp. z o.o.”, „np. w”, „art. 5 ust. 2 pkt. a”).
// Dawniej reguła wielkiej litery robiła z „ACME sp. z o.o.” → „sp. Z o.o.”.
const ABBREVIATIONS = new Set(`sp np m.in in ul al pl os tj tzn tzw itd itp jw ok godz min max zł gr r rr w ww wg tel
 nr poz pkt ust art par str s t tys mln mld dr prof mgr inż hab lek im św gen płk kpt por ks bp pn woj pow gm m st
 ang łac niem zob cd cdn dot ew wyd oprac red tłum zw mies tyg kw sek pon wt śr czw pt sob niedz sty lut mar kwi
 cze lip sie wrz paź lis gru vs etc e.g i.e mr mrs ms jr sr inc ltd co no vol fig approx dept z o.o p.n.e n.e
 n.p.m j.w tj r.p b.r ub.r bm b.m`.split(/\s+/).filter(Boolean));

// Czy małej litery na pozycji `letterPos` NIE podnosić: kropka po skrócie, po inicjale albo
// w środku skrótu z kropkami („o.o.”, „m.in.”); na początku akapitu: punkt listy „a) …”.
function isCapAfterPeriodException(text, matchStart, letterPos) {
  if (letterPos === 0 || !/[.!?]/.test(text[matchStart] || "")) {
    return /^[a-ząćęłńóśźż][).]/u.test(text.slice(letterPos, letterPos + 2)); // „a) …”, „b. …”
  }
  if (text[matchStart] !== ".") return false; // po ! i ? zawsze nowe zdanie
  const before = text.slice(0, matchStart);
  const word = (before.match(/([\p{L}.]+)$/u) || [])[1] || "";
  const bare = word.toLocaleLowerCase("pl-PL").replace(/^\.+/, "");
  if (!bare) return false;
  if (ABBREVIATIONS.has(bare) || ABBREVIATIONS.has(bare.replace(/\./g, ""))) return true;
  if (/\./.test(bare)) return true; // „o.o”, „m.in”, „p.n.e” — kropki w środku = skrót
  if (/^\p{L}$/u.test(bare)) return true; // inicjał / pojedyncza litera („J. kowalski”, „pkt a. b”)
  return /\w\.\w/.test(text.slice(Math.max(0, letterPos - 4), letterPos + 2));
}

// domeny i rozszerzenia plików („firma.pl”, „raport.docx”) — kropka w nich to nie koniec zdania
const ADDRESS_TLDS = /^(pl|com|org|net|eu|io|gov|edu|info|de|uk|us|fr|it|es|cz|sk|ua|app|dev|ai|docx?|xlsx?|pptx?|pdf|txt|md|html?|csv|odt|rtf|jpe?g|png|gif|heic|zip|json|js|xml)(?![\p{L}])/iu;
function isAddressLike(text, pos) {
  const startTok = text.lastIndexOf(" ", pos) + 1;
  const endRel = text.slice(pos).search(/\s/);
  const token = text.slice(startTok, endRel < 0 ? text.length : pos + endRel);
  if (/@|:\/\/|^www\./i.test(token)) return true;
  return text[pos] === "." && ADDRESS_TLDS.test(text.slice(pos + 1));
}

// ── przecinek przed „że, który, jeśli…” i „we / ze” ────────────────────────────
// Lepiej przeoczyć rzadki przypadek niż zgłosić poprawne zdanie, więc każda wątpliwość = cisza.
const wordSet = (words) => new Set(words.split(/\s+/).filter(Boolean));
// przed spójnikiem albo słowem, które się z nim łączy, przecinka nie ma („i że”, „chyba że”, „nawet jeśli”, „tym bardziej że”)
const NO_COMMA_AFTER = wordSet(`i a oraz lub albo bądź ani ni czy ale lecz jednak jednakże jednakowoż natomiast zaś więc zatem toteż czyli bo że iż niż jak jako
 co gdy kiedy skoro zanim nim ponieważ gdyż aby żeby jeśli jeżeli choć chociaż mimo pomimo chyba dlatego tylko tyle zwłaszcza szczególnie głównie jedynie wyłącznie
 przynajmniej nawet nie raczej właśnie także też również tudzież zamiast no potem następnie wówczas wtedy otóż stąd wszystkim ewentualnie względnie zarówno
 równocześnie jednocześnie zarazem w szczególności dopiero byle może ino bardziej mniej warunkiem zastrzeżeniem ponadto nadto dodatkowo mianowicie dość mało
 czym prawie omal niemal zważywszy częściowo części innymi przykład przeważnie zwykle zazwyczaj zawsze najczęściej częściej akurat oczywiście zresztą przecież wszak`);
const NO_COMMA_KTORY = wordSet(`bez dla do ku między mimo na nad o obok od około oprócz po pod poniżej powyżej poza podczas przeciw przeciwko przed przez przy spod spomiędzy
 spośród sprzed u w we wbrew wedle według wobec wokół wskutek wśród wzdłuż z za ze znad zza dzięki naprzeciw naprzeciwko wewnątrz zewnątrz blisko koło niedaleko
 powodu podstawie pomocą pośrednictwem czasie trakcie ciągu ramach granicach wyniku skutek względu względem zakresie przypadku przypadkach celu mocy rzecz temat skutkiem razie
 udziałem pomocy miejsce miejscu pobliżu środku końcu początku czele imieniu sprawie treść treści zdanie zdaniem siedziba siedzibie właściciel stosunku związku zgodnie wraz razem
 to mało rzadko lada obojętne obojętnie nieważne niezależnie jedno wiadomo jest są był była było byli były`);
const COMMA_OPENERS = "że|iż|ponieważ|gdyż|aby|żeby|jeśli|jeżeli|chociaż|choć|któr(?:y|a|e|ego|ej|emu|ą|ym|ymi|ych|zy)";
// Po przecinku, nawiasie albo myślniku „który” może stać w głębi wtrącenia („umowa, na podstawie i w granicach której…”).
// Przecinka brakuje na pewno tylko w zdaniu, które samo zaczyna się spójnikiem („…, że klient który zapłacił”).
const INNER_CLAUSE = /^[ \u00A0]*(?:że|iż|bo|ponieważ|gdyż|jeśli|jeżeli|aby|żeby|gdy|kiedy|a|ale|lecz|więc)(?!\p{L})/u;
// „choć trochę”, „chociaż jeszcze raz” to partykuła („przynajmniej”). Spójnik poznajemy po czasowniku w czasie przeszłym
// przed nim („kupił dom choć…”) i formie osobowej zaraz po nim; bezokolicznik („choć nie przerywać”) to nie zdanie.
const PAST = "\\p{L}+(?:ł|ła|ło|li|ły|łem|łam|łeś|łaś|liśmy|łyśmy)";
const HAS_PAST = new RegExp(`(?<!\\p{L})${PAST}(?!\\p{L})`, "u");
const CLAUSE_START = new RegExp(`^(?:(?:nie|już|jeszcze)[ \\u00A0]+)?(?:był\\p{L}*|jest|są|ma|mają|miał\\p{L}*|nikt|wszyscy|wszystko|wiedział\\p{L}*|wie|mógł|mogł\\p{L}*|można)(?!\\p{L})|^nie[ \\u00A0]+${PAST}(?!\\p{L})`, "u");
const NOT_CONJ = wordSet("ja ty on ona ono my wy oni one tu tam ten ta to ci te niech niechaj niechby gdyby oby");

function commaBeforeClause(text) {
  const hits = [];
  const re = new RegExp(`(?<![\\p{L}\\p{N}.\\-/])(\\p{L}+)([ \\u00A0]+)(${COMMA_OPENERS})(?=[ \\u00A0]+[„"]?[\\p{L}\\p{N}])`, "gu");
  let m;
  while ((m = re.exec(text)) !== null) {
    const [, prevRaw, gap, word] = m;
    const start = m.index + prevRaw.length;
    re.lastIndex = start + 1; // spójnik może być poprzednim słowem następnego
    const prev = prevRaw.toLowerCase();
    if (NO_COMMA_AFTER.has(prev)) continue;
    const before = text.slice(0, m.index);
    const after = text.slice(start + gap.length + word.length);
    const sentence = text.slice(0, start).split(/[.!?…][ \u00A0]+/).pop() || "";
    const clause = sentence.split(/[,;:()–—]| - /).pop() || "";
    // „, tak że”, „, tak aby” to jeden spójnik; „zrób to tak, aby” — dwa człony
    if (prev === "tak" && (/^(że|iż)$/.test(word) || !clause.slice(0, -3).trim())) continue;
    if (prev === "tym" && (/(?<!\p{L})z[ \u00A0]+$/iu.test(before) || !/^(że|iż|któr)/.test(word))) continue; // „z tym że”
    if (word.startsWith("któr") && (NO_COMMA_KTORY.has(prev) || (clause !== sentence && !INNER_CLAUSE.test(clause)))) continue;
    if (word === "aby" && /^[^.!…]*\?/.test(after)) continue; // „czy to aby na pewno?”, „jesteś aby pewien?”
    if (word === "aby" && /(?<!\p{L})czy(?!\p{L})/iu.test(clause)) continue;
    if (word.startsWith("cho") && (NOT_CONJ.has(prev) || !HAS_PAST.test(clause) || !CLAUSE_START.test(after.trimStart()))) continue;
    hits.push({ start, end: start + gap.length + word.length, before: gap + word, after: `,${gap}${word}` });
  }
  return hits;
}

const CONS = "bcćdfghjklłmnńprsśtwzźż";
const WE_BEFORE = new RegExp(`^(?:w[${CONS}]|francj|frankfur|florenc|frombor|lwow|lwów|mnie$)`, "u");
const ZE_BEFORE = new RegExp(`^(?:sz[${CONS}]|s(?!z|h[aeiouy]|ci|ms)[${CONS}]|[zśźż][${CONS}]|w[sz](?!z)[${CONS}]|lwow|lwów|mną$|mnie$)`, "u");

// po takim słowie pojedyncza litera to raczej nazwa niż przyimek
const AXIS_NAME = /(?<!\p{L})(?:o[śs]|osi|osią|współrzędn\p{L}*|zmienn\p{L}*|parametr\p{L}*|liter\p{L}*|symbol\p{L}*|niewiadom\p{L}*|punkt\p{L}*|wektor\p{L}*)[ \u00A0]+$/iu;

function weZe(text) {
  const hits = [];
  const re = /(?<![\p{L}\p{N}.\-/])([wzWZ])(?=[ \u00A0]+(\p{L}{3,}))/gu;
  let m;
  while ((m = re.exec(text)) !== null) {
    const [, letter, next] = m;
    if (/^\p{Lu}{2}|^Sch|^[Ww]h|[qvx]/u.test(next) || !/[aeiouyąęó]/i.test(next)) continue; // skróty i obce słowa
    if (AXIS_NAME.test(text.slice(0, m.index))) continue; // „oś z wskazuje”, „o współrzędnej z spełniającej”
    if (/[WZ]/.test(letter) && !/(^|[.!?…]["”)]?\s+)["„(]?$/u.test(text.slice(0, m.index))) continue; // „witamina Z”, „100 W”
    if (!(/w/i.test(letter) ? WE_BEFORE : ZE_BEFORE).test(next.toLowerCase())) continue;
    hits.push({ start: m.index, end: m.index + 1, before: letter, after: `${letter}e` });
  }
  return hits;
}

const GRAMMAR_RULES = [
  {
    id: "double-space",
    langs: ["pl", "en"],
    scan(text) {
      const hits = [];
      const re = / {2,}/g;
      let m;
      while ((m = re.exec(text)) !== null) {
        hits.push({ start: m.index, end: m.index + m[0].length, before: m[0], after: " " });
      }
      return hits;
    },
    fixAll(text) { return text.replace(/ {2,}/g, " "); },
  },
  {
    // „słowo ,” → „słowo,”. Bez „!” i „.” przyklejonych do NASTĘPNEGO wyrazu: to nie koniec zdania,
    // tylko skrót snippetu („np. !dzis”), rozszerzenie („plik .docx”) — dawniej sklejało „np.!dzis”.
    id: "space-before-punct",
    langs: ["pl", "en"],
    scan(text) {
      const hits = [];
      const re = /\s+([,;:?]|[.!](?![\p{L}\d]))/gu;
      let m;
      while ((m = re.exec(text)) !== null) {
        hits.push({ start: m.index, end: m.index + m[0].length, before: m[0], after: m[1] });
      }
      return hits;
    },
    fixAll(text) { return text.replace(/\s+([,;:?]|[.!](?![\p{L}\d]))/gu, "$1"); },
  },
  {
    // „koniec.nowe”, „tak,jak” — brak spacji po znaku. Oba sąsiednie wyrazy z co najmniej 2 liter:
    // skróty z kropkami w środku („o.o.”, „m.in.”) i liczby („3,5”) zostają. Pomijamy adresy:
    // token z „@”, „://”, „www.” albo kończący się domeną („firma.pl”, „example.com/x”).
    id: "space-after-punct",
    langs: ["pl", "en"],
    scan(text) {
      const hits = [];
      const re = /(?<=[\p{L}]{2})([.,;:!?])(?=[\p{L}]{2})/gu;
      let m;
      while ((m = re.exec(text)) !== null) {
        if (isAddressLike(text, m.index)) continue;
        hits.push({ start: m.index, end: m.index + 1, before: m[1], after: `${m[1]} ` });
      }
      return hits;
    },
    fixAll(text) {
      return text.replace(/(?<=[\p{L}]{2})([.,;:!?])(?=[\p{L}]{2})/gu, (full, punct, offset, src) => (isAddressLike(src, offset) ? full : `${punct} `));
    },
  },
  {
    id: "ellipsis",
    langs: ["pl", "en"],
    scan(text) {
      const hits = [];
      const re = /\.{3}/g;
      let m;
      while ((m = re.exec(text)) !== null) {
        hits.push({ start: m.index, end: m.index + m[0].length, before: m[0], after: "…" });
      }
      return hits;
    },
    fixAll(text) { return text.replace(/\.{3}/g, "…"); },
  },
  {
    id: "quotes-pl",
    langs: ["pl"],
    scan(text) {
      const hits = [];
      const re = /"([^"\n]+)"/g;
      let m;
      while ((m = re.exec(text)) !== null) {
        const inner = m[1];
        hits.push({
          start: m.index,
          end: m.index + m[0].length,
          before: m[0],
          after: `„${inner}”`, // polski zamykający to ” (U+201D), nie prosty "
        });
      }
      return hits;
    },
    fixAll(text) { return text.replace(/"([^"\n]+)"/g, "„$1”"); },
  },
  {
    id: "cap-after-period",
    langs: ["pl", "en"],
    scan(text, opts = {}) {
      const hits = [];
      const re = /(^|[.!?]\s+)([a-ząćęłńóśźż])/gu;
      let m;
      while ((m = re.exec(text)) !== null) {
        const prefix = m[1];
        const letter = m[2];
        const start = m.index + prefix.length;
        if (isCapAfterPeriodException(text, m.index, start)) continue;
        hits.push({
          start,
          end: start + 1,
          before: letter,
          after: letter.toLocaleUpperCase(grammarLocale(opts)),
        });
      }
      return hits;
    },
    fixAll(text, opts = {}) {
      const locale = grammarLocale(opts);
      return text.replace(/(^|[.!?]\s+)([a-ząćęłńóśźż])/gu, (full, prefix, letter, offset, src) => {
        const pos = offset + prefix.length;
        if (isCapAfterPeriodException(src, offset, pos)) return full;
        return prefix + letter.toLocaleUpperCase(locale);
      });
    },
  },
  {
    // Tylko wyrazy stojące bezpośrednio obok siebie. Nie zgadujemy semantyki
    // ani nie dotykamy fraz rozdzielonych interpunkcją.
    id: "repeated-word",
    langs: ["pl", "en"],
    scan(text) {
      const hits = [];
      const re = /(?<![\p{L}\p{N}_])([\p{L}]+(?:['’\-][\p{L}]+)*)[ \t]+\1(?![\p{L}\p{N}_])/giu;
      let m;
      while ((m = re.exec(text)) !== null) {
        hits.push({ start: m.index, end: m.index + m[0].length, before: m[0], after: m[1] });
      }
      return hits;
    },
    fixAll(text) {
      return text.replace(/(?<![\p{L}\p{N}_])([\p{L}]+(?:['’\-][\p{L}]+)*)[ \t]+\1(?![\p{L}\p{N}_])/giu, "$1");
    },
  },
  {
    id: "comma-pl",
    langs: ["pl"],
    scan: commaBeforeClause,
    fixAll: (text) => commaBeforeClause(text).reduceRight(applyHitToParagraph, text),
  },
  {
    id: "we-ze-pl",
    langs: ["pl"],
    scan: weZe,
    fixAll: (text) => weZe(text).reduceRight(applyHitToParagraph, text),
  },
  {
    id: "nbsp-pl",
    langs: ["pl"],
    optional: true,
    scan(text, opts) {
      if (!opts?.nbspPl) return [];
      const hits = [];
      const re = /(?<![\p{L}\p{N}])([wzioua])[ \t]+/giu; // \b nie zna polskich liter („cała sprawa”)
      let m;
      while ((m = re.exec(text)) !== null) {
        hits.push({
          start: m.index,
          end: m.index + m[0].length,
          before: m[0],
          after: m[1] + NBSP,
        });
      }
      return hits;
    },
    fixAll(text, opts) {
      if (!opts?.nbspPl) return text;
      return text.replace(/(?<![\p{L}\p{N}])([wzioua])[ \t]+/giu, (_, ch) => ch + NBSP);
    },
  },
];

function getEnabledGrammarRules(opts = {}) {
  const { lang = "pl", rules: ruleIds, nbspPl = false } = opts;
  return GRAMMAR_RULES.filter((rule) => {
    if (ruleIds?.length && !ruleIds.includes(rule.id)) return false;
    if (rule.optional && rule.id === "nbsp-pl" && !nbspPl) return false;
    if (rule.langs && !rule.langs.includes(lang)) return false;
    return true;
  });
}

function applyHitToParagraph(text, hit) {
  return text.slice(0, hit.start) + hit.after + text.slice(hit.end);
}

// Kontekst wokół zmiany do podglądu w panelu (sama zmiana pokazana osobno: skreślone → wstawione)
function grammarContext(text, hit, ctx = 22) {
  const from = Math.max(0, hit.start - ctx);
  const to = Math.min(text.length, hit.end + ctx);
  return {
    ctxBefore: (from > 0 ? "…" : "") + text.slice(from, hit.start),
    ctxAfter: text.slice(hit.end, to) + (to < text.length ? "…" : ""),
  };
}

function buildGrammarSnippet(text, hit, maxLen = 80) {
  const ctx = 18;
  const from = Math.max(0, hit.start - ctx);
  const to = Math.min(text.length, hit.end + ctx);
  const slice = text.slice(from, to);
  const relStart = hit.start - from;
  const relEnd = hit.end - from;
  const shown = slice.slice(0, relStart) + hit.before + slice.slice(relEnd);
  const fixed = slice.slice(0, relStart) + hit.after + slice.slice(relEnd);
  let out = `"${shown.trim()}" → "${fixed.trim()}"`;
  if (out.length > maxLen) out = out.slice(0, maxLen - 1) + "…";
  return out;
}

function scanParagraph(text, lang, opts = {}) {
  const hits = [];
  const rules = getEnabledGrammarRules({ ...opts, lang });
  rules.forEach((rule) => {
    (rule.scan(text, opts) || []).forEach((m, i) => {
      hits.push({
        id: `${rule.id}-${i}-${m.start}`,
        ruleId: rule.id,
        start: m.start,
        end: m.end,
        before: m.before,
        after: m.after,
        snippet: buildGrammarSnippet(text, m),
        ...grammarContext(text, m),
        fixedParagraph: applyHitToParagraph(text, m),
      });
    });
  });
  return hits;
}

function fixParagraphWithRules(text, rules, opts = {}) {
  let out = text;
  rules.forEach((rule) => { out = rule.fixAll(out, opts); });
  return out;
}

async function scanDocument(bytes, opts = {}) {
  if (!bytes?.length) return { hits: [], byRule: {}, paragraphCount: 0 };
  await ensureDocLibs(false);
  const texts = await extractParagraphTextsFromDocx(bytes);
  const rules = getEnabledGrammarRules(opts);
  const hits = [];
  const byRule = {};

  texts.forEach((text, paraIndex) => {
    if (!text) return;
    rules.forEach((rule) => {
      (rule.scan(text, opts) || []).forEach((m, i) => {
        const hit = {
          id: `${rule.id}-${paraIndex}-${i}-${m.start}`,
          ruleId: rule.id,
          paraIndex,
          start: m.start,
          end: m.end,
          before: m.before,
          after: m.after,
          snippet: buildGrammarSnippet(text, m),
          ...grammarContext(text, m),
          fixedParagraph: applyHitToParagraph(text, m),
        };
        hits.push(hit);
        if (!byRule[rule.id]) byRule[rule.id] = [];
        byRule[rule.id].push(hit);
      });
    });
  });

  return { hits, byRule, paragraphCount: texts.length };
}

function buildGrammarBatchItems(texts, hits, opts = {}, filterRuleId = null) {
  const rules = getEnabledGrammarRules(opts);
  const ruleFilter = filterRuleId
    ? rules.filter((r) => r.id === filterRuleId)
    : rules;
  if (!ruleFilter.length) return [];

  const paraSet = new Set(hits.map((h) => h.paraIndex));
  const items = [];
  paraSet.forEach((paraIndex) => {
    const raw = texts[paraIndex];
    const fixed = fixParagraphWithRules(raw, ruleFilter, opts);
    if (fixed !== raw) items.push({ index: paraIndex, text: fixed });
  });
  return items;
}
