// @ts-check
// docx-math.js — równania matematyczne Worda (OMML, m:oMath / m:oMathPara):
//   - zapis liniowy (LaTeX-owy) → poprawny OOXML OMML (mathLinearToOmml),
//   - OMML (z Worda, PDF→DOCX albo stąd) → zapis liniowy do edycji (ommlToMathLinear),
//   - OMML → MathML do podglądu na żywo w oknie równania (ommlToMathMl),
//   - operacje na pliku: mathInsert / mathUpdate (applyMathInsertInXml / applyMathUpdateInXml).

const MATH_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math";
const MATHML_NS = "http://www.w3.org/1998/Math/MathML";

const MATH_SYMBOLS = {
  alpha: "α", beta: "β", gamma: "γ", delta: "δ", epsilon: "ε", varepsilon: "ε",
  zeta: "ζ", eta: "η", theta: "θ", vartheta: "ϑ", iota: "ι", kappa: "κ",
  lambda: "λ", mu: "μ", nu: "ν", xi: "ξ", pi: "π", rho: "ρ",
  sigma: "σ", tau: "τ", upsilon: "υ", phi: "φ", varphi: "φ", chi: "χ",
  psi: "ψ", omega: "ω",
  Gamma: "Γ", Delta: "Δ", Theta: "Θ", Lambda: "Λ", Xi: "Ξ", Pi: "Π",
  Sigma: "Σ", Phi: "Φ", Psi: "Ψ", Omega: "Ω",
  infty: "∞", to: "→", rightarrow: "→", leftarrow: "←", leftrightarrow: "↔",
  Rightarrow: "⇒", Leftarrow: "⇐", Leftrightarrow: "⇔", mapsto: "↦",
  pm: "±", mp: "∓", times: "×", cdot: "·", div: "÷", ast: "∗", circ: "∘",
  leq: "≤", le: "≤", geq: "≥", ge: "≥", neq: "≠", ne: "≠",
  approx: "≈", equiv: "≡", sim: "∼", simeq: "≃", cong: "≅", propto: "∝",
  in: "∈", notin: "∉", ni: "∋", subset: "⊂", subseteq: "⊆", supset: "⊃", supseteq: "⊇",
  cup: "∪", cap: "∩", setminus: "∖", emptyset: "∅",
  forall: "∀", exists: "∃", neg: "¬", land: "∧", lor: "∨",
  partial: "∂", nabla: "∇", dots: "…", ldots: "…", cdots: "⋯",
  degree: "°", angle: "∠", perp: "⊥", parallel: "∥", mid: "∣", prime: "′",
  langle: "⟨", rangle: "⟩", lfloor: "⌊", rfloor: "⌋", lceil: "⌈", rceil: "⌉",
  quad: " ", qquad: "  ", ",": " ", ";": " ", " ": " ",
};

// Odwrotna mapa dla wybranych symboli (czytelnym kodem w polu edycji)
const MATH_REV_SYMBOLS = {
  "∞": "\\infty", "→": "\\to", "←": "\\leftarrow", "↔": "\\leftrightarrow",
  "⇒": "\\Rightarrow", "⇔": "\\Leftrightarrow", "±": "\\pm", "∓": "\\mp",
  "×": "\\times", "·": "\\cdot", "⋅": "\\cdot", "÷": "\\div",
  "≤": "\\leq", "≥": "\\geq", "≠": "\\neq", "≈": "\\approx", "≡": "\\equiv",
  "∈": "\\in", "∉": "\\notin", "⊂": "\\subset", "⊆": "\\subseteq",
  "∪": "\\cup", "∩": "\\cap", "∅": "\\emptyset", "∀": "\\forall", "∃": "\\exists",
  "∂": "\\partial", "∇": "\\nabla", "…": "\\dots", "⋯": "\\cdots",
  "α": "\\alpha", "β": "\\beta", "γ": "\\gamma", "δ": "\\delta", "ε": "\\epsilon",
  "θ": "\\theta", "λ": "\\lambda", "μ": "\\mu", "π": "\\pi", "σ": "\\sigma",
  "φ": "\\phi", "ω": "\\omega", "Δ": "\\Delta", "Σ": "\\Sigma", "Ω": "\\Omega",
  "Φ": "\\Phi", "Ψ": "\\Psi", "Λ": "\\Lambda", "Π": "\\Pi", "Θ": "\\Theta", "Γ": "\\Gamma",
};

const MATH_NARY = {
  sum: { chr: "∑", limLoc: "undOvr" },
  prod: { chr: "∏", limLoc: "undOvr" },
  coprod: { chr: "∐", limLoc: "undOvr" },
  int: { chr: "∫", limLoc: "subSup" },
  iint: { chr: "∬", limLoc: "subSup" },
  iiint: { chr: "∭", limLoc: "subSup" },
  oint: { chr: "∮", limLoc: "subSup" },
  bigcup: { chr: "⋃", limLoc: "undOvr" },
  bigcap: { chr: "⋂", limLoc: "undOvr" },
};
const MATH_NARY_REV = Object.fromEntries(Object.entries(MATH_NARY).map(([k, v]) => [v.chr, `\\${k}`]));

const MATH_LIMIT_FUNCS = new Set(["lim", "limsup", "liminf", "max", "min", "sup", "inf"]);
const MATH_FUNCS = new Set(["sin", "cos", "tan", "tg", "cot", "ctg", "sec", "csc", "arcsin", "arccos", "arctan", "sinh", "cosh", "tanh", "log", "ln", "lg", "exp", "det", "gcd", "mod", "arg", "deg", "dim", "ker", "sgn"]);
const MATH_ACCENTS = { hat: "\u0302", bar: "\u0304", vec: "\u20D7", tilde: "\u0303", dot: "\u0307", ddot: "\u0308" };
const MATH_ACCENT_REV = { "\u0302": "hat", "^": "hat", "\u0304": "bar", "\u00AF": "bar", "\u20D7": "vec", "\u2192": "vec", "\u0303": "tilde", "~": "tilde", "\u0307": "dot", "\u0308": "ddot" };

const MATH_TEMPLATES = [
  { id: "frac", label: "a/b", tpl: "\\frac{a}{b}", sel: [6, 7], tipPl: "Ułamek", tipEn: "Fraction" },
  { id: "sqrt", label: "√x", tpl: "\\sqrt{x}", sel: [6, 7], tipPl: "Pierwiastek kwadratowy", tipEn: "Square root" },
  { id: "root", label: "ⁿ√x", tpl: "\\sqrt[n]{x}", sel: [6, 7], tipPl: "Pierwiastek n-tego stopnia", tipEn: "nth root" },
  { id: "sup", label: "x²", tpl: "x^{2}", sel: [3, 4], tipPl: "Potęga / indeks górny", tipEn: "Power / superscript" },
  { id: "sub", label: "xᵢ", tpl: "x_{i}", sel: [3, 4], tipPl: "Indeks dolny", tipEn: "Subscript" },
  { id: "lim", label: "lim", tpl: "\\lim_{x \\to 0} ", sel: [6, 13], tipPl: "Granica", tipEn: "Limit" },
  { id: "sum", label: "∑", tpl: "\\sum_{i=1}^{n} ", sel: [6, 9], tipPl: "Suma", tipEn: "Sum" },
  { id: "int", label: "∫", tpl: "\\int_{a}^{b} ", sel: [6, 7], tipPl: "Całka oznaczona", tipEn: "Definite integral" },
  { id: "parens", label: "( )", tpl: "\\left( x \\right)", sel: [7, 8], tipPl: "Nawiasy dopasowane", tipEn: "Auto-sized brackets" },
  { id: "matrix", label: "[⋮]", tpl: "\\begin{pmatrix} a & b \\\\ c & d \\end{pmatrix}", sel: [16, 17], tipPl: "Macierz 2×2", tipEn: "2×2 matrix" },
];

const MATH_QUICK_SYMS = [
  ["±", "\\pm"], ["·", "\\cdot"], ["×", "\\times"], ["≤", "\\leq"], ["≥", "\\geq"],
  ["≠", "\\neq"], ["≈", "\\approx"], ["→", "\\to"], ["∞", "\\infty"],
  ["π", "\\pi"], ["α", "\\alpha"], ["β", "\\beta"], ["Δ", "\\Delta"], ["∈", "\\in"],
];

// ── tokenizator i parser zapisu liniowego ────────────────────────────────────

function mathTokenize(input) {
  const s = String(input || "");
  const out = [];
  let i = 0;
  while (i < s.length) {
    const ch = s[i];
    if (/\s/.test(ch)) { i++; continue; }
    if (ch === "\\") {
      if (i + 1 < s.length && !/[A-Za-z]/.test(s[i + 1])) {
        const next = s[i + 1];
        if (next === "\\") out.push({ type: "rowsep", val: "\\\\" });
        else if ("{}[]|".includes(next)) out.push({ type: "delim", val: next });
        else out.push({ type: "cmd", val: next });
        i += 2;
        continue;
      }
      let j = i + 1;
      while (j < s.length && /[A-Za-z]/.test(s[j])) j++;
      out.push({ type: "cmd", val: s.slice(i + 1, j) });
      i = j;
      continue;
    }
    if ("{}[]^_&".includes(ch)) { out.push({ type: ch, val: ch }); i++; continue; }
    if (/\d/.test(ch)) {
      let j = i + 1;
      while (j < s.length && /[\d.,]/.test(s[j])) j++;
      out.push({ type: "num", val: s.slice(i, j) });
      i = j;
      continue;
    }
    if (/\p{L}/u.test(ch)) { out.push({ type: "ident", val: ch }); i++; continue; }
    out.push({ type: "op", val: ch });
    i++;
  }
  return out;
}

function mathParseLinear(input) {
  const tokens = mathTokenize(input);
  let pos = 0;
  const peek = () => tokens[pos] || null;
  const next = () => tokens[pos++] || null;

  function parseSeq(stopFn) {
    const nodes = [];
    while (pos < tokens.length) {
      const tk = peek();
      if (!tk || (stopFn && stopFn(tk))) break;
      const node = parseAtomWithScripts();
      if (node) nodes.push(node);
    }
    return nodes;
  }

  function parseGroup() {
    const tk = peek();
    if (!tk) return [];
    if (tk.type === "{") {
      next();
      const inner = parseSeq((x) => x.type === "}");
      if (peek()?.type === "}") next();
      return inner;
    }
    const atom = parseAtom();
    return atom ? [atom] : [];
  }

  function readDelim() {
    const tk = next();
    if (!tk) return "";
    if (tk.type === "delim") return tk.val;
    if (tk.type === "cmd") return MATH_SYMBOLS[tk.val] || (tk.val === "." ? "" : tk.val);
    return tk.val === "." ? "" : tk.val;
  }

  function parseAtomWithScripts() {
    let base = parseAtom();
    if (!base) return null;
    // \sum / \int / \prod — z opcjonalnym _ i ^ oraz ciałem
    if (base.kind === "nary") {
      let sub = null, sup = null;
      while (peek() && (peek().type === "_" || peek().type === "^")) {
        const t = next().type;
        if (t === "_") sub = parseGroup();
        else sup = parseGroup();
      }
      base.sub = sub;
      base.sup = sup;
      // N-arny operator w OMML bierze następny atom/wyrażenie (do + / - / = / separatora) albo pusty element
      const body = [];
      while (peek()) {
        const tk = peek();
        if (tk.type === "}" || tk.type === "&" || tk.type === "rowsep") break;
        if (tk.type === "cmd" && (tk.val === "right" || tk.val === "end")) break;
        if (tk.type === "op" && "+-=<>,".includes(tk.val)) break;
        const item = parseAtomWithScripts();
        if (!item) break;
        body.push(item);
      }
      base.e = body;
      return base;
    }
    // \lim / \max / \min z podpisem _ → m:limLow
    if (base.kind === "limFunc" && peek()?.type === "_") {
      next();
      const lim = parseGroup();
      return { kind: "limLow", e: [{ kind: "run", text: base.name, upright: true }], lim };
    }
    if (base.kind === "limFunc") base = { kind: "run", text: base.name, upright: true };

    let sub = null, sup = null;
    while (peek() && (peek().type === "_" || peek().type === "^")) {
      const t = next().type;
      if (t === "_") sub = parseGroup();
      else sup = parseGroup();
    }
    if (sub && sup) return { kind: "sSubSup", e: [base], sub, sup };
    if (sup) return { kind: "sSup", e: [base], sup };
    if (sub) return { kind: "sSub", e: [base], sub };
    return base;
  }

  function parseAtom() {
    const tk = next();
    if (!tk) return null;
    if (tk.type === "{") {
      const inner = parseSeq((x) => x.type === "}");
      if (peek()?.type === "}") next();
      return inner.length === 1 ? inner[0] : { kind: "group", items: inner };
    }
    if (tk.type === "}" || tk.type === "_" || tk.type === "^" || tk.type === "&" || tk.type === "rowsep") {
      return { kind: "run", text: tk.val, upright: true };
    }
    if (tk.type === "num") return { kind: "run", text: tk.val, upright: true };
    if (tk.type === "ident") return { kind: "run", text: tk.val, upright: false };
    if (tk.type === "op" || tk.type === "delim" || tk.type === "[" || tk.type === "]") {
      return { kind: "run", text: tk.val, upright: true };
    }
    if (tk.type === "cmd") {
      const name = tk.val;
      if (name === "frac" || name === "dfrac" || name === "tfrac") {
        const num = parseGroup();
        const den = parseGroup();
        return { kind: "frac", num, den };
      }
      if (name === "sqrt") {
        /** @type {any[] | null} */
        let deg = null;
        if (peek()?.type === "[") {
          next();
          deg = parseSeq((x) => x.type === "]");
          if (peek()?.type === "]") next();
        }
        const e = parseGroup();
        return { kind: "rad", deg, e };
      }
      if (name === "left") {
        const beg = readDelim();
        const inner = parseSeq((x) => x.type === "cmd" && x.val === "right");
        let end = ")";
        if (peek()?.type === "cmd" && peek().val === "right") { next(); end = readDelim(); }
        return { kind: "delim", beg, end, e: inner };
      }
      if (name === "right") return null;
      if (name === "begin") {
        const envNodes = parseGroup();
        const env = envNodes.map((n) => n.text || "").join("").trim();
        const rows = [];
        let row = [];
        while (pos < tokens.length) {
          const cell = parseSeq((x) => x.type === "&" || x.type === "rowsep" || (x.type === "cmd" && x.val === "end"));
          row.push(cell);
          const sep = peek();
          if (!sep) break;
          if (sep.type === "&") { next(); continue; }
          if (sep.type === "rowsep") { next(); rows.push(row); row = []; continue; }
          if (sep.type === "cmd" && sep.val === "end") { next(); parseGroup(); break; }
        }
        if (row.length) rows.push(row);
        const mat = { kind: "matrix", rows };
        const wrap = { pmatrix: ["(", ")"], bmatrix: ["[", "]"], Bmatrix: ["{", "}"], vmatrix: ["|", "|"] }[env];
        return wrap ? { kind: "delim", beg: wrap[0], end: wrap[1], e: [mat] } : mat;
      }
      if (name === "text" || name === "mathrm" || name === "operatorname") {
        const inner = parseGroup();
        const txt = astPlainText(inner);
        return { kind: "run", text: txt, upright: true };
      }
      if (name === "overline") return { kind: "bar", pos: "top", e: parseGroup() };
      if (name === "underline") return { kind: "bar", pos: "bot", e: parseGroup() };
      if (MATH_ACCENTS[name]) return { kind: "acc", chr: MATH_ACCENTS[name], e: parseGroup() };
      if (MATH_NARY[name]) return { kind: "nary", chr: MATH_NARY[name].chr, limLoc: MATH_NARY[name].limLoc, sub: null, sup: null, e: [] };
      if (MATH_LIMIT_FUNCS.has(name)) return { kind: "limFunc", name };
      if (MATH_FUNCS.has(name)) return { kind: "run", text: name, upright: true };
      if (MATH_SYMBOLS[name]) return { kind: "run", text: MATH_SYMBOLS[name], upright: !/^[α-ω]$/u.test(MATH_SYMBOLS[name]) };
      return { kind: "run", text: name, upright: true };
    }
    return null;
  }

  return parseSeq(null);
}

function astPlainText(nodes) {
  return (nodes || []).map((n) => {
    if (!n) return "";
    if (n.kind === "run") return n.text || "";
    if (n.kind === "group") return astPlainText(n.items);
    if (n.e) return astPlainText(n.e);
    return "";
  }).join("");
}

// ── AST → OOXML OMML ─────────────────────────────────────────────────────────

function mathXmlEsc(s) {
  return String(s || "").replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
}

function ommlEmitRun(text, upright, halfPt) {
  const rPr = `<w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/>${halfPt ? `<w:sz w:val="${halfPt}"/><w:szCs w:val="${halfPt}"/>` : ""}</w:rPr>`;
  const mPr = upright ? '<m:rPr><m:sty m:val="p"/></m:rPr>' : "";
  return `<m:r>${mPr}${rPr}<m:t xml:space="preserve">${mathXmlEsc(text)}</m:t></m:r>`;
}

function ommlEmitNodes(nodes, halfPt) {
  if (!nodes || !nodes.length) return "";
  return nodes.map((n) => ommlEmitNode(n, halfPt)).join("");
}

function ommlNonEmpty(nodes, halfPt) {
  const xml = ommlEmitNodes(nodes, halfPt);
  return xml || ommlEmitRun(" ", true, halfPt);
}

function ommlEmitNode(n, halfPt) {
  if (!n) return "";
  switch (n.kind) {
    case "run":
      return ommlEmitRun(n.text, n.upright, halfPt);
    case "group":
      return ommlEmitNodes(n.items, halfPt);
    case "frac":
      return `<m:f><m:num>${ommlNonEmpty(n.num, halfPt)}</m:num><m:den>${ommlNonEmpty(n.den, halfPt)}</m:den></m:f>`;
    case "rad": {
      const hasDeg = !!(n.deg && n.deg.length);
      const pr = hasDeg ? "<m:radPr/>" : '<m:radPr><m:degHide m:val="1"/></m:radPr>';
      return `<m:rad>${pr}<m:deg>${hasDeg ? ommlEmitNodes(n.deg, halfPt) : ""}</m:deg><m:e>${ommlNonEmpty(n.e, halfPt)}</m:e></m:rad>`;
    }
    case "sSup":
      return `<m:sSup><m:e>${ommlNonEmpty(n.e, halfPt)}</m:e><m:sup>${ommlNonEmpty(n.sup, halfPt)}</m:sup></m:sSup>`;
    case "sSub":
      return `<m:sSub><m:e>${ommlNonEmpty(n.e, halfPt)}</m:e><m:sub>${ommlNonEmpty(n.sub, halfPt)}</m:sub></m:sSub>`;
    case "sSubSup":
      return `<m:sSubSup><m:e>${ommlNonEmpty(n.e, halfPt)}</m:e><m:sub>${ommlNonEmpty(n.sub, halfPt)}</m:sub><m:sup>${ommlNonEmpty(n.sup, halfPt)}</m:sup></m:sSubSup>`;
    case "limLow":
      return `<m:limLow><m:e>${ommlNonEmpty(n.e, halfPt)}</m:e><m:lim>${ommlNonEmpty(n.lim, halfPt)}</m:lim></m:limLow>`;
    case "nary": {
      const hasSub = !!(n.sub && n.sub.length);
      const hasSup = !!(n.sup && n.sup.length);
      const pr = [
        `<m:chr m:val="${mathXmlEsc(n.chr)}"/>`,
        `<m:limLoc m:val="${n.limLoc || "undOvr"}"/>`,
        hasSub ? "" : '<m:subHide m:val="1"/>',
        hasSup ? "" : '<m:supHide m:val="1"/>',
      ].join("");
      return `<m:nary><m:naryPr>${pr}</m:naryPr><m:sub>${hasSub ? ommlEmitNodes(n.sub, halfPt) : ""}</m:sub><m:sup>${hasSup ? ommlEmitNodes(n.sup, halfPt) : ""}</m:sup><m:e>${ommlEmitNodes(n.e, halfPt)}</m:e></m:nary>`;
    }
    case "delim": {
      const beg = n.beg != null ? `<m:begChr m:val="${mathXmlEsc(n.beg)}"/>` : "";
      const end = n.end != null ? `<m:endChr m:val="${mathXmlEsc(n.end)}"/>` : "";
      return `<m:d><m:dPr>${beg}${end}</m:dPr><m:e>${ommlNonEmpty(n.e, halfPt)}</m:e></m:d>`;
    }
    case "acc":
      return `<m:acc><m:accPr><m:chr m:val="${mathXmlEsc(n.chr)}"/></m:accPr><m:e>${ommlNonEmpty(n.e, halfPt)}</m:e></m:acc>`;
    case "bar":
      return `<m:bar><m:barPr><m:pos m:val="${n.pos === "bot" ? "bot" : "top"}"/></m:barPr><m:e>${ommlNonEmpty(n.e, halfPt)}</m:e></m:bar>`;
    case "matrix": {
      const mrs = (n.rows || []).map((row) => `<m:mr>${row.map((c) => `<m:e>${ommlNonEmpty(c, halfPt)}</m:e>`).join("")}</m:mr>`).join("");
      return `<m:m>${mrs}</m:m>`;
    }
    default:
      return "";
  }
}

/**
 * Zamienia zapis liniowy równania na XML OMML (<m:oMath> lub <m:oMathPara>).
 * @param {string} expr
 * @param {{ display?: boolean, fontSizePt?: number }} [opts]
 * @returns {string}
 */
function mathLinearToOmml(expr, opts = {}) {
  const trimmed = String(expr || "").trim();
  if (!trimmed) return "";
  const nodes = mathParseLinear(trimmed);
  if (!nodes.length) return "";
  const halfPt = opts.fontSizePt ? Math.max(12, Math.round(opts.fontSizePt * 2)) : 24;
  const inner = ommlEmitNodes(nodes, halfPt);
  const oMath = `<m:oMath xmlns:m="${MATH_NS}" xmlns:w="${W_NS}">${inner}</m:oMath>`;
  return opts.display ? `<m:oMathPara xmlns:m="${MATH_NS}" xmlns:w="${W_NS}">${oMath}</m:oMathPara>` : oMath;
}

// ── OMML → zapis liniowy (do edycji istniejących równań, też z Worda i PDF) ──

function mathChild(el, name) {
  for (let n = el?.firstChild; n; n = n.nextSibling) {
    if (n.nodeType === 1 && n.localName === name) return n;
  }
  return null;
}

function mathChildren(el, name) {
  const out = [];
  for (let n = el?.firstChild; n; n = n.nextSibling) {
    if (n.nodeType === 1 && (!name || n.localName === name)) out.push(n);
  }
  return out;
}

function mathMVal(el) {
  if (!el) return "";
  return el.getAttributeNS(MATH_NS, "val") || el.getAttribute("m:val") || el.getAttribute("val") || "";
}

function ommlParseEl(ommlXmlOrEl) {
  if (!ommlXmlOrEl) return null;
  if (typeof ommlXmlOrEl !== "string") return ommlXmlOrEl;
  const parsed = new DOMParser().parseFromString(ommlXmlOrEl, "application/xml");
  if (parsed.getElementsByTagName("parsererror").length) return null;
  return parsed.documentElement;
}

function ommlTextToLinear(text) {
  let out = "";
  for (const ch of String(text || "")) {
    if (MATH_REV_SYMBOLS[ch]) {
      if (out && /[A-Za-z\\]$/.test(out)) out += " ";
      out += MATH_REV_SYMBOLS[ch] + " ";
    } else {
      out += ch;
    }
  }
  return out;
}

function ommlNodeToLinear(el) {
  if (!el || el.nodeType !== 1) return "";
  const tag = el.localName;
  const walkKids = (parent) => mathChildren(parent).map(ommlNodeToLinear).join("").replace(/ {2,}/g, " ").trim();
  const wrapArg = (s) => (s.length === 1 && !/\\/.test(s) ? s : `{${s}}`);
  switch (tag) {
    case "oMathPara":
    case "oMath":
    case "e":
    case "num":
    case "den":
    case "sub":
    case "sup":
    case "deg":
    case "lim":
      return walkKids(el);
    case "r": {
      const txt = mathChildren(el, "t").map((t) => t.textContent || "").join("");
      const sty = mathMVal(mathChild(mathChild(el, "rPr"), "sty"));
      if (sty === "p" && MATH_LIMIT_FUNCS.has(txt.trim())) return `\\${txt.trim()}`;
      if (sty === "p" && MATH_FUNCS.has(txt.trim())) return `\\${txt.trim()} `;
      if (sty === "p" && txt.trim().length > 1 && /\p{L}/u.test(txt) && !/^\d/.test(txt.trim())) {
        return `\\text{${txt}}`;
      }
      return ommlTextToLinear(txt);
    }
    case "f":
      return `\\frac{${walkKids(mathChild(el, "num"))}}{${walkKids(mathChild(el, "den"))}}`;
    case "rad": {
      const degHide = mathMVal(mathChild(mathChild(el, "radPr"), "degHide"));
      const deg = degHide === "1" || degHide === "on" ? "" : walkKids(mathChild(el, "deg"));
      const body = walkKids(mathChild(el, "e"));
      return deg ? `\\sqrt[${deg}]{${body}}` : `\\sqrt{${body}}`;
    }
    case "sSup": {
      const e = walkKids(mathChild(el, "e"));
      const sup = walkKids(mathChild(el, "sup"));
      return `${e}^{${sup}}`;
    }
    case "sSub": {
      const e = walkKids(mathChild(el, "e"));
      const sub = walkKids(mathChild(el, "sub"));
      return `${e}_{${sub}}`;
    }
    case "sSubSup": {
      const e = walkKids(mathChild(el, "e"));
      const sub = walkKids(mathChild(el, "sub"));
      const sup = walkKids(mathChild(el, "sup"));
      return `${e}_{${sub}}^{${sup}}`;
    }
    case "limLow": {
      const e = walkKids(mathChild(el, "e"));
      const lim = walkKids(mathChild(el, "lim"));
      const fn = MATH_LIMIT_FUNCS.has(e.replace(/^\\/, "")) ? `\\${e.replace(/^\\/, "")}` : e;
      return `${fn}_{${lim}} `;
    }
    case "limUpp": {
      const e = walkKids(mathChild(el, "e"));
      const lim = walkKids(mathChild(el, "lim"));
      return `${e}^{${lim}} `;
    }
    case "nary": {
      const pr = mathChild(el, "naryPr");
      const chr = mathMVal(mathChild(pr, "chr")) || "∫";
      const op = MATH_NARY_REV[chr] || chr;
      const sub = walkKids(mathChild(el, "sub"));
      const sup = walkKids(mathChild(el, "sup"));
      const body = walkKids(mathChild(el, "e"));
      return `${op}${sub ? `_{${sub}}` : ""}${sup ? `^{${sup}}` : ""}${body ? ` ${body}` : ""}`;
    }
    case "d": {
      const pr = mathChild(el, "dPr");
      const begEl = mathChild(pr, "begChr");
      const endEl = mathChild(pr, "endChr");
      const beg = begEl ? mathMVal(begEl) : "(";
      const end = endEl ? mathMVal(endEl) : ")";
      const sepEl = mathChild(pr, "sepChr");
      const sep = sepEl ? mathMVal(sepEl) : "|";
      const es = mathChildren(el, "e").map(walkKids);
      const escDelim = (d) => (!d ? "." : d === "{" || d === "}" ? `\\${d}` : d);
      // macierz w nawiasach () lub [] → pmatrix / bmatrix
      const firstMat = es.length === 1 && mathChildren(mathChild(el, "e")).length === 1 && mathChildren(mathChild(el, "e"))[0].localName === "m";
      if (firstMat && ((beg === "(" && end === ")") || (beg === "[" && end === "]"))) {
        const env = beg === "[" ? "bmatrix" : "pmatrix";
        const rows = mathChildren(mathChildren(mathChild(el, "e"))[0], "mr").map((mr) => mathChildren(mr, "e").map(walkKids).join(" & ")).join(" \\\\ ");
        return `\\begin{${env}} ${rows} \\end{${env}}`;
      }
      return `\\left${escDelim(beg)} ${es.join(` ${sep} `)} \\right${escDelim(end)}`;
    }
    case "acc": {
      const chr = mathMVal(mathChild(mathChild(el, "accPr"), "chr")) || "\u0302";
      const fn = MATH_ACCENT_REV[chr] || "hat";
      return `\\${fn}${wrapArg(walkKids(mathChild(el, "e")))}`;
    }
    case "bar": {
      const pos = mathMVal(mathChild(mathChild(el, "barPr"), "pos"));
      return `${pos === "bot" ? "\\underline" : "\\overline"}{${walkKids(mathChild(el, "e"))}}`;
    }
    case "m": {
      const rows = mathChildren(el, "mr").map((mr) => mathChildren(mr, "e").map(walkKids).join(" & ")).join(" \\\\ ");
      return `\\begin{matrix} ${rows} \\end{matrix}`;
    }
    case "func": {
      const fName = walkKids(mathChild(el, "fName"));
      const e = walkKids(mathChild(el, "e"));
      return `${fName} ${e}`;
    }
    default:
      return walkKids(el);
  }
}

/**
 * Konwertuje <m:oMath> / <m:oMathPara> na czytelny zapis liniowy.
 * @param {string|Element} ommlXmlOrEl
 * @returns {{ expr: string, display: boolean }}
 */
function ommlToMathLinear(ommlXmlOrEl) {
  const el = ommlParseEl(ommlXmlOrEl);
  if (!el) return { expr: "", display: false };
  const display = el.localName === "oMathPara";
  const expr = ommlNodeToLinear(el).replace(/ {2,}/g, " ").trim();
  return { expr, display };
}

// ── OMML → MathML (podgląd na żywo w oknie edytora równania) ─────────────────

function ommlNodeToMathMl(el) {
  const mk = (tag, ...kids) => {
    const node = document.createElementNS(MATHML_NS, tag);
    kids.flat().forEach((k) => { if (k) node.appendChild(k); });
    return node;
  };
  const mrow = (parent) => {
    const kids = mathChildren(parent).map(ommlNodeToMathMl).filter(Boolean);
    return kids.length === 1 ? kids[0] : mk("mrow", kids);
  };
  if (!el || el.nodeType !== 1) return null;
  switch (el.localName) {
    case "oMathPara":
    case "oMath":
      return mrow(el);
    case "r": {
      const text = mathChildren(el, "t").map((t) => t.textContent || "").join("");
      const sty = mathMVal(mathChild(mathChild(el, "rPr"), "sty"));
      const tag = /^[\d.,]+$/.test(text.trim()) ? "mn" : /^\p{L}+$/u.test(text.trim()) ? "mi" : "mo";
      const node = mk(tag);
      node.textContent = text;
      if (sty === "p" && tag === "mi") node.setAttribute("mathvariant", "normal");
      return node;
    }
    case "f":
      return mk("mfrac", mrow(mathChild(el, "num")), mrow(mathChild(el, "den")));
    case "rad": {
      const degHide = mathMVal(mathChild(mathChild(el, "radPr"), "degHide"));
      const degEl = mathChild(el, "deg");
      const hasDeg = degHide !== "1" && degHide !== "on" && degEl && mathChildren(degEl).length > 0;
      return hasDeg ? mk("mroot", mrow(mathChild(el, "e")), mrow(degEl)) : mk("msqrt", mrow(mathChild(el, "e")));
    }
    case "sSup":
      return mk("msup", mrow(mathChild(el, "e")), mrow(mathChild(el, "sup")));
    case "sSub":
      return mk("msub", mrow(mathChild(el, "e")), mrow(mathChild(el, "sub")));
    case "sSubSup":
      return mk("msubsup", mrow(mathChild(el, "e")), mrow(mathChild(el, "sub")), mrow(mathChild(el, "sup")));
    case "limLow":
      return mk("munder", mrow(mathChild(el, "e")), mrow(mathChild(el, "lim")));
    case "limUpp":
      return mk("mover", mrow(mathChild(el, "e")), mrow(mathChild(el, "lim")));
    case "nary": {
      const pr = mathChild(el, "naryPr");
      const chr = mathMVal(mathChild(pr, "chr")) || "∫";
      const limLoc = mathMVal(mathChild(pr, "limLoc")) || "subSup";
      const op = mk("mo");
      op.textContent = chr;
      op.setAttribute("largeop", "true");
      const subEl = mathChild(el, "sub");
      const supEl = mathChild(el, "sup");
      const hasSub = subEl && mathChildren(subEl).length > 0;
      const hasSup = supEl && mathChildren(supEl).length > 0;
      let head = op;
      if (hasSub && hasSup) head = mk(limLoc === "undOvr" ? "munderover" : "msubsup", op, mrow(subEl), mrow(supEl));
      else if (hasSub) head = mk(limLoc === "undOvr" ? "munder" : "msub", op, mrow(subEl));
      else if (hasSup) head = mk(limLoc === "undOvr" ? "mover" : "msup", op, mrow(supEl));
      const body = mathChild(el, "e");
      return body && mathChildren(body).length ? mk("mrow", head, mrow(body)) : head;
    }
    case "d": {
      const pr = mathChild(el, "dPr");
      const begEl = mathChild(pr, "begChr");
      const endEl = mathChild(pr, "endChr");
      const beg = begEl ? mathMVal(begEl) : "(";
      const end = endEl ? mathMVal(endEl) : ")";
      const open = beg ? mk("mo") : null;
      if (open) { open.textContent = beg; open.setAttribute("stretchy", "true"); }
      const close = end ? mk("mo") : null;
      if (close) { close.textContent = end; close.setAttribute("stretchy", "true"); }
      const kids = [];
      if (open) kids.push(open);
      mathChildren(el, "e").forEach((e, i) => {
        if (i > 0) { const sep = mk("mo"); sep.textContent = "|"; kids.push(sep); }
        kids.push(mrow(e));
      });
      if (close) kids.push(close);
      return mk("mrow", kids);
    }
    case "acc": {
      const chr = mathMVal(mathChild(mathChild(el, "accPr"), "chr")) || "\u0302";
      const mo = mk("mo");
      mo.textContent = chr === "\u20D7" ? "→" : chr === "\u0304" ? "¯" : chr === "\u0302" ? "^" : chr === "\u0303" ? "~" : chr;
      return mk("mover", mrow(mathChild(el, "e")), mo);
    }
    case "bar": {
      const pos = mathMVal(mathChild(mathChild(el, "barPr"), "pos"));
      const mo = mk("mo");
      mo.textContent = "¯";
      return mk(pos === "bot" ? "munder" : "mover", mrow(mathChild(el, "e")), mo);
    }
    case "m": {
      const rows = mathChildren(el, "mr").map((mr) => mk("mtr", mathChildren(mr, "e").map((c) => mk("mtd", mrow(c)))));
      return mk("mtable", rows);
    }
    default:
      return mrow(el);
  }
}

/**
 * Zwraca element <math> (MathML) do podglądu na żywo w oknie równania.
 * @param {string|Element} ommlXmlOrEl
 * @param {boolean} [display]
 * @returns {Element|null}
 */
function ommlToMathMl(ommlXmlOrEl, display = false) {
  const el = ommlParseEl(ommlXmlOrEl);
  if (!el) return null;
  const math = document.createElementNS(MATHML_NS, "math");
  if (display || el.localName === "oMathPara") math.setAttribute("display", "block");
  const body = ommlNodeToMathMl(el);
  if (body) math.appendChild(body);
  return math;
}

function mathLinearToMathMl(expr, opts = {}) {
  const omml = mathLinearToOmml(expr, opts);
  return omml ? ommlToMathMl(omml, !!opts.display) : null;
}

// ── operacje na word/document.xml: mathInsert / mathUpdate ───────────────────

function ensureMathNamespace(doc) {
  const root = doc?.documentElement;
  if (!root) return;
  if (!root.getAttributeNS("http://www.w3.org/2000/xmlns/", "m")) {
    root.setAttributeNS("http://www.w3.org/2000/xmlns/", "xmlns:m", MATH_NS);
  }
}

function applyMathInsertInXml(xml, edit) {
  const doc = composeParse(xml);
  const paragraphs = collectParagraphElements(doc.documentElement, "all");
  const p = paragraphs[edit.index];
  if (!p || !edit.omml) return { xml, count: 0 };
  ensureMathNamespace(doc);
  const runs = extractRunsFromParagraphXml(p);
  const total = previewRunsToPlainText(runs).length;
  const at = Math.max(0, Math.min(total, edit.offset | 0));
  const { before, after } = composeSliceRuns(runs, at, at);
  const island = { island: edit.omml, text: "" };
  applyRunsToParagraphXml(p, [...before, island, ...after]);
  return { xml: composeSerialize(doc), count: 1 };
}

function applyMathUpdateInXml(xml, edit) {
  const doc = composeParse(xml);
  const paragraphs = collectParagraphElements(doc.documentElement, "all");
  const p = paragraphs[edit.index];
  if (!p) return { xml, count: 0 };
  const mathNodes = Array.from(p.childNodes).filter((n) => n.nodeType === 1 && n.namespaceURI === MATH_NS && (n.localName === "oMath" || n.localName === "oMathPara"));
  const target = mathNodes[edit.mathIndex | 0];
  if (!target) return { xml, count: 0 };
  if (!edit.omml) {
    p.removeChild(target);
    return { xml: composeSerialize(doc), count: 1 };
  }
  ensureMathNamespace(doc);
  const frag = composeParse(edit.omml).documentElement;
  if (!frag || frag.namespaceURI !== MATH_NS) return { xml, count: 0 };
  const node = doc.importNode(frag, true);
  if (node.getAttributeNS("http://www.w3.org/2000/xmlns/", "m") === MATH_NS) node.removeAttributeNS("http://www.w3.org/2000/xmlns/", "m");
  if (node.getAttributeNS("http://www.w3.org/2000/xmlns/", "w") === W_NS) node.removeAttributeNS("http://www.w3.org/2000/xmlns/", "w");
  p.replaceChild(node, target);
  return { xml: composeSerialize(doc), count: 1 };
}
