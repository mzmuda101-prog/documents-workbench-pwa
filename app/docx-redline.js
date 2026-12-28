// @ts-check
// docx-redline.js — plik z poprawkami Worda (w:ins / w:del / …Change) z dwóch wersji: „przed” i „po”.
//
// Jeden silnik dla dwóch funkcji:
//   - Śledź zmiany (track-changes.js): przed = stan z chwili włączenia, po = dokument teraz;
//   - Porównaj wersje → „Utwórz dokument z poprawkami” (compare-panel.js): starsza i nowsza.
// Wynik to NOWSZA wersja pliku, w której „Akceptuj wszystkie” daje wersję „po”, a „Odrzuć
// wszystkie” — wersję „przed”. Porównywana jest budowa dokumentu, nie sam tekst:
//   - bloki (akapit, tabela, kontrolka, pole na kilka akapitów) w treści, komórkach, nagłówkach,
//     stopkach i przypisach: dodane → w:ins, usunięte → wracają na swoje miejsce jako w:del;
//   - tabela: wiersz dodany / usunięty = w:trPr/w:ins|del + treść komórek; wiersz o innym układzie
//     komórek (kolumna, scalenie) = stary usunięty, nowy wstawiony; siatka w w:tblGridChange;
//   - akapit zmieniony: różnica słów na kopiach prawdziwych w:r (obraz, przypis, łamanie, symbol
//     to osobne tokeny; pole, wzór i kontrolka — w całości);
//   - format (tylko śledzenie): w:pPrChange, w:rPrChange, w:tblPrChange, w:trPrChange, w:tcPrChange,
//     w:sectPrChange. Przy porównaniu dwóch plików format nie jest śledzony (inne style i numery).
// Usunięta treść wraca ze starej paczki razem z tym, do czego się odwołuje: obraz, link, przypis,
// komentarz — części, których w nowym pliku już nie ma, są do niego dokładane (rlAdopt).
// Cudze poprawki w pliku (opts.keepRevisions, tools/word-oracle/probe-track-others.js):
//   - pisanie we wstawce Anny → wstawka Anny rozcięta, moja wstawka między połówkami,
//   - kasowanie we wstawce Anny → moje usunięcie W JEJ wstawce (w:ins > w:del); moja własna wstawka
//     po prostu znika,
//   - usunięcia Anny zostają na swoim miejscu.
// Na końcu wynik jest sprawdzany (rlVerify): Odrzuć = „przed”, Akceptuj = „po”. Gdy dokładna
// różnica zawiedzie, akapity i tabele idą w całości (stare usunięte, nowe wstawione); czego i tak
// nie da się odwrócić, wraca w `untracked` — wołający ma o tym powiedzieć, nie przemilczeć.

const RL_MARKS = new Set(["bookmarkStart", "bookmarkEnd", "commentRangeStart", "commentRangeEnd", "permStart", "permEnd", "proofErr", "moveFromRangeStart", "moveFromRangeEnd", "moveToRangeStart", "moveToRangeEnd", "customXmlInsRangeStart", "customXmlInsRangeEnd", "customXmlDelRangeStart", "customXmlDelRangeEnd"]);
const RL_WRAP_INSIDE = new Set(["hyperlink", "fldSimple", "smartTag", "customXml", "dir", "bdo"]); // nie mogą stać w w:ins / w:del — poprawka w ich środku
const RL_ON_OFF = new Set(["b", "bCs", "i", "iCs", "caps", "smallCaps", "strike", "dstrike", "outline", "shadow", "emboss", "imprint", "noProof", "vanish", "rtl", "cs", "keepNext", "keepLines", "pageBreakBefore", "widowControl", "contextualSpacing", "bidi", "titlePg", "cantSplit", "tblHeader"]);
// Czego *Change nie obejmuje: podział sekcji, znaczniki poprawek, odwołania nagłówków
const RL_PROP_SKIP = {
  pPr: ["rPr", "sectPr", "pPrChange"], rPr: ["ins", "del", "moveFrom", "moveTo", "rPrChange"],
  sectPr: ["headerReference", "footerReference", "sectPrChange"], tblPr: ["tblPrChange"], tblGrid: ["tblGridChange"],
  tblPrEx: ["tblPrExChange"], trPr: ["ins", "del", "trPrChange"], tcPr: ["cellIns", "cellDel", "cellMerge", "tcPrChange"],
};
const RL_REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const RL_XMLNS = "http://www.w3.org/2000/xmlns/";

const rlIs = (n, name) => !!n && n.nodeType === 1 && n.namespaceURI === W_NS && (!name || n.localName === name);
/** @returns {any[]} */
const rlAllKids = (el) => (el ? Array.from(el.childNodes).filter((n) => n.nodeType === 1) : []);
function rlKids(el) { return rlAllKids(el).filter((n) => n.namespaceURI === W_NS); }
const rlKid = (el, name) => (el ? rlKids(el).find((n) => n.localName === name) : null) || null;
const rlAttr = (el, name) => el.getAttributeNS(W_NS, name) || "";
const rlDeep = (el, name) => Array.from(el.getElementsByTagNameNS(W_NS, name));
function rlEl(doc, name, attrs) {
  const el = doc.createElementNS(W_NS, `w:${name}`);
  Object.entries(attrs || {}).forEach(([k, v]) => el.setAttributeNS(W_NS, `w:${k}`, String(v)));
  return el;
}
const rlParse = (xml) => new DOMParser().parseFromString(xml, "application/xml");
const rlDrop = (n) => n.parentNode?.removeChild(n);
const rlIsCommentRef = (n) => rlIs(n, "r") && rlKids(n).some((c) => c.localName === "commentReference");
// otwarte (+) i zamknięte (−) pola w poddrzewie; pola w treści kształtu liczą się osobno
function rlFieldDepth(n) {
  if (!rlIs(n)) return 0;
  return rlDeep(n, "fldChar").reduce((d, f) => {
    for (let a = f.parentNode; a && a !== n; a = a.parentNode) if (a.localName === "txbxContent") return d;
    const type = rlAttr(f, "fldCharType");
    return d + (type === "begin" ? 1 : type === "end" ? -1 : 0);
  }, 0);
}

// ── postać do porównań ───────────────────────────────────────────────────────
// Ten sam wygląd i treść = ten sam napis, choć w:r są inaczej pocięte, a numery (rsid, id obrazu,
// relacji, przypisu) inne. Znaczniki komentarzy i zakładek pominięte — Word ich nie śledzi.
// side = strona („przed” / „po”): zna swoje relacje i przypisy; fmt: false = bez formatu.
function rlCanon(n, side, fmt = true) {
  if (n.nodeType === 3) return /^(t|delText|instrText|delInstrText|posOffset|align)$/.test(n.parentNode.localName) || n.parentNode.namespaceURI !== W_NS ? n.data : "";
  if (n.nodeType !== 1) return "";
  const w = n.namespaceURI === W_NS, name = n.localName;
  if (w && (RL_MARKS.has(name) || name === "lastRenderedPageBreak" || rlIsCommentRef(n))) return "";
  if (!fmt && w && RL_PROP_SKIP[name]) return "";
  const attrs = Array.from(n.attributes).map((a) => {
    if (a.namespaceURI === RL_XMLNS || /^(rsid\w*|paraId|textId|anchorId|editId|space)$/.test(a.localName)) return "";
    if (a.namespaceURI === RL_REL_NS) return `r=${side.rel(a.value, n.ownerDocument)}`;
    if (w && a.localName === "id" && (name === "footnoteReference" || name === "endnoteReference")) return `id=${side.note(name.slice(0, -9), a.value)}`;
    if (w && a.localName === "val" && (RL_ON_OFF.has(name) ? /^(1|true|on)$/i.test(a.value) : name === "id" && n.parentNode.localName === "sdtPr")) return "";
    if (a.localName === "id" && (name === "docPr" || name === "cNvPr")) return "";
    return `${a.localName}=${a.value}`;
  }).filter(Boolean).sort().join(" ");
  let kids;
  if (w && (/Pr$/.test(name) || name === "tblPrEx")) kids = Array.from(n.childNodes).map((c) => rlCanon(c, side, fmt)).filter(Boolean).sort().join("");
  else kids = rlCanonKids(n, side, fmt);
  if (w && !kids && !attrs && (/Pr$/.test(name) || name === "tblPrEx" || name === "hyperlink")) return "";
  return `<${name}${attrs ? ` ${attrs}` : ""}>${kids}</>`;
}
// Dzieci po kolei; sąsiednie w:r o tym samym formacie = jeden ciąg
function rlCanonKids(box, side, fmt) {
  const out = [];
  /** @type {string | null} */
  let run = null;
  Array.from(box.childNodes).forEach((n) => {
    if (!rlIs(n, "r")) { const s = rlCanon(n, side, fmt); if (s) { out.push(s); run = null; } return; }
    if (rlIsCommentRef(n)) return;
    const pr = rlKid(n, "rPr"), key = `{${pr && fmt ? rlCanon(pr, side, fmt) : ""}}`;
    const s = rlAllKids(n).filter((c) => !rlIs(c, "rPr")).map((c) => (rlIs(c, "t") ? c.textContent : rlCanon(c, side, fmt))).join("");
    if (!s) return;
    out.push(run === key ? s : key + s);
    run = key;
  });
  return out.join("");
}
const rlCanonInline = (p, side, fmt) => Array.from(p.childNodes).filter((n) => !rlIs(n, "pPr")).length ? rlCanonKids(rlWithoutPPr(p), side, fmt) : "";
function rlWithoutPPr(p) { return { childNodes: Array.from(p.childNodes).filter((n) => !rlIs(n, "pPr")) }; }
const rlCanonProps = (pr, side) => (pr ? rlAllKids(pr).filter((c) => !(RL_PROP_SKIP[pr.localName] || []).includes(c.localName)).map((c) => rlCanon(c, side)).sort().join("") : "");

// ── różnica ciągów ───────────────────────────────────────────────────────────
// LCS na tokenach → [{ kind: same|ins|del, tok }]. Zbyt duży akapit — całość: usunięte + wstawione.
function rlDiffTokens(a, b) {
  const ops = window.DwbWasm?.diffStrings?.(a.map((x) => x.key), b.map((x) => x.key));
  if (ops) {
    const sorted = [];
    let i = 0, j = 0;
    for (let k = 0; k < ops.length; k++) {
      const op = ops[k];
      if (op === 0) sorted.push({ kind: "same", tok: b[j++], old: a[i++] });
      else if (op === 1) sorted.push({ kind: "del", tok: a[i++] });
      else sorted.push({ kind: "ins", tok: b[j++] });
    }
    return sorted;
  }
  if ((a.length + 1) * (b.length + 1) > 4_000_000) return [...a.map((tok) => ({ kind: "del", tok })), ...b.map((tok) => ({ kind: "ins", tok }))];
  const w = b.length + 1;
  const grid = new Uint32Array((a.length + 1) * w);
  for (let i = a.length - 1; i >= 0; i--) {
    for (let j = b.length - 1; j >= 0; j--) {
      grid[i * w + j] = a[i].key === b[j].key ? grid[(i + 1) * w + j + 1] + 1 : Math.max(grid[(i + 1) * w + j], grid[i * w + j + 1]);
    }
  }
  const out = [];
  let i = 0, j = 0;
  while (i < a.length || j < b.length) {
    if (i < a.length && j < b.length && a[i].key === b[j].key) { out.push({ kind: "same", tok: b[j], old: a[i] }); i++; j++; }
    else if (j < b.length && (i >= a.length || grid[i * w + j + 1] >= grid[(i + 1) * w + j])) out.push({ kind: "ins", tok: b[j++] });
    else out.push({ kind: "del", tok: a[i++] });
  }
  // usunięcia przed wstawieniami w każdym ciągu zmian (jak Word: „stare” → „nowe”)
  const sorted = [];
  for (let k = 0; k < out.length;) {
    if (out[k].kind === "same") { sorted.push(out[k++]); continue; }
    const block = [];
    while (k < out.length && out[k].kind !== "same") block.push(out[k++]);
    sorted.push(...block.filter((x) => x.kind === "del"), ...block.filter((x) => x.kind === "ins"));
  }
  return sorted;
}

// Wyrównanie list (LCS na dokładnych kluczach). pair(rem, add) układa odcinek, w którym nic nie jest
// takie samo; domyślnie usunięty + dodany obok siebie (po równo) → „zmieniony”.
function rlAlign(oldKeys, newKeys, pair = rlPairInOrder) {
  const n = oldKeys.length, m = newKeys.length;
  const raw = [];
  const ops = window.DwbWasm?.diffStrings?.(oldKeys, newKeys);
  if (ops) {
    let i = 0, j = 0;
    for (let k = 0; k < ops.length; k++) {
      const op = ops[k];
      if (op === 0) raw.push({ kind: "same", o: i++, n: j++ });
      else if (op === 1) raw.push({ kind: "removed", o: i++ });
      else raw.push({ kind: "added", n: j++ });
    }
  } else if ((n + 1) * (m + 1) > 12_000_000) { // bardzo długie dokumenty — po kolei, bez dopasowania
    const rows = [];
    for (let i = 0; i < Math.max(n, m); i++) rows.push(i < n && i < m ? { kind: oldKeys[i] === newKeys[i] ? "same" : "changed", o: i, n: i } : i < m ? { kind: "added", n: i } : { kind: "removed", o: i });
    return rows;
  } else {
    const w = m + 1;
    const grid = new Uint32Array((n + 1) * w);
    for (let i = n - 1; i >= 0; i--) for (let j = m - 1; j >= 0; j--) grid[i * w + j] = oldKeys[i] === newKeys[j] ? grid[(i + 1) * w + j + 1] + 1 : Math.max(grid[(i + 1) * w + j], grid[i * w + j + 1]);
    let i = 0, j = 0;
    while (i < n || j < m) {
      if (i < n && j < m && oldKeys[i] === newKeys[j]) { raw.push({ kind: "same", o: i++, n: j++ }); }
      else if (j < m && (i >= n || grid[i * w + j + 1] >= grid[(i + 1) * w + j])) raw.push({ kind: "added", n: j++ });
      else raw.push({ kind: "removed", o: i++ });
    }
  }
  const rows = [];
  for (let k = 0; k < raw.length;) {
    if (raw[k].kind === "same") { rows.push(raw[k++]); continue; }
    const rem = [], add = [];
    while (k < raw.length && raw[k].kind !== "same") (raw[k].kind === "removed" ? rem : add).push(raw[k++]);
    rows.push(...pair(rem.map((r) => r.o), add.map((r) => r.n)));
  }
  return rows;
}
function rlPairInOrder(rem, add) {
  const pairs = Math.min(rem.length, add.length);
  const rows = [];
  for (let x = 0; x < pairs; x++) rows.push({ kind: "changed", o: rem[x], n: add[x] });
  rem.slice(pairs).forEach((o) => rows.push({ kind: "removed", o }));
  add.slice(pairs).forEach((n) => rows.push({ kind: "added", n }));
  return rows;
}
// Odcinek zmian z oceną podobieństwa: sim(o, n) 0…1, najlepszy układ par bez krzyżowania; to, co
// zostało między parami, łączy się po kolei, gdy loose(o, n) pozwala.
function rlPairSimilar(rem, add, sim, loose) {
  const rows = [];
  const rest = (r, a) => {
    let i = 0, j = 0;
    while (i < r.length && j < a.length) {
      if (loose(r[i], a[j])) rows.push({ kind: "changed", o: r[i++], n: a[j++] });
      else if (r.slice(i).some((o) => loose(o, a[j]))) rows.push({ kind: "removed", o: r[i++] });
      else rows.push({ kind: "added", n: a[j++] });
    }
    while (i < r.length) rows.push({ kind: "removed", o: r[i++] });
    while (j < a.length) rows.push({ kind: "added", n: a[j++] });
  };
  if (!rem.length || !add.length || rem.length * add.length > 40_000) { rest(rem, add); return rows; }
  const w = add.length + 1;
  const best = new Float64Array((rem.length + 1) * w), s = new Float64Array(rem.length * w);
  for (let i = rem.length - 1; i >= 0; i--) for (let j = add.length - 1; j >= 0; j--) {
    const v = sim(rem[i], add[j]);
    s[i * w + j] = v >= 0.35 ? v : 0;
    best[i * w + j] = Math.max(best[(i + 1) * w + j], best[i * w + j + 1], s[i * w + j] ? s[i * w + j] + best[(i + 1) * w + j + 1] : 0);
  }
  let i = 0, j = 0, i0 = 0, j0 = 0;
  while (i < rem.length && j < add.length) {
    const v = s[i * w + j];
    if (v && best[i * w + j] === v + best[(i + 1) * w + j + 1]) { rest(rem.slice(i0, i), add.slice(j0, j)); rows.push({ kind: "changed", o: rem[i], n: add[j] }); i0 = ++i; j0 = ++j; }
    else if (best[i * w + j] === best[(i + 1) * w + j]) i++;
    else j++;
  }
  rest(rem.slice(i0), add.slice(j0));
  return rows;
}
const rlWords = (s) => String(s).toLowerCase().match(/[\p{L}\p{N}]+|\u0001\w+/gu) || [];
function rlDice(a, b) {
  if (!a.length && !b.length) return 1;
  const left = new Map();
  a.forEach((x) => left.set(x, (left.get(x) || 0) + 1));
  let hit = 0;
  b.forEach((x) => { const n = left.get(x); if (n) { hit++; left.set(x, n - 1); } });
  return (2 * hit) / (a.length + b.length);
}

// ── znaczniki poprawek ───────────────────────────────────────────────────────
function rlRevision(state, kind) {
  const el = rlEl(state.doc, kind, kind === "tblGridChange" ? { id: state.nextId++ } : { id: state.nextId++, author: state.author, date: state.date });
  state.fresh.add(el);
  return el;
}
const rlIsMine = (state, rev) => rlAttr(rev, "author") === state.author;

// w:t → w:delText, w:instrText → w:delInstrText (w poddrzewie; tekst kształtu zostaje, jak w Wordzie)
function rlToDeleted(node) {
  const doc = node.ownerDocument;
  [["t", "delText"], ["instrText", "delInstrText"]].forEach(([from, to]) => {
    rlDeep(node, from).forEach((t) => {
      for (let a = t.parentNode; a && a !== node; a = a.parentNode) if (a.localName === "txbxContent") return;
      const d = rlEl(doc, to);
      if (t.getAttribute("xml:space") || /^\s|\s$/.test(t.textContent)) d.setAttributeNS("http://www.w3.org/XML/1998/namespace", "xml:space", "preserve");
      d.textContent = t.textContent;
      t.parentNode.replaceChild(d, t);
    });
  });
}

function rlEnsurePPr(state, p) {
  let pPr = rlKid(p, "pPr");
  if (!pPr) { pPr = rlEl(state.doc, "pPr"); p.insertBefore(pPr, p.firstChild); }
  return pPr;
}
function rlEnsureMarkRPr(state, p) {
  const pPr = rlEnsurePPr(state, p);
  let rPr = rlKid(pPr, "rPr");
  if (!rPr) {
    rPr = rlEl(state.doc, "rPr");
    pPr.insertBefore(rPr, rlKids(pPr).find((n) => n.localName === "sectPr" || n.localName === "pPrChange") || null);
  }
  return rPr;
}
// Znacznik akapitu wstawiony / usunięty: w:pPr/w:rPr/w:ins|del (w:ins przed w:del, na początku w:rPr)
function rlMarkParagraph(state, p, kind) {
  const rPr = rlEnsureMarkRPr(state, p);
  if (rlKid(rPr, kind)) return;
  rPr.insertBefore(rlRevision(state, kind), kind === "del" && rlKid(rPr, "ins") ? rlKid(rPr, "ins").nextSibling : rPr.firstChild);
}

// Cała treść pojemnika (akapit, link…) jako moja wstawka / usunięcie
function rlWrapInline(state, box, kind) {
  /** @type {any} */
  let group = null;
  Array.from(box.childNodes).forEach((n) => {
    if (n.nodeType !== 1 || rlIs(n, "pPr") || (rlIs(n) && (RL_MARKS.has(n.localName) || /Pr$/.test(n.localName)))) return;
    if (rlIs(n, "del") || rlIs(n, "moveFrom")) { group = null; return; } // cudze usunięcie zostaje
    if (rlIs(n, "ins") || rlIs(n, "moveTo")) {
      group = null;
      if (kind === "del") { if (rlIsMine(state, n)) rlDrop(n); else rlWrapInline(state, n, kind); }
      return;
    }
    if (rlIs(n) && RL_WRAP_INSIDE.has(n.localName)) { group = null; rlWrapInline(state, n, kind); return; }
    if (kind === "del") rlToDeleted(n);
    if (!group) { group = rlRevision(state, kind); box.insertBefore(group, n); }
    group.appendChild(n);
  });
}

const rlRows = (tbl) => rlKids(tbl).flatMap((n) => (n.localName === "tr" ? [n] : n.localName === "sdt" || n.localName === "customXml" ? rlRows(rlKid(n, "sdtContent") || n) : []));
const rlCells = (tr) => rlKids(tr).flatMap((n) => (n.localName === "tc" ? [n] : n.localName === "sdt" || n.localName === "customXml" ? rlCells(rlKid(n, "sdtContent") || n) : []));

// Cały blok (akapit, tabela, kontrolka) jako wstawiony / usunięty
function rlMarkBlock(state, n, kind) {
  if (rlIs(n, "p")) { rlWrapInline(state, n, kind); rlMarkParagraph(state, n, kind); }
  else if (rlIs(n, "tbl")) rlRows(n).forEach((tr) => rlMarkRow(state, tr, kind));
  else if (rlIs(n, "sdt") || rlIs(n, "customXml")) {
    const box = rlKid(n, "sdtContent") || n;
    rlKids(box).forEach((c) => rlMarkBlock(state, c, kind));
    // sama kontrolka: początek i koniec znacznika osobno, jak zapisuje Word — bez tego zostaje po niej pusta ramka
    const range = kind === "del" ? "customXmlDelRange" : "customXmlInsRange";
    const pair = () => {
      const id = String(state.nextId++);
      return [rlEl(state.doc, `${range}Start`, { id, author: state.author, date: state.date }), rlEl(state.doc, `${range}End`, { id })];
    };
    const [open, opened] = pair(), [close, closed] = pair();
    n.parentNode.insertBefore(open, n);
    box.insertBefore(opened, rlKids(box).find((c) => !/Pr$/.test(c.localName)) || null);
    box.appendChild(close);
    n.parentNode.insertBefore(closed, n.nextSibling);
  }
}
function rlMarkRow(state, tr, kind) {
  let trPr = rlKid(tr, "trPr");
  if (!trPr) { trPr = rlEl(state.doc, "trPr"); tr.insertBefore(trPr, rlKid(tr, "tblPrEx")?.nextSibling || (rlKid(tr, "tblPrEx") ? null : tr.firstChild)); }
  if (!rlKid(trPr, kind)) trPr.insertBefore(rlRevision(state, kind), (kind === "ins" && rlKid(trPr, "del")) || rlKid(trPr, "trPrChange"));
  rlCells(tr).forEach((tc) => rlKids(tc).forEach((c) => rlMarkBlock(state, c, kind)));
}

// Zmienione właściwości: poprzednia wersja w w:<tag>Change. Cudza, starsza zmiana formatu zostaje —
// odrzucenie i tak wraca do najstarszej (jak w Wordzie).
function rlTrackProps(state, newPr, oldPr, tag) {
  if (rlKid(newPr, `${tag}Change`)) return;
  const older = rlKid(oldPr, `${tag}Change`);
  if (older) { newPr.appendChild(state.doc.importNode(older, true)); return; }
  const change = rlRevision(state, `${tag}Change`);
  const box = rlEl(state.doc, tag);
  if (oldPr) rlAllKids(oldPr).filter((c) => !RL_PROP_SKIP[tag].includes(c.localName)).forEach((c) => box.appendChild(state.doc.importNode(c, true)));
  change.appendChild(box);
  newPr.appendChild(change);
}
// Para elementów z tymi samymi właściwościami w środku; ensure() tworzy brakujące w nowej wersji
function rlPairProps(state, newBox, oldBox, tag, ensure) {
  if (!state.fmt) return false;
  const now = rlKid(newBox, tag), was = rlKid(oldBox, tag);
  if (rlCanonProps(now, state.now) === rlCanonProps(was, state.was)) return false;
  rlTrackProps(state, now || ensure(), was, tag);
  state.touched = true;
  return true;
}

// ── treść ze starej paczki ───────────────────────────────────────────────────
// Kopia węzła z wersji „przed” w dokumencie „po”: relacje, przypisy, komentarze i zakładki
// wskazują na istniejące rzeczy — te, których już nie ma, dokłada do nowej paczki.
// Numery relacji (link, obraz) w skopiowanym poddrzewie: każda część pliku ma własną listę
function rlAdoptRels(state, node, part) {
  [node, ...Array.from(node.getElementsByTagName("*"))].forEach((n) => Array.from(n.attributes).filter((a) => a.namespaceURI === RL_REL_NS).forEach((a) => { a.value = state.adoptRel(a.value, part); }));
}
function rlAdopt(state, oldNode) {
  const node = state.doc.importNode(oldNode, true);
  const all = [node, ...Array.from(node.getElementsByTagName("*"))];
  rlAdoptRels(state, node, state.was.partOfDoc.get(oldNode.ownerDocument).name);
  for (const n of all) {
    if (!rlIs(n)) continue;
    const name = n.localName;
    // ten sam akapit stoi już w nowej wersji (wiersz o innym układzie komórek) — identyfikator musi być jeden
    if (name === "p" && state.paraIds.has(n.getAttributeNS(W14_NS, "paraId"))) ["paraId", "textId"].forEach((a) => n.removeAttributeNS(W14_NS, a));
    if (name === "footnoteReference" || name === "endnoteReference") n.setAttributeNS(W_NS, "w:id", state.adoptNote(name.slice(0, -9), rlAttr(n, "id")));
    else if (/^comment(Reference|RangeStart|RangeEnd)$/.test(name) || /^bookmark(Start|End)$/.test(name)) {
      const id = name.startsWith("comment") ? state.adoptComment(rlAttr(n, "id")) : state.adoptBookmark(rlAttr(n, "id"));
      if (id != null) { n.setAttributeNS(W_NS, "w:id", id); continue; }
      if (n === node) return null;
      rlDrop(name === "commentReference" && rlKids(n.parentNode).every((c) => c === n || c.localName === "rPr") && n.parentNode !== node ? n.parentNode : n);
    } else if (RL_MARKS.has(name)) { if (n === node) return null; rlDrop(n); }
  }
  return node;
}

// ── akapit ───────────────────────────────────────────────────────────────────
// Atomy: tekst w:t, inny element w:r (łamanie, obraz, przypis…), całość nie do pocięcia (pole,
// kontrolka, wzór, cudze usunięcie) i znaczniki (komentarz, zakładka). null = pole bez końca w akapicie.
function rlAtoms(p, side) {
  const out = [];
  const walk = (box, ctx) => {
    /** @type {any} */
    let field = null, depth = 0;
    for (const n of rlAllKids(box)) {
      if (field) {
        field.nodes.push(n);
        depth += rlFieldDepth(n);
        if (depth <= 0) { field.key = field.nodes.map((x) => rlCanon(x, side)).join(""); field = null; }
        continue;
      }
      if (rlIs(n, "pPr")) continue;
      if (rlIs(n) && RL_MARKS.has(n.localName)) {
        if (n.localName !== "proofErr") out.push({ ...ctx, kind: "mark", nodes: [n], key: `\u0002${n.localName}:${n.localName.startsWith("bookmark") ? side.bookmarks.get(rlAttr(n, "id")) : rlAttr(n, "id")}` });
      } else if (rlIsCommentRef(n)) out.push({ ...ctx, kind: "comment", nodes: [n], key: `\u0002ref:${rlAttr(rlDeep(n, "commentReference")[0], "id")}` });
      else if (rlIs(n, "r")) {
        if (rlDeep(n, "fldChar").length && rlKids(n).some((c) => c.localName === "fldChar")) {
          depth = rlFieldDepth(n);
          const atom = { ...ctx, kind: "whole", nodes: [n], key: rlCanon(n, side) };
          out.push(atom);
          if (depth > 0) field = atom;
          continue;
        }
        rlAllKids(n).forEach((c) => {
          if (rlIs(c, "rPr") || rlIs(c, "lastRenderedPageBreak")) return;
          if (rlIs(c, "t")) { if (c.textContent) out.push({ ...ctx, kind: "text", run: n, text: c.textContent }); }
          else {
            const ref = rlIs(c) && /^(foot|end)noteReference$/.test(c.localName) ? `\u0001${c.localName}:${side.noteKey(c.localName.slice(0, -9), rlAttr(c, "id"))}` : null;
            out.push({ ...ctx, kind: "node", run: n, child: c, key: ref || `\u0001${rlCanon(c, side)}` });
          }
        });
      } else if (rlIs(n, "hyperlink")) walk(n, { ...ctx, link: n, linkKey: rlCanon(n.cloneNode(false), side) || "link" });
      else if (rlIs(n, "ins") || rlIs(n, "moveTo")) walk(n, { ...ctx, rev: n, revKey: rlCanon(n.cloneNode(false), side) });
      else out.push({ ...ctx, kind: "whole", nodes: [n], key: rlCanon(n, side) });
    }
    if (field) throw new Error("pole bez końca");
  };
  walk(p, { link: null, linkKey: "", rev: null, revKey: "" });
  return out;
}
// Słowa, odstępy, znaki interpunkcji — bez względu na granice w:r (słowo pogrubione w połowie to
// jedno słowo z dwóch kawałków). Tekst w cudzej wstawce ≠ ten sam tekst poza nią.
function rlTokens(atoms) {
  const out = [];
  for (let i = 0; i < atoms.length;) {
    const at = atoms[i];
    const ctx = `${at.linkKey}\u0003${at.revKey}\u0003`;
    if (at.kind !== "text") { out.push({ key: at.kind === "mark" || at.kind === "comment" ? at.key : ctx + at.key, atom: at }); i++; continue; }
    const run = [];
    while (i < atoms.length && atoms[i].kind === "text" && `${atoms[i].linkKey}\u0003${atoms[i].revKey}\u0003` === ctx) run.push(atoms[i++]);
    let k = 0, off = 0;
    for (const word of run.map((x) => x.text).join("").match(/\s+|[\p{L}\p{N}_'’]+|[^\s\p{L}\p{N}_'’]/gu) || []) {
      const pieces = [];
      for (let left = word.length; left > 0;) {
        const take = Math.min(left, run[k].text.length - off);
        if (take) pieces.push({ atom: run[k], text: run[k].text.slice(off, off + take) });
        left -= take; off += take;
        if (off >= run[k].text.length) { k++; off = 0; }
      }
      out.push({ key: ctx + word, pieces });
    }
  }
  return out;
}

// Akapit od nowa z różnicy słów. Zwraca false, gdy się nie da (pole bez końca).
function rlRewriteParagraph(state, newP, oldP) {
  let was, now;
  try { was = rlTokens(rlAtoms(oldP, state.was)); now = rlTokens(rlAtoms(newP, state.now)); } catch (_) { return false; }
  const { doc } = state;
  const items = []; // { kind, link, rev, plain?, nodes }
  /** @type {any} */
  let cur = null;
  const rPrOf = (r) => rlKid(r, "rPr");
  // kawałek w:r: kopia jego formatu + treść; kolejne z tego samego w:r i tej samej poprawki — razem
  const piece = (kind, atom, content, oldAtom) => {
    if (kind === "del" && atom.rev && rlIsMine(state, atom.rev)) return; // moja własna wstawka po prostu znika
    const fmtKey = kind === "same" && state.fmt && oldAtom && rlCanonProps(rPrOf(atom.run), state.now) !== rlCanonProps(rPrOf(oldAtom.run), state.was) ? rPrOf(oldAtom.run) || "brak" : null;
    if (!cur || cur.kind !== kind || cur.run !== atom.run || cur.fmtKey !== fmtKey) {
      const r = rlEl(doc, "r");
      const pr = rPrOf(atom.run);
      if (pr) r.appendChild(doc.importNode(pr, true));
      if (fmtKey) {
        let rPr = rPrOf(r);
        if (!rPr) { rPr = rlEl(doc, "rPr"); r.appendChild(rPr); }
        rlTrackProps(state, rPr, fmtKey === "brak" ? null : fmtKey, "rPr");
      }
      cur = { kind, run: atom.run, fmtKey, link: atom.link, linkKey: atom.linkKey, linkOld: kind === "del", rev: kind === "ins" && !(atom.rev && rlIsMine(state, atom.rev)) ? null : atom.rev, nodes: [r] };
      cur.revKey = cur.rev ? atom.revKey : "";
      if (kind === "ins" && cur.rev) cur.kind = "same"; // dalej w mojej własnej wstawce
      items.push(cur);
      cur = { ...cur, kind, item: cur };
    }
    const r = cur.nodes[0];
    if (typeof content !== "string") { r.appendChild(content); return; }
    const tag = kind === "del" ? "delText" : "t";
    let t = r.lastChild;
    if (!rlIs(t, tag)) { t = rlEl(doc, tag); r.appendChild(t); }
    t.textContent += content;
    if (/^\s|\s$/.test(t.textContent)) t.setAttributeNS("http://www.w3.org/XML/1998/namespace", "xml:space", "preserve");
  };
  const whole = (kind, atom) => {
    cur = null;
    const own = atom.rev && rlIsMine(state, atom.rev);
    if (kind === "del" && own) return;
    let nodes = kind === "del" ? atom.nodes.map((n) => rlAdopt(state, n)).filter(Boolean) : atom.nodes;
    const base = { link: atom.link, linkKey: atom.linkKey, linkOld: kind === "del", rev: kind === "ins" && !own ? null : atom.rev, revKey: kind === "ins" && !own ? "" : atom.revKey };
    if (kind !== "same" && !(kind === "ins" && own) && (atom.kind === "whole" || (atom.kind === "comment" && kind === "del"))) {
      const box = rlEl(doc, "p");
      nodes.forEach((n) => box.appendChild(n));
      rlWrapInline(state, box, kind);
      nodes = Array.from(box.childNodes);
    }
    if (nodes.length) items.push({ ...base, kind: "same", nodes });
  };
  rlDiffTokens(was, now).forEach(({ kind, tok, old }) => {
    if (tok.atom) {
      if (tok.atom.kind === "node") piece(kind, tok.atom, kind === "del" ? rlAdopt(state, tok.atom.child) : tok.atom.child.cloneNode(true), old?.atom);
      else whole(kind, tok.atom);
      return;
    }
    if (kind !== "same") { tok.pieces.forEach((x) => piece(kind, x.atom, x.text)); return; }
    // to samo słowo: kawałki obu stron na wspólnych granicach — każdy ze swoim formatem „przed”
    let a = 0, off = 0;
    tok.pieces.forEach((x) => {
      for (let i = 0; i < x.text.length;) {
        const o = old.pieces[a], take = Math.min(x.text.length - i, o.text.length - off);
        piece("same", x.atom, x.text.slice(i, i + take), o.atom);
        i += take; off += take;
        if (off >= o.text.length) { a++; off = 0; }
      }
    });
  });
  // akapit z listy: link → cudza wstawka → moja poprawka → fragment
  Array.from(newP.childNodes).filter((n) => !rlIs(n, "pPr")).forEach((n) => newP.removeChild(n));
  const shell = (el, old) => { const c = old ? rlAdopt(state, el.cloneNode(false)) : el.cloneNode(false); return c; };
  let /** @type {any} */ link = null, linkKey = "", /** @type {any} */ rev = null, revKey = "", /** @type {any} */ wrap = null;
  items.forEach((it) => {
    if (it.linkKey !== linkKey) { link = it.link ? newP.appendChild(shell(it.link, it.linkOld)) : null; linkKey = it.linkKey; rev = wrap = null; revKey = ""; }
    if (it.revKey !== revKey) { rev = it.rev ? (link || newP).appendChild(shell(it.rev, it.linkOld)) : null; revKey = it.revKey; wrap = null; }
    const box = rev || link || newP;
    if (it.kind === "same") { wrap = null; it.nodes.forEach((n) => box.appendChild(n)); return; }
    if (!wrap || wrap.localName !== it.kind) wrap = box.appendChild(rlRevision(state, it.kind));
    it.nodes.forEach((n) => wrap.appendChild(n));
  });
  return true;
}

// Stara treść usunięta, nowa wstawiona — w tym samym akapicie
function rlReplaceInline(state, newP, oldP) {
  const old = rlAdopt(state, oldP);
  rlWrapInline(state, old, "del");
  rlWrapInline(state, newP, "ins");
  const at = Array.from(newP.childNodes).find((n) => !rlIs(n, "pPr")) || null;
  Array.from(old.childNodes).filter((n) => !rlIs(n, "pPr")).forEach((n) => newP.insertBefore(n, at));
}

// Sekcja bez własnego nagłówka bierze go z poprzedniej. Wstawienie / usunięcie podziału sekcji przenosi
// odwołanie do innej sekcji, a tego w:sectPrChange nie obejmuje — więc odwołania wpisujemy wprost.
const rlSects = (doc) => rlDeep(doc.documentElement, "sectPr").filter((s) => s.parentNode.localName !== "sectPrChange");
const rlRefs = (s) => rlKids(s).filter((c) => /^(header|footer)Reference$/.test(c.localName));
function rlFillRefs(doc) {
  const seen = new Map();
  rlSects(doc).forEach((s) => {
    const own = new Set();
    rlRefs(s).forEach((r) => { const k = `${r.localName}:${rlAttr(r, "type")}`; own.add(k); seen.set(k, r); });
    seen.forEach((r, k) => { if (!own.has(k)) s.insertBefore(r.cloneNode(true), s.firstChild); });
  });
}
const rlSectOf = (p) => rlKid(rlKid(p, "pPr"), "sectPr");
function rlPairParagraph(state, oldP, newP) {
  if (rlCanon(oldP, state.was) === rlCanon(newP, state.now)) return;
  if (!!rlSectOf(oldP) !== !!rlSectOf(newP)) { // doszedł albo zniknął koniec sekcji — tego nie zapisze w:pPrChange
    rlInsertDeleted(state, oldP, newP.parentNode, newP);
    rlMarkBlock(state, newP, "ins");
    state.stats.changed++;
    return;
  }
  state.touched = false;
  if (rlCanonInline(oldP, state.was, state.fmt) !== rlCanonInline(newP, state.now, state.fmt)) {
    if (state.coarse || !rlRewriteParagraph(state, newP, oldP)) rlReplaceInline(state, newP, oldP);
    state.touched = true;
  }
  rlPairProps(state, newP, oldP, "pPr", () => rlEnsurePPr(state, newP));
  if (state.fmt) {
    const a = rlKid(rlKid(oldP, "pPr"), "rPr"), b = rlKid(rlKid(newP, "pPr"), "rPr");
    if (rlCanonProps(a, state.was) !== rlCanonProps(b, state.now)) { rlTrackProps(state, rlEnsureMarkRPr(state, newP), a, "rPr"); state.touched = true; }
    if (rlSectOf(oldP)) rlPairProps(state, rlKid(newP, "pPr"), rlKid(oldP, "pPr"), "sectPr");
  }
  if (state.touched) state.stats.changed++;
}

// ── bloki ────────────────────────────────────────────────────────────────────
// Bloki pojemnika; pole na kilka akapitów (spis treści) = jeden blok, żeby nie powstało pół pola
function rlBlocks(box) {
  const out = [];
  /** @type {{ type: string, nodes: any[] } | null} */
  let group = null, depth = 0;
  rlAllKids(box).forEach((n) => {
    if (!group && rlIs(n) && (RL_MARKS.has(n.localName) || /^(tcPr|sectPr|sdtPr|sdtEndPr)$/.test(n.localName))) return;
    const d = rlFieldDepth(n);
    if (group) { group.nodes.push(n); depth += d; if (depth <= 0) group = null; return; }
    const b = { type: rlIs(n) && /^(p|tbl|sdt)$/.test(n.localName) ? n.localName : "other", nodes: [n] };
    out.push(b);
    if (d > 0) { group = b; depth = d; }
  });
  out.forEach((b) => { if (b.nodes.length > 1) b.type = "field"; });
  if (group) { // pole bez końca (uszkodzony plik) — każdy akapit osobno
    const b = out.pop();
    b.nodes.forEach((n) => out.push({ type: rlIs(n) && /^(p|tbl|sdt)$/.test(n.localName) ? n.localName : "other", nodes: [n] }));
  }
  return out;
}
// Tekst do dopasowania: litery + miejsca obrazów, przypisów itp.
function rlPlain(n) {
  if (rlIs(n, "t")) return n.textContent;
  if (rlIs(n, "tab") && rlIs(n.parentNode, "r")) return "\t";
  if (!rlIs(n)) return n.nodeType === 1 ? ` \u0001${n.localName} ` : "";
  if (/^(pPr|rPr|del|moveFrom|instrText|tblPr|tblGrid|trPr|tcPr|sdtPr)$/.test(n.localName) || RL_MARKS.has(n.localName)) return "";
  if (/^(drawing|pict|object|footnoteReference|endnoteReference|sym|fldChar)$/.test(n.localName)) return ` \u0001${n.localName} `;
  return Array.from(n.childNodes).map(rlPlain).join(/^(p|tc)$/.test(n.localName) ? "" : "");
}
const rlRowShape = (tr) => rlCells(tr).map((tc) => rlAttr(rlKid(rlKid(tc, "tcPr"), "gridSpan") || tc, "val") || "1").join(",");
const rlShapeOf = (tbl) => rlRows(tbl).map(rlRowShape).join(";");
const rlBlockText = (b) => b.nodes.map((n) => (rlIs(n, "tbl") ? rlRows(n).flatMap(rlCells).map((c) => rlKids(c).map(rlPlain).join(" ")).join(" ") : rlPlain(n))).join(" ");

function rlInsertDeleted(state, oldNode, box, before) {
  const c = rlAdopt(state, oldNode);
  if (!c) return null; // znacznik zakładki, która dalej jest w dokumencie
  box.insertBefore(c, before);
  rlMarkBlock(state, c, "del");
  return c;
}

// Ostatni znak akapitu w miejscu (dokument, komórka, przypis) nie da się w Wordzie ani usunąć, ani
// wstawić. Dlatego, jak Word: znacznik dostaje akapit POPRZEDNI, a ostatni przejmuje wygląd tego,
// z którym się połączy (poprzedni wygląd w w:pPrChange).
function rlShiftLastMark(state, box, rows, was, now) {
  let k = rows.length - 1;
  const kind = rows[k]?.o == null ? "ins" : "del";
  const blockOf = (r) => (kind === "ins" ? now[r.n] : was[r.o]);
  while (k >= 0 && (kind === "ins" ? rows[k].o == null : rows[k].n == null)) k--;
  if (k < 0 || k === rows.length - 1 || rows[k].o == null || rows[k].n == null || blockOf(rows[rows.length - 1]).type !== "p") return;
  const [o, n] = [was[rows[k].o], now[rows[k].n]];
  if (o.type !== "p" || n.type !== "p") return;
  const keep = n.nodes[0];
  const last = rlKids(box).filter((c) => c.localName === "p").pop();
  if (!last || last === keep || rlSectOf(keep) || rlSectOf(last) || rlSectOf(o.nodes[0])) return;
  const mark = rlKid(rlKid(rlKid(last, "pPr"), "rPr"), kind);
  if (!mark) return;
  // wygląd ostatniego akapitu: „po” zostaje, „przed” idzie do *Change (przy usunięciu „po” = akapit, który został)
  const from = rlKid(kind === "del" ? keep : last, "pPr"), before = rlKid(kind === "del" ? last : o.nodes[0], "pPr");
  // Wcześniejsza propozycja wyglądu (np. Anny): akapit mieści tylko jedną. Ten sam wygląd i ta sama propozycja —
  // jedzie dalej; inaczej znacznik zostaje na ostatnim akapicie (w Wordzie po Odrzuć będzie za nim pusty wiersz,
  // ale cudza propozycja nie ginie).
  const waiting = (pr) => [rlKid(pr, "pPrChange"), rlKid(rlKid(pr, "rPr"), "rPrChange")].map((c) => (c && !state.fresh.has(c) ? `${rlAttr(c, "author")}:${rlCanonProps(rlAllKids(c)[0], state.was)}` : "")).join("|");
  const look = (pr, side) => `${rlCanonProps(pr, side)}|${rlCanonProps(rlKid(pr, "rPr"), side)}|${waiting(pr)}`;
  const pending = waiting(from) !== "|" || waiting(before) !== "|";
  if (pending && look(from, state.now) !== look(before, state.was)) return;
  rlDrop(mark);
  rlMarkParagraph(state, keep, kind);
  if (pending && kind === "ins") return; // ma już i wygląd, i propozycję
  const side = kind === "del" ? state.now : state.was;
  const next = from ? from.cloneNode(true) : rlEl(state.doc, "pPr");
  if (pending) { // usunięty koniec o tym samym wyglądzie i propozycji
    const r = rlKid(next, "rPr");
    ["ins", "del"].forEach((t) => { const c = rlKid(r, t); if (c) rlDrop(c); });
    rlDrop(rlKid(last, "pPr"));
    last.insertBefore(next, last.firstChild);
    return;
  }
  const old = before ? state.doc.importNode(before, true) : null;
  [next, old].forEach((pr) => { if (pr) { ["pPrChange", "sectPr"].forEach((t) => { const c = rlKid(pr, t); if (c) rlDrop(c); }); const r = rlKid(pr, "rPr"); if (r) ["ins", "del", "rPrChange"].forEach((t) => { const c = rlKid(r, t); if (c) rlDrop(c); }); } });
  if (rlKid(last, "pPr")) rlDrop(rlKid(last, "pPr"));
  last.insertBefore(next, last.firstChild);
  if (rlCanonProps(next, state.now) !== rlCanonProps(old, side)) rlTrackProps(state, next, old, "pPr");
  const [r1, r0] = [rlKid(next, "rPr"), rlKid(old, "rPr")];
  if (rlCanonProps(r1, state.now) !== rlCanonProps(r0, side)) rlTrackProps(state, rlEnsureMarkRPr(state, last), r0, "rPr");
}

function rlDiffBlocks(state, oldBox, newBox) {
  const was = rlBlocks(oldBox), now = rlBlocks(newBox);
  const key = (b, side) => (b.type === "p" ? `p:${rlPlain(b.nodes[0])}` : `${b.type}:${b.nodes.map((n) => rlCanon(n, side)).join("")}`);
  const words = (b) => (b.words ||= rlWords(rlBlockText(b)));
  const sim = (o, n) => {
    const a = was[o], b = now[n];
    if (a.type !== b.type || a.type === "other" || a.type === "field") return 0;
    if (a.type === "sdt" && rlCanonSdtPr(a.nodes[0], state.was) !== rlCanonSdtPr(b.nodes[0], state.now)) return 0;
    const dice = rlDice(words(a), words(b));
    return a.type === "tbl" && rlShapeOf(a.nodes[0]) === rlShapeOf(b.nodes[0]) ? Math.max(0.5, dice) : dice;
  };
  const loose = (o, n) => was[o].type === "p" && now[n].type === "p";
  // całe bloki: stare, potem nowe; ostatnie akapity razem, bo końcowego znaku akapitu nie da się usunąć ani wstawić
  const pairCoarse = (r, a) => {
    const [o, n] = [r[r.length - 1], a[a.length - 1]];
    const both = o === was.length - 1 && n === now.length - 1 && loose(o, n);
    return [...(both ? r.slice(0, -1) : r).map((x) => ({ kind: "removed", o: x })), ...(both ? a.slice(0, -1) : a).map((x) => ({ kind: "added", n: x })), ...(both ? [{ kind: "changed", o, n }] : [])];
  };
  const rows = state.coarse
    ? rlAlign(was.map((b) => b.nodes.map((n) => rlCanon(n, state.was)).join("")), now.map((b) => b.nodes.map((n) => rlCanon(n, state.now)).join("")), pairCoarse)
    : rlAlign(was.map((b) => key(b, state.was)), now.map((b) => key(b, state.now)), (r, a) => rlPairSimilar(r, a, sim, loose));
  const tail = rlIs(newBox, "body") ? rlKid(newBox, "sectPr") : null;
  // miejsce usuniętego = przed następnym blokiem nowej wersji
  const place = rows.map(() => tail);
  for (let k = rows.length - 1, at = tail; k >= 0; k--) { place[k] = at; if (rows[k].n != null) at = now[rows[k].n].nodes[0]; }
  rows.forEach((row, k) => {
    const o = row.o != null ? was[row.o] : null, n = row.n != null ? now[row.n] : null;
    if (o && n) {
      if (o.type === "p") rlPairParagraph(state, o.nodes[0], n.nodes[0]);
      else if (o.type === "tbl") rlPairTable(state, o.nodes[0], n.nodes[0]);
      else if (o.type === "sdt") rlDiffBlocks(state, rlKid(o.nodes[0], "sdtContent") || o.nodes[0], rlKid(n.nodes[0], "sdtContent") || n.nodes[0]);
    } else if (n) { n.nodes.forEach((x) => rlMarkBlock(state, x, "ins")); state.stats.added++; }
    else { o.nodes.forEach((x) => rlInsertDeleted(state, x, newBox, place[k])); state.stats.removed++; }
  });
  if (rows.length) rlShiftLastMark(state, newBox, rows, was, now);
}
const rlCanonSdtPr = (sdt, side) => { const pr = rlKid(sdt, "sdtPr"); return pr ? rlCanon(pr, side) : ""; };

function rlPairTable(state, oldT, newT) {
  if (rlCanon(oldT, state.was) === rlCanon(newT, state.now)) return;
  const tblPr = () => { const e = rlEl(state.doc, "tblPr"); newT.insertBefore(e, newT.firstChild); return e; };
  const look = rlPairProps(state, newT, oldT, "tblPr", tblPr);
  if (look) state.stats.changed++;
  const counted = () => state.stats.changed + state.stats.added + state.stats.removed;
  const before = counted();
  const grid = rlPairProps(state, newT, oldT, "tblGrid", () => { const e = rlEl(state.doc, "tblGrid"); newT.insertBefore(e, rlKid(newT, "tblPr")?.nextSibling || null); return e; });
  // w:tblGridChange nie ma autora — siatka idzie razem ze zmianą wyglądu tej tabeli (revGridOwner)
  if (grid && !look) rlTrackProps(state, rlKid(newT, "tblPr") || tblPr(), rlKid(oldT, "tblPr"), "tblPr");
  const was = rlRows(oldT), now = rlRows(newT);
  const words = (tr) => rlWords(rlCells(tr).map((c) => rlKids(c).map(rlPlain).join(" ")).join(" "));
  // wiersze o innym układzie komórek nie tworzą pary: stary usunięty, nowy wstawiony
  const loose = (o, n) => rlRowShape(was[o]) === rlRowShape(now[n]);
  const rows = rlAlign(was.map((r) => rlCanon(r, state.was)), now.map((r) => rlCanon(r, state.now)), (r, a) => rlPairSimilar(r, a, (o, n) => (loose(o, n) ? rlDice(words(was[o]), words(now[n])) : 0), loose));
  const last = now[now.length - 1];
  rows.forEach((row, k) => {
    if (row.o != null && row.n != null) { rlPairRow(state, was[row.o], now[row.n]); return; }
    if (row.n != null) { rlMarkRow(state, now[row.n], "ins"); state.stats.added++; return; }
    const next = rows.slice(k + 1).find((x) => x.n != null);
    const c = rlAdopt(state, was[row.o]);
    rlMarkRow(state, c, "del");
    if (next) now[next.n].parentNode.insertBefore(c, now[next.n]); else (last?.parentNode || newT).appendChild(c);
    state.stats.removed++;
  });
  if (grid && !look && counted() === before) state.stats.changed++; // sama siatka; z wierszami to jedna zmiana
}
function rlPairRow(state, oldR, newR) {
  if (rlCanon(oldR, state.was) === rlCanon(newR, state.now)) return;
  let look = rlPairProps(state, newR, oldR, "tblPrEx", () => { const e = rlEl(state.doc, "tblPrEx"); newR.insertBefore(e, newR.firstChild); return e; });
  look = rlPairProps(state, newR, oldR, "trPr", () => { const e = rlEl(state.doc, "trPr"); newR.insertBefore(e, rlKid(newR, "tblPrEx")?.nextSibling || newR.firstChild); return e; }) || look;
  const was = rlCells(oldR);
  rlCells(newR).forEach((tc, i) => {
    look = rlPairProps(state, tc, was[i], "tcPr", () => { const e = rlEl(state.doc, "tcPr"); tc.insertBefore(e, tc.firstChild); return e; }) || look;
    rlDiffBlocks(state, was[i], tc);
  });
  if (look) state.stats.changed++; // wygląd wiersza i jego komórek = jedna zmiana
}

// ── strony porównania i dokładanie części ────────────────────────────────────
const RL_NOTE_KINDS = ["footnote", "endnote"];
const RL_HF_RE = /^word\/(header|footer)\d*\.xml$/;
async function rlSide(zip) {
  const read = async (name) => (zip.file(name) ? rlParse(await zip.file(name).async("string")) : null);
  /** @type {Record<string, any>} */
  const side = { zip, doc: await read("word/document.xml"), notes: {}, hf: new Map(), comments: await read("word/comments.xml"), bookmarks: new Map() };
  for (const k of RL_NOTE_KINDS) side.notes[k] = await read(`word/${k}s.xml`);
  for (const name of Object.keys(zip.files).filter((n) => RL_HF_RE.test(n))) side.hf.set(name, await read(name));
  rlDeep(side.doc.documentElement, "bookmarkStart").forEach((b) => side.bookmarks.set(rlAttr(b, "id"), rlAttr(b, "name")));
  // część = dokument XML i jego własne relacje: ten sam numer w treści i w nagłówku to dwie różne rzeczy
  side.parts = new Map();
  side.partOfDoc = new Map();
  for (const [name, doc] of [["word/document.xml", side.doc], ["word/comments.xml", side.comments], ...RL_NOTE_KINDS.map((k) => [`word/${k}s.xml`, side.notes[k]]), ...side.hf]) {
    if (!doc) continue;
    const relsName = name.replace(/([^/]+)$/, "_rels/$1.rels");
    const part = { name, doc, relsName, rels: await read(relsName) };
    side.parts.set(name, part);
    side.partOfDoc.set(doc, part);
  }
  side.relEl = (id, part) => rlAllKids(part?.rels?.documentElement).find((r) => r.getAttribute("Id") === id);
  // część wskazywana relacją: ścieżka i suma kontrolna (ten sam obraz pod inną nazwą = ten sam)
  side.partOf = (rel) => `word/${(rel.getAttribute("Target") || "").replace(/^\/?word\//, "")}`;
  side.crc = (path) => zip.files[path]?._data?.crc32 ?? null;
  side.rel = (id, doc) => {
    const r = side.relEl(id, side.partOfDoc.get(doc));
    if (!r) return `?${id}`;
    const type = (r.getAttribute("Type") || "").split("/").pop();
    if (r.getAttribute("TargetMode") === "External") return `${type}:${r.getAttribute("Target")}`;
    return type === "header" || type === "footer" ? type : `${type}:${side.crc(side.partOf(r)) ?? r.getAttribute("Target")}`;
  };
  side.noteEl = (kind, id) => (side.notes[kind] ? rlDeep(side.notes[kind].documentElement, kind).find((n) => rlAttr(n, "id") === id) : null) || null;
  side.note = (kind, id) => { const n = side.noteEl(kind, id); return n ? rlCanonKids(n, side, true) : `?${id}`; };
  side.noteKey = side.note;
  return side;
}

function rlMaxId(doc) {
  let max = 0;
  const all = doc.getElementsByTagName("*");
  for (let i = 0; i < all.length; i++) {
    const v = all[i].getAttributeNS(W_NS, "id");
    const n = v ? parseInt(v, 10) : NaN;
    if (Number.isFinite(n) && n > max) max = n;
  }
  return max;
}

function rlMakeState(was, now, opts, coarse) {
  const state = {
    doc: now.doc, was, now, coarse, fmt: !!opts.keepRevisions, touched: false,
    author: String(opts.author || "Autor").slice(0, 120),
    date: (opts.date || new Date().toISOString()).replace(/\.\d{3}Z$/, "Z"),
    nextId: Math.max(...[was, now].flatMap((s) => [s.doc, s.notes.footnote, s.notes.endnote, s.comments, ...s.hf.values()]).filter(Boolean).map(rlMaxId)) + 1,
    stats: { changed: 0, added: 0, removed: 0 },
    paraIds: new Set(rlDeep(now.doc.documentElement, "p").map((p) => p.getAttributeNS(W14_NS, "paraId")).filter(Boolean)),
    copies: new Map(), // część starej paczki → nazwa w nowej
    dirty: new Set(["word/document.xml"]),
    fresh: new WeakSet(), // poprawki dopisane w tym przebiegu (reszta była w pliku wcześniej)
  };
  const memo = (fn) => { const m = new Map(); return (...k) => { const key = k.join("|"); if (!m.has(key)) m.set(key, fn(...k)); return m.get(key); }; };
  // ten sam przypis po obu stronach = ten sam numer i podobna treść (zmiany treści śledzone w nim)
  const samePair = memo((kind, id) => { const a = was.noteEl(kind, id), b = now.noteEl(kind, id); return !!(a && b && state.fmt && (was.note(kind, id) === now.note(kind, id) || rlDice(rlWords(a.textContent), rlWords(b.textContent)) >= 0.35)); });
  state.pairedNotes = samePair;
  [was, now].forEach((side) => { side.noteKey = (kind, id) => (samePair(kind, id) ? `nr${id}` : side.note(kind, id)); });

  state.adoptRel = memo((id, name) => {
    const old = was.parts.get(name), part = now.parts.get(name);
    const r = was.relEl(id, old);
    if (!r || !part) return id;
    const want = was.rel(id, old.doc);
    part.rels ||= rlParse(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="${old.rels.documentElement.namespaceURI}"/>`);
    const list = rlAllKids(part.rels.documentElement);
    const isHf = /\/(header|footer)$/.test(r.getAttribute("Type") || "");
    const alive = (x) => (isHf ? x.getAttribute("Target") === r.getAttribute("Target") && !!now.zip.file(now.partOf(x)) : now.rel(x.getAttribute("Id"), part.doc) === want && (x.getAttribute("TargetMode") === "External" || !!now.zip.file(now.partOf(x))));
    const same = list.find((x) => x.getAttribute("Id") === id && alive(x)) || list.find(alive);
    if (same) return same.getAttribute("Id");
    let n = list.length + 1;
    while (list.some((x) => x.getAttribute("Id") === `rId${n}`)) n++;
    const rel = part.rels.createElementNS(part.rels.documentElement.namespaceURI, "Relationship");
    ["Type", "Target", "TargetMode"].forEach((k) => { if (r.getAttribute(k)) rel.setAttribute(k, r.getAttribute(k)); });
    rel.setAttribute("Id", `rId${n}`);
    if (r.getAttribute("TargetMode") !== "External") {
      const from = was.partOf(r);
      let to = state.copies.get(from) || from; // ten sam obraz w treści i w nagłówku — jedna kopia
      if (!state.copies.has(from)) for (let k = 1; now.zip.file(to) || [...state.copies.values()].includes(to); k++) to = from.replace(/(\.\w+)$/, `-dwb${k}$1`);
      if (was.zip.file(from)) state.copies.set(from, to);
      rel.setAttribute("Target", to.replace(/^word\//, ""));
    }
    part.rels.documentElement.appendChild(rel);
    state.dirty.add(part.relsName);
    return `rId${n}`;
  });
  state.adoptNote = memo((kind, id) => {
    if (samePair(kind, id)) return id;
    const old = was.noteEl(kind, id);
    if (!old || !now.notes[kind]) { if (old) state.lostParts = true; return id; }
    const ids = rlDeep(now.notes[kind].documentElement, kind).map((n) => parseInt(rlAttr(n, "id"), 10) || 0);
    const next = ids.includes(parseInt(id, 10)) ? String(Math.max(0, ...ids) + 1) : id;
    const copy = now.notes[kind].importNode(old, true);
    copy.setAttributeNS(W_NS, "w:id", next);
    rlAdoptRels(state, copy, `word/${kind}s.xml`);
    now.notes[kind].documentElement.appendChild(copy);
    state.dirty.add(`word/${kind}s.xml`);
    return next;
  });
  const nowComments = new Map((now.comments ? rlDeep(now.comments.documentElement, "comment") : []).map((c) => [rlAttr(c, "id"), c]));
  const nowRefs = new Set(rlDeep(now.doc.documentElement, "commentReference").map((r) => rlAttr(r, "id")));
  // komentarz skasowany razem z tekstem wraca z nim; ten, który dalej jest w dokumencie — nie dublujemy
  state.adoptComment = memo((id) => {
    const old = was.comments && rlDeep(was.comments.documentElement, "comment").find((c) => rlAttr(c, "id") === id);
    const here = nowComments.get(id);
    if (!old || !now.comments || (nowRefs.has(id) && here && here.textContent === old.textContent && rlAttr(here, "date") === rlAttr(old, "date"))) return null;
    const next = here && here.textContent !== old.textContent ? String(state.nextId++) : id;
    if (!here || next !== id) {
      const copy = now.comments.importNode(old, true);
      copy.setAttributeNS(W_NS, "w:id", next);
      rlAdoptRels(state, copy, "word/comments.xml");
      now.comments.documentElement.appendChild(copy);
      state.dirty.add("word/comments.xml");
    }
    return next;
  });
  const names = new Set(now.bookmarks.values());
  state.ownBookmarks = new Set();
  state.adoptBookmark = memo((id) => {
    if (!was.bookmarks.has(id) || names.has(was.bookmarks.get(id))) return null;
    const next = String(state.nextId++);
    state.ownBookmarks.add(next);
    return next;
  });
  return state;
}

// Części starej paczki dołożone do nowej (obraz, wykres z własnymi relacjami) + typy zawartości
async function rlCopyParts(state) {
  const { was, now } = state;
  if (!state.copies.size) return;
  let ct = await now.zip.file("[Content_Types].xml").async("string");
  const oldCt = await was.zip.file("[Content_Types].xml").async("string");
  const queue = [...state.copies];
  const done = new Set();
  while (queue.length) {
    const [from, to] = queue.pop();
    if (done.has(to)) continue;
    done.add(to);
    now.zip.file(to, await was.zip.file(from).async("uint8array"));
    const over = oldCt.match(new RegExp(`<Override[^>]*PartName="/${from.replace(/[.\\+*?[^\]$(){}|]/g, "\\$&")}"[^>]*>`))?.[0];
    const ext = from.split(".").pop();
    if (over) { if (!ct.includes(`PartName="/${to}"`)) ct = ct.replace("</Types>", `${over.replace(`"/${from}"`, `"/${to}"`)}</Types>`); }
    else if (!new RegExp(`<Default[^>]*Extension="${ext}"`, "i").test(ct)) { const def = oldCt.match(new RegExp(`<Default[^>]*Extension="${ext}"[^>]*>`, "i"))?.[0]; if (def) ct = ct.replace(/<Override|<\/Types>/, (m) => def + m); }
    const relsPath = (p) => p.replace(/([^/]+)$/, "_rels/$1.rels");
    const rels = was.zip.file(relsPath(from));
    if (rels) {
      now.zip.file(relsPath(to), await rels.async("uint8array"));
      const dir = from.replace(/[^/]+$/, "");
      rlAllKids(rlParse(await rels.async("string")).documentElement).filter((r) => r.getAttribute("TargetMode") !== "External").forEach((r) => {
        const path = new URL(r.getAttribute("Target") || "", `http://x/${dir}`).pathname.slice(1);
        if (was.zip.file(path) && !now.zip.file(path)) queue.push([path, path]);
      });
    }
  }
  now.zip.file("[Content_Types].xml", ct);
}

// Odpowiedzi i „rozwiązane” (commentsExtended) dla komentarzy, które wróciły z usuniętym tekstem
async function rlCopyCommentExtras(state) {
  const { was, now } = state;
  if (!state.dirty.has("word/comments.xml")) return;
  const path = "word/commentsExtended.xml";
  if (!was.zip.file(path) || !now.zip.file(path)) return;
  const paraIds = (d) => new Set(rlDeep(d.documentElement, "p").map((p) => (p.getAttributeNS(W14_NS, "paraId") || "").toUpperCase()));
  const alive = paraIds(now.comments);
  const [a, b] = await Promise.all([was, now].map(async (s) => rlParse(await s.zip.file(path).async("string"))));
  const id = (e) => (e.getAttributeNS(W15_NS, "paraId") || "").toUpperCase();
  const have = new Set(rlAllKids(b.documentElement).map(id));
  rlAllKids(a.documentElement).filter((e) => alive.has(id(e)) && !have.has(id(e))).forEach((e) => b.documentElement.appendChild(b.importNode(e, true)));
  now.zip.file(path, new XMLSerializer().serializeToString(b));
}

// ── zmiany, których plik Worda nie umie zapisać jako poprawki ────────────────
// Definicje stylów i list, nagłówki dodane / usunięte, ustawienia dokumentu, dane formularza.
// null = wszystko da się śledzić; inaczej nazwa powodu (track-changes.js mówi ją człowiekowi).
async function dwbUntrackable(before, after) {
  if (!before || !after || before === after) return null;
  const [a, b] = await Promise.all([JSZip.loadAsync(before), JSZip.loadAsync(after)]);
  const none = { rel: (x) => x, note: (k, x) => x };
  const canonAll = async (zip, path, pick) => { const f = zip.file(path); return f ? pick(rlParse(await f.async("string")).documentElement) : new Map(); };
  const kept = (x, y) => [...x].every(([k, v]) => y.get(k) === v);
  const defs = (root) => new Map(rlKids(root).filter((n) => /^(style|docDefaults|abstractNum|num)$/.test(n.localName)).map((n) => [`${n.localName}:${rlAttr(n, "styleId") || rlAttr(n, "numId") || rlAttr(n, "abstractNumId")}`, rlCanon(n, none)]));
  for (const [path, why] of [["word/styles.xml", "styles"], ["word/numbering.xml", "lists"]]) if (!kept(await canonAll(a, path, defs), await canonAll(b, path, defs))) return why;
  const names = (z, re) => Object.keys(z.files).filter((n) => re.test(n)).sort().join("|");
  if (names(a, RL_HF_RE) !== names(b, RL_HF_RE)) return "headers";
  const sets = (root) => new Map(rlKids(root).filter((n) => /^(evenAndOddHeaders|mirrorMargins|gutterAtTop|defaultTabStop|autoHyphenation)$/.test(n.localName)).map((n) => [n.localName, rlCanon(n, none)]));
  const [sa, sb] = [await canonAll(a, "word/settings.xml", sets), await canonAll(b, "word/settings.xml", sets)];
  if (!kept(sa, sb) || !kept(sb, sa)) return "settings";
  const forms = /^customXml\/item\d+\.xml$/;
  if (names(a, forms) !== names(b, forms)) return "forms";
  for (const n of Object.keys(a.files).filter((x) => forms.test(x))) if (await a.file(n).async("string") !== await b.file(n).async("string")) return "forms";
  // odwołania nagłówków w sekcjach (np. „inna pierwsza strona” wyłączona)
  const refs = async (z) => { const d = rlParse(await z.file("word/document.xml").async("string")); return new Set(["headerReference", "footerReference"].flatMap((t) => rlDeep(d.documentElement, t).filter((e) => !rlUnderDeleted(e)).map((e) => `${rlAttr(e, "type")}:${e.getAttributeNS(RL_REL_NS, "id")}`))); };
  const [ra, rb] = [await refs(a), await refs(b)];
  if ([...rb].some((x) => !ra.has(x))) return "headers";
  return null;
}
const rlUnderDeleted = (e) => { for (let n = e; n; n = n.parentNode) if (rlIs(n, "pPr") && rlKid(rlKid(n, "rPr"), "del")) return true; return false; };

// ── sprawdzenie wyniku ───────────────────────────────────────────────────────
// Dokument po „Odrzuć / Akceptuj wszystkie” jako napis (treść, nagłówki, stopki; przypisy tam,
// gdzie jest ich odnośnik). Liczone tym samym kodem, którego używa panel Recenzja.
function rlViewAfter(side, mode, fmt) {
  const docs = [side.doc, side.notes.footnote, side.notes.endnote, ...side.hf.values()];
  const copy = docs.map((d) => (d ? d.cloneNode(true) : null));
  copy.forEach((d) => { if (d) applyRevisionsToDoc(d, mode, null); });
  rlFillRefs(copy[0]);
  rlSects(copy[0]).forEach((s) => rlRefs(s).sort((a, b) => `${a.localName}${rlAttr(a, "type")}`.localeCompare(`${b.localName}${rlAttr(b, "type")}`)).forEach((r, i) => s.insertBefore(r, s.childNodes[i])));
  const view = { ...side, notes: { footnote: copy[1], endnote: copy[2] } };
  view.rel = (id, d) => side.rel(id, docs[copy.indexOf(d)]); // kopia części ma jej relacje
  view.noteEl = (kind, id) => (view.notes[kind] ? rlDeep(view.notes[kind].documentElement, kind).find((n) => rlAttr(n, "id") === id) : null) || null;
  view.note = (kind, id) => { const n = view.noteEl(kind, id); return n ? rlCanonKids(n, view, fmt) : `?${id}`; };
  return [copy[0], ...copy.slice(3)].map((d) => rlCanon(d.documentElement, view, fmt)).join("\n");
}
async function rlVerify(oldZip, newZip, red, fmt) {
  if (typeof applyRevisionsToDoc !== "function") return true;
  const [was, now] = await Promise.all([rlSide(oldZip), rlSide(newZip)]);
  // dołożone obrazy mają w nowej paczce inne nazwy — sumy kontrolne ze starej
  const crc = red.now.crc;
  const from = new Map([...red.copies].map(([a, b]) => [b, a]));
  red.now.crc = (path) => (from.has(path) ? was.crc(from.get(path)) : crc(path));
  return rlViewAfter(red.now, "reject", fmt) === rlViewAfter(was, "reject", fmt) && rlViewAfter(red.now, "accept", fmt) === rlViewAfter(now, "accept", fmt);
}

// Każda poprawka ma własny numer w całym pliku: po nim idzie pojedyncze Akceptuj / Odrzuć, a Word
// zgłasza powtórkę jako błąd. Powtarzają się rozcięta cudza wstawka i wiersz zapisany jako stary + nowy.
const RL_REV_RE = /^(ins|del|moveFrom|moveTo|cellIns|cellDel|cellMerge|\w+Change)$/;
function rlUniqueIds(state) {
  const seen = new Set();
  state.now.parts.forEach(({ name, doc }) => {
    if (name === "word/comments.xml") return;
    Array.from(doc.getElementsByTagNameNS(W_NS, "*")).forEach((n) => {
      if (!RL_REV_RE.test(n.localName)) return;
      const id = rlAttr(n, "id");
      if (id && !seen.has(id)) { seen.add(id); return; }
      n.setAttributeNS(W_NS, "w:id", String(state.nextId++));
      state.dirty.add(name);
    });
  });
}

// Główna funkcja: bajty starszej i nowszej wersji → bajty nowszej z poprawkami.
// opts: { author, date (ISO), trackOn (w:trackRevisions w settings.xml: true/false/undefined),
//         keepRevisions (śledzenie: obie wersje to ten sam plik — format śledzony, cudze zmiany zostają) }
// → { bytes, stats: { changed, added, removed }, untracked: null | powód, coarse: całe bloki zamiast słów }
async function dwbRedline(oldBytes, newBytes, opts = {}) {
  const [oldZip, cleanZip] = await Promise.all([JSZip.loadAsync(oldBytes), JSZip.loadAsync(newBytes), window.DwbWasm?.ready?.()]);
  let /** @type {any} */ state = null, ok = false, /** @type {any} */ newZip = null, /** @type {Set<string>} */ dirtyNew = new Set();
  for (const coarse of [false, true]) {
    newZip = await JSZip.loadAsync(newBytes);
    dirtyNew = new Set();
    const origNewFile = newZip.file.bind(newZip);
    const dirty = dirtyNew;
    newZip.file = function (...args) {
      if (args.length >= 2 && args[1] !== undefined) dirty.add(args[0]);
      return origNewFile(...args);
    };
    state = await rlBuild(oldZip, newZip, opts, coarse);
    ok = await rlVerify(oldZip, cleanZip, state, state.fmt);
    if (ok) break;
  }
  const ser = new XMLSerializer();
  const { now } = state;
  now.docs = Object.fromEntries([...now.parts.values()].flatMap((x) => [[x.name, x.doc], [x.relsName, x.rels]]));
  state.dirty.forEach((name) => {
    let xml = ser.serializeToString(now.docs[name]);
    if (name === "word/document.xml") xml = dedupeSdtIds(dedupeDocPrIds(xml)); // przywrócony obraz / kontrolka obok nowej wersji
    newZip.file(name, xml);
  });
  await rlCopyParts(state);
  await rlCopyCommentExtras(state);
  if (opts.trackOn !== undefined) await rlSetTrackRevisions(newZip, !!opts.trackOn);
  let bytes = null;
  if (window.DwbWasm?.canFastZip?.()) {
    const patches = [];
    for (const name of dirtyNew) {
      const f = newZip.file(name);
      if (f && !f.dir) patches.push({ name, data: await f.async("uint8array") });
    }
    bytes = await window.DwbWasm.zipPatch(newBytes, patches);
  }
  if (!bytes) {
    bytes = window.DwbWasm?.generateDocxZip
      ? await window.DwbWasm.generateDocxZip(newZip)
      : await newZip.generateAsync({ type: "uint8array", compression: "DEFLATE" });
  }
  const untracked = !ok || state.lostParts ? "content" : opts.keepRevisions ? await dwbUntrackable(oldBytes, newBytes) : null;
  return { bytes, stats: state.stats, untracked, coarse: state.coarse };
}

async function rlBuild(oldZip, newZip, opts, coarse) {
  const [was, now] = await Promise.all([rlSide(oldZip), rlSide(newZip)]);
  const state = rlMakeState(was, now, opts, coarse);
  const body = (side) => rlKid(side.doc.documentElement, "body");
  const refs = (side) => rlSects(side.doc).map((s) => rlRefs(s).map((r) => rlCanon(r, side)).join("")).join("|");
  if (refs(was) !== refs(now)) [was, now].forEach((s) => rlFillRefs(s.doc));
  const ends = [was, now].map((s) => rlKid(body(s), "sectPr"));
  rlDiffBlocks(state, body(was), body(now));
  if (state.fmt && ends[0] && ends[1] && rlPairProps(state, body(now), body(was), "sectPr")) state.stats.changed++;
  // przypisy obecne po obu stronach — zmiany ich treści
  for (const kind of RL_NOTE_KINDS) {
    if (!was.notes[kind] || !now.notes[kind]) continue;
    rlDeep(was.notes[kind].documentElement, kind).forEach((n) => {
      const id = rlAttr(n, "id"), mine = now.noteEl(kind, id);
      if (rlAttr(n, "type") || !mine || !state.pairedNotes(kind, id) || rlCanonKids(n, was, true) === rlCanonKids(mine, now, true)) return;
      rlDiffBlocks(state, n, mine);
      state.dirty.add(`word/${kind}s.xml`);
    });
  }
  was.hf.forEach((d, name) => {
    const mine = now.hf.get(name);
    if (!mine || rlCanon(d.documentElement, was) === rlCanon(mine.documentElement, now)) return;
    rlDiffBlocks(state, d.documentElement, mine.documentElement);
    state.dirty.add(name);
  });
  // zakładka przywrócona tylko w połowie — bez pary Word zgłasza błąd
  if (state.ownBookmarks.size) {
    const marks = (t) => rlDeep(now.doc.documentElement, t).filter((b) => state.ownBookmarks.has(rlAttr(b, "id")));
    const [s, e] = [marks("bookmarkStart"), marks("bookmarkEnd")];
    const pair = (x, list) => list.some((y) => rlAttr(y, "id") === rlAttr(x, "id"));
    s.filter((x) => !pair(x, e)).concat(e.filter((x) => !pair(x, s))).forEach(rlDrop);
  }
  rlUniqueIds(state);
  return state;
}

// Brakująca część ustawień: plik, typ zawartości i relacja z dokumentu.
async function rlCreateSettingsPart(zip) {
  zip.file("word/settings.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:settings xmlns:w="${W_NS}"/>`);
  const ctFile = zip.file("[Content_Types].xml");
  if (ctFile) {
    let ct = await ctFile.async("string");
    if (!/PartName="\/word\/settings\.xml"/.test(ct)) ct = ct.replace("</Types>", '<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/></Types>');
    zip.file("[Content_Types].xml", ct);
  }
  const relsPath = "word/_rels/document.xml.rels";
  const relsFile = zip.file(relsPath);
  if (relsFile) {
    const rels = new DOMParser().parseFromString(await relsFile.async("string"), "application/xml");
    const root = rels.documentElement;
    const all = Array.from(root.getElementsByTagName("Relationship"));
    if (!all.some((r) => /\/settings$/.test(r.getAttribute("Type") || ""))) {
      let n = all.length + 1;
      while (all.some((r) => r.getAttribute("Id") === `rId${n}`)) n++;
      const rel = rels.createElementNS(root.namespaceURI, "Relationship");
      rel.setAttribute("Id", `rId${n}`);
      rel.setAttribute("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings");
      rel.setAttribute("Target", "settings.xml");
      root.appendChild(rel);
      zip.file(relsPath, new XMLSerializer().serializeToString(rels));
    }
  }
}

// Ustawienia → „Śledź zmiany” włączone w Wordzie po otwarciu pliku (w:trackRevisions).
const RL_SETTINGS_AFTER_TRACK = ["doNotTrackMoves", "doNotTrackFormatting", "documentProtection", "autoFormatOverride", "styleLockTheme", "styleLockQFSet", "defaultTabStop", "autoHyphenation", "consecutiveHyphenLimit", "hyphenationZone", "doNotHyphenateCaps", "showEnvelope", "summaryLength", "clickAndTypeStyle", "defaultTableStyle", "evenAndOddHeaders", "bookFoldRevPrinting", "bookFoldPrinting", "bookFoldPrintingSheets", "drawingGridHorizontalSpacing", "drawingGridVerticalSpacing", "displayHorizontalDrawingGridEvery", "displayVerticalDrawingGridEvery", "doNotUseMarginsForDrawingGridOrigin", "drawingGridHorizontalOrigin", "drawingGridVerticalOrigin", "doNotShadeFormData", "noPunctuationKerning", "characterSpacingControl", "printTwoOnOne", "strictFirstAndLastChars", "noLineBreaksAfter", "noLineBreaksBefore", "savePreviewPicture", "doNotValidateAgainstSchema", "saveInvalidXml", "ignoreMixedContent", "alwaysShowPlaceholderText", "doNotDemarcateInvalidXml", "saveXmlDataOnly", "useXSLTWhenSaving", "saveThroughXslt", "showXMLTags", "alwaysMergeEmptyNamespace", "updateFields", "hdrShapeDefaults", "footnotePr", "endnotePr", "compat", "docVars", "rsids", "mathPr", "attachedSchema", "themeFontLang", "clrSchemeMapping", "doNotIncludeSubdocsInStats", "doNotAutoCompressPictures", "forceUpgrade", "captions", "readModeInkLockDown", "smartTagType", "schemaLibrary", "shapeDefaults", "doNotEmbedSmartTags", "decimalSymbol", "listSeparator"];
async function rlSetTrackRevisions(zip, on) {
  let f = zip.file("word/settings.xml");
  if (!f && !on) return;
  if (!f) await rlCreateSettingsPart(zip); // plik bez ustawień (np. z innego programu) — jak Word: dopisz część
  f = zip.file("word/settings.xml");
  if (!f) return;
  const doc = new DOMParser().parseFromString(await f.async("string"), "application/xml");
  const root = doc.documentElement;
  const old = rlKids(root).find((n) => n.localName === "trackRevisions");
  if (old) root.removeChild(old);
  if (on) {
    const after = rlKids(root).find((n) => RL_SETTINGS_AFTER_TRACK.includes(n.localName));
    root.insertBefore(rlEl(doc, "trackRevisions"), after || null);
  }
  zip.file("word/settings.xml", new XMLSerializer().serializeToString(doc));
}
