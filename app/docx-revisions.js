// @ts-check
// docx-revisions.js — recenzja: śledzone zmiany, komentarze, przypisy (odczyt + Akceptuj/Odrzuć).
//
// Podgląd (docx-preview bez renderChanges) pokazuje dokument „po zaakceptowaniu”: wstawienia
// widać, usunięć nie. Ten moduł czyta XML bezpośrednio, więc widzi wszystko, i zapisuje
// Akceptuj / Odrzuć / Usuń komentarze we wszystkich częściach pliku (treść, nagłówki,
// stopki, przypisy). Operacja „revisions” jest wołana z buildPatchedDocx (docx-patch.js).
//
// Każda zmiana w Wordzie ma w:id — po nim działa akceptowanie/odrzucanie pojedynczych pozycji.

const REV_CHANGE_TAGS = ["rPrChange", "pPrChange", "sectPrChange", "tblPrChange", "tcPrChange", "trPrChange", "tblGridChange", "tblPrExChange", "numberingChange"];
const REV_PARTS_RE = /^word\/(document|header\d*|footer\d*|footnotes|endnotes)\.xml$/;
const W15_NS = "http://schemas.microsoft.com/office/word/2012/wordml";
const W14_NS = "http://schemas.microsoft.com/office/word/2010/wordml";

function revAttr(el, name) {
  return el.getAttributeNS(W_NS, name) ?? el.getAttribute(`w:${name}`) ?? "";
}

function revKids(el, name) {
  return Array.from(el.getElementsByTagNameNS(W_NS, name));
}

function revChildren(el) {
  return Array.from(el.childNodes).filter((n) => n.nodeType === 1);
}

// Tekst elementu, także usuniętego (w:delText) — dla opisu na liście.
function revText(el) {
  let out = "";
  const walk = (n) => {
    if (n.nodeType !== 1) return;
    if (n.namespaceURI === W_NS && (n.localName === "t" || n.localName === "delText")) out += n.textContent || "";
    else if (n.namespaceURI === W_NS && n.localName === "tab") out += " ";
    else for (let i = 0; i < n.childNodes.length; i++) walk(n.childNodes[i]);
  };
  walk(el);
  return out;
}

function revParaText(p) {
  let out = "";
  revKids(p, "t").forEach((t) => { out += t.textContent || ""; });
  return out;
}

function revClosest(el, localName) {
  let n = el;
  while (n && n.nodeType === 1) {
    if (n.namespaceURI === W_NS && n.localName === localName) return n;
    n = n.parentNode;
  }
  return null;
}

function revIsParaMark(el) {
  // <w:pPr><w:rPr><w:ins|w:del/></w:rPr></w:pPr> — wstawiony / usunięty znak akapitu
  const rPr = el.parentNode;
  return rPr?.localName === "rPr" && rPr.parentNode?.localName === "pPr";
}

function revIsRowMark(el) {
  return el.parentNode?.localName === "trPr";
}

function revPartLabel(name) {
  if (name === "word/document.xml") return "body";
  if (/header/.test(name)) return "header";
  if (/footer/.test(name)) return "footer";
  if (/footnotes/.test(name)) return "footnote";
  if (/endnotes/.test(name)) return "endnote";
  return "other";
}

// ── treść komentarza z formatowaniem ─────────────────────────────────────────
// Word (też nowe komentarze M365) pozwala w komentarzu na pogrubienie, kursywę, podkreślenie,
// przekreślenie, kolor i wyróżnienie. Model: akapity → fragmenty { text, b, i, u, s, color, hl }.
// editable = komentarz składa się TYLKO z tego, co model zapisze z powrotem — inaczej edycja
// w aplikacji zgubiłaby coś z pliku (link, pole, wzmianka, obraz, inny krój/rozmiar…).
const REV_CM_RPR_OK = new Set(["b", "bCs", "i", "iCs", "u", "strike", "color", "highlight", "lang", "noProof"]);
const REV_CM_P_SKIP = new Set(["pPr", "proofErr"]);
function revOnOff(el) {
  const v = el.getAttributeNS(W_NS, "val") ?? el.getAttribute("w:val");
  return !(v === "0" || v === "false" || v === "off");
}
function revCommentRich(comment) {
  // bezpośrednio w komentarzu tylko akapity (tabela, kontrolka… = nie do edycji)
  let editable = revChildren(comment).every((n) => n.namespaceURI === W_NS && n.localName === "p");
  const paras = revKids(comment, "p").map((p) => {
    const runs = [];
    Array.from(p.childNodes).forEach((n) => {
      if (n.nodeType !== 1) return;
      if (n.namespaceURI === W_NS && REV_CM_P_SKIP.has(n.localName)) return;
      if (!(n.namespaceURI === W_NS && n.localName === "r")) { editable = false; return; }
      const fmt = {};
      let marker = false;
      Array.from(n.childNodes).forEach((k) => {
        if (k.nodeType !== 1) return;
        const name = k.namespaceURI === W_NS ? k.localName : "";
        if (name === "rPr") {
          Array.from(k.childNodes).forEach((pr) => {
            if (pr.nodeType !== 1) return;
            const pn = pr.namespaceURI === W_NS ? pr.localName : "";
            if (pn === "rStyle") return; // styl znacznika komentarza (annotationRef) — sprawdzany niżej
            if (!REV_CM_RPR_OK.has(pn)) { editable = false; return; }
            const val = pr.getAttributeNS(W_NS, "val") || pr.getAttribute("w:val") || "";
            if (pn === "b" && revOnOff(pr)) fmt.b = true;
            else if (pn === "i" && revOnOff(pr)) fmt.i = true;
            else if (pn === "strike" && revOnOff(pr)) fmt.s = true;
            else if (pn === "u" && val && val !== "none") fmt.u = true;
            else if (pn === "color" && /^[0-9A-Fa-f]{6}$/.test(val)) fmt.color = val.toUpperCase();
            else if (pn === "highlight" && val && val !== "none") fmt.hl = val;
          });
          if (revKids(k, "rStyle").length && !revKids(n, "annotationRef").length) editable = false;
        } else if (name === "t") runs.push({ ...fmt, text: k.textContent || "" });
        else if (name === "tab") runs.push({ ...fmt, text: "\t" });
        else if (name === "annotationRef") marker = true;
        else if (name !== "lastRenderedPageBreak") editable = false;
      });
      if (marker && !runs.length) return;
    });
    return runs.filter((r) => r.text);
  });
  return { paras, editable };
}

// Położenie zmiany w tekście akapitu „jak po przyjęciu” (tak rysuje go podgląd: wstawione się
// liczy, usunięte nie; tabulator = „\t”, łamanie wiersza = „\n”) — dla podkreślenia wstawek
// w tekście i kotwicy dymka na marginesie (review-margin.js). { at, shown } — shown = tekst
// wstawki w podglądzie (dla usunięcia pusty: miejsce, z którego zniknął tekst).
function revAcceptedSpan(p, target) {
  let at = 0, shown = "", inside = false, found = false;
  const walk = (el) => {
    for (const n of Array.from(el.childNodes)) {
      if (found && !inside) return;
      if (n.nodeType !== 1 || n.namespaceURI !== W_NS) continue;
      const isTarget = n === target;
      if (isTarget) inside = true;
      const name = n.localName;
      if (name === "pPr" || name === "rPr") { if (isTarget) inside = false; continue; }
      if (name === "del" || name === "moveFrom") { if (isTarget) { inside = false; found = true; } continue; }
      const piece = name === "t" ? n.textContent || "" : name === "tab" ? "\t" : name === "br" ? "\n" : null;
      if (piece != null) { if (inside) shown += piece; else at += piece.length; }
      else walk(n);
      if (isTarget) { inside = false; found = true; }
    }
  };
  walk(p);
  return found ? { at, shown } : null;
}

// ── odczyt ───────────────────────────────────────────────────────────────────
// Wynik dla tej samej wersji pliku liczony raz — czytają go karta komentarza (compose-ui.js),
// dymki na marginesie (review-margin.js) i panel Recenzja. Wynik tylko do odczytu.
const revScanCache = new WeakMap();
function scanDocxRevisions(bytes) {
  if (!bytes || typeof bytes !== "object") return scanDocxRevisionsNow(bytes);
  let job = revScanCache.get(bytes);
  if (!job) {
    job = scanDocxRevisionsNow(bytes);
    revScanCache.set(bytes, job);
    job.catch(() => revScanCache.delete(bytes));
  }
  return job;
}

async function scanDocxRevisionsNow(bytes) {
  const zip = await loadDocxZipCached(bytes);
  /** @type {{ changes: any[], comments: any[], notes: any[], authors: Map<string, number> }} */
  const result = { changes: [], comments: [], notes: [], authors: new Map() };
  const parts = Object.keys(zip.files).filter((n) => REV_PARTS_RE.test(n)).sort((a, b) => (a === "word/document.xml" ? -1 : b === "word/document.xml" ? 1 : a.localeCompare(b)));
  let docParaIndex = new Map();
  /** @type {Document | null} */
  let docXml = null;

  for (const name of parts) {
    const xml = await zip.file(name).async("string");
    const doc = new DOMParser().parseFromString(xml, "application/xml");
    const part = revPartLabel(name);
    const paraIndex = new Map();
    if (part === "body") {
      docXml = doc;
      collectParagraphElements(doc.documentElement, "body").forEach((p, i) => paraIndex.set(p, i));
      docParaIndex = paraIndex;
    }
    const where = (el) => {
      const p = revClosest(el, "p") || (/^((tr|tc|tbl)Pr|tblGrid$)/.test(el.parentNode?.localName || "") ? revKids(el.parentNode.parentNode, "p")[0] : null);
      return { part, partName: name, paraIndex: p && paraIndex.has(p) ? paraIndex.get(p) : null, context: p ? revParaText(p) : "" };
    };
    const add = (kind, el, text) => {
      const author = revAttr(el, "author") || "?";
      result.authors.set(author, (result.authors.get(author) || 0) + 1);
      /** @type {any} */
      const item = { id: revAttr(el, "id"), kind, author, date: revAttr(el, "date"), text: (text || "").trim(), ...where(el) };
      if (part === "body" && /^(ins|del|moveFrom|moveTo)$/.test(kind)) {
        const p = revClosest(el, "p");
        const span = p ? revAcceptedSpan(p, el) : null;
        if (span) { item.at = span.at; item.shown = span.shown; }
      }
      result.changes.push(item);
    };
    ["ins", "del", "moveFrom", "moveTo"].forEach((tag) => {
      revKids(doc.documentElement, tag).forEach((el) => {
        if (revRowOwner(el)) return; // komórki wstawionego / usuniętego wiersza idą razem z nim
        if (revIsParaMark(el)) add(tag === "ins" ? "paraIns" : "paraDel", el, "");
        else if (revIsRowMark(el)) add(tag === "ins" ? "rowIns" : "rowDel", el, Array.from(revKids(el.parentNode.parentNode, "tc")).map((c) => revText(c).trim()).filter(Boolean).join(" · "));
        else add(tag, el, revText(el));
      });
    });
    REV_CHANGE_TAGS.forEach((tag) => {
      revKids(doc.documentElement, tag).forEach((el) => {
        if (revGridOwner(el)) return; // siatka kolumn nie ma autora — idzie z wyglądem swojej tabeli
        const owner = revClosest(el, "r") || revClosest(el, "p") || el.parentNode;
        add(tag === "rPrChange" ? "format" : tag === "pPrChange" ? "paraFormat" : "otherFormat", el, revText(owner));
      });
    });

    if (part === "footnote" || part === "endnote") {
      revChildren(doc.documentElement).forEach((note) => {
        const type = revAttr(note, "type");
        if (type === "separator" || type === "continuationSeparator" || type === "continuationNotice") return;
        result.notes.push({ type: part, id: revAttr(note, "id"), text: revText(note).trim(), paraIndex: null });
      });
    }
  }
  // kolejność w dokumencie: najpierw treść wg akapitu, potem nagłówki/stopki/przypisy
  const order = { body: 0, header: 1, footer: 2, footnote: 3, endnote: 4, other: 5 };
  result.changes.sort((a, b) => order[a.part] - order[b.part] || (a.paraIndex ?? 1e9) - (b.paraIndex ?? 1e9));

  // Przypisy: gdzie są odwołania w treści
  if (docXml) {
    ["footnote", "endnote"].forEach((type) => {
      revKids(docXml.documentElement, `${type}Reference`).forEach((ref) => {
        const note = result.notes.find((n) => n.type === type && n.id === revAttr(ref, "id"));
        const p = revClosest(ref, "p");
        if (note && p && docParaIndex.has(p)) { note.paraIndex = docParaIndex.get(p); note.context = revParaText(p); }
      });
    });
    result.notes.sort((a, b) => (a.type === b.type ? Number(a.id) - Number(b.id) : a.type === "footnote" ? -1 : 1));
  }

  // Komentarze + zakomentowany tekst + odpowiedzi (commentsExtended: paraIdParent)
  const cFile = zip.file("word/comments.xml");
  if (cFile) {
    const cDoc = new DOMParser().parseFromString(await cFile.async("string"), "application/xml");
    const anchors = docXml ? revCommentAnchors(docXml, docParaIndex) : new Map();
    const byParaId = new Map();
    revKids(cDoc.documentElement, "comment").forEach((c) => {
      const id = revAttr(c, "id");
      const paras = revKids(c, "p");
      const lastParaId = paras.length ? (paras[paras.length - 1].getAttributeNS(W14_NS, "paraId") || paras[paras.length - 1].getAttribute("w14:paraId")) : "";
      const a = anchors.get(id) || {};
      const rich = revCommentRich(c);
      const item = { id, author: revAttr(c, "author") || "?", initials: revAttr(c, "initials"), date: revAttr(c, "date"), text: paras.map(revParaText).join("\n").trim(), rich: rich.paras, editable: rich.editable, anchor: (a.text || "").trim(), paraIndex: a.paraIndex ?? null, replies: [], done: false, parentId: null };
      if (lastParaId) byParaId.set(lastParaId.toUpperCase(), item);
      result.comments.push(item);
    });
    const exFile = zip.file("word/commentsExtended.xml");
    if (exFile) {
      const exDoc = new DOMParser().parseFromString(await exFile.async("string"), "application/xml");
      Array.from(exDoc.getElementsByTagNameNS(W15_NS, "commentEx")).forEach((ex) => {
        const item = byParaId.get((ex.getAttributeNS(W15_NS, "paraId") || "").toUpperCase());
        if (!item) return;
        item.done = ex.getAttributeNS(W15_NS, "done") === "1";
        const parent = byParaId.get((ex.getAttributeNS(W15_NS, "paraIdParent") || "").toUpperCase());
        if (parent && parent !== item) { item.parentId = parent.id; parent.replies.push(item); }
      });
    }
    result.comments = result.comments.filter((c) => !c.parentId);
    result.comments.sort((a, b) => (a.paraIndex ?? 1e9) - (b.paraIndex ?? 1e9));
  }
  return result;
}

// Tekst między commentRangeStart a commentRangeEnd (w kolejności dokumentu) + akapit początku.
function revCommentAnchors(doc, paraIndex) {
  const out = new Map();
  const open = new Set();
  const walker = doc.createTreeWalker(doc.documentElement, 1 /* SHOW_ELEMENT */);
  let n = walker.currentNode;
  while (n) {
    if (n.namespaceURI === W_NS) {
      const id = n.localName.startsWith("comment") ? revAttr(n, "id") : "";
      if (n.localName === "commentRangeStart") {
        open.add(id);
        const p = revClosest(n, "p") || revClosest(n.nextSibling || n, "p");
        out.set(id, { text: "", paraIndex: p && paraIndex.has(p) ? paraIndex.get(p) : null });
      } else if (n.localName === "commentRangeEnd") open.delete(id);
      else if (n.localName === "commentReference" && !out.has(id)) {
        const p = revClosest(n, "p");
        out.set(id, { text: "", paraIndex: p && paraIndex.has(p) ? paraIndex.get(p) : null });
      } else if (n.localName === "t" && open.size) {
        open.forEach((cid) => { const a = out.get(cid); if (a && a.text.length < 400) a.text += n.textContent || ""; });
      }
    }
    n = walker.nextNode();
  }
  return out;
}

// Szybkie liczenie przy otwarciu pliku (bez pełnego skanu) — do plakietki i komunikatu.
async function countDocxRevisions(bytes) {
  const zip = await loadDocxZipCached(bytes);
  let changes = 0;
  for (const name of Object.keys(zip.files).filter((n) => REV_PARTS_RE.test(n))) {
    const xml = await zip.file(name).async("string");
    // cały wiersz to jedna zmiana, choć znaczniki ma w każdej komórce, a siatka idzie z tabelą — wtedy liczy pełny skan
    if (/<w:tblGridChange\b/.test(xml) || /<w:trPr>(?:(?!<\/w:trPr>).)*<w:(ins|del) /s.test(xml)) {
      const all = await scanDocxRevisions(bytes);
      return { changes: all.changes.length, comments: all.comments.reduce((n, c) => n + 1 + c.replies.length, 0) };
    }
    changes += (xml.match(/<w:(ins|del|moveFrom|moveTo|rPrChange|pPrChange|sectPrChange|tblPrChange|tcPrChange|trPrChange)\b/g) || []).length;
  }
  const cXml = await zip.file("word/comments.xml")?.async("string");
  const comments = cXml ? (cXml.match(/<w:comment\b/g) || []).length : 0;
  return { changes, comments };
}

// ── zapis ────────────────────────────────────────────────────────────────────
function revUnwrap(el) {
  const parent = el.parentNode;
  while (el.firstChild) parent.insertBefore(el.firstChild, el);
  parent.removeChild(el);
}

function revRename(el, localName) {
  const doc = el.ownerDocument;
  const next = doc.createElementNS(W_NS, `w:${localName}`);
  Array.from(el.attributes).forEach((a) => next.setAttributeNS(a.namespaceURI, a.name, a.value));
  while (el.firstChild) next.appendChild(el.firstChild);
  el.parentNode.replaceChild(next, el);
}

// Usunięty/wstawiony znak akapitu = akapit łączy się z następnym (tekst przechodzi na początek
// następnego, który zachowuje swoje formatowanie — tak robi Word).
function revMergeWithNext(p) {
  let next = p.nextSibling;
  while (next && next.nodeType !== 1) next = next.nextSibling;
  if (!next || next.namespaceURI !== W_NS || next.localName !== "p") return false;
  const nextPPr = revChildren(next).find((c) => c.localName === "pPr");
  const anchor = nextPPr ? nextPPr.nextSibling : next.firstChild;
  revChildren(p).filter((c) => c.localName !== "pPr").forEach((c) => next.insertBefore(c, anchor));
  p.parentNode.removeChild(p);
  return true;
}

// Odrzucenie zmiany właściwości: w środku *PrChange jest poprzednia wersja właściwości.
const REV_KEEP_ON_RESTORE = new Set(["rPr", "sectPr", "ins", "del", "moveFrom", "moveTo", "headerReference", "footerReference"]);
function revRestoreProps(change) {
  const holder = change.parentNode;
  const old = revChildren(change)[0];
  const kept = [];
  revChildren(holder).forEach((c) => {
    if (c === change) return;
    if (REV_KEEP_ON_RESTORE.has(c.localName)) kept.push(c);
    else holder.removeChild(c);
  });
  // kolejność ze schematu: w pPr stare właściwości idą PRZED rPr/sectPr; w rPr znaczniki
  // ins/del są pierwsze, więc właściwości za nimi
  // (w sectPr odwrotnie: odwołania nagłówków i stopek są pierwsze)
  const anchor = holder.localName === "rPr" || holder.localName === "sectPr" ? change : kept[0] || change;
  if (old) revChildren(old).forEach((c) => holder.insertBefore(c, anchor));
  holder.removeChild(change);
}

// Zmiana w środku wiersza, który ta sama osoba w całości wstawiła / usunęła — to jedna decyzja
// razem z wierszem (plik ma osobne znaczniki w każdej komórce). Wiersz tabeli zagnieżdżonej należy
// do najbardziej zewnętrznego: to on jest na liście w Recenzji.
function revRowOwner(el) {
  let owner = null;
  for (let tr = revClosest(el, "tr"); tr; tr = revClosest(tr.parentNode, "tr")) {
    const trPr = revChildren(tr).find((c) => c.localName === "trPr");
    const mark = trPr && revChildren(trPr).find((c) => c.localName === el.localName && c !== el && revAttr(c, "author") === revAttr(el, "author"));
    if (mark) owner = mark;
  }
  return owner;
}
// w:tblGridChange z samej definicji nie ma autora: decyduje o niej zmiana wyglądu tej tabeli, a gdy
// jej nie ma (pliki z Worda) — pierwsza zmiana jej wiersza lub komórki.
function revGridOwner(el) {
  if (el.localName !== "tblGridChange") return null;
  const tbl = revClosest(el, "tbl");
  const own = (tag) => revKids(tbl, tag).find((c) => c.parentNode.localName !== "rPr" && revClosest(c, "tbl") === tbl && !revClosest(c, "p"));
  return own("tblPrChange") || own("tcPrChange") || own("trPrChange") || own("ins") || own("del") || null;
}

// Link, pole, kontrolka albo tabela bez niczego w środku po przyjęciu / odrzuceniu — znika
const REV_SHELLS = new Set(["hyperlink", "fldSimple", "smartTag", "sdt", "sdtContent", "tbl"]);
function revDropEmptyShells(from) {
  for (let el = from; el?.parentNode && REV_SHELLS.has(el.localName);) {
    const up = el.parentNode;
    const kids = revChildren(el).filter((c) => !/Pr$|^(tblGrid|bookmarkStart|bookmarkEnd)$/.test(c.localName));
    if (kids.length) return;
    up.removeChild(el);
    el = up;
  }
}

// mode: "accept" | "reject"; ids: Set<string> albo null (= wszystkie). Zwraca liczbę zmian.
function applyRevisionsToDoc(doc, mode, ids) {
  const pick = (el) => {
    if (!ids || ids.has(revAttr(el, "id"))) return true;
    const owner = /^(ins|del)$/.test(el.localName) ? revRowOwner(el) : revGridOwner(el);
    return !!owner && ids.has(revAttr(owner, "id"));
  };
  // wybór przed zmianami: znacznik wiersza znika jako pierwszy, a wskazuje swoje komórki
  const touchedShells = new Set();
  const picked = new Set(["ins", "del", "moveFrom", "moveTo", ...REV_CHANGE_TAGS].flatMap((tag) => revKids(doc.documentElement, tag)).filter(pick));
  picked.forEach((el) => { if (!/Change$/.test(el.localName)) for (let s = revClosest(el, "sdt"); s; s = revClosest(s.parentNode, "sdt")) touchedShells.add(s); });
  // wiersz z komórkami i siatka z tabelą to jedna pozycja na liście, więc i jedna w „Odrzucono: …”
  const parts = new Set([...picked].filter((el) => (/^(ins|del)$/.test(el.localName) ? revRowOwner(el) : revGridOwner(el))));
  let count = 0;
  const merges = [];
  const rowsToRemove = [];

  ["ins", "del", "moveFrom", "moveTo"].forEach((tag) => {
    revKids(doc.documentElement, tag).forEach((el) => {
      if (!el.parentNode || !picked.has(el)) return;
      if (!parts.has(el)) count++;
      const keepContent = mode === "accept" ? (tag === "ins" || tag === "moveTo") : (tag === "del" || tag === "moveFrom");
      if (revIsParaMark(el)) {
        const p = revClosest(el, "p");
        el.parentNode.removeChild(el);
        if (!keepContent && p) merges.push(p);
        return;
      }
      if (revIsRowMark(el)) {
        const tr = el.parentNode.parentNode;
        el.parentNode.removeChild(el);
        if (!keepContent) rowsToRemove.push(tr);
        return;
      }
      if (!keepContent) { const box = el.parentNode; box.removeChild(el); revDropEmptyShells(box); return; }
      revKids(el, "delText").forEach((d) => revRename(d, "t"));
      revKids(el, "delInstrText").forEach((d) => revRename(d, "instrText"));
      revUnwrap(el);
    });
  });
  // Wstawiona / usunięta kontrolka: znaczniki zakresu obejmują samą ramkę (w:sdt), treść ma własne
  ["Ins", "Del"].forEach((kind) => {
    const marks = revKids(doc.documentElement, `customXml${kind}RangeStart`);
    marks.forEach((start) => {
      let sdt = start.nextSibling;
      while (sdt && sdt.nodeType !== 1) sdt = sdt.nextSibling;
      const shell = sdt && (sdt.localName === "sdt" || sdt.localName === "customXml") ? sdt : null;
      if (ids && shell && (!touchedShells.has(shell) || revKids(shell, kind.toLowerCase()).length)) return; // decyzja o treści jeszcze przed nami
      if (ids && !shell) return;
      const box = shell && (revChildren(shell).find((c) => c.localName === "sdtContent") || shell);
      const own = [start, ...(box ? revChildren(box).filter((c) => c.localName === `customXml${kind}RangeStart` && c === revChildren(box).pop()) : [])];
      const nums = new Set(own.map((m) => revAttr(m, "id")));
      revKids(doc.documentElement, `customXml${kind}RangeEnd`).filter((m) => nums.has(revAttr(m, "id"))).forEach((m) => m.parentNode.removeChild(m));
      own.forEach((m) => m.parentNode?.removeChild(m));
      if (!shell?.parentNode || (mode === "accept") === (kind === "Ins")) return;
      revChildren(box).forEach((c) => shell.parentNode.insertBefore(c, shell));
      shell.parentNode.removeChild(shell);
    });
  });
  // zakresy przeniesień — same znaczniki
  ["moveFromRangeStart", "moveFromRangeEnd", "moveToRangeStart", "moveToRangeEnd"].forEach((tag) => {
    revKids(doc.documentElement, tag).forEach((el) => { if (!ids) el.parentNode?.removeChild(el); });
  });
  REV_CHANGE_TAGS.forEach((tag) => {
    revKids(doc.documentElement, tag).forEach((el) => {
      if (!el.parentNode || !picked.has(el)) return;
      if (!parts.has(el)) count++;
      if (mode === "accept") el.parentNode.removeChild(el);
      else revRestoreProps(el);
    });
  });
  rowsToRemove.forEach((tr) => { const box = tr.parentNode; if (box) { box.removeChild(tr); revDropEmptyShells(box); } });
  // od końca, żeby łączenie kilku akapitów pod rząd szło jak w Wordzie
  // Ostatni akapit w miejscu (treść, komórka) nie ma z czym się złączyć: gdy po przyjęciu jest
  // pusty — znika razem z końcem sekcji, który niósł (inaczej zostawał pusty akapit po usuniętym,
  // np. z porównania wersji). Jedyny akapit komórki / dokumentu i akapit za tabelą na końcu
  // komórki zostają (Word ich wymaga).
  merges.reverse().forEach((p) => {
    if (!p.parentNode || revMergeWithNext(p)) return;
    const box = p.parentNode;
    const all = revChildren(box), at = all.indexOf(p);
    const empty = !revChildren(p).some((c) => c.localName !== "pPr");
    const needed = box.localName !== "sdtContent" && (all.filter((c) => c.localName === "p").length < 2 || (box.localName === "tc" && at === all.length - 1 && all[at - 1]?.localName === "tbl"));
    if (empty && !needed) { box.removeChild(p); revDropEmptyShells(box); }
  });
  return count;
}

function removeCommentMarkersFromDoc(doc, ids) {
  const pick = (el) => !ids || ids.has(revAttr(el, "id"));
  let count = 0, changed = false; // sam zakres bez odnośnika (skasowała go przyjęta poprawka) to zmiana w pliku, ale nie kolejny komentarz
  ["commentRangeStart", "commentRangeEnd"].forEach((tag) => {
    revKids(doc.documentElement, tag).forEach((el) => { if (pick(el)) { el.parentNode.removeChild(el); changed = true; } });
  });
  revKids(doc.documentElement, "commentReference").forEach((el) => {
    if (!pick(el)) return;
    count++;
    const run = el.parentNode;
    el.parentNode.removeChild(el);
    if (run?.localName === "r" && !revChildren(run).some((c) => c.localName !== "rPr")) run.parentNode.removeChild(run);
  });
  return { count, changed: changed || count > 0 };
}

// Wołane z buildPatchedDocx: edit = { op: "revisions", action: "accept"|"reject"|"removeComments", ids?: string[] }
// Zwraca { xml: nowy document.xml, count } i sam zapisuje pozostałe części w zip.
async function applyRevisionsInZip(zip, documentXml, edit) {
  const ids = Array.isArray(edit.ids) && edit.ids.length ? new Set(edit.ids.map(String)) : null;
  let total = 0;
  let outXml = documentXml;
  const names = Object.keys(zip.files).filter((n) => REV_PARTS_RE.test(n));
  for (const name of names) {
    const xml = name === "word/document.xml" ? documentXml : await zip.file(name).async("string");
    const doc = new DOMParser().parseFromString(xml, "application/xml");
    let count, changed;
    if (edit.action === "removeComments") ({ count, changed } = removeCommentMarkersFromDoc(doc, ids));
    else changed = (count = applyRevisionsToDoc(doc, edit.action, ids)) > 0;
    if (!changed) continue;
    total += count;
    const out = new XMLSerializer().serializeToString(doc);
    if (name === "word/document.xml") outXml = out;
    else zip.file(name, out);
  }
  if (edit.action === "removeComments") {
    const cFile = zip.file("word/comments.xml");
    if (cFile) {
      const cDoc = new DOMParser().parseFromString(await cFile.async("string"), "application/xml");
      const removedParaIds = new Set();
      let removed = 0;
      revKids(cDoc.documentElement, "comment").forEach((c) => {
        if (ids && !ids.has(revAttr(c, "id"))) return;
        revKids(c, "p").forEach((p) => { const pid = p.getAttributeNS(W14_NS, "paraId"); if (pid) removedParaIds.add(pid.toUpperCase()); });
        c.parentNode.removeChild(c);
        removed++;
      });
      zip.file("word/comments.xml", new XMLSerializer().serializeToString(cDoc));
      total = Math.max(total, removed);
      // dodatkowe części komentarzy (Word 2013+) — bez osieroconych wpisów
      for (const extra of ["word/commentsExtended.xml", "word/commentsIds.xml", "word/commentsExtensible.xml"]) {
        const f = zip.file(extra);
        if (!f) continue;
        const d = new DOMParser().parseFromString(await f.async("string"), "application/xml");
        revChildren(d.documentElement).forEach((el) => {
          const pid = (Array.from(el.attributes).find((a) => a.localName === "paraId")?.value || "").toUpperCase();
          if (!ids || removedParaIds.has(pid)) d.documentElement.removeChild(el);
        });
        zip.file(extra, new XMLSerializer().serializeToString(d));
      }
    }
  }
  return { xml: outXml, count: total };
}

// ── plakietka przy panelu + jednorazowy komunikat po otwarciu pliku ─────────
let docReviewCounts = { changes: 0, comments: 0 };
let reviewNoticePending = false; // ustawia document.js, gdy treść nowego pliku jest już w pamięci
let reviewCountJob = 0;

async function refreshReviewCounts() {
  const job = ++reviewCountJob;
  const notice = reviewNoticePending; // liczenie poprzedniego pliku nie może zużyć komunikatu nowego
  let counts = { changes: 0, comments: 0 };
  if (originalFileBytes && window.JSZip) {
    try { counts = await countDocxRevisions(originalFileBytes); } catch (_) { /* plik nieczytelny = zero */ }
  }
  if (job !== reviewCountJob) return; // nowsze liczenie już trwa — spóźniony wynik nie może go nadpisać
  docReviewCounts = counts;
  if (typeof appFrame !== "undefined") appFrame.syncPanelCounts();
  if (typeof dwbMargin !== "undefined") dwbMargin.syncCounts?.(); // licznik nad dymkami
  // otwarty panel Recenzja nadąża za edycjami (Cofnij, zmiany z innych paneli)
  if (/** @type {HTMLDetailsElement | null} */ (document.getElementById("panel-review"))?.open && typeof runReviewScan === "function") runReviewScan().catch(() => {});
  if (notice && reviewNoticePending) {
    reviewNoticePending = false;
    const { changes, comments } = docReviewCounts;
    // wstążka: panel to „Zmiany i komentarze” na szynie (rail.js); bez wstążki — panel Recenzja
    if (changes || comments) toast(t(typeof dwbRail !== "undefined" && dwbRail?.isOn() ? "reviewOnOpenRail" : "reviewOnOpen", { changes, comments }), "info", { own: true });
  }
}

