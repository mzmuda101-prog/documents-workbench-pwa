// @ts-check
// Panel „Eksport” — TXT / HTML / Markdown z aktualnego dokumentu (razem z Twoimi edycjami) + druk / PDF.
// Wszystko lokalnie: budujemy z DOM podglądu, nic nie opuszcza urządzenia.

const exTxtBtn = document.getElementById("exTxtBtn");
const exMdBtn = document.getElementById("exMdBtn");
const exHtmlBtn = document.getElementById("exHtmlBtn");
const exPdfBtn = document.getElementById("exPdfBtn");
const exStatusEl = document.getElementById("exStatus");

function exportBaseName() {
  return (currentFileName || "dokument").replace(/\.docx$/i, "") || "dokument";
}

function exportListLevel(p) {
  const m = /docx-num-[\w-]+?-(\d+)(?:\s|$)/.exec(p.className || "");
  return m ? Number(m[1]) : -1;
}

const exportRunsText = (runs) => runs.map((r) => (r.br ? "\n" : r.noteRef ? `[${r.noteRef}]` : r.text)).join("").trim();

// Kilka akapitów jednego pojemnika (komórka tabeli, przypis) jako jeden ciąg z łamaniem linii między nimi
function exportJoinedRuns(root, opts) {
  const runs = [];
  const paras = [...root.querySelectorAll("p")];
  (paras.length ? paras : [root]).forEach((el) => {
    const part = extractExportRuns(el, opts);
    if (part.text) runs.push(...(runs.length ? [{ br: true }] : []), ...part.runs);
  });
  return runs;
}

function exportCell(cell) {
  const runs = exportJoinedRuns(cell);
  return { runs, text: exportRunsText(runs).replace(/\s+/g, " ") };
}

function exportIsBold(el, baseBold) {
  if (!el || el.nodeType !== 1) return false;
  if (el.tagName === "B" || el.tagName === "STRONG") return true;
  if (baseBold) return false;
  const fw = getComputedStyle(el).fontWeight;
  return fw === "bold" || parseInt(fw, 10) >= 600;
}

function exportIsItalic(el, baseItalic) {
  if (!el || el.nodeType !== 1) return false;
  if (el.tagName === "I" || el.tagName === "EM") return true;
  if (baseItalic) return false;
  return getComputedStyle(el).fontStyle === "italic";
}

// Zbiera fragmenty akapitu z zachowaniem łamań linii (<br>), pogrubienia, kursywy i odnośników przypisów.
function extractExportRuns(rootEl, opts = {}) {
  const baseStyle = getComputedStyle(rootEl);
  const baseBold = baseStyle.fontWeight === "bold" || parseInt(baseStyle.fontWeight, 10) >= 600;
  const baseItalic = baseStyle.fontStyle === "italic";
  const raw = [];
  let markNext = ""; // własny znak przypisu zapisany w następnym fragmencie: idzie do odnośnika, nie drugi raz do tekstu
  const walk = (node, bold, italic) => {
    if (node.nodeType === 3) {
      let s = (node.nodeValue || "").replace(/\uFEFF/g, "").replace(/[\t\r\n ]+/g, " ");
      if (s && markNext) { if (s.startsWith(markNext)) s = s.slice(markNext.length); markNext = ""; }
      if (s) raw.push({ text: s, bold, italic });
      return;
    }
    if (node.nodeType !== 1) return;
    const el = /** @type {HTMLElement} */ (node);
    if (el.classList?.contains("dwb-fmt-mark")) return;
    if (opts.skipNoteMark && (el.classList?.contains("dwb-note-mark") || el.tagName === "SUP" && el.dataset?.dwbNoteMark)) return;
    if (el.tagName === "BR") {
      raw.push({ br: true });
      return;
    }
    if (el.tagName === "SUP" && el.dataset?.dwbNote) {
      const inside = (el.textContent || "").replace(/\uFEFF/g, "").trim(), num = inside || el.dataset.dwbNoteNum || "";
      if (!inside) markNext = num;
      if (num) raw.push({ noteRef: num, noteKey: el.dataset.dwbNote });
      return;
    }
    const nextBold = bold || exportIsBold(el, baseBold);
    const nextItalic = italic || exportIsItalic(el, baseItalic);
    for (const child of el.childNodes) walk(child, nextBold, nextItalic);
  };
  for (const child of rootEl.childNodes) walk(child, false, false);

  // Złóż sąsiednie fragmenty o tym samym stylu i usuń nadmiarowe spacje przy krawędziach linii
  const merged = [];
  for (const r of raw) {
    if (r.br || r.noteRef) {
      merged.push(r);
      continue;
    }
    const prev = merged[merged.length - 1];
    if (prev && !prev.br && !prev.noteRef && prev.bold === r.bold && prev.italic === r.italic) {
      prev.text += r.text;
    } else {
      merged.push({ ...r });
    }
  }
  // Usuń końcowe puste <br> (znaczniki pustej linii contenteditable) i wiodące/końcowe spacje całego bloku
  while (merged.length && (merged[merged.length - 1].br || (!merged[merged.length - 1].noteRef && !merged[merged.length - 1].text.trim()))) {
    if (merged[merged.length - 1].br) merged.pop();
    else if (!merged[merged.length - 1].text.trim()) merged.pop();
    else break;
  }
  while (merged.length && !merged[0].br && !merged[0].noteRef) {
    merged[0].text = merged[0].text.replace(/^\s+/, "");
    if (!merged[0].text) merged.shift();
    else break;
  }
  if (merged.length && !merged[merged.length - 1].br && !merged[merged.length - 1].noteRef) {
    merged[merged.length - 1].text = merged[merged.length - 1].text.replace(/\s+$/, "");
    if (!merged[merged.length - 1].text) merged.pop();
  }
  // Wyczyść spacje tuż przed i tuż po <br>
  for (let i = 0; i < merged.length; i++) {
    if (!merged[i].br) continue;
    const prev = merged[i - 1];
    const next = merged[i + 1];
    if (prev && !prev.br && !prev.noteRef) prev.text = prev.text.replace(/[ \t]+$/, "");
    if (next && !next.br && !next.noteRef) next.text = next.text.replace(/^[ \t]+/, "");
  }
  const runs = merged.filter((r) => r.br || r.noteRef || r.text);
  return { runs, text: exportRunsText(runs) };
}

function collectExportFootnotes() {
  const host = docCanvasEl?.querySelector(".docx-preview-host");
  if (!host) return [];
  const seen = new Set();
  const items = [];
  // Edycja trzyma przypisy dolne w kilku listach (strony, pod tekstem) — w pliku idą po numerach
  const order = (li) => Number(li.dataset.dwbNoteOrder) || 0;
  const list = [...host.querySelectorAll("section.docx")].flatMap((sec) => ["footnote", "endnote"].flatMap((kind) =>
    [...sec.querySelectorAll(`:scope > ol.dwb-notes > li[data-dwb-note^="${kind}:"]`)].sort((a, b) => order(a) - order(b))));
  list.forEach((li) => {
    const key = li.getAttribute("data-dwb-note") || "";
    if (key && seen.has(key)) return;
    const refSup = key ? /** @type {HTMLElement | null} */ (host.querySelector(`sup[data-dwb-note="${CSS.escape(key)}"]`)) : null;
    const num = (li.getAttribute("data-dwb-note-num") || refSup?.textContent || refSup?.dataset.dwbNoteNum || String(items.length + 1)).replace(/\uFEFF/g, "").trim();
    const runs = exportJoinedRuns(li, { skipNoteMark: true });
    // Usuń powtórzony numer przypisu na samym początku treści, jeśli jest
    if (runs[0] && !runs[0].br && !runs[0].noteRef && num) {
      const re = new RegExp(`^${num.replace(/[.*+?^${}()|[\]\\]/g, "\\$&")}[.\\s]+`);
      const stripped = runs[0].text.replace(re, "");
      if (stripped !== runs[0].text) {
        runs[0] = { ...runs[0], text: stripped };
        if (!runs[0].text) runs.shift();
      }
    }
    const text = exportRunsText(runs);
    if (!text) return;
    if (key) seen.add(key);
    items.push({ num, text, runs, key });
  });
  return items;
}

// Model neutralny: [{ kind: "heading"|"para"|"li"|"table"|"footnotes", level, text, runs, rows, items }]
function buildExportModel() {
  const { outline } = analyzeDocumentDom(docCanvasEl);
  const model = [];
  outline.forEach((item) => {
    if (item.type === "table") {
      if (item.el.parentElement?.closest("table")) return; // tabela w komórce: jej tekst jest już w tej komórce
      const rows = [...item.el.querySelectorAll("tr")].filter((tr) => tr.closest("table") === item.el).map((tr) => [...tr.children].map(exportCell));
      if (rows.length) model.push({ kind: "table", rows });
      return;
    }
    if (item.el.closest?.("table")) return;
    const { runs, text } = extractExportRuns(item.el);
    if (!text) return;
    if (item.type === "heading") { model.push({ kind: "heading", level: item.level || 2, text, runs }); return; }
    const lvl = exportListLevel(item.el);
    // numer listy jak w Wordzie („1.”, „a)”, „II.”) — list-numbering.js; punktor = null
    const label = lvl >= 0 && typeof dwbListNum !== "undefined" ? dwbListNum.labelOf(item.el) : null;
    model.push(lvl >= 0 ? { kind: "li", level: lvl, text, runs, label: label && label.trim() ? label.trim() : null } : { kind: "para", text, runs });
  });
  const footnotes = collectExportFootnotes();
  if (footnotes.length) model.push({ kind: "footnotes", items: footnotes });
  return model;
}

function exportToTxt(model) {
  const line = (b) => {
    if (b.kind === "table") return b.rows.map((r) => r.map((c) => c.text).join("\t")).join("\n");
    if (b.kind === "li") return `${"  ".repeat(b.level)}${b.label || "•"} ${b.text}`; // jak „Zwykły tekst” z Worda: prawdziwe numery
    if (b.kind === "footnotes") return `---\n${b.items.map((n) => `[${n.num}] ${n.text}`).join("\n")}`;
    return b.text;
  };
  // punkty jednej listy jeden pod drugim, reszta bloków oddzielona pustą linią
  return model.map((b, i) => (i ? (b.kind === "li" && model[i - 1].kind === "li" ? "\n" : "\n\n") : "") + line(b)).join("") + "\n";
}

function mdEscape(s) {
  return s.replace(/([\\`*_{}\[\]<>|])/g, "\\$1");
}

function mdEscapeBlockStarts(s) {
  return s
    .replace(/(^|\n)([ \t]*)(#{1,6})(?=\s|$)/g, "$1$2\\$3")
    .replace(/(^|\n)([ \t]*)([-+*])(?=\s)/g, "$1$2\\$3")
    .replace(/(^|\n)([ \t]*\d+)([.)])(?=\s)/g, "$1$2\\$3")
    .replace(/(^|\n)([ \t]*)>/g, "$1$2\\>");
}

function mdRunsWith(runs, fallbackText, opts = {}) {
  const brStr = opts.oneLine ? "<br>" : "  \n";
  if (!Array.isArray(runs) || !runs.length) return mdEscape(fallbackText || "").replace(/\n/g, brStr);
  const isWord = (ch) => !!ch && /[\p{L}\p{N}]/u.test(ch);
  const isPunct = (ch) => !!ch && /[\p{P}\p{S}]/u.test(ch);
  return runs.map((r, idx) => {
    if (r.br) return brStr;
    if (r.noteRef) return `[^${opts.ids?.get(r.noteKey) || r.noteRef}]`;
    const m = /^(\s*)([\s\S]*?)(\s*)$/.exec(r.text || "");
    const pre = m ? m[1] : "";
    const core = m ? m[2] : "";
    const post = m ? m[3] : "";
    if (!core) return pre + post;
    let out = mdEscape(core);
    if (r.bold || r.italic) {
      const prevRun = idx > 0 ? runs[idx - 1] : null;
      const nextRun = idx + 1 < runs.length ? runs[idx + 1] : null;
      const prevCh = pre ? pre[pre.length - 1] : (prevRun && !prevRun.br && !prevRun.noteRef && prevRun.text ? prevRun.text[prevRun.text.length - 1] : "");
      const nextCh = post ? post[0] : (nextRun && !nextRun.br && !nextRun.noteRef && nextRun.text ? nextRun.text[0] : "");
      const badFlank = (isWord(prevCh) && isPunct(core[0])) || (isPunct(core[core.length - 1]) && isWord(nextCh));
      if (badFlank) {
        if (r.italic) out = `<em>${out}</em>`; // treść znacznika to dalej Markdown, więc zostaje mdEscape
        if (r.bold) out = `<strong>${out}</strong>`;
      } else if (r.bold && r.italic) out = `***${out}***`;
      else if (r.bold) out = `**${out}**`;
      else out = `*${out}*`;
    }
    return pre + out + post;
  }).join("");
}

function exportToMarkdown(model) {
  const out = [];
  // Markdown łączy przypis z odnośnikiem po znaczniku: gdy numery się powtarzają (od nowa na stronie, dwa „*”) albo własny
  // znak psuje składnię („[1]”), idą kolejne liczby. Liczą się też odnośniki do pustych przypisów, których nie ma na liście.
  const notes = model.flatMap((b) => (b.kind === "footnotes" ? b.items : []));
  const runs = model.flatMap((b) => (b.kind === "table" ? b.rows.flat() : b.kind === "footnotes" ? b.items : [b])).flatMap((x) => x.runs || []);
  const nums = new Map([...notes.map((n) => [n.key, n.num]), ...runs.filter((r) => r.noteRef).map((r) => [r.noteKey, r.noteRef])]);
  const all = [...nums.values()];
  const ids = new Map(new Set(all).size < all.length || all.some((n) => /[\s[\]^\\|`<>]/.test(n)) ? [...nums.keys()].map((key, i) => [key, String(i + 1)]) : []);
  const mdRuns = (runs, text, opts = {}) => mdRunsWith(runs, text, { ...opts, ids });
  model.forEach((b, i) => {
    if (b.kind === "heading") out.push(`${"#".repeat(Math.min(6, b.level))} ${mdRuns(b.runs, b.text, { oneLine: true })}`);
    else if (b.kind === "li") {
      // „1.” / „1)” — lista numerowana Markdownu; inne numery (a), II.) zostają przy tekście
      const numbered = b.label && /^\d+[.)]$/.test(b.label);
      const item = `${"  ".repeat(b.level)}${numbered ? b.label : "-"} ${b.label && !numbered ? `${mdEscape(b.label)} ` : ""}${mdRuns(b.runs, b.text)}`;
      const prev = model[i - 1];
      if (prev?.kind === "li" && out.length) out[out.length - 1] += `\n${item}`;
      else out.push(item);
    } else if (b.kind === "table") {
      const width = Math.max(...b.rows.map((r) => r.length));
      const line = (r) => `| ${Array.from({ length: width }, (_, c) => (r[c] ? mdRuns(r[c].runs, r[c].text, { oneLine: true }) : "")).join(" | ")} |`;
      out.push([line(b.rows[0]), `|${" --- |".repeat(width)}`, ...b.rows.slice(1).map(line)].join("\n"));
    } else if (b.kind === "footnotes") {
      out.push(b.items.map((n) => `[^${ids.get(n.key) || n.num}]: ${mdRuns(n.runs, n.text)}`).join("\n"));
    } else out.push(mdEscapeBlockStarts(mdRuns(b.runs, b.text)));
  });
  return `${out.join("\n\n")}\n`;
}

function htmlRuns(runs, fallbackText) {
  if (!Array.isArray(runs) || !runs.length) return escHtml(fallbackText || "").replace(/\n/g, "<br>");
  return runs.map((r) => {
    if (r.br) return "<br>";
    if (r.noteRef) return `<sup>${escHtml(r.noteRef)}</sup>`;
    let out = escHtml(r.text || "");
    if (r.bold) out = `<strong>${out}</strong>`;
    if (r.italic) out = `<em>${out}</em>`;
    return out;
  }).join("");
}

function exportToHtmlBody(model) {
  const out = [];
  let inList = false;
  model.forEach((b) => {
    if (b.kind !== "li" && inList) { out.push("</ul>"); inList = false; }
    if (b.kind === "heading") out.push(`<h${Math.min(6, b.level)}>${htmlRuns(b.runs, b.text)}</h${Math.min(6, b.level)}>`);
    else if (b.kind === "li") {
      if (!inList) { out.push("<ul>"); inList = true; }
      out.push(b.label
        ? `<li style="margin-left:${b.level * 1.2}em;list-style:none">${escHtml(b.label)} ${htmlRuns(b.runs, b.text)}</li>`
        : `<li style="margin-left:${b.level * 1.2}em">${htmlRuns(b.runs, b.text)}</li>`);
    } else if (b.kind === "table") {
      out.push("<table>", ...b.rows.map((r, i) => `<tr>${r.map((c) => `<${i ? "td" : "th"}>${htmlRuns(c.runs, c.text)}</${i ? "td" : "th"}>`).join("")}</tr>`), "</table>");
    } else if (b.kind === "footnotes") {
      out.push("<hr>", '<ol class="footnotes">', ...b.items.map((n) => (/^\d+$/.test(n.num)
        ? `<li value="${n.num}">${htmlRuns(n.runs, n.text)}</li>`
        : `<li style="list-style:none">${escHtml(n.num)}${/[\p{L}\p{N}]$/u.test(n.num) ? "." : ""} ${htmlRuns(n.runs, n.text)}</li>`)) /* końcowe: i, ii… */, "</ol>");
    } else out.push(`<p>${htmlRuns(b.runs, b.text)}</p>`);
  });
  if (inList) out.push("</ul>");
  return out.join("\n");
}

function exportToHtml(model, title) {
  return `<!doctype html>
<html lang="${currentLang}"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>${escHtml(title)}</title>
<style>body{font:16px/1.6 system-ui,sans-serif;max-width:760px;margin:2rem auto;padding:0 1rem;color:#111}
table{border-collapse:collapse;margin:1rem 0}td,th{border:1px solid #bbb;padding:.35rem .6rem;vertical-align:top}th{background:#f2f2f2}</style>
</head><body>
${exportToHtmlBody(model)}
</body></html>
`;
}

function downloadTextFile(text, name, mime) {
  const blob = new Blob([text], { type: `${mime};charset=utf-8` });
  if (typeof downloadBlob === "function") { downloadBlob(blob, name); return; }
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = name;
  a.click();
  setTimeout(() => URL.revokeObjectURL(url), 30000);
}

async function runExport(kind) {
  if (!originalFileBytes) { toast(t("noFileToSave"), "error"); return; }
  const model = buildExportModel();
  if (!model.length) { toast(t("exportEmpty"), "info"); return; }
  if (dwbPass.lock() && !(await dwbPass.okPlain())) return;
  const base = exportBaseName();
  if (kind === "txt") downloadTextFile(exportToTxt(model), `${base}.txt`, "text/plain");
  else if (kind === "md") downloadTextFile(exportToMarkdown(model), `${base}.md`, "text/markdown");
  else downloadTextFile(exportToHtml(model, base), `${base}.html`, "text/html");
  const msg = t("exportDone", { name: `${base}.${kind}` });
  if (exStatusEl) exStatusEl.textContent = msg;
  toast(msg, "success");
}

// Druk / PDF: wierny układ stron z podglądu w ukrytej ramce (sama strona, bez interfejsu).
// Na telefonie w trybie „Dopasuj” podgląd jest przeformatowany — wtedy drukujemy tekst z nagłówkami.
function printDocument() {
  if (!originalFileBytes) { toast(t("noFileToSave"), "error"); return; }
  const host = docCanvasEl?.querySelector(".docx-preview-host");
  if (!host) return;
  const reflow = typeof shouldUseMobileReflow === "function" && shouldUseMobileReflow();
  const base = exportBaseName();
  const html = reflow
    ? exportToHtml(buildExportModel(), base)
    : `<!doctype html><html lang="${currentLang}"><head><meta charset="utf-8"><title>${escHtml(base)}</title>
<style>@page{margin:0}html,body{margin:0;background:#fff}
.docx-wrapper{background:none!important;padding:0!important}
.docx-wrapper>section.docx{box-shadow:none!important;margin:0 auto!important;break-after:page}
.search-hit,.search-hit-active{background:none!important;outline:none!important}
.dwb-page-break{display:none!important}</style></head>
<body>${host.outerHTML}</body></html>`;
  const frame = document.createElement("iframe");
  frame.setAttribute("aria-hidden", "true");
  frame.style.cssText = "position:fixed;right:0;bottom:0;width:0;height:0;border:0;visibility:hidden";
  frame.onload = () => {
    setTimeout(() => {
      try { const win = /** @type {Window} */ (frame.contentWindow); win.focus(); win.print(); } catch (_) { toast(t("exportPrintFail"), "error"); }
      setTimeout(() => frame.remove(), 60000);
    }, 250);
  };
  document.body.appendChild(frame);
  frame.srcdoc = html;
}

exTxtBtn?.addEventListener("click", () => runExport("txt"));
exMdBtn?.addEventListener("click", () => runExport("md"));
exHtmlBtn?.addEventListener("click", () => runExport("html"));
// Zapisz jako PDF: podgląd wydruku z prawdziwymi stronami (print-preview.js) + podpowiedź, co wybrać w oknie druku
exPdfBtn?.addEventListener("click", () => (typeof dwbPrint !== "undefined" ? dwbPrint.open({ pdf: true }) : printDocument()));
