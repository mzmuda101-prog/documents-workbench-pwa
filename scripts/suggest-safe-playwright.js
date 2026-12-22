// suggest-safe-playwright.js — tryb Sugerowanie niczego nie gubi (v1.02.07).
//
// 1) Silnik (docx-redline.js): każda operacja na pliku wzorcowym → plik z poprawkami →
//    „Odrzuć wszystkie” = plik sprzed zmiany, „Akceptuj wszystkie” = to, co było widać.
//    Porównanie jest osobne od silnika (snapshot niżej): treść, style, listy, tabele, obrazy,
//    przypisy, sekcje, nagłówki. Do tego walidator Open XML SDK (gdy jest .NET).
// 2) Aplikacja: odświeżenie i „Przywróć”, usuwanie z przycisków, „Pokaż poprawki”, wyłączenie
//    Sugerowania i Cofnij, blokada tego, czego nie da się śledzić, pytanie o imię.
// ENGINE=webkit. PART=engine|app — tylko jedna część.

const fs = require("fs");
const os = require("os");
const path = require("path");
const pw = require("playwright");
const { APP_URL } = require("./docx-test-helpers");
const ooxml = require("./ooxml-validate");
const { buildSuggestDoc } = require("./fixtures/suggest-doc");
const review = require("./fixtures/suggest-review-cases");

const ENGINE = process.env.ENGINE === "webkit" ? "webkit" : "chromium";
const PART = process.env.PART || "";
const DOCX = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
const OUT = process.env.OUT || fs.mkdtempSync(path.join(os.tmpdir(), "dwb-suggest-"));
const results = [];
const check = (name, ok, detail) => { results.push({ name, ok: !!ok, detail }); };

// Skrót dokumentu niezależny od silnika: bloki z właściwościami i fragmentami (format + treść).
function installSnapshot() {
  const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
  const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  const kids = (e) => Array.from(e.childNodes).filter((n) => n.nodeType === 1);
  const kid = (e, n) => e && kids(e).find((x) => x.localName === n);
  window.__snap = async (bytes, mode) => {
    // „Akceptuj / Odrzuć wszystkie” tą samą drogą co w aplikacji (z porządkami po przypisach i komentarzach)
    const b = mode ? (await buildPatchedDocx(bytes, [{ op: "revisions", action: mode, ids: null }], { forcePrune: true })).bytes : bytes;
    const zip = await JSZip.loadAsync(b);
    const read = async (n) => (zip.file(n) ? new DOMParser().parseFromString(await zip.file(n).async("string"), "application/xml") : null);
    // każda część (treść, nagłówek, przypisy…) ma własne relacje: ten sam numer może znaczyć co innego
    const relsOf = async (n) => new Map(Array.from((await read(n.replace("word/", "word/_rels/") + ".rels"))?.documentElement.children || []).map((r) => [r.getAttribute("Id"), `${r.getAttribute("Target")}`]));
    const all = new Map();
    const open = async (n) => { const d = await read(n); if (d) all.set(d, await relsOf(n)); return d; };
    const rels = { get: (id, n) => all.get(n.ownerDocument).get(id), has: (id, n) => all.get(n.ownerDocument).has(id) };
    const media = async (rid, n) => { const f = zip.file(`word/${rels.get(rid, n)}`); if (!f) problems.push(`obraz bez pliku ${rid}`); return f ? `bajty:${(await f.async("uint8array")).length}` : `adres:${rels.get(rid, n)}`; };
    const notes = {};
    for (const k of ["footnote", "endnote"]) { const d = await open(`word/${k}s.xml`); notes[k] = new Map(d ? Array.from(d.getElementsByTagNameNS(W, k)).map((n) => [n.getAttributeNS(W, "id"), n]) : []); }
    const problems = [];
    const prop = (e, skip = []) => !e ? "" : kids(e).filter((c) => !skip.includes(c.localName) && !/Change$/.test(c.localName)).map((c) => {
      const at = Array.from(c.attributes).filter((a) => !/^xmlns|rsid/.test(a.name)).map((a) => `${a.localName}=${a.value}`).filter((x) => !(/^val=(1|true|on)$/.test(x) && /^(b|i|bCs|iCs|strike|caps|smallCaps|keepNext|keepLines|pageBreakBefore)$/.test(c.localName))).sort().join(",");
      return `${c.localName}(${at}${kids(c).length ? `;${prop(c)}` : ""})`;
    }).sort().join(" ");
    const inline = async (box) => {
      const out = [];
      const push = (fmt, s) => { const l = out[out.length - 1]; if (l && l[0] === fmt) l[1] += s; else out.push([fmt, s]); };
      const walk = async (e, ctx) => {
        for (const n of kids(e)) {
          const k = n.localName;
          if (["pPr", "bookmarkStart", "bookmarkEnd", "commentRangeStart", "commentRangeEnd", "proofErr", "tcPr"].includes(k)) continue;
          if (k === "ins" || k === "del" || /^move/.test(k)) { problems.push(`została poprawka ${k}`); await walk(n, ctx); continue; }
          if (k === "hyperlink") { const rid = n.getAttributeNS(R, "id"); if (rid && !rels.has(rid, n)) problems.push(`link bez relacji ${rid}`); await walk(n, `${ctx}link:${rid ? rels.get(rid, n) : `#${n.getAttributeNS(W, "anchor")}`} `); continue; }
          if (k !== "r") { push(ctx, `<${k}:${prop(kid(n, "sdtPr"), ["id"])}:${n.textContent}${n.getAttributeNS(W, "instr") || ""}>`); continue; }
          const fmt = `${ctx}${prop(kid(n, "rPr"))}`;
          for (const c of kids(n)) {
            if (c.localName === "rPr" || c.localName === "commentReference" || c.localName === "lastRenderedPageBreak") continue;
            if (c.localName === "t") push(fmt, c.textContent);
            else if (/^(foot|end)noteReference$/.test(c.localName)) {
              const kind = c.localName.replace("Reference", ""), note = notes[kind].get(c.getAttributeNS(W, "id"));
              if (!note) problems.push(`przypis bez treści ${c.getAttributeNS(W, "id")}`);
              push(fmt, `[${kind}:${note ? (await Promise.all(kids(note).map(async (p) => `${prop(kid(p, "pPr"))}/${JSON.stringify(await inline(p))}`))).join("¶") : "?"}]`);
            } else if (c.getElementsByTagNameNS("*", "blip").length) {
              const ext = c.getElementsByTagNameNS("*", "extent")[0];
              push(fmt, `[obraz ${await media(c.getElementsByTagNameNS("*", "blip")[0].getAttributeNS(R, "embed"), c)} ${ext?.getAttribute("cx")}x${ext?.getAttribute("cy")}]`);
            } else push(fmt, `<${c.localName}${Array.from(c.attributes).filter((a) => !/^xmlns/.test(a.name)).map((a) => ` ${a.localName}=${a.value}`).join("")}>${c.textContent}`);
          }
        }
      };
      await walk(box, "");
      return out.filter((x) => x[1] !== "");
    };
    // sekcja bez własnego nagłówka ma ten z poprzedniej — porównujemy to, co widać, nie miejsce zapisu
    const inherited = new Map();
    const sect = (s) => {
      if (!s) return "";
      kids(s).filter((c) => /^(header|footer)Reference$/.test(c.localName)).forEach((c) => inherited.set(`${c.localName}:${c.getAttributeNS(W, "type")}`, rels.get(c.getAttributeNS(R, "id"), c)));
      return ` SEKCJA{${prop(s, ["headerReference", "footerReference"])} ${[...inherited].map((x) => x.join("=")).sort().join(" ")}}`;
    };
    const blocks = async (c, pad) => {
      const out = [];
      for (const n of kids(c)) {
        const k = n.localName;
        if (k === "p") { const pPr = kid(n, "pPr"); out.push(`${pad}P{${prop(pPr, ["rPr", "sectPr"])}|${prop(kid(pPr, "rPr"))}}${JSON.stringify(await inline(n))}${sect(kid(pPr, "sectPr"))}`); if (kid(kid(pPr, "rPr") || n, "ins") || kid(kid(pPr, "rPr") || n, "del")) problems.push("znak akapitu z poprawką"); }
        else if (k === "tbl") {
          out.push(`${pad}TABELA{${prop(kid(n, "tblPr"))}|${prop(kid(n, "tblGrid"))}}`);
          for (const r of kids(n).filter((x) => x.localName === "tr")) { out.push(`${pad} WIERSZ{${prop(kid(r, "trPr"))}}`); for (const t of kids(r).filter((x) => x.localName === "tc")) { out.push(`${pad}  KOM{${prop(kid(t, "tcPr"))}}`); out.push(...await blocks(t, `${pad}   `)); } }
        } else if (k === "sdt") { out.push(`${pad}SDT{${prop(kid(n, "sdtPr"), ["id"])}}`); out.push(...await blocks(kid(n, "sdtContent"), `${pad} `)); }
        else if (k === "sectPr") out.push(`${pad}${sect(n)}`);
      }
      return out;
    };
    const main = await open("word/document.xml");
    const lines = await blocks(main.getElementsByTagNameNS(W, "body")[0], "");
    for (const n of Object.keys(zip.files).filter((x) => /^word\/(header|footer)\d*\.xml$/.test(x)).sort()) lines.push(`${n}:`, ...await blocks((await open(n)).documentElement, " "));
    const cx = await open("word/comments.xml");
    const refs = new Set(Array.from(main.getElementsByTagNameNS(W, "commentReference")).map((e) => e.getAttributeNS(W, "id")));
    lines.push(`KOMENTARZE: ${cx ? Array.from(cx.getElementsByTagNameNS(W, "comment")).filter((c) => refs.has(c.getAttributeNS(W, "id"))).map((c) => c.textContent + Array.from(c.getElementsByTagNameNS("*", "*")).filter((e) => e.hasAttributeNS(R, "id") || e.hasAttributeNS(R, "embed")).map((e) => ` →${rels.get(e.getAttributeNS(R, "id") || e.getAttributeNS(R, "embed"), e)}`).join("")).sort().join(" | ") : ""}`);
    return [...lines, ...problems.map((x) => `PROBLEM: ${x}`)];
  };
  window.__diff = (a, b) => { const i = a.findIndex((x, k) => x !== b[k]); return i < 0 && a.length === b.length ? null : { i, jest: a[i < 0 ? b.length : i], ma_byc: b[i < 0 ? a.length : i], linii: [a.length, b.length] }; };
  window.__b64 = (u8) => { let s = ""; for (let i = 0; i < u8.length; i += 0x8000) s += String.fromCharCode(...u8.subarray(i, i + 0x8000)); return btoa(s); };
  // Wspólne sprawdzenia każdego pliku z poprawkami: numery bez powtórek, zmiany policzone, decyzje po autorze i tryb awaryjny
  window.__extra = async (old, now, red, opts) => {
    const out = {}, zip = await JSZip.loadAsync(red.bytes), ids = new Map();
    for (const n of Object.keys(zip.files).filter((x) => /^word\/(document|header\d*|footer\d*|footnotes|endnotes)\.xml$/.test(x))) {
      for (const m of (await zip.file(n).async("string")).matchAll(/<w:(ins|del|moveFrom|moveTo|cellIns|cellDel|cellMerge|numberingChange|\w+Change) [^>]*?w:id="(-?\d+)"/g)) ids.set(m[2], [...(ids.get(m[2]) || []), m[1]]);
    }
    out.dup = [...ids].filter((x) => x[1].length > 1).map((x) => `${x[0]}: ${x[1].join("+")}`).join("; ");
    out.n = red.stats.changed + red.stats.added + red.stats.removed;
    const scan = await scanDocxRevisions(red.bytes), mine = scan.changes.filter((c) => c.author === opts.author).map((c) => c.id);
    out.authors = [...scan.authors.keys()].sort().join();
    const by = async (action, list) => (await buildPatchedDocx(red.bytes, [{ op: "revisions", action, ids: list }], { forcePrune: true })).bytes;
    // tylko moje: po odrzuceniu zostaje „przed” z cudzymi poprawkami, po przyjęciu „po” z cudzymi — więc dalsze Odrzuć / Akceptuj daje to samo
    if (mine.length) {
      const [rej, acc] = [await by("reject", mine), await by("accept", mine)];
      out.mineRej = __diff(await __snap(rej, "reject"), await __snap(old, "reject")) || __diff(await __snap(rej, "accept"), await __snap(old, "accept"));
      out.mineAcc = __diff(await __snap(acc, "accept"), await __snap(now, "accept"));
      out.left = [...new Set([rej, acc].map((b) => b))].length && (await Promise.all([rej, acc].map(async (b) => (await scanDocxRevisions(b)).changes.filter((c) => c.author === opts.author || c.author === "?").map((c) => c.kind).join()))).filter(Boolean).join(" / ");
    }
    // tryb awaryjny (całe bloki) ma dawać ten sam wynik — włącza się, gdy dokładna różnica zawiedzie
    try {
      const [a, b, c] = await Promise.all([old, now, now].map((x) => JSZip.loadAsync(x)));
      const state = await rlBuild(a, b, opts, true);
      out.coarse = (await rlVerify(a, c, state, true)) ? null : "wynik niezgodny";
    } catch (e) { out.coarse = String(e.message); }
    return out;
  };
  // numer akapitu po początku tekstu
  window.__at = async (bytes, start) => { const d = await getDocumentXmlDom(bytes); const i = collectParagraphElements(d.documentElement, "all").findIndex((p) => p.textContent.startsWith(start)); if (i < 0) throw new Error(`brak akapitu „${start}”`); return i; };
}

// Operacje: nazwa → funkcja w stronie (bytes) → lista operacji buildPatchedDocx (kolejno, każda na wyniku poprzedniej)
const CASES = {
  "usunięty wiersz": async (at) => [{ op: "table", action: "delRow", index: await at("A2") }],
  "usunięty pierwszy wiersz (początek scalenia)": async (at) => [{ op: "table", action: "delRow", index: await at("M1") }],
  "usunięta tabela": async (at) => [{ op: "table", action: "delTable", index: await at("A2") }],
  "usunięta kolumna": async (at) => [{ op: "table", action: "delCol", index: await at("B2") }],
  "nowa kolumna": async (at) => [{ op: "table", action: "colRight", index: await at("B2") }],
  "nowy wiersz": async (at) => [{ op: "table", action: "rowBelow", index: await at("A2") }],
  "scalone komórki": async (at) => [{ op: "table", action: "merge", dir: "right", index: await at("A2") }],
  "cieniowanie komórki": async (at) => [{ op: "table", action: "shade", fill: "FFEE00", scope: "cell", index: await at("A2") }],
  "wyrównanie w komórce": async (at) => [{ op: "table", action: "align", v: "center", h: "right", scope: "table", index: await at("A2") }],
  "wiersz nagłówka": async (at) => [{ op: "table", action: "headerRow", index: await at("A1") }],
  "wstawiona tabela": async (at) => [{ op: "tableInsert", index: await at("Kaucja"), rows: 2, cols: 2 }],
  "styl Nagłówek 2": async (at) => [{ op: "paraFormat", indices: [await at("Czynsz")], style: "h2", resetDirect: true }],
  "wyrównanie": async (at) => [{ op: "paraFormat", indices: [await at("Czynsz"), await at("Kaucja")], align: "center" }],
  "lista numerowana": async (at) => [{ op: "list", indices: [await at("Czynsz"), await at("Kaucja")], kind: "number" }],
  "zdjęta lista": async (at) => [{ op: "list", indices: [await at("Punkt pierwszy")], kind: "none" }],
  "poziom listy": async (at) => [{ op: "listLevel", index: await at("Punkt drugi"), delta: 1 }],
  "podział strony": async (at) => [{ op: "pageBreak", index: await at("Kaucja"), mode: "before" }],
  "linia pozioma": async (at) => [{ op: "hrule", index: await at("Kaucja") }],
  "podział sekcji": async (at) => [{ op: "sectionBreak", index: await at("Kaucja"), kind: "nextPage" }],
  "orientacja strony": async (at) => [{ op: "pageSetup", index: await at("Kaucja"), orient: "landscape", scope: "all" }],
  "kolumny": async (at) => [{ op: "columns", index: await at("Kaucja"), num: 2, scope: "all" }],
  "obraz: rozmiar": async (at) => [{ op: "image", index: await at("Zdjęcie:"), nth: 0, action: "size", widthPct: 20 }],
};
// Zmiany treści robione wprost w XML (to, co w aplikacji robi pisanie, Delete i zaznaczenie)
const XML_CASES = {
  "usunięte zdjęcie": (d, h) => { const r = h.p("Zdjęcie:").getElementsByTagNameNS(h.W, "drawing")[0].parentNode; r.parentNode.removeChild(r); },
  "usunięty akapit ze zdjęciem": (d, h) => h.drop(h.p("Zdjęcie:")),
  "usunięty akapit z przypisem": (d, h) => h.drop(h.p("Umowa z przypisem")),
  "usunięty sam odnośnik przypisu": (d, h) => { const r = h.p("Umowa z przypisem").getElementsByTagNameNS(h.W, "footnoteReference")[0].parentNode; r.parentNode.removeChild(r); },
  "usunięty akapit z linkiem": (d, h) => h.drop(h.p("Strona:")),
  "usunięty akapit z komentarzem": (d, h) => h.drop(h.p("Uwaga do")),
  "usunięty akapit z polem i kontrolką": (d, h) => { h.drop(h.p("Data:")); h.drop(h.p("Pole wyboru")); },
  "tekst zmieniony obok pola": (d, h) => { h.t("Data:").textContent = "Termin: "; },
  "pogrubione pół słowa": (d, h) => h.bold("Czynsz", 0, 3),
  "pogrubienie i zmiana słowa naraz": (d, h) => { h.bold("Czynsz", 0, 6); const t = h.t(" wynosi 2000"); t.textContent = t.textContent.replace("2000", "2500"); },
  "zdjęte pogrubienie": (d, h) => { const r = h.t("ważne").parentNode; r.removeChild(r.firstChild); },
  "usunięte wszystko": (d, h) => { const b = h.body; Array.from(b.childNodes).forEach((n) => { if (n.localName !== "sectPr") b.removeChild(n); }); b.insertBefore(d.createElementNS(h.W, "w:p"), b.firstChild); },
  "usunięty koniec sekcji": (d, h) => h.drop(h.p("Koniec części")),
  "usunięty blok kontrolki": (d, h) => { const p = h.p("W kontrolce"); h.drop(p.parentNode.parentNode); },
  "usunięte akapity przed tabelą i tabela": (d, h) => { let n = h.p("Kaucja"); const tbl = h.p("A1").parentNode.parentNode.parentNode; while (n !== tbl) { const x = n.nextSibling; h.drop(n); n = x; } h.drop(tbl); },
  "zmiana w komórce i usunięty inny wiersz": (d, h) => { h.t("B3").textContent = "B3 zmienione"; h.drop(h.p("A2").parentNode.parentNode); },
  "zmiana w tabeli zagnieżdżonej": (d, h) => { h.t("Wewnątrz").textContent = "Wewnątrz inaczej"; },
  "usunięte zdanie z twardym podziałem strony": (d, h) => { const t = h.t("Przed podziałem"); t.textContent = "Inny początek"; },
  "usunięty ostatni akapit": (d, h) => h.drop(h.p("Ostatni akapit")),
  "nowy akapit na końcu": (d, h) => { const p = h.p("Ostatni akapit"), c = d.createElementNS(h.W, "w:p"); c.appendChild(h.p("Kaucja").getElementsByTagNameNS(h.W, "r")[0].cloneNode(true)); p.parentNode.insertBefore(c, p.nextSibling); },
  "usunięty drugi akapit w komórce": (d, h) => h.drop(h.p("B3 drugi")),
  "nowy akapit w komórce": (d, h) => { const p = h.p("A2"), c = p.cloneNode(true); p.parentNode.insertBefore(c, p.nextSibling); c.getElementsByTagNameNS(h.W, "t")[0].textContent = "A2 bis"; },
  "nowy blok kontrolki": (d, h) => { const s = h.p("W kontrolce").parentNode.parentNode, c = s.cloneNode(true); c.getElementsByTagNameNS(h.W, "id")[0].setAttributeNS(h.W, "w:val", "4499"); s.parentNode.insertBefore(c, h.p("Kaucja")); },
  "zmieniona treść nagłówka strony": null,
  "zmieniona treść przypisu": null,
};

async function engine(browser) {
  const page = await (await browser.newContext({ serviceWorkers: "block" })).newPage();
  const errors = [];
  page.on("pageerror", (e) => errors.push(e.message));
  await page.addInitScript(() => sessionStorage.setItem("introPlayed", "true"));
  await page.goto(APP_URL, { waitUntil: "load" });
  await page.evaluate(() => ensureDocLibs(true));
  await page.evaluate(installSnapshot);
  await page.evaluate(review.installCases);
  const base = (await buildSuggestDoc()).toString("base64");
  const basePath = path.join(OUT, "wzor.docx");
  fs.writeFileSync(basePath, Buffer.from(base, "base64"));
  const out = [];
  const one = async (name, src, kind) => {
    if (process.env.CASE && !name.includes(process.env.CASE)) return;
    let r;
    try {
      await page.evaluate(`window.__case = ${src}`); // napis przez protokół przeglądarki — CSP strony nie pozwala na eval
      r = await page.evaluate(async ([b64, name, kind]) => {
        const old = Uint8Array.from(atob(b64), (c) => c.charCodeAt(0));
        let now = old, was = old;
        if (kind === "review") ({ old: was, now } = await window.__pair(old, window.__case));
        else if (kind === "op") {
          for (const e of await window.__case((s) => __at(old, s))) { const x = await buildPatchedDocx(now, [e]); if (!x.changeCount) throw new Error(`operacja nic nie zrobiła: ${JSON.stringify(e)}`); now = x.bytes; }
        } else {
          const zip = await JSZip.loadAsync(old);
          const part = name.includes("nagłówka strony") ? "word/header1.xml" : name.includes("treść przypisu") ? "word/footnotes.xml" : "word/document.xml";
          let xml = await zip.file(part).async("string");
          if (part !== "word/document.xml") xml = xml.replace(/Treść wzorcowa/, "Treść poprawiona");
          else {
            const d = new DOMParser().parseFromString(xml, "application/xml");
            const W = W_NS;
            const h = { W, body: d.getElementsByTagNameNS(W, "body")[0], p: (s) => { const p = Array.from(d.getElementsByTagNameNS(W, "p")).find((x) => x.textContent.startsWith(s)); if (!p) throw new Error(`brak ${s}`); return p; }, t: (s) => { const t = Array.from(d.getElementsByTagNameNS(W, "t")).find((x) => x.textContent.startsWith(s)); if (!t) throw new Error(`brak t ${s}`); return t; }, drop: (n) => n.parentNode.removeChild(n) };
            h.bold = (s, a, b) => { const t = h.t(s), r = t.parentNode, txt = t.textContent; [[0, a], [a, b], [b, txt.length]].forEach(([x, y], i) => { if (x === y) return; const c = r.cloneNode(true); Array.from(c.childNodes).forEach((n) => { if (n.localName === "t") { n.textContent = txt.slice(x, y); n.setAttributeNS("http://www.w3.org/XML/1998/namespace", "xml:space", "preserve"); } }); if (i === 1) { let pr = Array.from(c.childNodes).find((n) => n.localName === "rPr"); if (!pr) { pr = d.createElementNS(W, "w:rPr"); c.insertBefore(pr, c.firstChild); } pr.appendChild(d.createElementNS(W, "w:b")); } r.parentNode.insertBefore(c, r); }); r.parentNode.removeChild(r); };
            window.__case(d, h);
            xml = new XMLSerializer().serializeToString(d);
          }
          zip.file(part, xml);
          now = await zip.generateAsync({ type: "uint8array" });
          if (part === "word/document.xml") now = (await buildPatchedDocx(now, [{ op: "coreMetadata", fields: { title: "x" } }], { forcePrune: true })).bytes; // porządki jak przy zapisie (osierocone przypisy)
        }
        const opts = { author: "Ola", date: "2026-12-22T10:00:00Z", trackOn: true, keepRevisions: true };
        const red = await dwbRedline(was, now, opts);
        const mode = kind === "review" ? ["reject", "accept"] : []; // „przed” bywa już z cudzymi poprawkami
        const [o, n, rej, acc] = [await __snap(was, mode[0]), await __snap(now, mode[1]), await __snap(red.bytes, "reject"), await __snap(red.bytes, "accept")];
        return { changed: JSON.stringify(o) !== JSON.stringify(n), reject: __diff(rej, o), accept: __diff(acc, n), warn: red.untracked || (red.coarse ? "całe bloki zamiast dokładnej różnicy" : null), b64: __b64(red.bytes), po: __b64(now), przed: kind === "review" ? __b64(was) : null, x: await __extra(was, now, red, opts) };
      }, [base, name, kind]);
    } catch (e) { check(`${name}`, false, e.message.split("\n")[0]); return; }
    check(`${name}: Odrzuć wszystkie = przed zmianą`, r.changed && !r.reject && !r.warn, JSON.stringify({ zmieniono: r.changed, ...r.reject, warn: r.warn }));
    check(`${name}: Akceptuj wszystkie = to, co widać`, !r.accept, JSON.stringify(r.accept));
    const { x } = r;
    check(`${name}: każda poprawka ma własny numer`, !x.dup, x.dup);
    check(`${name}: zmiana jest policzona`, x.n > 0, String(x.n));
    check(`${name}: autor poprawek znany`, !/(^|,)(\?|)(,|$)/.test(x.authors), x.authors);
    check(`${name}: Odrzuć i Akceptuj tylko moje`, !x.mineRej && !x.mineAcc && !x.left, JSON.stringify({ odrzuć: x.mineRej, akceptuj: x.mineAcc, zostało: x.left }));
    check(`${name}: tryb awaryjny`, !x.coarse, x.coarse);
    const f = path.join(OUT, `${name.replace(/[^\p{L}\d]+/gu, "-")}.docx`);
    fs.writeFileSync(f, Buffer.from(r.b64, "base64"));
    if (process.env.OUT && r.przed) fs.writeFileSync(f.replace(/docx$/, "przed.docx"), Buffer.from(r.przed, "base64"));
    if (process.env.OUT) fs.writeFileSync(f.replace(/docx$/, "po.docx"), Buffer.from(r.po, "base64")); // dla tools/word-oracle/probe-track-safe.js
    out.push([name, f]);
  };
  for (const [name, fn] of Object.entries(CASES)) await one(name, fn, "op");
  for (const [name, fn] of Object.entries(XML_CASES)) await one(name, fn, "xml");
  for (const [name, c] of Object.entries(review.CASES)) await one(name, `({ ${Object.entries(c).map(([k, v]) => `${k}: ${v}`).join(", ")} })`, "review");
  if (ooxml.available()) {
    const all = ooxml.validate([basePath, ...out.map((x) => x[1])]);
    const by = new Map(all.map((r) => [path.resolve(r.file), r]));
    check("plik wzorcowy zgodny ze schematem", !by.get(path.resolve(basePath)).errors.length, JSON.stringify(by.get(path.resolve(basePath)).errors.slice(0, 3)));
    out.forEach(([name, f]) => { const bad = ooxml.newErrors(by.get(path.resolve(basePath)), by.get(path.resolve(f))); check(`${name}: plik zgodny ze schematem Worda`, !bad.length, bad.slice(0, 3).map((e) => `${e.path} — ${e.description}`).join(" | ")); });
  } else console.log("(brak .NET — walidacja schematu pominięta)");
  check("silnik: brak błędów strony", !errors.length, errors.slice(0, 3).join(" | "));
  await page.context().close();
}

(async () => {
  const browser = await pw[ENGINE].launch({ headless: true });
  if (PART !== "app") await engine(browser);
  if (PART !== "engine") await require("./fixtures/suggest-app-cases").run(browser, { check, installSnapshot, DOCX, OUT, ENGINE });
  await browser.close();
  const bad = results.filter((r) => !r.ok);
  results.forEach((r) => { if (!r.ok || process.env.VERBOSE) console.log(`${r.ok ? "OK  " : "BŁĄD"} ${r.name}${r.ok ? "" : `\n      ${String(r.detail || "").slice(0, 700)}`}`); });
  console.log(`[${ENGINE}] ${results.length - bad.length}/${results.length} ${bad.length ? "FAIL" : "OK"} (pliki: ${OUT})`);
  process.exit(bad.length ? 1 : 0);
})().catch((e) => { console.error(e); process.exit(1); });
