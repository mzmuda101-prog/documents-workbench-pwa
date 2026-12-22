// Przypadki z recenzji PR #34: plik „przed” ma już cudze poprawki, tabelę zagnieżdżoną albo linki i obrazy
// w nagłówku, stopce, przypisie i komentarzu. Funkcje działają w stronie (suggest-safe-playwright.js):
//   before(z) — zmienia plik wzorcowy w plik „przed”; change(z) — robi zmianę; ops(at) — zamiast change: operacje aplikacji.
// z: await z.doc(część) → dokument XML, z.h(dokument) → pomocnicy, z.put / z.drop — pliki paczki.
const ins = (id, s) => `<w:ins w:id="${id}" w:author="Anna" w:date="2026-12-01T08:00:00Z"><w:r><w:t xml:space="preserve">${s}</w:t></w:r></w:ins>`;

const foreignIns = { // „ raz dwa trzy” Anny za „Kaucja wynosi 4000 zł.”
  before: `async (z) => { const h = z.h(await z.doc("word/document.xml")); h.add(h.p("Kaucja"), \`${ins(50, " raz dwa trzy")}\`); }`,
};
const foreignCell = { // wiersz A2 | B2: cudza wstawka, cudze usunięcie i cudza zmiana wyglądu komórki
  before: `async (z) => { const h = z.h(await z.doc("word/document.xml"));
    h.add(h.p("A2"), \`${ins(55, " od Anny")}<w:del w:id="56" w:author="Anna" w:date="2026-12-01T08:00:00Z"><w:r><w:delText xml:space="preserve"> stare</w:delText></w:r></w:del>\`);
    h.add(h.up(h.p("A2"), "tc").firstChild, '<w:shd w:val="clear" w:color="auto" w:fill="FFFF00"/><w:tcPrChange w:id="57" w:author="Anna" w:date="2026-12-01T08:00:00Z"><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr></w:tcPrChange>'); }`,
};
const foreignLast = { // ostatni akapit wyśrodkowała Anna
  before: `async (z) => { const h = z.h(await z.doc("word/document.xml")), p = h.p("Ostatni akapit");
    p.insertBefore(h.make('<w:pPr><w:jc w:val="center"/><w:rPr><w:b/><w:rPrChange w:id="61" w:author="Anna" w:date="2026-12-01T08:00:00Z"><w:rPr/></w:rPrChange></w:rPr><w:pPrChange w:id="60" w:author="Anna" w:date="2026-12-01T08:00:00Z"><w:pPr/></w:pPrChange></w:pPr>')[0], p.firstChild); }`,
};
const append = (own) => `async (z) => { const d = await z.doc("word/document.xml"), h = z.h(d), p = h.p("Ostatni akapit"), c = d.createElementNS(h.W, "w:p");
    ${own ? "c.appendChild(p.firstChild.cloneNode(true));" : ""} h.add(c, '<w:r><w:t>Dopisane na końcu.</w:t></w:r>'); p.parentNode.insertBefore(c, p.nextSibling);`;

// Link i obraz w części z własnymi relacjami. rId11 w treści prowadzi gdzie indziej — nie wolno ich pomylić.
const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const linked = (part, find) => ({
  before: `async (z) => { const h = z.h(await z.doc("${part}"));
    h.add(h.p("${find}"), '<w:hyperlink r:id="rId11"><w:r><w:t xml:space="preserve"> odnośnik części</w:t></w:r></w:hyperlink>');
    h.add(h.p("${find}"), new XMLSerializer().serializeToString((z.h(await z.doc("word/document.xml"))).p("Zdjęcie").getElementsByTagNameNS(h.W, "drawing")[0].parentNode).replace(/r:embed="[^"]*"/, 'r:embed="rId12"').replace(/id="7"/g, 'id="8"'));
    await z.put("word/media/logo.png", z.png);
    await z.put("${part}".replace("word/", "word/_rels/") + ".rels", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId11" Type="${REL}/hyperlink" Target="https://example.com/czesc" TargetMode="External"/><Relationship Id="rId12" Type="${REL}/image" Target="media/logo.png"/></Relationships>'); }`,
});
const unlink = (part, find, { rels = "drop", whole = false } = {}) => `async (z) => { const h = z.h(await z.doc("${part}"));
    ${whole ? "" : `for (const t of ["hyperlink", "drawing"]) { const e = h.p("${find}").getElementsByTagNameNS(h.W, t)[0]; h.drop(t === "drawing" ? e.parentNode : e); }`}
    const rels = "${part}".replace("word/", "word/_rels/") + ".rels";
    ${rels === "drop" ? "z.drop(rels);" : `await z.put(rels, '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId11" Type="${REL}/hyperlink" Target="https://example.com/cudzy" TargetMode="External"/></Relationships>');`}
    z.drop("word/media/logo.png"); }`;

exports.CASES = {
  "r1 dopisek w cudzej wstawce": { ...foreignIns, change: `async (z) => { z.h(await z.doc("word/document.xml")).t(" raz dwa").textContent = " raz NOWE dwa trzy"; }` },
  "r1 skreślenie w środku cudzej wstawki": { ...foreignIns, change: `async (z) => { z.h(await z.doc("word/document.xml")).t(" raz dwa").textContent = " raz trzy"; }` },
  "r1 scalenie w wierszu z cudzymi poprawkami": { ...foreignCell, ops: `async (at) => [{ op: "table", action: "merge", dir: "right", index: await at("A2") }]` },
  "r1 nowa kolumna przy cudzych poprawkach": { ...foreignCell, ops: `async (at) => [{ op: "table", action: "colRight", index: await at("B2") }]` },
  "r1 usunięta kolumna przy cudzych poprawkach": { ...foreignCell, ops: `async (at) => [{ op: "table", action: "delCol", index: await at("B2") }]` },
  "r2 nowy akapit za cudzą zmianą wyglądu": { ...foreignLast, change: `${append(false)} }` },
  "r2 Enter za cudzą zmianą wyglądu": { ...foreignLast, change: `${append(true)} }` },
  "r2 nowy akapit i zmienione słowo": { ...foreignLast, change: `${append(false)} h.t("Ostatni akapit").textContent = "Końcowy akapit"; }` },
  "r3 usunięty wiersz z tabelą zagnieżdżoną": { change: `async (z) => { const h = z.h(await z.doc("word/document.xml")); h.drop(h.up(h.up(h.up(h.p("Wewnątrz"), "tr"), "tc"), "tr")); }` },
  "r3 wstawiony wiersz z tabelą zagnieżdżoną": { change: `async (z) => { const h = z.h(await z.doc("word/document.xml")), tr = h.up(h.up(h.p("Wewnątrz"), "tr").parentNode, "tr"), c = tr.cloneNode(true); c.getElementsByTagNameNS(h.W, "vMerge")[0].remove(); h.set(c, "Wewnątrz", "Nowe w środku"); tr.parentNode.appendChild(c); }` },
  "r3 usunięta kolumna z tabelą zagnieżdżoną": { ops: `async (at) => [{ op: "table", action: "delCol", index: await at("B2") }]` },
  "r5 szerokość kolumn": { change: `async (z) => { const h = z.h(await z.doc("word/document.xml")), tbl = h.up(h.p("A2"), "tbl"); Array.from(tbl.getElementsByTagNameNS(h.W, "gridCol")).slice(0, 2).forEach((g, i) => g.setAttributeNS(h.W, "w:w", String([2000, 4000][i]))); for (const s of ["A1", "A2", "M1"]) h.up(h.p(s), "tc").getElementsByTagNameNS(h.W, "tcW")[0].setAttributeNS(h.W, "w:w", "2000"); for (const s of ["B1", "B2", "B3"]) h.up(h.p(s), "tc").getElementsByTagNameNS(h.W, "tcW")[0].setAttributeNS(h.W, "w:w", "4000"); }` },
  "r5 sama siatka kolumn": { change: `async (z) => { const h = z.h(await z.doc("word/document.xml")); h.up(h.p("A2"), "tbl").getElementsByTagNameNS(h.W, "gridCol")[0].setAttributeNS(h.W, "w:w", "2500"); }` },
  "r5 orientacja ostatniej sekcji": { change: `async (z) => { const h = z.h(await z.doc("word/document.xml")), s = h.body.lastChild.getElementsByTagNameNS(h.W, "pgSz")[0]; s.setAttributeNS(h.W, "w:w", "16838"); s.setAttributeNS(h.W, "w:h", "11906"); s.setAttributeNS(h.W, "w:orient", "landscape"); }` },
  "r6 link i obraz w nagłówku": { ...linked("word/header1.xml", "Treść wzorcowa"), change: unlink("word/header1.xml", "Treść wzorcowa") },
  "r6 link w nagłówku, numer zajęty": { ...linked("word/header1.xml", "Treść wzorcowa"), change: unlink("word/header1.xml", "Treść wzorcowa", { rels: "taken" }) },
  "r6 link i obraz w przypisie": { ...linked("word/footnotes.xml", " Treść wzorcowa"), change: unlink("word/footnotes.xml", " Treść wzorcowa") },
  "r6 usunięty cały przypis z linkiem": { ...linked("word/footnotes.xml", " Treść wzorcowa"), change: `async (z) => { const h = z.h(await z.doc("word/document.xml")), f = z.h(await z.doc("word/footnotes.xml")); h.drop(h.p("Umowa z przypisem")); f.drop(f.up(f.p(" Treść wzorcowa"), "footnote")); await (${unlink("word/footnotes.xml", "", { rels: "taken", whole: true })})(z); }` },
  "r6 usunięty komentarz z linkiem": { ...linked("word/comments.xml", "Komentarz Anny"), change: `async (z) => { const h = z.h(await z.doc("word/document.xml")), c = z.h(await z.doc("word/comments.xml")); h.drop(h.p("Uwaga do")); c.drop(c.up(c.p("Komentarz Anny"), "comment")); await (${unlink("word/comments.xml", "", { whole: true })})(z); }` },
};
// Ten sam obraz usunięty w treści i w nagłówku: jedna kopia pliku dla obu miejsc
exports.CASES["r6 ten sam obraz w treści i nagłówku"] = {
  before: `async (z) => { await (${linked("word/header1.xml", "Treść wzorcowa").before})(z); await z.put("word/_rels/header1.xml.rels", (await z.text("word/_rels/header1.xml.rels")).replace("media/logo.png", "media/image1.png")); z.drop("word/media/logo.png"); }`,
  change: `async (z) => { await (${unlink("word/header1.xml", "Treść wzorcowa")})(z); const h = z.h(await z.doc("word/document.xml")); h.drop(h.p("Zdjęcie")); await z.put("word/_rels/document.xml.rels", (await z.text("word/_rels/document.xml.rels")).replace(/<Relationship Id="rId10"[^>]*>/, "")); await z.put("word/media/image1.png", z.png); }`,
};

// Działa w stronie: buduje „przed” i „po” z opisu przypadku. png — inny obraz niż w pliku wzorcowym.
exports.installCases = function installCases() {
  const png = Uint8Array.from(atob("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADElEQVR4nGP4z8AAAAMBAQDJ/pLvAAAAAElFTkSuQmCC"), (c) => c.charCodeAt(0));
  const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main", R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  const edit = async (bytes, fn) => {
    const zip = await JSZip.loadAsync(bytes), docs = new Map();
    const z = {
      png,
      doc: async (n) => { if (!docs.has(n)) docs.set(n, new DOMParser().parseFromString(await zip.file(n).async("string"), "application/xml")); return docs.get(n); },
      text: (n) => zip.file(n).async("string"),
      put: async (n, data) => { zip.file(n, data); },
      drop: (n) => zip.remove(n),
      h: (d) => {
        const find = (tag, s) => { const e = Array.from(d.getElementsByTagNameNS(W, tag)).find((x) => x.textContent.startsWith(s)); if (!e) throw new Error(`brak ${tag} „${s}”`); return e; };
        const make = (xml) => Array.from(d.importNode(new DOMParser().parseFromString(`<x xmlns:w="${W}" xmlns:r="${R}">${xml}</x>`, "application/xml").documentElement, true).childNodes);
        return { W, body: d.getElementsByTagNameNS(W, "body")[0], p: (s) => find("p", s), t: (s) => find("t", s), make, add: (box, xml) => make(xml).forEach((n) => box.appendChild(n)), drop: (n) => n.parentNode.removeChild(n), up: (n, tag) => { let e = n.parentNode; while (e && e.localName !== tag) e = e.parentNode; return e; }, set: (box, s, to) => { Array.from(box.getElementsByTagNameNS(W, "t")).find((x) => x.textContent === s).textContent = to; } };
      },
    };
    await fn(z);
    docs.forEach((d, n) => zip.file(n, new XMLSerializer().serializeToString(d)));
    return zip.generateAsync({ type: "uint8array" });
  };
  window.__pair = async (base, spec) => {
    const old = spec.before ? await edit(base, spec.before) : base;
    let now = old;
    if (spec.change) now = await edit(old, spec.change);
    else for (const e of await spec.ops((s) => __at(old, s))) { const x = await buildPatchedDocx(now, [e]); if (!x.changeCount) throw new Error(`operacja nic nie zrobiła: ${JSON.stringify(e)}`); now = x.bytes; }
    return { old, now };
  };
};
