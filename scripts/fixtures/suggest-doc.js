// Syntetyczny plik do testów Sugerowania: tabela ze scaleniem i tabelą zagnieżdżoną, obraz, link,
// przypisy, komentarz, pole, kontrolki, lista, twardy podział strony, dwie sekcje, nagłówek strony.
const JSZip = require("jszip");

const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const NS = `xmlns:w="${W}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="w14"`;
const HEAD = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n`;
const PNG = Buffer.from("iVBORw0KGgoAAAANSUhEUgAAAAIAAAACCAIAAAD91JpzAAAAFUlEQVR4nGM4YQMEJxhsFtjcOWEDACQmBXl+FPIKAAAAAElFTkSuQmCC", "base64");

const t = (s) => `<w:t xml:space="preserve">${s}</w:t>`;
const r = (s, pr = "") => `<w:r>${pr ? `<w:rPr>${pr}</w:rPr>` : ""}${t(s)}</w:r>`;
const p = (inner, pPr = "") => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ""}${inner}</w:p>`;
const li = (s) => p(r(s), `<w:pStyle w:val="ListParagraph"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>`);
const note = (id) => `<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteReference w:id="${id}"/></w:r>`;
const tc = (inner, w, extra = "") => `<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="dxa"/>${extra}</w:tcPr>${inner}</w:tc>`;
const tr = (...c) => `<w:tr>${c.join("")}</w:tr>`;
const tbl = (cols, rows) => `<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="${cols.reduce((x, y) => x + y)}" w:type="dxa"/><w:tblLook w:val="04A0"/></w:tblPr><w:tblGrid>${cols.map((c) => `<w:gridCol w:w="${c}"/>`).join("")}</w:tblGrid>${rows}</w:tbl>`;
const drawing = `<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="1800000" cy="1800000"/><wp:docPr id="7" name="Obraz 7" descr="kwadrat"/><wp:cNvGraphicFramePr/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="7" name="kwadrat.png"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rId10"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1800000" cy="1800000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
const field = (instr, res) => `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ${instr} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>${r(res)}<w:r><w:fldChar w:fldCharType="end"/></w:r>`;
const page = `<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1417" w:right="1417" w:bottom="1417" w:left="1417" w:header="708" w:footer="708" w:gutter="0"/><w:cols w:space="708"/>`;

const body = [
  p(`<w:bookmarkStart w:id="1" w:name="poczatek"/>${r("Umowa najmu lokalu")}<w:bookmarkEnd w:id="1"/>`, `<w:pStyle w:val="Heading1"/>`),
  p(r("Czynsz") + r(" wynosi 2000 zł miesięcznie, płatny do 10 dnia.", `<w:lang w:val="pl-PL"/>`), `<w:spacing w:after="120"/>`),
  p(r("Kaucja wynosi 4000 zł.")),
  p(r("Umowa z przypisem") + note(2) + r(" jest ") + r("ważne", "<w:b/>") + r(".")),
  p(r("Zdjęcie: ") + drawing),
  p(r("Strona: ") + `<w:hyperlink r:id="rId11" w:history="1">${r("przykład adresu", `<w:rStyle w:val="Hyperlink"/>`)}</w:hyperlink>`),
  p(`<w:commentRangeStart w:id="0"/>${r("Uwaga do")}<w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r>${r(" sprawdzenia.")}`),
  p(r("Data: ") + field("DATE", "22.12.2026") + r(" r.")),
  p(r("Pole wyboru ") + `<w:sdt><w:sdtPr><w:id w:val="4401"/><w14:checkbox><w14:checked w14:val="0"/><w14:checkedState w14:val="2612" w14:font="MS Gothic"/><w14:uncheckedState w14:val="2610" w14:font="MS Gothic"/></w14:checkbox></w:sdtPr><w:sdtContent>${r("☐")}</w:sdtContent></w:sdt>` + r(" zgoda")),
  li("Punkt pierwszy"), li("Punkt drugi"),
  p(r("Przed podziałem") + `<w:r><w:br w:type="page"/></w:r>` + r("po podziale strony.")),
  `<w:sdt><w:sdtPr><w:alias w:val="Blok"/><w:id w:val="4402"/></w:sdtPr><w:sdtContent>${p(r("W kontrolce blokowej."))}</w:sdtContent></w:sdt>`,
  p(r("Koniec części pierwszej."), `<w:sectPr><w:headerReference w:type="default" r:id="rId12"/>${page}</w:sectPr>`),
  tbl([3000, 3000],
    tr(tc(p(r("A1")), 3000), tc(p(r("B1")), 3000))
    + tr(tc(p(r("A2")), 3000), tc(p(r("B2")), 3000))
    + tr(tc(p(r("M1")), 3000, `<w:vMerge w:val="restart"/>`), tc(p(r("B3")) + p(r("B3 drugi"), `<w:jc w:val="center"/>`), 3000))
    + tr(tc(p(""), 3000, "<w:vMerge/>"), tc(tbl([1400, 1400], tr(tc(p(r("Wewnątrz")), 1400), tc(p(r("obok")), 1400))) + p(""), 3000))),
  p(r("Ostatni akapit") + note(3) + r(" umowy.")),
  `<w:sectPr>${page}</w:sectPr>`,
].join("");

const style = (type, id, name, inner = "", def = "") => `<w:style w:type="${type}"${def} w:styleId="${id}"><w:name w:val="${name}"/>${inner}</w:style>`;
const styles = `${HEAD}<w:styles ${NS}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri"/><w:sz w:val="22"/><w:lang w:val="pl-PL"/></w:rPr></w:rPrDefault><w:pPrDefault/></w:docDefaults>${[
  style("paragraph", "Normal", "Normal", "<w:qFormat/>", ` w:default="1"`),
  style("character", "DefaultParagraphFont", "Default Paragraph Font", "", ` w:default="1"`),
  style("table", "TableNormal", "Normal Table", `<w:tblPr><w:tblInd w:w="0" w:type="dxa"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr>`, ` w:default="1"`),
  style("paragraph", "Heading1", "heading 1", `<w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/><w:sz w:val="32"/></w:rPr>`),
  style("paragraph", "ListParagraph", "List Paragraph", `<w:basedOn w:val="Normal"/><w:pPr><w:ind w:left="720"/></w:pPr>`),
  style("paragraph", "FootnoteText", "footnote text", `<w:basedOn w:val="Normal"/><w:rPr><w:sz w:val="20"/></w:rPr>`),
  style("character", "FootnoteReference", "footnote reference", `<w:basedOn w:val="DefaultParagraphFont"/><w:rPr><w:vertAlign w:val="superscript"/></w:rPr>`),
  style("character", "Hyperlink", "Hyperlink", `<w:basedOn w:val="DefaultParagraphFont"/><w:rPr><w:color w:val="0563C1"/><w:u w:val="single"/></w:rPr>`),
  style("table", "TableGrid", "Table Grid", `<w:basedOn w:val="TableNormal"/><w:tblPr><w:tblBorders>${["top", "left", "bottom", "right", "insideH", "insideV"].map((s) => `<w:${s} w:val="single" w:sz="4" w:space="0" w:color="auto"/>`).join("")}</w:tblBorders></w:tblPr>`),
].join("")}</w:styles>`;
const fn = (id, s) => `<w:footnote w:id="${id}">${p(`<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteRef/></w:r>${r(` ${s}`)}`, `<w:pStyle w:val="FootnoteText"/>`)}</w:footnote>`;

async function buildSuggestDoc() {
  const zip = new JSZip();
  const ct = (n, k) => `<Override PartName="/word/${n}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${k}+xml"/>`;
  zip.file("[Content_Types].xml", `${HEAD}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/>${ct("document", "document.main")}${ct("styles", "styles")}${ct("settings", "settings")}${ct("numbering", "numbering")}${ct("footnotes", "footnotes")}${ct("comments", "comments")}${ct("header1", "header")}</Types>`);
  zip.file("_rels/.rels", `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`);
  const rel = (id, type, target, ext = "") => `<Relationship Id="${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/${type}" Target="${target}"${ext}/>`;
  zip.file("word/_rels/document.xml.rels", `${HEAD}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rel("rId1", "styles", "styles.xml")}${rel("rId2", "settings", "settings.xml")}${rel("rId3", "numbering", "numbering.xml")}${rel("rId4", "footnotes", "footnotes.xml")}${rel("rId5", "comments", "comments.xml")}${rel("rId10", "image", "media/image1.png")}${rel("rId11", "hyperlink", "https://example.com/umowa", ` TargetMode="External"`)}${rel("rId12", "header", "header1.xml")}</Relationships>`);
  zip.file("word/document.xml", `${HEAD}<w:document ${NS}><w:body>${body}</w:body></w:document>`);
  zip.file("word/styles.xml", styles);
  zip.file("word/settings.xml", `${HEAD}<w:settings ${NS}><w:defaultTabStop w:val="708"/><w:footnotePr><w:footnote w:id="-1"/><w:footnote w:id="0"/></w:footnotePr><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>`);
  zip.file("word/numbering.xml", `${HEAD}<w:numbering ${NS}><w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="hybridMultilevel"/>${[0, 1, 2].map((i) => `<w:lvl w:ilvl="${i}"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%${i + 1}."/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="${720 * (i + 1)}" w:hanging="360"/></w:pPr></w:lvl>`).join("")}</w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>`);
  zip.file("word/footnotes.xml", `${HEAD}<w:footnotes ${NS}><w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote><w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>${fn(2, "Treść wzorcowa przypisu pierwszego.")}${fn(3, "Drugi przypis na końcu.")}</w:footnotes>`);
  zip.file("word/comments.xml", `${HEAD}<w:comments ${NS}><w:comment w:id="0" w:author="Anna Nowak" w:date="2026-12-01T10:00:00Z" w:initials="AN">${p(r("Komentarz Anny"))}</w:comment></w:comments>`);
  zip.file("word/header1.xml", `${HEAD}<w:hdr ${NS}>${p(r("Treść wzorcowa nagłówka strony"))}</w:hdr>`);
  zip.file("word/media/image1.png", PNG);
  return zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" });
}
module.exports = { buildSuggestDoc };
