// @ts-check
// PDF → DOCX, krok 3: struktura stron (pdf-layout.js) → plik .docx (OOXML, JSZip).
// Zasady: każda strona PDF zaczyna nową stronę w Wordzie, odstępy pionowe liczone tak, by
// wiersze wypadały tam, gdzie w PDF; tabele z siatką i cieniowaniem; kolumny/karty jako tabela
// bez krawędzi; obrazy w tekście albo zakotwiczone na stronie (nad/pod tekstem).
(function (root) {
  "use strict";
  const NS = (root.DWPdf = root.DWPdf || {});

  const TW = (pt) => Math.round(pt * 20); // twipy
  const EMU = (pt) => Math.round(pt * 12700);
  const esc = escXml;
  const clean = sanitizeXmlText;

  // Model wiersza Worda przy interlinii „dokładnie”: wysokość L, linia bazowa ~ BASE·L od góry.
  // (Skalibrowane na Wordzie: tekst siedzi tak, że zejście mieści się na dole wiersza.)
  const BASE = 0.8;
  // + luźne znaki łączące (akcent nie złączył się z literą) i litery łudząco podobne do polskich
  //   (ȩ zamiast ę, ş/ţ, ǫ) — typowy ślad źle odczytanego kodowania
  const SUSPECT = /[\ufffd\ue000-\uf8ff\u0300-\u036fȩȨǫǪşŞţŢ]|(?<=\p{L})\?(?=\p{L})|(?<=\p{L})[¨ª´˙¸˛˘ˇ`]|[¨ª´˙¸˛˘ˇ`](?=\p{L})/u;
  const MIN_LINE = 1.0; // pt — minimalna wysokość wiersza dla bardzo małych tekstów

  function lineHeightFor(block) {
    if (block.lineOverride) return block.lineOverride; // ciasny stos wierszy (blocksXml)
    if (block.lineGap && block.nLines > 1) return Math.max(MIN_LINE, block.lineGap);
    return Math.max(MIN_LINE, block.size * 1.17);
  }

  // Górna krawędź „pudełka” akapitu w modelu Worda (żeby pierwsza linia bazowa trafiła w PDF).
  function paraBoxTop(block) {
    const L = lineHeightFor(block);
    const textTop = block.firstBaseline - BASE * L;
    if (block.hasMath && Number.isFinite(block.top)) return Math.min(textTop, block.top);
    return textTop;
  }
  function paraBoxBottom(block) {
    const L = lineHeightFor(block);
    const textBot = block.firstBaseline - BASE * L + L * block.nLines;
    if (block.hasMath && Number.isFinite(block.bottom)) return Math.max(textBot, block.bottom + 0.5);
    return textBot;
  }

  // Ciasna ramka akapitu z równaniem Worda: wycinek wzoru + litery tekstu w wierszu; null = zwykły akapit
  function ommlBox(b) {
    if (b.type !== "para" || !b.hasMath || b.nLines !== 1 || !b.tokens.some((t) => t.type === "math" && t.region?.omml)) return null;
    let top = Infinity, bottom = -Infinity;
    for (const t of b.tokens) {
      if (t.type === "math" && t.region) { top = Math.min(top, t.region.top); bottom = Math.max(bottom, t.region.bottom); }
      else if (t.type === "text" && t.text.trim()) { top = Math.min(top, b.firstBaseline - 0.8 * (t.size || 11)); bottom = Math.max(bottom, b.firstBaseline + 0.25 * (t.size || 11)); }
    }
    return Number.isFinite(top) ? { top, bottom } : null;
  }

  function blockTop(b) {
    if (b.type === "para") return paraBoxTop(b);
    if (b.type === "table") return b.y0;
    if (b.type === "columns") return Math.min(...b.cells.map((c) => (c.blocks.length ? blockTop(c.blocks[0]) : c.top)));
    if (b.type === "image") return b.top;
    if (b.type === "rule") return b.y - 1;
    return b.top || 0;
  }
  // Komórka układu kolumn kończąca się tabelą (ramka z PDF): Word wymaga po tabeli akapitu
  // (MIN_LINE), a dolne obramowanie wystaje o połowę — blok jest o tyle wyższy niż w PDF.
  // Odstęp pod nim trzeba o to zmniejszyć (DC-85: tabela pod paskiem nagłówków ~2 pt za nisko).
  function tailExtra(b) {
    if (b.type !== "columns") return 0;
    return Math.max(0, ...b.cells.map((c) => (c.blocks[c.blocks.length - 1]?.type === "table" ? MIN_LINE + 0.4 : 0)));
  }
  function blockBottom(b) {
    if (b.type === "para") return paraBoxBottom(b);
    if (b.type === "table") return b.y1;
    if (b.type === "columns") return Math.max(...b.cells.map((c) => (c.blocks.length ? blockBottom(c.blocks[c.blocks.length - 1]) : c.top)));
    if (b.type === "image") return b.bottom;
    if (b.type === "rule") return b.y + 1;
    return b.bottom || 0;
  }

  class DocxWriter {
    constructor(opts = {}) {
      this.media = []; // { name, bytes, ext }
      this.rels = []; // { id, type, target, external }
      this.relSeq = 10;
      this.docPrId = 1;
      this.headingSizes = opts.headingSizes || [];
      this.bodyFont = opts.bodyFont || "Calibri";
      this.bodySize = opts.bodySize || 11;
      this.lang = opts.lang || "pl-PL";
      this.listDefs = opts.listDefs || [];
      this.bookmarkId = 0;
      this.suspect = 0;
    }

    addRel(type, target, external) {
      const id = "rId" + this.relSeq++;
      this.rels.push({ id, type, target, external: !!external });
      return id;
    }

    addImage(img) {
      const name = `image${this.media.length + 1}.${img.ext}`;
      this.media.push({ name, bytes: img.bytes, ext: img.ext });
      return this.addRel("http://schemas.openxmlformats.org/officeDocument/2006/relationships/image", "media/" + name);
    }

    // ---------------- runy
    runProps(t) {
      const p = [];
      if (t.font) p.push(`<w:rFonts w:ascii="${esc(t.font)}" w:hAnsi="${esc(t.font)}" w:cs="${esc(t.font)}" w:eastAsia="${esc(t.font)}"/>`);
      if (t.bold) p.push("<w:b/><w:bCs/>");
      if (t.italic) p.push("<w:i/><w:iCs/>");
      if (t.strike) p.push("<w:strike/>");
      if (t.color) p.push(`<w:color w:val="${t.color.toUpperCase()}"/>`);
      if (t.spacing && Math.abs(t.spacing) <= 400) p.push(`<w:spacing w:val="${t.spacing}"/>`); // kolejność w rPr: color → spacing → w
      if (t.hScale && t.hScale >= 1 && t.hScale <= 600) p.push(`<w:w w:val="${t.hScale}"/>`);
      if (t.size) {
        const hp = Math.max(2, Math.round(t.size * 2));
        p.push(`<w:sz w:val="${hp}"/><w:szCs w:val="${hp}"/>`);
      }
      if (t.hl) {
        // styl znaku „Do sprawdzenia (OCR)” (pierwszy w rPr wg schematu) odróżnia te zaznaczenia od
        // własnych wyróżnień — „Usuń żółte zaznaczenia OCR” zdejmuje tylko je (docx-patch clearOcrMarks)
        p.unshift('<w:rStyle w:val="DWBOcrCheck"/>');
        p.push('<w:highlight w:val="yellow"/>');
      }
      if (t.underline) p.push('<w:u w:val="single"/>');
      if (t.shade) p.push(`<w:shd w:val="clear" w:color="auto" w:fill="${t.shade.toUpperCase()}"/>`); // kolejność w rPr: u → shd → vertAlign
      if (t.vert) p.push(`<w:vertAlign w:val="${t.vert}"/>`);
      return p.length ? `<w:rPr>${p.join("")}</w:rPr>` : "";
    }

    runsXml(tokens, ctx) {
      let out = "";
      let i = 0;
      while (i < tokens.length) {
        const t = tokens[i];
        if (t.type === "math") {
          const img = ctx?.images?.get(t.mathKey);
          if (t.region?.omml) {
            out += t.region.omml; // edytowalne równanie Worda (pdf-layout buildOmml)
          } else if (img) {
            const posHalfPt = -Math.round((t.baselineOffset || 0) * 2);
            out += this.drawingInline(img, t.w, t.h, {
              alt: t.alt || "",
              name: `Wzor ${this.docPrId}`,
              positionHalfPt: posHalfPt || 0,
            });
          } else if (t.alt) {
            out += this.textRun({ type: "text", text: t.alt, size: t.size || this.bodySize });
          }
          i++;
          continue;
        }
        if (t.type === "tab") {
          // tabulator dziedziczy styl poprzedniego tekstu (wysokość wiersza)
          const prev = tokens.slice(0, i).reverse().find((x) => x.type === "text") || tokens.slice(i).find((x) => x.type === "text") || {};
          out += `<w:r>${this.runProps({ ...prev, underline: false, strike: false })}<w:tab/></w:r>`;
          i++;
          continue;
        }
        // pole formularza z PDF → kontrolka tekstowa Worda (w:sdt): ciąg tokenów tego samego pola
        if (t.type === "text" && t.field) {
          let inner = "";
          const f = t.field;
          while (i < tokens.length && tokens[i].type === "text" && tokens[i].field === f) {
            inner += this.textRun(tokens[i]);
            i++;
          }
          // tytuł z napisu przed polem („Miejscowość: ……” → „Miejscowość”), gdy nazwa z PDF techniczna
          const before = tokens.slice(0, i).reverse().find((x) => x.type === "text" && x.field !== f && /[\p{L}\d]/u.test(x.text)); // same kropki pomijamy
          const label = before && !before.field ? before.text.replace(/[\s.…_:\-–]+$/, "").replace(/^.*[.…_]{2,}\s*/, "").trim().slice(-40) : "";
          // pole wielowierszowe (lista klatek): bez napisu przed — nazwą pierwsza linijka pola („KLATKI:”)
          if (!this.fieldLabels) this.fieldLabels = new Map();
          if (!this.fieldLabels.has(f)) this.fieldLabels.set(f, label || (f.multi ? t.text.replace(/[\s:.…]+$/, "").trim().slice(0, 40) : ""));
          out += this.fieldSdt(f, t, inner, label || this.fieldLabels.get(f));
          continue;
        }
        if (t.link) {
          const id = this.addRel("http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink", t.link, true);
          let inner = "";
          while (i < tokens.length && tokens[i].type === "text" && tokens[i].link === t.link) {
            inner += this.textRun(tokens[i]);
            i++;
          }
          out += `<w:hyperlink r:id="${id}" w:history="1">${inner}</w:hyperlink>`;
          continue;
        }
        out += this.textRun(t);
        i++;
      }
      return out;
    }

    // Kontrolka „zwykły tekst” Worda. Nazwa pola z PDF jako tytuł (alias) i znacznik (tag), o ile to
    // nie techniczne „Text12”; wtedy etykietę daje tekst przed polem („Miejscowość:”, docx-forms.js).
    // Puste pole = pusta kontrolka (bez tekstu zastępczego — wydruk zostaje jak w PDF: same kropki).
    fieldSdt(f, t, inner, label = "") {
      this.sdtSeq = (this.sdtSeq || 0) + 1; // w:id jedyne w dokumencie (pole wielowierszowe = kontrolka na wiersz)
      const name = String(f.name || "").replace(/\s+/g, " ").trim();
      const human = name && !/^(text|tekst|field|pole|fill|textfield|untitled)[\s._-]*\d*$/i.test(name) && !/^[a-z]{1,8}[\s._-]?\d+$/i.test(name) && !/^\d+$/.test(name); // „Text12”, „Tex11”
      const title = esc((human ? name : label).slice(0, 64));
      const rPr = this.runProps({ ...t, hl: false });
      return `<w:sdt><w:sdtPr>${rPr}${title ? `<w:alias w:val="${title}"/><w:tag w:val="${title}"/>` : ""}<w:id w:val="${0x2f000000 + this.sdtSeq}"/><w:text${f.multi ? ' w:multiLine="1"' : ""}/></w:sdtPr><w:sdtContent>${inner}</w:sdtContent></w:sdt>`;
    }

    textRun(t) {
      const text = clean(t.text);
      if (!text) return "";
      // Miękki dywiz (\u00AD) → natywny <w:softHyphen/> Worda (Word i aplikacja szukają całego wyrazu).
      const runXml = (s, props) => {
        if (!s.includes("\u00ad")) return `<w:r>${props}<w:t xml:space="preserve">${esc(s)}</w:t></w:r>`;
        const body = s.split("\u00ad").map((p) => (p ? `<w:t xml:space="preserve">${esc(p)}</w:t>` : "")).join("<w:softHyphen/>");
        return `<w:r>${props}${body}</w:r>`;
      };
      // Znak, który mógł się źle odczytać (zły kod w PDF: „?” albo samotny akcent w środku
      // słowa, znak zastępczy, kod prywatny) — żółte zaznaczenie, żeby łatwo go znaleźć.
      if (SUSPECT.test(text)) {
        SUSPECT.lastIndex = 0;
        let out = "", last = 0, m;
        const re = new RegExp(SUSPECT.source, "gu");
        while ((m = re.exec(text))) {
          if (m.index > last) out += runXml(text.slice(last, m.index), this.runProps(t));
          out += runXml(m[0], this.runProps({ ...t, hl: true }));
          this.suspect++;
          last = m.index + m[0].length;
        }
        if (last < text.length) out += runXml(text.slice(last), this.runProps(t));
        return out;
      }
      return runXml(text, this.runProps(t));
    }

    // ---------------- listy (numbering.xml)
    numberingXml() {
      let abs = "", nums = "";
      for (const d of this.listDefs) {
        abs += `<w:abstractNum w:abstractNumId="${d.id}"><w:multiLevelType w:val="${d.levels.length > 1 ? "hybridMultilevel" : "singleLevel"}"/>`;
        d.levels.forEach((lv, i) => {
          const rPr = [];
          // krój symboli (Symbol, Wingdings) z Unicode'owym „•” Word na Windows pokazuje różnie —
          // wtedy znak w kroju tekstu (prywatne kody U+F0xx zostają w swoim kroju)
          const symbolic = /symbol|wingding|webding|dingbat/i.test(lv.font || "") && !/[\uF000-\uF0FF]/.test(lv.text);
          if (lv.font && !symbolic) rPr.push(`<w:rFonts w:ascii="${esc(lv.font)}" w:hAnsi="${esc(lv.font)}" w:cs="${esc(lv.font)}" w:hint="default"/>`);
          if (lv.size) rPr.push(`<w:sz w:val="${Math.round(lv.size * 2)}"/><w:szCs w:val="${Math.round(lv.size * 2)}"/>`);
          abs += `<w:lvl w:ilvl="${i}"><w:start w:val="${lv.start}"/><w:numFmt w:val="${lv.fmt}"/>${lv.suff ? `<w:suff w:val="${lv.suff}"/>` : ""}<w:lvlText w:val="${esc(lv.text)}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="${TW(lv.left)}" w:hanging="${TW(lv.hanging)}"/></w:pPr>${rPr.length ? `<w:rPr>${rPr.join("")}</w:rPr>` : ""}</w:lvl>`;
        });
        abs += "</w:abstractNum>";
        nums += `<w:num w:numId="${d.id}"><w:abstractNumId w:val="${d.id}"/></w:num>`;
      }
      return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">${abs}${nums}</w:numbering>`;
    }

    // ---------------- akapity
    paraXml(b, ctx) {
      const L = lineHeightFor(b);
      const before = Math.max(0, ctx.spaceBefore || 0);
      const pPr = [];
      const style = b.headingLevel ? `Heading${b.headingLevel}` : b.titleRole || (b.tocHeading ? "TOCHeading" : b.tocLink ? `TOC${b.tocLevel || 1}` : null);
      if (style) pPr.push(`<w:pStyle w:val="${style}"/>`);
      if (ctx.pageBreakBefore) pPr.push("<w:pageBreakBefore/>");
      pPr.push("<w:widowControl w:val=\"0\"/>");
      // lista Worda (pdf-convert.js assignLists): numer/punktor robi Word — bez znacznika w tekście
      let tokens = b.tokens;
      if (b.numbering) {
        pPr.push(`<w:numPr><w:ilvl w:val="${b.numbering.ilvl}"/><w:numId w:val="${b.numbering.numId}"/></w:numPr>`);
        const k = tokens.findIndex((t) => t.type === "text");
        if (k >= 0 && tokens[k].text === b.listMarker) {
          tokens = tokens.slice();
          tokens.splice(k, tokens[k + 1]?.type === "tab" ? 2 : 1);
        }
      }
      if (b.tabs && b.tabs.length) {
        pPr.push("<w:tabs>" + b.tabs.map((t) => `<w:tab w:val="${t.align === "right" ? "right" : "left"}"${t.leader ? ` w:leader="${t.leader}"` : ""} w:pos="${Math.max(0, TW(t.pos))}"/>`).join("") + "</w:tabs>");
      }
      // Równanie Worda: wiersz „dokładnie” = ciasna ramka wzoru (b.mathBox, pętla bloków) — przy „auto”
      // Cambria Math (ogromne metryki kroju) dokładała nad i pod każdym wzorem wolne miejsce.
      const omml = !!ommlBox(b);
      if (omml) pPr.push(`<w:spacing w:before="${TW(before)}" w:after="0" w:line="${TW(b.mathBox ? b.mathBox.h : Math.max(L, paraBoxBottom(b) - paraBoxTop(b)))}" w:lineRule="exact"/>`);
      else if (b.hasMath) pPr.push(`<w:spacing w:before="${TW(before)}" w:after="0" w:line="240" w:lineRule="auto"/>`);
      else pPr.push(`<w:spacing w:before="${TW(before)}" w:after="0" w:line="${TW(L)}" w:lineRule="exact"/>`);
      const ind = [];
      if (b.indLeft > 0.4) ind.push(`w:left="${TW(b.indLeft)}"`);
      // W komórce z prawą linią zapas na prawo kończy się na krawędzi komórki — dalej tekst wchodził
      // na linię i sąsiednią kolumnę (zwłaszcza po dopisaniu słów w Wordzie lub w aplikacji).
      // Bez linii zapas zostaje: szerszy krój zastępczy nie zawija wtedy wiersza.
      const indRight = Math.max(b.indRight || 0, ctx.minIndRight ?? -Infinity);
      if (Math.abs(indRight) > 0.4) ind.push(`w:right="${TW(indRight)}"`);
      if (b.firstLine > 0.4) ind.push(`w:firstLine="${TW(b.firstLine)}"`);
      else if (b.firstLine < -0.4) ind.push(`w:hanging="${TW(-b.firstLine)}"`);
      if (ind.length) pPr.push(`<w:ind ${ind.join(" ")}/>`);
      if (b.align && b.align !== "left") pPr.push(`<w:jc w:val="${b.align}"/>`);
      // znacznik akapitu ma rozmiar tekstu (inaczej pusty koniec akapitu zmienia wysokość wiersza)
      // Kolejność w pPr jest ścisła (schemat OOXML): … jc, rPr, sectPr — Word inaczej zgłasza błąd.
      const firstText = tokens.find((t) => t.type === "text") || b.tokens.find((t) => t.type === "text");
      if (firstText) pPr.push(this.runProps({ font: firstText.font, size: firstText.size }));
      if (ctx.sectPr) pPr.push(ctx.sectPr);
      let runs = this.runsXml(tokens, ctx);
      // Sam wzór w akapicie Word składa jako wystawiony: ignoruje interlinię „dokładnie” i przelewa slajdy
      // (wykład: 91 stron zamiast 69). Znak zerowej szerokości czyni go wzorem w tekście.
      if (omml && !tokens.some((t) => t.type === "text")) runs = `<w:r><w:t>​</w:t></w:r>${runs}`;
      // spis treści: cały wpis to link do zakładki przy nagłówku (jak w Wordzie)
      if (b.tocLink) runs = `<w:hyperlink w:anchor="${b.tocLink}" w:history="1">${runs}</w:hyperlink>`;
      if (b.bookmark) {
        const id = this.bookmarkId++;
        runs = `<w:bookmarkStart w:id="${id}" w:name="${b.bookmark}"/>${runs}<w:bookmarkEnd w:id="${id}"/>`;
      }
      return `<w:p><w:pPr>${pPr.join("")}</w:pPr>${ctx.anchors || ""}${runs}</w:p>`;
    }

    emptyPara(ctx, heightPt) {
      const pPr = [];
      if (ctx.pageBreakBefore) pPr.push("<w:pageBreakBefore/>");
      const h = Math.max(MIN_LINE, heightPt || 1);
      pPr.push(`<w:spacing w:before="${TW(Math.max(0, ctx.spaceBefore || 0))}" w:after="0" w:line="${TW(h)}" w:lineRule="exact"/>`);
      pPr.push(`<w:rPr><w:sz w:val="2"/><w:szCs w:val="2"/></w:rPr>`);
      if (ctx.sectPr) pPr.push(ctx.sectPr);
      return `<w:p><w:pPr>${pPr.join("")}</w:pPr>${ctx.anchors || ""}</w:p>`;
    }

    // Pusta komórka tabeli (rubryka formularza do wypełnienia). Gdy mieści się w niej wiersz
    // zwykłego tekstu, akapit ma wysokość wiersza tekstu dokumentu: kursor staje W komórce, na górze
    // z lewej (jak w Wordzie), a wpisany tekst ma normalny rozmiar. Akapit 1 pt dawał kursor
    // wyśrodkowany na górnej linii komórki. Za niska komórka (pasek, kreska) — dalej 1 pt.
    cellEmptyPara(cellH) {
      const line = Math.round(this.bodySize * 1.15 * 10) / 10;
      if (!(cellH >= line + 1)) return this.emptyPara({}, 1);
      return `<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="${TW(line)}" w:lineRule="exact"/></w:pPr></w:p>`;
    }

    ruleXml(b, ctx, box) {
      const pPr = [];
      if (ctx.pageBreakBefore) pPr.push("<w:pageBreakBefore/>");
      const sz = Math.max(2, Math.min(96, Math.round((b.w || 0.75) * 8)));
      pPr.push(`<w:pBdr><w:bottom w:val="single" w:sz="${sz}" w:space="0" w:color="${(b.color || "000000").toUpperCase()}"/></w:pBdr>`);
      pPr.push(`<w:spacing w:before="${TW(Math.max(0, ctx.spaceBefore || 0))}" w:after="0" w:line="20" w:lineRule="exact"/>`);
      const left = Math.max(0, b.x0 - box.x0), right = Math.max(0, box.x1 - b.x1);
      pPr.push(`<w:ind w:left="${TW(left)}" w:right="${TW(right)}"/>`);
      pPr.push(`<w:rPr><w:sz w:val="2"/><w:szCs w:val="2"/></w:rPr>`);
      if (ctx.sectPr) pPr.push(ctx.sectPr);
      return `<w:p><w:pPr>${pPr.join("")}</w:pPr>${ctx.anchors || ""}</w:p>`;
    }

    // ---------------- obrazy
    drawingInline(img, wPt, hPt, opts = {}) {
      const rid = this.addImage(img);
      const id = this.docPrId++;
      const cx = EMU(wPt), cy = EMU(hPt);
      const name = esc(clean(opts.name || `Obraz ${id}`));
      const descr = opts.alt ? ` descr="${esc(clean(opts.alt))}"` : "";
      const rPr = opts.positionHalfPt ? `<w:rPr><w:position w:val="${opts.positionHalfPt}"/></w:rPr>` : "";
      return `<w:r>${rPr}<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${cx}" cy="${cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:docPr id="${id}" name="${name}"${descr}/><wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="${id}" name="image${id}"${descr}/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
    }

    drawingAnchor(img, f, z) {
      const rid = this.addImage(img);
      const id = this.docPrId++;
      const cx = EMU(f.x1 - f.x0), cy = EMU(f.bottom - f.top);
      return `<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="${z}" behindDoc="${f.behind ? 1 : 0}" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="page"><wp:posOffset>${EMU(f.x0)}</wp:posOffset></wp:positionH><wp:positionV relativeFrom="page"><wp:posOffset>${EMU(f.top)}</wp:posOffset></wp:positionV><wp:extent cx="${cx}" cy="${cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/><wp:docPr id="${id}" name="Obraz ${id}"/><wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="${id}" name="image${id}"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>`;
    }

    imageParaXml(b, ctx, box) {
      const img = ctx.images.get(b.atom.img);
      const w = b.atom.x1 - b.atom.x0, h = b.atom.bottom - b.atom.top;
      const pPr = [];
      if (ctx.pageBreakBefore) pPr.push("<w:pageBreakBefore/>");
      // Interlinia „pojedyncza” + czcionka 1 pt: wiersz = wysokość obrazu (przy „dokładnie”
      // przeglądarka dokładała pod obrazem pół wiersza zapasu).
      pPr.push(`<w:spacing w:before="${TW(Math.max(0, ctx.spaceBefore || 0))}" w:after="0" w:line="240" w:lineRule="auto"/>`);
      const left = Math.max(0, b.atom.x0 - box.x0);
      if (left > 0.4) pPr.push(`<w:ind w:left="${TW(left)}"/>`);
      pPr.push(`<w:rPr><w:sz w:val="2"/><w:szCs w:val="2"/></w:rPr>`);
      if (ctx.sectPr) pPr.push(ctx.sectPr);
      const run = img ? this.drawingInline(img, w, h).replace("<w:r><w:drawing>", `<w:r><w:rPr><w:sz w:val="2"/><w:szCs w:val="2"/></w:rPr><w:drawing>`) : "";
      return `<w:p><w:pPr>${pPr.join("")}</w:pPr>${ctx.anchors || ""}${run}</w:p>`;
    }

    // ---------------- bloki w obszarze
    // box: { x0, x1, top } — obszar (strona w marginesach, komórka, kolumna)
    blocksXml(blocks, box, ctx) {
      let xml = "";
      let cursor = box.top; // dolna krawędź poprzedniego bloku (model Worda)
      const n = blocks.length;
      for (let i = 0; i < n; i++) {
        const b = blocks[i];
        const first = i === 0;
        const local = {
          images: ctx.images,
          minIndRight: ctx.minIndRight,
          pageBreakBefore: first && ctx.pageBreakBefore,
          anchors: first ? ctx.anchors || "" : "",
          sectPr: i === n - 1 ? ctx.sectPr || "" : "",
        };
        let top = blockTop(b);
        local.spaceBefore = top - cursor;
        // Wiersze ciaśniej niż 1,17 × rozmiar (napisy w trójkącie DC-85: 11,9 pt przy 13,3 pt):
        // odstęp „przed” wyszedłby ujemny. Jednowierszowy akapit dostaje niższy wiersz tak, by
        // linia bazowa trafiła w PDF (litery mogą wystawać z wiersza — w „dokładnie” to normalne).
        if (b.type === "para" && !b.hasMath && local.spaceBefore < -0.2 && b.nLines === 1 && b.firstBaseline > cursor) {
          const L2 = (b.firstBaseline - cursor) / BASE;
          if (L2 >= Math.max(MIN_LINE, (b.size || 0) * 0.6)) {
            b.lineOverride = L2;
            top = blockTop(b);
            local.spaceBefore = top - cursor;
          }
        }
        // Równanie Worda (wiersz „dokładnie”): ciasna ramka = wycinek wzoru + litery tekstu w wierszu, od
        // niej też odstęp „przed”. Luźna ramka akapitu przelewała slajdy (treść PDF schodzi pod stopkę),
        // a sama wysokość wycinku bez przesunięcia odstępów ściągała kolejne wiersze w górę.
        // Wiersze wzorów w PDF nachodzą na siebie (kolumna ułamków) — gdy następny wzór to kolejny wiersz
        // (linia bazowa wyraźnie niżej), ten ma wysokość odstępu linii bazowych; wzory obok siebie — pełna ramka.
        b.mathBox = null;
        const mb = ommlBox(b);
        if (mb) {
          const tTop = Math.max(mb.top, cursor);
          const nb = blocks[i + 1];
          const nx = nb ? ommlBox(nb) : null;
          const pitch = nx ? nb.firstBaseline - b.firstBaseline : 0; // odstęp linii bazowych — ramki z PDF bywają przesunięte
          const t1 = pitch > (mb.bottom - mb.top) * 0.3 ? Math.min(mb.bottom, tTop + pitch) : mb.bottom;
          b.mathBox = { top: tTop, h: Math.max(t1 - tTop, 1) };
          local.spaceBefore = tTop - cursor;
        }
        // Odstęp „przed” na górze nowej strony Word/LibreOffice pomijają — zamiast niego pusty
        // akapit o dokładnej wysokości (podział strony idzie z nim).
        if (local.pageBreakBefore && local.spaceBefore > 0.5 && b.type !== "table" && b.type !== "columns") {
          xml += this.emptyPara({ pageBreakBefore: true, anchors: local.anchors, spaceBefore: 0 }, local.spaceBefore);
          local.pageBreakBefore = false;
          local.anchors = "";
          local.spaceBefore = 0;
        }
        if (b.type === "para") xml += this.paraXml(b, local);
        else if (b.type === "image") xml += this.imageParaXml(b, local, box);
        else if (b.type === "rule") xml += this.ruleXml(b, local, box);
        else if (b.type === "table" || b.type === "columns") {
          // Tabela nie ma odstępu „przed” — wstawiamy pusty akapit-odstęp (Word i tak wymaga
          // akapitu między sąsiednimi tabelami, inaczej je scala).
          const gap = top - cursor;
          const prevIsTable = i > 0 && (blocks[i - 1].type === "table" || blocks[i - 1].type === "columns");
          if (gap > 1.2 || prevIsTable || local.pageBreakBefore || local.anchors) {
            const h = Math.max(MIN_LINE, gap);
            xml += this.emptyPara({ pageBreakBefore: local.pageBreakBefore, anchors: local.anchors, spaceBefore: 0 }, h);
            local.pageBreakBefore = false;
            local.anchors = "";
          }
          xml += b.type === "table" ? this.tableXml(b, box, ctx) : this.columnsXml(b, box, ctx);
          if (local.sectPr) xml += this.emptyPara({ sectPr: local.sectPr }, 1);
        }
        // Ujemny odstęp się zeruje — blok w rzeczywistości stoi niżej o tyle; kursor musi to
        // wiedzieć, inaczej przesunięcie ciągnęło się do końca strony (następne bloki go nie odrabiały).
        // Kursor nie może też cofnąć się wstecz, gdyby dwa bloki nakładały się w pionie.
        const prevCursor = cursor;
        cursor = b.mathBox ? b.mathBox.top + b.mathBox.h : blockBottom(b) + (b.type === "para" ? Math.max(0, -local.spaceBefore) : 0);
        if (b.type === "table" || b.type === "columns") cursor = Math.max(cursor, top) + tailExtra(b);
        cursor = Math.max(prevCursor, cursor);
      }
      if (!n) xml += this.emptyPara({ pageBreakBefore: ctx.pageBreakBefore, anchors: ctx.anchors, sectPr: ctx.sectPr, spaceBefore: 0 }, 1);
      return xml;
    }

    borderXml(side, e) {
      if (!e) return `<w:${side} w:val="nil"/>`;
      const sz = Math.max(2, Math.min(96, Math.round(e.w * 8)));
      return `<w:${side} w:val="single" w:sz="${sz}" w:space="0" w:color="${(e.color || "000000").toUpperCase()}"/>`;
    }

    // Grubość linii (pt, jak zapisze borderXml), którą Word dołoży do wysokości wiersza r.
    rowLineExtra(t, r) {
      const w = (e) => (e ? Math.max(2, Math.min(96, Math.round(e.w * 8))) / 8 : 0);
      let extra = 0;
      for (let c = 0; c < t.X.length - 1; c++) {
        const a = t.cellOf?.[r]?.[c], b = t.cellOf?.[r + 1]?.[c];
        if (a && a.r1 === r) extra = Math.max(extra, w(a.borders?.bottom));
        if (b && b.r0 === r + 1) extra = Math.max(extra, w(b.borders?.top));
      }
      return extra;
    }

    // Granica wierszy, przez którą w KAŻDEJ kolumnie ciągnie się ta sama komórka, niczego nie dzieli —
    // a wiersz z samych początków scaleń w pionie Word podnosi do pierwszej linijki scalonej treści
    // (wyrocznia 2026-10-28; „ubezp”: „operacja chirurgiczna” — reszta strony o linijkę niżej).
    // Takie wiersze łączymy w jeden (komórki kopiowane z nowymi r0/r1, układ strony bez zmian).
    compactRows(t) {
      const nC = t.X.length - 1, nR = t.Y.length - 1;
      const keep = [0]; // indeksy wierszy, od których zaczyna się wiersz wyniku
      for (let r = 1; r < nR; r++) {
        let same = true;
        for (let c = 0; c < nC && same; c++) same = !!t.cellOf?.[r]?.[c] && t.cellOf[r][c] === t.cellOf[r - 1]?.[c];
        if (!same) keep.push(r);
      }
      if (keep.length === nR) return t;
      const map = []; // stary wiersz → nowy
      keep.forEach((r0, i) => { for (let r = r0; r < (keep[i + 1] ?? nR); r++) map[r] = i; });
      const copies = new Map();
      const cellOf = keep.map((r) => (t.cellOf?.[r] || []).map((cell) => {
        if (!cell) return cell;
        if (!copies.has(cell)) copies.set(cell, { ...cell, r0: map[cell.r0], r1: map[cell.r1] });
        return copies.get(cell);
      }));
      return { ...t, Y: [...keep.map((r) => t.Y[r]), t.Y[nR]], cellOf };
    }

    tableXml(t, box, ctx) {
      t = this.compactRows(t);
      const X = t.X, Y = t.Y;
      const nC = X.length - 1, nR = Y.length - 1;
      const grid = [];
      for (let c = 0; c < nC; c++) grid.push(`<w:gridCol w:w="${TW(X[c + 1] - X[c])}"/>`);
      const pad = 2;
      let rows = "";
      for (let r = 0; r < nR; r++) {
        let cells = "";
        for (let c = 0; c < nC; ) {
          // Parser układu normalnie wypełnia całą siatkę. Zachowujemy jednak bezpieczne
          // domknięcie: nietypowy PDF nie może przerwać konwersji przez pustą komórkę.
          const cell = t.cellOf?.[r]?.[c] || {
            r0: r, r1: r, c0: c, c1: c,
            x0: X[c], x1: X[c + 1], y0: Y[r], y1: Y[r + 1],
            fill: null, borders: {}, blocks: [],
          };
          const span = cell.c1 - cell.c0 + 1;
          const tcPr = [];
          tcPr.push(`<w:tcW w:w="${TW(X[cell.c1 + 1] - X[cell.c0])}" w:type="dxa"/>`);
          if (span > 1) tcPr.push(`<w:gridSpan w:val="${span}"/>`);
          if (cell.r1 > cell.r0) tcPr.push(r === cell.r0 ? '<w:vMerge w:val="restart"/>' : "<w:vMerge/>");
          const bd = cell.borders;
          tcPr.push(`<w:tcBorders>${this.borderXml("top", bd.top)}${this.borderXml("left", bd.left)}${this.borderXml("bottom", bd.bottom)}${this.borderXml("right", bd.right)}</w:tcBorders>`);
          if (cell.fill) tcPr.push(`<w:shd w:val="clear" w:color="auto" w:fill="${cell.fill.toUpperCase()}"/>`);
          // Word ma natywny pionowy tekst komórki. W OOXML textDirection występuje po
          // obramowaniu i wypełnieniu; wcześniejsze miejsce było akceptowane przez podgląd,
          // ale walidator Office słusznie odrzucał taką kolejność elementów.
          if (cell.blocks?.some((block) => block.rotated)) tcPr.push('<w:textDirection w:val="btLr"/>');
          let body;
          if (r === cell.r0 && cell.blocks?.length) {
            body = this.blocksXml(cell.blocks, { x0: cell.x0 + pad, x1: cell.x1 - pad, top: cell.y0 }, { images: ctx.images, minIndRight: bd.right || cell.fill || cell.c1 < nC - 1 ? -pad : undefined });
          } else if (r === cell.r0) body = this.cellEmptyPara(Y[cell.r1 + 1] - Y[cell.r0]);
          else body = this.emptyPara({}, 1);
          if (!body.endsWith("</w:p>")) body += this.emptyPara({}, 1); // komórka musi kończyć się akapitem
          cells += `<w:tc><w:tcPr>${tcPr.join("")}</w:tcPr>${body}</w:tc>`;
          c += span;
        }
        // Word dolicza poziomą linię ponad minimum wiersza (grubszą z dolnej tego wiersza i górnej
        // następnego; górna linia tabeli — nie): odstęp między liniami w PDF to minimum + linia.
        // Bez tego tabela z liniami rosła w Wordzie (i w podglądzie) o linię na wiersz — DC-85.
        const h = Math.max(0.5, Y[r + 1] - Y[r] - this.rowLineExtra(t, r));
        rows += `<w:tr><w:trPr><w:cantSplit/><w:trHeight w:val="${TW(h)}" w:hRule="atLeast"/></w:trPr>${cells}</w:tr>`;
      }
      const ind = t.x0 - box.x0;
      return `<w:tbl><w:tblPr><w:tblW w:w="${TW(X[nC] - X[0])}" w:type="dxa"/><w:tblInd w:w="${TW(ind)}" w:type="dxa"/><w:tblLayout w:type="fixed"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="${TW(pad)}" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="${TW(pad)}" w:type="dxa"/></w:tblCellMar><w:tblLook w:val="0000"/></w:tblPr><w:tblGrid>${grid.join("")}</w:tblGrid>${rows}</w:tbl>`;
    }

    columnsXml(b, box, ctx) {
      const cols = b.cells;
      const grid = cols.map((c) => `<w:gridCol w:w="${TW(c.x1 - c.x0)}"/>`).join("");
      const top = Math.min(...cols.map((c) => (c.blocks.length ? blockTop(c.blocks[0]) : c.top)));
      let cells = "";
      for (const c of cols) {
        let body = this.blocksXml(c.blocks, { x0: c.x0, x1: c.x1, top }, { images: ctx.images });
        if (!body.endsWith("</w:p>")) body += this.emptyPara({}, 1);
        cells += `<w:tc><w:tcPr><w:tcW w:w="${TW(c.x1 - c.x0)}" w:type="dxa"/><w:tcBorders><w:top w:val="nil"/><w:left w:val="nil"/><w:bottom w:val="nil"/><w:right w:val="nil"/></w:tcBorders></w:tcPr>${body}</w:tc>`;
      }
      const ind = cols[0].x0 - box.x0;
      return `<w:tbl><w:tblPr><w:tblStyle w:val="DWBLayout"/><w:tblW w:w="${TW(cols[cols.length - 1].x1 - cols[0].x0)}" w:type="dxa"/><w:tblInd w:w="${TW(ind)}" w:type="dxa"/><w:tblLayout w:type="fixed"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="0" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar><w:tblLook w:val="0000"/></w:tblPr><w:tblGrid>${grid}</w:tblGrid><w:tr><w:trPr><w:cantSplit/></w:trPr>${cells}</w:tr></w:tbl>`;
    }

    // ---------------- części pakietu
    sectPrXml(sec) {
      const orient = sec.width > sec.height ? ' w:orient="landscape"' : "";
      let refs = "";
      if (sec.footerRel) refs += `<w:footerReference w:type="default" r:id="${sec.footerRel}"/>`;
      if (sec.headerRel) refs += `<w:headerReference w:type="default" r:id="${sec.headerRel}"/>`;
      return `<w:sectPr>${refs}<w:pgSz w:w="${TW(sec.width)}" w:h="${TW(sec.height)}"${orient}/><w:pgMar w:top="${TW(sec.mt)}" w:right="${TW(sec.mr)}" w:bottom="${TW(sec.mb)}" w:left="${TW(sec.ml)}" w:header="${TW(sec.headerDist ?? 18)}" w:footer="${TW(sec.footerDist ?? 18)}" w:gutter="0"/><w:cols w:space="708"/><w:docGrid w:linePitch="360"/></w:sectPr>`;
    }

    stylesXml() {
      const f = esc(this.bodyFont);
      const hp = Math.round(this.bodySize * 2);
      // Tytuł, spis treści — bez własnego wyglądu (wygląd z PDF jest bezpośrednio w akapicie),
      // tylko znaczenie: nawigacja, spis treści Worda, „Nagłówek spisu treści” poza konspektem.
      let headings = `<w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="10"/><w:qFormat/></w:style><w:style w:type="paragraph" w:styleId="Subtitle"><w:name w:val="Subtitle"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="11"/><w:qFormat/></w:style><w:style w:type="paragraph" w:styleId="TOCHeading"><w:name w:val="TOC Heading"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="39"/><w:unhideWhenUsed/><w:qFormat/></w:style>`;
      for (let lvl = 1; lvl <= 9; lvl++) headings += `<w:style w:type="paragraph" w:styleId="TOC${lvl}"><w:name w:val="toc ${lvl}"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="39"/><w:unhideWhenUsed/></w:style>`;
      for (let lvl = 1; lvl <= 6; lvl++) {
        headings += `<w:style w:type="paragraph" w:styleId="Heading${lvl}"><w:name w:val="heading ${lvl}"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="9"/><w:qFormat/><w:pPr><w:keepNext/><w:outlineLvl w:val="${lvl - 1}"/></w:pPr></w:style>`;
      }
      return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="${f}" w:hAnsi="${f}" w:cs="${f}" w:eastAsia="${f}"/><w:sz w:val="${hp}"/><w:szCs w:val="${hp}"/><w:lang w:val="${this.lang}" w:eastAsia="en-US" w:bidi="ar-SA"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>${headings}<w:style w:type="character" w:default="1" w:styleId="DefaultParagraphFont"><w:name w:val="Default Paragraph Font"/><w:uiPriority w:val="1"/><w:semiHidden/><w:unhideWhenUsed/></w:style><w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/><w:uiPriority w:val="99"/><w:semiHidden/><w:unhideWhenUsed/><w:tblPr><w:tblInd w:w="0" w:type="dxa"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style><w:style w:type="table" w:customStyle="1" w:styleId="DWBLayout"><w:name w:val="Układ z PDF (kolumny)"/><w:basedOn w:val="TableNormal"/><w:uiPriority w:val="99"/><w:tblPr><w:tblBorders><w:top w:val="nil"/><w:left w:val="nil"/><w:bottom w:val="nil"/><w:right w:val="nil"/><w:insideH w:val="nil"/><w:insideV w:val="nil"/></w:tblBorders></w:tblPr></w:style><w:style w:type="character" w:customStyle="1" w:styleId="DWBOcrCheck"><w:name w:val="Do sprawdzenia (OCR)"/><w:basedOn w:val="DefaultParagraphFont"/><w:uiPriority w:val="99"/></w:style><w:style w:type="character" w:styleId="Hyperlink"><w:name w:val="Hyperlink"/><w:basedOn w:val="DefaultParagraphFont"/><w:uiPriority w:val="99"/><w:unhideWhenUsed/><w:rPr><w:color w:val="0563C1"/><w:u w:val="single"/></w:rPr></w:style></w:styles>`;
    }

    settingsXml() {
      return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:zoom w:percent="100"/><w:defaultTabStop w:val="708"/><w:hyphenationZone w:val="425"/><w:characterSpacingControl w:val="doNotCompress"/><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/><w:compatSetting w:name="overrideTableStyleFontSizeAndJustification" w:uri="http://schemas.microsoft.com/office/word" w:val="1"/><w:compatSetting w:name="enableOpenTypeFeatures" w:uri="http://schemas.microsoft.com/office/word" w:val="1"/><w:compatSetting w:name="doNotFlipMirrorIndents" w:uri="http://schemas.microsoft.com/office/word" w:val="1"/></w:compat></w:settings>`;
    }

    footerXml(parts) {
      return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:ftr ${DOC_NS}>${parts}</w:ftr>`;
    }
    headerXml(parts) {
      return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:hdr ${DOC_NS}>${parts}</w:hdr>`;
    }
  }

  const DOC_NS = 'xmlns:wpc="http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:w10="urn:schemas-microsoft-com:office:word" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:wne="http://schemas.microsoft.com/office/word/2006/wordml" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"';

  /**
   * Złożenie pakietu .docx.
   * @param {any[]} pages  [{ width, height, blocks, floats, margins: {ml, mr, mt, mb}, footer?, header? }]
   * @param {Map<any, any>} images Map(obraz PDF → { bytes, ext })
   * @param {{ title?: string, author?: string, bodyFont?: string, bodySize?: number, fonts?: any[], suspectChars?: number, [k: string]: any }} meta
   */
  async function buildDocx(pages, images, meta, JSZipCtor) {
    const w = new DocxWriter(meta);
    let body = "";
    // sekcje = ciągi stron o tym samym rozmiarze i marginesach
    const sections = [];
    for (const p of pages) {
      const last = sections[sections.length - 1];
      const key = [Math.round(p.width), Math.round(p.height), Math.round(p.margins.ml), Math.round(p.margins.mr), Math.round(p.margins.mt), Math.round(p.margins.mb), p.footerKey || "", p.headerKey || ""].join("|");
      if (last && last.key === key) last.pages.push(p);
      else sections.push({ key, pages: [p], width: p.width, height: p.height, ...p.margins, footer: p.footer, header: p.header, footerImages: p.footerImages, headerImages: p.headerImages });
    }
    let z = 1;
    sections.forEach((sec, si) => {
      if (sec.footer) {
        const id = w.addRel("http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer", `footer${si + 1}.xml`);
        sec.footerRel = id;
        sec.footerName = `footer${si + 1}.xml`;
      }
      if (sec.header) {
        const id = w.addRel("http://schemas.openxmlformats.org/officeDocument/2006/relationships/header", `header${si + 1}.xml`);
        sec.headerRel = id;
        sec.headerName = `header${si + 1}.xml`;
      }
      const isLastSection = si === sections.length - 1;
      sec.pages.forEach((p, pi) => {
        const box = { x0: sec.ml, x1: sec.width - sec.mr, top: sec.mt };
        let anchors = "";
        for (const f of p.floats || []) {
          const img = images.get(f.img);
          if (img) anchors += w.drawingAnchor(img, f, (f.behind ? 1000 : 250000) + z++);
        }
        const lastPageOfSection = pi === sec.pages.length - 1;
        const sectPr = lastPageOfSection && !isLastSection ? w.sectPrXml(sec) : "";
        body += w.blocksXml(p.blocks, box, {
          images,
          pageBreakBefore: pi > 0, // pierwsza strona sekcji zaczyna się od podziału sekcji
          anchors,
          sectPr,
        });
      });
    });
    const finalSect = sections.length ? w.sectPrXml(sections[sections.length - 1]) : "";
    // Dokument kończy się tabelą (układ kolumn / ramek strony): Word MUSI mieć akapit za tabelą i
    // dokładał własny — gdy tabela sięga dołu strony, spadał na nową, pustą stronę (mapa-infografika
    // po OCR: 2 strony zamiast 1). Akapit 1 pt bez odstępów (porada Microsoftu) mieści się pod nią.
    if (/<\/w:tbl>$/.test(body)) body += '<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/><w:rPr><w:sz w:val="2"/><w:szCs w:val="2"/></w:rPr></w:pPr></w:p>';
    meta.suspectChars = w.suspect;
    const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document ${DOC_NS}><w:body>${body}${finalSect}</w:body></w:document>`;

    // nagłówki/stopki przed [Content_Types] — ich obrazy dochodzą do w.media
    const partFiles = [];
    for (const sec of sections) {
      for (const [name, xml, pics, wrap] of [[sec.footerName, sec.footer, sec.footerImages, "footerXml"], [sec.headerName, sec.header, sec.headerImages, "headerXml"]]) {
        if (!name) continue;
        // logo w nagłówku/stopce: kotwica względem strony w pierwszym akapicie, relacje części osobno
        const docRels = w.rels;
        w.rels = [];
        let anchors = "";
        for (const im of pics || []) {
          const enc = images.get(im);
          if (enc) anchors += w.drawingAnchor(enc, { x0: im.x0, x1: im.x1, top: im.y0, bottom: im.y1, behind: true }, 1000 + z++);
        }
        const partRels = w.rels;
        w.rels = docRels;
        const body = anchors ? xml.replace(/(<w:p>(?:<w:pPr>.*?<\/w:pPr>)?)/, `$1${anchors}`) : xml;
        partFiles.push(["word/" + name, w[wrap](body)]);
        if (partRels.length) partFiles.push([`word/_rels/${name}.rels`, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${partRels.map((r) => `<Relationship Id="${r.id}" Type="${r.type}" Target="${esc(r.target)}"/>`).join("")}</Relationships>`]);
      }
    }
    const zip = new JSZipCtor();
    const hasPng = w.media.some((m) => m.ext === "png"), hasJpg = w.media.some((m) => m.ext === "jpeg");
    let overrides = `<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/><Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/><Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>`;
    const hasLists = w.listDefs.length > 0;
    if (hasLists) overrides += `<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>`;
    if ((meta.fonts || []).length) overrides += `<Override PartName="/word/fontTable.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml"/>`;
    for (const sec of sections) {
      if (sec.footerName) overrides += `<Override PartName="/word/${sec.footerName}" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>`;
      if (sec.headerName) overrides += `<Override PartName="/word/${sec.headerName}" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>`;
    }
    zip.file("[Content_Types].xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${hasPng ? '<Default Extension="png" ContentType="image/png"/>' : ""}${hasJpg ? '<Default Extension="jpeg" ContentType="image/jpeg"/>' : ""}${(meta.fonts || []).length ? '<Default Extension="odttf" ContentType="application/vnd.openxmlformats-officedocument.obfuscatedFont"/>' : ""}${overrides}</Types>`);
    zip.file("_rels/.rels", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/></Relationships>`);
    const rels = [
      `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>`,
      `<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>`,
      ...((meta.fonts || []).length ? [`<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/fontTable" Target="fontTable.xml"/>`] : []),
      ...(hasLists ? [`<Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>`] : []),
      ...w.rels.map((r) => `<Relationship Id="${r.id}" Type="${r.type}" Target="${esc(r.target)}"${r.external ? ' TargetMode="External"' : ""}/>`),
    ];
    zip.file("word/_rels/document.xml.rels", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels.join("")}</Relationships>`);
    zip.file("word/document.xml", documentXml);
    zip.file("word/styles.xml", w.stylesXml());
    if (hasLists) zip.file("word/numbering.xml", w.numberingXml());
    let settings = w.settingsXml();
    // Osadzone czcionki (pdf-fonts.js): fontTable + zaciemnione .odttf
    const fonts = meta.fonts || [];
    if (fonts.length) {
      const byFam = new Map();
      fonts.forEach((f, i) => {
        if (!byFam.has(f.family)) byFam.set(f.family, []);
        byFam.get(f.family).push({ ...f, file: `font${i + 1}.odttf`, rid: `rId${i + 1}` });
      });
      let ft = "";
      const frels = [];
      for (const [fam, list] of byFam) {
        ft += `<w:font w:name="${esc(fam)}"><w:charset w:val="EE"/><w:pitch w:val="variable"/>${list.map((f) => `<w:embed${f.style} r:id="${f.rid}" w:fontKey="${f.key}"/>`).join("")}</w:font>`;
        for (const f of list) {
          frels.push(`<Relationship Id="${f.rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/font" Target="fonts/${f.file}"/>`);
          zip.file("word/fonts/" + f.file, f.bytes);
        }
      }
      zip.file("word/fontTable.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:fonts xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">${ft}</w:fonts>`);
      zip.file("word/_rels/fontTable.xml.rels", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${frels.join("")}</Relationships>`);
      settings = settings.replace("<w:zoom w:percent=\"100\"/>", "<w:zoom w:percent=\"100\"/><w:embedTrueTypeFonts/><w:saveSubsetFonts/>");
    }
    zip.file("word/settings.xml", settings);
    for (const [name, data] of partFiles) zip.file(name, data);
    for (const m of w.media) zip.file("word/media/" + m.name, m.bytes, { compression: "STORE" });
    const now = new Date().toISOString().replace(/\.\d+Z$/, "Z");
    zip.file("docProps/core.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">${meta.title ? `<dc:title>${esc(clean(meta.title))}</dc:title>` : ""}${meta.author ? `<dc:creator>${esc(clean(meta.author))}</dc:creator>` : ""}<dcterms:created xsi:type="dcterms:W3CDTF">${now}</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">${now}</dcterms:modified></cp:coreProperties>`);
    zip.file("docProps/app.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>Documents Workbench (PDF → DOCX)</Application><Pages>${pages.length}</Pages></Properties>`);
    // Media już są skompresowane (JPEG/PNG → STORE); XML i fonty pakujemy DEFLATE level 6
    for (const [name, entry] of Object.entries(zip.files)) {
      if (entry.dir || entry.options?.compression === "STORE") continue;
      entry.options = { ...entry.options, compression: "DEFLATE", compressionOptions: { level: 6 } };
    }
    return zip.generateAsync({ type: "uint8array" });
  }

  NS.buildDocx = buildDocx;
  NS.blockTop = blockTop;
  NS.blockBottom = blockBottom;
  NS.lineHeightFor = lineHeightFor;
  NS.DOCX_BASE = BASE;
})(typeof globalThis !== "undefined" ? globalThis : window);
