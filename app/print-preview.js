// print-preview.js — Podgląd wydruku (Ctrl/⌘+P, Eksport → Drukuj, menu ⋯), jak w Wordzie.
//
// Prawdziwe kartki: rozmiar papieru i marginesy z pliku, nagłówek i stopka z numerem strony na
// KAŻDEJ stronie, odstęp między kartkami. Granice stron liczone tymi samymi zasadami Worda co
// znaczniki „str. N” w Edycji (page-breaks.js: wdowy/sieroty, razem z następnym, wiersz tabeli
// w całości). „Drukuj” drukuje DOKŁADNIE te kartki: @page bez marginesów przeglądarki (bez jej
// nagłówków z datą i adresem), każda kartka = jedna strona — wydruk = podgląd.
//
// Dawniej druk szedł z jednej wysokiej „kartki” podglądu z @page { margin: 0 }: przeglądarka
// cięła ją, gdzie popadnie — na 2. i dalszych stronach tekst stał przy samej krawędzi papieru
// (bez górnego/dolnego marginesu), nagłówek i stopka były tylko raz.
//
// Fizyczne ograniczenia drukarki: większość nie drukuje przy samej krawędzi (tańsze ~5–6 mm).
// Treść bliżej niż 6,35 mm od krawędzi = ostrzeżenie (jak Word: „marginesy poza obszarem
// wydruku”) i widoczna strefa na kartkach.
//
// Kartki budowane z osobnego, niewidocznego renderu bieżącego stanu (buildDocumentForSave) —
// zawsze w układzie stron, także w Widoku mobilnym; edytowany podgląd zostaje nietknięty.
// Bloki (akapity, tabele) są PRZENOSZONE na kolejne kartki w kolejności dokumentu — liczniki CSS
// numeracji list idą dalej przez strony; ciąg dalszy bloku na następnej stronie to kopia bez
// liczników (pp-dup), przesunięta i przycięta do okna strony.

const dwbPrint = (() => {
  const UNPRINTABLE_MM = 6.35;
  const PX_PER_MM = 96 / 25.4;
  let overlay = null;
  let building = false;
  let locked = false; // podgląd dokumentu z hasłem: znika razem z nim, bo ostrzeżenie w print() pyta o dokument na wierzchu
  let state = null; // { zoom, fit, sheets, risky, pageStyle }
  let pdfMode = false; // otwarty z „Zapisz jako PDF” (Eksport): inny przycisk + podpowiedź do okna druku
  let savedTitle = null; // tytuł karty sprzed druku — z niego przeglądarka bierze nazwę pliku PDF

  // co kliknąć w oknie druku, żeby powstał PDF — każda przeglądarka chowa to gdzie indziej
  function pdfTip() {
    const ua = navigator.userAgent;
    const ios = /iP(hone|ad|od)/.test(ua) || (/Macintosh/.test(ua) && navigator.maxTouchPoints > 1);
    if (ios) return t("ppPdfTipIos");
    if (/Safari/.test(ua) && !/Chrome|Chromium|Edg|Firefox|FxiOS|CriOS/.test(ua)) return t("ppPdfTipSafari");
    return t("ppPdfTipOther");
  }
  function restoreTitle() {
    if (savedTitle !== null) document.title = savedTitle;
    savedTitle = null;
  }

  const frame = () => /** @type {Promise<void>} */ (new Promise((r) => requestAnimationFrame(() => r())));

  function rel(el, base) {
    const r = el.getBoundingClientRect();
    return { top: r.top - base.top, bottom: r.bottom - base.top, left: r.left - base.left, right: r.right - base.left, width: r.width, height: r.height };
  }

  function pageNumberSelector() {
    try { return typeof composeUi !== "undefined" && composeUi.pageNumberSelector ? composeUi.pageNumberSelector() : ""; } catch (_) { return ""; }
  }

  // numery stron w nagłówku/stopce kartki: pola z pliku (PAGE, NUMPAGES…) i styl „page number” —
  // composeUi.stampPageNumbers; bez niego (sam podgląd) tylko styl znakowy
  function stampPageNumbers(part, page, total, sel, secPages) {
    if (!part) return;
    if (typeof composeUi !== "undefined" && composeUi.stampPageNumbers) { composeUi.stampPageNumbers(part, page, total, secPages, sel); return; }
    if (!sel) return;
    part.querySelectorAll("p").forEach((p) => {
      const spans = Array.from(p.querySelectorAll(sel));
      if (spans[0]) spans[0].textContent = String(page);
      if (spans[1]) spans[1].textContent = String(total);
    });
  }

  // Granice wierszy tabeli (do linii na podziale strony): góra wiersza i linia między nim a poprzednim —
  // szersza z „dół poprzedniego” / „góra tego” (pierwsza komórka; tak rozstrzyga też collapse).
  function tableRowEdges(table, base) {
    const side = (td, s) => {
      if (!td) return null;
      const cs = getComputedStyle(td);
      const w = parseFloat(cs[`border${s}Width`]) || 0;
      const st = cs[`border${s}Style`];
      return w && st !== "none" && st !== "hidden" ? { w, st, c: cs[`border${s}Color`] } : null;
    };
    const rows = [...table.rows];
    return rows.map((r, i) => {
      const a = side(rows[i - 1]?.cells[0], "Bottom"), b = side(r.cells[0], "Top");
      return { top: rel(r, base).top, line: a && b ? (a.w >= b.w ? a : b) : a || b };
    });
  }

  // Word dzieli tabelę na stronie i rysuje linię między wierszami PO OBU stronach podziału (dół strony
  // i góra następnej); u nas linia leżała tylko na jednej z nich. Kreska na krawędzi okna strony.
  function splitTableLine(sheet, b, cut, y, below) {
    const e = b.rows?.find((r) => Math.abs(r.top - cut) < 1.5);
    if (!e?.line) return;
    const d = document.createElement("div");
    d.className = "pp-split-line";
    d.setAttribute("aria-hidden", "true");
    Object.assign(d.style, { position: "absolute", left: `${b.box.left}px`, width: `${b.box.width}px`, top: `${below ? y : y - e.line.w}px`, borderTop: `${e.line.w}px ${e.line.st} ${e.line.c}`, pointerEvents: "none" });
    sheet.appendChild(d);
  }

  function placeAbs(el, box) {
    el.style.position = "absolute";
    el.style.top = `${box.top}px`;
    el.style.left = `${box.left}px`;
    el.style.width = `${box.width}px`;
    el.style.margin = "0";
    if (el.dataset?.dwbWrapMt != null) {
      delete el.dataset.dwbWrapMt;
      el.style.removeProperty("--dwb-wrap-mt");
    }
  }

  // Kartki ze zrenderowanego, niewidocznego dokumentu (host) i podziału na strony (sections).
  // Wersje nagłówka/stopki kartki (łatka 23: ukryte data-dwb-hf) — pomiar każdej: na chwilę zamiast
  // narysowanej. Stopka rośnie od dołu (jak w Wordzie) — jej dół zostaje tam, gdzie dół narysowanej.
  function hfVersions(sec, tag, base) {
    const shown = sec.querySelector(`:scope > ${tag}:not(.dwb-hf-alt)`);
    if (!shown) return null;
    const box = rel(shown, base);
    const out = { [shown.dataset.dwbHf || "default"]: { el: shown, box } };
    sec.querySelectorAll(`:scope > ${tag}.dwb-hf-alt`).forEach((alt) => {
      shown.style.display = "none";
      alt.style.display = "";
      // tabulatory ukrytej wersji liczone bez wymiarów — od nowa, gdy jest na kartce
      if (typeof layoutTabStops === "function") layoutTabStops(alt);
      const b = rel(alt, base);
      alt.style.display = "none";
      shown.style.display = "";
      if (tag === "footer") b.top = box.bottom - b.height;
      out[alt.dataset.dwbHf] = { el: alt, box: b };
    });
    return { shown: shown.dataset.dwbHf || "default", all: out };
  }
  // Która wersja na stronie: pierwsza strona sekcji — narysowana (docx-preview wybrał „first” przy
  // w:titlePg), dalsze — parzysta (gdy plik ma w:evenAndOddHeaders) albo domyślna; bez domyślnej po
  // „first” — nic (Word: pusta), w pozostałych przypadkach zostaje narysowana.
  function hfFor(V, j, pageNo, evenOdd) {
    if (!V) return null;
    if (j === 0) return V.all[V.shown];
    if (evenOdd && pageNo % 2 === 0 && V.all.even) return V.all.even;
    if (V.all.default) return V.all.default;
    return V.shown === "first" ? null : V.all[V.shown];
  }

  // Kolumny na kilku stronach: przerwa zestawu (column-span) w środku <article> psuje w WebKit położenie bloków
  // przed nią — strony wychodziły puste. Każdy zestaw dostaje własny <article>; margines wyrównuje różnicę wysokości
  // (WebKit inaczej kończy kolumny), żeby treść pod spodem została tam, gdzie policzono strony.
  function splitColumnSets(sec) {
    sec.querySelectorAll(":scope > article > .dwb-col-break").forEach((br) => {
      const article = br.parentElement;
      const was = article.getBoundingClientRect().height;
      const set = /** @type {HTMLElement} */ (article.cloneNode(false));
      set.style.margin = "0";
      set.style.paddingBottom = "0";
      while (article.firstChild !== br) set.appendChild(article.firstChild);
      br.remove();
      article.before(set);
      set.style.marginBottom = `${was - set.getBoundingClientRect().height - article.getBoundingClientRect().height}px`;
    });
  }

  // Granica stron, przy której linijki nachodzą na siebie: { start: początek następnej strony, end: koniec poprzedniej,
  // before, after: bloki, które mają być tylko na swojej stronie }. Cięcie po górze następnej linijki ucinało spód
  // ostatniej (przypisy: numer u góry linijki wystaje nad dół poprzedniego przypisu).
  function cutEdges(cut, blocks) {
    if (!cut.prev) return { start: cut.top, end: cut.top };
    const before = blocks.find((b) => b.el.contains(cut.prev));
    const after = blocks.find((b) => b.el.contains(cut.el));
    if (before && after && before !== after && before.box.bottom <= after.box.top + 1) return { start: cut.top, end: Math.ceil(cut.prevBottom), before, after };
    const mid = (cut.top + cut.prevBottom) / 2; // ten sam akapit: w połowie zakładki, tam nie ma już liter
    return { start: mid, end: mid };
  }

  function buildSheets(host, sections, evenOdd = false) {
    const zone = UNPRINTABLE_MM * PX_PER_MM;
    const plan = [];
    // 1) pomiary — przed przenoszeniem czegokolwiek
    sections.forEach((S) => {
      const sec = S.sec;
      splitColumnSets(sec);
      const base = sec.getBoundingClientRect();
      const secH = sec.offsetHeight;
      const headerV = hfVersions(sec, "header", base);
      const footerV = hfVersions(sec, "footer", base);
      const blocks = [];
      // wszystkie <article> kartki (sekcje ciągłe, np. fragment w 2 kolumnach) — bloki i tak stoją
      // bezwzględnie w zmierzonym miejscu, więc kolumny zostają, gdzie były
      sec.querySelectorAll(":scope > article").forEach((article) => [...article.children].forEach((el) => blocks.push({ el, holder: "article", box: rel(el, base), rows: el.tagName === "TABLE" ? tableRowEdges(el, base) : null })));
      // przypisy dolne na dole swoich stron (page-breaks.js: S.pageNotes) — nie płyną z treścią
      const footOl = S.pageNotes ? sec.querySelector(":scope > ol.dwb-notes-footnote") : null;
      sec.querySelectorAll(":scope > ol").forEach((ol, oi) => { if (ol !== footOl) [...ol.children].forEach((el) => blocks.push({ el, holder: oi, box: rel(el, base) })); });
      const cs = getComputedStyle(sec);
      const edges = S.cuts.map((c) => cutEdges(c, blocks));
      const starts = [S.contentTop, ...edges.map((e) => e.start)];
      // powtarzane wiersze nagłówka tabeli (page-breaks.js: cut.header) — miejsce tabeli zmierzone teraz
      const heads = [null, ...S.cuts.map((c) => c.header && { ...c.header, box: rel(c.header.table, base) })];
      // pola tekstowe (textboxes.js) — osobne warstwy w sekcji, nie bloki treści; jak w Wordzie stoją
      // na stronie akapitu kotwicy: względem akapitu przesuwają się z nim, względem strony/marginesu
      // zostają w swoim miejscu kartki. Poza oknem treści (pole na marginesie nie jest przycinane).
      /** @type {{ el: any, box: any, flow: boolean, page: number, art?: boolean }[]} */
      const boxes = [...sec.querySelectorAll(":scope > .dwb-tb")].map((el) => {
        const v = el.__tb?.v || {};
        const flow = /^(paragraph|line)$/.test(v.rel) || v.align == null && v.off == null;
        const at = el.__tbAnchor?.isConnected ? rel(el.__tbAnchor, base).top : 0;
        let page = 0;
        starts.forEach((s, j) => { if (s <= at + 1) page = j; });
        return { el, box: rel(el, base), flow, page };
      });
      // obrazy zakotwiczone do strony (docx-render-fixes.js: .dwb-page-anchor) — np. grafika z PDF
      // spod tekstu ze znacznikami cięcia; stoją w swoim miejscu kartki na stronie akapitu kotwicy.
      // Dawniej druk ich nie przenosił i znikały z wydruku (2026-11-08).
      const padT = parseFloat(cs.paddingTop) || 0;
      const padB = parseFloat(cs.paddingBottom) || 0;
      sec.querySelectorAll(":scope > .dwb-page-anchor").forEach((el) => {
        const at = el.__dwbAnchorP?.isConnected ? rel(el.__dwbAnchorP, base).top : 0;
        let page = 0;
        starts.forEach((s, j) => { if (s <= at + 1) page = j; });
        const box = rel(el, base);
        let pageY = el.__dwbPageY;
        if (pageY == null && el.dataset.dwbAnchor) {
          try {
            const d = JSON.parse(el.dataset.dwbAnchor);
            const img = el.querySelector("img, svg");
            const h = img ? img.getBoundingClientRect().height / (base.width / (sec.offsetWidth || 1) || 1) : box.height;
            const vF = d.vr === "page" ? [0, S.pageH]
              : d.vr === "margin" ? [padT, S.pageH - padB]
              : d.vr === "topMargin" ? [0, padT]
              : d.vr === "bottomMargin" ? [S.pageH - padB, S.pageH]
              : null;
            if (vF) {
              if (d.va === "bottom" || d.va === "outside") pageY = vF[1] - h;
              else if (d.va === "center") pageY = (vF[0] + vF[1] - h) / 2;
              else if (d.va === "top" || d.va === "inside") pageY = vF[0];
              else if (typeof cssLengthPx === "function" && d.vo != null) pageY = vF[0] + (cssLengthPx(d.vo) ?? 0);
            }
          } catch (_) { /* zostaje box.top */ }
        }
        boxes.push({ el, box: pageY != null ? { ...box, top: pageY } : box, flow: false, page, art: true });
      });
      // obrazy pływające względem strony/marginesu (.dwb-anchor-abs w <p>): przenosimy na kartkę
      // poza .pp-clip, żeby obraz przysunięty w margines nie był przycinany przy druku.
      const pageRelH = /^(page|margin|leftMargin|rightMargin|insideMargin|outsideMargin)$/;
      const pageRelV = /^(page|margin|topMargin|bottomMargin|insideMargin|outsideMargin)$/;
      sec.querySelectorAll(":scope > article .dwb-anchor-abs").forEach((el) => {
        if (el.closest("td, header, footer")) return;
        let d = null;
        try { if (el.dataset.dwbAnchor) d = JSON.parse(el.dataset.dwbAnchor); } catch (_) { return; }
        if (!d || !(pageRelH.test(d.hr || "") || pageRelV.test(d.vr || ""))) return;
        const p = el.closest("p");
        const box = rel(el, base);
        const flow = !pageRelV.test(d.vr || "");
        const at = flow ? box.top : (p ? rel(p, base).top : 0);
        let page = 0;
        starts.forEach((s, j) => { if (s <= at + 1) page = j; });
        const clone = el.cloneNode(true);
        el.style.display = "none";
        boxes.push({ el: clone, box: flow || el.__dwbPageY == null ? box : { ...box, top: el.__dwbPageY }, flow, page, art: true });
      });
      // Oblewanie (Przyległe jedno-/dwustronne i Góra/dół) jest już policzone per-akapit przez
      // layoutSectionWraps (każdy nachodzący <p> ma własne .dwb-anchor-wrap / .dwb-wrap-hole),
      // więc po placeAbs akapity na kartkach zachowują ten sam układ bez przenoszenia cudzych floatów.
      plan.push({
        S, sec, secH, blocks, heads, footOl, boxes,
        headerV, footerV,
        ols: [...sec.querySelectorAll(":scope > ol")],
        starts,
        edges,
        pad: { l: parseFloat(cs.paddingLeft) || 0, r: parseFloat(cs.paddingRight) || 0 },
      });
    });
    const total = plan.reduce((n, P) => n + P.starts.length, 0);
    const numSel = pageNumberSelector();
    // 2) kartki
    const sheets = [];
    const risky = [];
    const framed = []; // strony z ramką bliżej krawędzi, niż sięga drukarka
    let artBorder = false; // ramka artystyczna z pliku: nie rysujemy jej, więc nie ma jej na wydruku
    let pageNo = 0;
    plan.forEach((P) => {
      const { S, sec } = P;
      const moved = new Set();
      P.starts.forEach((ws, j) => {
        pageNo += 1;
        const we = j + 1 < P.starts.length ? P.starts[j + 1] : Infinity;
        const sheet = sec.cloneNode(false);
        sheet.classList.add("pp-sheet");
        sheet.removeAttribute("contenteditable");
        sheet.dataset.page = String(pageNo);
        sheet.style.height = `${S.pageH}px`;
        sheet.style.minHeight = `${S.pageH}px`;
        sheet.style.width = `${S.pageW}px`;
        // okno strony: treść od ws do we (pierwsza linijka następnej strony), na miejscu treści kartki
        const top = S.contentTop;
        const head = P.heads[j]; // strona zaczyna się w środku tabeli z nagłówkiem: najpierw jego kopia
        const headH = head ? head.h : 0;
        const clip = document.createElement("div");
        clip.className = "pp-clip";
        // z nagłówkiem okno strony zaczyna się pod nim (tabela to jeden blok — wiersze sprzed
        // granicy prześwitywałyby spod kopii nagłówka)
        clip.style.top = `${top + headH}px`;
        // w dół do pełnego piksela: blok następnej strony zaczyna się często w ułamku piksela — jego
        // górny skrawek (zdjęcie, linia tabeli) prześwitywał szarą kreską u dołu kartki
        clip.style.height = `${Math.max(0, (we === Infinity ? S.pageH - top - headH : Math.floor(P.edges[j].end - ws)))}px`;
        const shift = document.createElement("div");
        shift.className = "pp-shift";
        shift.style.top = `${-ws}px`;
        shift.style.width = `${S.pageW}px`;
        const art = sec.querySelector(":scope > article")?.cloneNode(false) || document.createElement("article");
        art.removeAttribute("style");
        shift.appendChild(art);
        const olClones = P.ols.map((ol) => { const c = ol.cloneNode(false); shift.appendChild(c); return c; });
        let near = false;
        P.blocks.forEach((b) => {
          if (b.box.bottom <= ws || b.box.top >= we || !b.box.height) return;
          if (b === P.edges[j]?.after || b === P.edges[j - 1]?.before) return;
          let el;
          if (!moved.has(b.el)) { el = b.el; moved.add(b.el); } else { el = b.el.cloneNode(true); el.classList.add("pp-dup"); }
          placeAbs(el, b.box);
          (b.holder === "article" ? art : olClones[b.holder]).appendChild(el);
          if (b.box.left < zone || b.box.right > S.pageW - zone) near = true;
        });
        clip.appendChild(shift);
        if (head) {
          // kopia tabeli z samymi wierszami nagłówka (kolumny i style z oryginału)
          const t = head.table.cloneNode(false);
          t.removeAttribute("id");
          t.classList.add("pp-dup", "pp-repeat-head");
          placeAbs(t, { top, left: head.box.left, width: head.box.width });
          const cols = head.table.querySelector(":scope > colgroup");
          if (cols) t.appendChild(cols.cloneNode(true));
          const body = document.createElement("tbody");
          head.rows.forEach((r) => body.appendChild(r.cloneNode(true)));
          t.appendChild(body);
          sheet.appendChild(t);
        }
        sheet.appendChild(clip);
        // tabela przecięta granicą strony: linia na dole tej kartki i (bez kopii nagłówka) u góry następnej
        const clipH = parseFloat(clip.style.height);
        P.blocks.forEach((b) => {
          if (!b.rows) return;
          if (we !== Infinity && b.box.top < we - 1 && b.box.bottom > we + 1) splitTableLine(sheet, b, we, top + headH + clipH, false);
          if (j > 0 && !head && b.box.top < ws - 1 && b.box.bottom > ws + 1) splitTableLine(sheet, b, ws, top, true);
        });
        if (P.boxes.length) sheet.style.isolation = "isolate";
        P.boxes.forEach((b) => {
          if (b.page !== j) return;
          const y = b.flow ? b.box.top - ws + top + headH : b.box.top;
          b.el.style.top = `${y}px`;
          b.el.style.left = `${b.box.left}px`;
          sheet.appendChild(b.el);
          if (!b.art && b.el.textContent.trim() && (b.box.left < zone || b.box.right > S.pageW - zone || y < zone || y + b.box.height > S.pageH - zone)) near = true;
        });
        const notes = P.footOl && S.pageNotes?.[j];
        if (notes?.length) {
          // przypisy tej strony przy dolnym marginesie (nad stopką, jak w Wordzie); numer z oryginału
          const ol = P.footOl.cloneNode(false);
          ol.classList.add("pp-page-notes");
          const all = [...P.footOl.children];
          const order = (li) => (Number(li.dataset.dwbNoteOrder) || 0) + 1;
          notes.forEach((id) => {
            const li = all.find((x) => x.dataset.dwbNote === id);
            if (!li) return;
            const c = li.cloneNode(true);
            if (li.classList.contains("dwb-note-native")) c.value = li.value || order(li); // numer z doc-notes.js: część przypisów stoi pod tekstem, poza tą listą
            // numer na początku przypisu: w Edycji wstawia go doc-notes.js (sup.note-mark), a wydruk
            // rysuje dokument od nowa i go nie miał — przypis na dole kartki był bez numeru.
            // Numer z odnośnika w treści (ten sam format: 1, i, *…), awaryjnie z kolejności.
            const p0 = c.querySelector("p");
            if (p0 && !c.querySelector("sup.note-mark") && !li.classList.contains("dwb-note-native") && !li.dataset.dwbNoteOwn) {
              const ref = P.footOl.parentElement?.querySelector(`sup[data-dwb-note="${CSS.escape(id)}"]`);
              const sup = document.createElement("sup");
              sup.className = "note-mark";
              sup.textContent = ref?.dataset.dwbNoteNum || ref?.textContent.trim() || String(order(li));
              p0.insertBefore(sup, p0.firstChild);
            }
            ol.appendChild(c);
          });
          ol.style.position = "absolute";
          ol.style.left = `${P.pad.l}px`;
          ol.style.right = `${P.pad.r}px`;
          ol.style.top = "auto";
          ol.style.bottom = `${S.bottomZone ?? S.padB}px`;
          ol.style.margin = "0";
          sheet.appendChild(ol);
        }
        const hv = hfFor(P.headerV, j, pageNo, evenOdd);
        if (hv) {
          const h = hv.el.cloneNode(true);
          h.style.display = "";
          h.classList.add("pp-hf");
          placeAbs(h, hv.box);
          stampPageNumbers(h, pageNo, total, numSel, P.starts.length);
          sheet.appendChild(h);
          if (hv.box.top < zone && h.textContent.trim()) near = true;
        }
        const fv = hfFor(P.footerV, j, pageNo, evenOdd);
        if (fv) {
          const fromBottom = P.secH - fv.box.top;
          const f = fv.el.cloneNode(true);
          f.style.display = "";
          f.classList.add("pp-hf");
          placeAbs(f, { ...fv.box, top: S.pageH - fromBottom });
          stampPageNumbers(f, pageNo, total, numSel, P.starts.length);
          sheet.appendChild(f);
          if (S.pageH - fromBottom + fv.box.height > S.pageH - zone && f.textContent.trim()) near = true;
        }
        if (S.padT < zone || S.padB < zone || P.pad.l < zone || P.pad.r < zone) near = true;
        // obramowanie strony (page-borders.js) — to samo położenie co w Edycji
        const border = S.frames?.[j] || null;
        if (border) {
          const text = dwbPageBreaks.frameText(S, !!hv, !!fv);
          const f = dwbPageBorders.frame(border, { top: 0, height: S.pageH, text });
          if (f) sheet.appendChild(f);
          if (dwbPageBorders.nearEdge(border, text, zone)) framed.push(pageNo);
          if (dwbPageBorders.hasArt(border)) artBorder = true;
        }
        const z = document.createElement("div");
        z.className = "pp-unprintable";
        z.style.borderWidth = `${zone}px`;
        z.style.setProperty("--pp-zone", `${zone}px`);
        z.setAttribute("aria-hidden", "true");
        sheet.appendChild(z);
        const lab = document.createElement("div");
        lab.className = "pp-page-label";
        lab.setAttribute("aria-hidden", "true");
        lab.textContent = t("ppPageOf", { n: pageNo, total });
        sheet.appendChild(lab);
        if (near) risky.push(pageNo);
        sheets.push({ sheet, w: S.pageW, h: S.pageH });
      });
    });
    return { sheets, risky, framed, artBorder, total };
  }

  function rangesText(nums) {
    const out = [];
    for (let i = 0; i < nums.length; i++) {
      let j = i;
      while (j + 1 < nums.length && nums[j + 1] === nums[j] + 1) j++;
      out.push(i === j ? String(nums[i]) : `${nums[i]}–${nums[j]}`);
      i = j;
    }
    return out.join(", ");
  }

  // @page: rozmiar kartek, bez marginesów przeglądarki (marginesy są w kartkach); kartki innego
  // rozmiaru (sekcja pozioma) — strony nazwane.
  function pageCss(sheets) {
    const sizes = [];
    const key = (s) => `${Math.round(s.w)}x${Math.round(s.h)}`;
    sheets.forEach((s) => { if (!sizes.includes(key(s))) sizes.push(key(s)); });
    const mm = (px) => `${(px / PX_PER_MM).toFixed(1)}mm`;
    let css = "";
    sizes.forEach((k, i) => {
      const [w, h] = k.split("x").map(Number);
      css += `${i === 0 ? "@page" : `@page pp${i}`} { size: ${mm(w)} ${mm(h)}; margin: 0; }\n`;
    });
    sheets.forEach((s) => { const i = sizes.indexOf(key(s)); if (i > 0) s.sheet.style.page = `pp${i}`; });
    return css;
  }

  function fitZoom() {
    const scroller = overlay?.querySelector(".pp-scroll");
    if (!scroller || !state) return 1;
    const maxW = Math.max(...state.sheets.map((s) => s.w));
    return Math.max(0.2, Math.min(1, (scroller.clientWidth - 32) / maxW));
  }

  function applyZoom() {
    if (!overlay || !state) return;
    if (state.fit) state.zoom = fitZoom();
    const pages = overlay.querySelector(".pp-pages");
    pages.style.setProperty("--pp-zoom", String(state.zoom));
    pages.style.setProperty("--pp-h", `${pages.offsetHeight}px`); // app.css: miejsce po pomniejszonych kartkach
    overlay.querySelector(".pp-zoom-val").textContent = `${Math.round(state.zoom * 100)}%`;
  }

  function close() {
    if (!overlay) return;
    restoreTitle();
    if (typeof revokePreviewBlobUrls === "function") revokePreviewBlobUrls(overlay);
    overlay.remove();
    overlay = null;
    state = null;
    const app = /** @type {HTMLElement | null} */ (document.querySelector(".app"));
    if (app) app.inert = appWasInert; // przed oddaniem fokusu
    document.getElementById("ppPageStyle")?.remove();
    document.body.classList.remove("pp-open");
    window.removeEventListener("resize", onResize);
    if (lastFocus?.isConnected) lastFocus.focus({ preventScroll: true });
  }
  function onResize() { if (state?.fit) applyZoom(); }

  let lastFocus = null;
  let appWasInert = false;
  function showOverlay(styles, result) {
    close();
    lastFocus = document.activeElement;
    overlay = document.createElement("div");
    overlay.className = "pp-overlay";
    overlay.setAttribute("role", "dialog");
    overlay.setAttribute("aria-modal", "true");
    overlay.setAttribute("aria-label", t("ppTitle"));
    overlay.innerHTML = `
      <div class="pp-bar">
        <button type="button" class="tb-btn pp-close" data-act="close"></button>
        <div class="pp-title"><strong></strong><span class="pp-count"></span></div>
        <div class="pp-zoom" role="group">
          <button type="button" class="tb-btn" data-act="out">−</button>
          <button type="button" class="tb-btn pp-zoom-val" data-act="fit"></button>
          <button type="button" class="tb-btn" data-act="in">+</button>
        </div>
        <button type="button" class="tb-btn pp-margins" data-act="margins"></button>
        <label class="pp-zone-toggle"><input type="checkbox" data-act="zone"><span></span></label>
        <button type="button" class="btn primary pp-print" data-act="print"></button>
      </div>
      <div class="pp-warn" hidden></div>
      <div class="pp-scroll" tabindex="0"><div class="doc-canvas pp-canvas"><div class="docx-preview-host pp-host"><div class="docx-wrapper pp-pages"></div></div></div></div>`;
    overlay.querySelector(".pp-close").textContent = `← ${t("ppClose")}`;
    overlay.querySelector(".pp-close").setAttribute("aria-label", t("ppClose"));
    overlay.querySelector(".pp-title strong").textContent = t("ppTitle");
    overlay.querySelector(".pp-count").textContent = t("ppPages", { n: fmtNum(result.total), w: countWord("pages", result.total) });
    overlay.querySelector('[data-act="out"]').setAttribute("aria-label", t("zoomOut"));
    overlay.querySelector('[data-act="in"]').setAttribute("aria-label", t("zoomIn"));
    overlay.querySelector('[data-act="fit"]').setAttribute("aria-label", t("zoomFit"));
    overlay.querySelector(".pp-zone-toggle span").textContent = t("ppZone");
    /** @type {HTMLElement} */ (overlay.querySelector(".pp-zone-toggle")).dataset.hint = "";
    /** @type {HTMLElement} */ (overlay.querySelector(".pp-zone-toggle")).dataset.hintPl = I18N.pl.ppZoneHint.replace("{mm}", "6,35");
    /** @type {HTMLElement} */ (overlay.querySelector(".pp-zone-toggle")).dataset.hintEn = I18N.en.ppZoneHint.replace("{mm}", "6.35");
    overlay.querySelector(".pp-print").textContent = t(pdfMode ? "ppSavePdf" : "ppPrint");
    if (pdfMode) {
      const tip = document.createElement("div");
      tip.className = "pp-tip";
      tip.setAttribute("role", "note");
      tip.textContent = pdfTip();
      overlay.querySelector(".pp-bar").after(tip);
    }
    overlay.querySelector(".pp-margins").textContent = t("ppMargins");
    const host = overlay.querySelector(".pp-host");
    // w tej samej kolejności co w źródle: wstawianie każdego na początek odwracało arkusze i domyślne
    // „.docx p { margin: 0 }” wygrywało z wcięciem listy (ta sama specyficzność) — punktory stopki
    // w podglądzie i druku stały na marginesie (podanie do dziekana)
    const first = host.firstChild;
    styles.forEach((s) => host.insertBefore(s, first));
    const pages = overlay.querySelector(".pp-pages");
    result.sheets.forEach((s) => pages.appendChild(s.sheet));
    if (result.risky.length || result.framed.length || result.artBorder) {
      const w = /** @type {HTMLElement | null} */ (overlay.querySelector(".pp-warn"));
      w.hidden = false;
      const mm = String(UNPRINTABLE_MM).replace(".", currentLang === "pl" ? "," : ".");
      const lines = [];
      if (result.risky.length) lines.push(t("ppWarn", { pages: rangesText(result.risky), mm }));
      if (result.framed.length) lines.push(t("ppWarnBorder", { pages: rangesText(result.framed), mm }));
      if (result.artBorder) lines.push(t("ppWarnArt"));
      w.replaceChildren(...lines.map((s) => { const d = document.createElement("div"); d.textContent = s; return d; }));
      if (result.risky.length || result.framed.length) {
        /** @type {HTMLInputElement} */ (overlay.querySelector('[data-act="zone"]')).checked = true;
        overlay.classList.add("pp-show-zone");
      }
    }
    const style = document.createElement("style");
    style.id = "ppPageStyle";
    style.textContent = `@media print {\n${pageCss(result.sheets)}}`;
    document.head.appendChild(style);
    state = { zoom: 1, fit: true, sheets: result.sheets, risky: result.risky };
    overlay.addEventListener("click", (e) => {
      if (/** @type {Element} */ (e.target).closest("a[href]")) e.preventDefault(); // link z dokumentu zastąpiłby całą aplikację
      const act = /** @type {HTMLElement | null} */ (/** @type {Element} */ (e.target).closest("[data-act]"))?.dataset.act;
      if (act === "close") close();
      else if (act === "print") print();
      else if (act === "margins" && typeof composeUi !== "undefined") {
        // marginesy jak w Wordzie przy drukowaniu — po zmianie kartki układają się od nowa
        composeUi.openPageSetup(/** @type {Element} */ (e.target).closest("[data-act]"), () => { if (overlay) open({ pdf: pdfMode }); });
      }
      else if (act === "fit") { state.fit = true; applyZoom(); }
      else if (act === "in" || act === "out") {
        state.fit = false;
        state.zoom = Math.max(0.25, Math.min(3, Math.round((state.zoom + (act === "in" ? 0.1 : -0.1)) * 10) / 10));
        applyZoom();
      }
    });
    overlay.querySelector('[data-act="zone"]').addEventListener("change", (e) => overlay.classList.toggle("pp-show-zone", /** @type {HTMLInputElement} */ (e.target).checked));
    document.body.appendChild(overlay);
    document.body.classList.add("pp-open");
    const app = /** @type {HTMLElement | null} */ (document.querySelector(".app"));
    if (app) { appWasInert = app.inert; app.inert = true; }
    window.addEventListener("resize", onResize);
    applyZoom();
    /** @type {HTMLElement} */ (overlay.querySelector(".pp-print")).focus({ preventScroll: true });
  }

  async function print() {
    if (!overlay) return;
    if (dwbPass.lock() && !(await dwbPass.okPlain())) return;
    if (!overlay) return;
    if (savedTitle === null) savedTitle = document.title;
    // nie exportBaseName(): export-panel.js ładuje się leniwie, a Ctrl/⌘+P działa i bez niego
    document.title = (currentFileName || "dokument").replace(/\.docx$/i, "") || "dokument";
    window.addEventListener("afterprint", restoreTitle, { once: true });
    try { window.print(); } catch (_) { toast(t("exportPrintFail"), "error"); }
  }

  const hiddenCanvas = () => {
    const src = document.createElement("div");
    src.className = "doc-canvas dwb-pp-src";
    src.setAttribute("aria-hidden", "true");
    return src;
  };
  // Niewidoczny render pliku ułożony w strony wydruku (src zdejmuje ten, kto woła)
  async function layoutPages(bytes, src) {
    document.body.appendChild(src);
    await renderDocxPreview(bytes, src, { pages: true, altHeaderFooter: true });
    await waitDocFontsSettled(src); // pomiary dopiero na właściwych krojach
    await frame();
    await frame();
    const host = /** @type {HTMLElement | null} */ (src.querySelector(".docx-preview-host"));
    if (!host) throw new Error("render");
    if (typeof relayoutSectionWrapsInHost === "function") relayoutSectionWrapsInHost(host);
    if (typeof dwbNotes !== "undefined") await dwbNotes.numberRender(host, bytes); // numery przypisów jak w Edycji
    if (typeof paintFormGlyphsForPrint === "function") await paintFormGlyphsForPrint(host, bytes); // ☐ starych pól wyboru
    // Przypisy dolne stoją na dole swoich stron (page-breaks.js: pageNotes) — ich lista na końcu
    // sekcji nie może spychać przypisów końcowych pod sobą (Word: końcowe zaraz za treścią).
    // Wyjęta z przepływu, z tą samą szerokością (wysokości przypisów dalej mierzalne).
    /** @type {NodeListOf<HTMLElement>} */ (host.querySelectorAll("section.docx > ol.dwb-notes-footnote")).forEach((ol) => {
      ol.style.width = `${ol.offsetWidth}px`;
      ol.style.position = "absolute";
    });
    // kartka docx-preview to kolumna flex z „margin-bottom: auto” na treści — przypisy końcowe
    // lądowały przy dole kartki; Word stawia je zaraz za tekstem (stopka zostaje na dole)
    /** @type {NodeListOf<HTMLElement>} */ (host.querySelectorAll("section.docx > ol.dwb-notes-endnote")).forEach((ol) => {
      const arts = ol.parentElement.querySelectorAll(":scope > article");
      if (arts.length) /** @type {HTMLElement} */ (arts[arts.length - 1]).style.marginBottom = "0";
      ol.style.marginBottom = "auto";
    });
    if (typeof wordJustifyBreaks === "function") wordJustifyBreaks(host); // słowo wciągane ściskaniem — granica Worda
    if (typeof relaxJustifyLastLines === "function") relaxJustifyLastLines(host); // ostatnia linijka wyjustowanego — zwykłe spacje (Word)
    let sections = await dwbPageBreaks.paginate(host, { includeNotes: true, splitRows: true });
    // W wielostronicowej sekcji obrazy zakotwiczone do strony (vr="page") z oblewaniem muszą znać
    // rzeczywisty początek swojej kartki (ws − contentTop), żeby opływanie i wyciągnięty obraz stały w tym samym miejscu.
    let rewrapPrint = false;
    if (typeof layoutSectionWraps === "function") {
      const pageRelV = /^(page|margin|topMargin|bottomMargin)$/;
      sections.forEach((S) => {
        if (!S.cuts.length) return;
        const hasPageRel = [...S.sec.querySelectorAll(".dwb-anchor-abs[data-dwb-anchor]")].some((el) => {
          try { return pageRelV.test(JSON.parse(el.dataset.dwbAnchor).vr || ""); } catch (_) { return false; }
        });
        if (!hasPageRel) return;
        const starts = [S.contentTop, ...S.cuts.map((c) => c.top)];
        layoutSectionWraps(S.sec, {
          preserveSelection: false,
          sheetForY: (y) => {
            let page = 0;
            starts.forEach((st, j) => { if (st <= y + 1) page = j; });
            return { top: starts[page] - S.contentTop, H: S.pageH, pt: S.padT, pb: S.padB };
          },
        });
        rewrapPrint = true;
      });
      if (rewrapPrint) sections = await dwbPageBreaks.paginate(host, { includeNotes: true, splitRows: true });
    }
    return { host, sections };
  }

  // Strona każdego przypisu dolnego na wydruku (page-breaks.js: numery w widokach bez stron).
  // null = zajęte (otwiera się podgląd albo trwa poprzednie liczenie, może dla starszej treści).
  let measuring = false;
  async function refPages() {
    if (building || measuring) return null;
    measuring = true;
    const src = hiddenCanvas();
    try {
      const { sections } = await layoutPages(await buildDocumentForSave(), src);
      return dwbPageBreaks.markRefPages(sections);
    } finally {
      if (typeof revokePreviewBlobUrls === "function") revokePreviewBlobUrls(src);
      src.remove();
      measuring = false;
    }
  }

  async function open(opts = {}) {
    if (!originalFileBytes) { toast(t("noFileToSave"), "error"); return; }
    if (currentFileType === "pdf" && window.dwbPdfViewer?.isActive?.()) {
      return window.dwbPdfViewer.print();
    }
    if (building) return;
    pdfMode = !!opts.pdf;
    building = true;
    const serial = dwbDocSerial;
    const lock = dwbPass.lock();
    setLoading(true, t("ppBuilding"));
    const src = hiddenCanvas();
    try {
      const tbText = typeof dwbTextbox !== "undefined" ? dwbTextbox.settle?.() : null; // Ctrl/⌘+P w trakcie pisania w polu tekstowym
      if (tbText) await tbText.catch(() => {});
      const bytes = await buildDocumentForSave();
      const { host, sections } = await layoutPages(bytes, src);
      // strony parzyste z własnym nagłówkiem/stopką tylko z tym ustawieniem pliku (jak Word)
      let evenOdd = false;
      try { evenOdd = /<w:evenAndOddHeaders(?![^>]*w:val="(0|false|off)")/.test(await (await loadDocxZipCached(bytes)).file("word/settings.xml")?.async("string") || ""); } catch (_) { /* bez ustawień */ }
      const result = buildSheets(host, sections, evenOdd);
      // Przeniesienie <style> buduje arkusz od nowa z TEKSTU — zmiany w CSSOM (zamienniki krojów z
      // rodzajem, krój pustych akapitów, kolejność stylów tabeli: docx-render-fixes.js) przepadały i
      // wydruk różnił się od podglądu („Zapotrzebowanie”: tabela w Calibri zamiast Arial).
      // Najpierw zapisujemy bieżące reguły z powrotem do tekstu.
      const styles = [...host.querySelectorAll(":scope > style")];
      styles.forEach((st) => {
        try { const rules = /** @type {HTMLStyleElement} */ (st).sheet?.cssRules; if (rules) st.textContent = [...rules].map((r) => r.cssText).join("\n"); } catch (_) { /* arkusz niedostępny — zostaje tekst */ }
      });
      if (lock && docMoved(serial)) return;
      showOverlay(styles, result);
      overlay.querySelector(".pp-host").dataset.dwbCss = host.dataset.dwbCss; // style pliku działają tylko pod swoim znacznikiem (docx-viewer.js)
      locked = !!(lock || dwbPass.lock());
      // odstęp domyślnych tabulatorów (list-numbering.js) — kartki stoją poza renderem, na którym go ustawiono
      overlay?.querySelector(".pp-host")?.style.setProperty("--dwb-tab-stop", getComputedStyle(host).getPropertyValue("--dwb-tab-stop"));
    } catch (err) {
      log(`Podgląd wydruku: ${err.message || err}`, "error");
      toast(t("ppFail"), "error", { details: err?.message });
    } finally {
      src.remove();
      setLoading(false);
      building = false;
    }
  }

  document.addEventListener("dwb:doc-replaced", () => { if (locked) close(); });

  // Pytanie nad podglądem („kopia bez hasła”): klawisze są jego
  const asking = () => !!document.querySelector("dialog.app-dialog[open]");

  // Esc zamyka podgląd — też gdy fokus wyszedł poza okno (np. po zamknięciu okna druku)
  document.addEventListener("keydown", (e) => {
    if (e.key !== "Escape" || !overlay || asking() || document.querySelector(".compose-pop")) return; // najpierw okienko marginesów
    e.preventDefault();
    e.stopPropagation();
    close();
  }, true);

  // Tab w kółko po podglądzie; w okienku marginesów (poza podglądem) działa zwyczajnie
  document.addEventListener("keydown", (e) => {
    if (e.key !== "Tab" || !overlay || asking() || document.querySelector(".compose-pop")) return;
    const at = document.activeElement;
    if (at === document.body || overlay.contains(at)) dwbTrapTab(e, overlay);
  }, true);

  // Ctrl/⌘+P = podgląd wydruku (jak Word: Plik → Drukuj); w podglądzie — od razu druk.
  document.addEventListener("keydown", (e) => {
    if (!(e.ctrlKey || e.metaKey) || e.altKey || e.shiftKey || e.code !== "KeyP") return;
    if (!originalFileBytes) return;
    e.preventDefault();
    if (!overlay) open(); else if (!asking()) print();
  }, true);

  document.getElementById("printPreviewMenuItem")?.addEventListener("click", () => open());

  return { open, close, print, refPages, isOpen: () => !!overlay, _state: () => state };
})();
