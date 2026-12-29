// page-borders-playwright.js — obramowanie strony (w:pgBorders): położenie ramek jak w Wordzie, okienko, zapis.
//
// Wzór: tools/word-oracle/expected-page-borders.json, czyli linie zmierzone w PDF z prawdziwego Worda dla tych samych
// plików (probe-page-borders.js). Pilnowane „to nie może się stać”:
//   ramka w innym miejscu niż w Wordzie albo inna w Edycji niż na wydruku; ramka na złej stronie; zniknięcie albo zmiana
//   ramki w sąsiedniej sekcji (też artystycznej); zła kolejność w w:sectPr; utrata nieruszanych atrybutów; zgubienie po
//   Cofnij / Ponów, w szkicu i po ponownym otwarciu; ramka w tekście dokumentu; okienko szersze niż telefon.
// ENGINE=webkit (Safari/iPad), SHOTS=folder — zrzuty, ONLY=słowo.

const fs = require("fs");
const os = require("os");
const path = require("path");
const pw = require("playwright");
const JSZip = require("jszip");
const { APP_URL } = require("./docx-test-helpers");
const ooxml = require("./ooxml-validate");
const { CASES, makeAll } = require("../tools/word-oracle/probe-page-borders");
const WORD = require("../tools/word-oracle/expected-page-borders.json");

const ENGINE = process.env.ENGINE === "webkit" ? "webkit" : "chromium";
const SHOTS = process.env.SHOTS || "";
const TMP = fs.mkdtempSync(path.join(os.tmpdir(), "dwb-pgb-"));
const SIDES = ["top", "bottom", "left", "right"];
const results = [];
const check = (name, ok, detail) => { results.push({ name, ok: !!ok, detail }); };

const side = (s, attrs) => `<w:${s} ${attrs}/>`;
const ART = `<w:pgBorders w:offsetFrom="page">${["top", "left", "bottom", "right"].map((s) => side(s, 'w:val="apples" w:sz="20" w:space="24" w:color="auto"')).join("")}</w:pgBorders>`;
const MIXED = `<w:pgBorders w:zOrder="back" w:offsetFrom="page">${side("top", 'w:val="double" w:sz="12" w:space="20" w:color="C00000" w:themeColor="accent1"')}${side("left", 'w:val="dashed" w:sz="6" w:space="18" w:color="00B050"')}</w:pgBorders>`;

// trzy sekcje: artystyczna, bez ramki, mieszana (każda na własnej stronie), pełny w:sectPr za ramką
async function sections() {
  const { bytes } = await makeAll(["page-24"]);
  const zip = await JSZip.loadAsync(bytes);
  const p = (t, inner = "") => `<w:p>${inner ? `<w:pPr>${inner}</w:pPr>` : ""}<w:r><w:t>${t}</w:t></w:r></w:p>`;
  const sect = (b) => `<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1417" w:right="1417" w:bottom="1417" w:left="1417" w:header="708" w:footer="708" w:gutter="0"/><w:paperSrc w:first="1"/>${b}<w:lnNumType w:countBy="5"/><w:pgNumType w:start="1"/><w:cols w:space="708"/><w:vAlign w:val="top"/><w:titlePg/><w:docGrid w:linePitch="360"/></w:sectPr>`;
  const xml = await zip.file("word/document.xml").async("string");
  zip.file("word/document.xml", xml.replace(/<w:body>[\s\S]*<\/w:body>/, () => `<w:body>${p("Pierwsza")}${p("koniec pierwszej", sect(ART))}${p("Druga")}${p("koniec drugiej", sect(""))}${p("Trzecia")}${p("koniec trzeciej")}${sect(MIXED)}</w:body>`));
  return zip.generateAsync({ type: "nodebuffer" });
}

async function run() {
  const only = process.env.ONLY || "";
  const file = (name, bytes) => { const f = path.join(TMP, name); fs.writeFileSync(f, bytes); return f; };
  const names = (n) => Object.keys(CASES).filter((k) => (CASES[k].plik === 2) === (n === 2));
  const word1 = await makeAll(names(1)), word2 = await makeAll(names(2));
  const files = { word1: file("word1.docx", word1.bytes), word2: file("word2.docx", word2.bytes), sekcje: file("sekcje.docx", await sections()) };
  const browser = await pw[ENGINE].launch({ headless: true });
  const open = async (opts = {}) => {
    const context = await browser.newContext({ serviceWorkers: "block", viewport: { width: 1400, height: 900 }, ...opts });
    await context.addInitScript(() => { sessionStorage.setItem("introPlayed", "true"); localStorage.setItem("dwb-panel-docked-open-v1", "0"); window.__dwbAutoDialog = "accept"; });
    const page = await context.newPage();
    const errors = [];
    page.on("pageerror", (e) => errors.push(e.message));
    const boot = async () => { await page.goto(APP_URL, { waitUntil: "load" }); await page.evaluate(() => document.getElementById("heroSplash")?.remove()); };
    await boot();
    const idle = async () => {
      await page.waitForFunction(() => document.getElementById("loadingOverlay")?.classList.contains("hidden") && document.querySelector(".docx-preview-host p") && !inlineLocksPending, null, { timeout: 30000 });
      await page.evaluate(async () => { await waitInlineStructuralIdle(); await dwbPageBreaks.compute(); });
    };
    const load = async (f, edit = true) => {
      await page.locator("#fileInput").setInputFiles(f);
      await page.waitForFunction((n) => currentFileName === n, path.basename(f), { timeout: 20000 });
      await idle();
      if (!edit) return;
      await page.evaluate(() => { if (readOnlyMode) { readModeEl.checked = false; readModeEl.dispatchEvent(new Event("change")); } });
      await page.waitForFunction(() => !readOnlyMode && document.querySelector(".docx-edit-root"), null, { timeout: 15000 });
      await idle();
    };
    const save = async () => Buffer.from(await page.evaluate(async () => { const b = await buildDocumentForSave(); let s = ""; for (let i = 0; i < b.length; i += 0x8000) s += String.fromCharCode(...b.subarray(i, i + 0x8000)); return btoa(s); }), "base64");
    const sects = async (bytes) => ((await (await JSZip.loadAsync(bytes || await save())).file("word/document.xml").async("string")).match(/<w:sectPr[\s\S]*?<\/w:sectPr>/g) || []);
    // Zastosuj: zmiana pliku rusza dopiero po zamknięciu okienka, więc czekamy na „niezapisane zmiany”
    const apply = async (dirty = true) => { await page.click(".pgb-ok"); if (dirty) await page.waitForFunction(() => hasUnsavedChanges, null, { timeout: 15000 }); else await page.waitForTimeout(300); await idle(); };
    const shot = async (name) => { if (SHOTS) { fs.mkdirSync(SHOTS, { recursive: true }); await page.screenshot({ path: path.join(SHOTS, `${ENGINE}-${name}.png`) }); } };
    return { context, page, errors, boot, idle, load, save, sects, shot, apply };
  };

  // Położenie ramek na kolejnych stronach w punktach od krawędzi kartki: [{ top, … } | null]
  const framesOnScreen = (page) => page.evaluate(() => {
    const GAP = 22, out = [];
    document.querySelectorAll("#docCanvas .docx-wrapper > section.docx").forEach((sec) => {
      const bands = [...sec.querySelectorAll(":scope > .dwb-page-gap-band")].map((b) => parseFloat(b.style.top));
      const pageH = parseFloat(sec.dataset.dwbPageH), frames = [...sec.querySelectorAll(":scope > .dwb-page-frame")];
      [0, ...bands.map((b) => b + GAP)].forEach((top, j) => {
        const f = frames.find((x) => parseFloat(x.style.top) >= top - 1 && parseFloat(x.style.top) < top + pageH);
        if (!f) { out.push(null); return; }
        const st = f.style, n = (k) => parseFloat(st[k]) || 0;
        out.push({ top: (n("top") - top) * 0.75, bottom: (top + pageH - n("top") - n("height")) * 0.75, left: n("left") * 0.75, right: n("right") * 0.75, w: { top: n("borderTopWidth") * 0.75, bottom: n("borderBottomWidth") * 0.75, left: n("borderLeftWidth") * 0.75, right: n("borderRightWidth") * 0.75 }, shadow: st.boxShadow });
      });
    });
    return out;
  });
  const framesInPrint = (page) => page.evaluate(() => [...document.querySelectorAll(".pp-pages > .pp-sheet")].map((sheet) => {
    const f = sheet.querySelector(":scope > .dwb-page-frame");
    if (!f) return null;
    const st = f.style, n = (k) => parseFloat(st[k]) || 0;
    return { top: n("top") * 0.75, bottom: (parseFloat(sheet.style.height) - n("top") - n("height")) * 0.75, left: n("left") * 0.75, right: n("right") * 0.75, w: { top: n("borderTopWidth") * 0.75, bottom: n("borderBottomWidth") * 0.75, left: n("borderLeftWidth") * 0.75, right: n("borderRightWidth") * 0.75 }, shadow: st.boxShadow };
  }));
  // Różnice od Worda: każda linia ma zaczynać się i kończyć tam, gdzie w PDF (tolerancja: krok obrazu z PDF;
  // cienka podwójna ma w przeglądarce najmniej 3 px, więc kończy się do 1 pt dalej)
  const versusWord = (got, pages) => {
    const bad = [];
    if (got.length !== pages.length) bad.push(`stron ${got.length}, w Wordzie ${pages.length}`);
    const nth = {};
    pages.forEach((name, i) => {
      const w = WORD[name][nth[name] = (nth[name] ?? -1) + 1], g = got[i];
      SIDES.forEach((s) => {
        const bands = w[s], has = g && g.w[s] > 0;
        if (!bands.length) { if (has) bad.push(`${name} s${nth[name] + 1} ${s}: u nas jest, w Wordzie nie ma`); return; }
        const from = bands[0][0], to = bands[bands.length - 1][1];
        if (!has) bad.push(`${name} s${nth[name] + 1} ${s}: brak, w Wordzie ${from}–${to}`);
        else if (Math.abs(g[s] - from) > 0.8 || Math.abs(g[s] + g.w[s] - to) > (/double-sz4/.test(name) ? 1.1 : 0.8)) bad.push(`${name} s${nth[name] + 1} ${s}: ${g[s].toFixed(2)}–${(g[s] + g.w[s]).toFixed(2)}, w Wordzie ${from}–${to}`);
      });
    });
    return bad;
  };
  const openPrint = async (page) => { await page.evaluate(() => dwbPrint.open()); await page.waitForSelector(".pp-sheet", { timeout: 30000 }); };

  const geometry = async (key, made) => {
    const { context, page, errors, load, shot } = await open();
    await load(files[key], false);
    const read = await framesOnScreen(page);
    check(`${key}: w Czytaniu ramki stoją jak w Wordzie`, !versusWord(read, made.pages).length, versusWord(read, made.pages).slice(0, 6));
    await load(files[key]);
    const edit = await framesOnScreen(page);
    check(`${key}: w Edycji ramki stoją jak w Wordzie`, !versusWord(edit, made.pages).length, versusWord(edit, made.pages).slice(0, 6));
    await openPrint(page);
    const print = await framesInPrint(page);
    check(`${key}: na wydruku ramki stoją jak w Wordzie`, !versusWord(print, made.pages).length, versusWord(print, made.pages).slice(0, 6));
    const far = edit.flatMap((e, i) => (!e !== !print[i] ? [i + 1] : e ? SIDES.filter((s) => Math.abs(e[s] - print[i][s]) > 0.4).map((s) => `s${i + 1} ${s} ${e[s]} / ${print[i][s]}`) : []));
    check(`${key}: Edycja = wydruk`, !far.length, far.slice(0, 6));
    if (key === "word1") {
      const warn = await page.evaluate(() => document.querySelector(".pp-warn:not([hidden])")?.textContent || "");
      const at = made.pages.indexOf("page-0") + 1;
      check("ramka przy samej krawędzi: ostrzeżenie nad podglądem podaje jej stronę", new RegExp(`Str\\. ${at}: obramowanie`).test(warn), warn);
    }
    const shades = made.pages.map((n, i) => [n, print[i]?.shadow || ""]).filter(([n, s]) => /^cien/.test(n) !== !!s);
    check(`${key}: cień tylko tam, gdzie w pliku`, !shades.length, shades);
    await shot(`${key}-druk`);
    check(`${key}: bez błędów w konsoli`, !errors.length, errors);
    await context.close();
  };

  const writing = async () => {
    const { context, page, errors, boot, idle, load, save, sects, shot } = await open();
    await load(files.sekcje);
    const before = await sects(fs.readFileSync(files.sekcje));
    const edit = (e) => page.evaluate((x) => applyDocumentEdit({ op: "pageBorders", ...x }), e).then(idle);
    const at = (text) => page.evaluate((t) => { const p = [...document.querySelectorAll(".docx-preview-host article p")].find((x) => x.textContent === t); return resolveParaIndex(p); }, text);
    const FULL = { display: "allPages", from: "page", sides: ["top", "left", "bottom", "right"], val: "single", sz: 8, space: 24, color: "1F5FBF", shadow: false, keep: [] };
    const text0 = await page.evaluate(() => document.querySelector(".docx-preview-host").innerText);
    await edit({ ...FULL, scope: "section", index: await at("Druga") });
    const s1 = await sects();
    check("zmiana w drugiej sekcji nie rusza sąsiednich (artystycznej i mieszanej)", s1[0] === before[0] && s1[2] === before[2], s1);
    const order = [...s1[1].matchAll(/<w:(\w+)\b/g)].map((m) => m[1]);
    check("w:pgBorders stoi między paperSrc a lnNumType, boki w kolejności top, left, bottom, right", order.join(" ").includes("paperSrc pgBorders top left bottom right lnNumType"), order);
    check("ramka nie dokłada nic do tekstu dokumentu", text0 === await page.evaluate(() => document.querySelector(".docx-preview-host").innerText));
    const label = await page.evaluate(() => document.getElementById("undoBtn")?.dataset.hintPl || document.getElementById("undoBtn")?.title || "");
    await page.evaluate(() => dwbUndo.undo()); await idle();
    check("Cofnij zdejmuje ramkę z pliku i z ekranu", (await sects())[1] === before[1] && !(await framesOnScreen(page))[1], label);
    await page.evaluate(() => dwbUndo.redo()); await idle();
    check("Ponów przywraca ramkę w pliku i na ekranie", (await sects())[1] === s1[1] && !!(await framesOnScreen(page))[1]);

    await edit({ ...FULL, color: "2F5496", from: "page", sides: ["top", "left"], scope: "section", index: await at("Trzecia"), keep: ["val", "sz", "space", "shadow"] });
    const s3 = (await sects())[2];
    check("zmiana samego koloru: styl, grubość i odstęp każdego boku oraz w:zOrder zostają", /w:zOrder="back"/.test(s3) && /<w:top [^>]*w:val="double"[^>]*w:sz="12"[^>]*w:space="20"/.test(s3) && /<w:left [^>]*w:val="dashed"[^>]*w:sz="6"[^>]*w:space="18"/.test(s3) && (s3.match(/w:color="2F5496"/g) || []).length === 2 && !/themeColor/.test(s3), s3);

    // odzyskanie szkicu po zamknięciu karty bez zapisu
    await page.evaluate(() => dwbDrafts.saveImmediately());
    const want = await sects();
    await boot();
    const back = await page.evaluate(async () => { const r = await dwbDrafts.recoverable(); if (!r.length) return "brak szkicu"; await dwbDrafts.restore(r[0].id); return ""; });
    await idle();
    check("szkic po ponownym otwarciu apki ma te same ramki", !back && JSON.stringify(await sects()) === JSON.stringify(want), back);
    check("ramki ze szkicu są na ekranie", !!(await framesOnScreen(page))[1] && !!(await framesOnScreen(page))[2]);

    const out = path.join(TMP, "zapisany.docx");
    fs.writeFileSync(out, await save());
    await load(out);
    check("zapis i ponowne otwarcie: te same ramki", JSON.stringify(await sects()) === JSON.stringify(want) && !!(await framesOnScreen(page))[1]);
    await openPrint(page);
    check("ramka artystyczna: podgląd wydruku mówi, że jej nie rysuje", /artystyczn/.test(await page.evaluate(() => document.querySelector(".pp-warn:not([hidden])")?.textContent || "")));
    await page.keyboard.press("Escape");

    await edit({ ...FULL, scope: "all", index: 0, display: "firstPage", shadow: true });
    const all = await sects();
    fs.writeFileSync(path.join(TMP, "wszystkie.docx"), await save());
    check("„Cały dokument” zmienia wszystkie sekcje, także artystyczną", all.length === 3 && all.every((s) => /w:display="firstPage"/.test(s) && (s.match(/w:shadow="1"/g) || []).length === 4 && !/apples/.test(s)), all);
    await edit({ ...FULL, scope: "all", index: 0, sides: [] });
    check("„Brak” usuwa w:pgBorders ze wszystkich sekcji i ramki z ekranu", !(await sects()).some((s) => /pgBorders/.test(s)) && !(await framesOnScreen(page)).some(Boolean));
    if (ooxml.available()) {
      const v = ooxml.validate([files.sekcje, out, path.join(TMP, "wszystkie.docx")]);
      const fresh = v.slice(1).flatMap((x) => ooxml.newErrors(v[0], x));
      check("walidator OOXML: 0 nowych błędów", !fresh.length && v[1].ok !== undefined, fresh.slice(0, 4));
    } else console.log("⚠️  bez .NET — walidator OOXML pominięty");
    await shot("sekcje");
    check("zapis: bez błędów w konsoli", !errors.length, errors);
    await context.close();
  };

  const views = async () => {
    const { context, page, errors, idle, load, sects, shot, apply } = await open();
    await load(files.word1);
    const hidden = async (on) => { await page.evaluate((v) => dwbPageBreaks.setGaps(!v), on); await idle(); };
    await hidden(true);
    const seams = await page.evaluate(() => {
      const sec = [...document.querySelectorAll("#docCanvas section.docx")].find((s) => s.querySelectorAll(":scope > .dwb-page-frame").length);
      const all = [...document.querySelectorAll("#docCanvas section.docx")].map((s) => s.querySelectorAll(":scope > .dwb-page-frame").length);
      return { all: all.reduce((a, b) => a + b, 0), inside: [...document.querySelectorAll(".dwb-page-frame")].every((f) => f.offsetTop >= 0 && f.offsetTop + f.offsetHeight <= f.parentElement.offsetHeight + 1), first: !!sec };
    });
    check("„Ukryj biały obszar”: ramki zostają i nie wychodzą poza kartkę", seams.all > 20 && seams.inside, seams);
    await hidden(false);
    const again = await framesOnScreen(page);
    check("po powrocie białego obszaru ramki znów jak w Wordzie", !versusWord(again, word1.pages).length, versusWord(again, word1.pages).slice(0, 4));

    // długi tekst w jednej sekcji: ramka na każdej stronie, tekst i liczba stron bez zmian
    await page.evaluate(() => loadSampleDocument("przewodnik")); await idle();
    await page.evaluate(() => { if (readOnlyMode) { readModeEl.checked = false; readModeEl.dispatchEvent(new Event("change")); } });
    await page.waitForFunction(() => !readOnlyMode && document.querySelector(".docx-edit-root")); await idle();
    const layout = () => page.evaluate(() => ({ pages: document.querySelectorAll("#docCanvas .dwb-page-gap-band").length + document.querySelectorAll("#docCanvas section.docx").length, frames: document.querySelectorAll("#docCanvas .dwb-page-frame").length, h: [...document.querySelectorAll("#docCanvas section.docx")].map((s) => s.offsetHeight).join() }));
    const plain = await layout();
    check("dokument bez ramek: nic nie jest rysowane", plain.frames === 0, plain);
    await page.evaluate(() => { focusParagraphAtOffset(1, 0); dwbRibbon.select("layout"); });
    await page.click('.rb-panel:not([hidden]) [data-rb-act="ps:borders"]');
    await page.waitForSelector(".pgb-ok");
    await page.click('.pgb-presets [data-preset="shadow"]');
    await page.selectOption(".pgb-sz", "18");
    await page.click('.pgb-colors [data-val="C00000"]');
    await shot("okienko");
    const scopes = await page.evaluate(() => [...document.querySelectorAll(".pgb-scope option")].map((o) => o.value));
    await page.selectOption(".pgb-scope", "all");
    await apply();
    const framed = await layout();
    check("okienko na wstążce: ramka na każdej stronie, układ i liczba stron bez zmian", framed.frames === plain.pages && framed.pages === plain.pages && framed.h === plain.h, { plain, framed, scopes });
    const xml = await sects();
    check("okienko zapisuje wybrane ustawienia", xml.every((s) => /w:offsetFrom="page"/.test(s) && (s.match(/w:val="single" w:sz="18" w:space="24" w:color="C00000" w:shadow="1"/g) || []).length === 4), xml);
    await shot("edycja");
    await openPrint(page);
    await shot("druk");
    check("wydruk: ramka na każdej kartce", (await framesInPrint(page)).every(Boolean));
    if (ENGINE === "chromium") {
      const pdf = await page.pdf({ preferCSSPageSize: true, printBackground: true });
      const n = await page.evaluate(() => document.querySelectorAll(".pp-sheet").length);
      check("PDF ma tyle stron co podgląd", (pdf.toString("latin1").match(/\/Type\s*\/Page\b/g) || []).length === n, n);
      if (SHOTS) fs.writeFileSync(path.join(SHOTS, "wydruk.pdf"), pdf);
    }
    await page.keyboard.press("Escape");

    // okienko: ponowne otwarcie pokazuje stan z pliku; OK bez zmian nie rusza pliku; ostrzeżenia
    await load(files.sekcje);
    const form = async (text) => {
      await page.evaluate((t) => { const p = [...document.querySelectorAll(".docx-preview-host article p")].find((x) => x.textContent === t); focusParagraphAtOffset(resolveParaIndex(p), 0); dwbRibbon.select("layout"); }, text);
      await page.click('.rb-panel:not([hidden]) [data-rb-act="ps:borders"]');
      await page.waitForSelector(".pgb-ok");
    };
    const raw = await sects();
    await form("Pierwsza");
    const note = await page.textContent(".pgb-art:not([hidden])");
    await apply(false);
    check("ramka artystyczna: okienko o niej mówi, a Zastosuj bez zmian zostawia plik bez zmian", /zostaje w pliku/.test(note) && JSON.stringify(await sects()) === JSON.stringify(raw) && !(await page.evaluate(() => hasUnsavedChanges)), note);
    await form("Pierwsza");
    await page.click('.pgb-presets [data-preset="box"]');
    await page.selectOption(".pgb-val", "double");
    const alarm = await page.textContent(".pgb-art:not([hidden])");
    await apply();
    const replaced = await sects();
    check("zmiana ramki artystycznej: jasne ostrzeżenie, zamiana tylko w tej sekcji", /zniknie/.test(alarm) && /w:val="double"/.test(replaced[0]) && !/apples/.test(replaced[0]) && replaced[1] === raw[1] && replaced[2] === raw[2], { alarm, replaced });
    await form("Trzecia");
    const shown = await page.evaluate(() => ({ val: document.querySelector(".pgb-val").value, sz: document.querySelector(".pgb-sz").value, space: document.querySelector(".pgb-space").value, sides: [...document.querySelectorAll("[data-side]:checked")].map((x) => x.dataset.side).join() }));
    check("okienko pokazuje ramkę z pliku", shown.val === "double" && shown.sz === "12" && shown.space === "20" && shown.sides === "top,left", shown);
    await page.fill(".pgb-space", "4");
    check("4 pt od krawędzi strony: ostrzeżenie o drukarce", await page.isVisible(".pgb-warn"));
    await page.fill(".pgb-space", "99"); await page.selectOption(".pgb-from", "text");
    check("99 pt liczy się jako 31; „od tekstu” gasi ostrzeżenie", !(await page.isVisible(".pgb-warn")));
    await page.keyboard.press("Escape");
    check("okienko: bez błędów w konsoli", !errors.length, errors);
    await context.close();
  };

  const phone = async () => {
    for (const [name, w, h] of [["telefon", 390, 844], ["tablet", 820, 1180]]) {
      const { context, page, errors, idle, load, sects, shot, apply } = await open({ viewport: { width: w, height: h }, hasTouch: true, ...(ENGINE === "webkit" ? { isMobile: true, deviceScaleFactor: 2 } : { isMobile: true }) });
      await load(files.word2);
      await page.evaluate(() => { focusParagraphAtOffset(0, 0); composeUi.openPageSetupPart(null, "borders"); });
      await page.waitForSelector(".pgb-ok");
      await page.click('.pgb-presets [data-preset="shadow"]');
      await page.waitForTimeout(250);
      const box = await page.evaluate(() => {
        const el = document.querySelector(".compose-pop-pgb"), r = el.getBoundingClientRect();
        const wide = [...el.querySelectorAll("*")].filter((x) => !x.closest(".pgb-prev") && x.getBoundingClientRect().right > r.right + 0.5).map((x) => x.className || x.tagName);
        const small = [...el.querySelectorAll("button:not(.color-swatch), select, input[type=number], .compose-check")].filter((x) => x.getBoundingClientRect().height < 32).map((x) => `${x.className || x.dataset.preset} ${Math.round(x.getBoundingClientRect().height)}`);
        return { left: r.left, right: r.right, w: innerWidth, inner: el.scrollWidth - el.clientWidth, page: document.documentElement.scrollWidth - innerWidth, wide, small };
      });
      check(`${name}: okienko mieści się w szerokości, nic nie wystaje ani nie przewija się w bok`, box.left >= 0 && box.right <= box.w + 0.5 && box.inner <= 0 && box.page <= 0 && !box.wide.length, box);
      check(`${name}: cele dotykowe mają co najmniej 32 px`, !box.small.length, box.small);
      await shot(`${name}-okienko`);
      await apply();
      check(`${name}: ustawienie trafia do pliku`, /w:shadow="1"/.test((await sects())[0]));
      const st = await page.evaluate(() => ({ reflow: shouldUseMobileReflow(), toast: [...document.querySelectorAll(".toast")].map((x) => x.textContent).join(" | "), frames: [...document.querySelectorAll("#docCanvas .dwb-page-frame")].filter((x) => x.offsetHeight).length, scroll: document.documentElement.scrollWidth - innerWidth }));
      check(`${name}: ${st.reflow ? "podpowiedź, gdzie widać ramkę" : "ramka od razu na kartce"}, strona nie przewija się w bok`, (st.reflow ? /podglądzie wydruku/.test(st.toast) && !st.frames : st.frames > 0) && st.scroll <= 0, st);
      await shot(`${name}-po`);
      await openPrint(page);
      check(`${name}: podgląd wydruku ma ramkę na pierwszej kartce`, !!(await framesInPrint(page))[0]);
      await shot(`${name}-druk`);
      check(`${name}: bez błędów w konsoli`, !errors.length, errors);
      await context.close();
    }
  };

  // części niezależne, każda we własnym oknie przeglądarki — naraz
  const parts = { "polozenie-1": () => geometry("word1", word1), "polozenie-2": () => geometry("word2", word2), zapis: writing, widoki: views, telefon: phone };
  await Promise.all(Object.entries(parts).filter(([n]) => n.includes(only)).map(([n, f]) => f().catch((e) => check(`${n}: przerwane`, false, String(e.message || e).slice(0, 500)))));
  await browser.close();
  fs.rmSync(TMP, { recursive: true, force: true });
  const bad = results.filter((r) => !r.ok);
  results.forEach((r) => console.log(`${r.ok ? "✅" : "❌"} ${r.name}${r.ok ? "" : ` — ${JSON.stringify(r.detail)}`}`));
  console.log(`\n${ENGINE}: ${results.length - bad.length}/${results.length}`);
  process.exit(bad.length ? 1 : 0);
}
run().catch((e) => { console.error(e); process.exit(1); });
