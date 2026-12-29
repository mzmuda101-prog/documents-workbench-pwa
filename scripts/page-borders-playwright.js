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
const MIXED = `<w:pgBorders w:zOrder="back" w:offsetFrom="page">${side("top", 'w:val="double" w:sz="12" w:space="20" w:color="c00000" w:themeColor="accent1"')}${side("left", 'w:val="dashed" w:sz="6" w:space="18" w:color="00B050"')}</w:pgBorders>`;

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
  const names = (n) => Object.keys(CASES).filter((k) => (CASES[k].plik || 1) === n);
  const [word1, word2, word3, alone] = await Promise.all([makeAll(names(1)), makeAll(names(2)), makeAll(names(3)), makeAll(["text-4-hf-nie-otaczaj"])]);
  const files = { word3: file("word3.docx", word3.bytes), alone: file("alone.docx", alone.bytes), word1: file("word1.docx", word1.bytes), word2: file("word2.docx", word2.bytes), sekcje: file("sekcje.docx", await sections()) };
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
    const ready = () => page.waitForFunction(() => document.querySelector(".pgb-ok") && document.activeElement === document.querySelector(".pgb-ok"), null, { timeout: 15000 }); // fokus dostaje dopiero ustawione okienko
    const shot = async (name) => { if (SHOTS) { fs.mkdirSync(SHOTS, { recursive: true }); await page.screenshot({ path: path.join(SHOTS, `${ENGINE}-${name}.png`) }); } };
    return { context, page, errors, boot, idle, load, save, sects, shot, apply, ready };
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
    const label = await page.getAttribute("#undoBtn", "aria-label");
    check("przycisk Cofnij mówi, co cofnie", /obramowanie strony/.test(label), label);
    await page.evaluate(() => dwbUndo.undo()); await idle();
    check("Cofnij zdejmuje ramkę z pliku i z ekranu", (await sects())[1] === before[1] && !(await framesOnScreen(page))[1]);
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
      check("walidator OOXML: 0 nowych błędów", !fresh.length && v.every((x) => x.ok === true), fresh.length ? fresh.slice(0, 4) : v.map((x) => x.error || x.errors));
    } else console.log("⚠️  bez .NET — walidator OOXML pominięty");
    await shot("sekcje");
    check("zapis: bez błędów w konsoli", !errors.length, errors);
    await context.close();
  };

  const views = async () => {
    const { context, page, errors, idle, load, sects, shot, apply, ready } = await open();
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
    await ready();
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
    // „Ukryj biały obszar”: linia w poprzek na szwie tylko tam, gdzie sąsiednia strona nie ma tej ramki
    await hidden(true);
    const edges = async (display) => {
      await page.evaluate((d) => applyDocumentEdit({ op: "pageBorders", scope: "all", index: 0, display: d, from: "page", sides: ["top", "left", "bottom", "right"], val: "single", sz: 18, space: 24, color: "C00000", shadow: true, keep: [] }), display);
      await idle();
      return page.evaluate(() => {
        const cuts = [...document.querySelectorAll("#docCanvas .dwb-page-break")].map((c) => parseFloat(c.style.top)), near = (y) => cuts.some((c) => Math.abs(c - y) < 1);
        return [...document.querySelectorAll("#docCanvas .dwb-page-frame")].map((f) => {
          const n = (k) => parseFloat(f.style[k]) || 0;
          return [n("borderTopWidth") > 0 ? near(n("top")) ? "szew" : "margines" : "bez", n("borderBottomWidth") > 0 ? near(n("top") + n("height")) ? "szew" : "margines" : "bez"].join("-");
        });
      });
    };
    const every = await edges("allPages");
    check("„Ukryj biały obszar”, ramka wszędzie: bez linii na szwach", every.length === plain.pages && every[0] === "margines-bez" && every.at(-1) === "bez-margines" && every.slice(1, -1).every((x) => x === "bez-bez"), every);
    const firstOnly = await edges("firstPage");
    await page.evaluate(() => document.querySelector("#docCanvas .dwb-page-break").scrollIntoView({ block: "center" }));
    await shot("szew-pierwsza");
    check("„Ukryj biały obszar”, tylko pierwsza strona: ramka domyka się na szwie", firstOnly.join() === "margines-szew", firstOnly);
    const others = await edges("notFirstPage");
    await shot("szew-oprocz");
    check("„Ukryj biały obszar”, oprócz pierwszej: góra na szwie po stronie 1, dalej bez linii, dół domknięty", others.length === plain.pages - 1 && others[0] === "szew-bez" && others.at(-1) === "bez-margines" && others.slice(1, -1).every((x) => x === "bez-bez"), others);
    await hidden(false);
    check("widoki: bez błędów w konsoli", !errors.length, errors);
    await context.close();
  };

  const dialog = async () => {
    const { context, page, errors, idle, load, sects, shot, apply, ready } = await open();
    // okienko: ponowne otwarcie pokazuje stan z pliku; OK bez zmian nie rusza pliku; ostrzeżenia
    await load(files.sekcje);
    const form = async (text) => {
      await page.evaluate((t) => { const p = [...document.querySelectorAll(".docx-preview-host article p")].find((x) => x.textContent === t); focusParagraphAtOffset(resolveParaIndex(p), 0); dwbRibbon.select("layout"); }, text);
      await page.click('.rb-panel:not([hidden]) [data-rb-act="ps:borders"]');
      await ready();
    };
    const look = () => page.evaluate(() => {
      const f = document.querySelector(".pgb-sheet .dwb-page-frame"), side = (k) => (f ? `${f.style[`border${k}Style`]} ${f.style[`border${k}Color`]}` : "");
      return { on: document.querySelector(".pgb-presets .is-on")?.dataset.preset || "", frame: !!f, top: side("Top"), left: side("Left"), color: [...document.querySelectorAll(".pgb-colors .is-current")].map((x) => x.dataset.val).join(),
        art: document.querySelector(".pgb-art:not([hidden])")?.textContent || "" };
    });
    const raw = await sects();
    await form("Pierwsza");
    const { art: note, ...first } = await look();
    check("ramka artystyczna: na starcie nic nie jest wybrane, a miniatura nie rysuje zwykłej linii", first.on === "" && !first.frame, first);
    await shot("artystyczna");
    await apply(false);
    check("ramka artystyczna: okienko o niej mówi, a Zastosuj bez zmian zostawia plik bez zmian", /zostaje w pliku/.test(note) && JSON.stringify(await sects()) === JSON.stringify(raw) && !(await page.evaluate(() => hasUnsavedChanges)), note);
    await form("Pierwsza");
    await page.click('.pgb-presets [data-preset="box"]');
    const { art: alarm, ...picked } = await look();
    check("ramka artystyczna: samo „Ramka” ją wybiera i pokazuje zwykłą linię", picked.on === "box" && picked.frame, picked);
    await apply();
    const replaced = await sects();
    check("zmiana ramki artystycznej: jasne ostrzeżenie, zamiana tylko w tej sekcji", /zniknie/.test(alarm) && (replaced[0].match(/w:val="single"/g) || []).length === 4 && !/apples/.test(replaced[0]) && replaced[1] === raw[1] && replaced[2] === raw[2], { alarm, replaced });
    await form("Trzecia");
    const shown = await page.evaluate(() => ({ val: document.querySelector(".pgb-val").value, sz: document.querySelector(".pgb-sz").value, space: document.querySelector(".pgb-space").value, sides: [...document.querySelectorAll("[data-side]:checked")].map((x) => x.dataset.side).join() }));
    check("okienko pokazuje ramkę z pliku", shown.val === "double" && shown.sz === "12" && shown.space === "20" && shown.sides === "top,left", shown);
    const mixed = await look();
    check("różne boki: miniatura rysuje każdy tak, jak jest w pliku", /^double rgb\(192, 0, 0\)/.test(mixed.top) && /^dashed rgb\(0, 176, 80\)/.test(mixed.left), mixed);
    check("kolor zapisany małymi literami: próbka jest zaznaczona", mixed.color === "C00000", mixed);
    await page.fill(".pgb-space", "4");
    check("4 pt od krawędzi strony: ostrzeżenie o drukarce", await page.isVisible(".pgb-warn"));
    await page.fill(".pgb-space", "99"); await page.selectOption(".pgb-from", "text");
    check("99 pt liczy się jako 31; „od tekstu” gasi ostrzeżenie", !(await page.isVisible(".pgb-warn")));
    // Zapisz / Nie zapisuj / Anuluj: prawdziwe pytanie, bez automatycznej odpowiedzi testów
    await page.evaluate(() => { window.__dwbAutoDialog = undefined; });
    const asked = async (leave) => {
      await leave();
      const q = await page.waitForSelector("dialog.app-dialog[open]", { timeout: 3000 }).then(() => true, () => false);
      if (q) await page.waitForFunction(() => !document.querySelector("dialog.app-dialog.is-fresh")); // świeże pytanie pomija kliknięcia (dwuklik)
      if (q) await page.locator("dialog.app-dialog[open] button", { hasText: "Nie zapisuj" }).click();
      await page.waitForFunction(() => !document.querySelector(".compose-pop-pgb, dialog.app-dialog[open]"));
      return q;
    };
    await asked(() => page.keyboard.press("Escape"));
    const esc = () => page.keyboard.press("Escape"), aside = () => page.mouse.click(300, 600);
    await form("Pierwsza");
    check("okienko bez zmian zamyka się bez pytania", !(await asked(esc)));
    await form("Pierwsza"); await page.click('.pgb-presets [data-preset="shadow"]');
    check("Ramka → Cień i Esc: aplikacja pyta o zapis", await asked(esc));
    await form("Pierwsza"); await page.click('.pgb-presets [data-preset="shadow"]');
    check("Ramka → Cień i klik obok: aplikacja pyta o zapis", await asked(aside));
    await form("Pierwsza"); await page.click('.pgb-presets [data-preset="shadow"]'); await apply(); await idle();
    await form("Pierwsza"); await page.click('.pgb-presets [data-preset="box"]');
    check("Cień → Ramka i Esc: aplikacja pyta o zapis", await asked(esc));
    // domyślny odstęp idzie za „liczony od”, wpisany zostaje
    const space = async (typed) => { await form("Druga"); if (typed) await page.fill(".pgb-space", typed); await page.selectOption(".pgb-from", "text"); const v = await page.inputValue(".pgb-space"); await asked(esc); return v; };
    check("„od tekstu”: domyślne 24 pt zmienia się na 4, wpisane 24 zostaje", await space("") === "4" && await space("24") === "24");
    // jedno miejsce: część „Rozmiar” nie powtarza przycisku ze wstążki
    await page.click('.rb-panel:not([hidden]) [data-rb-act="ps:size"]');
    await page.waitForSelector(".compose-pop [data-size]");
    await page.waitForFunction(() => !document.querySelector(".compose-pop [data-orient]"));
    check("Układ → Rozmiar bez „Obramowanie strony…”", !(await page.$(".compose-pop [data-pgb]")));
    await page.keyboard.press("Escape");
    // paleta poleceń
    await page.evaluate(() => document.getElementById("cmdPaletteBtn").click()); // w tekście Ctrl+K to link, jak w Wordzie
    await page.waitForSelector("#cmdPaletteInput"); await page.fill("#cmdPaletteInput", "obramowanie strony");
    await page.click('#cmdPaletteList [data-cp-id="page-borders"]');
    check("paleta poleceń otwiera okienko", await ready().then(() => true, () => false));
    await asked(esc);
    await page.evaluate(() => setLanguage("en"));
    await form("Druga");
    const names = await page.evaluate(() => [...document.querySelectorAll(".pgb-colors .color-swatch")].map((x) => `${x.getAttribute("aria-label")}|${x.dataset.hint}`));
    check("po angielsku także nazwy kolorów", names.join() === ["Automatic", "Blue", "Dark blue", "Red", "Green", "Gold", "Gray", "Light gray"].map((x) => `${x}|${x}`).join(), names);
    await asked(esc);
    await page.evaluate(() => setLanguage("pl"));

    // „nie otaczaj nagłówka / stopki” z settings.xml: różne zapisy tego samego i dwa odczyty naraz
    const settings = async (inner, ns = "w") => { const zip = await JSZip.loadAsync(word2.bytes); zip.file("word/settings.xml", `<?xml version="1.0"?><${ns}:settings xmlns:${ns}="http://schemas.openxmlformats.org/wordprocessingml/2006/main">${inner}</${ns}:settings>`); return zip.generateAsync({ type: "base64" }); };
    const variants = { "zwykły zapis": [await settings("<w:bordersDoNotSurroundHeader/>"), false], "prefiks x:": [await settings("<x:bordersDoNotSurroundHeader/>", "x"), false], "w:val='0'": [await settings("<w:bordersDoNotSurroundHeader w:val='0'/>"), true],
      'w:val="FALSE"': [await settings('<w:bordersDoNotSurroundHeader w:val="FALSE"/>'), true], "w komentarzu": [await settings("<!-- <w:bordersDoNotSurroundHeader/> -->"), true] };
    const read = await page.evaluate(async (list) => {
      const was = originalFileBytes, out = {};
      for (const [name, b64] of list) {
        originalFileBytes = Uint8Array.from(atob(b64), (c) => c.charCodeAt(0));
        out[name] = await Promise.all([dwbPageBreaks.prepare(), dwbPageBreaks.prepare()].map((p) => p.then(() => dwbPageBreaks.around().header)));
      }
      originalFileBytes = was;
      return out;
    }, Object.entries(variants).map(([k, [b]]) => [k, b]));
    const wrong = Object.entries(variants).filter(([k, [, want]]) => read[k].some((x) => x !== want)).map(([k]) => `${k}: ${read[k]}`);
    check("ustawienie „nie otaczaj nagłówka” w każdym zapisie, także przy dwóch odczytach naraz", !wrong.length, wrong);
    const hf = await page.evaluate(() => {
      const ns = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
      const at = (type, title, even) => composeSectionPageBorders(composeParse(`<w:document ${ns}><w:body><w:p/><w:sectPr><w:headerReference w:type="${type}" r:id="r1"/><w:pgMar w:header="500"/>${title}</w:sectPr></w:body></w:document>`), 0, even).header;
      return [at("default", "", false), at("first", "", false), at("first", "<w:titlePg/>", false), at("first", '<w:titlePg w:val="0"/>', false), at("even", "", false), at("even", "", true)];
    });
    check("nagłówek liczy się w okienku tylko wtedy, gdy jest na jakiejś stronie (pierwsza, parzyste)", JSON.stringify(hf) === "[500,null,500,null,null,500]", hf);
    check("okienko: bez błędów w konsoli", !errors.length, errors);
    await context.close();
  };

  const phone = async () => {
    for (const [name, w, h] of [["telefon", 390, 844], ["tablet", 820, 1180]]) {
      const { context, page, errors, idle, load, sects, shot, apply, ready } = await open({ viewport: { width: w, height: h }, hasTouch: true, ...(ENGINE === "webkit" ? { isMobile: true, deviceScaleFactor: 2 } : { isMobile: true }) });
      await load(files.alone);
      // prawdziwa droga: na telefonie arkusz kart paska, na tablecie karta Układ na wstążce
      const enter = async () => {
        await page.locator("#docCanvas article p").first().tap();
        if (name === "telefon") {
          await page.tap(".ph-tsw");
          await page.tap('.ph-chip[data-tab="layout"]');
          await page.tap('.ph-sheet-b [data-act="ps:borders"]');
        } else { await page.evaluate(() => dwbRibbon.select("layout")); await page.tap('.rb-panel:not([hidden]) [data-rb-act="ps:borders"]'); }
        await ready();
      };
      // plik „nie otaczaj nagłówka”, zanim ktokolwiek policzy strony: okienko w Widoku mobilnym samo zna to ustawienie
      await enter();
      await page.fill(".pgb-space", "31");
      check(`${name}: 31 pt od tekstu bez nagłówka — bez fałszywego ostrzeżenia o drukarce`, !(await page.isVisible(".pgb-warn")));
      await page.tap(".pgb-cancel");
      await load(files.word2);
      await enter();
      await page.tap('.pgb-presets [data-preset="shadow"]');
      const box = await page.evaluate(() => {
        const el = document.querySelector(".compose-pop-pgb"), r = el.getBoundingClientRect();
        const wide = [...el.querySelectorAll("*")].filter((x) => !x.closest(".pgb-prev") && x.getBoundingClientRect().right > r.right + 0.5).map((x) => x.className || x.tagName);
        const small = [...el.querySelectorAll("button, select, input[type=number], .compose-check")].map((x) => ({ x, b: x.getBoundingClientRect() })).filter(({ b }) => b.height < 43.9 || b.width < 43.9).map(({ x, b }) => `${x.className || x.dataset.preset} ${Math.round(b.width)}x${Math.round(b.height)}`);
        return { left: r.left, right: r.right, w: innerWidth, inner: el.scrollWidth - el.clientWidth, page: document.documentElement.scrollWidth - innerWidth, wide, small };
      });
      check(`${name}: okienko mieści się w szerokości, nic nie wystaje ani nie przewija się w bok`, box.left >= 0 && box.right <= box.w + 0.5 && box.inner <= 0 && box.page <= 0 && !box.wide.length, box);
      check(`${name}: cele dotykowe mają co najmniej 44 px`, !box.small.length, box.small);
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

  // części niezależne, każda we własnym oknie przeglądarki
  const parts = { "polozenie-1": () => geometry("word1", word1), "polozenie-2": () => geometry("word2", word2), "polozenie-3": () => geometry("word3", word3), zapis: writing, widoki: views, okienko: dialog, telefon: phone };
  const queue = Object.entries(parts).filter(([n]) => n.includes(only));
  const worker = async () => { for (let next = queue.shift(); next; next = queue.shift()) { const [n, f] = next; await f().catch((e) => check(`${n}: przerwane`, false, String(e.stack || e).slice(0, 700))); } };
  await Promise.all([worker(), worker()]); // dwa okna naraz: maszyna w CI ma 2 rdzenie
  await browser.close();
  fs.rmSync(TMP, { recursive: true, force: true });
  const bad = results.filter((r) => !r.ok);
  results.forEach((r) => console.log(`${r.ok ? "✅" : "❌"} ${r.name}${r.ok ? "" : ` — ${JSON.stringify(r.detail)}`}`));
  console.log(`\n${ENGINE}: ${results.length - bad.length}/${results.length}`);
  process.exit(bad.length ? 1 : 0);
}
run().catch((e) => { console.error(e); process.exit(1); });
