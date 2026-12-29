// okienka-playwright.js — wpisany tekst nie ginie z okienek: link i komentarz zostają przy swoim miejscu po obrocie,
// zmianie rozmiaru okna, klawiaturze ekranowej i przewinięciu; kliknięcie obok okienka nagłówka i stopki, linku
// albo komentarza pyta o zapis; tak samo każdy inny formularz (też Esc), a stuknięcie obok na telefonie tylko zamyka. Do tego: „Plik” zamknięty od razu po otwarciu znika, a linki w ciemnym motywie mają kolor z jasnego.
//   ENGINE=webkit — Safari; FORM=wyrażenie — wybrane formularze z części „formularze”; ONLY=wcisniecie|rozmiar|obok|tekst|formularze|okna|stukniecie|podwojne|ipad|wstecz|zastapienie|wartosci|pole|plik|link — jedna część; OUT=folder — zrzuty.
const fs = require("fs");
const os = require("os");
const path = require("path");
const { createTestPage, bootApp, loadDocxFile, assertNoErrors } = require("./docx-test-helpers");
const { buildDocx } = require("../tools/word-oracle/build-docx");

const ENGINE = process.env.ENGINE === "webkit" ? "webkit" : "chromium";
const OUT = process.env.OUT || "";
const FILE = path.join(os.tmpdir(), `okienka-${ENGINE}-${process.pid}.docx`);
let failed = 0;
const check = (name, ok, detail) => {
  if (!ok) failed++;
  console.log(ok ? "PASS" : "FAIL", name, ok ? "" : `— ${JSON.stringify(detail)}`);
};
const shot = async (page, name) => { if (OUT) await page.screenshot({ path: path.join(OUT, `${name}-${ENGINE}.png`) }); };

const idle = (page) => page.waitForFunction(() => document.getElementById("loadingOverlay")?.classList.contains("hidden")
  && !inlineLocksPending && !inlineStructuralPending && !typingHeld() && !dwbUndo.isBusy(), null, { timeout: 20000 });
async function start(viewport, context) {
  const t = await createTestPage(viewport, { engine: ENGINE, context });
  await bootApp(t.page);
  await loadDocxFile(t.page, FILE);
  await t.page.evaluate(() => appFrame.setReadOnly(false));
  await t.page.waitForSelector(".docx-edit-root .docx-editable-p");
  await idle(t.page);
  return t;
}
// pytanie otwarte stuknięciem przez pół sekundy nie przyjmuje kliknięć (is-fresh)
const ready = (page) => page.waitForFunction(() => !document.querySelector("dialog.app-dialog.is-fresh"));
const frames = (page) => page.evaluate(() => new Promise((r) => { requestAnimationFrame(() => requestAnimationFrame(r)); }));
// zaznaczenie słowa „ważne” w akapicie n i okienko otwarte jak z menu kontekstowego
const openForm = async (page, kind, n) => {
  await page.evaluate((n) => document.querySelectorAll(".docx-editable-p")[n].scrollIntoView({ block: "center" }), n);
  await frames(page);
  await page.evaluate(([kind, n]) => {
    const p = document.querySelectorAll(".docx-editable-p")[n];
    /** @type {any} */ (p.closest(".docx-edit-root")).focus({ preventScroll: true });
    const r = formDomRange(p, 0, 5);
    const s = getSelection(); s.removeAllRanges(); s.addRange(r);
    document.dispatchEvent(new Event("selectionchange"));
    kind === "link" ? composeUi.openLinkForm() : composeUi.openCommentForm(document.createElement("button"));
  }, [kind, n]);
  await page.waitForSelector(".compose-pop-form");
};
// miejsce na kartce poza okienkiem; dopiero gdy ono stoi: przez pierwsze 150 ms rośnie i stuknięcie „obok” trafiało w środek
const clickOutside = async (page, touch) => {
  const p = await (await page.waitForFunction(() => {
    const el = document.querySelector(".compose-pop-form");
    if (!el || el.getAnimations().some((a) => a.playState !== "finished")) return null;
    const v = docViewportEl.getBoundingClientRect(), r = el.getBoundingClientRect();
    return { x: v.left + v.width / 2, y: r.bottom + 20 < Math.min(v.bottom, innerHeight) ? r.bottom + 12 : r.top - 12 };
  })).jsonValue();
  await (touch ? page.touchscreen.tap(p.x, p.y) : page.mouse.click(p.x, p.y));
};
const FIELD = { link: ".compose-pop-link .lf-url", komentarz: ".compose-pop-comment .cf-rich" };
const state = (page, sel, n) => page.evaluate(([sel, n]) => {
  const f = /** @type {any} */ (document.querySelector(sel));
  if (!f) return null;
  const r = f.closest(".compose-pop").getBoundingClientRect();
  const w = formDomRange(document.querySelectorAll(".docx-editable-p")[n], 0, 5).getBoundingClientRect();
  return { text: f.value ?? f.textContent, focus: document.activeElement === f, inside: r.left >= 0 && r.top >= 0 && r.right <= innerWidth && r.bottom <= innerHeight,
    gap: Math.round(Math.max(r.top - w.bottom, w.top - r.bottom)), pop: [r.left, r.top, r.right, r.bottom].map(Math.round), word: [w.left, w.top, w.right, w.bottom].map(Math.round), win: [innerWidth, innerHeight] };
}, [sel, n]);

// okienko niższe niż jego treść, przewinięte: wciśnięcie pola daje mu fokus, a okienko nie może się wtedy przesunąć pod kursorem
async function wcisniecie() {
  const { browser, page, errors } = await start({ width: 390, height: 320 });
  const wait = (ms) => page.evaluate((ms) => new Promise((r) => { setTimeout(r, ms); }), ms);
  // okienko dosuwa pole z fokusem dwa razy: w następnej klatce i po 280 ms
  const early = await page.evaluate(async () => {
    const frame = () => new Promise((r) => { requestAnimationFrame(r); });
    getSelection().collapse(document.querySelector(".docx-editable-p").firstChild, 0);
    composeUi.openFontForm(document.getElementById("phModeBtn"));
    await frame(); await frame();
    const el = document.querySelector(".compose-pop-form");
    el.scrollTop = 150;
    const set = el.scrollTop;
    await new Promise((r) => { setTimeout(r, 500); });
    return { set, now: el.scrollTop };
  });
  check("okienko przewinięte zaraz po otwarciu zostaje tam, gdzie je przewinięto", early.set > 100 && early.now === early.set, early);
  const at = await page.evaluate(() => {
    const el = document.querySelector(".compose-pop-form"), box = el.querySelector(".ff-caps");
    el.scrollTop += box.getBoundingClientRect().top - el.getBoundingClientRect().top + box.offsetHeight / 2; // pole do połowy schowane u góry
    const r = box.getBoundingClientRect(), p = el.getBoundingClientRect(), x = r.left + r.width / 2, y = (p.top + r.bottom) / 2;
    return { x, y, cut: r.top < p.top && r.bottom > p.top, hit: document.elementFromPoint(x, y)?.className, scroll: el.scrollTop };
  });
  await page.mouse.move(at.x, at.y);
  await page.mouse.down();
  await wait(400); // ręka trzyma przycisk dłużej niż oba dosunięcia
  const held = await page.evaluate(() => document.querySelector(".compose-pop-form").scrollTop);
  await page.mouse.up();
  const on = await page.evaluate(() => document.querySelector(".compose-pop-form .ff-caps").checked);
  check("wciśnięte pole nie ucieka spod kursora i kliknięcie działa", at.cut && at.hit === "ff-caps" && held === at.scroll && on, { at, held, on });
  if (ENGINE === "chromium") { // Safari nie daje fokusu klikniętemu polu wyboru, więc nie ma czego dosuwać
    const moved = await page.waitForFunction((was) => document.querySelector(".compose-pop-form").scrollTop < was, at.scroll, { timeout: 4000 }).catch(() => null);
    check("po puszczeniu pole dosuwa się całe na ekran", moved, "");
  }
  assertNoErrors(errors, "wciśnięcie");
  await browser.close();
}

async function rozmiar() {
  for (const [name, a, b, touch] of [
    ["telefon, obrót", { width: 390, height: 844 }, { width: 844, height: 390 }, true],
    ["telefon, klawiatura", { width: 390, height: 844 }, { width: 390, height: 480 }, true],
    ["komputer, węższe okno", { width: 1280, height: 900 }, { width: 900, height: 700 }, false],
  ]) {
    const { browser, page, errors } = await start(a, touch ? { hasTouch: true, isMobile: true } : {});
    for (const kind of ["link", "komentarz"]) {
      await page.setViewportSize(a);
      await page.waitForFunction((w) => innerWidth === w, a.width);
      await openForm(page, kind, 12);
      const typed = kind === "link" ? "www.przyklad.pl/umowa" : "Do poprawy";
      if (kind === "link") await page.fill(FIELD.link, typed); else { await page.click(FIELD.komentarz); await page.keyboard.type(typed); }
      const resized = page.evaluate(() => new Promise((r) => { addEventListener("resize", () => requestAnimationFrame(() => requestAnimationFrame(r)), { once: true }); }));
      await page.setViewportSize(b);
      await resized;
      let s = await state(page, FIELD[kind], 12);
      check(`${name}, ${kind}: tekst i fokus zostają, okienko na ekranie`, s?.text === typed && s.focus && s.inside, s);
      if (!s) continue;
      await page.evaluate(() => { docViewportEl.scrollTop += 30; });
      await frames(page);
      s = await state(page, FIELD[kind], 12);
      check(`${name}, ${kind}: to samo po przewinięciu`, s?.text === typed && s.focus && s.inside, s);
      // na komputerze komentarz stoi tuż przy komentowanym słowie, także po przewinięciu
      if (!touch && kind === "komentarz") check(`${name}, ${kind}: okienko przy komentowanym tekście`, s && s.gap >= 0 && s.gap <= 12, s);
      await shot(page, `${name.replace(/[ ,]+/g, "-")}-${kind}`);
      if (!s) continue;
      if (kind === "komentarz" && await page.locator(".cf-author").inputValue() === "") await page.fill(".cf-author", "Anna");
      await page.click(".compose-pop-form .lf-ok");
      await page.waitForFunction(() => !document.querySelector(".compose-pop-form"));
      await idle(page);
      const xml = await page.evaluate(async () => {
        const zip = await JSZip.loadAsync(await buildDocumentForSave());
        return (await Promise.all(["word/_rels/document.xml.rels", "word/comments.xml"].map((f) => zip.file(f)?.async("string") || ""))).join("");
      });
      check(`${name}, ${kind}: zapis trafia do pliku`, xml.includes(typed), "");
    }
    assertNoErrors(errors, name);
    await browser.close();
  }
}

const hf = (page) => page.evaluate(() => ({ pop: /** @type {any} */ (document.querySelector(".compose-pop-hf .hf-h"))?.value ?? null, ask: document.querySelector("dialog.app-dialog")?.textContent || "" }));
async function obok() {
  for (const [name, view, touch] of [["komputer", { width: 1280, height: 900 }, false], ["telefon", { width: 390, height: 844 }, true]]) {
    const { browser, page, errors } = await start(view, touch ? { hasTouch: true, isMobile: true } : {});
    const open = async () => { await page.evaluate(() => composeUi.openHeaderFooterForm()); await page.waitForSelector(".compose-pop-hf .hf-h"); };
    const outside = () => clickOutside(page, touch);
    const answer = async (i) => { await ready(page); await page.locator("dialog.app-dialog .app-dialog-btn").nth(i).click(); await page.waitForSelector("dialog.app-dialog", { state: "detached" }); };
    await open();
    await outside();
    let s = await page.waitForFunction(() => !document.querySelector(".compose-pop-hf"), null, { timeout: 4000 }).then(() => hf(page), () => hf(page));
    check(`${name}: bez zmian kliknięcie obok po prostu zamyka`, s.pop === null && !s.ask, s);
    await open();
    await page.fill(".compose-pop-hf .hf-h", "Wpisany tekst");
    await outside();
    await page.waitForSelector("dialog.app-dialog", { timeout: 4000 }).catch(() => {});
    s = await hf(page);
    check(`${name}: po wpisaniu kliknięcie obok pyta, tekst zostaje`, s.pop === "Wpisany tekst" && /Zapis/.test(s.ask), s);
    await shot(page, `naglowek-pytanie-${name}`);
    if (s.ask) {
      await answer(2); // Anuluj
      s = await hf(page);
      check(`${name}: Anuluj wraca do pisania`, s.pop === "Wpisany tekst" && !s.ask, s);
      await outside();
      await page.waitForSelector("dialog.app-dialog");
      await page.keyboard.press("Escape");
      await page.waitForSelector("dialog.app-dialog", { state: "detached", timeout: 4000 }).catch(() => {});
      s = await hf(page);
      check(`${name}: Esc w pytaniu wraca do pisania`, s.pop === "Wpisany tekst" && !s.ask, s);
      if (s.ask) { await answer(2); await open(); await page.fill(".compose-pop-hf .hf-h", "Wpisany tekst"); }
      await outside();
      await page.waitForSelector("dialog.app-dialog");
      await answer(0); // Zapisz
      check(`${name}: Zapisz wstawia nagłówek`, await page.waitForFunction(() => [...document.querySelectorAll(".docx-preview-host section.docx > header")].some((h) => h.textContent.includes("Wpisany tekst")), null, { timeout: 10000 }).then(() => true, () => false), "");
      await idle(page);
      await open();
      await page.fill(".compose-pop-hf .hf-h", "Porzucony");
      await outside();
      await page.waitForSelector("dialog.app-dialog");
      await answer(1); // Nie zapisuj
      s = await hf(page);
      check(`${name}: Nie zapisuj zamyka bez zmiany`, s.pop === null && !(await page.evaluate(() => document.querySelector(".docx-preview-host").textContent.includes("Porzucony"))), s);
    }
    await open();
    await page.click('.compose-pop-hf [data-seg="h"] button[data-v="right"]');
    await outside();
    s = await page.waitForSelector("dialog.app-dialog", { timeout: 4000 }).then(() => hf(page), () => hf(page));
    check(`${name}: zmiana samego wyrównania też pyta`, s.pop !== null && !!s.ask, s);
    if (s.ask) await answer(1);
    assertNoErrors(errors, `nagłówek, ${name}`);
    await browser.close();
  }
}

// to samo pytanie w okienku linku i komentarza; bez wpisanego tekstu kliknięcie obok zamyka jak dotąd
async function tekst() {
  for (const [name, view, touch] of [["komputer", { width: 1280, height: 900 }, false], ["telefon", { width: 390, height: 844 }, true]]) {
    const { browser, page, errors } = await start(view, touch ? { hasTouch: true, isMobile: true } : {});
    const outside = () => clickOutside(page, touch);
    const now = (sel) => page.evaluate((sel) => { const f = /** @type {any} */ (document.querySelector(sel)); return { text: f ? f.value ?? f.textContent : null, focus: !!f && document.activeElement === f, ask: document.querySelector("dialog.app-dialog")?.textContent || "" }; }, sel);
    const answer = async (i) => { await ready(page); await page.locator("dialog.app-dialog .app-dialog-btn").nth(i).click(); await page.waitForSelector("dialog.app-dialog", { state: "detached" }); };
    for (const [kind, typed] of [["link", "www.przyklad.pl/obok"], ["komentarz", "Uwaga obok"]]) {
      await openForm(page, kind, 12);
      await outside();
      await page.waitForFunction(() => !document.querySelector(".compose-pop-form"), null, { timeout: 4000 }).catch(() => {});
      let s = await now(FIELD[kind]);
      check(`${name}, ${kind}: bez zmian kliknięcie obok po prostu zamyka`, s.text === null && !s.ask, s);
      await openForm(page, kind, 12);
      await page.click(FIELD[kind]);
      await page.keyboard.type(typed);
      await outside();
      await page.waitForSelector("dialog.app-dialog", { timeout: 4000 }).catch(() => {});
      s = await now(FIELD[kind]);
      check(`${name}, ${kind}: po wpisaniu kliknięcie obok pyta, tekst zostaje`, s.text === typed && /Zapis/.test(s.ask), s);
      if (!s.ask) continue;
      await page.keyboard.press("Escape");
      await page.waitForSelector("dialog.app-dialog", { state: "detached" });
      await page.keyboard.type("!");
      s = await now(FIELD[kind]);
      check(`${name}, ${kind}: Esc wraca do pisania w tym samym miejscu`, s.text === `${typed}!` && s.focus, s);
      await page.keyboard.press("Backspace");
      if (kind === "komentarz") { // bez podpisu nie da się zapisać: okienko zostaje z tekstem i mówi, czego brakuje
        await page.fill(".cf-author", "");
        await outside();
        await page.waitForSelector("dialog.app-dialog");
        await answer(0);
        s = await now(FIELD[kind]);
        check(`${name}, ${kind}: Zapisz bez podpisu zostawia okienko i mówi dlaczego`, s.text === typed && await page.evaluate(() => document.body.innerText.includes(t("commentNeedAuthor"))), s);
        await page.fill(".cf-author", "Anna");
      }
      await outside();
      await page.waitForSelector("dialog.app-dialog");
      await answer(0);
      await page.waitForFunction(() => !document.querySelector(".compose-pop-form"));
      await idle(page);
      const xml = await page.evaluate(async () => {
        const zip = await JSZip.loadAsync(await buildDocumentForSave());
        return (await Promise.all(["word/_rels/document.xml.rels", "word/comments.xml"].map((f) => zip.file(f)?.async("string") || ""))).join("");
      });
      check(`${name}, ${kind}: Zapisz trafia do pliku`, xml.includes(typed), "");
    }
    assertNoErrors(errors, `link i komentarz, ${name}`);
    await browser.close();
  }
}

const asked = (page) => page.waitForSelector("dialog.app-dialog", { timeout: 4000 }).then(() => true, () => false);
const gone = (page, sel) => page.waitForFunction((sel) => !document.querySelector(sel), sel, { timeout: 4000 }).then(() => true, () => false);
const reply = async (page, i) => { await ready(page); await page.locator("dialog.app-dialog").last().locator(".app-dialog-btn").nth(i).click(); return gone(page, "dialog.app-dialog"); };
const documentXml = (page) => page.evaluate(async () => (await JSZip.loadAsync(await buildDocumentForSave())).file("word/document.xml").async("string"));
const PHONE = { width: 390, height: 844 }, TOUCH = { hasTouch: true, isMobile: true };
// kursor w akapicie z tekstem t i okienko otwarte tą samą funkcją co przycisk na pasku
async function openAt(page, t, open) {
  await page.evaluate((t) => {
    const ps = [...document.querySelectorAll(".docx-editable-p")];
    const p = ps.find((x) => x.textContent.startsWith(t));
    p.scrollIntoView({ block: "center" });
    /** @type {any} */ (p.closest(".docx-edit-root")).focus({ preventScroll: true });
    const s = getSelection(); s.removeAllRanges(); s.addRange(formDomRange(p, 6, 6));
    document.dispatchEvent(new Event("selectionchange"));
  }, t);
  await frames(page);
  await open(page);
  await page.waitForSelector(".compose-pop-form .btn.primary");
}
const viaMenu = (openMenu, label) => async (page) => {
  await page.evaluate(openMenu);
  await page.locator(".compose-pop button", { hasText: label }).first().click();
};
const call = (name, ...args) => (page) => page.evaluate(([name, args]) => { composeUi[name](document.createElement("button"), ...args); }, [name, args]);
const fill = (sel, v) => (page) => page.fill(`.compose-pop-form ${sel}`, v);
const pick = (sel, v) => (page) => page.selectOption(`.compose-pop-form ${sel}`, v);
const click = (sel) => (page) => page.click(`.compose-pop-form ${sel}`);
// nazwa, otwarcie, zmiana, [co ma być w pliku po „Zapisz”]
const MARGIN = viaMenu(() => { composeUi.openPageSetup(document.createElement("button")); }, "Niestandardowe");
const FORMS = [
  ["tabulatory", call("openTabsForm"), fill(".tf-pos", "4"), 'w:pos="2268"'],
  ["marginesy", MARGIN, fill(".mf-left", "4"), 'w:left="2268"'],
  ["obramowanie", call("openParaBorderForm"), click('[data-preset="box"]'), "w:pBdr"],
  ["obramowanie, sam kolor cienia", call("openParaBorderForm"), click('.pb-shd-colors [data-val="FEF3C7"]'), "FEF3C7"],
  ["odstępy i wcięcia", call("openLayoutForm"), fill(".lf-before", "33"), 'w:before="660"'],
  ["czcionka", (page) => page.evaluate(() => { composeUi.openFontForm(document.getElementById("phModeBtn")); }), click(".ff-caps")],
  ["równanie", call("openMathForm"), fill(".math-input", "a+b"), "m:oMath"],
  ["odsyłacz", call("openXrefForm"), pick(".xr-as", "PAGEREF"), "PAGEREF"],
  ["numeracja przypisów", call("openNotesNumberingForm"), fill(".nn-f-start", "5"), 'w:numStart w:val="5"'],
  ["pole formularza", call("openFormFieldDialog"), fill(".ff-label", "Miasto"), "Miasto"],
  ["pole z listą, same opcje", call("openFormFieldDialog", "dropdown"), fill(".lf-options", "Opcja-A"), "Opcja-A"],
  ["zakładka", call("openBookmarkForm"), fill(".bm-name", "nowa_nazwa"), "nowa_nazwa"],
  ["własny rozmiar tabeli", viaMenu(() => { composeUi.openTablePicker(document.createElement("button")); }, "rozmiar"), fill(".tc-cols", "7")],
  ["rozmiar komórki", call("openTableSizeForm"), fill(".ts-rowh", "3"), "w:trHeight", "Komórka"],
  ["sortowanie tabeli", viaMenu(() => { composeUi.openTablePart(document.createElement("button"), ["tableSortGroup"]); }, "Sortuj…"), click('.srt-key[data-k="0"] [data-v="desc"]'), "", "Komórka"],
  ["tekst zastępczy obrazu", (page) => page.evaluate(() => { composeUi.openImageAlt(0); }), fill("textarea", "Opis obrazu"), "Opis obrazu"],
];
async function formularze() {
  const file2 = FILE.replace(".docx", "-2.docx");
  const cell = (x) => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>${x}</w:t></w:r></w:p></w:tc>`;
  fs.writeFileSync(file2, await buildDocx({
    styles: '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:qFormat/><w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style>',
    body: [{ text: "Rozdział", style: "Heading1" },
      `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${["Komórka A", "Komórka B", "Komórka C"].map((x) => `<w:tr>${cell(x)}${cell("2")}</w:tr>`).join("")}</w:tbl>`,
      ...Array.from({ length: 30 }, (_, i) => `Dalszy tekst ${i + 1}.`)],
  }));
  for (const [where, view, context, forms] of /** @type {[string, any, any, typeof FORMS][]} */ ([["telefon", PHONE, TOUCH, FORMS], ["komputer", { width: 1280, height: 900 }, {}, FORMS.slice(0, 3)]])) {
    const { browser, page, errors } = await start(view, context);
    page.setDefaultTimeout(6000);
    await loadDocxFile(page, file2);
    await page.evaluate(() => appFrame.setReadOnly(false));
    await page.waitForSelector(".docx-edit-root .docx-editable-p");
    await idle(page);
    const touch = where === "telefon";
    if (touch) { // obraz do okienka tekstu zastępczego
      await page.evaluate(async () => {
        const c = document.createElement("canvas"); c.width = c.height = 40; c.getContext("2d").fillRect(0, 0, 40, 40);
        const blob = await new Promise((r) => { c.toBlob(r); });
        const p = [...document.querySelectorAll(".docx-editable-p")].find((x) => x.textContent.startsWith("Dalszy tekst 3."));
        await composeUi.insertImageFile(new File([blob], "a.png", { type: "image/png" }), p);
      });
      await page.waitForSelector(".docx-preview-host img");
      await idle(page);
    }
    for (const [i, [form, open, change, saved, at = `Dalszy tekst ${i + 5}.`]] of forms.entries()) { // każdy formularz w swoim akapicie
      if (process.env.FORM && !new RegExp(process.env.FORM).test(form)) continue;
      const name = `${where}, ${form}`;
      const F = ".compose-pop-form";
      try {
        await openAt(page, at, open);
        await clickOutside(page, touch);
        check(`${name}: bez zmian kliknięcie obok po prostu zamyka`, await gone(page, F) && !(await page.$("dialog.app-dialog")), "");
        await openAt(page, at, open);
        await page.keyboard.press("Escape");
        check(`${name}: bez zmian Esc po prostu zamyka`, await gone(page, F) && !(await page.$("dialog.app-dialog")), "");
        await openAt(page, at, open);
        await change(page);
        const before = await page.evaluate(() => formState(document.querySelector(".compose-pop-form"))).catch(() => "");
        await clickOutside(page, touch);
        let ok = await asked(page);
        check(`${name}: po zmianie kliknięcie obok pyta`, ok && !!(await page.$(F)), "");
        if (form === "tabulatory") await shot(page, `pytanie-${where}`);
        if (!ok) { if (await page.$(F)) await page.keyboard.press("Escape"); continue; }
        await reply(page, 2);
        check(`${name}: Anuluj wraca do wpisanych ustawień`, await page.evaluate(() => formState(document.querySelector(".compose-pop-form"))) === before, "");
        await page.keyboard.press("Escape");
        ok = await asked(page);
        check(`${name}: po zmianie Esc pyta`, ok && !!(await page.$(F)), { pytanie: ok, okienko: !!(await page.$(F)), fokus: await page.evaluate(() => document.activeElement?.className) });
        if (!ok) continue;
        await reply(page, 1);
        check(`${name}: Nie zapisuj zamyka`, await gone(page, F), "");
        if (saved === undefined) continue;
        if (saved) check(`${name}: Nie zapisuj nie zmienia pliku`, !(await documentXml(page)).includes(saved), "");
        await openAt(page, at, open);
        await change(page);
        await clickOutside(page, touch);
        await asked(page);
        await reply(page, 0);
        check(`${name}: Zapisz zamyka okienko`, await gone(page, F), "");
        await idle(page);
        const xml = await documentXml(page);
        const good = saved ? xml.includes(saved) : xml.indexOf("Komórka C") < xml.indexOf("Komórka A");
        check(`${name}: Zapisz trafia do pliku`, good, "");
      } catch (err) { check(`${name}: przebieg`, false, String(err.message).slice(0, 300)); await page.evaluate(() => document.querySelectorAll("dialog.app-dialog, .compose-pop").forEach((x) => x.remove())); }
    }
    if (touch && /tabulatory|^$/.test(process.env.FORM || "")) {
      await openAt(page, "Dalszy tekst 5.", call("openTabsForm"));
      await page.click(".compose-pop-form .tabs-row");
      await clickOutside(page, true);
      check("tabulatory: samo kliknięcie pozycji na liście to nie zmiana", await gone(page, ".compose-pop-form") && !(await page.$("dialog.app-dialog")), "");
      await openAt(page, "Dalszy tekst 5.", call("openTabsForm"));
      await page.click(".compose-pop-form .tabs-del");
      await clickOutside(page, true);
      check("tabulatory: usunięcie pozycji z listy pyta", await asked(page), "");
      if (await page.$("dialog.app-dialog")) await reply(page, 1);
    }
    assertNoErrors(errors, `formularze, ${where}`);
    await browser.close();
  }
  fs.rmSync(file2, { force: true });
}

// okna <dialog> z polem i okienko pola formularza w dokumencie
async function okna() {
  const { browser, page, errors } = await start(PHONE, TOUCH);
  page.setDefaultTimeout(6000);
  const corner = () => page.touchscreen.tap(12, 830);
  await page.evaluate(() => { /** @type {any} */ (window).res = "czeka"; appPrompt("Nazwa stylu", "Styl", { title: "Nowy styl" }).then((v) => { /** @type {any} */ (window).res = v; }); });
  const res = () => page.evaluate(() => /** @type {any} */ (window).res);
  const questions = () => page.locator("dialog.app-dialog").count();
  await page.fill("dialog.app-dialog input", "Mój styl");
  await corner();
  check("okno z polem: stuknięcie w tło pyta", await page.waitForFunction(() => document.querySelectorAll("dialog.app-dialog").length === 2, null, { timeout: 4000 }).then(() => true, () => false) && await res() === "czeka", await res());
  if (await questions() === 2) {
    await ready(page);
    await page.locator("dialog.app-dialog").last().locator(".app-dialog-btn").nth(2).click();
    check("okno z polem: Anuluj wraca do tekstu", await questions() === 1 && await page.inputValue("dialog.app-dialog input") === "Mój styl", "");
    await page.keyboard.press("Escape");
    await page.waitForFunction(() => document.querySelectorAll("dialog.app-dialog").length === 2);
    await ready(page);
    await page.locator("dialog.app-dialog").last().locator(".app-dialog-btn").nth(0).click();
    check("okno z polem: Zapisz oddaje wpisany tekst", await gone(page, "dialog.app-dialog") && await res() === "Mój styl", await res());
  }
  await page.evaluate(() => { appPrompt("Nazwa stylu", "Styl").then((v) => { /** @type {any} */ (window).res = v; }); });
  await corner();
  check("okno z polem: bez zmian tło po prostu zamyka", await gone(page, "dialog.app-dialog") && await res() === null, await res());
  await page.evaluate(() => ensureLazyFeature("snippets-panel"));
  await page.evaluate(() => { document.getElementById("snAddFieldBtn").click(); });
  await page.fill("dialog.sn-dialog .sf-name", "miasto");
  await page.keyboard.press("Escape");
  check("pole snippetu: Esc pyta", await asked(page) && !!(await page.$("dialog.sn-dialog")), "");
  if (await page.$("dialog.app-dialog")) { await reply(page, 0); check("pole snippetu: Zapisz wstawia pole", await page.inputValue("#snBody") === "{{miasto}}", ""); }
  await page.evaluate(() => { document.getElementById("snAddFieldBtn").click(); });
  await page.keyboard.press("Escape");
  check("pole snippetu: bez zmian Esc po prostu zamyka", await gone(page, "dialog.sn-dialog"), "");
  await page.evaluate(() => { focusParagraphAtOffset(3, 2); return dwbRewrite.open(); });
  await page.fill(".rw-dialog .rw-own input", "krócej");
  await corner();
  check("popraw tekst: własne polecenie, stuknięcie w tło pyta", await asked(page) && !!(await page.$(".rw-dialog[open]")), "");
  if (await page.$("dialog.app-dialog")) { await reply(page, 1); check("popraw tekst: Nie zapisuj zamyka", !(await page.$(".rw-dialog[open]")), ""); }
  await loadDocxFile(page, path.join(__dirname, "../docs/samples/forms-sample.docx"));
  const field = async () => {
    await page.waitForFunction(() => typeof formUi !== "undefined" && formUi.ranges.size > 0);
    await page.evaluate(() => { const f = formScan.fields.find((x) => x.kind === "text" && !x.locked); openFormPop(f, { left: 40, right: 200, top: 300, bottom: 320 }); });
    await page.waitForSelector(".ff-pop-input");
  };
  await field();
  await page.touchscreen.tap(200, 640);
  check("pole w dokumencie: bez zmian stuknięcie obok po prostu zamyka", await gone(page, ".ff-pop") && !(await page.$("dialog.app-dialog")), "");
  await field();
  await page.fill(".ff-pop-input", "Anna Nowak");
  await page.touchscreen.tap(200, 640);
  check("pole w dokumencie: po wpisaniu stuknięcie obok pyta", await asked(page) && await page.inputValue(".ff-pop-input") === "Anna Nowak", "");
  if (await page.$("dialog.app-dialog")) {
    await reply(page, 0);
    check("pole w dokumencie: Zapisz wpisuje do pola", await page.waitForFunction(() => document.querySelector(".docx-preview-host").textContent.includes("Anna Nowak"), null, { timeout: 8000 }).then(() => true, () => false), "");
  }
  assertNoErrors(errors, "okna");
  await browser.close();
}

// telefon: okienko chowa dolny pasek, a pasek wraca już przy dotknięciu, więc klik trafiał w jego przycisk
async function stukniecie() {
  const { browser, page, errors } = await start(PHONE, TOUCH);
  await openAt(page, "ważne zdanie numer 3 ", async () => { await page.evaluate(() => composeUi.openTabsForm(document.querySelector("#phCmd button"))); });
  await page.click(".compose-pop-form .tf-cancel");
  await page.waitForFunction(() => !document.getElementById("phCmd").hidden);
  await frames(page);
  const spotOf = (sel) => page.evaluate((sel) => { const r = document.querySelector(`#phCmd ${sel}`).getBoundingClientRect(); return { x: r.left + r.width / 2, y: r.top + r.height / 2 }; }, sel);
  const font = await spotOf('[data-act="fontForm"]'), bold = await spotOf('[data-act="click:#fmtBold"]'), tab = await spotOf(".ph-tsw");
  await page.evaluate(() => { /** @type {any} */ (window).hits = []; document.getElementById("phCmd").addEventListener("click", (e) => /** @type {any} */ (window).hits.push(/** @type {Element} */ (e.target).closest("button")?.dataset.act || "pasek"), true); });
  const tapped = async (spot) => { // klik przychodzi po puszczeniu palca; WebKit pomija go, gdy tło palety zatrzyma dotknięcie, stąd limit czekania
    await page.evaluate(() => { /** @type {any} */ (window).clicked = 0; addEventListener("click", () => { /** @type {any} */ (window).clicked = 1; }, { once: true, capture: true }); });
    await page.touchscreen.tap(spot.x, spot.y);
    await page.waitForFunction(() => /** @type {any} */ (window).clicked, null, { timeout: 1500 }).catch(() => {});
    return page.evaluate(() => /** @type {any} */ (window).hits.splice(0));
  };
  for (const [name, open, sel, spot = font] of /** @type {[string, () => Promise<any>, string, any?][]} */ ([
    ["tabulatory", () => page.evaluate(() => composeUi.openTabsForm(document.querySelector("#phCmd button"))), ".compose-pop-form"],
    ["menu kolorów", () => page.evaluate(() => composeUi.openColorMenu(document.querySelector("#phModeBtn"))), ".compose-pop", bold], // „Czcionka” sama otwiera okienko, więc przełącza (niżej)
    ["paleta poleceń", () => page.evaluate(() => { document.getElementById("cmdPaletteMenuItem").click(); }), ".cp-backdrop:not([hidden])"],
    ["menu ⋯", () => page.evaluate(() => { document.getElementById("appMenuBtn").click(); }), "#appMenu:not([hidden])", tab], // menu zasłania prawą część paska
  ])) {
    const switches = spot === tab; // „Główne ▾” samo otwiera menu, więc jedno stuknięcie zamyka ⋯ i otwiera arkusz
    await open();
    await page.waitForSelector(sel);
    await page.waitForFunction((sel) => document.querySelector(sel).getAnimations({ subtree: true }).every((a) => a.playState === "finished"), sel);
    const free = await page.evaluate(([sel, x, y]) => { const el = document.querySelector(sel); return el.matches(".cp-backdrop") ? document.elementFromPoint(x, y) === el : !el.contains(document.elementFromPoint(x, y)); }, /** @type {[string, number, number]} */ ([sel, spot.x, spot.y]));
    if (!free) { check(`stuknięcie obok, ${name}: miejsce przycisku jest odsłonięte`, false, spot); continue; }
    const hits = await tapped(spot);
    if (switches) {
      const sheet = await page.evaluate(() => !document.querySelector("#phCmd .ph-sheet").hasAttribute("hidden"));
      check(`stuknięcie w „Główne ▾”, ${name}: jedno stuknięcie przełącza na arkusz`, await gone(page, sel) && sheet, hits);
      await page.tap("#phCmd .ph-done");
      await page.evaluate(() => /** @type {any} */ (window).hits.splice(0));
    } else check(`stuknięcie obok, ${name}: tylko zamyka, przycisk paska się nie uruchamia`, await gone(page, sel) && !hits.length && !(await page.$(".compose-pop-form")), hits);
    if (name === "tabulatory") await shot(page, "stukniecie");
    await page.evaluate(() => composeUi.openMenu(document.body, [])); // sprzątanie po porażce
    await page.keyboard.press("Escape");
  }
  await page.evaluate(() => composeUi.openColorMenu(document.querySelector("#phModeBtn")));
  await page.waitForSelector(".compose-pop-color");
  await page.waitForFunction(() => document.querySelector(".compose-pop").getAnimations({ subtree: true }).every((a) => a.playState === "finished"));
  await tapped(font);
  check("stuknięcie w „Czcionka”, menu kolorów: jedno stuknięcie przełącza", await page.waitForSelector(".compose-pop-font", { timeout: 4000 }).then(() => true, () => false) && (await page.locator(".compose-pop").count()) === 1);
  await page.keyboard.press("Escape");
  await page.waitForFunction(() => !document.getElementById("phCmd").hidden);
  await frames(page);
  const hits = await tapped(font);
  check("następne stuknięcie w przycisk paska działa", hits.includes("fontForm") && await page.waitForSelector(".compose-pop-font", { timeout: 4000 }).then(() => true, () => false), hits);
  await page.keyboard.press("Escape");
  await gone(page, ".compose-pop");
  // suwak rozmiaru na karcie obrazu działa już na dotknięcie, nie na klik
  await page.evaluate(async () => {
    const c = document.createElement("canvas"); c.width = c.height = 40; c.getContext("2d").fillRect(0, 0, 40, 40);
    const blob = await new Promise((r) => { c.toBlob(r); });
    await composeUi.insertImageFile(new File([blob], "a.png", { type: "image/png" }), document.querySelectorAll(".docx-editable-p")[2]);
  });
  await page.waitForSelector(".docx-preview-host img");
  await idle(page);
  const SLIDER = ".image-card input[type=range]";
  const width = () => page.evaluate(() => Math.round(document.querySelector(".docx-preview-host img").getBoundingClientRect().width));
  for (const changed of [false, true]) {
    const name = `stuknięcie obok w suwak obrazu, okienko ${changed ? "zmienione pyta" : "bez zmian się zamyka"}`;
    await openAt(page, "ważne zdanie numer 5 ", async () => { await page.evaluate(() => { composeUi.showImageCard(document.querySelector(".docx-preview-host img")); return composeUi.openTabsForm(document.querySelector("#phCmd button")); }); });
    if (changed) await page.fill(".compose-pop-form .tf-pos", "4");
    await page.evaluate(() => { document.querySelector(".compose-pop-form").style.translate = "0 100vh"; }); // samo okienko nie zasłania suwaka
    const spot = await page.waitForFunction((sel) => {
      const el = document.querySelector(sel), r = el?.getBoundingClientRect();
      const at = r && { x: r.left + r.width * 0.7, y: r.top + r.height / 2 };
      return at && document.elementFromPoint(at.x, at.y) === el ? at : null;
    }, SLIDER, { timeout: 6000 }).then((h) => h.jsonValue(), () => null);
    if (!spot) { check(`${name}: suwak jest odsłonięty`, false, ""); continue; }
    const before = await width();
    await page.touchscreen.tap(spot.x, spot.y);
    const good = changed ? await asked(page) : await gone(page, ".compose-pop-form");
    await frames(page);
    await idle(page);
    check(`${name}, obraz bez zmian`, good && await width() === before, { good, before, after: await width() });
    if (changed && good) await reply(page, 1);
  }
  assertNoErrors(errors, "stuknięcie obok");
  await browser.close();
}

// drugie stuknięcie, iPad, „wstecz”, koło i skróty, pole w dokumencie, zła wartość
const TABS = ".compose-pop-form .tf-pos";
async function changedTabs(page, text = "ważne zdanie numer 5 ") {
  await openAt(page, text, call("openTabsForm"));
  await page.fill(TABS, "4");
}
async function podwojne() {
  for (const [name, view, touch] of /** @type {[string, any, boolean][]} */ ([["telefon", PHONE, true], ["iPad", { width: 820, height: 1180 }, true], ["komputer", { width: 1280, height: 900 }, false]])) {
    const { browser, page, errors } = await start(view, touch ? TOUCH : {});
    page.setDefaultTimeout(6000);
    for (const [k, label] of [[0, "Zapisz"], [1, "Nie zapisuj"]]) {
      const what = `podwójne stuknięcie, ${name}, w miejscu „${label}”`;
      await changedTabs(page);
      await page.keyboard.press("Escape"); // miejsce przycisku znane z pierwszego otwarcia
      await asked(page);
      const spot = await page.locator("dialog.app-dialog .app-dialog-btn").nth(/** @type {number} */ (k)).evaluate((b) => { const r = b.getBoundingClientRect(); return { x: r.left + r.width / 2, y: r.top + r.height / 2 }; });
      check(`${what}: klawiatura odpowiada od razu`, !(await page.$("dialog.app-dialog.is-fresh")), "");
      await reply(page, 2);
      await page.evaluate(() => { document.querySelector(".compose-pop-form").style.translate = "0 100vh"; }); // okienko nie zasłania tego miejsca
      const press = () => (touch ? page.touchscreen.tap(spot.x, spot.y) : page.mouse.click(spot.x, spot.y));
      if (touch) { await press(); await asked(page); await press(); } else await page.mouse.dblclick(spot.x, spot.y);
      await frames(page);
      check(`${what}: pytanie czeka na odpowiedź`, !!(await page.$("dialog.app-dialog")) && await page.inputValue(TABS).catch(() => "") === "4", "");
      if (await page.$("dialog.app-dialog")) {
        await ready(page);
        await press();
        check(`${what}: następne stuknięcie odpowiada`, await gone(page, "dialog.app-dialog") && await gone(page, ".compose-pop-form"), "");
      }
      await idle(page);
      if (k === 0 && (await documentXml(page)).includes('w:pos="2268"')) { await page.evaluate(() => dwbUndo.undo()); await idle(page); }
    }
    assertNoErrors(errors, `podwójne, ${name}`);
    await browser.close();
  }
}

async function ipad() {
  for (const view of [{ width: 820, height: 1180 }, { width: 1180, height: 820 }]) {
    const name = `iPad ${view.width}x${view.height}`;
    const { browser, page, errors } = await start(view, TOUCH);
    page.setDefaultTimeout(6000);
    await changedTabs(page);
    await page.click(".compose-pop-form .tf-ok"); // zmiana, którą „Cofnij” mogłoby cofnąć
    await gone(page, ".compose-pop-form");
    await idle(page);
    const saved = async () => (await documentXml(page)).includes('w:pos="2268"');
    await openAt(page, "ważne zdanie numer 9 ", call("openTabsForm"));
    const spot = await page.evaluate(() => {
      const b = /** @type {HTMLButtonElement} */ (document.getElementById("undoBtn")), r = b.getBoundingClientRect(), x = r.left + r.width / 2, y = r.top + r.height / 2;
      return !b.disabled && b.contains(document.elementFromPoint(x, y)) ? { x, y } : null;
    });
    if (!spot) { check(`${name}: „Cofnij” jest odsłonięte`, false, ""); await browser.close(); continue; }
    await page.touchscreen.tap(spot.x, spot.y);
    const closed = await gone(page, ".compose-pop-form");
    await frames(page);
    await idle(page);
    check(`${name}: stuknięcie obok w „Cofnij” tylko zamyka`, closed && await saved(), { closed });
    if (await saved()) {
      await page.touchscreen.tap(spot.x, spot.y);
      check(`${name}: następne stuknięcie w „Cofnij” działa`, await page.waitForFunction(() => /** @type {HTMLButtonElement} */ (document.getElementById("undoBtn")).disabled).then(() => true, () => false), "");
    }
    assertNoErrors(errors, name);
    await browser.close();
  }
}

async function wstecz() { // każda próba na świeżej stronie: zawieszona kolejka okien psułaby następne
  for (const part of ENGINE === "webkit" ? ["podmiana", "puste"] : ["podmiana", "puste", "wstecz", "wstecz i Zapisz"]) await wsteczPart(part);
}
async function wsteczPart(part) {
  const { browser, page, errors } = await start(PHONE, TOUCH);
  page.setDefaultTimeout(6000);
  const w = () => page.evaluate(() => /** @type {any} */ (window).res);
  const ask = (value = "Styl") => page.evaluate((v) => { /** @type {any} */ (window).res = "czeka"; appPrompt("Nazwa", v, { title: "Nowy styl" }).then((r) => { /** @type {any} */ (window).res = r; }); }, value);
  const nextShows = async (name) => { // kolejka okien żyje
    await page.evaluate(() => { appConfirm("Następne okno?"); });
    check(name, await page.waitForFunction(() => [...document.querySelectorAll("dialog[open]")].some((d) => d.textContent.includes("Następne okno?")), null, { timeout: 4000 }).then(() => true, () => false), "");
    await page.evaluate(() => { document.querySelectorAll("dialog.app-dialog").forEach((d) => /** @type {HTMLElement} */ (d.querySelectorAll(".app-dialog-btn")[1]).click()); });
  };
  await ask();
  if (part === "podmiana") { // inny dokument, gdy pytanie stoi nad zmienionym polem
    await page.fill("dialog.app-dialog input", "Mój styl");
    await page.keyboard.press("Escape");
    await page.waitForFunction(() => document.querySelectorAll("dialog.app-dialog").length === 2);
    await page.evaluate(() => documentReplaced());
    check("dokument podmieniony przy pytaniu: okno oddaje odpowiedź", await page.waitForFunction(() => /** @type {any} */ (window).res === null, null, { timeout: 4000 }).then(() => true, () => false), await w());
    await nextShows("dokument podmieniony przy pytaniu: następne okno się pokazuje");
  } else if (part === "puste") { // wyczyszczenie wczytanej wartości to też zmiana
    await page.fill("dialog.app-dialog input", "");
    await page.keyboard.press("Escape");
    const ok = await page.waitForFunction(() => document.querySelectorAll("dialog.app-dialog").length === 2, null, { timeout: 4000 }).then(() => true, () => false);
    check("wyczyszczone pole: Esc pyta", ok, await w());
    if (ok) { await reply(page, 0); check("wyczyszczone pole: Zapisz oddaje pustą wartość", await w() === "", await w()); }
  } else {
    // Esc bez obsługi klawisza = systemowe „wstecz”. Trzecie z rzędu Chromium wykonuje mimo preventDefault (WebKit nigdy).
    // Odczyt strony liczy się tu jak dotknięcie ekranu, więc między naciśnięciami nic nie czytamy.
    const save = part !== "wstecz";
    await page.evaluate(() => {
      window.addEventListener("keydown", (e) => { if (e.key === "Escape") e.stopImmediatePropagation(); }, true);
      document.addEventListener("cancel", (e) => { if (!e.cancelable && /** @type {Element} */ (e.target).querySelector("input")) /** @type {any} */ (window).forced = true; }, true);
    });
    await page.fill("dialog.app-dialog input", "abc");
    await page.locator("dialog.app-dialog input").tap();
    for (let i = 0; i < (save ? 3 : 8); i++) await page.keyboard.press("Escape");
    check(`${part}: przeglądarka zamknęła okno siłą`, await page.evaluate(() => /** @type {any} */ (window).forced), "");
    if (save && await page.$("dialog.app-dialog[open]")) {
      await ready(page);
      await page.locator("dialog.app-dialog[open] .app-dialog-btn").first().click();
    }
    const want = save ? "abc" : null;
    check(`${part}, kilka razy: okno oddaje odpowiedź`, await page.waitForFunction((x) => /** @type {any} */ (window).res === x, want, { timeout: 4000 }).then(() => true, () => false), await w());
    await nextShows(`${part}, kilka razy: następne okno się pokazuje`);
  }
  assertNoErrors(errors, "wstecz");
  await browser.close();
}

async function zastapienie() {
  const { browser, page, errors } = await start({ width: 1280, height: 900 });
  page.setDefaultTimeout(6000);
  const kept = async (name) => {
    const ok = await asked(page);
    check(`${name}: pyta, wpis zostaje`, ok && await page.inputValue(TABS).catch(() => "") === "4", "");
    if (ok) { await reply(page, 2); check(`${name}: Anuluj wraca do formularza`, await page.inputValue(TABS).catch(() => "") === "4", ""); }
    if (await page.$(".compose-pop")) await page.evaluate(() => /** @type {any} */ (document.querySelector(".compose-pop .tf-cancel, .compose-pop .lf-cancel, .compose-pop .bm-close"))?.click());
    await page.keyboard.press("Escape");
    await gone(page, ".compose-pop");
  };
  for (const [name, key, form] of [["Ctrl+Alt+M", "Control+Alt+m", ".compose-pop-comment"], ["Ctrl+Shift+F5", "Control+Shift+F5", ".compose-pop-bm"]]) {
    await changedTabs(page);
    await page.keyboard.press(key);
    await kept(name);
    await openAt(page, "ważne zdanie numer 7 ", call("openTabsForm"));
    await page.keyboard.press(key);
    check(`${name}: niezmieniony formularz zastępuje od razu`, await page.waitForSelector(form, { timeout: 4000 }).then(() => true, () => false) && !(await page.$("dialog.app-dialog")), "");
    await page.keyboard.press("Escape");
    await gone(page, ".compose-pop");
  }
  await changedTabs(page);
  const at = await page.evaluate(() => { const r = [...document.querySelectorAll(".docx-editable-p")].find((x) => x.textContent.startsWith("ważne zdanie numer 16 ")).getBoundingClientRect(); return { x: r.left + 60, y: r.top + 8 }; });
  await page.mouse.move(at.x, at.y);
  await page.mouse.down({ button: "middle" });
  const item = await (await page.waitForFunction(() => {
    const b = [...document.querySelectorAll(".qw-item")].find((x) => (x.getAttribute("aria-label") || x.textContent).trim().startsWith("Tabela"));
    const r = b?.getBoundingClientRect();
    return r?.width && b.closest(".qw").getAnimations({ subtree: true }).every((a) => a.playState === "finished") ? { x: r.left + r.width / 2, y: r.top + r.height / 2 } : null;
  })).jsonValue();
  await page.mouse.move(item.x, item.y, { steps: 10 });
  await page.waitForTimeout(300); // szybki ruch przez koło to tryb ekspercki, tu ma być zwykłe puszczenie
  await page.mouse.up({ button: "middle" });
  await kept("koło poleceń, Tabela");
  assertNoErrors(errors, "zastąpienie formularza");
  await browser.close();
}

async function wartosci() {
  const file = FILE.replace(".docx", "-tab.docx");
  const cell = (x) => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>${x}</w:t></w:r></w:p></w:tc>`;
  fs.writeFileSync(file, await buildDocx({ body: [`<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid><w:tr>${cell("Komórka A")}${cell("2")}</w:tr></w:tbl>`, "Koniec."] }));
  const { browser, page, errors } = await start(PHONE, TOUCH);
  page.setDefaultTimeout(6000);
  await loadDocxFile(page, file);
  await page.evaluate(() => appFrame.setReadOnly(false));
  await page.waitForSelector(".docx-edit-root .docx-editable-p");
  await idle(page);
  const before = await documentXml(page);
  for (const [name, sel, bad] of [["wysokość", ".ts-rowh", "abc"], ["szerokość", ".ts-colw", "99"]]) {
    for (const how of ["przycisk", "Zapisz w pytaniu"]) {
      await openAt(page, "Komórka", call("openTableSizeForm"));
      await page.fill(`.compose-pop-form ${sel}`, bad);
      if (how === "przycisk") await page.click(".compose-pop-form .ts-ok");
      else { await page.keyboard.press("Escape"); await asked(page); await reply(page, 0); }
      await frames(page);
      const s = await page.evaluate((sel) => { const f = document.querySelector(".compose-pop-form"); return f && { value: /** @type {any} */ (f.querySelector(sel)).value, warn: /** @type {any} */ (f.querySelector(".mf-warn"))?.innerText || "" }; }, sel);
      check(`rozmiar komórki, ${name} „${bad}”, ${how}: okienko zostaje z komunikatem`, s?.value === bad && /cm/.test(s.warn), s);
      if (how === "przycisk") await shot(page, `rozmiar-komorki-${sel.slice(4)}`);
      if (s) await page.click(".compose-pop-form .ts-cancel");
      await gone(page, ".compose-pop-form");
    }
  }
  await idle(page);
  check("rozmiar komórki: zła wartość nie zmienia pliku", await documentXml(page) === before, "");
  // własne polecenie zostaje, gdy asystent nie ruszył
  await page.evaluate(() => { LocalAI.ensure = async () => false; focusParagraphAtOffset(2, 2); return dwbRewrite.open(); });
  await page.fill(".rw-dialog .rw-own input", "krócej");
  await page.keyboard.press("Escape");
  await asked(page);
  await reply(page, 0);
  await frames(page);
  check("popraw tekst: Zapisz bez gotowego asystenta zostawia polecenie", await page.inputValue(".rw-dialog[open] .rw-own input").catch(() => "") === "krócej", "");
  assertNoErrors(errors, "wartości");
  await browser.close();
  fs.rmSync(file, { force: true });
}

async function pole() {
  const { browser, page, errors } = await start({ width: 1280, height: 900 });
  page.setDefaultTimeout(6000);
  await loadDocxFile(page, path.join(__dirname, "../docs/samples/forms-sample.docx"));
  await page.evaluate(() => appFrame.setReadOnly(false));
  await page.waitForFunction(() => typeof formUi !== "undefined" && formUi.ranges.size > 0);
  await idle(page);
  const open = async () => {
    await page.evaluate(() => { const f = formScan.fields.find((x) => x.kind === "text" && !x.locked); openFormPop(f, { left: 400, right: 600, top: 300, bottom: 320 }); });
    await page.waitForSelector(".ff-pop-input");
  };
  for (const key of ["F6", "Control+f"]) {
    await open();
    await page.fill(".ff-pop-input", "Anna");
    await page.keyboard.press(key);
    const ok = await asked(page);
    check(`pole w dokumencie, ${key}: pyta, wpis zostaje`, ok && await page.inputValue(".ff-pop-input").catch(() => "") === "Anna", "");
    if (ok) {
      await reply(page, 2);
      check(`pole w dokumencie, ${key}: Anuluj wraca do pisania`, await page.evaluate(() => document.activeElement?.className === "ff-pop-input"), await page.evaluate(() => document.activeElement?.className));
      await page.keyboard.press("Escape");
      await asked(page);
      await reply(page, 1);
    }
    check(`pole w dokumencie, ${key}: Nie zapisuj zamyka`, await gone(page, ".ff-pop"), "");
    await open();
    await page.keyboard.press(key);
    check(`pole w dokumencie, ${key}: bez zmian zamyka się od razu`, await gone(page, ".ff-pop") && !(await page.$("dialog.app-dialog")), "");
  }
  await open();
  await page.fill(".ff-pop-input", "Anna Nowak");
  await page.keyboard.press("Control+f");
  if (await asked(page)) await reply(page, 0);
  check("pole w dokumencie, Control+f: Zapisz wpisuje do pola", await page.waitForFunction(() => document.querySelector(".docx-preview-host").textContent.includes("Anna Nowak"), null, { timeout: 8000 }).then(() => true, () => false), "");
  assertNoErrors(errors, "pole");
  await browser.close();
}

async function plik() {
  const { browser, page, errors } = await start({ width: 1280, height: 900 });
  await page.evaluate(() => { dwbBackstage.open("new"); dwbBackstage.close(); });
  const gone = await page.waitForFunction(() => document.getElementById("backstage").hidden, null, { timeout: 4000 }).then(() => true, () => false);
  check("„Plik” zamknięty w tej samej chwili znika z ekranu", gone && !(await page.evaluate(() => dwbBackstage.isOpen())), "");
  await page.evaluate(() => dwbBackstage.open("new"));
  check("„Plik” otwiera się potem normalnie", await page.waitForFunction(() => dwbBackstage.isOpen(), null, { timeout: 4000 }).then(() => true, () => false), "");
  assertNoErrors(errors, "plik");
  await browser.close();
}

async function link() {
  const { browser, page, errors } = await start({ width: 1280, height: 900 });
  await loadDocxFile(page, path.join(__dirname, "../docs/samples/links-sample.docx"));
  await loadDocxFile(page, path.join(__dirname, "../docs/samples/przewodnik.docx"));
  const colors = (theme) => page.evaluate((th) => {
    document.documentElement.dataset.theme = th;
    return [...document.querySelectorAll(".docx-preview-host section.docx a[href], .docx-preview-host section.docx .ff-field")].map((e) => {
      const c = getComputedStyle(e);
      return [e.className, c.color, c.textDecorationColor, c.backgroundColor, c.boxShadow].join(" ");
    });
  }, theme);
  await page.addStyleTag({ content: "* { transition: none !important; }" });
  const light = await colors("light"), dark = await colors("dark");
  const diff = dark.filter((x, i) => x !== light[i]);
  check("linki i pola na kartce mają w ciemnym motywie kolory z jasnego", light.some((x) => x.includes("doc-xref")) && light.length === dark.length && !diff.length, diff.slice(0, 3));
  await page.evaluate(() => document.querySelector("a.doc-xref").scrollIntoView({ block: "center" }));
  await shot(page, "link-ciemny");
  assertNoErrors(errors, "link");
  await browser.close();
}

(async () => {
  fs.writeFileSync(FILE, await buildDocx({ body: Array.from({ length: 60 }, (_, i) => `ważne zdanie numer ${i + 1} w umowie.`) }));
  const parts = { wcisniecie, rozmiar, obok, tekst, formularze, okna, stukniecie, podwojne, ipad, wstecz, zastapienie, wartosci, pole, plik, link };
  for (const [name, run] of Object.entries(parts)) if (!process.env.ONLY || process.env.ONLY === name) await run();
  fs.rmSync(FILE, { force: true });
  console.log(failed ? `❌  okienka (${ENGINE}): ${failed} porażek` : `✅  okienka (${ENGINE})`);
  process.exit(failed ? 1 : 0);
})().catch((e) => { console.error("❌  okienka:", e.message || e); process.exit(1); });
