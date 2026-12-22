// okienka-playwright.js — wpisany tekst nie ginie z okienek: link i komentarz zostają przy swoim miejscu po obrocie,
// zmianie rozmiaru okna, klawiaturze ekranowej i przewinięciu; kliknięcie obok okienka nagłówka i stopki, linku
// albo komentarza pyta o zapis. Do tego: „Plik” zamknięty od razu po otwarciu znika, a linki w ciemnym motywie mają kolor z jasnego.
//   ENGINE=webkit — Safari; ONLY=rozmiar|obok|tekst|plik|link — jedna część; OUT=folder — zrzuty.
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
const FIELD = { link: ".compose-pop-link .lf-url", komentarz: ".compose-pop-comment .cf-rich" };
const state = (page, sel, n) => page.evaluate(([sel, n]) => {
  const f = /** @type {any} */ (document.querySelector(sel));
  if (!f) return null;
  const r = f.closest(".compose-pop").getBoundingClientRect();
  const w = formDomRange(document.querySelectorAll(".docx-editable-p")[n], 0, 5).getBoundingClientRect();
  return { text: f.value ?? f.textContent, focus: document.activeElement === f, inside: r.left >= 0 && r.top >= 0 && r.right <= innerWidth && r.bottom <= innerHeight,
    gap: Math.round(Math.max(r.top - w.bottom, w.top - r.bottom)), pop: [r.left, r.top, r.right, r.bottom].map(Math.round), word: [w.left, w.top, w.right, w.bottom].map(Math.round), win: [innerWidth, innerHeight] };
}, [sel, n]);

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
    const outside = async () => { // miejsce na kartce poza okienkiem
      const p = await page.evaluate(() => {
        const v = docViewportEl.getBoundingClientRect(), r = document.querySelector(".compose-pop-hf").getBoundingClientRect();
        const y = r.bottom + 20 < Math.min(v.bottom, innerHeight) ? r.bottom + 12 : r.top - 12;
        return { x: v.left + v.width / 2, y };
      });
      await (touch ? page.touchscreen.tap(p.x, p.y) : page.mouse.click(p.x, p.y));
    };
    const answer = async (i) => { await page.locator("dialog.app-dialog .app-dialog-btn").nth(i).click(); await page.waitForSelector("dialog.app-dialog", { state: "detached" }); };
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
    const outside = async () => {
      const p = await page.evaluate(() => {
        const v = docViewportEl.getBoundingClientRect(), r = document.querySelector(".compose-pop-form").getBoundingClientRect();
        return { x: v.left + v.width / 2, y: r.bottom + 20 < Math.min(v.bottom, innerHeight) ? r.bottom + 12 : r.top - 12 };
      });
      await (touch ? page.touchscreen.tap(p.x, p.y) : page.mouse.click(p.x, p.y));
    };
    const now = (sel) => page.evaluate((sel) => { const f = /** @type {any} */ (document.querySelector(sel)); return { text: f ? f.value ?? f.textContent : null, focus: !!f && document.activeElement === f, ask: document.querySelector("dialog.app-dialog")?.textContent || "" }; }, sel);
    const answer = async (i) => { await page.locator("dialog.app-dialog .app-dialog-btn").nth(i).click(); await page.waitForSelector("dialog.app-dialog", { state: "detached" }); };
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
  const parts = { rozmiar, obok, tekst, plik, link };
  for (const [name, run] of Object.entries(parts)) if (!process.env.ONLY || process.env.ONLY === name) await run();
  fs.rmSync(FILE, { force: true });
  console.log(failed ? `❌  okienka (${ENGINE}): ${failed} porażek` : `✅  okienka (${ENGINE})`);
  process.exit(failed ? 1 : 0);
})().catch((e) => { console.error("❌  okienka:", e.message || e); process.exit(1); });
