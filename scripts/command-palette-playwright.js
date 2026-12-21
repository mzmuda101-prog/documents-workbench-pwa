// command-palette-playwright.js — testy Palety poleceń (⌘K / Ctrl+K / Ctrl+Shift+P)
// oraz naprawy łamania słowa „Sugerowanie” w podglądzie edytora koła poleceń.
//
// Tryby uruchomienia:
//   node scripts/command-palette-playwright.js                   (desktop Chromium)
//   ENGINE=webkit node scripts/command-palette-playwright.js     (desktop WebKit)
//   MOBILE=1 ENGINE=webkit node scripts/command-palette-playwright.js (telefon 390×844 WebKit)
//   SHOTS_DIR=/path node scripts/command-palette-playwright.js   (zapis zrzutów ekranu)

const playwright = require("playwright");
const path = require("path");
const fs = require("fs");
const { APP_URL } = require("./docx-test-helpers");

const ENGINE = process.env.ENGINE === "webkit" ? "webkit" : "chromium";
const MOBILE = process.env.MOBILE === "1";
const SHOTS_DIR = process.env.SHOTS_DIR || "";
const MOD = process.platform === "darwin" ? "Meta" : "Control";
const SAMPLE = path.join(__dirname, "..", "docs", "samples", "przewodnik.docx");
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

const results = [];
const check = (name, ok, detail = "") => {
  results.push({ name, ok: !!ok, detail });
  const mark = ok ? "OK  " : "FAIL";
  console.log(`  [${mark}] ${name}${ok || !detail ? "" : ` — ${typeof detail === "string" ? detail : JSON.stringify(detail)}`}`);
};

async function run() {
  const browser = await playwright[ENGINE].launch({ headless: true });
  const viewport = MOBILE ? { width: 390, height: 844 } : { width: 1360, height: 900 };
  const context = await browser.newContext({
    serviceWorkers: "block",
    viewport,
    ...(MOBILE ? { screen: { width: 390, height: 844 }, hasTouch: true, isMobile: ENGINE === "chromium" } : {}),
  });
  await context.addInitScript(() => {
    sessionStorage.setItem("introPlayed", "true");
    localStorage.removeItem("dwb-cmd-palette-recent-v1");
  });
  const page = await context.newPage();
  const errors = [];
  page.on("pageerror", (e) => errors.push(`pageerror: ${e.message}`));
  page.on("console", (m) => { if (m.type() === "error") errors.push(`console.error: ${m.text()}`); });

  await page.goto(APP_URL, { waitUntil: "load" });
  await page.evaluate(() => document.getElementById("heroSplash")?.remove());
  await sleep(250);

  if (MOBILE) {
    // ── Telefon 390×844 ──
    await page.setInputFiles("#fileInput", [SAMPLE]);
    await page.waitForFunction(() => document.getElementById("loadingOverlay")?.classList.contains("hidden"), null, { timeout: 30000 });
    await sleep(350);

    // 1. Otwarcie z menu ⋯
    await page.click("#appMenuBtn");
    await sleep(120);
    const menuVis = await page.evaluate(() => {
      const el = document.getElementById("cmdPaletteMenuItem");
      if (!el) return null;
      const r = el.getBoundingClientRect();
      return { visible: r.width > 0 && r.height > 0, h: r.height };
    });
    check("telefon: pozycja Palety widoczna w menu ⋯", menuVis?.visible && menuVis.h >= 36, menuVis);

    await page.click("#cmdPaletteMenuItem");
    await sleep(80);
    const openInfo = await page.evaluate(() => {
      const bd = document.getElementById("cmdPaletteBackdrop");
      const dlg = bd?.querySelector(".cp-dialog");
      const inp = document.getElementById("cmdPaletteInput");
      const item = bd?.querySelector(".cp-item");
      const r = dlg?.getBoundingClientRect();
      return {
        open: !!bd && !bd.hidden,
        focused: document.activeElement === inp,
        fontSize: inp ? parseFloat(getComputedStyle(inp).fontSize) : 0,
        itemH: item ? item.getBoundingClientRect().height : 0,
        fitsWidth: !!r && r.left >= 0 && r.right <= window.innerWidth + 1,
        noHScroll: document.documentElement.scrollWidth <= window.innerWidth + 1,
      };
    });
    check("telefon: paleta otwarta, fokus w polu, font ≥16 px, cel ≥44 px, mieści się w 390 px",
      openInfo.open && openInfo.focused && openInfo.fontSize >= 16 && openInfo.itemH >= 44 && openInfo.fitsWidth && openInfo.noHScroll,
      openInfo);

    // Synonim bez polskich znaków na telefonie
    await page.fill("#cmdPaletteInput", "porownaj");
    await sleep(60);
    const firstId = await page.evaluate(() => document.querySelector("#cmdPaletteList .cp-item")?.dataset.cpId || "");
    check("telefon: wyszukiwanie synonimu „porownaj” → compare-docs", firstId === "compare-docs", firstId);

    if (SHOTS_DIR) {
      fs.mkdirSync(SHOTS_DIR, { recursive: true });
      await page.fill("#cmdPaletteInput", "");
      await sleep(60);
      await page.screenshot({ path: path.join(SHOTS_DIR, `palette-mobile-390-${ENGINE}.png`) });
    }

    // Zamknięcie przyciskiem Esc
    await page.click(".cp-close");
    await sleep(60);
    check("telefon: przycisk zamyka paletę", await page.evaluate(() => !!document.getElementById("cmdPaletteBackdrop")?.hidden));
  } else {
    // ── Desktop (1360×900) ──
    // 1. Otwarcie skrótem Ctrl/⌘+K na ekranie startowym (bez dokumentu) + 0 ms animacji
    await page.keyboard.press(`${MOD}+KeyK`);
    const instant = await page.evaluate(() => {
      const bd = document.getElementById("cmdPaletteBackdrop");
      const dlg = bd?.querySelector(".cp-dialog");
      const bdCs = bd ? getComputedStyle(bd) : null;
      const dlgCs = dlg ? getComputedStyle(dlg) : null;
      return {
        open: !!bd && !bd.hidden,
        focused: document.activeElement === document.getElementById("cmdPaletteInput"),
        bdTrans: bdCs?.transitionDuration || "",
        dlgTrans: dlgCs?.transitionDuration || "",
        bdAnim: bdCs?.animationDuration || "",
        dlgAnim: dlgCs?.animationDuration || "",
      };
    });
    check("ekran startowy: Ctrl/⌘+K otwiera paletę natychmiast (0 ms animacji)",
      instant.open && instant.focused && instant.bdTrans === "0s" && instant.dlgTrans === "0s" && instant.bdAnim === "0s" && instant.dlgAnim === "0s",
      instant);

    // 2. Escape po kliknięciu w nagłówek grupy zamyka paletę
    await page.click(".cp-group-title");
    await page.keyboard.press("Escape");
    const closedAfterHeader = await page.evaluate(() => !!document.getElementById("cmdPaletteBackdrop")?.hidden);
    check("Escape po kliknięciu w nagłówek grupy zamyka paletę", closedAfterHeader);

    // 3. Otwarcie przyciskiem na wstążce i brak dubla w menu ⋯ na desktopie
    const btnCheck = await page.evaluate(() => {
      const b = document.getElementById("cmdPaletteBtn");
      const mi = document.getElementById("cmdPaletteMenuItem");
      return {
        btnVisible: !!b && b.getBoundingClientRect().width > 0,
        menuHiddenOnDesk: !!mi && getComputedStyle(mi).display === "none",
      };
    });
    check("desktop: przycisk na wstążce widoczny, bez dubla w menu ⋯", btnCheck.btnVisible && btnCheck.menuHiddenOnDesk, btnCheck);

    await page.click("#cmdPaletteBtn");
    check("kliknięcie przycisku na wstążce otwiera paletę", await page.evaluate(() => !document.getElementById("cmdPaletteBackdrop")?.hidden));

    // 4. Synonimy PL/EN bez diakrytyków
    const synonymCases = [
      ["skan", "photo-ocr"],
      ["ocr", "photo-ocr"],
      ["porownaj", "compare-docs"],
      ["diff", "compare-docs"],
      ["recenzja", "suggest-mode"],
      ["sledz zmiany", "suggest-mode"],
      ["kolko", "wheel-editor"],
      ["ciemny", "toggle-theme"],
    ];
    for (const [q, expected] of synonymCases) {
      await page.fill("#cmdPaletteInput", q);
      const ids = await page.evaluate(() => [...document.querySelectorAll("#cmdPaletteList .cp-item")].slice(0, 3).map((b) => b.dataset.cpId));
      check(`synonim „${q}” → zawiera ${expected}`, ids.includes(expected), ids);
    }

    // 5. Ostatnio używane (uruchomienie „Przełącz motyw” i ponowne otwarcie)
    await page.fill("#cmdPaletteInput", "ciemny");
    await page.keyboard.press("Enter");
    await sleep(60);
    const themeAfter = await page.evaluate(() => ({
      theme: document.documentElement.getAttribute("data-theme"),
      recent: JSON.parse(localStorage.getItem("dwb-cmd-palette-recent-v1") || "[]"),
    }));
    check("wykonanie polecenia zapisuje je w Ostatnio używanych (localStorage)", themeAfter.recent[0] === "toggle-theme", themeAfter);

    // Przywróć motyw jasny do kolejnych testów i zrzutów
    await page.evaluate(() => { if (typeof setThemePref === "function") setThemePref("light"); });
    await page.keyboard.press(`${MOD}+KeyK`);
    const firstSec = await page.evaluate(() => document.querySelector("#cmdPaletteList .cp-item")?.dataset.cpSec || "");
    check("przy pustym polu sekcja Ostatnio używane jest na górze", firstSec === "recent", firstSec);
    await page.keyboard.press("Escape");

    // 6. Załaduj dokument przewodnik.docx — nagłówki, skok, XSS i kolizja Ctrl/⌘+K z Linkiem
    await page.setInputFiles("#fileInput", [SAMPLE]);
    await page.waitForFunction(() => document.getElementById("loadingOverlay")?.classList.contains("hidden"), null, { timeout: 30000 });
    await sleep(350);

    // W Czytaniu Ctrl/⌘+K otwiera paletę i pokazuje sekcję Nagłówki dokumentu
    await page.keyboard.press(`${MOD}+KeyK`);
    const headingsInfo = await page.evaluate(() => {
      const items = [...document.querySelectorAll('#cmdPaletteList .cp-item[data-cp-sec="headings"]')];
      return {
        open: !document.getElementById("cmdPaletteBackdrop")?.hidden,
        count: items.length,
        firstLabel: items[0]?.querySelector(".cp-item-label")?.textContent || "",
      };
    });
    check("Czytanie: Ctrl/⌘+K otwiera paletę i pokazuje sekcję Nagłówki dokumentu", headingsInfo.open && headingsInfo.count >= 2, headingsInfo);

    if (SHOTS_DIR) {
      fs.mkdirSync(SHOTS_DIR, { recursive: true });
      await page.screenshot({ path: path.join(SHOTS_DIR, `palette-desktop-${ENGINE}.png`) });
    }

    // Skok do nagłówka z palety
    const targetHeading = headingsInfo.firstLabel;
    await page.fill("#cmdPaletteInput", targetHeading.slice(0, 12));
    await page.evaluate(() => {
      const h = document.querySelector('#cmdPaletteList .cp-item[data-cp-sec="headings"]');
      if (h) h.click();
    });
    await sleep(120);
    const jumped = await page.evaluate(() => ({
      closed: !!document.getElementById("cmdPaletteBackdrop")?.hidden,
      hasActiveHit: !!document.querySelector(".docx-preview-host .search-hit-active"),
    }));
    check("kliknięcie nagłówka w palecie zamyka paletę i skacze do nagłówka", jumped.closed && jumped.hasActiveHit, jumped);

    // 7. Bezpieczeństwo XSS z nagłówka dokumentu
    const xssPayload = '<img src=x onerror="window.__dwbPaletteXss=1">Nagłówek XSS';
    await page.evaluate((payload) => {
      window.__dwbPaletteXss = 0;
      if (typeof documentStructure !== "undefined" && documentStructure?.outline) {
        documentStructure.outline.unshift({
          id: "xss-test-h1",
          type: "heading",
          level: 1,
          label: payload,
          preview: payload,
          el: document.querySelector(".docx-preview-host p"),
        });
      }
    }, xssPayload);
    await page.keyboard.press(`${MOD}+KeyK`);
    await page.fill("#cmdPaletteInput", "Naglowek XSS");
    await sleep(60);
    const xssCheck = await page.evaluate(() => {
      const lbl = document.querySelector('#cmdPaletteList .cp-item[data-cp-sec="headings"] .cp-item-label');
      return {
        executed: window.__dwbPaletteXss === 1,
        hasImgTag: !!lbl?.querySelector("img"),
        text: lbl?.textContent || "",
      };
    });
    check("XSS: treść nagłówka renderowana przez textContent bez wykonania HTML/JS",
      !xssCheck.executed && !xssCheck.hasImgTag && xssCheck.text.includes("<img src=x"),
      xssCheck);
    await page.keyboard.press("Escape");

    // 8. Kolizja Ctrl/⌘+K w trybie Edycja: z kursorem w akapicie otwiera Link, a Ctrl/⌘+Shift+P otwiera Paletę!
    await page.evaluate(() => document.querySelector('.mode-btn[data-mode="edit"]')?.click());
    await sleep(400);
    await page.evaluate(() => {
      const p = document.querySelector(".docx-preview-host p.docx-editable-p");
      if (p) {
        p.focus({ preventScroll: true });
        const r = document.createRange();
        r.selectNodeContents(p);
        r.collapse(false);
        const s = window.getSelection();
        s.removeAllRanges();
        s.addRange(r);
      }
    });
    await page.keyboard.press(`${MOD}+KeyK`);
    await sleep(150);
    const linkVsPalette = await page.evaluate(() => ({
      linkOpen: !!document.querySelector(".compose-pop-link"),
      paletteOpen: !document.getElementById("cmdPaletteBackdrop")?.hidden,
    }));
    check("Edycja (kursor w tekście): Ctrl/⌘+K otwiera Link, nie koliduje z Paletą", linkVsPalette.linkOpen && !linkVsPalette.paletteOpen, linkVsPalette);
    await page.keyboard.press("Escape");
    await sleep(100);

    await page.keyboard.press(`${MOD}+Shift+KeyP`);
    const shiftPOpen = await page.evaluate(() => !document.getElementById("cmdPaletteBackdrop")?.hidden);
    check("Edycja (kursor w tekście): Ctrl/⌘+Shift+P otwiera Paletę poleceń", shiftPOpen);

    // Regresja: przy otwartej palecie w Edycji Ctrl/⌘+K zamyka paletę i NIE otwiera formularza linku
    await page.keyboard.press(`${MOD}+KeyK`);
    await sleep(100);
    const closeWithoutLink = await page.evaluate(() => ({
      paletteClosed: !!document.getElementById("cmdPaletteBackdrop")?.hidden,
      linkOpen: !!document.querySelector(".compose-pop-link, .lf-text, .lf-url"),
    }));
    check("Edycja (otwarta paleta): Ctrl/⌘+K zamyka paletę bez otwierania formularza linku",
      closeWithoutLink.paletteClosed && !closeWithoutLink.linkOpen, closeWithoutLink);

    // Regresja: po wyjściu fokusu z tekstu (Escape → docViewport) Ctrl/⌘+K otwiera Paletę, a nie Link
    await page.keyboard.press("Escape");
    await sleep(80);
    await page.keyboard.press(`${MOD}+KeyK`);
    await sleep(80);
    const outsideTextK = await page.evaluate(() => ({
      paletteOpen: !document.getElementById("cmdPaletteBackdrop")?.hidden,
      linkOpen: !!document.querySelector(".compose-pop-link, .lf-text, .lf-url"),
    }));
    check("Edycja (poza tekstem po Esc): Ctrl/⌘+K otwiera Paletę poleceń, nie Link",
      outsideTextK.paletteOpen && !outsideTextK.linkOpen, outsideTextK);
    await page.keyboard.press("Escape");

    // 9. Podgląd edytora koła poleceń: podpis „Sugerowanie” nie łamie się w połowie słowa
    await page.evaluate(() => { if (typeof dwbQuickWheel !== "undefined" && dwbQuickWheel?.openEditor) dwbQuickWheel.openEditor(); });
    await sleep(300);
    const wheelCheck = await page.evaluate(() => {
      const lbl = [...document.querySelectorAll(".qwe .qw-item .qw-lbl")].find((el) => /Sugerowanie/i.test(el.textContent || ""));
      if (!lbl) return { found: false };
      const cs = getComputedStyle(lbl);
      const probe = document.createElement("span");
      probe.style.cssText = `position:absolute;visibility:hidden;white-space:nowrap;font:${cs.font};letter-spacing:${cs.letterSpacing}`;
      probe.textContent = "Sugerowanie";
      document.body.append(probe);
      const wordW = probe.getBoundingClientRect().width;
      probe.remove();
      return {
        found: true,
        text: lbl.textContent,
        wordW: Math.round(wordW * 10) / 10,
        clientW: lbl.clientWidth,
        scrollH: lbl.scrollHeight,
        clientH: lbl.clientHeight,
        fits: wordW <= lbl.clientWidth + 0.5 && lbl.scrollHeight <= lbl.clientHeight + 1,
      };
    });
    check("edytor koła: podpis „Sugerowanie” nie łamie się w połowie słowa", wheelCheck.found && wheelCheck.fits, wheelCheck);

    if (SHOTS_DIR) {
      await page.screenshot({ path: path.join(SHOTS_DIR, `wheel-editor-sugerowanie-${ENGINE}.png`) });
    }
    await page.click(".qwe-done");
  }

  check("brak błędów JS (pageerror / console.error)", errors.length === 0, errors);

  await browser.close();
  const failed = results.filter((r) => !r.ok);
  console.log(`\ncommand-palette-playwright (${ENGINE}${MOBILE ? " mobile-390" : " desktop"}): ${results.length - failed.length}/${results.length} OK`);
  process.exit(failed.length ? 1 : 0);
}

run().catch((err) => {
  console.error(err);
  process.exit(1);
});
