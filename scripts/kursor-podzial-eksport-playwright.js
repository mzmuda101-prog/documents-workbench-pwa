// kursor-podzial-eksport-playwright.js — regresja dla błędów 3, 5, 6, 7 i 9:
// - powrót kursora i zaznaczenia po palecie poleceń, szukaniu, oknie linku i menu (3, 9)
// - Ctrl/⌘+Enter na pustej linii i „Podział strony przed” w oknie Akapit + Cofnij/Ponów (7)
// - nadanie stylu i „Wyczyść formatowanie” nie kasują podziału strony + Cofnij/Ponów (6)
// - eksport TXT, Markdown i HTML zachowuje łamanie linii, przypisy, pogrubienie i kursywę (5)

const fs = require("fs");
const { createTestPage, bootApp, assertNoErrors } = require("./docx-test-helpers");

const ENGINE = process.env.ENGINE === "webkit" ? "webkit" : "chromium";
// Klawisz bierzemy z aplikacji, nie z systemu maszyny: WebKit z Playwrighta także na Linuksie przedstawia się jako Safari na Macu (⌘)
let isMac = false;
let MOD = "Control";
const results = [];
const check = (name, ok, detail) => {
  results.push({ name, ok: !!ok, detail: detail || "" });
  console.log((ok ? "PASS" : "FAIL"), name, ok ? "" : `— ${detail}`);
};

async function newBlankDoc(page) {
  await bootApp(page);
  await page.getByRole("button", { name: "Nowy dokument", exact: true }).first().click();
  await page.getByRole("button", { name: /Pusty dokument/ }).click();
  await page.waitForSelector(".docx-preview-host p.docx-editable-p", { timeout: 15000 });
  await page.waitForTimeout(400);
}

async function getParas(page) {
  return page.evaluate(() =>
    [...document.querySelectorAll(".docx-preview-host section.docx > article > p")].map((p) =>
      (p.textContent || "").replace(/\uFEFF/g, "")
    )
  );
}

async function placeCaretAtEndOfPara(page, idx) {
  const p = page.locator(".docx-preview-host section.docx > article > p").nth(idx);
  await p.click();
  await page.keyboard.press("End");
  await page.waitForTimeout(150);
}

async function selectWordInPara(page, idx, word) {
  await page.evaluate(({ idx, word }) => {
    const p = document.querySelectorAll(".docx-preview-host section.docx > article > p")[idx];
    if (!p) throw new Error("Missing para " + idx);
    const host = p.closest(".docx-edit-root") || p;
    host.focus({ preventScroll: true });
    const w = document.createTreeWalker(p, NodeFilter.SHOW_TEXT);
    for (let n = w.nextNode(); n; n = w.nextNode()) {
      const pos = n.data.indexOf(word);
      if (pos >= 0) {
        const r = document.createRange();
        r.setStart(n, pos);
        r.setEnd(n, pos + word.length);
        const sel = window.getSelection();
        sel.removeAllRanges();
        sel.addRange(r);
        return;
      }
    }
    throw new Error("Word not found: " + word);
  }, { idx, word });
  await page.waitForTimeout(150);
}

// Koniec zmiany w pliku i przerysowania (w trakcie na stronie są dwie kopie dokumentu: stara i rysowana w tle)
const idle = (page) => page.waitForFunction(() => document.getElementById("loadingOverlay")?.classList.contains("hidden")
  && !inlineLocksPending && !inlineStructuralPending && !typingHeld() && !dwbUndo.isBusy(), null, { timeout: 20000 });

async function waitPages(page, expected, timeout = 4000) {
  await idle(page);
  try {
    await page.waitForFunction(
      (n) => document.querySelectorAll(".docx-preview-host section.docx").length === n,
      expected,
      { timeout }
    );
  } catch (_) {}
  return page.evaluate(() => ({
    cards: document.querySelectorAll(".docx-preview-host section.docx").length,
    chip: document.getElementById("statusPage")?.textContent?.trim() || "",
  }));
}

async function downloadExport(page, btnId) {
  await page.evaluate(async () => {
    dwbShortcuts.openToolPanel("panel-export");
    const det = document.getElementById("panel-export");
    if (det) det.open = true;
    await ensureLazyFeature(PANEL_LAZY_FEATURE["panel-export"]);
  });
  await page.waitForTimeout(400);
  const [dl] = await Promise.all([
    page.waitForEvent("download"),
    page.evaluate((id) => document.getElementById(id).click(), btnId),
  ]);
  const p = await dl.path();
  const text = fs.readFileSync(p, "utf8");
  // zamknij backstage jeśli otwarty
  await page.evaluate(() => { if (typeof dwbBackstage !== "undefined" && dwbBackstage?.isOpen()) dwbBackstage.close({ refocus: false }); });
  await page.waitForTimeout(200);
  return text;
}

async function run() {
  const { browser, page, errors } = await createTestPage(undefined, { engine: ENGINE });
  await bootApp(page);
  isMac = await page.evaluate(() => dwbShortcuts.isApple);
  MOD = isMac ? "Meta" : "Control";

  // ── 1. KURSOR I ZAZNACZENIE (błędy 3 i 9) ──────────────────────────────────
  await newBlankDoc(page);
  await page.keyboard.type("Pierwszy akapit dokumentu");
  await page.keyboard.press("Enter");
  await page.keyboard.type("Drugi akapit z wyrazem celowym.");
  await page.keyboard.press("Enter");
  await page.keyboard.type("Trzeci akapit koncowy.");
  await page.waitForTimeout(600);

  // 1a. Paleta (Shift+Mod+P) -> Esc
  await placeCaretAtEndOfPara(page, 2);
  await page.keyboard.press(`${MOD}+Shift+P`);
  await page.waitForSelector("#cmdPaletteInput", { state: "visible", timeout: 4000 });
  await page.keyboard.press("Escape");
  await page.waitForTimeout(200);
  await page.keyboard.type(" [A1]");
  await page.waitForTimeout(250);
  let ps = await getParas(page);
  check("3a: paleta (skrót) + Esc wraca do kursora w 3. akapicie", ps[2]?.includes("[A1]") && !ps[0]?.includes("[A1]"), JSON.stringify(ps));

  // 1b. Paleta -> klik poza paletą
  await placeCaretAtEndOfPara(page, 2);
  await page.keyboard.press(`${MOD}+Shift+P`);
  await page.waitForSelector("#cmdPaletteInput", { state: "visible", timeout: 4000 });
  await page.mouse.click(20, 400);
  await page.waitForTimeout(200);
  await page.keyboard.type(" [A2]");
  await page.waitForTimeout(250);
  ps = await getParas(page);
  check("3b: paleta + klik obok wraca do kursora", ps[2]?.includes("[A2]") && !ps[0]?.includes("[A2]"), JSON.stringify(ps));

  // 1c. Paleta otwarta przyciskiem -> Esc
  await placeCaretAtEndOfPara(page, 2);
  await page.click("#cmdPaletteBtn");
  await page.waitForSelector("#cmdPaletteInput", { state: "visible", timeout: 4000 });
  await page.keyboard.press("Escape");
  await page.waitForTimeout(200);
  await page.keyboard.type(" [A3]");
  await page.waitForTimeout(250);
  ps = await getParas(page);
  check("3c: paleta otwarta przyciskiem + Esc wraca do kursora", ps[2]?.includes("[A3]") && !ps[0]?.includes("[A3]"), JSON.stringify(ps));

  // 1d. Paleta -> polecenie nieprzenoszące kursora (znaki formatowania)
  await placeCaretAtEndOfPara(page, 2);
  await page.keyboard.press(`${MOD}+Shift+P`);
  await page.waitForSelector("#cmdPaletteInput", { state: "visible", timeout: 4000 });
  await page.keyboard.type("znaki formatowania");
  await page.waitForTimeout(200);
  await page.keyboard.press("Enter");
  await page.waitForTimeout(300);
  await page.keyboard.type(" [A4]");
  await page.waitForTimeout(250);
  ps = await getParas(page);
  check("3d: paleta -> znaki formatowania wraca do kursora", ps[2]?.includes("[A4]") && !ps[0]?.includes("[A4]"), JSON.stringify(ps));
  // wyłącz znaki formatowania z powrotem
  await page.keyboard.press(`${MOD}+Shift+P`);
  await page.waitForSelector("#cmdPaletteInput", { state: "visible", timeout: 4000 });
  await page.keyboard.type("znaki formatowania");
  await page.waitForTimeout(150);
  await page.keyboard.press("Enter");
  await page.waitForTimeout(200);

  // 1e. Paleta -> polecenie przenoszące fokus (Znajdź) zachowuje swoje działanie
  await placeCaretAtEndOfPara(page, 2);
  await page.keyboard.press(`${MOD}+Shift+P`);
  await page.waitForSelector("#cmdPaletteInput", { state: "visible", timeout: 4000 });
  await page.keyboard.type("znajdz");
  await page.waitForTimeout(200);
  await page.keyboard.press("Enter");
  await page.waitForTimeout(400);
  const findFocused = await page.evaluate(() => document.activeElement?.id === "searchQuery" || document.activeElement?.id === "frReplace");
  check("3f: paleta -> Znajdź przenosi fokus do pola szukania (nie cofa do kursora)", findFocused, await page.evaluate(() => document.activeElement?.id || document.activeElement?.tagName));
  await page.keyboard.press("Escape");
  await page.waitForTimeout(200);

  // 1f. Paleta -> zachowanie zaznaczenia po Esc
  await selectWordInPara(page, 1, "celowym");
  await page.keyboard.press(`${MOD}+Shift+P`);
  await page.waitForSelector("#cmdPaletteInput", { state: "visible", timeout: 4000 });
  await page.keyboard.press("Escape");
  await page.waitForTimeout(200);
  const selAfterEsc = await page.evaluate(() => String(window.getSelection() || ""));
  check("3e: paleta + Esc przywraca zaznaczenie tekstu", selAfterEsc === "celowym", JSON.stringify(selAfterEsc));

  // 1f. Ctrl/⌘+F (wyszukiwanie) -> Esc
  await placeCaretAtEndOfPara(page, 2);
  await page.keyboard.press(`${MOD}+f`);
  await page.waitForTimeout(250);
  await page.keyboard.press("Escape");
  await page.waitForTimeout(250);
  await page.keyboard.type(" [F1]");
  await page.waitForTimeout(250);
  ps = await getParas(page);
  check("9a: Ctrl/⌘+F + Esc wraca do kursora", ps[2]?.includes("[F1]"), JSON.stringify(ps));

  // 1g. Ctrl/⌘+K (okno linku) -> Esc
  await placeCaretAtEndOfPara(page, 2);
  await page.keyboard.press(`${MOD}+k`);
  await page.waitForSelector(".compose-pop", { state: "visible", timeout: 4000 });
  await page.keyboard.press("Escape");
  await page.waitForTimeout(250);
  await page.keyboard.type(" [K1]");
  await page.waitForTimeout(250);
  ps = await getParas(page);
  check("9b: Ctrl/⌘+K (okno linku) + Esc wraca do kursora", ps[2]?.includes("[K1]"), JSON.stringify(ps));

  // 1h. Menu Tabela na wstążce -> Esc
  await placeCaretAtEndOfPara(page, 2);
  await page.getByRole("tab", { name: "Wstaw" }).click();
  await page.waitForTimeout(150);
  await page.getByRole("button", { name: /^Tabela/ }).first().click();
  await page.waitForSelector(".compose-pop", { state: "visible", timeout: 4000 });
  await page.keyboard.press("Escape");
  await page.waitForTimeout(250);
  await page.keyboard.type(" [T1]");
  await page.waitForTimeout(250);
  ps = await getParas(page);
  check("9c: wstążka Tabela + Esc wraca do kursora", ps[2]?.includes("[T1]"), JSON.stringify(ps));

  // 1i. Menu ⋯ -> Esc
  await placeCaretAtEndOfPara(page, 2);
  await page.click("#appMenuBtn");
  await page.waitForSelector("#appMenu", { state: "visible", timeout: 4000 });
  await page.keyboard.press("Escape");
  await page.waitForTimeout(250);
  await page.keyboard.type(" [M1]");
  await page.waitForTimeout(250);
  ps = await getParas(page);
  check("9d: menu ⋯ + Esc wraca do kursora", ps[2]?.includes("[M1]"), JSON.stringify(ps));

  // 1j. Regresja #2: paleta otwarta z pola Szukaj -> Esc wraca do pola Szukaj (nie do dokumentu)
  await placeCaretAtEndOfPara(page, 0);
  const p0Before = (await getParas(page))[0];
  await page.keyboard.press(`${MOD}+f`);
  await page.waitForTimeout(200);
  await page.keyboard.type("abc");
  await page.keyboard.press(`${MOD}+Shift+P`);
  await page.waitForSelector("#cmdPaletteInput", { state: "visible", timeout: 4000 });
  await page.keyboard.press("Escape");
  await page.waitForTimeout(200);
  await page.keyboard.type("@A");
  await page.waitForTimeout(200);
  const searchVal = await page.evaluate(() => document.getElementById("searchQuery")?.value || "");
  const p0After = (await getParas(page))[0];
  check("R2a: paleta z pola Szukaj + Esc wraca do pola Szukaj, dokument nietknięty", searchVal === "abc@A" && p0After === p0Before, JSON.stringify({ searchVal, p0Before, p0After }));
  await page.evaluate(() => { const el = document.getElementById("searchQuery"); if (el) { el.value = ""; el.dispatchEvent(new Event("input", { bubbles: true })); } });

  // 1k. Regresja #2b: paleta otwarta z okna komentarza nie zamyka go i zwraca fokus do komentarza
  await selectWordInPara(page, 1, "celowym");
  await page.evaluate(() => composeUi.openCommentForm());
  await page.waitForSelector(".compose-pop-comment .cf-rich, .compose-pop-comment textarea", { state: "visible", timeout: 4000 });
  await page.keyboard.type("Moj komentarz");
  await page.keyboard.press(`${MOD}+Shift+P`);
  await page.waitForSelector("#cmdPaletteInput", { state: "visible", timeout: 4000 });
  await page.keyboard.press("Escape");
  await page.waitForTimeout(200);
  await page.keyboard.type("!");
  await page.waitForTimeout(200);
  const cmtState = await page.evaluate(() => {
    const f = document.querySelector(".compose-pop-comment .cf-rich, .compose-pop-comment textarea");
    return { open: !!f, text: f ? (f.value ?? f.textContent ?? "") : "" };
  });
  check("R2b: paleta z komentarza + Esc zostawia okno otwarte i zwraca fokus", cmtState.open && cmtState.text.includes("Moj komentarz!"), JSON.stringify(cmtState));
  await page.keyboard.press("Escape"); // w komentarzu jest tekst, więc Esc pyta o zapis
  await page.locator("dialog.app-dialog .app-dialog-btn").nth(1).click(); // Nie zapisuj
  await page.waitForFunction(() => !document.querySelector("dialog.app-dialog, .compose-pop-comment"));

  // 1l. Regresja #3: Znajdź -> Enter -> Esc stawia kursor na znalezionym trafieniu
  await placeCaretAtEndOfPara(page, 0);
  await page.keyboard.press(`${MOD}+f`);
  await page.waitForTimeout(200);
  await page.keyboard.type("Trzeci");
  await page.keyboard.press("Enter");
  await page.waitForTimeout(400);
  await page.keyboard.press("Escape");
  await page.waitForTimeout(250);
  await page.keyboard.type("FIND_OK_");
  await page.waitForTimeout(250);
  ps = await getParas(page);
  check("R3: Znajdź -> Enter -> Esc stawia kursor na trafieniu (nie cofa do 1. akapitu)", ps[2]?.includes("FIND_OK_Trzeci") && !ps[0]?.includes("FIND_OK_"), JSON.stringify(ps));

  // 1m. Kursor postawiony po przejściu do trafienia gdzie indziej: ponowne Szukaj + Esc wraca do kursora, nie do starego trafienia
  await page.keyboard.press(`${MOD}+f`);
  await page.keyboard.type("Trzeci");
  await page.keyboard.press("Enter");
  await page.waitForFunction(() => frActiveIndex >= 0);
  await placeCaretAtEndOfPara(page, 0);
  await page.keyboard.press(`${MOD}+f`);
  await page.keyboard.press("Escape");
  await page.waitForTimeout(250);
  await page.keyboard.type("[TU]");
  await page.waitForTimeout(250);
  ps = await getParas(page);
  check("R3b: trafienie, klik w inny akapit, Szukaj + Esc: kursor zostaje w tym akapicie", ps[0]?.endsWith("[TU]"), JSON.stringify(ps));

  // 1n. Paleta zaraz po pisaniu (przeglądarka nie zdążyła zgłosić ruchu kursora): kursor za ostatnią literą
  await placeCaretAtEndOfPara(page, 0);
  await page.keyboard.type("SZYBKO");
  await page.keyboard.press(`${MOD}+Shift+P`);
  await page.waitForSelector("#cmdPaletteInput", { state: "visible", timeout: 4000 });
  await page.keyboard.press("Escape");
  await page.waitForTimeout(250);
  await page.keyboard.type("#");
  await page.waitForTimeout(250);
  ps = await getParas(page);
  check("3g: paleta tuż po pisaniu + Esc: kursor za ostatnią literą", ps[0]?.endsWith("SZYBKO#"), JSON.stringify(ps));

  // 1o. Menu ⋯ otwarte z pola Szukaj: po Esc litery nie trafiają do dokumentu
  await page.click("#searchQuery");
  await page.click("#appMenuBtn");
  await page.waitForSelector("#appMenu", { state: "visible", timeout: 4000 });
  await page.keyboard.press("Escape");
  await page.waitForTimeout(250);
  await page.keyboard.type("[MENU]");
  await page.waitForTimeout(250);
  ps = await getParas(page);
  check("9e: menu ⋯ z pola Szukaj + Esc: dokument nietknięty", !ps.join("").includes("[MENU]"), JSON.stringify(ps));

  // ── 2. PODZIAŁ STRONY NA PUSTEJ LINII + OKNO AKAPIT + STYL / WYCZYŚĆ (błędy 6 i 7) ──
  await newBlankDoc(page);
  await page.keyboard.type("Szanowni Panstwo,");
  await page.keyboard.press("Enter");
  await page.keyboard.type("Pozdrawiam.");
  await page.keyboard.press("Enter");
  await page.waitForTimeout(1200); // pusty akapit scalony w pliku (scenariusz o7/o8)
  await page.keyboard.press(`${MOD}+Enter`);
  let st = await waitPages(page, 2, 4000);
  await page.keyboard.type("Zalaczniki");
  await page.waitForTimeout(500);
  st = await waitPages(page, 2, 3000);
  check("7a: Ctrl/⌘+Enter na pustej linii od razu pokazuje 2 kartki i licznik /2", st.cards === 2 && /\/\s*2\b/.test(st.chip), JSON.stringify(st));

  // Sprawdź zgodność z podglądem wydruku
  await page.evaluate(() => dwbPrint.open());
  await page.waitForSelector(".pp-overlay .pp-sheet", { timeout: 15000 }).catch(() => {});
  const ppSheets = await page.evaluate(() => document.querySelectorAll(".pp-overlay .pp-sheet").length);
  check("7a-print: podgląd wydruku zgadza się z licznikiem (2 strony)", ppSheets === 2, `ppSheets=${ppSheets}`);
  await page.keyboard.press("Escape");
  await page.waitForFunction(() => !document.querySelector(".pp-overlay"), null, { timeout: 5000 }).catch(() => {});
  await placeCaretAtEndOfPara(page, 2);

  // 6a. Nadanie stylu Nagłówek 2 nie kasuje podziału strony
  await page.keyboard.press(`${MOD}+Alt+2`);
  await page.waitForTimeout(800);
  st = await waitPages(page, 2, 3000);
  const h2Ok = await page.evaluate(() => {
    const p = [...document.querySelectorAll(".docx-preview-host section.docx > article > p")].find((x) => x.textContent.includes("Zalaczniki"));
    return !!p && /heading|nag/i.test(p.className || "");
  });
  check("6a: Nagłówek 2 nie kasuje podziału strony", st.cards === 2 && h2Ok, JSON.stringify({ ...st, h2Ok }));

  // 6b. Wyczyść formatowanie nie kasuje podziału strony
  await page.getByRole("tab", { name: "Narzędzia główne" }).click().catch(() => {});
  await page.waitForTimeout(150);
  await page.getByRole("button", { name: "Wyczyść formatowanie" }).first().click();
  await page.waitForTimeout(800);
  st = await waitPages(page, 2, 3000);
  check("6b: Wyczyść formatowanie nie kasuje podziału strony", st.cards === 2, JSON.stringify(st));

  // 6c. Cofnij i Ponów po Wyczyść formatowanie
  await page.keyboard.press(`${MOD}+z`);
  await page.waitForTimeout(700);
  st = await waitPages(page, 2, 3000);
  check("6c: Cofnij po Wyczyść formatowanie zachowuje 2 strony", st.cards === 2, JSON.stringify(st));

  // 7b. Cofnij samego podziału strony wraca do 1 kartki, Ponów wraca do 2
  // Cofnij Nagłówek 2, potem wpisanie "Zalaczniki", potem podział strony (max 4 cofnięcia aż do 1 kartki)
  for (let i = 0; i < 4; i++) {
    await page.keyboard.press(`${MOD}+z`);
    await page.waitForTimeout(600);
    await idle(page);
    const c = await page.evaluate(() => document.querySelectorAll(".docx-preview-host section.docx").length);
    if (c === 1) break;
  }
  st = await waitPages(page, 1, 3000);
  check("7b: Cofnij podziału strony wraca do 1 kartki", st.cards === 1, JSON.stringify(st));

  await page.keyboard.press(isMac ? "Meta+Shift+z" : "Control+y");
  await page.waitForTimeout(800);
  st = await waitPages(page, 2, 3000);
  check("7c: Ponów podziału strony wraca do 2 kartek", st.cards === 2, JSON.stringify(st));

  // 7d. „Podział strony przed” w oknie Akapit (włącz i wyłącz)
  await newBlankDoc(page);
  await page.keyboard.type("Akapit pierwszy");
  await page.keyboard.press("Enter");
  await page.keyboard.type("Akapit drugi");
  await page.waitForTimeout(800);
  await page.evaluate(() => composeUi.openLayoutForm());
  await page.waitForSelector(".lf-break-before", { state: "visible", timeout: 4000 });
  await page.check(".lf-break-before");
  await page.click(".lf-ok");
  st = await waitPages(page, 2, 4000);
  check("7d: okno Akapit -> Podział strony przed od razu daje 2 kartki", st.cards === 2 && /\/\s*2\b/.test(st.chip), JSON.stringify(st));

  await page.keyboard.press(`${MOD}+z`);
  st = await waitPages(page, 1, 4000);
  check("7e: Cofnij po Podział strony przed wraca do 1 kartki", st.cards === 1, JSON.stringify(st));

  // ── 3. EKSPORT TXT, MD, HTML (błąd 5) ──────────────────────────────────────
  await newBlankDoc(page);
  await page.keyboard.type("Jan Kowalski");
  await page.keyboard.press("Shift+Enter");
  await page.keyboard.type("ul. Długa 1");
  await page.keyboard.press("Shift+Enter");
  await page.keyboard.type("00-001 Łódź");
  await page.keyboard.press("Enter");
  await page.keyboard.type("Ważne: ");
  await page.keyboard.press(`${MOD}+b`);
  await page.keyboard.type("termin");
  await page.keyboard.press(`${MOD}+b`);
  await page.keyboard.type(" oraz ");
  await page.keyboard.press(`${MOD}+i`);
  await page.keyboard.type("uwaga");
  await page.keyboard.press(`${MOD}+i`);
  await page.keyboard.type(" cena");
  await page.waitForTimeout(400);
  await page.getByRole("tab", { name: "Wstaw" }).click();
  await page.waitForTimeout(150);
  await page.getByRole("button", { name: "Przypis dolny" }).first().click();
  await page.waitForTimeout(1200);
  await page.keyboard.type("Z VAT 23%.");
  await page.waitForTimeout(1000);

  const txt = await downloadExport(page, "exTxtBtn");
  const md = await downloadExport(page, "exMdBtn");
  const html = await downloadExport(page, "exHtmlBtn");

  check(
    "5a: TXT zachowuje łamanie linii i dodaje przypis na końcu",
    txt.includes("Jan Kowalski\nul. Długa 1\n00-001 Łódź") && txt.includes("Z VAT 23%."),
    JSON.stringify(txt)
  );
  check(
    "5b: Markdown zachowuje łamanie linii, pogrubienie, kursywę i przypis",
    /Jan Kowalski(?:<br>|  \n)ul\. Długa 1(?:<br>|  \n)00-001 Łódź/.test(md) && md.includes("**termin**") && md.includes("*uwaga*") && md.includes("Z VAT 23%."),
    JSON.stringify(md)
  );
  check(
    "5c: HTML zachowuje <br>, <strong>/<b>, <em>/<i> i przypis",
    /Jan Kowalski<br\s*\/?>ul\. Długa 1<br\s*\/?>00-001 Łódź/.test(html)
      && /<(strong|b)>termin<\/\1>/.test(html)
      && /<(em|i)>uwaga<\/\1>/.test(html)
      && html.includes("Z VAT 23%."),
    html.slice(html.indexOf("<body>"))
  );

  // 5d. Wielostronicowy dokument z przypisem dolnym i końcowym (regresja #1)
  await newBlankDoc(page);
  await page.keyboard.type("Strona pierwsza");
  await page.getByRole("tab", { name: "Wstaw" }).click();
  await page.waitForTimeout(150);
  await page.getByRole("button", { name: "Przypis dolny" }).first().click();
  await page.waitForTimeout(1000);
  await page.keyboard.type("TRESC PRZYPISU DOLNEGO");
  await page.waitForTimeout(600);
  await placeCaretAtEndOfPara(page, 0);
  await page.keyboard.press("Enter");
  await page.keyboard.press(`${MOD}+Enter`);
  await waitPages(page, 2, 4000);
  await page.keyboard.type("Strona druga");
  await page.getByRole("tab", { name: "Wstaw" }).click();
  await page.waitForTimeout(150);
  await page.getByRole("button", { name: "Przypis końcowy" }).first().click();
  await page.waitForTimeout(1000);
  await page.keyboard.type("TRESC PRZYPISU KONCOWEGO");
  await page.waitForTimeout(800);

  const txtMp = await downloadExport(page, "exTxtBtn");
  const mdMp = await downloadExport(page, "exMdBtn");
  const htmlMp = await downloadExport(page, "exHtmlBtn");
  check(
    "R1: wielostronicowy eksport TXT/MD/HTML zawiera oba przypisy (dolny i końcowy)",
    txtMp.includes("TRESC PRZYPISU DOLNEGO") && txtMp.includes("TRESC PRZYPISU KONCOWEGO")
      && mdMp.includes("TRESC PRZYPISU DOLNEGO") && mdMp.includes("TRESC PRZYPISU KONCOWEGO")
      && htmlMp.includes("TRESC PRZYPISU DOLNEGO") && htmlMp.includes("TRESC PRZYPISU KONCOWEGO"),
    JSON.stringify({ txtMp, mdMp })
  );

  // 5e. Drobiazgi 1-3: MD flanking (**Uwaga:**tekst), Shift+Enter (# / -), nagłówek z <br>, tabela bez dubli i przypis w komórce
  const edgeRes = await page.evaluate(() => {
    const md1 = exportToMarkdown([
      { kind: "para", text: "Uwaga:tekst", runs: [{ text: "Uwaga:", bold: true }, { text: "tekst" }] },
      { kind: "para", text: "Linia 1\n# nie naglowek\n- nie lista", runs: [{ text: "Linia 1" }, { br: true }, { text: "# nie naglowek" }, { br: true }, { text: "- nie lista" }] },
      { kind: "heading", level: 2, text: "Tytul\nPodtytul", runs: [{ text: "Tytul" }, { br: true }, { text: "Podtytul" }] },
    ]);
    // komórka z dwoma akapitami i przypisem
    const td = document.createElement("td");
    td.innerHTML = '<p>Cena|netto</p><p>100<sup data-dwb-note="footnote:9">1</sup></p>';
    document.body.appendChild(td);
    const cell = exportCell(td);
    td.remove();
    const table = [{ kind: "table", rows: [[cell]] }];
    const notes = exportToHtmlBody([{ kind: "footnotes", items: [{ num: "1", text: "a", runs: [{ text: "a" }] }, { num: "i", text: "b", runs: [{ text: "b" }] }] }]);
    return { md1, cellTxt: cell.text, cellMd: exportToMarkdown(table).split("\n")[0], cellHtml: exportToHtmlBody(table), notes };
  });
  check(
    "R5: MD flanking (<strong>Uwaga:</strong>tekst), ucieczka #/-, nagłówek z <br>, komórka: dwa akapity osobno i odnośnik przypisu, przypis końcowy z numerem i",
    edgeRes.md1.includes("<strong>Uwaga:</strong>tekst")
      && edgeRes.md1.includes("\\# nie naglowek")
      && edgeRes.md1.includes("\\- nie lista")
      && edgeRes.md1.includes("## Tytul<br>Podtytul")
      && edgeRes.cellTxt === "Cena|netto 100[1]"
      && edgeRes.cellMd === "| Cena\\|netto<br>100[^1] |"
      && edgeRes.cellHtml.includes("<th>Cena|netto<br>100<sup>1</sup></th>")
      && edgeRes.notes.includes('<li value="1">a</li>') && edgeRes.notes.includes(">i. b</li>"),
    JSON.stringify(edgeRes)
  );

  // Sprawdź brak dublowania tabel w buildExportModel
  await newBlankDoc(page);
  await page.getByRole("tab", { name: "Wstaw" }).click();
  await page.waitForTimeout(150);
  await page.getByRole("button", { name: /^Tabela/ }).first().click();
  await page.waitForSelector('.compose-pop button[data-r="2"][data-c="2"]', { state: "visible", timeout: 4000 });
  await page.locator('.compose-pop button[data-r="2"][data-c="2"]').click();
  await page.waitForSelector(".docx-preview-host table td p", { timeout: 6000 });
  await page.waitForTimeout(400);
  await page.evaluate(() => {
    const cells = document.querySelectorAll(".docx-preview-host table td p");
    if (cells[0]) { cells[0].textContent = "UNIKALNA_KOMORKA_TABELI"; }
  });
  const tblTxt = await page.evaluate(async () => {
    await ensureLazyFeature(PANEL_LAZY_FEATURE["panel-export"]);
    return exportToTxt(buildExportModel());
  });
  // tabela w komórce: jej tekst raz (w komórce), nie jeszcze raz jako osobne wiersze i osobna tabela
  const nested = await page.evaluate(() => {
    const cell = document.querySelectorAll(".docx-preview-host table td")[1];
    cell.insertAdjacentHTML("beforeend", "<table><tbody><tr><td><p>W_SRODKU</p></td></tr></tbody></table>");
    return exportToTxt(buildExportModel()).split("W_SRODKU").length - 1;
  });
  check("R5-tbl2: tabela w komórce trafia do eksportu raz", nested === 1, String(nested));
  const tblCount = (tblTxt.match(/UNIKALNA_KOMORKA_TABELI/g) || []).length;
  check("R5-tbl: eksport nie dubluje treści tabeli", tblCount === 1, JSON.stringify({ tblCount, tblTxt }));

  assertNoErrors(errors, "kursor-podzial-eksport");
  await browser.close();

  // ── 4. TELEFON 390x844: zamknięcie palety bez fokusu w tekście (regresja #4) ──
  const mob = await createTestPage({ width: 390, height: 844 }, { engine: ENGINE, context: { hasTouch: true, isMobile: true } });
  await bootApp(mob.page);
  await newBlankDoc(mob.page);
  await mob.page.keyboard.type("Tekst na telefonie");
  await mob.page.waitForTimeout(400);
  // Zdejmij fokus z edytora (jak po schowaniu klawiatury)
  await mob.page.evaluate(() => {
    if (document.activeElement instanceof HTMLElement) document.activeElement.blur();
    window.getSelection()?.removeAllRanges();
  });
  await mob.page.waitForTimeout(200);
  await mob.page.click("#appMenuBtn");
  await mob.page.waitForSelector("#cmdPaletteMenuItem", { state: "visible", timeout: 4000 });
  await mob.page.click("#cmdPaletteMenuItem");
  await mob.page.waitForSelector("#cmdPaletteInput", { state: "visible", timeout: 4000 });
  await mob.page.click(".cp-close");
  await mob.page.waitForTimeout(250);
  const mobFocusAfterClose = await mob.page.evaluate(() => !!document.activeElement?.closest?.(".docx-edit-root, .docx-editable-p"));
  check("R4a: telefon 390px: zamknięcie palety (X) bez wcześniejszego fokusu nie wraca do tekstu", !mobFocusAfterClose, String(mobFocusAfterClose));

  await mob.page.click("#appMenuBtn");
  await mob.page.waitForSelector("#cmdPaletteMenuItem", { state: "visible", timeout: 4000 });
  await mob.page.click("#cmdPaletteMenuItem");
  await mob.page.waitForSelector("#cmdPaletteInput", { state: "visible", timeout: 4000 });
  await mob.page.keyboard.type("motyw");
  await mob.page.waitForTimeout(200);
  await mob.page.keyboard.press("Enter");
  await mob.page.waitForTimeout(250);
  const mobFocusAfterCmd = await mob.page.evaluate(() => !!document.activeElement?.closest?.(".docx-edit-root, .docx-editable-p"));
  check("R4b: telefon 390px: polecenie Motyw bez wcześniejszego fokusu nie wraca do tekstu", !mobFocusAfterCmd, String(mobFocusAfterCmd));
  assertNoErrors(mob.errors, "kursor-podzial-eksport-mobile");
  await mob.browser.close();

  const failed = results.filter((r) => !r.ok);
  console.log(`\nWynik (${browser.browserType().name()}): ${results.length - failed.length}/${results.length} OK`);
  if (failed.length) process.exit(1);
}

run().catch((e) => {
  console.error(e);
  process.exit(1);
});
