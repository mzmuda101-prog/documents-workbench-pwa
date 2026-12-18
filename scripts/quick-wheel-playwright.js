// quick-wheel-playwright.js — szybkie koło poleceń (app/quick-wheel.js + quick-wheel-docs.js) w Documents Workbench.
//
// Środkowy przycisk: szybki klik zostawia koło (wybór kliknięciem po kącie), przeciągnięcie i puszczenie wybiera
// od razu (także daleko poza obręczą), martwa strefa = nic. Przytrzymane Q (touchpad Maca / iPad): wybór po
// puszczeniu; krótkie Q i szybkie „qw” nic nie tracą (pole Szukaj, akapit w Edycji, skróty Worda);
// w Edycji z kursorem w tekście Q pisze. Esc, klik poza, klawiatura, fokus, klamra do okna, wyszarzone polecenia
// bez pliku, karty dokumentów (środkowy przycisk nadal zamyka kartę), okno dialogowe blokuje koło,
// polecenia: Nawigacja, Szukaj, Czytanie ⇄ Edycja, Drukuj / PDF, Tabela przy kole, ogranicz ruch.
// Koło 2.0: kotwice (Szukaj u góry, Zapisz na dole) stoją zawsze, 4 polecenia boczne zależą od miejsca kliknięcia
// (zwykły tekst, zaznaczenie, nagłówek, tabela, obraz, Czytanie…), środkowy przycisk nie kasuje zaznaczenia,
// polecenia tabeli i obrazu działają na elemencie pod kołem, wysuwanie wycinka i podpowiedź po 400 ms.
// ENGINE=webkit — Safari. MOBILE=1 — telefon 390 px: koła nie ma (środkowy przycisk, Q) — patrz też quick-wheel-touch.
const pw = require("playwright");
const path = require("path");
const { APP_URL } = require("./docx-test-helpers");

const ENGINE = process.env.ENGINE === "webkit" ? "webkit" : "chromium";
const MOBILE = process.env.MOBILE === "1";
const SAMPLE = path.join(__dirname, "..", "docs", "samples", "przewodnik.docx");
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

async function boot(browser, { file = true, reduced = false, files = [SAMPLE] } = {}) {
  const context = await browser.newContext({
    serviceWorkers: "block", viewport: MOBILE ? { width: 390, height: 844 } : { width: 1280, height: 800 }, reducedMotion: reduced ? "reduce" : "no-preference",
    ...(MOBILE ? { screen: { width: 390, height: 844 }, hasTouch: true } : {}),
  });
  await context.addInitScript((mobile) => {
    sessionStorage.setItem("introPlayed", "true");
    if (mobile) { // telefon: dotyk jako główne wejście (Playwright hasTouch nie przestawia „pointer: coarse”)
      const real = window.matchMedia.bind(window);
      window.matchMedia = (q) => { const m = real(q); const over = q === "(pointer: coarse)" ? true : q === "(any-pointer: fine)" ? false : null; return over === null ? m : new Proxy(m, { get: (t, k) => (k === "matches" ? over : typeof t[k] === "function" ? t[k].bind(t) : t[k]) }); };
    }
  }, MOBILE);
  const page = await context.newPage();
  const errors = [];
  page.on("pageerror", (e) => errors.push("pageerror: " + e.message));
  await page.goto(APP_URL, { waitUntil: "load" });
  await page.evaluate(() => { document.getElementById("heroSplash")?.remove(); localStorage.removeItem("dwb-quick-wheel-v1"); });
  if (file) {
    await page.setInputFiles("#fileInput", files);
    await page.waitForFunction(() => document.getElementById("loadingOverlay")?.classList.contains("hidden"), null, { timeout: 30000 });
    await page.evaluate(() => document.querySelectorAll(".toast").forEach((t) => t.remove()));
  }
  await sleep(500);
  return { context, page, errors };
}

const info = (page) => page.evaluate(() => {
  const root = document.querySelector(".qw");
  const items = [...document.querySelectorAll(".qw-item")];
  const r = document.querySelector(".qw-disc")?.getBoundingClientRect();
  return {
    state: root?.dataset.state || "none", ids: items.map((b) => b.dataset.id), active: document.querySelector(".qw-item[data-active]")?.dataset.id || "",
    center: document.querySelector(".qw-center-txt")?.textContent || "", off: items.filter((b) => b.getAttribute("aria-disabled") === "true").map((b) => b.dataset.id),
    role: document.querySelector(".qw-disc")?.getAttribute("role"), roles: items.every((b) => b.getAttribute("role") === "menuitem"),
    rect: r ? { l: r.left, t: r.top, r: r.right, b: r.bottom, cx: (r.left + r.right) / 2, cy: (r.top + r.bottom) / 2 } : null, bodyOpen: document.body.classList.contains("qw-open"),
  };
});
const settle = () => sleep(330);
const railOn = (page, key) => page.evaluate((k) => document.getElementById("rbRail")?.querySelector(`[data-rail="${k}"]`)?.getAttribute("aria-pressed") === "true", key);
const closeRail = async (page) => { await page.evaluate(() => { const r = typeof dwbRail !== "undefined" ? dwbRail : null; r?.close?.(); }); await sleep(500); }; // panel zamyka się z animacją; zmiana układu zamknęłaby koło (resize)
const hist = (page) => page.evaluate(() => JSON.parse(localStorage.getItem("dwb-quick-wheel-v1") || "[]"));
const isReading = (page) => page.evaluate(() => document.getElementById("readMode").checked);
const setMode = async (page, m) => { await page.evaluate((x) => document.querySelector(`.mode-btn[data-mode="${x}"]`).click(), m); await sleep(500); };

async function run() {
  const browser = await pw[ENGINE].launch({ headless: true });
  const results = [];
  const check = (name, ok, detail = "") => results.push({ name, ok: !!ok, detail: typeof detail === "string" ? detail : JSON.stringify(detail) });
  const mid = (page, type) => page.mouse[type]({ button: "middle" });
  const midClick = async (page, x, y) => { await page.mouse.move(x, y); await mid(page, "down"); await sleep(60); await mid(page, "up"); await settle(); };

  // ── telefon: koła nie ma ────────────────────────────────────────────────────
  if (MOBILE) {
    const { context, page, errors } = await boot(browser);
    await midClick(page, 195, 400);
    check("telefon: środkowy przycisk nie otwiera koła", (await info(page)).state === "none" || (await info(page)).state === "closed", await info(page));
    await page.mouse.move(195, 400);
    await page.keyboard.down("q"); await sleep(450); const t = await info(page); await page.keyboard.up("q");
    check("telefon: przytrzymane Q nie otwiera koła", t.state !== "open", t);
    check("telefon: bez błędów", errors.length === 0, errors);
    await context.close(); await browser.close();
    return finish(results);
  }

  // ── bez pliku: polecenia wyszarzone ─────────────────────────────────────────
  {
    const { context, page } = await boot(browser, { file: false });
    await midClick(page, 600, 400);
    const a = await info(page);
    check("bez pliku: koło otwarte (szybki klik zostawia je)", a.state === "open", a);
    check("bez pliku: kotwice Szukaj i Zapisz wyszarzone, cztery polecenia miejsca (Otwórz, Nowy, Przewodnik, Skróty) aktywne", a.off.includes("find") && a.off.includes("save") && !["open", "newDoc", "guide", "shortcuts"].some((x) => a.off.includes(x)) && a.ids[1] === "open" && a.ids[2] === "newDoc" && a.ids[6] === "guide" && a.ids[7] === "shortcuts", a);
    await context.close();
  }

  // ── z plikiem (Czytanie) ────────────────────────────────────────────────────
  const { context, page, errors } = await boot(browser);
  await page.evaluate(() => { window.__dp = null; window.addEventListener("mousedown", (e) => { if (e.button === 1) window.__dp = e.defaultPrevented; }); document.addEventListener("quickwheel:open", (e) => { window.__qctx = e.detail?.context?.docs || ""; }); });
  const qctx = () => page.evaluate(() => window.__qctx);
  await page.mouse.move(640, 420);
  await mid(page, "down"); await sleep(100);
  check("środkowy przycisk: mousedown ma preventDefault (bez autoprzewijania)", await page.evaluate(() => window.__dp));
  await mid(page, "up"); await settle();
  let a = await info(page);
  check("szybki klik: koło zostaje otwarte", a.state === "open" && a.bodyOpen, a);
  check("role: menu i menuitem", a.role === "menu" && a.roles, a);
  check("Czytanie: góra Szukaj, dół Zapisz (kotwice), 4 polecenia miejsca, 2 ostatnie w dolnych skosach (podpowiedzi: Zamień, Sugerowanie)", /^reading|readSel|readImage$/.test(await qctx()) && a.ids[0] === "find" && a.ids[4] === "save" && a.ids[3] === "replace" && a.ids[5] === "suggest" && new Set(a.ids).size === 8, { ids: a.ids, ctx: await qctx() });
  check("Czytanie (akapit): Nawigacja, Drukuj, Edycja, Statystyki", (await qctx()) !== "reading" || a.ids.join() === "find,nav,print,replace,save,suggest,mode,stats", a.ids);
  check("w Czytaniu żaden z ośmiu wycinków nie jest wyszarzony", a.off.length === 0, a.off);
  check("koło wycentrowane na kursorze", Math.abs(a.rect.cx - 640) < 2 && Math.abs(a.rect.cy - 420) < 2, a.rect);
  const label = await page.evaluate(() => [...document.querySelectorAll(".qw-item")].map((b) => b.getAttribute("aria-label")));
  check("podpisy w aria-label ze skrótem (Znajdź, Zapisz)", /Znajdź \(.*F\)/.test(label[0]) && /Zapisz \(.*S\)/.test(label[4]), label);

  await page.mouse.move(640 + 62, 420 - 62, { steps: 4 }); await sleep(120);
  a = await info(page);
  check("najazd na NE: podświetla Nawigację, nazwa w środku", a.active === "nav" && a.center === "Nawigacja", a);
  await page.mouse.move(640, 420 + 8, { steps: 3 }); await sleep(100);
  check("martwa strefa: nic nie jest podświetlone", (await info(page)).active === "", await info(page));
  await page.mouse.click(640 + 62, 420 - 62); await settle();
  a = await info(page);
  check("klik wycinka: Nawigacja otwiera panel, koło się zamyka", a.state === "closed" && (await railOn(page, "nav")), { s: a.state });
  check("wybór trafia do historii modułu (dwb-quick-wheel-v1)", (await hist(page)).includes("nav"), await hist(page));
  await closeRail(page);
  // przeciągnięcie: Szukaj (góra) — kotwica
  await page.mouse.move(640, 420);
  await mid(page, "down"); await sleep(80);
  await page.mouse.move(640, 420 - 120, { steps: 6 }); await sleep(100);
  check("przeciągnięcie: podświetla Szukaj (góra)", (await info(page)).active === "find", await info(page));
  await mid(page, "up"); await settle();
  check("puszczenie wybiera od razu: panel szukania", (await railOn(page, "find")) && (await info(page)).state === "closed", await info(page));
  await closeRail(page);
  // daleko poza obręczą (marking menu): NE z 560 px = Nawigacja
  await page.mouse.move(700, 420); // poza linkami spisu treści (nad linkiem środkowy przycisk należy do przeglądarki)
  await mid(page, "down"); await sleep(80);
  await page.mouse.move(700 + 400, 420 - 400, { steps: 8 }); await sleep(100);
  const far = await info(page);
  await mid(page, "up"); await settle();
  check("przeciągnięcie daleko poza obręcz wybiera po kącie (NE = Nawigacja)", far.active === "nav" && (await railOn(page, "nav")), far);
  await closeRail(page);
  // wyjście z martwej strefy i powrót = nic
  const before = (await hist(page)).join();
  await page.mouse.move(640, 420);
  await mid(page, "down"); await sleep(80);
  await page.mouse.move(640 + 100, 420, { steps: 5 }); await page.mouse.move(640 + 5, 420, { steps: 5 });
  await mid(page, "up"); await settle();
  check("martwa strefa po wyjściu i powrocie: nic się nie dzieje", (await info(page)).state === "closed" && (await hist(page)).join() === before, await info(page));

  // Esc / klik poza
  await midClick(page, 640, 420);
  await page.keyboard.press("Escape"); await settle();
  check("Esc zamyka koło", (await info(page)).state === "closed");
  await midClick(page, 640, 420);
  await page.evaluate(() => { window.__clicked = 0; document.addEventListener("click", () => window.__clicked++); });
  await page.mouse.click(40, 760); await settle();
  check("klik poza kołem zamyka je i nie klika w to, co pod spodem", (await info(page)).state === "closed" && (await page.evaluate(() => window.__clicked)) === 0, await page.evaluate(() => window.__clicked));

  // klamra do okna
  for (const [x, y] of [[6, 6], [1274, 6], [6, 794], [1274, 794]]) {
    await midClick(page, x, y);
    a = await info(page);
    check(`róg ${x},${y}: koło w całości w oknie`, a.rect && a.rect.l >= 0 && a.rect.t >= 0 && a.rect.r <= 1280 && a.rect.b <= 800, a.rect);
    await page.keyboard.press("Escape"); await settle();
  }

  // klawiatura
  await page.evaluate(() => document.getElementById("docViewport").focus());
  const focusBefore = await page.evaluate(() => document.activeElement?.id);
  await midClick(page, 640, 420);
  await page.keyboard.press("ArrowRight"); await sleep(80);
  check("strzałka: fokus na wycinku (role=menuitem), podświetlony", (await page.evaluate(() => document.activeElement?.getAttribute("role"))) === "menuitem" && !!(await info(page)).active);
  await page.keyboard.press("Escape"); await settle();
  check("Esc: fokus wraca tam, skąd go zabrano", (await page.evaluate(() => document.activeElement?.id)) === focusBefore, focusBefore);
  await midClick(page, 640, 420);
  await page.keyboard.press("ArrowRight"); await page.keyboard.press("ArrowRight");
  const kb = (await info(page)).active;
  await page.keyboard.press("Enter"); await settle();
  check("strzałki + Enter wybierają (dwie strzałki = Nawigacja)", kb === "nav" && (await railOn(page, "nav")) && (await info(page)).state === "closed", { kb });
  await closeRail(page);

  // polecenia: Czytanie ⇄ Edycja z koła (lewo — stałe miejsce trybu)
  await midClick(page, 640, 420);
  await page.mouse.click(640 - 100, 420); await settle();
  check("Edycja z koła (lewo): dokument przechodzi do Edycji", !(await isReading(page)), "");
  await page.mouse.move(640, 420); // w Edycji środek strony może być poza tekstem: i tak tryb stoi po lewej
  await midClick(page, 640, 420);
  a = await info(page);
  check("w Edycji wycinek po lewej zmienia się na „Czytanie”", a.ids[6] === "mode" && (await page.evaluate(() => document.querySelector('.qw-item[data-id="mode"] .qw-lbl').textContent)) === "Czytanie", a.ids);
  await page.keyboard.press("Escape"); await settle();

  // Drukuj / PDF (prawo) — w Czytaniu
  await setMode(page, "read");
  await midClick(page, 640, 420);
  await page.mouse.click(640 + 100, 420); await sleep(900);
  check("Drukuj / PDF z koła (prawo) otwiera podgląd wydruku", await page.evaluate(() => !!document.querySelector(".pp-overlay")), "");
  await page.keyboard.press("Escape"); await sleep(500);
  await page.evaluate(() => document.querySelector(".pp-overlay .pp-close, .pp-overlay [data-pp-close]")?.click());
  await sleep(300);

  // ══ Miejsca w Edycji: zwykły tekst, nagłówek, tabela, obraz, zaznaczenie ═════════════════════════════
  await setMode(page, "edit");
  // punkt środka elementu (po przewinięciu do niego): wskazuje go funkcja w przeglądarce
  const pointOf = async (fnSrc) => {
    const r = await page.evaluate((src) => {
      const el = new Function("return (" + src + ")")()();
      if (!el) return null;
      el.scrollIntoView({ block: "center" });
      const b = el.getBoundingClientRect();
      return { x: b.left + Math.min(b.width / 2, 120), y: b.top + b.height / 2, w: b.width };
    }, fnSrc);
    await sleep(250);
    return r;
  };
  const FIND = {
    text: `() => collectPreviewParagraphElements(document.querySelector(".docx-preview-host")).filter((x) => x.isContentEditable && x.textContent.length > 60 && !x.closest("table") && !styleHeadingLevel(x))[2]`,
    heading: `() => collectPreviewParagraphElements(document.querySelector(".docx-preview-host")).filter((x) => x.isContentEditable && !x.closest("table") && styleHeadingLevel(x) > 0 && x.textContent.trim().length > 3)[1]`,
    cell: `() => [...document.querySelectorAll(".docx-preview-host td, .docx-preview-host th")].filter((c) => c.textContent.trim().length > 0 && c.querySelector(".docx-editable-p"))[1]`,
    image: `() => [...document.querySelectorAll(".docx-preview-host img")].find((i) => i.naturalWidth > 40 && i.closest(".docx-edit-root"))`,
  };
  const ids = async () => (await info(page)).ids;
  const open = async (p) => { await midClick(page, p.x, p.y); return info(page); };
  const sliceCtx = (a) => [a.ids[1], a.ids[2], a.ids[6], a.ids[7]].join();

  let pt = await pointOf(FIND.text);
  a = await open(pt);
  check("Edycja, zwykły tekst: Punktory, Tabela, Czytanie, Obraz", (await qctx()) === "text" && sliceCtx(a) === "bullets,table,mode,image", { ctx: await qctx(), ids: a.ids });
  check("Edycja, zwykły tekst: kotwice na górze (Szukaj) i na dole (Zapisz), Zapisz aktywny", a.ids[0] === "find" && a.ids[4] === "save" && !a.off.includes("find") && !a.off.includes("save"), a);
  check("ostatnie nie dublują poleceń miejsca (osiem różnych wycinków)", new Set(a.ids).size === 8, a.ids);
  await page.keyboard.press("Escape"); await settle();

  pt = await pointOf(FIND.heading);
  if (pt) {
    a = await open(pt);
    check("Edycja, nagłówek: Nawigacja, Spis treści, Podział strony, Odsyłacz", (await qctx()) === "heading" && sliceCtx(a) === "nav,toc,pageBreak,xref", { ctx: await qctx(), ids: a.ids });
    check("nagłówek: kotwice te same co w tekście", a.ids[0] === "find" && a.ids[4] === "save", a.ids);
    await page.keyboard.press("Escape"); await settle();
  } else check("przewodnik ma nagłówek w Edycji (warunek testu)", false, "brak");

  // pamięć ręki: Czytanie stoi po lewej w tekście i w miejscu domyślnym (poza tekstem)
  await midClick(page, 3, 400);
  a = await info(page);
  check("Edycja, poza dokumentem (lewy skraj): miejsce domyślne — Nawigacja, Drukuj, Czytanie, Sugerowanie", (await qctx()) === "default" && sliceCtx(a) === "nav,print,mode,suggest", { ctx: await qctx(), ids: a.ids });
  await page.keyboard.press("Escape"); await settle();

  // zaznaczenie: środkowy przycisk go nie kasuje, polecenia działają na zaznaczonym tekście
  pt = await pointOf(FIND.text);
  await page.evaluate(() => {
    const p = collectPreviewParagraphElements(document.querySelector(".docx-preview-host")).filter((x) => x.isContentEditable && x.textContent.length > 60 && !x.closest("table") && !styleHeadingLevel(x))[2];
    p.focus();
    const w = document.createTreeWalker(p, NodeFilter.SHOW_TEXT);
    const n = w.nextNode(); const r = document.createRange(); r.setStart(n, 0); r.setEnd(n, Math.min(25, n.length));
    const s = getSelection(); s.removeAllRanges(); s.addRange(r);
    window.__selText = s.toString();
  });
  const selNow = () => page.evaluate(() => getSelection().toString());
  const selText = await page.evaluate(() => window.__selText);
  a = await open(pt);
  check("Edycja, zaznaczony tekst: Komentarz, Link, Podświetl, Kopiuj", (await qctx()) === "selection" && sliceCtx(a) === "comment,link,highlight,copy", { ctx: await qctx(), ids: a.ids, selText });
  check("środkowy przycisk NIE kasuje zaznaczenia (po otwarciu koła)", selText.length > 5 && (await selNow()) === selText, { sel: await selNow(), selText });
  // Kopiuj (lewy górny skos) — zaznaczenie zostaje i nie ma komunikatu „brak zaznaczenia”
  await page.evaluate(() => document.querySelectorAll(".toast").forEach((t) => t.remove()));
  await page.mouse.click(pt.x - 62, pt.y - 62); await settle();
  check("wybór z koła nie kasuje zaznaczenia i Kopiuj nie zgłasza „brak zaznaczenia”", (await selNow()) === selText && !(await page.evaluate(() => [...document.querySelectorAll(".toast")].some((t) => /zaznacz/i.test(t.textContent)))), { sel: await selNow() });
  // Komentarz (prawy górny skos): okienko komentarza dla zaznaczonego tekstu
  await open(pt);
  await page.mouse.click(pt.x + 62, pt.y - 62); await sleep(500);
  const cf = await page.evaluate(() => { const f = document.querySelector(".compose-pop textarea, .compose-pop input[type=text]"); return { pop: !!document.querySelector(".compose-pop"), field: !!f, quote: document.querySelector(".compose-pop")?.textContent || "" }; });
  check("Komentarz z koła: otwiera okienko komentarza do zaznaczonego tekstu", cf.pop && cf.field, cf);
  await page.keyboard.press("Escape"); await sleep(300);
  // zaznaczenie w innym miejscu niż klik: koło „zwykły tekst”
  pt = await pointOf(FIND.heading);
  if (pt) { a = await open(pt); check("zaznaczenie w innym akapicie, klik w nagłówek: koło nagłówka, nie zaznaczenia", (await qctx()) === "heading", await qctx()); await page.keyboard.press("Escape"); await settle(); }

  // polecenia z koła działają na akapicie POD KOŁEM, nie na akapicie z kursorem (środkowy przycisk nie przenosi kursora)
  {
    const paraPick = (n) => `() => collectPreviewParagraphElements(document.querySelector(".docx-preview-host")).filter((x) => x.isContentEditable && x.textContent.length > 60 && !x.closest("table") && !styleHeadingLevel(x))[${n}]`;
    const sig = (src) => page.evaluate((f) => { const p = new Function("return (" + f + ")")()(); return { t: p.textContent.slice(0, 40), list: isListParagraph(p) }; }, src);
    const caretIn = async (n) => { await page.evaluate((src) => { const p = new Function("return (" + src + ")")()(); p.scrollIntoView({ block: "center" }); p.focus(); placeCaret(p, 2); }, paraPick(n)); await sleep(200); };
    await caretIn(1);
    const bBefore = await sig(paraPick(4)), aBefore = await sig(paraPick(1));
    const pb2 = await pointOf(paraPick(4)); // przewija do B; kursor zostaje w A (scrollIntoView go nie rusza)
    a = await open(pb2);
    check("Edycja, zwykły tekst B przy kursorze w A: koło „tekst”", (await qctx()) === "text", await qctx());
    await page.mouse.click(pb2.x + 62, pb2.y - 62); await sleep(1500); // Punktory (prawy górny skos)
    const aAfter = await sig(paraPick(1)), bAfter = await sig(paraPick(4));
    check("Punktory z koła: lista powstaje w akapicie POD KOŁEM (B), a nie w akapicie z kursorem (A)", !bBefore.list && bAfter.list && !aAfter.list && aAfter.t === aBefore.t, { aBefore, aAfter, bBefore, bAfter });
    await page.evaluate(() => dwbUndo.undo()); await sleep(800);
    // nagłówek pod kołem, kursor w A: Podział strony ląduje przy nagłówku (liczba stron rośnie, A bez zmian)
    await caretIn(1);
    const pages0 = await page.evaluate(() => document.querySelectorAll(".docx-preview-host section.docx").length);
    const hpt = await pointOf(FIND.heading);
    a = await open(hpt);
    check("Edycja, nagłówek przy kursorze w A: koło „nagłówek”", (await qctx()) === "heading", await qctx());
    const where = await page.evaluate((src) => { const h = new Function("return (" + src + ")")()(); return { idx: resolveParaIndex(h), text: h.textContent.slice(0, 30) }; }, FIND.heading);
    await page.mouse.click(hpt.x - 100, hpt.y); await sleep(1800); // Podział strony (lewo)
    const pages1 = await page.evaluate(() => document.querySelectorAll(".docx-preview-host section.docx").length);
    const brk = await page.evaluate((w) => { const ps = collectPreviewParagraphElements(document.querySelector(".docx-preview-host")); const i = ps.findIndex((p) => p.textContent.startsWith(w.text)); return { i, pageOfHeading: ps[i]?.closest("section.docx") ? [...document.querySelectorAll(".docx-preview-host section.docx")].indexOf(ps[i].closest("section.docx")) : -1, sectionsAfter: document.querySelectorAll(".docx-preview-host section.docx").length }; }, where);
    check("Podział strony z koła: dodany przy nagłówku pod kołem (przybyła strona, A bez zmian)", pages1 > pages0 && (await sig(paraPick(1))).t === aBefore.t, { pages0, pages1, brk });
    await page.evaluate(() => dwbUndo.undo()); await sleep(800);
  }

  // tabela: kursor gdzie indziej, polecenia działają na komórce pod kołem
  await page.evaluate(() => { const p = collectPreviewParagraphElements(document.querySelector(".docx-preview-host")).filter((x) => x.isContentEditable && !x.closest("table") && x.textContent.length > 60)[1]; p.focus(); placeCaret(p, 2); });
  pt = await pointOf(FIND.cell);
  if (pt) {
    const cellIdx = await page.evaluate((src) => { const c = new Function("return (" + src + ")")()(); return [...document.querySelectorAll(".docx-preview-host td, .docx-preview-host th")].indexOf(c); }, FIND.cell);
    a = await open(pt);
    check("Edycja, tabela: Wstaw w tabeli, Scal komórki, Ramki tabeli, Usuń w tabeli (Usuń na skosie, nie po drodze)", (await qctx()) === "table" && sliceCtx(a) === "tblInsert,tblMerge,tblBorders,tblDelete", { ctx: await qctx(), ids: a.ids });
    check("tabela: żadne z czterech poleceń nie jest wyszarzone", !["tblInsert", "tblDelete", "tblMerge", "tblBorders"].some((x) => a.off.includes(x)), a.off);
    const inTableBefore = await page.evaluate(() => !!getSelection().anchorNode?.parentElement?.closest("table"));
    await page.mouse.click(pt.x - 62, pt.y - 62); await sleep(600); // Usuń w tabeli (lewy górny skos)
    const tb = await page.evaluate((ci) => {
      const cell = document.querySelectorAll(".docx-preview-host td, .docx-preview-host th")[ci];
      const an = getSelection().anchorNode;
      return { inCell: !!an && cell.closest("table").contains(an), pop: !!document.querySelector(".compose-pop"), tbl: !document.getElementById("tableToolsBtn").hidden };
    }, cellIdx);
    check("polecenie tabeli działa na tabeli pod kołem (kursor przeniesiony z akapitu poza tabelą), okienko otwarte", !inTableBefore && tb.inCell && tb.pop && tb.tbl, { inTableBefore, tb });
    await page.keyboard.press("Escape"); await sleep(300);
    // kursor w innej komórce TEJ SAMEJ tabeli: polecenie i tak działa na komórce pod kołem
    await page.evaluate((ci) => { const cells = [...document.querySelectorAll(".docx-preview-host td, .docx-preview-host th")]; const other = cells.find((c, i) => i !== ci && c.querySelector(".docx-editable-p") && c.textContent.trim()); const p = other.querySelector(".docx-editable-p"); p.focus(); placeCaret(p, 0); window.__other = cells.indexOf(other); }, cellIdx);
    pt = await pointOf(FIND.cell);
    await open(pt);
    await page.mouse.click(pt.x + 100, pt.y); await sleep(600); // Scal komórki (prawo)
    const moved = await page.evaluate((ci) => { const cell = document.querySelectorAll(".docx-preview-host td, .docx-preview-host th")[ci]; const an = getSelection().anchorNode; return !!an && cell.contains(an); }, cellIdx);
    await page.keyboard.press("Escape"); await sleep(200);
    check("tabela: polecenie z koła przenosi kursor do komórki pod kołem także z innej komórki tej samej tabeli", moved, { moved });
  } else check("przewodnik ma tabelę w Edycji (warunek testu)", false, "brak");

  // obraz: polecenia działają na obrazie pod kołem
  pt = await pointOf(FIND.image);
  if (pt) {
    a = await open(pt);
    check("Edycja, obraz: Podgląd, Zastąp obraz, Opis ALT, Zawijanie (bez Usuń)", (await qctx()) === "image" && sliceCtx(a) === "imgView,imgReplace,imgAlt,imgWrap", { ctx: await qctx(), ids: a.ids });
    await page.mouse.click(pt.x - 100, pt.y); await sleep(700); // Opis ALT (lewo)
    const im = await page.evaluate(() => ({ card: !!document.querySelector(".image-card"), sel: !!document.querySelector(".docx-preview-host img.img-selected"), form: !!document.querySelector(".compose-pop, dialog[open]") }));
    check("Opis ALT z koła: obraz pod kołem zaznaczony, karta obrazu i okienko opisu", im.card && im.sel && im.form, im);
    await page.keyboard.press("Escape"); await sleep(300);
    pt = await pointOf(FIND.image);
    await open(pt);
    await page.mouse.click(pt.x + 62, pt.y - 62); await sleep(900); // Podgląd (NE)
    check("Podgląd z koła otwiera przeglądarkę obrazu", await page.evaluate(() => !!document.querySelector(".iv-overlay, .image-viewer, [data-image-viewer]") || (typeof imageViewer !== "undefined" && !!imageViewer.isOpen?.())), "");
    await page.keyboard.press("Escape"); await sleep(400);
  } else check("przewodnik ma obraz w Edycji (warunek testu)", false, "brak");

  // Czytanie: obraz i zaznaczenie
  await setMode(page, "read");
  pt = await pointOf(FIND.image.replace(" && i.closest(\".docx-edit-root\")", ""));
  if (pt) { a = await open(pt); check("Czytanie, obraz: Podgląd, Drukuj, Edycja, Statystyki", (await qctx()) === "readImage" && sliceCtx(a) === "imgView,print,mode,stats", { ctx: await qctx(), ids: a.ids }); await page.keyboard.press("Escape"); await settle(); }
  pt = await pointOf(FIND.text.replace("x.isContentEditable && ", ""));
  await page.evaluate(() => { const p = [...document.querySelectorAll(".docx-preview-host p")].find((x) => x.textContent.length > 60 && !x.closest("table")); const r = document.createRange(); r.selectNodeContents(p); getSelection().removeAllRanges(); getSelection().addRange(r); });
  const p2 = await page.evaluate(() => { const p = [...document.querySelectorAll(".docx-preview-host p")].find((x) => x.textContent.length > 60 && !x.closest("table")); p.scrollIntoView({ block: "center" }); const b = p.getBoundingClientRect(); return { x: b.left + 40, y: b.top + b.height / 2 }; });
  a = await open(p2);
  check("Czytanie, zaznaczony tekst: Kopiuj, Drukuj, Edycja, Statystyki", (await qctx()) === "readSel" && sliceCtx(a) === "copy,print,mode,stats", { ctx: await qctx(), ids: a.ids });
  await page.keyboard.press("Escape"); await settle();
  await page.evaluate(() => getSelection().removeAllRanges());

  // „ostatnie” uczą się z poleceń miejsca i nie dublują ich w innym miejscu
  await setMode(page, "edit");
  await page.evaluate(() => { localStorage.removeItem("dwb-quick-wheel-v1"); });
  pt = await pointOf(FIND.text);
  await open(pt);
  await page.mouse.click(pt.x + 100, pt.y); await sleep(500); // Tabela (prawo)
  await page.keyboard.press("Escape"); await sleep(300);
  check("polecenie miejsca wybrane z koła trafia do historii", (await hist(page))[0] === "table", await hist(page));
  pt = await pointOf(FIND.heading);
  a = await open(pt);
  check("Tabela (ostatnio użyta) stoi w dolnym skosie nagłówka, bez dubli", a.ids[3] === "table" && new Set(a.ids).size === 8, a.ids);
  await page.keyboard.press("Escape"); await settle();
  pt = await pointOf(FIND.text);
  a = await open(pt);
  check("w zwykłym tekście Tabela stoi po prawej, więc w ostatnich jest już kolejne polecenie", a.ids[2] === "table" && !a.ids.slice(3, 4).includes("table") && !a.ids.slice(5, 6).includes("table") && new Set(a.ids).size === 8, a.ids);
  await page.keyboard.press("Escape"); await settle();

  // wysuwanie wycinka i podpowiedź po 400 ms
  await midClick(page, 700, 450);
  const centerOf = () => page.evaluate(() => { const r = document.querySelector(".qw-disc").getBoundingClientRect(); return { cx: (r.left + r.right) / 2, cy: (r.top + r.bottom) / 2 }; });
  const hoverDir = async (dx, dy) => { const c = await centerOf(); await page.mouse.move(c.cx + dx * 100, c.cy + dy * 100, { steps: 3 }); };
  const popState = () => page.evaluate(() => {
    const act = document.querySelector(".qw-item[data-active]");
    const other = [...document.querySelectorAll(".qw-item:not([data-active])")][0];
    const tr = (e) => { const v = getComputedStyle(e.querySelector(".qw-in")).translate; const m = v.match(/-?[\d.]+/g); return v === "none" ? [0, 0] : [parseFloat(m[0]), parseFloat(m[1] ?? "0")]; };
    const disc = document.querySelector(".qw-disc").getBoundingClientRect();
    const on = [...document.querySelectorAll(".qw-hlwrap")].map((w) => ({ rot: w.style.transform, shift: w.firstElementChild.style.transform, op: w.firstElementChild.style.opacity, box: w.querySelector(".qw-hl").getBoundingClientRect() })).find((w) => w.op === "1");
    return {
      id: act?.dataset.id || "", move: act ? tr(act) : null, otherMove: other ? tr(other) : null, ico: act ? getComputedStyle(act.querySelector(".qw-ico")).scale : "",
      R: disc.width / 2, rot: on?.rot || "", shift: on?.shift || "", out: on ? on.box.right - disc.right : 0,
      arc: getComputedStyle(document.querySelector(".qw-arc")).opacity, arcRot: document.querySelector(".qw-arc").style.transform,
    };
  });
  await hoverDir(1, 0); await sleep(400);
  let pp = await popState();
  const POPPX = Math.min(24, Math.max(10, Math.round(pp.R * 0.09))); // 9% promienia z granicami 10..24 px (R 150 → 14 px)
  const popVar = await page.evaluate(() => document.querySelector(".qw-disc").style.getPropertyValue("--qw-pop"));
  check("wysuwanie: zmienna --qw-pop ustawiona raz przy otwarciu z promienia (9%, granice 10..24 px)", popVar === `${POPPX}px` && POPPX === 14, { popVar, POPPX });
  check("wysuwanie: wycinek pod kursorem (E) wysunięty o 9% promienia (14 px) w prawo, ikona lekko urosła", pp.id !== "" && Math.abs(pp.move[0] - POPPX) < 0.6 && Math.abs(pp.move[1]) < 0.4 && parseFloat(pp.ico) > 1.05, pp);
  check("wysuwanie: pozostałe wycinki stoją w miejscu", pp.otherMove[0] === 0 && pp.otherMove[1] === 0, pp);
  check("wysuwanie: cały KSZTAŁT wycinka wysunięty poza obrys koła o ok. 11 px (14 px − 3% promienia na brzegu)", /rotate\(90deg\)/.test(pp.rot) && /translateY\(-14px\)/.test(pp.shift) && pp.out > 8 && pp.out < 15, { rot: pp.rot, shift: pp.shift, out: pp.out });
  check("łuk przy środku: widoczny i skierowany w stronę kursora (E = ok. 90°)", pp.arc === "1" && Math.abs(parseFloat((pp.arcRot.match(/-?[\d.]+/) || [0])[0]) - 90) < 12, pp.arcRot);
  await hoverDir(1, -1); await sleep(300);
  pp = await popState();
  check("wysuwanie: na skosie (NE) ruch idzie po skosie, ok. 14 px od środka", Math.abs(Math.hypot(...pp.move) - POPPX) < 0.8 && pp.move[0] > 7 && pp.move[1] < -7, pp);
  await hoverDir(0.05, 0.05); await sleep(250);
  pp = await popState();
  check("w martwej strefie (środek) nie ma wskaźnika ani łuku", pp.id === "" && pp.arc === "0", pp);
  const cssProps = await page.evaluate(() => { const bad = []; const okP = new Set(["transform", "opacity", "translate", "scale", "color"]); document.querySelectorAll(".qw, .qw *").forEach((e) => { const cs = getComputedStyle(e); const dur = cs.transitionDuration.split(",").map((x) => x.trim()); cs.transitionProperty.split(",").map((x) => x.trim()).forEach((p, i) => { if ((dur[i] ?? dur[0]) !== "0s" && !okP.has(p)) bad.push((e.className?.baseVal ?? e.className) + ":" + p); }); }); return bad; });
  check("ruch: koło animuje tylko transform / opacity / translate / scale", cssProps.length === 0, cssProps);
  const tip = () => page.evaluate(() => ({ on: document.querySelector(".qw-center").hasAttribute("data-tip"), label: document.querySelector(".qw-center-txt").textContent, desc: document.querySelector(".qw-tip-desc").textContent, kbd: document.querySelector(".qw-tip-kbd").textContent }));
  await hoverDir(0, -1); await sleep(150);
  let tp = await tip();
  check("podpowiedź: po 150 ms jeszcze jej nie ma, w środku nazwa (Znajdź)", !tp.on && tp.label === "Znajdź", tp);
  await sleep(350);
  tp = await tip();
  check("podpowiedź: po 400 ms jedno zdanie opisu (PL) i skrót Znajdź", tp.on && tp.desc === "Znajduje tekst w całym dokumencie." && tp.kbd.length > 0, tp);
  await hoverDir(0, 1); await sleep(100);
  check("podpowiedź: zmiana wycinka chowa ją od razu (Zapisz)", !(await tip()).on && (await tip()).label === "Zapisz", await tip());
  await sleep(400);
  check("podpowiedź dla Zapisz: opis i skrót", (await tip()).on && (await tip()).desc === "Zapisuje dokument do pliku.", await tip());
  await page.keyboard.press("Escape"); await settle();
  // wszystkie opisy w angielskim interfejsie
  await page.evaluate(() => setLanguage("en")); await sleep(200);
  await midClick(page, 700, 450);
  await hoverDir(0, -1); await sleep(550);
  tp = await tip();
  check("podpowiedź po angielsku (Find)", tp.on && tp.label === "Find" && tp.desc === "Finds text in the whole document.", tp);
  await page.keyboard.press("Escape"); await settle();
  await page.evaluate(() => setLanguage("pl")); await sleep(200);

  // Tabela z „ostatnich” otwiera okienko przy kole (kotwica w miejscu koła), w Edycji
  await setMode(page, "edit");
  await page.evaluate(() => { const ps = collectPreviewParagraphElements(document.querySelector(".docx-preview-host")).filter((x) => x.isContentEditable && x.textContent.length > 40); ps[2].scrollIntoView({ block: "center" }); ps[2].focus(); placeCaret(ps[2], 3); });
  await sleep(300);
  await page.evaluate(() => dwbQuickWheel.noteUsed("table"));
  await midClick(page, 3, 400); // miejsce domyślne: Tabela nie stoi na kole, więc jest „ostatnia”
  a = await info(page);
  check("po użyciu „Tabela” wchodzi na ostatnie (bez dubli stałych)", a.ids.includes("table") && new Set(a.ids).size === 8, a.ids);
  check("w Edycji Tabela jest aktywna", !a.off.includes("table"), a.off);
  const ti = a.ids.indexOf("table");
  const ang = (ti * 45 * Math.PI) / 180;
  const wc = await centerOf();
  await page.mouse.click(wc.cx + 100 * Math.sin(ang), wc.cy - 100 * Math.cos(ang)); await sleep(500);
  const pop = await page.evaluate(() => { const e = document.querySelector(".compose-pop"); const r = e?.getBoundingClientRect(); return r ? { l: r.left, t: r.top, r: r.right, b: r.bottom } : null; });
  check("Tabela z koła: okienko wyboru otwiera się przy punkcie koła", pop && Math.abs(pop.l - wc.cx) < 300 && Math.abs(pop.t - wc.cy) < 300, { pop, wc });
  await page.keyboard.press("Escape"); await sleep(300);

  // karty dokumentów: środkowy przycisk zamyka kartę, koło się nie otwiera
  {
    const two = await boot(browser, { files: [SAMPLE, path.join(__dirname, "..", "docs", "samples", "przewodnik.docx")] });
    const tabs = await two.page.evaluate(() => document.querySelectorAll(".doc-tab").length);
    if (tabs >= 2) {
      const bb = await two.page.locator(".doc-tab").nth(1).boundingBox();
      await two.page.mouse.move(bb.x + bb.width / 2, bb.y + bb.height / 2);
      await two.page.mouse.down({ button: "middle" }); await two.page.mouse.up({ button: "middle" }); await sleep(500);
      const st = await info(two.page);
      check("karty: środkowy przycisk zamyka kartę i NIE otwiera koła", (await two.page.evaluate(() => document.querySelectorAll(".doc-tab").length)) === tabs - 1 && st.state !== "open", { tabs, st: st.state });
    } else check("karty: dwa dokumenty otwarte (warunek testu)", false, { tabs });
    await two.context.close();
  }

  // okno dialogowe blokuje koło
  await page.keyboard.press("Control+/"); await sleep(400);
  await page.keyboard.press("Meta+/"); await sleep(200);
  const dlg = await page.evaluate(() => !!document.querySelector("dialog[open]"));
  await midClick(page, 640, 420);
  check("otwarte okno dialogowe: koło się nie otwiera", dlg && (await info(page)).state !== "open", { dlg });
  await page.keyboard.press("Escape"); await sleep(300);

  // ── Q ────────────────────────────────────────────────────────────────────────
  await setMode(page, "read");
  await page.evaluate(() => document.getElementById("docViewport").focus());
  await page.mouse.move(640, 420);
  await page.keyboard.down("q"); await sleep(450);
  a = await info(page);
  check("przytrzymane Q (Czytanie) otwiera koło pod kursorem", a.state === "open" && Math.abs(a.rect.cx - 640) < 2, a);
  await page.mouse.move(640, 420 - 100, { steps: 4 }); await sleep(100);
  check("Q przytrzymane: podświetla po kącie", (await info(page)).active === "find", await info(page));
  await page.keyboard.up("q"); await settle();
  check("puszczenie Q wybiera wycinek pod kursorem (Szukaj)", (await railOn(page, "find")) && (await info(page)).state === "closed", await info(page));
  await closeRail(page);
  await page.mouse.move(640, 420);
  const findBefore = await railOn(page, "find"), histBefore = (await hist(page)).join();
  await page.keyboard.down("q"); await sleep(450); await page.keyboard.up("q"); await settle();
  check("Q puszczone w martwej strefie: koło zamknięte, nic nie robi", (await info(page)).state === "closed" && (await railOn(page, "find")) === findBefore && (await hist(page)).join() === histBefore, { st: (await info(page)).state, find: await railOn(page, "find") });

  // krótkie Q w Czytaniu: zdarzenie dochodzi do aplikacji (odtworzone)
  await page.evaluate(() => { window.__q = []; document.addEventListener("keydown", (e) => { if (e.key === "q") window.__q.push("down"); }); document.addEventListener("keyup", (e) => { if (e.key === "q") window.__q.push("up"); }); });
  await page.evaluate(() => document.getElementById("docViewport").focus());
  await page.keyboard.press("q"); await sleep(250);
  check("krótkie Q: keydown i keyup są odtworzone dla aplikacji", (await page.evaluate(() => window.__q.join())) === "down,up", await page.evaluate(() => window.__q));
  // Q w polu Szukaj pisze, koło się nie otwiera
  await page.focus("#searchQuery"); await page.keyboard.down("q"); await sleep(400); await page.keyboard.up("q"); await sleep(150);
  check("Q w polu Szukaj pisze literę i nie otwiera koła", (await page.inputValue("#searchQuery")).includes("q") && (await info(page)).state !== "open", await page.inputValue("#searchQuery"));
  await page.fill("#searchQuery", "");

  // Q w Edycji w akapicie: pisze, nie otwiera; skróty Worda działają
  await setMode(page, "edit");
  const para = async () => page.evaluate(() => { const p = collectPreviewParagraphElements(document.querySelector(".docx-preview-host")).filter((x) => x.isContentEditable && x.textContent.length > 40 && !x.closest("table"))[3]; window.__p = p; p.scrollIntoView({ block: "center" }); p.focus(); placeCaret(p, 0); return p.textContent.length; });
  await para(); await sleep(300);
  const txt0 = await page.evaluate(() => window.__p.textContent);
  await page.keyboard.press("q"); await page.keyboard.press("w"); await sleep(200);
  check("Q w akapicie (Edycja) pisze „qw”, koło się nie otwiera", (await page.evaluate(() => window.__p.textContent)).startsWith("qw") && (await info(page)).state !== "open", (await page.evaluate(() => window.__p.textContent)).slice(0, 8));
  await page.keyboard.down("q"); await sleep(500); await page.keyboard.up("q"); await sleep(200);
  check("przytrzymane Q w akapicie (Edycja) pisze (autopowtarzanie), bez koła", (await info(page)).state !== "open" && /^qw/.test(await page.evaluate(() => window.__p.textContent)), "");
  await page.evaluate((t) => { window.__p.textContent = t; }, txt0);
  const mod = process.platform === "darwin" ? "Meta" : "Control";
  await page.keyboard.press(`${mod}+b`); await sleep(100);
  check("skrót Worda (Ctrl/⌘+B) w akapicie działa jak dotąd", await page.evaluate(() => document.queryCommandState("bold")) !== undefined, "");
  await page.keyboard.press(`${mod}+b`);
  // kursor poza tekstem w Edycji → Q otwiera koło
  await page.evaluate(() => { document.activeElement?.blur(); document.getElementById("docViewport").focus(); });
  await page.mouse.move(640, 420);
  await page.keyboard.down("q"); await sleep(450);
  check("Edycja, kursor poza tekstem: przytrzymane Q otwiera koło", (await info(page)).state === "open", await info(page));
  await page.keyboard.up("q"); await settle();
  // długie podpisy (PL i EN): żadne słowo nie jest łamane w środku w żadnym z ośmiu miejsc koła i żaden podpis nie ma więcej niż 2 linii
  {
    const bad = await page.evaluate(async () => {
      const out = [], W = dwbWheelCommands, lang0 = currentLang;
      for (const lang of ["pl", "en"]) {
        setLanguage(lang); await new Promise((r) => setTimeout(r, 100));
        for (let slot = 0; slot < 8; slot++) {
          for (const c of W.ALL) {
            const dummy = (n) => ({ id: "d" + n, label: "x" });
            const anchors = [dummy(0), dummy(1)], side = [dummy(2), dummy(3), dummy(4), dummy(5)], pool = [dummy(6), dummy(7)];
            const it = W.forWheel(c.id);
            if (slot === 0) anchors[0] = it; else if (slot === 4) anchors[1] = it;
            else if ([1, 2, 6, 7].includes(slot)) side[[1, 2, 6, 7].indexOf(slot)] = it; else pool[slot === 3 ? 0 : 1] = it;
            const w = SwbQuickWheel.createQuickWheel({ anchors, items: () => side, pool: () => pool, storageKey: "bu-test", holdKey: null, middleButton: false });
            w.open(640, 400); await new Promise((r) => setTimeout(r, 20));
            const lbl = [...document.querySelectorAll(".qw")].pop()?.querySelector(`.qw-item[data-id="${c.id}"] .qw-lbl`);
            if (lbl) {
              const cs = getComputedStyle(lbl), probe = document.createElement("span");
              probe.style.cssText = `position:absolute;visibility:hidden;white-space:nowrap;font:${cs.font};letter-spacing:${cs.letterSpacing}`; document.body.append(probe);
              let worst = 0;
              for (const word of lbl.textContent.split(/[\s-]+/)) { probe.textContent = word; worst = Math.max(worst, probe.getBoundingClientRect().width); }
              probe.remove();
              if (worst > lbl.clientWidth + 0.5 || lbl.scrollHeight > lbl.clientHeight + 1) out.push(`${lang} miejsce ${slot} ${c.id} „${lbl.textContent}” słowo ${worst.toFixed(1)} szer. ${lbl.clientWidth} wys. ${lbl.scrollHeight}/${lbl.clientHeight}`);
            }
            w.close(); w.destroy(); document.querySelectorAll(".qw").forEach((q) => q.remove());
          }
        }
      }
      setLanguage(lang0); await new Promise((r) => setTimeout(r, 100));
      return out;
    });
    check("długie podpisy PL/EN: żaden z poleceń w żadnym z 8 miejsc nie łamie słowa ani nie ma > 2 linii", bad.length === 0, bad.slice(0, 6));
  }

  check("bez błędów strony", errors.length === 0, errors);
  await context.close();

  // ── ogranicz ruch ────────────────────────────────────────────────────────────
  {
    const r = await boot(browser, { reduced: true });
    await r.page.mouse.move(640, 420); await mid(r.page, "down"); await mid(r.page, "up"); await sleep(60);
    const css = await r.page.evaluate(() => { const d = getComputedStyle(document.querySelector(".qw-disc")), i = getComputedStyle(document.querySelector(".qw-item")), h = getComputedStyle(document.querySelector(".qw-hlwrap")); return { disc: d.transitionDuration, item: i.transitionDuration, hl: h.transitionDuration, tr: d.transform, op: i.opacity }; });
    check("ogranicz ruch: bez przejść, samo pojawienie", /^0s(, 0s)*$/.test(css.disc) && /^0s(, 0s)*$/.test(css.item) && /^0s(, 0s)*$/.test(css.hl) && css.tr === "matrix(1, 0, 0, 1, 0, 0)" && css.op === "1", css);
    await r.page.keyboard.press("Escape"); await sleep(30);
    check("ogranicz ruch: zamknięcie natychmiast", (await info(r.page)).state === "closed");
    check("ogranicz ruch: bez błędów", r.errors.length === 0, r.errors);
    await r.context.close();
  }
  await browser.close();
  return finish(results);
}

function finish(results) {
  let bad = 0;
  for (const r of results) { if (!r.ok) bad++; console.log(`${r.ok ? "OK  " : "FAIL"} ${r.name}${r.ok ? "" : "  -> " + r.detail}`); }
  console.log(`\nquick-wheel (${ENGINE}${MOBILE ? ", telefon" : ""}): ${results.length - bad}/${results.length}`);
  if (bad) process.exit(1);
}

run().catch((e) => { console.error(e); process.exit(1); });
