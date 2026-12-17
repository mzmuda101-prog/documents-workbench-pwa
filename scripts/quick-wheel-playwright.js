// quick-wheel-playwright.js — szybkie koło poleceń (app/quick-wheel.js + quick-wheel-docs.js) w Documents Workbench.
//
// Środkowy przycisk: szybki klik zostawia koło (wybór kliknięciem po kącie), przeciągnięcie i puszczenie wybiera
// od razu (także daleko poza obręczą), martwa strefa = nic. Przytrzymane Q (touchpad Maca / iPad): wybór po
// puszczeniu; krótkie Q i szybkie „qw” nic nie tracą (pole Szukaj, akapit w Edycji, skróty Worda);
// w Edycji z kursorem w tekście Q pisze. Esc, klik poza, klawiatura, fokus, klamra do okna, wyszarzone polecenia
// bez pliku, karty dokumentów (środkowy przycisk nadal zamyka kartę), okno dialogowe blokuje koło,
// polecenia: Nawigacja, Szukaj, Czytanie ⇄ Edycja, Drukuj / PDF, Tabela przy kole, ogranicz ruch.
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
    check("bez pliku: Szukaj, Zapisz, Drukuj, Nawigacja, Cofnij wyszarzone", ["find", "save", "print", "nav", "undo"].every((x) => a.off.includes(x)), a.off);
    await context.close();
  }

  // ── z plikiem (Czytanie) ────────────────────────────────────────────────────
  const { context, page, errors } = await boot(browser);
  await page.evaluate(() => { window.__dp = null; window.addEventListener("mousedown", (e) => { if (e.button === 1) window.__dp = e.defaultPrevented; }); });
  await page.mouse.move(640, 420);
  await mid(page, "down"); await sleep(100);
  check("środkowy przycisk: mousedown ma preventDefault (bez autoprzewijania)", await page.evaluate(() => window.__dp));
  await mid(page, "up"); await settle();
  let a = await info(page);
  check("szybki klik: koło zostaje otwarte", a.state === "open" && a.bodyOpen, a);
  check("role: menu i menuitem", a.role === "menu" && a.roles, a);
  check("8 wycinków: 6 stałych + 2 ostatnie w dolnych skosach (podpowiedzi: Zamień, Sugerowanie)", a.ids.join() === "find,mode,nav,replace,print,suggest,save,undo", a.ids);
  check("w Czytaniu wyszarzone tylko Cofnij", a.off.join() === "undo", a.off);
  check("koło wycentrowane na kursorze", Math.abs(a.rect.cx - 640) < 2 && Math.abs(a.rect.cy - 420) < 2, a.rect);
  const label = await page.evaluate(() => [...document.querySelectorAll(".qw-item")].map((b) => b.getAttribute("aria-label")));
  check("podpisy w aria-label ze skrótem (Szukaj, Zapisz)", /Szukaj \(.*F\)/.test(label[0]) && /Zapisz \(.*S\)/.test(label[6]), label);

  await page.mouse.move(640 + 90, 420 - 5, { steps: 4 }); await sleep(120);
  a = await info(page);
  check("najazd na E: podświetla Nawigację, nazwa w środku", a.active === "nav" && a.center === "Nawigacja", a);
  await page.mouse.move(640, 420 + 8, { steps: 3 }); await sleep(100);
  check("martwa strefa: nic nie jest podświetlone", (await info(page)).active === "", await info(page));
  await page.mouse.click(640 + 90, 420 - 5); await settle();
  a = await info(page);
  check("klik wycinka: Nawigacja otwiera panel, koło się zamyka", a.state === "closed" && (await railOn(page, "nav")), { s: a.state });
  check("wybór trafia do historii modułu (dwb-quick-wheel-v1)", (await hist(page)).includes("nav"), await hist(page));
  await closeRail(page);

  // przeciągnięcie: Szukaj (góra)
  await page.mouse.move(640, 420);
  await mid(page, "down"); await sleep(80);
  await page.mouse.move(640, 420 - 120, { steps: 6 }); await sleep(100);
  check("przeciągnięcie: podświetla Szukaj", (await info(page)).active === "find", await info(page));
  await mid(page, "up"); await settle();
  check("puszczenie wybiera od razu: panel szukania", (await railOn(page, "find")) && (await info(page)).state === "closed", await info(page));
  await closeRail(page);
  // daleko poza obręczą (marking menu): lewo = Zapisz... pokazujemy Nawigację (E) z 400 px
  await page.mouse.move(700, 420); // poza linkami spisu treści (nad linkiem środkowy przycisk należy do przeglądarki)
  await mid(page, "down"); await sleep(80);
  await page.mouse.move(700 + 560, 420 - 10, { steps: 8 }); await sleep(100);
  const far = await info(page);
  await mid(page, "up"); await settle();
  check("przeciągnięcie daleko poza obręcz wybiera po kącie (E = Nawigacja)", far.active === "nav" && (await railOn(page, "nav")), far);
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
  await page.keyboard.press("ArrowRight"); await page.keyboard.press("ArrowRight"); await page.keyboard.press("ArrowRight");
  const kb = (await info(page)).active;
  await page.keyboard.press("Enter"); await settle();
  check("strzałki + Enter wybierają (trzy strzałki = Nawigacja)", kb === "nav" && (await railOn(page, "nav")) && (await info(page)).state === "closed", { kb });
  await closeRail(page);

  // polecenia: Czytanie ⇄ Edycja z koła (N-E)
  await midClick(page, 640, 420);
  await page.mouse.click(640 + 62, 420 - 62); await settle();
  check("Edycja z koła: dokument przechodzi do Edycji", !(await isReading(page)), "");
  await midClick(page, 640, 420);
  a = await info(page);
  check("w Edycji wycinek zmienia się na „Czytanie”", a.center === "" && (await page.evaluate(() => document.querySelector('.qw-item[data-id="mode"] .qw-lbl').textContent)) === "Czytanie");
  await page.keyboard.press("Escape"); await settle();

  // Drukuj / PDF (S)
  await midClick(page, 640, 420);
  await page.mouse.click(640, 420 + 100); await sleep(900);
  check("Drukuj / PDF z koła otwiera podgląd wydruku", await page.evaluate(() => !!document.querySelector(".pp-overlay")), "");
  await page.keyboard.press("Escape"); await sleep(500);
  await page.evaluate(() => document.querySelector(".pp-overlay .pp-close, .pp-overlay [data-pp-close]")?.click());
  await sleep(300);

  // Tabela z „ostatnich” otwiera okienko przy kole (kotwica w miejscu koła), w Edycji
  await setMode(page, "edit"); // podgląd wydruku po zamknięciu wraca do Czytania
  await page.evaluate(() => { const ps = collectPreviewParagraphElements(document.querySelector(".docx-preview-host")).filter((x) => x.isContentEditable && x.textContent.length > 40); ps[2].scrollIntoView({ block: "center" }); ps[2].focus(); placeCaret(ps[2], 3); });
  await sleep(300);
  await page.evaluate(() => dwbQuickWheel.noteUsed("table"));
  await midClick(page, 700, 400);
  a = await info(page);
  check("po użyciu „Tabela” wchodzi na ostatnie (bez dubli stałych)", a.ids.includes("table") && new Set(a.ids).size === 8, a.ids);
  check("w Edycji Tabela jest aktywna", !a.off.includes("table"), a.off);
  const ti = a.ids.indexOf("table");
  const ang = (ti * 45 * Math.PI) / 180;
  await page.mouse.click(700 + 100 * Math.sin(ang), 400 - 100 * Math.cos(ang)); await sleep(500);
  const pop = await page.evaluate(() => { const e = document.querySelector(".compose-pop"); const r = e?.getBoundingClientRect(); return r ? { l: r.left, t: r.top, r: r.right, b: r.bottom } : null; });
  check("Tabela z koła: okienko wyboru otwiera się przy punkcie koła", pop && Math.abs(pop.l - 700) < 260 && Math.abs(pop.t - 400) < 260, pop);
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
