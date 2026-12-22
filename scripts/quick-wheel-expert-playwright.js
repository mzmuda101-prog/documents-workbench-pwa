// quick-wheel-expert-playwright.js — tryb ekspercki koła poleceń w Documents Workbench (app/quick-wheel.js, opcja `expert`).
// Środkowy przycisk (albo Q) + szybki ruch w jedną stronę uruchamia polecenie bez rysowania koła; zawahanie pokazuje koło.
// Sprawdza: opcja wyłączona (domyślnie) = koło jak dotąd, szybki ruch na kotwicę (Znajdź) i na polecenia zależne od miejsca
// (tekst: Czytanie, Tabela; komórka: Wstaw w tabeli z kursorem przeniesionym pod kursor myszy), ruch w stronę „ostatnio
// użytych” i prawdziwego polecenia z danger (Usuń w tabeli) otwiera koło zamiast uruchamiać, zawahanie, drobny ruch, wypad
// i powrót, Q (też: w akapicie Edycji Q pisze literę), znak przy kursorze, „ogranicz ruch”, ustawienie (zapis, telefon).
// ENGINE=webkit — Safari. MOBILE=1 — telefon 390x844: pola nie ma, koła też.
const pw = require("playwright");
const path = require("path");
const { APP_URL } = require("./docx-test-helpers");

const ENGINE = process.env.ENGINE === "webkit" ? "webkit" : "chromium";
const MOBILE = process.env.MOBILE === "1";
const SAMPLE = path.join(__dirname, "..", "docs", "samples", "przewodnik.docx");
const KEY = "dwb-quick-wheel-expert-v1";
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

async function boot(browser, { expert = false, reduced = false } = {}) {
  const context = await browser.newContext({
    serviceWorkers: "block", viewport: MOBILE ? { width: 390, height: 844 } : { width: 1280, height: 800 }, reducedMotion: reduced ? "reduce" : "no-preference",
    ...(MOBILE ? { screen: { width: 390, height: 844 }, hasTouch: true } : {}),
  });
  await context.addInitScript(([mobile, on, key]) => {
    sessionStorage.setItem("introPlayed", "true");
    if (on && !sessionStorage.getItem("__qwe")) { sessionStorage.setItem("__qwe", "1"); localStorage.setItem(key, "1"); }
    if (mobile) { // telefon: dotyk jako główne wejście (Playwright hasTouch nie przestawia „pointer: coarse”)
      const real = window.matchMedia.bind(window);
      window.matchMedia = (q) => { const m = real(q); const over = q === "(pointer: coarse)" ? true : q === "(any-pointer: fine)" ? false : null; return over === null ? m : new Proxy(m, { get: (t, k) => (k === "matches" ? over : typeof t[k] === "function" ? t[k].bind(t) : t[k]) }); };
    }
  }, [MOBILE, expert, KEY]);
  const page = await context.newPage();
  const errors = [];
  page.on("pageerror", (e) => errors.push("pageerror: " + e.message));
  await page.goto(APP_URL, { waitUntil: "load" });
  await page.evaluate(() => { document.getElementById("heroSplash")?.remove(); localStorage.removeItem("dwb-quick-wheel-v1"); });
  await page.setInputFiles("#fileInput", [SAMPLE]);
  await page.waitForFunction(() => document.getElementById("loadingOverlay")?.classList.contains("hidden"), null, { timeout: 30000 });
  await page.evaluate(() => {
    document.querySelectorAll(".toast").forEach((t) => t.remove());
    // dziennik: ile razy koło się pokazało i co zostało wybrane (zdarzenia modułu)
    window.__opens = 0; window.__picks = [];
    document.addEventListener("quickwheel:open", () => window.__opens++);
    document.addEventListener("quickwheel:pick", (e) => window.__picks.push({ id: e.detail.item.id, expert: !!e.detail.expert }));
  });
  await page.clock.install({ time: await page.evaluate(() => Date.now()) }); // zegar idzie normalnie; zatrzymuje go frozen()
  await sleep(500);
  return { context, page, errors };
}

/** Gest przy zatrzymanym zegarze strony. Aplikacja pokazuje koło po 220 ms zawahania, a w tłoku same polecenia testu trwały
 *  dłużej i koło słusznie się pojawiało. Tu między poleceniami mija 0 ms, a page.clock.runFor(100) to zawsze 100 ms. */
const frozen = async (page, gesture) => {
  await page.clock.pauseAt(await page.evaluate(() => Date.now() + 1000)); // zatrzymać da się tylko w przyszłości
  try { return await gesture(); } finally { await page.clock.resume(); }
};
const state = (page) => page.evaluate(() => document.querySelector(".qw")?.dataset.state || "none");
const log = (page) => page.evaluate(() => ({ opens: window.__opens, picks: window.__picks.slice() }));
const reset = (page) => page.evaluate(() => { window.__opens = 0; window.__picks = []; });
const railOn = (page, key) => page.evaluate((k) => document.getElementById("rbRail")?.querySelector(`[data-rail="${k}"]`)?.getAttribute("aria-pressed") === "true", key);
const closeRail = async (page) => { await page.evaluate(() => { const r = typeof dwbRail !== "undefined" ? dwbRail : null; r?.close?.(); }); await sleep(500); };
const isReading = (page) => page.evaluate(() => document.getElementById("readMode").checked);
const setMode = async (page, m) => { await page.evaluate((x) => document.querySelector(`.mode-btn[data-mode="${x}"]`).click(), m); await sleep(500); };
const flashInfo = (page) => page.evaluate(() => {
  const f = document.querySelector(".qw-flash");
  return f ? { text: f.textContent, shown: f.hasAttribute("data-show"), transform: getComputedStyle(f).transform } : null;
});
const FIND = {
  text: `() => collectPreviewParagraphElements(document.querySelector(".docx-preview-host")).filter((x) => x.isContentEditable && x.textContent.length > 60 && !x.closest("table") && !styleHeadingLevel(x))[2]`,
  cell: `() => [...document.querySelectorAll(".docx-preview-host td, .docx-preview-host th")].filter((c) => c.textContent.trim().length > 0 && c.querySelector(".docx-editable-p"))[1]`,
};
const pointOf = async (page, fnSrc) => {
  const r = await page.evaluate((src) => {
    const el = new Function("return (" + src + ")")()();
    if (!el) return null;
    el.scrollIntoView({ block: "center" });
    const b = el.getBoundingClientRect();
    return { x: Math.round(b.left + Math.min(b.width / 2, 120)), y: Math.round(b.top + b.height / 2) };
  }, fnSrc);
  await sleep(250);
  return r;
};

async function run() {
  const browser = await pw[ENGINE].launch({ headless: true });
  const results = [];
  const check = (name, ok, detail = "") => results.push({ name, ok: !!ok, detail: typeof detail === "string" ? detail : JSON.stringify(detail) });
  const mid = (page, type) => page.mouse[type]({ button: "middle" });
  const closeAll = async (page) => { await page.keyboard.press("Escape"); await sleep(150); await page.keyboard.press("Escape"); await sleep(300); };
  /** Szybki ruch: wciśnij, od razu odjedź (kilka kroków, bez pauzy), puść. */
  const flick = async (page, x, y, dx, dy) => {
    await page.mouse.move(x, y);
    await frozen(page, async () => {
      await mid(page, "down");
      await page.mouse.move(x + dx, y + dy, { steps: 3 });
      await mid(page, "up");
    });
    await sleep(150);
  };

  // ── telefon: pola nie ma, koła nie ma (nawet przy zapisanej opcji) ──
  if (MOBILE) {
    const { context, page, errors } = await boot(browser, { expert: true });
    const field = await page.evaluate(() => { const f = document.getElementById("qwExpertField"); return { hidden: f.hidden, shown: !!(f.offsetWidth || f.offsetHeight) }; });
    check("telefon: pole „Szybki ruch w kole poleceń” jest ukryte", field.hidden && !field.shown, field);
    await flick(page, 195, 400, 0, -110);
    check("telefon: środkowy przycisk + ruch nic nie robi (koła i polecenia nie ma)", (await state(page)) === "none" && (await log(page)).picks.length === 0 && !(await flashInfo(page)), { st: await state(page), l: await log(page) });
    check("telefon: bez błędów", errors.length === 0, errors);
    await context.close(); await browser.close();
    return finish(results);
  }

  // ── opcja wyłączona (domyślnie): koło rysuje się od razu, jak dotąd ──
  {
    const { context, page, errors } = await boot(browser, { expert: false });
    check("ustawienie jest domyślnie wyłączone i niczego nie zapisano", (await page.evaluate(() => document.getElementById("qwExpert").checked)) === false && (await page.evaluate((k) => localStorage.getItem(k), KEY)) === null, "");
    await page.mouse.move(700, 450);
    await mid(page, "down");
    await page.mouse.move(700, 350, { steps: 3 });
    await sleep(60);
    check("wyłączone: koło jest widoczne już podczas przeciągania", (await state(page)) === "open", await state(page));
    await mid(page, "up"); await sleep(400);
    const l = await log(page);
    check("wyłączone: puszczenie wybiera Znajdź jak dotąd (bez znaku przy kursorze)", (await railOn(page, "find")) && l.picks[0]?.id === "find" && l.picks[0].expert === false && !(await flashInfo(page)), l);
    await closeRail(page);
    await reset(page);
    await page.mouse.move(700, 450); await mid(page, "down"); await sleep(80); await mid(page, "up"); await sleep(400);
    check("wyłączone: zwykłe kliknięcie zostawia koło otwarte", (await state(page)) === "open", await state(page));
    await closeAll(page);
    check("wyłączone: bez błędów", errors.length === 0, errors);
    await context.close();
  }

  // ── opcja włączona ──
  {
    const { context, page, errors } = await boot(browser, { expert: true });
    check("włączone: pole wyboru pokazuje zapisany stan", await page.evaluate(() => document.getElementById("qwExpert").checked), "");

    // Czytanie: szybki ruch w górę = Znajdź (kotwica), koła nie było
    await flick(page, 700, 450, 0, -110);
    let l = await log(page);
    check("szybki ruch w górę uruchamia Znajdź (panel szukania)", (await railOn(page, "find")) && l.picks.length === 1 && l.picks[0].id === "find" && l.picks[0].expert, l);
    check("szybki ruch: koło nie pojawiło się ani na chwilę (brak zdarzenia otwarcia, tarcza ukryta)", l.opens === 0 && ["none", "closed"].includes(await state(page)), { opens: l.opens, st: await state(page) });
    const f1 = await flashInfo(page);
    check("znak przy kursorze pokazuje nazwę polecenia", f1 && f1.shown && f1.text === "Znajdź", f1);
    await sleep(900);
    const f2 = await flashInfo(page);
    check("znak zanika po ok. 600 ms", f2 && !f2.shown, f2);
    await closeRail(page);

    // zawahanie: koło pojawia się, a gest działa jak zwykłe przeciągnięcie
    await reset(page);
    await page.mouse.move(700, 450);
    await mid(page, "down");
    await sleep(450);
    check("zawahanie (brak ruchu przez ~220 ms): koło się pojawia", (await state(page)) === "open" && (await log(page)).opens === 1, await state(page));
    await page.mouse.move(700, 330, { steps: 4 });
    await mid(page, "up"); await sleep(400);
    l = await log(page);
    check("po zawahaniu przeciągnięcie i puszczenie wybiera po staremu (Znajdź, bez znaku)", (await railOn(page, "find")) && l.picks[0]?.id === "find" && !l.picks[0].expert && !(await flashInfo(page))?.shown, l);
    await closeRail(page);

    // szybki wypad, potem pauza z wciśniętym przyciskiem: koło się pokazuje
    await reset(page);
    await page.mouse.move(700, 450);
    await mid(page, "down");
    await page.mouse.move(700, 340, { steps: 3 });
    await sleep(500);
    const paused = await state(page);
    await mid(page, "up"); await sleep(400);
    check("szybki wypad i długa pauza z wciśniętym przyciskiem: koło się pokazuje", paused === "open", paused);
    await closeRail(page); await closeAll(page);

    // szybki klik bez ruchu: koło zostaje otwarte
    await reset(page);
    await page.mouse.move(700, 450);
    await mid(page, "down"); await sleep(60); await mid(page, "up"); await sleep(350);
    check("szybki klik: koło pojawia się i zostaje otwarte", (await state(page)) === "open" && (await log(page)).opens === 1, await state(page));
    await closeAll(page);

    // drobny ruch poniżej progu: zwykłe koło, nic nie uruchomione
    await reset(page);
    await flick(page, 700, 450, 0, -20);
    await sleep(200);
    check("ruch poniżej progu (20 px): koło zostaje otwarte, nic nie uruchomione", (await state(page)) === "open" && (await log(page)).picks.length === 0, { st: await state(page), l: await log(page) });
    await closeAll(page);

    // krótki ruch (6-36 px) tuż przy lewej krawędzi okna (środek koła jest wtedy przesunięty): koło otwarte, nic nie uruchomione
    for (const [dx, dy] of [[-20, 0], [-20, -20], [25, 0], [0, 25]]) {
      await reset(page);
      await flick(page, 12, 420, dx, dy);
      await sleep(200);
      l = await log(page);
      check(`krótki ruch (${dx}, ${dy}) przy lewej krawędzi okna: koło otwarte, nic nie uruchomione`, l.picks.length === 0 && (await state(page)) === "open", { l, st: await state(page) });
      await closeAll(page);
    }

    // niewidoczne koło: strzałki i Enter niczego nie wybierają; drugi (lewy) klik przerywa gest
    await reset(page);
    await page.mouse.move(700, 450);
    l = await frozen(page, async () => {
      await mid(page, "down");
      await page.keyboard.press("ArrowRight"); await page.keyboard.press("ArrowRight"); await page.keyboard.press("Enter");
      await page.clock.runFor(100);
      return log(page);
    });
    check("niewidoczne koło: strzałki i Enter niczego nie wybierają i nie pokazują koła", l.picks.length === 0 && l.opens === 0, l);
    await mid(page, "up"); await sleep(300); await closeAll(page);
    await reset(page);
    await page.mouse.move(700, 450);
    await frozen(page, async () => {
      await mid(page, "down");
      await page.mouse.click(700, 450);
      await page.mouse.move(700, 340, { steps: 3 });
      await mid(page, "up");
    });
    await sleep(300);
    l = await log(page);
    check("lewy klik w trakcie niewidocznego gestu przerywa go (potem ruch i puszczenie nic nie uruchamiają)", l.picks.length === 0 && !(await railOn(page, "find")), l);
    await closeAll(page);

    // zawahanie liczy się od OSTATNIEGO ruchu: wolny, ciągły ruch po szybkim wypadzie nie pokazuje koła
    await reset(page);
    await page.mouse.move(700, 500);
    const slow = await frozen(page, async () => {
      await mid(page, "down");
      await page.mouse.move(700, 400, { steps: 3 });
      for (let i = 1; i <= 8; i++) { await page.mouse.move(700, 400 - i * 8, { steps: 1 }); await page.clock.runFor(100); }
      const st = await state(page);
      await mid(page, "up");
      return st;
    });
    await sleep(400);
    l = await log(page);
    check("ciągły wolny ruch po szybkim wypadzie (ponad 800 ms): koło się nie pokazuje, puszczenie uruchamia polecenie", slow !== "open" && l.opens === 0 && l.picks[0]?.id === "find" && l.picks[0].expert, { slow, l });
    await closeRail(page); await closeAll(page);

    // wypad i powrót do środka: koło + anulowanie po puszczeniu
    await reset(page);
    await page.mouse.move(700, 450);
    await mid(page, "down");
    await page.mouse.move(700, 350, { steps: 3 });
    await page.mouse.move(700, 452, { steps: 3 });
    const back = await state(page);
    await mid(page, "up"); await sleep(350);
    check("wypad i powrót do środka: koło się pokazuje, puszczenie w środku nic nie robi", back === "open" && (await state(page)) === "closed" && (await log(page)).picks.length === 0, { back, l: await log(page) });

    // ruch w stronę „ostatnio użytych” (SE): koło, nie polecenie
    await reset(page);
    await flick(page, 700, 450, 100, 100);
    await sleep(250);
    l = await log(page);
    check("ruch w stronę „ostatnio użytych” otwiera koło i niczego nie uruchamia", (await state(page)) === "open" && l.picks.length === 0 && l.opens === 1, { st: await state(page), l });
    await closeAll(page);

    // ── Edycja: polecenia zależne od miejsca działają na miejscu pod kursorem myszy ──
    await setMode(page, "edit");
    await reset(page);
    let pt = await pointOf(page, FIND.text);
    await flick(page, pt.x, pt.y, -110, 0); // lewo = Czytanie (tryb dokumentu)
    l = await log(page);
    check("tekst w Edycji: szybki ruch w lewo uruchamia Czytanie, bez koła", (await isReading(page)) && l.picks.length === 1 && l.picks[0].id === "mode" && l.picks[0].expert && l.opens === 0, { l, reading: await isReading(page) });
    const f3 = await flashInfo(page);
    check("znak po poleceniu kontekstowym ma jego nazwę", f3 && f3.shown && /Czytanie|Read/.test(f3.text), f3);
    await sleep(900);
    await setMode(page, "edit");
    await reset(page);

    // komórka tabeli: kursor stoi w akapicie poza tabelą; NE = Wstaw w tabeli działa na komórce pod myszą
    await page.evaluate(() => { const p = collectPreviewParagraphElements(document.querySelector(".docx-preview-host")).filter((x) => x.isContentEditable && !x.closest("table") && x.textContent.length > 60)[1]; p.focus(); placeCaret(p, 2); });
    pt = await pointOf(page, FIND.cell);
    const cellIdx = await page.evaluate((src) => { const c = new Function("return (" + src + ")")()(); return [...document.querySelectorAll(".docx-preview-host td, .docx-preview-host th")].indexOf(c); }, FIND.cell);
    const inTableBefore = await page.evaluate(() => !!getSelection().anchorNode?.parentElement?.closest("table"));
    await flick(page, pt.x, pt.y, 90, -90);
    await sleep(500);
    l = await log(page);
    const tb = await page.evaluate((ci) => {
      const cell = document.querySelectorAll(".docx-preview-host td, .docx-preview-host th")[ci];
      const an = getSelection().anchorNode;
      return { inCell: !!an && cell.closest("table").contains(an), pop: !!document.querySelector(".compose-pop") };
    }, cellIdx);
    check("komórka: szybki ruch NE uruchamia Wstaw w tabeli bez koła, na komórce pod myszą (kursor przeniesiony z akapitu poza tabelą)", l.picks.length === 1 && l.picks[0].id === "tblInsert" && l.picks[0].expert && l.opens === 0 && !inTableBefore && tb.inCell && tb.pop, { l, inTableBefore, tb });
    await closeAll(page);
    await sleep(500);

    // prawdziwe polecenie z danger (Usuń w tabeli, lewy górny skos): koło zamiast uruchomienia
    await reset(page);
    const tablesBefore = await page.evaluate(() => document.querySelectorAll(".docx-preview-host table").length);
    pt = await pointOf(page, FIND.cell);
    await flick(page, pt.x, pt.y, -90, -90);
    await sleep(300);
    l = await log(page);
    const popAfter = await page.evaluate(() => !!document.querySelector(".compose-pop"));
    check("Usuń w tabeli (danger): szybki ruch NW otwiera koło i niczego nie uruchamia (brak okienka, tabela cała)", (await state(page)) === "open" && l.picks.length === 0 && l.opens === 1 && !popAfter && (await page.evaluate(() => document.querySelectorAll(".docx-preview-host table").length)) === tablesBefore, { st: await state(page), l, popAfter });
    check("Usuń w tabeli: w otwartym kole ma flagę danger (stoi na lewym górnym skosie)", await page.evaluate(() => [...document.querySelectorAll(".qw-item")].map((b) => b.dataset.id)[7]) === "tblDelete", await page.evaluate(() => [...document.querySelectorAll(".qw-item")].map((b) => b.dataset.id)));
    await closeAll(page);
    // każde polecenie niszczące w module Documents ma danger (lista z kodu, nie z pamięci): opisane ręcznie i wykryte ze wstążki
    const flagged = await page.evaluate(() => dwbWheelCommands.ALL.filter((c) => c.danger).map((c) => c.id).sort());
    check("flaga danger: Usuń w tabeli, Akceptuj/Odrzuć wszystkie i Usuń komentarze", flagged.join() === "acceptAll,rejectAll,removeComments,tblDelete", flagged);
    const found = await page.evaluate(() => dwbWheelCommands.discoverRibbon().filter((c) => c.danger).map((c) => c.id).sort());
    check("flaga danger wśród wykrytych ze wstążki: Wklej i Wytnij (nadpisują albo usuwają treść)", found.join() === "rb-act-cut,rb-act-paste", found);
    await sleep(600);

    // Q: przytrzymaj Q, szybko ruszyć myszą, puść (Czytanie: Q jest wolne)
    await setMode(page, "read");
    await reset(page);
    await page.evaluate(() => document.getElementById("docViewport").focus());
    await page.mouse.move(700, 450);
    await frozen(page, async () => {
      await page.keyboard.down("q");
      await page.mouse.move(700, 340, { steps: 3 });
      await page.keyboard.up("q");
    });
    await sleep(400);
    l = await log(page);
    check("Q + szybki ruch w górę + puszczenie Q uruchamia Znajdź bez koła", (await railOn(page, "find")) && l.picks[0]?.id === "find" && l.picks[0].expert && l.opens === 0, l);
    await closeRail(page);
    await reset(page);
    await page.evaluate(() => document.getElementById("docViewport").focus());
    await page.mouse.move(700, 450);
    await page.keyboard.down("q");
    await sleep(450);
    const qh = await state(page);
    await page.keyboard.up("q"); await sleep(350);
    check("Q przytrzymane bez ruchu: koło pojawia się jak dotąd, puszczenie w środku nic nie robi", qh === "open" && (await state(page)) === "closed" && (await log(page)).picks.length === 0, qh);

    // Q w akapicie Edycji pisze literę, także gdy mysz ruszy szybko (tryb ekspercki nie przejmuje klawisza)
    await setMode(page, "edit");
    await reset(page);
    const para = await page.evaluate(() => { const p = collectPreviewParagraphElements(document.querySelector(".docx-preview-host")).filter((x) => x.isContentEditable && x.textContent.length > 40 && !x.closest("table"))[3]; window.__p = p; p.scrollIntoView({ block: "center" }); p.focus(); placeCaret(p, 0); return p.textContent.length; });
    await sleep(300);
    const before = await page.evaluate(() => window.__p.textContent);
    await page.mouse.move(700, 450);
    await page.keyboard.down("q");
    await page.mouse.move(700, 340, { steps: 3 });
    await page.keyboard.up("q");
    await sleep(400);
    const after = await page.evaluate(() => window.__p.textContent);
    check("Q w akapicie Edycji pisze literę, nawet z szybkim ruchem myszy (bez koła i polecenia)", after.length === before.length + 1 && after.includes("q") && (await log(page)).picks.length === 0 && (await state(page)) !== "open", { para, before: before.slice(0, 20), after: after.slice(0, 20), l: await log(page) });
    await page.evaluate(() => dwbUndo.undo()); await sleep(500);

    // przełącznik w ustawieniach: wyłączenie zapisuje się i od razu działa
    await page.evaluate(() => document.getElementById("qwExpert").click());
    check("ustawienie: wyłączenie zapisuje się w pamięci", (await page.evaluate((k) => localStorage.getItem(k), KEY)) === "0", await page.evaluate((k) => localStorage.getItem(k), KEY));
    await setMode(page, "read");
    await reset(page);
    await page.mouse.move(700, 450);
    await mid(page, "down");
    await page.mouse.move(700, 350, { steps: 3 });
    await sleep(60);
    const off = await state(page);
    await mid(page, "up"); await sleep(400);
    check("po wyłączeniu w ustawieniach koło znów rysuje się od razu", off === "open", off);
    await closeRail(page); await closeAll(page);
    check("włączone: bez błędów", errors.length === 0, errors);
    await context.close();
  }

  // ── włączenie w ustawieniach zapisuje się i działa bez przeładowania ──
  {
    const { context, page } = await boot(browser, { expert: false });
    await page.evaluate(() => document.getElementById("qwExpert").click());
    check("ustawienie: włączenie zapisuje się w pamięci", (await page.evaluate((k) => localStorage.getItem(k), KEY)) === "1", "");
    await flick(page, 700, 450, 0, -110);
    check("po włączeniu w ustawieniach szybki ruch działa od razu (bez przeładowania)", (await log(page)).picks[0]?.expert === true && (await log(page)).opens === 0, await log(page));
    await closeRail(page);
    await context.close();
  }

  // ── „ogranicz ruch”: znak bez przesunięcia ──
  {
    const { context, page } = await boot(browser, { expert: true, reduced: true });
    await flick(page, 700, 450, 0, -110);
    const f = await flashInfo(page);
    check("ogranicz ruch: znak pojawia się bez przesunięcia (transform: none)", f && f.shown && f.transform === "none", f);
    await sleep(900);
    const g = await flashInfo(page);
    check("ogranicz ruch: znak zanika", g && !g.shown, g);
    await closeRail(page);
    await context.close();
  }

  await browser.close();
  finish(results);
}

function finish(results) {
  let bad = 0;
  for (const r of results) { if (!r.ok) bad++; console.log(`${r.ok ? "✓" : "✗"} ${r.name}${r.ok ? "" : "  → " + r.detail}`); }
  console.log(`\nquick-wheel-expert (${ENGINE}${MOBILE ? ", telefon" : ""}): ${results.length - bad}/${results.length}`);
  if (bad) process.exit(1);
}

run().catch((e) => { console.error(e); process.exit(1); });
