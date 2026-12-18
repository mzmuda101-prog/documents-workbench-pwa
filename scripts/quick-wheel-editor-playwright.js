// quick-wheel-editor-playwright.js — edytor koła poleceń w Documents Workbench (zębatka pod kołem; app/quick-wheel.js + quick-wheel-docs.js).
//
// Sprawdza: otwarcie zębatką (mysz, klawiatura, dotyk na tablecie), zmiana kotwicy, zmiana boku w jednym miejscu (inne miejsca bez zmian),
// przeciąganie wycinka na wycinek (zamiana, odmowa, ruch poza koło), obsługa bez myszy (strzałki, Enter, lista z wyszukiwarką),
// brak dubli w kole (kotwice i boki liczą się razem, we wszystkich 11 miejscach), przywracanie miejsca i całości, zapis po przeładowaniu,
// nieznane polecenie w zapisie, polecenia niszczące (oznaczone, nadal chronione przed szybkim ruchem), polecenia wykryte automatycznie
// z wstążki (nowy przycisk sam trafia do edytora, działa z koła, ale nie z szybkiego ruchu; niszczące i wykryte nie trafiają do „ostatnich”
// po kliknięciu na wstążce), cele dotyku ≥ 44 px, „ogranicz ruch”, PL/EN bez ucinania podpisów oraz telefon 390 px (koła, więc i zębatki, nie ma).
// ENGINE=webkit — Safari; MOBILE=1 — telefon 390 px; TOUCH=1 — tablet dotykowy 1024 px (stuknięcia i przeciąganie palcem).
//
// Uruchom z serwerem na APP_URL (domyślnie http://127.0.0.1:7823/).

const playwright = require("playwright");
const path = require("path");
const { APP_URL } = require("./docx-test-helpers");

const ENGINE = process.env.ENGINE === "webkit" ? "webkit" : "chromium";
const MOBILE = process.env.MOBILE === "1";
const TOUCH = process.env.TOUCH === "1";
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
const SAMPLE = path.join(__dirname, "..", "docs", "samples", "przewodnik.docx");
const KEY = "dwb-quick-wheel-layout-v1";
const HIST = "dwb-quick-wheel-v1";
const EXPERT_KEY = "dwb-quick-wheel-expert-v1";
const LANG_KEY = "documents-workbench-lang";
const PLACE_IDS = ["text", "selection", "heading", "table", "image", "reading", "readSel", "readImage", "pdf", "none", "default"];

/** init: słownik localStorage ustawiany RAZ przed startem (przeładowanie go nie nadpisuje). */
async function open(browser, { init = {}, lang = "pl", reduced = false, file = true, mode = "read" } = {}) {
  const phone = MOBILE;
  const context = await browser.newContext({
    serviceWorkers: "block", reducedMotion: reduced ? "reduce" : "no-preference",
    viewport: phone ? { width: 390, height: 844 } : TOUCH ? { width: 1024, height: 768 } : { width: 1280, height: 800 },
    ...(phone ? { screen: { width: 390, height: 844 } } : {}),
    hasTouch: TOUCH || phone, isMobile: (TOUCH || phone) && ENGINE === "chromium",
  });
  await context.addInitScript(([i, l, coarse]) => {
    if (coarse) {
      const real = window.matchMedia.bind(window);
      window.matchMedia = (q) => {
        const m = real(q);
        const over = q === "(pointer: coarse)" ? true : q === "(any-pointer: fine)" ? false : q === "(hover: hover)" ? false : null;
        return over === null ? m : new Proxy(m, { get: (t, k) => (k === "matches" ? over : typeof t[k] === "function" ? t[k].bind(t) : t[k]) });
      };
    }
    sessionStorage.setItem("introPlayed", "true");
    if (!sessionStorage.getItem("__qwe")) {
      sessionStorage.setItem("__qwe", "1"); localStorage.clear();
      if (l === "en") localStorage.setItem("documents-workbench-lang", "en");
      for (const [k, v] of Object.entries(i)) localStorage.setItem(k, v);
    }
  }, [init, lang, TOUCH]);
  const page = await context.newPage();
  const errors = [];
  page.on("pageerror", (e) => errors.push("pageerror: " + e.message));
  await load(page, file, mode);
  return { context, page, errors };
}
async function load(page, file = true, mode = "read") {
  await page.goto(APP_URL, { waitUntil: "load" });
  await page.evaluate(() => document.getElementById("heroSplash")?.remove());
  if (file) {
    await page.setInputFiles("#fileInput", [SAMPLE]);
    await page.waitForFunction(() => document.getElementById("loadingOverlay")?.classList.contains("hidden"), null, { timeout: 30000 });
    await page.evaluate(() => document.querySelectorAll(".toast").forEach((t) => t.remove()));
    await setMode(page, mode);
  }
  await sleep(400);
}
const setMode = async (page, m) => { await page.evaluate((x) => document.querySelector(`.mode-btn[data-mode="${x}"]`)?.click(), m); await sleep(600); };

/** Środek elementu danego rodzaju (przewinięty do widoku, trafialny): kursor nad nim = to miejsce koła. */
const spot = (page, kind) => page.evaluate((k) => {
  const host = ".docx-preview-host";
  const pick = {
    cell: () => document.querySelector(`${host} td`),
    img: () => document.querySelector(`${host} img`),
    heading: () => [...document.querySelectorAll(`${host} p`)].find((p) => typeof styleHeadingLevel === "function" && styleHeadingLevel(p) > 0 && !p.closest("table")),
    para: () => [...document.querySelectorAll(`${host} p`)].find((p) => (p.textContent || "").trim().length > 80 && !p.closest("table") && !(typeof styleHeadingLevel === "function" && styleHeadingLevel(p) > 0)),
  }[k]();
  pick.scrollIntoView({ block: "center" });
  const r = pick.getBoundingClientRect();
  const x = Math.min(Math.max(r.left + Math.min(r.width / 2, 200), 340), innerWidth - 340), y = Math.min(Math.max(r.top + r.height / 2, 200), innerHeight - 240);
  return { x, y, hit: !!document.elementFromPoint(x, y)?.closest(host) };
}, kind);

const wheelState = (page) => page.evaluate(() => document.querySelector(".qw")?.dataset.state || "none");
const wheelBy = (page) => page.evaluate(() => Object.fromEntries([...document.querySelectorAll(".qw .qw-item")].map((b) => [b.dataset.i, b.dataset.id])));
const edBy = (page) => page.evaluate(() => Object.fromEntries([...document.querySelectorAll(".qwe .qw-item")].map((b) => [b.dataset.i, b.dataset.id])));
const edOpen = (page) => page.evaluate(() => !!document.querySelector(".qwe") && document.querySelector(".qwe").dataset.state === "open");
const saved = (page) => page.evaluate((k) => JSON.parse(localStorage.getItem(k) || "null"), KEY);
const hist = (page) => page.evaluate((k) => JSON.parse(localStorage.getItem(k) || "[]"), HIST);
const placeVal = (page) => page.evaluate(() => document.querySelector(".qwe-place")?.value);
const rectOf = (page, sel) => page.evaluate((s) => { const r = document.querySelector(s)?.getBoundingClientRect(); return r ? { x: r.left + r.width / 2, y: r.top + r.height / 2, w: r.width, h: r.height, l: r.left, t: r.top, r: r.right, b: r.bottom } : null; }, sel);
const slot = (i) => `.qwe .qw-item[data-i="${i}"]`;
const picks = (page) => page.evaluate(() => { window.__picks = []; document.addEventListener("quickwheel:pick", (e) => window.__picks.push({ id: e.detail.item.id, expert: !!e.detail.expert })); });

async function openWheel(page, x = 640, y = 400) {
  if (TOUCH) {
    await page.evaluate(async ([px, py]) => {
      const fire = (type, id, x2) => (document.elementFromPoint(x2, py) || document.body).dispatchEvent(new PointerEvent(type, { pointerType: "touch", pointerId: id, isPrimary: id === 1, clientX: x2, clientY: py, bubbles: true, cancelable: true, composed: true, button: 0 }));
      fire("pointerdown", 1, px - 40); await new Promise((r) => setTimeout(r, 15)); fire("pointerdown", 2, px + 40);
      await new Promise((r) => setTimeout(r, 60)); fire("pointerup", 1, px - 40); fire("pointerup", 2, px + 40);
    }, [x, y]);
  } else {
    await page.mouse.move(x, y);
    await page.mouse.down({ button: "middle" });
    await sleep(60);
    await page.mouse.up({ button: "middle" });
  }
  await sleep(380);
}
async function openEditorViaGear(page, x, y) {
  await openWheel(page, x, y);
  const g = await rectOf(page, ".qw-foot");
  if (TOUCH) await page.touchscreen.tap(g.x, g.y); else await page.mouse.click(g.x, g.y);
  await sleep(450);
}
const noToasts = (page) => page.evaluate(() => document.querySelectorAll(".toast").forEach((t) => t.remove())); // dymek „zmiany w dokumencie” bywa nad „Gotowe” na tablecie
const closeEditor = async (page) => { await noToasts(page); await page.click(".qwe-done"); await sleep(300); };
const closeWheel = async (page) => { await page.keyboard.press("Escape"); await sleep(250); };

/** Przeciągnięcie wycinka na wycinek: mysz (prawdziwe zdarzenia) albo palec (syntetyczne PointerEvent typu touch). */
async function drag(page, from, to, { stop = false } = {}) {
  const a = await rectOf(page, slot(from));
  const b = typeof to === "number" ? await rectOf(page, slot(to)) : to;
  if (!TOUCH) {
    await page.mouse.move(a.x, a.y);
    await page.mouse.down();
    await page.mouse.move((a.x + b.x) / 2, (a.y + b.y) / 2, { steps: 4 });
    await page.mouse.move(b.x, b.y, { steps: 6 });
    if (stop) return;
    await page.mouse.up();
  } else {
    await page.evaluate(async ([ax, ay, bx, by, hold]) => {
      const ev = (type, x, y) => window.dispatchEvent(new PointerEvent(type, { pointerType: "touch", pointerId: 7, isPrimary: true, clientX: x, clientY: y, bubbles: true, cancelable: true, composed: true, button: 0 }));
      const el = document.elementFromPoint(ax, ay);
      el.dispatchEvent(new PointerEvent("pointerdown", { pointerType: "touch", pointerId: 7, isPrimary: true, clientX: ax, clientY: ay, bubbles: true, cancelable: true, composed: true, button: 0 }));
      for (let k = 1; k <= 10; k++) { ev("pointermove", ax + ((bx - ax) * k) / 10, ay + ((by - ay) * k) / 10); await new Promise((r) => setTimeout(r, 12)); }
      if (!hold) { ev("pointerup", bx, by); el.dispatchEvent(new MouseEvent("click", { bubbles: true, detail: 1 })); }
    }, [a.x, a.y, b.x, b.y, stop]);
  }
  await sleep(120);
}

const results = [];
async function run() {
  const browser = await playwright[ENGINE].launch({ headless: true });
  const check = (name, ok, detail = "") => results.push({ name, ok: !!ok, detail: typeof detail === "string" ? detail : JSON.stringify(detail) });
  const uniq = (ids) => new Set(ids.filter(Boolean)).size === ids.filter(Boolean).length;
  const optNames = (page) => page.evaluate(() => [...document.querySelectorAll(".qwe-opt .qwe-opt-name")].map((n) => n.textContent));

  // ── telefon: koła nie ma, więc zębatki i edytora też ──
  if (MOBILE) {
    const { context, page, errors } = await open(browser);
    await page.mouse.move(195, 400);
    await page.mouse.down({ button: "middle" }); await page.mouse.up({ button: "middle" });
    await sleep(300);
    check("telefon: środkowy przycisk nie otwiera koła, więc nie ma zębatki", (await wheelState(page)) !== "open" && !(await page.$(".qw:not([hidden]) .qw-foot")), await wheelState(page));
    check("telefon: edytora nie ma w oknie", !(await page.$(".qwe")), "");
    // edytor wywołany z API nie ucina niczego na wąskim ekranie (zabezpieczenie; użytkownik telefonu go nie dostaje)
    await page.evaluate(() => dwbQuickWheel.openEditor());
    await sleep(400);
    const box = await rectOf(page, ".qwe-box");
    const over = await page.evaluate(() => { const b = document.querySelector(".qwe-body"); return { sw: b.scrollWidth, cw: b.clientWidth, doc: document.documentElement.scrollWidth, vw: innerWidth }; });
    check("telefon 390 px (API): okno mieści się w ekranie, bez przewijania w poziomie", box && box.l >= 0 && box.r <= 390 && over.sw <= over.cw + 1 && over.doc <= over.vw, { box, over });
    await page.screenshot({ path: process.env.SHOT_DIR ? `${process.env.SHOT_DIR}/editor-390.png` : "/tmp/qwe-390.png" });
    await page.evaluate(() => dwbQuickWheel.closeEditor());
    check("telefon: bez błędów", errors.length === 0, errors);
    await context.close();
    await browser.close();
    return finish(results);
  }

  // ── otwarcie zębatką; zmiana kotwicy; działanie w kole i w szybkim ruchu; zapis po przeładowaniu ──
  {
    const { context, page, errors } = await open(browser, { init: { [EXPERT_KEY]: "1" } });
    await openWheel(page);
    const g = await rectOf(page, ".qw-foot");
    check("koło ma zębatkę pod tarczą", !!g && g.y > (await rectOf(page, ".qw-disc")).b, g);
    check(TOUCH ? "zębatka na tablecie ma ≥ 44 px" : "zębatka ma ≥ 32 px", g && g.w >= (TOUCH ? 44 : 32) && g.h >= (TOUCH ? 44 : 32), g);
    if (TOUCH) await page.touchscreen.tap(g.x, g.y); else await page.mouse.click(g.x, g.y);
    await sleep(450);
    check("zębatka otwiera edytor, koło się zamyka", (await edOpen(page)) && (await wheelState(page)) !== "open", { ed: await edOpen(page), w: await wheelState(page) });
    check("edytor pokazuje miejsce, w którym otwarto koło (Czytanie)", (await placeVal(page)) === "reading", await placeVal(page));
    check("edytor: 11 miejsc na liście, „poza tekstem” ostatnie", (await page.evaluate(() => [...document.querySelectorAll(".qwe-place option")].map((o) => o.value))).join() === PLACE_IDS.join(), "");
    const by0 = await edBy(page);
    check("podgląd = to samo koło: Znajdź u góry, Zapisz na dole, Nawigacja, Drukuj, Czytanie/Edycja, Statystyki z boków", by0[0] === "find" && by0[4] === "save" && by0[1] === "nav" && by0[2] === "print" && by0[6] === "mode" && by0[7] === "stats", by0);
    const cls = await page.evaluate(() => { const d = document.querySelector(".qwe .qw-disc"); return { disc: !!d, glass: !!d.querySelector(".qw-glass"), seps: d.querySelectorAll(".qw-seps line").length, items: d.querySelectorAll(".qw-item").length }; });
    check("podgląd używa klas koła (qw-disc, qw-glass, qw-item) i 8 wycinków", cls.disc && cls.glass && cls.seps === 8 && cls.items === 8, cls);

    // zmiana kotwicy: góra ← Statystyki (stoją z boku tego miejsca, więc zamieniają się ze starą kotwicą Znajdź)
    await page.click(slot(0));
    check("kliknięcie wycinka wybiera go (lista poleceń dla kotwicy)", (await page.evaluate(() => document.querySelector(".qwe-sub").textContent)).includes("góra"), "");
    const names = await optNames(page);
    check("lista kotwicy: tylko polecenia działające wszędzie (bez Wstaw w tabeli, Zastąp obraz)", names.includes("Statystyki") && names.includes("Nawigacja") && !names.includes("Wstaw w tabeli") && !names.includes("Zastąp obraz"), names);
    check("lista kotwicy obejmuje też polecenia wykryte ze wstążki (np. Wklej, Linia pozioma)", names.includes("Wklej") && names.includes("Linia pozioma"), names.length);
    await page.fill(".qwe-search", "statyst");
    await sleep(100);
    const filtered = await optNames(page);
    check("wyszukiwarka zawęża listę (statyst → Statystyki)", filtered.length >= 1 && filtered.includes("Statystyki") && filtered.length < names.length, filtered);
    await page.click('.qwe-opt[data-id="stats"]');
    await sleep(200);
    const by1 = await edBy(page);
    check("kotwica zmieniona od razu w podglądzie: góra = Statystyki, Znajdź zajęło dawne miejsce Statystyk (bez dubla)", by1[0] === "stats" && by1[7] === "find" && uniq(Object.values(by1)), by1);
    const sv = await saved(page);
    check("zapis z wersją schematu: { v: 1, anchors: [stats, save], places.reading… }", sv && sv.v === 1 && sv.anchors?.join() === "stats,save" && sv.places?.reading?.join() === "nav,print,mode,find", sv);
    await closeEditor(page);
    check("edytor zamknięty (Gotowe)", !(await page.$(".qwe")), "");
    await openWheel(page);
    const w1 = await wheelBy(page);
    check("koło od razu pokazuje nową kotwicę (góra Statystyki) i nowy bok (lewy górny skos Znajdź)", w1[0] === "stats" && w1[4] === "save" && w1[7] === "find", w1);
    check("w kole nie ma dubli", uniq(Object.values(w1)), w1);
    await closeWheel(page);

    // szybki ruch (tryb ekspercki) też korzysta z nowego układu: w górę = Statystyki
    if (!TOUCH) {
      await picks(page);
      await page.mouse.move(640, 400); await page.mouse.down({ button: "middle" });
      await page.mouse.move(640, 290, { steps: 3 }); await page.mouse.up({ button: "middle" });
      await sleep(450);
      const p = await page.evaluate(() => window.__picks);
      check("szybki ruch w górę uruchamia nową kotwicę (Statystyki), bez rysowania koła", p.length === 1 && p[0].id === "stats" && p[0].expert, p);
      await page.evaluate(() => document.querySelector("#panelClose, .panel-close")?.click());
      await page.keyboard.press("Escape"); await sleep(250);
    }

    // przeładowanie: układ zostaje
    await load(page);
    await openWheel(page);
    const w2 = await wheelBy(page);
    check("po przeładowaniu strony układ użytkownika zostaje", w2[0] === "stats" && w2[7] === "find", w2);
    await closeWheel(page);
    check("bez błędów (zmiana kotwicy)", errors.length === 0, errors);
    await context.close();
  }

  // ── zmiana boku w jednym miejscu (Akapit); inne miejsca bez zmian; koło nad akapitem a nad tabelą ──
  {
    const { context, page, errors } = await open(browser, { mode: "edit" });
    const sp = await spot(page, "para");
    check("pomocnik: kursor nad akapitem trafia w podgląd dokumentu", sp.hit, sp);
    await openEditorViaGear(page, sp.x, sp.y);
    check("koło otwarte nad akapitem w Edycji: edytor startuje w miejscu „Akapit”", (await edOpen(page)) && (await placeVal(page)) === "text", await placeVal(page));
    let by = await edBy(page);
    check("akapit domyślnie: Punktory, Tabela, Czytanie/Edycja, Obraz", by[1] === "bullets" && by[2] === "table" && by[6] === "mode" && by[7] === "image", by);
    // zmiana jednego boku: prawy górny skos (1) ← Numeracja (polecenie wszędzie, stoi dziś tylko w „ostatnich”)
    await page.click(slot(1));
    const names = await optNames(page);
    check("lista boku akapitu: polecenia wspólne (bez poleceń tabeli i obrazu)", names.includes("Numeracja") && names.includes("Link") && !names.includes("Wstaw w tabeli") && !names.includes("Zawijanie") && uniq(names), names);
    await page.fill(".qwe-search", "numer");
    await page.click('.qwe-opt[data-id="numbering"]');
    await sleep(200);
    by = await edBy(page);
    check("bok zmieniony: prawy górny skos = Numeracja, reszta akapitu bez zmian", by[1] === "numbering" && by[2] === "table" && by[6] === "mode" && by[7] === "image", by);
    const defaults = await page.evaluate(() => dwbWheelCommands.CONTEXTS);
    const others = {};
    for (const pid of PLACE_IDS.filter((x) => x !== "text")) { await page.selectOption(".qwe-place", pid); await sleep(80); const b = await edBy(page); others[pid] = [b[1], b[2], b[6], b[7]]; }
    check("pozostałe 10 miejsc zostało domyślnych", PLACE_IDS.filter((x) => x !== "text").every((pid) => others[pid].join() === defaults[pid].join()), others);
    check("zapis rzadki: tylko zmienione miejsce", JSON.stringify((await saved(page))?.places) === JSON.stringify({ text: ["numbering", "table", "mode", "image"] }) && !(await saved(page)).anchors, await saved(page));
    await page.selectOption(".qwe-place", "text"); await sleep(120);

    // przeciąganie: prawy górny skos (1) ↔ lewy górny skos (7)
    await drag(page, 1, 7);
    by = await edBy(page);
    check("przeciągnięcie wycinka na wycinek zamienia je miejscami (Numeracja ↔ Obraz)", by[1] === "image" && by[7] === "numbering", by);
    check("po przeciągnięciu nie zostaje duch ani znacznik", (await page.evaluate(() => document.querySelectorAll(".qwe-ghost, [data-drag], [data-drop]").length)) === 0, "");
    check("zamiana zapisana", (await saved(page))?.places?.text?.join() === "image,table,mode,numbering", await saved(page));
    const before = JSON.stringify(await edBy(page));
    await drag(page, 1, 3); // „ostatnie” (dolny skos): bez zmian
    check("upuszczenie na wycinek „ostatnie” nic nie zmienia", JSON.stringify(await edBy(page)) === before, await edBy(page));
    await drag(page, 2, { x: 30, y: 30 });
    check("upuszczenie poza kołem nic nie zmienia", JSON.stringify(await edBy(page)) === before, await edBy(page));
    if (!TOUCH) {
      await drag(page, 1, 3, { stop: true });
      const marks = await page.evaluate(() => ({ drop: document.querySelector('.qwe .qw-item[data-i="3"]')?.getAttribute("data-drop"), ghost: !!document.querySelector(".qwe-ghost"), src: document.querySelector('.qwe .qw-item[data-i="1"]')?.hasAttribute("data-drag") }));
      check("w trakcie przeciągania: duch sunie za kursorem, źródło przygaszone, niedozwolony cel oznaczony (no)", marks.ghost && marks.src && marks.drop === "no", marks);
      await page.mouse.up(); await sleep(300);
      await drag(page, 2, 6, { stop: true });
      const gs = await page.evaluate(() => { const gh = document.querySelector(".qwe-ghost"); const cs = getComputedStyle(gh); return { tr: gh.style.transform, pos: cs.position }; });
      check("duch porusza się transformem (translate3d), position: fixed", /translate3d/.test(gs.tr) && gs.pos === "fixed", gs);
      await page.mouse.up(); await sleep(300);
    }
    // „Obraz” działa wszędzie (nie ma places), więc ↔ kotwica jest dozwolone; Wstaw w tabeli (tylko tabela) ↔ kotwica ma być odmówione
    await page.selectOption(".qwe-place", "table"); await sleep(120);
    const tb0 = JSON.stringify(await edBy(page));
    await drag(page, 0, 1);
    check("kotwica ↔ bok z poleceniem tylko-tabelowym (Wstaw w tabeli): odmowa (kotwica musi działać wszędzie)", JSON.stringify(await edBy(page)) === tb0, await edBy(page));
    await closeEditor(page);

    // koło nad akapitem używa układu użytkownika, a nad tabelą — domyślnego
    await openWheel(page, sp.x, sp.y);
    const wc = await wheelBy(page);
    const sv = (await saved(page)).places.text; // kolejność boków: NE, E, W, NW = wycinki 1, 2, 6, 7
    check("koło nad akapitem ma układ użytkownika (dokładnie to, co zapisano w edytorze)", wc[1] === sv[0] && wc[2] === sv[1] && wc[6] === sv[2] && wc[7] === sv[3] && sv.includes("numbering"), { wc, sv });
    check("w kole nad akapitem nie ma dubli", uniq(Object.values(wc)), wc);
    await closeWheel(page);
    const sc = await spot(page, "cell");
    await openWheel(page, sc.x, sc.y);
    const wt = await wheelBy(page);
    check("koło nad komórką tabeli zostało domyślne (Wstaw w tabeli, Scal, Ramki, Usuń w tabeli)", wt[1] === "tblInsert" && wt[2] === "tblMerge" && wt[6] === "tblBorders" && wt[7] === "tblDelete", wt);
    await closeWheel(page);
    const sh = await spot(page, "heading");
    await openWheel(page, sh.x, sh.y);
    const wh = await wheelBy(page);
    check("koło nad nagłówkiem zostało domyślne (Nawigacja, Spis treści, Podział strony, Odsyłacz)", wh[1] === "nav" && wh[2] === "toc" && wh[6] === "pageBreak" && wh[7] === "xref", wh);
    await closeWheel(page);

    // wszystkie 11 miejsc: brak dubli po serii zmian; kotwice wspólne
    await openEditorViaGear(page, sp.x, sp.y);
    await page.selectOption(".qwe-place", "heading"); await sleep(120);
    await page.click(slot(2)); // E (Spis treści) ← Znajdź, które stoi w kotwicy: kotwica dostaje Spis treści
    await page.fill(".qwe-search", "znajd");
    const findRow = await page.evaluate(() => [...document.querySelectorAll(".qwe-opt")].map((li) => ({ id: li.dataset.id, tags: li.querySelector(".qwe-tags")?.textContent })).find((r) => r.id === "find"));
    check("polecenie, które już stoi w kole, ma w liście znacznik miejsca („W kole: góra”)", findRow && /góra/.test(findRow.tags || ""), findRow);
    await page.click('.qwe-opt[data-id="find"]');
    await sleep(200);
    by = await edBy(page);
    check("wybór polecenia z kotwicy zamienia je z bokiem: góra = Spis treści, prawo = Znajdź, bez dubli", by[0] === "toc" && by[2] === "find" && uniq(Object.values(by)), by);
    const allUnique = [];
    for (const pid of PLACE_IDS) { await page.selectOption(".qwe-place", pid); await sleep(80); allUnique.push(uniq(Object.values(await edBy(page)))); }
    check("brak dubli we wszystkich 11 miejscach (kotwice i boki liczą się razem)", allUnique.every(Boolean), allUnique);
    await page.selectOption(".qwe-place", "table"); await sleep(120);
    check("kotwice są wspólne dla wszystkich miejsc (tabela też ma Spis treści u góry)", (await edBy(page))[0] === "toc", await edBy(page));

    // przywracanie jednego miejsca
    await page.selectOption(".qwe-place", "heading"); await sleep(120);
    check("przycisk „Przywróć domyślne dla tego miejsca” aktywny po zmianie", (await page.getAttribute(".qwe-reset-place", "aria-disabled")) === "false", "");
    await page.click(".qwe-reset-place"); await sleep(200);
    by = await edBy(page);
    const svr = await saved(page);
    check("przywrócenie miejsca: boki jak domyślne (bez dubli z kotwicą), kotwice zostają jak ustawiono", by[1] === "nav" && by[6] === "pageBreak" && by[7] === "xref" && uniq(Object.values(by)) && svr.anchors?.[0] === "toc", { by, svr });
    await page.click(".qwe-reset-all");
    const sure = await page.evaluate(() => ({ txt: document.querySelector(".qwe-reset-all").textContent, sure: document.querySelector(".qwe-reset-all").hasAttribute("data-sure") }));
    check("„Przywróć wszystko”: pierwsze kliknięcie tylko prosi o potwierdzenie", sure.sure && /Na pewno/.test(sure.txt) && !!(await saved(page)), sure);
    await page.click(".qwe-reset-all"); await sleep(250);
    check("drugie kliknięcie przywraca całość: zapis zniknął, układ domyślny", (await saved(page)) === null && (await edBy(page))[0] === "find", { saved: await saved(page), by: await edBy(page) });
    check("po przywróceniu oba przyciski przywracania nieaktywne", (await page.getAttribute(".qwe-reset-all", "aria-disabled")) === "true" && (await page.getAttribute(".qwe-reset-place", "aria-disabled")) === "true", "");
    await closeEditor(page);
    check("bez błędów (miejsce, przeciąganie, przywracanie)", errors.length === 0, errors);
    await context.close();
  }

  // ── bez myszy: zębatka z klawiatury, strzałki, Enter, lista z wyszukiwarką, Esc, fokus ──
  if (!TOUCH) {
    const { context, page, errors } = await open(browser);
    await openWheel(page);
    await page.keyboard.press("End"); await sleep(100); // End: ostatni punkt pierścienia klawiatury = zębatka
    check("klawiatura: End przenosi fokus na zębatkę (ostatni punkt pierścienia)", await page.evaluate(() => document.activeElement?.classList.contains("qw-foot")), await page.evaluate(() => document.activeElement?.className));
    await page.keyboard.press("Home"); await sleep(60);
    for (let k = 0; k < 8; k++) await page.keyboard.press("Tab");
    check("klawiatura: Tab po ostatnim wycinku dochodzi do zębatki", await page.evaluate(() => document.activeElement?.classList.contains("qw-foot")), await page.evaluate(() => document.activeElement?.className));
    await page.keyboard.press("Enter"); await sleep(450);
    check("Enter na zębatce otwiera edytor", await edOpen(page), "");
    const foc = await page.evaluate(() => ({ inBox: !!document.activeElement?.closest(".qwe-box"), cur: document.activeElement?.getAttribute("aria-current") }));
    check("fokus wchodzi do okna na wybrany wycinek (roving tabindex)", foc.inBox && foc.cur === "true", foc);
    check("wycinki to jeden punkt Tab (roving tabindex)", (await page.evaluate(() => [...document.querySelectorAll(".qwe .qw-item")].filter((b) => b.tabIndex === 0).length)) === 1, "");
    await page.focus(slot(1)); await page.keyboard.press("ArrowRight"); await sleep(80);
    const sel2 = await page.evaluate(() => ({ cur: document.activeElement?.dataset?.i, sub: document.querySelector(".qwe-sub").textContent }));
    check("strzałka w prawo przechodzi do następnego wycinka i odświeża listę", sel2.cur === "2" && /prawo/.test(sel2.sub), sel2);
    await page.keyboard.press("Enter"); await sleep(80);
    check("Enter na wycinku przenosi fokus do wyszukiwarki", await page.evaluate(() => document.activeElement?.classList.contains("qwe-search")), "");
    await page.keyboard.type("statyst"); await sleep(120);
    await page.keyboard.press("ArrowDown"); await page.keyboard.press("ArrowUp");
    const adesc = await page.evaluate(() => { const i = document.querySelector(".qwe-search"); const a = document.getElementById(i.getAttribute("aria-activedescendant") || ""); return { name: a?.querySelector(".qwe-opt-name")?.textContent, sel: a?.getAttribute("aria-selected") }; });
    check("wyszukiwarka: aktywna pozycja listy (aria-activedescendant) to Statystyki", adesc.name === "Statystyki" && adesc.sel === "true", adesc);
    await page.keyboard.press("Enter"); await sleep(200);
    const kb = await edBy(page);
    check("Enter wybiera polecenie dla wycinka: prawo = Statystyki, a Drukuj z prawej zamienił się z lewym górnym (bez dubla)", kb[2] === "stats" && kb[7] === "print" && uniq(Object.values(kb)), kb);
    check("zmianę ogłasza czytnik ekranu (aria-live)", /Statystyki/.test(await page.evaluate(() => document.querySelector(".qwe-live").textContent)), "");
    await page.keyboard.press("Escape"); await sleep(100);
    check("Esc w wyszukiwarce najpierw czyści zapytanie (okno zostaje)", (await edOpen(page)) && (await page.inputValue(".qwe-search")) === "", "");
    await page.focus(".qwe-done"); await page.keyboard.press("Tab");
    check("Tab krąży w obrębie okna (po „Gotowe” wraca do początku)", await page.evaluate(() => !!document.activeElement?.closest(".qwe-box")), await page.evaluate(() => document.activeElement?.className));
    await page.keyboard.press("Escape"); await sleep(300);
    check("Esc zamyka edytor", !(await page.$(".qwe")), "");
    check("zmiana z klawiatury zapisana", (await saved(page))?.places?.reading?.includes("stats"), await saved(page));
    check("bez błędów (klawiatura)", errors.length === 0, errors);
    await context.close();
  }

  // ── nieznane polecenie w zapisie ──
  {
    const bad = JSON.stringify({ v: 1, anchors: ["nie-ma-takiego", "save"], places: { text: ["bullets", "zniklo", "mode", "image"], reading: ["zniklo", "zniklo", "nav", "nav"], zniklemiejsce: ["x"] } });
    const { context, page, errors } = await open(browser, { init: { [KEY]: bad } });
    await openWheel(page);
    const w = await wheelBy(page);
    check("nieznane polecenia w zapisie wracają do domyślnych bez błędu (kotwica Znajdź, dublowane boki naprawione)", w[0] === "find" && w[4] === "save" && uniq(Object.values(w)) && Object.values(w).filter(Boolean).length === 8, w);
    await closeWheel(page);
    await page.evaluate(() => dwbQuickWheel.openEditor("text")); await sleep(300);
    const e1 = await edBy(page);
    check("edytor otwiera się z uszkodzonym zapisem; „Akapit” ma Punktory, Czytanie/Edycja i Obraz tam, gdzie zapis był poprawny", (await edOpen(page)) && e1[1] === "bullets" && e1[6] === "mode" && e1[7] === "image" && uniq(Object.values(e1)), e1);
    await page.click(".qwe-done"); await sleep(250);
    for (const junk of ["{bez json", "null", '{"v":99,"anchors":["save","find"]}', "[1,2]"]) {
      await page.evaluate(([k, v]) => localStorage.setItem(k, v), [KEY, junk]);
      await openWheel(page);
      const wj = await wheelBy(page);
      check(`śmieci w zapisie (${junk.slice(0, 14)}) = układ domyślny`, wj[0] === "find" && wj[4] === "save", wj);
      await closeWheel(page);
    }
    check("bez błędów (zepsuty zapis)", errors.length === 0, errors);
    await context.close();
  }
  {
    // zapis z poleceniem chwilowo nieznanym: zmiana INNEGO wycinka nie podmienia go na stałe; błąd zapisu daje uczciwy komunikat
    const init = { [KEY]: JSON.stringify({ v: 1, places: { reading: ["nav", "nowe-polecenie", "mode", "stats"] } }) };
    const { context, page, errors } = await open(browser, { init });
    await page.evaluate(() => dwbQuickWheel.openEditor("reading")); await sleep(300);
    await page.click(slot(7));
    await page.fill(".qwe-search", "kopi");
    await page.click('.qwe-opt[data-id="copy"]');
    await sleep(200);
    const sv = await saved(page);
    check("zmiana innego wycinka zachowuje w zapisie nieznane polecenie (nowe-polecenie)", !!sv && sv.places?.reading?.[1] === "nowe-polecenie" && sv.places.reading[3] === "copy", sv);
    await page.evaluate(() => { Storage.prototype.setItem = function () { throw new DOMException("full", "QuotaExceededError"); }; });
    await page.click(slot(7));
    await page.fill(".qwe-search", "link");
    await page.click('.qwe-opt[data-id="link"]');
    await sleep(200);
    const msg = await page.evaluate(() => document.querySelector(".qwe-live")?.textContent);
    const by = await edBy(page);
    check("pełny localStorage: komunikat o błędzie zapisu zamiast „umieszczono”, wycinek bez zmian", /Nie udało się zapisać/.test(msg || "") && by[7] === "copy", { msg, by });
    check("bez błędów (zapis)", errors.length === 0, errors);
    await context.close();
  }

  // ── polecenia niszczące: oznaczone w liście i w podglądzie, w szybkim ruchu nadal tylko koło ──
  {
    const init = { [EXPERT_KEY]: "1", [KEY]: JSON.stringify({ v: 1, places: { reading: ["nav", "acceptAll", "mode", "stats"] } }) };
    const { context, page, errors } = await open(browser, { init });
    await page.evaluate(() => dwbQuickWheel.openEditor("reading")); await sleep(300);
    await page.click(slot(2));
    const dng = await page.evaluate(() => {
      const tag = (id) => document.querySelector(`.qwe-opt[data-id="${id}"] .is-danger`)?.textContent || "";
      return { accept: tag("acceptAll"), reject: tag("rejectAll"), remove: tag("removeComments"), tbl: tag("tblDelete"), paste: tag("rb-act-paste"), cut: tag("rb-act-cut"), plain: tag("rb-act-hrule"), current: document.querySelector('.qwe-opt[data-id="acceptAll"]')?.hasAttribute("data-current"), mark: document.querySelector('.qwe .qw-item[data-i="2"]')?.hasAttribute("data-danger") };
    });
    check("niszczące opisane w kodzie (Akceptuj/Odrzuć wszystkie, Usuń komentarze) mają „Usuwa dane”; Wklej i Wytnij (wykryte, nadpisują treść) „Zmienia dane”; zwykłe (Linia pozioma) bez znacznika", ["accept", "reject", "remove"].every((k) => /Usuwa dane/.test(dng[k])) && ["paste", "cut"].every((k) => /Zmienia dane/.test(dng[k])) && dng.plain === "" && dng.current && dng.mark, dng);
    await page.click(".qwe-done"); await sleep(250);
    if (!TOUCH) {
      await picks(page);
      await page.mouse.move(640, 400); await page.mouse.down({ button: "middle" });
      await page.mouse.move(760, 400, { steps: 3 }); await page.mouse.up({ button: "middle" }); // szybki ruch w prawo = Akceptuj wszystkie
      await sleep(450);
      const p = await page.evaluate(() => window.__picks);
      check("szybki ruch w stronę polecenia niszczącego go NIE uruchamia — pokazuje koło", p.length === 0 && (await wheelState(page)) === "open", { p, st: await wheelState(page) });
      await closeWheel(page);
    }
    check("bez błędów (polecenie niszczące)", errors.length === 0, errors);
    await context.close();
  }

  // ── polecenia wykryte automatycznie z wstążki ──
  {
    const addBtn = (page) => page.evaluate(() => {
      const b = document.createElement("button");
      b.type = "button"; b.className = "rb-btn"; b.dataset.rbAct = "qwTest"; b.setAttribute("aria-label", "Testowy przycisk");
      b.innerHTML = '<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M4 12h16M12 4v16"/></svg><span>Testowy przycisk</span>';
      document.getElementById("rbPanel-home").appendChild(b);
      return true;
    });
    const tapEl = async (page, sel) => { const r = await rectOf(page, sel); if (TOUCH) await page.touchscreen.tap(r.x, r.y); else await page.mouse.click(r.x, r.y); };
    const strip = (page) => page.evaluate(() => document.getElementById("showSectionChips").checked);
    const { context, page, errors } = await open(browser, { init: { [EXPERT_KEY]: "1" } });
    await addBtn(page);
    await page.evaluate(() => dwbQuickWheel.openEditor("reading")); await sleep(350);
    const found = await page.evaluate(() => {
      const li = document.querySelector('.qwe-opt[data-id="rb-act-qwTest"]');
      return { name: li?.querySelector(".qwe-opt-name")?.textContent, tag: li?.querySelector(".is-auto")?.textContent, ids: [...document.querySelectorAll(".qwe-opt")].map((x) => x.dataset.id) };
    });
    check("sztuczny przycisk wstążki sam pojawia się w liście edytora (z podpisem), bez zmian w kole", found.name === "Testowy przycisk", found);
    check("wykryte polecenie ma znacznik „Bez szybkiego ruchu”", /Bez szybkiego ruchu/.test(found.tag || ""), found.tag);
    check("lista zawiera polecenia wstążki bez dubli (Wklej, Pasek sekcji, Wiersz powyżej z karty Klasycznej) i nadpisania z kodu (Nawigacja) tylko raz", ["rb-act-paste", "rb-act-sectionStrip", "rb-act-tbl:rowAbove", "nav"].every((id) => found.ids.includes(id)) && !found.ids.includes("rb-act-panel:panel-structure") && !found.ids.includes("rb-act-edit") && !found.ids.includes("rb-act-file") && new Set(found.ids).size === found.ids.length, found.ids);
    await page.click(slot(2));
    await page.fill(".qwe-search", "testowy");
    await page.click('.qwe-opt[data-id="rb-act-qwTest"]');
    await sleep(150);
    await page.click(slot(1));
    await page.fill(".qwe-search", "pasek sekcji");
    await page.click('.qwe-opt[data-id="rb-act-sectionStrip"]');
    await sleep(150);
    const by = await edBy(page);
    check("polecenia wykryte da się postawić w wycinkach (Czytanie: NE Pasek sekcji, E Testowy przycisk)", by[1] === "rb-act-sectionStrip" && by[2] === "rb-act-qwTest", by);
    await page.click(".qwe-done"); await sleep(300);
    const sv = await saved(page);
    check("zapis układu zawiera wykryte polecenia", !!sv && sv.places?.reading?.includes("rb-act-sectionStrip"), sv);
    await openWheel(page);
    const wb = await wheelBy(page);
    check("wykryte polecenie stoi w kole po wybraniu w edytorze", wb[1] === "rb-act-sectionStrip", wb);
    const before = await strip(page);
    await tapEl(page, '.qw .qw-item[data-id="rb-act-sectionStrip"]'); await sleep(450);
    check("wybrane z koła uruchamia polecenie wstążki (Pasek sekcji przełączony)", (await strip(page)) === !before, { before, after: await strip(page) });
    if (!TOUCH) {
      await picks(page);
      await page.mouse.move(640, 400); await page.mouse.down({ button: "middle" });
      await page.mouse.move(730, 310, { steps: 3 }); await page.mouse.up({ button: "middle" }); // NE = Pasek sekcji
      await sleep(450);
      const p = await page.evaluate(() => window.__picks);
      check("szybki ruch w stronę wykrytego polecenia go NIE uruchamia — pokazuje koło", p.length === 0 && (await wheelState(page)) === "open" && (await strip(page)) === !before, { p, st: await wheelState(page) });
      await closeWheel(page);
    }
    // wyłączony przycisk wstążki = wyszarzone; polecenie zniknęło z wstążki = wycinek wraca do domyślnego bez błędu
    await page.evaluate(() => { document.querySelector('[data-rb-act="qwTest"]').disabled = true; });
    await openWheel(page);
    check("wyłączony przycisk wstążki = wyszarzone polecenie w kole", await page.evaluate(() => document.querySelector('.qw .qw-item[data-id="rb-act-qwTest"]')?.getAttribute("aria-disabled") === "true"), "");
    await closeWheel(page);
    await page.evaluate(() => document.querySelector('[data-rb-act="qwTest"]').remove());
    await openWheel(page);
    const wb2 = await wheelBy(page);
    check("po zniknięciu przycisku z wstążki wycinek wraca do domyślnego (Drukuj), bez błędu", wb2[2] === "print", wb2);
    await closeWheel(page);
    check("bez błędów (polecenia wykryte)", errors.length === 0, errors);
    await context.close();
  }

  // ── użycie przycisku wstążki: zwykłe polecenie z kodu trafia do „ostatnich”; niszczące i wykryte automatycznie nie ──
  if (!MOBILE) {
    const { context, page, errors } = await open(browser, {});
    await page.evaluate(() => {
      // prawdziwe przyciski: Wklej, Wytnij, Pasek sekcji (wykryte), Kopiuj (opisany w kodzie, bezpieczny)
      for (const a of ["paste", "cut", "sectionStrip", "copy"]) document.querySelector(`#ribbon [data-rb-act="${a}"]`).click();
      // sztuczne przyciski o akcjach niszczących z kodu (stopPropagation: wstążka nie wykona prawdziwego polecenia)
      const panel = document.getElementById("rbPanel-home");
      for (const a of ["tblp:delete", "acceptAll", "rejectAll", "removeComments", "bullets"]) {
        const b = document.createElement("button"); b.type = "button"; b.dataset.rbAct = a; b.addEventListener("click", (e) => e.stopPropagation()); panel.appendChild(b); b.click(); b.remove();
      }
    });
    await sleep(200);
    const h = await hist(page);
    check("kliknięcie na wstążce: Kopiuj i Punktory (z kodu, bezpieczne) trafiają do „ostatnich”", h.includes("copy") && h.includes("bullets"), h);
    check("kliknięcie na wstążce: Wklej, Wytnij, Usuń w tabeli, Akceptuj/Odrzuć wszystkie i Usuń komentarze NIE trafiają do „ostatnich”", !["rb-act-paste", "rb-act-cut", "tblDelete", "acceptAll", "rejectAll", "removeComments"].some((id) => h.includes(id)), h);
    check("kliknięcie wykrytego przycisku wstążki (Pasek sekcji) też nie trafia do „ostatnich” (moduł ich nie wpuszcza)", !h.includes("rb-act-sectionStrip"), h);
    await openWheel(page);
    const w = await wheelBy(page);
    check("w kole „ostatnie” pokazują Kopiuj i Punktory, nigdy Wklej, Wytnij, Pasek sekcji ani niszczących", [w[3], w[5]].sort().join() === "bullets,copy" && !Object.values(w).some((id) => /^rb-act-|^(acceptAll|rejectAll|removeComments|tblDelete)$/.test(id)), w);
    await closeWheel(page);
    const dangerFlags = await page.evaluate(() => ["paste", "cut", "acceptAll", "rejectAll", "removeComments", "tblp:delete"].map((a) => [a, dwbWheelCommands.isDangerAct(a, "x")]));
    check("reguła danger obejmuje Wklej, Wytnij, Akceptuj/Odrzuć wszystkie, Usuń komentarze, Usuń w tabeli", dangerFlags.every(([, d]) => d), dangerFlags);
    check("słowa „Usuń…/Wyczyść…” w podpisie nowego przycisku też dają danger", await page.evaluate(() => dwbWheelCommands.isDangerAct("x", "Wyczyść formatowanie") && dwbWheelCommands.isDangerAct("x", "Delete row") && !dwbWheelCommands.isDangerAct("x", "Wstaw tabelę")), "");
    check("bez błędów (ostatnie z wstążki)", errors.length === 0, errors);
    await context.close();
  }
  {
    // fokus po zamknięciu edytora wraca tam, skąd otwarto koło (nie na schowaną zębatkę)
    const { context, page, errors } = await open(browser, {});
    await page.evaluate(() => { const b = document.createElement("button"); b.id = "qwFocusBack"; b.textContent = "x"; b.style.cssText = "position:fixed;left:4px;bottom:4px;z-index:1"; document.body.appendChild(b); b.focus(); });
    await openWheel(page);
    const gear = await rectOf(page, ".qw-foot");
    check("zębatka na wskaźniku dokładnym ma co najmniej 36 px (na dotyku 44)", !!gear && (TOUCH ? gear.w >= 44 : gear.w >= 36 && gear.h >= 36), gear);
    if (TOUCH) await page.touchscreen.tap(gear.x, gear.y); else await page.mouse.click(gear.x, gear.y);
    await sleep(450);
    check("edytor otwarty zębatką", await edOpen(page), "");
    await closeEditor(page);
    const fb = await page.evaluate(() => document.activeElement?.id || document.activeElement?.className || document.activeElement?.tagName);
    check("po zamknięciu edytora fokus wraca na element, który go miał przed otwarciem koła", fb === "qwFocusBack", fb);
    check("bez błędów (fokus)", errors.length === 0, errors);
    await context.close();
  }

  // ── dotyk na tablecie: stuknięcie wycinka i polecenia (bez klawiatury ekranowej), cele ≥ 44 px ──
  if (TOUCH) {
    const { context, page, errors } = await open(browser);
    await openEditorViaGear(page, 512, 330);
    check("tablet: zębatka (stuknięcie) otwiera edytor", await edOpen(page), "");
    const sizes = await page.evaluate(() => {
      const min = (sel) => Math.min(...[...document.querySelectorAll(sel)].map((e) => { const r = e.getBoundingClientRect(); return Math.round(Math.min(r.width, r.height)); }));
      return { select: min(".qwe-place"), search: min(".qwe-search"), buttons: min(".qwe-btn"), close: min(".qwe-x"), opts: min(".qwe-opt"), slots: min(".qwe .qw-item") };
    });
    check("tablet: wszystkie cele dotyku w edytorze ≥ 44 px", Object.values(sizes).every((v) => v >= 44), sizes);
    await page.touchscreen.tap((await rectOf(page, slot(2))).x, (await rectOf(page, slot(2))).y); await sleep(150);
    check("tablet: stuknięcie wycinka wybiera go i NIE wysuwa klawiatury ekranowej (fokus nie wchodzi do wyszukiwarki)", (await page.evaluate(() => document.querySelector(".qwe-sub").textContent)).includes("prawo") && !(await page.evaluate(() => document.activeElement?.classList.contains("qwe-search"))), "");
    await page.fill(".qwe-search", "statyst"); await sleep(150); // lista przewijana: szukamy, żeby polecenie było widać pod palcem
    await page.touchscreen.tap((await rectOf(page, '.qwe-opt[data-id="stats"]')).x, (await rectOf(page, '.qwe-opt[data-id="stats"]')).y); await sleep(250);
    const tb = await edBy(page);
    check("tablet: stuknięcie polecenia ustawia je w wycinku (prawo = Statystyki, zamiana z lewym górnym skosem)", tb[2] === "stats" && tb[7] === "print" && uniq(Object.values(tb)), tb);
    await drag(page, 1, 6);
    const tb2 = await edBy(page);
    check("tablet: przeciągnięcie palcem zamienia wycinki (Nawigacja ↔ Czytanie/Edycja)", tb2[1] === "mode" && tb2[6] === "nav", tb2);
    check("tablet: wycinki mają touch-action: none (palec przeciąga, a nie przewija okno)", (await page.evaluate(() => getComputedStyle(document.querySelector('.qwe .qw-item[data-i="1"]')).touchAction)) === "none", "");
    await noToasts(page);
    await page.touchscreen.tap((await rectOf(page, ".qwe-done")).x, (await rectOf(page, ".qwe-done")).y); await sleep(300);
    check("tablet: Gotowe zamyka edytor", !(await page.$(".qwe")), "");
    check("bez błędów (tablet)", errors.length === 0, errors);
    await context.close();
  }

  // ── ogranicz ruch, język EN, długie podpisy ──
  {
    const { context, page, errors } = await open(browser, { reduced: true });
    await openEditorViaGear(page, 640, 400);
    const css = await page.evaluate(() => ({ box: getComputedStyle(document.querySelector(".qwe-box")).transitionDuration, ov: getComputedStyle(document.querySelector(".qwe")).transitionDuration }));
    check("ogranicz ruch: okno edytora bez przejść", /^0s(, 0s)*$/.test(css.box) && /^0s(, 0s)*$/.test(css.ov), css);
    if (!TOUCH) {
      await drag(page, 1, 3, { stop: true });
      await page.mouse.up(); await sleep(60);
      check("ogranicz ruch: duch znika od razu po odmowie", (await page.evaluate(() => document.querySelectorAll(".qwe-ghost").length)) === 0, "");
    }
    await page.keyboard.press("Escape"); await sleep(80);
    check("ogranicz ruch: zamknięcie natychmiast", !(await page.$(".qwe")), "");
    check("bez błędów (ogranicz ruch)", errors.length === 0, errors);
    await context.close();
  }
  for (const lang of ["pl", "en"]) {
    const { context, page, errors } = await open(browser, { lang });
    await page.evaluate(() => dwbQuickWheel.openEditor("table"));
    await sleep(350);
    const walk = [];
    for (const pid of PLACE_IDS) {
      await page.selectOption(".qwe-place", pid); await sleep(80);
      for (let i = 0; i < 8; i++) {
        await page.focus(slot(i)); await page.keyboard.press("Home"); await page.focus(slot(i)); await sleep(30);
        const bad = await page.evaluate(() => {
          const out = [];
          const fit = (e, what) => { if (e.scrollWidth > e.clientWidth + 1) out.push(`${what}: „${e.textContent.trim().slice(0, 40)}” ${e.scrollWidth}>${e.clientWidth}`); };
          document.querySelectorAll(".qwe-opt, .qwe-opt-name, .qwe-opt-desc, .qwe-tag, .qwe-sub, .qwe-note, .qwe-btn, .qwe-title, .qwe-lock").forEach((e) => fit(e, e.className));
          const box = document.querySelector(".qwe-box").getBoundingClientRect();
          if (box.right > innerWidth + 1 || box.bottom > innerHeight + 1) out.push("okno wystaje poza ekran");
          const body = document.querySelector(".qwe-body"); if (body.scrollWidth > body.clientWidth + 1) out.push("przewijanie w poziomie");
          return out;
        });
        for (const b of bad) if (!walk.includes(b)) walk.push(b);
      }
    }
    const texts = await page.evaluate(() => ({ title: document.querySelector(".qwe-title").textContent, done: document.querySelector(".qwe-done").textContent, places: [...document.querySelectorAll(".qwe-place option")].map((o) => o.textContent) }));
    check(`${lang.toUpperCase()}: teksty edytora i nazwy 11 miejsc w języku aplikacji`, (lang === "pl" ? /Dostosuj koło/.test(texts.title) && texts.done === "Gotowe" && texts.places.includes("Akapit (Edycja)") : /Customize the command wheel/.test(texts.title) && texts.done === "Done" && texts.places.includes("Paragraph (Edit)")) && texts.places.length === 11, texts);
    check(`${lang.toUpperCase()}: żaden podpis, opis ani przycisk nie wystaje poza swoje pole (we wszystkich miejscach)`, walk.length === 0, walk.slice(0, 6));
    check(`${lang.toUpperCase()}: brak surowych kluczy tłumaczeń w oknie`, !(await page.evaluate(() => /\bqwe[A-Z]\w+/.test(document.querySelector(".qwe").textContent))), "");
    if (process.env.SHOT_DIR && !TOUCH) { await page.selectOption(".qwe-place", "table"); await sleep(150); await page.screenshot({ path: `${process.env.SHOT_DIR}/editor-${lang}.png` }); }
    check(`${lang.toUpperCase()}: bez błędów`, errors.length === 0, errors);
    await context.close();
  }

  await browser.close();
  return finish(results);
}

function finish(results) {
  let bad = 0;
  for (const r of results) { if (!r.ok) bad++; console.log(`${r.ok ? "✓" : "✗"} ${r.name}${r.ok ? "" : "  → " + r.detail}`); }
  console.log(`\nquick-wheel-editor (${ENGINE}${MOBILE ? ", telefon" : TOUCH ? ", tablet" : ""}): ${results.length - bad}/${results.length}`);
  if (bad) process.exit(1);
}

run().catch((e) => { console.error(e); results.push({ name: "test przerwany wyjątkiem", ok: false, detail: String(e && e.message).slice(0, 200) }); finish(results); process.exit(1); });
