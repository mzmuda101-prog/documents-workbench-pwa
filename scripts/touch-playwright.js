// touch-playwright.js — strażnik lekcji z iPhone'a (paczka C). Kontekst dotykowy (pointer: coarse).
//
//   node scripts/touch-playwright.js                (Chromium, telefon z dotykiem)
//   ENGINE=webkit node scripts/touch-playwright.js  (WebKit, telefon z dotykiem)
//
// Każdy punkt to błąd odtworzony na symulatorze iPhone'a albo lekcja z Sheet Workbench:
//   - pola < 16 px → iOS przybliża CAŁĄ stronę przy fokusie (i zostaje przybliżona),
//   - backdrop-filter na dotyku → drogie rozmycia (w Sheet: lag przewijania),
//   - content-visibility w wysuwanym panelu → białe sekcje na iOS,
//   - position:sticky w przewijanym panelu → tap trafia ~35 pt obok po przewinięciu,
//   - toasty u dołu telefonu → zasłonięte (pasek stanu, Safari, „Schowaj panel”),
//   - „przeciągnij plik w dowolne miejsce okna” → bez sensu na dotyku.
// Czego Playwright NIE sprawdzi (tylko symulator/telefon): zachowanie przy prawdziwej
// klawiaturze ekranowej (kb-open w touch.js) — opis w pamięci projektu.

const pw = require("playwright");
const { APP_URL } = require("./docx-test-helpers");

const ENGINE = process.env.ENGINE === "webkit" ? "webkit" : "chromium";
const results = [];
const check = (name, ok, detail) => results.push({ name, ok: !!ok, detail });

async function run() {
  const browser = await pw[ENGINE].launch({ headless: true });
  const context = await browser.newContext({
    serviceWorkers: "block",
    viewport: { width: 390, height: 844 },
    hasTouch: true,
    ...(ENGINE === "chromium" ? { isMobile: true } : {}),
  });
  await context.addInitScript(() => sessionStorage.setItem("introPlayed", "true"));
  const page = await context.newPage();
  const errors = [];
  page.on("pageerror", (e) => errors.push(e.message));

  await page.goto(APP_URL, { waitUntil: "load" });
  await page.evaluate(() => document.getElementById("heroSplash")?.remove());
  const coarse = await page.evaluate(() => matchMedia("(pointer: coarse)").matches);
  check("kontekst testu to dotyk (pointer: coarse)", coarse);

  check("pusty start: bez podpowiedzi o przeciąganiu pliku", await page.evaluate(() => getComputedStyle(document.getElementById("emptyDropHint")).display === "none"));

  await page.goto(`${APP_URL}?sample=headings-sample`, { waitUntil: "load" });
  await page.waitForSelector(".docx-preview-host p", { timeout: 20000 });
  await page.waitForTimeout(400);

  const small = await page.evaluate(() => [...document.querySelectorAll("input:not([type=checkbox]):not([type=range]):not([type=file]):not([hidden]), select, textarea")]
    .filter((el) => parseFloat(getComputedStyle(el).fontSize) < 16)
    .map((el) => `${el.id || el.tagName} ${getComputedStyle(el).fontSize}`));
  check("pola ≥ 16 px (iOS nie przybliża strony przy fokusie)", small.length === 0, small.slice(0, 5).join(", "));

  const blurred = await page.evaluate(() => [...document.querySelectorAll("body *")]
    .filter((el) => { const cs = getComputedStyle(el); const v = cs.backdropFilter || cs.webkitBackdropFilter; return v && v !== "none"; })
    .map((el) => el.className || el.tagName).slice(0, 5));
  check("brak backdrop-filter na dotyku", blurred.length === 0, blurred.join(", "));

  const sidebar = await page.evaluate(() => {
    const bad = [];
    document.querySelectorAll(".sidebar, .sidebar *").forEach((el) => {
      const cs = getComputedStyle(el);
      if (cs.contentVisibility && cs.contentVisibility !== "visible") bad.push(`cv:${el.id || el.className}`);
      if (cs.position === "sticky") bad.push(`sticky:${el.id || el.className}`);
    });
    return bad;
  });
  check("panel: bez content-visibility i sticky (iOS: białe sekcje / tap obok)", sidebar.length === 0, sidebar.slice(0, 5).join(", "));

  // bez rozmycia półprzezroczyste tła to „dziury” — pod panelem prześwitywał dokument
  await page.evaluate(() => setSidebarOpen(true));
  await page.waitForTimeout(350);
  const see = await page.evaluate(() => {
    const alpha = (el) => { const m = getComputedStyle(el).backgroundColor.match(/[\d.]+(?=\s*\)$)/); const c = getComputedStyle(el).backgroundColor; return /rgba|\/ /.test(c) && m ? parseFloat(m[0]) : 1; };
    return { sidebar: alpha(document.querySelector(".sidebar")), panel: alpha(document.querySelector("#panel-structure")) };
  });
  const lastPanel = await page.evaluate(() => {
    const scroll = document.querySelector(".sidebar-scroll");
    scroll.scrollTop = scroll.scrollHeight;
    const last = [...document.querySelectorAll(".sidebar details.panel")].pop().getBoundingClientRect();
    const btn = document.getElementById("panelHandle").getBoundingClientRect();
    return { lastBottom: Math.round(last.bottom), btnTop: Math.round(btn.top) };
  });
  await page.evaluate(() => setSidebarOpen(false));
  check("panel na telefonie: pełne tło (panel i karty)", see.sidebar === 1 && see.panel === 1, JSON.stringify(see));
  check("„Schowaj panel” nie zasłania ostatniej sekcji", lastPanel.lastBottom <= lastPanel.btnTop, JSON.stringify(lastPanel));

  const targets = await page.evaluate(() => [...document.querySelectorAll(".doc-toolbar .tb-btn, .mode-btn, #appMenuBtn, #heroSaveBtn")]
    .filter((el) => el.offsetParent)
    .map((el) => ({ id: el.id || el.className, h: Math.round(el.getBoundingClientRect().height) }))
    .filter((x) => x.h < 34));
  check("cele dotykowe paska ≥ 34 px wysokości", targets.length === 0, JSON.stringify(targets.slice(0, 4)));

  await page.evaluate(() => toast("test", "info"));
  const toastPos = await page.evaluate(() => {
    const r = document.querySelector(".toast").getBoundingClientRect();
    return { top: Math.round(r.top), bottom: Math.round(window.innerHeight - r.bottom) };
  });
  check("toast na telefonie u góry ekranu", toastPos.top < 80, JSON.stringify(toastPos));

  // Enter w szukaniu chowa klawiaturę (blur) — na dotyku wynik ma być widać
  await page.fill("#searchQuery", "Najemca");
  await page.focus("#searchQuery");
  await page.press("#searchQuery", "Enter");
  await page.waitForFunction(() => /\d+ \/ \d+/.test(document.getElementById("searchPos").textContent), null, { timeout: 8000 }).catch(() => {});
  await page.waitForTimeout(150);
  const afterEnter = await page.evaluate(() => ({ pos: document.getElementById("searchPos").textContent, focused: document.activeElement?.id }));
  check("Enter w szukaniu: wynik + klawiatura schowana (pole bez fokusu)", /1 \/ 21/.test(afterEnter.pos) && afterEnter.focused !== "searchQuery", JSON.stringify(afterEnter));

  // Bez klawiatury zewnętrznej nie ma Esc: pływające „Odznacz” / „Gotowe” w rogu dokumentu
  // i stuknięcie w szare tło. Najpierw Czytanie: podświetlenie akapitu z Korekty (widok mobilny).
  const editing = () => page.evaluate(() => {
    const a = document.activeElement;
    const sel = getSelection();
    const btn = document.getElementById("docDismissBtn");
    return {
      focus: !!a?.closest?.(".docx-edit-root, .docx-editable-p"),
      sel: !!sel.rangeCount && document.getElementById("docCanvas").contains(sel.anchorNode),
      hl: document.querySelectorAll("#docCanvas .search-hit, #docCanvas .semantic-hit").length,
      // telefon (phone-bar.js): „Gotowe” przy pisaniu to ⌄ w rzędzie poleceń; „Odznacz” dalej pływa
      btn: (() => { const kb = document.querySelector(".ph-hidekb"); if (kb && kb.offsetParent && !kb.hidden) return "Gotowe"; return btn.hidden || getComputedStyle(btn).display === "none" ? null : btn.textContent.trim(); })(),
    };
  });
  await page.evaluate(() => { document.getElementById("searchQuery").value = ""; window.dwbKeyboard.clearHighlights(); });
  await page.waitForTimeout(150);
  const quiet = await editing();
  check("Czytanie bez podświetleń: przycisk schowany", !quiet.btn && !quiet.hl, JSON.stringify(quiet));
  await page.evaluate(async () => { await ensureLazyFeature("grammar"); scrollToGrammarParagraph(3); });
  await page.waitForTimeout(500);
  const marked = await editing();
  check("podświetlenie z Korekty w Czytaniu → „Odznacz”", marked.hl > 0 && marked.btn === "Odznacz", JSON.stringify(marked));
  const btnBox = await page.evaluate(() => {
    const b = document.getElementById("docDismissBtn").getBoundingClientRect();
    const v = document.getElementById("docViewport").getBoundingClientRect();
    return { inside: b.bottom <= v.bottom && b.right <= v.right && b.top >= v.top, h: Math.round(b.height) };
  });
  check("„Odznacz” w rogu obszaru dokumentu, cel ≥ 40 px", btnBox.inside && btnBox.h >= 40, JSON.stringify(btnBox));
  await page.tap("#docDismissBtn");
  await page.waitForTimeout(250);
  const cleared = await editing();
  check("„Odznacz” gasi podświetlenie i samo znika", !cleared.hl && !cleared.btn, JSON.stringify(cleared));

  await page.evaluate(() => appFrame.setReadOnly(false));
  await page.waitForTimeout(300);
  const tapParagraph = async () => {
    const r = await page.evaluate(() => {
      const p = [...document.querySelectorAll(".docx-editable-p")].find((el) => el.textContent.trim().length > 20 && el.getBoundingClientRect().top > 200);
      p.scrollIntoView({ block: "center" });
      const b = p.getBoundingClientRect();
      return { x: b.left + 30, y: b.top + 6 };
    });
    await page.touchscreen.tap(r.x, r.y);
    await page.waitForTimeout(250);
  };
  const idle = await editing();
  check("Edycja bez pisania: przycisk schowany", !idle.btn, JSON.stringify(idle));
  await tapParagraph();
  const typing = await editing();
  check("stuknięcie w akapit = pisanie → „Gotowe”", typing.focus && typing.btn === "Gotowe", JSON.stringify(typing));
  await page.tap((await page.evaluate(() => document.body.classList.contains("ph-bar-on"))) ? ".ph-hidekb" : "#docDismissBtn");
  await page.waitForTimeout(250);
  const afterDone = await editing();
  check("„Gotowe” zdejmuje fokus i kursor z dokumentu", !afterDone.focus && !afterDone.sel && !afterDone.btn, JSON.stringify(afterDone));

  // szare tło: pas przerwy między stronami (widok stronami) albo pole pod ostatnią kartką
  // (widok mobilny przepływa bez przerw)
  const grey = async () => {
    await page.evaluate(() => {
      const band = [...document.querySelectorAll(".dwb-page-gap-band")].find((b) => b.getBoundingClientRect().height > 0);
      if (band) band.scrollIntoView({ block: "center" });
      else { const vp = document.getElementById("docViewport"); vp.scrollTop = vp.scrollHeight; }
    });
    await page.waitForTimeout(300); // przewinięcie i przeliczenie układu, zanim padną współrzędne
    return page.evaluate(() => {
      const vp = document.getElementById("docViewport");
      const band = [...document.querySelectorAll(".dwb-page-gap-band")].find((b) => b.getBoundingClientRect().height > 0);
      let x, y;
      if (band) {
        const r = band.getBoundingClientRect();
        x = r.left + 12; y = r.top + r.height / 2;
      } else {
        const last = [...document.querySelectorAll(".docx-edit-root > section.docx")].pop().getBoundingClientRect();
        x = last.left + last.width / 2; y = Math.min(last.bottom + 14, vp.getBoundingClientRect().bottom - 4);
      }
      const hit = document.elementFromPoint(x, y);
      return { x, y, kind: band ? "pas przerwy" : "pod kartką", hit: hit ? `${hit.tagName}.${hit.className}` : null };
    });
  };
  const exitByGrey = async (label) => {
    await tapParagraph();
    const before = await editing();
    const g = await grey();
    await page.touchscreen.tap(g.x, g.y);
    await page.waitForTimeout(250);
    const after = await editing();
    check(`${label}: stuknięcie w szare tło (${g.kind}) wychodzi z pisania`, before.focus && !after.focus && !after.sel, JSON.stringify({ before, after, hit: g.hit }));
  };
  await exitByGrey("telefon");
  // margines kartki to dalej kartka: stuknięcie stawia kursor, nie wychodzi
  await tapParagraph();
  const margin = await page.evaluate(() => {
    const sec = document.querySelector(".docx-edit-root > section.docx");
    const p = [...sec.querySelectorAll(".docx-editable-p")].find((el) => el.textContent.trim().length > 20 && el.getBoundingClientRect().top > 200);
    const s = sec.getBoundingClientRect(), r = p.getBoundingClientRect();
    return { x: s.left + Math.max(2, (r.left - s.left) / 2), y: r.top + 6 };
  });
  await page.touchscreen.tap(margin.x, margin.y);
  await page.waitForTimeout(250);
  const afterMargin = await editing();
  check("stuknięcie w margines kartki nie wychodzi z pisania", afterMargin.focus, JSON.stringify(afterMargin));
  // tablet w poziomie (jak iPad z ekranu): strony z pasami przerw między nimi
  await page.setViewportSize({ width: 1180, height: 820 });
  await page.evaluate(() => dwbView?.set?.(false));
  await page.waitForTimeout(700);
  await exitByGrey("tablet");
  await page.evaluate(() => appFrame.setReadOnly(true));
  await page.setViewportSize({ width: 390, height: 844 });
  await page.waitForTimeout(400);

  const overflow = await page.evaluate(() => document.documentElement.scrollWidth > window.innerWidth + 1);
  check("nic nie wychodzi poza ekran w bok", !overflow);

  // Dotyk (iOS): fokus na #docViewport bez klawiatury nie może rysować niebieskiej ramki wokół ekranu
  const vpOutlineTouch = await page.evaluate(() => {
    const vp = document.getElementById("docViewport");
    document.dispatchEvent(new KeyboardEvent("keydown", { key: "Tab", bubbles: true }));
    vp.focus({ preventScroll: true });
    const kbdCls = document.documentElement.classList.contains("kbd-focus");
    const kbdCs = getComputedStyle(vp);
    const kbdHasOutline = kbdCs.outlineStyle !== "none" && parseFloat(kbdCs.outlineWidth) > 0;
    document.dispatchEvent(new Event("pointerdown", { bubbles: true }));
    const touchCls = document.documentElement.classList.contains("kbd-focus");
    const touchCs = getComputedStyle(vp);
    const touchHasOutline = touchCs.outlineStyle !== "none" && parseFloat(touchCs.outlineWidth) > 0;
    vp.blur();
    return { kbdCls, kbdHasOutline, touchCls, touchHasOutline };
  });
  check("dotyk: fokus na #docViewport bez klawiatury bez niebieskiej ramki (klawiatura włącza .kbd-focus)",
    vpOutlineTouch.kbdCls && !vpOutlineTouch.touchCls && !vpOutlineTouch.touchHasOutline, JSON.stringify(vpOutlineTouch));

  // Telefon w poziomie (844x390) + klawiatura ekranowa (kb-open):
  // górny wiersz wstążki (.rb-r1) znika, zostaje 1 cienki pasek formatowania (.rb-r2 <= 38 px),
  // a pole dokumentu mieści się w całości nad klawiaturą zamiast zamykać się w ~50 px.
  await page.setViewportSize({ width: 844, height: 390 });
  await page.evaluate(() => appFrame.setReadOnly(false));
  await page.waitForTimeout(350);
  const landKb = await page.evaluate(() => {
    const r1 = document.querySelector(".rb-r1");
    const r2 = document.querySelector(".rb-r2");
    const vp = document.getElementById("docViewport");
    const dismiss = document.getElementById("docDismissBtn");
    const rbOn = document.body.classList.contains("rb-on");
    const r1Before = r1 ? getComputedStyle(r1).display : "";
    // symulacja otwartej klawiatury w poziomie (vv.height = 155 px z 390 px)
    const origDesc = Object.getOwnPropertyDescriptor(window, "visualViewport");
    Object.defineProperty(window, "visualViewport", {
      configurable: true,
      get: () => ({ height: 155, width: 844, offsetTop: 0, pageTop: 0 }),
    });
    document.body.classList.add("kb-open");
    if (dismiss) dismiss.hidden = false;
    syncDocViewportHeight(true);
    const r1During = r1 ? getComputedStyle(r1).display : "";
    const r2H = r2 ? Math.round(r2.getBoundingClientRect().height) : 0;
    const vpR = vp.getBoundingClientRect();
    const dismissH = dismiss ? Math.round(dismiss.getBoundingClientRect().height) : 0;
    document.body.classList.remove("kb-open");
    if (origDesc) Object.defineProperty(window, "visualViewport", origDesc);
    else delete window.visualViewport;
    syncDocViewportHeight(true);
    const r1After = r1 ? getComputedStyle(r1).display : "";
    return {
      rbOn, r1Before, r1During, r1After, r2H, dismissH,
      vpH: Math.round(vpR.height), vpBottom: Math.round(vpR.bottom),
    };
  });
  check("telefon w poziomie + klawiatura: .rb-r1 schowane, zostaje 1 cienki pasek (.rb-r2 ≤ 38 px) i wraca po zamknięciu",
    landKb.rbOn && landKb.r1Before !== "none" && landKb.r1During === "none" && landKb.r1After !== "none" && landKb.r2H > 0 && landKb.r2H <= 38,
    JSON.stringify(landKb));
  check("telefon w poziomie + klawiatura: dokument mieści się nad klawiaturą (≥ 95 px, bez wystawania w dół) i kompaktowe „Gotowe”",
    landKb.vpH >= 95 && landKb.vpBottom <= 160 && landKb.dismissH > 0 && landKb.dismissH <= 34,
    JSON.stringify(landKb));
  await page.evaluate(() => appFrame.setReadOnly(true));
  await page.setViewportSize({ width: 390, height: 844 });
  await page.waitForTimeout(250);

  // Telefon w pionie (nagranie iPhone 2026-12-07):
  // 1) pinch-zoom przeglądarki (vv.scale = 2, vv.height = 422) nie może udawać kb-open ani ścinać .doc-panel;
  // 2) po cyklu klawiatury panel dokumentu i pasek telefonu wracają na 100% ekranu (nie zostają w połowie);
  // 3) fokus na #searchQuery przy otwartym arkuszu kart zamyka arkusz.
  await page.evaluate(() => appFrame.setReadOnly(false));
  await page.waitForTimeout(300);
  await tapParagraph();
  const iosReg = await page.evaluate(() => {
    const panel = document.querySelector(".doc-panel");
    const cmd = document.getElementById("phCmd");
    const origVV = window.visualViewport;
    const listeners = [];
    let mockVV = { height: 422, width: 195, scale: 2, offsetTop: 0, pageTop: 0, addEventListener: (t, fn) => listeners.push([t, fn]), removeEventListener: () => {} };
    const origDesc = Object.getOwnPropertyDescriptor(window, "visualViewport");
    // symulacja pinch-zoom 2x przy otwartej edycji (bez klawiatury): layoutH = 422 * 2 = 844
    Object.defineProperty(window, "visualViewport", { configurable: true, get: () => mockVV });
    document.dispatchEvent(new FocusEvent("focusin", { bubbles: true }));
    syncDocViewportHeight(true);
    const zoomedKb = document.body.classList.contains("kb-open");
    const zoomedH = Math.round(panel.getBoundingClientRect().height);

    // symulacja otwarcia i zamknięcia prawdziwej klawiatury (scale = 1, height = 450 -> 844)
    mockVV = { height: 450, width: 390, scale: 1, offsetTop: 0, pageTop: 0 };
    document.body.classList.add("kb-open");
    syncDocViewportHeight(true);
    const kbH = Math.round(panel.getBoundingClientRect().height);
    mockVV = { height: 844, width: 390, scale: 1, offsetTop: 0, pageTop: 0 };
    document.body.classList.remove("kb-open");
    syncDocViewportHeight(true);
    const afterH = Math.round(panel.getBoundingClientRect().height);
    const staleVar = panel.style.getPropertyValue("--doc-panel-height");
    const cmdBottom = cmd ? Math.round(cmd.getBoundingClientRect().bottom) : 0;

    if (origDesc) Object.defineProperty(window, "visualViewport", origDesc);
    else if (origVV) Object.defineProperty(window, "visualViewport", { configurable: true, get: () => origVV });
    else delete window.visualViewport;
    syncDocViewportHeight(true);
    return { zoomedKb, zoomedH, kbH, afterH, staleVar, cmdBottom };
  });
  check("iPhone pion: pinch-zoom 2x (scale=2) nie włącza kb-open i nie ścina panelu dokumentu", !iosReg.zoomedKb && iosReg.zoomedH >= 700, JSON.stringify(iosReg));
  check("iPhone pion: po zamknięciu klawiatury .doc-panel wraca na pełny ekran (>= 700 px, bez starej zmiennej --doc-panel-height)", iosReg.kbH <= 460 && iosReg.afterH >= 700 && !iosReg.staleVar && iosReg.cmdBottom >= 700, JSON.stringify(iosReg));

  // Arkusz kart otwarty + fokus na #searchQuery -> arkusz się zamyka
  await page.tap(".ph-tsw");
  await page.waitForTimeout(250);
  const sheetOpen = await page.evaluate(() => !document.querySelector(".ph-sheet")?.hidden);
  await page.focus("#searchQuery");
  await page.waitForTimeout(150);
  const sheetAfterSearch = await page.evaluate(() => document.querySelector(".ph-sheet")?.hidden === true);
  check("iPhone: fokus na polu szukania zamyka otwarty arkusz kart", sheetOpen && sheetAfterSearch, JSON.stringify({ sheetOpen, sheetAfterSearch }));
  await page.evaluate(() => { document.getElementById("searchQuery")?.blur(); });
  await page.waitForTimeout(200);

  // Widok desktopowy na telefonie (390 px): stuknięcie w mały tekst (< 16 px na ekranie)
  // podnosi własny zoom dokumentu do >= 16 px (Safari nie robi natywnego zoomu strony),
  // stawia kursor i po „Gotowe” wraca do dopasowania; ręczny zoom w trakcie pisania zostaje.
  await page.evaluate(() => setViewLayoutPref("desktop"));
  await page.waitForFunction(() => document.getElementById("loadingOverlay")?.classList.contains("hidden") && getViewLayout() === "desktop", null, { timeout: 15000 });
  await page.waitForTimeout(350);
  const deskBefore = await page.evaluate(() => {
    const p = [...document.querySelectorAll(".docx-editable-p")].find((el) => el.textContent.trim().length > 25 && el.isContentEditable);
    p.scrollIntoView({ block: "center" });
    const span = p.querySelector("span") || p;
    const fs = parseFloat(getComputedStyle(span).fontSize) || parseFloat(getComputedStyle(p).fontSize) || 0;
    const z = getDocZoom();
    const r = p.getBoundingClientRect();
    return { z, fs, eff: fs * z, x: r.left + Math.min(40, r.width / 2), y: r.top + Math.min(8, r.height / 2) };
  });
  await page.touchscreen.tap(deskBefore.x, deskBefore.y);
  await page.waitForTimeout(250);
  const deskTapped = await page.evaluate(() => {
    const a = document.activeElement;
    const sel = getSelection();
    const p = docCaretParagraph(a);
    const span = p?.querySelector("span") || p;
    const fs = span ? parseFloat(getComputedStyle(span).fontSize) : 0;
    const z = getDocZoom();
    return { z, fs, eff: fs * z, focus: !!a?.closest?.(".docx-edit-root, .docx-editable-p"), hasCaret: !!sel?.rangeCount && !!p };
  });
  check("Widok desktopowy na telefonie: stuknięcie małego tekstu powiększa własnym zoomem do ≥ 16 px i stawia kursor",
    deskBefore.eff < 16 && deskTapped.focus && deskTapped.hasCaret && deskTapped.eff >= 16 && deskTapped.z > deskBefore.z,
    JSON.stringify({ deskBefore, deskTapped }));
  await page.evaluate(() => window.dwbTouch.dismissEditing());
  await page.waitForTimeout(250);
  const deskRestored = await page.evaluate(() => ({ z: getDocZoom(), mode: getPageFitMode() }));
  check("Widok desktopowy: wyjście z edycji (Gotowe) przywraca dopasowanie strony",
    deskRestored.z <= deskBefore.z + 0.05 && deskRestored.mode !== "manual", JSON.stringify({ deskBefore, deskRestored }));
  // Ręczna zmiana zoomu w trakcie pisania: wyjście z edycji jej NIE cofa
  const tapAgain = await page.evaluate(() => {
    const p = [...document.querySelectorAll(".docx-editable-p")].find((el) => el.textContent.trim().length > 25 && el.isContentEditable);
    p.scrollIntoView({ block: "center" });
    const r = p.getBoundingClientRect();
    return { x: r.left + Math.min(40, r.width / 2), y: r.top + Math.min(8, r.height / 2) };
  });
  await page.touchscreen.tap(tapAgain.x, tapAgain.y);
  await page.waitForTimeout(200);
  await page.evaluate(() => commitDocZoom(1.6));
  await page.evaluate(() => window.dwbTouch.dismissEditing());
  await page.waitForTimeout(200);
  const manualKept = await page.evaluate(() => getDocZoom());
  check("Widok desktopowy: ręczny zoom w trakcie pisania zostaje po wyjściu z edycji",
    Math.abs(manualKept - 1.6) < 0.02, String(manualKept));
  await page.evaluate(() => setViewLayoutPref("auto"));
  await page.waitForFunction(() => document.getElementById("loadingOverlay")?.classList.contains("hidden") && getViewLayout() === "mobile", null, { timeout: 15000 });
  await page.waitForTimeout(300);

  // Widok mobilny: stuknięcie małego tekstu NIE rozwala reflowScale (zero podwójnego zoomu),
  // chwilowo blokuje auto-zoom Safari w meta viewport i przywraca czysty meta viewport;
  // a gdy Safari ma przybliżoną stronę (vv.scale > 1.05), pojawia się pigułka „Oddal 100%” i działa reset.
  const mobBefore = await page.evaluate(() => {
    const p = [...document.querySelectorAll(".docx-editable-p")].find((el) => {
      if (!el.isContentEditable || el.textContent.trim().length < 25) return false;
      const sp = el.querySelector("span") || el;
      const fs = parseFloat(getComputedStyle(sp).fontSize) || 0;
      return fs > 0 && fs < 16;
    });
    if (!p) return null;
    p.scrollIntoView({ block: "center" });
    const r = p.getBoundingClientRect();
    return { z: getDocZoom(), x: r.left + Math.min(40, r.width / 2), y: r.top + Math.min(8, r.height / 2) };
  });
  if (mobBefore) {
    await page.touchscreen.tap(mobBefore.x, mobBefore.y);
    const duringMeta = await page.evaluate(() => ({
      z: getDocZoom(),
      meta: document.querySelector('meta[name="viewport"]')?.getAttribute("content") || "",
    }));
    await page.waitForTimeout(650);
    const afterMeta = await page.evaluate(() => ({
      z: getDocZoom(),
      meta: document.querySelector('meta[name="viewport"]')?.getAttribute("content") || "",
    }));
    await page.evaluate(() => window.dwbTouch.dismissEditing());
    check("Widok mobilny: stuknięcie tekstu nie robi podwójnego zoomu, chwilowo blokuje focus-zoom Safari i przywraca czysty meta viewport",
      Math.abs(duringMeta.z - mobBefore.z) < 0.02 && /maximum-scale=1/i.test(duringMeta.meta) && !/maximum-scale/i.test(afterMeta.meta),
      JSON.stringify({ mobBefore, duringMeta, afterMeta }));
  }

  const browserZoomUi = await page.evaluate(async () => {
    const origDesc = Object.getOwnPropertyDescriptor(window, "visualViewport");
    const origVV = window.visualViewport;
    Object.defineProperty(window, "visualViewport", {
      configurable: true,
      get: () => ({ height: 480, width: 220, scale: 1.75, offsetTop: 10, offsetLeft: 20 }),
    });
    window.dwbTouch?.syncBrowserZoom?.();
    const btn = document.querySelector(".browser-zoom-reset");
    const shown = !!btn && !btn.hidden && /Oddal/i.test(btn.textContent || "");
    const cls = document.documentElement.classList.contains("dwb-browser-zoomed");
    const ta = getComputedStyle(document.getElementById("docViewport")).touchAction;
    btn?.click();
    const lockMeta = document.querySelector('meta[name="viewport"]')?.getAttribute("content") || "";
    if (origDesc) Object.defineProperty(window, "visualViewport", origDesc);
    else if (origVV) Object.defineProperty(window, "visualViewport", { configurable: true, get: () => origVV });
    else delete window.visualViewport;
    await new Promise((r) => setTimeout(r, 200));
    window.dwbTouch?.syncBrowserZoom?.();
    const hiddenAfter = !!btn?.hidden;
    const restoredMeta = document.querySelector('meta[name="viewport"]')?.getAttribute("content") || "";
    return { shown, cls, ta, lockMeta, hiddenAfter, restoredMeta };
  });
  check("gdy Safari ma przybliżenie (vv.scale > 1.05): pokazuje pigułkę „Oddal 100%”, odblokowuje touch-action i resetuje skalę",
    browserZoomUi.shown && browserZoomUi.cls && browserZoomUi.ta === "manipulation"
    && /maximum-scale=1/i.test(browserZoomUi.lockMeta) && browserZoomUi.hiddenAfter && !/maximum-scale/i.test(browserZoomUi.restoredMeta),
    JSON.stringify(browserZoomUi));

  // Okno równania (.compose-pop-math): na telefonie z klawiaturą (vv.height=460) ma pełną szerokość,
  // chowa #phCmd, mieści się CAŁE nad klawiaturą, przewija się do samego dołu bez resetowania scrolla
  // przy pisaniu, a po Anuluj natychmiast zdejmuje kb-open i przywraca #phCmd.
  const mathCheck = await page.evaluate(async () => {
    const p = [...document.querySelectorAll(".docx-editable-p")].find((el) => el.isContentEditable);
    if (p) { p.closest(".docx-edit-root")?.focus(); placeCaret(p, 0); }
    const origDesc = Object.getOwnPropertyDescriptor(window, "visualViewport");
    const origVV = window.visualViewport;
    Object.defineProperty(window, "visualViewport", {
      configurable: true,
      get: () => ({ height: 460, width: 390, scale: 1, offsetTop: 0, offsetLeft: 0 }),
    });
    await composeUi?.openMathForm?.(document.getElementById("phCmd") || document.body);
    const pop = document.querySelector(".compose-pop-math");
    const input = document.querySelector(".compose-pop .math-input");
    if (!pop || !input) return { opened: false };
    const fs = parseFloat(getComputedStyle(input).fontSize);
    const cmdHiddenDuring = !!document.getElementById("phCmd")?.hidden;
    input.focus();
    document.body.classList.add("kb-open");
    document.querySelector(".doc-panel")?.style.setProperty("--doc-panel-height", "420px");
    await new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r)));
    const popR = pop.getBoundingClientRect();
    pop.scrollTop = pop.scrollHeight;
    const scrolledDown = pop.scrollTop;
    input.value = "K_n = K(1+p/n)^n";
    input.dispatchEvent(new Event("input", { bubbles: true }));
    const scrollAfterType = pop.scrollTop;
    const okBtnR = pop.querySelector(".math-ok")?.getBoundingClientRect();
    // Zamknij przez Anuluj (klawiatura schowana -> pełna wysokość) i sprawdź już po 2 klatkach
    if (origDesc) Object.defineProperty(window, "visualViewport", origDesc);
    else if (origVV) Object.defineProperty(window, "visualViewport", { configurable: true, get: () => origVV });
    else delete window.visualViewport;
    const cancelBtn = document.querySelector(".compose-pop .math-cancel");
    if (cancelBtn) cancelBtn.click();
    else { input.blur(); pop.remove(); }
    await new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r)));
    const kbStill = document.body.classList.contains("kb-open");
    const staleVar = document.querySelector(".doc-panel")?.style.getPropertyValue("--doc-panel-height") || "";
    const cmdBottom = Math.round(document.getElementById("phCmd")?.getBoundingClientRect().bottom || 0);
    const cmdHiddenAfter = !!document.getElementById("phCmd")?.hidden;
    return {
      opened: true, fs, cmdHiddenDuring, cmdHiddenAfter,
      popW: Math.round(popR.width), popBottom: Math.round(popR.bottom),
      scrolledDown, scrollAfterType, okBottom: okBtnR ? Math.round(okBtnR.bottom) : 0,
      kbStill, staleVar, cmdBottom,
    };
  });
  check("okno równania na telefonie z klawiaturą: pełna szerokość, #phCmd schowane, całe nad klawiaturą, przewija się bez resetu i natychmiast sprząta po Anuluj",
    mathCheck.opened && mathCheck.fs >= 16 && mathCheck.cmdHiddenDuring && !mathCheck.cmdHiddenAfter
    && mathCheck.popW >= 350 && mathCheck.popBottom <= 456 && mathCheck.okBottom <= 456
    && (mathCheck.scrolledDown === 0 || mathCheck.scrollAfterType >= mathCheck.scrolledDown - 4)
    && !mathCheck.kbStill && !mathCheck.staleVar && mathCheck.cmdBottom >= 700,
    JSON.stringify(mathCheck));

  await page.evaluate(() => { appFrame.setReadOnly(true); });
  await page.waitForTimeout(200);

  if (errors.length) check("brak błędów strony", false, errors.slice(0, 3).join(" | "));
  await browser.close();

  let failed = 0;
  for (const r of results) {
    console.log(`${r.ok ? "✅" : "❌"} ${r.name}${!r.ok && r.detail ? `  (${r.detail})` : ""}`);
    if (!r.ok) failed += 1;
  }
  if (failed) { console.error(`\n[${ENGINE}] ${failed} z ${results.length} nie przeszło`); process.exit(1); }
  console.log(`\n✅ dotyk [${ENGINE}]: ${results.length}/${results.length}`);
}

run().catch((e) => { console.error(e); process.exit(1); });
