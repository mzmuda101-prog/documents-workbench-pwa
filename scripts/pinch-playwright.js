// pinch-playwright.js — przybliżanie dokumentu dwoma palcami (app/pinch-zoom.js).
//
//   node scripts/pinch-playwright.js                (Chromium, telefon z dotykiem)
//   ENGINE=webkit node scripts/pinch-playwright.js  (WebKit)
//   ZOOM_BUG=1 …                                    (naśladuje Safari 18 na iPadzie: tekst z własnym
//                                                    font-size pod zoom dostaje font / zoom → aplikacja
//                                                    ma to WYKRYĆ i przejść na transform)
//
// Gest jest syntetyczny (zdarzenia touch* z ręcznie ustawionym `touches`) — działa
// w obu silnikach; prawdziwe palce sprawdza się na symulatorze/telefonie.

const pw = require("playwright");
const { APP_URL } = require("./docx-test-helpers");

const ENGINE = process.env.ENGINE === "webkit" ? "webkit" : "chromium";
const FORCE_T = process.env.ZOOM_BUG === "1";
const TAG = `${ENGINE}${FORCE_T ? " + błąd zoomu Safari 18" : ""}`;
const results = [];
const check = (name, ok, detail) => results.push({ name, ok: !!ok, detail });

// Dwa palce: rozstaw d, środek (cx, cy). type: touchstart | touchmove | touchend.
async function fingers(page, type, d, cx = 195, cy = 400) {
  await page.evaluate(([type, d, cx, cy]) => {
    const vp = document.getElementById("docViewport");
    const pt = (x, y) => ({ clientX: x, clientY: y });
    const touches = type === "touchend" ? [] : [pt(cx - d / 2, cy), pt(cx + d / 2, cy)];
    const ev = new Event(type, { bubbles: true, cancelable: true });
    Object.defineProperty(ev, "touches", { value: touches });
    vp.dispatchEvent(ev);
  }, [type, d, cx, cy]);
}
async function pinch(page, from, to, cx, cy) {
  await fingers(page, "touchstart", from, cx, cy);
  for (let i = 1; i <= 4; i++) await fingers(page, "touchmove", from + ((to - from) * i) / 4, cx, cy);
  await page.waitForTimeout(60);
  await fingers(page, "touchend", to, cx, cy);
  await page.waitForTimeout(60);
}
const state = (page) => page.evaluate(() => ({
  zoom: parseFloat(document.getElementById("docCanvas").style.getPropertyValue("--doc-zoom")) || 1,
  now: document.getElementById("zoomNow").textContent,
  mode: getZoomMode(),
  reflow: document.getElementById("docCanvas").classList.contains("doc-reflow-mode"),
  sw: document.getElementById("docViewport").scrollWidth - document.getElementById("docViewport").clientWidth,
  transform: document.getElementById("docZoomShell").style.transform,
  zt: document.documentElement.classList.contains("dwb-zoom-transform"),
  // obszar przewijania = płótno po skalowaniu (w trybie transform liczone przez syncPageScaleBox)
  fullH: (() => { const vp = document.getElementById("docViewport"), c = document.getElementById("docCanvas").getBoundingClientRect();
    return { sh: vp.scrollHeight, top: c.top - vp.getBoundingClientRect().top + vp.scrollTop, h: Math.round(c.height) }; })(),
  // to, co widać: wysokość linii tekstu na ekranie (nie tylko zmienna CSS)
  lineH: (() => { const p = [...document.querySelectorAll(".docx-preview-host p")].find((e) => e.textContent.trim().length > 40); const r = document.createRange(); r.selectNodeContents(p); return r.getClientRects()[0]?.height || 0; })(),
}));

async function run() {
  const browser = await pw[ENGINE].launch({ headless: true });
  const context = await browser.newContext({
    serviceWorkers: "block",
    viewport: { width: 390, height: 844 },
    hasTouch: true,
    ...(ENGINE === "chromium" ? { isMobile: true } : {}),
  });
  await context.addInitScript(() => sessionStorage.setItem("introPlayed", "true"));
  // Błąd Safari 18 (sprawdzony na symulatorze iPadOS 18.6): akapit z własnym rozmiarem w bloku
  // z zoom: 2 dostaje połowę rozmiaru. Naśladujemy go w CSS — tylko na próbce z inline zoom,
  // bo płótno ma zoom przez zmienną. Wcześniejsza próbka (czcionka po samym bloku) nie widziała
  // błędu i obejście z 20261021-02 nie włączało się na iPadzie.
  if (FORCE_T) await context.addInitScript(() => {
    const st = document.createElement("style");
    st.textContent = '[style*="zoom: 2"] p[style*="font"] { font-size: 8px !important; }';
    // WebKit puszcza skrypt startowy, zanim powstanie <html>
    if (document.documentElement) document.documentElement.appendChild(st);
    else new MutationObserver((_, mo) => {
      if (document.documentElement) { mo.disconnect(); document.documentElement.appendChild(st); }
    }).observe(document, { childList: true });
  });
  const page = await context.newPage();
  const errors = [];
  page.on("pageerror", (e) => errors.push(e.message));

  await page.goto(`${APP_URL}?sample=headings-sample`, { waitUntil: "load" });
  await page.evaluate(() => document.getElementById("heroSplash")?.remove());
  await page.waitForSelector(".docx-preview-host p", { timeout: 20000 });
  await page.waitForTimeout(400);

  const s0 = await state(page);
  check("start: tryb Dopasuj (reflow), 100%", s0.mode === "fit" && s0.reflow && s0.zoom === 1, JSON.stringify(s0));
  check(FORCE_T ? "Widok mobilny skaluje transformem (CSS zoom nie powiększa liter)" : "Widok mobilny na CSS zoom (silnik powiększa litery)",
    s0.zt === FORCE_T, JSON.stringify(s0));
  check("touch-action: pan-x pan-y na dokumencie (przeglądarka nie przybliża sama)",
    await page.evaluate(() => getComputedStyle(document.getElementById("docViewport")).touchAction === "pan-x pan-y"));

  // w trakcie gestu: plakietka z procentem nad dokumentem + ten sam procent na pasku (jak Word)
  await fingers(page, "touchstart", 100);
  await fingers(page, "touchmove", 150);
  await page.waitForTimeout(80);
  const mid = await page.evaluate(() => {
    const b = document.querySelector(".zoom-badge");
    return { on: b.classList.contains("is-on"), text: b.textContent, bar: document.getElementById("zoomNow").textContent, op: getComputedStyle(b).opacity };
  });
  check("w trakcie gestu: plakietka „150%” nad dokumentem", mid.on && mid.text === "150%", JSON.stringify(mid));
  check("w trakcie gestu: pasek też pokazuje 150%", mid.bar === "150%", mid.bar);
  await fingers(page, "touchmove", 104); // ~104% → przyciąga do 100%
  await page.waitForTimeout(60);
  const snap = await page.evaluate(() => ({ text: document.querySelector(".zoom-badge").textContent, snap: document.querySelector(".zoom-badge").classList.contains("is-snap") }));
  check("w pobliżu 100% przyciąga do równych 100% (wyróżnione)", snap.text === "100%" && snap.snap, JSON.stringify(snap));
  await fingers(page, "touchend", 104);
  await page.waitForTimeout(900);
  check("po puszczeniu palców plakietka gaśnie", await page.evaluate(() => !document.querySelector(".zoom-badge").classList.contains("is-on")));
  check("przyciągnięte 100% zatwierdzone", (await state(page)).zoom === 1);

  await pinch(page, 100, 200);
  const s1 = await state(page);
  check("rozsunięcie palców przybliża (~2×) mimo Dopasuj", s1.zoom > 1.8 && s1.zoom <= 2.05, JSON.stringify(s1));
  check("zostaje w trybie Dopasuj (tekst zawija się)", s1.mode === "fit" && s1.reflow);
  check("tekst NA EKRANIE jest ~2× większy (nie tylko zmienna)", s1.lineH > s0.lineH * 1.7, `${s0.lineH} → ${s1.lineH}`);
  check("bez poziomego przewijania po przybliżeniu", s1.sw <= 1, String(s1.sw));
  const fh = s1.fullH; // obszar przewijania kończy się tuż pod tekstem — ani obcięty, ani z pustką
  check("da się przewinąć do końca powiększonego tekstu", fh.sh >= fh.top + fh.h - 2 && fh.sh <= fh.top + fh.h + 200, JSON.stringify(fh));
  check("pasek pokazuje procent zamiast „Dopasuj”", /^\d+%$/.test(s1.now), s1.now);
  check("po geście transform tymczasowy zdjęty", s1.transform === "");

  await pinch(page, 200, 100);
  const s2 = await state(page);
  check("zsunięcie palców wraca do ~1×", Math.abs(s2.zoom - s1.zoom / 2) < 0.1, JSON.stringify(s2));
  check("tekst na ekranie wraca do pierwotnej wielkości", Math.abs(s2.lineH - s0.lineH) < s0.lineH * 0.15, `${s0.lineH} / ${s2.lineH}`);

  await pinch(page, 200, 110); // ~55%
  await pinch(page, 110, 97); // ~48% → dół Widoku mobilnego, ale jeszcze nie „na strony”
  const s3 = await state(page);
  check("dół zakresu Widoku mobilnego 50% (zostaje w Widoku mobilnym)", s3.zoom === 0.5 && s3.reflow, JSON.stringify(s3));
  await pinch(page, 20, 600);
  const s4 = await state(page);
  check("góra zakresu 3×", s4.zoom <= 3.001 && s4.zoom >= 2.9, String(s4.zoom));

  // miejsce pod palcami zostaje pod palcami (tekst w „Dopasuj” zawija się na nowo)
  await page.evaluate(() => document.getElementById("zoomFitBtn").click()); // „Dopasuj” na telefonie: Widok w rzędzie poleceń (phone-bar.js)
  await page.waitForTimeout(300);
  await page.evaluate(() => { document.getElementById("docViewport").scrollTop = 400; });
  await page.waitForTimeout(100);
  const probe = () => page.evaluate(() => {
    const r = document.caretRangeFromPoint ? document.caretRangeFromPoint(195, 500) : null;
    if (r) return r.startContainer.textContent.slice(r.startOffset, r.startOffset + 12);
    const p = document.caretPositionFromPoint(195, 500);
    return p.offsetNode.textContent.slice(p.offset, p.offset + 12);
  });
  const wordBefore = await probe();
  const markBefore = await page.evaluate(() => {
    const r = document.caretRangeFromPoint ? document.caretRangeFromPoint(195, 500) : (() => { const p = document.caretPositionFromPoint(195, 500); const x = document.createRange(); x.setStart(p.offsetNode, p.offset); return x; })();
    window.__anchorNode = r.startContainer; window.__anchorOff = r.startOffset;
    return true;
  });
  await pinch(page, 100, 200, 195, 500);
  const drift = await page.evaluate(() => {
    const r = document.createRange();
    r.setStart(window.__anchorNode, window.__anchorOff);
    r.setEnd(window.__anchorNode, Math.min(window.__anchorOff + 1, window.__anchorNode.length));
    const b = r.getBoundingClientRect();
    return { dy: Math.round(b.top + b.height / 2 - 500), top: document.getElementById("docViewport").scrollTop };
  });
  check("tekst pod palcami zostaje pod palcami (bez skoku na początek)", markBefore && Math.abs(drift.dy) < 60 && drift.top > 400, `${wordBefore} ${JSON.stringify(drift)}`);

  await page.evaluate(() => document.getElementById("zoomFitBtn").click()); // „Dopasuj” na telefonie: Widok w rzędzie poleceń (phone-bar.js)
  await page.waitForTimeout(300);
  const s5 = await state(page);
  check("„Dopasuj” wraca do 100% (etykieta „100%” z ikonką Widoku mobilnego)", s5.zoom === 1 && s5.mode === "fit" && s5.now === "100%"
    && await page.evaluate(() => document.getElementById("zoomNow").dataset.layout === "mobile"), JSON.stringify(s5));

  // jeden palec = zwykłe przewijanie, nic się nie zmienia
  await fingers(page, "touchstart", 0);
  const one = await page.evaluate(() => {
    const vp = document.getElementById("docViewport");
    const ev = new Event("touchstart", { bubbles: true, cancelable: true });
    Object.defineProperty(ev, "touches", { value: [{ clientX: 10, clientY: 10 }] });
    vp.dispatchEvent(ev);
    return document.getElementById("docZoomShell").style.transform;
  });
  check("jeden palec nie startuje gestu", one === "");

  // Gdy Safari ma natywny zoom strony (visualViewport.scale > 1.05):
  // 1) html dostaje klasę dwb-browser-zoomed i .doc-viewport przełącza touch-action z pan-x pan-y na manipulation (pozwala na pinch-zoom Safari!),
  // 2) pinch-zoom.js nie przechwytuje dwóch palców — użytkownik może normalnie odzoomować Safari.
  const safariOut = await page.evaluate(() => {
    const origDesc = Object.getOwnPropertyDescriptor(window, "visualViewport");
    const origVV = window.visualViewport;
    Object.defineProperty(window, "visualViewport", {
      configurable: true,
      get: () => ({ height: 480, width: 220, scale: 1.7, offsetTop: 0, offsetLeft: 0 }),
    });
    window.dwbTouch?.syncBrowserZoom?.();
    const vp = document.getElementById("docViewport");
    const clsOn = document.documentElement.classList.contains("dwb-browser-zoomed");
    const ta = getComputedStyle(vp).touchAction;
    const sEv = new Event("touchstart", { bubbles: true, cancelable: true });
    Object.defineProperty(sEv, "touches", { value: [{ clientX: 80, clientY: 300 }, { clientX: 280, clientY: 300 }] });
    vp.dispatchEvent(sEv);
    const mEv = new Event("touchmove", { bubbles: true, cancelable: true });
    Object.defineProperty(mEv, "touches", { value: [{ clientX: 150, clientY: 300 }, { clientX: 210, clientY: 300 }] });
    vp.dispatchEvent(mEv);
    const hijacked = document.documentElement.classList.contains("is-pinching") || mEv.defaultPrevented;
    if (origDesc) Object.defineProperty(window, "visualViewport", origDesc);
    else if (origVV) Object.defineProperty(window, "visualViewport", { configurable: true, get: () => origVV });
    else delete window.visualViewport;
    window.dwbTouch?.syncBrowserZoom?.();
    const taBack = getComputedStyle(vp).touchAction;
    return { clsOn, ta, taBack, hijacked };
  });
  check("przy zoomie Safari (vv.scale > 1.05): .doc-viewport odblokowuje touch-action: manipulation i dwa palce nie są przechwytywane",
    safariOut.clsOn && safariOut.ta === "manipulation" && safariOut.taBack === "pan-x pan-y" && !safariOut.hijacked,
    JSON.stringify(safariOut));

  // zsunięcie palców wyraźnie poniżej 50% = „cała strona”: Widok desktopowy (jak w zdjęciach)
  await page.evaluate(() => document.getElementById("zoomFitBtn").click()); // „Dopasuj” na telefonie: Widok w rzędzie poleceń (phone-bar.js)
  await page.waitForTimeout(300);
  await page.evaluate(() => { document.getElementById("docViewport").scrollTop = 1200; });
  await page.waitForTimeout(250);
  const topBefore = await page.evaluate(() => { const vp = document.getElementById("docViewport"); const t = vp.getBoundingClientRect().top; return collectPreviewParagraphElements(document.querySelector(".docx-preview-host")).findIndex((p) => p.getBoundingClientRect().bottom > t + 1); });
  await fingers(page, "touchstart", 200, 120, 400);
  await fingers(page, "touchmove", 120, 110, 400);
  await page.waitForTimeout(50);
  const shrinkOrigin = await page.evaluate(() => {
    const sh = document.getElementById("docZoomShell");
    const vp = document.getElementById("docViewport");
    return { ox: parseFloat(sh.style.transformOrigin), center: vp.clientWidth / 2, tf: sh.style.transform };
  });
  check("Widok mobilny przy pomniejszaniu: transformOrigin wyśrodkowane poziomo (bez uciekania w lewy róg)",
    Math.abs(shrinkOrigin.ox - shrinkOrigin.center) < 12 && /^translate\(0px[,)]/.test(shrinkOrigin.tf), JSON.stringify(shrinkOrigin));
  await fingers(page, "touchmove", 70, 110, 400); // 35% — poniżej 80% minimum
  await page.waitForTimeout(80);
  const hint = await page.evaluate(() => document.querySelector(".zoom-badge").textContent);
  check("plakietka uprzedza: „Puść — Widok desktopowy”", hint === "Puść — Widok desktopowy", hint);
  await fingers(page, "touchend", 70, 110, 400);
  await page.waitForFunction(() => document.getElementById("loadingOverlay").classList.contains("hidden") && getViewLayout() === "desktop", null, { timeout: 15000 });
  await page.waitForTimeout(500);
  const pinchToast = await page.evaluate(() => {
    const act = [...document.querySelectorAll(".toast .toast-action")].find((b) => /Widok mobilny/i.test(b.textContent || ""));
    const msg = act?.closest(".toast")?.querySelector(".toast-msg")?.textContent || "";
    return { has: !!act, msg, act: act?.textContent || "" };
  });
  check("po przełączeniu gestem na strony: toast z przyciskiem cofnięcia „Widok mobilny”",
    pinchToast.has && /Widok desktopowy/i.test(pinchToast.msg), JSON.stringify(pinchToast));
  const pg = await state(page);
  const topAfter = await page.evaluate(() => { const vp = document.getElementById("docViewport"); const t = vp.getBoundingClientRect().top; return collectPreviewParagraphElements(document.querySelector(".docx-preview-host")).findIndex((p) => p.getBoundingClientRect().bottom > t + 1); });
  check("po puszczeniu: strony, cała kartka na szerokość, bez przewijania w bok", !pg.reflow && pg.zoom < 0.6 && pg.sw <= 1, JSON.stringify(pg));
  // akapit z góry ekranu wraca na górę; gdy w Widoku desktopowym dokument jest tak krótki, że się nie da
  // (koniec przewijania) — widok na samym dole, a ten akapit widoczny na ekranie
  const reach = await page.evaluate((i) => {
    const vp = document.getElementById("docViewport");
    const r = vp.getBoundingClientRect();
    const p = collectPreviewParagraphElements(document.querySelector(".docx-preview-host"))[i];
    const pr = p?.getBoundingClientRect();
    return { atEnd: Math.abs(vp.scrollTop - (vp.scrollHeight - vp.clientHeight)) <= 2, visible: !!pr && pr.top >= r.top - 1 && pr.bottom <= r.bottom + 1, st: vp.scrollTop, sh: vp.scrollHeight, ch: vp.clientHeight, pTop: pr && Math.round(pr.top - r.top), shell: document.getElementById("docZoomShell").style.height, canvasH: docCanvasEl.offsetHeight, zoom: docCanvasEl.style.getPropertyValue("--doc-zoom") };
  }, topBefore);
  check("…w tym samym miejscu dokumentu", topBefore > 0 && (Math.abs(topAfter - topBefore) <= 1 || (reach.atEnd && reach.visible)), `${topBefore} → ${topAfter} ${JSON.stringify(reach)}`);
  check("dół zakresu stron 25%", await page.evaluate(() => getZoomLimits().min === 0.25));
  // Kliknięcie akcji „Widok mobilny” w toaście po przełączeniu gestem wraca od razu do Widoku mobilnego
  const clickedUndo = await page.evaluate(() => {
    const act = [...document.querySelectorAll(".toast .toast-action")].find((b) => /Widok mobilny/i.test(b.textContent || ""));
    if (!act) return false;
    act.click();
    return true;
  });
  if (clickedUndo) {
    await page.waitForFunction(() => document.getElementById("loadingOverlay").classList.contains("hidden") && getViewLayout() === "mobile", null, { timeout: 15000 });
    await page.waitForTimeout(300);
  }
  check("kliknięcie „Widok mobilny” na toaście wraca do Widoku mobilnego", clickedUndo && (await state(page)).reflow);
  await page.evaluate(() => setViewLayoutPref("auto"));
  await page.waitForTimeout(800);

  // tablet w pionie (Auto): Widok mobilny — pinch skaluje tekst, który dalej się zawija
  await page.setViewportSize({ width: 820, height: 1000 });
  await page.waitForTimeout(600);
  await page.evaluate(() => document.getElementById("zoomFitBtn").click()); // „Dopasuj” na telefonie: Widok w rzędzie poleceń (phone-bar.js)
  await page.waitForTimeout(300);
  const p0 = await state(page);
  check("tablet w pionie: Widok mobilny (tekst zawija się)", p0.mode === "fit" && p0.reflow, JSON.stringify(p0));
  // Starszy Safari (iPadOS < 15.4) nie zna :has() i odrzuca CAŁĄ regułę z :has w selektorze —
  // text-size-adjust: none na <html> musi trafiać selektorem bez :has, inaczej przy zoomie
  // rosną tylko odstępy, a litery zostają (iPad w trybie komputerowym dzieli je przez zoom).
  // Surowy tekst app.css, nie CSSOM: przeglądarki bez text-size-adjust (desktopowy WebKit)
  // gubią tę deklarację z cssRules. Regułę z :has(...) liczymy tak, jak zrobi to stary Safari.
  const tsa = await page.evaluate(async () => {
    const html = document.documentElement;
    const href = [...document.querySelectorAll('link[rel="stylesheet"]')].map((l) => l.href).find((h) => /app\.css/.test(h));
    const css = (await (await fetch(href)).text()).replace(/\/\*[\s\S]*?\*\//g, "");
    const sels = [];
    for (const m of css.matchAll(/([^{}]+)\{([^{}]*)\}/g)) {
      if (!/(^|[;\s])text-size-adjust:\s*none/.test(m[2])) continue;
      sels.push(...m[1].split(",").map((x) => x.trim()).filter((x) => x && !x.includes(":has(")));
    }
    // (bez getComputedStyle: desktopowy Chromium zawsze zgłasza 100%, WebKit nie zna cechy)
    return { cls: html.classList.contains("dwb-reflow-text"), noHas: sels.some((x) => { try { return html.matches(x); } catch (_) { return false; } }) };
  });
  check("Widok mobilny: text-size-adjust none na <html> bez :has (starszy Safari)", tsa.cls && tsa.noHas, JSON.stringify(tsa));
  await pinch(page, 100, 140, 410, 500);
  const p1 = await state(page);
  check("tablet w pionie: pinch powiększa tekst, bez poziomego przewijania", p1.reflow && p1.lineH > p0.lineH * 1.25 && p1.sw <= 1, JSON.stringify({ p0: p0.lineH, p1: p1.lineH, sw: p1.sw }));
  await page.evaluate(() => document.getElementById("zoomFitBtn").click()); // „Dopasuj” na telefonie: Widok w rzędzie poleceń (phone-bar.js)

  // tablet w poziomie (Auto): Widok desktopowy — strony, pinch przybliża jak zdjęcie
  await page.setViewportSize({ width: 1180, height: 820 });
  await page.waitForTimeout(800);
  await page.waitForFunction(() => !document.getElementById("docCanvas").classList.contains("doc-reflow-mode"));
  await page.waitForTimeout(300);
  const t0 = await state(page);
  check("Widok desktopowy: <html> bez klasy dwb-reflow-text", await page.evaluate(() => !document.documentElement.classList.contains("dwb-reflow-text")));
  await pinch(page, 100, 160, 590, 500);
  const t1 = await state(page);
  check("tablet w poziomie: Widok desktopowy, pinch zmienia zoom stron", t1.mode === "manual" && !t1.reflow && t1.zoom > t0.zoom * 1.4, JSON.stringify({ t0: t0.zoom, t1: t1.zoom, mode: t1.mode }));
  check("tablet w poziomie: tekst na ekranie faktycznie większy", t1.lineH > t0.lineH * 1.4, `${t0.lineH} → ${t1.lineH}`);

  if (errors.length) check("brak błędów strony", false, errors.slice(0, 3).join(" | "));
  await browser.close();

  let failed = 0;
  for (const r of results) {
    console.log(`${r.ok ? "✅" : "❌"} ${r.name}${!r.ok && r.detail ? `  (${r.detail})` : ""}`);
    if (!r.ok) failed += 1;
  }
  if (failed) { console.error(`\n[${TAG}] ${failed} z ${results.length} nie przeszło`); process.exit(1); }
  console.log(`\n✅ pinch-zoom [${TAG}]: ${results.length}/${results.length}`);
}

run().catch((e) => { console.error(e); process.exit(1); });
