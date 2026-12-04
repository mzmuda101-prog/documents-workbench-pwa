// ux-contract-playwright.js — wspólny kontrakt UX Sheet + Docs (v1.00.05) i wygody z audytu QoL Docs.
//
//   node scripts/ux-contract-playwright.js               (Chromium)
//   ENGINE=webkit node scripts/ux-contract-playwright.js (Safari/iPhone)
//
// Co musi być prawdą:
//   - motyw: Systemowy / Jasny / Ciemny; Systemowy idzie za systemem na żywo, Jasny/Ciemny zostaje,
//   - dymki: kolejne info scalają się w jeden, błąd = role="alert" + ✕, dymek z akcją ma przycisk,
//   - zero systemowych confirm()/prompt(): zamykanie z niezapisanymi = Zapisz / Nie zapisuj / Anuluj
//     (Esc = Anuluj, dokument zostaje), Zamień wszystkie bez pytania + „Cofnij” w dymku cofa,
//   - Ctrl/⌘+/ otwiera listę skrótów (z rejestru), Ctrl/⌘+H — panel zamiany z kursorem w „Zamień na”,
//     menu ⋯ ma Otwórz / Zapisz jako / Skróty / „Wersja vX.YY.ZZ”,
//   - Czytanie: pisanie pokazuje podpowiedź „Edytuj”, przycisk przełącza na Edycję,
//   - pasek stanu: „N z M słów” przy zaznaczeniu, „Strona X z Y” w Widoku desktopowym,
//   - ekran startowy: przycisk zdjęcia, lista „Ostatnio otwierane” (otwiera z listy, ✕ usuwa),
//   - ponowne otwarcie pliku: dymek „wrócić do miejsca…”.

const path = require("path");
const fs = require("fs");
const pw = require("playwright");
const { APP_URL } = require("./docx-test-helpers");

const ENGINE = process.env.ENGINE === "webkit" ? "webkit" : "chromium";
const HEADINGS = path.resolve(__dirname, "../docs/samples/headings-sample.docx");
const PRZEWODNIK = path.resolve(__dirname, "../docs/samples/przewodnik.docx");
const DOCX_MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";

const results = [];
const check = (name, ok, detail) => results.push({ name, ok: !!ok, detail });
const until = (page, fn, arg, timeout = 4000) => page.waitForFunction(fn, arg, { timeout })
  .catch((e) => { if (!(e instanceof pw.errors.TimeoutError)) throw e; });

async function newPage(browser, opts = {}) {
  const context = await browser.newContext({ serviceWorkers: "block", viewport: { width: 1280, height: 860 }, ...opts });
  await context.addInitScript(() => sessionStorage.setItem("introPlayed", "true"));
  const page = await context.newPage();
  const errors = [];
  const natives = [];
  page.on("pageerror", (e) => errors.push(e.message));
  page.on("console", (m) => { if (m.type() === "error") errors.push(m.text()); });
  page.on("dialog", (d) => { if (d.type() !== "beforeunload") natives.push(`${d.type()}: ${d.message()}`); d.dismiss().catch(() => {}); });
  await page.goto(APP_URL, { waitUntil: "load" });
  await page.evaluate(() => document.getElementById("heroSplash")?.remove());
  return { context, page, errors, natives };
}

async function openFile(page, file, name) {
  await page.locator("#fileInput").setInputFiles({ name, mimeType: DOCX_MIME, buffer: fs.readFileSync(file) });
  await page.waitForFunction(() => document.getElementById("loadingOverlay")?.classList.contains("hidden") && !!document.querySelector(".docx-preview-host p"), null, { timeout: 30000 });
  await page.waitForTimeout(300);
}

async function main() {
  const browser = await pw[ENGINE].launch({ headless: true });
  const { context, page, errors, natives } = await newPage(browser);

  // ── motyw ────────────────────────────────────────────────────────────────
  await page.emulateMedia({ colorScheme: "dark" });
  // aplikacja zmienia motyw po zdarzeniu „change” z matchMedia — bez czekania test czasem czytał jasny
  await page.waitForFunction(() => document.documentElement.dataset.theme === "dark", null, { timeout: 3000 }).catch(() => {});
  // wstążka: motyw w Plik → Opcje; bez wstążki — w menu ⋯
  if (await page.evaluate(() => document.body.classList.contains("rb-on"))) await page.evaluate(() => dwbBackstage.open("opts"));
  else await page.click("#appMenuBtn");
  const menu = await page.evaluate(() => ({
    segs: [...document.querySelectorAll("#themeSeg [data-theme-pref]")].map((b) => b.textContent.trim()),
    system: document.querySelector('#themeSeg [data-theme-pref="system"]').getAttribute("aria-pressed"),
    theme: document.documentElement.dataset.theme,
    version: document.getElementById("appMenuBuild").textContent,
    items: ["openMenuItem", "saveAsMenuItem", "shortcutsMenuItem", "guideMenuItem", "photoMenuItem", "exportMenuItem"].every((id) => !!document.getElementById(id)),
    saveAsDisabled: document.getElementById("saveAsMenuItem").disabled,
  }));
  check("menu ⋯: Systemowy / Jasny / Ciemny, domyślnie Systemowy", menu.segs.join("|") === "Systemowy|Jasny|Ciemny" && menu.system === "true", JSON.stringify(menu));
  check("Systemowy: ciemny system → ciemny motyw", menu.theme === "dark", menu.theme);
  check("menu ⋯: „Wersja vX.YY.ZZ” widoczna", /^Wersja v\d+\.\d{2}\.\d{2}$/.test(menu.version), menu.version);
  check("menu ⋯: grupa Plik + Pomoc; Zapisz jako wyszarzone bez dokumentu", menu.items && menu.saveAsDisabled, JSON.stringify(menu));
  await page.emulateMedia({ colorScheme: "light" });
  await until(page, () => document.documentElement.dataset.theme === "light");
  check("Systemowy: zmiana systemu na żywo", (await page.evaluate(() => document.documentElement.dataset.theme)) === "light");
  await page.click('#themeSeg [data-theme-pref="dark"]');
  await page.emulateMedia({ colorScheme: "light" });
  const dark = await page.evaluate(() => ({ t: document.documentElement.dataset.theme, k: localStorage.getItem("documents-workbench-theme") }));
  check("Ciemny: zapisany i niezależny od systemu", dark.t === "dark" && dark.k === "dark", JSON.stringify(dark));
  await page.click('#themeSeg [data-theme-pref="system"]');
  const sys = await page.evaluate(() => ({ t: document.documentElement.dataset.theme, k: localStorage.getItem("documents-workbench-theme") }));
  check("Systemowy: klucz usunięty, motyw z systemu", sys.t === "light" && sys.k === null, JSON.stringify(sys));
  await page.keyboard.press("Escape");

  // ── dymki ────────────────────────────────────────────────────────────────
  const toasts = await page.evaluate(async () => {
    document.querySelectorAll(".toast").forEach((x) => x.remove());
    toast("pierwszy", "info"); toast("drugi", "info"); toast("trzeci", "info");
    const merged = document.querySelectorAll(".toast.info").length;
    const text = document.querySelector(".toast.info .toast-msg").textContent;
    const err = toast("błąd", "error");
    let acted = 0;
    const act = toast("akcja", "success", { action: "Cofnij", onAction: () => { acted++; } });
    act.querySelector(".toast-action").click();
    err.querySelector(".toast-close").click();
    await new Promise((r) => setTimeout(r, 260));
    return { merged, text, role: err.getAttribute("role"), infoRole: document.querySelector(".toast.info")?.getAttribute("role"), acted, errGone: !err.isConnected, actGone: !act.isConnected };
  });
  check("dymki: trzy info pod rząd = jeden dymek z ostatnią treścią", toasts.merged === 1 && toasts.text === "trzeci", JSON.stringify(toasts));
  check("dymki: błąd role=alert, info role=status, ✕ zamyka", toasts.role === "alert" && toasts.infoRole === "status" && toasts.errGone, JSON.stringify(toasts));
  check("dymki: przycisk akcji woła onAction i zamyka dymek", toasts.acted === 1 && toasts.actGone, JSON.stringify(toasts));

  // ── stos dymków (jak Sonner): złożony — przedni na wierzchu, starsze wystają; najechanie rozkłada
  // bez nakładania i wstrzymuje znikanie; zjechanie składa ───────────────────────────────────────
  await page.evaluate(() => {
    document.querySelectorAll(".toast").forEach((x) => x.remove());
    toast("stos A", "warning", { duration: 60000 }); toast("stos B", "error", { duration: 60000 }); toast("stos C krótki", "warning", { duration: 2000 });
  });
  await page.waitForTimeout(800); // przejścia + jednorazowa podpowiedź
  const geo = () => page.evaluate(() => [...document.querySelectorAll(".toast:not(.out)")].reverse().map((el) => { const r = el.getBoundingClientRect(); return { t: el.textContent, top: Math.round(r.top), bottom: Math.round(r.bottom), behind: el.classList.contains("is-behind") }; }));
  let g = await geo();
  check("stos złożony: przedni bez is-behind, starsze schowane i wystają najwyżej ~25 px", g.length === 3 && !g[0].behind && g[1].behind && g[2].behind && g[0].top - g[2].top <= 25 && g[0].top - g[2].top > 0, JSON.stringify(g));
  await page.mouse.move(0, 0);
  const box = await page.locator(".toast:not(.out)").last().boundingBox();
  await page.mouse.move(box.x + box.width / 2, box.y + box.height / 2);
  await page.waitForTimeout(2200); // dłużej niż 2 s „stosu C” — rozłożony stos nie znika
  g = await geo();
  const apart = g.every((x, i) => i === 0 || x.bottom <= g[i - 1].top);
  check("najechanie: stos rozłożony, dymki się nie nakładają, krótki dymek nie zniknął", g.length === 3 && apart && g.every((x) => !x.behind), JSON.stringify(g));
  await page.mouse.move(5, 5);
  await page.waitForTimeout(500);
  g = await geo();
  check("zjechanie: stos znów złożony", g.length >= 2 && g.slice(1).every((x) => x.behind), JSON.stringify(g));
  // kursor stoi tam, gdzie wyskakują nowe dymki (np. po kliknięciu przycisku) — bez ruchu stos się
  // nie rozkłada i dymki znikają same (inaczej wisiałyby nad przyciskami bez końca)
  await page.evaluate(() => document.querySelectorAll(".toast").forEach((x) => x.remove()));
  await page.evaluate(() => toast("pod kursorem 1", "warning", { duration: 60000 }));
  await page.waitForTimeout(400);
  const under = await page.locator(".toast:not(.out)").last().boundingBox();
  await page.mouse.move(under.x + under.width / 2, under.y + under.height / 2);
  await page.evaluate(() => document.querySelectorAll(".toast").forEach((x) => x.remove()));
  await page.evaluate(() => { toast("pod kursorem 2", "warning", { duration: 700 }); toast("pod kursorem 3", "error", { duration: 700 }); });
  await page.waitForTimeout(1600);
  const left = await page.evaluate(() => document.querySelectorAll(".toast:not(.out)").length);
  check("dymki pod nieruchomym kursorem: stos się nie rozkłada, znikają same", left === 0, left);
  await page.mouse.move(5, 5);
  await page.evaluate(() => document.querySelectorAll(".toast").forEach((x) => x.remove()));

  // ── ekran startowy: zdjęcie ──────────────────────────────────────────────
  check("ekran startowy: przycisk „Zdjęcie dokumentu”", await page.evaluate(() => !!document.getElementById("emptyPhotoBtn")?.offsetParent));

  // ── Ctrl/⌘+/ — lista skrótów ─────────────────────────────────────────────
  await page.keyboard.press("Control+Slash");
  await until(page, () => !!document.querySelector("#shortcutsDialog[open]"));
  const sc = await page.evaluate(() => ({
    open: !!document.querySelector("#shortcutsDialog[open]"),
    rows: document.querySelectorAll("#shortcutsDialog .shortcuts-row").length,
    ids: ["replace", "link", "comment", "footnote", "painterCopy", "saveAs", "open", "goToPage"].every((id) => document.querySelector(`#shortcutsDialog [data-shortcut-id="${id}"]`)),
  }));
  check("Ctrl/⌘+/: okno skrótów z rejestru (m.in. Ctrl+H, K, przypis, malarz)", sc.open && sc.rows >= 30 && sc.ids, JSON.stringify(sc));
  await page.keyboard.press("Escape");
  await until(page, () => !document.querySelector("#shortcutsDialog[open]"));
  check("Esc zamyka listę skrótów", await page.evaluate(() => !document.querySelector("#shortcutsDialog[open]")));

  // ── dokument ─────────────────────────────────────────────────────────────
  await openFile(page, HEADINGS, "Umowa-najmu.docx");

  // Czytanie: pisanie → podpowiedź „Edytuj”
  await page.locator(".docx-preview-host p").nth(2).click();
  await page.keyboard.type("x");
  await until(page, () => !!document.querySelector(".read-hint"));
  const hint = await page.evaluate(() => ({ shown: !!document.querySelector(".read-hint"), text: document.querySelector(".read-hint")?.textContent || "", ro: readOnlyMode }));
  check("Czytanie: pisanie pokazuje podpowiedź z „Edytuj” i skrótem", hint.shown && /Edytuj/.test(hint.text) && /E/.test(hint.text) && hint.ro, JSON.stringify(hint));
  await page.click(".read-hint-btn");
  await until(page, () => !readOnlyMode && !document.querySelector(".read-hint"));
  const afterHint = await page.evaluate(() => ({ ro: readOnlyMode, hint: !!document.querySelector(".read-hint"), mode: JSON.parse(localStorage.getItem("dwb-read-mode-v1") || "{}") }));
  check("„Edytuj” przełącza na Edycję i zapamiętuje tryb", !afterHint.ro && !afterHint.hint && afterHint.mode.desktop === "edit", JSON.stringify(afterHint));

  // pasek stanu: słowa zaznaczenia (prawdziwe zaznaczenie myszą — dwuklik w słowo)
  await page.locator(".docx-preview-host p").filter({ hasText: /\S+\s+\S+\s+\S+/ }).first().dblclick({ position: { x: 12, y: 6 } });
  await until(page, () => / z /.test(document.getElementById("statusWords").textContent));
  const words = await page.evaluate(() => document.getElementById("statusWords").textContent);
  check("pasek stanu: „N z M wyrazów” przy zaznaczeniu", /^\d+ z [\d\s  ]+ wyrazów$/.test(words), words);
  await page.evaluate(() => getSelection().removeAllRanges());

  // strona X z Y
  await until(page, () => !document.getElementById("statusPage").hidden);
  const pg = await page.evaluate(() => document.getElementById("statusPage").textContent);
  check("pasek stanu: „Str. X/Y” w Widoku desktopowym", /^Str\. \d+\/\d+$/.test(pg), pg);

  // Ctrl/⌘+H — panel zamiany, kursor w „Zamień na”
  await page.fill("#searchQuery", "Najemca");
  await page.locator(".docx-preview-host p").first().click();
  await page.keyboard.press("Control+KeyH");
  await until(page, () => document.activeElement?.id === "frReplace");
  const h = await page.evaluate(() => ({ open: document.getElementById("panel-search").open, focus: document.activeElement?.id }));
  check("Ctrl/⌘+H: Znajdź i zamień, kursor w „Zamień na”", h.open && h.focus === "frReplace", JSON.stringify(h));

  // Zamień wszystkie: bez pytania, „Cofnij” w dymku cofa
  await page.fill("#frReplace", "NAJEMCA-X");
  const before = await page.evaluate(() => document.querySelector(".docx-preview-host").textContent.includes("NAJEMCA-X"));
  await page.evaluate(() => document.querySelectorAll(".toast").forEach((x) => x.remove()));
  await page.click("#frReplaceAllBtn");
  await until(page, () => !!document.querySelector(".toast .toast-action"), null, 8000);
  const replaced = await page.evaluate(() => ({ has: document.querySelector(".docx-preview-host").textContent.includes("NAJEMCA-X"), dialog: !!document.querySelector("dialog.app-dialog[open]") }));
  check("Zamień wszystkie: od razu, bez okna, dymek z „Cofnij”", !before && replaced.has && !replaced.dialog, JSON.stringify(replaced));
  await page.click(".toast .toast-action");
  await until(page, () => !document.querySelector(".docx-preview-host").textContent.includes("NAJEMCA-X"), null, 8000);
  check("„Cofnij” w dymku cofa zamianę", await page.evaluate(() => !document.querySelector(".docx-preview-host").textContent.includes("NAJEMCA-X")));

  // zamykanie z niezapisanymi zmianami: Zapisz / Nie zapisuj / Anuluj
  await until(page, () => !dwbUndo.canUndo() && document.getElementById("loadingOverlay").classList.contains("hidden"), null, 8000); // Cofnij skończone
  await page.waitForTimeout(300);
  await page.evaluate(() => setDirtyState(true));
  await page.evaluate(() => { requestCloseDocument(); });
  await until(page, () => !!document.querySelector("dialog.app-dialog[open]"));
  const dlg = await page.evaluate(() => [...document.querySelectorAll("dialog.app-dialog[open] .app-dialog-actions button")].map((b) => b.textContent));
  check("zamykanie: okno Zapisz / Nie zapisuj / Anuluj (w tej kolejności)", dlg.join("|") === "Zapisz|Nie zapisuj|Anuluj", dlg.join("|"));
  await page.keyboard.press("Escape");
  await until(page, () => !document.querySelector("dialog.app-dialog[open]"));
  check("Esc = Anuluj: dokument zostaje", await page.evaluate(() => !!originalFileBytes && !document.querySelector("dialog.app-dialog[open]")));
  await page.evaluate(() => { requestCloseDocument(); });
  await until(page, () => !!document.querySelector("dialog.app-dialog[open]"));
  await page.click("dialog.app-dialog[open] .app-dialog-actions button:nth-child(2)");
  await until(page, () => !originalFileBytes);
  check("„Nie zapisuj” zamyka dokument", await page.evaluate(() => !originalFileBytes));

  // ostatnio otwierane + powrót do miejsca
  await until(page, () => !!document.querySelector("#recentFiles .recent-open"));
  const rec = await page.evaluate(() => [...document.querySelectorAll("#recentFiles .recent-name")].map((x) => x.textContent));
  check("ekran startowy: „Ostatnio otwierane” z zamkniętym plikiem", rec.includes("Umowa-najmu.docx"), JSON.stringify(rec));
  await openFile(page, PRZEWODNIK, "Przewodnik-test.docx");
  await page.evaluate(() => {
    const ps = docBodyParagraphs(docCanvasEl);
    ps[Math.min(40, ps.length - 1)].scrollIntoView({ block: "start" });
    dwbComfort.rememberPlace();
  });
  await page.evaluate(() => { setDirtyState(false); requestCloseDocument(); });
  await until(page, () => !originalFileBytes);
  await until(page, () => [...document.querySelectorAll("#recentFiles .recent-name")].some((x) => x.textContent === "Przewodnik-test.docx"));
  await page.evaluate(() => document.querySelectorAll(".toast").forEach((x) => x.remove()));
  await page.evaluate(() => [...document.querySelectorAll("#recentFiles .recent-open")].find((b) => /Przewodnik-test/.test(b.textContent)).click());
  await page.waitForFunction(() => !!originalFileBytes && currentFileName === "Przewodnik-test.docx", null, { timeout: 30000 });
  await until(page, () => [...document.querySelectorAll(".toast")].some((x) => /skończyłeś/.test(x.textContent)), null, 6000);
  const resume = await page.evaluate(() => [...document.querySelectorAll(".toast")].some((x) => /skończyłeś/.test(x.textContent) && x.querySelector(".toast-action")));
  check("otwarcie z listy + dymek „wrócić do miejsca…” z „Przejdź”", resume);
  if (resume) {
    const saved = await page.evaluate(() => JSON.parse(localStorage.getItem("dwb-resume-v1") || "[]").find((x) => x.id.startsWith("Przewodnik-test.docx|"))?.index);
    await page.evaluate(() => [...document.querySelectorAll(".toast")].find((x) => /skończyłeś/.test(x.textContent)).querySelector(".toast-action").click());
    await page.waitForTimeout(1500);
    const now = await page.evaluate(() => captureDocScrollAnchor()?.index);
    check("„Przejdź” przewija do zapamiętanego akapitu", saved > 3 && Math.abs(now - saved) <= 1, `${saved} → ${now}`);
  }

  // ── audyt v1.01.53: A11y, ciemne kolory, podgląd wydruku, beforeunload ────
  const a11yUi = await page.evaluate(() => {
    const h1 = document.querySelector("h1#heroTitle");
    setLanguage("en");
    const enPanel = document.getElementById("toolsPanel")?.getAttribute("aria-label") || "";
    const enBold = document.getElementById("fmtBold")?.getAttribute("aria-label") || "";
    setLanguage("pl");
    const plPanel = document.getElementById("toolsPanel")?.getAttribute("aria-label") || "";
    const plBold = document.getElementById("fmtBold")?.getAttribute("aria-label") || "";
    // kontrast ciemnych tokenów semantycznych i --ctx na --surface (WCAG AA >= 4.5:1)
    const prevTheme = document.documentElement.getAttribute("data-theme");
    document.documentElement.setAttribute("data-theme", "dark");
    const cs = getComputedStyle(document.documentElement);
    const parseHex = (h) => {
      const m = h.trim().match(/^#([0-9a-f]{6})$/i);
      if (!m) return null;
      const n = parseInt(m[1], 16);
      return [(n >> 16) & 255, (n >> 8) & 255, n & 255];
    };
    const lum = ([r, g, b]) => [r, g, b].map((c) => { const s = c / 255; return s <= 0.03928 ? s / 12.92 : ((s + 0.055) / 1.055) ** 2.4; }).reduce((a, v, i) => a + v * [0.2126, 0.7152, 0.0722][i], 0);
    const cr = (c1, c2) => { const a = parseHex(c1), b = parseHex(c2); if (!a || !b) return 0; const l1 = lum(a), l2 = lum(b); return (Math.max(l1, l2) + 0.05) / (Math.min(l1, l2) + 0.05); };
    const bg = cs.getPropertyValue("--surface");
    const ratios = {
      success: cr(cs.getPropertyValue("--success"), bg),
      warning: cr(cs.getPropertyValue("--warning"), bg),
      danger: cr(cs.getPropertyValue("--danger"), bg),
      ctx: cr(cs.getPropertyValue("--ctx"), bg),
    };
    if (prevTheme) document.documentElement.setAttribute("data-theme", prevTheme);
    else document.documentElement.removeAttribute("data-theme");
    return { hasH1: !!h1, enPanel, enBold, plPanel, plBold, ratios };
  });
  check("semantyczny nagłówek h1#heroTitle i tłumaczone aria-label (PL/EN)",
    a11yUi.hasH1 && a11yUi.enPanel !== a11yUi.plPanel && a11yUi.enBold !== a11yUi.plBold, JSON.stringify(a11yUi));
  check("ciemny motyw: --success, --warning, --danger i --ctx >= 4.5:1",
    Object.values(a11yUi.ratios).every((r) => r >= 4.5), JSON.stringify(a11yUi.ratios));

  // Podgląd wydruku: .app inert + blokada nawigacji z linku WWW
  await page.evaluate(() => document.getElementById("printPreviewMenuItem").click());
  await until(page, () => !!document.querySelector(".pp-overlay .pp-pages"), null, 15000);
  const ppCheck = await page.evaluate(() => {
    const appInert = !!document.querySelector(".app")?.inert;
    const ov = document.querySelector(".pp-overlay");
    const a = document.createElement("a");
    a.href = "https://example.com";
    a.textContent = "link";
    ov.appendChild(a);
    const ev = new MouseEvent("click", { bubbles: true, cancelable: true });
    const notCanceled = a.dispatchEvent(ev);
    a.remove();
    return { appInert, linkBlocked: !notCanceled };
  });
  await page.keyboard.press("Escape");
  await until(page, () => !document.querySelector(".pp-overlay"));
  const appAfterPp = await page.evaluate(() => !!document.querySelector(".app")?.inert);
  check("podgląd wydruku: tło inert, klik w link zablokowany, Esc przywraca tło",
    ppCheck.appInert && ppCheck.linkBlocked && !appAfterPp, JSON.stringify({ ...ppCheck, appAfterPp }));

  // beforeunload ostrzega, gdy niezapisana jest karta w tle (aktywna czysta)
  const bgUnload = await page.evaluate(() => {
    const orig = dwbOpenDocs.list;
    const prevDirty = hasUnsavedChanges;
    hasUnsavedChanges = false;
    dwbOpenDocs.list = () => [{ id: "1", name: "a.docx", dirty: false, active: true }, { id: "2", name: "b.docx", dirty: true, active: false }];
    const ev = new Event("beforeunload", { cancelable: true });
    window.dispatchEvent(ev);
    dwbOpenDocs.list = orig;
    hasUnsavedChanges = prevDirty;
    return ev.defaultPrevented;
  });
  check("beforeunload ostrzega przy niezapisanej karcie w tle", bgUnload);

  check("żadnych systemowych confirm()/prompt()/alert()", natives.length === 0, natives.join(" | "));
  check("bez błędów w konsoli", errors.length === 0, errors.slice(0, 3).join(" | "));
  await context.close();

  // ── telefon: uchwyt panelu nie zasłania tekstu ────────────────────────────
  const ph = await newPage(browser, { viewport: { width: 390, height: 844 }, hasTouch: true, isMobile: ENGINE === "chromium", deviceScaleFactor: 2 });
  await openFile(ph.page, HEADINGS, "Umowa-najmu.docx");
  const handle = await ph.page.evaluate(() => getComputedStyle(document.getElementById("panelHandle")).display);
  check("telefon z dokumentem: zamknięty uchwyt panelu schowany (nie zasłania liter)", handle === "none", handle);
  // dymek palcem (telefon: u góry ekranu → w górę = zamknij, krótko = wraca, w dół = opór i zostaje)
  const swipe = await ph.page.evaluate(async () => {
    const wait = (ms) => new Promise((r) => setTimeout(r, ms));
    const drag = async (el, steps, msPerStep) => {
      const r = el.getBoundingClientRect(), x = r.left + 20, y = r.top + 10, o = { pointerId: 7, pointerType: "touch", bubbles: true, clientX: x };
      el.dispatchEvent(new PointerEvent("pointerdown", { ...o, clientY: y }));
      for (const dy of steps) { await wait(msPerStep); el.dispatchEvent(new PointerEvent("pointermove", { ...o, clientY: y + dy })); }
      el.dispatchEvent(new PointerEvent("pointerup", { ...o, clientY: y + steps[steps.length - 1] }));
    };
    document.querySelectorAll(".toast").forEach((x) => x.remove());
    const far = toast("w górę", "warning"); await wait(300);
    await drag(far, [-10, -30, -60], 16); await wait(260);
    const slow = toast("krótko", "error"); await wait(300);
    await drag(slow, [-8, -12, -16], 120); await wait(260);
    const back = { alive: slow.isConnected, transform: slow.style.transform };
    const down = toast("w dół", "error"); await wait(300);
    await drag(down, [20, 60], 16); await wait(260);
    const downAlive = down.isConnected;
    let acted = 0;
    const act = toast("akcja", "success", { action: "Cofnij", onAction: () => { acted++; } });
    act.querySelector(".toast-action").click();
    return { farGone: !far.isConnected, back, downAlive, acted };
  });
  check("telefon: dymek machnięty w górę znika", swipe.farGone, JSON.stringify(swipe));
  check("telefon: dymek przesunięty o kawałek wraca na miejsce", swipe.back.alive && swipe.back.transform === "", JSON.stringify(swipe));
  check("telefon: dymek pchnięty w dół zostaje", swipe.downAlive, JSON.stringify(swipe));
  check("telefon: stuknięcie w „Cofnij” w dymku dalej działa", swipe.acted === 1, JSON.stringify(swipe));
  check("telefon: bez błędów w konsoli", ph.errors.length === 0, ph.errors.slice(0, 3).join(" | "));
  await ph.context.close();
  await browser.close();

  const failed = results.filter((r) => !r.ok);
  for (const r of results) console.log(`${r.ok ? "✅" : "❌"} ${r.name}${r.ok ? "" : ` — ${r.detail || ""}`}`);
  console.log(`\n[${ENGINE}] ${results.length - failed.length}/${results.length} OK`);
  process.exit(failed.length ? 1 : 0);
}

main().catch((e) => {
  for (const r of results) console.log(`${r.ok ? "✅" : "❌"} ${r.name}${r.ok ? "" : ` — ${r.detail || ""}`}`);
  console.error(e);
  process.exit(1);
});
