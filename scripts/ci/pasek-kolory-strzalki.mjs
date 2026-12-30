// Pasek narzędzi: paleta „A” koloruje tylko litery, zakreślacz ma kolory Worda (ekran, plik, ponowne otwarcie), pasek telefonu
// nie buduje się od nowa przy zaznaczaniu, strzałki przełączają się jednym stuknięciem, a przyciski nie zabierają kursora z tekstu.
// Najwyżej jedna otwarta nakładka, a jej przycisk ma aria-expanded; Klasyczna bez dubli; „Tylko karty” zwijają się po poleceniu.
// Chromium i WebKit; ENGINE=webkit puszcza jeden, PART=<nazwa z PARTS na dole> jedną część, SHOTS=<folder> zapisuje zrzuty.
import { spawn } from "node:child_process";
import path from "node:path";
import { fileURLToPath } from "node:url";
import JSZip from "jszip";
import pw from "playwright";
import "../evaluate-reply.cjs";

const APP_URL = process.env.APP_URL || "http://127.0.0.1:7823/";
const PHONE = { viewport: { width: 390, height: 844 }, screen: { width: 390, height: 844 }, hasTouch: true, isMobile: true, deviceScaleFactor: 2 };
const IPAD = { viewport: { width: 820, height: 1180 }, screen: { width: 820, height: 1180 }, hasTouch: true, isMobile: true };
const PC = { viewport: { width: 1440, height: 900 } };
// kolory wyróżnienia z Worda (ST_HighlightColor), niezależnie od tabeli w aplikacji
const WORD = {
  yellow: "FFFF00", green: "00FF00", cyan: "00FFFF", magenta: "FF00FF", blue: "0000FF", red: "FF0000", darkBlue: "000080", darkCyan: "008080",
  darkGreen: "008000", darkMagenta: "800080", darkRed: "800000", darkGray: "808080", lightGray: "C0C0C0", black: "000000", darkYellow: "808000", white: "FFFFFF",
};
const PALETTE = Object.keys(WORD).slice(0, 14); // w palecie bez darkYellow i white (te bywają w plikach)
const rgb = (hex) => `rgb(${hex.replace("#", "").match(/../g).map((h) => parseInt(h, 16)).join(", ")})`;
const CLEAR = "rgba(0, 0, 0, 0)";
let failed = 0;
let label = "";
const check = (name, ok, info) => { if (!ok) failed++; console.log(`${ok ? "OK  " : "FAIL"} [${label}] ${name}${ok ? "" : ` ${JSON.stringify(info)}`}`); };
const shot = (page, name) => (process.env.SHOTS ? page.screenshot({ path: path.join(process.env.SHOTS, `${label}-${name}.png`) }) : null);

async function open(browser, device, text = "Ala ma kota", sample = "") {
  const context = await browser.newContext({ serviceWorkers: "block", locale: "pl-PL", ...device });
  await context.addInitScript(() => { sessionStorage.setItem("introPlayed", "true"); window.__dwbAutoDialog = "accept"; });
  const page = await context.newPage();
  page.on("pageerror", (e) => check("bez błędów JavaScriptu", false, e.message));
  await page.goto(APP_URL + (sample && `?sample=${sample}`), { waitUntil: "load" });
  await page.evaluate(() => document.getElementById("heroSplash")?.remove());
  if (sample) { // przykład otwiera się do czytania
    await page.waitForSelector(".docx-preview-host p");
    await idle(page);
    await page.evaluate(() => appFrame.setReadOnly(false));
    await page.waitForSelector(".docx-edit-root .docx-editable-p");
    await idle(page);
    return page;
  }
  await page.evaluate(() => composeUi.createNew("blank"));
  await page.waitForSelector(".docx-preview-host p.docx-editable-p");
  await idle(page);
  await page.evaluate(() => focusParagraphAtOffset(0, 0));
  await page.keyboard.type(text);
  await idle(page);
  return page;
}
const idle = (page) => page.waitForFunction(() => document.getElementById("loadingOverlay")?.classList.contains("hidden") && !inlineLocksPending).then(() => page.waitForTimeout(150));
const select = (page, a, z) => page.evaluate(([a, z]) => {
  const p = collectPreviewParagraphElements(document.querySelector(".docx-preview-host"))[0];
  p.focus();
  const r = formDomRange(p, a, z);
  getSelection().removeAllRanges();
  getSelection().addRange(r);
}, [a, z]);
// wygląd pierwszego znaku zaznaczenia; tło z najbliższego fragmentu, który je ma (akapit z kursorem ma własny lekki odcień, więc się nie liczy)
const look = (page) => page.evaluate(() => {
  const p = collectPreviewParagraphElements(document.querySelector(".docx-preview-host"))[0];
  const at = formDomRange(p, 4, 6);
  let n = at.startContainer;
  if (n.nodeType === 3 && at.startOffset === n.length) { const w = document.createTreeWalker(p, NodeFilter.SHOW_TEXT); w.currentNode = n; n = w.nextNode() || n; }
  const el = n.nodeType === 1 ? n : n.parentElement;
  let bg = "rgba(0, 0, 0, 0)";
  for (let e = el; e && e !== p; e = e.parentElement) { const b = getComputedStyle(e).backgroundColor; if (b !== "rgba(0, 0, 0, 0)") { bg = b; break; } }
  return { color: getComputedStyle(el).color, bg, sel: getSelection().toString() };
});
// zaznaczenie wraca chwilę po przerysowaniu akapitu: do 3 s czekamy na stan końcowy, trwały błąd i tak wyjdzie
async function settled(page, ok, read = () => look(page)) {
  let got = await read();
  for (let i = 0; i < 30 && !ok(got); i++) { await page.waitForTimeout(100); got = await read(); }
  return got;
}
const textOf = (page) => page.evaluate(() => collectPreviewParagraphElements(document.querySelector(".docx-preview-host"))[0].textContent);
async function savedXml(page) {
  const b64 = await page.evaluate(async () => { const bytes = await buildDocumentForSave(); let s = ""; bytes.forEach((x) => { s += String.fromCharCode(x); }); return btoa(s); });
  const zip = await JSZip.loadAsync(Buffer.from(b64, "base64"));
  return { zip, xml: await zip.file("word/document.xml").async("string") };
}

async function colors(browser) {
  const page = await open(browser, PC);
  const arrow = "#fmtColorBtn", hlArrow = '#ribbon .rb-panel:not(.rb-cl) [data-rb-act="highlightMenu"]', hlBtn = '#ribbon .rb-panel:not(.rb-cl) [data-rb-act="highlight"]';
  await select(page, 4, 6);
  await page.click(arrow);
  const menu = await page.evaluate(() => ({ hl: document.querySelectorAll(".compose-pop :is(.color-grid-hl, .is-none)").length, n: document.querySelectorAll(".compose-pop .color-swatch").length, label: document.getElementById("fmtColorBtn").getAttribute("aria-label") }));
  check("paleta „A” ma 70 kolorów i żadnego zakreślacza", menu.hl === 0 && menu.n === 70 && menu.label === "Kolor czcionki", menu);
  await shot(page, "paleta-A");
  await page.keyboard.press("Escape");
  const bad = [];
  for (let i = 0; i < 70; i++) {
    await select(page, 4, 6);
    await page.click(arrow);
    const sw = page.locator(".compose-pop .color-swatch").nth(i);
    const want = rgb(await sw.evaluate((el) => el.style.getPropertyValue("--sw")));
    await sw.click();
    await idle(page);
    const ok = (g) => g.color === want && g.bg === CLEAR && g.sel === "ma";
    const got = await settled(page, ok);
    if (!ok(got)) bad.push({ i, want, got });
  }
  check("każdy z 70 kafelków zmienia litery, bez tła, zaznaczenie zostaje", !bad.length, bad.slice(0, 5));
  await page.click(arrow);
  await page.locator(".compose-pop input[type=color]").evaluate((el) => { /** @type {HTMLInputElement} */ (el).value = "#123456"; el.dispatchEvent(new Event("change", { bubbles: true })); });
  await idle(page);
  let got = await settled(page, (g) => g.sel === "ma" && g.color === rgb("123456"));
  check("„Więcej kolorów” zmienia litery, bez tła", got.color === rgb("123456") && got.bg === CLEAR && got.sel === "ma", got);
  await page.click(arrow);
  await page.click(".compose-pop .color-auto");
  await idle(page);
  got = await settled(page, (g) => g.sel === "ma" && g.color === "rgb(0, 0, 0)");
  check("„Automatyczny” wraca do czarnego, bez tła", got.color === "rgb(0, 0, 0)" && got.bg === CLEAR && got.sel === "ma", got);

  bad.length = 0;
  for (let i = 0; i < PALETTE.length; i++) {
    await select(page, 4, 6);
    await page.click(hlArrow);
    const sw = page.locator(".compose-pop-hl .color-grid-hl .color-swatch").nth(i);
    const tile = await sw.evaluate((el) => getComputedStyle(el).backgroundColor);
    await sw.click();
    await idle(page);
    const want = rgb(WORD[PALETTE[i]]);
    const ok = (n) => n.bg === want && n.color === "rgb(0, 0, 0)" && n.on === "true" && n.bar === want && n.sel === "ma";
    const now = await settled(page, ok, async () => ({ ...(await look(page)), ...(await page.locator(hlBtn).evaluate((b) => ({ on: b.getAttribute("aria-pressed"), bar: getComputedStyle(b.querySelector(".rb-hl-bar")).backgroundColor }))) }));
    if (tile !== want || !ok(now)) bad.push({ name: PALETTE[i], want, tile, now });
  }
  check("każdy z 14 zakreślaczy ma kolor Worda (kafelek, tekst, pasek przycisku), litery bez zmian", !bad.length, bad.slice(0, 5));
  await page.click(hlArrow);
  await page.click(".compose-pop-hl .hl-none");
  await idle(page);
  got = await look(page);
  check("„Bez wyróżnienia” zdejmuje tło", got.bg === CLEAR && (await page.getAttribute(hlBtn, "aria-pressed")) === "false", got);
  await page.context().close();
}

// plik: nazwa Worda w w:highlight, ten sam kolor po otwarciu i po edycji; cieniowanie w kolorze zakreślacza zostaje cieniowaniem
async function file(browser) {
  const names = Object.keys(WORD);
  const text = names.map((n) => `<${n}>`).join("");
  const page = await open(browser, PC, text);
  for (const n of names) {
    const a = text.indexOf(`<${n}>`);
    await select(page, a, a + n.length + 2);
    await page.evaluate((n) => composeUi.applyColor("highlight", n), n);
    await idle(page);
  }
  // Word dzieli tekst na fragmenty; nazwy z pliku: [wartość w:highlight, tekst fragmentu]
  const runs = (xml) => [...xml.matchAll(/<w:r>.*?<\/w:r>|<w:r .*?<\/w:r>/gs)].map(([r]) => [/<w:highlight w:val="([^"]*)"/.exec(r)?.[1] || "", /<w:shd [^>]*w:fill="([^"]*)"/.exec(r)?.[1] || "", [...r.matchAll(/<w:t[^>]*>([^<]*)</g)].map((m) => m[1]).join("").replace(/&lt;|&gt;/g, "")]).filter((r) => r[2]);
  const right = (xml) => names.every((n) => runs(xml).some(([h, s, t]) => h === n && !s && t === n)) && !/<w:highlight w:val="(?!(?:black|blue|cyan|dark\w+|green|lightGray|magenta|red|white|yellow)")/.test(xml);
  const first = await savedXml(page);
  check("zapis: każdy zakreślacz pod nazwą Worda", right(first.xml), runs(first.xml));
  // do zapisanego pliku dochodzi fragment z cieniowaniem #00FF00
  first.zip.file("word/document.xml", first.xml.replace("</w:p>", '<w:r><w:rPr><w:shd w:val="clear" w:color="auto" w:fill="00FF00"/></w:rPr><w:t>cien</w:t></w:r></w:p>'));
  await page.locator("#fileInput").setInputFiles({ name: "kolory.docx", mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document", buffer: await first.zip.generateAsync({ type: "nodebuffer" }) });
  await page.waitForFunction(() => document.querySelector(".docx-preview-host")?.textContent.includes("cien"));
  await idle(page);
  const shown = () => page.evaluate((names) => {
    const w = document.createTreeWalker(document.querySelector(".docx-preview-host"), NodeFilter.SHOW_TEXT);
    const out = {};
    for (let n = w.nextNode(); n; n = w.nextNode()) {
      const name = n.data.replace(/[<>]/g, "");
      if (!names.includes(name)) continue;
      for (let e = n.parentElement; e && e.localName !== "p"; e = e.parentElement) {
        out[name] = getComputedStyle(e).backgroundColor;
        if (out[name] !== "rgba(0, 0, 0, 0)") break;
      }
    }
    return out;
  }, [...names, "cien"]);
  const wrong = (s) => names.filter((n) => s[n] !== rgb(WORD[n])).concat(s.cien === rgb("00FF00") ? [] : ["cien"]);
  let s = await shown();
  check("po otwarciu te same kolory, także darkYellow", !wrong(s).length, s);
  await shot(page, "zakreslacze-po-otwarciu");
  await page.evaluate(() => appFrame.setReadOnly(false));
  await page.waitForSelector(".docx-edit-root .docx-editable-p");
  await idle(page);
  await page.evaluate(() => focusParagraphAtOffset(0, 0));
  await page.keyboard.type("Z ");
  await select(page, 2, 10); // „<yellow>”: fragment dzieli się na dwa
  await page.evaluate(() => document.getElementById("fmtBold").click());
  await idle(page);
  s = await shown();
  const second = (await savedXml(page)).xml;
  check("edycja po otwarciu: kolory i nazwy bez zmian", right(second) && wrong(s).length === 0, { runs: runs(second), s });
  check("cieniowanie #00FF00 zostaje cieniowaniem", runs(second).some(([h, sh, t]) => !h && sh === "00FF00" && t === "cien"), runs(second));
  await page.context().close();
}

// schowek: inne programy dostają sam kolor (bez var()), a wklejenie w aplikacji zachowuje nazwę zakreślacza Worda
async function clipboard(browser) {
  for (const type of ["copy", "cut"]) {
    const page = await open(browser, PC);
    await select(page, 4, 6);
    await page.evaluate(() => composeUi.applyColor("highlight", "green"));
    await idle(page);
    await select(page, 4, 6);
    const html = await page.evaluate((type) => {
      const dt = window.__dt = new DataTransfer();
      document.activeElement.dispatchEvent(new ClipboardEvent(type, { clipboardData: dt, bubbles: true, cancelable: true }));
      return dt.getData("text/html");
    }, type);
    await idle(page);
    check(`${type}: text/html ma sam kolor zakreślacza, bez var()`, /background-color:\s*#00FF00/i.test(html) && !html.includes("var("), html);
    await page.evaluate(() => {
      const p = collectPreviewParagraphElements(document.querySelector(".docx-preview-host"))[0];
      focusParagraphAtOffset(0, p.textContent.length);
      document.activeElement.dispatchEvent(new ClipboardEvent("paste", { clipboardData: window.__dt, bubbles: true, cancelable: true }));
    });
    await idle(page);
    const { xml } = await savedXml(page);
    const n = (xml.match(/<w:highlight w:val="green"\/>/g) || []).length;
    check(`${type}: wklejenie w aplikacji zapisuje w:highlight`, n === (type === "copy" ? 2 : 1) && !/<w:shd /.test(xml), { n, xml: xml.slice(xml.indexOf("<w:p>"), xml.indexOf("<w:sectPr")) });
    await page.context().close();
  }
}

// wpis w polu panelu Formularze zapisuje się przy utracie fokusu: Cofnij ma cofnąć ten wpis, a nie wcześniejsze pisanie
async function panelField(browser) {
  for (const [device, name, undo] of [[PC, "komputer", "#undoBtn"], [PHONE, "telefon", "#phUndoBtn"]]) {
    const page = await open(browser, device, "", "forms-sample");
    await page.evaluate(() => focusParagraphAtOffset(0, 0));
    await page.keyboard.type("WAZNE ");
    await idle(page);
    await page.evaluate(async () => { setSidebarOpen(true); document.getElementById("panel-forms").open = true; await ensureLazyFeature("forms"); renderFormsPanel(); });
    await page.locator("#ff-s9").focus();
    await page.locator("#ff-s9").selectText();
    await page.keyboard.type("Jan");
    const state = () => page.evaluate(() => ({ kept: document.querySelector(".docx-preview-host").textContent.includes("WAZNE"), jan: formScan.fields.find((f) => f.key === "s9")?.value, redo: dwbUndo.canRedo() }));
    // na telefonie panel zasłania górny pasek, więc klik bez myszy (nie zabiera fokusu z pola, jak preventDefault na przycisku)
    // .click() z JS na wyłączonym przycisku po cichu nie robi nic (page.click czeka, aż będzie aktywny), więc na telefonie czekamy tak samo
    const press = async (sel) => {
      if (name === "komputer") return page.click(sel);
      await settled(page, Boolean, () => page.evaluate((sel) => !document.querySelector(sel).disabled, sel));
      await page.evaluate((sel) => document.querySelector(sel).click(), sel);
    };
    // do komunikatu błędu: czy przyciski były aktywne i co było w historii przed Cofnij
    const before = await page.evaluate((sel) => ({ off: [sel, "#undoBtn"].map((s) => document.querySelector(s).disabled), history: dwbUndo._debug(), focus: document.activeElement?.id }), undo);
    await press(undo);
    await page.evaluate(() => dwbUndo.idle());
    await idle(page);
    let st = await settled(page, (s) => s.kept && s.jan !== "Jan" && s.redo, state);
    check(`${name}: Cofnij z polem Formularzy cofa wpis w polu, tekst zostaje, Ponów aktywne`, st.kept && st.jan !== "Jan" && st.redo, { ...st, before, history: await page.evaluate(() => dwbUndo._debug()) });
    await press("#redoBtn");
    await page.evaluate(() => dwbUndo.idle());
    await idle(page);
    st = await settled(page, (s) => s.kept && s.jan === "Jan", state);
    check(`${name}: Ponów przywraca wpis w polu`, st.kept && st.jan === "Jan", st);
    await page.context().close();
  }
}

async function focus(browser) {
  const page = await open(browser, PC);
  const types = async (name, sel) => {
    const before = await textOf(page);
    await page.click(sel);
    await page.waitForTimeout(250);
    await idle(page);
    const mid = await textOf(page);
    await page.keyboard.type(" x");
    await idle(page);
    const after = await textOf(page);
    // zaznaczenie (gdy było) pisanie zastępuje, więc liczy się wpisany tekst, a nie długość
    check(`po kliknięciu ${name} pisanie trafia do tekstu`, after !== mid && / x/.test(after.replaceAll("\u00a0", " ")), { before, mid, after, active: await page.evaluate(() => document.activeElement?.id || document.activeElement?.className) });
  };
  // kreska przed ▾: przy każdej strzałce, w jej przycisku (punktory siedzą w gnieździe display: contents)
  const lines = await page.evaluate(() => ["#fmtListBtn", "#fmtColorBtn", '#ribbon .rb-panel:not(.rb-cl) [data-rb-act="highlightMenu"]'].map((sel) => {
    const b = document.querySelector(sel), st = getComputedStyle(b, "::before");
    return { sel, ok: st.content === '""' && st.width === "1px" && st.position === "absolute" && getComputedStyle(b).position !== "static" };
  }));
  const stray = await page.evaluate(() => [...document.querySelectorAll("#ribbon .rb-slot")].filter((s) => getComputedStyle(s, "::before").content !== "none").length);
  check("przyciski dzielone: kreska przed ▾, także przy punktorach", lines.every((l) => l.ok) && !stray, { lines, stray });
  await shot(page, "uproszczona");
  await page.evaluate(() => focusParagraphAtOffset(0, 3));
  await types("¶", "#formatMarksBtn");
  await types("Cofnij", "#undoBtn");
  await page.click("#undoBtn");
  await idle(page);
  await types("Ponów", "#redoBtn");
  await page.evaluate(() => dwbRibbon.setLayout?.("classic"));
  if (!(await page.evaluate(() => document.body.classList.contains("rb-classic")))) check("wstążka Klasyczna się włącza", false);
  await select(page, 0, 2);
  const want = await page.evaluate(() => getSelection().toString());
  const now = () => page.evaluate(() => ({ sel: getSelection().toString(), inDoc: !!document.activeElement?.closest(".docx-edit-root, .docx-editable-p"), sample: document.querySelector(".ff-sample")?.textContent }));
  await page.click(".rb-cl-lbl");
  await page.waitForTimeout(200);
  let st = await now();
  check("klik etykiety Klasycznej zostawia zaznaczenie i kursor w tekście", st.sel === want && st.inDoc, { want, st });
  await page.keyboard.press("Escape"); // koniec Malarza
  // okno czcionki ma pola, więc samo bierze fokus; dostaje zaznaczony tekst, a Esc oddaje kursor dokumentowi
  await select(page, 0, 2);
  await page.click('.rb-launch[data-rb-act="fontForm"]');
  await page.waitForTimeout(200);
  st = await now();
  check("↘ grupy Czcionka otwiera okno dla zaznaczonego tekstu", !!st.sample && st.sample.trim() === want.trim(), { want, st });
  await page.keyboard.press("Escape");
  await page.waitForTimeout(200);
  st = await now();
  check("Esc po ↘ oddaje kursor dokumentowi", st.inDoc, st);
  await page.evaluate(() => focusParagraphAtOffset(0, 1));
  await types("etykiety Klasycznej", ".rb-cl-lbl");
  await page.keyboard.press("Escape");
  await shot(page, "klasyczna");
  await page.context().close();
}

const popKind = (page) => page.evaluate(() => { const all = document.querySelectorAll(".compose-pop"); return all.length === 1 ? (all[0].classList.contains("compose-pop-hl") ? "zakreślacz" : all[0].classList.contains("compose-pop-color") ? "kolor" : "inne") : `okienek: ${all.length}`; });
async function touch(browser) {
  let page = await open(browser, PHONE);
  const ph = (act) => `#phCmd .ph-strip [data-act="${act}"]`;
  await page.evaluate((sel) => { window.__btn = document.querySelector(sel); }, ph("menu:fmtColorBtn"));
  const same = () => page.evaluate(() => window.__btn.isConnected);
  await select(page, 0, 3);
  await page.waitForTimeout(200);
  await select(page, 4, 6);
  await page.waitForTimeout(200);
  check("telefon: zmiana zaznaczenia nie podmienia przycisków paska", await same());
  await page.locator(ph("menu:fmtHighlightBtn")).tap();
  check("telefon: zakreślacz otwarty jednym stuknięciem", (await popKind(page)) === "zakreślacz", await popKind(page));
  await page.waitForTimeout(200); // tło przycisku przechodzi płynnie
  const openBtn = await page.locator(ph("menu:fmtHighlightBtn")).evaluate((b) => ({ exp: b.getAttribute("aria-expanded"), bg: getComputedStyle(b).backgroundColor, off: getComputedStyle(document.querySelector('#phCmd .ph-strip [data-act="fontForm"]')).backgroundColor }));
  check("telefon: otwarty przycisk jest podświetlony", openBtn.exp === "true" && openBtn.bg !== openBtn.off, openBtn);
  await shot(page, "telefon-otwarte");
  await page.locator(ph("menu:fmtColorBtn")).tap();
  await page.waitForTimeout(200);
  check("telefon: jedno stuknięcie przełącza na kolor", (await popKind(page)) === "kolor", await popKind(page));
  await page.locator('.compose-pop .color-grid:not(.color-grid-theme) .color-swatch').nth(1).tap();
  await idle(page);
  await page.locator(ph("menu:fmtHighlightBtn")).tap();
  await page.locator(".compose-pop-hl .color-swatch").nth(1).tap();
  await idle(page);
  const readBars = () => page.evaluate(() => {
    const at = (act, bar) => { const b = document.querySelector(`#phCmd .ph-strip [data-act="${act}"]`), r = b.querySelector(bar).getBoundingClientRect(); return { bg: getComputedStyle(b.querySelector(bar)).backgroundColor, seen: r.width >= 12 && r.height >= 3, on: b.getAttribute("aria-pressed") }; };
    return { color: at("menu:fmtColorBtn", ".color-btn-bar"), hl: at("menu:fmtHighlightBtn", ".rb-hl-bar") };
  });
  // „wciśnięty” idzie za zaznaczeniem, a ono wraca chwilę po przerysowaniu akapitu
  const bars = await settled(page, (b) => b.hl.on === "true", readBars);
  const got = await look(page);
  check("telefon: litery czerwone na jaskrawej zieleni", got.color === rgb("FF0000") && got.bg === rgb("00FF00"), got);
  check("telefon: paski pod ikonami pokazują kolory, zakreślacz wciśnięty", bars.color.bg === rgb("FF0000") && bars.color.seen && bars.hl.bg === rgb("00FF00") && bars.hl.seen && bars.hl.on === "true", bars);
  check("telefon: kolorowanie nie podmienia przycisków paska", await same());
  await shot(page, "telefon-paski");
  // „Główne ▾” też jest przyciskiem menu: przy otwartej palecie jedno stuknięcie otwiera arkusz
  await page.locator(ph("menu:fmtColorBtn")).tap();
  await page.waitForTimeout(150);
  await page.locator("#phCmd .ph-tsw").tap();
  await page.waitForTimeout(250);
  const sheet = await page.evaluate(() => ({
    open: !document.querySelector("#phCmd .ph-sheet").hidden, pops: document.querySelectorAll(".compose-pop").length,
    bars: [...document.querySelectorAll("#phCmd .ph-item .ph-bar-ico > span")].map((b) => { const r = b.getBoundingClientRect(); return [getComputedStyle(b).display, Math.round(r.width), Math.round(r.height)].join(" "); }),
  }));
  check("telefon: z palety do arkusza „Główne” jednym stuknięciem", sheet.open && sheet.pops === 0, sheet);
  check("telefon: paski kolorów w arkuszu mają swój kształt", sheet.bars.length === 2 && sheet.bars.every((b) => b === "block 16 4"), sheet.bars);
  await page.locator("#phCmd .ph-item .ph-bar-ico").last().scrollIntoViewIfNeeded();
  await shot(page, "telefon-arkusz");
  await page.locator("#phCmd .ph-done").tap();
  await page.waitForTimeout(150);
  // stuknięcie w kartkę przy otwartym menu tylko je zamyka: zaznaczenie zostaje
  await page.locator(ph("menu:fmtColorBtn")).tap();
  await page.waitForTimeout(150);
  await page.evaluate(() => { window.__clicks = 0; document.getElementById("docCanvas")?.addEventListener("click", () => { window.__clicks++; }); });
  await page.touchscreen.tap(200, 230);
  await page.waitForTimeout(250);
  const after = await page.evaluate(() => ({ pops: document.querySelectorAll(".compose-pop").length, clicks: window.__clicks }));
  check("telefon: stuknięcie w kartkę tylko zamyka menu", after.pops === 0 && after.clicks === 0, after);
  await page.locator("#phModeBtn").tap();
  await page.waitForTimeout(150);
  await page.locator("#appMenuBtn").tap();
  await page.waitForTimeout(150);
  check("telefon: z menu trybu do ⋯ jednym stuknięciem", await page.evaluate(() => !document.getElementById("appMenu").hidden && !document.querySelector(".compose-pop")));
  await page.locator("#phModeBtn").tap();
  await page.waitForTimeout(150);
  check("telefon: z ⋯ do menu trybu jednym stuknięciem", await page.evaluate(() => document.getElementById("appMenu").hidden && document.querySelectorAll(".compose-pop").length === 1));
  await page.context().close();

  page = await open(browser, IPAD);
  await page.evaluate(() => dwbRibbon.setDens("touch"));
  for (const layout of ["simple", "classic"]) {
    await page.evaluate((l) => dwbRibbon.setLayout?.(l), layout);
    await page.waitForTimeout(300);
    const root = layout === "simple" ? "#ribbon .rb-panel:not(.rb-cl)" : "#ribbon .rb-panel.rb-cl";
    await select(page, 4, 6);
    const hl = page.locator(`${root} [data-rb-act="highlightMenu"]`), col = page.locator("#fmtColorBtn");
    await hl.scrollIntoViewIfNeeded();
    const size = await page.evaluate((root) => [document.querySelector(`${root} [data-rb-act="highlightMenu"]`), document.getElementById("fmtColorBtn"), document.getElementById("fmtListBtn")].map((b) => { const r = b.getBoundingClientRect(); return [Math.round(r.width), Math.round(r.height)]; }), root);
    check(`tablet ${layout}: strzałki mają wygodny cel dotykowy`, size.every(([w, h]) => w >= 36 && h >= (layout === "simple" ? 40 : 30)), size);
    await hl.tap();
    const one = await popKind(page);
    await col.tap();
    await page.waitForTimeout(150);
    const two = await popKind(page);
    await shot(page, `tablet-${layout}`);
    await hl.tap();
    await page.waitForTimeout(150);
    const three = await popKind(page);
    check(`tablet ${layout}: strzałki przełączają się jednym stuknięciem`, one === "zakreślacz" && two === "kolor" && three === "zakreślacz", { one, two, three });
    await hl.tap();
    await page.waitForTimeout(150);
    check(`tablet ${layout}: drugie stuknięcie zamyka`, (await popKind(page)) === "okienek: 0", await popKind(page));
  }
  await page.context().close();
}

// wstążka Klasyczna: jeden przycisk punktorów, a każdy przycisk z menu albo oknem mówi, czy jest otwarty (▾ i ↘)
const expanded = (page, sel) => page.locator(sel).first().getAttribute("aria-expanded");
async function classic(browser) {
  const page = await open(browser, PC);
  await page.evaluate(() => { dwbRibbon.setLayout("classic"); dwbRibbon.select("home"); });
  await page.waitForTimeout(200);
  const para = await page.evaluate(() => {
    const btn = document.getElementById("fmtListBtn"), split = btn.closest(".rb-split");
    // te same rysunki ikon widoczne w grupie Akapit
    const icons = [...split.closest(".rb-cg").querySelectorAll("button svg:not(.rb-dd)")].filter((s) => s.getClientRects().length).map((s) => s.querySelectorAll("circle").length === 3 ? "punktory" : s.innerHTML);
    return { withBullets: !!split.querySelector('[data-rb-act="bullets"]'), bullets: icons.filter((i) => i === "punktory").length, dup: icons.length - new Set(icons).size };
  });
  const corners = await page.evaluate(() => [...document.querySelectorAll("#ribbon .rb-cl .rb-split")].filter((s) => s.offsetWidth).map((s) => {
    const css = (b) => getComputedStyle(b), a = css(s.querySelector(".tb-btn")), z = css([...s.querySelectorAll(".tb-btn")].pop());
    return [a.borderTopLeftRadius, a.borderTopRightRadius, a.borderBottomRightRadius, z.borderTopLeftRadius, z.borderBottomLeftRadius, z.borderTopRightRadius].join(" ");
  }));
  check("Klasyczna: połówki przycisków dzielonych stykają się prosto", corners.length === 3 && corners.every((c) => c === "7px 0px 0px 0px 0px 7px"), corners);
  check("Klasyczna: punktory i ich ▾ to jeden przycisk dzielony, bez dubla ikony", para.withBullets && para.bullets === 1 && para.dup === 0, para);
  const start = await page.evaluate(() => [...document.querySelectorAll("#ribbon .rb-cl :is([aria-haspopup], .rb-launch, .rb-sty-more button:last-child)")].filter((b) => !b.hasAttribute("aria-haspopup") || b.getAttribute("aria-expanded") !== "false").map((b) => b.dataset.rbAct || b.id || b.className));
  check("Klasyczna: wszystkie przyciski z menu i ↘ mają na starcie aria-expanded=false", !start.length, start);
  const bad = [];
  let n = 0;
  for (const tab of ["home", "insert", "layout", "review", "ai"]) {
    await page.evaluate((tab) => dwbRibbon.select(tab), tab);
    const list = page.locator(`#ribbon .rb-cl[data-rtab="${tab}"] [aria-haspopup]`);
    for (let i = 0; i < await list.count(); i++) {
      const b = list.nth(i), name = `${tab}:${await b.evaluate((b) => b.dataset.rbAct || b.id || b.className)}`;
      await select(page, 4, 6);
      await b.click();
      const until = (want) => page.waitForFunction(([b, want]) => b.getAttribute("aria-expanded") === want, [handle, want], { timeout: 4000 }).then(() => true, () => false);
      const handle = await b.elementHandle();
      const on = await until("true");
      await page.waitForTimeout(60); // fokus na ekranie „Plik” dochodzi klatkę później
      await page.keyboard.press("Escape");
      const off = await until("false");
      if (!on || !off || await page.locator(".compose-pop").count()) bad.push({ name, on, off });
      n++;
    }
  }
  check("Klasyczna: każdy z tych przycisków po otwarciu ma true, po Esc false", n > 25 && !bad.length, { n, bad });
  await page.context().close();
}

// jedna nakładka naraz, stan przycisków „Pliku”, kotwica „Więcej…”, strzałka listy, Tylko karty
const layers = (page) => page.evaluate(() => ({
  pop: document.querySelectorAll(".compose-pop").length, mode: !document.getElementById("rbModeMenu").hidden, app: !document.getElementById("appMenu").hidden,
  plik: dwbBackstage.isOpen(), view: !(document.getElementById("viewPop")?.hidden ?? true), ctx: dwbDocMenu._isOpen(),
  lit: [...document.querySelectorAll('#ribbon [aria-expanded="true"], #appMenuBtn[aria-expanded="true"], #zoomNow[aria-expanded="true"]')].map((b) => b.id || b.dataset.rbAct),
}));
// świeże pytanie przez pół sekundy nie przyjmuje kliknięć (core.js, is-fresh)
const answer = (page, text) => page.locator("dialog.app-dialog[open]:not(.is-fresh) button", { hasText: text }).click();
async function overlays(browser) {
  const page = await open(browser, PC);
  const menus = {
    pop: ["#fmtColorBtn", "fmtColorBtn"], mode: ["#rbModeBtn", "rbModeBtn"], app: ["#appMenuBtn", "appMenuBtn"],
    plik: [".rb-file", "file"], view: ["#zoomNow", "zoomNow"],
  };
  const bad = [];
  for (const a of Object.keys(menus)) for (const b of Object.keys(menus)) {
    if (a === b) continue;
    for (const how of ["mysz", "kod"]) { // kod: skrót, koło i paleta poleceń otwierają bez kliknięcia obok
      if (how === "mysz" && a === "plik" && (b === "pop" || b === "view")) continue; // „Plik” zasłania rząd poleceń i dolny pasek
      const go = (sel) => (how === "mysz" ? page.click(sel) : page.evaluate((sel) => document.querySelector(sel).click(), sel));
      await go(menus[a][0]);
      await page.waitForTimeout(60);
      await go(menus[b][0]);
      await page.waitForTimeout(60);
      const now = await layers(page);
      const open = Object.keys(menus).filter((k) => now[k]);
      if (open.join() !== b || now.lit.join() !== menus[b][1]) bad.push({ a, b, how, open, lit: now.lit });
      await go(menus[b][0]);
      await page.waitForTimeout(60);
      const end = await layers(page);
      if (Object.keys(menus).some((k) => end[k]) || end.lit.length) bad.push({ po: b, how, end });
    }
  }
  check("najwyżej jedna nakładka naraz, świeci się tylko jej przycisk", !bad.length, bad.slice(0, 4));
  // drugi klik przychodzi przed następną klatką (wolny komputer): dalej zamyka
  const twice = await page.evaluate(() => { const b = /** @type {HTMLElement} */ (document.querySelector(".rb-file")); b.click(); const on = dwbBackstage.isOpen(); b.click(); return { on, off: !dwbBackstage.isOpen(), exp: b.getAttribute("aria-expanded") }; });
  await page.waitForTimeout(100);
  check("szybki drugi klik w „Plik” zamyka", twice.on && twice.off && twice.exp === "false" && !(await page.locator("#backstage.is-open").count()), twice);
  await page.click("#rbModeBtn");
  await page.evaluate(() => { focusParagraphAtOffset(0, 2); dwbDocMenu.open({ x: 500, y: 400 }); });
  let now = await layers(page);
  await page.evaluate(() => dwbBackstage.open("new"));
  await page.waitForTimeout(60);
  const after = await layers(page);
  check("menu kontekstowe też jest jedyną nakładką", now.ctx && !now.mode && after.plik && !after.ctx, { now, after });
  await page.evaluate(() => dwbBackstage.close());

  // niezapisane pola: otwarcie „Pliku” skrótem pyta, zamiast wyrzucić wpisany tekst
  await page.evaluate(() => focusParagraphAtOffset(0, 2));
  await page.evaluate(() => { window.__dwbAutoDialog = null; dwbRibbon.select("insert"); });
  await page.click('#ribbon .rb-panel:not(.rb-cl) [data-rb-act="link"]');
  await page.locator(".compose-pop input").first().fill("wpisane");
  await page.evaluate(() => dwbBackstage.open("new"));
  await page.waitForSelector("dialog.app-dialog[open]", { timeout: 4000 }).catch(() => {});
  now = await layers(page);
  check("okienko z wpisanym tekstem pyta o zapis, „Plik” go nie wyrzuca", now.pop === 1 && !now.plik && (await page.locator("dialog.app-dialog[open]").count()) === 1, now);
  await answer(page, "Anuluj");
  // prawy przycisk nie daje kliknięcia: pierwszy Enter w pytaniu ma zadziałać, a nie przepaść
  await page.mouse.click(700, 600, { button: "right" });
  await page.waitForSelector("dialog.app-dialog[open]:not(.is-fresh)", { timeout: 4000 });
  await page.keyboard.press("Shift+Tab"); // ostatni przycisk: Anuluj
  await page.keyboard.press("Enter");
  const enter = await page.waitForFunction(() => !document.querySelector("dialog.app-dialog[open]"), null, { timeout: 2000 }).then(() => true, () => false);
  check("prawy klik obok pyta, a pierwszy Enter odpowiada", enter && (await page.locator(".compose-pop input").first().inputValue()) === "wpisane", { enter });
  await page.click(".compose-pop .lf-cancel");

  // okienko pola formularza w dokumencie też jest nakładką
  const field = await page.evaluate(() => {
    const show = () => openFormPop({ key: "x", kind: "text", label: "Pole", value: "", options: [] }, { left: 400, right: 600, top: 300, bottom: 320 });
    const seen = () => [document.querySelectorAll(".ff-pop").length, document.querySelectorAll(".compose-pop").length, document.getElementById("rbModeMenu").hidden].join();
    document.getElementById("rbModeBtn").click(); show(); const a = seen();
    document.getElementById("rbModeBtn").click(); const b = seen();
    document.getElementById("rbModeBtn").click(); return [a, b, seen()];
  });
  check("okienko pola formularza i menu trybu zamykają się nawzajem", field.join(" ") === "1,0,true 0,0,false 0,0,true", field);

  for (const act of ["panel:panel-stats", "panel:panel-compare"]) {
    const sel = `#ribbon .rb-panel:not(.rb-cl) [data-rb-act="${act}"]`;
    await page.evaluate(() => dwbRibbon.select("review"));
    const got = [await expanded(page, sel)];
    await page.click(sel);
    await page.waitForFunction(() => dwbBackstage.isOpen());
    got.push(await expanded(page, sel));
    await page.evaluate(() => dwbBackstage.show("new")); // inna sekcja: ten przycisk już nie jest otwarty
    got.push(await expanded(page, sel));
    await page.evaluate((id) => dwbShortcuts.openToolPanel(id), act.slice(6));
    got.push(await expanded(page, sel));
    await page.keyboard.press("Escape");
    got.push(await expanded(page, sel));
    check(`${act}: aria-expanded idzie za ekranem „Plik”`, got.join() === "false,true,false,true,false", got);
  }

  const ff = '#ribbon .rb-panel:not(.rb-cl) [data-rb-act="formFields"]';
  for (const [pick, name] of [[".compose-item:not(.compose-item-sm)", "Więcej…"], [".compose-grid2 .compose-item:nth-child(2)", "Lista"]]) {
    await page.evaluate(() => { focusParagraphAtOffset(0, 2); dwbRibbon.select("insert"); });
    await page.click(ff);
    await page.locator(`.compose-pop ${pick}`).last().click();
    await page.waitForSelector(".compose-pop-ffield");
    const at = await page.evaluate((ff) => {
      const b = document.querySelector(ff).getBoundingClientRect(), p = /** @type {HTMLElement} */ (document.querySelector(".compose-pop-ffield"));
      return { left: p.offsetLeft, want: Math.round(Math.min(b.left, innerWidth - p.offsetWidth - 8)), gap: Math.round(p.offsetTop - b.bottom), // offset*: bez skali animacji
        hidden: document.getElementById("insertMenuBtn").getAttribute("aria-expanded") };
    }, ff);
    check(`Pole formularza → ${name}: okno stoi przy przycisku wstążki`, Math.abs(at.left - at.want) <= 1 && at.gap >= 0 && at.gap < 12 && at.hidden !== "true" && (await expanded(page, ff)) === "true", at);
    if (name === "Więcej…") await shot(page, "pole-formularza-wiecej");
    await page.click(ff);
    check(`Pole formularza → ${name}: drugi klik zamyka`, (await popKind(page)) === "okienek: 0" && (await expanded(page, ff)) === "false");
  }

  await page.evaluate(() => { dwbRibbon.select("home"); focusParagraphAtOffset(0, 2); composeUi.applyList("bullet"); });
  await idle(page);
  await page.waitForFunction(() => document.querySelector('[data-rb-act="bullets"]').getAttribute("aria-pressed") === "true");
  const list = () => page.evaluate(() => { const b = document.getElementById("fmtListBtn"); return [b.classList.contains("is-on"), b.classList.contains("is-open"), b.getAttribute("aria-expanded")].join(); });
  const seen = [await list()];
  await page.click("#fmtListBtn");
  seen.push(await list());
  await page.click("#fmtListBtn");
  seen.push(await list());
  await page.evaluate(() => { focusParagraphAtOffset(0, 1); composeUi.syncState(); });
  seen.push(await list());
  check("strzałka listy świeci się tylko przy otwartym menu", seen.join(" ") === "false,false,false false,true,true false,false,false false,false,false", seen);

  // obie palety: ta sama rola i Tab krąży w środku
  for (const sel of ["#fmtColorBtn", '#ribbon .rb-panel:not(.rb-cl) [data-rb-act="highlightMenu"]']) {
    await page.click(sel);
    const role = await page.locator(".compose-pop").getAttribute("role");
    await page.locator(".compose-pop button").first().focus();
    await page.keyboard.press("Shift+Tab");
    const inside = await page.evaluate(() => !!document.activeElement.closest(".compose-pop"));
    await page.keyboard.press("Escape");
    check(`${sel}: paleta jest oknem i Tab z niej nie ucieka`, role === "dialog" && inside && (await popKind(page)) === "okienek: 0", { role, inside });
  }
  await page.context().close();
}

// Tylko karty: polecenie albo wybór z menu zwija wysunięty rząd; samo otwarcie menu, Esc i następne okienko nie
async function tabsOnly(browser) {
  const page = await open(browser, PC);
  await page.evaluate(() => dwbRibbon.setShow("tabs"));
  const peek = () => page.evaluate(() => document.body.classList.contains("rb-peek") && document.querySelector(".rb-r2").offsetHeight > 0);
  const tab = async (id) => { if (!(await peek())) await page.click(`#rbTab-${id}`); await page.waitForTimeout(250); };
  await tab("home");
  await select(page, 4, 6);
  await page.click("#fmtColorBtn");
  const whileOpen = await peek();
  await page.keyboard.press("Escape");
  const afterEsc = await peek();
  await page.click("#fmtColorBtn");
  await page.locator('.compose-pop .color-grid:not(.color-grid-theme) .color-swatch').nth(1).click();
  await idle(page);
  const got = await settled(page, (g) => g.color === rgb("FF0000") && g.sel === "ma");
  check("Tylko karty: kolor z palety zwija rząd, zaznaczenie zostaje", whileOpen && afterEsc && !(await peek()) && got.color === rgb("FF0000") && got.sel === "ma", { whileOpen, afterEsc, peek: await peek(), got });
  await shot(page, "tylko-karty-po-kolorze");
  await tab("home");
  await page.click("#fmtBold");
  await idle(page);
  check("Tylko karty: zwykłe polecenie (B) też zwija rząd", !(await peek()));
  await tab("home");
  await page.selectOption("#fmtFontSize", "20");
  await idle(page);
  check("Tylko karty: wybór rozmiaru z listy zwija rząd", !(await peek()));
  await page.evaluate(() => dwbRibbon.select("home"));
  await page.click("#rbTab-insert");
  await page.waitForTimeout(250);
  await page.click('#ribbon .rb-panel:not(.rb-cl) [data-rb-act="formFields"]');
  await page.locator(".compose-pop .compose-item").last().click();
  const next = await peek();
  await page.click(".compose-pop-ffield .lf-cancel");
  check("Tylko karty: następne okienko trzyma rząd, jego zamknięcie zwija", next && !(await peek()), { next });
  // klik w kartkę przy wpisanym tekście pyta; po „Anuluj” okienko i rząd nad nim zostają
  await page.evaluate(() => { window.__dwbAutoDialog = null; focusParagraphAtOffset(0, 2); });
  await tab("insert");
  await page.click('#ribbon .rb-panel:not(.rb-cl) [data-rb-act="link"]');
  await page.locator(".compose-pop input").first().fill("wpisane");
  await page.mouse.click(300, 800);
  await answer(page, "Anuluj");
  await page.waitForFunction(() => !document.querySelector("dialog.app-dialog[open]"));
  check("Tylko karty: „Anuluj” w pytaniu o zapis zostawia rząd i okienko", (await peek()) && (await page.locator(".compose-pop-form").count()) === 1);
  await page.click(".compose-pop .lf-cancel");
  await page.evaluate(() => dwbRibbon.setShow("pin"));
  await page.context().close();
}

async function paraBorder(browser) {
  const page = await open(browser, PC);
  await page.evaluate(() => { window.__dwbAutoDialog = null; }); // pytanie o zapis ma zostać na ekranie
  const btn = '#ribbon .rb-panel:not(.rb-cl) [data-rb-act="paraBorder"]';
  const outside = () => page.mouse.click(300, 800);
  for (const [box, name] of [[".pb-shd-colors", "cieniowania"], [".pb-bdr-colors", "obramowania"]]) {
    await page.evaluate(() => focusParagraphAtOffset(0, 2));
    await page.click(btn);
    await page.waitForSelector(".compose-pop-pborder");
    await page.locator(`${box} .color-swatch`).nth(3).click();
    await outside();
    const asks = await page.waitForSelector("dialog.app-dialog[open]", { timeout: 4000 }).then(() => true, () => false);
    check(`zmiana samego koloru ${name}: klik obok pyta o zapis`, asks && (await page.locator(".compose-pop-pborder").count()) === 1);
    if (asks) await answer(page, "Nie zapisuj");
    await page.waitForFunction(() => !document.querySelector(".compose-pop"), null, { timeout: 4000 }).catch(() => check("„Nie zapisuj” zamyka okienko", false));
  }
  await page.evaluate(() => focusParagraphAtOffset(0, 2));
  await page.click(btn);
  await page.waitForSelector(".compose-pop-pborder");
  await outside();
  check("bez zmian klik obok po prostu zamyka", (await popKind(page)) === "okienek: 0" && !(await page.locator("dialog.app-dialog[open]").count()));
  await page.evaluate(() => { setLanguage("en"); focusParagraphAtOffset(0, 2); });
  await page.click(btn);
  await page.waitForSelector(".compose-pop-pborder");
  const names = await page.locator(".pb-bdr-colors .color-swatch").evaluateAll((l) => l.map((b) => b.getAttribute("aria-label")));
  check("po angielsku nazwy kolorów są angielskie", names.join() === "Automatic,Blue,Dark blue,Red,Green,Gold,Gray,Light gray", names);
  await page.context().close();
}

const PARTS = { colors, file, clipboard, focus, panelField, touch, classic, overlays, tabsOnly, paraBorder };
const engine = process.env.ENGINE;
if (!engine) { // oba silniki naraz, każdy w swoim procesie
  const codes = await Promise.all(["chromium", "webkit"].map((e) => new Promise((done) => {
    spawn(process.execPath, [fileURLToPath(import.meta.url)], { env: { ...process.env, ENGINE: e }, stdio: "inherit" }).on("exit", done);
  })));
  failed = codes.filter((c) => c !== 0).length;
} else {
  const browser = await pw[engine].launch();
  for (const [name, part] of Object.entries(PARTS)) {
    if (process.env.PART && process.env.PART !== name) continue;
    label = engine;
    await part(browser).catch((e) => check(`${name}: przebieg`, false, e.message));
  }
  await browser.close();
}
process.exit(failed ? 1 : 0);
