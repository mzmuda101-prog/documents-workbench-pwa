// Wklejane tabele ze scaleniami, szeroka tabela na telefonie, akapit z PDF-a, podgląd wydruku na telefonie,
// ekran startowy i menu „⋯” (zwiad 2026-12-22, błędy 4 i 10-14). Chromium i WebKit; ENGINE=webkit puszcza jeden, PART=pasted|phone|pdf jedną część.
import path from "node:path";
import { fileURLToPath } from "node:url";
import pw from "playwright";
import "../evaluate-reply.cjs";

const FIX = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../fixtures");
const APP_URL = process.env.APP_URL || "http://127.0.0.1:7823/";
const PHONE = { viewport: { width: 390, height: 844 }, screen: { width: 390, height: 844 }, hasTouch: true, isMobile: true, deviceScaleFactor: 2 };
const IPAD = { viewport: { width: 820, height: 1180 }, screen: { width: 820, height: 1180 }, hasTouch: true, isMobile: true };
const PC = { viewport: { width: 1280, height: 900 } };
let failed = 0;
let label = "";
const check = (name, ok, info) => { if (!ok) failed++; console.log(`${ok ? "OK  " : "FAIL"} [${label}] ${name}${ok ? "" : ` ${JSON.stringify(info)}`}`); };

async function open(browser, device) {
  const context = await browser.newContext({ serviceWorkers: "block", locale: "pl-PL", ...device });
  await context.addInitScript(() => { sessionStorage.setItem("introPlayed", "true"); window.__dwbAutoDialog = "accept"; });
  const page = await context.newPage();
  page.on("pageerror", (e) => check("bez błędów JavaScriptu", false, e.message));
  await page.goto(APP_URL, { waitUntil: "load" });
  await page.evaluate(() => document.getElementById("heroSplash")?.remove());
  return page;
}
async function newDoc(page) {
  await page.getByRole("button", { name: "Nowy dokument" }).first().click();
  await page.getByRole("button", { name: /Pusty dokument/ }).click();
  await page.waitForSelector("section.docx p");
  await page.waitForTimeout(700);
}
async function paste(page, html, plain = "x") {
  await page.evaluate(([html, plain]) => {
    // schowek podstawiony, nie DataTransfer: WebKit sam (też na pustej stronie) wiesza się w setData na rowspan="65534" colspan="1000"
    const e = new ClipboardEvent("paste", { bubbles: true, cancelable: true });
    const data = { "text/html": html, "text/plain": plain };
    Object.defineProperty(e, "clipboardData", { value: { types: Object.keys(data), files: [], items: [], getData: (t) => data[t] || "" } });
    const n = getSelection().anchorNode;
    (n.nodeType === 1 ? n : n.parentElement).dispatchEvent(e);
  }, [html, plain]);
  await page.waitForTimeout(1200);
  await page.waitForFunction(() => !typingHeld()); // pierwsze wklejenie w zimnej przeglądarce trwa w CI ok. 2 s
}
// widoczne komórki tabeli: tekst + miejsce w siatce wyliczone ze scaleń, jak na ekranie
const grid = (page) => page.evaluate(() => {
  const t = document.querySelector("section.docx table");
  if (!t) return null;
  const at = (x, list) => list.findIndex((v) => Math.abs(v - x) < 3);
  const cells = [...t.rows].flatMap((r) => [...r.cells]).filter((c) => c.getClientRects().length);
  const xs = [], ys = [];
  const box = cells.map((c) => ({ c, r: c.getBoundingClientRect() }));
  for (const { r } of box) { if (at(r.left, xs) < 0) xs.push(r.left); if (at(r.top, ys) < 0) ys.push(r.top); }
  xs.sort((a, b) => a - b); ys.sort((a, b) => a - b);
  return box.map(({ c, r }) => `${at(r.top, ys)},${at(r.left, xs)}:${c.textContent.trim()}${c.rowSpan > 1 || c.colSpan > 1 ? `(${c.rowSpan}x${c.colSpan})` : ""}`);
});
const saved = (page) => page.evaluate(async () => {
  const bytes = await buildDocumentForSave();
  const xml = await (await JSZip.loadAsync(bytes)).file("word/document.xml").async("string");
  const d = new DOMParser().parseFromString(xml, "application/xml");
  const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
  const val = (tc, n) => { const e = tc.getElementsByTagNameNS(W, n)[0]; return e ? +e.getAttributeNS(W, "val") || 1 : 1; };
  const tbl = d.getElementsByTagNameNS(W, "tbl")[0];
  const rows = tbl ? [...tbl.children].filter((x) => x.localName === "tr").map((tr) => [...tr.children].filter((x) => x.localName === "tc").reduce((n, tc) => n + val(tc, "gridSpan"), 0)) : [];
  return { rows, cols: tbl ? tbl.getElementsByTagNameNS(W, "gridCol").length : 0, vMerge: (xml.match(/<w:vMerge/g) || []).length, bytes: [...new Uint8Array(bytes)], text: d.documentElement.textContent };
});
// tekst zapisanych akapitów: tabulator i łamanie wiersza tylko jako znaczniki Worda (surowy znak w w:t = «»)
const paras = (page) => page.evaluate(async () => {
  const xml = await (await JSZip.loadAsync(await buildDocumentForSave())).file("word/document.xml").async("string");
  const d = new DOMParser().parseFromString(xml, "application/xml");
  return [...d.getElementsByTagName("w:p")].map((p) => [...p.getElementsByTagName("*")].map((n) =>
    n.nodeName === "w:t" ? n.textContent.replace(/[\n\t]/g, "«»") : n.nodeName === "w:tab" && n.parentNode.nodeName === "w:r" ? "\t" : n.nodeName === "w:br" ? "\n" : n.nodeName === "w:b" && n.parentNode.parentNode.nodeName === "w:r" ? "*" : "").join(""));
});
const regular = (s) => s.rows.length > 0 && s.rows.every((n) => n === s.cols);

const MERGED = `<table><thead><tr><th colspan="3">Plan tygodnia</th></tr><tr><th>Dzień</th><th>Godzina</th><th>Kwota</th></tr></thead>
  <tbody><tr><td rowspan="2">poniedziałek</td><td>8:00</td><td>100 zł</td></tr><tr><td>9:00</td><td>200 zł</td></tr>
  <tr><td>wtorek</td><td colspan="2" rowspan="2">wolne</td></tr><tr><td>środa</td></tr></tbody></table>`;
const MERGED_GRID = ["0,0:Plan tygodnia(1x3)", "1,0:Dzień", "1,1:Godzina", "1,2:Kwota", "2,0:poniedziałek(2x1)", "2,1:8:00", "2,2:100 zł",
  "3,1:9:00", "3,2:200 zł", "4,0:wtorek", "4,1:wolne(2x2)", "5,0:środa"];
const BROKEN = {
  "ogromne liczby": `<table><tr><td rowspan="99999999" colspan="99999999">A</td><td>B</td></tr><tr><td>C</td></tr></table>`,
  "zero, minus, tekst": `<table><tr><td rowspan="0">A</td><td colspan="-3">B</td><td rowspan="abc" colspan="1e9">C</td></tr><tr><td>D</td></tr></table>`,
  "nachodzące scalenia": `<table><tr><td>A</td><td rowspan="3">B</td></tr><tr><td colspan="5" rowspan="2">C</td></tr><tr><td>D</td></tr></table>`,
  "wiele ogromnych scaleń": `<table>${`<tr>${`<td rowspan="65534" colspan="1000">x</td>`.repeat(4)}</tr>`.repeat(12)}</table>`,
  "puste wiersze": `<table><tr><td rowspan="3">A</td><td rowspan="3">B</td></tr><tr></tr><tr></tr><tr><td>C</td><td>D</td></tr></table>`,
};

async function pasted(browser) {
  const page = await open(browser, PC);
  await newDoc(page);
  await page.keyboard.type("Przed");
  await page.keyboard.press("Enter");
  await paste(page, MERGED);
  const g = await grid(page);
  check("wklejona tabela: scalenia i kolumny jak w źródle", JSON.stringify(g) === JSON.stringify(MERGED_GRID), g);
  // kursor stoi pod tabelą: dalszy tekst nie wpada do komórki
  const place = () => page.evaluate(() => {
    const n = getSelection().anchorNode, a = document.activeElement;
    return { fokus: `${a?.tagName}#${a?.id}.${a?.className}`.slice(0, 60), kursor: n && `${n.nodeName} „${n.textContent.slice(0, 20)}” w ${(n.nodeType === 1 ? n : n.parentElement).closest("td") ? "komórce" : "tekście"}`, akapity: [...document.querySelectorAll("section.docx p")].slice(-3).map((p) => p.textContent), cofnij: dwbUndo._debug().undo, zajete: dwbUndo.isBusy() || typingHeld(), plik: currentFileName };
  });
  const trace = { poWklejeniu: await place() };
  await page.keyboard.type("Po tabeli");
  trace.poPisaniu = await place();
  const s = await saved(page);
  trace.wPliku = s.text.includes("Po tabeli");
  check("zapis: pełna siatka i scalenia Worda", regular(s) && s.vMerge === 4, { ...s, bytes: 0 });
  await page.keyboard.press("ControlOrMeta+z");
  trace.poCofnij = await place();
  await page.setInputFiles("#fileInput", { name: "scalenia.docx", mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document", buffer: Buffer.from(s.bytes) });
  await page.waitForFunction(() => currentFileName === "scalenia.docx" && !!document.querySelector("section.docx table"));
  await page.waitForTimeout(800);
  const g2 = await grid(page);
  check("po ponownym otwarciu tak samo", JSON.stringify(g2) === JSON.stringify(MERGED_GRID), g2);
  const last = await page.evaluate(() => [...document.querySelectorAll("section.docx p")].filter((p) => p.textContent.trim()).pop().textContent);
  check("tekst pisany po wklejeniu stoi pod tabelą", last === "Po tabeli", { last, ...trace, poOtwarciu: await place() });
  await page.context().close();

  for (const [name, html] of Object.entries(BROKEN)) {
    const p = await open(browser, PC);
    await newDoc(p);
    const t0 = Date.now();
    await paste(p, html);
    const ms = Date.now() - t0;
    const r = await saved(p);
    const want = [...new Set(html.replace(/<[^>]+>/g, "").split(""))].filter((c) => c.trim());
    check(`uszkodzone scalenia (${name}): cała treść, równa siatka, bez zawieszenia`, regular(r) && r.cols <= 63 && r.rows.length <= 60 && ms < 6000 && want.every((c) => r.text.includes(c)), { ...r, bytes: 0, ms });
    await p.context().close();
  }
  // ponad 63 kolumny (granica Worda): text/plain celowo inny, żeby było widać, że treść pochodzi z tabeli
  let p = await open(browser, PC);
  await newDoc(p);
  const td = (from, to, x) => Array.from({ length: to - from }, (_, i) => `<td>${x}${i + from}</td>`).join("");
  await paste(p, `<table><tr>${td(0, 70, "k")}</tr></table>`, "- zastępczy");
  let got = (await paras(p)).filter(Boolean);
  check("ponad 63 kolumny: treść tabeli z tabulatorami, nie tekst zastępczy", got.length === 1 && got[0] === Array.from({ length: 70 }, (_, i) => `k${i}`).join("\t"), got);
  await p.context().close();
  p = await open(browser, PC);
  await newDoc(p);
  await paste(p, `<table><tr><td rowspan="2">R</td><td><b>gruby</b></td>${td(2, 70, "a")}</tr><tr><td>pod</td>${td(2, 70, "b")}</tr></table>`, "zastępczy");
  got = (await paras(p)).filter(Boolean);
  check("ponad 63 kolumny ze scaleniem: pogrubienie i kolumny zostają", got.length === 2 && got[0].startsWith("R\t*gruby\ta2\t") && got[0].endsWith("a69") && got[1].startsWith("\tpod\tb2\t") && got[1].endsWith("b69"), got.map((x) => x.slice(0, 40)));
  await p.context().close();

  for (const [name, attr] of [["display:none", 'style="display:none"'], ["height=0", 'height="0"']]) {
    p = await open(browser, PC);
    await newDoc(p);
    await paste(p, `<table><tr><td rowspan="3">A</td><td>1</td></tr><tr ${attr}><td>${attr.includes("none") ? "ukryte" : ""}</td></tr><tr><td>2</td></tr><tr><td>B</td><td>3</td></tr></table>`);
    const h = await grid(p);
    check(`ukryty wiersz w scaleniu (${name}): dane w swoich kolumnach`, JSON.stringify(h) === JSON.stringify(["0,0:A(2x1)", "0,1:1", "1,1:2", "2,0:B", "2,1:3"]), h);
    await p.context().close();
  }

  // tabela wklejona do komórki: wiersze jako łamania Worda, nie surowe znaki w tekście
  p = await open(browser, PC);
  await newDoc(p);
  await paste(p, "<table><tr><td>cel</td><td>obok</td></tr></table>");
  await p.locator("section.docx td p").first().click();
  await p.keyboard.press("End");
  await paste(p, "<table><tr><td><b>a</b></td><td>b</td></tr><tr><td>c</td><td>d</td></tr></table>", "zastępczy");
  got = await paras(p);
  check("tabela wklejona do komórki: łamania i tabulatory Worda, pogrubienie zostaje", got.some((x) => /^cel ?\*a\tb\nc\td$/.test(x)), got);
  await p.context().close();

  // skrypty i niebezpieczne adresy we wklejanej tabeli
  p = await open(browser, PC);
  await newDoc(p);
  await paste(p, `<table onclick="window.zle=1"><tr><td><script>window.zle=1</script><img src=x onerror="window.zle=1">A</td><td rowspan="2" onmouseover="window.zle=1"><a href="javascript:window.zle=1">B</a> <a href=" java&#10;script:window.zle=1">C</a></td></tr>
    <tr><td style="background:url(javascript:window.zle=1)"><svg onload="window.zle=1"></svg><iframe srcdoc="<script>parent.zle=1</script>"></iframe>D</td></tr></table>`);
  const evil = await p.evaluate(async () => {
    const zip = await JSZip.loadAsync(await buildDocumentForSave());
    const xml = (await Promise.all(["word/document.xml", "word/_rels/document.xml.rels"].map((n) => zip.file(n).async("string")))).join("");
    const t = document.querySelector("section.docx table");
    return { ran: !!window.zle, text: t.textContent.replace(/\s/g, ""), bad: t.querySelectorAll("script, img, svg, iframe, a[href^=java], [onclick], [onmouseover]").length, saved: /javascript|onerror|zle/i.test(xml) };
  });
  check("złośliwy HTML we wklejanej tabeli: zostaje sam tekst", !evil.ran && evil.text === "ABCD" && !evil.bad && !evil.saved, evil);
  await p.context().close();

  // Sugerowanie: scalona tabela trafia do pliku jako propozycja, „Odrzuć” usuwa ją całą, „Akceptuj” zostawia ze scaleniami
  p = await open(browser, PC);
  await newDoc(p);
  await p.keyboard.type("Przed");
  await p.keyboard.press("Enter");
  await p.waitForTimeout(500);
  await p.evaluate(() => { localStorage.setItem("dwb.authorName", "Ola"); return dwbTrack.start({ silent: true }); });
  await p.waitForFunction(() => dwbTrack.isOn());
  await p.waitForTimeout(600);
  await p.locator("section.docx p").last().click();
  await paste(p, MERGED);
  const track = await p.evaluate(async () => {
    const disk = await dwbTrack.bytesForDisk(await buildDocumentForSave());
    const count = (xml) => ({ ins: (xml.match(/<w:ins /g) || []).length, tbl: (xml.match(/<w:tbl>/g) || []).length, v: (xml.match(/<w:vMerge/g) || []).length, span: (xml.match(/<w:gridSpan/g) || []).length, text: new DOMParser().parseFromString(xml, "application/xml").documentElement.textContent });
    const out = { file: count(await getDocumentXmlString(disk)) };
    for (const action of ["accept", "reject"]) {
      const r = await buildPatchedDocx(disk, [{ op: "revisions", action, ids: null }], { forcePrune: true });
      out[action] = count(await getDocumentXmlString(r.bytes || r));
    }
    return out;
  });
  check("Sugerowanie: wklejona scalona tabela jest propozycją", track.file.ins > 0 && track.file.tbl === 1 && track.file.v === 4, track);
  check("Sugerowanie: Akceptuj zostawia scalenia, Odrzuć usuwa całą tabelę", track.accept.tbl === 1 && track.accept.v === 4 && track.accept.span === 3 && !track.accept.ins && !track.reject.tbl && track.reject.text === "Przed", track);
  await p.context().close();
}

const table = (rows) => `<table>${rows.map((r) => `<tr>${r.map((c) => `<td>${c}</td>`).join("")}</tr>`).join("")}</table>`;
// czy któreś słowo tabeli stoi w dwóch linijkach
const layout = (page) => page.evaluate(() => {
  const t = document.querySelector("section.docx table");
  const range = document.createRange();
  const broken = [];
  const tw = document.createTreeWalker(t, NodeFilter.SHOW_TEXT);
  for (let n = tw.nextNode(); n; n = tw.nextNode()) {
    for (const m of n.data.matchAll(/[\p{L}\d]+/gu)) {
      range.setStart(n, m.index);
      range.setEnd(n, m.index + m[0].length);
      if (new Set([...range.getClientRects()].filter((r) => r.width).map((r) => Math.round(r.top))).size > 1) broken.push(m[0]);
    }
  }
  const vp = document.getElementById("docViewport");
  t.scrollLeft = 60;
  const moved = t.scrollLeft;
  t.scrollLeft = 0;
  return { broken, moved, over: t.scrollWidth - t.clientWidth, page: Math.max(document.documentElement.scrollWidth - innerWidth, vp.scrollWidth - vp.clientWidth) };
});

async function phone(browser) {
  let page = await open(browser, PHONE);
  const bar = await page.evaluate(() => ({ log: !!document.querySelector(".log-panel").getClientRects().length, text: document.querySelector(".status-bar").innerText }));
  check("telefon, ekran startowy: bez dziennika technicznego", !bar.log && !/log/i.test(bar.text), bar);
  await newDoc(page);
  const kbd = () => page.evaluate(() => [...document.querySelectorAll(".app-menu-kbd")].filter((k) => getComputedStyle(k).display !== "none").length);
  check("telefon: menu bez skrótów klawiszowych", (await kbd()) === 0, await kbd());
  await paste(page, table([["Lp.", "Nazwisko", "Stanowisko", "Poniedziałek", "Wtorek", "Wynagrodzenie", "Uwagi"], ["1", "Kowalski", "Elektryk", "8:00-16:00", "8:00-16:00", "5 400,00 zł", "zastępstwo"]]));
  let l = await layout(page);
  check("telefon: 7 kolumn, całe słowa, tabela przewija się w bok, strona nie", !l.broken.length && l.moved > 0 && l.page <= 1, l);
  await page.evaluate(() => { commitDocZoom(2); });
  l = await layout(page);
  check("telefon, powiększenie 200%: dalej całe słowa, strona nie jedzie w bok", !l.broken.length && l.page <= 1, l);
  await page.context().close();

  // powiększanie przyciskami i suwakiem (nie gestem): kolumny dopasowują się w obie strony
  page = await open(browser, PHONE);
  await newDoc(page);
  await paste(page, table([["Nazwisko", "Stanowisko", "Wynagrodzenie"], ["Kowalski", "Elektromonter", "5 400,00 zł"]]));
  const state = () => page.evaluate(() => ({ wide: document.querySelector("section.docx table").classList.contains("dwb-table-wide"), min: [...document.querySelectorAll("section.docx td")].filter((td) => td.style.minWidth).length }));
  const slide = async (v) => { await page.evaluate((v) => { const z = document.getElementById("zoomLevel"); z.value = v; z.dispatchEvent(new Event("input", { bubbles: true })); }, String(v)); await page.waitForTimeout(150); };
  const steps = async (id, n) => { for (let i = 0; i < n; i++) await page.evaluate((id) => document.getElementById(id).click(), id); await page.waitForTimeout(150); };
  for (const [name, up, down] of [["suwak", () => slide(2.2), () => slide(1)], ["przyciski + i −", () => steps("zoomInBtn", 10), () => steps("zoomOutBtn", 10)]]) {
    await up();
    l = await layout(page);
    const big = await state();
    check(`telefon, ${name} w górę: całe słowa, strona nie jedzie w bok`, big.wide && !l.broken.length && l.page <= 1, { ...l, big });
    await down();
    l = await layout(page);
    const small = await state();
    check(`telefon, ${name} w dół: tabela znów cała na ekranie`, !small.wide && !small.min && !l.broken.length && l.over <= 1 && l.page <= 1, { ...l, small });
  }
  await page.context().close();

  // scalone wiersze: każda kolumna mierzona i poszerzana jako ona sama
  page = await open(browser, PHONE);
  await newDoc(page);
  await paste(page, `<table><tr><td rowspan="3">I</td><td>1</td><td rowspan="2">x</td><td>Poniedziałek</td><td>Wynagrodzenie</td></tr>
    <tr><td>Elektromonterzy</td><td>Zastępstwo</td><td>5 400,00 zł</td></tr><tr><td>2</td><td>Stanowisko</td><td>y</td><td>z</td></tr></table>`);
  l = await layout(page);
  const cols = await page.evaluate(() => [...document.querySelector("section.docx table").rows].map((r) => [...r.cells].map((c) => c.style.minWidth)));
  check("telefon, scalone wiersze: całe słowa, wąskie kolumny zostają wąskie", !l.broken.length && l.page <= 1 && cols.every((r) => r.length === 5 && r.every((x, i) => x === cols[0][i])), { ...l, cols });
  // pisanie w przewiniętej tabeli: tekst wchodzi do klikniętej komórki, tabela nie odskakuje
  await page.evaluate(() => { document.querySelector("section.docx table").scrollLeft = 9999; });
  await page.locator("section.docx td", { hasText: "Wynagrodzenie" }).last().tap();
  await page.waitForTimeout(700);
  await page.keyboard.press("End");
  await page.keyboard.type(" brutto");
  await page.waitForTimeout(700);
  const typed = await page.evaluate(() => { const t = document.querySelector("section.docx table"); const c = getSelection().getRangeAt(0).getBoundingClientRect(); return { left: t.scrollLeft, cell: getSelection().anchorNode.parentElement.closest("td")?.textContent, caret: c.left, w: innerWidth }; });
  check("telefon: pisanie w przewiniętej tabeli zostaje w komórce i na ekranie", typed.left > 0 && typed.cell === "Wynagrodzenie brutto" && typed.caret >= 0 && typed.caret <= typed.w, typed);
  await page.context().close();

  page = await open(browser, PHONE);
  await newDoc(page);
  await paste(page, table(Array.from({ length: 80 }, (_, i) => Array.from({ length: 12 }, (_, k) => (i ? `wartość ${k}` : `Kolumna ${k}`)))));
  l = await layout(page);
  check("telefon: 12 kolumn i 80 wierszy, całe słowa", !l.broken.length && l.moved > 0 && l.page <= 1, l);
  await page.context().close();

  page = await open(browser, PHONE);
  await newDoc(page);
  await paste(page, table([["Pozycja", "Ilość", "Cena"], ["Płytki", "12", "1 440 zł"]]));
  l = await layout(page);
  check("telefon: mała tabela bez zmian (cała na ekranie)", !l.broken.length && l.over <= 1 && l.page <= 1, l);
  // podgląd wydruku: wiersze tabeli i tekst pod nią nie zachodzą na siebie
  await page.keyboard.press("ControlOrMeta+End");
  await page.keyboard.type("Tekst pod tabelą");
  await page.evaluate(() => dwbPrint.open());
  await page.waitForSelector(".pp-overlay .pp-sheet");
  await page.waitForTimeout(300);
  const pp = await page.evaluate(() => {
    const sc = document.querySelector(".pp-scroll");
    const pages = document.querySelector(".pp-pages");
    const sheet = document.querySelector(".pp-sheet").getBoundingClientRect();
    const tb = document.querySelector(".pp-sheet table").getBoundingClientRect();
    const p = [...document.querySelectorAll(".pp-sheet p")].find((x) => x.textContent.includes("Tekst pod"));
    const span = document.createRange();
    span.selectNodeContents(p);
    // tekst na kartce ma tę samą proporcję do kartki co przy 100%
    const w = () => span.getBoundingClientRect().width / document.querySelector(".pp-sheet").getBoundingClientRect().width;
    const small = w();
    const zoom = pages.style.getPropertyValue("--pp-zoom");
    pages.style.setProperty("--pp-zoom", "1");
    const full = w();
    pages.style.setProperty("--pp-zoom", zoom);
    return { gap: p.getBoundingClientRect().top - tb.bottom, small, full, left: sheet.left, right: innerWidth - sheet.right, overX: sc.scrollWidth - sc.clientWidth, spare: sc.scrollHeight - Math.max(sc.clientHeight, sheet.height + 120) };
  });
  check("telefon, podgląd wydruku: tabela nie nachodzi na tekst, litery w skali kartki", pp.gap > -1 && Math.abs(pp.small / pp.full - 1) < 0.03, pp);
  check("telefon, podgląd wydruku: kartka na środku, bez pustego miejsca pod nią", Math.abs(pp.left - pp.right) < 3 && pp.overX <= 1 && pp.spare <= 1, pp);
  await page.context().close();

  for (const [name, dev] of [["iPad", IPAD], ["komputer", PC]]) {
    page = await open(browser, dev);
    const n = await page.evaluate(() => [...document.querySelectorAll(".app-menu-kbd")].filter((k) => getComputedStyle(k).display !== "none").length);
    check(`${name}: skróty w menu zostają`, n > 0, n);
    await page.context().close();
  }
}

async function pdf(browser) {
  const page = await open(browser, PC);
  const convert = async (page, file) => {
    await page.setInputFiles("#fileInput", path.join(FIX, file));
    await page.locator("dialog[open] button", { hasText: "Konwertuj na Word" }).click();
    await page.waitForSelector("section.docx p", { timeout: 60000 });
    await page.waitForTimeout(800);
    return page.evaluate(() => [...document.querySelectorAll("section.docx p")].map((p) => p.textContent.trim()).filter(Boolean));
  };
  const texts = await convert(page, "pdf-akapit-niewyjustowany.pdf");
  check("PDF do Worda: akapit w całości, następny osobno", texts.length === 2 && /ewentualne reklamacje/.test(texts[0]) && texts[1] === "Koniec pisma.", texts);
  await page.context().close();
  // osobne pozycje, które z samej szerokości wierszy wyglądają jak zawinięte zdanie
  const page2 = await open(browser, PC);
  const items = await convert(page2, "pdf-osobne-pozycje.pdf");
  // „sprzątanie” i podobne krótkie wiersze po najszerszym skleja już zwykła reguła szerokości, więc ich tu nie ma
  const want = ["wymiana instalacji elektrycznej", "malowanie ścian i sufitów w pokoju", "umowę najmu lokalu mieszkalnego,", "pełnomocnictwo.", "biuro@przedsiebiorstwo.pl",
    "https://dokumentacja.przedsiebiorstwo-budowlane.example.pl/regulamin-2026", "malowanie ścian"];
  check("PDF do Worda: punkty listy, e-mail, adres WWW i pozycje w komórce osobno", want.every((x) => items.includes(x)), items);
  await page2.context().close();
}

for (const engine of process.env.ENGINE ? [process.env.ENGINE] : ["chromium", "webkit"]) {
  label = engine;
  const browser = await pw[engine].launch({ headless: true });
  for (const part of [pasted, phone, pdf].filter((f) => !process.env.PART || f.name === process.env.PART)) await part(browser).catch((e) => check(part.name, false, e.message));
  await browser.close();
}
console.log(failed ? `tabele-telefon: PADŁO ${failed}` : "tabele-telefon: OK");
process.exit(failed ? 1 : 0);
