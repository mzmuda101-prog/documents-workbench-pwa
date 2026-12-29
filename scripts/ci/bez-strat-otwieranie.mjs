// @ts-check
// Otwieranie plików nie zabiera tego, co człowiek ma już na ekranie: plik, którego nie da się otworzyć, zostawia poprzedni
// dokument z niezapisaną pracą, kursorem, Cofnij i ostrzeżeniem przy zamykaniu, a litery wpisane przed pojawieniem się
// nowego pliku zostają w starym. ONLY=słowo — tylko pasujące przypadki, ENGINE=webkit — jedna przeglądarka.
import { suite } from "../bez-strat-helpers.mjs";

const SENTENCE = "Zażółć gęślą jaźń, a potem wróć do pracy. ";
const DAMAGED = ["ucięty", "pusty", "tekst zamiast paczki", "bez treści w środku", "treść urwana w połowie"];

await suite("bez-strat-otwieranie", async ({ device, page, js, until, idle, pick, ready, open, edit, damaged, type, undoKey, tab, test }) => {
  const before = async () => { await open("umowa.docx"); const was = await js(`__screen()`); await type(SENTENCE); return SENTENCE + was; };
  // wszystko, co ma przeżyć nieudane otwarcie; `want` liczy test, nie apka
  const kept = async (/** @type {string} */ want) => {
    const s = await js(`(async () => ({ plik: currentFileName, ekran: __screen(), doZapisu: await __file(), zmiany: hasUnsavedChanges, karty: dwbOpenDocs.list().map((d) => d.name).join() }))()`);
    await type("Dalej. "); // bez klikania: kursor ma stać tam, gdzie stał
    const more = want.replace(SENTENCE, `${SENTENCE}Dalej. `);
    const after = await js(`(async () => { const e = new Event("beforeunload", { cancelable: true }); window.dispatchEvent(e); await requestCloseDocument(); return { ekran: __screen(), ostrzega: e.defaultPrevented, pyta: __asked.join() }; })()`);
    await undoKey(); await idle();
    await undoKey(); await idle();
    const undone = await js(`__screen()`);
    const ok = s.plik === "umowa.docx" && s.ekran === want && s.doZapisu === want && s.zmiany && s.karty === "umowa.docx" && after.ekran === more && after.ostrzega && after.pyta === "umowa.docx" && undone === want.replace(SENTENCE, "");
    return /** @type {[any, unknown]} */ ([ok, { ...s, ekran: s.ekran.slice(0, 90), doZapisu: s.doZapisu.slice(0, 60), dalej: after.ekran.slice(0, 90), ostrzega: after.ostrzega, pyta: after.pyta, cofniete: undone.slice(0, 60) }]);
  };

  // ── 1. plik, którego nie da się otworzyć ──
  for (const how of DAMAGED) await test(`nieudane otwarcie (${how}): zostaje poprzedni dokument`, async () => {
    const want = await before();
    await pick("zepsuty.docx", await damaged(how));
    await until(`__toasts.length > 0`); await page.waitForTimeout(200); await idle();
    return kept(want);
  });
  if (device !== "komputer") return;
  await test("nieudane otwarcie przeciągnięciem", async () => {
    const want = await before();
    await js(`(async () => { const dt = new DataTransfer(); dt.items.add(new File([await __damage("treść urwana w połowie")], "zepsuty.docx")); __toasts.length = 0; document.querySelector("#dropZone, body").dispatchEvent(new DragEvent("drop", { dataTransfer: dt, bubbles: true, cancelable: true })); })()`);
    await until(`__toasts.length > 0`); await page.waitForTimeout(200); await idle();
    return kept(want);
  });
  await test("anulowane hasło: zostaje poprzedni dokument", async () => {
    const want = await before();
    await js(`dwbPass.unlock = async () => null; notDocxReason = () => "docxPassword"`);
    await pick("tajny.docx");
    await page.waitForTimeout(500); await idle();
    return kept(want);
  });
  await test("nieudane otwarcie, gdy nic nie jest otwarte: czysty ekran startowy", async () => {
    await pick("zepsuty.docx", await damaged("treść urwana w połowie"));
    await until(`__toasts.length > 0`); await page.waitForTimeout(200); await idle();
    const s = await js(`({ plik: currentFileName, bajty: !!originalFileBytes, start: !emptyStateEl.classList.contains("hidden"), karty: dwbOpenDocs.list().length })`);
    await open("umowa.docx");
    return [!s.plik && !s.bajty && s.start && !s.karty && (await js(`dwbOpenDocs.list().length`)) === 1, s];
  });
  await test("kilka plików naraz, w tym uszkodzony: jego karta znika, praca z obu pozostałych jest", async () => {
    const want = await before();
    await js(`(async () => { const f = async (n, b) => new File([b], n); const good = new Uint8Array(await (await fetch("docs/samples/sample.docx")).arrayBuffer());
      await openDocumentFiles([{ file: await f("dobry.docx", good) }, { file: await f("zepsuty.docx", await __damage("treść urwana w połowie")) }]); })()`);
    await ready("dobry.docx"); await edit();
    await type("Drugi. ");
    await tab("zepsuty.docx");
    const b = await js(`({ plik: currentFileName, ekran: __screen(), zmiany: hasUnsavedChanges, karty: dwbOpenDocs.list().map((d) => d.name).join() })`);
    await tab("umowa.docx");
    const a = await js(`({ ekran: __screen(), zmiany: hasUnsavedChanges })`);
    return [b.plik === "dobry.docx" && b.ekran.startsWith("Drugi. ") && b.zmiany && b.karty === "umowa.docx,dobry.docx" && a.ekran === want && a.zmiany, { ...b, ekran: b.ekran.slice(0, 50), a: a.ekran.slice(0, 60) }];
  });

  // ── 2. litery przed pojawieniem się nowego pliku ──
  /** @type {[string, () => Promise<unknown>][]} */
  const WAYS = [
    ["okno Otwórz", () => pick("nowy.docx")],
    ["przeciągnięcie", () => js(`(async () => { const dt = new DataTransfer(); dt.items.add(new File([await (await fetch("docs/samples/sample.docx")).arrayBuffer()], "nowy.docx")); document.querySelector("#dropZone, body").dispatchEvent(new DragEvent("drop", { dataTransfer: dt, bubbles: true, cancelable: true })); })()`)],
    ["Ostatnio otwierane", () => js(`(async () => { const h = __disk("nowy.docx", await (await fetch("docs/samples/sample.docx")).arrayBuffer()); openDocumentFiles([{ file: await h.getFile(), handle: h }]); })()`)],
    ["przełączenie na czekającą kartę", async () => { await js(`document.querySelector('.doc-tab:not(.is-active) .doc-tab-btn').click()`); }],
  ];
  for (const [how, go] of WAYS) await test(`litery wpisane, zanim nowy plik się pokaże, zostają w starym (${how})`, async () => {
    if (how.startsWith("przełączenie")) { await js(`(async () => openDocumentFiles([{ file: new File([await (await fetch("docs/samples/headings-sample.docx")).arrayBuffer()], "umowa.docx") }, { file: new File([await (await fetch("docs/samples/sample.docx")).arrayBuffer()], "nowy.docx") }]))()`); await ready("umowa.docx"); await edit(); } else await open("umowa.docx");
    const was = await js(`__screen()`);
    await type("Przed. ");
    await js(`__hold("renderDocxPreview")`);
    await go();
    await until(`window.__at`);
    await type(SENTENCE);
    await page.keyboard.press("Enter");
    await type("Po Enterze. ");
    await js(`__release()`);
    await ready("nowy.docx");
    const clean = await js(`({ ekran: __screen(), zmiany: hasUnsavedChanges, cofnij: dwbUndo.canUndo() })`);
    await tab("umowa.docx");
    const want = `Przed. ${SENTENCE}\nPo Enterze. ${was}`;
    const old = await js(`(async () => ({ ekran: __screen(), doZapisu: await __file(), zmiany: hasUnsavedChanges }))()`);
    return [!clean.ekran.includes("Zażółć") && !clean.zmiany && !clean.cofnij && old.ekran === want && old.doZapisu === want && old.zmiany, { nowy: clean, stary: old.ekran.slice(0, 120), doZapisu: old.doZapisu.slice(0, 120) }];
  });
  await test("litery wpisywane bez przerwy w trakcie otwierania dużego pliku: w starym jest wszystko, co było widać", async () => {
    const big = Buffer.from(await js(`(async () => { await ensureDocLibs(); const z = await JSZip.loadAsync(await (await fetch("docs/samples/sample.docx")).arrayBuffer()); const x = await z.file("word/document.xml").async("string"); const p = x.match(/<w:p[ >][\\s\\S]*?<\\/w:p>/)[0]; z.file("word/document.xml", x.replace(p, p.repeat(1500))); const b = await z.generateAsync({ type: "uint8array" }); let s = ""; b.forEach((c) => { s += String.fromCharCode(c); }); return btoa(s); })()`), "base64");
    await open("umowa.docx");
    const zero = await js(`__screen().split("\\n")[0]`);
    await js(`window.__keys = ""; document.addEventListener("keydown", (e) => { if (currentFileName === "umowa.docx" && e.key.length === 1) window.__keys += e.key; }, true)`); // to, co naciśnięto jeszcze przy starym dokumencie
    await js(`document.addEventListener("dwb:doc-replaced", () => { window.__last = __screen(); }, { capture: true, once: true })`);
    await js(`__hold("renderDocxPreview")`); // pierwsze słowa na pewno trafiają w otwieranie, także na wolnym komputerze
    await pick("duzy.docx", big); await until(`window.__at`);
    let sent = "";
    for (let i = 0; i < 400 && (await js(`currentFileName`)) === "umowa.docx"; i++) { const w = `s${i} `; await type(w, 5); sent += w; if (i === 2) await js(`__release()`); }
    await ready("duzy.docx");
    const seen = await js(`window.__last.split("\\n")[0]`), inNew = await js(`__screen().includes("s0 ")`);
    await tab("umowa.docx");
    const first = await js(`__screen().split("\\n")[0]`);
    const typed = await js(`window.__keys`);
    return [first === seen && typed.length > 0 && sent.startsWith(typed) && first === typed + zero && !inNew, { typed: typed.length, sent: sent.length, first: first.slice(-80), seen: seen.slice(-80) }];
  });
  await test("dwa pliki otwarte szybko po sobie: każda karta ma swoją treść", async () => {
    const want = await before();
    await js(`(async () => { const f = async (n, s) => new File([await (await fetch("docs/samples/" + s + ".docx")).arrayBuffer()], n); const [b, c] = [await f("b.docx", "sample"), await f("c.docx", "links-sample")]; await Promise.all([ingestFile(b), ingestFile(c)]); })()`);
    await ready("c.docx");
    const names = await js(`dwbOpenDocs.list().map((d) => d.name).sort().join()`);
    if (names !== "b.docx,c.docx,umowa.docx") return [false, names];
    await tab("umowa.docx");
    const a = await js(`({ ekran: __screen(), zmiany: hasUnsavedChanges })`);
    return [a.ekran === want && a.zmiany, { a: a.ekran.slice(0, 80) }];
  });
  await test("Cofnij wciśnięte w trakcie otwierania działa na starym dokumencie i nie wstrzymuje otwarcia", async () => {
    await open("umowa.docx");
    const was = await js(`__screen()`);
    await type("Raz. ");
    await js(`__hold("renderDocxPreview")`);
    await pick("nowy.docx");
    await until(`window.__at`);
    await undoKey();
    await type("Dwa. ");
    const t0 = Date.now();
    await js(`__release()`);
    await ready("nowy.docx");
    const ms = Date.now() - t0;
    await tab("umowa.docx");
    const now = await js(`__screen()`);
    return [now === `Dwa. ${was}` && ms < 4500, { now: now.slice(0, 60), ms }];
  });
  await test("szkic po awarii ma też litery wpisane w trakcie otwierania", async () => {
    await js(`dwbDrafts.recoverable().then((l) => Promise.all(l.map((r) => dwbDrafts.drop(r))))`); // szkice z poprzednich przypadków
    await open("umowa.docx");
    await type("Przed. ");
    await js(`__hold("renderDocxPreview")`);
    await pick("nowy.docx");
    await until(`window.__at`);
    await type("Po. ");
    await js(`__release()`);
    await ready("nowy.docx");
    await js(`dwbDrafts._flush()`);
    // „awaria”: strona wstaje od nowa, karta z pamięci przepadła. WebKit na CI sam potrafi przerwać przeładowanie własnym błędem:
    // to też awaria, więc strona wstaje drugi raz, a szkic dalej ma być
    await page.reload({ waitUntil: "load" }).catch((e) => { if (!/internal error/i.test(String(e))) throw e; return page.reload({ waitUntil: "load" }); });
    const recs = await js(`dwbDrafts.recoverable().then((l) => l.map((r) => ({ id: r.id, name: r.fileName })))`);
    if (recs.length !== 1 || recs[0].name !== "umowa.docx") return [false, recs];
    await js(`dwbDrafts.restore(${JSON.stringify(recs[0].id)})`);
    await until(`currentFileName === "umowa.docx" && !inlineLocksPending`);
    const got = await js(`docCanvasEl.querySelector(".docx-preview-host p").textContent`);
    return [got.startsWith("Przed. Po. ") && (await js(`hasUnsavedChanges`)), got.slice(0, 60)];
  });

  await test("litery wpisane, gdy praca się składa, a składanie się nie udaje: stary dokument zostaje na ekranie", async () => {
    await open("umowa.docx");
    const was = await js(`__screen()`);
    await type("Przed. ");
    await js(`__hold("buildPatchedDocx")`);
    await pick("nowy.docx"); await until(`window.__at`);
    await type("OSTATNIE ");
    await js(`(() => { __release(); const o = buildPatchedDocx; buildPatchedDocx = async (...a) => { if (JSON.stringify(a[1]).includes("OSTATNIE")) throw new Error("nie da się złożyć"); return o(...a); }; })()`);
    await until(`__toasts.length > 1 || currentFileName === "nowy.docx"`); await page.waitForTimeout(500); await idle();
    const s = await js(`({ plik: currentFileName, ekran: __screen(), zmiany: hasUnsavedChanges })`);
    return [s.plik === "umowa.docx" && s.ekran === `Przed. OSTATNIE ${was}` && s.zmiany, { ...s, ekran: s.ekran.slice(0, 60) }];
  });
  await test("szkic zapisanego dokumentu znika, choć zaraz potem otwarto następny plik", async () => {
    await js(`dwbDrafts.recoverable().then((l) => Promise.all(l.map((r) => dwbDrafts.drop(r))))`);
    await open("umowa.docx");
    await type("Raz. ");
    // zapis szkicu jeszcze trwa (duży plik, szyfrowanie)
    await js(`(() => { const { lock, sealData, seal } = dwbPass; let go; const gate = new Promise((r) => { go = r; }); window.__at = false; window.__release = () => go();
      dwbPass.lock = () => ({}); dwbPass.seal = async (b) => b; dwbPass.sealData = async () => { Object.assign(dwbPass, { lock, sealData }); window.__at = true; await gate; setTimeout(() => { dwbPass.seal = seal; }, 500); return null; };
      dwbDrafts.saveImmediately(); })()`);
    await until(`window.__at`);
    await js(`(async () => { await mergeInlineEditsIntoBytes(); setDirtyState(false); })()`); // „Zapisano”
    await pick("nowy.docx"); await until(`currentFileName === "nowy.docx"`);
    await js(`__release()`); await ready("nowy.docx"); await js(`dwbDrafts._flush()`); await page.waitForTimeout(300); await js(`dwbDrafts._flush()`);
    const left = await js(`dwbDrafts.recoverable().then((l) => l.map((r) => r.fileName))`);
    return [!left.length, left];
  });
  for (const [answer, step] of [["discard", "pytanie"], ["save", "zapis"]]) await test(`zamykanie karty, a w tym czasie (${step}) wszedł następny plik: następny zostaje otwarty`, async () => {
    await js(`(async () => { const b = await (await fetch("docs/samples/headings-sample.docx")).arrayBuffer(); window.__h = __disk("umowa.docx", new Uint8Array(b)); await ingestFile(new File([b], "umowa.docx"), { handle: __h }); })()`);
    await ready("umowa.docx"); await edit(); await type("Raz. ");
    await js(`(() => { let go; const gate = new Promise((r) => { go = r; }); window.__asks = false; window.__go = go;
      if ("${step}" === "pytanie") window.askSaveChanges = async () => { window.__asks = true; await gate; return "${answer}"; };
      else { window.askSaveChanges = async () => "save"; const o = saveDocument; saveDocument = async (...a) => { const r = await o(...a); window.__asks = true; await gate; return r; }; } })()`);
    await js(`(() => { window.__closed = null; requestCloseDocument().then((x) => { window.__closed = x; }); })()`);
    await until(`window.__asks`);
    await pick("nowy.docx"); await ready("nowy.docx");
    await js(`__go()`); await until(`window.__closed !== null`); await idle();
    const s = await js(`({ zamkniete: window.__closed, plik: currentFileName, karty: dwbOpenDocs.list().map((d) => d.name).join() })`);
    return [s.plik === "nowy.docx" && !s.zamkniete && s.karty.includes("nowy.docx"), s];
  });

  // ── dokument wygląda na zapisany, choć nie jest ──
  await test("powrót na niezapisaną kartę: wpisanie i skasowanie litery albo Cofnij nie robi z niej zapisanej", async () => {
    await before();
    await pick("nowy.docx"); await ready("nowy.docx");
    await tab("umowa.docx"); await edit();
    await type("x"); await page.keyboard.press("Backspace"); await page.waitForTimeout(1200);
    const a = await js(`hasUnsavedChanges`);
    await js(`dwbUndo.breakTyping()`); await type("y"); await undoKey(); await idle(); await undoKey(); await idle(); await page.waitForTimeout(900);
    const b = await js(`hasUnsavedChanges`), text = await js(`__screen()`);
    return [a && b && text.startsWith(SENTENCE), { a, b, text: text.slice(0, 60) }];
  });
}, ["komputer", "telefon", "iPad"]);
