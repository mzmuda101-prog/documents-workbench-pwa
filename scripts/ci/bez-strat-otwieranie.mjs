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
}, ["komputer", "telefon", "iPad"]);
