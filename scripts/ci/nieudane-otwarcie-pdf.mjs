// @ts-check
// Plik, którego nie da się otworzyć, nie rusza tego, co jest na ekranie: PDF zostaje w tym samym miejscu i powiększeniu,
// PDF z hasłem nie pyta drugi raz, a w dokumencie Worda zostaje historia Cofnij. Zawsze jest komunikat.
// ONLY=słowo — tylko pasujące przypadki, ENGINE=webkit — jedna przeglądarka.
import { suite, sample } from "../bez-strat-helpers.mjs";
import { pdf } from "../probny-pdf.mjs";

const PASS = "haslo1";
const GOOD = pdf(), LOCKED = pdf({ password: PASS });

await suite("nieudane-otwarcie-pdf", async ({ page, js, until, idle, ready, open, damaged, type, undoKey, tab, test }) => {
  const put = (/** @type {string} */ name, /** @type {Buffer} */ buffer) => page.setInputFiles("#fileInput", { name, mimeType: name.endsWith(".pdf") ? "application/pdf" : "", buffer });
  const told = async () => { await until(`__toasts.length > 0`); await idle(); };
  // odpowiedzi w oknie hasła: kolejne hasła, null = „Anuluj”
  const answers = (/** @type {(string | null)[]} */ list) => js(`(() => { dwbPdfViewer.setSavedMode("view"); window.__pw = ${JSON.stringify(list)}; window.__askedPw = 0; window.appPrompt = async () => { __askedPw++; return __pw.length ? __pw.shift() : null; }; })()`);
  const look = () => js(`({ plik: currentFileName, typ: currentFileType, zoom: Math.round(dwbPdfViewer.getZoom() * 100), miejsce: Math.round(docViewportEl.scrollTop), widok: document.body.classList.contains("is-pdf-view"), stron: document.querySelectorAll(".pdfv-page").length, karty: dwbOpenDocs.list().map((d) => d.name).join() })`);
  // PDF z hasłem otwarty, powiększony i przewinięty
  const reading = async () => {
    await answers([PASS]);
    await put("czytany.pdf", LOCKED); await ready("czytany.pdf");
    await until(`document.querySelectorAll(".pdfv-page").length === 5`);
    await js(`dwbPdfViewer.setZoom(1.5)`);
    await js(`docViewportEl.scrollTop = 1400`);
    await js(`(() => { document.querySelector(".pdfv-host").__same = true; __toasts.length = 0; })()`);
    return look();
  };

  // tenSam: podgląd nawet nie mrugnął. Word z urwaną treścią pada dopiero przy rysowaniu, więc tam PDF wraca narysowany od nowa.
  /** @type {[string, (string | null)[], () => Promise<[string, Buffer]>][]} */
  const FAILS = [
    ["uszkodzony PDF", [], async () => ["zly.pdf", Buffer.from("to nie jest PDF")]],
    ["PDF bez jednej strony", [], async () => ["zly.pdf", pdf({ brokenPage: 3 })]],
    ["inny PDF z hasłem i „Anuluj”", [null], async () => ["tajny.pdf", LOCKED]],
    ["uszkodzony Word", [], async () => ["zly.docx", await damaged("ucięty")]],
    ["Word z urwaną treścią", [], async () => ["zly.docx", await damaged("treść urwana w połowie")]],
  ];
  for (const [what, pw, file] of FAILS) await test(`otwarty PDF z hasłem, nieudane otwarcie (${what}): to samo miejsce i powiększenie, bez pytania o hasło`, async () => {
    const was = await reading();
    await answers(pw);
    await put(...(await file())); await told();
    const now = await look();
    const s = await js(`({ pytan: __askedPw, tenSam: !!document.querySelector(".pdfv-host")?.__same, dymki: __toasts })`);
    // podgląd dalej żyje: strona spoza ekranu rysuje się po przewinięciu
    await js(`docViewportEl.scrollTop = docViewportEl.scrollHeight`);
    await until(`/Strona 5/.test(document.querySelector('.pdfv-page[data-page="5"] .pdfv-text-layer')?.textContent || "")`, 250);
    return [JSON.stringify(now) === JSON.stringify(was) && was.miejsce === 1400 && was.zoom === 150 && s.pytan === pw.length && (s.tenSam || what === "Word z urwaną treścią") && s.dymki.length === 1, { was, now, ...s }];
  });
  await test("powrót na kartę PDF-a z hasłem nie pyta drugi raz i wraca w to samo miejsce", async () => {
    const was = await reading();
    await put("drugi.pdf", GOOD); await ready("drugi.pdf");
    const second = await look();
    await tab("czytany.pdf");
    const now = await look();
    return [second.stron === 5 && (await js(`__askedPw`)) === 1 && now.zoom === was.zoom && now.miejsce === was.miejsce, { was, now, pytan: await js(`__askedPw`) }];
  });
  for (const [what, pw, file] of FAILS.slice(0, 3)) await test(`otwarty Word, nieudane otwarcie (${what}): praca i Cofnij zostają, jest komunikat`, async () => {
    await open("umowa.docx");
    const zero = await js(`__screen()`);
    await type("Praca. ");
    await answers(pw); await js(`__toasts.length = 0`);
    await put(...(await file())); await told();
    const s = await js(`({ plik: currentFileName, ekran: __screen(), zmiany: hasUnsavedChanges, cofnij: dwbUndo.canUndo(), dymki: [...__toasts], karty: dwbOpenDocs.list().length })`);
    await undoKey(); await idle();
    const undone = await js(`__screen()`);
    return [s.plik === "umowa.docx" && s.ekran === `Praca. ${zero}` && s.zmiany && s.cofnij && s.dymki.length === 1 && s.karty === 1 && undone === zero, { ...s, ekran: s.ekran.slice(0, 40), undone: undone.slice(0, 40) }];
  });
  await test("dokument zamknięty w trakcie otwierania PDF-a: bez komunikatu o błędzie", async () => {
    await open("umowa.docx");
    await answers([]);
    // zamknięcie dokładnie wtedy, gdy pdf.js dostał plik i jeszcze go czyta
    await js(`(() => { const post = Worker.prototype.postMessage; Worker.prototype.postMessage = function (m, ...a) { const r = post.call(this, m, ...a); if (!window.__at && m?.action === "GetDocRequest") { window.__at = true; Promise.resolve().then(() => clearDocumentState()); } return r; }; __toasts.length = 0; })()`);
    await put("wolny.pdf", GOOD); await until(`window.__at`);
    await page.waitForTimeout(500); await idle();
    const s = await js(`({ plik: currentFileName, dymki: [...__toasts], nakladka: loadingOverlayEl.classList.contains("hidden") })`);
    return [!s.plik && !s.dymki.length && s.nakladka, s];
  });
  await test("nic nie otwarte, uszkodzony PDF: czysty ekran startowy i komunikat", async () => {
    await answers([]);
    await put("zly.pdf", pdf({ brokenPage: 1 })); await told();
    const s = await js(`({ plik: currentFileName, start: !emptyStateEl.classList.contains("hidden"), karty: dwbOpenDocs.list().length })`);
    await put("umowa.docx", sample("sample.docx")); await ready("umowa.docx");
    return [!s.plik && s.start && !s.karty, s];
  });
});
