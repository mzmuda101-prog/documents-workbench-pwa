// @ts-check
// Plik, którego nie da się otworzyć, nie rusza tego, co jest na ekranie: PDF zostaje w tym samym miejscu i powiększeniu,
// PDF z hasłem nie pyta drugi raz, a w dokumencie Worda zostaje historia Cofnij. Zawsze jest komunikat.
// ONLY=słowo — tylko pasujące przypadki, ENGINE=webkit — jedna przeglądarka.
import { createHash } from "node:crypto";
import { suite, sample } from "../bez-strat-helpers.mjs";

const PASS = "haslo1";
const PAD = Buffer.from("28BF4E5E4E758A4164004E56FFFA01082E2E00B6D0683E802F0CA9FE6453697A", "hex");
const md5 = (/** @type {Buffer} */ b) => createHash("md5").update(b).digest();
const rc4 = (/** @type {Buffer} */ key, /** @type {Buffer} */ data) => {
  const s = [...Array(256).keys()];
  for (let i = 0, j = 0; i < 256; i++) { j = (j + s[i] + key[i % key.length]) & 255; [s[i], s[j]] = [s[j], s[i]]; }
  let i = 0, j = 0;
  return Buffer.from(data.map((b) => { i = (i + 1) & 255; j = (j + s[i]) & 255; [s[i], s[j]] = [s[j], s[i]]; return b ^ s[(s[i] + s[j]) & 255]; }));
};
/** PDF z kilkoma stronami; password = szyfrowanie RC4 40 bit, brokenPage = ta strona wskazuje na obiekt, którego nie ma. */
const pdf = (/** @type {{ pages?: number, password?: string, brokenPage?: number }} */ { pages = 5, password = "", brokenPage = 0 } = {}) => {
  const id = md5(Buffer.from("dwb")), n = 2 + pages * 2;
  const owner = rc4(md5(PAD).subarray(0, 5), PAD);
  const padded = Buffer.concat([Buffer.from(password, "latin1"), PAD]).subarray(0, 32);
  const key = md5(Buffer.concat([padded, owner, Buffer.from([0xfc, 0xff, 0xff, 0xff]), id])).subarray(0, 5);
  /** @type {Buffer[]} */ const out = [];
  /** @type {number[]} */ const at = [];
  let size = 0;
  const add = (/** @type {string | Buffer} */ x) => { const b = Buffer.from(/** @type {any} */ (x), "latin1"); out.push(b); size += b.length; };
  const obj = (/** @type {number} */ num, /** @type {string} */ body, /** @type {Buffer | null} */ stream = null) => {
    at[num] = size;
    if (stream && password) stream = rc4(md5(Buffer.concat([key, Buffer.from([num, 0, 0, 0, 0])])).subarray(0, 10), stream);
    add(`${num} 0 obj\n${body}\n`); if (stream) { add("stream\n"); add(stream); add("\nendstream\n"); } add("endobj\n");
  };
  add("%PDF-1.4\n");
  obj(1, "<< /Type /Catalog /Pages 2 0 R >>");
  obj(2, `<< /Type /Pages /Count ${pages} /Kids [${Array.from({ length: pages }, (_, i) => `${i + 1 === brokenPage ? 999 : 3 + i * 2} 0 R`).join(" ")}] >>`);
  for (let i = 0; i < pages; i++) {
    const text = Buffer.from(`BT /F1 24 Tf 72 700 Td (Strona ${i + 1}) Tj ET`);
    obj(3 + i * 2, `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] /Resources << /Font << /F1 << /Type /Font /Subtype /Type1 /BaseFont /Helvetica >> >> >> /Contents ${4 + i * 2} 0 R >>`);
    obj(4 + i * 2, `<< /Length ${text.length} >>`, text);
  }
  if (password) obj(n + 1, `<< /Filter /Standard /V 1 /R 2 /O <${owner.toString("hex")}> /U <${rc4(key, PAD).toString("hex")}> /P -4 >>`);
  const count = at.length, start = size;
  add(`xref\n0 ${count}\n0000000000 65535 f \n${at.slice(1).map((o) => `${String(o).padStart(10, "0")} 00000 n \n`).join("")}`);
  add(`trailer\n<< /Size ${count} /Root 1 0 R /ID [<${id.toString("hex")}> <${id.toString("hex")}>]${password ? ` /Encrypt ${n + 1} 0 R` : ""} >>\nstartxref\n${start}\n%%EOF\n`);
  return Buffer.concat(out);
};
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
