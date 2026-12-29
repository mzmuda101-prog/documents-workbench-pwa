// „Cofnij” na telefonie (pasek na dole i nagłówek, 390x844) nie jest szare, gdy jest co cofnąć: losowe pisanie, formaty, Enter,
// wklejanie, przypis, karty dokumentów, tryby i arkusz poleceń w Chromium i WebKit. Wzorzec niezależny od stosu Cofnij: treść
// dokumentu inna niż po otwarciu = przycisk czynny; przycisk nieczynny = treść jak po otwarciu. Na końcu cofanie palcem do początku.
// Dłużej: SEEDS=1-60 STEPS=40.
import { createRequire } from "node:module";
import { fileURLToPath } from "node:url";

const { createTestPage, bootApp, waitDocReady } = createRequire(import.meta.url)("../docx-test-helpers.js");
const [from, to = from] = (process.env.SEEDS || "1-6").split("-").map(Number);
const STEPS = +(process.env.STEPS || 25);
const FILES = ["sample", "links-sample"].map((n) => fileURLToPath(new URL(`../../docs/samples/${n}.docx`, import.meta.url)));

/** @param {number} a @returns {() => number} */
const mulberry = (a) => () => { a = (a + 0x6d2b79f5) | 0; let t = Math.imul(a ^ (a >>> 15), 1 | a); t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t; return ((t ^ (t >>> 14)) >>> 0) / 4294967296; };

/** @param {string} engine @param {number[]} seeds @returns {Promise<string[]>} opisy porażek */
async function run(engine, seeds) {
  const { browser, page, errors } = await createTestPage({ width: 390, height: 844 }, { engine, context: { isMobile: true, hasTouch: true } });
  const bad = [];
  const idle = () => page.waitForFunction(() => document.getElementById("loadingOverlay")?.classList.contains("hidden") !== false && !inlineLocksPending && !inlineStructuralPending && !typingHeld() && !dwbUndo.isBusy(), null, { timeout: 20000 });
  const look = () => page.evaluate(async () => {
    await new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(() => setTimeout(r))));
    const b = document.querySelector('#phCmd .ph-strip [data-act="click:#undoBtn"]');
    return {
      text: collectPreviewParagraphElements(docPreviewHost()).map((p) => p.textContent.replace(/\uFEFF/g, "")).join("¶"),
      off: { pasek: b?.getAttribute("aria-disabled") !== "false", nagłówek: /** @type {HTMLButtonElement} */ (document.getElementById("phUndoBtn")).disabled },
    };
  });
  for (const seed of seeds) {
    const R = mulberry(seed * 7919);
    /** @template T @param {T[]} l @returns {T} */
    const pick = (l) => l[Math.floor(R() * l.length)];
    const log = [];
    try {
      await page.evaluate(() => { try { localStorage.clear(); } catch { /* pierwsze wejście */ } }).catch(() => {});
      await bootApp(page);
      await page.setInputFiles("#fileInput", FILES); // dwie karty: Cofnij każdej sięga do jej otwarcia, także po powrocie
      await page.waitForFunction(() => dwbOpenDocs.list().length === 2);
      let start = "";
      /** @type {Record<string, string>} */
      const starts = {}; // treść każdej karty po otwarciu
      const turn = async () => {
        await page.evaluate(async () => { await dwbOpenDocs._idle(); await dwbOpenDocs.switchTo(dwbOpenDocs.list().find((d) => !d.active).id); });
        await waitDocReady(page);
        await page.evaluate(() => appFrame.setReadOnly(false));
        await idle();
        start = starts[await page.evaluate(() => currentFileName)] ??= (await look()).text;
      };
      await turn();
      const caret = () => page.evaluate((x) => {
        const ps = collectPreviewParagraphElements(docPreviewHost()).filter((p) => p.classList.contains("docx-editable-p"));
        const p = ps[Math.floor(x * ps.length)];
        p.scrollIntoView({ block: "center" });
        placeCaret(p, 99);
      }, R());
      /** @type {Record<string, () => Promise<any>>} */
      const ops = {
        pisz: () => page.keyboard.type(pick(["a", "Ala ma", " ", "x y"])),
        kasuj: () => page.keyboard.press("Backspace"),
        enter: () => page.keyboard.press("Enter"),
        B: () => page.locator('#phCmd .ph-strip [data-act="click:#fmtBold"]').tap(),
        wklej: () => page.evaluate((text) => {
          const clipboardData = new DataTransfer();
          clipboardData.setData("text/plain", text);
          (document.activeElement || document.body).dispatchEvent(new ClipboardEvent("paste", { clipboardData, bubbles: true, cancelable: true }));
        }, pick(["raz", "raz\ndwa"])),
        kursor: caret,
        tryb: async () => { await page.evaluate(() => appFrame.setReadOnly(true)); await look(); await page.evaluate(() => appFrame.setReadOnly(false)); await caret(); },
        arkusz: async () => { await page.locator("#phCmd .ph-tsw").tap(); await page.locator(`#phCmd .ph-chip[data-tab="${pick(["insert", "home"])}"]`).tap(); await page.locator('#phCmd .ph-chip[data-tab="home"]').tap(); await page.locator("#phCmd .ph-done").tap(); await caret(); },
        karta: async () => { await turn(); await caret(); },
        zapis: () => page.evaluate(async () => { await buildDocumentForSave(); }),
        cofnij: async () => { if (!(await look()).off.pasek) await page.locator('#phCmd .ph-strip [data-act="click:#undoBtn"]').tap(); },
        ponów: () => page.evaluate(() => (dwbUndo.canRedo() ? dwbUndo.redo() : null)),
      };
      const check = async () => {
        let s = await look();
        if (s.text !== start && (s.off.pasek || s.off.nagłówek)) { await page.waitForTimeout(200); s = await look(); } // przycisk nadąża o klatkę później niż tekst
        for (const [where, off] of Object.entries(s.off)) if (off && s.text !== start) throw new Error(`${where}: „Cofnij” szare, a jest co cofnąć`);
      };
      await caret();
      for (let i = 0; i < STEPS; i++) {
        const op = pick(["pisz", "pisz", "pisz", "pisz", "kasuj", "enter", "B", "wklej", "kursor", "tryb", "arkusz", "karta", "zapis", "cofnij", "cofnij", "ponów"]);
        log.push(op);
        await ops[op]();
        await check(); // też w trakcie pracy w tle
        await idle();
        await check();
      }
      for (let i = 0; i < 200 && !(await look()).off.pasek; i++) { await page.locator('#phCmd .ph-strip [data-act="click:#undoBtn"]').tap(); await idle(); }
      if ((await look()).text !== start) throw new Error("po cofnięciu wszystkiego treść inna niż po otwarciu");
      if (errors.length) throw new Error(`błędy strony: ${errors.splice(0).join("; ")}`);
    } catch (e) {
      bad.push(`FAIL ${engine}, ziarno ${seed}: ${e instanceof Error ? e.message.split("\n")[0] : e} | ${log.join(" ")}`);
    }
  }
  try {
    // pole tekstowe z pliku: litery są w osobnym okienku, a „Cofnij” ma je widzieć od pierwszej
    const file = await page.evaluate(async () => {
      await composeUi.createNew("blank");
      await waitDocReady();
      appFrame.setReadOnly(false);
      placeCaret(collectPreviewParagraphElements(docPreviewHost())[0], 0);
      await dwbTextbox.insert();
      dwbTextbox.finishEdit();
      await dwbTextbox.pending();
      return Array.from(await buildDocumentForSave());
    });
    await page.setInputFiles("#fileInput", { name: "pole.docx", mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document", buffer: Buffer.from(file) });
    await page.waitForFunction(() => dwbOpenDocs.list().some((d) => d.active && d.name === "pole.docx"));
    await waitDocReady(page);
    await page.evaluate(() => appFrame.setReadOnly(false));
    await idle();
    const text = () => page.evaluate(() => document.querySelector(".docx-preview-host .dwb-tb")?.textContent.replace(/\uFEFF/g, "").trim());
    const before = await text();
    if (!(await look()).off.pasek) throw new Error("pole tekstowe: „Cofnij” czynne od razu po otwarciu");
    const box = await page.locator(".docx-preview-host .dwb-tb").boundingBox();
    if (!box) throw new Error("pole tekstowe: nie ma go na ekranie");
    for (const how of ["click", "dblclick"]) { // samo zaznaczone pole: pierwsza litera otwiera pisanie
      await page.mouse[how](box.x + box.width / 2, box.y + box.height / 2);
      if (how === "dblclick") await page.locator(".dwb-tb-editor").waitFor();
      await page.keyboard.type(how === "click" ? "a" : "nowe");
      await page.locator(".dwb-tb-editor").waitFor();
      const { off } = await look();
      if (off.pasek || off.nagłówek) throw new Error(`pole tekstowe (${how}): „Cofnij” szare w trakcie pisania`);
      await page.locator('#phCmd .ph-strip [data-act="click:#undoBtn"]').tap();
      await page.waitForFunction(() => !document.querySelector(".dwb-tb-editor"));
      await idle();
      if ((await text()) !== before) throw new Error(`pole tekstowe (${how}): po „Cofnij” jest „${await text()}”, ma być „${before}”`);
      if (!(await look()).off.pasek) throw new Error(`pole tekstowe (${how}): „Cofnij” czynne, choć nie ma co cofnąć`);
      await page.evaluate(() => placeCaret(collectPreviewParagraphElements(docPreviewHost())[0], 0));
    }
  } catch (e) {
    bad.push(`FAIL ${engine}: ${e instanceof Error ? e.message.split("\n")[0] : e}`);
  }
  await browser.close();
  return bad;
}

const t0 = Date.now();
const seeds = Array.from({ length: to - from + 1 }, (_, i) => from + i);
const bad = (await Promise.all(["chromium", "webkit"].flatMap((e) => [0, 1].map((half) => run(e, seeds.filter((_, i) => i % 2 === half)))))).flat();
if (bad.length) console.log(bad.join("\n"));
console.log(`${seeds.length * 2 - bad.length} z ${seeds.length * 2} przebiegów dobrze (Chromium i WebKit, 390 px), ${Math.round((Date.now() - t0) / 1000)} s`);
if (bad.length) process.exit(1);
