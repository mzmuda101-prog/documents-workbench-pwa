// Skasowanie całego akapitu nie może zgubić tego, co dzieje się obok: przypis znika razem z odnośnikiem, śledzenie zmian i licznik
// słów widzą zmianę, Cofnij to jeden krok, prawdziwe łamania wiersza zostają, format nie przechodzi do innego dokumentu.
import { createRequire } from "node:module";
import { readFileSync } from "node:fs";

const { createTestPage, bootApp, waitDocReady } = createRequire(import.meta.url)("../docx-test-helpers.js");
const run = (text, rpr = "") => `<w:r>${rpr ? `<w:rPr>${rpr}</w:rPr>` : ""}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const para = (...runs) => `<w:p>${runs.join("")}</w:p>`;
const list = '<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>';
const bad = [];
let total = 0;

await Promise.all((process.env.ENGINE ? [process.env.ENGINE] : ["webkit", "chromium"]).map(async (engine) => {
  const { browser, page, errors } = await createTestPage({ width: 1280, height: 900 }, { engine });
  page.setDefaultTimeout(10000);
  await bootApp(page);
  await page.evaluate(() => { composeUi.createNew("blank"); });
  await waitDocReady(page);
  await page.evaluate(() => { appFrame.setReadOnly(false); window.__nowy = originalFileBytes; });
  const idle = async () => {
    await page.waitForFunction(() => document.getElementById("loadingOverlay")?.classList.contains("hidden") && !inlineLocksPending && !inlineStructuralPending && !typingHeld() && !dwbUndo.isBusy());
    await page.evaluate(async () => { do await new Promise((r) => requestAnimationFrame(() => setTimeout(r))); while (formatSyncRaf); });
  };
  const load = async (bytes) => {
    await page.evaluate(async (b64) => {
      pendingDocEdits = [];
      await reloadFromBytes(b64 ? Uint8Array.from(atob(b64), (c) => c.charCodeAt(0)) : window.__nowy);
      document.dispatchEvent(new CustomEvent("dwb:doc-replaced"));
      window.setDirtyState(false);
      appFrame.setReadOnly(false);
    }, bytes || "");
    await idle();
  };
  const body = async (xml) => {
    await load(await page.evaluate(async (xml) => {
      const zip = await JSZip.loadAsync(window.__nowy);
      const doc = await zip.file("word/document.xml").async("string");
      zip.file("word/document.xml", doc.replace(/(<w:body>)[\s\S]*?(<w:sectPr)/, `$1${xml}$2`));
      return zip.generateAsync({ type: "base64" });
    }, xml));
  };
  // zaznacza akapit i (albo jego część od znaku a do b) i czeka, aż apka to zauważy
  const select = async (i, a = 0, b = null) => {
    await page.evaluate(([i, a, b]) => {
      const p = collectPreviewParagraphElements(docPreviewHost())[i];
      placeCaret(p, 0);
      if (b == null) { getSelection().selectAllChildren(p); return; }
      const [s, e] = [resolveTextPosition(p, a), resolveTextPosition(p, b)];
      getSelection().setBaseAndExtent(s.node, s.offset, e.node, e.offset);
    }, [i, a, b]);
    await idle();
  };
  const press = async (key) => { await page.keyboard.press(key); await idle(); };
  const type = async (text) => { await page.keyboard.type(text); await idle(); };
  const file = () => page.evaluate(async () => (await getDocumentXmlString(await buildDocumentForSave())).match(/<w:body>[\s\S]*/)[0]);
  const look = () => page.evaluate(() => ({ b: document.getElementById("fmtBold").classList.contains("is-on"), size: document.getElementById("fmtFontSize").value, undo: dwbUndo.canUndo(), dirty: hasUnsavedChanges, words: document.getElementById("statusWords").textContent, paras: collectPreviewParagraphElements(docPreviewHost()).map((p) => p.textContent.replace(/\uFEFF/g, "")) }));
  const same = (what, is, want) => { if (JSON.stringify(is) !== JSON.stringify(want)) throw new Error(`${what}: jest ${JSON.stringify(is)}, ma być ${JSON.stringify(want)}`); };

  const cases = {
    "przypis znika razem ze skasowanym akapitem": async () => {
      await load(readFileSync("docs/samples/notes-sample.docx").toString("base64"));
      const notes = () => page.evaluate(() => document.querySelectorAll("ol.dwb-notes > li[data-dwb-note]").length);
      const before = await notes();
      await select(1);
      await press("Backspace");
      await page.waitForFunction((n) => document.querySelectorAll("ol.dwb-notes > li[data-dwb-note]").length === n, before - 1, { timeout: 3000 }).catch(() => {});
      await idle();
      same("przypisów", await notes(), before - 1);
    },
    ...Object.fromEntries([["zwykły", para(run("abc")) + para(run("x"))], ["jedyny", para(run("abc", "<w:b/>"))], ["punkt listy", `${list}${run("abc")}</w:p>` + para(run("x"))]].flatMap(([name, xml]) => ["Backspace", "Delete"].map((key) => [`${name} akapit, ${key}: jeden krok Cofnij`, async () => {
      await body(xml);
      await select(0);
      await press(key);
      same("tekst", (await look()).paras[0], "");
      await page.evaluate(() => dwbUndo.undo());
      await idle();
      const s = await look();
      same("po Cofnij", [s.paras[0], s.undo, s.dirty], ["abc", false, false]);
    }]))),
    "format skasowanego tekstu nie przechodzi do nowego dokumentu": async () => {
      await body(para(run("gruby", "<w:b/>")));
      await select(0);
      await press("Backspace");
      await load();
      await page.evaluate(() => { const p = collectPreviewParagraphElements(docPreviewHost())[0]; placeCaret(p, 0); for (const t of ["compositionstart", "compositionend"]) p.dispatchEvent(new CompositionEvent(t, { bubbles: true, data: "" })); });
      await idle();
      same("B", (await look()).b, false);
      await type("nowy");
      same("w pliku pogrubione", /<w:b\b/.test(await file()), false);
    },
    "nagłówek skasowany z początkiem następnego akapitu": async () => {
      await body(para(run("Tytuł", '<w:b/><w:sz w:val="32"/>')) + para(run("zwykły tekst")));
      await page.evaluate(() => { const ps = collectPreviewParagraphElements(docPreviewHost()); const [a, b] = [resolveTextPosition(ps[0], 0), resolveTextPosition(ps[1], 3)]; placeCaret(ps[0], 0); getSelection().setBaseAndExtent(a.node, a.offset, b.node, b.offset); });
      await idle();
      await press("Backspace");
      const { b, size } = await look();
      same("przyciski", [b, size], [false, "12"]);
      await type("Nowy ");
      const xml = await file();
      same("w pliku", [/Nowy kły tekst/.test(xml.replace(/<[^>]+>/g, "")), /<w:b\b|w:val="32"/.test(xml)], [true, false]);
    },
    "przypis: przycisk mówi prawdę po skasowaniu grubego słowa": async () => {
      await load(readFileSync("docs/samples/notes-sample.docx").toString("base64"));
      await page.evaluate(() => { const p = document.querySelector("ol.dwb-notes p[data-note-key][contenteditable='true']"); placeCaret(p, 999); });
      const bold = () => page.evaluate(() => { const n = getSelection().anchorNode; const w = document.createTreeWalker(n.nodeType === 1 ? n : n.parentElement.closest("p"), NodeFilter.SHOW_TEXT); let t; while ((t = w.nextNode()) && !/[XZ]/.test(t.data)); return t ? +getComputedStyle(t.parentElement).fontWeight >= 600 : null; });
      const toggle = () => page.evaluate(() => execInlineFormat("bold"));
      await type(" ");
      await toggle();
      await type("gru");
      for (let i = 0; i < 3; i++) await press("Backspace");
      const { b } = await look();
      await type("X");
      same("litera po skasowanym słowie", [b, await bold()], [true, true]);
      await page.evaluate(() => getSelection().modify("move", "forward", "lineboundary"));
      const len = await page.evaluate(() => { const p = getSelection().anchorNode.parentElement.closest("p"); return p.textContent.length - (p.querySelector(".note-mark")?.textContent.length || 0); });
      for (let i = 1; i < len; i++) await page.keyboard.press("Backspace");
      await idle();
      if ((await look()).b) await toggle();
      await press("Backspace");
      same("B wyłączone przed ostatnią literą", (await look()).b, false);
      await type("Z");
      same("litera w pustym przypisie", await bold(), false);
    },
    "łamania wiersza po Enterze zostają": async () => {
      await body(para(run("aX"), "<w:r><w:br/><w:br/></w:r>"));
      await page.evaluate(() => placeCaret(collectPreviewParagraphElements(docPreviewHost())[0], 1));
      await press("Enter");
      await select(1, 0, 1);
      await press("Backspace");
      same("łamań w pliku", (await file()).match(/<w:br\b/g)?.length, 2);
    },
    "skasowany akapit z łamaniem wiersza nie zostawia go w pliku": async () => {
      await body(para(run("a"), "<w:r><w:br/></w:r>", run("b")) + para(run("x")));
      await select(0);
      await press("Backspace");
      same("łamań w pliku", (await file()).match(/<w:br\b/g), null);
    },
    // na końcu: śledzenie zostaje włączone
    "śledzenie zmian i licznik słów widzą skasowany akapit": async () => {
      await body(para(run("Raz dwa trzy.")) + para(run("Cztery pięć sześć siedem.")) + para(run("Osiem.")));
      const words = (await look()).words;
      await page.evaluate(() => dwbTrack.start({ silent: true }));
      await idle();
      await select(1);
      await press("Backspace");
      await page.waitForFunction(() => dwbTrack.liveChanges().length, null, { timeout: 3000 }).catch(() => {});
      same("zmian", await page.evaluate(() => dwbTrack.liveChanges().length), 1);
      await page.waitForFunction((old) => document.getElementById("statusWords").textContent !== old, words, { timeout: 3000 }).catch(() => { throw new Error(`licznik słów stoi: ${words}`); });
    },
  };
  for (const [name, fn] of Object.entries(cases)) {
    total++;
    if (process.env.TRACE) console.log(engine, name);
    try {
      await fn();
      if (errors.length) throw new Error(`błędy strony: ${errors.splice(0).join("; ")}`);
    } catch (e) { bad.push(`${engine}, ${name}: ${e.message}`); errors.length = 0; }
  }
  await browser.close();
}));
if (bad.length) console.log(bad.map((b) => `FAIL ${b}`).join("\n"));
console.log(`${total - bad.length} z ${total} dobrze`);
if (bad.length) process.exit(1);
