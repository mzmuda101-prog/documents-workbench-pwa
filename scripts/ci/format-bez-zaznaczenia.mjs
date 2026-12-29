// Format włączony bez zaznaczenia w miejscach, których nie losuje pisanie-format: indeks górny w pustym akapicie, wyrównanie
// i odstępy pustego akapitu z formatem, okno „Czcionka…”, kilka wierszy wklejonych w przypisie, dwa linki jeden za drugim.
// Każdy przypadek na ekranie i w pliku. Chromium i WebKit.
import { createRequire } from "node:module";
import { fileURLToPath } from "node:url";

const { createTestPage, bootApp, waitDocReady } = createRequire(import.meta.url)("../docx-test-helpers.js");
const SAMPLE = fileURLToPath(new URL("../../docs/samples/notes-sample.docx", import.meta.url));
const LINK = (/** @type {string} */ t) => `<w:hyperlink w:anchor="${t}"><w:r><w:t>${t}</w:t></w:r></w:hyperlink>`;
const BODY = `<w:p><w:r><w:t>pierwszy</w:t></w:r></w:p><w:p/><w:p>${LINK("AAA")}${LINK("BBB")}</w:p>`;
let failed = 0;

/** @param {string} engine */
async function run(engine) {
  const { browser, page, errors } = await createTestPage({ width: 1280, height: 900 }, { engine });
  /** @param {string} name @param {boolean} ok @param {any} [detail] */
  const check = (name, ok, detail) => { if (!ok) failed++; console.log(`${ok ? "OK  " : "FAIL"} [${engine}] ${name}${ok ? "" : ` ${JSON.stringify(detail)}`}`); };
  const idle = async () => {
    await page.waitForFunction(() => document.getElementById("loadingOverlay")?.classList.contains("hidden") && !inlineLocksPending && !inlineStructuralPending && !typingHeld() && !dwbUndo.isBusy(), null, { timeout: 20000 });
    await page.evaluate(() => new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(() => setTimeout(r)))));
  };
  const caret = async (/** @type {number} */ i, o = 0) => { await page.evaluate(([i, o]) => placeCaret(collectPreviewParagraphElements(docPreviewHost())[i], o), [i, o]); await idle(); };
  const away = async () => { await caret(0, 3); await caret(1); };
  const reset = async () => {
    await page.evaluate(async (body) => {
      const zip = await JSZip.loadAsync(window.__plik);
      const xml = await zip.file("word/document.xml").async("string");
      zip.file("word/document.xml", xml.replace(/(<w:body>)[\s\S]*(<w:sectPr)/, `$1${body}$2`));
      pendingDocEdits = [];
      await reloadFromBytes(await zip.generateAsync({ type: "uint8array" }));
      document.dispatchEvent(new CustomEvent("dwb:doc-replaced"));
    }, BODY);
    await idle();
    await caret(1);
  };
  const reopen = async () => { await page.evaluate(async () => { const b = await buildDocumentForSave(); pendingDocEdits = []; await reloadFromBytes(b); document.dispatchEvent(new CustomEvent("dwb:doc-replaced")); }); await idle(); await caret(1); };
  // akapit nr 1: znak akapitu i fragmenty w pliku, ostatnia litera na ekranie, przyciski
  const look = () => page.evaluate(async () => {
    const x = new DOMParser().parseFromString(await getDocumentXmlString(await buildDocumentForSave()), "application/xml");
    const p = x.getElementsByTagNameNS(W_NS, "body")[0].getElementsByTagNameNS(W_NS, "p")[1];
    const names = (/** @type {Element | undefined} */ rpr) => (rpr ? [...rpr.children].map((n) => n.localName + (n.getAttributeNS(W_NS, "val") ? `=${n.getAttributeNS(W_NS, "val")}` : "")).join() : "");
    const mark = [...p.children].find((n) => n.localName === "pPr")?.getElementsByTagNameNS(W_NS, "rPr")[0];
    const live = collectPreviewParagraphElements(docPreviewHost())[1];
    const w = document.createTreeWalker(live, NodeFilter.SHOW_TEXT);
    let last = null;
    for (let n = w.nextNode(); n; n = w.nextNode()) if (n.data.replace(/\uFEFF/g, "")) last = n;
    const cs = last && getComputedStyle(last.parentElement);
    const on = (/** @type {string} */ id) => !!document.getElementById(id)?.classList.contains("is-on");
    return {
      mark: names(mark), runs: [...p.getElementsByTagNameNS(W_NS, "r")].map((r) => names(r.getElementsByTagNameNS(W_NS, "rPr")[0])).join("|"),
      sup: on("fmtSuper"), bold: on("fmtBold"), under: on("fmtUnderline"), data: live.dataset.dwbParaRpr || "",
      shown: cs ? { bold: +cs.fontWeight >= 600, pt: Math.round(parseFloat(cs.fontSize) * 0.75), align: cs.verticalAlign, deco: getComputedStyle(last.parentElement).textDecorationLine } : null,
    };
  });
  const paste = (/** @type {string} */ text) => page.evaluate((text) => {
    const clipboardData = new DataTransfer();
    clipboardData.setData("text/plain", text);
    document.activeElement?.dispatchEvent(new ClipboardEvent("paste", { clipboardData, bubbles: true, cancelable: true }));
  }, text);
  try {
    await bootApp(page);
    await page.setInputFiles("#fileInput", SAMPLE);
    await waitDocReady(page);
    await page.evaluate(() => { appFrame.setReadOnly(false); window.__plik = originalFileBytes; });
    await idle();

    // ── przypis: kilka wierszy ma format z przycisków ──
    const note = async (/** @type {string[]} */ on) => {
      await page.evaluate(([on]) => {
        const p = [...document.querySelectorAll("ol.dwb-notes p")].find((x) => x.textContent?.includes("Drugi akapit przypisu"));
        p.closest(".docx-edit-root").focus();
        placeCaret(p, 5);
        on.forEach((c) => execInlineFormat(c));
      }, [on]);
      await idle();
    };
    const noteLook = () => page.evaluate(async () => {
      const zip = await JSZip.loadAsync(await buildDocumentForSave());
      const x = new DOMParser().parseFromString(await zip.file("word/footnotes.xml").async("string"), "application/xml");
      const file = [...x.getElementsByTagNameNS(W_NS, "r")].filter((r) => /raz|dwa|trzy|cztery/.test(r.textContent || "")).map((r) => { const has = (/** @type {string} */ k) => { const e = r.getElementsByTagNameNS(W_NS, k)[0]; return !!e && !["0", "false"].includes(e.getAttributeNS(W_NS, "val") || ""); }; return `${r.textContent}:${has("b") ? "b" : ""}${has("i") ? "i" : ""}`; });
      const p = [...document.querySelectorAll("ol.dwb-notes p")].find((q) => q.textContent?.includes("raz"));
      const w = document.createTreeWalker(p, NodeFilter.SHOW_TEXT), screen = [];
      for (let n = w.nextNode(); n; n = w.nextNode()) if (/raz|dwa|trzy|cztery/.test(n.data)) { const cs = getComputedStyle(n.parentElement); screen.push(`${n.data}:${+cs.fontWeight >= 600 ? "b" : ""}${cs.fontStyle === "italic" ? "i" : ""}`); }
      return { screen: screen.join(), file: file.join() };
    });
    await note(["bold", "italic"]);
    await paste("raz\ndwa");
    await idle();
    const n1 = await noteLook();
    check("przypis: „raz” i „dwa” pogrubione kursywą na ekranie i w pliku", n1.screen === "raz:bi,dwa:bi" && /raz.*:bi/.test(n1.file) && !/:(,|$|b,|b$)/.test(n1.file), n1);
    // kursor w środku pogrubionego „dwa”: wyłączone B i I wyprowadza wklejkę z tego fragmentu
    await page.evaluate(() => { const p = [...document.querySelectorAll("ol.dwb-notes p")].find((q) => q.textContent?.includes("raz")); placeCaret(p, p.textContent.indexOf("dwa") + 1); execInlineFormat("bold"); execInlineFormat("italic"); });
    await idle();
    await paste("trzy\ncztery");
    await idle();
    const n2 = await noteLook();
    check("przypis: wyłączone B i I w środku pogrubionego słowa dotyczy obu wierszy", n2.screen === "raz:bi,trzy:,cztery:" && /trzy[^:]*:(,|$)/.test(n2.file), n2);

    // ── x² w pustym akapicie ──
    for (const [how, back] of /** @type {const} */ ([["powrót kursora", away], ["ponowne otwarcie", reopen]])) {
      await reset();
      await page.evaluate(() => toggleVertAlign("superscript"));
      await idle();
      await back();
      const a = await look();
      check(`x² w pustym akapicie, ${how}: przycisk wciśnięty`, a.sup && a.mark.includes("vertAlign=superscript"), a);
      await page.evaluate(() => toggleVertAlign("superscript"));
      await idle();
      const b = await look();
      check(`x², ${how}: jedno kliknięcie wyłącza`, !b.sup && !b.mark.includes("vertAlign") && !b.data.includes("vertAlign"), b);
      await page.keyboard.type("x");
      await idle();
      const c = await look();
      check(`x², ${how}: litera na zwykłej wysokości`, c.shown?.align === "baseline" && !c.runs.includes("vertAlign"), c);
    }

    // ── wyrównanie, wcięcie i odstępy nie gaszą formatu pustego akapitu ──
    for (const [name, act] of /** @type {[string, () => Promise<any>][]} */ ([
      ["wyśrodkowanie", () => page.evaluate(() => composeUi.applyAlign("center"))],
      ["wcięcie", () => page.evaluate(() => applyDocumentEdit({ op: "paraFormat", indices: [1], ind: { left: 720 } }))],
    ])) {
      await reset();
      await page.evaluate(() => { execInlineFormat("bold"); applyFontSizePt(24); });
      await idle();
      const xml = () => page.evaluate(async () => getDocumentXmlString(await buildDocumentForSave()));
      const was = await xml();
      await act();
      await idle();
      check(`${name}: zmieniło plik`, was !== await xml());
      await away();
      const a = await look();
      check(`pusty akapit B 24 pt, ${name}: B zostaje wciśnięte`, a.bold && a.mark.includes("sz=48"), a);
      await page.keyboard.type("x");
      await idle();
      const b = await look();
      check(`pusty akapit B 24 pt, ${name}: litera gruba 24 pt`, !!b.shown?.bold && b.shown.pt === 24 && b.runs.includes("sz=48"), b);
    }

    // ── okno „Czcionka…” zdejmuje cechę włączoną przed chwilą ──
    await reset();
    await page.evaluate(() => execInlineFormat("underline"));
    await idle();
    await page.keyboard.press(`${process.platform === "darwin" ? "Meta" : "Control"}+d`);
    await page.waitForSelector(".ff-underline");
    const was = await page.inputValue(".ff-underline");
    await page.selectOption(".ff-underline", "");
    await page.click(".ff-ok");
    await idle();
    const u = await look();
    check("okno „Czcionka…”: zdjęte podkreślenie gasi przycisk", was === "single" && !u.under, { was, ...u });
    await page.keyboard.type("x");
    await idle();
    const v = await look();
    check("okno „Czcionka…”: litera bez podkreślenia", v.shown?.deco === "none" && !v.runs.includes("u="), v);

    // ── dwa linki jeden za drugim: na styku pisze się między nimi ──
    for (const side of [0, 1]) {
      await reset();
      await page.evaluate((side) => { const a = collectPreviewParagraphElements(docPreviewHost())[2].querySelectorAll("a"); const w = document.createTreeWalker(a[side], NodeFilter.SHOW_TEXT); const n = w.nextNode(); getSelection().collapse(n, side ? 0 : n.length); }, side);
      await idle();
      await page.keyboard.type("x");
      await idle();
      const l = await page.evaluate(async () => {
        const x = new DOMParser().parseFromString(await getDocumentXmlString(await buildDocumentForSave()), "application/xml");
        return { screen: [...collectPreviewParagraphElements(docPreviewHost())[2].querySelectorAll("a")].map((a) => a.textContent).join(), text: collectPreviewParagraphElements(docPreviewHost())[2].textContent, file: [...x.getElementsByTagNameNS(W_NS, "hyperlink")].map((a) => a.textContent).join() };
      });
      check(`dwa linki obok siebie, kursor ${side ? "na początku drugiego" : "na końcu pierwszego"}: litera poza linkami`, l.text === "AAAxBBB" && l.screen === "AAA,BBB" && l.file === "AAA,BBB", l);
    }
    check("bez błędów strony", !errors.length, errors);
  } catch (e) {
    failed++;
    console.log(`FAIL [${engine}] ${e instanceof Error ? e.stack : e}`);
  } finally { await browser.close(); }
}

await Promise.all(["chromium", "webkit"].map(run));
if (failed) process.exit(1);
