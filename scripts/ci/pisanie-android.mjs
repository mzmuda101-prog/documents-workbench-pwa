// Pisanie z klawiatury Androida: słowo składa sama przeglądarka (IME), więc litery omijają „insertText”.
// Prawdziwa kompozycja przez CDP (Input.imeSetComposition / insertText); zwykłe klawisze Playwrighta tego nie pokażą.
// Nie może się stać: zgubiona albo podwojona litera, format na sąsiednim tekście, zepsute Cofnij, znak pomocniczy
// w dokumencie, kasowanie innej litery niż ta przed kursorem, „B” ruszające dokument, przewinięcie albo fokus.
import { createRequire } from "node:module";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";

const { createTestPage, bootApp, loadDocxFile } = createRequire(import.meta.url)("../docx-test-helpers.js");
const UA = "Mozilla/5.0 (Linux; Android 12; SM-A515F) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/140.0.0.0 Mobile Safari/537.36";
const phone = (userAgent) => [{ width: 390, height: 844 }, { context: { isMobile: true, hasTouch: true, deviceScaleFactor: 2, userAgent } }];
const PHONE = phone(UA);
const PHONE_DESKTOP_SITE = phone("Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/140.0.0.0 Safari/537.36"); // „Wersja na komputer”
const FILE = path.join(os.tmpdir(), `pisanie-android-${process.pid}.docx`);
const OTHER = path.join(os.tmpdir(), `pisanie-android-inny-${process.pid}.docx`);
let failed = 0;
const out = [];
const check = (name, ok, detail) => { if (!ok) failed++; out.push(`${ok ? "PASS" : "FAIL"} ${name}${ok ? "" : ` — ${JSON.stringify(detail)}`}`); };

const run = (text, rpr = "") => `<w:r>${rpr ? `<w:rPr>${rpr}</w:rPr>` : ""}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const cell = (p) => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${p}</w:tc>`;
const [PLAIN, BOLD, EMPTY, CELL, CELL_BIG, LAST, LINK, FEFF, UNDER, BIG, SOFT, , MIXED] = [0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12];
const BODY = `<w:p>${run("abc def ghi")}</w:p><w:p>${run("gruby tekst", "<w:b/>")}</w:p><w:p/>
<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid><w:tr>${cell("<w:p/>")}${cell('<w:p><w:pPr><w:rPr><w:sz w:val="36"/></w:rPr></w:pPr></w:p>')}</w:tr></w:tbl>
<w:p>${run("ostatni")}</w:p><w:p>${run("przed ")}<w:hyperlink w:anchor="x">${run("link", '<w:color w:val="0000FF"/>')}</w:hyperlink>${run(" po")}</w:p>
<w:p>${run("a\uFEFFb")}</w:p><w:p>${run("pod kreską", '<w:u w:val="single"/>')}</w:p><w:p><w:pPr><w:rPr><w:sz w:val="36"/></w:rPr></w:pPr></w:p>
<w:p>${run("wers")}<w:r><w:br/></w:r></w:p><w:p>${run("koniec")}</w:p>
<w:p>${run("abc ")}${run("A ", '<w:sz w:val="48"/>')}${run("zo", '<w:b/><w:sz w:val="48"/>')}${run("abc")}</w:p>`;

async function session(viewport, opts, fn, label) {
  const { browser, page, errors } = await createTestPage(viewport, opts);
  try {
    await bootApp(page);
    if (!fs.existsSync(FILE)) {
      const b64 = await page.evaluate(async (body) => {
        await ensureDocLibs(false);
        const zip = await JSZip.loadAsync(await (await fetch("docs/samples/notes-sample.docx")).arrayBuffer());
        const doc = await zip.file("word/document.xml").async("string");
        zip.file("word/document.xml", doc.replace(/(<w:body>)[\s\S]*(<w:sectPr>)/, `$1${body}$2`));
        return zip.generateAsync({ type: "base64" });
      }, BODY);
      fs.writeFileSync(`${FILE}.tmp`, Buffer.from(b64, "base64"));
      fs.renameSync(`${FILE}.tmp`, FILE);
    }
    let opened = false;
    const cdp = await page.context().newCDPSession(page);
    const idle = () => page.waitForFunction(() => document.getElementById("loadingOverlay")?.classList.contains("hidden") && !inlineLocksPending && !inlineStructuralPending && !typingHeld() && !dwbUndo.isBusy(), null, { timeout: 20000 });
    const frame = () => page.evaluate(() => new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(() => r()))));
    const api = {
      page, idle, frame,
      open: async () => {
        if (!opened) {
          opened = true;
          await loadDocxFile(page, FILE);
          await page.evaluate(() => { appFrame.setReadOnly(false); window.__plik = originalFileBytes; });
          await page.waitForSelector(".docx-edit-root .docx-editable-p");
        } else { // ten sam plik od nowa, z pustą historią Cofnij
          await page.evaluate(async () => {
            pendingDocEdits = [];
            await reloadFromBytes(window.__plik);
            document.dispatchEvent(new CustomEvent("dwb:doc-replaced"));
            window.setDirtyState(false);
          });
        }
        await idle();
      },
      // kursor przed znakiem o numerze `at` (bez niego: na końcu)
      caret: async (i, at) => { await page.evaluate(([i, at]) => placeCaret(collectPreviewParagraphElements(docPreviewHost())[i], at ?? 1e6), [i, at]); await frame(); },
      fmt: async (name, ...args) => { await page.evaluate(([name, args]) => (name === "color" ? composeUi.applyColor("color", args[0]) : window[name](...args)), [name, args]); await idle(); await frame(); },
      // słowo litera po literze, bez zatwierdzenia; key229=false: klawiatura bez zapowiedzi klawiszem 229
      compose: async (word, { key229 = true, from = 1, replace = null } = {}) => {
        for (let n = from; n <= word.length; n++) {
          if (key229) await cdp.send("Input.dispatchKeyEvent", { type: "rawKeyDown", windowsVirtualKeyCode: 229, key: "Unidentified" });
          await cdp.send("Input.imeSetComposition", { text: word.slice(0, n), selectionStart: n, selectionEnd: n, ...(replace && n === from ? { replacementStart: replace[0], replacementEnd: replace[1] } : {}) });
        }
        await frame();
      },
      cancel: async () => { await cdp.send("Input.imeSetComposition", { text: "", selectionStart: 0, selectionEnd: 0 }); await frame(); }, // skasowane całe składane słowo
      commit: async (text) => { await cdp.send("Input.insertText", { text }); await frame(); },
      // kursor w środku składanego tekstu (japońska klawiatura)
      composeAt: async (text, k) => { await cdp.send("Input.imeSetComposition", { text, selectionStart: k, selectionEnd: k }); await frame(); },
      cpu: (rate) => cdp.send("Emulation.setCPUThrottlingRate", { rate }),
      // Tak kasuje klawiatura Androida: klawisz 229, zaznaczenie n znaków i skasowanie w JEDNYM kroku (strona nie widzi
      // „selectionchange” pomiędzy), a po `gap` ms już następna litera, bez czekania na stronę.
      androidDelete: async (n = 1, { then = null, composed = false, gap = 0, command = "deleteBackward", dir = "backward" } = {}) => {
        const key = (extra) => cdp.send("Input.dispatchKeyEvent", { type: "rawKeyDown", windowsVirtualKeyCode: 229, key: "Unidentified", ...extra });
        await key({});
        await page.evaluate(([n, dir]) => {
          window.__cicho = (e) => e.stopImmediatePropagation();
          window.addEventListener("selectionchange", window.__cicho, true);
          for (let i = 0; i < n; i++) getSelection().modify("extend", dir, "character");
        }, [n, dir]);
        const sent = [key({ commands: [command] })];
        if (then) {
          if (gap) await new Promise((r) => setTimeout(r, gap));
          sent.push(composed ? cdp.send("Input.imeSetComposition", { text: then, selectionStart: then.length, selectionEnd: then.length }) : cdp.send("Input.insertText", { text: then }));
        }
        await Promise.all(sent);
        await page.evaluate(() => window.removeEventListener("selectionchange", window.__cicho, true));
        await frame(); await idle(); await frame();
      },
      composing: () => page.evaluate(() => (typeof imeComposing === "function" ? imeComposing() : !!window.__dwbImeComposing)),
      // znak pomocniczy gdziekolwiek w dokumencie (poza akapitem, który ma U+FEFF z pliku)
      helperChar: () => page.evaluate((own) => collectPreviewParagraphElements(docPreviewHost()).some((p, i) => i !== own && p.textContent.includes("\uFEFF")), FEFF),
      text: (i) => page.evaluate((i) => collectPreviewParagraphElements(docPreviewHost())[i]?.textContent.replace(/\uFEFF/g, "¤").replace(/\u00a0/g, " "), i),
      cancel: async () => { await cdp.send("Input.imeSetComposition", { text: "", selectionStart: 0, selectionEnd: 0 }); await frame(); },
      // akapit na ekranie: [tekst, cechy] po kolei; U+FEFF widoczny jako „¤”
      runs: (i) => page.evaluate((i) => {
        const p = collectPreviewParagraphElements(docPreviewHost())[i];
        const res = [];
        const w = document.createTreeWalker(p, NodeFilter.SHOW_TEXT);
        for (let n = w.nextNode(); n; n = w.nextNode()) {
          if (!n.data) continue;
          const f = flagsOfEl(n.parentElement), cs = getComputedStyle(n.parentElement);
          const key = [f.bold && "b", f.italic && "i", f.underline && "u", cs.color === "rgb(192, 0, 0)" && "red", Math.round(parseFloat(cs.fontSize) * 0.75) === 20 && "20pt", Math.round(parseFloat(cs.fontSize) * 0.75) === 18 && "18pt"].filter(Boolean).join("+");
          const text = n.data.replace(/\uFEFF/g, "¤").replace(/\u00a0/g, " ");
          if (res.length && res[res.length - 1][1] === key) res[res.length - 1][0] += text; else res.push([text, key]);
        }
        return JSON.stringify(res);
      }, i),
      // to samo z zapisanego pliku
      saved: async (i) => page.evaluate(async (i) => {
        const x = new DOMParser().parseFromString(await getDocumentXmlString(await buildDocumentForSave()), "application/xml");
        const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        const res = [];
        for (const r of x.getElementsByTagNameNS(W, "p")[i].getElementsByTagNameNS(W, "r")) {
          const val = (t) => { const e = r.getElementsByTagNameNS(W, t)[0]; return e ? e.getAttributeNS(W, "val") || "1" : ""; };
          const on = (t) => !["", "0", "false", "none"].includes(val(t));
          const key = [on("b") && "b", on("i") && "i", on("u") && "u", val("color") === "C00000" && "red", val("sz") === "40" && "20pt", val("sz") === "36" && "18pt"].filter(Boolean).join("+");
          const text = [...r.getElementsByTagNameNS(W, "t")].map((t) => t.textContent).join("").replace(/\uFEFF/g, "¤");
          if (!text) continue;
          if (res.length && res[res.length - 1][1] === key) res[res.length - 1][0] += text; else res.push([text, key]);
        }
        return JSON.stringify(res);
      }, i),
      // znaki przed kursorem i czy kreska kursora stoi za ostatnią literą
      at: () => page.evaluate(() => { const s = getSelection(), p = docCaretParagraph(document.activeElement), r = document.createRange(); r.setStart(p, 0); r.setEnd(s.anchorNode, s.anchorOffset); return r.toString().replace(/\uFEFF/g, "").replace(/\u00a0/g, " "); }),
      on: (id) => page.evaluate((id) => document.getElementById(id).classList.contains("is-on"), id),
      dirtyParas: () => page.evaluate(() => collectInlineParagraphEdits().length),
    };
    await fn(api);
    check(`${label}: bez błędów strony`, !errors.length, errors);
  } catch (err) {
    check(`${label}: test dobiegł do końca`, false, String(err.stack || err));
  } finally {
    await browser.close();
  }
}
const J = JSON.stringify;

// 1. Nagranie Mateusza: pusty akapit, „B”, litery z klawiatury
async function firstLetters({ page, open, caret, fmt, compose, commit, runs, saved, at, on, idle, frame }) {
  for (const key229 of [true, false]) {
    const how = key229 ? "" : " (klawiatura bez klawisza 229)";
    await open();
    await caret(EMPTY);
    await fmt("execInlineFormat", "bold");
    await compose("F", { key229 });
    check(`pusty akapit: pierwsza litera jest pogrubiona${how}`, (await runs(EMPTY)) === J([["F", "b"]]), await runs(EMPTY));
    check(`pusty akapit: „B” zostaje zapalone${how}`, await on("fmtBold"), "zgasło");
    check(`pusty akapit: kursor za pierwszą literą${how}`, (await at()) === "F", await at());
    await compose("Fajn", { key229, from: 2 });
    check(`pusty akapit: dalsze litery pogrubione, kursor za nimi${how}`, (await runs(EMPTY)) === J([["Fajn", "b"]]) && (await at()) === "Fajn", [await runs(EMPTY), await at()]);
    await commit("Fajnie "); // podpowiedź z paska klawiatury
    await compose("tak", { key229 });
    await commit("tak ");
    check(`podpowiedź, spacja i następne słowo: pogrubione, „B” zapalone${how}`, (await runs(EMPTY)) === J([["Fajnie tak ", "b"]]) && await on("fmtBold") && (await at()) === "Fajnie tak ", [await runs(EMPTY), await at()]);
    await fmt("execInlineFormat", "bold");
    await compose("nie", { key229 });
    await commit("nie ");
    check(`wyłączenie „B”: dalej zwykły tekst${how}`, (await runs(EMPTY)) === J([["Fajnie tak ", "b"], ["nie ", ""]]) && !(await on("fmtBold")), await runs(EMPTY));
    check(`zapisany plik ma to samo${how}`, (await saved(EMPTY)) === J([["Fajnie tak ", "b"], ["nie ", ""]]), await saved(EMPTY));
  }
  // Cofnij / Ponów
  await page.evaluate(() => dwbUndo.undo());
  await idle(); await frame();
  const undone = await runs(EMPTY);
  await page.evaluate(() => dwbUndo.redo());
  await idle(); await frame();
  check("Cofnij cofa pisanie, Ponów je oddaje z formatem", undone !== J([["Fajnie tak ", "b"], ["nie ", ""]]) && (await runs(EMPTY)) === J([["Fajnie tak ", "b"], ["nie ", ""]]), [undone, await runs(EMPTY)]);
}

// 2. Wszystkie formaty i miejsca
async function placesAndFormats({ page, open, caret, fmt, compose, commit, runs, saved, at, idle, frame }) {
  const FORMATS = [["b", "execInlineFormat", "bold"], ["i", "execInlineFormat", "italic"], ["u", "execInlineFormat", "underline"], ["red", "color", "C00000"], ["20pt", "applyFontSizePt", 20]];
  const PLACES = [["początek", PLAIN, 0, "", "abc def ghi"], ["środek", PLAIN, 4, "abc ", "def ghi"], ["koniec", PLAIN, 11, "abc def ghi", ""], ["komórka tabeli", CELL, 0, "", ""]];
  for (const [key, ...f] of FORMATS) {
    for (const [place, i, off, before, after] of PLACES) {
      await open();
      await caret(i, off);
      await fmt(...f);
      await compose("xyz");
      const live = (await runs(i));
      const caretAt = await at();
      await commit("xyz ");
      const want = J([[before, ""], ["xyz ", key], [after, ""]].filter(([s]) => s));
      check(`${key}, ${place}: format od pierwszej litery, reszta bez zmian`, live === want.replace("xyz ", "xyz") && caretAt === `${before}xyz` && (await runs(i)) === want && (await at()) === `${before}xyz `, [live, caretAt, await runs(i), await at()]);
      if (key === "b" || place === "komórka tabeli") check(`${key}, ${place}: tak samo w pliku`, (await saved(i)) === want, await saved(i));
      if (key === "b") {
        await page.evaluate(() => dwbUndo.undo());
        await idle(); await frame();
        const back = [await runs(i), await at()];
        check(`${place}: Cofnij oddaje tekst sprzed pisania i kursor w tym samym miejscu`, back[0] === J([[before + after, ""]].filter(([s]) => s)) && back[1] === before, back);
      }
    }
  }
  for (const [place, off, before, after] of [["początek", 0, "", "gruby tekst"], ["środek", 6, "gruby ", "tekst"], ["koniec", 11, "gruby tekst", ""]]) {
    await open();
    await caret(BOLD, off);
    await fmt("execInlineFormat", "bold");
    await compose("xyz");
    await commit("xyz ");
    const want = J([[before, "b"], ["xyz ", ""], [after, "b"]].filter(([s]) => s));
    check(`wyłączone „B” w pogrubionym tekście, ${place}`, (await runs(BOLD)) === want && (await saved(BOLD)) === want, [await runs(BOLD), await saved(BOLD)]);
  }
  await open();
  await caret(CELL_BIG, 0);
  await compose("xyz");
  await commit("xyz");
  check("pusta komórka z własnym rozmiarem: składany tekst go dostaje", (await runs(CELL_BIG)) === J([["xyz", "18pt"]]) && (await saved(CELL_BIG)) === J([["xyz", "18pt"]]), [await runs(CELL_BIG), await saved(CELL_BIG)]);
}

// 3. Próby złamania
async function edges({ page, open, caret, fmt, compose, commit, cancel, androidDelete, runs, saved, at, on, dirtyParas, idle, frame }) {
  await open();
  // „B” w trakcie składania, bez spacji: zaczęte słowo zostaje zwykłe, dalsze litery grube
  await caret(EMPTY);
  await compose("ab");
  await fmt("execInlineFormat", "bold");
  check("„B” w trakcie składania: nic nie ginie", (await runs(EMPTY)) === J([["ab", ""]]) || (await runs(EMPTY)) === J([["ab", ""], ["¤", "b"]]), await runs(EMPTY));
  await compose("abcd", { from: 3 }); // klawiatura ciągnie to samo słowo
  check("„B” w trakcie składania: format od razu, kursor za literami", (await runs(EMPTY)) === J([["ab", ""], ["cd", "b"]]) && (await at()) === "abcd", [await runs(EMPTY), await at()]);
  await fmt("execInlineFormat", "bold");
  await compose("abcde", { from: 5 });
  check("„B” wyłączone w tym samym słowie", (await runs(EMPTY)) === J([["ab", ""], ["cd", "b"], ["e", ""]]) && (await at()) === "abcde", [await runs(EMPTY), await at()]);
  await compose("abcd", { from: 4 });
  await fmt("execInlineFormat", "bold");
  await commit("abcd ");
  check("„B” w trakcie składania: dalsze litery pogrubione, bez dubli", (await runs(EMPTY)) === J([["ab", ""], ["cd ", "b"]]) && await on("fmtBold"), await runs(EMPTY));
  check("„B” w trakcie składania: tak samo w pliku", (await saved(EMPTY)) === J([["ab", ""], ["cd ", "b"]]), await saved(EMPTY));

  // dwa formaty naraz, drugi włączony już po pierwszym
  await open();
  await caret(PLAIN);
  await fmt("execInlineFormat", "bold");
  await fmt("execInlineFormat", "italic");
  await compose("xy");
  await commit("xy");
  check("„B” i „I” razem", (await runs(PLAIN)) === J([["abc def ghi", ""], ["xy", "b+i"]]), await runs(PLAIN));

  // przełączenie bez pisania i odejście kursorem
  await open();
  await caret(PLAIN);
  await fmt("execInlineFormat", "bold");
  await caret(LAST);
  await compose("xy");
  await commit("xy");
  check("kursor przestawiony po „B”: format nie idzie za nim", (await runs(LAST)) === J([["ostatnixy", ""]]) && !(await on("fmtBold")), await runs(LAST));
  check("samo „B” bez pisania nie zmienia akapitu", (await runs(PLAIN)) === J([["abc def ghi", ""]]) && (await dirtyParas()) === 1, [await runs(PLAIN), await dirtyParas()]);

  // Backspace zaraz po „B”: kasuje literę, a nie znak pomocniczy
  await open();
  await caret(PLAIN);
  await fmt("execInlineFormat", "bold");
  await page.keyboard.press("Backspace");
  await frame();
  check("Backspace po „B” kasuje ostatnią literę", (await runs(PLAIN)) === J([["abc def gh", ""]]), await runs(PLAIN));

  await fmt("execInlineFormat", "bold");
  await androidDelete();
  check("Backspace z klawiatury Androida po „B” też", (await runs(PLAIN)) === J([["abc def g", ""]]), await runs(PLAIN));
  await fmt("execInlineFormat", "bold");
  await page.keyboard.press("Enter");
  await idle();
  await compose("xy");
  await commit("xy");
  check("„B”, Enter i pisanie: nowy akapit pogrubiony, stary bez zmian", (await runs(PLAIN)) === J([["abc def g", ""]]) && (await runs(PLAIN + 1)) === J([["xy", "b"]]), [await runs(PLAIN), await runs(PLAIN + 1)]);

  // słowo skasowane w trakcie składania, potem nowe
  await open();
  await caret(EMPTY);
  await fmt("execInlineFormat", "bold");
  await compose("xy");
  await cancel();
  check("skasowane składane słowo: akapit znów pusty, „B” zapalone", (await runs(EMPTY)) === "[]" && await on("fmtBold") && !(await dirtyParas()), [await runs(EMPTY), await dirtyParas()]);
  await compose("nowe");
  await commit("nowe");
  check("po skasowaniu nowe słowo pogrubione", (await runs(EMPTY)) === J([["nowe", "b"]]) && (await at()) === "nowe", [await runs(EMPTY), await at()]);

  // Cofnij w trakcie składania
  await compose("dalej");
  await page.evaluate(() => dwbUndo.undo());
  await idle(); await frame();
  check("Cofnij w trakcie składania: bez śmieci w tekście", !(await runs(EMPTY)).includes("¤") && !(await runs(EMPTY)).includes("dalej"), await runs(EMPTY));
  await caret(EMPTY);
  await compose("znów");
  await commit("znów");
  check("po Cofnij da się dalej pisać", (await runs(EMPTY)).includes("znów"), await runs(EMPTY));

  // klawiatura, która po klawiszu 229 wpisuje zwykłym insertText (Gboard)
  await open();
  await caret(PLAIN);
  await fmt("execInlineFormat", "bold");
  await page.keyboard.type("xy z");
  await frame();
  check("zwykłe pisanie po „B”: pogrubione, bez znaku pomocniczego", (await runs(PLAIN)) === J([["abc def ghi", ""], ["xy z", "b"]]) && (await at()) === "abc def ghixy z", [await runs(PLAIN), await at()]);

  // bez włączonego formatu składanie idzie jak dotąd: jeden węzeł tekstu, nic nie dochodzi
  await open();
  await caret(BOLD);
  await compose("xy");
  const nodes = await page.evaluate(() => collectPreviewParagraphElements(docPreviewHost())[1].querySelectorAll("*").length);
  await commit("xy");
  check("bez zmiany formatu: słowo dziedziczy format, bez dodatkowych elementów", nodes === 1 && (await runs(BOLD)) === J([["gruby tekstxy", "b"]]), [nodes, await runs(BOLD)]);

  // niebieska kreska z lewej strony akapitu wygląda na dotyku jak kursor
  const mark = await page.evaluate(() => { const cs = getComputedStyle(document.querySelector(".dwb-caret-p")); return [cs.boxShadow, cs.backgroundColor]; });
  check("dotyk: bieżący akapit ma tło, bez kreski udającej kursor", mark[0] === "none" && mark[1] !== "rgba(0, 0, 0, 0)", mark);
}

// 4. Samo „B” tylko zapamiętuje format: nie rusza dokumentu, przewinięcia, powiększenia ani klawiatury
async function onlyToggle({ page, open, caret, fmt, compose, commit, runs, saved, helperChar, frame, idle }) {
  await open();
  await page.evaluate(() => {
    window.__fokus = [];
    for (const t of ["blur", "focus", "focusin", "focusout"]) document.addEventListener(t, (e) => { if (docCanvasEl.contains(/** @type {Node} */ (e.target))) window.__fokus.push(t); }, true);
  });
  const state = (i) => page.evaluate((i) => { const s = getSelection(); return JSON.stringify([collectPreviewParagraphElements(docPreviewHost())[i].innerHTML, s.anchorNode.nodeName, s.anchorOffset, docCanvasEl.scrollTop, docCanvasEl.scrollLeft, scrollY, getDocZoom(), document.activeElement.className]); }, i);
  for (const [place, i, off] of [["po literze", PLAIN, 11], ["po spacji", PLAIN, 4], ["pusty akapit", EMPTY, 0], ["tekst z U+FEFF z pliku", FEFF, 3]]) {
    await caret(i, off);
    await page.evaluate(() => { window.__fokus = []; });
    const before = await state(i);
    await fmt("execInlineFormat", "bold");
    const after = await state(i);
    check(`samo „B”, ${place}: dokument, kursor, przewinięcie i fokus bez zmian`, before === after && !(await page.evaluate(() => window.__fokus.length)), [before, after, await page.evaluate(() => window.__fokus)]);
  }
  check("U+FEFF z pliku zostaje po „B”", (await saved(FEFF)) === J([["a¤b", ""]]), await saved(FEFF));
  await compose("xy"); // w trakcie słowa: klawiatura też zostaje
  await page.evaluate(() => { window.__fokus = []; });
  await fmt("execInlineFormat", "italic");
  check("„I” w trakcie słowa: fokus zostaje w tekście", !(await page.evaluate(() => window.__fokus.length)) && !(await helperChar()), await page.evaluate(() => window.__fokus));
  await commit("xy");

  // widok komputera na telefonie, oddalony i przewinięty: focusin w touch.js przybliżałby stronę
  await page.evaluate(() => setViewLayoutPref("desktop"));
  await idle(); await frame();
  await caret(PLAIN, 11);
  await page.waitForTimeout(500); // blokada skali po stuknięciu (touch.js) musi minąć
  await page.evaluate(() => { commitDocZoom(0.5); docCanvasEl.scrollTop = 0; docCanvasEl.scrollLeft = 15; });
  await frame();
  const view = () => page.evaluate(() => JSON.stringify([getDocZoom(), docCanvasEl.scrollTop, docCanvasEl.scrollLeft]));
  const before = await view();
  await page.evaluate(() => execInlineFormat("bold"));
  await page.waitForTimeout(500);
  check("widok komputera na telefonie: „B” nie zmienia powiększenia ani przewinięcia", before === (await view()), [before, await view()]);
}

// 5. Kasowanie z klawiatury i zaraz następna litera: wynik jak bez włączonego formatu
async function deleting({ page, open, caret, fmt, commit, androidDelete, runs, text, saved, cpu, idle, frame }) {
  const plain = async (i = PLAIN) => JSON.parse(await saved(i)).map(([t]) => t).join("");
  for (const rate of [1, 6]) {
    await cpu(rate);
    for (const composed of [false, true]) {
      for (const gap of [0, 3, 8, 20]) {
        await open();
        await caret(PLAIN, 11);
        await fmt("execInlineFormat", "bold");
        await androidDelete(1, { then: "x", composed, gap });
        if (composed) await commit("x");
        check(`„B”, Backspace i po ${gap} ms ${composed ? "składane" : "wpisane"} „x”${rate > 1 ? ", wolny procesor" : ""}`, (await plain()) === "abc def ghx" && (await text(PLAIN)) === "abc def ghx", [await plain(), await text(PLAIN)]);
      }
    }
  }
  await cpu(1);
  for (const [name, n, opts, want] of [
    ["podmiana słowa: skasuj 3 i wstaw", 3, { then: "ghia " }, "abc def ghia "],
    ["podmiana słowa: skasuj 3 i składaj", 3, { then: "ghia", composed: true }, "abc def ghia"],
    ["kasowanie słowa", 3, {}, "abc def "],
    ["Wytnij", 2, { command: "cut" }, "abc def g"],
  ]) {
    await open();
    await caret(PLAIN, 11);
    await fmt("execInlineFormat", "bold");
    await androidDelete(n, opts);
    check(`„B”, ${name}`, (await text(PLAIN)) === want, await text(PLAIN));
  }
  await open();
  await caret(PLAIN, 3);
  await fmt("execInlineFormat", "bold");
  await androidDelete(1, { command: "deleteForward", dir: "forward" });
  check("„B”, Delete kasuje znak za kursorem", (await text(PLAIN)) === "abcdef ghi", await text(PLAIN));
  for (const [command, off, want] of [["deleteWordBackward", 11, "abc def "], ["deleteWordForward", 3, "abc ghi"]]) {
    await open();
    await caret(PLAIN, off);
    await fmt("execInlineFormat", "bold");
    await androidDelete(0, { command });
    check(`„B”, ${command}`, (await text(PLAIN)) === want, await text(PLAIN));
  }
  // pusty akapit z własnym rozmiarem, bez włączania formatu: Backspace skleja go z poprzednim, litera zostaje
  await open();
  const count = () => page.evaluate(() => collectPreviewParagraphElements(docPreviewHost()).length);
  const all = await count();
  await caret(BIG);
  await androidDelete(1, { then: "x" });
  check("pusty akapit z własnym formatem: Backspace i zaraz „x”", (await count()) === all - 1 && (await page.evaluate(() => docPreviewHost().textContent)).includes("x"), [all, await count()]);
}

// 6. Znak pomocniczy, zawieszony stan, kursor klawiatury, cudze elementy
async function leftovers({ page, open, caret, fmt, compose, composeAt, commit, cancel, composing, helperChar, runs, saved, text, at, on, idle, frame }) {
  await open();
  await caret(PLAIN, 11);
  await fmt("execInlineFormat", "bold");
  check("Szukaj znajduje słowo tuż po „B”", await page.evaluate(() => { const p = collectPreviewParagraphElements(docPreviewHost())[0]; return !p.textContent.includes("\uFEFF") && getCaretOffset(p) === 11; }), "znak pomocniczy");
  await page.evaluate(() => appFrame.setReadOnly(true));
  await idle();
  check("Czytanie po „B”: bez znaku pomocniczego", !(await helperChar()), await text(PLAIN));
  await page.evaluate(() => appFrame.setReadOnly(false));
  await idle();

  await caret(PLAIN, 11);
  await fmt("execInlineFormat", "bold");
  await compose("xy");
  const clip = await page.evaluate(() => {
    const p = collectPreviewParagraphElements(docPreviewHost())[0];
    getSelection().selectAllChildren(p);
    const dt = new DataTransfer();
    p.dispatchEvent(new ClipboardEvent("copy", { clipboardData: dt, bubbles: true, cancelable: true }));
    return [getSelection().toString(), dt.getData("text/plain"), dt.getData("text/html")].join("|");
  });
  check("schowek w trakcie słowa: tekst bez znaku pomocniczego", clip.includes("abc def ghixy") && !clip.includes("\uFEFF"), clip);

  // autokorekta na Enter widzi słowo przed kursorem
  await open();
  await caret(EMPTY);
  await page.keyboard.type("juz");
  await fmt("execInlineFormat", "bold");
  check("po „B” autokorekta dalej widzi słowo", (await page.evaluate(() => getTextBeforeCaret(docCaretParagraph(document.activeElement)))) === "juz" && (await page.evaluate(() => getSelection().anchorNode.data)) === "juz", await page.evaluate(() => getSelection().anchorNode.data));

  // japońska klawiatura: kursor na początku i w środku składanego tekstu
  await open();
  await caret(PLAIN, 4);
  await fmt("execInlineFormat", "bold");
  await compose("に", { key229: true });
  await composeAt("にほんご", 0);
  const first = await at();
  await composeAt("にほんご", 2);
  check("kursor zostaje tam, gdzie stawia go klawiatura", first === "abc " && (await at()) === "abc にほ" && (await runs(PLAIN)) === J([["abc ", ""], ["にほんご", "b"], ["def ghi", ""]]), [first, await at(), await runs(PLAIN)]);
  await commit("日本語");
  check("zatwierdzony tekst japoński: pogrubiony, bez dubli", (await runs(PLAIN)) === J([["abc ", ""], ["日本語", "b"], ["def ghi", ""]]) && (await at()) === "abc 日本語", [await runs(PLAIN), await at()]);
  await open();
  await caret(EMPTY);
  await fmt("execInlineFormat", "bold");
  await composeAt("にほ", 0); // od pierwszej litery, w pustym akapicie
  check("pusty akapit: kursor klawiatury na początku słowa", (await at()) === "" && (await runs(EMPTY)) === J([["にほ", "b"]]), [await at(), await runs(EMPTY)]);
  await commit("日本");

  // przerwane słowo: nic nie zostaje „w trakcie”
  const cuts = {
    "Cofnij": () => page.evaluate(() => dwbUndo.undo()),
    "Czytanie": () => page.evaluate(() => appFrame.setReadOnly(true)),
    "stuknięcie w inny akapit": async () => { const b = await page.evaluate((i) => { const r = document.createRange(); r.selectNodeContents(collectPreviewParagraphElements(docPreviewHost())[i]); const q = r.getBoundingClientRect(); return { x: q.x, y: q.y, h: q.height }; }, LAST); await page.mouse.click(b.x + 20, b.y + b.h / 2); await commit("dalej"); }, // klawiatura kończy słowo, gdy kursor stoi już gdzie indziej
    "inny dokument": async () => { await page.evaluate(() => { pendingDocEdits = []; window.setDirtyState(false); }); fs.copyFileSync(FILE, OTHER); await loadDocxFile(page, OTHER); await page.evaluate(() => appFrame.setReadOnly(false)); await page.waitForSelector(".docx-edit-root .docx-editable-p"); },
  };
  for (const [name, cut] of Object.entries(cuts)) {
    await open();
    await caret(EMPTY);
    await fmt("execInlineFormat", "bold");
    await compose("nowe");
    await commit("nowe");
    await compose("dalej");
    const during = await composing();
    await cut();
    await idle(); await frame();
    check(`${name} w trakcie słowa: składanie zakończone, bez znaku pomocniczego`, during && !(await composing()) && !(await helperChar()), [during, await composing()]);
    if (name === "Czytanie") await page.evaluate(() => appFrame.setReadOnly(false));
    await idle();
    await caret(LAST);
    await compose("xy");
    await commit("xy");
    check(`${name} w trakcie słowa: dalsze pisanie bez starego formatu`, (await runs(LAST)).endsWith('xy",""]]') && !(await on("fmtBold")), await runs(LAST));
  }

  // klawiatura zgłasza koniec słowa, gdy kursor stoi już w innym akapicie: słowo ma format, kursor zostaje na miejscu
  await open();
  await caret(PLAIN, 11);
  await fmt("execInlineFormat", "bold");
  await compose("xy");
  await caret(LAST, 3);
  await page.evaluate(() => /** @type {HTMLElement} */ (document.activeElement).blur());
  await frame();
  const ended = await page.evaluate(() => { const p = collectPreviewParagraphElements(docPreviewHost()); return [p[5].contains(getSelection().anchorNode) && getCaretOffset(p[5]), p[0].querySelectorAll("span span").length]; });
  check("koniec słowa po odejściu kursora: format w słowie, kursor na miejscu", (await runs(PLAIN)) === J([["abc def ghi", ""], ["xy", "b"]]) && ended[0] === 3 && !(await composing()), [await runs(PLAIN), ended]);

  // pusty znacznik śledzonej zmiany obok kursora
  await open();
  await page.evaluate((i) => { const p = collectPreviewParagraphElements(docPreviewHost())[i]; const s = document.createElement("span"); s.dataset.dwbRev = "ins:1"; p.replaceChildren(s); getSelection().collapse(s, 0); }, EMPTY);
  await frame();
  await fmt("execInlineFormat", "bold");
  await page.evaluate(() => { const o = { bubbles: true, cancelable: true, keyCode: 229, key: "Unidentified" }; docEditRoot(docPreviewHost()).dispatchEvent(new KeyboardEvent("keydown", o)); });
  await page.keyboard.press("Escape");
  await frame();
  check("pusty znacznik śledzonej zmiany zostaje", await page.evaluate((i) => !!collectPreviewParagraphElements(docPreviewHost())[i].querySelector('[data-dwb-rev="ins:1"]'), EMPTY), await runs(EMPTY));

  // obok linku i podkreślenie wyłączone w podkreślonym tekście
  for (const [place, off, want] of [["za linkiem", 10, [["przed link", ""], ["xy ", "b"], [" po", ""]]], ["przed linkiem", 6, [["przed ", ""], ["xy ", "b"], ["link po", ""]]]]) {
    await open();
    await caret(LINK, off);
    await fmt("execInlineFormat", "bold");
    await compose("xy");
    await commit("xy ");
    const color = await page.evaluate(() => getComputedStyle(getSelection().anchorNode.parentElement).color);
    check(`${place}: słowo pogrubione, bez koloru linku, link cały`, (await runs(LINK)) === J(want) && color !== "rgb(0, 0, 255)" && (await page.evaluate((i) => collectPreviewParagraphElements(docPreviewHost())[i].querySelector("a").textContent, LINK)) === "link", [await runs(LINK), color]);
  }
  await open();
  await caret(UNDER);
  await fmt("execInlineFormat", "underline");
  await compose("xy");
  const midWord = await saved(UNDER);
  await commit("xy ");
  const lined = await page.evaluate((i) => { const p = collectPreviewParagraphElements(docPreviewHost())[i]; const w = document.createTreeWalker(p, NodeFilter.SHOW_TEXT); let out = ""; for (let n = w.nextNode(); n; n = w.nextNode()) for (let a = n.parentElement; a !== p; a = a.parentElement) if (/underline/.test(getComputedStyle(a).textDecorationLine)) { out += n.data; break; } return out; }, UNDER);
  check("podkreślenie wyłączone: plik bez niego już w trakcie słowa, ekran po słowie", midWord === J([["pod kreską", "u"], ["xy", ""]]) && (await saved(UNDER)) === J([["pod kreską", "u"], ["xy ", ""]]) && lined === "pod kreską", [midWord, lined, await saved(UNDER)]);

  // miękki Enter z pliku na końcu akapitu: Chromium gubiło składanie i pierwsza litera wpisywała się dwa razy
  await open();
  await caret(SOFT);
  await compose("xy");
  await commit("xy ");
  check("pusta linia po miękkim Enterze: litery bez podwojenia", (await page.evaluate((i) => collectPreviewParagraphElements(docPreviewHost())[i].textContent, SOFT)) === "wersxy ", await saved(SOFT));

  // włączony format, litera, skasowana, następna: rozmiar większego słowa nie przechodzi na resztę akapitu
  await open();
  await caret(MIXED, 6);
  await fmt("execInlineFormat", "bold");
  await compose("r");
  await cancel();
  await compose("u");
  await commit("u ");
  const sizes = await page.evaluate((i) => { const w = document.createTreeWalker(collectPreviewParagraphElements(docPreviewHost())[i], NodeFilter.SHOW_TEXT); const out = []; for (let n = w.nextNode(); n; n = w.nextNode()) if (n.data) out.push([n.data, Math.round(parseFloat(getComputedStyle(n.parentElement).fontSize) * 0.75)]); return out; }, MIXED);
  check("litera skasowana i wpisana od nowa: reszta akapitu bez zmiany rozmiaru", J(sizes) === J([["abc ", 11], ["A ", 24], ["u ", 24], ["zo", 24], ["abc", 11]]), sizes);

  // fokus w środku akapitu (link, pole): też bez kreski udającej kursor
  const bar = await page.evaluate((i) => { const p = collectPreviewParagraphElements(docPreviewHost())[i]; const a = p.querySelector("a"); a.contentEditable = "false"; a.tabIndex = 0; a.focus(); return [p.matches(":focus-within"), getComputedStyle(p).boxShadow]; }, LINK);
  check("dotyk: fokus wewnątrz akapitu też bez kreski", bar[0] && bar[1] === "none", bar);
}

// 7. Telefon z włączoną „Wersją na komputer” nie ma „Android” w nazwie przeglądarki
async function desktopSite({ open, caret, fmt, compose, commit, runs }) {
  await open();
  await caret(EMPTY);
  await compose("ab");
  await fmt("execInlineFormat", "bold");
  await compose("abc", { from: 3 });
  await commit("abc ");
  check("„Wersja na komputer”: „B” w środku słowa działa", (await runs(EMPTY)) === J([["ab", ""], ["c ", "b"]]), await runs(EMPTY));
}

// 8. Komputer: klawisz martwy / IME i zwykłe pisanie
async function desktop({ open, page, caret, fmt, compose, commit, runs, at, frame }) {
  await open();
  await caret(PLAIN, 4);
  await fmt("execInlineFormat", "bold");
  await compose("é");
  await commit("é");
  await page.keyboard.type("ta ");
  await frame();
  check("komputer: litera składana i zwykłe pisanie po „B”", (await runs(PLAIN)) === J([["abc ", ""], ["éta ", "b"], ["def ghi", ""]]) && (await at()) === "abc éta ", [await runs(PLAIN), await at()]);
  const mark = await page.evaluate(() => getComputedStyle(document.querySelector(".dwb-caret-p")).boxShadow);
  check("komputer: kreska bieżącego akapitu zostaje", mark !== "none", mark);
}

await session(...PHONE, async () => {}, "plik testowy");
await Promise.all([
  session(...PHONE, firstLetters, "pierwsze litery"),
  session(...PHONE, placesAndFormats, "miejsca i formaty"),
  session(...PHONE, edges, "próby złamania"),
  session(...PHONE, onlyToggle, "samo „B”"),
  session(...PHONE, deleting, "kasowanie"),
  session(...PHONE, leftovers, "pozostałości"),
  session(...PHONE_DESKTOP_SITE, desktopSite, "wersja na komputer"),
  session({ width: 1280, height: 900 }, {}, desktop, "komputer"),
]);
for (const f of [FILE, OTHER]) fs.rmSync(f, { force: true });
console.log(out.join("\n"));
if (failed) { console.error(`\n${failed} z ${out.length} nie przeszło`); process.exit(1); }
