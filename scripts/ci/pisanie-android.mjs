// Pisanie z klawiatury Androida: słowo składa sama przeglądarka (IME), więc litery omijają „insertText”.
// Prawdziwa kompozycja przez CDP (Input.imeSetComposition / insertText); zwykłe klawisze Playwrighta tego nie pokażą.
// Nie może się stać: zgubiona albo podwojona litera, format na sąsiednim tekście, zepsute Cofnij, znak pomocniczy w pliku.
import { createRequire } from "node:module";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";

const { createTestPage, bootApp, loadDocxFile } = createRequire(import.meta.url)("../docx-test-helpers.js");
const UA = "Mozilla/5.0 (Linux; Android 12; SM-A515F) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/140.0.0.0 Mobile Safari/537.36";
const PHONE = [{ width: 390, height: 844 }, { context: { isMobile: true, hasTouch: true, deviceScaleFactor: 2, userAgent: UA } }];
const FILE = path.join(os.tmpdir(), `pisanie-android-${process.pid}.docx`);
let failed = 0;
const out = [];
const check = (name, ok, detail) => { if (!ok) failed++; out.push(`${ok ? "PASS" : "FAIL"} ${name}${ok ? "" : ` — ${JSON.stringify(detail)}`}`); };

const run = (text, rpr = "") => `<w:r>${rpr ? `<w:rPr>${rpr}</w:rPr>` : ""}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const cell = (p) => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${p}</w:tc>`;
const [PLAIN, BOLD, EMPTY, CELL, CELL_BIG, LAST] = [0, 1, 2, 3, 4, 5];
const BODY = `<w:p>${run("abc def ghi")}</w:p><w:p>${run("gruby tekst", "<w:b/>")}</w:p><w:p/>
<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid><w:tr>${cell("<w:p/>")}${cell('<w:p><w:pPr><w:rPr><w:sz w:val="36"/></w:rPr></w:pPr></w:p>')}</w:tr></w:tbl>
<w:p>${run("ostatni")}</w:p>`;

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
      commit: async (text) => { await cdp.send("Input.insertText", { text }); await frame(); },
      androidDelete: async () => { await cdp.send("Input.dispatchKeyEvent", { type: "rawKeyDown", windowsVirtualKeyCode: 229, key: "Unidentified", commands: ["deleteBackward"] }); await frame(); await frame(); },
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
    check(`pusty akapit: pierwsza litera jest pogrubiona${how}`, (await runs(EMPTY)).replace("¤", "") === J([["F", "b"]]), await runs(EMPTY));
    check(`pusty akapit: „B” zostaje zapalone${how}`, await on("fmtBold"), "zgasło");
    check(`pusty akapit: kursor za pierwszą literą${how}`, (await at()) === "F", await at());
    await compose("Fajn", { key229, from: 2 });
    check(`pusty akapit: dalsze litery pogrubione, kursor za nimi${how}`, (await runs(EMPTY)).replace("¤", "") === J([["Fajn", "b"]]) && (await at()) === "Fajn", [await runs(EMPTY), await at()]);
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
      const live = (await runs(i)).replace("¤", "");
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
  check("„B” w trakcie składania: nic nie ginie", (await runs(EMPTY)).replace("¤", "") === J([["ab", ""]]) || (await runs(EMPTY)) === J([["ab", ""], ["¤", "b"]]), await runs(EMPTY));
  await compose("cd");
  await commit("cd ");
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
  await page.evaluate(() => { const s = getSelection(); s.setBaseAndExtent(s.anchorNode, s.anchorOffset - 1, s.anchorNode, s.anchorOffset); }); // tak kasuje Android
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

// 4. Komputer: klawisz martwy / IME i zwykłe pisanie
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
  session({ width: 1280, height: 900 }, {}, desktop, "komputer"),
]);
fs.rmSync(FILE, { force: true });
console.log(out.join("\n"));
if (failed) { console.error(`\n${failed} z ${out.length} nie przeszło`); process.exit(1); }
