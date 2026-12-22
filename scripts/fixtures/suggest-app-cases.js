// Część „aplikacja” testu suggest-safe-playwright.js: Sugerowanie w prawdziwej stronie.
const fs = require("fs");
const path = require("path");
const JSZip = require("jszip");
const { APP_URL } = require("../docx-test-helpers");
const { buildSuggestDoc } = require("./suggest-doc");

// plik wzorcowy z podmienionymi częściami: { "word/x.xml": (treść) => nowa treść }
async function variant(buffer, parts) {
  const zip = await JSZip.loadAsync(buffer);
  for (const [n, fn] of Object.entries(parts)) { const s = fn(zip.file(n) ? await zip.file(n).async("string") : ""); if (s == null) zip.remove(n); else zip.file(n, s); }
  return zip.generateAsync({ type: "nodebuffer" });
}
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

exports.run = async (browser, { check, installSnapshot, DOCX, OUT }) => {
  const doc = await buildSuggestDoc();
  const errors = [];
  let context = null, serial = 0;

  async function boot({ name = "Ola", phone = false, dialog = "accept" } = {}) {
    await context?.close();
    context = await browser.newContext({ serviceWorkers: "block", viewport: phone ? { width: 390, height: 844 } : { width: 1280, height: 900 } });
    return tab({ name, dialog });
  }
  async function tab({ name, dialog }) {
    const page = await context.newPage();
    page.on("pageerror", (e) => errors.push(e.message));
    page.on("dialog", (d) => d.accept());
    await page.addInitScript(([name, dialog]) => {
      sessionStorage.setItem("introPlayed", "true");
      if (name) localStorage.setItem("dwb.authorName", name);
      if (dialog) window.__dwbAutoDialog = dialog;
    }, [name, dialog]);
    await page.goto(APP_URL, { waitUntil: "load" });
    await page.evaluate(() => ensureDocLibs(true));
    await page.evaluate(installSnapshot);
    return page;
  }
  const idle = (page) => page.waitForFunction(() => document.getElementById("loadingOverlay")?.classList.contains("hidden") && !!document.querySelector(".docx-preview-host p") && !inlineLocksPending, null, { timeout: 20000 });
  async function open(page, buffer = doc, { suggest = true } = {}) {
    // do końca wczytania: stan śledzenia nowego pliku ustala się na samym końcu
    // Start i osobne czekanie na wynik: przy „await” w evaluate Chromium co kilkadziesiąt otwarć gubi odpowiedź
    // („Promise was collected”, Playwright pokazuje to jako nawigację), choć dokument jest już otwarty.
    await page.evaluate(([b64, type, name]) => {
      setDirtyState(false);
      window.__opened = null;
      ingestFile(new File([Uint8Array.from(atob(b64), (c) => c.charCodeAt(0))], name, { type }), { silent: true })
        .then((ok) => { window.__opened = ok ? "ok" : "nie otwarto"; }, (e) => { window.__opened = String(e); });
    }, [buffer.toString("base64"), DOCX, `umowa-${++serial}.docx`]); // ta sama nazwa = powrót na otwartą kartę
    await page.waitForFunction(() => window.__opened, null, { timeout: 20000 });
    const opened = await page.evaluate(() => window.__opened);
    if (opened !== "ok") throw new Error(`otwarcie pliku: ${opened}`);
    await idle(page);
    await page.evaluate(() => appFrame.setReadOnly(false));
    if (suggest) { await page.evaluate(() => dwbTrack.start({ silent: true })); await page.waitForFunction(() => dwbTrack.isOn()); }
    await idle(page);
    await page.waitForFunction(() => document.querySelectorAll(".docx-preview-host p[contenteditable], .docx-edit-root").length > 0);
    await sleep(500);
  }
  const mode = (page) => page.evaluate(() => (dwbTrack.isOn() ? "suggest" : readOnlyMode ? "read" : "edit"));
  const pill = (page) => page.evaluate(() => document.querySelector(".mode-btn.is-active")?.dataset.mode);
  const op = (page, start, edit) => page.evaluate(async ([start, edit]) => {
    const i = await __at(await buildDocumentForSave(), start);
    return applyDocumentEdit(edit.op === "paraFormat" || edit.op === "list" ? { ...edit, indices: [i] } : { ...edit, index: i });
  }, [start, edit]);
  const caret = (page, start, at) => page.evaluate(([start, at]) => {
    const p = collectPreviewParagraphElements(document.querySelector(".docx-preview-host")).find((x) => x.textContent.startsWith(start));
    placeCaret(p, at ?? p.textContent.length);
  }, [start, at]);
  // zaznacz cały akapit (z końcem) i usuń klawiszem
  const wipe = async (page, start) => {
    await page.evaluate((start) => {
      const ps = collectPreviewParagraphElements(document.querySelector(".docx-preview-host"));
      const p = ps.find((x) => x.textContent.startsWith(start)), next = ps[ps.indexOf(p) + 1];
      p.closest(".docx-edit-root")?.focus();
      const r = document.createRange();
      r.setStart(p, 0);
      r.setEnd(next, 0);
      const s = getSelection();
      s.removeAllRanges();
      s.addRange(r);
    }, start);
    await page.keyboard.press("Delete");
    await sleep(500);
    await idle(page);
  };
  // plik jak na dysku → Odrzuć = oryginał, Akceptuj = to, co widać
  const diskOf = async (page, name, { base = doc, now = null, bytes = null } = {}) => {
    const r = await page.evaluate(async ([base, now, given]) => {
      const u8 = (b) => Uint8Array.from(atob(b), (c) => c.charCodeAt(0));
      const clean = await buildDocumentForSave();
      const file = given ? u8(given) : await dwbTrack.bytesForDisk(clean);
      const seen = now ? u8(now) : clean;
      const xml = await getDocumentXmlString(file);
      const o = await __snap(u8(base));
      return {
        rej: __diff(await __snap(file, "reject"), o), acc: __diff(await __snap(file, "accept"), await __snap(seen)),
        changed: !!__diff(await __snap(seen, "accept"), o),
        marks: (xml.match(/<w:(ins|del|\w+Change) /g) || []).length, authors: [...new Set([...xml.matchAll(/<w:(?:ins|del|\w+Change) [^>]*w:author="([^"]*)"/g)].map((m) => m[1]))], b64: __b64(file), clean: __b64(clean),
      };
    }, [base.toString("base64"), now, bytes]);
    if (name) {
      check(`${name}: w pliku są znaczniki zmian`, r.changed && r.marks > 0, JSON.stringify({ zmieniono: r.changed, marks: r.marks }));
      check(`${name}: Odrzuć wszystkie = oryginał`, !r.rej, JSON.stringify(r.rej));
      check(`${name}: Akceptuj wszystkie = to, co widać`, !r.acc, JSON.stringify(r.acc));
      if (process.env.OUT) fs.writeFileSync(path.join(OUT, `apka-${name.replace(/[^\p{L}\d]+/gu, "-")}.docx`), Buffer.from(r.b64, "base64"));
    }
    return r;
  };
  const disk = diskOf;
  const only = (name) => !process.env.CASE || name.includes(process.env.CASE);
  const scenario = async (name, fn) => { if (!only(name)) return; try { await fn(); } catch (e) { check(`${name}: przebieg bez wyjątku`, false, String(e.message).split("\n").slice(0, 2).join(" ")); } };

  // ── odświeżenie w trakcie Sugerowania ──────────────────────────────────────
  await scenario("odświeżenie", async () => {
    const page = await boot();
    await open(page);
    await caret(page, "Kaucja");
    await page.keyboard.type(" oraz odsetki");
    await op(page, "A2", { op: "table", action: "delRow" });
    await idle(page);
    const before = await page.evaluate(() => __b64(dwbTrack.snapshot().baseline));
    await page.evaluate(async () => { Object.defineProperty(document, "visibilityState", { configurable: true, get: () => "hidden" }); document.dispatchEvent(new Event("visibilitychange")); await dwbDrafts._flush(); });
    await page.reload({ waitUntil: "load" });
    await page.evaluate(() => ensureDocLibs(true));
    await page.evaluate(installSnapshot);
    await page.locator("#draftRecovery .btn.primary").first().click({ timeout: 8000 });
    await idle(page);
    await sleep(700);
    check("odświeżenie: po „Przywróć” Sugerowanie dalej włączone", (await mode(page)) === "suggest" && (await pill(page)) === "suggest", `${await mode(page)} / ${await pill(page)}`);
    const snap = await page.evaluate(() => { const s = dwbTrack.snapshot(); return s && { b64: __b64(s.baseline), author: s.author }; });
    check("odświeżenie: ta sama wersja „przed” i autor", snap?.b64 === before && snap?.author === "Ola", snap?.author);
    const live = await page.evaluate(() => dwbTrack.liveChanges().flatMap((g) => g.dels.map((d) => d.text)));
    check("odświeżenie: dymki tylko przy prawdziwych zmianach", live.join() === "A2,B2", live.join());
    const r = await disk(page, "odświeżenie");
    check("odświeżenie: poprawki podpisane tym samym autorem", r.authors.join() === "Ola", r.authors.join());
    // drugi raz to samo: szkic przejęty po przywróceniu też ma stan śledzenia
    await page.evaluate(async () => { document.dispatchEvent(new Event("visibilitychange")); await dwbDrafts._flush(); });
    const kept = await page.evaluate(() => new Promise((res) => { const q = indexedDB.open("dwb-drafts", 1); q.onsuccess = () => { const s = q.result.transaction(["drafts", "bytes"]); const a = s.objectStore("drafts").getAll(), k = s.objectStore("bytes").getAllKeys(); s.oncomplete = () => { res({ track: a.result.map((x) => x.track?.author), keys: k.result.length }); q.result.close(); }; }; }));
    check("odświeżenie: szkic po przywróceniu dalej ma stan śledzenia", kept.track.join() === "Ola" && kept.keys === 2, JSON.stringify(kept));

    // starszy szkic: bez danych o śledzeniu
    await page.evaluate(() => new Promise((res) => { const q = indexedDB.open("dwb-drafts", 1); q.onsuccess = () => { const s = q.result.transaction(["drafts", "bytes"], "readwrite"); const st = s.objectStore("drafts"), by = s.objectStore("bytes"); st.getAll().onsuccess = (e) => e.target.result.forEach((r) => { delete r.track; st.put(r); }); by.getAllKeys().onsuccess = (e) => e.target.result.filter((k) => k.includes("|")).forEach((k) => by.delete(k)); s.oncomplete = () => { q.result.close(); res(); }; }; }));
    await page.close({ runBeforeUnload: false });
    const p2 = await tab({ name: "Ola", dialog: "accept" });
    await p2.locator("#draftRecovery .btn.primary").first().click({ timeout: 8000 });
    await idle(p2);
    const text = await p2.evaluate(() => document.querySelector(".docx-preview-host").textContent);
    check("starszy szkic bez danych o śledzeniu dalej się przywraca", text.includes("oraz odsetki"), text.slice(0, 80));
  });

  // ── usuwanie i wstawianie z aplikacji ──────────────────────────────────────
  const ACTIONS = {
    "usunięty wiersz": (page) => op(page, "A2", { op: "table", action: "delRow" }),
    "usunięta tabela": (page) => op(page, "A2", { op: "table", action: "delTable" }),
    "usunięta kolumna": (page) => op(page, "B2", { op: "table", action: "delCol" }),
    "usunięte zdjęcie": (page) => wipe(page, "Zdjęcie"),
    "usunięty akapit z przypisem": (page) => wipe(page, "Umowa z przypisem"),
    "wstawiona tabela": (page) => op(page, "Kaucja", { op: "tableInsert", rows: 2, cols: 2 }),
    "wstawiony wiersz": (page) => op(page, "A2", { op: "table", action: "rowBelow" }),
    "zmieniony styl": (page) => op(page, "Czynsz", { op: "paraFormat", style: "h2", resetDirect: true }),
    "zmienione wyrównanie": (page) => op(page, "Czynsz", { op: "paraFormat", align: "center" }),
    "założona lista": (page) => op(page, "Kaucja", { op: "list", kind: "bullet" }),
    "cieniowana komórka": (page) => op(page, "A2", { op: "table", action: "shade", fill: "FFEE00", scope: "cell" }),
    "powtarzany nagłówek tabeli": (page) => op(page, "A1", { op: "table", action: "headerRow" }),
    "strona w poziomie": (page) => op(page, "Kaucja", { op: "pageSetup", orient: "landscape", scope: "all" }),
  };
  // jedna sekcja: układ strony stoi tylko w ostatnim w:sectPr
  const oneSection = await variant(doc, { "word/document.xml": (s) => s.replace(/<w:pPr><w:sectPr>.*?<\/w:sectPr><\/w:pPr>/, "") });
  if (Object.keys(ACTIONS).some(only) || ["zapis i ponowne otwarcie", "usunięty podział sekcji: decyzja", "blokada"].some(only)) {
    let page = await boot(), used = 0;
    for (const [name, act] of Object.entries(ACTIONS)) await scenario(name, async () => {
      if (used++ === 8) page = await boot(); // aplikacja trzyma najwyżej 12 otwartych kart
      const base = name === "strona w poziomie" ? oneSection : doc;
      const disk = (page, name, o) => diskOf(page, name, { base, ...o });
      await open(page, base);
      await act(page);
      await idle(page);
      await sleep(400);
      const r = await disk(page, name);
      // „Pokaż poprawki w dokumencie” i wyłączenie Sugerowania: te same poprawki są w dokumencie
      const wide = /wiersz|tabela|zdjęcie|przypis|styl|komórka|tabeli|poziomie/.test(name);
      if (!wide) return;
      await page.evaluate(() => dwbTrack.bake({ keepOn: true }));
      await idle(page);
      const shown = await disk(page, null, { now: r.clean });
      check(`${name} + „Pokaż poprawki”: nic nie przepada`, !shown.rej && !shown.acc && shown.marks > 0 && (await mode(page)) === "suggest", JSON.stringify([shown.rej, shown.acc, shown.marks]));
      await page.evaluate(() => dwbUndo.undo());
      await idle(page); await sleep(500);
      const undone = await disk(page, null, { now: r.clean });
      check(`${name} + „Pokaż poprawki” + Cofnij: dalej propozycja`, !undone.rej && !undone.acc && undone.marks > 0, JSON.stringify([undone.rej, undone.acc, undone.marks]));
      await page.evaluate(() => dwbTrack.stop());
      await idle(page);
      const off = await page.evaluate(async () => __b64(await buildDocumentForSave()));
      const stopped = await disk(page, null, { now: r.clean, bytes: off });
      check(`${name} + wyłączenie Sugerowania: nic nie przepada`, !stopped.rej && !stopped.acc && stopped.marks > 0 && (await mode(page)) === "edit", JSON.stringify([stopped.rej, stopped.acc, stopped.marks]));
      await page.evaluate(() => dwbUndo.undo());
      await idle(page); await sleep(500);
      const back = await disk(page, null, { now: r.clean });
      check(`${name} + wyłączenie + Cofnij: Sugerowanie wraca z tą samą wersją „przed”`, (await mode(page)) === "suggest" && !back.rej && !back.acc, `${await mode(page)} ${JSON.stringify([back.rej, back.acc])}`);
      await page.evaluate(() => dwbUndo.redo());
      await idle(page); await sleep(300);
      check(`${name} + Ponów: Sugerowanie znów wyłączone, poprawki w dokumencie`, (await mode(page)) === "edit" && !(await disk(page, null, { now: r.clean, bytes: off })).rej, await mode(page));
    });

    // ── plik zapisany, otwarty na nowo, decyzje w Recenzji ───────────────────
    await scenario("zapis i ponowne otwarcie", async () => {
      const page = await boot(); // świeże okno: aplikacja trzyma najwyżej 12 otwartych kart
      await open(page);
      await op(page, "A2", { op: "table", action: "delRow" });
      await op(page, "Czynsz", { op: "paraFormat", align: "center" });
      await idle(page);
      const r = await disk(page, null);
      for (const [action, ok] of [["reject", (s) => !s.rej], ["accept", (s) => !s.acc]]) {
        await open(page, Buffer.from(r.b64, "base64"), { suggest: false });
        await page.waitForFunction(() => dwbTrack.isOn());
        const list = await page.evaluate(async () => (await scanDocxRevisions(originalFileBytes)).changes.map((c) => c.kind));
        if (action === "reject") check("zapis i ponowne otwarcie: usunięty wiersz to jedna pozycja na liście", list.filter((k) => k === "rowDel").length === 1 && !list.includes("del") && list.includes("paraFormat"), list.join());
        await page.evaluate((action) => applyDocumentEdit({ op: "revisions", action, ids: null }), action);
        await idle(page);
        const s = await page.evaluate(async ([o, n]) => { const u8 = (b) => Uint8Array.from(atob(b), (c) => c.charCodeAt(0)); const now = await __snap(await buildDocumentForSave()); return { rej: __diff(now, await __snap(u8(o))), acc: __diff(now, await __snap(u8(n))) }; }, [doc.toString("base64"), r.clean]);
        check(`zapis i ponowne otwarcie: ${action === "reject" ? "Odrzuć" : "Akceptuj"} wszystkie`, ok(s), JSON.stringify(s));
      }
      // jeden wiersz po numerze zmiany — jego komórki razem z nim
      await open(page, Buffer.from(r.b64, "base64"), { suggest: false });
      const one = await page.evaluate(async () => {
        const c = (await scanDocxRevisions(originalFileBytes)).changes.find((x) => x.kind === "rowDel");
        const n = await applyDocumentEdit({ op: "revisions", action: "reject", ids: [c.id] });
        const s = await scanDocxRevisions(await buildDocumentForSave());
        return { n, kinds: s.changes.map((x) => x.kind), text: (await getDocumentXmlString(await buildDocumentForSave())).includes(">A2</w:t>") };
      });
      check("odrzucony sam wiersz: wraca z treścią, reszta zmian zostaje", one.n === 1 && one.text && one.kinds.join() === "paraFormat", JSON.stringify(one));
    });

    // ── Odrzuć / Akceptuj działa także wtedy, gdy samej decyzji nie dałoby się zapisać jako propozycji ──
    await scenario("usunięty podział sekcji: decyzja", async () => {
      const page = await boot();
      const two = await variant(doc, {
        "word/document.xml": (s) => s.replace("</w:p><w:tbl>", "</w:p><w:p><w:r><w:t>Druga część.</w:t></w:r></w:p><w:tbl>").replace(/<w:sectPr>(?!.*<w:sectPr>)/, '<w:sectPr><w:headerReference w:type="default" r:id="rId20"/>'),
        "word/_rels/document.xml.rels": (s) => s.replace("</Relationships>", '<Relationship Id="rId20" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header2.xml"/></Relationships>'),
        "[Content_Types].xml": (s) => s.replace("</Types>", '<Override PartName="/word/header2.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/></Types>'),
        "word/header1.xml": (s) => s,
      });
      const h1 = await (await JSZip.loadAsync(two)).file("word/header1.xml").async("string");
      const base = await variant(two, { "word/header2.xml": () => h1.replace("Treść wzorcowa", "Druga część:") });
      await open(page, base);
      await wipe(page, "Koniec części");
      const r = await disk(page, "usunięty podział sekcji", { base });
      for (const action of ["reject", "accept"]) {
        await open(page, Buffer.from(r.b64, "base64"), { suggest: false });
        await page.waitForFunction(() => dwbTrack.isOn());
        const n = await page.evaluate((action) => applyDocumentEdit({ op: "revisions", action, ids: null }), action);
        await idle(page);
        const s = await page.evaluate(async ([want]) => __diff(await __snap(await buildDocumentForSave()), await __snap(Uint8Array.from(atob(want), (c) => c.charCodeAt(0)))), [action === "reject" ? base.toString("base64") : r.clean]);
        check(`usunięty podział sekcji: ${action === "reject" ? "Odrzuć" : "Akceptuj"} wszystkie działa w Sugerowaniu`, n > 0 && !s, JSON.stringify({ n, s }));
      }
    });

    // ── czego nie da się śledzić ─────────────────────────────────────────────
    await scenario("blokada", async () => {
      const page = await boot();
      await open(page);
      await op(page, "Umowa najmu", { op: "paraFormat", align: "center" });
      await idle(page);
      const before = await page.evaluate(async () => __b64(await buildDocumentForSave()));
      for (const [what, edit] of [["zmiana definicji stylu", { op: "styleUpdate" }], ["inny nagłówek na pierwszej stronie", { op: "headerFooter", lang: "pl", total: 1, header: { text: "Nowy nagłówek", align: "left" }, footer: { text: "Stopka", align: "center" }, number: { fmt: null, align: "right", numFmt: "decimal", start: null }, firstDifferent: true }]]) {
        const r = await page.evaluate(async ([edit]) => {
          document.querySelectorAll(".toast").forEach((x) => x.remove());
          const i = await __at(originalFileBytes, "Umowa najmu");
          const n = await applyDocumentEdit({ ...edit, index: i });
          await new Promise((r) => setTimeout(r, 200));
          return { n, toast: [...document.querySelectorAll(".toast")].map((x) => x.textContent).join(" | "), b64: __b64(await buildDocumentForSave()) };
        }, [edit]);
        check(`blokada (${what}): nie wykonuje i mówi dlaczego`, r.n === 0 && /Sugerowaniu nie da się/.test(r.toast) && r.b64 === before, JSON.stringify({ n: r.n, toast: r.toast, tak_samo: r.b64 === before }));
      }
    });
  }

  // ── druga karta i powrót: Sugerowanie dalej piszące ────────────────────────
  await scenario("powrót na kartę", async () => {
    const page = await boot();
    const card = (i) => page.evaluate((i) => dwbOpenDocs.switchTo(i), i);
    for (const reading of [false, true]) {
      await open(page);
      const mine = await page.evaluate(() => dwbOpenDocs.list().find((d) => d.active).id);
      await caret(page, "Kaucja");
      await page.keyboard.type(" raz");
      if (reading) await page.evaluate(() => appFrame.setReadOnly(true));
      await open(page, doc, { suggest: false });
      await page.evaluate(() => appFrame.setReadOnly(true)); // druga karta w Czytaniu
      await card(mine);
      await idle(page);
      await sleep(500);
      const want = reading ? "read" : "suggest";
      check(`powrót na kartę (${reading ? "Czytanie" : "Sugerowanie"}): ten sam tryb`, (await pill(page)) === want && (await page.evaluate(() => dwbTrack.isOn())), `${await pill(page)}`);
    }
  });

  // ── szkic: ten sam plik zapisany raz ───────────────────────────────────────
  await scenario("szkic bez powtórki", async () => {
    const page = await boot();
    await open(page);
    await caret(page, "Kaucja");
    await page.keyboard.type(" oraz odsetki");
    const kept = () => page.evaluate(async () => {
      document.dispatchEvent(new Event("visibilitychange"));
      dwbDrafts.save(0);
      await new Promise((r) => setTimeout(r, 400));
      await dwbDrafts._flush();
      return new Promise((res) => { const q = indexedDB.open("dwb-drafts", 1); q.onsuccess = () => { const s = q.result.transaction(["drafts", "bytes"]), k = s.objectStore("bytes").getAllKeys(); s.oncomplete = () => { res(k.result.length); q.result.close(); }; }; });
    });
    const same = await page.evaluate(() => originalFileBytes === dwbTrack.snapshot().baseline);
    const first = await kept();
    check("szkic bez powtórki: samo pisanie trzyma jeden plik", same && first === 1, JSON.stringify({ same, first }));
    await op(page, "A2", { op: "table", action: "delRow" });
    await idle(page);
    const second = await kept();
    check("szkic bez powtórki: po zmianie budowy wersja „przed” jest osobno", second === 2, String(second));
    await page.evaluate(() => dwbUndo.undo());
    await idle(page);
    await kept();
    await page.reload({ waitUntil: "load" });
    await page.evaluate(() => ensureDocLibs(true));
    await page.evaluate(installSnapshot);
    await page.locator("#draftRecovery .btn.primary").first().click({ timeout: 8000 });
    await idle(page);
    await sleep(700);
    const r = await disk(page, "szkic bez powtórki");
    check("szkic bez powtórki: po przywróceniu dalej Sugerowanie", (await mode(page)) === "suggest" && r.authors.join() === "Ola", `${await mode(page)} ${r.authors}`);
  });

  // ── Porównaj wersje: ostrzeżenie, gdy czegoś nie da się odtworzyć ──────────
  await scenario("porównanie", async () => {
    const page = await boot();
    const noNotes = await variant(doc, {
      "word/document.xml": (s) => s.replace(/<w:r><w:rPr><w:rStyle w:val="FootnoteReference"\/><\/w:rPr><w:footnoteReference[^>]*><\/w:r>/g, ""),
      "word/footnotes.xml": () => null,
      "word/_rels/document.xml.rels": (s) => s.replace(/<Relationship Id="rId4"[^>]*>/, ""),
      "[Content_Types].xml": (s) => s.replace(/<Override PartName="\/word\/footnotes.xml"[^>]*>/, ""),
      "word/settings.xml": (s) => s.replace(/<w:footnotePr>.*?<\/w:footnotePr>/, ""),
    });
    for (const [what, newer, warns] of [["bez przypisów", noNotes, true], ["zwykła zmiana", await variant(doc, { "word/document.xml": (s) => s.replace("4000", "5000") }), false]]) {
      await open(page, doc, { suggest: false });
      const said = await page.evaluate(async ([a, b]) => {
        const u8 = (s) => Uint8Array.from(atob(s), (c) => c.charCodeAt(0));
        document.querySelectorAll(".toast").forEach((x) => x.remove());
        await ensureLazyFeature("compare");
        compareLast = { source: u8(b), refBytes: u8(a), refName: "starsza.docx" };
        document.querySelectorAll("#compareNewer button[data-newer]").forEach((x) => x.classList.toggle("is-on", x.dataset.newer === "current"));
        const seen = [], real = window.toast;
        window.toast = (m, ...r) => { seen.push(m); return real(m, ...r); };
        await createRedlineDocument();
        window.toast = real;
        return seen.join(" | ");
      }, [doc.toString("base64"), newer.toString("base64")]);
      check(`porównanie (${what}): ${warns ? "mówi, że czegoś nie da się odrzucić" : "bez ostrzeżenia"}`, /nie da się odrzucić/.test(said) === warns, said);
    }
  });

  // ── pytanie o imię ─────────────────────────────────────────────────────────
  await scenario("imię", async () => {
    const page = await boot({ name: "", dialog: "" });
    await open(page, doc, { suggest: false });
    const tracked = await page.evaluate(async () => { const z = await JSZip.loadAsync(originalFileBytes); await rlSetTrackRevisions(z, true); return __b64(await z.generateAsync({ type: "uint8array" })); });
    await open(page, Buffer.from(tracked, "base64"), { suggest: false });
    await page.waitForFunction(() => dwbTrack.isOn());
    await sleep(2200);
    const dialog = page.locator("dialog[open], [role=dialog]:visible, [role=alertdialog]:visible").filter({ hasText: "kto poprawia" });
    check("imię: samo otwarcie pliku ze śledzeniem o nic nie pyta", (await dialog.count()) === 0);
    // sama decyzja w Recenzji to nie zmiana do podpisania
    const anna = await variant(Buffer.from(tracked, "base64"), { "word/document.xml": (s) => s.replace("4000 zł.</w:t></w:r>", '4000 zł.</w:t></w:r><w:ins w:id="50" w:author="Anna" w:date="2026-12-01T08:00:00Z"><w:r><w:t xml:space="preserve"> dopisek</w:t></w:r></w:ins>') });
    await open(page, anna, { suggest: false });
    await page.waitForFunction(() => dwbTrack.isOn());
    await page.evaluate(() => applyDocumentEdit({ op: "revisions", action: "reject", ids: null }));
    await sleep(2200);
    check("imię: samo „Odrzuć” o nic nie pyta", (await dialog.count()) === 0);
    await open(page, Buffer.from(tracked, "base64"), { suggest: false });
    await page.waitForFunction(() => dwbTrack.isOn());
    await caret(page, "Kaucja");
    await page.keyboard.type(" i");
    await dialog.first().waitFor({ timeout: 6000 }).catch(() => {});
    check("imię: pytanie po pierwszej zmianie", (await dialog.count()) === 1);
    await dialog.first().locator("input").fill("Hania");
    await page.keyboard.press("Enter");
    await sleep(600);
    const r = await disk(page, null, { base: Buffer.from(tracked, "base64") });
    check("imię: poprawki podpisane podanym imieniem", r.authors.join() === "Hania" && !r.rej, JSON.stringify([r.authors, r.rej]));
    await caret(page, "Kaucja");
    await page.keyboard.type(" x");
    await sleep(2000);
    check("imię: drugi raz nie pyta", (await dialog.count()) === 0);
  });

  await context?.close();
  check("aplikacja: brak błędów strony", !errors.length, errors.slice(0, 3).join(" | "));
};
