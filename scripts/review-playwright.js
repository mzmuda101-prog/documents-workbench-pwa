// review-playwright.js — panel Recenzja (app/review-panel.js + app/docx-revisions.js).
//
// Fixture: docs/samples/review-sample.docx (node scripts/gen-review-docx.mjs) — dwóch autorów,
// wstawienia/usunięcia/przeniesienia/formatowanie/znaki akapitu/tabela/nagłówek, komentarze
// z odpowiedzią, przypisy. Sprawdza TREŚĆ PLIKU po operacji (nie tylko UI).

const fs = require("fs");
const JSZip = require("jszip");
const { createTestPage, bootApp, loadDocxFile, assertNoErrors } = require("./docx-test-helpers");

const results = [];
const check = (name, ok, detail) => results.push({ name, ok: !!ok, detail });

const fileState = (page) => page.evaluate(async () => {
  const z = await JSZip.loadAsync(originalFileBytes);
  const x = await z.file("word/document.xml").async("string");
  const d = new DOMParser().parseFromString(x, "application/xml");
  const hdr = await z.file("word/header1.xml").async("string");
  const comments = await z.file("word/comments.xml").async("string");
  return {
    body: collectParagraphElements(d.documentElement, "body").map(revParaText),
    marks: (x.match(/<w:(ins|del|moveFrom|moveTo|rPrChange|pPrChange)\b/g) || []).length,
    hdr: revText(new DOMParser().parseFromString(hdr, "application/xml").documentElement),
    comments: (comments.match(/<w:comment\b/g) || []).length,
    refs: (x.match(/commentReference/g) || []).length,
  };
});

// Koniec operacji z panelu: plakietka (odświeża się po przerysowaniu dokumentu) i lista mają docelowy stan.
// Czekamy na ten stan, nie na czas — na obciążonym komputerze przerysowanie trwa ponad sekundę.
// Gdy stan nie nadejdzie, zwraca opis tego, co widać (sprawdzenie pada).
const settled = async (page, badge, rows) => {
  const see = () => page.evaluate(() => `plakietka ${document.querySelector("#panel-review > summary .panel-count")?.textContent || "brak"}, lista ${document.querySelectorAll("#rvChanges .rv-row").length}`);
  await page.waitForFunction(([b, n]) => (document.querySelector("#panel-review > summary .panel-count")?.textContent || "") === b
    && document.querySelectorAll("#rvChanges .rv-row").length === n, [badge, rows], { timeout: 20000 }).catch(() => {});
  return see();
};

const NOTICE = "\\(12\\).*\\(3\\).*(Recenzja|Zmiany i komentarze)";
// Zapisuje każdy dymek od otwarcia strony: krótki dymek nie może zniknąć między sprawdzeniami.
const watchToasts = (page) => page.evaluate(() => {
  window.__toasts = [];
  new MutationObserver(() => {
    window.__toasts = [...new Set([...window.__toasts, ...[...document.querySelectorAll(".toast .toast-msg")].map((e) => e.textContent)])];
    window.__together = [...document.querySelectorAll(".toast:not(.out) .toast-msg")].map((e) => e.textContent);
  }).observe(document.getElementById("toastContainer"), { childList: true, subtree: true, characterData: true });
});
// Czy dymki pasujące do wszystkich wzorów były widoczne JEDNOCZEŚNIE (żaden nie podmienił drugiego).
const waitToasts = async (page, patterns) => {
  const ok = await page.waitForFunction((ps) => ps.every((p) => (window.__together || []).some((s) => new RegExp(p).test(s))), patterns, { timeout: 20000 }).then(() => true, () => false);
  return { ok, seen: await page.evaluate(() => window.__toasts.join(" | ")) };
};

// Otwarcie zmienionej kopii próbki; `before` = co zrobić w stronie tuż przed otwarciem.
async function noticeAfterOpen(browser, { name, settings, before }, patterns) {
  const zip = await JSZip.loadAsync(fs.readFileSync("docs/samples/review-sample.docx"));
  if (settings) zip.file("word/settings.xml", settings);
  const page = await browser.newPage();
  await bootApp(page);
  await loadDocxFile(page, "docs/samples/sample.docx");
  await watchToasts(page);
  if (before) await page.evaluate(before);
  await page.locator("#fileInput").setInputFiles({ name, mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document", buffer: await zip.generateAsync({ type: "nodebuffer" }) });
  const res = await waitToasts(page, patterns);
  await page.close();
  return res;
}

async function openReview(page) {
  await page.evaluate(async () => {
    setSidebarOpen(true);
    document.getElementById("panel-review").open = true;
    await ensureLazyFeature("review");
    await runReviewScan();
  });
  await page.waitForFunction(() => document.getElementById("toolsPanel").getBoundingClientRect().left >= 0, null, { timeout: 5000 });
  await page.waitForTimeout(300);
}

async function run() {
  const { browser, page, errors } = await createTestPage();
  await bootApp(page);
  await page.evaluate(() => { window.confirm = () => true; });
  await watchToasts(page);
  await loadDocxFile(page, "docs/samples/review-sample.docx");

  // ── po otwarciu: komunikat i plakietka ─────────────────────────────────────
  // liczenie idzie w tle po narysowaniu — czekamy na komunikat, nie na czas
  const notice = await waitToasts(page, [NOTICE]);
  check("komunikat po otwarciu: 12 zmian i 3 komentarze", notice.ok, notice.seen);
  check("plakietka przy panelu Recenzja = 15", (await page.textContent("#panel-review > summary .panel-count").catch(() => "")) === "15");

  // plik z włączonym śledzeniem ma dwa komunikaty; jeden nie może podmienić drugiego
  const tracked = await noticeAfterOpen(browser, {
    name: "sledzenie.docx",
    settings: '<?xml version="1.0"?><w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:trackRevisions/></w:settings>',
  }, [NOTICE, "śledzenie zmian"]);
  check("plik ze śledzeniem: widać oba komunikaty naraz", tracked.ok, tracked.seen);

  // liczenie poprzedniego dokumentu kończy się w trakcie otwierania następnego
  const early = await noticeAfterOpen(browser, {
    name: "kopia.docx",
    before: () => {
      const real = countDocxRevisions;
      let free = () => {}, first = true;
      const gate = new Promise((r) => { free = () => r({ changes: 0, comments: 0 }); });
      window.countDocxRevisions = (bytes) => { if (first) { first = false; return gate; } return real(bytes); };
      document.addEventListener("dwb:doc-loading", () => free(), { once: true });
      refreshReviewCounts();
    },
  }, [NOTICE]);
  check("liczenie poprzedniego pliku nie gubi komunikatu nowego", early.ok, early.seen);

  // starsze liczenie, które skończy się później niż nowsze, nie może nadpisać wyniku
  const late = await page.evaluate(async () => {
    const real = countDocxRevisions;
    let free = () => {}, first = true;
    const gate = new Promise((r) => { free = () => r({ changes: 99, comments: 0 }); });
    window.countDocxRevisions = (bytes) => { if (first) { first = false; return gate; } return real(bytes); };
    const older = refreshReviewCounts();
    await refreshReviewCounts();
    free();
    await older;
    window.countDocxRevisions = real;
    appFrame.syncPanelCounts();
    return document.querySelector("#panel-review > summary .panel-count")?.textContent;
  });
  check("spóźnione starsze liczenie nie zmienia plakietki", late === "15", late);

  // ── lista ──────────────────────────────────────────────────────────────────
  await openReview(page);
  const counts = await page.evaluate(() => ({
    changes: document.querySelectorAll("#rvChanges .rv-row").length,
    comments: document.querySelectorAll("#rvComments .rv-row").length,
    replies: document.querySelectorAll("#rvComments .rv-reply").length,
    notes: document.querySelectorAll("#rvNotes .rv-row").length,
    summary: document.getElementById("rvSummary").textContent,
    authors: [...document.querySelectorAll("#rvAuthor option")].map((o) => o.textContent),
    header: [...document.querySelectorAll("#rvChanges .rv-meta")].some((m) => /w nagłówku/.test(m.textContent)),
    del: document.querySelector("#rvChanges .rv-del .rv-text")?.textContent,
    anchor: document.querySelector("#rvComments .rv-anchor")?.textContent,
  }));
  check("12 zmian, 2 komentarze (+1 odpowiedź), 2 przypisy", counts.changes === 12 && counts.comments === 2 && counts.replies === 1 && counts.notes === 2, JSON.stringify(counts));
  check("filtr autorów: wszyscy + Anna + Jan", counts.authors.length === 3 && counts.authors.some((a) => /Anna Nowak \(6\)/.test(a)), counts.authors.join(", "));
  check("zmiana w nagłówku jest oznaczona", counts.header);
  check("usunięty tekst widać na liście („14”)", counts.del === "14", counts.del);
  check("komentarz pokazuje zakomentowany tekst", counts.anchor === "„Kara umowna”", counts.anchor);

  await page.click("#rvComments .rv-row.is-jump");
  await page.waitForTimeout(150);
  check("klik w komentarz podświetla akapit w podglądzie", await page.evaluate(() => /Kara umowna/.test(document.querySelector(".search-hit-active")?.textContent || "")));

  // ── Czytanie: klik w komentowany tekst = karta komentarza tylko do podglądu ──
  const cmPt = await page.evaluate(() => {
    const s = document.querySelector('span[data-cm-kind="start"]');
    s.scrollIntoView({ block: "center" });
    const tn = document.createTreeWalker(s.parentElement.closest("p"), NodeFilter.SHOW_TEXT).nextNode();
    const r = document.createRange(); r.setStart(tn, 1); r.setEnd(tn, 2);
    const b = r.getBoundingClientRect();
    return { x: b.left + b.width / 2, y: b.top + b.height / 2 };
  });
  // wstążka: nieprzypięty panel leży nad dokumentem — przed klikaniem w tekst schowaj go (jak użytkownik)
  await page.evaluate(() => { if (document.body.classList.contains("rb-on") && isSidebarOpen()) setSidebarOpen(false); });
  await page.waitForTimeout(300);
  await page.mouse.click(cmPt.x, cmPt.y);
  await page.waitForTimeout(250);
  const roCard = await page.evaluate(() => { const c = document.querySelector(".comment-card"); return c ? { text: c.querySelector(".cc-list").textContent + c.querySelector(".cc-ro-note").textContent, buttons: c.querySelectorAll("button:not(.cc-more)").length, ro: readOnlyMode } : null; });
  check("Czytanie: klik w komentowany tekst pokazuje komentarz bez przycisków zmian", roCard && roCard.ro && /5% to nie za dużo/.test(roCard.text) && roCard.buttons === 0 && /trybie Edycja/.test(roCard.text), JSON.stringify(roCard));
  await page.keyboard.press("Escape");
  await page.waitForTimeout(100);
  check("Czytanie: Esc chowa kartę komentarza", !(await page.evaluate(() => !!document.querySelector(".comment-card"))));
  await page.evaluate(() => { if (document.body.classList.contains("rb-on")) dwbShortcuts.openToolPanel("panel-review"); }); // z powrotem do panelu
  await page.waitForTimeout(350);
  const endLi = await page.evaluate(() => { const li = document.querySelector('ol.dwb-notes > li[data-dwb-note^="endnote:"]'); return li ? `${li.value}/${getComputedStyle(li).listStyleType}` : ""; });
  check("lista przypisów końcowych numerowana jak w Wordzie (i, nie 0)", !endLi || endLi === "1/lower-roman", endLi);

  // ── Edycja: akapity ze złożoną treścią są zablokowane, zwykłe edytowalne ─────
  await page.evaluate(() => { readModeEl.checked = false; readModeEl.dispatchEvent(new Event("change", { bubbles: true })); });
  await page.waitForTimeout(400);
  const locks = await page.evaluate(() => collectPreviewParagraphElements(document.querySelector(".docx-preview-host")).map((p) => `${p.dataset.lock || "-"}:${p.isContentEditable}`));
  // akapit z odnośnikiem do przypisu (9) — od 2026-10-04 edytowalny, odnośnik to „wyspa” (doc-notes.js)
  // od 2026-11-13 jak w Wordzie: w akapicie ze wstawką / usunięciem się pisze (review-margin-playwright
  // sprawdza zapis); blokuje tylko zmiana formatu fragmentu (5) i przeniesienie z zakresem (11)
  check("blokady: wstawka/usunięcie edytowalne (2, 4), zmiana formatu (5) i przeniesienie (11) zablokowane; przypis końcowy (9) edytowalny",
    locks[1] === "-:true" && locks[3] === "-:true" && locks[4] === "lockTracked:false" && locks[10] === "lockTracked:false" && locks[8] === "-:true", locks.join(" "));
  check("akapit ze zmianą tylko formatu AKAPITU (wyrównanie) edytowalny — zapis tekstu jej nie rusza", locks[5] === "-:true", locks[5]);
  check("akapit z samym komentarzem da się edytować", locks[2] === "-:true", locks[2]);
  check("mapowanie: w podglądzie tyle akapitów treści, ile w pliku (bez nagłówka i przypisów)",
    await page.evaluate(() => collectPreviewParagraphElements(document.querySelector(".docx-preview-host")).length === baselineParagraphRuns.length));

  // wpisz w akapit 3 („Kara umowna…”) — potem operacja z panelu scala to z plikiem
  await page.evaluate(() => {
    const p = collectPreviewParagraphElements(document.querySelector(".docx-preview-host"))[2];
    p.focus();
    const r = document.createRange(); r.selectNodeContents(p); r.collapse(false);
    const sel = getSelection(); sel.removeAllRanges(); sel.addRange(r);
  });
  await page.keyboard.type(" DOPISANE");
  await page.waitForTimeout(300);

  // ── pojedyncza zmiana: ✗ na „30” (wstawienie) → zostaje „14”? nie: ✗ odrzuca tylko wstawienie
  await page.click("#rvChanges .rv-ins .rv-reject");
  let seen = await settled(page, "14", 11);
  let s = await fileState(page);
  // 12 zmian = 11 w treści + 1 w nagłówku
  check("✗ na jednym wstawieniu: „30” znika, usunięcie „14” dalej czeka", s.body[1] === "Termin płatności wynosi  dni." && s.marks === 10, `${s.body[1]} / ${s.marks}`);
  check("wpisany tekst trafił do SWOJEGO akapitu, nagłówek nie wszedł w treść",
    /Kara umowna wynosi 5% wartości zlecenia\. DOPISANE$/.test(s.body[2]) && !s.body.some((b) => /Poufne/.test(b)) && s.body.length === 13, JSON.stringify(s.body.slice(0, 4)));
  check("lista odświeżona po zmianie (11)", seen === "plakietka 14, lista 11", seen);

  // Cofnij przywraca
  await page.evaluate((s) => { if (typeof dwbRibbon !== "undefined" && dwbRibbon?.isOn()) { if (document.body.classList.contains("rb-reading")) document.querySelector('.mode-btn[data-mode="edit"]').click(); dwbRibbon.reveal(s); } }, "#undoBtn").then(async () => page.click("#undoBtn"));
  seen = await settled(page, "15", 12);
  s = await fileState(page);
  check("Cofnij przywraca zmianę (11 znaczników w treści)", s.marks === 11 && s.body[1] === "Termin płatności wynosi 30 dni.", `${s.body[1]} / ${s.marks}`);
  check("po Cofnij lista w panelu znów ma 12", seen === "plakietka 15, lista 12", seen);

  // ── autor: Akceptuj tylko zmiany Jana ──────────────────────────────────────
  await page.selectOption("#rvAuthor", "Jan Kowalski");
  check("przycisk mówi, czyje zmiany", /Jan Kowalski/.test(await page.textContent("#rvAcceptAllBtn")));
  await page.evaluate(() => document.getElementById("rvAcceptAllBtn").click());
  await settled(page, "9", 6);
  s = await fileState(page);
  check("akceptacja Jana: jego wstawki są w tekście, zmiany Anny czekają",
    s.body.includes("Zleceniodawca niezwłocznie zgłasza usterki.") && s.body.includes("Cały nowy akapit od Jana.") && /projekt/.test(s.hdr) && s.marks === 6, `${s.marks} ${s.hdr}`);

  // ── komentarze: usuń wszystkie ─────────────────────────────────────────────
  await page.evaluate(() => document.getElementById("rvRemoveCommentsBtn").click());
  await settled(page, "6", 6);
  s = await fileState(page);
  check("usuń komentarze: brak komentarzy i odwołań w pliku", s.comments === 0 && s.refs === 0, JSON.stringify({ c: s.comments, r: s.refs }));

  // ── reszta (Anna): Odrzuć wszystkie ────────────────────────────────────────
  // pole autora bywa ukryte (jeden autor) — selectOption czekał wtedy 30 s na widoczność i błąd
  // był połykany; ustawiamy wartość wprost (2026-10-02: test 36 s → kilka sekund)
  await page.evaluate(() => { const s = document.getElementById("rvAuthor"); if (s) { s.value = ""; s.dispatchEvent(new Event("change", { bubbles: true })); } });
  await page.evaluate(() => document.getElementById("rvRejectAllBtn").click());
  seen = await settled(page, "", 0);
  s = await fileState(page);
  check("odrzuć resztę: „14 dni”, akapity osobno, przeniesienie wraca, brak znaczników",
    s.marks === 0 && s.body[1] === "Termin płatności wynosi 14 dni." && s.body.includes("Początek zdania") && s.body.includes("Przeniesiony fragment. Stały tekst."), JSON.stringify(s.body));
  check("po wszystkim: plakietka zniknęła", !(await page.$("#panel-review > summary .panel-count")), seen);
  check("pusta lista mówi „Brak śledzonych zmian”", /Brak śledzonych zmian/.test(await page.textContent("#rvChanges")));

  // plik po zmianach dalej się otwiera (podgląd bez błędów)
  const unlocked = await page.evaluate(() => collectPreviewParagraphElements(document.querySelector(".docx-preview-host")).map((p) => p.dataset.lock || "-"));
  check("po rozstrzygnięciu zmian akapit 2 znów edytowalny (i nic nie jest zablokowane)", unlocked[1] === "-" && unlocked.every((l) => l === "-"), unlocked.join(" "));
  check("podgląd dokumentu działa po zmianach", await page.evaluate(() => document.querySelectorAll(".docx-preview-host p").length > 5));

  // ── dokument z podziałami strony = kilka <section> w podglądzie ────────────
  // Dawniej brana była tylko PIERWSZA sekcja (6 z 34 akapitów) → edycja dalszych stron trafiała źle.
  const multi = await page.evaluate(async () => {
    const res = await fetch("docs/samples/headings-sample.docx");
    const z = await JSZip.loadAsync(await res.arrayBuffer());
    let x = await z.file("word/document.xml").async("string");
    let n = 0;
    x = x.replace(/<\/w:p>/g, (m) => (++n === 5 || n === 12 ? `</w:p><w:p><w:r><w:br w:type="page"/></w:r></w:p>` : m));
    z.file("word/document.xml", x);
    const blob = await z.generateAsync({ type: "blob" });
    await ingestFile(new File([blob], "strony.docx", { type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document" }));
    await new Promise((r) => setTimeout(r, 600));
    const host = document.querySelector(".docx-preview-host");
    return { sections: host.querySelectorAll("section.docx").length, preview: collectPreviewParagraphElements(host).length, base: baselineParagraphRuns.length };
  });
  check("kilka stron: akapity ze WSZYSTKICH sekcji podglądu = akapity pliku", multi.sections >= 3 && multi.preview === multi.base, JSON.stringify(multi));

  assertNoErrors(errors, "review");
  await browser.close();
  let failed = 0;
  for (const r of results) {
    console.log(`${r.ok ? "✅" : "❌"} ${r.name}${!r.ok && r.detail ? `  (${r.detail})` : ""}`);
    if (!r.ok) failed += 1;
  }
  if (failed) { console.error(`\n${failed} z ${results.length} nie przeszło`); process.exit(1); }
  console.log(`\n✅ recenzja: ${results.length}/${results.length}`);
}

run().catch((e) => { console.error(e); process.exit(1); });
