# Zapisz jako PDF — plan wdrożenia

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Widoczny przycisk „Zapisz jako PDF” w Eksporcie, Podgląd wydruku w trybie PDF z podpowiedzią dla przeglądarki i nazwa pliku PDF = nazwa dokumentu.

**Architecture:** Bez nowego modułu. `export-panel.js` woła `dwbPrint.open({ pdf: true })`; `print-preview.js` w trybie PDF zmienia etykietę przycisku i pokazuje pasek `.pp-tip`; `print()` podmienia `document.title` na czas druku.

**Tech Stack:** czysty JS (globalne skrypty), CSS, Playwright.

**Spec:** `docs/superpowers/specs/2026-12-01-zapisz-jako-pdf-design.md`

## Global Constraints
- Jedna funkcja = jedno miejsce: `#exPrintBtn` znika, drukowanie zostaje w Plik → Drukuj i Ctrl/⌘+P.
- Każdy tekst UI w PL i EN (`app/language.js`), bez emoji.
- Wygląd PDF-a bez zmian (ta sama ścieżka `window.print()`).
- Tryb podglądu otwartego `.pdf` bez zmian.

## Review Focus
- Zamknięcie podglądu bez druku i ponowne otwarcie przez Plik → Drukuj: etykieta „Drukuj…” i brak `.pp-tip` (tryb PDF nie może „przykleić się”).
- `document.title` po druku wraca do poprzedniej wartości (także gdy `afterprint` nie przyjdzie — przywrócenie też przy zamknięciu podglądu).
- Nazwa z kropkami/bez rozszerzenia („raport.v2.docx” → „raport.v2”), brak nazwy → „dokument” (reużyć `exportBaseName()`).
- Telefon 390 px: pasek `.pp-tip` zawija tekst, nie ucina go i nie wypycha paska poziomo.
- Przełączenie języka: podpowiedź w języku aplikacji w chwili otwarcia.

---

### Task 1: Zapisz jako PDF (przycisk, tryb PDF podglądu, nazwa pliku)

**Files:**
- Modify: `index.html:362-363` (panel Eksport)
- Modify: `app/export-panel.js:8,165-168`
- Modify: `app/print-preview.js` (`showOverlay`, `print`, `open`, `close`)
- Modify: `app/language.js` (PL ok. l. 440, 973; EN ok. l. 2089, 2622)
- Modify: `styles/app.css` (obok `.pp-warn`)
- Test: `scripts/export-stats-playwright.js:58-63`

**Interfaces:**
- Produces: `dwbPrint.open(opts?: { pdf?: boolean }): Promise<void>`; klucze i18n `exportPdf`, `exportPdfHint`, `ppSavePdf`, `ppPdfTipIos`, `ppPdfTipSafari`, `ppPdfTipOther`.
- Consumes: `exportBaseName()` z `export-panel.js` (globalna).

- [ ] **Step 1: Test.** W `export-stats-playwright.js` zamienić klik `#exPrintBtn` na:
  - `check("Eksport: brak starego przycisku druku", !(await page.$("#exPrintBtn")))`
  - klik `#exPdfBtn` → `.pp-overlay .pp-sheet` z „Umowa najmu” (jak dotąd);
  - `.pp-print` ma tekst `"Zapisz jako PDF"`; `.pp-tip` widoczny i zawiera `"Zapisz jako PDF"` lub `"Zachowaj w Plikach"`;
  - nadpisać `window.print = () => { window.__ppTitle = document.title }`, klik `.pp-print` → `__ppTitle` równe `exportBaseName()`; po `dispatchEvent(new Event("afterprint"))` tytuł wraca do zapamiętanego wcześniej;
  - Escape, potem `dwbPrint.open()` → `.pp-print` = `"Drukuj…"` i brak `.pp-tip`.
- [ ] **Step 2:** `npm test -- export-stats` → FAIL (brak `#exPdfBtn`).
- [ ] **Step 3: Kod.**
  - `index.html`: w miejscu `exPrintBtn` przycisk `#exPdfBtn` (`btn primary`, `data-i18n="exportPdf"`) przeniesiony na górę `.panel-body` (przed opisem TXT), pod nim `<p class="hint" data-i18n="exportPdfHint">`.
  - `export-panel.js`: `exPdfBtn` → `dwbPrint.open({ pdf: true })`, zapas `printDocument()`.
  - `print-preview.js`: `open(opts = {})` zapisuje `pdfMode = !!opts.pdf` (ponowne `open()` z „Marginesów” zachowuje bieżący tryb — wywołuje `open({ pdf: pdfMode })`); `showOverlay` w trybie PDF: `.pp-print` = `t("ppSavePdf")`, element `<div class="pp-tip" role="note">` za `.pp-bar` z tekstem z `pdfTip()`; `pdfTip()`: iOS (`/iP(hone|ad|od)/` w UA lub Mac UA z `maxTouchPoints > 1`) → `ppPdfTipIos`, Safari (`Safari` bez `Chrome|Chromium|Edg|Firefox|FxiOS|CriOS`) → `ppPdfTipSafari`, reszta → `ppPdfTipOther`; `print()`: zapamiętaj `document.title`, ustaw `exportBaseName()`, przywróć w `afterprint` (`{ once: true }`) i w `close()`.
  - `language.js` (PL / EN):
    - `exportPdf`: „Zapisz jako PDF” / “Save as PDF”
    - `exportPdfHint`: „Strony jak w podglądzie wydruku, tekst da się zaznaczać.” / “Pages as in print preview, text stays selectable.”
    - `ppSavePdf`: „Zapisz jako PDF” / “Save as PDF”
    - `ppPdfTipOther`: „W następnym oknie w polu „Miejsce docelowe” wybierz „Zapisz jako PDF” i kliknij Zapisz.” / “In the next window, set “Destination” to “Save as PDF” and click Save.”
    - `ppPdfTipSafari`: „W następnym oknie kliknij „PDF” w lewym dolnym rogu i wybierz „Zapisz jako PDF”.” / “In the next window, click “PDF” in the lower-left corner and choose “Save as PDF”.”
    - `ppPdfTipIos`: „W następnym oknie stuknij Udostępnij u góry, potem „Zachowaj w Plikach”.” / “In the next window, tap Share at the top, then “Save to Files”.”
    - usunąć `exportPrint`, `exportPrintHint` (zostaje `exportPrintFail`).
  - `app.css`: `.pp-tip` jak `.pp-warn`, ale kolor informacyjny (akcent), `overflow-wrap: anywhere`.
- [ ] **Step 4:** `npm test -- export-stats` i `npm test -- print-pages-word` → PASS (Chromium + WebKit); `npm run check`, `npm run lint` → 0 błędów; zrzut `.pp-overlay` w trybie PDF przy 390 px — tekst `.pp-tip` cały widoczny.
- [ ] **Step 5: Wydanie** `v1.01.67`: wpis w `app/whats-new.js` (PL/EN), `npm run release`, `smoke` + `pwa-offline`, commit `feat(docs): wyraźny „Zapisz jako PDF” w Eksporcie z podpowiedzią (v1.01.67)` bez dopisków o AI, push.
