# Zapisz jako PDF — widoczny eksport z prowadzeniem za rękę

## Po co
Zapis do PDF już działa (okno druku → „Zapisz jako PDF”), ale ludzie go nie znajdują:
w Eksporcie widzą tylko „Drukuj”, a w oknie druku Chrome nie wiedzą, że PDF jest w polu
„Miejsce docelowe”. Cel: każdy bez szukania zapisze dokument jako PDF.

## Cele
- W Plik → Eksportuj na górze wyraźny przycisk **„Zapisz jako PDF”** (główny, `btn primary`).
- Po kliknięciu: Podgląd wydruku w trybie PDF — przycisk na pasku mówi „Zapisz jako PDF”
  zamiast „Drukuj”, a pod paskiem stoi podpowiedź, co kliknąć w następnym oknie, dopasowana
  do przeglądarki:
  - iPhone/iPad: „W oknie druku stuknij Udostępnij u góry → Zachowaj w Plikach.”
  - Safari na Macu: „W oknie druku kliknij „PDF” w lewym dolnym rogu → Zapisz jako PDF.”
  - pozostałe (Chrome, Edge, Firefox): „W oknie druku w polu „Miejsce docelowe” wybierz
    „Zapisz jako PDF” i kliknij Zapisz.”
- Plik PDF dostaje nazwę dokumentu (`document.title` = nazwa pliku bez `.docx` na czas druku,
  przywracany po `afterprint`). Dotyczy też zwykłego „Drukuj” — przy okazji, jak w Wordzie.
- Teksty PL i EN.

## Poza zakresem
- Własny generator PDF (warianty B i C) — odrzucone, patrz niżej.
- Tryb podglądu PDF (otwarty plik .pdf): bez zmian.
- Naprawa `window.print()` w aplikacji z ekranu początkowego na starszym iOS — osobny temat.

## Nie może się stać
- Dubel: stary przycisk „Drukuj / zapisz jako PDF” w Eksporcie znika; drukowanie zostaje tylko
  w Plik → Drukuj (i Ctrl/⌘+P).
- Zmiana wyglądu samego PDF-a — ma być identyczny jak dziś z druku.

## Podejścia
- **A (wybrane):** widoczny przycisk + podpowiedź w Podglądzie wydruku + nazwa pliku. Mało kodu,
  ta sama jakość PDF (zaznaczalny tekst), celuje w prawdziwy problem — schowanie funkcji.
- B: PDF ze „zdjęć” stron — tekst niezaznaczalny, duże pliki, brak niezawodnej biblioteki w Safari.
- C: własny wektorowy PDF (biblioteka + przepisanie układu) — tygodnie pracy, rozjazdy z podglądem.

## Jak (decyzje)
- `index.html` (#panel-export): `exPrintBtn` → `exPdfBtn` „Zapisz jako PDF” na górze panelu,
  podpowiedź pod nim zmieniona.
- `app/export-panel.js`: klik → `dwbPrint.open({ pdf: true })`. `printDocument()` (stara ścieżka
  bez podglądu) zostaje jako zapas, gdy `dwbPrint` brak.
- `app/print-preview.js`: `open(opts)` zapamiętuje tryb PDF; `showOverlay` zmienia etykietę
  przycisku i pokazuje pasek podpowiedzi (`.pp-tip`, styl jak `.pp-warn`, ale informacyjny);
  `print()` ustawia `document.title`.
- `app/language.js`: nowe klucze PL/EN.
- Test: rozszerzyć istniejący test podglądu wydruku (przycisk w Eksporcie → overlay z etykietą
  i podpowiedzią, `document.title` w czasie druku), Chromium + WebKit, telefon 390 px.

## Dla wykonawcy
- Wykrywanie przeglądarki: proste (iOS/iPadOS przez dotyk + Mac UA; Safari przez brak `Chrome`
  w UA). Pomyłka grozi tylko nietrafioną podpowiedzią.
