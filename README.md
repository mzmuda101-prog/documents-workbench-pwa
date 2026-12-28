# Documents Workbench PWA

Lokalny, offline-first warsztat do przeglądania, tworzenia, edycji i zapisywania dokumentów Worda (`.docx`) oraz importu PDF w przeglądarce — bez wysyłania plików na serwer.

**Wersja na żywo:** [documents-workbench-pwa.vercel.app](https://documents-workbench-pwa.vercel.app)  
**Siostrzana aplikacja:** [Sheet Workbench PWA](https://github.com/mzmuda101-prog/sheet-workbench-pwa) ([wersja na żywo](https://sheet-workbench-pwa.vercel.app))

![Widok desktopowy Documents Workbench z pełną wstążką edycyjną i otwartym przewodnikiem](docs/images/screenshot-desktop.png)

## Najważniejsze funkcje (v1.02.04)

### Edycja dokumentów `.docx` i tworzenie od zera
- **Pełna wstążka edycyjna** w wariancie uproszczonym lub klasycznym (karty *Narzędzia główne*, *Wstaw*, *Układ*, *Recenzja*, *Korespondencja*, *Widok*, *Asystent* oraz kontekstowa *Tabela*), przełączanie trybów *Czytanie / Sugerowanie / Edycja* i wielokartowa praca na kilku plikach naraz.
- **Tworzenie dokumentów od pustej kartki** oraz **edycja inline (WYSIWYG)** istniejących plików `.docx` — zapis przez ZIP-patch zachowuje oryginalną strukturę OOXML; obsługa File System Access API (zapis w miejscu) i „Zapisz jako”.
- **Wierność jak w Wordzie**: podział stron z marginesami i regułami łamania wierszy, przypisy dolne i końcowe, tabele (wyrównanie 3×3, sortowanie, zmiana szerokości kolumn), pola formularza, zakładki i odsyłacze, obrazy z opływaniem, wklejanie z zachowaniem stylów (Word, Notatki Apple, Google Docs, HTML, Markdown), Cofnij/Ponów.
- **Czcionki zastępcze offline**: darmowe kroje o identycznych szerokościach liter dla brakujących Calibri, Cambria, Arial, Times New Roman, Courier New i Georgia (Carlito, Caladea, Arimo, Tinos, Cousine, Gelasio) — dokumenty łamią się jak w Wordzie także na telefonie i systemach bez Office.

### Import PDF, równania matematyczne, OCR i skaner zdjęć
- **PDF → `.docx` lokalnie w przeglądarce** (`pdf.js` w Web Workerze): rekonstrukcja układu stron, tabel, nagłówków i grafiki bez wysyłania pliku do chmury.
- **Wzory matematyczne (LaTeX ↔ OMML)**: konwersja zapisu liniowego (LaTeX) na natywne, edytowalne równania Worda (`m:oMath` / `m:oMathPara`) i z powrotem, z podglądem MathML na żywo — również podczas importu z PDF.
- **Lokalny OCR (`tesseract.js`) i skaner zdjęć**: rozpoznawanie tekstu (PL/EN) ze skanów i zdjęć kartki (JPG/PNG/WEBP/HEIC) z automatycznym wykrywaniem narożników, prostowaniem perspektywy i wybielaniem tła.

### Szybkie koło poleceń 2.0
- **Kontekstowe menu radialne** (`app/quick-wheel.js`): 8 wycinków — 2 stałe kotwice (Szukaj, Zapisz), 4 polecenia zależne od miejsca kliknięcia (tekst, zaznaczenie, tabela, obraz, nagłówek) oraz 2 ostatnio użyte.
- **Wiele sposobów wywołania**: środkowy przycisk myszy (klik lub gest przeciągnięcia w trybie eksperckim), przytrzymanie klawisza `Q` (wygodne na touchpadzie Maca i klawiaturze iPada) oraz stuknięcie dwoma palcami na tablecie.
- **Wbudowany edytor koła** (ikona zębatki pod tarczą) z automatycznym wykrywaniem poleceń ze wstążki. Moduł jest współdzielony 1:1 z Sheet Workbench.

![Szybkie koło poleceń 2.0 otwarte nad dokumentem w trybie edycji](docs/images/screenshot-wheel.png)

### Recenzja, porównywanie wersji, szablony i korekta
- **Śledzone zmiany i komentarze**: przeglądanie, akceptowanie i odrzucanie zmian (`w:ins` / `w:del`), wątki komentarzy z odpowiedziami i formatowaniem, filtrowanie po autorze.
- **Porównywanie wersji i opis zmian**: wykrywanie różnic w liczbach, kwotach, datach i akapitach z gotowym podsumowaniem do skopiowania.
- **Szablony i narzędzia redakcyjne**: Znajdź i zamień v2 (w tym regex), korespondencja seryjna, snippety z polami (`{{termin:data}}`, listy wyboru, pola formularza Worda), korekta ortografii offline (Hunspell w WASM + słowniki sjp.pl / EN), statystyki wyrazów zgodne z Wordem, eksport (TXT, Markdown, HTML, druk/PDF) oraz usuwanie danych osobowych z metadanych.

### Przyspieszenie przez Rust / WebAssembly
- Moduł **`rust/dwb-core`** (~4,4 tys. linii Rusta bez zewnętrznych zależności, kompilowany do `lib/dwb-wasm/dwb-core.wasm` i uruchamiany w Web Workerze z cichym fallbackiem na JS):
  - `xml` — szybki skaner XML dla dużych plików `.docx`,
  - `diff` — liniowy diff Myersa dla porównywania wersji,
  - `zip` — obsługa archiwów ZIP bez zbędnego kopiowania pamięci,
  - `ocr` i `photo` — wykrywanie orientacji, rotacja, prostowanie perspektywy i wybielanie tła.

### Opcjonalne wyszukiwanie semantyczne i lokalne AI (prywatność w 100%)
- **„Znajdź sens”**: opcjonalne lokalne wyszukiwanie semantyczne akapitów oparte na modelu **EmbeddingGemma 2** (domyślnie `q4`, opcjonalnie dokładniejszy `q8`, indeks 256-wymiarowy budowany wyłącznie w pamięci bieżącego dokumentu). Uruchamia się dopiero po kliknięciu na urządzeniu z WebGPU. **Tekst dokumentu nigdy nie opuszcza urządzenia** — z Hugging Face pobierane są wyłącznie wagi modelu, zapisywane w osobnym cache'u przeglądarki niezależnym od aktualizacji PWA.
- **Asystent AI, „Przepisz” i „Zapytaj dokument”**: opcjonalny lokalny model językowy (wbudowany w Chrome lub Qwen3.5 0.8B / 2B na WebGPU). Nic nie pobiera się bez zgody użytkownika; wyszukiwanie odpowiedzi w „Zapytaj dokument” oraz słownikowa poprawa błędów działają również całkowicie bez modelu AI.

### PWA, praca offline i widok mobilny
- Service Worker z obsługą trybu offline po pierwszym załadowaniu, interfejs PL / EN, jasny i ciemny motyw, tryb skupienia.
- Dopracowany widok na telefonie (`390×844` bez przewijania strony w bok) i iPadzie: przybliżanie dwoma palcami (pinch-zoom), przełączanie między widokiem mobilnym i desktopowym z zapamiętywaniem ustawień per orientacja.

<p align="center">
  <img src="docs/images/screenshot-mobile.png" alt="Widok mobilny Documents Workbench na ekranie 390×844" width="320" />
</p>

## Znane ograniczenia

- **Złożone dokumenty PDF**: wielokolumnowe układy magazynowe, niestandardowe czcionki osadzone lub mocno zagnieżdżone tabele po konwersji PDF → `.docx` mogą wymagać ręcznej korekty.
- **Zaawansowane obiekty Worda**: część specyficznych elementów (np. wybrane pola złożone, SmartArt czy komentarze z wbudowanymi polami/wzmiankami) jest świadomie oznaczana jako tylko do odczytu lub przepisywana bez zmian, aby uniknąć uszkodzenia pliku przy zapisie.
- **Funkcje WebGPU**: „Znajdź sens” (EmbeddingGemma 2) i lokalny Asystent AI wymagają przeglądarki ze wsparciem WebGPU oraz jednorazowego pobrania wag modelu.
- **Łamanie stron przy nietypowych fontach**: podgląd granic stron odpowiada Wordowi dla popularnych krojów Office i ich wbudowanych zamienników; dla rzadkich czcionek niedostępnych w systemie podział może być przybliżony.

## Architektura

- **Frontend**: czysty JavaScript (~69,5 tys. linii w `app/`), HTML i CSS bez frameworków; `esbuild` buduje paczkę produkcyjną w `dist/`.
- **Rdzeń obliczeniowy**: Rust → WebAssembly (`rust/dwb-core`, ~4,4 tys. linii: `diff`, `ocr`, `photo`, `xml`, `zip`).
- **Biblioteki ładowane leniwie**: `docx-preview`, `jszip`, `pdfjs-dist`, `tesseract.js`, `@huggingface/transformers`.

## Start lokalnie

```bash
npm install
npm run dev          # serwer deweloperski: http://127.0.0.1:3000/
# lub:
npm run serve        # serwer na porcie 7823: http://127.0.0.1:7823/
```

Build produkcyjny (katalog `dist/`):

```bash
npm run build
```

Kompilacja modułu Rust/WASM (wymaga narzędzi `rustc` + `wasm32-unknown-unknown`):

```bash
npm run wasm:build
```

## Testy i jakość

Repozytorium zawiera **~173 skrypty testowe Playwright** (Chromium + WebKit) oraz narzędzia walidacji zgodności z Microsoft Wordem:

```bash
scripts/check.sh          # szybka bramka przed PR (lint Biome, tsc, build, wybrane testy Chromium/WebKit i scripts/ci/)
npm test                  # selektywne uruchomienie testów dla bieżących zmian (np. npm test -- wheel pdf)
npm run test:all          # pełny zestaw testów + stress-test (przed większym wydaniem)
npm run lint              # Biome lint
npm run check             # kontrola typów TypeScript w całym app/ (bez kompilacji)
npm run ooxml:validate    # walidacja struktury OOXML zapisanych plików .docx
npm run word:compare      # porównanie renderowania z prawdziwym Microsoft Wordem (macOS)
npm run pdf:score         # pomiar jakości importu PDF na puli testowej
npm run ocr:score         # pomiar jakości OCR
```

## Przepływ pracy, CI i wdrożenie

- Gałąź `main` jest bezpośrednio połączona z wdrożeniem produkcyjnym na **Vercel** (`vercel.json`: `npm run build` → `dist/`).
- Zmiany wprowadzane są przez gałęzie robocze i **Pull Request do `main`**. Każdy PR uruchamia GitHub Actions (`.github/workflows/check.yml`), który wykonuje pełną bramkę `scripts/check.sh` na Node 26 z przeglądarkami Chromium i WebKit.
- Nowe wydania PWA podbijają wersję cache'u i zasobów przez:

```bash
npm run release           # +1 w sw.js, core.js i ?v= w index.html (np. v1.02.04 → v1.02.05)
```

## Autor

Mateusz Zmuda

## Licencja

Kod źródłowy: MIT — zobacz [LICENSE](./LICENSE).

Czcionki zastępcze w `assets/fonts/doc` mają własne licencje (SIL OFL 1.1 / Apache 2.0) — szczegóły w `assets/fonts/doc/README.txt`.

Branding, logo i zrzuty ekranu pozostają własnością autora.
