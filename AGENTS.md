# Documents Workbench

PWA do pracy z dokumentami Worda (.docx) i PDF w przeglądarce, także offline i na telefonie lub iPadzie.
Czysty JavaScript, HTML i CSS, bez frameworka; esbuild tylko skleja pliki w `dist/`.

## Jak pracujemy

- Zmiany idą przez PR, bo `main` jest produkcją na Vercel: push na `main` od razu wdraża apkę, a w repo nie ma innej siatki bezpieczeństwa niż CI. Agent nie scala i nie pushuje na `main`; scala Szeregowy, gdy `check` jest zielony.
- Gotowe znaczy: `scripts/check.sh` przechodzi, a `verify` (skill) pokazuje dowód z działającej apki. Samo „testy przeszły” nie wystarcza, bo nie mówi, że nowa rzecz działa.
- Pliki `.claude/hooks/`, `.claude/settings.json`, `scripts/check.sh` i `.github/workflows/` są zablokowane dla agenta, żeby nie dało się osłabić sprawdzeń. Gdy trzeba je zmienić, zgłoś to Mateuszowi.
- Nowy test do bramki dodaje się jako plik w `scripts/ci/` (opis w `scripts/ci/README.md`); `scripts/check.sh` sam go uruchomi.
- Wydanie (wersja, wpis „Co nowego”, commit, PR) opisuje skill `release`.
- W tym folderze może równolegle pracować inna sesja lub agent, więc zacznij od `git status` i `git log -3` i nie nadpisuj cudzych niezacommitowanych zmian.

## Wzorzec to prawdziwy Word

Zachowanie wzorowane na Wordzie sprawdzaj w prawdziwym Wordzie, bo zgadywanie daje błędy, których nie widać w przeglądarce: `npm run word:compare`, skrypty `word:oracle:*` i walidator `npm run ooxml:validate`. Porównuj wszystkie widoki (`VIEW=edit`, `ENGINE=webkit DPR=2`), bo Edycja ma równać się wydrukowi i Wordowi. Różnice zaakceptowane świadomie są w `docs/testerzy/swiadomie-inaczej.md`.

## Miary jakości

- `npm run pdf:score` ocenia import PDF na puli 31 plików (średnia ok. 89%). Nie widzi przelewania stron, więc liczbę stron sprawdzaj przez `word:compare`.
- `npm run ocr:score` mierzy OCR; Paddle wypadł gorzej niż tesseract (99,1%) i został odłożony.
- Plan jakości, niezmienniki i korpus: `docs/JAKOSC.md`.

## Testy i porty

- `npm run dev` działa na http://127.0.0.1:3000, serwer testów na 7823. WebKit nie wpuszcza na niektóre porty (np. 4190), więc pusta strona oznacza, że warto zajrzeć do konsoli i zmienić port (`APP_URL`).
- `npm test` pomija kroki, których zmiana nie dotyczy; `-- słowo` puszcza tylko pasujące, `-- --dry` pokazuje plan. Pełny `npm run test:all` jest na duże wydania, bo trwa długo; nie puszczaj nic dłuższego niż kilka minut bez uprzedzenia. Chaos-testy równolegle (`SEEDS=1,7,13`), nie `RUNS=30`.
- Rzecz, którą da się wstawić do dokumentu (tabela, linia, pole, obraz), testuj od razu w pełnym cyklu: wstaw, usuń (Delete, Backspace, Wytnij), Enter obok, Cofnij i Ponów, kopiuj i wklej, zapis i otwarcie (także w Wordzie), telefon 390x844, podgląd wydruku. Chromium i WebKit.
- Nowe pliki i ścieżki testuj też na zbudowanym `dist/`, bo produkcja to `dist/`, a nie źródła.
- W testach `__dwbAutoDialog` wymaga `await`, a pauz nie skracaj przed sprawdzeniem, że „nic się nie stało”.
- Telefon to 390x844 (iPhone). Układ ma tam działać bez przewijania całej strony w bok.

## Zasady UI

- Każde `:hover` stoi w `@media (hover: hover)`, żeby nie zostawało „przyklejone” na dotyku; ramki fokusu przycisków przez `:focus-visible` albo `.kbd-focus`.
- Litery nie są skrótami klawiszowymi, bo klawiatury tabletowe ich nie obsługują; F1-F12 tylko jako alias.
- Wydruk zachowuje co najmniej 12,7 mm od krawędzi kartki, bo drukarki tam obcinają.
- To, co może się nie zmieścić, przewija się; nic nie ucina się po cichu.
- Jedna funkcja ma jedno miejsce (karta, menu, panel); powtórka tylko z dobrym powodem, np. menu kontekstowe.
- Bez emoji w UI, kodzie i commitach.

## Koło poleceń

Koło (środkowy przycisk, Q, dwa palce na tablecie) i jego edytor (zębatka pod kołem) to wspólny moduł `app/quick-wheel.js`
(+ `styles/quick-wheel.css`), który ma być IDENTYCZNY w documents-workbench-pwa i sheet-workbench-pwa: zmianę robi się w jednym
repo i przenosi 1:1, a dane aplikacji podaje tylko cienki plik (`app/quick-wheel-docs.js`). API opisuje README na górze modułu.

Rejestr koła to `quick-wheel-docs.js`. Polecenia wstążki wykrywa `discoverRibbon()` z przycisków `#ribbon [data-rb-act]`, więc po
dodaniu przycisku do wstążki zwykle nie trzeba nic robić: sam pojawia się w edytorze (nie w „ostatnich”: te odpalają się bez potwierdzenia). Wykryte polecenie jest
domyślnie „auto”: da się je wybrać w kole, ale szybki ruch (tryb ekspercki) go nie uruchamia. Wpis w rejestrze (`ALL`, pole `act` =
akcja przycisku) dodajesz tylko po to, by nadać opis, skrót, miejsca (`places`) albo uznać polecenie za bezpieczne (bez `auto`), oraz
dla poleceń spoza wstążki. Polecenie, które nadpisuje albo usuwa treść, dostaje `danger: true` (w kodzie albo na liście `DANGER_ACTS`
/ słowach „usuń, wyczyść, odrzuć…”): szybki ruch go nie uruchamia, a kliknięcie go na wstążce nie dodaje go do „ostatnich”;
w edytorze ma znacznik „Usuwa dane” (opisane w `ALL`) albo „Zmienia dane” (wykryte).

## Dymki

Stos, gest palcem, rozwijanie i czas znikania dymków to wspólny moduł `app/toast-stack.js` (+ `styles/toast-stack.css`,
test `scripts/toast-gesture-playwright.js`), IDENTYCZNY w obu aplikacjach, na tych samych zasadach co koło. Treść dymka buduje
`toast()` w `core.js`; szczegóły błędu podaje się w `details`, a nie dopisuje do komunikatu.

## Sprawdzanie kodu

- `npm run check` (TypeScript, `checkJs`) sprawdza całe `app/` (`.js` i `.mjs`) i `sw.js`; `// @ts-check` na górze pliku nie jest już potrzebne.
- `node scripts/ci/typy-scisle.mjs` (krok bramki) pilnuje ostrzej, bo zwykły `check` nie widzi możliwego `null`: kluczowe moduły (zapis, łatanie DOCX, otwieranie) muszą przejść sprawdzenie null/undefined, a każdy nowy plik także opis typów parametrów w JSDoc. Listy wyjątków w tym pliku mają tylko maleć. Gdy `tsc` coś zgłasza, popraw kod albo opisz typ; `@ts-ignore`, `@ts-expect-error` i `@ts-nocheck` bramka odrzuca.
- Typy wspólne dla wielu plików są w `globals.d.ts`, bo pliki apki to zwykłe skrypty ze wspólnymi zmiennymi globalnymi.
- `npm run lint` (Biome) łapie tylko reguły na prawdziwe błędy.
