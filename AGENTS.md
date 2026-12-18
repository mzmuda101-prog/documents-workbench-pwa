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

## Sprawdzanie kodu

- `npm run check` (TypeScript) sprawdza pliki z `// @ts-check` na górze; nowe pliki zaczynaj od tej linii, żeby błędy typów wychodziły przed wdrożeniem.
- `npm run lint` (Biome) łapie tylko reguły na prawdziwe błędy.
