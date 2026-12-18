---
name: verify
description: Jak naprawdę sprawdzić zmianę w Documents Workbench w działającej apce, na telefonie 390x844 i na komputerze, w Chromium i WebKit, z próbą złamania i zrzutem ekranu jako dowodem. Użyj przed zgłoszeniem, że zmiana jest gotowa, i zawsze, gdy zmiana dotyczy tego, co widać lub co da się kliknąć.
---

# Sprawdzenie zmiany w apce

Zielone testy mówią, że nic z tego, co już pilnowane, się nie zepsuło. Nie mówią, że nowa rzecz
działa. Ten skill daje dowód: Ty sam przeszedłeś zmienione miejsce w prawdziwej przeglądarce
i masz zrzut. Najpierw `scripts/check.sh` (bramka), potem to.

## 1. Start apki

- Serwer testów: `curl -s -o /dev/null -w "%{http_code}" http://127.0.0.1:7823/`; gdy nie 200,
  `python3 scripts/test-server.py 7823 &`. Inny folder (worktree) lub zajęty port: dowolny wolny
  port z zakresu 7823-7899 i `APP_URL=http://127.0.0.1:<port>/` przy każdym poleceniu.
- Zmiana w `app/`, `styles/`, `index.html` albo `sw.js` działa od razu (serwer podaje pliki z
  folderu). Zmiana w buildzie, service workerze albo w nowych plikach: sprawdź też zbudowane
  `dist/` (`npm run build`, potem serwer na `dist/`), bo tak działa produkcja.

## 2. Przejście przez zmienione miejsce

Sterownik testerów daje prawdziwą przeglądarkę z dotykiem; każde polecenie zwraca JSON.
Imię sesji dowolne, krótkie, ascii. Każde wywołanie pisz w całości (bez zmiennych na polecenie).

```
node scripts/tester/drive.mjs start <imię> --device=iphone|iphone-landscape|ipad|desktop --run=<przebieg>
node scripts/tester/drive.mjs look <imię>          # zrzut (shot) + elements [{i, role, name, x, y}] + caret (akapit, komórka) + dialog + downloads
node scripts/tester/drive.mjs tap <imię> --el=<i>  # albo --xy=x,y (piksele jak na zrzucie) albo "tekst przycisku"
node scripts/tester/drive.mjs type <imię> "tekst"
node scripts/tester/drive.mjs key <imię> Enter     # jak w Playwright: Backspace, Shift+ArrowLeft, Control+z, Meta+z
node scripts/tester/drive.mjs drag <imię> x1,y1 x2,y2   # myszą (zaznaczanie); z --finger [--hold=ms] palcem (telefon, iPad)
node scripts/tester/drive.mjs hold <imię> --el=<i> [--ms=600]
node scripts/tester/drive.mjs scroll <imię> 400    # dodatnie w dół; --dx= w bok; --xy=x,y nad przewijanym miejscem
node scripts/tester/drive.mjs wait <imię> 1500
node scripts/tester/drive.mjs open-file <imię> <ścieżka>   # po „Otwórz”, „Wstaw obraz”…
node scripts/tester/drive.mjs paste <imię> --text="…" [--html="<table>…</table>"]
node scripts/tester/drive.mjs text <imię>          # tekst dokumentu (sprawdzenie treści po zapisie)
node scripts/tester/drive.mjs select <imię> --el=<i> "<opcja>"
node scripts/tester/drive.mjs reopen <imię>        # zamknij kartę i otwórz apkę od nowa
node scripts/tester/drive.mjs errors <imię>        # błędy JavaScriptu od ostatniego razu
node scripts/tester/drive.mjs feel <imię>          # pomiary odczucia: martwe stuknięcia, czas reakcji, skoki
node scripts/tester/drive.mjs stop <imię>          # zawsze na końcu, także po błędzie
```

Urządzenia: `iphone` = 390x844 w WebKit (telefon), `ipad` = 820x1180 WebKit, `desktop` =
1440x900 Chromium. Sprawdź zmianę co najmniej na `iphone` i na `desktop`: to daje 390 px oraz
WebKit i Chromium. Zmiana dotykowa albo układowa: dodaj `ipad`. Zrzut `shot` zawsze obejrzyj
narzędziem Read; nie zgaduj z listy elementów.

Dokument otwiera się w trybie Czytania; do pisania przełącz na Edycję. Pliki do otwierania:
`docs/samples/*.docx` (ścieżką względną). Zdjęcie do wstawienia: `docs/testerzy/zdjecie-testowe.jpg`,
nigdy zrzut ekranu apki.

Pętla: `look` -> obejrzyj zrzut -> jedna czynność -> `look`. Co kilka czynności `errors`.
Co wstawiasz do dokumentu (tabela, linia, pole, obraz): wstaw, usuń (Delete/Backspace), Enter
obok, Cofnij/Ponów, kopiuj/wklej, zapisz i otwórz z powrotem (`open-file`, potem `text`).

## 3. Jedna próba złamania

Zrób jedną rzecz, która powinna się nie udać, i sprawdź, że apka zachowuje się rozsądnie:
puste pole, bardzo długi tekst, Cofnij tuż po wstawieniu, zmiana zaraz po zapisie, odświeżenie
(`reopen`) w środku pracy, plik bez uprawnień, tryb offline. Wybierz tę, której zmiana
najbardziej się obawia. Utrata tego, co wpisał użytkownik, albo cichy błąd to wynik krytyczny.

## 4. Dowód

W podsumowaniu podaj: urządzenia, co klikałeś, wynik próby złamania i ścieżki zrzutów (`shot`
z `look`, pliki w `output/testerzy/<przebieg>/<imię>/`). Zrzuty z telefonu i z komputera, przed
i po, jeśli zmiana coś zmienia wizualnie. Bez zrzutu nie ma dowodu. Czego nie dało się sprawdzić
(prawdziwy iPhone, klawiatura iOS, gesty wieloma palcami, Word): napisz wprost.

## Testerzy AI

Do szerszego przeglądu (kilka osób, prawdziwe zadania, raport z odczuciem) jest `/testerzy`
i agent `tester-apki`; oba korzystają ze sterownika opisanego wyżej.
