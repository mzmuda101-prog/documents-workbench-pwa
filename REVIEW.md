# Wskazówki dla recenzenta

Documents Workbench to aplikacja w przeglądarce (PWA, czysty JavaScript, bez frameworka) do
pracy z plikami Worda (.docx) i PDF, także offline, na telefonie i iPadzie. Scalenie do `main`
od razu wdraża ją na produkcję (Vercel), więc recenzja ma łapać to, co zaszkodzi użytkownikom.
Nie znasz kontekstu: nie zakładaj, że wiesz, jak „powinno” działać; sprawdź w kodzie.

## Poważny błąd (zgłaszaj zawsze)

- Utrata danych użytkownika: tekst, który wpisał, znika albo nie trafia do zapisanego pliku;
  zapis psuje plik (nie otwiera się w Wordzie); Cofnij/Ponów gubi zmianę; zamknięcie lub
  przeładowanie przy niezapisanych zmianach nie pyta.
- Zły wynik obliczeń: numeracja list i przypisów, liczniki słów/stron, podział na strony,
  wymiary i jednostki (mm, pt, twipy, EMU), kolejność sortowania.
- Zepsuty tryb offline albo „Odśwież aplikację”: zmiana w `sw.js`, w liście plików do cache,
  w wersjach `?v=` albo w buildzie (`scripts/build-release.mjs`), po której zainstalowana apka
  nie ładuje się bez sieci albo utknie na starej wersji. Wersje podbija `npm run release`;
  ręczna zmiana jednej z czterech wersji bez pozostałych to błąd.
- Układ na telefonie 390 px szerokości: treść ucięta zamiast przewijana, cała strona
  przewija się w bok, cel dotyku mniejszy niż ok. 44 px, przycisk zasłonięty klawiaturą.
- Zgodność z Wordem (i z Excelem w pokrewnych aplikacjach): zachowanie, które w prawdziwym
  Wordzie wygląda inaczej. Takie twierdzenie wymaga dowodu: wynik `npm run word:compare` albo
  skryptu `word:oracle:*`, nie przypuszczenie. Różnice zaakceptowane świadomie są w
  `docs/testerzy/swiadomie-inaczej.md`.
- Bezpieczeństwo: nowy sposób wczytania obcego pliku bez ograniczeń, `innerHTML` z danych
  z dokumentu bez czyszczenia, ładowanie skryptów z obcych adresów.

## Dowód

Każde twierdzenie o zachowaniu kodu podaj z miejscem `plik:linia` i jednym zdaniem, jak
dojść od tej linii do skutku (kto woła, jaka wartość tam trafia). Uwagi bez dowodu pomiń:
lepiej trzy pewne niż dziesięć domysłów. Nie zgłaszaj tego, czego nie umiesz wskazać w kodzie.

## Pomijaj

- `package-lock.json`, `lib/`, `dist/` (obce lub generowane), pliki w `docs/samples/`.
- Wszystko, co sprawdza CI (`scripts/check.sh`): lint (Biome), typy (tsc), build i szybkie
  testy przeglądarkowe. Nie powtarzaj ich wyniku; zgłoś tylko to, czego one nie pokrywają.
- Styl, nazwy, formatowanie, kolejność importów: drobiazgi, razem najwyżej 5 uwag.
- Ruszanie `.claude/hooks/`, `.claude/settings.json`, `scripts/check.sh`, `.github/workflows/`
  w PR, który nie jest o sprawdzaniach, to powód do zgłoszenia: ktoś mógł osłabić bramkę.
- Usunięcie pliku ze `scripts/ci/` albo wyłączenie w nim testu osłabia bramkę: zgłoś to jako poważne, chyba że PR wprost mówi, że Mateusz się zgodził.

## Przy okazji

- Zmiana widoczna dla użytkownika powinna mieć wpis na górze `app/whats-new.js` (PL i EN)
  i podbitą wersję tylko wtedy, gdy to wydanie.
- Nowy plik JS przechodzi `scripts/ci/typy-scisle.mjs` bez dopisywania go do list wyjątków.
- Wszystko, co da się wstawić do dokumentu (tabela, linia, pole, obraz), powinno mieć test
  pełnego cyklu: wstaw, usuń, Cofnij/Ponów, kopiuj/wklej, zapis i otwarcie.
