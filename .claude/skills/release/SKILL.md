---
name: release
description: Procedura wydania Documents Workbench: podbicie wersji, wpis w „Co nowego”, format commita i PR. Użyj, gdy Mateusz prosi o wydanie, nową wersję albo gdy zmiana ma trafić do użytkowników.
---

# Wydanie

Scalenie PR do `main` wdraża apkę na Vercel (produkcja). Wydanie to więc zwykły PR z dodatkowymi
krokami niżej; scala go Szeregowy, gdy `check` w CI jest zielony. Agent nie scala i nie pushuje na `main`.

## Kroki

1. Gałąź od aktualnego `origin/main` (`git fetch`, potem nowa gałąź). Sprawdź `git log -3 origin/main`:
   jeśli numer, który chcesz nadać, już tam poszedł, weź kolejny.
2. Wersja `vMAJOR.MM.PP`: `npm run release` (+1), `npm run release -- skok` (do okrągłej …0 albo …5),
   `-- minor`, `-- major` albo `-- vX.YY.ZZ`. Skrypt podmienia wersję w `sw.js`, `app/core.js`,
   `index.html` i `app/pdfjs-worker.mjs`; sprawdź w `git diff`, że nic poza wersjami się nie zmieniło.
   Wersja w `sw.js` (`CACHE_VERSION`) jest tym, co każe przeglądarkom pobrać nową apkę.
3. Wpis na górze `WHATS_NEW` w `app/whats-new.js` (okno „Co nowego”): `v`, `pl` i `en`, prostym
   językiem, co zmienia się dla użytkownika (nie dla programisty). Bez nazw prywatnych plików.
4. Sprawdzenie: `scripts/check.sh` musi przejść, a zmiana widoczna dla użytkownika ma dowód ze
   skilla `verify` (telefon 390x844 i komputer, Chromium i WebKit). Zmiana w service workerze
   albo buildzie: sprawdź też zbudowane `dist/` i tryb offline (`npm run test:pwa`).
5. Commit: `typ(docs): krótki tytuł po polsku (vX.YY.ZZ)`, pusta linia, potem punkty „- …”
   (typy: `feat`, `fix`, `perf`, `chore`). Bez dopisków o AI i bez emoji.
6. PR do `main` (`git push -u origin <gałąź>`, `gh pr create`). W opisie: co się zmienia dla
   użytkownika, wersja, jak sprawdzone (dowód z `verify`). Poczekaj na zielone `check` i zgłoś,
   że PR jest gotowy do scalenia.
7. Po scaleniu (robi Szeregowy): wdrożenie rusza samo; `git pull` na `main` i usunięcie gałęzi.
