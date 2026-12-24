#!/usr/bin/env bash
# Stop hook: gdy w repo są zmiany względem origin/main, odpala scripts/check.sh.
# Przechodzi -> exit 0. Pada -> skrót porażek na stderr i exit 2 (agent wraca do poprawek).
# Nigdy exit 1 (Claude Code uznałby hook za zepsuty). Limit 3 nieudanych prób na sesję:
# po nim systemMessage i exit 0. Licznik w $TMPDIR po session_id, zerowany po sukcesie.

LIMIT=3
ROOT="$(cd "$(dirname "$0")/../.." && pwd)"
cd "$ROOT" || exit 0

INPUT="$(cat)"
SID="$(printf '%s' "$INPUT" | node -e 'let d="";process.stdin.on("data",c=>d+=c).on("end",()=>{try{process.stdout.write(String(JSON.parse(d).session_id||""))}catch{}})' 2>/dev/null)"
SID="$(printf '%s' "${SID:-default}" | tr -c 'A-Za-z0-9_-' '_')"
COUNTER="${TMPDIR:-/tmp}/dwb-stop-hook-$SID.count"

# Zmiany względem origin/main: zacommitowane, niezacommitowane i nowe pliki.
# Brak origin/main (np. płytki klon) = traktujemy jak zmiany.
if git rev-parse --verify -q origin/main >/dev/null 2>&1; then
  if git diff --quiet origin/main -- 2>/dev/null && [ -z "$(git ls-files --others --exclude-standard 2>/dev/null)" ]; then
    rm -f "$COUNTER"
    exit 0
  fi
fi

# Odcisk całego kodu (pliki śledzone i nowe, bez ignorowanych), liczony na kopii indeksu, więc nie rusza repo.
# Kod, który już raz przeszedł, nie jest sprawdzany ponownie; każda zmiana pliku daje nowy odcisk.
PASSED="$(git rev-parse --git-path check-passed)"
fingerprint() (
  T="$(mktemp -d "${TMPDIR:-/tmp}/stop-odcisk.XXXXXX")" || exit 1
  trap 'rm -rf "$T"' EXIT
  mkdir "$T/obj" && cp -p "$(git rev-parse --git-path index)" "$T/index" || exit 1
  GIT_ALTERNATE_OBJECT_DIRECTORIES="$(git rev-parse --path-format=absolute --git-path objects)"
  export GIT_ALTERNATE_OBJECT_DIRECTORIES GIT_OBJECT_DIRECTORY="$T/obj" GIT_INDEX_FILE="$T/index"
  git add -A 2>/dev/null && git write-tree
)
FP="$(fingerprint)"
if [ -n "$FP" ] && [ "$FP" = "$(cat "$PASSED" 2>/dev/null)" ]; then rm -f "$COUNTER"; exit 0; fi

# Trzy przypadki bez ponownych testów, wszystkie tylko dla wypchniętego kodu bez niezapisanych zmian
# (nowe pliki .md to notatki i raporty, nie idą do wydania). Każda wątpliwość = testy.
SHA="$(git rev-parse HEAD 2>/dev/null)"
if ST="$(git status --porcelain --untracked-files=all 2>/dev/null)" && [ -z "$(printf '%s' "$ST" | grep -vE '^\?\? .*\.md"?$')" ] && [ -n "$(git branch -r --contains HEAD 2>/dev/null)" ]; then
  # 1. Nic tu nie powstało (np. recenzja): historia HEAD tej kopii to samo przełączanie gałęzi.
  # Bez „Fast-forward”: tak wchodzi też praca z drugiej kopii repo.
  MOVES="$(git log -g --format='[%gs]' HEAD 2>/dev/null)"
  if [ -n "$MOVES" ] && ! printf '%s\n' "$MOVES" | grep -qvE '^\[((reset|checkout|clone|branch): .*)?\]$'; then rm -f "$COUNTER"; exit 0; fi
  # 2. CI (ten sam check.sh) jest już zielone dla tego commita.
  # 3. CI właśnie go sprawdza: bez zielonego CI i tak nic nie wejdzie do main. Porażkę CI odsyła ten, kto pilnuje PR.
  # Awaria GitHuba, brak przebiegu, porażka, przerwanie i przebieg starszy niż 30 min = testy tutaj.
  # Tuż po pushu przebieg pojawia się po chwili, stąd trzy próby.
  for TRY in 1 2 3; do
    CI="$(timeout 20 gh run list --workflow check.yml --commit "$SHA" --limit 1 --json headSha,status,conclusion,createdAt --jq '.[] | .headSha + " " + (if .conclusion == "success" or ((.status == "queued" or .status == "pending" or .status == "in_progress") and now - (.createdAt | fromdate) < 1800) then "ok" else "nie" end)' 2>/dev/null)" || break
    if [ "$CI" = "$SHA ok" ]; then rm -f "$COUNTER"; exit 0; fi
    [ -z "$CI" ] && [ "$TRY" -lt 3 ] || break
    sleep 5
  done
fi

COUNT=0
[ -f "$COUNTER" ] && COUNT="$(cat "$COUNTER" 2>/dev/null)"
case "$COUNT" in ''|*[!0-9]*) COUNT=0 ;; esac

say_giving_up() {
  printf '{"systemMessage":"scripts/check.sh nadal pada po %s próbach w tej sesji. Hook przestaje blokować; sprawdź ręcznie: scripts/check.sh"}\n' "$LIMIT"
}

if [ "$COUNT" -ge "$LIMIT" ]; then say_giving_up; exit 0; fi

LOG="$(mktemp "${TMPDIR:-/tmp}/dwb-check-XXXXXX")"
bash scripts/check.sh >"$LOG" 2>&1
RC=$?

if [ "$RC" -eq 0 ]; then
  rm -f "$COUNTER" "$LOG"
  # Zapisz odcisk tylko, gdy kod nie zmienił się w trakcie testów.
  if [ -n "$FP" ] && [ "$FP" = "$(fingerprint)" ]; then echo "$FP" >"$PASSED"; fi
  exit 0
fi

COUNT=$((COUNT + 1))
echo "$COUNT" >"$COUNTER"
{
  echo "scripts/check.sh nie przeszedł (próba $COUNT z $LIMIT). Popraw przyczynę w kodzie; nie osłabiaj testów ani sprawdzeń."
  sed -n '/^check.sh: PORAŻKI/,$p' "$LOG"
  echo "--- szczegóły (linie z błędami) ---"
  grep -E '❌|FAIL|error|Error|BŁĄD' "$LOG" | head -40
  echo "--- koniec wyjścia ---"
  tail -15 "$LOG"
  echo "Pełny log: $LOG"
} >&2

if [ "$COUNT" -ge "$LIMIT" ]; then say_giving_up; exit 0; fi
exit 2
