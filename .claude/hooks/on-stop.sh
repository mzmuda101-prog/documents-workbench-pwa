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
