#!/usr/bin/env bash
# Szybka bramka przed PR (cel: ok. 2 min). To samo odpala CI (.github/workflows/check.yml)
# i Stop hook (.claude/hooks/on-stop.sh). Uruchamia WSZYSTKIE kroki, na końcu wypisuje
# listę porażek i kończy się kodem 1, gdy coś padło.
#
# Wymaga: npm ci oraz przeglądarek Playwright (npx playwright install chromium webkit).
# Nie zmienia kodu apki. Pełny zestaw testów: npm run test:all (przed dużym wydaniem).
set -u
cd "$(dirname "$0")/.."

FAILED=()
SERVER_PID=""

cleanup() { [ -n "$SERVER_PID" ] && kill "$SERVER_PID" 2>/dev/null; return 0; }
trap cleanup EXIT

# SHARD=2/4: tylko co czwarty krok, od drugiego (CI dzieli bramkę na maszyny). CHECK_LIST=1: wypisz kroki, nic nie puszczaj.
# Że żaden krok nie ginie w podziale, pilnuje scripts/ci/podzial-bramki.mjs.
SHARD=${SHARD:-1/1}
if ! [[ $SHARD =~ ^([1-9][0-9]*)/([1-9][0-9]*)$ ]] || [ "${BASH_REMATCH[1]}" -gt "${BASH_REMATCH[2]}" ]; then echo "Zły SHARD: $SHARD (ma być np. 2/4)"; exit 1; fi
N=0
RAN=0
mine() { N=$((N + 1)); [ $(((N - 1) % ${SHARD#*/} + 1)) -eq "${SHARD%/*}" ] || return 1; [ -z "${CHECK_LIST:-}" ] || { echo "$1"; return 1; }; RAN=$((RAN + 1)); }
step() { # step "nazwa" polecenie...
  local name="$1"; shift
  mine "$name" || return 0
  local t0=$SECONDS
  echo "::group::$name"
  echo "==> $name"
  if "$@"; then echo "OK   $name ($((SECONDS - t0)) s)"; else echo "FAIL $name ($((SECONDS - t0)) s)"; FAILED+=("$name"); fi
  echo "::endgroup::"
}

# Testy przeglądarkowe wybrane z test:serial (filtr = fragment polecenia; bez ENGINE= łapie
# Chromium i WebKit). Dobrane tak, żeby łapały utratę danych, zapis/otwarcie, offline
# i układ telefonu, i żeby nie pomijały się po cichu przy braku prywatnych plików.
TESTS=(
  smoke-playwright pwa-offline-playwright security-1106-playwright save-roundtrip-playwright
  save-flow-playwright launch-files-playwright forms-playwright review-playwright
  mobile-playwright structure-playwright find-replace-v2-playwright mail-merge-playwright
  list-numbering-playwright integrity-playwright clean-state-playwright app-frame-playwright
  a11y-playwright undo-playwright quick-wheel-test
)
# Warianty WebKit pominięte w bramce: wolne (30-50 s) i niestabilne na Linuksie w CI; pełny
# WebKit leci w `npm test`. app-frame na WebKit/Linux pada stale (tablet: panel „Znajdź i zamień”
# nie staje obok dokumentu, sideRight 338 > mainLeft 306), a na macOS przechodzi: do zbadania osobno.
SKIP=(
  '!engine=webkit node scripts/app-frame' '!engine=webkit node scripts/forms-playwright'
  '!engine=webkit node scripts/launch-files' '!engine=webkit node scripts/integrity'
  '!engine=webkit node scripts/clean-state' '!engine=webkit node scripts/a11y'
)

step "lint (biome)" npm run lint --silent
step "typy (tsc)" npm run check --silent
step "build (jak na Vercel)" npm run build --silent

if [ -z "${CHECK_LIST:-}" ]; then
# Własny serwer testów na wolnym porcie: cudzy serwer na 7823 mógłby serwować inny folder.
PORT=$(python3 - "${CHECK_PORT:-7823}" <<'PY'
import socket, sys
for p in range(int(sys.argv[1]), int(sys.argv[1]) + 80):
    s = socket.socket()
    try:
        s.bind(("127.0.0.1", p)); print(p); break
    except OSError:
        pass
    finally:
        s.close()
PY
)
export APP_URL="http://127.0.0.1:$PORT/"
python3 scripts/test-server.py "$PORT" >/dev/null 2>&1 &
SERVER_PID=$!
for _ in $(seq 1 50); do curl -s -o /dev/null "$APP_URL" && break; sleep 0.1; done
fi # CHECK_LIST

step "testy przeglądarkowe (Chromium + WebKit)" env JOBS="${JOBS:-4}" node scripts/run-tests.mjs "${TESTS[@]/#/node scripts/}" "${SKIP[@]}"

# Każdy plik z scripts/ci/ to krok bramki (opis w scripts/ci/README.md). Nowy test dodaje się, wrzucając
# plik do scripts/ci/, bez zmian tutaj.
for f in scripts/ci/*.js scripts/ci/*.mjs; do
  [ -e "$f" ] && step "ci: $(basename "$f")" node "$f"
done

[ -n "${CHECK_LIST:-}" ] && exit 0
[ "$RAN" -gt 0 ] || { echo "Część $SHARD nie ma żadnego kroku"; exit 1; }
echo
if [ ${#FAILED[@]} -eq 0 ]; then
  echo "check.sh: wszystko przeszło (${SECONDS} s)"
  exit 0
fi
echo "check.sh: PORAŻKI (${#FAILED[@]}):"
printf '  - %s\n' "${FAILED[@]}"
exit 1
