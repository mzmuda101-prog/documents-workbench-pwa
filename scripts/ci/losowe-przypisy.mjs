// Losowe dokumenty: każde słowo przypisu widać w Edycji i wydruku, z właściwym numerem, bez nachodzenia — w bramce CI (scripts/notes-random-playwright.js).
// Chromium; WebKit jest w losowe-przypisy-webkit.mjs, żeby oba mogły iść równolegle.
import { spawnSync } from "node:child_process";
import path from "node:path";
import { fileURLToPath } from "node:url";

const script = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../notes-random-playwright.js");
const go = (env) => spawnSync(process.execPath, [script], { env: { ...process.env, ENGINE: "chromium", ...env }, stdio: "inherit" }).status === 0;
// drugi raz z innymi metrykami czcionki (jak na innym systemie); 21, 34, 51 i 90 gubiły słowo z końca strony
const ok = [{}, { FONTS: "1", SEEDS: "1-16,21,34,51,90" }].map(go);
process.exit(ok.every(Boolean) ? 0 : 1);
