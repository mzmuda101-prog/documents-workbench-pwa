// Nagłówek i stopka: panel „Pola”, obrót ekranu z otwartym okienkiem, stuknięcie na iPadzie — w bramce CI (scripts/check.sh).
import { spawnSync } from "node:child_process";
import path from "node:path";
import { fileURLToPath } from "node:url";

const script = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../naglowek-stopka-playwright.js");
let ok = true;
for (const ENGINE of ["chromium", "webkit"]) ok = spawnSync(process.execPath, [script], { env: { ...process.env, ENGINE }, stdio: "inherit" }).status === 0 && ok;
process.exit(ok ? 0 : 1);
