// Okienka nie gubią wpisanego tekstu, „Plik” znika po szybkim zamknięciu, linki w ciemnym motywie — w bramce CI (scripts/okienka-playwright.js).
import { spawnSync } from "node:child_process";
import path from "node:path";
import { fileURLToPath } from "node:url";

const script = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../okienka-playwright.js");
let ok = true;
for (const ENGINE of ["chromium", "webkit"]) ok = spawnSync(process.execPath, [script], { env: { ...process.env, ENGINE }, stdio: "inherit" }).status === 0 && ok;
process.exit(ok ? 0 : 1);
