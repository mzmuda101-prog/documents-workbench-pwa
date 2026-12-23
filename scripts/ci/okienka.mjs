// Okienka nie gubią wpisanego tekstu, „Plik” znika po szybkim zamknięciu, linki w ciemnym motywie — w bramce CI (scripts/okienka-playwright.js).
// Chromium; WebKit jest w okienka-webkit.mjs, żeby oba mogły iść równolegle.
import { spawnSync } from "node:child_process";
import path from "node:path";
import { fileURLToPath } from "node:url";

const script = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../okienka-playwright.js");
process.exit(spawnSync(process.execPath, [script], { env: { ...process.env, ENGINE: "chromium" }, stdio: "inherit" }).status === 0 ? 0 : 1);
