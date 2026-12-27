// Przypis dolny za długi na dół strony nie znika z Edycji, wydruku ani PDF — w bramce CI (scripts/notes-long-playwright.js).
// Chromium; WebKit jest w dlugie-przypisy-webkit.mjs, żeby oba mogły iść równolegle.
import { spawnSync } from "node:child_process";
import path from "node:path";
import { fileURLToPath } from "node:url";

const script = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../notes-long-playwright.js");
process.exit(spawnSync(process.execPath, [script], { env: { ...process.env, ENGINE: "chromium" }, stdio: "inherit" }).status === 0 ? 0 : 1);
