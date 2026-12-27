// Przypis dolny za długi na dół strony nie znika z Edycji, wydruku ani PDF — w bramce CI (scripts/notes-long-playwright.js).
// WebKit (Safari, iPad); Chromium jest w dlugie-przypisy.mjs.
import { spawnSync } from "node:child_process";
import path from "node:path";
import { fileURLToPath } from "node:url";

const script = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../notes-long-playwright.js");
process.exit(spawnSync(process.execPath, [script], { env: { ...process.env, ENGINE: "webkit" }, stdio: "inherit" }).status === 0 ? 0 : 1);
