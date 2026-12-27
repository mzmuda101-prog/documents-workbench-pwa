// Losowe dokumenty: każde słowo przypisu widać w Edycji i wydruku, z właściwym numerem, bez nachodzenia — w bramce CI (scripts/notes-random-playwright.js).
// WebKit (Safari, iPad); Chromium jest w losowe-przypisy.mjs.
import { spawnSync } from "node:child_process";
import path from "node:path";
import { fileURLToPath } from "node:url";

const script = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../notes-random-playwright.js");
process.exit(spawnSync(process.execPath, [script], { env: { ...process.env, ENGINE: "webkit" }, stdio: "inherit" }).status === 0 ? 0 : 1);
