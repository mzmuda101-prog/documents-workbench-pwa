// Sugerowanie niczego nie gubi (scripts/suggest-safe-playwright.js) w bramce CI, WebKit (Chromium: suggest.mjs).
import { spawnSync } from "node:child_process";
import path from "node:path";
import { fileURLToPath } from "node:url";

const SCRIPT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..", "suggest-safe-playwright.js");
process.exit(spawnSync(process.execPath, [SCRIPT], { env: { ...process.env, ENGINE: "webkit" }, stdio: "inherit" }).status === 0 ? 0 : 1);
