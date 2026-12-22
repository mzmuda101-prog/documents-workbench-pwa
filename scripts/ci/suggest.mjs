// Sugerowanie niczego nie gubi (scripts/suggest-safe-playwright.js) w bramce CI, Chromium (WebKit: suggest-webkit.mjs, osobno, żeby CI mogło je puścić na innej maszynie).
import { spawnSync } from "node:child_process";
import path from "node:path";
import { fileURLToPath } from "node:url";

const SCRIPT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..", "suggest-safe-playwright.js");
process.exit(spawnSync(process.execPath, [SCRIPT], { env: { ...process.env, ENGINE: "chromium" }, stdio: "inherit" }).status === 0 ? 0 : 1);
