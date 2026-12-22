// Sugerowanie niczego nie gubi (scripts/suggest-safe-playwright.js) w bramce CI: Chromium, potem WebKit.
import { spawnSync } from "node:child_process";
import path from "node:path";
import { fileURLToPath } from "node:url";

const SCRIPT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..", "suggest-safe-playwright.js");
const failed = ["chromium", "webkit"].filter((ENGINE) => spawnSync(process.execPath, [SCRIPT], { env: { ...process.env, ENGINE }, stdio: "inherit" }).status !== 0);
process.exit(failed.length ? 1 : 0);
