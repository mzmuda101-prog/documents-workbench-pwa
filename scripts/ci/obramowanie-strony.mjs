// Obramowanie strony: położenie ramek jak w Wordzie, okienko, zapis, szkic, telefon (Chromium; WebKit: obramowanie-strony-webkit.mjs).
import { spawnSync } from "node:child_process";
import { fileURLToPath } from "node:url";

const test = fileURLToPath(new URL("../page-borders-playwright.js", import.meta.url));
process.exit(spawnSync(process.execPath, [test], { env: { ...process.env, ENGINE: "chromium" }, stdio: "inherit" }).status === 0 ? 0 : 1);
