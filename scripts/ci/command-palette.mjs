// Test Palety poleceń w bramce CI (scripts/check.sh).
// Uruchamia scripts/command-palette-playwright.js w Chromium (desktop) i WebKit (telefon 390 px).
import { spawn } from "node:child_process";
import path from "node:path";
import { fileURLToPath } from "node:url";

const DIR = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const SCRIPT = path.join(DIR, "command-palette-playwright.js");

const run = (label, extraEnv) =>
  new Promise((resolve) => {
    const child = spawn(process.execPath, [SCRIPT], {
      env: { ...process.env, ...extraEnv },
      stdio: "inherit",
    });
    child.on("close", (code) => resolve({ label, ok: code === 0 }));
  });

const r1 = await run("Chromium desktop", { ENGINE: "chromium", MOBILE: "0" });
const r2 = await run("Chromium mobile 390", { ENGINE: "chromium", MOBILE: "1" });
if (!r1.ok || !r2.ok) process.exit(1);
