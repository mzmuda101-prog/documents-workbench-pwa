// Dymki palcem, myszą i klawiaturą (wspólny moduł app/toast-stack.js): Chromium i WebKit.
import { spawn } from "node:child_process";
import path from "node:path";
import { fileURLToPath } from "node:url";

const DIR = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const SCRIPT = path.join(DIR, "toast-gesture-playwright.js");

const run = (label, extraEnv) =>
  new Promise((resolve) => {
    const child = spawn(process.execPath, [SCRIPT], {
      env: { ...process.env, ...extraEnv },
      stdio: "inherit",
    });
    child.on("close", (code) => resolve({ label, ok: code === 0 }));
  });

const r1 = await run("Chromium", { ENGINE: "chromium" });
const r2 = await run("WebKit", { ENGINE: "webkit" });
if (!r1.ok || !r2.ok) process.exit(1);
