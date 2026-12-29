// Marginesy, układ strony i podgląd wydruku (menu „Marginesy” nad podglądem) w Chromium i WebKit naraz: scripts/layout-playwright.js.
import { spawn } from "node:child_process";
import { fileURLToPath } from "node:url";

const test = fileURLToPath(new URL("../layout-playwright.js", import.meta.url));
const codes = await Promise.all(["chromium", "webkit"].map((ENGINE) => new Promise((done) => {
  spawn(process.execPath, [test], { env: { ...process.env, ENGINE }, stdio: "inherit" }).on("exit", done);
})));
if (codes.some((c) => c !== 0)) process.exit(1);
