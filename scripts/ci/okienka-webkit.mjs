// Druga połowa okienka.mjs (ten sam test w WebKit), osobno, żeby CI mogło puścić obie naraz.
import { spawnSync } from "node:child_process";
import path from "node:path";
import { fileURLToPath } from "node:url";

const script = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../okienka-playwright.js");
process.exit(spawnSync(process.execPath, [script], { env: { ...process.env, ENGINE: "webkit" }, stdio: "inherit" }).status === 0 ? 0 : 1);
