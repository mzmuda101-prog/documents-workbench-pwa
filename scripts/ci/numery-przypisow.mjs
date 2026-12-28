// Numeracja przypisów od nowa na każdej stronie i własne znaki, a do tego reguły numeracji z Worda i losowe układy — w bramce CI.
// Chromium; WebKit jest w numery-przypisow-webkit.mjs, żeby oba mogły iść równolegle.
import { spawnSync } from "node:child_process";
import path from "node:path";
import { fileURLToPath } from "node:url";

const dir = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const go = ([file, env]) => spawnSync(process.execPath, [path.join(dir, file)], { env: { ...process.env, ENGINE: "chromium", ...env }, stdio: "inherit" }).status === 0;
const ok = [["notes-pages-playwright.js"], ["notes-numbering-playwright.js"], ["notes-random-playwright.js", { EACHPAGE: "1", SEEDS: "1-12" }]].map(go);
process.exit(ok.every(Boolean) ? 0 : 1);
