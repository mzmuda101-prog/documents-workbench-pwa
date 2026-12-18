// Warianty WebKit, które scripts/check.sh pomija na liście SKIP (kiedyś wolne i niestabilne na Linuksie w CI).
// Przyczyny niestabilności usunięte w testach (czekanie na ramkę/animację zamiast stałej pauzy), więc lecą w bramce.
// Lista ma być zgodna z SKIP w scripts/check.sh: gdy tam coś dojdzie, dopisz tutaj.
import { spawnSync } from "node:child_process";
import path from "node:path";
import { fileURLToPath } from "node:url";

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../..");
const filters = ["app-frame", "forms-playwright", "launch-files", "integrity", "clean-state", "a11y"].map((n) => `engine=webkit node scripts/${n}`);
const r = spawnSync(process.execPath, ["scripts/run-tests.mjs", ...filters], { cwd: ROOT, stdio: "inherit", env: { ...process.env, JOBS: process.env.JOBS || "4" } });
process.exit(r.status ?? 1);
