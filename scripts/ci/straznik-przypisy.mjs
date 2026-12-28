// Strażnik liczy przypisy, a wklejka z innego dokumentu zostawia sam tekst i komunikat — w bramce CI (scripts/notes-guard-playwright.mjs).
// WebKit (Safari, iPad) jest w straznik-przypisy-webkit.mjs, żeby oba mogły iść równolegle.
import { spawn } from "node:child_process";
import path from "node:path";
import { fileURLToPath } from "node:url";

const script = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../notes-guard-playwright.mjs");
const go = (env) => new Promise((done) => spawn(process.execPath, [script], { env: { ...process.env, ENGINE: "chromium", ...env }, stdio: "inherit" }).on("close", (code) => done(code === 0)));
const ok = await Promise.all([{ DEVICE: "komputer" }, { DEVICE: "telefon" }].map(go));
process.exit(ok.every(Boolean) ? 0 : 1);
