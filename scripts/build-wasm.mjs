#!/usr/bin/env node
// build-wasm.mjs — kompiluje rust/dwb-core do lib/dwb-wasm/dwb-core.wasm (+ opcjonalnie SIMD).
// Wymaga lokalnego rustc/cargo z targetem wasm32-unknown-unknown (oraz opcjonalnie wasm-opt).
// Gotowe pliki .wasm są w repo, więc `npm run build` (i Vercel) NIE potrzebuje Rusta.
import { execFileSync, spawnSync } from "child_process";
import fs from "fs";
import path from "path";
import { fileURLToPath } from "url";

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const ROOT = path.resolve(__dirname, "..");
const CRATE = path.join(ROOT, "rust", "dwb-core");
const OUT_DIR = path.join(ROOT, "lib", "dwb-wasm");
const HAS_WASM_OPT = spawnSync("which", ["wasm-opt"], { stdio: "ignore" }).status === 0;

function buildVariant(name, rustflags, wasmOptArgs) {
  const env = { ...process.env };
  if (rustflags) env.RUSTFLAGS = [env.RUSTFLAGS, rustflags].filter(Boolean).join(" ");
  const targetDir = path.join(CRATE, "target", name);
  execFileSync(
    "cargo",
    ["build", "--release", "--target", "wasm32-unknown-unknown", "--target-dir", targetDir],
    { cwd: CRATE, env, stdio: "inherit" }
  );
  const rawWasm = path.join(targetDir, "wasm32-unknown-unknown", "release", "dwb_core.wasm");
  fs.mkdirSync(OUT_DIR, { recursive: true });
  const outWasm = path.join(OUT_DIR, `${name}.wasm`);
  if (HAS_WASM_OPT) {
    execFileSync("wasm-opt", ["-O3", ...wasmOptArgs, rawWasm, "-o", outWasm], { stdio: "inherit" });
  } else {
    fs.copyFileSync(rawWasm, outWasm);
  }
  const kb = (fs.statSync(outWasm).size / 1024).toFixed(1);
  console.log(`  ok: lib/dwb-wasm/${name}.wasm (${kb} KB)${HAS_WASM_OPT ? " [wasm-opt -O3]" : ""}`);
}

const BASE_OPT_FLAGS = ["--enable-bulk-memory", "--enable-nontrapping-float-to-int", "--enable-sign-ext", "--enable-mutable-globals"];

console.log("\nKompilacja Rust -> WebAssembly (rust/dwb-core)...\n");
// Wariant SIMD dawał w pomiarach tylko 4-8% przy podwojeniu rozmiaru — budujemy jeden uniwersalny plik.
buildVariant("dwb-core", "", BASE_OPT_FLAGS);
console.log("\nGotowe.\n");
