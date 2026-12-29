// @ts-check
// Uśpiony model wyszukiwania (semantic-search-worker.js) wstaje bez sieci: konfiguracja leży obok wag.
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import vm from "node:vm";

const code = readFileSync(new URL("../../app/semantic-search-worker.js", import.meta.url), "utf8")
  .replace("import(TRANSFORMERS_URL)", "lib()").replaceAll("import.meta.url", '"https://apka.test/app/w.js"');
const kept = new Map();
const cache = { put: async (/** @type {string} */ k, /** @type {Response} */ v) => { kept.set(k, await v.text()); }, match: async (/** @type {string} */ k) => (kept.has(k) ? new Response(kept.get(k)) : undefined), keys: async () => [] };
/** @param {boolean} online */
async function warmup(online) {
  /** @type {any[]} */ const said = [];
  /** @type {any} */ const self = { postMessage: (/** @type {any} */ m) => said.push(m), caches: { open: async () => cache } };
  const lib = async () => ({ env: { backends: { onnx: { wasm: {} } } }, AutoTokenizer: { from_pretrained: async () => ({}) }, EmbeddingGemma2Model: { from_pretrained: async (/** @type {any} */ _id, /** @type {any} */ o) => { assert.equal(o.config.hidden, 7); return {}; } } });
  const fetch = async () => { if (!online) throw new TypeError("Failed to fetch"); return new Response('{"hidden":7}'); };
  vm.runInNewContext(code, { self, lib, fetch, caches: self.caches, navigator: { gpu: {} }, URL, Error, Set, Promise });
  await self.onmessage({ data: { type: "warmup", variant: "q4", dimensions: 256 } });
  return said.at(-1);
}
assert.equal((await warmup(false)).type, "error", "pierwszy raz bez sieci: czytelny błąd");
assert.equal((await warmup(true)).type, "ready");
assert.equal((await warmup(false)).type, "ready", "drugi raz bez sieci: konfiguracja z pamięci przeglądarki");
console.log("model-bez-sieci: OK");
