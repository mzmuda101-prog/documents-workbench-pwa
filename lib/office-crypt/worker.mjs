// @ts-check
// Worker dla app/doc-password.js: jedna operacja naraz, w kolejności zleceń (starszy szkic nie wyprzedza nowszego).
const version = self.location.search; // ?v= jak przy reszcie plików, żeby offline nie mieszać wersji
const ready = Promise.all([
  import(`./office-crypt.mjs${version}`),
  fetch(new URL(`./office-crypt.wasm${version}`, import.meta.url)).then((res) => {
    if (!res.ok) throw new Error(`office-crypt.wasm: ${res.status}`);
    return res.arrayBuffer();
  }),
]).then(([m, wasm]) => m.loadOfficeCrypt(wasm));
ready.catch(() => {}); // błąd wraca w odpowiedzi na każde zlecenie

/** @type {Promise<void>} */
let tail = Promise.resolve();
self.onmessage = (/** @type {MessageEvent<{ id: number, op: "decrypt" | "encrypt", bytes: Uint8Array, password: string }>} */ e) => {
  const { id, op, bytes, password } = e.data;
  tail = tail.then(async () => {
    try {
      const out = await (await ready)[op](bytes, password);
      self.postMessage({ id, out }, { transfer: [out.buffer] });
    } catch (/** @type {any} */ err) {
      self.postMessage({ id, code: err?.code || "failed", message: String(err?.message || err) });
    }
  });
};
