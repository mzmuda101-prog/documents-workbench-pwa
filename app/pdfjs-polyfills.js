// @ts-nocheck
// Łatki dla pdf.js 6 na starszym Safari (np. iPad 7. gen. z iPadOS 18 — nowszego iPadOS nie dostanie).
// pdf.js używa funkcji, których Safari 18 nie zna (Map.getOrInsertComputed od 26.2, Math.sumPrecise,
// czytanie strumienia przez for await) — bez nich PDF się nie otwiera ani nie konwertuje.
// Każda łatka włącza się TYLKO, gdy przeglądarka danej funkcji nie ma; nowe przeglądarki działają bez zmian.
// Ładowany przed pdf.js na stronie (pdf-viewer.js, pdf-import.js) i w workerze (pdfjs-worker.mjs).
// Bez eksportów i bez kodu modułowego — działa i jako zwykły skrypt, i jako import ES.
(() => {
  const def = (obj, key, value) => {
    if (obj && typeof obj[key] !== "function") Object.defineProperty(obj, key, { value, writable: true, configurable: true });
  };
  for (const C of [typeof Map === "function" && Map, typeof WeakMap === "function" && WeakMap]) {
    if (!C) continue;
    def(C.prototype, "getOrInsert", function getOrInsert(key, value) {
      if (!this.has(key)) this.set(key, value);
      return this.get(key);
    });
    def(C.prototype, "getOrInsertComputed", function getOrInsertComputed(key, fn) {
      if (!this.has(key)) this.set(key, fn(key));
      return this.get(key);
    });
  }
  // shortcut: zwykłe dodawanie, nie „dokładne” sumowanie floatów — pdf.js sumuje nim rozmiary w bajtach (liczby całkowite)
  def(Math, "sumPrecise", function sumPrecise(items) {
    let sum = 0;
    for (const x of items) sum += x;
    return sum;
  });
  def(Promise, "withResolvers", function withResolvers() {
    let resolve;
    let reject;
    const promise = new this((res, rej) => {
      resolve = res;
      reject = rej;
    });
    return { promise, resolve, reject };
  });
  def(Promise, "try", function tryFn(fn, ...args) {
    return new this((res) => res(fn(...args)));
  });
  if (typeof ReadableStream === "function") {
    const values = function values({ preventCancel = false } = {}) {
      const reader = this.getReader();
      return {
        async next() {
          const r = await reader.read();
          if (r.done) reader.releaseLock();
          return r;
        },
        async return(value) {
          if (!preventCancel) await reader.cancel(value);
          reader.releaseLock();
          return { done: true, value };
        },
        [Symbol.asyncIterator]() {
          return this;
        },
      };
    };
    def(ReadableStream.prototype, "values", values);
    def(ReadableStream.prototype, Symbol.asyncIterator, values);
  }
})();
