// Wątek pdf.js dla ponownej próby (&r=…, onceLoaded w lazy-features.js). pdfjs-worker.mjs importuje pod stałymi adresami, a do
// zawieszonego pobrania przeglądarka doczepia każde następne. Tutaj importy niosą znacznik próby, więc są dynamiczne,
// a wiadomości, które przyjdą, zanim silnik zacznie słuchać, czekają na niego.
const { search } = new URL(import.meta.url);
/** @type {MessageEvent[]} */
const held = [];
const hold = (/** @type {Event} */ e) => { e.stopImmediatePropagation(); held.push(/** @type {MessageEvent} */ (e)); };
const inWorker = typeof document === "undefined"; // bez wątków pdf.js wczytuje ten plik wprost na stronie
if (inWorker) self.addEventListener("message", hold);
await import(`./pdfjs-polyfills.js${search}`);
export const { WorkerMessageHandler } = await import(`../lib/pdfjs/pdf.worker.min.mjs${search}`);
if (inWorker) self.removeEventListener("message", hold);
for (const { data } of held) self.dispatchEvent(new MessageEvent("message", { data }));
