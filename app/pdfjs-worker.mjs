// Worker pdf.js z łatkami dla starszego Safari (app/pdfjs-polyfills.js) — łatki muszą wejść PRZED workerem.
// Importy statyczne (nie await import): worker pdf.js musi nasłuchiwać od razu, inaczej gubi pierwsze wiadomości.
// Numery ?v= podbija `npm run release` (scripts/bump-version.js) — te same adresy co w pamięci offline (sw.js).
import "./pdfjs-polyfills.js?v=v1.01.88";
export * from "../lib/pdfjs/pdf.worker.min.mjs?v=v1.01.88";
