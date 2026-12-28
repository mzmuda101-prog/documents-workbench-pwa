// Ostrzejsze typy: zwykłe `npm run check` nie widzi, że coś może być null, a ten krok widzi.
// Plik spoza obu list (czyli każdy nowy) musi przejść pełne sprawdzenie: null/undefined i opisane typy parametrów (JSDoc).
// Listy mają tylko maleć: po poprawieniu pliku usuń go z listy. Dopisanie pliku to osłabienie bramki.
import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { existsSync, readdirSync, readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

process.chdir(fileURLToPath(new URL('../..', import.meta.url)));
const list = (text) => text.trim().split(/\s+/).map((n) => (n === 'sw' ? 'sw.js' : `app/${n}.js`));

// Pilnowane null/undefined, bez wymogu opisania każdego parametru. Są tu kluczowe moduły: zapis, łatanie DOCX, otwieranie.
const BEZ_JSDOC = list(`
  analysis command-palette core doc-notes doc-password doc-versions document documents-palette docx-compare
  docx-compose docx-forms docx-math docx-metadata docx-patch docx-redline docx-revisions docx-run-styles docx-viewer
  drafts export-panel format-marks forms-panel grammar-style launch-files lazy-features list-numbering metadata-panel
  open-docs pdf-docx placeholders self-check snippets spell-worker stats-panel structure-panel template-tokens
  toast-stack track-changes ui-controls undo
`);

// Starszy kod, w którym null/undefined nie jest jeszcze pilnowane (tylko zwykłe `npm run check`).
const BEZ_NULL = list(`
  a11y-check app-frame autocorrect backstage bootstrap bug-report compare-describe compare-panel compose-ui
  cursor-hint doc-ask doc-caret-nav doc-comfort doc-context-menu doc-links doc-rewrite doc-selection docx-inline-edit
  docx-render-fixes field-fill find-replace-workbench grammar-panel image-viewer keyboard language local-ai-worker
  local-ai mail-merge mini-bar mobile-doc-zoom offline-status page-breaks paste-rich pdf-convert pdf-extract pdf-fonts
  pdf-import pdf-layout pdf-ocr pdf-viewer phone-bar photo-import pinch-zoom placeholders-panel print-preview
  quick-wheel-docs quick-wheel rail review-margin review-panel review-walk ribbon-classic ribbon
  semantic-search-worker semantic-search shortcuts snippet-suggest snippets-panel spell-check tab-leaders textboxes
  theme-boot touch view-mode wasm-core whats-new sw
`);

/** Błędy tsc pogrupowane po pliku. @param {string[]} flags */
const errors = (...flags) => {
  const run = spawnSync(process.execPath, ['node_modules/typescript/bin/tsc', '-p', 'jsconfig.json', '--pretty', 'false', ...flags], { encoding: 'utf8', maxBuffer: 1 << 28 }); // wynik ma ponad 1 MB, domyślny bufor ucinał go po cichu
  /** @type {{ file: string, line: string }[]} */
  const found = [];
  for (const line of run.stdout.split('\n')) {
    if (/error TS\d+/.test(line)) found.push({ file: line.split('(')[0], line });
    else if (/^\s+\S/.test(line) && found.length) found[found.length - 1].line += `\n${line}`; // wcięty ciąg dalszy: powód błędu
  }
  assert.ok(!run.error && (run.status === 0 || found.length), `tsc nie ruszył: ${run.error || run.stderr || run.stdout}`);
  return found;
};

const listed = [...BEZ_JSDOC, ...BEZ_NULL];
assert.equal(new Set(listed).size, listed.length, 'plik jest tylko na jednej liście i raz');
assert.deepEqual(listed.filter((f) => !existsSync(f)), [], 'na listach są tylko istniejące pliki');

// Bez sprawdzania zostają dwa pliki: łatki dla pdf.js podmieniają wbudowane typy, a jego worker importuje z `?v=...`, czego tsc nie rozumie.
const POMINIETE = ['app/pdfjs-polyfills.js', 'app/pdfjs-worker.mjs'];
const files = [...readdirSync('app', { recursive: true }).map((f) => `app/${f}`).filter((f) => /\.m?js$/.test(f)), 'sw.js'].filter((f) => !POMINIETE.includes(f));
// Tylko komentarze (także ///, /** */ i kolejne linie bloku), nie napis "@ts-ignore" w kodzie.
const muted = files.filter((f) => /(?:\/\/|\/\*|^)[\s*/]*@ts-(?:ignore|nocheck|expect-error)\b/im.test(readFileSync(f, 'utf8')));
assert.deepEqual(muted, [], 'bez wyciszania sprawdzania przez @ts-ignore, @ts-expect-error i @ts-nocheck');

const nulls = errors('--strictNullChecks');
const bad = [
  ...nulls.filter((e) => BEZ_JSDOC.includes(e.file)),
  ...errors('--strictNullChecks', '--noImplicitAny').filter((e) => !listed.includes(e.file)),
];
if (bad.length) {
  console.error(bad.map((e) => e.line).join('\n'));
  console.error(`\n${bad.length} błędów w plikach z ostrzejszym sprawdzaniem typów. Popraw kod albo opisz typ w JSDoc.`);
  process.exit(1);
}
const clean = BEZ_NULL.filter((f) => !nulls.some((e) => e.file === f));
if (clean.length) console.log(`do przeniesienia z BEZ_NULL, bo są już czyste: ${clean.join(', ')}`);
console.log(`ok  null/undefined pilnowane w ${files.length - BEZ_NULL.length} z ${files.length} plików, starszy kod: ${BEZ_NULL.length}`);
