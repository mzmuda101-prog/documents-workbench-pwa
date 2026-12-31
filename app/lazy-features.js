// @ts-check
// [EN] Lazy-load sidebar feature bundles on first panel open — keeps boot parse lighter.
const LAZY_FEATURE_SCRIPTS = {
  grammar: ["app/spell-check.js", "app/grammar-panel.js", "app/a11y-check.js"],
  metadata: ["app/metadata-panel.js"],
  placeholders: ["app/placeholders-panel.js", "app/mail-merge.js"],
  "snippets-panel": ["app/snippets-panel.js"],
  "find-replace": ["app/find-replace-workbench.js"],
  export: ["app/export-panel.js"],
  stats: ["app/stats-panel.js"],
  review: ["app/review-panel.js", "app/review-walk.js"],
  forms: ["app/forms-panel.js"],
  compare: ["app/compare-describe.js", "app/compare-panel.js"],
};

const PANEL_LAZY_FEATURE = {
  "panel-metadata": "metadata",
  "panel-grammar": "grammar",
  "panel-placeholders": "placeholders",
  "panel-snippets": "snippets-panel",
  "panel-search": "find-replace",
  "panel-export": "export",
  "panel-stats": "stats",
  "panel-review": "review",
  "panel-forms": "forms",
  "panel-compare": "compare",
};

const lazyFeatureLoaded = new Set();
const lazyFeatureLoading = new Map();

function lazyAssetVersion() {
  if (typeof APP_BUILD_VERSION === "string" && APP_BUILD_VERSION) return APP_BUILD_VERSION;
  const src = document.querySelector('script[src*="core.js"]')?.getAttribute("src") || "";
  const m = src.match(/[?&]v=([^&]+)/);
  return m ? m[1] : "1";
}

/**
 * Część aplikacji pobierana przy użyciu: jedna próba naraz, z limitem czasu (OPEN_LIMITS.libs). Po porażce następna próba dostaje
 * znacznik &r=…, bo pod tym samym adresem przeglądarka doczepia pytanie do zawieszonego (w pamięci offline sw.js go pomija).
 * Kto dołączył do cudzej próby, po jej porażce robi jeszcze własną. again() = to, co przyszło, nie działa: następnym razem od nowa.
 * @template T @param {(tag: string) => Promise<T>} load @returns {{ (): Promise<T>, again: () => void }}
 */
function onceLoaded(load) {
  /** @type {Promise<T> | null} */
  let job = null;
  let tag = "";
  let turn = 0;
  const again = () => { turn++; job = null; tag = `&r=${Date.now()}`; };
  const run = () => {
    const mine = ++turn;
    const got = load(tag);
    job = dwbWithin(got, OPEN_LIMITS.libs).catch((e) => {
      if (mine === turn) {
        again();
        const late = turn;
        got.then(() => { if (late === turn) job = got; }, () => {}); // wolna sieć: przyszło po limicie, więc następnym razem jest gotowe
      }
      throw e;
    });
    return job;
  };
  return Object.assign(() => (job ? job.catch(() => job || run()) : run()), { again });
}

/** @type {Map<string, () => Promise<any>>} */
const lazyScripts = new Map();
const lazyInert = document.implementation.createHTMLDocument("");
/** @param {string} relativePath @returns {Promise<any>} */
function loadLazyScript(relativePath) {
  const base = relativePath.split("?")[0];
  let load = lazyScripts.get(base);
  if (!load) {
    if (document.querySelector(`script[src*="${base}"]`)) return Promise.resolve();
    /** @type {HTMLScriptElement | null} */
    let el = null;
    load = onceLoaded((tag) => new Promise((resolve, reject) => {
      if (el) lazyInert.adoptNode(el); // skrypt przeniesiony do innego dokumentu już się nie wykona, więc spóźniony nie wejdzie drugi raz
      el = document.createElement("script");
      el.src = `${base}?v=${encodeURIComponent(lazyAssetVersion())}${tag}`;
      el.onload = () => resolve(undefined);
      el.onerror = () => reject(new Error(`lazy script failed: ${base}`));
      document.head.appendChild(el);
    }));
    lazyScripts.set(base, load);
  }
  return load();
}

function ensureLazyFeature(featureKey) {
  if (!featureKey || lazyFeatureLoaded.has(featureKey)) return Promise.resolve();
  if (lazyFeatureLoading.has(featureKey)) return lazyFeatureLoading.get(featureKey);
  const files = LAZY_FEATURE_SCRIPTS[featureKey];
  if (!files?.length) return Promise.resolve();
  const job = (async () => {
    for (const file of files) await loadLazyScript(file);
    lazyFeatureLoaded.add(featureKey);
  })().finally(() => {
    lazyFeatureLoading.delete(featureKey);
  });
  lazyFeatureLoading.set(featureKey, job);
  return job;
}

function initLazyFeaturePanels() {
  /** @type {NodeListOf<HTMLDetailsElement>} */ (document.querySelectorAll("details.panel")).forEach((panel) => {
    const featureKey = PANEL_LAZY_FEATURE[panel.id];
    if (!featureKey) return;
    panel.addEventListener("toggle", () => {
      if (!panel.open) return;
      ensureLazyFeature(featureKey).then(() => {
        if (panel.id === "panel-metadata" && typeof loadMetadataFromDocument === "function") {
          loadMetadataFromDocument().catch(() => {});
        }
        if (panel.id === "panel-stats" && typeof renderDocumentStats === "function") renderDocumentStats();
        if (panel.id === "panel-review" && typeof runReviewScan === "function") runReviewScan().catch(() => {});
        if (panel.id === "panel-forms" && typeof renderFormsPanel === "function") renderFormsPanel();
      }).catch(() => {});
    });
  });
}
