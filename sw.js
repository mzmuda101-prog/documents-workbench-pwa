const CACHE_VERSION = "v1.02.38";
const APP_CACHE = `docs-wb-shell-${CACHE_VERSION}`;
const HEAVY_CACHE = `docs-wb-heavy-${CACHE_VERSION}`;
const RUNTIME_CACHE = `docs-wb-runtime-${CACHE_VERSION}`;
// Zamienniki krojów Office (assets/fonts/doc, scripts/gen-doc-fonts.py). Pliki są niezmienne
// (nowa zawartość = nowa nazwa), więc cache NIE zależy od wersji apki — nie ściągamy ich
// ponownie po każdej aktualizacji.
const DOC_FONT_CACHE = "docs-wb-docfonts-1";
// Model cache is intentionally independent of CACHE_VERSION. It is changed only when we
// deliberately ship a new EmbeddingGemma variant; do not evict it during a normal PWA update.
const SEMANTIC_MODEL_CACHE = "transformers-cache";
const SEMANTIC_LARGE_MODEL_CACHE = "dwb-embeddinggemma-2-q8-v1";
// Pobrany asystent AI (~1,5 GB) = CACHE_KEY w app/local-ai.js; usuwa go tylko użytkownik („Usuń pobrany model”).
const LOCAL_AI_MODEL_CACHE = "local-ai-models-v1";
// Część „core” (łacina z polskimi znakami) zapisujemy z góry — dokument z Calibri otwarty
// offline na telefonie i tak łamie się jak w Wordzie. Część „ext” (greka, cyrylica…) — przy użyciu.
const DOC_FONT_CORE = ["carlito", "caladea", "arimo", "tinos", "cousine", "gelasio"]
  .flatMap((f) => ["r", "b", "i", "bi"].map((s) => `./assets/fonts/doc/${f}-${s}-core-1.woff2`));
// Spięte z CACHE_VERSION (nie osobna stała) — inaczej `npm run release` podbija tylko
// CACHE_VERSION i ?v= w index.html, a precache celuje w adresy, o które strona już nie prosi.
const ASSET_V = CACHE_VERSION;
// Po tylu ms bez odpowiedzi sieci start idzie z cache (patrz handler nawigacji).
const NAVIGATION_TIMEOUT_MS = 3000;

const SHELL_ASSETS = [
  "./",
  "./index.html",
  "./manifest.json",
  `./styles/toast-stack.css?v=${ASSET_V}`,
  `./styles/app.css?v=${ASSET_V}`,
  `./styles/quick-wheel.css?v=${ASSET_V}`,
  `./styles/command-palette.css?v=${ASSET_V}`,
  "./assets/fonts/space-grotesk-latin.woff2",
  "./assets/fonts/space-grotesk-latin-ext.woff2",
  `./app/theme-boot.js?v=${ASSET_V}`,
  `./app/toast-stack.js?v=${ASSET_V}`,
  `./app/core.js?v=${ASSET_V}`,
  `./app/wasm-core.js?v=${ASSET_V}`,
  `./app/wasm-worker.js?v=${ASSET_V}`,
  `./app/language.js?v=${ASSET_V}`,
  `./app/docx-metadata.js?v=${ASSET_V}`,
  `./app/docx-compare.js?v=${ASSET_V}`,
  `./app/docx-redline.js?v=${ASSET_V}`,
  `./app/track-changes.js?v=${ASSET_V}`,
  `./app/docx-revisions.js?v=${ASSET_V}`,
  `./app/review-margin.js?v=${ASSET_V}`,
  `./app/docx-forms.js?v=${ASSET_V}`,
  `./app/doc-links.js?v=${ASSET_V}`,
  `./app/docx-patch.js?v=${ASSET_V}`,
  `./app/docx-compose.js?v=${ASSET_V}`,
  `./app/docx-math.js?v=${ASSET_V}`,
  `./app/template-tokens.js?v=${ASSET_V}`,
  `./app/docx-run-styles.js?v=${ASSET_V}`,
  `./app/docx-inline-edit.js?v=${ASSET_V}`,
  `./app/doc-notes.js?v=${ASSET_V}`,
  `./app/paste-rich.js?v=${ASSET_V}`,
  `./app/doc-password.js?v=${ASSET_V}`,
  `./app/document.js?v=${ASSET_V}`,
  `./app/docx-render-fixes.js?v=${ASSET_V}`,
  `./app/list-numbering.js?v=${ASSET_V}`,
  `./app/docx-viewer.js?v=${ASSET_V}`,
  `./app/analysis.js?v=${ASSET_V}`,
  `./app/structure-panel.js?v=${ASSET_V}`,
  `./app/semantic-search.js?v=${ASSET_V}`,
  `./app/grammar-style.js?v=${ASSET_V}`,
  `./app/placeholders.js?v=${ASSET_V}`,
  `./app/snippets.js?v=${ASSET_V}`,
  `./app/snippet-suggest.js?v=${ASSET_V}`,
  `./app/doc-caret-nav.js?v=${ASSET_V}`,
  `./app/doc-selection.js?v=${ASSET_V}`,
  `./app/print-preview.js?v=${ASSET_V}`,
  `./app/bug-report.js?v=${ASSET_V}`,
  `./app/edit-tools.js?v=${ASSET_V}`,
  `./app/mobile-doc-zoom.js?v=${ASSET_V}`,
  `./app/ui-controls.js?v=${ASSET_V}`,
  `./app/offline-status.js?v=${ASSET_V}`,
  `./app/lazy-features.js?v=${ASSET_V}`,
  `./app/app-frame.js?v=${ASSET_V}`,
  `./app/field-fill.js?v=${ASSET_V}`,
  `./app/touch.js?v=${ASSET_V}`,
  `./app/pinch-zoom.js?v=${ASSET_V}`,
  `./app/page-borders.js?v=${ASSET_V}`,
  `./app/page-breaks.js?v=${ASSET_V}`,
  `./app/format-marks.js?v=${ASSET_V}`,
  `./app/undo.js?v=${ASSET_V}`,
  `./app/compose-ui.js?v=${ASSET_V}`,
  `./app/autocorrect.js?v=${ASSET_V}`,
  `./app/self-check.js?v=${ASSET_V}`,
  `./app/image-viewer.js?v=${ASSET_V}`,
  `./app/snap-guides.js?v=${ASSET_V}`,
  `./app/textboxes.js?v=${ASSET_V}`,
  `./app/tab-leaders.js?v=${ASSET_V}`,
  `./app/drafts.js?v=${ASSET_V}`,
  `./app/session-resume.js?v=${ASSET_V}`,
  `./app/open-docs.js?v=${ASSET_V}`,
  `./app/view-mode.js?v=${ASSET_V}`,
  `./app/keyboard.js?v=${ASSET_V}`,
  `./app/shortcuts.js?v=${ASSET_V}`,
  `./app/whats-new.js?v=${ASSET_V}`,
  `./app/ribbon-classic.js?v=${ASSET_V}`,
  `./app/ribbon.js?v=${ASSET_V}`,
  `./app/backstage.js?v=${ASSET_V}`,
  `./app/rail.js?v=${ASSET_V}`,
  `./app/mini-bar.js?v=${ASSET_V}`,
  `./app/phone-bar.js?v=${ASSET_V}`,
  `./app/doc-context-menu.js?v=${ASSET_V}`,
  `./app/doc-comfort.js?v=${ASSET_V}`,
  `./app/doc-versions.js?v=${ASSET_V}`,
  `./app/cursor-hint.js?v=${ASSET_V}`,
  `./app/launch-files.js?v=${ASSET_V}`,
  `./app/pdf-viewer.js?v=${ASSET_V}`,
  `./app/local-ai.js?v=${ASSET_V}`,
  `./app/local-ai-worker.js?v=${ASSET_V}`,
  `./app/doc-ask.js?v=${ASSET_V}`,
  `./app/doc-rewrite.js?v=${ASSET_V}`,
  `./app/quick-wheel.js?v=${ASSET_V}`,
  `./app/quick-wheel-docs.js?v=${ASSET_V}`,
  `./app/command-palette.js?v=${ASSET_V}`,
  `./app/documents-palette.js?v=${ASSET_V}`,
  `./app/bootstrap.js?v=${ASSET_V}`,
  "./assets/images/favicon.png?v=20261114-logo",
  "./assets/images/apple-touch-icon.png?v=20261114-logo",
  "./assets/images/icon-192.png?v=20261114-logo",
  "./assets/images/icon-512.png?v=20261114-logo",
  "./assets/images/icon-maskable-192.png?v=20261114-logo",
  "./assets/images/icon-maskable-512.png?v=20261114-logo",
  "./docs/samples/sample.docx",
  "./docs/samples/przewodnik.docx", // „Przykład” — przewodnik po aplikacji, działa też offline
  // [EN] Lazy panel UI — cached for offline after first open
  `./app/export-panel.js?v=${ASSET_V}`,
  `./app/stats-panel.js?v=${ASSET_V}`,
  `./app/review-panel.js?v=${ASSET_V}`,
  `./app/review-walk.js?v=${ASSET_V}`,
  `./app/forms-panel.js?v=${ASSET_V}`,
  `./app/spell-check.js?v=${ASSET_V}`,
  `./app/spell-worker.js?v=${ASSET_V}`,
  `./app/grammar-panel.js?v=${ASSET_V}`,
  `./app/a11y-check.js?v=${ASSET_V}`,
  `./app/placeholders-panel.js?v=${ASSET_V}`,
  `./app/mail-merge.js?v=${ASSET_V}`,
  `./app/snippets-panel.js?v=${ASSET_V}`,
  `./app/find-replace-workbench.js?v=${ASSET_V}`,
  `./app/metadata-panel.js?v=${ASSET_V}`,
  `./app/compare-describe.js?v=${ASSET_V}`,
  `./app/compare-panel.js?v=${ASSET_V}`,
  `./app/pdf-import.js?v=${ASSET_V}`,
  `./app/pdf-extract.js?v=${ASSET_V}`,
  `./app/pdf-layout.js?v=${ASSET_V}`,
  `./app/pdf-docx.js?v=${ASSET_V}`,
  `./app/pdf-fonts.js?v=${ASSET_V}`,
  `./app/pdf-ocr.js?v=${ASSET_V}`,
  `./app/photo-import.js?v=${ASSET_V}`,
  `./app/pdf-convert.js?v=${ASSET_V}`,
  // lekkie łatki starszego Safari + wrapper workera pdf.js (~1,5 KB): w powłoce od pierwszej sekundy
  `./app/pdfjs-polyfills.js?v=${ASSET_V}`,
  `./app/pdfjs-worker.mjs?v=${ASSET_V}`,
  `./app/pdfjs-worker-retry.mjs?v=${ASSET_V}`,
  // pliki z hasłem (~90 KB po kompresji): w powłoce, bo pierwszy taki plik może się trafić bez internetu
  `./lib/office-crypt/worker.mjs?v=${ASSET_V}`,
  `./lib/office-crypt/office-crypt.mjs?v=${ASSET_V}`,
  `./lib/office-crypt/office-crypt.wasm?v=${ASSET_V}`,
  // Bez nich nie otworzy się żaden dokument, więc wersja bez nich nie jest gotowa. Dawniej dochodziły dopiero po
  // „Aktualizuj”, gdy stare były już skasowane: przy milczącej sieci „Wczytywanie dokumentu…” kręciło się bez końca.
  `./lib/jszip.min.js?v=${ASSET_V}`,
  `./lib/docx-preview.bundle.js?v=${ASSET_V}`,
  `./lib/dwb-wasm/dwb-core.wasm?v=${ASSET_V}`,
  `./lib/pdfjs/pdf.min.mjs?v=${ASSET_V}`, // wasm i cmapy pdf.js: przy użyciu
  `./lib/pdfjs/pdf.worker.min.mjs?v=${ASSET_V}`,
];

// Film intro — osobny kubełek, dogrywany PO aktywacji (niżej).
const HEAVY_ASSETS = ["./assets/media/mateusz-intro-2s.mp4"];

function isStaticAsset(url) {
  return /\.(?:css|js|mjs|wasm|bcmap|png|svg|jpg|jpeg|gif|webp|ico|woff2?|mp4|docx|pdf|aff|dic)$/i.test(url.pathname);
}

function isHeavyAsset(url) {
  return /\/lib\/(?:jszip\.min|docx-preview\.bundle)\.js$/i.test(url.pathname)
    || /\/lib\/pdfjs\//i.test(url.pathname)
    || /\/lib\/dwb-wasm\//i.test(url.pathname)
    || /\/assets\/media\/mateusz-intro(?:-2s)?\.mp4$/i.test(url.pathname);
}

// Lokalnie (npm run dev) pliki zmieniają się bez podbicia ?v=, więc tam zostaje
// stale-while-revalidate — inaczej po edycji widać by było stary kod aż do release.
const DEV_HOST = /^(?:localhost|127\.0\.0\.1|\[::1\])$/.test(self.location.hostname);
function isImmutableAsset(url) {
  if (DEV_HOST) return false;
  return url.searchParams.has("v");
}

function isDocFont(url) {
  return /\/assets\/fonts\/doc\/[^/]+\.woff2$/i.test(url.pathname);
}

function cacheNameForUrl(url) {
  if (isHeavyAsset(url)) return HEAVY_CACHE;
  return RUNTIME_CACHE;
}

// Instalacja pobiera wszystko, bez czego nie da się otworzyć dokumentu. Dzieje się to w tle, pod starą wersją,
// a nowa włącza się dopiero po „Aktualizuj”. Film intro (~1,6 MB) i kroje dogrywamy po aktywacji, z opóźnieniem;
// gdyby SW został w międzyczasie uśpiony — i tak trafią do cache przy pierwszym użyciu (handler fetch niżej).
self.addEventListener("install", (event) => {
  /** @type {ExtendableEvent} */ (event).waitUntil(
    // Bez .catch: addAll jest „wszystko albo nic” — połknięty błąd (chwila bez sieci)
    // instalował wersję z PUSTĄ powłoką, a activate kasował poprzedni cache, więc
    // offline aplikacja już nie wstawała. Nieudana instalacja zostawia starą wersję
    // i przeglądarka spróbuje ponownie przy następnym wejściu.
    // Pliki bez ?v= (index.html, manifest) prosto z serwera, nie z pamięci przeglądarki — inaczej nowa
    // wersja mogłaby zapisać sobie starą stronę startową.
    caches.open(APP_CACHE).then((cache) => cache.addAll(SHELL_ASSETS.map((u) => (u.includes("?v=") ? u : new Request(u, { cache: "reload" })))))
  );
});

function precacheHeavyAssetsLater(delayMs = 8000) {
  return new Promise((/** @type {(value?: undefined) => void} */ resolve) => {
    setTimeout(async () => {
      try {
        const cache = await caches.open(HEAVY_CACHE);
        for (const asset of HEAVY_ASSETS) {
          // Pojedynczo i sekwencyjnie — równoległe addAll potrafi zapchać łącze telefonu.
          if (await cache.match(asset)) continue;
          try { await cache.add(asset); } catch (_) { /* dogramy przy pierwszym użyciu */ }
        }
        const fonts = await caches.open(DOC_FONT_CACHE);
        for (const asset of DOC_FONT_CORE) {
          if (await fonts.match(asset)) continue;
          try { await fonts.add(asset); } catch (_) { /* dogramy przy pierwszym użyciu */ }
        }
      } catch (_) {
        // brak miejsca / tryb prywatny — zostaje ścieżka „cache przy pierwszym użyciu"
      }
      resolve();
    }, delayMs);
  });
}

self.addEventListener("activate", (event) => {
  /** @type {ExtendableEvent} */ (event).waitUntil(
    caches.keys().then((keys) =>
      Promise.all(
        keys
          .filter((key) => key !== APP_CACHE && key !== HEAVY_CACHE && key !== RUNTIME_CACHE && key !== SHARE_CACHE && key !== DOC_FONT_CACHE && key !== SEMANTIC_MODEL_CACHE && key !== SEMANTIC_LARGE_MODEL_CACHE && key !== LOCAL_AI_MODEL_CACHE)
          .map((key) => caches.delete(key))
      )
    )
  );
  self.clients.claim();
  // Ciężkie zasoby dogrywamy po chwili, już poza ścieżką krytyczną startu — ale NIE przez
  // event.waitUntil: dopóki aktywacja trwa, przeglądarka wstrzymuje WSZYSTKIE zapytania
  // strony. Dawniej po „Aktualizuj” biały ekran wisiał 8 s zwłoki + pobieranie bibliotek
  // i filmu (na telefonie przy słabym zasięgu dłużej). Gdy worker zostanie uśpiony, zanim
  // skończy — pliki trafią do cache przy pierwszym użyciu.
  precacheHeavyAssetsLater();
});

self.addEventListener("message", (event) => {
  if (event.data && event.data.type === "SKIP_WAITING") self.skipWaiting();
});

// Android „Udostępnij → Documents Workbench” (manifest share_target): system wysyła plik
// POST-em. Odkładamy go do osobnego cache i przekierowujemy na stronę, która go odbierze
// (app/launch-files.js). Tylko ten jeden adres — reszta zapytań bez zmian.
const SHARE_CACHE = "docs-wb-share";
async function receiveSharedFile(request) {
  try {
    const form = await request.formData();
    // kilka plików naraz (zaznaczone w menedżerze plików → Udostępnij) = kilka kart
    const files = form.getAll("file").filter((f) => f && typeof f === "object" && f.size >= 0).slice(0, 12);
    // czyścimy poprzednie nieodebrane pliki, żeby stare udostępnienie nie wracało przy nowym
    await caches.delete(SHARE_CACHE);
    const cache = await caches.open(SHARE_CACHE);
    for (let i = 0; i < files.length; i++) {
      const file = files[i];
      await cache.put(i ? `./__shared-file-${i}` : "./__shared-file", new Response(file, {
        headers: { "Content-Type": file.type || "application/octet-stream", "X-File-Name": encodeURIComponent(file.name || "dokument.docx") },
      }));
    }
  } catch (_) { /* uszkodzone dane — strona po prostu nic nie otworzy */ }
  return Response.redirect("./?open=shared", 303);
}

self.addEventListener("fetch", (event) => {
  const { request } = /** @type {FetchEvent} */ (event);
  if (request.method === "POST" && new URL(request.url).pathname.endsWith("/share-target")) {
    /** @type {FetchEvent} */ (event).respondWith(receiveSharedFile(request));
    return;
  }
  if (request.method !== "GET") return;
  const reqUrl = new URL(request.url);
  const sameOrigin = reqUrl.origin === self.location.origin;

  // silnik AI (~27 MB wasm, lib/transformers): Transformers.js trzyma go we własnym cache (useWasmCache),
  // kopia w cache wersji aplikacji byłaby pobierana od nowa po każdym wydaniu
  if (sameOrigin && /\/lib\/transformers\/[^/]+\.wasm$/i.test(reqUrl.pathname)) return;
  // Start aplikacji (./, index.html, ?open=…): strona z tej wersji, którą ma ten worker — nigdy
  // nowsza z sieci. Dawniej sieć szła pierwsza i nowa strona startowała pod starym workerem: nowa
  // wersja wchodziła „po części” sama, a „Aktualizuj” i tak się pokazywało. Teraz nowa wersja
  // ściąga się w tle (sw.js) i włącza dopiero po „Aktualizuj” (ui-controls.js). Lokalnie (npm run dev)
  // jak dawniej — inaczej po edycji widać by było starą stronę.
  const scopePath = new URL(self.registration.scope).pathname;
  if (request.mode === "navigate" && sameOrigin && !DEV_HOST && (reqUrl.pathname === scopePath || reqUrl.pathname === `${scopePath}index.html`)) {
    /** @type {FetchEvent} */ (event).respondWith(caches.open(APP_CACHE)
      .then((cache) => cache.match("./index.html"))
      .then((cached) => cached || fetch(request))
      .catch(() => fetch(request)));
    return;
  }
  if (request.mode === "navigate") {
    // Inne strony (np. docs/): sieć najpierw (świeży index.html), ale z LIMITEM czasu. Bez niego przy słabym
    // zasięgu („jest kreska, a nic nie przechodzi") start z ikony wisiał na białym
    // ekranie nawet kilkadziesiąt sekund, choć cała apka leży w cache. Po limicie
    // podajemy stronę z cache; żądanie leci dalej w tle i odświeża cache na następny raz.
    const network = fetch(request).then((response) => {
      if (response && response.ok) {
        const copy = response.clone();
        caches.open(RUNTIME_CACHE).then((cache) => cache.put(request, copy)).catch(() => {});
      }
      return response;
    });
    const fromCache = async () => (await caches.match(request)) || caches.match("./index.html");
    /** @type {FetchEvent} */ (event).respondWith(new Promise((resolve) => {
      let settled = false;
      const finish = (res) => { if (!settled && res) { settled = true; resolve(res); } };
      const timer = setTimeout(async () => {
        const cached = await fromCache();
        if (cached) finish(cached);
      }, NAVIGATION_TIMEOUT_MS);
      network
        .then((res) => { clearTimeout(timer); finish(res); })
        .catch(async () => {
          clearTimeout(timer);
          const cached = await fromCache();
          finish(cached || Response.error());
        });
    }));
    /** @type {ExtendableEvent} */ (event).waitUntil(network.catch(() => {}));
    return;
  }

  if (sameOrigin && isDocFont(reqUrl)) {
    // niezmienne pliki — z cache, sieć tylko gdy pliku jeszcze nie ma
    /** @type {FetchEvent} */ (event).respondWith(
      caches.open(DOC_FONT_CACHE).then((cache) => cache.match(request, { ignoreSearch: true }).then((cached) => cached || fetch(request).then((response) => {
        if (response && response.ok) cache.put(request, response.clone()).catch(() => {});
        return response;
      })))
    );
    return;
  }

  // &r=… znaczy tylko „zapytaj sieć jeszcze raz” (app/lazy-features.js): w pamięci plik leży pod zwykłym adresem
  let key = /** @type {Request | string} */ (request);
  if (reqUrl.searchParams.has("r")) {
    const plain = new URL(reqUrl);
    plain.searchParams.delete("r");
    key = plain.href;
  }

  if (sameOrigin && isStaticAsset(reqUrl) && isImmutableAsset(reqUrl)) {
    // Plik z wersją w adresie (?v=…) nigdy się nie zmienia — nowa wersja apki to nowy
    // adres. Dawniej każdy start dopytywał sieć o ~25 takich plików; teraz z cache,
    // a sieć tylko gdy pliku w cache brak.
    /** @type {FetchEvent} */ (event).respondWith(
      caches.match(key).then((cached) => cached || fetch(request).then((response) => {
        if (response && response.ok) {
          const copy = response.clone();
          caches.open(cacheNameForUrl(reqUrl)).then((cache) => cache.put(key, copy)).catch(() => {});
        }
        return response;
      }).catch(() => caches.match(key, { ignoreSearch: true }).then((fb) => fb || Response.error())))
    );
    return;
  }

  if (sameOrigin && isStaticAsset(reqUrl)) {
    /** @type {FetchEvent} */ (event).respondWith(
      caches.match(key).then((cached) => {
        const network = fetch(request)
          .then((response) => {
            if (response && response.ok) {
              const copy = response.clone();
              caches.open(cacheNameForUrl(reqUrl)).then((c) => c.put(key, copy)).catch(() => {});
            }
            return response;
          })
          .catch(() => cached);
        return cached || network;
      })
    );
  }
});
