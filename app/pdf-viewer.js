// @ts-check
// pdf-viewer.js — natywny podgląd PDF bez konwersji (1:1 przez lokalny pdf.js) + lekkie okno
// wyboru przy otwieraniu pliku PDF („Otwórz jako PDF” vs „Konwertuj na Word (.docx)”).
// Obsługuje: zaznaczanie i kopiowanie tekstu (TextLayer), szukanie (Ctrl/⌘+F), powiększanie,
// licznik stron, karty otwartych dokumentów, drukowanie oraz konwersję na .docx w dowolnym momencie.
(function () {
  "use strict";

  const PDF_OPEN_MODE_KEY = "dwb-pdf-open-mode-v1"; // "view" | "convert" | brak = pytaj
  const PDFJS_DIR = "lib/pdfjs/";
  const ZOOM_MIN = 0.25;
  const ZOOM_MAX = 4;
  const MAX_CANVAS_PIXELS = 8e6; // bezpieczny limit pamięci kanwy (iOS/iPad)

  const T = (pl, en) => (typeof currentLang === "string" && currentLang === "en" ? en : pl);
  const baseUrl = (rel) => new URL(rel, document.baseURI).href;
  const assetV = () => (typeof lazyAssetVersion === "function" ? lazyAssetVersion() : "1");

  /** Silnik pdf.js, wspólny dla podglądu i konwersji na Word (pdf-import.js). */
  const loadPdfJs = onceLoaded(async (tag) => {
    const v = `?v=${encodeURIComponent(assetV())}${tag}`;
    await import(baseUrl(`app/pdfjs-polyfills.js${v}`)); // łatki przed pdf.js
    const mod = await import(baseUrl(`${PDFJS_DIR}pdf.min.mjs${v}`));
    // worker z łatkami dla starszego Safari (iPadOS 18) — app/pdfjs-worker.mjs
    mod.GlobalWorkerOptions.workerSrc = baseUrl(`app/pdfjs-worker${tag ? "-retry" : ""}.mjs${v}`);
    return mod;
  });
  const engineBroken = (/** @type {any} */ e) => /Setting up fake worker failed|dynamically imported module|Importing a module script failed/i.test(String(e?.message || e));
  /**
   * Otwarcie pliku w pdf.js. Wątek silnika też potrafi zamilknąć, więc czekanie ma limit; pytanie o hasło czeka na człowieka i się nie liczy.
   * Po awarii wątku silnik wczytuje się od nowa: zepsuty zostaje taki do końca (pdf.js pamięta błąd, a przeglądarka adres).
   * @param {Uint8Array} data
   * @param {{ extra?: () => any, onTask: (task: any) => void, ask: (task: any) => Promise<string | null>, stopped: () => boolean }} on ask: null = bez dalszego otwierania
   * @returns {Promise<{ pdfjs: any, doc: any }>}
   */
  async function openPdf(data, { extra, onTask, ask, stopped }) {
    for (let again = false; ; again = true) {
      const pdfjs = await loadPdfJs();
      const task = pdfjs.getDocument({
        data: data.slice(), // kopia: pdf.js przenosi bufor do workera
        isEvalSupported: false,
        cMapUrl: baseUrl(PDFJS_DIR + "cmaps/"),
        cMapPacked: true,
        wasmUrl: baseUrl(PDFJS_DIR + "wasm/"),
        enableXfa: false,
        stopAtErrors: false,
        verbosity: 0,
        ...extra?.(),
      });
      onTask(task);
      let timer = 0;
      /** @type {(e: any) => void} */ let giveUp;
      const silent = new Promise((_, reject) => { giveUp = reject; });
      const watch = () => { timer = setTimeout(() => giveUp(new DOMException("brak odpowiedzi", "TimeoutError")), OPEN_LIMITS.read); };
      watch();
      task.onPassword = async (/** @type {(pw: string) => void} */ update) => {
        clearTimeout(timer);
        const pw = await ask(task);
        if (pw === null) return;
        watch();
        update(pw);
      };
      try {
        return { pdfjs, doc: await Promise.race([task.promise, silent]) };
      } catch (e) {
        const broken = engineBroken(e);
        if (broken || e?.name === "TimeoutError") loadPdfJs.again();
        if (!broken || again || stopped()) throw e;
        try { task.destroy(); } catch (_) {}
        await new Promise((r) => setTimeout(r, 250));
        if (stopped()) throw e;
      } finally { clearTimeout(timer); }
    }
  }

  // ── zapamiętany wybór otwierania PDF ───────────────────────────────────────
  function getSavedMode() {
    try {
      const v = localStorage.getItem(PDF_OPEN_MODE_KEY);
      return v === "view" || v === "convert" ? v : "ask";
    } catch (_) {
      return "ask";
    }
  }

  function setSavedMode(mode) {
    try {
      if (mode === "view" || mode === "convert") localStorage.setItem(PDF_OPEN_MODE_KEY, mode);
      else localStorage.removeItem(PDF_OPEN_MODE_KEY);
    } catch (_) { /* brak storage */ }
    syncResetMenuItem();
  }

  function syncResetMenuItem() {
    const item = document.getElementById("pdfModeResetMenuItem");
    if (!item) return;
    const saved = getSavedMode();
    item.hidden = saved === "ask";
    const label = item.querySelector(".app-menu-item-text");
    if (label) {
      label.textContent = saved === "view"
        ? T("Otwieranie PDF: zawsze podgląd (zmień)", "Opening PDFs: always view (reset)")
        : T("Otwieranie PDF: zawsze konwersja (zmień)", "Opening PDFs: always convert (reset)");
    }
  }

  // ── okno wyboru: Podgląd PDF vs Konwertuj na Word ─────────────────────────
  let choiceDlg = null;
  function ensureChoiceDialog() {
    const lang = typeof currentLang === "string" ? currentLang : "pl";
    if (choiceDlg && choiceDlg.dataset.lang !== lang && !choiceDlg.open) {
      choiceDlg.remove();
      choiceDlg = null;
    }
    if (choiceDlg) return choiceDlg;
    const d = document.createElement("dialog");
    d.className = "pdfopen-dialog";
    d.id = "pdfOpenChoiceDialog";
    d.dataset.lang = lang;
    d.setAttribute("aria-labelledby", "pdfChoiceTitle");
    d.innerHTML = `
      <div class="pdfopen-inner">
        <div class="pdfopen-head">
          <h2 id="pdfChoiceTitle">${T("Jak otworzyć ten plik PDF?", "How would you like to open this PDF?")}</h2>
          <p class="pdfopen-file" id="pdfChoiceFile"></p>
        </div>
        <div class="pdfopen-choices">
          <button type="button" class="pdfopen-card pdfopen-card-primary" id="pdfChoiceView">
            <span class="pdfopen-card-ico" aria-hidden="true">
              <svg width="22" height="22" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><polyline points="14 2 14 8 20 8"/><path d="M9 15h6"/><path d="M9 11h3"/></svg>
            </span>
            <span class="pdfopen-card-body">
              <span class="pdfopen-card-title">${T("Otwórz jako PDF (podgląd)", "Open as PDF (view)")}</span>
              <span class="pdfopen-card-desc">${T("Oryginalny wygląd 1:1, szybkie otwieranie, zaznaczanie i szukanie tekstu. Konwersja dostępna później jednym kliknięciem.", "Original 1:1 layout, instant open, text selection and search. Convert to Word anytime with one click.")}</span>
            </span>
          </button>
          <button type="button" class="pdfopen-card" id="pdfChoiceConvert">
            <span class="pdfopen-card-ico" aria-hidden="true">
              <svg width="22" height="22" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><path d="M12 20h9"/><path d="M16.5 3.5a2.1 2.1 0 0 1 3 3L7 19l-4 1 1-4Z"/></svg>
            </span>
            <span class="pdfopen-card-body">
              <span class="pdfopen-card-title">${T("Konwertuj na Word (.docx)", "Convert to Word (.docx)")}</span>
              <span class="pdfopen-card-desc">${T("Edycja tekstu, wzorów, list i tabel oraz zapis jako dokument Worda.", "Edit text, formulas, lists and tables and save as a Word document.")}</span>
            </span>
          </button>
        </div>
        <label class="pdfopen-remember">
          <input type="checkbox" id="pdfChoiceRemember" />
          <span>${T("Zapamiętaj wybór", "Remember my choice")} <small>(${T("możesz zmienić w menu ⋯", "changeable in menu ⋯")})</small></span>
        </label>
        <div class="pdfopen-actions">
          <button type="button" class="btn" id="pdfChoiceCancel">${T("Anuluj", "Cancel")}</button>
        </div>
      </div>`;
    document.body.appendChild(d);
    choiceDlg = d;
    return d;
  }

  function askPdfOpenMode(fileName) {
    const saved = getSavedMode();
    if (saved === "view" || saved === "convert") return Promise.resolve(saved);
    const d = ensureChoiceDialog();
    const fileEl = d.querySelector("#pdfChoiceFile");
    if (fileEl) fileEl.textContent = fileName || "dokument.pdf";
    const rememberEl = /** @type {HTMLInputElement | null} */ (d.querySelector("#pdfChoiceRemember"));
    if (rememberEl) rememberEl.checked = false;
    const viewBtn = /** @type {HTMLButtonElement} */ (d.querySelector("#pdfChoiceView"));
    const convBtn = /** @type {HTMLButtonElement} */ (d.querySelector("#pdfChoiceConvert"));
    const cancelBtn = /** @type {HTMLButtonElement} */ (d.querySelector("#pdfChoiceCancel"));

    return new Promise((resolve) => {
      let settled = false;
      const finish = (choice) => {
        if (settled) return;
        settled = true;
        viewBtn.removeEventListener("click", onView);
        convBtn.removeEventListener("click", onConv);
        cancelBtn.removeEventListener("click", onCancel);
        d.removeEventListener("cancel", onDialogCancel);
        if (d.open) {
          try { d.close(); } catch (_) { d.removeAttribute("open"); }
        }
        if ((choice === "view" || choice === "convert") && rememberEl?.checked) {
          setSavedMode(choice);
        }
        resolve(choice);
      };
      const onView = () => finish("view");
      const onConv = () => finish("convert");
      const onCancel = () => finish(null);
      const onDialogCancel = (e) => { e.preventDefault(); finish(null); };
      viewBtn.addEventListener("click", onView);
      convBtn.addEventListener("click", onConv);
      cancelBtn.addEventListener("click", onCancel);
      d.addEventListener("cancel", onDialogCancel);
      try { d.showModal(); } catch (_) { d.setAttribute("open", ""); }
      setTimeout(() => viewBtn.focus(), 20);
    });
  }

  // ── stan natywnego podglądu PDF ───────────────────────────────────────────
  let active = false;
  let loadingTask = null;
  let pdfDoc = null;
  /** @type {any} */
  let engine = null; // silnik, który otworzył ten dokument
  let pages = []; // [{ num, el, canvas, textEl, hlEl, baseW, baseH, renderedScale, renderTask, textItems, pageObj }]
  let observer = null;
  let farObserver = null;
  let zoom = 1;
  let fitMode = true;
  let currentPage = 1;
  let rerenderTimer = 0;
  let resizeTimer = 0;
  let searchQuery = "";
  let searchHits = []; // [{ pageIndex, itemIndex, start, end, rects }]
  let searchActive = -1;
  let searchSeq = 0;
  let printing = false;
  let loadSeq = 0; // numer pokazanego podglądu
  let openSeq = 0; // numer otwierania: poprzedni podgląd działa, dopóki nowy plik nie jest gotowy
  /** @type {any} */
  let openingTask = null;
  let password = ""; // hasło pokazanego PDF-a: tylko w pamięci, dla powrotu na jego kartę

  const barEl = () => document.getElementById("pdfViewBar");
  const pageCountEl = () => document.getElementById("pdfPageCount");
  const zoomLabelEl = () => document.getElementById("pdfZoomLabel");

  function syncBarText() {
    const pc = pageCountEl();
    if (pc && pages.length) {
      pc.textContent = T(`Str. ${currentPage} / ${pages.length}`, `Page ${currentPage} / ${pages.length}`);
    }
    const zl = zoomLabelEl();
    if (zl) zl.textContent = `${Math.round(zoom * 100)}%`;
    const titleEl = document.getElementById("heroTitle");
    if (titleEl && active && currentFileName) {
      titleEl.textContent = currentFileName;
      titleEl.setAttribute("title", currentFileName);
    }
    const meta = document.getElementById("heroMeta");
    if (meta && active && pages.length) {
      const n = pages.length;
      const pWord = typeof currentLang === "string" && currentLang === "en"
        ? (n === 1 ? "page" : "pages")
        : (n === 1 ? "strona" : n % 10 >= 2 && n % 10 <= 4 && (n % 100 < 12 || n % 100 > 14) ? "strony" : "stron");
      meta.textContent = `${n} ${pWord} · PDF`;
    }
    const convBtn = document.getElementById("pdfConvertBtn");
    if (convBtn) {
      const sp = convBtn.querySelector("span");
      if (sp) sp.textContent = T("Konwertuj na Word (.docx)", "Convert to Word (.docx)");
    }
    const fitBtn = document.getElementById("pdfZoomFitBtn");
    if (fitBtn) fitBtn.textContent = T("Dopasuj", "Fit");
  }

  function computeFitZoom() {
    if (!pages.length || !docViewportEl) return 1;
    const vpW = Math.max(240, docViewportEl.clientWidth - (window.innerWidth <= 768 ? 24 : 48));
    const maxW = Math.max(...pages.map((p) => p.baseW));
    if (!maxW) return 1;
    const raw = vpW / maxW;
    // na dużym monitorze nie rozciągaj ponad 115% przy automatycznym dopasowaniu;
    // zaokrąglamy w dół (floor), żeby Dopasuj nigdy nie tworzyło kilku pikseli poziomego paska
    const cap = window.innerWidth <= 768 ? 1.5 : 1.15;
    return Math.max(ZOOM_MIN, Math.min(cap, Math.floor(raw * 100) / 100));
  }

  function applyPageSizes() {
    for (const p of pages) {
      const w = Math.round(p.baseW * zoom * 10) / 10;
      const h = Math.round(p.baseH * zoom * 10) / 10;
      p.el.style.width = `${w}px`;
      p.el.style.height = `${h}px`;
      p.el.style.setProperty("--scale-factor", String(zoom));
      p.el.style.setProperty("--total-scale-factor", String(zoom));
      if (p.canvas && p.canvas.width > 0) {
        p.canvas.style.width = `${w}px`;
        p.canvas.style.height = `${h}px`;
      }
    }
    syncBarText();
  }

  function scheduleVisibleRender(immediate = false) {
    clearTimeout(rerenderTimer);
    const run = () => {
      if (!active || !pdfDoc) return;
      const vpRect = docViewportEl?.getBoundingClientRect();
      if (!vpRect) return;
      for (const p of pages) {
        const r = p.el.getBoundingClientRect();
        const near = r.bottom >= vpRect.top - 500 && r.top <= vpRect.bottom + 500;
        if (near && Math.abs((p.renderedScale || 0) - zoom) > 0.02) {
          renderPageItem(p).catch(() => {});
        }
      }
    };
    if (immediate) run();
    else rerenderTimer = setTimeout(run, 120);
  }

  // Kanwa strony to do 32 MB; dawniej obejrzane strony trzymały je do zamknięcia pliku, a telefon ubijał aplikację.
  // Ramka i warstwa tekstu (zaznaczenie) zostają, a strona rysuje się znowu, zanim wejdzie na ekran.
  function freePage(p) {
    p.gen++;
    try { p.renderTask?.cancel(); } catch (_) { /* anulowane */ }
    p.renderTask = null;
    p.canvas.width = p.canvas.height = 0;
    p.renderedScale = 0;
    try { p.pageObj?.cleanup(); } catch (_) { /* strona jeszcze w użyciu */ }
  }
  function freeHiddenPages() {
    if (printing) return; // okno drukowania na iPhonie też zgłasza zejście w tło
    const vp = docViewportEl?.getBoundingClientRect();
    if (!active || !vp) return;
    for (const p of pages) {
      const r = p.el.getBoundingClientRect();
      if (r.bottom < vp.top || r.top > vp.bottom) freePage(p);
    }
  }

  async function ensurePageObj(p) {
    if (p.pageObj) return p.pageObj;
    if (!pdfDoc) return null;
    p.pageObj = await pdfDoc.getPage(p.num);
    if (p.pageObj && active) {
      const vp1 = p.pageObj.getViewport({ scale: 1 });
      if (Math.abs(vp1.width - p.baseW) > 0.5 || Math.abs(vp1.height - p.baseH) > 0.5) {
        p.baseW = vp1.width;
        p.baseH = vp1.height;
        const w = Math.round(p.baseW * zoom * 10) / 10;
        const h = Math.round(p.baseH * zoom * 10) / 10;
        p.el.style.width = `${w}px`;
        p.el.style.height = `${h}px`;
      }
    }
    return p.pageObj;
  }

  async function renderPageItem(p) {
    if (!active || !pdfDoc) return;
    const mySeq = loadSeq;
    const gen = p.gen;
    const targetZoom = zoom;
    if (p.renderTask) {
      try { p.renderTask.cancel(); } catch (_) { /* anulowane */ }
      p.renderTask = null;
    }
    const pageObj = await ensurePageObj(p);
    if (!pageObj || !active || mySeq !== loadSeq || gen !== p.gen) return;

    const cssW = p.baseW * targetZoom;
    const cssH = p.baseH * targetZoom;
    const dpr = Math.min(window.devicePixelRatio || 1, 2.5);
    let renderScale = targetZoom * dpr;
    const pxArea = (p.baseW * renderScale) * (p.baseH * renderScale);
    if (pxArea > MAX_CANVAS_PIXELS) {
      renderScale = Math.sqrt(MAX_CANVAS_PIXELS / Math.max(1, p.baseW * p.baseH));
    }

    const renderVp = pageObj.getViewport({ scale: renderScale });
    const cssVp = pageObj.getViewport({ scale: targetZoom });
    // Przy ponownym rysowaniu (po zoomie) rysuj do nowej kanwy i podmień dopiero po zakończeniu —
    // zero białego mignięcia strony podczas powiększania gestem.
    const isRerender = !!(p.canvas && p.canvas.width > 0);
    const canvas = isRerender ? document.createElement("canvas") : p.canvas;
    if (isRerender) canvas.className = "pdfv-canvas";
    canvas.width = Math.max(1, Math.ceil(renderVp.width));
    canvas.height = Math.max(1, Math.ceil(renderVp.height));
    canvas.style.width = `${cssW}px`;
    canvas.style.height = `${cssH}px`;

    const ctx = canvas.getContext("2d", { alpha: false });
    if (!ctx) {
      if (isRerender) { canvas.width = 0; canvas.height = 0; }
      return;
    }
    ctx.fillStyle = "#ffffff";
    ctx.fillRect(0, 0, canvas.width, canvas.height);

    const task = pageObj.render({ canvasContext: ctx, viewport: renderVp });
    p.renderTask = task;
    try {
      await task.promise;
    } catch (e) {
      if (isRerender) { canvas.width = 0; canvas.height = 0; }
      if (e?.name === "RenderingCancelledException") return;
      throw e;
    } finally {
      if (p.renderTask === task) p.renderTask = null;
    }
    if (!active || mySeq !== loadSeq || gen !== p.gen) {
      if (isRerender) { canvas.width = 0; canvas.height = 0; }
      return;
    }
    if (isRerender) {
      canvas.style.width = `${Math.round(p.baseW * zoom * 10) / 10}px`;
      canvas.style.height = `${Math.round(p.baseH * zoom * 10) / 10}px`;
      const old = p.canvas;
      old.replaceWith(canvas);
      old.width = 0;
      old.height = 0;
      p.canvas = canvas;
    }
    p.renderedScale = targetZoom;

    // Warstwa tekstu (zaznaczanie i kopiowanie 1:1 nad kanwą)
    const stale = () => !active || mySeq !== loadSeq || gen !== p.gen || targetZoom !== zoom;
    if (p.textScale !== targetZoom) try {
      const pdfjs = engine;
      const tc = p.textContent || (p.textContent = await pageObj.getTextContent());
      if (stale()) return; // nowsze rysowanie ma już swoją warstwę
      p.textLayer?.cancel();
      p.textEl.replaceChildren();
      p.textEl.style.width = `${cssW}px`;
      p.textEl.style.height = `${cssH}px`;
      if (typeof pdfjs.TextLayer === "function") {
        const tl = new pdfjs.TextLayer({
          textContentSource: tc,
          container: p.textEl,
          viewport: cssVp,
        });
        p.textLayer = tl;
        await tl.render();
        if (stale()) return;
      }
      p.textScale = targetZoom;
    } catch (_) { /* bez warstwy tekstu — kanwa i tak widoczna */ }

    if (searchQuery) paintPageHighlights(p);
  }

  function updateCurrentPageOnScroll() {
    if (!active || !pages.length || !docViewportEl) return;
    const vpRect = docViewportEl.getBoundingClientRect();
    const mid = vpRect.top + vpRect.height * 0.35;
    let best = 1;
    let bestDist = Infinity;
    for (const p of pages) {
      const r = p.el.getBoundingClientRect();
      if (r.top <= mid && r.bottom >= mid) { best = p.num; break; }
      const d = Math.min(Math.abs(r.top - mid), Math.abs(r.bottom - mid));
      if (d < bestDist) { bestDist = d; best = p.num; }
    }
    if (best !== currentPage) {
      currentPage = best;
      syncBarText();
    }
  }

  function setZoom(next, { fit = false, keepScroll = false } = {}) {
    if (!active) return zoom;
    fitMode = !!fit;
    const clamped = Math.max(ZOOM_MIN, Math.min(ZOOM_MAX, Math.round(next * 100) / 100));
    if (Math.abs(clamped - zoom) < 0.005) {
      syncBarText();
      return zoom;
    }
    // zachowaj środek przewijania przy powiększaniu przyciskami (gesty kotwiczą punkt pod palcami same)
    const vp = docViewportEl;
    const ratioY = !keepScroll && vp && vp.scrollHeight > vp.clientHeight ? vp.scrollTop / (vp.scrollHeight - vp.clientHeight) : 0;
    const centerXRatio = !keepScroll && vp && vp.scrollWidth > vp.clientWidth
      ? (vp.scrollLeft + vp.clientWidth / 2) / vp.scrollWidth
      : 0.5;
    zoom = clamped;
    applyPageSizes();
    if (!keepScroll && vp) {
      if (vp.scrollHeight > vp.clientHeight) {
        vp.scrollTop = ratioY * (vp.scrollHeight - vp.clientHeight);
      }
      if (fit || vp.scrollWidth <= vp.clientWidth) {
        vp.scrollLeft = 0;
      } else {
        vp.scrollLeft = Math.max(0, centerXRatio * vp.scrollWidth - vp.clientWidth / 2);
      }
    }
    if (searchQuery) {
      for (const p of pages) paintPageHighlights(p);
    }
    scheduleVisibleRender(false);
    document.dispatchEvent(new CustomEvent("dwb:pdf-zoom")); // migawka do wznowienia (session-resume.js)
    return zoom;
  }

  function fitWidth() {
    if (!active) return;
    setZoom(computeFitZoom(), { fit: true });
  }

  function zoomIn() {
    if (!active) return;
    setZoom(Math.min(ZOOM_MAX, zoom + 0.2), { fit: false });
  }

  function zoomOut() {
    if (!active) return;
    setZoom(Math.max(ZOOM_MIN, zoom - 0.2), { fit: false });
  }

  // ── szukanie tekstu w całym PDF (także na niewyrenderowanych jeszcze stronach) ──
  async function extractPageSearchData(p) {
    if (p.searchData) return p.searchData;
    const pageObj = await ensurePageObj(p);
    if (!pageObj) return null;
    const tc = p.textContent || (p.textContent = await pageObj.getTextContent());
    const vp1 = pageObj.getViewport({ scale: 1 });
    const items = [];
    let fullText = "";
    for (const it of tc.items || []) {
      const str = typeof it.str === "string" ? it.str : "";
      if (!str) continue;
      if (fullText && !/\s$/.test(fullText) && !/^\s/.test(str)) fullText += " ";
      const start = fullText.length;
      fullText += str;
      const end = fullText.length;
      // współrzędne pozycji na stronie w skali 1:1
      const tx = it.transform || [1, 0, 0, 1, 0, 0];
      const fontH = Math.hypot(tx[2], tx[3]) || Math.hypot(tx[0], tx[1]) || 12;
      const [vx, vy] = vp1.convertToViewportPoint(tx[4], tx[5]);
      const w = Math.max(4, (it.width || 0) * vp1.scale);
      items.push({ start, end, str, x: vx, y: vy - fontH * 0.85, w, h: fontH * 1.15 });
    }
    p.searchData = { text: fullText, lower: fullText.toLowerCase(), items };
    return p.searchData;
  }

  function paintPageHighlights(p) {
    if (!p.hlEl) return;
    p.hlEl.replaceChildren();
    if (!searchHits.length) return;
    const frag = document.createDocumentFragment();
    for (let i = 0; i < searchHits.length; i++) {
      const h = searchHits[i];
      if (h.pageIndex !== p.num - 1) continue;
      const isAct = i === searchActive;
      for (const r of h.rects) {
        const mark = document.createElement("span");
        mark.className = "pdfv-hl" + (isAct ? " is-active" : "");
        mark.style.left = `${r.x * zoom}px`;
        mark.style.top = `${r.y * zoom}px`;
        mark.style.width = `${Math.max(4, r.w * zoom)}px`;
        mark.style.height = `${Math.max(8, r.h * zoom)}px`;
        frag.appendChild(mark);
      }
    }
    p.hlEl.appendChild(frag);
  }

  function syncSearchUi() {
    const posEl = document.getElementById("searchPos");
    if (!posEl) return;
    const q = searchQuery.trim();
    if (!q) {
      posEl.textContent = "";
      posEl.classList.remove("is-empty");
    } else if (!searchHits.length) {
      posEl.textContent = "0";
      posEl.classList.add("is-empty");
    } else {
      posEl.textContent = `${searchActive + 1} / ${searchHits.length}`;
      posEl.classList.remove("is-empty");
    }
  }

  function scrollToHit(idx) {
    if (idx < 0 || idx >= searchHits.length) return;
    searchActive = idx;
    const h = searchHits[idx];
    const p = pages[h.pageIndex];
    if (!p) return;
    for (const pg of pages) paintPageHighlights(pg);
    syncSearchUi();
    // przewiń stronę + trafienie na środek widoku
    if (docViewportEl && h.rects.length) {
      const pTop = p.el.offsetTop;
      const targetY = pTop + h.rects[0].y * zoom - docViewportEl.clientHeight * 0.35;
      docViewportEl.scrollTo({ top: Math.max(0, targetY), behavior: dwbScrollBehavior() });
    } else {
      p.el.scrollIntoView({ block: "center", behavior: dwbScrollBehavior() });
    }
    scheduleVisibleRender(true);
  }

  async function search(query) {
    if (!active || !pdfDoc) return 0;
    const seq = ++searchSeq;
    searchQuery = String(query || "");
    searchHits = [];
    searchActive = -1;
    const q = searchQuery.trim().toLowerCase();
    if (!q) {
      for (const p of pages) p.hlEl?.replaceChildren();
      syncSearchUi();
      return 0;
    }
    for (let pi = 0; pi < pages.length; pi++) {
      if (seq !== searchSeq || !active) return 0;
      const sd = await extractPageSearchData(pages[pi]);
      if (!sd || !sd.lower) continue;
      let pos = 0;
      while ((pos = sd.lower.indexOf(q, pos)) !== -1) {
        const end = pos + q.length;
        const rects = [];
        for (const it of sd.items) {
          if (it.end <= pos || it.start >= end) continue;
          const len = Math.max(1, it.end - it.start);
          const a = Math.max(0, (pos - it.start) / len);
          const b = Math.min(1, (end - it.start) / len);
          rects.push({ x: it.x + it.w * a, y: it.y, w: Math.max(4, it.w * (b - a)), h: it.h });
        }
        if (rects.length) searchHits.push({ pageIndex: pi, start: pos, end, rects });
        pos = end;
      }
    }
    if (seq !== searchSeq || !active) return 0;
    if (searchHits.length) scrollToHit(0);
    else {
      for (const p of pages) p.hlEl?.replaceChildren();
      syncSearchUi();
    }
    return searchHits.length;
  }

  function stepSearch(delta) {
    if (!active) return;
    const q = searchQueryEl?.value || "";
    if (q !== searchQuery) {
      search(q);
      return;
    }
    if (!searchHits.length) return;
    const next = (searchActive + (delta >= 0 ? 1 : -1) + searchHits.length) % searchHits.length;
    scrollToHit(next);
  }

  // ── drukowanie natywnego PDF (Ctrl/⌘+P) ───────────────────────────────────
  async function print() {
    if (!active || !pdfDoc || printing) return;
    const mySeq = loadSeq;
    const snapshot = pages.slice();
    printing = true;
    setLoading(true, T("Przygotowywanie stron PDF do wydruku…", "Preparing PDF pages for printing…"));
    let host = document.getElementById("pdfPrintHost");
    host?.remove();
    host = document.createElement("div");
    host.id = "pdfPrintHost";
    host.className = "pdfv-print-host";
    try {
      for (const p of snapshot) {
        if (!active || mySeq !== loadSeq) return;
        const pageObj = await ensurePageObj(p);
        if (!pageObj || !active || mySeq !== loadSeq) return;
        const vp1 = pageObj.getViewport({ scale: 1 });
        const s = Math.min(2.2, Math.sqrt(MAX_CANVAS_PIXELS / Math.max(1, vp1.width * vp1.height)));
        const vp = pageObj.getViewport({ scale: s });
        const c = document.createElement("canvas");
        c.width = Math.max(1, Math.ceil(vp.width));
        c.height = Math.max(1, Math.ceil(vp.height));
        const ctx = c.getContext("2d", { alpha: false });
        if (!ctx) continue;
        ctx.fillStyle = "#ffffff";
        ctx.fillRect(0, 0, c.width, c.height);
        await pageObj.render({ canvasContext: ctx, viewport: vp }).promise;
        const img = document.createElement("img");
        img.src = c.toDataURL("image/png");
        img.className = "pdfv-print-page";
        img.alt = "";
        c.width = c.height = 0;
        host.appendChild(img);
      }
      if (!active || mySeq !== loadSeq) return;
      document.body.appendChild(host);
      document.body.classList.add("pdfv-printing");
      setLoading(false);
      let cleaned = false;
      const finishPrint = () => {
        if (cleaned) return;
        cleaned = true;
        window.removeEventListener("afterprint", finishPrint);
        document.body.classList.remove("pdfv-printing");
        host?.remove();
        printing = false;
      };
      window.addEventListener("afterprint", finishPrint);
      setTimeout(finishPrint, 60000);
      await new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r)));
      if (!active || mySeq !== loadSeq) { finishPrint(); return; }
      window.print();
    } catch (e) {
      log(`Drukowanie PDF: ${e?.message || e}`, "error");
      toast(t("exportPrintFail"), "error");
      document.body.classList.remove("pdfv-printing");
      host?.remove();
      printing = false;
      setLoading(false);
    } finally {
      if (!active || mySeq !== loadSeq) {
        document.body.classList.remove("pdfv-printing");
        host?.remove();
        printing = false;
        setLoading(false);
      }
    }
  }

  // ── konwersja aktualnie otwartego PDF na Word (.docx) ─────────────────────
  async function convertCurrentToDocx() {
    if (!active || !originalFileBytes) return false;
    const pdfFile = new File([originalFileBytes], currentFileName || "dokument.pdf", { type: "application/pdf" });
    return window.ingestFile(pdfFile, { pdfMode: "convert" });
  }

  // ── otwieranie i zamykanie podglądu PDF ───────────────────────────────────
  function cleanup() {
    loadSeq++;
    openSeq++;
    password = "";
    try { openingTask?.destroy(); } catch (_) {}
    openingTask = null;
    active = false;
    printing = false;
    clearTimeout(rerenderTimer);
    clearTimeout(resizeTimer);
    if (observer) {
      observer.disconnect();
      farObserver?.disconnect();
      observer = farObserver = null;
    }
    for (const p of pages) {
      try { p.renderTask?.cancel(); } catch (_) {}
      if (p.canvas) { p.canvas.width = 0; p.canvas.height = 0; }
    }
    pages = [];
    searchQuery = "";
    searchHits = [];
    searchActive = -1;
    searchSeq++;
    const task = loadingTask;
    loadingTask = null;
    pdfDoc = null;
    if (task) {
      try { task.destroy(); } catch (_) {}
    }
    document.body.classList.remove("is-pdf-view", "pdfv-printing");
    document.getElementById("pdfPrintHost")?.remove();
    const bar = barEl();
    if (bar) bar.hidden = true;
  }

  async function askPdfPassword(wrong) {
    const msg = wrong
      ? T("Hasło niepoprawne — wpisz jeszcze raz:", "Wrong password — try again:")
      : T("Ten plik PDF jest chroniony hasłem:", "This PDF is password-protected:");
    if (typeof appPrompt === "function") {
      const pw = await appPrompt(msg, "", { title: T("Hasło do PDF", "PDF password"), ok: T("Otwórz", "Open") });
      return pw ?? "";
    }
    return "";
  }

  async function openFile(file, options = {}) {
    if (!file) return false;
    try { openingTask?.destroy(); } catch (_) {}
    const mySeq = ++openSeq;
    /** @type {any} */
    let task = null;
    let shown = false;
    let pw = options.password || "";
    setLoading(true, T("Otwieranie pliku PDF…", "Opening PDF file…"));
    try {
      await loadPdfJs();
      const buf = await readPicked(file);
      if (!buf) return false;
      const bytes = new Uint8Array(buf);
      if (mySeq !== openSeq) return false;

      let wrongPw = false;
      const { pdfjs, doc } = await openPdf(bytes, {
        extra: () => (pw ? { password: pw } : {}),
        onTask: (own) => { task = openingTask = own; },
        stopped: () => mySeq !== openSeq,
        ask: async (own) => {
          setLoading(false);
          pw = await askPdfPassword(wrongPw);
          wrongPw = true;
          if (!pw) {
            try { own.destroy(); } catch (_) {}
            return null;
          }
          setLoading(true, T("Otwieranie pliku PDF…", "Opening PDF file…"));
          return pw;
        },
      });

      // przygotuj ramki wszystkich stron (od razu znane proporcje — przewijanie bez skoków), zanim zniknie poprzedni
      // dokument: uszkodzone strony wychodzą na jaw dopiero tutaj
      const host = document.createElement("div");
      host.className = "pdfv-host";
      const pageItems = [];
      const n = doc.numPages;
      // pobierz wymiary pierwszych stron (lub wszystkich, jeśli ≤30; dla dużych PDF użyj wymiaru str. 1 jako początkowego)
      const getPage = (/** @type {number} */ i) => dwbVersions.within(doc.getPage(i), OPEN_LIMITS.read); // limit na stronę: duży plik, który idzie do przodu, się nie przerywa
      const p1 = await getPage(1);
      const vp1 = p1.getViewport({ scale: 1 });
      for (let i = 1; i <= n; i++) {
        let baseW = vp1.width, baseH = vp1.height, pageObj = i === 1 ? p1 : null;
        if (i > 1 && n <= 30) {
          pageObj = await getPage(i);
          const vpi = pageObj.getViewport({ scale: 1 });
          baseW = vpi.width; baseH = vpi.height;
        }
        const wrap = document.createElement("div");
        wrap.className = "pdfv-page";
        wrap.dataset.page = String(i);
        const canvas = document.createElement("canvas");
        canvas.className = "pdfv-canvas";
        const hlEl = document.createElement("div");
        hlEl.className = "pdfv-hl-layer";
        hlEl.setAttribute("aria-hidden", "true");
        const textEl = document.createElement("div");
        textEl.className = "pdfv-text-layer textLayer";
        wrap.append(canvas, hlEl, textEl);
        host.appendChild(wrap);
        pageItems.push({ num: i, el: wrap, canvas, hlEl, textEl, baseW, baseH, renderedScale: 0, textScale: 0, gen: 0, renderTask: null, pageObj, textContent: null, searchData: null });
      }
      if (mySeq !== openSeq) return false;

      await dwbOpenDocs.handOver(() => {
        if (mySeq !== openSeq) return; // w trakcie składania poprzedniego dokumentu zamknięto go albo ruszył inny plik
        openingTask = null;
        cleanup();
        shown = true;
        loadingTask = task;
        pdfDoc = doc;
        engine = pdfjs;
        password = pw;
        // wyczyść stary widok DOCX i ustaw stan aplikacji na natywny PDF
        if (docCanvasEl) {
          if (typeof revokePreviewBlobUrls === "function") revokePreviewBlobUrls(docCanvasEl);
          docCanvasEl.replaceChildren();
        }
        documentReplaced(bytes);
        pendingDocEdits = [];
        if (typeof dwbClipComments !== "undefined") dwbClipComments.clear();
        if (typeof dwbClipNotes !== "undefined") dwbClipNotes.clear();
        if (typeof dwbWalk !== "undefined") dwbWalk.stop();
        searchMatches = [];
        activeSearchIndex = -1;
        currentFileName = file.name || "dokument.pdf";
        currentFileFresh = false;
        currentFileFromLocked = false;
        currentFileType = "pdf";
        fileHandle = options.handle || null;
        currentFileStamp = !fileHandle ? null : options.stamp === undefined ? diskStamp(file) : options.stamp;
        documentStructure = null;
        active = true;
        currentPage = 1;
        fitMode = options.fitMode !== undefined ? !!options.fitMode : !options.zoom;
        zoom = options.zoom || 1;

        document.body.classList.add("is-pdf-view");
        if (typeof setSidebarOpen === "function") setSidebarOpen(false);
        hideEmptyState();
        setFileUi(currentFileName, originalFileBytes.byteLength);
        setDirtyState(false);
        syncDocumentShellClass();
        const bar = barEl();
        if (bar) bar.hidden = false;

        // wyczyść poprzednie wyszukiwanie
        if (searchQueryEl && searchQueryEl.value) {
          searchQueryEl.value = "";
          searchQueryEl.dispatchEvent(new Event("input", { bubbles: true }));
        }
        syncSearchUi();
      });

      if (!shown) return false;
      pages = pageItems;
      docCanvasEl?.appendChild(host);

      if (typeof syncDocViewportHeight === "function") syncDocViewportHeight(true);
      if (fitMode) zoom = computeFitZoom();
      applyPageSizes();

      // leniwe renderowanie widocznych stron
      if (typeof IntersectionObserver === "function" && docViewportEl) {
        observer = new IntersectionObserver((entries) => {
          for (const ent of entries) {
            if (!ent.isIntersecting) continue;
            const num = Number(/** @type {HTMLElement} */ (ent.target).dataset.page);
            const item = pages[num - 1];
            if (item && Math.abs((item.renderedScale || 0) - zoom) > 0.02) {
              renderPageItem(item).catch(() => {});
            }
          }
        }, { root: docViewportEl, rootMargin: "500px 0px" });
        farObserver = new IntersectionObserver((entries) => {
          for (const ent of entries) {
            const item = pages[Number(/** @type {HTMLElement} */ (ent.target).dataset.page) - 1];
            if (item && !ent.isIntersecting && !printing) freePage(item);
          }
        }, { root: docViewportEl, rootMargin: "3000px 0px" });
        for (const p of pages) { observer.observe(p.el); farObserver.observe(p.el); }
      }

      // pierwszą stronę (lub widok przywrócony z karty) narysuj od razu
      if (options.scrollTop && docViewportEl) docViewportEl.scrollTop = options.scrollTop;
      await dwbVersions.within(renderPageItem(pages[0]), OPEN_LIMITS.read).catch((e) => {
        if (e?.name !== "TimeoutError") throw e;
        toast(T("Strona rysuje się dłużej niż zwykle. Jeśli zostanie pusta, sprawdź internet i otwórz plik jeszcze raz.", "The page is taking longer than usual to draw. If it stays blank, check your connection and open the file again."), "warning");
      });
      scheduleVisibleRender(true);
      updateCurrentPageOnScroll();

      setStatus(T(`Podgląd PDF (${n} ${n === 1 ? "strona" : n % 10 >= 2 && n % 10 <= 4 && (n % 100 < 12 || n % 100 > 14) ? "strony" : "stron"})`, `PDF view (${n} ${n === 1 ? "page" : "pages"})`));
      if (!options.silent) {
        toast(T("Otwarto jako PDF (podgląd). Możesz zaznaczać tekst albo przekonwertować na Word.", "Opened as PDF (view). You can select text or convert to Word anytime."), "success");
      }
      window.dispatchEvent(new CustomEvent("dwb:pdf-opened", { detail: { pages: n, name: currentFileName } }));
      return true;
    } catch (e) {
      if (!shown && mySeq !== openSeq) return false; // przerwane zamknięciem albo następnym plikiem: to nie błąd
      if (shown) cleanup();
      if (e?.name === "TimeoutError") loadPdfJs.again(); // zamilkł wątek: następna próba bierze nowy
      const msg = String(e?.message || e);
      if (e?.name === "PasswordException") toast(T("Nie udało się otworzyć PDF-a chronionego hasłem.", "Could not open the password-protected PDF."), "error");
      else if (e?.name === "InvalidPDFException" || /Invalid PDF/i.test(msg)) toast(T("To nie jest poprawny plik PDF (albo jest uszkodzony).", "This is not a valid PDF file (or it is damaged)."), "error");
      else if (e?.name === "TimeoutError" || engineBroken(e)) toast(T("Nie udało się otworzyć pliku PDF. Sprawdź internet i spróbuj jeszcze raz.", "Could not open the PDF file. Check your connection and try again."), "error", { details: msg });
      else toast(T("Nie udało się otworzyć pliku PDF.", "Could not open the PDF file."), "error", { details: msg });
      if (typeof log === "function") log("Podgląd PDF: " + msg, "error");
      return false;
    } finally {
      if (!shown) try { task?.destroy(); } catch (_) {}
      if (openingTask === task) openingTask = null;
      setLoading(false);
    }
  }

  // ── podpięcie zdarzeń UI ──────────────────────────────────────────────────
  function initUi() {
    document.getElementById("pdfZoomOutBtn")?.addEventListener("click", zoomOut);
    document.getElementById("pdfZoomInBtn")?.addEventListener("click", zoomIn);
    document.getElementById("pdfZoomFitBtn")?.addEventListener("click", fitWidth);
    document.getElementById("pdfConvertBtn")?.addEventListener("click", () => { convertCurrentToDocx(); });
    document.getElementById("pdfModeResetMenuItem")?.addEventListener("click", () => {
      setSavedMode("ask");
      toast(T("Przy następnym otwarciu PDF zapytamy, czy wyświetlić podgląd, czy przekonwertować na Word.", "Next time you open a PDF, we'll ask whether to view or convert to Word."), "info");
      if (typeof appFrame !== "undefined") appFrame.setMenuOpen?.(false);
    });

    docViewportEl?.addEventListener("scroll", () => {
      if (active) updateCurrentPageOnScroll();
    }, { passive: true });

    document.addEventListener("visibilitychange", () => {
      if (document.visibilityState === "hidden") freeHiddenPages();
      else scheduleVisibleRender(true);
    });

    window.addEventListener("resize", () => {
      if (!active || !fitMode) return;
      clearTimeout(resizeTimer);
      resizeTimer = setTimeout(() => {
        if (active && fitMode) fitWidth();
      }, 150);
    });

    // Szukanie z paska (#searchQuery + ↑↓): przechwytuj przed modułem DOCX, gdy aktywny jest PDF
    let searchDebounce = 0;
    searchQueryEl?.addEventListener("input", () => {
      if (!active) return;
      clearTimeout(searchDebounce);
      searchDebounce = setTimeout(() => { if (active) search(searchQueryEl.value); }, 160);
    });
    searchQueryEl?.addEventListener("keydown", (e) => {
      if (!active) return;
      if (e.key === "Enter" || e.key === "F3") {
        e.preventDefault();
        e.stopImmediatePropagation();
        stepSearch(e.shiftKey ? -1 : 1);
      } else if (e.key === "Escape") {
        e.preventDefault();
        e.stopImmediatePropagation();
        searchQueryEl.value = "";
        searchQueryEl.dispatchEvent(new Event("input", { bubbles: true }));
        search("");
        searchQueryEl.blur();
      }
    }, true);
    document.getElementById("frPrevBtn")?.addEventListener("click", (e) => {
      if (!active) return;
      e.preventDefault();
      e.stopImmediatePropagation();
      stepSearch(-1);
    }, true);
    document.getElementById("frNextBtn")?.addEventListener("click", (e) => {
      if (!active) return;
      e.preventDefault();
      e.stopImmediatePropagation();
      stepSearch(1);
    }, true);

    // Skróty klawiszowe w podglądzie PDF: Ctrl/⌘ + / − / 0 (powiększenie)
    document.addEventListener("keydown", (e) => {
      if (!active) return;
      if (!(e.ctrlKey || e.metaKey) || e.altKey) return;
      if (e.key === "+" || e.key === "=") { e.preventDefault(); e.stopImmediatePropagation(); zoomIn(); }
      else if (e.key === "-") { e.preventDefault(); e.stopImmediatePropagation(); zoomOut(); }
      else if (e.key === "0") { e.preventDefault(); e.stopImmediatePropagation(); fitWidth(); }
    }, true);

    syncResetMenuItem();
    document.addEventListener("dwb:lang", () => {
      syncBarText();
      syncResetMenuItem();
    });
  }

  if (document.readyState === "loading") document.addEventListener("DOMContentLoaded", initUi);
  else initUi();

  window.dwbPdfViewer = {
    askPdfOpenMode,
    getSavedMode,
    setSavedMode,
    syncResetMenuItem,
    openFile,
    loadPdfJs,
    openPdf,
    cleanup,
    print,
    convertCurrentToDocx,
    search,
    stepSearch,
    setZoom,
    fitWidth,
    zoomIn,
    zoomOut,
    isActive: () => active,
    getZoom: () => zoom,
    getFitZoom: () => computeFitZoom(),
    getZoomLimits: () => ({ min: ZOOM_MIN, max: ZOOM_MAX }),
    isFitMode: () => fitMode,
    getPassword: () => password,
    getPageCount: () => pages.length,
    getCurrentPage: () => currentPage,
  };
})();
