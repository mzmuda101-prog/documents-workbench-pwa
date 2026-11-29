// @ts-check
// Wspólny silnik przyciągania i prowadnic dla pól tekstowych oraz obrazów pływających.
// Ładowany w index.html przed app/textboxes.js; udostępnia window.dwbSnap.

/**
 * @typedef {{ W: number, H: number, pl: number, pr: number, pt: number, pb: number }} SectionMetrics
 * @typedef {{ top: number, H: number, height: number, pt: number, pb: number }} SheetInfo
 * @typedef {{ L: number, T: number, R: number, B: number }} RectBox
 * @typedef {{ T: number, B: number, base: number, L: number, R: number }} TextLine
 * @typedef {{ v: number, src?: RectBox, kind?: string }} SnapTarget
 * @typedef {{ f: number, id: string }} SnapFeature
 * @typedef {{ d: number, at: number, id: string, v: number, kind?: string, src?: RectBox, score?: number, held?: boolean }} AxisHit
 * @typedef {{ axis: "x" | "y", d: number, gap: number, target: number, segs: Array<{ from: number, to: number, cross: number }>, label: string, kind: "spacing", held?: boolean }} SpacingHit
 * @typedef {{ v: number, kind: string }} GuideLine
 * @typedef {{ x: number, y: number, text: string }} SnapBadge
 * @typedef {{ m: SectionMetrics, sheet: SheetInfo | null, xs: SnapTarget[], ys: SnapTarget[], bases: SnapTarget[], lines: TextLine[], sizes: SnapTarget[], boxes: RectBox[] }} SnapTargets
 */

window.dwbSnap = (() => {
  /** @type {Map<string, number>} */
  const descents = new Map();

  /** @param {string} key @param {string} fallback */
  function tr(key, fallback) {
    return typeof window.t === "function" ? window.t(key) : fallback;
  }

  /** @param {HTMLElement} section @returns {SectionMetrics} */
  function sectionMetrics(section) {
    const cs = getComputedStyle(section);
    return {
      W: section.offsetWidth,
      H: section.offsetHeight,
      pl: parseFloat(cs.paddingLeft) || 0,
      pr: parseFloat(cs.paddingRight) || 0,
      pt: parseFloat(cs.paddingTop) || 0,
      pb: parseFloat(cs.paddingBottom) || 0,
    };
  }

  /** @param {HTMLElement} el @returns {number} */
  function scaleOf(el) {
    return el && el.offsetWidth ? el.getBoundingClientRect().width / el.offsetWidth || 1 : 1;
  }

  // Kartka, na której leży y (px sekcji bez skali): page-breaks.js stawia w sekcji prowadnice
  // marginesów, po jednej na stronę. Bez nich (jedna strona, granice wyłączone, Widok mobilny)
  // cała sekcja to jedna kartka -> null.
  /** @param {Element | null} section @param {number} y @returns {SheetInfo | null} */
  function sheetAt(section, y) {
    if (!section) return null;
    /** @type {SheetInfo | null} */
    let sheet = null;
    section.querySelectorAll(":scope > .dwb-page-margin-guide").forEach((node) => {
      const g = /** @type {HTMLElement} */ (node);
      const top = parseFloat(g.style.top) || 0;
      if (top <= y + 1) {
        const H = parseFloat(g.style.height) || 0;
        const pt = parseFloat(g.style.getPropertyValue("--dwb-guide-top")) || 0;
        const pb = parseFloat(g.style.getPropertyValue("--dwb-guide-bottom")) || 0;
        sheet = { top, H, height: H, pt, pb };
      }
    });
    return sheet;
  }

  /** @param {number} clientY @param {HTMLElement | null} fallback @param {ParentNode | null} [rootEl] @returns {HTMLElement | null} */
  function sectionAt(clientY, fallback, rootEl) {
    const root = rootEl || (typeof window.docCanvasEl !== "undefined" ? window.docCanvasEl : document);
    const secs = /** @type {HTMLElement[]} */ ([...(root?.querySelectorAll(".docx-preview-host section.docx") || [])]);
    let best = fallback;
    let dist = Infinity;
    secs.forEach((sc) => {
      const r = sc.getBoundingClientRect();
      const d = clientY < r.top ? r.top - clientY : clientY > r.bottom ? clientY - r.bottom : 0;
      if (d < dist) {
        dist = d;
        best = sc;
      }
    });
    return best;
  }

  // Akapit kotwicy na danej kartce: akapit poza tabelą najbliżej nad obiektem (Word kotwiczy do
  // akapitu w pobliżu); w tabeli Word liczyłby położenie od komórki.
  /** @param {HTMLElement} section @param {number} y @returns {HTMLElement | null} */
  function anchorParagraphIn(section, y) {
    const ps = /** @type {HTMLElement[]} */ ([...section.querySelectorAll(":scope > article p")]).filter((p) => !p.dataset.dwbCont);
    const s = scaleOf(section);
    const sr = section.getBoundingClientRect();
    /** @param {HTMLElement} p */
    const top = (p) => (p.getBoundingClientRect().top - sr.top) / s;
    const body = ps.filter((p) => !p.closest("td, th"));
    const pool = body.length ? body : ps;
    const sheet = sheetAt(section, y);
    if (sheet) {
      const sheetBottom = sheet.top + (sheet.H || Infinity);
      const onSheet = pool.filter((p) => {
        const pt = top(p);
        return pt >= sheet.top - 1 && pt < sheetBottom - 1;
      });
      if (onSheet.length) {
        let best = onSheet[0];
        onSheet.forEach((p) => {
          if (top(p) <= y + 1) best = p;
        });
        return best;
      }
    }
    let best = pool[0] || null;
    pool.forEach((p) => {
      if (top(p) <= y + 1) best = p;
    });
    return best;
  }

  /** @param {CSSStyleDeclaration} cs @returns {number} */
  function descentOf(cs) {
    const font = `${cs.fontStyle} ${cs.fontWeight} ${cs.fontSize} ${cs.fontFamily}`;
    let cached = descents.get(font);
    if (cached === undefined) {
      cached = parseFloat(cs.fontSize) * 0.21;
      try {
        const ctx = document.createElement("canvas").getContext("2d");
        if (ctx) {
          ctx.font = font;
          const met = ctx.measureText("Hg");
          if (Number.isFinite(met.fontBoundingBoxDescent)) cached = met.fontBoundingBoxDescent;
        }
      } catch (_) { /* stary silnik — przybliżenie */ }
      descents.set(font, cached);
    }
    return cached;
  }

  // Wiersze tekstu w elemencie: { T, B, base, L, R } (px kartki bez skali)
  /** @param {Node} root @param {DOMRect} sr @param {number} s @param {number} [limit] @param {boolean} [own] @returns {TextLine[]} */
  function textLines(root, sr, s, limit = 800, own = false) {
    /** @type {Map<string, TextLine>} */
    const out = new Map();
    const range = document.createRange();
    const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT);
    const skipSel = own ? ".ff-glyph, .docx-tab" : ".dwb-tb, .ff-glyph, .docx-tab";
    let n = 0;
    for (let node = walker.nextNode(); node && n < limit; node = walker.nextNode()) {
      const txt = /** @type {Text} */ (node);
      if (!txt.data.trim() || !txt.parentElement || txt.parentElement.closest(skipSel)) continue;
      n++;
      const cs = getComputedStyle(txt.parentElement);
      const desc = descentOf(cs);
      range.selectNodeContents(txt);
      for (const r of range.getClientRects()) {
        if (r.height < 4 || r.width < 1) continue;
        const base = Math.round(((r.bottom - sr.top) / s - desc) * 2) / 2;
        const T = (r.top - sr.top) / s;
        const B = (r.bottom - sr.top) / s;
        const L = (r.left - sr.left) / s;
        const R = (r.right - sr.left) / s;
        const key = `${base}|${Math.round(L / 400)}`;
        const cur = out.get(key);
        if (cur) {
          cur.L = Math.min(cur.L, L);
          cur.R = Math.max(cur.R, R);
          cur.T = Math.min(cur.T, T);
          cur.B = Math.max(cur.B, B);
        } else {
          out.set(key, { T, B, base, L, R });
        }
      }
    }
    return [...out.values()];
  }

  /**
   * Zbiera linie i prostokąty do przyciągania w sekcji (dla bieżącej kartki).
   * @param {HTMLElement} section
   * @param {Element | null} selfEl
   * @param {{ includeText?: boolean, includeBases?: boolean, yHint?: number | null }} [opts]
   * @returns {SnapTargets}
   */
  function collectTargets(section, selfEl, opts = {}) {
    const includeText = opts.includeText !== false;
    const includeBases = opts.includeBases !== false;
    const m = sectionMetrics(section);
    const s = scaleOf(section);
    const sr = section.getBoundingClientRect();
    const sheet = opts.yHint != null ? sheetAt(section, opts.yHint) : null;
    const sTop = sheet ? sheet.top : 0;
    const sH = sheet && sheet.H ? sheet.H : m.H;
    const sPt = (sheet && sheet.pt) || m.pt;
    const sPb = (sheet && sheet.pb) || m.pb;

    /** @type {SnapTarget[]} */
    const xs = [
      { v: m.pl, kind: "margin" },
      { v: m.W - m.pr, kind: "margin" },
      { v: m.W / 2, kind: "center" },
    ];
    /** @type {SnapTarget[]} */
    const ys = [
      { v: sTop + sPt, kind: "margin" },
      { v: sTop + sH - sPb, kind: "margin" },
      { v: sTop + sH / 2, kind: "center" },
    ];
    /** @type {SnapTarget[]} */
    const sizes = [];
    /** @type {RectBox[]} */
    const boxes = [];

    section.querySelectorAll(":scope > .dwb-tb, :scope > .dwb-page-anchor, img").forEach((o) => {
      if (selfEl && (o === selfEl || selfEl.contains(o) || o.contains(selfEl) || o.closest(".dwb-tb") === selfEl)) return;
      if (o.classList.contains("dwb-page-anchor") && o.querySelector("img")) return;
      const r = o.getBoundingClientRect();
      if (!r.width || !r.height || r.width >= sr.width * 0.98) return;
      const src = {
        L: (r.left - sr.left) / s,
        T: (r.top - sr.top) / s,
        R: (r.right - sr.left) / s,
        B: (r.bottom - sr.top) / s,
      };
      // unikamy dublowania nakładających się wrapperów tego samego obiektu
      if (boxes.some((b) => Math.abs(b.L - src.L) < 1.5 && Math.abs(b.T - src.T) < 1.5 && Math.abs(b.R - src.R) < 1.5 && Math.abs(b.B - src.B) < 1.5)) return;
      boxes.push(src);
      xs.push(
        { v: src.L, src, kind: "object" },
        { v: src.R, src, kind: "object" },
        { v: (src.L + src.R) / 2, src, kind: "object" },
      );
      ys.push(
        { v: src.T, src, kind: "object" },
        { v: src.B, src, kind: "object" },
        { v: (src.T + src.B) / 2, src, kind: "object" },
      );
      sizes.push({ v: src.R - src.L, src, kind: "object" });
    });

    /** @type {TextLine[]} */
    const lines = [];
    if (includeText || includeBases) {
      section.querySelectorAll(":scope > article").forEach((art) => lines.push(...textLines(art, sr, s)));
    }
    if (includeText) {
      lines.forEach((l) => {
        const src = { L: l.L, T: l.T, R: l.R, B: l.B };
        xs.push({ v: l.L, src, kind: "text" }, { v: l.R, src, kind: "text" });
      });
    }
    /** @type {SnapTarget[]} */
    const bases = includeBases ? lines.map((l) => ({ v: l.base, src: { L: l.L, T: l.T, R: l.R, B: l.B }, kind: "base" })) : [];
    return { m, sheet, xs, ys, bases, lines, sizes, boxes };
  }

  /** @param {RectBox | undefined} src @param {RectBox} box @returns {number} */
  function gapTo(src, box) {
    if (!src) return 0;
    const gx = Math.max(0, src.L - box.R, box.L - src.R);
    const gy = Math.max(0, src.T - box.B, box.T - src.B);
    return Math.hypot(gx, gy);
  }

  // Najlepsze przyciągnięcie jednej osi z lepkością 1,8x (histereza).
  /**
   * @param {SnapFeature[]} features
   * @param {SnapTarget[]} targets
   * @param {number} tol
   * @param {RectBox} box
   * @param {number} near
   * @param {AxisHit | null | undefined} lock
   * @returns {AxisHit | null}
   */
  function snapAxis(features, targets, tol, box, near, lock) {
    /** @type {AxisHit | null} */
    let best = null;
    for (const f of features) {
      for (const tg of targets) {
        const d = tg.v - f.f;
        if (Math.abs(d) > tol) continue;
        const gap = gapTo(tg.src, box);
        if (gap > near) continue;
        const score = Math.abs(d) + gap * 0.01;
        if (!best || score < (best.score ?? Infinity)) {
          best = { d, at: tg.v, id: f.id, v: tg.v, kind: tg.kind, src: tg.src, score };
        }
      }
    }
    if (best) return best;
    if (lock) {
      const f = features.find((x) => x.id === lock.id);
      if (f && Math.abs(lock.v - f.f) <= tol * 1.8) {
        return { d: lock.v - f.f, at: lock.v, id: lock.id, v: lock.v, kind: lock.kind, src: lock.src, held: true };
      }
    }
    return null;
  }

  /** @param {number} px @returns {string} */
  function formatGapMm(px) {
    const mm = (px * 25.4) / 96;
    const val = mm >= 10 ? String(Math.round(mm)) : String(Math.round(mm * 10) / 10).replace(".", ",");
    return tr("snapEqualGap", "= {v} mm").replace("{v}", val);
  }

  /** @param {number} a0 @param {number} a1 @param {number} b0 @param {number} b1 @returns {number} */
  function bandMid(a0, a1, b0, b1) {
    const lo = Math.max(a0, b0);
    const hi = Math.min(a1, b1);
    return hi >= lo ? (lo + hi) / 2 : (a0 + a1 + b0 + b1) / 4;
  }

  // Wykrywanie równych odstępów w poziomie lub pionie: [A, box, B], [A, B, box], [box, A, B].
  /**
   * @param {RectBox} box
   * @param {RectBox[]} boxes
   * @param {number} tol
   * @param {"x" | "y"} axis
   * @param {SpacingHit | null | undefined} [lock]
   * @returns {SpacingHit | null}
   */
  function snapSpacing(box, boxes, tol, axis, lock) {
    if (!boxes || boxes.length < 2) return null;
    const isX = axis === "x";
    const s0 = isX ? box.L : box.T;
    const s1 = isX ? box.R : box.B;
    const c0 = isX ? box.T : box.L;
    const c1 = isX ? box.B : box.R;
    const size = s1 - s0;
    const MIN_GAP = 4;
    const MAX_GAP = 420;

    // Sąsiedzi w tym samym pasie poprzecznym
    const band = boxes.filter((b) => {
      const bc0 = isX ? b.T : b.L;
      const bc1 = isX ? b.B : b.R;
      return Math.min(bc1, c1) - Math.max(bc0, c0) > -8;
    });
    if (band.length < 2) return null;

    const before = band
      .filter((b) => (isX ? b.R : b.B) <= s0 + tol)
      .sort((a, b) => (isX ? b.R - a.R : b.B - a.B));
    const after = band
      .filter((b) => (isX ? b.L : b.T) >= s1 - tol)
      .sort((a, b) => (isX ? a.L - b.L : a.T - b.T));

    /** @type {SpacingHit | null} */
    let best = null;
    /** @param {number} target @param {number} gap @param {Array<{ from: number, to: number, cross: number }>} segs */
    const consider = (target, gap, segs) => {
      if (gap < MIN_GAP || gap > MAX_GAP) return;
      const d = target - s0;
      if (Math.abs(d) > tol) return;
      if (!best || Math.abs(d) < Math.abs(best.d)) {
        best = { axis, d, gap, target, segs, label: formatGapMm(gap), kind: "spacing" };
      }
    };

    const segCross = (/** @type {RectBox} */ a, /** @type {RectBox} */ b) =>
      isX ? bandMid(a.T, a.B, b.T, b.B) : bandMid(a.L, a.R, b.L, b.R);

    // 1. Pomiędzy: [A, box, B]
    if (before.length >= 1 && after.length >= 1) {
      const A = before[0];
      const B = after[0];
      const aEnd = isX ? A.R : A.B;
      const bStart = isX ? B.L : B.T;
      const gap = (bStart - aEnd - size) / 2;
      const target = aEnd + gap;
      consider(target, gap, [
        { from: aEnd, to: target, cross: segCross(A, box) },
        { from: target + size, to: bStart, cross: segCross(box, B) },
      ]);
    }
    // 2. Za dwoma sąsiadami: [A, B, box]
    if (before.length >= 2) {
      const B = before[0];
      const A = before[1];
      const aEnd = isX ? A.R : A.B;
      const bStart = isX ? B.L : B.T;
      const bEnd = isX ? B.R : B.B;
      const gap = bStart - aEnd;
      const target = bEnd + gap;
      consider(target, gap, [
        { from: aEnd, to: bStart, cross: segCross(A, B) },
        { from: bEnd, to: target, cross: segCross(B, box) },
      ]);
    }
    // 3. Przed dwoma sąsiadami: [box, A, B]
    if (after.length >= 2) {
      const A = after[0];
      const B = after[1];
      const aStart = isX ? A.L : A.T;
      const aEnd = isX ? A.R : A.B;
      const bStart = isX ? B.L : B.T;
      const gap = bStart - aEnd;
      const target = aStart - gap - size;
      consider(target, gap, [
        { from: target + size, to: aStart, cross: segCross(box, A) },
        { from: aEnd, to: bStart, cross: segCross(A, B) },
      ]);
    }

    if (best) return best;
    if (lock && lock.axis === axis && Math.abs(lock.target - s0) <= tol * 1.8) {
      return { ...lock, d: lock.target - s0, held: true };
    }
    return null;
  }

  /**
   * Przyciąga przesuwany prostokąt { x, y, w, h } w obu osiach (krawędzie, środek, linia bazowa, równe odstępy).
   * @param {{ x: number, y: number, w: number, h: number }} box
   * @param {SnapTargets} targets
   * @param {{ tol: number, near?: number, lock?: { x?: any, y?: any }, extraX?: SnapFeature[], baseY?: number | null, altKey?: boolean, spacing?: boolean }} opts
   */
  function snapMove(box, targets, opts) {
    let x = box.x;
    let y = box.y;
    const { w, h } = box;
    /** @type {GuideLine[]} */
    const guidesX = [];
    /** @type {GuideLine[]} */
    const guidesY = [];
    /** @type {SpacingHit[]} */
    const spacings = [];
    /** @type {{ x: any, y: any }} */
    const nextLock = { x: null, y: null };
    /** @type {SnapBadge | null} */
    let badge = null;

    if (opts.altKey) {
      return { x, y, guidesX, guidesY, spacings, badge, lock: nextLock };
    }

    const tol = opts.tol;
    const near = opts.near ?? targets.m.W / 3;
    const lock = opts.lock || {};
    const rectBox = { L: x, R: x + w, T: y, B: y + h };

    // Oś X
    /** @type {SnapFeature[]} */
    const xFeats = [
      { f: x, id: "l" },
      { f: x + w, id: "r" },
      { f: x + w / 2, id: "c" },
      ...(opts.extraX || []),
    ];
    const sx = snapAxis(xFeats, targets.xs, tol, rectBox, near, lock.x?.kind === "spacing" ? null : lock.x);
    const spx = opts.spacing !== false ? snapSpacing(rectBox, targets.boxes, tol, "x", lock.x?.kind === "spacing" ? lock.x : null) : null;
    if (sx && spx) {
      const pickSp = (sx.held && !spx.held) || (!spx.held && Math.abs(spx.d) + 0.25 < Math.abs(sx.d));
      if (pickSp) {
        x += spx.d;
        nextLock.x = spx;
        spacings.push(spx);
        if (Math.abs(sx.d - spx.d) < 0.75) guidesX.push({ v: sx.at, kind: sx.kind || "object" });
      } else {
        x += sx.d;
        nextLock.x = sx;
        guidesX.push({ v: sx.at, kind: sx.kind || "object" });
        if (Math.abs(sx.d - spx.d) < 0.75) spacings.push(spx);
      }
    } else if (sx) {
      x += sx.d;
      nextLock.x = sx;
      guidesX.push({ v: sx.at, kind: sx.kind || "object" });
    } else if (spx) {
      x += spx.d;
      nextLock.x = spx;
      spacings.push(spx);
    }

    // Oś Y
    const rectAfterX = { L: x, R: x + w, T: y, B: y + h };
    const sb = opts.baseY != null
      ? snapAxis([{ f: y + opts.baseY, id: "base" }], targets.bases, tol, rectAfterX, near, lock.y?.id === "base" ? lock.y : null)
      : null;
    const se = snapAxis(
      [{ f: y, id: "t" }, { f: y + h, id: "b" }, { f: y + h / 2, id: "m" }],
      targets.ys,
      tol,
      rectAfterX,
      near,
      lock.y && lock.y.id !== "base" && lock.y.kind !== "spacing" ? lock.y : null,
    );
    const syAxis = sb && se
      ? (sb.held && !se.held ? se : se.held && !sb.held ? sb : Math.abs(sb.d) <= Math.abs(se.d) + 0.5 ? sb : se)
      : sb || se;
    const spy = opts.spacing !== false ? snapSpacing(rectAfterX, targets.boxes, tol, "y", lock.y?.kind === "spacing" ? lock.y : null) : null;

    if (syAxis && spy) {
      const pickSp = (syAxis.held && !spy.held) || (!spy.held && Math.abs(spy.d) + 0.25 < Math.abs(syAxis.d));
      if (pickSp) {
        y += spy.d;
        nextLock.y = spy;
        spacings.push(spy);
        if (Math.abs(syAxis.d - spy.d) < 0.75) guidesY.push({ v: syAxis.at, kind: syAxis.kind || "object" });
      } else {
        y += syAxis.d;
        nextLock.y = syAxis;
        guidesY.push({ v: syAxis.at, kind: syAxis.kind || "object" });
        if (Math.abs(syAxis.d - spy.d) < 0.75) spacings.push(spy);
      }
    } else if (syAxis) {
      y += syAxis.d;
      nextLock.y = syAxis;
      guidesY.push({ v: syAxis.at, kind: syAxis.kind || "object" });
    } else if (spy) {
      y += spy.d;
      nextLock.y = spy;
      spacings.push(spy);
    }

    // Dyskretna etykieta przyciągnięcia
    let badgeText = "";
    if (spacings.length) badgeText = spacings[0].label;
    else if (guidesX.some((g) => g.kind === "center") || guidesY.some((g) => g.kind === "center")) badgeText = tr("snapCenter", "Środek");
    else if (guidesX.some((g) => g.kind === "margin") || guidesY.some((g) => g.kind === "margin")) badgeText = tr("snapMargin", "Margines");
    if (badgeText) {
      badge = { x: Math.max(44, Math.min(targets.m.W - 44, x + w / 2)), y: Math.max(6, y - 22), text: badgeText };
    }

    return { x, y, guidesX, guidesY, spacings, badge, lock: nextLock };
  }

  /**
   * Przyciąga krawędzie podczas zmiany rozmiaru uchwytem (w tym „ta sama szerokość”).
   * @param {RectBox} startRect
   * @param {RectBox} rawRect
   * @param {string} handle
   * @param {SnapTargets} targets
   * @param {{ tol: number, near?: number, lock?: Record<string, any>, altKey?: boolean, minW?: number, minH?: number }} opts
   */
  function snapResize(startRect, rawRect, handle, targets, opts) {
    let { L, T, R, B } = startRect;
    /** @type {GuideLine[]} */
    const guidesX = [];
    /** @type {GuideLine[]} */
    const guidesY = [];
    const lock = { ...(opts.lock || {}) };
    const tol = opts.tol;
    const near = opts.near ?? targets.m.W / 3;
    const minW = opts.minW ?? 12;
    const minH = opts.minH ?? 8;
    /** @type {RectBox | null} */
    let sameW = null;
    /** @type {SnapBadge | null} */
    let badge = null;

    const yTargets = [...targets.ys, ...targets.lines.flatMap((l) => [{ v: l.T, src: l, kind: "text" }, { v: l.B, src: l, kind: "text" }])];

    /** @param {number} v @param {string} id */
    const snapY = (v, id) => {
      const sn = opts.altKey ? null : snapAxis([{ f: v, id }], yTargets, tol, startRect, near, lock[id]);
      lock[id] = sn || null;
      if (sn) guidesY.push({ v: sn.at, kind: sn.kind || "object" });
      return sn ? sn.at : v;
    };

    /** @param {number} raw @param {number} other @param {"w" | "e"} moving */
    const sideX = (raw, other, moving) => {
      if (opts.altKey) return raw;
      const id = `h${moving}`;
      const sn = snapAxis([{ f: raw, id }], targets.xs, tol, startRect, near, lock[id]);
      const width = moving === "e" ? raw - other : other - raw;
      const sw = snapAxis([{ f: width, id: "w" }], targets.sizes, tol, startRect, Infinity, lock.w);
      const useW = sw && (!sn || Math.abs(sw.d) <= Math.abs(sn.d) + 0.25);
      lock[id] = useW ? null : sn || null;
      lock.w = useW ? sw : null;
      if (useW) {
        sameW = sw.src || null;
        return moving === "e" ? other + sw.v : other - sw.v;
      }
      if (sn) {
        guidesX.push({ v: sn.at, kind: sn.kind || "object" });
        return sn.at;
      }
      return raw;
    };

    if (handle.includes("w")) L = Math.min(R - minW, sideX(rawRect.L, R, "w"));
    if (handle.includes("e")) R = Math.max(L + minW, sideX(rawRect.R, L, "e"));
    if (handle.includes("n")) T = Math.min(B - minH, snapY(rawRect.T, "hn"));
    if (handle.includes("s")) B = Math.max(T + minH, snapY(rawRect.B, "hs"));

    if (sameW) {
      const sw = /** @type {RectBox} */ (sameW);
      guidesX.push(
        { v: handle.includes("e") ? R : L, kind: "object" },
        { v: sw.L, kind: "object" },
        { v: sw.R, kind: "object" },
      );
      badge = { x: Math.max(44, Math.min(targets.m.W - 44, (L + R) / 2)), y: Math.max(6, T - 22), text: tr("snapSameWidth", "= szer.") };
    }

    return { L, T, R, B, guidesX, guidesY, sameW, badge, lock };
  }

  // Warstwa rysująca prowadnice, klamry równych odstępów i dyskretną etykietę.
  // Zachowuje klasę .dwb-tb-guide (zgodność z testami pól tekstowych).
  function createGuideLayer() {
    /** @type {HTMLElement[]} */
    let els = [];

    function clear() {
      els.forEach((g) => g.remove());
      els = [];
    }

    /**
     * @param {HTMLElement} section
     * @param {{ guidesX?: GuideLine[], guidesY?: GuideLine[], spacings?: SpacingHit[], badge?: SnapBadge | null, sheet?: SheetInfo | null }} state
     * @param {SectionMetrics} m
     */
    function show(section, state, m) {
      clear();
      if (!section || !state) return;
      const sheet = state.sheet || null;
      const vTop = sheet ? sheet.top : 0;
      const vH = sheet && sheet.H ? sheet.H : m.H;

      (state.guidesX || []).forEach((g) => {
        const el = document.createElement("div");
        el.className = `dwb-tb-guide dwb-tb-guide-v${g.kind ? ` is-${g.kind}` : ""}`;
        el.setAttribute("aria-hidden", "true");
        el.style.left = `${g.v}px`;
        el.style.top = `${vTop}px`;
        el.style.height = `${vH}px`;
        section.appendChild(el);
        els.push(el);
      });

      (state.guidesY || []).forEach((g) => {
        const el = document.createElement("div");
        el.className = `dwb-tb-guide dwb-tb-guide-h${g.kind ? ` is-${g.kind}` : ""}`;
        el.setAttribute("aria-hidden", "true");
        el.style.top = `${g.v}px`;
        el.style.width = `${m.W}px`;
        section.appendChild(el);
        els.push(el);
      });

      (state.spacings || []).forEach((sp) => {
        sp.segs.forEach((seg) => {
          const len = seg.to - seg.from;
          if (len < 2) return;
          const el = document.createElement("div");
          el.className = `dwb-snap-gap dwb-snap-gap-${sp.axis}`;
          el.setAttribute("aria-hidden", "true");
          if (sp.axis === "x") {
            el.style.left = `${seg.from}px`;
            el.style.top = `${seg.cross}px`;
            el.style.width = `${len}px`;
          } else {
            el.style.left = `${seg.cross}px`;
            el.style.top = `${seg.from}px`;
            el.style.height = `${len}px`;
          }
          section.appendChild(el);
          els.push(el);
        });
      });

      if (state.badge && state.badge.text) {
        const b = document.createElement("div");
        b.className = "dwb-snap-badge";
        b.setAttribute("aria-hidden", "true");
        b.textContent = state.badge.text;
        b.style.left = `${state.badge.x}px`;
        b.style.top = `${state.badge.y}px`;
        section.appendChild(b);
        els.push(b);
      }
    }

    return { show, clear };
  }

  return {
    sectionMetrics,
    scaleOf,
    sheetAt,
    sectionAt,
    anchorParagraphIn,
    textLines,
    collectTargets,
    snapAxis,
    snapSpacing,
    snapMove,
    snapResize,
    createGuideLayer,
  };
})();
