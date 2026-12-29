// compose-ui.js — tworzenie dokumentu od zera (Etap 1, 2026-10-01): interfejs.
// Operacje na pliku są w docx-compose.js; tu tylko przyciski i okienka.
//
// Zasada ekranu (prośba Mateusza: „żeby nie zawalić całego ekranu”):
//   - na pasku przybywa JEDEN przycisk „＋ Wstaw”, lista stylu i jeden przycisk wyrównania,
//     tylko w trybie Edycja; cały rząd formatowania przewija się w bok z wygaszeniem krawędzi,
//   - menu „Wstaw” i wybór wyrównania to okienka nad dokumentem, otwierane na żądanie,
//     zamykane klikiem obok / Esc / przewinięciem. Okienko jest poza rzędem (rząd przewija się,
//     overflow by je przycinał), kotwiczone POD przyciskiem — na telefonie z klawiaturą
//     arkusz od dołu chowałby się pod klawiaturą (iOS: fixed liczy się od layout viewportu).
//   - przyciski w okienkach nie zabierają fokusu z tekstu (mousedown → preventDefault; NIE
//     pointerdown — w Safari/iOS kasuje to tap), więc na iPhonie klawiatura i kursor zostają.
//   - rzeczy kontekstowe pojawiają się tylko, gdy są potrzebne: przycisk „Tabela” na pasku, gdy
//     kursor stoi w tabeli (Etap 3), karta obrazu po kliknięciu obrazu, karta linku w linku.

const composeUi = (() => {
  const bar = document.getElementById("formatToolbar");
  const insertBtn = document.getElementById("insertMenuBtn");
  const styleSel = /** @type {HTMLSelectElement | null} */ (document.getElementById("fmtParaStyle"));
  const alignBtn = document.getElementById("fmtAlignBtn");
  const listBtn = document.getElementById("fmtListBtn");
  const tableBtn = document.getElementById("tableToolsBtn");
  const layoutBtn = document.getElementById("pageLayoutBtn");
  const colorBtn = document.getElementById("fmtColorBtn");
  const colorApplyBtn = document.getElementById("fmtColorApplyBtn");
  const colorBar = document.getElementById("fmtColorBar");
  const dialog = /** @type {HTMLDialogElement | null} */ (document.getElementById("newDocDialog"));

  const ALIGN_ICONS = {
    left: '<line x1="4" y1="6" x2="20" y2="6"/><line x1="4" y1="10" x2="14" y2="10"/><line x1="4" y1="14" x2="20" y2="14"/><line x1="4" y1="18" x2="14" y2="18"/>',
    center: '<line x1="4" y1="6" x2="20" y2="6"/><line x1="7" y1="10" x2="17" y2="10"/><line x1="4" y1="14" x2="20" y2="14"/><line x1="7" y1="18" x2="17" y2="18"/>',
    right: '<line x1="4" y1="6" x2="20" y2="6"/><line x1="10" y1="10" x2="20" y2="10"/><line x1="4" y1="14" x2="20" y2="14"/><line x1="10" y1="18" x2="20" y2="18"/>',
    both: '<line x1="4" y1="6" x2="20" y2="6"/><line x1="4" y1="10" x2="20" y2="10"/><line x1="4" y1="14" x2="20" y2="14"/><line x1="4" y1="18" x2="20" y2="18"/>',
  };
  const ALIGN_KEYS = { left: "alignLeft", center: "alignCenter", right: "alignRight", both: "alignBoth" };
  const SPECIAL_CHARS = ["„", "”", "«", "»", "–", "—", "…", "§", "©", "®", "™", "°", "±", "×", "÷", "€", "½", "✓", "•", "→"];

  const alignSvg = (key) => `<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" aria-hidden="true">${ALIGN_ICONS[key]}</svg>`;

  // ── kursor / akapity ──────────────────────────────────────────────────────
  function caretParagraph() {
    const p = typeof restoreDocCaret === "function" ? restoreDocCaret() : null;
    if (!p) {
      const locked = typeof lockedDocCaret === "function" ? lockedDocCaret() : null;
      toast(t(locked?.dataset.lock || "insertNoCaret"), "info");
    }
    return p;
  }

  // Akapity objęte zaznaczeniem (styl/wyrównanie dla kilku naraz), inaczej akapit z kursorem.
  function selectedParagraphIndices(p) {
    const host = docCanvasEl?.querySelector(".docx-preview-host");
    const paras = collectPreviewParagraphElements(host);
    const sel = window.getSelection();
    const out = [];
    if (sel?.rangeCount && !sel.getRangeAt(0).collapsed) {
      const range = sel.getRangeAt(0);
      paras.forEach((el, i) => { if (range.intersectsNode(el)) out.push(i); });
    }
    if (!out.length) {
      const i = resolveParaIndex(p);
      if (i >= 0) out.push(i);
    }
    return out;
  }

  function caretState(p) {
    return { paraIndex: resolveParaIndex(p), offset: getCaretOffset(p) };
  }

  // Zmiana w pliku + przerysowanie; kursor wraca, miejsce na ekranie trzyma reloadFromBytes.
  // serial: dokument, w którym czynność się zaczęła (podaje go ten, kto wcześniej na coś czekał). Zwraca liczbę zmian.
  async function runFileEdit(edit, caret, serial = dwbDocSerial) {
    if (docMoved(serial)) return 0;
    if (caret) pendingInlineCursor = caret;
    try {
      return await applyDocumentEdit(edit, {}, serial);
    } catch (err) {
      log(`Wstaw/format: ${err.message || err}`, "error");
      toast(t("saveFailed"), "error", { details: err?.message });
      return 0;
    }
  }

  function textAround(p) {
    const sel = window.getSelection();
    if (!sel?.rangeCount || !p.contains(sel.getRangeAt(0).startContainer)) return { before: "", after: "x" };
    const r = sel.getRangeAt(0);
    const before = document.createRange();
    before.selectNodeContents(p);
    before.setEnd(r.startContainer, r.startOffset);
    const after = document.createRange();
    after.selectNodeContents(p);
    after.setStart(r.endContainer, r.endOffset);
    const hasBr = (range) => { const f = range.cloneContents(); return !!f.querySelector?.("br"); };
    return {
      before: before.toString() + (hasBr(before) ? "\n" : ""),
      after: after.toString() + (hasBr(after) ? "\n" : ""),
    };
  }

  // ── operacje ──────────────────────────────────────────────────────────────
  async function applyStyle(key) {
    const p = caretParagraph();
    if (!p || key.startsWith("plus:")) { syncState(); return; } // „Normalny + ramka” — to tylko stan
    if (key === "act:new" || key === "act:update") { styleSel.blur(); syncState(); await styleAction(key, p); return; } // lista wraca do stylu akapitu
    // jak w Wordzie: nadanie stylu (także tego samego) zdejmuje bezpośrednie formatowanie akapitu —
    // tak wychodzi się z ramki/tła dodanych wprost (lista pokazuje wtedy „Normalny + ramka”)
    await runFileEdit({ op: "paraFormat", indices: selectedParagraphIndices(p), style: key, resetDirect: true }, caretState(p));
  }

  // Nowy styl z zaznaczenia / Zaktualizuj styl do zaznaczenia (jak szybkie polecenia stylów w Wordzie;
  // docx-compose.js applyStyleInZip) — wygląd akapitu z kursorem trafia do stylu
  function styleNameOf(key) {
    const opt = Array.from(styleSel?.options || []).find((o) => o.value === key && !o.dataset.plus);
    if (opt) return opt.textContent;
    return key.startsWith("custom:") && typeof composeStyleDisplayName === "function" ? composeStyleDisplayName(key.slice(7)) : key;
  }
  function knownStyleNames() {
    const names = new Set(Array.from(styleSel?.options || []).filter((o) => !o.value.startsWith("act:") && !o.dataset.plus).map((o) => o.textContent.trim().toLowerCase()));
    if (typeof docComposeStyleClasses !== "undefined") docComposeStyleClasses.forEach((k) => { if (k.startsWith("custom:")) names.add(k.slice(7).trim().toLowerCase()); });
    Object.values(typeof COMPOSE_STYLE_DEFS !== "undefined" ? COMPOSE_STYLE_DEFS : {}).forEach((d) => names.add(d.name));
    return names;
  }
  async function styleAction(act, p) {
    const index = resolveParaIndex(p);
    if (index < 0) return;
    const serial = dwbDocSerial;
    if (act === "act:update") {
      const key = composeStyleKeyOf(p);
      const name = styleNameOf(key);
      const n = await applyDocumentEdit({ op: "styleUpdate", index }).catch(() => 0);
      if (docMoved(serial)) return;
      if (n) toastUndoable(t("styleUpdated", { name }));
      else toast(t("styleUpdateNothing", { name }), "info");
      return;
    }
    const taken = knownStyleNames();
    let name = "";
    for (let k = 1; !name || taken.has(name.toLowerCase()); k++) name = `${t("styleNewDefault")}${k > 1 ? ` ${k}` : ""}`;
    for (;;) {
      const val = await appPrompt(t("styleNewMsg"), name, { title: t("styleNewTitle"), ok: t("styleNewOk") });
      if (val == null) return;
      name = val.trim().slice(0, 100);
      if (!name) continue;
      if (!taken.has(name.toLowerCase())) break;
      toast(t("styleNewExists", { name }), "info");
    }
    if (docMoved(serial)) return;
    pendingInlineCursor = caretState(p);
    const n = await applyDocumentEdit({ op: "styleCreate", index, name }).catch(() => 0);
    if (docMoved(serial)) return;
    if (n) toastUndoable(t("styleCreated", { name }));
    else toast(t("styleNewExists", { name }), "info");
  }

  async function applyAlign(key) {
    const p = caretParagraph();
    if (!p) return;
    await runFileEdit({ op: "paraFormat", indices: selectedParagraphIndices(p), align: key }, caretState(p));
  }

  // Lista: toggle = ta sama lista drugi raz zdejmuje ją (jak przycisk w Wordzie)
  async function applyList(kind, toggle = true) {
    const p = caretParagraph();
    if (!p) return;
    await runFileEdit({ op: "list", indices: selectedParagraphIndices(p), kind, toggle }, caretState(p));
  }

  async function applyListFormat(kind, variant) {
    const p = caretParagraph();
    if (!p) return;
    const sel = window.getSelection();
    const whole = isListParagraph(p) && (!sel?.rangeCount || sel.isCollapsed);
    await runFileEdit({ op: "list", indices: selectedParagraphIndices(p), kind, toggle: false, variant, wholeList: whole }, caretState(p));
  }
  async function listNumbering(op) {
    const p = caretParagraph();
    if (!p) return;
    const index = resolveParaIndex(p);
    if (index < 0) return;
    pendingInlineCursor = caretState(p);
    const serial = dwbDocSerial;
    const n = await applyDocumentEdit({ op, index }).catch(() => 0);
    if (!n && !docMoved(serial) && op === "listContinue") toast(t("listContinueNone"), "info");
  }

  async function changeListLevel(delta) {
    const p = caretParagraph();
    if (!p) return;
    if (!isListParagraph(p)) { toast(t("listNotInList"), "info"); return; }
    const index = resolveParaIndex(p);
    asUndoStep("undoOpList", () => applyDomListLevel({ index, delta }));
    await applyInlineStructuralEdit({ op: "listLevel", index, delta });
  }

  // Enter w pustym punkcie / Backspace na początku punktu (docx-inline-edit.js) — koniec listy.
  // Pusty akapit „wyróżniony” (ramka: obramowanie albo tło akapitu, cytat) → Normalny (Enter albo
  // Backspace, jak wyjście z listy). Tylko takie: zwykły styl treści pliku („Tekst podstawowy”)
  // i nagłówki działają jak w Wordzie — inaczej Enter+Backspace w piśmie z własnym stylem treści
  // zamieniał akapit zamiast go skleić. Zwraca false, gdy akapit nie jest wyróżniony.
  function isBoxParagraph(p) {
    const key = typeof composeStyleKeyOf === "function" ? composeStyleKeyOf(p) : "normal";
    if (key === "quote" || key === "callout") return true;
    if (!key.startsWith("custom:")) return false;
    const cs = getComputedStyle(p);
    const bg = cs.backgroundColor;
    // ramka akapitu ułożona jak w Wordzie (applyParagraphBorders) ma grubość 0 — linie rysuje tło
    const border = p.hasAttribute("data-dwb-bdr") || ["Top", "Right", "Bottom", "Left"].some((s) => parseFloat(cs[`border${s}Width`]) > 0 && cs[`border${s}Style`] !== "none");
    // tło: widoczne, nie białe (styl „Normal (Web)” ma białe cieniowanie — to nie ramka)
    const m = String(bg || "").match(/rgba?\(([\d.]+),\s*([\d.]+),\s*([\d.]+)(?:,\s*([\d.]+))?/);
    const tinted = m && (m[4] === undefined || parseFloat(m[4]) > 0.05) && Math.min(+m[1], +m[2], +m[3]) < 246;
    return border || !!tinted;
  }
  function plainStyleAt(p) {
    const index = resolveParaIndex(p);
    if (index < 0 || !isBoxParagraph(p)) return false;
    // klawisze wciśnięte w trakcie przerysowania nie giną (holdTypingWhile, docx-inline-edit.js)
    holdTypingWhile(() => runFileEdit({ op: "paraFormat", indices: [index], style: "normal" }, { paraIndex: index, offset: 0 }), index);
    return true;
  }

  // keepIndent (Backspace): akapit zostaje wcięty na pozycji tekstu punktu, jak w Wordzie;
  // Enter w pustym punkcie — od razu do marginesu (też jak w Wordzie)
  function endListAt(p, opts = {}) {
    const index = resolveParaIndex(p);
    if (index < 0) return false;
    holdTypingWhile(() => runFileEdit({ op: "list", indices: [index], kind: "none", keepIndent: !!opts.keepIndent, toMargin: !opts.keepIndent }, { paraIndex: index, offset: 0 }), index);
    return true;
  }

  // Backspace na początku akapitu z lewym wcięciem — wcięcie do zera, akapit zostaje (Word:
  // „Tabulatory i Backspace ustawiają lewe wcięcie”, sprawdzone 2026-10-17: jedno i podwójne
  // wcięcie → od razu margines). Dopiero następny Backspace skleja z poprzednim akapitem.
  // Akapit z wysunięciem (bibliografia, numeracja ręczna) — bez zmian, skleja jak dawniej.
  // Tylko wcięcie wpisane w akapit (styl inline z pliku/apki) — wcięcie ze stylu (Cytat) jest częścią
  // jego wyglądu: Word skleja wtedy od razu (tools/word-oracle/probe-keys.js, 2026-11-08)
  function hasLeftIndent(p) {
    const st = p.style;
    if (!st.marginLeft && !st.marginInlineStart && !st.paddingLeft && !st.paddingInlineStart) return false;
    const cs = getComputedStyle(p);
    return (parseFloat(cs.marginLeft) || 0) + (parseFloat(cs.paddingLeft) || 0) > 1 && (parseFloat(cs.textIndent) || 0) >= -0.5;
  }
  function clearIndentAt(p) {
    const index = resolveParaIndex(p);
    if (index < 0 || isListParagraph(p) || !hasLeftIndent(p)) return false;
    holdTypingWhile(() => runFileEdit({ op: "paraFormat", indices: [index], ind: { left: 0, hanging: 0 } }, { paraIndex: index, offset: 0 }), index);
    return true;
  }

  // Linia pozioma pod TEKSTEM: akapit linii (dolna krawędź z pliku, nie ze stylu), w którym ktoś
  // pisał. Menu kontekstowe „Usuń linię poziomą” zdejmuje samą linię, tekst zostaje (2026-11-08).
  // Backspace na początku skleja akapity jak w Wordzie — nie zdejmuje linii (decyzja 2026-11-08).
  function hasTextRule(p) {
    const st = p?.style?.borderBottomStyle;
    return !!st && st !== "none" && !!p.textContent.replace(/\uFEFF/g, "");
  }
  function clearRuleAt(p) {
    const index = resolveParaIndex(p);
    if (index < 0 || !hasTextRule(p)) return false;
    holdTypingWhile(() => runFileEdit({ op: "paraFormat", indices: [index], clearRule: true }, caretState(p)), index);
    return true;
  }

  // ── spis treści ───────────────────────────────────────────────────────────
  // Numery stron z podglądu (strony = sekcje docx-preview; w trybie dopasowania do telefonu ich nie ma).
  // Numery stron nagłówków dla spisu treści — jak strony Edycji (page-breaks.js): granice stron to
  // pasy odstępów albo kreski granic. Dawniej strona = położenie / min-height kartki, a przy
  // odstępach stron min-height to suma wszystkich stron — spis miał same „1” (testerzy AI
  // 2026-11-27). Bez podziału na strony (wyłączony): szacunek z wysokości strony z pliku.
  async function previewPages() {
    const pages = {};
    if (typeof shouldUseMobileReflow === "function" && shouldUseMobileReflow()) return pages;
    if (typeof dwbPageBreaks !== "undefined") await dwbPageBreaks.compute().catch(() => {});
    const host = docCanvasEl?.querySelector(".docx-preview-host");
    if (!host) return pages;
    const geo = new Map();
    let page = 1;
    /** @type {NodeListOf<HTMLElement>} */ (host.querySelectorAll("section.docx")).forEach((sec) => {
      const r = sec.getBoundingClientRect();
      const scale = r.height / sec.offsetHeight || 1;
      const marks = [.../** @type {NodeListOf<HTMLElement>} */ (sec.querySelectorAll(":scope > .dwb-page-gap-band, :scope > .dwb-page-break"))].map((m) => parseFloat(m.style.top) || 0).sort((a, b) => a - b);
      const ph = parseFloat(sec.dataset.dwbPageH) || parseFloat(getComputedStyle(sec).minHeight) || sec.offsetHeight || 1;
      geo.set(sec, { start: page, top: r.top, scale, marks, ph });
      page += marks.length ? marks.length + 1 : Math.max(1, Math.ceil((sec.offsetHeight - 2) / ph));
    });
    (documentStructure?.headings || []).forEach((h) => {
      const g = geo.get(h.el?.closest?.("section.docx"));
      if (!g || !Number.isFinite(h.paraIndex)) return;
      const y = (h.el.getBoundingClientRect().top - g.top) / g.scale;
      pages[h.paraIndex] = g.start + (g.marks.length ? g.marks.filter((m) => m <= y).length : Math.max(0, Math.floor(y / g.ph)));
    });
    return pages;
  }

  function paragraphCount() {
    return collectPreviewParagraphElements(docCanvasEl?.querySelector(".docx-preview-host")).length;
  }

  // Cały spis (dwa przebiegi) trzyma dokument: otwarcie albo zamknięcie pliku poczeka, aż skończy się u siebie (dwbUndo.idle).
  function insertToc() { return holdTypingWhile(insertTocHeld, -1); }
  async function insertTocHeld() {
    const serial = dwbDocSerial;
    const has = typeof composeHasToc === "function" && composeHasToc();
    const p = has ? (activeParagraph() || lastP) : caretParagraph();
    if (!has && !p) return;
    const index = p ? resolveParaIndex(p) : 0;
    const offset = p ? getCaretOffset(p) : 0;
    const countBefore = paragraphCount();
    // pierwszy akapit spisu (przy aktualizacji) — kursor za spisem przesuwa się o zmianę liczby akapitów
    const tocFirst = has ? collectPreviewParagraphElements(docCanvasEl?.querySelector(".docx-preview-host"))
      .findIndex((q) => Array.from(q.classList).some((c) => COMPOSE_TOC_KEYS.includes(docComposeStyleClasses.get(c)))) : index;
    const base = { op: "toc", index, title: t("tocTitle"), emptyText: t("tocEmpty") };
    const n = await runFileEdit({ ...base, pages: await previewPages() }, null, serial);
    if (docMoved(serial) || !n) return;
    // drugi przebieg: numery stron PO wstawieniu spisu (spis sam zajmuje miejsce) — bez nowego kroku cofania
    try {
      const pages = await previewPages();
      if (Object.keys(pages).length && serial === dwbDocSerial) {
        const { bytes } = await buildPatchedDocx(originalFileBytes, [{ ...base, pages }]);
        if (docMoved(serial)) return; // te bajty są z poprzedniego dokumentu
        originalFileBytes = bytes;
        quietRenderOnce = true;
        await reloadFromBytes(bytes);
      }
    } catch (err) { log(`Spis treści: ${err.message || err}`, "error"); }
    if (docMoved(serial)) return;
    const shift = paragraphCount() - countBefore;
    if (p && !readOnlyMode) {
      const target = { paraIndex: index >= tocFirst ? index + shift : index, offset };
      if (inlineLocksPending) pendingInlineCursor = target; // podgląd jeszcze się przygotowuje
      else focusParagraphAtOffset(target.paraIndex, target.offset);
    }
    toast(t(has ? "tocUpdated" : "tocInserted"), "success");
  }

  // ── pola formularza ───────────────────────────────────────────────────────
  async function insertFormField(kind, options, extra = {}) {
    const p = caretParagraph();
    if (!p) return;
    const index = resolveParaIndex(p);
    if (index < 0) return;
    const sel = window.getSelection();
    const range = sel.getRangeAt(0);
    const offset = textOffset(p, range.startContainer, range.startOffset);
    await runFileEdit({ op: "formInsert", index, offset, kind, options, ...extra, lang: currentLang }, { paraIndex: index, offset: offset + 1 });
  }

  function openFormFieldDialog(anchor, initialKind = "text") {
    const p = caretParagraph();
    if (!p) return;
    openPop(anchor || insertBtn, (el) => {
      el.classList.add("compose-pop-form", "compose-pop-ffield");
      el.setAttribute("role", "dialog");
      el.setAttribute("aria-label", t("formCustomTitle"));
      el.innerHTML = `<div class="compose-cap"></div>
        <label class="compose-field"><span data-k="formFieldType"></span><select class="ff-kind"></select></label>
        <label class="compose-field"><span data-k="formFieldLabel"></span><input type="text" class="ff-label" autocomplete="off" data-autofocus="1"></label>
        <label class="compose-field ff-opts-wrap" hidden><span data-k="formListOptions"></span><textarea class="lf-options" rows="4"></textarea></label>
        <label class="compose-check ff-multi-wrap" hidden><input type="checkbox" class="ff-multi"><span data-k="formFieldMulti"></span></label>
        <label class="compose-check ff-checked-wrap" hidden><input type="checkbox" class="ff-checked"><span data-k="formFieldChecked"></span></label>
        <label class="compose-field"><span data-k="formFieldLock"></span><select class="ff-lock"></select></label>
        <div class="compose-actions"><span class="compose-actions-gap"></span><button type="button" class="btn lf-cancel"></button><button type="button" class="btn primary lf-ok"></button></div>`;
      el.querySelector(".compose-cap").textContent = t("formCustomTitle");
      el.querySelectorAll("[data-k]").forEach((s) => { s.textContent = t(s.dataset.k); });
      const $ = (c) => el.querySelector(c);
      const kindSel = $(".ff-kind");
      [
        ["text", "formInsertText"],
        ["dropdown", "formInsertList"],
        ["comboBox", "formInsertCombo"],
        ["date", "formInsertDate"],
        ["checkbox", "formInsertCheck"],
      ].forEach(([v, k]) => kindSel.appendChild(new Option(t(k), v)));
      kindSel.value = initialKind;
      const lockSel = $(".ff-lock");
      [["", "formLockNone"], ["sdtLocked", "formLockDelete"], ["sdtContentLocked", "formLockAll"]].forEach(([v, k]) => lockSel.appendChild(new Option(t(k), v)));
      $(".ff-label").placeholder = t("formFieldLabelPh");
      const ta = $(".lf-options");
      ta.placeholder = t("formListPlaceholder");
      const syncKind = () => {
        const k = kindSel.value;
        $(".ff-opts-wrap").hidden = k !== "dropdown" && k !== "comboBox";
        $(".ff-multi-wrap").hidden = k !== "text";
        $(".ff-checked-wrap").hidden = k !== "checkbox";
      };
      kindSel.addEventListener("change", syncKind);
      syncKind();
      $(".lf-cancel").textContent = t("linkCancel");
      $(".lf-cancel").addEventListener("click", () => closePop());
      const ok = $(".lf-ok");
      ok.textContent = t("formInsertBtn");
      ok.addEventListener("click", () => {
        const kind = kindSel.value;
        let options;
        if (kind === "dropdown" || kind === "comboBox") {
          options = ta.value.split(/\r?\n/).map((x) => x.trim()).filter(Boolean);
          if (!options.length) { toast(t("formListEmpty"), "info"); ta.focus(); return; }
        }
        const extra = {};
        const lbl = $(".ff-label").value.trim();
        if (lbl) extra.label = lbl;
        if (kind === "text" && $(".ff-multi").checked) extra.multiLine = true;
        if (kind === "checkbox" && $(".ff-checked").checked) extra.checked = true;
        if (lockSel.value) extra.lock = lockSel.value;
        closePop();
        restoreDocCaret();
        insertFormField(kind, options, extra);
      });
    });
  }

  function openListFieldForm() {
    openFormFieldDialog(insertBtn, "dropdown");
  }

  async function insertPageBreak() {
    const p = caretParagraph();
    if (!p) return;
    const index = resolveParaIndex(p);
    if (index < 0) return;
    const { before, after } = textAround(p);
    if (!after) {
      await runFileEdit({ op: "pageBreak", index, mode: "after" }, { paraIndex: index + 1, offset: 0 });
    } else if (!before) {
      await runFileEdit({ op: "pageBreak", index, mode: "before" }, { paraIndex: index ? index : 1, offset: 0 });
    } else {
      // Tekst za kursorem idzie na nową stronę: formatowanie obu części z podglądu.
      // Podział w DOM tylko na chwilę (odczyt fragmentów) — zaraz scalony z powrotem,
      // bo applyDocumentEdit najpierw zapisuje do pliku akapity z podglądu w ich kolejności.
      // Zaznaczony tekst (Ctrl+Enter zastępuje zaznaczenie, jak w Wordzie) podział kasuje z DOM —
      // wraca do podglądu, a znika dopiero w op „split” (beforeRuns/afterRuns są już bez niego).
      // Inaczej migawka cofania (robiona w applyDocumentEdit, czyli PO tym kasowaniu) nie miała
      // tego tekstu i „Cofnij” go nie przywracało (chaos, ziarno 102).
      const sel = window.getSelection();
      const keep = sel?.rangeCount && !sel.getRangeAt(0).collapsed ? [...p.childNodes].map((n) => n.cloneNode(true)) : null;
      const tail = splitParagraphDomAtCaret(p);
      if (!tail) return;
      const beforeRuns = extractRunsFromPreviewParagraph(p);
      const afterRuns = extractRunsFromPreviewParagraph(tail);
      mergeParagraphDom(p, tail);
      if (keep) p.replaceChildren(...keep);
      await runFileEdit({ op: "pageBreak", index, mode: "split", beforeRuns, afterRuns }, { paraIndex: index + 1, offset: 0 });
    }
  }

  async function insertHrule() {
    const p = caretParagraph();
    if (!p) return;
    const index = resolveParaIndex(p);
    if (index < 0) return;
    await runFileEdit({ op: "hrule", index }, { paraIndex: index + 2, offset: 0 });
  }

  function insertText(text) {
    const p = caretParagraph();
    if (!p) return;
    asUndoStep("undoOpInsert", () => {
      if (text === "\u00a0") {
        // W contenteditable Chromium zamienia końcowy \u00A0 w zwykłą spację przy pisaniu kolejnej litery;
        // osobny <span> izoluje węzeł tekstowy, a odczyt fragmentów scala go z sąsiednim tekstem.
        const sel = window.getSelection();
        if (sel?.rangeCount) {
          const r = sel.getRangeAt(0);
          r.deleteContents();
          const sp = document.createElement("span");
          sp.textContent = "\u00a0";
          r.insertNode(sp);
          r.setStartAfter(sp);
          r.collapse(true);
          sel.removeAllRanges();
          sel.addRange(r);
        }
      } else if (/[\u00ad\u2011]/.test(text) || !insertPlainText(p, text)) {
        insertTextAtCaret(text);
      }
    });
    onInlineParagraphInput();
  }

  function todayText() {
    return new Date().toLocaleDateString(currentLang === "en" ? "en-GB" : "pl-PL", { day: "numeric", month: "long", year: "numeric" });
  }

  // ── okienko (menu Wstaw / wyrównanie) ─────────────────────────────────────
  let pop = null; // { el, anchor }

  function closePop(focusAnchor = false) {
    if (!pop) return;
    const { el, anchor } = pop;
    pop = null;
    document.body.classList.remove("compose-form-open");
    const hadFocus = el.contains(document.activeElement);
    if (hadFocus && document.activeElement instanceof HTMLElement) document.activeElement.blur();
    el.remove();
    anchor?.setAttribute("aria-expanded", "false");
    anchor?.classList.remove("is-on");
    if (focusAnchor) {
      if (typeof returnFocusToEditor === "function") returnFocusToEditor(anchor);
      else anchor?.focus?.();
    }
    if (typeof dwbPhoneBar !== "undefined" && dwbPhoneBar?.place) dwbPhoneBar.place();
    if (hadFocus && document.body.classList.contains("kb-open")) {
      requestAnimationFrame(() => {
        window.dwbTouch?.syncKeyboard?.();
        if (typeof dwbPhoneBar !== "undefined" && dwbPhoneBar?.place) dwbPhoneBar.place();
      });
    }
  }

  const validRect = (r) => !!(r && (r.width > 0 || r.height > 0));
  function safeTopPx() {
    const hero = document.querySelector(".hero");
    const pt = hero ? parseFloat(getComputedStyle(hero).paddingTop) || 0 : 0;
    return Math.max(8, Math.round(pt));
  }

  function placePop(el, anchor) {
    const vv = window.visualViewport;
    const viewW = vv ? vv.width : window.innerWidth;
    const viewH = vv ? vv.height : window.innerHeight;
    const isForm = el.classList.contains("compose-pop-form");
    // przycisk zniknął (obrót zmienia układ paska, dymek narysowany od nowa) albo okienko stoi przy tekście: miejsce z dokumentu
    const btnR = pop?.fixedRect ? null : anchor?.getBoundingClientRect?.();
    const raw = validRect(btnR) ? btnR : pop?.spot?.();
    let r = validRect(raw) ? raw : pop?.anchorRect;
    if (validRect(raw) && pop) pop.anchorRect = raw;
    const lane = anchor && validRect(anchor.getBoundingClientRect?.()) ? marginLane(el, anchor, viewW) : null;
    el.style.width = lane ? `${lane.width}px` : "";
    el.style.maxWidth = lane ? "none" : "";
    const w = el.offsetWidth;
    const minTop = Math.max(8, safeTopPx() + 4);
    if (!validRect(r)) {
      // kotwica schowana (np. mini-bar / zwinięte menu) — wyśrodkuj pod paskiem, zamiast (8, 6) w rogu
      const vpR = docViewportEl?.getBoundingClientRect?.();
      const top0 = vpR ? Math.max(minTop, vpR.top + 8) : Math.max(minTop, 64);
      const cx = vpR ? vpR.left + vpR.width / 2 : viewW / 2;
      r = { left: cx - w / 2, right: cx + w / 2, top: top0, bottom: top0, width: w, height: 0 };
    }
    // Formularz na wąskim ekranie (telefon): wyśrodkowany na pełnej szerokości zamiast przyklejony do kotwicy
    const left = lane
      ? lane.left
      : (isForm && viewW <= 600 ? Math.max(8, Math.round((viewW - w) / 2)) : Math.max(8, Math.min(r.left, viewW - w - 8)));
    // Pod przyciskiem, a gdy tam się nie mieści — nad nim (jak menu systemowe), żeby okienko nie
    // musiało się przewijać w ścisku (np. „Odpowiedz” w dymku nisko na ekranie laptopa).
    // Twardy niezmiennik: okienko NIGDY nie wjeżdża pod klawiaturę (top + maxHeight <= viewH - 8),
    // bo inaczej wewnętrzny scroll nie dochodzi do pól na dole (nagranie iPhone 2026-12-07).
    const prevScroll = el.scrollTop;
    const maxAvail = Math.max(120, Math.floor(viewH - minTop - 8));
    el.style.maxHeight = "none";
    const need = el.offsetHeight;
    const below = Math.floor(viewH - r.bottom - 14);
    const above = Math.floor(r.top - minTop - 6);
    let up = need > below && above > below;
    let top;
    let room;
    if (isForm && need > Math.max(below, above) && viewH < 640) {
      up = false;
      top = minTop;
      room = maxAvail;
    } else {
      room = Math.min(maxAvail, Math.max(120, up ? above : below));
      top = up
        ? Math.max(minTop, Math.floor(Math.min(r.top - 6, viewH - 8) - Math.min(need, room)))
        : Math.max(minTop, Math.floor(r.bottom + 6));
      if (!up && top + room > viewH - 8) { // nad przyciskiem dół okienka stoi już przy nim: cała wysokość „room” zrzucała je na górę ekranu
        const overflow = top + room - (viewH - 8);
        top = Math.max(minTop, top - overflow);
        room = Math.max(120, Math.floor(viewH - top - 8));
      }
    }
    el.classList.toggle("is-above", up);
    el.style.maxHeight = `${room}px`;
    el.style.left = `${Math.round(left + (vv ? vv.offsetLeft : 0))}px`;
    el.style.top = `${Math.round(top + (vv ? vv.offsetTop : 0))}px`;
    if (prevScroll) el.scrollTop = prevScroll;
  }

  // Okienko z dymka na marginesie (Odpowiedz / Edytuj) stoi w pasie dymków, nie na kartce:
  // od dymka w prawo; za wąsko — wolno wejść na prawy margines kartki, ale nie na tekst.
  // Gdy i to za mało (duże powiększenie, wąskie okno, duże litery) — null = zwykłe położenie.
  const LANE_MIN = 260, LANE_MAX = 380;
  function marginLane(el, anchor, viewW) {
    const card = anchor.closest?.(".mk-card:not(.is-compact)");
    const vpEl = card && document.getElementById("docViewport");
    if (!vpEl) return null;
    const z = parseFloat(el.style.getPropertyValue("--cc-z")) || 1;
    const textR = Math.max(0, ...[...vpEl.querySelectorAll(".docx-preview-host section.docx")].map((s) => s.getBoundingClientRect().right - (parseFloat(getComputedStyle(s).paddingRight) || 0)));
    const right = Math.min(viewW, vpEl.getBoundingClientRect().right) - 8;
    const minW = LANE_MIN * z;
    const left = Math.max(textR + 8, Math.min(card.getBoundingClientRect().left, right - minW));
    const width = Math.min(right - left, LANE_MAX * z);
    return width >= minW ? { left, width } : null;
  }

  function openPop(anchor, build, opts = {}) {
    if (askOpenForm()) return;
    const same = anchor && pop?.anchor === anchor;
    const initRect = validRect(opts.rect) ? opts.rect : (anchor && validRect(anchor.getBoundingClientRect?.()) ? anchor.getBoundingClientRect() : null);
    closePop();
    hideLinkCard(); // karty pod kursorem nie wiszą pod okienkiem
    if (typeof hideCommentCard === "function") hideCommentCard();
    if (same) return; // drugi klik w ten sam przycisk = zamknij
    const el = document.createElement("div");
    el.className = "compose-pop";
    el.setAttribute("role", "menu");
    const syncRole = () => {
      if (el.classList.contains("compose-pop-form") || el.querySelector("input, select, textarea, [contenteditable]")) {
        el.setAttribute("role", "dialog");
        const cap = el.querySelector(".compose-cap");
        if (cap && !el.getAttribute("aria-label") && !el.getAttribute("aria-labelledby")) {
          if (!cap.id) cap.id = "composePopTitle";
          el.setAttribute("aria-labelledby", cap.id);
        }
      }
    };
    const built = build(el);
    syncRole();
    // okienko budowane asynchronicznie (czyta plik, np. Układ strony) — położenie po zbudowaniu
    if (built?.then) built.then(() => {
      if (pop?.el !== el || !el.isConnected) return;
      syncRole();
      placePop(el, anchor);
      pop.start = popState(el);
      if (!el.contains(document.activeElement)) /** @type {HTMLElement | null} */ (el.querySelector("[data-autofocus]"))?.focus({ preventScroll: true });
    }).catch(() => {});
    // przyciski nie zabierają fokusu z dokumentu (kursor i klawiatura ekranowa zostają)
    el.addEventListener("mousedown", (e) => { if (/** @type {Element} */ (e.target).closest("button")) e.preventDefault(); });
    el.addEventListener("keydown", (e) => {
      const items = Array.from(el.querySelectorAll("button"));
      const i = items.indexOf(/** @type {HTMLButtonElement} */ (document.activeElement));
      const hasFields = !!el.querySelector("input, select, textarea, [contenteditable]");
      // w okienku z polami Tab krąży wewnątrz formularza, żeby fokus nie uciekł pod spód
      if (e.key === "Tab" && hasFields) {
        const focusables = Array.from(/** @type {NodeListOf<HTMLElement>} */ (el.querySelectorAll('button:not(:disabled), input:not(:disabled), select:not(:disabled), textarea:not(:disabled), [contenteditable="true"], [tabindex]:not([tabindex="-1"])')))
          .filter((node) => !node.hidden && node.offsetParent !== null);
        if (focusables.length) {
          const cur = focusables.indexOf(/** @type {HTMLElement} */ (document.activeElement));
          if (e.shiftKey && cur <= 0) { e.preventDefault(); /** @type {HTMLElement} */ (focusables[focusables.length - 1]).focus(); }
          else if (!e.shiftKey && cur === focusables.length - 1) { e.preventDefault(); /** @type {HTMLElement} */ (focusables[0]).focus(); }
        }
      }
      // pole formularza (też edytor komentarza .cf-rich) — strzałki przesuwają kursor w polu
      else if (/** @type {Element} */ (e.target).closest("input, select, textarea, [contenteditable]")) { /* pole formularza — strzałki dla pola */ }
      else if (e.key === "ArrowDown" || e.key === "ArrowRight") { e.preventDefault(); items[(i + 1) % items.length]?.focus(); }
      else if (e.key === "ArrowUp" || e.key === "ArrowLeft") { e.preventDefault(); items[(i - 1 + items.length) % items.length]?.focus(); }
      else if (e.key === "Tab") closePop();
    });
    // pole rośnie przy pisaniu — okienko nad przyciskiem nie może urosnąć w dół na przycisk
    el.addEventListener("input", () => { if (pop?.el === el) placePop(el, anchor); });
    el.addEventListener("focusin", (e) => {
      const fld = e.target instanceof Element ? e.target.closest("input, select, textarea, [contenteditable]") : null;
      if (!fld || pop?.el !== el) return;
      let left = el.scrollTop;
      const reveal = () => {
        if (pop?.el !== el || el.scrollTop !== left) return; // człowiek przewinął już sam: powrót do pola zabierał spod palca to, w co celuje
        if (el.matches(":active")) { requestAnimationFrame(reveal); return; } // przycisk myszy jeszcze wciśnięty: przesunięte pole gubiło kliknięcie
        placePop(el, anchor);
        fld.scrollIntoView?.({ block: "nearest" });
        left = el.scrollTop;
      };
      requestAnimationFrame(reveal);
      setTimeout(reveal, 280);
    });
    document.body.appendChild(el);
    pop = { el, anchor, anchorRect: initRect, fixedRect: !!validRect(opts.rect), spot: opts.spot, start: "" };
    if (el.classList.contains("compose-pop-form")) {
      document.body.classList.add("compose-form-open");
      if (typeof dwbPhoneBar !== "undefined" && dwbPhoneBar?.place) dwbPhoneBar.place();
    }
    anchor?.setAttribute("aria-expanded", "true");
    anchor?.classList.add("is-on");
    placePop(el, anchor);
    pop.start = popState(el);
    // z klawiatury (Enter/spacja na przycisku) — fokus do pierwszej pozycji
    const autofocus = /** @type {HTMLElement | null} */ (el.querySelector("[data-autofocus]"));
    if (autofocus) autofocus.focus({ preventScroll: true });
    else if (anchor && document.activeElement === anchor) el.querySelector("button")?.focus();
  }

  /**
   * @param {HTMLElement} el
   * @param {{ label: string, desc?: string, kbd?: string, icon?: string, onPick: () => any }} item
   */
  function popItem(el, { label, desc, kbd, icon, onPick }) {
    const b = document.createElement("button");
    b.type = "button";
    b.className = "compose-item";
    b.setAttribute("role", "menuitem");
    b.innerHTML = `${icon ? `<span class="compose-item-icon" aria-hidden="true">${icon}</span>` : ""}<span class="compose-item-text"><span class="compose-item-label"></span>${desc ? '<span class="compose-item-desc"></span>' : ""}</span>${kbd ? `<span class="app-menu-kbd">${kbd}</span>` : ""}`;
    b.querySelector(".compose-item-label").textContent = label;
    if (desc) b.querySelector(".compose-item-desc").textContent = desc;
    b.addEventListener("click", () => { closePop(); onPick(); });
    el.appendChild(b);
    return b;
  }

  function popCap(el, text) {
    const c = document.createElement("div");
    c.className = "compose-cap";
    c.textContent = text;
    el.appendChild(c);
  }

  const ICON = (path) => `<svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">${path}</svg>`;

  function buildInsertMenu(el) {
    el.classList.add("compose-pop-insert");
    popCap(el, t("insertGroupPage"));
    popItem(el, {
      label: t("insertPageBreak"), desc: t("insertPageBreakDesc"), kbd: "Ctrl/⌘+Enter",
      icon: ICON('<path d="M6 3v5h12V3"/><path d="M6 21v-5h12v5"/><line x1="3" y1="12" x2="6" y2="12"/><line x1="9" y1="12" x2="11" y2="12"/><line x1="13" y1="12" x2="15" y2="12"/><line x1="18" y1="12" x2="21" y2="12"/>'),
      onPick: insertPageBreak,
    });
    popItem(el, {
      label: t("hfInsert"), desc: t("hfInsertDesc"),
      icon: ICON('<rect x="4" y="3" width="16" height="18" rx="2"/><line x1="7" y1="6.5" x2="17" y2="6.5"/><line x1="7" y1="17.5" x2="12" y2="17.5"/><line x1="15" y1="17.5" x2="17" y2="17.5"/>'),
      onPick: () => openHeaderFooterForm(),
    });
    popItem(el, {
      label: t("insertHrule"), desc: t("insertHruleDesc"),
      icon: ICON('<line x1="3" y1="12" x2="21" y2="12"/>'),
      onPick: insertHrule,
    });
    popCap(el, t("insertGroupText"));
    popItem(el, {
      label: t("insertLink"), desc: t("insertLinkDesc"), kbd: "Ctrl/⌘+K",
      icon: ICON('<path d="M10 13a5 5 0 0 0 7.54.54l3-3a5 5 0 0 0-7.07-7.07l-1.72 1.71"/><path d="M14 11a5 5 0 0 0-7.54-.54l-3 3a5 5 0 0 0 7.07 7.07l1.71-1.71"/>'),
      onPick: () => openLinkForm(insertBtn),
    });
    popItem(el, {
      label: t("insertBookmark"), desc: t("insertBookmarkDesc"), kbd: "Ctrl/⌘+Shift+F5",
      icon: ICON('<path d="M19 21l-7-5-7 5V5a2 2 0 0 1 2-2h10a2 2 0 0 1 2 2z"/>'),
      onPick: () => openBookmarkForm(insertBtn),
    });
    popItem(el, {
      label: t("insertXref"), desc: t("insertXrefDesc"),
      icon: ICON('<path d="M7 7h10v10"/><path d="M7 17 17 7"/><path d="M4 20h6"/>'),
      onPick: () => openXrefForm(insertBtn),
    });
    popItem(el, {
      label: t("insertComment"), desc: t("insertCommentDesc"), kbd: "Ctrl/⌘+Alt+M",
      icon: ICON('<path d="M21 15a2 2 0 0 1-2 2H7l-4 4V5a2 2 0 0 1 2-2h14a2 2 0 0 1 2 2z"/><line x1="8" y1="9" x2="16" y2="9"/><line x1="8" y1="13" x2="13" y2="13"/>'),
      onPick: () => openCommentForm(insertBtn),
    });
    popItem(el, {
      label: t("insertFootnote"), desc: t("insertFootnoteDesc"), kbd: "Ctrl/⌘+Alt+F",
      icon: ICON('<line x1="4" y1="7" x2="15" y2="7"/><path d="M17.5 4.5v4"/><line x1="4" y1="12" x2="20" y2="12"/><line x1="4" y1="18.5" x2="11" y2="18.5"/><path d="M13 18.5h7" stroke-dasharray="1.5 1.5"/>'),
      onPick: () => insertNote("footnote"),
    });
    popItem(el, {
      label: t("insertEndnote"), desc: t("insertEndnoteDesc"), kbd: "Ctrl/⌘+Alt+D",
      icon: ICON('<line x1="4" y1="6" x2="15" y2="6"/><path d="M17.5 3.5v4"/><line x1="4" y1="11" x2="20" y2="11"/><line x1="4" y1="16" x2="20" y2="16"/><path d="M4 20.5h16"/>'),
      onPick: () => insertNote("endnote"),
    });
    popItem(el, {
      label: t("notesNumMenu"), desc: t("notesNumDesc"),
      icon: ICON('<path d="M4 6h11M4 12h11M4 18h11"/><path d="M18 5v6M17 15h3"/>'),
      onPick: () => openNotesNumberingForm(insertBtn),
    });
    popItem(el, {
      label: t("insertDate"), desc: todayText(),
      icon: ICON('<rect x="3" y="5" width="18" height="16" rx="2"/><line x1="3" y1="10" x2="21" y2="10"/><line x1="8" y1="3" x2="8" y2="7"/><line x1="16" y1="3" x2="16" y2="7"/>'),
      onPick: () => insertText(todayText()),
    });
    popItem(el, {
      label: t("insertSymbol"), desc: t("insertSymbolDesc"),
      icon: ICON('<path d="M15 4.5a4.5 4.5 0 0 0-6 0 3 3 0 0 0 1 4.6l3 1.4a3 3 0 0 1 1 4.6 4.5 4.5 0 0 1-6 0"/><path d="M9 9.5a3 3 0 0 0-1 4.6l3 1.4a3 3 0 0 1 1 4.6 4.5 4.5 0 0 1-6 0" opacity=".55"/>'),
      onPick: () => openPop(insertBtn, buildSymbolPicker),
    });
    popItem(el, {
      label: t("insertMath"), desc: t("insertMathDesc"),
      icon: ICON('<path d="M4 17l5-5-5-5"/><path d="M12 19h8"/><path d="M13 6h6l-4 7h5"/>'),
      onPick: () => openMathForm(insertBtn),
    });
    popCap(el, t("insertGroupDoc"));
    popItem(el, {
      label: t("insertTable"), desc: t("insertTableDesc"),
      icon: ICON('<rect x="3" y="4" width="18" height="16" rx="2"/><line x1="3" y1="10" x2="21" y2="10"/><line x1="3" y1="15" x2="21" y2="15"/><line x1="9" y1="4" x2="9" y2="20"/><line x1="15" y1="4" x2="15" y2="20"/>'),
      onPick: () => openPop(insertBtn, buildTablePicker),
    });
    popItem(el, {
      label: t("insertImage"), desc: t("insertImageDesc"),
      icon: ICON('<rect x="3" y="4" width="18" height="16" rx="2"/><circle cx="9" cy="10" r="2"/><path d="m21 17-5-5-8 8"/>'),
      onPick: pickImage,
    });
    popItem(el, {
      label: t("insertTextbox"), desc: t("insertTextboxDesc"),
      icon: ICON('<rect x="3" y="4" width="18" height="16" rx="1" stroke-dasharray="3 2"/><line x1="12" y1="8" x2="12" y2="16"/><line x1="9" y1="8" x2="15" y2="8"/>'),
      onPick: () => { if (typeof dwbTextbox !== "undefined") dwbTextbox.insert(); },
    });
    const hasToc = typeof composeHasToc === "function" && composeHasToc();
    popItem(el, {
      label: t(hasToc ? "tocUpdate" : "tocInsert"), desc: t(hasToc ? "tocUpdateDesc" : "tocInsertDesc"),
      icon: ICON('<line x1="4" y1="6" x2="14" y2="6"/><line x1="4" y1="11" x2="17" y2="11"/><line x1="7" y1="16" x2="17" y2="16"/><line x1="18" y1="6" x2="20" y2="6"/><line x1="19.5" y1="11" x2="20" y2="11"/><line x1="19.5" y1="16" x2="20" y2="16"/>'),
      onPick: insertToc,
    });
    buildInsertMoreGroups(el);
    popCap(el, t("insertGroupChars"));
    const grid = document.createElement("div");
    grid.className = "compose-chars";
    SPECIAL_CHARS.forEach((ch) => {
      const b = document.createElement("button");
      b.type = "button";
      b.className = "compose-char";
      b.textContent = ch;
      b.setAttribute("aria-label", ch);
      b.addEventListener("click", () => { closePop(); insertText(ch); });
      grid.appendChild(b);
    });
    el.appendChild(grid);
  }

  function buildListMenu(el) {
    el.classList.add("compose-pop-list");
    popItem(el, {
      label: t("listBullet"), desc: "• • •",
      icon: ICON('<line x1="9" y1="6" x2="20" y2="6"/><line x1="9" y1="12" x2="20" y2="12"/><line x1="9" y1="18" x2="20" y2="18"/><circle cx="4.5" cy="6" r="1" fill="currentColor"/><circle cx="4.5" cy="12" r="1" fill="currentColor"/><circle cx="4.5" cy="18" r="1" fill="currentColor"/>'),
      onPick: () => applyList("bullet"),
    }).dataset.listBasic = "1";
    popItem(el, {
      label: t("listNumber"), desc: "1. 2. 3.",
      icon: ICON('<line x1="10" y1="6" x2="21" y2="6"/><line x1="10" y1="12" x2="21" y2="12"/><line x1="10" y1="18" x2="21" y2="18"/><path d="M4 6h1v4"/><path d="M4 10h2"/><path d="M6 18H4c0-1 2-2 2-3s-1-1.5-2-1"/>'),
      onPick: () => applyList("number"),
    }).dataset.listBasic = "1";
    const p = activeParagraph() || lastP;
    const inList = !!p && isListParagraph(p);
    // biblioteka formatów (jak strzałka przy numeracji / punktorach w Wordzie): przy kursorze w liście —
    // zmienia całą listę, inaczej zaczyna nową w tym formacie
    const chips = (cap, items) => {
      popCap(el, t(cap));
      const g = document.createElement("div");
      g.className = "list-chips";
      g.setAttribute("role", "group");
      g.setAttribute("aria-label", t(cap));
      items.forEach(([label, kind, variant, aria]) => {
        const b = document.createElement("button");
        b.type = "button";
        b.className = "list-chip";
        b.textContent = label;
        b.setAttribute("aria-label", aria ? t(aria) : label);
        b.addEventListener("click", () => { closePop(); applyListFormat(kind, variant); });
        g.appendChild(b);
      });
      el.appendChild(g);
    };
    chips("listFormats", [
      ["1.", "number", null], ["1)", "number", { fmt: "decimal", punct: ")" }], ["a)", "number", { fmt: "lowerLetter", punct: ")" }],
      ["a.", "number", { fmt: "lowerLetter", punct: "." }], ["A.", "number", { fmt: "upperLetter", punct: "." }],
      ["i.", "number", { fmt: "lowerRoman", punct: "." }], ["I.", "number", { fmt: "upperRoman", punct: "." }],
      ["1.1.1", "number", { legal: true }, "listLegal"],
    ]);
    chips("listBullets", [["•", "bullet", null], ["○", "bullet", { char: "○" }], ["■", "bullet", { char: "■" }], ["➢", "bullet", { char: "➢" }], ["✓", "bullet", { char: "✓" }], ["–", "bullet", { char: "–" }]]);
    if (inList) {
      popItem(el, { label: t("listNone"), icon: ICON('<line x1="5" y1="12" x2="19" y2="12"/>'), onPick: () => applyList("none", false) });
      if (p.hasAttribute("data-dwb-num") || p.classList.contains("docx-list-numbered-fixed")) { // numerowana (numer liczy list-numbering.js)
        popItem(el, { label: t("listRestart"), icon: ICON('<path d="M3 12a9 9 0 1 0 3-6.7L3 8"/><polyline points="3 3 3 8 8 8"/>'), onPick: () => listNumbering("listRestart") });
        popItem(el, { label: t("listContinue"), icon: ICON('<polyline points="13 7 18 12 13 17"/><line x1="4" y1="12" x2="18" y2="12"/>'), onPick: () => listNumbering("listContinue") });
      }
      popCap(el, t("listLevel"));
      const row = document.createElement("div");
      row.className = "compose-row";
      [["listOutdent", -1, '<polyline points="11 17 6 12 11 7"/><line x1="18" y1="12" x2="6" y2="12"/>'], ["listIndent", 1, '<polyline points="13 7 18 12 13 17"/><line x1="6" y1="12" x2="18" y2="12"/>']].forEach(([key, delta, svg]) => {
        const b = document.createElement("button");
        b.type = "button";
        b.className = "btn compose-row-btn";
        b.innerHTML = `${ICON(svg)}<span></span>`;
        b.querySelector("span").textContent = t(key);
        b.addEventListener("click", () => { closePop(); changeListLevel(delta); });
        row.appendChild(b);
      });
      el.appendChild(row);
    }
  }

  function buildInsertMoreGroups(el) {
    const menuAnchor = pop?.anchor || insertBtn;
    popCap(el, t("insertGroupForm"));
    const grid = document.createElement("div");
    grid.className = "compose-grid2";
    /** @type {[string, string, () => any][]} */ ([
      ["formInsertText", '<rect x="3" y="7" width="18" height="10" rx="2"/><line x1="7" y1="12" x2="12" y2="12"/>', () => insertFormField("text")],
      ["formInsertList", '<rect x="3" y="7" width="18" height="10" rx="2"/><polyline points="14 11 16 13 18 11"/>', openListFieldForm],
      ["formInsertDate", '<rect x="3" y="5" width="18" height="16" rx="2"/><line x1="3" y1="10" x2="21" y2="10"/><line x1="8" y1="3" x2="8" y2="7"/><line x1="16" y1="3" x2="16" y2="7"/>', () => insertFormField("date")],
      ["formInsertCheck", '<rect x="5" y="5" width="14" height="14" rx="2"/><polyline points="8.5 12 11 14.5 15.5 9.5"/>', () => insertFormField("checkbox")],
    ]).forEach(([key, svg, fn]) => {
      const b = document.createElement("button");
      b.type = "button";
      b.className = "compose-item compose-item-sm";
      b.setAttribute("role", "menuitem");
      b.innerHTML = `<span class="compose-item-icon" aria-hidden="true">${ICON(svg)}</span><span class="compose-item-label"></span>`;
      b.querySelector(".compose-item-label").textContent = t(key);
      b.addEventListener("click", () => { closePop(); fn(); });
      grid.appendChild(b);
    });
    el.appendChild(grid);
    popItem(el, {
      label: t("formCustomMore"), desc: t("formCustomDesc"),
      icon: ICON('<rect x="3" y="5" width="18" height="14" rx="2"/><path d="M7 9h10M7 13h6"/>'),
      onPick: () => openFormFieldDialog(menuAnchor, "text"),
    });
  }

  function buildAlignMenu(el) {
    el.classList.add("compose-pop-align");
    const current = currentAlign();
    Object.keys(ALIGN_ICONS).forEach((key) => {
      const b = document.createElement("button");
      b.type = "button";
      b.className = "tb-btn compose-align";
      b.setAttribute("role", "menuitemradio");
      b.setAttribute("aria-checked", String(key === current));
      b.classList.toggle("is-on", key === current);
      b.setAttribute("aria-label", t(ALIGN_KEYS[key]));
      b.dataset.hint = "";
      b.dataset.hintPl = I18N.pl[ALIGN_KEYS[key]];
      b.dataset.hintEn = I18N.en[ALIGN_KEYS[key]];
      b.dataset.hintDelay = "0.4";
      b.innerHTML = alignSvg(key);
      b.addEventListener("click", () => { closePop(); applyAlign(key); });
      el.appendChild(b);
    });
  }

  // ── link: okienko „Link” i karta linku pod kursorem ───────────────────────
  const LINK_OK_RE = /^(https?:|mailto:|tel:)/i;

  // Przesunięcie w tekście akapitu (jak w pliku: łamanie wiersza = 1 znak).
  function textOffset(p, node, offset) {
    const r = document.createRange();
    r.selectNodeContents(p);
    try { r.setEnd(node, offset); } catch (_) { return 0; }
    const div = document.createElement("div");
    div.appendChild(r.cloneContents());
    return previewRunsToPlainText(extractRunsFromPreviewParagraph(div)).length;
  }

  function linkAtCaret() {
    const sel = window.getSelection();
    if (!sel?.rangeCount) return null;
    const node = sel.getRangeAt(0).startContainer;
    const a = /** @type {Element | null} */ (node.nodeType === 1 ? node : node.parentElement)?.closest?.("a[href]");
    return a && !a.classList.contains("doc-xref") && a.closest(".docx-editable-p") ? a : null;
  }

  function linkContext() {
    const p = caretParagraph();
    if (!p) return null;
    const index = resolveParaIndex(p);
    if (index < 0) {
      if (p.dataset.noteKey) toast(t("bodyOnlyAction"), "info");
      return null;
    }
    const a = linkAtCaret();
    if (a && p.contains(a)) {
      const r = document.createRange();
      r.selectNodeContents(a);
      return { p, index, a, start: textOffset(p, r.startContainer, r.startOffset), end: textOffset(p, r.endContainer, r.endOffset), text: a.textContent || "", link: /** @type {HTMLElement} */ (a).dataset.dwbLink || a.getAttribute("href") || "" };
    }
    // fokus na polu formularza (Tab przez pola) — akapit jest, zaznaczenia w tekście nie ma
    const sel = window.getSelection();
    if (!sel?.rangeCount) return null;
    const range = sel.getRangeAt(0);
    const start = textOffset(p, range.startContainer, range.startOffset);
    const end = p.contains(range.endContainer) ? textOffset(p, range.endContainer, range.endOffset) : previewRunsToPlainText(extractRunsFromPreviewParagraph(p)).length;
    return { p, index, a: null, start, end, text: p.contains(range.endContainer) ? range.toString() : "", link: "" };
  }

  function linkHeadings() {
    const s = documentStructure || (docCanvasEl ? analyzeDocumentDom(docCanvasEl) : null);
    return (s?.headings || []).filter((h) => h.source !== "guess" && Number.isFinite(h.paraIndex))
      .map((h) => ({ ...h, key: `h:${h.paraIndex}`, group: "linkGroupHeadings" }));
  }

  // Obrazy jako cele linku „W dokumencie” (Word: Link → Miejsce w tym dokumencie → zakładka przy
  // rysunku; odsyłacz do rysunku). Każdy obraz osobno (kilka w akapicie, obraz za podziałem strony —
  // docImageTargets); zakładka staje tuż przed TYM obrazem — klik w link skacze do obrazu, a najechanie
  // pokazuje jego podgląd bez skoku (doc-links.js). U nas lista ma miniatury (Word — same nazwy).
  function linkImages() {
    return docImageTargets(host()).map((x, i) => ({
      paraIndex: x.paraIndex, nth: x.nth, key: `i:${x.paraIndex}:${x.nth}`, image: true, group: "linkGroupImages", img: x.img,
      label: docImageLabel(x.part, i + 1, x.img, x.count),
    }));
  }

  // „#zakładka” → klucz miejsca na liście: „top”, obraz „i:akapit:który”, widoczna zakładka
  // „b:nazwa”, nagłówek „h:akapit” — żeby „Zmień link” pokazał wybrany cel
  function linkTargetKey(link, bookmarks = []) {
    if (!link.startsWith("#")) return "";
    const id = link.slice(1);
    if (id === "_top") return "top";
    const hit = linkTargetImage(id);
    if (hit) {
      const x = docImageTargets(host()).find((it) => it.img === hit.img);
      if (x) return `i:${x.paraIndex}:${x.nth}`;
    }
    if (bookmarks.some((b) => b.name === id && !b.hidden)) return `b:${id}`;
    const p = linkTargetEl(id)?.closest?.("p");
    const i = p ? resolveParaIndex(p) : -1;
    return i >= 0 ? `h:${i}` : "";
  }

  const EMAIL_RE = /^[^\s@<>()",;:]+@[^\s@<>()",;:]+\.[^\s@<>()",;:]{2,}$/;
  function normalizeUrl(v) {
    const s = String(v || "").trim();
    if (!s) return "";
    if (LINK_OK_RE.test(s)) return s;
    if (EMAIL_RE.test(s)) return `mailto:${s}`;
    if (/^www\./i.test(s) || /^[\w-]+(\.[\w-]+)+(:\d+)?([/?#].*)?$/.test(s)) return `https://${s}`;
    return "";
  }
  // mailto:adres?subject=… → { address, subject } (Word: zakładka „Adres e-mail”: adres + temat)
  function parseMailto(href) {
    const m = /^mailto:([^?]*)(?:\?(.*))?$/i.exec(href || "");
    if (!m) return null;
    let subject = "";
    try { subject = new URLSearchParams(m[2] || "").get("subject") || ""; } catch (_) { /* zostaje pusty */ }
    let address = m[1];
    try { address = decodeURIComponent(address); } catch (_) { /* surowy */ }
    return { address, subject };
  }

  function linkShownTarget(link) {
    if (link.startsWith("#")) {
      if (link === "#_top") return t("linkToPlace", { label: t("linkTop") });
      const hit = linkTargetImage(link.slice(1));
      const label = (hit ? linkTargetImageLabel(hit) : (linkTargetEl(link.slice(1))?.closest?.("p")?.textContent || "")).replace(/\s+/g, " ").trim().slice(0, 50);
      return label ? t("linkToPlace", { label }) : t("linkTabDoc");
    }
    const href = link.startsWith("rel:") ? (docLinkHrefs.get(link) || "") : link;
    return href.replace(/^mailto:/i, "");
  }

  // Ostatnio używane adresy (Word: „Ostatnio używane pliki/strony”) — podpowiedzi pola adresu.
  const RECENT_LINKS_KEY = "dwb.recentLinks";
  function recentLinks() {
    try { return JSON.parse(localStorage.getItem(RECENT_LINKS_KEY) || "[]").filter((x) => typeof x === "string"); } catch (_) { return []; }
  }
  function rememberLink(href) {
    if (!/^https?:/i.test(href) || dwbPass.lock()) return; // adresy z dokumentu z hasłem nie zostają na urządzeniu
    try { localStorage.setItem(RECENT_LINKS_KEY, JSON.stringify([href, ...recentLinks().filter((x) => x !== href)].slice(0, 12))); } catch (_) { /* bez pamięci */ }
  }
  const foldText = (s) => String(s || "").normalize("NFD").replace(/\p{M}/gu, "").toLowerCase();

  // Gdzie teraz stoi tekst, którego dotyczy okienko (po obrocie kartka bywa narysowana od nowa)
  function textSpot({ index, start, end }) {
    const p = collectPreviewParagraphElements(host())[index];
    if (!p) return null;
    const r = end > start ? formDomRange(p, start, end)?.getBoundingClientRect() : null;
    return validRect(r) ? r : p.getBoundingClientRect();
  }

  // Okienko „Link” (Ctrl/⌘+K) — jak „Wstaw hiperłącze” w Wordzie: tekst do wyświetlenia, rodzaj
  // celu (strona WWW / to miejsce w dokumencie / adres e-mail z tematem), etykietka ekranowa.
  // Miejsca w dokumencie: Początek dokumentu, Nagłówki, Zakładki (jak Word) + u nas Obrazy
  // z miniaturami i szukanie po nazwie (↑ ↓ wybiera, Enter wstawia, dwuklik = wstaw).
  function openLinkForm(anchor) {
    if (readOnlyMode) return;
    const ctx = linkContext();
    if (!ctx || askOpenForm()) return;
    if (anchor && anchor !== insertBtn && pop?.anchor === anchor) { closePop(); return; } // drugi klik w ten sam przycisk = zamknij (insertBtn = skrót albo menu, nie klik)
    hideLinkCard();
    closePop();
    openPop(anchor || insertBtn, (el) => {
      el.classList.add("compose-pop-form", "compose-pop-link");
      el.setAttribute("role", "dialog");
      el.setAttribute("aria-label", t(ctx.a ? "linkTitleEdit" : "linkTitle"));
      // zakładki z pamięci (od razu); po zmianie pliku — dociągane i lista odświeża się sama
      let bookmarks = docBookmarksNow() || [];
      const buildPlaces = () => [
        { key: "top", group: "linkGroupTop", label: t("linkTop") },
        ...linkHeadings(),
        ...bookmarks.filter((b) => !b.hidden).map((b) => ({ key: `b:${b.name}`, group: "linkGroupBookmarks", label: b.name, sub: b.text, bookmark: b.name })),
        ...linkImages(),
      ];
      let places = buildPlaces();
      const curHref = ctx.link.startsWith("rel:") ? (docLinkHrefs.get(ctx.link) || "") : ctx.link;
      const mail = parseMailto(curHref);
      // nowy link na zaznaczonym adresie / e-mailu — od razu w polu (Word robi to samo)
      const selText = ctx.text.trim();
      let mode = ctx.link.startsWith("#") ? "doc" : mail ? "mail" : "web";
      if (!ctx.link && EMAIL_RE.test(selText)) mode = "mail";
      let selKey = linkTargetKey(ctx.link, bookmarks);
      el.innerHTML = `
        <div class="compose-cap"></div>
        <label class="compose-field"><span></span><input type="text" class="lf-text" autocomplete="off"></label>
        <div class="seg lf-mode" role="group">
          <button type="button" data-mode="web"></button><button type="button" data-mode="doc"></button><button type="button" data-mode="mail"></button>
        </div>
        <label class="compose-field lf-web"><span></span><input type="url" class="lf-url" inputmode="url" autocomplete="off" autocapitalize="off" spellcheck="false" enterkeyhint="done" list="lf-recent"><datalist id="lf-recent"></datalist></label>
        <div class="lf-doc">
          <input type="search" class="lf-find" autocomplete="off" spellcheck="false" enterkeyhint="done">
          <div class="lf-places" role="listbox"></div>
        </div>
        <label class="compose-field lf-mail"><span></span><input type="email" class="lf-addr" inputmode="email" autocomplete="off" autocapitalize="off" spellcheck="false"></label>
        <label class="compose-field lf-mail"><span></span><input type="text" class="lf-subject" autocomplete="off"></label>
        <button type="button" class="lf-tip-toggle"></button>
        <label class="compose-field lf-tip" hidden><span></span><input type="text" class="lf-tip-in" maxlength="255" autocomplete="off"></label>
        <div class="compose-actions">
          <button type="button" class="btn lf-remove" hidden></button>
          <span class="compose-actions-gap"></span>
          <button type="button" class="btn lf-cancel"></button>
          <button type="button" class="btn primary lf-ok"></button>
        </div>`;
      el.querySelector(".compose-cap").textContent = t(ctx.a ? "linkTitleEdit" : "linkTitle");
      const lbl = (sel, key) => { el.querySelector(sel).closest(".compose-field").querySelector("span").textContent = t(key); };
      lbl(".lf-text", "linkText");
      lbl(".lf-url", "linkAddress");
      lbl(".lf-addr", "linkMailAddress");
      lbl(".lf-subject", "linkMailSubject");
      lbl(".lf-tip-in", "linkTip");
      const textIn = el.querySelector(".lf-text");
      const urlIn = el.querySelector(".lf-url");
      const addrIn = el.querySelector(".lf-addr");
      const subjIn = el.querySelector(".lf-subject");
      const tipIn = el.querySelector(".lf-tip-in");
      const findIn = el.querySelector(".lf-find");
      const list = el.querySelector(".lf-places");
      textIn.value = ctx.text;
      textIn.placeholder = t("linkTextPlaceholder");
      urlIn.placeholder = t("linkUrlPlaceholder");
      addrIn.placeholder = t("linkMailPlaceholder");
      findIn.placeholder = t("linkFindPlace");
      findIn.setAttribute("aria-label", t("linkFindPlace"));
      if (mode === "web") urlIn.value = curHref || (normalizeUrl(selText) && !EMAIL_RE.test(selText) ? selText : "");
      if (mail) { addrIn.value = mail.address; subjIn.value = mail.subject; } else if (mode === "mail") addrIn.value = selText;
      const startUrl = urlIn.value;
      // podpowiedzi adresu: ostatnio używane + adresy już obecne w dokumencie
      const dl = el.querySelector("#lf-recent");
      const inDoc = [...docLinkHrefs.values()].filter((h) => /^https?:/i.test(h));
      [...new Set([...recentLinks(), ...inDoc])].slice(0, 20).forEach((h) => { const o = document.createElement("option"); o.value = h; dl.appendChild(o); });
      // etykietka ekranowa: zwinięta, jak przycisk „Etykietka ekranowa…” w Wordzie
      const tipToggle = el.querySelector(".lf-tip-toggle");
      const tipBox = el.querySelector(".lf-tip");
      tipIn.value = /** @type {HTMLElement | null} */ (ctx.a)?.dataset.dwbTip || "";
      tipIn.placeholder = t("linkTipPlaceholder");
      tipToggle.textContent = t("linkTipToggle");
      const showTip = () => { tipBox.hidden = false; tipToggle.hidden = true; };
      if (tipIn.value) showTip();
      tipToggle.addEventListener("click", () => { showTip(); tipIn.focus(); });

      // ── lista miejsc ──
      const renderPlaces = () => {
        const q = foldText(findIn.value.trim());
        list.replaceChildren();
        let shown = 0;
        let group = "";
        places.forEach((pl) => {
          if (q && !foldText(`${pl.label} ${pl.sub || ""}`).includes(q)) return;
          if (pl.group !== group) {
            group = pl.group;
            const g = document.createElement("div");
            g.className = "lf-group";
            g.setAttribute("role", "presentation");
            g.textContent = t(group);
            list.appendChild(g);
          }
          const b = document.createElement("button");
          b.type = "button";
          b.className = "lf-place";
          b.setAttribute("role", "option");
          b.dataset.key = pl.key;
          b.setAttribute("aria-selected", String(pl.key === selKey));
          b.classList.toggle("is-on", pl.key === selKey);
          if (pl.level > 1) b.style.paddingLeft = `${8 + (pl.level - 1) * 14}px`;
          if (pl.img) {
            const th = document.createElement("img");
            th.className = "lf-thumb";
            th.alt = "";
            th.src = pl.img.currentSrc || pl.img.src;
            b.appendChild(th);
          }
          const tx = document.createElement("span");
          tx.className = "lf-place-text";
          const main = document.createElement("span");
          main.className = "lf-place-label";
          main.textContent = pl.label.slice(0, 90);
          tx.appendChild(main);
          if (pl.sub) {
            const sub = document.createElement("span");
            sub.className = "lf-place-sub";
            sub.textContent = pl.sub.slice(0, 80);
            tx.appendChild(sub);
          }
          b.appendChild(tx);
          b.addEventListener("click", () => pick(pl.key));
          b.addEventListener("dblclick", () => { pick(pl.key); submit(); });
          list.appendChild(b);
          shown++;
        });
        if (!shown) {
          const none = document.createElement("p");
          none.className = "compose-note lf-empty";
          none.textContent = t("linkFindNone");
          list.appendChild(none);
        }
      };
      const pick = (key, scroll = false) => {
        selKey = key;
        list.querySelectorAll(".lf-place").forEach((b) => {
          const on = b.dataset.key === key;
          b.classList.toggle("is-on", on);
          b.setAttribute("aria-selected", String(on));
          if (on && scroll) b.scrollIntoView({ block: "nearest" });
        });
      };
      findIn.addEventListener("input", () => {
        renderPlaces();
        // jedno trafienie albo wybrany poza wynikami → pierwszy widoczny
        const vis = [...list.querySelectorAll(".lf-place")];
        if (vis.length && !vis.some((b) => b.dataset.key === selKey)) pick(vis[0].dataset.key);
      });
      findIn.addEventListener("keydown", (e) => {
        if (e.key !== "ArrowDown" && e.key !== "ArrowUp") return;
        e.preventDefault();
        const vis = [...list.querySelectorAll(".lf-place")];
        if (!vis.length) return;
        const i = vis.findIndex((b) => b.dataset.key === selKey);
        const next = e.key === "ArrowDown" ? Math.min(vis.length - 1, i + 1) : Math.max(0, i < 0 ? 0 : i - 1);
        pick(vis[next].dataset.key, true);
      });
      renderPlaces();
      if (!docBookmarksNow()) {
        docBookmarksFresh().then((list) => {
          if (pop?.el !== el) return;
          bookmarks = list;
          places = buildPlaces();
          if (!selKey || selKey.startsWith("h:")) selKey = linkTargetKey(ctx.link, bookmarks) || selKey;
          renderPlaces();
        });
      }

      const btns = el.querySelectorAll(".lf-mode button");
      ["linkTabWeb", "linkTabDocShort", "linkTabMail"].forEach((k, i) => { btns[i].textContent = t(k); });
      const setMode = (m) => {
        mode = m;
        btns.forEach((b) => {
          const on = b.dataset.mode === m;
          b.classList.toggle("is-on", on);
          b.setAttribute("aria-pressed", String(on));
        });
        el.querySelector(".lf-web").hidden = m !== "web";
        el.querySelector(".lf-doc").hidden = m !== "doc";
        el.querySelectorAll(".lf-mail").forEach((x) => { x.hidden = m !== "mail"; });
        if (m === "doc") list.querySelector(".lf-place.is-on")?.scrollIntoView({ block: "nearest" });
      };
      btns.forEach((b) => b.addEventListener("click", () => {
        setMode(b.dataset.mode);
        if (b.dataset.mode !== "doc" || !matchMedia("(pointer: coarse)").matches) ({ web: urlIn, doc: findIn, mail: addrIn })[b.dataset.mode].focus();
      }));
      setMode(mode);
      // dotyk: lista miejsc bez klawiatury ekranowej (zasłoniłaby listę) — szukanie po stuknięciu
      if (mode !== "doc" || !matchMedia("(pointer: coarse)").matches) ({ web: urlIn, doc: findIn, mail: addrIn })[mode].dataset.autofocus = "1";
      const removeBtn = el.querySelector(".lf-remove");
      removeBtn.textContent = t("linkRemove");
      removeBtn.hidden = !ctx.a;
      removeBtn.addEventListener("click", () => { closePop(); removeLink(ctx); });
      el.querySelector(".lf-cancel").textContent = t("linkCancel");
      el.querySelector(".lf-cancel").addEventListener("click", () => closePop());
      const ok = el.querySelector(".lf-ok");
      ok.textContent = ctx.a ? t("linkSave") : t("linkInsert");
      const submit = () => {
        const edit = { op: "link", index: ctx.index, start: ctx.start, end: ctx.end, tooltip: tipIn.value.trim() };
        let label = "";
        if (mode === "doc") {
          const pl = places.find((x) => x.key === selKey);
          if (!pl) { toast(t("linkPickPlace"), "info"); findIn.focus(); return; }
          if (pl.key === "top") edit.anchor = "_top";
          else if (pl.bookmark) edit.anchor = pl.bookmark;
          else {
            edit.targetIndex = pl.paraIndex;
            if (pl.image) edit.targetImage = pl.nth;
          }
          label = pl.label;
        } else if (mode === "mail") {
          const addr = addrIn.value.trim().replace(/^mailto:/i, "");
          if (!EMAIL_RE.test(addr)) { toast(t("linkBadMail"), "warning"); addrIn.focus(); return; }
          const subject = subjIn.value.trim();
          edit.href = `mailto:${addr}${subject ? `?subject=${encodeURIComponent(subject)}` : ""}`;
          label = addr;
        } else {
          // ten sam adres co był — to samo powiązanie w pliku (bez nowego wpisu w relacjach)
          if (ctx.link.startsWith("rel:") && urlIn.value.trim() === startUrl.trim() && startUrl) edit.ref = ctx.link;
          else {
            const href = normalizeUrl(urlIn.value);
            if (!href) { toast(t("linkBadUrl"), "warning"); urlIn.focus(); return; }
            edit.href = href;
            rememberLink(href);
          }
          label = urlIn.value.trim();
        }
        let text = textIn.value;
        if (!text.trim()) text = ctx.text || label;
        if (text !== ctx.text) edit.text = text;
        closePop();
        runFileEdit(edit, { paraIndex: ctx.index, offset: ctx.start + text.length });
      };
      ok.addEventListener("click", submit);
      el.addEventListener("keydown", (e) => {
        if (e.key === "Enter" && e.target.closest("input")) { e.preventDefault(); submit(); }
      });
    }, { spot: () => textSpot(ctx) });
  }

  // ── zakładki: okienko „Zakładka” (Word: Wstaw → Zakładka, Ctrl+Shift+F5) ─────
  // Nazwa (litera na początku, litery/cyfry/„_”, do 40 znaków), lista zakładek sortowana wg nazwy
  // albo położenia, „Ukryte zakładki” (_Toc, _Ref… Worda), Dodaj / Usuń / Przejdź do. Dodaj z nazwą,
  // która już jest = przeniesienie zakładki (jak w Wordzie). U nas dodatkowo: nazwa podpowiadana
  // z zaznaczonego tekstu, objęty tekst przy każdej zakładce i ostrzeżenie przed usunięciem
  // zakładki, do której prowadzą linki (Word usuwa bez słowa — linki przestają działać).
  const BOOKMARK_RE = /^[\p{L}][\p{L}\p{N}_]{0,39}$/u;
  function bookmarkNameFrom(text) {
    const s = String(text || "").trim().replace(/\s+/g, "_").replace(/[^\p{L}\p{N}_]/gu, "").replace(/^[^\p{L}]+/u, "");
    return s.slice(0, 40);
  }
  // Zaznaczenie (albo kursor) jako { from, to } w akapitach pliku; whole = któryś akapit tylko do
  // odczytu → zakładka obejmie całe akapity (zapis nie przepisuje akapitu z polem, zmianami itp.).
  function bookmarkRange() {
    const p = caretParagraph();
    if (!p) return null;
    const sel = window.getSelection();
    const range = sel?.rangeCount ? sel.getRangeAt(0) : null;
    const paraOf = (node) => (node?.nodeType === 1 ? node : node?.parentElement)?.closest?.("p");
    let pA = range && paraOf(range.startContainer);
    let pB = range && paraOf(range.endContainer);
    if (!pA || !docCanvasEl.contains(pA)) pA = p;
    if (!pB || !docCanvasEl.contains(pB)) pB = pA;
    const iA = resolveParaIndex(pA);
    const iB = resolveParaIndex(pB);
    if (iA < 0 || iB < 0) return null;
    const whole = !pA.classList.contains("docx-editable-p") || !pB.classList.contains("docx-editable-p");
    const oA = range && pA.contains(range.startContainer) ? textOffset(pA, range.startContainer, range.startOffset) : 0;
    const oB = range && pB.contains(range.endContainer) ? textOffset(pB, range.endContainer, range.endOffset) : oA;
    return { from: { index: iA, offset: whole ? 0 : oA }, to: { index: iB, offset: whole ? 0 : oB }, whole, text: range && !range.collapsed ? range.toString() : "", caret: { paraIndex: iB, offset: oB } };
  }

  function openBookmarkForm(anchor, opts = {}) {
    if (readOnlyMode) return;
    const where = bookmarkRange();
    if (!where || askOpenForm()) return;
    if (anchor && anchor !== insertBtn && pop?.anchor === anchor) { closePop(); return; } // drugi klik w ten sam przycisk = zamknij (insertBtn = skrót albo menu, nie klik)
    hideLinkCard();
    closePop();
    openPop(anchor || insertBtn, (el) => {
      el.classList.add("compose-pop-form", "compose-pop-link", "compose-pop-bm");
      el.setAttribute("role", "dialog");
      el.setAttribute("aria-label", t("bmTitle"));
      let all = docBookmarksNow() || [];
      let sort = opts.sort || "name";
      let showHidden = !!opts.hidden;
      let selName = opts.select || "";
      let armedDelete = "";
      el.innerHTML = `
        <div class="compose-cap"></div>
        <label class="compose-field"><span></span><input type="text" class="bm-name" autocomplete="off" autocapitalize="off" spellcheck="false" maxlength="40" enterkeyhint="done"></label>
        <p class="compose-note bm-name-msg" hidden></p>
        <div class="lf-places bm-list" role="listbox"></div>
        <div class="bm-row">
          <span class="bm-sort-lbl"></span>
          <div class="seg bm-sort" role="group"><button type="button" data-sort="name"></button><button type="button" data-sort="pos"></button></div>
          <label><input type="checkbox" class="bm-hidden"><span></span></label>
        </div>
        <p class="bm-info" aria-live="polite"></p>
        <div class="compose-actions">
          <button type="button" class="btn bm-delete"></button>
          <button type="button" class="btn bm-go"></button>
          <span class="compose-actions-gap"></span>
          <button type="button" class="btn bm-close"></button>
          <button type="button" class="btn primary bm-add"></button>
        </div>`;
      el.querySelector(".compose-cap").textContent = t("bmTitle");
      el.querySelector(".compose-field > span").textContent = t("bmName");
      const nameIn = el.querySelector(".bm-name");
      const msg = el.querySelector(".bm-name-msg");
      const list = el.querySelector(".bm-list");
      const info = el.querySelector(".bm-info");
      const addBtn = el.querySelector(".bm-add");
      const delBtn = el.querySelector(".bm-delete");
      const goBtn = el.querySelector(".bm-go");
      el.querySelector(".bm-sort-lbl").textContent = t("bmSortBy");
      const sortBtns = el.querySelectorAll(".bm-sort button");
      sortBtns[0].textContent = t("bmSortName");
      sortBtns[1].textContent = t("bmSortPos");
      el.querySelector(".bm-hidden").checked = showHidden;
      el.querySelector(".bm-hidden + span").textContent = t("bmHidden");
      addBtn.textContent = t("bmAdd");
      delBtn.textContent = t("bmDelete");
      goBtn.textContent = t("bmGo");
      el.querySelector(".bm-close").textContent = t("bmClose");
      nameIn.placeholder = t("bmNamePlaceholder");
      nameIn.value = selName || bookmarkNameFrom(where.text);
      // zmianą jest tylko nowa nazwa: wybór z listy służy do przejścia albo usunięcia
      const firstName = nameIn.value;
      el.dwbState = () => { const n = nameIn.value.trim(); return !n || all.some((b) => b.name === n) ? firstName : n; };

      const visible = () => {
        const xs = all.filter((b) => showHidden || !b.hidden);
        return sort === "name" ? [...xs].sort((a, b) => a.name.localeCompare(b.name, undefined, { sensitivity: "base" })) : xs;
      };
      const render = () => {
        list.replaceChildren();
        sortBtns.forEach((b) => { const on = b.dataset.sort === sort; b.classList.toggle("is-on", on); b.setAttribute("aria-pressed", String(on)); });
        const xs = visible();
        xs.forEach((bm) => {
          const b = document.createElement("button");
          b.type = "button";
          b.className = "lf-place";
          b.setAttribute("role", "option");
          b.dataset.name = bm.name;
          const on = bm.name === selName;
          b.classList.toggle("is-on", on);
          b.setAttribute("aria-selected", String(on));
          const tx = document.createElement("span");
          tx.className = "lf-place-text";
          const main = document.createElement("span");
          main.className = "lf-place-label";
          main.textContent = bm.name;
          tx.appendChild(main);
          const sub = document.createElement("span");
          sub.className = "lf-place-sub";
          sub.textContent = [bm.text ? `„${bm.text.slice(0, 60)}”` : t("bmEmptySpot"), bm.links ? t("bmLinksN", { n: bm.links }) : ""].filter(Boolean).join(" · ");
          tx.appendChild(sub);
          b.appendChild(tx);
          b.addEventListener("click", () => { selName = bm.name; nameIn.value = bm.name; armedDelete = ""; refresh(); });
          b.addEventListener("dblclick", () => { selName = bm.name; go(); });
          list.appendChild(b);
        });
        if (!xs.length) {
          const none = document.createElement("p");
          none.className = "compose-note lf-empty";
          none.textContent = t(all.length ? "bmNoneVisible" : "bmNone");
          list.appendChild(none);
        }
      };
      const refresh = () => {
        const name = nameIn.value.trim();
        const valid = BOOKMARK_RE.test(name);
        const exists = all.find((b) => b.name === name);
        selName = exists ? name : ""; // jak w Wordzie: wpisana nazwa = wybór na liście
        msg.hidden = !name || valid;
        msg.className = "compose-note bm-name-msg bm-name-err";
        msg.textContent = name && !valid ? t(/\s/.test(name) ? "bmNameSpaces" : /^[^\p{L}]/u.test(name) ? "bmNameLetter" : name.length > 40 ? "bmNameLong" : "bmNameChars") : "";
        addBtn.disabled = !valid;
        addBtn.textContent = exists ? t("bmMove") : t("bmAdd");
        const cur = all.find((b) => b.name === selName);
        delBtn.disabled = !cur;
        goBtn.disabled = !cur;
        info.classList.toggle("is-warn", !!armedDelete);
        info.textContent = armedDelete ? t("bmDeleteWarn", { n: cur?.links || 0 })
          : exists ? t("bmExists") : cur?.links ? t("bmLinksInfo", { n: cur.links }) : "";
        delBtn.textContent = armedDelete ? t("bmDeleteConfirm") : t("bmDelete");
        list.querySelectorAll(".lf-place").forEach((b) => {
          const on = b.dataset.name === selName;
          b.classList.toggle("is-on", on);
          b.setAttribute("aria-selected", String(on));
        });
      };
      const go = () => {
        if (!selName) return;
        closePop();
        if (typeof jumpToLinkTarget === "function") jumpToLinkTarget(selName);
      };
      const add = async () => {
        const name = nameIn.value.trim();
        if (!BOOKMARK_RE.test(name)) { nameIn.focus(); refresh(); return; }
        closePop();
        if (await runFileEdit({ op: "bookmark", action: "add", name, from: where.from, to: where.to, whole: where.whole }, where.caret)) toast(t("bmAdded", { name }), "success");
      };
      const del = async () => {
        const cur = all.find((b) => b.name === selName);
        if (!cur) return;
        if (cur.links && armedDelete !== cur.name) { armedDelete = cur.name; refresh(); return; }
        closePop();
        const serial = dwbDocSerial;
        await runFileEdit({ op: "bookmark", action: "delete", name: cur.name }, where.caret);
        // jak w Wordzie: okienko zostaje (tu: otwiera się ponownie na odświeżonej liście, po
        // przerysowaniu dokumentu i powrocie kursora — inaczej przerysowanie je zamykało)
        await whenEditable();
        await new Promise((r) => requestAnimationFrame(r));
        if (docMoved(serial, false)) return;
        openBookmarkForm(anchor, { sort, hidden: showHidden });
      };
      sortBtns.forEach((b) => b.addEventListener("click", () => { sort = b.dataset.sort; render(); refresh(); }));
      el.querySelector(".bm-hidden").addEventListener("change", (e) => { showHidden = e.target.checked; render(); refresh(); });
      nameIn.addEventListener("input", () => { armedDelete = ""; refresh(); });
      addBtn.addEventListener("click", add);
      delBtn.addEventListener("click", del);
      goBtn.addEventListener("click", go);
      el.querySelector(".bm-close").addEventListener("click", () => closePop());
      el.addEventListener("keydown", (e) => {
        if (e.key === "Enter" && e.target === nameIn) { e.preventDefault(); add(); }
      });
      render();
      refresh();
      nameIn.dataset.autofocus = "1";
      if (!docBookmarksNow()) {
        docBookmarksFresh().then((list) => {
          if (pop?.el !== el) return;
          all = list;
          render();
          refresh();
        });
      }
    });
  }

  function removeLink(ctx) {
    if (!ctx?.a) return;
    runFileEdit({ op: "link", index: ctx.index, start: ctx.start, end: ctx.end, remove: true }, { paraIndex: ctx.index, offset: ctx.end });
  }

  function openLink(link, href) {
    if (link.startsWith("#")) { if (typeof jumpToLinkTarget === "function") jumpToLinkTarget(link.slice(1)); return; }
    if (LINK_OK_RE.test(href)) { window.open(href, "_blank", "noopener,noreferrer"); return; }
    toast(t("linkUnsupported"), "info");
  }

  // Karta linku: tylko gdy kursor stoi w linku (Edycja). Nie zabiera fokusu z tekstu.
  let card = null; // { el, a }
  function hideLinkCard() {
    if (!card) return;
    card.el.remove();
    card = null;
  }
  function showLinkCard(a) {
    if (card?.a === a) { placeLinkCard(); return; }
    hideLinkCard();
    const link = a.dataset.dwbLink || a.getAttribute("href") || "";
    const href = link.startsWith("#") ? link : (a.getAttribute("href") || "");
    const el = document.createElement("div");
    el.className = "link-card";
    el.setAttribute("role", "toolbar");
    el.setAttribute("aria-label", t("linkTitle"));
    el.innerHTML = `<span class="link-card-target"></span><button type="button" class="tb-btn lc-open"></button><button type="button" class="tb-btn lc-copy"></button><button type="button" class="tb-btn lc-edit"></button><button type="button" class="tb-btn lc-remove"></button>`;
    el.querySelector(".link-card-target").textContent = linkShownTarget(link) || href;
    if (a.dataset.dwbTip) /** @type {HTMLElement} */ (el.querySelector(".link-card-target")).title = a.dataset.dwbTip;
    const ext = link.startsWith("#") ? "" : (link.startsWith("rel:") ? (docLinkHrefs.get(link) || "") : link);
    const btn = (cls, key, svg, fn) => {
      const b = el.querySelector(cls);
      b.setAttribute("aria-label", t(key));
      b.dataset.hint = "";
      b.dataset.hintPl = I18N.pl[key];
      b.dataset.hintEn = I18N.en[key];
      b.dataset.hintDelay = "0.4";
      b.innerHTML = ICON(svg);
      b.addEventListener("click", fn);
    };
    btn(".lc-open", "linkOpen", '<path d="M14 3h7v7"/><path d="M10 14 21 3"/><path d="M21 14v5a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h5"/>', () => openLink(link, href));
    // Word: „Kopiuj hiperłącze” — tu adres (link w dokumencie nie ma adresu do skopiowania)
    if (ext) {
      btn(".lc-copy", "linkCopy", '<rect x="9" y="9" width="12" height="12" rx="2"/><path d="M5 15H4a1 1 0 0 1-1-1V4a1 1 0 0 1 1-1h10a1 1 0 0 1 1 1v1"/>', async () => {
        const v = ext.replace(/^mailto:/i, "");
        try { await navigator.clipboard.writeText(v); toast(t("linkCopied"), "success"); } catch (_) { toast(v, "info"); }
      });
    } else el.querySelector(".lc-copy").remove();
    btn(".lc-edit", "linkEdit", '<path d="M12 20h9"/><path d="M16.5 3.5a2.1 2.1 0 0 1 3 3L7 19l-4 1 1-4Z"/>', () => openLinkForm(insertBtn));
    btn(".lc-remove", "linkRemove", '<path d="M18.84 12.25l1.72-1.71a5 5 0 0 0-7.07-7.07l-1.72 1.71"/><path d="M5.17 11.75l-1.71 1.71a5 5 0 0 0 7.07 7.07l1.71-1.71"/><line x1="8" y1="2" x2="8" y2="5"/><line x1="2" y1="8" x2="5" y2="8"/><line x1="16" y1="19" x2="16" y2="22"/><line x1="19" y1="16" x2="22" y2="16"/>', () => {
      const ctx = linkContext();
      hideLinkCard();
      removeLink(ctx);
    });
    el.addEventListener("mousedown", (e) => { if (/** @type {Element} */ (e.target).closest("button")) e.preventDefault(); });
    document.body.appendChild(el);
    card = { el, a };
    placeLinkCard();
  }
  function placeLinkCard() {
    if (!card) return;
    const vv = window.visualViewport;
    const rects = card.a.getClientRects();
    const r = rects[rects.length - 1] || card.a.getBoundingClientRect();
    const vp = docViewportEl?.getBoundingClientRect();
    if (vp && (r.bottom < vp.top || r.top > vp.bottom)) { card.el.style.visibility = "hidden"; return; }
    card.el.style.visibility = "";
    const viewW = vv ? vv.width : window.innerWidth;
    const w = card.el.offsetWidth;
    const left = Math.max(8, Math.min(r.left, viewW - w - 8));
    card.el.style.left = `${left + (vv ? vv.offsetLeft : 0)}px`;
    card.el.style.top = `${r.bottom + 6 + (vv ? vv.offsetTop : 0)}px`;
  }

  // ── tabele ────────────────────────────────────────────────────────────────
  const host = () => docCanvasEl?.querySelector(".docx-preview-host");

  // Czeka, aż po przerysowaniu akapity będą edytowalne (oznaczenia „tylko do odczytu” gotowe).
  function whenEditable() {
    return /** @type {Promise<void>} */ (new Promise((resolve) => {
      const t0 = performance.now();
      const tick = () => (!inlineLocksPending || performance.now() - t0 > 4000 ? resolve() : requestAnimationFrame(tick));
      tick();
    }));
  }
  function firstParaIndexIn(el) {
    const p = el?.querySelector?.("p");
    return p ? resolveParaIndex(p) : -1;
  }

  // Siatka rozmiaru jak w Wordzie: najechanie podświetla, klik/tap wstawia. Klawiatura: strzałki + Enter.
  const PICK_MAX = 8;
  function buildTablePicker(el) {
    const pickerAnchor = pop?.anchor || insertBtn;
    el.classList.add("compose-pop-table");
    popCap(el, t("insertTable"));
    const grid = document.createElement("div");
    grid.className = "table-pick";
    grid.setAttribute("role", "grid");
    const label = document.createElement("div");
    label.className = "table-pick-size";
    const mark = (r, c) => {
      grid.querySelectorAll("button").forEach((b) => b.classList.toggle("on", +b.dataset.r <= r && +b.dataset.c <= c));
      label.textContent = r && c ? `${c} × ${r}` : t("insertTablePick");
    };
    for (let r = 1; r <= PICK_MAX; r++) {
      for (let c = 1; c <= PICK_MAX; c++) {
        const b = document.createElement("button");
        b.type = "button";
        b.dataset.r = String(r);
        b.dataset.c = String(c);
        b.setAttribute("aria-label", t("insertTableCells", { cols: c, cw: countWord("cols", c), rows: r, rw: countWord("rows", r) }));
        b.addEventListener("mouseenter", () => mark(r, c));
        b.addEventListener("focus", () => mark(r, c));
        b.addEventListener("click", () => { closePop(); insertTable(r, c); });
        grid.appendChild(b);
      }
    }
    grid.addEventListener("keydown", (e) => {
      const b = /** @type {Element} */ (e.target).closest("button");
      if (!b) return;
      let r = +b.dataset.r; let c = +b.dataset.c;
      if (e.key === "ArrowRight") c = Math.min(PICK_MAX, c + 1);
      else if (e.key === "ArrowLeft") c = Math.max(1, c - 1);
      else if (e.key === "ArrowDown") r = Math.min(PICK_MAX, r + 1);
      else if (e.key === "ArrowUp") r = Math.max(1, r - 1);
      else return;
      e.preventDefault();
      e.stopPropagation();
      /** @type {HTMLElement | null} */ (grid.querySelector(`button[data-r="${r}"][data-c="${c}"]`))?.focus();
    }, true);
    el.appendChild(grid);
    el.appendChild(label);
    const customBtn = popItem(el, {
      label: t("tableCustomSize"),
      desc: t("tableCustomSizeDesc"),
      icon: ICON('<rect x="3" y="4" width="18" height="16" rx="2"/><path d="M9 4v16M15 4v16M3 10h18"/>'),
      onPick: () => openCustomTableForm(pickerAnchor),
    });
    customBtn.dataset.tblCustom = "1";
    mark(0, 0);
    // klawiatura: fokus od razu w siatce; dotyk: bez podświetlonego „1 × 1” przed wyborem
    const first = grid.querySelector("button");
    if (first && !window.matchMedia?.("(pointer: coarse)").matches) first.dataset.autofocus = "1";
  }

  function openCustomTableForm(anchor) {
    openPop(anchor || insertBtn, (el) => {
      el.classList.add("compose-pop-form");
      el.setAttribute("role", "dialog");
      el.setAttribute("aria-label", t("tableCustomSize"));
      el.innerHTML = `<div class="compose-cap"></div>
        <div class="mf-grid">
          <label class="compose-field"><span data-k="tableColsLabel"></span><input type="number" class="tc-cols" min="1" max="20" value="4" inputmode="numeric" data-autofocus="1"></label>
          <label class="compose-field"><span data-k="tableRowsLabel"></span><input type="number" class="tc-rows" min="1" max="50" value="10" inputmode="numeric"></label>
        </div>
        <div class="compose-actions"><span class="compose-actions-gap"></span><button type="button" class="btn tc-cancel"></button><button type="button" class="btn primary tc-ok"></button></div>`;
      el.querySelector(".compose-cap").textContent = t("tableCustomSize");
      el.querySelectorAll("[data-k]").forEach((s) => { s.textContent = t(s.dataset.k); });
      el.querySelector(".tc-cancel").textContent = t("linkCancel");
      el.querySelector(".tc-cancel").addEventListener("click", () => closePop());
      const ok = el.querySelector(".tc-ok");
      ok.textContent = t("formInsertBtn");
      const submit = () => {
        const cols = Math.max(1, Math.min(20, parseInt(el.querySelector(".tc-cols").value, 10) || 1));
        const rows = Math.max(1, Math.min(50, parseInt(el.querySelector(".tc-rows").value, 10) || 1));
        closePop();
        restoreDocCaret();
        insertTable(rows, cols);
      };
      ok.addEventListener("click", submit);
      el.addEventListener("keydown", (e) => { if (e.key === "Enter" && e.target.closest("input")) { e.preventDefault(); submit(); } });
    });
  }

  // ── Wstaw → Symbol (jak w Wordzie): najczęstsze znaki, u góry ostatnio używane ─────────
  // [znak, nazwa pl, nazwa en] — nazwa w podpowiedzi i dla czytnika ekranu
  const SYMBOLS_GENERAL = [
    ["§", "paragraf", "section"], ["¶", "akapit", "pilcrow"], ["©", "prawa autorskie", "copyright"], ["®", "znak zastrzeżony", "registered"], ["™", "znak towarowy", "trademark"], ["№", "numer", "numero"],
    ["€", "euro", "euro"], ["$", "dolar", "dollar"], ["£", "funt", "pound"], ["¥", "jen", "yen"], ["¢", "cent", "cent"], ["‰", "promil", "per mille"],
    ["°", "stopień", "degree"], ["±", "plus minus", "plus-minus"], ["×", "razy", "multiplication"], ["÷", "dzielenie", "division"], ["≈", "w przybliżeniu", "approximately"], ["≠", "różne", "not equal"],
    ["≤", "mniejsze lub równe", "less or equal"], ["≥", "większe lub równe", "greater or equal"], ["½", "jedna druga", "one half"], ["¼", "jedna czwarta", "one quarter"], ["¾", "trzy czwarte", "three quarters"], ["²", "do kwadratu", "squared"],
    ["³", "do sześcianu", "cubed"], ["µ", "mikro", "micro"], ["∞", "nieskończoność", "infinity"], ["√", "pierwiastek", "square root"], ["Δ", "delta", "delta"], ["π", "pi", "pi"],
    ["–", "półpauza", "en dash"], ["—", "pauza", "em dash"], ["…", "wielokropek", "ellipsis"], ["„", "cudzysłów otwierający", "low double quote"], ["”", "cudzysłów zamykający", "right double quote"], ["’", "apostrof", "apostrophe"],
    ["«", "cudzysłów francuski otwierający", "left guillemet"], ["»", "cudzysłów francuski zamykający", "right guillemet"], ["•", "punktor", "bullet"], ["·", "kropka środkowa", "middle dot"], ["†", "krzyżyk", "dagger"], ["‡", "podwójny krzyżyk", "double dagger"],
    ["→", "strzałka w prawo", "right arrow"], ["←", "strzałka w lewo", "left arrow"], ["↑", "strzałka w górę", "up arrow"], ["↓", "strzałka w dół", "down arrow"], ["↔", "strzałka w obie strony", "left-right arrow"], ["⇒", "wynika", "implies"],
    ["✓", "ptaszek", "check mark"], ["✗", "krzyżyk (nie)", "ballot x"], ["☐", "pole wyboru", "ballot box"], ["☒", "pole zaznaczone", "checked box"], ["★", "gwiazdka", "star"], ["□", "kwadrat", "square"],
  ];
  // jak podzbiory „Operatory matematyczne” / „Greckie” w oknie Symbol Worda — poza równaniem to zwykłe znaki
  const SYMBOLS_MATH = [
    ["∑", "suma", "summation"], ["∏", "iloczyn", "product"], ["∫", "całka", "integral"], ["∬", "całka podwójna", "double integral"], ["∮", "całka krzywoliniowa", "contour integral"], ["∂", "pochodna cząstkowa", "partial differential"],
    ["∇", "nabla", "nabla"], ["√", "pierwiastek", "square root"], ["∛", "pierwiastek sześcienny", "cube root"], ["∞", "nieskończoność", "infinity"], ["∝", "proporcjonalne", "proportional to"], ["∅", "zbiór pusty", "empty set"],
    ["∈", "należy do", "element of"], ["∉", "nie należy do", "not an element of"], ["⊂", "zawiera się w", "subset of"], ["⊆", "zawiera się lub równe", "subset of or equal"], ["∪", "suma zbiorów", "union"], ["∩", "część wspólna", "intersection"],
    ["∀", "dla każdego", "for all"], ["∃", "istnieje", "there exists"], ["¬", "negacja", "not"], ["∧", "i (koniunkcja)", "logical and"], ["∨", "lub (alternatywa)", "logical or"], ["⇔", "wtedy i tylko wtedy", "if and only if"],
    ["≡", "tożsamościowo równe", "identical to"], ["≅", "przystające", "congruent"], ["∼", "podobne", "similar"], ["≪", "dużo mniejsze", "much less than"], ["≫", "dużo większe", "much greater than"], ["∓", "minus plus", "minus-plus"],
    ["⋅", "kropka mnożenia", "dot operator"], ["∘", "złożenie", "ring operator"], ["⊥", "prostopadłe", "perpendicular"], ["∥", "równoległe", "parallel"], ["∠", "kąt", "angle"], ["′", "prim", "prime"],
    ["″", "bis", "double prime"], ["ℕ", "liczby naturalne", "natural numbers"], ["ℤ", "liczby całkowite", "integers"], ["ℚ", "liczby wymierne", "rationals"], ["ℝ", "liczby rzeczywiste", "real numbers"], ["ℂ", "liczby zespolone", "complex numbers"],
    ["⁰", "do potęgi zero", "superscript zero"], ["¹", "do potęgi jeden", "superscript one"], ["ⁿ", "do potęgi n", "superscript n"], ["₂", "indeks dolny 2", "subscript two"], ["⅓", "jedna trzecia", "one third"], ["⅔", "dwie trzecie", "two thirds"],
  ];
  const GREEK = "α alfa alpha|β beta beta|γ gamma gamma|δ delta delta|ε epsilon epsilon|ζ dzeta zeta|η eta eta|θ theta theta|ι jota iota|κ kappa kappa|λ lambda lambda|μ mi mu|ν ni nu|ξ ksi xi|ο omikron omicron|π pi pi|ρ ro rho|σ sigma sigma|τ tau tau|υ ypsilon upsilon|φ fi phi|χ chi chi|ψ psi psi|ω omega omega|Γ Gamma Gamma|Δ Delta Delta|Θ Theta Theta|Λ Lambda Lambda|Ξ Ksi Xi|Π Pi Pi|Σ Sigma Sigma|Φ Fi Phi|Ψ Psi Psi|Ω Omega Omega";
  const SYMBOLS_GREEK = GREEK.split("|").map((x) => x.split(" "));
  const SYMBOLS_SPECIAL = [
    ["\u00a0", "twarda spacja (niełamliwa)", "non-breaking space", "NBSP"],
    ["\u00ad", "miękki dywiz (podział wyrazu)", "soft hyphen", "SHY"],
    ["\u2011", "niełamliwy łącznik", "non-breaking hyphen", "‑"],
    ["–", "półpauza", "en dash"], ["—", "pauza", "em dash"], ["…", "wielokropek", "ellipsis"],
    ["„", "cudzysłów otwierający", "low double quote"], ["”", "cudzysłów zamykający", "right double quote"],
    ["’", "apostrof", "apostrophe"], ["«", "cudzysłów francuski otwierający", "left guillemet"],
    ["»", "cudzysłów francuski zamykający", "right guillemet"], ["§", "paragraf", "section"],
  ];
  /** @type {[string, string[][]][]} */
  const SYMBOL_SETS = [["general", SYMBOLS_GENERAL], ["special", SYMBOLS_SPECIAL], ["math", SYMBOLS_MATH], ["greek", SYMBOLS_GREEK]];
  const SYMBOLS = SYMBOL_SETS.flatMap((x) => x[1]);
  const SYMBOL_RECENT_KEY = "dwb.symbolsRecent";
  function recentSymbols() { try { return JSON.parse(localStorage.getItem(SYMBOL_RECENT_KEY) || "[]").filter((c) => SYMBOLS.some((x) => x[0] === c)).slice(0, 6); } catch (_) { return []; } }
  function useSymbol(ch) {
    try { localStorage.setItem(SYMBOL_RECENT_KEY, JSON.stringify([ch, ...recentSymbols().filter((c) => c !== ch)].slice(0, 6))); } catch (_) {}
    insertText(ch);
  }
  function buildSymbolPicker(el) {
    el.classList.add("compose-pop-symbols");
    const COLS = 6;
    const label = document.createElement("div");
    label.className = "symbol-pick-name";
    const entryOf = (ch) => SYMBOLS.find((y) => y[0] === ch);
    const nameOf = (ch) => { const x = entryOf(ch); return x ? (currentLang === "en" ? x[2] : x[1]) : ch; };
    const faceOf = (ch) => entryOf(ch)?.[3] || ch;
    const grid = (chars, cap, detached) => {
      if (cap) popCap(el, cap);
      const g = document.createElement("div");
      g.className = "symbol-pick";
      g.setAttribute("role", "grid");
      chars.forEach((ch, i) => {
        const b = document.createElement("button");
        b.type = "button";
        const face = faceOf(ch);
        b.textContent = face;
        if (face.length > 1) b.classList.add("symbol-badge");
        b.dataset.i = String(i);
        b.setAttribute("aria-label", nameOf(ch));
        const show = () => { label.textContent = `${face}  ${nameOf(ch)}`; };
        b.addEventListener("mouseenter", show);
        b.addEventListener("focus", show);
        b.addEventListener("click", () => { closePop(); useSymbol(ch); });
        g.appendChild(b);
      });
      g.addEventListener("keydown", (e) => {
        const b = /** @type {Element} */ (e.target).closest("button");
        if (!b) return;
        const i = +b.dataset.i;
        const n = { ArrowRight: i + 1, ArrowLeft: i - 1, ArrowDown: i + COLS, ArrowUp: i - COLS }[e.key];
        if (n == null) return;
        e.preventDefault();
        e.stopPropagation();
        /** @type {HTMLElement | null} */ (g.querySelector(`button[data-i="${Math.max(0, Math.min(chars.length - 1, n))}"]`))?.focus();
      }, true);
      if (!detached) el.appendChild(g);
      return g;
    };
    const recent = recentSymbols();
    if (recent.length) grid(recent, t("symbolRecent"));
    // podzbiór (jak lista „Podzbiór” w oknie Symbol Worda): Ogólne / Matematyka / Greckie
    const tabs = document.createElement("div");
    tabs.className = "symbol-sets";
    tabs.setAttribute("role", "group");
    tabs.setAttribute("aria-label", t("symbolSets"));
    el.appendChild(tabs);
    let all = null;
    const show = (key) => {
      const set = SYMBOL_SETS.find((x) => x[0] === key)[1];
      const g = grid(set.map((x) => x[0]), null, true);
      if (all) all.replaceWith(g); else tabs.after(g);
      all = g;
      tabs.querySelectorAll("button").forEach((b) => b.setAttribute("aria-pressed", String(b.dataset.set === key)));
    };
    SYMBOL_SETS.forEach(([key]) => {
      const b = document.createElement("button");
      b.type = "button";
      b.dataset.set = key;
      b.textContent = t(`symbolSet_${key}`);
      b.addEventListener("click", () => { show(key); all.querySelector("button")?.focus(); });
      tabs.appendChild(b);
    });
    show("general");
    el.appendChild(label);
    label.textContent = t("symbolHint");
    const first = (recent.length ? el.querySelector(".symbol-pick button") : all.querySelector("button"));
    if (first && !window.matchMedia?.("(pointer: coarse)").matches) first.dataset.autofocus = "1";
  }

  async function insertTable(rows, cols) {
    const p = caretParagraph();
    if (!p) return;
    const index = resolveParaIndex(p);
    if (index < 0) return;
    const empty = !previewRunsToPlainText(extractRunsFromPreviewParagraph(p)).trim();
    // kursor w pierwszej komórce: tabela przed pustym akapitem albo za akapitem z tekstem
    await runFileEdit({ op: "tableInsert", index, rows, cols }, { paraIndex: empty ? index : index + 1, offset: 0 });
  }

  function cellOf(p) {
    const td = p?.closest?.("td, th");
    const tr = td?.parentElement;
    const table = tr?.closest("table");
    if (!td || !table) return null;
    const tables = Array.from(host()?.querySelectorAll("table") || []);
    return { td, tr, table, ti: tables.indexOf(table), r: Array.from(table.rows).indexOf(tr), c: Array.from(tr.cells).indexOf(td) };
  }

  // Po przerysowaniu: kursor do komórki (tabela nr ti, wiersz r, kolumna c) — granice przycięte.
  function focusCell(ti, r, c) {
    const table = host()?.querySelectorAll("table")[ti];
    if (!table) return false;
    const row = table.rows[Math.max(0, Math.min(table.rows.length - 1, r))];
    const cell = row?.cells[Math.max(0, Math.min(row.cells.length - 1, c))];
    const idx = firstParaIndexIn(cell);
    if (idx < 0) return false;
    focusParagraphAtOffset(idx, 0);
    return true;
  }

  async function tableAction(action, extra = {}) {
    const p = caretParagraph();
    const cell = cellOf(p);
    if (!cell) { toast(t("tableNoCaret"), "info"); return; }
    const index = resolveParaIndex(p);
    const firstIdx = firstParaIndexIn(cell.table);
    const serial = dwbDocSerial;
    const n = await applyDocumentEdit({ op: "table", index, action, ...extra }).catch((err) => { log(`Tabela: ${err.message || err}`, "error"); return 0; });
    if (docMoved(serial, false)) return 0;
    if (!n && ["merge", "split", "evenCols", "sort"].includes(action)) toast(t({ merge: "tableMergeNo", split: "tableSplitNo", evenCols: "tableEvenNo", sort: "tableSortNo" }[action]), "info");
    await whenEditable();
    if (readOnlyMode || docMoved(serial, false)) return n;
    const { ti, r, c } = cell;
    const target = { rowAbove: [r, c], rowBelow: [r + 1, c], colLeft: [r, c], colRight: [r, c + 1], delRow: [r, c], delCol: [r, c - 1], merge: [Math.min(r, extra.toR ?? r), Math.min(c, extra.toC ?? c)], split: [r, c], headerRow: [r, c], cantSplit: [r, c], shade: [r, c], borders: [r, c], evenCols: [r, c], colWidths: [r, c], rowHeight: [r, c], sort: [r, c] }[action];
    if (target) focusCell(ti, target[0], Math.max(0, target[1]));
    else if (action === "delTable" && firstIdx >= 0) focusParagraphAtOffset(firstIdx, 0); // akapit, który był pod tabelą
    return n;
  }

  // ── sortowanie: rozpoznanie z pliku (kolumny, nagłówek, rodzaj) wspólne dla przycisków i okna ──
  async function sortInfo() {
    const p = caretParagraph();
    if (!p || !cellOf(p)) { if (p) toast(t("tableNoCaret"), "info"); return null; }
    const serial = dwbDocSerial;
    await mergeInlineEditsIntoBytes().catch(() => {});
    const doc = await getDocumentXmlDom(originalFileBytes).catch(() => null);
    if (docMoved(serial)) return null;
    const xp = doc && collectParagraphElements(doc.documentElement, "all")[resolveParaIndex(p)];
    const cell = xp && composeCellOf(xp);
    if (!cell) return null;
    const info = composeTableSortInfo(cell.tbl);
    const head = info.headRows > 0 || boldFirstRow(p);
    return { ...info, col: cell.gridCol, head };
  }
  // treść pod nagłówkiem (1 wiersz albo powtarzane) — z niej rodzaj; nazwa kolumny z nagłówka
  const sortBody = (info, head) => info.texts.slice(head ? Math.max(1, info.headRows) : 0);
  const sortGuess = (info, head, col) => composeSortGuess(sortBody(info, head).map((r) => r[col]));
  const sortColName = (info, head, col) => (head && info.texts[0][col]?.trim()) || t("tableSortCol", { n: col + 1 });
  const sortHeadEdit = (head) => (head ? { header: 1 } : { noHeader: true });
  // szybkie przyciski: kolumna z kursorem, rodzaj rozpoznany — i komunikat, jak posortowano, z „Zmień…”
  async function quickSort(order) {
    const info = await sortInfo();
    if (!info) return;
    const type = sortGuess(info, info.head, info.col);
    const n = await tableAction("sort", { keys: [{ col: info.col, type, order }], ...sortHeadEdit(info.head) });
    if (n) toast(t("tableSortDone", { col: sortColName(info, info.head, info.col), type: t(`tableSortType_${type}`).toLowerCase(), order: t(order === "desc" ? "tableSortOrderDesc" : "tableSortOrderAsc").toLowerCase() }), "success",
      { action: t("tableSortChange"), onAction: () => openSortForm({ order, type }) });
  }
  // okno „Sortuj…” (Word: Układ tabeli → Sortuj): dwa klucze, rodzaj, kierunek, wiersz nagłówka —
  // wszystko z góry ustawione na to, co rozpoznano; zmiana nagłówka przelicza nazwy i nieruszone rodzaje
  function openSortForm(prev = {}) {
    if (readOnlyMode || askOpenForm()) return;
    closePop();
    openPop(tableBtn, async (el) => {
      el.classList.add("compose-pop-form", "compose-pop-sort");
      el.setAttribute("role", "dialog");
      el.setAttribute("aria-label", t("tableSortTitle"));
      const info = await sortInfo();
      if (!info) { closePop(); return; }
      let head = info.head;
      const keyHtml = (i) => `
        <div class="compose-cap"></div>
        <div class="mf-grid">
          <label class="compose-field"><span></span><select class="srt-col"></select></label>
          <label class="compose-field"><span></span><select class="srt-type"></select></label>
        </div>
        <div class="seg srt-order" role="group"><button type="button" data-v="asc"></button><button type="button" data-v="desc"></button></div>`;
      el.innerHTML = `<div class="srt-key" data-k="0">${keyHtml(0)}</div><div class="srt-key" data-k="1">${keyHtml(1)}</div>
        <label class="compose-check"><input type="checkbox" class="srt-head"><span></span></label>
        <div class="compose-actions"><span class="compose-actions-gap"></span><button type="button" class="btn lf-cancel"></button><button type="button" class="btn primary lf-ok"></button></div>`;
      const keys = [0, 1].map((k) => {
        const box = el.querySelector(`.srt-key[data-k="${k}"]`);
        box.querySelector(".compose-cap").textContent = t(k ? "tableSortThen" : "tableSortBy");
        const [colLbl, typeLbl] = box.querySelectorAll(".compose-field > span");
        colLbl.textContent = t("tableSortColumn");
        typeLbl.textContent = t("tableSortType");
        const col = box.querySelector(".srt-col"), type = box.querySelector(".srt-type");
        ["text", "num", "date"].forEach((v) => type.add(new Option(t(`tableSortType_${v}`), v)));
        const st = { box, col, type, touched: false, order: k ? "asc" : prev.order || "asc" };
        box.querySelectorAll(".srt-order button").forEach((b) => {
          b.textContent = t(b.dataset.v === "desc" ? "tableSortOrderDesc" : "tableSortOrderAsc");
          b.addEventListener("click", () => { st.order = b.dataset.v; paint(); });
        });
        col.addEventListener("change", () => { st.touched = false; paint(); });
        type.addEventListener("change", () => { st.touched = true; });
        return st;
      });
      const headBox = el.querySelector(".srt-head");
      headBox.checked = head;
      el.querySelector(".srt-head + span").textContent = t("tableSortHeader");
      headBox.addEventListener("change", () => { head = headBox.checked; paint(true); });
      const fillCols = () => keys.forEach((st, k) => {
        const v = st.col.value;
        st.col.replaceChildren(...(k ? [new Option(t("tableSortNone"), "")] : []),
          ...Array.from({ length: info.cols }, (_, c) => new Option(sortColName(info, head, c), String(c))));
        st.col.value = v;
      });
      function paint(names) {
        if (names) fillCols();
        keys.forEach((st, k) => {
          const off = k === 1 && st.col.value === "";
          st.type.disabled = off;
          st.box.querySelectorAll(".srt-order button").forEach((b) => {
            const on = b.dataset.v === st.order;
            b.classList.toggle("is-on", on);
            b.setAttribute("aria-pressed", String(on));
            b.disabled = off;
          });
          if (!off && !st.touched) st.type.value = sortGuess(info, head, Number(st.col.value));
        });
      }
      fillCols();
      keys[0].col.value = String(info.col);
      keys[1].col.value = "";
      if (prev.type) { keys[0].type.value = prev.type; keys[0].touched = true; }
      paint();
      el.querySelector(".lf-cancel").textContent = t("linkCancel");
      el.querySelector(".lf-cancel").addEventListener("click", () => closePop(true));
      const ok = el.querySelector(".lf-ok");
      ok.textContent = t("tableSortOk");
      ok.addEventListener("click", () => {
        const ks = keys.filter((st) => st.col.value !== "").map((st) => ({ col: Number(st.col.value), type: st.type.value, order: st.order }));
        closePop();
        tableAction("sort", { keys: ks, ...sortHeadEdit(head) });
      });
      keys[0].col.focus({ preventScroll: true });
    });
  }

  // Zaznaczenie przez kilka komórek tej samej tabeli → { toIndex, toR, toC } drugiego rogu (scalanie)
  function multiCellSelection(p) {
    const sel = window.getSelection();
    if (!sel?.rangeCount || sel.isCollapsed) return null;
    const r = sel.getRangeAt(0);
    const pOf = (n) => (n.nodeType === 1 ? n : n.parentElement)?.closest?.(".docx-editable-p");
    const a = pOf(r.startContainer), b = pOf(r.endContainer);
    const ca = cellOf(a), cb = cellOf(b);
    if (!ca || !cb || ca.table !== cb.table || ca.td === cb.td) return null;
    const other = a === p || ca.td === cellOf(p)?.td ? b : a;
    const co = cellOf(other);
    return { toIndex: resolveParaIndex(other), toR: co.r, toC: co.c };
  }
  // Pierwszy wiersz tabeli z kursorem cały pogrubiony (z tekstem) — nagłówek przy sortowaniu
  function boldFirstRow(p) {
    const tr = cellOf(p)?.table?.rows[0];
    if (!tr) return false;
    const w = document.createTreeWalker(tr, NodeFilter.SHOW_TEXT, { acceptNode: (n) => (n.data.trim() ? NodeFilter.FILTER_ACCEPT : NodeFilter.FILTER_REJECT) });
    let n, any = false;
    while ((n = w.nextNode())) { any = true; if (parseInt(getComputedStyle(n.parentElement).fontWeight, 10) < 600) return false; }
    return any;
  }
  // Wiersz z kursorem: powtarzany nagłówek (w:tblHeader) i blokada dzielenia (w:cantSplit) — z pliku
  async function rowProps(p) {
    const doc = await getDocumentXmlDom(originalFileBytes).catch(() => null);
    const xp = doc && collectParagraphElements(doc.documentElement, "all")[resolveParaIndex(p)];
    let tr = xp?.parentNode;
    while (tr && tr.localName !== "tr") tr = tr.parentNode;
    const trPr = tr && composeDirectChild(tr, "trPr");
    const on = (name) => { const el = trPr && composeDirectChild(trPr, name); return !!el && !/^(0|false|off)$/.test(composeWAttr(el, "val") || ""); };
    return { header: on("tblHeader"), cantSplit: on("cantSplit") };
  }

  async function buildTableMenu(el) {
    const tblAnchor = pop?.anchor || tableBtn;
    el.classList.add("compose-pop-tabletools");
    const caretP = typeof restoreDocCaret === "function" ? restoreDocCaret() : null;
    const multi = caretP ? multiCellSelection(caretP) : null;
    await mergeInlineEditsIntoBytes().catch(() => {});
    if (!el.isConnected) return; // okienko zamknęło się razem z dokumentem
    const { header, cantSplit } = caretP ? await rowProps(caretP) : { header: false, cantSplit: false };
    popCap(el, t("tableInsertGroup"));
    const grid = document.createElement("div");
    grid.className = "compose-grid2";
    [
      ["tableRowAbove", "rowAbove", '<rect x="3" y="12" width="18" height="8" rx="1"/><line x1="12" y1="3" x2="12" y2="9"/><line x1="9" y1="6" x2="15" y2="6"/>'],
      ["tableRowBelow", "rowBelow", '<rect x="3" y="4" width="18" height="8" rx="1"/><line x1="12" y1="15" x2="12" y2="21"/><line x1="9" y1="18" x2="15" y2="18"/>'],
      ["tableColLeft", "colLeft", '<rect x="12" y="3" width="8" height="18" rx="1"/><line x1="3" y1="12" x2="9" y2="12"/><line x1="6" y1="9" x2="6" y2="15"/>'],
      ["tableColRight", "colRight", '<rect x="4" y="3" width="8" height="18" rx="1"/><line x1="15" y1="12" x2="21" y2="12"/><line x1="18" y1="9" x2="18" y2="15"/>'],
    ].forEach(([key, action, svg]) => {
      const b = document.createElement("button");
      b.type = "button";
      b.className = "compose-item compose-item-sm";
      b.setAttribute("role", "menuitem");
      b.innerHTML = `<span class="compose-item-icon" aria-hidden="true">${ICON(svg)}</span><span class="compose-item-label"></span>`;
      b.querySelector(".compose-item-label").textContent = t(key);
      b.addEventListener("click", () => { closePop(); tableAction(action); });
      grid.appendChild(b);
    });
    el.appendChild(grid);
    popCap(el, t("tableDeleteGroup"));
    [["tableDelRow", "delRow"], ["tableDelCol", "delCol"], ["tableDelTable", "delTable"]].forEach(([key, action]) => {
      popItem(el, { label: t(key), icon: ICON('<polyline points="3 6 5 6 21 6"/><path d="M19 6l-1 14a2 2 0 0 1-2 2H8a2 2 0 0 1-2-2L5 6"/>'), onPick: () => tableAction(action) });
    });
    // ── scal / podziel (Word: Układ tabeli → Scalanie) ──
    popCap(el, t("tableMergeGroup"));
    if (multi) popItem(el, { label: t("tableMergeSel"), desc: t("tableMergeSelDesc"), icon: ICON('<rect x="3" y="5" width="18" height="14" rx="1.5"/><path d="M8 12h8M10 10l-2 2 2 2M14 10l2 2-2 2"/>'), onPick: () => tableAction("merge", multi) }).dataset.tbl = "mergeSel";
    popItem(el, { label: t("tableMergeRight"), icon: ICON('<rect x="3" y="5" width="18" height="14" rx="1.5"/><path d="M12 5v4M12 15v4M9 12h6M13 10l2 2-2 2"/>'), onPick: () => tableAction("merge", { dir: "right" }) }).dataset.tbl = "mergeRight";
    popItem(el, { label: t("tableMergeDown"), icon: ICON('<rect x="5" y="3" width="14" height="18" rx="1.5"/><path d="M5 12h4M15 12h4M12 9v6M10 13l2 2 2-2"/>'), onPick: () => tableAction("merge", { dir: "down" }) }).dataset.tbl = "mergeDown";
    popItem(el, { label: t("tableSplit"), desc: t("tableSplitDesc"), icon: ICON('<rect x="3" y="5" width="18" height="14" rx="1.5"/><path d="M12 5v14" stroke-dasharray="2 2"/>'), onPick: () => tableAction("split") }).dataset.tbl = "split";
    // ── wygląd (Word: Projekt tabeli) ──
    popCap(el, t("tableLookGroup"));
    const hb = popItem(el, { label: t("tableHeaderRow"), desc: t("tableHeaderRowDesc"), icon: ICON('<rect x="3" y="4" width="18" height="16" rx="1.5"/><rect x="3" y="4" width="18" height="5" rx="1" fill="currentColor" opacity=".35"/>'), onPick: () => tableAction("headerRow") });
    hb.dataset.tbl = "headerRow";
    hb.setAttribute("role", "menuitemcheckbox");
    hb.setAttribute("aria-checked", String(header));
    hb.classList.toggle("is-current", header);
    const csb = popItem(el, { label: t("tableCantSplit"), desc: t("tableCantSplitDesc"), icon: ICON('<rect x="3" y="6" width="18" height="12" rx="1.5"/><path d="M8 12h8"/>'), onPick: () => tableAction("cantSplit") });
    csb.dataset.tbl = "cantSplit";
    csb.setAttribute("role", "menuitemcheckbox");
    csb.setAttribute("aria-checked", String(cantSplit));
    csb.classList.toggle("is-current", cantSplit);
    [["all", "tableBordersAll", '<rect x="3" y="4" width="18" height="16"/><line x1="3" y1="12" x2="21" y2="12"/><line x1="12" y1="4" x2="12" y2="20"/>'],
      ["outside", "tableBordersOutside", '<rect x="3" y="4" width="18" height="16"/><line x1="3" y1="12" x2="21" y2="12" stroke-dasharray="1.5 2" opacity=".5"/><line x1="12" y1="4" x2="12" y2="20" stroke-dasharray="1.5 2" opacity=".5"/>'],
      ["none", "tableBordersNone", '<rect x="3" y="4" width="18" height="16" stroke-dasharray="1.5 2" opacity=".5"/>']].forEach(([kind, key, svg]) => {
      popItem(el, { label: t(key), icon: ICON(svg), onPick: () => tableAction("borders", { kind }) }).dataset.tbl = `borders-${kind}`;
    });
    popItem(el, { label: t("tableEvenCols"), icon: ICON('<rect x="3" y="4" width="18" height="16" rx="1.5"/><line x1="9" y1="4" x2="9" y2="20"/><line x1="15" y1="4" x2="15" y2="20"/>'), onPick: () => tableAction("evenCols") }).dataset.tbl = "evenCols";
    popItem(el, { label: t("tableSizeMore"), desc: t("tableSizeDesc"), icon: ICON('<path d="M4 12h16M8 8l-4 4 4 4M16 8l4 4-4 4"/>'), onPick: () => openTableSizeForm(tblAnchor) }).dataset.tbl = "size";
    // ── sortowanie (Word: Układ tabeli → Dane → Sortuj): wg kolumny z kursorem, rodzaj (tekst/liczby/daty)
    // rozpoznaje plik; pogrubiony pierwszy wiersz to nagłówek (zostaje na górze, jak powtarzany)
    popCap(el, t("tableSortGroup"));
    [["asc", "tableSortAsc", '<path d="M4 6h3M4 12h5M4 18h7"/><path d="M17 5v14M14 16l3 3 3-3"/>'],
      ["desc", "tableSortDesc", '<path d="M4 6h7M4 12h5M4 18h3"/><path d="M17 5v14M14 16l3 3 3-3"/>']].forEach(([order, key, svg]) => {
      popItem(el, { label: t(key), desc: t("tableSortHint"), icon: ICON(svg), onPick: () => quickSort(order) }).dataset.tbl = `sort-${order}`;
    });
    popItem(el, { label: t("tableSortMore"), desc: t("tableSortMoreDesc"), icon: ICON('<path d="M4 6h16M4 12h10M4 18h6"/><circle cx="18" cy="16" r="3"/>'), onPick: () => openSortForm() }).dataset.tbl = "sort-form";
    // kolor (cieniowanie) komórki — zakres jak przy wyrównaniu
    popCap(el, t("tableShadeGroup"));
    let shadeScope = "cell";
    const sseg = document.createElement("div");
    sseg.className = "seg compose-shade-scope"; // osobna klasa — przełącznik zakresu wyrównania zostaje jedyny pod swoją
    sseg.setAttribute("role", "group");
    [["cell", "tableScopeCell"], ["row", "tableScopeRow"], ["col", "tableScopeCol"], ["table", "tableScopeTable"]].forEach(([v, key]) => {
      const b = document.createElement("button");
      b.type = "button";
      b.dataset.v = v;
      b.textContent = t(key);
      b.classList.toggle("is-on", v === shadeScope);
      b.setAttribute("aria-pressed", String(v === shadeScope));
      b.addEventListener("click", () => { shadeScope = v; sseg.querySelectorAll("button").forEach((x) => { x.classList.toggle("is-on", x === b); x.setAttribute("aria-pressed", String(x === b)); }); });
      sseg.appendChild(b);
    });
    el.appendChild(sseg);
    const shades = document.createElement("div");
    shades.className = "color-grid table-shades";
    const cols = THEME_BASE.map(themeColumn);
    [1, 2].forEach((row) => cols.forEach((col) => {
      const [hex, key, d] = col[row];
      const name = d ? t(d.startsWith("+") ? "colLighter" : "colDarker", { name: t(key), pct: d.slice(1) }) : t(key);
      shades.appendChild(swatch(hex, name, () => tableAction("shade", { fill: hex, scope: shadeScope })));
    }));
    shades.appendChild(swatch("FFFFFF", t("tableShadeNone"), () => tableAction("shade", { fill: null, scope: shadeScope }), "is-none"));
    el.appendChild(shades);
    buildCellAlign(el);
    const hint = document.createElement("p");
    hint.className = "compose-note compose-note-pad";
    hint.textContent = t("tableTabHint");
    el.appendChild(hint);
  }

  // ── wyrównanie w komórce (Word: Układ tabeli → Wyrównanie): siatka 3×3 + zakres ──────────
  const CELL_V = ["top", "center", "bottom"];
  const CELL_H = ["left", "center", "right"];
  function cellAlignIcon(h, v) {
    const y = { top: [6, 10], center: [10, 14], bottom: [14, 18] }[v];
    const line = (len, yy) => { const x0 = h === "left" ? 5 : h === "right" ? 19 - len : 12 - len / 2; return `<line x1="${x0}" y1="${yy}" x2="${x0 + len}" y2="${yy}"/>`; };
    return ICON(`<rect x="2.5" y="2.5" width="19" height="19" rx="2" stroke-width="1.4" opacity=".55"/>${line(10, y[0])}${line(6, y[1])}`);
  }
  function currentCellAlign() {
    const p = docCaretParagraph(document.activeElement) || (typeof lastDocCaret !== "undefined" ? lastDocCaret?.p : null);
    const td = p?.closest?.("td, th");
    if (!td) return {};
    const va = getComputedStyle(td).verticalAlign;
    const ta = getComputedStyle(p).textAlign;
    return { v: va === "middle" ? "center" : va === "bottom" ? "bottom" : "top", h: ta === "center" ? "center" : ta === "right" || ta === "end" ? "right" : "left" };
  }
  function buildCellAlign(el) {
    popCap(el, t("tableAlignGroup"));
    let scope = "cell";
    const seg = document.createElement("div");
    seg.className = "seg compose-cellalign-scope";
    seg.setAttribute("role", "group");
    seg.setAttribute("aria-label", t("tableAlignScope"));
    [["cell", "tableScopeCell"], ["row", "tableScopeRow"], ["col", "tableScopeCol"], ["table", "tableScopeTable"]].forEach(([v, key]) => {
      const b = document.createElement("button");
      b.type = "button";
      b.dataset.v = v;
      b.textContent = t(key);
      b.classList.toggle("is-on", v === scope);
      b.setAttribute("aria-pressed", String(v === scope));
      b.addEventListener("click", () => {
        scope = v;
        seg.querySelectorAll("button").forEach((x) => { x.classList.toggle("is-on", x === b); x.setAttribute("aria-pressed", String(x === b)); });
      });
      seg.appendChild(b);
    });
    el.appendChild(seg);
    const cur = currentCellAlign();
    const grid = document.createElement("div");
    grid.className = "compose-cellalign";
    grid.setAttribute("role", "group");
    CELL_V.forEach((v) => CELL_H.forEach((h) => {
      const b = document.createElement("button");
      b.type = "button";
      b.className = "tb-btn compose-align";
      const on = cur.v === v && cur.h === h;
      b.classList.toggle("is-on", on);
      b.setAttribute("aria-pressed", String(on));
      const label = `${t(`cellAlignV_${v}`)}, ${t(`cellAlignH_${h}`)}`;
      b.setAttribute("aria-label", label);
      b.dataset.hint = label;
      b.dataset.hintDelay = "0.3";
      b.innerHTML = cellAlignIcon(h, v);
      b.addEventListener("click", () => { closePop(); tableAlign(h, v, scope); });
      grid.appendChild(b);
    }));
    el.appendChild(grid);
    // Kierunek tekstu (Word: Układ tabeli → Kierunek tekstu) — ten sam zakres co wyrównanie
    const td = (activeParagraph() || lastP)?.closest?.("td, th");
    const wm = td ? getComputedStyle(td).writingMode : "horizontal-tb";
    const curDir = /vertical/.test(wm) ? (/rotate\(180/.test(td.style.transform || getComputedStyle(td).transform) || getComputedStyle(td).transform === "matrix(-1, 0, 0, -1, 0, 0)" ? "btLr" : "tbRl") : "lrTb";
    const dirs = document.createElement("div");
    dirs.className = "compose-textdir";
    dirs.setAttribute("role", "group");
    dirs.setAttribute("aria-label", t("tableTextDir"));
    [["lrTb", "textDirH", '<line x1="5" y1="8" x2="19" y2="8"/><line x1="5" y1="12" x2="19" y2="12"/><line x1="5" y1="16" x2="13" y2="16"/>'],
      ["tbRl", "textDirDown", '<line x1="16" y1="5" x2="16" y2="19"/><line x1="12" y1="5" x2="12" y2="19"/><line x1="8" y1="5" x2="8" y2="13"/><polyline points="14 16 16 19 18 16"/>'],
      ["btLr", "textDirUp", '<line x1="8" y1="5" x2="8" y2="19"/><line x1="12" y1="5" x2="12" y2="19"/><line x1="16" y1="11" x2="16" y2="19"/><polyline points="6 8 8 5 10 8"/>']].forEach(([dir, key, svg]) => {
      const b = document.createElement("button");
      b.type = "button";
      b.className = "tb-btn compose-align";
      b.dataset.dir = dir;
      const on = dir === curDir;
      b.classList.toggle("is-on", on);
      b.setAttribute("aria-pressed", String(on));
      b.setAttribute("aria-label", t(key));
      b.dataset.hint = t(key);
      b.dataset.hintDelay = "0.3";
      b.innerHTML = ICON(svg);
      b.addEventListener("click", () => { closePop(); tableTextDir(dir, scope); });
      dirs.appendChild(b);
    });
    popCap(el, t("tableTextDir"));
    el.appendChild(dirs);
  }
  async function tableTextDir(dir, scope) {
    const p = caretParagraph();
    const cell = cellOf(p);
    if (!cell) { toast(t("tableNoCaret"), "info"); return; }
    const serial = dwbDocSerial;
    await applyDocumentEdit({ op: "table", index: resolveParaIndex(p), action: "textDir", dir, scope }).catch((err) => log(`Tabela: ${err.message || err}`, "error"));
    await whenEditable();
    if (!readOnlyMode && !docMoved(serial, false)) focusCell(cell.ti, cell.r, cell.c);
  }
  async function tableAlign(h, v, scope) {
    const p = caretParagraph();
    const cell = cellOf(p);
    if (!cell) { toast(t("tableNoCaret"), "info"); return; }
    const index = resolveParaIndex(p);
    const serial = dwbDocSerial;
    await applyDocumentEdit({ op: "table", index, action: "align", h, v, scope }).catch((err) => log(`Tabela: ${err.message || err}`, "error"));
    await whenEditable();
    if (!readOnlyMode && !docMoved(serial, false)) focusCell(cell.ti, cell.r, cell.c);
  }

  // ── wyrównanie strony w pionie (Word: Ustawienia strony → Układ → Wyrównanie w pionie) ───
  const PAGE_VALIGN = [
    ["top", "pageVAlignTop", '<rect x="5" y="2.5" width="14" height="19" rx="1.5" opacity=".55"/><line x1="8" y1="6" x2="16" y2="6"/><line x1="8" y1="9" x2="14" y2="9"/>'],
    ["center", "pageVAlignCenter", '<rect x="5" y="2.5" width="14" height="19" rx="1.5" opacity=".55"/><line x1="8" y1="10.5" x2="16" y2="10.5"/><line x1="8" y1="13.5" x2="14" y2="13.5"/>'],
    ["both", "pageVAlignBoth", '<rect x="5" y="2.5" width="14" height="19" rx="1.5" opacity=".55"/><line x1="8" y1="6" x2="16" y2="6"/><line x1="8" y1="12" x2="16" y2="12"/><line x1="8" y1="18" x2="14" y2="18"/>'],
    ["bottom", "pageVAlignBottom", '<rect x="5" y="2.5" width="14" height="19" rx="1.5" opacity=".55"/><line x1="8" y1="15" x2="16" y2="15"/><line x1="8" y1="18" x2="14" y2="18"/>'],
  ];
  function buildPageVAlignMenu(el) {
    popCap(el, t("pageVAlign"));
    const p = typeof restoreDocCaret === "function" ? restoreDocCaret() : null;
    const index = p ? resolveParaIndex(p) : 0;
    el.classList.add("compose-pop-valign");
    const items = PAGE_VALIGN.map(([val, key, svg]) => {
      const b = popItem(el, { label: t(key), icon: ICON(svg), onPick: () => runFileEdit({ op: "pageVAlign", index: Math.max(0, index), val }, p ? { paraIndex: index, offset: 0 } : null) });
      b.setAttribute("role", "menuitemradio");
      b.dataset.v = val;
      return b;
    });
    const note = document.createElement("p");
    note.className = "compose-note compose-note-pad";
    note.textContent = t("pageVAlignNote");
    el.appendChild(note);
    // zaznaczenie obecnego ustawienia sekcji (z pliku)
    getDocumentXmlDom(originalFileBytes).then((doc) => {
      const cur = doc ? composeSectionVAlign(doc, index) : "top";
      items.forEach((b) => { b.setAttribute("aria-checked", String(b.dataset.v === cur)); b.classList.toggle("is-current", b.dataset.v === cur); });
    }).catch(() => {});
  }

  // ── przypisy: Wstaw → Przypis dolny / końcowy (jak Word: Odwołania → Wstaw przypis) ──────
  // Odnośnik w miejscu kursora (przy zaznaczeniu — za nim), numer jak w Wordzie, kursor od razu
  // w tekście nowego przypisu na dole strony / na końcu dokumentu.
  function modelOffsetAt(p, node, offset) {
    const pre = document.createRange();
    pre.selectNodeContents(p);
    pre.setEnd(node, offset);
    const tmp = document.createElement("p");
    tmp.appendChild(pre.cloneContents());
    return previewRunsToPlainText(extractRunsFromPreviewParagraph(tmp)).length;
  }
  async function insertNote(kind) {
    const p = caretParagraph();
    if (!p) return;
    if (p.dataset.noteKey) { toast(t("noteInNote"), "info"); return; }
    if (p.dataset.lock) { toast(t(p.dataset.lock), "info"); return; }
    const index = resolveParaIndex(p);
    if (index < 0) return;
    const r = window.getSelection()?.rangeCount ? window.getSelection().getRangeAt(0) : null; // fokus na polu formularza
    const offset = r && p.contains(r.endContainer) ? modelOffsetAt(p, r.endContainer, r.endOffset) : 0;
    let id = 1;
    const serial = dwbDocSerial;
    try {
      await mergeInlineEditsIntoBytes();
      const zip = await loadDocxZipCached(originalFileBytes);
      id = noteNextId(await zip.file(NOTE_PART[kind])?.async("string"), kind);
    } catch (_) { /* id policzy zapis */ }
    await runFileEdit({ op: "noteInsert", kind, index, offset, id }, { paraIndex: index, offset }, serial);
    await whenEditable();
    if (docMoved(serial, false)) return;
    const li = host()?.querySelector(`ol.dwb-notes > li[data-dwb-note="${kind}:${id}"]`);
    const np = li && [...li.children].filter((c) => c.tagName === "P" && /** @type {HTMLElement} */ (c).isContentEditable).pop();
    if (np) {
      np.scrollIntoView({ block: "center" });
      placeCaret(np, Number.MAX_SAFE_INTEGER);
    }
  }

  // ── układ strony: marginesy, orientacja, rozmiar (Word: Układ → Marginesy / Orientacja / Rozmiar) ──
  // Gotowe marginesy jak w polskim Wordzie (twipy; 1 cm = 567). Zmiana dotyczy sekcji z kursorem
  // (w dokumencie z jedną sekcją = całego), „Marginesy niestandardowe…” pozwala wybrać zakres.
  /** @type {[string, string, { top: number, bottom: number, left: number, right: number }][]} */
  const MARGIN_PRESETS = [
    ["normal", "marginNormal", { top: 1418, bottom: 1418, left: 1418, right: 1418 }],
    ["narrow", "marginNarrow", { top: 720, bottom: 720, left: 720, right: 720 }],
    ["moderate", "marginModerate", { top: 1440, bottom: 1440, left: 1080, right: 1080 }],
    ["wide", "marginWide", { top: 1440, bottom: 1440, left: 2880, right: 2880 }],
  ];
  /** @type {[string, number, number][]} */
  const PAPER_SIZES = [["A4", 11906, 16838], ["A5", 8391, 11906], ["Letter", 12240, 15840], ["Legal", 12240, 20160], ["A3", 16838, 23811]];
  const TW_PER_CM = 1440 / 2.54;
  // martwa strefa typowej drukarki (¼ cala) — margines mniejszy = ostrzeżenie (jak Word)
  const PRINTER_MIN_TW = 360;
  const cmText = (tw) => (Math.round(tw / TW_PER_CM * 100) / 100).toLocaleString(currentLang === "en" ? "en-GB" : "pl-PL", { maximumFractionDigits: 2 });
  const sameTw = (a, b) => Math.abs(a - b) <= 6;

  async function pageSetupAtCaret() {
    const p = typeof restoreDocCaret === "function" ? restoreDocCaret() : null;
    const index = p ? Math.max(0, resolveParaIndex(p)) : 0;
    const doc = await getDocumentXmlDom(originalFileBytes);
    return { p, index, cur: doc ? composeSectionPageSetup(doc, index) : null };
  }

  // Wejścia: „＋ Wstaw → Układ strony…”, menu ⋯ i przycisk „Marginesy” w Podglądzie wydruku
  // (openPageSetup — w trybie Czytanie przełącza na Edycję; after = np. przerysuj podgląd).
  let pageSetupAnchor = null;
  let pageSetupAfter = null;
  async function openPageSetup(anchor, after = null, only = null) {
    if (!originalFileBytes) return;
    const serial = dwbDocSerial;
    if (readOnlyMode && typeof appFrame !== "undefined") {
      appFrame.setReadOnly(false);
      await whenEditable();
      // przełączenie trybu poprawia przewinięcie (tekst zostaje w miejscu) — zdarzenie „scroll”
      // przychodzi klatkę później i zamknęłoby świeżo otwarte okienko
      await new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r)));
      if (docMoved(serial)) return;
    }
    pageSetupAnchor = anchor || (layoutBtn && !layoutBtn.closest(".hidden") ? layoutBtn : insertBtn);
    pageSetupAfter = after;
    if (only === "borders") { openPop(pageSetupAnchor, buildPageBordersForm); return; }
    openPop(pageSetupAnchor, only ? async (el) => { await buildPageSetupMenu(el); keepPageSetupPart(el, only); } : buildPageSetupMenu);
  }
  // Jedna część okienka Układ (karta Układ na wstążce, ribbon.js) — sekcje wyznaczają nagłówki .compose-cap
  const PAGE_SETUP_PARTS = { margins: ["pageMargins"], orient: ["pageOrient"], size: ["pageSize"], cols: ["colsCap", "colsCapSel"], valign: ["pageVAlign"], breaks: ["breaksCap"] };
  function keepPageSetupPart(el, only) {
    const caps = (PAGE_SETUP_PARTS[only] || []).map((k) => t(k));
    let keep = false;
    Array.from(el.children).forEach((c) => {
      if (c.classList.contains("compose-cap")) keep = caps.includes(c.textContent);
      if (!keep || /** @type {HTMLElement} */ (c).dataset.pgb) c.remove(); // „Obramowanie strony…” ma na wstążce własny przycisk
    });
  }
  async function runPageSetup(edit, ctx) {
    pageSetupReflowHint();
    await runFileEdit({ op: "pageSetup", index: ctx.index, scope: "section", ...edit }, ctx.p ? caretState(ctx.p) : null);
    const after = pageSetupAfter;
    pageSetupAfter = null;
    after?.();
  }
  // Widok mobilny przekłada tekst na szerokość ekranu — kartek i marginesów tam nie widać
  function pageSetupReflowHint(key = "pageSetupMobileHint") {
    if (typeof dwbPrint !== "undefined" && dwbPrint.isOpen()) return; // w podglądzie wydruku widać od razu
    if (typeof shouldUseMobileReflow === "function" && shouldUseMobileReflow()) toast(t(key), "info");
  }

  // Czy marginesy zostawiają miejsce na tekst (Word odmawia, gdy kolumna byłaby za wąska).
  function marginsFit(m, cur) {
    return cur.w - m.left - m.right >= 1440 && cur.h - m.top - m.bottom >= 1440;
  }

  async function buildPageSetupMenu(el) {
    el.classList.add("compose-pop-insert");
    await mergeInlineEditsIntoBytes().catch(() => {});
    const ctx = await pageSetupAtCaret();
    if (pop?.el !== el || !el.isConnected) return;
    /** @type {Record<string, any>} */
    const cur = ctx.cur || { w: 11906, h: 16838, orient: "portrait", top: 1418, bottom: 1418, left: 1418, right: 1418, sections: 1 };
    const mark = (b, on) => { b.setAttribute("role", "menuitemradio"); b.setAttribute("aria-checked", String(on)); b.classList.toggle("is-current", on); };
    popCap(el, t("pageMargins"));
    let presetHit = false;
    MARGIN_PRESETS.forEach(([key, label, m]) => {
      const desc = m.left === m.top ? t("marginAll", { v: cmText(m.top) }) : t("marginTBLR", { tb: cmText(m.top), lr: cmText(m.left) });
      const b = popItem(el, {
        label: t(label), desc,
        icon: ICON(`<rect x="4" y="2.5" width="16" height="19" rx="1.5"/><rect x="${4 + m.left / 720}" y="${2.5 + m.top / 720}" width="${16 - (m.left + m.right) / 720}" height="${19 - (m.top + m.bottom) / 720}" rx=".4" stroke-dasharray="1.6 1.4"/>`),
        onPick: () => {
          if (!marginsFit(m, cur)) { toast(t("marginTooBig"), "warning"); return; }
          runPageSetup({ margins: m }, ctx);
        },
      });
      b.dataset.preset = key;
      const on = ["top", "bottom", "left", "right"].every((k) => sameTw(m[k], cur[k]));
      if (on) presetHit = true;
      mark(b, on);
    });
    const custom = popItem(el, {
      label: t("marginCustom"),
      desc: t("marginCurrent", { t: cmText(cur.top), b: cmText(cur.bottom), l: cmText(cur.left), r: cmText(cur.right) }),
      icon: ICON('<rect x="4" y="2.5" width="16" height="19" rx="1.5"/><path d="M8 8h8M8 12h5M8 16h6"/>'),
      onPick: () => openPop(pageSetupAnchor || insertBtn, (form) => buildMarginForm(form, ctx, cur)),
    });
    custom.dataset.preset = "custom";
    // marginesy spoza gotowych zestawów (np. z pliku Worda) — zaznaczamy „niestandardowe”, żeby
    // zawsze było widać, które ustawienie jest teraz
    mark(custom, !presetHit);
    popCap(el, t("pageOrient"));
    [["portrait", "orientPortrait", '<rect x="6" y="2.5" width="12" height="19" rx="1.5"/>'], ["landscape", "orientLandscape", '<rect x="2.5" y="6" width="19" height="12" rx="1.5"/>']].forEach(([val, key, svg]) => {
      const b = popItem(el, { label: t(key), icon: ICON(svg), onPick: () => runPageSetup({ orient: val }, ctx) });
      b.dataset.orient = val;
      mark(b, cur.orient === val);
    });
    popCap(el, t("pageSize"));
    PAPER_SIZES.forEach(([name, w, h]) => {
      const b = popItem(el, {
        label: name, desc: `${cmText(w)} × ${cmText(h)} cm`,
        icon: ICON('<path d="M7 2.5h7l4 4v15H7z"/><path d="M14 2.5v4h4"/>'),
        onPick: () => runPageSetup({ size: { w, h } }, ctx),
      });
      b.dataset.size = name;
      mark(b, sameTw(Math.min(cur.w, cur.h), w) && sameTw(Math.max(cur.w, cur.h), h));
    });
    popItem(el, { label: t("pageBorders"), icon: ICON('<rect x="4" y="3" width="16" height="18" stroke-width="3"/><path d="M8.5 9.5h7M8.5 13h7M8.5 16.5h3.5" stroke-width="1.5"/>'), onPick: () => openPop(pageSetupAnchor || insertBtn, buildPageBordersForm) }).dataset.pgb = "open";
    // Word: Układ → Kolumny. Zaznaczenie kilku akapitów — kolumny tylko w nim (podziały ciągłe
    // wokół, jak Word), inaczej sekcja kursora. Linia między kolumnami — przełącznik.
    const cols = cur.cols || { num: 1, sep: false };
    const range = ctx.p ? selectedParagraphIndices(ctx.p) : [];
    const colEdit = (num, sep) => ({ op: "columns", num, sep, index: range.length > 1 ? range[0] : ctx.index, ...(range.length > 1 ? { endIndex: range[range.length - 1] } : {}) });
    const runCols = async (num, sep) => {
      if (range.length > 1 && ctx.p?.closest("td, th, .dwb-tb, header, footer")) { toast(t("sectionBreakNoHere"), "info"); return; }
      pageSetupReflowHint();
      await runFileEdit(colEdit(num, sep), ctx.p ? caretState(ctx.p) : null);
    };
    popCap(el, range.length > 1 ? t("colsCapSel") : t("colsCap"));
    const colIcon = (n) => ICON(Array.from({ length: n }, (_, i) => { const w = (16 - (n - 1) * 2) / n, x = 4 + i * (w + 2); return `<path d="M${x} 5h${w}M${x} 9h${w}M${x} 13h${w}M${x} 17h${w}"/>`; }).join(""));
    [[1, "colsOne"], [2, "colsTwo"], [3, "colsThree"]].forEach(([n, key]) => {
      const b = popItem(el, { label: t(key), icon: colIcon(n), onPick: () => runCols(n, cols.sep) });
      b.dataset.cols = String(n);
      mark(b, range.length < 2 && cols.num === n);
    });
    if (cols.num > 1 && range.length < 2) {
      const b = popItem(el, { label: t("colsLine"), icon: ICON('<path d="M4 6h6M4 10h6M4 14h6M14 6h6M14 10h6M14 14h6"/><line x1="12" y1="4" x2="12" y2="18"/>'), onPick: () => runCols(cols.num, !cols.sep) });
      b.dataset.cols = "sep";
      b.setAttribute("role", "menuitemcheckbox");
      b.setAttribute("aria-checked", String(cols.sep));
      b.classList.toggle("is-current", cols.sep);
    }
    // Word: Ustawienia strony → Układ → Wyrównanie w pionie — w tym samym okienku (dawniej w „Wstaw”)
    buildPageVAlignMenu(el);
    // Word: Układ → Podziały — podział strony i podziały sekcji (inna orientacja / marginesy / nagłówki dalej)
    popCap(el, t("breaksCap"));
    popItem(el, { label: t("insertPageBreak"), desc: "Ctrl/⌘+Enter", icon: ICON('<path d="M6 3h12v6H6z"/><path d="M6 21v-6h12v6"/><line x1="3" y1="12" x2="21" y2="12" stroke-dasharray="2 2"/>'), onPick: () => { closePop(); insertPageBreak(); } }).dataset.brk = "page";
    popItem(el, { label: t("insertColumnBreak"), desc: t("insertColumnBreakDesc"), icon: ICON('<path d="M4 4h6v16H4z"/><path d="M14 4h6v16h-6z"/><line x1="12" y1="3" x2="12" y2="21" stroke-dasharray="2 2"/>'), onPick: () => { closePop(); insertColumnBreak(); } }).dataset.brk = "column";
    popItem(el, { label: t("sectionNextPage"), desc: t("sectionNextPageDesc"), icon: ICON('<path d="M6 3h12v6H6z"/><path d="M6 21v-6h12v6"/><line x1="3" y1="12" x2="21" y2="12"/><line x1="3" y1="12" x2="7" y2="10"/>'), onPick: () => { closePop(); insertSectionBreak("nextPage"); } }).dataset.brk = "nextPage";
    popItem(el, { label: t("sectionContinuous"), desc: t("sectionContinuousDesc"), icon: ICON('<line x1="5" y1="6" x2="19" y2="6"/><line x1="5" y1="18" x2="19" y2="18"/><line x1="3" y1="12" x2="21" y2="12"/><line x1="3" y1="12" x2="7" y2="10"/>'), onPick: () => { closePop(); insertSectionBreak("continuous"); } }).dataset.brk = "continuous";
  }

  async function insertColumnBreak() {
    const p = caretParagraph();
    if (!p) return;
    if (p.closest("td, th, .dwb-tb, header, footer")) { toast(t("sectionBreakNoHere"), "info"); return; }
    const index = resolveParaIndex(p);
    if (index < 0) return;
    const { before, after } = textAround(p);
    let edit;
    if (!after) edit = { op: "columnBreak", index, mode: "after" };
    else if (!before) edit = { op: "columnBreak", index, mode: "before" };
    else {
      const tail = splitParagraphDomAtCaret(p);
      if (!tail) return;
      const beforeRuns = extractRunsFromPreviewParagraph(p);
      const afterRuns = extractRunsFromPreviewParagraph(tail);
      mergeParagraphDom(p, tail);
      edit = { op: "columnBreak", index, mode: "split", beforeRuns, afterRuns };
    }
    await runFileEdit(edit, { paraIndex: index + 2, offset: 0 });
  }

  // Wymiary kolumny i wiersza tabeli z okna (dotyk i klawiatura, bez przeciągania myszą)
  async function openTableSizeForm(anchor) {
    const p = caretParagraph();
    const cell = p && cellOf(p);
    if (!cell) { toast(t("tableNoCaret"), "info"); return; }
    const serial = dwbDocSerial;
    await mergeInlineEditsIntoBytes().catch(() => {});
    const doc = await getDocumentXmlDom(originalFileBytes).catch(() => null);
    if (docMoved(serial)) return;
    const xp = doc && collectParagraphElements(doc.documentElement, "all")[resolveParaIndex(p)];
    const cInfo = xp && composeCellOf(xp);
    if (!cInfo) return;
    const gridEl = composeDirectChild(cInfo.tbl, "tblGrid");
    const gridCols = gridEl ? Array.from(gridEl.childNodes).filter((n) => n.localName === "gridCol") : [];
    const widths = gridCols.map((g) => parseInt(g.getAttributeNS(W_NS, "w") || g.getAttribute("w:w") || "0", 10) || 1440);
    const colIdx = Math.max(0, Math.min(widths.length - 1, cInfo.gridCol));
    const curColTw = widths[colIdx] || 1440;
    const trPr = composeDirectChild(cInfo.tr, "trPr");
    const trH = trPr && composeDirectChild(trPr, "trHeight");
    const curRowTw = parseInt(trH?.getAttributeNS(W_NS, "val") || trH?.getAttribute("w:val") || "0", 10) || 0;

    openPop(anchor || tableBtn, (el) => {
      el.classList.add("compose-pop-form");
      el.setAttribute("role", "dialog");
      el.setAttribute("aria-label", t("tableSizeTitle"));
      el.innerHTML = `<div class="compose-cap"></div>
        <div class="mf-grid">
          <label class="compose-field"><span data-k="tableColWidthCm"></span><input type="text" class="ts-colw" inputmode="decimal" autocomplete="off" data-autofocus="1"></label>
          <label class="compose-field"><span data-k="tableRowHeightCm"></span><input type="text" class="ts-rowh" inputmode="decimal" autocomplete="off"></label>
        </div>
        <p class="compose-note mf-warn is-error" role="alert" hidden></p>
        <div class="compose-actions"><span class="compose-actions-gap"></span><button type="button" class="btn ts-cancel"></button><button type="button" class="btn primary ts-ok"></button></div>`;
      el.querySelector(".compose-cap").textContent = t("tableSizeTitle");
      el.querySelectorAll("[data-k]").forEach((s) => { s.textContent = t(s.dataset.k); });
      el.querySelector(".ts-colw").defaultValue = cmText(curColTw);
      el.querySelector(".ts-rowh").defaultValue = curRowTw ? cmText(curRowTw) : "";
      el.querySelector(".ts-rowh").placeholder = t("tableRowHeightAuto");
      el.querySelector(".ts-cancel").textContent = t("linkCancel");
      el.querySelector(".ts-cancel").addEventListener("click", () => closePop());
      const ok = el.querySelector(".ts-ok");
      ok.textContent = t("layoutApply");
      const submit = async () => {
        const wCm = parseNum(el.querySelector(".ts-colw").value);
        const hStr = el.querySelector(".ts-rowh").value.trim();
        const hCm = hStr ? parseNum(hStr) : NaN;
        // wartość wczytana z pliku może być spoza zakresu, więc sprawdzamy tylko zmienioną
        const bad = [[".ts-colw", "tableColWidthBad", wCm >= 0.4 && wCm <= 30], [".ts-rowh", "tableRowHeightBad", !hStr || (hCm >= 0.2 && hCm <= 30)]]
          .find(([sel, , good]) => !good && el.querySelector(sel).value !== el.querySelector(sel).defaultValue);
        if (bad) {
          const warn = el.querySelector(".mf-warn");
          warn.hidden = false;
          warn.textContent = t(bad[1]);
          el.querySelector(bad[0]).focus();
          return;
        }
        closePop();
        if (Number.isFinite(wCm) && wCm >= 0.4 && wCm <= 30 && widths.length) {
          const next = widths.slice();
          next[colIdx] = Math.round(wCm * TW_PER_CM);
          await tableAction("colWidths", { widths: next });
        }
        if (!docMoved(serial) && Number.isFinite(hCm) && hCm >= 0.2 && hCm <= 30) {
          await tableAction("rowHeight", { height: Math.round(hCm * TW_PER_CM) });
        }
      };
      ok.addEventListener("click", submit);
      el.addEventListener("keydown", (e) => { if (e.key === "Enter" && e.target.closest("input")) { e.preventDefault(); submit(); } });
    });
  }
  // podział sekcji w miejscu kursora (jak podział strony: tekst za kursorem idzie do nowej sekcji)
  async function insertSectionBreak(kind) {
    const p = caretParagraph();
    if (!p) return;
    if (p.closest("td, th, .dwb-tb, header, footer")) { toast(t("sectionBreakNoHere"), "info"); return; }
    const index = resolveParaIndex(p);
    if (index < 0) return;
    const { before, after } = textAround(p);
    let edit;
    if (!after) edit = { op: "sectionBreak", index, kind, mode: "after" };
    else if (!before) edit = { op: "sectionBreak", index, kind, mode: "before" };
    else {
      const tail = splitParagraphDomAtCaret(p);
      if (!tail) return;
      const beforeRuns = extractRunsFromPreviewParagraph(p);
      const afterRuns = extractRunsFromPreviewParagraph(tail);
      mergeParagraphDom(p, tail);
      edit = { op: "sectionBreak", index, kind, mode: "split", beforeRuns, afterRuns };
    }
    const serial = dwbDocSerial;
    const n = await applyDocumentEdit(edit, {}).catch(() => 0);
    if (docMoved(serial, false)) return;
    pendingInlineCursor = null;
    if (n) {
      await whenEditable();
      if (docMoved(serial, false)) return;
      focusParagraphAtOffset(edit.mode === "before" ? index + 1 : index + 1, 0);
      toastUndoable(t("sectionBreakDone"));
    }
  }

  function buildMarginForm(el, ctx, cur) {
    el.classList.add("compose-pop-form", "compose-pop-margins");
    el.innerHTML = `<div class="compose-cap"></div>
      <div class="mf-grid">
        ${["top", "bottom", "left", "right"].map((k) => `<label class="compose-field"><span></span><input type="text" class="mf-${k}" inputmode="decimal" autocomplete="off" enterkeyhint="done"></label>`).join("")}
      </div>
      <label class="compose-field mf-scope-field"><span></span><select class="mf-scope"></select></label>
      <p class="compose-note mf-warn" hidden></p>
      <div class="compose-actions"><span class="compose-actions-gap"></span><button type="button" class="btn lf-cancel"></button><button type="button" class="btn primary lf-ok"></button></div>`;
    el.querySelector(".compose-cap").textContent = t("marginCustomTitle");
    const keys = ["top", "bottom", "left", "right"];
    const labels = el.querySelectorAll(".mf-grid .compose-field > span");
    keys.forEach((k, i) => {
      labels[i].textContent = t(`margin_${k}`);
      const inp = el.querySelector(`.mf-${k}`);
      inp.value = cmText(cur[k]); // przecinek po polsku; przyjmujemy też kropkę
      if (i === 0) inp.dataset.autofocus = "1";
    });
    el.querySelector(".mf-scope-field > span").textContent = t("marginScope");
    const scope = el.querySelector(".mf-scope");
    scope.appendChild(new Option(t("marginScopeAll"), "all"));
    if (cur.sections > 1) scope.appendChild(new Option(t("marginScopeSection"), "section"));
    el.querySelector(".mf-scope-field").hidden = cur.sections <= 1;
    const warn = el.querySelector(".mf-warn");
    const read = () => Object.fromEntries(keys.map((k) => [k, Math.round(parseFloat(String(el.querySelector(`.mf-${k}`).value).replace(",", ".")) * TW_PER_CM)]));
    const check = () => {
      const m = read();
      const bad = keys.some((k) => !Number.isFinite(m[k]) || m[k] < 0);
      const tight = !bad && keys.some((k) => m[k] < PRINTER_MIN_TW);
      warn.hidden = !(bad || tight || !marginsFit(m, cur));
      warn.textContent = bad ? t("marginBad") : !marginsFit(m, cur) ? t("marginTooBig") : t("marginPrinterWarn");
      warn.classList.toggle("is-error", bad || !marginsFit(m, cur));
      return !bad && marginsFit(m, cur);
    };
    el.addEventListener("input", check);
    check();
    el.querySelector(".lf-cancel").textContent = t("linkCancel");
    el.querySelector(".lf-cancel").addEventListener("click", () => closePop());
    const ok = el.querySelector(".lf-ok");
    ok.textContent = t("marginApply");
    const submit = () => {
      if (!check()) return;
      closePop();
      pageSetupReflowHint();
      const after = pageSetupAfter;
      pageSetupAfter = null;
      runFileEdit({ op: "pageSetup", index: ctx.index, scope: scope.value || "all", margins: read() }, ctx.p ? caretState(ctx.p) : null).then(() => after?.());
    };
    ok.addEventListener("click", submit);
    el.addEventListener("keydown", (e) => { if (e.key === "Enter" && e.target.closest("input")) { e.preventDefault(); submit(); } });
  }

  // ── obramowanie strony (w:pgBorders; Word: Obramowanie i cieniowanie → Obramowanie strony) ──
  const lineSizes = (/** @type {number[]} */ list) => list.map((v) => /** @type {[number, string]} */ ([v, `${fmtN(v / 8)} pt`]));
  async function buildPageBordersForm(el) {
    el.classList.add("compose-pop-form", "compose-pop-pgb");
    await mergeInlineEditsIntoBytes().catch(() => {});
    const ctx = await pageSetupAtCaret();
    const [doc, evenOdd] = await Promise.all([
      getDocumentXmlDom(originalFileBytes).catch(() => null),
      loadDocxZipCached(originalFileBytes).then(composeEvenOddOn).catch(() => false),
      dwbPageBreaks.prepare(), // czy ramka obejmuje nagłówek i stopkę; w Widoku mobilnym nikt inny tego nie czyta
    ]);
    if (pop?.el !== el || !el.isConnected) return;
    /** @type {Record<string, any>} */
    const page = ctx.cur || { w: 11906, h: 16838, top: 1418, bottom: 1418, left: 1418, right: 1418, sections: 1 };
    const info = doc ? composeSectionPageBorders(doc, ctx.index, evenOdd) : { borders: null, art: false, artAny: false, header: null, footer: null };
    const cur = info.borders;
    const line = /** @type {any} */ (cur && dwbPageBorders.SIDES.map((s) => cur.sides[s]).find((s) => s && !s.art)); // pierwszy bok z linią
    const start = {
      sides: dwbPageBorders.SIDES.filter((s) => cur?.sides[s]), val: line?.val || "single", sz: line?.sz || 4, color: line?.color || "auto",
      space: line ? line.space : 24, from: line ? cur.from : "page", shadow: !!line?.shadow, display: cur?.display || "allPages",
    };
    const state = { ...start, sides: new Set(start.sides) };
    // Ramki artystycznej nie da się pokazać w polach, więc „Ramka” wybrana na niej nie różni się od stanu na starcie:
    // liczy się samo ruszenie okienka
    let touched = false, spaceTyped = false;
    el.addEventListener("input", () => { touched = true; }, true);
    el.addEventListener("change", () => { touched = true; }, true);
    el.setAttribute("aria-label", t("pageBordersTitle"));
    el.innerHTML = `<div class="compose-cap"></div>
      <div class="pgb-top"><div class="pgb-prev" aria-hidden="true"><div class="pgb-sheet"><i class="pgb-text"></i></div></div>
        <div class="pgb-set"><div class="seg pgb-presets" role="group"></div><div class="pb-sides pgb-sides" role="group"></div></div></div>
      <div class="mf-grid">
        <label class="compose-field"><span data-k="paraBorderStyleLabel"></span><select class="pgb-val"></select></label>
        <label class="compose-field"><span data-k="paraBorderWidthLabel"></span><select class="pgb-sz"></select></label>
        <label class="compose-field"><span data-k="pageBordersFrom"></span><select class="pgb-from"></select></label>
        <label class="compose-field"><span data-k="pageBordersSpace"></span><input type="number" class="pgb-space" min="0" max="31" step="1" inputmode="numeric" enterkeyhint="done"></label>
      </div>
      <div class="compose-subcap" data-k="paraBorderColorLabel"></div>
      <div class="color-grid pgb-colors"></div>
      <label class="compose-field"><span data-k="marginScope"></span><select class="pgb-scope"></select></label>
      <p class="compose-note mf-warn pgb-art" hidden></p>
      <p class="compose-note mf-warn pgb-warn" role="status" hidden></p>
      <div class="compose-actions"><span class="compose-actions-gap"></span><button type="button" class="btn pgb-cancel"></button><button type="button" class="btn primary pgb-ok"></button></div>`;
    const $ = (/** @type {string} */ c) => /** @type {any} */ (el.querySelector(c));
    $(".compose-cap").textContent = t("pageBordersTitle");
    el.querySelectorAll("[data-k]").forEach((/** @type {HTMLElement} */ s) => { s.textContent = t(s.dataset.k); });

    /** @type {[string, string, () => void][]} */
    const presets = [
      ["none", "paraBorderPresetNone", () => { state.sides.clear(); state.shadow = false; }],
      ["box", "paraBorderPresetBox", () => { state.sides = new Set(dwbPageBorders.SIDES); state.shadow = false; }],
      ["shadow", "pageBordersShadow", () => { state.sides = new Set(dwbPageBorders.SIDES); state.shadow = true; }],
    ];
    presets.forEach(([id, k, fn]) => {
      const b = document.createElement("button");
      b.type = "button";
      b.dataset.preset = b.dataset.val = id;
      b.textContent = t(k);
      b.addEventListener("click", () => { touched = true; fn(); sync(); });
      $(".pgb-presets").appendChild(b);
    });
    $(".pgb-presets").setAttribute("aria-label", t("pageBordersPreset"));
    $(".pgb-sides").setAttribute("aria-label", t("paraBorderSidesLabel"));
    /** @type {[any, string][]} */ ([["top", "paraBorderTop"], ["bottom", "paraBorderBottom"], ["left", "paraBorderLeft"], ["right", "paraBorderRight"]]).forEach(([s, k]) => {
      const lbl = document.createElement("label");
      lbl.className = "compose-check";
      lbl.innerHTML = `<input type="checkbox" data-side="${s}"><span></span>`;
      lbl.querySelector("span").textContent = t(k);
      lbl.querySelector("input").addEventListener("change", (e) => { if (/** @type {HTMLInputElement} */ (e.target).checked) state.sides.add(s); else state.sides.delete(s); sync(); });
      $(".pgb-sides").appendChild(lbl);
    });
    // wartość z pliku spoza listy (np. „cienka i gruba”, 9 pt) zostaje do wyboru, żeby zmiana koloru jej nie podmieniła
    const fill = (sel, list, value) => {
      list.forEach(([v, label]) => sel.appendChild(new Option(label, String(v))));
      if (!list.some(([v]) => String(v) === String(value))) sel.appendChild(new Option(sel === $(".pgb-sz") ? `${fmtN(value / 8)} pt` : t("pageBordersOther"), String(value)));
      sel.value = String(value);
    };
    fill($(".pgb-val"), [["single", t("paraBorderSingle")], ["double", t("paraBorderDouble")], ["dashed", t("paraBorderDashed")], ["dotted", t("paraBorderDotted")]], state.val);
    fill($(".pgb-sz"), lineSizes([4, 6, 8, 12, 18, 24, 36, 48]), state.sz);
    fill($(".pgb-from"), [["page", t("pageBordersFromPage")], ["text", t("pageBordersFromText")]], state.from);
    $(".pgb-space").value = String(state.space);
    $(".pgb-val").addEventListener("change", (e) => { state.val = e.target.value; sync(); });
    $(".pgb-sz").addEventListener("change", (e) => { state.sz = Number(e.target.value); sync(); });
    $(".pgb-from").addEventListener("change", (e) => {
      // domyślny odstęp idzie za wyborem (24 pt od strony, 4 pt od tekstu); wpisany ręcznie zostaje
      if (!spaceTyped && state.space === (state.from === "page" ? 24 : 4)) { state.space = e.target.value === "page" ? 24 : 4; $(".pgb-space").value = String(state.space); }
      state.from = e.target.value;
      sync();
    });
    $(".pgb-space").addEventListener("input", (e) => { spaceTyped = true; state.space = Math.max(0, Math.min(31, parseInt(e.target.value, 10) || 0)); sync(); });
    $(".pgb-space").addEventListener("change", (e) => { e.target.value = String(state.space); });
    borderPalette().forEach(([val, name, hex]) => {
      const sw = swatch(hex, name, () => { touched = true; state.color = val; sync(); }, "", true);
      sw.dataset.val = val;
      $(".pgb-colors").appendChild(sw);
    });
    const many = page.sections > 1;
    const scope = $(".pgb-scope");
    scope.appendChild(new Option(t("marginScopeAll"), "all"));
    if (many) scope.appendChild(new Option(t("marginScopeSection"), "section"));
    scope.appendChild(new Option(t(many ? "pageBordersFirstSect" : "pageBordersFirst"), "firstPage"));
    scope.appendChild(new Option(t(many ? "pageBordersNotFirstSect" : "pageBordersNotFirst"), "notFirstPage"));
    const startScope = start.sides.length && start.display !== "allPages" ? start.display : many ? "section" : "all";
    scope.value = startScope;
    scope.addEventListener("change", () => sync());

    const looks = /** @type {const} */ (["val", "sz", "space", "color", "shadow"]);
    const changed = () => (touched && info.art) || state.from !== start.from || looks.some((k) => state[k] !== start[k]) || scope.value !== startScope
      || state.sides.size !== start.sides.length || start.sides.some((s) => !state.sides.has(s));
    // „Cały dokument” przy wielu sekcjach: wszędzie to samo, także pola nieruszone tutaj
    const kept = () => (scope.value === "all" && many ? [] : looks.filter((x) => state[x] === start[x]));
    // Bok po zapisie (te same zasady co applyPageBordersInXml): linia z pliku zachowuje pola, których tu nie ruszono
    const sideAfter = (/** @type {PageSide} */ s) => {
      const old = cur?.sides[s];
      if (old?.art && !changed()) return old;
      return { val: state.val, sz: state.sz, space: state.space, color: state.color, shadow: state.shadow, art: false,
        ...(old && !old.art ? Object.fromEntries(kept().map((x) => [x, old[x]])) : {}) };
    };
    el.dwbState = () => JSON.stringify([{ ...state, sides: [...state.sides].sort() }, scope.value, touched && info.art]);
    const pxOf = (/** @type {number} */ tw) => tw / 1440 * 96;
    const sheet = $(".pgb-sheet");
    const k = Math.min(104 / pxOf(page.w), 124 / pxOf(page.h)); // miniatura prawdziwej kartki
    Object.assign(sheet.style, { width: `${pxOf(page.w)}px`, height: `${pxOf(page.h)}px`, transform: `scale(${k})` });
    Object.assign($(".pgb-prev").style, { width: `${pxOf(page.w) * k}px`, height: `${pxOf(page.h) * k}px` });
    Object.assign($(".pgb-text").style, { inset: `${pxOf(page.top)}px ${pxOf(page.right)}px ${pxOf(page.bottom)}px ${pxOf(page.left)}px` });
    function sync() {
      const around = dwbPageBreaks.around();
      const inset = (/** @type {number} */ margin, /** @type {number | null} */ hf, /** @type {boolean} */ on) => pxOf(hf != null && on ? Math.min(margin, hf) : margin);
      const text = { top: inset(page.top, info.header, around.header), bottom: inset(page.bottom, info.footer, around.footer), left: pxOf(page.left), right: pxOf(page.right) };
      /** @type {any} */
      const b = { display: "allPages", from: state.from, back: false, sides: {} };
      state.sides.forEach((s) => { b.sides[s] = sideAfter(s); });
      sheet.querySelector(".dwb-page-frame")?.remove();
      // w miniaturze cienka linia ma być widoczna: co najmniej 1 px na ekranie
      const seen = { ...b, sides: Object.fromEntries(Object.entries(b.sides).map(([s, v]) => [s, { .../** @type {any} */ (v), sz: Math.max(/** @type {any} */ (v).sz, 6 / k) }])) };
      const f = dwbPageBorders.frame(seen, { top: 0, height: pxOf(page.h), text });
      if (f) sheet.appendChild(f);
      const preset = info.art && !changed() ? "" : !state.sides.size ? "none" : state.sides.size < 4 ? "" : state.shadow ? "shadow" : "box";
      el.querySelectorAll(".pgb-presets button").forEach((/** @type {HTMLElement} */ x) => { x.classList.toggle("is-on", x.dataset.preset === preset); x.setAttribute("aria-pressed", String(x.dataset.preset === preset)); });
      el.querySelectorAll("[data-side]").forEach((/** @type {HTMLInputElement} */ x) => { x.checked = state.sides.has(/** @type {any} */ (x.dataset.side)); });
      el.querySelectorAll(".pgb-colors .color-swatch").forEach((/** @type {HTMLElement} */ x) => { const on = x.dataset.val === state.color; x.classList.toggle("is-current", on); x.setAttribute("aria-pressed", String(on)); });
      const artHit = scope.value === "all" ? info.artAny : info.art;
      $(".pgb-art").hidden = !artHit;
      $(".pgb-art").textContent = artHit ? t(changed() ? "pageBordersArtWarn" : "pageBordersArtNote") : "";
      const near = dwbPageBorders.nearEdge(b, text, pxOf(PRINTER_MIN_TW));
      $(".pgb-warn").hidden = !near;
      $(".pgb-warn").textContent = near ? t("pageBordersPrinterWarn") : "";
    }
    sync();
    $(".pgb-cancel").textContent = t("linkCancel");
    $(".pgb-cancel").addEventListener("click", () => closePop());
    const ok = $(".pgb-ok");
    ok.textContent = t("layoutApply");
    ok.dataset.autofocus = "1";
    const submit = async () => {
      const dirty = changed();
      closePop();
      if (!dirty) return; // bez zmian plik zostaje co do bajtu (także ramka artystyczna)
      const all = scope.value === "all";
      if (state.sides.size) pageSetupReflowHint("pageBordersMobileHint");
      const after = pageSetupAfter;
      pageSetupAfter = null;
      await runFileEdit({
        op: "pageBorders", index: ctx.index, scope: all ? "all" : "section", display: all || scope.value === "section" ? "allPages" : scope.value,
        from: state.from, sides: [...state.sides], val: state.val, sz: state.sz, space: state.space, color: state.color, shadow: state.shadow,
        keep: kept(),
      }, ctx.p ? caretState(ctx.p) : null);
      after?.();
    };
    ok.addEventListener("click", submit);
    el.addEventListener("keydown", (/** @type {KeyboardEvent} */ e) => { if (e.key === "Enter" && /** @type {Element} */ (e.target).closest("input")) { e.preventDefault(); submit(); } });
  }

  // ── odstępy i wcięcia akapitu (Word: Interlinia i odstępy akapitu, Akapit → Wcięcia i odstępy) ──
  // Szybkie pozycje działają od razu; „Odstępy i wcięcia…” — formularz z polami jak okno Akapit.
  // Wartości w okienku to wartości EFEKTYWNE (styl, lista, akapit) — composeParaLayout.
  const spacingBtn = document.getElementById("fmtSpacingBtn");
  let spacingAnchor = spacingBtn;
  const LINE_PRESETS = [240, 276, 360, 480, 600, 720]; // 1,0 · 1,15 · 1,5 · 2,0 · 2,5 · 3,0
  const INDENT_STEP_TW = 709; // 1,25 cm (domyślny tabulator Worda)
  const numLocale = () => (currentLang === "en" ? "en-GB" : "pl-PL");
  const fmtN = (v, d = 2) => (Math.round(v * 10 ** d) / 10 ** d).toLocaleString(numLocale(), { maximumFractionDigits: d });
  const ptText = (tw) => fmtN(tw / 20, 1);
  const lineText = (line) => (line / 240).toLocaleString(numLocale(), { minimumFractionDigits: 1, maximumFractionDigits: 2 });
  const parseNum = (v) => { const n = parseFloat(String(v ?? "").trim().replace(/\s/g, "").replace(",", ".")); return Number.isFinite(n) ? n : NaN; };

  async function layoutAtCaret() {
    const p = caretParagraph();
    if (!p) return null;
    const indices = selectedParagraphIndices(p);
    const serial = dwbDocSerial;
    await mergeInlineEditsIntoBytes().catch(() => {});
    const layouts = await composeParaLayoutsFromBytes(originalFileBytes, indices).catch(() => []);
    if (docMoved(serial)) return null;
    return { p, indices, cur: layouts.find(Boolean) || { ...COMPOSE_LAYOUT_ZERO } };
  }
  function runLayout(ctx, patch) {
    return runFileEdit({ op: "paraFormat", indices: ctx.indices, ...patch }, caretState(ctx.p));
  }
  function stepIndent(ctx, dir) {
    // w liście „Zwiększ wcięcie” = poziom punktu głębiej (jak w Wordzie)
    if (typeof isListParagraph === "function" && isListParagraph(ctx.p)) return changeListLevel(dir);
    return runLayout(ctx, { indentDelta: dir * INDENT_STEP_TW });
  }

  async function buildSpacingMenu(el) {
    el.classList.add("compose-pop-insert", "compose-pop-spacing");
    const ctx = await layoutAtCaret();
    if (!ctx) { closePop(); return; }
    const { cur } = ctx;
    const mark = (b, on) => { b.setAttribute("role", "menuitemradio"); b.setAttribute("aria-checked", String(on)); b.classList.toggle("is-current", on); };
    const lineIcon = (gap) => ICON(`<line x1="5" y1="${12 - gap}" x2="19" y2="${12 - gap}"/><line x1="5" y1="${12 + gap}" x2="19" y2="${12 + gap}"/>`);
    popCap(el, t("lineSpacing"));
    LINE_PRESETS.forEach((line) => {
      const b = popItem(el, { label: lineText(line), icon: lineIcon(Math.min(8, 2 + (line - 240) / 80)), onPick: () => runLayout(ctx, { spacing: { line, lineRule: "auto" } }) });
      b.dataset.line = String(line);
      mark(b, cur.lineRule === "auto" && Math.abs(cur.line - line) <= 3);
    });
    const before = cur.before > 0, after = cur.after > 0;
    popItem(el, {
      label: t(before ? "spaceBeforeRemove" : "spaceBeforeAdd"),
      icon: ICON('<path d="M12 3v6M9 6l3-3 3 3"/><line x1="5" y1="13" x2="19" y2="13"/><line x1="5" y1="18" x2="19" y2="18"/>'),
      onPick: () => runLayout(ctx, { spacing: { before: before ? 0 : 240 } }),
    }).dataset.space = "before";
    popItem(el, {
      label: t(after ? "spaceAfterRemove" : "spaceAfterAdd"),
      icon: ICON('<line x1="5" y1="6" x2="19" y2="6"/><line x1="5" y1="11" x2="19" y2="11"/><path d="M12 15v6M9 18l3 3 3-3"/>'),
      onPick: () => runLayout(ctx, { spacing: { after: after ? 0 : 240 } }),
    }).dataset.space = "after";
    popCap(el, t("indentCap"));
    popItem(el, {
      label: t("indentMore"), desc: t("indentStepDesc"),
      icon: ICON('<line x1="11" y1="6" x2="21" y2="6"/><line x1="11" y1="12" x2="21" y2="12"/><line x1="11" y1="18" x2="21" y2="18"/><path d="m3 9 3 3-3 3"/>'),
      onPick: () => stepIndent(ctx, 1),
    }).dataset.indent = "more";
    popItem(el, {
      label: t("indentLess"),
      icon: ICON('<line x1="11" y1="6" x2="21" y2="6"/><line x1="11" y1="12" x2="21" y2="12"/><line x1="11" y1="18" x2="21" y2="18"/><path d="M7 9l-3 3 3 3"/>'),
      onPick: () => stepIndent(ctx, -1),
    }).dataset.indent = "less";
    popItem(el, {
      label: t("spacingMore"),
      desc: t("spacingSummary", { b: ptText(cur.before), a: ptText(cur.after), i: cmText(cur.left) }),
      icon: ICON('<rect x="4" y="3" width="16" height="18" rx="2"/><path d="M8 8h8M10 12h6M8 16h8"/>'),
      onPick: () => openPop(spacingAnchor, (form) => buildLayoutForm(form, ctx)),
    }).dataset.more = "1";
    popItem(el, {
      label: t("paraBorderBtn"),
      icon: ICON('<rect x="4" y="4" width="16" height="16" rx="1.5"/><path d="M8 9h8M8 13h6"/>'),
      onPick: () => openPop(spacingAnchor, (form) => buildParaBorderForm(form, ctx)),
    }).dataset.pborder = "1";
    // Tabulatory… (jak przycisk „Tabulatory” w oknie Akapit w Wordzie)
    const stops = await composeTabsFromBytes(originalFileBytes, ctx.indices[0]).catch(() => []);
    popItem(el, {
      label: t("tabsMore"),
      desc: stops.length ? stops.map((x) => `${cmText(x.pos)} cm`).slice(0, 4).join(" · ") + (stops.length > 4 ? " …" : "") : t("tabsNone"),
      icon: ICON('<line x1="3" y1="20" x2="21" y2="20"/><path d="M7 20v-6h4"/><path d="M15 20v-6"/><path d="M13 14h4"/><line x1="4" y1="9" x2="20" y2="9" stroke-dasharray="1.5 2.5"/>'),
      onPick: () => openPop(spacingAnchor, (form) => buildTabsForm(form, ctx, stops)),
    }).dataset.tabs = "1";
  }

  // Okno „Tabulatory” (Word: Akapit → Tabulatory): lista tabulatorów akapitu, klik = do pól;
  // pozycja (cm), wyrównanie, wypełnienie → „Ustaw” (ta sama pozycja = zamiana), ✕, „Usuń wszystkie”;
  // OK zapisuje (op „tabsSet” — jeden krok Cofnij), Anuluj nic nie zmienia.
  function buildTabsForm(el, ctx, initial) {
    let stops = initial.map((x) => ({ ...x }));
    el.classList.add("compose-pop-form", "compose-pop-tabs");
    el.innerHTML = `<div class="compose-cap"></div>
      <ul class="tabs-list" role="list"></ul>
      <div class="mf-grid">
        <label class="compose-field"><span data-k="tabsPos"></span><input type="text" class="tf-pos" inputmode="decimal" autocomplete="off" enterkeyhint="done"></label>
        <label class="compose-field"><span data-k="tabsAlign"></span><select class="tf-align"></select></label>
        <label class="compose-field"><span data-k="tabsLeader"></span><select class="tf-leader"></select></label>
        <div class="compose-field tabs-set-cell"><button type="button" class="btn tf-set"></button></div>
      </div>
      <p class="compose-note mf-warn is-error" hidden></p>
      <div class="compose-actions"><button type="button" class="btn tf-clear"></button><span class="compose-actions-gap"></span><button type="button" class="btn tf-cancel"></button><button type="button" class="btn primary tf-ok"></button></div>`;
    el.querySelector(".compose-cap").textContent = t("tabsTitle");
    el.querySelectorAll("[data-k]").forEach((x) => { x.textContent = t(x.dataset.k); });
    const $ = (c) => el.querySelector(c);
    const ALIGN = [["left", "tabsLeft"], ["center", "tabsCenter"], ["right", "tabsRight"], ["decimal", "tabsDecimal"]];
    const LEAD = [["none", "tabsLeadNone"], ["dot", null, "……………"], ["hyphen", null, "------------"], ["underscore", null, "______"]];
    ALIGN.forEach(([v, k]) => $(".tf-align").appendChild(new Option(t(k), v)));
    LEAD.forEach(([v, k, txt]) => $(".tf-leader").appendChild(new Option(k ? t(k) : txt, v)));
    const list = $(".tabs-list");
    const alignName = (a) => t((ALIGN.find((x) => x[0] === a) || ALIGN[0])[1]);
    const leadName = (l) => { const x = LEAD.find((y) => y[0] === l); return x && x[0] !== "none" ? x[2] : ""; };
    const draw = () => {
      list.replaceChildren();
      if (!stops.length) { const li = document.createElement("li"); li.className = "tabs-empty"; li.textContent = t("tabsEmpty"); list.appendChild(li); }
      stops.forEach((x) => {
        const li = document.createElement("li");
        const pick = document.createElement("button");
        pick.type = "button";
        pick.className = "tabs-row";
        pick.textContent = `${cmText(x.pos)} cm · ${alignName(x.align)}${leadName(x.leader) ? ` · ${leadName(x.leader)}` : ""}`;
        pick.addEventListener("click", () => { $(".tf-pos").value = cmText(x.pos); $(".tf-align").value = x.align; $(".tf-leader").value = x.leader; $(".tf-pos").focus(); });
        const del = document.createElement("button");
        del.type = "button";
        del.className = "tabs-del";
        del.setAttribute("aria-label", t("tabsRemove", { pos: `${cmText(x.pos)} cm` }));
        del.innerHTML = ICON('<line x1="18" y1="6" x2="6" y2="18"/><line x1="6" y1="6" x2="18" y2="18"/>');
        del.addEventListener("click", () => { stops = stops.filter((y) => y !== x); draw(); });
        li.append(pick, del);
        list.appendChild(li);
      });
      $(".tf-clear").disabled = !stops.length;
    };
    const warn = $(".mf-warn");
    const withField = () => {
      const pos = Math.round(parseNum($(".tf-pos").value) * TW_PER_CM);
      return pos > 0 && pos <= 31680 ? stops.filter((y) => Math.abs(y.pos - pos) > 3).concat({ pos, align: $(".tf-align").value, leader: $(".tf-leader").value }).sort((a, b) => a.pos - b.pos) : null;
    };
    // to, co trafi do pliku: lista razem z wpisaną, jeszcze nieustawioną pozycją (samo wczytanie wiersza do pól to nie zmiana)
    el.dwbState = () => {
      const typed = $(".tf-pos").value.trim();
      const list = typed ? withField() : stops;
      return list ? list.map((x) => `${cmText(x.pos)} ${x.align} ${x.leader}`).join("|") : typed;
    };
    const set = () => {
      const next = withField();
      if (!next) { warn.hidden = false; warn.textContent = t("tabsBad"); $(".tf-pos").focus(); return false; }
      warn.hidden = true;
      stops = next;
      $(".tf-pos").value = "";
      draw();
      return true;
    };
    $(".tf-set").textContent = t("tabsSet");
    $(".tf-set").addEventListener("click", set);
    $(".tf-clear").textContent = t("tabsClearAll");
    $(".tf-clear").addEventListener("click", () => { stops = []; draw(); });
    $(".tf-cancel").textContent = t("linkCancel");
    $(".tf-cancel").addEventListener("click", () => closePop());
    $(".tf-ok").textContent = t("layoutApply");
    const submit = () => {
      // wpisana, a nieustawiona pozycja — jak w Wordzie OK ją ustawia
      if ($(".tf-pos").value.trim() && !set()) return;
      closePop();
      runFileEdit({ op: "tabsSet", indices: ctx.indices, stops }, caretState(ctx.p));
    };
    $(".tf-ok").addEventListener("click", submit);
    el.addEventListener("keydown", (e) => { if (e.key === "Enter" && e.target.closest(".tf-pos")) { e.preventDefault(); set(); } });
    $(".tf-pos").dataset.autofocus = "1";
    draw();
  }

  // Formularz jak okno Akapit w Wordzie: wcięcia (cm), specjalne (pierwszy wiersz / wysunięcie),
  // odstępy (pt), interlinia (pojedyncza … dokładnie). Zastosuj = jeden krok Cofnij.
  function buildLayoutForm(el, ctx) {
    const { cur } = ctx;
    el.classList.add("compose-pop-form", "compose-pop-layout");
    el.innerHTML = `<div class="compose-cap"></div>
      <div class="mf-grid">
        <label class="compose-field"><span data-k="indLeft"></span><input type="text" class="lf-left" inputmode="decimal" autocomplete="off" enterkeyhint="done"></label>
        <label class="compose-field"><span data-k="indRight"></span><input type="text" class="lf-right" inputmode="decimal" autocomplete="off" enterkeyhint="done"></label>
        <label class="compose-field"><span data-k="indSpecial"></span><select class="lf-special"></select></label>
        <label class="compose-field"><span data-k="indBy"></span><input type="text" class="lf-by" inputmode="decimal" autocomplete="off" enterkeyhint="done"></label>
        <label class="compose-field"><span data-k="spBefore"></span><input type="text" class="lf-before" inputmode="decimal" autocomplete="off" enterkeyhint="done"></label>
        <label class="compose-field"><span data-k="spAfter"></span><input type="text" class="lf-after" inputmode="decimal" autocomplete="off" enterkeyhint="done"></label>
        <label class="compose-field"><span data-k="lineRuleLabel"></span><select class="lf-rule"></select></label>
        <label class="compose-field"><span data-k="lineAt"></span><input type="text" class="lf-at" inputmode="decimal" autocomplete="off" enterkeyhint="done"></label>
      </div>
      <div class="compose-subcap" data-k="layoutPageCap"></div>
      <div class="lf-page-checks">
        <label class="compose-check"><input type="checkbox" class="lf-widow"><span data-k="layoutWidowControl"></span></label>
        <label class="compose-check"><input type="checkbox" class="lf-keep-next"><span data-k="layoutKeepNext"></span></label>
        <label class="compose-check"><input type="checkbox" class="lf-keep-lines"><span data-k="layoutKeepLines"></span></label>
        <label class="compose-check"><input type="checkbox" class="lf-break-before"><span data-k="layoutPageBreakBefore"></span></label>
      </div>
      <p class="compose-note lf-multi" hidden></p>
      <p class="compose-note mf-warn is-error" hidden></p>
      <div class="compose-actions"><span class="compose-actions-gap"></span><button type="button" class="btn lf-cancel"></button><button type="button" class="btn primary lf-ok"></button></div>`;
    el.querySelector(".compose-cap").textContent = t("spacingLabel");
    el.querySelectorAll("[data-k]").forEach((s) => { s.textContent = t(s.dataset.k); });
    const $ = (c) => el.querySelector(c);
    const special = $(".lf-special");
    [["none", "indSpecialNone"], ["first", "indSpecialFirst"], ["hanging", "indSpecialHanging"]].forEach(([v, k]) => special.appendChild(new Option(t(k), v)));
    const rule = $(".lf-rule");
    [["240", "lineSingle"], ["276", null], ["360", "line15"], ["480", "lineDouble"], ["multiple", "lineMultiple"], ["atLeast", "lineAtLeast"], ["exact", "lineExact"]].forEach(([v, k]) => rule.appendChild(new Option(k ? t(k) : lineText(276), v)));
    $(".lf-left").value = cmText(cur.left);
    $(".lf-right").value = cmText(cur.right);
    special.value = cur.hanging > 0 ? "hanging" : cur.firstLine > 0 ? "first" : "none";
    $(".lf-by").value = cmText(cur.hanging > 0 ? cur.hanging : cur.firstLine);
    $(".lf-before").value = ptText(cur.before);
    $(".lf-after").value = ptText(cur.after);
    if (cur.lineRule === "auto") {
      const preset = ["240", "276", "360", "480"].find((v) => Math.abs(cur.line - Number(v)) <= 3);
      rule.value = preset || "multiple";
      $(".lf-at").value = lineText(cur.line);
    } else {
      rule.value = cur.lineRule === "exact" ? "exact" : "atLeast";
      $(".lf-at").value = ptText(cur.line);
    }
    $(".lf-widow").checked = cur.widowControl !== false;
    $(".lf-keep-next").checked = !!cur.keepNext;
    $(".lf-keep-lines").checked = !!cur.keepLines;
    $(".lf-break-before").checked = !!cur.pageBreakBefore;
    $(".lf-left").dataset.autofocus = "1";
    const multi = $(".lf-multi");
    multi.hidden = ctx.indices.length < 2;
    multi.textContent = t("layoutMulti", { n: ctx.indices.length });
    const syncFields = () => {
      $(".lf-by").disabled = special.value === "none";
      const preset = /^\d+$/.test(rule.value);
      $(".lf-at").disabled = preset;
      if (preset) $(".lf-at").value = lineText(Number(rule.value));
    };
    special.addEventListener("change", () => {
      if (special.value !== "none" && !(parseNum($(".lf-by").value) > 0)) $(".lf-by").value = cmText(INDENT_STEP_TW);
      syncFields();
    });
    rule.addEventListener("change", () => {
      if (rule.value === "multiple") $(".lf-at").value = lineText(cur.lineRule === "auto" ? cur.line : 240);
      else if (rule.value === "atLeast" || rule.value === "exact") $(".lf-at").value = ptText(cur.lineRule === "auto" ? 240 : cur.line);
      syncFields();
    });
    syncFields();
    const warn = $(".mf-warn");
    const read = () => {
      const cm = (c) => Math.round(parseNum($(c).value) * TW_PER_CM);
      const pt = (c) => Math.round(parseNum($(c).value) * 20);
      const left = cm(".lf-left"), right = cm(".lf-right"), by = special.value === "none" ? 0 : cm(".lf-by");
      const before = pt(".lf-before"), after = pt(".lf-after");
      let line, lineRule;
      if (/^\d+$/.test(rule.value)) { line = Number(rule.value); lineRule = "auto"; }
      else if (rule.value === "multiple") { line = Math.round(parseNum($(".lf-at").value) * 240); lineRule = "auto"; }
      else { line = pt(".lf-at"); lineRule = rule.value; }
      const nums = [left, right, by, before, after, line];
      const ok = nums.every(Number.isFinite) && before >= 0 && after >= 0 && by >= 0 && line > 0 && Math.abs(left) <= 31680 && Math.abs(right) <= 31680;
      const pagination = {
        widowControl: $(".lf-widow").checked,
        keepNext: $(".lf-keep-next").checked,
        keepLines: $(".lf-keep-lines").checked,
        pageBreakBefore: $(".lf-break-before").checked,
      };
      return ok ? { spacing: { before, after, line, lineRule }, ind: special.value === "hanging" ? { left, right, hanging: by } : { left, right, firstLine: by, hanging: 0 }, pagination } : null;
    };
    const check = () => { const v = read(); warn.hidden = !!v; warn.textContent = v ? "" : t("layoutBad"); return v; };
    el.addEventListener("input", check);
    el.addEventListener("change", check);
    $(".lf-cancel").textContent = t("linkCancel");
    $(".lf-cancel").addEventListener("click", () => closePop());
    const ok = $(".lf-ok");
    ok.textContent = t("layoutApply");
    const submit = () => {
      const v = check();
      if (!v) return;
      closePop();
      runLayout(ctx, v);
    };
    ok.addEventListener("click", submit);
    el.addEventListener("keydown", (e) => { if (e.key === "Enter" && e.target.closest("input")) { e.preventDefault(); submit(); } });
  }

  // kolory linii: ramka akapitu i strony
  const borderPalette = () => [["auto", t("paraBorderAutoColor"), "111827"], ...[["1F5FBF", "colBlue"], ["2F5496", "colDarkBlue"], ["C00000", "colRed"], ["38761D", "colGreen"], ["BF8F00", "colGold"], ["7F7F7F", "colGray"], ["D9D9D9", "colLightGray"]].map(([hex, key]) => [hex, t(key), hex])];

  // ── obramowanie i cieniowanie akapitu (w:pBdr, w:shd) ─────────────────────
  function buildParaBorderForm(el, ctx) {
    const { cur } = ctx;
    const initBdr = cur.border || { sides: [], style: "single", sz: 6, color: "auto", space: 4 };
    const state = {
      sides: new Set(initBdr.sides || []),
      style: initBdr.style || "single",
      sz: initBdr.sz || 6,
      color: initBdr.color || "auto",
      space: initBdr.space ?? 4,
      shading: cur.shading || "",
    };
    el.classList.add("compose-pop-form", "compose-pop-pborder");
    el.setAttribute("role", "dialog");
    el.setAttribute("aria-label", t("paraBorderTitle"));
    el.innerHTML = `<div class="compose-cap"></div>
      <div class="pb-presets seg" role="group"></div>
      <div class="pb-sides"></div>
      <div class="mf-grid">
        <label class="compose-field"><span data-k="paraBorderStyleLabel"></span><select class="pb-style"></select></label>
        <label class="compose-field"><span data-k="paraBorderWidthLabel"></span><select class="pb-sz"></select></label>
        <label class="compose-field"><span data-k="paraBorderSpaceLabel"></span><input type="number" class="pb-space" min="0" max="31" step="1" inputmode="numeric"></label>
      </div>
      <div class="compose-subcap" data-k="paraBorderColorLabel"></div>
      <div class="color-grid pb-bdr-colors"></div>
      <div class="compose-subcap" data-k="paraShadingLabel"></div>
      <div class="color-grid pb-shd-colors"></div>
      <div class="pb-preview-wrap"><div class="pb-preview"></div></div>
      <div class="compose-actions"><span class="compose-actions-gap"></span><button type="button" class="btn pb-cancel"></button><button type="button" class="btn primary pb-ok"></button></div>`;
    el.querySelector(".compose-cap").textContent = t("paraBorderTitle");
    el.querySelectorAll("[data-k]").forEach((s) => { s.textContent = t(s.dataset.k); });
    const $ = (c) => el.querySelector(c);

    const sideDefs = [["top", "paraBorderTop"], ["bottom", "paraBorderBottom"], ["left", "paraBorderLeft"], ["right", "paraBorderRight"], ["between", "paraBorderBetween"]];
    const sideChecks = new Map();
    const sidesBox = $(".pb-sides");
    sideDefs.forEach(([s, k]) => {
      const lbl = document.createElement("label");
      lbl.className = "compose-check";
      const cb = document.createElement("input");
      cb.type = "checkbox";
      cb.checked = state.sides.has(s);
      cb.addEventListener("change", () => { if (cb.checked) state.sides.add(s); else state.sides.delete(s); syncPreview(); });
      const sp = document.createElement("span");
      sp.textContent = t(k);
      lbl.append(cb, sp);
      sidesBox.appendChild(lbl);
      sideChecks.set(s, cb);
    });

    const styleSel = $(".pb-style");
    [["single", "paraBorderSingle"], ["dashed", "paraBorderDashed"], ["dotted", "paraBorderDotted"], ["double", "paraBorderDouble"]].forEach(([v, k]) => styleSel.appendChild(new Option(t(k), v)));
    styleSel.value = state.style;
    styleSel.addEventListener("change", () => { state.style = styleSel.value; syncPreview(); });

    const szSel = $(".pb-sz");
    /** @type {[number, string][]} */ ([[4, "0,5 pt"], [6, "0,75 pt"], [12, "1,5 pt"], [18, "2,25 pt"], [24, "3 pt"]]).forEach(([v, lbl]) => szSel.appendChild(new Option(lbl, String(v))));
    szSel.value = String([4, 6, 12, 18, 24].includes(state.sz) ? state.sz : 6);
    szSel.addEventListener("change", () => { state.sz = Number(szSel.value) || 6; syncPreview(); });

    const spInput = $(".pb-space");
    spInput.value = String(state.space);
    spInput.addEventListener("input", () => { state.space = Math.max(0, Math.min(31, parseInt(spInput.value, 10) || 0)); syncPreview(); });

    const presets = $(".pb-presets");
    /** @type {[string, string, () => void][]} */ ([
      ["none", "paraBorderPresetNone", () => { state.sides.clear(); }],
      ["box", "paraBorderPresetBox", () => { state.sides = new Set(["top", "bottom", "left", "right"]); }],
      ["bottom", "paraBorderPresetBottom", () => { state.sides = new Set(["bottom"]); }],
      ["left", "paraBorderPresetLeft", () => { state.sides = new Set(["left"]); if (state.sz < 12) { state.sz = 18; szSel.value = "18"; } }],
    ]).forEach(([id, k, fn]) => {
      const b = document.createElement("button");
      b.type = "button";
      b.dataset.preset = id;
      b.textContent = t(k);
      b.addEventListener("click", () => { fn(); sideChecks.forEach((cb, s) => { cb.checked = state.sides.has(s); }); syncPreview(); });
      presets.appendChild(b);
    });

    const bdrColors = $(".pb-bdr-colors");
    const bdrSwatches = [];
    borderPalette().forEach(([val, name, cssHex]) => {
      const sw = swatch(cssHex, name, () => { state.color = val; syncPreview(); }, "", true);
      sw.dataset.val = val;
      bdrColors.appendChild(sw);
      bdrSwatches.push(sw);
    });

    const shdColors = $(".pb-shd-colors");
    const shdSwatches = [];
    const shdPalette = ["", "EEF3FB", "F3F4F6", "FEF3C7", "ECFDF5", "FEE2E2", "F3E8FF", "E0F2FE"];
    shdPalette.forEach((hex) => {
      const sw = swatch(hex || "FFFFFF", hex ? `#${hex}` : t("paraShadingNone"), () => { state.shading = hex; syncPreview(); }, hex ? "" : "is-none", true);
      sw.dataset.val = hex;
      shdColors.appendChild(sw);
      shdSwatches.push(sw);
    });

    const prev = $(".pb-preview");
    prev.textContent = t("paraBorderPreviewText");
    function syncPreview() {
      const cssStyle = { single: "solid", dashed: "dashed", dotted: "dotted", double: "double" }[state.style] || "solid";
      const px = Math.max(1, Math.round((state.sz / 8) * 1.333));
      const col = state.color === "auto" ? "currentColor" : `#${state.color}`;
      ["top", "bottom", "left", "right"].forEach((s) => {
        prev.style[`border${s[0].toUpperCase()}${s.slice(1)}`] = state.sides.has(s) ? `${px}px ${cssStyle} ${col}` : "none";
      });
      prev.style.backgroundColor = state.shading ? `#${state.shading}` : "transparent";
      prev.style.padding = `${Math.max(4, Math.min(12, state.space + 2))}px 10px`;
      bdrSwatches.forEach((sw) => sw.classList.toggle("is-current", sw.dataset.val === state.color));
      shdSwatches.forEach((sw) => sw.classList.toggle("is-current", sw.dataset.val === state.shading));
    }
    syncPreview();
    $(".pb-cancel").textContent = t("linkCancel");
    $(".pb-cancel").addEventListener("click", () => closePop());
    const ok = $(".pb-ok");
    ok.textContent = t("layoutApply");
    ok.dataset.autofocus = "1";
    ok.addEventListener("click", () => {
      closePop();
      const border = state.sides.size ? { sides: [...state.sides], style: state.style, sz: state.sz, color: state.color, space: state.space } : null;
      runLayout(ctx, { border, shading: state.shading });
    });
  }

  // ── równania matematyczne OMML (docx-math.js) ─────────────────────────────
  async function openMathForm(anchor, editCtx = null) {
    let target = editCtx;
    if (!target) {
      const p = caretParagraph();
      if (!p) return;
      const index = resolveParaIndex(p);
      if (index < 0) return;
      const sel = window.getSelection();
      const range = sel?.rangeCount ? sel.getRangeAt(0) : null;
      const offset = range && p.contains(range.startContainer) ? textOffset(p, range.startContainer, range.startOffset) : getCaretOffset(p);
      target = { mode: "insert", index, offset, expr: "", display: false };
    }
    openPop(anchor || insertBtn, (el) => {
      el.classList.add("compose-pop-form", "compose-pop-math");
      el.setAttribute("role", "dialog");
      el.setAttribute("aria-label", t(target.mode === "edit" ? "mathEditTitle" : "mathTitle"));
      el.innerHTML = `<div class="compose-cap"></div>
        <div class="math-preview" role="status" aria-live="polite"></div>
        <div class="math-tpl-row" role="group"></div>
        <div class="math-sym-row" role="group"></div>
        <label class="compose-field"><span data-k="mathInputLabel"></span><textarea class="math-input" rows="2" autocapitalize="none" autocorrect="off" spellcheck="false" data-autofocus="1"></textarea></label>
        <label class="compose-check"><input type="checkbox" class="math-display"><span data-k="mathDisplayBlock"></span></label>
        <p class="compose-note mf-warn is-error" hidden></p>
        <div class="compose-actions"><button type="button" class="btn math-del" hidden></button><span class="compose-actions-gap"></span><button type="button" class="btn math-cancel"></button><button type="button" class="btn primary math-ok"></button></div>`;
      el.querySelector(".compose-cap").textContent = t(target.mode === "edit" ? "mathEditTitle" : "mathTitle");
      el.querySelectorAll("[data-k]").forEach((s) => { s.textContent = t(s.dataset.k); });
      const $ = (c) => el.querySelector(c);
      const input = $(".math-input");
      const preview = $(".math-preview");
      const displayCb = $(".math-display");
      const warn = $(".mf-warn");
      input.placeholder = t("mathInputPlaceholder");
      input.value = target.expr || "";
      displayCb.checked = !!target.display;

      const insertAtCursor = (snippet, selRange) => {
        const s0 = input.selectionStart ?? input.value.length;
        const s1 = input.selectionEnd ?? s0;
        const selected = input.value.slice(s0, s1);
        let ins = snippet;
        let a = s0 + (selRange ? selRange[0] : ins.length);
        let b = s0 + (selRange ? selRange[1] : ins.length);
        if (selected && selRange) {
          ins = snippet.slice(0, selRange[0]) + selected + snippet.slice(selRange[1]);
          a = s0 + selRange[0];
          b = a + selected.length;
        }
        input.value = input.value.slice(0, s0) + ins + input.value.slice(s1);
        input.focus();
        input.setSelectionRange(a, b);
        renderPreview();
      };

      const tplRow = $(".math-tpl-row");
      (typeof MATH_TEMPLATES !== "undefined" ? MATH_TEMPLATES : []).forEach((item) => {
        const btn = document.createElement("button");
        btn.type = "button";
        btn.className = "math-tpl-btn";
        btn.textContent = item.label;
        btn.title = currentLang === "en" ? item.tipEn : item.tipPl;
        btn.setAttribute("aria-label", btn.title);
        btn.addEventListener("click", () => insertAtCursor(item.tpl, item.sel));
        tplRow.appendChild(btn);
      });

      const symRow = $(".math-sym-row");
      (typeof MATH_QUICK_SYMS !== "undefined" ? MATH_QUICK_SYMS : []).forEach(([glyph, cmd]) => {
        const btn = document.createElement("button");
        btn.type = "button";
        btn.className = "math-sym-btn";
        btn.textContent = glyph;
        btn.title = cmd;
        btn.setAttribute("aria-label", glyph);
        btn.addEventListener("click", () => insertAtCursor(`${cmd} `));
        symRow.appendChild(btn);
      });

      function renderPreview() {
        const expr = input.value.trim();
        warn.hidden = true;
        preview.replaceChildren();
        if (!expr) {
          const ph = document.createElement("span");
          ph.className = "math-preview-empty";
          ph.textContent = t("mathPreviewEmpty");
          preview.appendChild(ph);
          return;
        }
        const mml = typeof mathLinearToMathMl === "function" ? mathLinearToMathMl(expr, { display: displayCb.checked }) : null;
        if (mml) preview.appendChild(mml);
      }
      input.addEventListener("input", renderPreview);
      displayCb.addEventListener("change", renderPreview);
      renderPreview();

      const delBtn = $(".math-del");
      if (target.mode === "edit") {
        delBtn.hidden = false;
        delBtn.textContent = t("mathDeleteBtn");
        delBtn.addEventListener("click", () => {
          closePop();
          runFileEdit({ op: "mathUpdate", index: target.index, mathIndex: target.mathIndex, omml: "" }, { paraIndex: target.index, offset: 0 });
        });
      }
      $(".math-cancel").textContent = t("linkCancel");
      $(".math-cancel").addEventListener("click", () => closePop());
      const ok = $(".math-ok");
      ok.textContent = t(target.mode === "edit" ? "mathSaveBtn" : "mathInsertBtn");
      const submit = () => {
        const expr = input.value.trim();
        if (!expr) { warn.hidden = false; warn.textContent = t("mathEmptyErr"); input.focus(); return; }
        const omml = typeof mathLinearToOmml === "function" ? mathLinearToOmml(expr, { display: displayCb.checked }) : "";
        if (!omml) { warn.hidden = false; warn.textContent = t("mathEmptyErr"); input.focus(); return; }
        closePop();
        if (target.mode === "edit") {
          runFileEdit({ op: "mathUpdate", index: target.index, mathIndex: target.mathIndex, omml, display: displayCb.checked }, { paraIndex: target.index, offset: 0 });
        } else {
          runFileEdit({ op: "mathInsert", index: target.index, offset: target.offset, omml, display: displayCb.checked }, { paraIndex: target.index, offset: target.offset });
        }
      };
      ok.addEventListener("click", submit);
      input.addEventListener("keydown", (e) => { if (e.key === "Enter" && (e.ctrlKey || e.metaKey)) { e.preventDefault(); submit(); } });
    });
  }

  // Klik w istniejące równanie w trybie Edycji otwiera je do edycji (również równania z PDF)
  docCanvasEl?.addEventListener("click", (e) => {
    if (readOnlyMode || e.button !== 0) return;
    const mathEl = /** @type {Element | null} */ (e.target)?.closest?.(".dwb-math-island > math");
    const isl = mathEl ? mathEl.parentElement : /** @type {Element | null} */ (e.target)?.closest?.(".dwb-math-island:not(.is-display)");
    if (!isl || !docCanvasEl.contains(isl)) return;
    const p = isl.closest("p");
    if (!p) return;
    const index = resolveParaIndex(p);
    if (index < 0) return;
    const xml = (typeof docIslandXml !== "undefined" && docIslandXml.get(/** @type {HTMLElement} */ (isl).dataset.cm)) || "";
    const parsed = typeof ommlToMathLinear === "function" ? ommlToMathLinear(xml) : { expr: "", display: false };
    e.preventDefault();
    e.stopPropagation();
    openMathForm(mathEl || isl.querySelector("math") || isl, { mode: "edit", index, mathIndex: Number(/** @type {HTMLElement} */ (isl).dataset.mathIdx || 0), expr: parsed.expr, display: parsed.display });
  });

  // ── odsyłacze (REF / PAGEREF / NOTEREF) ──────────────────────────────────
  async function openXrefForm(anchor) {
    const p = caretParagraph();
    if (!p) return;
    const index = resolveParaIndex(p);
    if (index < 0) return;
    const sel = window.getSelection();
    const range = sel?.rangeCount ? sel.getRangeAt(0) : null;
    const offset = range && p.contains(range.startContainer) ? textOffset(p, range.startContainer, range.startOffset) : getCaretOffset(p);
    const serial = dwbDocSerial;
    await mergeInlineEditsIntoBytes().catch(() => {});
    const pages = await previewPages().catch(() => ({}));
    const doc = await getDocumentXmlDom(originalFileBytes).catch(() => null);
    const headings = [];
    if (typeof documentStructure !== "undefined" && Array.isArray(documentStructure?.headings)) {
      documentStructure.headings.forEach((h) => {
        const lbl = (h.label || h.text || "").trim();
        if (h.source !== "guess" && Number.isFinite(h.paraIndex) && lbl) {
          headings.push({ label: lbl, paraIndex: h.paraIndex, page: pages[h.paraIndex] || 1 });
        }
      });
    }
    if (!headings.length) {
      collectPreviewParagraphElements(host()).forEach((el, idx) => {
        const k = typeof composeStyleKeyOf === "function" ? composeStyleKeyOf(el) : "";
        const lbl = (el.textContent || "").trim();
        if (/^h[1-6]$/.test(k) && lbl) headings.push({ label: lbl, paraIndex: idx, page: pages[idx] || 1 });
      });
    }
    const rawBookmarks = typeof docBookmarksFresh === "function" ? await docBookmarksFresh().catch(() => []) : [];
    if (docMoved(serial)) return;
    const bookmarks = rawBookmarks
      .filter((b) => !b.hidden)
      .map((b) => ({ label: b.name, text: b.text || b.name, bookmark: b.name, paraIndex: b.paraIndex, page: pages[b.paraIndex] || 1 }));
    const collectNotes = (kind) => {
      const out = [];
      if (!doc) return out;
      const tag = kind === "endnote" ? "endnoteReference" : "footnoteReference";
      const ps = collectParagraphElements(doc.documentElement, "all");
      let seq = 1;
      Array.from(doc.getElementsByTagNameNS(W_NS, tag)).forEach((ref) => {
        const id = ref.getAttributeNS(W_NS, "id") || ref.getAttribute("w:id");
        if (!id || Number(id) <= 0) return;
        const para = composeClosestPara(ref);
        const pIdx = para ? ps.indexOf(para) : -1;
        const own = dwbNotes.isCustom(`${kind}:${id}`), num = dwbNotes.specialLabel(`${kind}:${id}`) || String(seq); // własny znak nie zajmuje numeru
        out.push({ label: `${num}${own ? "" : "."} (${t(kind === "endnote" ? "xrefTypeEndnote" : "xrefTypeFootnote")} #${out.length + 1})`, num, noteId: id, noteKind: kind, paraIndex: pIdx, page: pIdx >= 0 ? (pages[pIdx] || 1) : 1 });
        if (!own) seq++;
      });
      return out;
    };
    const footnotes = collectNotes("footnote");
    const endnotes = collectNotes("endnote");

    openPop(anchor || insertBtn, (el) => {
      el.classList.add("compose-pop-form", "compose-pop-xref");
      el.setAttribute("role", "dialog");
      el.setAttribute("aria-label", t("xrefTitle"));
      el.innerHTML = `<div class="compose-cap"></div>
        <div class="mf-grid">
          <label class="compose-field"><span data-k="xrefTypeLabel"></span><select class="xr-type"></select></label>
          <label class="compose-field"><span data-k="xrefInsertAsLabel"></span><select class="xr-as"></select></label>
        </div>
        <label class="compose-field"><span data-k="xrefTargetLabel"></span><select class="xr-target" size="5" data-autofocus="1"></select></label>
        <p class="compose-note xr-empty" hidden></p>
        <div class="compose-actions"><span class="compose-actions-gap"></span><button type="button" class="btn xr-cancel"></button><button type="button" class="btn primary xr-ok"></button></div>`;
      el.querySelector(".compose-cap").textContent = t("xrefTitle");
      el.querySelectorAll("[data-k]").forEach((s) => { s.textContent = t(s.dataset.k); });
      const $ = (c) => el.querySelector(c);
      const typeSel = $(".xr-type");
      const asSel = $(".xr-as");
      const targetSel = $(".xr-target");
      const emptyEl = $(".xr-empty");
      const okBtn = $(".xr-ok");

      [["heading", "xrefTypeHeading"], ["bookmark", "xrefTypeBookmark"], ["footnote", "xrefTypeFootnote"], ["endnote", "xrefTypeEndnote"]].forEach(([v, k]) => typeSel.appendChild(new Option(t(k), v)));
      if (!headings.length && bookmarks.length) typeSel.value = "bookmark";
      else if (!headings.length && !bookmarks.length && footnotes.length) typeSel.value = "footnote";

      const itemsOf = () => ({ heading: headings, bookmark: bookmarks, footnote: footnotes, endnote: endnotes }[typeSel.value] || []);
      const syncType = () => {
        const tp = typeSel.value;
        asSel.replaceChildren();
        if (tp === "footnote" || tp === "endnote") {
          asSel.appendChild(new Option(t("xrefAsNoteNum"), "NOTEREF"));
          asSel.appendChild(new Option(t("xrefAsPage"), "PAGEREF"));
        } else {
          asSel.appendChild(new Option(t("xrefAsText"), "REF"));
          asSel.appendChild(new Option(t("xrefAsPage"), "PAGEREF"));
        }
        const items = itemsOf();
        targetSel.replaceChildren();
        items.forEach((it, i) => targetSel.appendChild(new Option(it.label, String(i))));
        const has = items.length > 0;
        targetSel.hidden = !has;
        emptyEl.hidden = has;
        if (!has) emptyEl.textContent = t({ heading: "xrefEmptyHeading", bookmark: "xrefEmptyBookmark", footnote: "xrefEmptyFootnote", endnote: "xrefEmptyEndnote" }[tp]);
        else targetSel.selectedIndex = 0;
        okBtn.disabled = !has;
      };
      typeSel.addEventListener("change", syncType);
      syncType();

      $(".xr-cancel").textContent = t("linkCancel");
      $(".xr-cancel").addEventListener("click", () => closePop());
      okBtn.textContent = t("xrefInsertBtn");
      const submit = async () => {
        const items = itemsOf();
        const it = items[Number(targetSel.value)];
        if (!it) return;
        const kind = asSel.value;
        const displayText = kind === "PAGEREF" ? String(it.page || 1) : kind === "NOTEREF" ? String(it.num || "1") : (it.text || it.label);
        const edit = { op: "xrefInsert", index, offset, kind, text: displayText };
        if (it.bookmark) edit.bookmark = it.bookmark;
        else if (it.noteId) { edit.targetNoteId = it.noteId; edit.targetNoteKind = it.noteKind; }
        else edit.targetParaIndex = it.paraIndex;
        closePop();
        if (await runFileEdit(edit, { paraIndex: index, offset: offset + displayText.length })) toast(t("xrefInserted"), "success");
      };
      okBtn.addEventListener("click", submit);
      targetSel.addEventListener("dblclick", submit);
    });
  }

  // Tab / Shift+Tab w komórce = następna / poprzednia komórka; Tab w ostatniej = nowy wiersz (jak Word).
  function tableTab(p, back) {
    const cell = cellOf(p);
    if (!cell) return false;
    const cells = Array.from(cell.table.querySelectorAll("td, th")).filter((td) => td.closest("table") === cell.table);
    const i = cells.indexOf(cell.td);
    const next = cells[i + (back ? -1 : 1)];
    if (next) {
      const idx = firstParaIndexIn(next);
      if (idx >= 0) {
        const all = collectPreviewParagraphElements(host());
        const el = all[idx];
        focusParagraphAtOffset(idx, back ? previewRunsToPlainText(extractRunsFromPreviewParagraph(el)).length : 0);
        // jak w Wordzie: Tab / Shift+Tab zaznacza całą treść komórki (pisanie ją zastępuje)
        const paras = all.filter((q) => q.closest("td, th") === next);
        const lastP = paras[paras.length - 1];
        if (paras.length && paras.some((q) => q.textContent.length)) {
          const r = document.createRange();
          r.setStart(paras[0], 0);
          r.setEnd(lastP, lastP.childNodes.length);
          const sel = window.getSelection();
          sel.removeAllRanges();
          sel.addRange(r);
        }
      }
      return true;
    }
    if (back) return true;
    tableAction("rowBelow").then(() => focusCell(cell.ti, cell.r + 1, 0));
    return true;
  }

  // ── szerokość kolumn: przeciąganie krawędzi komórki (jak w Wordzie) ─────────
  // Najechanie na pionową krawędź komórki w Edycji = kursor ↔; przeciągnięcie pokazuje przerywaną
  // linię (jak Word), puszczenie zapisuje szerokości (op table/colWidths — siatka, komórki, tabela).
  // Krawędź wewnątrz tabeli przesuwa granicę dwóch kolumn (suma bez zmian), prawa krawędź zmienia
  // ostatnią kolumnę. Przyciąganie: brzegi tekstu strony, granice kolumn innych tabel, równy
  // podział dwóch kolumn (etykieta „równe”); Alt — bez przyciągania. Tylko mysz / rysik.
  const COL_MIN_TW = 240; // ~0,42 cm — węższej kolumny Word też nie daje przeciągnąć
  let colHit = null, colDrag = null;
  function tableGrid(table) {
    const occ = [];
    const bounds = [];
    let left = Infinity;
    Array.from(table.rows).forEach((tr, r) => {
      let col = 0;
      Array.from(tr.cells).forEach((td) => {
        occ[r] = occ[r] || [];
        while (occ[r][col]) col++;
        const cs = td.colSpan || 1, rs = td.rowSpan || 1;
        for (let y = r; y < r + rs; y++) { occ[y] = occ[y] || []; for (let x = col; x < col + cs; x++) occ[y][x] = true; }
        const rc = td.getBoundingClientRect();
        left = Math.min(left, rc.left);
        const k = col + cs - 1;
        if (bounds[k] == null) bounds[k] = rc.right;
        col += cs;
      });
    });
    return bounds.length && !bounds.some((x) => x == null) ? { left, bounds } : null;
  }
  function clearColHit() { colHit?.el.remove(); colHit = null; }
  function colGuide(x, top, h, snapped, label) {
    let g = /** @type {HTMLElement | null} */ (document.querySelector(".tbl-col-guide"));
    if (!g) { g = document.createElement("div"); g.className = "tbl-col-guide"; g.setAttribute("aria-hidden", "true"); g.innerHTML = "<span></span>"; document.body.appendChild(g); }
    g.style.left = `${x}px`; g.style.top = `${top}px`; g.style.height = `${h}px`;
    g.classList.toggle("is-snap", !!snapped);
    const sp = g.querySelector("span");
    sp.textContent = label || "";
    sp.hidden = !label;
    return g;
  }
  const colCm = (tw) => `${cmText(tw)} cm`; // cmText — ustawienia strony (wyżej)
  docCanvasEl?.addEventListener("pointermove", (e) => {
    if (colDrag || readOnlyMode || e.pointerType === "touch" || e.buttons) { if (!colDrag && colHit && e.buttons) clearColHit(); return; }
    // tabela z krawędzią pod myszą: najbliższa, a gdy jej krawędzi tu nie ma — obejmująca (granica
    // kolumn zewnętrznej tabeli tuż przy tabeli zagnieżdżonej w sąsiedniej komórce)
    // tuż za prawą krawędzią tabeli mysz jest już poza nią — sprawdzamy też kilka px w lewo
    let table = /** @type {Element} */ (e.target).closest?.("table") || document.elementFromPoint(e.clientX - 4, e.clientY)?.closest?.("table"), g = null, k = -1;
    for (; table; table = table.parentElement?.closest("table")) {
      g = tableGrid(table);
      k = g ? g.bounds.findIndex((x) => Math.abs(e.clientX - x) <= 4) : -1;
      if (k >= 0) break;
    }
    if (!table || !host()?.contains(table) || !table.closest(".docx-edit-root")) { if (colHit && !colHit.el.contains(e.target)) clearColHit(); return; }
    const tr = table.getBoundingClientRect();
    if (k < 0) { clearColHit(); return; }
    if (colHit?.table === table && colHit.k === k) return;
    clearColHit();
    const el = document.createElement("div");
    el.className = "tbl-col-hit";
    el.style.left = `${g.bounds[k] - 4}px`; el.style.top = `${tr.top}px`; el.style.height = `${tr.height}px`;
    el.setAttribute("aria-hidden", "true");
    document.body.appendChild(el);
    colHit = { el, table, k };
    el.addEventListener("pointerleave", () => { if (!colDrag) clearColHit(); });
    el.addEventListener("pointerdown", startColDrag);
  });
  docViewportEl?.addEventListener("scroll", () => { if (!colDrag) clearColHit(); }, { passive: true });
  async function startColDrag(e) {
    if (!colHit || e.button > 0) return;
    e.preventDefault();
    e.stopPropagation();
    const { table, k } = colHit;
    const p = Array.from(table.querySelectorAll("p")).find((q) => q.closest("table") === table);
    const index = p ? resolveParaIndex(p) : -1;
    const g = tableGrid(table);
    if (index < 0 || !g || !originalFileBytes || typeof composeCellOf !== "function") return;
    colHit.el.setPointerCapture?.(e.pointerId);
    const serial = dwbDocSerial;
    const doc = await getDocumentXmlDom(originalFileBytes).catch(() => null);
    if (docMoved(serial, false)) return;
    const xp = doc ? collectParagraphElements(doc.documentElement, "all")[index] : null;
    const tbl = xp ? composeCellOf(xp)?.tbl : null;
    const widths = tbl ? composeGridWidths(tbl) : [];
    if (widths.length !== g.bounds.length || widths.some((w) => !w)) { toast(t("tableColResizeNo"), "info"); clearColHit(); return; }
    const pxW = g.bounds[g.bounds.length - 1] - g.left;
    const twPerPx = widths.reduce((x, y) => x + y, 0) / (pxW || 1);
    const tr = table.getBoundingClientRect();
    // cele przyciągania (ekran, px): brzegi tekstu strony, granice kolumn innych tabel, równy podział
    const sec = table.closest("section.docx");
    const targets = [];
    if (sec) {
      const sr = sec.getBoundingClientRect(), kk = sec.offsetWidth ? sr.width / sec.offsetWidth : 1, cs = getComputedStyle(sec);
      targets.push({ x: sr.left + (parseFloat(cs.paddingLeft) || 0) * kk, src: "page" }, { x: sr.right - (parseFloat(cs.paddingRight) || 0) * kk, src: "page" });
    }
    host().querySelectorAll("table").forEach((o) => {
      if (o === table) return;
      const og = tableGrid(o);
      og?.bounds.forEach((x) => targets.push({ x, src: "table" }));
    });
    const prevX = k > 0 ? g.bounds[k - 1] : g.left;
    if (k < g.bounds.length - 1) targets.push({ x: (prevX + g.bounds[k + 1]) / 2, src: "equal" });
    colDrag = { id: e.pointerId, table, k, index, widths, twPerPx, g, x0: g.bounds[k], tr, targets, held: null, x: g.bounds[k] };
    document.documentElement.classList.add("is-col-dragging");
    colGuide(colDrag.x, tr.top, tr.height, false, colCm(widths[k]));
  }
  function colDragWidths(d, x) {
    const dtw = (x - d.x0) * d.twPerPx;
    const w = d.widths.slice();
    w[d.k] += dtw;
    if (d.k < w.length - 1) w[d.k + 1] -= dtw;
    return w;
  }
  window.addEventListener("pointermove", (e) => {
    const d = colDrag;
    if (!d || e.pointerId !== d.id) return;
    // przycisk puszczony poza oknem (pointerup nie dotarł) — koniec przeciągania, zapis jak po puszczeniu
    if (e.pointerType === "mouse" && e.buttons === 0) { endColDrag(e); return; }
    const prevX = d.k > 0 ? d.g.bounds[d.k - 1] : d.g.left;
    const minX = prevX + COL_MIN_TW / d.twPerPx;
    const maxX = d.k < d.g.bounds.length - 1 ? d.g.bounds[d.k + 1] - COL_MIN_TW / d.twPerPx : Infinity;
    let x = Math.max(minX, Math.min(maxX, e.clientX));
    let hit = null;
    if (!e.altKey) {
      const tol = 6;
      d.targets.forEach((t0) => { const dd = Math.abs(t0.x - x); if (dd <= tol && t0.x >= minX && t0.x <= maxX && (!hit || dd < Math.abs(hit.x - x))) hit = t0; });
      if (!hit && d.held && Math.abs(d.held.x - x) <= tol * 1.8) hit = d.held; // lepkość
    }
    d.held = hit;
    if (hit) x = hit.x;
    d.x = x;
    const w = colDragWidths(d, x);
    const label = hit?.src === "equal" ? `${t("tableColEqual")} · ${colCm(w[d.k])}` : colCm(w[d.k]);
    const sec = d.table.closest("section.docx")?.getBoundingClientRect();
    const vr = docViewportEl?.getBoundingClientRect();
    const top = hit && sec ? Math.max(sec.top, vr?.top ?? sec.top) : d.tr.top;
    const bottom = hit && sec ? Math.min(sec.bottom, vr?.bottom ?? sec.bottom) : d.tr.bottom;
    colGuide(x, top, Math.max(0, bottom - top), !!hit, label);
  });
  const endColDrag = (e) => {
    const d = colDrag;
    if (!d || e.pointerId !== d.id) return;
    colDrag = null;
    document.documentElement.classList.remove("is-col-dragging");
    document.querySelector(".tbl-col-guide")?.remove();
    clearColHit();
    if (e.type === "pointercancel" || Math.abs(d.x - d.x0) < 1) return;
    const widths = colDragWidths(d, d.x).map((v) => Math.round(v));
    runFileEdit({ op: "table", index: d.index, action: "colWidths", widths });
  };
  window.addEventListener("pointerup", endColDrag, true);
  window.addEventListener("pointercancel", endColDrag, true);

  // ── wysokość wierszy: przeciąganie dolnej krawędzi wiersza (jak w Wordzie) ───
  // Jak kolumny: najechanie na poziomą krawędź = kursor ↕, przerywana linia z wysokością, puszczenie
  // zapisuje w:trHeight „co najmniej” (op table/rowHeight). Niżej niż tekst wiersza się nie da
  // (jak w Wordzie przy „co najmniej”). Alt — bez przyciągania do 0,5 cm. Tylko mysz / rysik.
  const ROW_MIN_TW = 115; // ~0,2 cm
  let rowHit = null, rowDrag = null;
  function clearRowHit() { rowHit?.el.remove(); rowHit = null; }
  function rowEdges(table) {
    // dolne krawędzie wierszy TEJ tabeli (bez wierszy tabel zagnieżdżonych)
    return Array.from(table.rows).map((tr) => ({ tr, bottom: tr.getBoundingClientRect().bottom, top: tr.getBoundingClientRect().top }));
  }
  docCanvasEl?.addEventListener("pointermove", (e) => {
    if (rowDrag || colDrag || colHit || readOnlyMode || e.pointerType === "touch" || e.buttons) { if (!rowDrag && rowHit && e.buttons) clearRowHit(); return; }
    // tuż pod dolną krawędzią (ostatni wiersz, akapit pod tabelą) — sprawdzamy też kilka px wyżej
    let table = /** @type {Element} */ (e.target).closest?.("table") || document.elementFromPoint(e.clientX, e.clientY - 4)?.closest?.("table"), k = -1;
    for (; table; table = table.parentElement?.closest("table")) { // jak kolumny: także tabela obejmująca
      k = rowEdges(table).findIndex((r) => Math.abs(e.clientY - r.bottom) <= 3);
      if (k >= 0) break;
    }
    if (!table || !host()?.contains(table) || !table.closest(".docx-edit-root")) { if (rowHit && !rowHit.el.contains(e.target)) clearRowHit(); return; }
    if (k < 0) { clearRowHit(); return; }
    if (rowHit?.table === table && rowHit.k === k) return;
    clearRowHit();
    const tr = table.getBoundingClientRect();
    const edge = rowEdges(table)[k].bottom;
    const el = document.createElement("div");
    el.className = "tbl-row-hit";
    el.style.left = `${tr.left}px`; el.style.top = `${edge - 4}px`; el.style.width = `${tr.width}px`;
    el.setAttribute("aria-hidden", "true");
    document.body.appendChild(el);
    rowHit = { el, table, k };
    el.addEventListener("pointerleave", () => { if (!rowDrag) clearRowHit(); });
    el.addEventListener("pointerdown", startRowDrag);
  });
  docViewportEl?.addEventListener("scroll", () => { if (!rowDrag) clearRowHit(); }, { passive: true });
  function rowGuide(y, left, w, label) {
    let g = /** @type {HTMLElement | null} */ (document.querySelector(".tbl-row-guide"));
    if (!g) { g = document.createElement("div"); g.className = "tbl-row-guide"; g.setAttribute("aria-hidden", "true"); g.innerHTML = "<span></span>"; document.body.appendChild(g); }
    g.style.top = `${y}px`; g.style.left = `${left}px`; g.style.width = `${w}px`;
    g.querySelector("span").textContent = label || "";
    return g;
  }
  function startRowDrag(e) {
    if (!rowHit || e.button > 0) return;
    e.preventDefault();
    e.stopPropagation();
    const { table, k } = rowHit;
    const row = table.rows[k];
    const p = row && Array.from(row.querySelectorAll("p")).find((q) => q.closest("tr") === row);
    const index = p ? resolveParaIndex(p) : -1;
    if (index < 0 || !originalFileBytes) { clearRowHit(); return; }
    rowHit.el.setPointerCapture?.(e.pointerId);
    const r = row.getBoundingClientRect();
    const sec = table.closest("section.docx");
    const scale = sec && sec.offsetWidth ? sec.getBoundingClientRect().width / sec.offsetWidth : 1;
    // najniżej: wysokość treści wiersza (co najmniej) — wiersz tymczasowo bez wysokości, pomiar, powrót
    const prevH = row.style.height;
    row.style.height = "auto";
    const contentPx = row.getBoundingClientRect().height;
    row.style.height = prevH;
    const twPerPx = 15 / scale; // 1 px CSS = 15 twipów przy 100%
    rowDrag = { id: e.pointerId, table, k, index, top: r.top, y0: r.bottom, y: r.bottom, twPerPx, minY: r.top + Math.max(contentPx, ROW_MIN_TW / twPerPx), tr: table.getBoundingClientRect() };
    document.documentElement.classList.add("is-row-dragging");
    rowGuide(r.bottom, rowDrag.tr.left, rowDrag.tr.width, `${cmText((r.bottom - r.top) * twPerPx)} cm`);
  }
  window.addEventListener("pointermove", (e) => {
    const d = rowDrag;
    if (!d || e.pointerId !== d.id) return;
    if (e.pointerType === "mouse" && e.buttons === 0) { endRowDrag(e); return; } // puszczony poza oknem
    let y = Math.max(d.minY, e.clientY);
    // przyciąganie do pełnych 0,5 cm (Alt — bez)
    if (!e.altKey) {
      const tw = (y - d.top) * d.twPerPx;
      const step = 1440 / 2.54 / 2;
      const snap = Math.round(tw / step) * step;
      const sy = d.top + snap / d.twPerPx;
      if (Math.abs(sy - y) <= 4 && sy >= d.minY) y = sy;
    }
    d.y = y;
    rowGuide(y, d.tr.left, d.tr.width, `${cmText((y - d.top) * d.twPerPx)} cm`);
  });
  const endRowDrag = (e) => {
    const d = rowDrag;
    if (!d || e.pointerId !== d.id) return;
    rowDrag = null;
    document.documentElement.classList.remove("is-row-dragging");
    document.querySelector(".tbl-row-guide")?.remove();
    clearRowHit();
    if (e.type === "pointercancel" || Math.abs(d.y - d.y0) < 1) return;
    runFileEdit({ op: "table", index: d.index, action: "rowHeight", height: Math.round((d.y - d.top) * d.twPerPx) });
  };
  window.addEventListener("pointerup", endRowDrag, true);
  window.addEventListener("pointercancel", endRowDrag, true);

  // ── obrazy ────────────────────────────────────────────────────────────────
  const IMG_MAX_PX = 2400;
  const IMG_KEEP_BYTES = 2.5 * 1024 * 1024;

  // Obraz → bajty do .docx: PNG/JPEG/GIF zostają (gdy nie za duże), resztę (WebP, HEIC…) i zbyt
  // duże zdjęcia przerabiamy w przeglądarce (canvas) — Word nie zna WebP, a 12 MP z aparatu
  // niepotrzebnie puchnie plik.
  async function prepareImage(file) {
    const type = (file.type || "").toLowerCase();
    let bitmap;
    let url = null; // zapasowa droga (np. HEIC w Safari) — adres zwalniany zaraz po odczycie,
    // a ImageBitmap zamykany: inaczej każdy wstawiony obraz trzymał w pamięci cały plik
    try { bitmap = await createImageBitmap(file); } catch (_) {
      url = URL.createObjectURL(file);
      try {
        bitmap = await new Promise((resolve, reject) => {
          const img = new Image();
          img.onload = () => resolve(img);
          img.onerror = reject;
          img.src = url;
        });
      } finally { URL.revokeObjectURL(url); }
    }
    const w0 = bitmap.width; const h0 = bitmap.height;
    const keep = { "image/png": "png", "image/jpeg": "jpeg", "image/jpg": "jpeg", "image/gif": "gif" }[type];
    if (keep && file.size <= IMG_KEEP_BYTES && Math.max(w0, h0) <= IMG_MAX_PX) {
      bitmap.close?.();
      return { bytes: new Uint8Array(await file.arrayBuffer()), ext: keep === "jpeg" ? "jpeg" : keep, mime: keep === "gif" ? "image/gif" : `image/${keep}`, width: w0, height: h0 };
    }
    const k = Math.min(1, IMG_MAX_PX / Math.max(w0, h0));
    const w = Math.max(1, Math.round(w0 * k)); const h = Math.max(1, Math.round(h0 * k));
    const canvas = document.createElement("canvas");
    canvas.width = w; canvas.height = h;
    canvas.getContext("2d").drawImage(bitmap, 0, 0, w, h);
    bitmap.close?.();
    const png = type === "image/png" || type === "image/gif" || type === "image/webp" || type === "image/svg+xml";
    const mime = png ? "image/png" : "image/jpeg";
    const blob = await new Promise((resolve) => canvas.toBlob(resolve, mime, 0.86));
    return { bytes: new Uint8Array(await blob.arrayBuffer()), ext: png ? "png" : "jpeg", mime, width: w, height: h };
  }

  async function insertImageFile(file, p, serial = dwbDocSerial) {
    if (docMoved(serial)) return; // okno wyboru zdjęcia było otwarte, a dokument się zmienił
    if (!file || !/^image\//.test(file.type || "")) { toast(t("imageBadType"), "warning"); return; }
    p = p || caretParagraph();
    if (!p) return;
    const index = resolveParaIndex(p);
    if (index < 0) return;
    let img;
    try { img = await prepareImage(file); } catch (err) {
      log(`Obraz: ${err.message || err}`, "error");
      toast(t("imageBadType"), "warning");
      return;
    }
    if (docMoved(serial)) return;
    const empty = !previewRunsToPlainText(extractRunsFromPreviewParagraph(p)).trim();
    const imgIdx = empty ? index : index + 1;
    await runFileEdit({ op: "imageInsert", index, ...img, name: (file.name || "").replace(/\.[^.]+$/, "") }, { paraIndex: imgIdx + 1, offset: 0 }, serial);
  }

  function pickImage() {
    const p = caretParagraph(); // zapamiętane, zanim okno wyboru zabierze fokus
    if (!p) return;
    const serial = dwbDocSerial;
    const input = document.createElement("input");
    input.type = "file";
    input.accept = "image/*";
    input.addEventListener("change", () => { if (input.files?.[0]) insertImageFile(input.files[0], p, serial); }, { once: true });
    input.click();
  }

  // ── „Zamień obraz” (Word: Zmień obraz): nowy plik w tym samym miejscu i rozmiarze ─────────
  // Zgłoszenie (karty terenu z PDF): nowa mapka ma wejść dokładnie w miejsce starej, bez ruszania
  // układu karty. Ramka (wp:extent) zostaje; proporcje dopasowujemy tutaj, na kanwie — „Wypełnij”
  // przycina brzegi (środek zostaje), „Cała” dokłada białe pasy. Przycięty plik, a nie a:srcRect:
  // tak samo w Wordzie, w podglądzie, w PDF i w każdym innym programie.
  let lastReplace = null; // { index, nth, file, mode, aspect } — przełącznik w karcie
  const caretKey = () => {
    const s = window.getSelection?.();
    if (!s?.rangeCount) return "";
    const r = s.getRangeAt(0);
    const id = (n) => (n ? `${n.nodeName}:${Array.prototype.indexOf.call(n.parentNode?.childNodes || [], n)}:${n.textContent?.length}` : "");
    return `${id(r.startContainer)}@${r.startOffset}|${id(r.endContainer)}@${r.endOffset}`;
  };
  function anchorParaOf(img) {
    if (!img) return null;
    return img.closest?.("p") || img.closest?.(".dwb-page-anchor")?.__dwbAnchorP || null;
  }
  function imageTarget(img) {
    return typeof docImageTargets === "function" ? docImageTargets(host()).find((x) => x.img === img) || null : null;
  }
  function isMovableImage(img) {
    if (!img || readOnlyMode || !img.closest?.(".docx-edit-root")) return false;
    if (docCanvasEl?.classList.contains("doc-reflow-mode")) return false;
    if (!img.closest?.("section.docx")) return false;
    if (wrapModeOf(img) === "inline") return false;
    const p = anchorParaOf(img);
    if (!p || p.closest?.("td, th, header, footer") || img.closest?.("td, th, header, footer")) return false;
    return !!img.closest?.(".dwb-page-anchor, .dwb-anchor-abs, [data-dwb-anchor]");
  }
  async function fitImageToFrame(file, frameAspect, mode) {
    let bitmap;
    let url = null;
    try { bitmap = await createImageBitmap(file); } catch (_) {
      url = URL.createObjectURL(file);
      try {
        bitmap = await new Promise((resolve, reject) => { const im = new Image(); im.onload = () => resolve(im); im.onerror = reject; im.src = url; });
      } finally { URL.revokeObjectURL(url); }
    }
    const w0 = bitmap.width, h0 = bitmap.height;
    const a0 = w0 / h0;
    if (!frameAspect || Math.abs(a0 / frameAspect - 1) < 0.01) { // proporcje prawie te same — plik jak jest
      bitmap.close?.();
      return { ...(await prepareImage(file)), aspect: "same" };
    }
    // obszar źródła (Wypełnij) albo płótno z pasami (Cała); długi bok ≤ IMG_MAX_PX
    let sx = 0, sy = 0, sw = w0, sh = h0, cw, ch, dx = 0, dy = 0, dw, dh;
    if (mode === "fill") {
      if (a0 > frameAspect) { sw = h0 * frameAspect; sx = (w0 - sw) / 2; } else { sh = w0 / frameAspect; sy = (h0 - sh) / 2; }
      const k = Math.min(1, IMG_MAX_PX / Math.max(sw, sh));
      cw = dw = Math.max(1, Math.round(sw * k)); ch = dh = Math.max(1, Math.round(sh * k));
    } else {
      const fw = a0 > frameAspect ? w0 : h0 * frameAspect;
      const fh = a0 > frameAspect ? w0 / frameAspect : h0;
      const k = Math.min(1, IMG_MAX_PX / Math.max(fw, fh));
      cw = Math.max(1, Math.round(fw * k)); ch = Math.max(1, Math.round(fh * k));
      dw = Math.round(w0 * k); dh = Math.round(h0 * k);
      dx = Math.round((cw - dw) / 2); dy = Math.round((ch - dh) / 2);
    }
    const canvas = document.createElement("canvas");
    canvas.width = cw; canvas.height = ch;
    const ctx = canvas.getContext("2d");
    ctx.fillStyle = "#ffffff";
    ctx.fillRect(0, 0, cw, ch);
    ctx.drawImage(bitmap, sx, sy, sw, sh, dx, dy, dw, dh);
    bitmap.close?.();
    const png = /^image\/(png|gif|webp|svg\+xml)$/.test((file.type || "").toLowerCase());
    const mime = png ? "image/png" : "image/jpeg";
    const blob = await new Promise((resolve) => canvas.toBlob(resolve, mime, 0.9));
    return { bytes: new Uint8Array(await blob.arrayBuffer()), ext: png ? "png" : "jpeg", mime, width: cw, height: ch, aspect: "fitted" };
  }
  async function replaceImageWith(img, file, mode = "fill", serial = dwbDocSerial) {
    if (docMoved(serial)) return;
    if (!file || !/^image\//.test(file.type || "")) { toast(t("imageBadType"), "warning"); return; }
    if (!imageTarget(img) || imageTarget(img).paraIndex < 0) { toast(t("imageReplaceFailed"), "warning"); return; }
    const frame = img.offsetWidth && img.offsetHeight ? img.offsetWidth / img.offsetHeight : 0;
    let prepared;
    try { prepared = await fitImageToFrame(file, frame, mode); } catch (err) {
      log(`Obraz: ${err.message || err}`, "error");
      toast(t("imageBadType"), "warning");
      return;
    }
    // miejsce obrazu PO dekodowaniu pliku (duże zdjęcie = chwila): Enter / przerysowanie w tym czasie
    // przesuwało numer akapitu — zamiana trafiała w inny obraz albo w nic
    if (typeof waitInlineStructuralIdle === "function") await waitInlineStructuralIdle();
    if (docMoved(serial)) return;
    const tg = img.isConnected ? imageTarget(img) : null;
    if (!tg || tg.paraIndex < 0) { toast(t("imageReplaceFailed"), "warning"); return; }
    if (imgCard) imgCard.busy = true;
    const { aspect, ...data } = prepared;
    const n = await applyDocumentEdit({ op: "imageReplace", index: tg.paraIndex, nth: tg.nth, count: tg.count, ...data })
      .catch((err) => { log(`Obraz: ${err.message || err}`, "error"); return 0; });
    if (docMoved(serial, false)) return;
    if (!n) { if (imgCard) imgCard.busy = false; toast(t("imageReplaceFailed"), "warning"); return; }
    lastReplace = { index: tg.paraIndex, nth: tg.nth, file, mode, aspect };
    await whenEditable();
    if (docMoved(serial, false)) return;
    const again = typeof docImageTargets === "function" ? docImageTargets(host()).find((x) => x.paraIndex === tg.paraIndex && x.nth === tg.nth) : null;
    hideImageCard();
    if (again && !readOnlyMode) showImageCard(again.img);
    if (aspect !== "same") toast(t(mode === "fill" ? "imageReplacedFill" : "imageReplacedFit"), "info");
  }
  function pickReplacement(img) {
    if (!img) return;
    const serial = dwbDocSerial;
    const input = document.createElement("input");
    input.type = "file";
    input.accept = "image/*";
    input.addEventListener("change", () => { if (input.files?.[0]) replaceImageWith(img, input.files[0], "fill", serial); }, { once: true });
    input.click();
  }
  // Plik obrazu upuszczony NA obraz w dokumencie (Edycja) = zamiana (zamiast otwarcia pliku)
  const imgUnder = (e) => {
    const img = e.target?.closest?.(".docx-preview-host img");
    return img && !readOnlyMode && img.closest(".docx-edit-root") && imageTarget(img) ? img : null;
  };
  const dragImageFile = (e) => Array.from(e.dataTransfer?.items || []).some((it) => it.kind === "file" && /^image\//.test(it.type || ""));
  let dropHover = null;
  docCanvasEl?.addEventListener("dragover", (e) => {
    const img = dragImageFile(e) ? imgUnder(e) : null;
    if (dropHover && dropHover !== img) dropHover.classList.remove("img-drop-target");
    dropHover = img;
    if (!img) return;
    e.preventDefault();
    e.dataTransfer.dropEffect = "copy";
    img.classList.add("img-drop-target");
  });
  docCanvasEl?.addEventListener("dragleave", (e) => { if (dropHover && e.target === dropHover) { dropHover.classList.remove("img-drop-target"); dropHover = null; } });
  docCanvasEl?.addEventListener("drop", (e) => {
    dropHover?.classList.remove("img-drop-target");
    dropHover = null;
    const img = imgUnder(e);
    const files = Array.from(e.dataTransfer?.files || []);
    if (!img || files.length !== 1 || !/^image\//.test(files[0].type || "")) return;
    e.preventDefault(); // app-frame.js: upuszczony plik otwierałby się jako dokument
    e.stopPropagation();
    replaceImageWith(img, files[0], "fill");
  }, true);

  // Karta obrazu: klik w obraz w Edycji — rozmiar (suwak, % szerokości tekstu), wyrównanie, podgląd
  // (imageViewer: pół / cały ekran, przybliżanie), opis, usuń.
  let imgCard = null; // { el, img, p }
  let imgNudge = null; // aktywna seria strzałek do zapisu jako 1 krok Cofnij
  function hideImageCard() {
    if (imgNudge) flushImageNudge();
    if (!imgCard) return;
    imgCard.img.classList.remove("img-selected", "img-movable", "img-dragging");
    imgCard.img.closest?.(".img-anchor-selected")?.classList.remove("img-anchor-selected");
    imgCard.img.closest?.(".is-dragging")?.classList.remove("is-dragging");
    imgCard.el.remove();
    imgCard.handles?.remove();
    imgCard = null;
  }
  // ── przyciąganie rozmiaru obrazu (jak w Wordzie: obraz „staje” na typowych szerokościach) ──
  // Cele w px układu: ¼, ⅓, ½, ⅔, ¾ i cała szerokość tekstu, rozmiar oryginalny (piksele pliku)
  // i szerokości innych obrazów w dokumencie („tej samej szerokości co…”).
  const IMG_SNAP_PCT = [25, 100 / 3, 50, 200 / 3, 75, 100];
  function imageSnapTargets(img, textPx) {
    /** @type {{ w: number, label: string, src?: Element }[]} */
    const out = IMG_SNAP_PCT.map((pct) => ({ w: textPx * pct / 100, label: `${Math.round(pct)}%` }));
    if (img.naturalWidth && img.naturalWidth < textPx * 0.98) out.push({ w: img.naturalWidth, label: t("imageSnapOriginal") });
    host()?.querySelectorAll("img").forEach((o) => {
      if (o === img || !o.closest(".docx-edit-root")) return;
      const w = imageDocWidthPx(o);
      if (w > 8 && w < textPx * 1.001) out.push({ w, label: t("imageSnapSame"), src: o });
    });
    return out;
  }
  // najbliższy cel w tolerancji (px układu); trzymany cel puszcza dopiero przy 1,8 × tolerancji
  function snapImageWidth(w, targets, tol, held) {
    let best = null;
    targets.forEach((tg) => { const d = Math.abs(tg.w - w); if (d <= tol && (!best || d < Math.abs(best.w - w))) best = tg; });
    if (!best && held && Math.abs(held.w - w) <= tol * 1.8) best = held;
    return best;
  }
  function imagePct(img, p) {
    const w = p.clientWidth - parseFloat(getComputedStyle(p).paddingLeft || "0") - parseFloat(getComputedStyle(p).paddingRight || "0");
    return Math.max(5, Math.min(100, Math.round((img.getBoundingClientRect().width / (w || 1)) * 100 / (docZoomScale(img) || 1))));
  }
  // Skala dokumentu na ekranie (zoom, transform Widoku desktopowego, gest) — mierzona wprost:
  // szerokość akapitu na ekranie / jego szerokość w układzie.
  function docZoomScale(el) {
    const p = anchorParaOf(el) || el?.closest?.("p") || docCanvasEl?.querySelector(".docx-preview-host section.docx article p");
    const w = p?.offsetWidth;
    return w ? p.getBoundingClientRect().width / w || 1 : 1;
  }
  // Szerokość tekstu akapitu (układ, bez zoomu) — zapas, zanim przyjdzie szerokość z pliku.
  function imageTextWidth(p) {
    const cs = getComputedStyle(p);
    return p.clientWidth - parseFloat(cs.paddingLeft || "0") - parseFloat(cs.paddingRight || "0");
  }
  // 100% suwaka = szerokość tekstu STRONY z pliku (papier − marginesy sekcji), tak jak liczy zapis
  // (composeTextWidthTwips) i Word. W Widoku mobilnym akapit ma szerokość ekranu, więc pomiar
  // z ekranu dawał inny procent niż plik: „25%” pokazywało obraz na ~44% ekranu, a po puszczeniu
  // suwaka obraz „dociągał” (sprawdzone na symulatorze iPhone'a).
  async function pageTextPx(index) {
    if (!originalFileBytes || typeof composeTextWidthTwips !== "function") return 0;
    const doc = await getDocumentXmlDom(originalFileBytes).catch(() => null);
    const p = doc ? collectParagraphElements(doc.documentElement, "all")[index] : null;
    return p ? composeTextWidthTwips(doc, p) / 15 : 0; // 1440 tw = 96 px
  }
  // Szerokość obrazu w dokumencie (z pliku: docx-preview daje ją w pt), nie przycięta do ekranu.
  function imageDocWidthPx(img) {
    const w = img.style.width || "";
    const n = parseFloat(w);
    if (!n) return img.offsetWidth;
    return /pt$/.test(w) ? n * 96 / 72 : /cm$/.test(w) ? n * 96 / 2.54 : n;
  }
  function showImageCard(img) {
    const p = anchorParaOf(img);
    if (!p) return;
    const index = resolveParaIndex(p);
    if (index < 0) return;
    hideImageCard();
    hideLinkCard();
    img.classList.add("img-selected");
    img.classList.toggle("img-movable", isMovableImage(img));
    img.closest?.(".dwb-page-anchor, .dwb-anchor-abs")?.classList.add("img-anchor-selected");
    window.getSelection?.()?.removeAllRanges();
    const el = document.createElement("div");
    el.className = "image-card";
    el.setAttribute("role", "toolbar");
    el.setAttribute("aria-label", t("imageTools"));
    const pct0 = imagePct(img, p);
    el.innerHTML = `<label class="image-size"><span class="image-size-val"></span><input type="range" min="10" max="100" step="5"></label>
      <span class="tb-sep" aria-hidden="true"></span>
      <button type="button" class="tb-btn" data-align="left"></button><button type="button" class="tb-btn" data-align="center"></button><button type="button" class="tb-btn" data-align="right"></button>
      <button type="button" class="tb-btn ic-wrap" aria-haspopup="menu"></button>
      <span class="tb-sep" aria-hidden="true"></span>
      <button type="button" class="tb-btn ic-replace"></button><button type="button" class="tb-btn ic-fit" hidden></button>
      <span class="tb-sep" aria-hidden="true"></span>
      <button type="button" class="tb-btn ic-view"></button><button type="button" class="tb-btn ic-alt"></button><button type="button" class="tb-btn ic-del"></button>`;
    const range = el.querySelector("input");
    const val = el.querySelector(".image-size-val");
    range.value = String(Math.round(pct0 / 5) * 5);
    range.setAttribute("aria-label", t("imageSize"));
    val.textContent = `${range.value}%`;
    // Suwak (zgłoszenie: „miga, skacze”): karta stała w miejscu, dopóki trzymasz suwak — dawniej
    // jechała za zmieniającym się obrazem, suwak uciekał spod palca/myszy i sam zmieniał wartość
    // (sprzężenie zwrotne). Podgląd na żywo liczony z szerokości tekstu (tak jak plik), więc po
    // zapisie obraz nie „dociąga” o kilka pikseli. Zapis: po puszczeniu suwaka, a ze strzałek —
    // gdy przestaniesz naciskać (jedno przerysowanie zamiast jednego na krok).
    let dragging = false;
    let commitTimer = 0;
    const commit = () => {
      clearTimeout(commitTimer);
      if (!imgCard || imgCard.el !== el || +range.value === imgCard.savedPct) return;
      imgCard.savedPct = +range.value;
      imageEdit(imgCard.index, { action: "size", widthPct: +range.value });
    };
    const release = () => {
      if (!dragging) return;
      dragging = false;
      window.removeEventListener("pointerup", release, true);
      window.removeEventListener("pointercancel", release, true);
      commit();
      placeImageCard();
    };
    range.addEventListener("pointerdown", () => {
      dragging = true;
      // puszczenie także poza suwakiem (przeciągnięcie za kartę)
      window.addEventListener("pointerup", release, true);
      window.addEventListener("pointercancel", release, true);
    });
    range.addEventListener("lostpointercapture", release);
    range.addEventListener("input", () => {
      if (!imgCard || imgCard.el !== el) return;
      const im = imgCard.img;
      const tp = imgCard.textPx || imageTextWidth(imgCard.p);
      const maxH = pageTextHeightPx(im.closest("section.docx"));
      const aspect = im.naturalWidth ? im.naturalHeight / im.naturalWidth : (im.offsetWidth ? im.offsetHeight / im.offsetWidth : 0);
      let w = tp * Number(range.value) / 100;
      if (maxH > 0 && aspect > 0 && w * aspect > maxH) {
        w = maxH / aspect;
        range.value = String(Math.max(10, Math.round(w / tp * 100)));
      }
      val.textContent = `${range.value}%`;
      applyLiveImageBox(im, imgCard.p, w, aspect ? w * aspect : 0); // podgląd na żywo (jak w pliku, razem z ramką i opływaniem)
      if (imgCard.handles) imgCard.placeHandles(im.getBoundingClientRect());
    });
    range.addEventListener("change", () => {
      if (dragging) return; // zapis przy puszczeniu
      clearTimeout(commitTimer);
      commitTimer = setTimeout(commit, 450); // strzałki / Page Up/Down
    });
    range.addEventListener("blur", () => { if (commitTimer) commit(); });
    const hint = (b, key) => { b.setAttribute("aria-label", t(key)); b.dataset.hint = ""; b.dataset.hintPl = I18N.pl[key]; b.dataset.hintEn = I18N.en[key]; b.dataset.hintDelay = "0.4"; };
    /** @type {NodeListOf<HTMLElement>} */ (el.querySelectorAll("[data-align]")).forEach((b) => {
      hint(b, ALIGN_KEYS[b.dataset.align]);
      b.innerHTML = alignSvg(b.dataset.align);
      b.addEventListener("click", () => imageEdit(imgCard.index, { action: "align", align: b.dataset.align }));
    });
    // Zawijanie tekstu (jak „Opcje układu” obok obrazu w Wordzie)
    const wrapBtn = el.querySelector(".ic-wrap");
    hint(wrapBtn, "imageWrap");
    wrapBtn.addEventListener("click", () => openPop(wrapBtn, (pop) => buildWrapMenu(pop, imgCard.index, imgCard.img)));
    syncImageCardState(el, img, p);
    const repl = el.querySelector(".ic-replace");
    hint(repl, "imageReplace");
    repl.innerHTML = ICON('<rect x="3" y="5" width="13" height="11" rx="1.5"/><path d="m3 14 4-4 3 3"/><path d="M14 20h5a2 2 0 0 0 2-2v-5"/><polyline points="18 16 21 13 24 16" transform="translate(-3 0)"/>');
    repl.addEventListener("click", () => pickReplacement(imgCard.img));
    // po „Zamień”: przycięcie do ramki ↔ cały obraz z białymi pasami (Word: Przytnij ▸ Wypełnij / Dopasuj)
    const fit = /** @type {HTMLElement | null} */ (el.querySelector(".ic-fit"));
    const tgt = imageTarget(img);
    if (lastReplace && tgt && lastReplace.index === tgt.paraIndex && lastReplace.nth === tgt.nth && lastReplace.aspect !== "same") {
      fit.hidden = false;
      const key = lastReplace.mode === "fill" ? "imageFitWhole" : "imageFitFill";
      hint(fit, key);
      fit.innerHTML = lastReplace.mode === "fill"
        ? ICON('<rect x="3" y="3" width="18" height="18" rx="1.5"/><rect x="6" y="8" width="12" height="8" rx="1"/>')
        : ICON('<rect x="3" y="3" width="18" height="18" rx="1.5"/><path d="M8 3v18M16 3v18" stroke-dasharray="2 2"/>');
      fit.addEventListener("click", () => replaceImageWith(imgCard.img, lastReplace.file, lastReplace.mode === "fill" ? "fit" : "fill"));
    }
    const view = el.querySelector(".ic-view");
    hint(view, "imageView");
    view.innerHTML = ICON('<circle cx="11" cy="11" r="7"/><line x1="21" y1="21" x2="16" y2="16"/><line x1="11" y1="8" x2="11" y2="14"/><line x1="8" y1="11" x2="14" y2="11"/>');
    view.addEventListener("click", () => { if (typeof imageViewer !== "undefined") imageViewer.open(imgCard.img); });
    const alt = el.querySelector(".ic-alt");
    hint(alt, "imageAlt");
    alt.innerHTML = '<span class="ic-alt-text">ALT</span>';
    alt.addEventListener("click", () => openAltForm(imgCard.index, imgCard.img));
    const del = el.querySelector(".ic-del");
    hint(del, "imageDelete");
    del.innerHTML = ICON('<polyline points="3 6 5 6 21 6"/><path d="M19 6l-1 14a2 2 0 0 1-2 2H8a2 2 0 0 1-2-2L5 6"/>');
    del.addEventListener("click", () => { const { index: i, img: im } = imgCard; hideImageCard(); imageEdit(i, { action: "delete" }, false, im); });
    el.addEventListener("mousedown", (e) => { if (/** @type {Element} */ (e.target).closest("button")) e.preventDefault(); });
    document.body.appendChild(el);
    // Uchwyty w rogach (jak w Wordzie): przeciąganie zmienia szerokość z zachowaniem proporcji,
    // z przyciąganiem (imageSnapTargets); Alt — bez przyciągania. Klawiatura: suwak w karcie.
    const handles = document.createElement("div");
    handles.className = "img-handles";
    handles.setAttribute("aria-hidden", "true");
    ["nw", "ne", "se", "sw"].forEach((h) => { const d = document.createElement("div"); d.className = "img-h"; d.dataset.h = h; handles.appendChild(d); });
    const badge = document.createElement("div");
    badge.className = "img-snap-badge";
    badge.hidden = true;
    const guide = document.createElement("div");
    guide.className = "img-snap-guide";
    guide.hidden = true;
    handles.append(badge, guide);
    document.body.appendChild(handles);
    let hdrag = null;
    const placeHandles = (r) => {
      handles.style.left = `${r.left}px`; handles.style.top = `${r.top}px`;
      handles.style.width = `${r.width}px`; handles.style.height = `${r.height}px`;
    };
    handles.addEventListener("pointerdown", (e) => {
      const h = /** @type {HTMLElement | null} */ (/** @type {Element} */ (e.target).closest(".img-h"));
      if (!h || !imgCard || imgCard.el !== el || e.button > 0) return;
      e.preventDefault();
      e.stopPropagation();
      h.setPointerCapture?.(e.pointerId);
      const im = imgCard.img;
      const r = im.getBoundingClientRect();
      const s = docZoomScale(im) || 1;
      const textPx = imgCard.textPx || imageTextWidth(imgCard.p);
      const floating = isMovableImage(im);
      const anchorEl = floating ? im.closest(".dwb-page-anchor, .dwb-anchor-abs, [data-dwb-anchor]") : null;
      const sec = im.closest("section.docx");
      const aspect = im.naturalWidth ? im.naturalHeight / im.naturalWidth : r.height / (r.width || 1);
      const maxH = pageTextHeightPx(sec);
      const maxW = maxH > 0 && aspect > 0 ? Math.min(textPx, maxH / aspect) : textPx;
      const center = !floating && getComputedStyle(imgCard.p).textAlign === "center";
      let x0Doc = 0, y0Doc = 0, offX = 0, offY = 0, pLeft = 0, pTop = 0;
      if (floating && anchorEl && sec) {
        const sr = sec.getBoundingClientRect();
        const ar = anchorEl.getBoundingClientRect();
        const par = anchorEl.offsetParent || anchorEl.parentElement;
        const pr = par && par !== sec ? par.getBoundingClientRect() : sr;
        const pcs = par && par !== sec ? getComputedStyle(par) : null;
        const bL = pcs ? parseFloat(pcs.borderLeftWidth) || 0 : 0;
        const bT = pcs ? parseFloat(pcs.borderTopWidth) || 0 : 0;
        x0Doc = (r.left - sr.left) / s;
        y0Doc = (r.top - sr.top) / s;
        offX = (r.left - ar.left) / s;
        offY = (r.top - ar.top) / s;
        pLeft = (pr.left - sr.left) / s + bL;
        pTop = (pr.top - sr.top) / s + bT;
      }
      hdrag = {
        id: e.pointerId, h: h.dataset.h, x0: e.clientX, y0: e.clientY,
        w0: r.width / s, h0: r.height / s, aspect, s, textPx, maxW, k: center ? 2 : 1,
        floating: !!(floating && anchorEl && sec), anchorEl, sec, x0Doc, y0Doc, x: x0Doc, y: y0Doc, offX, offY, pLeft, pTop,
        targets: imageSnapTargets(im, textPx).filter((t) => t.w <= maxW + 1), tol: (e.pointerType === "touch" ? 12 : 6) / s, held: null, w: r.width / s,
      };
      dragging = true;
      handles.classList.add("is-dragging");
    });
    handles.addEventListener("pointermove", (e) => {
      if (!hdrag || e.pointerId !== hdrag.id || !imgCard) return;
      const d = hdrag;
      const sx = d.h.includes("e") ? 1 : -1, sy = d.h.includes("s") ? 1 : -1;
      const byX = sx * (e.clientX - d.x0) * d.k / d.s;
      const byY = sy * (e.clientY - d.y0) * d.k / d.s / (d.aspect || 1);
      let w = d.w0 + (Math.abs(byY) > Math.abs(byX) ? byY : byX);
      w = Math.max(d.textPx * 0.05, Math.min(d.maxW, w));
      const sn = e.altKey ? null : snapImageWidth(w, d.targets, d.tol, d.held);
      d.held = sn;
      if (sn) w = Math.min(d.maxW, sn.w);
      d.w = w;
      const hgt = w * (d.aspect || 1);
      const im = imgCard.img;
      if (d.floating && d.anchorEl) {
        d.x = d.h.includes("w") ? d.x0Doc + (d.w0 - w) : d.x0Doc;
        d.y = d.h.includes("n") ? d.y0Doc + (d.h0 - hgt) : d.y0Doc;
        const relX = d.anchorEl.parentElement === d.sec ? d.x : d.x - d.pLeft;
        const relY = d.anchorEl.parentElement === d.sec ? d.y : d.y - d.pTop;
        applyLiveImageBox(im, imgCard.p, w, hgt, relX - d.offX, relY - d.offY);
      } else {
        applyLiveImageBox(im, imgCard.p, w, hgt);
      }
      const pct = Math.round(w / d.textPx * 1000) / 10;
      range.value = String(Math.round(pct));
      val.textContent = `${Math.round(pct)}%`;
      const r = im.getBoundingClientRect();
      placeHandles(r);
      badge.hidden = false;
      badge.textContent = sn ? (sn.label.endsWith("%") ? sn.label : `${sn.label} · ${Math.round(pct)}%`) : `${Math.round(pct)}%`;
      badge.classList.toggle("is-snap", !!sn);
      // linia przyciągania: prawa (albo lewa) krawędź obrazu przez całą kartkę
      const sec = im.closest("section.docx");
      guide.hidden = !sn;
      if (sn && sec) {
        const sr = sec.getBoundingClientRect();
        const vr = docViewportEl?.getBoundingClientRect() || sr;
        const top = Math.max(sr.top, vr.top), bottom = Math.min(sr.bottom, vr.bottom); // tylko w widocznym obszarze dokumentu
        guide.style.left = `${(d.h.includes("e") ? r.right : r.left) - r.left}px`;
        guide.style.top = `${top - r.top}px`;
        guide.style.height = `${Math.max(0, bottom - top)}px`;
      }
    });
    const endHandle = (e) => {
      if (!hdrag || e.pointerId !== hdrag.id) return;
      const d = hdrag;
      hdrag = null;
      dragging = false;
      handles.classList.remove("is-dragging");
      badge.hidden = true;
      guide.hidden = true;
      if (!imgCard || imgCard.el !== el) return;
      const pct = Math.max(5, Math.min(100, Math.round(d.w / d.textPx * 1000) / 10));
      const movedCorner = d.floating && d.sec && (d.h.includes("w") || d.h.includes("n")) && (Math.abs(d.x - d.x0Doc) > 0.5 || Math.abs(d.y - d.y0Doc) > 0.5);
      if (!movedCorner && Math.abs(pct - imgCard.savedPct) < 0.05) { placeImageCard(); return; }
      imgCard.savedPct = pct;
      if (movedCorner) {
        const sheet = typeof window.dwbSnap !== "undefined" ? window.dwbSnap.sheetAt(d.sec, d.y) : null;
        const xPt = Math.round(d.x * 0.75 * 100) / 100;
        const yPt = Math.round((d.y - (sheet?.top || 0)) * 0.75 * 100) / 100;
        imageEdit(imgCard.index, { action: "size", widthPct: pct, xPt, yPt });
      } else {
        imageEdit(imgCard.index, { action: "size", widthPct: pct });
      }
    };
    handles.addEventListener("pointerup", endHandle);
    handles.addEventListener("pointercancel", endHandle);
    imgCard = { el, img, p, index, savedPct: +range.value, isDragging: () => dragging, textPx: 0, caret: caretKey(), handles, placeHandles };
    placeImageCard();
    // procent względem strony z pliku (Widok mobilny ≠ szerokość ekranu)
    pageTextPx(index).then((tp) => {
      if (!tp || imgCard?.el !== el || dragging) return;
      imgCard.textPx = tp;
      const pct = Math.max(10, Math.min(100, Math.round(imageDocWidthPx(img) / tp * 100 / 5) * 5));
      range.value = String(pct);
      val.textContent = `${pct}%`;
      imgCard.savedPct = pct;
    });
  }
  function placeImageCard() {
    if (!imgCard || imgCard.busy || imgCard.isDragging?.()) return; // przy przesuwaniu suwaka karta stoi
    if (!imgCard.img?.isConnected) { hideImageCard(); return; }
    const vv = window.visualViewport;
    const r = imgCard.img.getBoundingClientRect();
    const vp = docViewportEl?.getBoundingClientRect();
    if (vp && (r.bottom < vp.top || r.top > vp.bottom)) { imgCard.el.style.visibility = "hidden"; if (imgCard.handles) imgCard.handles.style.visibility = "hidden"; return; }
    imgCard.el.style.visibility = "";
    if (imgCard.handles) { imgCard.handles.style.visibility = ""; imgCard.placeHandles(r); }
    const viewW = vv ? vv.width : window.innerWidth;
    const viewH = vv ? vv.height : window.innerHeight;
    const w = imgCard.el.offsetWidth; const h = imgCard.el.offsetHeight;
    const left = Math.max(8, Math.min(r.left + r.width / 2 - w / 2, viewW - w - 8));
    // pod obrazem, a gdy nie ma miejsca — nad nim (albo przy dolnej krawędzi widoku)
    let top = r.bottom + 8;
    if (top + h > viewH - 8) top = r.top - h - 8 >= 8 ? r.top - h - 8 : viewH - h - 8;
    imgCard.el.style.left = `${left + (vv ? vv.offsetLeft : 0)}px`;
    imgCard.el.style.top = `${top + (vv ? vv.offsetTop : 0)}px`;
  }
  // Zmiana obrazu w pliku + przerysowanie. Karta zostaje TA SAMA (bez znikania i ponownego
  // „wjazdu”) i po przerysowaniu przypina się do nowego elementu obrazu.
  const WRAP_ICONS = {
    inline: '<rect x="9" y="8" width="6" height="6" rx="1"/><line x1="3" y1="11" x2="8" y2="11"/><line x1="16" y1="11" x2="21" y2="11"/><line x1="3" y1="18" x2="21" y2="18"/><line x1="3" y1="4" x2="21" y2="4"/>',
    square: '<rect x="3" y="7" width="8" height="8" rx="1"/><line x1="14" y1="7" x2="21" y2="7"/><line x1="14" y1="11" x2="21" y2="11"/><line x1="14" y1="15" x2="21" y2="15"/><line x1="3" y1="19" x2="21" y2="19"/><line x1="3" y1="3" x2="21" y2="3"/>',
    topBottom: '<rect x="7" y="8" width="10" height="8" rx="1"/><line x1="3" y1="4" x2="21" y2="4"/><line x1="3" y1="20" x2="21" y2="20"/>',
    behind: '<rect x="6" y="5" width="12" height="14" rx="1" fill="currentColor" opacity=".25" stroke="none"/><line x1="3" y1="8" x2="21" y2="8"/><line x1="3" y1="12" x2="21" y2="12"/><line x1="3" y1="16" x2="21" y2="16"/>',
    front: '<line x1="3" y1="8" x2="21" y2="8"/><line x1="3" y1="12" x2="21" y2="12"/><line x1="3" y1="16" x2="21" y2="16"/><rect x="6" y="5" width="12" height="14" rx="1" fill="var(--surface)"/>',
  };
  // bieżący tryb z podglądu (docx-preview: data-dwb-anchor { w, b } na obrazie pływającym)
  function wrapModeOf(img) {
    const a = img?.closest?.("[data-dwb-anchor]");
    if (!a) return "inline";
    let d = {};
    try { d = JSON.parse(a.dataset.dwbAnchor); } catch (_) { /* nic */ }
    if (d.w === "wrapTopAndBottom") return "topBottom";
    if (d.w === "wrapNone") return d.b ? "behind" : "front";
    return "square";
  }
  function syncImageCardState(cardEl, img, p) {
    if (!cardEl || !img) return;
    const mode = wrapModeOf(img);
    const wrapBtn = cardEl.querySelector(".ic-wrap");
    if (wrapBtn) wrapBtn.innerHTML = ICON(WRAP_ICONS[mode] || WRAP_ICONS.square);
    let curAlign = null;
    const anc = img.closest?.("[data-dwb-anchor]");
    if (anc) {
      let d = null;
      try { d = JSON.parse(anc.dataset.dwbAnchor); } catch (_) { d = null; }
      if (d?.ha === "left" || d?.ha === "center" || d?.ha === "right") curAlign = d.ha;
    } else if (p) {
      const ta = getComputedStyle(p).textAlign;
      if (ta === "center") curAlign = "center";
      else if (ta === "right" || ta === "end") curAlign = "right";
      else if (ta === "left" || ta === "start") curAlign = "left";
    }
    cardEl.querySelectorAll("[data-align]").forEach((b) => {
      const on = b.dataset.align === curAlign;
      b.classList.toggle("active", on);
      b.setAttribute("aria-pressed", String(on));
    });
  }
  function buildWrapMenu(el, index, img) {
    el.classList.add("compose-pop-insert", "compose-pop-wrap");
    popCap(el, t("imageWrap"));
    const cur = wrapModeOf(img);
    [["inline", "wrapInline", "wrapInlineDesc"], ["square", "wrapSquare", "wrapSquareDesc"], ["topBottom", "wrapTopBottom", "wrapTopBottomDesc"], ["behind", "wrapBehind", "wrapBehindDesc"], ["front", "wrapFront", "wrapFrontDesc"]].forEach(([mode, key, desc]) => {
      const b = popItem(el, { label: t(key), desc: t(desc), icon: ICON(WRAP_ICONS[mode]), onPick: () => imageEdit(index, { action: "wrap", wrap: mode }, true, img) });
      b.dataset.wrap = mode;
      b.setAttribute("role", "menuitemradio");
      b.setAttribute("aria-checked", String(mode === cur));
      b.classList.toggle("is-current", mode === cur);
    });
  }

  async function syncQuietImageIsland(p, index, nth) {
    if (!p || !originalFileBytes || typeof docIslandXml === "undefined") return;
    const serial = dwbDocSerial;
    const doc = await getDocumentXmlDom(originalFileBytes).catch(() => null);
    if (!doc || docMoved(serial, false)) return;
    const xmlP = collectParagraphElements(doc.documentElement, "all")[index];
    if (!xmlP) return;
    const imgRuns = composeImageRuns(xmlP);
    const updatedRun = imgRuns[nth | 0];
    if (!updatedRun) return;
    const marks = [...p.querySelectorAll('[data-cm-kind="obj"], [data-cm-kind="obj-mark"]')]
      .filter((el) => /<w:drawing\b|<w:pict\b/.test(docIslandXml.get(el.dataset.cm) || ""));
    const mark = marks[nth | 0];
    if (mark && mark.dataset.cm) {
      docIslandXml.set(mark.dataset.cm, new XMLSerializer().serializeToString(updatedRun));
    }
    if (typeof baselineParagraphRuns !== "undefined" && baselineParagraphRuns[index]) {
      baselineParagraphRuns[index] = extractRunsFromParagraphXml(xmlP);
    }
  }

  async function imageEdit(index, edit, reselect = true, img0 = imgCard?.index === index ? imgCard.img : null) {
    // który obraz akapitu (przy kilku obrazach / polu tekstowym obok) — ten z karty albo podany
    // (menu zawijania: wybór zamyka kartę, więc obraz przychodzi z menu)
    const tg = img0?.isConnected ? imageTarget(img0) : null;
    const which = edit.nth != null ? { nth: edit.nth, count: edit.count } : (tg && tg.paraIndex === index ? { nth: tg.nth, count: tg.count } : {});
    if (imgCard && reselect) imgCard.busy = true;
    const { _quietMeta, ...opEdit } = edit;
    const serial = dwbDocSerial;
    const n = await applyDocumentEdit({ op: "image", index, ...which, ...opEdit }).catch((err) => { log(`Obraz: ${err.message || err}`, "error"); return 0; });
    if (opEdit.quiet) {
      if (n > 0 && img0?.isConnected) {
        if (_quietMeta) _quietMeta();
        await syncQuietImageIsland(anchorParaOf(img0), index, which.nth | 0);
      }
      if (imgCard && imgCard.img === img0) {
        imgCard.busy = false;
        placeImageCard();
      }
      return n;
    }
    if (!reselect) return n;
    await whenEditable();
    if (docMoved(serial, false)) return n;
    const nextIndex = edit.toIndex != null ? edit.toIndex : index;
    const movedPara = edit.toIndex != null && edit.toIndex !== index;
    const imgs = docImageTargets(host()).filter((x) => x.paraIndex === nextIndex);
    const img = (movedPara ? imgs[imgs.length - 1] : imgs[which.nth | 0] || imgs[0])?.img;
    if (!img || readOnlyMode) { hideImageCard(); return n; }
    if (imgCard?.el.isConnected && imgCard.index === index) {
      imgCard.img.classList.remove("img-selected", "img-movable", "img-dragging");
      imgCard.img.closest?.(".img-anchor-selected")?.classList.remove("img-anchor-selected");
      img.classList.add("img-selected");
      img.classList.toggle("img-movable", isMovableImage(img));
      img.closest?.(".dwb-page-anchor, .dwb-anchor-abs")?.classList.add("img-anchor-selected");
      imgCard.img = img;
      imgCard.p = anchorParaOf(img);
      imgCard.index = nextIndex;
      imgCard.busy = false;
      syncImageCardState(imgCard.el, imgCard.img, imgCard.p);
      placeImageCard();
      return n;
    }
    showImageCard(img);
    return n;
  }
  // ── swobodne przesuwanie obrazów pływających (window.dwbSnap) + strzałki + podpowiedź „W linii” ──
  const imgGuideLayer = typeof window.dwbSnap !== "undefined" ? window.dwbSnap.createGuideLayer() : null;
  let imgDrag = null;
  let imgScrollRaf = 0;
  let lastInlineHintAt = -Infinity;
  let swallowImgClick = false;
  let swallowImgClickTimer = 0;

  function pageTextHeightPx(sec) {
    if (!sec) return 0;
    const guide = sec.querySelector(":scope > .dwb-page-margin-guide");
    if (guide) {
      const h = parseFloat(guide.style.height) || 0;
      const pt = parseFloat(guide.style.getPropertyValue("--dwb-guide-top")) || 0;
      const pb = parseFloat(guide.style.getPropertyValue("--dwb-guide-bottom")) || 0;
      if (h > pt + pb + 40) return h - pt - pb;
    }
    const cs = getComputedStyle(sec);
    const pageH = parseFloat(sec.dataset?.dwbPageH) || parseFloat(cs.minHeight) || 0;
    const pt = parseFloat(cs.paddingTop) || 0;
    const pb = parseFloat(cs.paddingBottom) || 0;
    return pageH > pt + pb + 40 ? pageH - pt - pb : 0;
  }

  function applyLiveImageBox(im, p, w, h, relLeft, relTop) {
    if (!im) return;
    im.style.width = `${Math.round(w * 100) / 100}px`;
    im.style.height = h > 0 ? `${Math.round(h * 100) / 100}px` : "auto";
    const anchorEl = im.closest?.(".dwb-page-anchor, .dwb-anchor-abs");
    if (anchorEl) {
      if (anchorEl.style.width) anchorEl.style.width = `${Math.round(w * 100) / 100}px`;
      if (anchorEl.style.height && h > 0) anchorEl.style.height = `${Math.round(h * 100) / 100}px`;
      if (relLeft != null) anchorEl.style.left = `${Math.round(relLeft * 100) / 100}px`;
      if (relTop != null) anchorEl.style.top = `${Math.round(relTop * 100) / 100}px`;
      const mode = wrapModeOf(im);
      const sec = anchorEl.closest?.("section.docx");
      if (sec && (mode === "square" || mode === "topBottom") && typeof layoutSectionWraps === "function" && !docCanvasEl?.classList.contains("doc-reflow-mode")) {
        layoutSectionWraps(sec, { live: true, preserveSelection: false });
      }
    }
  }

  function avoidPageGaps(sec, y, h) {
    if (!sec || !(h > 0)) return y;
    const bands = [...sec.querySelectorAll(":scope > .dwb-page-gap-band")];
    if (!bands.length) return y;
    const guide = sec.querySelector(":scope > .dwb-page-margin-guide");
    const sheetH = guide ? (parseFloat(guide.style.height) || 0) : 0;
    if (sheetH > 0 && h > sheetH - 4) return y;
    for (const b of bands) {
      const bTop = parseFloat(b.style.top) || 0;
      const bBot = bTop + (parseFloat(b.style.height) || 22);
      if (y < bBot && y + h > bTop) {
        return (y + h / 2) < (bTop + bBot) / 2 ? bTop - h : bBot;
      }
    }
    return y;
  }

  function stopImgAutoScroll() {
    if (imgScrollRaf) { cancelAnimationFrame(imgScrollRaf); imgScrollRaf = 0; }
  }

  function applyImgDragPosition(d, clientX, clientY, altKey) {
    const snap = window.dwbSnap;
    if (!snap) return;
    const sec = snap.sectionAt(clientY, d.curSection, docCanvasEl) || d.curSection;
    if (sec !== d.anchorEl.parentElement) {
      if (getComputedStyle(sec).position === "static") sec.style.position = "relative";
      sec.appendChild(d.anchorEl);
      d.curSection = sec;
      d.targets = null;
      d.lock = {};
    }
    const s = snap.scaleOf(sec);
    const sr = sec.getBoundingClientRect();
    const rawX = (clientX - sr.left) / s - d.grabX;
    const rawY = (clientY - sr.top) / s - d.grabY;
    const curSheetTop = snap.sheetAt(sec, rawY)?.top ?? null;
    if (!d.targets || (d.targets.sheet?.top ?? null) !== curSheetTop) {
      d.targets = snap.collectTargets(sec, d.anchorEl, { includeText: false, includeBases: false, yHint: rawY });
    }
    const { m } = d.targets;
    const tol = (d.touch ? 12 : 6) / s;
    const res = snap.snapMove(
      { x: rawX, y: rawY, w: d.w0, h: d.h0 },
      d.targets,
      { tol, near: m.W / 3, lock: d.lock, altKey },
    );
    d.lock = res.lock;
    d.x = Math.max(-d.w0 + 8, Math.min(m.W - 8, res.x));
    const clampedY = Math.max(-d.h0 + 8, Math.min(m.H - 8, res.y));
    d.y = altKey ? clampedY : avoidPageGaps(sec, clampedY, d.h0);
    d.anchorEl.style.left = `${Math.round((d.x - d.offX) * 100) / 100}px`;
    d.anchorEl.style.top = `${Math.round((d.y - d.offY) * 100) / 100}px`;
    imgGuideLayer?.show(sec, { ...res, y: d.y, sheet: d.targets.sheet }, m);
  }

  function stepImgAutoScroll() {
    imgScrollRaf = 0;
    const d = imgDrag;
    if (!d || d.inline || !d.moved || !docViewportEl) return;
    const vr = docViewportEl.getBoundingClientRect();
    const edge = 64;
    let delta = 0;
    if (d.lastY < vr.top + edge) delta = -Math.max(2, Math.round((vr.top + edge - d.lastY) / edge * 14));
    else if (d.lastY > vr.bottom - edge) delta = Math.max(2, Math.round((d.lastY - (vr.bottom - edge)) / edge * 14));
    if (!delta) return;
    const prev = docViewportEl.scrollTop;
    docViewportEl.scrollTop += delta;
    if (docViewportEl.scrollTop !== prev) {
      applyImgDragPosition(d, d.lastX, d.lastY, d.lastAlt);
      imgScrollRaf = requestAnimationFrame(stepImgAutoScroll);
    }
  }

  function commitImageMove(img, anchorEl, sec, x, y, tg, origIndex) {
    const snap = window.dwbSnap;
    if (!snap || !sec) return Promise.resolve(0);
    const sheet = snap.sheetAt(sec, y);
    const anchorP = anchorParaOf(img);
    const anchorSec = anchorP?.closest?.("section.docx") || null;
    let sameSheet = false;
    if (anchorSec === sec && anchorP) {
      const s = snap.scaleOf(sec);
      const anchorY = (anchorP.getBoundingClientRect().top - sec.getBoundingClientRect().top) / s;
      const anchorSheet = snap.sheetAt(sec, anchorY);
      sameSheet = (anchorSheet?.top ?? 0) === (sheet?.top ?? 0);
    }
    let toIndex = origIndex;
    const mode = wrapModeOf(img);
    const wrapsText = mode === "square" || mode === "topBottom";
    if (!sameSheet || wrapsText) {
      const targetP = snap.anchorParagraphIn(sec, y);
      const ti = targetP ? resolveParaIndex(targetP) : -1;
      if (ti >= 0) toIndex = ti;
    }
    const yOnSheet = y - (sheet?.top || 0);
    const xPt = Math.round(x * 0.75 * 100) / 100;
    const yPt = Math.round(yOnSheet * 0.75 * 100) / 100;
    const which = tg && tg.paraIndex === origIndex ? { nth: tg.nth, count: tg.count } : {};
    const quiet = sameSheet && toIndex === origIndex && anchorEl.classList.contains("dwb-page-anchor");
    const _quietMeta = quiet
      ? () => {
        let oldD = {};
        try { if (anchorEl.dataset.dwbAnchor) oldD = JSON.parse(anchorEl.dataset.dwbAnchor); } catch (_) { oldD = {}; }
        anchorEl.dataset.dwbAnchor = JSON.stringify({ ...oldD, hr: "page", ha: null, ho: `${xPt}pt`, vr: "page", va: null, vo: `${yPt}pt` });
        anchorEl.__dwbBaseTop = yOnSheet;
        anchorEl.__dwbPageY = yOnSheet;
      }
      : null;
    return imageEdit(origIndex, { action: "move", xPt, yPt, toIndex, quiet, _quietMeta, ...which }, true, img);
  }

  function flushImageNudge() {
    if (!imgNudge) return null;
    const n = imgNudge;
    imgNudge = null;
    clearTimeout(n.timer);
    if (!n.img?.isConnected || !n.sec?.isConnected) return null;
    return commitImageMove(n.img, n.anchorEl, n.sec, n.x, n.y, n.tg, n.index);
  }

  function nudgeSelectedImage(key, shift) {
    if (!imgCard || !isMovableImage(imgCard.img) || typeof window.dwbSnap === "undefined") return;
    const snap = window.dwbSnap;
    const img = imgCard.img;
    const anchorEl = img.closest(".dwb-page-anchor, .dwb-anchor-abs, [data-dwb-anchor]");
    const sec = anchorEl?.closest("section.docx");
    if (!anchorEl || !sec) return;
    if (!imgNudge || imgNudge.img !== img) {
      if (imgNudge) flushImageNudge();
      const s = snap.scaleOf(sec);
      const sr = sec.getBoundingClientRect();
      const ir = img.getBoundingClientRect();
      const ar = anchorEl.getBoundingClientRect();
      const p = anchorEl.offsetParent || anchorEl.parentElement;
      const pr = p && p !== sec ? p.getBoundingClientRect() : sr;
      const pcs = p && p !== sec ? getComputedStyle(p) : null;
      const bL = pcs ? parseFloat(pcs.borderLeftWidth) || 0 : 0;
      const bT = pcs ? parseFloat(pcs.borderTopWidth) || 0 : 0;
      imgNudge = {
        img, anchorEl, sec, index: imgCard.index, tg: imageTarget(img),
        x: (ir.left - sr.left) / s, y: (ir.top - sr.top) / s,
        w: ir.width / s, h: ir.height / s,
        offX: (ir.left - ar.left) / s, offY: (ir.top - ar.top) / s,
        pLeft: (pr.left - sr.left) / s + bL, pTop: (pr.top - sr.top) / s + bT,
        m: snap.sectionMetrics(sec), timer: 0,
      };
    }
    const step = (shift ? 10 : 1) / 0.75; // 1 pt / 10 pt
    const dx = key === "ArrowLeft" ? -step : key === "ArrowRight" ? step : 0;
    const dy = key === "ArrowUp" ? -step : key === "ArrowDown" ? step : 0;
    imgNudge.x = Math.max(-imgNudge.w + 8, Math.min(imgNudge.m.W - 8, imgNudge.x + dx));
    imgNudge.y = Math.max(-imgNudge.h + 8, Math.min(imgNudge.m.H - 8, imgNudge.y + dy));
    const relX = anchorEl.parentElement === sec ? imgNudge.x : imgNudge.x - imgNudge.pLeft;
    const relY = anchorEl.parentElement === sec ? imgNudge.y : imgNudge.y - imgNudge.pTop;
    anchorEl.style.left = `${Math.round((relX - imgNudge.offX) * 100) / 100}px`;
    anchorEl.style.top = `${Math.round((relY - imgNudge.offY) * 100) / 100}px`;
    const nudgeMode = wrapModeOf(img);
    if ((nudgeMode === "square" || nudgeMode === "topBottom") && typeof layoutSectionWraps === "function" && !docCanvasEl?.classList.contains("doc-reflow-mode")) {
      layoutSectionWraps(sec, { live: true, preserveSelection: false });
    }
    placeImageCard();
    clearTimeout(imgNudge.timer);
    imgNudge.timer = setTimeout(flushImageNudge, 350);
  }

  function onImgPointerDown(e) {
    swallowImgClick = false;
    clearTimeout(swallowImgClickTimer);
    if (e.button !== 0 || readOnlyMode || !imgCard || imgCard.busy) return;
    if (e.target.closest?.(".img-h, .image-card, .compose-pop")) return;
    const img = e.target.closest?.(".docx-preview-host img");
    if (!img || img !== imgCard.img) return;
    if (docCanvasEl?.classList.contains("doc-reflow-mode")) return;
    const p = anchorParaOf(img);
    if (!p || p.closest?.("td, th, header, footer") || img.closest?.("td, th, header, footer")) return;
    const touch = e.pointerType === "touch";
    if (wrapModeOf(img) === "inline") {
      imgDrag = { inline: true, img, index: imgCard.index, pointerId: e.pointerId, sx: e.clientX, sy: e.clientY, hinted: false };
      return;
    }
    if (!isMovableImage(img) || typeof window.dwbSnap === "undefined") return;
    const anchorEl = img.closest(".dwb-page-anchor, .dwb-anchor-abs, [data-dwb-anchor]");
    const sec = anchorEl?.closest("section.docx");
    if (!anchorEl || !sec) return;
    if (imgNudge) flushImageNudge();
    const snap = window.dwbSnap;
    const s = snap.scaleOf(sec);
    const sr = sec.getBoundingClientRect();
    const ir = img.getBoundingClientRect();
    const ar = anchorEl.getBoundingClientRect();
    imgDrag = {
      inline: false, img, anchorEl, index: imgCard.index, tg: imageTarget(img),
      pointerId: e.pointerId, sx: e.clientX, sy: e.clientY, moved: false, touch,
      threshold: touch ? 6 : 4,
      section: sec, curSection: sec,
      origParent: anchorEl.parentElement, origNext: anchorEl.nextSibling,
      origLeft: anchorEl.style.left, origTop: anchorEl.style.top, origZ: anchorEl.style.zIndex,
      x: (ir.left - sr.left) / s, y: (ir.top - sr.top) / s,
      w0: ir.width / s, h0: ir.height / s,
      offX: (ir.left - ar.left) / s, offY: (ir.top - ar.top) / s,
      grabX: (e.clientX - ir.left) / s, grabY: (e.clientY - ir.top) / s,
      targets: null, lock: {},
    };
  }

  function onImgPointerMove(e) {
    if (!imgDrag || e.pointerId !== imgDrag.pointerId) return;
    const d = imgDrag;
    const dist = Math.hypot(e.clientX - d.sx, e.clientY - d.sy);
    if (d.inline) {
      if (!d.hinted && dist > 12) {
        d.hinted = true;
        if (performance.now() - lastInlineHintAt > 4000) {
          lastInlineHintAt = performance.now();
          const capIndex = d.index;
          const capImg = d.img;
          toast(t("imageInlineMoveHint"), "info", {
            action: t("imageUnlockMove"),
            onAction: () => { if (capImg?.isConnected) imageEdit(capIndex, { action: "wrap", wrap: "square" }, true, capImg); },
          });
        }
      }
      return;
    }
    if (!d.moved) {
      if (dist < d.threshold) return;
      d.moved = true;
      try { docCanvasEl?.setPointerCapture?.(e.pointerId); } catch (_) { /* już puszczony */ }
      d.img.classList.add("img-dragging");
      d.anchorEl.classList.add("is-dragging");
      d.origClip = d.anchorEl.style.clipPath;
      d.origImgClip = d.img.style.clipPath;
      d.anchorEl.style.clipPath = "";
      d.img.style.clipPath = "";
      if (imgCard?.el) imgCard.el.style.visibility = "hidden";
      if (imgCard?.handles) imgCard.handles.style.visibility = "hidden";
      // Przenosimy tymczasowo kotwicę na section.docx, żeby współrzędne były zawsze względem strony
      if (d.anchorEl.parentElement !== d.section) {
        if (getComputedStyle(d.section).position === "static") d.section.style.position = "relative";
        d.section.appendChild(d.anchorEl);
      }
      d.anchorEl.style.zIndex = "6";
    }
    e.preventDefault();
    d.lastX = e.clientX;
    d.lastY = e.clientY;
    d.lastAlt = e.altKey;
    applyImgDragPosition(d, e.clientX, e.clientY, e.altKey);
    if (!imgScrollRaf && docViewportEl) {
      const vr = docViewportEl.getBoundingClientRect();
      if (e.clientY < vr.top + 64 || e.clientY > vr.bottom - 64) imgScrollRaf = requestAnimationFrame(stepImgAutoScroll);
    }
  }

  function onImgPointerUp(e) {
    if (!imgDrag || e.pointerId !== imgDrag.pointerId) return;
    const d = imgDrag;
    imgDrag = null;
    stopImgAutoScroll();
    try { docCanvasEl?.releasePointerCapture?.(e.pointerId); } catch (_) { /* już zwolniony */ }
    imgGuideLayer?.clear();
    if (d.inline) return;
    d.img.classList.remove("img-dragging");
    d.anchorEl.classList.remove("is-dragging");
    d.anchorEl.style.zIndex = d.origZ;
    const cancelled = e.type === "pointercancel";
    if (!d.moved || cancelled) {
      if (d.moved && cancelled) {
        if (d.origParent?.isConnected && d.anchorEl.parentElement !== d.origParent) {
          d.origParent.insertBefore(d.anchorEl, d.origNext?.isConnected ? d.origNext : null);
        }
        d.anchorEl.style.left = d.origLeft;
        d.anchorEl.style.top = d.origTop;
        d.anchorEl.style.clipPath = d.origClip || "";
        d.img.style.clipPath = d.origImgClip || "";
      }
      placeImageCard();
      return;
    }
    swallowImgClick = true;
    clearTimeout(swallowImgClickTimer);
    swallowImgClickTimer = setTimeout(() => { swallowImgClick = false; }, 120);
    // Przy kotwicy w akapicie (.dwb-anchor-abs) oddajemy element z powrotem do akapitu z nową
    // pozycją na czas krótkiego przerysowania, żeby docImageTargets zawsze widziało obraz na miejscu.
    if (d.origParent?.isConnected && d.origParent !== d.section && d.curSection === d.section) {
      const s = window.dwbSnap.scaleOf(d.section);
      const sr = d.section.getBoundingClientRect();
      d.origParent.insertBefore(d.anchorEl, d.origNext?.isConnected ? d.origNext : null);
      const cb = d.anchorEl.offsetParent || d.origParent;
      const pr = cb && cb !== d.section ? cb.getBoundingClientRect() : sr;
      const pcs = cb && cb !== d.section ? getComputedStyle(cb) : null;
      const bL = pcs ? parseFloat(pcs.borderLeftWidth) || 0 : 0;
      const bT = pcs ? parseFloat(pcs.borderTopWidth) || 0 : 0;
      d.anchorEl.style.left = `${Math.round((d.x - ((pr.left - sr.left) / s + bL) - d.offX) * 100) / 100}px`;
      d.anchorEl.style.top = `${Math.round((d.y - ((pr.top - sr.top) / s + bT) - d.offY) * 100) / 100}px`;
    }
    commitImageMove(d.img, d.anchorEl, d.curSection, d.x, d.y, d.tg, d.index);
  }

  window.addEventListener("pointerdown", onImgPointerDown, true);
  window.addEventListener("pointermove", onImgPointerMove, true);
  window.addEventListener("pointerup", onImgPointerUp, true);
  window.addEventListener("pointercancel", onImgPointerUp, true);

  // „Dodaj opis” z sprawdzania ułatwień dostępu: n-ty obraz dokumentu → karta obrazu + okienko opisu
  async function openImageAlt(nth) {
    const serial = dwbDocSerial;
    if (readOnlyMode && typeof appFrame !== "undefined") appFrame.setReadOnly(false);
    await whenEditable();
    if (docMoved(serial)) return false;
    const img = host()?.querySelectorAll("img")[nth];
    const p = anchorParaOf(img);
    const index = p ? resolveParaIndex(p) : -1;
    if (!img || index < 0) return false;
    // najpierw przewinięcie — zdarzenie scroll przychodzi z opóźnieniem i zamyka okienka
    const vp = docViewportEl;
    const top0 = vp?.scrollTop;
    if (vp) {
      const r0 = img.getBoundingClientRect();
      const vr = vp.getBoundingClientRect();
      if (r0.top < vr.top + 40 || r0.bottom > vr.bottom - 40) vp.scrollTop += r0.top - vr.top - (vr.height - r0.height) / 2;
    } else img.scrollIntoView({ block: "center" });
    if (vp && vp.scrollTop !== top0) await /** @type {Promise<void>} */ (new Promise((r) => { let t; const done = () => { clearTimeout(t); t = setTimeout(() => { vp.removeEventListener("scroll", done); r(); }, 120); }; vp.addEventListener("scroll", done, { passive: true }); done(); }));
    if (docMoved(serial)) return false;
    showImageCard(img);
    openAltForm(index, img);
    return true;
  }
  // ── numeracja przypisów dolnych i końcowych (w:footnotePr / w:endnotePr) ──
  async function openNotesNumberingForm(anchor) {
    if (!originalFileBytes) return;
    const serial = dwbDocSerial;
    await mergeInlineEditsIntoBytes().catch(() => {});
    const p = activeParagraph() || lastP;
    const index = p ? resolveParaIndex(p) : 0;
    const doc = await getDocumentXmlDom(originalFileBytes).catch(() => null);
    if (docMoved(serial)) return;
    const cur = doc ? composeNotesNumbering(doc, index) : { section: 0, sections: 1, footnote: { fmt: "decimal", start: 1, restart: "continuous" }, endnote: { fmt: "lowerRoman", start: 1, restart: "continuous" } };
    openPop(anchor || insertBtn, (el) => {
      el.classList.add("compose-pop-form", "compose-pop-notesnum");
      el.setAttribute("role", "dialog");
      el.setAttribute("aria-label", t("notesNumTitle"));
      el.innerHTML = `<div class="compose-cap"></div>
        <div class="compose-subcap" data-k="notesNumFootnote"></div>
        <div class="mf-grid">
          <label class="compose-field"><span data-k="notesNumFmt"></span><select class="nn-f-fmt"></select></label>
          <label class="compose-field"><span data-k="notesNumStart"></span><input type="number" class="nn-f-start" min="1" max="9999" inputmode="numeric"></label>
          <label class="compose-field"><span data-k="notesNumRestart"></span><select class="nn-f-rest"></select></label>
        </div>
        <div class="compose-subcap" data-k="notesNumEndnote"></div>
        <div class="mf-grid">
          <label class="compose-field"><span data-k="notesNumFmt"></span><select class="nn-e-fmt"></select></label>
          <label class="compose-field"><span data-k="notesNumStart"></span><input type="number" class="nn-e-start" min="1" max="9999" inputmode="numeric"></label>
          <label class="compose-field"><span data-k="notesNumRestart"></span><select class="nn-e-rest"></select></label>
        </div>
        <label class="compose-field nn-scope-wrap" hidden><span data-k="pageScopeLabel"></span><select class="nn-scope"></select></label>
        <div class="compose-actions"><span class="compose-actions-gap"></span><button type="button" class="btn nn-cancel"></button><button type="button" class="btn primary nn-ok"></button></div>`;
      el.querySelector(".compose-cap").textContent = t("notesNumTitle");
      el.querySelectorAll("[data-k]").forEach((s) => { s.textContent = t(s.dataset.k); });
      const $ = (c) => el.querySelector(c);
      const fmts = [["decimal", "1, 2, 3…"], ["lowerRoman", "i, ii, iii…"], ["upperRoman", "I, II, III…"], ["lowerLetter", "a, b, c…"], ["upperLetter", "A, B, C…"], ["chicago", "*, †, ‡, §…"]];
      [".nn-f-fmt", ".nn-e-fmt"].forEach((s) => fmts.forEach(([v, l]) => $(s).appendChild(new Option(l, v))));
      $(".nn-f-fmt").value = cur.footnote.fmt;
      $(".nn-e-fmt").value = cur.endnote.fmt;
      $(".nn-f-start").value = String(cur.footnote.start);
      $(".nn-e-start").value = String(cur.endnote.start);
      [["continuous", "notesRestartCont"], ["eachSect", "notesRestartSect"], ["eachPage", "notesRestartPage"]].forEach(([v, k]) => $(".nn-f-rest").appendChild(new Option(t(k), v)));
      [["continuous", "notesRestartCont"], ["eachSect", "notesRestartSect"]].forEach(([v, k]) => $(".nn-e-rest").appendChild(new Option(t(k), v)));
      $(".nn-f-rest").value = cur.footnote.restart;
      $(".nn-e-rest").value = cur.endnote.restart;
      if (cur.sections > 1) {
        $(".nn-scope-wrap").hidden = false;
        $(".nn-scope").appendChild(new Option(t("pageScopeAll"), "all"));
        $(".nn-scope").appendChild(new Option(t("pageScopeSection"), "section"));
        $(".nn-scope").value = "section";
      }
      $(".nn-cancel").textContent = t("linkCancel");
      $(".nn-cancel").addEventListener("click", () => closePop());
      const ok = $(".nn-ok");
      ok.textContent = t("layoutApply");
      ok.dataset.autofocus = "1";
      ok.addEventListener("click", () => {
        closePop();
        runFileEdit({
          op: "notesNumbering",
          index: Math.max(0, index),
          scope: cur.sections > 1 ? $(".nn-scope").value : "all",
          footnote: { fmt: $(".nn-f-fmt").value, start: parseInt($(".nn-f-start").value, 10) || 1, restart: $(".nn-f-rest").value },
          endnote: { fmt: $(".nn-e-fmt").value, start: parseInt($(".nn-e-start").value, 10) || 1, restart: $(".nn-e-rest").value },
        }, p ? caretState(p) : null);
      });
    });
  }

  function openAltForm(index, img) {
    openPop(imgCard?.el.querySelector(".ic-alt") || insertBtn, (el) => {
      el.classList.add("compose-pop-form");
      el.setAttribute("role", "dialog");
      el.setAttribute("aria-label", t("imageAlt"));
      el.innerHTML = `<div class="compose-cap"></div>
        <label class="compose-field"><span></span><textarea rows="3" data-autofocus="1"></textarea></label>
        <label class="compose-check"><input type="checkbox" class="alt-deco"><span data-k="imageDecorative"></span></label>
        <div class="compose-actions"><span class="compose-actions-gap"></span><button type="button" class="btn lf-cancel"></button><button type="button" class="btn primary lf-ok"></button></div>`;
      el.querySelector(".compose-cap").textContent = t("imageAlt");
      el.querySelector(".compose-field span").textContent = t("imageAltHelp");
      el.querySelector('[data-k="imageDecorative"]').textContent = t("imageDecorative");
      const ta = el.querySelector("textarea");
      const deco = el.querySelector(".alt-deco");
      ta.value = img.getAttribute("alt") || "";
      deco.checked = img.dataset.dwbDecorative === "1";
      const syncDeco = () => { ta.disabled = deco.checked; };
      deco.addEventListener("change", syncDeco);
      syncDeco();
      el.querySelector(".lf-cancel").textContent = t("linkCancel");
      el.querySelector(".lf-cancel").addEventListener("click", () => closePop());
      el.querySelector(".lf-ok").textContent = t("linkSave");
      el.querySelector(".lf-ok").addEventListener("click", () => {
        closePop();
        imageEdit(index, { action: "alt", descr: deco.checked ? "" : ta.value.trim(), decorative: deco.checked }, true, img);
      });
    });
  }

  // ── kolor czcionki i wyróżnienie (jak w Wordzie) ───────────────────────────
  const COLOR_KEY = "dwb.lastFontColor";
  const THEME_BASE = [
    ["FFFFFF", "colWhite"], ["000000", "colBlack"], ["E7E6E6", "colLightGray"], ["44546A", "colBlueGray"], ["4472C4", "colBlue"],
    ["ED7D31", "colOrange"], ["A5A5A5", "colGray"], ["FFC000", "colGold"], ["5B9BD5", "colLightBlue"], ["70AD47", "colGreen"],
  ];
  const STANDARD = [
    ["C00000", "colDarkRed"], ["FF0000", "colRed"], ["FFC000", "colOrange"], ["FFFF00", "colYellow"], ["92D050", "colLightGreen"],
    ["00B050", "colGreen"], ["00B0F0", "colLightBlue"], ["0070C0", "colBlue"], ["002060", "colDarkBlue"], ["7030A0", "colPurple"],
  ];
  // nazwa wyróżnienia Worda → kolor, jaki pokazuje Word (nazwy CSS bywają inne: „green” Worda to jasna zieleń)
  const HIGHLIGHTS = [
    ["yellow", "FFFF00", "colYellow"], ["green", "00FF00", "colBrightGreen"], ["cyan", "00FFFF", "colTurquoise"], ["magenta", "FF00FF", "colPink"],
    ["blue", "0000FF", "colBlue"], ["red", "FF0000", "colRed"], ["darkBlue", "000080", "colDarkBlue"], ["darkCyan", "008080", "colTeal"],
    ["darkGreen", "008000", "colDarkGreen"], ["darkMagenta", "800080", "colViolet"], ["darkRed", "800000", "colDarkRed"],
    ["darkGray", "808080", "colGray"], ["lightGray", "C0C0C0", "colLightGray"], ["black", "000000", "colBlack"],
  ];
  const mix = (hex, k, toWhite) => hex.match(/../g).map((h) => {
    const c = parseInt(h, 16);
    return Math.round(toWhite ? c + (255 - c) * k : c * (1 - k)).toString(16).padStart(2, "0");
  }).join("").toUpperCase();
  // kolumna motywu: kolor + 5 odcieni (jak paleta Worda)
  function themeColumn([hex, key]) {
    const variants = hex === "FFFFFF" ? [[0.05, 0], [0.15, 0], [0.25, 0], [0.35, 0], [0.5, 0]].map(([k]) => [mix(hex, k, false), `-${k * 100}`])
      : hex === "000000" ? [0.5, 0.35, 0.25, 0.15, 0.05].map((k) => [mix(hex, k, true), `+${k * 100}`])
      : /** @type {[number, boolean][]} */ ([[0.8, true], [0.6, true], [0.4, true], [0.25, false], [0.5, false]]).map(([k, w]) => [mix(hex, k, w), `${w ? "+" : "-"}${k * 100}`]);
    return [[hex, key, ""], ...variants.map(([h, d]) => [h, key, d])];
  }

  const HIGHLIGHT_KEY = "dwb.lastHighlight";
  const HIGHLIGHT_HEX = Object.fromEntries(HIGHLIGHTS.map(([name, hex]) => [name, `#${hex}`]));
  function lastColor() {
    try { return localStorage.getItem(COLOR_KEY) || "C00000"; } catch (_) { return "C00000"; }
  }
  function lastHighlight() {
    try {
      const v = localStorage.getItem(HIGHLIGHT_KEY) || "yellow";
      return HIGHLIGHT_HEX[v] ? v : "yellow";
    } catch (_) { return "yellow"; }
  }
  function syncColorBar() {
    const col = `#${lastColor()}`;
    if (colorBar) colorBar.style.background = col;
    /** @type {NodeListOf<HTMLElement>} */ (document.querySelectorAll(".color-btn-bar")).forEach((el) => { el.style.background = col; });
  }
  function syncHighlightBar() {
    const col = HIGHLIGHT_HEX[lastHighlight()] || "#FFFF00";
    /** @type {NodeListOf<HTMLElement>} */ (document.querySelectorAll(".rb-hl-bar")).forEach((el) => { el.style.background = col; });
  }
  // Zaznaczenie w akapicie z kursorem (przycięte do akapitu) jako przesunięcia w jego tekście.
  // Zaznaczenie niezależnie od kierunku (zgłoszenie 2026-10-13: kolor działał przy zaznaczaniu od
  // prawej do lewej, od lewej do prawej zwykle nie). Dawniej akapit brany był z KOŃCA zaznaczenia
  // (focus) — przeciągnięcie do końca wiersza kończy się na początku NASTĘPNEGO akapitu, a zakres
  // liczony w nim wychodził pusty. Teraz: początek i koniec z zakresu (zawsze w kolejności),
  // koniec na samym początku następnego akapitu = do końca poprzedniego (jak w Wordzie), a dla
  // kilku akapitów — fragment w każdym (ranges) oraz puste akapity/komórki (emptyIndices).
  const plainLen = (p) => previewRunsToPlainText(extractRunsFromPreviewParagraph(p)).length;
  function selectionInParagraph() {
    if (!caretParagraph()) return null;
    const sel = window.getSelection();
    if (!sel?.rangeCount) return null;
    const range = sel.getRangeAt(0);
    const list = collectPreviewParagraphElements(host());
    const own = (node) => {
      const el = node?.nodeType === 1 ? node : node?.parentElement;
      return el?.closest?.(".docx-editable-p") || null;
    };
    const hit = list.filter((p) => range.intersectsNode(p) && p.classList.contains("docx-editable-p"));
    let a = own(range.startContainer) || hit[0];
    let b = own(range.endContainer) || hit[hit.length - 1];
    if (!a || !b) return null;
    let ia = list.indexOf(a);
    let ib = list.indexOf(b);
    if (ia < 0 || ib < 0) {
      // przypis dolny/końcowy ma własne pole (.docx-editable-p), ale leży poza listą akapitów treści
      if (a.dataset.noteKey || b.dataset.noteKey) toast(t("bodyOnlyAction"), "info");
      return null;
    }
    const start = a.contains(range.startContainer) ? textOffset(a, range.startContainer, range.startOffset) : 0;
    let end = b.contains(range.endContainer) ? textOffset(b, range.endContainer, range.endOffset) : plainLen(b);
    const endAtParaStart = (el) => el.contains(range.endContainer) && textOffset(el, range.endContainer, range.endOffset) === 0;
    while (ib > ia && end === 0 && endAtParaStart(b) && (plainLen(b) > 0 || (plainLen(list[ib - 1]) > 0 && b.closest("td, th") === list[ib - 1]?.closest("td, th")))) {
      ib -= 1; b = list[ib]; end = plainLen(b);
    }
    const ranges = [];
    const emptyIndices = [];
    for (let i = ia; i <= ib; i++) {
      const p = list[i];
      if (!p.classList.contains("docx-editable-p") || p.dataset.lock) continue;
      const len = plainLen(p);
      if (!len) {
        emptyIndices.push(resolveParaIndex(p));
        continue;
      }
      const from = i === ia ? start : 0;
      const to = i === ib ? end : len;
      if (to > from) ranges.push({ index: resolveParaIndex(p), start: from, end: to });
    }
    const index = resolveParaIndex(a);
    const firstEnd = ia === ib ? end : plainLen(a);
    return { p: a, index, start, end: firstEnd, collapsed: range.collapsed || !ranges.length, rangeCollapsed: range.collapsed, ranges, emptyIndices, last: { index: resolveParaIndex(b), end } };
  }

  // Zaznaczenie z powrotem po przerysowaniu (od początku w pierwszym akapicie do końca w ostatnim).
  function reselect(index, start, end, last = null) {
    const list = collectPreviewParagraphElements(host());
    const el = list[index];
    const r = el && formDomRange(el, start, last ? start : end);
    if (!r) return;
    if (last) {
      const e = formDomRange(list[last.index], last.end, last.end);
      if (e) r.setEnd(e.startContainer, e.startOffset);
    }
    focusDocParagraph(el);
    const sel = window.getSelection();
    sel.removeAllRanges();
    sel.addRange(r);
  }

  // kind: "color" | "highlight"; value: "RRGGBB" / nazwa wyróżnienia / "" (= automatyczny / brak)
  async function applyColor(kind, value) {
    const ctx = selectionInParagraph();
    if (!ctx) return;
    if (kind === "color" && value) { try { localStorage.setItem(COLOR_KEY, value); } catch (_) { /* prywatne */ } syncColorBar(); }
    if (kind === "highlight" && value && HIGHLIGHT_HEX[value]) { try { localStorage.setItem(HIGHLIGHT_KEY, value); } catch (_) { /* prywatne */ } syncHighlightBar(); }
    const css = kind === "color" ? (value ? `#${value}` : "auto") : (value ? (value.length === 6 && /^[0-9A-F]+$/i.test(value) ? `#${value}` : value.toLowerCase()) : "");
    const typingVal = kind === "color" ? css : (css || "none");
    if (ctx.rangeCollapsed) {
      // bez zaznaczenia — kolor/wyróżnienie dla dalszego pisania (jak w Wordzie)
      restoreDocCaret();
      setTypingFormat({ [kind]: typingVal });
      if (typeof syncBiuButtons === "function") syncBiuButtons();
      return;
    }
    if (!ctx.ranges.length && !ctx.emptyIndices.length) return;
    const edit = { op: "runStyle", ranges: ctx.ranges, emptyIndices: ctx.emptyIndices };
    edit[kind] = css;
    const serial = dwbDocSerial;
    await applyDocumentEdit(edit).catch((err) => log(`Kolor: ${err.message || err}`, "error"));
    await whenEditable();
    if (!readOnlyMode && !docMoved(serial, false)) {
      if (ctx.ranges.length) reselect(ctx.index, ctx.start, ctx.end, ctx.ranges.length > 1 ? ctx.last : null); // zaznaczenie zostaje — można dodać wyróżnienie
      else focusParagraphAtOffset(ctx.index, 0);
    }
    if (typeof syncBiuButtons === "function") syncBiuButtons();
  }
  function applyLastColor() {
    return applyColor("color", lastColor());
  }
  function toggleHighlight() {
    const r = typeof docSelectionRange === "function" ? docSelectionRange() : null;
    const on = !!(r && typeof highlightAt === "function" && highlightAt(r));
    return applyColor("highlight", on ? "" : lastHighlight());
  }

  // ── okno „Czcionka…” (Ctrl/⌘+D, jak w Wordzie): krój, rozmiar, styl, podkreślenie, efekty,
  // odstęp znaków, położenie; podgląd próbki. Zmienia tylko to, co w oknie zmieniono (op „runStyle”
  // z font: …; jeden krok Cofnij). Bez zaznaczenia — format dalszego pisania (jak kolor).
  const FONT_U = [["", "fontUNone"], ["single", "fontUSingle"], ["double", "fontUDouble"], ["dotted", "fontUDotted"], ["dash", "fontUDash"], ["wave", "fontUWave"]];
  function fontStateAt(range) {
    // pierwszy ZNAK zaznaczenia (początek bywa na końcu poprzedniego fragmentu — cechy sąsiada)
    let node = range?.startContainer;
    if (range && !range.collapsed) {
      const root = range.commonAncestorContainer.nodeType === 1 ? range.commonAncestorContainer : range.commonAncestorContainer.parentElement;
      const tw = document.createTreeWalker(root, NodeFilter.SHOW_TEXT);
      for (let t = tw.nextNode(); t; t = tw.nextNode()) {
        if (!range.intersectsNode(t)) continue;
        const from = t === range.startContainer ? range.startOffset : 0;
        const to = t === range.endContainer ? range.endOffset : t.data.length;
        if (to > from) { node = t; break; }
      }
    }
    const p = (node?.nodeType === 1 ? node : node?.parentElement)?.closest?.("p");
    const st = {};
    if (!p) return st;
    if (p.dataset?.dwbParaRpr && !(p.textContent || "").replace(/\uFEFF/g, "")) {
      try { Object.assign(st, JSON.parse(p.dataset.dwbParaRpr)); } catch (_) {}
    }
    const chain = [];
    for (let el = node.nodeType === 1 ? node : node.parentElement; el && el !== p; el = el.parentElement) chain.unshift(el);
    chain.forEach((el) => accumulateElementStyle(el, st));
    const el = (node.nodeType === 1 ? node : node.parentElement) || p;
    const cs = getComputedStyle(el);
    st.shownFamily = st.fontFamily || cs.fontFamily.split(",")[0].replace(/["']/g, "").trim();
    st.shownSize = st.fontSize ? parseFloat(st.fontSize) : Math.round(parseFloat(cs.fontSize) * 0.75 * 2) / 2;
    st.shownBold = st.bold ?? parseInt(cs.fontWeight, 10) >= 600;
    st.shownItalic = st.italic ?? cs.fontStyle === "italic";
    return st;
  }
  function openFontForm(anchorArg) {
    const p = caretParagraph();
    if (!p || readOnlyMode) return;
    const sel = window.getSelection();
    const range = sel?.rangeCount ? sel.getRangeAt(0).cloneRange() : null;
    const okRect = (el) => !!el && el.getBoundingClientRect().width > 0 && el.getBoundingClientRect().right <= innerWidth;
    const fam = document.getElementById("fmtFontFamily");
    const st = document.getElementById("fmtParaStyle");
    const anchor = okRect(anchorArg) ? anchorArg : okRect(fam) ? fam : okRect(st) ? st : p;
    openPop(anchor, (el) => buildFontForm(el, range));
  }
  function buildFontForm(el, range) {
    const cur = fontStateAt(range);
    const sample = (range && !range.collapsed ? range.toString() : "").replace(/\s+/g, " ").trim().slice(0, 40) || t("fontSample");
    el.classList.add("compose-pop-form", "compose-pop-font");
    el.innerHTML = `<div class="compose-cap"></div>
      <div class="mf-grid">
        <label class="compose-field"><span data-k="fontFamilyLabel"></span><input type="text" class="ff-family" list="ffFamilies" autocomplete="off" enterkeyhint="done"><datalist id="ffFamilies"></datalist></label>
        <label class="compose-field"><span data-k="fontSizeLabel"></span><input type="text" class="ff-size" inputmode="decimal" autocomplete="off" enterkeyhint="done"></label>
        <label class="compose-field"><span data-k="fontUnderline"></span><select class="ff-underline"></select></label>
        <div class="compose-field ff-checks"><label class="compose-check"><input type="checkbox" class="ff-bold"><span data-k="fontBold"></span></label><label class="compose-check"><input type="checkbox" class="ff-italic"><span data-k="fontItalic"></span></label></div>
      </div>
      <div class="compose-cap ff-cap2" data-k="fontEffects"></div>
      <div class="ff-effects">
        <label class="compose-check"><input type="checkbox" class="ff-super"><span data-k="fontSuper"></span></label>
        <label class="compose-check"><input type="checkbox" class="ff-smallcaps"><span data-k="fontSmallCaps"></span></label>
        <label class="compose-check"><input type="checkbox" class="ff-sub"><span data-k="fontSub"></span></label>
        <label class="compose-check"><input type="checkbox" class="ff-caps"><span data-k="fontCaps"></span></label>
        <label class="compose-check"><input type="checkbox" class="ff-strike"><span data-k="fontStrike"></span></label>
      </div>
      <div class="compose-cap ff-cap2" data-k="fontAdvanced"></div>
      <div class="mf-grid">
        <label class="compose-field"><span data-k="fontSpacing"></span><select class="ff-spacing"></select></label>
        <label class="compose-field"><span data-k="fontBy"></span><input type="text" class="ff-spacing-by" inputmode="decimal" autocomplete="off" enterkeyhint="done"></label>
        <label class="compose-field"><span data-k="fontPosition"></span><select class="ff-position"></select></label>
        <label class="compose-field"><span data-k="fontBy"></span><input type="text" class="ff-position-by" inputmode="decimal" autocomplete="off" enterkeyhint="done"></label>
      </div>
      <div class="ff-sample" aria-hidden="true"><span></span></div>
      <p class="compose-note mf-warn is-error" hidden></p>
      <div class="compose-actions"><span class="compose-actions-gap"></span><button type="button" class="btn ff-cancel"></button><button type="button" class="btn primary ff-ok"></button></div>`;
    el.querySelector(".compose-cap").textContent = t("fontTitle");
    el.querySelectorAll("[data-k]").forEach((x) => { x.textContent = t(x.dataset.k); });
    const $ = (c) => el.querySelector(c);
    const famSel = /** @type {HTMLSelectElement | null} */ (document.getElementById("fmtFontFamily"));
    const dl = $("#ffFamilies");
    Array.from(famSel?.options || []).map((o) => o.value || o.textContent).filter(Boolean).forEach((v) => { const o = document.createElement("option"); o.value = v; dl.appendChild(o); });
    FONT_U.forEach(([v, k]) => $(".ff-underline").appendChild(new Option(t(k), v)));
    [["normal", "fontSpNormal"], ["expanded", "fontSpExpanded"], ["condensed", "fontSpCondensed"]].forEach(([v, k]) => $(".ff-spacing").appendChild(new Option(t(k), v)));
    [["normal", "fontPosNormal"], ["raised", "fontPosRaised"], ["lowered", "fontPosLowered"]].forEach(([v, k]) => $(".ff-position").appendChild(new Option(t(k), v)));
    const num = (n) => (Math.round(Math.abs(n) * 100) / 100).toLocaleString(currentLang === "en" ? "en-GB" : "pl-PL", { maximumFractionDigits: 2 });
    // stan początkowy (to, co dziś jest w miejscu zaznaczenia)
    $(".ff-family").value = cur.shownFamily || "";
    $(".ff-size").value = cur.shownSize ? num(cur.shownSize) : "";
    $(".ff-bold").checked = !!cur.shownBold;
    $(".ff-italic").checked = !!cur.shownItalic;
    $(".ff-underline").value = cur.underline ? cur.uStyle || "single" : "";
    $(".ff-strike").checked = !!cur.strike;
    $(".ff-super").checked = cur.vertAlign === "superscript";
    $(".ff-sub").checked = cur.vertAlign === "subscript";
    $(".ff-smallcaps").checked = !!cur.smallCaps;
    $(".ff-caps").checked = !!cur.caps;
    $(".ff-spacing").value = cur.spacing > 0 ? "expanded" : cur.spacing < 0 ? "condensed" : "normal";
    $(".ff-spacing-by").value = cur.spacing ? num(cur.spacing) : "";
    $(".ff-position").value = cur.position > 0 ? "raised" : cur.position < 0 ? "lowered" : "normal";
    $(".ff-position-by").value = cur.position ? num(cur.position) : "";
    // wykluczające się pary (jak w Wordzie): indeks górny / dolny, kapitaliki / wersaliki
    [[".ff-super", ".ff-sub"], [".ff-smallcaps", ".ff-caps"]].forEach(([a, b]) => {
      $(a).addEventListener("change", () => { if ($(a).checked) $(b).checked = false; });
      $(b).addEventListener("change", () => { if ($(b).checked) $(a).checked = false; });
    });
    const parse = (v) => { const n = parseFloat(String(v || "").trim().replace(",", ".")); return Number.isFinite(n) ? n : NaN; };
    const read = () => {
      const size = parse($(".ff-size").value);
      const sp = $(".ff-spacing").value === "normal" ? 0 : parse($(".ff-spacing-by").value || "1");
      const pos = $(".ff-position").value === "normal" ? 0 : parse($(".ff-position-by").value || "3");
      if ($(".ff-size").value.trim() && !(size >= 1 && size <= 1638)) return null;
      if (!(sp >= 0 && sp <= 1584) || !(pos >= 0 && pos <= 1584)) return null;
      const u = $(".ff-underline").value;
      return {
        fontFamily: $(".ff-family").value.trim(), fontSize: $(".ff-size").value.trim() ? `${Math.round(size * 2) / 2}pt` : "",
        bold: $(".ff-bold").checked, italic: $(".ff-italic").checked, underline: !!u, uStyle: u && u !== "single" ? u : "",
        strike: $(".ff-strike").checked, vertAlign: $(".ff-super").checked ? "superscript" : $(".ff-sub").checked ? "subscript" : "",
        smallCaps: $(".ff-smallcaps").checked, caps: $(".ff-caps").checked,
        spacing: $(".ff-spacing").value === "condensed" ? -sp : sp, position: $(".ff-position").value === "lowered" ? -pos : pos,
      };
    };
    const initial = JSON.stringify(read());
    const warn = $(".mf-warn");
    const preview = () => {
      const v = read();
      warn.hidden = !!v;
      warn.textContent = v ? "" : t("fontBad");
      if (!v) return;
      const s = $(".ff-sample span");
      s.textContent = sample;
      s.setAttribute("style", runStyleToCss({ ...v, bold: v.bold || undefined, italic: v.italic || undefined, fontFamily: v.fontFamily || undefined, fontSize: v.fontSize || undefined, vertAlign: v.vertAlign || undefined }));
    };
    el.addEventListener("input", preview);
    el.addEventListener("change", preview);
    preview();
    $(".ff-cancel").textContent = t("linkCancel");
    $(".ff-cancel").addEventListener("click", () => closePop());
    $(".ff-ok").textContent = t("layoutApply");
    const submit = async () => {
      const v = read();
      if (!v) { preview(); return; }
      closePop();
      // tylko zmienione w oknie (reszta fragmentów zostaje, np. różne kroje w zaznaczeniu)
      const before = JSON.parse(initial);
      const font = {};
      Object.keys(v).forEach((k) => {
        if (JSON.stringify(v[k]) === JSON.stringify(before[k])) return;
        const val = v[k];
        font[k] = (val === "" || val === 0) ? null : val === false ? (k === "bold" || k === "italic" ? false : null) : val;
        if (k === "underline" && !val) font.uStyle = null;
      });
      if (font.uStyle !== undefined && font.underline === undefined && v.underline) font.underline = true;
      if (!Object.keys(font).length) return;
      const r = range;
      if (r) { const s2 = window.getSelection(); s2.removeAllRanges(); s2.addRange(r); }
      const ctx = selectionInParagraph();
      if (!ctx) return;
      if (ctx.rangeCollapsed) {
        restoreDocCaret();
        setTypingFormat(font);
        if (typeof syncFormatIndicators === "function") syncFormatIndicators();
        return;
      }
      if (!ctx.ranges.length && !ctx.emptyIndices.length) return;
      const serial = dwbDocSerial;
      await applyDocumentEdit({ op: "runStyle", ranges: ctx.ranges, emptyIndices: ctx.emptyIndices, font }).catch((err) => log(`Czcionka: ${err.message || err}`, "error"));
      await whenEditable();
      if (!readOnlyMode && !docMoved(serial, false)) {
        if (ctx.ranges.length) reselect(ctx.index, ctx.start, ctx.end, ctx.ranges.length > 1 ? ctx.last : null);
        else focusParagraphAtOffset(ctx.index, 0);
      }
    };
    $(".ff-ok").addEventListener("click", submit);
    el.addEventListener("keydown", (e) => { if (e.key === "Enter" && e.target.closest("input")) { e.preventDefault(); submit(); } });
    $(".ff-family").dataset.autofocus = "1";
  }

  function swatch(hex, label, onPick, extraClass = "", keepOpen = false) {
    const b = document.createElement("button");
    b.type = "button";
    b.className = `color-swatch ${extraClass}`.trim();
    b.style.setProperty("--sw", `#${hex}`);
    b.setAttribute("aria-label", label);
    b.dataset.hint = label;
    b.dataset.hintDelay = "0.3";
    b.addEventListener("click", () => { if (!keepOpen) closePop(); onPick(); });
    return b;
  }

  function buildColorMenu(el) {
    el.classList.add("compose-pop-color");
    popCap(el, t("colorFont"));
    const auto = document.createElement("button");
    auto.type = "button";
    auto.className = "compose-item compose-item-sm color-auto";
    auto.innerHTML = '<span class="color-auto-chip" aria-hidden="true"></span><span class="compose-item-label"></span>';
    auto.querySelector(".compose-item-label").textContent = t("colorAuto");
    auto.addEventListener("click", () => { closePop(); applyColor("color", ""); });
    el.appendChild(auto);
    const theme = document.createElement("div");
    theme.className = "color-grid color-grid-theme";
    const cols = THEME_BASE.map(themeColumn);
    for (let row = 0; row < 6; row++) {
      cols.forEach((col) => {
        const [hex, key, d] = col[row];
        const name = d ? t(d.startsWith("+") ? "colLighter" : "colDarker", { name: t(key), pct: d.slice(1) }) : t(key);
        theme.appendChild(swatch(hex, name, () => applyColor("color", hex), row === 0 ? "is-base" : ""));
      });
    }
    el.appendChild(theme);
    const std = document.createElement("div");
    std.className = "color-grid";
    STANDARD.forEach(([hex, key]) => std.appendChild(swatch(hex, t(key), () => applyColor("color", hex))));
    el.appendChild(std);
    const more = document.createElement("label");
    more.className = "compose-item compose-item-sm color-more";
    more.innerHTML = '<span class="color-more-chip" aria-hidden="true"></span><span class="compose-item-label"></span><input type="color">';
    more.querySelector(".compose-item-label").textContent = t("colorMore");
    const picker = more.querySelector("input");
    picker.value = `#${lastColor()}`;
    picker.addEventListener("change", () => { closePop(); applyColor("color", picker.value.replace("#", "").toUpperCase()); });
    el.appendChild(more);
    popCap(el, t("colorHighlight"));
    const hl = document.createElement("div");
    hl.className = "color-grid color-grid-hl";
    HIGHLIGHTS.forEach(([name, hex, key]) => hl.appendChild(swatch(hex, t(key), () => applyColor("highlight", name))));
    const none = swatch("FFFFFF", t("colorNoHighlight"), () => applyColor("highlight", ""), "is-none");
    hl.appendChild(none);
    el.appendChild(hl);
  }

  function buildHighlightMenu(el) {
    el.classList.add("compose-pop-color", "compose-pop-hl");
    popCap(el, t("colorHighlight"));
    const hl = document.createElement("div");
    hl.className = "color-grid color-grid-hl";
    HIGHLIGHTS.forEach(([name, hex, key]) => hl.appendChild(swatch(hex, t(key), () => applyColor("highlight", name))));
    el.appendChild(hl);
    const none = document.createElement("button");
    none.type = "button";
    none.className = "compose-item compose-item-sm color-auto hl-none";
    none.innerHTML = '<span class="color-swatch is-none" aria-hidden="true"></span><span class="compose-item-label"></span>';
    none.querySelector(".compose-item-label").textContent = t("colorNoHighlight");
    none.addEventListener("click", () => { closePop(); applyColor("highlight", ""); });
    el.appendChild(none);
  }

  // ── komentarze ────────────────────────────────────────────────────────────
  const AUTHOR_KEY = "dwb.authorName";
  function authorName() { try { return localStorage.getItem(AUTHOR_KEY) || ""; } catch (_) { return ""; } }
  function initialsOf(name) { return typeof dwbInitials === "function" ? dwbInitials(name, 3) : String(name || "").trim().slice(0, 3).toUpperCase(); }

  // dane komentarzy (autor, treść, odpowiedzi, „rozwiązany”) — z panelu Recenzja, raz na wersję pliku
  let commentData = { bytes: null, byId: new Map(), job: null };
  function loadComments() {
    const bytes = originalFileBytes;
    if (!bytes || typeof scanDocxRevisions !== "function") return Promise.resolve(commentData.byId);
    if (commentData.bytes === bytes) return commentData.job || Promise.resolve(commentData.byId);
    commentData = { bytes, byId: new Map(), job: null };
    commentData.job = scanDocxRevisions(bytes).then((r) => {
      if (commentData.bytes !== bytes) return commentData.byId;
      r.comments.forEach((c) => commentData.byId.set(c.id, c));
      commentData.job = null;
      paintCommentHighlights();
      queueSync();
      return commentData.byId;
    }).catch(() => commentData.byId);
    return commentData.job;
  }

  // Zakresy komentarzy w podglądzie (między znacznikami <span data-cm>).
  function commentRanges() {
    const h = host();
    if (!h) return [];
    const out = [];
    /** @type {NodeListOf<HTMLElement>} */ (h.querySelectorAll('span[data-cm-kind="start"]')).forEach((sp) => {
      // Ten sam komentarz może być przeniesiony przez Kopiuj/Wklej do kolejnego miejsca.
      // querySelector brał wtedy zawsze PIERWSZY koniec zakresu i podświetlał cały tekst między
      // kopiami. Szukamy najbliższego końca tego samego komentarza PO bieżącym początku.
      const end = [...h.querySelectorAll(`span[data-cm-kind="end"][data-cm-id="${CSS.escape(sp.dataset.cmId)}"]`)]
        .find((candidate) => !!(sp.compareDocumentPosition(candidate) & Node.DOCUMENT_POSITION_FOLLOWING));
      if (!end) return;
      const r = document.createRange();
      r.setStartAfter(sp);
      r.setEndBefore(end);
      out.push({ id: sp.dataset.cmId, range: r });
    });
    return out;
  }

  function paintCommentHighlights() {
    if (typeof dwbMargin !== "undefined") dwbMargin.schedule(); // dymki za przerysowanym dokumentem
    if (typeof CSS === "undefined" || !CSS.highlights || typeof Highlight === "undefined") return;
    const open = new Highlight();
    const done = new Highlight();
    commentRanges().forEach(({ id, range }) => {
      const c = commentData.byId.get(id);
      if (c?.parentId) return; // odpowiedź — zakres ma komentarz nadrzędny
      (c?.done ? done : open).add(range);
    });
    CSS.highlights.set("dwb-comment", open);
    CSS.highlights.set("dwb-comment-done", done);
    if (originalFileBytes && commentData.bytes !== originalFileBytes) loadComments();
  }

  function commentAtCaret() {
    const sel = window.getSelection();
    if (!sel?.rangeCount || !sel.isCollapsed) return null;
    const node = sel.anchorNode; const off = sel.anchorOffset;
    let hit = null;
    commentRanges().forEach(({ id, range }) => {
      try { if (range.isPointInRange(node, off) && commentData.byId.get(id) && !commentData.byId.get(id).parentId) hit = { id, range }; } catch (_) { /* inny dokument */ }
    });
    return hit;
  }

  // ── treść komentarza z formatowaniem (jak w Wordzie: B, I, U, przekreślenie; kolor i
  // wyróżnienie z pliku zostają) ↔ model { text, b, i, u, s, color, hl } (docx-revisions.js) ──
  const HL_CSS = Object.fromEntries(HIGHLIGHTS.map(([name, hex]) => [name, `#${hex}`]));
  function richRunEl(run) {
    /** @type {any} */ // tekst, potem kolejne znaczniki wokół niego
    let node = document.createTextNode(run.text);
    const wrap = (tag) => { const el = document.createElement(tag); el.appendChild(node); node = el; };
    if (run.b) wrap("b");
    if (run.i) wrap("i");
    if (run.u) wrap("u");
    if (run.s) wrap("s");
    if (run.color || run.hl) {
      wrap("span");
      if (run.color) { node.dataset.color = run.color; node.style.color = `#${run.color}`; }
      if (run.hl) { node.dataset.hl = run.hl; node.style.backgroundColor = HL_CSS[run.hl] || run.hl; }
    }
    return node;
  }
  function richToDom(paras, box) {
    box.textContent = "";
    (paras?.length ? paras : [[]]).forEach((runs) => {
      const p = document.createElement("div");
      runs.forEach((r) => { if (r.text) p.appendChild(richRunEl(r)); });
      if (!p.firstChild) p.appendChild(document.createElement("br"));
      box.appendChild(p);
    });
  }
  // DOM edytora → akapity. Blok (div/p) i <br> = nowy akapit (Enter w komentarzu Worda), <br>
  // zamykający blok to tylko wypełniacz pustego wiersza. Formatowanie z najbliższego przodka,
  // który je określa (Chrome/Safari: <b>/<i>/<u>/<strike>, „odpogrubienie” = font-weight: normal).
  const RICH_BLOCK = /^(DIV|P|LI|H[1-6]|BLOCKQUOTE)$/;
  function richFmtOf(node, root) {
    const f = {};
    const seen = new Set();
    const set = (k, v) => { if (!seen.has(k)) { seen.add(k); if (v) f[k] = v; } };
    for (let el = node.parentElement; el && el !== root; el = el.parentElement) {
      const tag = el.tagName;
      const st = el.style;
      if (st.fontWeight) set("b", st.fontWeight === "bold" || parseInt(st.fontWeight, 10) >= 600);
      if (tag === "B" || tag === "STRONG") set("b", true);
      if (st.fontStyle) set("i", st.fontStyle === "italic");
      if (tag === "I" || tag === "EM") set("i", true);
      const deco = st.textDecorationLine || st.textDecoration || "";
      if (/underline/.test(deco) || tag === "U") set("u", true);
      if (/line-through/.test(deco) || tag === "S" || tag === "STRIKE" || tag === "DEL") set("s", true);
      if (el.dataset.color) set("color", el.dataset.color);
      if (el.dataset.hl) set("hl", el.dataset.hl);
    }
    return f;
  }
  function domToRich(root) {
    const paras = [[]];
    const cur = () => paras[paras.length - 1];
    const walk = (node) => {
      if (node.nodeType === 3) {
        const text = node.nodeValue.replace(/\u00a0/g, " ").replace(/[\r\n]+/g, " ");
        if (!text) return;
        const f = richFmtOf(node, root);
        const last = cur()[cur().length - 1];
        if (last && ["b", "i", "u", "s", "color", "hl"].every((k) => (last[k] || false) === (f[k] || false))) last.text += text;
        else cur().push({ ...f, text });
        return;
      }
      if (node.nodeType !== 1) return;
      if (node.tagName === "BR") {
        const block = node.parentElement;
        if (block !== root && RICH_BLOCK.test(block.tagName) && node === block.lastChild) return; // wypełniacz
        paras.push([]);
        return;
      }
      const isBlock = node !== root && RICH_BLOCK.test(node.tagName);
      if (isBlock && cur().length) paras.push([]); // blok zaczyna wiersz
      node.childNodes.forEach(walk);
      if (isBlock) paras.push([]); // i go kończy (pusty blok = pusty wiersz)
    };
    walk(root);
    while (paras.length > 1 && !paras[paras.length - 1].length) paras.pop();
    while (paras.length > 1 && !paras[0].length) paras.shift();
    return paras;
  }
  // Schowek → akapity komentarza. Bloki z paste-rich.js (ten sam odczyt co wklejanie do
  // dokumentu): nagłówek = pogrubiony akapit, punkt listy = „• ” / „1. ”, tabela = wiersze z
  // tabulatorami, kod i link = sam tekst. null = nic do wklejenia.
  function clipboardToRich(cd) {
    const text = cd?.getData("text/plain") || "";
    const blocks = typeof dwbPaste !== "undefined" ? dwbPaste.parse(cd) : null;
    if (!blocks) return text ? text.replace(/\r\n?/g, "\n").split("\n").map((line) => (line ? [{ text: line }] : [])) : null;
    const paras = [];
    const counters = [];
    const conv = (r, extra = {}) => ({ text: r.text, b: !!(r.bold || extra.b), i: !!r.italic, u: !!r.underline, s: !!r.strike, ...(r.highlight ? { hl: r.highlight } : {}) });
    const pushRuns = (runs, prefix = "", extra = {}) => {
      let cur = prefix ? [{ text: prefix }] : [];
      runs.forEach((r) => {
        if (r.break) { paras.push(cur); cur = []; return; }
        if (r.text) cur.push(conv(r, extra));
      });
      paras.push(cur);
    };
    blocks.forEach((b) => {
      if (b.type !== "li") counters.length = 0;
      if (b.type === "hr") return;
      if (b.type === "table") { b.rows.forEach((row) => paras.push([{ text: row.map((cell) => cell.map((r) => (r.break ? " " : r.text)).join("")).join("\t") }])); return; }
      if (b.type === "li") {
        const lvl = b.level || 0;
        counters.length = lvl + 1;
        counters[lvl] = (counters[lvl] || 0) + 1;
        const mark = b.checked !== undefined ? (b.checked ? "☒ " : "☐ ") : b.ordered ? `${counters[lvl]}. ` : "• ";
        pushRuns(b.runs, "\t".repeat(lvl) + mark);
        return;
      }
      pushRuns(b.runs, "", b.type === "h" ? { b: true } : {});
    });
    return paras.map((runs) => runs.filter((r) => r.text)).filter((runs, i, all) => runs.length || (i && i < all.length - 1));
  }

  const richPlain = (paras) => paras.map((runs) => runs.map((r) => r.text).join("")).join("\n");

  // Przewijany obszar (lista w karcie, edytor): wygaszenie krawędzi + „Więcej ↓”, gdy treść
  // wychodzi poza widoczną część — długi komentarz nie może udawać krótkiego.
  function attachMoreBelow(scroller, host) {
    const more = document.createElement("button");
    more.type = "button";
    more.className = "cc-more";
    more.tabIndex = -1;
    more.innerHTML = '<svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.6" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><polyline points="6 9 12 15 18 9"/></svg><span></span>';
    more.querySelector("span").textContent = t("commentMore");
    more.setAttribute("aria-hidden", "true");
    more.addEventListener("mousedown", (e) => e.preventDefault());
    more.addEventListener("click", () => scroller.scrollBy({ top: Math.max(40, scroller.clientHeight * 0.8), behavior: dwbScrollBehavior() }));
    host.appendChild(more);
    const sync = () => {
      const max = scroller.scrollHeight - scroller.clientHeight;
      scroller.classList.toggle("more-t", max > 1 && scroller.scrollTop > 2);
      const below = max > 1 && scroller.scrollTop < max - 2;
      scroller.classList.toggle("more-b", below);
      more.hidden = !below;
    };
    scroller.addEventListener("scroll", sync, { passive: true });
    if (typeof ResizeObserver === "function") new ResizeObserver(sync).observe(scroller);
    if (typeof MutationObserver === "function") new MutationObserver(sync).observe(scroller, { childList: true, subtree: true, characterData: true });
    sync();
    return sync;
  }

  // Skala karty i edytora komentarza = przybliżenie dokumentu (dostępność: przy 150% komentarz też
  // 150%), nigdy mniej niż zwykły rozmiar (dopasowana do ekranu strona bywa pomniejszona).
  function commentZoom() {
    const z = typeof getDocZoom === "function" ? getDocZoom() : 1;
    return Math.max(1, Math.min(2.5, Number.isFinite(z) ? z : 1));
  }

  // Formatowanie treści komentarza — te same przyciski B / I / U z paska Edycji i te same skróty
  // (prośba Mateusza: bez osobnych przycisków w okienku). Gdy kursor stoi w treści komentarza,
  // przyciski paska działają na komentarz, nie na dokument.
  // Akapit, przy którym otwarto okienko komentarza, wraca po zmianie w to samo miejsce EKRANU
  // (nie obszaru dokumentu — po schowaniu klawiatury wraca rząd skrótów i obszar zaczyna się niżej). Na telefonie w międzyczasie wysuwa się i chowa klawiatura,
  // zwija i rozwija nagłówek — sama kotwica przerysowania tego nie widzi (zgłoszenie: „po dodaniu
  // komentarza muszę szukać, gdzie byłem”).
  function paragraphSpot(index) {
    const p = index >= 0 ? collectPreviewParagraphElements(host())[index] : null;
    return p && docViewportEl ? { index, off: p.getBoundingClientRect().top } : null;
  }
  function restoreParagraphSpot(spot) {
    if (!spot || !docViewportEl) return;
    const apply = () => {
      const p = collectPreviewParagraphElements(host())[spot.index];
      if (!p) return;
      const vp = docViewportEl.getBoundingClientRect();
      // na ekranie tam, gdzie był — o ile mieści się w obszarze dokumentu
      const want = Math.max(vp.top, Math.min(spot.off, vp.bottom - 40));
      const d = p.getBoundingClientRect().top - want;
      if (Math.abs(d) > 1) docViewportEl.scrollTop += d;
      placeCommentCard();
    };
    apply();
    // klawiatura chowa się z animacją (obszar dokumentu rośnie) — jeszcze raz, gdy się ustatkuje
    const vv = window.visualViewport;
    if (!vv) return;
    let t = 0;
    const onResize = () => { clearTimeout(t); t = setTimeout(apply, 120); };
    vv.addEventListener("resize", onResize);
    setTimeout(() => { vv.removeEventListener("resize", onResize); clearTimeout(t); }, 1500);
  }

  const RICH_KEYS = { KeyB: "bold", KeyI: "italic", KeyU: "underline" };
  const RICH_BTNS = { fmtBold: "bold", fmtItalic: "italic", fmtUnderline: "underline", fmtStrike: "strikeThrough" };
  function runRich(cmd) {
    try { document.execCommand("styleWithCSS", false, "false"); } catch (_) { /* Safari bez tej opcji */ }
    document.execCommand(cmd, false, null);
    if (typeof syncFormatIndicators === "function") syncFormatIndicators(); // B/I/U „wciśnięte” od razu
  }
  const activeCommentEditor = () => {
    const ed = pop?.el.querySelector(".cf-rich");
    return ed && (document.activeElement === ed || ed.contains(document.activeElement)) ? ed : null;
  };
  // capture na dokumencie — przed obsługą przycisków w docx-inline-edit.js (format dokumentu)
  document.addEventListener("click", (e) => {
    const b = /** @type {Element} */ (e.target).closest?.("#fmtBold, #fmtItalic, #fmtUnderline, #fmtStrike");
    if (!b || !activeCommentEditor()) return;
    e.preventDefault();
    e.stopImmediatePropagation();
    runRich(RICH_BTNS[b.id]);
  }, true);
  function openCommentForm(anchor, opts = {}) {
    if (readOnlyMode) return;
    const editing = !!opts.editId;
    const ctx = opts.replyTo || editing ? null : selectionInParagraph();
    if ((!opts.replyTo && !editing && !ctx) || askOpenForm()) return;
    if (anchor && anchor !== insertBtn && pop?.anchor === anchor) { closePop(); return; } // drugi klik w ten sam przycisk = zamknij (insertBtn = skrót albo menu, nie klik)
    hideCommentCard();
    closePop();
    const capKey = editing ? "commentEditTitle" : opts.replyTo ? "commentReply" : "insertComment";
    const spotIndex = ctx ? ctx.index : opts.caret?.paraIndex ?? -1;
    const spot = paragraphSpot(spotIndex);
    // Okienko komentarza otwarte z mini-paska, zamykanego menu (wstążka / przepełnienie) albo
    // bez widocznej kotwicy (skrót, menu kontekstowe): kotwiczymy przy zaznaczonym tekście,
    // żeby okienko nie zasłaniało komentowanego słowa ani nie uciekało do rogu (8, 6) po zniknięciu mini-paska.
    const a = anchor || insertBtn;
    let rect = null;
    if (ctx && (!a || a.closest?.(".mini-bar, .rb-fly, .compose-pop") || !validRect(a.getBoundingClientRect?.()))) {
      const sel = window.getSelection();
      const sr = sel?.rangeCount ? sel.getRangeAt(0).getBoundingClientRect() : null;
      const pr = ctx.p?.getBoundingClientRect?.();
      rect = validRect(sr) ? sr : (validRect(pr) ? pr : null);
    }
    openPop(a, (el) => {
      el.classList.add("compose-pop-form", "compose-pop-comment");
      el.style.setProperty("--cc-z", String(commentZoom()));
      el.setAttribute("role", "dialog");
      el.setAttribute("aria-label", t(capKey));
      el.innerHTML = `<div class="compose-cap"></div>
        <div class="compose-field cf-field"><span class="cf-label"></span>
          <div class="cf-wrap"><div class="cf-rich" contenteditable="true" role="textbox" aria-multiline="true" spellcheck="true" data-autofocus="1"></div></div>
          <span class="compose-note cf-fmt-hint"></span>
        </div>
        <label class="compose-field cf-author-field"><span></span><input type="text" class="cf-author" autocomplete="name" enterkeyhint="done"></label>
        <div class="compose-actions"><span class="compose-actions-gap"></span><button type="button" class="btn lf-cancel"></button><button type="button" class="btn primary lf-ok"></button></div>`;
      el.querySelector(".compose-cap").textContent = t(capKey);
      const label = el.querySelector(".cf-label");
      label.id = `cfLabel${Date.now()}`;
      label.textContent = t(opts.replyTo ? "commentReplyText" : "commentText");
      const ed = el.querySelector(".cf-rich");
      ed.setAttribute("aria-labelledby", label.id);
      richToDom(editing ? opts.rich : null, ed);
      const au = el.querySelector(".cf-author");
      el.querySelector(".cf-author-field > span").textContent = t("commentAuthor");
      el.querySelector(".cf-author-field").hidden = editing; // edycja nie zmienia podpisu
      au.value = authorName();
      au.placeholder = t("commentAuthorPh");
      el.querySelector(".cf-fmt-hint").textContent = t("commentFmtHint");
      ed.addEventListener("keydown", (e) => {
        const mod = e.ctrlKey || e.metaKey;
        if (mod && !e.altKey && !e.shiftKey && RICH_KEYS[e.code]) { e.preventDefault(); e.stopPropagation(); runRich(RICH_KEYS[e.code]); return; }
        if (mod && e.key === "Enter") { e.preventDefault(); e.stopPropagation(); submit(); }
      });
      // wklejanie z formatowaniem, które komentarz Worda zapisuje (B / I / U / przekreślenie /
      // wyróżnienie) — z Worda, Notatek, stron WWW, Markdownu; kroje, rozmiary, obrazy i linki — nie
      ed.addEventListener("paste", (e) => {
        e.preventDefault();
        e.stopPropagation();
        const paras = clipboardToRich(e.clipboardData);
        if (!paras) return;
        if (paras.length === 1 && paras[0].every((r) => !["b", "i", "u", "s", "hl"].some((k) => r[k]))) {
          document.execCommand("insertText", false, paras[0].map((r) => r.text).join(""));
          return;
        }
        const box = document.createElement("div");
        paras.forEach((runs, i) => {
          if (i) box.appendChild(document.createElement("br"));
          runs.forEach((r) => box.appendChild(richRunEl(r)));
        });
        document.execCommand("insertHTML", false, box.innerHTML); // HTML zbudowany z modelu (tekst w węzłach tekstowych)
      });
      ed.addEventListener("drop", (e) => e.preventDefault());
      attachMoreBelow(ed, el.querySelector(".cf-wrap"));
      el.querySelector(".lf-cancel").textContent = t("linkCancel");
      el.querySelector(".lf-cancel").addEventListener("click", () => closePop());
      el.querySelector(".lf-ok").textContent = t(editing ? "linkSave" : opts.replyTo ? "commentReplyBtn" : "commentAddBtn");
      const submit = async () => {
        const rich = domToRich(ed);
        const text = richPlain(rich).trim();
        const author = au.value.trim();
        if (!text) { ed.focus(); return; }
        const serial = dwbDocSerial;
        if (editing) {
          closePop();
          await runFileEdit({ op: "commentEdit", id: opts.editId, rich }, opts.caret || null);
          await whenEditable();
          if (!docMoved(serial, false)) restoreParagraphSpot(spot);
          return;
        }
        if (!author) { toast(t("commentNeedAuthor"), "info"); au.focus(); return; }
        try { localStorage.setItem(AUTHOR_KEY, author); } catch (_) { /* prywatne */ }
        closePop();
        if (opts.replyTo) {
          await runFileEdit({ op: "commentReply", id: opts.replyTo, rich, author, initials: initialsOf(author) }, opts.caret || null);
          await whenEditable();
          if (!docMoved(serial, false)) restoreParagraphSpot(spot);
          return;
        }
        let { start, end } = ctx;
        if (end <= start) { // bez zaznaczenia — słowo pod kursorem (jak w Wordzie)
          const full = previewRunsToPlainText(extractRunsFromPreviewParagraph(ctx.p));
          while (start > 0 && /\S/.test(full[start - 1])) start--;
          while (end < full.length && /\S/.test(full[end])) end++;
        }
        await runFileEdit({ op: "commentAdd", index: ctx.index, start, end, rich, author, initials: initialsOf(author) }, { paraIndex: ctx.index, offset: end });
        await whenEditable();
        if (!docMoved(serial, false)) restoreParagraphSpot(spot);
      };
      el.querySelector(".lf-ok").addEventListener("click", submit);
      au.addEventListener("keydown", (e) => { if (e.key === "Enter") { e.preventDefault(); submit(); } });
      if (editing) { // kursor na końcu treści
        const r = document.createRange();
        r.selectNodeContents(ed);
        r.collapse(false);
        setTimeout(() => { if (document.activeElement === ed) { const s = window.getSelection(); s.removeAllRanges(); s.addRange(r); } }, 0);
      }
    }, { rect, spot: () => (ctx ? textSpot(ctx) : commentRanges().find((x) => x.id === (opts.replyTo || opts.editId))?.range.getBoundingClientRect()) });
    if (!authorName() && !editing) setTimeout(() => pop?.el.querySelector(".cf-rich")?.focus(), 0);
  }

  // Karta komentarza: NAD wierszem z kursorem (pod nim bywa karta linku), tylko gdy kursor stoi
  // w komentowanym tekście; pisanie ją chowa do następnego ruchu kursora.
  let cCard = null; // { el, id }
  let cCardMuted = false;
  function hideCommentCard() { if (cCard) { cCard.el.remove(); cCard = null; } }
  function fmtDate(iso) {
    const d = iso ? new Date(iso) : null;
    return d && !isNaN(d.getTime()) ? d.toLocaleDateString(currentLang === "en" ? "en-GB" : "pl-PL", { day: "numeric", month: "short", year: "numeric" }) : "";
  }
  // ro = tryb Czytanie: sama treść (autor, data, odpowiedzi), bez przycisków zmian
  function showCommentCard(hit, ro = false) {
    const c = commentData.byId.get(hit.id);
    if (!c) return;
    const sig = `${c.done}|${ro}|${commentData.bytes?.byteLength}`;
    if (cCard?.id === hit.id && cCard.sig === sig) { placeCommentCard(); return; }
    hideCommentCard();
    const el = document.createElement("div");
    el.className = `comment-card${c.done ? " is-done" : ""}`;
    el.setAttribute("role", "region");
    el.setAttribute("aria-label", t("commentCard"));
    el.style.setProperty("--cc-z", String(commentZoom()));
    const caretNow = () => { const p = activeParagraph() || lastP; return p?.isConnected ? caretState(p) : null; };
    const entry = (x) => {
      const box = document.createElement("div");
      box.className = "cc-entry";
      const head = document.createElement("div");
      head.className = "cc-head";
      const who = document.createElement("span");
      who.className = "cc-who";
      who.textContent = [x.author, fmtDate(x.date)].filter(Boolean).join(" · ");
      head.appendChild(who);
      if (!ro) {
        const ed = document.createElement("button");
        ed.type = "button";
        ed.className = "tb-btn cc-edit";
        ed.innerHTML = ICON('<path d="M12 20h9"/><path d="M16.5 3.5a2.1 2.1 0 0 1 3 3L7 19l-4 1 1-4Z"/>');
        const key = x.editable === false ? "commentEditBlocked" : "commentEdit";
        ed.setAttribute("aria-label", t(key));
        ed.dataset.hint = "";
        ed.dataset.hintPl = I18N.pl[key];
        ed.dataset.hintEn = I18N.en[key];
        ed.dataset.hintDelay = "0.3";
        if (x.editable === false) ed.setAttribute("aria-disabled", "true");
        ed.addEventListener("click", () => {
          if (x.editable === false) { toast(t("commentEditBlocked"), "info"); return; }
          openCommentForm(ed, { editId: x.id, rich: x.rich?.length ? x.rich : [[{ text: x.text }]], caret: caretNow() });
        });
        head.appendChild(ed);
      }
      const body = document.createElement("div");
      body.className = "cc-text";
      if (x.rich?.length) {
        x.rich.forEach((runs) => {
          const p = document.createElement("div");
          p.className = "cc-p";
          runs.forEach((r) => p.appendChild(richRunEl(r)));
          if (!runs.length) p.appendChild(document.createElement("br"));
          body.appendChild(p);
        });
      } else body.textContent = x.text;
      box.append(head, body);
      return box;
    };
    const list = document.createElement("div");
    list.className = "cc-list";
    list.tabIndex = 0; // przewijanie strzałkami
    list.append(entry(c), ...c.replies.map(entry));
    const listWrap = document.createElement("div");
    listWrap.className = "cc-list-wrap";
    listWrap.appendChild(list);
    const actions = document.createElement("div");
    actions.className = "cc-actions";
    const mk = (key, fn, cls = "") => { const b = document.createElement("button"); b.type = "button"; b.className = `btn ${cls}`.trim(); b.textContent = t(key); b.addEventListener("click", fn); return b; };
    actions.append(
      mk("commentReply", () => openCommentForm(actions.firstChild, { replyTo: c.id, caret: caretNow() })),
      mk(c.done ? "commentReopen" : "commentResolve", () => runFileEdit({ op: "commentDone", id: c.id, done: !c.done }, caretNow())),
      mk("commentDelete", () => { hideCommentCard(); runFileEdit({ op: "revisions", action: "removeComments", ids: [c.id, ...c.replies.map((r) => r.id)] }, caretNow()); }, "cc-del"),
    );
    if (c.done) { const badge = document.createElement("div"); badge.className = "cc-done"; badge.textContent = t("commentResolved"); el.appendChild(badge); }
    if (ro) {
      const note = document.createElement("div");
      note.className = "cc-ro-note";
      note.textContent = t("commentReadOnlyNote");
      el.append(listWrap, note);
    } else el.append(listWrap, actions);
    el.addEventListener("mousedown", (e) => { if (/** @type {Element} */ (e.target).closest("button")) e.preventDefault(); });
    document.body.appendChild(el);
    attachMoreBelow(list, listWrap);
    cCard = { el, id: hit.id, sig, ro, range: hit.range };
    placeCommentCard();
  }
  const coarsePointer = () => !!window.matchMedia?.("(pointer: coarse)").matches;
  // Wysokość karty komentarza (Mateusz 2026-10-05). Karta jest tak wysoka jak treść, ale:
  //   max    = najwyżej taka część widocznej wysokości ekranu (dłuższa treść przewija się z „Więcej ↓”),
  //   lines / screen = najmniej (gdy brakuje miejsca): linijki treści w skali tekstu albo część ekranu,
  //            co większe (jedna linijka to za mało), chrome = autor, odstępy i przyciski (px).
  const COMMENT_CARD_MIN = { touch: { lines: 5, screen: 0.30, chrome: 82, max: 0.5 }, desktop: { lines: 8, screen: 0.40, chrome: 66, max: 0.61 } };
  function placeCommentCard() {
    if (!cCard) return;
    cCard.el.style.setProperty("--cc-z", String(commentZoom()));
    const sel = window.getSelection();
    if (!sel?.rangeCount) return;
    const rects = sel.getRangeAt(0).getClientRects();
    let r = rects[0] || sel.getRangeAt(0).getBoundingClientRect();
    // kursor tuż przy znaczniku (wyspa bez szerokości) — przeglądarka daje pusty prostokąt (0,0);
    // wtedy kotwicą jest komentowany tekst (dawniej karta chowała się jak „poza ekranem”)
    if ((!r || (!r.width && !r.height && !r.top && !r.left)) && cCard.range?.startContainer?.isConnected) {
      r = cCard.range.getClientRects()[0] || cCard.range.getBoundingClientRect();
    }
    const vv = window.visualViewport;
    const vp = docViewportEl?.getBoundingClientRect();
    if (!r || (vp && (r.bottom < vp.top || r.top > vp.bottom))) { cCard.el.style.visibility = "hidden"; return; }
    cCard.el.style.visibility = "";
    const viewW = vv ? vv.width : window.innerWidth;
    const viewH = vv ? vv.height : window.innerHeight;
    // nad wierszem; brak miejsca — pod nim (z zapasem na kartę linku); długi komentarz, który nie
    // mieści się nigdzie — tam, gdzie więcej miejsca, niższy (treść przewija się z „Więcej ↓”)
    const minTop = Math.max(8, vp?.top ?? 8);
    const above = r.top - 8 - minTop;
    const below = viewH - 8 - (r.bottom + 40);
    const m = COMMENT_CARD_MIN[coarsePointer() ? "touch" : "desktop"];
    const maxH = Math.round(viewH * m.max);
    cCard.el.style.maxHeight = `${maxH}px`;
    const w = cCard.el.offsetWidth; let h = cCard.el.offsetHeight;
    const left = Math.max(8, Math.min(r.left - 16, viewW - w - 8));
    let top;
    if (h <= above) top = r.top - h - 8;
    else if (h <= below) top = r.bottom + 40;
    else {
      const up = above >= below;
      // minimum: linijki treści w skali tekstu komentarza (przy przybliżeniu 150% wyższe) albo część
      // widocznego ekranu (większy ekran = wyższa karta) — co większe; progi w COMMENT_CARD_MIN
      const z = commentZoom();
      const minH = Math.min(maxH, Math.max(Math.round((22 + m.lines * 19) * z) + m.chrome, Math.round(viewH * m.screen)));
      cCard.el.style.maxHeight = `${Math.min(maxH, Math.max(minH, up ? above : below))}px`;
      h = cCard.el.offsetHeight;
      top = up ? Math.max(minTop, r.top - h - 8) : r.bottom + 40;
      top = Math.max(minTop, Math.min(top, viewH - h - 8)); // cała karta na ekranie (najwyżej zachodzi na wiersz)
    }
    cCard.el.style.left = `${left + (vv ? vv.offsetLeft : 0)}px`;
    cCard.el.style.top = `${top + (vv ? vv.offsetTop : 0)}px`;
  }

  // Dymki na marginesie (review-margin.js) — te same operacje co karta komentarza.
  // kind: reply | edit | resolve | delete; anchor = przycisk w dymku (tam otwiera się okienko).
  function commentAction(id, kind, anchor) {
    const c = commentData.byId.get(id);
    if (!c) return;
    const p = activeParagraph() || lastP;
    const caret = p?.isConnected ? caretState(p) : null;
    if (kind === "reply") openCommentForm(anchor, { replyTo: c.id, caret });
    else if (kind === "edit") {
      if (c.editable === false) { toast(t("commentEditBlocked"), "info"); return; }
      openCommentForm(anchor, { editId: c.id, rich: c.rich?.length ? c.rich : [[{ text: c.text }]], caret });
    } else if (kind === "resolve") runFileEdit({ op: "commentDone", id: c.id, done: !c.done }, caret);
    else if (kind === "delete") runFileEdit({ op: "revisions", action: "removeComments", ids: [c.id, ...c.replies.map((r) => r.id)] }, caret);
  }
  const commentById = (id) => commentData.byId.get(id) || null;
  // Ikonka komentarza na marginesie (review-margin.js, telefon): kursor na początek komentowanego
  // tekstu (karta liczy położenie od kursora) i karta — w Czytaniu tylko do podglądu.
  function showCommentById(id) {
    const hit = commentRanges().find((x) => x.id === id);
    if (!hit || !commentData.byId.get(id)) return;
    const r = hit.range.cloneRange();
    r.collapse(true);
    const sel = window.getSelection();
    sel?.removeAllRanges();
    sel?.addRange(r);
    cCardMuted = false;
    showCommentCard(hit, !!readOnlyMode);
  }

  // ── nagłówek i stopka ─────────────────────────────────────────────────────
  // Strony w podglądzie: docx-preview łamie tylko przy jawnych podziałach, więc wysoka kartka =
  // kilka stron (szacunek z wysokości strony). Nagłówek kartki = jej pierwsza strona, stopka = ostatnia.
  function sectionPages() {
    const h = host();
    const out = [];
    let page = 1;
    (h ? Array.from(h.querySelectorAll("section.docx")) : []).forEach((sec) => {
      // strony z page-breaks.js (pasy odstępów / kreski granic); min-height kartki z odstępami to
      // suma stron — dzielenie przez nią dawało zawsze 1 („Strona 1 z 1” w 2-stronicowym piśmie)
      const marks = sec.querySelectorAll(":scope > .dwb-page-gap-band, :scope > .dwb-page-break").length;
      const ph = parseFloat(/** @type {HTMLElement} */ (sec).dataset.dwbPageH) || parseFloat(getComputedStyle(sec).minHeight) || /** @type {HTMLElement} */ (sec).offsetHeight || 1;
      const n = marks ? marks + 1 : Math.max(1, Math.ceil((/** @type {HTMLElement} */ (sec).offsetHeight - 2) / ph));
      out.push({ sec, first: page, last: page + n - 1 });
      page += n;
    });
    return { list: out, total: Math.max(1, page - 1) };
  }

  // Fragmenty z numerem strony (styl znakowy „page number” pól PAGE / NUMPAGES) — też dla
  // podglądu wydruku (print-preview.js), który numeruje każdą kartkę.
  function pageNumberSelector() {
    const cls = [...docComposeStyleClasses].filter(([, k]) => k === "pagenum").map(([c]) => c);
    return cls.map((c) => `span.${CSS.escape(c)}`).join(",");
  }

  // Rodzaj cyfr i początek numeracji z pliku (w:pgNumType pierwszej sekcji) — podgląd i podgląd
  // wydruku piszą numery tak jak Word (i, ii… / A, B…, od „Zacznij od”).
  let pageNumbering = { numFmt: "decimal", start: null, bytes: null };
  async function refreshPageNumbering() {
    const bytes = originalFileBytes;
    const doc = bytes ? await getDocumentXmlDom(bytes).catch(() => null) : null;
    const sect = doc ? composeSectPrs(doc)[0] : null;
    pageNumbering = { ...composePageNumbering(sect), bytes };
  }
  const toRoman = (n) => {
    let out = "";
    /** @type {[number, string][]} */ ([[1000, "m"], [900, "cm"], [500, "d"], [400, "cd"], [100, "c"], [90, "xc"], [50, "l"], [40, "xl"], [10, "x"], [9, "ix"], [5, "v"], [4, "iv"], [1, "i"]]).forEach(([v, r]) => { while (n >= v) { out += r; n -= v; } });
    return out;
  };
  // Word: a … z, potem aa, bb … (ta sama litera powtórzona)
  const toLetter = (n) => String.fromCharCode(97 + ((n - 1) % 26)).repeat(Math.floor((n - 1) / 26) + 1);
  function pageNumberText(page) {
    const n = page + (pageNumbering.start != null ? pageNumbering.start - 1 : 0);
    if (n < 1 && pageNumbering.numFmt !== "decimal") return "";
    switch (pageNumbering.numFmt) {
      case "lowerRoman": return toRoman(n);
      case "upperRoman": return toRoman(n).toUpperCase();
      case "lowerLetter": return toLetter(n);
      case "upperLetter": return toLetter(n).toUpperCase();
      default: return String(n);
    }
  }
  // Pola z pliku w nagłówku/stopce (data-dwb-field: wynik pola, vendor-libs łatka 21) — jak Word:
  // PAGE = ta strona, NUMPAGES = wszystkie, SECTIONPAGES = strony sekcji. Wynik bywa rozbity na
  // kilka przebiegów: pierwszy dostaje liczbę, reszta znika. Zwraca, czy jakieś pole było.
  function stampPageFields(part, page, total, secPages) {
    const text = { PAGE: () => pageNumberText(page), NUMPAGES: () => String(total), SECTIONPAGES: () => String(secPages || total) };
    let prev = null, any = false;
    part.querySelectorAll("span[data-dwb-field]").forEach((s) => {
      const f = text[s.dataset.dwbField];
      if (!f) return;
      any = true;
      // zapis tylko przy zmianie: każdy zapis budził przeliczanie stron (page-breaks.js), a ono znów
      // wpisywało numery — pętla co 150 ms
      const v = prev && s.previousElementSibling === prev && prev.dataset.dwbField === s.dataset.dwbField ? "" : f();
      if (s.textContent !== v) s.textContent = v;
      prev = s;
    });
    return any;
  }
  // Numery w nagłówku/stopce jednej części: pola z pliku, a w akapitach bez pól — dawny sposób
  // (przebiegi w stylu znakowym „page number”: pierwszy = strona, drugi = liczba stron).
  function stampPageNumbers(part, page, total, secPages, sel = pageNumberSelector()) {
    stampPageFields(part, page, total, secPages);
    if (!sel) return;
    part.querySelectorAll("p").forEach((p) => {
      if (p.querySelector("span[data-dwb-field]")) return;
      const spans = Array.from(p.querySelectorAll(sel));
      const set = (el, v) => { if (el && el.textContent !== v) el.textContent = v; };
      set(spans[0], pageNumberText(page));
      set(spans[1], String(total));
    });
  }
  function fixPreviewPageNumbers() {
    const sel = pageNumberSelector();
    const host = document.querySelector(".docx-preview-host");
    if (!sel && !host?.querySelector(":is(header, footer) span[data-dwb-field]")) return;
    if (pageNumbering.bytes !== originalFileBytes) { refreshPageNumbering().then(fixPreviewPageNumbers); return; }
    const { list, total } = sectionPages();
    // „z N” = liczba stron dokumentu (pole NUMPAGES nie zależy od „Zacznij od”)
    list.forEach(({ sec, first, last }) => {
      sec.querySelectorAll(":scope > header, :scope > footer").forEach((part) => {
        stampPageNumbers(part, part.localName === "header" ? first : last, total, last - first + 1, sel);
      });
    });
  }

  const ALIGN3 = ["left", "center", "right"];
  function segAlign(name, value) {
    return `<div class="seg seg-icons" role="group" data-seg="${name}">${ALIGN3.map((a) => `<button type="button" data-v="${a}" class="${a === value ? "is-on" : ""}" aria-pressed="${a === value}" aria-label="${t(ALIGN_KEYS[a])}">${alignSvg(a)}</button>`).join("")}</div>`;
  }

  async function openHeaderFooterForm(opts = {}) {
    if (readOnlyMode || !originalFileBytes) return;
    let st;
    // sekcja akapitu z kursorem — przy kilku sekcjach nagłówek każdej jest osobny (albo połączony)
    const at = opts.at || activeParagraph() || lastP;
    const paraIndex = at?.isConnected ? resolveParaIndex(at) : -1;
    const serial = dwbDocSerial;
    try { await mergeInlineEditsIntoBytes(); st = await readHeaderFooterState(originalFileBytes, paraIndex); } catch (err) { log(`Nagłówek: ${err.message || err}`, "error"); return; }
    if (docMoved(serial)) return; // w trakcie czytania otwarto inny plik
    if (opts.pageNumber && !st.footer.number) { st.footer.number = "n"; st.footer.numAlign = "center"; }
    if (askOpenForm()) return;
    if (opts.anchor && pop?.anchor === opts.anchor) { closePop(); return; } // drugi klik w ten sam przycisk = zamknij
    hideImageCard();
    closePop();
    let fieldIn = null; // klik w {{pole}} w nagłówku strony: okienko otwiera się z tym polem zaznaczonym
    openPop(opts.anchor || insertBtn, (el) => {
      el.classList.add("compose-pop-form", "compose-pop-hf");
      el.setAttribute("role", "dialog");
      el.setAttribute("aria-label", t("hfTitle"));
      const fmts = [["", "hfNumNone"], ["n", "hfNumN"], ["page", "hfNumPage"], ["pageOf", "hfNumPageOf"], ["dash", "hfNumDash"]];
      el.innerHTML = `<div class="compose-cap"></div>
        <label class="compose-field"><span></span><input type="text" class="hf-h" autocomplete="off" enterkeyhint="next"></label>
        ${segAlign("h", st.header.align)}
        <label class="compose-field"><span></span><input type="text" class="hf-f" autocomplete="off" enterkeyhint="done"></label>
        ${segAlign("f", st.footer.align)}
        <label class="compose-field"><span></span><select class="hf-n">${fmts.map(([v, k]) => `<option value="${v}">${t(k)}</option>`).join("")}</select></label>
        ${segAlign("n", st.footer.numAlign || "center")}
        <div class="mf-grid hf-numopts">
          <label class="compose-field"><span data-k="hfNumFmt"></span><select class="hf-numfmt"></select></label>
          <label class="compose-field"><span data-k="hfStartAt"></span><input type="text" class="hf-start" inputmode="numeric" autocomplete="off" enterkeyhint="done"></label>
        </div>
        <label class="compose-check"><input type="checkbox" class="hf-first"><span></span></label>
        <div class="hf-firstpage">
          <label class="compose-field"><span data-k="hfFirstHeader"></span><input type="text" class="hf-1h" autocomplete="off" enterkeyhint="next"></label>
          ${segAlign("1h", st.first.header.align)}
          <label class="compose-field"><span data-k="hfFirstFooter"></span><input type="text" class="hf-1f" autocomplete="off" enterkeyhint="done"></label>
          ${segAlign("1f", st.first.footer.align)}
        </div>
        <label class="compose-check"><input type="checkbox" class="hf-eo"><span data-k="hfEvenOdd"></span></label>
        <div class="hf-even">
          <label class="compose-field"><span data-k="hfEvenHeader"></span><input type="text" class="hf-eh" autocomplete="off" enterkeyhint="next"></label>
          ${segAlign("eh", st.even.header.align)}
          <label class="compose-field"><span data-k="hfEvenFooter"></span><input type="text" class="hf-ef" autocomplete="off" enterkeyhint="done"></label>
          ${segAlign("ef", st.even.footer.align)}
        </div>
        <label class="compose-check hf-linkrow"><input type="checkbox" class="hf-link"><span></span></label>
        <p class="compose-note hf-note"></p>
        <div class="compose-actions"><span class="compose-actions-gap"></span><button type="button" class="btn lf-cancel"></button><button type="button" class="btn primary lf-ok"></button></div>`;
      el.querySelector(".compose-cap").textContent = t("hfTitle");
      const labels = el.querySelectorAll(".compose-field > span");
      labels[0].textContent = t("hfHeader");
      labels[1].textContent = t("hfFooter");
      labels[2].textContent = t("hfNumber");
      el.querySelector(".compose-check span").textContent = t("hfFirst");
      const hIn = el.querySelector(".hf-h"); const fIn = el.querySelector(".hf-f"); const nSel = el.querySelector(".hf-n"); const first = el.querySelector(".hf-first");
      hIn.value = st.header.text; fIn.value = st.footer.text; nSel.value = st.footer.number || ""; first.checked = st.firstDifferent;
      hIn.placeholder = t("hfHeaderPh"); fIn.placeholder = t("hfFooterPh");
      el.querySelectorAll(".hf-even [data-k], .hf-firstpage [data-k], .hf-eo + [data-k]").forEach((x) => { x.textContent = t(x.dataset.k); });
      const eo = el.querySelector(".hf-eo"); const ehIn = el.querySelector(".hf-eh"); const efIn = el.querySelector(".hf-ef");
      eo.checked = st.evenOdd; ehIn.value = st.even.header.text; efIn.value = st.even.footer.text;
      const syncEven = () => { el.querySelector(".hf-even").hidden = !eo.checked; };
      eo.addEventListener("change", syncEven);
      syncEven();
      const h1In = el.querySelector(".hf-1h"); const f1In = el.querySelector(".hf-1f");
      h1In.value = st.first.header.text; f1In.value = st.first.footer.text;
      const syncFirst = () => { el.querySelector(".hf-firstpage").hidden = !first.checked; };
      first.addEventListener("change", syncFirst);
      syncFirst();
      // kliknięty nagłówek pierwszej / parzystej strony: jego pola na górze okienka, z nimi zaczyna się pisanie
      const type = opts.type === "first" && st.firstDifferent ? "first" : opts.type === "even" && st.evenOdd ? "even" : "default";
      const clicked = { first: [h1In, f1In], even: [ehIn, efIn], default: [hIn, fIn] }[type];
      if (type !== "default") el.querySelector(".compose-cap").after(el.querySelector(type === "first" ? ".hf-firstpage" : ".hf-even"));
      if (opts.footer) clicked.reverse();
      if (opts.field) fieldIn = clicked.find((x) => x.value.includes(opts.field));
      (fieldIn || (opts.pageNumber ? nSel : opts.type ? clicked[0] : hIn)).dataset.autofocus = "1";
      // „Połącz z poprzednią” jak w Wordzie: tylko od drugiej sekcji
      const link = el.querySelector(".hf-link");
      el.querySelector(".hf-linkrow").hidden = st.sections < 2 || st.section < 2;
      el.querySelector(".hf-linkrow span").textContent = t("hfLink", { n: st.section - 1 });
      link.checked = st.linked;
      // jak Word: zaznaczenie „Połącz” pokazuje nagłówek i stopkę poprzedniej sekcji (zapis nie
      // nadpisze jej tekstem tej sekcji); odznaczenie zostawia kopię do zmiany
      link.addEventListener("change", () => {
        if (!link.checked || !st.prev) return;
        hIn.value = st.prev.header.text; fIn.value = st.prev.footer.text;
        ehIn.value = st.prev.even.header.text; efIn.value = st.prev.even.footer.text;
        nSel.value = st.prev.footer.number || ""; syncNum();
      });
      if (st.sections > 1) el.querySelector(".compose-cap").textContent = `${t("hfTitle")} — ${t("hfSectionOf", { n: st.section, total: st.sections })}`;
      const notes = [];
      if (opts.type === "even" && !st.evenOdd) notes.push(t("hfEvenOff"));
      const partsShown = [st, ...(st.firstDifferent ? [st.first] : []), ...(st.evenOdd ? [st.even] : [])].flatMap((x) => [x.header, x.footer]);
      if (partsShown.some((x) => x.complex)) notes.push(t("hfComplex"));
      if (partsShown.some((x) => x.mixed)) notes.push(t("hfMixed"));
      if (partsShown.some((x) => x.mixed && x !== st.first.header && x !== st.first.footer)) notes.push(t("hfMixedNumber"));
      if (st.sections > 1) notes.push(t("hfSections", { n: st.sections }));
      notes.push(t("hfWordUpdates"));
      el.querySelector(".hf-note").textContent = notes.join(" ");
      // klikniętej części nie da się tu zmienić w całości: uwaga od razu pod tytułem, nie na dole
      const tapped = (type === "default" ? st : st[type])[opts.footer ? "footer" : "header"];
      if (opts.type && (tapped.complex || tapped.mixed || (opts.type === "even" && !st.evenOdd))) el.querySelector(".compose-cap").after(el.querySelector(".hf-note"));
      const segs = {};
      el.querySelectorAll("[data-seg]").forEach((g) => {
        segs[g.dataset.seg] = g.querySelector(".is-on")?.dataset.v || "left";
        g.addEventListener("click", (e) => {
          const b = e.target.closest("button[data-v]");
          if (!b) return;
          segs[g.dataset.seg] = b.dataset.v;
          g.querySelectorAll("button").forEach((x) => { x.classList.toggle("is-on", x === b); x.setAttribute("aria-pressed", String(x === b)); });
        });
      });
      el.querySelectorAll(".hf-numopts [data-k]").forEach((x) => { x.textContent = t(x.dataset.k); });
      const numFmt = el.querySelector(".hf-numfmt");
      [["decimal", "1, 2, 3"], ["lowerRoman", "i, ii, iii"], ["upperRoman", "I, II, III"], ["lowerLetter", "a, b, c"], ["upperLetter", "A, B, C"]].forEach(([v, label]) => numFmt.appendChild(new Option(label, v)));
      numFmt.value = st.numFmt || "decimal";
      const startIn = el.querySelector(".hf-start");
      startIn.value = st.start != null ? String(st.start) : "";
      startIn.placeholder = t("hfStartAuto");
      const syncNum = () => { el.querySelector('[data-seg="n"]').hidden = !nSel.value; el.querySelector(".hf-numopts").hidden = !nSel.value; };
      nSel.addEventListener("change", syncNum);
      syncNum();
      el.querySelector(".lf-cancel").textContent = t("linkCancel");
      el.querySelector(".lf-cancel").addEventListener("click", () => closePop());
      el.querySelector(".lf-ok").textContent = t("linkSave");
      el.querySelector(".lf-ok").addEventListener("click", async () => {
        const edit = {
          op: "headerFooter", lang: currentLang, total: sectionPages().total,
          header: { text: hIn.value.trim(), align: segs.h },
          footer: { text: fIn.value.trim(), align: segs.f },
          number: { fmt: nSel.value || null, align: segs.n, numFmt: numFmt.value, start: /^\d+$/.test(startIn.value.trim()) ? parseInt(startIn.value.trim(), 10) : null },
          firstDifferent: first.checked, first: { header: { text: h1In.value.trim(), align: segs["1h"] }, footer: { text: f1In.value.trim(), align: segs["1f"] } },
          section: st.section - 1, linked: link.checked,
          evenOdd: eo.checked, even: { header: { text: ehIn.value.trim(), align: segs.eh }, footer: { text: efIn.value.trim(), align: segs.ef } },
        };
        closePop();
        const p = activeParagraph() || lastP;
        await runFileEdit(edit, p?.isConnected ? caretState(p) : null);
      });
      el.addEventListener("keydown", (e) => { if (e.key === "Enter" && e.target.matches("input[type=text]")) { e.preventDefault(); el.querySelector(".lf-ok").click(); } });
    });
    // na dotyku klawiatura wysunie się dopiero po stuknięciu w okienku — ono zaznaczy pole
    if (fieldIn && !matchMedia("(pointer: coarse)").matches) {
      const at = fieldIn.value.indexOf(opts.field);
      fieldIn.setSelectionRange(at, at + opts.field.length);
    }
  }

  // ── stan paska (styl i wyrównanie akapitu z kursorem) ──────────────────────
  function activeParagraph() {
    const sel = window.getSelection();
    const node = sel?.rangeCount ? sel.getRangeAt(0).startContainer : null;
    const el = node && (node.nodeType === 1 ? node : node.parentElement);
    const p = /** @type {Element | null} */ (el)?.closest?.(".docx-editable-p");
    return p && docCanvasEl?.contains(p) ? p : null;
  }

  let lastP = null;
  function currentAlign() {
    const p = activeParagraph() || lastP;
    if (!p) return "left";
    const a = getComputedStyle(p).textAlign;
    if (a === "center") return "center";
    if (a === "right" || a === "end") return "right";
    if (a === "justify" || p.classList.contains("dwb-justify")) return "both";
    return "left";
  }

  // obramowanie / cieniowanie nadane wprost w akapicie (docx-preview: styl w atrybucie <p>; ze
  // stylu akapitu idzie przez klasę) — białe tło („Normal (Web)”) to nie ramka
  function directFrameOf(p) {
    const st = p.style;
    if (["Top", "Right", "Bottom", "Left"].some((s) => st[`border${s}Style`] && st[`border${s}Style`] !== "none" && st[`border${s}Style`] !== "hidden")) return "border";
    const m = String(st.backgroundColor || "").match(/rgba?\(([\d.]+),\s*([\d.]+),\s*([\d.]+)(?:,\s*([\d.]+))?/);
    if (m && (m[4] === undefined || parseFloat(m[4]) > 0.05) && Math.min(+m[1], +m[2], +m[3]) < 246) return "shading";
    return null;
  }

  function listKindOf(p) {
    if (!p || !isListParagraph(p)) return "";
    if (p.classList.contains("docx-list-numbered-fixed")) return "number";
    if (p.classList.contains("docx-bullet-fixed")) return "bullet";
    const raw = (getComputedStyle(p, "::before").content || "").replace(/^["']|["']$/g, "");
    const c = raw.replace(/\\[0-9a-fA-F]{1,6}\s?/g, " ").trim();
    if (!c || c === "none") {
      const lt = getComputedStyle(p).listStyleType;
      return /^(disc|circle|square)$/.test(lt) ? "bullet" : "";
    }
    return /[0-9a-zA-Z]/.test(c) ? "number" : "bullet";
  }

  let rowStateKey = "";
  let rowStateSeq = 0;
  function syncTableRowToggles(target) {
    const tr = !readOnlyMode && target?.isConnected ? target.closest("tr") : null;
    if (!tr) {
      rowStateKey = "";
      document.querySelectorAll('[data-rb-act="tbl:headerRow"], [data-rb-act="tbl:cantSplit"]').forEach((b) => {
        b.classList.remove("is-on");
        b.setAttribute("aria-pressed", "false");
      });
      return;
    }
    const idx = resolveParaIndex(target);
    const key = `${idx}:${originalFileBytes?.byteLength || 0}`;
    if (key === rowStateKey) return;
    rowStateKey = key;
    const seq = ++rowStateSeq;
    rowProps(target).then(({ header, cantSplit }) => {
      if (seq !== rowStateSeq) return;
      document.querySelectorAll('[data-rb-act="tbl:headerRow"]').forEach((b) => { b.classList.toggle("is-on", !!header); b.setAttribute("aria-pressed", String(!!header)); });
      document.querySelectorAll('[data-rb-act="tbl:cantSplit"]').forEach((b) => { b.classList.toggle("is-on", !!cantSplit); b.setAttribute("aria-pressed", String(!!cantSplit)); });
    }).catch(() => {});
  }

  let linkCardMuted = null; // link po Ctrl/⌘+kliku — bez karty, aż kursor go opuści
  function syncState() {
    const p = activeParagraph();
    if (p) lastP = p;
    const target = p || lastP;
    if (styleSel && document.activeElement !== styleSel) {
      const key = target && typeof composeStyleKeyOf === "function" ? composeStyleKeyOf(target) : "normal";
      syncStyleGroups(key);
      // własny styl pliku spoza listy: osobna pozycja z jego nazwą (wybranie „Normalny” wtedy działa)
      let cur = /** @type {HTMLOptionElement | null} */ (styleSel.querySelector("option[data-cur]"));
      if (key.startsWith("custom:") && !styleSel.querySelector(`optgroup[data-file] option[value="${CSS.escape(key)}"]`)) {
        if (!cur) { cur = document.createElement("option"); cur.dataset.cur = "1"; styleSel.appendChild(cur); }
        cur.value = key;
        cur.textContent = typeof composeStyleDisplayName === "function" ? composeStyleDisplayName(key.slice(7)) : key.slice(7);
      } else cur?.remove();
      // ramka / tło nadane wprost (np. cytat z generatora AI): Word pokazuje „Normalny + Ramka”.
      // Osobna pozycja „<styl> + ramka” — wtedy wybranie samego stylu jest zmianą i zdejmuje ramkę.
      let plus = /** @type {HTMLOptionElement | null} */ (styleSel.querySelector("option[data-plus]"));
      const frame = target ? directFrameOf(target) : null;
      if (frame) {
        if (!plus) { plus = document.createElement("option"); plus.dataset.plus = "1"; styleSel.appendChild(plus); }
        const base = Array.from(styleSel.options).find((o) => o.value === key && o !== plus);
        plus.value = `plus:${key}`;
        plus.textContent = `${base?.textContent || key} + ${t(frame === "border" ? "styleDirectBorder" : "styleDirectShading")}`;
        styleSel.value = plus.value;
      } else {
        plus?.remove();
        styleSel.value = key;
      }
    }
    if (alignBtn) alignBtn.innerHTML = alignSvg(currentAlign());
    // wstążka Klasyczna: cztery przyciski wyrównania zamiast menu (ribbon.js, data-rb-act="align:…")
    const curAlign = currentAlign();
    /** @type {NodeListOf<HTMLElement>} */ (document.querySelectorAll('[data-rb-act^="align:"]')).forEach((b) => { const on = b.dataset.rbAct === `align:${curAlign}`; b.classList.toggle("is-on", on); b.setAttribute("aria-pressed", String(on)); });
    listBtn?.classList.toggle("is-on", !!target && isListParagraph(target) && !pop);
    const lKind = !readOnlyMode && target?.isConnected ? listKindOf(target) : "";
    document.querySelectorAll('[data-rb-act="bullets"]').forEach((b) => { const on = lKind === "bullet"; b.classList.toggle("is-on", on); b.setAttribute("aria-pressed", String(on)); });
    document.querySelectorAll('[data-rb-act="numbering"]').forEach((b) => { const on = lKind === "number"; b.classList.toggle("is-on", on); b.setAttribute("aria-pressed", String(on)); });
    // tylko gdy kursor stoi (albo ostatnio stał — fokus mógł przejść na pasek) w tabeli;
    // podczas przerysowania (target odłączony + pendingInlineCursor) zostaw stan, żeby karta Tabela nie uciekała na Główne
    if (tableBtn) {
      if (readOnlyMode) tableBtn.hidden = true;
      else if (target?.isConnected) tableBtn.hidden = !target.closest("td, th");
      else if (typeof pendingInlineCursor === "undefined" || !pendingInlineCursor) tableBtn.hidden = true;
    }
    syncTableRowToggles(target);
    const sel = window.getSelection();
    const a = !readOnlyMode && !pop && sel?.isCollapsed ? linkAtCaret() : null;
    if (a !== linkCardMuted) linkCardMuted = null;
    if (a && !linkCardMuted) showLinkCard(a); else hideLinkCard();
    const hit = !readOnlyMode && !pop && !cCardMuted ? commentAtCaret() : null;
    // margines recenzji widoczny (review-margin.js) — zamiast karty nad wierszem świeci dymek obok
    // dymek na marginesie (review-margin.js) — zamiast karty nad wierszem; aktywny ustawia margines
    if (hit && !marginHas(hit.id)) showCommentCard(hit); else hideCommentCard();
  }
  const marginHas = (id) => typeof dwbMargin !== "undefined" && dwbMargin.hasItem(`c:${id}`);

  // Lista stylów: „Style tego dokumentu” (z galerii Worda — w:qFormat — i używane w tekście) oraz
  // polecenia „Nowy styl z zaznaczenia…” i „Zaktualizuj „X” do zaznaczenia”. Grupa stylów pliku
  // budowana raz na render (nowa mapa klas stylów = nowy render).
  let styleGroupsFor = null;
  function syncStyleGroups(key) {
    /** @type {(Map<any, any> & { quick?: Set<string> }) | null} */
    const map = typeof docComposeStyleClasses !== "undefined" ? docComposeStyleClasses : null;
    const host = docCanvasEl?.querySelector(".docx-preview-host");
    if (map && (styleGroupsFor?.map !== map || styleGroupsFor?.host !== host)) {
      styleGroupsFor = { map, host };
      styleSel.querySelector("optgroup[data-file]")?.remove();
      const keys = new Map(); // klucz → nazwa
      map.forEach((k, cls) => {
        if (!k.startsWith("custom:") || keys.has(k)) return;
        if (map.quick?.has(k) || host?.getElementsByClassName(cls).length) keys.set(k, typeof composeStyleDisplayName === "function" ? composeStyleDisplayName(k.slice(7)) : k.slice(7));
      });
      if (keys.size) {
        const g = document.createElement("optgroup");
        g.dataset.file = "1";
        g.label = t("styleFileGroup");
        [...keys].sort((a, b) => a[1].localeCompare(b[1], currentLang)).forEach(([k, name]) => g.appendChild(new Option(name, k)));
        styleSel.insertBefore(g, styleSel.querySelector("optgroup[data-act]"));
      }
    }
    let act = /** @type {HTMLOptGroupElement | null} */ (styleSel.querySelector("optgroup[data-act]"));
    if (!act) {
      act = document.createElement("optgroup");
      act.dataset.act = "1";
      act.label = t("styleActGroup");
      act.append(new Option(t("styleActNew"), "act:new"), new Option("", "act:update"));
      styleSel.appendChild(act);
    }
    act.label = t("styleActGroup");
    act.querySelector('option[value="act:new"]').textContent = t("styleActNew");
    act.querySelector('option[value="act:update"]').textContent = t("styleActUpdate", { name: styleNameOf(key) });
  }

  let syncQueued = false;
  function queueSync() {
    if (syncQueued || readOnlyMode) return;
    syncQueued = true;
    requestAnimationFrame(() => { syncQueued = false; syncState(); });
  }

  // ── nowy dokument ─────────────────────────────────────────────────────────
  function openNewDialog() {
    if (!dialog) return;
    if (typeof closeMobileSidebarIfOpen === "function") closeMobileSidebarIfOpen();
    if (typeof appFrame !== "undefined") appFrame.setMenuOpen?.(false);
    if (dialog.open) return;
    if (typeof dialog.showModal === "function") dialog.showModal();
    else dialog.setAttribute("open", "");
    /** @type {HTMLElement | null} */ (dialog.querySelector(".newdoc-card"))?.focus();
  }

  async function createNew(kind) {
    if (dialog?.open) dialog.close();
    if (typeof confirmDiscardChanges === "function" && !confirmDiscardChanges()) return false;
    try {
      const ok = await ensureDocLibs(true);
      if (!ok) return false;
      const bytes = await createComposeDocx(kind, currentLang);
      const nameKey = { letter: "newDocFileLetter", note: "newDocFileNote" }[kind] || "newDocFileBlank";
      const file = new File([bytes], `${t(nameKey)}.docx`, {
        type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
      });
      const loaded = await window.ingestFile(file, { silent: true, fresh: true });
      if (!loaded) return false;
      // od razu pisanie: Edycja + kursor na początku (zużyje go syncInlineEditMode; gdy dokument
      // jest już w Edycji i setupInlineEditingAfterRender zdążył skończyć — stawiamy kursor od razu)
      pendingInlineCursor = { paraIndex: 0, offset: 0 };
      if (typeof appFrame !== "undefined") appFrame.setReadOnly(false);
      if (typeof inlineLocksPending !== "undefined" && !inlineLocksPending && typeof syncInlineEditMode === "function") syncInlineEditMode();
      toast(t("newDocCreated"), "success");
      return true;
    } catch (err) {
      log(`Nowy dokument: ${err.message || err}`, "error");
      toast(t("newDocFailed"), "error", { details: err?.message });
      return false;
    }
  }

  // ── podpięcie ─────────────────────────────────────────────────────────────
  if (bar && typeof attachOverflowFade === "function") attachOverflowFade(bar);
  if (alignBtn) alignBtn.innerHTML = alignSvg("left");

  // Przyciski nie zabierają fokusu z tekstu — przez mousedown, NIE pointerdown: w Safari/iOS
  // preventDefault na pointerdown przy dotyku kasuje kliknięcie (tap nic nie robił).
  insertBtn?.addEventListener("mousedown", (e) => e.preventDefault()); // kursor zostaje w tekście
  insertBtn?.addEventListener("click", () => openPop(insertBtn, buildInsertMenu));
  alignBtn?.addEventListener("mousedown", (e) => e.preventDefault());
  listBtn?.addEventListener("mousedown", (e) => e.preventDefault());
  listBtn?.addEventListener("click", () => openPop(listBtn, document.body.classList.contains("rb-on") ? (el) => { buildListMenu(el); trimForRibbon(el, ["[data-list-basic]"], []); } : buildListMenu));
  // Aa — zmiana wielkości liter (jak w Wordzie); pozycje pokazują efekt na sobie
  const caseBtn = document.getElementById("fmtCaseBtn");
  caseBtn?.addEventListener("mousedown", (e) => e.preventDefault());
  function buildCaseMenu(el) {
    el.classList.add("compose-pop-case");
    [["sentence", "caseSentence"], ["lower", "caseLower"], ["upper", "caseUpper"], ["title", "caseTitle"], ["toggle", "caseToggle"]].forEach(([mode, key]) => {
      popItem(el, { label: t(key), onPick: () => { if (!changeTextCase(mode)) toast(t("caseNoText"), "info"); } });
    });
  }
  caseBtn?.addEventListener("click", () => openPop(caseBtn, buildCaseMenu));
  alignBtn?.addEventListener("click", () => openPop(alignBtn, buildAlignMenu));
  spacingBtn?.addEventListener("mousedown", (e) => e.preventDefault());
  spacingBtn?.addEventListener("click", () => {
    spacingAnchor = spacingBtn;
    openPop(spacingBtn, document.body.classList.contains("rb-on") ? async (el) => { await buildSpacingMenu(el); trimForRibbon(el, ["[data-indent]", "[data-more]", "[data-pborder]", "[data-tabs]"], ["indentCap"]); } : buildSpacingMenu);
  });
  styleSel?.addEventListener("change", () => applyStyle(styleSel.value));
  colorApplyBtn?.addEventListener("mousedown", (e) => e.preventDefault());
  colorApplyBtn?.addEventListener("click", () => { closePop(); applyLastColor(); });
  colorBtn?.addEventListener("mousedown", (e) => e.preventDefault());
  colorBtn?.addEventListener("click", () => openPop(colorBtn, buildColorMenu));
  syncColorBar();
  syncHighlightBar();
  tableBtn?.addEventListener("mousedown", (e) => e.preventDefault());
  tableBtn?.addEventListener("click", () => openPop(tableBtn, buildTableMenu));

  // Obraz: klik w Edycji pokazuje kartę; klik obok / Esc / tryb Czytanie chowa.
  // Klik/stuknięcie w obraz NIE stawia kursora (obraz się zaznacza, jak w Wordzie) — na iPhonie
  // kursor wysuwał klawiaturę, która zasłaniała kartę z suwakiem. Przez mousedown, NIE pointerdown
  // (w Safari/iOS preventDefault na pointerdown kasuje kliknięcie).
  docCanvasEl?.addEventListener("mousedown", (e) => {
    const img = /** @type {Element} */ (e.target).closest?.(".docx-preview-host img");
    if (!img || readOnlyMode || !collectPreviewParagraphElements(host()).includes(anchorParaOf(img))) return;
    e.preventDefault();
    if (document.activeElement?.closest?.(".docx-edit-root")) /** @type {HTMLElement} */ (document.activeElement).blur(); // klawiatura ekranowa chowa się
  });
  docCanvasEl?.addEventListener("dragstart", (e) => {
    const img = /** @type {Element} */ (e.target).closest?.(".docx-preview-host img");
    if (img && imgCard?.img === img && !readOnlyMode) e.preventDefault();
  });
  docCanvasEl?.addEventListener("click", (e) => {
    if (swallowImgClick) { swallowImgClick = false; e.preventDefault(); e.stopPropagation(); return; }
    const img = /** @type {Element} */ (e.target).closest?.(".docx-preview-host img");
    if (!img || readOnlyMode || !collectPreviewParagraphElements(host()).includes(anchorParaOf(img))) return;
    e.preventDefault();
    showImageCard(img);
  });
  // Ctrl/⌘+klik w link w Edycji = od razu przejście (doc-links.js). Kursor zostaje, gdzie był
  // (jak w Wordzie) — inaczej stawał w linku i najpierw wyskakiwała karta linku.
  docCanvasEl?.addEventListener("mousedown", (e) => {
    if (readOnlyMode || e.button !== 0) return;
    if (!(e.ctrlKey || e.metaKey)) { linkCardMuted = null; return; } // zwykły klik w link = karta jak dotąd
    const a = /** @type {Element} */ (e.target).closest?.(".docx-editable-p a[href]");
    if (!a) return;
    e.preventDefault();
    linkCardMuted = a; // kursor stał już w tym linku — karta nie wraca, dopóki z niego nie wyjdzie
    hideLinkCard();
  });
  // Podgląd obrazu na cały ekran: dwuklik w Edycji, zwykły klik / stuknięcie w Czytaniu
  // (obraz w linku dalej działa jak link).
  docCanvasEl?.addEventListener("dblclick", (e) => {
    const img = /** @type {Element} */ (e.target).closest?.(".docx-preview-host img");
    if (!img || readOnlyMode || typeof imageViewer === "undefined") return;
    e.preventDefault();
    imageViewer.open(img);
  });
  docCanvasEl?.addEventListener("click", (e) => {
    const img = /** @type {Element} */ (e.target).closest?.(".docx-preview-host img");
    if (!img || !readOnlyMode || e.button > 0 || img.closest("a[href]") || typeof imageViewer === "undefined") return;
    const sel = window.getSelection();
    if (sel && !sel.isCollapsed && sel.toString().trim()) return; // zaznaczanie tekstu
    imageViewer.open(img);
  });
  document.addEventListener("pointerdown", (e) => {
    if (!imgCard || imgCard.el.contains(e.target) || imgCard.handles?.contains(e.target) || e.target === imgCard.img || pop?.el.contains(e.target) || /** @type {Element} */ (e.target).closest?.(".image-viewer, .toast")) return;
    hideImageCard();
  }, true);
  document.addEventListener("keydown", (e) => {
    if (e.key === "Escape" && imgCard && !pop) { e.preventDefault(); hideImageCard(); return; }
    if ((e.key === "Delete" || e.key === "Backspace") && imgCard && !pop && !/** @type {Element} */ (e.target).closest?.("input, textarea, select")) {
      e.preventDefault();
      const { index, img } = imgCard;
      hideImageCard();
      imageEdit(index, { action: "delete" }, false, img);
      return;
    }
    if (/^Arrow(Left|Right|Up|Down)$/.test(e.key) && imgCard && !pop && !e.ctrlKey && !e.metaKey && !e.altKey
      && !/** @type {Element} */ (e.target).closest?.("input, textarea, select") && isMovableImage(imgCard.img)) {
      e.preventDefault();
      e.stopPropagation();
      nudgeSelectedImage(e.key, e.shiftKey);
    }
  }, true);
  document.getElementById("readMode")?.addEventListener("change", () => { hideImageCard(); hideCommentCard(); if (tableBtn) tableBtn.hidden = true; });

  // Czytanie: klik / stuknięcie w komentowany tekst pokazuje komentarz (tylko do podglądu, jak
  // w Wordzie w trybie tylko do odczytu); klik obok albo zaznaczanie tekstu — karta znika.
  function commentAtPoint(x, y) {
    let node = null; let off = 0;
    if (document.caretRangeFromPoint) { const r = document.caretRangeFromPoint(x, y); if (r) { node = r.startContainer; off = r.startOffset; } }
    else if (document.caretPositionFromPoint) { const p = document.caretPositionFromPoint(x, y); if (p) { node = p.offsetNode; off = p.offset; } }
    if (!node) return null;
    let hit = null;
    commentRanges().forEach(({ id, range }) => {
      try { if (range.isPointInRange(node, off) && commentData.byId.get(id) && !commentData.byId.get(id).parentId) hit = { id, range }; } catch (_) { /* inny dokument */ }
    });
    return hit;
  }
  docCanvasEl?.addEventListener("click", (e) => {
    if (!readOnlyMode || e.button > 0) return;
    if (!host()?.contains(/** @type {Node} */ (e.target)) || /** @type {Element} */ (e.target).closest("a[href], sup[data-dwb-note], sup.note-mark")) { hideCommentCard(); return; }
    const sel = window.getSelection();
    if (sel && !sel.isCollapsed && sel.toString().trim()) { hideCommentCard(); return; } // zaznaczanie tekstu
    const hit = commentAtPoint(e.clientX, e.clientY);
    if (hit && !marginHas(hit.id)) showCommentCard(hit, true); else hideCommentCard();
  });
  document.addEventListener("keydown", (e) => { if (e.key === "Escape" && cCard?.ro) hideCommentCard(); });
  // klik poza dokumentem i poza kartą (pasek, panel) — karta Czytania znika
  document.addEventListener("pointerdown", (e) => { if (cCard?.ro && !cCard.el.contains(/** @type {Node} */ (e.target)) && !docCanvasEl?.contains(/** @type {Node} */ (e.target))) hideCommentCard(); }, true);

  // ── linki przy pisaniu i wklejaniu (Word: Autoformatowanie podczas pisania) ──
  // 1) Wpisany adres (http(s)://…, www.…) albo e-mail + spacja / Enter / Tab = link. Osobny krok
  //    Cofnij: Ctrl/⌘+Z zaraz potem zdejmuje sam link, tekst zostaje (jak „Cofnij automatyczne
  //    hiperłącze” w Wordzie). Kropka/przecinek na końcu zdania nie wchodzi w adres.
  // 2) Pisanie tuż za linkiem albo tuż przed nim nie przedłuża linku (jak w Wordzie) — przeglądarka
  //    dopisywała litery do <a>, więc link „rósł” o następne słowa.
  // 3) Wklejony sam adres = link; wklejony na zaznaczony tekst = ten tekst staje się linkiem
  //    (u nas dodatkowo — Word wkleiłby adres w miejsce tekstu).
  const AUTO_URL_RE = /(?:^|[\s(\[„"'«])((?:https?:\/\/|www\.)[^\s<>"„”«»]+|[\p{L}\p{N}._%+-]+@[\p{L}\p{N}.-]+\.\p{L}{2,})$/u;
  const TRAIL_PUNCT_RE = /[.,;:!?)\]}"'”»…]+$/u;
  function autoLinkHref(word) {
    if (/@/.test(word) && !/^https?:/i.test(word)) return EMAIL_RE.test(word) ? `mailto:${word}` : "";
    const href = /^www\./i.test(word) ? `https://${word}` : word;
    try { return /^https?:\/\/[^/\s.]+\.[^/\s]+/i.test(href) && new URL(href) ? href : ""; } catch (_) { return ""; }
  }
  // Tekst tuż przed kursorem w węźle tekstowym (bez znaku, który właśnie wpisano: back = 1).
  function autoLinkAtCaret(back) {
    const sel = window.getSelection();
    if (!sel?.isCollapsed || !sel.rangeCount) return null;
    const node = sel.focusNode;
    if (node?.nodeType !== 3) return null;
    const el = node.parentElement;
    if (!el || el.closest("a, [contenteditable=false], .doc-xref") || !el.closest(".docx-editable-p")) return null;
    const end = sel.focusOffset - back;
    if (end <= 0) return null;
    const m = AUTO_URL_RE.exec(/** @type {Text} */ (node).data.slice(0, end));
    if (!m) return null;
    let word = m[1];
    const parens = (word.match(/\(/g) || []).length;
    const trail = word.match(TRAIL_PUNCT_RE)?.[0] || "";
    // nawias zamykający należy do adresu, gdy adres ma otwierający (np. Wikipedia „…_(film)”)
    let cut = trail.length;
    if (parens && trail.startsWith(")")) cut = trail.length - 1;
    if (cut) word = word.slice(0, word.length - cut);
    const href = autoLinkHref(word);
    if (!href) return null;
    const start = end - m[1].length;
    return { node, start, len: word.length, href, caretAt: sel.focusOffset };
  }
  function wrapAutoLink(hit) {
    const p = hit.node.parentElement.closest(".docx-editable-p");
    asUndoStep("undoOpLink", () => {
      const urlNode = hit.node.splitText(hit.start);
      const rest = urlNode.splitText(hit.len);
      const a = document.createElement("a");
      a.className = "dwb-link";
      a.setAttribute("href", hit.href);
      a.dataset.dwbLink = hit.href;
      urlNode.replaceWith(a);
      a.appendChild(urlNode);
      const sel = window.getSelection();
      const r = document.createRange();
      r.setStart(rest, Math.max(0, Math.min(rest.length, hit.caretAt - hit.start - hit.len)));
      r.collapse(true);
      sel.removeAllRanges();
      sel.addRange(r);
    });
    if (typeof onInlineParagraphInput === "function") onInlineParagraphInput();
    try {
      if (!sessionStorage.getItem("dwbAutoLinkTold")) { sessionStorage.setItem("dwbAutoLinkTold", "1"); toast(t("linkAutoUndo"), "info"); }
    } catch (_) { /* bez pamięci sesji */ }
    return p;
  }
  // spacja (też twarda, którą wstawia Chrome na końcu wiersza) — po wpisaniu
  docCanvasEl?.addEventListener("input", (e) => {
    if (readOnlyMode || e.isComposing || e.inputType !== "insertText" || !/^[\s ]$/.test(e.data || "")) return;
    const hit = autoLinkAtCaret(1);
    if (hit) wrapAutoLink(hit);
  });
  // Enter / Tab — przed ich obsługą (podział akapitu czyta już akapit z linkiem)
  document.addEventListener("keydown", (e) => {
    if (readOnlyMode || e.isComposing || (e.key !== "Enter" && e.key !== "Tab") || e.ctrlKey || e.metaKey || e.altKey) return;
    if (!docCaretParagraph(e.target)) return;
    const hit = autoLinkAtCaret(0);
    if (hit) wrapAutoLink(hit);
  }, true);
  // wklejony adres → link (zaznaczony tekst → link z tym tekstem); wyłącznik w „Narzędziach edycji”
  const PASTE_AUTOLINK_KEY = "dwb-paste-autolink-v1";
  const pasteAutoLinkOn = () => { try { return localStorage.getItem(PASTE_AUTOLINK_KEY) !== "0"; } catch (_) { return true; } };
  const pasteAutoLinkBox = /** @type {HTMLInputElement | null} */ (document.getElementById("pasteAutoLink"));
  if (pasteAutoLinkBox) {
    pasteAutoLinkBox.checked = pasteAutoLinkOn();
    pasteAutoLinkBox.addEventListener("change", () => {
      try { localStorage.setItem(PASTE_AUTOLINK_KEY, pasteAutoLinkBox.checked ? "1" : "0"); } catch (_) {}
    });
  }
  docCanvasEl?.addEventListener("paste", (e) => {
    if (readOnlyMode || e.clipboardData?.files?.length || !pasteAutoLinkOn()) return;
    const raw = (e.clipboardData?.getData("text/plain") || "").trim();
    if (!raw || /\s/.test(raw) || raw.length > 2000) return;
    const href = autoLinkHref(raw.replace(/^mailto:/i, "")) || (/^mailto:/i.test(raw) && EMAIL_RE.test(raw.slice(7)) ? raw : "");
    if (!href || !docCaretParagraph(e.target)) return;
    const ctx = linkContext();
    if (!ctx || ctx.a) return; // w istniejącym linku — zwykłe wklejanie
    // zaznaczenie przez kilka akapitów — zwykłe wklejanie (najpierw usuwa zaznaczenie)
    const r0 = window.getSelection()?.rangeCount ? window.getSelection().getRangeAt(0) : null;
    if (r0 && (!ctx.p.contains(r0.startContainer) || !ctx.p.contains(r0.endContainer))) return;
    e.preventDefault();
    e.stopImmediatePropagation();
    const edit = { op: "link", index: ctx.index, start: ctx.start, end: ctx.end, href };
    const text = ctx.start === ctx.end ? raw.replace(/^mailto:/i, "") : ctx.text;
    if (ctx.start === ctx.end) edit.text = text;
    rememberLink(href);
    runFileEdit(edit, { paraIndex: ctx.index, offset: ctx.start + text.length });
  }, true);

  function clipboardHasText(cd) {
    if ((cd?.getData("text/plain") || "").trim()) return true;
    const html = cd?.getData("text/html") || "";
    if (!html) return false;
    const doc = new DOMParser().parseFromString(html, "text/html");
    doc.querySelectorAll("style, script, title, head").forEach((n) => n.remove());
    return !!(doc.body?.textContent || "").replace(/\u00a0/g, " ").trim();
  }
  // Wklejony obraz (zrzut ekranu, skopiowane zdjęcie) — w miejscu kursora, jak „Wstaw → Obraz”.
  docCanvasEl?.addEventListener("paste", (e) => {
    if (readOnlyMode) return;
    const file = Array.from(e.clipboardData?.files || []).find((f) => /^image\//.test(f.type));
    if (!file) return;
    // Word, Excel, strony WWW kładą do schowka obok tekstu też ZDJĘCIE zaznaczenia — wtedy wklejamy
    // tekst (z formatowaniem, paste-rich.js), jak Word. Obraz tylko, gdy w schowku nie ma tekstu
    // (zrzut ekranu, skopiowane zdjęcie, sam obraz z Worda/strony). Zgłoszenie 2026-11-17 (nagranie).
    if (clipboardHasText(e.clipboardData)) return;
    if (typeof dwbSel !== "undefined") dwbSel.collapseForInsert(); // obraz w miejsce zaznaczenia kilku akapitów
    // zaznaczony obraz (karta obrazu) — wklejony obraz go zastępuje, jak w Wordzie. Tylko gdy od
    // kliknięcia w obraz kursor się nie ruszył: karta bywa jeszcze otwarta, gdy piszesz dalej
    // (np. zaraz po wstawieniu obrazu) — wtedy wklejka idzie w miejsce kursora.
    if (imgCard?.img?.isConnected && imgCard.caret === caretKey()) {
      e.preventDefault();
      e.stopImmediatePropagation();
      replaceImageWith(imgCard.img, file, "fill");
      return;
    }
    const p = docCaretParagraph(e.target);
    if (!p) return;
    e.preventDefault();
    e.stopImmediatePropagation();
    insertImageFile(file, p);
  }, true);

  // klik obok / przewinięcie / zmiana rozmiaru — menu znika. Formularz znika tylko po kliknięciu obok: przewijanie
  // dokumentu (też jego bezwład tuż po otwarciu), obrót i klawiatura ekranowa wyrzucały wpisany tekst.
  const popIsForm = () => !!pop?.el.classList.contains("compose-pop-form");
  // treść komentarza i okienka, które same mówią, co jest zmianą (dwbState), a reszta: stan wszystkich pól
  const popState = (el) => el.querySelector(".cf-rich")?.innerHTML ?? el.dwbState?.() ?? formState(el);
  // pustego komentarza ani odsyłacza bez celu nie da się zapisać, więc nie ma o co pytać
  const popChanged = () => popIsForm() && popState(pop.el) !== pop.start && pop.el.querySelector(".cf-rich")?.textContent.trim() !== "" && !pop.el.querySelector(".xr-ok:disabled");
  const popTitle = (el) => (el.matches(".compose-pop-hf") ? t("hfSaveTitle") : el.matches(".compose-pop-comment") ? t("commentSaveTitle")
    : el.matches(".compose-pop-link:not(.compose-pop-bm)") ? t("linkSaveTitle")
      : t("dlgSaveTitle", { name: el.getAttribute("aria-label") || el.querySelector(".compose-cap").textContent }));
  guardForm({
    el: () => pop?.el, title: popTitle, changed: popChanged, close: closePop,
    // okno czcionki bez widocznego przycisku stoi przy akapicie: klik w ten tekst to już klik obok
    pass: (target) => (pop.anchor.contains(target) && !pop.anchor.matches("p") && !popChanged())
      || (target.closest?.("#fmtBold, #fmtItalic, #fmtUnderline, #fmtStrike") && activeCommentEditor()), // format tekstu komentarza
  });
  document.addEventListener("dwb:doc-replaced", () => closePop()); // wpisany tekst był dla poprzedniego dokumentu
  docViewportEl?.addEventListener("scroll", () => { if (popIsForm()) placePop(pop.el, pop.anchor); else closePop(); placeLinkCard(); placeImageCard(); placeCommentCard(); }, { passive: true });
  // zoom dokumentu (przyciski, suwak, dwa palce): karta i edytor komentarza w tej samej skali
  docCanvasEl?.addEventListener("dwb-zoom", () => {
    if (pop?.el.classList.contains("compose-pop-comment")) pop.el.style.setProperty("--cc-z", String(commentZoom()));
    placeCommentCard();
    placeImageCard();
  });
  // Edycja: klik w nagłówek / stopkę strony w podglądzie = okienko nagłówka i stopki (jak dwuklik w Wordzie)
  docCanvasEl?.addEventListener("click", (e) => {
    if (readOnlyMode || !/** @type {Element} */ (e.target).closest?.(".docx-preview-host section.docx > header, .docx-preview-host section.docx > footer")) return;
    if (/** @type {Element} */ (e.target).closest("a")) return;
    // sekcja i rodzaj (pierwsza / parzysta strona) klikniętego nagłówka, nie ta z kursorem
    openHeaderFooterForm({ type: /** @type {HTMLElement} */ (/** @type {Element} */ (e.target).closest("header, footer")).dataset.dwbHf || "default", at: /** @type {Element} */ (e.target).closest("section.docx").querySelector(":scope > article p[data-para-index]"), footer: !!/** @type {Element} */ (e.target).closest("footer"), field: dwbFields.fieldAtPoint(/** @type {Element} */ (e.target).closest("p"), e.clientX, e.clientY)?.token });
  });

  // Ctrl/⌘+Alt+M = komentarz (jak w Wordzie; po e.code — Alt na Macu zmienia znak)
  document.addEventListener("keydown", (e) => {
    if (!(e.ctrlKey || e.metaKey) || !e.altKey || e.shiftKey || e.code !== "KeyM") return;
    if (readOnlyMode || !originalFileBytes || (!docCaretParagraph(e.target) && !lastDocCaret)) return;
    e.preventDefault();
    e.stopPropagation();
    openCommentForm(insertBtn);
  }, true);
  // przewinięcie rzędu paska / wstążki: okienko jedzie za swoim przyciskiem; znika, gdy przycisk schowa się
  // pod krawędzią (formularz zostaje zawsze; przy komentarzu B / I / U są w tym rzędzie)
  const onToolbarScroll = (scroller) => () => {
    if (!pop) return;
    const a = pop.anchor.getBoundingClientRect();
    const b = scroller.getBoundingClientRect();
    const visible = scroller.contains(pop.anchor) && a.width > 0 ? a.right > b.left + 4 && a.left < b.right - 4 : true;
    if (visible || popIsForm()) placePop(pop.el, pop.anchor); else closePop();
  };
  bar?.addEventListener("scroll", onToolbarScroll(bar), { passive: true });
  const rbCmdSc = document.querySelector('#ribbon [data-strip="cmds"] .rb-sc');
  rbCmdSc?.addEventListener("scroll", onToolbarScroll(rbCmdSc), { passive: true });
  window.addEventListener("resize", () => { if (popIsForm()) placePop(pop.el, pop.anchor); else closePop(); });
  // klawiatura ekranowa wysuwa się / chowa: okienko i karty liczą miejsce od nowa (karta ułożona
  // przy klawiaturze była ściśnięta do jednej linijki i taka zostawała)
  const onPopViewportChange = () => {
    if (pop) {
      placePop(pop.el, pop.anchor);
      const a = document.activeElement;
      if (a instanceof Element && pop.el.contains(a) && a.matches("input, textarea, select, [contenteditable]")) {
        a.scrollIntoView?.({ block: "nearest" });
      }
    }
    placeCommentCard();
    placeLinkCard();
    placeImageCard();
  };
  window.visualViewport?.addEventListener("resize", onPopViewportChange);
  window.visualViewport?.addEventListener("scroll", onPopViewportChange);

  // Ctrl/⌘+Alt+F / D = przypis dolny / końcowy (jak w Wordzie) — w Edycji z kursorem w tekście;
  // poza tekstem Ctrl/⌘+Alt+F dalej włącza tryb skupienia (keyboard.js)
  document.addEventListener("keydown", (e) => {
    if (!(e.ctrlKey || e.metaKey) || !e.altKey || e.shiftKey || (e.code !== "KeyF" && e.code !== "KeyD")) return;
    if (readOnlyMode || !originalFileBytes || !docCaretParagraph(e.target)) return;
    e.preventDefault();
    e.stopPropagation();
    insertNote(e.code === "KeyF" ? "footnote" : "endnote");
  }, true);

  // Ctrl/⌘+K = link (jak w Wordzie), gdy kursor stoi w akapicie i paleta poleceń jest zamknięta
  document.addEventListener("keydown", (e) => {
    if (!(e.ctrlKey || e.metaKey) || e.altKey || e.shiftKey || e.code !== "KeyK") return;
    if (document.querySelector(".cp-backdrop:not([hidden])")) return;
    if (readOnlyMode || !originalFileBytes) return;
    if (!docCaretParagraph(e.target)) return;
    e.preventDefault();
    e.stopPropagation();
    openLinkForm(insertBtn);
  }, true);

  // Ctrl/⌘+Shift+F5 = Zakładka (jak w Wordzie)
  document.addEventListener("keydown", (e) => {
    if (!(e.ctrlKey || e.metaKey) || !e.shiftKey || e.altKey || e.key !== "F5") return;
    if (readOnlyMode || !originalFileBytes) return;
    if (!docCaretParagraph(e.target) && !lastDocCaret) return;
    e.preventDefault();
    e.stopPropagation();
    openBookmarkForm(insertBtn);
  }, true);

  // Ctrl/⌘+Enter w tekście = podział strony (jak w Wordzie). Przed obsługą Entera w akapicie.
  document.addEventListener("keydown", (e) => {
    if (e.key !== "Enter" || !(e.ctrlKey || e.metaKey) || e.altKey || e.shiftKey || e.isComposing) return;
    if (readOnlyMode || !docCaretParagraph(e.target)) return;
    e.preventDefault();
    e.stopPropagation();
    insertPageBreak();
  }, true);

  // pisanie chowa kartę komentarza; wraca przy ruchu kursora, który NIE jest skutkiem pisania
  // (zmiana zaznaczenia > 150 ms po ostatnim wpisanym znaku: klik, strzałki, kursor po operacji)
  let lastInputAt = 0;
  docCanvasEl?.addEventListener("beforeinput", () => { cCardMuted = true; lastInputAt = performance.now(); hideCommentCard(); }, true);
  docCanvasEl?.addEventListener("input", () => { lastInputAt = performance.now(); }, true);
  const unmute = () => { cCardMuted = false; lastInputAt = 0; };
  docCanvasEl?.addEventListener("pointerdown", unmute, true);
  docCanvasEl?.addEventListener("keydown", (e) => { if (/^(Arrow|Home|End|Page)/.test(e.key)) unmute(); }, true);
  document.addEventListener("selectionchange", () => {
    if (cCardMuted && performance.now() - lastInputAt > 150) cCardMuted = false;
    queueSync();
  });

  dialog?.addEventListener("click", (e) => {
    const card = /** @type {HTMLElement | null} */ (/** @type {Element} */ (e.target).closest(".newdoc-card"));
    if (card) { createNew(card.dataset.template); return; }
    if (e.target === dialog) dialog.close(); // klik w tło
  });
  // menu ⋯ → Marginesy i układ strony (po zamknięciu menu, z kotwicą „＋ Wstaw” na pasku)
  document.getElementById("pageSetupMenuItem")?.addEventListener("click", () => setTimeout(() => openPageSetup(), 60));
  // „Układ” na pasku Edycji (jak karta Układ w Wordzie): marginesy, orientacja, rozmiar, wyrównanie w pionie
  layoutBtn?.addEventListener("mousedown", (e) => e.preventDefault()); // kursor zostaje w tekście
  layoutBtn?.addEventListener("click", () => { if (pop?.anchor === layoutBtn) closePop(); else openPageSetup(layoutBtn); });
  ["emptyNewBtn", "newDocBtn", "newDocMenuItem"].forEach((id) => {
    document.getElementById(id)?.addEventListener("click", openNewDialog);
  });

  // wstążka (ribbon.js): te same okienka co w menu „Wstaw”, zaczepione przy przycisku karty
  const openTablePicker = (anchor) => openPop(anchor, buildTablePicker);
  const openSymbolPicker = (anchor) => openPop(anchor, buildSymbolPicker);
  const insertToday = () => insertText(todayText());
  const openPageSetupPart = (anchor, part) => openPageSetup(anchor, null, part);
  // wstążka: jedna funkcja w jednym miejscu — z menu znika to, co ma własny przycisk na karcie
  function trimForRibbon(el, sels, capKeys) {
    sels.forEach((sel) => el.querySelectorAll(sel).forEach((n) => n.remove()));
    const caps = capKeys.map((k) => t(k));
    el.querySelectorAll(".compose-cap").forEach((c) => { if (caps.includes(c.textContent)) c.remove(); });
  }
  async function openLayoutForm(anchor) {
    const ctx = await layoutAtCaret();
    if (!ctx) return;
    spacingAnchor = anchor;
    openPop(anchor, (form) => buildLayoutForm(form, ctx));
  }
  async function openParaBorderForm(anchor) {
    const ctx = await layoutAtCaret();
    if (!ctx) return;
    spacingAnchor = anchor;
    openPop(anchor, (form) => buildParaBorderForm(form, ctx));
  }
  // karta Tabela na wstążce: jedna część menu tabeli (te same pozycje i obsługa); dropKeys = pozycje,
  // które mają na karcie własny przycisk (bez dubli)
  function openTablePart(anchor, capKeys, dropKeys = []) {
    openPop(anchor, async (el) => {
      await buildTableMenu(el);
      const caps = capKeys.map((k) => t(k));
      const drop = dropKeys.map((k) => t(k));
      let keep = false;
      Array.from(el.children).forEach((c) => {
        if (c.classList.contains("compose-cap")) keep = caps.includes(c.textContent);
        if (!keep || drop.includes(c.querySelector?.(".compose-item-label")?.textContent)) c.remove();
      });
    });
  }
  const openFormFieldMenu = (anchor) => openPop(anchor, (el) => { el.classList.add("compose-pop-insert"); buildInsertMoreGroups(el); });
  async function openTabsForm(anchor) {
    const ctx = await layoutAtCaret();
    if (!ctx) return;
    const serial = dwbDocSerial;
    const stops = await composeTabsFromBytes(originalFileBytes, ctx.indices[0]).catch(() => []);
    if (docMoved(serial)) return;
    spacingAnchor = anchor;
    openPop(anchor, (form) => buildTabsForm(form, ctx, stops));
  }
  async function stepIndentAtCaret(dir) {
    const ctx = await layoutAtCaret();
    if (ctx) await stepIndent(ctx, dir);
  }
  // proste menu przy przycisku wstążki: [{ label, desc, kbd, icon, checked, onPick }]
  function openMenu(anchor, items) {
    openPop(anchor, (el) => {
      el.classList.add("compose-pop-insert");
      items.forEach((it) => {
        if (it.cap) { popCap(el, it.cap); return; } // nagłówek sekcji menu
        const b = popItem(el, it);
        if (typeof it.checked === "boolean") { b.setAttribute("role", "menuitemradio"); b.setAttribute("aria-checked", String(it.checked)); b.classList.toggle("is-current", it.checked); }
      });
    });
  }

  // menu przycisku paska formatowania otwarte przy INNYM przycisku (rząd poleceń telefonu, phone-bar.js)
  function openMenuFor(id, anchor) {
    const build = { fmtCaseBtn: buildCaseMenu, fmtAlignBtn: buildAlignMenu, fmtColorBtn: buildColorMenu, fmtHighlightBtn: buildHighlightMenu, fmtListBtn: buildListMenu, fmtSpacingBtn: buildSpacingMenu }[id];
    if (!build) return;
    if (id === "fmtSpacingBtn") spacingAnchor = anchor;
    openPop(anchor, build);
  }

  return { commentZoom, attachMoreBelow, openMenuFor, alignSvg: (k) => alignSvg(k), openColorMenu: (anchor) => openPop(anchor, buildColorMenu), openHighlightMenu: (anchor) => openPop(anchor, buildHighlightMenu), applyLastColor, toggleHighlight, syncHighlightBar, lastColor, lastHighlight, openTablePicker, openTableSizeForm, openSymbolPicker, openMathForm, openXrefForm, openParaBorderForm, openNotesNumberingForm, openFormFieldDialog, pickImage, insertToday, openPageSetupPart, openTabsForm, openLayoutForm, openFormFieldMenu, openTablePart, stepIndentAtCaret, openMenu, openFontForm, commentAction, commentById, showCommentById, commentRanges, richRunEl: (r) => richRunEl(r), openPageSetup, insertNote, openHeaderFooterForm, fixPreviewPageNumbers, pageNumberSelector, pageNumberText, stampPageNumbers, openImageAlt, openCommentForm, paintCommentHighlights, loadComments, applyColor, insertTable, tableAction, tableTab, insertImageFile, imageEdit, showImageCard, hideImageCard, flushImageNudge, insertToc, insertFormField, applyList, changeListLevel, endListAt, clearIndentAt, hasTextRule, clearRuleAt, plainStyleAt, isBoxParagraph, openLinkForm, openBookmarkForm, removeLink, hideLinkCard, openNewDialog, createNew, applyStyle, applyAlign, insertPageBreak, insertColumnBreak, insertHrule, insertText, syncState };
})();
