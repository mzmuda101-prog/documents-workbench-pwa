// Core runtime: DOM refs, shared state, and base UI helpers.

// Pamięć przeglądarki zablokowana (Safari „Blokuj wszystkie pliki cookie”, część trybów
// prywatnych): samo sięgnięcie po localStorage rzuca SecurityError, a odczyt ustawień
// (język, motyw…) na starcie modułów wywracał cały interfejs. Wtedy podstawiamy pamięć
// tylko na czas sesji (ustawienia nie przetrwają zamknięcia, ale aplikacja działa).
(() => {
  let ok = false;
  try { window.localStorage.getItem("__wb_probe__"); ok = true; } catch (_) {}
  if (!ok) {
    const mem = new Map();
    const shim = {
      getItem: (k) => (mem.has(String(k)) ? mem.get(String(k)) : null),
      setItem: (k, v) => { mem.set(String(k), String(v)); },
      removeItem: (k) => { mem.delete(String(k)); },
      clear: () => mem.clear(),
      key: (i) => Array.from(mem.keys())[i] ?? null,
      get length() { return mem.size; },
    };
    try { Object.defineProperty(window, "localStorage", { value: shim, configurable: true }); } catch (_) {}
  }
})();

const APP_BUILD_VERSION = "v1.02.38";

const IS_LOW_POWER = (() => {
  try {
    const cores = navigator.hardwareConcurrency || 8;
    const mem = navigator.deviceMemory || 8;
    const coarse = !!(window.matchMedia && window.matchMedia("(pointer: coarse)").matches);
    return cores <= 4 || mem <= 4 || (coarse && cores <= 6);
  } catch (_) {
    return false;
  }
})();
document.documentElement.classList.toggle("low-power", IS_LOW_POWER);

const rootEl = document.documentElement;
const appShellEl = document.querySelector(".app");
const logEl = document.getElementById("log");
const statusEl = /** @type {HTMLElement} */ (document.getElementById("status"));
const docViewportEl = /** @type {HTMLElement} */ (document.getElementById("docViewport")); // na stałe w index.html
const docCanvasEl = /** @type {HTMLElement} */ (document.getElementById("docCanvas")); // na stałe w index.html
const emptyStateEl = /** @type {HTMLElement} */ (document.getElementById("emptyState"));
const emptyTitleEl = /** @type {HTMLElement} */ (document.getElementById("emptyTitle"));
const emptySubEl = /** @type {HTMLElement} */ (document.getElementById("emptySub"));
const DEFAULT_EMPTY_TITLE = emptyTitleEl?.textContent || "";
const DEFAULT_EMPTY_SUB = emptySubEl?.textContent || "";
const docPanelEl = /** @type {HTMLElement | null} */ (document.querySelector(".doc-panel"));

const fileInput = /** @type {HTMLInputElement | null} */ (document.getElementById("fileInput"));
const dropZone = document.getElementById("dropZone");
const fileNameEl = document.getElementById("fileName");
const fileNameTextEl = document.getElementById("fileNameText");
const loadBtn = document.getElementById("loadBtn");
const loadSampleBtn = document.getElementById("loadSampleBtn");
const saveBtn = /** @type {HTMLButtonElement | null} */ (document.getElementById("saveBtn"));
const saveAsBtn = /** @type {HTMLButtonElement | null} */ (document.getElementById("saveAsBtn"));

const searchQueryEl = /** @type {HTMLInputElement | null} */ (document.getElementById("searchQuery"));
const searchScopeEl = /** @type {HTMLSelectElement | null} */ (document.getElementById("searchScope"));
const searchHighlightBtn = document.getElementById("searchHighlightBtn");
const searchCountEl = document.getElementById("searchCount");

const structureSummaryEl = document.getElementById("structureSummary");

const editOpEl = /** @type {HTMLSelectElement | null} */ (document.getElementById("editOp"));
const editFindEl = /** @type {HTMLInputElement | null} */ (document.getElementById("editFind"));
const editReplaceEl = /** @type {HTMLInputElement | null} */ (document.getElementById("editReplace"));
const editRegexEl = /** @type {HTMLInputElement | null} */ (document.getElementById("editRegex"));
const editScopeEl = /** @type {HTMLSelectElement | null} */ (document.getElementById("editScope"));
const editReplaceFieldsEl = document.getElementById("editReplaceFields");
const editCaseFieldsEl = document.getElementById("editCaseFields");
const editCaseModeEl = /** @type {HTMLSelectElement | null} */ (document.getElementById("editCaseMode"));
const editTrimFieldsEl = document.getElementById("editTrimFields");
const editTrimModeEl = /** @type {HTMLSelectElement | null} */ (document.getElementById("editTrimMode"));
const editAffixFieldsEl = document.getElementById("editAffixFields");
const editPrefixEl = /** @type {HTMLInputElement | null} */ (document.getElementById("editPrefix"));
const editSuffixEl = /** @type {HTMLInputElement | null} */ (document.getElementById("editSuffix"));
const applyEditToolBtnEl = document.getElementById("applyEditToolBtn");

const panelToggle = document.getElementById("panelToggle");
const panelHandle = document.getElementById("panelHandle");
const sidebarScrim = document.getElementById("sidebarScrim");
const themeToggle = document.getElementById("themeToggle");
const brandRefresh = document.getElementById("brandRefresh");
const closeDocBtn = document.getElementById("closeDocBtn");
const appUpdateBtn = /** @type {HTMLButtonElement | null} */ (document.getElementById("appUpdateBtn"));
const networkBadge = document.getElementById("networkBadge");
const loadingOverlayEl = /** @type {HTMLElement} */ (document.getElementById("loadingOverlay")); // na stałe w index.html
const loadingTextEl = /** @type {HTMLElement} */ (document.getElementById("loadingText"));
const toastContainerEl = document.getElementById("toastContainer");
const zoomLevelEl = /** @type {HTMLInputElement | null} */ (document.getElementById("zoomLevel"));
const zoomValueEl = document.getElementById("zoomValue");
const readModeEl = /** @type {HTMLInputElement | null} */ (document.getElementById("readMode"));

const THEME_KEY = "documents-workbench-theme";
const LANG_KEY = "documents-workbench-lang";
const INTRO_PLAYED_KEY = "introPlayed";
const INTRO_AT_KEY = "dwb-intro-at"; // kiedy ostatnio zagrało (czyta theme-boot.js)

let currentFileName = "";
let currentFileType = "";
/** @type {Uint8Array<ArrayBuffer> | null} */
let originalFileBytes = null;
let pendingDocEdits = [];
/** @type {any} */
let fileHandle = null;
// Dokument, którego nie ma jeszcze na dysku (nowy, z PDF-a/zdjęcia, wynik porównania) — „Zapisz
// jako” proponuje samą nazwę, bez „_edited” (to tylko ochrona oryginału przy edycji pliku z dysku).
let currentFileFresh = false;
// treść wyjęta z pliku z hasłem (PDF po konwersji): dokument nie ma już hasła, więc nie wraca sam po zamknięciu aplikacji
let currentFileFromLocked = false;
// Odcisk oryginału na dysku z chwili otwarcia albo ostatniego zapisu (tylko gdy jest uchwyt).
// unsure = nie wiadomo, czy plik od tego czasu się nie zmienił: „Zapisz” sprawdzi to przed nadpisaniem.
/** @type {{ size: number, lastModified: number, unsure?: boolean } | null} */
let currentFileStamp = null;
/** @param {File} f */
const diskStamp = (f) => ({ size: f.size, lastModified: f.lastModified });
/** @param {{ size: number, lastModified: number } | null | undefined} a @param {{ size: number, lastModified: number } | null | undefined} b */
const sameDisk = (a, b) => !!a && !!b && a.size === b.size && a.lastModified === b.lastModified;

// Czyje jest okno albo szkic: blokada trzymana, dopóki okno istnieje. Uśpiona karta nie odpowie na BroadcastChannel,
// ale blokadę dalej ma, a system zwalnia ją dopiero, gdy okno naprawdę zniknie. waitMs = ile czekać na okno, które się zamyka.
// null = ma ją kto inny. Bez navigator.locks (stare Safari) wynik nic nie mówi i pyta się jak dawniej przez kanał.
/** @param {string} name @param {number} [waitMs] @returns {Promise<(() => void) | null>} */
function dwbClaim(name, waitMs = 0) {
  if (!navigator.locks) return Promise.resolve(() => {});
  return new Promise((resolve) => {
    const stop = new AbortController();
    const timer = waitMs ? setTimeout(() => stop.abort(), waitMs) : 0;
    navigator.locks.request(name, waitMs ? { signal: stop.signal } : { ifAvailable: true }, (lock) => {
      clearTimeout(timer);
      if (!lock) { resolve(null); return undefined; }
      return new Promise((/** @type {(v?: undefined) => void} */ release) => resolve(() => release()));
    }).catch((e) => resolve(e?.name === "AbortError" ? null : () => {}));
  });
}
/** Końcówki nazw zajętych blokad; null = przeglądarka ich nie zna. @param {string} prefix @returns {Promise<Set<string> | null>} */
async function dwbHeld(prefix) {
  try {
    const { held = [] } = await navigator.locks.query();
    return new Set(held.map((l) => l.name || "").filter((n) => n.startsWith(prefix)).map((n) => n.slice(prefix.length)));
  } catch (_) { return null; }
}
let hasUnsavedChanges = false;
/** @type {Record<string, any> | null} */
let documentStructure = null;
let searchMatches = [];
let activeSearchIndex = -1;
let readOnlyMode = true;

function log(msg, type = "info") {
  if (!logEl) return;
  const line = document.createElement("div");
  line.className = `log-line log-${type}`;
  const locale = typeof currentLang !== "undefined" ? I18N[currentLang].locale : "pl-PL";
  line.textContent = `${new Date().toLocaleTimeString(locale)} ${msg}`;
  logEl.prepend(line);
}

// ── dymki: toast(message, type, opts) — wspólny kontrakt UX Sheet + Docs (2026-11-07) ──────────
// type: info | success | warning | error. info/success 2,8 s, warning/error 5 s (dłuższy tekst — dłużej).
// opts.action + opts.onAction → przycisk w dymku (np. „Cofnij”); taki dymek wisi ≥ 5 s.
// opts.details → szczegóły (np. treść błędu), widoczne po rozwinięciu. ✕ zawsze; przy samym info/success na dotyku
// schowany (palcem dymek się wyrzuca). Stos, gest, rozwijanie i zegar: app/toast-stack.js (wspólny z Sheet). Kolejne info/success tuż po sobie (np. trzy
// „Cofnięto…” pod rząd) PODMIENIAJĄ treść poprzedniego zamiast się piętrzyć — na telefonie stos
// dymków u góry zasłaniał pasek (audyt D2; wzór: Sheet app/core.js). Ostrzeżenia i błędy zostają
// osobno — każde niesie inną informację; tak samo dymek z opts.own (nie podmienia i nie jest podmieniany). Najechanie myszą wstrzymuje znikanie.
const TOAST_MERGE_TYPES = new Set(["success", "info"]);
const TOAST_MERGE_MS = 2000;
/** @type {{ el: any, label: HTMLElement, type: string, at: number } | null} */
let _lastMergeToast = null; // { el, label, type, at }

const TOAST_MS = { info: 2800, success: 2800, warning: 5000, error: 5000 };
const TOAST_ACTION_MS = 6000;
const TOAST_MAX_MS = 20000;

// Czas zależy od długości tekstu; ta sama zasada w Sheet i Documents Workbench.
function toastDuration(type, msg, opts, hasAction) {
  if (opts && Number(opts.duration) > 0) return Math.min(TOAST_MAX_MS, Number(opts.duration));
  const base = Math.max(TOAST_MS[type] || TOAST_MS.info, hasAction ? TOAST_ACTION_MS : 0);
  return Math.min(TOAST_MAX_MS, base + Math.max(0, String(msg ?? "").length - 70) * 35);
}

function toast(msg, type = "info", opts = {}) {
  const hasAction = !!(opts && opts.action && typeof opts.onAction === "function");
  const last = _lastMergeToast;
  if (!hasAction && !opts.own && TOAST_MERGE_TYPES.has(type) && last && last.type === type && !last.el._t.open && last.el.isConnected
    && !last.el.classList.contains("out") && performance.now() - last.at < TOAST_MERGE_MS) {
    last.label.textContent = msg;
    last.at = performance.now();
    toastTouched(last.el, toastDuration(type, msg, opts, false), opts.details);
    return last.el;
  }
  const toastEl = document.createElement("div");
  toastEl.className = `toast ${type}`;
  // błąd i ostrzeżenie — od razu (alert); reszta grzecznie w kolejce czytnika ekranu
  toastEl.setAttribute("role", type === "error" || type === "warning" ? "alert" : "status");
  const icon = document.createElement("div");
  icon.className = "toast-icon";
  icon.setAttribute("aria-hidden", "true");
  icon.textContent = type === "success" ? "✓" : type === "error" ? "!" : type === "warning" ? "!" : "i";
  const label = document.createElement("div");
  label.className = "toast-msg";
  label.textContent = msg;
  const body = document.createElement("div");
  body.className = "toast-body";
  body.append(label);
  toastEl.append(icon, body);
  if (hasAction) {
    const act = document.createElement("button");
    act.type = "button";
    act.className = "toast-action";
    act.textContent = opts.action;
    act.addEventListener("click", (e) => {
      e.stopPropagation();
      toastClose(toastEl);
      opts.onAction();
    }, { once: true });
    toastEl.append(act);
    toastEl.classList.add("has-action");
  }
  toastAdd(toastEl, toastDuration(type, msg, opts, hasAction), { details: opts.details, plain: !hasAction && TOAST_MERGE_TYPES.has(type) });
  _lastMergeToast = !hasAction && !opts.own && TOAST_MERGE_TYPES.has(type) ? { el: toastEl, label, type, at: performance.now() } : null;
  return toastEl;
}

// Operacja z jednym krokiem Cofnij (Zamień wszystkie, Akceptuj wszystkie, Wypełnij pola…): bez
// pytania przed — dymek z „Cofnij” po (kontrakt UX §3). „Cofnij” cofa tylko TĘ operację: gdy
// od tamtej pory doszedł inny krok, nie cofamy cudzego, tylko mówimy, gdzie jest Cofnij.
function toastUndoable(msg, type = "success") {
  const mark = typeof dwbUndo !== "undefined" && dwbUndo.top ? dwbUndo.top() : null;
  if (!mark) return toast(msg, type);
  return toast(msg, type, {
    action: t("undoAction"),
    onAction: () => {
      if (dwbUndo.top() === mark) dwbUndo.undo();
      else toast(t("undoStale"), "info");
    },
  });
}

// ── własne okna zamiast confirm() / prompt() (kontrakt UX §3) ─────────────────────────────────
// appDialog({ title, message, actions: [{ label, value, kind }], input }) → Promise<value | null>
//   kind: primary | danger | secondary; Esc / tło / ✕ = null (Anuluj).
//   Z polem (input: { value, placeholder, label }) — wynik to wpisany tekst (albo null).
//   input.type "password" — zakryte pole z „Pokaż hasło”. check(tekst) → komunikat albo "": z komunikatem okno zostaje.
// Fokus: TYLKO przy obsłudze klawiaturą trafia do pola albo na bezpieczną akcję (na iPhonie fokus
// w polu wysunąłby klawiaturę); Tab krąży w oknie; po zamknięciu fokus wraca, skąd przyszedł.
let lastInputModality = "pointer";
document.addEventListener("keydown", (e) => {
  if (!["Shift", "Control", "Alt", "Meta"].includes(e.key)) {
    lastInputModality = "keyboard";
    document.documentElement.classList.add("kbd-focus");
  }
}, true);
document.addEventListener("pointerdown", () => {
  lastInputModality = "pointer";
  document.documentElement.classList.remove("kbd-focus");
}, true);

const appDialogQueue = [];
let appDialogBusy = false;

function appDialog(opts = {}) {
  // Testy (scripts/*-playwright.js) dawniej zatwierdzały systemowe confirm()/prompt() przez
  // page.on("dialog") — window.__dwbAutoDialog daje to samo dla własnych okien: „accept” = pierwsza
  // główna akcja (z wartością pola), „dismiss” = Anuluj. Użytkownik nigdy tego nie ustawia.
  const auto = typeof window !== "undefined" && window.__dwbAutoDialog;
  // test może zbierać treść pytań po stronie Node (page.exposeFunction) — jak dawniej page.on("dialog")
  if (auto) { try { window.__dwbDialogSeen?.(`${opts.title ? `${opts.title} ` : ""}${opts.message || ""}`.trim()); } catch (_) { /* test bez zbierania */ } }
  // funkcja = odpowiedź testu na konkretne okno (jak dawne podmienione window.confirm(msg)):
  // true → główna akcja, false/null → Anuluj, inna wartość → ta wartość
  const checked = async (v) => (v != null && opts.check && (await opts.check(v)) ? null : v);
  if (typeof auto === "function") {
    const ans = auto({ title: opts.title || "", message: opts.message || "", actions: opts.actions || null, input: !!opts.input });
    if (ans === true) {
      const acts = opts.actions || [{ value: true, kind: "primary" }];
      const main = acts.find((x) => x.value === "discard") || acts.find((x) => x.kind === "primary" || x.kind === "danger") || acts[0];
      return checked(opts.input ? (opts.input.value ?? "") : main.value);
    }
    return checked(ans === false ? null : ans);
  }
  if (auto === "accept" || auto === "dismiss") {
    if (auto === "dismiss") return Promise.resolve(null);
    const acts = opts.actions || [{ value: true, kind: "primary" }];
    // niezapisana praca: dawne systemowe „OK” znaczyło „kontynuuj bez zapisywania” = Nie zapisuj
    const main = acts.find((x) => x.value === "discard") || acts.find((x) => x.kind === "primary") || acts[0];
    return checked(opts.input ? (opts.input.value ?? "") : main.value);
  }
  return new Promise((resolve) => {
    if (opts.nested) { showAppDialog({ opts, resolve }); return; } // pytanie nad otwartym oknem nie czeka, aż ono się zamknie
    appDialogQueue.push({ opts, resolve });
    if (!appDialogBusy) runNextAppDialog();
  });
}

function runNextAppDialog() {
  const job = appDialogQueue.shift();
  if (!job) { appDialogBusy = false; return; }
  appDialogBusy = true;
  showAppDialog(job);
}

function showAppDialog({ opts, resolve }) {
  const returnTo = document.activeElement;
  const keyboard = lastInputModality === "keyboard";
  const dlg = document.createElement("dialog");
  dlg.className = "app-dialog";
  if (opts.docBound) dlg.dataset.docBound = "1"; // odpowiedź dotyczy tego dokumentu — documentReplaced
  dlg.setAttribute("aria-modal", "true");
  const titleId = `appDlgT${Date.now().toString(36)}`;
  const box = document.createElement("form");
  box.method = "dialog";
  box.className = "app-dialog-inner";
  if (opts.title) {
    const h = document.createElement("h2");
    h.id = titleId;
    h.className = "app-dialog-title";
    h.textContent = opts.title;
    box.append(h);
    dlg.setAttribute("aria-labelledby", titleId);
  }
  if (opts.message) {
    const p = document.createElement("p");
    p.className = "app-dialog-msg";
    p.textContent = opts.message;
    box.append(p);
  }
  if (opts.body) box.append(opts.body); // gotowa treść (np. lista w „Co nowego”)
  /** @type {HTMLInputElement | null} */
  let inputEl = null;
  const secret = opts.input?.type === "password";
  const problem = document.createElement("p"); // odpowiedź opts.check pod polem
  if (opts.input) {
    const lab = document.createElement("label");
    lab.className = `field app-dialog-field${secret ? " is-secret" : ""}`;
    if (opts.input.label) {
      const s = document.createElement("span");
      s.textContent = opts.input.label;
      lab.append(s);
    }
    const field = inputEl = document.createElement("input");
    field.type = secret ? "password" : "text";
    field.autocomplete = "off";
    field.enterKeyHint = secret ? "go" : "done";
    field.value = opts.input.value || "";
    if (opts.input.placeholder) field.placeholder = opts.input.placeholder;
    if (!opts.input.label && opts.title) field.setAttribute("aria-labelledby", titleId);
    lab.append(field);
    box.append(lab);
    if (opts.check) {
      problem.className = "app-dialog-problem";
      problem.id = `${titleId}P`;
      problem.setAttribute("role", "alert");
      field.setAttribute("aria-describedby", problem.id);
      box.append(problem);
    }
    if (secret) {
      Object.assign(field, { autocapitalize: "none", spellcheck: false });
      field.setAttribute("autocorrect", "off");
      const show = document.createElement("label");
      show.className = "app-dialog-show";
      const tick = document.createElement("input");
      tick.type = "checkbox";
      tick.addEventListener("change", () => { field.type = tick.checked ? "text" : "password"; });
      show.append(tick, t("passShow"));
      box.append(show);
    }
  }
  const actions = Array.isArray(opts.actions) && opts.actions.length ? opts.actions
    : [{ label: t("dlgOk"), value: true, kind: "primary" }, { label: t("dlgCancel"), value: null, kind: "secondary" }];
  const row = document.createElement("div");
  row.className = "app-dialog-actions";
  if (actions.length > 2) row.classList.add("is-three");
  // Klawiatura ekranowa zakrywa dół okna razem z przyciskami: okno hasła staje na górze widocznej części ekranu
  const fitAboveKeyboard = () => {
    const vv = window.visualViewport;
    const covered = !!vv && (vv.scale || 1) < 1.05 && document.documentElement.clientHeight - vv.height > 120;
    dlg.classList.toggle("is-above-kb", covered);
    if (!covered) return;
    dlg.style.setProperty("--kb-top", `${vv.offsetTop}px`);
    dlg.style.setProperty("--kb-room", `${vv.height}px`);
  };
  const vvEvents = secret && window.visualViewport ? { target: window.visualViewport, types: ["resize", "scroll"] } : null;
  vvEvents?.types.forEach((type) => vvEvents.target.addEventListener(type, fitAboveKeyboard));
  let done = false;
  const finish = (value) => {
    if (done) return;
    done = true;
    vvEvents?.types.forEach((type) => vvEvents.target.removeEventListener(type, fitAboveKeyboard));
    if (secret && inputEl) inputEl.value = "";
    document.removeEventListener("keydown", trapTab, true);
    try { dlg.close(); } catch (_) {}
    dlg.remove();
    // fokus wraca tylko przy klawiaturze (na dotyku powrót do akapitu wysunąłby klawiaturę bez potrzeby)
    if (lastInputModality === "keyboard" && returnTo?.isConnected && typeof /** @type {HTMLElement} */ (returnTo).focus === "function") {
      try { /** @type {HTMLElement} */ (returnTo).focus({ preventScroll: true }); } catch (_) {}
    }
    resolve(value);
    if (!opts.nested) setTimeout(runNextAppDialog, 0);
  };
  const btns = actions.map((a) => {
    const b = document.createElement("button");
    b.type = "button";
    b.className = `btn app-dialog-btn${a.kind === "primary" ? " primary" : a.kind === "danger" ? " danger" : ""}`;
    b.textContent = a.label;
    if (secret) b.addEventListener("mousedown", (e) => e.preventDefault()); // fokus zostaje w polu, więc klawiatura ekranowa się nie chowa
    b.addEventListener("click", async () => {
      if (a.value === null || a.value === undefined) { finish(null); return; }
      const typed = inputEl?.value; // oddajemy dokładnie to, co sprawdzone: w trakcie czekania w polu można dalej pisać
      if (opts.check) {
        if (box.getAttribute("aria-busy") === "true") return; // drugi Enter w trakcie sprawdzania
        box.setAttribute("aria-busy", "true");
        problem.textContent = "";
        const wrong = await opts.check(typed);
        box.removeAttribute("aria-busy");
        if (done) return; // Anuluj w trakcie sprawdzania
        inputEl?.setAttribute("aria-invalid", String(!!wrong));
        if (wrong) { problem.textContent = wrong; inputEl?.focus(); if (inputEl?.value === typed) inputEl?.select(); return; }
      }
      finish(inputEl ? typed : a.value);
    });
    row.append(b);
    return { a, b };
  });
  box.append(row);
  // Enter w polu = główna akcja
  box.addEventListener("submit", (e) => {
    e.preventDefault();
    const main = btns.find((x) => x.a.kind === "primary") || btns[0];
    main?.b.click();
  });
  dlg.append(box);
  const leave = guardDialog(dlg, {
    title: opts.title || opts.message, close: () => finish(null),
    changed: () => !!inputEl && !secret && inputEl.value !== (opts.input.value || ""), // wyczyszczenie też: pusta propozycja zmiany usuwa tekst
  });
  // Pytanie o zapis wyskakuje pod palcem: drugie stuknięcie (dwuklik) trafiało w jego przycisk i samo odpowiadało.
  if (opts.nested && !keyboard) {
    let early = false;
    dlg.classList.add("is-fresh");
    setTimeout(() => dlg.classList.remove("is-fresh"), 500);
    dlg.addEventListener("pointerdown", () => { early = dlg.classList.contains("is-fresh"); }, true);
    dlg.addEventListener("click", (e) => { if (early && e.detail > 0) { e.preventDefault(); e.stopImmediatePropagation(); } }, true);
  }
  dlg.addEventListener("click", (e) => { if (e.target === dlg && !(secret && inputEl?.value)) leave(e); }); // stuknięcie w tło; wpisane hasło nie przepada
  // bezpieczna akcja: przy groźnej (danger) — Anuluj; inaczej główna
  const hasDanger = actions.some((a) => a.kind === "danger");
  const safe = (hasDanger ? btns.find((x) => x.a.value == null) : btns.find((x) => x.a.kind === "primary")) || btns[0];
  const initial = inputEl || safe?.b;
  // hasło na komputerze: od razu można pisać, także po kliknięciu pliku myszą
  const focusNow = keyboard || (secret && matchMedia("(hover: hover) and (pointer: fine)").matches);
  if (focusNow && initial) initial.setAttribute("autofocus", "");
  else { dlg.tabIndex = -1; dlg.setAttribute("autofocus", ""); } // fokus na samym oknie — bez klawiatury ekranowej
  const trapTab = (e) => {
    if (e.key !== "Tab" || !dlg.open || [...document.querySelectorAll("dialog.app-dialog")].pop() !== dlg) return;
    const list = [.../** @type {NodeListOf<HTMLButtonElement>} */ (dlg.querySelectorAll("button, input"))].filter((x) => !x.disabled);
    if (!list.length) return;
    const first = list[0];
    const lastEl = list[list.length - 1];
    if (!dlg.contains(document.activeElement) || document.activeElement === dlg) { e.preventDefault(); /** @type {HTMLElement} */ (e.shiftKey ? lastEl : first).focus(); }
    else if (e.shiftKey && document.activeElement === first) { e.preventDefault(); /** @type {HTMLElement} */ (lastEl).focus(); }
    else if (!e.shiftKey && document.activeElement === lastEl) { e.preventDefault(); /** @type {HTMLElement} */ (first).focus(); }
  };
  document.addEventListener("keydown", trapTab, true);
  document.body.append(dlg);
  if (typeof dlg.showModal === "function") dlg.showModal();
  else dlg.setAttribute("open", "");
  if (keyboard && inputEl) inputEl.select();
  if (secret) fitAboveKeyboard(); // klawiatura mogła już stać (pisanie w dokumencie)
}

// ── okienka z polami: wpisane ustawienia nie giną po kliknięciu obok, Esc ani „wstecz” ─────────
// Bez zmian okienko zamyka się od razu; ze zmianami pyta Zapisz / Nie zapisuj / Anuluj.
const askSaveForm = (title) => appDialog({
  title, message: t("dlgSaveMsg"), docBound: true, nested: true,
  actions: [
    { label: t("save"), value: "save", kind: "primary" },
    { label: t("dlgDontSave"), value: "discard", kind: "secondary" },
    { label: t("dlgCancel"), value: null, kind: "secondary" },
  ],
});
// wyłączone pole nie trafia do zapisu, więc nie jest zmianą
const formState = (root) => JSON.stringify([...root.querySelectorAll("input, select, textarea, .seg .is-on, .is-current")]
  .filter((x) => !x.disabled).map((x) => (/^(checkbox|radio)$/.test(x.type) ? x.checked : x.dataset.v ?? x.dataset.val ?? x.value)));

// Okno <dialog>: Esc i „wstecz” Androida (cancel). Zwraca to samo wyjście dla kliknięcia w tło.
function guardDialog(dlg, { title, close, changed }) {
  let asking = false;
  const leave = async (e) => {
    e.preventDefault();
    if (asking) return;
    if (e.isTrusted && changed()) { // sztuczne „cancel” wysyła documentReplaced: tekst był dla poprzedniego dokumentu
      asking = true;
      const answer = await askSaveForm(t("dlgSaveTitle", { name: title }));
      asking = false;
      if (answer === "save") { dlg.querySelector(".btn.primary, .is-primary").click(); return; }
      if (answer !== "discard" && dlg.open) return;
    }
    close();
  };
  dlg.addEventListener("cancel", leave);
  // Android po kilku „wstecz” bez dotknięcia ekranu zamyka okno sam, mimo preventDefault. Pytanie, które już stoi,
  // nadal pozwala zapisać; bez niego trzeba dokończyć zamknięcie, bo inaczej kolejka okien stoi.
  dlg.addEventListener("close", () => { if (!asking && !dlg.open) close(); });
  // Esc także wtedy, gdy obsługa Esc dokumentu (keyboard.js) zablokuje domyślne „cancel” okna
  dlg.addEventListener("keydown", (e) => { if (e.key === "Escape") { e.stopPropagation(); leave(e); } });
  return leave;
}

// Nowe okienko chce zająć miejsce otwartego (koło poleceń, skrót): zmienione najpierw pyta. true = pyta, nie otwieraj.
const formGuards = [];
const askOpenForm = () => formGuards.some((guard) => guard());

// Jedna nakładka naraz: okienko paska, menu trybu, menu ⋯, „Plik”, widok, menu kontekstowe. Otwarcie następnej zamyka
// poprzednią (close sam czyści aria-expanded swojego przycisku). false = okienko ma niezapisane zmiany i pyta, nie otwieraj.
const dwbOverlays = (() => {
  /** @type {{ id: string, close: () => void } | null} */
  let current = null;
  return {
    /** @param {string} id @param {() => void} close */
    open(id, close) {
      if (askOpenForm()) return false;
      const prev = current;
      current = { id, close };
      if (prev && prev.id !== id) prev.close();
      return true;
    },
    /** @param {string} id */
    close(id) { if (current?.id === id) current = null; },
  };
})();

// Okienko nad dokumentem: el() = otwarte okienko, pass(cel) = klik, który go nie dotyczy.
function guardForm({ el, title, changed, close, pass = (_target) => false }) {
  let pressedOutside = false; // zaznaczanie w polu puszczone poza okienkiem to nie klik obok
  let keepCaret = false; // wciśnięcie obok, także prawym przyciskiem
  /** @type {HTMLElement | null} */
  let field = null;
  /** @type {Range | null | undefined} */
  let range = null; // kursor w treści komentarza (pole input pamięta swój)
  const remember = (a = document.activeElement) => {
    field = a instanceof HTMLElement && el().contains(a) ? a : null;
    const sel = getSelection();
    range = field?.isContentEditable && sel?.rangeCount ? sel.getRangeAt(0).cloneRange() : null;
  };
  let asking = false;
  async function ask(viaKey) {
    pressedOutside = false; // bez kliknięcia po wciśnięciu (prawy przycisk) flaga połykała pierwszy Enter w pytaniu
    if (asking) return;
    asking = true;
    const form = el(), back = field, caret = range;
    const answer = await askSaveForm(title(form));
    asking = false;
    if (answer === "save") { form.querySelector(".btn.primary").click(); return; } // także gdy okienko zdążyło zniknąć: pola są w form
    if (el() !== form) return;
    if (answer === "discard") { close(viaKey); return; }
    back?.focus({ preventScroll: true });
    if (caret) { const s = getSelection(); s?.removeAllRanges(); s?.addRange(caret); }
  }
  const guard = (from) => { // from = pole, z którego uciekł fokus
    if (!el() || !changed()) return false;
    remember(from);
    ask(false);
    return true;
  };
  formGuards.push(guard);
  document.addEventListener("click", (e) => {
    if (pressedOutside && el() && !el().contains(e.target)) { e.preventDefault(); e.stopImmediatePropagation(); ask(false); } // kliknięty przycisk nie otworzy innego okienka w miejsce tego
    pressedOutside = false;
  }, true);
  document.addEventListener("touchstart", (e) => { // suwak zmienia wartość już na dotknięcie, więc pytanie nie czeka na klik
    if (!pressedOutside || !actsOnTouch(e.target)) return;
    e.preventDefault();
    pressedOutside = false;
    ask(false);
  }, { capture: true, passive: false });
  // kursor w dokumencie zostaje: „Zapisz” wstawia tam, gdzie stał przed otwarciem okienka
  document.addEventListener("mousedown", (e) => { if (keepCaret) e.preventDefault(); }, true);
  document.addEventListener("pointerdown", (e) => {
    pressedOutside = keepCaret = false;
    if (!el() || el().contains(e.target) || /** @type {Element} */ (e.target).closest?.("#cmdPaletteBackdrop, .app-dialog") || pass(e.target)) return;
    if (changed()) { keepCaret = true; pressedOutside = e.button === 0; remember(); return; }
    tapOnlyCloses(e);
    close(false);
  }, true);
  document.addEventListener("keydown", (e) => {
    if (e.key !== "Escape" || !el() || document.querySelector("#cmdPaletteBackdrop:not([hidden]), dialog.app-dialog")) return; // Esc w pytaniu zamyka pytanie, nie okienko pod nim
    e.preventDefault();
    e.stopPropagation();
    if (changed()) { remember(); ask(true); } else close(true);
  }, true);
  return guard;
}

// Dotyk: okienko znika już przy dotknięciu, a klik przychodzi po puszczeniu palca i trafiał w to, co było pod
// spodem (dolny pasek, który właśnie wrócił). Takie stuknięcie tylko zamyka.
// Wyjątek: palec trafił wprost w przycisk innego menu na pasku. Wtedy klik idzie dalej i jedno stuknięcie przełącza menu.
let closingTap = false;
const BAR_MENU_BTN = ":is(#ribbon, #phCmd, #docToolbar, #docIsland, .hero, .mini-bar) [aria-haspopup]";
function tapOnlyCloses(e) { closingTap = e.pointerType !== "mouse" && !(e.target instanceof Element && e.target.closest(BAR_MENU_BTN)); }
// Pole poza dokumentem (np. w panelu Formularze) zapisuje się dopiero, gdy traci fokus. Przyciski paska nie zabierają
// fokusu, więc kończą takie pole same; kursor w dokumencie zostaje.
function finishOutsideField() {
  const a = document.activeElement;
  if (a instanceof HTMLElement && a.matches("input, textarea") && !docCanvasEl?.contains(a)) a.blur();
}
document.addEventListener("pointerdown", (e) => {
  closingTap = false;
  // paleta i edytor koła (moduły wspólne z Sheet) zamykają się same po dotknięciu tła
  if (e.target instanceof Element && e.target.matches(".cp-backdrop, .qwe")) tapOnlyCloses(e);
}, true);
// suwak (np. rozmiar obrazu) i lista działają bez czekania na klik
const actsOnTouch = (target) => target instanceof Element && target.matches("input, select");
document.addEventListener("touchstart", (e) => { if (closingTap && actsOnTouch(e.target)) e.preventDefault(); }, { capture: true, passive: false });
document.addEventListener("click", (e) => {
  const swallow = closingTap && e.isTrusted && e.detail > 0 && !(e.target instanceof Element && e.target.closest(".toast"));
  closingTap = false;
  if (swallow) { e.preventDefault(); e.stopImmediatePropagation(); }
}, true);

function appConfirm(message, { title = "", ok = "", cancel = "", danger = false, docBound = false } = {}) {
  return appDialog({
    title, message, docBound,
    actions: [
      { label: ok || t("dlgOk"), value: true, kind: danger ? "danger" : "primary" },
      { label: cancel || t("dlgCancel"), value: null, kind: "secondary" },
    ],
  }).then((v) => v === true);
}

function appPrompt(message, value = "", { title = "", placeholder = "", ok = "" } = {}) {
  return appDialog({
    title: title || message,
    message: title ? message : "",
    input: { value, placeholder },
    docBound: true,
    actions: [
      { label: ok || t("dlgOk"), value: true, kind: "primary" },
      { label: t("dlgCancel"), value: null, kind: "secondary" },
    ],
  });
}

// Niezapisana praca — zawsze Zapisz / Nie zapisuj / Anuluj (jak Word). → "save" | "discard" | null
function askSaveChanges(name) {
  return appDialog({
    title: t("dlgSaveTitle", { name: name || currentFileName || t("dlgThisDoc") }),
    message: t("dlgSaveMsg"),
    actions: [
      { label: t("save"), value: "save", kind: "primary" },
      { label: t("dlgDontSave"), value: "discard", kind: "secondary" },
      { label: t("dlgCancel"), value: null, kind: "secondary" },
    ],
  });
}

// Dysk sieciowy, plik w chmurze i sieć „z kreską” potrafią nie odpowiedzieć nigdy: po ms odrzuca z TimeoutError.
/** @param {Promise<any>} p @param {number} [ms] @returns {Promise<any>} */
function dwbWithin(p, ms = 1500) {
  let timer = 0;
  return Promise.race([p, new Promise((_, reject) => { timer = setTimeout(() => reject(new DOMException("brak odpowiedzi", "TimeoutError")), ms); })]).finally(() => clearTimeout(timer));
}

function setLoading(isLoading, text) {
  loadingTextEl.textContent = text || t("loadingGeneric");
  loadingOverlayEl.classList.toggle("hidden", !isLoading);
}

function setStatus(msg) {
  statusEl.textContent = msg;
}

function setDirtyState(isDirty) {
  hasUnsavedChanges = !!isDirty;
  statusEl.classList.toggle("unsaved", hasUnsavedChanges);
  document.title = hasUnsavedChanges ? `* ${BASE_TITLE}` : BASE_TITLE;
  if (typeof syncActionButtons === "function") syncActionButtons();
  document.dispatchEvent(new CustomEvent("dwb:dirty", { detail: { dirty: hasUnsavedChanges } }));
}

function showEmptyState(title, sub) {
  emptyStateEl.classList.remove("hidden");
  emptyTitleEl.textContent = title || DEFAULT_EMPTY_TITLE;
  emptySubEl.textContent = sub || DEFAULT_EMPTY_SUB;
  docCanvasEl.classList.add("hidden");
}

function hideEmptyState() {
  emptyStateEl.classList.add("hidden");
  docCanvasEl.classList.remove("hidden");
}

// ── przejście „zdjęcie starego → nowy widok” (View Transitions API) ───────────
// Przy ciężkiej przebudowie (np. Widok mobilny ⇄ desktopowy) przeglądarka trzyma na ekranie
// zdjęcie starego widoku, w tym czasie raz układa nowy, a potem tylko przenika obrazy
// (opacity na kompozytorze — bez przeliczania strony w każdej klatce). Zamiast mignięcia
// nakładki „Renderowanie…” i skoku jest płynne przejście.
// update może zwrócić Promise; czekamy najwyżej maxWait ms — przy bardzo dużym pliku
// lepiej pokazać nakładkę z postępem niż zamrożony obraz bez znaku życia.
/** @type {ViewTransition | null} */
let activeViewTransition = null;
function withViewTransition(update, { maxWait = 700 } = {}) {
  if (typeof document.startViewTransition !== "function" || activeViewTransition
    || matchMedia("(prefers-reduced-motion: reduce)").matches || document.visibilityState !== "visible") {
    return Promise.resolve(update());
  }
  let job;
  const vt = document.startViewTransition(() => {
    job = Promise.resolve(update());
    return Promise.race([job.catch(() => {}), new Promise((r) => setTimeout(r, maxWait))]);
  });
  activeViewTransition = vt;
  rootEl.classList.add("dwb-vt");
  // skipTransition() odrzuca ready/finished — bez catch to „unhandled rejection”
  vt.ready.catch(() => {});
  const done = () => {
    if (activeViewTransition !== vt) return;
    activeViewTransition = null;
    rootEl.classList.remove("dwb-vt");
  };
  vt.finished.catch(() => {}).finally(done);
  // Bezpiecznik (lekcja z Sheet): iOS potrafi uśpić PWA w trakcie przejścia — zamrożona
  // nakładka ::view-transition łapała wtedy dotyk aż do ubicia aplikacji.
  setTimeout(() => { if (activeViewTransition === vt) { try { vt.skipTransition(); } catch (_) {} done(); } }, maxWait + 1200);
  return (vt.updateCallbackDone || vt.finished).catch(() => {}).then(() => job);
}
document.addEventListener("visibilitychange", () => {
  if (document.visibilityState === "hidden" && activeViewTransition) {
    try { activeViewTransition.skipTransition(); } catch (_) {}
  }
});

function dwbScrollBehavior() {
  return window.matchMedia?.("(prefers-reduced-motion: reduce)").matches ? "auto" : "smooth";
}

// Bezpieczne inicjały dla emoji, znaków złożonych (ZWJ), polskich/wietnamskich znaków
// i dopisków typu Jr/Sr/III — bez rozcinania par surogatowych UTF-16.
const _dwbInitialsSeg = typeof Intl !== "undefined" && typeof Intl.Segmenter === "function"
  ? new Intl.Segmenter(undefined, { granularity: "grapheme" })
  : null;
const _dwbNameSuffix = /^(jr\.?|sr\.?|ii|iii|iv|v)$/i;
function dwbInitials(name, max = 2) {
  const words = String(name || "").trim().split(/\s+/).filter(Boolean);
  if (!words.length) return "?";
  const clean = words.length > 1 && _dwbNameSuffix.test(words[words.length - 1]) ? words.slice(0, -1) : words;
  const pick = clean.length > 2 && max === 2 ? [clean[0], clean[clean.length - 1]] : clean.slice(0, max);
  const firstGrapheme = (w) => {
    const trimmed = w.replace(/^[^A-Za-z0-9\p{L}\p{N}\p{Extended_Pictographic}]+/u, "") || w;
    if (_dwbInitialsSeg) {
      for (const s of _dwbInitialsSeg.segment(trimmed)) return s.segment;
    }
    return Array.from(trimmed)[0] || "";
  };
  return pick.map(firstGrapheme).join("").toUpperCase() || "?";
}

// Skracanie w środku dla długich nazw plików (zachowuje końcówkę / numer wersji, np. „Q3…v12”).
function dwbMiddleTruncate(text, max = 26) {
  const chars = Array.from(String(text || ""));
  if (chars.length <= max || max < 8) return String(text || "");
  const head = Math.ceil((max - 1) * 0.62);
  const tail = max - 1 - head;
  return `${chars.slice(0, head).join("").trimEnd()}…${chars.slice(-tail).join("").trimStart()}`;
}

function isSidebarOpen() {
  return rootEl.classList.contains("sidebar-open");
}

function setSidebarOpen(open) {
  const next = !!open;
  document.dispatchEvent(new CustomEvent("dwb:sidebar-before", { detail: { open: next } }));
  rootEl.classList.toggle("sidebar-open", next);
  if (sidebarScrim) sidebarScrim.classList.toggle("hidden", !next);
  const mobile = window.matchMedia("(max-width: 768px)").matches;
  document.body.style.overflow = next && mobile ? "hidden" : "";
  if (typeof syncSidebarHandle === "function") {
    syncSidebarHandle();
    requestAnimationFrame(() => syncSidebarHandle());
    window.setTimeout(() => syncSidebarHandle(), 270);
  }
  document.dispatchEvent(new CustomEvent("dwb:sidebar", { detail: { open: next } }));
}

function toggleSidebar() {
  setSidebarOpen(!isSidebarOpen());
}

function applyZoom() {
  if (!docCanvasEl || !zoomLevelEl) return;
  const { min, max } = typeof getZoomLimits === "function" ? getZoomLimits() : { min: 0.5, max: 2 };
  let zoom = parseFloat(zoomLevelEl.value) || 1;
  zoom = Math.max(min, Math.min(max, zoom));
  zoomLevelEl.value = String(zoom);
  docCanvasEl.style.setProperty("--doc-zoom", String(zoom));
  // Widok mobilny: wcięcia akapitów rosną jak √zoom, nie jak litery (softenReflowIndents)
  docCanvasEl.style.setProperty("--dwb-ik", zoom > 1 ? String(Math.round((1 / Math.sqrt(zoom)) * 1000) / 1000) : "1");
  if (zoomValueEl) zoomValueEl.textContent = `${Math.round(zoom * 100)}%`;
  if (typeof updateZoomShellHeight === "function") updateZoomShellHeight(zoom);
  docCanvasEl.dispatchEvent(new CustomEvent("dwb-zoom")); // np. karta komentarza rośnie razem z tekstem
}

function syncDocumentShellClass() {
  document.body.classList.toggle("has-document", !!originalFileBytes);
  if (closeDocBtn) closeDocBtn.classList.toggle("hidden", !originalFileBytes);
  const closePanelBtn = document.getElementById("closeDocPanelBtn");
  if (closePanelBtn) closePanelBtn.classList.toggle("hidden", !originalFileBytes);
  // Bez pliku szukanie i ↑ ↓ są wyszarzone i poza kolejnością Tab (miejsce zostaje — nic nie skacze).
  ["searchQuery", "frPrevBtn", "frNextBtn"].forEach((id) => {
    const el = /** @type {HTMLButtonElement | null} */ (document.getElementById(id));
    if (el) el.disabled = !originalFileBytes;
  });
  document.dispatchEvent(new CustomEvent("dwb:shell", { detail: { hasDocument: !!originalFileBytes } }));
}

function applyDocViewportHeight() {
  if (!docPanelEl) return;
  const kbOpen = document.body.classList.contains("kb-open");
  const mobile = window.matchMedia("(max-width: 768px)").matches;
  const hasDoc = document.body.classList.contains("has-document");
  if (!kbOpen && hasDoc && window.scrollY) window.scrollTo(0, 0);
  // W trybie wstążki i na telefonie z otwartym dokumentem (bez klawiatury ekranowej) wysokość
  // .doc-panel liczy CSS flex (100dvh) w tej samej klatce — usuwamy ewentualną starą wysokość z kb-open,
  // żeby panel nigdy nie został ścięty do połowy ekranu po zamknięciu klawiatury albo zoomu Safari.
  if (!kbOpen && (document.body.classList.contains("rb-on") || (mobile && hasDoc))) {
    if (docPanelEl.style.getPropertyValue("--doc-panel-height")) docPanelEl.style.removeProperty("--doc-panel-height");
    if (docViewportEl && docViewportEl.scrollTop > 0) {
      const maxScroll = Math.max(0, docViewportEl.scrollHeight - docViewportEl.clientHeight);
      if (docViewportEl.scrollTop > maxScroll) docViewportEl.scrollTop = maxScroll;
    }
    return;
  }
  const rect = docPanelEl.getBoundingClientRect();
  const panelTop = rect.top + (kbOpen ? 0 : (window.scrollY || 0));
  // Klawiatura ekranowa (touch.js): liczymy do WIDOCZNEGO obszaru (w skali układu, bez dzielenia
  // przez pinch-zoom Safari) — inaczej dół dokumentu leży pod klawiaturą albo ucina się w pół ekranu.
  const vv = window.visualViewport;
  const vvLayoutH = vv ? Math.min(window.innerHeight || Infinity, vv.height * (vv.scale || 1)) : 0;
  const viewportHeight = (kbOpen && vvLayoutH ? vvLayoutH : window.innerHeight)
    || document.documentElement.clientHeight || 720;
  // Pod dokumentem stoi pasek stanu — obszar dokumentu kończy się nad nim, żeby
  // całość mieściła się w oknie bez przewijania strony.
  const statusBar = document.querySelector(".status-bar");
  const statusH = statusBar && !kbOpen ? statusBar.getBoundingClientRect().height + (mobile ? 0 : 12) : 0;
  const bottomGap = kbOpen || mobile ? 0 : 16;
  const available = Math.floor(viewportHeight - panelTop - statusH - bottomGap);
  const minHeight = kbOpen ? 64 : mobile ? 280 : 420;
  const height = Math.max(minHeight, available);
  // zapis tej samej wartości też unieważnia układ panelu z dokumentem — a zaraz niżej
  // scrollHeight by go wymusił (drugi pełny układ przy każdym Enterze/zmianie paska)
  const setPanelHeight = (v) => { if (docPanelEl.style.getPropertyValue("--doc-panel-height") !== v) docPanelEl.style.setProperty("--doc-panel-height", v); };
  setPanelHeight(`${height}px`);
  if (!kbOpen && !(vv && vv.scale > 1.02)) {
    // Korekta po pomiarze: wyliczenie wyżej nie zna odstępów między panelem a paskiem stanu,
    // marginesu strony ani miejsca na pasek Home (safe-area) — na telefonie strona wystawała
    // o kilkadziesiąt px i dało się ją przewinąć (pasek przewijania, ucięty pasek stanu).
    // Mierzymy, o ile strona jest wyższa od okna, i tyle odejmujemy.
    const over = document.documentElement.scrollHeight - window.innerHeight;
    if (over > 0 && over < 400 && height - over >= minHeight) {
      setPanelHeight(`${height - over}px`);
      if (window.scrollY) window.scrollTo(0, 0);
    }
  }
  // Gdy panel urósł (np. zwinięcie nagłówka na iOS), dociśnij scrollTop do nowego maksimum,
  // żeby warstwa przewijania WebKit nie została na starej pozycji z uciętą górą dokumentu.
  if (docViewportEl && docViewportEl.scrollTop > 0) {
    const maxScroll = Math.max(0, docViewportEl.scrollHeight - docViewportEl.clientHeight);
    if (docViewportEl.scrollTop > maxScroll) docViewportEl.scrollTop = maxScroll;
  }
}

function syncDocViewportHeight(immediate = false) {
  if (!docPanelEl) return;
  if (immediate) applyDocViewportHeight();
  requestAnimationFrame(applyDocViewportHeight);
}

function formatFileSize(bytes) {
  if (!bytes || bytes < 1024) return `${bytes || 0} B`;
  // przecinek po polsku („1,5 KB”), kropka po angielsku — separator z języka aplikacji
  const locale = typeof currentLang !== "undefined" && I18N[currentLang] ? I18N[currentLang].locale : "pl-PL";
  const n = (v) => v.toLocaleString(locale, { minimumFractionDigits: 1, maximumFractionDigits: 1 });
  if (bytes < 1024 * 1024) return `${n(bytes / 1024)} KB`;
  return `${n(bytes / (1024 * 1024))} MB`;
}

function detectFileType(name, mime) {
  const lower = (name || "").toLowerCase();
  if (lower.endsWith(".docx") || mime === "application/vnd.openxmlformats-officedocument.wordprocessingml.document") return "docx";
  if (lower.endsWith(".pdf") || mime === "application/pdf") return "pdf";
  // zdjęcie dokumentu (app/photo-import.js → PDF → OCR); HEIC odczyta tylko Safari
  if (/\.(jpe?g|png|webp|heic|heif)$/.test(lower) || /^image\/(jpeg|png|webp|heic|heif)$/.test(mime || "")) return "image";
  return "";
}

function downloadBlob(blob, name) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = name;
  document.body.appendChild(a);
  a.click();
  a.remove();
  // Nie od razu: Safari (iPhone — jedyna droga zapisu bez File System Access) potrafi
  // przerwać pobieranie, gdy adres zniknie w tym samym zadaniu co kliknięcie.
  setTimeout(() => URL.revokeObjectURL(url), 30000);
}

// XML 1.0 nie dopuszcza znaków sterujących (poza \t \n \r) ani samotnych surogatów UTF-16 —
// bez tego Word odrzuca zapisany lub wygenerowany plik .docx.
function sanitizeXmlText(s) {
  return String(s ?? "")
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/g, "")
    .replace(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g, "");
}

function escXml(s) {
  return sanitizeXmlText(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
}

function escHtml(s) {
  return String(s ?? "").replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
}

// W aplikacji jest od teraz inny dokument (otwarty, przełączony, zamknięty). Okna, które mają w sobie coś
// z poprzedniego (wpisany tekst, numer akapitu), znikają — inaczej „Zapisz” trafiało do nowego pliku.
// bytes, lock — nowa treść i jej hasło (null = zwykły plik) wchodzą razem, przed pierwszym zdarzeniem: nikt po drodze
// nie widzi treści jednego pliku z hasłem (albo bez hasła) drugiego.
function documentReplaced(bytes = null, lock = null) {
  const locked = !!dwbPass.lock();
  originalFileBytes = bytes;
  dwbPass.setLock(lock);
  if (typeof dwbDocSerial !== "undefined") dwbDocSerial++;
  if (typeof pendingInlineCursor !== "undefined") pendingInlineCursor = null; // miejsce kursora z poprzedniego dokumentu
  // na ekranie do końca wczytywania stoi jeszcze stary widok: bez tego jego wpisany tekst wchodził do nowego pliku
  // przy zapisie w tej chwili (zapis, szkic, otwarcie kolejnego pliku)
  baselineParagraphTexts = [];
  if (typeof baselineParagraphRuns !== "undefined") baselineParagraphRuns = [];
  document.querySelectorAll("dialog[data-doc-bound]").forEach((d) => {
    d.dispatchEvent(new Event("cancel", { cancelable: true })); // jak Esc
    if (/** @type {HTMLDialogElement} */ (d).open) /** @type {HTMLDialogElement} */ (d).close();
  });
  document.dispatchEvent(new CustomEvent("dwb:doc-replaced", { detail: { locked } })); // locked: poprzedni miał hasło
}

// Czynność, która na coś czeka (plik, okienko, asystent), bierze na starcie dwbDocSerial i po każdym czekaniu, zanim
// zmieni dokument, pyta tutaj. true = to już inny dokument, nic nie ruszać; człowiek dostaje jeden dymek.
// tell = false: praca w tle, której nikt ręcznie nie zaczął.
let docMovedTold = -1;
function docMoved(serial, tell = true) {
  if (serial === dwbDocSerial) return false;
  if (tell && docMovedTold !== serial) { docMovedTold = serial; toast(t("docMoved"), "warning"); }
  return true;
}

function clearDocumentState() {
  document.dispatchEvent(new CustomEvent("dwb:doc-clearing"));
  window.dwbPdfViewer?.cleanup?.();
  currentFileName = "";
  currentFileFresh = false;
  currentFileFromLocked = false;
  currentFileStamp = null;
  currentFileType = "";
  documentReplaced();
  pendingDocEdits = [];
  if (typeof dwbClipComments !== "undefined") dwbClipComments.clear();
  if (typeof dwbClipNotes !== "undefined") dwbClipNotes.clear();
  fileHandle = null;
  documentStructure = null;
  searchMatches = [];
  activeSearchIndex = -1;
  if (typeof clearFrHighlights === "function") clearFrHighlights();
  else if (window.CSS?.highlights) { CSS.highlights.delete("dwb-find"); CSS.highlights.delete("dwb-find-active"); }
  if (searchQueryEl && searchQueryEl.value) { searchQueryEl.value = ""; searchQueryEl.dispatchEvent(new Event("input", { bubbles: true })); }
  if (docCanvasEl) {
    if (typeof revokePreviewBlobUrls === "function") revokePreviewBlobUrls(docCanvasEl);
    docCanvasEl.replaceChildren();
  }
  if (structureSummaryEl) structureSummaryEl.replaceChildren();
  if (typeof resetStructurePanelUi === "function") resetStructurePanelUi();
  if (typeof loadMetadataFromDocument === "function") loadMetadataFromDocument().catch(() => {});
  if (searchCountEl) searchCountEl.textContent = "";
  if (fileNameEl) fileNameEl.classList.add("hidden");
  if (fileNameTextEl) fileNameTextEl.textContent = t("noFile");
  baselineParagraphTexts = [];
  setDirtyState(false);
  showEmptyState();
  syncDocumentShellClass();
  if (typeof syncActionButtons === "function") syncActionButtons();
  document.dispatchEvent(new CustomEvent("dwb:doc-cleared"));
}
