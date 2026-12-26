// @ts-check
// Snippets — localStorage blocks triggered by !name; composable with {{placeholders}}.

const SNIPPETS_STORAGE_KEY = "documents-workbench-snippets";
const SNIPPET_SETTINGS_KEY = "documents-workbench-snippet-settings";
const SNIPPET_EXPAND_DELIMITER_RE = /[\s.,;:!?)\]}]/;
const SNIPPET_TRIGGER_AT_END_RE = /(?<![\p{L}\p{N}_!])!([\p{L}][\p{L}\p{N}_-]*)$/u;
const SNIPPET_CURSOR_MARK = "\uE000"; // znacznik {cursor} na czas wstawiania (znak z obszaru prywatnego)
const SNIPPET_NEST_DEPTH = 3;

function getSnippetSettings() {
  try {
    const raw = localStorage.getItem(SNIPPET_SETTINGS_KEY);
    const parsed = raw ? JSON.parse(raw) : {};
    const mode = parsed.expandMode;
    return { expandMode: mode === "auto" ? "auto" : "manual" };
  } catch (_) {
    return { expandMode: "manual" };
  }
}

function setSnippetExpandMode(mode) {
  const expandMode = mode === "auto" ? "auto" : "manual";
  localStorage.setItem(SNIPPET_SETTINGS_KEY, JSON.stringify({ expandMode }));
  return expandMode;
}

function getSnippetExpandMode() {
  return getSnippetSettings().expandMode;
}

function getSnippetByName(name) {
  const clean = normalizeSnippetName(name);
  if (!clean) return null;
  return loadSnippets().find((s) => s.name === clean) || null;
}

// Treść snippetu gotowa do wstawienia:
//   {date} {date:short} {date:iso} {date:long}, {date+14} {date-1:short} (przesunięcie o dni),
//   {time} {datetime} {day} {month} {year} (też z przesunięciem), {cursor} — gdzie stanie kursor,
//   !inny — snippet w snippecie (do 3 poziomów).
// opts.cursorMark — zostaw znacznik kursora (wstawianie w podglądzie); w pliku {cursor} znika.
function resolveSnippetBody(body, opts = {}, depth = 0) {
  let out = String(body || "");
  const locale = (typeof currentLang !== "undefined" && currentLang === "en") ? "en-US" : "pl-PL";
  out = out.replace(/\{(date|time|datetime|day|month|year)([+-]\d{1,4})?(?::(short|iso|long))?\}/gi, (_, kind, shift, fmt) => {
    const d = new Date();
    if (shift) d.setDate(d.getDate() + Number(shift));
    const k = kind.toLowerCase();
    const f = (fmt || "").toLowerCase();
    const pad = (n) => String(n).padStart(2, "0");
    const date = f === "short" ? `${pad(d.getDate())}.${pad(d.getMonth() + 1)}.${d.getFullYear()}`
      : f === "iso" ? `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`
      : f === "long" ? d.toLocaleDateString(locale, { day: "numeric", month: "long", year: "numeric" })
      : d.toLocaleDateString(locale, { day: "numeric", month: "short", year: "numeric" });
    const time = d.toLocaleTimeString(locale, { hour: "numeric", minute: "2-digit" });
    if (k === "date") return date;
    if (k === "time") return time;
    if (k === "datetime") return `${date} ${time}`;
    if (k === "day") return d.toLocaleDateString(locale, { weekday: "long" });
    if (k === "month") return d.toLocaleDateString(locale, { month: "long" });
    return String(d.getFullYear());
  });
  if (depth < SNIPPET_NEST_DEPTH) {
    const stored = snippetsToMap(loadSnippets());
    out = out.replace(new RegExp(SNIPPET_TRIGGER_RE.source, "gu"), (tok, name) => (stored[name] != null ? resolveSnippetBody(stored[name], { ...opts, cursorMark: false }, depth + 1) : tok));
  }
  // tylko pierwszy {cursor} ma znaczenie; reszta znika
  let first = true;
  out = out.replace(/\{cursor\}/gi, () => { const r = first && opts.cursorMark ? SNIPPET_CURSOR_MARK : ""; first = false; return r; });
  return out;
}

function resolveSnippetMapBodies(map) {
  const out = {};
  // „Rozwiń w dokumencie” (cały plik naraz) nie pyta o pola — pole z typem zostaje zwykłym
  // {{pole}} do wypełnienia później w panelu Placeholdery
  Object.entries(map || {}).forEach(([name, body]) => {
    if (body) out[name] = plainSnippetFields(resolveSnippetBody(body));
  });
  return out;
}

// ── pola snippetu z typem ────────────────────────────────────────────────────
//   {{imie}}                         tekst (jak dawniej)
//   {{uwagi:długi}}                  tekst wielowierszowy
//   {{ilość:liczba}}                 liczba
//   {{termin:data}}                  kalendarz → 04.10.2026  (data=długa → 4 października 2026, data=iso)
//   {{status:lista=Nowy|W toku}}     lista wyboru
//   {{zgoda:zaznacz}}                pole wyboru → ☒ / ☐   ({{zgoda:taknie}} → Tak / Nie)
//   {{podpis:formularz-lista=A|B}}   PRAWDZIWE pole formularza Worda (też formularz-data,
//                                    formularz-tekst, formularz-zaznacz) — wypełnia się w dokumencie
const SNIPPET_FIELD_RE = /\{\{\s*([\p{L}\p{N}_.-]+)\s*(?::\s*([^{}]*?))?\s*\}\}/gu;
const SNIPPET_FIELD_KINDS = {
  tekst: "text", text: "text",
  "długi": "long", dlugi: "long", long: "long",
  liczba: "number", number: "number",
  data: "date", date: "date",
  lista: "list", list: "list",
  zaznacz: "check", check: "check", checkbox: "check",
  taknie: "yesno", "tak/nie": "yesno", yesno: "yesno",
};

function parseSnippetFieldSpec(spec) {
  let raw = String(spec || "").trim();
  const form = /^(formularz|form)-/i.test(raw);
  if (form) raw = raw.replace(/^(formularz|form)-/i, "");
  const eq = raw.indexOf("=");
  const typeName = (eq >= 0 ? raw.slice(0, eq) : raw).trim().toLowerCase();
  const arg = eq >= 0 ? raw.slice(eq + 1).trim() : "";
  const kind = SNIPPET_FIELD_KINDS[typeName] || "text";
  const options = kind === "list" ? arg.split("|").map((x) => x.trim()).filter(Boolean) : [];
  return { kind, form, options, format: kind === "date" ? arg.toLowerCase() : "" };
}

// Pola w treści snippetu w kolejności, każda nazwa raz (pole formularza — każde wystąpienie osobno).
function scanSnippetFields(body) {
  const out = [];
  const seen = new Set();
  const re = new RegExp(SNIPPET_FIELD_RE.source, "gu");
  let m;
  while ((m = re.exec(String(body || "")))) {
    const f = { name: m[1], token: m[0], ...parseSnippetFieldSpec(m[2]) };
    if (f.form) { out.push(f); continue; }
    if (seen.has(f.name)) continue;
    seen.add(f.name);
    out.push(f);
  }
  return out;
}

// Pole z typem → zwykłe {{pole}} (placeholder) — gdy nie ma kogo zapytać.
function plainSnippetFields(text) {
  return String(text || "").replace(new RegExp(SNIPPET_FIELD_RE.source, "gu"), (tok, name, spec) => (spec ? `{{${name}}}` : tok));
}

// Wartość z okienka → tekst w dokumencie.
function formatSnippetFieldValue(field, value) {
  if (field.kind === "date") {
    const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(value || ""));
    if (!m) return String(value || "");
    if (field.format === "iso") return value;
    if (/^(długa|dluga|long)$/.test(field.format)) {
      const locale = (typeof currentLang !== "undefined" && currentLang === "en") ? "en-GB" : "pl-PL";
      return new Date(+m[1], +m[2] - 1, +m[3]).toLocaleDateString(locale, { day: "numeric", month: "long", year: "numeric" });
    }
    return `${m[3]}.${m[2]}.${m[1]}`;
  }
  if (field.kind === "check") return value ? "☒" : "☐";
  if (field.kind === "yesno") {
    const en = typeof currentLang !== "undefined" && currentLang === "en";
    return value ? (en ? "Yes" : "Tak") : (en ? "No" : "Nie");
  }
  return String(value ?? "");
}

function loadSnippets() {
  try {
    const raw = localStorage.getItem(SNIPPETS_STORAGE_KEY);
    const list = raw ? JSON.parse(raw) : [];
    if (!Array.isArray(list)) return [];
    return list
      .map((item) => ({
        name: normalizeSnippetName(item?.name),
        body: String(item?.body ?? ""),
        updatedAt: item?.updatedAt || 0,
      }))
      .filter((item) => item.name && item.body);
  } catch (_) {
    return [];
  }
}

function persistSnippets(list) {
  localStorage.setItem(SNIPPETS_STORAGE_KEY, JSON.stringify(list));
}

function upsertSnippet(name, body) {
  const cleanName = normalizeSnippetName(name);
  if (!cleanName) return null;
  const text = String(body ?? "");
  if (!text.trim()) return null;
  const all = loadSnippets();
  const existed = all.some((s) => s.name === cleanName);
  const list = all.filter((s) => s.name !== cleanName);
  const entry = { name: cleanName, body: text, updatedAt: Date.now(), existed };
  list.push({ name: entry.name, body: entry.body, updatedAt: entry.updatedAt });
  list.sort((a, b) => a.name.localeCompare(b.name, "pl"));
  persistSnippets(list);
  return entry;
}

function deleteSnippet(name) {
  const cleanName = normalizeSnippetName(name);
  const list = loadSnippets().filter((s) => s.name !== cleanName);
  persistSnippets(list);
}

function snippetsToMap(list) {
  const map = {};
  (list || []).forEach((s) => { if (s.name) map[s.name] = s.body; });
  return map;
}

async function scanSnippetTriggers(bytes) {
  const texts = await extractParagraphTextsFromDocx(bytes);
  const stored = snippetsToMap(loadSnippets());
  const triggers = new Map();
  let total = 0;
  texts.forEach((text, paraIndex) => {
    scanSnippetTriggersInText(text).forEach((hit) => {
      total++;
      const entry = triggers.get(hit.name) || {
        name: hit.name,
        count: 0,
        samples: [],
        hasDefinition: !!stored[hit.name],
      };
      entry.count++;
      if (entry.samples.length < 4) entry.samples.push({ paraIndex, token: hit.token });
      entry.hasDefinition = !!stored[hit.name];
      triggers.set(hit.name, entry);
    });
  });
  return {
    triggers: [...triggers.values()].sort((a, b) => a.name.localeCompare(b.name, "pl")),
    total,
    stored,
  };
}

function buildSnippetExpandMap(triggers, storedMap) {
  const map = {};
  (triggers || []).forEach((t) => {
    if (storedMap?.[t.name]) map[t.name] = storedMap[t.name];
  });
  return map;
}

// ── kopia zapasowa / przenoszenie między urządzeniami (JSON) ────────────────
function downloadJsonFile(obj, name) {
  const blob = new Blob([JSON.stringify(obj, null, 2)], { type: "application/json;charset=utf-8" });
  if (typeof downloadBlob === "function") { downloadBlob(blob, name); return; }
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = name;
  a.click();
  setTimeout(() => URL.revokeObjectURL(url), 30000);
}

function pickJsonFile(inputEl) {
  return new Promise((resolve) => {
    if (!inputEl) return resolve(null);
    inputEl.value = "";
    inputEl.onchange = async () => {
      const file = inputEl.files?.[0];
      if (!file) return resolve(null);
      try { resolve(JSON.parse(await file.text())); } catch (_) { resolve(undefined); }
    };
    inputEl.click();
  });
}

function buildSnippetsExport() {
  return { app: "documents-workbench", type: "snippets", version: 1, items: loadSnippets().map(({ name, body }) => ({ name, body })) };
}

// Zwraca { added, updated } albo null, gdy to nie jest plik snippetów. Scala po nazwie (import nadpisuje).
function importSnippetsData(data) {
  const items = Array.isArray(data) ? data : data?.type === "snippets" ? data.items : null;
  if (!Array.isArray(items)) return null;
  const existing = new Set(loadSnippets().map((s) => s.name));
  let added = 0;
  let updated = 0;
  items.forEach((it) => {
    const entry = upsertSnippet(it?.name, it?.body);
    if (!entry) return;
    if (existing.has(entry.name)) updated++; else { added++; existing.add(entry.name); }
  });
  return { added, updated };
}

// ── zestaw startowy (pusty panel) ────────────────────────────────────────────
const SNIPPET_STARTER_PACK = [
  { name: "dzis", body: "{date:short}" },
  { name: "termin14", body: "{date+14:short}" },
  { name: "pozdrawiam", body: "Z poważaniem\n{{imie_nazwisko}}" },
  { name: "adres", body: "{{firma}}\nul. {{ulica}}\n{{kod}} {{miasto}}" },
  { name: "rodo", body: "Wyrażam zgodę na przetwarzanie moich danych osobowych w celu {{cel}} zgodnie z RODO." },
];
function addStarterSnippets() {
  const have = new Set(loadSnippets().map((s) => s.name));
  let n = 0;
  SNIPPET_STARTER_PACK.forEach((sn) => { if (!have.has(sn.name) && upsertSnippet(sn.name, sn.body)) n++; });
  return n;
}

// Ostatnio wpisane wartości pól {{…}} w snippetach — podpowiedź przy następnym wstawieniu.
const SNIPPET_FIELD_VALUES_KEY = "documents-workbench-snippet-fields";
let lockedFieldValues = {}; // z dokumentu z hasłem: tylko w pamięci i tylko dopóki jest na wierzchu
document.addEventListener("dwb:doc-replaced", () => { lockedFieldValues = {}; });
function loadSnippetFieldValues() {
  try { return { ...JSON.parse(localStorage.getItem(SNIPPET_FIELD_VALUES_KEY) || "{}"), ...lockedFieldValues }; } catch (_) { return { ...lockedFieldValues }; }
}
function saveSnippetFieldValues(values) {
  if (dwbPass.lock()) { Object.assign(lockedFieldValues, values); return; }
  try { localStorage.setItem(SNIPPET_FIELD_VALUES_KEY, JSON.stringify({ ...loadSnippetFieldValues(), ...values })); } catch (_) { /* prywatne okno */ }
}
