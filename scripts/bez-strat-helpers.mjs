// @ts-check
// Wspólne dla testów „bez strat” (scripts/ci/bez-strat-*.mjs): apka w przeglądarce, prawdziwa klawiatura i pliki, które psujemy celowo.
import { readFileSync } from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";
import pw from "playwright";
import "./evaluate-reply.cjs";

const SAMPLES = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../docs/samples");
const MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
export const sample = (/** @type {string} */ name) => readFileSync(path.join(SAMPLES, name));
export const engines = /** @type {("chromium" | "webkit")[]} */ (process.env.ENGINE ? [process.env.ENGINE] : ["chromium", "webkit"]);
export const DEVICES = {
  komputer: { viewport: { width: 1280, height: 900 } },
  telefon: { viewport: { width: 390, height: 844 }, hasTouch: true, isMobile: true },
  iPad: { viewport: { width: 820, height: 1180 }, hasTouch: true, isMobile: true },
};

const SHELL = `(() => {
  // ta jedna funkcja apki czeka, aż test ją puści: „duży plik” bez dużego pliku i bez zgadywania czasu
  window.__hold = (name, when) => {
    const o = window[name]; let go; const gate = new Promise((r) => { go = r; });
    window.__at = false; window.__release = () => { window[name] = o; go(); };
    window[name] = async function (...a) { if (when && !when(...a)) return o.apply(this, a); window[name] = o; window.__at = true; await gate; return o.apply(this, a); };
  };
  window.__text = async (bytes) => { const d = await getDocumentXmlDom(bytes || originalFileBytes); return [...d.getElementsByTagName("w:p")].map((p) => [...p.getElementsByTagName("w:t")].map((x) => x.textContent).join("")).join("\\n"); };
  // to, co człowiek widzi na kartce (bez ozdobników) i to, co poszłoby do pliku
  window.__screen = () => collectPreviewParagraphElements(docCanvasEl.querySelector(".docx-preview-host")).map((p) => previewRunsToPlainText(extractRunsFromPreviewParagraph(p))).join("\\n");
  window.__file = async () => __text(await buildDocumentForSave());
  window.__damage = async (how) => {
    const src = new Uint8Array(await (await fetch("docs/samples/sample.docx")).arrayBuffer());
    if (how === "ucięty") return src.slice(0, src.length >> 1);
    if (how === "pusty") return new Uint8Array(0);
    if (how === "tekst zamiast paczki") return new TextEncoder().encode("to nie jest dokument Worda");
    await ensureDocLibs();
    const z = await JSZip.loadAsync(src);
    if (how === "bez treści w środku") z.remove("word/document.xml");
    if (how === "treść urwana w połowie") { const x = await z.file("word/document.xml").async("string"); z.file("word/document.xml", x.slice(0, x.length >> 1)); }
    return z.generateAsync({ type: "uint8array" });
  };
  window.__disk = (name, bytes) => { const h = { kind: "file", name, written: null, saves: 0, queryPermission: async () => "granted", requestPermission: async () => "granted", isSameEntry: async (o) => o === h,
    getFile: async () => new File([h.written || bytes], name), createWritable: async () => { let b = null; return { write: async (x) => { b = x; }, close: async () => { h.written = b; h.saves++; }, abort: async () => {} }; } }; return h; };
  window.__asked = []; window.__answer = null;
  window.askSaveChanges = async (name) => { window.__asked.push(name); return window.__answer; };
  window.__dwbAutoDialog = (d) => { if (d.title === t("guardTitle")) { (window.__alarms ||= []).push(d.message); return null; } return true; };
  // zdarzenia, których Playwright nie umie zrobić sam: schowek i klawiatura ekranowa (autokorekta, kasowanie, dyktowanie)
  const at = () => document.activeElement;
  window.__clip = (type, text = "") => { const dt = new DataTransfer(); if (text) dt.setData("text/plain", text); const e = new ClipboardEvent(type, { clipboardData: dt, bubbles: true, cancelable: true }); at().dispatchEvent(e); return (e.clipboardData || dt).getData("text/plain"); };
  // jak przeglądarka: niezatrzymane zdarzenie robi swoje; range = [początek, koniec] podmienianego tekstu w akapicie z kursorem
  window.__soft = (inputType, text = null, range = null) => {
    const init = { inputType, bubbles: true, cancelable: true }, r = range && document.createRange();
    if (text !== null && inputType === "insertReplacementText") { init.dataTransfer = new DataTransfer(); init.dataTransfer.setData("text/plain", text); } else if (text !== null) init.data = text;
    if (r) { const w = document.createTreeWalker(docCaretParagraph(at()), NodeFilter.SHOW_TEXT); let left = 0; for (let n = w.nextNode(); n; n = w.nextNode()) { for (const [k, set] of [[0, "setStart"], [1, "setEnd"]]) if (range[k] >= left && range[k] <= left + n.length) r[set](n, range[k] - left); left += n.length; } }
    const e = new InputEvent("beforeinput", init);
    e.getTargetRanges = () => (r ? [new StaticRange(r)] : []);
    if (init.dataTransfer && !e.dataTransfer) Object.defineProperty(e, "dataTransfer", { value: init.dataTransfer });
    return at().dispatchEvent(e);
  };
  // litera z Option albo AltGr (ą, ł…): Playwright wstawia ją bez klawisza, a prawdziwa klawiatura go wysyła. Całość naraz, jak w przeglądarce.
  window.__letter = (c) => { if (at().dispatchEvent(new KeyboardEvent("keydown", { key: c, altKey: true, bubbles: true, cancelable: true })) && __soft("insertText", c)) document.execCommand("insertText", false, c); };
  window.__select = (i, from, to) => { focusParagraphAtOffset(i, from); const s = getSelection(), a = s.getRangeAt(0).cloneRange(); focusParagraphAtOffset(i, to); const b = s.getRangeAt(0); a.setEnd(b.startContainer, b.startOffset); s.removeAllRanges(); s.addRange(a); };
  window.__toasts = [];
  new MutationObserver((l) => l.forEach((m) => m.addedNodes.forEach((n) => n.querySelector && __toasts.push(n.querySelector(".toast-msg")?.textContent)))).observe(document.getElementById("toastContainer"), { childList: true, subtree: true });
})()`;

/**
 * @param {string} title
 * @param {(tools: any) => Promise<void>} body
 * @param {(keyof typeof DEVICES)[]} devices
 */
export async function suite(title, body, devices = ["komputer"]) {
  let failed = 0;
  for (const engine of engines) for (const device of devices) {
    const browser = await pw[engine].launch();
    const context = await browser.newContext({ serviceWorkers: "block", locale: "pl-PL", ...DEVICES[device] });
    await context.addInitScript(() => {
      sessionStorage.setItem("introPlayed", "true");
      // przerwa w pisaniu (1,5 s) zamyka krok Cofnij: na zajętym komputerze klawisze testu bywają wolniejsze niż ręka
      const real = Date.now.bind(Date), start = real();
      Date.now = () => Math.round(start + (real() - start) / 20);
    });
    const page = await context.newPage();
    /** @type {string[]} */ let errors = [];
    page.on("pageerror", (e) => errors.push(e.message));
    const check = (/** @type {string} */ name, /** @type {any} */ ok, /** @type {unknown} */ info = "") => { if (!ok) failed++; console.log(`${ok ? "OK  " : "FAIL"} [${engine}, ${device}] ${name}${ok ? "" : ` ${JSON.stringify(info).slice(0, 1200)}`}`); };
    const js = (/** @type {string} */ code) => page.evaluate(code);
    const until = async (/** @type {string} */ code, max = 900) => { for (let i = 0; !(await js(code)); i++) { if (i > max) throw new Error(`nie doczekano: ${code}`); await page.waitForTimeout(20); } };
    const start = async () => { errors = []; await page.goto(process.env.APP_URL || "http://127.0.0.1:7823/", { waitUntil: "load" }); await js(SHELL); };
    const idle = async () => { await js(`dwbOpenDocs._idle()`); await js(`waitInlineStructuralIdle()`); await until(`!inlineLocksPending && !dwbUndo.isBusy() && !typingHeld() && loadingOverlayEl.classList.contains("hidden")`); };
    const pick = (/** @type {string} */ name, buffer = sample("sample.docx")) => page.setInputFiles("#fileInput", { name, mimeType: MIME, buffer });
    const ready = async (/** @type {string} */ name) => { await until(`currentFileName === ${JSON.stringify(name)}`); await idle(); };
    /** Otwarty dokument w Edycji, kursor na początku akapitu, każdy z własną nazwą. */
    const open = async (/** @type {string} */ name, src = "headings-sample.docx") => { await pick(name, sample(src)); await ready(name); await edit(); };
    const edit = async () => { await js(`appFrame.setReadOnly(false)`); await until(`!inlineLocksPending && !!document.querySelector(".docx-edit-root .docx-editable-p")`); await js(`focusParagraphAtOffset(0, 0)`); };
    /** Zmiana układu strony, która stoi w połowie, aż test ją puści; `go` = to, co człowiek robi w tym czasie. */
    const duringLayout = async (/** @type {() => Promise<unknown>} */ go, at = "renderDocxPreview") => {
      await js(`__hold(${JSON.stringify(at)})`);
      await js(`(() => { window.__done = false; Promise.resolve(setViewLayoutPref(getViewLayout() === "mobile" ? "desktop" : "mobile")).then(() => { window.__done = true; }); })()`);
      await until(`window.__at`);
      await go();
      await js(`__release()`); await until(`window.__done`); await idle();
    };
    const damaged = async (/** @type {string} */ how) => Buffer.from(await js(`__damage(${JSON.stringify(how)}).then((b) => { let s = ""; b.forEach((x) => { s += String.fromCharCode(x); }); return btoa(s); })`), "base64");
    const type = async (/** @type {string} */ text, delay = 2) => { for (const part of text.match(/[\x00-\x7f]+|[^]/gu) || []) if (part > "\x7f") await js(`__letter(${JSON.stringify(part)})`); else await page.keyboard.type(part, { delay }); };
    const undoKey = (redo = false) => page.keyboard.press(redo ? "Control+Shift+z" : "Control+z");
    const tab = async (/** @type {string} */ name) => { await js(`dwbOpenDocs.switchTo(dwbOpenDocs.list().find((d) => d.name === ${JSON.stringify(name)}).id)`); await idle(); };
    const test = async (/** @type {string} */ name, /** @type {() => Promise<[any, unknown]>} */ fn) => {
      if (process.env.ONLY && !process.env.ONLY.split("|").some((w) => name.includes(w))) return;
      try { await start(); const [ok, info] = await fn(); check(name, ok && !errors.length, { info, errors }); } catch (e) { check(name, false, { e: String(e).slice(0, 700), errors }); }
    };
    await body({ engine, device, page, js, until, idle, pick, ready, open, edit, damaged, type, undoKey, tab, test, check, duringLayout });
    await browser.close();
  }
  console.log(failed ? `${title}: PADŁO ${failed}` : `${title}: OK`);
  process.exit(failed ? 1 : 0);
}
