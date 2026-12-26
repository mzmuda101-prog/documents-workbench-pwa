// @ts-check
// doc-password.js — pliki .docx z hasłem: okno hasła, odszyfrowanie przy otwarciu, szyfrowanie przy zapisie.
//
// Hasło żyje tylko tutaj (dokument na wierzchu) i w karcie w tle (open-docs.js, d.lock): w pamięci, nigdy na
// dysku, w dzienniku ani w zgłoszeniu błędu. Po przeładowaniu trzeba je wpisać ponownie.
// Kto zostawia coś z dokumentu na urządzeniu albo wypuszcza plik, pyta najpierw tutaj:
//   lock()      — czy dokument na wierzchu ma hasło (null = zwykły plik),
//   seal()      — bajty do zapisu; ostatni krok, po strażnikach; błąd = nic nie zapisywać,
//   okPlain()   — zgoda na świadomą kopię bez hasła (eksport, druk).
// Liczy klocek Rust/WASM w Workerze (lib/office-crypt, źródła w rust/office-crypt), ładowany przy pierwszym takim pliku.

/** @typedef {{ readonly password: string }} DocLock */

const dwbPass = (() => {
  /** @type {DocLock | null} */
  let now = null;
  let gaveUp = false; // ostatnie okno hasła zamknięte przez „Anuluj”
  /** @type {Worker | null} */
  let worker = null;
  let seq = 0;
  const SILENT_S = 30; // tyle sekund bez żadnej odpowiedzi = Worker stanął
  let silent = 0;
  let watch = 0;
  /** @type {Map<number, { resolve: (out: Uint8Array<ArrayBuffer>) => void, reject: (e: Error) => void }>} */
  const waiting = new Map();

  document.addEventListener("dwb:doc-loading", () => { gaveUp = false; }); // „Anuluj” dotyczy tylko bieżącego otwierania

  /** @param {string} code @param {string} [message] */
  const failure = (code, message) => Object.assign(new Error(message || code), { code });
  function stopWorker() { // następna próba zaczyna od nowego Workera (np. plik klocka nie doszedł bez sieci)
    worker?.terminate();
    worker = null;
    for (const job of waiting.values()) job.reject(failure("failed"));
    waiting.clear();
    heard();
  }
  function heard() {
    silent = 0;
    if (!waiting.size) { clearInterval(watch); watch = 0; }
  }
  // liczone tyknięciami, nie zegarem: uśpiona karta (telefon w kieszeni) nie udaje, że Worker stanął
  const tick = () => { if (++silent >= SILENT_S) stopWorker(); };
  function startWorker() {
    const w = new Worker(`lib/office-crypt/worker.mjs?v=${encodeURIComponent(lazyAssetVersion())}`, { type: "module", name: "dwb-office-crypt" });
    w.onmessage = ({ data }) => {
      const job = waiting.get(data.id);
      waiting.delete(data.id);
      heard();
      if (data.out) job?.resolve(data.out);
      else job?.reject(failure(data.code, data.message));
      if (data.code === "failed") stopWorker();
    };
    w.onerror = w.onmessageerror = stopWorker;
    return w;
  }
  /** @param {"decrypt" | "encrypt"} op @param {Uint8Array} bytes @param {string} password @returns {Promise<Uint8Array<ArrayBuffer>>} */
  function run(op, bytes, password) {
    return new Promise((resolve, reject) => {
      const id = ++seq;
      worker ||= startWorker();
      waiting.set(id, { resolve, reject });
      watch ||= setInterval(tick, 1000);
      try { worker.postMessage({ id, op, bytes, password }); } catch (e) { waiting.delete(id); heard(); reject(e); }
    });
  }
  const REASONS = { unsupported: "passUnsupported", damaged: "passDamaged", "not-encrypted": "passDamaged", "too-large": "passTooLarge" };
  /** @param {any} e */
  const why = (e) => t(REASONS[e?.code] || "passFailed");

  // Pyta o hasło aż do skutku albo Anuluj. null = nie otwarto; powód (oprócz Anuluj) dostaje tell.
  // docBound: pytanie dotyczy dokumentu na wierzchu i znika razem z nim.
  /** @param {Uint8Array} bytes @param {string} name @param {(message: string) => void} tell @param {{ docBound?: boolean }} [opts] @returns {Promise<{ bytes: Uint8Array<ArrayBuffer>, lock: DocLock } | null>} */
  async function unlock(bytes, name, tell, { docBound = false } = {}) {
    /** @type {Uint8Array<ArrayBuffer> | null} */
    let zip = null;
    let password = ""; // to, które naprawdę otworzyło plik
    /** @type {any} */
    let error = null;
    const serial = dwbDocSerial;
    // bez hasła klocek mówi, czy to w ogóle da się otworzyć: o hasło do zepsutego pliku nie pytamy
    await run("decrypt", bytes, "").catch((e) => { if (e.code !== "password-required") error = e; });
    if (docBound && serial !== dwbDocSerial) return null; // okna jeszcze nie było, więc nie miało co zniknąć
    if (!error) {
      const answer = await appDialog({
        title: t("passTitle"),
        message: t("passMsg", { name }),
        input: { type: "password", label: t("passLabel") },
        docBound,
        actions: [{ label: t("passOpen"), value: true, kind: "primary" }, { label: t("dlgCancel"), value: null, kind: "secondary" }],
        check: async (/** @type {string} */ typed) => {
          if (!typed) return t("passEmpty");
          error = null;
          try { zip = await run("decrypt", bytes, typed); password = typed; } catch (e) {
            if (/** @type {any} */ (e).code === "wrong-password") return t("passWrong");
            error = e;
          }
          return "";
        },
      });
      if (answer == null) { gaveUp = true; return null; }
      if (zip) {
        await checkDocxZipSafety(zip); // przed rozpakowaniem do sprawdzenia sum
        // format z Worda 2007 nie ma własnej sumy kontrolnej: podmienione bajty widać dopiero po sumach w ZIP
        try {
          await window.JSZip.loadAsync(zip, { checkCRC32: true });
          return { bytes: zip, lock: Object.freeze({ password }) };
        } catch (_) { error = failure("damaged"); }
      }
    }
    log(`Plik z hasłem: ${error?.code || "failed"}`, "warn");
    tell(why(error));
    return null;
  }

  /** @param {Uint8Array} bytes @param {DocLock | null} lock */
  const seal = async (bytes, lock) => {
    if (!lock) return bytes;
    try { return await run("encrypt", bytes, lock.password); } catch (e) {
      throw Object.assign(failure("seal", /** @type {any} */ (e)?.code || "failed"), { seal: true });
    }
  };
  /** @param {any} data @param {DocLock} lock */
  const sealData = (data, lock) => seal(new TextEncoder().encode(JSON.stringify(data, (_, v) => (v instanceof Uint8Array ? { $bytes: Array.from(v) } : v))), lock);
  /** @param {Uint8Array} bytes @param {DocLock} lock */
  const open = (bytes, lock) => run("decrypt", bytes, lock.password);
  /** @param {Uint8Array} bytes @param {DocLock} lock */
  const openData = async (bytes, lock) => JSON.parse(new TextDecoder().decode(await open(bytes, lock)), (_, v) => (v?.$bytes ? Uint8Array.from(v.$bytes) : v));

  // Świadoma kopia bez hasła. Zwykły plik: bez pytania.
  async function okPlain() {
    if (!now) return true;
    const serial = dwbDocSerial;
    const ok = await appConfirm(t("passCopyMsg"), { title: t("passCopyTitle"), ok: t("passCopyOk"), docBound: true });
    return !!ok && serial === dwbDocSerial;
  }

  return {
    unlock, seal, sealData, open, openData, okPlain,
    lock: () => now,
    /** Tylko dla documentReplaced(): hasło zmienia się razem z treścią. @param {DocLock | null} lock */
    setLock(lock) { now = lock; },
    gaveUp: () => gaveUp,
  };
})();
