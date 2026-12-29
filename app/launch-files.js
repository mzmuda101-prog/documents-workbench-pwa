// @ts-check
// launch-files.js — otwieranie pliku „z zewnątrz”: Otwórz za pomocą / Udostępnij.
//
// Windows / macOS / ChromeOS (zainstalowana aplikacja w Chrome / Edge): manifest.json
// `file_handlers` wpisuje aplikację do „Otwórz za pomocą” dla .docx. Plik przychodzi przez
// launchQueue jako UCHWYT — więc „Zapisz” może zapisać prosto do oryginału (po zgodzie
// przeglądarki). `launch_handler: focus-existing` = ikona i plik wracają do otwartego okna (bez niego Android zaczynał
// od nowa); plik dochodzi jako nowa karta, więc niezapisane zmiany nie przepadają.
//
// Android (zainstalowana aplikacja w Chrome): manifest `share_target` = pozycja w menu
// „Udostępnij”. System wysyła plik POST-em na ./share-target; sw.js go odkłada do cache
// i przekierowuje na ./?open=shared — tu go odbieramy. To KOPIA (bez zapisu do oryginału).
//
// iPhone / iPad i Safari: nie obsługują żadnego z tych mechanizmów — kod nic tam nie robi.

const LAUNCH_SHARE_CACHE = "docs-wb-share";
const LAUNCH_SHARE_KEY = "./__shared-file";

function initFileLaunch() {
  if ("launchQueue" in window && window.LaunchParams && "files" in window.LaunchParams.prototype) {
    window.launchQueue.setConsumer(async (params) => {
      const handles = (params?.files || []).filter((h) => h.kind === "file");
      if (!handles.length) { openLaunchUrl(params?.targetURL); return; }
      if (typeof confirmDiscardChanges === "function" && !confirmDiscardChanges()) return;
      try {
        const items = [];
        for (const handle of handles) {
          const file = await handle.getFile();
          items.push(detectFileType(file.name, file.type) !== "docx" ? { file } : { file, handle });
        }
        if (typeof openDocumentFiles === "function") await openDocumentFiles(items);
        else await ingestFile(items[0].file, items[0].handle ? { handle: items[0].handle } : {});
      } catch (e) {
        log(String(e?.message || e), "error");
        toast(t("openExternalFailed"), "error", { details: e?.message });
      }
    });
  }
  const open = launchedAt.searchParams.get("open");
  if (open) history.replaceState(null, "", location.pathname); // odświeżenie strony nie otwiera pliku drugi raz
  if (open === "shared") openSharedFile();
  // uruchomienie, które tylko podniosło okno i nie dało znać: plik mógł zostać w schowku sw.js
  document.addEventListener("visibilitychange", () => { if (document.visibilityState === "visible") openSharedFile(); });
}

// Adres, z którym system podniósł działające okno (focus-existing nie przeładowuje strony). Pierwsze zgłoszenie po starcie
// to ten sam adres, który strona właśnie obsłużyła sama.
const launchedAt = new URL(location.href);
let launches = 0;
/** @param {string} [target] */
async function openLaunchUrl(target) {
  if (!target) return;
  const url = new URL(target, location.href);
  const share = (/** @type {URL} */ u) => u.searchParams.get("open") === "shared" || u.pathname.endsWith("/share-target");
  const sample = url.searchParams.get("sample");
  const own = !launches++ && (url.href === launchedAt.href || (share(url) && share(launchedAt)));
  if (own) return;
  if (share(url)) {
    if (!(await openSharedFile()) && Date.now() - sharedAt > 10000) toast(t("sharedMissing"), "warning");
  } else if (sample) loadSampleDocument(sample);
}

/** @type {Promise<any>} */
let sharing = Promise.resolve(); // po kolei: dwa sygnały o tym samym pliku nie otwierają go dwa razy
let sharedAt = 0;
/** @returns {Promise<boolean>} czy był jakiś plik */
function openSharedFile() { return (sharing = sharing.then(takeShared)); }

async function takeShared() {
  if (!("caches" in window)) return false;
  try {
    if (!(await caches.has(LAUNCH_SHARE_CACHE))) return false;
    const cache = await caches.open(LAUNCH_SHARE_CACHE);
    const items = [];
    for (let i = 0; i < 12; i++) {
      const key = i ? `${LAUNCH_SHARE_KEY}-${i}` : LAUNCH_SHARE_KEY;
      const res = await cache.match(key);
      if (!res) continue; // pierwszy mogło już wziąć inne okno
      const name = decodeURIComponent(res.headers.get("X-File-Name") || "") || "dokument.docx";
      const blob = await res.blob();
      if (!(await cache.delete(key))) continue;
      items.push({ file: new File([blob], name, { type: blob.type || "application/vnd.openxmlformats-officedocument.wordprocessingml.document" }) });
    }
    if (!items.length) return false;
    sharedAt = Date.now();
    // Udostępnienie przychodzi POST-em, który może wysłać też dowolna strona (formularz z plikiem),
    // a service worker nie odróżni go od systemowego „Udostępnij” — bez pytania obca strona
    // otwierała w aplikacji swój plik pod dowolną nazwą (audyt bezpieczeństwa 6.11).
    if (!(await appConfirm(t("openSharedConfirm", { name: items.map((x) => x.file.name).join("”, „") }), { title: t("openSharedTitle"), ok: t("openSharedOk") }))) return true;
    if (typeof confirmDiscardChanges === "function" && !confirmDiscardChanges()) return true;
    if (typeof openDocumentFiles === "function") await openDocumentFiles(items);
    else await ingestFile(items[0].file);
    return true;
  } catch (e) {
    log(String(e?.message || e), "error");
    toast(t("openExternalFailed"), "error", { details: e?.message });
    return true;
  }
}

// Po DOMContentLoaded: moduły (Cofnij, Recenzja, Formularz) podpinają się wtedy pod ingestFile.
if (document.readyState === "loading") document.addEventListener("DOMContentLoaded", initFileLaunch);
else initFileLaunch();
