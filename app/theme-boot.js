// @ts-check
// theme-boot.js — motyw ustawiony ZANIM strona się narysuje (bez mignięcia jasnym przy ciemnym).
// Ładowany synchronicznie w <head> (CSP nie pozwala na skrypt wpisany w HTML). Brak klucza = motyw
// systemowy; reszta (nasłuch zmiany systemu, wybór w menu ⋯) — ui-controls.js.
// Tu też zapada decyzja o intro: najwyżej raz na 12 h. Pominięte nie mignie (app.css), a film nawet się nie pobiera.
(() => {
  let pref = null;
  try { pref = localStorage.getItem("documents-workbench-theme"); } catch (_) {}
  const dark = pref === "dark" || (pref !== "light" && !!(window.matchMedia && matchMedia("(prefers-color-scheme: dark)").matches));
  document.documentElement.setAttribute("data-theme", dark ? "dark" : "light");
  // motyw wybrany ręcznie wygrywa z systemem także w pasku stanu (kolory = --bg z app.css)
  document.querySelectorAll('meta[name="theme-color"]').forEach((m) => m.setAttribute("content", dark ? "#0b1018" : "#e8ecf4"));

  let skipIntro = false;
  // osobno: zablokowany localStorage nie może zabrać pamięci tej karty
  try { skipIntro = !!sessionStorage.getItem("introPlayed"); } catch (_) {}
  try {
    const ago = Date.now() - Number(localStorage.getItem("dwb-intro-at") || NaN); // zegar cofnięty (ago < 0) = zagraj
    skipIntro ||= ago >= 0 && ago < 12 * 60 * 60 * 1000;
  } catch (_) {}
  if (skipIntro) document.documentElement.classList.add("no-intro");
  else {
    // koniec czytania strony, jeszcze przed skryptami „defer”: film rusza tak wcześnie jak dawniej z autoplay
    document.addEventListener("readystatechange", () => {
      const vid = /** @type {HTMLVideoElement | null} */ (document.getElementById("introVideo"));
      if (vid?.dataset.src) vid.src = vid.dataset.src;
    }, { once: true });
  }
})();
