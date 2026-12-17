// Chargé dans <head>, avant l'affichage : applique le thème tout de suite (pas de flash).
// Choix mémorisé par le bouton soleil / lune, sinon thème du système.
(function () {
  var saved = null;
  try { saved = localStorage.getItem("theme"); } catch (e) { /* stockage indisponible */ }
  var dark = saved ? saved === "dark" : window.matchMedia && matchMedia("(prefers-color-scheme: dark)").matches;
  document.documentElement.dataset.theme = dark ? "dark" : "light";
})();
