// Pages de la Base FDV : une feuille du classeur par page (fdv.html#info-cdc, fdv.html#fdv…) et la page Exporter.
// Le moteur de calcul est chargé une fois ; changer de feuille ne recharge rien.

const E = {
  modele: null, ch: null, moteur: null,
  matching: {},                     // {cle: valeur} des lignes du matching dans equipements
  grille: null, feuille: null,
  annuler: [], refaire: [],         // [{feuille, l, c, avant, apres}]
  aEnregistrer: {}, envoi: null, minuterie: null,
};
const NIVEAUX = "Info CDC", EQUIPEMENTS = "equipements", PARAMS = "Paramètres";
const COEFS = ["C46", "C47", "C48", "C49"];
const MONO = "FDV!F4", MULTI = "FDV!F5", SOFT_FM = PARAMS + "!B15", PRISE_EN_CHARGE = PARAMS + "!B39";

const feuille = nom => E.modele.feuilles.find(f => f.nom === nom);
const caseNiveau = (nom, l, c) => nom === NIVEAUX && l >= 20 && l <= 29 && c >= 8 && c <= 11;  // H20:K29
const formuleNiveau = c => "=Niveau" + (c - 7);

// ------------------------------------------------------------------ contenu des cellules
function origine(cle) {  // ce que contient la cellule tant que l'utilisateur n'y a rien saisi
  if (cle in E.matching) return E.matching[cle];
  const k = cle.lastIndexOf("!"), x = feuille(cle.slice(0, k)).cellules[cle.slice(k + 1)];
  return x ? x[2] || x[0] : null;
}
const contenu = cle => cle in E.ch.cellules ? E.ch.cellules[cle] : origine(cle);
// Heures/an calculées de la FDV qu'on peut remplacer par un nombre (vide : retour au calcul). Même liste que classeur.py.
// Liste fournie par le serveur (classeur.REMPLACABLES).
const remplacable = (nom, a) => ((E.modele && E.modele.remplacables || {})[nom] || []).includes(a);
const formuleOrigine = (nom, a) => (feuille(nom).cellules[a] || [])[2];
function verrouillee(nom, l, c) {
  const a = adresse(l, c), x = feuille(nom).cellules[a];
  return !!(x && x[2]) && !caseNiveau(nom, l, c) && !remplacable(nom, a);
}
const styleDe = (nom, a) => { const x = feuille(nom).cellules[a]; return x ? E.modele.styles[x[1]] : { n: "General" }; };

function chargeMatching() {
  E.matching = {};
  E.ch.lignes.forEach((ligne, i) => E.modele.import.forEach(([col], k) => { E.matching[`${EQUIPEMENTS}!${col}${i + 2}`] = ligne[k]; }));
}
function construitMoteur() {
  Moteur.formulesAutorisees = new Set(Object.entries(E.modele.remplacables || {}).flatMap(([n, as]) => as.map(a => formuleOrigine(n, a))));
  E.moteur = new Moteur(E.modele, [...new Set([...Object.keys(E.matching), ...Object.keys(E.ch.cellules)])], contenu);
}

// ------------------------------------------------------------------ cas particuliers des feuilles
// Cases à cocher : [valeur cochée, valeur décochée]
function coche(nom, a) {
  const m = /^B(\d+)$/.exec(a), l = m ? +m[1] : 0;
  if (nom === PARAMS && ((l >= 9 && l <= 12) || (l >= 17 && l <= 37))) return ["Oui", "Non"];
  if (nom === "FDV" && (a === "F4" || a === "F5")) return ["X", null];
  return null;
}
// Paramètres : le détail n'apparaît que si la prestation est à « Oui »
function masquee(nom, l) {
  if (nom !== PARAMS) return false;
  return (l >= 16 && l <= 37 && E.moteur.lire(SOFT_FM) !== "Oui") || ((l === 40 || l === 41) && E.moteur.lire(PRISE_EN_CHARGE) !== "Oui");
}
function annotations(nom) {
  if (nom === NIVEAUX) {  // coefficients : le pourcentage recommandé est celui du template
    return COEFS.map(a => {
      const cle = `${NIVEAUX}!${a}`, conseil = feuille(nom).cellules[a][0], matching = (E.ch.coefs_matching || {})[cle];
      const ecart = matching !== undefined && Math.abs(matching - (Number(E.moteur.lire(cle)) || 0)) > 1e-9;
      return { a: "D" + a.slice(1), html: `recommandé : ${formate(conseil, "0.##%")}` +
        (ecart ? ` · saisi au matching : ${formate(matching, "0.##%")}` : "") };
    });
  }
  if (nom === PARAMS) {  // fourchette lue dans le texte du template (A41), selon le type de marché de la FDV
    const type = E.moteur.lire(MONO) === "X" ? "mono" : E.moteur.lire(MULTI) === "X" ? "multi" : null;
    if (!type) return [{ a: "C40", html: `<a href="#fdv">Cochez d'abord Mono site ou Multi site dans la FDV</a>` }];
    const m = new RegExp(type + "-site\\s*(\\d+)\\s*[–-]\\s*(\\d+)\\s*%", "i").exec(feuille(nom).cellules.A41[0] || "");
    return m ? [{ a: "C40", html: `${type}-site, recommandé : ${m[1]} à ${m[2]} %` }] : [];
  }
  return [];
}
function choix(nom, a) {
  const [l, c] = position(a), cle = `${nom}!${a}`;
  if (caseNiveau(nom, l, c)) {
    const actuel = contenu(cle), auto = formuleNiveau(c);
    return [{ v: "Oui", texte: "Oui", actuel: actuel === "Oui" }, { v: "Non", texte: "Non", actuel: actuel === "Non" },
      { v: auto, texte: `auto (suit Niveau ${c - 7} : ${E.moteur.lire(`${NIVEAUX}!C${12 + c}`)})`, actuel: actuel === auto }];
  }
  const r = feuille(nom).validations[a];
  if (!r || r.type !== "liste") return null;
  return (r.choix || E.moteur.plage(r.ref)).filter(v => !estVide(v)).map(v => ({ v, texte: String(v), actuel: v === E.moteur.lire(cle) }));
}

// ------------------------------------------------------------------ saisie
class Refus extends Error {}

// Vérifie une valeur avant de l'écrire (le serveur refait les mêmes contrôles)
function controle(nom, a, v) {
  const [l, c] = position(a), k = coche(nom, a), texte = x => String(x).trim().toLowerCase();
  if (remplacable(nom, a)) {
    const f = formuleOrigine(nom, a);
    if (v === null || v === f) return f;
    if (typeof v === "number" && v >= 0) return v;
    throw new Refus("Entrez un nombre positif (laissez vide pour revenir au calcul).");
  }
  if (k) {
    const oui = k.find(x => texte(x ?? "") === texte(v ?? ""));
    if (oui !== undefined) return oui;
    throw new Refus("Cette case se coche ou se décoche.");
  }
  const options = choix(nom, a);
  if (options) {
    if (caseNiveau(nom, l, c) && (v === null || texte(v) === "auto")) return formuleNiveau(c);
    if (v === null) return null;
    const x = options.find(o => texte(o.v) === texte(v));
    if (x) return x.v;
    throw new Refus(`Choisissez une valeur de la liste : ${options.map(o => caseNiveau(nom, l, c) && o.v[0] === "=" ? "auto" : o.texte).join(", ")}.`);
  }
  const r = feuille(nom).validations[a];
  if (r && r.type === "nombre" && v !== null && !(typeof v === "number" && v >= r.min && v <= r.max)) {
    throw new Refus(`Entrez un nombre entre ${r.min} et ${r.max}${r.max === 24 ? " (7,5 pour 7 h 30)" : ""}.`);
  }
  return v;
}

// cellules : [[ligne, colonne, texte ou valeur, est-ce un texte tapé ou collé ?]]
function ecrit(cellules, { plusieurs = false } = {}) {
  const f = feuille(E.feuille), avant = {}, apres = {};
  let verrous = 0, dehors = 0, refus = 0, raison = "";
  for (const [l, c, brut, estTexte] of cellules) {
    const a = adresse(l, c), cle = `${f.nom}!${a}`;
    if (l > f.lignes || c > f.colonnes) { if (!estVide(brut)) dehors++; continue; }
    const m = E.grille.fusion(l, c);
    if (m && (m[1] !== l || m[0] !== c)) { if (!estVide(brut)) dehors++; continue; }
    if (verrouillee(f.nom, l, c)) { verrous++; continue; }
    let v;
    try { v = controle(f.nom, a, estTexte ? lit(brut, styleDe(f.nom, a).n) : estVide(brut) ? null : brut); }
    catch (e) { refus++; raison = e.message; continue; }
    if (contenu(cle) === v) continue;
    avant[cle] = contenu(cle); apres[cle] = v;
  }
  // Type de marché : cocher l'un décoche l'autre
  for (const [x, y] of [[MONO, MULTI], [MULTI, MONO]]) {
    if (apres[x] === "X" && contenu(y) !== null && !(y in apres)) { avant[y] = contenu(y); apres[y] = null; }
  }
  if (Object.keys(apres).length) {
    E.annuler.push({ feuille: f.nom, l: E.grille.a.l, c: E.grille.a.c, avant, apres });
    if (E.annuler.length > 200) E.annuler.shift();
    E.refaire = [];
    applique(apres);
  }
  const s = n => n > 1 ? "s" : "";
  if (!plusieurs) {
    if (refus) avis(raison);
    else if (verrous) avis("Cette cellule contient une formule : elle est verrouillée.");
  } else if (verrous || refus || dehors) {
    avis([verrous ? `${verrous} cellule${s(verrous)} verrouillée${s(verrous)} (formule${s(verrous)}) non modifiée${s(verrous)}` : "",
      refus ? `${refus} valeur${s(refus)} refusée${s(refus)} (${raison})` : "",
      dehors ? `${dehors} valeur${s(dehors)} hors des cellules de la feuille` : ""].filter(Boolean).join(" · "));
  }
}

function applique(changements) {
  for (const [cle, v] of Object.entries(changements)) {
    if (v === origine(cle)) delete E.ch.cellules[cle]; else E.ch.cellules[cle] = v;
    E.aEnregistrer[cle] = v;
  }
  E.moteur.ecrit(changements);
  if (E.grille) { E.grille.rafraichit(); montreCellule(); } else if (typeof rafraichitApp === "function") rafraichitApp();
  if ("FDV!C6" in changements) {  // le nom du client : titre de l'onglet et liste des chiffrages
    document.title = titre();
    const o = $("#chiffrage").selectedOptions[0];
    if (o) o.textContent = o.textContent.replace(/^.*? – /, `${contenu("FDV!C6") || "Sans nom"} – `);
  }
  programme();
  montreBoutons();
}
function rejoue(de, vers, sens) {
  const x = de.pop();
  if (!x) return;
  vers.push(x);
  const autreOnglet = x.vue === "reglages" && x.onglet !== E.onglet;
  if (x.vue && (x.vue !== E.vue || autreOnglet)) {  // retour à l'étape (et à l'onglet) où la saisie a été faite
    E.onglet = x.onglet || E.onglet;
    history.replaceState(null, "", "#" + x.vue); ouvreEtape(x.vue);
  }
  applique(x[sens]);
  if (E.vue === "reglages" && E.onglet === "prestations") {  // des lignes du catalogue ont pu apparaître ou disparaître
    rendPrestations($("#reglage")); rafraichitApp();
  }
}
const annule = () => rejoue(E.annuler, E.refaire, "avant");
const refait = () => rejoue(E.refaire, E.annuler, "apres");

// ------------------------------------------------------------------ enregistrement automatique
function statut(txt, cls = "") { const e = $("#statut"); e.textContent = txt; e.className = "etat " + cls; }
function programme(delai = 500) { clearTimeout(E.minuterie); statut("Enregistrement…"); E.minuterie = setTimeout(enregistre, delai); }
async function enregistre() {
  clearTimeout(E.minuterie);
  if (E.envoi) { await E.envoi; }
  const lot = E.aEnregistrer;
  if (!Object.keys(lot).length) return true;
  E.aEnregistrer = {};
  E.envoi = api(`/fdv/${E.ch.id}/cellules`, { method: "PUT", body: { cellules: lot } });
  try { await E.envoi; E.envoi = null; statut(Object.keys(E.aEnregistrer).length ? "Enregistrement…" : "Enregistré"); return true; }
  catch (e) {
    E.envoi = null;
    if (e.status === 0 || e.status >= 500) {  // réseau ou serveur : on garde tout et on réessaie
      E.aEnregistrer = { ...lot, ...E.aEnregistrer };
      programme(3000); statut("Non enregistré, nouvel essai…", "warn");
    } else { statut("Non enregistré", "warn"); showError($("#messages"), e, "Saisie refusée par le serveur"); }
    return false;
  }
}
window.addEventListener("pagehide", () => {
  if (Object.keys(E.aEnregistrer).length) {
    fetch(`/api/fdv/${E.ch.id}/cellules`, { method: "PUT", keepalive: true, headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ cellules: E.aEnregistrer }) });
  }
});

// ------------------------------------------------------------------ messages
let _avis = null;
function avis(txt) {
  const e = $("#avis");
  e.textContent = txt; e.classList.add("on");
  clearTimeout(_avis); _avis = setTimeout(() => e.classList.remove("on"), Math.max(4000, txt.length * 60));
}
const titre = () => `${(etapeDe(E.vue) || { titre: "Mode d'emploi" }).titre} · ${contenu("FDV!C6") || "Base FDV"}`;

// ------------------------------------------------------------------ feuille affichée
function montreCellule() {
  const g = E.grille, { l, c } = g.a, a = adresse(l, c), v = verrouillee(E.feuille, l, c), barre = $("#formule");
  $("#adresse").textContent = a;
  $("#verrou").innerHTML = v ? icon("lock") : "";
  $("#verrou").title = v ? "Formule verrouillée" : "";
  barre.readOnly = v || !!coche(E.feuille, a);
  barre.value = v ? feuille(E.feuille).cellules[a][2] : edition(l, c);
}
function edition(l, c) {
  const a = adresse(l, c), v = contenu(`${E.feuille}!${a}`);
  return caseNiveau(E.feuille, l, c) && String(v)[0] === "=" ? "auto" : texteEdition(v, styleDe(E.feuille, a).n);
}
const cleZoom = nom => "zoom_" + feuille(nom).cle;
function zoomAjuste(f) {
  const place = $("#grille").clientWidth - ENTETE_L - 18, w = f.largeurs.reduce((a, b) => a + b, 0);
  return Math.max(.6, Math.min(1, Math.floor(place / w * 100) / 100));
}
function regleZoom(z, garde = true) {
  z = Math.max(.4, Math.min(2, Math.round(z * 100) / 100));
  if (garde) localStorage.setItem(cleZoom(E.feuille), z);
  if (E.grille.z !== z) E.grille.zoom(z);
  $("#zoom").textContent = Math.round(z * 100) + " %";
}

function ouvreFeuille(nom) {
  if (E.feuille === nom && E.grille) return;
  fermeExport();
  if (E.grille) E.grille.ferme();
  E.feuille = nom;
  $("#vue-feuille").hidden = false;
  const f = feuille(nom), zoom = Number(localStorage.getItem(cleZoom(nom))) || zoomAjuste(f);
  E.grille = new Grille($("#grille"), {
    modele: E.modele, feuille: f, zoom,
    valeur: (l, c) => E.moteur.valeur(nom, l, c),
    verrouillee: (l, c) => verrouillee(nom, l, c),
    edition,
    masquee: nom === PARAMS ? l => masquee(nom, l) : null,
    coche: a => coche(nom, a),
    choix: a => choix(nom, a),
    annotations: () => annotations(nom),
    marque: (l, c) => caseNiveau(nom, l, c) && String(contenu(`${nom}!${adresse(l, c)}`))[0] === "=" ? "auto" : "",
    ecrit, annule, refait, avis,
    frappe: txt => { $("#formule").value = txt; },
    selection: () => { if (E.grille) montreCellule(); },
  });
  $("#zoom").textContent = Math.round(zoom * 100) + " %";
  montreCellule();
  E.grille.prendsFocus();
  document.title = titre();
  marqueNav(f.cle);
}
function marqueNav(cle) {
  document.querySelectorAll(".side a").forEach(a => {
    if (a.getAttribute("href") === "fdv.html#" + cle) a.setAttribute("aria-current", "page"); else a.removeAttribute("aria-current");
  });
}
function route() {
  const cle = location.hash.slice(1) || "recapitulatif";
  if (cle === "exporter") { ouvreExport(); return; }
  const f = E.modele.feuilles.find(x => x.cle === cle && !x.cachee);
  if (f) ouvreFeuille(f.nom); else location.hash = "recapitulatif";
}

// ------------------------------------------------------------------ barre d'outils
function montreBoutons() {
  $("#annuler").disabled = !E.annuler.length; $("#refaire").disabled = !E.refaire.length;
  const maj = $("#maj"), session = E.ch.session_id || getSessionId();
  maj.hidden = !session;
  maj.classList.toggle("primary", E.ch.matching_modifie || (!E.ch.session_id && !!session));
  maj.title = E.ch.matching_modifie ? "Le matching a changé depuis la dernière mise à jour" : "Réécrit les colonnes d'import avec l'état actuel du matching";
}
async function montreListe() {
  const select = $("#chiffrage"), tous = await api("/fdv");
  select.innerHTML = tous.map(c => {
    const d = new Date(c.modifie_le);
    return `<option value="${esc(c.id)}" ${c.id === E.ch.id ? "selected" : ""}>${esc(c.client || "Sans nom")} – ${d.toLocaleDateString("fr-FR")} ` +
      `${d.toLocaleTimeString("fr-FR", { hour: "2-digit", minute: "2-digit" })} (${c.lignes} lignes)</option>`;
  }).join("");
  E.sessions = Object.fromEntries(tous.map(c => [c.id, c.session_id]));
}
async function ouvreChiffrage(id, session) {
  if (!await enregistre()) return;
  localStorage.setItem("chiffrage_id", id);
  if (session && session !== getSessionId()) selectSession(session);
  if (!session) localStorage.setItem("session_id", "");
  E.aEnregistrer = {};
  location.reload();
}
async function metAJour() {
  if (!await enregistre()) return;
  const session = E.ch.session_id || getSessionId();
  try {
    if (!await majEquipements(E.ch.id, session)) return;
    flash("Feuille equipements mise à jour avec le matching.");
    sessionStorage.setItem("position", JSON.stringify([E.feuille]));
    location.reload();
  } catch (e) { showError($("#messages"), e); }
}
async function telecharge(url, message, sortie) {
  sortie.innerHTML = "";
  const fin = busy(message);
  try {
    if (!await enregistre()) return;
    const res = await fetch(url);
    if (!res.ok) {
      let msgs = [`Erreur ${res.status}`];
      try { msgs = (await res.json()).messages || msgs; } catch (e) { /* pas de JSON */ }
      throw new ApiError(msgs, res.status);
    }
    const a = document.createElement("a"), nom = /filename\*=UTF-8''([^;]+)/.exec(res.headers.get("Content-Disposition") || "");
    a.href = URL.createObjectURL(await res.blob());
    a.download = nom ? decodeURIComponent(nom[1]) : "chiffrage";
    document.body.append(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 10000);
  } catch (e) { showError(sortie, e); }
  finally { fin(); }
}

// ------------------------------------------------------------------ page Exporter
let apercu = null, demande = 0;
function fermeExport() {
  demande++;
  if (apercu) { apercu.ferme(); apercu = null; }
  $("#vue-export").hidden = true;
}
async function ouvreExport() {
  if (E.grille) { E.grille.ferme(); E.grille = null; }
  fermeExport();
  E.feuille = null;
  const vue = $("#vue-export"), page = $("#export"), moi = ++demande;
  vue.hidden = false;
  document.title = titre(); marqueNav("exporter");
  page.innerHTML = `<div class="attente"><span class="spinner"></span>Excel calcule le fichier (10 à 30 secondes)…</div>`;
  try {
    if (!await enregistre()) { page.innerHTML = message("error", "Les dernières saisies ne sont pas enregistrées : réessayez dans un instant."); return; }
    const r = await api(`/fdv/${E.ch.id}/recalculer`, { method: "POST" });
    if (moi !== demande) return;
    montreExport(page, r, moi);
  } catch (e) { if (moi === demande) showError(page, e); }
}
function montreExport(page, r, moi) {
  const lire = cle => { const { nom, l1, c1 } = zone(cle); return (r.valeurs[nom] || {})[adresse(l1, c1)]; };
  const eq = r.valeurs[EQUIPEMENTS] || {};
  let comptees = 0, nonValidees = 0, exclues = 0;
  for (let l = 2; l <= E.modele.lignes_max + 1; l++) {
    if (estVide(eq["A" + l]) && estVide(eq["B" + l]) && estVide(eq["C" + l])) continue;
    if (eq["AF" + l] === 1) comptees++; else if (/^non valid/i.test(eq["AA" + l] || "")) nonValidees++; else exclues++;
  }
  const { total, ecarts } = compare(E.moteur, E.modele, r.valeurs);
  const euros = v => typeof v === "number" ? formate(v, '#,##0.00" €"') : String(v ?? "");
  const nombre = (v, f, u) => typeof v === "number" ? formate(v, f) + u : String(v ?? "");
  const court = v => typeof v === "number" ? nombreGeneral(v) : v === null || v === undefined || v === "" ? "(vide)" : String(v);
  const feuilles = E.modele.feuilles.filter(f => !f.cachee);
  page.innerHTML = `
    ${typeof manques === "function" ? `<section class="carte">${htmlManques(manques())}</section>` : ""}
    <section class="resume" aria-label="Résumé">
      ${[["Client", lire("FDV!C6") || "(à saisir dans la FDV)"], ["Date", new Date().toLocaleDateString("fr-FR")],
        ["Prix de vente HT", euros(lire("FDV!M75"))], ["Dépenses directes", euros(lire("FDV!M71"))],
        ["Heures œuvrant / an", nombre(lire("Analyse!D27"), "#,##0.0", " h")], ["Effectif estimé", nombre(lire("Analyse!E8"), "0", "")],
        ["Équipements comptés", comptees], ["Non validés", nonValidees], ["Exclus", exclues]]
        .map(([n, v]) => `<div><span>${n}</span><b>${esc(v)}</b></div>`).join("")}
    </section>
    <p class="caption">Exclus : non pris en compte, sans équipement choisi, ou Piscine / Biomasse / Industrie / Data center à « Non » dans Paramètres.</p>
    ${ecarts.length
      ? msgBox("warning", `<b>${ecarts.length} cellule(s) diffèrent entre l'écran et le fichier.</b> Le fichier fait foi (calculé par Excel) ;
          vérifiez ces cellules avant l'envoi.<details><summary>Voir les cellules</summary>${dataTable(["Feuille", "Cellule", "À l'écran", "Dans le fichier"],
          ecarts.slice(0, 200).map(e => [e.feuille, e.cellule, court(e.navigateur), court(e.fichier)]))}</details>`)
      : message("success", `Le fichier donne les mêmes résultats que l'écran (${formate(total, "#,##0")} formules comparées).`)}
    <section class="apercu-cadre">
      <div class="apercu-titre"><h2>Aperçu du fichier</h2><span class="caption">${esc(r.excel)}</span></div>
      <div class="xl-tabs" role="tablist" aria-label="Feuilles">${feuilles.map((f, i) =>
        `<button type="button" class="xl-tab" role="tab" data-i="${i}">${esc(f.nom)}</button>`).join("")}</div>
      <div id="apercu" class="apercu"></div>
    </section>
    <div class="sorties">
      <div class="sortie"><div><h2>Excel</h2><p class="caption">Base FDV complète : formules, listes, commentaires et graphiques conservés.</p>
        <button type="button" class="primary" id="dl-excel">${icon("download")}Télécharger l'Excel</button></div></div>
      <div class="sortie"><div id="vignette" class="vignette"><span class="spinner"></span></div>
        <div><h2>PDF</h2><p class="caption">FDV et Récapitulatif.</p>
        <button type="button" class="primary" id="dl-pdf">${icon("download")}Télécharger le PDF</button></div></div>
    </div><div id="erreurs-export"></div>`;
  const onglets = [...page.querySelectorAll(".xl-tab")];
  const montre = i => {
    onglets.forEach((b, k) => { b.setAttribute("aria-selected", k === i); b.tabIndex = k === i ? 0 : -1; });
    if (apercu) apercu.ferme();
    const f = feuilles[i], v = r.valeurs[f.nom] || {};
    $("#apercu").scrollTo(0, 0);
    apercu = new Grille($("#apercu"), { modele: E.modele, feuille: f, lecture: true, zoom: .5, valeur: (l, c) => v[adresse(l, c)] ?? null });
  };
  onglets.forEach((b, i) => {
    b.addEventListener("click", () => montre(i));
    b.addEventListener("keydown", e => {
      const d = { ArrowRight: 1, ArrowLeft: onglets.length - 1 }[e.key];
      if (d) { e.preventDefault(); const n = (i + d) % onglets.length; montre(n); onglets[n].focus(); }
    });
  });
  montre(0);
  const erreurs = $("#erreurs-export");
  $("#dl-excel").addEventListener("click", () => telecharge(`/api/fdv/${E.ch.id}/excel`, "Préparation du fichier Excel…", erreurs));
  $("#dl-pdf").addEventListener("click", () => telecharge(`/api/fdv/${E.ch.id}/pdf`, "Préparation du PDF…", erreurs));
  const image = new Image();
  image.alt = "Première page du PDF";
  image.onload = () => { if (moi === demande) $("#vignette").replaceChildren(image); };
  image.onerror = () => { if (moi === demande) $("#vignette").innerHTML = `<span class="caption">Aperçu du PDF indisponible</span>`; };
  image.src = `/api/fdv/${E.ch.id}/vignette?t=${Date.now()}`;
}

// ------------------------------------------------------------------ démarrage
(async () => {
  await setupPage("fdv", "Base FDV", { fdv: true });
  const messages = $("#messages");
  const fin = busy("Ouverture du classeur…");
  try {
    const ouvert = await api("/fdv/ouvrir", { method: "POST", body: { session_id: getSessionId() || null, chiffrage_id: localStorage.getItem("chiffrage_id") || null } });
    localStorage.setItem("chiffrage_id", ouvert.id);
    [E.modele, E.ch] = await Promise.all([api("/fdv/modele"), api("/fdv/" + ouvert.id)]);
    chargeMatching();
    await new Promise(r => setTimeout(r, 30));  // laisse le message s'afficher avant le calcul
    construitMoteur();
    await montreListe();
  } catch (e) { fin(); showError(messages, e); return; }
  fin();
  if (E.ch.avertissement) messages.insertAdjacentHTML("beforeend", message("warning", E.ch.avertissement));
  showFlash(messages);

  $("#annuler").addEventListener("click", () => { annule(); });
  $("#refaire").addEventListener("click", () => { refait(); });
  $("#maj").addEventListener("click", metAJour);
  $("#chiffrage").addEventListener("change", e => ouvreChiffrage(e.target.value, E.sessions[e.target.value]));
  $("#nouveau").addEventListener("click", async () => {
    try { ouvreChiffrage((await api("/fdv/nouveau", { method: "POST" })).id, null); } catch (e) { showError(messages, e); }
  });
  $("#enregistrer").addEventListener("click", () => telecharge(`/api/fdv/${E.ch.id}/projet`, "Préparation du fichier…", messages));
  $("#charger").addEventListener("click", () => $("#fichier").click());
  $("#fichier").addEventListener("change", async e => {
    const fichier = e.target.files[0];
    e.target.value = "";
    if (!fichier) return;
    const form = new FormData();
    form.append("fichier", fichier);
    try {
      const r = await api("/fdv/charger", { form });
      flash("Chiffrage chargé. Il a été ajouté à la liste, l'ancien n'est pas modifié.");
      ouvreChiffrage(r.id, r.session_id);
    } catch (err) { showError(messages, err); }
  });
  document.addEventListener("keydown", e => {  // Ctrl+Z / Ctrl+Y hors des champs de saisie
    if (!(e.ctrlKey || e.metaKey) || e.altKey || /^(INPUT|TEXTAREA|SELECT)$/.test(e.target.tagName)) return;
    const k = e.key.toLowerCase();
    if (k === "z") { e.preventDefault(); e.shiftKey ? refait() : annule(); } else if (k === "y") { e.preventDefault(); refait(); }
  });
  brancheFormulaires($("#vue-app"));
  brancheSuggestions($("#vue-app"));
  document.addEventListener("visibilitychange", async () => {  // au retour d'un autre onglet : le matching a-t-il avancé ?
    if (document.hidden || !E.ch.session_id) return;
    try { E.ch.matching_modifie = (await api("/fdv/" + E.ch.id)).matching_modifie; montreBoutons(); } catch (e) { /* rien */ }
  });
  window.addEventListener("hashchange", routeApp);
  montreBoutons();
  statut("Enregistré");
  routeApp();
})();
