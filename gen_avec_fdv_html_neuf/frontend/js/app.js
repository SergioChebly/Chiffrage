// Base FDV en application : étapes guidées (on peut aller de l'une à l'autre), formulaires, tableaux éditables
// et indicateurs en direct. Les valeurs vont dans les mêmes cellules du classeur que dans Excel : le calcul
// (moteur.js) et l'enregistrement (fdv.js) ne changent pas. La grille façon Excel ne sert plus qu'à l'aperçu final.

const FMT = { eur: '#,##0.00" €"', h: '#,##0.0" h"', pct: "0.##%", num: "#,##0.##", etp: "0.00", ent: "#,##0" };
const OUI_NON = ["Oui", "Non"];

// ------------------------------------------------------------------ lecture du template
function infoCel(cle) {
  const k = cle.lastIndexOf("!"), nom = cle.slice(0, k), a = cle.slice(k + 1), f = feuille(nom);
  return { nom, a, f, x: f.cellules[a] || null };
}
function texteT(nom, a) {
  const x = feuille(nom).cellules[a];
  return x && typeof x[0] === "string" ? x[0].replace(/\s+/g, " ").replace(/^[\s:*]+|[\s:*]+$/g, "") : "";
}
const valeur = cle => E.moteur.lire(cle);

// ------------------------------------------------------------------ éléments des pages
const champ = (cle, label, o = {}) => ({ t: "champ", cle, label, ...o });
const calc = (cle, label, fmt) => ({ t: "calc", cle, label, fmt });
const bloc = (titre, items, o = {}) => ({ t: "form", titre, items, ...o });

// Cellule d'un tableau : formule -> valeur calculée ; vide sans « saisie » -> rien ; sinon champ
function cellule(nom, a, label, o = {}) {
  const x = feuille(nom).cellules[a], cle = `${nom}!${a}`;
  if (x && x[2] && remplacable(nom, a))
    return champ(cle, label, { kind: o.kind || "nombre", unite: o.kind ? o.unite : (o.unite || "h"), compact: true, remplacable: true });
  if ((x && x[2]) || (o.lecture && x && typeof x[0] === "number")) return calc(cle, label, o.fmt);
  if (o.lecture || ((!x || x[0] === null || x[0] === undefined) && !o.saisie)) return { t: "texte", s: x && x[0] != null ? String(x[0]) : "" };
  return champ(cle, label, { kind: o.kind, unite: o.unite, options: o.options, compact: true });
}
// lib : lettre de la colonne des libellés (libellé vide et saisissable -> champ texte), ou fonction(ligne)
function tableau(titre, nom, lignes, lib, cols, o = {}) {
  const total = o.total || [];
  return {
    t: "table", titre, aide: o.aide, si: o.si, colonnes: [o.premiere || "", ...cols.map(c => c[0])],
    lignes: [...lignes, ...total].map(r => {
      let tete;
      if (typeof lib === "function") tete = lib(r);
      else {
        const txt = texteT(nom, lib + r), x = feuille(nom).cellules[lib + r];
        tete = (x && x[2]) ? calc(`${nom}!${lib}${r}`, "", "texte")
          : o.libellesSaisis ? champ(`${nom}!${lib}${r}`, `Libellé, ligne ${r}`, { kind: "texte", compact: true, placeholder: o.roles ? "Rôle (liste)" : "Libellé", liste: o.roles })
          : txt ? { t: "texte", s: txt }
          : { t: "texte", s: "" };
      }
      const nomLigne = tete.s || texteT(nom, lib + r) || `ligne ${r}`;
      return { total: total.includes(r), cells: [tete, ...cols.map(([tc, col, op = {}]) => cellule(nom, col + r, `${nomLigne} – ${tc}`, op))] };
    }),
  };
}

// ------------------------------------------------------------------ étapes
const S = { CDC: "Info CDC", FDV: "FDV", PAR: "Paramètres", HYP: "Hypotheses", MAT: "Materiel", AN: "Analyse", REC: "Récapitulatif" };
const saisie = { saisie: true }, saisieNb = { saisie: true, kind: "nombre" }, saisieEur = { saisie: true, kind: "eur" };

function etapeProjet() {
  const c = (a, l, o) => champ(`${S.CDC}!${a}`, l, o), f = (a, l, o) => champ(`FDV!${a}`, l, o);
  return [
    bloc("Client et affaire", [
      f("C6", "Nom du client", { kind: "texte", large: true }), f("C8", "Intitulé de l'affaire", { kind: "texte", large: true }),
      f("C3", "Service porteur", { kind: "texte" }), f("C4", "Date de remise", { kind: "date" }),
      f("C5", "Numéro Salesforce", { kind: "texte" }), { t: "marche" },
      f("L4", "OP", { kind: "texte" }), f("L5", "Commercial", { kind: "texte" })]),
    bloc("Agence", [
      f("O3", "Code d'agence", { kind: "choix", options: agences() }),
      calc("FDV!P3", "Chef de département", "texte"), calc("FDV!Q3", "Secteur", "texte"),
      calc("FDV!B72", "MCO de l'agence", "pct"), calc("FDV!F73", "FGx", "pct")],
      { aide: "Le code remplit le chef de département, le secteur, MCO, FGx, IPD et tous les taux horaires (feuille Agences du template)." }),
    bloc("Contrat", [
      c("C8", "Durée du contrat", { kind: "nombre", unite: "ans" }), c("C9", "Date de début", { kind: "date" }),
      c("C10", "Site", { kind: "segments", options: ["Posté", "Itinérance"] }),
      c("C11", "Ouverture : début", { kind: "nombre", unite: "h", aide: "7,5 pour 7 h 30" }), c("D11", "Ouverture : fin", { kind: "nombre", unite: "h" }),
      c("C12", "Présence obligatoire sur la plage", { kind: "segments", options: ["OUI", "NON"] }),
      c("C13", "Jours ouvrés par an", { kind: "nombre", unite: "jours" })]),
    bloc("Bâtiment", [
      c("H8", "Surface du site", { kind: "nombre", unite: "m²" }), c("H9", "Typologie"),
      c("H10", "Nombre d'occupants", { kind: "nombre" }), c("H14", "Âge du bâtiment", { kind: "nombre", unite: "ans" }),
      c("H12", "Bâtiment IGH"), c("H13", "Bâtiment ERP"), c("H15", "A subi des rénovations")]),
  ];
}

function etapePerimetre() {
  const c = (a, l, o) => champ(`${S.CDC}!${a}`, l, o);
  return [
    bloc("Niveaux de technicité", [1, 2, 3, 4].map(n => c(`C${19 + n}`, `Niveau ${n}`, { kind: "segments", options: OUI_NON }))
      .concat([c("C25", "Réglementaire uniquement", { kind: "segments", options: OUI_NON, aide: "Oui : aucun temps de correctif." })])),
    { t: "niveaux" },
    bloc("Coefficients de maintenance", [[46, "Correctif", "Préventif"], [47, "Conduite", "Préventif"],
      [48, "Encadrement", "Préventif + Correctif + Conduite"], [49, "GMAO", "Préventif + Correctif + Conduite"]]
      .flatMap(([r, nom, base]) => {
        const d = `${S.CDC}!D${r}`;
        return [
          c(`D${r}`, nom, { kind: "segments", options: ["%", "Heures"] }),
          c(`C${r}`, `${nom} / ${base}`, { kind: "pct", recommande: true, si: [d, "%"] }),
          { ...calc(`${S.CDC}!G${r}`, "Soit", "h"), si: [d, "%"] },
          c(`E${r}`, `Heures de ${nom.toLowerCase()} par an`, { kind: "nombre", unite: "h / an", si: [d, "Heures"] }),
          { ...calc(`${S.CDC}!F${r}`, `Soit, en % de ${base.toLowerCase()}`, "pct"), si: [d, "Heures"] }];
      }), { aide: "Pour chaque coefficient, choisissez de le saisir en % ou directement en heures par an. En heures, l'outil en déduit le % équivalent." }),
    bloc("Traitement d'eau et analyses", [35, 36, 37].map(r => c(`C${r}`, texteT(S.CDC, `B${r}`), { kind: "nombre", unite: "fois / an" }))),
    bloc("Remplacement des filtres", [41, 42, 43, 44].map(r => c(`C${r}`, texteT(S.CDC, `B${r}`), { kind: "nombre", unite: "fois / an" }))),
    bloc("Demandes d'intervention et pièces", [
      c("H35", "Demandes d'intervention par an", { kind: "nombre", aide: "Vide : estimé d'après les occupants ou la surface." }),
      c("H36", "Demandes d'astreinte par an", { kind: "nombre" }),
      c("H39", "Seuil des pièces détachées", { kind: "eur" }), c("H40", "Avec franchise", { kind: "segments", options: OUI_NON })]),
  ];
}

function etapeParametres() {
  const p = a => `${S.PAR}!${a}`;
  const coches = rs => rs.map(r => champ(p(`B${r}`), texteT(S.PAR, `A${r}`), { kind: "coche" }));
  return [
    bloc("Équipements spécifiques à inclure", coches([9, 10, 11, 12]), { disposition: "puces", aide: "Cochez ceux qui s'appliquent." }),
    bloc("Le chiffrage comprend…", [
      champ(p("B15"), "Services (Soft FM)", { kind: "segments", options: OUI_NON }),
      champ(p("B39"), "Prise en charge", { kind: "segments", options: OUI_NON }),
      champ(p("B43"), "Co-traitance", { kind: "segments", options: OUI_NON })]),
    tableau("Prestations Soft FM incluses", S.PAR, Array.from({ length: 21 }, (_, i) => 17 + i), "A",
      [["Incluse", "B", { kind: "choix", options: OUI_NON }], ["Montant annuel HT", "C", saisieEur]],
      { si: [p("B15"), "Oui"], total: [38], premiere: "Service",
        aide: "Pour chaque service inclus, saisissez son montant annuel : le total va dans la FDV (K · Sous-traitance)." }),
    bloc("Prise en charge", [{ t: "marche" }, champ(p("B40"), "% commercial du CA P2", { kind: "pct", conseilMarche: true })],
      { si: [p("B39"), "Oui"] }),
    bloc("Modification des gammes", [46, 47].map(r => champ(p(`B${r}`), texteT(S.PAR, `A${r}`), { kind: "segments", options: OUI_NON }))),
  ];
}

function etapeFdv() {
  const s = "FDV", f = (a, l, o) => champ(`FDV!${a}`, l, o), k = (a, l, fmt) => calc(`FDV!${a}`, l, fmt);
  const heures = [["Heures / an", "I", { saisie: true, kind: "nombre", fmt: "h" }], ["Taux horaire", "J", saisieEur], ["Total", "K", { fmt: "eur" }]];
  const montant = [["Montant", "K", saisieEur]];
  const bilan = r => bloc(null, [k(`K${r}`, "Total", "eur"), k(`M${r}`, "Revient", "eur"), k(`N${r}`, "Vente", "eur")], { disposition: "totaux" });
  const equipe = [["Quantité (h)", "C", saisieNb], ["Taux horaire", "E", saisieEur], ["Produit", "F", { fmt: "eur" }]];
  return [
    bloc("Prix de vente", [k("M75", "Prix de vente total HT", "eur"), k("M71", "Dépenses directes", "eur"),
      k("M76", "MCO", "eur"), k("M77", "MB", "eur"), k("I73", "FGx", "eur"), k("I72", "Prise en charge", "eur"), k("N9", "Coefficient de vente", "num")],
      { disposition: "indicateurs" }),
    bloc("Effectif", [
      champ("Analyse!E5", "Techniciens (opérationnels + GMAO)", { kind: "nombre", unite: "pers.", remplacable: true }),
      champ("Analyse!E7", "Encadrement", { kind: "nombre", unite: "pers.", remplacable: true }),
      calc("Analyse!E8", "Effectif total", "ent"),
      calc("Analyse!D8", "ETP calculés (avant arrondi)", "etp")],
      { aide: "Calculé d'après les heures (arrondi à la personne supérieure). Saisissez un autre nombre si besoin ; ↺ revient au calcul. Il fixe aussi les véhicules, outillage et informatique dans Matériel." }),
    bloc("Marges et majoration", [f("B72", "MCO (agence)", { kind: "pct", remplacable: true }), f("B73", "MB", { kind: "pct" }),
      f("F73", "FGx (agence)", { kind: "pct", remplacable: true }),
      k("B74", "MB + MCO", "pct"), k("F72", "Prise en charge (% CA P2, voir Paramètres)", "pct"),
      f("N3", "Majoration des taux", { kind: "nombre" })]),
    bloc("Bordereau de prix (BPU)", [f("J3", "Métiers", { kind: "texte" }), f("J4", "Marge BPU", { kind: "nombre" }),
      f("J5", "Coefficient sous-traitance BPU", { kind: "nombre" })]),
    { t: "html", html: datalistRoles() },
    tableau("A · Personnel d'encadrement", s, [11, 12], "C", heures, { libellesSaisis: true, roles: true,
      aide: "Choisissez le rôle dans la liste : le taux vient de la grille de l'agence (« Sur MCO » = 0 €). ↺ revient au taux de la grille." }), bilan(13),
    tableau("B · Personnel maîtrise de site", s, [15, 16, 17], "C", heures, { libellesSaisis: true, roles: true,
      aide: "« Manager de sites (auto) » : Manager de sites 1 si le site dépasse 4 ETP, sinon Manager de sites 2." }), bilan(18),
    tableau("C · Personnel méthode et pôle technique", s, [20, 21, 22, 23], "C", heures, { libellesSaisis: true, roles: true }), bilan(24),
    tableau("D · Dépannage, astreinte, curatif", s, [26, 27], "C", heures, { libellesSaisis: true, roles: true }), bilan(28),
    bloc("E · Personnel maintenance", [f("I29", "Amplitude", { kind: "texte" }), f("K29", "Jours", { kind: "texte" })]),
    tableau("Équipe postée", s, [31, 32, 33, 34, 35, 36, 37, 38], "D", equipe, { libellesSaisis: true, roles: true }),
    tableau("Équipe itinérante", s, [39, 40, 41, 42, 43, 44], "D", equipe, { libellesSaisis: true, roles: true }),
    bloc(null, [k("C45", "Heures", "h"), k("F45", "Total", "eur"), k("M45", "Revient", "eur"), k("N45", "Vente", "eur"),
      k("K43", "Taux moyen œuvrant", "eur"), k("K44", "Taux avec encadrement", "eur"), k("K33", "A + B + C + D + E", "eur")], { disposition: "totaux" }),
    tableau("G · Fournitures", s, [47, 48, 49, 50], "C", montant, { libellesSaisis: true }), bilan(51),
    tableau("H · Matériel, outillage, véhicules", s, [53, 54], "C", montant, { libellesSaisis: true }),
    tableau("Véhicules (grille agence, € par heure)", s, [55, 56, 57], "C", [["Heures / an", "G", { saisie: true, kind: "nombre", unite: "h" }],
      ["€ / h", "H", { fmt: "eur" }], ["Montant", "K", { fmt: "eur" }]],
      { aide: "Véhicule de fonction : heures du responsable d'affaires. VUL électrique : heures des techniciens si le site est itinérant. ↺ revient à ces heures." }), bilan(58),
    tableau("J · Divers, frais", s, [60], "C", [["Semaines", "G", { kind: "nombre", unite: "sem." }], ["Prime / semaine", "H", { fmt: "eur" }], ["Montant", "K", { fmt: "eur" }]],
      { aide: "Astreinte : 52 semaines si des demandes d'astreinte sont prévues (Projet ou Périmètre), sinon 0." }),
    tableau(null, s, [61, 62, 63, 64], "C", montant, { libellesSaisis: true }), bilan(65),
    tableau("K · Sous-traitance", s, [67, 68, 69], "C", montant, { libellesSaisis: true }), bilan(70),
    bloc("Part P5", [f("D84", "P5 en % du volume P2", { kind: "pct" }), f("H84", "MB sur le P5", { kind: "pct" })]),
    tableau("Volume et prix de vente P2 / P5", s, [83, 84], "E", [["Volume PR (hors MCO)", "F", { fmt: "eur" }],
      ["MCO", "G", { fmt: "pct" }], ["MB", "H", { fmt: "pct", lecture: true }], ["Total", "I", { fmt: "eur" }]], { total: [85] }),
  ];
}

function hypotheses() {
  const s = S.HYP, t = (titre, rows, cols, o) => tableau(titre, s, rows, "A", cols, o), prix = [["Prix", "B", { kind: "eur" }]];
  return [
    t("Heures productives par personne (ETP)", [5, 6, 7], [["Réel SPIE (h)", "B", { kind: "nombre" }], ["Affichage client (h)", "C", { kind: "nombre" }]]),
    t("Sous-traitance", [20, 21], [["Ratio", "B", { kind: "pct" }], ["Heures / an", "C", { fmt: "h" }]]),
    t("Demandes d'intervention (correctif)", [25, 26, 27, 28], [["Valeur", "B", saisieNb]]),
    t("Autres temps", [32, 33, 34, 35], [["Heures / an", "B", saisieNb], ["Lié à", "C", { saisie: true, kind: "texte" }]], { libellesSaisis: true }),
    t("Accords-cadres : traitement d'eau et analyses", [40, 41, 42, 43, 44], prix),
    t("Accords-cadres : plomberie et protection incendie", [47, 48, 49, 50, 51, 52], prix),
    t("Accords-cadres : filtres", [55, 56, 57, 58, 59, 60], prix),
    t("Points lumineux et BAES", [63, 64, 65, 66, 67, 68], [["Prix unitaire", "B", { kind: "eur" }], ["Durée de vie (ans)", "C", { kind: "nombre" }], ["€ / an", "D", { fmt: "eur" }]]),
    t("Quart technique : jours par an", [73, 74, 75], [["Jours ouvrés", "B", {}], ["Samedis", "C", { kind: "nombre" }], ["Dimanches", "D", { kind: "nombre" }], ["Jours fériés", "E", {}]]),
    t("Quart technique : prime par prise de quart", [78, 79, 80], [["Jours ouvrés", "B", { kind: "eur" }], ["Samedis", "C", { kind: "eur" }],
      ["Dimanches", "D", { kind: "eur" }], ["Jours fériés", "E", { kind: "eur" }], ["Total / an", "F", { fmt: "eur" }]]),
    t("Quart technique : effectif", [82, 83, 84], [["Valeur", "B", { kind: "nombre" }]]),
    t("Groupes froids", [90, 91, 92, 93, 94], [["Fréquence", "B", { saisie: true, kind: "texte" }], ["Temps annuel", "C", { saisie: true, kind: "texte" }],
      ["CHS véhicule et outillé", "D", saisieEur], ["Pièces et conso / an", "E", saisieEur]]),
    tableau("Autres ratios", s, Array.from({ length: 22 }, (_, i) => 99 + i), r => ({ t: "texte", s: texteT(s, `A${r}`) || (r > 100 && r < 103 ? texteT(s, "A100") : "") }),
      [["Valeur", "B", { kind: "nombre" }], ["Unité", "C", { lecture: true }]]),
    t("Ratios par typologie de bâtiment", [126, 127, 128, 129, 130, 131], "BCDEFG".split("").map(c => [texteT(s, `${c}125`), c, saisieNb])),
  ];
}

function materiel() {
  const s = S.MAT, maitre = {};
  for (const m of feuille(s).fusions) for (let l = m[1]; l <= m[3]; l++) for (let c = m[0]; c <= m[2]; c++) maitre[`${c},${l}`] = m[1];
  const libelle = r => ({ t: "texte", s: [...new Set([2, 3].map(c => texteT(s, `${"BC"[c - 2]}${maitre[`${c},${r}`] || r}`)).filter(Boolean))].join(" · ") });
  const cols = [["Coût unitaire", "D", saisieEur], ["Nombre", "E", saisieNb], ["Amortissement (ans)", "F", { kind: "nombre" }],
    ["Total", "G", { fmt: "eur" }], ["Lisser dans", "H", { saisie: true, kind: "choix", options: ["Tous", "Opérationnel", "GMAO", "Encadrement"] }]];
  const blocs = [["Outillage et formations individuels", 6, 12, 13], ["Véhicules", 17, 24, 25], ["Moyens informatiques et administratifs", 29, 39, 40],
    ["Logiciels / GMAO", 44, 50, 51], ["Moyens de levage", 55, 62, 63], ["Gros outillages", 68, 95, 96]];
  const out = [];
  for (const [titre, d, fin, tot] of blocs) {
    out.push(tableau(titre, s, Array.from({ length: fin - d + 1 }, (_, i) => d + i), libelle, cols),
      bloc(null, [calc(`${s}!G${tot}`, "Total", "eur")], { disposition: "totaux" }));
  }
  out.push(tableau("Montant total lié à", s, [102, 103, 104, 105, 106], "B", [["Total", "C", { fmt: "eur" }]], { total: [107] }));
  return out;
}

function analyse() {
  const s = S.AN, t = (titre, rows, lib, cols, o) => tableau(titre, s, rows, lib, cols.map(([a, b, f]) => [a, b, { lecture: true, fmt: f || "h" }]), o);
  return [
    t("Données de calcul P2", [5, 6, 7], "B", [["Heures / an", "C"], ["ETP", "D", "etp"], ["Effectif (arrondi)", "E", "ent"]], { total: [8] }),
    t("Temps d'opérationnel par lot", [13, 14, 15, 16, 17, 18, 19, 20, 21, 22], "G",
      [["Niveau 1", "H"], ["Niveau 2", "I"], ["Niveau 3", "J"], ["Niveau 4", "K"], ["Correctif", "L"], ["Conduite", "M"]], { total: [23] }),
    t("Détail du temps d'opérationnel", Array.from({ length: 16 }, (_, i) => 11 + i), "C", [["Heures / an", "D"]], { total: [27] }),
    t("Encadrement et GMAO", [30, 31, 32, 33, 34], "C", [["Heures / an", "D"]], { total: [35] }),
    t("Petite maintenance théorique", [41, 42, 43, 44], "C", [["Heures / an", "D"]], { total: [45] }),
    t("Gestion de la sous-traitance", [41, 42, 43], "G", [["Heures / an", "I"]], { total: [44] }),
  ];
}

const ETAPES = [
  { cle: "projet", titre: "Projet", sous: "Client, contrat et bâtiment", blocs: etapeProjet },
  { cle: "perimetre", titre: "Périmètre technique", sous: "Niveaux, coefficients, fréquences", blocs: etapePerimetre },
  { cle: "parametres", titre: "Paramètres", sous: "Équipements spécifiques et prestations", blocs: etapeParametres },
  { cle: "equipements", titre: "Équipements", sous: "Lignes du matching", special: "equipements" },
  { cle: "fdv", titre: "Taux et marges", sous: "Fiche de vente", blocs: etapeFdv },
  { cle: "reglages", titre: "Réglages", sous: "Hypothèses, prestations, matériel", special: "reglages" },
  { cle: "recapitulatif", titre: "Récapitulatif", sous: "Synthèse et contrôles", special: "recap" },
  { cle: "exporter", titre: "Aperçu et export", sous: "Fichier Excel et PDF", special: "export" },
];
const ANCIENNES = { "info-cdc": "projet", hypotheses: "reglages", prestations: "reglages", materiel: "reglages", analyse: "recapitulatif" };

// ------------------------------------------------------------------ type et affichage des champs
function genre(c) {
  if (c.kind) return c.kind;
  const { nom, a } = infoCel(c.cle), [l, col] = position(a);
  if (coche(nom, a)) return "coche";
  if (caseNiveau(nom, l, col)) return "niveau";
  const o = choix(nom, a);
  if (o) return o.length <= 3 ? "segments" : "choix";
  return "nombre";
}
function optionsDe(c) {
  if (c.options) return c.options;
  const { nom, a } = infoCel(c.cle);
  return (choix(nom, a) || []).map(o => o.v);
}
const UNITES = { eur: "€", pct: "%" };
function enTexte(v, kind) {
  if (v === null || v === undefined || v === "") return "";
  if (kind === "date") return typeof v === "number" ? dateDeSerie(v).toISOString().slice(0, 10) : String(v).slice(0, 10);
  if (typeof v !== "number") return String(v);
  return texteEdition(kind === "pct" ? Math.round(v * 1e10) / 1e8 : v, "General");
}
function depuisTexte(t, kind) {
  t = String(t).trim();
  if (!t) return null;
  if (kind === "texte") return t;
  if (kind === "date") { const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(t); return m ? serieDeDate(+m[3], +m[2], +m[1]) : t; }
  const v = lit(t.replace(/%\s*$/, ""), "General");
  if (typeof v !== "number") throw new Refus("Entrez un nombre (exemple : 12,5).");
  return kind === "pct" ? v / 100 : v;
}
function formateCalc(cle, fmt) {
  const v = valeur(cle);
  if (v === null || v === undefined || v === "") return "–";
  if (fmt === "texte" || typeof v !== "number") return String(v);
  return formate(v, FMT[fmt] || styleDe(infoCel(cle).nom, infoCel(cle).a).n || "General");
}

// ------------------------------------------------------------------ saisie
// Une ou plusieurs cellules d'un coup (un seul « annuler »)
function saisitCles(valeurs) {
  const avant = {}, apres = {};
  for (let [cle, v] of Object.entries(valeurs)) {
    const { nom, a } = infoCel(cle), [l, c] = position(a);
    if (verrouillee(nom, l, c)) { avis("Cette valeur est calculée : elle ne se modifie pas."); return false; }
    try { v = controle(nom, a, v); } catch (e) { avis(e.message); return false; }
    if (contenu(cle) === v) continue;
    avant[cle] = contenu(cle); apres[cle] = v;
  }
  for (const [x, y] of [[MONO, MULTI], [MULTI, MONO]]) {  // type de marché : cocher l'un décoche l'autre
    if (apres[x] === "X" && contenu(y) !== null && !(y in apres)) { avant[y] = contenu(y); apres[y] = null; }
  }
  if (!Object.keys(apres).length) return true;
  E.annuler.push({ vue: E.vue, onglet: E.onglet, avant, apres });
  if (E.annuler.length > 200) E.annuler.shift();
  E.refaire = [];
  applique(apres);
  return true;
}
const saisitCle = (cle, v) => saisitCles({ [cle]: v });

// ------------------------------------------------------------------ rendu
const attr = s => esc(String(s ?? ""));
let _id = 0;

function htmlChamp(c) {
  const kind = genre(c), id = "ch" + (++_id), cle = attr(c.cle);
  const unite = c.unite || UNITES[kind] || "";
  const aide = c.aide ? `<span class="ch-aide">${esc(c.aide)}</span>` : "";
  const conseil = c.recommande || c.conseilMarche ? `<span class="ch-conseil" data-conseil="${cle}"></span>` : "";
  const lib = c.compact ? "" : `<label class="ch-lib" for="${id}">${esc(c.label)}</label>`;
  let saisie;
  if (kind === "coche") {
    return `<button type="button" class="puce" role="checkbox" aria-checked="false" data-cle="${cle}" data-kind="coche">${icon("check")}<span>${esc(c.label)}</span></button>`;
  } else if (kind === "segments") {
    saisie = `<div class="segments" role="radiogroup" aria-label="${attr(c.label)}" data-cle="${cle}" data-kind="segments">${optionsDe(c).map(o =>
      `<button type="button" role="radio" aria-checked="false" data-v="${attr(o)}">${esc(o)}</button>`).join("")}</div>`;
  } else if (kind === "choix" || kind === "niveau") {
    const fixes = c.options ? ` data-options="${attr(JSON.stringify(c.options))}"` : "";
    saisie = `<select id="${id}" data-cle="${cle}" data-kind="${kind}"${fixes} aria-label="${attr(c.label)}"></select>`;
  } else {
    const type = kind === "date" ? "date" : "text", mode = kind === "texte" || kind === "date" ? "" : ' inputmode="decimal"';
    saisie = `<span class="ch-boite${unite ? " avec-unite" : ""}"><input type="${type}" id="${id}"${mode} data-cle="${cle}" data-kind="${kind}" ` +
      `aria-label="${attr(c.label)}" placeholder="${attr(c.placeholder || "")}" autocomplete="off" spellcheck="false"${c.liste ? ' list="dl-roles"' : ""}>` +
      (unite ? `<span class="ch-unite">${esc(unite)}</span>` : "") + `</span>`;
  }
  const calcul = c.remplacable ? `<button type="button" class="ch-calcul" data-calcul="${cle}" title="Revenir à la valeur calculée" aria-label="Revenir à la valeur calculée">${icon("undo")}</button>` : "";
  return `<div class="ch${c.large ? " large" : ""}${c.compact ? " compact" : ""}${c.remplacable ? " remplacable" : ""}"${siAttr(c)}>${lib}${calcul ? `<span class="ch-ligne">${saisie}${calcul}</span>` : saisie}${conseil}${aide}</div>`;
}
const siAttr = c => c.si ? ` data-si="${attr(c.si[0])}" data-si-v="${attr(c.si[1])}"` : "";
const htmlCalc = c => `<div class="ch calcule"${siAttr(c)}><span class="ch-lib">${esc(c.label || "")}</span><output data-calc="${attr(c.cle)}" data-fmt="${attr(c.fmt || "")}"></output></div>`;

function htmlItem(i) {
  if (i.t === "champ") return htmlChamp(i);
  if (i.t === "calc") return htmlCalc(i);
  if (i.t === "marche") {
    return `<div class="ch"><span class="ch-lib">Type de marché</span><div class="segments" role="radiogroup" aria-label="Type de marché" data-kind="marche">
      <button type="button" role="radio" aria-checked="false" data-v="${MONO}">${esc(texteT("FDV", "E4") || "Mono site")}</button>
      <button type="button" role="radio" aria-checked="false" data-v="${MULTI}">${esc(texteT("FDV", "E5") || "Multi site")}</button></div></div>`;
  }
  return "";
}
function htmlCelluleTable(c) {
  if (c.t === "texte") return `<td class="tx">${esc(c.s)}</td>`;
  if (c.t === "calc") return `<td class="nb"><output data-calc="${attr(c.cle)}" data-fmt="${attr(c.fmt || "")}"></output></td>`;
  return `<td class="in">${htmlChamp(c)}</td>`;
}
function htmlBloc(b) {
  const si = b.si ? ` data-si="${attr(b.si[0])}" data-si-v="${attr(b.si[1])}"` : "";
  if (b.t === "form") {
    const cls = { puces: "puces-grille", totaux: "totaux", indicateurs: "indicateurs" }[b.disposition] || "champs";
    return `<section class="carte${b.titre ? "" : " sans-titre"}"${si}>${b.titre ? `<h2>${esc(b.titre)}</h2>` : ""}${b.aide ? `<p class="carte-aide">${esc(b.aide)}</p>` : ""}
      <div class="${cls}">${b.items.map(htmlItem).join("")}</div></section>`;
  }
  if (b.t === "html") return b.html;
  if (b.t === "table") {
    return `<section class="carte"${si}>${b.titre ? `<h2>${esc(b.titre)}</h2>` : ""}${b.aide ? `<p class="carte-aide">${esc(b.aide)}</p>` : ""}
      <div class="tab-wrap"><table class="tab"><thead><tr>${b.colonnes.map((c, i) => `<th${i ? ' class="nb"' : ""}>${esc(c)}</th>`).join("")}</tr></thead>
      <tbody>${b.lignes.map(l => `<tr${l.total ? ' class="total"' : ""}>${l.cells.map(htmlCelluleTable).join("")}</tr>`).join("")}</tbody></table></div></section>`;
  }
  if (b.t === "niveaux") return htmlNiveaux();
  return "";
}
function htmlNiveaux() {
  const lignes = [];
  for (let r = 20; r <= 29; r++) {
    lignes.push(`<tr><td class="tx">${esc(texteT(S.CDC, `G${r}`))}</td>${"HIJK".split("").map((c, n) =>
      `<td class="in">${htmlChamp(champ(`${S.CDC}!${c}${r}`, `${texteT(S.CDC, `G${r}`)} – niveau ${n + 1}`, { compact: true }))}</td>`).join("")}</tr>`);
  }
  return `<section class="carte"><h2>Niveaux par lot</h2>
    <p class="carte-aide">« Auto » suit le choix du niveau ci-dessus ; Oui ou Non force ce lot.</p>
    <div class="tab-wrap"><table class="tab niveaux"><thead><tr><th>Lot</th>${[1, 2, 3, 4].map(n => `<th>Niveau ${n}</th>`).join("")}</tr></thead>
    <tbody>${lignes.join("")}</tbody></table></div></section>`;
}

// ------------------------------------------------------------------ mise à jour des valeurs affichées
function rafraichitChamp(e) {
  const cle = e.dataset.cle, kind = e.dataset.kind;
  if (kind === "coche") { const k = coche(...nomA(cle)); e.setAttribute("aria-checked", valeur(cle) === k[0]); return; }
  if (kind === "segments") { const v = valeur(cle); e.querySelectorAll("[role=radio]").forEach(b => b.setAttribute("aria-checked", b.dataset.v === String(v))); return; }
  if (kind === "choix" || kind === "niveau") {
    const { nom, a } = infoCel(cle), [l, c] = position(a);
    let opts, actuel;
    if (kind === "niveau") {
      const auto = formuleNiveau(c), contenuX = contenu(cle);
      opts = [[auto, `Auto (${valeur(`${S.CDC}!C${12 + c}`) || "–"})`], ["Oui", "Oui"], ["Non", "Non"]];
      actuel = String(contenuX)[0] === "=" ? auto : contenuX;
    } else {
      const liste = e._options || (e._options = e.dataset.options ? JSON.parse(e.dataset.options) : optionsDe({ cle }));
      opts = [["", "—"], ...liste.map(o => Array.isArray(o) ? o : [o, o])];
      actuel = valeur(cle) ?? "";
    }
    const html = opts.map(([v, t]) => `<option value="${attr(v)}"${String(v) === String(actuel) ? " selected" : ""}>${esc(t)}</option>`).join("");
    if (e.innerHTML !== html) e.innerHTML = html;
    e.value = String(actuel ?? "");
    e.closest(".ch")?.classList.toggle("force", kind === "niveau" && String(actuel)[0] !== "=");
    return;
  }
  const { nom, a } = infoCel(cle), calcule = remplacable(nom, a) && String(contenu(cle))[0] === "=";
  if (document.activeElement !== e) {
    const v = valeur(cle);
    const pas = kind === "pct" ? 1e4 : 100;  // calcul : 2 décimales à l'écran (en % : 12,61 %)
    e.value = enTexte(calcule && typeof v === "number" ? Math.round(v * pas) / pas : v, kind);
  }
  if (remplacable(nom, a)) {
    const ch = e.closest(".ch"), mco = calcule && valeur(cle) === "Sur MCO";
    ch?.classList.toggle("force", !calcule);
    ch?.classList.toggle("sur-mco", mco);  // taux « Sur MCO » de la grille : case vide + petite mention
    if (mco && document.activeElement !== e) e.value = "";
  }
}
const nomA = cle => { const { nom, a } = infoCel(cle); return [nom, a]; };

function conseils() {
  document.querySelectorAll("[data-conseil]").forEach(e => {
    const cle = e.dataset.conseil, { nom, a, x } = infoCel(cle);
    if (nom === S.CDC) {  // coefficient : la valeur du template est la recommandation
      const reco = x ? x[0] : null, v = valeur(cle), egal = typeof reco === "number" && typeof v === "number" && Math.abs(reco - v) < 1e-12;
      e.innerHTML = typeof reco === "number" ? `Recommandé : ${formate(reco, FMT.pct)}` +
        (egal ? "" : ` · <button type="button" class="lien" data-reco="${attr(cle)}">rétablir</button>`) : "";
      e.closest(".ch")?.classList.toggle("ecart", !egal);
    } else {  // % CA P2 : fourchette lue dans le template (Paramètres A41), selon le type de marché
      const type = valeur(MONO) === "X" ? "mono" : valeur(MULTI) === "X" ? "multi" : null;
      if (!type) { e.innerHTML = "Choisissez d'abord le type de marché (mono-site ou multi-site)."; return; }
      const m = new RegExp(type + "-site\\s*(\\d+)\\s*[–-]\\s*(\\d+)\\s*%", "i").exec(texteT(S.PAR, "A41"));
      const v = valeur(cle), hors = m && typeof v === "number" && (v * 100 < +m[1] - 1e-9 || v * 100 > +m[2] + 1e-9);
      e.innerHTML = m ? `${type === "mono" ? "Mono" : "Multi"}-site : recommandé ${m[1]} à ${m[2]} %${hors ? " · <b>hors fourchette</b>" : ""}` : "";
      e.closest(".ch")?.classList.toggle("ecart", !!hors);
    }
  });
}

function rafraichitApp() {
  if (!E.vue) return;
  document.querySelectorAll("#vue-app [data-cle]").forEach(rafraichitChamp);
  document.querySelectorAll("#vue-app [data-kind=marche]").forEach(e =>
    e.querySelectorAll("[role=radio]").forEach(b => b.setAttribute("aria-checked", valeur(b.dataset.v) === "X")));
  document.querySelectorAll("#vue-app [data-calc]").forEach(e => { e.textContent = formateCalc(e.dataset.calc, e.dataset.fmt); });
  document.querySelectorAll("#vue-app [data-si]").forEach(e => { e.hidden = valeur(e.dataset.si) !== e.dataset.siV; });
  conseils();
  majSuggestions();
  if (E.vue === "equipements") { majEquipementsVue(); $("#vue-app")._dessine?.(); }
  if (E.vue === "recapitulatif") majGraphiques();
  majIndicateurs();
}

// ------------------------------------------------------------------ événements des formulaires
function brancheFormulaires(racine) {
  racine.addEventListener("change", e => {
    const t = e.target, cle = t.dataset && t.dataset.cle;
    if (!cle) return;
    const kind = t.dataset.kind;
    if (kind === "choix" || kind === "niveau") { saisitCle(cle, t.value === "" ? null : t.value); rafraichitApp(); return; }
    let v;
    try { v = depuisTexte(t.value, kind); } catch (err) { avis(err.message); t.classList.add("refus"); return; }
    t.classList.toggle("refus", !saisitCle(cle, v));
    rafraichitChamp(t);
  });
  racine.addEventListener("focusout", e => {  // champ quitté : valeur remise en forme (« 9,50 % » -> 9,5 ; case vidée -> calcul)
    const t = e.target;
    if (t.tagName === "INPUT" && t.dataset.cle && !t.classList.contains("refus")) rafraichitChamp(t);
  });
  racine.addEventListener("keydown", e => {
    if (e.key === "Enter" && e.target.tagName === "INPUT" && e.target.dataset.cle) { e.preventDefault(); e.target.blur(); }
    if (e.key === "Escape" && e.target.tagName === "INPUT" && e.target.dataset.cle) { e.target.classList.remove("refus"); e.target.value = enTexte(valeur(e.target.dataset.cle), e.target.dataset.kind); e.target.blur(); }
  });
  racine.addEventListener("click", e => {
    const b = e.target.closest("button");
    if (!b) return;
    if (b.dataset.kind === "coche") {
      const cle = b.dataset.cle, k = coche(...nomA(cle));
      saisitCle(cle, valeur(cle) === k[0] ? k[1] : k[0]);
    } else if (b.getAttribute("role") === "radio") {
      const g = b.parentElement;
      if (g.dataset.kind === "marche") saisitCle(b.dataset.v, "X");
      else if (g.dataset.cle) saisitCle(g.dataset.cle, b.dataset.v);
    } else if (b.dataset.calcul) {
      saisitCle(b.dataset.calcul, null); rafraichitApp();
    } else if (b.dataset.reco) {
      saisitCle(b.dataset.reco, infoCel(b.dataset.reco).x[0]);
    } else return;
  });
  racine.addEventListener("keydown", e => {  // flèches dans un groupe de boutons radio
    const b = e.target.closest("[role=radio]");
    if (!b || !["ArrowLeft", "ArrowRight"].includes(e.key)) return;
    const tous = [...b.parentElement.children], i = tous.indexOf(b) + (e.key === "ArrowRight" ? 1 : -1);
    if (tous[i]) { e.preventDefault(); tous[i].focus(); tous[i].click(); }
  });
}

// ------------------------------------------------------------------ étape Équipements
const FILTRES_EQ = [["tous", "Toutes"], ["chiffrees", "Chiffrées"], ["nonvalidees", "Non validées"], ["exclues", "Exclues"]];
function etatLigne(r) {
  const af = valeur(`equipements!AF${r}`), aa = String(valeur(`equipements!AA${r}`) || "");
  return af === 1 ? "chiffrees" : /^non valid/i.test(aa) ? "nonvalidees" : "exclues";
}
function rendEquipements(vue) {
  const n = E.ch.lignes.length;
  vue.innerHTML = `
    <section class="carte"><h2>Lignes du matching</h2>
      <p class="carte-aide">Elles viennent du matching. Pour les changer, revenez au matching puis cliquez « Mettre à jour equipements ».</p>
      <div class="eq-compteurs" id="eq-compteurs"></div>
      ${n ? `<div class="eq-outils"><input type="search" id="eq-filtre" placeholder="Rechercher un équipement, un ID, un lot…" aria-label="Rechercher">
        <div class="segments" role="radiogroup" aria-label="Filtrer" id="eq-etat">${FILTRES_EQ.map(([v, t], i) =>
          `<button type="button" role="radio" aria-checked="${i === 0}" data-v="${v}">${t}</button>`).join("")}</div></div>
        <div class="tab-wrap haute"><table class="tab eq"><thead><tr><th>Ligne</th><th>Équipement du client</th><th>ID</th><th>Équipement (base)</th>
          <th class="nb">Qté</th><th class="nb">Heures / an</th><th>Lot</th><th>Décision</th><th>Chiffrée</th></tr></thead><tbody id="eq-corps"></tbody></table></div>`
      : `<div class="vide">${icon("info")}<p>Aucune ligne pour l'instant. Importez un fichier client dans le matching, ou continuez : la FDV se remplit quand même.</p>
          <a class="btn small-btn" href="importer.html">Aller au matching</a></div>`}
      <div class="eq-actions"><a class="btn small-btn" href="valider.html">${icon("left")}Retour au matching</a></div>
    </section>`;
  vue._dessine = null;
  if (!n) { majIndicateurs(); return; }
  let filtre = "", etat = "tous";
  const corps = $("#eq-corps"), lignes = [];
  for (let r = 2; r < n + 2; r++) {
    const v = col => valeur(`equipements!${col}${r}`);
    lignes.push({ r, html: null, texte: [v("A"), v("B"), v("C"), v("D"), v("AD"), v("AA")].join(" ").toLowerCase() });
  }
  const dessine = () => {
    const vus = lignes.filter(l => (etat === "tous" || etatLigne(l.r) === etat) && (!filtre || l.texte.includes(filtre)));
    corps.innerHTML = vus.slice(0, 500).map(({ r }) => {
      const v = col => valeur(`equipements!${col}${r}`), e = etatLigne(r);
      return `<tr><td>${esc(v("A") ?? "")}</td><td class="tx">${esc(v("B") ?? "")}</td><td class="mono">${esc(v("C") ?? "")}</td><td class="tx">${esc(v("D") ?? "")}</td>
        <td class="nb">${typeof v("F") === "number" ? formate(v("F"), FMT.num) : esc(v("F") ?? "")}</td>
        <td class="nb">${typeof v("G") === "number" ? formate(v("G"), FMT.h) : ""}</td><td>${esc(v("AD") ?? "")}</td>
        <td>${esc(v("AA") ?? "")}</td><td><span class="badge-etat ${e}">${{ chiffrees: "Oui", nonvalidees: "À valider", exclues: "Exclue" }[e]}</span></td></tr>`;
    }).join("") || `<tr><td colspan="9" class="vide-ligne">Aucune ligne ne correspond.</td></tr>`;
  };
  $("#eq-filtre").addEventListener("input", e => { filtre = e.target.value.trim().toLowerCase(); dessine(); });
  $("#eq-etat").addEventListener("click", e => {
    const b = e.target.closest("[role=radio]"); if (!b) return;
    etat = b.dataset.v; $("#eq-etat").querySelectorAll("[role=radio]").forEach(x => x.setAttribute("aria-checked", x === b)); dessine();
  });
  vue._dessine = dessine;  // redessinée par rafraichitApp : une suggestion ou un « annuler » change l'état des lignes
}
function majEquipementsVue() {
  const zone = $("#eq-compteurs");
  if (!zone) return;
  const n = E.ch.lignes.length, c = { chiffrees: 0, nonvalidees: 0, exclues: 0 };
  for (let r = 2; r < n + 2; r++) c[etatLigne(r)]++;
  zone.innerHTML = [["Lignes", n, ""], ["Chiffrées", c.chiffrees, "ok"], ["À valider", c.nonvalidees, c.nonvalidees ? "attention" : ""],
    ["Exclues", c.exclues, ""], ["Heures préventif / an", formate(valeur("Analyse!D11") || 0, FMT.h), ""]]
    .map(([t, v, cls]) => `<div class="compteur ${cls}"><span>${t}</span><b>${esc(v)}</b></div>`).join("");
}

// ------------------------------------------------------------------ étape Réglages
const ONGLETS_REGLAGES = [["hypotheses", "Hypothèses"], ["prestations", "Prestations"], ["materiel", "Matériel"]];
function rendReglages(vue) {
  E.onglet = E.onglet || "hypotheses";
  vue.innerHTML = `<p class="intro">Valeurs par défaut du modèle. Elles ne changent que ce chiffrage.</p>
    <div class="onglets" role="tablist">${ONGLETS_REGLAGES.map(([k, t]) =>
      `<button type="button" role="tab" data-onglet="${k}" aria-selected="${k === E.onglet}">${t}</button>`).join("")}</div>
    <div id="reglage"></div>`;
  vue.querySelector(".onglets").addEventListener("click", e => {
    const b = e.target.closest("[data-onglet]"); if (!b) return;
    E.onglet = b.dataset.onglet; rendReglages(vue); rafraichitApp();
  });
  const zone = $("#reglage");
  if (E.onglet === "prestations") rendPrestations(zone);
  else zone.innerHTML = (E.onglet === "materiel" ? materiel() : hypotheses()).map(htmlBloc).join("");
}

// Prestations : catalogue en lignes (A ID service … H détail), jusqu'à la ligne 2000
const PCOLS = [["A", "ID service", "texte"], ["B", "ID équipement", "texte"], ["C", "Libellé", "texte"], ["D", "Catégorie", "choix"],
  ["E", "Prestation", "texte"], ["F", "Montant", "eur"], ["G", "Périodicité", "nombre"], ["H", "Détail", "texte"]];
const CATEGORIES = ["Consommable", "Sous-traitance specifique"];
function lignesPrestations() {
  const out = [];
  for (let r = 2; r <= 2000; r++) if (PCOLS.some(([c]) => !estVide(valeur(`Prestations!${c}${r}`)))) out.push(r);
  return out;
}
function rendPrestations(zone) {
  const rows = [...new Set([...lignesPrestations(), ...(E.prestaVides || [])])].sort((a, b) => a - b);
  zone.innerHTML = `<section class="carte"><h2>Catalogue des prestations</h2>
    <p class="carte-aide">Coûts en € ajoutés par équipement : la catégorie « Consommable » va dans les fournitures de la FDV,
      « Sous-traitance specifique » dans la sous-traitance. Le lien se fait par l'ID équipement.</p>
    ${rows.length ? `<div class="tab-wrap"><table class="tab presta"><thead><tr>${PCOLS.map(([, t, k]) => `<th${k === "eur" || k === "nombre" ? ' class="nb"' : ""}>${t}</th>`).join("")}<th></th></tr></thead>
      <tbody>${rows.map(r => `<tr>${PCOLS.map(([c, t, k]) => `<td class="in">${htmlChamp(champ(`Prestations!${c}${r}`, `${t}, ligne ${r}`,
        { kind: k, compact: true, options: k === "choix" ? CATEGORIES : undefined }))}</td>`).join("")}
        <td><button type="button" class="ghost outil" data-suppr="${r}" title="Supprimer la ligne" aria-label="Supprimer la ligne ${r}">${icon("x")}</button></td></tr>`).join("")}</tbody></table></div>`
      : `<div class="vide">${icon("info")}<p>Le catalogue est vide : aucun consommable ni sous-traitance spécifique n'est ajouté.</p></div>`}
    <button type="button" class="small-btn" id="presta-ajout">${icon("plus")}Ajouter une prestation</button></section>`;
  $("#presta-ajout").addEventListener("click", () => {
    const pris = new Set(rows);
    let r = 2; while (pris.has(r) && r < 2000) r++;
    E.prestaVides = [...(E.prestaVides || []), r];
    rendPrestations(zone); rafraichitApp();
    zone.querySelector(`[data-cle="Prestations!B${r}"]`)?.focus();
  });
  zone.querySelectorAll("[data-suppr]").forEach(b => b.addEventListener("click", () => {
    const r = +b.dataset.suppr;
    E.prestaVides = (E.prestaVides || []).filter(x => x !== r);
    saisitCles(Object.fromEntries(PCOLS.map(([c]) => [`Prestations!${c}${r}`, null])));
    rendPrestations(zone); rafraichitApp();
  }));
}

// ------------------------------------------------------------------ étape Récapitulatif
const PALETTE = ["#2563EB", "#0EA5A4", "#F59E0B", "#8B5CF6", "#EF4444", "#10B981", "#64748B", "#EC4899", "#84CC16", "#06B6D4"];
let graphiques = [];
function rendRecap(vue) {
  const r = a => `${S.REC}!${a}`;
  const roles = [10, 11, 12, 13, 14].map(l => [texteT(S.REC, `B${l}`), r(`C${l}`), feuille(S.REC).cellules[`D${l}`]?.[2] ? r(`D${l}`) : null]);
  vue.innerHTML = `
    <section class="carte"><h2>Organigramme prévisionnel</h2>
      <div class="tab-wrap"><table class="tab"><thead><tr><th>Rôle</th><th class="nb">Heures / an</th><th class="nb">ETP</th></tr></thead>
      <tbody>${roles.map(([t, h, e]) => `<tr><td class="tx">${esc(t)}</td><td class="nb"><output data-calc="${attr(h)}" data-fmt="h"></output></td>
        <td class="nb">${e ? `<output data-calc="${attr(e)}" data-fmt="etp"></output>` : "–"}</td></tr>`).join("")}</tbody></table></div></section>
    <div class="graphes">
      <section class="carte"><h2>ETP par rôle</h2><div class="graphe"><canvas id="g-etp"></canvas></div></section>
      <section class="carte"><h2>Heures par lot</h2><div class="graphe"><canvas id="g-lots"></canvas></div></section>
      <section class="carte large"><h2>Heures par lot (barres)</h2><div class="graphe barres"><canvas id="g-barres"></canvas></div></section>
    </div>
    <section class="carte"><h2>Contrôles avant envoi</h2><div id="manques"></div><div class="controles" id="controles"></div></section>
    <details class="carte detail"><summary><h2>Détail des heures (Analyse)</h2></summary>${analyse().map(htmlBloc).join("")}</details>`;
  dessineGraphiques();
}
function dessineGraphiques() {
  graphiques.forEach(g => g.destroy());
  const sombre = document.documentElement.dataset.theme === "dark", texte = sombre ? "#E4E7EE" : "#1A1F2B", grille = sombre ? "#2A3140" : "#E3E6EC";
  const options = { responsive: true, maintainAspectRatio: false, animation: { duration: 250 },
    plugins: { legend: { position: "right", labels: { color: texte, boxWidth: 12, font: { size: 12 } } },
      tooltip: { callbacks: { label: c => `${c.label} : ${formate(typeof c.parsed === "number" ? c.parsed : c.parsed.x, c.chart.canvas.id === "g-etp" ? FMT.etp : FMT.h)}` } } } };
  graphiques = [
    new Chart($("#g-etp"), { type: "doughnut", data: { labels: [], datasets: [{ data: [], backgroundColor: PALETTE, borderWidth: 0 }] }, options: { ...options, cutout: "62%" } }),
    new Chart($("#g-lots"), { type: "doughnut", data: { labels: [], datasets: [{ data: [], backgroundColor: PALETTE, borderWidth: 0 }] }, options: { ...options, cutout: "62%" } }),
    new Chart($("#g-barres"), { type: "bar", data: { labels: [], datasets: [{ data: [], backgroundColor: PALETTE[0], borderRadius: 4 }] },
      options: { ...options, indexAxis: "y", plugins: { ...options.plugins, legend: { display: false } },
        scales: { x: { ticks: { color: texte }, grid: { color: grille } }, y: { ticks: { color: texte }, grid: { display: false } } } } }),
  ];
  majGraphiques();
}
// Les couleurs des graphiques sont fixées à leur création : on les refait quand le thème change
new MutationObserver(() => { if (E.vue === "recapitulatif" && $("#g-etp")) dessineGraphiques(); })
  .observe(document.documentElement, { attributes: true, attributeFilter: ["data-theme"] });
function majGraphiques() {
  if (!$("#g-etp")) return;
  const etp = [27, 28, 29].map(l => [texteT(S.REC, `B${l}`), Number(valeur(`${S.REC}!C${l}`)) || 0]);
  const lots = Array.from({ length: 10 }, (_, i) => [texteT(S.REC, `H${10 + i}`), Number(valeur(`${S.REC}!I${10 + i}`)) || 0]);
  const pose = (g, d) => { g.data.labels = d.map(x => x[0]); g.data.datasets[0].data = d.map(x => x[1]); g.update(); };
  pose(graphiques[0], etp); pose(graphiques[1], lots); pose(graphiques[2], lots);
  const m = $("#manques");
  if (m) m.innerHTML = htmlManques(manques(), false);
  const ctl = $("#controles");
  if (ctl) ctl.innerHTML = [18, 19, 20, 21].map(l => {
    const v = valeur(`${S.REC}!F${l}`), ok = v === "OK" || v === 0, lien = { 18: "equipements", 19: "parametres", 20: "perimetre", 21: "fdv" }[l];
    return `<a class="controle ${ok ? "ok" : "ko"}" href="#${lien}">${icon(ok ? "check" : "warn")}<span>${esc(texteT(S.REC, `B${l}`))}</span><b>${esc(v ?? "–")}</b></a>`;
  }).join("");
}

// ------------------------------------------------------------------ indicateurs (colonne de droite)
const INDICATEURS = [["FDV!M75", "Prix de vente HT", "eur", true], ["FDV!M71", "Dépenses directes", "eur"],
  ["Analyse!D27", "Heures œuvrant / an", "h"], ["Analyse!E8", "Effectif estimé", "ent", false, " pers."], ["Analyse!D8", "ETP total", "etp"]];
function majIndicateurs() {
  const zone = $("#kpis");
  if (!zone || !E.moteur) return;
  if (!zone.dataset.pret) {
    zone.innerHTML = `<h2>En direct</h2>${INDICATEURS.map(([cle, t, , gros]) =>
      `<div class="kpi${gros ? " gros" : ""}"><span>${esc(t)}</span><b data-kpi="${attr(cle)}"></b></div>`).join("")}
      <a class="kpi-sugg" id="kpi-suggestions" href="#equipements" hidden></a>
      <a class="kpi-manques" id="kpi-manques" href="#recapitulatif"></a>
      <h3>Contrôles</h3><div id="kpi-controles"></div>`;
    zone.dataset.pret = "1";
  }
  INDICATEURS.forEach(([cle, , fmt, , suffixe]) => {
    const v = valeur(cle);
    zone.querySelector(`[data-kpi="${cle}"]`).textContent = typeof v === "number" ? formate(v, FMT[fmt]) + (suffixe || "") : "–";
  });
  const n = manques().length, km = $("#kpi-manques");
  km.className = `kpi-manques ${n ? "ko" : "ok"}`;
  km.innerHTML = n ? `${icon("warn")}${pluriel(n, "élément manque", "éléments manquent")} pour une FDV complète`
    : `${icon("check")}FDV complète`;
  $("#kpi-controles").innerHTML = [18, 19, 20, 21].map(l => {
    const v = valeur(`${S.REC}!F${l}`), ok = v === "OK" || v === 0;
    return `<div class="mini ${ok ? "ok" : "ko"}">${icon(ok ? "check" : "warn")}<span>${esc(texteT(S.REC, `B${l}`))}</span><b>${esc(v ?? "–")}</b></div>`;
  }).join("");
}

// ------------------------------------------------------------------ navigation entre étapes
function etapeDe(cle) { return ETAPES.find(e => e.cle === cle); }
function rendEtapes() {
  const i = ETAPES.findIndex(e => e.cle === E.vue);
  $("#etapes").innerHTML = `<ol>${ETAPES.map((e, k) => `<li class="${k === i ? "courante" : ""}"><a href="#${e.cle}"${k === i ? ' aria-current="step"' : ""}>
    <span class="num">${k + 1}</span><span class="tt">${esc(e.titre)}</span></a></li>`).join("")}</ol>`;
  const prec = ETAPES[i - 1], suiv = ETAPES[i + 1];
  $("#nav-bas").innerHTML = (prec ? `<a class="btn small-btn" href="#${prec.cle}">${icon("left")}${esc(prec.titre)}</a>` : "<span></span>") +
    (suiv ? `<a class="btn primary btn-suivant" href="#${suiv.cle}">Suivant : ${esc(suiv.titre)}${icon("right")}</a>` : "");
}
function ouvreEtape(cle) {
  const e = etapeDe(cle);
  if (!e) { location.hash = "projet"; return; }
  E.vue = cle;
  rendEtapes();
  document.querySelectorAll('.side a[href^="fdv.html#"]').forEach(a => {
    if (a.getAttribute("href") === "fdv.html#" + cle) a.setAttribute("aria-current", "page"); else a.removeAttribute("aria-current");
  });
  montreEtapeCourante();
  document.title = titre();
  const vue = $("#vue-app");
  if (e.special === "export") {
    vue.hidden = true; $("#tete-etape").hidden = true;
    ouvreExport();
    majIndicateurs();
    return;
  }
  fermeExport();
  vue.hidden = false;
  $("#tete-etape").hidden = false;
  $("#tete-etape").innerHTML = `<h1>${esc(e.titre)}</h1><p class="page-sub">${esc(e.sous)}</p>`;
  if (e.special === "equipements") rendEquipements(vue);
  else if (e.special === "reglages") rendReglages(vue);
  else if (e.special === "recap") rendRecap(vue);
  else vue.innerHTML = e.blocs().map(htmlBloc).join("");
  if (cle in ETAPES_SUGGESTIONS) vue.insertAdjacentHTML("afterbegin", '<div id="zone-suggestions"></div>');
  rafraichitApp();
  window.scrollTo(0, 0);
}
function routeApp() {
  let cle = location.hash.slice(1) || "projet";
  if (cle === "aide" || cle === "mode-d-emploi") { ouvreAide(); return; }
  if (ANCIENNES[cle]) { location.replace("#" + ANCIENNES[cle]); return; }
  ouvreEtape(cle);
}
function ouvreAide() {
  E.vue = "aide";
  fermeExport();
  $("#vue-app").hidden = false; $("#tete-etape").hidden = false;
  $("#tete-etape").innerHTML = `<h1>Mode d'emploi</h1><p class="page-sub">Repris de la feuille « Mode d'emploi » du modèle.</p>`;
  const f = feuille("Mode d'emploi"), textes = [];
  for (let l = 1; l <= f.lignes; l++) { const t = texteT("Mode d'emploi", `A${l}`); if (t) textes.push(t); }
  $("#vue-app").innerHTML = `<section class="carte aide">${textes.map(t => `<p>${esc(t)}</p>`).join("")}</section>`;
  $("#etapes").innerHTML = ""; $("#nav-bas").innerHTML = `<a class="btn primary" href="#projet">Commencer : ${esc(ETAPES[0].titre)}${icon("right")}</a>`;
  majIndicateurs();
}

// ------------------------------------------------------------------ suggestions d'après la liste du matching
// Rien n'est rempli sans accord : chaque suggestion s'applique (annulable) ou s'ignore.
const PARAM = { industrie: "Paramètres!B9", piscine: "Paramètres!B10", biomasse: "Paramètres!B11", datacenter: "Paramètres!B12" };
const TYPOLOGIE = "Info CDC!H9";
const ETAPES_SUGGESTIONS = { equipements: null, parametres: "parametres", perimetre: "perimetre" };

function chargeTypes() {
  if (E.typesEq || E._typesEnCours) return;
  E._typesEnCours = true;
  api("/fdv/types-equipements").then(t => { E.typesEq = t; rafraichitApp(); })
    .catch(() => { E.typesEq = {}; }).finally(() => { E._typesEnCours = false; });
}

// Lignes du matching prises en compte : un ID, et pas « Non pris en compte »
function lignesListe() {
  const out = [];
  for (let r = 2; r < E.ch.lignes.length + 2; r++) {
    const id = String(valeur(`equipements!C${r}`) ?? "").trim(), decision = String(valeur(`equipements!AA${r}`) ?? "");
    if (id && !/non pris en compte/i.test(decision)) out.push({ id, niveaux: String(valeur(`equipements!E${r}`) ?? "") });
  }
  return out;
}

const pluriel = (n, s, p) => `${n} ${n > 1 ? p : s}`;
function suggestions() {
  const out = [], lignes = lignesListe(), oui = cle => valeur(cle) === "Oui";
  const ajoute = (k, etape, cles, texte, action) => out.push({ k, etape, cles, texte, action, sig: `${k}:${JSON.stringify(cles)}:${texte}` });
  if (lignes.length) {
    const compte = f => lignes.filter(f).length;
    const pis = compte(l => l.id.startsWith("PIS-")), bio = compte(l => l.id.startsWith("BIO-"));
    if (pis && !oui(PARAM.piscine)) ajoute("piscine", "parametres", { [PARAM.piscine]: "Oui" },
      `La liste contient ${pluriel(pis, "ligne Piscine", "lignes Piscine")} (PIS-…). Tant que « Piscine » n'est pas cochée, elles ne sont pas chiffrées.`, "Cocher Piscine");
    if (bio && !oui(PARAM.biomasse)) ajoute("biomasse", "parametres", { [PARAM.biomasse]: "Oui" },
      `La liste contient ${pluriel(bio, "ligne Biomasse", "lignes Biomasse")} (BIO-…). Tant que « Biomasse » n'est pas cochée, elles ne sont pas chiffrées.`, "Cocher Biomasse");
    if (E.typesEq) {
      const ind = compte(l => E.typesEq[l.id] === "Industrie");
      if (ind && !oui(PARAM.industrie)) ajoute("industrie", "parametres", { [PARAM.industrie]: "Oui" },
        `${pluriel(ind, "équipement de la liste est", "équipements de la liste sont")} de type « Industrie » dans la base.`, "Cocher Industrie");
    }
    for (const n of [1, 2, 3, 4]) {
      const cle = `${S.CDC}!C${19 + n}`, nb = compte(l => new RegExp(`\\bN${n}\\b`).test(l.niveaux)), v = valeur(cle);
      if (nb && v !== "Oui") ajoute(`niveau${n}`, "perimetre", { [cle]: "Oui" },
        `${pluriel(nb, "ligne a", "lignes ont")} des opérations de niveau ${n}, mais « Niveau ${n} » est à ${v || "vide"}.`, `Niveau ${n} : Oui`);
      if (!nb && v === "Oui") ajoute(`niveau${n}`, "perimetre", { [cle]: "Non" },
        `Aucune ligne de la liste n'a d'opération de niveau ${n}.`, `Niveau ${n} : Non`);
    }
  }
  // Data center : suit le type de site (typologie du bâtiment, étape Projet)
  if (valeur(TYPOLOGIE) === "Data center" && !oui(PARAM.datacenter)) ajoute("datacenter", "parametres", { [PARAM.datacenter]: "Oui" },
    "La typologie du bâtiment est « Data center ».", "Cocher Data center");
  if (oui(PARAM.datacenter) && !valeur(TYPOLOGIE)) ajoute("typologie", "parametres", { [TYPOLOGIE]: "Data center" },
    "« Data center » est cochée mais la typologie du bâtiment n'est pas renseignée.", "Typologie : Data center");
  const ignorees = new Set(suggestionsIgnorees());
  return out.filter(s => !ignorees.has(s.sig));
}

// Suggestions ignorées : gardées dans le navigateur, par chiffrage (elles reviennent si la liste change)
function suggestionsIgnorees() {
  if (E.ignorees && E.ignoreesDe === E.ch.id) return E.ignorees;
  let l = [];
  try { l = JSON.parse(localStorage.getItem("fdv_sugg_" + E.ch.id) || "[]"); } catch { /* rien */ }
  E.ignoreesDe = E.ch.id;
  return (E.ignorees = l);
}

function majSuggestions() {
  chargeTypes();
  const toutes = suggestions(), zone = $("#zone-suggestions");
  const lien = $("#kpi-suggestions");
  if (lien) {
    lien.hidden = !toutes.length;
    lien.innerHTML = `${icon("info")}<span>${pluriel(toutes.length, "suggestion", "suggestions")} d'après la liste</span>`;
  }
  if (!zone) return;
  const filtre = ETAPES_SUGGESTIONS[E.vue], s = toutes.filter(x => !filtre || x.etape === filtre);
  const html = s.length ? `<section class="carte suggestions" aria-live="polite"><h2>${icon("info")}Suggestions d'après la liste du matching</h2>
    <ul>${s.map(x => `<li><span>${esc(x.texte)}</span><span class="sugg-actions">
      <button type="button" class="small-btn" data-sugg="${attr(x.sig)}">${esc(x.action)}</button>
      <button type="button" class="ghost" data-ignorer="${attr(x.sig)}">Ignorer</button></span></li>`).join("")}</ul>
    ${s.length > 1 ? `<button type="button" class="primary" data-sugg-tout>Tout appliquer</button>` : ""}</section>` : "";
  if (zone.innerHTML !== html) zone.innerHTML = html;
  zone._liste = s;
}

function brancheSuggestions(racine) {
  racine.addEventListener("click", e => {
    const b = e.target.closest("[data-sugg],[data-ignorer],[data-sugg-tout]");
    if (!b) return;
    const liste = $("#zone-suggestions")?._liste || [];
    if (b.dataset.ignorer) {
      E.ignorees = [...suggestionsIgnorees(), b.dataset.ignorer];
      try { localStorage.setItem("fdv_sugg_" + E.ch.id, JSON.stringify(E.ignorees)); } catch { /* stockage indisponible : gardé pour la session */ }
      majSuggestions();
      return;
    }
    const choisies = b.hasAttribute("data-sugg-tout") ? liste : liste.filter(x => x.sig === b.dataset.sugg);
    if (choisies.length && saisitCles(Object.assign({}, ...choisies.map(x => x.cles)))) {
      avis(choisies.length > 1 ? `${choisies.length} suggestions appliquées (Ctrl+Z pour annuler).` : `Appliqué : ${choisies[0].action} (Ctrl+Z pour annuler).`);
    }
  });
}


// ------------------------------------------------------------------ ce qui manque pour une FDV complète
// Tout ce qui laisserait un trou dans le prix : chaque élément renvoie à l'étape où le compléter.
const LIEN_CONTROLE = { 18: "equipements", 19: "parametres", 20: "perimetre", 21: "fdv" };
function manques() {
  if (!E.moteur || !E.ch) return [];
  const out = [], vide = x => x === null || x === undefined || String(x).trim() === "", nb = x => typeof x === "number" ? x : 0;
  const ajoute = (texte, lien) => out.push({ texte, lien });
  const v = valeur;
  if (vide(v("FDV!C6"))) ajoute("Nom du client", "projet");
  if (vide(v("FDV!C4"))) ajoute("Date de remise", "projet");
  if (vide(v(TYPOLOGIE))) ajoute("Typologie du bâtiment", "projet");
  if (vide(v("FDV!O3"))) ajoute("Code d'agence (il remplit les taux, MCO, FGx et le chef de département)", "projet");

  // lignes du matching
  let sansEq = 0, nonValid = 0, zero = 0, stSansPrix = 0;
  for (let r = 2; r < E.ch.lignes.length + 2; r++) {
    const e = c => v(`equipements!${c}${r}`), dec = String(e("AA") ?? "");
    if (vide(e("A")) && vide(e("B")) && vide(e("C"))) continue;
    if (/non pris en compte/i.test(dec)) continue;
    if (/non valid/i.test(dec)) { nonValid++; continue; }
    if (vide(e("C"))) { sansEq++; continue; }
    if (e("AF") !== 1) continue;  // exclue par un paramètre (Piscine, Biomasse, Industrie, Data center à « Non »)
    if (e("AG") === 1 && !(nb(e("G")) > 0)) zero++;
    if (e("AG") === 0 && !(nb(e("AS")) > 0)) stSansPrix++;
  }
  if (nonValid) ajoute(`${pluriel(nonValid, "ligne non validée", "lignes non validées")} dans le matching (page Valider) : pas comptée${nonValid > 1 ? "s" : ""}`, "equipements");
  if (sansEq) ajoute(`${pluriel(sansEq, "ligne", "lignes")} sans équipement de la gamme (à créer dans Valider) : pas comptée${sansEq > 1 ? "s" : ""}`, "equipements");
  if (zero) ajoute(`${pluriel(zero, "ligne comptée", "lignes comptées")} avec 0 h : temps à compléter dans la gamme`, "equipements");
  if (stSansPrix) ajoute(`${pluriel(stSansPrix, "ligne sous-traitée", "lignes sous-traitées")} sans prix (Réglages › Prestations, catégorie « Sous-traitance specifique »)`, "reglages");

  // taux horaires : des heures sans taux ne coûtent rien
  const lib = (col, r) => texteT("FDV", `${col}${r}`) || String(v(`FDV!${col}${r}`) ?? "") || `ligne ${r}`;
  for (const r of [11, 12, 15, 16, 17, 20, 21, 22, 23, 26, 27])
    if (nb(v(`FDV!I${r}`)) > 0 && !(nb(v(`FDV!J${r}`)) > 0) && !surMco(v(`FDV!C${r}`))) ajoute(`Taux horaire manquant : ${lib("C", r)} (rôle de la grille ?)`, "fdv");
  for (let r = 31; r <= 44; r++)
    if (nb(v(`FDV!C${r}`)) > 0 && !(nb(v(`FDV!E${r}`)) > 0) && !surMco(v(`FDV!D${r}`))) ajoute(`Taux horaire manquant : ${lib("D", r)} (équipe)`, "fdv");
  if (!(nb(v("FDV!B72")) > 0) && !(nb(v("FDV!B73")) > 0)) ajoute("Marges MCO et MB à 0", "fdv");

  // paramètres
  if (v(`${S.PAR}!B39`) === "Oui" && !(nb(v(`${S.PAR}!B40`)) > 0)) ajoute("Prise en charge : % du CA P2 à saisir", "parametres");
  if (v(`${S.PAR}!B15`) === "Oui") {
    let coches = 0;
    for (let r = 17; r <= 37; r++) {
      if (v(`${S.PAR}!B${r}`) !== "Oui") continue;
      coches++;
      if (!(nb(v(`${S.PAR}!C${r}`)) > 0)) ajoute(`Soft FM : montant manquant pour « ${texteT(S.PAR, `A${r}`)} »`, "parametres");
    }
    if (!coches) ajoute("Soft FM à « Oui » mais aucun service coché", "parametres");
  }

  // contrôles du Récapitulatif : 18 (non validées) et 21 (taux) sont déjà détaillés plus haut, 19 (exclusions) est un choix
  if (v(`${S.REC}!F20`) !== "OK") ajoute(`${texteT(S.REC, "B20")} : ${v(`${S.REC}!F20`) ?? "–"}`, LIEN_CONTROLE[20]);
  return out;
}
function htmlManques(liste, titre = true) {
  const tete = titre ? `<h2>${liste.length ? "Ce qui manque pour une FDV complète" : "FDV complète"}</h2>` : "";
  if (!liste.length) return `<div class="manques ok">${tete}<p>${icon("check")}Rien ne manque : toutes les lignes, tous les taux et tous les paramètres choisis sont renseignés.</p></div>`;
  return `<div class="manques ko">${tete}<p class="caption">Le fichier peut être téléchargé quand même, mais ces trous changent le prix.</p>
    <div class="controles">${liste.map(m => `<a class="controle ko" href="#${m.lien}">${icon("warn")}<span>${esc(m.texte)}</span></a>`).join("")}</div></div>`;
}


// ------------------------------------------------------------------ grille Agences : codes et rôles
function agences() {
  const out = [];
  for (let c = 2; c <= 26; c++) {
    const col = String.fromCharCode(64 + c), code = valeur(`Agences!${col}8`);
    if (code === null || code === undefined || code === "") continue;
    const sect = String(valeur(`Agences!${col}7`) ?? "").replace(/\s+/g, " ").trim(), chef = valeur(`Agences!${col}9`) ?? "";
    out.push([code, `${code} · ${sect}${chef ? ` (${chef})` : ""}`]);
  }
  return out;
}
function rolesAgence() {
  const out = [];
  for (let r = 14; r <= 28; r++) { const v = valeur(`Agences!A${r}`); if (v) out.push(String(v)); }
  out.splice(out.findIndex(x => /^Manager de sites 1/.test(x)), 0, "Manager de sites (auto)");
  return out;
}
const datalistRoles = () => `<datalist id="dl-roles">${rolesAgence().map(r => `<option value="${attr(r)}"></option>`).join("")}</datalist>`;
// « Sur MCO » : taux 0 € voulu (coût compris dans le MCO)
function surMco(role) {
  const code = valeur("FDV!O3"); if (!code || !role) return false;
  let col = null;
  for (let c = 2; c <= 26; c++) if (valeur(`Agences!${String.fromCharCode(64 + c)}8`) === code) col = String.fromCharCode(64 + c);
  if (!col) return false;
  for (let r = 14; r <= 28; r++) if (valeur(`Agences!A${r}`) === role) return /mco/i.test(String(valeur(`Agences!${col}${r}`) ?? ""));
  return false;
}
