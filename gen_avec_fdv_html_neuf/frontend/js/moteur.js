// Calcul en direct : toutes les feuilles du template dans HyperFormula (frontend/vendor, version 3.5.0, GPLv3).
// Aucune formule n'est réécrite ici : elles viennent du template. Seules adaptations, pour le navigateur uniquement :
//  - _xlfn.IFS s'appelle IFS ;
//  - les noms qui ressemblent à une adresse (Niveau1) sont refusés par HyperFormula : ils reçoivent un préfixe « n_ » ;
//  - TRUE et FALSE sans parenthèses sont déclarés (sinon VLOOKUP(…,FALSE) échoue) ;
//  - un critère vide de SUMIFS vaut 0, comme dans Excel.

// ------------------------------------------------------------------ adresses
function lettreCol(n) { let s = ""; for (; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + (n - 1) % 26) + s; return s; }
function numeroCol(s) { let n = 0; for (const c of s) n = n * 26 + c.charCodeAt(0) - 64; return n; }
function adresse(l, c) { return lettreCol(c) + l; }
function position(a) { const m = /^([A-Z]+)(\d+)$/.exec(a); return [Number(m[2]), numeroCol(m[1])]; }  // [ligne, colonne]
// « Hypotheses!$B$125:$G$125 » -> {nom, l1, c1, l2, c2}
function zone(ref) {
  const k = ref.lastIndexOf("!"), nom = ref.slice(0, k).replace(/^'|'$/g, ""), [a, b] = ref.slice(k + 1).replace(/\$/g, "").split(":");
  const [l1, c1] = position(a), [l2, c2] = position(b || a);
  return { nom, l1, c1, l2, c2 };
}

const CRITERE = /(\$?[A-Z]{1,3}\$?\d*:\$?[A-Z]{1,3}\$?\d*),(\$?[A-Z]{1,3}\$?\d+)(?=[,)])/g;  // plage, puis cellule seule
const SANS_NOM = /^[A-Za-z]+\d+$/;

class Moteur {
  static formulesAutorisees = new Set();  // formules d'origine qu'une saisie peut remettre (retour au calcul)
  // modele : /api/fdv/modele. contenu(cle) : saisie ou valeur du matching pour « Feuille!A1 », undefined sinon.
  constructor(modele, cles, contenu) {
    this.aRenommer = Object.keys(modele.noms).filter(n => SANS_NOM.test(n));
    const feuilles = {};
    for (const f of modele.feuilles) {
      const grille = Array.from({ length: f.lignes }, () => Array(f.colonnes).fill(null));
      for (const [a, [v, , formule]] of Object.entries(f.cellules)) {
        const [l, c] = position(a);
        if (l <= f.lignes && c <= f.colonnes) grille[l - 1][c - 1] = formule ? this.formule(formule) : this.brut(v);
      }
      feuilles[f.nom] = grille;
    }
    for (const cle of cles) {
      const { nom, l1, c1 } = zone(cle);
      feuilles[nom][l1 - 1][c1 - 1] = this.brut(contenu(cle), cle);
    }
    const noms = Object.entries(modele.noms).map(([n, ref]) => ({ name: this.nom(n), expression: "=" + ref }));
    noms.push({ name: "TRUE", expression: "=TRUE()" }, { name: "FALSE", expression: "=FALSE()" });
    this.hf = HyperFormula.buildFromSheets(feuilles, {
      licenseKey: "gpl-v3", accentSensitive: true, localeLang: "fr", smartRounding: false, undoLimit: 0,
      evaluateNullToZero: true,  // =F46 sur une cellule vide donne 0
    }, noms);
    this.ids = Object.fromEntries(modele.feuilles.map(f => [f.nom, this.hf.getSheetId(f.nom)]));
  }
  nom(n) { return this.aRenommer.includes(n) ? "n_" + n : n; }
  formule(f) {
    if (this.aRenommer.length) {
      const re = new RegExp(`(?<![\\w.$!])(${this.aRenommer.join("|")})(?![\\w(!])`, "g");
      f = f.split(/("[^"]*")/).map((x, i) => i % 2 ? x : x.replace(re, "n_$1")).join("");
    }
    // Critère vide dans SUMIF / SUMIFS / COUNTIF : Excel le lit comme 0, HyperFormula renvoie une erreur
    if (/(SUMIFS?|COUNTIFS?)\(/.test(f)) f = f.replace(CRITERE, "$1,IF(ISBLANK($2),0,$2)");
    return f.replace(/_xlfn\./g, "");
  }
  // L'apostrophe garde un texte tel quel (« =1+1 », « 12/05 », « 5% » d'un fichier client ne sont pas interprétés)
  brut(v) {
    if (typeof v !== "string") return v ?? null;
    return /^=Niveau[1-4]$/.test(v) || Moteur.formulesAutorisees.has(v) ? this.formule(v) : "'" + v;
  }
  ecrit(changements) {  // {cle: valeur}
    this.hf.batch(() => {
      for (const [cle, v] of Object.entries(changements)) {
        const { nom, l1, c1 } = zone(cle);
        this.hf.setCellContents({ sheet: this.ids[nom], row: l1 - 1, col: c1 - 1 }, [[this.brut(v)]]);
      }
    });
  }
  valeur(nom, l, c) {
    const v = this.hf.getCellValue({ sheet: this.ids[nom], row: l - 1, col: c - 1 });
    return v !== null && typeof v === "object" ? v.value : v;
  }
  lire(cle) { const { nom, l1, c1 } = zone(cle); return this.valeur(nom, l1, c1); }
  plage(ref) {
    const { nom, l1, c1, l2, c2 } = zone(ref), res = [];
    for (let l = l1; l <= l2; l++) for (let c = c1; c <= c2; c++) res.push(this.valeur(nom, l, c));
    return res;
  }
  evalue(formule, nom) {
    const v = this.hf.calculateFormula(this.formule(formule), this.ids[nom]);
    return v !== null && typeof v === "object" ? v.value : v;
  }
  // Toutes les cellules de formule : [[feuille, adresse, formule, valeur]]
  formules(modele) {
    const res = [];
    for (const f of modele.feuilles) for (const [a, c] of Object.entries(f.cellules)) {
      if (c[2]) { const [l, col] = position(a); res.push([f.nom, a, c[2], this.valeur(f.nom, l, col)]); }
    }
    return res;
  }
}

// Même résultat entre le navigateur et le tableur (Excel) ? (cellule vide = texte vide ; nombres à 1e-9 près)
function memeValeur(a, b) {
  a = a === null || a === undefined ? "" : a; b = b === null || b === undefined ? "" : b;
  if (typeof a === "number" && typeof b === "number") return Math.abs(a - b) <= 1e-9 * Math.max(1, Math.abs(a), Math.abs(b));
  return a === b;
}
// Écarts entre le calcul du navigateur et les valeurs du fichier. =NOW() change à chaque seconde : ignoré.
function compare(moteur, modele, valeurs) {
  const res = { total: 0, ecarts: [] };
  for (const [nom, a, formule, v] of moteur.formules(modele)) {
    if (/\b(NOW|TODAY|RAND)\(/.test(formule)) continue;
    res.total++;
    const fichier = (valeurs[nom] || {})[a];
    if (!memeValeur(v, fichier)) res.ecarts.push({ feuille: nom, cellule: a, navigateur: v, fichier: fichier ?? "" });
  }
  return res;
}
