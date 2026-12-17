// Formats de nombre Excel -> texte affiché (conventions françaises), et texte saisi -> valeur.

const MOIS = ["janv.", "févr.", "mars", "avr.", "mai", "juin", "juil.", "août", "sept.", "oct.", "nov.", "déc."];
const ESPACE = "\u00a0";

// Numéro de date Excel <-> date (jour 1 = 01/01/1900, avec le 29/02/1900 fictif d'Excel)
function dateDeSerie(n) { return new Date(Math.round((n - 25569) * 86400000)); }
function serieDeDate(j, m, a) {
  const d = new Date(Date.UTC(a, m - 1, j));
  return d.getUTCFullYear() === a && d.getUTCMonth() === m - 1 && d.getUTCDate() === j ? d.getTime() / 86400000 + 25569 : null;
}
const deux = n => String(n).padStart(2, "0");

// Découpe un format en morceaux : {t: "lit"|"num"|"date"|"pct"|"txt"|"gen", v}
const _formats = new Map();
function analyseFormat(fmt) {
  if (_formats.has(fmt)) return _formats.get(fmt);
  if (fmt === "mm-dd-yy") fmt = "dd/mm/yyyy";  // format « date courte » : suit la langue du poste dans Excel
  const sections = [[]];
  let cond = [null], i = 0;
  const ajoute = (t, v) => {
    const s = sections[sections.length - 1], d = s[s.length - 1];
    if (d && d.t === t && (t === "lit" || t === "num")) d.v += v; else s.push({ t, v });
  };
  // « # ##0 » écrit avec des espaces entre les chiffres : séparateur de milliers
  fmt = fmt.replace(/([#0?])\\ (?=[#0?])/g, "$1,");
  while (i < fmt.length) {
    const c = fmt[i];
    if (c === ";") { sections.push([]); cond.push(null); i++; }
    else if (c === '"') { const j = fmt.indexOf('"', i + 1); ajoute("lit", fmt.slice(i + 1, j)); i = j + 1; }
    else if (c === "\\") { ajoute("lit", fmt[i + 1]); i += 2; }
    else if (c === "_") { ajoute("lit", ESPACE); i += 2; }
    else if (c === "*") i += 2;
    else if (c === "[") {
      const j = fmt.indexOf("]", i), b = fmt.slice(i + 1, j), m = /^(>=|<=|<>|>|<|=)(-?[\d.]+)$/.exec(b);
      if (m) cond[cond.length - 1] = [m[1], Number(m[2])];
      else if (b[0] === "$") ajoute("lit", b.slice(1).split("-")[0].trim());
      i = j + 1;
    }
    else if (/^General/i.test(fmt.slice(i))) { ajoute("gen", ""); i += 7; }
    else if (/[#0?.,]/.test(c)) { ajoute("num", c); i++; }
    else if (c === "%") { ajoute("pct", "%"); i++; }
    else if (c === "@") { ajoute("txt", ""); i++; }
    else if (/[dmyhs]/i.test(c)) { const m = /^(d+|m+|y+|h+|s+)/i.exec(fmt.slice(i))[0]; ajoute("date", m.toLowerCase()); i += m.length; }
    else { ajoute("lit", c); i++; }
  }
  // « m » après une heure ou avant des secondes = minutes
  for (const s of sections) {
    const d = s.filter(x => x.t === "date");
    d.forEach((x, k) => { if (x.v[0] === "m" && ((d[k - 1] || {}).v || "")[0] === "h") x.v = "n".repeat(x.v.length); });
  }
  const r = { sections, cond, date: sections[0].some(x => x.t === "date"), pct: sections[0].some(x => x.t === "pct"),
              texte: fmt === "@" };
  _formats.set(fmt, r);
  return r;
}

function ecritNombre(abs, masque) {
  const [ent, dec = ""] = masque.split(".");
  const max = dec.replace(/[^#0?]/g, "").length, min = dec.replace(/[^0]/g, "").length;
  const minEnt = ent.replace(/[^0]/g, "").length;
  let [e, d = ""] = Number((abs * (1 + Number.EPSILON * 4)).toPrecision(15)).toFixed(max).split(".");
  while (d.length > min && d.endsWith("0")) d = d.slice(0, -1);
  if (e === "0" && !minEnt) e = "";
  e = e.padStart(minEnt, "0");
  if (ent.includes(",")) e = e.replace(/\B(?=(\d{3})+$)/g, ESPACE);
  return e + (d ? "," + d : "");
}
function nombreGeneral(v) {
  if (v !== 0 && (Math.abs(v) >= 1e15 || Math.abs(v) < 1e-9)) return v.toExponential(5).replace(".", ",");
  return String(Number(v.toPrecision(10))).replace(".", ",");
}

// Valeur d'une cellule -> texte, comme Excel en français
function formate(v, fmt = "General") {
  if (v === null || v === undefined) return "";
  if (typeof v === "boolean") return v ? "VRAI" : "FAUX";
  const f = analyseFormat(fmt);
  if (typeof v === "string") {
    const s = f.sections[3] || (f.sections.length === 1 && f.sections[0].some(x => x.t === "txt") ? f.sections[0] : null);
    return s ? s.map(x => x.t === "txt" ? v : x.t === "lit" ? x.v : "").join("").trim() : v;
  }
  let n = 0, valeur = v;
  const test = ([op, x]) => ({ ">": v > x, "<": v < x, "=": v === x, ">=": v >= x, "<=": v <= x, "<>": v !== x }[op]);
  if (f.cond.some(Boolean)) {
    n = f.cond.findIndex(c => c && test(c));
    if (n < 0) n = f.cond.findIndex(c => !c);
    if (n < 0) n = f.sections.length - 1;
  } else if (v < 0 && f.sections.length > 1) { n = 1; valeur = -v; }
  else if (v === 0 && f.sections.length > 2) n = 2;
  const s = f.sections[n];
  const pct = s.some(x => x.t === "pct");
  const d = s.some(x => x.t === "date") ? dateDeSerie(v) : null;
  const abs = Math.abs(valeur) * (pct ? 100 : 1);
  const texte = s.map(x => {
    if (x.t === "lit") return x.v;
    if (x.t === "pct") return ESPACE + "%";
    if (x.t === "gen") return nombreGeneral(abs);
    if (x.t === "num") return ecritNombre(abs, x.v);
    if (x.t === "date") {
      const l = x.v.length;
      switch (x.v[0]) {
        case "d": return l > 1 ? deux(d.getUTCDate()) : d.getUTCDate();
        case "m": return l > 2 ? MOIS[d.getUTCMonth()] : l > 1 ? deux(d.getUTCMonth() + 1) : d.getUTCMonth() + 1;
        case "y": return l > 2 ? d.getUTCFullYear() : deux(d.getUTCFullYear() % 100);
        case "h": return l > 1 ? deux(d.getUTCHours()) : d.getUTCHours();
        case "n": return deux(d.getUTCMinutes());
        case "s": return deux(d.getUTCSeconds());
      }
    }
    return "";
  }).join("");
  return (valeur < 0 && abs && /[1-9]/.test(texte) ? "-" : "") + texte.trim();
}

// Valeur -> texte à éditer (complet, sans arrondi ni unité)
function texteEdition(v, fmt = "General") {
  if (v === null || v === undefined) return "";
  if (typeof v !== "number") return String(v);
  const f = analyseFormat(fmt);
  if (f.date && v >= 1) { const d = dateDeSerie(v); return `${deux(d.getUTCDate())}/${deux(d.getUTCMonth() + 1)}/${d.getUTCFullYear()}`; }
  if (f.pct) return String(Number((v * 100).toPrecision(14))).replace(".", ",") + "%";
  return String(v).replace(".", ",");
}

// Petit calcul saisi à la main (=12*35) : chiffres, + - * / et parenthèses, sans référence
function calcule(txt) {
  const jetons = txt.replace(/\s/g, "").replace(/,/g, ".").match(/\d+\.?\d*|\.\d+|[-+*/()]/g) || [];
  if (jetons.join("") !== txt.replace(/\s/g, "").replace(/,/g, ".")) return null;
  let i = 0;
  const facteur = () => {
    const t = jetons[i++];
    if (t === "-") return -facteur();
    if (t === "+") return facteur();
    if (t === "(") { const v = somme(); return jetons[i++] === ")" ? v : NaN; }
    return t === undefined ? NaN : Number(t);
  };
  const produit = () => { let v = facteur(); while (jetons[i] === "*" || jetons[i] === "/") v = jetons[i++] === "*" ? v * facteur() : v / facteur(); return v; };
  const somme = () => { let v = produit(); while (jetons[i] === "+" || jetons[i] === "-") v = jetons[i++] === "+" ? v + produit() : v - produit(); return v; };
  const v = somme();
  return i === jetons.length && Number.isFinite(v) ? v : null;
}

// Texte saisi ou collé -> valeur. Comme Excel : dans une cellule en %, 7 devient 7 % et 0,07 reste 7 %.
// Lève une erreur si c'est une formule avec des références (elles ne sont pas acceptées dans les cellules à saisir).
function lit(txt, fmt = "General") {
  const t = String(txt).replace(/[\u00a0\u202f]/g, " ").trim();
  if (!t) return null;
  const f = analyseFormat(fmt);
  if (f.texte) return String(txt);
  if (t[0] === "=") {
    const v = calcule(t.slice(1));
    if (v === null) throw new Error("Cette cellule attend une valeur. Vous pouvez saisir un calcul simple (=12*35), pas une formule.");
    return v;
  }
  const date = /^(\d{1,2})[\/.\-](\d{1,2})[\/.\-](\d{2}|\d{4})$/.exec(t);
  if (date && (f.date || date[3].length === 4)) {
    const s = serieDeDate(+date[1], +date[2], +date[3] + (date[3].length === 2 ? 2000 : 0));
    if (s !== null) return s;
  }
  const pct = /%$/.test(t);
  let n = t.replace(/\s*[%€]$/, "").replace(/(\d) (?=\d{3}(\D|$))/g, "$1");
  if (/^[-+]?\d{1,3}(\.\d{3})+,\d+$/.test(n)) n = n.replace(/\./g, "");
  n = n.replace(",", ".");
  if (!/^[-+]?(\d+\.?\d*|\.\d+)(e[-+]?\d+)?$/i.test(n)) return String(txt).trim();
  const v = Number(n);
  if (!Number.isFinite(v)) return String(txt).trim();
  return pct || (f.pct && Math.abs(v) >= 1) ? Number((v / 100).toPrecision(15)) : v;
}
