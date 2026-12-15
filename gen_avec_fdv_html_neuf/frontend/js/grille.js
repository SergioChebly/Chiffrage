// Grille façon Excel, dessinée à partir de la description du template (classeur.py).
// Elle ne connaît aucune feuille en particulier : les cas spéciaux (cases à cocher, conseils, lignes masquées)
// et les règles de saisie lui sont donnés par fdv.js.

const ENTETE_H = 22, ENTETE_L = 46;          // lettres de colonnes, numéros de lignes
const POIDS = { hair: 1, dotted: 1, dashed: 1, dashDot: 1, dashDotDot: 1, thin: 1, double: 2, medium: 2, mediumDashed: 2, thick: 3 };
const TIRETS = { dotted: "1 2", hair: "1 2", dashed: "4 2", mediumDashed: "5 3", dashDot: "5 2 1 2", dashDotDot: "5 2 1 2 1 2" };
const estVide = v => v === null || v === undefined || v === "";

// ------------------------------------------------------------------ couleurs : thème sombre
function rvb(hex) { return [1, 3, 5].map(i => parseInt(hex.slice(i, i + 2), 16) / 255); }
function versHsl(hex) {
  const [r, g, b] = rvb(hex), max = Math.max(r, g, b), min = Math.min(r, g, b), d = max - min, l = (max + min) / 2;
  const s = d ? d / (1 - Math.abs(2 * l - 1)) : 0;
  const h = !d ? 0 : max === r ? ((g - b) / d + 6) % 6 : max === g ? (b - r) / d + 2 : (r - g) / d + 4;
  return [h * 60, s, l];
}
function versHex(h, s, l) {
  const a = s * Math.min(l, 1 - l), f = n => { const k = (n + h / 30) % 12; return l - a * Math.max(-1, Math.min(k - 3, 9 - k, 1)); };
  return "#" + [f(0), f(8), f(4)].map(x => Math.round(x * 255).toString(16).padStart(2, "0")).join("");
}
function luminance(hex) {
  const [r, g, b] = rvb(hex).map(x => x <= .04045 ? x / 12.92 : ((x + .055) / 1.055) ** 2.4);
  return .2126 * r + .7152 * g + .0722 * b;
}
function contraste(a, b) { const [x, y] = [luminance(a), luminance(b)].sort((p, q) => q - p); return (x + .05) / (y + .05); }
const PAPIER_SOMBRE = "#1a1f2b";
function fondSombre(hex) {  // les fonds clairs deviennent sombres en gardant leur teinte ; les fonds déjà foncés restent
  const [h, s, l] = versHsl(hex);
  return l > .97 ? PAPIER_SOMBRE : l > .5 ? versHex(h, s * .55, .16 + (1 - l) * .4) : versHex(h, s * .85, Math.max(l, .22));
}
function texteLisible(hex, fond) {  // éclaircit ou fonce la couleur du texte jusqu'à un contraste suffisant
  let [h, s, l] = versHsl(hex), c = hex;
  const pas = luminance(fond) < .3 ? .05 : -.05;
  for (let i = 0; i < 20 && contraste(c, fond) < 4.5; i++) { l = Math.max(0, Math.min(1, l + pas)); c = versHex(h, s, l); }
  return c;
}
const estSombre = () => document.documentElement.dataset.theme === "dark";

// Une classe CSS par style du template, en clair et en sombre
function installeStyles(modele) {
  if (document.getElementById("styles-classeur")) return;
  const css = modele.styles.map((s, i) => {
    const police = `font-family:"${s.p}",Arial,sans-serif;font-size:calc(var(--z)*${(s.t * 96 / 72).toFixed(2)}px);` +
      (s.g ? "font-weight:700;" : "") + (s.i ? "font-style:italic;" : "") +
      (s.u || s.x ? `text-decoration:${s.u ? "underline" : ""} ${s.x ? "line-through" : ""};` : "");
    const fond = s.f ? fondSombre(s.f) : null;
    return `.gr .s${i}{${police}color:${s.c};${s.f ? `background-color:${s.f};` : ""}}` +
      `[data-theme=dark] .gr .s${i}{color:${texteLisible(s.c, fond || PAPIER_SOMBRE)};${fond ? `background-color:${fond};` : ""}}`;
  }).join("\n");
  const e = document.createElement("style");
  e.id = "styles-classeur"; e.textContent = css;
  document.head.append(e);
}

const _mesure = document.createElement("canvas").getContext("2d");
function largeurTexte(txt, s) {
  _mesure.font = `${s.i ? "italic " : ""}${s.g ? "bold " : ""}${s.t * 96 / 72}px "${s.p}", Arial, sans-serif`;
  return _mesure.measureText(txt).width;
}

// ------------------------------------------------------------------ presse-papiers : tableau <-> texte à tabulations
function versTsv(lignes) {
  return lignes.map(l => l.map(t => /["\t\n]/.test(t) ? `"${t.replace(/"/g, '""')}"` : t).join("\t")).join("\n");
}
function depuisTsv(txt) {
  const lignes = [[]];
  let i = 0;
  txt = txt.replace(/\r\n?/g, "\n").replace(/\n$/, "");
  while (i <= txt.length) {
    let v = "";
    if (txt[i] === '"') {
      for (i++; i < txt.length; i++) {
        if (txt[i] === '"') { if (txt[i + 1] === '"') i++; else break; }
        v += txt[i];
      }
      i++;
    }
    while (i < txt.length && txt[i] !== "\t" && txt[i] !== "\n") v += txt[i++];
    lignes[lignes.length - 1].push(v);
    if (i >= txt.length) break;
    if (txt[i] === "\n") lignes.push([]);
    i++;
  }
  return lignes;
}

class Grille {
  /* o = {
       modele, feuille                   description du template
       valeur(l, c)                      valeur à afficher
       lecture: bool                     aperçu : aucune saisie
       zoom: nombre
       verrouillee(l, c), edition(l, c)  cellule de formule ? texte à éditer ?
       masquee(l)                        ligne masquée en plus de celles du template
       coche(a) -> [oui, non] | null     cellule affichée comme une case à cocher
       choix(a) -> [{v, texte, actuel}] | null   liste déroulante
       annotations() -> [{a, html}]      conseils affichés à côté d'une cellule
       marque(l, c) -> texte | ""        petite mention dans la cellule
       ecrit([[l, c, texte ou valeur, estTexte]])   saisie demandée par l'utilisateur
       frappe(texte), selection(l, c, plage), annule(), refait(), avis(message)
     } */
  constructor(hote, o) {
    this.o = o; this.f = o.feuille; this.hote = hote; this.z = o.zoom || 1;
    installeStyles(o.modele);
    this.styles = o.modele.styles;
    this.a = { l: 1, c: 1 }; this.b = { l: 1, c: 1 };  // ancre (cellule active) et bout de la sélection
    this.couvert = new Map();
    this.f.fusions.forEach(m => {
      for (let l = m[1]; l <= m[3]; l++) for (let c = m[0]; c <= m[2]; c++) this.couvert.set(l * 1000 + c, m);
    });
    hote.className = "gr" + (o.lecture ? " lecture" : "");
    hote.innerHTML = "";
    const couche = cls => { const d = document.createElement("div"); d.className = cls; hote.append(d); return d; };
    const zoneVide = cls => {
      const d = couche("gr-zone " + cls);
      d.innerHTML = `<div class="gr-cel"></div><div class="gr-extra"></div><div class="gr-sel"></div>`;
      return d;
    };
    this.corps = zoneVide("corps"); this.haut = zoneVide("haut"); this.gauche = zoneVide("gauche"); this.coin = zoneVide("coin");
    this.lettres = couche("gr-lettres"); this.lettresF = couche("gr-lettres fige");
    this.numeros = couche("gr-numeros"); this.numerosF = couche("gr-numeros fige");
    this.angle = couche("gr-angle");
    this.evenements = new AbortController();
    const ecoute = (cible, type, fn, opt = {}) => cible.addEventListener(type, fn, { signal: this.evenements.signal, ...opt });
    ecoute(hote, "scroll", () => {
      if (!this.image) this.image = requestAnimationFrame(() => { this.image = 0; this.dessine(false); });
    }, { passive: true });
    this.taille = new ResizeObserver(() => this.dessine(false));
    this.taille.observe(hote);
    this.theme = new MutationObserver(() => this.rafraichit());
    this.theme.observe(document.documentElement, { attributes: true, attributeFilter: ["data-theme"] });
    if (!o.lecture) this.installeSaisie(ecoute);
    this.mesure();
    this.graphiques();
    this.dessine(true);
    if (!o.lecture) this.place(1, 1, { defile: false });
  }
  ferme() {
    cancelAnimationFrame(this.image);
    this.evenements.abort(); this.taille.disconnect(); this.theme.disconnect(); this.fermeListe();
    this.charts.forEach(x => x.chart && x.chart.destroy());
    this.hote.innerHTML = "";
  }

  // ---------------------------------------------------------------- géométrie
  mesure() {
    const f = this.f, z = this.z, masquees = new Set(f.lignes_masquees);
    this.hote.style.setProperty("--z", Math.min(1, z));  // en-têtes (lettres, numéros) à l'échelle du zoom
    this.xs = [0, 0]; this.ys = [0, 0];  // xs[c] : bord gauche de la colonne c (à partir de 1)
    for (let c = 1; c <= f.colonnes; c++) this.xs[c + 1] = this.xs[c] + Math.round(f.largeurs[c - 1] * z);
    for (let l = 1; l <= f.lignes; l++) {
      const h = masquees.has(l) || (this.o.masquee && this.o.masquee(l)) ? 0 : Math.round((f.hauteurs[l] || f.hauteur) * z);
      this.ys[l + 1] = this.ys[l] + h;
    }
    const L = this.xs[f.colonnes + 1], H = this.ys[f.lignes + 1];
    const fh = this.figeH = this.ys[f.fige[0] + 1], fl = this.figeL = this.xs[f.fige[1] + 1];
    const pose = (e, w, h, style = "") => { e.style.cssText = `width:${w}px;height:${h}px;${style}`; };
    this.hote.style.setProperty("--z", z);
    const marges = `margin:${ENTETE_H}px 0 0 ${ENTETE_L}px;`;
    pose(this.corps, L, H, marges);
    pose(this.haut, L, fh, marges + `top:${ENTETE_H}px;`);
    pose(this.gauche, fl, H, marges + `left:${ENTETE_L}px;`);
    pose(this.coin, fl, fh, marges + `top:${ENTETE_H}px;left:${ENTETE_L}px;`);
    pose(this.lettres, L, ENTETE_H, `margin-left:${ENTETE_L}px;`);
    pose(this.lettresF, fl, ENTETE_H, `margin-left:${ENTETE_L}px;left:${ENTETE_L}px;`);
    pose(this.numeros, ENTETE_L, H, `margin-top:${ENTETE_H}px;`);
    pose(this.numerosF, ENTETE_L, fh, `margin-top:${ENTETE_H}px;top:${ENTETE_H}px;`);
    pose(this.angle, ENTETE_L, ENTETE_H);
  }
  cherche(t, v) {  // indice i tel que t[i] <= v < t[i+1]
    let a = 1, b = t.length - 1;
    while (a < b - 1) { const m = (a + b) >> 1; if (t[m] <= v) a = m; else b = m; }
    return a;
  }
  fusion(l, c) { return this.couvert.get(l * 1000 + c); }
  maitre(l, c) { const m = this.fusion(l, c); return m ? { l: m[1], c: m[0] } : { l, c }; }
  etendue(l, c) { const m = this.fusion(l, c); return m ? { l1: m[1], c1: m[0], l2: m[3], c2: m[2] } : { l1: l, c1: c, l2: l, c2: c }; }
  cellule(l, c) { return this.f.cellules[adresse(l, c)]; }
  style(l, c) {
    const x = this.cellule(l, c);
    return x ? this.styles[x[1]] : { p: "Arial", t: 10, c: "#000000", n: "General", v: "bottom", b: [0, 0, 0, 0] };
  }
  rect(e) { return { x: this.xs[e.c1], y: this.ys[e.l1], w: this.xs[e.c2 + 1] - this.xs[e.c1], h: this.ys[e.l2 + 1] - this.ys[e.l1] }; }

  // ---------------------------------------------------------------- dessin
  zoom(z) { this.z = z; this.mesure(); this.placeGraphiques(); this.dessine(true); this.montreSelection(); if (!this.o.lecture) this.prepareEditeur(); }
  rafraichit() {
    if (this.o.masquee) this.mesure();
    this.dessine(true); this.majGraphiques(); this.montreSelection();
  }
  dessine(force) {  // seules les lignes visibles (et une marge) sont dans la page
    const h = this.hote, f = this.f;
    const l1 = this.cherche(this.ys, h.scrollTop), l2 = this.cherche(this.ys, h.scrollTop + h.clientHeight);
    if (!force && this.vu) {
      const [a, b] = this.vu;
      if ((a === 1 || l1 - a > 4) && (b === f.lignes || b - l2 > 4)) return;
    }
    const a = Math.max(1, l1 - 15), b = Math.min(f.lignes, l2 + 15);
    this.vu = [a, b];
    this.corps.firstChild.innerHTML = this.htmlZone(a, b, 1, f.colonnes);
    this.numeros.innerHTML = this.htmlNumeros(a, b);
    if (f.fige[1]) this.gauche.firstChild.innerHTML = this.htmlZone(a, b, 1, f.fige[1]);
    if (force) {
      this.lettres.innerHTML = this.htmlLettres(1, f.colonnes);
      if (f.fige[0]) {
        this.haut.firstChild.innerHTML = this.htmlZone(1, f.fige[0], 1, f.colonnes);
        this.numerosF.innerHTML = this.htmlNumeros(1, f.fige[0]);
      }
      if (f.fige[1]) this.lettresF.innerHTML = this.htmlLettres(1, f.fige[1]);
      if (f.fige[0] && f.fige[1]) this.coin.firstChild.innerHTML = this.htmlZone(1, f.fige[0], 1, f.fige[1]);
      this.htmlAnnotations();
    }
    this.montreEntetes();
  }
  htmlLettres(c1, c2) {
    let s = "";
    for (let c = c1; c <= c2; c++) s += `<i data-c="${c}" style="left:${this.xs[c]}px;width:${this.xs[c + 1] - this.xs[c]}px">${lettreCol(c)}</i>`;
    return s;
  }
  htmlNumeros(l1, l2) {
    let s = "";
    for (let l = l1; l <= l2; l++) {
      const h = this.ys[l + 1] - this.ys[l];
      if (h) s += `<i data-l="${l}" style="top:${this.ys[l]}px;height:${h}px">${l}</i>`;
    }
    return s;
  }
  libre(l, c) {  // une cellule vide laisse passer le texte de sa voisine
    if (c < 1 || c > this.f.colonnes || this.fusion(l, c)) return false;
    const x = this.cellule(l, c);
    return !(x && x[2]) && estVide(this.o.valeur(l, c));
  }
  debord(l, c, sens, besoin) {
    let w = 0;
    for (let k = c + sens; w < besoin && this.libre(l, k); k += sens) w += this.xs[k + 1] - this.xs[k];
    return w;
  }
  conditionnelle(l, c, v) {  // mise en forme conditionnelle : couleur du texte
    for (const r of this.f.conditionnelles) {
      const z = zone("x!" + r.zone);
      if (l < z.l1 || l > z.l2 || c < z.c1 || c > z.c2) continue;
      const different = r.type === "expression" ? /^[A-Z]+\d+<>"(.*)"$/.exec(r.formule) : null;  // F20<>"OK"
      const cible = r.formule[0] === '"' ? r.formule.slice(1, -1) : Number(r.formule);
      const ok = different ? v !== different[1]
        : { greaterThan: v > cible, lessThan: v < cible, equal: v === cible, notEqual: v !== cible }[r.operateur];
      if (ok) return r;
    }
    return null;
  }
  htmlCellule(l, c, e) {
    const o = this.o, z = this.z, r = this.rect(e);
    if (!r.w || !r.h) return "";
    const a = adresse(l, c), x = this.f.cellules[a], s = x ? this.styles[x[1]] : null, v = o.valeur(l, c);
    const note = this.f.commentaires[a];
    let cls = "c" + (x ? " s" + x[1] : "") + (!o.lecture && o.verrouillee(l, c) ? " ver" : "") + (this.f.quadrillage && !(s && s.f) ? " q" : "");
    let dedans = "", titre = note ? ` title="${esc(note)}"` : "";
    const coche = !o.lecture && o.coche ? o.coche(a) : null;
    if (coche) {
      const oui = v === coche[0];
      dedans = `<b class="coche${oui ? " oui" : ""}" role="checkbox" aria-checked="${oui}">${oui ? icon("check") : ""}</b>`;
      cls += " cc";
    } else if (!estVide(v)) {
      const st = s || this.style(l, c), nombre = typeof v === "number";
      let txt = formate(v, st.n), style = "";
      const erreur = typeof v === "string" && /^#[A-Z/0]+[!?A]$/.test(v);
      const h = st.h && st.h !== "general" ? st.h : nombre ? "right" : typeof v === "boolean" || erreur ? "center" : "left";
      const marge = (3 + (st.d || 0) * 9) * z, dispo = r.w - marge - 3 * z;
      const retour = st.w && !nombre;
      if (!retour) {
        const w = txt.length * st.t * z > dispo ? largeurTexte(txt, st) * z : 0;
        if (w > dispo + 1) {
          if (nombre) {  // jamais un nombre coupé : des dièses, comme Excel
            titre = ` title="${esc(txt)}"`;
            txt = "#".repeat(Math.max(1, Math.floor(dispo / (st.t * .75 * z))));
          } else if (e.l1 === e.l2 && e.c1 === e.c2) {  // le texte déborde sur les cellules vides voisines
            const manque = w - dispo + 2, moitie = h === "center" ? manque / 2 : manque;
            const d = h === "right" ? 0 : this.debord(l, c, 1, moitie), g = h === "left" ? 0 : this.debord(l, c, -1, moitie);
            style = `left:${-g}px;right:${-d}px;`;
            if (w > dispo + d + g + 2 && !titre) titre = ` title="${esc(txt)}"`;
          }
        }
      }
      const cond = this.conditionnelle(l, c, v);
      if (cond && cond.couleur) {
        style += `color:${estSombre() ? texteLisible(cond.couleur, PAPIER_SOMBRE) : cond.couleur};${cond.gras ? "font-weight:700;" : ""}`;
      }
      if (st.d) style += `padding-${h === "right" ? "right" : "left"}:${marge}px;`;
      dedans = `<span class="t${retour ? " w" : ""} h-${h} v-${st.v}"${style ? ` style="${style}"` : ""}><span>${esc(txt)}</span></span>`;
    }
    const marque = o.marque ? o.marque(l, c) : "";
    if (marque) dedans += `<em>${esc(marque)}</em>`;
    if (note) dedans += "<u></u>";
    return `<div class="${cls}" style="left:${r.x}px;top:${r.y}px;width:${r.w}px;height:${r.h}px"${titre}>${dedans}</div>`;
  }
  htmlZone(l1, l2, c1, c2) {
    const traits = new Map();
    let html = "";
    const pose = (l, c, e) => {
      html += this.htmlCellule(l, c, e);
      const x = this.cellule(l, c), b = x ? this.styles[x[1]].b : null;
      if (!b || !(b[0] || b[1] || b[2] || b[3])) return;
      const r = this.rect(e), d = r.x + r.w, f = r.y + r.h;
      if (!r.w || !r.h) return;
      [[r.x, r.y, r.x, f], [d, r.y, d, f], [r.x, r.y, d, r.y], [r.x, f, d, f]].forEach((p, i) => {
        if (b[i]) { const k = b[i].join("|"); traits.set(k, (traits.get(k) || "") + `M${p[0]} ${p[1]}L${p[2]} ${p[3]}`); }
      });
    };
    for (let l = l1; l <= l2; l++) {
      if (this.ys[l + 1] === this.ys[l]) continue;
      for (let c = c1; c <= c2; c++) if (!this.fusion(l, c)) pose(l, c, { l1: l, c1: c, l2: l, c2: c });
    }
    for (const m of this.f.fusions) {
      if (m[1] <= l2 && m[3] >= l1 && m[0] <= c2) pose(m[1], m[0], { l1: m[1], c1: m[0], l2: m[3], c2: m[2] });
    }
    const sombre = estSombre();
    const lignes = [...traits].sort((a, b) => POIDS[a[0].split("|")[0]] - POIDS[b[0].split("|")[0]]).map(([k, d]) => {
      const [genre, couleur] = k.split("|"), w = Math.max(1, Math.round((POIDS[genre] || 1) * Math.min(1, this.z * 1.2)));
      return `<path d="${d}" stroke="${sombre ? texteLisible(couleur, PAPIER_SOMBRE) + "99" : couleur}" stroke-width="${w}"` +
        `${TIRETS[genre] ? ` stroke-dasharray="${TIRETS[genre]}"` : ""}/>`;
    }).join("");
    return html + `<svg class="gr-traits">${lignes}</svg>`;
  }
  htmlAnnotations() {
    let d = this.corps.querySelector(".gr-notes");
    if (!d) { d = document.createElement("div"); d.className = "gr-notes"; this.corps.children[1].append(d); }
    d.innerHTML = !this.o.annotations ? "" : this.o.annotations().map(n => {
      const [l, c] = position(n.a), r = this.rect({ l1: l, c1: c, l2: l, c2: c });
      return r.h ? `<span style="left:${r.x + 6}px;top:${r.y}px;height:${r.h}px">${n.html}</span>` : "";
    }).join("");
  }

  // ---------------------------------------------------------------- graphiques (Chart.js)
  graphiques() {
    this.charts = this.f.graphiques.map(g => {
      const boite = document.createElement("div");
      boite.className = "gr-graph";
      boite.innerHTML = `<strong>${esc(g.titre)}</strong><div><canvas role="img" aria-label="${esc(g.titre)}"></canvas>` +
        `<p>Aucune heure pour l'instant</p></div>`;
      this.corps.children[1].append(boite);
      return { g, boite, canvas: boite.querySelector("canvas"), chart: null };
    });
    this.placeGraphiques();
  }
  placeGraphiques() {
    for (const x of this.charts) {
      Object.assign(x.boite.style, { left: this.xs[x.g.col] + "px", top: this.ys[x.g.ligne] + "px",
        width: x.g.largeur * this.z + "px", height: x.g.hauteur * this.z + "px", fontSize: 15 * this.z + "px" });
    }
    this.majGraphiques();
  }
  lisPlage(ref) {
    const z = zone(ref), res = [];
    for (let l = z.l1; l <= z.l2; l++) for (let c = z.c1; c <= z.c2; c++) res.push(this.o.valeur(l, c));
    return res;
  }
  majGraphiques() {
    if (!this.charts.length) return;
    const css = getComputedStyle(document.documentElement), coul = n => css.getPropertyValue(n).trim();
    const teintes = ["--s1", "--s2", "--s3", "--s4", "--s5", "--s6", "--s7", "--s8", "--s9", "--s0"].map(coul);
    const z = this.z, police = { size: Math.max(7, 12 * z), family: "Segoe UI, system-ui, sans-serif" };
    for (const x of this.charts) {
      const noms = this.lisPlage(x.g.libelles).map(v => String(v ?? ""));
      const vals = this.lisPlage(x.g.valeurs).map(v => typeof v === "number" ? v : 0);
      const total = vals.reduce((a, b) => a + b, 0), nb = v => formate(v, "#,##0.0#"), anneau = x.g.type === "anneau";
      x.boite.classList.toggle("vide", !vals.some(v => v > 0));
      const libelles = anneau ? noms.map((n, i) => `${n} : ${nb(vals[i])}${vals[i] ? ` (${formate(vals[i] / total, "0%")})` : ""}`) : noms;
      if (x.chart) x.chart.destroy();
      x.chart = new Chart(x.canvas, {
        type: anneau ? "doughnut" : "bar",
        data: { labels: libelles, datasets: [{ label: x.g.titre, data: vals, backgroundColor: anneau ? teintes : teintes[0],
          borderColor: coul("--surface"), borderWidth: anneau ? 2 : 0, borderRadius: anneau ? 0 : 4 * z, maxBarThickness: 18 * z }] },
        options: {
          responsive: true, maintainAspectRatio: false, animation: false, indexAxis: "y", cutout: "55%",
          layout: { padding: 4 * z },
          plugins: {
            legend: { display: anneau, position: "right",
              labels: { color: coul("--text"), font: police, boxWidth: 10 * z, boxHeight: 10 * z, padding: 5 * z } },
            tooltip: { callbacks: { label: t => " " + (anneau ? t.label : nb(t.raw)), title: t => anneau ? "" : t[0].label } },
          },
          scales: anneau ? {} : {
            x: { beginAtZero: true, grid: { color: coul("--border") }, border: { display: false },
              ticks: { color: coul("--muted"), font: police, callback: v => nb(v) } },
            y: { grid: { display: false }, border: { color: coul("--border-strong") },
              ticks: { color: coul("--text"), font: police, autoSkip: false } },
          },
        },
      });
    }
  }

  // ---------------------------------------------------------------- sélection
  plage() {  // rectangle sélectionné, agrandi aux fusions qu'il touche
    let p = { l1: Math.min(this.a.l, this.b.l), l2: Math.max(this.a.l, this.b.l), c1: Math.min(this.a.c, this.b.c), c2: Math.max(this.a.c, this.b.c) };
    for (let change = true; change;) {
      change = false;
      for (const m of this.f.fusions) {
        if (m[1] > p.l2 || m[3] < p.l1 || m[0] > p.c2 || m[2] < p.c1) continue;
        const q = { l1: Math.min(p.l1, m[1]), l2: Math.max(p.l2, m[3]), c1: Math.min(p.c1, m[0]), c2: Math.max(p.c2, m[2]) };
        if (q.l1 !== p.l1 || q.l2 !== p.l2 || q.c1 !== p.c1 || q.c2 !== p.c2) { p = q; change = true; }
      }
    }
    return p;
  }
  place(l, c, { etend = false, defile = true } = {}) {
    if (this.o.lecture) return;
    l = Math.max(1, Math.min(this.f.lignes, l)); c = Math.max(1, Math.min(this.f.colonnes, c));
    this.fermeListe();
    if (etend) this.b = { l, c }; else { this.a = this.maitre(l, c); this.b = { ...this.a }; }
    if (defile) this.montre(etend ? this.b : this.a);
    this.montreSelection();
    this.prepareEditeur();
    this.o.selection(this.a.l, this.a.c, this.plage());
  }
  montre({ l, c }) {  // fait défiler jusqu'à la cellule
    const h = this.hote, r = this.rect(this.etendue(l, c));
    if (l > this.f.fige[0]) {
      const haut = h.scrollTop + this.figeH, bas = h.scrollTop + h.clientHeight - ENTETE_H;
      if (r.y < haut) h.scrollTop = r.y - this.figeH;
      else if (r.y + r.h > bas) h.scrollTop = Math.min(r.y - this.figeH, r.y + r.h - h.clientHeight + ENTETE_H);
    }
    if (c > this.f.fige[1]) {
      const g = h.scrollLeft + this.figeL, d = h.scrollLeft + h.clientWidth - ENTETE_L;
      if (r.x < g) h.scrollLeft = r.x - this.figeL;
      else if (r.x + r.w > d) h.scrollLeft = Math.min(r.x - this.figeL, r.x + r.w - h.clientWidth + ENTETE_L);
    }
  }
  montreEntetes() {
    if (this.o.lecture) return;
    const p = this.plage();
    for (const z of [this.lettres, this.lettresF]) for (const i of z.children) i.classList.toggle("on", i.dataset.c >= p.c1 && i.dataset.c <= p.c2);
    for (const z of [this.numeros, this.numerosF]) for (const i of z.children) i.classList.toggle("on", i.dataset.l >= p.l1 && i.dataset.l <= p.l2);
  }
  montreSelection() {
    if (this.o.lecture) return;
    const p = this.plage(), r = this.rect(p), act = this.etendue(this.a.l, this.a.c), ra = this.rect(act), a = adresse(this.a.l, this.a.c);
    const multiple = p.l1 !== act.l1 || p.l2 !== act.l2 || p.c1 !== act.c1 || p.c2 !== act.c2;
    const boite = (cls, q, reste = "") => `<div class="${cls}" style="left:${q.x}px;top:${q.y}px;width:${q.w}px;height:${q.h}px">${reste}</div>`;
    const verrou = this.o.verrouillee(this.a.l, this.a.c), coche = this.o.coche && this.o.coche(a);
    const liste = !verrou && !coche && this.o.choix(a);
    const html = (multiple ? boite("plage", r) : "") +
      boite("active", ra, (verrou ? `<span class="cadenas">${icon("lock")}</span>` : "") +
        (liste ? `<button type="button" class="fleche" tabindex="-1" aria-label="Ouvrir la liste">${icon("down")}</button>` : "")) +
      (this.recopie ? boite("recopie", this.rect(this.recopie)) : "") +
      `<div class="poignee" style="left:${r.x + r.w - 4}px;top:${r.y + r.h - 4}px"></div>`;
    for (const z of [this.corps, this.haut, this.gauche, this.coin]) z.children[2].innerHTML = html;
    this.montreEntetes();
  }
  zoneDe(l, c) {
    const h = l <= this.f.fige[0], g = c <= this.f.fige[1];
    return h && g ? this.coin : h ? this.haut : g ? this.gauche : this.corps;
  }
  bouge(dl, dc, etend, saut) {
    const d = etend ? this.b : this.a, e = this.etendue(d.l, d.c);
    const dedans = (l, c) => l >= 1 && l <= this.f.lignes && c >= 1 && c <= this.f.colonnes;
    const plein = (l, c) => dedans(l, c) && !estVide(this.o.valeur(l, c));
    let l = dl > 0 ? e.l2 + 1 : dl < 0 ? e.l1 - 1 : d.l, c = dc > 0 ? e.c2 + 1 : dc < 0 ? e.c1 - 1 : d.c;
    while (dl && dedans(l, c) && this.ys[l + 1] === this.ys[l]) l += dl;  // lignes masquées
    if (!dedans(l, c)) return;
    if (saut) {  // Ctrl + flèche : jusqu'au bord du bloc rempli
      if (plein(d.l, d.c) && plein(l, c)) while (plein(l + dl, c + dc)) { l += dl; c += dc; }
      else while (!plein(l, c) && dedans(l + dl, c + dc)) { l += dl; c += dc; }
    }
    this.place(l, c, { etend });
  }

  // ---------------------------------------------------------------- saisie
  installeSaisie(ecoute) {
    const ed = this.ed = document.createElement("textarea");
    Object.assign(ed, { className: "gr-ed", spellcheck: false, autocomplete: "off", rows: 1 });
    ed.setAttribute("aria-label", "Cellule active");
    this.corps.append(ed);
    ecoute(this.hote, "pointerdown", e => this.souris(e));
    ecoute(this.hote, "dblclick", e => {
      if (!this.mode && !e.target.closest(".gr-lettres,.gr-numeros,.gr-angle,.gr-liste,.fleche")) this.ouvre();
    });
    ecoute(ed, "input", () => {
      if (!this.mode) {  // première lettre tapée : remplace le contenu, comme dans Excel
        if (!this.modifiable()) { ed.value = ""; return; }
        this.mode = "frappe"; ed.classList.add("on");
      }
      this.tailleEditeur();
      if (this.o.frappe) this.o.frappe(ed.value);
    });
    ecoute(ed, "keydown", e => this.touche(e));
    ecoute(ed, "blur", () => { if (!this.deplace && this.mode) this.valide(0, 0, false); });
    ecoute(ed, "copy", e => { if (!this.mode) { e.preventDefault(); this.copie(e); } });
    ecoute(ed, "cut", e => { if (!this.mode) { e.preventDefault(); this.copie(e); this.efface(); } });
    ecoute(ed, "paste", e => { if (!this.mode) { e.preventDefault(); this.colle(e.clipboardData.getData("text/plain")); } });
  }
  modifiable() {
    if (this.o.coche && this.o.coche(adresse(this.a.l, this.a.c))) return false;
    if (!this.o.verrouillee(this.a.l, this.a.c)) return true;
    this.o.avis("Cette cellule contient une formule : elle est verrouillée.");
    return false;
  }
  prepareEditeur() {  // le champ de saisie, invisible, suit la cellule active et garde le clavier
    const r = this.rect(this.etendue(this.a.l, this.a.c)), cible = this.zoneDe(this.a.l, this.a.c), ed = this.ed;
    const focus = document.activeElement === ed;
    this.deplace = true;
    if (ed.parentNode !== cible) cible.append(ed);
    this.mode = null; ed.value = ""; ed.className = "gr-ed";
    ed.style.cssText = `left:${r.x}px;top:${r.y}px;width:${r.w}px;height:${r.h}px`;
    if (focus) ed.focus({ preventScroll: true });
    this.deplace = false;
  }
  prendsFocus() { this.ed.focus({ preventScroll: true }); }
  tailleEditeur() {
    const ed = this.ed, r = this.rect(this.etendue(this.a.l, this.a.c)), s = this.style(this.a.l, this.a.c);
    const w = Math.max(...ed.value.split("\n").map(t => largeurTexte(t, s))) * this.z + 14;
    ed.style.width = Math.max(r.w, Math.min(w, 520)) + "px";
    ed.style.height = "0"; ed.style.height = Math.max(r.h, ed.scrollHeight) + "px";
  }
  ouvre() {  // F2 ou double-clic
    const a = adresse(this.a.l, this.a.c);
    if (!this.modifiable()) return;
    if (this.o.choix(a)) { this.ouvreListe(); return; }
    const x = this.cellule(this.a.l, this.a.c);
    this.mode = "edition";
    this.ed.className = "gr-ed on" + (x ? " s" + x[1] : "");
    this.ed.value = this.o.edition(this.a.l, this.a.c);
    this.tailleEditeur(); this.prendsFocus();
    this.ed.setSelectionRange(this.ed.value.length, this.ed.value.length);
  }
  valide(dl, dc, focus = true) {
    const { l, c } = this.a, txt = this.ed.value;
    this.mode = null;
    this.prepareEditeur();
    this.o.ecrit([[l, c, txt, true]]);
    if (focus) { this.prendsFocus(); if (dl || dc) this.bouge(dl, dc); }
  }
  abandonne() { this.prepareEditeur(); this.prendsFocus(); this.o.selection(this.a.l, this.a.c, this.plage()); }
  bascule() {
    const { l, c } = this.a, k = this.o.coche(adresse(l, c));
    this.o.ecrit([[l, c, this.o.valeur(l, c) === k[0] ? k[1] : k[0], false]]);
  }
  efface() {
    const p = this.plage(), liste = [];
    for (let l = p.l1; l <= p.l2; l++) for (let c = p.c1; c <= p.c2; c++) {
      const m = this.maitre(l, c);
      if (m.l === l && m.c === c) liste.push([l, c, null, false]);
    }
    this.o.ecrit(liste, { plusieurs: liste.length > 1 });
  }
  copie(e) {
    const p = this.plage(), lignes = [];
    for (let l = p.l1; l <= p.l2; l++) {
      const x = [];
      for (let c = p.c1; c <= p.c2; c++) {
        const m = this.maitre(l, c);
        x.push(m.l === l && m.c === c ? texteEdition(this.o.valeur(l, c), this.style(l, c).n) : "");
      }
      lignes.push(x);
    }
    e.clipboardData.setData("text/plain", versTsv(lignes));
  }
  colle(txt) {
    if (!txt) return;
    const bloc = depuisTsv(txt), p = this.plage(), h = bloc.length, w = Math.max(...bloc.map(x => x.length));
    // Comme Excel : le bloc est répété si la sélection en est un multiple
    const nl = p.l2 - p.l1 + 1, nc = p.c2 - p.c1 + 1, seule = !!this.fusion(p.l1, p.c1) && h === 1 && w === 1;
    const repete = !seule && nl % h === 0 && nc % w === 0;
    const H = repete ? nl : h, W = repete ? nc : w, liste = [];
    for (let i = 0; i < H; i++) for (let j = 0; j < W; j++) {
      const t = bloc[i % h][j % w];
      if (t !== undefined) liste.push([p.l1 + i, p.c1 + j, t, true]);
    }
    this.o.ecrit(liste, { plusieurs: true });
    this.b = { l: Math.min(this.f.lignes, p.l1 + H - 1), c: Math.min(this.f.colonnes, p.c1 + W - 1) };
    this.montreSelection();
  }
  recopieVers(q) {  // poignée, Ctrl+D, Ctrl+R : répète la sélection dans q
    const p = this.plage(), nl = p.l2 - p.l1 + 1, nc = p.c2 - p.c1 + 1, liste = [];
    for (let l = q.l1; l <= q.l2; l++) for (let c = q.c1; c <= q.c2; c++) {
      if (l >= p.l1 && l <= p.l2 && c >= p.c1 && c <= p.c2) continue;
      const v = this.o.valeur(p.l1 + (((l - p.l1) % nl) + nl) % nl, p.c1 + (((c - p.c1) % nc) + nc) % nc);
      liste.push([l, c, estVide(v) ? null : v, false]);
    }
    if (liste.length) this.o.ecrit(liste, { plusieurs: true });
    this.a = this.maitre(q.l1, q.c1); this.b = { l: q.l2, c: q.c2 };
    this.montreSelection(); this.prepareEditeur();
  }

  // ---------------------------------------------------------------- clavier
  touche(e) {
    const ctrl = e.ctrlKey || e.metaKey, k = e.key, maj = e.shiftKey, a = adresse(this.a.l, this.a.c);
    const fleche = { ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1] }[k];
    const fait = fn => { e.preventDefault(); e.stopPropagation(); fn(); };
    if (this.liste) {
      const n = this.liste.options.length;
      if (k === "ArrowDown" || k === "ArrowUp") return fait(() => this.surligne((this.liste.i + (k === "ArrowDown" ? 1 : n - 1)) % n));
      if (k === "Enter" || k === "Tab") return fait(() => this.prendsChoix(this.liste.i));
      if (k === "Escape") return fait(() => this.fermeListe());
    }
    if (this.mode) {
      if (k === "Enter" && e.altKey) return fait(() => { this.ed.setRangeText("\n", this.ed.selectionStart, this.ed.selectionEnd, "end"); this.tailleEditeur(); });
      if (k === "Enter") return fait(() => this.valide(maj ? -1 : 1, 0));
      if (k === "Tab") return fait(() => this.valide(0, maj ? -1 : 1));
      if (k === "Escape") return fait(() => this.abandonne());
      if (k === "F2") return fait(() => { this.mode = "edition"; });
      if (this.mode === "frappe" && fleche) return fait(() => this.valide(...fleche));
      return;
    }
    if (k === "ArrowDown" && e.altKey) return fait(() => this.ouvreListe());
    if (fleche) return fait(() => this.bouge(...fleche, maj, ctrl));
    if (k === "Enter") return fait(() => this.bouge(maj ? -1 : 1, 0));
    if (k === "Tab") return fait(() => this.bouge(0, maj ? -1 : 1));
    if (k === "Home") return fait(() => this.place(ctrl ? 1 : (maj ? this.b : this.a).l, 1, { etend: maj }));
    if (k === "End" && ctrl) return fait(() => this.place(this.f.lignes, this.f.colonnes, { etend: maj }));
    if (k === "PageDown" || k === "PageUp") return fait(() => {
      const d = maj ? this.b : this.a, pas = Math.max(50, this.hote.clientHeight - ENTETE_H - this.figeH - 30);
      this.place(this.cherche(this.ys, Math.max(0, this.ys[d.l] + (k === "PageDown" ? pas : -pas))), d.c, { etend: maj });
    });
    if (k === "Delete" || k === "Backspace") return fait(() => this.efface());
    if (k === "F2") return fait(() => this.ouvre());
    if (k === "Escape") return fait(() => { this.b = { ...this.a }; this.montreSelection(); });
    if (k === " " && !ctrl && this.o.coche && this.o.coche(a)) return fait(() => this.bascule());
    if (!ctrl || e.altKey) return;
    const t = k.toLowerCase(), p = this.plage();
    if (t === "z") return fait(() => maj ? this.o.refait() : this.o.annule());
    if (t === "y") return fait(() => this.o.refait());
    if (t === "a") return fait(() => { this.a = this.maitre(1, 1); this.b = { l: this.f.lignes, c: this.f.colonnes }; this.montreSelection(); });
    if (t === "d" && p.l2 > p.l1) return fait(() => { this.a = { l: p.l1, c: p.c1 }; this.b = { l: p.l1, c: p.c2 }; this.recopieVers(p); });
    if (t === "r" && p.c2 > p.c1) return fait(() => { this.a = { l: p.l1, c: p.c1 }; this.b = { l: p.l2, c: p.c1 }; this.recopieVers(p); });
    if (t === "d") fait(() => {});
  }

  // ---------------------------------------------------------------- souris
  sous(e) {  // cellule sous le pointeur
    const r = this.hote.getBoundingClientRect(), px = e.clientX - r.left - ENTETE_L, py = e.clientY - r.top - ENTETE_H;
    const x = px < this.figeL ? px : px + this.hote.scrollLeft, y = py < this.figeH ? py : py + this.hote.scrollTop;
    return { l: this.cherche(this.ys, Math.max(0, y)), c: this.cherche(this.xs, Math.max(0, x)) };
  }
  souris(e) {
    const cible = e.target;
    if (e.button !== 0 || cible === this.hote || cible.closest(".gr-liste,.gr-graph") || (cible === this.ed && this.mode)) return;
    e.preventDefault();
    if (this.mode) this.valide(0, 0);
    this.prendsFocus();
    if (cible.closest(".fleche")) { if (this.liste) this.fermeListe(); else this.ouvreListe(); return; }
    const s = this.sous(e), lettre = cible.closest(".gr-lettres i"), num = cible.closest(".gr-numeros i"), angle = cible.closest(".gr-angle");
    const poignee = !!cible.closest(".poignee"), depart = this.plage();
    if (lettre || num || angle) {
      this.fermeListe();
      this.a = { l: num ? +num.dataset.l : 1, c: lettre ? +lettre.dataset.c : 1 };
      this.b = { l: num ? +num.dataset.l : this.f.lignes, c: lettre ? +lettre.dataset.c : this.f.colonnes };
      this.montreSelection(); this.prepareEditeur();
      if (angle) return;
    } else if (!poignee) {
      this.place(s.l, s.c, { etend: e.shiftKey, defile: false });
      if (!e.shiftKey && cible.closest(".coche")) { this.bascule(); return; }
    }
    const bouge = ev => {
      const r = this.hote.getBoundingClientRect(), h = this.hote;
      if (ev.clientY > r.bottom - 24) h.scrollTop += 24; else if (ev.clientY < r.top + ENTETE_H + this.figeH) h.scrollTop -= 24;
      if (ev.clientX > r.right - 24) h.scrollLeft += 24; else if (ev.clientX < r.left + ENTETE_L + this.figeL) h.scrollLeft -= 24;
      const t = this.sous(ev);
      if (poignee) {  // recopie dans une seule direction, la plus éloignée
        const dl = Math.max(t.l - depart.l2, depart.l1 - t.l, 0), dc = Math.max(t.c - depart.c2, depart.c1 - t.c, 0);
        this.recopie = dl >= dc ? { ...depart, l1: Math.min(depart.l1, t.l), l2: Math.max(depart.l2, t.l) }
                                : { ...depart, c1: Math.min(depart.c1, t.c), c2: Math.max(depart.c2, t.c) };
      } else this.b = lettre ? { l: this.f.lignes, c: t.c } : num ? { l: t.l, c: this.f.colonnes } : t;
      this.montreSelection();
    };
    const fin = () => {
      window.removeEventListener("pointermove", bouge); window.removeEventListener("pointerup", fin);
      if (this.recopie) { const q = this.recopie; this.recopie = null; this.recopieVers(q); }
      this.o.selection(this.a.l, this.a.c, this.plage());
    };
    window.addEventListener("pointermove", bouge); window.addEventListener("pointerup", fin);
  }

  // ---------------------------------------------------------------- listes déroulantes
  ouvreListe() {
    this.fermeListe();
    const { l, c } = this.a, options = this.o.verrouillee(l, c) ? null : this.o.choix(adresse(l, c));
    if (!options) return;
    const r = this.rect(this.etendue(l, c)), d = document.createElement("div");
    d.className = "gr-liste"; d.setAttribute("role", "listbox");
    d.style.cssText = `left:${r.x}px;top:${r.y + r.h}px;min-width:${Math.max(r.w, 120)}px`;
    d.innerHTML = options.map((x, i) => `<div role="option" data-i="${i}">${esc(x.texte)}</div>`).join("");
    d.addEventListener("pointerdown", e => {
      const x = e.target.closest("[data-i]");
      e.preventDefault(); e.stopPropagation();
      if (x) this.prendsChoix(+x.dataset.i);
    });
    this.zoneDe(l, c).append(d);
    this.liste = { d, options, i: 0 };
    this.surligne(Math.max(0, options.findIndex(x => x.actuel)));
    const bas = d.getBoundingClientRect().bottom - this.hote.getBoundingClientRect().bottom + 16;
    if (bas > 0) this.hote.scrollTop += bas;
  }
  surligne(i) { this.liste.i = i; [...this.liste.d.children].forEach((x, k) => x.setAttribute("aria-selected", k === i)); }
  prendsChoix(i) {
    const v = this.liste.options[i].v;
    this.fermeListe(); this.o.ecrit([[this.a.l, this.a.c, v, false]]); this.prendsFocus();
  }
  fermeListe() { if (this.liste) { this.liste.d.remove(); this.liste = null; } }
}
