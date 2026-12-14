// Pages FDV : affichage des champs décrits par le serveur (/api/fdv/schema), enregistrement automatique,
// recalcul, exports. Aucun calcul métier ici : toutes les valeurs calculées viennent du fichier Excel recalculé.
const PAGE = document.body.dataset.page;
const page = $("#page"), messages = $("#messages");
let ch = null;        // état du chiffrage : {id, client, entrees, valeurs, a_jour, …}
let sections = [];    // sections de la page

// ------------------------------------------------------------------ nombres
const nf = (v, min, max) => v.toLocaleString("fr-FR", { minimumFractionDigits: min, maximumFractionDigits: max });
function affiche(v, fmt) {
  if (v === null || v === undefined || v === "") return "–";
  if (typeof v !== "number") return String(v);
  if (fmt === "pct") return nf(v * 100, 0, 2) + " %";
  if (fmt === "eur") return nf(v, 2, 2) + " €";
  if (fmt === "h") return nf(v, 1, 1) + " h";
  return nf(v, 0, 2);
}
// Valeur enregistrée -> texte du champ (12 chiffres significatifs : pas d'arrondi visible)
function saisieTexte(v, kind) {
  if (v === null || v === undefined) return "";
  if (kind === "percent") v = v * 100;
  return typeof v === "number" ? String(Number(v.toPrecision(12))).replace(".", ",") : String(v);
}
// Texte du champ -> valeur à enregistrer ; undefined si ce n'est pas un nombre
function lire(champ, kind) {
  if (champ.type === "checkbox") return champ.checked ? "Oui" : "Non";
  const t = champ.value.trim();
  if (t === "") return null;
  if (kind !== "number" && kind !== "percent") return t;
  const n = Number(t.replace(/\s/g, "").replace(",", "."));
  if (!Number.isFinite(n)) return undefined;
  return kind === "percent" ? Number((n / 100).toPrecision(14)) : n;
}

// ------------------------------------------------------------------ champs
const estNombre = f => f.kind === "number" || f.kind === "percent";
function saisie(f, aria) {
  const v = ch.entrees[f.key];
  const attrs = `data-key="${esc(f.key)}" data-kind="${f.kind}"` + (aria ? ` aria-label="${esc(aria)}"` : "");
  if (f.kind === "list") {
    const noms = f.labels || {};
    const texte = o => o === "auto" ? `Comme le niveau (${ch.entrees[f.niveau]})` : noms[o] || o;
    const vide = v === null || v === undefined || !f.options.includes("Oui") ? `<option value=""></option>` : "";
    return `<select ${attrs}${f.niveau ? ` data-niveau="${esc(f.niveau)}"` : ""}>${vide}${f.options.map(o =>
      `<option value="${esc(o)}" ${o === v ? "selected" : ""}>${esc(texte(o))}</option>`).join("")}</select>`;
  }
  if (f.kind === "date") return `<input type="date" ${attrs} value="${esc(v || "")}">`;
  return `<input type="text" ${estNombre(f) ? 'inputmode="decimal"' : ""} autocomplete="off" ${attrs}
    placeholder="${esc(f.placeholder || "")}" value="${esc(saisieTexte(v, f.kind))}">`;
}
const calcule = c => `<output data-calc="${esc(c.calc)}" data-fmt="${c.fmt}">${esc(affiche(ch.valeurs[c.calc], c.fmt))}</output>`;

function champForm(f) {
  if (f.calc) return `<div class="computed"><span>${esc(f.label)}</span>${calcule(f)}</div>`;
  const unite = f.unit || (f.kind === "percent" ? "%" : "");
  const notes = f.hint ? [esc(f.hint)] : [];
  if (f.recommande !== undefined) notes.push(`recommandé : ${affiche(f.recommande, "pct")}`);
  if (f.coef && ch.coefs_matching && Math.abs(ch.coefs_matching[f.key] - (ch.entrees[f.key] || 0)) > 1e-9) {
    notes.push(`saisi dans le matching : ${affiche(ch.coefs_matching[f.key], "pct")}`);
  }
  if (f.recommandation_marche) notes.push(`<span data-reco>${esc(recommandation(f.recommandation_marche))}</span>`);
  return `<label class="field"><span>${esc(f.label)}</span>
    <span class="with-unit">${saisie(f)}${unite ? `<span class="unit">${esc(unite)}</span>` : ""}</span>
    ${notes.map(n => `<span class="caption">${n}</span>`).join("")}</label>`;
}
function recommandation(r) {
  const m = ch.entrees["FDV!type_marche"];
  return m ? `recommandé : ${r[m]}` : `recommandé : ${r.mono} en mono-site, ${r.multi} en multi-site`;
}

// ------------------------------------------------------------------ sections
const kpi = f => `<div class="counter"><div class="n">${calcule(f)}</div><div class="l"><span>${esc(f.label)}</span></div></div>`;
const RENDU = {
  form(s) {
    if (s.layout === "totals") {
      return `<div class="totals">${s.fields.map(f => `<div>${esc(f.label)}${calcule(f)}</div>`).join("")}</div>`;
    }
    let corps;
    if (s.layout === "checks") {
      corps = `<div class="checks">${s.fields.map(f => `<label class="check-line"><input type="checkbox" data-key="${esc(f.key)}"
        data-kind="list" ${ch.entrees[f.key] === "Oui" ? "checked" : ""}><span>${esc(f.label)}</span></label>`).join("")}</div>`;
    } else if (s.layout === "kpis") {
      corps = `<div class="counters kpis">${s.fields.map(kpi).join("")}</div>`;
    } else if (s.layout === "notes") {
      corps = `<div class="box notes">${s.fields.map(f => `<div>${esc(f.label)}${calcule(f)}</div>`).join("")}</div>`;
    } else corps = `<div class="fields">${s.fields.map(champForm).join("")}</div>`;
    const v = s.visible ? ` data-visible-key="${esc(s.visible.key)}" data-visible-value="${esc(s.visible.value)}"` : "";
    return `<section class="section"${v}>${s.title ? `<h2>${esc(s.title)}</h2>` : ""}` +
      `${s.help ? `<p class="caption">${esc(s.help)}</p>` : ""}${corps}</section>`;
  },
  grid(s) {
    const droite = s.columns.map((_, i) => i > 0 && s.rows.some(r => {
      const c = r.cells[i];
      return c && (c.calc ? c.fmt !== "text" : estNombre(c));
    }));
    const cellule = (c, i) => {
      const html = c.calc ? calcule(c)
        : c.key ? saisie(c, c.label) + (c.kind === "percent" ? '<span class="unit">%</span>' : "") : esc(c.text || "");
      return `<td class="${droite[i] ? "r" : ""}">${html}</td>`;
    };
    return `<section class="section"><h2>${esc(s.title)}</h2>${s.help ? `<p class="caption">${esc(s.help)}</p>` : ""}
      <div class="grid-wrap"><table class="grid"><thead><tr>${s.columns.map((c, i) =>
        `<th class="${droite[i] ? "r" : ""}">${esc(c)}</th>`).join("")}</tr></thead>
      <tbody>${s.rows.map(r => `<tr class="${r.total ? "total" : ""}">${r.cells.map(cellule).join("")}</tr>`).join("")}</tbody></table></div></section>`;
  },
  prestations: () => `<div id="prestations"></div>`,
  recap: s => recap(s),
};

function dessine() {
  page.innerHTML = sections.map(s => RENDU[s.type](s)).join("");
  visibilite();
  const p = sections.find(s => s.type === "prestations");
  if (p) montePrestations(p);
}
// Met à jour les valeurs calculées sans toucher aux champs de saisie
function rafraichit() {
  if (PAGE === "recapitulatif") return dessine();
  if (PAGE === "equipements") return chargeEquipements();
  page.querySelectorAll("[data-calc]").forEach(o => { o.textContent = affiche(ch.valeurs[o.dataset.calc], o.dataset.fmt); });
}
function visibilite() {
  page.querySelectorAll("[data-visible-key]").forEach(s => {
    s.hidden = ch.entrees[s.dataset.visibleKey] !== s.dataset.visibleValue;
  });
}

// ------------------------------------------------------------------ enregistrement automatique
let attente = {}, minuteur = null, file = Promise.resolve(), refus = false;

function modifie(champ) {
  const { key, kind } = champ.dataset;
  const v = lire(champ, kind);
  erreurChamp(champ, v === undefined ? "Entrez un nombre." : "");
  if (v === undefined) { delete attente[key]; return; }
  ch.entrees[key] = v;
  page.querySelectorAll(`[data-niveau="${CSS.escape(key)}"] option[value="auto"]`).forEach(o => {
    o.textContent = `Comme le niveau (${v})`;
  });
  const reco = $("[data-reco]", page);
  if (reco) {
    const f = sections.flatMap(s => s.fields || []).find(x => x.recommandation_marche);
    reco.textContent = recommandation(f.recommandation_marche);
  }
  visibilite();
  programme(key, v);
}
function programme(key, v) {
  attente[key] = v;
  clearTimeout(minuteur);
  minuteur = setTimeout(enregistre, 500);
}
function erreurChamp(champ, texte) {
  const hote = champ.closest("label, td"), ancien = $(".field-error", hote);
  if (ancien) ancien.remove();
  if (!texte) { champ.removeAttribute("aria-invalid"); return; }
  champ.setAttribute("aria-invalid", "true");
  hote.insertAdjacentHTML("beforeend", `<span class="field-error">${esc(texte)}</span>`);
}
// Envoie les champs modifiés, un envoi après l'autre ; renvoie true si tout est enregistré
function enregistre() {
  clearTimeout(minuteur);
  file = file.then(async () => {
    const lot = attente;
    attente = {};
    if (!Object.keys(lot).length) return !refus;
    try {
      const r = await api(`/fdv/${ch.id}/entrees`, { method: "PUT", body: { entrees: lot } });
      ch.a_jour = r.a_jour;
      refus = false;
      $("#save-errors").innerHTML = "";
      if ("FDV!C6" in lot) ch.client = lot["FDV!C6"] || "";
    } catch (e) {
      refus = true;
      attente = { ...lot, ...attente };  // renvoyé avec la prochaine correction
      showError($("#save-errors"), e, "Non enregistré");
    }
    etatBarre();
    return !refus;
  });
  return file;
}
window.addEventListener("pagehide", () => {  // départ de la page avant la fin du délai
  if (!ch || !Object.keys(attente).length || refus) return;
  fetch(`/api/fdv/${ch.id}/entrees`, { method: "PUT", keepalive: true, headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ entrees: attente }) });
});
page.addEventListener("input", e => { if (e.target.dataset.key) modifie(e.target); });

// ------------------------------------------------------------------ barre d'actions
function barre() {
  $("#bar").innerHTML = `<div class="fdv-bar">
      <div class="client"><b id="client"></b><span class="etat" id="etat" role="status"></span></div>
      <button type="button" class="small-btn primary" id="recalc">Recalculer</button>
      <button type="button" class="small-btn" id="xlsx">${icon("download")}Exporter Excel</button>
      <button type="button" class="small-btn" id="pdf">${icon("download")}Exporter PDF</button>
      <button type="button" class="small-btn ghost" id="save">Enregistrer le chiffrage</button>
      <button type="button" class="small-btn ghost" id="load">Charger un chiffrage</button>
    </div>`;
  $("#recalc").addEventListener("click", recalcule);
  $("#xlsx").addEventListener("click", () => telecharge("excel", "Calcul et préparation du fichier Excel…"));
  $("#pdf").addEventListener("click", () => telecharge("pdf", "Calcul et préparation du PDF…"));
  $("#save").addEventListener("click", () => telecharge("projet", "Enregistrement…"));
  $("#load").addEventListener("click", chargeFichier);
  $("#bar").insertAdjacentHTML("afterend", `<div id="save-errors"></div>`);
  etatBarre();
}
function etatBarre() {
  $("#client").textContent = ch.client || "Client sans nom";
  const e = $("#etat");
  e.className = "etat" + (ch.a_jour ? "" : " warn");
  e.textContent = ch.a_jour
    ? `À jour, calculé le ${new Date(ch.calcule_le).toLocaleString("fr-FR", { dateStyle: "short", timeStyle: "short" })}`
    : ch.calcule_le ? "Saisies modifiées : recalculez pour mettre à jour les résultats" : "Pas encore calculé";
}
// Enregistre les saisies en attente ; false s'il reste une erreur à corriger
async function pret() {
  if (page.querySelector('[aria-invalid="true"]')) {
    showError(messages, new ApiError(["Corrigez d'abord le champ signalé en rouge."]));
    return false;
  }
  messages.innerHTML = "";
  return enregistre();
}
async function recalcule() {
  if (!await pret()) return;
  const fin = busy("Recalcul du fichier Excel (jusqu'à une trentaine de secondes)…");
  try {
    ch = await api(`/fdv/${ch.id}/recalculer`, { method: "POST" });
    etatBarre(); rafraichit(); alerteMatching();
  } catch (e) { showError(messages, e); }
  finally { fin(); }
}
async function telecharge(quoi, texte) {
  if (!await pret()) return;
  const fin = busy(texte);
  try {
    const res = await fetch(`/api/fdv/${ch.id}/${quoi}`);
    if (!res.ok) throw new ApiError((await res.json().catch(() => ({}))).messages || [`Erreur ${res.status}`], res.status);
    const nom = /filename\*?=(?:utf-8'')?"?([^";]+)"?/i.exec(res.headers.get("Content-Disposition") || "");
    const a = document.createElement("a");
    a.href = URL.createObjectURL(await res.blob());
    a.download = nom ? decodeURIComponent(nom[1]) : quoi;
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 10000);
    if (quoi !== "projet" && !ch.a_jour) { ch = await api(`/fdv/${ch.id}`); etatBarre(); rafraichit(); }
  } catch (e) { showError(messages, e); }
  finally { fin(); }
}
function chargeFichier() {
  const input = el(`<input type="file" accept=".json,application/json">`);
  input.addEventListener("change", async () => {
    const form = new FormData();
    form.append("fichier", input.files[0]);
    try {
      const r = await api("/fdv/charger", { form });
      if (r.ignores.length) flash(`Champs absents du template actuel, ignorés : ${r.ignores.join(", ")}`, "warning");
      else flash("Chiffrage chargé. Recalculez pour afficher les résultats.");
      localStorage.setItem("chiffrage_id", r.id);
      location.reload();
    } catch (e) { showError(messages, e); }
  });
  input.click();
}
function alerteMatching() {
  const ancien = $("#alerte-matching");
  if (ancien) ancien.remove();
  if (!ch.matching_modifie) return;
  const a = el(`<div id="alerte-matching">${msgBox("warning", `Le matching a changé depuis la dernière reprise dans ce chiffrage.
    <button type="button" class="small-btn">Reprendre les nouvelles lignes</button>`)}</div>`);
  $("button", a).addEventListener("click", async () => {
    if (!await pret()) return;
    try {
      await api("/fdv/depuis-session", { method: "POST", body: { session_id: ch.session_id, chiffrage_id: ch.id } });
      location.reload();
    } catch (e) { showError(messages, e); }
  });
  messages.after(a);
}

// ------------------------------------------------------------------ equipements
async function chargeEquipements() {
  const d = await api(`/fdv/${ch.id}/equipements`);
  page.innerHTML = `<p class="muted">${d.rows.length} lignes. Les trois dernières colonnes viennent du recalcul.</p>
    <div class="equip">${dataTable(d.columns, d.rows)}</div>`;
}

// ------------------------------------------------------------------ prestations
function montePrestations(s) {
  const hote = $("#prestations");
  const cols = [["id", "ID équipement"], ["libelle", "Libellé"], ["categorie", "Catégorie"], ["prestation", "Prestation"],
                ["montant", "Montant EUR"], ["periodicite", "Périodicité"]];
  const lignes = (ch.entrees["Prestations!lignes"] || []).map(l => ({ ...l }));

  function envoie() {  // une ligne ajoutée mais encore vide n'est pas envoyée
    const utiles = lignes.filter(l => Object.entries(l).some(([k, v]) => k !== "categorie" && v !== null && v !== undefined));
    ch.entrees["Prestations!lignes"] = utiles;
    programme("Prestations!lignes", utiles);
  }
  const champ = (l, k, nom) => k === "categorie"
    ? `<select data-c="${k}" aria-label="${nom}">${s.categories.map(c => `<option ${c === l[k] ? "selected" : ""}>${esc(c)}</option>`).join("")}</select>`
    : `<input type="text" data-c="${k}" aria-label="${nom}" ${k === "id" ? 'list="ids"' : ""} ${k === "montant" ? 'inputmode="decimal"' : ""} value="${esc(saisieTexte(l[k], "text"))}">`;
  function rend() {
    hote.innerHTML = `<div class="buttons" style="margin-bottom:1rem">
        <button type="button" class="small-btn" data-add>${icon("plus")}Ajouter une ligne</button>
        <button type="button" class="small-btn" data-base>Reprendre le catalogue de la base</button></div>
      <datalist id="ids">${ch.ids.map(i => `<option value="${esc(i)}">`).join("")}</datalist>` +
      (lignes.length ? `<div class="grid-wrap"><table class="grid"><thead><tr>${cols.map(([, t]) => `<th>${t}</th>`).join("")}<th></th></tr></thead>
        <tbody>${lignes.map((l, i) => `<tr data-i="${i}">${cols.map(([k, t]) => `<td>${champ(l, k, t)}</td>`).join("")}
          <td><button type="button" class="small-btn ghost" data-del aria-label="Supprimer la ligne ${i + 1}">${icon("x")}</button></td></tr>`).join("")}</tbody></table></div>`
        : message("info", "Aucune prestation : les consommables et la sous-traitance par équipement comptent 0 dans la FDV."));
  }
  hote.addEventListener("input", e => {
    const tr = e.target.closest("tr[data-i]"), c = e.target.dataset.c;
    if (!tr || !c) return;
    const v = lire(e.target, c === "montant" ? "number" : "text");
    erreurChamp(e.target, v === undefined ? "Entrez un nombre." : "");
    if (v === undefined) return;
    lignes[tr.dataset.i][c] = v;
    envoie();
  });
  hote.addEventListener("click", async e => {
    const del = e.target.closest("[data-del]");
    if (del) { lignes.splice(Number(del.closest("tr").dataset.i), 1); rend(); envoie(); }
    if (e.target.closest("[data-add]")) { lignes.unshift({ categorie: s.categories[0] }); rend(); $("tbody input", hote).focus(); }
    if (e.target.closest("[data-base]")) {
      if (lignes.length && !confirm("Remplacer les lignes actuelles par le catalogue de la base ?")) return;
      try { lignes.splice(0, lignes.length, ...await api("/fdv/catalogue-base")); rend(); envoie(); }
      catch (err) { showError(messages, err); }
    }
  });
  rend();
}

// ------------------------------------------------------------------ récapitulatif
const val = c => c ? ch.valeurs[c.calc] : null;

// parts : [{label, v, couleur}] ; la légende donne chaque valeur, l'infobulle la part
function anneau(titre, parts, unite, dec) {
  const total = parts.reduce((a, p) => a + p.v, 0);
  if (!total) return `<figure class="chart"><figcaption>${esc(titre)}</figcaption><p class="muted">Aucune valeur à afficher.</p></figure>`;
  const pt = (r, a) => `${80 + r * Math.cos(a)} ${80 + r * Math.sin(a)}`;
  let angle = -Math.PI / 2;
  const arcs = parts.filter(p => p.v > 0).map(p => {
    const d = Math.min(p.v / total, .9999) * 2 * Math.PI, a = angle, b = angle += d, g = d > Math.PI ? 1 : 0;
    return `<path style="fill:var(${p.couleur})" d="M${pt(76, a)}A76 76 0 ${g} 1 ${pt(76, b)}L${pt(48, b)}A48 48 0 ${g} 0 ${pt(48, a)}Z">
      <title>${esc(p.label)} : ${nf(p.v, dec, dec)} ${unite} (${nf(100 * p.v / total, 0, 1)} %)</title></path>`;
  }).join("");
  return `<figure class="chart"><figcaption>${esc(titre)}</figcaption><div class="donut">
    <svg viewBox="0 0 160 160" role="img" aria-label="${esc(titre)}">${arcs}<text x="80" y="82">${nf(total, dec, dec)}</text>
      <text class="sub" x="80" y="97">${unite}</text></svg>
    <ul class="legend">${parts.map(p => `<li><i style="background:var(${p.couleur})"></i>${esc(p.label)}<span>${nf(p.v, dec, dec)}</span></li>`).join("")}</ul>
  </div></figure>`;
}
function tableau(titres, lignes) {
  const cellules = (tag, l) => l.map((c, i) => `<${tag} class="${i ? "r" : ""}">${c}</${tag}>`).join("");
  return `<div class="grid-wrap"><table class="grid"><thead><tr>${cellules("th", titres)}</tr></thead>
    <tbody>${lignes.map(l => `<tr>${cellules("td", l)}</tr>`).join("")}</tbody></table></div>`;
}
function recap(s) {
  if (!ch.calcule_le) return message("info", "Cliquez sur « Recalculer » pour afficher le récapitulatif.");
  const lots = s.lots.map(l => ({ label: l.label, v: val(l.heures) || 0 }));
  const max = Math.max(...lots.map(l => l.v));
  // Anneau : une teinte fixe pour chacun des 7 premiers lots, les suivants regroupés (détail dans les barres)
  const NB = 7, reste = lots.slice(NB).reduce((a, l) => a + l.v, 0);
  const partsLots = [...lots.slice(0, NB).map((l, i) => ({ ...l, couleur: `--s${i + 1}` })),
                     { label: "Autres lots", v: reste, couleur: "--s0" }];
  return `<section class="counters kpis" aria-label="Chiffres clés">${s.kpis.map(kpi).join("")}</section>
    <section class="section"><h2>Organigramme prévisionnel</h2>${tableau(["Rôle", "Heures / an", "ETP"],
      s.roles.map(r => [esc(r.label), affiche(val(r.heures), "h"), affiche(val(r.etp))]))}</section>
    <section class="section charts">
      <figure class="chart full"><figcaption>Heures par lot (opérationnel, h / an) : ${affiche(val(s.total_lots))}</figcaption>${lots.map(l =>
        `<div class="hbar" title="${esc(l.label)} : ${nf(l.v, 1, 1)} h / an"><span>${esc(l.label)}</span><div class="plot">
          <div class="fill" style="width:${max ? 85 * l.v / max : 0}%"></div><span class="v">${nf(l.v, 1, 1)}</span></div></div>`).join("")}</figure>
      ${anneau("ETP par rôle", s.etp.map((e, i) => ({ label: e.label, v: val(e.valeur) || 0, couleur: `--s${i + 1}` })), "ETP", 2)}
      ${anneau("Heures par lot", partsLots, "h", 1)}
    </section>
    <section class="section"><h2>Contrôles avant envoi</h2>${tableau(["Contrôle", "Résultat"], s.controles.map(c => {
      const v = val(c.valeur), ok = v === "OK" || v === 0;
      return [esc(c.label), `<span class="status ${ok ? "ok" : "bad"}">${icon(ok ? "ok" : "warn")}${esc(affiche(v))}</span>`];
    }))}</section>`;
}

// ------------------------------------------------------------------ chiffrage en cours
async function chiffrageEnCours() {
  let id = localStorage.getItem("chiffrage_id");
  if (!id && getSessionId()) {
    const c = (await api("/fdv")).find(x => x.session_id === getSessionId());
    if (c) localStorage.setItem("chiffrage_id", id = c.id);
  }
  if (id) {
    try { return await api(`/fdv/${id}`); }
    catch (e) { if (e.status !== 400) throw e; localStorage.removeItem("chiffrage_id"); }
  }
  page.innerHTML = message("warning", "Aucun chiffrage en cours pour cette liste. Validez le matching, puis cliquez sur " +
    "« Continuer vers la FDV » sur la page Résultats, ou chargez un chiffrage enregistré.") +
    `<div class="buttons"><a class="btn primary" href="resultats.html">Aller aux résultats du matching${icon("right")}</a>
     <button type="button" id="load-vide">${icon("upload")}Charger un chiffrage</button></div>`;
  $("#load-vide").addEventListener("click", chargeFichier);
  return null;
}
function suite() {
  const pages = NAV.flatMap(([, p]) => p), i = pages.findIndex(([k]) => k === PAGE);
  const fin = PAGE === "recapitulatif" || PAGE === "materiel";
  const avant = pages[i - 1], apres = fin ? null : pages[i + 1];
  page.insertAdjacentHTML("afterend", `<nav class="flow" aria-label="Page précédente et suivante">
    <a class="btn" href="${avant[1]}">${icon("left")}${avant[2]}</a>
    ${apres ? `<a class="btn" href="${apres[1]}">${apres[2]}${icon("right")}</a>` : ""}</nav>`);
}

(async () => {
  await setupPage(PAGE, $("h1").textContent, { fdv: true });
  try {
    ch = await chiffrageEnCours();
    if (!ch) return;
    barre();
    showFlash(messages);
    alerteMatching();
    if (PAGE === "equipements") await chargeEquipements();
    else { sections = (await api("/fdv/schema"))[PAGE]; dessine(); }
    suite();
  } catch (e) { showError(messages, e); }
})();
