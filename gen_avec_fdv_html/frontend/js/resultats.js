// Page 4 : Résultats
const page = $("#page");
let sid = null;

function render(r) {
  const s = r.summary, k = r.k;
  $("#client-sub").textContent = r.client;
  let html = `<section class="counters" aria-label="Résumé">` +
    counter(s.lignes, "Lignes traitées") + counter(s.auto, "Lignes sûres acceptées", "c-auto") +
    counter(s.a_la_main, "Validées à la main") + counter(s.sous_traites, "Sous-traitées") +
    counter(s.non_pris, "Non prises en compte") + counter(s.nouveaux_crees, "Nouveaux équipements créés") +
    `</section>`;

  // Bloc principal : total + téléchargement
  const detail = r.k_columns.map(col => {
    const n = col.startsWith("h/an ") ? col.slice(5) : col;
    return `${esc(n[0].toUpperCase() + n.slice(1))} : <b>${hours(r.totals[col])}</b>`;
  }).join(" · ");
  html += `<div class="box download-card">
      <div>
        <div class="muted small">Total de la liste</div>
        <div class="total">${hours(r.totals[r.col_total])}</div>
        <p class="caption">Maintenance préventive, quantités comprises, hors lignes sous-traitées et non prises en compte.</p>
        ${detail ? `<p class="small">${detail}</p>` : ""}
      </div>
      <a class="btn primary btn-lg" id="download" href="/api/sessions/${encodeURIComponent(sid)}/export">${icon("download")}Télécharger</a>
    </div>
    <div id="download-errors"></div>`;

  html += `<div class="strip"><p>Suite du chiffrage : cahier des charges, taux, marges et prix de vente.</p>
      <button type="button" id="vers-fdv">Continuer vers la FDV${icon("right")}</button></div>
    <div id="fdv-errors"></div>`;

  if (k.ajoutes && k.ajoutes.length) {
    html += message("success", `Les coefficients ${k.ajoutes.join(", ")} ont été ajoutés (vides) dans la feuille ` +
      "Parametres de la base. Renseignez leur valeur dans Excel.");
  }
  if (k.avertissement) html += message("warning", k.avertissement);
  for (const a of k.alertes) html += message("warning", a);

  if (s.non_valides) {
    html += message("warning", `${s.non_valides} ligne(s) ne sont pas encore validées.`) +
      `<p><a class="btn" href="valider.html">Continuer la validation${icon("right")}</a></p>`;
  }
  if (s.nouveaux_a_creer) {
    html += message("warning", `${s.nouveaux_a_creer} nouvel(s) équipement(s) restent à créer dans la base.`) +
      `<p><a class="btn" href="nouveaux.html">Créer les nouveaux équipements${icon("right")}</a></p>`;
  }
  for (const a of r.quantity_alerts) html += message("warning", a);

  html += excelPreview(r);

  html += `<h2>Apprendre de cette liste</h2>
    <p class="muted">L'outil retiendra les noms validés et reconnaîtra mieux les prochaines listes.</p>
    <p class="caption" id="last-learn"></p>
    <p><button id="learn" type="button">${icon("learn")}Apprendre de cette liste</button></p>
    <div id="learn-result"></div>`;
  page.innerHTML = html;

  if (r.apprentissage) {
    $("#last-learn").textContent = `Dernier apprentissage le ${r.apprentissage.le.slice(0, 16).replace("T", " à ")}.`;
  }
  bindPreviewTabs();
  $("#download").addEventListener("click", download);
  $("#learn").addEventListener("click", learn);
  $("#vers-fdv").addEventListener("click", versFdv);
  const saved = sessionStorage.getItem("learn_" + sid);
  if (saved) renderLearning(JSON.parse(saved));
}

// ------------------------------------------------------------------ aperçu du fichier Excel
// Reproduit ce que fait services.export_results : mêmes colonnes, même ordre, mêmes largeurs,
// en-tête en gras, volets figés en C2, couleur de la cellule « Décision », ligne grise si non prise en compte.
const XL_WIDTHS = { "Nom équipement du client": 40, "Équipement (base)": 45, "Niveaux de maintenance": 18,
                    "ID": 16, "Décision": 24, "Sous-traité": 11, "Qté": 8, "Avertissements": 90 };
const XL_FILLS = { "Auto (accepté)": "auto", "Validé à la main": "valide", "Nouvel équipement créé": "valide",
                   "Nouvel équipement à créer": "new", "Non validé": "aval", "Non pris en compte": "np" };
const XL_MAX_ROWS = 1000;

function colLetter(i) {  // 0 -> A, 25 -> Z, 26 -> AA
  let s = "";
  for (i += 1; i > 0; i = Math.floor((i - 1) / 26)) s = String.fromCharCode(65 + (i - 1) % 26) + s;
  return s;
}
function xlValue(v) {
  if (v === null || v === undefined) return "";
  return typeof v === "number" ? String(v).replace(".", ",") : String(v);
}
function xlSheet(columns, rows, { decisionCol = -1, frozen = 0, totalRow = null, inputCol = -1 } = {}) {
  const widths = columns.map(c => Math.round((XL_WIDTHS[c] || 16) * 7 + 5));
  const left = [];  // position des colonnes figées
  widths.reduce((acc, w, i) => { left[i] = acc; return acc + w; }, 44);
  // Attributs d'une cellule : classes + position si la colonne est figée (volets en C2)
  const attrs = (i, classes = []) => {
    const fr = i < frozen;
    const cls = [...classes, fr ? "frozen" : "", fr && i === frozen - 1 ? "frozen-last" : ""].filter(Boolean).join(" ");
    return `class="${cls}"${fr ? ` style="left:${left[i]}px"` : ""}`;
  };
  const colgroup = `<colgroup><col style="width:44px">${widths.map(w => `<col style="width:${w}px">`).join("")}</colgroup>`;
  const letters = `<tr class="xl-letters"><th class="xl-corner"></th>${columns.map((c, i) =>
    `<th ${attrs(i)}>${colLetter(i)}</th>`).join("")}</tr>`;
  const header = `<tr class="xl-head"><th class="xl-rownum">1</th>${columns.map((c, i) =>
    `<td ${attrs(i)} title="${esc(c)}"><span>${esc(c)}</span><span class="xl-filter" aria-hidden="true"></span></td>`).join("")}</tr>`;
  const body = rows.slice(0, XL_MAX_ROWS).map((r, ri) => {
    const fill = decisionCol >= 0 ? XL_FILLS[r[decisionCol]] : null;
    const greyRow = fill === "np";
    return `<tr class="${greyRow ? "xl-np" : ""}"><th class="xl-rownum">${ri + 2}</th>` + r.map((v, i) => {
      const classes = [typeof v === "number" ? "xl-num" : "", i === decisionCol && fill && !greyRow ? "xl-fill-" + fill : "",
                       i === inputCol ? "xl-input" : ""];
      return `<td ${attrs(i, classes)}>${esc(xlValue(v))}</td>`;
    }).join("") + `</tr>`;
  }).join("");
  // Ligne « Total » (SUM dans le fichier), juste sous les données
  const totalHtml = totalRow && rows.length <= XL_MAX_ROWS
    ? `<tr class="xl-total"><th class="xl-rownum">${rows.length + 2}</th>` + totalRow.map((v, i) =>
        `<td ${attrs(i, [typeof v === "number" ? "xl-num" : ""])}>${esc(xlValue(v))}</td>`).join("") + `</tr>`
    : "";
  const more = rows.length > XL_MAX_ROWS
    ? `<p class="caption">Aperçu limité aux ${XL_MAX_ROWS} premières lignes ; le fichier en contient ${rows.length}.</p>` : "";
  const total = widths.reduce((a, w) => a + w, 44);
  return `<div class="xl-grid"><table class="xl" style="width:${total}px">${colgroup}<thead>${letters}${header}</thead><tbody>${body}${totalHtml}</tbody></table></div>${more}`;
}

function excelPreview(r) {
  const cols = r.table.columns, rows = r.table.rows;
  const alerts = [...(r.k.alertes || []), ...(r.quantity_alerts || [])];
  const sumCols = [r.col_total, ...r.k_columns];
  const totalRow = cols.map((c, i) => i === 0 ? "Total" : sumCols.includes(c) ? Math.round(r.totals[c] * 100) / 100 : null);
  const sheets = [["Résultats", rows.length ? xlSheet(cols, rows, { decisionCol: cols.indexOf("Décision"), frozen: 2, totalRow })
                                              : xlSheet(cols, [], {})]];
  sheets.push(["Paramètres", xlSheet(["Coefficient", "Pourcentage (%)", "Appliqué à", "Remarque"],
    (r.k_champs || []).map(p => [p.libelle, p.pourcentage, p.base,
                                 p.pourcentage ? null : "non renseigné : compté 0"]),
    { inputCol: 1 })]);
  if (alerts.length) sheets.push(["Avertissements", xlSheet(["Avertissements"], alerts.map(a => [a]))]);
  return `<section class="xl-preview" aria-labelledby="xl-title">
    <div class="xl-bar">
      <h2 id="xl-title">Aperçu du fichier Excel</h2>
      <span class="muted small">${icon("file")} ${esc(sid)}_resultats.xlsx · ${rows.length} ligne${rows.length > 1 ? "s" : ""}</span>
    </div>
    <div class="xl-frame">
      ${sheets.map(([name, html], i) => `<div class="xl-panel" id="xl-sheet-${i}" role="tabpanel" aria-label="Feuille ${esc(name)}" ${i ? "hidden" : ""}>${html}</div>`).join("")}
      <div class="xl-tabs" role="tablist" aria-label="Feuilles du fichier">
        ${sheets.map(([name], i) => `<button type="button" role="tab" class="xl-tab" data-sheet="${i}"
          aria-selected="${i === 0}" aria-controls="xl-sheet-${i}" tabindex="${i === 0 ? 0 : -1}">${esc(name)}</button>`).join("")}
      </div>
    </div>
    <p class="caption">Couleurs de la colonne « Décision » comme dans le fichier : vert = ligne sûre acceptée, bleu = validée
      ou créée, rouge = à créer, orange = non validée ; ligne entière en gris = non prise en compte.</p>
  </section>`;
}

function bindPreviewTabs() {
  const tabs = [...document.querySelectorAll(".xl-tab")];
  const select = t => {
    tabs.forEach(b => {
      const on = b === t;
      b.setAttribute("aria-selected", String(on));
      b.tabIndex = on ? 0 : -1;
      $("#xl-sheet-" + b.dataset.sheet).hidden = !on;
    });
    t.focus();
  };
  tabs.forEach((t, i) => {
    t.addEventListener("click", () => select(t));
    t.addEventListener("keydown", e => {
      if (e.key === "ArrowRight" || e.key === "ArrowLeft") {
        e.preventDefault();
        select(tabs[(i + (e.key === "ArrowRight" ? 1 : tabs.length - 1)) % tabs.length]);
      }
    });
  });
}

// Téléchargement via fetch, pour afficher un message clair si l'export échoue
async function download(ev) {
  ev.preventDefault();
  const out = $("#download-errors");
  out.innerHTML = "";
  const done = busy("Préparation du fichier Excel…");
  try {
    const res = await fetch(ev.currentTarget.href);
    if (!res.ok) {
      let msgs = [`Erreur ${res.status}`];
      try { msgs = (await res.json()).messages || msgs; } catch (e) { /* pas de JSON */ }
      throw new ApiError(msgs, res.status);
    }
    const blob = await res.blob();
    const name = (/filename\*?=(?:UTF-8'')?"?([^";]+)"?/i.exec(res.headers.get("Content-Disposition") || "") || [])[1];
    const a = document.createElement("a");
    a.href = URL.createObjectURL(blob);
    a.download = name ? decodeURIComponent(name) : `${sid}_resultats.xlsx`;
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 10000);
  } catch (e) { showError(out, e); }
  finally { done(); }
}

// Reprend les lignes du matching dans la feuille equipements du chiffrage, puis ouvre la première page FDV
async function versFdv() {
  const done = busy("Préparation du chiffrage…");
  try {
    const r = await api("/fdv/depuis-session", { method: "POST", body: { session_id: sid } });
    localStorage.setItem("chiffrage_id", r.id);
    location.href = "info-cdc.html";
  } catch (e) { showError($("#fdv-errors"), e); }
  finally { done(); }
}

async function learn() {
  const out = $("#learn-result");
  out.innerHTML = "";
  const done = busy("Apprentissage en cours (une copie de sauvegarde de la base est faite avant)…");
  try {
    const r = await api(`/sessions/${encodeURIComponent(sid)}/learn`, { method: "POST" });
    sessionStorage.setItem("learn_" + sid, JSON.stringify(r));
    renderLearning(r);
    $("#last-learn").textContent = "";
  } catch (e) { sessionStorage.removeItem("learn_" + sid); showError(out, e); }
  finally { done(); }
}

function renderLearning(r) {
  const before = r.seuils_avant, after = r.seuils_apres;
  const seuil = after ? after.SEUIL_AUTO : before.SEUIL_AUTO;
  const delta = after ? after.SEUIL_AUTO - before.SEUIL_AUTO : null;
  let html = message("success", `${r.lignes_apprises} nouvelle(s) ligne(s) retenue(s) dans l'historique.`) +
    `<div class="counters">` + counter(r.nouveaux_alias.length, "Nouveaux noms reconnus") +
    counter(r.nouvelles_abreviations.length, "Nouvelles abréviations") +
    counter(seuil + (delta ? ` (${delta > 0 ? "+" : ""}${delta})` : ""), "Confiance mini « ligne sûre »") + `</div>`;
  if (r.nouveaux_alias.length) {
    html += `<details><summary>Voir les noms appris</summary>` +
      dataTable(["Nom client", "Équipement", "Libellé"], r.nouveaux_alias) + `</details>`;
  }
  const items = [
    ...r.nouvelles_abreviations.map(([abrev, dev, n]) => `« <b>${esc(abrev)}</b> » signifie maintenant « ${esc(dev)} » (vu ${esc(n)} fois)`),
    ...(r.nouvelles_exclusions || []).map(name => `« <b>${esc(name)}</b> » sera proposé comme « Non pris en compte » la prochaine fois`),
  ];
  if (items.length) html += `<ul class="learn-list">` + items.map(i => `<li>${i}</li>`).join("") + "</ul>";
  html += `<p class="caption">` + (after
    ? `Seuils recalculés sur ${r.lignes_seuils} lignes validées : ligne sûre à partir de ${after.SEUIL_AUTO}, à vérifier à partir de ${after.SEUIL_A_VALIDER}.`
    : "Seuils inchangés : il faut au moins 30 lignes validées pour les recalculer.") + `</p>`;
  for (const m of r.conflits) html += message("warning", "Nom non retenu : " + m);
  for (const m of r.avertissements) html += message("warning", m);
  $("#learn-result").innerHTML = html;
}

// Recharge les résultats (après un changement de coefficient) : seule la partie #page est redessinée,
// le bloc des coefficients reste en place pour ne pas perdre la saisie en cours.
async function loadResults() {
  try { render(await api(`/sessions/${encodeURIComponent(sid)}/results`)); }
  catch (e) { showError(page, e); }
}

(async () => {
  await setupPage("resultats", "Résultats");
  const d = await requireSession(page);
  if (!d) return;
  sid = d.session.id;
  mountKBlock($("#k-block"), sid, d.k_champs, loadResults);
  await loadResults();
})();
