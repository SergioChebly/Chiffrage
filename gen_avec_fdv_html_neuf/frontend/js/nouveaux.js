// Page 3 : Créer les nouveaux équipements
const MODE_NOUVEAU = "Créer un nouvel équipement";
const MODE_EXISTANT = "Ajouter des opérations à un équipement existant";
const INTERVENANTS_DEFAUT = ["Équipe"];  // case cochée par défaut sur une nouvelle opération

let data = null, sid = null, lists = null;
let current = null;   // ligne sélectionnée
const page = $("#page");

function selectHtml(options, selected, placeholder) {
  return (placeholder ? `<option value="">${esc(placeholder)}</option>` : "") +
    options.map(([v, label]) => `<option value="${esc(v)}" ${String(v) === String(selected ?? "") ? "selected" : ""}>${esc(label)}</option>`).join("");
}

function debounce(fn, ms = 250) { let t; return (...a) => { clearTimeout(t); t = setTimeout(() => fn(...a), ms); }; }

function render() {
  const lignes = data.session.lignes;
  const pending = lignes.filter(l => l.choix && l.choix.type === CHOIX.NOUVEAU);
  const created = lignes.filter(l => l.choix && (l.choix.type === CHOIX.CREE || l.choix.operations_ajoutees));

  if (created.length) {
    const rows = created.map(l => [l.ligne, l.nom, l.choix.id, (data.equipements[l.choix.id] || {}).libelle || "?",
      l.choix.type === CHOIX.CREE ? "Nouvel équipement" : `${l.choix.operations_ajoutees} opération(s) ajoutée(s)`]);
    $("#created").innerHTML = `<h2>Déjà traités pour cette liste (${created.length})</h2>` +
      dataTable(["Ligne", "Nom client", "Équipement", "Libellé", "Action"], rows);
  } else $("#created").innerHTML = "";

  if (!pending.length) {
    page.innerHTML = message("success", "Aucun équipement à créer pour cette liste.") +
      `<p><a class="btn primary" href="resultats.html">Voir les résultats${icon("right")}</a></p>`;
    return;
  }
  if (!current || !pending.some(l => l.ligne === current)) current = pending[0].ligne;

  page.innerHTML = `<h2 style="margin-top:0">À créer (${pending.length})</h2><div class="pending-list">` +
    pending.map(l => `<label><input type="radio" name="ligne" value="${l.ligne}" ${l.ligne === current ? "checked" : ""}>
      <span><span class="muted">Ligne ${l.ligne}</span> · ${esc(l.nom)}</span></label>`).join("") + `</div><div id="form"></div>`;
  page.querySelectorAll("input[name=ligne]").forEach(r => r.addEventListener("change", () => {
    current = parseInt(r.value, 10);
    buildForm(pending);
  }));
  buildForm(pending);
}

async function buildForm(pending) {
  const line = pending.find(l => l.ligne === current);
  const box = $("#form");
  const mtimeKey = `mtime_${sid}_${line.ligne}`;
  // Date de la base au moment où le formulaire est ouvert (pour ne pas écraser une autre modification)
  if (sessionStorage.getItem(mtimeKey) === null) {
    try { sessionStorage.setItem(mtimeKey, String((await api("/base/mtime")).mtime)); } catch (e) { /* vérifié à l'enregistrement */ }
  }

  box.innerHTML = `<div class="box">
    <div class="client-name">${esc(line.nom)}</div>
    <label class="field" for="label">Libellé de l'équipement *</label>
    <input type="text" id="label" title="Le nom de référence, tel qu'il apparaîtra dans la base.">
    <div id="match"></div>
    <label class="field">Que voulez-vous faire ?</label>
    <div class="segmented" role="group" aria-label="Que voulez-vous faire ?"><button type="button" data-mode="${MODE_NOUVEAU}">${MODE_NOUVEAU}</button><button type="button" data-mode="${MODE_EXISTANT}">${MODE_EXISTANT}</button></div>
    <div id="mode-existant" class="hidden">
      <label class="field">Équipement de la base *</label><div id="eq-pick"></div>
      <div id="eq-info"></div>
    </div>
    <div id="mode-nouveau" class="hidden">
      <div class="row">
        <div><label class="field" for="lot">Lot *</label><select id="lot">${selectHtml(lists.lots.map(x => [x, x]), null, "Choisir le lot…")}</select></div>
        <div><label class="field" for="type">Type *</label><select id="type">${selectHtml(lists.types.map(x => [x, x]), null, "Choisir le type…")}</select></div>
      </div>
      <p id="next-id"></p>
    </div>
    <p style="margin-top:1.2rem"><b>Opérations de maintenance</b> — une ligne par opération (ajoutez des lignes avec
      « + Ajouter une opération »). Les colonnes marquées * sont obligatoires.</p>
    <div class="ops-wrap"><table class="ops"><thead><tr>
      <th style="min-width:16rem">Opération *</th><th>Niveau *</th><th>Temps (h)</th><th>Période standard</th>
      <th>Période particulière *</th>${lists.intervenants.map(i => `<th>${esc(i)}</th>`).join("")}<th></th>
    </tr></thead><tbody id="ops"></tbody></table></div>
    <p><button id="add-op" type="button" class="small-btn">${icon("plus")}Ajouter une opération</button></p>
    <p id="total"></p>
    <div id="also"></div>
    <p style="margin-top:1.4rem"><button id="save" type="button" class="primary">Enregistrer dans la base</button></p>
    <div id="errors"></div>
  </div>`;

  const st = { mode: MODE_NOUVEAU, match: undefined, picker: null };
  const labelInput = $("#label", box);
  labelInput.value = line.nom;

  // ------------------------------------------------ mode
  function setMode(mode) {
    st.mode = mode;
    box.querySelectorAll("[data-mode]").forEach(b => b.classList.toggle("on", b.dataset.mode === mode));
    $("#mode-existant", box).classList.toggle("hidden", mode !== MODE_EXISTANT);
    $("#mode-nouveau", box).classList.toggle("hidden", mode !== MODE_NOUVEAU);
  }
  box.querySelectorAll("[data-mode]").forEach(b => b.addEventListener("click", () => setMode(b.dataset.mode)));

  async function showEquipment(id) {
    const out = $("#eq-info", box);
    if (!id) { out.innerHTML = ""; return; }
    try {
      const [info, ops] = await Promise.all([api("/equipment/" + encodeURIComponent(id)),
                                             api(`/equipment/${encodeURIComponent(id)}/operations`)]);
      out.innerHTML = `<p>Lot : <b>${esc(info.lot)}</b> · Type : <b>${esc(info.type)}</b> · Actuellement
        <b>${hours(info.heures.total)}</b> par an</p>
        <details><summary>Opérations déjà dans la base (${ops.rows.length})</summary>
        ${ops.rows.length ? dataTable(ops.columns, ops.rows) : `<p class="caption">Aucune opération pour cet équipement.</p>`}</details>`;
    } catch (e) { showError(out, e); }
  }

  function buildPicker(match) {
    st.picker = createPicker($("#eq-pick", box), {
      source: searchEquipment, placeholder: "Chercher un libellé, une référence…",
      selected: match ? { id: match.id, label: `${match.info.libelle} — ${match.id} (${match.info.lot})` } : null,
      onChange: id => showEquipment(id),
    });
    showEquipment(match ? match.id : null);
  }

  // ------------------------------------------------ 1) le libellé existe-t-il déjà ?
  async function checkLabel() {
    const label = labelInput.value;
    let res = { id: null, info: null };
    try { res = await api("/equipment/by-label" + qs({ label })); } catch (e) { /* pas de vérification possible */ }
    $("#match", box).innerHTML = res.id ? message("info", `Ce libellé existe déjà dans la base : ${res.info.libelle} (${res.id}). ` +
      "Inutile de le recréer : ajoutez-lui seulement les opérations qui manquent.") : "";
    if (res.id !== st.match) {  // le choix par défaut suit le résultat de la vérification
      st.match = res.id;
      setMode(res.id ? MODE_EXISTANT : MODE_NOUVEAU);
      buildPicker(res.id ? res : null);
    }
    updateNextId();
  }

  async function updateNextId() {
    const lot = $("#lot", box).value, label = labelInput.value;
    const out = $("#next-id", box);
    if (!lot || !label.trim()) { out.innerHTML = ""; return; }
    try {
      const r = await api("/equipment/next-id" + qs({ lot, label }));
      out.innerHTML = r.id ? `Référence créée automatiquement : <b>${esc(r.id)}</b>` : "";
    } catch (e) { out.innerHTML = ""; }
  }
  labelInput.addEventListener("input", debounce(checkLabel));
  $("#lot", box).addEventListener("change", updateNextId);

  // ------------------------------------------------ opérations
  const tbody = $("#ops", box);
  const niveaux = lists.niveaux.map(([n, lib]) => [n, `${n} – ${lib}`]);
  const freqs = lists.frequences.map(f => [f, f]);
  function addRow() {
    const tr = document.createElement("tr");
    tr.innerHTML = `<td><input type="text" data-f="operation" placeholder="Ex. : Nettoyage des filtres"></td>
      <td><select data-f="niveau">${selectHtml(niveaux, null, "")}</select></td>
      <td><input type="number" data-f="temps_h" min="0" step="0.05" style="width:6.5rem" title="Durée d'une intervention, en heures"></td>
      <td><select data-f="periode_standard">${selectHtml(freqs, null, "")}</select></td>
      <td><select data-f="periode_particuliere" title="Fréquence réellement réalisée (sert au calcul des heures)">${selectHtml(freqs, null, "")}</select></td>
      ${lists.intervenants.map(i => `<td class="chk"><input type="checkbox" data-i="${esc(i)}" ${INTERVENANTS_DEFAUT.includes(i) ? "checked" : ""}></td>`).join("")}
      <td><button type="button" class="small-btn ghost" title="Supprimer cette opération" aria-label="Supprimer cette opération">${icon("x")}</button></td>`;
    $("button", tr).addEventListener("click", () => { tr.remove(); refreshTotal(); });
    tbody.appendChild(tr);
  }
  function operations() {
    const ops = [];
    for (const tr of tbody.rows) {
      const v = f => tr.querySelector(`[data-f="${f}"]`).value;
      const values = [v("operation").trim(), v("niveau"), v("temps_h"), v("periode_standard"), v("periode_particuliere")];
      if (values.every(x => x === "")) continue;  // ligne laissée vide
      ops.push({
        operation: v("operation"),
        niveau: v("niveau") === "" ? null : parseInt(v("niveau"), 10),
        temps_h: v("temps_h") === "" ? null : parseFloat(v("temps_h")),
        periode_standard: v("periode_standard") || null,
        periode_particuliere: v("periode_particuliere") || null,
        intervenants: [...tr.querySelectorAll("[data-i]")].filter(c => c.checked).map(c => c.dataset.i),
      });
    }
    return ops;
  }
  const refreshTotal = debounce(async () => {
    try {
      const h = await api("/operations/hours", { method: "POST", body: { operations: operations() } });
      $("#total", box).innerHTML = `Total : <b>${hours(h.total)}</b> ` +
        lists.intervenants.filter(k => h[k]).map(k => `${esc(k)} ${hours(h[k])}`).join(" · ");
    } catch (e) { $("#total", box).textContent = ""; }
  }, 300);
  tbody.addEventListener("input", refreshTotal);
  tbody.addEventListener("change", refreshTotal);
  $("#add-op", box).addEventListener("click", () => addRow());
  addRow();
  refreshTotal();

  // ------------------------------------------------ autres lignes à rattacher
  const others = pending.filter(l => l.ligne !== line.ligne);
  if (others.length) {
    let same = [];
    try {
      const n = (await api("/normalize", { method: "POST", body: { texts: [line.nom, ...others.map(l => l.nom)] } })).normalises;
      same = others.filter((l, i) => n[i + 1] === n[0]).map(l => l.ligne);
    } catch (e) { /* aucune pré-sélection */ }
    $("#also", box).innerHTML = `<label class="field">Rattacher aussi ces lignes au même équipement</label>` +
      others.map(l => `<label class="check-line"><input type="checkbox" data-also="${l.ligne}" ${same.includes(l.ligne) ? "checked" : ""}>
        <span><span class="muted">Ligne ${l.ligne}</span> · ${esc(l.nom)}</span></label>`).join("");
  }

  // ------------------------------------------------ enregistrement
  $("#save", box).addEventListener("click", async () => {
    const errors = $("#errors", box);
    errors.innerHTML = "";
    const also = [...box.querySelectorAll("[data-also]")].filter(c => c.checked).map(c => parseInt(c.dataset.also, 10));
    const m = sessionStorage.getItem(mtimeKey);
    const common = { user: getUser(), session_id: sid, lines: [line.ligne, ...also], operations: operations(),
                     expected_mtime: m === null ? null : parseFloat(m) };
    const btn = $("#save", box);
    btn.disabled = true;
    try {
      let res;
      if (st.mode === MODE_EXISTANT) res = await api("/operations/add", { method: "POST", body: { ...common, eq_id: st.picker && st.picker.value } });
      else res = await api("/equipment", { method: "POST", body: { ...common, label: labelInput.value,
        lot: $("#lot", box).value || null, type: $("#type", box).value || null } });
      const action = st.mode === MODE_EXISTANT ? "complété" : "créé";
      flash(`Équipement ${res.id} ${action} : ${res.operations} opération(s) ajoutée(s) (${hours(res.heures.total)}). ` +
            `Copie de sauvegarde de la base : ${res.sauvegarde}`);
      sessionStorage.removeItem(mtimeKey);
      location.reload();
    } catch (e) {
      btn.disabled = false;
      if (e.status === 422) showError(errors, e, "Impossible d'enregistrer :");
      else {
        showError(errors, e);
        if (e.status === 409) {  // comme sur Streamlit : la date de la base est relue, il suffit de réenregistrer
          sessionStorage.removeItem(mtimeKey);
          try { sessionStorage.setItem(mtimeKey, String((await api("/base/mtime")).mtime)); } catch (e2) { /* tant pis */ }
        }
      }
    }
  });

  checkLabel();
}

(async () => {
  await setupPage("nouveaux", "Nouveaux équipements");
  showFlash($("#flash"));
  const d = await requireSession(page);
  if (!d) return;
  data = d; sid = d.session.id;
  try { lists = await api("/base/lists"); } catch (e) { showError(page, e); return; }
  render();
})();
