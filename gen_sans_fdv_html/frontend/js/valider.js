// Page 2 : Valider les correspondances
let data = null;        // réponse de GET /api/sessions/{id}
let sid = null;
let panel = null;       // "autre" | "soustrait" | null
let saving = false;
let actions = {};       // raccourcis clavier -> fonctions de la carte affichée

const page = $("#page");

function getPos() { const p = localStorage.getItem("pos_" + sid); return p === null ? null : parseInt(p, 10); }
function setPos(p) { localStorage.setItem("pos_" + sid, String(p)); }

async function reload() {
  data = await api("/sessions/" + encodeURIComponent(sid));
  render();
}

function eqLabel(id) {
  const i = data.equipements[id];
  return i ? `${i.libelle} — ${id} (${i.lot})` : id;
}

let lastLine = null;    // pour le léger fondu quand la carte change de ligne

function render() {
  const s = data.session, c = data.counts;
  actions = {};
  $("#client-sub").textContent = s.client;
  const done = c.valides + c.nouveaux_a_creer;
  let html = `<section class="counters" aria-label="Compteurs">` +
    counter(c.auto, "Lignes sûres", "c-auto") + counter(c.a_valider, "À vérifier", "c-aval") +
    counter(c.nouveau, "Inconnues de la base", "c-new") + counter(c.valides, "Validées") +
    counter(c.sous_traites, "Sous-traitées") + counter(c.non_pris, "Non prises en compte") + `</section>` +
    progress(done, c.total);

  // ---------------------------------------------------------------- lignes sûres
  const autoLines = s.lignes.filter(l => l.decision === "Auto");
  if (c.auto_en_attente) {
    html += `<div class="strip"><p><span class="status ok">${icon("ok")}${c.auto_en_attente} lignes sûres</span>
      attendent votre accord.</p>
      <button id="accept-auto" class="primary" type="button">Accepter les ${c.auto_en_attente} lignes sûres</button></div>`;
  } else if (autoLines.length) {
    html += message("success", `Les ${autoLines.length} lignes sûres sont acceptées.`);
  }
  if (autoLines.length) {
    const rows = autoLines.map(l => [l.ligne, l.nom, l.candidats.length ? l.candidats[0].libelle : "",
      l.candidats.length ? l.candidats[0].confiance : null, l.choix ? "Acceptée" : "En attente"]);
    html += `<details><summary>Voir les ${autoLines.length} lignes sûres</summary>` +
      dataTable(["Ligne", "Nom équipement du client", "Équipement proposé", "Confiance", "État"], rows) + `</details>`;
  }

  // ---------------------------------------------------------------- lignes à vérifier une par une
  const queue = data.queue;
  if (!queue.length) {
    page.innerHTML = html + message("success", "Aucune ligne à vérifier une par une.") +
      `<p class="after-card"><a class="btn primary" href="resultats.html">Voir les résultats${icon("right")}</a></p>`;
    bindAccept();
    return;
  }
  const lines = Object.fromEntries(s.lignes.map(l => [l.ligne, l]));
  const pending = queue.filter(n => lines[n].choix === null);
  let pos = getPos();
  if (pos === null || !(pos >= 0 && pos < queue.length)) {
    pos = pending.length ? queue.indexOf(pending[0]) : 0;
    setPos(pos);
  }
  const line = lines[queue[pos]];
  const choix = line.choix, kind = choix ? choix.type : null;
  const exclusion = !!line.exclusion_proposee;

  if (!pending.length) {
    html += message("success", "Toutes les lignes ont été vérifiées. Vous pouvez encore modifier un choix avec " +
      "« Précédent » et « Suivant ».");
  }
  const changed = lastLine !== null && lastLine !== line.ligne;
  lastLine = line.ligne;

  html += `<article class="focus${changed ? " fade" : ""}" aria-labelledby="line-title">
    <div class="focus-top">
      <span class="muted">Ligne <strong>${line.ligne}</strong> du fichier</span>
      ${badge(line.decision)}
      <span class="muted num">${pos + 1} sur ${queue.length} · ${pending.length} restante${pending.length > 1 ? "s" : ""}</span>
    </div>
    <p class="client-name" id="line-title">${esc(line.nom)}</p>`;

  const note = data.explications[line.ligne] || "";
  const meta = [];
  if (s.colonne_quantite) {
    meta.push(`Quantité : <b>${esc(data.quantites[line.ligne])}</b>` +
      (line.quantite === null || line.quantite === undefined ? " (vide ou illisible : comptée 1)" : ""));
  }
  if (note && !exclusion) meta.push(esc(note));
  if (meta.length) html += `<p class="focus-meta">${meta.join(" · ")}</p>`;
  if (exclusion) html += message("warning", note + " : choisissez « Non pris en compte » si c'est toujours le cas.");

  // Choix déjà fait, s'il n'est pas visible dans les propositions ci-dessous
  const inCandidates = choix && line.candidats.some(cd => cd.id === choix.id);
  if (choix && kind !== CHOIX.NOUVEAU && kind !== CHOIX.EXCLU && !(inCandidates && kind !== CHOIX.SOUS_TRAITE)) {
    const info = data.equipements[choix.id] || { libelle: "?" };
    const st = kind === CHOIX.SOUS_TRAITE;
    html += `<div class="chosen">${icon("check")}${st ? "Sous-traitée" : "Choisi"} : ${esc(info.libelle)} (${esc(choix.id)})</div>`;
  }

  // Les 3 propositions
  html += `<h2 class="section-label">Propositions</h2>`;
  if (!line.candidats.length) html += message("info", "Aucune proposition : cherchez dans toute la base ou créez un nouvel équipement.");
  html += `<div class="suggestions">`;
  line.candidats.forEach((cand, i) => {
    const k = i + 1;
    const info = data.equipements[cand.id] || { libelle: cand.libelle, lot: "", heures: { total: 0 }, niveaux: "" };
    const isChosen = [CHOIX.SUGGESTION, CHOIX.AUTRE, CHOIX.AUTO].includes(kind) && choix.id === cand.id;
    const pre = (k === 1 && !choix && !exclusion) || isChosen;
    const conf = Math.max(0, Math.min(100, Number(cand.confiance) || 0));
    html += `<button type="button" class="sugg-row" data-sugg="${k}" aria-pressed="${pre}">
      <kbd>${k}</kbd>
      <span>
        <span class="name">${esc(info.libelle)}<span class="check">${icon("check")}<span class="sr-only">choisi</span></span></span>
        <span class="meta"><span>${esc(cand.id)}</span>${info.lot ? `<span>${esc(info.lot)}</span>` : ""}<span>${hours(info.heures.total)}</span>${info.niveaux ? `<span>${esc(info.niveaux)}</span>` : ""}</span>
      </span>
      <span class="conf" aria-label="Confiance ${esc(cand.confiance)} sur 100">
        <span class="conf-top"><span>Confiance</span><b>${esc(cand.confiance)}</b></span>
        <span class="bar"><span style="width:${conf}%"></span></span>
      </span>
    </button>`;
    actions[String(k)] = () => choose(cand.id, CHOIX.SUGGESTION);
  });
  html += `</div>`;

  const npOn = kind === CHOIX.EXCLU || (exclusion && !choix);
  html += `<div class="actions">
      <button id="btn-autre" type="button" aria-pressed="${panel === "autre"}">${icon("search")}Autre</button>
      <button id="btn-st" type="button" aria-pressed="${kind === CHOIX.SOUS_TRAITE || panel === "soustrait"}"><kbd>4</kbd>Sous-traitance</button>
      <button id="btn-np" type="button" aria-pressed="${npOn}"><kbd>5</kbd>Non pris en compte</button>
      <button id="btn-new" type="button" aria-pressed="${kind === CHOIX.NOUVEAU}"><kbd>N</kbd>Nouveau</button>
    </div>
    <div id="panel"></div>
    <div id="errors"></div>
    <div class="nav">
      <button id="prev" type="button" class="ghost" ${pos === 0 ? "disabled" : ""}>${icon("left")}Précédent</button>
      <span class="saved">${icon("check", "ok")}Enregistré automatiquement</span>
      <button id="next" type="button" class="ghost" ${pos >= queue.length - 1 ? "disabled" : ""}>Suivant${icon("right")}</button>
    </div>
  </article>
  <p class="keys">Raccourcis : <kbd>1</kbd> <kbd>2</kbd> <kbd>3</kbd> choisir · <kbd>4</kbd> sous-traitance ·
    <kbd>5</kbd> non pris en compte · <kbd>N</kbd> nouveau</p>`;
  if (c.nouveaux_a_creer) {
    html += `<p class="after-card"><a class="btn" href="nouveaux.html">${icon("plus")}Créer les ${c.nouveaux_a_creer} nouveaux équipements</a></p>`;
  }
  const focusedId = document.activeElement && document.activeElement.id;
  page.innerHTML = html;
  bindAccept();
  if (focusedId && $("#" + focusedId) && !$("#" + focusedId).disabled) $("#" + focusedId).focus();

  // ---------------------------------------------------------------- actions
  function goNext() {
    const later = [], earlier = [];
    for (let i = pos + 1; i < queue.length; i++) if (lines[queue[i]].choix === null) later.push(i);
    for (let i = 0; i < pos; i++) if (lines[queue[i]].choix === null) earlier.push(i);
    setPos((later[0] ?? earlier[0]) ?? Math.min(pos + 1, queue.length - 1));
    panel = null;
  }

  async function choose(eqId, kindChosen) {
    if (saving) return;
    saving = true;
    try {
      await api(`/sessions/${encodeURIComponent(sid)}/decision`, { method: "POST",
        body: { ligne: line.ligne, kind: kindChosen, equipment_id: eqId, user: getUser() } });
      goNext();
      await reload();
    } catch (e) { showError($("#errors"), e); }
    finally { saving = false; }
  }

  function toggle(name) { panel = panel === name ? null : name; render(); }

  page.querySelectorAll("[data-sugg]").forEach(b => b.addEventListener("click", () => actions[b.dataset.sugg]()));
  $("#btn-autre").addEventListener("click", () => toggle("autre"));
  $("#btn-st").addEventListener("click", () => toggle("soustrait"));
  $("#btn-np").addEventListener("click", () => choose(null, CHOIX.EXCLU));
  $("#btn-new").addEventListener("click", () => choose(null, CHOIX.NOUVEAU));
  $("#prev").addEventListener("click", () => { setPos(pos - 1); panel = null; render(); });
  $("#next").addEventListener("click", () => { setPos(pos + 1); panel = null; render(); });
  actions["4"] = () => toggle("soustrait");
  actions["5"] = () => choose(null, CHOIX.EXCLU);
  actions["n"] = () => choose(null, CHOIX.NOUVEAU);

  // ---------------------------------------------------------------- panneaux
  const box = $("#panel");
  if (panel === "autre") {
    box.innerHTML = `<div class="panel"><label class="field">Chercher dans toute la base</label><div id="pick"></div>
      <p class="caption" id="pick-info"></p>
      <button id="pick-ok" type="button" class="primary" disabled>Choisir cet équipement</button></div>`;
    const picker = createPicker($("#pick"), { source: searchEquipment, onChange: async id => {
      $("#pick-ok").disabled = false;
      try { const i = await api("/equipment/" + encodeURIComponent(id)); $("#pick-info").textContent = `${i.lot} · ${hours(i.heures.total)}`; }
      catch (e) { $("#pick-info").textContent = ""; }
    } });
    picker.focus();
    $("#pick-ok").addEventListener("click", () => picker.value && choose(picker.value, CHOIX.AUTRE));
  } else if (panel === "soustrait") {
    const current = kind === CHOIX.SOUS_TRAITE ? choix.id : (line.candidats.length ? line.candidats[0].id : null);
    box.innerHTML = `<div class="panel"><p><b>Ligne sous-traitée</b> : ses heures internes seront à 0 dans les résultats.
      Indiquez quand même de quel équipement il s'agit.</p>
      <label class="field">Quel équipement est sous-traité ?</label><div id="pick"></div>
      <p><button id="pick-ok" type="button" class="primary" ${current ? "" : "disabled"}>Confirmer la sous-traitance</button></p></div>`;
    const choicesUrl = `/sessions/${encodeURIComponent(sid)}/lines/${line.ligne}/subcontract-choices`;
    const picker = createPicker($("#pick"), {
      source: q => q.trim() ? searchEquipment(q) : api(choicesUrl + qs({ limit: 30 })),
      selected: current ? { id: current, label: eqLabel(current) } : null,
      onChange: () => { $("#pick-ok").disabled = false; },
    });
    $("#pick-ok").addEventListener("click", () => picker.value && choose(picker.value, CHOIX.SOUS_TRAITE));
  }
}

function bindAccept() {
  const btn = $("#accept-auto");
  if (!btn) return;
  btn.addEventListener("click", async () => {
    btn.disabled = true;
    try {
      const r = await api(`/sessions/${encodeURIComponent(sid)}/accept-auto`, { method: "POST", body: { user: getUser() } });
      $("#flash").innerHTML = message("success", `${r.acceptees} lignes sûres acceptées.`);
      await reload();
    } catch (e) { btn.disabled = false; showError($("#flash"), e); }
  });
}

// Raccourcis clavier 1 2 3 4 5 N (sauf pendant une saisie)
document.addEventListener("keydown", e => {
  if (e.ctrlKey || e.altKey || e.metaKey || saving) return;
  const t = e.target;
  if (t && (t.tagName === "INPUT" || t.tagName === "SELECT" || t.tagName === "TEXTAREA" || t.isContentEditable)) return;
  // Rangée du haut d'un clavier AZERTY (& é " ' ( sans Maj) et pavé numérique : touche physique 1 à 5
  const digit = /^(Digit|Numpad)([1-5])$/.exec(e.code || "");
  const key = digit ? digit[2] : e.key.toLowerCase();
  if (actions[key]) { e.preventDefault(); actions[key](); }
});

(async () => {
  await setupPage("valider", "Valider");
  showFlash($("#flash"));
  const d = await requireSession(page);
  if (!d) return;
  data = d;
  sid = d.session.id;
  // Les coefficients K sont hors de #page : une décision ne les réinitialise pas. Rien ne se recalcule ici
  // (la page ne montre pas encore de chiffres qui dépendent de K) : on enregistre seulement.
  mountKBlock($("#k-block"), sid, d.session.k, null);
  render();
})();
