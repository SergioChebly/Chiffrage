// Éléments communs à toutes les pages (aucune logique métier : tout passe par l'API).

const PAGES = [  // les 4 étapes du haut
  ["importer", "importer.html", "Importer"],
  ["valider", "valider.html", "Valider"],
  ["nouveaux", "nouveaux.html", "Nouveaux"],
  ["resultats", "resultats.html", "Résultats"],
];

// Menu de gauche, commun à toutes les pages : le matching, puis les étapes de la Base FDV
const NAV = [
  ["Matching", PAGES.map(([, href, label], i) => [href, `${i + 1}. ${label}`])],
  ["Base FDV", [["projet", "1. Projet"], ["perimetre", "2. Périmètre technique"], ["parametres", "3. Paramètres"],
    ["equipements", "4. Équipements"], ["fdv", "5. Taux et marges"], ["reglages", "6. Réglages"],
    ["recapitulatif", "7. Récapitulatif"], ["exporter", "8. Aperçu et export"], ["aide", "Mode d'emploi"]]
    .map(([cle, label]) => ["fdv.html#" + cle, label])],
];

// Icônes (traits fins, couleur du texte)
const ICON_PATHS = {
  check: '<path d="M20 6 9 17l-5-5"/>',
  ok: '<circle cx="12" cy="12" r="9"/><path d="m8.5 12 2.5 2.5 4.5-5"/>',
  warn: '<path d="M10.3 3.9 2.4 17.5A2 2 0 0 0 4.1 20.5h15.8a2 2 0 0 0 1.7-3L13.7 3.9a2 2 0 0 0-3.4 0z"/><path d="M12 9v4M12 17h.01"/>',
  unknown: '<circle cx="12" cy="12" r="9"/><path d="M9.5 9.3a2.6 2.6 0 0 1 5 .9c0 1.7-2.5 2.3-2.5 3.8M12 17h.01"/>',
  error: '<circle cx="12" cy="12" r="9"/><path d="M12 7.5v5M12 16.5h.01"/>',
  info: '<circle cx="12" cy="12" r="9"/><path d="M12 11v5M12 7.5h.01"/>',
  left: '<path d="m15 18-6-6 6-6"/>',
  right: '<path d="m9 18 6-6-6-6"/>',
  search: '<circle cx="11" cy="11" r="7"/><path d="m20 20-3.5-3.5"/>',
  upload: '<path d="M12 15V4M7.5 8.5 12 4l4.5 4.5"/><path d="M4 15v3a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2v-3"/>',
  download: '<path d="M12 4v11M7.5 10.5 12 15l4.5-4.5"/><path d="M4 15v3a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2v-3"/>',
  file: '<path d="M14 3H7a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h10a2 2 0 0 0 2-2V8z"/><path d="M14 3v5h5"/>',
  plus: '<path d="M12 5v14M5 12h14"/>',
  x: '<path d="M18 6 6 18M6 6l12 12"/>',
  learn: '<path d="M12 4 2 9l10 5 10-5z"/><path d="M6 11v5c0 1.5 2.7 3 6 3s6-1.5 6-3v-5"/>',
  lock: '<rect x="5" y="11" width="14" height="10" rx="2"/><path d="M8 11V7a4 4 0 0 1 8 0v4"/>',
  down: '<path d="m6 9 6 6 6-6"/>',
  undo: '<path d="M9 14 4 9l5-5"/><path d="M4 9h10a6 6 0 0 1 0 12h-3"/>',
  redo: '<path d="m15 14 5-5-5-5"/><path d="M20 9H10a6 6 0 0 0 0 12h3"/>',
  sun: '<circle cx="12" cy="12" r="4"/><path d="M12 2v2M12 20v2M4.9 4.9l1.4 1.4M17.7 17.7l1.4 1.4M2 12h2M20 12h2M4.9 19.1l1.4-1.4M17.7 6.3l1.4-1.4"/>',
  moon: '<path d="M21 12.8A9 9 0 1 1 11.2 3a7 7 0 0 0 9.8 9.8z"/>',
};
function icon(name, cls = "") {
  return `<svg class="icon ${cls}" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" ` +
    `stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">${ICON_PATHS[name] || ""}</svg>`;
}

const STYLE = {  // décision du moteur -> [classe de couleur, libellé, icône]
  "Auto": ["ok", "Ligne sûre", "ok"],
  "À valider": ["warn", "À vérifier", "warn"],
  "Nouveau": ["bad", "Inconnu de la base", "unknown"],
};
const COUNTER_STATUS = { "c-auto": ["ok", "ok"], "c-aval": ["warn", "warn"], "c-new": ["bad", "unknown"] };

// Types de choix (services.py)
const CHOIX = { AUTO: "auto", SUGGESTION: "suggestion", AUTRE: "autre", NOUVEAU: "nouveau", CREE: "cree",
                SOUS_TRAITE: "sous_traite", EXCLU: "exclu" };

// ------------------------------------------------------------------ appels à l'API
class ApiError extends Error {
  constructor(messages, status) { super(messages.join(" ")); this.messages = messages; this.status = status; }
}

async function api(path, { method = "GET", body, form } = {}) {
  const opts = { method, headers: {} };
  if (form) { opts.body = form; opts.method = method === "GET" ? "POST" : method; }
  else if (body !== undefined) {
    opts.body = JSON.stringify(body);
    opts.headers["Content-Type"] = "application/json";
    if (method === "GET") opts.method = "POST";
  }
  let res;
  try { res = await fetch("/api" + path, opts); }
  catch (e) { throw new ApiError(["Le serveur ne répond pas : vérifiez qu'il est bien lancé."], 0); }
  let data = null;
  try { data = await res.json(); } catch (e) { /* réponse vide */ }
  if (!res.ok) {
    let messages = data && data.messages;
    if (!messages && data && data.detail) {  // erreur de format de requête (FastAPI)
      messages = Array.isArray(data.detail) ? data.detail.map(d => d.msg || String(d)) : [String(data.detail)];
    }
    throw new ApiError(messages || [`Erreur ${res.status}`], res.status);
  }
  return data;
}

function qs(params) {
  return "?" + new URLSearchParams(Object.entries(params).filter(([, v]) => v !== null && v !== undefined)).toString();
}

// ------------------------------------------------------------------ utilisateur et liste en cours
function getUser() { return localStorage.getItem("user_name") || ""; }
function setUser(name) { localStorage.setItem("user_name", (name || "").trim()); }
function getSessionId() { return localStorage.getItem("session_id") || ""; }
function selectSession(id) {
  localStorage.setItem("session_id", id || "");
  localStorage.removeItem("pos_" + id);
}

// ------------------------------------------------------------------ petits outils d'affichage
function esc(s) {
  return String(s ?? "").replace(/[&<>"']/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
}
function hours(h) { return (Number(h) || 0).toFixed(1).replace(".", ",") + " h/an"; }
function $(sel, root = document) { return root.querySelector(sel); }
function el(html) { const t = document.createElement("template"); t.innerHTML = html.trim(); return t.content.firstElementChild; }

// Tuile de chiffre. Les classes c-auto / c-aval / c-new ajoutent l'icône de statut.
function counter(n, label, cls = "") {
  const st = COUNTER_STATUS[cls];
  return `<div class="counter"><div class="n">${esc(n)}</div>` +
    `<div class="l">${st ? icon(st[1], st[0]) : ""}<span>${esc(label)}</span></div></div>`;
}
function badge(decision) {
  const [cls, label, ic] = STYLE[decision] || ["", decision, null];
  return `<span class="badge ${cls}">${ic ? icon(ic) : ""}${esc(label)}</span>`;
}
function progress(done, total) {
  const pct = total ? Math.round(100 * done / total) : 0;
  return `<div class="progress-row"><span><strong>${done}</strong> lignes traitées sur ${total}</span><span>${pct} %</span></div>
    <div class="progress" role="progressbar" aria-label="Avancement" aria-valuemin="0" aria-valuemax="${total}" aria-valuenow="${done}">
    <div style="width:${pct}%"></div></div>`;
}

const MSG_ICON = { info: "info", success: "ok", warning: "warn", error: "error" };
function msgBox(kind, bodyHtml) {
  return `<div class="msg ${kind}" role="${kind === "error" ? "alert" : "status"}">${icon(MSG_ICON[kind] || "info")}` +
    `<div class="msg-body">${bodyHtml}</div></div>`;
}
function message(kind, content) {
  const body = Array.isArray(content)
    ? (content.length === 1 ? esc(content[0]) : "<ul>" + content.map(m => `<li>${esc(m)}</li>`).join("") + "</ul>")
    : esc(content);
  return msgBox(kind, body);
}
function showError(target, err, prefix) {
  const msgs = err && err.messages ? err.messages : [String(err && err.message || err)];
  target.innerHTML = prefix ? msgBox("error", `<span class="msg-label">${esc(prefix)}</span><ul>${msgs.map(m => `<li>${esc(m)}</li>`).join("")}</ul>`)
                            : message(err && err.status === 409 ? "warning" : "error", msgs);
}

function dataTable(columns, rows, { marks = {}, numeric = true } = {}) {
  const head = columns.map(c => `<th class="${marks[c] ? "mark" : ""}">${esc(marks[c] || c)}</th>`).join("");
  const body = rows.map(r => "<tr>" + r.map(v => {
    const isNum = numeric && typeof v === "number";
    const txt = v === null || v === undefined ? "" : (isNum ? String(v).replace(".", ",") : v);
    return `<td class="${isNum ? "num" : ""}">${esc(txt)}</td>`;
  }).join("") + "</tr>").join("");
  return `<div class="table-wrap"><table class="data"><thead><tr>${head}</tr></thead><tbody>${body}</tbody></table></div>`;
}

// Message affiché une fois, après un changement de page ou un rechargement
function flash(text, kind = "success") { sessionStorage.setItem("flash", JSON.stringify([kind, text])); }
function showFlash(target) {
  const item = sessionStorage.getItem("flash");
  if (!item) return;
  sessionStorage.removeItem("flash");
  const [kind, text] = JSON.parse(item);
  target.insertAdjacentHTML("afterbegin", message(kind, text));
}

// Voile « en cours… » pendant les opérations longues
function busy(text) {
  const o = el(`<div class="overlay" role="status" aria-live="polite"><div class="overlay-box"><span class="spinner"></span><span>${esc(text)}</span></div></div>`);
  document.body.appendChild(o);
  return () => o.remove();
}

// Question avec deux boutons ; renvoie true si l'utilisateur accepte
function confirme(titre, texte, oui, non = "Annuler") {
  return new Promise(fin => {
    const d = el(`<dialog class="question"><h2>${esc(titre)}</h2><p>${esc(texte)}</p>
      <form method="dialog" class="buttons"><button value="non">${esc(non)}</button><button value="oui" class="primary">${esc(oui)}</button></form></dialog>`);
    document.body.append(d);
    d.addEventListener("close", () => { fin(d.returnValue === "oui"); d.remove(); });
    d.showModal();
  });
}

// ------------------------------------------------------------------ du matching à la Base FDV
// Réécrit les colonnes d'import d'equipements. Si l'utilisateur y a modifié des cellules, il est prévenu et peut
// annuler (renvoie false).
async function majEquipements(id, session) {
  const url = `/fdv/${id}/equipements`;
  const r = await api(url, { method: "POST", body: { session_id: session } });
  if (!r.a_confirmer) return true;
  const n = r.a_confirmer.length, exemples = r.a_confirmer.slice(0, 8).map(c => c.split("!")[1]).join(", ");
  if (!await confirme("Remplacer vos modifications ?", `Vous avez modifié ${n} cellule${n > 1 ? "s" : ""} dans les colonnes d'import de la ` +
    `feuille equipements (${exemples}${n > 8 ? "…" : ""}). La mise à jour les remplacera par l'état actuel du matching.`,
    "Remplacer", "Garder mes modifications")) return false;
  await api(url, { method: "POST", body: { session_id: session, remplacer: true } });
  return true;
}
async function continuerVersFdv() {
  const session = getSessionId() || null;
  const fin = busy("Préparation de la Base FDV…");
  try {
    const corps = { session_id: session, chiffrage_id: localStorage.getItem("chiffrage_id") || null, continuer: true };
    let r = await api("/fdv/ouvrir", { method: "POST", body: corps });
    if (r.rattacher && !await confirme("Rattacher la liste ?", "Le chiffrage en cours contient déjà des saisies, mais aucune liste " +
      "d'équipements. Voulez-vous y ajouter cette liste, ou commencer un nouveau chiffrage ?", "Ajouter à ce chiffrage", "Nouveau chiffrage")) {
      r = await api("/fdv/ouvrir", { method: "POST", body: { ...corps, chiffrage_id: null } });
    }
    localStorage.setItem("chiffrage_id", r.id);
    if (session) {
      try { if (!await majEquipements(r.id, session)) flash("Feuille equipements non mise à jour : vos modifications sont gardées.", "info"); }
      catch (e) { flash(e.message, "warning"); }
    }
    location.href = "fdv.html#" + (session ? "equipements" : "projet");
  } catch (e) { fin(); document.querySelector("main").insertAdjacentHTML("afterbegin", message("error", e.messages || [e.message])); }
}

// ------------------------------------------------------------------ menu de gauche et barre du haut
// « 2. Valider » -> pastille numérotée + libellé
function htmlLienNav(href, label, actif) {
  const [, num, texte] = /^(?:(\d+)\. )?(.*)$/.exec(label);
  return `<a href="${href}" ${actif ? 'aria-current="page"' : ""}>${num ? `<span class="side-num">${num}</span>` : ""}<span>${esc(texte)}</span></a>`;
}
// Écran étroit : le menu est une bande horizontale, on y amène la page en cours
function montreLienActif() {
  const nav = $(".side"), a = nav && $("[aria-current]", nav);
  if (a) nav.scrollLeft = a.offsetLeft - nav.offsetLeft - 16;
}
// fdv : page de la Base FDV (sans la liste en cours dans la barre du haut)
async function setupPage(active, title, { fdv = false } = {}) {
  document.title = `${title} · Chiffrage`;
  document.body.prepend(el(`<nav class="side" aria-label="Pages">${NAV.map(([nom, pages]) =>
    `<div class="side-title">${nom}</div>` + pages.map(([href, label]) =>
      htmlLienNav(href, label, href === active + ".html" && !fdv)).join("")).join("")}</nav>`));
  const bar = el(`<header class="topbar">
      <div class="topbar-inner">
        <a class="brand" href="index.html">Chiffrage</a>
        <div class="who">
          <label><span>Votre nom</span><input type="text" id="user-name" placeholder="Prénom Nom" aria-label="Votre nom"
            title="Il est enregistré avec chaque validation."></label>
          <label><span>Liste en cours</span><select id="session-select" aria-label="Liste en cours"><option value="">Choisir une liste…</option></select></label>
        </div>
        ${fdv ? "" : `<button type="button" class="small-btn vers-fdv" id="vers-fdv">Continuer vers la FDV${icon("right")}</button>`}
        <button type="button" class="theme-toggle" id="theme-toggle">${icon("sun", "sun")}${icon("moon", "moon")}</button>
      </div>
    </header>`);
  document.body.prepend(bar);
  setupThemeToggle($("#theme-toggle", bar));
  montreLienActif();
  if (fdv) { $(".who", bar).remove(); return; }
  $("#vers-fdv", bar).addEventListener("click", continuerVersFdv);
  const nameInput = $("#user-name", bar);
  nameInput.value = getUser();
  nameInput.addEventListener("input", () => setUser(nameInput.value));

  const select = $("#session-select", bar);
  try {
    const sessions = await api("/sessions");
    const current = getSessionId();
    for (const s of sessions) {
      const o = document.createElement("option");
      o.value = s.id;
      o.textContent = `${s.client} – ${s.date} (${s.valides}/${s.total})`;
      if (s.id === current) o.selected = true;
      select.appendChild(o);
    }
    if (!sessions.length) select.closest("label").classList.add("hidden");
  } catch (e) { select.closest("label").classList.add("hidden"); }
  select.addEventListener("change", () => {
    if (!select.value) return;
    selectSession(select.value);
    location.reload();
  });
}

// Bouton soleil / lune : force le thème (mémorisé) ; sinon on suit le système
function setupThemeToggle(btn) {
  const root = document.documentElement;
  const label = () => {
    const t = root.dataset.theme === "dark" ? "Passer en mode clair" : "Passer en mode sombre";
    btn.setAttribute("aria-label", t); btn.title = t;
  };
  label();
  btn.addEventListener("click", () => {
    const next = root.dataset.theme === "dark" ? "light" : "dark";
    try { localStorage.setItem("theme", next); } catch (e) { /* tant pis */ }
    root.dataset.theme = next;
    label();
  });
  if (window.matchMedia) {
    matchMedia("(prefers-color-scheme: dark)").addEventListener("change", e => {
      let saved = null;
      try { saved = localStorage.getItem("theme"); } catch (err) { /* rien */ }
      if (!saved) { root.dataset.theme = e.matches ? "dark" : "light"; label(); }
    });
  }
}

// Liste en cours, ou message + lien vers l'import (renvoie null)
async function requireSession(target) {
  const sid = getSessionId();
  if (sid) {
    try { return await api("/sessions/" + encodeURIComponent(sid)); }
    catch (e) { if (e.status === 404 || e.status === 400) selectSession(""); else { showError(target, e); return null; } }
  }
  target.innerHTML = message("warning", "Aucune liste en cours. Commencez par importer un fichier client, " +
    "ou choisissez une liste dans la barre du haut.") +
    `<p><a class="btn primary" href="importer.html">${icon("upload")}Importer une liste client</a></p>`;
  return null;
}

// ------------------------------------------------------------------ recherche d'un équipement
// container : élément vide. source(q) -> Promise<[{id, label}]>. onChange(id, label) appelé à chaque choix.
function createPicker(container, { source, placeholder = "Tapez quelques lettres du nom…", selected = null, onChange } = {}) {
  container.classList.add("picker");
  container.innerHTML = `<input type="search" placeholder="${esc(placeholder)}" autocomplete="off"><div class="results"></div>`;
  const input = $("input", container), list = $(".results", container);
  const state = { id: selected ? selected.id : null, label: selected ? selected.label : null };
  let timer = null, seq = 0;

  async function refresh() {
    const my = ++seq;
    let items;
    try { items = await source(input.value); } catch (e) { list.innerHTML = `<div class="empty">${esc(e.message)}</div>`; return; }
    if (my !== seq) return;  // une recherche plus récente est partie entre-temps
    if (state.id && !items.some(i => i.id === state.id)) items = [{ id: state.id, label: state.label }, ...items];
    list.innerHTML = items.length ? "" : `<div class="empty">Aucun équipement trouvé.</div>`;
    for (const it of items) {
      const d = document.createElement("div");
      d.textContent = it.label;
      if (it.id === state.id) d.classList.add("sel");
      d.addEventListener("click", () => {
        state.id = it.id; state.label = it.label;
        list.querySelectorAll(".sel").forEach(x => x.classList.remove("sel"));
        d.classList.add("sel");
        onChange && onChange(it.id, it.label);
      });
      list.appendChild(d);
    }
  }
  input.addEventListener("input", () => { clearTimeout(timer); timer = setTimeout(refresh, 200); });
  refresh();
  return { get value() { return state.id; }, focus() { input.focus(); } };
}

const searchEquipment = q => api("/equipment" + qs({ q, limit: 30 }));

// ------------------------------------------------------------------ coefficients (en %)
// Correctif, conduite, encadrement, GMAO : saisis par l'équipe, gardés dans la liste en cours (pas dans la base).
// Même bloc sur Valider et Résultats. Champs, valeurs et bases de calcul viennent du serveur (k_champs) :
// ce sont les mêmes qui servent au calcul et à l'export. Enregistrement automatique ; vide = compté 0.
function kAffiche(v) { return v === null || v === undefined ? "" : String(v).replace(".", ","); }

// Monte le bloc dans container. champs = k_champs du serveur [{cle, libelle, pourcentage, base}].
// onSaved(reponse) est appelé après chaque enregistrement réussi.
function mountKBlock(container, sid, champs, onSaved) {
  const bases = [...new Set(champs.map(c => c.base))];
  const facteur = b => b.includes("+") ? `(${b.toLowerCase()})` : b.toLowerCase();
  const legende = bases.map(b => champs.filter(c => c.base === b).map(c => c.libelle.replace(" (%)", "")).join(", ")
    + ` : % × ${facteur(b)}`).join(" · ");
  container.innerHTML = `<section class="k-block" aria-labelledby="k-titre">
    <h2 id="k-titre">Coefficients de maintenance</h2>
    <div class="k-grid">${champs.map(c =>
      `<label class="k-field"><span>${esc(c.libelle)}</span>` +
      `<input type="text" inputmode="decimal" autocomplete="off" data-k="${esc(c.cle)}" value="${esc(kAffiche(c.pourcentage))}"></label>`
    ).join("")}</div>
    <p class="caption k-legend">${esc(legende)}</p>
    <div class="k-errors" id="k-errors"></div>
    <p class="caption" id="k-saved"></p>
  </section>`;
  const inputs = [...container.querySelectorAll("[data-k]")];
  const errors = $("#k-errors", container), saved = $("#k-saved", container);
  let timer = null, seq = 0;

  async function save() {
    clearTimeout(timer);
    const my = ++seq;
    const body = Object.fromEntries(inputs.map(i => [i.dataset.k, i.value]));
    try {
      const r = await api(`/sessions/${encodeURIComponent(sid)}/k`, { method: "POST", body });
      if (my !== seq) return;  // une saisie plus récente est partie entre-temps
      inputs.forEach(i => i.removeAttribute("aria-invalid"));
      errors.innerHTML = "";
      saved.textContent = "Enregistré automatiquement.";
      if (onSaved) await onSaved(r);
    } catch (e) {
      if (my !== seq) return;
      inputs.forEach(i => i.setAttribute("aria-invalid", "true"));
      saved.textContent = "";
      showError(errors, e);
    }
  }
  inputs.forEach(i => {
    i.addEventListener("input", () => { clearTimeout(timer); timer = setTimeout(save, 600); });
    i.addEventListener("change", save);
  });
}
