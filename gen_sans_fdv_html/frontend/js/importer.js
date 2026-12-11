// Page 1 : Importer une liste client
const AUCUNE = "— aucune —";
let info = null;  // résultat de services.import_client_file (+ upload_id)

const clientInput = $("#client");
clientInput.value = sessionStorage.getItem("import_client") || "";
clientInput.addEventListener("input", () => sessionStorage.setItem("import_client", clientInput.value));

function options(select, values, selected, labels = {}) {
  select.innerHTML = "";
  for (const v of values) {
    const o = document.createElement("option");
    o.value = v; o.textContent = labels[v] || v;
    if (v === selected) o.selected = true;
    select.appendChild(o);
  }
}

function setInfo(newInfo) {
  info = newInfo;
  sessionStorage.setItem("import_info", JSON.stringify(info));
  render();
}

// Messages fixes (statut : icône + texte)
$("#ocr").innerHTML = message("warning", "Texte lu par reconnaissance de caractères (scan ou photo) : des erreurs " +
  "sont possibles, surtout sur les chiffres. Comparez les noms et les quantités avec l'original.");
$("#qty-warning").innerHTML = message("warning", "Aucune colonne de quantités : chaque ligne comptera pour 1 équipement.");

function render() {
  $("#analysis").classList.toggle("hidden", !info);
  if (!info) return;
  $("#ocr").classList.toggle("hidden", !info.ocr);
  options($("#sheet"), info.sheets, info.sheet);
  const col = info.columns.includes(info.column) ? info.column : info.columns[0];
  options($("#column"), info.columns, col);
  $("#header").value = info.header_row;
  renderQuantity(info.quantity_column);
}

function currentColumn() { return $("#column").value; }
function currentQty() { const v = $("#qty").value; return v === AUCUNE ? null : v; }

function renderQuantity(preferred) {
  const column = currentColumn();
  $("#column-caption").textContent = column === info.detected_column
    ? "Colonne trouvée automatiquement" : "Colonne choisie à la main";
  const choices = [AUCUNE, ...info.columns.filter(c => c !== column)];
  options($("#qty"), choices, choices.includes(preferred) ? preferred : AUCUNE);
  renderQtyHints();
}

function renderQtyHints() {
  const qty = currentQty();
  $("#qty-warning").classList.toggle("hidden", qty !== null);
  $("#qty-caption").textContent = qty !== null && qty === info.quantity_column
    ? "Colonne des quantités trouvée automatiquement" : "";
  renderPreview();
}

function renderPreview() {
  const column = currentColumn(), qty = currentQty();
  $("#preview-title").innerHTML = `Aperçu <span class="muted small" style="font-weight:400">· 5 premières lignes sur ${info.n_rows},
    colonnes utilisées en bleu</span>`;
  const cols = info.preview.columns;
  const first = ["Ligne", column, ...(qty ? [qty] : [])];
  const order = [...first, ...cols.filter(c => !first.includes(c))];
  const idx = order.map(c => cols.indexOf(c));
  const rows = info.preview.rows.map(r => idx.map(i => r[i]));
  const marks = { [column]: column + " · équipements" };
  if (qty) marks[qty] = qty + " · quantités";
  $("#preview").innerHTML = dataTable(order, rows, { marks, numeric: false });
}

$("#column").addEventListener("change", () => renderQuantity(currentQty() || info.quantity_column));
$("#qty").addEventListener("change", renderQtyHints);

// ------------------------------------------------------------------ dépôt et relecture du fichier
// Zone de dépôt : glisser-déposer ou clic (le champ fichier reste la source unique)
const zone = $("#dropzone");
["dragenter", "dragover"].forEach(ev => zone.addEventListener(ev, e => { e.preventDefault(); zone.classList.add("drag"); }));
["dragleave", "dragend"].forEach(ev => zone.addEventListener(ev, e => {
  if (!zone.contains(e.relatedTarget)) zone.classList.remove("drag");
}));
zone.addEventListener("drop", e => {
  e.preventDefault();
  zone.classList.remove("drag");
  if (!e.dataTransfer || !e.dataTransfer.files.length) return;
  const dt = new DataTransfer();
  dt.items.add(e.dataTransfer.files[0]);
  $("#file").files = dt.files;
  $("#file").dispatchEvent(new Event("change"));
});
// Un fichier lâché à côté de la zone ne doit pas ouvrir le fichier dans le navigateur
window.addEventListener("dragover", e => e.preventDefault());
window.addEventListener("drop", e => e.preventDefault());

function showFileName(name) {
  const out = $("#dz-file");
  out.classList.toggle("hidden", !name);
  out.innerHTML = name ? icon("file") + esc(name) : "";
}

$("#file").addEventListener("change", async () => {
  const file = $("#file").files[0];
  $("#errors").innerHTML = "";
  showFileName(file ? file.name : "");
  if (!file) return;
  const form = new FormData();
  form.append("file", file);
  const done = busy("Lecture du fichier et recherche de la colonne des équipements…");
  try { setInfo(await api("/import", { form })); }
  catch (e) { info = null; sessionStorage.removeItem("import_info"); render(); showError($("#errors"), e); }
  finally { done(); }
});

async function reanalyse(sheet, headerRow) {
  $("#errors").innerHTML = "";
  const done = busy("Analyse de la feuille…");
  try {
    setInfo(await api(`/import/${info.upload_id}/reanalyse`, { method: "POST", body: { sheet, header_row: headerRow } }));
  } catch (e) { showError($("#errors"), e); render(); }
  finally { done(); }
}

$("#sheet").addEventListener("change", () => reanalyse($("#sheet").value, null));
$("#header-btn").addEventListener("click", () => {
  const h = parseInt($("#header").value, 10);
  if (h >= 1 && h <= 50 && h !== info.header_row) reanalyse(info.sheet, h);
});

// ------------------------------------------------------------------ lancement du matching
$("#launch").addEventListener("click", async () => {
  const out = $("#launch-errors");
  out.innerHTML = "";
  if (!clientInput.value.trim()) {
    out.innerHTML = message("error", "Indiquez d'abord le nom du client (en haut de la page).");
    return;
  }
  const done = busy(`Recherche des correspondances pour ${info.n_rows} lignes…`);
  try {
    const res = await api("/matching", { method: "POST", body: {
      upload_id: info.upload_id, sheet: info.sheet, header_row: info.header_row, column: currentColumn(),
      qty_column: currentQty(), client: clientInput.value, user: getUser() } });
    selectSession(res.id);
    sessionStorage.removeItem("import_info");
    flash(`Matching terminé pour ${res.counts.total} lignes.`);
    location.href = "valider.html";
  } catch (e) { done(); showError(out, e); }
});

// ------------------------------------------------------------------ reprendre une liste
async function setupResume() {
  let sessions = [];
  try { sessions = await api("/sessions"); } catch (e) { return; }
  if (!sessions.length) return;
  $("#resume").classList.remove("hidden");
  const labels = Object.fromEntries(sessions.map(s => [s.id, `${s.client} – ${s.date} (${s.valides}/${s.total} validées)`]));
  options($("#resume-select"), sessions.map(s => s.id), sessions[0].id, labels);
  $("#resume-btn").addEventListener("click", () => {
    selectSession($("#resume-select").value);
    location.href = "valider.html";
  });
}

(async () => {
  await setupPage("importer", "Importer");
  setupResume();
  // Analyse gardée si on revient sur la page (le fichier reste en mémoire côté serveur)
  const saved = sessionStorage.getItem("import_info");
  if (saved) { try { info = JSON.parse(saved); render(); } catch (e) { sessionStorage.removeItem("import_info"); } }
})();
