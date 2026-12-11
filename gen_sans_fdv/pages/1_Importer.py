from io import BytesIO

import streamlit as st

import services as S
import ui

ui.setup("Importer", "📥")
st.title("Importer une liste client")
ui.help_box("Déposez le fichier envoyé par le client (Excel, CSV, Word, PDF, scan ou photo). L'outil "
            "trouve tout seul la feuille, la colonne des noms d'équipements et celle des quantités : "
            "vérifiez l'aperçu, corrigez si besoin, puis cliquez sur « Lancer le matching ».")

# ---------------------------------------------------------------- reprendre une liste
sessions = S.list_sessions()
if sessions:
    with st.expander("Reprendre une liste déjà commencée", expanded=False):
        labels = {s["id"]: f"{s['client']} – {s['date']} ({s['valides']}/{s['total']} validées)" for s in sessions}
        sid = st.selectbox("Liste", list(labels), format_func=labels.get)
        if st.button("Reprendre cette liste"):
            ui.select_session(sid)
            st.switch_page(ui.PAGES["valider"])

# ---------------------------------------------------------------- nouveau fichier
client = st.text_input("Nom du client", value=st.session_state.get("import_client", ""),
                       placeholder="Ex. : Résidence Les Pins")
st.session_state["import_client"] = client
uploaded = st.file_uploader("Fichier du client")  # tous les formats : reconnus d'après le contenu

if uploaded is None:
    st.stop()

file_key = (uploaded.name, uploaded.size)
if st.session_state.get("import_key") != file_key:
    st.session_state["import_key"] = file_key
    st.session_state["import_bytes"] = uploaded.getvalue()
    with st.spinner("Lecture du fichier et recherche de la colonne des équipements…"):
        try:
            st.session_state["import_info"] = S.import_client_file(BytesIO(st.session_state["import_bytes"]))
        except S.ValidationError as e:
            st.session_state["import_info"] = None
            st.error(" ".join(e.messages))
        except PermissionError:
            st.session_state["import_info"] = None
            st.session_state.pop("import_key")  # réessayer au prochain affichage
            st.error("La base gamme_v3.xlsx est ouverte dans Excel : fermez-la puis rechargez la page.")
        except Exception as e:
            st.session_state["import_info"] = None
            st.error(f"L'analyse du fichier a échoué ({type(e).__name__} : {e}).")

info = st.session_state.get("import_info")
if not info:
    st.stop()


def reload(sheet, header_row=None):
    with st.spinner("Analyse de la feuille…"):
        try:
            st.session_state["import_info"] = S.import_client_file(
                BytesIO(st.session_state["import_bytes"]), sheet=sheet, header_row=header_row)
        except S.ValidationError as e:
            st.error(" ".join(e.messages))
            st.stop()
    st.rerun()


if info["ocr"]:
    st.warning("Texte lu par reconnaissance de caractères (scan ou photo) : des erreurs sont possibles, "
               "surtout sur les chiffres. Comparez les noms et les quantités avec l'original.", icon="🔍")

c1, c2 = st.columns(2)
sheet = c1.selectbox("Feuille", info["sheets"], index=info["sheets"].index(info["sheet"]))
if sheet != info["sheet"]:
    reload(sheet)
column = c2.selectbox("Colonne des équipements", info["columns"],
                      index=info["columns"].index(info["column"]) if info["column"] in info["columns"] else 0)
if column == info["detected_column"]:
    c2.caption("✓ Colonne trouvée automatiquement")
else:
    c2.caption("Colonne choisie à la main")

AUCUNE = "— aucune —"
choices = [AUCUNE] + [c for c in info["columns"] if c != column]
detected = info["quantity_column"]
qty = st.selectbox("Colonne des quantités", choices, index=choices.index(detected) if detected in choices else 0,
                   help="Les heures par an sont multipliées par la quantité.")
qty_column = None if qty == AUCUNE else qty
if qty_column is None:
    st.warning("Aucune colonne de quantités : chaque ligne comptera pour 1 équipement.")
elif qty_column == detected:
    st.caption("✓ Colonne des quantités trouvée automatiquement")

with st.expander("Les titres des colonnes ne sont pas sur la bonne ligne ?"):
    header = st.number_input("Numéro de la ligne qui contient les titres des colonnes",
                             min_value=1, max_value=50, value=int(info["header_row"]), step=1)
    if header != info["header_row"]:
        reload(sheet, int(header))

st.markdown(f"**Aperçu** (5 premières lignes sur {info['n_rows']}) — la colonne des équipements est marquée 👉, "
            "celle des quantités 🔢 :")
preview = info["preview"]
first = ["Ligne", column] + ([qty_column] if qty_column else [])
order = first + [c for c in preview.columns if c not in first]
marks = {column: f"👉 {column}"} | ({qty_column: f"🔢 {qty_column}"} if qty_column else {})
st.dataframe(preview[order].astype(str).replace("nan", "").rename(columns=marks), hide_index=True)

st.write("")
if st.button("▶ Lancer le matching", type="primary"):
    if not client.strip():
        st.error("Indiquez d'abord le nom du client (en haut de la page).")
        st.stop()
    with st.spinner(f"Recherche des correspondances pour {info['n_rows']} lignes…"):
        try:
            session = S.run_matching(BytesIO(st.session_state["import_bytes"]), sheet, int(info["header_row"]),
                                     column, client, ui.user(), source_name=uploaded.name, qty_column=qty_column)
        except S.ValidationError as e:
            st.error(" ".join(e.messages))
            st.stop()
    ui.select_session(session["id"])
    for k in ("import_key", "import_bytes", "import_info"):
        st.session_state.pop(k, None)
    ui.flash(f"Matching terminé pour {S.counts(session)['total']} lignes.")
    st.switch_page(ui.PAGES["valider"])
