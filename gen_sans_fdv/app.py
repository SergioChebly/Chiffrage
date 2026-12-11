"""Accueil de l'application. Lancement : py -m streamlit run app.py"""
import streamlit as st

import services as S
import ui

ui.setup("Accueil", "🏠")
st.title("Correspondance des équipements")
ui.help_box("Cet outil retrouve, pour chaque équipement d'une liste client, l'équipement "
            "correspondant dans notre base de gammes de maintenance. Suivez les 4 étapes ci-dessous.")

steps = [
    ("importer", "📥", "1. Importer", "Déposez le fichier Excel du client."),
    ("valider", "✅", "2. Valider", "Acceptez les lignes sûres, puis vérifiez les autres une par une."),
    ("nouveaux", "➕", "3. Nouveaux équipements", "Créez dans la base ceux qui n'y sont pas encore."),
    ("resultats", "📊", "4. Résultats", "Téléchargez le fichier final et faites apprendre l'outil."),
]
cols = st.columns(4)
for col, (page, icon, title, desc) in zip(cols, steps):
    with col:
        st.page_link(ui.PAGES[page], label=title, icon=icon)
        st.caption(desc)

sid = st.session_state.get("session_id")
if sid:
    try:
        s = S.load_session(sid)
        c = S.counts(s)
        st.divider()
        st.subheader(f"Liste en cours : {s['client']}")
        done = c["valides"] + c["nouveaux_a_creer"]
        st.progress(done / c["total"] if c["total"] else 0, text=f"{done} lignes traitées sur {c['total']}")
    except (OSError, ValueError):
        pass
if not ui.user():
    st.caption("👈 Indiquez votre nom dans le menu de gauche : il sera enregistré avec vos validations.")
