"""Éléments d'affichage communs à toutes les pages (aucune logique métier ici)."""
from html import escape

import streamlit as st

import services as S

PAGES = {
    "accueil": "app.py",
    "importer": "pages/1_Importer.py",
    "valider": "pages/2_Valider.py",
    "nouveaux": "pages/3_Nouveaux_équipements.py",
    "resultats": "pages/4_Résultats.py",
}

STYLE = {
    "Auto": ("#E8F5E9", "#2E7D32", "Ligne sûre"),
    "À valider": ("#FFF3E0", "#E65100", "À vérifier"),
    "Nouveau": ("#FFEBEE", "#C62828", "Inconnu de la base"),
}
VALIDE_COLORS = ("#E3F2FD", "#0D47A1")
SOUS_TRAITE_COLORS = ("#EDE7F6", "#4527A0")
NON_PRIS_COLORS = ("#EEEEEE", "#424242")

CSS = """
<style>
html, body, [data-testid="stAppViewContainer"] { font-size: 17px; }
h1 { font-size: 2.1rem !important; }
div.stButton > button, div.stDownloadButton > button, div.stFormSubmitButton > button {
    width: 100%; min-height: 3rem; font-size: 1.05rem; border-radius: 10px; }
.client-name { font-size: 2.1rem; font-weight: 650; line-height: 1.25; margin: .2rem 0 .6rem 0; }
.muted { color: #666; }
.badge { display: inline-block; padding: .15rem .7rem; border-radius: 999px; font-weight: 600; font-size: .95rem; }
.counter { border-radius: 14px; padding: .8rem 1rem; text-align: center; }
.counter .n { font-size: 2rem; font-weight: 700; line-height: 1.1; }
.counter .l { font-size: .95rem; }
.card { border: 2px solid #E0E0E0; border-radius: 14px; padding: .8rem 1.1rem; background: #FAFAFA; }
.card.pre { border-color: #66BB6A; background: #F1F8E9; }
.card .lib { font-size: 1.3rem; font-weight: 600; }
.card .meta { color: #555; font-size: .98rem; margin-top: .2rem; }
.chosen { border-radius: 12px; padding: .6rem 1rem; background: #E3F2FD; color: #0D47A1; font-weight: 600; }
.chosen.st { background: #EDE7F6; color: #4527A0; }
.chosen.np { background: #EEEEEE; color: #424242; }
.keys { color: #777; font-size: .9rem; }
</style>
"""


def setup(title, icon="🔧"):
    """À appeler en premier sur chaque page : configuration, style, barre latérale."""
    st.set_page_config(page_title=f"{title} · Matching équipements", page_icon=icon, layout="wide")
    st.markdown(CSS, unsafe_allow_html=True)
    with st.sidebar:
        name = st.text_input("Votre nom", value=st.session_state.get("user_name", ""),
                             help="Il est enregistré avec chaque validation.")
        st.session_state["user_name"] = name.strip()
        sessions = S.list_sessions()
        if sessions:
            ids = [s["id"] for s in sessions]
            labels = {s["id"]: f"{s['client']} – {s['date']} ({s['valides']}/{s['total']})" for s in sessions}
            current = st.session_state.get("session_id")
            index = ids.index(current) if current in ids else None
            chosen = st.selectbox("Liste en cours", ids, index=index, format_func=labels.get,
                                  placeholder="Choisir une liste…")
            if chosen and chosen != current:
                select_session(chosen)
                st.rerun()


def user():
    return st.session_state.get("user_name", "")


def select_session(session_id):
    st.session_state["session_id"] = session_id
    st.session_state["pos"] = None
    st.session_state["autre"] = False
    st.session_state["soustrait"] = False


def help_box(text):
    st.info(text, icon="💡")


def require_session():
    """Session en cours, ou message + lien vers l'import (et arrêt de la page)."""
    sid = st.session_state.get("session_id")
    if sid:
        try:
            return S.load_session(sid)
        except (OSError, ValueError):
            st.session_state["session_id"] = None
    st.warning("Aucune liste en cours. Commencez par importer un fichier client, "
               "ou choisissez une liste dans le menu de gauche.")
    st.page_link(PAGES["importer"], label="Importer une liste client", icon="📥")
    st.stop()


def badge(decision):
    bg, fg, label = STYLE.get(decision, ("#EEE", "#444", decision))
    return f'<span class="badge" style="background:{bg};color:{fg}">{label}</span>'


def counter(col, n, label, bg, fg):
    col.markdown(f'<div class="counter" style="background:{bg};color:{fg}"><div class="n">{n}</div>'
                 f'<div class="l">{label}</div></div>', unsafe_allow_html=True)


def hours(h):
    return f"{h:.1f}".replace(".", ",") + " h/an"


def text(s):
    return escape(str(s))


def flash(message=None, kind="success"):
    """Message affiché une fois après un rechargement de la page."""
    if message is not None:
        st.session_state["flash"] = (kind, message)
        return
    item = st.session_state.pop("flash", None)
    if item:
        getattr(st, item[0])(item[1])


def shortcuts(mapping, labels):
    """Raccourcis clavier (si streamlit-shortcuts est installé). Les boutons marchent sans.

    mapping : {clé du bouton: touche}, labels : {clé du bouton: texte du bouton}.
    Renvoie True si les raccourcis sont actifs.
    """
    try:
        from streamlit_shortcuts import add_shortcuts  # version 1.x
        add_shortcuts(**mapping)
        return True
    except ImportError:
        pass
    except Exception:
        return False
    try:
        from streamlit_shortcuts import add_keyboard_shortcuts  # anciennes versions
        add_keyboard_shortcuts({key: labels[k] for k, key in mapping.items()})
        return True
    except Exception:
        return False
