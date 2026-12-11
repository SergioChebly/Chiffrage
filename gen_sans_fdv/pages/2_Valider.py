import pandas as pd
import streamlit as st

import services as S
import ui

ui.setup("Valider", "✅")
session = ui.require_session()
sid = session["id"]
st.title(f"Valider les correspondances — {session['client']}")
ui.help_box("Commencez par accepter les lignes sûres (en vert) d'un seul clic. Ensuite, pour chaque ligne "
            "restante, cliquez sur le bon équipement parmi les propositions. Tout est enregistré "
            "immédiatement : vous pouvez fermer et reprendre plus tard.")
ui.flash()

# ---------------------------------------------------------------- progression
c = S.counts(session)
done = c["valides"] + c["nouveaux_a_creer"]
st.progress(done / c["total"] if c["total"] else 0, text=f"{done} lignes traitées sur {c['total']}")
k1, k2, k3, k4, k5, k6 = st.columns(6)
ui.counter(k1, c["auto"], "Lignes sûres", *ui.STYLE["Auto"][:2])
ui.counter(k2, c["a_valider"], "À vérifier", *ui.STYLE["À valider"][:2])
ui.counter(k3, c["nouveau"], "Inconnues de la base", *ui.STYLE["Nouveau"][:2])
ui.counter(k4, c["valides"], "Validées", *ui.VALIDE_COLORS)
ui.counter(k5, c["sous_traites"], "Sous-traitées", *ui.SOUS_TRAITE_COLORS)
ui.counter(k6, c["non_pris"], "Non prises en compte", *ui.NON_PRIS_COLORS)
st.write("")

# ---------------------------------------------------------------- lignes sûres
auto_lines = [l for l in session["lignes"] if l["decision"] == "Auto"]
if c["auto_en_attente"]:
    if st.button(f"✔ Accepter les {c['auto_en_attente']} lignes sûres", type="primary"):
        n = S.accept_all_auto(sid, ui.user())
        ui.flash(f"{n} lignes sûres acceptées.")
        st.rerun()
elif auto_lines:
    st.success(f"Les {len(auto_lines)} lignes sûres sont acceptées.")
if auto_lines:
    with st.expander(f"Voir les {len(auto_lines)} lignes sûres"):
        st.dataframe(pd.DataFrame([{
            "Ligne": l["ligne"], "Nom équipement du client": l["nom"],
            "Équipement proposé": l["candidats"][0]["libelle"] if l["candidats"] else "",
            "Confiance": l["candidats"][0]["confiance"] if l["candidats"] else None,
            "État": "✔ Acceptée" if l["choix"] else "En attente",
        } for l in auto_lines]), hide_index=True)

st.divider()

# ---------------------------------------------------------------- lignes à vérifier, une par une
queue = S.review_queue(session)
if not queue:
    st.success("Aucune ligne à vérifier une par une.")
    st.page_link(ui.PAGES["resultats"], label="Voir les résultats", icon="📊")
    st.stop()

lines = {l["ligne"]: l for l in session["lignes"]}
pending = [n for n in queue if lines[n]["choix"] is None]
pos = st.session_state.get("pos")
if pos is None or not 0 <= pos < len(queue):
    pos = queue.index(pending[0]) if pending else 0
    st.session_state["pos"] = pos


def close_panels():
    st.session_state["autre"] = False
    st.session_state["soustrait"] = False


def go_next():
    """Ligne suivante encore à traiter (ou simplement la suivante)."""
    later = [i for i in range(pos + 1, len(queue)) if lines[queue[i]]["choix"] is None]
    earlier = [i for i in range(0, pos) if lines[queue[i]]["choix"] is None]
    st.session_state["pos"] = (later or earlier or [min(pos + 1, len(queue) - 1)])[0]
    close_panels()


def choose(eq_id, kind):
    try:
        S.save_decision(sid, line["ligne"], eq_id, kind, ui.user())
    except S.ValidationError as e:
        st.error(" ".join(e.messages))
        return
    go_next()
    st.rerun()


def toggle(panel):
    other = {"autre": "soustrait", "soustrait": "autre"}[panel]
    st.session_state[panel] = not st.session_state.get(panel, False)
    st.session_state[other] = False
    st.rerun()


line = lines[queue[pos]]
if not pending:
    st.success("Toutes les lignes ont été vérifiées. Vous pouvez encore modifier un choix avec "
               "« Précédent » / « Suivant ».")

head_l, head_r = st.columns([4, 1])
head_l.markdown(f"Ligne **{line['ligne']}** du fichier &nbsp; {ui.badge(line['decision'])}", unsafe_allow_html=True)
head_r.markdown(f"<div style='text-align:right' class='muted'>{pos + 1} / {len(queue)} &nbsp;·&nbsp; "
                f"{len(pending)} restante(s)</div>", unsafe_allow_html=True)
st.markdown(f"<div class='client-name'>« {ui.text(line['nom'])} »</div>", unsafe_allow_html=True)
exclusion_proposee = line.get("exclusion_proposee", False)
if session.get("colonne_quantite"):
    st.markdown(f"Quantité : **{S.line_quantity(line)}**"
                + (" (vide ou illisible : comptée 1)" if line.get("quantite") is None else ""))
note = S.explain(line["motif"])
if exclusion_proposee:
    st.warning(note + " : choisissez « 5 · Non pris en compte » si c'est toujours le cas.", icon="🚫")
elif note:
    st.caption(note)

choix = line["choix"]
kind = choix["type"] if choix else None
if choix:
    if kind == S.CHOIX_NOUVEAU:
        st.markdown("<div class='chosen'>➕ Marquée comme nouvel équipement à créer</div>", unsafe_allow_html=True)
    elif kind == S.CHOIX_EXCLU:
        st.markdown("<div class='chosen np'>🚫 Non prise en compte dans le chiffrage</div>", unsafe_allow_html=True)
    else:
        info = S.equipment_info(choix["id"])
        prefix = "🤝 Sous-traité" if kind == S.CHOIX_SOUS_TRAITE else "✔ Choisi"
        css = "chosen st" if kind == S.CHOIX_SOUS_TRAITE else "chosen"
        st.markdown(f"<div class='{css}'>{prefix} : {ui.text(info['libelle'])} ({choix['id']})</div>",
                    unsafe_allow_html=True)
    st.write("")

# Les 3 propositions
if not line["candidats"]:
    st.info("Aucune proposition : cherchez dans toute la base ou créez un nouvel équipement.")
labels = {}
for k, cand in enumerate(line["candidats"], start=1):
    info = S.equipment_info(cand["id"])
    is_chosen = kind in (S.CHOIX_SUGGESTION, S.CHOIX_AUTRE, S.CHOIX_AUTO) and choix["id"] == cand["id"]
    preselected = (k == 1 and not choix and not exclusion_proposee) or is_chosen
    left, right = st.columns([5, 1.3], vertical_alignment="center")
    niveaux = f" &nbsp;·&nbsp; {ui.text(info['niveaux'])}" if info["niveaux"] else ""
    left.markdown(
        f"<div class='card{' pre' if preselected else ''}'><div class='lib'>{k}. {ui.text(info['libelle'])}</div>"
        f"<div class='meta'>Confiance <b>{cand['confiance']}</b>/100 &nbsp;·&nbsp; {cand['id']} &nbsp;·&nbsp; "
        f"{ui.text(info['lot'])} &nbsp;·&nbsp; {ui.hours(info['heures']['total'])}{niveaux}</div></div>",
        unsafe_allow_html=True)
    labels[f"sug{k}"] = f"{k} · Choisir"
    if right.button(labels[f"sug{k}"], key=f"sug{k}", type="primary" if preselected else "secondary"):
        choose(cand["id"], S.CHOIX_SUGGESTION)

st.write("")
b1, b2, b3, b4 = st.columns(4)
if b1.button("🔍 Autre équipement", key="other"):
    toggle("autre")
labels["st"] = "4 · 🤝 Sous-traitance"
if b2.button(labels["st"], key="st", type="primary" if kind == S.CHOIX_SOUS_TRAITE else "secondary"):
    toggle("soustrait")
labels["np"] = "5 · 🚫 Non pris en compte"
np_primary = kind == S.CHOIX_EXCLU or (exclusion_proposee and not choix)
if b3.button(labels["np"], key="np", type="primary" if np_primary else "secondary"):
    choose(None, S.CHOIX_EXCLU)
labels["new"] = "N · ➕ Nouvel équipement"
if b4.button(labels["new"], key="new"):
    choose(None, S.CHOIX_NOUVEAU)

if st.session_state.get("autre"):
    with st.container(border=True):
        options = S.equipment_choices()
        picked = st.selectbox("Chercher dans toute la base", [o[0] for o in options], index=None,
                              format_func=dict(options).get, placeholder="Tapez quelques lettres du nom…")
        if picked:
            info = S.equipment_info(picked)
            st.caption(f"{info['lot']} · {ui.hours(info['heures']['total'])}")
        if st.button("Choisir cet équipement", type="primary", disabled=picked is None):
            choose(picked, S.CHOIX_AUTRE)

if st.session_state.get("soustrait"):
    with st.container(border=True):
        st.markdown("**Ligne sous-traitée** : ses heures internes seront à 0 dans les résultats. "
                    "Indiquez quand même de quel équipement il s'agit.")
        options = S.subcontract_choices(line)
        ids = [o[0] for o in options]
        current = choix["id"] if kind == S.CHOIX_SOUS_TRAITE else None
        index = ids.index(current) if current in ids else (0 if line["candidats"] else None)
        picked = st.selectbox("Quel équipement est sous-traité ?", ids, index=index,
                              format_func=dict(options).get, placeholder="Tapez quelques lettres du nom…")
        if st.button("Confirmer la sous-traitance", type="primary", disabled=picked is None):
            choose(picked, S.CHOIX_SOUS_TRAITE)

st.write("")
n1, n2 = st.columns(2)
if n1.button("◀ Précédent", disabled=pos == 0):
    st.session_state["pos"] = pos - 1
    close_panels()
    st.rerun()
if n2.button("Suivant ▶", disabled=pos >= len(queue) - 1):
    st.session_state["pos"] = pos + 1
    close_panels()
    st.rerun()

keys = {f"sug{j}": str(j) for j in range(1, len(line["candidats"]) + 1)} | {"st": "4", "np": "5", "new": "n"}
active = ui.shortcuts(keys, labels)
st.markdown("<div class='keys'>" + ("Raccourcis clavier : <b>1</b> <b>2</b> <b>3</b> pour choisir · "
            "<b>4</b> sous-traitance · <b>5</b> non pris en compte · <b>N</b> nouvel équipement" if active else
            "Astuce : installez « streamlit-shortcuts » pour choisir au clavier (1 à 5, N).") + "</div>",
            unsafe_allow_html=True)

if c["nouveaux_a_creer"]:
    st.page_link(ui.PAGES["nouveaux"], label=f"Créer les {c['nouveaux_a_creer']} nouveaux équipements", icon="➕")
