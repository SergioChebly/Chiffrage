import pandas as pd
import streamlit as st

import services as S
import ui

ui.setup("Résultats", "📊")
session = ui.require_session()
sid = session["id"]
st.title(f"Résultats — {session['client']}")
ui.help_box("Téléchargez le fichier Excel final avec les heures par an. Cliquez ensuite sur "
            "« Apprendre de cette liste » : l'outil retiendra les noms validés et reconnaîtra mieux "
            "les prochaines listes.")

s = S.summary(session)
k1, k2, k3, k4, k5, k6 = st.columns(6)
ui.counter(k1, s["lignes"], "Lignes traitées", "#F5F5F5", "#333")
ui.counter(k2, s["auto"], "Lignes sûres acceptées", *ui.STYLE["Auto"][:2])
ui.counter(k3, s["a_la_main"], "Validées à la main", *ui.VALIDE_COLORS)
ui.counter(k4, s["sous_traites"], "Sous-traitées", *ui.SOUS_TRAITE_COLORS)
ui.counter(k5, s["non_pris"], "Non prises en compte", *ui.NON_PRIS_COLORS)
ui.counter(k6, s["nouveaux_crees"], "Nouveaux équipements créés", *ui.STYLE["Nouveau"][:2])
st.write("")

k = S.k_parameters()
if k["ajoutes"]:
    st.success("Les coefficients " + ", ".join(k["ajoutes"]) + " ont été ajoutés (vides) dans la feuille "
               "Parametres de la base. Renseignez leur valeur dans Excel.")
if k["avertissement"]:
    st.warning(k["avertissement"])
for alerte in k["alertes"]:
    st.warning(alerte, icon="⚠️")

if s["non_valides"]:
    st.warning(f"{s['non_valides']} ligne(s) ne sont pas encore validées.")
    st.page_link(ui.PAGES["valider"], label="Continuer la validation", icon="✅")
if s["nouveaux_a_creer"]:
    st.warning(f"{s['nouveaux_a_creer']} nouvel(s) équipement(s) restent à créer dans la base.")
    st.page_link(ui.PAGES["nouveaux"], label="Créer les nouveaux équipements", icon="➕")

for alerte in S.quantity_alerts(session):
    st.warning(alerte, icon="🔢")

table = S.results_table(session, k)
st.dataframe(table, hide_index=True, height=360)
totals = S.results_totals(table)
st.markdown(f"Total de la liste : **{ui.hours(totals[S.COL_HEURES_TOTAL])}** de maintenance préventive "
            "(quantités comprises, hors lignes sous-traitées et non prises en compte)")
names = [col.removeprefix("h/an ") for col in S.K_COLUMNS]
st.markdown(" · ".join(f"{n[0].upper() + n[1:]} : **{ui.hours(totals[col])}**"
                       for n, col in zip(names, S.K_COLUMNS)))

path = S.export_results(sid)
st.download_button("⬇ Télécharger le fichier Excel", data=path.read_bytes(), file_name=path.name,
                   mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", type="primary")

st.divider()
st.subheader("Apprendre de cette liste")
if session.get("apprentissage"):
    st.caption(f"Dernier apprentissage le {session['apprentissage']['le'][:16].replace('T', ' à ')}.")
if st.button("🎓 Apprendre de cette liste"):
    with st.spinner("Apprentissage en cours (une copie de sauvegarde de la base est faite avant)…"):
        try:
            st.session_state[f"learn_{sid}"] = S.run_learning(sid)
        except (S.ValidationError, S.LearningError) as e:
            st.session_state[f"learn_{sid}"] = None
            st.error(" ".join(getattr(e, "messages", [str(e)])))

r = st.session_state.get(f"learn_{sid}")
if r:
    st.success(f"{r['lignes_apprises']} nouvelle(s) ligne(s) retenue(s) dans l'historique.")
    a, b, c = st.columns(3)
    a.metric("Nouveaux noms reconnus", len(r["nouveaux_alias"]))
    b.metric("Nouvelles abréviations", len(r["nouvelles_abreviations"]))
    before, after = r["seuils_avant"], r["seuils_apres"]
    c.metric("Confiance mini « ligne sûre »", after["SEUIL_AUTO"] if after else before["SEUIL_AUTO"],
             delta=(after["SEUIL_AUTO"] - before["SEUIL_AUTO"]) if after else None, delta_color="off")
    if r["nouveaux_alias"]:
        with st.expander("Voir les noms appris"):
            st.dataframe(pd.DataFrame(r["nouveaux_alias"], columns=["Nom client", "Équipement", "Libellé"]),
                         hide_index=True)
    for abrev, dev, n in r["nouvelles_abreviations"]:
        st.markdown(f"- « **{abrev}** » signifie maintenant « {dev} » (vu {n} fois)")
    for name in r.get("nouvelles_exclusions", []):
        st.markdown(f"- « **{name}** » sera proposé comme « Non pris en compte » la prochaine fois")
    if after:
        st.caption(f"Seuils recalculés sur {r['lignes_seuils']} lignes validées : ligne sûre à partir de "
                   f"{after['SEUIL_AUTO']}, à vérifier à partir de {after['SEUIL_A_VALIDER']}.")
    else:
        st.caption("Seuils inchangés : il faut au moins 30 lignes validées pour les recalculer.")
    for msg in r["conflits"]:
        st.warning("Nom non retenu : " + msg)
    for msg in r["avertissements"]:
        st.warning(msg)
