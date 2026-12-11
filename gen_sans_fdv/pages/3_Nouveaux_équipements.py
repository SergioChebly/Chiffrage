import pandas as pd
import streamlit as st

import services as S
import ui
from normalize import normalize

ui.setup("Nouveaux équipements", "➕")
session = ui.require_session()
sid = session["id"]
st.title("Créer les nouveaux équipements")
ui.help_box("Ces lignes n'ont pas trouvé d'équipement dans la base. Pour chacune, vérifiez d'abord le libellé : "
            "s'il existe déjà, ajoutez seulement les opérations qui manquent à cet équipement ; sinon, créez "
            "l'équipement (libellé, lot, type) avec ses opérations. La base est sauvegardée avant chaque écriture, "
            "et le nom sera reconnu dans les prochaines listes.")
ui.flash()

MODE_NOUVEAU = "Créer un nouvel équipement"
MODE_EXISTANT = "Ajouter des opérations à un équipement existant"

pending = [l for l in session["lignes"] if l["choix"] and l["choix"]["type"] == S.CHOIX_NOUVEAU]
created = [l for l in session["lignes"] if l["choix"]
           and (l["choix"]["type"] == S.CHOIX_CREE or l["choix"].get("operations_ajoutees"))]

if not pending:
    st.success("Aucun équipement à créer pour cette liste.")
    st.page_link(ui.PAGES["resultats"], label="Voir les résultats", icon="📊")
else:
    lists = S.base_lists()
    niveau_labels = [f"{n} – {lib}" for n, lib in lists["niveaux"]]

    by_line = {l["ligne"]: l for l in pending}
    ligne = st.radio(f"À créer ({len(pending)})", list(by_line),
                     format_func=lambda n: f"Ligne {n} – {by_line[n]['nom']}")
    line = by_line[ligne]
    prefix = f"new_{sid}_{ligne}_"
    # Date de la base au moment où le formulaire est ouvert (pour ne pas écraser une autre modification)
    st.session_state.setdefault(prefix + "mtime", S.base_mtime())

    with st.container(border=True):
        st.markdown(f"<div class='client-name'>« {ui.text(line['nom'])} »</div>", unsafe_allow_html=True)
        label = st.text_input("Libellé de l'équipement *", value=line["nom"], key=prefix + "label",
                              help="Le nom de référence, tel qu'il apparaîtra dans la base.")
        # 1) Le libellé existe-t-il déjà dans la base ?
        match = S.find_equipment_by_label(label)
        if match:
            st.info(f"Ce libellé existe déjà dans la base : **{S.equipment_info(match)['libelle']}** ({match}). "
                    "Inutile de le recréer : ajoutez-lui seulement les opérations qui manquent.",
                    icon=":material/info:")
        mode = st.segmented_control(
            "Que voulez-vous faire ?", [MODE_NOUVEAU, MODE_EXISTANT], required=True,
            default=MODE_EXISTANT if match else MODE_NOUVEAU, key=f"{prefix}mode_{match}")

        eq_id = lot = type_ = None
        if mode == MODE_EXISTANT:
            choices = dict(S.equipment_choices())
            ids = list(choices)
            eq_id = st.selectbox("Équipement de la base *", ids, index=ids.index(match) if match in ids else None,
                                 format_func=choices.get, key=f"{prefix}eq_{match}",
                                 placeholder="Chercher un libellé, une référence…")
            if eq_id:
                info = S.equipment_info(eq_id)
                st.markdown(f"Lot : **{info['lot']}** · Type : **{info['type']}** · "
                            f"Actuellement **{ui.hours(info['heures']['total'])}** par an")
                existing = S.equipment_operations(eq_id)
                with st.expander(f"Opérations déjà dans la base ({len(existing)})"):
                    if existing.empty:
                        st.caption("Aucune opération pour cet équipement.")
                    else:
                        st.dataframe(existing, hide_index=True)
        else:
            c1, c2 = st.columns(2)
            lot = c1.selectbox("Lot *", lists["lots"], index=None, key=prefix + "lot", placeholder="Choisir le lot…")
            type_ = c2.selectbox("Type *", lists["types"], index=None, key=prefix + "type",
                                 placeholder="Choisir le type…")
            if lot and label.strip():
                st.markdown(f"Référence créée automatiquement : **{S.next_equipment_id(lot, label)}**")

        st.markdown("**Opérations de maintenance** — une ligne par opération (ajoutez des lignes avec le « + » "
                    "sous le tableau). Les colonnes marquées * sont obligatoires.")
        empty = pd.DataFrame([{"Opération *": "", "Niveau *": None, "Temps (h)": None, "Période standard": None,
                               "Période particulière *": None, "Équipe": True, "Renfort": False,
                               "Sous-traitant": False, "Petite maintenance": False}])
        table = st.data_editor(
            empty, key=prefix + "ops", num_rows="dynamic", hide_index=True,
            column_config={
                "Opération *": st.column_config.TextColumn(width="large", help="Ex. : Nettoyage des filtres"),
                "Niveau *": st.column_config.SelectboxColumn(options=niveau_labels, width="medium"),
                "Temps (h)": st.column_config.NumberColumn(min_value=0.0, step=0.05, format="%.2f",
                                                           help="Durée d'une intervention, en heures"),
                "Période standard": st.column_config.SelectboxColumn(options=lists["frequences"]),
                "Période particulière *": st.column_config.SelectboxColumn(
                    options=lists["frequences"], help="Fréquence réellement réalisée (sert au calcul des heures)"),
                "Équipe": st.column_config.CheckboxColumn(),
                "Renfort": st.column_config.CheckboxColumn(),
                "Sous-traitant": st.column_config.CheckboxColumn(),
                "Petite maintenance": st.column_config.CheckboxColumn(),
            })

        operations = []
        for _, r in table.iterrows():
            values = [r["Opération *"], r["Niveau *"], r["Temps (h)"], r["Période standard"], r["Période particulière *"]]
            if all(v is None or (isinstance(v, float) and pd.isna(v)) or v == "" for v in values):
                continue  # ligne laissée vide
            niveau = r["Niveau *"]
            operations.append({
                "operation": r["Opération *"] or "",
                "niveau": int(str(niveau).split(" ")[0]) if niveau else None,
                "temps_h": None if pd.isna(r["Temps (h)"]) else float(r["Temps (h)"]),
                "periode_standard": r["Période standard"] or None,
                "periode_particuliere": r["Période particulière *"] or None,
                "intervenants": [k for k in S.INTERVENANTS if bool(r.get(k))],
            })
        h = S.operations_hours(operations)
        st.markdown(f"Total : **{ui.hours(h['total'])}** "
                    + " · ".join(f"{k} {ui.hours(h[k])}" for k in S.INTERVENANTS if h[k]))

        others = [l for l in pending if l["ligne"] != ligne]
        also = []
        if others:
            same = [l["ligne"] for l in others if normalize(l["nom"]) == normalize(line["nom"])]
            also = st.multiselect("Rattacher aussi ces lignes au même équipement", [l["ligne"] for l in others],
                                  default=same, format_func=lambda n: f"Ligne {n} – {by_line[n]['nom']}")

        if st.button("💾 Enregistrer dans la base", type="primary"):
            try:
                common = dict(user=ui.user(), session_id=sid, lines=[ligne] + also,
                              expected_mtime=st.session_state[prefix + "mtime"])
                if mode == MODE_EXISTANT:
                    res = S.add_operations(eq_id, operations, **common)
                else:
                    res = S.create_equipment(label, lot, type_, operations, **common)
            except S.ValidationError as e:
                st.error("Impossible d'enregistrer :\n\n" + "\n".join(f"- {m}" for m in e.messages))
            except S.BaseChangedError as e:
                st.warning(str(e))
                st.session_state.pop(prefix + "mtime", None)
            except PermissionError as e:
                st.error(str(e))
            else:
                action = "complété" if mode == MODE_EXISTANT else "créé"
                ui.flash(f"Équipement {res['id']} {action} : {res['operations']} opération(s) ajoutée(s) "
                         f"({ui.hours(res['heures']['total'])}). Copie de sauvegarde de la base : "
                         f"{res['sauvegarde']}")
                for k in [k for k in st.session_state if str(k).startswith(prefix)]:
                    del st.session_state[k]
                st.rerun()

if created:
    st.divider()
    st.subheader(f"Déjà traités pour cette liste ({len(created)})")
    st.dataframe(pd.DataFrame([{"Ligne": l["ligne"], "Nom client": l["nom"], "Équipement": l["choix"]["id"],
                                "Libellé": S.equipment_info(l["choix"]["id"])["libelle"],
                                "Action": "Nouvel équipement" if l["choix"]["type"] == S.CHOIX_CREE
                                else f"{l['choix']['operations_ajoutees']} opération(s) ajoutée(s)"}
                               for l in created]),
                 hide_index=True)
