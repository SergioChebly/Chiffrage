"""Export Excel des résultats pour la version HTML, avec formules.

Remplace services.export_results pour cette version : les coefficients viennent de la session
(ceux saisis sur les pages Valider et Résultats), jamais de la feuille Parametres de la base.

Fichier produit (exports/<session>_resultats.xlsx) :
- feuille « Résultats » : même tableau que services.results_table ; les 4 colonnes des coefficients
  sont des formules (P = Heures/an total de la ligne, % = feuille Paramètres) :
    h/an correctif   = P × %correctif / 100
    h/an conduite    = P × %conduite / 100
    h/an encadrement = (P + correctif + conduite) × %encadrement / 100
    h/an GMAO        = (P + correctif + conduite) × %GMAO / 100
  et une ligne « Total » fait la somme (SUM) des heures/an et de ces 4 colonnes ;
- feuille « Paramètres » : les 4 pourcentages utilisés (cellules bleues, modifiables dans Excel)
  et leur base de calcul ;
- feuille « Avertissements » s'il y en a.
Changer un pourcentage ou une valeur « Heures/an total » dans Excel recalcule les colonnes et les totaux.
"""
from pathlib import Path

import pandas as pd
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

SHEET_RESULTS = "Résultats"
SHEET_PARAMS = "Paramètres"
FIRST_PARAM_ROW = 2  # B2 à B5 : un pourcentage par coefficient, dans l'ordre de k_fields

INPUT_FONT = Font(color="0000FF", bold=True)      # convention « cellule à saisir » : texte bleu
INPUT_FILL = PatternFill("solid", fgColor="DDEBF7")
BOLD = Font(bold=True)
TOTAL_FILL = PatternFill("solid", fgColor="F2F2F2")
NUMBER_FORMAT = "0.00"

DECISION_COLORS = {"Auto (accepté)": "E8F5E9", "Validé à la main": "E3F2FD", "Nouvel équipement créé": "E3F2FD",
                   "Nouvel équipement à créer": "FFEBEE", "Non validé": "FFF3E0"}
WIDTHS = {"Nom équipement du client": 40, "Équipement (base)": 45, "Niveaux de maintenance": 18,
          "ID": 16, "Décision": 24, "Sous-traité": 11, "Qté": 8}


def export_results(S, session, k_fields, percentages, alerts, k_base) -> Path:
    """Écrit exports/<session>_resultats.xlsx et renvoie son chemin.

    S           : le module services (gen_sans_fdv/services.py).
    k_fields    : [(clé session, libellé affiché, nom dans services)], dans l'ordre de services.K_PARAMETRES.
    percentages : {clé session: pourcentage utilisé ou None}.
    alerts      : messages de la feuille Avertissements.
    k_base      : nom du coefficient -> base de calcul affichée dans la feuille Paramètres.
    """
    # Valeurs calculées avec les mêmes coefficients que la page (servent seulement de contrôle :
    # les colonnes des coefficients sont réécrites en formules juste après).
    k = {"valeurs": {name: (percentages.get(key) or 0) / 100 for key, _, name in k_fields}}
    df = S.results_table(session, k)
    k_columns = {name: col for name, col, _ in S.K_PARAMETRES}

    S.EXPORTS_DIR.mkdir(exist_ok=True)
    path = S.EXPORTS_DIR / f"{session['id']}_resultats.xlsx"
    with pd.ExcelWriter(path, engine="openpyxl") as w:
        df.to_excel(w, index=False, sheet_name=SHEET_RESULTS)
        _write_parameters(w.book.create_sheet(SHEET_PARAMS), k_fields, percentages, k_base)
        ws = w.sheets[SHEET_RESULTS]
        _style_results(ws, df, S.DECISION_NON_PRIS)
        if len(df):
            _write_formulas(ws, df, S.COL_HEURES_TOTAL,
                            [(k_columns[name], name in S.K_SUR_PREVENTIF) for _, _, name in k_fields])
        if alerts:
            pd.DataFrame({"Avertissements": alerts}).to_excel(w, index=False, sheet_name="Avertissements")
            wa = w.sheets["Avertissements"]
            wa.column_dimensions["A"].width = 90
            wa["A1"].font = BOLD
        w.book.calculation.fullCalcOnLoad = True  # Excel calcule les formules à l'ouverture
    return path


PARAM_HEADERS = ["Coefficient", "Pourcentage (%)", "Appliqué à", "Remarque"]


def _write_parameters(wp, k_fields, percentages, k_base):
    """Feuille Paramètres : libellé en A, pourcentage utilisé en B (bleu), base de calcul en C, remarque en D."""
    for col, title in zip("ABCD", PARAM_HEADERS):
        wp[f"{col}1"] = title
        wp[f"{col}1"].font = BOLD
    for i, (key, label, name) in enumerate(k_fields):
        r = FIRST_PARAM_ROW + i
        pct = percentages.get(key)
        wp.cell(row=r, column=1, value=label)
        cell = wp.cell(row=r, column=2, value=pct if pct else None)  # vide = compté 0 par Excel
        cell.font, cell.fill, cell.number_format = INPUT_FONT, INPUT_FILL, "0.##"
        wp.cell(row=r, column=3, value=k_base(name))
        if not pct:
            wp.cell(row=r, column=4, value="non renseigné : compté 0")
    note = FIRST_PARAM_ROW + len(k_fields) + 1
    wp.cell(row=note, column=1, value="Modifiez les cellules bleues : les colonnes des coefficients et les "
                                      f"totaux de la feuille {SHEET_RESULTS} se recalculent.").font = Font(italic=True)
    for col, width in zip("ABCD", (22, 18, 34, 28)):
        wp.column_dimensions[col].width = width


def _style_results(ws, df, non_pris):
    """Même présentation que services.export_results : en-tête gras, volets en C2, couleurs « Décision »."""
    ws.freeze_panes = "C2"
    for cell in ws[1]:
        cell.font = BOLD
    for i, col in enumerate(df.columns, start=1):
        ws.column_dimensions[get_column_letter(i)].width = WIDTHS.get(col, 16)
    if not len(df):
        return
    ws.auto_filter.ref = f"A1:{get_column_letter(len(df.columns))}{len(df) + 1}"  # sans la ligne Total
    grey = PatternFill("solid", fgColor="EEEEEE")
    status_col = df.columns.get_loc("Décision") + 1
    for r in range(2, len(df) + 2):
        c = ws.cell(row=r, column=status_col)
        if c.value == non_pris:  # toute la ligne en gris
            for cc in ws[r]:
                cc.fill = grey
        elif c.value in DECISION_COLORS:
            c.fill = PatternFill("solid", fgColor=DECISION_COLORS[c.value])


def _write_formulas(ws, df, col_total, k_cols):
    """Colonnes des coefficients en formules (références absolues vers Paramètres) et ligne Total en SUM().

    k_cols : [(colonne, appliqué au préventif seul ?)], dans l'ordre des lignes de Paramètres.
    Les coefficients sur « préventif + correctif + conduite » reprennent les cellules correctif et
    conduite de la même ligne (celles appliquées au préventif seul).
    """
    cols = [col for col, _ in k_cols]
    letter = {col: get_column_letter(df.columns.get_loc(col) + 1) for col in [col_total] + cols}
    g = letter[col_total]
    on_p = [letter[col] for col, sur_p in k_cols if sur_p]
    last = len(df) + 1
    for r in range(2, last + 1):
        ws[f"{g}{r}"].number_format = NUMBER_FORMAT
        somme = "(" + "+".join([f"${g}{r}"] + [f"{c}{r}" for c in on_p]) + ")"
        for i, (col, sur_p) in enumerate(k_cols):
            param = f"'{SHEET_PARAMS}'!$B${FIRST_PARAM_ROW + i}"
            base = f"${g}{r}" if sur_p else somme
            cell = ws[f"{letter[col]}{r}"]
            # Ligne sans heures (équipement pas encore choisi) : cellule vide, comme sur la page
            cell.value = f'=IF(${g}{r}="","",{base}*{param}/100)'
            cell.number_format = NUMBER_FORMAT
    total = last + 1
    ws.cell(row=total, column=1, value="Total")
    for col in [col_total] + cols:
        cell = ws[f"{letter[col]}{total}"]
        cell.value = f"=SUM({letter[col]}2:{letter[col]}{last})"
        cell.number_format = NUMBER_FORMAT
    for cell in ws[total]:
        cell.font, cell.fill = BOLD, TOTAL_FILL
