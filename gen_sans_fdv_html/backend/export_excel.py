"""Export Excel des résultats pour la version HTML, avec formules.

Remplace services.export_results pour cette version : les coefficients K viennent de la session
(ceux saisis sur les pages Valider et Résultats), jamais de la feuille Parametres de la base.

Fichier produit (exports/<session>_resultats.xlsx) :
- feuille « Résultats » : même tableau que services.results_table ; les 3 colonnes K sont des formules
  = Heures/an total de la ligne × pourcentage de la feuille Paramètres / 100, et une ligne « Total »
  fait la somme (SUM) des heures/an et des 3 colonnes K ;
- feuille « Paramètres » : les 3 pourcentages saisis (cellules bleues, modifiables dans Excel) ;
- feuille « Avertissements » s'il y en a.
Changer un pourcentage ou une valeur « Heures/an total » dans Excel recalcule les colonnes K et les totaux.
"""
from pathlib import Path

import pandas as pd
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

SHEET_RESULTS = "Résultats"
SHEET_PARAMS = "Paramètres"
FIRST_PARAM_ROW = 2  # B2, B3, B4 : un pourcentage par coefficient, dans l'ordre de k_fields

INPUT_FONT = Font(color="0000FF", bold=True)      # convention « cellule à saisir » : texte bleu
INPUT_FILL = PatternFill("solid", fgColor="DDEBF7")
BOLD = Font(bold=True)
TOTAL_FILL = PatternFill("solid", fgColor="F2F2F2")
NUMBER_FORMAT = "0.00"

DECISION_COLORS = {"Auto (accepté)": "E8F5E9", "Validé à la main": "E3F2FD", "Nouvel équipement créé": "E3F2FD",
                   "Nouvel équipement à créer": "FFEBEE", "Non validé": "FFF3E0"}
WIDTHS = {"Nom équipement du client": 40, "Équipement (base)": 45, "Niveaux de maintenance": 18,
          "ID": 16, "Décision": 24, "Sous-traité": 11, "Qté": 8}


def export_results(S, session, k_fields, percentages, alerts) -> Path:
    """Écrit exports/<session>_resultats.xlsx et renvoie son chemin.

    S           : le module services (gen_sans_fdv/services.py).
    k_fields    : [(clé session, libellé affiché, nom K dans services)], dans l'ordre des colonnes K.
    percentages : {clé session: pourcentage saisi ou None}.
    alerts      : messages de la feuille Avertissements.
    """
    # Valeurs calculées avec les mêmes coefficients que la page (servent seulement de contrôle :
    # les colonnes K sont réécrites en formules juste après).
    k = {"valeurs": {name: (percentages.get(key) or 0) / 100 for key, _, name in k_fields}}
    df = S.results_table(session, k)
    k_columns = {name: col for name, col, _ in S.K_PARAMETRES}

    S.EXPORTS_DIR.mkdir(exist_ok=True)
    path = S.EXPORTS_DIR / f"{session['id']}_resultats.xlsx"
    with pd.ExcelWriter(path, engine="openpyxl") as w:
        df.to_excel(w, index=False, sheet_name=SHEET_RESULTS)
        _write_parameters(w.book.create_sheet(SHEET_PARAMS), k_fields, percentages)
        ws = w.sheets[SHEET_RESULTS]
        _style_results(ws, df, S.DECISION_NON_PRIS)
        if len(df):
            _write_formulas(ws, df, S.COL_HEURES_TOTAL, [k_columns[name] for _, _, name in k_fields])
        if alerts:
            pd.DataFrame({"Avertissements": alerts}).to_excel(w, index=False, sheet_name="Avertissements")
            wa = w.sheets["Avertissements"]
            wa.column_dimensions["A"].width = 90
            wa["A1"].font = BOLD
        w.book.calculation.fullCalcOnLoad = True  # Excel calcule les formules à l'ouverture
    return path


def _write_parameters(wp, k_fields, percentages):
    """Feuille Paramètres : libellé en A, pourcentage saisi en B (bleu), remarque en C."""
    for col, title in zip("ABC", ["Coefficient K", "Pourcentage (%)", "Remarque"]):
        wp[f"{col}1"] = title
        wp[f"{col}1"].font = BOLD
    for i, (key, label, _) in enumerate(k_fields):
        r = FIRST_PARAM_ROW + i
        pct = percentages.get(key)
        wp.cell(row=r, column=1, value=label.replace(" / ", "/"))
        cell = wp.cell(row=r, column=2, value=pct if pct else None)  # vide = compté 0 par Excel
        cell.font, cell.fill, cell.number_format = INPUT_FONT, INPUT_FILL, "0.##"
        if not pct:
            wp.cell(row=r, column=3, value="non renseigné : compté 0")
    note = FIRST_PARAM_ROW + len(k_fields) + 1
    wp.cell(row=note, column=1, value="Modifiez les cellules bleues : les colonnes K et les totaux de la "
                                      f"feuille {SHEET_RESULTS} se recalculent.").font = Font(italic=True)
    wp.column_dimensions["A"].width = 32
    wp.column_dimensions["B"].width = 18
    wp.column_dimensions["C"].width = 28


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
    """Colonnes K en formules (références absolues vers Paramètres) et ligne Total en SUM()."""
    letter = {col: get_column_letter(df.columns.get_loc(col) + 1) for col in [col_total] + k_cols}
    g = letter[col_total]
    last = len(df) + 1
    for r in range(2, last + 1):
        ws[f"{g}{r}"].number_format = NUMBER_FORMAT
        for i, col in enumerate(k_cols):
            param = f"'{SHEET_PARAMS}'!$B${FIRST_PARAM_ROW + i}"
            cell = ws[f"{letter[col]}{r}"]
            # Ligne sans heures (équipement pas encore choisi) : cellule vide, comme sur la page
            cell.value = f'=IF(${g}{r}="","",${g}{r}*{param}/100)'
            cell.number_format = NUMBER_FORMAT
    total = last + 1
    ws.cell(row=total, column=1, value="Total")
    for col in [col_total] + k_cols:
        cell = ws[f"{letter[col]}{total}"]
        cell.value = f"=SUM({letter[col]}2:{letter[col]}{last})"
        cell.number_format = NUMBER_FORMAT
    for cell in ws[total]:
        cell.font, cell.fill = BOLD, TOTAL_FILL
