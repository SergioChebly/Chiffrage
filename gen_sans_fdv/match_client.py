"""Matching d'un fichier client quelconque contre la base.
"""
import argparse
import sys
from pathlib import Path

import pandas as pd

from engine import DEFAULT_BASE, NON_PRIS, TOP_N, MatchingEngine
from normalize import normalize

COLORS = {"Auto": "C6EFCE", "À valider": "FFEB9C", "Nouveau": "FFC7CE", "Vide": "EDEDED"}


def find_column(df, wanted):
    """Retrouve la colonne même si la casse, les accents ou les espaces diffèrent."""
    if wanted in df.columns:
        return wanted
    key = normalize(wanted, abbrevs={})
    for col in df.columns:
        if normalize(str(col), abbrevs={}) == key:
            return col
    raise SystemExit(
        f"Colonne « {wanted} » introuvable. Colonnes disponibles :\n  - "
        + "\n  - ".join(str(c) for c in df.columns)
    )


def build_results(engine, names, row_numbers):
    rows = []
    for row_num, name in zip(row_numbers, names):
        r = engine.match(name)
        line = {"Ligne": row_num, "Nom client": name, "Nom normalisé": r["nom_normalise"]}
        for k in range(TOP_N):
            cand = r["candidats"][k] if k < len(r["candidats"]) else ("", "", None)
            line[f"ID {k + 1}"], line[f"Libellé {k + 1}"], line[f"Score {k + 1}"] = cand
        line["Décision"] = r["decision"]
        line["Motif"] = r["motif"]
        line["Score texte 1"] = r["score_texte"]   # score sans bonus de taille (sert à learn.py)
        line["ID validé"] = None                   # à remplir : un ID, "Nouveau" ou "NON PRIS EN COMPTE"
        line["Validé par"] = None
        rows.append(line)
    return pd.DataFrame(rows)


def write_excel(df, out_path, valid_ids):
    from openpyxl.styles import Font, PatternFill
    from openpyxl.utils import get_column_letter
    from openpyxl.worksheet.datavalidation import DataValidation

    with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Matching")
        ws = writer.sheets["Matching"]
        ws.freeze_panes = "D2"
        ws.auto_filter.ref = ws.dimensions
        for cell in ws[1]:
            cell.font = Font(bold=True)
        widths = {"Ligne": 7, "Nom client": 40, "Nom normalisé": 40, "Décision": 12, "Motif": 40,
                  "ID validé": 14, "Validé par": 14}
        for idx, col in enumerate(df.columns, start=1):
            w = widths.get(col, 38 if col.startswith("Libellé") else 12)
            ws.column_dimensions[get_column_letter(idx)].width = w
        dec_col = df.columns.get_loc("Décision") + 1
        for row in range(2, len(df) + 2):
            cell = ws.cell(row=row, column=dec_col)
            color = COLORS.get(cell.value)
            if color:
                cell.fill = PatternFill("solid", fgColor=color)

        # Liste déroulante "ID validé" : "Nouveau", "NON PRIS EN COMPTE" + IDs de la base, feuille cachée
        lists = writer.book.create_sheet("Listes")
        choices = ["Nouveau", NON_PRIS] + sorted(valid_ids)
        for i, value in enumerate(choices, start=1):
            lists.cell(row=i, column=1, value=value)
        lists.sheet_state = "hidden"
        col = get_column_letter(df.columns.get_loc("ID validé") + 1)
        dv = DataValidation(type="list", formula1=f"=Listes!$A$1:$A${len(choices)}", allow_blank=True,
                            showErrorMessage=True, errorTitle="ID inconnu",
                            error="Choisissez un ID de la base, « Nouveau » ou « NON PRIS EN COMPTE ».")
        dv.add(f"{col}2:{col}{max(len(df) + 1, 2)}")
        ws.add_data_validation(dv)
        input_fill = PatternFill("solid", fgColor="DDEBF7")
        for name in ("ID validé", "Validé par"):
            c = df.columns.get_loc(name) + 1
            ws.cell(row=1, column=c).fill = input_fill
            for row in range(2, len(df) + 2):
                ws.cell(row=row, column=c).fill = input_fill


def main(argv=None):
    p = argparse.ArgumentParser(description="Associe chaque équipement d'une liste client à un ID de la base.")
    p.add_argument("fichier_client", help="Fichier Excel du client")
    p.add_argument("colonne", help="Nom de la colonne contenant les noms d'équipements")
    p.add_argument("--sheet", default=0, help="Feuille à lire (par défaut : la première)")
    p.add_argument("--header-row", type=int, default=1, help="Ligne Excel des en-têtes (par défaut : 1)")
    p.add_argument("--base", default=str(DEFAULT_BASE), help="Base équipements (par défaut : gamme_v3.xlsx)")
    p.add_argument("--out", default="resultat_matching.xlsx", help="Fichier résultat")
    args = p.parse_args(argv)

    client = pd.read_excel(args.fichier_client, sheet_name=args.sheet, header=args.header_row - 1)
    col = find_column(client, args.colonne)
    names = client[col].tolist()
    row_numbers = [i + args.header_row + 1 for i in range(len(client))]  # n° de ligne dans Excel

    engine = MatchingEngine(args.base)
    df = build_results(engine, names, row_numbers)

    out = Path(args.out)
    if out.resolve() in {Path(args.base).resolve(), Path(args.fichier_client).resolve()}:
        raise SystemExit("Le fichier résultat ne peut pas écraser la base ou le fichier client.")
    try:
        write_excel(df, out, engine.index.labels.keys())
    except PermissionError:
        raise SystemExit(f"Impossible d'écrire {out} : fermez-le dans Excel puis relancez.")

    counts = df["Décision"].value_counts()
    print(f"{len(df)} lignes traitées -> {out}")
    for dec in ("Auto", "À valider", "Nouveau", "Vide"):
        if dec in counts:
            print(f"  {dec:10} {counts[dec]}")


if __name__ == "__main__":
    sys.exit(main())
