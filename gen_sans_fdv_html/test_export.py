"""Vérifie l'export Excel de la version HTML (backend/export_excel.py).

Lancer, depuis gen_sans_fdv_html :  py -m unittest test_export -v
Le fichier est écrit dans un dossier temporaire ; la base n'est pas lue (results_table est simulé).
"""
import tempfile
import unittest
from pathlib import Path
from unittest import mock

import pandas as pd
from openpyxl import load_workbook

from backend import main as M
from backend import export_excel

S = M.S
COLS = ["Ligne client", "Nom équipement du client", "ID", "Équipement (base)", "Niveaux de maintenance",
        S.COL_QTE, S.COL_HEURES_TOTAL, *S.K_COLUMNS, "Sous-traité", "Décision"]


def _table(session, k):
    """Deux lignes : une avec 9,22 h/an, une sans équipement (heures inconnues)."""
    v = k["valeurs"]
    return pd.DataFrame([
        [2, "CTA", "CVC-001", "Centrale", "N1", 1, 9.22,
         *(round(9.22 * v[n], 2) for n, _, _ in S.K_PARAMETRES), "Non", "Auto (accepté)"],
        [3, "???", "", "", "", 1, None, None, None, None, "Non", "Non validé"],
    ], columns=COLS)


class ExportTest(unittest.TestCase):
    def export(self, k_session):
        session = {"id": "essai", "k": k_session}
        tmp = Path(tempfile.mkdtemp())
        with mock.patch.object(S, "EXPORTS_DIR", tmp), mock.patch.object(S, "results_table", side_effect=_table):
            path = export_excel.export_results(S, session, M.K_CHAMPS, M._k_de_session(session), ["alerte"])
        return load_workbook(path)

    def test_session_k_et_formules(self):
        wb = self.export({"pilotage": 30.0, "maitrise_site": 20.0, "methode": 30.0})
        wp, ws = wb["Paramètres"], wb["Résultats"]
        self.assertEqual([wp[f"B{r}"].value for r in (2, 3, 4)], [30, 20, 30])
        self.assertEqual(wp["A3"].value, "Maîtrise de site (%)")
        self.assertEqual(wp["B2"].font.color.rgb[-6:], "0000FF")
        header = [c.value for c in ws[1]]
        g = "ABCDEFGHIJKLMNOP"[header.index(S.COL_HEURES_TOTAL)]
        k_letters = ["ABCDEFGHIJKLMNOP"[header.index(c)] for c in S.K_COLUMNS]
        self.assertEqual(ws[f"{k_letters[0]}2"].value, f"=IF(${g}2=\"\",\"\",${g}2*'Paramètres'!$B$2/100)")
        self.assertEqual(ws[f"{k_letters[2]}3"].value, f"=IF(${g}3=\"\",\"\",${g}3*'Paramètres'!$B$4/100)")
        # Ligne Total : SUM sur les 2 lignes de données, filtre sans la ligne Total
        self.assertEqual(ws["A4"].value, "Total")
        self.assertEqual(ws[f"{g}4"].value, f"=SUM({g}2:{g}3)")
        self.assertEqual(ws[f"{k_letters[1]}4"].value, f"=SUM({k_letters[1]}2:{k_letters[1]}3)")
        self.assertTrue(ws.auto_filter.ref.endswith("3"))
        self.assertTrue(wb.calculation.fullCalcOnLoad)
        # Ce que donneront les formules : 9,22 × 30/20/30 %
        pct = [wp[f"B{r}"].value for r in (2, 3, 4)]
        self.assertEqual([round(9.22 * p / 100, 2) for p in pct], [2.77, 1.84, 2.77])

    def test_k_vide(self):
        wb = self.export({"pilotage": 30.0, "maitrise_site": None, "methode": None})
        wp = wb["Paramètres"]
        self.assertIsNone(wp["B3"].value)  # vide = 0 pour Excel, pas de texte qui casserait les formules
        self.assertIn("non renseigné", wp["C3"].value)

    def test_base_jamais_lue(self):
        with mock.patch.object(S, "k_parameters", side_effect=AssertionError("Parametres lue")):
            self.export({"pilotage": 10.0})


if __name__ == "__main__":
    unittest.main()
