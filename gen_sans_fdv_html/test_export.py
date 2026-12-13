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
P = 100.0  # heures/an préventif de la ligne de test


def _table(session, k):
    """Deux lignes : une avec P h/an, une sans équipement (heures inconnues)."""
    hours = S.k_hours(P, k["valeurs"])
    return pd.DataFrame([
        [2, "CTA", "CVC-001", "Centrale", "N1", 1, P, *(round(hours[c], 2) for c in S.K_COLUMNS), "Non", "Auto (accepté)"],
        [3, "???", "", "", "", 1, None, *([None] * len(S.K_COLUMNS)), "Non", "Non validé"],
    ], columns=COLS)


class KHoursTest(unittest.TestCase):
    def test_ordre_et_bases(self):
        """Correctif et conduite × P ; encadrement et GMAO × (P + correctif + conduite)."""
        h = S.k_hours(100, {"coeff_correctif": 0.10, "coeff_conduite": 0.05,
                            "coeff_encadrement": 0.08, "coeff_GMAO": 0.05})
        self.assertEqual(list(h), ["h/an correctif", "h/an conduite", "h/an encadrement", "h/an GMAO"])
        self.assertAlmostEqual(h["h/an correctif"], 10)
        self.assertAlmostEqual(h["h/an conduite"], 5)
        self.assertAlmostEqual(h["h/an encadrement"], 115 * 0.08)  # 9,2
        self.assertAlmostEqual(h["h/an GMAO"], 115 * 0.05)         # 5,75

    def test_defauts_et_session(self):
        self.assertEqual(M._k_de_session({}), {"correctif": 10.0, "conduite": 5.0, "encadrement": 8.0, "gmao": 5.0})
        # Valeur enregistrée (même vide) prioritaire sur le défaut ; anciennes clés ignorées
        s = {"k": {"pilotage": 30.0, "correctif": 12.0, "gmao": None}}
        self.assertEqual(M._k_de_session(s), {"correctif": 12.0, "conduite": 5.0, "encadrement": 8.0, "gmao": None})
        self.assertEqual(M._k_pour_resultats(s)["valeurs"]["coeff_GMAO"], 0.0)


class ExportTest(unittest.TestCase):
    def export(self, k_session):
        session = {"id": "essai", "k": k_session}
        tmp = Path(tempfile.mkdtemp())
        with mock.patch.object(S, "EXPORTS_DIR", tmp), mock.patch.object(S, "results_table", side_effect=_table):
            path = export_excel.export_results(S, session, M.K_CHAMPS, M._k_de_session(session), ["alerte"], M.k_base)
        return load_workbook(path)

    def test_session_k_et_formules(self):
        wb = self.export({"correctif": 10.0, "conduite": 5.0, "encadrement": 8.0, "gmao": 5.0})
        wp, ws = wb["Paramètres"], wb["Résultats"]
        self.assertEqual([wp[f"B{r}"].value for r in (2, 3, 4, 5)], [10, 5, 8, 5])
        self.assertEqual([wp[f"C{r}"].value for r in (2, 3, 4, 5)],
                         [M.BASE_PREVENTIF, M.BASE_PREVENTIF, M.BASE_SOMME, M.BASE_SOMME])
        self.assertEqual(wp["A5"].value, "GMAO (%)")
        self.assertEqual(wp["B2"].font.color.rgb[-6:], "0000FF")
        header = [c.value for c in ws[1]]
        self.assertEqual(header[7:11], ["h/an correctif", "h/an conduite", "h/an encadrement", "h/an GMAO"])
        g, cor, con, enc, gm = ("ABCDEFGHIJKLMNOP"[header.index(c)] for c in [S.COL_HEURES_TOTAL, *S.K_COLUMNS])
        self.assertEqual(ws[f"{cor}2"].value, f"=IF(${g}2=\"\",\"\",${g}2*'Paramètres'!$B$2/100)")
        self.assertEqual(ws[f"{con}2"].value, f"=IF(${g}2=\"\",\"\",${g}2*'Paramètres'!$B$3/100)")
        self.assertEqual(ws[f"{enc}2"].value, f"=IF(${g}2=\"\",\"\",(${g}2+{cor}2+{con}2)*'Paramètres'!$B$4/100)")
        self.assertEqual(ws[f"{gm}3"].value, f"=IF(${g}3=\"\",\"\",(${g}3+{cor}3+{con}3)*'Paramètres'!$B$5/100)")
        # Ligne Total : SUM sur les 2 lignes de données, filtre sans la ligne Total
        self.assertEqual(ws["A4"].value, "Total")
        self.assertEqual(ws[f"{g}4"].value, f"=SUM({g}2:{g}3)")
        self.assertEqual(ws[f"{gm}4"].value, f"=SUM({gm}2:{gm}3)")
        self.assertTrue(ws.auto_filter.ref.endswith("3"))
        self.assertTrue(wb.calculation.fullCalcOnLoad)

    def test_k_vide(self):
        wb = self.export({"correctif": 10.0, "conduite": None})
        wp = wb["Paramètres"]
        self.assertIsNone(wp["B3"].value)  # vide = 0 pour Excel, pas de texte qui casserait les formules
        self.assertIn("non renseigné", wp["D3"].value)
        self.assertEqual(wp["B4"].value, 8)  # pas encore saisi : valeur par défaut

    def test_base_jamais_lue(self):
        with mock.patch.object(S, "k_parameters", side_effect=AssertionError("Parametres lue")):
            self.export({"correctif": 10.0})


if __name__ == "__main__":
    unittest.main()
