"""Vérifie les heures de 3 équipements contre des valeurs calculées à la main depuis la feuille Gammes.

Lancer :  py -m unittest test_heures -v
La base n'est que lue. Si les gammes de ces 3 équipements sont modifiées, refaire les calculs ci-dessous.
Passages par an : Annuel = 1, Trimestriel = 4, Mensuel = 12, Hebdomadaire = 52.
"""
import tempfile
import unittest
from pathlib import Path
from unittest import mock

import openpyxl
import pandas as pd

import services as S

# ID -> (temps unitaire N0..N4, h/an N0..N4, h/an sans niveau, h/an total, h/an Sous-traitant)
ATTENDU = {
    # N1 : 0,03 + 0,08 (hebdo, Équipe) = 0,11 ; x52 = 5,72
    # N2 : 0,08 (hebdo, Équipe) ; x52 = 4,16
    # N3 : 0,20 (mensuel) et N4 : 0,17 (trimestriel) : 100 % sous-traités, donc exclus
    # Sous-traitant : 0,20x12 + 0,17x4 = 3,08
    "PLB-OSM-01": ([0, 0.11, 0.08, 0, 0],
                   [0, 5.72, 4.16, 0, 0],
                   0, 9.88, 3.08),
    # Temps tels que saisis (certains sont des minutes / 60, ex. 1/60 = 0,0166666667)
    # N0 : 0,0166666667 + 0,083 + 0,033333 (trim.) = 0,1329996667 ; x4 = 0,5319986667
    # N1 : 0,0333333333 (trim.) + 0,017 (annuel) = 0,0503333333 ; h/an 0,1333333333 + 0,017 = 0,1503333333
    # N2 : 0,33 + 3 + 2 (annuel) = 5,33 ; h/an 5,33
    # N3 : annuel 0,083333 + 0,083333 + 0,6666666667 + 0,1666666667 = 0,9999993333 ; trim. 0,0916666667
    #      unitaire 1,0916660000 ; h/an 0,9999993333 + 0,3666666666 = 1,3666659999
    # Sans niveau : thermographie 5 h (annuel)
    # Total : 0,5319986667 + 0,1503333333 + 5,33 + 1,3666659999 + 5 = 12,3789979999
    "CFO-TGB-01": ([0.1329996667, 0.0503333333, 5.33, 1.0916660000, 0],
                   [0.5319986667, 0.1503333333, 5.33, 1.3666659999, 0],
                   5.0, 12.3789979999, 0),
    # Tout est trimestriel. N2 internes : 0,12 + 0,20 (Équipe) + 0,25 (Équipe + Sous-traitant) = 0,57 ; x4 = 2,28
    # N2 0,15 / 0,17 / 0,22, thermographie 0,20 et N3 0,25 : 100 % sous-traités, donc exclus
    # Sous-traitant : (0,15 + 0,17 + 0,22 + 0,20 + 0,25 + 0,25) x4 = 4,96
    "CFO-TRA-01": ([0, 0, 0.57, 0, 0],
                   [0, 0, 2.28, 0, 0],
                   0, 2.28, 4.96),
}


class TestHeures(unittest.TestCase):
    def test_trois_equipements(self):
        for eq_id, (unitaire, par_niveau, sans_niveau, total, sous_traitant) in ATTENDU.items():
            with self.subTest(equipement=eq_id):
                h = S.equipment_info(eq_id)["heures"]
                for n in S.NIVEAUX:
                    self.assertAlmostEqual(h["unitaire"][n], unitaire[n], places=6, msg=f"unitaire N{n}")
                    self.assertAlmostEqual(h["par_niveau"][n], par_niveau[n], places=6, msg=f"h/an N{n}")
                self.assertAlmostEqual(h["sans_niveau"], sans_niveau, places=6)
                self.assertAlmostEqual(h["total"], total, places=6)
                self.assertAlmostEqual(h["Sous-traitant"], sous_traitant, places=6)

    def test_export(self):
        """Colonnes par niveau et avertissements dans le fichier Excel (dossiers temporaires)."""
        k = {"valeurs": {"coeff_correctif": 0.1, "coeff_conduite": 0.0, "coeff_encadrement": 0.0, "coeff_GMAO": 0.0},
             "alertes": ["Coefficient coeff_conduite non renseigné dans Parametres : heures = 0"]}
        session = {"lignes": [{"ligne": 2, "nom": "Osmoseur", "decision": S.AUTO,
                               "choix": {"id": "PLB-OSM-01", "type": S.CHOIX_AUTO}}]}
        with tempfile.TemporaryDirectory() as tmp, \
                mock.patch.object(S, "EXPORTS_DIR", Path(tmp)), \
                mock.patch.object(S, "load_session", return_value=session), \
                mock.patch.object(S, "k_parameters", return_value=k):
            path = S.export_results("essai")
            row = pd.read_excel(path, sheet_name="Résultats").iloc[0]
            wb = openpyxl.load_workbook(path)
            alerts = [c.value for c in wb["Avertissements"]["A"]]
        self.assertAlmostEqual(row["Temps unitaire N1 (h)"], 0.11)
        self.assertAlmostEqual(row["Total h/an N1"], 5.72)
        self.assertAlmostEqual(row["Temps unitaire N4 (h)"], 0)
        self.assertAlmostEqual(row["Heures/an total"], 9.88)
        self.assertAlmostEqual(row["h/an correctif"], 0.99)
        self.assertEqual(alerts[1:1 + len(k["alertes"])], k["alertes"])

    def test_alertes_coefficients(self):
        """Vide ou illisible : un message chacun ; un 0 saisi volontairement : aucun."""
        params = pd.DataFrame({"Nom": ["coeff_correctif", "coeff_conduite", "coeff_encadrement", "coeff_GMAO"],
                               "Valeur": [0, None, "abc", 0.05]})
        with mock.patch.object(S, "_read_sheet", return_value=params), mock.patch.dict(S._cache, clear=True):
            k = S.k_parameters(add_missing=False)
        self.assertEqual(k["alertes"], [
            "Coefficient coeff_conduite non renseigné dans Parametres : heures = 0",
            "Coefficient coeff_encadrement illisible (« abc ») dans Parametres : heures = 0"])


if __name__ == "__main__":
    unittest.main()
