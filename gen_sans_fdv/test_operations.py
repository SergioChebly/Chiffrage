"""Vérifie l'ajout d'opérations à un équipement qui existe déjà (sans créer de nouveau libellé).

Lancer :  py -m unittest test_operations -v
Le test travaille sur une copie de la base dans un dossier temporaire : la vraie base n'est
jamais modifiée (elle est seulement lue ; fermez-la dans Excel).
"""
import shutil
import tempfile
import unittest
from pathlib import Path
from unittest import mock

import pandas as pd

import services as S

REAL_BASE = Path(S.BASE)


def _op(texte, niveau=2, temps=1.5, periode=None):
    return {"operation": texte, "niveau": niveau, "temps_h": temps, "periode_standard": None,
            "periode_particuliere": periode or S.base_data()["frequences"][0], "intervenants": ["Équipe"]}


class AddOperationsTest(unittest.TestCase):
    def setUp(self):
        self.tmp = Path(tempfile.mkdtemp())
        self.base = self.tmp / REAL_BASE.name
        shutil.copy(REAL_BASE, self.base)  # copy (et non copy2) : nouvelle date, donc cache relu
        self.patches = [mock.patch.object(S, "BASE", self.base),
                        mock.patch.object(S, "SESSIONS_DIR", self.tmp / "sessions")]
        for p in self.patches:
            p.start()
        S._cache.clear()
        S._save_session({"id": "essai", "client": "Essai", "lignes": [
            {"ligne": n, "nom": f"Nom client {n}", "decision": S.NOUVEAU, "candidats": [],
             "choix": {"id": None, "type": S.CHOIX_NOUVEAU}} for n in (1, 2)]})

    def tearDown(self):
        for p in self.patches:
            p.stop()
        S._cache.clear()
        shutil.rmtree(self.tmp, ignore_errors=True)

    def _equipment_with_operations(self):
        g = S.base_data()["gammes"]
        return g["ID equipement"].value_counts().index[0]

    def _sheet(self, name):
        return pd.read_excel(self.base, sheet_name=name)

    def test_libelle_existant_reconnu(self):
        eq_id = self._equipment_with_operations()
        label = S.base_data()["labels"][eq_id]
        self.assertEqual(S.find_equipment_by_label(f"  {label.upper()} "), eq_id)
        self.assertIsNone(S.find_equipment_by_label("Équipement qui n'existe nulle part 12345"))
        self.assertIsNone(S.find_equipment_by_label(""))

    def test_ajout_sans_nouveau_libelle(self):
        eq_id = self._equipment_with_operations()
        n_equip, n_gammes = len(self._sheet("Equipements")), len(self._sheet("Gammes"))
        avant = S.equipment_info(eq_id)["heures"]["total"]
        ops = [_op("Contrôle ajouté par le test A"), _op("Contrôle ajouté par le test B", niveau=1)]

        res = S.add_operations(eq_id, ops, user="test", session_id="essai", lines=[1, 2],
                               expected_mtime=S.base_mtime())

        self.assertEqual(res["id"], eq_id)
        self.assertEqual(res["operations"], 2)
        self.assertEqual(len(self._sheet("Equipements")), n_equip, "aucun équipement ne doit être créé")
        gammes = self._sheet("Gammes")
        self.assertEqual(len(gammes), n_gammes + 2)
        nouvelles = gammes.tail(2)
        self.assertEqual(nouvelles["ID equipement"].tolist(), [eq_id, eq_id])
        self.assertEqual(nouvelles["Operation"].tolist(), [o["operation"] for o in ops])
        self.assertTrue(nouvelles["ID operation"].is_unique)
        self.assertFalse(set(nouvelles["ID operation"]) & set(gammes["ID operation"].iloc[:-2]))
        self.assertAlmostEqual(S.equipment_info(eq_id)["heures"]["total"], avant + res["heures"]["total"], places=6)
        self.assertTrue(list((self.tmp / "sauvegardes").glob("*.xlsx")), "sauvegarde attendue avant écriture")

        session = S.load_session("essai")
        for line in session["lignes"]:
            self.assertEqual(line["choix"]["id"], eq_id)
            self.assertEqual(line["choix"]["type"], S.CHOIX_AUTRE)
            self.assertEqual(line["choix"]["operations_ajoutees"], 2)

    def test_refus(self):
        eq_id = self._equipment_with_operations()
        existante = S.equipment_operations(eq_id).dropna(subset=["Opération", "Niveau"]).iloc[0]
        n_gammes = len(self._sheet("Gammes"))
        cas = {
            "doublon": (eq_id, [_op(str(existante["Opération"]).lower(), niveau=int(existante["Niveau"]))]),
            "équipement inconnu": ("XXX-ZZZ-99", [_op("Contrôle")]),
            "aucun équipement": (None, [_op("Contrôle")]),
            "aucune opération": (eq_id, []),
            "sans niveau": (eq_id, [_op("Contrôle", niveau=None)]),
        }
        for nom, (eid, ops) in cas.items():
            with self.subTest(nom), self.assertRaises(S.ValidationError):
                S.add_operations(eid, ops)
        self.assertEqual(len(self._sheet("Gammes")), n_gammes, "rien ne doit être écrit en cas de refus")

    def test_creation_refusee_si_le_libelle_existe(self):
        eq_id = self._equipment_with_operations()
        d = S.base_data()
        with self.assertRaises(S.ValidationError) as ctx:
            S.create_equipment(d["labels"][eq_id], S.base_lists()["lots"][0], S.base_lists()["types"][0],
                               [_op("Contrôle")])
        self.assertTrue(any("Ajouter des opérations" in m for m in ctx.exception.messages))


if __name__ == "__main__":
    unittest.main()
