"""Vérifie les pages FDV : saisies, fichier Excel rempli, recalcul, enregistrement et chargement.

Lancer, depuis gen_avec_fdv_html :  py -m unittest test_fdv -v
Le matching est simulé et tout est écrit dans un dossier temporaire. Les tests de recalcul sont ignorés
si LibreOffice est absent.
"""
import json
import tempfile
import unittest
from io import BytesIO
from pathlib import Path
from unittest import mock

import pandas as pd
from fastapi import UploadFile
from openpyxl import load_workbook

from backend import fdv_api as A
from backend import fdv_calcul as C
from backend import fdv_schema as F
from backend import main as M

try:
    C.trouve_soffice()
    LO = True
except C.LibreOfficeAbsent:
    LO = False


def ligne(i, eq, n1, decision="Auto (accepté)", nom="Équipement", sous_traite="Non"):
    """Une ligne de l'export actuel (28 colonnes, avec les 4 coefficients)."""
    valeurs = dict.fromkeys([t for _, t in C.colonnes_equipements()], 0)
    valeurs.update({"Ligne client": i, "Nom équipement du client": nom, "ID": eq, "Équipement (base)": eq, "Qté": 2,
                    "Niveaux de maintenance": "N1", "Heures/an total": n1, "Total h/an N1": n1,
                    "h/an correctif": 999, "h/an conduite": 999, "h/an encadrement": 999, "h/an GMAO": 999,
                    "Sous-traité": sous_traite, "Décision": decision})
    return valeurs


LIGNES = [ligne(2, "CVC-CTA-01", 100, nom="=1+1"), ligne(3, "CFO-TGB-01", 50, decision="Non validé"),
          ligne(4, "", None, decision="Non validé"), ligne(5, "PIS-PIS-01", 30), ligne(6, "CVC-CTA-02", 40, sous_traite="Oui")]


class Base(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.tmp = Path(tmp.name)
        for cible, nom, valeur in ((A, "DOSSIER", self.tmp / "chiffrages"),
                                   (M.S, "load_session", lambda sid: {"id": sid, "client": "Client / Test"}),
                                   (M.S, "results_table", lambda s, k: pd.DataFrame(LIGNES))):
            p = mock.patch.object(cible, nom, valeur)
            p.start()
            self.addCleanup(p.stop)
        self.routes = {r.name: r.endpoint for r in A.creer_router(M.S, M._lock, M.jsonable, M._k_de_session).routes}
        self.id = self.routes["depuis_session"](A.Depuis(session_id="essai"))["id"]

    def saisir(self, **entrees):
        return self.routes["saisir"](self.id, A.Saisies(entrees=entrees.pop("e")))

    def lire(self):
        return self.routes["lire"](self.id)


class SchemaTest(unittest.TestCase):
    def test_aucune_saisie_sur_une_formule(self):
        """Seules exceptions : constantes (=88) et grille des niveaux par lot (choix « comme le niveau »)."""
        wb = F.Classeur()
        for key, f in F.schema()["fields"].items():
            if key not in (F.MARCHE, F.PRESTATIONS) and f["default"] != F.AUTO:
                self.assertFalse(wb.formule(*key.rsplit("!", 1)), key)

    def test_coefficients_recommandes(self):
        d = F.defauts()
        self.assertEqual([d[f"Info CDC!C{r}"] for r in range(46, 50)], [0.1, 0.05, 0.08, 0.05])

    def test_controles(self):
        for key, v in (("Info CDC!C46", "dix"), ("Info CDC!C46", -0.1), ("Info CDC!C46", 1.5), ("Info CDC!H9", "Château"),
                       ("FDV!M75", 1), ("Info CDC!C9", "demain"), (F.PRESTATIONS, [{"id": "X", "categorie": "Autre"}])):
            with self.assertRaises(ValueError, msg=(key, v)):
                F.controle(key, v)
        with self.assertRaises(ValueError):
            F.controle_ensemble({"FDV!B72": 0.9, "FDV!B73": 0.1})


class ChiffrageTest(Base):
    def test_colonnes_rangees_selon_le_template(self):
        """L'export a 28 colonnes : Sous-traité et Décision doivent rester en Z et AA, W à Y en formules."""
        dest = self.tmp / "x.xlsx"
        ch = A._charge(self.id)
        C.remplit(ch["entrees"], ch["lignes"], dest)
        ws = load_workbook(dest)["equipements"]
        self.assertEqual((ws["Z1"].value, ws["AA1"].value), ("Sous-traité", "Décision"))
        self.assertEqual((ws["Z6"].value, ws["AA3"].value), ("Oui", "Non validé"))
        self.assertIn("K_pilot_pct", ws["W2"].value)
        self.assertEqual((ws["B2"].value, ws["B2"].data_type), ("=1+1", "s"))  # texte du client, pas une formule

    def test_template_preserve(self):
        dest = self.tmp / "x.xlsx"
        self.saisir(e={"Info CDC!H21": "Non", F.MARCHE: "multi"})
        ch = A._charge(self.id)
        C.remplit(ch["entrees"], ch["lignes"], dest)
        a, b = load_workbook(F.TEMPLATE), load_workbook(dest)
        self.assertEqual(sorted(a.defined_names), sorted(b.defined_names))
        self.assertEqual(len(b["Récapitulatif"]._charts), 3)
        for ws in a:
            self.assertEqual([str(d.sqref) for d in ws.data_validations.dataValidation],
                             [str(d.sqref) for d in b[ws.title].data_validations.dataValidation])
        self.assertEqual((b["Info CDC"]["H21"].value, b["Info CDC"]["H22"].value), ("Non", "=Niveau1"))
        self.assertEqual((b["FDV"]["F4"].value, b["FDV"]["F5"].value), (None, "X"))
        self.assertEqual(b["Hypotheses"]["B40"].value, "=88")  # valeur non modifiée : cellule intacte

    def test_choix_masques(self):
        self.saisir(e={"Paramètres!B17": "Oui", "Paramètres!B40": 0.07})
        dest = self.tmp / "x.xlsx"
        ch = A._charge(self.id)
        C.remplit(ch["entrees"], ch["lignes"], dest)
        ws = load_workbook(dest)["Paramètres"]
        self.assertEqual((ws["B17"].value, ws["B40"].value), ("Non", None))
        self.assertEqual(self.lire()["entrees"]["Paramètres!B40"], 0.07)

    def test_enregistrer_puis_charger(self):
        self.saisir(e={"FDV!J12": 61.5, "Info CDC!C9": "2027-01-01", "Info CDC!H22": "Non",
                       F.PRESTATIONS: [{"id": "CVC-CTA-01", "categorie": "Consommable", "montant": 10}]})
        fichier = self.routes["projet"](self.id).body
        self.assertNotIn("valeurs", json.loads(fichier))
        nouveau = self.routes["charger"](UploadFile(BytesIO(fichier)))
        self.assertNotEqual(nouveau["id"], self.id)
        a, b = A._charge(self.id), A._charge(nouveau["id"])
        self.assertEqual((a["entrees"], a["lignes"]), (b["entrees"], b["lignes"]))

    def test_fichier_refuse(self):
        for contenu in (b"rien", b"{}", b'{"format": "chiffrage-fdv", "entrees": {}, "lignes": [[1]]}', b"\xff\xfe"):
            with self.assertRaises(ValueError):
                self.routes["charger"](UploadFile(BytesIO(contenu)))

    def test_reprise_garde_les_saisies(self):
        self.saisir(e={"FDV!J12": 60})
        with mock.patch.object(M.S, "results_table", lambda s, k: pd.DataFrame(LIGNES[:1])):
            self.assertTrue(self.lire()["matching_modifie"])
            r = self.routes["depuis_session"](A.Depuis(session_id="essai"))
            self.assertEqual((r["id"], r["nouveau"]), (self.id, False))
        self.assertEqual((len(A._charge(self.id)["lignes"]), self.lire()["entrees"]["FDV!J12"]), (1, 60))

    def test_trop_de_lignes(self):
        with mock.patch.object(M.S, "results_table", lambda s, k: pd.DataFrame([ligne(i, "CVC-X-01", 1) for i in range(501)])):
            with self.assertRaises(ValueError):
                self.routes["depuis_session"](A.Depuis(session_id="grande"))


@unittest.skipUnless(LO, "LibreOffice absent")
class RecalculTest(Base):
    def test_recalcul_et_exports(self):
        self.saisir(e={"FDV!J12": 60, "FDV!E31": 45, "Info CDC!C46": 0.2,
                       F.PRESTATIONS: [{"id": "CVC-CTA-01", "categorie": "Consommable", "montant": 10},
                                       {"id": "CVC-CTA-01", "categorie": "Sous-traitance specifique", "montant": 7}]})
        v = self.routes["recalculer"](self.id)
        self.assertTrue(v["a_jour"])
        v = v["valeurs"]
        # Seule la 1re ligne compte : non validée, sans ID, piscine et sous-traitée donnent 0 h internes
        self.assertEqual(v["Analyse!D11"], 100)
        self.assertAlmostEqual(v["Analyse!D17"], 20)                 # correctif 20 %
        self.assertAlmostEqual(v["Analyse!D27"], 125)                # + conduite 5 %
        self.assertAlmostEqual(v["FDV!I12"], 10)                     # encadrement 8 %, compté une seule fois
        self.assertEqual((v["FDV!K47"], v["FDV!K67"]), (20, 14))     # montants × quantité 2
        self.assertAlmostEqual(v["FDV!M75"], v["FDV!M71"] / 0.82)
        self.assertIn("Import OK", v["Analyse!D72"])
        self.assertEqual(v["Récapitulatif!F18"], 2)

        excel = self.routes["excel"](self.id)
        self.assertIn("Base_FDV_Client__Test.xlsx", excel.headers["content-disposition"])
        formules, valeurs = (load_workbook(BytesIO(excel.body), data_only=d)["FDV"]["M75"].value for d in (False, True))
        self.assertEqual(formules, "=M74")                           # formule gardée, résultat enregistré
        self.assertAlmostEqual(valeurs, v["FDV!M75"])
        self.assertTrue(self.routes["pdf"](self.id).body.startswith(b"%PDF"))

        self.saisir(e={"FDV!J12": 61})
        self.assertFalse(self.lire()["a_jour"])


if __name__ == "__main__":
    unittest.main()
