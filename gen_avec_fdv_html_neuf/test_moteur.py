"""Compare le calcul en direct (navigateur, HyperFormula) au même classeur recalculé par le tableur du poste
(Microsoft Excel ; LibreOffice en secours, sur un poste sans Excel).

Lancer, depuis gen_avec_fdv_html :  py -m unittest test_moteur -v
Il faut Excel et Edge ou Chrome. Toutes les cellules de formule sont comparées (environ 13 000), sauf =NOW().
Le chiffrage d'essai est inventé : ses montants ne servent qu'à remplir toutes les branches des formules.
"""
import os
import queue
import shutil
import subprocess
import tempfile
import threading
import time
import unittest
from pathlib import Path

import uvicorn
from fastapi import Body, FastAPI
from fastapi.responses import HTMLResponse

from backend import classeur as K
from backend import fdv_calcul as C
from backend import main as M

PAGE = """<!DOCTYPE html><meta charset="utf-8"><script src="/vendor/hyperformula.full.min.js"></script>
<script src="/js/moteur.js"></script><script>
(async () => {
  let r;
  try {
    const modele = await (await fetch("/api/fdv/modele")).json();
    const cas = await (await fetch("/cas")).json();
    const tout = m => m.formules(modele).map(([f, a, , v]) => [f + "!" + a, v]);
    const t0 = performance.now();
    const charge = new Moteur(modele, Object.keys(cas), k => cas[k]);      // ouverture d'un chiffrage rempli
    const t1 = performance.now();
    const saisi = new Moteur(modele, [], () => null);                      // classeur vide, import, puis une saisie à la fois
    const lignes = {}, saisies = [];
    for (const [k, v] of Object.entries(cas)) if (/^(equipements|Prestations)!/.test(k)) lignes[k] = v; else saisies.push([k, v]);
    saisi.ecrit(lignes);                                                   // import du matching, collage des prestations
    const t2 = performance.now();
    for (const [k, v] of saisies) saisi.ecrit({ [k]: v });
    const t3 = performance.now();
    r = { charge: tout(charge), saisi: tout(saisi), temps: [t1 - t0, (t3 - t2) / Math.max(1, saisies.length)] };
  } catch (e) { r = { erreur: String(e && e.stack || e) }; }
  for (let i = 0; i < 10; i++) {  // une connexion peut être coupée par le poste (proxy, antivirus)
    try { await fetch("/resultat", { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify(r) }); break; }
    catch (e) { await new Promise(x => setTimeout(x, 300)); }
  }
})();
</script>"""


def navigateur():
    candidats = [os.environ.get("NAVIGATEUR"), shutil.which("msedge"), shutil.which("google-chrome"), shutil.which("chromium")]
    for var in ("ProgramFiles", "ProgramFiles(x86)", "LOCALAPPDATA"):
        if os.environ.get(var):
            candidats += [Path(os.environ[var], "Microsoft", "Edge", "Application", "msedge.exe"),
                          Path(os.environ[var], "Google", "Chrome", "Application", "chrome.exe")]
    return next((str(c) for c in candidats if c and Path(c).is_file()), None)


def tableur():
    try:
        return C.moteur()[0]
    except C.TableurAbsent:
        return None


def lignes_essai(n=500) -> list:
    """Tous les lots, toutes les décisions, équipements en double, quantités vides, textes pièges."""
    lots = ["CVC", "CFO", "CFA", "LEV", "PBP", "SSI", "POR", "ASS", "SEC", "PIS", "BIO", "XXX"]
    lots = [l for l in (K.contenu(f"equipements!AZ{r}") for r in range(2, 16)) if l] + lots
    decisions = ["Auto (accepté)", "Validé à la main", "Non validé", "Non pris en compte", "Nouvel équipement créé"]
    titres = [t for _, t in K.colonnes_import()]
    res = []
    for i in range(n):
        h = [round((i * 7 % 13) * 0.37, 2), round((i * 5 % 17) * 1.13, 2), round((i % 11) * 2.71, 2),
             round((i % 7) * 0.9, 2), round((i % 5) * 3.3, 2)]
        v = {"Ligne client": i + 2, "Nom équipement du client": ["=1+1", "12/05", "Café n°5", "5%", None][i % 5],
             "ID": None if i % 29 == 0 else f"{lots[i % len(lots)]}-EQ{i % 40}-01",
             "Équipement (base)": "Skydome de toiture" if i % 9 == 0 else f"Équipement {i % 40}",
             "Niveaux de maintenance": "N1, N2", "Qté": None if i % 8 == 0 else i % 6 + 1,
             "Heures/an total": round(sum(h), 2), "Heures/an Sous-traitant": round(i % 4 * 1.5, 2),
             "Heures/an Petite maintenance": round(i % 3 * 0.25, 2), "Total h/an sans niveau": round(i % 6 * 0.4, 2),
             "Sous-traité": "Oui" if i % 10 == 3 else "Non", "Décision": decisions[i % 5 if i % 3 else 0],
             "Type (base)": ["Base", "Industrie", "Data center", "Piscine", None][i % 5]}
        for k in range(5):
            v[f"Temps unitaire N{k} (h)"], v[f"Total h/an N{k}"] = round(h[k] / 2, 3), h[k]
        res.append([v.get(t) for t in titres])
    return res


def cellules_essai() -> dict:
    cellules = {
        "FDV!C6": "Client d'essai", "FDV!F4": "X", "FDV!N3": 1.05, "FDV!I11": 35, "FDV!J11": 71.5, "FDV!J12": 63.25,
        "FDV!J15": 52, "FDV!J20": 58, "FDV!I16": 12, "FDV!I26": 20, "FDV!J26": 39.9, "FDV!E31": 41.37,
        "FDV!C32": 100, "FDV!E32": 44, "FDV!C39": 12.5, "FDV!E39": 8, "FDV!K48": 1234.56, "FDV!K61": 500, "FDV!K69": 800,
        "FDV!B72": 0.12, "FDV!O3": "SE1160", "FDV!C16": "Ordonanceur", "FDV!C17": "Manager de sites (auto)", "FDV!I17": 30, "FDV!G56": 150, "FDV!G60": 10, "Analyse!E5": 1, "Info CDC!D46": "Heures", "Info CDC!E46": 50, "Info CDC!D48": "Heures", "Info CDC!E48": 30.5, "FDV!I15": 400, "FDV!C15": "Chef de site", "FDV!D31": "Technicien CVC", "FDV!B73": 0.07, "FDV!D84": 0.1,
        "Info CDC!C8": 3, "Info CDC!H8": 5200, "Info CDC!H10": 140, "Info CDC!C10": "Posté", "Info CDC!C22": "Non",
        "Info CDC!H21": "Non", "Info CDC!J23": "Oui", "Info CDC!J20": "=Niveau3", "Info CDC!K24": "Non",
        "Info CDC!C46": 0.17, "Info CDC!C47": 0.061, "Info CDC!C48": 0.093, "Info CDC!C49": 0.04,
        "Paramètres!B10": "Oui", "Paramètres!B15": "Oui", "Paramètres!B17": "Oui", "Paramètres!C17": 1500,
        "Paramètres!B18": "Non", "Paramètres!C18": 999, "Paramètres!B20": "Oui", "Paramètres!C20": 2250.5,
        "Paramètres!B9": "Non", "Paramètres!B12": "Oui", "Paramètres!B39": "Oui", "Paramètres!B40": 0.07,
        "Hypotheses!B5": 1560, "Hypotheses!B26": 0.4, "Hypotheses!B32": 25, "Hypotheses!B20": 0.09, "Hypotheses!B40": 91,
        "Analyse!D19": 14, "Analyse!D22": 6, "Analyse!D32": 3, "Analyse!D34": 2,
        "Materiel!E10": 2, "Materiel!E17": 1, "Materiel!H17": "Opérationnel", "Materiel!H6": "Tous", "Materiel!E32": 4,
        "Materiel!E45": 1, "Materiel!H45": "GMAO", "Materiel!E55": 3, "Materiel!E80": 1,
        "equipements!O12": 42.5, "equipements!AA14": "Validé à la main"}
    for i in range(60):
        r = i + 2
        cellules.update({f"Prestations!A{r}": f"S{i}", f"Prestations!B{r}": f"{['CVC', 'CFO', 'SSI'][i % 3]}-EQ{i % 40}-01",
                         f"Prestations!D{r}": ["Consommable", "Sous-traitance specifique"][i % 2], f"Prestations!F{r}": 3.5 * i + 1})
    verifiees = {}
    for cle, v in cellules.items():  # seulement des saisies que les pages acceptent
        verifiees[cle] = K.valide(cle, v, cellules)
    return verifiees


def ecart(a, b):
    a, b = "" if a is None else a, "" if b is None else b
    if isinstance(a, (int, float)) and isinstance(b, (int, float)):
        return abs(a - b) > 1e-9 * max(1, abs(a), abs(b))
    return a != b


@unittest.skipUnless(tableur() and navigateur(), "Excel, ou Edge / Chrome, absent")
class NavigateurContreTableur(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.cas, cls.recu = {}, queue.Queue()
        app = FastAPI()
        app.get("/essai", response_class=HTMLResponse)(lambda: PAGE)
        app.get("/cas")(lambda: cls.cas)

        @app.post("/resultat")
        def resultat(r: dict = Body()):
            cls.recu.put(r)
        app.mount("/", M.app)
        cls.serveur = uvicorn.Server(uvicorn.Config(app, port=0, log_level="error"))
        threading.Thread(target=cls.serveur.run, daemon=True).start()
        while not cls.serveur.started:
            time.sleep(0.05)
        cls.url = f"http://127.0.0.1:{cls.serveur.servers[0].sockets[0].getsockname()[1]}/essai"

    @classmethod
    def tearDownClass(cls):
        cls.serveur.should_exit = True

    def dans_le_navigateur(self, cas) -> dict:
        type(self).cas = cas
        with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as profil:
            p = subprocess.Popen([navigateur(), "--headless=new", "--remote-debugging-port=0", "--no-first-run",
                                  f"--user-data-dir={profil}", self.url], stdout=subprocess.DEVNULL,
                                 stderr=subprocess.DEVNULL)
            try:
                r = self.recu.get(timeout=120)
            finally:
                p.terminate()
                p.wait(20)
        self.assertNotIn("erreur", r, r.get("erreur"))
        return r

    def verifie(self, cellules, lignes):
        with tempfile.TemporaryDirectory() as d:
            valeurs = C.recalcule(cellules, lignes, Path(d) / "x.xlsx")
        cas = {f"equipements!{col}{r}": ligne[i] for i, (col, _) in enumerate(K.colonnes_import())
               for r, ligne in enumerate(lignes, 2)}
        cas.update(cellules)
        r = self.dans_le_navigateur(cas)
        formules = {f"{f['nom']}!{a}": c[2] for f in K.modele()["feuilles"] for a, c in f["cellules"].items() if len(c) > 2}
        for nom in ("charge", "saisi"):
            calcule = dict(r[nom])
            self.assertEqual(set(calcule), set(formules))
            ecarts = []
            for cle, f in formules.items():
                feuille, _, a = cle.rpartition("!")
                if "NOW(" not in f and ecart(calcule[cle], valeurs[feuille].get(a)):
                    ecarts.append((cle, "navigateur", calcule[cle], tableur(), valeurs[feuille].get(a), f[:90]))
            self.assertEqual(ecarts[:15], [], f"{len(ecarts)} écart(s) sur {len(formules)} formules ({nom})")
        print(f"\n  {tableur()} : {len(formules)} formules comparées, 0 écart ; ouverture {r['temps'][0] / 1000:.1f} s, "
              f"{r['temps'][1]:.0f} ms par saisie", flush=True)
        return valeurs

    def test_classeur_vide(self):
        self.verifie({}, [])

    def test_chiffrage_rempli(self):
        v = self.verifie(cellules_essai(), lignes_essai())
        self.assertGreater(v["FDV"]["M75"], 0)  # le cas d'essai produit bien un prix
        self.assertGreater(v["Récapitulatif"]["F18"], 0)


if __name__ == "__main__":
    unittest.main()
