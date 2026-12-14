"""Écriture des saisies dans une copie du template, recalcul par LibreOffice, lecture des résultats, PDF.

Aucune formule du template n'est reprise en Python : LibreOffice calcule, openpyxl écrit et lit.

Étapes de recalcule() :
1. openpyxl écrit les saisies dans une copie du template (valeurs seulement, jamais une cellule de formule) ;
2. LibreOffice (sans fenêtre) convertit cette copie : toutes les formules sont calculées ;
3. les valeurs calculées sont lues, puis recopiées comme valeurs enregistrées des formules dans la copie de travail.
Le fichier livré est donc le template d'origine (styles, graphiques, listes, noms) avec ses formules ET leurs
résultats, et non un fichier réécrit par LibreOffice.
"""
import os
import re
import shutil
import subprocess
import tempfile
import threading
import zipfile
from datetime import date, datetime, time
from pathlib import Path
from xml.sax.saxutils import escape

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.utils.datetime import to_excel
from openpyxl.worksheet.properties import PageSetupProperties

from . import fdv_schema as F

EQUIPEMENTS = "equipements"
LIGNES_MAX = 500       # les formules du template vont de la ligne 2 à la ligne 501
DELAI = 180            # secondes
_lo_lock = threading.Lock()  # un seul LibreOffice à la fois

# Colonnes du matching attendues par le template (A-V, Z, AA). W, X et Y (pilotage, maîtrise, méthode) sont
# d'anciens coefficients : on laisse leurs formules, qui donnent 0. Les 4 coefficients actuels sont appliqués par
# la feuille Analyse à partir de Info CDC!C46:C49 : recopier ici leurs heures les compterait deux fois.
COLONNES_RETIREES = ("W", "X", "Y")


class LibreOfficeAbsent(Exception):
    pass


class RecalculImpossible(Exception):
    pass


def colonnes_equipements() -> list:
    """[(lettre, titre)] des colonnes remplies par le matching."""
    return [(get_column_letter(i), t) for i, t in enumerate(F.schema()["entetes"], 1)
            if get_column_letter(i) not in COLONNES_RETIREES]


# =============================================================== LibreOffice

def trouve_soffice() -> str:
    candidats = [os.environ.get("SOFFICE_PATH"), shutil.which("soffice"), shutil.which("libreoffice")]
    for var in ("ProgramFiles", "ProgramFiles(x86)", "LOCALAPPDATA"):
        if os.environ.get(var):
            candidats += [Path(os.environ[var], *p, "program", "soffice.exe")
                          for p in (("LibreOffice",), ("Programs", "LibreOffice"))]
    candidats.append("/Applications/LibreOffice.app/Contents/MacOS/soffice")
    for c in candidats:
        if c and Path(c).is_file():
            return str(c)
    raise LibreOfficeAbsent("LibreOffice est introuvable : il calcule le fichier Excel et produit le PDF. Installez-le "
                            "(libreoffice.org), ou indiquez le chemin de soffice.exe dans la variable SOFFICE_PATH, "
                            "puis redémarrez le serveur. Vos saisies sont conservées.")


# Recalcul complet à l'ouverture d'un .xlsx (réglage « Toujours recalculer »), dans un profil réservé à l'outil.
_REGLAGES = """<?xml version="1.0" encoding="UTF-8"?>
<oor:items xmlns:oor="http://openoffice.org/2001/registry" xmlns:xs="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
<item oor:path="/org.openoffice.Office.Calc/Formula/Load"><prop oor:name="OOXMLRecalcMode" oor:op="fuse"><value>0</value></prop></item>
</oor:items>
"""


def _convertit(source: Path, fmt: str, sortie: Path) -> Path:
    """soffice --headless --convert-to. Profil séparé : fonctionne même si LibreOffice est ouvert à l'écran."""
    exe = trouve_soffice()
    with _lo_lock:
        profil = Path(tempfile.gettempdir()) / "gen_avec_fdv_libreoffice"
        reglages = profil / "user" / "registrymodifications.xcu"
        if not reglages.exists():
            reglages.parent.mkdir(parents=True, exist_ok=True)
            reglages.write_text(_REGLAGES, encoding="utf-8")
        sortie.mkdir(exist_ok=True)
        cmd = [exe, f"-env:UserInstallation={profil.as_uri()}", "--headless", "--norestore", "--nologo",
               "--convert-to", fmt, "--outdir", str(sortie), str(source)]
        try:
            r = subprocess.run(cmd, capture_output=True, timeout=DELAI, stdin=subprocess.DEVNULL,
                               creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
        except subprocess.TimeoutExpired:
            raise RecalculImpossible(f"LibreOffice n'a pas répondu en {DELAI} secondes. Réessayez.") from None
    res = sortie / f"{source.stem}.{fmt}"
    if not res.exists():
        detail = (r.stderr or r.stdout).decode("utf-8", "replace").strip()[-300:]
        raise RecalculImpossible(f"LibreOffice n'a pas pu traiter le fichier. {detail}")
    return res


# =============================================================== écriture des saisies

def _ecrit(ws, cell, v):
    c = ws[cell]
    c.value = v
    if isinstance(v, str):
        c.data_type = "s"  # un texte qui commence par « = » (fichier client) reste un texte


def remplit(entrees: dict, lignes: list, destination: Path):
    """Copie du template avec les saisies. lignes : valeurs dans l'ordre de colonnes_equipements()."""
    if len(lignes) > LIGNES_MAX:
        raise ValueError(f"La liste a {len(lignes)} lignes : le template en calcule {LIGNES_MAX} au maximum.")
    sch = F.schema()
    wb = load_workbook(F.TEMPLATE)
    for key, f in sch["fields"].items():
        v = entrees.get(key, f["default"])
        if f["kind"] == "prestations" or key == F.MARCHE or v == f["default"]:
            continue  # valeur du template gardée telle quelle
        sheet, cell = key.rsplit("!", 1)
        _ecrit(wb[sheet], cell, date.fromisoformat(v) if f["kind"] == "date" and v else v)

    marche = entrees.get(F.MARCHE)
    if marche != sch["fields"][F.MARCHE]["default"]:
        _ecrit(wb["FDV"], "F4", "X" if marche == "mono" else None)
        _ecrit(wb["FDV"], "F5", "X" if marche == "multi" else None)

    # Choix masqués à l'écran : neutralisés dans le fichier (mais gardés dans les saisies)
    ws = wb["Paramètres"]
    if entrees.get("Paramètres!B15") != "Oui":
        for r in range(17, 38):
            ws[f"B{r}"] = "Non"
    if entrees.get("Paramètres!B39") != "Oui":
        ws["B40"] = None

    ws = wb["Prestations"]
    prestations = entrees.get(F.PRESTATIONS) or []
    for r in range(2, max(ws.max_row, len(prestations) + 1) + 1):
        ligne = prestations[r - 2] if r - 2 < len(prestations) else {}
        for c, nom in zip("ABCDEFGH", F.PRESTATIONS_COLS):
            _ecrit(ws, f"{c}{r}", ligne.get(nom))

    ws = wb[EQUIPEMENTS]
    for i, (col, titre) in enumerate(colonnes_equipements()):
        _ecrit(ws, f"{col}1", titre)
        for r, ligne in enumerate(lignes, 2):
            _ecrit(ws, f"{col}{r}", ligne[i])
    wb.calculation.fullCalcOnLoad = True
    wb.save(destination)
    wb.close()


# =============================================================== valeurs calculées dans le fichier livré

_CELLULE = re.compile(r'<c r="([A-Z]+\d+)"((?: s="\d+")?)(?: t="\w+")?>(<f[^>]*>[^<]*</f>|<f[^>]*/>)(?:<v>[^<]*</v>|<v ?/>)?</c>')


def _xml_valeur(v):
    """Valeur Python -> (attribut t, contenu de <v>)."""
    if v is None:
        return ' t="str"', ""
    if isinstance(v, bool):
        return ' t="b"', str(int(v))
    if isinstance(v, (datetime, date, time)):
        return "", repr(to_excel(v))
    if isinstance(v, (int, float)):
        return "", repr(v)
    return (' t="e"' if v.startswith("#") else ' t="str"'), escape(v)


def _injecte(fichier: Path, valeurs):
    """Écrit le résultat de chaque formule dans le fichier openpyxl (qui n'enregistre que les formules) :
    les montants sont visibles même en mode protégé ou dans un aperçu. Excel recalcule de toute façon à l'ouverture."""
    tmp = fichier.with_suffix(".tmp")
    with zipfile.ZipFile(fichier) as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            m = re.fullmatch(r"xl/worksheets/sheet(\d+)\.xml", item.filename)
            if m:
                ws = valeurs.worksheets[int(m[1]) - 1]  # openpyxl numérote les feuilles dans l'ordre du classeur

                def remplace(x):
                    t, v = _xml_valeur(ws[x[1]].value)
                    return f'<c r="{x[1]}"{x[2]}{t}>{x[3]}<v>{v}</v></c>'
                data = _CELLULE.sub(remplace, data.decode("utf-8")).encode("utf-8")
            zout.writestr(item, data)
    os.replace(tmp, fichier)


# =============================================================== recalcul et PDF

def _json(v):
    if isinstance(v, (datetime, date, time)):
        return v.isoformat()
    return v


def recalcule(entrees: dict, lignes: list, destination: Path) -> dict:
    """Écrit destination (.xlsx rempli et calculé) et renvoie les valeurs :
    {"cellules": {"FDV!M75": …}, "equipements": [[lot, chiffré, préventif], …]}."""
    with tempfile.TemporaryDirectory() as d:
        travail = Path(d) / "travail.xlsx"
        remplit(entrees, lignes, travail)
        wb = load_workbook(_convertit(travail, "xlsx", Path(d) / "calcul"), data_only=True)
        cellules = {}
        for key in F.schema()["calc"]:
            sheet, cell = key.rsplit("!", 1)
            cellules[key] = _json(wb[sheet][cell].value)
        ws = wb[EQUIPEMENTS]
        equip = [[_json(ws[f"{c}{r}"].value) for c in ("AD", "AF", "AU")] for r in range(2, len(lignes) + 2)]
        _injecte(travail, wb)
        wb.close()
        destination.parent.mkdir(parents=True, exist_ok=True)
        shutil.copyfile(travail, destination)
    return {"cellules": cellules, "equipements": equip, "lignes": lignes}


def pdf(classeur: Path, destination: Path):
    """PDF des feuilles FDV et Récapitulatif : les autres feuilles sont masquées, donc non imprimées."""
    with tempfile.TemporaryDirectory() as d:
        source = Path(d) / f"{destination.stem}.xlsx"  # le nom du fichier est imprimé en pied de page
        wb = load_workbook(classeur)
        for ws in wb:
            if ws.title not in ("FDV", "Récapitulatif"):
                ws.sheet_state = "hidden"
                ws.print_area = None
        wb.active = wb.sheetnames.index("FDV")
        zones = {"FDV": ("A2:M85", "portrait"), "Récapitulatif": ("A1:U60", "landscape")}
        for nom, (zone, sens) in zones.items():
            ws = wb[nom]
            ws.print_area = zone
            ws.page_setup.orientation = sens
            ws.page_setup.paperSize = 9  # A4
            ws.page_setup.scale = None
            ws.page_setup.fitToWidth = ws.page_setup.fitToHeight = 1
            ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
        for graphique in wb["Récapitulatif"]._charts:  # étiquettes en % seulement : celles du template se chevauchent
            for bloc in [graphique] + list(graphique.series):
                if bloc.dLbls:
                    for nom in ("showVal", "showCatName", "showSerName", "showLegendKey", "showBubbleSize"):
                        setattr(bloc.dLbls, nom, False)
        wb.save(source)
        wb.close()
        shutil.copyfile(_convertit(source, "pdf", Path(d) / "pdf"), destination)
