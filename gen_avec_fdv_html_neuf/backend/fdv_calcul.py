"""Fichier exporté : saisies écrites dans une copie du template, recalcul par un tableur, PDF et vignette.

Aucune formule du template n'est reprise en Python : le tableur calcule, openpyxl écrit et lit. (Le calcul en direct
à l'écran est fait par le navigateur, voir frontend/js/moteur.js ; le fichier exporté n'en dépend pas.)

Tableur utilisé (voir moteur()) : Microsoft Excel, piloté sans fenêtre (backend/excel_com.py, Windows + pywin32).
LibreOffice n'est qu'un secours, s'il est installé et qu'Excel ne l'est pas (poste de développement).
FDV_TABLEUR=excel ou FDV_TABLEUR=libreoffice impose l'un des deux.

Étapes de recalcule() :
1. openpyxl écrit les saisies dans une copie du template (valeurs seulement, jamais une cellule de formule) ;
2. le tableur ouvre cette copie, recalcule toutes les formules et l'enregistre à part ;
3. les valeurs calculées sont lues, puis recopiées comme valeurs enregistrées des formules dans la copie de travail.
Le fichier livré est donc le template d'origine (styles, graphiques, listes, noms) avec ses formules ET leurs
résultats, et non un fichier réécrit par le tableur.
"""
import os
import re
import shutil
import subprocess
import sys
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

from . import classeur as K

DELAI = 180            # secondes
RACINE = Path(__file__).resolve().parent.parent
_lo_lock = threading.Lock()  # un seul tableur à la fois


class TableurAbsent(Exception):
    pass


LibreOfficeAbsent = TableurAbsent  # ancien nom


class RecalculImpossible(Exception):
    pass


# =============================================================== choix du tableur

def excel_disponible() -> bool:
    """Windows, pywin32 installé et Excel enregistré (clé Excel.Application)."""
    if sys.platform != "win32":
        return False
    try:
        import win32com.client  # noqa: F401
        import winreg
        winreg.CloseKey(winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, r"Excel.Application\CLSID"))
        return True
    except (ImportError, OSError):
        return False


def moteur() -> tuple:
    """("excel", None) ou ("libreoffice", chemin de soffice). Sinon TableurAbsent, avec la marche à suivre."""
    choix = os.environ.get("FDV_TABLEUR", "").strip().lower()
    if choix != "libreoffice" and excel_disponible():
        return "excel", None
    if choix != "excel":
        soffice = trouve_soffice()
        if soffice:
            return "libreoffice", soffice
    if sys.platform == "win32" and not _pywin32():
        raise TableurAbsent("Le module pywin32 manque : il permet de piloter Excel. Dans le dossier gen_avec_fdv_html, "
                            "lancez « py -m pip install -r requirements.txt », puis redémarrez le serveur. "
                            "Vos saisies sont conservées.")
    raise TableurAbsent("Microsoft Excel est introuvable sur ce poste : il calcule le fichier exporté et produit le "
                        "PDF. Installez Excel (ou ouvrez-le une fois pour terminer son installation), puis redémarrez "
                        "le serveur. Vos saisies sont conservées.")


def _pywin32() -> bool:
    try:
        import win32com.client  # noqa: F401
        return True
    except ImportError:
        return False


def trouve_soffice():
    """Chemin de LibreOffice (secours), ou None."""
    candidats = [os.environ.get("SOFFICE_PATH"), shutil.which("soffice"), shutil.which("libreoffice")]
    for var in ("ProgramFiles", "ProgramFiles(x86)", "LOCALAPPDATA"):
        if os.environ.get(var):
            candidats += [Path(os.environ[var], *p, "program", "soffice.exe")
                          for p in (("LibreOffice",), ("Programs", "LibreOffice"))]
    candidats.append("/Applications/LibreOffice.app/Contents/MacOS/soffice")
    return next((str(c) for c in candidats if c and Path(c).is_file()), None)


def _excel(source: Path, fmt: str, sortie: Path) -> Path:
    """Excel dans un processus à part (backend/excel_com.py), arrêté avec son EXCEL.EXE s'il dépasse DELAI."""
    sortie.mkdir(exist_ok=True)
    res = sortie / f"{source.stem}.{fmt}"
    fichier_pid = sortie / f"{source.stem}.{fmt}.pid"
    cmd = [sys.executable, "-m", "backend.excel_com", fmt, str(source), str(res), str(fichier_pid)]
    try:
        r = subprocess.run(cmd, cwd=RACINE, capture_output=True, timeout=DELAI, stdin=subprocess.DEVNULL,
                           creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    except subprocess.TimeoutExpired:
        if fichier_pid.exists():  # arrête l'Excel invisible resté bloqué (jamais celui de l'utilisateur)
            subprocess.run(["taskkill", "/F", "/PID", fichier_pid.read_text().strip()], capture_output=True,
                           creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
        raise RecalculImpossible(f"Excel n'a pas répondu en {DELAI} secondes. Réessayez.") from None
    if r.returncode or not res.exists():
        detail = (r.stderr or r.stdout).decode("utf-8", "replace").strip()[-300:]
        if fmt == "pdf" and ("printer" in detail.lower() or "imprimante" in detail.lower()):
            detail += " (Excel a besoin d'une imprimante par défaut pour créer un PDF : choisissez « Microsoft Print to PDF ».)"
        raise RecalculImpossible(f"Excel n'a pas pu traiter le fichier. {detail}")
    return res


# Recalcul complet à l'ouverture d'un .xlsx (réglage « Toujours recalculer »), dans un profil réservé à l'outil.
_REGLAGES = """<?xml version="1.0" encoding="UTF-8"?>
<oor:items xmlns:oor="http://openoffice.org/2001/registry" xmlns:xs="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
<item oor:path="/org.openoffice.Office.Calc/Formula/Load"><prop oor:name="OOXMLRecalcMode" oor:op="fuse"><value>0</value></prop></item>
</oor:items>
"""


def _convertit(source: Path, fmt: str, sortie: Path) -> Path:
    """source recalculée, enregistrée en fmt ("xlsx" ou "pdf") dans sortie, par Excel (ou LibreOffice en secours)."""
    nom, exe = moteur()
    with _lo_lock:
        if nom == "excel":
            return _excel(source, fmt, sortie)
        return _libreoffice(exe, source, fmt, sortie)


def _libreoffice(exe: str, source: Path, fmt: str, sortie: Path) -> Path:
    """Secours : soffice --headless --convert-to, dans un profil séparé (marche même si LibreOffice est ouvert)."""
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

def _ecrit(ws, cell, v, formule=False):
    c = ws[cell]
    c.value = v
    if isinstance(v, str) and not formule:
        c.data_type = "s"  # un texte qui commence par « = » (fichier client) reste un texte


def remplit(cellules: dict, lignes: list, destination: Path):
    """Copie du template avec les saisies.
    lignes   : lignes du matching, valeurs dans l'ordre de classeur.colonnes_import() ;
    cellules : {"FDV!J12": 45}, les cellules modifiées dans les pages (elles passent après le matching)."""
    if len(lignes) > K.LIGNES_MAX:
        raise ValueError(f"La liste a {len(lignes)} lignes : le template en calcule {K.LIGNES_MAX} au maximum.")
    wb = load_workbook(K.TEMPLATE)
    ws = wb[K.EQUIPEMENTS]
    for i, (col, _) in enumerate(K.colonnes_import()):
        for r, ligne in enumerate(lignes, 2):
            _ecrit(ws, f"{col}{r}", ligne[i])
    for cle, v in cellules.items():
        nom, adresse, ligne, col = K.decoupe(cle)
        formule = ((K.case_niveau(nom, ligne, col) and v == K.formule_niveau(col))
                   or (K.case_remplacable(nom, adresse) and v == K.contenu(cle)))
        _ecrit(wb[nom], adresse, v, formule)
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
    return to_excel(v) if isinstance(v, (datetime, date, time)) else v


def recalcule(cellules: dict, lignes: list, destination: Path) -> dict:
    """Écrit destination (.xlsx rempli et calculé) et renvoie toutes ses valeurs : {feuille: {adresse: valeur}}.
    Elles sont lues dans la copie calculée par le tableur (Excel) : c'est ce que le fichier contient."""
    with tempfile.TemporaryDirectory() as d:
        travail = Path(d) / "travail.xlsx"
        remplit(cellules, lignes, travail)
        wb = load_workbook(_convertit(travail, "xlsx", Path(d) / "calcul"), data_only=True)
        valeurs = {ws.title: {c.coordinate: _json(c.value) for ligne in ws.iter_rows() for c in ligne
                              if c.value not in (None, "")} for ws in wb}
        _injecte(travail, wb)
        wb.close()
        destination.parent.mkdir(parents=True, exist_ok=True)
        shutil.copyfile(travail, destination)
    return valeurs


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
        zones = {"FDV": ("A2:N85", "portrait"), "Récapitulatif": ("A1:U58", "landscape")}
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


def vignette(fichier_pdf: Path, destination: Path):
    """Image PNG de la première page du PDF (pypdfium2 : ni Excel ni LibreOffice)."""
    import pypdfium2 as pdfium
    doc = pdfium.PdfDocument(str(fichier_pdf))
    try:
        doc[0].render(scale=1.5).to_pil().save(destination, "PNG")
    finally:
        doc.close()
