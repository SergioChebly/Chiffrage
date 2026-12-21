"""Lit le template Excel et le décrit en JSON : c'est ce que les pages affichent.

Rien n'est recopié à la main : valeurs, formules, styles, fusions, largeurs, listes déroulantes, commentaires,
mises en forme conditionnelles et graphiques viennent de template/Base_FDV_outil.xlsx.

Ce module dit aussi quelles cellules sont modifiables (valide) :
- une formule est verrouillée ;
- exception 1 : une formule sans aucune référence (=88, =1/8) est un prix ou un ratio, donc une saisie ;
- exception 2 : la grille « niveaux par lot » (Info CDC H20:K29) accepte Oui, Non, ou la formule =NiveauN (« auto »).
- exception 3 : les heures calculées de la FDV (REMPLACABLES) acceptent un nombre saisi à la place du calcul ;
  la formule d'origine (« revenir au calcul ») reste toujours possible.
"""
import colorsys
import math
import re
import threading
import unicodedata
from pathlib import Path
from xml.etree import ElementTree

from openpyxl import load_workbook
from openpyxl.styles.colors import COLOR_INDEX
from openpyxl.utils import column_index_from_string, get_column_letter, range_boundaries
from openpyxl.utils.datetime import to_excel

TEMPLATE = Path(__file__).resolve().parent.parent / "template" / "Base_FDV_outil.xlsx"
# Ordre du menu. Listes (masquée) ne sert que de source aux listes déroulantes.
ORDRE = ["Récapitulatif", "FDV", "Info CDC", "equipements", "Paramètres", "Hypotheses", "Prestations", "Analyse",
         "Materiel", "Mode d'emploi"]
EQUIPEMENTS = "equipements"
NIVEAUX = "Info CDC"
LIGNES_MAX = 500                    # les formules du template vont de la ligne 2 à la ligne 501
LIGNES_MINI = {"Prestations": 2000}  # les SUMIFS lisent Prestations jusqu'à la ligne 2000
IMPORT_JAMAIS = ("W", "X", "Y")     # colonnes d'import qui sont des formules : jamais écrites

_CONSTANTE = re.compile(r"=[\d+\-*/(). ]+")
_ADRESSE = re.compile(r"([A-Z]{1,3})([1-9]\d{0,6})")
_INTERDITS = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")  # caractères refusés par le format .xlsx
_lock = threading.Lock()
_cache = {}


def slug(nom) -> str:
    t = unicodedata.normalize("NFD", nom).encode("ascii", "ignore").decode().lower()
    return re.sub(r"[^a-z0-9]+", "-", t).strip("-")


def case_niveau(feuille, ligne, col) -> bool:
    return feuille == NIVEAUX and 20 <= ligne <= 29 and 8 <= col <= 11


# Cellules calculées que le chiffreur peut remplacer par un nombre (la formule revient avec ↺).
REMPLACABLES = {
    "FDV": ("I12", "I15", "I20", "C31",                      # heures/an calculées
            "J11", "J12", "J15", "J16", "J17", "J20", "J21", "J22", "J23", "J26", "J27",  # taux (grille Agences)
            *(f"E{r}" for r in range(31, 45)),                # taux équipe + IPD (E44)
            "B72", "F73",                                     # MCO, FGx de l'agence
            "G55", "G57", "G60"),                             # heures véhicules, semaines d'astreinte
    "Analyse": ("E5", "E7")}                                  # effectif arrondi (opérationnels, encadrement)


def case_remplacable(feuille_, adresse) -> bool:
    return adresse in REMPLACABLES.get(feuille_, ())


def formule_niveau(col) -> str:
    """=Niveau1 en colonne H … =Niveau4 en colonne K."""
    return f"=Niveau{col - 7}"


# =============================================================== couleurs et styles

def _theme(wb) -> list:
    racine = ElementTree.fromstring(wb.loaded_theme)
    ns = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
    c = [e[0].get("lastClr") or e[0].get("val") for e in racine.find(".//a:clrScheme", ns)]
    return [c[1], c[0], c[3], c[2]] + c[4:]  # Excel numérote lt1, dk1, lt2, dk2, puis les accents


def _couleur(c, theme):
    """Couleur openpyxl -> « #rrggbb », ou None (automatique)."""
    if c is None:
        return None
    if c.type == "rgb":
        if not isinstance(c.rgb, str):
            return None
        rgb = c.rgb[-6:]
    elif c.type == "theme":
        rgb = theme[c.theme] if c.theme < len(theme) else "000000"
    elif c.type == "indexed":
        if c.indexed >= len(COLOR_INDEX):
            return None  # 64 et 65 : couleurs automatiques
        rgb = COLOR_INDEX[c.indexed][-6:]
    else:
        return None
    if c.tint:
        h, l, s = colorsys.rgb_to_hls(*(int(rgb[i:i + 2], 16) / 255 for i in (0, 2, 4)))
        l = l * (1 + c.tint) if c.tint < 0 else l * (1 - c.tint) + c.tint
        rgb = "".join(f"{round(x * 255):02x}" for x in colorsys.hls_to_rgb(h, l, s))
    return "#" + rgb.lower()


def _bord(cote, theme):
    return [cote.style, _couleur(cote.color, theme) or "#000000"] if cote is not None and cote.style else 0


class _Styles:
    """Styles utilisés, sans doublon : une cellule porte seulement un numéro."""

    def __init__(self, theme):
        self.theme, self.liste, self.index, self.vus = theme, [], {}, {}

    def numero(self, cellule, fin_col=None, fin_ligne=None) -> int:
        """fin_col / fin_ligne : dernières cellules d'une fusion, qui portent les bords droit et bas."""
        rapide = tuple(cellule._style) if fin_col is None else None
        if rapide is not None and rapide in self.vus:
            return self.vus[rapide]
        f, a, b = cellule.font, cellule.alignment, cellule.border
        fond = _couleur(cellule.fill.fgColor, self.theme) if cellule.fill.fill_type else None
        s = {"p": f.name, "t": f.sz or 11, "g": bool(f.b), "i": bool(f.i), "u": bool(f.u), "x": bool(f.strike),
             "c": _couleur(f.color, self.theme) or "#000000", "f": fond, "h": a.horizontal, "v": a.vertical or "bottom",
             "w": bool(a.wrap_text), "d": int(a.indent or 0), "n": cellule.number_format,
             "b": [_bord(b.left, self.theme), _bord((fin_col or cellule).border.right, self.theme),
                   _bord(b.top, self.theme), _bord((fin_ligne or cellule).border.bottom, self.theme)]}
        cle = repr(s)
        if cle not in self.index:
            self.index[cle] = len(self.liste)
            self.liste.append(s)
        if rapide is not None:
            self.vus[rapide] = self.index[cle]
        return self.index[cle]


# =============================================================== une feuille

def _visible(c) -> bool:
    b = c.border
    return (c.value is not None or (c.fill.fill_type is not None)
            or any(x is not None and x.style for x in (b.left, b.right, b.top, b.bottom)))


def _graphiques(ws) -> list:
    res = []
    for g in ws._charts:
        a, serie = g.anchor, g.series[0]
        titre = "".join(r.t for p in g.title.tx.rich.p for r in (p.r or [])) if g.title else ""
        res.append({"type": "barres" if g.tagname == "barChart" else "anneau", "titre": titre,
                    "col": a._from.col + 1, "ligne": a._from.row + 1,
                    "largeur": round(a.ext.width / 9525), "hauteur": round(a.ext.height / 9525),
                    "libelles": serie.cat.strRef.f if serie.cat.strRef else serie.cat.numRef.f,
                    "valeurs": serie.val.numRef.f, "format": serie.val.numRef.numCache.formatCode or "General"})
    return res


def _liste(wb, formule):
    """Source d'une liste déroulante : {"ref": "Listes!$A$2:$A$3"} ou {"choix": [...]}."""
    if formule.startswith('"'):
        return {"choix": [x.strip() for x in formule.strip('"').split(",")]}
    nom = wb.defined_names.get(formule.lstrip("="))
    return {"ref": (nom.attr_text if nom else formule.lstrip("=")).replace("$", "").replace("'", "")}


def _validations(wb, ws) -> dict:
    """{adresse: règle} pour les listes et les nombres bornés."""
    res = {}
    for d in ws.data_validations.dataValidation:
        if d.type == "list":
            regle = {"type": "liste", **_liste(wb, d.formula1)}
        elif d.type == "decimal":
            regle = {"type": "nombre", "min": float(d.formula1), "max": float(d.formula2)}
        else:
            continue
        for zone in d.sqref.ranges:
            for ligne in range(zone.min_row, zone.max_row + 1):
                for col in range(zone.min_col, zone.max_col + 1):
                    res[f"{get_column_letter(col)}{ligne}"] = regle
    return res


def _conditionnelles(ws, theme) -> list:
    res = []
    for zone, regles in ws.conditional_formatting._cf_rules.items():
        for r in regles:
            police = r.dxf.font if r.dxf else None
            res.append({"zone": str(zone.sqref), "type": r.type, "operateur": r.operator, "formule": r.formula[0],
                        "priorite": r.priority, "couleur": _couleur(police.color, theme) if police else None,
                        "gras": bool(police and police.b)})
    return sorted(res, key=lambda r: r["priorite"])


def _feuille(wb, ws, styles) -> dict:
    fusions = [list(m.bounds) for m in ws.merged_cells.ranges]  # [col1, ligne1, col2, ligne2]
    dans_fusion = {(l, c): m for m in fusions for l in range(m[1], m[3] + 1) for c in range(m[0], m[2] + 1)}
    defaut_l = ws.sheet_format.defaultColWidth or (ws.sheet_format.baseColWidth or 8) + 0.88
    largeurs = {}
    for d in ws.column_dimensions.values():
        for c in range(d.min, min(d.max, 200) + 1):
            largeurs[c] = 0 if d.hidden else d.width or defaut_l

    def px_col(c):
        return round(largeurs.get(c, defaut_l) * 7)

    def px_ligne(r):
        d = ws.row_dimensions[r] if r in ws.row_dimensions else None
        return round(((d.height if d and d.height else None) or ws.sheet_format.defaultRowHeight or 15) * 96 / 72)

    cellules, derniere_l, derniere_c = {}, 1, 1
    for ligne in ws.iter_rows():
        for c in ligne:
            fusion = dans_fusion.get((c.row, c.column))
            if fusion and (c.column, c.row) != (fusion[0], fusion[1]):
                continue
            if not _visible(c) and not c.has_style:
                continue
            if _visible(c) or fusion:
                derniere_l = max(derniere_l, fusion[3] if fusion else c.row)
                derniere_c = max(derniere_c, fusion[2] if fusion else c.column)
            if fusion:
                st = styles.numero(c, ws.cell(c.row, fusion[2]), ws.cell(fusion[3], c.column))
            else:
                st = styles.numero(c)
            v, f = c.value, None
            if isinstance(v, str) and v.startswith("=") and c.data_type == "f":
                if _CONSTANTE.fullmatch(v):
                    f, v = None, eval(v[1:], {"__builtins__": {}})  # chiffres et opérateurs seulement
                else:
                    f, v = v, None
            elif not isinstance(v, (str, int, float, type(None))):
                v = to_excel(v)
            cellules[c.coordinate] = [v, st] if f is None else [v, st, f]

    graphiques = _graphiques(ws)
    for g in graphiques:  # la grille va au moins jusqu'au bout des graphiques
        for debut, taille, px, axe in ((g["col"], g["largeur"], px_col, "c"), (g["ligne"], g["hauteur"], px_ligne, "l")):
            n = debut
            while taille > 0:
                taille -= px(n)
                n += 1
            if axe == "c":
                derniere_c = max(derniere_c, n)
            else:
                derniere_l = max(derniere_l, n)
    derniere_l = max(derniere_l, LIGNES_MINI.get(ws.title, 0))

    fige = ws.freeze_panes
    m = _ADRESSE.fullmatch(fige) if fige else None
    return {"nom": ws.title, "cle": slug(ws.title), "cachee": ws.sheet_state != "visible",
            "lignes": derniere_l, "colonnes": derniere_c,
            "largeurs": [px_col(c) for c in range(1, derniere_c + 1)],
            "hauteur": round((ws.sheet_format.defaultRowHeight or 15) * 96 / 72),
            "hauteurs": {r: px_ligne(r) for r, d in ws.row_dimensions.items() if d.height and r <= derniere_l},
            "lignes_masquees": [r for r, d in ws.row_dimensions.items() if d.hidden and r <= derniere_l],
            "fige": [int(m[2]) - 1, column_index_from_string(m[1]) - 1] if m else [0, 0],
            "quadrillage": ws.sheet_view.showGridLines is not False,
            "fusions": fusions, "cellules": cellules, "validations": _validations(wb, ws),
            "commentaires": {c.coordinate: c.comment.text.strip() for l in ws.iter_rows() for c in l if c.comment},
            "conditionnelles": _conditionnelles(ws, styles.theme), "graphiques": graphiques}


# =============================================================== le classeur

def modele() -> dict:
    """Description du template, relue seulement si le fichier change."""
    with _lock:
        date = TEMPLATE.stat().st_mtime
        if _cache.get("date") != date:
            wb = load_workbook(TEMPLATE)
            manquantes = [n for n in ORDRE if n not in wb.sheetnames]
            if manquantes:
                raise ValueError("Feuilles absentes du template : " + ", ".join(manquantes))
            styles = _Styles(_theme(wb))
            feuilles = {n: _feuille(wb, wb[n], styles) for n in ORDRE + [n for n in wb.sheetnames if n not in ORDRE]}
            entetes = [wb[EQUIPEMENTS].cell(1, c).value for c in range(1, 29)]  # A à AB
            _cache.update(date=date, modele={
                "version": str(int(date)), "feuilles": list(feuilles.values()), "styles": styles.liste,
                "noms": {n: d.attr_text for n, d in wb.defined_names.items()},
                "import": [[get_column_letter(i), t] for i, t in enumerate(entetes, 1)
                           if get_column_letter(i) not in IMPORT_JAMAIS],
                "lignes_max": LIGNES_MAX, "remplacables": {k: list(v) for k, v in REMPLACABLES.items()}})
            _cache["feuilles"] = feuilles
            wb.close()
        return _cache["modele"]


def feuille(nom) -> dict:
    modele()
    f = _cache["feuilles"].get(nom)
    if f is None:
        raise ValueError(f"Feuille inconnue : {nom}")
    return f


def colonnes_import() -> list:
    """[[lettre, titre]] des colonnes d'equipements écrites par le matching (A à AB sans W, X, Y).
    AB « Type (base) » : type de l'équipement dans la gamme (Industrie, Data center… : voir equipements!AF)."""
    return modele()["import"]


def decoupe(cle):
    """« Info CDC!H20 » -> (feuille, adresse, ligne, colonne)"""
    nom, _, adresse = cle.rpartition("!")
    m = _ADRESSE.fullmatch(adresse)
    if not m:
        raise ValueError(f"Cellule inconnue : {cle}")
    return nom, adresse, int(m[2]), column_index_from_string(m[1])


def contenu(cle):
    """Contenu d'origine d'une cellule modifiable (valeur, ou formule =NiveauN de la grille des niveaux)."""
    nom, adresse, _, _ = decoupe(cle)
    c = feuille(nom)["cellules"].get(adresse)
    return None if c is None else c[2] if len(c) > 2 else c[0]


def choix(regle, saisies) -> list:
    """Valeurs d'une liste déroulante (les cellules source peuvent avoir été modifiées)."""
    if "choix" in regle:
        return regle["choix"]
    nom, _, zone = regle["ref"].rpartition("!")
    c1, l1, c2, l2 = range_boundaries(zone)
    cles = [f"{nom}!{get_column_letter(c)}{l}" for l in range(l1, l2 + 1) for c in range(c1, c2 + 1)]
    return [v for v in (saisies.get(k, contenu(k)) for k in cles) if v not in (None, "")]


def valide(cle, v, saisies):
    """Vérifie une saisie et la renvoie telle qu'elle sera écrite. ValueError sinon."""
    nom, adresse, ligne, col = decoupe(cle)
    f = feuille(nom)
    if f["cachee"] or ligne > f["lignes"] or col > f["colonnes"]:
        raise ValueError(f"{cle} : cette cellule n'est pas modifiable.")
    if any(m[0] <= col <= m[2] and m[1] <= ligne <= m[3] and (col, ligne) != (m[0], m[1]) for m in f["fusions"]):
        raise ValueError(f"{cle} : cette cellule fait partie d'une cellule fusionnée.")
    if isinstance(v, bool) or not isinstance(v, (str, int, float, type(None))):
        raise ValueError(f"{cle} : valeur non reconnue.")
    if isinstance(v, float) and not math.isfinite(v):
        raise ValueError(f"{cle} : nombre non valable.")
    if v == "":
        v = None
    if case_niveau(nom, ligne, col):
        if v not in ("Oui", "Non", formule_niveau(col)):
            raise ValueError(f"{cle} : choisissez Oui, Non ou auto.")
        return v
    c = f["cellules"].get(adresse)
    if case_remplacable(nom, adresse) and c is not None and len(c) > 2:
        if v is None or v == c[2]:
            return c[2]  # revenir au calcul
        if isinstance(v, (int, float)) and v >= 0:
            return v
        raise ValueError(f"{cle} : entrez un nombre positif (vide : valeur calculée).")
    if c is not None and len(c) > 2:
        raise ValueError(f"{cle} : cette cellule contient une formule, elle est verrouillée.")
    if isinstance(v, str):
        if len(v) > 32767 or _INTERDITS.search(v):
            raise ValueError(f"{cle} : texte trop long ou caractères non valables.")
    regle = f["validations"].get(adresse)
    if regle and v is not None:
        if regle["type"] == "liste" and v not in (possibles := choix(regle, saisies)):
            raise ValueError(f"{cle} : choisissez une valeur de la liste ({', '.join(map(str, possibles))}).")
        if regle["type"] == "nombre" and not (isinstance(v, (int, float)) and regle["min"] <= v <= regle["max"]):
            raise ValueError(f"{cle} : entrez un nombre entre {regle['min']:g} et {regle['max']:g}.")
    return v
