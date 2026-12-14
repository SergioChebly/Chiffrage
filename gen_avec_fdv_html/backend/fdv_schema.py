"""Description des pages FDV, lue dans template/Base_FDV.xlsx.

Une page = des sections ; une section = un formulaire (« form ») ou un tableau (« grid »).
Chaque cellule est classée à partir du template lui-même :
- formule qui dépend d'autres cellules -> calculée, lecture seule ({"calc": "Feuille!K11"}) ;
- valeur, cellule vide à remplir, ou formule sans référence (=88, =1/8 : une constante) -> saisie ({"key": ...}) ;
- texte -> libellé.
Aucun prix, taux ou coefficient n'est écrit ici : les valeurs par défaut sont celles du template.

Valeurs échangées avec les pages : nombre (un pourcentage est une fraction : 10 % = 0,1), texte,
date « AAAA-MM-JJ », ou null pour une cellule vide.
"""
import math
import re
from datetime import date, datetime
from functools import lru_cache
from pathlib import Path

from openpyxl import load_workbook

TEMPLATE = Path(__file__).resolve().parent.parent / "template" / "Base_FDV.xlsx"

OUI_NON = ["Oui", "Non"]
AUTO = "auto"                     # grille des niveaux par lot : garder la formule =NiveauN du template
MARCHE = "FDV!type_marche"        # champ virtuel : coche F4 (mono site) ou F5 (multi site)
PRESTATIONS = "Prestations!lignes"
CATEGORIES = ["Consommable", "Sous-traitance specifique"]  # chaînes exactes des SUMIFS du template
PRESTATIONS_COLS = ["id_service", "id", "libelle", "categorie", "prestation", "montant", "periodicite", "detail"]
PRESTATIONS_MAX = 1999            # les SUMIFS vont jusqu'à la ligne 2000
LISSAGE = ["Tous", "Opérationnel", "GMAO", "Encadrement"]  # Materiel!B103:B106

_CONSTANTE = re.compile(r"^=[\d\s+\-*/().]+$")


class Classeur:
    """Le template, ouvert deux fois : formules et valeurs enregistrées."""

    def __init__(self):
        self.f = load_workbook(TEMPLATE)
        self.v = load_workbook(TEMPLATE, data_only=True)

    def formule(self, sheet, cell) -> bool:
        x = self.f[sheet][cell].value
        if x is None or isinstance(x, (int, float, bool, datetime, date)):
            return False
        return not isinstance(x, str) or (x.startswith("=") and not _CONSTANTE.match(x))

    def valeur(self, sheet, cell):
        x = self.v[sheet][cell].value
        return x.date().isoformat() if isinstance(x, datetime) else x

    def texte(self, sheet, cell) -> str:
        x = self.f[sheet][cell].value
        return "" if x is None else re.sub(r"\s+", " ", str(x)).strip(" :*")

    def affichage(self, sheet, cell) -> str:
        fmt = self.f[sheet][cell].number_format or ""
        if "%" in fmt:
            return "pct"
        if "€" in fmt:
            return "eur"
        return "h" if '" h"' in fmt else "num"


class _Pages:
    """Construit les sections et retient tous les champs de saisie et toutes les cellules calculées."""

    def __init__(self):
        self.wb = Classeur()
        self.fields = {}   # clé -> définition (kind, options, min, max, default)
        self.calc = {}     # clé -> affichage

    # ------------------------------------------------------------------ cellules
    def champ(self, sheet, cell, label=None, kind=None, options=None, **kw):
        assert not self.wb.formule(sheet, cell) or options and AUTO in options, f"{sheet}!{cell} est une formule"
        key = f"{sheet}!{cell}"
        default = AUTO if self.wb.formule(sheet, cell) else self.wb.valeur(sheet, cell)
        if kind is None:
            if options:
                kind = "list"
            elif isinstance(default, str):
                kind = "text"
            else:
                kind = "percent" if self.wb.affichage(sheet, cell) == "pct" else "number"
        self.fields[key] = {"kind": kind, "options": options, "default": default, "label": label or cell,
                            "min": kw.pop("min", None), "max": kw.pop("max", None)}
        return {"key": key, "label": label, "kind": kind, "options": options, **kw}

    def calcule(self, sheet, cell, fmt=None, label=None):
        key = f"{sheet}!{cell}"
        self.calc[key] = fmt or self.wb.affichage(sheet, cell)
        return {"calc": key, "fmt": self.calc[key], "label": label}

    def tableau(self, titre, sheet, rows, label, cols, aide=None, total=()):
        """label : lettre de colonne, ou fonction(ligne) -> cellule.
        cols : [(titre, lettre, options)] ; options : fmt, list, blank (cellule vide = saisie), lecture, kind."""
        lignes = []
        for r in list(rows) + list(total):
            if callable(label):
                cells = [label(r)]
            else:
                txt = self.wb.texte(sheet, f"{label}{r}")
                cells = [{"text": txt} if txt else
                         self.champ(sheet, f"{label}{r}", f"Libellé, ligne {r}", "text", placeholder="Libellé")]
            nom = cells[0].get("text") or f"ligne {r}"
            for titre_col, col, o in cols:
                cells.append(self._cellule(sheet, f"{col}{r}", f"{nom} – {titre_col}", o))
            lignes.append({"cells": cells, "total": r in total})
        return {"type": "grid", "title": titre, "help": aide, "columns": [""] + [c[0] for c in cols], "rows": lignes}

    def _cellule(self, sheet, cell, label, o):
        brut = self.wb.f[sheet][cell].value
        if self.wb.formule(sheet, cell) or (o.get("lecture") and isinstance(brut, (int, float))):
            return self.calcule(sheet, cell, o.get("fmt"))
        if o.get("lecture") or (brut is None and not o.get("blank")):
            return {"text": self.wb.texte(sheet, cell)}
        return self.champ(sheet, cell, label, o.get("kind"), o.get("list"))


def _form(titre, champs, aide=None, **kw):
    return {"type": "form", "title": titre, "help": aide, "fields": champs, **kw}


SAISIE, LECTURE = {"blank": True}, {"lecture": True}


def _info_cdc(p):
    s, f = "Info CDC", lambda c, l, **k: p.champ("Info CDC", c, l, **k)
    typologies = [p.wb.texte("Hypotheses", f"{c}125") for c in "BCDEF"]
    onn = OUI_NON + ["NC"]
    niveaux = [[p.champ(s, f"{c}{r}", f"{p.wb.texte(s, f'G{r}')} – niveau {n}",
                        options=([AUTO] if p.wb.formule(s, f"{c}{r}") else []) + OUI_NON, niveau=f"{s}!C{19 + n}")
                for n, c in enumerate("HIJK", 1)] for r in range(20, 30)]
    coefs = [f(f"C{r}", l, min=0, max=1, recommande=p.wb.valeur(s, f"C{r}"), coef=k) for r, l, k in [
        (46, "Correctif / Préventif", "correctif"), (47, "Conduite / Préventif", "conduite"),
        (48, "Encadrement / (Préventif + Correctif + Conduite)", "encadrement"),
        (49, "GMAO / (Préventif + Correctif + Conduite)", "gmao")]]
    return [
        _form("Contrat", [
            f("C8", "Durée du contrat", unit="ans", min=0), f("C9", "Date de début", kind="date"),
            f("C10", "Site (posté / itinérance)", options=["Posté", "Itinérance"]),
            f("C11", "Plage horaire : début", unit="h", min=0, max=24, hint="7,5 pour 7 h 30"),
            f("D11", "Plage horaire : fin", unit="h", min=0, max=24),
            f("C12", "Présence obligatoire sur la plage", options=["OUI", "NON"]),
            f("C13", "Jours ouvrés par an", min=0, max=366)]),
        _form("Bâtiment", [
            f("H8", "Surface du site", unit="m²", min=0), f("H9", "Typologie", options=typologies),
            f("H10", "Nombre d'occupants", min=0), f("H12", "IGH", options=onn), f("H13", "ERP", options=onn),
            f("H14", "Âge du bâtiment", unit="ans", min=0), f("H15", "A subi des rénovations", options=onn)]),
        _form("Coefficients de maintenance", coefs, "En % ; ils pilotent les heures de l'Analyse et de la FDV."),
        _form("Niveaux de technicité", [f(f"C{19 + n}", f"Niveau {n}", options=OUI_NON) for n in range(1, 5)]
              + [f("C25", "Réglementaire uniquement", options=OUI_NON, hint="Oui : aucun temps de correctif.")]),
        {"type": "grid", "title": "Niveaux par lot", "columns": ["Lot", "1", "2", "3", "4"],
         "help": "« Comme le niveau » reprend le choix du niveau ci-dessus ; Oui ou Non force le lot.",
         "rows": [{"cells": [{"text": p.wb.texte(s, f"G{20 + i}")}] + ligne} for i, ligne in enumerate(niveaux)]},
        _form("Traitement d'eau et analyses", [f(f"C{r}", p.wb.texte(s, f"B{r}"), unit="fois/an", min=0)
                                               for r in (35, 36, 37)]),
        _form("Remplacement des filtres", [f(f"C{r}", p.wb.texte(s, f"B{r}"), unit="fois/an", min=0)
                                           for r in (41, 42, 43, 44)]),
        _form("Demandes d'intervention et pièces", [
            f("H35", "Nombre de DI par an", min=0, hint="Vide : estimé d'après les occupants ou la surface."),
            f("H36", "Nombre de demandes d'astreinte", min=0),
            f("H39", "Seuil des pièces détachées", unit="€", min=0), f("H40", "Avec franchise", options=OUI_NON)]),
    ]


def _parametres(p):
    s, f = "Paramètres", lambda c, l, **k: p.champ("Paramètres", c, l, **k)
    oui = lambda r: f(f"B{r}", p.wb.texte(s, f"A{r}"), options=OUI_NON)
    return [
        _form("Inclure les équipements spécifiques", [oui(r) for r in range(9, 13)],
              "Cochez ceux qui s'appliquent.", layout="checks"),
        _form("Le chiffrage comprend quoi ?", [f("B15", "Services (Soft FM)", options=OUI_NON)]),
        _form("Prestations Soft FM incluses", [oui(r) for r in range(17, 38)], layout="checks",
              visible={"key": f"{s}!B15", "value": "Oui"}),
        _form(None, [f("B39", "Prise en charge", options=OUI_NON)]),
        _form(None, [champ_marche(p), f("B40", "% commercial du CA P2", kind="percent", min=0, max=1,
                                        recommandation_marche={"mono": "6–8 %", "multi": "8–10 %"})],
              visible={"key": f"{s}!B39", "value": "Oui"}),
        _form(None, [f("B43", "Co-traitance", options=OUI_NON)]),
        _form("Modification des gammes", [oui(46), oui(47)]),
    ]


def champ_marche(p):
    defaut = "mono" if p.wb.valeur("FDV", "F4") else "multi" if p.wb.valeur("FDV", "F5") else None
    p.fields[MARCHE] = {"kind": "list", "options": ["mono", "multi"], "default": defaut, "label": "Type de marché",
                        "min": None, "max": None}
    return {"key": MARCHE, "label": "Type de marché", "kind": "list", "options": ["mono", "multi"],
            "labels": {"mono": p.wb.texte("FDV", "E4"), "multi": p.wb.texte("FDV", "E5")}}


def _fdv(p):
    s, f = "FDV", lambda c, l, **k: p.champ("FDV", c, l, **k)
    heures = [("Heures / an", "I", SAISIE), ("Taux horaire (€)", "J", {"blank": True, "kind": "number"}),
              ("Total (€)", "K", {"fmt": "eur"})]
    montant = [("Montant (€)", "K", {"blank": True, "kind": "number", "fmt": "eur"})]

    def bilan(r):
        return _form(None, [p.calcule(s, f"K{r}", "eur", "Total"), p.calcule(s, f"M{r}", "eur", "Revient"),
                            p.calcule(s, f"N{r}", "eur", "Vente")], layout="totals")

    return [
        _form("Prix de vente", [
            p.calcule(s, "M75", "eur", "Prix de vente total HT"), p.calcule(s, "M71", "eur", "Dépenses directes"),
            p.calcule(s, "M76", "eur", "MCO"), p.calcule(s, "M77", "eur", "MB"),
            p.calcule(s, "N9", "num", "Coefficient de vente")], layout="kpis"),
        _form("Marges et majoration", [
            f("B72", "MCO", min=0, max=1), f("B73", "MB", min=0, max=1), p.calcule(s, "B74", "pct", "MB + MCO"),
            f("N3", "Majoration taux", min=0)]),
        _form("En-tête", [
            f("C6", "Nom du client", kind="text"), f("C8", "Intitulé de l'affaire", kind="text"),
            f("C3", "Service porteur", kind="text"), f("C4", "Date de remise", kind="date"),
            f("C5", "Numéro Salesforce", kind="text"), champ_marche(p), f("J3", "Métiers", kind="text"),
            f("J4", "Marge BPU", kind="number"), f("J5", "Coef. ST BPU", kind="number"),
            f("L4", "OP", kind="text"), f("L5", "Commercial", kind="text")]),
        p.tableau("A · Personnel d'encadrement", s, (11, 12), "C", heures), bilan(13),
        p.tableau("B · Personnel maîtrise de site", s, range(15, 18), "C", heures), bilan(18),
        p.tableau("C · Personnel méthode et pôle technique", s, range(20, 24), "C", heures), bilan(24),
        p.tableau("D · Dépannage / astreinte / curatif", s, (26, 27), "C", heures), bilan(28),
        _form("E · Personnel maintenance", [f("I29", "Amplitude", kind="text"), f("K29", "Jours", kind="text")]),
        *[p.tableau(t, s, rows, "D", [("Quantité (h)", "C", {"blank": True, "fmt": "num"}), ("Taux horaire (€)", "E", {"blank": True, "kind": "number"}),
                                      ("Produit (€)", "F", {"fmt": "eur"})])
          for t, rows in (("Équipe postée", range(31, 39)), ("Équipe itinérante", range(39, 45)))],
        _form(None, [p.calcule(s, "C45", "h", "Heures"), p.calcule(s, "F45", "eur", "Total"),
                     p.calcule(s, "M45", "eur", "Revient"), p.calcule(s, "N45", "eur", "Vente"),
                     p.calcule(s, "K43", "eur", "Taux moyen œuvrant"),
                     p.calcule(s, "K44", "eur", "Taux avec encadrement"),
                     p.calcule(s, "K33", "eur", "A + B + C + D + E")], layout="totals"),
        p.tableau("G · Fournitures", s, range(47, 51), "C", montant), bilan(51),
        p.tableau("H · Matériel, outillage, véhicules", s, range(53, 58), "C", montant), bilan(58),
        p.tableau("J · Divers, frais", s, range(60, 65), "C", montant), bilan(65),
        p.tableau("K · Sous-traitance", s, range(67, 70), "C", montant), bilan(70),
        _form("Part P5", [f("D84", "P5 en % du volume P2", min=0, max=1), f("H84", "MB sur le P5", min=0, max=1)]),
        p.tableau("Volume et prix de vente P2 / P5", s, (83, 84), "E", [
            ("Volume PR (hors MCO)", "F", {"fmt": "eur"}), ("MCO", "G", {"fmt": "pct"}),
            ("MB", "H", {"fmt": "pct", "lecture": True}), ("Total", "I", {"fmt": "eur"})], total=(85,)),
    ]


def _analyse(p):
    s = "Analyse"
    t = lambda titre, rows, label, cols, **k: p.tableau(titre, s, rows, label, [(a, b, {"lecture": True, "fmt": "num" if a.startswith(("Effectif", "ETP", "Nb", "Quantité")) else "h"})
                                                             for a, b in cols], **k)
    return [
        t("Données de calcul P2", (5, 6, 7), "B", [("Heures / an", "C"), ("ETP", "D"), ("Effectif (arrondi)", "E")], total=(8,)),
        t("Temps d'opérationnel par lot", range(13, 23), "G",
          [("Niveau 1", "H"), ("Niveau 2", "I"), ("Niveau 3", "J"), ("Niveau 4", "K"), ("Correctif", "L"), ("Conduite", "M")],
          total=(23,)),
        t("Détail du temps d'opérationnel", range(11, 27), "C", [("Heures / an", "D")], total=(27,)),
        t("Encadrement et GMAO", range(30, 35), "C", [("Heures / an", "D")], total=(35,)),
        _form("Temps de présence obligatoire", [
            p.calcule(s, "H8", "h", "Temps de présence totale"), p.calcule(s, "I8", "num", "ETP de présence")], layout="totals"),
        t("Petite maintenance théorique", range(41, 45), "C", [("Heures / an", "D")], total=(45,)),
        t("Gestion de la sous-traitance", range(41, 44), "G", [("Heures / an", "I")], total=(44,)),
        t("Les 10 lignes les plus chronophages", range(52, 62), lambda r: p.calcule(s, f"C{r}", "text"),
          [("Nb d'équipements", "D"), ("Heures / an", "E")]),
        t("Les 10 équipements les plus chronophages", range(52, 62), lambda r: p.calcule(s, f"H{r}", "text"),
          [("Quantité", "K"), ("Heures / an", "L")]),
        _form("Remarques", [p.calcule(s, f"D{r}", "text", p.wb.texte(s, f"B{r}")) for r in range(69, 73)], layout="notes"),
    ]


def _hypotheses(p):
    s = "Hypotheses"
    n = {"blank": True, "kind": "number"}
    t = lambda titre, rows, cols, **k: p.tableau(titre, s, rows, "A", cols, **k)
    prix = [("Prix (€)", "B", {"fmt": "eur"})]
    return [
        t("ETP : heures productives", range(5, 8), [("Réel SPIE (h)", "B", {}), ("Affichage client (h)", "C", {})]),
        t("Sous-traitance", (20, 21), [("Ratio", "B", {}), ("Heures / an", "C", {})]),
        t("Demandes d'intervention (correctif)", range(25, 29), [("Valeur", "B", n)]),
        p.tableau("Autres temps", s, range(32, 36), "A", [("Heures / an", "B", n), ("Lié à", "C", {"blank": True, "kind": "text"})]),
        t("Accords-cadres : traitement d'eau et analyses", range(40, 45), prix),
        t("Accords-cadres : plomberie et protection incendie", range(47, 53), prix),
        t("Accords-cadres : filtres", range(55, 61), prix),
        t("Points lumineux et BAES", range(63, 69), [("Prix unitaire (€)", "B", {}), ("Durée de vie (ans)", "C", {"kind": "number"}),
                                                    ("€ / an", "D", {"fmt": "eur"})]),
        t("Quart technique : jours par an", range(73, 76), [("Jours ouvrés", "B", {}), ("Samedis", "C", {}),
                                                         ("Dimanches", "D", {}), ("Jours fériés", "E", {})]),
        t("Quart technique : prime par prise de quart", range(78, 81), [
            ("Jours ouvrés", "B", {}), ("Samedis", "C", {}), ("Dimanches", "D", {}), ("Jours fériés", "E", {}),
            ("Total (€ / an)", "F", {"fmt": "eur"})]),
        t("Quart technique : effectif", range(82, 85), [("Valeur", "B", {})]),
        t("Groupes froids", range(90, 95), [("Fréquence", "B", {"blank": True, "kind": "text"}), ("Temps annuel", "C", {"blank": True, "kind": "text"}),
                                          ("CHS véhicule et outillé (€)", "D", n), ("Pièces et conso (€ / an)", "E", n)]),
        p.tableau("Autres ratios", s, range(99, 121), lambda r: {"text": p.wb.texte(s, f"A{r}") or p.wb.texte(s, "A100")},
                  [("Valeur", "B", {}), ("Unité", "C", LECTURE)]),
        t("Ratios par typologie de bâtiment", range(126, 132), [(p.wb.texte(s, f"{c}125"), c, n) for c in "BCDEF"]),
    ]


def _materiel(p):
    s = "Materiel"
    fusion = {}
    for m in p.wb.f[s].merged_cells.ranges:
        for r in range(m.min_row, m.max_row + 1):
            fusion[(m.min_col, r)] = m.min_row

    def libelle(r):
        b, c = (p.wb.texte(s, f"{col}{fusion.get((i, r), r)}") for i, col in ((2, "B"), (3, "C")))
        return {"text": " · ".join(x for x in dict.fromkeys((b, c)) if x)}

    cols = [("Coût unitaire (€)", "D", {"blank": True, "kind": "number", "fmt": "eur"}), ("Nombre", "E", SAISIE),
            ("Amortissement (ans)", "F", {}), ("Total (€)", "G", {"fmt": "eur"}),
            ("Lisser dans", "H", {"blank": True, "list": LISSAGE}), ("Remarque", "I", LECTURE)]
    blocs = [("Outillage et formations individuels", range(6, 13), 13), ("Véhicules", range(17, 25), 25),
             ("Moyens informatiques et administratifs", range(29, 40), 40), ("Logiciels / GMAO", range(44, 51), 51),
             ("Moyens de levage", range(55, 63), 63), ("Gros outillages", range(68, 96), 96)]
    out = []
    for titre, rows, total in blocs:
        bloc = p.tableau(titre, s, rows, libelle, cols)
        if 50 in rows:  # Beeldi : montant saisi directement dans la colonne Total
            bloc["rows"][-1]["cells"][4] = p.champ(s, "G50", "Beeldi – Total", "number")
        out += [bloc, _form(None, [p.calcule(s, f"G{total}", "eur", "Total")], layout="totals")]
    out.append(p.tableau("Montant total lié à", s, range(102, 107), "B", [("Total (€)", "C", {"fmt": "eur"})], total=(107,)))
    return out


def _recapitulatif(p):
    s = "Récapitulatif"
    c = lambda cell, fmt=None: p.calcule(s, cell, fmt)
    return [{"type": "recap", "client": c("B3", "text"),
             "kpis": [{**c("B6", "eur"), "label": "Prix de vente HT"}, {**c("E6", "eur"), "label": "Dépenses directes"},
                      {**c("H6", "h"), "label": "Heures œuvrant / an"}, {**c("K6"), "label": "Effectif estimé"}],
             "roles": [{"label": p.wb.texte(s, f"B{r}"), "heures": c(f"C{r}"),
                        "etp": c(f"D{r}") if p.wb.formule(s, f"D{r}") else None} for r in range(10, 15)],
             "lots": [{"label": p.wb.texte(s, f"H{r}"), "heures": c(f"I{r}")} for r in range(10, 20)],
             "total_lots": c("I20"),
             "controles": [{"label": p.wb.texte(s, f"B{r}"), "valeur": c(f"F{r}", "text")} for r in range(18, 22)],
             "etp": [{"label": p.wb.texte(s, f"B{r}"), "valeur": c(f"C{r}")} for r in range(27, 30)]}]


@lru_cache(maxsize=1)
def _construit(_mtime):
    p = _Pages()
    pages = {"info_cdc": _info_cdc(p), "parametres": _parametres(p), "analyse": _analyse(p), "fdv": _fdv(p),
             "recapitulatif": _recapitulatif(p), "hypotheses": _hypotheses(p), "materiel": _materiel(p),
             "prestations": [{"type": "prestations", "categories": CATEGORIES}]}
    p.fields[PRESTATIONS] = {"kind": "prestations", "default": _prestations_du_template(p.wb), "label": "Prestations"}
    entetes = [c.value for c in p.wb.f["equipements"][1]][:27]
    return {"pages": pages, "fields": p.fields, "calc": p.calc, "entetes": entetes}


def schema() -> dict:
    return _construit(TEMPLATE.stat().st_mtime)


def defauts() -> dict:
    return {k: f["default"] for k, f in schema()["fields"].items()}


def _prestations_du_template(wb):
    return [dict(zip(PRESTATIONS_COLS, r)) for r in wb.v["Prestations"].iter_rows(min_row=2, max_col=8, values_only=True)
            if r[1]]


# =============================================================== contrôle des saisies

def controle(key, v):
    """Valeur saisie -> valeur propre. ValueError avec un message en français si elle est refusée."""
    f = schema()["fields"].get(key)
    if f is None:
        raise ValueError(f"{key} : cette cellule n'est pas une case de saisie.")
    if f["kind"] == "prestations":
        return _controle_prestations(v)
    if isinstance(v, str):
        v = v.strip()
    if v is None or v == "":
        return AUTO if AUTO in (f["options"] or ()) else None
    nom = f["label"]
    if f["kind"] == "list":
        if v not in f["options"]:
            raise ValueError(f"{nom} : « {v} » n'est pas dans la liste ({', '.join(f['options'])}).")
        return v
    if f["kind"] == "text":
        return str(v)[:1000]
    if f["kind"] == "date":
        try:
            return date.fromisoformat(str(v)).isoformat()
        except ValueError:
            raise ValueError(f"{nom} : date illisible.") from None
    if isinstance(v, bool) or not isinstance(v, (int, float)) or not math.isfinite(v):
        raise ValueError(f"{nom} : entrez un nombre.")
    pct = f["kind"] == "percent"
    for borne, mauvais, mot in ((f["min"], lambda b: v < b, "au moins"), (f["max"], lambda b: v > b, "au plus")):
        if borne is not None and mauvais(borne):
            raise ValueError(f"{nom} : la valeur doit être {mot} {f'{borne * 100:g} %' if pct else f'{borne:g}'}.")
    return v


def _controle_prestations(lignes):
    if not isinstance(lignes, list) or not all(isinstance(l, dict) for l in lignes):
        raise ValueError("Prestations : format inattendu.")
    if len(lignes) > PRESTATIONS_MAX:
        raise ValueError(f"Prestations : {PRESTATIONS_MAX} lignes au maximum.")
    out = []
    for i, l in enumerate(lignes, 1):
        propre = {c: (str(l[c]).strip()[:500] or None) if l.get(c) is not None else None
                  for c in PRESTATIONS_COLS if c != "montant"}
        m = l.get("montant")
        if m is not None and (isinstance(m, bool) or not isinstance(m, (int, float)) or not math.isfinite(m)):
            raise ValueError(f"Prestations, ligne {i} : le montant doit être un nombre.")
        propre["montant"] = m
        if not any(v is not None for c, v in propre.items() if c != "categorie"):
            continue  # ligne vide
        if propre["categorie"] not in CATEGORIES:
            raise ValueError(f"Prestations, ligne {i} : choisissez une catégorie.")
        if not propre["id"]:
            raise ValueError(f"Prestations, ligne {i} : indiquez l'ID de l'équipement.")
        out.append(propre)
    return out


def controle_ensemble(entrees):
    """Règles entre plusieurs champs : le prix de vente divise par 1 - (MCO + MB)."""
    mco = entrees.get("FDV!B72") or 0
    for cell, nom in (("FDV!B73", "MCO + MB"), ("FDV!H84", "MCO + MB du P5")):
        if mco + (entrees.get(cell) or 0) >= 1:
            raise ValueError(f"{nom} : le total des marges doit rester inférieur à 100 %.")
