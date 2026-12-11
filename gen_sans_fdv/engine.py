"""Moteur : pour un nom client, renvoie le top 3 des IDs, les scores et la décision."""
import csv
import json
import warnings
from pathlib import Path

import pandas as pd

from matchers import (build_index, exact_match, fuzzy_match, known_words, missing_words,
                      tfidf_match, tiebreak_score)
from normalize import extract_sizes, load_abbreviations, normalize, parse_ranges, strip_sizes

# ------------------------------------------------------------ réglages
# Base de gammes : dans le dossier gen_sans_fdv_html (à côté de gen_sans_fdv), utilisée par les deux interfaces.
DEFAULT_BASE = Path(__file__).resolve().parent.parent / "gen_sans_fdv_html" / "gamme_v4.xlsx"
SETTINGS_FILE = Path(__file__).with_name("settings.json")  # écrit par learn.py
EXCLUSIONS_FILE = Path(__file__).with_name("exclusions_learned.csv")  # écrit par learn.py
SEUIL_AUTO = 90        # score >= 90       -> "Auto"      (remplacé par settings.json s'il existe)
SEUIL_A_VALIDER = 70   # 70 <= score < 90  -> "À valider" ; < 70 -> "Nouveau"
ECART_EGALITE = 3      # top 1 et top 2 à moins de N points -> au mieux "À valider"
POIDS_TFIDF = 0.3      # score = (1 - POIDS_TFIDF) x fuzzy + POIDS_TFIDF x TF-IDF
BONUS_TAILLE = 10      # taille client dans la plage du libellé (ex. 250 kW dans 100-399kW)
MALUS_TAILLE = 10      # taille client hors de la plage (même unité)
MOTS_ABSENTS_MAX = 1   # plus de N mots client "connus" absents du libellé choisi -> pas "Auto"
TOP_N = 3

AUTO, A_VALIDER, NOUVEAU, VIDE = "Auto", "À valider", "Nouveau", "Vide"
# Motifs (début de texte stable : learn.py s'en sert pour recalculer les seuils)
MOTIF_EXACT = "correspondance exacte"
MOTIF_TAILLE = "taille seule"
MOTIF_NON_PRIS = "déjà marqué non pris en compte"
# Valeur de « ID validé » pour une ligne exclue du chiffrage
NON_PRIS = "NON PRIS EN COMPTE"


def load_exclusions(path=EXCLUSIONS_FILE) -> list:
    """Noms clients (bruts) déjà marqués « Non pris en compte » (appris par learn.py)."""
    if path is None or not Path(path).exists():
        return []
    with open(path, encoding="utf-8-sig", newline="") as f:
        return [row["nom"] for row in csv.DictReader(f, delimiter=";") if row.get("nom")]


def load_settings(path=SETTINGS_FILE) -> dict:
    """Seuils appris par learn.py ; valeurs par défaut ci-dessus si le fichier n'existe pas."""
    settings = {"SEUIL_AUTO": SEUIL_AUTO, "SEUIL_A_VALIDER": SEUIL_A_VALIDER}
    path = Path(path)
    if path.exists():
        data = json.loads(path.read_text(encoding="utf-8"))
        settings.update({k: data[k] for k in settings if k in data})
    return settings


def load_base(path=DEFAULT_BASE):
    """Lit les feuilles Equipements et Alias (lecture seule)."""
    with warnings.catch_warnings():
        warnings.simplefilter("ignore", UserWarning)  # "Data Validation extension is not supported"
        equipements = pd.read_excel(path, sheet_name="Equipements", usecols=["ID", "Libelle standard"])
        try:
            aliases = pd.read_excel(path, sheet_name="Alias", usecols=["ID equipement", "Nom client"])
        except ValueError:  # feuille Alias absente
            aliases = pd.DataFrame(columns=["ID equipement", "Nom client"])
    equipements = equipements.dropna(subset=["ID", "Libelle standard"])
    aliases = aliases.dropna(subset=["ID equipement", "Nom client"])
    return equipements, aliases


class MatchingEngine:
    def __init__(self, base_path=DEFAULT_BASE, abbreviations_path=None,
                 ecart_egalite=ECART_EGALITE, poids_tfidf=POIDS_TFIDF, exclude_aliases=None,
                 exclusions_path=EXCLUSIONS_FILE):
        self.abbrevs = load_abbreviations(abbreviations_path)
        # normalisés avec les abréviations actuelles (elles peuvent avoir changé depuis l'apprentissage)
        self.exclusions = {normalize(n, self.abbrevs) for n in load_exclusions(exclusions_path)} - {""}
        equipements, aliases = load_base(base_path)
        if exclude_aliases:  # noms bruts -> normalisés
            exclude_aliases = {normalize(n, self.abbrevs) for n in exclude_aliases}
        self.index = build_index(equipements, aliases, self.abbrevs, exclude_aliases)
        self.ranges = {i: parse_ranges(lbl) for i, lbl in self.index.labels.items()}
        self.ecart_egalite = ecart_egalite
        self.poids_tfidf = poids_tfidf
        settings = load_settings()
        self.seuil_auto = settings["SEUIL_AUTO"]
        self.seuil_a_valider = settings["SEUIL_A_VALIDER"]

    def _size_adjust(self, eq_id, sizes):
        """+BONUS si toutes les tailles client sont dans une plage du libellé, -MALUS si hors plage."""
        adjust = 0
        for unit, lo, hi in self.ranges.get(eq_id, []):
            values = [v for u, v in sizes if u == unit]
            if values:
                adjust = BONUS_TAILLE if all(lo <= v <= hi for v in values) else -MALUS_TAILLE
                if adjust > 0:
                    break
        return adjust

    def match(self, client_name) -> dict:
        norm = normalize(client_name, self.abbrevs)
        result = {"nom_client": client_name, "nom_normalise": norm, "candidats": [],
                  "decision": VIDE, "motif": "", "score_texte": None, "exclusion_proposee": False}
        if not norm:
            return result

        text = strip_sizes(norm)
        known = known_words(self.index, text)
        core = " ".join(known) or text        # les mots inconnus de la base pèsent peu
        sizes = extract_sizes(client_name)
        exact_ids = exact_match(self.index, norm)

        fuzzy = fuzzy_match(self.index, core)
        tfidf = tfidf_match(self.index, core)
        w = self.poids_tfidf
        text_scores = {i: (1 - w) * fuzzy.get(i, 0) + w * tfidf.get(i, 0) for i in set(fuzzy) | set(tfidf)}

        scores = {}
        for eq_id, s in text_scores.items():
            scores[eq_id] = max(0, min(100, s + (self._size_adjust(eq_id, sizes) if sizes else 0)))
        for eq_id in exact_ids:
            scores[eq_id] = text_scores[eq_id] = 100

        ranked = sorted(scores.items(), key=lambda kv: (kv[0] in exact_ids, kv[1]), reverse=True)
        best = ranked[: TOP_N + 10]
        best.sort(key=lambda kv: (kv[0] in exact_ids, round(kv[1], 6), tiebreak_score(self.index, core, kv[0])),
                  reverse=True)
        top = best[:TOP_N]

        result["candidats"] = [(i, self.index.labels[i], round(s)) for i, s in top]
        if top:
            result["score_texte"] = round(text_scores.get(top[0][0], 0))
        nb_inconnus = len(text.split()) - len(known)
        result["decision"], result["motif"] = self._decide(top, exact_ids, text_scores, known, nb_inconnus)
        if norm in self.exclusions:  # déjà exclu par un humain : on le repropose, jamais en "Auto"
            result["decision"] = A_VALIDER
            result["motif"] = " ; ".join(m for m in (MOTIF_NON_PRIS, result["motif"]) if m)
            result["exclusion_proposee"] = True
        return result

    def _blocking_reasons(self, top, known, nb_inconnus):
        """Raisons d'empêcher "Auto", indépendantes des seuils (learn.py les relit)."""
        reasons = []
        top_id, s1 = top[0]
        if len(top) > 1 and s1 - top[1][1] < self.ecart_egalite:
            reasons.append(f"ex aequo avec {top[1][0]}")
        absents = missing_words(self.index, known, top_id)
        if len(absents) > MOTS_ABSENTS_MAX:
            reasons.append("mots absents du libellé : " + ", ".join(absents))
        if nb_inconnus > len(known):
            reasons.append("nom surtout composé de mots inconnus de la base")
        return reasons

    def _decide(self, top, exact_ids, text_scores, known, nb_inconnus=0):
        if not top:
            return NOUVEAU, ""
        top_id, s1 = top[0]
        if len(exact_ids) == 1 and top_id in exact_ids:
            return AUTO, MOTIF_EXACT
        reasons = self._blocking_reasons(top, known, nb_inconnus)
        text_score = text_scores.get(top_id, 0)
        if s1 >= self.seuil_auto and text_score < self.seuil_auto:
            reasons.append(f"{MOTIF_TAILLE} (score sans la taille : {round(text_score)})")
        motif = " ; ".join(reasons)
        if s1 < self.seuil_a_valider:
            return NOUVEAU, motif
        if s1 < self.seuil_auto or reasons:
            return A_VALIDER, motif
        return AUTO, motif
