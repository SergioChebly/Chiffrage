"""Crée test_set.xlsx : ~150 noms "façon client" avec l'ID attendu.

Les variantes sont fabriquées à partir des libellés de la base (graine fixe :
le fichier est identique à chaque exécution).
"""
import random
import re
import sys

import pandas as pd

from engine import DEFAULT_BASE, load_base
from normalize import parse_ranges

SEED = 42
NB_CONNUS = 135
OUT = "test_set.xlsx"

# Noms absents de la base (ID attendu = "Nouveau")
NOUVEAUX = [
    "Machine à café", "Distributeur automatique de boissons", "Lave-vaisselle industriel",
    "Four mixte cuisine", "Compacteur à déchets", "Éolienne", "Panneau photovoltaïque toiture",
    "Défibrillateur DAE", "Baie informatique", "Arrosage automatique espaces verts",
    "Tondeuse autoportée", "Monte-charge", "Quai niveleur", "Friteuse électrique", "Horloge mère",
]

# Écriture abrégée côté client : (motif dans le libellé, abréviation)
ABREGER = [
    (r"pompe a chaleur", "PAC"), (r"groupe electrog[eè]ne", "GE"), (r"\bonduleur\b", "UPS"),
    (r"\bR\.I\.A\b", "RIA"), (r"H\.T\./ ?B\.T\.", "HT/BT"), (r"armoire electrique", "Arm. élec."),
]
# Écriture développée côté client : (abréviation dans le libellé, forme longue)
DEVELOPPER = [
    (r"\bCTA\b", "Centrale de traitement d'air"), (r"\bTGBT\b", "Tableau général BT"),
    (r"\bECS\b", "eau chaude sanitaire"), (r"\bBAES\b", "Bloc autonome d'éclairage de sécurité"),
    (r"\(VMC\)", "VMC"), (r"\bPAC\b", "pompe à chaleur"), (r"\bHT\b", "haute tension"),
    (r"\bBT\b", "basse tension"),
]
ACCENTS = {
    "chaudiere": "chaudière", "electrique": "électrique", "electriques": "électriques",
    "securite": "sécurité", "detecteur": "détecteur", "detection": "détection", "reseau": "réseau",
    "reseaux": "réseaux", "eclairage": "éclairage", "generateur": "générateur",
    "echangeur": "échangeur", "aerotherme": "aérotherme", "refrigeree": "réfrigérée",
    "regulation": "régulation", "atmospherique": "atmosphérique", "recuperateur": "récupérateur",
    "desenfumage": "désenfumage", "helicoide": "hélicoïde", "interieure": "intérieure",
    "exterieure": "extérieure", "debitmetre": "débitmètre", "fumees": "fumées",
    "general": "général", "eviers": "éviers", "detendeur": "détendeur", "decanteur": "décanteur",
    "electronique": "électronique", "glacee": "glacée", "detente": "détente", "a": "à",
    "aerorefrigerante": "aéroréfrigérante", "energie": "énergie", "prefiltre": "préfiltre",
}
MARQUES = ["Carrier", "Daikin", "Atlantic", "Viessmann", "Grundfos", "Schneider", "Legrand",
           "Otis", "Siemens", "Hager", "Wilo", "De Dietrich", "Trane", "Aldes"]
BRUIT = ["existant", "RDC", "Bât. A", "Bât B", "niveau -1", "R+2", "(ancien)", "zone Nord",
         "à remplacer", "- existant", "N°2"]

RANGE_TEXT = re.compile(
    r"\(?\s*(?:[<>]=?\s*)?\d+\s*(?:kw|m3/h|l|a|m2|m²)?(?:\s*(?:-|a)\s*\d+)?\s*(?:kw|m3/h|l|a|m2|m²)\b\s*\)?",
    re.IGNORECASE,
)


def pick_size(rng, unit, lo, hi):
    """Une valeur 'ronde' dans la plage, écrite à la façon d'un client."""
    if hi == float("inf"):
        hi = lo * 3
    if lo == 0:
        lo = hi * 0.2
    v = rng.uniform(lo + (hi - lo) * 0.1, hi - (hi - lo) * 0.1)
    step = 1000 if v >= 10000 else 100 if v >= 1000 else 10 if v >= 100 else 5
    v = max(step, int(round(v / step) * step))
    if unit == "kw":
        fmt = rng.choice(["{v} kW", "{v}KW", "{v} kw", "{v}kW", "P={v} kW"])
    elif unit == "m3h":
        fmt = rng.choice(["{v} m3/h", "{v}m3/h", "{v} m³/h", "{s} m3/h"])
    elif unit == "l":
        fmt = rng.choice(["{v} L", "{v} litres", "{v}l"])
    elif unit == "a":
        fmt = rng.choice(["{v} A", "{v}A"])
    else:
        fmt = rng.choice(["{v} m²", "{v} m2"])
    return fmt.format(v=v, s=f"{v:,}".replace(",", " "))


def t_size(rng, label):
    ranges = parse_ranges(label)
    if not ranges:
        return label
    size = pick_size(rng, *ranges[0])
    return " ".join(RANGE_TEXT.sub(f" {size} ", label, count=1).split())


def t_abbrev(rng, label):
    for pattern, repl in rng.sample(ABREGER + DEVELOPPER, len(ABREGER + DEVELOPPER)):
        if re.search(pattern, label, re.IGNORECASE):
            return re.sub(pattern, repl, label, count=1, flags=re.IGNORECASE)
    return label


def t_accents(rng, label):
    words = [ACCENTS.get(w.lower(), w) if w.islower() or w.istitle() else w for w in label.split()]
    out = " ".join(words)
    return out.upper() if rng.random() < 0.35 else out


def t_typo(rng, label):
    words = label.split()
    idx = [i for i, w in enumerate(words) if len(w) >= 5 and w.isalpha()]
    if not idx:
        return label
    i = rng.choice(idx)
    w = words[i]
    p = rng.randrange(1, len(w) - 1)
    kind = rng.choice(["swap", "drop", "double", "replace"])
    if kind == "swap":
        w = w[:p] + w[p + 1] + w[p] + w[p + 2:]
    elif kind == "drop":
        w = w[:p] + w[p + 1:]
    elif kind == "double":
        w = w[:p] + w[p] + w[p:]
    else:
        w = w[:p] + rng.choice("aeiourstn") + w[p + 1:]
    words[i] = w
    return " ".join(words)


def t_order(rng, label):
    # Une taille ("30 000 m3/h", "P=500 kW") reste un seul bloc quand on déplace les mots
    glued = re.sub(r"(?<=\d) (?=\d{3}\b)|(?<=\d) (?=(kw|m3/h|m³/h|m3|m²|m2|l|a|litres)\b)", "~",
                   label.replace(" - ", " "), flags=re.IGNORECASE)
    words = glued.split(" ")
    if len(words) < 2:
        return label
    k = rng.randrange(1, len(words))
    return " ".join(words[k:] + words[:k]).replace("~", " ")


def t_extra(rng, label):
    extra = rng.choice(MARQUES) if rng.random() < 0.5 else rng.choice(BRUIT)
    return f"{extra} {label}" if rng.random() < 0.3 else f"{label} {extra}"


def make_variant(rng, label):
    applied = []
    name = label
    if parse_ranges(label):
        name, applied = t_size(rng, name), ["taille"]
    abbreviable = any(re.search(p, label, re.IGNORECASE) for p, _ in ABREGER + DEVELOPPER)
    if abbreviable and rng.random() < 0.8:
        name = t_abbrev(rng, name)
        applied.append("abréviation")
    others = [("accents/casse", t_accents), ("faute de frappe", t_typo),
              ("ordre des mots", t_order), ("mots en plus", t_extra)]
    for tag, fn in rng.sample(others, rng.choice([1, 1, 2])):
        new = fn(rng, name)
        if new != name:
            name = new
            applied.append(tag)
    if name.strip().lower() == label.strip().lower():
        name, applied = t_extra(rng, name), applied + ["mots en plus"]
    return name, ", ".join(applied)


def main():
    rng = random.Random(SEED)
    equipements, _ = load_base(DEFAULT_BASE)
    equipements = equipements[~equipements["ID"].astype(str).str.startswith("TEC-")]

    sized = equipements[equipements["Libelle standard"].map(lambda l: bool(parse_ranges(l)))]
    others = equipements.drop(sized.index)
    n_others = max(0, NB_CONNUS - len(sized))
    chosen = pd.concat([sized, others.sample(n=min(n_others, len(others)), random_state=SEED)])

    rows = []
    for eq_id, label in zip(chosen["ID"], chosen["Libelle standard"]):
        name, how = make_variant(rng, str(label))
        rows.append({"Nom client": name, "ID attendu": eq_id, "Variante": how})
    for name in NOUVEAUX:
        rows.append({"Nom client": name, "ID attendu": "Nouveau", "Variante": "hors base"})

    df = pd.DataFrame(rows).sample(frac=1, random_state=SEED).reset_index(drop=True)
    df.to_excel(OUT, index=False)
    print(f"{len(df)} lignes écrites dans {OUT} ({len(chosen)} connues, {len(NOUVEAUX)} nouvelles)")


if __name__ == "__main__":
    sys.exit(main())
