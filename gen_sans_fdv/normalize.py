"""Normalisation des noms d'équipements (base et fichiers clients).

La même fonction est appliquée des deux côtés : libellés de la base, alias
et noms clients. C'est ce qui permet la correspondance exacte.
"""
import csv
import math
import re
import unicodedata
from pathlib import Path

ABBREVIATIONS_FILE = Path(__file__).with_name("abbreviations.csv")                  # manuel
LEARNED_ABBREVIATIONS_FILE = Path(__file__).with_name("abbreviations_learned.csv")  # learn.py

# Mots vides supprimés. "a", "d", "l", "au", "aux" ajoutés à la liste demandée :
# ils viennent de "à", "d'air", "l'eau"... et n'apportent rien au matching.
FILLER_WORDS = {
    "de", "du", "des", "la", "le", "les", "pour", "avec", "et",
    "a", "d", "l", "au", "aux",
}

# Unités reconnues -> forme canonique (utilisée pour coller "500 kW" en "500kw"
# et pour comparer les tailles aux plages de la base).
_UNIT_PATTERN = r"(kva|kw|mw|w|m3h|m3|m2|l|a|v)"
_SIZE_TOKEN = re.compile(r"^\d+(\.\d+)?" + _UNIT_PATTERN + r"?$")


def _strip_accents(text: str) -> str:
    text = text.replace("œ", "oe").replace("Œ", "oe").replace("æ", "ae")
    decomposed = unicodedata.normalize("NFKD", text)  # aussi : ³ -> 3, ² -> 2
    return "".join(c for c in decomposed if not unicodedata.combining(c))


def _clean_text(text) -> str:
    """Minuscules, sans accents, unités et nombres harmonisés, sans ponctuation."""
    if text is None or (isinstance(text, float) and math.isnan(text)):
        return ""
    s = _strip_accents(str(text)).lower()
    # Sigles à points : R.I.A -> ria, H.T./B.T. -> ht/bt
    s = re.sub(r"(?<=\b[a-z])\.", "", s)
    # Séparateurs de milliers : "10 000" -> "10000"
    s = re.sub(r"(?<=\d)[ .](?=\d{3}\b)", "", s)
    # Décimales : "2,5" -> "2.5"
    s = re.sub(r"(?<=\d),(?=\d)", ".", s)
    # Unités écrites en toutes lettres ou avec barre
    s = re.sub(r"m3\s*/\s*h\b|m3\.h\b", "m3h", s)
    s = re.sub(r"\b(litres?|liters?|lt)\b", "l", s)
    s = re.sub(r"\bkilowatts?\b", "kw", s)
    # Ponctuation -> espace (le point est gardé seulement entre deux chiffres)
    s = re.sub(r"[^a-z0-9.]", " ", s)
    s = re.sub(r"\.(?!\d)|(?<!\d)\.", " ", s)
    # Coller nombre + unité : "500 kw" -> "500kw" (pas "100 a 200" = plage)
    s = re.sub(r"(\d)\s+" + _UNIT_PATTERN + r"\b(?!\s*\d)", r"\1\2", s)
    return " ".join(s.split())


def _singular(token: str) -> str:
    """Pluriel simple : 'racleurs' -> 'racleur' (pas 'bois', 'vis', 'gaz'...)."""
    if len(token) >= 5 and token.endswith("s") and not token.endswith(("ss", "is", "us", "os", "as")):
        return token[:-1]
    return token


def load_abbreviations(path=None) -> dict:
    """{abrev normalisée: développé normalisé}.

    Sans argument : abbreviations_learned.csv (appris par learn.py) puis abbreviations.csv
    (manuel), le fichier manuel l'emportant en cas de conflit.
    """
    if path is None:
        abbrevs = _read_abbreviations(LEARNED_ABBREVIATIONS_FILE)
        abbrevs.update(_read_abbreviations(ABBREVIATIONS_FILE))
        return abbrevs
    return _read_abbreviations(path)


def _read_abbreviations(path) -> dict:
    abbrevs = {}
    path = Path(path)
    if not path.exists():
        return abbrevs
    with open(path, encoding="utf-8-sig", newline="") as f:
        for row in csv.DictReader(f, delimiter=";"):
            key = _clean_text(row.get("abrev", ""))
            value = row.get("developpe", "")
            if key and value:
                expanded = [t for t in _clean_text(value).split() if t not in FILLER_WORDS]
                abbrevs[key] = " ".join(_singular(t) for t in expanded)
    return abbrevs


_DEFAULT_ABBREVS = None


def normalize(text, abbrevs=None) -> str:
    """Nom brut -> nom normalisé (chaîne de mots séparés par des espaces)."""
    global _DEFAULT_ABBREVS
    if abbrevs is None:
        if _DEFAULT_ABBREVS is None:
            _DEFAULT_ABBREVS = load_abbreviations()
        abbrevs = _DEFAULT_ABBREVS
    tokens = []
    for token in _clean_text(text).split():
        if token in FILLER_WORDS:
            continue
        single = _singular(token)  # "ctas" -> "cta"
        if token in abbrevs:
            tokens.extend(abbrevs[token].split())
        elif single in abbrevs:
            tokens.extend(abbrevs[single].split())
        else:
            tokens.append(single)
    return " ".join(tokens)


def strip_sizes(normalized: str) -> str:
    """Retire les tailles et nombres ('500kw', '5000m3h', '2') pour la partie texte.

    Les tailles sont traitées à part (bonus de plage dans engine.py).
    S'il ne reste rien, on garde le nom complet.
    """
    kept = [t for t in normalized.split() if not _SIZE_TOKEN.match(t)]
    return " ".join(kept) if kept else normalized


# ---------------------------------------------------------------- tailles

_UNIT_CANON = {"kw": "kw", "mw": "kw", "w": "kw", "kva": "kva", "m3h": "m3h",
               "m2": "m2", "l": "l", "a": "a", "v": "v"}
_UNIT_FACTOR = {"mw": 1000.0, "w": 0.001}
_NUM = r"(\d+(?:\.\d+)?)"
_UNIT = r"(kva|kw|mw|w|m3h|m2|l|a|v)\b"


def _size_text(text) -> str:
    """Texte préparé pour lire les tailles (garde < > = -)."""
    if text is None or (isinstance(text, float) and math.isnan(text)):
        return ""
    s = _strip_accents(str(text)).lower()
    s = re.sub(r"(?<=\d)[ .](?=\d{3}\b)", "", s)
    s = re.sub(r"(?<=\d),(?=\d)", ".", s)
    s = re.sub(r"m3\s*/\s*h\b|m3\.h\b", "m3h", s)
    s = re.sub(r"\b(litres?|liters?|lt)\b", "l", s)
    s = re.sub(r"\bkilowatts?\b", "kw", s)
    return s


def _canon(value: str, unit: str):
    return _UNIT_CANON[unit], float(value) * _UNIT_FACTOR.get(unit, 1.0)


def extract_sizes(text) -> list:
    """Tailles écrites dans un nom client : [('kw', 500.0), ...]."""
    s = _size_text(text)
    return [_canon(v, u) for v, u in re.findall(_NUM + r"\s*" + _UNIT, s)]


def parse_ranges(text) -> list:
    """Plages écrites dans un libellé de la base : [('kw', 100.0, 399.0), ...].

    Formats gérés : '100-399kW', '1000kw a 2000kw', '<1000kw', '>=1000kW', '< 500 l'.
    """
    s = _size_text(text)
    ranges = []
    pattern = _NUM + r"\s*" + r"(?:" + _UNIT + r")?\s*(?:-|a|to)\s*" + _NUM + r"\s*" + _UNIT
    for lo, u1, hi, u2 in re.findall(pattern, s):
        unit, lo_v = _canon(lo, u1 or u2)
        _, hi_v = _canon(hi, u2)
        ranges.append((unit, lo_v, hi_v))
    s = re.sub(pattern, " ", s)
    for op, v, u in re.findall(r"(<=|>=|<|>)\s*" + _NUM + r"\s*" + _UNIT, s):
        unit, val = _canon(v, u)
        ranges.append((unit, 0.0, val) if op.startswith("<") else (unit, val, math.inf))
    return ranges


if __name__ == "__main__":
    import sys
    for arg in sys.argv[1:] or ["CTA 6 000 m³/h - Carrier (existant)", "Chaudière gaz 250 KW avec brûleur", "R.I.A"]:
        print(f"{arg!r:45} -> {normalize(arg)!r}   tailles={extract_sizes(arg)}")
