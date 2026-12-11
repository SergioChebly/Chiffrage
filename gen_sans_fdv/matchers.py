"""Méthodes de correspondance : exacte, approchée (rapidfuzz) et TF-IDF (scikit-learn)."""
from collections import defaultdict
from dataclasses import dataclass, field

from rapidfuzz import fuzz, process

try:
    from sklearn.feature_extraction.text import TfidfVectorizer
    from sklearn.metrics.pairwise import cosine_similarity
except ModuleNotFoundError:  # make_test_set.py fonctionne sans ; le matching, non
    TfidfVectorizer = cosine_similarity = None

from normalize import normalize, strip_sizes

MOT_CONNU_MIN = 82       # fuzz.ratio mini avec un mot de la base pour qu'un mot client compte
MOT_PRESENT_MIN = 80     # fuzz.ratio mini pour dire qu'un mot client est présent dans un libellé


@dataclass
class BaseIndex:
    """Base prête pour le matching : libellés + alias, déjà normalisés."""
    labels: dict = field(default_factory=dict)                     # ID -> libellé standard
    exact: dict = field(default_factory=lambda: defaultdict(set))  # nom normalisé -> {ID}
    entries: list = field(default_factory=list)                    # [(ID, texte sans tailles)]
    vectorizer: object = None     # TF-IDF caractères (3-5) appris sur les entrées
    entry_matrix: object = None   # vecteurs TF-IDF des entrées
    vocab: list = field(default_factory=list)  # mots de la base
    excluded_aliases: int = 0                  # alias ignorés (évaluation)
    _word_cache: dict = field(default_factory=dict)


def build_index(equipements, aliases, abbrevs=None, exclude_aliases=None) -> BaseIndex:
    """equipements : DataFrame (ID, Libelle standard) ; aliases : DataFrame (ID equipement, Nom client).

    exclude_aliases : noms normalisés à ne pas charger comme alias (évaluation sans triche).
    """
    exclude_aliases = exclude_aliases or set()
    if TfidfVectorizer is None:
        raise SystemExit("scikit-learn n'est pas installé. Lancez :  python -m pip install scikit-learn")
    index = BaseIndex()
    for eq_id, label in zip(equipements["ID"], equipements["Libelle standard"]):
        eq_id, label = str(eq_id).strip(), str(label).strip()
        index.labels[eq_id] = label
        _add(index, eq_id, normalize(label, abbrevs))
    for eq_id, name in zip(aliases["ID equipement"], aliases["Nom client"]):
        eq_id = str(eq_id).strip()
        norm = normalize(name, abbrevs)
        if norm in exclude_aliases:
            index.excluded_aliases += 1
        elif eq_id in index.labels:
            _add(index, eq_id, norm)

    texts = [text for _, text in index.entries]
    index.vectorizer = TfidfVectorizer(analyzer="char_wb", ngram_range=(3, 5))
    index.entry_matrix = index.vectorizer.fit_transform(texts)
    index.vocab = sorted({w for t in texts for w in t.split()})
    return index


def _add(index: BaseIndex, eq_id: str, norm: str):
    if not norm:
        return
    index.exact[norm].add(eq_id)
    entry = (eq_id, strip_sizes(norm))
    if entry not in index.entries:
        index.entries.append(entry)


def exact_match(index: BaseIndex, norm: str) -> set:
    """(a) IDs dont le libellé ou un alias normalisé est identique au nom client normalisé."""
    return set(index.exact.get(norm, set()))


def word_familiarity(index: BaseIndex, word: str) -> float:
    """0-100 : ressemblance du mot avec le mot le plus proche du vocabulaire de la base.

    'doesuse' -> 'doseuse' 86, 'gaezux' -> 'gazeux' 83 (fautes : gardés) ;
    'nord' 57, 'bat' 67, 'existant' 67, 'carrier' 80 (inconnus : ignorés).
    fuzz.ratio est utilisé ici plutôt que le cosinus TF-IDF : sur des mots courts, une
    inversion de lettres casse la plupart des n-grammes ('doesuse' -> 0.43 en TF-IDF).
    """
    if word not in index._word_cache:
        best = process.extractOne(word, index.vocab, scorer=fuzz.ratio)
        index._word_cache[word] = best[1] if best else 0.0
    return index._word_cache[word]


def known_words(index: BaseIndex, text: str) -> list:
    """Mots du nom client qui ressemblent à un mot de la base (les autres pèsent peu)."""
    return [w for w in text.split() if word_familiarity(index, w) >= MOT_CONNU_MIN]


def fuzzy_match(index: BaseIndex, text: str) -> dict:
    """(b) Moyenne token_set_ratio / token_sort_ratio (0-100) par ID, meilleur libellé/alias.

    token_set seul donne 100 dès que le libellé est contenu dans le nom client ;
    token_sort pénalise les mots en trop, la moyenne évite ce faux 100.
    """
    scores = {}
    if not text:
        return scores
    for eq_id, candidate in index.entries:
        s = (fuzz.token_set_ratio(text, candidate) + fuzz.token_sort_ratio(text, candidate)) / 2
        if s > scores.get(eq_id, -1):
            scores[eq_id] = s
    return scores


def tfidf_match(index: BaseIndex, text: str) -> dict:
    """(c) Similarité cosinus TF-IDF (0-100) par ID. Les n-grammes inconnus de la base ne comptent pas,
    et les n-grammes fréquents (ex. 'piscine', 43 libellés) pèsent moins que les rares ('doseuse')."""
    scores = {}
    if not text:
        return scores
    sims = cosine_similarity(index.vectorizer.transform([text]), index.entry_matrix)[0]
    for (eq_id, _), s in zip(index.entries, sims):
        s = 100 * float(s)
        if s > scores.get(eq_id, -1):
            scores[eq_id] = s
    return scores


def missing_words(index: BaseIndex, words: list, eq_id: str) -> list:
    """Mots client absents de tous les libellés/alias de l'ID (tolère les fautes de frappe)."""
    cand_words = {w for i, t in index.entries if i == eq_id for w in t.split()}
    return [w for w in words
            if not any(w == c or fuzz.ratio(w, c) >= MOT_PRESENT_MIN for c in cand_words)]


def tiebreak_score(index: BaseIndex, text: str, eq_id: str) -> float:
    """Départage des ex-aequo : token_sort_ratio pénalise les mots en trop d'un côté."""
    return max((fuzz.token_sort_ratio(text, c) for i, c in index.entries if i == eq_id), default=0)
