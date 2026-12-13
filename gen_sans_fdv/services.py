"""Fonctions métier appelées par l'interface (Streamlit aujourd'hui, FastAPI demain).

Aucune dépendance à Streamlit ici : uniquement des fonctions Python qui prennent et
renvoient des données simples (dict, list, str, DataFrame).
"""
import json
import os
import re
import statistics
import tempfile
import unicodedata
import warnings
from datetime import datetime
from pathlib import Path

import pandas as pd
from rapidfuzz import fuzz, process

from base_writer import BaseChangedError, append_plain_rows, append_rows, backup_base
from client_reader import FormatError, open_client_file
from engine import (A_VALIDER, AUTO, DEFAULT_BASE, EXCLUSIONS_FILE, MOTIF_EXACT, MOTIF_NON_PRIS, MOTIF_TAILLE,
                    NON_PRIS, NOUVEAU, SETTINGS_FILE, VIDE, MatchingEngine)
from learn import LearningError, learn_from_files
from normalize import LEARNED_ABBREVIATIONS_FILE, normalize

HERE = Path(__file__).parent
SESSIONS_DIR = HERE / "sessions"
EXPORTS_DIR = HERE / "exports"
BASE = Path(DEFAULT_BASE)

INTERVENANTS = ["Équipe", "Renfort", "Sous-traitant", "Petite maintenance"]
_INTERVENANT_COLS = {"Équipe": "Equipe", "Renfort": "Renfort", "Sous-traitant": "Sous-traitant",
                     "Petite maintenance": "Petite maintenance"}

# Types de choix enregistrés dans une session
CHOIX_AUTO = "auto"              # ligne sûre acceptée
CHOIX_SUGGESTION = "suggestion"  # une des 3 suggestions
CHOIX_AUTRE = "autre"            # équipement cherché dans toute la base
CHOIX_NOUVEAU = "nouveau"        # nouvel équipement à créer
CHOIX_CREE = "cree"              # nouvel équipement créé dans la base
CHOIX_SOUS_TRAITE = "sous_traite"  # équipement identifié mais sous-traité : heures internes à 0
CHOIX_EXCLU = "exclu"            # ligne non prise en compte dans le chiffrage : heures à 0

THERMOGRAPHIE = "Thermographie"  # valeur de « Type service » dans Gammes, affichée « THRM »
NIVEAUX = range(5)               # niveaux de maintenance N0 à N4

# Coefficients appliqués à chaque ligne (P = heures/an préventif de la ligne, colonne « Heures/an total ») :
# (nom du coefficient, colonne des résultats, description ajoutée si le paramètre manque dans Parametres)
K_PARAMETRES = [
    ("coeff_correctif", "h/an correctif",
     "Heures de correctif par heure de préventif (× heures/an préventif P)"),
    ("coeff_conduite", "h/an conduite",
     "Heures de conduite par heure de préventif (× heures/an préventif P)"),
    ("coeff_encadrement", "h/an encadrement",
     "Heures d'encadrement (× (préventif + correctif + conduite))"),
    ("coeff_GMAO", "h/an GMAO",
     "Heures de GMAO (× (préventif + correctif + conduite))"),
]
# Coefficients appliqués au préventif seul ; les autres le sont à préventif + correctif + conduite.
K_SUR_PREVENTIF = ("coeff_correctif", "coeff_conduite")


class ValidationError(Exception):
    """Données refusées ; .messages contient les explications pour l'utilisateur."""
    def __init__(self, messages):
        super().__init__("\n".join(messages))
        self.messages = messages


__all__ = ["BaseChangedError", "ValidationError", "LearningError"]


# =============================================================== base (lecture, avec cache)

_cache = {}


def _mtime(path):
    return os.path.getmtime(path) if Path(path).exists() else 0


def base_mtime():
    """Date de modification de la base (sert à détecter une modification par quelqu'un d'autre)."""
    return _mtime(BASE)


def get_engine() -> MatchingEngine:
    """Moteur de matching, rechargé si la base, les seuils, les abréviations ou les exclusions ont changé."""
    key = (_mtime(BASE), _mtime(SETTINGS_FILE), _mtime(LEARNED_ABBREVIATIONS_FILE), _mtime(EXCLUSIONS_FILE))
    if _cache.get("engine_key") != key:
        _cache["engine"] = MatchingEngine(BASE)
        _cache["engine_key"] = key
    return _cache["engine"]


def _read_sheet(name, **kw):
    with warnings.catch_warnings():
        warnings.simplefilter("ignore", UserWarning)
        return pd.read_excel(BASE, sheet_name=name, **kw)


def base_data() -> dict:
    """Équipements, gammes et listes de référence de la base (relu si la base change)."""
    key = _mtime(BASE)
    if _cache.get("data_key") == key:
        return _cache["data"]
    eq = _read_sheet("Equipements", usecols=["ID", "Libelle standard", "Lot", "Type equipement"])
    eq = eq.dropna(subset=["ID"]).assign(ID=lambda d: d["ID"].astype(str).str.strip())
    gam = _read_sheet("Gammes", usecols=["ID operation", "ID equipement", "Operation", "Niveau", "Type service",
                                         "Temps h", "Periode standard", "Periode particuliere", "Equipe", "Renfort",
                                         "Sous-traitant", "Petite maintenance"])
    freq = _read_sheet("Frequences").dropna(subset=["Libelle"])
    lots = _read_sheet("Lots").dropna(subset=["Code lot", "Lot"])
    niveaux = _read_sheet("Niveaux").dropna(subset=["Niveau"])
    types = _read_sheet("Listes", usecols=["Type equipement"])["Type equipement"].dropna().astype(str).tolist()

    passages = dict(zip(freq["Libelle"].astype(str), pd.to_numeric(freq["Passages par an"], errors="coerce").fillna(0)))
    gam = gam.dropna(subset=["ID equipement"]).copy()
    gam["ID equipement"] = gam["ID equipement"].astype(str).str.strip()
    hours, levels = {}, {}
    for eq_id, g in gam.groupby("ID equipement"):
        hours[eq_id] = compute_hours(g, passages)
        levels[eq_id] = _levels_text(g)

    data = {
        "equipements": eq,
        "labels": dict(zip(eq["ID"], eq["Libelle standard"].astype(str))),
        "lots_par_id": dict(zip(eq["ID"], eq["Lot"].astype(str))),
        "types_par_id": dict(zip(eq["ID"], eq["Type equipement"].astype(str))),
        "heures": hours,
        "niveaux_par_id": levels,
        "operation_ids": gam["ID operation"].dropna().astype(str).tolist(),
        "gammes": gam,
        "frequences": freq["Libelle"].astype(str).tolist(),
        "passages": passages,
        "lots": list(zip(lots["Code lot"].astype(str), lots["Lot"].astype(str))),
        "niveaux": [(int(n), str(l)) for n, l in zip(niveaux["Niveau"], niveaux["Libelle"])],
        "types": types,
    }
    _cache["data"], _cache["data_key"] = data, key
    return data


def empty_hours() -> dict:
    """Structure des heures d'un équipement, tout à zéro."""
    return {"total": 0.0, **{k: 0.0 for k in INTERVENANTS},
            "unitaire": {n: 0.0 for n in NIVEAUX}, "par_niveau": {n: 0.0 for n in NIVEAUX},
            "sans_niveau": 0.0}


def compute_hours(ops: pd.DataFrame, passages: dict) -> dict:
    """Heures d'un équipement à partir de ses opérations (colonnes saisies de la feuille Gammes).

    Aucune colonne calculée par Excel n'est lue.
    h/an d'une opération = Temps h x passages par an de la « Periode particuliere ».
    Une opération 100 % sous-traitée (« Sous-traitant » coché seul) ne compte ni dans le total
    ni dans les niveaux ; elle reste visible dans les heures « Sous-traitant ».
    Les opérations sans niveau (thermographie) comptent dans le total et dans « sans_niveau ».
    """
    coche = {label: ops[col].astype(str).str.strip().str.lower() == "x"
             for label, col in _INTERVENANT_COLS.items()}
    interne = ~coche["Sous-traitant"] | coche["Équipe"] | coche["Renfort"] | coche["Petite maintenance"]
    temps = pd.to_numeric(ops["Temps h"], errors="coerce").fillna(0)
    h_an = temps * ops["Periode particuliere"].astype(str).map(passages).fillna(0)
    niveau = pd.to_numeric(ops["Niveau"], errors="coerce")

    h = empty_hours()
    h["total"] = float(h_an[interne].sum())
    for label in INTERVENANTS:
        h[label] = float(h_an[coche[label]].sum())
    for n in NIVEAUX:
        du_niveau = interne & (niveau == n)
        h["unitaire"][n] = float(temps[du_niveau].sum())
        h["par_niveau"][n] = float(h_an[du_niveau].sum())
    h["sans_niveau"] = float(h_an[interne & ~niveau.isin(NIVEAUX)].sum())
    return h


def _levels_text(ops: pd.DataFrame) -> str:
    """Niveaux des opérations d'un équipement, ex. « N1, N2, N3, THRM » (thermographie = THRM)."""
    thermo = ops["Type service"].astype(str).str.strip().str.lower() == THERMOGRAPHIE.lower()
    nums = pd.to_numeric(ops.loc[~thermo, "Niveau"], errors="coerce").dropna()
    parts = [f"N{int(n)}" for n in sorted(set(nums))]
    if thermo.any():
        parts.append("THRM")
    return ", ".join(parts)


def k_parameters(add_missing=False) -> dict:
    """Coefficients de K_PARAMETRES lus dans la feuille Parametres (vide = 0).

    N'écrit plus rien dans la base : les coefficients saisis dans l'application (session) priment.
    add_missing=True garde l'ancien comportement (ajout des lignes manquantes dans Parametres).
    S'ils manquent et add_missing=True, ils sont ajoutés à la feuille (valeur vide, avec une
    description), après une sauvegarde datée de la base. Si la base est ouverte dans Excel,
    rien n'est écrit : les coefficients valent 0 et un avertissement est renvoyé.
    Renvoie {"valeurs": {nom: float}, "alertes": [un message par coefficient vide ou illisible],
    "ajoutes": [...], "avertissement": str|None}.
    """
    key = _mtime(BASE)
    cached = _cache.get("k")
    if cached and cached[0] == key:
        return cached[1]
    params = _read_sheet("Parametres")
    params = params.dropna(subset=["Nom"]).assign(Nom=lambda d: d["Nom"].astype(str).str.strip())
    by_name = dict(zip(params["Nom"], params["Valeur"]))
    missing = [p for p in K_PARAMETRES if p[0] not in by_name]
    added, warning = [], None
    if missing and add_missing:
        try:
            with open(BASE, "r+b"):  # échoue tout de suite si la base est ouverte dans Excel
                pass
            backup_base(BASE)
            append_plain_rows(BASE, "Parametres", [[name, None, desc, "À renseigner"] for name, _, desc in missing],
                              expected_mtime=key)
            added = [name for name, _, _ in missing]
            key = _mtime(BASE)
        except (PermissionError, BaseChangedError, ValueError) as e:
            warning = ("Impossible d'ajouter les coefficients " + ", ".join(p[0] for p in missing)
                       + " dans la feuille Parametres de la base (fermez-la dans Excel puis rechargez la page). "
                       f"En attendant, ils valent 0. ({e})")
    values, alerts = {}, []
    for name, _, _ in K_PARAMETRES:
        raw = by_name.get(name)
        number = pd.to_numeric(raw, errors="coerce")
        values[name] = float(number) if pd.notna(number) else 0.0
        if pd.isna(raw) or not str(raw).strip():
            alerts.append(f"Coefficient {name} non renseigné dans Parametres : heures = 0")
        elif pd.isna(number):
            alerts.append(f"Coefficient {name} illisible (« {raw} ») dans Parametres : heures = 0")
    result = {"valeurs": values, "alertes": alerts, "ajoutes": [], "avertissement": warning}
    if not warning:  # en cas d'échec, on réessaie au prochain affichage (Excel a peut-être été fermé)
        _cache["k"] = (key, result)  # « ajoutes » n'est annoncé qu'une fois, au moment de l'ajout
    return dict(result, ajoutes=added)


def base_lists() -> dict:
    """Listes déroulantes du formulaire « nouvel équipement »."""
    d = base_data()
    return {"lots": [nom for _, nom in d["lots"]], "types": d["types"], "frequences": d["frequences"],
            "niveaux": d["niveaux"], "intervenants": INTERVENANTS}


def equipment_info(eq_id) -> dict:
    """Libellé, lot, type et heures par an d'un équipement de la base."""
    d = base_data()
    return {"id": eq_id, "libelle": d["labels"].get(eq_id, "?"), "lot": d["lots_par_id"].get(eq_id, ""),
            "type": d["types_par_id"].get(eq_id, ""), "heures": d["heures"].get(eq_id) or empty_hours(),
            "niveaux": d["niveaux_par_id"].get(eq_id, "")}


def equipment_choices() -> list:
    """Tous les équipements, pour une liste avec recherche : [(id, « Libellé — ID (lot) »)]."""
    d = base_data()
    items = [(i, f"{l} — {i} ({d['lots_par_id'].get(i, '')})") for i, l in d["labels"].items()]
    return sorted(items, key=lambda x: x[1].lower())


def search_equipment(text, limit=30) -> list:
    """Recherche dans toute la base (libellé, ID, lot) ; renvoie [(id, libellé affiché)]."""
    choices = equipment_choices()
    if not text or not str(text).strip():
        return choices[:limit]
    key = normalize(text, abbrevs={})
    keys = [normalize(c[1], abbrevs={}) for c in choices]
    found = process.extract(key, keys, scorer=fuzz.WRatio, limit=limit)
    return [choices[i] for _, score, i in found if score >= 50]


# =============================================================== import du fichier client

def _header_row(raw: pd.DataFrame) -> int:
    """Index (0-based) de la ligne d'en-têtes : celle qui a le plus de cellules texte parmi les 10 premières."""
    best, best_n = 0, -1
    for i in range(min(10, len(raw))):
        n = sum(1 for v in raw.iloc[i] if isinstance(v, str) and v.strip() and not v.strip().isdigit())
        if n > best_n:
            best, best_n = i, n
    return best


def _column_scores(df: pd.DataFrame, engine, sample=15) -> dict:
    """Confiance médiane du matching sur un échantillon de chaque colonne texte."""
    scores = {}
    for col in df.columns:
        values = [v for v in df[col].dropna().astype(str).str.strip().unique() if len(v) >= 3 and not v.isdigit()]
        if len(values) < max(2, min(5, len(df) // 4)):
            continue
        step = max(1, len(values) // sample)
        conf = []
        for v in values[::step][:sample]:
            cands = engine.match(v)["candidats"]
            conf.append(cands[0][2] if cands else 0)
        scores[str(col)] = statistics.median(conf) if conf else 0
    return scores


_TITRES_QTE = {"qte", "qtes", "qt", "qts", "quantite", "quantites", "qty", "quantity", "nb", "nbr", "nombre"}


def _detect_quantity_column(df, equipment_column):
    """Colonne des quantités d'après son titre (« Qté », « Quantité », « Nb »…), ou None."""
    candidates = []
    for col in df.columns:
        words = _slug(col).split("_")
        if col != equipment_column and words[0] in _TITRES_QTE:
            candidates.append((words[0] not in {"nb", "nbr", "nombre"}, len(words) == 1, col))
    return max(candidates, key=lambda c: c[:2])[2] if candidates else None


def parse_quantity(value):
    """(quantité, texte illisible). Cellule vide : (None, None) ; « 2,5 » ou « 1 200 » acceptés."""
    if value is None or (not isinstance(value, str) and pd.isna(value)) or not str(value).strip():
        return None, None
    text = re.sub(r"\s", "", str(value)).replace(",", ".")
    if not isinstance(value, bool) and re.fullmatch(r"\d+(\.\d+)?", text):
        number = float(text)
        return (int(number) if number.is_integer() else number), None
    return None, str(value).strip()


def _open_file(file):
    try:
        return open_client_file(file)
    except FormatError as e:
        raise ValidationError([str(e)])


def import_client_file(file, sheet=None, header_row=None, column=None) -> dict:
    """Lit un fichier client (voir client_reader pour les formats) et détecte la feuille, la ligne
    d'en-têtes, la colonne des équipements et celle des quantités.

    file : chemin ou fichier ouvert. header_row : numéro de ligne (1 = première ligne).
    Renvoie les choix détectés (ou imposés) et un aperçu de 5 lignes.
    """
    engine = get_engine()
    xls = _open_file(file)
    sheets = xls.sheet_names

    def analyse(name, header=None):
        raw = xls.parse(name, header=None, nrows=60)
        if raw.dropna(how="all").empty:
            return None
        h = (header - 1) if header else _header_row(raw)
        df = xls.parse(name, header=h)
        df.columns = [str(c) for c in df.columns]
        df = df.dropna(how="all")
        return {"sheet": name, "header_idx": h, "df": df, "scores": _column_scores(df.head(300), engine)}

    if sheet is None:
        candidates = [a for a in (analyse(s, header_row) for s in sheets) if a]
        if not candidates:
            raise ValidationError(["Le fichier ne contient aucune donnée."])
        chosen = max(candidates, key=lambda a: max(a["scores"].values(), default=0))
    else:
        chosen = analyse(sheet, header_row)
        if chosen is None:
            raise ValidationError([f"La feuille « {sheet} » est vide."])

    df, scores = chosen["df"], chosen["scores"]
    detected = max(scores, key=scores.get) if scores else (df.columns[0] if len(df.columns) else None)
    col = column if column in df.columns else detected
    first_line = chosen["header_idx"] + 2  # n° de ligne Excel de la première donnée
    preview = df.head(5).copy()
    preview.insert(0, "Ligne", [first_line + int(i) for i in range(len(preview))])
    return {
        "sheets": sheets, "sheet": chosen["sheet"], "header_row": chosen["header_idx"] + 1,
        "columns": list(df.columns), "column": col, "detected_column": detected,
        "column_scores": scores, "preview": preview, "n_rows": len(df),
        "quantity_column": _detect_quantity_column(df, col), "ocr": getattr(xls, "ocr", False),
    }


# =============================================================== sessions

def _slug(text):
    t = unicodedata.normalize("NFKD", str(text)).encode("ascii", "ignore").decode().lower()
    return re.sub(r"[^a-z0-9]+", "_", t).strip("_") or "client"


def _session_path(session_id):
    if not re.fullmatch(r"[a-z0-9_\-]+", session_id or ""):
        raise ValueError("Identifiant de session invalide.")
    return SESSIONS_DIR / f"{session_id}.json"


def _save_session(session):
    """Écriture immédiate et sûre (fichier temporaire puis remplacement)."""
    SESSIONS_DIR.mkdir(exist_ok=True)
    session["modifie_le"] = datetime.now().isoformat(timespec="seconds")
    path = _session_path(session["id"])
    fd, tmp = tempfile.mkstemp(suffix=".json", dir=SESSIONS_DIR)
    with os.fdopen(fd, "w", encoding="utf-8") as f:
        json.dump(session, f, ensure_ascii=False, indent=1)
    os.replace(tmp, path)


def load_session(session_id) -> dict:
    return json.loads(_session_path(session_id).read_text(encoding="utf-8"))


def list_sessions() -> list:
    """Sessions enregistrées, la plus récente d'abord : [{id, client, date, total, valides}]."""
    out = []
    for p in SESSIONS_DIR.glob("*.json") if SESSIONS_DIR.exists() else []:
        try:
            s = json.loads(p.read_text(encoding="utf-8"))
        except (OSError, json.JSONDecodeError):
            continue
        c = counts(s)
        out.append({"id": s["id"], "client": s["client"], "date": s.get("cree_le", "")[:10],
                    "modifie_le": s.get("modifie_le", ""), "total": c["total"], "valides": c["valides"]})
    return sorted(out, key=lambda x: x["modifie_le"], reverse=True)


def run_matching(file, sheet, header_row, column, client, user="", source_name=None, qty_column=None) -> dict:
    """Lance le matching sur toutes les lignes et crée la session (enregistrée tout de suite).

    qty_column : colonne des quantités du fichier client ; les heures par an sont multipliées par elle.
    """
    if not str(client).strip():
        raise ValidationError(["Indiquez le nom du client."])
    engine = get_engine()
    xls = _open_file(file)
    df = xls.parse(sheet, header=header_row - 1)
    df.columns = [str(c) for c in df.columns]
    if column not in df.columns:
        raise ValidationError([f"Colonne « {column} » introuvable."])
    if qty_column and qty_column not in df.columns:
        raise ValidationError([f"Colonne « {qty_column} » introuvable."])
    quantities = df[qty_column].tolist() if qty_column else [None] * len(df)

    lines = []
    for i, name in enumerate(df[column].tolist()):
        ligne = header_row + 1 + i
        if pd.isna(name) or not str(name).strip():
            continue  # lignes vides ignorées (souvent des séparateurs)
        r = engine.match(str(name).strip())
        quantite, illisible = parse_quantity(quantities[i])
        lines.append({
            "quantite": quantite, "quantite_illisible": illisible,
            "ligne": ligne, "nom": str(name).strip(), "normalise": r["nom_normalise"],
            "decision": r["decision"], "motif": r["motif"], "score_texte": r["score_texte"],
            "exclusion_proposee": bool(r.get("exclusion_proposee")),
            "candidats": [{"id": i_, "libelle": l, "confiance": int(s)} for i_, l, s in r["candidats"]],
            "choix": None,
        })

    today = datetime.now().strftime("%Y-%m-%d")
    base_id = f"{_slug(client)}_{today}"
    session_id, k = base_id, 2
    while _session_path(session_id).exists():
        session_id, k = f"{base_id}_{k}", k + 1
    session = {
        "id": session_id, "client": str(client).strip(), "fichier": source_name or str(getattr(file, "name", file)),
        "feuille": sheet, "ligne_entete": header_row, "colonne": column, "colonne_quantite": qty_column,
        "cree_par": user,
        "cree_le": datetime.now().isoformat(timespec="seconds"), "lignes": lines, "apprentissage": None,
    }
    _save_session(session)
    return session


def _line(session, ligne):
    for line in session["lignes"]:
        if line["ligne"] == ligne:
            return line
    raise ValueError(f"Ligne {ligne} introuvable dans la session.")


def save_decision(session_id, ligne, equipment_id, kind, user="") -> dict:
    """Enregistre le choix pour une ligne (immédiatement sur disque) ; renvoie la session à jour.

    kind : "suggestion", "autre", "auto", "sous_traite" (avec un équipement de la base),
           "nouveau" ou "exclu" (equipment_id ignoré).
    """
    if kind not in (CHOIX_AUTO, CHOIX_SUGGESTION, CHOIX_AUTRE, CHOIX_SOUS_TRAITE, CHOIX_NOUVEAU, CHOIX_EXCLU):
        raise ValueError(f"Type de choix inconnu : {kind}")
    session = load_session(session_id)
    line = _line(session, ligne)
    without_id = kind in (CHOIX_NOUVEAU, CHOIX_EXCLU)
    if not without_id and equipment_id not in base_data()["labels"]:
        if kind == CHOIX_SOUS_TRAITE and not equipment_id:
            raise ValidationError(["Choisissez l'équipement sous-traité."])
        raise ValidationError([f"Équipement {equipment_id} inconnu dans la base."])
    line["choix"] = {"id": None if without_id else equipment_id, "type": kind,
                     "par": user, "le": datetime.now().isoformat(timespec="seconds")}
    _save_session(session)
    return session


def accept_all_auto(session_id, user="") -> int:
    """Valide d'un coup toutes les lignes sûres pas encore traitées ; renvoie leur nombre."""
    session = load_session(session_id)
    now = datetime.now().isoformat(timespec="seconds")
    n = 0
    for line in session["lignes"]:
        if line["decision"] == AUTO and line["choix"] is None and line["candidats"]:
            line["choix"] = {"id": line["candidats"][0]["id"], "type": CHOIX_AUTO, "par": user, "le": now}
            n += 1
    _save_session(session)
    return n


def counts(session) -> dict:
    """Compteurs d'une session. « valides » inclut les lignes sous-traitées et non prises en compte."""
    lines = [l for l in session["lignes"] if l["decision"] != VIDE]
    c = {"total": len(lines), "auto": 0, "a_valider": 0, "nouveau": 0, "valides": 0,
         "auto_en_attente": 0, "nouveaux_a_creer": 0, "sous_traites": 0, "non_pris": 0}
    for l in lines:
        c[{AUTO: "auto", A_VALIDER: "a_valider", NOUVEAU: "nouveau"}[l["decision"]]] += 1
        choix = l["choix"]
        if choix and choix["type"] == CHOIX_SOUS_TRAITE:
            c["sous_traites"] += 1
        if choix and choix["type"] == CHOIX_EXCLU:
            c["non_pris"] += 1
        if choix and choix["type"] != CHOIX_NOUVEAU:
            c["valides"] += 1
        if choix and choix["type"] == CHOIX_NOUVEAU:
            c["nouveaux_a_creer"] += 1
        if l["decision"] == AUTO and not choix:
            c["auto_en_attente"] += 1
    c["restant"] = c["total"] - c["valides"] - c["nouveaux_a_creer"]
    return c


def review_queue(session) -> list:
    """Numéros des lignes à examiner une par une (« À valider » puis « Nouveau »), dans l'ordre du fichier."""
    lines = [l for l in session["lignes"] if l["decision"] in (A_VALIDER, NOUVEAU)]
    return [l["ligne"] for l in lines]


def explain(motif) -> str:
    """Motif du moteur -> phrase simple pour l'utilisateur."""
    if not motif:
        return ""
    parts = []
    for m in (p.strip() for p in motif.split(";")):
        if m.startswith(MOTIF_NON_PRIS):
            parts.append("Ce nom a déjà été marqué « Non pris en compte » sur une liste précédente")
        elif m.startswith(MOTIF_EXACT):
            parts.append("Nom déjà connu dans la base")
        elif m.startswith("ex aequo"):
            parts.append("Plusieurs équipements se ressemblent beaucoup")
        elif m.startswith("mots absents"):
            parts.append("Certains mots du nom ne figurent pas dans le libellé proposé")
        elif m.startswith("nom surtout"):
            parts.append("Le nom contient surtout des mots inconnus de la base")
        elif m.startswith(MOTIF_TAILLE):
            parts.append("Le choix repose surtout sur la taille indiquée")
    return " · ".join(parts)


# =============================================================== nouveaux équipements

def next_equipment_id(lot, label) -> str:
    """ID au format LOT-ABR-NN : code du lot, 3 premières lettres du libellé, numéro suivant."""
    d = base_data()
    code = dict((nom, code) for code, nom in d["lots"]).get(lot)
    if not code:
        return ""
    words = [w for w in normalize(label, abbrevs={}).split() if w.isalpha()]
    abr = (words[0][:3] if words else "XXX").upper().ljust(3, "X")
    prefix = f"{code}-{abr}-"
    nums = [int(i[len(prefix):]) for i in d["labels"] if i.startswith(prefix) and i[len(prefix):].isdigit()]
    return f"{prefix}{max(nums, default=0) + 1:02d}"


def operations_hours(operations) -> dict:
    """Heures d'une liste d'opérations saisies (même calcul que pour la base, voir compute_hours)."""
    rows = [{"Temps h": op.get("temps_h"), "Periode particuliere": op.get("periode_particuliere") or "",
             "Niveau": op.get("niveau"),
             **{col: "x" if label in (op.get("intervenants") or []) else None
                for label, col in _INTERVENANT_COLS.items()}}
            for op in operations]
    if not rows:
        return empty_hours()
    return compute_hours(pd.DataFrame(rows), base_data()["passages"])


def find_equipment_by_label(label):
    """ID de l'équipement de la base qui a déjà ce libellé standard (comparaison normalisée), sinon None."""
    key = normalize(str(label or ""))
    if not key:
        return None
    return next((i for i, l in base_data()["labels"].items() if normalize(l) == key), None)


def equipment_operations(eq_id) -> pd.DataFrame:
    """Opérations déjà enregistrées dans Gammes pour un équipement (pour affichage)."""
    g = base_data()["gammes"]
    g = g[g["ID equipement"] == eq_id]
    return pd.DataFrame({"Opération": g["Operation"], "Niveau": g["Niveau"], "Temps (h)": g["Temps h"],
                         "Période particulière": g["Periode particuliere"]}).reset_index(drop=True)


def validate_equipment(label, lot, type_, operations) -> list:
    """Messages d'erreur (vide si tout est correct)."""
    lists = base_lists()
    errors = []
    if not str(label or "").strip():
        errors.append("Le libellé est obligatoire.")
    elif find_equipment_by_label(label):
        errors.append(f"Un équipement avec ce libellé existe déjà dans la base ({find_equipment_by_label(label)}) : "
                      "choisissez « Ajouter des opérations à un équipement existant ».")
    if lot not in lists["lots"]:
        errors.append("Choisissez un lot.")
    if type_ not in lists["types"]:
        errors.append("Choisissez un type.")
    return errors + validate_operations(operations)


def validate_operations(operations) -> list:
    """Messages d'erreur sur les opérations saisies (vide si tout est correct)."""
    lists = base_lists()
    errors = []
    if not operations:
        errors.append("Ajoutez au moins une opération.")
    niveaux = {n for n, _ in lists["niveaux"]}
    for k, op in enumerate(operations, start=1):
        if not str(op.get("operation") or "").strip():
            errors.append(f"Opération {k} : la description est obligatoire.")
        if op.get("niveau") is None or op.get("niveau") == "" or int(op["niveau"]) not in niveaux:
            errors.append(f"Opération {k} : choisissez un niveau (0 à 4).")
        if op.get("periode_particuliere") not in lists["frequences"]:
            errors.append(f"Opération {k} : choisissez la période particulière.")
        if op.get("periode_standard") and op["periode_standard"] not in lists["frequences"]:
            errors.append(f"Opération {k} : période standard inconnue.")
        t = op.get("temps_h")
        if t not in (None, ""):
            try:
                if float(t) < 0:
                    errors.append(f"Opération {k} : le temps ne peut pas être négatif.")
            except (TypeError, ValueError):
                errors.append(f"Opération {k} : le temps doit être un nombre d'heures.")
    return errors


def create_equipment(label, lot, type_, operations, user="", session_id=None, lines=(),
                     expected_mtime=None) -> dict:
    """Crée l'équipement et ses opérations dans la base (sauvegarde datée avant écriture).

    operations : [{"operation", "niveau", "temps_h", "periode_standard", "periode_particuliere",
                   "intervenants": [...]}]
    lines : lignes de la session à rattacher à ce nouvel équipement.
    Lève ValidationError (messages clairs) ou BaseChangedError (base modifiée entre-temps).
    """
    errors = validate_equipment(label, lot, type_, operations)
    if errors:
        raise ValidationError(errors)
    _check_unchanged(expected_mtime)

    new_id = next_equipment_id(lot, label)
    equip_row = {"ID": new_id, "Libelle standard": label.strip(), "Lot": lot, "Type equipement": type_,
                 "Origine": "Application matching"}
    gamme_rows = _gamme_rows(new_id, type_, operations, user)

    backup = backup_base(BASE)
    append_rows(BASE, {"Equipements": [equip_row], "Gammes": gamme_rows}, expected_mtime=_mtime(BASE))
    _attach_lines(session_id, lines, {"id": new_id, "type": CHOIX_CREE, "par": user})
    return {"id": new_id, "sauvegarde": str(backup), "operations": len(gamme_rows),
            "heures": operations_hours(operations)}


def add_operations(eq_id, operations, user="", session_id=None, lines=(), expected_mtime=None) -> dict:
    """Ajoute des opérations à un équipement qui existe déjà : aucun nouveau libellé n'est créé.

    Seule la feuille Gammes est modifiée (sauvegarde datée avant écriture). Les lignes de la
    session sont rattachées à cet équipement (« Validé à la main »).
    Lève ValidationError (messages clairs) ou BaseChangedError (base modifiée entre-temps).
    """
    d = base_data()
    if eq_id not in d["labels"]:
        raise ValidationError(["Choisissez l'équipement de la base auquel ajouter les opérations."
                               if not eq_id else f"Équipement {eq_id} inconnu dans la base."])
    errors = validate_operations(operations)
    existing = equipment_operations(eq_id)
    existing = existing.assign(Niveau=pd.to_numeric(existing["Niveau"], errors="coerce")).dropna(
        subset=["Opération", "Niveau"])
    known = {(normalize(str(o)), int(n)) for o, n in zip(existing["Opération"], existing["Niveau"])}
    for k, op in enumerate(operations, start=1):
        if op.get("niveau") in (None, ""):
            continue  # déjà signalé par validate_operations
        if (normalize(str(op.get("operation") or "")), int(op["niveau"])) in known:
            errors.append(f"Opération {k} : « {op['operation']} » existe déjà au niveau {op['niveau']} "
                          "pour cet équipement.")
    if errors:
        raise ValidationError(errors)
    _check_unchanged(expected_mtime)

    type_ = d["types_par_id"].get(eq_id)
    gamme_rows = _gamme_rows(eq_id, None if type_ in (None, "nan") else type_, operations, user)
    backup = backup_base(BASE)
    append_rows(BASE, {"Gammes": gamme_rows}, expected_mtime=_mtime(BASE))
    _attach_lines(session_id, lines, {"id": eq_id, "type": CHOIX_AUTRE, "par": user,
                                      "operations_ajoutees": len(gamme_rows)})
    return {"id": eq_id, "sauvegarde": str(backup), "operations": len(gamme_rows),
            "heures": operations_hours(operations)}


def _check_unchanged(expected_mtime):
    if expected_mtime is not None and abs(base_mtime() - expected_mtime) > 1e-6:
        raise BaseChangedError("La base a été modifiée depuis l'ouverture de cette page. "
                               "Rechargez la page puis enregistrez de nouveau.")


def _gamme_rows(eq_id, type_, operations, user) -> list:
    """Lignes de la feuille Gammes pour les opérations saisies (IDs OP-xxxxx à la suite)."""
    op_nums = [int(m.group(1)) for m in (re.match(r"OP-(\d+)$", o) for o in base_data()["operation_ids"]) if m]
    next_op = max(op_nums, default=0) + 1
    signature = f"Créé par {user or 'application'} le {datetime.now():%d/%m/%Y} (application matching)"
    rows = []
    for k, op in enumerate(operations):
        t = op.get("temps_h")
        row = {"ID operation": f"OP-{next_op + k:05d}", "ID equipement": eq_id,
               "Operation": str(op["operation"]).strip(), "Niveau": int(op["niveau"]),
               "Type service": "Préventif", "Temps h": float(t) if t not in (None, "") else None,
               "Periode standard": op.get("periode_standard") or None,
               "Periode particuliere": op["periode_particuliere"], "Type equipement": type_,
               "Remarques": signature}
        for label_i, col in _INTERVENANT_COLS.items():
            row[col] = "x" if label_i in (op.get("intervenants") or []) else None
        rows.append(row)
    return rows


def _attach_lines(session_id, lines, choix):
    """Rattache des lignes de la session à un équipement (choix enregistré sur disque)."""
    if not (session_id and lines):
        return
    session = load_session(session_id)
    now = datetime.now().isoformat(timespec="seconds")
    for ligne in lines:
        _line(session, ligne)["choix"] = dict(choix, le=now)
    _save_session(session)


# =============================================================== résultats

def summary(session) -> dict:
    lines = [l for l in session["lignes"] if l["decision"] != VIDE]
    types = [l["choix"]["type"] if l["choix"] else None for l in lines]
    return {"lignes": len(lines),
            "auto": types.count(CHOIX_AUTO),
            "a_la_main": types.count(CHOIX_SUGGESTION) + types.count(CHOIX_AUTRE),
            "sous_traites": types.count(CHOIX_SOUS_TRAITE),
            "non_pris": types.count(CHOIX_EXCLU),
            "nouveaux_crees": types.count(CHOIX_CREE),
            "nouveaux_a_creer": types.count(CHOIX_NOUVEAU),
            "non_valides": types.count(None)}


DECISION_NON_PRIS = "Non pris en compte"
_DECISIONS = {CHOIX_AUTO: "Auto (accepté)", CHOIX_SUGGESTION: "Validé à la main", CHOIX_AUTRE: "Validé à la main",
              CHOIX_SOUS_TRAITE: "Validé à la main", CHOIX_EXCLU: DECISION_NON_PRIS,
              CHOIX_CREE: "Nouvel équipement créé", CHOIX_NOUVEAU: "Nouvel équipement à créer", None: "Non validé"}
COL_QTE = "Qté"
COL_HEURES_TOTAL = "Heures/an total"
K_COLUMNS = [col for _, col, _ in K_PARAMETRES]
COL_SANS_NIVEAU = "Total h/an sans niveau"


def k_hours(preventif, k) -> dict:
    """Heures/an des 4 coefficients pour une ligne (non arrondies), {colonne: heures}.

    preventif : heures/an préventif P de la ligne ; k : {nom du coefficient: fraction (10 % -> 0,1)}.
    Correctif et conduite d'abord (× P), puis encadrement et GMAO sur la somme P + correctif + conduite.
    """
    correctif = preventif * k["coeff_correctif"]
    conduite = preventif * k["coeff_conduite"]
    somme = preventif + correctif + conduite
    return {"h/an correctif": correctif, "h/an conduite": conduite,
            "h/an encadrement": somme * k["coeff_encadrement"], "h/an GMAO": somme * k["coeff_GMAO"]}


def col_unitaire(n) -> str:
    return f"Temps unitaire N{n} (h)"


def col_niveau(n) -> str:
    return f"Total h/an N{n}"


def _level_cells(h) -> dict:
    """Colonnes par niveau d'une ligne de résultats (vides si h est None)."""
    cells = {}
    for n in NIVEAUX:
        cells[col_unitaire(n)] = round(h["unitaire"][n], 4) if h else None
        cells[col_niveau(n)] = round(h["par_niveau"][n], 2) if h else None
    cells[COL_SANS_NIVEAU] = round(h["sans_niveau"], 2) if h else None
    return cells


def subcontract_choices(line) -> list:
    """Équipements proposables pour une ligne sous-traitée : ses suggestions d'abord, puis toute la base."""
    first = [c["id"] for c in line["candidats"]]
    labels = dict(equipment_choices())
    return [(i, labels.get(i, i)) for i in first] + [(i, l) for i, l in labels.items() if i not in first]


def line_quantity(line):
    """Quantité retenue pour une ligne : celle du client, 1 si elle est vide, illisible ou absente."""
    q = line.get("quantite")
    return 1 if q is None else q


def _scale(h, q):
    """Heures par an multipliées par la quantité ; les temps unitaires restent ceux d'un équipement."""
    return {**h, "total": h["total"] * q, **{x: h[x] * q for x in INTERVENANTS},
            "par_niveau": {n: v * q for n, v in h["par_niveau"].items()}, "sans_niveau": h["sans_niveau"] * q}


def quantity_alerts(session) -> list:
    """Messages sur les quantités comptées 1 faute d'information."""
    if not session.get("colonne_quantite"):
        return ["Aucune colonne de quantités pour cette liste : chaque ligne compte pour 1 équipement."]
    lines = [l for l in session["lignes"] if l["decision"] != VIDE]
    out = []
    empty = [str(l["ligne"]) for l in lines if l.get("quantite") is None and not l.get("quantite_illisible")]
    if empty:
        out.append("Quantité vide, comptée 1 : lignes " + ", ".join(empty))
    bad = [f"ligne {l['ligne']} (« {l['quantite_illisible']} »)" for l in lines if l.get("quantite_illisible")]
    if bad:
        out.append("Quantité illisible, comptée 1 : " + ", ".join(bad))
    return out


def results_table(session, k=None) -> pd.DataFrame:
    """Tableau final : une ligne par ligne client, avec l'équipement choisi et ses heures par an.

    Les heures par an sont multipliées par la quantité (colonne « Qté ») ; les temps unitaires non.
    Lignes sous-traitées et non prises en compte : toutes les heures à 0.
    Colonnes des coefficients : voir k_hours (P = heures/an total de la ligne).
    """
    k = (k or k_parameters())["valeurs"]
    rows = []
    for l in session["lignes"]:
        if l["decision"] == VIDE:
            continue
        choix = l["choix"]
        kind = choix["type"] if choix else None
        eq_id = choix["id"] if choix else None
        info = equipment_info(eq_id) if eq_id else None
        zero = kind in (CHOIX_SOUS_TRAITE, CHOIX_EXCLU)
        if info and not zero:
            h = info["heures"]
        elif zero:
            h = empty_hours()
        else:
            h = None  # pas encore d'équipement : heures inconnues
        quantity = line_quantity(l)
        h = _scale(h, quantity) if h else None
        total = h["total"] if h else None
        rows.append({
            "Ligne client": l["ligne"], "Nom équipement du client": l["nom"],
            "ID": eq_id or "", "Équipement (base)": info["libelle"] if info else "",
            "Niveaux de maintenance": info["niveaux"] if info else "",
            COL_QTE: quantity,
            COL_HEURES_TOTAL: round(total, 2) if h else None,
            **{f"Heures/an {x}": round(h[x], 2) if h else None for x in INTERVENANTS},
            **_level_cells(h),
            **({col: round(v, 2) for col, v in k_hours(total, k).items()} if h else dict.fromkeys(K_COLUMNS)),
            "Sous-traité": "Oui" if kind == CHOIX_SOUS_TRAITE else "Non",
            "Décision": _DECISIONS[kind],
        })
    return pd.DataFrame(rows)


def results_totals(table: pd.DataFrame) -> dict:
    """Totaux de la liste : {colonne: somme} pour les heures de maintenance et les colonnes des coefficients."""
    return {col: float(table[col].fillna(0).sum()) if col in table else 0.0
            for col in [COL_HEURES_TOTAL] + K_COLUMNS}


def export_results(session_id, k=None) -> Path:
    """Écrit exports/<session>_resultats.xlsx et renvoie son chemin.

    k : coefficients au même format que k_parameters() (fractions + alertes). Sans k, ceux de la base sont pris.
    Une feuille « Paramètres » donne les pourcentages utilisés.
    """
    from openpyxl.styles import Font, PatternFill
    from openpyxl.utils import get_column_letter

    session = load_session(session_id)
    k = k if k is not None else k_parameters()
    df = results_table(session, k)
    alerts = k["alertes"] + quantity_alerts(session)
    EXPORTS_DIR.mkdir(exist_ok=True)
    path = EXPORTS_DIR / f"{session_id}_resultats.xlsx"
    colors = {"Auto (accepté)": "E8F5E9", "Validé à la main": "E3F2FD", "Nouvel équipement créé": "E3F2FD",
              "Nouvel équipement à créer": "FFEBEE", "Non validé": "FFF3E0", DECISION_NON_PRIS: "EEEEEE"}
    parametres = [(col, round(k["valeurs"][name] * 100, 4) if k["valeurs"][name] else "non renseigné")
                  for name, col, _ in K_PARAMETRES]
    with pd.ExcelWriter(path, engine="openpyxl") as w:
        df.to_excel(w, index=False, sheet_name="Résultats")
        ws = w.sheets["Résultats"]
        ws.freeze_panes = "C2"
        if len(df):
            ws.auto_filter.ref = ws.dimensions
        for cell in ws[1]:
            cell.font = Font(bold=True)
        widths = {"Nom équipement du client": 40, "Équipement (base)": 45, "Niveaux de maintenance": 18,
                  "ID": 16, "Décision": 24, "Sous-traité": 11, COL_QTE: 8}
        for i, col in enumerate(df.columns, start=1):
            ws.column_dimensions[get_column_letter(i)].width = widths.get(col, 16)
        if len(df):
            grey = PatternFill("solid", fgColor=colors[DECISION_NON_PRIS])
            status_col = df.columns.get_loc("Décision") + 1
            for r in range(2, len(df) + 2):
                c = ws.cell(row=r, column=status_col)
                if c.value == DECISION_NON_PRIS:  # toute la ligne en gris
                    for cc in ws[r]:
                        cc.fill = grey
                elif c.value in colors:
                    c.fill = PatternFill("solid", fgColor=colors[c.value])
        if alerts:
            pd.DataFrame({"Avertissements": alerts}).to_excel(w, index=False, sheet_name="Avertissements")
            wa = w.sheets["Avertissements"]
            wa.column_dimensions["A"].width = 90
            wa["A1"].font = Font(bold=True)
        pd.DataFrame(parametres, columns=["Coefficient K", "Pourcentage (%)"]).to_excel(
            w, index=False, sheet_name="Paramètres")
        wp = w.sheets["Paramètres"]
        wp.column_dimensions["A"].width = 32
        wp.column_dimensions["B"].width = 18
        for cell in wp[1]:
            cell.font = Font(bold=True)
    return path


# =============================================================== apprentissage

def run_learning(session_id) -> dict:
    """Transmet les décisions de la session à learn.py ; renvoie ce qui a été appris."""
    session = load_session(session_id)
    rows = []
    for l in session["lignes"]:
        choix = l["choix"]
        if not choix:
            continue
        validated = {CHOIX_NOUVEAU: NOUVEAU, CHOIX_EXCLU: NON_PRIS}.get(choix["type"], choix["id"])
        cands = l["candidats"] + [{}] * 3
        rows.append({"Ligne": l["ligne"], "Nom client": l["nom"],
                     "ID 1": cands[0].get("id"), "Score 1": cands[0].get("confiance"),
                     "ID 2": cands[1].get("id"), "ID 3": cands[2].get("id"),
                     "Décision": l["decision"], "Motif": l["motif"], "Score texte 1": l["score_texte"],
                     "ID validé": validated, "Validé par": choix.get("par") or ""})
    if not rows:
        raise ValidationError(["Aucune ligne validée : validez des lignes avant de lancer l'apprentissage."])
    SESSIONS_DIR.mkdir(exist_ok=True)
    path = SESSIONS_DIR / f"{session_id}_validations.xlsx"
    pd.DataFrame(rows).to_excel(path, index=False, sheet_name="Matching")
    result = learn_from_files([path], BASE)
    session["apprentissage"] = {"le": datetime.now().isoformat(timespec="seconds"),
                                "nouveaux_alias": len(result["nouveaux_alias"])}
    _save_session(session)
    return result
