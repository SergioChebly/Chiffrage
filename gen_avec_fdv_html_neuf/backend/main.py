"""Interface web (HTML/CSS/JS) de l'outil de matching : API FastAPI.

Suite de gen_sans_fdv_html : le matching est repris tel quel, les pages FDV sont dans fdv_api.py.
Lancement, depuis le dossier gen_avec_fdv_html :  py -m uvicorn backend.main:app --port 8001
puis ouvrir http://127.0.0.1:8001

"""
import math
import sys
import threading
import uuid
from collections import OrderedDict
from datetime import date, datetime
from io import BytesIO
from pathlib import Path
from typing import Optional

import numpy as np
import pandas as pd
from fastapi import FastAPI, File, Form, Request, UploadFile
from fastapi.middleware.gzip import GZipMiddleware
from fastapi.responses import FileResponse, JSONResponse
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel

HERE = Path(__file__).resolve().parent
CORE_DIR = HERE.parent.parent / "gen_sans_fdv"   # application existante (moteur + services)
FRONTEND_DIR = HERE.parent / "frontend"
sys.path.insert(0, str(CORE_DIR))

import services as S  # noqa: E402
from normalize import normalize  # noqa: E402

from . import export_excel, fdv_api  # noqa: E402

app = FastAPI(title="Chiffrage avec FDV")
app.add_middleware(GZipMiddleware, minimum_size=20000, compresslevel=4)

# Les services lisent et réécrivent des fichiers (sessions, base) : un appel à la fois,
# comme une page Streamlit qui s'exécute de haut en bas.
_lock = threading.Lock()

# Fichiers déposés sur la page Importer, gardés en mémoire jusqu'au lancement du matching
# (l'équivalent de st.session_state["import_bytes"]).
_uploads: "OrderedDict[str, dict]" = OrderedDict()
MAX_UPLOADS = 20


# =============================================================== conversion en JSON

def jsonable(x):
    """Convertit les résultats des services (DataFrame, numpy, NaN, Path, tuples…) en JSON."""
    if isinstance(x, pd.DataFrame):
        return [jsonable(r) for r in x.to_dict(orient="records")]
    if isinstance(x, dict):
        return {str(k): jsonable(v) for k, v in x.items()}
    if isinstance(x, (list, tuple, set)):
        return [jsonable(v) for v in x]
    if isinstance(x, np.generic):
        x = x.item()
    if isinstance(x, float) and (math.isnan(x) or math.isinf(x)):
        return None
    if x is pd.NaT or x is pd.NA:
        return None
    if isinstance(x, (datetime, date, pd.Timestamp)):
        return x.isoformat()
    if isinstance(x, Path):
        return str(x)
    return x


def table(df: pd.DataFrame) -> dict:
    """Tableau pour l'affichage : {"columns": [...], "rows": [[...], ...]} (ordre des colonnes gardé)."""
    return {"columns": [str(c) for c in df.columns],
            "rows": [[jsonable(v) for v in row] for row in df.itertuples(index=False, name=None)]}


def preview_table(df: pd.DataFrame) -> dict:
    """Aperçu du fichier client : tout en texte, cellules vides en blanc (comme la page Streamlit)."""
    return table(df.astype(str).replace({"nan": "", "None": "", "NaT": ""}))


# =============================================================== erreurs -> messages en français

def _error(status, messages):
    return JSONResponse(status_code=status, content={"messages": messages})


@app.exception_handler(S.ValidationError)
async def _validation_error(request: Request, e: S.ValidationError):
    return _error(422, e.messages)


@app.exception_handler(S.LearningError)
async def _learning_error(request: Request, e: Exception):
    return _error(422, getattr(e, "messages", None) or [str(e)])


@app.exception_handler(S.BaseChangedError)
async def _base_changed(request: Request, e: Exception):
    return _error(409, [str(e)])


@app.exception_handler(PermissionError)
async def _permission(request: Request, e: PermissionError):
    return _error(423, ["La base (ou un fichier dont l'outil a besoin) est ouverte dans Excel : "
                        f"fermez-la puis réessayez. ({e})"])


@app.exception_handler(FileNotFoundError)
async def _not_found(request: Request, e: FileNotFoundError):
    return _error(404, ["Liste introuvable : elle a peut-être été supprimée. Choisissez une autre liste."])


@app.exception_handler(ValueError)
async def _value_error(request: Request, e: ValueError):
    return _error(400, [str(e)])


@app.exception_handler(Exception)
async def _unexpected(request: Request, e: Exception):
    return _error(500, [f"Erreur inattendue ({type(e).__name__} : {e})."])


# =============================================================== import du fichier client

def _import_response(upload_id, info):
    out = {k: v for k, v in info.items() if k != "preview"}
    out["preview"] = preview_table(info["preview"])
    out["upload_id"] = upload_id
    out["file_name"] = _uploads[upload_id]["name"]
    return jsonable(out)


def _upload(upload_id) -> dict:
    item = _uploads.get(upload_id)
    if not item:
        raise S.ValidationError(["Le fichier déposé n'est plus en mémoire (serveur redémarré ?) : "
                                 "déposez-le de nouveau."])
    return item


@app.post("/api/import")
def import_file(file: UploadFile = File(...), sheet: Optional[str] = Form(None),
                header_row: Optional[int] = Form(None)):
    """Dépose un fichier client : services.import_client_file (détection feuille / colonnes + aperçu)."""
    data = file.file.read()
    upload_id = uuid.uuid4().hex
    with _lock:
        info = S.import_client_file(BytesIO(data), sheet=sheet or None, header_row=header_row)
        _uploads[upload_id] = {"bytes": data, "name": file.filename or "fichier"}
        while len(_uploads) > MAX_UPLOADS:
            _uploads.popitem(last=False)
        return _import_response(upload_id, info)


class Reanalyse(BaseModel):
    sheet: Optional[str] = None
    header_row: Optional[int] = None


@app.post("/api/import/{upload_id}/reanalyse")
def reanalyse(upload_id: str, body: Reanalyse):
    """Autre feuille ou autre ligne d'en-têtes : services.import_client_file sur le même fichier."""
    with _lock:
        item = _upload(upload_id)
        info = S.import_client_file(BytesIO(item["bytes"]), sheet=body.sheet, header_row=body.header_row)
        return _import_response(upload_id, info)


class Matching(BaseModel):
    upload_id: str
    sheet: str
    header_row: int
    column: str
    qty_column: Optional[str] = None
    client: str = ""
    user: str = ""


@app.post("/api/matching")
def matching(body: Matching):
    """Lance le matching et crée la session : services.run_matching."""
    with _lock:
        item = _upload(body.upload_id)
        session = S.run_matching(BytesIO(item["bytes"]), body.sheet, body.header_row, body.column, body.client,
                                 body.user, source_name=item["name"], qty_column=body.qty_column or None)
        _uploads.pop(body.upload_id, None)
        return jsonable({"id": session["id"], "counts": S.counts(session)})


# =============================================================== sessions et validation

@app.get("/api/sessions")
def sessions():
    """services.list_sessions"""
    with _lock:
        return jsonable(S.list_sessions())


@app.get("/api/sessions/{session_id}")
def session(session_id: str):
    """La session avec ses compteurs, la file des lignes à vérifier, les alertes de quantité,
    l'explication de chaque motif et les infos des équipements cités (services.equipment_info)."""
    with _lock:
        s = S.load_session(session_id)
        ids = {c["id"] for l in s["lignes"] for c in l["candidats"]}
        ids |= {l["choix"]["id"] for l in s["lignes"] if l["choix"] and l["choix"].get("id")}
        return jsonable({
            "session": s,
            "counts": S.counts(s),
            "queue": S.review_queue(s),
            "quantity_alerts": S.quantity_alerts(s),
            "explications": {l["ligne"]: S.explain(l["motif"]) for l in s["lignes"]},
            "k_champs": _k_champs(s),
            "quantites": {l["ligne"]: S.line_quantity(l) for l in s["lignes"]},
            "equipements": {i: S.equipment_info(i) for i in ids},
        })


class Decision(BaseModel):
    ligne: int
    kind: str
    equipment_id: Optional[str] = None
    user: str = ""


@app.post("/api/sessions/{session_id}/decision")
def decision(session_id: str, body: Decision):
    """services.save_decision"""
    with _lock:
        s = S.save_decision(session_id, body.ligne, body.equipment_id, body.kind, body.user)
        return jsonable({"counts": S.counts(s)})


class UserOnly(BaseModel):
    user: str = ""


@app.post("/api/sessions/{session_id}/accept-auto")
def accept_auto(session_id: str, body: UserOnly):
    """services.accept_all_auto"""
    with _lock:
        return {"acceptees": S.accept_all_auto(session_id, body.user)}


@app.get("/api/sessions/{session_id}/lines/{ligne}/subcontract-choices")
def subcontract_choices(session_id: str, ligne: int, limit: int = 30):
    """services.subcontract_choices (suggestions de la ligne d'abord, puis toute la base)."""
    with _lock:
        s = S.load_session(session_id)
        line = next((l for l in s["lignes"] if l["ligne"] == ligne), None)
        if line is None:
            raise ValueError(f"Ligne {ligne} introuvable dans la session.")
        return jsonable([{"id": i, "label": lab} for i, lab in S.subcontract_choices(line)[:limit]])


@app.get("/api/explain")
def explain(motif: str = ""):
    """services.explain"""
    return {"texte": S.explain(motif)}


# =============================================================== équipements de la base

@app.get("/api/equipment")
def equipment(q: str = "", limit: int = 30):
    """Recherche dans toute la base : services.search_equipment (sans texte : début de la liste)."""
    with _lock:
        return jsonable([{"id": i, "label": lab} for i, lab in S.search_equipment(q, limit=limit)])


@app.get("/api/equipment/all")
def equipment_all():
    """services.equipment_choices (liste complète)."""
    with _lock:
        return jsonable([{"id": i, "label": lab} for i, lab in S.equipment_choices()])


@app.get("/api/equipment/by-label")
def equipment_by_label(label: str = ""):
    """services.find_equipment_by_label"""
    with _lock:
        eq_id = S.find_equipment_by_label(label)
        return jsonable({"id": eq_id, "info": S.equipment_info(eq_id) if eq_id else None})


@app.get("/api/equipment/next-id")
def equipment_next_id(lot: str = "", label: str = ""):
    """services.next_equipment_id"""
    with _lock:
        return {"id": S.next_equipment_id(lot, label) if lot and label.strip() else ""}


@app.get("/api/equipment/{eq_id}")
def equipment_info(eq_id: str):
    """services.equipment_info"""
    with _lock:
        return jsonable(S.equipment_info(eq_id))


@app.get("/api/equipment/{eq_id}/operations")
def equipment_operations(eq_id: str):
    """services.equipment_operations"""
    with _lock:
        return table(S.equipment_operations(eq_id))


@app.get("/api/base/lists")
def base_lists():
    """services.base_lists (listes déroulantes du formulaire)."""
    with _lock:
        return jsonable(S.base_lists())


@app.get("/api/base/mtime")
def base_mtime():
    """services.base_mtime (pour détecter une modification de la base par quelqu'un d'autre)."""
    return {"mtime": S.base_mtime()}


class Operation(BaseModel):
    operation: Optional[str] = ""
    niveau: Optional[int] = None
    temps_h: Optional[float] = None
    periode_standard: Optional[str] = None
    periode_particuliere: Optional[str] = None
    intervenants: list[str] = []


class Operations(BaseModel):
    operations: list[Operation] = []


@app.post("/api/operations/hours")
def operations_hours(body: Operations):
    """services.operations_hours (total en direct pendant la saisie)."""
    with _lock:
        return jsonable(S.operations_hours([op.model_dump() for op in body.operations]))


class NewEquipment(BaseModel):
    label: str = ""
    lot: Optional[str] = None
    type: Optional[str] = None
    operations: list[Operation] = []
    user: str = ""
    session_id: Optional[str] = None
    lines: list[int] = []
    expected_mtime: Optional[float] = None


@app.post("/api/equipment")
def create_equipment(body: NewEquipment):
    """services.create_equipment"""
    with _lock:
        res = S.create_equipment(body.label, body.lot, body.type, [op.model_dump() for op in body.operations],
                                 user=body.user, session_id=body.session_id, lines=body.lines,
                                 expected_mtime=body.expected_mtime)
        return jsonable(res)


class MoreOperations(BaseModel):
    eq_id: Optional[str] = None
    operations: list[Operation] = []
    user: str = ""
    session_id: Optional[str] = None
    lines: list[int] = []
    expected_mtime: Optional[float] = None


@app.post("/api/operations/add")
def add_operations(body: MoreOperations):
    """services.add_operations (l'ID est dans le corps : s'il manque, le service renvoie son message)."""
    with _lock:
        res = S.add_operations(body.eq_id or "", [op.model_dump() for op in body.operations], user=body.user,
                               session_id=body.session_id, lines=body.lines, expected_mtime=body.expected_mtime)
        return jsonable(res)


class Texts(BaseModel):
    texts: list[str] = []


@app.post("/api/normalize")
def normalize_texts(body: Texts):
    """normalize.normalize (sert à pré-cocher les lignes qui portent le même nom)."""
    return {"normalises": [normalize(t) for t in body.texts]}


# =============================================================== coefficients (saisis par l'équipe, en %)

# Clé dans la session, libellé affiché, nom attendu par services.results_table (voir services.k_hours).
K_CHAMPS = [
    ("correctif", "Préventif/correctif (%)", "coeff_correctif"),
    ("conduite", "Conduite (%)", "coeff_conduite"),
    ("encadrement", "Encadrement (%)", "coeff_encadrement"),
    ("gmao", "GMAO (%)", "coeff_GMAO"),
]
# Valeurs par défaut (anciennes estimations, à confirmer) : prises tant que la liste n'a pas sa propre valeur.
K_DEFAUTS = {"correctif": 10.0, "conduite": 5.0, "encadrement": 8.0, "gmao": 5.0}
# Base de calcul de chaque coefficient (affichée sur la page et dans la feuille Paramètres de l'export)
BASE_PREVENTIF = "Préventif"
BASE_SOMME = "Préventif + correctif + conduite"


def k_base(nom) -> str:
    return BASE_PREVENTIF if nom in S.K_SUR_PREVENTIF else BASE_SOMME


class KValues(BaseModel):
    correctif: Optional[str] = ""
    conduite: Optional[str] = ""
    encadrement: Optional[str] = ""
    gmao: Optional[str] = ""


def _parse_pourcentage(raw, libelle):
    """Texte saisi -> (pourcentage, erreur). Vide -> (None, None). La virgule est acceptée.
    Refusés : texte non numérique, 0, négatif."""
    txt = (raw or "").strip().replace(",", ".")
    if not txt:
        return None, None
    try:
        value = float(txt)
    except ValueError:
        return None, f"{libelle} : entrez un nombre, par exemple 50."
    if not math.isfinite(value) or value <= 0:
        return None, f"{libelle} : le pourcentage doit être supérieur à 0."
    return value, None


def _k_de_session(s) -> dict:
    """Pourcentages de la liste : valeur enregistrée dans la session, sinon la valeur par défaut.
    None = champ vidé par l'utilisateur (compté 0)."""
    saisi = s.get("k") or {}
    return {key: saisi[key] if key in saisi else K_DEFAUTS[key] for key, _, _ in K_CHAMPS}


def _k_champs(s) -> list:
    """Les champs tels que les pages les affichent : une seule source pour Valider, Résultats et l'export."""
    pct = _k_de_session(s)
    return [{"cle": key, "libelle": libelle, "pourcentage": pct[key], "base": k_base(nom)}
            for key, libelle, nom in K_CHAMPS]


def _k_pour_resultats(s) -> dict:
    """Même forme que services.k_parameters() : coefficients en fraction (50 -> 0,5), vide = 0, avec alertes."""
    saisi = _k_de_session(s)
    valeurs, alertes = {}, []
    for key, libelle, nom in K_CHAMPS:
        pct = saisi[key]
        valeurs[nom] = pct / 100 if pct else 0.0
        if not pct:
            alertes.append(f"{libelle.replace(' (%)', '')} : coefficient non renseigné, heures = 0")
    return {"valeurs": valeurs, "alertes": alertes, "ajoutes": [], "avertissement": None}


@app.post("/api/sessions/{session_id}/k")
def save_k(session_id: str, body: KValues):
    """Enregistre les 4 pourcentages dans la session (pas dans la base). Vide = compté 0.
    Si une valeur est refusée, rien n'est enregistré : les messages disent quoi corriger."""
    with _lock:
        s = S.load_session(session_id)
        saisis = body.model_dump()
        valeurs, erreurs = {}, []
        for key, libelle, _ in K_CHAMPS:
            valeurs[key], erreur = _parse_pourcentage(saisis[key], libelle)
            if erreur:
                erreurs.append(erreur)
        if erreurs:
            raise S.ValidationError(erreurs)
        s["k"] = valeurs
        S._save_session(s)  # même écriture sûre que les décisions (services.py)
        return jsonable({"k": valeurs, "k_champs": _k_champs(s), "alertes": _k_pour_resultats(s)["alertes"]})


# =============================================================== résultats et apprentissage

@app.get("/api/sessions/{session_id}/results")
def results(session_id: str):
    """services.summary, coefficients K de la session, quantity_alerts, results_table, results_totals."""
    with _lock:
        s = S.load_session(session_id)
        k = _k_pour_resultats(s)
        df = S.results_table(s, k)
        return jsonable({
            "client": s["client"],
            "summary": S.summary(s),
            "k": k,
            "k_champs": _k_champs(s),
            "quantity_alerts": S.quantity_alerts(s),
            "table": table(df),
            "totals": S.results_totals(df),
            "col_total": S.COL_HEURES_TOTAL,
            "k_columns": S.K_COLUMNS,
            "apprentissage": s.get("apprentissage"),
        })


@app.get("/api/sessions/{session_id}/export")
def export(session_id: str):
    """Écrit exports/<session>_resultats.xlsx (export_excel.py) et l'envoie.
    Coefficients : ceux de la session uniquement (jamais la feuille Parametres de la base), enregistrés
    dans la feuille Paramètres du fichier ; colonnes des coefficients et totaux écrits en formules Excel."""
    with _lock:
        s = S.load_session(session_id)
        alerts = _k_pour_resultats(s)["alertes"] + S.quantity_alerts(s)
        path = export_excel.export_results(S, s, K_CHAMPS, _k_de_session(s), alerts, k_base)
    return FileResponse(path, filename=path.name,
                        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


@app.post("/api/sessions/{session_id}/learn")
def learn(session_id: str):
    """services.run_learning"""
    with _lock:
        return jsonable(S.run_learning(session_id))


# =============================================================== FDV (pages après le matching)

@app.exception_handler(fdv_api.C.LibreOfficeAbsent)
async def _sans_libreoffice(request: Request, e: Exception):
    return _error(503, [str(e)])


@app.exception_handler(fdv_api.C.RecalculImpossible)
async def _recalcul_impossible(request: Request, e: Exception):
    return _error(502, [str(e)])


app.include_router(fdv_api.creer_router(S, _lock, jsonable, _k_de_session))


# =============================================================== pages HTML

app.mount("/", StaticFiles(directory=FRONTEND_DIR, html=True), name="frontend")
