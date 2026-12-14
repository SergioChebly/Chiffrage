"""API des pages FDV : un « chiffrage » = les lignes du matching + toutes les saisies des pages FDV.

Fichiers, dans chiffrages/ :
- <id>.json        les saisies et les lignes du matching (c'est aussi le fichier « Enregistrer le chiffrage ») ;
- <id>.calcul.json les dernières valeurs calculées, avec l'empreinte des saisies correspondantes ;
- <id>.xlsx        la copie de travail du template, régénérée à chaque recalcul.
"""
import hashlib
import json
import os
import re
import tempfile
import threading
import uuid
from datetime import datetime
from pathlib import Path
from typing import Optional
from urllib.parse import quote

from fastapi import APIRouter, File, UploadFile
from fastapi.responses import Response
from openpyxl import load_workbook
from pydantic import BaseModel

from . import fdv_calcul as C
from . import fdv_schema as F

DOSSIER = Path(__file__).resolve().parent.parent / "chiffrages"
FORMAT = "chiffrage-fdv"
COEFS = {"correctif": "Info CDC!C46", "conduite": "Info CDC!C47", "encadrement": "Info CDC!C48", "gmao": "Info CDC!C49"}
XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


class Depuis(BaseModel):
    session_id: str
    chiffrage_id: Optional[str] = None  # chiffrage à mettre à jour ; sinon le plus récent de cette liste


class Saisies(BaseModel):
    entrees: dict


# =============================================================== fichiers

def _chemin(cid, suffixe=".json") -> Path:
    if not re.fullmatch(r"[0-9a-f]{12}", cid or ""):
        raise ValueError("Chiffrage introuvable.")
    return DOSSIER / f"{cid}{suffixe}"


def _ecrit_json(path, data):
    DOSSIER.mkdir(exist_ok=True)
    fd, tmp = tempfile.mkstemp(suffix=".tmp", dir=DOSSIER)
    with os.fdopen(fd, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=1)
    os.replace(tmp, path)


def _charge(cid) -> dict:
    p = _chemin(cid)
    if not p.exists():
        raise ValueError("Chiffrage introuvable : il a peut-être été supprimé.")
    ch = json.loads(p.read_text(encoding="utf-8"))
    ch["entrees"] = {**F.defauts(), **ch["entrees"]}  # champs ajoutés au template depuis l'enregistrement
    return ch


def _enregistre(ch):
    ch["modifie_le"] = datetime.now().isoformat(timespec="seconds")
    _ecrit_json(_chemin(ch["id"]), ch)


def _nouveau(session_id, entrees, lignes) -> dict:
    return {"format": FORMAT, "version": 1, "id": uuid.uuid4().hex[:12], "session_id": session_id,
            "entrees": {**F.defauts(), **entrees}, "lignes": lignes}


def _empreinte(ch) -> str:
    contenu = json.dumps([ch["entrees"], ch["lignes"], F.TEMPLATE.stat().st_mtime], sort_keys=True, ensure_ascii=False)
    return hashlib.sha256(contenu.encode("utf-8")).hexdigest()


def _calcul(ch):
    """(dernier calcul ou None, correspond-il aux saisies actuelles ?)"""
    p = _chemin(ch["id"], ".calcul.json")
    if not p.exists() or not _chemin(ch["id"], ".xlsx").exists():
        return None, False
    calc = json.loads(p.read_text(encoding="utf-8"))
    return calc, calc["empreinte"] == _empreinte(ch)


def _client(ch) -> str:
    return ch["entrees"].get("FDV!C6") or ""


def _nom_fichier(ch) -> str:
    return re.sub(r'[<>:"/\\|?*\x00-\x1f]+', "", _client(ch)).strip(" .").replace(" ", "_")[:80] or "client"


def _refuse(constante):
    raise ValueError(constante)  # NaN, Infinity : jamais écrits par l'outil


def _telechargement(contenu: bytes, nom: str, media: str) -> Response:
    return Response(contenu, media_type=media,
                    headers={"Content-Disposition": f"attachment; filename*=UTF-8''{quote(nom)}"})


# =============================================================== routes

def creer_router(S, lock, jsonable, k_de_session) -> APIRouter:
    """S : services du matching ; lock : leur verrou ; k_de_session : pourcentages saisis pendant le matching."""
    r = APIRouter(prefix="/api/fdv")
    fichiers = threading.Lock()  # lecture, modification et écriture d'un chiffrage
    calculs = threading.Lock()   # un recalcul à la fois : valeurs et .xlsx restent cohérents

    def lignes_matching(session_id) -> list:
        """Les lignes de l'export « Résultats », rangées par titre de colonne selon l'en-tête du template."""
        with lock:
            # Les colonnes de coefficients ne sont pas reprises : leur valeur n'a pas d'effet ici.
            df = S.results_table(S.load_session(session_id), {"valeurs": {n: 0.0 for n, _, _ in S.K_PARAMETRES}})
        if not len(df):
            return []
        titres = [t for _, t in C.colonnes_equipements()]
        manquants = [t for t in titres if t not in df.columns]
        if manquants:
            raise ValueError("Colonnes absentes des résultats du matching : " + ", ".join(manquants))
        return [[None if v == "" else v for v in ligne] for ligne in jsonable(df[titres].values.tolist())]

    def etat(ch) -> dict:
        calc, a_jour = _calcul(ch)
        modifie, coefs = False, None
        if ch.get("session_id"):
            try:
                modifie = lignes_matching(ch["session_id"]) != ch["lignes"]
                with lock:
                    k = k_de_session(S.load_session(ch["session_id"]))
                coefs = {COEFS[n]: (v or 0) / 100 for n, v in k.items()}
            except (FileNotFoundError, ValueError):
                pass  # chiffrage chargé depuis un autre poste : la liste du matching n'est pas ici
        return {"id": ch["id"], "session_id": ch.get("session_id"), "client": _client(ch), "entrees": ch["entrees"],
                "ids": sorted({l[2] for l in ch["lignes"] if l[2]}), "valeurs": calc["cellules"] if calc else {},
                "calcule_le": calc["le"] if calc else None, "a_jour": a_jour,
                "matching_modifie": modifie, "coefs_matching": coefs}

    def recalcul(cid, force=False) -> dict:
        with calculs:
            ch = _charge(cid)
            if force or not _calcul(ch)[1]:
                empreinte = _empreinte(ch)  # une saisie faite pendant le calcul rendra ce résultat périmé
                F.controle_ensemble(ch["entrees"])
                res = C.recalcule(ch["entrees"], ch["lignes"], _chemin(cid, ".xlsx"))
                _ecrit_json(_chemin(cid, ".calcul.json"),
                            {"empreinte": empreinte, "le": datetime.now().isoformat(timespec="seconds"), **res})
            return ch

    @r.get("/schema")
    def schema():
        return F.schema()["pages"]

    @r.get("")
    def liste():
        out = []
        for p in DOSSIER.glob("*.json"):
            if not p.name.endswith(".calcul.json"):
                ch = json.loads(p.read_text(encoding="utf-8"))
                out.append({"id": ch["id"], "client": _client(ch), "session_id": ch.get("session_id"),
                            "modifie_le": ch["modifie_le"]})
        return sorted(out, key=lambda c: c["modifie_le"], reverse=True)

    @r.post("/depuis-session")
    def depuis_session(body: Depuis):
        """Crée le chiffrage d'une liste, ou met à jour ses équipements en gardant les saisies."""
        lignes = lignes_matching(body.session_id)
        if not lignes:
            raise ValueError("Cette liste n'a aucune ligne à chiffrer.")
        if len(lignes) > C.LIGNES_MAX:
            raise ValueError(f"La liste a {len(lignes)} lignes : le template de la FDV en calcule {C.LIGNES_MAX} au "
                             "maximum. Découpez le fichier client en plusieurs listes.")
        with lock:
            client = S.load_session(body.session_id)["client"]
        with fichiers:
            existant = body.chiffrage_id or next((c["id"] for c in liste() if c["session_id"] == body.session_id), None)
            if existant:
                ch = _charge(existant)
                ch["lignes"] = lignes
            else:
                ch = _nouveau(body.session_id, {"FDV!C6": client}, lignes)
            _enregistre(ch)
        return {"id": ch["id"], "nouveau": not existant}

    @r.post("/charger")
    def charger(fichier: UploadFile = File(...)):
        """Fichier « Enregistrer le chiffrage » -> nouveau chiffrage (n'écrase jamais un chiffrage existant)."""
        n = len(C.colonnes_equipements())
        try:
            lu = json.loads(fichier.file.read().decode("utf-8-sig"), parse_constant=_refuse)
            valide = (lu["format"] == FORMAT and isinstance(lu["entrees"], dict) and isinstance(lu["lignes"], list)
                      and all(isinstance(l, list) and len(l) == n and
                              all(x is None or isinstance(x, (str, int, float)) for x in l) for l in lu["lignes"])
                      and isinstance(lu.get("session_id"), (str, type(None))))
        except (ValueError, KeyError, TypeError):
            valide = False
        if not valide:
            raise ValueError("Ce fichier n'est pas un chiffrage enregistré par l'outil (.json).")
        if len(lu["lignes"]) > C.LIGNES_MAX:
            raise ValueError(f"Ce chiffrage a plus de {C.LIGNES_MAX} lignes.")
        champs = F.schema()["fields"]
        entrees = {k: F.controle(k, v) for k, v in lu["entrees"].items() if k in champs}
        ch = _nouveau(lu.get("session_id"), entrees, lu["lignes"])
        F.controle_ensemble(ch["entrees"])
        _enregistre(ch)
        return {"id": ch["id"], "ignores": sorted(k for k in lu["entrees"] if k not in champs)}

    @r.get("/catalogue-base")
    def catalogue_base():
        """Feuille Services de la base de gammes, au format de la feuille Prestations."""
        with lock:
            wb = load_workbook(S.BASE, data_only=True, read_only=True)
            try:
                lignes = [dict(zip(F.PRESTATIONS_COLS, l[:8]))
                          for l in wb["Services"].iter_rows(min_row=2, values_only=True)]
            finally:
                wb.close()
        return jsonable([l for l in lignes if l.get("id")])

    @r.get("/{cid}")
    def lire(cid: str):
        return etat(_charge(cid))

    @r.put("/{cid}/entrees")
    def saisir(cid: str, body: Saisies):
        """Enregistre les champs modifiés. Si un seul est refusé, rien n'est enregistré."""
        with fichiers:
            ch = _charge(cid)
            for key, v in body.entrees.items():
                ch["entrees"][key] = F.controle(key, v)
            F.controle_ensemble(ch["entrees"])
            _enregistre(ch)
        return {"a_jour": _calcul(ch)[1]}

    @r.post("/{cid}/recalculer")
    def recalculer(cid: str):
        recalcul(cid, force=True)
        return etat(_charge(cid))

    @r.get("/{cid}/equipements")
    def equipements(cid: str):
        ch = _charge(cid)
        calc, _ = _calcul(ch)
        # Après une reprise du matching, les anciens résultats ne correspondent plus aux lignes
        calculees = calc["equipements"] if calc and calc.get("lignes") == ch["lignes"] else [[None] * 3] * len(ch["lignes"])
        return {"columns": [t for _, t in C.colonnes_equipements()] + ["Lot", "Chiffré (1/0)", "Préventif retenu h/an"],
                "rows": [ligne + calculee for ligne, calculee in zip(ch["lignes"], calculees)]}

    @r.get("/{cid}/projet")
    def projet(cid: str):
        ch = _charge(cid)
        return _telechargement(json.dumps(ch, ensure_ascii=False, indent=1).encode("utf-8"),
                               f"Chiffrage_{_nom_fichier(ch)}.json", "application/json")

    @r.get("/{cid}/excel")
    def excel(cid: str):
        ch = recalcul(cid)
        return _telechargement(_chemin(cid, ".xlsx").read_bytes(), f"Base_FDV_{_nom_fichier(ch)}.xlsx", XLSX)

    @r.get("/{cid}/pdf")
    def pdf(cid: str):
        ch = recalcul(cid)
        nom = f"FDV_{_nom_fichier(ch)}.pdf"
        with tempfile.TemporaryDirectory() as d:
            C.pdf(_chemin(cid, ".xlsx"), Path(d) / nom)
            return _telechargement((Path(d) / nom).read_bytes(), nom, "application/pdf")

    return r
