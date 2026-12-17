"""API des pages FDV : un « chiffrage » = les lignes du matching + les cellules modifiées dans les pages.

Fichiers, dans chiffrages/ :
- <id>.json        les saisies et les lignes du matching (c'est aussi le fichier « Enregistrer » ) ;
- <id>.calcul.json les valeurs du dernier fichier exporté, avec l'empreinte des saisies correspondantes ;
- <id>.xlsx .pdf .png  le dernier fichier calculé par Excel, son PDF et la vignette.
"""
import hashlib
import json
import os
import re
import tempfile
import threading
import uuid
from datetime import date, datetime
from pathlib import Path
from typing import Optional
from urllib.parse import quote

from fastapi import APIRouter, File, UploadFile
from fastapi.responses import FileResponse, Response
from pydantic import BaseModel

from . import classeur as K
from . import fdv_calcul as C

DOSSIER = Path(__file__).resolve().parent.parent / "chiffrages"
FORMAT, VERSION = "chiffrage-fdv", 2
CLIENT = "FDV!C6"
COEFS = {"correctif": "Info CDC!C46", "conduite": "Info CDC!C47", "encadrement": "Info CDC!C48", "gmao": "Info CDC!C49"}
XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


class Ouvrir(BaseModel):
    session_id: Optional[str] = None
    chiffrage_id: Optional[str] = None  # chiffrage ouvert en dernier par ce navigateur
    continuer: bool = False             # bouton « Continuer vers la FDV » : le chiffrage doit être celui de la liste


class Cellules(BaseModel):
    cellules: dict


class MiseAJour(BaseModel):
    session_id: Optional[str] = None
    remplacer: bool = False  # l'utilisateur accepte de perdre ses modifications dans les colonnes d'import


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


def _complete(lignes) -> list:
    """Lignes enregistrées avant l'ajout d'une colonne d'import (AB « Type (base) ») : colonnes manquantes vides."""
    n = len(K.colonnes_import())
    return [l + [None] * (n - len(l)) if len(l) < n else l for l in lignes]


def _charge(cid) -> dict:
    p = _chemin(cid)
    if not p.exists():
        raise ValueError("Chiffrage introuvable : il a peut-être été supprimé.")
    ch = json.loads(p.read_text(encoding="utf-8"))
    ch["lignes"] = _complete(ch.get("lignes") or [])
    return ch


def _enregistre(ch):
    ch["modifie_le"] = datetime.now().isoformat(timespec="seconds")
    _ecrit_json(_chemin(ch["id"]), ch)


def _nouveau(session_id=None, cellules=None, lignes=None) -> dict:
    return {"format": FORMAT, "version": VERSION, "id": uuid.uuid4().hex[:12], "session_id": session_id,
            "cellules": cellules or {}, "lignes": lignes or []}


def _empreinte(ch) -> str:
    contenu = json.dumps([ch["cellules"], ch["lignes"], K.TEMPLATE.stat().st_mtime], sort_keys=True, ensure_ascii=False)
    return hashlib.sha256(contenu.encode("utf-8")).hexdigest()


def _client(ch) -> str:
    return str(ch["cellules"].get(CLIENT) or "").strip()


def _nom_fichier(ch, prefixe, extension) -> str:
    client = re.sub(r'[<>:"/\\|?*\x00-\x1f]+', "", _client(ch)).strip(" .").replace(" ", "_")[:80] or "client"
    return f"{prefixe}_{client}_{date.today().isoformat()}.{extension}"


def _refuse(constante):
    raise ValueError(constante)  # NaN, Infinity : jamais écrits par l'outil


def _disposition(nom):
    return {"Content-Disposition": f"attachment; filename*=UTF-8''{quote(nom)}"}


# =============================================================== saisies

def origine(ch, cle):
    """Contenu d'une cellule si l'utilisateur n'y avait rien saisi : matching, sinon template."""
    nom, adresse, ligne, _ = K.decoupe(cle)
    if nom == K.EQUIPEMENTS and 2 <= ligne < len(ch["lignes"]) + 2:
        col = adresse.rstrip("0123456789")
        for i, (lettre, _) in enumerate(K.colonnes_import()):
            if lettre == col:
                return ch["lignes"][ligne - 2][i]
    return K.contenu(cle)


def saisit(ch, cellules):
    """Applique des saisies. Si une seule est refusée, rien n'est gardé. Une cellule remise à son contenu
    d'origine n'est plus une saisie (dans le fichier, la cellule du template reste alors intacte)."""
    nouvelles = {**ch["cellules"], **cellules}
    for cle, v in cellules.items():
        v = K.valide(cle, v, nouvelles)
        o = origine(ch, cle)
        if v == o:
            nouvelles.pop(cle, None)
        else:
            nouvelles[cle] = v
    ch["cellules"] = nouvelles


def saisies_import(ch) -> list:
    """Cellules modifiées à la main dans les colonnes d'import d'equipements."""
    cols = {lettre for lettre, _ in K.colonnes_import()}
    res = []
    for cle in ch["cellules"]:
        nom, adresse, ligne, _ = K.decoupe(cle)
        if nom == K.EQUIPEMENTS and ligne >= 2 and adresse.rstrip("0123456789") in cols:
            res.append(cle)
    return res


# =============================================================== routes

def creer_router(S, lock, jsonable, k_de_session) -> APIRouter:
    """S : services du matching ; lock : leur verrou ; k_de_session : pourcentages saisis pendant le matching."""
    r = APIRouter(prefix="/api/fdv")
    fichiers = threading.RLock()  # lecture, modification et écriture d'un chiffrage
    calculs = threading.Lock()    # un recalcul à la fois : valeurs et .xlsx restent cohérents

    def lignes_matching(session_id) -> list:
        """État actuel de la liste, comme l'export « Résultats », rangé par titre de colonne selon l'en-tête du
        template. Les 4 colonnes d'heures de coefficients ne sont pas reprises : Analyse les recalcule."""
        with lock:
            df = S.results_table(S.load_session(session_id), {"valeurs": {n: 0.0 for n, _, _ in S.K_PARAMETRES}})
        if not len(df):
            return []
        with lock:
            types = S.base_data()["types_par_id"]
        df["Type (base)"] = [types.get(i, "") if i else "" for i in df["ID"]]
        titres = [t for _, t in K.colonnes_import()]
        manquants = [t for t in titres if t not in df.columns]
        if manquants:
            raise ValueError("Colonnes absentes des résultats du matching : " + ", ".join(manquants))
        return [[None if v == "" else v for v in ligne] for ligne in jsonable(df[titres].values.tolist())]

    def trop_long(n):
        return (f"La liste a {n} lignes : la Base FDV en calcule {K.LIGNES_MAX} au maximum. La feuille equipements n'a "
                "pas été remplie. Découpez le fichier client en plusieurs listes.")

    def liste() -> list:
        out = []
        for p in DOSSIER.glob("*.json"):
            if p.name.endswith(".calcul.json"):
                continue
            ch = json.loads(p.read_text(encoding="utf-8"))
            if ch.get("version") == VERSION:
                out.append({"id": ch["id"], "client": _client(ch), "session_id": ch["session_id"],
                            "lignes": len(ch["lignes"]), "vide": not ch["cellules"] and not ch["lignes"],
                            "modifie_le": ch["modifie_le"]})
        return sorted(out, key=lambda c: c["modifie_le"], reverse=True)

    def etat(ch) -> dict:
        modifie, coefs, avertissement = False, {}, None
        if ch["session_id"]:
            try:
                lignes = lignes_matching(ch["session_id"])
                modifie = lignes != ch["lignes"]
                if len(lignes) > K.LIGNES_MAX:
                    avertissement = trop_long(len(lignes))
                with lock:
                    k = k_de_session(S.load_session(ch["session_id"]))
                coefs = {COEFS[n]: (v or 0) / 100 for n, v in k.items()}
            except (FileNotFoundError, ValueError):
                pass  # chiffrage chargé depuis un autre poste : la liste du matching n'est pas ici
        return {"id": ch["id"], "session_id": ch["session_id"], "client": _client(ch), "cellules": ch["cellules"],
                "lignes": ch["lignes"], "matching_modifie": modifie, "coefs_matching": coefs,
                "avertissement": avertissement}

    def calcule(cid) -> tuple:
        """(chiffrage, dernier calcul), recalculé par Excel seulement si les saisies ont changé."""
        with calculs:
            ch, p = _charge(cid), _chemin(cid, ".calcul.json")
            empreinte = _empreinte(ch)
            if p.exists() and _chemin(cid, ".xlsx").exists():
                calc = json.loads(p.read_text(encoding="utf-8"))
                if calc["empreinte"] == empreinte:
                    return ch, calc
            for ext in (".calcul.json", ".pdf", ".png"):
                _chemin(cid, ext).unlink(missing_ok=True)
            calc = {"empreinte": empreinte, "valeurs": C.recalcule(ch["cellules"], ch["lignes"], _chemin(cid, ".xlsx"))}
            _ecrit_json(p, calc)
            return ch, calc

    def fichier_pdf(cid):
        ch, _ = calcule(cid)
        with calculs:
            p = _chemin(cid, ".pdf")
            if not p.exists():
                C.pdf(_chemin(cid, ".xlsx"), p)
        return ch, p

    @r.get("/modele")
    def modele():
        return K.modele()

    @r.get("/types-equipements")
    def types_equipements():
        """Type de chaque équipement de la base (Base, Industrie, Piscine, Biomasse…) : sert aux suggestions."""
        with lock:
            return jsonable(S.base_data()["types_par_id"])

    @r.get("")
    def chiffrages():
        return liste()

    @r.post("/ouvrir")
    def ouvrir(body: Ouvrir):
        """Chiffrage à afficher : le dernier ouvert s'il va avec la liste en cours (ou n'a pas de liste), sinon celui
        de la liste, sinon un nouveau (rempli avec l'état actuel du matching, ou vide s'il n'y a pas de liste).
        Avec continuer : un chiffrage commencé sans liste est repris ; « rattacher » = demander avant."""
        with fichiers:
            tous = liste()
            dernier = next((c for c in tous if c["id"] == body.chiffrage_id), None)
            sans_liste = dernier and not dernier["session_id"]
            if dernier and (not body.session_id or dernier["session_id"] == body.session_id
                            or (sans_liste and not body.continuer)):
                return {"id": dernier["id"]}
            if not body.session_id:
                vide = next((c for c in tous if c["vide"] and not c["session_id"]), None)
                if vide:
                    return {"id": vide["id"]}
                ch = _nouveau()
            else:
                de_la_liste = next((c for c in tous if c["session_id"] == body.session_id), None)
                if de_la_liste:
                    return {"id": de_la_liste["id"]}
                if sans_liste and not dernier["lignes"]:
                    return {"id": dernier["id"], "rattacher": not dernier["vide"]}
                lignes = lignes_matching(body.session_id)
                with lock:
                    client = S.load_session(body.session_id)["client"]
                # Plus de 500 lignes : la page s'ouvre quand même, etat() donne l'avertissement
                ch = _nouveau(body.session_id, {}, lignes if len(lignes) <= K.LIGNES_MAX else [])
                if client:
                    saisit(ch, {CLIENT: client})
            _enregistre(ch)
            return {"id": ch["id"]}

    @r.post("/nouveau")
    def nouveau():
        """Chiffrage vide, sans liste de matching."""
        ch = _nouveau()
        _enregistre(ch)
        return {"id": ch["id"]}

    @r.post("/charger")
    def charger(fichier: UploadFile = File(...)):
        """Fichier « Enregistrer » -> nouveau chiffrage (n'écrase jamais un chiffrage existant)."""
        n = len(K.colonnes_import())
        try:
            lu = json.loads(fichier.file.read().decode("utf-8-sig"), parse_constant=_refuse)
            valide = (lu["format"] == FORMAT and isinstance(lu["lignes"], list)
                      and all(isinstance(l, list) and n - 1 <= len(l) <= n and
                              all(x is None or isinstance(x, (str, int, float)) for x in l) for l in lu["lignes"])
                      and isinstance(lu.get("session_id"), (str, type(None))))
        except (ValueError, KeyError, TypeError):
            valide = False
        if not valide:
            raise ValueError("Ce fichier n'est pas un chiffrage enregistré par l'outil (.json).")
        if lu.get("version") != VERSION or not isinstance(lu.get("cellules"), dict):
            raise ValueError("Ce chiffrage vient de l'ancienne version de l'outil : ouvrez-le avec "
                             "gen_avec_fdv_html_ancien.")
        if len(lu["lignes"]) > K.LIGNES_MAX:
            raise ValueError(f"Ce chiffrage a plus de {K.LIGNES_MAX} lignes.")
        ch = _nouveau(lu.get("session_id"), {}, _complete(lu["lignes"]))
        saisit(ch, lu["cellules"])
        if ch["session_id"]:
            try:
                with lock:
                    S.load_session(ch["session_id"])
            except (FileNotFoundError, ValueError):
                ch["session_id"] = None  # liste de matching d'un autre poste
        _enregistre(ch)
        return {"id": ch["id"], "session_id": ch["session_id"]}

    @r.get("/{cid}")
    def lire(cid: str):
        return etat(_charge(cid))

    @r.put("/{cid}/cellules")
    def saisir(cid: str, body: Cellules):
        with fichiers:
            ch = _charge(cid)
            saisit(ch, body.cellules)
            _enregistre(ch)
        return {"client": _client(ch)}

    @r.post("/{cid}/equipements")
    def mettre_a_jour(cid: str, body: MiseAJour):
        """Réécrit les colonnes d'import avec l'état actuel du matching. Aucune autre cellule n'est touchée."""
        with fichiers:
            ch = _charge(cid)
            session = body.session_id or ch["session_id"]
            if not session:
                raise ValueError("Aucune liste de matching n'est liée à ce chiffrage : importez d'abord un fichier "
                                 "client, ou choisissez une liste dans la page Valider.")
            lignes = lignes_matching(session)
            if len(lignes) > K.LIGNES_MAX:
                raise ValueError(trop_long(len(lignes)))
            perdues = saisies_import(ch)
            if perdues and not body.remplacer:
                return {"a_confirmer": perdues}
            for cle in perdues:
                del ch["cellules"][cle]
            if not ch["session_id"] and not ch["cellules"]:  # chiffrage encore vide : nom du client de la liste
                with lock:
                    saisit(ch, {CLIENT: S.load_session(session)["client"]})
            ch["lignes"], ch["session_id"] = lignes, session
            _enregistre(ch)
        return {"lignes": len(lignes)}

    @r.get("/{cid}/projet")
    def projet(cid: str):
        ch = _charge(cid)
        return Response(json.dumps(ch, ensure_ascii=False, indent=1).encode("utf-8"), media_type="application/json",
                        headers=_disposition(_nom_fichier(ch, "Chiffrage", "json")))

    @r.post("/{cid}/recalculer")
    def recalculer(cid: str):
        """Fichier final calculé par Excel : ses valeurs, pour l'aperçu et la comparaison."""
        ch, calc = calcule(cid)
        return {"valeurs": calc["valeurs"], "excel": _nom_fichier(ch, "Base_FDV", "xlsx"),
                "pdf": _nom_fichier(ch, "FDV", "pdf")}

    @r.get("/{cid}/excel")
    def excel(cid: str):
        ch, _ = calcule(cid)
        return Response(_chemin(cid, ".xlsx").read_bytes(), media_type=XLSX,
                        headers=_disposition(_nom_fichier(ch, "Base_FDV", "xlsx")))

    @r.get("/{cid}/pdf")
    def pdf(cid: str):
        ch, p = fichier_pdf(cid)
        return Response(p.read_bytes(), media_type="application/pdf", headers=_disposition(_nom_fichier(ch, "FDV", "pdf")))

    @r.get("/{cid}/vignette")
    def vignette(cid: str):
        _, p = fichier_pdf(cid)
        with calculs:
            image = _chemin(cid, ".png")
            if not image.exists():
                C.vignette(p, image)
        return FileResponse(image, media_type="image/png", headers={"Cache-Control": "no-store"})

    return r
