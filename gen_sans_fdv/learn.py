"""Apprend des validations humaines faites dans un ou plusieurs resultat_matching.xlsx.

    python learn.py resultat_matching.xlsx [autre_resultat.xlsx ...] [--base gamme_v3.xlsx] [--dry-run]

a. ajoute les lignes validées à historique.xlsx (rien n'est jamais supprimé) ;
b. ajoute les noms clients confirmés à la feuille Alias de la base (copie datée avant) ;
c. apprend les abréviations répétées -> abbreviations_learned.csv ;
d. recalcule SEUIL_AUTO et SEUIL_A_VALIDER -> settings.json ;
e. retient les noms marqués « NON PRIS EN COMPTE » -> exclusions_learned.csv
   (le moteur les reproposera comme « Non pris en compte », en « À valider ») ;
f. affiche un résumé.
"""
import argparse
import csv
import json
import re
import sys
import warnings
from collections import defaultdict
from datetime import date, datetime
from pathlib import Path

import pandas as pd

from base_writer import KeepFormula, append_rows, backup_base
from engine import (DEFAULT_BASE, EXCLUSIONS_FILE, MOTIF_EXACT, MOTIF_TAILLE, NON_PRIS, NOUVEAU,
                    SETTINGS_FILE, load_base, load_exclusions, load_settings)
from normalize import ABBREVIATIONS_FILE, LEARNED_ABBREVIATIONS_FILE, load_abbreviations, normalize

HERE = Path(__file__).parent
HISTORY_FILE = HERE / "historique.xlsx"

MIN_OCCURRENCES_ABREV = 3   # une abréviation est apprise après 3 noms clients différents
MIN_HISTORIQUE = 30         # pas de recalcul des seuils avec moins de 30 lignes validées
SEUIL_AUTO_MIN = 85         # garde-fou : SEUIL_AUTO ne descend jamais plus bas
SEUIL_A_VALIDER_MIN = 50    # garde-fou : SEUIL_A_VALIDER ne descend jamais plus bas

HISTORY_COLUMNS = ["Date", "Fichier source", "Ligne", "Nom client", "ID validé", "Validé par",
                   "ID 1", "Score 1", "Score texte 1", "ID 2", "ID 3", "Décision proposée", "Motif"]
HISTORY_KEY = ["Fichier source", "Ligne", "Nom client", "ID validé"]


# ------------------------------------------------------------------ lecture des validations

def read_validated(files, valid_ids):
    """Lignes dont « ID validé » est rempli. Renvoie (DataFrame, liste d'avertissements)."""
    rows, warnings_ = [], []
    today = datetime.now().strftime("%Y-%m-%d %H:%M")
    for f in files:
        df = pd.read_excel(f, sheet_name="Matching")
        if "ID validé" not in df.columns:
            warnings_.append(f"{f} : pas de colonne « ID validé » (fichier produit par une ancienne version ?)")
            continue
        for _, r in df[df["ID validé"].notna()].iterrows():
            id_ok = str(r["ID validé"]).strip()
            if id_ok.lower() == "nouveau":
                id_ok = NOUVEAU
            elif id_ok.lower() == NON_PRIS.lower():
                id_ok = NON_PRIS
            elif id_ok not in valid_ids:
                warnings_.append(f"{Path(f).name} ligne {r.get('Ligne')} : ID validé « {id_ok} » inconnu, ignoré")
                continue
            if pd.isna(r.get("Nom client")) or not str(r["Nom client"]).strip():
                continue
            rows.append({
                "Date": today, "Fichier source": Path(f).name, "Ligne": r.get("Ligne"),
                "Nom client": str(r["Nom client"]).strip(), "ID validé": id_ok,
                "Validé par": r.get("Validé par") if pd.notna(r.get("Validé par")) else "",
                "ID 1": r.get("ID 1"), "Score 1": r.get("Score 1"), "Score texte 1": r.get("Score texte 1"),
                "ID 2": r.get("ID 2"), "ID 3": r.get("ID 3"), "Décision proposée": r.get("Décision"),
                "Motif": r.get("Motif") if pd.notna(r.get("Motif")) else "",
            })
    return pd.DataFrame(rows, columns=HISTORY_COLUMNS), warnings_


# ------------------------------------------------------------------ a. historique

def load_history():
    if HISTORY_FILE.exists():
        return pd.read_excel(HISTORY_FILE)
    return pd.DataFrame(columns=HISTORY_COLUMNS)


def merge_history(history, new):
    """Ajoute les nouvelles lignes ; une ligne déjà apprise (même fichier, ligne, nom, ID) n'est pas doublée."""
    def cell(v):  # 12 et 12.0 (relu depuis Excel) doivent donner la même clé
        return str(int(v)) if isinstance(v, float) and v.is_integer() else str(v).strip()

    def key(df):
        return df[HISTORY_KEY].apply(lambda row: "|".join(cell(v) for v in row), axis=1)
    if new.empty:
        return history, new
    fresh = new[~key(new).isin(set(key(history)))] if len(history) else new
    fresh = fresh.drop_duplicates(subset=HISTORY_KEY)
    merged = pd.concat([history, fresh], ignore_index=True) if len(history) else fresh.copy()
    return merged, fresh


# ------------------------------------------------------------------ b. alias dans la base

def plan_aliases(fresh, labels, existing_aliases, abbrevs):
    """Noms confirmés à ajouter en alias, sans doublon ni conflit."""
    known = defaultdict(set)  # nom normalisé -> IDs (libellés + alias existants)
    for eq_id, label in labels.items():
        known[normalize(label, abbrevs)].add(eq_id)
    for eq_id, name in zip(existing_aliases["ID equipement"], existing_aliases["Nom client"]):
        known[normalize(name, abbrevs)].add(str(eq_id).strip())

    confirmed = fresh[~fresh["ID validé"].isin([NOUVEAU, NON_PRIS])]
    batch = defaultdict(set)
    for _, r in confirmed.iterrows():
        batch[normalize(r["Nom client"], abbrevs)].add(r["ID validé"])

    to_add, conflicts, seen = [], [], set()
    for _, r in confirmed.iterrows():
        norm = normalize(r["Nom client"], abbrevs)
        if not norm or norm in seen:
            continue
        seen.add(norm)
        if len(batch[norm]) > 1:
            conflicts.append(f"« {r['Nom client']} » validé avec plusieurs IDs : {', '.join(sorted(batch[norm]))}")
        elif known.get(norm) and r["ID validé"] in known[norm]:
            continue  # déjà connu pour cet ID
        elif known.get(norm):
            conflicts.append(f"« {r['Nom client']} » -> {r['ID validé']}, mais ce nom désigne déjà "
                             f"{', '.join(sorted(known[norm]))} dans la base")
        else:
            to_add.append(r)
    return to_add, conflicts


def append_aliases(base_path, new_rows):
    """Ajoute des lignes au tableau T_Alias (via base_writer : la base n'est pas abîmée)."""
    rows = [{"ID alias": a["id_alias"], "ID equipement": a["id_eq"], "Libelle equipement": KeepFormula(a["libelle"]),
             "Nom client": a["nom"], "Source": a["source"], "Date": a["date"], "Valide par": a["valide_par"]}
            for a in new_rows]
    append_rows(base_path, {"Alias": rows})


def next_alias_number(base_path):
    with warnings.catch_warnings():
        warnings.simplefilter("ignore", UserWarning)
        ids = pd.read_excel(base_path, sheet_name="Alias", usecols=["ID alias"])["ID alias"].dropna().astype(str)
    nums = [int(m.group(1)) for m in ids.map(lambda x: re.match(r"AL-(\d+)$", x)) if m]
    return max(nums, default=0) + 1


# ------------------------------------------------------------------ c. abréviations

def learn_abbreviations(history, labels):
    """Mot client court absent de la base, qui correspond au même développement dans >= 3 noms différents.

    Deux formes reconnues, comparées au libellé validé :
      - sigle  : 'cta'  <-> 'centrale traitement air' (initiales de mots consécutifs)
      - troncature : 'elec' <-> 'electrique' (début d'un mot du libellé)
    """
    manual = load_abbreviations(ABBREVIATIONS_FILE)  # sans les apprises : le fichier est recalculé en entier
    norm_labels = {i: normalize(l, manual).split() for i, l in labels.items()}
    vocab = {w for toks in norm_labels.values() for w in toks}
    counts = defaultdict(lambda: defaultdict(set))  # mot -> développement -> {noms normalisés}

    confirmed = history[history["ID validé"].isin(labels.keys())]
    for name, eq_id in zip(confirmed["Nom client"], confirmed["ID validé"]):
        client = normalize(name, manual)
        label = norm_labels[eq_id]
        for w in set(client.split()) - set(label):
            if not w.isalpha() or not 2 <= len(w) <= 5 or w in vocab or w in manual:
                continue
            expansion = None
            for start in range(len(label) - len(w) + 1):
                seq = label[start:start + len(w)]
                if "".join(t[0] for t in seq) == w:
                    expansion = " ".join(seq)
                    break
            if expansion is None and len(w) >= 3:
                expansion = next((t for t in label if t.startswith(w) and len(t) >= len(w) + 2), None)
            if expansion:
                counts[w][expansion].add(client)

    learned = {}
    for w, exps in counts.items():
        ranked = sorted(exps.items(), key=lambda kv: len(kv[1]), reverse=True)
        best, n = ranked[0][0], len(ranked[0][1])
        second = len(ranked[1][1]) if len(ranked) > 1 else 0
        if n >= MIN_OCCURRENCES_ABREV and n > second:
            learned[w] = (best, n)
    return learned


def write_learned_abbreviations(learned):
    with open(LEARNED_ABBREVIATIONS_FILE, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f, delimiter=";")
        w.writerow(["abrev", "developpe", "occurrences"])
        for abrev, (exp, n) in sorted(learned.items()):
            w.writerow([abrev, exp, n])


def read_learned_abbreviations():
    if not LEARNED_ABBREVIATIONS_FILE.exists():
        return set()
    with open(LEARNED_ABBREVIATIONS_FILE, encoding="utf-8-sig", newline="") as f:
        return {row["abrev"] for row in csv.DictReader(f, delimiter=";")}


# ------------------------------------------------------------------ d. seuils

def compute_thresholds(history):
    """SEUIL_AUTO : le plus bas (>= SEUIL_AUTO_MIN) sans aucun « Auto » faux dans l'historique.
    SEUIL_A_VALIDER : le plus bas score où la bonne réponse était encore dans le top 3
    (aucune bonne proposition n'aurait été classée « Nouveau »).
    """
    h = history[history["ID validé"] != NON_PRIS].copy()  # une exclusion ne dit rien sur le matching
    h["Score 1"] = pd.to_numeric(h["Score 1"], errors="coerce")
    h["Score texte 1"] = pd.to_numeric(h["Score texte 1"], errors="coerce")
    h = h.dropna(subset=["Score 1"])
    info = {"lignes": len(h)}
    if len(h) < MIN_HISTORIQUE:
        info["raison"] = f"moins de {MIN_HISTORIQUE} lignes validées avec score : seuils inchangés"
        return None, None, info

    motif = h["Motif"].fillna("").astype(str)
    exact = motif.str.startswith(MOTIF_EXACT)
    other_reasons = motif.map(lambda m: any(p and not p.startswith(MOTIF_TAILLE) and not p.startswith(MOTIF_EXACT)
                                            for p in (x.strip() for x in m.split(";"))))
    correct = h["ID validé"].astype(str) == h["ID 1"].astype(str)
    text_score = h["Score texte 1"].fillna(h["Score 1"])

    info["auto_faux_exacts"] = int((exact & ~correct).sum())  # alias faux : ne dépend pas du seuil
    seuil_auto = None
    for t in range(SEUIL_AUTO_MIN, 101):
        would_be_auto = ~exact & ~other_reasons & (h["Score 1"] >= t) & (text_score >= t)
        if not (would_be_auto & ~correct).any():
            seuil_auto = t
            break
    if seuil_auto is None:
        seuil_auto = 100
        info["alerte"] = "des erreurs ont un score de 100 : le seuil seul ne peut pas les éviter"

    right_in_top3 = (h["ID validé"] != NOUVEAU) & (
        (h["ID validé"] == h["ID 1"]) | (h["ID validé"] == h["ID 2"]) | (h["ID validé"] == h["ID 3"]))
    if right_in_top3.any():
        seuil_a_valider = int(h.loc[right_in_top3, "Score 1"].min())
        seuil_a_valider = max(SEUIL_A_VALIDER_MIN, min(seuil_a_valider, seuil_auto - 1))
    else:
        seuil_a_valider = None
    return seuil_auto, seuil_a_valider, info


# ------------------------------------------------------------------ e. noms « non pris en compte »

def learn_exclusions(history, abbrevs):
    """Noms dont la DERNIÈRE décision humaine est « NON PRIS EN COMPTE ».

    Renvoie {nom normalisé: (nom client tel que saisi, nombre d'exclusions, date de la dernière)}.
    Un nom exclu puis validé vers un équipement plus tard n'est plus retenu.
    """
    last, n_excl = {}, defaultdict(int)
    for _, r in history.iterrows():  # l'historique est dans l'ordre d'apprentissage
        norm = normalize(str(r["Nom client"]), abbrevs)
        if not norm:
            continue
        last[norm] = r
        if r["ID validé"] == NON_PRIS:
            n_excl[norm] += 1
    return {norm: (str(r["Nom client"]).strip(), n_excl[norm], str(r["Date"])[:10])
            for norm, r in last.items() if r["ID validé"] == NON_PRIS}


def write_exclusions(exclusions):
    with open(EXCLUSIONS_FILE, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f, delimiter=";")
        w.writerow(["nom", "nb_exclusions", "derniere_exclusion"])
        for name, n, day in sorted(exclusions.values(), key=lambda x: x[0].lower()):
            w.writerow([name, n, day])


# ------------------------------------------------------------------ programme

class LearningError(Exception):
    """Erreur à afficher telle quelle à l'utilisateur (fichier ouvert dans Excel, etc.)."""


def learn_from_files(files, base=DEFAULT_BASE, dry_run=False) -> dict:
    """Fait les étapes a à d et renvoie le résumé (e) sous forme de dictionnaire."""
    base = Path(base)
    equipements, aliases = load_base(base)
    labels = {str(i).strip(): str(l).strip() for i, l in zip(equipements["ID"], equipements["Libelle standard"])}
    abbrevs = load_abbreviations()

    new, warns = read_validated(files, set(labels))
    history, fresh = merge_history(load_history(), new)

    # b. alias
    to_add, conflicts = plan_aliases(fresh, labels, aliases, abbrevs)
    alias_rows = []
    if to_add:
        n0 = next_alias_number(base)
        for k, r in enumerate(to_add):
            alias_rows.append({"id_alias": f"AL-{n0 + k:05d}", "id_eq": r["ID validé"],
                               "libelle": labels[r["ID validé"]], "nom": r["Nom client"],
                               "source": r["Fichier source"], "date": date.today(),
                               "valide_par": r["Validé par"] or "learn.py"})

    # c. abréviations (sur tout l'historique)
    before = read_learned_abbreviations()
    learned = learn_abbreviations(history, labels)
    new_abbrevs = sorted(set(learned) - before)

    # d. seuils (sur tout l'historique)
    old = load_settings()
    seuil_auto, seuil_av, info = compute_thresholds(history)
    new_settings = None
    if seuil_auto is not None:
        new_settings = {"SEUIL_AUTO": seuil_auto, "SEUIL_A_VALIDER": seuil_av or old["SEUIL_A_VALIDER"]}

    # e. exclusions (sur tout l'historique)
    excl_before = {normalize(n, abbrevs) for n in load_exclusions()}
    exclusions = learn_exclusions(history, abbrevs)
    new_exclusions = sorted(v[0] for k, v in exclusions.items() if k not in excl_before)

    # ---------------- écritures. Ordre : alias d'abord, historique ensuite. Si l'écriture des alias
    # échoue, l'historique n'est pas écrit : au prochain essai, les lignes seront encore « nouvelles ».
    backup = None
    if not dry_run:
        if HISTORY_FILE.exists():
            try:
                with open(HISTORY_FILE, "r+b"):
                    pass
            except PermissionError:
                raise LearningError(f"Impossible d'écrire {HISTORY_FILE.name} : fermez-le dans Excel. "
                                    "Rien n'a été modifié.")
        if alias_rows:
            backup = backup_base(base)
            try:
                append_aliases(base, alias_rows)
            except PermissionError as e:
                raise LearningError(f"{e} Rien n'a été appris.")
        try:
            history.to_excel(HISTORY_FILE, index=False)
        except PermissionError:
            raise LearningError(f"Impossible d'écrire {HISTORY_FILE.name} : fermez-le dans Excel puis relancez "
                                "(les alias déjà ajoutés ne seront pas doublés).")
        write_learned_abbreviations(learned)
        write_exclusions(exclusions)
        if new_settings:
            settings = dict(new_settings, calcule_le=datetime.now().strftime("%Y-%m-%d %H:%M"),
                            lignes_historique=info["lignes"])
            SETTINGS_FILE.write_text(json.dumps(settings, indent=2, ensure_ascii=False), encoding="utf-8")

    return {
        "simulation": dry_run,
        "avertissements": warns,
        "lignes_lues": len(new),
        "lignes_apprises": len(fresh),
        "historique_total": len(history),
        "nouveaux_alias": [(a["nom"], a["id_eq"], a["libelle"]) for a in alias_rows],
        "sauvegarde": str(backup) if backup else None,
        "conflits": conflicts,
        "abreviations_total": len(learned),
        "nouvelles_abreviations": [(a, learned[a][0], learned[a][1]) for a in new_abbrevs],
        "seuils_avant": {"SEUIL_AUTO": old["SEUIL_AUTO"], "SEUIL_A_VALIDER": old["SEUIL_A_VALIDER"]},
        "seuils_apres": new_settings,
        "seuils_raison": info.get("raison"),
        "lignes_seuils": info["lignes"],
        "auto_faux_exacts": info.get("auto_faux_exacts", 0),
        "alerte": info.get("alerte"),
        "exclusions_total": len(exclusions),
        "nouvelles_exclusions": new_exclusions,
    }


def main(argv=None):
    p = argparse.ArgumentParser(description="Apprend des validations faites dans resultat_matching.xlsx.")
    p.add_argument("fichiers", nargs="+", help="Un ou plusieurs resultat_matching.xlsx validés")
    p.add_argument("--base", default=str(DEFAULT_BASE))
    p.add_argument("--dry-run", action="store_true", help="Affiche ce qui serait fait, sans rien écrire")
    args = p.parse_args(argv)
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    try:
        s = learn_from_files(args.fichiers, args.base, args.dry_run)
    except LearningError as e:
        raise SystemExit(str(e))

    print("=== learn.py" + (" (simulation, rien n'est écrit)" if s["simulation"] else "") + " ===")
    for w in s["avertissements"]:
        print("  ! " + w)
    print(f"Lignes validées lues        : {s['lignes_lues']}")
    print(f"Lignes apprises (nouvelles) : {s['lignes_apprises']}   (historique total : {s['historique_total']})")
    print(f"Nouveaux alias              : {len(s['nouveaux_alias'])}"
          + (f"   (sauvegarde de la base : {s['sauvegarde']})" if s["sauvegarde"] else ""))
    for c in s["conflits"]:
        print("  ! conflit, alias non ajouté : " + c)
    new_ab = s["nouvelles_abreviations"]
    print(f"Abréviations apprises       : {s['abreviations_total']} au total, {len(new_ab)} nouvelles"
          + (" : " + ", ".join(f"{a} = {d} ({n}x)" for a, d, n in new_ab) if new_ab else ""))
    before, after = s["seuils_avant"], s["seuils_apres"]
    if after is None:
        print(f"Seuils                      : inchangés ({s['seuils_raison'] or ''})")
    else:
        print(f"Seuils (sur {s['lignes_seuils']} lignes)      : SEUIL_AUTO {before['SEUIL_AUTO']} -> "
              f"{after['SEUIL_AUTO']}, SEUIL_A_VALIDER {before['SEUIL_A_VALIDER']} -> {after['SEUIL_A_VALIDER']}")
    if s["auto_faux_exacts"]:
        print(f"  ! {s['auto_faux_exacts']} « Auto » faux venant d'un alias ou libellé identique : "
              "vérifiez la feuille Alias")
    if s["alerte"]:
        print("  ! " + s["alerte"])
    new_ex = s["nouvelles_exclusions"]
    print(f"Noms « non pris en compte »  : {s['exclusions_total']} au total, {len(new_ex)} nouveaux"
          + (" : " + ", ".join(new_ex) if new_ex else ""))


if __name__ == "__main__":
    sys.exit(main())

