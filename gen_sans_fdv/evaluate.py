"""Mesure la qualité du matching sur test_set.xlsx.

    python evaluate.py [test_set.xlsx] [--base gamme_v3.xlsx]

Teste plusieurs réglages (écart d'égalité x poids TF-IDF), affiche un tableau
comparatif, puis le détail et les erreurs pour le réglage par défaut d'engine.py.
"""
import argparse
import sys

import pandas as pd

from engine import AUTO, DEFAULT_BASE, ECART_EGALITE, NOUVEAU, POIDS_TFIDF, MatchingEngine

REGLAGES = [(ecart, poids) for poids in (0.3, 0.5) for ecart in (3, 5)]


def evaluate(engine, tests):
    n = len(tests)
    ok1 = ok3 = wrong_auto = 0
    errors = []
    by_decision = {}  # décision -> [nb, nb justes]
    for name, expected, how in tests:
        r = engine.match(name)
        ids = [c[0] for c in r["candidats"]]
        dec = r["decision"]
        if expected == NOUVEAU:
            good1 = good3 = dec == NOUVEAU
        else:
            good1 = bool(ids) and ids[0] == expected and dec != NOUVEAU
            good3 = expected in ids
        if dec == AUTO and not good1:
            wrong_auto += 1
        ok1 += good1
        ok3 += good3
        stats = by_decision.setdefault(dec, [0, 0])
        stats[0] += 1
        stats[1] += good1
        if not good1:
            errors.append((name, expected, r, how, good3))
    return {"n": n, "ok1": ok1, "ok3": ok3, "wrong_auto": wrong_auto,
            "by_decision": by_decision, "errors": errors}


def main(argv=None):
    p = argparse.ArgumentParser()
    p.add_argument("test_set", nargs="?", default="test_set.xlsx")
    p.add_argument("--base", default=str(DEFAULT_BASE))
    args = p.parse_args(argv)
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")

    df = pd.read_excel(args.test_set)
    how_col = df["Variante"] if "Variante" in df.columns else [""] * len(df)
    tests = [(n, str(e).strip(), h) for n, e, h in zip(df["Nom client"], df["ID attendu"], how_col)]
    # Les alias identiques (une fois normalisés) à un nom de test sont ignorés :
    # sinon un nom déjà appris par learn.py serait « trouvé » par cœur.
    # sans les exclusions apprises : on mesure la qualité du matching seul
    engine = MatchingEngine(args.base, exclude_aliases=[t[0] for t in tests], exclusions_path=None)

    print(f"Lignes testées : {len(tests)}")
    print(f"Alias ignorés car identiques à un nom de test : {engine.index.excluded_aliases}")
    print(f"Seuils utilisés : Auto >= {engine.seuil_auto}, À valider >= {engine.seuil_a_valider}\n")
    print("Réglage                    1re place    top 3    Auto (justes/total)   AUTO FAUX")
    results = {}
    for ecart, poids in REGLAGES:
        engine.ecart_egalite, engine.poids_tfidf = ecart, poids
        r = evaluate(engine, tests)
        results[(ecart, poids)] = r
        n = r["n"]
        auto_tot, auto_ok = r["by_decision"].get(AUTO, [0, 0])
        default = "  <- par défaut" if (ecart, poids) == (ECART_EGALITE, POIDS_TFIDF) else ""
        print(f"écart {ecart}, poids TF-IDF {poids}   {100 * r['ok1'] / n:5.1f} %   {100 * r['ok3'] / n:5.1f} %"
              f"       {auto_ok:3}/{auto_tot:<3}            {r['wrong_auto']:3}{default}")

    key = (ECART_EGALITE, POIDS_TFIDF)
    r = results.get(key) or evaluate(engine, tests)
    n = r["n"]
    print(f"\n=== Détail du réglage par défaut (écart {key[0]}, poids TF-IDF {key[1]}) ===")
    print(f"Correct en 1re place  : {r['ok1']}/{n} = {100 * r['ok1'] / n:.1f} %")
    print(f"Correct dans le top 3 : {r['ok3']}/{n} = {100 * r['ok3'] / n:.1f} %")
    print(f"Auto faux (mauvais ID décidé « Auto ») : {r['wrong_auto']}   (objectif : 0)")
    print("\nPar décision (justes en 1re place / total) :")
    for dec in ("Auto", "À valider", "Nouveau", "Vide"):
        if dec in r["by_decision"]:
            tot, good = r["by_decision"][dec]
            print(f"  {dec:10} {good:4}/{tot:<4} ({100 * good / tot:.0f} %)")

    print(f"\nErreurs en 1re place ({len(r['errors'])}) :")
    for name, expected, res, how, in_top3 in r["errors"]:
        top = " | ".join(f"{i} ({s})" for i, _, s in res["candidats"]) or "-"
        flag = "dans top3" if in_top3 else "ABSENT top3"
        auto = "  <<< AUTO FAUX" if res["decision"] == AUTO else ""
        print(f"- {name!r}  [{how}]")
        print(f"    attendu {expected}  ->  {res['decision']} : {top}   [{flag}]{auto}")


if __name__ == "__main__":
    sys.exit(main())
