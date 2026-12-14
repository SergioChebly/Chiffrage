# Chiffrage avec FDV – version web

Suite de `gen_sans_fdv_html` : d'abord le matching des équipements, puis la fiche de vente (FDV), dans la même
application. Elle produit le fichier Excel calculé et un PDF (FDV + Récapitulatif).

## Installation (une seule fois)

1. `py -m pip install -r requirements.txt`
2. Installer **LibreOffice** (libreoffice.org ou `winget install TheDocumentFoundation.LibreOffice`). Il calcule le
   fichier Excel et crée le PDF. S'il n'est pas dans `C:\Program Files\LibreOffice`, indiquer le chemin de
   `soffice.exe` dans la variable d'environnement `SOFFICE_PATH`.

Les dossiers `gen_sans_fdv` et `gen_sans_fdv_html` doivent rester à côté de celui-ci : le moteur, les listes en cours
(`gen_sans_fdv/sessions`) et la base (`gen_sans_fdv_html/gamme_v4.xlsx`) sont partagés avec l'outil sans FDV.

## Démarrage

Depuis le dossier `gen_avec_fdv_html` :

```
py -m uvicorn backend.main:app --port 8001
```

Puis ouvrir **http://127.0.0.1:8001**. Pour arrêter : `Ctrl+C`.

## Parcours

1. **Matching** : Importer → Valider → Nouveaux → Résultats, puis « Continuer vers la FDV ».
2. **Info CDC**, **Paramètres** : saisies. **equipements**, **Analyse** : lecture seule.
3. **FDV** : taux horaires, quantités, montants, marges. **Récapitulatif** : synthèse et graphiques.
4. **Config** : Hypotheses, Prestations, Materiel. Ces valeurs ne changent que le chiffrage en cours.

Les saisies sont enregistrées automatiquement. « Recalculer » met à jour les valeurs calculées (10 à 30 secondes) ; les
exports recalculent d'eux-mêmes si besoin. « Enregistrer le chiffrage » télécharge un fichier `.json` (saisies et lignes
du matching) ; « Charger un chiffrage » le reprend dans un nouveau chiffrage, sans écraser l'ancien.

## Fonctionnement

| Fichier | Rôle |
|---|---|
| `template/Base_FDV.xlsx` | Le modèle et toutes les formules. Pour changer un calcul ou un prix par défaut, modifier ce fichier puis redémarrer le serveur |
| `backend/fdv_schema.py` | Décrit les pages : cellules à saisir (valeurs) et calculées (formules), contrôle des saisies |
| `backend/fdv_calcul.py` | Écrit les saisies dans une copie du modèle, recalcule avec LibreOffice, lit les résultats, crée le PDF |
| `backend/fdv_api.py` | Routes `/api/fdv/…` |
| `frontend/js/fdv.js` | Affichage commun des pages FDV |
| `chiffrages/` | Chiffrages en cours (saisies, derniers résultats, copie de travail) |

- **Colonnes du matching** : l'export « Résultats » a 28 colonnes (4 coefficients), la feuille `equipements` en attend 27
  (3 anciens coefficients). Les valeurs sont donc rangées par titre de colonne. Les heures des 4 coefficients ne sont
  pas recopiées : la feuille Analyse les recalcule avec les % d'Info CDC (C46:C49).
- **500 lignes au maximum** par liste : c'est la limite des formules du modèle.
- Une formule sans référence (`=88`, `=1/8`) est une constante : elle se modifie comme une valeur.

Tests : `py -m unittest test_export test_fdv -v`
