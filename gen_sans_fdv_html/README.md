# Matching équipements – version web (HTML)

Même outil que l'application Streamlit de `gen_sans_fdv/`, avec une interface en HTML/CSS/JavaScript
servie par FastAPI. Le moteur, l'OCR, les calculs d'heures et l'écriture Excel ne sont pas recopiés :
le serveur importe directement `services.py` (et donc `engine.py`, `matchers.py`, `normalize.py`, `learn.py`,
`base_writer.py`, `client_reader.py`) depuis le dossier `gen_sans_fdv/`.

La base (`gamme_v4.xlsx`) est dans ce dossier (`gen_sans_fdv_html/`) : c'est la même base pour les deux interfaces.
Les listes en cours (`sessions/`) et les fichiers Excel produits (`exports/`) restent dans `gen_sans_fdv/`.

## Installation (une seule fois)

```
py -m pip install -r requirements.txt
```

## Démarrage

Depuis le dossier `gen_sans_fdv_html` :

```
py -m uvicorn backend.main:app
```

Puis ouvrir **http://127.0.0.1:8000** dans le navigateur. Pour arrêter : `Ctrl+C` dans la fenêtre du serveur.

Le dossier `gen_sans_fdv` doit rester à côté de `gen_sans_fdv_html` (même dossier parent).

## Les pages

| Page | Rôle |
|---|---|
| Accueil | Les 4 étapes et la liste en cours |
| 1. Importer | Déposer le fichier client, vérifier l'aperçu, choisir les colonnes, lancer le matching |
| 2. Valider | Accepter les lignes sûres, puis vérifier les autres une par une (touches 1, 2, 3, 4, 5, N) |
| 3. Nouveaux équipements | Créer les équipements absents de la base, ou compléter un équipement existant |
| 4. Résultats | Récapitulatif, téléchargement du fichier Excel, « Apprendre de cette liste » |

Votre nom et la liste en cours se choisissent dans la barre du haut ; ils sont gardés par le navigateur.

## Coefficients K (en %)

Les pages **Valider** et **Résultats** affichent les mêmes trois champs, saisis par l'équipe commerciale :

| Champ | Heures/an calculées |
|---|---|
| Pilotage / encadrement (%) | h/an pilotage/encadrement |
| Maîtrise de site (%) | h/an maîtrise de SI |
| Méthode (%) | h/an méthode |

- Un pourcentage s'écrit comme un nombre : **50** signifie 50 %. La virgule est acceptée (`12,5`).
- Chaque colonne vaut **heures/an total × K / 100**.
- Les valeurs sont **enregistrées automatiquement** dans la liste en cours (dans le fichier de session, **pas dans la base**). Les deux pages restent identiques.
- Vide = pas encore renseigné : les heures correspondantes valent 0 et un avertissement s'affiche.
- Refusés, avec un message explicite : texte non numérique, 0 ou négatif. Dans ce cas rien n'est enregistré, tant que la valeur n'est pas corrigée.
- Un changement se répercute aussitôt sur le tableau de la page Résultats.

## À savoir

- Ne travaillez pas sur la même liste en même temps dans Streamlit et dans cette version.
- Un fichier déposé sur la page Importer reste en mémoire du serveur jusqu'au lancement du matching :
  si le serveur a été redémarré entre-temps, déposez-le de nouveau.
- La documentation de l'API (pour un développeur) est sur http://127.0.0.1:8000/docs.
- **Export Excel** (`backend/export_excel.py`, pas `services.export_results`) : les coefficients K sont ceux
  saisis ici (session), jamais la feuille Parametres de la base. La feuille « Paramètres » du fichier contient les
  3 pourcentages (cellules bleues) ; les colonnes K sont des formules (= Heures/an total × pourcentage / 100) et
  une ligne « Total » fait les sommes : changer un pourcentage ou des heures dans Excel recalcule tout.
  Après une mise à jour du code, redémarrez le serveur (sinon l'ancien export reste actif).
  Tests : `py -m unittest test_export -v`.
- Les noms internes restent `K_pilotage`, `K_si`, `K_methode` (services.py) : le renommage de `K_si` en
  `K_maitrise_site` se fera avec la modification de services.py.
