# Chiffrage avec FDV – version web

Suite de `gen_sans_fdv_html` : la même application de matching (Importer → Valider → Nouveaux → Résultats),
puis la **Base FDV** en application : des étapes guidées avec formulaires, boutons et tableaux éditables, et les
indicateurs (prix de vente, dépenses, heures, effectif) qui se recalculent en direct. À la fin, un aperçu du fichier
Excel tel qu'il sera exporté, puis le téléchargement de l'Excel calculé et d'un PDF (FDV + Récapitulatif).

## Installation (une seule fois)

```
py -m pip install -r requirements.txt
```

**Microsoft Excel** doit être installé sur le poste : il calcule le fichier exporté et produit le PDF. Le serveur le
pilote sans fenêtre, dans une instance à part (vos classeurs ouverts ne sont pas touchés). Rien d'autre à installer.
Pour le PDF, Excel a besoin d'une imprimante par défaut (« Microsoft Print to PDF » suffit).

Les dossiers `gen_sans_fdv` et `gen_sans_fdv_html` doivent rester à côté de celui-ci : le moteur de matching,
les listes en cours (`gen_sans_fdv/sessions`) et la base (`gen_sans_fdv_html/gamme_v4.xlsx`) sont partagés.

## Démarrage

Depuis ce dossier :

```
py -m uvicorn backend.main:app --port 8001
```

Puis ouvrir **http://127.0.0.1:8001**. Pour arrêter : `Ctrl+C`. (L'outil sans FDV tourne sur le port 8000 :
les deux peuvent être lancés en même temps.)

## Parcours

1. **Matching** : comme dans l'outil sans FDV. « Continuer vers la FDV » est disponible à chaque étape :
   **le matching n'a pas besoin d'être fini**. Les lignes pas encore validées arrivent avec la décision « Non validé »
   et ne sont pas chiffrées.
2. **Base FDV**, en 8 étapes (menu de gauche ou barre d'étapes ; « Suivant » / « Précédent » en bas de page, et on
   peut aller directement à n'importe quelle étape) :

| Étape | Contenu |
|---|---|
| 1. Projet | Client, affaire, type de marché (mono / multi-site), contrat, bâtiment |
| 2. Périmètre technique | Niveaux 1 à 4, niveaux par lot (Auto / Oui / Non), **coefficients de maintenance** avec leur % recommandé, fréquences, demandes d'intervention |
| 3. Paramètres | Équipements spécifiques (une case à « Non » retire ces équipements du chiffrage), Soft FM (21 services, chacun avec son montant annuel), prise en charge (% du CA P2 avec la fourchette recommandée), co-traitance |
| 4. Équipements | Lignes du matching, avec recherche et filtres (chiffrées, à valider, exclues) |
| 5. Taux et marges | Fiche de vente : taux horaires, équipes, fournitures, matériel, sous-traitance, marges MCO / MB, part P5 |
| 6. Réglages | Hypothèses (prix des accords-cadres, ratios…), catalogue des Prestations, Matériel : tableaux éditables |
| 7. Récapitulatif | Organigramme prévisionnel, graphiques (ETP par rôle, heures par lot), **ce qui manque pour une FDV complète**, contrôles, détail des heures |
| 8. Aperçu et export | Aperçu du fichier Excel final (feuille par feuille), téléchargement de l'Excel et du PDF |

La colonne **En direct** (à droite) suit le prix de vente, les dépenses, les heures, l'effectif et les contrôles
à chaque saisie.

On peut revenir au matching à tout moment, valider d'autres lignes, puis cliquer **« Mettre à jour equipements »**.
Seules les colonnes d'import de `equipements` sont réécrites, et les autres saisies ne sont pas touchées.

## Suggestions d'après la liste du matching

Après « Continuer vers la FDV » ou « Mettre à jour equipements », l'outil propose ce que la liste permet de déduire.
**Rien n'est rempli sans votre accord** : « Appliquer » (annulable par Ctrl+Z), « Tout appliquer » ou « Ignorer ».

| Suggestion | Quand |
|---|---|
| Cocher **Piscine** / **Biomasse** | La liste contient des lignes PIS-… / BIO-… (sinon elles ne sont pas chiffrées) |
| Cocher **Industrie** | Des équipements de la liste sont de type « Industrie » dans la base |
| Cocher **Data center** | La typologie du bâtiment (étape Projet) est « Data center » (et inversement) |
| **Niveau 1 à 4** : Oui / Non | Des lignes ont des opérations de ce niveau mais il est à Non, ou aucune n'en a mais il est à Oui |

Les suggestions s'affichent sur l'étape Équipements (toutes), Paramètres et Périmètre technique (les leurs), et leur
nombre dans la colonne En direct. Une suggestion ignorée ne revient que si la liste change.

## Saisie

- Chaque champ écrit dans la même cellule du classeur que dans Excel. Les nombres s'écrivent à la française
  (`7,5`, `1 234,50`) ; un pourcentage s'écrit `12` ou `12 %`. Une valeur refusée est signalée et n'est pas gardée.
- Les **valeurs calculées** (totaux, heures, prix) s'affichent mais ne se modifient pas : ce sont les formules du modèle.
- **Coefficients de maintenance** : le % recommandé (valeur du modèle) est affiché sous chaque champ, avec
  « rétablir » si vous l'avez changé.
- **% du CA P2** : la fourchette affichée dépend du type de marché choisi à l'étape Projet : **mono-site 6 à 8 %,
  multi-site 8 à 10 %**. Une valeur hors fourchette est signalée.
- **Annuler / Rétablir** (Ctrl+Z / Ctrl+Y, ou les flèches en haut) : l'outil revient à l'étape de la saisie annulée.

Le calcul en direct est fait par le navigateur (HyperFormula). Le fichier exporté est recalculé par Excel ; la page
Aperçu et export compare les deux et signale toute cellule qui diffère (le fichier fait foi).

## Enregistrer un chiffrage

Les saisies sont enregistrées automatiquement sur le serveur (dossier `chiffrages/`). « Enregistrer » télécharge le
chiffrage en `.json` (saisies + lignes du matching) ; « Charger » le reprend dans un nouveau chiffrage, sans écraser
l'ancien. Un chiffrage = un fichier exporté `Base_FDV_<client>_<date>.xlsx`.

## Fichiers

| Fichier | Rôle |
|---|---|
| `template/Base_FDV_outil.xlsx` | Le modèle : feuilles, formules, styles, listes, prix et coefficients par défaut. Pour changer un calcul ou une valeur par défaut, modifier ce fichier puis redémarrer le serveur |
| `backend/classeur.py` | Lit le template (cellules, styles, fusions, listes, graphiques) et contrôle les saisies |
| `backend/fdv_calcul.py` | Écrit les saisies dans une copie du template, fait recalculer par Excel, crée le PDF et la vignette |
| `backend/excel_com.py` | Pilote Excel sans fenêtre (lancé dans un processus à part, arrêté s'il dépasse 3 minutes) |
| `backend/fdv_api.py` | Routes `/api/fdv/…` (chiffrages, saisies, mise à jour d'equipements, exports) |
| `frontend/fdv.html`, `js/app.js`, `css/app.css` | L'application : étapes, formulaires, tableaux, indicateurs en direct |
| `frontend/js/fdv.js`, `js/moteur.js`, `js/grille.js` | Saisie, enregistrement, annuler ; calcul en direct ; grille de l'aperçu final |

- **Coefficients de maintenance** (Périmètre technique) : chacun se saisit en % ou en heures / an (Info CDC D46:D49).
  En heures, l'outil en déduit le coefficient (Info CDC F46:F49 = heures / base ; base = préventif, Analyse D11, pour
  correctif et conduite ; préventif + correctif + conduite, Analyse D27, pour encadrement et GMAO). Les noms K_corr,
  K_cond, K_enc et K_gmao pointent sur ce coefficient retenu.
- **Grille agences** (feuille `Agences` du template, copie de « THO 2026 Gestion - pour FDV ») : une colonne par
  code agence (ligne 8), avec secteur (7), chef de département (9), MCO (10), FGx (11), IPD (12), taux par rôle
  (14 à 28), véhicules en €/h (30 à 32) et prime d'astreinte hebdomadaire (B33). Dans la FDV, le **code d'agence**
  (O3, étape Projet) remplit : chef de département (P3, et G79), secteur (Q3), MCO (B72), FGx (F73, part du prix de
  vente comme MCO et MB), IPD (E44) et tous les taux (J11:J27, E31:E43) selon le rôle écrit dans la colonne des
  libellés. « Sur MCO » : la case affiche « Sur MCO » (vide dans l'appli, avec la mention) et compte 0 €. « Manager de sites (auto) » = Manager de sites 1 si l'ETP du site (Analyse D8) > 4,
  sinon Manager de sites 2. Véhicules (FDV lignes 55 à 57) : €/h × heures (fonction : heures du RA ; VUL électrique :
  heures des techniciens si site itinérant). Astreinte (ligne 60) : prime × semaines (52 si des demandes d'astreinte
  sont prévues). Pour ajouter un code ou changer un taux : modifier la feuille Agences (colonnes jusqu'à Z).
- **Effectif** (Taux et marges, carte « Effectif ») : calculé d'après les heures (Analyse E5 techniciens, E7
  encadrement, arrondis à la personne supérieure). Un nombre saisi remplace le calcul (↺ pour y revenir) ; il pilote
  aussi le Matériel (véhicules, outillage, informatique).
- **Taux et marges** : les libellés (Chef de service, Responsable de site, Technicien 1…) se renomment. Les heures
  calculées (Responsable d'affaires, Responsable de site, Méthode, Technicien 1) peuvent être remplacées par un
  nombre ; le bouton ↺ à côté (ou une case vidée) revient au calcul. Les taux horaires viennent de la grille
  agences (voir ci-dessous) selon le rôle choisi dans la liste ; un taux saisi remplace la grille (↺ pour y revenir).

## Limites et points à savoir

- **500 lignes** au maximum par liste (limite des formules du template).
- **Industrie** et **Data center** à « Non » retirent les lignes dont le type dans la gamme est « Industrie » ou
  « Data center » (colonne `equipements!AB` « Type (base) », remplie par le matching). La gamme n'a encore aucun
  équipement de type « Data center ». Piscine et Biomasse restent repérés par le préfixe de l'ID (PIS-, BIO-).
- **Prise en charge** : le % du CA P2 (Paramètres B40) est une part du prix de vente, comme MCO et MB
  (FDV F72 et I72, prix = dépenses directes / (1 − MCO − MB − prise en charge)).
- **Soft FM** : le total des services cochés (Paramètres C38) va dans la FDV, ligne K68 (sous-traitance).
- **Co-traitance** et **Modification des gammes** (Paramètres B43, B46, B47) sont enregistrés mais ne changent
  aucun calcul : leur règle n'est pas définie.
- **Ce qui manque** (Récapitulatif, Aperçu et export, colonne En direct) : nom du client, date de remise, typologie,
  lignes non validées ou sans équipement, lignes comptées à 0 h, lignes sous-traitées sans prix, heures sans taux
  horaire, marges à 0, % de prise en charge, montants Soft FM, coefficients. L'export reste possible.
- HyperFormula 3.5 (licence GPLv3) : libre pour un usage interne ; une diffusion hors de l'entreprise demanderait
  de vérifier la licence.

## Tests

```
py -m unittest test_export test_moteur -v
```

`test_moteur` compare, cellule par cellule, le calcul du navigateur (Edge ou Chrome) et le même classeur recalculé
par Excel, sur un classeur vide et sur un chiffrage rempli de 500 lignes (environ 13 000 formules).
