# Correspondance des équipements

Application qui retrouve, pour chaque équipement d'une liste client, l'équipement correspondant
dans la base de gammes de maintenance (`gamme_v3.xlsx`).

## Installation (une seule fois)

Ouvrez un terminal dans ce dossier (dans VS Code : **Terminal → Nouveau terminal**) puis tapez :

```
py -m pip install -r requirements.txt
```

## Lancer l'application

```
py -m streamlit run app.py
```

L'application s'ouvre dans votre navigateur. Pour l'arrêter, revenez dans le terminal et tapez `Ctrl + C`.

## Utilisation

1. **Importer** : indiquez le nom du client et déposez son fichier (voir « Formats acceptés »).
   Vérifiez l'aperçu (équipements marqués 👉, quantités 🔢), puis cliquez sur **Lancer le matching**.
2. **Valider** : cliquez sur **Accepter les lignes sûres**, puis, pour chaque ligne restante :
   - **1**, **2**, **3** : choisir une des propositions ;
   - **Autre équipement** : chercher dans toute la base ;
   - **4 · Sous-traitance** : la ligne est sous-traitée. Choisissez quand même l'équipement
     (la 1re proposition est présélectionnée) ; ses heures seront à 0 et « Sous-traité = Oui » ;
   - **5 · Non pris en compte** : la ligne est exclue du chiffrage (heures à 0) ;
   - **N** : nouvel équipement à créer.
3. **Nouveaux équipements** : l'application vérifie d'abord si le libellé existe déjà dans la base.
   - **S'il existe** : « Ajouter des opérations à un équipement existant » est choisi et l'équipement
     présélectionné (ses opérations actuelles sont affichées). Seules les nouvelles opérations sont
     ajoutées à la feuille Gammes ; aucun libellé n'est créé. Une opération déjà présente au même
     niveau est refusée.
   - **Sinon** : « Créer un nouvel équipement » (libellé, lot, type, puis les opérations).

   Vous pouvez aussi choisir vous-même l'équipement de la base à compléter.
4. **Résultats** : téléchargez le fichier Excel final, puis cliquez sur **Apprendre de cette liste**.

## Formats acceptés

Le format est reconnu d'après le contenu du fichier.

| Fichier du client | Lecture |
|---|---|
| Excel `.xlsx` `.xlsm` `.xls` `.xlsb`, `.ods` | Feuille et colonnes détectées |
| `.csv` `.tsv` `.txt` | Séparateur `;`, tabulation, `,` ou `\|` détecté |
| Word `.docx` | Les tableaux ; sans tableau, une ligne par paragraphe |
| PDF avec texte | Les tableaux tracés ; sans tableau, une ligne par ligne de texte |
| PDF scanné (20 pages max.), photos `.jpg` `.png` `.tif` `.bmp` `.webp` | Reconnaissance de caractères (OCR), sur le poste |

**Relisez toujours l'aperçu**, surtout pour les PDF, scans et photos : une lettre ou un chiffre mal lu
est possible. Une liste d'une seule colonne sans titre reçoit le titre « Équipement » (les numéros
de ligne sont alors décalés de 1). Les formats non listés (`.doc`, `.msg`, page web…) sont refusés
avec un message : enregistrez-les d'abord en `.xlsx` ou `.docx`.

## Quantités

La colonne des quantités est détectée d'après son titre (« Qté », « Quantité », « Nb »…) et peut être
choisie à la main sur la page Importer. Les **heures par an sont multipliées par la quantité** ; les
temps unitaires restent ceux d'un seul équipement. Une quantité vide ou illisible compte pour 1 et
est signalée sur la page Résultats et dans la feuille « Avertissements ». Une quantité 0 donne 0 heure.
Les listes importées auparavant comptent 1 par ligne : réimportez-les pour avoir les quantités.

## Le fichier de résultats

Une ligne par ligne du fichier client :

| Colonne | Contenu |
|---|---|
| Nom équipement du client | Le nom tel qu'écrit par le client |
| ID / Équipement (base) | L'équipement retenu dans la base et son libellé standard |
| Niveaux de maintenance | Niveaux des opérations de l'équipement (ex. « N1, N2, N3 » ; thermographie = « THRM ») |
| Qté | Quantité retenue ; toutes les heures par an ci-dessous sont multipliées par elle |
| Heures/an total | Heures de maintenance préventive **internes** par an (hors opérations 100 % sous-traitées) |
| Heures/an par intervenant | Heures par an des opérations cochées pour cet intervenant. « Sous-traitant » est donné à titre d'information et peut inclure des heures hors total. Une opération cochée pour plusieurs intervenants compte pour chacun |
| Temps unitaire N0 (h) … N4 (h) | Somme de « Temps h » des opérations internes du niveau (une intervention de chaque) |
| Total h/an N0 … N4 | Heures internes par an du niveau (temps × passages par an) |
| Total h/an sans niveau | Heures internes par an des opérations sans niveau (thermographie), comprises dans Heures/an total |
| h/an pilotage/encadrement, maîtrise de SI, méthode | Heures/an total × K_pilotage, K_si, K_methode |
| Sous-traité | « Oui » si la ligne est sous-traitée (toutes ses heures sont alors à 0) |
| Décision | Auto (accepté), Validé à la main, Nouvel équipement…, **Non pris en compte** (heures à 0) |

**Coefficients K** : ils se règlent dans la feuille **Parametres** de la base (colonne Valeur).
L'application ajoute les lignes K_pilotage, K_si et K_methode si elles n'existent pas encore
(valeur vide = 0). Un coefficient vide ou illisible est signalé par un avertissement sur la page
Résultats et dans la feuille « Avertissements » du fichier exporté. Après avoir modifié une valeur
dans Excel, enregistrez et rechargez la page.

## Ce que l'application apprend

« Apprendre de cette liste » retient les noms validés (nouveaux alias dans la base), les
abréviations répétées et les seuils de confiance. Les noms marqués **Non pris en compte** sont
aussi retenus : la prochaine fois, ils seront proposés « À vérifier » avec le bouton **5** mis en
avant (jamais acceptés automatiquement). Si un tel nom est ensuite validé vers un équipement,
il n'est plus proposé comme « Non pris en compte ».

Chaque choix est enregistré tout de suite dans le dossier `sessions`. Vous pouvez fermer
l'application et reprendre plus tard : choisissez la liste dans le menu de gauche.

## Bon à savoir

- **Une seule personne à la fois** doit créer des équipements ou lancer l'apprentissage : la base
  est un fichier Excel. Si la base a changé entre-temps, l'application refuse d'écrire et vous
  demande de recharger la page.
- **Fermez `gamme_v3.xlsx` dans Excel** avant de créer un équipement, de lancer l'apprentissage,
  ou d'ouvrir la page Résultats pour la première fois (ajout des coefficients K).
- Avant chaque écriture, une **copie de sauvegarde** de la base est faite dans le dossier `sauvegardes`.
- Les heures affichées sont les **heures de maintenance préventive par an, quantités comprises**,
  calculées par l'application (temps × nombre de passages par an de la période particulière) à partir
  des valeurs saisies dans `Gammes` et `Frequences`, sans lire les colonnes calculées par Excel.
- Tests (heures, formats, quantités, ajout d'opérations) :
  `py -m unittest test_heures test_import test_operations -v`.

## Fichiers

| Fichier | Rôle |
|---|---|
| `app.py`, `pages/`, `ui.py` | L'interface (aucun calcul dedans) |
| `services.py` | Toutes les fonctions appelées par l'interface |
| `client_reader.py` | La lecture des fichiers clients (tous formats, OCR) |
| `engine.py`, `matchers.py`, `normalize.py` | Le moteur de correspondance |
| `learn.py` | L'apprentissage à partir des validations |
| `base_writer.py` | L'écriture dans la base sans abîmer ses listes déroulantes |
| `abbreviations.csv` | Abréviations saisies à la main (modifiable) |
| `abbreviations_learned.csv`, `exclusions_learned.csv`, `settings.json`, `historique.xlsx` | Ce qui a été appris (créés par l'apprentissage) |
| `sessions/`, `exports/`, `sauvegardes/` | Listes en cours, fichiers produits, copies de la base |
