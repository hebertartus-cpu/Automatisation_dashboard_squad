# Automatisation des tableaux de bord de suivi des risques (Excel)

Application Python avec interface graphique, développée lors d'un stage de 2ᵉ année de BUT Informatique (20 avril – 26 juin 2026) chez **Crédit Agricole Technologies & Services (CATS)**, au sein de la Direction Risques et Cybersécurité (site de Nantes).

Elle automatise la création et la mise à jour mensuelle des tableaux de bord Excel utilisés pour le suivi des risques des squads et des tribus de CATS.

> ## ⚠️ Avertissement important : données non incluses
>
> Cette application a été conçue pour traiter des **fichiers spécifiques contenant des informations sensibles et stratégiques** sur les produits et solutions développés par Crédit Agricole Technologies & Services (inventaire des solutions, résultats de tests d'intrusion, niveaux de risque).
>
> **Aucun fichier de données n'est fourni dans ce dépôt**, ni les fichiers sources, ni les tableaux de bord, ni les modèles. Le code seul est publié.
>
> Le programme ne peut donc **pas être exécuté tel quel** : il attend des fichiers dont la structure (noms de feuilles, colonnes, formules) est propre à l'environnement CATS. Ce dépôt est destiné à **présenter le travail réalisé** (architecture, choix techniques, code), et non à être réutilisé directement.

---

## Sommaire

1. [Contexte et problème](#contexte-et-problème)
2. [Fonctionnalités](#fonctionnalités)
3. [Architecture](#architecture)
4. [Comment ça fonctionne](#comment-ça-fonctionne)
5. [Technologies utilisées](#technologies-utilisées)
6. [Prérequis](#prérequis)
7. [Utilisation](#utilisation)
8. [Déploiement](#déploiement)
9. [Limites connues et pistes d'amélioration](#limites-connues-et-pistes-damélioration)
10. [Auteur](#auteur)

---

## Contexte et problème

Chaque mois, l'équipe du Centre de Compétences Maîtrise des Risques Produits mettait à jour **à la main** un classeur Excel de suivi regroupant les produits et solutions de CATS. Le classeur repose sur trois feuilles de données principales, que les autres feuilles (une par squad) exploitent via des formules et des tableaux croisés dynamiques :

| Feuille | Contenu |
|---------|---------|
| `MAPS` | Recensement de tous les produits et de leurs solutions associées (feuille centrale) |
| `TI` | Résultats des tests d'intrusion réalisés sur les solutions |
| `RisqueScore` | Niveau de risque de chaque solution, noté de A (le plus sécurisé) à E |

Cette mise à jour manuelle posait plusieurs problèmes :

- **Temps** : tâche longue, répétitive, à refaire chaque mois.
- **Intégrité des données** : une erreur de manipulation pouvait casser les liens entre feuilles et corrompre le classeur.
- **Dépendance** : une seule personne maîtrisait le fichier.
- **Lisibilité** : des milliers de lignes, peu pratiques à analyser visuellement.

L'objectif était donc d'automatiser cette mise à jour, puis de **généraliser l'outil** pour que d'autres tribus puissent générer leurs propres tableaux de bord.

## Fonctionnalités

- **Mise à jour d'un tableau de bord existant** : intégration des trois nouveaux fichiers sources (`MAPS`, `TI`, `RisqueScore`) en conservant intactes les formules, les liens entre feuilles et les tableaux croisés dynamiques.
- **Création d'un nouveau tableau de bord** pour une tribu donnée, à partir d'un modèle et des trois fichiers sources, avec une feuille par squad, alimentée et mise en forme automatiquement.
- **Interface graphique** simple, utilisable sans compétences techniques : accueil, création, mise à jour, chargement, résultat.
- **Gestion des tribus et des squads** depuis l'interface (ajout / suppression), sans toucher au code, grâce à un fichier de configuration `tribes.json`.
- **Mise en forme conditionnelle** du score de risque (code couleur selon la note A à E).
- **Exécutable Windows autonome** (PyInstaller) pour un déploiement sans installation de Python.

## Architecture

L'application sépare strictement l'interface de la logique de traitement :

```
┌───────────────────────────────────────────┐
│  app.py  (interface CustomTkinter)         │
│  Aucune logique métier, orchestration seule│
└───────────────┬───────────────────────────┘
                │ subprocess + argparse
      ┌─────────┴──────────┐
      ▼                    ▼
┌─────────────┐     ┌─────────────┐
│  test2.py   │     │  test.py    │
│ Actualisation│     │  Création   │
│ du tableau  │     │ du tableau  │
└─────────────┘     └─────────────┘

tribes.json : liste des tribus et squads (modifiable depuis l'interface)
```

| Fichier | Rôle |
|---------|------|
| `app.py` | Interface graphique. Lance les scripts comme processus fils et affiche leur résultat. |
| `test2.py` | Script d'**actualisation** d'un tableau de bord existant. |
| `test.py` | Script de **création** d'un tableau de bord à partir d'un modèle. |
| `tribes.json` | Base des tribus et squads, utilisée pour alimenter les écrans de sélection. |

Ce découpage a plusieurs avantages : chaque script peut évoluer ou être remplacé indépendamment de l'interface, les scripts se testent en ligne de commande, et le lancement en processus fils isole leurs dépendances, ce qui rend possible le packaging avec PyInstaller.

### Communication entre l'interface et les scripts

Les paramètres sont transmis avec `argparse` :

- **Actualisation** (`test2.py`) : `--main` (tableau de bord), `--maps`, `--risque`, `--ti` (fichiers sources) et `--squads` (liste des squads sérialisée en JSON, relue avec `json.loads`).
- **Création** (`test.py`) : fonctionnement en **deux étapes** (`--step1`, puis `--step2` avec `--file`), expliqué ci-dessous. Le script renvoie le chemin du fichier généré sur la sortie standard sous la forme `OUTPUT:<chemin>`, que l'interface récupère et analyse.

## Comment ça fonctionne

### Script d'actualisation

1. **Import des nouvelles données** dans des feuilles temporaires suffixées `copy`, afin de ne jamais écraser directement les feuilles originales (ce qui romprait les liens). L'écriture dans Excel se fait par plages entières via COM, avec un mécanisme de repli progressif en cas d'erreur : écriture en bloc, puis ligne par ligne, puis cellule par cellule.
2. **Collage dans les feuilles de destination** (`MAPS`, `TI`, `RisqueScore`) avec `PasteSpecial` en mode valeurs uniquement. Les noms de feuilles restent inchangés, car des formules s'y réfèrent. Une fonction de collage dédiée par feuille tient compte de leurs structures différentes (par exemple, les colonnes A et B de `MAPS` contiennent des formules à préserver). Les formules sont ensuite re-propagées avec `AutoFill`.
3. **Mise à jour des feuilles de squad** : chaque feuille est vidée puis remplie à nouveau à partir de `MAPS` (les solutions « décommissionnées » sont exclues), puis les formules de référence (`VLOOKUP` vers `MAPS`, `RisqueScore` et `TI`) sont propagées. Ce choix évite une mise à jour différentielle, bien plus complexe.
4. **Mise en forme et finalisation** : le classeur est ouvert deux fois avec `openpyxl` (une fois en `data_only=True` pour lire les valeurs calculées, une fois en mode normal pour écrire les styles sans altérer les formules). Les feuilles `copy` sont ensuite supprimées et le classeur est sauvegardé.

### Script de création

Dans l'environnement CATS, tout nouveau fichier doit recevoir une **étiquette de confidentialité** (Public, Usage interne, Confidentiel, Hautement confidentiel) avant de pouvoir être modifié. Cette étape ne peut être réalisée que manuellement par l'utilisateur, ce qui empêche une exécution continue. Le script est donc découpé en deux phases :

- **Phase 1 (`--step1`)** : création du classeur, reproduction fidèle de la mise en forme du modèle dans chaque feuille de squad (via `win32com`), initialisation des feuilles de données et insertion des fichiers sources dans des feuilles `copy`. Le chemin du fichier est renvoyé à l'utilisateur.
- **Intervention manuelle** : l'utilisateur applique l'étiquette de confidentialité dans Excel, puis redépose le fichier dans l'interface.
- **Phase 2 (`--step2 --file`)** : remplissage des données (une seule fonction de collage pour les trois feuilles, puisque le fichier est neuf), remplissage des feuilles de squad, mise en forme et nettoyage, en réutilisant les mêmes fonctions que le script d'actualisation pour garantir un comportement cohérent.

### Interface

Développée avec **CustomTkinter**, elle comporte cinq écrans : accueil, création, mise à jour, chargement et résultat (les deux derniers étant partagés par les deux flux). Les tribus et squads proposées proviennent de `tribes.json`, modifiable directement depuis l'interface.

## Technologies utilisées

| Technologie | Usage |
|-------------|-------|
| **Python** | Langage principal |
| **pywin32** (`win32com`) | Pilotage d'Excel via l'API COM : copie fidèle de feuilles (images, mises en forme), collage, `AutoFill` |
| **openpyxl** | Lecture légère des `.xlsx`, application des styles |
| **pandas** | Traitement en mémoire des données tabulaires (DataFrames) |
| **CustomTkinter** | Interface graphique |
| **argparse / subprocess / json** | Communication entre l'interface et les scripts, configuration |
| **PyInstaller** | Packaging en exécutable Windows autonome |

`openpyxl` et `win32com` sont utilisés de manière complémentaire : `openpyxl` est rapide mais ne préserve pas les éléments visuels d'un classeur, alors que `win32com` garantit une copie fidèle.

## Prérequis

> Ces prérequis sont donnés à titre indicatif. Sans les fichiers de données propres à CATS, le programme ne produira pas de résultat exploitable (voir l'avertissement en tête de document).

- **Windows** (obligatoire : `win32com` repose sur l'API COM de Windows)
- **Microsoft Excel installé** (piloté directement par le programme)
- **Python 3** avec des bibliothèques spécifiques, notamment :

```bash
pip install pywin32 openpyxl pandas customtkinter pyinstaller
```

Une installation de `pywin32` est indispensable : elle fournit le module `win32com`, qui n'existe pas sur Linux ni sur macOS.

## Utilisation

Le mode d'emploi ci-dessous décrit le fonctionnement prévu dans l'environnement d'origine.

1. Lancer l'application (`python app.py` ou l'exécutable).
2. Depuis l'accueil, choisir **Création de tableaux** ou **Mise à jour d'un tableau**.
3. **Création** : sélectionner la tribu, vérifier ses squads, déposer les trois fichiers (`MAPS`, `RisqueScore`, `TI`), puis lancer la création. Une fois l'étape 1 terminée, ouvrir le fichier généré, appliquer l'étiquette de confidentialité, puis le redéposer dans l'interface pour lancer l'étape 2.
4. **Mise à jour** : déposer le tableau de bord existant et les trois nouveaux fichiers sources, puis lancer la mise à jour.
5. Récupérer le fichier généré, enregistré au même emplacement que le fichier d'origine.

## Déploiement

L'application a été packagée en exécutable Windows autonome avec **PyInstaller**, ce qui répond aux contraintes de l'environnement de l'entreprise (postes restreints, pas d'installation de Python possible). L'interface lance les scripts comme processus fils, ce qui est compatible avec ce mode de packaging.

## Limites connues et pistes d'amélioration

**Non abouti :**

- **Import des dates** : certaines colonnes de dates s'affichent encore incorrectement après transfert vers Excel, malgré le formatage explicite appliqué. Cela vient de la confusion entre trois représentations (type `datetime` de Python, numéro de série interne d'Excel, format d'affichage de la cellule). Piste : détecter systématiquement les colonnes de dates dès la lecture des DataFrames et imposer une conversion explicite avant tout transfert.
- **Intégration MicroStrategy** : prévue comme dernière étape pour visualiser les données (Excel étant peu adapté à des milliers de lignes), elle n'a pas pu être réalisée dans le temps imparti. La structure des fichiers générés est néanmoins compatible avec une intégration future.

**Pistes d'amélioration :**

- Ajouter des **tests unitaires automatisés** (absents de la version actuelle).
- Évoluer vers une **solution centralisée** hébergée sur un serveur interne, pour supprimer le besoin d'un exécutable local et faciliter les mises à jour.
- S'intégrer davantage aux outils internes (GitLab, gestion documentaire).

**Difficultés rencontrées :** mise en place d'un environnement Python dans un poste restreint (interpréteur local, proxy interne), comportements non documentés d'Excel via COM (par exemple la troncature silencieuse des noms de feuilles à 31 caractères), constitution manuelle de `tribes.json` faute de base existante.

## Auteur

**Artus Hébert**, étudiant en BUT Informatique, IUT de Nantes.

Stage réalisé chez Crédit Agricole Technologies & Services (Nantes), du 20 avril au 26 juin 2026.

- Tuteur universitaire : Guillaume Raoul
- Maître de stage : Vincent Royer