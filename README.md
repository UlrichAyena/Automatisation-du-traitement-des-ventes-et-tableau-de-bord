# Automatisation du traitement des ventes

Projet en deux temps : un script **Python** consolide et nettoie les fichiers de ventes mensuels, puis un **tableau de bord HTML** interactif permet d'importer le rapport final et de l'explorer visuellement, sans serveur ni installation.

> Les données de ce dépôt sont **simulées** (générées pour la démonstration). Elles ne correspondent à aucun client réel.

## Sommaire

1. [Objectif](#objectif)
2. [Structure du projet](#structure-du-projet)
3. [Format des données](#format-des-données)
4. [Partie 1 : le script Python](#partie-1--le-script-python)
5. [Partie 2 : le tableau de bord HTML](#partie-2--le-tableau-de-bord-html)
6. [Utilisation pas à pas](#utilisation-pas-à-pas)
7. [Technologies](#technologies)

## Objectif

Les ventes arrivent sous la forme d'un fichier Excel par mois (`ventes_janvier.xlsx`, `ventes_fevrier.xlsx`, etc.). Le projet remplace la consolidation manuelle par un traitement reproductible :

- regrouper tous les fichiers mensuels en un seul jeu de données ;
- nettoyer les données (dates invalides, doublons, montants manquants) ;
- calculer les indicateurs clés par mois ;
- produire un rapport Excel unique, `rapport_final.xlsx` ;
- analyser ce rapport dans un tableau de bord interactif.

## Structure du projet

```
automatisation-ventes-python/
├── README.md
├── requirements.txt       # Dépendances Python
├── script.py              # Traitement des données
├── ventes/                # Dossier contenant les fichiers mensuels
│   ├── ventes_janvier.xlsx
│   ├── ventes_fevrier.xlsx
│   ├── ventes_mars.xlsx
│   └── ventes_avril.xlsx
├── rapport_final.xlsx     # Généré par le script
├── dashboard-excel.html   # Tableau de bord (import de rapport_final.xlsx)
└── docs/                  # Captures d'écran affichées dans ce README
    ├── Figure1.png
    ├── Figure2.png
    ├── Figure3.png
    ├── Figure4.png
    └── Figure5.png
```

> Le script lit les fichiers dans le sous-dossier `ventes/`. Si ce dossier n'existe pas ou ne contient aucun `.xlsx`, il s'arrête avec une erreur `FileNotFoundError`.

## Format des données

Chaque fichier mensuel doit contenir les colonnes suivantes :

| Colonne | Description |
|---|---|
| `Date` | Date de la vente |
| `Client` | Nom ou identifiant du client |
| `Produit` | Produit vendu |
| `Région` | Région de la vente |
| `Canal` | Canal de vente |
| `Quantité` | Nombre d'unités vendues |
| `Prix_unitaire` | Prix d'une unité |
| `Montant` | Montant de la vente |
| `Mois` | Mois de la vente |

## Partie 1 : le script Python

### Prérequis

- Python 3.9 ou plus récent
- Les bibliothèques listées dans `requirements.txt` (`pandas` et `openpyxl`)

```bash
pip install -r requirements.txt
```

### Les étapes du traitement

**1. Chargement des fichiers**

Le script cherche tous les fichiers `.xlsx` du dossier `ventes/` avec `glob`, affiche leur liste, puis les concatène dans un seul tableau (`pd.concat`). Si aucun fichier n'est trouvé, il s'arrête avec un message d'erreur explicite.

**2. Nettoyage et préparation**

| Opération | Détail |
|---|---|
| Conversion des dates | La colonne `Date` est convertie au format date. Les valeurs illisibles deviennent vides. |
| Lignes sans date | Supprimées, car elles ne peuvent pas être rattachées à un mois. |
| Doublons | Les lignes strictement identiques sont supprimées, et leur nombre est affiché. |
| Montants manquants | Les lignes sans `Montant` sont exclues des totaux, et leur nombre est affiché. |
| Colonne `Mois` | Recalculée à partir de la date, au format `AAAA-MM` (par exemple `2025-01`). |

À chaque étape, le script affiche le nombre de lignes avant et après nettoyage pour que vous puissiez vérifier ce qui a été retiré.

**3. Calcul des indicateurs mensuels**

Les données sont regroupées par mois pour calculer :

| Indicateur | Calcul |
|---|---|
| `Ventes_totales` | Somme des montants |
| `Nb_commandes` | Nombre de lignes de vente |
| `Nb_clients` | Nombre de clients distincts |
| `Panier_moyen` | Moyenne des montants |

Les montants sont arrondis à deux décimales.

**4. Export du rapport**

Le fichier `rapport_final.xlsx` contient deux feuilles :

- **Toutes les ventes** : le détail de toutes les lignes nettoyées ;
- **Synthèse** : les indicateurs mensuels.

### Lancer le script

```bash
python script.py
```

## Partie 2 : le tableau de bord HTML

`dashboard-excel.html` est un fichier autonome. Il lit `rapport_final.xlsx` directement dans votre navigateur : les données ne sont envoyées nulle part.

### Aperçu

**1. Import du fichier Excel.** L'écran d'accueil permet de choisir le fichier ou de le glisser-déposer.

![Écran d'import du fichier Excel](docs/Figure1.png)

**2. Vue d'ensemble.** Indicateurs clés, filtres, évolution du chiffre d'affaires et des quantités par mois, répartition par canal.

![Indicateurs, évolution mensuelle et répartition par canal](docs/Figure2.png)

**3. Carte des régions.** Carte de France colorée selon le chiffre d'affaires, avec infobulle au survol et classement des régions.

![Carte des régions et classement](docs/Figure3.png)

**4. Top produits et top clients.** Classement des produits et des clients qui rapportent le plus, avec le panier moyen par mois et les produits ventilés par canal.

![Top produits, top clients, panier moyen et produits par canal](docs/Figure4.png)

**5. Saisonnalité et détail des transactions.** Panier moyen par mois, chiffre d'affaires des produits par canal et tableau détaillé triable par colonne.

![Panier moyen, produits par canal et détail des transactions](docs/Figure5.png)

### Import du fichier

À l'ouverture, un écran « Connecter mon fichier Excel » permet de choisir le fichier ou de le glisser-déposer. Le tableau de bord parcourt toutes les feuilles et sélectionne celle qui contient les colonnes attendues. Avec `rapport_final.xlsx`, il choisit donc automatiquement la feuille **Toutes les ventes** et ignore la feuille **Synthèse**.

Si la colonne `Montant` est vide sur une ligne, le tableau de bord la recalcule avec Quantité × Prix_unitaire. Avec le script, ce cas ne se présente pas, car les lignes sans montant sont déjà supprimées.

### Ce que contient le tableau de bord

| Élément | Description |
|---|---|
| Indicateurs | Chiffre d'affaires, quantités, panier moyen, clients actifs, prix unitaire moyen, transactions |
| Évolution | Courbe du chiffre d'affaires par mois, avec les quantités en barres |
| Canaux | Répartition du chiffre d'affaires par canal (anneau) |
| Carte des régions | Carte de France colorée selon le chiffre d'affaires, avec infobulle et classement |
| Top produits | Les produits qui rapportent le plus |
| Top clients | Les clients qui rapportent le plus |
| Panier moyen | Évolution du panier moyen mois par mois |
| Produits par canal | Chiffre d'affaires des principaux produits, ventilé par canal |
| Détail | Tableau des transactions, triable par colonne (200 premières lignes affichées) |

### Interactivité

- **Filtres** par mois, région, canal et produit, plus une recherche libre sur le client ou le produit. Tous les graphiques, la carte et le tableau se mettent à jour ensemble.
- **Clic sur une région de la carte** (ou dans le classement) pour filtrer tout le tableau de bord sur cette région. Un second clic annule le filtre.
- **Thème clair ou sombre** avec le bouton en haut à droite. Le choix est mémorisé.
- **Réinitialiser** remet tous les filtres à zéro, et **Changer de fichier** revient à l'écran d'import.

### Comment sont calculés les indicateurs

- **Chiffre d'affaires** : somme de la colonne `Montant` des lignes sélectionnées.
- **Panier moyen** : chiffre d'affaires divisé par le nombre de lignes (transactions).
- **Clients actifs** : nombre de valeurs distinctes de la colonne `Client` parmi les lignes sélectionnées. Les noms sont comparés tels quels : « Dupont » et « DUPONT » comptent pour deux clients.
- **Prix unitaire moyen** : chiffre d'affaires divisé par la quantité totale.

### Prérequis techniques

- Un navigateur récent (Chrome, Edge, Firefox ou Safari).
- Une connexion internet à l'ouverture, pour charger les polices, les bibliothèques de lecture Excel et de graphiques, et le fond de carte.
- La carte reconnaît les noms de régions françaises. Un nom différent (comme « PACA » au lieu de « Provence-Alpes-Côte d'Azur ») ou une ancienne région (comme « Rhône-Alpes ») n'apparaît pas sur la carte, mais reste dans le classement avec une note explicative.

## Utilisation pas à pas

1. Clonez le dépôt (remplacez `VOTRE-PSEUDO` par votre identifiant GitHub) :
   ```bash
   git clone https://github.com/VOTRE-PSEUDO/automatisation-ventes-python.git
   cd automatisation-ventes-python
   ```
2. Installez les dépendances : `pip install -r requirements.txt`.
3. Placez les fichiers mensuels `.xlsx` dans le dossier `ventes/` (ceux du dépôt sont des données simulées).
4. Lancez le script : `python script.py`.
5. Vérifiez dans la console le nombre de lignes retirées (doublons, montants manquants).
6. Ouvrez `dashboard-excel.html` dans votre navigateur.
7. Importez `rapport_final.xlsx`, puis explorez les graphiques, la carte et les filtres.

Pour mettre à jour l'analyse le mois suivant, ajoutez le nouveau fichier dans `ventes/`, relancez le script et réimportez le rapport dans le tableau de bord.

## Technologies

| Outil | Usage |
|---|---|
| Python, pandas | Chargement, nettoyage et agrégation des données |
| openpyxl | Lecture et écriture des fichiers Excel |
| HTML, CSS, JavaScript | Tableau de bord autonome, sans serveur |
| SheetJS | Lecture du fichier Excel dans le navigateur |
| Chart.js | Graphiques et courbes |
| SVG et GeoJSON | Carte des régions de France |
