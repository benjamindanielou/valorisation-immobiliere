# Valorisation immobilière — trois modèles automatiques, partout en France

Un outil qui estime la valeur d'un bien immobilier à partir de sa seule adresse et de quelques informations que
le gestionnaire connaît déjà (loyer, charges, prix d'achat). Il calcule trois valeurs, avec des méthodes
complètement différentes, à partir de données publiques et gratuites téléchargées automatiquement.
Benjamin Danielou, 2026.

## Démarrage rapide

1. Installer [Python](https://www.python.org/downloads/) 3.10 ou plus récent (sous Windows, cocher « Add
   python.exe to PATH »).
2. Dans un terminal ouvert dans le dossier du dépôt : `pip install -r requirements.txt`
3. Double-cliquer sur `outil (interface et modèles)/Lancer l'interface.bat`
   (ou, dans ce dossier : `python interface.py`). La page s'ouvre dans le navigateur, préremplie avec un exemple :
   cliquer sur « Estimer avec les trois modèles ».

## Ce que fait l'outil

| Modèle | La question posée | Principe |
|---|---|---|
| **Modèle par comparaison** | À quel prix se vendent les biens voisins, d'étiquette énergie proche ? | Médiane pondérée des prix au m² des ventes DVF de la rue, du quartier ou de la commune × surface. Chaque vente reçoit son DPE (bases ADEME) ; son poids dépend de son ancienneté et de la proximité de son étiquette avec celle du bien |
| **Modèle A — valeur de rendement** | Combien vaut le revenu que le bien rapporte ? | Revenu net annuel ÷ taux de rendement du marché local, ± terrain d'une maison, − travaux si DPE F ou G |
| **Modèle B — prix d'achat réactualisé** | Combien vaut aujourd'hui le prix payé par le client ? | Prix d'achat × évolution des prix de la zone (indice INSEE corrigé de l'écart local mesuré par les ventes répétées DVF+) |

Pour chaque bien, la page affiche les trois valeurs, le détail de chaque calcul, les alertes, les bases de
données utilisées (étiquettes cliquables) et un graphique qui compare toutes les valorisations.

## Ce que contient le dépôt

| Dossier ou fichier | Rôle |
|---|---|
| `outil (interface et modèles)/` | **L'outil** : interface locale et calculs (détail ci-dessous) |
| `requirements.txt` | Les bibliothèques Python à installer |
| `Deux modèles de valorisation immobilière.docx` | Le document qui explique les modèles à un collaborateur sans formation technique |
| `Maquette modèle A (valeur de rendement).xlsx` | Le calcul du modèle A dans Excel, formule par formule, sur un exemple |
| `Maquette modèle B (valeur par le prix d'achat réactualisé).xlsx` | Le calcul du modèle B dans Excel, sur le même exemple |
| `scripts des maquettes (pour les reconstruire)/` | Les scripts qui génèrent les deux maquettes à partir de l'outil |
| `scripts du Word (pour le reconstruire)/` | Les scripts qui génèrent le document Word |

**Dans le dossier de l'outil :**

| Fichier | Rôle |
|---|---|
| `comparaison.py` | Le modèle par comparaison : ventes DVF de la commune, DPE de chaque vente, comparables, poids, estimation, indicateurs de risque, export Excel. Fournit aussi les ventes DVF aux modèles A et B |
| `lancer.py` | Le géocodeur de l'outil, et le modèle par comparaison en ligne de commande |
| `modeles.py` | Les modèles A et B et leurs sources : `modele_a`, `modele_b`, classe DPE du bien (`classe_dpe`), indice local (`indice_local_cale`, `indice_vr_zone`), valeur du terrain (`valeur_terrain`), coût des travaux (`cout_renovation`), taxe foncière (`tf_m2`), choix de l'indice INSEE (`zones_insee`) |
| `interface.py` et `page.html` | L'interface web locale (serveur Python et page) |
| `Lancer l'interface.bat` | Double-clic sous Windows pour ouvrir l'interface |
| `preparer_dvfplus.py` | À lancer deux fois par an : calcule les ventes répétées de tous les départements à partir de DVF+ |
| `cache_sources/vr_paires_*.json.gz` | Les ventes répétées DVF+ déjà calculées (97 départements, 1,3 million de paires) |
| `donnees_cerema/` | Où déposer les fichiers DVF+ du Cerema (voir `LISEZMOI.txt`) |

## Installation en détail

1. Installer **Python 3.10 ou plus récent** (python.org ; sous Windows, cocher « Add python.exe to PATH »).
2. Télécharger le dépôt (bouton **Code → Download ZIP**, puis décompresser) ou le cloner :
   `git clone <adresse du dépôt>`.
3. Dans un terminal ouvert dans le dossier du dépôt :

   ```
   pip install -r requirements.txt
   ```

Sur Mac ou Linux, remplacer `python` par `python3` et `pip` par `pip3`. Une connexion internet est nécessaire : l'outil télécharge lui-même les données publiques. Aucune clé d'API
n'est demandée.

## Utilisation

**L'interface.** Double-cliquer sur `Lancer l'interface.bat` (Windows), ou, dans le dossier de l'outil :

```
python interface.py
```

La page s'ouvre dans le navigateur (http://127.0.0.1:8765). Saisir l'adresse, le type et la surface du bien,
puis, si on les connaît, le loyer, les charges, la taxe foncière, la surface du terrain (modèle A) et le prix et
la date d'achat (modèle B). La page affiche les trois valeurs, le détail de chaque calcul (explications au
survol des lignes), les alertes, les bases de données utilisées (étiquettes cliquables) et un graphique qui
compare toutes les valorisations. La première recherche dans une commune prend 30 à 60 secondes (téléchargement
des ventes et des loyers) ; les suivantes sont immédiates.

**Le modèle par comparaison seul, en ligne de commande :**

```
python lancer.py "1112 allée des Thermes, Juvignac" --type Appartement --surface 59.35 --dpe C
```

Sans `--dpe`, la classe du bien est cherchée à l'adresse dans les bases de l'ADEME. Le résultat s'affiche et un
classeur Excel (synthèse et ventes des trois échelles) est écrit dans `resultats/`.

**Les réglages du modèle par comparaison** sont en tête de `comparaison.py` : demi-vie des ventes (3 ans),
rayons de la rue (150 m) et du quartier (700 m), nombre de ventes pour s'arrêter à une échelle (5, dont 3
d'étiquette proche quand le DPE du bien est connu), poids selon l'écart d'étiquettes (1 ; 0,5 ; 0,25 ; 0,1 ;
0,35 pour une vente au DPE inconnu).

## Les sources de données

Toutes sont publiques et gratuites, et couvrent toute la France (DVF exclut l'Alsace-Moselle et Mayotte).

| Donnée | Source | Accès | Mise à jour | Utilisée par |
|---|---|---|---|---|
| Géocodage des adresses | [Géoplateforme de l'IGN](https://cartes.gouv.fr/aide/fr/guides-utilisateur/utiliser-les-services-de-la-geoplateforme/geocodage/) | API | Continue | Tous |
| Ventes immobilières | [DVF géolocalisé](https://www.data.gouv.fr/datasets/demandes-de-valeurs-foncieres-geolocalisees) (DGFiP, Etalab) | Fichier | Semestrielle | Comparaison, A, B |
| Loyers de marché | [Carte des loyers 2025](https://www.data.gouv.fr/datasets/carte-des-loyers-indicateurs-de-loyers-dannonce-par-commune-en-2025) (ANIL, ministère du Logement) | Fichier | Annuelle | A |
| Taxe foncière estimée | [Fichier REI](https://data.economie.gouv.fr/explore/dataset/impots-locaux-fichier-de-recensement-des-elements-dimposition-a-la-fiscalite-dir/) (DGFiP) | API | Annuelle | A |
| DPE des logements | [Base DPE](https://data.ademe.fr/datasets/dpe03existant) (ADEME) | API | Continue | Comparaison, A |
| Coût des travaux F ou G | [Audits énergétiques](https://data.ademe.fr/datasets/ync2epx48x9azbdnggbygqp0) (ADEME) | API | Hebdomadaire | A |
| OAT à 10 ans | [Banque centrale européenne](https://data.ecb.europa.eu/data/datasets/IRS) | API | Mensuelle | A |
| Indices de prix | [Notaires-Insee](https://portail-api.insee.fr/) (INSEE, BDM) | API | Trimestrielle | B |
| Unités urbaines | [Base des unités urbaines 2020](https://www.insee.fr/fr/information/4802589) (INSEE) | Fichier | Annuelle | B |
| Ventes depuis 2014 | [DVF+ open data](https://datafoncier.cerema.fr/donnees/autres-donnees-foncieres/dvfplus-open-data) (Cerema) | Fichier, téléchargé à la main | Semestrielle | B |

Deux données n'ont pas de source publique et se mettent à jour à la main une fois par an : les charges de
copropriété d'un lot moyen (913 €, baromètre Matera) et les écarts de prix par étiquette DPE (étude des notaires,
« La valeur verte des logements »).

Les données téléchargées sont gardées dans `cache_sources/` et `cache_comparaison/` (non versionnés) ; l'outil les
recrée seul.

## Les mises à jour

| Quand | Quoi faire |
|---|---|
| Deux fois par an (livraisons DVF+ du Cerema) | Télécharger le dossier csv de DVF+ dans `donnees_cerema/`, puis lancer `python preparer_dvfplus.py` (voir `donnees_cerema/LISEZMOI.txt`) |
| Une fois par an | Remplacer dans `modeles.py` l'adresse du nouveau millésime de la Carte des loyers, du fichier REI et des unités urbaines ; mettre à jour les charges de copropriété et les écarts DPE |
| Le reste | Rien : les API sont interrogées automatiquement |

## Régénérer les documents

Les maquettes et le Word sont produits par des scripts : on modifie le script, puis on régénère (voir le README
de chaque dossier de scripts). Il faut en plus `pip install matplotlib python-docx pymupdf` et LibreOffice.

**Attention :** le Word livré a été retouché à la main après sa génération (commentaires de relecture, graphique de
Juvignac remplacé). Régénérer le Word par-dessus effacerait ces retouches : générer dans un autre fichier.

```
cd "scripts des maquettes (pour les reconstruire)"
python extraire_exemple.py
python build_modele_a.py "../Maquette modèle A (valeur de rendement).xlsx"
python colorier_orange.py A "../Maquette modèle A (valeur de rendement).xlsx"
python build_modele_b.py "../Maquette modèle B (valeur par le prix d'achat réactualisé).xlsx"
python colorier_orange.py B "../Maquette modèle B (valeur par le prix d'achat réactualisé).xlsx"
cd "../scripts du Word (pour le reconstruire)"
python figures.py
python build_word.py "../Deux modèles de valorisation immobilière.docx"
```

## Remarque sur le document Word et les maquettes

Le document Word décrit encore l'ancienne approche du DPE dans le modèle par comparaison (une correction de la
valeur par des coefficients régionaux des notaires) ; l'outil intègre désormais le DPE dans le choix et le poids
des ventes comparables. Les maquettes ont été reconstruites sur l'exemple de Juvignac extrait le 27/11/2026.
