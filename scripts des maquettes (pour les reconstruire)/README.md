# Scripts des maquettes Excel

Les deux maquettes du dossier parent sont **générées** par ces scripts. Pour modifier une maquette, on modifie son script, puis on la régénère.

| Script | Produit |
|---|---|
| `build_modele_a.py` | Maquette du modèle A (valeur de rendement) |
| `extraire_exemple.py` | Extrait de l'outil toutes les données de marché du bien d'exemple (aujourd'hui Juvignac) et les écrit dans `exemple.json`, que lisent les deux scripts suivants. Pour changer d'exemple : modifier `BIEN` en haut du script, le relancer, puis reconstruire les maquettes |
| `build_modele_b.py` | Maquette du modèle B (prix d'achat réactualisé). Il lit dans `exemple.json` l'indice INSEE de la zone du bien, les ventes répétées DVF+ de la zone du bien et de toute la zone INSEE (pour l'indice local calé sur l'INSEE), `extraire_exemple.py` s'arrête si les paires DVF+ du département ne sont pas en cache (lancer `preparer_dvfplus.py` dans l'outil) |
| `colorier_orange.py` | Colore en orange les données trouvées par Claude sans source publique (charges de copropriété). **À relancer après chaque reconstruction** (argument `A` ou `B` ; `B` n'a plus rien à colorier) |
| `simplifier.py` | Utilisé par les deux scripts : remplace les explications par une phrase courte (dictionnaire `COURT` en fin de script) et retire le petit texte gris |

Exemple, à lancer depuis ce dossier, **une fois le classeur fermé dans Excel** :

```
python build_modele_a.py "../Maquette modèle A (valeur de rendement).xlsx"
python colorier_orange.py A "../Maquette modèle A (valeur de rendement).xlsx"
```

Pour vérifier les formules : recalculer une copie avec LibreOffice (`soffice --headless --calc --convert-to xlsx`), puis chercher les cellules commençant par `#` avec `openpyxl` (`data_only=True`).
