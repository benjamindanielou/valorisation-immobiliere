# Scripts du document Word

Le Word du dossier parent a été **généré** par ces scripts, puis retouché à la main (commentaires de relecture,
graphique de Juvignac remplacé, sensibilité du modèle B retirée). Une génération par-dessus effacerait ces retouches :
pour essayer une modification, générer dans un autre fichier.

| Script | Produit |
|---|---|
| `figures.py` | Les schémas et graphiques (`figures/*.png`), à partir de `exemple.json` (dossier des maquettes) |
| `outils_docx.py` | La mise en page : styles, tableaux à en-tête noir, encadrés, liens, sommaire |
| `build_word.py` | Tout le texte du document, les liens vers les bases de données (`LIENS`) et les commentaires de relecture (`COMMENTAIRES`) |

```
python figures.py
python build_word.py "../Deux modèles de valorisation immobilière.docx"
```

Fermer le Word avant. `build_word.py` fait deux passes : il rend une première version en PDF avec LibreOffice
pour trouver la page de chaque titre, puis écrit le sommaire avec ces numéros (Word peut le recalculer :
« Mettre à jour la table »). Il faut `pip install matplotlib python-docx pymupdf` et LibreOffice.
