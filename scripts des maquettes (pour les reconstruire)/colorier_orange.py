"""Met en orange les cellules dont la donnée a été trouvée par Claude (recherche web) et n'a pas
d'équivalent public automatique, et ajoute la légende. À relancer après chaque reconstruction.

Depuis le 26/11/2026, les données des plug-ins payants (Normi, Immo Data) ont été retirées des
maquettes : leurs équivalents gratuits (fichier DVF du modèle par comparaison, indice INSEE) sont branchés. Restent en
orange, faute d'alternative publique : les charges de copropriété (Matera). Les écarts de prix par
étiquette DPE (étude des notaires) étaient dans l'onglet DPE de la maquette A, retiré le 29/11/2026."""
import sys

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill

ORANGE = PatternFill("solid", start_color="F4B183", end_color="F4B183")
F = Font(name="Arial", size=10)
LEGENDE = ("Fond orange : donnée trouvée par recherche web, sans source publique automatique. À mettre à jour à "
           "la main par le gestionnaire (une fois par an).")


def colorier(ws, plages):
    for plage in plages:
        for ligne in ws[plage] if ":" in plage else [[ws[plage]]]:
            for c in ligne:
                c.fill = ORANGE


def legende_mode_emploi(wb):
    me = wb["Mode d'emploi"]
    r = max(c.row for c in me["B"] if c.value is not None) + 1
    me["B%d" % r] = "Récupéré par Claude"
    me["B%d" % r].font, me["B%d" % r].fill = F, ORANGE
    me["C%d" % r] = LEGENDE
    me["C%d" % r].font = F
    me["C%d" % r].alignment = Alignment(vertical="top", wrap_text=True)
    me.row_dimensions[r].height = 30


def maquette_a(chemin):
    wb = openpyxl.load_workbook(chemin)
    colorier(wb["Données"], ["D20"])          # charges de copropriété : baromètre Matera (recherche web)
    legende_mode_emploi(wb)
    wb.save(chemin)


def maquette_b(chemin):
    """Plus rien à colorier : les indices (local, calculé sur DVF+ du Cerema ; INSEE) et les ventes de contrôle
    (DVF) sont publics et gratuits."""
    openpyxl.load_workbook(chemin)   # vérifie seulement que le classeur s'ouvre


if __name__ == "__main__":
    {"A": maquette_a, "B": maquette_b}[sys.argv[1]](sys.argv[2])
    print("ok", sys.argv[1])
