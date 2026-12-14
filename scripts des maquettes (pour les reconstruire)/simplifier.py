"""Allège une maquette avant son enregistrement (29/11/2026, demande de Benjamin) :
- les explications longues sont remplacées par une phrase courte (dictionnaire COURT), en texte normal ;
- tout autre petit texte gris (introductions, notes, explications des alertes) est retiré ;
- une formule écrite en gris garde son résultat, en texte normal.
"""
from openpyxl.styles import Alignment, Font

F = Font(name="Arial", size=10)


def _gris(cellule):
    f = cellule.font
    return bool(f and f.i and f.color is not None and str(f.color.rgb).endswith("595959"))


def simplifier(wb, court, a_retirer=()):
    """court : {(onglet, cellule): texte court} ; a_retirer : cellules à vider en plus (titres de colonnes)."""
    for (onglet, ref), texte in court.items():
        c = wb[onglet][ref]
        assert c.value is not None, (onglet, ref)
        c.value, c.font = texte, F
        c.alignment = Alignment(vertical="top", wrap_text=True)
    for onglet, ref in a_retirer:
        wb[onglet][ref].value = None
    for ws in wb.worksheets:
        lignes_videes = set()
        for ligne in ws.iter_rows():
            for c in ligne:
                if c.value is None or not _gris(c):
                    continue
                if isinstance(c.value, str) and not c.value.startswith("="):
                    c.value = None
                    lignes_videes.add(c.row)
                else:
                    c.font = F
        fusionnees = {r for pl in ws.merged_cells.ranges for r in range(pl.min_row, pl.max_row + 1)}
        for r in lignes_videes:   # une ligne qui ne portait qu'un long texte reprend une hauteur normale
            ws.row_dimensions[r].height = 30 if r in fusionnees else None
    # les explications raccourcies n'ont plus besoin de lignes hautes
    for (onglet, ref) in court:
        ws = wb[onglet]
        ws.row_dimensions[ws[ref].row].height = None
