"""Construit la maquette Excel du modèle B (prix d'achat réactualisé).

Deux indices, gratuits, lus dans exemple.json (extrait de l'outil) :
- l'indice local, calculé par l'outil sur les logements vendus deux fois dans la zone du bien (ventes
  répétées de DVF+ open-data du Cerema, depuis 2014) : indice utilisé par défaut ;
- l'indice Notaires-Insee des prix des logements anciens (API BDM de l'INSEE), plus large : en comparaison,
  et pour raccorder l'indice local avant 2014.
Les ventes de contrôle viennent du fichier DVF gratuit du modèle par comparaison. Aucune donnée ne dépend d'un
service payant ni de Claude.
"""
import json
import sys
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

from simplifier import simplifier

SORTIE = sys.argv[1]

# ---------------------------------------------------------------- données
# Le bien d'exemple, ses deux indices (local et INSEE, appartements et maisons, trimestriels) et les autres
# ventes DVF de son adresse, extraits de l'outil par extraire_exemple.py.
E = json.load(open(Path(__file__).resolve().parent / "exemple.json", encoding="utf-8"))
BIEN, ZONE, ZONE_M = E["bien"], E["insee"]["zone"], E["insee"]["zone_maison"]
APPART, MAISON = E["insee"]["appart"], E["insee"]["maison"]
LOC_A, LOC_M = E["local"]["Appartement"], E["local"]["Maison"]
# période commune des ventes répétées (zone du bien et zone INSEE, appartements et maisons)
PERIODE_VR = sorted(set(LOC_A["trimestriel"]) & set(LOC_A["large"]) & set(LOC_M["trimestriel"]) & set(LOC_M["large"]))
DEBUT_LOCAL, FIN_LOCAL = PERIODE_VR[0], PERIODE_VR[-1]
TRIM_INSEE = sorted(set(APPART) & set(MAISON))
TRIMESTRES = [k for k in TRIM_INSEE if k >= "2014-Q1"]   # tous les indices commencent au T1 2014 (DVF+)
# INSEE ramené à 100 au T1 2014, comme les ventes répétées : les évolutions (donc la valeur) ne changent pas
BASE_A, BASE_M = APPART[TRIMESTRES[0]], MAISON[TRIMESTRES[0]]
DEBUT_DATE = lambda k: datetime(int(k[:4]), 3 * int(k[-1]) - 2, 1)   # 2018-Q2 -> 01/04/2018
LIB = lambda k: "T%s %s" % (k[-1], k[:4])
JJ = lambda iso: "%s/%s/%s" % (iso[8:10], iso[5:7], iso[:4])
MILLIERS = lambda n: format(n, ",").replace(",", " ")
ZONE_LOC_TXT = "appartements : %s (%s paires) ; maisons : %s (%s paires)" % (
    LOC_A["zone"], MILLIERS(LOC_A["paires"]), LOC_M["zone"], MILLIERS(LOC_M["paires"]))
ZONE_INSEE_TXT = "« %s » pour un appartement, « %s » pour une maison" % (ZONE, ZONE_M)
# textes qui dépendent du type de bien, dans les formules
LOC_ZONE_F = 'IF(Type_bien="Maison","%s (%d paires)","%s (%d paires)")' % (LOC_M["zone"], LOC_M["paires"],
                                                                         LOC_A["zone"], LOC_A["paires"])
INSEE_ZONE_F = 'IF(Type_bien="Maison","%s","%s")' % (ZONE_M, ZONE)

# ---------------------------------------------------------------- styles
ARIAL = "Arial"
F = Font(name=ARIAL, size=10)
F_GRAS = Font(name=ARIAL, size=10, bold=True)
F_TITRE = Font(name=ARIAL, size=14, bold=True, color="1F4E79")
F_SOUS = Font(name=ARIAL, size=11, bold=True, color="1F4E79")
F_DOUX = Font(name=ARIAL, size=9, italic=True, color="595959")
F_SAISIE = Font(name=ARIAL, size=10, color="0000FF")
F_LIEN = Font(name=ARIAL, size=10, color="008000")
F_RESULTAT = Font(name=ARIAL, size=12, bold=True, color="1F4E79")
JAUNE = PatternFill("solid", start_color="FFFF00", end_color="FFFF00")
GRIS = PatternFill("solid", start_color="F2F2F2", end_color="F2F2F2")
BLEU_CLAIR = PatternFill("solid", start_color="DDEBF7", end_color="DDEBF7")
TRAIT = Side(style="thin", color="BFBFBF")
CADRE = Border(top=TRAIT, bottom=TRAIT, left=TRAIT, right=TRAIT)
HAUT = Alignment(vertical="top", wrap_text=True)
DROITE = Alignment(horizontal="right", vertical="top")

EUROS = '#,##0" €";-#,##0" €";"-"'
EUROS_SAISIE = '#,##0" €"'
EUROS_SIGNE = '+#,##0" €";-#,##0" €";"-"'
PCT = '0.0%;-0.0%;"-"'
PCT_SIGNE = '+0.0%;-0.0%;0.0%'
DATE = "DD/MM/YYYY"
NB = '#,##0'

wb = Workbook()


def ecrire(ws, ref, valeur, font=F, fmt=None, fill=None, align=None, border=None):
    c = ws[ref]
    c.value = valeur
    c.font = font
    if fmt:
        c.number_format = fmt
    if fill:
        c.fill = fill
    c.alignment = align or Alignment(vertical="top")
    if border:
        c.border = border
    return c


def nommer(nom, feuille, ref):
    col, ligne = ref.rstrip("0123456789"), ref[len(ref.rstrip("0123456789")):]
    wb.defined_names[nom] = DefinedName(nom, attr_text="'%s'!$%s$%s" % (feuille, col, ligne))


def entete(ws, ligne, colonnes, titres, hauteur=30):
    for col, t in zip(colonnes, titres):
        ecrire(ws, "%s%d" % (col, ligne), t, F_GRAS, fill=GRIS, border=CADRE, align=HAUT)
    ws.row_dimensions[ligne].height = hauteur


def trim(expr):
    """Le premier jour du trimestre d'une date : 29/06/2018 -> 01/04/2018."""
    return "DATE(YEAR({e}),INT((MONTH({e})-1)/3)*3+1,1)".format(e=expr)


def libelle(expr):
    """« T2 2018 »."""
    return '"T"&(INT((MONTH({e})-1)/3)+1)&" "&YEAR({e})'.format(e=expr)


def indice(trim_expr, source=None):
    """L'indice d'un trimestre, pour le type de bien (appartements ou maisons) : l'indice choisi dans
    la saisie, ou, si `source` vaut "Local" ou "Insee", celui-là."""
    lire = lambda s: ('IF(Type_bien="Maison",INDEX({s}_maison,MATCH({t},Indice_trim,0)),'
                      'INDEX({s}_appart,MATCH({t},Indice_trim,0)))'.format(s=s, t=trim_expr))
    if source:
        return lire(source)
    return 'IF(Choix_indice="INSEE",%s,%s)' % (lire("Insee"), lire("Local"))


# ================================================================ Mode d'emploi
me = wb.active
me.title = "Mode d'emploi"
me.column_dimensions["A"].width = 3
me.column_dimensions["B"].width = 28
me.column_dimensions["C"].width = 95
ecrire(me, "B2", "Modèle B — Valeur par le prix d'achat réactualisé", F_TITRE)
ecrire(me, "B3", "Maquette de calcul · Benjamin Danielou · novembre 2026", F_DOUX)
lignes = [
    ("À QUOI SERT L'OUTIL", None),
    ("Principe", "Le bien est son propre comparable. On part du prix réellement payé par le client, et on le "
                 "fait évoluer comme les prix des logements de sa zone depuis la date d'achat."),
    ("Formule", "Valeur = prix d'achat × (indice des prix aujourd'hui ÷ indice des prix à la date d'achat) "
                "+ travaux valorisants, réactualisés de la même façon."),
    ("Quand l'utiliser", "Pour tout bien dont le gestionnaire connaît le prix d'achat (acte notarié, CRM), en particulier "
                         "les biens atypiques ou situés là où il y a peu de ventes."),
    ("Ce qu'il apporte", "Le prix payé contient déjà tout ce que DVF ignore (étage, vue, état, parking, "
                         "qualité de l'immeuble). La valeur se met à jour à chaque publication des indices et "
                         "s'explique en une ligne. L'outil donne aussi la plus-value latente."),
    ("COMMENT IL FONCTIONNE", None),
    ("1. Saisie", "Remplir les cases jaunes de l'onglet « Saisie » : type de bien, prix et date d'achat, "
                  "mode d'acquisition, travaux éventuels, date de valorisation, indice utilisé."),
    ("2. Calcul", "L'onglet « Calcul » déroule le raisonnement ligne par ligne ; chaque formule est écrite en "
                  "clair à côté de son résultat."),
    ("3. Comparaison des indices", "La valeur avec chacun des indices : local (retenu), INSEE seul, et pour "
                                   "mémoire les ventes répétées brutes."),
    ("Les indices", "L'onglet « Indice » contient l'indice Notaires-Insee de la zone (gratuit, API de l'INSEE) et "
                    "l'indice local : le même indice INSEE, corrigé de l'écart entre la zone du bien et la zone INSEE, "
                    "mesuré sur les logements vendus deux fois (DVF+ du Cerema, gratuit). L'onglet « Sources » dit "
                    "d'où vient chaque donnée ; les limites et les pistes d'amélioration sont dans le document Word."),
    ("LÉGENDE DES COULEURS", None),
]
r = 5
for titre, texte in lignes:
    if texte is None:
        r += 1
        ecrire(me, "B%d" % r, titre, F_SOUS)
    else:
        ecrire(me, "B%d" % r, titre, F_GRAS)
        ecrire(me, "C%d" % r, texte, F, align=HAUT)
    r += 1
for lib, font, fill, texte in (
        ("À saisir", F_SAISIE, JAUNE, "Case jaune, texte bleu : valeur à renseigner par le collaborateur."),
        ("Repris d'un autre onglet", F_LIEN, None, "Texte vert : valeur reprise telle quelle d'un autre onglet."),
        ("Calcul", F, None, "Texte noir : résultat d'une formule. Ne pas modifier."),
        ("Donnée importée", F_SAISIE, None, "Texte bleu sans fond jaune : donnée d'une source publique (DVF+, "
                                            "INSEE, DVF), que l'outil télécharge ou calcule seul.")):
    ecrire(me, "B%d" % r, lib, font, fill=fill)
    ecrire(me, "C%d" % r, texte)
    r += 1

# ================================================================ Saisie
sa = wb.create_sheet("Saisie")
sa.column_dimensions["A"].width = 54
sa.column_dimensions["B"].width = 34
sa.column_dimensions["C"].width = 80
ecrire(sa, "A1", "Saisie — les cases jaunes sont à remplir", F_TITRE)
ecrire(sa, "A2", "Exemple pré-rempli : le même appartement vendu loué que dans le modèle A. " + BIEN["identification"],
       F_DOUX)
sa.merge_cells("A2:C3")
ecrire(sa, "A4", "Le bien", F_SOUS)
ecrire(sa, "C4", "Explication", F_SOUS)
saisies = [
    (5, "Adresse du bien", BIEN["label"], None, None,
     "Sert à choisir la zone des indices. Indice local : " + ZONE_LOC_TXT + ". Indice INSEE : " + ZONE_INSEE_TXT +
     ". L'outil choisit seul les zones pour toute adresse française."),
    (6, "Type de bien", BIEN["type"], None, "Type_bien",
     "Appartement ou Maison : chaque indice existe pour l'un et l'autre."),
    (7, "Surface habitable (m²)", BIEN["surface"], "0.00", "Surface",
     "N'intervient pas dans le calcul : sert seulement à afficher la valeur au m²."),
    (8, "Date d'achat", datetime.fromisoformat(BIEN["date_achat"]), DATE, "Date_achat",
     "Date de l'acte. L'indice INSEE remonte ici au %s (l'outil va plus loin). Les ventes répétées commencent en "
     "%s : avant, l'écart local de %s est appliqué à l'INSEE." % (LIB(TRIMESTRES[0]), DEBUT_LOCAL[:4], LIB(DEBUT_LOCAL))),
    (9, "Prix d'achat hors frais de notaire (€)", BIEN["prix_achat"], EUROS_SAISIE, "Prix_achat",
     "Prix net vendeur, sans les frais de notaire, comme dans DVF. Avec les frais, la valeur serait "
     "surestimée d'environ 7 à 8 %."),
    (10, "Mode d'acquisition", BIEN["mode"], None, "Mode_acquisition",
     "Si le bien vient d'une succession, d'une donation, d'un achat entre proches ou d'un achat neuf sur "
     "plan, le prix de départ n'est peut-être pas un prix de marché."),
    (11, "Travaux valorisants depuis l'achat (€)", BIEN["travaux"], EUROS_SAISIE, "Travaux",
     "Seulement les travaux qui augmentent la valeur (rénovation, extension), pas l'entretien. 0 si aucun."),
    (12, "Date des travaux", None, DATE, "Date_travaux", "À remplir seulement si des travaux sont saisis."),
    (13, "Date de valorisation", datetime.fromisoformat(BIEN["date_valo"]), DATE, "Date_valo",
     "Au-delà du dernier trimestre publié par l'INSEE (%s), ce trimestre est repris (alerte). Après les dernières "
     "ventes DVF+ (%s), l'écart local reste celui du %s. Pour l'IFI, mettre le 1er janvier."
     % (LIB(TRIM_INSEE[-1]), JJ(LOC_A["fin"]), LIB(FIN_LOCAL))),
    (14, "Indice des prix utilisé", "Local", None, "Choix_indice",
     "Local : l'indice INSEE corrigé de l'écart entre la zone du bien (au plus près de la commune) et la zone INSEE, "
     "mesuré sur les logements vendus deux fois (DVF+ du Cerema). INSEE : l'indice Notaires-Insee seul, plus large. "
     "La valeur avec l'autre indice reste affichée en comparaison."),
]
for ligne, lib, val, fmt, nom, expl in saisies:
    ecrire(sa, "A%d" % ligne, lib, F_GRAS)
    ecrire(sa, "B%d" % ligne, val, F_SAISIE, fmt=fmt, fill=JAUNE, border=CADRE,
           align=Alignment(horizontal="left", vertical="top"))
    ecrire(sa, "C%d" % ligne, expl, F_DOUX, align=HAUT)
    if nom:
        nommer(nom, "Saisie", "B%d" % ligne)

ecrire(sa, "A16", "Paramètres (à régler une fois)", F_SOUS)
parametres = [
    (17, "Durée de détention au-delà de laquelle recouper (années)", 10, NB, "Seuil_duree",
     "Plus l'achat est ancien, plus l'écart entre le bien et sa zone a pu se creuser."),
    (18, "Écart entre les deux indices au-delà duquel alerter", 0.10, PCT, "Seuil_indices",
     "Si l'indice local et l'INSEE donnent des valeurs trop différentes, le marché de la zone s'écarte de la "
     "moyenne INSEE : à regarder de plus près."),
]
for ligne, lib, val, fmt, nom, expl in parametres:
    ecrire(sa, "A%d" % ligne, lib, F_GRAS)
    ecrire(sa, "B%d" % ligne, val, F_SAISIE, fmt=fmt, fill=JAUNE, border=CADRE,
           align=Alignment(horizontal="left", vertical="top"))
    ecrire(sa, "C%d" % ligne, expl, F_DOUX, align=HAUT)
    nommer(nom, "Saisie", "B%d" % ligne)
for cellule, liste in (("B6", '"Appartement,Maison"'),
                       ("B10", '"Achat classique,Achat entre proches,Succession,Donation,Achat neuf sur plan (VEFA)"'),
                       ("B14", '"Local,INSEE"')):
    dv = DataValidation(type="list", formula1=liste, allow_blank=False)
    sa.add_data_validation(dv)
    dv.add(cellule)
for ligne in range(5, 21):
    sa.row_dimensions[ligne].height = 30
sa.row_dimensions[5].height = 42

# ================================================================ Indice
ix = wb.create_sheet("Indice")
for col, w in zip("ABCDEFGHIJKLM", (12, 10, 14, 14, 14, 14, 14, 14, 12, 12, 14, 14, 72)):
    ix.column_dimensions[col].width = w
ecrire(ix, "A1", "Les indices des prix : INSEE, et indice local calé sur l'INSEE", F_TITRE)
ecrire(ix, "A2", "Indice local = indice INSEE × écart local. Écart local = ventes répétées de la zone du bien ÷ ventes "
                 "répétées de toute la zone de l'indice INSEE (logements vendus deux fois depuis 2014, DVF+ open-data "
                 "du Cerema). INSEE : séries Notaires-Insee %s (appartements) et %s (maisons), corrigées des variations "
                 "saisonnières, base 100 en 2015. Trimestriels. L'outil calcule ou télécharge seul tout cela pour "
                 "chaque adresse." % (E["insee"]["idbank_appart"], E["insee"]["idbank_maison"]), F_DOUX)
ix.merge_cells("A2:L3")
ix.row_dimensions[2].height = 26
for ligne, lib, valeur, nom in (
        (4, "Ventes répétées : premier trimestre", DEBUT_DATE(DEBUT_LOCAL), "Debut_local"),
        (5, "Ventes répétées : dernier trimestre (ventes jusqu'au %s)" % JJ(LOC_A["fin"]), DEBUT_DATE(FIN_LOCAL),
         "Fin_dvf"),
        (6, "Indice INSEE : dernier trimestre publié", DEBUT_DATE(TRIM_INSEE[-1]), "Dernier_trim")):
    ix.merge_cells("A%d:D%d" % (ligne, ligne))
    ecrire(ix, "A%d" % ligne, lib, F_GRAS)
    ecrire(ix, "E%d" % ligne, valeur, F_SAISIE, fmt=DATE)
    nommer(nom, "Indice", "E%d" % ligne)
ENTETE_IX, PREM = 8, 9
entete(ix, ENTETE_IX - 1, "CEGIK", ("INSEE (base 100 au T1 2014)", "Ventes répétées, zone du bien",
                                    "Ventes répétées, zone INSEE", "Écart local", "Indice local"), 18)
for a, b in (("C", "D"), ("E", "F"), ("G", "H"), ("I", "J"), ("K", "L")):
    ix.merge_cells("%s%d:%s%d" % (a, ENTETE_IX - 1, b, ENTETE_IX - 1))
entete(ix, ENTETE_IX, "ABCDEFGHIJKL", (
    "Début du trimestre", "Trimestre",
    "Appartements : " + ZONE, "Maisons : " + ZONE_M,
    "Appartements : " + LOC_A["zone"], "Maisons : " + LOC_M["zone"],
    "Appartements : " + LOC_A["zone_insee"], "Maisons : " + LOC_M["zone_insee"],
    "Appartements (E ÷ G)", "Maisons (F ÷ H)", "Appartements (C × I)", "Maisons (D × J)"), 58)
L_DEB = PREM + TRIMESTRES.index(DEBUT_LOCAL)
L_FIN = PREM + TRIMESTRES.index(FIN_LOCAL)
for i, k in enumerate(TRIMESTRES):
    ligne = PREM + i
    ecrire(ix, "A%d" % ligne, DEBUT_DATE(k), F, fmt=DATE)
    ecrire(ix, "B%d" % ligne, LIB(k), F)
    ecrire(ix, "C%d" % ligne, 100 * APPART[k] / BASE_A, F_SAISIE, fmt="0.0")
    ecrire(ix, "D%d" % ligne, 100 * MAISON[k] / BASE_M, F_SAISIE, fmt="0.0")
    for col_vr, col_zone, col_ecart, serie in (("E", "G", "I", LOC_A), ("F", "H", "J", LOC_M)):
        if DEBUT_LOCAL <= k <= FIN_LOCAL:
            ecrire(ix, "%s%d" % (col_vr, ligne), serie["trimestriel"][k], F_SAISIE, fmt="0.0")
            ecrire(ix, "%s%d" % (col_zone, ligne), serie["large"][k], F_SAISIE, fmt="0.0")
            ecrire(ix, "%s%d" % (col_ecart, ligne), "=%s%d/%s%d" % (col_vr, ligne, col_zone, ligne), F, fmt="0.000")
        else:   # avant ou après les ventes DVF+ : écart local du premier ou du dernier trimestre
            ecrire(ix, "%s%d" % (col_ecart, ligne), "=%s$%d" % (col_ecart, L_DEB if k < DEBUT_LOCAL else L_FIN),
                   F_DOUX, fmt="0.000")
    ecrire(ix, "K%d" % ligne, "=C%d*I%d" % (ligne, ligne), F, fmt="0.0")
    ecrire(ix, "L%d" % ligne, "=D%d*J%d" % (ligne, ligne), F, fmt="0.0")
DERNIERE = PREM + len(TRIMESTRES) - 1
for nom, col in (("Indice_trim", "A"), ("Insee_appart", "C"), ("Insee_maison", "D"), ("Brut_appart", "E"),
                 ("Brut_maison", "F"), ("Local_appart", "K"), ("Local_maison", "L")):
    wb.defined_names[nom] = DefinedName(nom, attr_text="'Indice'!$%s$%d:$%s$%d" % (col, PREM, col, DERNIERE))
ecrire(ix, "M%d" % ENTETE_IX, "À lire avant d'utiliser les indices", F_GRAS)
notes = (
    "VENTES RÉPÉTÉES (colonnes E à H). Les logements vendus deux fois depuis 2014 (DVF+ du Cerema) : chaque paire donne l'évolution du prix d'un même bien, et une régression sur toutes les paires d'une zone donne le niveau de chaque année. Zone du bien : %s." % ZONE_LOC_TXT,
    "ÉCART LOCAL (colonnes I et J). Les ventes répétées montent trop vite (les travaux faits entre deux ventes passent pour de la hausse) ; ce biais est le même dans la zone du bien et dans la zone INSEE, donc leur rapport l'annule. Indice local = INSEE × écart local.",
    "Avant %s et après %s (texte gris), l'écart local est celui du premier ou du dernier trimestre : l'indice local suit l'INSEE. La maquette commence en %s ; l'outil remonte plus loin." % (LIB(DEBUT_LOCAL), LIB(FIN_LOCAL), LIB(TRIMESTRES[0])),
)
for k, t in enumerate(notes):
    ecrire(ix, "M%d" % (PREM + k), t, F_DOUX, align=HAUT)
    ix.row_dimensions[PREM + k].height = 66
ix.freeze_panes = "C%d" % PREM

# ================================================================ Calcul
ca = wb.create_sheet("Calcul")
ca.column_dimensions["A"].width = 5
ca.column_dimensions["B"].width = 46
ca.column_dimensions["C"].width = 22
ca.column_dimensions["D"].width = 78
ecrire(ca, "A1", "Calcul — le raisonnement, ligne par ligne", F_TITRE)
ecrire(ca, "A2", "Ne rien modifier ici : tout se règle dans l'onglet « Saisie ».", F_DOUX)
entete(ca, 4, "ABCD", ("N°", "Étape", "Résultat", "Ce que fait la formule"), 18)
etapes = [
    # (ligne, n°, libellé, formule, format, font, nom, explication)
    (5, 1, "Trimestre d'achat", "=" + trim("Date_achat"), DATE, F, "Trim_achat",
     "Le premier jour du trimestre de l'achat : les indices sont trimestriels."),
    (6, 2, "Trimestre de valorisation", "=MIN(" + trim("Date_valo") + ",Dernier_trim)", DATE, F, "Trim_valo",
     "Le trimestre de la date de valorisation, ou le dernier trimestre de l'indice s'il est plus récent."),
    (7, 3, "Indice au trimestre d'achat", "=" + indice("Trim_achat"), "0.0", F, "Indice_achat",
     "Lu dans l'onglet Indice : l'indice choisi dans la saisie (local ou INSEE), pour le type de bien."),
    (8, 4, "Indice au trimestre de valorisation", "=" + indice("Trim_valo"), "0.0", F, "Indice_valo",
     "Même lecture, au trimestre de valorisation."),
    (9, 5, "Évolution des prix entre les deux dates", "=Indice_valo/Indice_achat-1", PCT_SIGNE, F, None,
     "De combien les prix de la zone ont bougé depuis l'achat."),
    (10, 6, "Prix d'achat réactualisé (€)", "=Prix_achat*Indice_valo/Indice_achat", EUROS, F,
     "Achat_reactualise", "Prix d'achat × indice aujourd'hui ÷ indice à l'achat."),
    (11, 7, "Indice au trimestre des travaux", '=IF(Travaux>0,' + indice(trim("Date_travaux")) + ',"sans objet")',
     "0.0", F, "Indice_travaux", "Seulement si des travaux ont été saisis."),
    (12, 8, "Travaux réactualisés (€)", "=IF(Travaux>0,Travaux*Indice_valo/Indice_travaux,0)", EUROS, F,
     "Travaux_reactualises", "Les travaux suivent le marché depuis leur date, comme le prix d'achat."),
    (13, 9, "VALEUR ESTIMÉE (€)", "=Achat_reactualise+Travaux_reactualises", EUROS, F_RESULTAT,
     "Valeur_estimee", "Prix d'achat réactualisé + travaux réactualisés."),
    (14, 10, "Soit, au m² (€/m²)", "=Valeur_estimee/Surface", NB, F, None, "Pour comparer avec d'autres valeurs."),
]
for ligne, n, lib, formule, fmt, font, nom, expl in etapes:
    ecrire(ca, "A%d" % ligne, n, F, border=CADRE)
    ecrire(ca, "B%d" % ligne, lib, F_GRAS if n == 9 else F, border=CADRE)
    ecrire(ca, "C%d" % ligne, formule, font, fmt=fmt, border=CADRE, fill=BLEU_CLAIR if n == 9 else None,
           align=DROITE)
    ecrire(ca, "D%d" % ligne, expl, F_DOUX, border=CADRE, align=HAUT)
    if nom:
        nommer(nom, "Calcul", "C%d" % ligne)

ecrire(ca, "B16", "Ce que la valeur dit au conseiller", F_SOUS)
infos = [
    (17, "Durée de détention (années)", "=(Date_valo-Date_achat)/365.25", "0.0", "Duree",
     "Du jour de l'achat à la date de valorisation."),
    (18, "Plus-value latente brute (€)", "=Valeur_estimee-Prix_achat-Travaux", EUROS_SIGNE, None,
     "Valeur estimée − prix d'achat − travaux. Avant fiscalité de la plus-value."),
    (19, "Plus-value latente (%)", "=(Valeur_estimee-Prix_achat-Travaux)/(Prix_achat+Travaux)", PCT_SIGNE, None,
     "Rapportée à ce qui a été investi."),
    (20, "Évolution annuelle moyenne des prix", "=(Indice_valo/Indice_achat)^(1/Duree)-1", PCT_SIGNE, None,
     "Rythme moyen de l'indice par an depuis l'achat."),
    (21, "Pour comparaison : valeur avec l'autre indice (€)", '=IF(Choix_indice="INSEE",Valeur_local,Valeur_insee)',
     EUROS, None, "Avec l'indice INSEE si l'indice local est choisi, et inversement. Détail dans l'onglet Comparaison des indices."),
]
for ligne, lib, formule, fmt, nom, expl in infos:
    ecrire(ca, "B%d" % ligne, lib, F, border=CADRE)
    ecrire(ca, "C%d" % ligne, formule, F, fmt=fmt, border=CADRE, align=DROITE)
    ecrire(ca, "D%d" % ligne, expl, F_DOUX, border=CADRE, align=HAUT)
    if nom:
        nommer(nom, "Calcul", "C%d" % ligne)

ALERTES_L = 23
ecrire(ca, "B%d" % ALERTES_L, "Alertes", F_SOUS)
ecrire(ca, "E%d" % ALERTES_L, "Ce que l'alerte veut dire", F_GRAS)
alertes = [
    ("Date d'achat couverte par l'indice ?",
     '=IF(ISNA(MATCH(Trim_achat,Indice_trim,0)),"NON : achat avant le %s, hors de la maquette (l\'outil raccorde '
     'un indice plus large qui remonte plus loin)",IF(Trim_achat>Dernier_trim,"NON : achat après le dernier '
     'trimestre de l\'indice",IF(AND(Choix_indice<>"INSEE",Trim_achat<Debut_local),"Achat avant le "&%s&" : '
     'écart local de ce trimestre appliqué à l\'INSEE avant cette date","OK")))' % (LIB(TRIMESTRES[0]), libelle("Debut_local")),
     "Les ventes répétées commencent en %s, avec DVF+. Pour un achat plus ancien, l'indice local suit l'INSEE, "
     "avec l'écart local du %s. L'INSEE de la maquette remonte au %s ; l'outil raccorde au-delà un indice plus "
     "large (province, France)." % (DEBUT_LOCAL[:4], LIB(DEBUT_LOCAL), LIB(TRIMESTRES[0]))),
    ("Trimestre de valorisation disponible ?",
     '=IF(' + trim("Date_valo") + '>Dernier_trim,"Après le dernier trimestre de l\'indice ("&' + libelle("Dernier_trim")
     + '&") : ce trimestre est repris","OK")',
     "L'INSEE publie avec environ trois mois de retard : pour une date plus récente, le dernier trimestre est repris. "
     "Les ventes DVF+ ont environ six mois de retard : après les dernières, l'écart local reste celui du dernier "
     "trimestre connu. La valeur ne voit donc pas encore les derniers mois."),
    ("Prix de départ = prix de marché ?",
     '=IF(Mode_acquisition="Achat classique","OK","À vérifier : "&Mode_acquisition&", le prix de départ '
     'n\'est peut-être pas un prix de marché")',
     "Tout le modèle part du prix d'achat. Si le bien vient d'une succession, d'une donation, d'un achat "
     "entre proches ou d'un achat neuf sur plan, ce prix n'est peut-être pas un prix de marché, et l'erreur "
     "se retrouve dans la valeur."),
    ("Durée de détention",
     '=IF(Duree>Seuil_duree,"Plus de "&Seuil_duree&" ans : recouper avec un autre modèle","OK")',
     "Plus l'achat est ancien, plus le bien a pu évoluer différemment de sa zone (travaux, usure). "
     "Au-delà de 10 ans (réglable), il faut recouper avec un autre modèle."),
    ("Travaux saisis sans date ?", '=IF(AND(Travaux>0,Date_travaux=""),"Renseigner la date des travaux","OK")',
     "Des travaux sont réactualisés depuis leur date, comme le prix d'achat : sans date, impossible de le faire."),
    ("Finesse de l'indice",
     '=IF(Choix_indice="INSEE","Indice INSEE « "&%s&" » : il ne distingue pas la commune du reste de sa zone",'
     '"Indice local, "&%s&", calé sur l\'INSEE : il suit le marché de cette zone, pas le bien lui-même")'
     % (INSEE_ZONE_F, LOC_ZONE_F),
     "Un indice suit sa zone : un bien qui a fait mieux ou moins bien n'est pas vu. L'indice "
     "local est au plus près de la commune ; l'INSEE est bien plus large : de 2021 à 2025, maisons du Finistère "
     "+13 %, indice INSEE « province » +5 %."),
    ("Écart entre les deux indices",
     '=IF(ABS(Valeur_local/Valeur_insee-1)>Seuil_indices,"Valeur avec l\'indice local "&TEXT(Valeur_local/'
     'Valeur_insee-1,"+0%;-0%")&" par rapport à l\'INSEE : voir Comparaison des indices","OK")',
     "Si les deux indices donnent des valeurs éloignées (plus de 10 %, réglable), le marché de la zone du bien "
     "s'écarte de la moyenne INSEE. L'indice local est alors le plus juste, s'il repose sur assez de paires ; à "
     "recouper avec les ventes récentes du quartier."),
]
for k, (lib, formule, expl) in enumerate(alertes):
    ligne = ALERTES_L + 1 + k
    ecrire(ca, "B%d" % ligne, lib, F, border=CADRE)
    ca.merge_cells("C%d:D%d" % (ligne, ligne))
    ecrire(ca, "C%d" % ligne, formule, F, border=CADRE, align=HAUT)
    ecrire(ca, "E%d" % ligne, expl, F_DOUX, border=CADRE, align=HAUT)
    ca.row_dimensions[ligne].height = 52
ca.column_dimensions["E"].width = 80

# ================================================================ Comparaison des indices
# (le 29/11/2026, l'ancien onglet « Sensibilité » perd ses scénarios d'écart annuel, à la demande de Benjamin :
#  il ne garde que la valeur avec chacun des indices, dont Valeur_local et Valeur_insee, utilisées par Calcul)
FEUILLE_CMP = "Comparaison des indices"
se = wb.create_sheet(FEUILLE_CMP)
for col, w in zip("ABCDEF", (44, 18, 16, 18, 18, 22)):
    se.column_dimensions[col].width = w
ecrire(se, "A1", "Comparaison des indices — la valeur avec chacun", F_TITRE)
ecrire(se, "A3", "La même formule avec chacun des indices. L'indice local suit la zone du bien ; l'INSEE, une zone "
                 "bien plus large. Pour mémoire, les ventes répétées brutes, sans calage : elles comptent comme hausse "
                 "les travaux faits entre deux ventes, d'où une valeur trop haute, surtout pour une maison.", F_DOUX)
se.merge_cells("A3:F4")
entete(se, 5, "ABCDEF", ("Indice", "Trimestre de valorisation", "Indice à l'achat", "Indice à la valorisation",
                         "Valeur (€)", "Écart avec la valeur retenue"))
for ligne, source, dernier, nom, titre in ((6, "Local", "Dernier_trim", "Valeur_local",
                                            '="Local, "&' + LOC_ZONE_F + '&", calé sur l\'INSEE"'),
                                           (7, "Insee", "Dernier_trim", "Valeur_insee", '="INSEE, "&' + INSEE_ZONE_F),
                                           (8, "Brut", "Fin_dvf", None,
                                            '="Pour mémoire : ventes répétées brutes, "&' + LOC_ZONE_F)):
    ecrire(se, "A%d" % ligne, titre, F_DOUX if source == "Brut" else F, border=CADRE, align=HAUT)
    ecrire(se, "B%d" % ligne, "=MIN(%s,%s)" % (trim("Date_valo"), dernier), F, fmt=DATE, border=CADRE)
    ecrire(se, "C%d" % ligne, "=" + indice("Trim_achat", source), F, fmt="0.0", border=CADRE)
    ecrire(se, "D%d" % ligne, "=" + indice("B%d" % ligne, source), F, fmt="0.0", border=CADRE)
    ecrire(se, "E%d" % ligne, "=Prix_achat*D{l}/C{l}+IF(Travaux>0,Travaux*D{l}/{t},0)".format(
        l=ligne, t=indice(trim("Date_travaux"), source)), F_GRAS, fmt=EUROS, border=CADRE)
    ecrire(se, "F%d" % ligne, "=E%d/Valeur_estimee-1" % ligne, F, fmt=PCT_SIGNE, border=CADRE)
    if source == "Brut":    # hors des années DVF+ (achat avant 2014) : pas de valeur brute
        for col in "CDEF":
            se["%s%d" % (col, ligne)].value = '=IFERROR(%s,"hors DVF+")' % se["%s%d" % (col, ligne)].value[1:]
    if nom:
        nommer(nom, FEUILLE_CMP, "E%d" % ligne)
    se.row_dimensions[ligne].height = 28

# ================================================================ Sources (les limites sont dans le Word)
so = wb.create_sheet("Sources")
for col, w in zip("ABCDE", (30, 46, 22, 18, 52)):
    so.column_dimensions[col].width = w
ecrire(so, "A1", "Sources — d'où vient chaque donnée", F_TITRE)
ecrire(so, "A3", "Le modèle de données", F_SOUS)
entete(so, 4, "ABCDE", ("Donnée", "Source", "Automatique ou saisie", "Mise à jour", "Remarque"), 18)
sources = [
    ("Prix et date d'achat", "Acte notarié, déjà dans le CRM", "Saisie, une seule fois", "—",
     "Prix hors frais de notaire, comme DVF."),
    ("Mode d'acquisition, travaux", "CRM, factures du client", "Saisie", "—",
     "Le mode déclenche une alerte si ce n'est pas un achat classique."),
    ("Écart local (indice utilisé : INSEE × écart local)", "DVF+ open-data du Cerema : toutes les ventes de France "
     "depuis 2014 (cerema.app.box.com/v/dvfplus-opendata, dossier csv, 1,6 Go)", "Téléchargé à la main ; calcul "
     "automatique pour tous les départements, gratuit", "Semestrielle",
     "L'outil retrouve les logements vendus deux fois (même parcelle, mêmes pièces, surface à ±3 %), calcule leur "
     "indice dans la zone du bien (commune, sinon unité urbaine, sinon département) et dans toute la zone INSEE, "
     "et en fait le rapport."),
    ("Indice INSEE (niveau de l'indice local, et comparaison)", "INSEE, API BDM : indice Notaires-Insee des logements "
     "anciens, appartements ou maisons, corrigé des variations saisonnières", "Automatique, gratuit", "Trimestrielle",
     "La série la plus fine : agglomérations de Lyon, Marseille (appartements) et Lille (maisons) ; département en "
     "Île-de-France ; appartements selon le type de commune ; maisons par région ou « province »."),
    ("Unité urbaine, type de commune", "INSEE, base des unités urbaines 2020 (fichier annuel, gratuit)",
     "Automatique, gratuit", "Annuelle", "Zone de l'indice local quand la commune a trop peu de ventes répétées ; "
     "choix de l'indice INSEE des appartements."),
]
for k, ligne_s in enumerate(sources):
    for col, t in zip("ABCDE", ligne_s):
        ecrire(so, "%s%d" % (col, 5 + k), t, F, border=CADRE, align=HAUT)
    so.row_dimensions[5 + k].height = 54
# ---------------------------------------------------------------- finitions
ordre = ["Mode d'emploi", "Saisie", "Calcul", FEUILLE_CMP, "Indice", "Sources"]
wb._sheets = [wb[n] for n in ordre]
wb.active = ordre.index("Saisie")
for ws in wb.worksheets:
    ws.sheet_view.showGridLines = False
    ws.sheet_view.tabSelected = ws.title == "Saisie"
    for pl in ws.merged_cells.ranges:   # le texte d'une cellule fusionnée doit revenir à la ligne
        ancre = ws.cell(pl.min_row, pl.min_col)
        ancre.alignment = Alignment(wrap_text=True, vertical="top", horizontal=ancre.alignment.horizontal)
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
# ---------------------------------------------------------------- textes courts (29/11/2026)
COURT = {
    ("Saisie", "C5"): "Sert à choisir la zone des indices.",
    ("Saisie", "C6"): "Appartement ou maison.",
    ("Saisie", "C7"): "Seulement pour la valeur au m².",
    ("Saisie", "C8"): "Date de l'acte, depuis 2014.",
    ("Saisie", "C9"): "Prix net vendeur, hors frais de notaire.",
    ("Saisie", "C10"): "Autre qu'un achat classique : alerte.",
    ("Saisie", "C11"): "Travaux qui augmentent la valeur.",
    ("Saisie", "C12"): "Si des travaux sont saisis.",
    ("Saisie", "C13"): "Date de la valorisation.",
    ("Saisie", "C14"): "Local (recommandé) ou INSEE.",
    ("Saisie", "C17"): "Au-delà : alerte.",
    ("Saisie", "C18"): "Écart entre les deux indices au-delà duquel alerter.",
    ("Calcul", "D5"): "Trimestre de l'achat.",
    ("Calcul", "D6"): "Trimestre de la valorisation.",
    ("Calcul", "D7"): "Onglet Indice.",
    ("Calcul", "D8"): "Onglet Indice.",
    ("Calcul", "D9"): "Indice à la valorisation ÷ indice à l'achat − 1.",
    ("Calcul", "D10"): "Prix × indice à la valorisation ÷ indice à l'achat.",
    ("Calcul", "D11"): "Si des travaux sont saisis.",
    ("Calcul", "D12"): "Travaux réactualisés depuis leur date.",
    ("Calcul", "D13"): "Prix réactualisé + travaux.",
    ("Calcul", "D14"): "Valeur ÷ surface.",
    ("Calcul", "D17"): "De l'achat à la valorisation.",
    ("Calcul", "D18"): "Valeur − prix − travaux.",
    ("Calcul", "D19"): "Rapportée à l'investissement.",
    ("Calcul", "D20"): "Par an depuis l'achat.",
    ("Calcul", "D21"): "Avec l'autre indice.",
}
simplifier(wb, COURT, a_retirer=[("Calcul", "E%d" % ALERTES_L), ("Indice", "M%d" % ENTETE_IX)])
wb.calculation.fullCalcOnLoad = True
wb.save(SORTIE)
print("ok", SORTIE)
