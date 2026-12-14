"""Construit la maquette Excel du modèle A (valeur de rendement)."""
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

# Le bien d'exemple et toutes ses données de marché, extraits de l'outil par extraire_exemple.py.
E = json.load(open(Path(__file__).resolve().parent / "exemple.json", encoding="utf-8"))
BIEN = E["bien"]
COMMUNE = BIEN["commune"]
JJ = lambda iso: "%s/%s/%s" % (iso[8:10], iso[5:7], iso[:4])      # 2026-11-26 -> 26/11/2026
EU = lambda x: format(round(x), ",").replace(",", " ")             # 1 234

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
EUROS_NEG = '#,##0" €";-#,##0" €";"-"'
EUROS_SAISIE = '#,##0" €"'
EUROS_M2 = '#,##0.00" €"'
PCT = '0.0%;-0.0%;"-"'
PCT2 = '0.00%;-0.00%;"-"'
PCT_SIGNE = '+0.00%;-0.00%;0.00%'
PCT_SIGNE1 = '+0.0%;-0.0%;0.0%'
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
    col = ref.rstrip("0123456789")
    ligne = ref[len(col):]
    wb.defined_names[nom] = DefinedName(nom, attr_text="'%s'!$%s$%s" % (feuille, col, ligne))


def plage(nom, feuille, ref):
    a, b = ref.split(":")
    ca, la = a.rstrip("0123456789"), a[len(a.rstrip("0123456789")):]
    cb, lb = b.rstrip("0123456789"), b[len(b.rstrip("0123456789")):]
    wb.defined_names[nom] = DefinedName(
        nom, attr_text="'%s'!$%s$%s:$%s$%s" % (feuille, ca, la, cb, lb))


def entete(ws, ligne, colonnes, titres, hauteur=30):
    for col, t in zip(colonnes, titres):
        ecrire(ws, "%s%d" % (col, ligne), t, F_GRAS, fill=GRIS, border=CADRE, align=HAUT)
    ws.row_dimensions[ligne].height = hauteur


# ================================================================ Mode d'emploi
me = wb.active
me.title = "Mode d'emploi"
me.column_dimensions["A"].width = 3
me.column_dimensions["B"].width = 28
me.column_dimensions["C"].width = 95
ecrire(me, "B2", "Modèle A — Valeur de rendement (ce que le bien rapporte)", F_TITRE)
ecrire(me, "B3", "Maquette de calcul · Benjamin Danielou · novembre 2026", F_DOUX)
lignes = [
    ("À QUOI SERT L'OUTIL", None),
    ("Principe", "Un bien vaut le revenu net qu'il rapporte chaque année, divisé par le rendement "
                 "que les acheteurs acceptent aujourd'hui dans la même ville pour le même type de bien."),
    ("Formule", "Valeur = revenu net annuel ÷ taux de capitalisation du marché local − travaux "
                "obligatoires si le logement est classé F ou G. Si le bail dépasse le loyer de marché, on "
                "capitalise le loyer de marché et le surplus du bail ne compte que 3 ans (durée d'un bail vide)."),
    ("Quand l'utiliser", "Pour tout bien loué ou louable, en complément du modèle DVF. En priorité pour "
                         "les biens détenus pour leur revenu, et pour discuter avec le client de "
                         "l'intérêt de garder le bien ou de l'arbitrer."),
    ("Ce qu'il apporte", "Il voit le loyer réel du bail, les charges et la taxe foncière du bien, la "
                         "loi sur le DPE (un logement G ne peut plus être loué) et les taux d'intérêt. "
                         "Il donne le rendement net du bien, comparable à l'OAT ou à une SCPI."),
    ("COMMENT IL FONCTIONNE", None),
    ("1. Saisie", "Remplir les cases jaunes de l'onglet « Saisie » : surface, pièces, loyer du bail "
                  "s'il est loué, DPE, charges et taxe foncière si elles sont connues."),
    ("2. Calcul", "L'onglet « Calcul » passe du loyer au revenu net, puis à la valeur, ligne par "
                  "ligne. Chaque formule est écrite en clair à côté de son résultat."),
    ("3. Taux", "L'onglet « Taux » calcule automatiquement le taux de capitalisation du marché "
                "local à partir des loyers (Carte des loyers) et des prix (DVF), et le compare à l'OAT."),
    ("Données", "L'onglet « Données » contient les données de marché, toutes publiques (l'outil les télécharge "
                "seul) sauf le repère de charges de copropriété, en orange ; l'onglet « Sources » "
                "dit d'où vient chaque donnée. Les limites et les pistes d'amélioration sont dans le document Word."),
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
        ("Valeur de données", F_SAISIE, None, "Texte bleu sans fond jaune : donnée importée d'une source.")):
    ecrire(me, "B%d" % r, lib, font, fill=fill)
    ecrire(me, "C%d" % r, texte)
    r += 1

# ================================================================ Saisie
sa = wb.create_sheet("Saisie")
sa.column_dimensions["A"].width = 54
sa.column_dimensions["B"].width = 34
sa.column_dimensions["C"].width = 80
ecrire(sa, "A1", "Saisie — les cases jaunes sont à remplir", F_TITRE)
ecrire(sa, "A2", "Exemple pré-rempli : un appartement vendu loué. " + BIEN["annonce"], F_DOUX)
sa.merge_cells("A2:C3")
ecrire(sa, "A4", "Le bien", F_SOUS)
ecrire(sa, "C4", "Explication", F_SOUS)
saisies = [
    (5, "Adresse du bien", BIEN["label"], None, None,
     "La maquette contient les données de marché de " + COMMUNE + " (onglet Données) ; l'outil les télécharge "
     "seul pour toute commune. " + BIEN["identification"]),
    (6, "Type de bien", BIEN["type"], None, "Type_bien",
     "Appartement ou Maison : détermine le loyer de marché et le taux utilisés."),
    (7, "Surface habitable (m²)", BIEN["surface"], "0.00", "Surface", "Surface habitable, pas la surface Carrez."),
    (8, "Nombre de pièces principales", BIEN["pieces"], NB, "Pieces",
     "Un appartement de 1 ou 2 pièces se loue plus cher au m² qu'un 3 pièces et plus."),
    (9, "Le bien est-il loué ?", BIEN["loue"], None, "Loue",
     "Oui : le loyer du bail remplace le loyer moyen de marché."),
    (10, "Loyer mensuel du bail, charges comprises (€)", BIEN["loyer_bail"], '#,##0.00" €"', "Loyer_bail",
     "Seulement si le bien est loué. Charges comprises, comme la Carte des loyers : loyer hors charges + "
     "provisions pour charges payées par le locataire."),
    (11, "Classe DPE", BIEN["dpe"], None, "DPE",
     "Celle du DPE du bien. L'outil la cherche seul à l'adresse dans les bases DPE de l'ADEME."),
    (12, "Charges de copropriété annuelles totales, appelées par le syndic (€)", BIEN["charges_copro"], EUROS_SAISIE, "Charges_copro",
     "Toutes les charges appelées, chauffage collectif compris : le locataire en rembourse la part récupérable "
     "dans le loyer charges comprises. Le modèle en tient compte (onglet Calcul, étape 5). Vide : le repère de "
     "913 € (Matera 2025). 0 pour une maison."),
    (13, "Taxe foncière annuelle (€), si connue", BIEN["taxe_fonciere"], EUROS_SAISIE, "TF_saisie",
     "Montant de l'avis de taxe foncière du client (la seule source exacte). Vide : estimation automatique "
     "à partir de données publiques (fichier REI de la DGFiP et DVF, onglet Données)."),
    (14, "Date de valorisation", datetime.fromisoformat(BIEN["date_valo"]), DATE, "Date_valo",
     "Sert à appliquer le calendrier d'interdiction de location des logements F et G."),
    (15, "Surface du terrain (m²), pour une maison", None, NB, "Terrain",
     "Comparée au terrain médian des maisons vendues dans la commune (onglet Données, section 4). Vide : le "
     "terrain moyen de la commune, sans correction. Sans objet pour un appartement."),
]
for ligne, lib, val, fmt, nom, expl in saisies:
    ecrire(sa, "A%d" % ligne, lib, F_GRAS)
    ecrire(sa, "B%d" % ligne, val, F_SAISIE, fmt=fmt, fill=JAUNE, border=CADRE,
           align=Alignment(horizontal="left", vertical="top"))
    ecrire(sa, "C%d" % ligne, expl, F_DOUX, align=HAUT)
    if nom:
        nommer(nom, "Saisie", "B%d" % ligne)
    sa.row_dimensions[ligne].height = 30

ecrire(sa, "A17", "Paramètres (à régler une fois)", F_SOUS)
parametres = [
    (18, "Vacance locative (mois sans locataire par an)", 1, "0.0", "Vacance_mois",
     "Hypothèse prudente : un mois de vacance par an entre deux locataires."),
    (19, "Frais de gestion locative (% des loyers encaissés)", 0.07, PCT, "Frais_gestion",
     "Ordre de grandeur des mandats de gestion. 0 % si le client gère lui-même."),
    (20, "Autres frais du propriétaire (% des loyers encaissés)", 0.03, PCT, "Frais_autres",
     "Assurance propriétaire non occupant, petit entretien. À calibrer sur les biens suivis."),
    (21, "Coût de rénovation pour sortir de F ou G (€/m²), si connu", None, EUROS_SAISIE, "Cout_renov_saisi",
     "Devis ou audit énergétique du bien. Vide : médiane des audits énergétiques de l'ADEME pour les logements "
     "F ou G du même type dans le département (onglet Données). L'outil la calcule seul pour chaque "
     "département."),
    (22, "Prime exigée au-dessus de l'OAT (valeur selon rendement exigé)", 0.02, PCT, "Prime_exigee",
     "Rendement supplémentaire qu'un investisseur demande à l'immobilier par rapport à l'État. "
     "Sert seulement à la « valeur selon rendement exigé »."),
    (23, "Écart de loyer au-delà duquel le bail est jugé non comparable", 0.5, PCT, "Seuil_loyer",
     "Plus de 50 % au-dessus du loyer de marché (colocation, meublé, saisonnier) : le bail est écarté. "
     "Plus de 50 % en dessous (bail ancien, location à un proche) : il est conservé, avec une alerte."),
    (24, "Bail au-dessus du marché : durée pendant laquelle le surplus compte (ans)", 3, "0", "Duree_surplus",
     "Le locataire peut partir avec un simple préavis, et le suivant paiera le loyer de marché. 3 ans : la "
     "durée d'un bail vide (loi du 6 juillet 1989). Convention : il peut partir avant ou rester plus longtemps."),
]
for ligne, lib, val, fmt, nom, expl in parametres:
    ecrire(sa, "A%d" % ligne, lib, F_GRAS)
    ecrire(sa, "B%d" % ligne, val, F_SAISIE, fmt=fmt, fill=JAUNE, border=CADRE,
           align=Alignment(horizontal="left", vertical="top"))
    ecrire(sa, "C%d" % ligne, expl, F_DOUX, align=HAUT)
    nommer(nom, "Saisie", "B%d" % ligne)
    sa.row_dimensions[ligne].height = 30
for cellule, liste in (("B6", '"Appartement,Maison"'), ("B9", '"Oui,Non"'),
                       ("B11", '"Inconnue,A,B,C,D,E,F,G"')):
    dv = DataValidation(type="list", formula1=liste, allow_blank=False)
    sa.add_data_validation(dv)
    dv.add(cellule)

# ================================================================ Données
do = wb.create_sheet("Données")
for col, w in zip("ABCDEFGHIJKLM", (16, 14, 12, 12, 11, 15, 13, 15, 11, 22, 15, 11, 22)):
    do.column_dimensions[col].width = w
ecrire(do, "A1", "Données de marché de la commune du bien — exemple : %s (INSEE %s)" % (COMMUNE, BIEN["insee"]),
       F_TITRE)
ecrire(do, "A2", "Toutes publiques sauf le repère de charges (orange) : l'outil les télécharge seul pour la commune de "
                 "chaque bien. Ici, extraites le %s." % JJ(E["extraction"]), F_DOUX)
ecrire(do, "A4", "1. Loyers et prix par segment", F_SOUS)
entete(do, 5, "ABCDEF", ("Segment", "Loyer de marché (€/m²/mois, charges comprises)",
                      "Surface de référence (m²)", "Prix médian DVF (€/m²)", "Ventes", "Période"), 45)
segments = [(m["segment"], m["loyer"], m["surface_ref"], m["prix"],
             m["ventes"], "%s – %s" % (JJ(m["debut"]), JJ(m["fin"]))) for m in E["marche"]]
for k, s in enumerate(segments):
    ligne = 6 + k
    fmts = (None, EUROS_M2, NB, EUROS, NB, None)
    for col, v, fm in zip("ABCDEF", s, fmts):
        ecrire(do, "%s%d" % (col, ligne), v, F_GRAS if col == "A" else F_SAISIE, fmt=fm, border=CADRE)
for nom, col in (("Seg_nom", "A"), ("Seg_loyer", "B"), ("Seg_surface", "C"), ("Seg_prix", "D")):
    plage(nom, "Données", "%s6:%s8" % (col, col))
ecrire(do, "A9", "Loyers : Carte des loyers 2025 (ANIL et DHUP, ministère du Logement, data.gouv.fr), loyers "
                 "d'annonce modélisés, 3e trimestre 2025. Prix : médiane des ventes DVF de la commune sur deux "
                 "ans (hors ventes sur plan), tirée du fichier DVF gratuit que le modèle par comparaison télécharge "
                 "déjà. L'outil fait ces calculs seul pour chaque commune.", F_DOUX)


ecrire(do, "A12", "2. Autres données", F_SOUS)
entete(do, 13, "ABCDE", ("Donnée", "", "", "Valeur", "Source"), 20)
do.merge_cells("A13:C13")
autres = [
    (14, "OAT 10 ans (taux sans risque)", E["oat"]["taux"], PCT2, "OAT",
     "BCE, API (taux à long terme de la France, 10 ans), moyenne du mois %s. Mise à jour automatique chaque mois."
     % E["oat"]["mois"]),
    (15, "Valeur locative cadastrale moyenne d'un logement de la commune (€/an)",
     "=%s/%s" % (round(E["rei"]["base"]), round(E["rei"]["nombre"])), EUROS, "VLC_moy",
     "DGFiP, fichier REI 2025 (data.gouv.fr, gratuit, annuel) : bases de taxe d'habitation des résidences "
     "secondaires et des logements vacants (%s €) ÷ leur nombre (%s), seuls logements dont la base est encore "
     "publiée." % (EU(E["rei"]["base"]), EU(E["rei"]["nombre"]))),
    (16, "Surface moyenne des logements vendus dans la commune (m²)", E["rei"]["surface_moy"], "0.0", "Surface_moy",
     "DVF, ventes du modèle par comparaison : %s ventes d'appartements et de maisons (hors neuf), %s."
     % (EU(E["rei"]["n_surf"]), E["rei"]["annees"])),
    (17, "Taux de taxe foncière bâtie votés, 2025", E["rei"]["taux_tfb"], PCT2, "Taux_TFB",
     "DGFiP, REI 2025 : commune + intercommunalité + syndicats et taxe spéciale d'équipement."),
    (18, "Taux de taxe d'enlèvement des ordures ménagères, 2025", E["rei"]["taux_teom"], PCT2, "Taux_TEOM",
     "DGFiP, REI 2025. Comptée car le loyer est pris charges comprises (la TEOM est récupérable sur le locataire)."),
    (19, "Taxe foncière estimée par m² et par an (€/m²)", "=VLC_moy/Surface_moy*0.5*(Taux_TFB+Taux_TEOM)",
     EUROS_M2, "TF_m2",
     "Valeur locative moyenne ÷ surface moyenne × 50 % (base de la taxe foncière) × taux votés. Données "
     "publiques uniquement : l'outil fait ce calcul seul pour chaque commune."),
    (20, "Charges de copropriété moyennes par lot (€/an)", 913, EUROS_SAISIE, "Copro_repere",
     "Baromètre Matera 2025, moyenne nationale (recherche web). Aucune source publique ne donne les charges de "
     "copropriété : seule donnée de la maquette à mettre à jour à la main. Sert au taux de marché d'un "
     "appartement type ; pour le bien, saisir les appels de charges réels."),
    (21, "Interdiction de louer un logement G", datetime(2025, 1, 1), DATE, "Date_G",
     "Loi Climat et résilience du 22 août 2021."),
    (22, "Interdiction de louer un logement F", datetime(2028, 1, 1), DATE, "Date_F", "Même loi."),
    (23, "Interdiction de louer un logement E", datetime(2034, 1, 1), DATE, "Date_E", "Même loi."),
]
for ligne, lib, val, fmt, nom, src in autres:
    do.merge_cells("A%d:C%d" % (ligne, ligne))
    ecrire(do, "A%d" % ligne, lib, F, border=CADRE)
    est_formule = isinstance(val, str) and val.startswith("=")
    ecrire(do, "D%d" % ligne, val, F if est_formule else F_SAISIE, fmt=fmt, border=CADRE)
    do.merge_cells("E%d:K%d" % (ligne, ligne))
    ecrire(do, "E%d" % ligne, src, F_DOUX, border=CADRE)
    if nom:
        nommer(nom, "Données", "D%d" % ligne)

ecrire(do, "A26", "3. Coût des travaux pour sortir un logement de F ou G — %s (audits énergétiques ADEME)"
       % E["renov"]["Appartement"]["zone"], F_SOUS)
entete(do, 27, "ABCDEFG", ("Type de logement", "Audits partant de F ou G", "1er quartile (€/m²)", "Médiane (€/m²)",
                           "3e quartile (€/m²)", "La première étape mène en E / D / C ou mieux",
                           "Période des audits"), 45)
renov = [(t, r["n"], r["q1"], r["mediane"], r["q3"],
          "%d %% / %d %% / %d %%" % (100 * r["E"], 100 * r["D"], 100 * r["C_ou_mieux"]),
          "%s – %s" % (JJ(r["debut"]), JJ(r["fin"]))) for t, r in E["renov"].items()]
for k, s in enumerate(renov):
    for col, v, fm in zip("ABCDEFG", s, (None, NB, EUROS_M2, EUROS_M2, EUROS_M2, None, None)):
        ecrire(do, "%s%d" % (col, 28 + k), v, F_GRAS if col == "A" else F_SAISIE, fmt=fm, border=CADRE)
for nom, col in (("Renov_types", "A"), ("Renov_q1", "C"), ("Renov_med", "D"), ("Renov_q3", "E")):
    plage(nom, "Données", "%s28:%s29" % (col, col))
ecrire(do, "A30", "Source : ADEME, open data des audits énergétiques des logements (API gratuite, toute la France, "
                  "mise à jour chaque semaine). Depuis 2023, vendre une maison classée F ou G impose un audit : "
                  "l'auditeur chiffre un scénario de travaux par étapes, dont la première sort le logement de F ou G. "
                  "Pour chaque audit qui part de F ou G : coût cumulé de cette première étape ÷ surface habitable ; on "
                  "retient la médiane du département. L'outil fait ce calcul seul pour le département du bien (la "
                  "région s'il y a moins de 30 audits).", F_DOUX)
do.merge_cells("A30:M32")
for ligne, lib, val, fmt, nom, src in (
        (33, "Type de logement retenu pour les audits", '=IF(Type_bien="Maison","Maison","Appartement")', None,
         "Type_audit", "Une maison se compare aux audits de maisons ; un appartement, aux audits d'appartements."),
        (34, "Coût de rénovation retenu pour le bien (€/m²)",
         "=IF(N(Cout_renov_saisi)>0,Cout_renov_saisi,INDEX(Renov_med,MATCH(Type_audit,Renov_types,0)))", EUROS_M2,
         "Cout_renov", "Le coût saisi (devis ou audit du bien) s'il existe ; sinon la médiane des audits du "
                       "département pour ce type de logement.")):
    do.merge_cells("A%d:C%d" % (ligne, ligne))
    ecrire(do, "A%d" % ligne, lib, F, border=CADRE)
    ecrire(do, "D%d" % ligne, val, F, fmt=fmt, border=CADRE)
    do.merge_cells("E%d:K%d" % (ligne, ligne))
    ecrire(do, "E%d" % ligne, src, F_DOUX, border=CADRE)
    nommer(nom, "Données", "D%d" % ligne)

# Section 4 : ce que le terrain ajoute au prix d'une maison dans la commune
VT = E.get("terrain") or {"c": 0, "se": 0, "ventes": 0, "terrain_median": 0, "debut": "", "fin": "", "mesurable": False}
ecrire(do, "A37", "4. Ce que le terrain ajoute au prix d'une maison — %s (ventes DVF de maisons)" % COMMUNE, F_SOUS)
entete(do, 38, "ABCDE", ("Donnée", "", "", "Valeur", "Source et explication"), 20)
do.merge_cells("A38:C38")
for ligne, lib, val, fmt, nom, src in (
        (39, "Ventes de maisons avec terrain (5 ans)", VT["ventes"], NB, "Terrain_ventes",
         "DVF, ventes du modèle par comparaison : maisons de 30 à 400 m² habitables, terrain de 50 à 20 000 m², hors neuf, "
         "%s – %s." % (JJ(VT["debut"]) if VT["debut"] else "—", JJ(VT["fin"]) if VT["fin"] else "—")),
        (40, "Terrain médian des maisons vendues (m²)", VT["terrain_median"], NB, "Terrain_med",
         "Le terrain que contient déjà le prix médian des maisons de la commune, donc le taux de marché."),
        (41, "Élasticité du prix au terrain (c)", VT["c"], "0.000", "Terrain_c",
         "Régression sur ces ventes : log(prix) = a + b × log(surface habitable) + c × log(terrain) + effet de "
         "l'année. Un terrain deux fois plus grand fait monter le prix de 2^c − 1, à surface habitable égale. "
         "Plafonnée à %s par prudence (un grand terrain va souvent avec un meilleur quartier)." % E["terrain_c_max"]),
        (42, "Un terrain deux fois plus grand fait monter le prix de", "=2^Terrain_c-1", PCT, None,
         "Lecture de l'élasticité."),
        (43, "Effet du terrain mesurable dans la commune ?", "Oui" if VT["mesurable"] else "Non", None,
         "Terrain_mesurable", "Oui si l'élasticité est positive et nettement supérieure à son incertitude (plus de "
         "deux écarts-types ; ici %.3f ± %.3f) et s'il y a au moins 30 ventes. Sinon, pas de correction."
         % (VT["c"], VT["se"])),
        (44, "Facteur appliqué au revenu capitalisé du bien",
         '=IF(AND(Type_bien="Maison",N(Terrain)>0,Terrain_mesurable="Oui"),MIN(MAX(Terrain/Terrain_med,%s),%s)'
         '^Terrain_c,1)' % tuple(E["terrain_rapport"]), "0.000", "Facteur_terrain",
         "(Terrain du bien ÷ terrain médian)^c. Le rapport des terrains est borné entre %s et %s : au-delà de 10 fois "
         "le terrain médian, le terrain en plus ne compte plus. 1 pour un appartement ou sans terrain saisi."
         % tuple(E["terrain_rapport"]))):
    do.merge_cells("A%d:C%d" % (ligne, ligne))
    ecrire(do, "A%d" % ligne, lib, F, border=CADRE)
    est_formule = isinstance(val, str) and val.startswith("=")
    ecrire(do, "D%d" % ligne, val, F if est_formule else F_SAISIE, fmt=fmt, border=CADRE)
    do.merge_cells("E%d:K%d" % (ligne, ligne))
    ecrire(do, "E%d" % ligne, src, F_DOUX, border=CADRE)
    do.row_dimensions[ligne].height = 30
    if nom:
        nommer(nom, "Données", "D%d" % ligne)

# ================================================================ Taux
ta = wb.create_sheet("Taux")
for col, w in zip("ABCDE", (52, 16, 16, 16, 60)):
    ta.column_dimensions[col].width = w
ecrire(ta, "A1", "Taux — quel rendement les acheteurs acceptent-ils dans la commune ? (%s)" % COMMUNE, F_TITRE)
ecrire(ta, "A2", "On applique au logement type de chaque segment la même vacance et les mêmes frais en % que pour le "
                 "bien (onglet Saisie), les charges de copropriété du repère et la taxe foncière estimée au m², puis "
                 "on divise son revenu net par son prix médian DVF. Le résultat est le taux de capitalisation du "
                 "marché local.", F_DOUX)
ta.merge_cells("A2:E3")
entete(ta, 5, "ABCDE", ("Logement type", "T1-T2", "T3 et plus", "Maison", "Ce que fait la ligne"), 20)
cols = {"B": 6, "C": 7, "D": 8}  # ligne du segment dans Données
lignes_taux = [
    (6, "Surface de référence (m²)", "='Données'!C%d", NB, F_LIEN, "Surface du logement type de la Carte des loyers, pas celle du bien : "
     "la surface du bien sert à son loyer et à ses charges."),
    (7, "Loyer de marché (€/m²/mois, charges comprises)", "='Données'!B%d", EUROS_M2, F_LIEN, "Carte des loyers 2025."),
    (8, "Prix médian (€/m²)", "='Données'!D%d", EUROS, F_LIEN,
     "Médiane des ventes DVF de la commune sur deux ans (onglet Données)."),
    (9, "Loyer annuel (€)", "={c}7*{c}6*12", EUROS, F, "Loyer au m² × surface × 12."),
    (10, "Loyers encaissés après vacance (€)", "={c}9*(1-Vacance_mois/12)", EUROS, F, "Moins les mois sans locataire."),
    (11, "Après frais de gestion et autres frais (€)", "={c}10*(1-Frais_gestion-Frais_autres)", EUROS, F,
     "Mêmes pourcentages que pour le bien."),
    (12, "Charges de copropriété (€)", '=IF({c}$5="Maison",0,Copro_repere)', EUROS, F,
     "Moyenne par lot pour un appartement, 0 pour une maison."),
    (13, "Taxe foncière (€)", "=TF_m2*{c}6", EUROS, F, "Estimation publique au m² (REI DGFiP, DVF) × surface."),
    (14, "Revenu net annuel (€)", "={c}11-{c}12-{c}13", EUROS, F_GRAS, ""),
    (15, "Prix du logement type (€)", "={c}8*{c}6", EUROS, F, "Prix médian au m² × surface."),
    (16, "TAUX DE CAPITALISATION DU MARCHÉ LOCAL", "={c}14/{c}15", PCT2, F_RESULTAT, "Revenu net ÷ prix."),
    (17, "Pour comparaison : rendement brut", "={c}9/{c}15", PCT2, F, "Loyer annuel ÷ prix, avant tout frais."),
    (18, "Écart avec l'OAT 10 ans", "={c}16-OAT", PCT_SIGNE, F_GRAS,
     "Négatif : le logement rapporte moins que l'État sans risque."),
]
for col in cols:
    pass
for ligne, lib, formule, fmt, font, expl in lignes_taux:
    ecrire(ta, "A%d" % ligne, lib, F_GRAS if ligne in (14, 16, 18) else F, border=CADRE)
    for col, lseg in cols.items():
        if "%d" in formule:
            f = formule.replace("%d", str(lseg))
        else:
            f = formule.format(c=col)
        ecrire(ta, "%s%d" % (col, ligne), f, font, fmt=fmt, border=CADRE, align=DROITE,
               fill=BLEU_CLAIR if ligne == 16 else None)
    ecrire(ta, "E%d" % ligne, expl, F_DOUX, border=CADRE, align=HAUT)
plage("Taux_marche", "Taux", "B16:D16")
plage("Taux_segments", "Taux", "B5:D5")

ecrire(ta, "A21", "Comment le lire", F_SOUS)
lecture = [
    "Si la ligne 18 est négative, un logement loué rapporte net moins que l'OAT 10 ans dans la commune : les "
    "acheteurs paient pour habiter (résidence principale) ou parient sur une hausse des prix, pas pour le revenu.",
    "Pour un client investisseur, c'est un signal : à ce prix, le bien rapporte moins qu'une obligation "
    "d'État sans risque. Le modèle A permet de poser la question « garder ou arbitrer ».",
]
for k, t in enumerate(lecture):
    ta.merge_cells("A%d:E%d" % (22 + k, 22 + k))
    ecrire(ta, "A%d" % (22 + k), t, F, align=HAUT)
    ta.row_dimensions[22 + k].height = 30

# ================================================================ Calcul
ca = wb.create_sheet("Calcul")
ca.column_dimensions["A"].width = 5
ca.column_dimensions["B"].width = 50
ca.column_dimensions["C"].width = 22
ca.column_dimensions["D"].width = 80
ecrire(ca, "A1", "Calcul — du loyer à la valeur, ligne par ligne", F_TITRE)
ecrire(ca, "A2", "Ne rien modifier ici : tout se règle dans l'onglet « Saisie ».", F_DOUX)
entete(ca, 4, "ABCD", ("N°", "Étape", "Résultat", "Ce que fait la formule"), 18)
etapes = [
    (5, 1, "Segment de la Carte des loyers",
     '=IF(Type_bien="Maison","Maison",IF(Pieces<=2,"T1-T2","T3 et plus"))', None, F, "Segment",
     "Maison, petit appartement (1-2 pièces) ou grand appartement (3 pièces et plus)."),
    (6, 2, "Loyer de marché (€/m²/mois, charges comprises)",
     "=INDEX(Seg_loyer,MATCH(Segment,Seg_nom,0))", EUROS_M2, F, "Loyer_m2",
     "Lu dans l'onglet Données pour le segment du bien. Charges comprises : il contient les charges d'un "
     "logement ordinaire, pas un chauffage collectif."),
    (7, 3, "Charges de copropriété d'un logement type (€/an)", '=IF(Type_bien="Maison",0,Copro_repere)',
     EUROS, F, "Copro_type_bien",
     "Repère (onglet Données), le même que pour le taux de marché. 0 pour une maison."),
    (8, 4, "Charges de copropriété du bien (€/an)", '=IF(Charges_copro="",Copro_type_bien,Charges_copro)',
     EUROS, F, "Charges_bien", "Celles saisies ; le repère si la case est vide."),
    (9, 5, "Loyer du bail ramené aux charges types (€/mois)",
     '=IF(AND(Loue="Oui",N(Loyer_bail)>0),Loyer_bail-(Charges_bien-Copro_type_bien)/12,0)', EUROS, F,
     "Bail_comparable",
     "Bail charges comprises − (charges du bien − charges types) ÷ 12. Un bien à chauffage collectif a un loyer "
     "charges comprises plus élevé parce que le locataire rembourse ce chauffage : c'est ce loyer corrigé qu'on "
     "compare au loyer de marché (étapes 6, 7 et 16)."),
    (10, 6, "Loyer mensuel retenu (€, charges comprises)",
     '=IF(AND(Loue="Oui",N(Loyer_bail)>0,Bail_comparable/Surface<=Loyer_m2),Loyer_bail,Loyer_m2*Surface)',
     EUROS, F, "Loyer_mensuel",
     "Le loyer du bail s'il est au niveau du marché ou en dessous (il engage l'acheteur) ; sinon le loyer "
     "de marché × surface. Un bail au-dessus du marché ajoute son surplus aux étapes 16 et 17."),
    (11, 7, "Origine du loyer",
     '=IF(AND(Loue="Oui",N(Loyer_bail)>0),IF(Bail_comparable/Surface>Loyer_m2*(1+Seuil_loyer),'
     '"Marché (loyer du bail écarté : non comparable)",IF(Bail_comparable/Surface>Loyer_m2,'
     '"Marché, plus le surplus du bail compté "&Duree_surplus&" ans","Bail")),"Marché (moyenne de la commune)")',
     None, F, "Origine_loyer",
     "À lire avant d'utiliser la valeur."),
    (12, 8, "Loyer annuel (€)", "=Loyer_mensuel*12", EUROS, F, "Loyer_annuel", "Loyer mensuel × 12."),
    (13, 9, "− Vacance locative (€)", "=-Loyer_annuel*Vacance_mois/12", EUROS_NEG, F, "Vacance_eur",
     "Mois sans locataire, réglés dans les paramètres."),
    (14, 10, "− Frais de gestion et autres frais (€)",
     "=-(Loyer_annuel+Vacance_eur)*(Frais_gestion+Frais_autres)", EUROS_NEG, F, "Frais_eur",
     "Pourcentage des loyers réellement encaissés."),
    (15, 11, "− Charges de copropriété (€)", '=-IF(Origine_loyer="Bail",Charges_bien,Copro_type_bien)', EUROS_NEG,
     F, "Copro_eur",
     "Avec le loyer du bail : les charges réelles du bien (le bail charges comprises en rembourse la part "
     "récupérable). Avec le loyer de marché : les charges types, comme pour le taux, car ce loyer ne contient "
     "que des charges ordinaires ; le surplus de charges du bien serait remboursé par un locataire."),
    (16, 12, "− Taxe foncière (€)", "=-IF(N(TF_saisie)>0,TF_saisie,TF_m2*Surface)", EUROS_NEG, F, "TF_eur",
     "Montant de l'avis s'il est saisi ; sinon estimation au m² × surface, calculée avec des données "
     "publiques (valeur locative moyenne du fichier REI de la DGFiP, surfaces DVF, taux votés : onglet Données)."),
    (17, 13, "REVENU NET ANNUEL (€)", "=Loyer_annuel+Vacance_eur+Frais_eur+Copro_eur+TF_eur", EUROS,
     F_GRAS, "Revenu_net", "Ce qui reste au propriétaire chaque année, avant impôt et crédit, au loyer de "
     "l'étape 6."),
    (18, 14, "Taux de capitalisation du marché local",
     "=INDEX(Taux_marche,MATCH(Segment,Taux_segments,0))", PCT2, F_LIEN, "Taux_cap",
     "Repris de l'onglet Taux : c'est le taux du marché de la commune, calculé sur un logement type du "
     "segment (surface de référence de la Carte des loyers : 37, 72 ou 92 m²), pas sur le bien. La surface "
     "du bien sert à son loyer."),
    (19, 15, "Revenu net capitalisé (€)", "=Revenu_net/Taux_cap", EUROS, F, "Valeur_capitalisee",
     "Revenu net ÷ taux. Avec un bail au-dessus du marché, c'est la valeur au loyer de marché."),
    (20, 16, "+ Surplus annuel d'un bail au-dessus du marché (€/an)",
     '=IF(AND(Loue="Oui",N(Loyer_bail)>0,Bail_comparable/Surface>Loyer_m2,'
     'Bail_comparable/Surface<=Loyer_m2*(1+Seuil_loyer)),'
     '(Bail_comparable-Loyer_m2*Surface)*12*(1-Vacance_mois/12)*(1-Frais_gestion-Frais_autres),0)',
     EUROS, F, "Surplus_bail",
     "(Bail ramené aux charges types − loyer de marché) × 12, après vacance et frais. La copropriété et la "
     "taxe foncière sont les mêmes des deux côtés. 0 sans bail, ou si le bail est sous le marché ou écarté."),
    (21, 17, "+ Surplus compté sur la durée d'un bail (€)", "=Surplus_bail*Duree_surplus", EUROS, F,
     "Valeur_surplus",
     "Le locataire peut partir avec un simple préavis, et le suivant paiera le loyer de marché : le surplus "
     "ne compte que pendant la durée réglée dans les paramètres (3 ans, un bail vide), et non pour toujours."),
    (22, 18, "Valeur de rendement avant travaux (€)", "=Valeur_capitalisee+Valeur_surplus", EUROS, F,
     "Valeur_avant", "Revenu net capitalisé + surplus du bail."),
    (23, 19, "± Terrain d'une maison (€)", "=Valeur_capitalisee*(Facteur_terrain-1)", EUROS, F, "Terrain_eur",
     "Maison dont le terrain est saisi : revenu capitalisé × (facteur du terrain − 1), voir l'onglet Données, "
     "section 4. Le prix des maisons de la commune, donc le taux de marché, contient déjà leur terrain médian : on "
     "ne corrige que l'écart du bien à ce terrain médian. 0 pour un appartement."),
    (24, 20, "− Travaux obligatoires (logement F ou G) (€)",
     '=-IF(OR(DPE="F",DPE="G"),Cout_renov*Surface,0)', EUROS_NEG, F, "Travaux_eur",
     "Classe F ou G : coût de rénovation au m² × surface ; coût saisi (devis, audit du bien), sinon médiane des "
     "audits énergétiques ADEME du département (onglet Données). La loi Climat interdit de louer un G depuis "
     "2025 et un F à partir de 2028 : pour continuer à toucher le loyer, l'acheteur doit faire les travaux, et "
     "il les déduit du prix. Classe E : alerte seulement (2034). Classes A à D : rien. Pas de majoration pour "
     "un bon DPE : voir l'onglet DPE."),
    (25, 21, "VALEUR ESTIMÉE (€)", "=Valeur_avant+Terrain_eur+Travaux_eur", EUROS, F_RESULTAT, "Valeur_estimee",
     "Valeur de rendement ± terrain − travaux obligatoires."),
    (26, 22, "Soit, au m² (€/m²)", "=Valeur_estimee/Surface", EUROS, F, None,
     "Pour comparer avec les autres modèles."),
]
for ligne, n, lib, formule, fmt, font, nom, expl in etapes:
    fort = n in (13, 21)
    ecrire(ca, "A%d" % ligne, n, F, border=CADRE)
    ecrire(ca, "B%d" % ligne, lib, F_GRAS if fort else F, border=CADRE)
    ecrire(ca, "C%d" % ligne, formule, font, fmt=fmt, border=CADRE, align=DROITE,
           fill=BLEU_CLAIR if n == 21 else None)
    ecrire(ca, "D%d" % ligne, expl, F_DOUX, border=CADRE, align=HAUT)
    if nom:
        nommer(nom, "Calcul", "C%d" % ligne)

# Revenu net du bail tel quel, avec les charges réelles du bien (pour le rendement réel et la valeur « bail »)
NET_BAIL = "(Loyer_bail*12*(1-Vacance_mois/12)*(1-Frais_gestion-Frais_autres)-Charges_bien+TF_eur)"
ecrire(ca, "B28", "Ce que la valeur dit au conseiller", F_SOUS)
infos = [
    (29, "Rendement net du bien (bail ÷ valeur au loyer de marché)",
     '=IF(AND(Loue="Oui",N(Loyer_bail)>0),' + NET_BAIL + '/Valeur_loyer_marche,Revenu_net/Valeur_estimee)', PCT2,
     "Rendement_net",
     "Avec un bail : revenu net du bail (charges réelles du bien) ÷ valeur du bien au loyer de marché, ce qu'il "
     "rapporte vraiment par rapport à ce qu'il vaut. (Le diviser par la valeur retenue redonnerait toujours le "
     "taux de marché.) Sans bail : égal au taux de marché par construction, information sur la commune."),
    (30, "OAT 10 ans", "=OAT", PCT2, None, "Placement sans risque de référence."),
    (31, "Valeur selon rendement exigé (OAT + prime) (€)",
     "=Revenu_net/(OAT+Prime_exigee)+Valeur_surplus+Travaux_eur", EUROS, "Valeur_invest",
     "Prix maximal pour un investisseur qui exige l'OAT + la prime réglée dans les paramètres (surplus du bail "
     "compris) : une valeur théorique, pas une valeur de marché."),
    (32, "Valeur au loyer de marché : même calcul avec le loyer de la Carte des loyers (€)",
     "=(Loyer_m2*Surface*12*(1-Vacance_mois/12)*(1-Frais_gestion-Frais_autres)-Copro_type_bien+TF_eur)/Taux_cap"
     "*Facteur_terrain+Travaux_eur",
     EUROS, "Valeur_loyer_marche",
     "Même calcul avec le loyer de marché et les charges types : la référence si le bail n'est pas comparable. "
     "Ce n'est pas une comparaison avec les ventes (ligne 34)."),
    (33, "Valeur avec le loyer du bail capitalisé tel quel (€)",
     '=IF(AND(Loue="Oui",N(Loyer_bail)>0),' + NET_BAIL + '/Taux_cap*Facteur_terrain+Travaux_eur,"sans objet")',
     EUROS, "Valeur_loyer_bail",
     "Le bail compté pour toujours, avec les charges réelles du bien. C'est la valeur retenue si le bail est au "
     "niveau du marché ou en dessous ; au-dessus, pour information seulement."),
    (34, "Pour comparaison : ventes DVF de la commune (prix médian × surface) (€)",
     "=INDEX('Taux'!$B$8:$D$8,MATCH(Segment,Taux_segments,0))*Surface", EUROS, "Repere_DVF",
     # Égale à la ligne 31 par construction pour une maison sans taxe foncière saisie ni travaux F/G : on le dit.
     '=IF(ABS(Valeur_loyer_marche-Repere_DVF)<1,"Égale à la valeur au loyer de marché (ligne 32), par '
     'construction : le taux de marché vient de ce même prix médian, et le revenu du bien est "&"proportionnel à '
     'sa surface, comme celui du logement type (pas de charges de copropriété, taxe foncière estimée au m²). Seul '
     'l\'écart de la ligne 35 "&"renseigne.","Prix médian DVF du segment du bien dans la commune (onglet Données) '
     '× surface. Repère de ventes réelles de logements libres, pas le modèle par comparaison (ventes "&"de la rue ou du '
     'quartier).")'),
    (35, "Écart du modèle A avec ce repère", "=Valeur_estimee/Repere_DVF-1", PCT_SIGNE1, None,
     "Un écart important vient en général du loyer (bail sous le marché d'un bien vendu loué, loyer moyen de la "
     "commune) ou des travaux F/G."),
]
for ligne, lib, formule, fmt, nom, expl in infos:
    ecrire(ca, "B%d" % ligne, lib, F, border=CADRE)
    ecrire(ca, "C%d" % ligne, formule, F_LIEN if formule == "=OAT" else F, fmt=fmt, border=CADRE, align=DROITE)
    ecrire(ca, "D%d" % ligne, expl, F_DOUX, border=CADRE, align=HAUT)
    if nom:
        nommer(nom, "Calcul", "C%d" % ligne)

ecrire(ca, "B38", "Alertes", F_SOUS)
alertes = [
    (39, "Origine du loyer",
     '=IF(Origine_loyer="Bail","OK : loyer du bail (au niveau du marché ou en dessous)",'
     'IF(AND(Loue="Oui",N(Loyer_bail)>0),IF(Bail_comparable/Surface>Loyer_m2*(1+Seuil_loyer),"Loyer du bail '
     'écarté (non comparable au marché) : loyer de marché de la Carte des loyers retenu","Bail au-dessus du '
     'marché : loyer de marché capitalisé, surplus du bail compté "&Duree_surplus&" ans"),"Loyer moyen de la '
     'commune : il ne distingue pas les quartiers. Un bien bien placé est sous-évalué, un bien mal placé '
     'surévalué."))'),
    (40, "DPE et interdiction de louer",
     '=IF(DPE="Inconnue","DPE inconnu : aucune vérification possible, à demander au client",'
     'IF(DPE="G",IF(Date_valo>=Date_G,"G : location interdite depuis le 01/01/2025, coût des travaux déduit",'
     '"G : location interdite au 01/01/2025, coût des travaux déduit"),'
     'IF(DPE="F",IF(Date_valo>=Date_F,"F : location interdite depuis le 01/01/2028, coût des travaux déduit",'
     '"F : location interdite à partir du 01/01/2028, coût des travaux déduit"),'
     'IF(DPE="E","E : location interdite à partir du 01/01/2034, à anticiper","OK"))))'),
    (41, "Taxe foncière",
     '=IF(N(TF_saisie)>0,"OK : montant de l\'avis","Estimée à partir de données publiques (REI de la '
     'DGFiP, DVF) : à remplacer par le montant de l\'avis de taxe foncière du client")'),
    (42, "Rendement net face à l'OAT",
     '=IF(AND(Loue="Oui",N(Loyer_bail)>0),IF(Rendement_net<OAT,"Avec son loyer réel, le bien rapporte moins '
     'que l\'OAT sans risque, rapporté à sa valeur au loyer de marché : sujet à aborder avec le client '
     '(garder ou arbitrer)","Avec son loyer réel, le bien rapporte plus que l\'OAT, rapporté à sa valeur '
     'au loyer de marché"),IF(Rendement_net<OAT,"Au loyer de marché, ce type de bien rapporte '
     'moins que l\'OAT dans la commune : marché local cher par rapport aux obligations","Au loyer de marché, '
     'ce type de bien rapporte plus que l\'OAT dans la commune"))'),
    (43, "Loyer du bail comparable au marché ?",
     '=IF(OR(Loue<>"Oui",N(Loyer_bail)=0),"Sans objet : pas de loyer de bail saisi",'
     'IF(Bail_comparable/Surface>Loyer_m2*(1+Seuil_loyer),"Loyer du bail très au-dessus du marché (colocation, '
     'meublé, location saisonnière, sous-location ?) : non comparable au taux de marché. Le modèle retient '
     'le loyer de marché de la Carte des loyers (ANIL, DHUP). Avec le loyer du bail, la valeur serait de "'
     '&FIXED(Valeur_loyer_bail,0)&" €, non retenue",'
     'IF(Bail_comparable/Surface>Loyer_m2,"Loyer du bail (ramené aux charges types) "'
     '&FIXED((Bail_comparable/Surface/Loyer_m2-1)*100,0)&" % au-dessus du marché : le locataire peut partir avec '
     'un simple préavis. Surplus de revenu net de "&FIXED(Surplus_bail,0)&" €/an compté "&Duree_surplus&" ans. '
     'Si ce surplus durait toujours, la valeur serait de "&FIXED(Valeur_loyer_bail,0)&" €, non retenue",'
     'IF(Bail_comparable/Surface<Loyer_m2*(1-Seuil_loyer),"Loyer du bail très en dessous du marché (bail ancien, '
     'location à un proche ?) : valeur d\'un bien occupé à ce loyer. Au loyer de marché (Carte des loyers), '
     'elle serait de "&FIXED(Valeur_loyer_marche,0)&" €","OK : loyer du bail (ramené aux charges types) au niveau '
     'du marché ou en dessous, conservé"))))'),
    (44, "Terrain de la maison",
     '=IF(Type_bien<>"Maison","Sans objet (appartement)",IF(N(Terrain)=0,"Terrain non saisi : celui des maisons '
     'vendues dans la commune (médiane "&FIXED(Terrain_med,0)&" m²), sans correction",IF(Terrain_mesurable<>"Oui",'
     '"Effet du terrain non mesurable dans la commune : pas de correction",IF(Terrain>4*Terrain_med,"Terrain plus '
     'de 4 fois plus grand que la médiane : s\'il est constructible ou divisible, ce potentiel n\'est pas vu",'
     '"OK : correction de "&FIXED((Facteur_terrain-1)*100,1)&" %"))))'),
]
for ligne, lib, formule in alertes:
    ecrire(ca, "B%d" % ligne, lib, F, border=CADRE)
    ca.merge_cells("C%d:D%d" % (ligne, ligne))
    ecrire(ca, "C%d" % ligne, formule, F, border=CADRE, align=HAUT)
    ca.row_dimensions[ligne].height = 28

EXPLICATIONS = {
    39: "Le loyer vient-il du bail du client, de la moyenne de la commune, ou le bail a-t-il été écarté ? La "
        "moyenne (Carte des loyers) est la même dans toute la ville : elle sous-évalue un bien bien placé et "
        "surévalue un bien mal placé. Bail au niveau du marché ou en dessous : OK. Bail au-dessus : le loyer de "
        "marché est capitalisé et le surplus du bail ne compte que sur la durée d'un bail.",
    40: "La loi Climat interdit de louer un logement G depuis 2025, F en 2028, E en 2034. Pour F et G, le "
        "coût des travaux est déduit de la valeur (sans eux, plus de loyer) ; pour E, simple avertissement. "
        "Pas de majoration pour A à D : le loyer de marché ne dépend pas de l'étiquette. « Inconnue » : aucun DPE "
        "trouvé, à demander au client.",
    41: "La taxe foncière réduit le revenu net. La taxe d'un bien précis n'est pas publique (secret fiscal) : "
        "sans l'avis du client, elle est estimée avec des données publiques (valeur locative moyenne d'un "
        "logement de la commune dans le fichier REI de la DGFiP, surface moyenne DVF, taux votés). C'est un "
        "ordre de grandeur : il faut la remplacer par le montant de l'avis.",
    42: "Avec un bail, on compare ce que le bien rapporte vraiment (revenu net du bail ÷ valeur au loyer de marché) à "
        "l'OAT : en dessous, le client gagnerait plus en vendant et en réinvestissant, c'est un sujet de "
        "conseil. Sans bail, le rendement est par construction le taux de marché : l'alerte parle alors du "
        "marché de la commune, pas du bien.",
    43: "Le bail est comparé au marché une fois ramené aux charges types (étape 5) : un chauffage collectif gonfle "
        "le loyer charges comprises sans enrichir le propriétaire. Trois cas. Au-delà du seuil (+50 %) : "
        "colocation, meublé, location saisonnière ou sous-location, plus coûteux et plus risqués : bail écarté. "
        "Entre le loyer de marché et le seuil : le locataire peut partir avec un simple préavis et le suivant "
        "paiera le loyer de marché ; le surplus ne compte que 3 ans. Au niveau du marché ou en dessous : bail "
        "conservé, il engage l'acheteur.",
    44: "Le prix d'une maison comprend son terrain. Le taux de marché vient des maisons vendues dans la commune, "
        "avec leur terrain médian : une maison sur un terrain plus grand vaut plus, sur un plus petit moins. La "
        "correction suit ce que les ventes de la commune montrent (onglet Données, section 4). Un terrain "
        "constructible ou divisible vaut bien plus qu'un jardin : ce potentiel n'est pas vu.",
}

ecrire(ca, "E%d" % (min(EXPLICATIONS) - 1), "Ce que l'alerte veut dire", F_GRAS)
ca.column_dimensions["E"].width = 80
for ligne, texte in EXPLICATIONS.items():
    ecrire(ca, "E%d" % ligne, texte, F_DOUX, border=CADRE, align=HAUT)
    ca.row_dimensions[ligne].height = 52

# ================================================================ Sources (les limites sont dans le Word)
so = wb.create_sheet("Sources")
for col, w in zip("ABCDE", (30, 46, 22, 18, 52)):
    so.column_dimensions[col].width = w
ecrire(so, "A1", "Sources — d'où vient chaque donnée", F_TITRE)
ecrire(so, "A3", "Le modèle de données", F_SOUS)
entete(so, 4, "ABCDE", ("Donnée", "Source", "Automatique ou saisie", "Mise à jour", "Remarque"), 18)
sources = [
    ("Loyer de marché par segment", "Carte des loyers (ANIL, DHUP), fichier annuel sur data.gouv.fr",
     "Automatique", "Annuelle", "Loyers d'annonce, charges comprises, une valeur par commune et par segment."),
    ("Prix médian par segment", "DVF (DGFiP) : fichier géolocalisé d'Etalab, déjà téléchargé par le modèle "
     "par comparaison", "Automatique, gratuit", "Semestrielle", "Toutes les communes sauf l'Alsace-Moselle et Mayotte."),
    ("Charges de copropriété (repère)", "Baromètre Matera 2025 (recherche web)", "Saisie, à la main",
     "Annuelle", "Pas de source publique. Pour le bien, saisir les appels de charges réels."),
    ("OAT 10 ans", "Banque centrale européenne, API (taux à long terme, 10 ans)", "Automatique",
     "Mensuelle", "Moyenne d'octobre 2026 : 4,89 %."),
    ("Classe DPE", "ADEME, API DPE logements", "Automatique, à confirmer", "Hebdomadaire",
     "Le bien n'a pas toujours de DPE en base ; plusieurs DPE possibles par immeuble."),
    ("Taxe foncière (estimation)", "DGFiP, fichier REI (valeurs locatives moyennes et taux votés, toutes les "
     "communes) et surfaces DVF", "Automatique, gratuit", "Annuelle",
     "La taxe d'un bien précis n'est pas publique (secret fiscal) : seul l'avis du client la donne exactement."),
    ("Loyer du bail, charges, taxe foncière du bien", "Client (bail, appels de charges, avis d'imposition)",
     "Saisie", "À chaque changement", "Souvent déjà dans le CRM."),
    ("Coût des travaux pour sortir de F ou G", "ADEME, API des audits énergétiques des logements (open data)",
     "Automatique, gratuit", "Hebdomadaire", "Médiane du coût de la première étape de travaux des audits partant "
     "de F ou G, par département et type de logement. Devis ou audit du bien s'il existe."),
    ("Valeur du terrain d'une maison", "DVF : ventes de maisons de la commune (5 ans), régression du prix sur la "
     "surface habitable et le terrain", "Automatique, gratuit", "Semestrielle",
     "Corrige l'écart entre le terrain du bien et le terrain médian des maisons vendues dans la commune."),
    ("Vacance, frais, prime exigée, durée du surplus d'un bail", "Paramètres",
     "Réglés une fois", "—", "Hypothèses écrites et modifiables dans l'onglet Saisie."),
]
for k, s in enumerate(sources):
    for col, t in zip("ABCDE", s):
        ecrire(so, "%s%d" % (col, 5 + k), t, F, border=CADRE, align=HAUT)
    so.row_dimensions[5 + k].height = 30


# ---------------------------------------------------------------- finitions
ordre = ["Mode d'emploi", "Saisie", "Calcul", "Taux", "Données", "Sources"]
wb._sheets = [wb[n] for n in ordre]
wb.active = ordre.index("Saisie")
for ws in wb.worksheets:
    ws.sheet_view.showGridLines = False
    ws.sheet_view.tabSelected = ws.title == "Saisie"
    for pl in ws.merged_cells.ranges:
        ancre = ws.cell(pl.min_row, pl.min_col)
        ancre.alignment = Alignment(wrap_text=True, vertical="top", horizontal=ancre.alignment.horizontal)
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
# ---------------------------------------------------------------- textes courts (29/11/2026)
COURT = {
    ("Saisie", "C5"): "Les données de marché de la maquette sont celles de cette commune.",
    ("Saisie", "C6"): "Appartement ou maison.",
    ("Saisie", "C7"): "Surface habitable.",
    ("Saisie", "C8"): "1 ou 2 pièces : loyer au m² plus élevé.",
    ("Saisie", "C9"): "Oui : on part du loyer du bail.",
    ("Saisie", "C10"): "Charges comprises.",
    ("Saisie", "C11"): "Étiquette du DPE du bien.",
    ("Saisie", "C12"): "Charges appelées sur l'année ; vide : repère.",
    ("Saisie", "C13"): "Montant de l'avis ; vide : estimation.",
    ("Saisie", "C14"): "Date de la valorisation.",
    ("Saisie", "C15"): "Maison seulement ; vide : pas de correction.",
    ("Saisie", "C18"): "Mois sans locataire par an.",
    ("Saisie", "C19"): "0 % si le client gère lui-même.",
    ("Saisie", "C20"): "Assurance, petit entretien.",
    ("Saisie", "C21"): "Vide : médiane des audits ADEME.",
    ("Saisie", "C22"): "Rendement exigé au-dessus de l'OAT.",
    ("Saisie", "C23"): "Au-delà, le bail est écarté.",
    ("Saisie", "C24"): "Durée d'un bail vide.",
    ("Calcul", "D5"): "Selon le type et le nombre de pièces.",
    ("Calcul", "D6"): "Carte des loyers (onglet Données).",
    ("Calcul", "D7"): "Repère par lot ; 0 pour une maison.",
    ("Calcul", "D8"): "Saisies, sinon le repère.",
    ("Calcul", "D9"): "Bail corrigé des charges propres au bien.",
    ("Calcul", "D10"): "Bail, sinon loyer de marché × surface.",
    ("Calcul", "D11"): "D'où vient le loyer.",
    ("Calcul", "D12"): "Loyer mensuel × 12.",
    ("Calcul", "D13"): "Mois sans locataire.",
    ("Calcul", "D14"): "En % des loyers encaissés.",
    ("Calcul", "D15"): "Réelles avec le bail, repère sinon.",
    ("Calcul", "D16"): "Avis, sinon estimation au m².",
    ("Calcul", "D17"): "Avant impôt et crédit.",
    ("Calcul", "D18"): "Onglet Taux.",
    ("Calcul", "D19"): "Revenu net ÷ taux.",
    ("Calcul", "D20"): "Seulement si le bail dépasse le marché.",
    ("Calcul", "D21"): "Surplus × durée d'un bail.",
    ("Calcul", "D22"): "Revenu capitalisé + surplus.",
    ("Calcul", "D23"): "Maison : effet du terrain (onglet Données).",
    ("Calcul", "D24"): "F ou G : coût au m² × surface.",
    ("Calcul", "D25"): "Avant travaux ± terrain − travaux.",
    ("Calcul", "D26"): "Valeur ÷ surface.",
    ("Calcul", "D29"): "Revenu du bail ÷ valeur au loyer de marché.",
    ("Calcul", "D30"): "Taux sans risque.",
    ("Calcul", "D31"): "Revenu net ÷ (OAT + prime).",
    ("Calcul", "D32"): "Même calcul au loyer de marché.",
    ("Calcul", "D33"): "Le bail compté pour toujours.",
    ("Calcul", "D34"): "Prix médian DVF × surface.",
    ("Calcul", "D35"): "Valeur estimée ÷ repère − 1.",
    ("Taux", "E6"): "Surface type de la Carte des loyers.",
    ("Taux", "E7"): "Carte des loyers.",
    ("Taux", "E8"): "Médiane DVF sur deux ans.",
    ("Taux", "E9"): "Loyer × surface × 12.",
    ("Taux", "E10"): "Moins la vacance.",
    ("Taux", "E11"): "Moins les frais.",
    ("Taux", "E12"): "0 pour une maison.",
    ("Taux", "E13"): "Estimation au m² × surface.",
    ("Taux", "E15"): "Prix au m² × surface.",
    ("Taux", "E16"): "Revenu net ÷ prix.",
    ("Taux", "E17"): "Loyer ÷ prix.",
    ("Taux", "E18"): "Négatif : moins que l'OAT.",
    ("Données", "E14"): "BCE (API), moyenne du mois.",
    ("Données", "E15"): "DGFiP, fichier REI 2025.",
    ("Données", "E16"): "DVF, ventes de la commune.",
    ("Données", "E17"): "DGFiP, fichier REI 2025.",
    ("Données", "E18"): "DGFiP, fichier REI 2025.",
    ("Données", "E19"): "Valeur locative ÷ surface × 50 % × taux.",
    ("Données", "E20"): "Matera 2025 : pas de source publique.",
    ("Données", "E21"): "Loi Climat (2021).",
    ("Données", "E22"): "Loi Climat (2021).",
    ("Données", "E23"): "Loi Climat (2021).",
    ("Données", "E33"): "Selon le type du bien.",
    ("Données", "E34"): "Saisi, sinon médiane ADEME.",
    ("Données", "E39"): "DVF, 5 ans.",
    ("Données", "E40"): "Médiane DVF.",
    ("Données", "E41"): "Régression sur ces ventes.",
    ("Données", "E42"): "2^c − 1.",
    ("Données", "E43"): "c > 2 écarts-types.",
    ("Données", "E44"): "(terrain ÷ médiane)^c.",
}
simplifier(wb, COURT, a_retirer=[("Calcul", "E%d" % (min(EXPLICATIONS) - 1))])
wb.calculation.fullCalcOnLoad = True
wb.save(SORTIE)
print("ok")
