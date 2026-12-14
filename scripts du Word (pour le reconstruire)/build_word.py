"""Génère le document Word de l'étude de cas.

    python figures.py          (schémas et graphiques, une fois)
    python build_word.py "../Deux modèles de valorisation immobilière.docx"

Deux passes : la première rend le document en PDF (LibreOffice) pour trouver la page de chaque titre, la
seconde écrit le sommaire avec ces numéros de page.
"""
import json
import subprocess
import sys
import tempfile
from pathlib import Path

from outils_docx import Rapport, nb, eur, pct, NBSP, LARGEUR, GRIS_TEXTE

ICI = Path(__file__).resolve().parent
FIG = ICI / "figures"
E = json.load(open(ICI.parent / "scripts des maquettes (pour les reconstruire)" / "exemple.json", encoding="utf-8"))
SOFFICE = r"C:\Program Files\LibreOffice\program\soffice.exe"

# ---------------------------------------------------------------- chiffres de l'exemple (outil, 27/11/2026)
B = E["bien"]
SURF = B["surface"]
T3 = next(m for m in E["marche"] if m["segment"] == "T3 et plus")
REI = E["rei"]
TF_M2 = REI["base"] / REI["nombre"] / REI["surface_moy"] * 0.5 * (REI["taux_tfb"] + REI["taux_teom"])
S_TYPE = T3["surface_ref"]
LOYER_TYPE = T3["loyer"] * S_TYPE * 12
VAC_TYPE = LOYER_TYPE / 12
FRAIS_TYPE = (LOYER_TYPE - VAC_TYPE) * 0.10
NET_TYPE = LOYER_TYPE - VAC_TYPE - FRAIS_TYPE - E["copro_repere"] - TF_M2 * S_TYPE
PRIX_TYPE = T3["prix"] * S_TYPE
TAUX = NET_TYPE / PRIX_TYPE
BAIL = B["loyer_bail"]
BAIL_RAMENE = BAIL - (B["charges_copro"] - E["copro_repere"]) / 12
ANNUEL = BAIL * 12
VAC = BAIL
FRAIS = (ANNUEL - VAC) * 0.10
NET = ANNUEL - VAC - FRAIS - B["charges_copro"] - B["taxe_fonciere"]
VAL_A = E["outil"]["a"]
assert abs(NET / TAUX - VAL_A) < 1, (NET / TAUX, VAL_A)
VAL_B, VAL_B_INSEE = E["outil"]["b"], E["outil"]["b_insee"]
COMPARAISON, COMPARAISON_DPE = E["comparaison"]["valeur"], 171777
OAT = E["oat"]["taux"]
VAL_MARCHE_A = 163943          # modèle A au loyer de marché (outil)
REPERE_DVF = T3["prix"] * SURF  # 178 673 €
RENDEMENT_REEL = 0.0316
LOC = E["local"]["Appartement"]
I_ACHAT, I_VALO = 129.136, 125.042           # indice local calé, T3 2022 et T3 2026 (outil)
INS_ACHAT, INS_VALO = E["insee"]["appart"]["2022-Q3"], E["insee"]["appart"]["2026-Q3"]

# Pages des bases de données, vérifiées le 27/11/2026 : chaque source citée est un lien cliquable.
LIENS = {
    "geo": "https://cartes.gouv.fr/aide/fr/guides-utilisateur/utiliser-les-services-de-la-geoplateforme/geocodage/",
    "dvf": "https://www.data.gouv.fr/datasets/demandes-de-valeurs-foncieres-geolocalisees",
    "loyers": "https://www.data.gouv.fr/datasets/carte-des-loyers-indicateurs-de-loyers-dannonce-par-commune-en-2025",
    "rei": "https://data.economie.gouv.fr/explore/dataset/impots-locaux-fichier-de-recensement-des-elements-"
           "dimposition-a-la-fiscalite-dir/",
    "dpe": "https://data.ademe.fr/datasets/dpe03existant",
    "audits": "https://data.ademe.fr/datasets/ync2epx48x9azbdnggbygqp0",
    "oat": "https://data.ecb.europa.eu/data/datasets/IRS",
    "insee_api": "https://portail-api.insee.fr/",
    "insee_serie": "https://www.insee.fr/fr/statistiques/serie/010567067",
    "uu": "https://www.insee.fr/fr/information/4802589",
    "dvfplus": "https://datafoncier.cerema.fr/donnees/autres-donnees-foncieres/dvfplus-open-data",
    "dvfplus_fichiers": "https://cerema.app.box.com/v/dvfplus-opendata",
}
lk = lambda texte, cle: "[%s](%s)" % (texte, LIENS[cle])
SERIE = lambda idbank: "[%s](https://www.insee.fr/fr/statistiques/serie/%s)" % (idbank, idbank)

R = Rapport()
doc = R.doc

# ================================================================ page de garde
for _ in range(6):
    R.p("", apres=12)
R.p("Valorisation immobilière", align="centre", taille=14, apres=18)
R.p("Deux nouveaux modèles de valorisation immobilière", align="centre", taille=26, gras=True, apres=10)
R.p("Valeur de rendement et prix d'achat réactualisé,", align="centre", taille=15, apres=0)
R.p("en complément du modèle par comparaison", align="centre", taille=15, apres=40)
R.p("Étude de cas", align="centre", taille=12, couleur=GRIS_TEXTE, apres=6)
for _ in range(8):
    R.p("", apres=12)
R.p("Benjamin Danielou", align="centre", taille=12, apres=2)
R.p("Novembre 2026", align="centre", taille=12, apres=2)
R.p("Diffusion restreinte", align="centre", taille=10, italique=True)

# ================================================================ sommaire
R.saut_page()
R.sommaire()

# ================================================================ synthèse
R.titre("Synthèse")
R.p("Le modèle existant estime un bien à partir des ventes enregistrées dans sa rue, son quartier ou sa commune. "
    "Il est automatique, rapide et repose sur des prix réels. Mais il ne voit ni le loyer d'un bien loué, ni son "
    "étiquette énergétique, ni le prix que le client a réellement payé, et il devient fragile quand les ventes "
    "comparables manquent.")
R.p("Ce document propose **deux nouveaux modèles**, fondés sur des raisonnements complètement différents du "
    "premier et entre eux. Chacun répond à une autre question et s'appuie sur d'autres données :", garder=True)
R.tableau(["Modèle", "La question posée", "Ce qu'il utilise", "Exemple de Juvignac"], [
    ["Modèle existant : comparaison", "À quel prix se vendent les biens voisins ?",
     "Ventes DVF de la rue, du quartier ou de la commune", [eur(COMPARAISON), "%s corrigé du DPE" % eur(COMPARAISON_DPE)]],
    ["Modèle A : valeur de rendement", "Combien vaut le revenu que le bien rapporte ?",
     "Loyer, charges et taxe foncière du bien ; taux de rendement du marché local", eur(VAL_A)],
    ["Modèle B : prix d'achat réactualisé", "Combien vaut aujourd'hui le prix payé par le client ?",
     "Prix et date d'achat ; évolution des prix dans la zone du bien", eur(VAL_B)],
], [4.0, 4.3, 4.6, 3.1], legende="les trois modèles en un coup d'œil")
R.p("**Sur l'exemple** (un T3 de 59 m² vendu loué à Juvignac, près de Montpellier, affiché 175" + NBSP + "000" + NBSP +
    "€), le modèle existant corrigé du DPE et le modèle B se rejoignent à 0,3" + NBSP + "% près : environ 172" + NBSP +
    "000" + NBSP + "€. Le modèle A donne 151" + NBSP + "031" + NBSP + "€ : c'est ce que vaut le bien pour un "
    "investisseur, avec son loyer et ses charges réels. Il rapporte 3,2" + NBSP + "% net, moins que l'OAT à 10 ans "
    "(4,89" + NBSP + "%). L'écart entre les modèles n'est pas une erreur : c'est une information pour le conseil.")
R.encadre("Ce que les deux modèles apportent au gestionnaire", [], puces=[
    "**Une valeur pour les biens loués** (modèle A), qui tient compte du loyer, des charges et de la taxe foncière "
    "réels, et qui dit si le bien rapporte plus ou moins qu'un placement sans risque.",
    "**Une valeur pour les biens atypiques ou isolés** (modèle B) : le prix payé contient déjà tout ce que les "
    "ventes voisines ignorent (étage, vue, état, terrain).",
    "**Une mise à jour automatique** : le modèle B se recalcule à chaque publication des indices, par exemple au "
    "1er janvier pour l'IFI, sans nouvelle saisie.",
    "**Des sources publiques et gratuites, partout en France** : " + lk("DVF", "dvf") + ", " +
    lk("Carte des loyers", "loyers") + ", " + lk("DGFiP", "rei") + ", " + lk("ADEME", "dpe") + ", " + lk("BCE", "oat") +
    ", " + lk("INSEE", "insee_api") + ", " + lk("Cerema", "dvfplus") + ". Le collaborateur ne saisit que ce que le gestionnaire est seul à connaître : bail, charges, prix d'achat.",
])
R.p("**Livrables.** Ce document ; deux maquettes Excel, une par modèle, dont chaque formule est visible et "
    "expliquée ; un outil de démonstration (Python) qui se connecte à toutes les sources et calcule les trois "
    "modèles pour n'importe quelle adresse en France.")

# ================================================================ 1. modèle existant
R.titre("1. Le modèle existant : analyse du modèle par comparaison")
R.titre("1.1 Ce que fait le modèle", 2)
R.p("Le modèle estime la valeur d'un bien à partir des ventes réellement enregistrées autour de son adresse "
    "(" + lk("base DVF de la DGFiP", "dvf") + ", cinq derniers millésimes). Il procède en cinq étapes :", garder=True)
R.image(FIG / "s1_modele_comparaison.png", 15.5, "Schéma", "les cinq étapes du modèle existant")
R.p("La médiane donne plus de poids aux ventes récentes : une vente perd la moitié de son poids tous les trois "
    "ans. Le modèle restitue aussi une fourchette (10e et 90e centiles) et des indicateurs de risque : finesse de "
    "la comparaison, liquidité, dispersion des prix, typicité du bien.")
R.encadre("Sur l'exemple de Juvignac", [
    "19 ventes d'appartements dans la rue entre 2021 et 2025. Médiane pondérée : 3" + NBSP + "069" + NBSP + "€/m², "
    "fourchette de 2" + NBSP + "685 à 3" + NBSP + "583" + NBSP + "€/m². Valeur proposée : 3" + NBSP + "069 × 59,35" +
    NBSP + "m² = **" + eur(COMPARAISON) + "**. Risque jugé faible (dispersion ±9" + NBSP + "%), mais le bien est plus grand "
    "que les logements habituellement vendus dans la rue (59" + NBSP + "m² contre 41" + NBSP + "m²)."])

R.titre("1.2 Ses forces", 2)
R.puces([
    "**Des prix réels**, constatés par acte notarié, et non des estimations ou des prix d'annonce.",
    "**Entièrement automatique** : seuls l'adresse, le type et la surface sont saisis.",
    "**Une comparaison au plus près** : la rue d'abord, puis le quartier, puis la commune.",
    "**Des garde-fous** sur les données (prix aberrants, échanges, adjudications) et des indicateurs qui disent "
    "quand se méfier du résultat.",
])

R.titre("1.3 Ce qu'il ne prend pas en compte", 2)
R.p("Le modèle valorise le bien comme la moyenne des logements vendus autour de lui. Tout ce qui distingue le "
    "bien de cette moyenne lui échappe :", garder=True)
R.tableau(["Information ignorée", "Pourquoi elle compte", "Conséquence"], [
    ["L'étiquette énergétique (DPE)", "Les acheteurs paient plus cher un logement économe. En Occitanie, un "
     "appartement classé A ou B se vend environ 20" + NBSP + "% plus cher qu'un D ; un G, 15" + NBSP + "% moins cher "
     "(notaires, ventes 2024).", "Une passoire thermique est surévaluée, un logement rénové sous-évalué."],
    ["Le loyer et l'occupation", "Un bien loué se vend en général moins cher qu'un bien libre, et son loyer réel "
     "fait sa valeur pour un investisseur. DVF ne dit pas si le bien vendu était loué.",
     "La valeur d'un bien loué est surestimée ; son rendement n'est pas mesuré."],
    ["Le prix payé par le client", "Le gestionnaire le connaît (acte notarié, CRM). C'est le meilleur comparable possible : "
     "le même bien.", "Une information sûre est laissée de côté."],
    ["L'évolution des prix depuis chaque vente", "Une vente de 2021 garde son prix de 2021. La pondération réduit "
     "son poids (environ un tiers) sans la remettre au prix du jour.",
     "Dans un marché qui a bougé, la médiane reste en retard."],
    ["Les caractéristiques du logement", "Étage, ascenseur, balcon, parking, vue, standing de l'immeuble.",
     "Un bien au-dessus ou au-dessous de la moyenne de sa rue n'est pas distingué."],
    ["Le neuf et l'ancien", "Les ventes sur plan (VEFA) sont signalées mais comptent dans la médiane, comme "
     "l'ancien.", "Dans une rue récente, la médiane mêle prix du neuf et de l'ancien."],
    ["Les annexes vendues avec le logement", "Un appartement vendu avec cave et parking forme une seule vente, "
     "dont le prix total est rapporté à la seule surface habitable.",
     "Le prix au m² des comparables avec annexes est gonflé."],
], [3.6, 7.2, 5.2], legende="ce que le modèle existant ne voit pas")

R.titre("1.4 Quand sa valorisation devient fragile", 2)
R.puces([
    "**Peu de ventes** (campagne, petite commune) : le modèle passe à la commune entière, qui mêle des biens très "
    "différents ; sous trois ventes, il ne donne plus de valeur.",
    "**Un bien atypique** (grande maison, bien de caractère, grand terrain, immeuble, local commercial) : les "
    "comparables manquent.",
    "**Un marché qui bouge vite** : des ventes de trois ou quatre ans ne disent plus le prix du jour (littoral "
    "depuis 2020, grandes villes depuis 2022).",
    "**Une rue hétérogène** : bord de mer et arrière-pays, neuf et ancien dans la même voie.",
    "**Les limites de DVF** : six mois de retard ; rien en Alsace-Moselle (livre foncier) ni à Mayotte.",
])

R.titre("1.5 Les données publiques qui permettent d'aller plus loin", 2)
R.p("Plusieurs bases publiques et gratuites, accessibles par API ou par fichier, comblent ces manques. Les deux "
    "nouveaux modèles et la correction proposée ci-dessous les utilisent :", garder=True)
R.tableau(["Donnée", "Producteur", "Ce qu'elle apporte", "Utilisée par"], [
    [lk("DPE des logements", "dpe"), "ADEME", "L'étiquette du bien et celles de toute la commune", "Correction DPE, modèle A"],
    [lk("Audits énergétiques", "audits"), "ADEME", "Le coût réel des travaux pour sortir un logement de F ou G", "Modèle A"],
    [lk("Carte des loyers", "loyers"), "ANIL, ministère du Logement", "Le loyer de marché de chaque commune",
     "Modèle A"],
    [lk("Fichier REI (impôts locaux)", "rei"), "DGFiP", "Les valeurs locatives et les taux votés : la taxe foncière",
     "Modèle A"],
    [lk("OAT à 10 ans", "oat"), "Banque centrale européenne", "Le rendement d'un placement sans risque", "Modèle A"],
    [lk("Indices Notaires-Insee", "insee_serie"), "INSEE", "L'évolution des prix par zone, depuis 1994", "Modèle B"],
    [lk("DVF+ open data", "dvfplus"), "Cerema", "Toutes les ventes depuis 2014 : un même bien vendu deux fois", "Modèle B"],
    [lk("Unités urbaines 2020", "uu"), "INSEE", "Rattacher une commune à son agglomération", "Modèle B"],
], [3.8, 3.4, 5.6, 3.2], legende="les nouvelles sources mobilisées")

R.titre("1.6 Une amélioration immédiate : la correction DPE", 2)
R.p("Sans changer le code du modèle existant, une fonction séparée corrige sa valeur selon l'étiquette du bien. "
    "Le prix médian de la commune contient déjà le mélange d'étiquettes de ses logements : on ne corrige donc que "
    "l'écart entre le bien et cette moyenne.")
R.formule("Valeur corrigée = valeur du modèle existant × (1 + écart de la classe du bien) ÷ (1 + écart moyen de la "
          "commune)", "écarts de prix par classe : étude des notaires ; étiquettes de la commune : " +
          lk("base DPE de l'ADEME", "dpe"))
R.p("À Juvignac, les appartements sont récents : 51" + NBSP + "% sont classés A ou B. L'écart moyen de la commune "
    "est donc de +13,5" + NBSP + "% par rapport à un D, quand le bien, classé C, ne vaut que +7" + NBSP + "%. La "
    "correction est de −5,7" + NBSP + "% : **" + eur(COMPARAISON_DPE) + "**. Le détail figure en annexe A.")

# ================================================================ 2. vue d'ensemble
R.titre("2. Les deux nouveaux modèles : vue d'ensemble")
R.titre("2.1 Trois approches complètement différentes", 2)
R.p("Un bien immobilier peut s'estimer de trois façons, que les professionnels de l'expertise utilisent "
    "ensemble : par **comparaison** avec les ventes voisines, par le **revenu** qu'il procure, et à partir de son "
    "**propre historique**. Le modèle existant couvre la première ; les deux nouveaux modèles couvrent les deux "
    "autres.")
R.image(FIG / "s2_trois_approches.png", 13, "Schéma", "trois questions, trois estimations confrontées")
R.tableau(["", "Modèle existant", "Modèle A — rendement", "Modèle B — prix d'achat"], [
    ["Raisonnement", "Le bien vaut ce que valent ses voisins", "Le bien vaut ce que vaut son revenu",
     "Le bien vaut ce qu'il a coûté, mis à jour"],
    ["Information clé", "Ventes récentes autour de l'adresse", "Loyer, charges, taxe foncière, taux du marché",
     "Prix et date d'achat, indice des prix local"],
    ["Bien le mieux servi", "Logement courant en ville", "Bien loué, investissement locatif",
     "Bien atypique, ou dans une zone sans ventes"],
    ["Saisie", "Adresse, type, surface", "Idem, plus bail, charges, taxe foncière (facultatifs)",
     "Idem, plus prix et date d'achat"],
    ["Mise à jour", "Semestrielle (DVF)", "Annuelle (loyers), mensuelle (OAT)", "Trimestrielle (INSEE)"],
], [3.0, 4.2, 4.4, 4.4], legende="ce qui distingue les trois approches")

R.titre("2.2 Le modèle de données commun", 2)
R.p("Les trois modèles partagent un même modèle de données. Son principe : **tout ce qui est public est récupéré "
    "automatiquement**, mis en cache et mis à jour sans intervention ; **seul ce que le gestionnaire est seul à connaître est "
    "saisi**, une fois, dans la fiche du bien.")
R.image(FIG / "s3_chaine_donnees.png", 15, "Schéma", "la chaîne de la donnée des modèles de valorisation")
R.p("Toutes ces sources sont gratuites et couvrent toute la France, sauf DVF, qui exclut l'Alsace-Moselle et "
    "Mayotte. Leur accès et leur fréquence de mise à jour sont détaillés pour chaque modèle (3.2 et 4.2), leurs "
    "adresses en annexe B. Une seule donnée n'a pas de source publique : le montant moyen des charges de copropriété "
    "(913" + NBSP + "€ par lot, baromètre Matera), à mettre à jour à la main une fois par an.")

R.titre("2.3 Ce que le collaborateur saisit", 2)
R.p("Ces informations sont saisies une seule fois dans la fiche du bien (MdD_Immo) et partagées par les trois "
    "modèles, conformément au principe de Dum⁴Bo :", garder=True)
R.tableau(["Donnée", "Où la trouver", "Modèle A", "Modèle B"], [
    ["Adresse, type, surface, pièces", "Fiche du bien (CRM)", "Oui", "Oui"],
    ["Loyer du bail, charges comprises", "Bail", "Si loué", "—"],
    ["Charges de copropriété annuelles", "Relevé du syndic", "Facultatif", "—"],
    ["Taxe foncière", "Avis du client", "Facultatif (sinon estimée)", "—"],
    ["Classe DPE", "Diagnostic", "Facultatif (sinon cherchée à l'adresse)", "—"],
    ["Prix et date d'achat, mode d'acquisition", "Acte notarié", "—", "Oui"],
    ["Travaux valorisants et leur date", "Factures", "—", "Si travaux"],
    ["Surface du terrain d'une maison", "Acte notarié, cadastre", "Facultatif", "—"],
], [5.2, 3.6, 4.0, 3.2], legende="la saisie, limitée à ce que le gestionnaire est seul à connaître")

# ================================================================ 3. modèle A
R.titre("3. Modèle A : la valeur de rendement")
R.p("Nom proposé dans Dum⁴Bo : **MdV_Immo_Rendement**. Maquette : *Maquette modèle A (valeur de rendement).xlsx*.",
    couleur=GRIS_TEXTE, taille=10.5)
R.titre("3.1 À quoi sert l'outil", 2)
R.encadre("L'idée en une phrase", [
    "Un bien loué vaut ce que vaut son revenu sur le marché local : on divise le **revenu net** qu'il rapporte par "
    "le **taux de rendement** que les acheteurs acceptent dans la commune."])
R.p("C'est la méthode par capitalisation du revenu, utilisée par les experts pour les immeubles de rapport. Elle "
    "répond à une question que le modèle existant ne pose pas : **combien vaut ce bien pour un investisseur**, "
    "avec son loyer et ses charges réels ?")
R.tableau(["Notion", "Définition simple"], [
    ["Loyer de marché", "Le loyer au m² auquel un logement comparable se loue dans la commune (Carte des loyers)."],
    ["Revenu net", "Ce qui reste au propriétaire chaque année : loyers encaissés, moins vacance, frais de gestion, "
     "charges non payées par le locataire et taxe foncière."],
    ["Taux de capitalisation", "Revenu net ÷ prix. Un taux de 3,4" + NBSP + "% signifie que les acheteurs paient 1"
     + NBSP + "€ de revenu net annuel environ 29" + NBSP + "€."],
    ["OAT à 10 ans", "Le rendement d'un prêt à l'État français : la référence d'un placement sans risque."],
    ["Rendement net réel", "Ce que le bien rapporte vraiment : revenu net de son bail ÷ sa valeur au loyer de "
     "marché."],
], [3.8, 12.2], legende="les notions du modèle A")
R.p("**Pour le gestionnaire**, le modèle sert à :", garder=True)
R.puces([
    "valoriser les **biens loués** des clients, fréquents chez les clients aisés ;",
    "**comparer le rendement** du bien à celui d'un placement sans risque (OAT) ou d'une SCPI, et ouvrir la "
    "discussion : garder, vendre, renégocier le bail, faire des travaux ;",
    "repérer les **logements classés F ou G**, bientôt interdits à la location, et chiffrer leurs travaux ;",
    "donner une **valeur occupée** argumentée pour le bilan patrimonial, l'IFI ou une donation.",
])

R.titre("3.2 Le modèle de données", 2)
R.tableau(["Donnée", "Source", "Accès", "Mise à jour", "Saisie ou automatique"], [
    ["Commune du bien", lk("Géoplateforme de l'IGN (géocodage)", "geo"), "API", "Continue", "Automatique"],
    ["Loyer du bail, charges, taxe foncière", "Bail, relevé du syndic, avis du client", "Saisie", "À chaque changement",
     "Saisie (facultative)"],
    ["Loyer de marché au m², par segment (T1-T2, T3 et plus, maison), avec fourchette et fiabilité",
     lk("Carte des loyers 2025", "loyers") + " (ANIL, ministère du Logement), data.gouv.fr", "Fichier CSV",
     "Annuelle", "Automatique"],
    ["Prix médian au m² de la commune, par segment", lk("DVF géolocalisé", "dvf") + " (DGFiP, Etalab), le fichier "
     "du modèle existant", "Fichier CSV", "Semestrielle", "Automatique"],
    ["Taxe foncière estimée au m²", lk("Fichier REI 2025 de la DGFiP", "rei") + " et surfaces DVF", "API",
     "Annuelle", "Automatique si pas d'avis"],
    ["Classe DPE du bien", lk("Base DPE de l'ADEME", "dpe") + ", à l'adresse", "API", "Continue", "Automatique si non saisie"],
    ["Coût des travaux pour sortir de F ou G", lk("Audits énergétiques de l'ADEME", "audits"), "API", "Hebdomadaire",
     "Automatique (un devis l'emporte)"],
    ["Ce que le terrain ajoute au prix d'une maison", lk("DVF géolocalisé", "dvf") + " : ventes de maisons de la "
     "commune sur 5 ans", "Fichier CSV", "Semestrielle", "Automatique"],
    ["OAT à 10 ans", lk("Banque centrale européenne", "oat"), "API", "Mensuelle", "Automatique"],
    ["Charges de copropriété d'un lot moyen (913" + NBSP + "€)", "Baromètre Matera", "Repère", "Annuelle",
     "Manuelle (pas de source publique)"],
    ["Paramètres : vacance 1 mois par an, frais 7" + NBSP + "% + 3" + NBSP + "%, seuil 50" + NBSP + "%, 3 ans, "
     "prime 2" + NBSP + "%", "Gestionnaire", "Réglage", "Au besoin", "Réglés une fois"],
], [4.6, 4.5, 1.8, 2.3, 2.8], taille=9, legende="le modèle de données du modèle A")

R.titre("3.3 Comment il fonctionne : le calcul pas à pas", 2)
R.image(FIG / "s4_calcul_A.png", 14, "Schéma", "le calcul du modèle A")
R.p("Le calcul est illustré sur l'exemple : un T3 de 59,35" + NBSP + "m² à Juvignac, loué 917,55" + NBSP + "€ par "
    "mois charges comprises (767,55" + NBSP + "€ de loyer et 150" + NBSP + "€ de provisions), 2" + NBSP + "238" +
    NBSP + "€ de charges de copropriété par an (chauffage collectif), taxe foncière 1" + NBSP + "672" + NBSP + "€, "
    "classé C.")

R.titre("Étape 1 — Le taux de rendement du marché local", 3)
R.p("Le taux n'est pas choisi à dire d'expert : il est **calculé sur un logement type de la commune**, à la surface "
    "de référence de la " + lk("Carte des loyers", "loyers") + " (37" + NBSP + "m² pour un T1-T2, 72" + NBSP + "m² pour un T3 et plus, "
    "92" + NBSP + "m² pour une maison). On calcule son revenu net au loyer de marché, avec les mêmes hypothèses de "
    "vacance et de frais que pour le bien, puis on le divise par son prix au prix médian DVF de la commune.")
R.formule("Taux de marché = revenu net du logement type ÷ (prix médian DVF au m² × surface type)")
R.tableau(["Logement type : T3 et plus, 72" + NBSP + "m²", "Calcul", "Montant"], [
    ["Loyer annuel", "%s €/m² × 72 m² × 12" % nb(T3["loyer"], 2), eur(LOYER_TYPE)],
    ["− Vacance", "1 mois de loyer par an", "−" + eur(VAC_TYPE)],
    ["− Frais", "10" + NBSP + "% des loyers encaissés (gestion 7" + NBSP + "%, autres 3" + NBSP + "%)", "−" + eur(FRAIS_TYPE)],
    ["− Charges de copropriété", "Repère d'un lot moyen", "−" + eur(E["copro_repere"])],
    ["− Taxe foncière", "Estimation publique : %s €/m² × 72 m²" % nb(TF_M2, 2), "−" + eur(TF_M2 * S_TYPE)],
    ["= Revenu net", "", "**" + eur(NET_TYPE) + "**"],
    ["Prix du logement type", "%s €/m² (médiane de %d ventes, 2024-2025) × 72 m²" % (nb(T3["prix"]), T3["ventes"]),
     eur(PRIX_TYPE)],
    ["**Taux de marché**", "Revenu net ÷ prix", "**" + pct(TAUX, 2) + "**"],
], [4.4, 8.4, 3.2], align_droite=(2,), legende="le taux de marché de Juvignac")
R.p("La taxe foncière du logement type est estimée à partir de données publiques : valeur locative "
    "moyenne d'un logement de la commune (" + lk("fichier REI de la DGFiP", "rei") + ") ÷ surface moyenne des logements vendus × 50" +
    NBSP + "% × taux votés (taxe foncière et ordures ménagères). Le même calcul sert pour le bien quand l'avis du "
    "client n'est pas saisi.")

R.titre("Étape 2 — Le loyer retenu", 3)
R.p("Sans bail, le modèle prend le loyer de marché. Avec un bail, il le compare au marché. Les loyers de la Carte "
    "des loyers sont charges comprises et ne contiennent que des charges ordinaires : on compare donc le **bail "
    "ramené aux charges d'un lot moyen**.")
R.formule("Bail comparable = bail charges comprises − (charges du bien − 913 €) ÷ 12")
R.p("Trois cas se présentent :", garder=True)
R.tableau(["Cas", "Ce que fait le modèle", "Pourquoi"], [
    ["Bail plus de 50" + NBSP + "% au-dessus du marché", "Le bail est écarté ; le loyer de marché est retenu.",
     "Colocation, meublé, location saisonnière ou sous-location : un autre marché, qui ne se capitalise pas au "
     "taux d'une location vide."],
    ["Bail au-dessus du marché, jusqu'à +50" + NBSP + "%", "On capitalise le loyer de marché, et on ajoute le surplus "
     "de revenu net du bail **compté 3 ans**.", "Le locataire peut partir avec un simple préavis ; le suivant paiera "
     "le loyer de marché. Trois ans : la durée d'un bail vide (loi de 1989)."],
    ["Bail au niveau du marché ou en dessous", "Le bail est conservé tel quel.",
     "Il engage l'acheteur. Une alerte signale un bail plus de 50" + NBSP + "% sous le marché (bail ancien, "
     "location à un proche)."],
], [4.0, 5.8, 6.2], legende="la règle du bail")
R.p("**Sur l'exemple :** 917,55 − (2" + NBSP + "238 − 913) ÷ 12 = %s" % eur(BAIL_RAMENE, 2) + " par mois, soit "
    "13,60" + NBSP + "€/m² contre 13,96" + NBSP + "€/m² sur le marché (−2,6" + NBSP + "%). Le bail est au niveau du "
    "marché : il est conservé.")

R.titre("Étape 3 — Le revenu net annuel", 3)
R.p("Avec le loyer du bail, on retire les charges réelles du bien : le bail charges comprises en rembourse la part "
    "récupérable. Avec le loyer de marché, on retire les charges d'un lot moyen, comme pour le taux.")
R.tableau(["Revenu du bien", "Calcul", "Montant"], [
    ["Loyer annuel", "917,55 € × 12", eur(ANNUEL, 2)],
    ["− Vacance", "1 mois par an", "−" + eur(VAC, 2)],
    ["− Frais", "10" + NBSP + "% des loyers encaissés", "−" + eur(FRAIS, 2)],
    ["− Charges de copropriété", "Charges réelles appelées par le syndic", "−" + eur(B["charges_copro"], 2)],
    ["− Taxe foncière", "Avis du client", "−" + eur(B["taxe_fonciere"], 2)],
    ["**= Revenu net annuel**", "", "**" + eur(NET, 2) + "**"],
], [4.6, 8.2, 3.2], align_droite=(2,), legende="le revenu net du bien")

R.titre("Étape 4 — La valeur", 3)
R.formule("Valeur = revenu net annuel ÷ taux de marché (+ surplus du bail × 3 ans, le cas échéant)")
R.p("**Sur l'exemple :** %s ÷ %s = **%s**." % (eur(NET, 2), pct(TAUX, 2), eur(VAL_A)))

R.titre("Étape 5 — Le terrain d'une maison", 3)
VT = E["terrain"]
MAISON_M = next(m for m in E["marche"] if m["segment"] == "Maison")
BASE_M = MAISON_M["prix"] * 120
FAC_M = (2000 / VT["terrain_median"]) ** VT["c"]
R.p("Le prix d'une maison comprend son terrain. Le taux de marché vient des maisons vendues dans la commune, avec "
    "leur terrain médian : sans correction, une maison est valorisée comme si elle avait ce terrain. Quand la "
    "surface du terrain est saisie, le modèle mesure sur les " + lk("ventes DVF", "dvf") + " de maisons de la "
    "commune (5 ans) de combien le prix monte avec le terrain, **à surface habitable égale**, et corrige l'écart "
    "entre le terrain du bien et ce terrain médian.")
R.formule("Valeur corrigée = revenu capitalisé × (terrain du bien ÷ terrain médian)^c",
          "c : élasticité du prix au terrain, mesurée par régression sur les ventes de maisons de la commune "
          "(un terrain deux fois plus grand fait monter le prix de 2^c − 1)")
R.p("L'élasticité est mesurée commune par commune : un terrain deux fois plus grand fait monter le prix d'environ "
    "5" + NBSP + "% à Niort, 6" + NBSP + "% à Clermont-Ferrand, 10" + NBSP + "% à Juvignac ou à Santec, 20" + NBSP +
    "% à Agde. Par prudence, l'effet est plafonné à +19" + NBSP + "% (un grand terrain va souvent avec un meilleur "
    "quartier), et au-delà de 10 fois le terrain médian, le terrain en plus ne compte plus. Sans au moins 30 ventes "
    "de maisons, ou si l'effet n'est pas net, il n'y a pas de correction.")
R.tableau(["Une maison de 120" + NBSP + "m² à Juvignac", "Calcul", "Montant"], [
    ["Revenu capitalisé, terrain médian (%s" % nb(VT["terrain_median"]) + NBSP + "m²)",
     "%s €/m² × 120 m², par construction pour une maison" % nb(MAISON_M["prix"]), eur(BASE_M)],
    ["Élasticité du prix au terrain", "%s ventes de maisons, %s-%s" % (nb(VT["ventes"]), VT["debut"][:4], VT["fin"][:4]),
     nb(VT["c"], 3)],
    ["Facteur pour 2" + NBSP + "000" + NBSP + "m² de terrain", "(2 000 ÷ %s)^%s" % (nb(VT["terrain_median"]),
                                                                       nb(VT["c"], 3)), pct(FAC_M - 1, 1, True)],
    ["± Terrain", "%s × %s" % (eur(BASE_M), pct(FAC_M - 1, 1, True)), "+" + eur(BASE_M * (FAC_M - 1))],
    ["**Valeur**", "", "**" + eur(BASE_M * FAC_M) + "**"],
], [5.4, 7.4, 3.2], align_droite=(2,), legende="la correction du terrain sur une maison de Juvignac")
R.p("Un terrain constructible ou divisible vaut bien plus qu'un jardin : ce potentiel n'est pas vu, et une alerte "
    "le rappelle au-delà de 4 fois le terrain médian. L'appartement de l'exemple n'est pas concerné.")

R.titre("Étape 6 — Les travaux obligatoires si le logement est classé F ou G", 3)
R.p("Depuis la loi Climat et résilience, un logement classé G ne peut plus être mis en location depuis 2025, un F "
    "ne le pourra plus en 2028, un E en 2034. Pour un F ou un G, le modèle **retire le coût des travaux** "
    "nécessaires pour pouvoir louer : la médiane, dans le département et pour ce type de logement, du coût de la "
    "première étape de rénovation chiffrée par les " + lk("audits énergétiques de l'ADEME", "audits") + ". Dans l'Hérault : 366" + NBSP +
    "€/m² pour un appartement (90 audits), 363" + NBSP + "€/m² pour une maison (1" + NBSP + "099 audits). Un devis "
    "saisi l'emporte. Une étiquette E déclenche une alerte pour 2034.")
R.p("Le modèle A ne majore pas un bon DPE : la Carte des loyers ne distingue pas les étiquettes. L'effet du DPE "
    "sur le prix de vente relève de la correction DPE du modèle existant. **Sur l'exemple**, classé C : aucun "
    "travaux, la valeur reste de %s." % eur(VAL_A))

R.titre("Ce que le modèle restitue au conseiller", 3)
R.tableau(["Restitution", "Exemple", "Lecture"], [
    ["Valeur de rendement", eur(VAL_A), "La valeur du bien loué, à son loyer et ses charges réels."],
    ["Rendement net réel", pct(RENDEMENT_REEL, 1), "Revenu net du bail ÷ valeur au loyer de marché. Inférieur à "
     "l'OAT (" + pct(OAT, 2) + ", BCE, octobre 2026) : le bien rapporte moins qu'un placement « sans risque »."],
    ["Valeur au loyer de marché", eur(VAL_MARCHE_A), "Le même calcul avec le loyer de marché : la référence si le "
     "bail n'est pas comparable."],
    ["Ventes DVF de la commune", eur(REPERE_DVF), "Prix médian du segment × surface : un repère de ventes réelles. "
     "Écart du modèle A : −15" + NBSP + "%."],
    ["Valeur selon rendement exigé", eur(75091), "Le prix maximal pour un investisseur qui exige l'OAT + 2" + NBSP +
     "% : une valeur théorique, pas une valeur de marché."],
    ["Sensibilité au taux", "%s à %s" % (eur(131794), eur(176842)), "Taux de marché ± 0,5 point : −13" + NBSP + "% "
     "à +17" + NBSP + "%."],
], [4.0, 3.2, 8.8], align_droite=(1,), legende="les restitutions du modèle A sur l'exemple")

R.titre("Les alertes", 3)
R.tableau(["Alerte", "Ce qu'elle veut dire"], [
    ["Bail écarté ou au-dessus du marché", "Le bail dépasse le loyer de marché ; la règle du bail s'applique et la "
     "valeur avec le bail compté pour toujours est donnée pour information."],
    ["Bail très en dessous du marché", "Bail ancien, location à un proche ou loyer encadré : la valeur est celle "
     "d'un bien occupé à ce loyer ; la valeur au loyer de marché est indiquée."],
    ["Rendement inférieur à l'OAT", "Le bien rapporte moins qu'un placement sans risque : garder ou arbitrer ?"],
    ["DPE F, G ou E", "Travaux déduits (F, G) ou interdiction de louer en 2034 (E)."],
    ["Fiabilité du loyer de marché", "La Carte des loyers signale les communes où son modèle repose sur peu "
     "d'annonces : le loyer de marché y est moins sûr."],
], [5.0, 11.0], legende="les alertes du modèle A")

R.titre("3.4 Forces", 2)
R.puces([
    "**Le seul modèle qui utilise le revenu réel du bien** : loyer, charges, taxe foncière.",
    "**Un taux de marché calculé, pas supposé**, à partir des loyers et des prix de la commune.",
    "**Il mesure la performance du bien** et la compare à l'OAT : un indicateur directement utile au conseil.",
    "**Il ne dépend pas des ventes de la rue** : la Carte des loyers couvre toutes les communes de France.",
    "**Il traite les cas difficiles** : colocation ou meublé, surloyer, charges élevées, passoires thermiques.",
])

R.titre("3.5 Limites et parades", 2)
R.tableau(["Limite", "Parade"], [
    ["Un seul loyer de marché par commune et par segment, tiré d'annonces et non de baux signés.",
     "Le loyer du bail est prioritaire ; fourchette et fiabilité de la Carte des loyers affichées."],
    ["Une forte sensibilité au taux : ±0,5 point de taux = −13" + NBSP + "% à +17" + NBSP + "% de valeur.",
     "Onglet Sensibilité ; possibilité de saisir un taux (local commercial, cas particulier)."],
    ["Sans bail, le modèle revient au prix médian de la commune × surface, moins fin que le modèle existant.",
     "L'utiliser d'abord pour les biens loués ; confronter aux autres modèles."],
    ["Inadapté à une résidence principale ou à un bien sans marché locatif (château, bien de caractère).",
     "Le modèle existant et le modèle B prennent le relais."],
    ["Les charges d'un lot moyen (913" + NBSP + "€) viennent d'un baromètre privé.", "Seule donnée manuelle, mise à "
     "jour une fois par an."],
    ["Un excédent de charges non récupérables (gros travaux votés) n'est pas vu.", "Saisir les charges réelles ; "
     "piste : distinguer charges récupérables et travaux."],
    ["L'effet mesuré du terrain d'une maison peut être exagéré (un grand terrain va souvent avec un meilleur "
     "quartier) ; un terrain constructible ou divisible n'est pas vu.", "Effet plafonné, terrain compté jusqu'à 10 "
     "fois la médiane ; alerte au-delà de 4 fois la médiane."],
], [8.0, 8.0], legende="les limites du modèle A")

R.titre("3.6 Pistes d'amélioration", 2)
R.puces([
    "**Flux actualisés (DCF)** : projeter loyers indexés (IRL), fin de location d'un logement F en 2028, travaux "
    "datés. Le taux devrait alors être relevé : le taux de marché contient déjà la hausse attendue des loyers.",
    "**Loyer à l'adresse** : observatoires locaux des loyers (loyers signés, par quartier) là où ils existent.",
    "**Valeur après impôt** : tranche marginale, prélèvements sociaux, micro-foncier ou régime réel.",
])

# ================================================================ 4. modèle B
R.titre("4. Modèle B : le prix d'achat réactualisé")
R.p("Nom proposé dans Dum⁴Bo : **MdV_Immo_Achat**. Maquette : *Maquette modèle B (valeur par le prix d'achat "
    "réactualisé).xlsx*.", couleur=GRIS_TEXTE, taille=10.5)
R.titre("4.1 À quoi sert l'outil", 2)
R.encadre("L'idée en une phrase", [
    "Le bien est son propre comparable : on part du **prix réellement payé** par le client, et on le fait évoluer "
    "comme les **prix des logements de sa zone** depuis la date d'achat."])
R.p("Le prix payé contient déjà tout ce que les ventes voisines ignorent : l'étage, la vue, l'état, le parking, la "
    "qualité de l'immeuble, la taille du terrain. Il suffit de le mettre au prix du jour avec un indice fiable et "
    "aussi local que possible.")
R.p("**Pour le gestionnaire**, le modèle sert à :", garder=True)
R.puces([
    "valoriser les **biens atypiques** et ceux situés là où il y a **peu de ventes**, que le modèle existant "
    "estime mal ;",
    "**mettre à jour chaque année, sans saisie**, la valeur de tout le patrimoine immobilier suivi, par exemple au "
    "1er janvier pour l'IFI ;",
    "calculer la **plus-value latente**, utile pour décider d'une vente ou préparer une transmission ;",
    "disposer d'une valeur **simple à expliquer** au client : « votre bien a suivi le marché de votre ville ».",
])

R.titre("4.2 Le modèle de données", 2)
R.tableau(["Donnée", "Source", "Accès", "Mise à jour", "Saisie ou automatique"], [
    ["Commune du bien", lk("Géoplateforme de l'IGN (géocodage)", "geo"), "API", "Continue", "Automatique"],
    ["Prix et date d'achat, mode d'acquisition", "Acte notarié (CRM)", "Saisie", "Une fois", "Saisie"],
    ["Travaux valorisants et leur date", "Factures du client", "Saisie", "Au besoin", "Saisie"],
    ["Indice des prix Notaires-Insee de la zone (appartements ou maisons, corrigé des variations saisonnières)",
     lk("INSEE, banque de données macroéconomiques", "insee_api"), "API", "Trimestrielle", "Automatique"],
    ["Agglomération et type de commune", lk("INSEE, base des unités urbaines 2020", "uu"), "Fichier", "Annuelle",
     "Automatique"],
    ["Ventes répétées : logements vendus deux fois depuis 2014", lk("DVF+ open data du Cerema", "dvfplus"),
     "Fichier (1,6 Go)",
     "Semestrielle", "Téléchargement manuel, calcul automatique"],
    ["Autres ventes à la même adresse (contrôle)", lk("DVF géolocalisé", "dvf") + ", le fichier du modèle existant",
     "Fichier CSV",
     "Semestrielle", "Automatique"],
], [4.8, 4.4, 1.9, 2.2, 2.7], taille=9, legende="le modèle de données du modèle B")

R.titre("4.3 Comment il fonctionne : le calcul pas à pas", 2)
R.image(FIG / "s5_calcul_B.png", 15.5, "Schéma", "le calcul du modèle B")

R.titre("Étape 1 — La formule", 3)
R.formule("Valeur = prix d'achat × indice aujourd'hui ÷ indice à l'achat + travaux réactualisés",
          "les travaux suivent le marché depuis leur date, comme le prix d'achat")
R.p("Tout repose sur l'indice : il doit suivre le marché **de la zone du bien**, et non une moyenne nationale. "
    "L'indice retenu combine deux sources : l'indice de l'INSEE, qui donne le niveau, et les ventes répétées, "
    "qui donnent l'écart local.")

R.titre("Étape 2 — L'indice INSEE de la zone", 3)
R.p("L'INSEE et les notaires publient des " + lk("indices de prix trimestriels", "insee_serie") + ", gratuits et "
    "fiables, mais par grandes "
    "zones. Le modèle prend **la série la plus fine publiée** pour la commune du bien :", garder=True)
R.puces([
    "agglomération de Lyon ou de Marseille pour un appartement, de Lille pour une maison ;",
    "département en Île-de-France ;",
    "ailleurs, pour un appartement, selon le type de commune (ville-centre, banlieue, petite agglomération ou zone "
    "rurale, d'après les unités urbaines de l'INSEE) ; pour une maison, la région quand elle est publiée "
    "(Auvergne-Rhône-Alpes, PACA, Hauts-de-France), sinon la « province ».",
])
R.p("Ces zones restent larges : l'indice « province » des maisons ne distingue pas le littoral breton, en forte "
    "hausse depuis 2020, d'une campagne plus calme. D'où l'étape suivante.")

R.titre("Étape 3 — L'écart local, mesuré par les ventes répétées", 3)
R.p("Quand un même logement est vendu deux fois, la comparaison de ses deux prix mesure l'évolution du marché à cet "
    "endroit, **à bien égal**. C'est la méthode des ventes répétées, celle des indices Case-Shiller aux "
    "États-Unis.")
R.image(FIG / "s6_paire.png", 15, "Schéma", "une paire de ventes répétées (exemple fictif)")
R.p("La " + lk("base DVF+ du Cerema", "dvfplus") + " contient toutes les ventes depuis 2014. Le modèle y retrouve les logements vendus deux "
    "fois : **même parcelle cadastrale, même type, même nombre de pièces, surface à ±3" + NBSP + "%**. Il écarte les "
    "achats sur plan (prix du neuf), les reventes à moins de deux ans (achat-revente après travaux) et les "
    "évolutions aberrantes (plus de +25" + NBSP + "% ou moins de −20" + NBSP + "% par an). Pour toute la France, "
    "cela fait **1,3 million de paires** dans 97 départements.")
R.p("Les paires d'une zone sont combinées par une régression : chaque paire dit « le niveau de l'année de revente "
    "moins le niveau de l'année d'achat vaut tant », et la régression trouve les niveaux annuels qui collent le "
    "mieux à toutes les paires à la fois. La zone retenue est la plus locale qui compte assez de paires :", garder=True)
R.puces([
    "la **commune**, si elle compte au moins 300 paires ;",
    "sinon son **agglomération** (unité urbaine), ou les communes rurales du département ;",
    "sinon le **département**.",
])

R.titre("Étape 4 — Pourquoi caler les ventes répétées sur l'INSEE", 3)
R.p("Utilisées seules, les ventes répétées **surestiment la hausse**. Sur les zones où l'INSEE publie un indice, "
    "elles montent toujours plus vite que lui :", garder=True)
R.image(FIG / "g2_biais.png", 15.5, "Graphique", "hausse 2014-2025 sur une même zone : ventes répétées et INSEE")
R.p("L'écart atteint environ 0,5 point par an pour les appartements et 1,5 à 2 points pour les maisons. La cause : "
    "**les travaux faits entre les deux ventes**. Une maison achetée à rénover puis revendue rénovée garde la même "
    "surface, mais pas la même qualité ; la méthode compte la différence comme une hausse du marché. Or le modèle B "
    "ajoute déjà les travaux du client : sans correction, il les compterait deux fois.")
R.p("La correction est simple : on ne garde des ventes répétées que **l'écart entre la zone du bien et toute la "
    "zone de l'indice INSEE**. Les travaux entre deux ventes touchent les deux de la même façon ; leur effet "
    "s'annule.")
R.formule("Indice local = indice INSEE de la zone × écart local",
          "écart local = ventes répétées de la zone du bien ÷ ventes répétées de toute la zone INSEE")
R.p("**Contrôle indépendant** : pour les maisons du Finistère, entre 2021 et 2025, l'indice local calé donne "
    "+13" + NBSP + "%, les prix médians DVF +14" + NBSP + "%, quand l'indice INSEE « province » ne donne que +5" +
    NBSP + "% et les ventes répétées brutes +23" + NBSP + "%. Le calage retrouve le bon ordre de grandeur. Il fait "
    "aussi apparaître les baisses locales que l'indice large ne voit pas : de 2021 à 2025, −10" + NBSP + "% pour les "
    "appartements de Bordeaux et −13" + NBSP + "% pour ceux de Nantes, contre +5" + NBSP + "% pour l'indice INSEE des "
    "villes-centres de province.")

R.titre("Étape 5 — La valeur, sur l'exemple", 3)
R.p("Le T3 de Juvignac a été acheté **178" + NBSP + "000" + NBSP + "€ le 22 juillet 2022**. La commune seule compte "
    "144 paires d'appartements, trop peu : la zone retenue est l'unité urbaine de Montpellier (%s paires), comparée "
    "à l'ensemble des banlieues de province, zone de l'indice INSEE (%s paires)." % (nb(LOC["paires"]),
                                                                                    nb(LOC["paires_zone"])))
R.image(FIG / "g1_indices_juvignac.png", 15.5, "Graphique", "les indices des appartements de Juvignac (base 100 en 2014)")
R.tableau(["Étape", "Calcul", "Résultat"], [
    ["Indice local à l'achat (3e trimestre 2022)", "INSEE %s × écart local 0,992" % nb(INS_ACHAT, 1), nb(I_ACHAT, 1)],
    ["Indice local à la valorisation (3e trimestre 2026)", "INSEE %s × écart local 0,975" % nb(INS_VALO, 1),
     nb(I_VALO, 1)],
    ["Évolution du marché", "%s ÷ %s − 1" % (nb(I_VALO, 1), nb(I_ACHAT, 1)), pct(I_VALO / I_ACHAT - 1, 1)],
    ["**Valeur estimée**", "178 000 € × %s ÷ %s" % (nb(I_VALO, 1), nb(I_ACHAT, 1)), "**" + eur(VAL_B) + "**"],
    ["Plus-value latente", "Valeur − prix d'achat", "−" + eur(178000 - VAL_B)],
    ["Pour comparaison : INSEE seul", "%s %s depuis l'achat" % ("Indice", pct(INS_VALO / INS_ACHAT - 1, 1)),
     eur(VAL_B_INSEE)],
], [5.6, 6.8, 3.6], align_droite=(2,), legende="le calcul du modèle B sur l'exemple")
R.p("Depuis l'achat, l'agglomération de Montpellier a fait 1,7 point de moins que les banlieues de province : la "
    "valeur est un peu plus basse qu'avec l'INSEE seul. La date de valorisation (novembre 2026) étant postérieure au "
    "dernier trimestre publié, le modèle retient ce trimestre et le signale. Après les dernières ventes DVF+ (juin "
    "2026), l'écart local reste celui du dernier trimestre connu.")

R.titre("Le contrôle par les autres ventes de l'adresse", 3)
R.p("Le modèle recherche automatiquement les autres ventes du même type de bien, de surface proche (±5" + NBSP +
    "%), à la même adresse, et les réactualise avec le même indice. Si l'une s'écarte de plus de 20" + NBSP + "% de "
    "la valeur estimée, elle est signalée : il s'agit probablement d'un autre lot ou d'une vente hors marché.")
R.p("**Sur l'exemple**, un autre T3 de la résidence s'est vendu 157" + NBSP + "000" + NBSP + "€ en octobre 2025. "
    "Réactualisé, il vaut 156" + NBSP + "077" + NBSP + "€, à −9" + NBSP + "% de la valeur estimée : l'écart reste "
    "sous le seuil de 20" + NBSP + "%, la valeur est jugée cohérente.")

R.titre("Les alertes", 3)
R.tableau(["Alerte", "Ce qu'elle veut dire"], [
    ["Prix de départ = prix de marché ?", "Succession, donation, achat entre proches ou achat sur plan : le prix de "
     "départ n'est peut-être pas un prix de marché, et l'erreur se retrouve dans la valeur."],
    ["Durée de détention supérieure à 10 ans", "Plus l'achat est ancien, plus le bien a pu s'écarter de sa zone : "
     "recouper avec un autre modèle."],
    ["Achat antérieur à 2014", "Avant les ventes DVF+, l'indice local suit l'INSEE avec l'écart local de 2014."],
    ["Trimestre de valorisation non publié", "L'INSEE publie avec environ trois mois de retard : le dernier "
     "trimestre publié est repris."],
    ["Ventes de l'adresse incohérentes", "Une autre vente réactualisée s'écarte de plus de 20" + NBSP + "%."],
    ["Écart entre l'indice local et l'INSEE", "Plus de 10" + NBSP + "% d'écart de valeur : le marché local s'écarte "
     "de la moyenne, à recouper avec les ventes récentes du quartier."],
    ["Données DVF+ anciennes", "Dernières ventes de plus d'un an : déposer la nouvelle livraison du Cerema."],
], [5.2, 10.8], legende="les alertes du modèle B")

R.titre("4.4 Forces", 2)
R.puces([
    "**Le meilleur comparable possible : le bien lui-même.** Toutes ses particularités sont dans son prix d'achat.",
    "**Une donnée que le gestionnaire possède déjà** : l'acte notarié est dans le dossier du client.",
    "**Une mise à jour automatique** à chaque publication des indices, avec la même méthode chaque année.",
    "**Un indice local, partout en France**, corrigé du biais des travaux et calé sur l'indice officiel.",
    "**Il fonctionne là où les ventes manquent** : maison isolée, bien de caractère, petite commune.",
    "**Il donne la plus-value latente** et se vérifie seul sur les autres ventes de l'adresse.",
])

R.titre("4.5 Limites et parades", 2)
R.tableau(["Limite", "Parade"], [
    ["Le prix de départ n'est pas toujours un prix de marché (succession, donation, achat entre proches, achat sur "
     "plan, meubles inclus).", "Le mode d'acquisition est saisi et déclenche une alerte."],
    ["Le bien a pu changer depuis l'achat (travaux, usure, extension).", "Saisie des travaux réactualisés ; l'usure "
     "n'est pas captée."],
    ["Plus l'achat est ancien, moins la valeur est fiable.", "Alerte au-delà de 10 ans ; confronter aux autres "
     "modèles."],
    ["L'indice suit une zone, pas le bien ; une petite commune est regroupée avec d'autres (Santec, sur le littoral "
     "du Finistère, suit tout le Finistère : 23 paires dans la commune).", "Zone et nombre de paires affichés ; "
     "piste : communes voisines."],
    ["Retard des données : DVF+ six mois, INSEE trois mois.", "Dernier trimestre repris, avec alerte."],
    ["DVF+ se télécharge à la main (le site du Cerema refuse les scripts, son API ne répond que commune par "
     "commune).", "Un téléchargement de 1,6" + NBSP + "Go deux fois par an ; un script calcule ensuite tout en une "
     "minute."],
    ["Pas de prix d'achat (bien hérité sans valeur connue).", "Utiliser la valeur de la déclaration de succession "
     "comme point de départ, ou les autres modèles."],
    ["Alsace-Moselle et Mayotte : pas de ventes DVF.", "L'indice INSEE seul est utilisé."],
], [8.0, 8.0], legende="les limites du modèle B")

R.titre("4.6 Pistes d'amélioration", 2)
R.puces([
    "**Téléchargement automatique de DVF+** dès que l'API du Cerema sera fiable.",
    "**Écart réel entre un bien et sa zone** : la dispersion des paires de ventes autour de l'indice mesure de "
    "combien un bien peut s'écarter du marché, et donnerait une fourchette autour de la valeur.",
    "**Communes voisines** : pour une petite commune, regrouper ses voisines les plus proches plutôt que tout le "
    "département (le littoral du Léon plutôt que tout le Finistère).",
    "**Recalage automatique** : quand le bien se revend, ou qu'un lot identique de l'immeuble se vend, recaler la "
    "valeur sur ce prix réel.",
    "**Passoires achetées avant 2021** : corriger les logements F ou G achetés avant la loi Climat, que l'indice "
    "moyen de la zone surévalue.",
])

# ================================================================ 5. ensemble
R.titre("5. Les trois modèles ensemble")
R.titre("5.1 En quoi ils se complètent", 2)
R.p("Aucun modèle n'est le meilleur partout. Chacun est solide là où les autres sont fragiles :", garder=True)
R.tableau(["Situation", "Modèle le plus fiable", "Pourquoi"], [
    ["Logement courant en ville, libre", "Modèle existant, corrigé du DPE", "Beaucoup de ventes comparables récentes."],
    ["Bien loué, investissement locatif", "Modèle A", "Seul à intégrer le loyer, les charges et la taxe foncière."],
    ["Bien atypique (dernier étage avec vue, grande maison, terrain)", "Modèle B",
     "Le prix payé contient ses particularités."],
    ["Commune avec peu de ventes", "Modèle B, puis A", "Ils ne dépendent pas des ventes de la rue."],
    ["Marché qui a beaucoup bougé", "Modèle B", "Il suit l'évolution locale trimestre par trimestre."],
    ["Achat ancien (plus de 10 ans) ou hérité", "Modèle existant ; A si le bien est loué",
     "Le prix de départ est trop ancien, ou absent."],
    ["Logement classé F ou G", "Modèle A et modèle existant corrigé du DPE", "Coût des travaux et décote de "
     "l'étiquette."],
    ["Suivi annuel du patrimoine (IFI au 1er janvier)", "Modèle B", "Mise à jour automatique, même méthode chaque "
     "année."],
], [5.6, 4.6, 5.8], legende="quel modèle pour quelle situation")
R.p("Leurs **données** se complètent aussi : le modèle existant utilise les ventes voisines, le modèle A les loyers "
    "et les charges, le modèle B l'historique du bien. Quand trois méthodes indépendantes convergent, la valeur est "
    "solide ; quand elles divergent, l'écart désigne une question à poser.")

R.titre("5.2 La confrontation sur l'exemple de Juvignac", 2)
R.image(FIG / "g3_confrontation.png", 14, "Graphique", "les trois modèles sur le T3 de Juvignac")
R.tableau(["Modèle", "Valeur", "Ce que dit le résultat"], [
    ["Modèle existant", eur(COMPARAISON), "Les ventes de la rue, toutes étiquettes confondues."],
    ["Modèle existant corrigé du DPE", eur(COMPARAISON_DPE), "Le bien, classé C, est moins performant que la moyenne "
     "très récente de la commune : −5,7" + NBSP + "%."],
    ["Modèle B", eur(VAL_B), "Le prix payé en 2022, corrigé de la baisse locale (−3,2" + NBSP + "%)."],
    ["Modèle A", eur(VAL_A), "La valeur pour un investisseur : le bail est au prix du marché, mais les charges "
     "(2" + NBSP + "238" + NBSP + "€ par an) pèsent sur le revenu net."],
], [4.6, 2.8, 8.6], align_droite=(1,), legende="lecture des résultats")
R.p("Deux méthodes indépendantes, l'une fondée sur les ventes voisines, l'autre sur l'historique du bien, "
    "convergent à **172" + NBSP + "000" + NBSP + "€ environ pour le bien libre**. Le modèle A, 12" + NBSP + "% "
    "plus bas, mesure ce que vaut le bien **en tant que placement** : il rapporte 3,2" + NBSP + "% net, moins que "
    "l'OAT. Pour le client, la question n'est pas seulement « combien vaut mon bien ? » mais « dois-je le garder ? ». "
    "Le prix affiché, 175" + NBSP + "000" + NBSP + "€ honoraires inclus pour un bien vendu loué, se situe dans le "
    "haut de la fourchette.")

R.titre("5.3 Une lecture conseillée pour le collaborateur", 2)
R.etapes([
    "**Calculer les trois valeurs**, à partir de la fiche du bien.",
    "**Si elles sont proches** (moins de 10" + NBSP + "% d'écart), retenir la fourchette et le modèle le plus adapté "
    "à la situation (voir 5.1).",
    "**Si elles s'écartent**, lire les alertes : bail très au-dessus ou au-dessous du marché, DPE F ou G, prix de "
    "départ hors marché, achat ancien, indice local très différent de l'INSEE.",
    "**Retenir la valeur selon l'usage** : valeur libre (modèle existant, modèle B) pour une vente, une donation ou "
    "l'IFI d'un bien libre ; valeur occupée et rendement (modèle A) pour un bien loué et le conseil d'arbitrage.",
    "**Conserver les trois valeurs** dans la fiche du bien : elles justifient la valeur retenue en cas de question "
    "du client ou de l'administration.",
])

R.titre("5.4 Ce que ces modèles changent pour un gestionnaire de patrimoine", 2)
R.tableau(["Usage", "Modèles", "Ce qui change"], [
    ["Bilan patrimonial", "Les trois", "Une valeur argumentée par trois méthodes, avec une fourchette, au lieu d'une "
     "estimation extérieure."],
    ["IFI", "B, puis A et existant", "Une valeur au 1er janvier recalculée automatiquement chaque année ; une valeur "
     "occupée pour un bien loué."],
    ["Arbitrage : garder ou vendre", "A et B", "Rendement net réel face à l'OAT ; plus-value latente."],
    ["Transmission (donation, succession)", "Les trois", "Une valeur vénale justifiée par des méthodes "
     "concordantes."],
    ["Allocation", "A", "Le rendement de l'immobilier détenu en direct, comparable à celui des SCPI."],
    ["Suivi du patrimoine", "B", "Tous les biens remis à jour chaque trimestre ; alerte quand un modèle diverge."],
], [4.4, 3.4, 8.2], legende="les usages pour les desks")

# ================================================================ 6. mise en œuvre
R.titre("6. Mise en œuvre")
R.titre("6.1 Ce qui est livré", 2)
R.tableau(["Livrable", "Contenu"], [
    ["Ce document", "Le principe, les données, les calculs, les forces et les limites des deux modèles."],
    ["Maquette du modèle A (Excel)", "Mode d'emploi, Saisie, Calcul pas à pas, Taux de marché, Sensibilité, DPE, "
     "Données, Sources et limites. Chaque formule est visible et expliquée à côté de son résultat."],
    ["Maquette du modèle B (Excel)", "Mode d'emploi, Saisie (choix de l'indice), Calcul, Contrôle par les ventes de "
     "l'adresse, Comparaison des indices, Indice (INSEE, ventes répétées, écart local), Sources et limites."],
    ["Outil de démonstration (Python)", "Une page locale où l'on saisit une adresse : l'outil interroge toutes les "
     "sources, calcule le modèle existant, sa correction DPE et les deux nouveaux modèles, avec leurs alertes. Le "
     "code du modèle existant n'est pas modifié."],
], [4.6, 11.4], legende="les livrables")
R.p("Les maquettes reprennent l'exemple de Juvignac et donnent les mêmes valeurs que l'outil, à l'euro près. "
    "Une légende de couleurs distingue les cases à saisir, les données importées et les calculs.")

R.titre("6.2 Ce qui est automatique et ce qui reste manuel", 2)
R.tableau(["Donnée", "Fréquence", "Action nécessaire"], [
    ["Géocodage, DPE, audits ADEME, OAT, indices INSEE", "Continue à trimestrielle", "Aucune : appels d'API, "
     "mis en cache."],
    ["Ventes DVF", "Semestrielle", "Aucune : le fichier le plus récent est téléchargé."],
    ["Carte des loyers, fichier REI, unités urbaines", "Annuelle", "Indiquer l'adresse du nouveau millésime à sa "
     "publication."],
    ["DVF+ du Cerema", "Semestrielle", "Télécharger le dossier csv (1,6" + NBSP + "Go), puis lancer le script de "
     "préparation (une minute)."],
    ["Charges d'un lot moyen ; écarts de prix par étiquette DPE", "Annuelle", "Mise à jour manuelle (baromètre "
     "Matera, étude des notaires)."],
], [5.6, 3.4, 7.0], legende="le calendrier de mise à jour")

R.titre("6.3 L'intégration dans Dum⁴Bo", 2)
R.etapes([
    "**Modèle de données** : ajouter à la fiche du bien (MdD_Immo) le prix et la date d'achat, le mode "
    "d'acquisition, les travaux, le loyer du bail, les charges, la taxe foncière et la classe DPE.",
    "**Connecteurs** : brancher les sources publiques de l'annexe B, avec un cache et une date de mise à jour par "
    "source.",
    "**Modèles de valorisation** : MdV_Immo_Rendement et MdV_Immo_Achat, à côté du modèle existant et de sa "
    "correction DPE, avec un écran de confrontation des trois valeurs.",
    "**Restitution** : les trois valeurs, la fourchette et les alertes dans le bilan patrimonial et le calcul de "
    "l'IFI.",
    "**Contrôle de qualité** : à chaque vente d'un bien client, comparer le prix obtenu aux trois estimations, pour "
    "mesurer l'erreur de chaque modèle et ajuster ses paramètres.",
])

# ================================================================ annexes
R.titre("Annexe A — La correction DPE du modèle existant")
R.p("**Principe.** Les notaires publient chaque année l'écart de prix de chaque étiquette par rapport à un logement "
    "classé D, par région et par type de logement. Le prix médian de la commune mêle toutes les étiquettes : il "
    "contient déjà leur écart moyen. On ne corrige donc que la différence entre le bien et cette moyenne.")
R.formule("Valeur corrigée = valeur du modèle existant × (1 + écart du bien) ÷ (1 + écart moyen de la commune)")
cl = E["dpe"]["classes"]
n_app = sum(v[2] for v in cl.values())
R.tableau(["Classe", "Écart de prix (appartements, Occitanie)", "DPE d'appartements à Juvignac", "Part"],
          [[c, pct(cl[c][0], 1, True) if cl[c][0] else "référence", nb(cl[c][2]), pct(cl[c][2] / n_app, 0)]
           for c in "ABCDEFG"],
          [2.4, 5.4, 5.0, 3.2], align_droite=(1, 2, 3),
          legende="écarts de prix par étiquette (notaires, ventes 2024) et étiquettes de la commune (ADEME)")
R.p("**Calcul sur l'exemple.** Écart moyen de la commune, pondéré par les étiquettes : +13,5" + NBSP + "%. Écart du "
    "bien, classé C : +7" + NBSP + "%. Correction : 1,07 ÷ 1,135 − 1 = −5,7" + NBSP + "%. Valeur corrigée : " +
    eur(COMPARAISON) + " × 0,943 = **" + eur(COMPARAISON_DPE) + "**.")
R.p("La classe du bien est saisie, ou retrouvée à l'adresse dans la " + lk("base DPE de l'ADEME", "dpe") +
    ". La correction est une "
    "fonction séparée, appliquée après le calcul du modèle existant, dont le code n'est pas modifié. Les écarts "
    "par étiquette viennent d'une étude publiée une fois par an : c'est une donnée à mettre à jour à la main.")

R.titre("Annexe B — Les sources de données en détail")
R.tableau(["Source", "Adresse d'accès", "Format", "Mise à jour"], [
    ["Géocodage (IGN, Géoplateforme)", [lk("Documentation", "geo"), "API : data.geopf.fr/geocodage/search"],
     "API JSON", "Continue"],
    ["DVF géolocalisé (DGFiP, Etalab)", [lk("Jeu de données sur data.gouv.fr", "dvf"),
     "Fichiers : files.data.gouv.fr/geo-dvf/latest/csv/"], "CSV par commune", "Semestrielle"],
    ["Carte des loyers 2025 (ANIL, DHUP)", [lk("Jeu de données sur data.gouv.fr", "loyers")], "CSV par segment",
     "Annuelle"],
    ["Fichier REI 2025 (DGFiP)", [lk("Jeu de données sur data.economie.gouv.fr", "rei")], "API (Opendatasoft)",
     "Annuelle"],
    ["Base DPE des logements (ADEME)", [lk("Jeu de données sur data.ademe.fr", "dpe"),
     "API : data.ademe.fr/data-fair/api/v1/datasets/dpe03existant"], "API JSON", "Continue"],
    ["Audits énergétiques (ADEME)", [lk("Jeu de données sur data.ademe.fr", "audits"),
     "API : data.ademe.fr/data-fair/api/v1/datasets/ync2epx48x9azbdnggbygqp0"], "API JSON", "Hebdomadaire"],
    ["OAT à 10 ans (BCE)", [lk("Série IRS sur le portail de la BCE", "oat"),
     "API : data-api.ecb.europa.eu/service/data/IRS/"], "API CSV", "Mensuelle"],
    ["Indices Notaires-Insee (INSEE)", [lk("Portail des API de l'INSEE", "insee_api"),
     "API : api.insee.fr/series/BDM/data/SERIES_BDM/{identifiant}"], "API SDMX", "Trimestrielle"],
    ["Unités urbaines 2020 (INSEE)", [lk("Page de la base sur insee.fr", "uu")], "Fichier Excel", "Annuelle"],
    ["DVF+ open data (Cerema)", [lk("Documentation", "dvfplus"), lk("Fichiers (dossier csv)", "dvfplus_fichiers")],
     "CSV par région", "Semestrielle"],
    ["Écarts de prix par étiquette DPE", "Notaires de France, « La valeur verte des logements », ventes 2024",
     "Publication", "Annuelle"],
    ["Charges de copropriété d'un lot moyen", "Baromètre Matera", "Publication", "Annuelle"],
], [4.4, 6.3, 2.6, 2.7], taille=9, legende="les adresses d'accès aux sources")
R.p("Exemples de séries INSEE utilisées : appartements des banlieues de province (" + SERIE("010567067") + "), "
    "maisons de province (" + SERIE("010567075") + "), appartements de l'agglomération de Lyon (" +
    SERIE("010567011") + "). Toutes sont corrigées des variations "
    "saisonnières, en base 100 en 2015.")

R.titre("Annexe C — Glossaire")
R.tableau(["Terme", "Définition"], [
    ["DVF", "Demandes de valeurs foncières : les ventes immobilières enregistrées par la DGFiP, avec prix, date et "
     "surface. Cinq ans d'historique en accès libre."],
    ["DVF+", "Version enrichie de DVF publiée par le Cerema, avec toutes les ventes depuis 2014 et la parcelle de "
     "chaque bien."],
    ["Ventes répétées", "Méthode qui mesure l'évolution des prix à partir des logements vendus deux fois."],
    ["Écart local", "Rapport entre l'évolution des ventes répétées de la zone du bien et celle de toute la zone de "
     "l'indice INSEE."],
    ["Unité urbaine", "Commune ou ensemble de communes au bâti continu (définition de l'INSEE) : l'agglomération."],
    ["Taux de capitalisation", "Revenu net annuel ÷ prix : le rendement que les acheteurs acceptent."],
    ["Revenu net", "Loyers encaissés, moins vacance, frais, charges non récupérées et taxe foncière."],
    ["OAT", "Obligation assimilable du Trésor : un prêt à l'État français. Son taux à 10 ans sert de référence "
     "sans risque."],
    ["DPE", "Diagnostic de performance énergétique, de A (économe) à G (passoire thermique)."],
    ["VEFA", "Vente en l'état futur d'achèvement : un achat sur plan, au prix du neuf."],
    ["IFI", "Impôt sur la fortune immobilière, calculé sur la valeur des biens au 1er janvier."],
    ["Plus-value latente", "Valeur estimée − prix d'achat − travaux, avant impôt."],
], [3.8, 12.2], legende="les termes employés")

R.entete_pied("Benjamin Danielou · Deux modèles de valorisation immobilière")


# ---------------------------------------------------------------- deux passes : pages du sommaire
def pages_des_titres(docx):
    import pymupdf
    with tempfile.TemporaryDirectory() as tmp:
        subprocess.run([SOFFICE, "--headless", "--convert-to", "pdf", "--outdir", tmp, str(docx)],
                       check=True, capture_output=True)
        pdf = pymupdf.open(Path(tmp) / (Path(docx).stem + ".pdf"))
        textes = [" ".join(pdf[k].get_text().split()) for k in range(len(pdf))]
        pdf.close()
    # les pages du sommaire (elles contiennent beaucoup de titres) sont sautées
    sommaire = [k for k, t in enumerate(textes) if sum(" ".join(x.split()) in t for _, x in R.titres) >= 5]
    pages, debut = {}, max(sommaire) + 1
    for niveau, titre in R.titres:
        cible = " ".join(titre.split())
        for k in range(debut, len(textes)):
            if cible in textes[k]:
                pages[titre] = k + 1
                debut = k
                break
    return pages, len(textes)


# ---------------------------------------------------------------- les commentaires de Benjamin (27/11/2026)
# Ajoutés à la relecture pour que le lecteur comprenne bien : (début du paragraphe, mot ancré, commentaire).
COMMENTAIRES = [
    ("Une mise à jour automatique", "saisie",
     "l'outil refait simplement : prix d'achat × indice du dernier trimestre ÷ indice à l'achat. Pour l'IFI, on met "
     "la date de valorisation au 1er janvier et la valeur sort sans rien ressaisir."),
    ("donner une valeur occupée", "donation",
     "Explication : Un bien loué se vend en général moins cher qu'un bien libre : l'acheteur ne peut pas y habiter, "
     "et il hérite du locataire et de son loyer. Pour l'IFI ou une donation, l'administration admet qu'un bien loué "
     "soit évalué en tenant compte de cette occupation (moins chère)"),
    ("Le calcul est illustré sur l'exemple", "provisions",
     "À Juvignac : Provisions versées : 150 € × 12 = 1 800 € par an. Charges récupérables réelles : 1 485 € par an. "
     "Régularisation : le propriétaire rend 315 € au locataire."),
    ("La taxe foncière du logement type est estimée", "50",
     "La taxe foncière n'est pas calculée sur toute la valeur locative, mais sur la moitié : le Code général des "
     "impôts (article 1388) applique un abattement forfaitaire de 50 %"),
]


def ajouter_commentaires(doc):
    """Ancre chaque commentaire sur son mot, en coupant le passage de texte qui le contient."""
    import copy
    from docx.oxml.ns import qn
    from docx.text.paragraph import Paragraph
    from docx.text.run import Run
    for debut, mot, texte in COMMENTAIRES:
        par = next((Paragraph(p, doc._body) for p in doc.element.body.iter(qn("w:p"))
                    if "".join(t.text or "" for t in p.iter(qn("w:t"))).startswith(debut)), None)
        run = next((r for r in par.runs if mot in r.text), None) if par else None
        if run is None:
            raise SystemExit("Commentaire non ancré : %s / %s" % (debut, mot))
        avant, apres = run.text.split(mot, 1)
        r = run._r
        for morceau, cote in ((avant, "avant"), (apres, "apres")):
            if morceau:
                copie = copy.deepcopy(r)
                Run(copie, par).text = morceau
                (r.addprevious if cote == "avant" else r.addnext)(copie)
        run.text = mot
        doc.add_comment(run, text=texte, author="Benjamin Danielou", initials="BD")


if __name__ == "__main__":
    sortie = Path(sys.argv[1]).resolve()
    with tempfile.TemporaryDirectory() as tmp:
        brouillon = Path(tmp) / "brouillon.docx"
        R.remplir_sommaire({t: 0 for _, t in R.titres})
        R.enregistrer(brouillon)
        pages, total = pages_des_titres(brouillon)
    # seconde passe : le même document, avec les vrais numéros
    for par in R.doc.paragraphs:
        if par.style.name in ("toc 1", "toc 2"):
            texte = next((r.text for r in par.runs if r.text and not r.text.startswith("\t")), "")
            for r in par.runs:
                if r.text.startswith("\t"):
                    r.text = "\t" + str(pages.get(texte, ""))
    manquants = [t for _, t in R.titres if t not in pages]
    ajouter_commentaires(R.doc)
    R.enregistrer(sortie)
    print("ok", sortie.name, "|", total, "pages | titres sans page :", manquants)
