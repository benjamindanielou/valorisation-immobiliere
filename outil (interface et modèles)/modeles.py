"""Les deux nouveaux modèles de valorisation, branchés sur leurs sources.

Modèle A — valeur de rendement : le bien vaut ce qu'il rapporte. Revenu net
annuel ÷ taux de capitalisation du marché local, moins les travaux qu'un
logement classé F ou G impose avant de pouvoir être loué. Un bail au-dessus du
loyer de marché n'est pas capitalisé pour toujours : on capitalise le loyer de
marché et on ajoute le surplus de revenu du bail sur la durée d'un bail (3 ans).

Modèle B — prix d'achat réactualisé : le bien est son propre comparable. Prix
payé × (indice des prix aujourd'hui ÷ indice des prix à la date d'achat).

Les calculs sont ceux des deux maquettes Excel ; ce module les rend utilisables
sur toute la France, en allant chercher seul les données publiques :

- loyers : Carte des loyers 2025 (ANIL, DHUP), toutes les communes sauf Mayotte ;
- prix médians : les ventes DVF déjà téléchargées par le modèle par comparaison
  (toute la France sauf l'Alsace-Moselle et Mayotte, que DVF ne couvre pas) ;
- taux de taxe foncière : DGFiP (data.economie.gouv.fr), toutes les communes ;
- OAT 10 ans : API de la Banque centrale européenne (taux mensuel) ;
- DPE : API DPE logements de l'ADEME ;
- indices de prix : API BDM de l'INSEE (indices Notaires-Insee), le plus fin
  disponible pour l'adresse : département en Île-de-France, région en
  Auvergne-Rhône-Alpes, Provence-Alpes-Côte d'Azur et Hauts-de-France,
  « province » ailleurs en métropole, France entière outre-mer.

Toutes les sources sont publiques, gratuites et automatiques, partout en France (les données
récupérées par Claude, Normi et Immo Data, ont été retirées le 27/11/2026).
"""

import csv
import io
import json
import math
import re
import statistics
import time
import urllib.error
import urllib.parse
import urllib.request
from datetime import date, timedelta
from pathlib import Path

ICI = Path(__file__).resolve().parent
CACHE = ICI / "cache_sources"
UN_JOUR = 24 * 3600

# ---- Sources ------------------------------------------------------------------
CARTE_LOYERS = ("https://static.data.gouv.fr/resources/"
                "carte-des-loyers-indicateurs-de-loyers-dannonce-par-commune-en-2025/")
FICHIERS_LOYERS = {
    "T1-T2": "20251211-144934/pred-app12-mef-dhup.csv",
    "T3 et plus": "20251211-144951/pred-app3-mef-dhup.csv",
    "Appartement": "20251211-145010/pred-app-mef-dhup.csv",
    "Maison": "20251211-145039/pred-mai-mef-dhup.csv",
}
# Surface du logement type de chaque segment de la Carte des loyers.
SURFACE_TYPE = {"T1-T2": 37, "T3 et plus": 72, "Appartement": 52, "Maison": 92}

OAT_URL = ("https://data-api.ecb.europa.eu/service/data/IRS/"
           "M.FR.L.L40.CI.0000.EUR.N.Z?lastNObservations=1&format=csvdata")
FISCALITE_URL = ("https://data.economie.gouv.fr/api/explore/v2.1/catalog/datasets/"
                 "fiscalite-locale-des-particuliers-geo/records?select=exercice,taux_global_tfb"
                 "&order_by=exercice%20desc&limit=1&where=insee_com%3D%22{insee}%22")
ADEME_URL = ("https://data.ademe.fr/data-fair/api/v1/datasets/dpe03existant/lines?size=100"
             "&select=etiquette_dpe,date_etablissement_dpe,surface_habitable_logement,type_batiment"
             "&sort=-date_etablissement_dpe&qs=")
INSEE_URL = "https://api.insee.fr/series/BDM/data/SERIES_BDM/%s"

# ---- Indices Notaires-Insee (corrigés des variations saisonnières, base 100 en 2015)
# Pour chaque zone : (appartements, maisons, ensemble). None : pas de série publiée.
INSEE_ZONES = {
    "Paris": ("010567013", None, None),
    "Seine-et-Marne": ("010567015", "010567019", "010567017"),
    "Yvelines": ("010567021", "010567025", "010567023"),
    "Essonne": ("010567027", "010567031", "010567029"),
    "Hauts-de-Seine": ("010567033", "010567037", "010567035"),
    "Seine-Saint-Denis": ("010567039", "010567043", "010567041"),
    "Val-de-Marne": ("010567045", "010567049", "010567047"),
    "Val-d'Oise": ("010567051", "010567055", "010567053"),
    "Île-de-France": ("010567077", "010567091", "010567079"),
    "Auvergne-Rhône-Alpes": ("010567129", "010567133", "010567131"),
    "Provence-Alpes-Côte d'Azur": ("010567111", "010567115", "010567113"),
    "Hauts-de-France": ("010567123", "010567127", "010567125"),
    "Province": ("010567063", "010567075", "010567073"),
    "France métropolitaine": ("010567057", "010567061", "010567059"),
    "France (hors Mayotte)": ("010567117", "010567121", "010567119"),
    # Séries plus fines, branchées le 27/11/2026 : trois grandes agglomérations, et les appartements de
    # province selon le type de commune (unités urbaines 2020 de l'INSEE).
    "Agglomération de Lyon": ("010567011", None, None),
    "Agglomération de Marseille": ("010567007", None, None),
    "Agglomération de Lille": (None, "010567009", None),
    "Province, villes-centres": ("010567071", None, None),
    "Province, banlieues": ("010567067", None, None),
    "Province, petites agglomérations et zones rurales": ("010567069", None, None),
}
# Unités urbaines 2020 des agglomérations qui ont leur propre indice.
AGGLOMERATIONS = {"00760": "Agglomération de Lyon", "00759": "Agglomération de Marseille",
                  "59702": "Agglomération de Lille"}
UU_URL = "https://www.insee.fr/fr/statistiques/fichier/4802589/UU2020_au_01-01-2025.zip"


def _feuille_xlsx(contenu, nom_fichier):
    """Les lignes d'une feuille d'un classeur .xlsx, lues directement dans le XML (le fichier de l'INSEE a
    une feuille de style que openpyxl refuse)."""
    import zipfile
    import xml.etree.ElementTree as ET
    ns = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
    x = zipfile.ZipFile(io.BytesIO(contenu))
    chaines = [''.join(s.itertext()) for s in ET.fromstring(x.read("xl/sharedStrings.xml")).findall("m:si", ns)]
    for ligne in ET.fromstring(x.read(nom_fichier)).find("m:sheetData", ns):
        valeurs = []
        for c in ligne:
            v = c.find("m:v", ns)
            valeurs.append(chaines[int(v.text)] if (v is not None and c.get("t") == "s")
                           else (v.text if v is not None else ""))
        yield valeurs


def unites_urbaines():
    """{code commune: (statut C/B/I/H, code de l'unité urbaine, tranche de taille)} : base des unités
    urbaines 2020 de l'INSEE. Tranche 0 : hors unité urbaine ; 1-2 : moins de 10 000 habitants ;
    3 et plus : 10 000 habitants et plus. Gardée un an dans cache_sources/."""
    import zipfile
    fichier = CACHE / "uu2020_v2.json"
    if fichier.exists() and time.time() - fichier.stat().st_mtime < 365 * UN_JOUR:
        return json.loads(fichier.read_text(encoding="utf-8"))
    z = zipfile.ZipFile(io.BytesIO(_lire_url(UU_URL, "uu2020.zip", 365 * UN_JOUR)))
    xlsx = z.read(z.namelist()[0])
    tranches = {l[0]: l[2] for l in _feuille_xlsx(xlsx, "xl/worksheets/sheet2.xml") if len(l) > 2 and l[0][:1].isdigit()}
    # (statut, code de l'unité urbaine, tranche de taille, nom de la commune, nom de l'unité urbaine)
    communes = {l[0]: (l[5], l[2], int(tranches.get(l[2], "0") or 0), l[1], l[3])
                for l in _feuille_xlsx(xlsx, "xl/worksheets/sheet3.xml")
                if len(l) > 5 and re.fullmatch(r"[0-9][0-9AB][0-9]{3}", l[0])}
    fichier.write_text(json.dumps(communes), encoding="utf-8")
    return communes
DEPARTEMENTS_IDF = {"75": "Paris", "77": "Seine-et-Marne", "78": "Yvelines", "91": "Essonne",
                    "92": "Hauts-de-Seine", "93": "Seine-Saint-Denis", "94": "Val-de-Marne",
                    "95": "Val-d'Oise"}
REGIONS = {
    "Auvergne-Rhône-Alpes": {"01", "03", "07", "15", "26", "38", "42", "43", "63", "69", "73", "74"},
    "Provence-Alpes-Côte d'Azur": {"04", "05", "06", "13", "83", "84"},
    "Hauts-de-France": {"02", "59", "60", "62", "80"},
}
TYPES_INDICE = ("Appartements", "Maisons", "Ensemble")

# ---- Repères (onglet « Données » de la maquette A) ------------------------------
TF_M2_REPERE = 1419 / 70   # taxe foncière d'un 70 m² à Clermont, Meilleurtaux 2024
COPRO_REPERE = 913         # charges de copropriété par lot et par an, Matera 2025
DATES_DPE = {"G": date(2025, 1, 1), "F": date(2028, 1, 1), "E": date(2034, 1, 1)}
VENTES_MIN = 10            # en dessous, un prix médian ne dit pas grand-chose


# ---- Téléchargements, avec cache sur disque ------------------------------------
def _lire_url(url, nom, duree):
    """Le contenu d'une adresse web, gardé `duree` secondes dans cache_sources/."""
    CACHE.mkdir(exist_ok=True)
    fichier = CACHE / nom
    if fichier.exists() and time.time() - fichier.stat().st_mtime < duree:
        return fichier.read_bytes()
    requete = urllib.request.Request(url, headers={"User-Agent": "maquette-valorisation"})
    with urllib.request.urlopen(requete, timeout=60) as r:
        contenu = r.read()
    fichier.write_bytes(contenu)
    return contenu


def _nombre(texte):
    try:
        return float(str(texte).replace(",", "."))
    except ValueError:
        return None


def loyer_marche(insee, segment):
    """La ligne de la Carte des loyers pour une commune et un segment."""
    brut = _lire_url(CARTE_LOYERS + FICHIERS_LOYERS[segment],
                     "loyers_%s.csv" % segment.replace(" ", "_"), 180 * UN_JOUR)
    for ligne in csv.DictReader(io.StringIO(brut.decode("utf-8", "replace")), delimiter=";"):
        if ligne["INSEE_C"] == insee:
            return {"loyer": _nombre(ligne["loypredm2"]), "bas": _nombre(ligne["lwr.IPm2"]),
                    "haut": _nombre(ligne["upr.IPm2"]), "r2": _nombre(ligne["R2_adj"]),
                    "annonces": int(_nombre(ligne["nbobs_com"]) or 0), "niveau": ligne["TYPPRED"]}
    return None


def oat():
    """Dernier taux mensuel de l'OAT 10 ans publié par la BCE : (taux, mois)."""
    texte = _lire_url(OAT_URL, "oat.csv", UN_JOUR).decode("utf-8")
    ligne = list(csv.DictReader(io.StringIO(texte)))[-1]
    return float(ligne["OBS_VALUE"]) / 100, ligne["TIME_PERIOD"]


def taux_taxe_fonciere(insee):
    """Taux global de taxe foncière bâtie voté dans la commune (DGFiP) : (taux, année).

    Paris, Lyon et Marseille votent leur taux pour toute la ville, alors que DVF et
    la Base Adresse Nationale les découpent en arrondissements."""
    if insee.startswith("751"):
        insee = "75056"
    elif insee.startswith("132"):
        insee = "13055"
    elif insee.startswith("6938"):
        insee = "69123"
    try:
        d = json.loads(_lire_url(FISCALITE_URL.format(insee=insee), "tfb_%s.json" % insee, 30 * UN_JOUR))
        r = d["results"][0]
        return float(r["taux_global_tfb"]) / 100, r["exercice"]
    except Exception:
        return None, None


# ---- Taxe foncière estimée, à partir de données publiques seulement ---------------
# La taxe foncière d'un bien précis n'est publiée nulle part (secret fiscal) : seul l'avis
# du client la donne. À défaut, on l'estime pour toute commune française avec le fichier
# REI de la DGFiP (recensement des éléments d'imposition, data.gouv.fr, annuel) :
#   - valeur locative cadastrale moyenne d'un logement de la commune = bases nettes de taxe
#     d'habitation des résidences secondaires et des logements vacants ÷ leur nombre
#     (seuls logements encore imposés à la taxe d'habitation, donc seuls dont la base est
#     publiée) ;
#   - ÷ surface moyenne des logements vendus dans la commune (DVF, fichier DVF du modèle par comparaison) ;
#   - × 50 % (la base de taxe foncière est la moitié de la valeur locative) ;
#   - × taux votés : taxe foncière bâtie (commune, intercommunalité, syndicats, taxe
#     spéciale d'équipement) + taxe d'enlèvement des ordures ménagères (récupérable sur le
#     locataire, mais comptée ici puisque le loyer est pris charges comprises).
REI_URL = ("https://data.economie.gouv.fr/api/v2/catalog/datasets/impots-locaux-fichier-de-recensement-"
           "des-elements-dimposition-a-la-fiscalite-dir/attachments/rei_2025_fichier_notice_tracezip")
REI_ANNEE = 2025
REI_ARTICLES_MIN = 30   # en dessous, la moyenne communale est trop fragile : on prend le département


def _rei():
    """{code INSEE: [bases TH résid. secondaires + vacants, nombre, taux TFB global, taux TEOM]}."""
    CACHE.mkdir(exist_ok=True)
    fichier = CACHE / ("rei_%d.json" % REI_ANNEE)
    if fichier.exists():
        return json.loads(fichier.read_text(encoding="utf-8"))
    import zipfile
    brut = _lire_url(REI_URL, "rei_%d.zip" % REI_ANNEE, 365 * UN_JOUR)
    z = zipfile.ZipFile(io.BytesIO(brut))
    nom = [n for n in z.namelist() if n.lower().endswith(".csv")][0]

    def f(x):
        try:
            return float((x or "0").replace(",", "."))
        except ValueError:
            return 0.0

    rei = {}
    for l in csv.DictReader(io.TextIOWrapper(z.open(nom), encoding="latin-1"), delimiter=";"):
        dep, com = l["DEP"].strip(), l["COM"].strip()
        insee = (dep + com.zfill(3)) if len(dep) == 2 else (dep + com.zfill(2))   # outre-mer : 974 + 11
        rei[insee] = [f(l.get("H11THS")) + f(l.get("H11LV")), f(l.get("H14")) + f(l.get("H14LV")),
                      f(l.get("E12")) + f(l.get("E22")) + f(l.get("E32")) + f(l.get("E52")), f(l.get("F22"))]
    fichier.write_text(json.dumps(rei), encoding="utf-8")
    return rei


def _insee_rei(insee):
    """Paris, Lyon et Marseille : le REI raisonne sur la ville entière, DVF par arrondissement."""
    if insee.startswith("751"):
        return "75056"
    if insee.startswith("132"):
        return "13055"
    if insee.startswith("6938"):
        return "69123"
    return insee


def tf_m2(insee, dvf=None):
    """Taxe foncière au m² estimée à partir de données publiques : (€/m², phrase de source)."""
    rei = _rei()
    code = _insee_rei(insee)
    ligne = rei.get(code)
    if not ligne:
        return None, "commune absente du fichier REI de la DGFiP"
    base, nombre, taux_fb, teom = ligne
    zone = "commune"
    if nombre < REI_ARTICLES_MIN:   # trop peu de logements imposés : moyenne du département
        dep = code[:3] if code.startswith("97") else code[:2]
        lignes = [v for k, v in rei.items() if k.startswith(dep)]
        base, nombre = sum(v[0] for v in lignes), sum(v[1] for v in lignes)
        zone = "département"
    if not nombre:
        return None, "pas de valeur locative publiée pour cette commune"
    vlc = base / nombre
    surface, n_surf = 70.0, 0
    if dvf is not None:
        surfaces = [v["surface"] for v in dvf.ventes(insee)
                    if v["categorie"] in ("Appartement", "Maison") and not v.get("neuf")]
        if len(surfaces) >= 10:
            surface, n_surf = statistics.mean(surfaces), len(surfaces)
    tf = vlc / surface * 0.5 * (taux_fb + teom) / 100
    return tf, ("valeur locative cadastrale moyenne d'un logement de la %s %s € (fichier REI %d de la DGFiP, "
                "%d logements) ÷ surface moyenne des logements vendus %.0f m² (DVF%s) × 50 %% × taux votés "
                "%.2f %% (taxe foncière bâtie) + %.2f %% (ordures ménagères)"
                % (zone, format(round(vlc), ",").replace(",", " "), REI_ANNEE, nombre, surface,
                   ", %d ventes" % n_surf if n_surf else " indisponible : 70 m² par défaut", taux_fb, teom))


# Pages des bases de données (vérifiées le 27/11/2026) : les résultats les affichent en étiquettes cliquables.
LIENS = {
    "geo": "https://cartes.gouv.fr/aide/fr/guides-utilisateur/utiliser-les-services-de-la-geoplateforme/geocodage/",
    "dvf": "https://www.data.gouv.fr/datasets/demandes-de-valeurs-foncieres-geolocalisees",
    "loyers": "https://www.data.gouv.fr/datasets/carte-des-loyers-indicateurs-de-loyers-dannonce-par-commune-en-2025",
    "rei": "https://data.economie.gouv.fr/explore/dataset/impots-locaux-fichier-de-recensement-des-elements-"
           "dimposition-a-la-fiscalite-dir/",
    "dpe": "https://data.ademe.fr/datasets/dpe03existant",
    "audits": "https://data.ademe.fr/datasets/ync2epx48x9azbdnggbygqp0",
    "oat": "https://data.ecb.europa.eu/data/datasets/IRS",
    "uu": "https://www.insee.fr/fr/information/4802589",
    "dvfplus": "https://datafoncier.cerema.fr/donnees/autres-donnees-foncieres/dvfplus-open-data",
}
SERIE_INSEE_PAGE = "https://www.insee.fr/fr/statistiques/serie/%s"


def etiquette(nom, cle=None, url=None):
    """Une source affichée en étiquette dans l'interface (cliquable si elle a une adresse)."""
    return {"nom": nom, "url": url or (LIENS.get(cle) if cle else None)}


def dpe_adresse(id_ban, surface):
    """Les DPE enregistrés à une adresse BAN, le plus proche en surface d'abord.

    Deux bases ADEME, toute la France : logements existants (`dpe03existant`) et
    logements neufs (`dpe02neuf`), DPE établis depuis juillet 2021 — les DPE
    plus anciens ne sont plus valides depuis le 1er janvier 2025."""
    if not id_ban:
        return []
    dpe = []
    for base in ("dpe03existant", "dpe02neuf"):
        url = (ADEME_URL.replace("dpe03existant", base)
               + urllib.parse.quote('identifiant_ban:"%s"' % id_ban))
        try:
            donnees = json.loads(_lire_url(
                url, "dpe_%s_%s.json" % (base, re.sub(r"\W", "_", id_ban)), UN_JOUR))
        except Exception:
            continue
        dpe += [{"classe": d.get("etiquette_dpe"), "date": d.get("date_etablissement_dpe"),
                 "surface": d.get("surface_habitable_logement"), "type": d.get("type_batiment"),
                 "base": "neuf" if base == "dpe02neuf" else "existant"}
                for d in donnees.get("results", []) if d.get("etiquette_dpe")]
    dpe.sort(key=lambda d: abs((d["surface"] or 0) - surface))
    return dpe


def classe_dpe(p, g, surface):
    """La classe DPE du bien : saisie, ou retrouvée à l'adresse dans les bases ADEME
    (le DPE de surface la plus proche, à 15 % près). (classe, phrase de source, DPE trouvés)."""
    if p["dpe"] != "Automatique":
        return p["dpe"], "DPE : classe %s saisie par le collaborateur." % p["dpe"], []
    trouves = dpe_adresse(g.get("id"), surface)
    proches = [d for d in trouves if d["surface"] and abs(d["surface"] - surface) <= 0.15 * surface]
    if proches:
        d = proches[0]
        return d["classe"], ("DPE : base ADEME (%s), DPE du %s, %s m², classe %s, le plus proche en surface "
                             "parmi %d à cette adresse." % (d["base"], d["date"], d["surface"], d["classe"],
                                                            len(trouves))), trouves
    if not g.get("id"):
        return "Inconnue", "DPE : adresse sans numéro, recherche ADEME impossible.", trouves
    return "Inconnue", ("DPE : %d DPE trouvé(s) à cette adresse dans les bases ADEME, aucun de surface "
                        "proche (à ±15 %%)." % len(trouves)), trouves


# ---- Coût des travaux pour sortir un logement de F ou G : audits énergétiques de l'ADEME ----------
# Depuis 2023, vendre une maison (ou un immeuble en monopropriété) classée F ou G impose un audit
# énergétique : l'auditeur propose un scénario de travaux par étapes, chiffré, dont la première étape
# sort le logement de F ou G (elle atteint en pratique E, D ou C). L'ADEME publie tous ces audits
# (open data, API gratuite, toute la France, mise à jour chaque semaine). Pour un département et un
# type de logement, on retient la médiane du coût de cette première étape au m², sur tous les audits
# qui partent de F ou de G : un coût observé sur le territoire, et non un forfait national.
# Trop peu d'audits dans le département (moins de 30) : on prend la région ; sinon, repère de secours.
AUDIT_URL = "https://data.ademe.fr/data-fair/api/v1/datasets/ync2epx48x9azbdnggbygqp0/lines"
AUDITS_MIN = 30
COUT_RENOV_REPERE = 300   # secours seulement : médiane des maisons du Puy-de-Dôme, audits ADEME (nov. 2026)


def _audits(qs, champs):
    """Toutes les lignes d'audits qui répondent au filtre, page après page (10 000 par page)."""
    url = AUDIT_URL + "?" + urllib.parse.urlencode({"qs": qs, "select": champs, "size": 10000})
    lignes = []
    while url:
        for essai in range(4):
            try:
                requete = urllib.request.Request(url, headers={"User-Agent": "maquette-valorisation"})
                with urllib.request.urlopen(requete, timeout=120) as r:
                    d = json.load(r)
                break
            except urllib.error.HTTPError as e:   # 429 : trop de requêtes, on patiente
                if e.code != 429 or essai == 3:
                    raise
                time.sleep(5 * (essai + 1))
        lignes += d.get("results", [])
        url = d.get("next")
    return lignes


def _cout_audits(deps, type_audit):
    """Médiane et quartiles du coût au m² de la première étape de travaux, audits partant de F ou G."""
    base = "n_departement_ban:(%s) AND %s" % (
        " OR ".join('"%s"' % d for d in deps),
        'methode_application_dpe:"dpe maison individuelle"' if type_audit == "maison"
        else "methode_application_dpe:dpe*appartement*")
    depart = {r["n_audit"] for r in _audits(
        base + ' AND etape_travaux:"état initial" AND classe_bilan_dpe:(F OR G)', "n_audit")}
    vus, m2, classes, dates = set(), [], {}, []
    for r in _audits(base + ' AND etape_travaux:"étape première"',
                     "n_audit,categorie_scenario,couts_cumules_travaux,surface_habitable_logement,"
                     "classe_bilan_dpe,date_etablissement_audit"):
        if (r["n_audit"] in depart and r["n_audit"] not in vus
                and (r.get("categorie_scenario") or "").startswith("scénario multi étapes")
                and (r.get("couts_cumules_travaux") or 0) > 0 and (r.get("surface_habitable_logement") or 0) >= 9):
            vus.add(r["n_audit"])
            m2.append(r["couts_cumules_travaux"] / r["surface_habitable_logement"])
            c = r.get("classe_bilan_dpe") or "?"
            classes[c] = classes.get(c, 0) + 1
            dates.append(r.get("date_etablissement_audit") or "")
    if len(m2) < 2:
        return {"n": len(m2)}
    q = statistics.quantiles(m2, n=4)
    return {"n": len(m2), "mediane": statistics.median(m2), "q1": q[0], "q3": q[2], "classes": classes,
            "debut": min(d for d in dates if d) if any(dates) else "", "fin": max(dates)}


def cout_renovation(departement, type_bien):
    """Le coût au m² pour sortir un logement de F ou G dans son territoire :
    {cout, q1, q3, source, alerte}. Gardé 30 jours dans cache_sources/."""
    type_audit = "maison" if type_bien == "Maison" else "appartement"
    de_logements = "de maisons classées" if type_audit == "maison" else "d'appartements classés"
    essais = [("département %s" % departement, [departement], departement)]
    region = DEP_ZONE_DPE.get(departement)
    if region:
        essais.append((region, ZONES_DPE[region].split(), re.sub(r"\W", "_", region)))
    for nom, deps, cle in essais:
        fichier = CACHE / ("renov_%s_%s.json" % (cle, type_audit))
        try:
            if fichier.exists() and time.time() - fichier.stat().st_mtime < 30 * UN_JOUR:
                stat = json.loads(fichier.read_text(encoding="utf-8"))
            else:
                stat = _cout_audits(deps, type_audit)
                CACHE.mkdir(exist_ok=True)
                fichier.write_text(json.dumps(stat), encoding="utf-8")
        except Exception as e:
            return {"cout": COUT_RENOV_REPERE, "q1": None, "q3": None,
                    "source": "repère de secours (%d €/m²)" % COUT_RENOV_REPERE,
                    "alerte": "Audits ADEME indisponibles (%s) : coût de rénovation de secours, %d €/m²."
                              % (e, COUT_RENOV_REPERE)}
        if stat["n"] >= AUDITS_MIN:
            n = stat["n"]
            part = lambda *cl: round(100 * sum(stat["classes"].get(c, 0) for c in cl) / n)
            return {"cout": stat["mediane"], "q1": stat["q1"], "q3": stat["q3"], "alerte": None,
                    "zone": nom, "stat": stat,
                    "source": ("médiane de %d audits énergétiques %s F ou G, %s (ADEME, audits du "
                               "%s au %s) : coût de la première étape de travaux proposée par l'auditeur, qui "
                               "mène en E dans %d %% des cas, en D dans %d %%, en C ou mieux dans %d %% ; "
                               "quartiles %d – %d €/m²"
                               % (n, de_logements, nom, stat["debut"], stat["fin"], part("E"), part("D"),
                                  part("A", "B", "C"), round(stat["q1"]), round(stat["q3"])))}
    return {"cout": COUT_RENOV_REPERE, "q1": None, "q3": None,
            "source": "repère de secours, %d €/m²" % COUT_RENOV_REPERE,
            "alerte": "Moins de %d audits ADEME %s F ou G dans le département et la région : coût de "
                      "rénovation de secours, %d €/m². Saisir un devis si possible."
                      % (AUDITS_MIN, de_logements, COUT_RENOV_REPERE)}


# ---- Prix médian DVF d'un segment (ventes déjà chargées par le modèle par comparaison) --
def prix_median(dvf, insee, segment, jours=730):
    """Médiane des prix au m² d'un segment sur les `jours` derniers jours (None : tout)."""
    def garde(v):
        if v.get("neuf"):
            return False
        if segment == "Maison":
            return v["categorie"] == "Maison"
        if v["categorie"] != "Appartement":
            return False
        if segment == "T1-T2":
            return 0 < v["pieces"] <= 2
        if segment == "T3 et plus":
            return v["pieces"] >= 3
        return True

    lot = [v for v in dvf.ventes(insee) if garde(v) and v["date"]]
    if not lot:
        return None
    fin = max(v["date"] for v in lot)
    if jours:
        debut = (date.fromisoformat(fin) - timedelta(days=jours)).isoformat()
        lot = [v for v in lot if v["date"] > debut]
    debut = min(v["date"] for v in lot)
    return {"prix": statistics.median(v["prix_m2"] for v in lot), "ventes": len(lot),
            "debut": debut, "fin": fin}


def prix_du_marche(dvf, insee, segment, alertes):
    """Le prix médian le plus local possible : 2 ans, sinon 5 ans, sinon tous les
    appartements de la commune ; `None` si la commune n'a aucune vente DVF."""
    prix = prix_median(dvf, insee, segment)
    if prix and prix["ventes"] >= VENTES_MIN:
        return prix, segment
    prix5 = prix_median(dvf, insee, segment, jours=None)
    if prix5 and prix5["ventes"] >= VENTES_MIN:
        alertes.append("Moins de %d ventes sur 2 ans dans la commune : prix médian calculé sur "
                       "toutes les années disponibles." % VENTES_MIN)
        return prix5, segment
    if segment in ("T1-T2", "T3 et plus"):
        tous = prix_median(dvf, insee, "Appartement", jours=None)
        if tous and tous["ventes"] >= VENTES_MIN:
            alertes.append("Trop peu de ventes de ce type d'appartement : prix et loyer de "
                           "l'ensemble des appartements de la commune.")
            return tous, "Appartement"
    meilleur = prix5 or prix
    if meilleur:
        alertes.append("Très peu de ventes DVF dans la commune (%d) : prix médian fragile."
                       % meilleur["ventes"])
        return meilleur, segment
    return None, segment


# ---- La valeur du terrain d'une maison (27/11/2026) -------------------------------
# Les prix DVF d'une maison comprennent son terrain : le prix médian de la commune contient le terrain
# moyen des maisons vendues. Une maison sur un terrain plus grand (ou plus petit) que la moyenne vaut plus
# (ou moins). On mesure de combien sur les maisons vendues dans la commune (5 ans, ventes DVF du modèle
# par comparaison), à surface habitable et année égales :
#     log(prix) = a + b × log(surface habitable) + c × log(surface du terrain) + effet de l'année
# c dit de combien le prix monte quand le terrain grandit : terrain × 2 → prix × 2^c. Pour le bien :
#     correction = (terrain du bien ÷ terrain médian des maisons vendues)^c − 1
TERRAIN_VENTES_MIN = 30
TERRAIN_C_MAX = 0.25        # terrain × 2 → prix + 19 % au plus
TERRAIN_RAPPORT = (0.25, 10)  # au-delà de 10 fois le terrain médian, le surplus de terrain ne compte plus


def valeur_terrain(dvf, insee):
    """Ce que le terrain ajoute au prix d'une maison dans la commune : {c, se, ventes, terrain_median, debut,
    fin, mesurable}, ou None s'il y a trop peu de ventes de maisons avec terrain."""
    import numpy as np
    lot = [v for v in dvf.ventes(insee)
           if v["categorie"] == "Maison" and not v.get("neuf") and v["date"]
           and 30 <= v["surface"] <= 400 and 50 <= v["terrain"] <= 20000 and v["valeur"] > 0]
    if len(lot) < TERRAIN_VENTES_MIN:
        return None
    annees = sorted({v["date"][:4] for v in lot})
    X = np.array([[1.0, math.log(v["surface"]), math.log(v["terrain"])] +
                  [1.0 if v["date"][:4] == a else 0.0 for a in annees[1:]] for v in lot])
    y = np.array([math.log(v["valeur"]) for v in lot])
    beta, *_ = np.linalg.lstsq(X, y, rcond=None)
    residus = y - X @ beta
    ddl = max(1, len(lot) - X.shape[1])
    cov = residus @ residus / ddl * np.linalg.pinv(X.T @ X)
    c, se = float(beta[2]), float(math.sqrt(max(cov[2, 2], 0)))
    # plafond prudent : au-delà, la taille du terrain mesure surtout autre chose (quartier, standing)
    return {"c": min(c, TERRAIN_C_MAX), "se": se, "ventes": len(lot),
            "terrain_median": statistics.median(v["terrain"] for v in lot),
            "debut": min(v["date"] for v in lot), "fin": max(v["date"] for v in lot),
            "mesurable": c > 0 and c > 2 * se}


# ---- Modèle A ------------------------------------------------------------------
def segment_de(type_bien, pieces):
    if type_bien == "Maison":
        return "Maison"
    if type_bien == "Appartement":
        if pieces and pieces <= 2:
            return "T1-T2"
        if pieces and pieces >= 3:
            return "T3 et plus"
        return "Appartement"
    if type_bien == "Immeuble":
        return "Appartement"
    return None


def _revenu_net(loyer_mensuel, surface_tf, copro, tf_saisie, tf_au_m2, p):
    """La chaîne de calcul de la maquette A, du loyer au revenu net."""
    annuel = loyer_mensuel * 12
    vacance = -annuel * p["vacance_mois"] / 12
    frais = -(annuel + vacance) * (p["frais_gestion"] + p["frais_autres"])
    tf = -(tf_saisie if tf_saisie > 0 else tf_au_m2 * surface_tf)
    return annuel, vacance, frais, -copro, tf, annuel + vacance + frais - copro + tf


def modele_a(dvf, p, g):
    type_bien, surface, insee = p["type"], p["surface"], g["insee"]
    if type_bien == "Terrain":
        return {"applicable": False, "message": "Un terrain ne rapporte pas de loyer : "
                "le modèle A ne s'applique pas."}
    if surface <= 0:
        return {"applicable": False, "message": "Renseigner la surface du bien."}
    loue = p["loue"] == "Oui" and p["loyer_bail"] > 0
    alertes, sources = [], []
    segment = segment_de(type_bien, p["pieces"])
    tf_au_m2, tf_origine = tf_m2(insee, dvf)
    if tf_au_m2 is None:   # ni REI ni avis : repère de Clermont, signalé comme tel
        tf_au_m2, tf_origine = TF_M2_REPERE, "repère de secours (étude Meilleurtaux 2024, Clermont) : " + tf_origine

    # 1. Le taux de capitalisation : saisi, ou calculé sur le marché local.
    prix, marche_type = None, None
    if p["taux_saisi"] > 0:
        taux, detail_taux = p["taux_saisi"], "Taux saisi par le collaborateur."
    elif type_bien == "Local commercial":
        return {"applicable": False, "message": "Local commercial : pas de taux de marché public. "
                "Saisir un taux de capitalisation dans les paramètres."}
    else:
        prix, segment = prix_du_marche(dvf, insee, segment, alertes)
        if prix:
            sources.append("Prix : ventes DVF de la commune (ventes du modèle par comparaison).")
        if not prix:
            return {"applicable": False, "message": "Aucune vente DVF dans cette commune (DVF ne couvre "
                    "pas l'Alsace-Moselle ni Mayotte) : saisir un taux de capitalisation dans les "
                    "paramètres."}
        marche_type = loyer_marche(insee, segment)
        if not marche_type:
            return {"applicable": False, "message": "Pas de loyer de marché pour cette commune dans la "
                    "Carte des loyers (Mayotte n'est pas couverte) : saisir un taux de capitalisation."}
        s_type = SURFACE_TYPE[segment]
        *_, net_type = _revenu_net(marche_type["loyer"] * s_type, s_type,
                                   0 if segment == "Maison" else COPRO_REPERE, 0, tf_au_m2, p)
        taux = net_type / (prix["prix"] * s_type)
        detail_taux = ("Taux du marché de la commune, pas celui du bien : calculé sur le logement type du "
                       "segment « %s » (%d m², surface de référence de la Carte des loyers), loyer %.2f €/m², "
                       "prix médian DVF %s €/m² (%d ventes du %s au %s). Mêmes vacance et frais en %% que "
                       "le bien ; charges de copropriété : repère de 913 € par lot (0 pour une maison) ; taxe "
                       "foncière : estimation publique au m². La surface du bien sert, elle, à son loyer."
                       % (segment, s_type, marche_type["loyer"],
                          format(round(prix["prix"]), ",").replace(",", " "),
                          prix["ventes"], prix["debut"], prix["fin"]))

    # 2. Le loyer du bien — trois cas pour un bien loué :
    # - bail très au-dessus du marché (au-delà du seuil : colocation, meublé, saisonnier,
    #   sous-location) : il ne se capitalise pas au taux de marché, mesuré sur des locations vides
    #   classiques. On l'écarte et on retient le loyer de marché ;
    # - bail au-dessus du marché, sous le seuil : le locataire peut partir avec un simple préavis, et le
    #   suivant paiera le loyer de marché. Le surplus n'est donc pas durable : on capitalise le loyer de
    #   marché, et on ajoute le surplus de revenu net du bail sur `duree_surplus` ans (3 : la durée d'un
    #   bail vide, loi du 6 juillet 1989 ; paramètre réglable). Avant, ce surplus était capitalisé, ce qui
    #   revenait à le compter pour toujours (1 ÷ 4 % = 25 ans) ;
    # - bail au niveau du marché ou en dessous : conservé tel quel. Le propriétaire ne peut pas le
    #   remonter librement : il engage l'acheteur, c'est la valeur d'un bien occupé à ce loyer.
    #
    # Les charges de copropriété (corrigé le 26/11/2026, cas d'un chauffage collectif) : le loyer de marché
    # est un loyer charges comprises qui ne contient que les charges d'un logement ordinaire, d'où le
    # repère (913 € par lot, 0 pour une maison) retiré au logement type. Un bien aux charges plus élevées
    # (chauffage collectif, gardien) a un loyer charges comprises plus élevé, et l'écart est remboursé
    # par le locataire. Donc :
    # - avec le loyer du bail : on retire les charges réelles du bien (bail charges comprises − charges
    #   réelles = loyer hors charges − charges non récupérables) ;
    # - avec le loyer de marché : on retire le repère, comme pour le logement type ;
    # - pour comparer le bail au marché (seuil, surplus, au-dessus ou en dessous) : on ramène le bail aux
    #   charges du repère, bail − (charges du bien − repère) ÷ 12.
    # Limite : un excédent de charges non récupérables (gros fonds de travaux) n'est pas vu.
    charges_type = 0 if type_bien in ("Maison", "Immeuble") else COPRO_REPERE
    charges_bien = p["charges_copro"] if p["charges_copro"] is not None else charges_type
    bail_comparable = p["loyer_bail"] - (charges_bien - charges_type) / 12 if loue else 0
    marche = loyer_marche(insee, segment) if segment else None
    ratio = bail_comparable / surface / marche["loyer"] if (loue and marche and marche["loyer"]) else None
    bail_ecarte = ratio is not None and ratio > 1 + p["seuil_loyer"]
    bail_au_dessus = ratio is not None and 1 < ratio <= 1 + p["seuil_loyer"]
    duree = p["duree_surplus"]
    if loue and not bail_ecarte and not bail_au_dessus:
        loyer_m2, loyer_mensuel, origine = p["loyer_bail"] / surface, p["loyer_bail"], "Bail"
    elif bail_ecarte:
        loyer_m2, origine = marche["loyer"], "Marché (loyer du bail écarté : non comparable)"
        loyer_mensuel = loyer_m2 * surface
        sources.append("Loyer : Carte des loyers 2025 (ANIL, DHUP), segment « %s », retenu à la place du "
                       "loyer du bail." % segment)
    elif bail_au_dessus:
        loyer_m2, origine = marche["loyer"], "Marché, plus le surplus du bail compté %g ans" % duree
        loyer_mensuel = loyer_m2 * surface
        sources.append("Loyer : Carte des loyers 2025 (ANIL, DHUP), segment « %s », capitalisé ; le surplus "
                       "du bail s'y ajoute sur %g ans." % (segment, duree))
        if (marche["r2"] or 0) < 0.5 or marche["annonces"] < 30:
            alertes.append("Loyer de marché fragile selon les critères de l'ANIL (R² < 0,5 ou moins "
                           "de 30 annonces dans la commune).")
    elif marche:
        loyer_m2, origine = marche["loyer"], "Marché (moyenne de la commune)"
        loyer_mensuel = loyer_m2 * surface
        alertes.append("Loyer moyen de la commune : il ne distingue pas les quartiers. Un bien bien "
                       "placé est sous-évalué, un bien mal placé surévalué.")
        sources.append("Loyer : Carte des loyers 2025 (ANIL, DHUP), segment « %s », %s annonces, "
                       "R² %.2f, niveau « %s »." % (segment, marche["annonces"], marche["r2"] or 0,
                                                   marche["niveau"]))
        if (marche["r2"] or 0) < 0.5 or marche["annonces"] < 30:
            alertes.append("Loyer de marché fragile selon les critères de l'ANIL (R² < 0,5 ou moins "
                           "de 30 annonces dans la commune).")
    elif type_bien == "Local commercial":
        return {"applicable": False, "message": "Local commercial : il n'existe pas de loyer public. "
                "Indiquer que le bien est loué et saisir le loyer du bail."}
    else:
        return {"applicable": False, "message": "Pas de loyer de marché pour cette commune : "
                "saisir le loyer du bail."}
    if type_bien == "Immeuble":
        alertes.append("Immeuble : loyer et taux des appartements de la commune, approximation.")

    # 3. Le DPE (l'interdiction de louer ne vise que les logements)
    dpe_trouves = []
    if type_bien == "Local commercial":
        classe = "Sans objet (local commercial)"
    else:
        classe, phrase, dpe_trouves = classe_dpe(p, g, surface)
        sources.append(phrase)
    valo = p["date_valo"]
    if classe == "Inconnue":
        alertes.append("DPE inconnu : aucune vérification possible, à demander au client.")
    elif classe in ("F", "G"):
        quand = "depuis" if valo >= DATES_DPE[classe] else "à partir du"
        alertes.append("Classe %s : location interdite %s %s, coût des travaux déduit."
                       % (classe, quand, DATES_DPE[classe].strftime("%d/%m/%Y")))
    elif classe == "E":
        alertes.append("Classe E : location interdite à partir du 01/01/2034, à anticiper.")

    # 4. Le calcul
    copro = charges_bien if origine == "Bail" else charges_type
    annuel, vacance, frais, copro_eur, tf, net = _revenu_net(
        loyer_mensuel, surface, copro, p["taxe_fonciere"], tf_au_m2, p)
    if p["taxe_fonciere"] <= 0:
        alertes.append("Taxe foncière estimée à %.2f €/m² à partir de données publiques (REI de la DGFiP et "
                       "DVF) : à remplacer par le montant de l'avis de taxe foncière du client." % tf_au_m2)
    source_tf = "Calcul : %s." % tf_origine
    capitalise = net / taux
    # Bail au-dessus du marché : surplus de revenu net du bail sur `duree` ans. Seul compte l'écart entre
    # le bail ramené aux charges types et le loyer de marché, après vacance et frais (la copropriété du
    # repère et la taxe foncière sont les mêmes des deux côtés).
    k_encaisse = (1 - p["vacance_mois"] / 12) * (1 - p["frais_gestion"] - p["frais_autres"])
    surplus = (bail_comparable - loyer_mensuel) * 12 * k_encaisse if bail_au_dessus else 0.0
    valeur_surplus = surplus * duree
    avant = capitalise + valeur_surplus
    # Logement F ou G : coût des travaux saisi (devis, audit du bien), sinon médiane des audits ADEME
    # du département pour ce type de logement.
    renov = None
    if classe in ("F", "G"):
        if p["cout_renov"] > 0:
            renov = {"cout": p["cout_renov"], "q1": None, "q3": None, "alerte": None,
                     "source": "coût saisi (devis ou audit du bien)"}
        else:
            renov = cout_renovation(g.get("departement", ""), type_bien)
        if renov["alerte"]:
            alertes.append(renov["alerte"])
        sources.append("Coût des travaux (classe %s) : %s." % (classe, renov["source"]))
    travaux = -renov["cout"] * surface if renov else 0
    # Maison : le terrain du bien comparé au terrain médian des maisons vendues dans la commune (le taux de
    # marché vient de leurs prix, qui contiennent ce terrain médian).
    facteur_terrain, terrain_txt = 1.0, None
    if type_bien == "Maison" and p.get("terrain", 0) > 0:
        vt = valeur_terrain(dvf, insee)
        if not vt:
            alertes.append("Terrain saisi, mais trop peu de ventes de maisons dans la commune (moins de %d) pour "
                           "mesurer ce qu'il vaut : il n'est pas pris en compte." % TERRAIN_VENTES_MIN)
        elif not vt["mesurable"]:
            alertes.append("Dans cette commune, la taille du terrain ne fait pas varier nettement le prix des "
                           "maisons (%d ventes) : le terrain n'est pas pris en compte." % vt["ventes"])
        else:
            rapport = min(max(p["terrain"] / vt["terrain_median"], TERRAIN_RAPPORT[0]), TERRAIN_RAPPORT[1])
            facteur_terrain = rapport ** vt["c"]
            terrain_txt = ("Terrain de %s m² contre %s m² pour la maison médiane vendue dans la commune. À surface "
                           "habitable égale, un terrain deux fois plus grand y fait monter le prix de %.0f %% "
                           "(%d ventes de maisons, %s-%s) : correction de %+.1f %%."
                           % (format(round(p["terrain"]), ",").replace(",", " "),
                              format(round(vt["terrain_median"]), ",").replace(",", " "),
                              (2 ** vt["c"] - 1) * 100, vt["ventes"], vt["debut"][:4], vt["fin"][:4],
                              (facteur_terrain - 1) * 100))
            if p["terrain"] > 4 * vt["terrain_median"]:
                alertes.append("Terrain plus de 4 fois plus grand que celui des maisons vendues dans la commune : "
                               "s'il est constructible ou divisible, ce potentiel n'est pas vu par le modèle.")
    terrain_eur = capitalise * (facteur_terrain - 1)
    valeur = avant + terrain_eur + travaux
    taux_oat, mois_oat = oat()
    invest = net / (taux_oat + p["prime"]) + valeur_surplus + travaux
    # Le rendement face à l'OAT. Sans bail, la valeur est le revenu de marché ÷ le taux de marché :
    # le rendement retombe par construction sur ce taux, c'est une information sur le marché de la
    # commune, pas sur le bien. Avec un bail (même écarté pour la valeur), on mesure ce que le bien
    # rapporte réellement au client, rapporté à sa valeur de marché.
    # Avec un bail, on rapporte son revenu net à la valeur au loyer de marché : diviser par une valeur
    # elle-même calculée à partir de ce bail redonnerait toujours le taux de capitalisation.
    valeur_ref = None
    if loue:
        *_, net_bail = _revenu_net(p["loyer_bail"], surface, charges_bien, p["taxe_fonciere"], tf_au_m2, p)
        if marche and marche["loyer"]:
            *_, net_marche = _revenu_net(marche["loyer"] * surface, surface, charges_type, p["taxe_fonciere"],
                                         tf_au_m2, p)
            valeur_ref = net_marche / taux * facteur_terrain + travaux
        else:
            valeur_ref = valeur
        rendement = net_bail / valeur_ref if valeur_ref > 0 else None
        quoi = "réel (loyer du bail ÷ valeur au loyer de marché)"
    else:
        rendement, quoi = (net / valeur if valeur > 0 else None), "de marché (loyer de marché)"
    if rendement is not None:
        if loue and rendement < taux_oat:
            alertes.append("Avec son loyer réel, le bien rapporte %.1f %% net de sa valeur au loyer de marché "
                           "(%s €), moins que l'OAT sans risque (%.2f %%) : sujet à aborder avec le client "
                           "(garder ou arbitrer)." % (rendement * 100, format(round(valeur_ref), ",").replace(",", " "),
                                                      taux_oat * 100))
        elif loue:
            alertes.append("Avec son loyer réel, le bien rapporte %.1f %% net de sa valeur au loyer de marché "
                           "(%s €), plus que l'OAT (%.2f %%)." % (
                               rendement * 100, format(round(valeur_ref), ",").replace(",", " "), taux_oat * 100))
        elif rendement < taux_oat:
            alertes.append("Au loyer de marché, ce type de bien rapporte %.1f %% net dans la commune, moins que "
                           "l'OAT (%.2f %%) : le marché local est cher par rapport aux obligations. Avec un "
                           "loyer réel, le calcul serait propre au bien." % (rendement * 100, taux_oat * 100))
    sources.append("Taxe foncière : avis du client s'il est saisi, sinon estimation à partir du fichier REI "
                   "%d de la DGFiP (valeurs locatives et taux votés) et des surfaces DVF." % REI_ANNEE)
    sources.append("OAT 10 ans : BCE, moyenne de %s." % mois_oat)

    def valeur_avec(loyer_m2_test=None, taux_test=None, charges=None):
        """La valeur avec un autre taux (surplus du bail compris) ou avec un autre loyer capitalisé
        tel quel (sans surplus : sert aux comparaisons « avec le loyer du bail », « au loyer de marché »).
        `charges` : celles du bien avec le loyer du bail, le repère avec un loyer de marché."""
        lm = loyer_mensuel if loyer_m2_test is None else loyer_m2_test * surface
        *_, n = _revenu_net(lm, surface, copro if charges is None else charges, p["taxe_fonciere"], tf_au_m2, p)
        return (n / (taux_test or taux) * facteur_terrain + (valeur_surplus if loyer_m2_test is None else 0)
                + travaux)

    euros = lambda v: format(round(v), ",").replace(",", " ")
    lignes = [
        ("Segment de la Carte des loyers", segment or "—", "txt", ""),
        ("Origine du loyer", origine, "txt", ""),
        ("Loyer mensuel, charges comprises", loyer_mensuel, "eur", "%.2f €/m²" % loyer_m2 + (
            " : loyer de marché (le bail, ramené aux charges types, est de %s €, soit %.2f €/m²)."
            % (euros(bail_comparable), bail_comparable / surface) if bail_au_dessus else "")),
        ("Loyer annuel", annuel, "eur", "Loyer mensuel × 12."),
        ("− Vacance locative", vacance, "eur", "%g mois par an." % p["vacance_mois"]),
        ("− Frais de gestion et autres frais", frais, "eur",
         "%.0f %% des loyers encaissés." % ((p["frais_gestion"] + p["frais_autres"]) * 100)),
        ("− Charges de copropriété", copro_eur, "eur",
         ("Charges réelles du bien, toutes celles appelées par le syndic : le bail charges comprises en "
          "rembourse la part récupérable." if p["charges_copro"] is not None else
          "Repère : moyenne nationale par lot (Matera 2025).") if origine == "Bail" else
         ("Repère d'un logement type (%s € par lot, Matera 2025), comme pour le taux : le loyer de marché ne "
          "contient que des charges ordinaires%s." % (euros(charges_type), (
              " ; les charges du bien au-dessus du repère (%s € saisis) seraient remboursées par un "
              "locataire" % euros(charges_bien)) if charges_bien > charges_type else ""))),
        ("− Taxe foncière", tf, "eur", "Saisie (avis du client)." if p["taxe_fonciere"] > 0 else
         "Estimée : %.2f €/m² × surface. %s" % (tf_au_m2, source_tf)),
        ("Revenu net annuel au loyer de marché" if bail_au_dessus else "Revenu net annuel", net, "eur_gras", ""),
        ("Taux de capitalisation", taux, "pct", detail_taux),
    ]
    if bail_au_dessus:
        lignes += [
            ("Valeur au loyer de marché", capitalise, "eur", "Revenu net au loyer de marché ÷ taux."),
            ("+ Surplus du bail, par an", surplus, "eur",
             "(Bail ramené aux charges types %s € − loyer de marché %s €) × 12 × %g mois loués sur 12 × "
             "(1 − %.0f %% de frais)." % (euros(bail_comparable), euros(loyer_mensuel), 12 - p["vacance_mois"],
                                          (p["frais_gestion"] + p["frais_autres"]) * 100)),
            ("+ Surplus compté sur %g ans" % duree, valeur_surplus, "eur",
             "Le locataire peut partir avec un simple préavis ; le suivant paiera le loyer de marché. Durée : "
             "celle d'un bail vide (loi de 1989), réglable dans les paramètres."),
            ("Valeur de rendement avant travaux", avant, "eur", "Valeur au loyer de marché + surplus."),
        ]
    else:
        lignes.append(("Valeur de rendement avant travaux", avant, "eur", "Revenu net ÷ taux."))
    if terrain_txt:
        lignes.append(("± Terrain", terrain_eur, "eur_signe", terrain_txt))
    lignes += [
        ("− Travaux obligatoires (F ou G)", travaux, "eur",
         ("Classe %s : %d €/m² × surface (%s). La loi Climat interdit de louer un G depuis 2025 et un F à "
          "partir de 2028 : pour continuer à toucher le loyer, l'acheteur doit faire les travaux, et il les "
          "déduit du prix." % (classe, round(renov["cout"]), renov["source"])) if travaux else
         ("Classe DPE : %s. Seules F et G retirent le coût des travaux (E : alerte pour 2034). Pas de majoration "
          "pour un bon DPE : la Carte des loyers ne distingue pas les étiquettes ; l'effet du DPE sur le prix "
          "de vente est traité par le modèle par comparaison, qui pondère ses ventes par le DPE." % classe)),
        ("Valeur estimée", valeur, "eur_gras", ""),
        ("Rendement net %s à cette valeur" % quoi, rendement, "pct",
         "Revenu net du bail ÷ valeur du bien au loyer de marché : c'est ce que le bien rapporte vraiment "
         "par rapport à ce qu'il vaut." if loue else
         ("Égal au taux de marché par construction : c'est une information sur la commune." if facteur_terrain == 1
          else "Le loyer de marché ne tient pas compte du jardin : avec le terrain, le rendement s'écarte du taux "
               "de marché.")),
        ("OAT 10 ans", taux_oat, "pct", "BCE, moyenne de %s." % mois_oat),
        ("Valeur selon rendement exigé (OAT + %.1f %%)" % (p["prime"] * 100), invest, "eur",
         "Prix maximal pour un investisseur qui exige l'OAT plus une prime : une valeur théorique, pas une "
         "valeur de marché."),
    ]
    sensibilite = [("Taux − 0,5 point", valeur_avec(taux_test=taux - 0.005)),
                   ("Taux + 0,5 point", valeur_avec(taux_test=taux + 0.005))]
    if marche and (not loue or bail_ecarte):
        sensibilite += [("Loyer bas de la Carte des loyers (%.2f €/m²)" % marche["bas"],
                         valeur_avec(loyer_m2_test=marche["bas"])),
                        ("Loyer haut de la Carte des loyers (%.2f €/m²)" % marche["haut"],
                         valeur_avec(loyer_m2_test=marche["haut"]))]
    if renov and renov["q1"]:
        sensibilite += [("Travaux au 1er quartile des audits ADEME (%d €/m²)" % round(renov["q1"]),
                         valeur + (renov["cout"] - renov["q1"]) * surface),
                        ("Travaux au 3e quartile des audits ADEME (%d €/m²)" % round(renov["q3"]),
                         valeur + (renov["cout"] - renov["q3"]) * surface)]

    # Le loyer du bail est-il comparable au marché ? Le taux de capitalisation est mesuré sur des
    # locations vides classiques : un loyer de colocation, de meublé ou de location saisonnière ne
    # se capitalise pas à ce taux (plus de frais, de rotation et de risque) et gonfle la valeur ;
    # un loyer très bas (bail ancien, location à un proche) la dégrade à tort.
    if loue and marche and marche["loyer"]:
        bail_m2 = bail_comparable / surface          # le bail ramené aux charges types, comparé au marché
        source_loyer = ("Carte des loyers 2025, ANIL et DHUP, segment « %s » : %.2f €/m²"
                        % (segment, marche["loyer"]))
        if charges_bien != charges_type:
            lignes.insert(3, ("Loyer du bail ramené aux charges types", bail_comparable, "eur",
                              "Bail charges comprises (%s €) − charges du bien au-dessus du repère, ((%s − %s €) "
                              "÷ 12) : c'est ce loyer qu'on compare au loyer de marché (%.2f contre %.2f €/m²)."
                              % (euros(p["loyer_bail"]), euros(charges_bien), euros(charges_type), bail_m2,
                                 marche["loyer"])))
        nom_bail = "Loyer du bail" + (" ramené aux charges types" if charges_bien != charges_type else "")
        if bail_ecarte:
            valeur_bail = valeur_avec(loyer_m2_test=p["loyer_bail"] / surface, charges=charges_bien)
            alertes.insert(0, nom_bail + " %.0f %% au-dessus du loyer de marché (%.2f contre %.2f €/m²) : "
                              "colocation, meublé, location saisonnière ou sous-location ? Ce loyer n'est pas "
                              "comparable au taux de marché : le modèle retient le loyer de marché (%s). "
                              "Avec le loyer du bail, la valeur serait de %s €, non retenue."
                           % ((ratio - 1) * 100, bail_m2, marche["loyer"], source_loyer, euros(valeur_bail)))
            lignes.append(("Pour information : valeur avec le loyer du bail (non retenue)", valeur_bail,
                           "eur", "Loyer du bail jugé non comparable au marché."))
        elif bail_au_dessus:
            valeur_toujours = valeur_avec(loyer_m2_test=p["loyer_bail"] / surface, charges=charges_bien)
            alertes.insert(0, nom_bail + " %.0f %% au-dessus du loyer de marché (%.2f contre %.2f €/m², %s). "
                              "Le locataire peut partir avec un simple préavis et le suivant paiera le loyer de "
                              "marché : le modèle capitalise le loyer de marché et ajoute le surplus de revenu net "
                              "du bail (%s €/an) sur %g ans. Si ce surplus durait toujours, la valeur serait de "
                              "%s €. Si le bail est élevé parce que le bien est mieux placé que la moyenne de la "
                              "commune, le surplus est plus durable et la valeur retenue prudente."
                           % ((ratio - 1) * 100, bail_m2, marche["loyer"], source_loyer, euros(surplus), duree,
                              euros(valeur_toujours)))
            lignes.append(("Pour information : valeur si le surplus du bail durait toujours (non retenue)",
                           valeur_toujours, "eur", "Loyer du bail capitalisé tel quel."))
        else:
            valeur_marche = valeur_avec(loyer_m2_test=marche["loyer"], charges=charges_type)
            if ratio < 1 - p["seuil_loyer"]:
                alertes.insert(0, nom_bail + " %.0f %% en dessous du loyer de marché (%.2f contre %.2f €/m²) : "
                                  "bail ancien, location à un proche ou loyer encadré ? La valeur retenue est "
                                  "celle d'un bien occupé à ce loyer. Au loyer de marché, elle serait de %s € (%s)."
                               % ((1 - ratio) * 100, bail_m2, marche["loyer"], euros(valeur_marche),
                                  source_loyer))
            lignes.append(("Pour comparaison : valeur au loyer de marché", valeur_marche, "eur",
                           "Même calcul, avec le loyer de marché au lieu du bail (%s). Ce n'est pas une "
                           "comparaison avec les ventes DVF." % source_loyer))

    # Un repère de ventes réelles, déjà calculé pour le taux : le prix médian DVF du segment dans la
    # commune × la surface du bien. Ce n'est pas le modèle par comparaison (ventes de la rue ou du quartier).
    if prix:
        repere = prix["prix"] * surface
        texte = ("Segment « %s » : %s €/m² × %g m² (%d ventes du %s au %s). Repère de la commune, pas le "
                 "modèle par comparaison (ventes de la rue ou du quartier). Écart du modèle A : %+.0f %%."
                 % (segment, euros(prix["prix"]), surface, prix["ventes"], prix["debut"], prix["fin"],
                    (valeur / repere - 1) * 100))
        # Même montant que la valeur au loyer de marché, par construction (maison, taxe foncière estimée au m²,
        # pas de travaux F/G) : une seule ligne.
        idem = next((k for k, l in enumerate(lignes) if l[0] == "Pour comparaison : valeur au loyer de marché"
                     and abs(l[1] - repere) < 1), None)
        if idem is not None:
            del lignes[idem]
            lignes.append(("Pour comparaison : ventes DVF de la commune (prix médian × surface), égales à la valeur "
                           "au loyer de marché", repere, "eur",
                           texte + " Au loyer de marché, le modèle A donne exactement ce montant, par construction : "
                           "le taux de marché vient de ce même prix médian, et le revenu du bien est proportionnel à "
                           "sa surface, comme celui du logement type (pas de charges de copropriété, taxe foncière "
                           "estimée au m²). Seul l'écart avec la valeur retenue renseigne."))
        else:
            lignes.append(("Pour comparaison : ventes DVF de la commune (prix médian × surface)", repere, "eur",
                           texte))
    etiquettes = [etiquette("Géoplateforme IGN", "geo")]
    if p["taux_saisi"] <= 0:
        etiquettes += [etiquette("DVF · prix médians", "dvf"), etiquette("Carte des loyers ANIL", "loyers"),
                       etiquette("REI DGFiP · taxe foncière", "rei")]
        if type_bien not in ("Maison", "Immeuble"):
            etiquettes.append(etiquette("Repère Matera · charges"))
    elif not loue:
        etiquettes.append(etiquette("Carte des loyers ANIL", "loyers"))
    if p["dpe"] == "Automatique":
        etiquettes.append(etiquette("DPE ADEME", "dpe"))
    if renov and p["cout_renov"] <= 0:
        etiquettes.append(etiquette("Audits énergétiques ADEME", "audits"))
    etiquettes.append(etiquette("OAT 10 ans · BCE", "oat"))
    return {"applicable": True, "valeur": valeur, "lignes": lignes, "alertes": alertes,
            "sensibilite": sensibilite, "sources": sources, "etiquettes": etiquettes, "dpe": classe,
            "dpe_trouves": dpe_trouves[:8]}


# ---- Modèle B ------------------------------------------------------------------
INDICES = {
    "local": "Local — INSEE corrigé de l'écart de la commune ou de l'agglomération (ventes répétées DVF+, gratuit)",
    "insee": "INSEE — le plus fin disponible pour l'adresse (gratuit)",
}


def _trimestre(d):
    return "%d-Q%d" % (d.year, (d.month - 1) // 3 + 1)


def _mois(d):
    return d.strftime("%Y-%m")


def serie_insee(idbank):
    texte = _lire_url(INSEE_URL % idbank, "insee_%s.xml" % idbank, UN_JOUR).decode("utf-8")
    return {p: float(v) for p, v in re.findall(r'TIME_PERIOD="([^"]+)" OBS_VALUE="([^"]+)"', texte)}


def zones_insee(departement, type_indice, insee=None):
    """Les zones à utiliser, de la plus fine à la plus large (la dernière, qui remonte le plus loin
    dans le temps, sert de raccord pour les achats anciens). La plus fine publiée par l'INSEE :
    - agglomération de Lyon ou de Marseille pour un appartement, de Lille pour une maison ;
    - département en Île-de-France ;
    - appartement ailleurs : selon la commune, ville-centre, banlieue, ou petite agglomération et zone
      rurale (unités urbaines 2020). Testé le 27/11/2026 : depuis 2021, +16 % pour les appartements des
      petites agglomérations et zones rurales, +5 % pour ceux des villes-centres ;
    - maison ailleurs : région (Auvergne-Rhône-Alpes, PACA, Hauts-de-France), sinon « province » ;
    - outre-mer : France entière.
    Le zonage A, B, C n'est pas utilisé : ses indices mêlent appartements et maisons, et la zone C
    suit l'indice « province » des maisons (+27 % contre +28 % de 2016 à 2026)."""
    k = TYPES_INDICE.index(type_indice)
    uu = None
    if insee:
        try:
            uu = unites_urbaines().get(_insee_rei(insee))
        except Exception:   # fichier de l'INSEE indisponible : on garde le découpage par région
            uu = None
    zones = []
    if uu and uu[1] in AGGLOMERATIONS and INSEE_ZONES[AGGLOMERATIONS[uu[1]]][k]:
        zones.append(AGGLOMERATIONS[uu[1]])
    if departement in DEPARTEMENTS_IDF:
        zones += [DEPARTEMENTS_IDF[departement], "Île-de-France"]
    elif departement.startswith("97"):
        zones += ["France (hors Mayotte)", "France métropolitaine"]
    else:
        if uu and type_indice == "Appartements":
            statut, _, tranche = uu[:3]
            zones.append("Province, petites agglomérations et zones rurales" if statut == "H" or tranche < 3
                         else "Province, banlieues" if statut == "B" else "Province, villes-centres")
        else:
            region = next((r for r, deps in REGIONS.items() if departement in deps), None)
            zones += [region] if region else []
        zones.append("Province")
    choisies = []
    for z in zones:
        idbank = INSEE_ZONES[z][k] or INSEE_ZONES[z][2]
        if idbank:
            choisies.append((z, idbank))
    return choisies


class Indice:
    """Un indice de prix, éventuellement raccordé à un indice plus large pour les
    périodes anciennes. `facteur(d, d_valo)` : évolution des prix entre deux dates."""

    def __init__(self, fine, large=None, cle=_trimestre, pas="trimestre"):
        self.nom_fin, self.fin = fine
        self.nom_large, self.large = large if large else (None, None)
        self.cle, self.pas = cle, pas
        self.debut_fin = min(self.fin)
        self.dernier = max(self.fin)

    def valeur(self, d):
        """(clé de période, valeur, zone) ; raccord par l'indice large avant le début du fin."""
        k = self.cle(d)
        if k in self.fin:
            return k, self.fin[k], self.nom_fin
        if self.large and k in self.large and self.debut_fin in self.large:
            # même évolution que l'indice large jusqu'au début de l'indice fin
            return k, self.fin[self.debut_fin] * self.large[k] / self.large[self.debut_fin], self.nom_large
        return k, None, None

    def serie(self):
        """Toutes les valeurs, raccord compris : {clé: valeur}."""
        cles = set(self.fin) | (set(self.large) if self.large and self.debut_fin in self.large else set())
        return {k: self.fin[k] if k in self.fin else self.fin[self.debut_fin] * self.large[k] / self.large[self.debut_fin]
                for k in cles}


# ---- Indice local : ventes répétées de DVF+ open-data (Cerema), depuis 2014 --------------------
# L'idée de Benjamin (27/11/2026) : le même bien vendu deux fois dit de combien les prix ont bougé
# à cet endroit, à qualité constante. C'est la méthode des ventes répétées (Bailey, Muth et Nourse
# 1963 ; indices Case-Shiller aux États-Unis) : pour chaque paire de ventes,
#     log(prix de revente ÷ prix d'achat) = niveau de l'année de revente − niveau de l'année d'achat,
# et une régression sur toutes les paires de la zone donne le niveau de chaque année.
# Source : DVF+ open-data du Cerema, toutes les ventes depuis 2014 (le DVF d'Etalab n'a que 5 ans).
# Le Cerema le publie par région sur Box (https://cerema.app.box.com/v/dvfplus-opendata, dossier csv,
# 1,6 Go pour la France entière), qui refuse les téléchargements par script ; son API ne répond que
# commune par commune, et irrégulièrement. Deux fois par an, on télécharge le dossier csv dans
# donnees_cerema/ et lance preparer_dvfplus.py, qui calcule les paires de tous les départements.
# Même bien : même parcelle cadastrale, même type, même nombre de pièces, surface à ±3 % (les
# identifiants de logement du fichier ouvert changent à chaque vente). Paires écartées : achat sur
# plan (prix du neuf), moins de 2 ans entre les ventes (achats-reventes après travaux), plus de
# +25 % ou moins de −20 % par an.
# Zone : la commune si elle compte au moins 300 paires, sinon son unité urbaine (ou les communes
# hors unité urbaine du département), sinon le département.
DVFPLUS_DIR = ICI / "donnees_cerema"
VR_MIN_PAIRES = 300
VR_MIN_DEPARTEMENT = 100


def _fichiers_dvfplus():
    """Les csv des .zip DVF+ déposés, de la livraison la plus ancienne à la plus récente (le nom commence par
    l'année et le numéro de livraison) : [(zip, membre, département, ou None si le csv couvre toute la
    région)]. Selon les régions, le Cerema livre un csv par département ou un seul pour la région."""
    import zipfile
    fichiers = []
    for chemin in sorted(DVFPLUS_DIR.glob("*.zip")):
        try:
            noms = zipfile.ZipFile(chemin).namelist()
        except Exception:
            continue
        for nom in noms:
            m = re.search(r"dvf_plus(?:_d(\w+))?\.csv$", nom.lower())
            if m:
                fichiers.append((chemin, nom, m.group(1).upper() if m.group(1) else None))
    return fichiers


def calculer_paires(chemin, membre):
    """Lit un csv DVF+ (un département ou toute une région) et met en cache les paires de ventes répétées de
    chacun de ses départements, dans cache_sources/vr_paires_{département}.json.gz. Rend les départements."""
    import gzip
    import zipfile
    csv.field_size_limit(10 ** 8)
    ventes, fin = {}, {}
    lecteur = csv.DictReader(io.TextIOWrapper(zipfile.ZipFile(chemin).open(membre), encoding="utf-8",
                                              errors="replace"), delimiter="|")
    for r in lecteur:
        dep = r["coddep"].zfill(2)          # les csv régionaux écrivent « 6 » pour les Alpes-Maritimes
        fin[dep] = max(fin.get(dep, ""), r["datemut"])
        if (r["libnatmut"] != "Vente" or r["libtypbien"] not in ("UN APPARTEMENT", "UNE MAISON")
                or "," in r["l_codinsee"]):
            continue
        try:
            prix, surface = float(r["valeurfonc"]), float(r["sbati"] or 0)
        except ValueError:
            continue
        if prix < 10000 or surface < 9:
            continue
        t = "M" if r["libtypbien"] == "UNE MAISON" else "A"
        pieces = "".join(r["nb%s%dpp" % ("mai" if t == "M" else "apt", k)] for k in range(1, 6))
        ventes.setdefault(dep, {}).setdefault((t, r["l_idpar"]), []).append(
            (r["datemut"], prix, surface, pieces, r["l_codinsee"], r["vefa"] == "True"))
    CACHE.mkdir(exist_ok=True)
    for dep, par_bien in ventes.items():
        paires = []
        for (t, _), lot in par_bien.items():
            lot.sort()
            for j, b in enumerate(lot):
                a = next((a for a in reversed(lot[:j]) if a[3] == b[3] and abs(a[2] - b[2]) <= 0.03 * a[2]), None)
                if a is None or a[5]:
                    continue
                ans = (date.fromisoformat(b[0]) - date.fromisoformat(a[0])).days / 365.25
                if ans < 2 or not -0.20 <= (b[1] / a[1]) ** (1 / ans) - 1 <= 0.25:
                    continue
                paires.append([t, a[4], int(a[0][:4]), int(b[0][:4]), round(math.log(b[1] / a[1]), 5)])
        (CACHE / ("vr_paires_%s.json.gz" % dep)).write_bytes(gzip.compress(json.dumps(
            {"paires": paires, "fin": fin[dep], "source": chemin.name}).encode("utf-8")))
    return sorted(ventes)


def _paires_vr(departement):
    """Les paires de ventes répétées du département : ([type, insee, année 1, année 2, log du rapport],
    date de la dernière vente). Lues dans le cache que remplit preparer_dvfplus.py ; le .zip du Cerema
    n'est plus nécessaire ensuite. À défaut, calculées au premier appel si le csv du département a été
    déposé seul."""
    import gzip
    fichier = CACHE / ("vr_paires_%s.json.gz" % departement)
    if not fichier.exists():
        for chemin, membre, dep in reversed(_fichiers_dvfplus()):
            if dep == departement:
                calculer_paires(chemin, membre)
                break
    if not fichier.exists():
        return None, None
    d = json.loads(gzip.decompress(fichier.read_bytes()).decode("utf-8"))
    return d["paires"], d["fin"]


def _bmn(lot):
    """Niveau des prix de chaque année (base 100 la première année) par la méthode des ventes répétées."""
    import numpy as np
    annees = sorted({p[2] for p in lot} | {p[3] for p in lot})
    rang = {a: i for i, a in enumerate(annees[1:])}
    X = np.zeros((len(lot), len(rang)))
    for k, p in enumerate(lot):
        if p[2] in rang:
            X[k, rang[p[2]]] -= 1
        if p[3] in rang:
            X[k, rang[p[3]]] += 1
    beta = np.linalg.lstsq(X, np.array([p[4] for p in lot]), rcond=None)[0]
    return {annees[0]: 100.0, **{a: 100 * math.exp(beta[i]) for a, i in rang.items()}}


def indice_local(insee, departement, type_bien):
    """L'indice des ventes répétées le plus local possible pour le bien, ou None (pas de fichier DVF+ pour
    ce département, ou trop peu de paires). Rend {zone, paires, annuel, trimestriel, fin}."""
    paires, fin = _paires_vr(departement)
    if not paires:
        return None
    t = "M" if type_bien == "Maison" else "A"
    lot_type = [p for p in paires if p[0] == t]
    uu = unites_urbaines()
    info = uu.get(_insee_rei(insee))
    de = lambda nom: ("d'" if nom[:1].upper() in "AEIOUYÉÈÎ" else "de ") + nom
    nom = (info[3] if info else insee) + (" (arrondissement %s)" % insee if insee != _insee_rei(insee) else "")
    niveaux = [("commune " + de(nom), lambda p: p[1] == insee, VR_MIN_PAIRES)]
    if info:
        # une unité urbaine à cheval sur plusieurs départements (code en 00…) : ses communes du département
        nom_uu = ("communes hors unité urbaine du département" if info[0] == "H"
                  else "unité urbaine %s%s" % (de(info[4]), ", communes du département %s" % departement
                                               if info[1].startswith("00") else ""))
        niveaux.append((nom_uu, lambda p, c=info[1]: (uu.get(_insee_rei(p[1])) or ("", ""))[1] == c, VR_MIN_PAIRES))
    niveaux.append(("département %s" % departement, lambda p: True, VR_MIN_DEPARTEMENT))
    for zone, filtre, minimum in niveaux:
        lot = [p for p in lot_type if filtre(p)]
        if len(lot) >= minimum:
            break
    else:
        return None
    annuel = _bmn(lot)
    return {"zone": zone, "paires": len(lot), "annuel": annuel, "trimestriel": _trimestriel(annuel, fin), "fin": fin}


def _trimestriel(annuel, fin):
    """Trimestriel, comme l'INSEE : chaque niveau annuel est placé au milieu de l'année (au milieu des mois
    couverts pour la dernière année, incomplète), puis interpolé au milieu de chaque trimestre."""
    an_fin, mois_fin = int(fin[:4]), int(fin[5:7])
    points = sorted((a + (0.5 if a < an_fin else mois_fin / 24), v) for a, v in annuel.items())
    trimestriel = {}
    for a in range(min(annuel), an_fin + 1):
        for q in range(1, 5):
            if a == an_fin and 3 * q - 2 > mois_fin:
                break
            x = a + (3 * q - 1.5) / 12
            if x <= points[0][0]:
                v = points[0][1]
            elif x >= points[-1][0]:
                v = points[-1][1]
            else:
                (x0, v0), (x1, v1) = next((p, r) for p, r in zip(points, points[1:]) if p[0] <= x <= r[0])
                v = v0 + (v1 - v0) * (x - x0) / (x1 - x0)
            trimestriel["%d-Q%d" % (a, q)] = round(v, 2)
    return trimestriel


# ---- Calage de l'indice local sur l'INSEE (27/11/2026) -------------------------------------------
# Sur une même zone, les ventes répétées montent plus vite que l'indice INSEE : environ +0,5 point par an
# pour les appartements, +1,5 à 2 points pour les maisons (2014-2025 : Paris appartements +25,5 % contre
# +18,5 % ; maisons de province +48,9 % contre +28,4 %). Raison probable : les travaux faits entre les deux
# ventes, invisibles à surface égale. Le modèle B ajoute déjà les travaux du client : il ne faut pas les
# compter une seconde fois. D'où :
#     indice local = INSEE de la zone × (ventes répétées de la zone du bien ÷ ventes répétées de toute la zone INSEE)
# L'INSEE donne le niveau, les ventes répétées l'écart local ; le biais, commun aux deux, s'annule.
# Contrôle : maisons du Finistère 2021-2025, +13,3 % calé, contre +14 % pour les prix médians DVF.
def _zone_ventes_repetees(zone):
    """Les départements et le filtre de commune qui couvrent la zone d'un indice INSEE."""
    uu = unites_urbaines()
    deps = sorted(f.name[len("vr_paires_"):-len(".json.gz")] for f in CACHE.glob("vr_paires_*.json.gz"))
    metro = [d for d in deps if not d.startswith("97")]
    province = [d for d in metro if d not in DEPARTEMENTS_IDF]
    tout = lambda i: True

    def type_commune(i):
        u = uu.get(_insee_rei(i))
        return u and ("petites" if u[0] == "H" or u[2] < 3 else "banlieues" if u[0] == "B" else "villes")
    if zone in AGGLOMERATIONS.values():
        code = next(c for c, z in AGGLOMERATIONS.items() if z == zone)
        deps_uu = {i[:3] if i.startswith("97") else i[:2] for i, u in uu.items() if u[1] == code}
        return sorted(deps_uu), lambda i: (uu.get(_insee_rei(i)) or ("", ""))[1] == code
    if zone in DEPARTEMENTS_IDF.values():
        return [c for c, n in DEPARTEMENTS_IDF.items() if n == zone], tout
    if zone == "Île-de-France":
        return sorted(DEPARTEMENTS_IDF), tout
    if zone in REGIONS:
        return sorted(REGIONS[zone]), tout
    if zone.startswith("Province, "):
        voulu = {"villes-centres": "villes", "banlieues": "banlieues"}.get(zone[10:], "petites")
        return province, lambda i: type_commune(i) == voulu
    return {"Province": province, "France métropolitaine": metro}.get(zone, deps), tout


def indice_vr_zone(zone, type_bien):
    """L'indice des ventes répétées de toute la zone d'un indice INSEE, ou None. Gardé dans
    cache_sources/vr_zones.json, recalculé quand les paires changent (quelques secondes par zone)."""
    t = "M" if type_bien == "Maison" else "A"
    caches = list(CACHE.glob("vr_paires_*.json.gz"))
    if not caches:
        return None
    marque = max(f.stat().st_mtime for f in caches)
    fichier = CACHE / "vr_zones.json"
    memo = json.loads(fichier.read_text(encoding="utf-8")) if fichier.exists() else {}
    if memo.get("marque") != marque:
        memo = {"marque": marque}
    cle = "%s|%s" % (zone, t)
    if cle not in memo:
        deps, filtre = _zone_ventes_repetees(zone)
        lot, fin = [], ""
        for d in deps:
            paires, f = _paires_vr(d)
            if paires:
                lot += [p for p in paires if p[0] == t and filtre(p[1])]
                fin = max(fin, f)
        memo[cle] = {"paires": len(lot), "fin": fin,
                     "annuel": {str(a): v for a, v in _bmn(lot).items()} if len(lot) >= VR_MIN_DEPARTEMENT else None}
        fichier.write_text(json.dumps(memo), encoding="utf-8")
    d = memo[cle]
    if not d["annuel"]:
        return None
    annuel = {int(a): v for a, v in d["annuel"].items()}
    return {"zone": zone, "paires": d["paires"], "annuel": annuel, "trimestriel": _trimestriel(annuel, d["fin"]),
            "fin": d["fin"]}


def indice_local_cale(insee, departement, type_bien, zone_insee, serie_insee_zone):
    """L'indice local calé sur l'INSEE, trimestriel, sur toute la période de l'indice INSEE : avant 2014 et
    après les dernières ventes DVF+, l'écart local est supposé égal à celui du premier ou du dernier trimestre.
    Rend l'indice local brut complété de {zone_insee, paires_zone, ecart, cale}, ou None."""
    local = indice_local(insee, departement, type_bien)
    large = indice_vr_zone(zone_insee, type_bien) if local else None
    if not large:
        return None
    communs = sorted(set(local["trimestriel"]) & set(large["trimestriel"]))
    ecart = {k: local["trimestriel"][k] / large["trimestriel"][k] for k in communs}
    borne = lambda k: ecart[communs[0]] if k < communs[0] else ecart[communs[-1]]
    cale = {k: v * ecart.get(k, borne(k)) for k, v in serie_insee_zone.items()}
    return dict(local, zone_insee=zone_insee, paires_zone=large["paires"], large=large["trimestriel"],
                ecart=ecart, cale=cale)


SEUIL_CONTROLE = 0.20   # écart au-delà duquel une vente de l'adresse est jugée incohérente


def controle_adresse(dvf, p, g, indice, i_valo, valeur):
    """Les autres ventes du même type de bien, de surface proche (±5 %), au même numéro de la
    même rue, dans les ventes DVF gratuites du modèle par comparaison (5 derniers millésimes). Chacune
    est réactualisée avec le même indice ; si elle s'écarte de plus de 20 % de la valeur estimée,
    c'est probablement un autre lot ou une vente hors marché. Rien ne garantit qu'il s'agisse du
    même logement : un immeuble compte souvent des appartements identiques."""
    if not g.get("numero") or p["type"] not in ("Appartement", "Maison") or p["surface"] <= 0:
        return []
    ventes = [v for v in dvf.ventes(g["insee"])
              if v["categorie"] == p["type"] and v["numero"].lstrip("0") == g["numero"].lstrip("0")
              and dvf.meme_voie(v["voie"], g["voie"])
              and abs(v["surface"] - p["surface"]) <= 0.05 * p["surface"]]
    lignes = []
    for v in sorted(ventes, key=lambda v: v["date"]):
        _, i_vente, _ = indice.valeur(date.fromisoformat(v["date"]))
        if not i_vente:
            continue
        reactualise = v["valeur"] * i_valo / i_vente
        ecart = reactualise / valeur - 1
        achat = (p["date_achat"] and v["date"] == p["date_achat"].isoformat()
                 and abs(v["valeur"] - p["prix_achat"]) < 1)
        lignes.append({"date": v["date"], "prix": v["valeur"], "surface": v["surface"],
                       "reactualise": reactualise, "ecart": ecart,
                       "verdict": "Achat du client" if achat else (
                           "À écarter" if abs(ecart) > SEUIL_CONTROLE else "Cohérente")})
    return lignes


def modele_b(p, g, dvf=None):
    if p["prix_achat"] <= 0 or not p["date_achat"]:
        return {"applicable": False, "message": "Saisir le prix et la date d'achat pour le modèle B."}
    choix, alertes, sources = p["indice"], [], []
    local = indice_insee = None
    type_bien, insee, dep = p["type"], g["insee"], g.get("departement", "")
    if dep in ("57", "67", "68", "976"):
        alertes.append("Le prix d'achat ne peut pas être vérifié dans DVF (Alsace-Moselle et Mayotte "
                       "ne sont pas couverts) : s'appuyer sur l'acte.")

    type_indice = {"Appartement": "Appartements", "Immeuble": "Appartements",
                   "Maison": "Maisons"}.get(type_bien, "Ensemble")
    zones = zones_insee(dep, type_indice, insee)
    fine = (zones[0][0], serie_insee(zones[0][1]))
    # le raccord pour les achats anciens : la zone la plus large, qui remonte le plus loin
    large = (zones[-1][0], serie_insee(zones[-1][1])) if len(zones) > 1 else None
    indice = Indice(fine, large)
    sources.append("Indice : Notaires-Insee, %s, %s, corrigé des variations saisonnières "
                   "(API BDM de l'INSEE)%s." % (
                       zones[0][0], type_indice.lower(),
                       "; raccord « %s » pour les périodes antérieures à %s" % (
                           zones[-1][0], indice.debut_fin) if large else ""))
    if type_indice == "Ensemble" or (dep == "75" and type_bien == "Maison"):
        alertes.append("Pas d'indice INSEE propre à ce type de bien dans cette zone : indice de "
                       "l'ensemble des logements, approximatif.")
    if zones[0][0] in ("Province", "France (hors Mayotte)"):
        alertes.append("Pas d'indice INSEE régional pour ce département : indice « %s », très "
                       "large, qui ne distingue pas la commune du reste du pays." % zones[0][0])
    else:
        alertes.append("Indice « %s » : il ne distingue pas la commune du bien du reste de la zone."
                       % zones[0][0])
    # Indice local (ventes répétées DVF+) en priorité ; l'INSEE reste en comparaison et en raccord.
    indice_insee, local = indice, None
    if choix == "local":
        try:
            local = indice_local_cale(insee, dep, type_bien, zones[0][0], indice_insee.serie())
        except Exception as e:
            alertes.append("Indice local indisponible (%s) : indice INSEE utilisé." % e)
        if local:
            alertes[:] = [a for a in alertes if not a.startswith(("Pas d'indice INSEE régional", "Indice « "))]
            indice = Indice(("local (%s), calé sur l'INSEE « %s »" % (local["zone"], zones[0][0]), local["cale"]))
            debut_dvf, fin_dvf = min(local["ecart"]), max(local["ecart"])
            sources.insert(0, "Indice local = indice INSEE « %s » × (ventes répétées de la zone du bien ÷ ventes "
                              "répétées de toute la zone INSEE). Ventes répétées : DVF+ open-data du Cerema, "
                              "ventes de %s à %s ; %s, %d paires ; zone INSEE, %d paires (méthode "
                              "Bailey-Muth-Nourse). Le calage retire le biais des ventes répétées (travaux entre "
                              "deux ventes) ; avant %s et après %s, écart local figé." % (
                                  zones[0][0], min(local["annuel"]), local["fin"][:7], local["zone"],
                                  local["paires"], local["paires_zone"], debut_dvf, fin_dvf))
            sources[1] = sources[1].replace("Indice : ", "Indice de comparaison : ", 1)
            ecart_valo = local["ecart"][fin_dvf] / local["ecart"].get(_trimestre(p["date_achat"]), local["ecart"][
                debut_dvf if _trimestre(p["date_achat"]) < debut_dvf else fin_dvf]) - 1
            alertes.append("Indice local (%s, %d paires de ventes répétées) : il suit le marché de cette "
                           "zone, pas le bien lui-même. Écart de cette zone avec l'INSEE « %s » depuis l'achat : %+.1f %%."
                           % (local["zone"], local["paires"], zones[0][0], 100 * ecart_valo))
            if _trimestre(p["date_achat"]) < debut_dvf:
                alertes.append("Achat antérieur aux ventes DVF+ (%s) : écart local de %s appliqué à l'INSEE "
                               "jusqu'à cette date." % (debut_dvf, debut_dvf))
            if (p["date_valo"] - date.fromisoformat(local["fin"])).days > 365:
                alertes.append("Dernières ventes DVF+ du %s, plus d'un an avant la valorisation : déposer la "
                               "nouvelle livraison du Cerema dans donnees_cerema/ et lancer preparer_dvfplus.py."
                               % date.fromisoformat(local["fin"]).strftime("%d/%m/%Y"))
        elif "Indice local indisponible" not in " ".join(alertes):
            alertes.append("Pas d'indice local pour ce département (fichier DVF+ du Cerema non déposé dans "
                           "donnees_cerema/, ou trop peu de ventes répétées) : indice INSEE utilisé.")

    achat, valo = p["date_achat"], p["date_valo"]
    if indice.cle(valo) > indice.dernier:
        alertes.append("Date de valorisation au-delà du dernier %s publié : valeur calculée au %s %s."
                       % (indice.pas, indice.pas, indice.dernier))
        valo_k, i_valo, _ = indice.dernier, indice.fin[indice.dernier], indice.nom_fin
    else:
        valo_k, i_valo, _ = indice.valeur(valo)
    achat_k, i_achat, zone_achat = indice.valeur(achat)
    if i_achat is None:
        return {"applicable": False, "message": "Date d'achat antérieure au début de l'indice choisi "
                "(%s)." % (min(indice.large) if indice.large else indice.debut_fin)}
    if zone_achat != indice.nom_fin:
        alertes.append("Achat antérieur au début de l'indice « %s » (%s) : évolution de l'indice "
                       "« %s » jusqu'à cette date." % (indice.nom_fin, indice.debut_fin, zone_achat))

    reactualise = p["prix_achat"] * i_valo / i_achat
    travaux_r = 0.0
    if p["travaux"] > 0:
        i_trav = indice.valeur(p["date_travaux"])[1] if p["date_travaux"] else None
        if i_trav is None:
            alertes.append("Travaux saisis sans date valable : ils ne sont pas réactualisés.")
            travaux_r = p["travaux"]
        else:
            travaux_r = p["travaux"] * i_valo / i_trav
    valeur = reactualise + travaux_r
    duree = (valo - achat).days / 365.25
    if p["mode"] != "Achat classique":
        alertes.append("%s : le prix de départ n'est peut-être pas un prix de marché." % p["mode"])
    if duree > 10:
        alertes.append("Plus de 10 ans de détention : recouper avec un autre modèle.")
    investi = p["prix_achat"] + p["travaux"]
    lignes = [
        ("Indice utilisé", indice.nom_fin, "txt", ""),
        ("Indice à l'achat (%s)" % achat_k, i_achat, "dec", "Zone : %s." % zone_achat),
        ("Indice à la valorisation (%s)" % valo_k, i_valo, "dec", ""),
        ("Évolution du marché entre les deux dates", i_valo / i_achat - 1, "pct_signe", ""),
        ("Prix d'achat réactualisé", reactualise, "eur", "Prix d'achat × indice aujourd'hui ÷ indice à l'achat."),
        ("Travaux réactualisés", travaux_r, "eur", ""),
        ("Valeur estimée", valeur, "eur_gras", ""),
        ("Durée de détention (années)", duree, "dec", ""),
        ("Plus-value latente brute", valeur - investi, "eur_signe", "Avant fiscalité de la plus-value."),
        ("Plus-value latente", (valeur - investi) / investi, "pct_signe", ""),
    ]
    if local and indice_insee:
        k_v = min(indice_insee.cle(valo), indice_insee.dernier)
        i_v, i_a = indice_insee.fin.get(k_v), indice_insee.valeur(achat)[1]
        if i_v and i_a:
            avec_insee = p["prix_achat"] * i_v / i_a + travaux_r
            lignes.append(("Pour comparaison : avec l'indice INSEE (%s)" % indice_insee.nom_fin, avec_insee, "eur",
                           "Évolution INSEE %+.1f %% contre %+.1f %% pour l'indice local."
                           % ((i_v / i_a - 1) * 100, (i_valo / i_achat - 1) * 100)))
    controle = controle_adresse(dvf, p, g, indice, i_valo, valeur) if dvf else []
    autres = [c for c in controle if c["verdict"] != "Achat du client"]
    if autres:
        ecartees = sum(1 for c in autres if c["verdict"] == "À écarter")
        mediane = statistics.median(c["reactualise"] for c in autres)
        lignes.append(("Contrôle : médiane des %d autre(s) vente(s) de l'adresse, réactualisées" % len(autres),
                       mediane, "eur", "Ventes DVF gratuites (ventes du modèle par comparaison)."))
        if ecartees:
            alertes.append("%d vente(s) de l'adresse s'écartent de plus de 20 %% une fois réactualisées : "
                           "probablement un autre lot ou une vente hors marché (voir le contrôle)." % ecartees)
        sources.append("Contrôle : ventes DVF de la même adresse, même type, surface à ±5 % (fichier gratuit "
                       "du modèle par comparaison, 5 derniers millésimes). Même lot non garanti.")
    etiquettes = [etiquette("Géoplateforme IGN", "geo"),
                  etiquette("INSEE · %s" % zones[0][0], url=SERIE_INSEE_PAGE % zones[0][1])]
    if local:
        etiquettes += [etiquette("DVF+ Cerema · ventes répétées", "dvfplus"),
                       etiquette("Unités urbaines INSEE", "uu")]
    if controle:
        etiquettes.append(etiquette("DVF · ventes de l'adresse", "dvf"))
    return {"applicable": True, "valeur": valeur, "lignes": lignes, "alertes": alertes,
            "sources": sources, "etiquettes": etiquettes, "controle": controle}


# ---- Écarts de prix par étiquette DPE selon les notaires (repère, plus utilisé dans le calcul) -----
# Le modèle par comparaison (comparaison.py) mesure l'effet du DPE sur les ventes locales elles-mêmes.
# Ces coefficients nationaux et régionaux restent ici comme repère, pour les maquettes et le document :
# « La valeur verte des logements en France — transactions 2024, analyse détaillée », Notaires de France /
# ADNOV (décembre 2025), tableaux 3 (appartements) et 4 (maisons) : écart de prix par rapport à la classe
# D, toutes choses égales par ailleurs, milieu de l'intervalle de confiance à 95 % ; « non significatif »
# vaut 0 ; A et B groupées (AB) dans les tableaux régionaux ; Corse et outre-mer : chiffres nationaux.

def _c(ab, c, e, f, g):
    return {"A": ab, "B": ab, "C": c, "D": 0.0, "E": e, "F": f, "G": g}


COEFS_DPE = {
    # zone: (appartements, maisons) — en %, écart à la classe D
    "Auvergne-Rhône-Alpes": (_c(11, 5.5, -6, -9, -14.5), _c(11.5, 6, -7.5, -17, -24)),
    "Bourgogne-Franche-Comté": (_c(13, 4.5, -6.5, -15.5, -25), _c(16.5, 8, -9, -20.5, -29.5)),
    "Bretagne": (_c(13, 5.5, -2.5, -11, -19.5), _c(13, 6.5, -9, -19, -22.5)),
    "Centre-Val de Loire": (_c(0, 0, 0, 0, -15), _c(14, 7, -10, -19.5, -27)),
    "Grand Est": (_c(12.5, 5.5, -8, -13.5, -23.5), _c(17.5, 10.5, -11, -20.5, -30)),
    "Hauts-de-France": (_c(0, 0, -7.5, -14.5, -19), _c(11.5, 7, -10.5, -21.5, -29)),
    "Normandie": (_c(15, 6.5, -3.5, -8, -18), _c(13, 5.5, -7.5, -17, -24)),
    "Nouvelle-Aquitaine": (_c(11.5, 5, -8.5, -13, -22), _c(16.5, 8, -11, -23, -32)),
    "Occitanie": (_c(20.5, 7, -4.5, -9, -14.5), _c(19.5, 9, -9.5, -16, -21.5)),
    "Pays de la Loire": (_c(11, 4.5, -4.5, -10, -15), _c(11.5, 6, -9, -18.5, -24.5)),
    "Provence-Alpes-Côte d'Azur": (_c(13, 6, -5, -10.5, -20.5), _c(11.5, 4.5, -7.5, -12, -19.5)),
    "Paris": (_c(0, 0, -2.5, -6.5, -10), None),
    "Petite couronne": (_c(8, 3, -2.5, -7, -14), None),
    "Grande couronne": (_c(7.5, 3, -4, -9, -16.5), _c(7.5, 3.5, -4.5, -11, -16)),
    "France": ({"A": 16, "B": 12, "C": 6, "D": 0.0, "E": -4, "F": -8, "G": -12},
               {"A": 17, "B": 13, "C": 7, "D": 0.0, "E": -9, "F": -18, "G": -25}),
}
ZONES_DPE = {
    "Auvergne-Rhône-Alpes": "01 03 07 15 26 38 42 43 63 69 73 74",
    "Bourgogne-Franche-Comté": "21 25 39 58 70 71 89 90",
    "Bretagne": "22 29 35 56",
    "Centre-Val de Loire": "18 28 36 37 41 45",
    "Grand Est": "08 10 51 52 54 55 57 67 68 88",
    "Hauts-de-France": "02 59 60 62 80",
    "Normandie": "14 27 50 61 76",
    "Nouvelle-Aquitaine": "16 17 19 23 24 33 40 47 64 79 86 87",
    "Occitanie": "09 11 12 30 31 32 34 46 48 65 66 81 82",
    "Pays de la Loire": "44 49 53 72 85",
    "Provence-Alpes-Côte d'Azur": "04 05 06 13 83 84",
    "Paris": "75",
    "Petite couronne": "92 93 94",
    "Grande couronne": "77 78 91 95",
}
DEP_ZONE_DPE = {d: z for z, deps in ZONES_DPE.items() for d in deps.split()}
CLASSES = "ABCDEFG"
ADEME_AGG = ("https://data.ademe.fr/data-fair/api/v1/datasets/dpe03existant/values_agg"
             "?field=etiquette_dpe&agg_size=10&size=0&qs=")


def coefs_dpe(departement, type_bien):
    """Les écarts par étiquette pour la zone et le type : (dict, zone retenue, alerte)."""
    k = 1 if type_bien == "Maison" else 0
    zone = DEP_ZONE_DPE.get(departement)
    if zone and COEFS_DPE[zone][k]:
        return COEFS_DPE[zone][k], zone, None
    pourquoi = ("pas de chiffres régionaux pour les maisons de %s" % zone if zone
                else "pas de chiffres régionaux pour ce territoire (Corse, outre-mer)")
    return COEFS_DPE["France"][k], "France", "Coefficients nationaux : %s." % pourquoi


def repartition_dpe(insee, type_bien):
    """Part de chaque étiquette parmi les DPE de la commune (base ADEME) : {classe: part}."""
    type_ademe = "maison" if type_bien == "Maison" else "appartement"
    qs = 'code_insee_ban:"%s" AND type_batiment:"%s"' % (insee, type_ademe)
    try:
        d = json.loads(_lire_url(ADEME_AGG + urllib.parse.quote(qs),
                                 "dpe_repartition_%s_%s.json" % (insee, type_ademe), 30 * UN_JOUR))
    except Exception:
        return None, 0
    comptes = {a["value"]: a["total"] for a in d.get("aggs", []) if a["value"] in CLASSES}
    total = sum(comptes.values())
    if total < 30:
        return None, total
    return {c: comptes.get(c, 0) / total for c in CLASSES}, total
