"""Modèle par comparaison : la valeur d'un bien d'après les ventes voisines, étiquette énergie comprise.

Auteur : Benjamin Danielou.

Le principe, en cinq étapes
---------------------------
1. Les ventes. Toutes les ventes de la commune des cinq derniers millésimes de DVF géolocalisé
   (DGFiP, mis en forme par Etalab) : prix réels, actés chez le notaire.
2. Le DPE de chaque vente. Pour chaque appartement ou maison vendu, on cherche dans les bases DPE de
   l'ADEME le diagnostic établi à la même adresse, pour un logement du même type et de même surface
   (à 8 % ou 3 m² près), au plus tard trois mois après la vente. Le DPE est obligatoire dans toute vente
   de logement : la plupart des ventes depuis mi-2021 en ont un.
3. Les comparables. Les ventes du même type de bien dans la rue (même voie, ou à moins de 150 m),
   sinon dans le quartier (700 m), sinon dans la commune : on retient la plus petite échelle qui réunit
   assez de ventes.
4. Le poids de chaque vente. Il dépend de deux choses : son ancienneté (une vente de 3 ans compte moitié
   moins qu'une vente d'aujourd'hui) et la proximité de son étiquette énergie avec celle du bien (même
   étiquette : poids plein ; une étiquette d'écart : moitié ; deux : un quart ; plus : un dixième ; DPE de
   la vente inconnu : un peu plus d'un tiers).
5. La valeur. Médiane pondérée des prix au m² des comparables × surface du bien.

Le DPE n'est donc pas un coefficient national appliqué après coup : il décide quelles ventes servent de
référence. Un logement classé F est estimé d'abord d'après les F et les G vendus près de chez lui ; un
logement classé B, d'après les A, B et C. L'écart de prix entre étiquettes est celui du marché local, tel
qu'il ressort des ventes, et l'outil l'affiche (« Le DPE dans la comparaison »).

Sources : DVF géolocalisé (https://files.data.gouv.fr/geo-dvf/), bases DPE de l'ADEME (logements existants
et neufs, API data-fair, sans clé). Tout est gardé en cache dans `cache_comparaison/`.
"""

import csv
import gzip
import io
import json
import math
import re
import threading
import time
import unicodedata
import urllib.error
import urllib.parse
import urllib.request
from datetime import date, timedelta
from pathlib import Path

ICI = Path(__file__).resolve().parent
CACHE = ICI / "cache_comparaison"

# ---- Paramètres du modèle (les seuls chiffres à régler) --------------------------------------------
MILLESIMES = 5              # années de ventes DVF prises en compte
DEMI_VIE_ANS = 3.0          # une vente de 3 ans pèse moitié moins qu'une vente du jour
RAYON_RUE = 150             # m : la rue et ses abords immédiats
RAYON_MEME_VOIE = 600       # m : une vente de la même voie compte dans « rue » jusqu'à cette distance
RAYON_QUARTIER = 700        # m : ce qu'on parcourt à pied
VENTES_SUFFISANTES = 5      # ventes nécessaires pour s'arrêter à une échelle
VENTES_DPE_PROCHES = 3      # …dont au moins 3 d'étiquette proche (une classe d'écart au plus) si le DPE est connu
VENTES_MAX = 80             # au-delà, on garde les plus récentes
POIDS_DPE = {0: 1.0, 1: 0.5, 2: 0.25}   # selon l'écart d'étiquettes ; au-delà : POIDS_DPE_LOIN
POIDS_DPE_LOIN = 0.1
POIDS_DPE_INCONNU = 0.35    # vente dont le DPE n'a pas été retrouvé
TOLERANCE_SURFACE_DPE = (0.08, 3.0)   # 8 % ou 3 m², le plus large des deux
DPE_APRES_VENTE_JOURS = 90  # un DPE établi peu après l'acte reste celui de la vente
DUREE_CACHE_DVF = 7 * 86400
DUREE_CACHE_DPE = 30 * 86400

CLASSES = tuple("ABCDEFG")
ECHELLES = ("rue", "quartier", "commune")
CATEGORIES = ("Appartement", "Maison", "Immeuble", "Local commercial", "Terrain")
LOGEMENTS = ("Appartement", "Maison")
BORNES_PRIX_M2 = {"Terrain": (1, 5000)}       # €/m² plausibles ; autres catégories : BORNES_DEFAUT
BORNES_DEFAUT = (200, 30000)
CULTURES_A_BATIR = {"sols", "terrains a batir", "terrains d'agrement", "jardins"}

DVF_URL = "https://files.data.gouv.fr/geo-dvf/latest/csv/{an}/communes/{dep}/{insee}.csv"
ADEME_URL = "https://data.ademe.fr/data-fair/api/v1/datasets/{base}/lines"
ADEME_CHAMPS = ("numero_voie_ban,nom_rue_ban,type_batiment,surface_habitable_logement,"
                "etiquette_dpe,date_etablissement_dpe")

_verrous = {}
_verrou_general = threading.Lock()
_memoire = {}


# ---- Outils ---------------------------------------------------------------------------------------
def _verrou(cle):
    with _verrou_general:
        return _verrous.setdefault(cle, threading.Lock())


def _sans_accents(texte):
    t = unicodedata.normalize("NFKD", (texte or "").lower())
    return "".join(c for c in t if not unicodedata.combining(c))


# Types de voie (forme longue et abréviations DGFiP) et petits mots, ignorés pour comparer deux noms de voie :
# DVF écrit « ALL DES THERMES », la Base adresse nationale « Allée des Thermes ».
_MOTS_IGNORES = set("""
rue r av ave avenue bd boulevard bld all allee allees ch che chem chemin imp impasse pl place rte route crs cours
quai qu sq square pas passage res residence lot lotissement fbg faubourg rpt rond point sen sentier voie vla villa
cite cit ham hameau ld lieu dit mte montee esp esplanade prom promenade tra traverse ra raidillon port parc pkg
sente venelle vc cd rn grande gde petite pte ancien anc nouvelle zac za zi
de du des la le les l d et a au aux en sur sous st ste saint sainte
""".split())


def mots_voie(voie):
    """Les mots qui distinguent une voie, sans type de voie ni petits mots."""
    mots = re.sub(r"[^a-z0-9]+", " ", _sans_accents(voie)).split()
    return frozenset(m for m in mots if m not in _MOTS_IGNORES)


def meme_voie(a, b):
    """Deux noms de voie désignent-ils la même voie ? (« ALL DES THERMES » = « Allée des Thermes »)"""
    ma, mb = mots_voie(a), mots_voie(b)
    return bool(ma) and ma == mb


def _numero(n):
    m = re.match(r"\d+", str(n or "").strip())
    return m.group(0).lstrip("0") if m else ""


def distance_m(lat1, lon1, lat2, lon2):
    """Distance à vol d'oiseau, en mètres (formule de haversine)."""
    if None in (lat1, lon1, lat2, lon2):
        return None
    r = 6371000.0
    p1, p2 = math.radians(lat1), math.radians(lat2)
    dp, dl = p2 - p1, math.radians(lon2 - lon1)
    h = math.sin(dp / 2) ** 2 + math.cos(p1) * math.cos(p2) * math.sin(dl / 2) ** 2
    return 2 * r * math.asin(math.sqrt(h))


def _float(x):
    try:
        return float(str(x).replace(",", "."))
    except (TypeError, ValueError):
        return 0.0


def _telecharger(url, delai=60):
    requete = urllib.request.Request(url, headers={"User-Agent": "modele-comparaison/1.0"})
    with urllib.request.urlopen(requete, timeout=delai) as r:
        return r.read()


def _cache_lire(nom, duree):
    f = CACHE / nom
    if f.exists() and time.time() - f.stat().st_mtime < duree:
        with gzip.open(f, "rt", encoding="utf-8") as g:
            return json.load(g)
    return None


def _cache_ecrire(nom, donnees):
    CACHE.mkdir(exist_ok=True)
    tmp = CACHE / (nom + ".tmp")
    with gzip.open(tmp, "wt", encoding="utf-8") as g:
        json.dump(donnees, g, ensure_ascii=False)
    tmp.replace(CACHE / nom)


def departement(insee):
    return insee[:3] if insee.startswith("97") else insee[:2]


# ---- 1. Les ventes DVF de la commune --------------------------------------------------------------
def _une_mutation(lignes):
    """Les lignes DVF d'une même mutation → une vente, ou None si elle n'est pas comparable
    (plusieurs biens de natures différentes, deux logements, prix aberrant…)."""
    l0 = lignes[0]
    if l0["nature_mutation"] not in ("Vente", "Vente en l'état futur d'achèvement"):
        return None
    valeur = _float(l0["valeur_fonciere"])
    if valeur < 1000:
        return None

    locaux, terrains, cultures = {}, set(), set()
    for l in lignes:
        if l["type_local"]:
            cle = (l["id_parcelle"], l["type_local"], l["surface_reelle_bati"],
                   l["nombre_pieces_principales"], l["lot1_numero"])
            locaux[cle] = l
        if l["nature_culture"]:
            terrains.add((l["id_parcelle"], l["nature_culture"], l["surface_terrain"]))
            cultures.add(_sans_accents(l["nature_culture"]))
    logements = [l for l in locaux.values() if l["type_local"] in LOGEMENTS]
    commerces = [l for l in locaux.values() if l["type_local"].startswith("Local")]
    dependances = sum(1 for l in locaux.values() if l["type_local"] == "Dépendance")
    terrain = sum(_float(t[2]) for t in terrains)

    if logements and not commerces:
        if len(logements) == 1:
            ref = logements[0]
            categorie = ref["type_local"]
        elif len(logements) >= 3:
            ref, categorie = logements[0], "Immeuble"
        else:
            return None   # deux logements vendus ensemble : prix au m² ambigu
        surface = sum(_float(l["surface_reelle_bati"]) for l in logements)
        pieces = sum(int(_float(l["nombre_pieces_principales"])) for l in logements)
        if surface < 9:
            return None
    elif commerces and not logements:
        ref, categorie = commerces[0], "Local commercial"
        surface, pieces = sum(_float(l["surface_reelle_bati"]) for l in commerces), 0
        if surface < 9:
            return None
    elif not locaux and cultures and cultures <= CULTURES_A_BATIR:
        ref, categorie, surface, pieces = l0, "Terrain", terrain, 0
        if surface < 20:
            return None
    else:
        return None

    prix_m2 = valeur / surface
    bas, haut = BORNES_PRIX_M2.get(categorie, BORNES_DEFAUT)
    if not bas <= prix_m2 <= haut:
        return None
    lat, lon = _float(ref["latitude"]) or None, _float(ref["longitude"]) or None
    return {
        "id": l0["id_mutation"], "date": l0["date_mutation"], "valeur": valeur,
        "categorie": categorie, "surface": round(surface, 1), "pieces": pieces,
        "terrain": round(terrain), "dependances": dependances, "prix_m2": round(prix_m2),
        "numero": (ref["adresse_numero"] or "") + (ref["adresse_suffixe"] or ""),
        "voie": ref["adresse_nom_voie"] or "", "lat": lat, "lon": lon,
        "neuf": l0["nature_mutation"] != "Vente",
    }


def _ventes_annee(an, insee):
    """Les ventes d'un millésime ; [] si le millésime n'existe pas, None si le serveur ne répond pas."""
    url = DVF_URL.format(an=an, dep=departement(insee), insee=insee)
    try:
        brut = _telecharger(url)
    except urllib.error.HTTPError as e:
        return [] if e.code == 404 else None
    except (urllib.error.URLError, TimeoutError, OSError):
        return None
    mutations = {}
    for l in csv.DictReader(io.StringIO(brut.decode("utf-8-sig"))):
        mutations.setdefault(l["id_mutation"], []).append(l)
    return [v for v in map(_une_mutation, mutations.values()) if v]


def _donnees_commune(insee):
    """{"millesimes": [...], "incomplet": bool, "ventes": [...]} — cache disque et mémoire."""
    if insee in _memoire and time.time() - _memoire[insee][0] < 600:
        return _memoire[insee][1]
    with _verrou("dvf" + insee):
        nom = "dvf_%s.json.gz" % insee
        donnees = _cache_lire(nom, DUREE_CACHE_DVF)
        if donnees is None:
            millesimes, ventes, incomplet = [], [], False
            for an in range(date.today().year, date.today().year - MILLESIMES - 3, -1):
                lot = _ventes_annee(an, insee)
                if lot is None:
                    incomplet = True
                    continue
                if lot or millesimes:     # les années récentes pas encore publiées sont sautées
                    millesimes.append(an)
                    ventes += lot
                if len(millesimes) == MILLESIMES:
                    break
            donnees = {"millesimes": sorted(millesimes), "incomplet": incomplet, "ventes": ventes}
            if not incomplet:
                _cache_ecrire(nom, donnees)
        _memoire[insee] = (time.time(), donnees)
        return donnees


def ventes(insee):
    """Toutes les ventes comparables de la commune (5 derniers millésimes DVF)."""
    return _donnees_commune(insee)["ventes"]


def annees_disponibles(insee):
    return _donnees_commune(insee)["millesimes"]


# ---- 2. Le DPE de chaque vente --------------------------------------------------------------------
def _dpe_commune(insee):
    """Tous les DPE de logements de la commune (bases ADEME existants et neufs), indexés par adresse :
    {(numéro, mots de la voie): [(type, surface, classe, date), …]}."""
    with _verrou("dpe" + insee):
        nom = "dpe_%s.json.gz" % insee
        liste = _cache_lire(nom, DUREE_CACHE_DPE)
        if liste is None:
            liste = []
            for base in ("dpe03existant", "dpe02neuf"):
                url = (ADEME_URL.format(base=base) + "?size=10000&select=" + ADEME_CHAMPS + "&qs="
                       + urllib.parse.quote('code_insee_ban:"%s"' % insee))
                for _ in range(40):    # 400 000 DPE au plus
                    page = json.loads(_telecharger(url, delai=120))
                    for d in page.get("results", []):
                        if d.get("etiquette_dpe") in CLASSES and d.get("surface_habitable_logement"):
                            liste.append([d.get("numero_voie_ban"), d.get("nom_rue_ban"),
                                          d.get("type_batiment"), d["surface_habitable_logement"],
                                          d["etiquette_dpe"], d.get("date_etablissement_dpe") or ""])
                    url = page.get("next")
                    if not url or not page.get("results"):
                        break
            _cache_ecrire(nom, liste)
    index = {}
    for numero, voie, type_bat, surface, classe, jour in liste:
        index.setdefault((_numero(numero), mots_voie(voie)), []).append((type_bat, surface, classe, jour))
    return index


def _dpe_de_la_vente(v, index):
    """La classe DPE du logement vendu, ou None si on ne la retrouve pas sans ambiguïté."""
    if v["categorie"] not in LOGEMENTS:
        return None
    candidats = index.get((_numero(v["numero"]), mots_voie(v["voie"])), [])
    if not candidats:
        return None
    type_ademe = v["categorie"].lower()
    tolerance = max(TOLERANCE_SURFACE_DPE[0] * v["surface"], TOLERANCE_SURFACE_DPE[1])
    limite = (date.fromisoformat(v["date"]) + timedelta(days=DPE_APRES_VENTE_JOURS)).isoformat()
    bons = [(abs(s - v["surface"]), j, c) for t, s, c, j in candidats
            if t == type_ademe and abs(s - v["surface"]) <= tolerance and j and j <= limite]
    if not bons:
        return None
    ecart_min = min(b[0] for b in bons)
    proches = [b for b in bons if b[0] <= ecart_min + 1]
    # Plusieurs logements identiques à la même adresse et d'étiquettes différentes : on ne tranche pas.
    if len({b[2] for b in proches}) > 1:
        return None
    return proches[0][2]


def ventes_avec_dpe(insee):
    """Les ventes de la commune, chacune avec sa classe DPE (clé « dpe », None si inconnue)."""
    try:
        index = _dpe_commune(insee)
    except Exception:
        index = {}
    return [dict(v, dpe=_dpe_de_la_vente(v, index)) for v in ventes(insee)], bool(index)


# ---- 3 et 4. Comparables et poids -----------------------------------------------------------------
def types_choisis(texte):
    """Le type saisi → la catégorie DVF comparée (Appartement par défaut)."""
    t = (texte or "").strip()
    return t if t in CATEGORIES else "Appartement"


def _poids_age(jour, aujourdhui):
    ans = max(0.0, (aujourdhui - date.fromisoformat(jour)).days / 365.25)
    return 0.5 ** (ans / DEMI_VIE_ANS)


def _poids_dpe(classe_bien, classe_vente):
    if classe_bien not in CLASSES:
        return 1.0
    if classe_vente not in CLASSES:
        return POIDS_DPE_INCONNU
    return POIDS_DPE.get(abs(CLASSES.index(classe_bien) - CLASSES.index(classe_vente)), POIDS_DPE_LOIN)


def quantile_pondere(valeurs_poids, q):
    """Le quantile q (0 à 1) d'une liste de (valeur, poids)."""
    lot = sorted((v, p) for v, p in valeurs_poids if p > 0)
    if not lot:
        return None
    total, cumul = sum(p for _, p in lot), 0.0
    for v, p in lot:
        cumul += p
        if cumul >= q * total - 1e-9:
            return v
    return lot[-1][0]


def comparables_par_echelle(insee, lat, lon, voie, type_local, surface_min=0, surface_max=0):
    """Les ventes comparables à chaque échelle, avec leur distance au bien : ({échelle: [ventes]}, dpe_dispo)."""
    toutes, dpe_dispo = ventes_avec_dpe(insee)
    lots = {e: [] for e in ECHELLES}
    for v in toutes:
        if v["categorie"] != type_local or v["neuf"]:
            continue
        if surface_min and v["surface"] < surface_min or surface_max and v["surface"] > surface_max:
            continue
        d = distance_m(lat, lon, v["lat"], v["lon"])
        v = dict(v, d=round(d) if d is not None else None)
        lots["commune"].append(v)
        if d is not None and d <= RAYON_QUARTIER:
            lots["quartier"].append(v)
        if d is not None and (d <= RAYON_RUE or (d <= RAYON_MEME_VOIE and meme_voie(v["voie"], voie))):
            lots["rue"].append(v)
    for e in ECHELLES:
        lots[e].sort(key=lambda v: v["date"], reverse=True)
    return lots, dpe_dispo


def _choisir_echelle(lots, echelle):
    if echelle in ECHELLES:
        return echelle
    for e in ECHELLES:
        if len(lots[e]) >= VENTES_SUFFISANTES:
            return e
    return "commune"


def _proches_en_dpe(lot, classe):
    """Les ventes du lot dont l'étiquette est à une classe au plus de celle du bien."""
    return sum(1 for v in lot[:VENTES_MAX] if v["dpe"] in CLASSES
               and abs(CLASSES.index(v["dpe"]) - CLASSES.index(classe)) <= 1)


def _choisir_echelle_dpe(lots, echelle, classe):
    """L'échelle quand le DPE du bien est connu : la plus petite qui réunit assez de ventes ET au moins
    VENTES_DPE_PROCHES ventes d'étiquette proche. (échelle, DPE utilisable ?)"""
    if echelle in ECHELLES:
        return echelle, _proches_en_dpe(lots[echelle], classe) >= VENTES_DPE_PROCHES
    for e in ECHELLES:
        if len(lots[e]) >= VENTES_SUFFISANTES and _proches_en_dpe(lots[e], classe) >= VENTES_DPE_PROCHES:
            return e, True
    return _choisir_echelle(lots, ""), False


# ---- 5. L'estimation ------------------------------------------------------------------------------
def _note(valeur, bornes):
    """0 (sans risque), 0,5 ou 1 (risque élevé) selon que la valeur passe les deux bornes."""
    return 0.0 if valeur <= bornes[0] else (0.5 if valeur <= bornes[1] else 1.0)


def _mot(note):
    if note is None:
        return "inconnu"
    return "faible" if note < 0.34 else ("modéré" if note < 0.67 else "élevé")


def _risques(lot, echelle, classe_bien, prix, proposition, bas, haut, aujourdhui):
    ind = []

    def ajouter(nom, valeur, note, detail):
        ind.append({"nom": nom, "valeur": valeur, "note": note, "mot": _mot(note), "detail": detail})

    n = len(lot)
    if not n:
        return {"note": None, "mot": "inconnu", "indicateurs": []}
    ajouter("Nombre de ventes", "%d ventes" % n, 1.0 if n < 5 else (0.5 if n < 15 else 0.0),
            "Moins de 5 ventes : risque élevé ; moins de 15 : modéré.")
    ajouter("Échelle de comparaison", echelle, {"rue": 0.0, "quartier": 0.5, "commune": 1.0}[echelle],
            "Plus l'échelle est large, moins les ventes ressemblent au bien.")
    if bas:
        ajouter("Dispersion des prix", "×%.2f entre 10e et 90e centile" % (haut / bas),
                _note(haut / bas, (1.6, 2.2)), "Écart entre les ventes chères et les ventes bon marché.")
    ages = [(aujourdhui - date.fromisoformat(v["date"])).days / 365.25 for v in lot]
    age = sorted(ages)[len(ages) // 2]
    ajouter("Ancienneté des ventes", "%.1f ans (médiane)" % age, _note(age, (1.5, 3.0)),
            "Des ventes anciennes reflètent moins bien le marché d'aujourd'hui.")
    connus = sum(1 for v in lot if v["dpe"] in CLASSES)
    if classe_bien in CLASSES:
        part = connus / n
        ajouter("Ventes au DPE connu", "%d %%" % round(part * 100), _note(1 - part, (0.5, 0.75)),
                "Part des comparables dont l'étiquette a été retrouvée dans les bases ADEME.")
    else:
        ajouter("DPE du bien", "inconnu", 1.0,
                "Sans l'étiquette du bien, les ventes ne sont pas pondérées par le DPE.")
    if prix and proposition:
        ecart = prix / proposition - 1
        ajouter("Positionnement du prix", "%+.0f %%" % (ecart * 100), _note(abs(ecart), (0.10, 0.25)),
                "Écart entre le prix payé ou demandé et la valeur estimée.")
    notes = [i["note"] for i in ind]
    globale = sum(notes) / len(notes)
    return {"note": round(globale, 2), "mot": _mot(globale), "indicateurs": ind}


def _lecture_dpe(commune, classe_bien, valeur_dpe, valeur_sans, aujourdhui):
    """Le bloc « Le DPE dans la comparaison » : ce que les ventes de la commune disent des étiquettes."""
    groupes = (("A à C", "ABC"), ("D", "D"), ("E", "E"), ("F et G", "FG"))
    lignes = [("Classe DPE du bien", classe_bien if classe_bien in CLASSES else "inconnue", "txt", "")]
    connus = [v for v in commune if v["dpe"] in CLASSES]
    lignes.append(("Ventes de la commune au DPE retrouvé", "%d sur %d" % (len(connus), len(commune)), "txt",
                   "Même adresse, même type de logement, même surface à 8 % près, DPE établi avant la vente."))
    for nom, cl in groupes:
        lot = [(v["prix_m2"], _poids_age(v["date"], aujourdhui)) for v in connus if v["dpe"] in tuple(cl)]
        if len(lot) >= 3:
            lignes.append(("Prix médian au m², étiquettes %s (%d ventes)" % (nom, len(lot)),
                           quantile_pondere(lot, 0.5), "eur", "Ventes de la commune, pondérées par l'âge."))
    if valeur_dpe and valeur_sans:
        lignes.append(("Valeur sans tenir compte du DPE", valeur_sans, "eur",
                       "Mêmes ventes, pondérées par l'âge seulement."))
        lignes.append(("Effet de l'étiquette sur la valeur", valeur_dpe / valeur_sans - 1, "pct_signe",
                       "Ce que change la pondération par le DPE."))
        lignes.append(("Valeur du modèle", valeur_dpe, "eur_gras", ""))
    return lignes


def estimer(insee, lat, lon, voie, type_local="Appartement", surface=0, prix=0, echelle="",
            surface_min=0, surface_max=0, classe_dpe=None, aujourdhui=None):
    """L'estimation complète, au format attendu par l'interface."""
    aujourdhui = aujourdhui or date.today()
    donnees = _donnees_commune(insee)
    lots, dpe_dispo = comparables_par_echelle(insee, lat, lon, voie, type_local, surface_min, surface_max)
    disponibles = {e: len(lots[e]) for e in ECHELLES}
    if type_local not in LOGEMENTS or classe_dpe not in CLASSES:
        classe_dpe = None
    alertes = []
    classe_ponderee = classe_dpe
    if classe_dpe:
        echelle, dpe_utilisable = _choisir_echelle_dpe(lots, echelle, classe_dpe)
        if not dpe_utilisable:
            classe_ponderee = None
            alertes.append("Moins de %d ventes d'étiquette proche de %s (à une classe près) à l'échelle "
                           "« %s » : les ventes ne sont pas pondérées par le DPE."
                           % (VENTES_DPE_PROCHES, classe_dpe, echelle))
    else:
        echelle = _choisir_echelle(lots, echelle)
    lot = lots[echelle][:VENTES_MAX]

    for v in lot:
        v["poids_age"] = _poids_age(v["date"], aujourdhui)
        v["poids_dpe"] = _poids_dpe(classe_ponderee, v["dpe"])
        v["poids"] = round(v["poids_age"] * v["poids_dpe"], 3)
    avec_dpe = [(v["prix_m2"], v["poids"]) for v in lot]
    sans_dpe = [(v["prix_m2"], v["poids_age"]) for v in lot]
    median = quantile_pondere(avec_dpe, 0.5)
    bas, haut = quantile_pondere(avec_dpe, 0.1), quantile_pondere(avec_dpe, 0.9)
    median_sans = quantile_pondere(sans_dpe, 0.5)
    proposition = median * surface if median and surface else None
    valeur_sans = median_sans * surface if median_sans and surface else None

    if donnees["incomplet"]:
        alertes.append("Un millésime DVF n'a pas répondu : estimation sur des ventes incomplètes.")
    if not dpe_dispo and type_local in LOGEMENTS:
        alertes.append("Bases DPE de l'ADEME indisponibles : ventes non pondérées par l'étiquette.")
    if classe_ponderee and lot:
        memes = sum(1 for v in lot if v["dpe"] == classe_dpe)
        if memes < 3:
            alertes.append("Moins de 3 ventes de même étiquette (%s) à l'échelle « %s » : la valeur s'appuie "
                           "surtout sur des étiquettes voisines." % (classe_dpe, echelle))

    dpe = {"applicable": type_local in LOGEMENTS and bool(lot),
           "message": "Le DPE ne concerne que les appartements et les maisons." if type_local not in LOGEMENTS
           else "Aucune vente comparable.",
           "lignes": _lecture_dpe(lots["commune"], classe_dpe, proposition, valeur_sans, aujourdhui),
           "alertes": alertes, "valeur": proposition, "valeur_sans_dpe": valeur_sans}

    return {
        "millesimes": donnees["millesimes"], "incomplet": donnees["incomplet"],
        "disponibles": disponibles, "echelle": echelle, "n": len(lot),
        "median": median, "bas": bas, "haut": haut, "median_sans_dpe": median_sans,
        "proposition": proposition, "classe_dpe": classe_dpe,
        "risques": _risques(lot, echelle, classe_dpe, prix, proposition, bas, haut, aujourdhui),
        "ventes": lot, "dpe": dpe,
    }


# ---- Export Excel ---------------------------------------------------------------------------------
COLONNES = (("Date", "date", 11), ("N°", "numero", 6), ("Voie", "voie", 32), ("Catégorie", "categorie", 13),
            ("Surface (m²)", "surface", 11), ("Pièces", "pieces", 7), ("Terrain (m²)", "terrain", 11),
            ("Prix (€)", "valeur", 13), ("€/m²", "prix_m2", 9), ("Distance (m)", "d", 11),
            ("DPE", "dpe", 6), ("Poids", "poids", 8))


def classeur(insee, lat, lon, voie, type_local="Appartement", adresse="", surface=0, echelle="",
             surface_min=0, surface_max=0, classe_dpe=None):
    """Un classeur Excel : la synthèse, puis les ventes de chaque échelle (celles retenues surlignées)."""
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill

    r = estimer(insee, lat, lon, voie, type_local, surface, 0, echelle, surface_min, surface_max, classe_dpe)
    lots, _ = comparables_par_echelle(insee, lat, lon, voie, type_local, surface_min, surface_max)
    retenues = {v["id"] for v in r["ventes"]}
    poids = {v["id"]: v["poids"] for v in r["ventes"]}
    gras, jaune = Font(bold=True), PatternFill("solid", start_color="FFF2A8", end_color="FFF2A8")

    wb = Workbook()
    ws = wb.active
    ws.title = "Synthèse"
    for ligne in (("Adresse", adresse), ("Type de bien", type_local), ("Surface (m²)", surface or None),
                  ("Classe DPE du bien", classe_dpe or "inconnue"), ("Millésimes DVF", ", ".join(
                      map(str, r["millesimes"]))), ("Échelle retenue", r["echelle"]), ("Ventes retenues", r["n"]),
                  ("Prix médian pondéré (€/m²)", r["median"] and round(r["median"])),
                  ("10e centile (€/m²)", r["bas"]), ("90e centile (€/m²)", r["haut"]),
                  ("Valeur estimée (€)", r["proposition"] and round(r["proposition"])),
                  ("Valeur sans tenir compte du DPE (€)", r["dpe"]["valeur_sans_dpe"]
                   and round(r["dpe"]["valeur_sans_dpe"]))):
        ws.append(ligne)
        ws.cell(ws.max_row, 1).font = gras
    ws.column_dimensions["A"].width, ws.column_dimensions["B"].width = 36, 50

    for e in ECHELLES:
        f = wb.create_sheet(e.capitalize())
        f.append([c[0] for c in COLONNES])
        for c in f[1]:
            c.font = gras
        for v in lots[e]:
            f.append([poids.get(v["id"]) if k == "poids" else v.get(k) for _, k, _ in COLONNES])
            if e == r["echelle"] and v["id"] in retenues:
                for c in f[f.max_row]:
                    c.fill = jaune
        for i, (_, _, largeur) in enumerate(COLONNES):
            f.column_dimensions[chr(65 + i)].width = largeur
        f.freeze_panes = "A2"
    return wb


def nom_fichier(adresse, type_local, extension=".xlsx"):
    base = re.sub(r"[^\w\- ]+", "", _sans_accents(adresse)).strip().replace(" ", "_")[:60]
    return "comparaison_%s_%s%s" % (base or "adresse", type_local.replace(" ", "_").lower(), extension)


def en_tete_fichier(nom):
    """L'en-tête Content-Disposition d'un téléchargement (nom ASCII + nom UTF-8)."""
    ascii_ = nom.encode("ascii", "ignore").decode() or "classeur.xlsx"
    return 'attachment; filename="%s"; filename*=UTF-8\'\'%s' % (ascii_, urllib.parse.quote(nom))
