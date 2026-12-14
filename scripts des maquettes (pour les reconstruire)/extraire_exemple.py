"""Extrait de l'outil toutes les données de marché d'un bien d'exemple et les écrit dans exemple.json,
que lisent build_modele_a.py et build_modele_b.py. Pour changer d'exemple : modifier BIEN ci-dessous,
lancer ce script, puis reconstruire les deux maquettes. Fonctionne pour toute adresse française couverte
par DVF (pas l'Alsace-Moselle ni Mayotte).

    python extraire_exemple.py
"""
import json
import re
import statistics
import sys
import urllib.parse
from datetime import date
from pathlib import Path

ICI = Path(__file__).resolve().parent
OUTIL = ICI.parent / "outil (interface et modèles)"
sys.path.insert(0, str(OUTIL))
import interface  # noqa: E402  (charge aussi le modèle par comparaison)
import modeles    # noqa: E402

dvf = interface.comparaison

# ---- Le bien d'exemple : un appartement vendu loué, trouvé sur Bien'ici le 26/11/2026 ---------------
BIEN = {
    "adresse": "1112 Allée des Thermes, 34990 Juvignac",
    "type": "Appartement", "surface": 59.35, "pieces": 3,
    "loue": "Oui", "loyer_bail": 917.55,          # 767,55 € hors charges + 150 € de provisions
    "charges_copro": 2238, "taxe_fonciere": 1672, "dpe": "C",
    "prix_annonce": 175000,
    "prix_achat": 178000, "date_achat": "2022-07-22", "mode": "Achat classique", "travaux": 0,
    "date_valo": "2026-11-26",
    "annonce": ("Annonce Bien'ici réf. 1304VA02 (26/11/2026) : T3 de 59,35 m² en rez-de-jardin, résidence Villa "
                "Aquaé (2015), golf de Fontcaude, vendu loué. Loyer 767,55 € + 150 € de provisions ; charges de "
                "copropriété 2 238 €/an dont 1 485 € récupérables ; taxe foncière 1 672 € ; DPE C ; chauffage gaz "
                "collectif ; prix 175 000 € honoraires inclus."),
    "identification": ("Adresse retrouvée par recoupement : DPE ADEME du 20/04/2023 au 1112 allée des Thermes "
                       "(59,4 m², C, gaz collectif, 2015). Plusieurs T3 identiques dans la résidence : le lot exact, "
                       "donc l'achat du 22/07/2022 à 178 000 € (vente DVF d'un T3 de 58 m² avec 1 dépendance), "
                       "est probable mais à confirmer auprès de l'agence."),
}


def main():
    p = interface._lire(urllib.parse.urlencode(dict(BIEN, dpe=BIEN["dpe"], indice="local", source_prix="dvf")))
    g = interface.lancer.geocoder(BIEN["adresse"])
    insee, dep = g["insee"], g["departement"]

    # Le modèle par comparaison (ventes voisines pondérées par le DPE)
    j = interface.estimer_comparaison(p)

    # Loyers (Carte des loyers) et prix médians DVF par segment
    marche = []
    for seg in ("T1-T2", "T3 et plus", "Maison"):
        loyer = modeles.loyer_marche(insee, seg)
        prix, seg_prix = modeles.prix_du_marche(dvf, insee, seg, [])
        marche.append({"segment": seg, "surface_ref": modeles.SURFACE_TYPE[seg],
                       "loyer": loyer["loyer"], "bas": loyer["bas"], "haut": loyer["haut"], "r2": loyer["r2"],
                       "annonces": loyer["annonces"], "prix": prix["prix"], "ventes": prix["ventes"],
                       "debut": prix["debut"], "fin": prix["fin"]})

    # Taxe foncière estimée (REI de la DGFiP, surfaces DVF)
    base, nombre, taux_fb, teom = modeles._rei()[modeles._insee_rei(insee)]
    surfaces = [v["surface"] for v in dvf.ventes(insee)
                if v["categorie"] in ("Appartement", "Maison") and not v.get("neuf")]
    rei = {"base": base, "nombre": nombre, "taux_tfb": taux_fb / 100, "taux_teom": teom / 100,
           "surface_moy": round(statistics.mean(surfaces), 2), "n_surf": len(surfaces),
           "annees": "%d-%d" % (min(dvf.annees_disponibles(insee)), max(dvf.annees_disponibles(insee)))}

    # Coût des travaux F ou G (audits ADEME)
    renov = {}
    for t in ("Appartement", "Maison"):
        r = modeles.cout_renovation(dep, t)
        s = r.get("stat") or {}
        n = s.get("n") or 0
        part = lambda *cl: round(sum(s.get("classes", {}).get(c, 0) for c in cl) / n, 2) if n else None
        renov[t] = {"n": n, "q1": r["q1"], "mediane": r["cout"], "q3": r["q3"], "zone": r.get("zone", "repère"),
                    "debut": s.get("debut"), "fin": s.get("fin"), "E": part("E"), "D": part("D"),
                    "C_ou_mieux": part("A", "B", "C")}

    # Étiquettes DPE de la commune et écarts des notaires
    comptes = {}
    for t in ("Appartement", "Maison"):
        modeles.repartition_dpe(insee, t)
        f = modeles.CACHE / ("dpe_repartition_%s_%s.json" % (insee, "maison" if t == "Maison" else "appartement"))
        comptes[t] = {a["value"]: a["total"] for a in json.loads(f.read_text(encoding="utf-8"))["aggs"]}
    coefs_a, zone_dpe, _ = modeles.coefs_dpe(dep, "Appartement")
    coefs_m, _, _ = modeles.coefs_dpe(dep, "Maison")
    dpe = {"zone": zone_dpe, "classes": {c: [coefs_a[c] / 100, coefs_m[c] / 100,
                                              comptes["Appartement"].get(c, 0), comptes["Maison"].get(c, 0)]
                                          for c in "ABCDEFG"}}

    # Indice INSEE de la zone (modèle B), trimestriel
    zones_a = modeles.zones_insee(dep, "Appartements", insee)
    zones_m = modeles.zones_insee(dep, "Maisons", insee)
    insee_idx = {"zone": zones_a[0][0], "zone_maison": zones_m[0][0], "idbank_appart": zones_a[0][1], "idbank_maison": zones_m[0][1],
                 "appart": modeles.serie_insee(zones_a[0][1]), "maison": modeles.serie_insee(zones_m[0][1])}

    # Indice local (modèle B) : ventes répétées de DVF+ du Cerema, de la zone du bien et de toute la zone INSEE
    # (pour le calage sur l'INSEE), trimestrielles, appartements et maisons
    local = {}
    for t, zones in (("Appartement", zones_a), ("Maison", zones_m)):
        l = modeles.indice_local_cale(insee, dep, t, zones[0][0], modeles.serie_insee(zones[0][1]))
        if not l:
            sys.exit("Pas d'indice local pour le département %s : lancer preparer_dvfplus.py (voir NOTES_PROJET.md)."
                     % dep)
        local[t] = {"zone": l["zone"], "paires": l["paires"], "fin": l["fin"], "trimestriel": l["trimestriel"],
                    "zone_insee": l["zone_insee"], "paires_zone": l["paires_zone"], "large": l["large"]}

    # Ventes DVF de la même adresse (contrôle du modèle B), hors achat du client
    controle = [{"date": v["date"], "prix": v["valeur"], "surface": v["surface"], "dependances": v["dependances"]}
                for v in sorted(dvf.ventes(insee), key=lambda v: v["date"])
                if v["categorie"] == BIEN["type"] and v["numero"].lstrip("0") == g["numero"].lstrip("0")
                and dvf.meme_voie(v["voie"], g["voie"]) and abs(v["surface"] - BIEN["surface"]) <= 0.05 * BIEN["surface"]
                and not (v["date"] == BIEN["date_achat"] and abs(v["valeur"] - BIEN["prix_achat"]) < 1)]

    # Ce que le terrain ajoute au prix d'une maison dans la commune (modèle A, maisons)
    terrain = modeles.valeur_terrain(dvf, insee)

    taux_oat, mois_oat = modeles.oat()
    m = interface.estimer_modeles(p)
    m_insee = interface.estimer_modeles(dict(p, indice="insee"))
    exemple = {
        "extraction": date.today().isoformat(),
        "bien": dict(BIEN, commune=(re.search(r"\d{5} (.+)$", g["label"]) or re.search(r"(.+)", g["label"])).group(1),
                     insee=insee, departement=dep, label=g["label"], id_ban=g.get("id")),
        "marche": marche, "rei": rei, "oat": {"taux": taux_oat, "mois": mois_oat}, "renov": renov,
        "copro_repere": modeles.COPRO_REPERE, "dpe": dpe, "insee": insee_idx, "local": local, "controle": controle,
        "terrain": terrain, "terrain_c_max": modeles.TERRAIN_C_MAX, "terrain_rapport": modeles.TERRAIN_RAPPORT,
        "comparaison": {"valeur": j["proposition"], "median": j["median"], "echelle": j["echelle"], "n": j["n"]},
        "outil": {"a": m["a"].get("valeur"), "b": m["b"].get("valeur"), "b_insee": m_insee["b"].get("valeur")},
    }
    (ICI / "exemple.json").write_text(json.dumps(exemple, ensure_ascii=False, indent=1), encoding="utf-8")
    print("exemple.json écrit :", g["label"], "| A", round(exemple["outil"]["a"]), "| B", round(exemple["outil"]["b"]),
          "(INSEE %d)" % round(exemple["outil"]["b_insee"]), "| Comparaison", exemple["comparaison"]["valeur"],
          "| indice local :", local[BIEN["type"]]["zone"], local[BIEN["type"]]["paires"], "paires")


if __name__ == "__main__":
    main()
