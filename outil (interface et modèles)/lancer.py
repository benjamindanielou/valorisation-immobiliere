"""Le modèle par comparaison en ligne de commande, et le géocodeur commun à tout l'outil.

Utilisation (dans un terminal, depuis ce dossier) :
    python lancer.py "1112 allée des Thermes, Juvignac" --type Appartement --surface 59.35 --dpe C
Options : --prix (prix payé ou demandé, pour l'indicateur « positionnement »),
          --echelle rue|quartier|commune (sinon : choix automatique),
          --dpe A à G (sinon : recherché à l'adresse dans les bases ADEME),
          --surface-min / --surface-max (filtre des ventes comparables).
"""

import argparse
import json
import sys
import urllib.parse
import urllib.request
from pathlib import Path

ICI = Path(__file__).resolve().parent
sys.path.insert(0, str(ICI))
import comparaison  # noqa: E402

sys.stdout.reconfigure(encoding="utf-8")


def _plat(texte):
    import unicodedata
    t = unicodedata.normalize("NFKD", (texte or "").lower())
    t = "".join(c for c in t if not unicodedata.combining(c))
    return " " + " ".join("".join(c if c.isalnum() else " " for c in t).split()) + " "


def _meilleur(resultats, adresse):
    """Le géocodeur classe parfois une ville voisine en tête (« 10 rue Gambetta,
    Lille » → Lillebonne). On préfère le premier résultat dont le code postal, ou
    le nom de la commune en mot entier, figure dans la saisie ; sinon le premier."""
    q = _plat(adresse)
    for f in resultats:
        p = f["properties"]
        if p.get("postcode") and " %s " % p["postcode"] in q:
            return f
    for f in resultats:
        if _plat(f["properties"].get("city")) in q:
            return f
    return resultats[0]


def geocoder(adresse):
    """L'adresse → code commune, coordonnées, nom de la voie (Géoplateforme,
    successeur de l'API Adresse)."""
    url = ("https://data.geopf.fr/geocodage/search?limit=5&q="
           + urllib.parse.quote(adresse))
    with urllib.request.urlopen(url, timeout=20) as r:
        donnees = json.load(r)
    if not donnees.get("features"):
        raise ValueError("Adresse introuvable : %s" % adresse)
    f = _meilleur(donnees["features"], adresse)
    p = f["properties"]
    lon, lat = f["geometry"]["coordinates"]
    return {"label": p.get("label", adresse), "insee": p["citycode"],
            "lat": lat, "lon": lon,
            "voie": p.get("street") or p.get("name", ""),
            "score": p.get("score", 0),
            # Identifiant BAN de l'adresse (pour retrouver son DPE) et département.
            "id": p.get("id", "") if p.get("type") == "housenumber" else "",
            "numero": p.get("housenumber", ""),
            # Outre-mer : département à trois chiffres (974, 976…).
            "departement": (p["citycode"][:3] if p["citycode"].startswith("97")
                            else p.get("depcode") or p["citycode"][:2])}


def euros(x):
    return "—" if x is None else "{:,.0f} €".format(x).replace(",", " ")


def main():
    a = argparse.ArgumentParser(description="Modèle par comparaison (DVF et DPE), en local.")
    a.add_argument("adresse")
    a.add_argument("--type", default="Appartement",
                   help="Appartement, Maison, Immeuble, Local commercial, Terrain")
    a.add_argument("--surface", type=float, default=0)
    a.add_argument("--prix", type=float, default=0)
    a.add_argument("--dpe", default="", help="Classe DPE du bien (A à G) ; sinon recherchée à l'adresse")
    a.add_argument("--echelle", default="", choices=["", "rue", "quartier", "commune"])
    a.add_argument("--surface-min", type=float, default=0)
    a.add_argument("--surface-max", type=float, default=0)
    o = a.parse_args()

    try:
        g = geocoder(o.adresse)
    except ValueError as e:
        sys.exit(str(e))
    print("Adresse retenue : %s (confiance du géocodage %.0f %%)" % (g["label"], g["score"] * 100))
    print("Commune %s · voie « %s » · %.6f, %.6f\n" % (g["insee"], g["voie"], g["lat"], g["lon"]))
    print("Téléchargement des ventes DVF et des DPE de la commune (la première fois seulement)…\n")

    type_local = comparaison.types_choisis(o.type)
    classe = o.dpe.upper() if o.dpe.upper() in comparaison.CLASSES else None
    if classe is None and type_local in comparaison.LOGEMENTS and o.surface:
        import modeles
        trouvee, phrase, _ = modeles.classe_dpe({"dpe": "Automatique"}, g, o.surface)
        classe = trouvee if trouvee in comparaison.CLASSES else None
        print(phrase + "\n")
    r = comparaison.estimer(g["insee"], g["lat"], g["lon"], g["voie"], type_local, o.surface, o.prix,
                            o.echelle, o.surface_min, o.surface_max, classe)

    print("=== RÉSULTAT DU MODÈLE ===")
    print("Millésimes DVF : %s%s" % (", ".join(map(str, r["millesimes"])),
          "  (INCOMPLET : un millésime n'a pas répondu)" if r["incomplet"] else ""))
    print("Ventes disponibles par échelle : rue %(rue)d · quartier %(quartier)d · commune %(commune)d"
          % r["disponibles"])
    print("Classe DPE du bien : %s" % (classe or "inconnue"))
    print("Échelle retenue : %s (%d ventes)" % (r["echelle"], r["n"]))
    print("Prix médian au m² (pondéré par l'âge et le DPE) : %s" % euros(r["median"]))
    print("Fourchette (10e – 90e centile) : %s – %s" % (euros(r["bas"]), euros(r["haut"])))
    if r["proposition"]:
        print("VALEUR PROPOSÉE : %s  (= médiane × %g m²) ; sans tenir compte du DPE : %s"
              % (euros(r["proposition"]), o.surface, euros(r["dpe"]["valeur_sans_dpe"])))
    else:
        print("Valeur proposée : aucune (surface non renseignée)")
    for alerte in r["dpe"]["alertes"]:
        print("! " + alerte)

    print("\n=== INDICATEURS DE RISQUE ===  note globale : %s (%s)" % (r["risques"]["note"], r["risques"]["mot"]))
    for i in r["risques"]["indicateurs"]:
        print("- %-28s %-30s %-7s %s" % (i["nom"], i["valeur"], i["mot"], i["detail"]))

    print("\n=== LES 10 VENTES LES PLUS RÉCENTES DE L'ÉCHANTILLON ===")
    for v in r["ventes"][:10]:
        print("%s  %-5s %-28s %6s m²  %12s  %6s €/m²  à %4s m  DPE %-2s poids %.2f"
              % (v["date"], v["numero"], v["voie"][:28], v["surface"], euros(v["valeur"]), v["prix_m2"],
                 v["d"], v["dpe"] or "?", v["poids"]))

    wb = comparaison.classeur(g["insee"], g["lat"], g["lon"], g["voie"], type_local, g["label"], o.surface,
                              o.echelle, o.surface_min, o.surface_max, classe)
    sortie = ICI / "resultats"
    sortie.mkdir(exist_ok=True)
    fichier = sortie / comparaison.nom_fichier(g["label"], type_local)
    try:
        wb.save(fichier)
    except PermissionError:
        # Le classeur du même nom est ouvert dans Excel, qui le verrouille : on écrit à côté.
        import time
        fichier = fichier.with_name("%s (%s)%s" % (fichier.stem, time.strftime("%Hh%Mm%Ss"), fichier.suffix))
        wb.save(fichier)
        print("\n(Le classeur précédent est ouvert dans Excel : nouveau fichier.)")
    print("\nClasseur Excel (synthèse et ventes des 3 échelles) :\n%s" % fichier)


if __name__ == "__main__":
    main()
