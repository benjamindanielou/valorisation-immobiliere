"""Une interface web locale pour comparer trois modèles de valorisation.

- le modèle par comparaison (ventes voisines DVF, pondérées par l'âge et l'étiquette DPE),
  calcul de `comparaison.py` ;
- le modèle A, valeur de rendement, et le modèle B, prix d'achat réactualisé,
  calculs de `modeles.py` (les mêmes que dans les deux maquettes Excel).

On saisit le bien une fois ; la page affiche les trois valeurs côte à côte, puis
le détail de chaque modèle. Elle ne tourne que sur l'ordinateur (http://127.0.0.1:8765).

Lancement :  python interface.py   (ou double-clic sur « Lancer l'interface.bat »)
"""

import io
import json
import sys
import urllib.parse
import webbrowser
from datetime import date
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

import comparaison
import lancer  # le géocodeur
import modeles

PORT = 8765


def _lire(query):
    q = urllib.parse.parse_qs(query, keep_blank_values=True)   # une case vidée doit rester visible

    def texte(k):
        return (q.get(k) or [""])[0].strip()

    def nombre(k, defaut=0.0):
        t = texte(k).replace(",", ".").replace(" ", "")
        try:
            return float(t) if t else defaut
        except ValueError:
            return defaut

    def parametre(k, defaut):
        """Un paramètre réglable : sa valeur par défaut s'il est absent de la requête, mais 0 si sa case a été
        vidée (vider la case des frais veut dire « pas de frais », pas « frais par défaut »)."""
        return nombre(k, 0.0) if k in q else defaut

    def jour(k):
        try:
            return date.fromisoformat(texte(k))
        except ValueError:
            return None

    return {
        "adresse": texte("adresse"),
        "type": texte("type") or "Appartement",
        "type_local": comparaison.types_choisis(texte("type")),
        "surface": nombre("surface"),
        "pieces": int(nombre("pieces")),
        # modèle par comparaison
        "prix": nombre("prix"),
        "echelle": texte("echelle") if texte("echelle") in comparaison.ECHELLES else "",
        "surface_min": nombre("surface_min"),
        "surface_max": nombre("surface_max"),
        # modèle A
        "loue": texte("loue") or "Non",
        "loyer_bail": nombre("loyer_bail"),
        "dpe": texte("dpe") or "Automatique",
        "charges_copro": nombre("charges_copro", None),
        "taxe_fonciere": nombre("taxe_fonciere"),
        "terrain": nombre("terrain"),             # surface du terrain d'une maison (m²), 0 : non prise en compte
        "vacance_mois": parametre("vacance_mois", 1),
        "frais_gestion": parametre("frais_gestion", 7) / 100,
        "frais_autres": parametre("frais_autres", 3) / 100,
        "cout_renov": nombre("cout_renov", 0),   # 0 : médiane des audits ADEME du département
        "prime": parametre("prime", 2) / 100,
        "taux_saisi": nombre("taux_saisi") / 100,
        "seuil_loyer": nombre("seuil_loyer", 50) / 100,
        "duree_surplus": nombre("duree_surplus", 3),
        # modèle B
        "prix_achat": nombre("prix_achat"),
        "date_achat": jour("date_achat"),
        "mode": texte("mode") or "Achat classique",
        "travaux": nombre("travaux"),
        "date_travaux": jour("date_travaux"),
        "indice": texte("indice") if texte("indice") in modeles.INDICES else "local",
        "date_valo": jour("date_valo") or date.today(),
    }


def classe_du_bien(p, g):
    """La classe DPE du bien (saisie, ou retrouvée à l'adresse dans les bases ADEME) et sa source."""
    if p["type"] not in comparaison.LOGEMENTS or p["surface"] <= 0:
        return None, ""
    try:
        classe, phrase, _ = modeles.classe_dpe(p, g, p["surface"])
    except Exception as e:
        return None, "DPE du bien introuvable : %s" % e
    return (classe if classe in comparaison.CLASSES else None), phrase


def estimer_comparaison(p):
    g = lancer.geocoder(p["adresse"])
    classe, phrase = classe_du_bien(p, g)
    r = comparaison.estimer(
        g["insee"], g["lat"], g["lon"], g["voie"], type_local=p["type_local"],
        surface=p["surface"], prix=p["prix"], echelle=p["echelle"],
        surface_min=p["surface_min"], surface_max=p["surface_max"], classe_dpe=classe)
    r["adresse"] = g
    if phrase:
        r["dpe"]["sources"] = [phrase]
        r["dpe"]["lignes"][0] = (r["dpe"]["lignes"][0][0], r["dpe"]["lignes"][0][1], "txt", phrase)
    r["etiquettes"] = [modeles.etiquette("Géoplateforme IGN", "geo"), modeles.etiquette("DVF géolocalisé", "dvf"),
                       modeles.etiquette("DPE ADEME", "dpe")]
    return r


def estimer_modeles(p):
    g = lancer.geocoder(p["adresse"])
    resultat = {}
    for nom, calcul in (("a", lambda: modeles.modele_a(comparaison, p, g)),
                        ("b", lambda: modeles.modele_b(p, g, comparaison))):
        try:
            resultat[nom] = calcul()
        except Exception as e:  # une source qui ne répond pas ne doit pas tout bloquer
            resultat[nom] = {"applicable": False, "message": "Erreur : %s" % e}
    return resultat


class Page(BaseHTTPRequestHandler):
    def _envoyer(self, code, corps, type_mime, en_tetes=None):
        self.send_response(code)
        self.send_header("Content-Type", type_mime)
        for k, v in (en_tetes or {}).items():
            self.send_header(k, v)
        self.end_headers()
        self.wfile.write(corps)

    def _json(self, code, objet):
        self._envoyer(code, json.dumps(objet, ensure_ascii=False, default=str).encode("utf-8"),
                      "application/json; charset=utf-8")

    def do_GET(self):
        chemin, _, query = self.path.partition("?")
        try:
            if chemin == "/":
                self._envoyer(200, PAGE.read_bytes(), "text/html; charset=utf-8")
            elif chemin == "/estimer":
                self._json(200, estimer_comparaison(_lire(query)))
            elif chemin == "/modeles":
                self._json(200, estimer_modeles(_lire(query)))
            elif chemin == "/excel":
                p = _lire(query)
                g = lancer.geocoder(p["adresse"])
                classe, _ = classe_du_bien(p, g)
                classeur = comparaison.classeur(
                    g["insee"], g["lat"], g["lon"], g["voie"], type_local=p["type_local"],
                    adresse=g["label"], surface=p["surface"], echelle=p["echelle"],
                    surface_min=p["surface_min"], surface_max=p["surface_max"], classe_dpe=classe)
                tampon = io.BytesIO()
                classeur.save(tampon)
                nom = comparaison.nom_fichier(g["label"], p["type_local"])
                self._envoyer(
                    200, tampon.getvalue(),
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    {"Content-Disposition": comparaison.en_tete_fichier(nom)})
            else:
                self._envoyer(404, b"introuvable", "text/plain")
        except ValueError as e:
            self._json(400, {"erreur": str(e)})
        except Exception as e:  # une panne réseau ne doit pas tuer le serveur
            self._json(500, {"erreur": "Erreur : %s" % e})

    def log_message(self, *args):
        pass


# La page (HTML, style et script) est dans page.html, relue à chaque affichage.
PAGE = Path(__file__).with_name("page.html")


def main():
    serveur = ThreadingHTTPServer(("127.0.0.1", PORT), Page)
    adresse = "http://127.0.0.1:%d" % PORT
    print("Interface des trois modèles ouverte sur %s" % adresse)
    print("Laissez cette fenêtre ouverte ; Ctrl+C pour arrêter.")
    if "--sans-navigateur" not in sys.argv:
        webbrowser.open(adresse)
    try:
        serveur.serve_forever()
    except KeyboardInterrupt:
        pass


if __name__ == "__main__":
    main()
