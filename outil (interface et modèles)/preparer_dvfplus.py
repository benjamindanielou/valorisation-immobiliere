"""Prépare l'indice local du modèle B (ventes répétées) pour toute la France. À refaire deux fois par an,
à chaque livraison DVF+ du Cerema (avril et octobre environ).

1. Sur https://cerema.app.box.com/v/dvfplus-opendata, ouvrir le dossier de la dernière livraison, puis le
   dossier « csv », et cliquer sur « Télécharger » : un .zip d'environ 1,6 Go, qui contient un .zip par
   région. L'enregistrer dans le dossier donnees_cerema/ de l'outil.
2. Lancer :   python preparer_dvfplus.py
   Le script sort les .zip régionaux du .zip téléchargé, puis calcule les paires de ventes répétées de
   chaque département. Elles sont gardées dans cache_sources/vr_paires_{département}.json.gz : l'outil n'a
   plus besoin des .zip ensuite, qui peuvent aller à la corbeille.
"""
import json
import os
import re
import shutil
import sys
import time
import zipfile
from concurrent.futures import ProcessPoolExecutor, as_completed
from pathlib import Path

import modeles

SUIVI = modeles.CACHE / "vr_sources.json"


def extraire_regions():
    """Sort les .zip régionaux d'un .zip « dossier csv » téléchargé d'un bloc."""
    for z in sorted(modeles.DVFPLUS_DIR.glob("*.zip")):
        try:
            f = zipfile.ZipFile(z)
        except zipfile.BadZipFile:
            print("Fichier illisible, ignoré :", z.name)
            continue
        with f:
            for n in f.namelist():
                nom = Path(n).name          # le nom seul : aucun chemin venu de l'archive
                if not re.fullmatch(r"DVF_PLUS_[\w\-]+\.zip", nom, re.IGNORECASE):
                    continue
                cible = modeles.DVFPLUS_DIR / nom
                if cible.exists() and cible.stat().st_size == f.getinfo(n).file_size:
                    continue
                with f.open(n) as source, open(cible, "wb") as dest:
                    shutil.copyfileobj(source, dest, 1 << 20)
                print("Extrait :", nom)


def a_traiter(force=False):
    """Les csv à lire : ceux de la livraison la plus récente de chaque région, sauf s'ils ont déjà été traités
    (noté dans cache_sources/vr_sources.json)."""
    deja = json.loads(SUIVI.read_text(encoding="utf-8")) if SUIVI.exists() and not force else {}
    par_region = {}
    for chemin, membre, dep in modeles._fichiers_dvfplus():       # du plus ancien au plus récent
        region = (re.search(r"_R(\d{3})_", chemin.name) or re.search(r"(.*)", chemin.name)).group(1)
        if par_region.get(region, (chemin,))[0] != chemin:
            par_region[region] = (chemin, [])
        par_region.setdefault(region, (chemin, []))[1].append(membre)
    return [(chemin, membre) for chemin, membres in par_region.values() for membre in membres
            if deja.get(chemin.name) != chemin.stat().st_mtime]


def preparer(chemin, membre):
    debut = time.time()
    return chemin, membre, modeles.calculer_paires(chemin, membre), time.time() - debut


if __name__ == "__main__":
    extraire_regions()
    taches = a_traiter(force="--tout" in sys.argv)
    if not taches:
        sys.exit("Rien à faire : aucun nouveau fichier DVF+ dans %s (voir les instructions en haut de ce script ; "
                 "--tout pour tout recalculer)." % modeles.DVFPLUS_DIR)
    print(len(taches), "fichiers csv à lire", flush=True)
    debut = time.time()
    deja = json.loads(SUIVI.read_text(encoding="utf-8")) if SUIVI.exists() else {}
    erreurs = set()
    with ProcessPoolExecutor(max_workers=max(1, (os.cpu_count() or 2) // 2)) as pool:
        for tache in as_completed([pool.submit(preparer, c, m) for c, m in taches]):
            try:
                chemin, membre, deps, duree = tache.result()
                print("%-40s %-28s départements %s (%.0f s)" % (chemin.name, Path(membre).name, " ".join(deps), duree),
                      flush=True)
            except Exception as e:
                print("Erreur :", e, flush=True)
                erreurs.add(str(e))
    if not erreurs:
        deja.update({c.name: c.stat().st_mtime for c, _ in taches})
        SUIVI.write_text(json.dumps(deja, indent=1), encoding="utf-8")
    n = len(list(modeles.CACHE.glob("vr_paires_*.json.gz")))
    print("Terminé en %.0f min : %d départements en cache. Les .zip de donnees_cerema/ peuvent aller à la "
          "corbeille." % ((time.time() - debut) / 60, n))
