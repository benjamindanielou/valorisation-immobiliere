"""Schémas et graphiques du document Word (PNG, 200 dpi), dans figures/.
Les chiffres viennent de exemple.json (extrait de l'outil) et des tests du 27/11/2026.

    python figures.py
"""
import json
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch

ICI = Path(__file__).resolve().parent
SORTIE = ICI / "figures"
SORTIE.mkdir(exist_ok=True)
E = json.load(open(ICI.parent / "scripts des maquettes (pour les reconstruire)" / "exemple.json", encoding="utf-8"))

plt.rcParams.update({"font.family": "Times New Roman", "font.size": 10, "axes.spines.top": False,
                     "axes.spines.right": False, "axes.edgecolor": "#595959", "axes.labelcolor": "#262626",
                     "xtick.color": "#404040", "ytick.color": "#404040"})
NOIR, GRIS_F, GRIS, GRIS_C, BLEU = "#000000", "#404040", "#7F7F7F", "#F2F2F2", "#1F4E79"
eur = lambda v: format(round(v), ",").replace(",", " ") + " €"


def boite(ax, x, y, l, h, titre, texte="", style="clair", taille=10):
    fond, bord, coul = {"clair": ("white", NOIR, NOIR), "gris": (GRIS_C, NOIR, NOIR), "fonce": (GRIS_F, GRIS_F, "white"),
                        "noir": (NOIR, NOIR, "white"), "bleu": (BLEU, BLEU, "white")}[style]
    ax.add_patch(FancyBboxPatch((x, y), l, h, boxstyle="round,pad=0,rounding_size=0.08", fc=fond, ec=bord, lw=1.1))
    if texte:
        ax.text(x + l / 2, y + h * 0.66, titre, ha="center", va="center", color=coul, fontsize=taille, weight="bold")
        ax.text(x + l / 2, y + h * 0.32, texte, ha="center", va="center", color=coul, fontsize=taille - 2,
                linespacing=1.25)
    else:
        ax.text(x + l / 2, y + h / 2, titre, ha="center", va="center", color=coul, fontsize=taille, weight="bold",
                linespacing=1.25)


def fleche(ax, x1, y1, x2, y2):
    ax.annotate("", xy=(x2, y2), xytext=(x1, y1), arrowprops=dict(arrowstyle="-|>", color=NOIR, lw=1.2,
                                                                  shrinkA=0, shrinkB=0, mutation_scale=12))


# Les schémas sont dessinés sur une grille de 10 × h unités, rendus plus petits (K) pour que le texte reste
# lisible une fois l'image mise à la largeur de la page (15,5 cm).
K = 0.8


def toile(l, h):
    fig, ax = plt.subplots(figsize=(l * K, h * K))
    ax.set_xlim(0, l)
    ax.set_ylim(0, h)
    ax.axis("off")
    return fig, ax


def enregistrer(fig, nom):
    fig.savefig(SORTIE / nom, dpi=200, bbox_inches="tight", facecolor="white")
    plt.close(fig)


# ---- Schéma 1 : le modèle existant, en cinq étapes ---------------------------------------------
fig, ax = toile(10, 1.9)
etapes = [("1. Adresse", "type, surface"), ("2. Collecte", "ventes DVF de la\ncommune, 5 ans"),
          ("3. Nettoyage", "lignes regroupées,\nprix aberrants écartés"),
          ("4. Comparaison", "rue (150 m), quartier\n(700 m) ou commune"),
          ("5. Valorisation", "médiane pondérée\nau m² × surface")]
for k, (t, s) in enumerate(etapes):
    boite(ax, 0.1 + k * 2, 0.35, 1.7, 1.2, t, s, "noir" if k == 4 else "clair")
    if k < 4:
        fleche(ax, 1.8 + k * 2, 0.95, 2.1 + k * 2, 0.95)
enregistrer(fig, "s1_modele_comparaison.png")

# ---- Schéma 2 : trois approches pour une même question ---------------------------------------
fig, ax = toile(10, 3.4)
boite(ax, 3.6, 0.15, 2.8, 0.85, "Valeur du bien", "trois estimations confrontées", "noir", 11)
for k, (t, q, d, st) in enumerate([
        ("Modèle existant", "À quel prix se vendent\nles biens voisins ?", "ventes DVF de la rue,\ndu quartier ou de la commune", "clair"),
        ("Modèle A — rendement", "Combien rapporte\nle bien ?", "loyer, charges, taxe foncière,\ntaux du marché local", "fonce"),
        ("Modèle B — prix d'achat", "Combien a-t-il coûté,\nmis à jour ?", "prix payé par le client,\névolution des prix locaux", "fonce")]):
    x = 0.15 + k * 3.35
    boite(ax, x, 1.55, 3.05, 1.7, "", "", st)
    coul = NOIR if st == "clair" else "white"
    ax.text(x + 1.525, 2.98, t, ha="center", va="center", fontsize=10.5, weight="bold", color=coul)
    ax.text(x + 1.525, 2.45, q, ha="center", va="center", fontsize=9.5, style="italic", color=coul, linespacing=1.2)
    ax.text(x + 1.525, 1.88, d, ha="center", va="center", fontsize=8.5, color=coul, linespacing=1.2)
    fleche(ax, x + 1.525, 1.55, 3.6 + 0.9 + k * 0.5 if k < 2 else 5.9, 1.0)
enregistrer(fig, "s2_trois_approches.png")

# ---- Schéma 3 : la chaîne de la donnée des nouveaux modèles ----------------------------------
fig, ax = toile(10, 4.6)
sources = [("Adresse → commune", "Géoplateforme IGN (API)"), ("Ventes DVF", "DGFiP / Etalab (fichier)"),
           ("Loyers de marché", "Carte des loyers ANIL (fichier)"), ("Taxe foncière, OAT", "DGFiP REI · BCE (API)"),
           ("DPE, coût des travaux", "ADEME (API)"), ("Indices de prix", "INSEE (API) · Cerema DVF+")]
for k, (t, s) in enumerate(sources):
    boite(ax, 0.05, 3.85 - k * 0.72, 2.55, 0.6, t, s, "clair", 8.5)
    fleche(ax, 2.6, 4.15 - k * 0.72, 3.25, 2.3 + (2.5 - k) * 0.12)
boite(ax, 0.05, -0.55, 2.55, 0.6, "Collaborateur", "bail, charges, prix d'achat", "gris", 8.5)
fleche(ax, 2.6, -0.25, 3.25, 1.9)
boite(ax, 3.2, 1.3, 2.1, 1.9, "Modèle de données", "collecter,\nmettre en cache,\nmettre à jour", "noir", 10)
for k, (t, s) in enumerate([("Modèle existant", "comparaison"), ("Modèle A", "valeur de rendement"),
                            ("Modèle B", "prix d'achat réactualisé")]):
    boite(ax, 5.9, 3.05 - k * 1.15, 2.0, 0.8, t, s, "fonce")
    fleche(ax, 5.25, 2.25, 5.9, 3.45 - k * 1.15)
    fleche(ax, 7.9, 3.45 - k * 1.15, 8.35, 2.25)
boite(ax, 8.35, 1.6, 1.6, 1.3, "Confrontation", "valeurs, écarts,\nalertes, export", "clair", 9)
ax.set_ylim(-0.7, 4.6)
enregistrer(fig, "s3_chaine_donnees.png")

# ---- Schéma 4 : le calcul du modèle A -------------------------------------------------------
fig, ax = toile(10, 3.3)
boite(ax, 0.1, 1.95, 2.3, 1.1, "Loyer", "du bail, ou loyer de\nmarché (Carte des loyers)", "clair", 9.5)
boite(ax, 3.0, 1.95, 2.6, 1.1, "Revenu net annuel", "loyer − vacance − frais\n− charges − taxe foncière", "clair", 9.5)
boite(ax, 6.2, 1.95, 1.6, 1.1, "÷ Taux", "du marché\nlocal", "fonce", 9.5)
boite(ax, 8.35, 1.95, 1.55, 1.1, "Valeur", "± terrain (maison)\n− travaux F ou G", "noir", 9.5)
fleche(ax, 2.4, 2.5, 3.0, 2.5)
fleche(ax, 5.6, 2.5, 6.2, 2.5)
fleche(ax, 7.8, 2.5, 8.35, 2.5)
boite(ax, 4.6, 0.1, 4.8, 1.15, "Taux du marché local", "revenu net d'un logement type ÷ son prix\n(loyer de marché ANIL et prix médian DVF)", "gris", 9.5)
fleche(ax, 7.0, 1.25, 7.0, 1.95)
enregistrer(fig, "s4_calcul_A.png")

# ---- Schéma 5 : le calcul du modèle B -------------------------------------------------------
fig, ax = toile(10, 3.5)
boite(ax, 0.1, 2.15, 2.0, 1.05, "Prix d'achat", "acte notarié\n(CRM)", "clair", 9.5)
boite(ax, 2.75, 2.15, 2.6, 1.05, "× Évolution des prix", "indice aujourd'hui\n÷ indice à l'achat", "fonce", 9.5)
boite(ax, 6.0, 2.15, 1.8, 1.05, "+ Travaux", "réactualisés\nde la même façon", "clair", 9.5)
boite(ax, 8.4, 2.15, 1.5, 1.05, "Valeur", "et plus-value\nlatente", "noir", 9.5)
fleche(ax, 2.1, 2.67, 2.75, 2.67)
fleche(ax, 5.35, 2.67, 6.0, 2.67)
fleche(ax, 7.8, 2.67, 8.4, 2.67)
boite(ax, 0.6, 0.1, 2.6, 1.15, "Indice INSEE", "Notaires-Insee, zone la plus\nfine publiée : le niveau", "gris", 9)
boite(ax, 4.9, 0.1, 3.6, 1.15, "Écart local", "ventes répétées DVF+ de la zone du bien\n÷ ventes répétées de toute la zone INSEE", "gris", 9)
ax.text(4.05, 0.67, "×", ha="center", va="center", fontsize=18, weight="bold")
fleche(ax, 4.05, 1.25, 4.05, 2.15)
ax.text(4.25, 1.62, "indice local", fontsize=8.5, style="italic", color=GRIS_F)
enregistrer(fig, "s5_calcul_B.png")

# ---- Schéma 6 : une paire de ventes répétées ------------------------------------------------
fig, ax = toile(10, 1.9)
boite(ax, 0.1, 0.35, 2.4, 1.2, "Vente 1 — 2016", "T3, 62 m², parcelle AB 0123\n150 000 €", "clair", 9.5)
boite(ax, 3.4, 0.35, 2.4, 1.2, "Vente 2 — 2023", "même parcelle, même nombre\nde pièces, 61 m² : 186 000 €", "clair", 9.5)
fleche(ax, 2.5, 0.95, 3.4, 0.95)
boite(ax, 6.6, 0.35, 3.3, 1.2, "Une paire = une mesure", "+24 % entre 2016 et 2023\npour un même logement", "noir", 9.5)
fleche(ax, 5.8, 0.95, 6.6, 0.95)
enregistrer(fig, "s6_paire.png")

# ---- Graphique 1 : Juvignac, les trois indices -------------------------------------------------
la = E["local"]["Appartement"]
insee = E["insee"]["appart"]
brut, large = la["trimestriel"], la["large"]
communs = sorted(set(brut) & set(large))
ecart = {k: brut[k] / large[k] for k in communs}
trims = [k for k in sorted(insee) if "2014-Q1" <= k <= "2026-Q3"]
x = [int(k[:4]) + (int(k[-1]) - 0.5) / 4 for k in trims]
# Échelle de l'indice INSEE publié (base 100 en 2015), celle du tableau du modèle B : on y lit directement
# 130,2 et 128,3. Les ventes répétées brutes partent du niveau de l'INSEE au 1er trimestre 2014.
base = insee["2014-Q1"]
s_insee = [insee[k] for k in trims]
e = lambda k: ecart.get(k, ecart[communs[0]] if k < communs[0] else ecart[communs[-1]])
s_cale = [insee[k] * e(k) for k in trims]
xb = [int(k[:4]) + (int(k[-1]) - 0.5) / 4 for k in communs]
s_brut = [base * brut[k] / brut["2014-Q1"] for k in communs]
fig, ax = plt.subplots(figsize=(6.6, 3.2))
ax.plot(xb, s_brut, color=GRIS, lw=1.4, ls="--", label="Ventes répétées brutes, unité urbaine de Montpellier")
ax.plot(x, s_insee, color=NOIR, lw=1.6, label="INSEE « province, banlieues » (appartements)")
ax.plot(x, s_cale, color=BLEU, lw=2.4, label="Indice local retenu : INSEE × écart local")
xa, xv = 2022 + 2.5 / 4, 2026 + 2.5 / 4
for xx, lib in ((xa, "achat\njuillet 2022"), (xv, "valorisation\n(3e trim. 2026)")):
    ax.axvline(xx, color=GRIS, lw=0.8, ls=":")
    ax.text(xx - 0.12, 105, lib, ha="right", va="bottom", fontsize=8.5, color=GRIS_F)
# Les quatre valeurs du tableau du modèle B, lues sur les courbes
for k, xx, decal in (("2022-Q3", xa, ((-6, 10, "right"), (6, -12, "left"))),
                     ("2026-Q3", xv, ((5, 4, "left"), (5, -4, "left")))):
    for (val, coul), (dx, dy, ha) in zip(((insee[k], NOIR), (insee[k] * e(k), BLEU)), decal):
        ax.plot(xx, val, "o", color=coul, ms=4, zorder=5)
        ax.annotate(("%.1f" % val).replace(".", ","), (xx, val), textcoords="offset points",
                    xytext=(dx, dy), ha=ha, va="center", fontsize=8.5, color=coul, weight="bold",
                    bbox=dict(fc="white", ec="none", pad=0.6), zorder=6)
ax.set_ylabel("Indice INSEE publié (base 100 en 2015)")
ax.set_xlim(2014, 2027)
ax.grid(axis="y", color="#E0E0E0", lw=0.6)
ax.legend(frameon=False, fontsize=8.5, loc="upper left")
enregistrer(fig, "g1_indices_juvignac.png")

# ---- Graphique 2 : le biais des ventes répétées ----------------------------------------------
zones = [("Paris\nappart.", 25.5, 18.5), ("Hauts-\nde-Seine\nappart.", 20.8, 12.9), ("Agglo.\nLyon\nappart.", 36.9, 32.2),
         ("Agglo.\nMarseille\nappart.", 34.7, 28.3), ("Agglo.\nLille\nmaisons", 43.2, 25.2),
         ("Auvergne-\nRhône-Alpes\nmaisons", 49.0, 30.0), ("PACA\nmaisons", 48.9, 26.7),
         ("Hauts-de-\nFrance\nmaisons", 39.4, 17.4), ("Province\nmaisons", 48.9, 28.4)]
fig, ax = plt.subplots(figsize=(7.0, 3.2))
pos = range(len(zones))
ax.bar([p - 0.19 for p in pos], [z[1] for z in zones], 0.38, color=GRIS, label="Ventes répétées brutes (DVF+)")
ax.bar([p + 0.19 for p in pos], [z[2] for z in zones], 0.38, color=NOIR, label="Indice INSEE de la même zone")
for p, z in zip(pos, zones):
    ax.text(p - 0.19, z[1] + 0.8, "+%.0f" % z[1], ha="center", fontsize=8, color=GRIS_F)
    ax.text(p + 0.19, z[2] + 0.8, "+%.0f" % z[2], ha="center", fontsize=8)
ax.set_xticks(list(pos))
ax.set_xticklabels([z[0] for z in zones], fontsize=8)
ax.set_ylabel("Hausse des prix 2014-2025 (%)")
ax.set_ylim(0, 56)
ax.legend(frameon=False, fontsize=8.5, loc="upper left")
enregistrer(fig, "g2_biais.png")

# ---- Graphique 3 : la confrontation sur Juvignac ---------------------------------------------
valeurs = [("Modèle existant\n(ventes de la rue)", E["comparaison"]["valeur"], GRIS),
           ("Modèle existant\ncorrigé du DPE", 171777, GRIS),
           ("Modèle A\nvaleur de rendement", E["outil"]["a"], GRIS_F),
           ("Modèle B\nprix d'achat réactualisé", E["outil"]["b"], BLEU)]
fig, ax = plt.subplots(figsize=(6.6, 3.0))
for k, (lib, v, c) in enumerate(valeurs):
    ax.barh(k, v, color=c, height=0.58)
    ax.text(v - 1500, k, eur(v), va="center", ha="right", fontsize=9.5, weight="bold", color="white")
ax.axvline(175000, color=NOIR, lw=1, ls="--", zorder=0)
ax.text(176000, -0.62, "prix affiché : 175 000 €\n(honoraires inclus)", ha="left", va="bottom", fontsize=8.5)
ax.set_yticks(range(len(valeurs)))
ax.set_yticklabels([v[0] for v in valeurs], fontsize=9)
ax.invert_yaxis()
ax.set_xlim(100000, 200000)
ax.xaxis.set_major_formatter(matplotlib.ticker.FuncFormatter(lambda v, _: format(int(v), ",").replace(",", " ")))
ax.set_xlabel("Valeur estimée (€)")
ax.set_ylim(len(valeurs) - 0.45, -0.95)
enregistrer(fig, "g3_confrontation.png")
print("ok", sorted(p.name for p in SORTIE.glob("*.png")))
