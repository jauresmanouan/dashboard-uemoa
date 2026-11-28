"""Tableau de bord statique : émigration sénégalaise vers l'Afrique (RGPH-5, 2023).

Entrées  : data/instruction.xlsx  tableau ANSD, émigrants par pays de destination et niveau d'instruction
           data/Pays_Monde.shp    fond de carte mondial (frontières antérieures à 2011)
Sorties  : dashboard.png et dashboard.pdf, format A3 paysage
Lancer   : python3 dashboard.py

Le module sert aussi de bibliothèque à donnees_web.py, qui réutilise le chargement des données,
les fonctions de calcul et les tables de correspondance (ISO, COURT, SEUIL, NIV).
"""
import re
import matplotlib; matplotlib.use("Agg")          # rendu sans fenêtre : fichiers seulement
import matplotlib.pyplot as plt
from matplotlib.patches import FancyArrowPatch, Patch, FancyBboxPatch
import geopandas as gpd
import openpyxl
from shapely.geometry import Point


# =============================================================================================
# 1. DONNÉES
# =============================================================================================

# Niveaux d'instruction, dans l'ordre des colonnes du tableau ANSD, et leurs libellés affichés.
NIV = ["Aucun", "Elementaire", "Moyen", "Secondaire", "Supérieur", "NSP"]
LIB = dict(zip(NIV, ["Aucun", "Élémentaire", "Moyen", "Secondaire", "Supérieur", "Non déclaré"]))

# Pays africains : libellé ANSD -> code GMI_CNTRY du fond de carte.
# Sert à la fois à repérer les destinations africaines et à les retrouver sur la carte.
ISO = {"Afrique du Sud": "ZAF", "Algérie": "DZA", "Angola": "AGO", "Bénin": "BEN", "Botswana": "BWA",
    "Burkina Faso": "BFA", "Burundi": "BDI", "Cameroun": "CMR", "Cap-Vert": "CPV", "Centrafrique": "CAF",
    "Comores": "COM", "Congo": "COG", "Côte d'Ivoire": "CIV", "Djibouti": "DJI", "Egypte": "EGY",
    "Erythrée": "ERI", "Ethiopie": "ETH", "Gabon": "GAB", "Gambie": "GMB", "Ghana": "GHA", "Guinée": "GIN",
    "Guinée équatoriale": "GNQ", "Guinée-Bissau": "GNB", "Ile Maurice": "MUS", "Kenya": "KEN",
    "La Namibie": "NAM", "Lesotho": "LSO", "Libéria": "LBR", "Libye": "LBY", "Madagascar": "MDG",
    "Malawi": "MWI", "Mali": "MLI", "Maroc": "MAR", "Mauritanie": "MRT", "Mayotte": "MYT",
    "Mozambique": "MOZ", "Niger": "NER", "Nigeria": "NGA", "Ouganda": "UGA",
    "République démocratique du Congo": "ZAR", "Réunion": "REU", "Rwanda": "RWA",
    "Sao Tomé et Principe": "STP", "Sierra Leone": "SLE", "Somalie": "SOM", "Soudan": "SDN",
    "Swaziland": "SWZ", "Tanzanie": "TZA", "Tchad": "TCD", "Togo": "TGO", "Tunisie": "TUN",
    "Zambie": "ZMB", "Zimbabwe": "ZWE"}

# Libellés raccourcis ou corrigés pour l'affichage.
COURT = {"République démocratique du Congo": "RD Congo", "U S A": "États-Unis", "Egypte": "Égypte"}

# Effectif pondéré minimal pour publier le profil d'un pays : en dessous, le pays est grisé.
SEUIL = 30


def charger(src="data/instruction.xlsx"):
    """Lit le tableau ANSD.

    Structure attendue : feuille « Feuil1 », données à partir de la ligne 4,
    colonne B = pays, colonnes C à H = effectifs pondérés des six niveaux de NIV.
    Renvoie {pays: {niveau: effectif pondéré}}, y compris la ligne « Total ».
    """
    ws = openpyxl.load_workbook(src, data_only=True)["Feuil1"]
    out = {}
    for r in ws.iter_rows(min_row=4, values_only=True):
        if not r[1]:
            continue                                            # ligne vide
        p = re.sub(r"^\d+,\d+\s+", "", str(r[1])).strip()      # retire le code numérique placé avant le nom
        prev = out.get(p, dict.fromkeys(NIV, 0.0))              # un pays présent deux fois : on additionne
        out[p] = {k: prev[k] + float(v or 0) for k, v in zip(NIV, r[2:8])}
    return out


def tot(v):
    """Effectif total d'un pays (somme des six niveaux)."""
    return sum(v.values())


def somme(d, ps):
    """Effectifs par niveau cumulés sur la liste de pays ps."""
    return {k: sum(d[p][k] for p in ps) for k in NIV}


def parts(v):
    """Répartition en % par niveau d'instruction (somme = 100)."""
    return {k: 100 * v[k] / tot(v) for k in NIV}


def fr(x, n=0):
    """Nombre au format français : n décimales, virgule décimale."""
    return f"{x:.{n}f}".replace(".", ",")


# =============================================================================================
# 2. CHARTE GRAPHIQUE
#    Sarcelle pour l'instruction (du clair au foncé = du moins au plus instruit),
#    baie pour « sans instruction », bleu nuit pour les flux. Reprise à l'identique dans modele.html.
# =============================================================================================

FOND, CARTE, BORD = "#F4F2ED", "#FFFFFF", "#E3DFD6"        # fond de page, fond et bord des panneaux
ENCRE, GRIS_T = "#1B1F24", "#5F676D"                          # texte principal, texte secondaire
FLUX, BAIE, SARC = "#1D3557", "#A23B5A", "#0F5257"            # flux, « sans instruction », supérieur
PISTE = "#ECE8E1"                                             # fond des jauges KPI

COUL = {"Aucun": BAIE, "Elementaire": "#CFE8E4", "Moyen": "#8CC7BF",
        "Secondaire": "#3E9A93", "Supérieur": SARC, "NSP": "#D6D3CE"}
HORS, TOUTES = "#C5D0CE", "#8FA9A6"                           # pays hors Afrique, « toutes destinations »
NEUTRE, SENEGAL = "#E9E6E0", "#2B2F33"                        # pays sans données, Sénégal

# Carte choroplèthe : part des émigrants partis sans instruction, en quatre classes.
TEINTES = ["#F6DDE3", "#E3A3B5", "#C4627F", "#8C2848"]
BINS = [(0, 35, "< 35 %"), (35, 50, "35-50 %"), (50, 60, "50-60 %"), (60, 101, "≥ 60 %")]


def cadre(fig, rect):
    """Dessine un fond blanc à coins arrondis dans la figure (coordonnées 0-1 de la figure)."""
    x, y, w, h = rect
    fig.patches.append(FancyBboxPatch((x, y), w, h, boxstyle="round,pad=0,rounding_size=0.008",
                       transform=fig.transFigure, fc=CARTE, ec=BORD, lw=0.8, zorder=-2))


def panneau(fig, rect, titre, sous=None, gauche=0.02, bas=0.03):
    """Panneau avec titre et sous-titre facultatif.

    rect          (x, y, largeur, hauteur) en fraction de la figure
    gauche, bas   marges intérieures réservées aux libellés d'axes
    Renvoie l'axe matplotlib dans lequel dessiner le graphique.
    """
    x, y, w, h = rect
    cadre(fig, rect)
    fig.text(x + 0.012, y + h - 0.022, titre, fontsize=11.5, fontweight="bold", color=ENCRE, va="top")
    if sous:
        fig.text(x + 0.012, y + h - 0.047, sous, fontsize=8.6, color=GRIS_T, va="top")
    return fig.add_axes([x + gauche, y + bas, w - gauche - 0.015, h - bas - (0.07 if sous else 0.04)])


def epure(ax):
    """Style d'axe minimal : seule la ligne de base reste, sans graduations."""
    for s in ("top", "right", "left"):
        ax.spines[s].set_visible(False)
    ax.spines["bottom"].set_color("#BDBDBD")
    ax.tick_params(length=0, colors=ENCRE, labelsize=8.5)
    ax.set_facecolor(CARTE)


# =============================================================================================
# 3. PANNEAUX
# =============================================================================================

def kpi(fig, rect, theme, valeur, libelle, couleur, jauge=None):
    """Carte d'indicateur clé.

    Disposition : intitulé court en capitales en haut, grand chiffre à gauche et phrase
    explicative à droite, puis une jauge qui montre la proportion (jauge = valeur en %, ou None).
    """
    x, y, w, h = rect
    cadre(fig, rect)
    fig.text(x + 0.014, y + h - 0.018, theme.upper(), fontsize=7.6, fontweight="bold",
             color=couleur, va="top")
    fig.text(x + 0.014, y + h * 0.47, valeur, fontsize=26, fontweight="bold", color=ENCRE, va="center")
    fig.text(x + 0.088, y + h * 0.47, libelle, fontsize=8.8, color=GRIS_T, va="center", linespacing=1.3)
    if jauge is not None:
        x0, larg, yb, hb = x + 0.014, w - 0.028, y + 0.014, 0.006
        for l, c in ((larg, PISTE), (larg * jauge / 100, couleur)):      # piste puis remplissage
            fig.patches.append(FancyBboxPatch((x0, yb), l, hb, boxstyle="round,pad=0,rounding_size=0.003",
                               transform=fig.transFigure, fc=c, ec="none", zorder=-1))


def carte(ax, d, af, TA):
    """Carte des flux Dakar -> pays africains.

    Couleur des pays : part des émigrants partis sans instruction (classes BINS).
    Épaisseur des flèches : poids du pays dans l'émigration vers l'Afrique (au moins 0,5 %).
    d = données, af = pays africains avec émigrants, TA = effectif total vers l'Afrique.
    """
    # Le .prj du shapefile annonce UTM 30N alors que les coordonnées sont en degrés : on impose WGS84.
    monde = gpd.read_file("data/Pays_Monde.shp").set_crs(4326, allow_override=True)
    crs = "ESRI:102022"                                      # Albers Afrique : surfaces respectées
    afr = monde[monde.GMI_CNTRY.isin(set(ISO.values()) | {"SEN", "ESH"})].to_crs(crs)
    inv = {v: k for k, v in ISO.items()}                     # code carte -> libellé ANSD

    def teinte(iso):
        """Couleur d'un pays : Sénégal foncé, classe « sans instruction » si effectif suffisant, neutre sinon."""
        if iso == "SEN":
            return SENEGAL
        p = inv.get(iso)
        if p and tot(d[p]) >= SEUIL:
            a = parts(d[p])["Aucun"]
            return TEINTES[next(i for i, (lo, hi, _) in enumerate(BINS) if lo <= a < hi)]
        return NEUTRE

    afr.plot(ax=ax, color=afr.GMI_CNTRY.map(teinte), edgecolor="white", linewidth=0.4)
    dk = gpd.GeoSeries([Point(-17.45, 14.69)], crs=4326).to_crs(crs)[0]          # Dakar

    # Flux triés du plus fin au plus épais : les gros passent au-dessus.
    flux = sorted([(p, 100 * tot(d[p]) / TA) for p in af if 100 * tot(d[p]) / TA >= 0.5], key=lambda x: x[1])
    decal = {"Guinée": (-6, -10, "right"), "Gabon": (-4, -8, "right")}           # étiquettes mises à gauche
    for p, w in flux:
        g = afr[afr.GMI_CNTRY == ISO[p]].geometry.iloc[0]
        # Point d'arrivée : dans la plus grande partie du pays, et forcément à l'intérieur.
        c = (max(g.geoms, key=lambda x: x.area) if g.geom_type == "MultiPolygon" else g).representative_point()
        # Arc courbé vers le haut pour les pays au nord de Dakar, vers le bas pour ceux au sud.
        ax.add_patch(FancyArrowPatch((dk.x, dk.y), (c.x, c.y),
            connectionstyle=f"arc3,rad={-0.18 if c.y > dk.y else 0.18}",
            arrowstyle=f"-|>,head_length={2 + w * .25:.1f},head_width={1.2 + w * .15:.1f}",
            lw=0.5 + w * 0.42, color=FLUX, alpha=0.85, zorder=4, shrinkA=2, shrinkB=1))
        if w >= 2:                                           # étiquette seulement pour les flux notables
            dx, dy, ha = decal.get(p, (4, -2, "left"))
            ax.annotate(f"{COURT.get(p, p)}  {fr(w)} %", (c.x, c.y), xytext=(dx, dy), textcoords="offset points",
                        fontsize=8, fontweight="bold", ha=ha, va="top", zorder=6,
                        bbox=dict(boxstyle="round,pad=0.2", fc="white", ec="none", alpha=0.85))
    ax.plot(dk.x, dk.y, "o", ms=5, color="white", mec=ENCRE, mew=1.2, zorder=7)
    ax.annotate("Dakar", (dk.x, dk.y), xytext=(-6, 4), textcoords="offset points", ha="right",
                fontsize=8.5, fontweight="bold", zorder=7)

    leg = [Patch(fc=c, label=l) for c, (_, _, l) in zip(TEINTES, BINS)] + \
          [Patch(fc=NEUTRE, label="effectif faible ou nul")]
    ax.legend(handles=leg, title="Part des émigrants\nsans instruction", loc="lower left", frameon=False,
              fontsize=8, title_fontsize=8.5, alignment="left", bbox_to_anchor=(0.0, 0.05))
    # Cadrage : sans la Réunion, avec une marge à l'ouest pour Dakar et la légende.
    x0, y0, x1, y1 = afr[afr.GMI_CNTRY != "REU"].total_bounds
    ax.set_xlim(x0 - 9e5, x1 - 3e5); ax.set_ylim(y0, y1 + 1e5); ax.set_axis_off()


def top_monde(ax, d, n=10):
    """Barres horizontales : les n premières destinations, tous continents, en % des émigrants.
    Les pays africains ressortent en baie, les autres en gris."""
    pays = [p for p in d if p not in ("Total", "NSP", "Autre à préciser")]
    top = sorted(pays, key=lambda p: tot(d[p]), reverse=True)[:n][::-1]        # le plus grand en haut
    T = tot(d["Total"])
    v = [100 * tot(d[p]) / T for p in top]
    ax.barh([COURT.get(p, p) for p in top], v, height=0.68,
            color=[BAIE if p in ISO else HORS for p in top])
    for i, x in enumerate(v):
        ax.text(x + 0.4, i, f"{fr(x, 1)} %", va="center", fontsize=8.3, color=ENCRE)
    ax.set_xlim(0, max(v) * 1.2); ax.set_xticks([]); epure(ax); ax.spines["bottom"].set_visible(False)
    ax.legend(handles=[Patch(fc=BAIE, label="Afrique"), Patch(fc=HORS, label="Hors Afrique")],
              loc="lower right", frameon=False, fontsize=8)


def comparaison(ax, d, af):
    """Haltères : part de chaque niveau parmi les départs vers l'Afrique et vers toutes destinations.
    L'écart en points est affiché à droite, en baie quand l'Afrique est au-dessus."""
    A, M = parts(somme(d, af)), parts(d["Total"])
    niv = NIV[:5][::-1]                                      # « Non déclaré » exclu ; « Aucun » en haut
    for i, k in enumerate(niv):
        ax.plot([M[k], A[k]], [i, i], color="#D5D2CC", lw=3, zorder=1, solid_capstyle="round")
        ax.scatter(M[k], i, s=70, color=TOUTES, zorder=2)
        ax.scatter(A[k], i, s=70, color=BAIE, zorder=3)
        ecart = A[k] - M[k]
        ax.text(max(A[k], M[k]) + 2, i, f"{'+' if ecart > 0 else ''}{fr(ecart, 1)} pt", va="center",
                fontsize=8, color=BAIE if ecart > 0 else GRIS_T)
    ax.set_yticks(range(len(niv)), [LIB[k] for k in niv]); ax.set_xlim(0, 60)
    ax.set_xticks([0, 20, 40, 60], ["0 %", "20 %", "40 %", "60 %"])
    ax.xaxis.grid(True, color="#EFEFEF"); ax.set_axisbelow(True); epure(ax)
    ax.scatter([], [], color=BAIE, label="Afrique"); ax.scatter([], [], color=TOUTES, label="Toutes destinations")
    ax.legend(loc="upper center", frameon=False, fontsize=8, ncol=2, bbox_to_anchor=(0.45, -0.07))


def profils(ax, d, af, TA, n=8):
    """Barres empilées à 100 % : niveau d'instruction des n premières destinations africaines,
    triées de la plus à la moins « sans instruction ». Le poids du pays est affiché à droite."""
    top = sorted(af, key=lambda p: tot(d[p]), reverse=True)[:n]
    top = sorted(top, key=lambda p: parts(d[p])["Aucun"])                       # « Aucun » le plus fort en haut
    g = [0.0] * len(top)                                     # bord gauche courant de chaque barre
    for k in NIV:
        w = [parts(d[p])[k] for p in top]
        ax.barh([COURT.get(p, p) for p in top], w, left=g, color=COUL[k], edgecolor="white", lw=0.8,
                height=0.72, label=LIB[k])
        g = [a + b for a, b in zip(g, w)]
    for i, p in enumerate(top):
        ax.text(parts(d[p])["Aucun"] - 1.5, i, fr(parts(d[p])["Aucun"]), ha="right", va="center",
                color="white", fontsize=8, fontweight="bold")
        ax.text(101.5, i, f"{fr(100 * tot(d[p]) / TA)} %", va="center", fontsize=8, color=GRIS_T)
    ax.text(101.5, len(top) - 0.35, "poids", fontsize=7.5, color=GRIS_T, va="bottom")
    ax.set_xlim(0, 100); ax.set_xticks([0, 25, 50, 75, 100], ["0", "25", "50", "75", "100 %"]); epure(ax)
    ax.legend(loc="upper center", bbox_to_anchor=(0.45, -0.07), ncol=3, frameon=False, fontsize=7.8,
              handlelength=1, columnspacing=0.9)


def gaufre(ax, d, af):
    """Gaufre de 100 carrés : sur 100 émigrants partis en Afrique, combien par niveau d'instruction."""
    P = parts(somme(d, af))
    nb = {k: round(P[k]) for k in NIV}
    nb[max(nb, key=nb.get)] += 100 - sum(nb.values())       # l'écart d'arrondi va au niveau le plus nombreux
    cases = [k for k in NIV for _ in range(nb[k])]
    for i, k in enumerate(cases):                            # remplissage ligne par ligne, du haut à gauche
        ax.add_patch(plt.Rectangle((i % 10, 9 - i // 10), 0.86, 0.86, color=COUL[k], lw=0))
    ax.set_ylim(-0.2, 10); ax.set_aspect("equal"); ax.set_axis_off()
    texte = {"NSP": GRIS_T, "Elementaire": "#5F9F97"}       # teintes trop pâles remplacées pour le texte
    for j, k in enumerate(NIV):
        ax.text(10.6, 9.4 - j * 1.55, f"{nb[k]}", fontsize=13, fontweight="bold", color=texte.get(k, COUL[k]), va="center")
        ax.text(12.3, 9.4 - j * 1.55, LIB[k].lower(), fontsize=8.6, color=ENCRE, va="center")
    ax.set_xlim(-0.2, 17)                                    # place pour la légende à droite


# =============================================================================================
# 4. ASSEMBLAGE
# =============================================================================================

def main():
    """Calcule les indicateurs, place les panneaux sur une page A3 et écrit le PNG et le PDF.
    Renvoie les quatre indicateurs clés pour le contrôle final."""
    plt.rcParams.update({"font.family": "Helvetica", "text.color": ENCRE})
    d = charger()
    af = [p for p in ISO if p in d and tot(d[p]) > 0]       # destinations africaines effectives
    A = somme(d, af); TA = tot(A); T = tot(d["Total"])
    k_af = 100 * TA / T                                      # part des émigrants partis en Afrique
    k_aucun = parts(A)["Aucun"]                              # part sans instruction parmi eux
    k_mm = 100 * (tot(d["Maroc"]) + tot(d["Mauritanie"])) / TA
    k_sup = 100 * d["Maroc"]["Supérieur"] / A["Supérieur"]   # part des diplômés du supérieur au Maroc

    fig = plt.figure(figsize=(16.5, 11.7), dpi=170, facecolor=FOND)   # A3 paysage
    fig.text(0.025, 0.968, "Émigration sénégalaise vers l'Afrique", fontsize=24, fontweight="bold")
    fig.text(0.025, 0.938, "Où partent les émigrants et avec quel niveau d'instruction  ·  "
             "RGPH-5 (2023), émigrants déclarés par les ménages", fontsize=11, color=GRIS_T)

    # Rangée des quatre indicateurs.
    W, y, h, gap = 0.2313, 0.815, 0.095, 0.0083
    for i, (theme, v, l, c, j) in enumerate([
            ("Destination", f"{fr(k_af)} %", "des émigrants sénégalais\nvivent dans un autre\npays africain", FLUX, k_af),
            ("Sans instruction", f"{fr(k_aucun)} %", f"partent vers l'Afrique sans\ninstruction (contre {fr(parts(d['Total'])['Aucun'])} %\ntoutes destinations)", BAIE, k_aucun),
            ("Concentration", f"{fr(k_mm)} %", "des départs vers l'Afrique\nvont au Maroc ou\nen Mauritanie", FLUX, k_mm),
            ("Diplômés", f"{fr(k_sup)} %", "des diplômés du supérieur\npartis en Afrique sont\nau Maroc", SARC, k_sup)]):
        kpi(fig, (0.025 + i * (W + gap), y, W, h), theme, v, l, c, j)

    # Grille des panneaux : carte à gauche, quatre graphiques à droite.
    carte(panneau(fig, (0.025, 0.035, 0.46, 0.765), "Les flux de Dakar vers le continent",
                  "Épaisseur : poids dans l'émigration vers l'Afrique · couleur : part partie sans instruction"), d, af, TA)
    top_monde(panneau(fig, (0.495, 0.425, 0.235, 0.375), "Dix premières destinations",
                      "Part de l'ensemble des émigrants", gauche=0.07), d)
    comparaison(panneau(fig, (0.74, 0.425, 0.235, 0.375), "L'Afrique attire les moins instruits",
                        "Part de chaque niveau d'instruction", gauche=0.065, bas=0.055), d, af)
    profils(panneau(fig, (0.495, 0.035, 0.27, 0.38), "Deux profils selon la destination",
                    "Niveau d'instruction, huit premières destinations africaines", gauche=0.075, bas=0.07), d, af, TA)
    gaufre(panneau(fig, (0.775, 0.035, 0.2, 0.38), "Sur 100 partis en Afrique",
                   "Niveau d'instruction au départ"), d, af)
    fig.text(0.975, 0.012, "Source : ANSD, RGPH-5 2023 · traitement : tableau de bord ATELIER OUAGA",
             fontsize=7.5, color=GRIS_T, ha="right")

    for ext in ("png", "pdf"):
        fig.savefig(f"dashboard.{ext}", facecolor=FOND)
    return k_af, k_aucun, k_mm, k_sup


if __name__ == "__main__":
    vals = main()
    # Contrôle : mêmes chiffres que la note de politique SN01 (34 %, 47 %, 45 %, 62 %).
    assert [round(v) for v in vals] == [34, 47, 45, 62], vals
    print("dashboard.png et dashboard.pdf écrits :", [round(v, 1) for v in vals])
