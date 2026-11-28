"""Version web du tableau de bord : émigration sénégalaise vers l'Afrique (RGPH-5, 2023).

Entrées  : data/data_valide.xlsx, chiffres validés :
             feuille « Destination »     effectif et % par pays africain, total Afrique, total tous pays
             feuille « Niv_Inst_GRAPH »  répartition (%) par niveau d'instruction de chaque pays
           data/Pays_Monde.shp, fond de carte
           modele.html, la page web avec le marqueur à remplacer par les données
Sortie   : dashboard.html, page autonome (aucune dépendance, s'ouvre hors ligne)
Lancer   : python3 donnees_web.py

Le script ne garde que ce que la page affiche : les quatre indicateurs clés, et pour chaque pays
africain son poids, sa part partie sans instruction et son contour déjà projeté en SVG.
"""
import json
import re
import unicodedata
import geopandas as gpd
import openpyxl
from shapely.geometry import Point, MultiPolygon
from dashboard import ISO, COURT, NIV

CRS = "ESRI:102022"     # projection Albers Afrique : surfaces respectées
W = 1000                # largeur du dessin SVG, en unités du viewBox


SOURCE = "data/data_valide.xlsx"


def cle(nom):
    """Clé de rapprochement des noms de pays : sans accents, sans espaces ni ponctuation, en minuscules.
    Les feuilles écrivent « Cote dIvoire », « Côte d'Ivoire » ou « RDC » : tout doit tomber sur la même clé."""
    s = unicodedata.normalize("NFKD", str(nom)).encode("ascii", "ignore").decode().lower()
    s = re.sub(r"[^a-z]", "", s)
    return {"rdc": "republiquedemocratiqueducongo", "uganda": "ouganda", "namibie": "lanamibie"}.get(s, s)


def lire_valide(src=SOURCE):
    """Lit les chiffres validés.

    Renvoie (eff, prof, total_afrique, total_monde) :
      eff    {clé pays: effectif}, feuille « Destination » (lignes jusqu'à « TOTAL »)
      prof   {clé pays: {niveau: %}}, feuille « Niv_Inst_GRAPH »
      total_afrique  ligne « TOTAL » ; total_monde  la cellule sous ce total (tous pays de destination)
    """
    wb = openpyxl.load_workbook(src, data_only=True)
    eff, total_af, total_monde, apres = {}, None, None, False
    for nom, n, *_ in wb["Destination"].iter_rows(min_row=2, values_only=True):
        if apres:                                  # la ligne qui suit « TOTAL » porte le total tous pays
            total_monde = n
            break
        if str(nom).strip().upper() == "TOTAL":
            total_af, apres = n, True
        elif nom and n:                            # le Sénégal (0) est ignoré
            eff[cle(nom)] = n
    prof = {cle(r[1]): dict(zip(NIV, r[2:8]))
            for r in wb["Niv_Inst_GRAPH"].iter_rows(min_row=3, values_only=True) if r[1]}
    return eff, prof, total_af, total_monde


def chemin(geom, f):
    """Convertit une géométrie shapely en attribut SVG « d ».

    f transforme des coordonnées projetées (mètres) en coordonnées du viewBox.
    Les anneaux intérieurs (ex. le Lesotho dans l'Afrique du Sud) sont conservés :
    la page les rend en trous grâce à fill-rule="evenodd".
    """
    polys = geom.geoms if isinstance(geom, MultiPolygon) else [geom]
    out = []
    for p in polys:
        for ring in [p.exterior, *p.interiors]:
            pts = [f(x, y) for x, y in ring.coords]
            out.append("M" + "L".join(f"{a:.1f},{b:.1f}" for a, b in pts) + "Z")
    return "".join(out)


def construire():
    """Prépare le dictionnaire injecté dans la page.

    viewBox  taille du dessin [largeur, hauteur]
    dakar    position de Dakar dans le dessin (départ des flèches)
    pays     pays africains avec émigrants : nom, n (effectif validé), poids (% des départs vers l'Afrique),
             aucun (% partis sans instruction, None si pas de profil), d (contour), c (arrivée des flèches)
    fond     pays sans émigrant déclaré, et le Sénégal (sen = True)
    kpi      les quatre indicateurs clés, en %
    """
    eff, prof, TA, T = lire_valide()
    assert TA == sum(eff.values()), "la somme des pays ne retombe pas sur la ligne TOTAL"

    # Indicateurs par niveau : chaque profil (%) est pondéré par l'effectif du pays.
    # Seuls les pays qui ont un profil dans Niv_Inst_GRAPH entrent dans ces calculs.
    avec = [k for k in eff if k in prof]
    def effectif_niveau(k, niv):
        return eff[k] * prof[k][niv] / 100
    base = sum(eff[k] for k in avec)
    aucun_af = 100 * sum(effectif_niveau(k, "Aucun") for k in avec) / base
    sup_maroc = 100 * effectif_niveau("maroc", "Supérieur") / sum(effectif_niveau(k, "Supérieur") for k in avec)

    # Fond de carte : le .prj annonce UTM 30N alors que les coordonnées sont en degrés, on impose WGS84.
    monde = gpd.read_file("data/Pays_Monde.shp").set_crs(4326, allow_override=True)
    g = monde[monde.GMI_CNTRY.isin(set(ISO.values()) | {"SEN", "ESH"})].to_crs(CRS)
    g = g[g.GMI_CNTRY != "REU"]                                  # la Réunion étirerait le cadre vers l'est
    g["geometry"] = g.geometry.simplify(12000)                   # tolérance 12 km : fichier léger

    # Passage mètres -> unités SVG, avec une marge à l'ouest pour Dakar et le Cap-Vert.
    x0, y0, x1, y1 = g.total_bounds
    x0 -= 6e5
    s = W / (x1 - x0)
    f = lambda x, y: ((x - x0) * s, (y1 - y) * s)                # l'axe y du SVG pointe vers le bas
    H = (y1 - y0) * s
    dk = gpd.GeoSeries([Point(-17.45, 14.69)], crs=4326).to_crs(CRS)[0]

    inv = {v: k for k, v in ISO.items()}                         # code carte -> libellé du pays
    pays, fond = [], []
    for _, r in g.iterrows():
        iso, geom = r.GMI_CNTRY, r.geometry
        if geom is None or geom.is_empty:
            continue
        p = inv.get(iso)
        k = cle(p) if p else None
        if k in eff:
            # Arrivée des flèches : dans la plus grande partie du pays, et forcément à l'intérieur
            # (representative_point, contrairement au centroïde).
            main = max(geom.geoms, key=lambda x: x.area) if isinstance(geom, MultiPolygon) else geom
            c = f(*main.representative_point().coords[0])
            pays.append({"nom": COURT.get(p, p).replace("Ethiopie", "Éthiopie"),
                         "n": eff[k],
                         "poids": round(100 * eff[k] / TA, 2),
                         "aucun": round(prof[k]["Aucun"], 1) if k in prof else None,
                         "d": chemin(geom, f), "c": [round(c[0], 1), round(c[1], 1)]})
        else:
            fond.append({"nom": "Sénégal" if iso == "SEN" else r.CNTRY_NAME,
                         "d": chemin(geom, f), "sen": iso == "SEN"})

    return {
        "viewBox": [W, round(H, 1)], "dakar": [round(v, 1) for v in f(dk.x, dk.y)],
        "pays": pays, "fond": fond,
        "kpi": {"partAfrique": 100 * TA / T,                                   # émigrants vivant en Afrique
                "aucunAfrique": aucun_af,                                      # partis sans instruction
                "marocMauritanie": 100 * (eff["maroc"] + eff["mauritanie"]) / TA,
                "supMaroc": sup_maroc},                                        # diplômés partis au Maroc
    }


if __name__ == "__main__":
    D = construire()

    # Contrôles : chaque pays de la feuille Destination est sur la carte (sauf hors Afrique),
    # et la part du Maroc retrouve celle calculée dans Excel.
    eff = lire_valide()[0]
    sur_carte = {cle(p["nom"]) for p in D["pays"]} | {cle(n) for n in COURT if COURT[n] in {p["nom"] for p in D["pays"]}}
    absents = sorted(k for k in eff if k not in sur_carte)
    maroc = next(p for p in D["pays"] if p["nom"] == "Maroc")
    assert abs(maroc["poids"] - 23.42) < 0.01, maroc["poids"]
    print("Indicateurs :", {k: round(v, 1) for k, v in D["kpi"].items()})
    print("Absents de la carte :", absents)

    js = json.dumps(D, ensure_ascii=False, separators=(",", ":"))
    assert "</" not in js                                        # rien qui puisse fermer la balise <script>
    html = open("modele.html", encoding="utf-8").read().replace("__DATA__", js)
    open("dashboard.html", "w", encoding="utf-8").write(html)
    print("dashboard.html écrit ;", len(D["pays"]), "pays avec données ;", round(len(js) / 1024), "Ko")
