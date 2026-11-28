"""Version web du tableau de bord : émigration sénégalaise vers l'Afrique (RGPH-5, 2023).

Entrées  : data/instruction.xlsx et data/Pays_Monde.shp (lus via dashboard.py)
           modele.html, la page web avec le marqueur à remplacer par les données
Sortie   : dashboard.html, page autonome (aucune dépendance, s'ouvre hors ligne)
Lancer   : python3 donnees_web.py

Le script ne garde que ce que la page affiche : les quatre indicateurs clés, et pour chaque pays
africain son poids, sa part partie sans instruction et son contour déjà projeté en SVG.
"""
import json
import geopandas as gpd
from shapely.geometry import Point, MultiPolygon
from dashboard import charger, tot, somme, parts, ISO, COURT, SEUIL

CRS = "ESRI:102022"     # projection Albers Afrique : surfaces respectées
W = 1000                # largeur du dessin SVG, en unités du viewBox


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
    pays     pays africains avec émigrants : nom, poids (% des départs vers l'Afrique),
             aucun (% partis sans instruction), ok (effectif ≥ SEUIL), d (contour), c (arrivée des flèches)
    fond     pays sans émigrant déclaré, et le Sénégal (sen = True)
    kpi      les quatre indicateurs clés, en %
    """
    d = charger()
    af = [p for p in ISO if p in d and tot(d[p]) > 0]           # destinations africaines effectives
    A = somme(d, af); TA = tot(A); T = tot(d["Total"])           # A : effectifs vers l'Afrique par niveau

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

    inv = {v: k for k, v in ISO.items()}                         # code carte -> libellé ANSD
    pays, fond = [], []
    for _, r in g.iterrows():
        iso, geom = r.GMI_CNTRY, r.geometry
        if geom is None or geom.is_empty:
            continue
        p = inv.get(iso)
        if p and p in d and tot(d[p]) > 0:
            # Arrivée des flèches : dans la plus grande partie du pays, et forcément à l'intérieur
            # (representative_point, contrairement au centroïde).
            main = max(geom.geoms, key=lambda x: x.area) if isinstance(geom, MultiPolygon) else geom
            c = f(*main.representative_point().coords[0])
            v = d[p]
            pays.append({"nom": COURT.get(p, p).replace("Ethiopie", "Éthiopie"),
                         "n": round(tot(v), 1),
                         "poids": round(100 * tot(v) / TA, 2),
                         "aucun": round(parts(v)["Aucun"], 1),
                         "ok": tot(v) >= SEUIL,
                         "d": chemin(geom, f), "c": [round(c[0], 1), round(c[1], 1)]})
        else:
            fond.append({"nom": "Sénégal" if iso == "SEN" else r.CNTRY_NAME,
                         "d": chemin(geom, f), "sen": iso == "SEN"})

    return {
        "viewBox": [W, round(H, 1)], "dakar": [round(v, 1) for v in f(dk.x, dk.y)],
        "pays": pays, "fond": fond,
        "kpi": {"partAfrique": 100 * TA / T,                                         # émigrants vivant en Afrique
                "aucunAfrique": parts(A)["Aucun"],                                   # partis sans instruction
                "marocMauritanie": 100 * (tot(d["Maroc"]) + tot(d["Mauritanie"])) / TA,
                "supMaroc": 100 * d["Maroc"]["Supérieur"] / A["Supérieur"]},         # diplômés partis au Maroc
    }


if __name__ == "__main__":
    D = construire()

    # Contrôles : mêmes indicateurs que la note SN01, et les poids africains somment à 100 %.
    k = D["kpi"]
    assert [round(k[x]) for x in ("partAfrique", "aucunAfrique", "marocMauritanie", "supMaroc")] == [34, 47, 45, 62]
    assert abs(sum(p["poids"] for p in D["pays"]) - 100) < 0.1

    js = json.dumps(D, ensure_ascii=False, separators=(",", ":"))
    assert "</" not in js                                        # rien qui puisse fermer la balise <script>
    html = open("modele.html", encoding="utf-8").read().replace("__DATA__", js)
    open("dashboard.html", "w", encoding="utf-8").write(html)
    print("dashboard.html écrit ;", len(D["pays"]), "pays avec données ;", round(len(js) / 1024), "Ko")
