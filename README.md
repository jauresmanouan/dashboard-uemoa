# Tableau de bord : émigration sénégalaise vers l'Afrique

Deux sorties à partir des mêmes données :

- `python3 dashboard.py` produit `dashboard.png` et `dashboard.pdf` (A3 paysage, version complète).
- `python3 donnees_web.py` produit `dashboard.html` à partir de `modele.html` : page web autonome avec
  quatre indicateurs clés, la carte des flux (zoomable) et les dix premières destinations africaines.

Notes :

- Données : `data/instruction.xlsx` (ANSD, RGPH-5 2023, niveau d'instruction au départ par pays de destination).
- Fond de carte : `data/Pays_Monde.shp` (copie de GIS_DATA ; son .prj annonce UTM 30N alors que les
  coordonnées sont en degrés : le script impose WGS84). Frontières antérieures à 2011.
- Dépendances : matplotlib, geopandas, openpyxl.
- Les pays dont l'effectif pondéré est inférieur à 30 sont grisés sur la carte (profil non publiable).
