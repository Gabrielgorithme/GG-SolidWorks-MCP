# -*- coding: utf-8 -*-
"""Modèle de configuration des éclatés. Copier en eclate_config.py (même dossier, hors git) et remplir.
eclate_lib charge eclate_config.py s'il existe, sinon ce fichier (chemins fictifs : rien ne marchera)."""

# Modèles et fond de plan SolidWorks
BOM_TEMPLATE = r"C:\Modeles\NOMENCLATURE ECLATE ERP.sldbomtbt"   # table de nomenclature avec colonnes CODE ERP / DESIGNATION ERP
DRW_TEMPLATE = r"C:\Modeles\MISE EN PLAN A3.drwdot"
SHEET_FORMAT = r"C:\Modeles\FOND DE PLAN A3_iso2768.slddrt"       # le nom doit contenir « iso2768 » (voir fix_sheet)

# Dossier des exports BOM de l'ERP (<code>.csv, cp1252, ';')
ECLATES = r"C:\Eclates"

# Cartouche : DESSINATEUR
AUTHOR = "NOM P."

# Noms de gamme : titres saisis en dur dans le fond de plan, et mots ignorés au rapprochement CAO -> ERP
RANGE_NAMES = []

# Préfixes des codes article ERP (une REFERENCE d'assemblage qui commence ainsi n'est pas un n° de plan)
ARTICLE_PREFIXES = []

# Lignes de BOM ERP ignorées (câbles, fils...)
ERP_SKIP_PREFIXES = []

# Récepteurs / boîtiers gardés dans la vue et la nomenclature, placés en dernière couche de l'éclaté
RECEIVER_NAMES = []

# Références fournisseurs traitées comme des vis
SCREW_LIKE = []   # références fournisseur de visserie sans « VIS » dans le nom ; les poussoirs sont aussi reconnus par CODE ERP / DESIGNATION / NT

# Mots-clés fournisseurs ajoutés aux concepts de rapprochement (voir _CONCEPTS dans eclate_auto.py)
CONCEPT_EXTRA = {}   # ex. {"LED": ["REF-FOURNISSEUR"]}

# Optiques interchangeables : code -> désignation, et familles
OPTICS = {}
OPTIC_FAMILIES = []
