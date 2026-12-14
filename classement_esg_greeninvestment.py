#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""GreenInvestment v2 — classement ESG climat/éthique, sur 100.
Dépendances : pip install pandas numpy openpyxl
Usage : python classement_esg_greeninvestment_v2.py [source.xlsx] [sortie.xlsx]
        [--ancien ancien_classement.xlsx] [--self-test]
Les données manquantes ne sont jamais présentées comme des observations.
Les paramètres sont des hypothèses méthodologiques, pas des seuils réglementaires.
"""
import argparse
import re
import unicodedata
from pathlib import Path
import numpy as np
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

POIDS_PILIERS = {"E": .50, "S": .20, "G": .30}
MIN_IND = .50     # couverture univers, après validation
MIN_PILIER = .60  # couverture pondérée nominale observée
MIN_GLOBAL = .70
MIN_SECTEUR = 10
PART_SECTEUR = .30  # intensités uniquement
Q_IMPUTATION = .25

COL = {
    "isin": "ISIN", "nom": "Nom de l’entreprise", "pays": "Pays", "secteur": "Secteur d’activité",
    "int_s12": "Intensité carbone Scope 1+2 (tCO₂e/M€ CA)",
    "int_s123": "Intensité carbone Scope 1+2+3 (tCO₂e/M€ CA)",
    "var_5y": "Variation des émissions sur 5 ans (%)",
    "sbti": "Statut de validation SBTi",
    "netzero": "Année cible de neutralité carbone",
    "itr_a": "Réchauffement implicite ITR – fournisseur A (°C)",
    "itr_b": "Réchauffement implicite ITR – fournisseur B (°C)",
    "tpi": "Qualité de gestion TPI (0–4)",
    "plan": "Score du plan de transition (0–2)",
    "capex_vert": "Investissements verts (% du CapEx)",
    "tax_ca": "CA aligné sur la taxonomie (%)",
    "tax_capex": "CapEx aligné sur la taxonomie (%)",
    "charbon": "CA lié au charbon (%)", "petrole": "CA lié au pétrole (%)", "gaz": "CA lié au gaz (%)",
    "elec_fossile": "CA lié à la production électrique fossile (%)",
    "explo": "Nouvelle exploration fossile (0/1)", "exp_charbon": "Expansion du charbon (0/1)",
    "gogel": "Expansion pétrole/gaz – GOGEL (0/1)",
    "eau_prelev": "Prélèvements d’eau (m³/M€)",
    "eau_stress": "Activités en zone de fort stress hydrique (%)",
    "eau_controv": "Controverses liées à l’eau (0–5)",
    "droits_eng": "Engagement pour les droits humains (0–3)",
    "droits_controv": "Controverses droits humains (0–5)",
    "tabac": "CA lié au tabac (%)",
    "controv_max": "Gravité maximale des controverses (0–5)",
    "ungc_viol": "Violation des principes UNGC/OCDE (0/1)",
    "ungc_proc": "Absence de processus UNGC/OCDE (0/1)",
    "armes": "Armes controversées (0/1)",
    "controv_nb": "Controverses en cours",
    "controv_sev": "Gravité maximale des controverses en cours",
    "maturite": "Maturité du reporting (0–1)",
    "pab": "Exclusion selon les critères PAB (0/1)",
    "rang_source": "Rang ESG",
}

# Thèmes : pilier, libellé, poids dans le pilier.
THEMES = {
    'E1': ('E', 'Émissions et trajectoire climat', .50),
    'E2': ('E', 'Finance verte et taxonomie', .25),
    'E3': ('E', 'Exposition aux fossiles', .15),
    'E4': ('E', 'Eau', .10),
    'S1': ('S', 'Droits humains et société', 1.),
    'G1': ('G', 'Éthique et controverses', .70),
    'G2': ('G', 'Transparence', .30),
}
# Sous-groupes : poids dans le thème, puis poids relatifs des indicateurs.
# Les variables apparentées partagent une enveloppe et ne gagnent pas de poids
# simplement parce qu'elles sont présentes sous plusieurs formes.
GROUPES = {
    'E1': {
        'intensites': (.30, {'int_s12': .30, 'int_s123': .70}),
        'variation_observee': (.30, {'var_5y': 1}),
        'itr': (.20, {'itr_a': .50, 'itr_b': .50}),
        'engagements': (.20, {'sbti': .35, 'netzero': .15, 'tpi': .25, 'plan': .25}),
    },
    'E2': {'activites': (.50, {'tax_ca': 1}),
           'investissements': (.50, {'capex_vert': .50, 'tax_capex': .50})},
    'E3': {'revenus': (.70, {'fossil_total': 1}),
           'expansion': (.30, {'expansion_any': 1})},
    'E4': {'prelevements': (.50, {'eau_prelev': 1}),
           'stress': (.25, {'eau_stress': 1}), 'controverses_eau': (.25, {'eau_controv': 1})},
    'S1': {'engagement': (.40, {'droits_eng': 1}),
           'controverses_droits': (.50, {'droits_controv': 1}), 'tabac': (.10, {'tabac': 1})},
    'G1': {'processus': (.40, {'ungc_proc': 1}),
           'violations': (.30, {'ungc_viol': 1}), 'controverses_generales': (.30, {'gravite': 1})},
    'G2': {'reporting': (1., {'maturite': 1})},
}
SBTI = {'none': 0, 'committed': 1, 'validated wb2': 2, 'validated 1.5': 3}
# sens, transformation, bornes du score (différentes des bornes de validité).