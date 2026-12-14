#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Classement ESG des entreprises de `GreenInvestment_ISIN_nettoye.xlsx`.

Même méthode que pour la première base : indicateur -> note 0-100 -> thème -> pilier -> score ESG.
Différences avec la première base :
  * colonnes en français, 353 entreprises identifiées par ISIN ;
  * beaucoup moins d'indicateurs (surtout climat) : les piliers S et G reposent sur peu de données ;
  * le fichier contient DÉJÀ un "Score ESG (sur 95)" et un "Rang ESG" : ils sont volontairement
    IGNORÉS (résultat d'une autre méthode) et servent seulement de comparaison à la fin.

Usage :  python classement_esg_greeninvestment.py [GreenInvestment_ISIN_nettoye.xlsx] [classement_esg_greeninvestment.xlsx]
"""
import sys
import warnings
import numpy as np
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

warnings.filterwarnings("ignore", category=pd.errors.PerformanceWarning)

# ----------------------------------------------------------------------------
# 1. PARAMÈTRES (modifiables)
# ----------------------------------------------------------------------------
FICHIER_ENTREE = sys.argv[1] if len(sys.argv) > 1 else "GreenInvestment_ISIN_nettoye.xlsx"
FICHIER_SORTIE = sys.argv[2] if len(sys.argv) > 2 else "classement_esg_greeninvestment.xlsx"

# S et G ont peu d'indicateurs dans ce fichier : E pèse donc davantage
POIDS_PILIERS = {"E": 0.50, "S": 0.20, "G": 0.30}

COUVERTURE_MIN_INDICATEUR = 0.50  # indicateur renseigné pour < 50 % de l'univers : écarté
COUVERTURE_MIN_THEME = 0.50       # part minimale d'indicateurs disponibles pour noter un thème
COUVERTURE_MIN_PILIER = 0.60      # part minimale de poids de thèmes disponibles pour noter un pilier
PENALITE_NORMES = 10              # points retirés par manquement grave (0 pour désactiver)

# Noms courts -> noms exacts des colonnes du fichier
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

THEMES = {  # code : (pilier, nom, poids du thème dans son pilier)
    "E1": ("E", "Émissions et trajectoire climat", 0.50),
    "E2": ("E", "Finance verte et taxonomie", 0.15),
    "E3": ("E", "Exposition aux fossiles", 0.25),
    "E4": ("E", "Eau", 0.10),
    "S1": ("S", "Droits humains et société", 1.00),
    "G1": ("G", "Éthique des affaires et controverses", 0.70),
    "G2": ("G", "Transparence", 0.30),
}

SBTI = {"none": 0, "committed": 1, "validated WB2": 2, "validated 1.5": 3}

# (nom court, thème, sens, normalisation, paramètre)
#   sens  : "high" = plus c'est haut mieux c'est ; "low" = l'inverse
#   types : "bounds" bornes fixes ; "log" log1p + écrêtage 5-95 % ; "winsor" écrêtage 5-95 % ;
#           "minmax" min/max observés ; "map" catégories -> entiers puis bornes (0, max)
INDICATEURS = [
    # E1 - Émissions et trajectoire
    ("int_s12", "E1", "low", "log", None),
    ("int_s123", "E1", "low", "log", None),
    ("var_5y", "E1", "low", "winsor", None),
    ("sbti", "E1", "high", "map", SBTI),
    ("netzero", "E1", "low", "bounds", (2040, 2050)),
    ("itr_a", "E1", "low", "winsor", None),
    ("itr_b", "E1", "low", "winsor", None),
    ("tpi", "E1", "high", "bounds", (0, 4)),
    ("plan", "E1", "high", "bounds", (0, 2)),
    # E2 - Finance verte
    ("capex_vert", "E2", "high", "bounds", (0, 100)),
    ("tax_ca", "E2", "high", "bounds", (0, 100)),
    ("tax_capex", "E2", "high", "bounds", (0, 100)),
    # E3 - Fossiles
    ("fossil_total", "E3", "low", "bounds", (0, 100)),  # dérivée : charbon+pétrole+gaz+élec. fossile
    ("explo", "E3", "low", "bounds", (0, 1)),
    ("exp_charbon", "E3", "low", "bounds", (0, 1)),
    ("gogel", "E3", "low", "bounds", (0, 1)),
    # E4 - Eau
    ("eau_prelev", "E4", "low", "log", None),
    ("eau_stress", "E4", "low", "bounds", (0, 100)),
    ("eau_controv", "E4", "low", "bounds", (0, 5)),
    # S1 - Droits humains et société
    ("droits_eng", "S1", "high", "bounds", (0, 3)),
    ("droits_controv", "S1", "low", "bounds", (0, 5)),
    ("tabac", "S1", "low", "bounds", (0, 100)),
    # G1 - Éthique et controverses
    ("ungc_viol", "G1", "low", "bounds", (0, 1)),
    ("ungc_proc", "G1", "low", "bounds", (0, 1)),
    ("armes", "G1", "low", "bounds", (0, 1)),
    ("controv_max", "G1", "low", "bounds", (0, 5)),
    ("controv_nb", "G1", "low", "bounds", (0, 5)),
    ("controv_sev", "G1", "low", "bounds", (0, 5)),
    # G2 - Transparence
    ("maturite", "G2", "high", "bounds", (0, 1)),
]

# Colonnes volontairement NON utilisées (pour mémoire dans la méthodologie)
EXCLUES = (
    "Score ESG, Rang ESG et sous-scores (résultat d'une autre méthode) ; capitalisation, CA, poids benchmark, rendement 12 mois ; "
    "Éligibilité / Exclusion PAB / Motif d'exclusion (dérivés d'autres règles) ; émissions absolues Scope 1/2/3 (dépendent de la taille) ; "
    "empreinte carbone par EVIC (dépend du cours de bourse) ; CAGR et cohérence de trajectoire (redondants ou sens non documenté) ; "
    "risque physique eau 2030 (exposition, pas performance) ; couverture des données (qualité de la donnée)."
)


# ----------------------------------------------------------------------------
# 2. CHARGEMENT
# ----------------------------------------------------------------------------
def charger(chemin):
    brut = pd.read_excel(chemin, sheet_name="Classement_362")
    audit = pd.read_excel(chemin, sheet_name="Audit_ISIN")
    u = pd.DataFrame({k: brut[v] for k, v in COL.items()})
    # Part du CA dans les énergies fossiles (somme plafonnée à 100 %)
    u["fossil_total"] = u[["charbon", "petrole", "gaz", "elec_fossile"]].sum(axis=1, min_count=1).clip(0, 100)
    # Statut du contrôle ISIN (information seulement)
    statut = audit.set_index("ISIN retenu")["Statut du contrôle"]
    u["statut_isin"] = u["isin"].map(statut)
    return u


# ----------------------------------------------------------------------------
# 3. NOTATION DES INDICATEURS (0 = pire, 100 = meilleur)
# ----------------------------------------------------------------------------
def noter_indicateur(serie, sens, type_norm, param):
    x = serie.copy()
    if type_norm == "map":
        x = x.map(param)
        lo, hi = 0, max(param.values())
    elif type_norm == "bounds":
        lo, hi = param
    elif type_norm == "log":
        x = np.log1p(x.clip(lower=0))
        lo, hi = x.quantile([0.05, 0.95])
    elif type_norm == "winsor":
        lo, hi = x.quantile([0.05, 0.95])
    elif type_norm == "minmax":
        lo, hi = x.min(), x.max()
    else:
        raise ValueError(type_norm)
    if not hi > lo:
        return pd.Series(np.nan, index=serie.index)
    note = (x.clip(lo, hi) - lo) / (hi - lo)
    if sens == "low":
        note = 1 - note
    return 100 * note


def construire_notes(u):
    notes, retenus, ecartes = {}, [], []
    for col, theme, sens, type_norm, param in INDICATEURS:
        couverture = u[col].notna().mean()
        if couverture < COUVERTURE_MIN_INDICATEUR:
            ecartes.append((col, theme, couverture))
            continue
        n = noter_indicateur(u[col], sens, type_norm, param)
        if n.notna().sum() == 0:
            ecartes.append((col, theme, couverture))
            continue
        notes[col] = n
        retenus.append((col, theme, sens, type_norm, couverture))
    return pd.DataFrame(notes), retenus, ecartes


# ----------------------------------------------------------------------------
# 4. AGRÉGATION : indicateurs -> thèmes -> piliers -> score ESG
# ----------------------------------------------------------------------------
def agreger(u, notes, retenus):
    theme_scores = pd.DataFrame(index=u.index)
    for t in THEMES:
        cols = [c for c, th, *_ in retenus if th == t]
        if not cols:
            theme_scores[t] = np.nan
            continue
        dispo = notes[cols].notna().mean(axis=1)
        moy = notes[cols].mean(axis=1, skipna=True)
        theme_scores[t] = moy.where(dispo >= COUVERTURE_MIN_THEME)

    piliers = pd.DataFrame(index=u.index)
    for p in POIDS_PILIERS:
        ths = [t for t, (pil, _, _) in THEMES.items() if pil == p]
        w = pd.Series({t: THEMES[t][2] for t in ths})
        vals = theme_scores[ths]
        poids_dispo = vals.notna().mul(w, axis=1).sum(axis=1)
        somme = vals.fillna(0).mul(w, axis=1).sum(axis=1)
        piliers[p] = (somme / poids_dispo).where(poids_dispo / w.sum() >= COUVERTURE_MIN_PILIER)

    wp = pd.Series(POIDS_PILIERS)
    complet = piliers.notna().all(axis=1)
    brut = (piliers.mul(wp, axis=1).sum(axis=1) / wp.sum()).where(complet)
    return theme_scores, piliers, brut


# ----------------------------------------------------------------------------
# 5. PROGRAMME PRINCIPAL
# ----------------------------------------------------------------------------
def main():
    u = charger(FICHIER_ENTREE)
    notes, retenus, ecartes = construire_notes(u)
    theme_scores, piliers, brut = agreger(u, notes, retenus)

    graves = (u["ungc_viol"] == 1).astype(int) + (u["armes"] == 1).astype(int)
    penalite = PENALITE_NORMES * graves
    final = (brut - penalite).clip(lower=0)

    alertes = []
    for _, r in u.iterrows():
        d = []
        if r["ungc_viol"] == 1: d.append("Violation UNGC/OCDE")
        if r["armes"] == 1: d.append("Armes controversées")
        if r["pab"] == 1: d.append("Exclusion PAB")
        alertes.append("; ".join(d))

    res = pd.DataFrame({
        "isin": u["isin"], "entreprise": u["nom"], "pays": u["pays"], "secteur": u["secteur"],
        "score_ESG": final.round(1),
        "score_E": piliers["E"].round(1), "score_S": piliers["S"].round(1), "score_G": piliers["G"].round(1),
        "penalite_normes": penalite,
        "indicateurs_disponibles_%": (notes.notna().sum(axis=1) / len(retenus) * 100).round(0),
        "alertes": alertes,
        "statut_isin": u["statut_isin"],
        "rang_fichier_source (info)": u["rang_source"],
    })
    res["rang"] = res["score_ESG"].rank(ascending=False, method="min")
    res["rang_dans_secteur"] = res.groupby("secteur")["score_ESG"].rank(ascending=False, method="min")
    res["quintile"] = pd.qcut(res["score_ESG"].rank(method="first"), 5, labels=[5, 4, 3, 2, 1]).astype("Int64")
    res = res.sort_values(["rang", "entreprise"], na_position="last").reset_index(drop=True)
    res["rang"] = res["rang"].astype("Int64")
    res["rang_dans_secteur"] = res["rang_dans_secteur"].astype("Int64")
    res = res[["rang", "isin", "entreprise", "pays", "secteur", "score_ESG", "score_E", "score_S", "score_G",
               "penalite_normes", "quintile", "rang_dans_secteur", "indicateurs_disponibles_%", "alertes",
               "statut_isin", "rang_fichier_source (info)"]]

    print(f"Entreprises : {len(res)} | classées : {res['score_ESG'].notna().sum()} | non classées : {res['score_ESG'].isna().sum()}")
    print(f"Indicateurs retenus : {len(retenus)} | écartés : {len(ecartes)}")
    cols_aff = ["rang", "entreprise", "secteur", "score_ESG", "score_E", "score_S", "score_G"]
    print("\nTop 15 :\n", res.head(15)[cols_aff].to_string(index=False))
    print("\nBottom 15 :\n", res[res["score_ESG"].notna()].tail(15)[cols_aff].to_string(index=False))

    exporter(res, theme_scores, u, retenus, ecartes)
    print(f"\nFichier écrit : {FICHIER_SORTIE}")
    return res


# ----------------------------------------------------------------------------
# 6. EXPORT EXCEL
# ----------------------------------------------------------------------------
def exporter(res, theme_scores, u, retenus, ecartes):
    detail = pd.concat([u[["isin", "nom"]].rename(columns={"nom": "entreprise"}),
                        theme_scores.rename(columns={t: f"{t} {THEMES[t][1]}" for t in THEMES}).round(1)], axis=1)
    detail = detail.merge(res[["isin", "rang"]], on="isin").sort_values("rang", na_position="last")
    detail = detail[["rang"] + [c for c in detail.columns if c != "rang"]]

    lib = {"high": "plus haut = mieux", "low": "plus bas = mieux"}
    ind = pd.DataFrame([{"indicateur": COL.get(c, c) if c in COL else "CA fossile total (dérivé)", "thème": f"{t} {THEMES[t][1]}",
                         "sens": lib[s], "normalisation": n, "couverture_%": round(cov * 100, 1), "statut": "retenu"}
                        for c, t, s, n, cov in retenus])
    ecart = pd.DataFrame([{"indicateur": COL.get(c, c), "thème": f"{t} {THEMES[t][1]}", "sens": "", "normalisation": "",
                           "couverture_%": round(cov * 100, 1), "statut": "écarté (couverture trop faible)"} for c, t, cov in ecartes])
    ind = pd.concat([ind, ecart], ignore_index=True)

    methode = pd.DataFrame([
        ("Objectif", "Classer les 353 émetteurs du meilleur (rang 1) au moins bon score ESG, sur critères ESG uniquement."),
        ("Colonnes non utilisées", EXCLUES),
        ("Notation", "Chaque indicateur est converti en note 0-100 (100 = meilleur) selon son sens. Bornes fixes pour les % et échelles 0-5 ; "
                     "log puis écrêtage 5-95 % pour les intensités très asymétriques."),
        ("Agrégation", "Indicateurs (poids égaux) -> 7 thèmes -> piliers E/S/G -> score ESG. Poids des piliers : "
                       + ", ".join(f"{p} {w:.0%}" for p, w in POIDS_PILIERS.items()) + ". Poids des thèmes : voir le code (THEMES)."),
        ("Données manquantes", "Cellule vide = donnée manquante, pas zéro : poids réajustés sur les données disponibles. "
                               f"Seuils : indicateur {COUVERTURE_MIN_INDICATEUR:.0%}, thème {COUVERTURE_MIN_THEME:.0%}, pilier {COUVERTURE_MIN_PILIER:.0%} ; "
                               "les trois piliers sont nécessaires pour être classé."),
        ("Pénalité normes", f"-{PENALITE_NORMES} points par manquement grave : violation UNGC/OCDE, armes controversées (cumulables)."),
        ("LIMITE IMPORTANTE", "Ce fichier contient surtout des données climat. Le pilier S ne repose que sur 3 indicateurs (droits humains, tabac) et le pilier G "
                              "sur 7 (normes, controverses, transparence) : pas de données sur le personnel, la parité, la santé-sécurité, la gouvernance du conseil. "
                              "Le score est donc plus 'climat/éthique' qu'un ESG complet."),
        ("Choix subjectifs", "Poids des piliers (E 50 / S 20 / G 30) et des thèmes ; exclusion des colonnes listées ci-dessus."),
        ("Comparaison", "La colonne 'rang_fichier_source (info)' est le rang du fichier d'origine ; elle n'entre pas dans le calcul."),
        ("Nature des données", "Base illustrative : à utiliser pour construire une méthode, pas pour juger de vraies entreprises."),
    ], columns=["Rubrique", "Description"])

    with pd.ExcelWriter(FICHIER_SORTIE, engine="openpyxl") as xw:
        res.to_excel(xw, sheet_name="Classement", index=False)
        detail.to_excel(xw, sheet_name="Scores par thème", index=False)
        ind.to_excel(xw, sheet_name="Indicateurs", index=False)
        methode.to_excel(xw, sheet_name="Méthodologie", index=False)

    wb = load_workbook(FICHIER_SORTIE)
    entete = PatternFill("solid", start_color="1F3864")
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                c.font = Font(name="Arial", size=10)
        for c in ws[1]:
            c.font = Font(name="Arial", size=10, bold=True, color="FFFFFF")
            c.fill = entete
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.freeze_panes = "A2"
        for i, col in enumerate(ws.columns, 1):
            largeur = max(len(str(c.value)) if c.value is not None else 0 for c in col)
            ws.column_dimensions[get_column_letter(i)].width = min(max(10, largeur + 2), 60)
    wm = wb["Méthodologie"]
    wm.column_dimensions["A"].width = 28
    wm.column_dimensions["B"].width = 120
    for row in wm.iter_rows(min_row=2):
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="top")
    wc = wb["Classement"]
    for row in wc.iter_rows(min_row=2, min_col=6, max_col=9):
        for c in row:
            c.number_format = "0.0"
    wc.auto_filter.ref = wc.dimensions
    wb.save(FICHIER_SORTIE)


if __name__ == "__main__":
    main()
