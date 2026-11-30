#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""GreenInvestment — journal de décisions de gestion (Date 1 vers Date 2).

À placer à la racine du projet, à côté de portfolio.py.

Utilisation :
    python decision_log.py
    python decision_log.py --input Resultats_GreenInvestment/GreenInvestment_resultats.xlsx
    python decision_log.py --output Resultats_GreenInvestment/Decision_Log_GreenInvestment.xlsx

Entrée : classeur déjà produit par portfolio.py (onglets Audit_candidats,
Comparaison, Indicateurs et Parametres). Aucune optimisation n'est relancée.

Sorties : classeur autonome avec 5 onglets (Decision_Log, Regles_appliquees,
Synthese, Reconciliation, Methodologie) + CSV du Decision Log.

ATTENTION : « return cost » = coût d'opportunité RÉTROSPECTIF et conventionnel,
calculé par rapport au portefeuille Date 1. Ce n'est ni un frais réel de
transaction ni une estimation de rendement futur. Voir Methodologie.

Dépendances du projet : pandas, numpy, openpyxl.
"""

from __future__ import annotations

import argparse
import json
import math
from pathlib import Path

import numpy as np
import pandas as pd
from openpyxl import load_workbook
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

EPS = 1e-7
INPUT_FILENAME = "GreenInvestment_resultats.xlsx"
OUTPUT_FILENAME = "Decision_Log_GreenInvestment.xlsx"

# On suit exactement l'ordre des filtres dans prepare_candidates() de portfolio.py.
RULES = (
    ("GATE", "Screening collègues refusé ou incomplet", "eligible_same_gate", "True"),
    ("CARBON_SECTOR", "Intensité au-dessus du percentile sectoriel", "carbon_intensity_s12_t_per_meur_revenue | sector_carbon_limit", "CI <= P90 sectoriel"),
    ("HIGH_EMITTER", "Fort émetteur sans trajectoire vérifiée", "high_emitter | verified_trajectory | sbti_status", "P75 global => trajectoire vérifiée"),
    ("MIN_SCORE", "Score climatique insuffisant", "objective_score", ">= 0,25"),
    ("CLASSIFICATION", "Classification incomplète", "sector | country | region", "Tous renseignés"),
    ("SCORE_VALID", "Score objectif absent ou invalide", "objective_score", "Nombre fini"),
    ("EXCLUDED", "EXCLUDED vrai ou inconnu", "EXCLUDED", "False (si colonne présente)"),
)


def choose_input(root: Path, specified: str | None) -> Path:
    if specified:
        p = Path(specified).expanduser()
        return p if p.is_absolute() else (root / p)
    candidates = [
        root / "Resultats_GreenInvestment" / INPUT_FILENAME,
        root / INPUT_FILENAME,
        root / "Green_Investment" / INPUT_FILENAME,
    ]
    for p in candidates:
        if p.is_file():
            return p
    raise FileNotFoundError("Classeur introuvable. Chemins testés :\n" + "\n".join(map(str, candidates)))


def required_columns(d: pd.DataFrame, columns: list[str], label: str) -> None:
    absent = sorted(set(columns) - set(d.columns))
    if absent:
        raise ValueError(f"{label} : colonnes absentes : {absent}")


def bool_value(x) -> bool | None:
    if x is None or pd.isna(x):
        return None
    if isinstance(x, (bool, np.bool_)):
        return bool(x)
    s = str(x).strip().lower()
    if s in {"1", "1.0", "true", "yes", "oui"}:
        return True
    if s in {"0", "0.0", "false", "no", "non"}:
        return False
    return None


def num(x, label: str, *, optional=False) -> float:
    try:
        if pd.isna(x) or x == "":
            if optional:
                return float("nan")
            raise ValueError("valeur absente")
        y = float(x)
        if not math.isfinite(y):
            if optional:
                return float("nan")
            raise ValueError("valeur non finie")
        return y
    except (TypeError, ValueError) as e:
        raise ValueError(f"{label} : donnée numérique invalide ({x!r})") from e


def txt(x) -> str:
    if x is None or pd.isna(x):
        return ""
    return str(x).strip()


def get_params(params: pd.DataFrame) -> dict:
    required_columns(params, ["parametre", "valeur"], "Parametres")
    out = {}
    for _, row in params.iterrows():
        key = txt(row["parametre"])
        if not key:
            continue
        v = row["valeur"]
        try:
            out[key] = json.loads(v) if isinstance(v, str) else v
        except (json.JSONDecodeError, TypeError):
            out[key] = v
    return out


def load_sources(path: Path):
    if not path.is_file():
        raise FileNotFoundError(path)
    with pd.ExcelFile(path) as xls:
        required = {"Audit_candidats", "Comparaison", "Indicateurs", "Parametres"}
        if required - set(xls.sheet_names):
            raise ValueError(f"Onglets manquants : {sorted(required - set(xls.sheet_names))}")
        audit = pd.read_excel(xls, sheet_name="Audit_candidats")
        compare = pd.read_excel(xls, sheet_name="Comparaison")
        indicators = pd.read_excel(xls, sheet_name="Indicateurs")
        params = get_params(pd.read_excel(xls, sheet_name="Parametres"))

    required_columns(audit, ["id", "name", "admissible", "admission_reasons",
                                   "eligible_same_gate", "sector_carbon_limit", "high_emitter",
                                   "verified_trajectory", "objective_score", "core", "taxonomy",
                                   "sector", "country", "region", "return_12m_pct",
                                   "carbon_intensity_s12_t_per_meur_revenue"], "Audit_candidats")
    required_columns(compare, ["id", "weight_date1", "weight_date2", "benchmark_weight"], "Comparaison")
    required_columns(indicators, ["allocation", "historical_return_pct"], "Indicateurs")

    for label, d in (("Audit_candidats", audit), ("Comparaison", compare)):
        d["id"] = d["id"].astype("string").str.strip()
        if d["id"].isna().any() or d["id"].eq("").any() or d["id"].duplicated().any():
            raise ValueError(f"{label} : identifiants manquants ou dupliqués")
    if set(audit.id) != set(compare.id):
        raise ValueError("Les ID de Comparaison et Audit_candidats ne coïncident pas")

    d = audit.merge(
        compare[["id", "weight_date1", "weight_date2", "benchmark_weight"]],
        how="left", on="id", validate="one_to_one", suffixes=("", "_comparison"),
    )
    # L'audit contient normalement les poids B et Date 1 : on retient ceux de Comparaison.
    for field in ("weight_date1", "benchmark_weight"):
        other = field + "_comparison"
        if other in d:
            original = pd.to_numeric(d[field], errors="coerce")
            incoming = pd.to_numeric(d[other], errors="coerce")
            if original.notna().all() and not np.allclose(original, incoming, atol=1e-8, rtol=0):
                raise ValueError(f"Incohérence entre Audit_candidats et Comparaison : {field}")
            d[field] = incoming
            d.drop(columns=[other], inplace=True)
    for field in ("benchmark_weight", "weight_date1", "weight_date2"):
        d[field] = pd.to_numeric(d[field], errors="raise")
        if d[field].isna().any() or (d[field] < -EPS).any() or not math.isclose(float(d[field].sum()), 1, abs_tol=1e-6):
            raise ValueError(f"Poids incohérents pour {field} (attendus: non négatifs, somme 1)")

    indicator_map = indicators.set_index("allocation")["historical_return_pct"].to_dict()
    for name in ("Benchmark", "Date 1", "Date 2"):
        if name not in indicator_map:
            raise ValueError(f"Indicateurs : allocation {name!r} absente")
    aum = num(params.get("aum_eur_m", 500), "aum_eur_m")
    if aum <= 0:
        raise ValueError("aum_eur_m doit être positif")
    return d, indicator_map, params, aum


def evaluate_rules(r: pd.Series) -> list[dict]:
    """Rejoue les filtres réellement codés, jamais les paramètres non utilisés."""
    ci = num(r["carbon_intensity_s12_t_per_meur_revenue"], "CI", optional=True)
    limit = num(r["sector_carbon_limit"], "sector_carbon_limit", optional=True)
    score = num(r["objective_score"], "objective_score", optional=True)
    high_emitter = bool_value(r["high_emitter"]) is True
    verified = bool_value(r["verified_trajectory"]) is True
    gate = bool_value(r["eligible_same_gate"])
    classifications = [txt(r[c]) for c in ("sector", "country", "region")]
    excluded_flag = bool_value(r.get("EXCLUDED")) if "EXCLUDED" in r.index else False

    return [
        dict(code="GATE", ok=gate is True, observed=str(gate),
             observed_fields=f"eligible_same_gate={gate}; exclusion_reason={txt(r.get('exclusion_reason')) or 'N/D'}"),
        dict(code="CARBON_SECTOR", ok=not (math.isfinite(ci) and math.isfinite(limit) and ci > limit),
             observed=f"CI={ci:.6g}; P90_secteur={limit:.6g}",
             observed_fields=f"carbon_intensity_s12_t_per_meur_revenue={ci:.6g}; sector_carbon_limit={limit:.6g}"),
        dict(code="HIGH_EMITTER", ok=not (high_emitter and not verified),
             observed=f"high_emitter={high_emitter}; verified_trajectory={verified}",
             observed_fields=f"high_emitter={high_emitter}; verified_trajectory={verified}; sbti_status={txt(r.get('sbti_status'))}"),
        dict(code="MIN_SCORE", ok=not (math.isfinite(score) and score < 0.25),
             observed=f"objective_score={score:.6g}", observed_fields=f"objective_score={score:.6g}"),
        dict(code="CLASSIFICATION", ok=all(classifications),
             observed=" | ".join(classifications),
             observed_fields="; ".join(f"{c}={txt(r[c]) or 'MANQUANT'}" for c in ("sector", "country", "region"))),
        dict(code="SCORE_VALID", ok=math.isfinite(score),
             observed=f"objective_score={score:.6g}", observed_fields=f"objective_score={score:.6g}"),
    ] + ([dict(code="EXCLUDED", ok=excluded_flag is False,
              observed=f"EXCLUDED={excluded_flag}", observed_fields=f"EXCLUDED={excluded_flag}")]
           if "EXCLUDED" in r.index else [])


def action_for(w1: float, w2: float, admissible: bool) -> str:
    h1, h2 = w1 > EPS, w2 > EPS
    if h2 and not admissible:
        raise ValueError("Une entreprise non admissible est présente à Date 2")
    if h1 and not h2:
        return "VENTE / EXCLUSION" if not admissible else "VENTE / OPTIMISATION"
    if not h1 and h2:
        return "ACHAT"
    if h1 and h2:
        if w2 - w1 > EPS:
            return "RENFORCEMENT"
        if w1 - w2 > EPS:
            return "ALLÈGEMENT"
        return "CONSERVATION"
    return "EXCLUSION (NON DÉTENU)" if not admissible else "NON RETENU (ADMISSIBLE)"


def build_log(d: pd.DataFrame, rates: dict, aum: float):
    r_b = num(rates["Benchmark"], "R benchmark")
    r_1 = num(rates["Date 1"], "R Date 1")
    r_2 = num(rates["Date 2"], "R Date 2")
    # Dans les données fournies, les rendements sont tous connus; garder un traitement
    # N/D sûr pour un futur fichier différent.
    out, audit_out = [], []
    names = {code: (name, col, threshold) for code, name, col, threshold in RULES}

    for _, r in d.iterrows():
        id_ = txt(r["id"])
        name = txt(r["name"])
        a = bool_value(r["admissible"])
        if a is None:
            raise ValueError(f"admissible manquant / invalide : {id_}")
        results = evaluate_rules(r)
        failed = [x for x in results if not x["ok"]]
        actual_reasons = [z.strip() for z in txt(r.get("admission_reasons")).split(";") if z.strip()]
        expected_reasons = [names[x["code"]][0] for x in failed]
        if a == bool(failed) or set(actual_reasons) != set(expected_reasons):
            raise ValueError(
                f"Règles non cohérentes avec portfolio.py pour {id_}: "
                f"admissible={a}, motifs enregistrés={actual_reasons}, recalculés={expected_reasons}"
            )
        w_b = num(r["benchmark_weight"], f"poids b {id_}")
        w1 = num(r["weight_date1"], f"poids d1 {id_}")
        w2 = num(r["weight_date2"], f"poids d2 {id_}")
        rr = num(r.get("return_12m_pct"), "return_12m_pct", optional=True)
        delta = w2 - w1
        decision = action_for(w1, w2, a)
        impact = delta * rr if math.isfinite(rr) else float("nan")
        impact_active_d1 = delta * (rr - r_1) if math.isfinite(rr) else float("nan")
        active_b = (w2 - w_b) * (rr - r_b) if math.isfinite(rr) else float("nan")
        primary = failed[0] if failed else None
        if primary is not None:
            rule_name, cols, threshold = names[primary["code"]]
            observed = primary["observed_fields"]
            rationale = "; ".join(expected_reasons)
        else:
            rule_name = ("Optimisation MILP : titre retenu" if w2 > EPS
                         else "Optimisation MILP : titre admissible non retenu")
            cols = "objective_score | taxonomy | core | sector | country | region | CI projetée"
            threshold = "Optimisation globale, pas de règle causale unique par entreprise"
            observed = (f"score={num(r['objective_score'], 'score', optional=True):.4f}; "
                        f"core={bool_value(r['core'])}; taxonomy={num(r['taxonomy'], 'taxonomy', optional=True):.4f}")
            rationale = "Aucune exclusion; allocation issue du solveur sous contraintes globales"
        note = ("Titre non admissible : aucune transaction si poids Date 1 nul."
                if not a and w1 <= EPS else
                "Règles d'allocation globales : ne pas attribuer le poids à une contrainte unique.")
        if not math.isfinite(rr):
            note += " Rendement 12 mois absent : impacts non calculables."
        out.append({
            "id": id_, "entreprise": name, "decision": decision,
            "admissible": a, "regle_principale": rule_name,
            "colonnes_lues": cols, "valeurs_lues": observed, "seuil_ou_condition": threshold,
            "motifs_echec_tous": rationale, "motif_exclusion_source": txt(r.get("exclusion_reason")),
            "poids_benchmark_pct": w_b * 100, "poids_date1_pct": w1 * 100,
            "poids_date2_pct": w2 * 100, "variation_poids_pp": delta * 100,
            "transaction_m_eur": delta * aum, "position_date2_m_eur": w2 * aum,
            "rendement_12m_pct": rr,
            "impact_brut_date2_vs_date1_pp": impact,
            "impact_actif_vs_date1_pp": impact_active_d1,
            "return_cost_pp": max(0, -impact_active_d1) if math.isfinite(impact_active_d1) else float("nan"),
            "contribution_active_vs_benchmark_pp": active_b,
            "opportunity_cost_vs_benchmark_pp": max(0, -active_b) if math.isfinite(active_b) else float("nan"),
            "frais_transaction_eur": float("nan"),
            "score_final_100": num(r.get("final_score_100"), "score", optional=True),
            "waci_s12_t_par_meur": num(r["carbon_intensity_s12_t_per_meur_revenue"], "CI", optional=True),
            "taxonomie_pct": num(r["taxonomy"], "taxonomy", optional=True) * 100,
            "coeur_climatique": bool_value(r["core"]),
            "secteur": txt(r["sector"]), "pays": txt(r["country"]),
            "region": txt(r["region"]),
            "source": "GreenInvestment_resultats.xlsx / Audit_candidats + Comparaison",
            "commentaire": note,
        })

        for rule in results:
            rule_name, cols, condition = names[rule["code"]]
            audit_out.append({
                "id": id_, "entreprise": name, "decision_finale": decision,
                "code_regle": rule["code"], "regle_appliquee": rule_name,
                "colonne_lue": cols, "valeur_observee": rule["observed_fields"],
                "seuil_ou_condition": condition,
                "resultat": "PASSE" if rule["ok"] else "ECHEC",
                "consequence": "Exclusion" if not rule["ok"] else "Aucune exclusion par cette règle",
                "fichier_fonction_source": "portfolio.py / prepare_candidates()",
            })

    log = pd.DataFrame(out).sort_values(["decision", "entreprise"], kind="stable").reset_index(drop=True)
    rules = pd.DataFrame(audit_out)
    # Les coûts d'opportunité ne sont pas des coûts de courtage, spreads ou fiscalité.
    if len(log) != len(d) or log.id.duplicated().any():
        raise AssertionError("Decision_Log doit avoir exactement une ligne par entreprise")
    if not math.isclose(log.poids_date2_pct.sum(), 100.0, abs_tol=1e-5):
        raise AssertionError("Poids Date 2 ne somment pas à 100 %")
    if log.rendement_12m_pct.notna().all():
        realized = float((log.poids_date2_pct * log.rendement_12m_pct / 100).sum())
        if not math.isclose(realized, r_2, abs_tol=1e-7):
            raise ValueError(f"Rendement Date 2 non réconcilié ({realized} vs {r_2})")
        if not math.isclose(log.impact_actif_vs_date1_pp.sum(), r_2-r_1, abs_tol=1e-7):
            raise ValueError("Attribution des rendements Date 1 / Date 2 incohérente")
        if not math.isclose(log.contribution_active_vs_benchmark_pp.sum(), r_2-r_b, abs_tol=1e-7):
            raise ValueError("Attribution des rendements Benchmark / Date 2 incohérente")
    return log, rules


def make_summary(log: pd.DataFrame, rules: pd.DataFrame, rates: dict, aum: float):
    h1 = log.poids_date1_pct > EPS * 100
    h2 = log.poids_date2_pct > EPS * 100
    delta = log.variation_poids_pp / 100
    summary = [
        ("Univers étudié (entreprises)", len(log)),
        ("Entreprises admissibles", int(log.admissible.sum())),
        ("Entreprises exclues", int((~log.admissible).sum())),
        ("Nombre de positions Date 1", int(h1.sum())),
        ("Nombre de positions Date 2", int(h2.sum())),
        ("Nouveaux titres", int((~h1 & h2).sum())),
        ("Titres totalement vendus", int((h1 & ~h2).sum())),
        ("Titres conservés, y compris rééquilibrés", int((h1 & h2).sum())),
        ("Actions de renforcement", int(log.decision.eq("RENFORCEMENT").sum())),
        ("Actions d'allègement", int(log.decision.eq("ALLÈGEMENT").sum())),
        ("Encours du fonds (M€)", aum),
        ("Achats bruts (M€)", float(log.transaction_m_eur.clip(lower=0).sum())),
        ("Ventes brutes (M€)", float(-log.transaction_m_eur.clip(upper=0).sum())),
        ("Turnover sens unique (%)", float(delta.abs().sum()/2*100)),
        ("Rendement 12m rétrospectif Benchmark (%)", rates["Benchmark"]),
        ("Rendement 12m rétrospectif Date 1 (%)", rates["Date 1"]),
        ("Rendement 12m rétrospectif Date 2 (%)", rates["Date 2"]),
        ("Différence rendement rétrospectif D2-D1 (pp)", rates["Date 2"]-rates["Date 1"]),
        ("Différence rendement rétrospectif D2-Benchmark (pp)", rates["Date 2"]-rates["Benchmark"]),
        ("Somme impacts actifs D2-D1 (pp)", float(log.impact_actif_vs_date1_pp.sum(min_count=1))),
        ("Somme impacts actifs D2-Benchmark (pp)", float(log.contribution_active_vs_benchmark_pp.sum(min_count=1))),
        ("Somme des contributions négatives D2-D1 (pp)", float(log.return_cost_pp.sum(min_count=1))),
        ("Nombre de contrôles de screening échoués", int(rules.resultat.eq("ECHEC").sum())),
        ("Frais de transaction réels", "NON CALCULÉS — données de courtage manquantes"),
    ]
    return pd.DataFrame(summary, columns=["indicateur", "valeur"])


def make_reconciliation(log: pd.DataFrame, rates: dict) -> pd.DataFrame:
    rows = []
    for label, weight_col in (("Benchmark", "poids_benchmark_pct"),
                              ("Date 1", "poids_date1_pct"), ("Date 2", "poids_date2_pct")):
        r = float((log[weight_col]/100 * log.rendement_12m_pct).sum(min_count=1))
        rows.append({"allocation": label, "somme_poids_pct": float(log[weight_col].sum()),
                     "rendement_recalcule_pct": r, "rendement_source_pct": rates[label],
                     "ecart_reconciliation_pp": r-rates[label],
                     "couverture_rendement_pct": float(log.loc[log.rendement_12m_pct.notna(), weight_col].sum())})
    return pd.DataFrame(rows)


def methodology() -> pd.DataFrame:
    items = [
        ("Périmètre", "Une ligne par entreprise (y compris hors portefeuille); une ligne par règle de screening vérifiée."),
        ("Ordre de décision", "Exclusion selon prepare_candidates(); puis sélection/pondération MILP; puis achat, vente, maintien ou non-sélection."),
        ("Screening collègues", "eligible_same_gate est le résultat d'une sélection ESG en amont. Les flags PAB, UNGC/OECD, etc. ne sont pas recodés ici comme exclusions autonomes."),
        ("Non retenu vs exclu", "Un titre admissible avec poids Date 2 nul n'est pas exclu par un critère ESG; il est simplement non sélectionné par l'optimisation."),
        ("Règle principale", "En cas d'exclusions multiples, la première règle échouée dans l'ordre du code est affichée; toutes les règles sont dans Regles_appliquees."),
        ("Règle d'optimisation", "Le MILP maximise la somme des scores pondérés sous contraintes globales; impossible d'attribuer un poids individuel à une seule règle sans analyse supplémentaire."),
        ("Variation poids (pp)", "100*(poids Date 2 - poids Date 1), poids internes en fraction."),
        ("Transaction (M€)", "AUM en M€ * (poids Date 2 - poids Date 1). Positif = achat; négatif = vente."),
        ("Impact brut D2-D1 (pp)", "(w2-w1)*R_i, avec R_i en pourcentage. Ne pas assimiler à une prévision."),
        ("Impact actif D2-D1 (pp)", "(w2-w1)*(R_i-R_Date1). Les contributions s'additionnent à R_Date2-R_Date1 lorsque les rendements sont complets."),
        ("RETURN COST (pp)", "max(0, -impact_actif_D2-D1). Contribution défavorable EX POST de la décision face à Date 1; PAS un frais de transaction."),
        ("Contribution active vs benchmark (pp)", "(w2-wBenchmark)*(R_i-R_benchmark), somme = R_Date2 - R_benchmark."),
        ("Coût d'opportunité vs benchmark (pp)", "max(0, -contribution_active_vs_benchmark). Référence différente de return_cost_pp."),
        ("Frais réels de transaction", "Non calculés : aucune hypothèse explicite de commissions, bid-ask spread ou impact de marché dans le fichier source."),
        ("Rendements", "Rendements fournis sur 12 mois, comparaison rétrospective; pas de preuve de performance future ni de coûts réalisés."),
        ("Variables et colonnes", "Les noms dans colonnes_lues correspondent aux champs effectivement exploités dans portfolio.py."),
        ("Paramètres non utilisés", "Le code ne filtre pas directement sur score_coverage_min, exclude_oil_gas_services, severe_controversy_threshold; ne pas déclarer ces règles comme implémentées."),
        ("Temporalité carbone", "La contrainte WACI est globale au portefeuille et imposée sur les années simulées; le poids Date 2 reste fixe selon le script d'origine."),
        ("Validation", "Le script refuse les identifiants incohérents, sommes de poids ≠ 100 %, exclusions incompatibles, différences d'attribution si rendement complet."),
        ("Source", "GreenInvestment_resultats.xlsx généré par portfolio.py : Audit_candidats, Comparaison, Indicateurs et Parametres."),
    ]
    return pd.DataFrame(items, columns=["element", "definition_et_limites"])


def stylize_workbook(path: Path):
    workbook = load_workbook(path)
    for sheet in workbook:
        sheet.freeze_panes = "D2" if sheet.title in ("Decision_Log", "Regles_appliquees") else "A2"
        sheet.sheet_view.showGridLines = False
        sheet.auto_filter.ref = sheet.dimensions
        sheet.row_dimensions[1].height = 32
        for cell in sheet[1]:
            cell.fill = PatternFill("solid", fgColor="133743")
            cell.font = Font(name="Aptos", size=10, bold=True, color="FFFFFF")
            cell.alignment = Alignment(vertical="center", wrap_text=True)
        for row in sheet.iter_rows(min_row=2):
            for cell in row:
                cell.alignment = Alignment(vertical="center", wrap_text=False)
                cell.font = Font(name="Aptos", size=10, color="202F39")
                if cell.row % 2 == 0:
                    cell.fill = PatternFill("solid", fgColor="F4F8F8")
        # Largeurs cadrées pour garder un onglet exploitable (les cellules restent accessibles).
        for col_idx, head in enumerate(sheet[1], start=1):
            name = str(head.value or "")
            width = 16
            if name in {"id", "entreprise", "decision", "allocation", "element", "indicateur"}:
                width = 25 if name not in {"element", "indicateur"} else 37
            elif name in {"regle_principale", "regle_appliquee", "motifs_echec_tous", "commentaire", "definition_et_limites"}:
                width = 60 if name == "definition_et_limites" else 44
            elif any(x in name for x in ("colonne", "valeur", "seuil", "source")):
                width = 36
            elif name.endswith(("_pct", "_pp", "_eur", "_eur_m", "_meur", "_100")):
                width = 19
            sheet.column_dimensions[get_column_letter(col_idx)].width = width

    decision = workbook["Decision_Log"]
    header_to_idx = {cell.value: cell.column for cell in decision[1]}
    for field in ("poids_benchmark_pct", "poids_date1_pct", "poids_date2_pct",
                  "variation_poids_pp", "transaction_m_eur", "position_date2_m_eur",
                  "rendement_12m_pct", "impact_brut_date2_vs_date1_pp",
                  "impact_actif_vs_date1_pp", "return_cost_pp",
                  "contribution_active_vs_benchmark_pp", "opportunity_cost_vs_benchmark_pp",
                  "score_final_100", "waci_s12_t_par_meur", "taxonomie_pct"):
        idx = header_to_idx.get(field)
        if idx is None:
            continue
        for row in decision.iter_rows(min_row=2, min_col=idx, max_col=idx):
            row[0].number_format = '#,##0.000;[Red](#,##0.000);–'
    if "decision" in header_to_idx:
        idx = header_to_idx["decision"]
        for row in decision.iter_rows(min_row=2, min_col=idx, max_col=idx):
            cell = row[0]
            if str(cell.value).startswith(("VENTE", "EXCLUSION")):
                cell.font = Font(name="Aptos", bold=True, color="A52A2A")
            elif str(cell.value).startswith(("ACHAT", "RENFORCEMENT")):
                cell.font = Font(name="Aptos", bold=True, color="16735F")
    rules = workbook["Regles_appliquees"]
    rulecols = {cell.value: cell.column for cell in rules[1]}
    if "resultat" in rulecols:
        idx = rulecols["resultat"]
        rules.conditional_formatting.add(
            f"{get_column_letter(idx)}2:{get_column_letter(idx)}{rules.max_row}",
            CellIsRule(operator="equal", formula=['"ECHEC"'],
                       fill=PatternFill("solid", fgColor="FDE5E3")),
        )
    workbook.calculation.fullCalcOnLoad = True
    workbook.save(path)


def main():
    parser = argparse.ArgumentParser(description="Génère le Decision Log complet de GreenInvestment")
    parser.add_argument("--input", help="Classeur GreenInvestment_resultats.xlsx déjà généré par portfolio.py")
    parser.add_argument("--output", help="Chemin du Decision_Log_GreenInvestment.xlsx à créer")
    parser.add_argument("--no-csv", action="store_true", help="Ne pas exporter le Decision Log en CSV")
    args = parser.parse_args()
    root = Path(__file__).resolve().parent
    source = choose_input(root, args.input)
    target = Path(args.output).expanduser() if args.output else source.parent / OUTPUT_FILENAME
    target = target if target.is_absolute() else root / target
    if source.resolve() == target.resolve():
        raise ValueError("Ne pas écraser le classeur source.")
    target.parent.mkdir(parents=True, exist_ok=True)

    data, rates, parameters, aum = load_sources(source)
    log, rules = build_log(data, rates, aum)
    summary = make_summary(log, rules, rates, aum)
    recon = make_reconciliation(log, rates)

    with pd.ExcelWriter(target, engine="openpyxl") as writer:
        log.to_excel(writer, sheet_name="Decision_Log", index=False)
        rules.to_excel(writer, sheet_name="Regles_appliquees", index=False)
        summary.to_excel(writer, sheet_name="Synthese", index=False)
        recon.to_excel(writer, sheet_name="Reconciliation", index=False)
        methodology().to_excel(writer, sheet_name="Methodologie", index=False)
    stylize_workbook(target)
    if not args.no_csv:
        log.to_csv(target.with_suffix(".csv"), index=False, sep=";", encoding="utf-8-sig", decimal=",")

    print(f"Fichier créé : {target}")
    print(f"Entreprises : {len(log)} | Admissibles : {log.admissible.sum()} | "
          f"Transactions : {(log.transaction_m_eur.abs() > EPS).sum()} | Contrôles de règles : {len(rules)}")
    print(f"Rendements rétrospectifs (%): Date 1={rates['Date 1']:.4f} ; Date 2={rates['Date 2']:.4f}")
    print(f"Impact total D2-D1 (pp): {log.impact_actif_vs_date1_pp.sum():+.4f}")
    print("Attention : return_cost_pp n'est pas un frais de transaction réel.")


if __name__ == "__main__":
    main()
