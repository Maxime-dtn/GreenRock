"""Construit et audite le portefeuille climatique de GreenInvestment.

Le classeur des entreprises définit l'univers. Le classement ESG historique
complète les champs du modèle absents du nouveau fichier. Les poids initiaux
viennent de l'onglet GreenInvestment de Date 1.

Pour les fichiers d'entrée et les contraintes de marché : python portfolio.py --help.
"""
from pathlib import Path
import argparse
import json
import warnings
import re
from time import monotonic

import numpy as np
import pandas as pd
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
from scipy.optimize import milp, Bounds, LinearConstraint


DATA_DIR = Path(__file__).resolve().parent / "Data"
universe_path = DATA_DIR / 'GreenInvestment_entreprises_27_colonnes.xlsx'
reference_path = DATA_DIR / 'data_base_ESG_Classement_complet.xlsx'
date1_path = DATA_DIR / "date1_portfolios.xlsx"

output_dir = Path(__file__).resolve().parent / "Resultats_GreenInvestment"


PARAMETRES = {
    'fund': 'GreenInvestment',
    'carbon_start_offset': None,  # None : toutes les années simulées ; 0 : Date 2 et futur seulement.
    'n_positions': 30,
    'min_weight': .01,
    'max_weight': .1,
    'max_sector': .25,                          # Pas plus de 25 % du portefeuille dans un même secteur
    'max_country': .40,                         # Pas plus de 40 % du portefeuille dans un même pays
    'max_region': .70,                          # Pas plus de 70 % du portefeuille dans une même région
    'min_sectors': 5,
    'min_regions': 2,

    'core_min': .70,
    'core_max': .80,
    'core_taxonomy_min': .20,
    'core_capex_min': .30,

    'taxonomy_min': .10,
    'taxonomy_coverage_min': .80,               # Au moins 80 % du poids du portefeuille doit disposer d’une donnée d’alignement taxonomie.
    'minimum_climate_score': .25,               # Chaque entreprise candidate doit obtenir un score climatique d’au moins 0,25 sur 1.
    'sector_carbon_quantile': .90,              # Une entreprise est écartée si son intensité carbone dépasse le 90ᵉ percentile de son secteur
    'high_emitter_quantile': .75,               # Une entreprise dépassant le 75ᵉ percentile d’intensité carbone de l’univers complet
    'initial_carbon_ratio': .50,                # La WACI du portefeuille doit être au maximum égale à 50 % de celle du benchmark,
    'annual_reduction': .07,                    # Trajectoire de réduction annuelle de 7 % par rapport à la base.
    'years_since_base': 0,
    'base_waci': None,
    'previous_waci': None,
    'accepted_sbti': ['validated 1.5', 'validated wb2'],        # Liste les statuts SBTi acceptés comme preuve de trajectoire validée : « validated 1.5 » pour une cible alignée sur 1,5 °C et « validated WB2 »
    'aum_eur_m': 500.,                                          # Montant détenu par le fonds, en millions d’euros, pour calculer les contributions et les transactions.
    'max_turnover': None,                                      # Fraction de l'encours réallouée depuis Date 1.
    'max_tracking_error': None,                                # Volatilité active annualisée en décimal.
    'returns_history': None,                                   # CSV : date, puis une colonne par id (rendements décimaux).
    'returns_per_year': 252,                                   # 252 pour des rendements quotidiens, 12 pour des mensuels.
    'adv_file': None,                                          # CSV : id, adv_eur_m (volume quotidien moyen négocié en M€).
    'max_adv_participation': None,                             # Fraction maximale du volume quotidien moyen.
    'liquidity_days': 5,                                       # Nombre de séances disponibles pour le rééquilibrage.
    'time_limit': 120.,                                         # Accorde au solveur 120 secondes maximum pour l’optimisation.
    'mip_rel_gap': 1e-6,                                        # Fixe la tolérance relative d’optimalité
}


CI = 'carbon_intensity_s12_t_per_meur_revenue'
UNIVERSE_COLUMNS = {
    'ISIN': 'isin',
    'Nom de l’entreprise': 'name',
    'Pays': 'country',
    'Secteur d’activité': 'sector',
    'Sous-secteur d’activité': 'sub_industry',
    'Capitalisation boursière (Md€)': 'market_cap_eur_bn',
    'Chiffre d’affaires (Md€)': 'revenue_eur_bn',
    'Poids dans le benchmark (%)': 'benchmark_weight_pct',
    'Émissions Scope 1 (MtCO₂e)': 'scope1_mt',
    'Émissions Scope 2 (MtCO₂e)': 'scope2_mt',
    'Émissions Scope 3 (MtCO₂e)': 'scope3_mt',
    'Statut de validation SBTi': 'sbti_status',
    'Année cible de neutralité carbone': 'net_zero_target_year',
    'CA aligné sur la taxonomie (%)': 'taxonomy_aligned_rev_pct',
    'CA lié au charbon (%)': 'coal_rev_pct',
    'CA lié au pétrole (%)': 'oil_rev_pct',
    'CA lié au gaz (%)': 'gas_rev_pct',
    'CA lié à la production électrique fossile (%)': 'fossil_power_rev_pct',
    'Nouvelle exploration fossile (0/1)': 'new_fossil_exploration_flag',
    'Expansion du charbon (0/1)': 'coal_expansion_flag',
    'Expansion pétrole/gaz – GOGEL (0/1)': 'gogel_expansion_listed_flag',
    'Violation des principes UNGC/OCDE (0/1)': 'ungc_oecd_violation_flag',
    'Armes controversées (0/1)': 'controversial_weapons_flag',
    'CA lié au tabac (%)': 'tobacco_rev_pct',
    'Rendement (%)': 'workbook_return_pct',
    'Volatilité (%)': 'workbook_volatility_pct',
    'Ticker Yahoo Finance': 'yahoo_ticker',
}
REFERENCE_FIELDS = [
    'id', 'region', 'eligible_same_gate', 'esg_score_95', 'green_capex_pct',
    'transition_plan_score_0_2', 'emissions_change_5y_pct', 'return_12m_pct',
]
SCREENING_FLAGS = [
    'new_fossil_exploration_flag', 'coal_expansion_flag',
    'gogel_expansion_listed_flag', 'ungc_oecd_violation_flag', 'controversial_weapons_flag',
]
DEFAULT_SCENARIO = 'Tendance prolongée'


PROJECTION = {
    'reference_year': None,  # None : années relatives à Date 2 ; sinon année confirmée du fichier.
    'past_years': 5,
    'future_years': 5,
    'past_revenue_growth': 0.03,  # Hypothèse, pas une croissance historique observée.
    'scenarios': {
        DEFAULT_SCENARIO: {'emissions_shift': 0.0, 'revenue_growth': 0.03},
        'Décarbonation ralentie': {'emissions_shift': 0.02, 'revenue_growth': 0.03},
        'Décarbonation accélérée': {'emissions_shift': -0.02, 'revenue_growth': 0.03},
    },
}


def validate_parameters(p):
    if not isinstance(p['n_positions'], int) or not 20 <= p['n_positions'] <= 40:
        raise ValueError('Le nombre de positions doit être entier, entre 20 et 40.')

    for key in ['min_weight', 'max_weight', 'max_sector', 'max_country',
                'max_region', 'core_min', 'core_max', 'core_taxonomy_min',
                'core_capex_min', 'taxonomy_min', 'taxonomy_coverage_min',
                'minimum_climate_score',
                'sector_carbon_quantile', 'high_emitter_quantile',
                'initial_carbon_ratio']:
        if not np.isfinite(p[key]) or not 0 <= p[key] <= 1:
            raise ValueError(f'{key} doit être entre 0 et 1.')

    n = p['n_positions']
    if not 0 < p['min_weight'] <= p['max_weight'] or not n*p['min_weight'] <= 1 <= n*p['max_weight']:
        raise ValueError('Bornes de poids incompatibles avec le nombre de positions.')

    if p['core_min'] > p['core_max']:
        raise ValueError('Bornes cœur climatique invalides.')

    if not 0 <= p['annual_reduction'] < 1 or not isinstance(p['years_since_base'], int) or p['years_since_base'] < 0:
        raise ValueError('Trajectoire invalide.')

    for key in ['base_waci', 'previous_waci']:
        if p[key] is not None and (not np.isfinite(p[key]) or p[key] < 0):
            raise ValueError(f'{key} doit être positif ou nul.')

    if p['years_since_base'] and p['base_waci'] is None:
        raise ValueError('Renseigner base_waci pour une année postérieure à Date 2.')

    for key in ['min_sectors', 'min_regions']:
        if not isinstance(p[key], int) or not 1 <= p[key] <= n:
            raise ValueError(f'{key} invalide.')

    if not np.isfinite([p['aum_eur_m'], p['time_limit'], p['mip_rel_gap']]).all() or p['time_limit'] <= 0 or p['mip_rel_gap'] < 0:
        raise ValueError('Encours et paramètres solveur invalides.')
    if p['aum_eur_m'] <= 0:
        raise ValueError('Encours invalide.')

    for key in ['max_turnover', 'max_adv_participation']:
        value = p.get(key)
        if value is not None and (not np.isfinite(value) or not 0 <= value <= 1):
            raise ValueError(f'{key} doit être entre 0 et 1.')
    tracking_cap = p.get('max_tracking_error')
    if tracking_cap is not None:
        if not np.isfinite(tracking_cap) or tracking_cap < 0:
            raise ValueError('max_tracking_error doit être positif ou nul.')
        if not p.get('returns_history'):
            raise ValueError('Fournir returns_history pour limiter la tracking error.')
    for key in ['returns_per_year', 'liquidity_days']:
        value = p.get(key, PARAMETRES[key])
        if not isinstance(value, int) or isinstance(value, bool) or value < 1:
            raise ValueError(f'{key} doit être un entier strictement positif.')


# On applique la fonction parse_bool pour compléter les colonnes de flags avec des valeurs booléennes True/False ou NaN.
def parse_bool(series):

    mapping = {'true': True, '1': True, '1.0': True, 'yes': True, 'oui': True,
               'false': False, '0': False, '0.0': False, 'no': False, 'non': False}
    return series.astype('string').str.strip().str.lower().map(mapping).astype('boolean')


# Vérifie les identifiants de l’univers et de la date 1 : pas de valeur manquante, pas de chaîne vide, pas de doublon.
def check_ids(df, label):

    if df['id'].isna().any():
        raise ValueError(f'{label} : identifiant manquant.')

    df['id'] = df['id'].astype(str).str.strip()

    if df['id'].eq('').any() or df['id'].duplicated().any():
        raise ValueError(f'{label} : identifiant vide ou doublonné.')


def require_columns(frame, columns, label):
    missing = sorted(set(columns) - set(frame))
    if missing:
        raise ValueError(f'{label} : colonnes absentes {missing}.')


def normalize_weights(values, label, reference_total=100.):
    """Convertit en fractions les poids d'un univers complet ou restreint."""
    weights = pd.to_numeric(values, errors='raise')
    if weights.isna().any() or not np.isfinite(weights).all() or weights.lt(0).any():
        raise ValueError(f'{label} : poids invalides.')

    total = weights.sum()
    if total <= 0 or min(abs(total - 100), abs(total - reference_total)) > .05:
        raise ValueError(f'{label} : somme {total:.6f} %, attendue proche de {reference_total:.6f} % ou de 100 %.')
    if not np.isclose(total, 100, atol=1e-9, rtol=0):
        warnings.warn(f'{label} : poids ramenés à 100 % depuis {total:.6f} %.', stacklevel=2)
    return weights / total


def load_company_universe(workbook, esg_path):
    """Charge l'univers courant et rapproche les données ESG par nom et pays."""
    with pd.ExcelFile(workbook) as book:
        if 'Entreprises' not in book.sheet_names:
            return book.parse('Classement_362'), 100.
        companies = book.parse('Entreprises')

    require_columns(companies, UNIVERSE_COLUMNS, 'Entreprises')
    companies = companies[list(UNIVERSE_COLUMNS)].rename(columns=UNIVERSE_COLUMNS)
    companies['isin'] = companies['isin'].astype('string').str.strip().str.upper()
    valid_isin = companies['isin'].str.fullmatch(r'[A-Z]{2}[A-Z0-9]{9}[0-9]', na=False)
    if not valid_isin.all() or companies['isin'].duplicated().any():
        raise ValueError('Entreprises : ISIN manquants, mal formés ou en double.')

    reference = pd.read_excel(esg_path, sheet_name='Classement_362')
    keys = ['name', 'country']
    require_columns(reference, keys + REFERENCE_FIELDS + ['benchmark_weight_pct', CI], 'Référence ESG')
    optional = ['exclusion_reason', 'trajectory_verified_flag', 'EXCLUDED', 'pab_exclusion_flag']
    reference = reference[
        keys + REFERENCE_FIELDS + ['benchmark_weight_pct', CI] + [col for col in optional if col in reference]
    ].rename(columns={'benchmark_weight_pct': 'legacy_benchmark_weight_pct', CI: 'ci_provided_source'})
    for frame in (companies, reference):
        for key in keys:
            frame[key] = frame[key].astype('string').str.strip()
        if frame[keys].isna().any().any() or frame[keys].eq('').any().any():
            raise ValueError('Le rapprochement ESG exige un nom et un pays pour chaque entreprise.')

    companies = companies.merge(reference, on=keys, how='left', validate='one_to_one')
    unmatched = companies.loc[companies['id'].isna(), 'name']
    if not unmatched.empty:
        raise ValueError('Entreprises absentes de la référence ESG : ' + ', '.join(unmatched))

    gate = parse_bool(companies['eligible_same_gate']).fillna(False)
    for flag in SCREENING_FLAGS:
        clear = parse_bool(companies[flag]).eq(False).fillna(False)
        gate &= clear
    tobacco = pd.to_numeric(companies['tobacco_rev_pct'], errors='raise')
    gate &= tobacco.ge(0) & tobacco.lt(5)
    companies['eligible_same_gate'] = gate

    # Le score et la comparaison utilisent une seule série de rendements sur tout l'univers.
    returns = pd.to_numeric(companies['workbook_return_pct'], errors='raise')
    if not np.isfinite(returns.dropna()).all() or returns.lt(-100).any():
        raise ValueError('Entreprises : rendements en pourcentage invalides.')
    if returns.notna().all():
        companies['return_12m_pct'] = returns
        companies['return_source'] = 'Classeur Entreprises'
    else:
        companies['return_source'] = 'Classement ESG historique (illustratif)'

    companies['workbook_return_pct'] = returns
    reference_total = pd.to_numeric(companies.pop('legacy_benchmark_weight_pct'), errors='raise').sum()
    return companies, reference_total


def load_date1_weights(workbook, fund):
    """Lit les poids initiaux à partir de la ligne d'en-tête du fonds."""
    workbook = Path(workbook)
    if not workbook.exists() and workbook.name == 'date1_portfolios.xlsx':
        alternative = workbook.with_name('date1_portfolios(1).xlsx')
        if alternative.exists():
            workbook = alternative
    with pd.ExcelFile(workbook) as book:
        raw = book.parse(fund, header=None)
        headers = raw.index[raw.iloc[:, 0].astype(str).str.strip().eq('id')]
        if len(headers) != 1:
            raise ValueError('En-tête Date 1 introuvable ou ambigu.')
        initial = book.parse(fund, header=int(headers[0]))

    require_columns(initial, ['id', 'weight_pct'], 'Date 1')
    initial = initial.loc[initial['id'].notna() & initial['id'].astype(str).str.strip().str.lower().ne('total')].copy()
    check_ids(initial, 'Date 1')
    initial['weight_date1'] = normalize_weights(initial['weight_pct'], 'Date 1')
    return initial.set_index('id')['weight_date1']


def load_data(universe_path, date1_path, p, *, esg_path=None):
    """Valide l'univers et joint les positions initiales et les volumes fournis."""
    df, reference_total = load_company_universe(universe_path, esg_path or reference_path)
    require_columns(df, REFERENCE_FIELDS + [
        'name', 'sector', 'country', 'benchmark_weight_pct', 'taxonomy_aligned_rev_pct',
        'sbti_status', 'scope1_mt', 'scope2_mt', 'revenue_eur_bn',
    ], 'Univers')
    check_ids(df, 'Univers')

    numeric = [
        'return_12m_pct', 'esg_score_95', 'taxonomy_aligned_rev_pct', 'green_capex_pct',
        'emissions_change_5y_pct', 'transition_plan_score_0_2', 'scope1_mt',
        'scope2_mt', 'revenue_eur_bn',
    ]
    for col in numeric:
        df[col] = pd.to_numeric(df[col], errors='raise')
        if not np.isfinite(df[col].dropna()).all():
            raise ValueError(f'{col} contient une valeur infinie.')

    carbon = df[['scope1_mt', 'scope2_mt', 'revenue_eur_bn']]
    if carbon.isna().any().any() or carbon[['scope1_mt', 'scope2_mt']].lt(0).any().any() or carbon.revenue_eur_bn.le(0).any():
        raise ValueError('Scopes ou chiffre d’affaires invalides.')
    if CI in df:
        df['ci_provided_source'] = pd.to_numeric(df[CI], errors='raise')
    df[CI] = (df.scope1_mt + df.scope2_mt) * 1000 / df.revenue_eur_bn

    for col, maximum in [('taxonomy_aligned_rev_pct', 100), ('green_capex_pct', 100), ('esg_score_95', 95)]:
        if not df[col].dropna().between(0, maximum).all():
            raise ValueError(f'{col} doit être entre 0 et {maximum}.')

    df['benchmark_weight'] = normalize_weights(df['benchmark_weight_pct'], 'Benchmark', reference_total)
    weights = load_date1_weights(date1_path, p['fund'])
    unknown = weights.index.difference(df['id'])
    if not unknown.empty:
        raise ValueError(f'Titres Date 1 absents de l’univers : {unknown.tolist()}')
    df['weight_date1'] = df['id'].map(weights).fillna(0.)

    if p.get('adv_file'):
        adv = pd.read_csv(p['adv_file'], dtype={'id': 'string'})
        require_columns(adv, ['id', 'adv_eur_m'], 'Volumes de marché')
        if 'isin' in df:
            adv['id'] = adv['id'].str.strip().replace(df.set_index('isin')['id'].to_dict())
        check_ids(adv, 'Volumes de marché')
        df['adv_eur_m'] = df['id'].map(adv.set_index('id')['adv_eur_m'])

    return df


def prepare_candidates(universe, p):
    """Calcule les scores, l'admissibilité et l'appartenance au cœur climatique."""
    df = universe.copy()
    df['taxonomy'] = df['taxonomy_aligned_rev_pct'] / 100
    df['green_capex'] = df['green_capex_pct'] / 100

    # Ici on regroupe les entreprises par secteur
    # On calcule le percentile d’intensité carbone pour chaque secteur et on l’ajoute à chaque entreprise.
    # On inscrit ce score dans une nouvelle colonne 'sector_carbon_limit'.
    df['sector_carbon_limit'] = df.groupby('sector')[CI].transform(lambda x: x.quantile(p['sector_carbon_quantile']))

    # Maintenant, on repère les entreprises fortement émettrices à l’échelle de l’univers
    # Dans une nouvelle colonne 'high_emitter', on indique True pour les entreprises dont l’intensité carbone dépasse le 75ᵉ percentile de l’univers, et False sinon.
    df['high_emitter'] = df[CI] > df[CI].quantile(p['high_emitter_quantile'])


    # Classement croissant : le meilleur rendement a le rang le plus élevé.
    rank = df['return_12m_pct'].rank(method='average')
    n = df['return_12m_pct'].notna().sum()

    # Sous-score de rendement compris entre 0 et 5.
    df['return_score_5'] = 5 * (rank - 1) / (n - 1) if n > 1 else rank.where(rank.isna(), 2.5)

    # Score total sur 100.
    # Si l'une des deux données manque, le score final reste manquant.
    df['final_score_100'] = df['esg_score_95'] + df['return_score_5']

    # Score que l'optimisation doit maximiser.
    df['objective_score'] = df['final_score_100'] / 100

    # Ici, on détermine si chaque entreprise possède une trajectoire climatique considérée comme vérifiée (en comparant le statut SBTi à une liste de statuts acceptés).
    df['verified_trajectory'] = df['sbti_status'].astype('string').str.strip().str.lower().isin(p['accepted_sbti'])
    # Si un vérification particulière est fournie dans la colonne 'trajectory_verified_flag', on l'utilise pour compléter l'information sur la trajectoire vérifiée.
    if 'trajectory_verified_flag' in df:
        df['verified_trajectory'] |= parse_bool(df['trajectory_verified_flag']).fillna(False)

    # Puis, on détermine l’appartenance au cœur climatique
    # Une entreprise appartient au cœur climatique si elle satisfait au moins l’une de ces deux voies :
    # - Au moins 20 % du chiffre d’affaires aligné taxonomie.
    # - Au moins 30 % de CapEx verts, ET un plan de transition noté 2/2, ET une trajectoire vérifiée.
    df['core'] = (df['taxonomy'].ge(p['core_taxonomy_min']) |
                 (df['green_capex'].ge(p['core_capex_min']) &
                  df['transition_plan_score_0_2'].eq(2) & df['verified_trajectory']))
    reasons = [[] for _ in range(len(df))]

    # La fonction reject ajoute un motif de rejet aux entreprises qui remplissent une condition peu souhaitable donnée.
    # Cette fonction prend en entrée une liste de booléens indiquant quelles entreprises sont concernées et une raison de rejet.
    def reject(mask, reason):

        for i in np.flatnonzero(np.asarray(mask.fillna(True), dtype=bool)):
            reasons[i].append(reason)

    # On applique ensuite cette fonction pour rejeter les entreprises qui ne sont pas éligibles selon les critères de screening des collègues.
    gate = parse_bool(df['eligible_same_gate'])
    reject(~gate, 'Screening collègues refusé ou incomplet')


    # Maintenant, on rejette les entreprises si leur intensité carbone dépasse le 90ᵉ percentile de son secteur
    reject(df[CI] > df['sector_carbon_limit'], 'Intensité au-dessus du percentile sectoriel')
    # On rejette également les entreprises fortement émettrices, tout secteurs confondus
    reject(df['high_emitter'] & ~df['verified_trajectory'], 'Fort émetteur sans trajectoire vérifiée')
    # On rejette les entreprises qui n’atteignent pas le score climatique minimum requis
    reject(df['objective_score'] < p['minimum_climate_score'], 'Score climatique insuffisant')
    # On rejette les entreprises dont le secteur, le pays ou la région est : manquant (NaN) ou vide. (nécessaires pour contrôler la diversification du portefeuille)
    reject(df[['sector', 'country', 'region']].isna().any(axis=1) |
           df[['sector', 'country', 'region']].astype(str).apply(lambda s: s.str.strip().eq('')).any(axis=1), 'Classification incomplète')
    reject(~np.isfinite(df['objective_score']), 'Score objectif absent ou invalide')
    if 'EXCLUDED' in df:
        reject(parse_bool(df['EXCLUDED']), 'EXCLUDED vrai ou inconnu')
    df['admission_reasons'] = ['; '.join(r) for r in reasons]
    df['admissible'] = df['admission_reasons'].eq('')
    return df


# On reconstitue ici les valeurs de S1, S2 et CA
def extrapolate_company_data(d):

    q = PROJECTION
    if d.empty:
        raise ValueError('Univers vide.')
    if not np.isfinite(q['past_revenue_growth']) or q['past_revenue_growth'] <= -1:
        raise ValueError('past_revenue_growth doit être fini et supérieur à -1.')

    # Vérification des horizons
    for key in ('past_years', 'future_years'):
        if (
            isinstance(q[key], bool)
            or not isinstance(q[key], int)
            or q[key] < 0
        ):
            raise ValueError(
                f'{key} doit être un entier positif ou nul.'
            )

    # Vérification de l'année de référence
    year = q['reference_year']

    if year is not None:
        if isinstance(year, bool) or not isinstance(year, int):
            raise ValueError(
                'reference_year doit être un entier ou None.'
            )

    # Vérification des scénarios
    if not q['scenarios']:
        raise ValueError(
            'Le dictionnaire scenarios ne peut pas être vide.'
        )

    required = [
        'id',
        'name',
        'scope1_mt',
        'scope2_mt',
        'revenue_eur_bn',
        'emissions_change_5y_pct'
    ]

    missing = sorted(set(required) - set(d.columns))

    if missing:
        raise ValueError(
            f'Colonnes absentes : {missing}'
        )

    # Copie de travail
    base = d.copy().reset_index(drop=True)

    # Vérification des identifiants
    check_ids(base, 'Projection')

    # Conversion des colonnes numériques
    numeric_cols = [
        'scope1_mt',
        'scope2_mt',
        'revenue_eur_bn',
        'emissions_change_5y_pct'
    ]

    for col in numeric_cols:
        base[col] = pd.to_numeric(
            base[col],
            errors='raise'
        )

    # Vérification des valeurs
    valid = np.isfinite(
        base[numeric_cols]
    ).all(axis=1)

    valid &= base['scope1_mt'].ge(0)
    valid &= base['scope2_mt'].ge(0)
    valid &= base['revenue_eur_bn'].gt(0)
    valid &= base['emissions_change_5y_pct'].gt(-100)

    if not valid.all():
        invalid_ids = base.loc[~valid, 'id'].astype(str)

        raise ValueError(
            'Projection impossible pour : '
            + ', '.join(invalid_ids)
        )

    # Taux annuel composé des émissions
    g = np.expm1(
        np.log1p(
            base['emissions_change_5y_pct'].to_numpy() / 100
        ) / 5
    )

    # Conversion des unités
    # MtCO2e -> tCO2e
    s1 = base['scope1_mt'].to_numpy() * 1e6
    s2 = base['scope2_mt'].to_numpy() * 1e6

    # Md€ -> M€
    ca = base['revenue_eur_bn'].to_numpy() * 1e3

    # Intensité carbone fournie dans le fichier initial

    ci_provided = pd.to_numeric(
        base['ci_provided_source'] if 'ci_provided_source' in base else base.get(CI, pd.Series(np.nan, index=base.index)),
        errors='raise'
    ).to_numpy()

    # Liste qui contiendra toutes les années et tous les scénarios
    parts = []

    # Parcours des scénarios
    for scenario, rates in q['scenarios'].items():

        try:
            shift = float(rates['emissions_shift'])
            ca_growth = float(rates['revenue_growth'])
        except (KeyError, TypeError, ValueError) as error:
            raise ValueError(
                f'Scénario invalide : {scenario}'
            ) from error

        # Vérification des taux
        if not np.isfinite(shift):
            raise ValueError(
                f'emissions_shift invalide dans {scenario}.'
            )

        if not np.isfinite(ca_growth) or ca_growth <= -1 or np.any(g + shift <= -1):
            raise ValueError(
                f'revenue_growth invalide dans {scenario}.'
            )

        # Parcours des années passées et futures
        for offset in range(
            -q['past_years'],
            q['future_years'] + 1
        ):

            # Le scénario modifie uniquement le futur
            if offset <= 0:
                emissions_growth = g
                revenue_growth = q['past_revenue_growth']
            else:
                emissions_growth = g + shift
                revenue_growth = ca_growth

            with np.errstate(
                over='raise',
                invalid='raise',
                divide='raise',
                under='raise'
            ):

                emission_factor = np.power(
                    1 + emissions_growth,
                    offset
                )

                revenue = ca * np.power(
                    1 + revenue_growth,
                    offset
                )

                scope1 = s1 * emission_factor
                scope2 = s2 * emission_factor

                intensity = (
                    (scope1 + scope2) / revenue
                )

            # DataFrame de l'année et du scénario courant
            frame = base[
                ['id', 'name']
            ].copy()

            frame['scenario'] = scenario
            frame['year_offset'] = offset

            if year is None:
                frame['year'] = pd.NA
            else:
                frame['year'] = year + offset

            if offset < 0:
                frame['data_type'] = (
                    'Reconstitution estimée'
                )
            elif offset == 0:
                frame['data_type'] = (
                    'Donnée du classeur d’univers'
                )
            else:
                frame['data_type'] = (
                    'Projection estimée'
                )

            # Valeurs calculées
            frame['scope1_tco2e'] = scope1
            frame['scope2_tco2e'] = scope2
            frame['revenue_eur_m'] = revenue
            frame[CI] = intensity

            # Hypothèses propres à chaque entreprise et scénario
            frame['emissions_growth_assumed'] = (
                emissions_growth
            )

            frame['revenue_growth_assumed'] = (
                revenue_growth
            )

            frame['emissions_change_5y_pct'] = (
                base['emissions_change_5y_pct'].to_numpy()
            )

            frame['emissions_cagr_assumed'] = g

            # Valeurs initiales conservées pour l'audit
            frame['scope1_base_tco2e'] = s1
            frame['scope2_base_tco2e'] = s2
            frame['revenue_base_eur_m'] = ca
            frame['ci_provided_base'] = ci_provided

            frame['scope_assumption'] = (
                'Variation sur 5 ans appliquée identiquement '
                'aux scopes 1 et 2'
            )

            parts.append(frame)

    # Assemblage final
    result = pd.concat(
        parts,
        ignore_index=True
    )

    # Organisation des colonnes
    columns = [
        'id',
        'name',
        'scenario',
        'year',
        'year_offset',
        'data_type',
        'scope1_tco2e',
        'scope2_tco2e',
        'revenue_eur_m',
        CI,
        'emissions_growth_assumed',
        'revenue_growth_assumed',
        'emissions_change_5y_pct',
        'emissions_cagr_assumed',
        'scope1_base_tco2e',
        'scope2_base_tco2e',
        'revenue_base_eur_m',
        'ci_provided_base',
        'scope_assumption'
    ]

    return result[columns]


# Cette fonction calcule la WACI maximale autorisée pour ton portefeuille.
# On compare trois limites : la moitié de la WACI du benchmark, la trajectoire de réduction annuelle par rapport à une base fixe, et la WACI de l’année précédente.
# Puis on contraint notre portefeuille à respecter la limite la plus exigeante
def prepare_carbon_panel(d, p, projection_panel=None, scenario=DEFAULT_SCENARIO):
    """Valide les données annuelles et la couverture complète du benchmark."""
    if d.empty or d.id.isna().any() or d.id.duplicated().any():
        raise ValueError('Univers vide ou identifiants manquants/dupliqués.')
    b = pd.to_numeric(d['benchmark_weight'], errors='raise')
    if not np.isfinite(b).all() or b.lt(0).any() or not np.isclose(b.sum(), 1, atol=1e-7, rtol=0):
        raise ValueError('Le benchmark doit être complet et ses poids totaliser 1.')
    if projection_panel is None:
        panel = d[['id', CI]].copy()
        panel['scenario'], panel['year_offset'], panel['year'] = scenario, 0, pd.NA
    else:
        missing = {'id', 'scenario', 'year_offset', 'year', CI} - set(projection_panel)
        if missing:
            raise ValueError(f'Colonnes carbone absentes : {sorted(missing)}')
        panel = projection_panel.loc[projection_panel.scenario.eq(scenario)].copy()
    if panel.empty or panel.id.isna().any() or panel.duplicated(['id', 'year_offset']).any():
        raise ValueError('Scénario absent ou doublons/identifiants manquants dans les projections.')
    offset = pd.to_numeric(panel.year_offset, errors='raise')
    if not np.isfinite(offset).all() or not offset.eq(np.floor(offset)).all():
        raise ValueError('year_offset doit contenir des entiers finis.')
    panel['year_offset'] = offset.astype(int)
    panel[CI] = pd.to_numeric(panel[CI], errors='raise')
    if not np.isfinite(panel[CI]).all() or panel[CI].lt(0).any():
        raise ValueError('Intensités annuelles absentes, négatives ou infinies.')
    if panel.year.notna().any():
        years = pd.to_numeric(panel.year, errors='raise')
        if not np.isfinite(years).all() or not years.eq(np.floor(years)).all() or (years-panel.year_offset).nunique() != 1:
            raise ValueError('Années calendaires incomplètes ou incohérentes avec year_offset.')
        panel['year'] = years.astype(int)
    for _, block in panel.groupby('year_offset'):
        if set(block.id) != set(d.id):
            raise ValueError('Chaque année doit couvrir exactement tout le benchmark, exclusions comprises.')
    start = p.get('carbon_start_offset')
    if start is not None:
        if isinstance(start, bool) or not isinstance(start, int):
            raise ValueError('carbon_start_offset doit être un entier ou None.')
        panel = panel.loc[panel.year_offset.ge(start)].copy()
    if panel.empty or 0 not in set(panel.year_offset):
        raise ValueError('La période de contraintes doit inclure Date 2 (year_offset=0).')
    offsets = sorted(panel.year_offset.unique())
    if any(y-x != 1 for x, y in zip(offsets, offsets[1:])):
        raise ValueError('Les années du panel doivent être consécutives.')
    return panel


def carbon_limit(
    d,
    p,
    projection_panel=None,
    scenario=DEFAULT_SCENARIO
):
    """
    Calcule le WACI maximal autorisé pour chaque année.

    Le plafond annuel est le minimum entre :

    1. initial_carbon_ratio * WACI du benchmark de l'année ;
    2. 93 % du plafond autorisé de l'année précédente.

    Parameters
    ----------
    d : DataFrame
        Univers contenant au minimum :
        id, benchmark_weight.

    p : dict
        Paramètres de l'optimisation.

    projection_panel : DataFrame
        Résultat de extrapolate_company_data().
        Il doit contenir :
        id, scenario, year, year_offset et CI.

    scenario : str
        Scénario utilisé pour calculer les intensités futures.
    """

    projection_panel = prepare_carbon_panel(d, p, projection_panel, scenario)
    validate_parameters(p)

    required_d = {'id', 'benchmark_weight'}
    missing_d = required_d - set(d.columns)

    if missing_d:
        raise ValueError(
            f'Colonnes absentes de d : {sorted(missing_d)}'
        )

    required_panel = {
        'id',
        'scenario',
        'year',
        'year_offset',
        CI
    }

    missing_panel = required_panel - set(projection_panel.columns)

    if missing_panel:
        raise ValueError(
            'Colonnes absentes de projection_panel : '
            f'{sorted(missing_panel)}'
        )

    # Sélection du scénario
    panel = projection_panel.loc[
        projection_panel['scenario'].eq(scenario)
    ].copy()

    if panel.empty:
        raise ValueError(
            f'Le scénario {scenario!r} est introuvable.'
        )

    # Vérifie qu'il n'existe qu'une valeur par entreprise et par année
    if panel.duplicated(['id', 'year_offset']).any():
        raise ValueError(
            'Plusieurs projections existent pour une même '
            'entreprise et une même année.'
        )

    # On ne conserve que les entreprises présentes dans l'univers
    panel = panel.loc[
        panel['id'].isin(d['id'])
    ].copy()

    # Fusion avec les poids du benchmark
    panel = panel.merge(
        d[['id', 'benchmark_weight']],
        on='id',
        how='left',
        validate='many_to_one'
    )

    if panel['benchmark_weight'].isna().any():
        missing_ids = panel.loc[
            panel['benchmark_weight'].isna(),
            'id'
        ].unique()

        raise ValueError(
            'Poids benchmark absents pour : '
            + ', '.join(map(str, missing_ids))
        )

    if panel[CI].isna().any():
        missing_ids = panel.loc[
            panel[CI].isna(),
            'id'
        ].unique()

        raise ValueError(
            'Intensités carbone absentes pour : '
            + ', '.join(map(str, missing_ids))
        )

    # Ordonne les années chronologiquement
    panel = panel.sort_values('year_offset')

    # Initialisation éventuelle avec une WACI précédente ou une base
    previous_limit = None

    limits_by_year = {}
    first_year = True

    for year_offset, block in panel.groupby(
        'year_offset',
        sort=True
    ):

        # WACI du benchmark pour l'année considérée
        benchmark_waci = float(
            block['benchmark_weight'] @ block[CI]
        )

        benchmark_limit = (
            p['initial_carbon_ratio']
            * benchmark_waci
        )

        limits = {
            'benchmark_50pct': benchmark_limit
        }

        if previous_limit is not None:

            # Pour la première année, on utilise directement
            # la base ou la WACI précédente.
            if first_year:
                previous_year_limit = previous_limit
            else:
                previous_year_limit = (
                    previous_limit
                    * (1 - p['annual_reduction'])
                )

            limits['previous_year_trajectory'] = (
                previous_year_limit
            )

        elapsed = p['years_since_base'] + int(year_offset)
        if p.get('base_waci') is not None and elapsed >= 0:
            limits['base_trajectory'] = float(p['base_waci']) * (1-p['annual_reduction'])**elapsed
        if p.get('previous_waci') is not None and year_offset >= 0:
            limits['previous_observed_trajectory'] = float(p['previous_waci']) * (1-p['annual_reduction'])**(int(year_offset)+1)

        # Le plafond annuel est le plus contraignant
        max_waci = min(limits.values())

        # Si la colonne year est renseignée, on l'utilise comme clé.
        # Sinon, on utilise year_offset.
        year_values = block['year'].dropna()

        if year_values.empty:
            year_key = int(year_offset)
        else:
            year_key = int(year_values.iloc[0])

        limits_by_year[year_key] = float(max_waci)

        # Le plafond de cette année devient la référence
        # pour l'année suivante.
        previous_limit = max_waci
        first_year = False

    return limits_by_year

def tracking_error_matrix(d, p):
    """Transforme les poids actifs en rendements centrés et annualisés."""
    history = pd.read_csv(p['returns_history'])
    if 'date' not in history or len(history) < 2:
        raise ValueError('Historique : colonne date et au moins deux observations requises.')
    dates = pd.to_datetime(history['date'], format='%Y-%m-%d', errors='raise')
    if dates.isna().any() or dates.duplicated().any():
        raise ValueError('Historique : dates manquantes ou en double.')
    if 'isin' in d:
        history = history.rename(columns=d.set_index('isin')['id'].to_dict())
        if history.columns.duplicated().any():
            raise ValueError('Historique : plusieurs colonnes de rendements pour le même titre.')
    missing = d.loc[~d['id'].isin(history.columns), 'id']
    if not missing.empty:
        raise ValueError('Historique : rendements absents pour ' + ', '.join(missing))
    returns = history[d['id'].tolist()].to_numpy(dtype=float, na_value=np.nan)
    if not np.isfinite(returns).all() or (returns < -1).any():
        raise ValueError('Historique : rendements décimaux manquants ou invalides.')
    periods = p.get('returns_per_year', PARAMETRES['returns_per_year'])
    return pd.DataFrame(
        (returns - returns.mean(axis=0)) * np.sqrt(periods / (len(returns) - 1)),
        columns=d['id']
    )


def liquidity_capacity(d, p):
    """Calcule le poids négociable par titre pendant le rééquilibrage."""
    if 'adv_eur_m' not in d:
        raise ValueError('Fournir adv_file ou une colonne adv_eur_m pour limiter la liquidité.')
    adv = pd.to_numeric(d['adv_eur_m'], errors='raise')
    if not np.isfinite(adv.dropna()).all() or adv.lt(0).any():
        raise ValueError('adv_eur_m doit être positif ou nul et fini.')
    missing_held = adv.isna() & d['weight_date1'].gt(0)
    if missing_held.any():
        raise ValueError('Volume négocié absent pour les titres détenus : '
                         + ', '.join(d.loc[missing_held, 'id']))
    days = p.get('liquidity_days', PARAMETRES['liquidity_days'])
    return adv.fillna(0) * (p['max_adv_participation'] * days / p['aum_eur_m'])


def optimize_portfolio(d, p, projection_panel=None, scenario=DEFAULT_SCENARIO):
    """Maximise le score pondéré sous les contraintes du mandat."""
    validate_parameters(p)
    if projection_panel is not None:
        projection_panel = prepare_carbon_panel(d, p, projection_panel, scenario)
    # On conserve uniquement les entreprises admissibles
    a = d.loc[d.admissible].copy().reset_index(drop=True)
    n = len(a)
    turnover_cap = p.get('max_turnover')
    tracking_cap = p.get('max_tracking_error')
    liquidity_active = p.get('max_adv_participation') is not None
    if turnover_cap is not None or liquidity_active:
        forced_sales = d.loc[~d.admissible, 'weight_date1']
    if turnover_cap is not None and forced_sales.sum() > turnover_cap + 1e-7:
        raise ValueError(f'Les ventes imposées par les exclusions représentent '
                         f'{forced_sales.sum():.2%}, au-dessus du plafond de turnover.')

    # On vérifie que le nombre de candidats est suffisant pour le nombre de positions souhaité. Si ce n’est pas le cas, on lève une exception.
    if n < p['n_positions']:
        raise ValueError(f'Seulement {n} candidats pour {p["n_positions"]} positions.')

    # Recense les secteurs et régions disponibles
    groups = [(col, value) for col in ['sector', 'region'] for value in sorted(a[col].unique())]
    # Il s'agit de la taille du problème d'optimisation : 2*n variables pour les poids et les sélections binaires,
    # plus une variable binaire par groupe et une variable continue par vente éventuelle.
    sale_positions = np.flatnonzero(a['weight_date1'].gt(0)) if turnover_cap is not None else np.empty(0, dtype=int)
    sale_variables = 2*n + len(groups) + np.arange(len(sale_positions))
    size = 2*n + len(groups) + len(sale_positions)
    # Impose les bornes inférieures et supérieures pour les variables d'optimisation :
    # Toutes les variables ont une borne inférieure de zéro.
    # Les n premières, correspondant aux poids, ont pour maximum max_weight
    lower = np.zeros(size); upper = np.ones(size)
    upper[:n] = p['max_weight']
    if liquidity_active:
        trade_capacity = liquidity_capacity(d, p)
        blocked_exits = forced_sales > trade_capacity.loc[~d.admissible] + 1e-7
        if blocked_exits.any():
            blocked_ids = d.loc[~d.admissible, 'id'][blocked_exits]
            raise ValueError('Liquidité insuffisante pour les ventes imposées : ' + ', '.join(blocked_ids))
        capacity = a['id'].map(trade_capacity.set_axis(d['id'])).to_numpy()
        initial = a['weight_date1'].to_numpy()
        lower[:n] = np.maximum(0, initial - capacity)
        upper[:n] = np.minimum(upper[:n], initial + capacity)
        impossible = lower[:n] > upper[:n]
        if impossible.any():
            raise ValueError('Poids maximum inaccessible dans le délai de liquidité : '
                             + ', '.join(a.loc[impossible, 'id']))
    # Ici on indique au solveur quelles sont les variables qui doivent être entières ou continues.
    integrality = np.zeros(size, dtype=int)
    integrality[n:2*n + len(groups)] = 1
    rows, lbs, ubs = [], [], []

    # Dorénavant, on définit une fonction add qui permet d'ajouter des contraintes linéaires au problème d'optimisation.
    # Cette fonction prend en entrée les indices des variables concernées, les coefficients de la contrainte, ainsi que les bornes inférieure et supérieure de la contrainte.
    def add(indices, values, lo=-np.inf, hi=np.inf):
        row = np.zeros(size); row[np.asarray(indices, dtype=int)] = values
        rows.append(row); lbs.append(lo); ubs.append(hi)

    wi = np.arange(n)
    zi = n + wi

    # On impose que la somme des poids soit égale à 1
    add(wi, 1, 1, 1)

    if turnover_cap is not None:
        # Pour deux portefeuilles entièrement investis, le turnover est la somme des ventes.
        for i, sale in zip(sale_positions, sale_variables):
            add([i, sale], [1, 1], lo=a.at[i, 'weight_date1'])
        add(sale_variables, 1, hi=turnover_cap - forced_sales.sum())

    # On impose que le nombre de positions sélectionnées soit exactement n_positions.
    add(zi, 1, p['n_positions'], p['n_positions'])

    # Si une entreprise n'est pas sélectionnée (zi = 0), on impose à son poids d'être nul.
    # Inversement, si une entreprise est sélectionnée (zi = 1), son poids doit être compris entre min_weight et max_weight.
    for i in wi:
        add([i, n+i], [1, -p['max_weight']], hi=0)
        add([i, n+i], [1, -p['min_weight']], lo=0)

    # On impose la contrainte de WACI maximale pour le portefeuille

    # Contraintes carbone
    if projection_panel is None:
        # Fonctionnement classique avec une seule WACI
        limits = carbon_limit(d, p)
        cap = limits[0]

        add(
            wi,
            a[CI].to_numpy(),
            hi=cap
        )

    else:
        # Calcul d'un plafond pour chaque année
        limits = carbon_limit(
            d,
            p,
            projection_panel=projection_panel,
            scenario=scenario
        )

        projected = projection_panel.loc[
            projection_panel['scenario'].eq(scenario)
        ].copy()

        if projected.empty:
            raise ValueError(
                f'Scénario introuvable : {scenario}'
            )

        # Vérification de l'unicité entreprise/année
        if projected.duplicated(
            ['id', 'year_offset']
        ).any():
            raise ValueError(
                'Doublons dans les projections annuelles.'
            )

        # On ajoute une contrainte WACI pour chaque année
        for year_offset, block in projected.groupby(
            'year_offset',
            sort=True
        ):

            # Clé utilisée dans le dictionnaire des plafonds
            year_values = block['year'].dropna()

            if year_values.empty:
                year_key = int(year_offset)
            else:
                possible_year = int(year_values.iloc[0])

                if possible_year in limits:
                    year_key = possible_year
                else:
                    year_key = int(year_offset)

            if year_key not in limits:
                raise ValueError(
                    f'Plafond WACI absent pour {year_key}.'
                )

            # Association : id de l'entreprise -> intensité de l'année
            ci_by_id = block.set_index('id')[CI]

            # Réordonne les intensités dans le même ordre que les candidats
            ci_year = a['id'].map(ci_by_id)

            if ci_year.isna().any():
                missing_ids = a.loc[
                    ci_year.isna(),
                    'id'
                ].tolist()

                raise ValueError(
                    f'Intensité manquante pour {year_key} : '
                    + ', '.join(map(str, missing_ids))
                )

            ci_year = pd.to_numeric(
                ci_year,
                errors='raise'
            )

            if not np.isfinite(ci_year).all() or ci_year.lt(0).any():
                raise ValueError(
                    f"Intensités invalides pour l'année {year_key}.")

            # Contrainte :
            # somme_i (poids_i * intensité_i_année)
            # <= plafond WACI de l'année
            add(
                wi,
                ci_year.to_numpy(),
                hi=float(limits[year_key])
            )

    # On impose la contrainte de taxonomie minimale pour le portefeuille
    add(wi, a['taxonomy'].fillna(0), lo=p['taxonomy_min'])
    add(wi, a['taxonomy'].notna().astype(float), lo=p['taxonomy_coverage_min'])

    # On impose la contrainte sur le coeur climatique pour le portefeuille :
    # le poids total des entreprises appartenant au coeur climatique doit être compris entre core_min et core_max.
    add(wi, a['core'].astype(float), p['core_min'], p['core_max'])

    # Pour chaque dimension de diversification (secteur, pays, région), on impose que le poids total des entreprises appartenant à un même groupe
    # ne dépasse pas la limite maximale définie dans les paramètres.
    for col in ['sector', 'country', 'region']:
        for _, idx in a.groupby(col).groups.items():
            add(list(idx), 1, hi=p['max_'+col])

    # On fait ici le lien entre les variables binaires de sélection d'entreprise et les variables binaires de présence de groupe.
    # Si une entreprise est sélectionnée (zi = 1), alors le groupe auquel elle appartient doit être présent (y = 1).
    # Inversement, si une entreprise n'est pas sélectionnée (zi = 0), le groupe peut être présent ou non.
    for j, (col, value) in enumerate(groups):
        idx = np.flatnonzero(a[col].eq(value)); y = 2*n+j
        add(np.r_[n+idx, y], np.r_[np.ones(len(idx)), -len(idx)], hi=0)
        add(np.r_[n+idx, y], np.r_[np.ones(len(idx)), -1], lo=0)

    # On impose un nombre minimum de secteurs et de régions dans le portefeuille.
    for col, minimum in [('sector', p['min_sectors']), ('region', p['min_regions'])]:
        add([2*n+j for j, (c, _) in enumerate(groups) if c == col], 1, lo=minimum)


    # On définit maintenant le score à maximiser
    # Le solveur milp minimise une fonction. On lui donne donc les scores avec un signe négatif pour qu’il maximise le score total du portefeuille.
    objective = np.zeros(size); objective[:n] = -a['objective_score']
    if tracking_cap is not None:
        tracking = tracking_error_matrix(d, p)
        benchmark = tracking.to_numpy() @ d['benchmark_weight'].to_numpy()
        exposures = tracking[a['id'].tolist()].to_numpy()

    deadline = monotonic() + p['time_limit']
    while True:
        remaining_time = deadline - monotonic()
        if remaining_time <= 0:
            raise RuntimeError('Temps solveur épuisé avant validation du portefeuille.')
        res = milp(objective, integrality=integrality, bounds=Bounds(lower, upper),
                   constraints=LinearConstraint(np.array(rows), lbs, ubs),
                   options={'time_limit': remaining_time, 'mip_rel_gap': p['mip_rel_gap']})
        if res.status != 0:
            raise RuntimeError(f'Optimisation non certifiée (statut {res.status}) : {res.message}. '
                               'Consulter diagnostic_candidats.csv et les limites configurées.')
        if tracking_cap is None:
            break
        active = exposures @ res.x[:n] - benchmark
        tracking_error = np.linalg.norm(active)
        if tracking_error <= tracking_cap + 1e-7:
            break
        # Toute solution de norme <= plafond vérifie sa projection sur cette direction.
        direction = active / tracking_error
        coefficients = direction @ exposures
        rhs = tracking_cap + direction @ benchmark
        scale = np.max(np.abs(coefficients))
        if scale == 0:
            raise RuntimeError('Tracking error incompressible au-dessus du plafond.')
        add(wi, coefficients / scale, hi=rhs / scale)


    weights = pd.Series(res.x[:n], index=a.id)
    result = d.copy(); result['weight_date2'] = result.id.map(weights).fillna(0.)
    result['weight_date2'] = result['weight_date2'].mask(result['weight_date2'].abs() < 1e-9, 0.)
    return result, {'message': str(res.message), 'mip_gap': float(res.mip_gap),
                    'objective_value': float(-res.fun), 'carbon_limits': limits, 'scenario': scenario}


# On vérifie ensuite que le portefeuille final respecte bien toutes les contraintes imposées.

    # Fonction permettant de vérier qu'une contrainte est respectée.
    # Elle prend en entrée le nom de la contrainte, la valeur calculée, ainsi que les bornes inférieure et supérieure.
def audit_constraints(
    d,
    p,
    projection_panel=None,
    scenario=DEFAULT_SCENARIO
):
    """
    Vérifie les contraintes du portefeuille, notamment
    les contraintes WACI pour chaque année simulée.
    """

    if projection_panel is not None:
        projection_panel = prepare_carbon_panel(d, p, projection_panel, scenario)
    w = pd.to_numeric(d['weight_date2'], errors='raise')
    if not np.isfinite(w).all():
        raise ValueError('Poids du portefeuille absents ou infinis.')
    held = w > 1e-7
    rows = []

    def check(
        name,
        value,
        lo=-np.inf,
        hi=np.inf
    ):
        """
        Ajoute une contrainte au tableau de contrôle.
        """

        value = float(value)

        rows.append({
            'contrainte': name,
            'valeur': value,
            'minimum': lo,
            'maximum': hi,
            'respectee': bool(
                np.isfinite(value) and
                lo - 1e-7
                <= value
                <= hi + 1e-7
            )
        })

    # Contraintes générales
    check(
        'Somme poids',
        w.sum(),
        1,
        1
    )

    check(
        'Nombre positions',
        held.sum(),
        p['n_positions'],
        p['n_positions']
    )

    if held.any():
        check(
            'Poids minimum détenu',
            w.loc[held].min(),
            p['min_weight']
        )
    else:
        check(
            'Poids minimum détenu',
            0,
            p['min_weight']
        )

    check(
        'Poids maximum',
        w.max(),
        hi=p['max_weight']
    )

    check(
        'Long only',
        w.min(),
        0
    )

    check(
        'Poids non admissibles',
        w.loc[~d['admissible']].sum(),
        0,
        0
    )

    turnover_cap = p.get('max_turnover')
    liquidity_active = p.get('max_adv_participation') is not None
    if turnover_cap is not None or liquidity_active:
        trades = (w - d['weight_date1']).abs()
    if turnover_cap is not None:
        check('Turnover depuis Date 1', trades.sum() / 2, hi=turnover_cap)
    if p.get('max_tracking_error') is not None:
        tracking = tracking_error_matrix(d, p).to_numpy()
        active_weights = (w - d['benchmark_weight']).to_numpy()
        check('Tracking error annualisée', np.linalg.norm(tracking @ active_weights), hi=p['max_tracking_error'])
    if liquidity_active:
        excess = trades - liquidity_capacity(d, p)
        check('Liquidité, dépassement maximal en fraction de l’encours', max(0., excess.max()), hi=0)

    # ==========================================================
    # Contrôles WACI
    # ==========================================================

    if projection_panel is None:

        # Contrôle de compatibilité avec l'ancien fonctionnement
        benchmark_waci = float(
            d['benchmark_weight'] @ d[CI]
        )

        current_limit = carbon_limit(d, p)[0]

        check(
            'WACI S1–2 actuelle',
            w @ d[CI],
            hi=current_limit
        )

    else:

        required = {
            'id',
            'scenario',
            'year_offset',
            'year',
            CI
        }

        missing = required - set(projection_panel.columns)

        if missing:
            raise ValueError(
                'Colonnes absentes de projection_panel : '
                f'{sorted(missing)}'
            )

        projected = projection_panel.loc[
            projection_panel['scenario'].eq(scenario)
        ].copy()

        if projected.empty:
            raise ValueError(
                f'Scénario introuvable : {scenario}'
            )

        if projected.duplicated(
            ['id', 'year_offset']
        ).any():
            raise ValueError(
                'Doublons dans projection_panel pour '
                'une entreprise et une année.'
            )

        # On recalcule les plafonds annuels
        carbon_limits = carbon_limit(
            d,
            p,
            projection_panel=projection_panel,
            scenario=scenario
        )

        # Une contrainte WACI est contrôlée par année
        for year_offset, block in projected.groupby(
            'year_offset',
            sort=True
        ):

            # Identification de la clé du dictionnaire carbon_limits
            year_values = block['year'].dropna()

            if year_values.empty:
                year_key = int(year_offset)
            else:
                possible_year = int(
                    year_values.iloc[0]
                )

                if possible_year in carbon_limits:
                    year_key = possible_year
                else:
                    year_key = int(year_offset)

            if year_key not in carbon_limits:
                raise ValueError(
                    f'Plafond WACI absent pour {year_key}.'
                )

            # Intensité simulée de chaque entreprise
            ci_by_id = block.set_index('id')[CI]

            # Réorganisation selon l'ordre des lignes de d
            ci_year = d['id'].map(ci_by_id)

            if ci_year.isna().any():
                missing_ids = d.loc[
                    ci_year.isna(),
                    'id'
                ].tolist()

                raise ValueError(
                    f'Intensités manquantes pour {year_key} : '
                    + ', '.join(map(str, missing_ids))
                )

            ci_year = pd.to_numeric(
                ci_year,
                errors='raise'
            )

            # WACI du portefeuille pour l'année considérée
            portfolio_waci = float(
                w @ ci_year
            )

            # Plafond annuel calculé précédemment
            annual_limit = float(
                carbon_limits[year_key]
            )

            check(
                f'WACI S1–2 année {year_key}',
                portfolio_waci,
                hi=annual_limit
            )

    # Autres contraintes environnementales
    check(
        'Taxonomie borne basse',
        w @ d['taxonomy'].fillna(0),
        p['taxonomy_min']
    )

    check(
        'Couverture taxonomie',
        w @ d['taxonomy'].notna(),
        p['taxonomy_coverage_min']
    )

    check(
        'Cœur climatique',
        w @ d['core'],
        p['core_min'],
        p['core_max']
    )

    # Contraintes de diversification
    for col in ['sector', 'country', 'region']:

        for group, exposure in (
            d.groupby(col)['weight_date2'].sum().items()
        ):
            check(
                f'{col}: {group}',
                exposure,
                hi=p[f'max_{col}']
            )

    check(
        'Nombre secteurs',
        d.loc[held, 'sector'].nunique(),
        p['min_sectors']
    )

    check(
        'Nombre régions',
        d.loc[held, 'region'].nunique(),
        p['min_regions']
    )

    checks = pd.DataFrame(rows)

    if not checks['respectee'].all():

        failed = checks.loc[
            ~checks['respectee'],
            'contrainte'
        ].tolist()

        raise RuntimeError(
            'Échec contrôle indépendant : '
            + ', '.join(failed)
        )

    return checks


# Cette fonction calcule les indicateurs du benchmark, du portefeuille initial (Date 1) et du portefeuille optimisé (Date 2),
# puis les regroupe dans un tableau pour les comparer.

def portfolio_metrics(d, p=None):
    rows = []
    for label, col in [('Benchmark', 'benchmark_weight'), ('Date 1', 'weight_date1'), ('Date 2', 'weight_date2')]:
        w = d[col]; known = d.return_12m_pct.notna(); coverage = float(w @ known)
        rows.append({'allocation': label,
                     'positions': int((w > 1e-7).sum()),
                     'waci_s12': w @ d[CI],
                     'taxonomy_lower_bound': w @ d.taxonomy.fillna(0),
                     'core_weight': w @ d.core,
                     'esg_score95_lower_bound': w @ d.esg_score_95.fillna(0),
                     'final_score100_lower_bound': w @ d.final_score_100.fillna(0),
                     'esg_coverage': w @ d.esg_score_95.notna(),
                     'return_coverage': coverage,
                     'historical_return_pct': float(w @ d.return_12m_pct.fillna(0)) if coverage >= 1-1e-9 else np.nan})

    result = pd.DataFrame(rows).set_index('allocation')
    result['historical_active_return_pp'] = result.historical_return_pct - result.loc['Benchmark', 'historical_return_pct']
    result['turnover_vs_date1'] = [
        (d[col] - d['weight_date1']).abs().sum() / 2
        for col in ['benchmark_weight', 'weight_date1', 'weight_date2']
    ]
    if p and p.get('returns_history'):
        matrix = tracking_error_matrix(d, p).to_numpy()
        active_weights = d[['benchmark_weight', 'weight_date1', 'weight_date2']].sub(d['benchmark_weight'], axis=0)
        result['tracking_error_annualized'] = np.linalg.norm(matrix @ active_weights.to_numpy(), axis=0)
    return result


# Cette fonction compare les allocations de Date 1 et Date 2, en calculant les contributions en points de pourcentage,
# les décisions d'achat ou de vente, ainsi que les raisons de sélection ou de rejet des entreprises.
def compare_allocations(d, metrics, p):

    c = pd.DataFrame(index=d.index)

    columns = [
        'id', 'name',
        'sector', 'country', 'region',
        'core',
        'benchmark_weight', 'weight_date1', 'weight_date2',
        'return_12m_pct'
    ]
    columns += [col for col in ('isin', 'yahoo_ticker', 'return_source') if col in d]

    for col in columns:
        c[col] = d[col]

    c['amount_date2_eur_m'] = c['weight_date2'] * p['aum_eur_m']
    c['delta_benchmark'] = c['weight_date2'] - c['benchmark_weight']
    c['delta_weight'] = c['weight_date2'] - c['weight_date1']
    c['trade_eur_m'] = c['delta_weight'] * p['aum_eur_m']
    if p.get('max_adv_participation') is not None:
        c['adv_eur_m'] = pd.to_numeric(d['adv_eur_m'], errors='raise')
        c['trade_capacity_eur_m'] = liquidity_capacity(d, p) * p['aum_eur_m']
        daily_capacity = c['adv_eur_m'] * p['max_adv_participation']
        c['execution_days'] = (c['trade_eur_m'].abs() / daily_capacity.where(daily_capacity.gt(0))).where(
            c['trade_eur_m'].abs() > 1e-7, 0.
        )

    c['contribution_ecart_rendement_benchmark'] = (
        c['delta_benchmark'] * c['return_12m_pct']
    )
    c['contribution_ecart_rendement_date1'] = (
        c['delta_weight'] * c['return_12m_pct']
    )

    # Ici, on calcule la contribution de chaque entreprise au rendement final par rapport au benchmark, en multipliant la variation de poids par le rendement rétrospectif.
    rb = metrics.loc['Benchmark', 'historical_return_pct']
    c['change_vs_benchmark_pp'] = (
        c['delta_weight'] * (c['return_12m_pct'] - rb)
    )

    return c


def _save_plot(fig, output, filename, show=False):
    """Enregistre la figure et retourne son chemin ; affichage optionnel."""
    output = Path(output)
    output.mkdir(parents=True, exist_ok=True)
    path = output / filename
    if not getattr(fig, '_layout_prepared', False):
        fig.tight_layout()
    fig.savefig(path, dpi=170, bbox_inches='tight')
    if show:
        plt.show()
    plt.close(fig)
    return path


def plot_weights(c, output, show=False):
    """Poids Date 2, colorés selon la poche, en pourcentage."""
    held = c.loc[c.weight_date2 > 1e-7].sort_values('weight_date2')
    fig, ax = plt.subplots(figsize=(11, max(5, len(held)*.30)))
    bars = ax.barh(held['name'], held.weight_date2*100,
                   color=np.where(held.core, '#16836b', '#d99c30'))
    ax.bar_label(bars, fmt='%.2f', padding=3, fontsize=8)
    ax.set(xlabel='Poids (%)', title='GreenInvestment — Date 2\nVert : cœur climatique ; or : complémentaire')
    ax.margins(x=.16)
    return _save_plot(fig, output, 'poids_date2.png', show)


def plot_exposures(c, output, dimension='sector', show=False):
    """Compare les poids du benchmark, de Date 1 et de Date 2."""
    if dimension not in ['sector', 'country', 'region']:
        raise ValueError('Dimension attendue : sector, country ou region.')
    exp = c.groupby(dimension)[['benchmark_weight', 'weight_date1', 'weight_date2']].sum()
    exp = exp.sort_values('weight_date2')*100
    exp.columns = ['Benchmark', 'Date 1', 'Date 2']
    ax = exp.plot.barh(figsize=(11, max(5, len(exp)*.5)),
                      color=['#a8b2bd', '#426ba2', '#16836b'])
    ax.set(xlabel='Poids (%)', ylabel='', title='GreenInvestment — '+dimension)
    return _save_plot(ax.figure, output, 'exposition_'+dimension+'.png', show)


def plot_metrics(metrics, output, show=False):
    """Score final /100 et indicateurs disponibles dans portfolio_metrics."""
    specs = [
        ('final_score100_lower_bound', 'Score final pondéré /100 — borne basse', 1),
        ('waci_s12', 'WACI S1–2 (tCO₂e/M€ de CA)', 1),
        ('taxonomy_lower_bound', 'Taxonomie — borne basse (%)', 100),
        ('core_weight', 'Cœur climatique (%)', 100),
        ('historical_return_pct', 'Rendement 12 mois rétrospectif (%)', 1),
        ('historical_active_return_pp', 'Écart de rendement au benchmark (points)', 1)]
    fig, axes = plt.subplots(2, 3, figsize=(16, 9))
    for ax, (col, label, factor) in zip(axes.flat, specs):
        values = metrics[col]*factor
        bars = ax.bar(metrics.index, values, color=['#a8b2bd', '#426ba2', '#16836b'])
        ax.bar_label(bars, labels=[f'{v:.2f}' if np.isfinite(v) else 'N/D' for v in values], padding=4)
        ax.axhline(0, color='#555555', linewidth=.6)
        ax.set_title(label, fontsize=11)
        finite = values[np.isfinite(values)]
        low = min(0., float(finite.min())) if len(finite) else 0.
        high = max(0., float(finite.max())) if len(finite) else 1.
        pad = max(high-low, 1.)*.18
        ax.set_ylim(low-pad if low < 0 else 0., high+pad)
    fig.suptitle('GreenInvestment — comparaison des allocations', fontsize=15)
    return _save_plot(fig, output, 'comparaison_indicateurs.png', show)

def plot_extrapolated_evolutions(
    panel,
    output,
    scenario=DEFAULT_SCENARIO,
    ids=None,
    show=False
):
    """
    Trace l'évolution du CA, du scope 1 et du scope 2.

    Parameters
    ----------
    panel : DataFrame
        Résultat de extrapolate_company_data().

    output : str ou Path
        Dossier dans lequel enregistrer la figure.

    scenario : str
        Scénario utilisé pour le graphique.

    ids : list, optional
        Liste d'identifiants à afficher.
        Si None, on trace la moyenne de toutes les entreprises.

    show : bool
        Affiche la figure si True.
    """

    required = {
        'id',
        'scenario',
        'year_offset',
        'scope1_tco2e',
        'scope2_tco2e',
        'revenue_eur_m'
    }

    missing = required - set(panel.columns)

    if missing:
        raise ValueError(
            f'Colonnes absentes du panel : {sorted(missing)}'
        )

    data = panel.loc[
        panel['scenario'].eq(scenario)
    ].copy()

    if data.empty:
        raise ValueError(
            f'Le scénario {scenario!r} est introuvable.'
        )

    if ids is not None:
        if isinstance(ids, str):
            ids = [ids]
        absent = set(ids) - set(data.id)
        if absent:
            raise ValueError(f'Identifiants inconnus : {sorted(absent)}')
        data = data.loc[data['id'].isin(ids)]

        if data.empty:
            raise ValueError(
                'Aucune entreprise correspondant aux identifiants fournis.'
            )

    # Si aucune entreprise n'est spécifiée,
    # on trace l'évolution moyenne de l'univers.
    aggregate = ids is None

    if aggregate:
        plot_data = (
            data.groupby('year_offset', as_index=False)[
                [
                    'scope1_tco2e',
                    'scope2_tco2e',
                    'revenue_eur_m'
                ]
            ]
            .mean()
            .sort_values('year_offset')
        )

        x = plot_data['year_offset']

    else:
        plot_data = data.sort_values(
            ['id', 'year_offset']
        )

        x = None

    fig, axes = plt.subplots(
        nrows=1,
        ncols=3,
        figsize=(18, 6),
        sharex=True
    )

    variables = [
        (
            'revenue_eur_m',
            'Chiffre d’affaires',
            'CA (millions €)',
            '#426ba2'
        ),
        (
            'scope1_tco2e',
            'Scope 1',
            'Scope 1 (tCO₂e)',
            '#c44e52'
        ),
        (
            'scope2_tco2e',
            'Scope 2',
            'Scope 2 (tCO₂e)',
            '#55a868'
        )
    ]

    for ax, (column, title, ylabel, color) in zip(
        axes,
        variables
    ):

        if aggregate:
            ax.plot(
                x,
                plot_data[column],
                color=color,
                linewidth=2.5,
                marker='o',
                markersize=4,
                label='Moyenne de l’univers'
            )

        else:
            for company_id, group in plot_data.groupby('id'):
                ax.plot(
                    group['year_offset'],
                    group[column],
                    linewidth=1.5,
                    alpha=.8,
                    label=str(company_id)
                )

        # Ligne verticale correspondant à Date 2
        ax.axvline(
            0,
            color='black',
            linestyle='--',
            linewidth=.9,
            label='Date 2'
        )

        ax.set_title(
            f'{title}\nScénario : {scenario}',
            fontsize=11
        )

        ax.set_xlabel(
            'Années par rapport à Date 2'
        )

        ax.set_ylabel(ylabel)
        ax.grid(alpha=.25)

        # Différenciation graphique du passé et du futur
        ax.axvspan(
            x.min() if aggregate else plot_data['year_offset'].min(),
            0,
            color='#eeeeee',
            alpha=.5
        )

        if aggregate or len(ids) <= 10:
            ax.legend(
                fontsize=8,
                loc='best'
            )

    fig.suptitle(
        'GreenInvestment — évolution simulée des données carbone et du CA',
        fontsize=15
    )

    fig.text(
        0.5,
        0.01,
        'Zone grisée : passé reconstitué | Zone blanche : futur projeté',
        ha='center',
        fontsize=9
    )

    fig.tight_layout(
        rect=[0, 0.04, 1, 0.92]
    )

    fig._layout_prepared = True
    suffix = 'univers' if ids is None else '_'.join(map(str, ids))
    suffix = re.sub(r'[^\w-]+', '_', scenario + '_' + suffix)
    return _save_plot(
        fig,
        output,
        'evolution_scope_ca_' + suffix + '.png',
        show
    )


REVIEW_NOTES = [
    "Le classeur Entreprises définit l'univers et les ISIN. Le classement ESG historique complète la région, le score ESG, le filtre d'admissibilité, les CapEx verts, le plan de transition et la variation d'émissions sur cinq ans. Le rapprochement utilise le nom et le pays. L'ID historique relie les poids de Date 1.",
    "Les poids du benchmark sont renormalisés à 100 % sur les entreprises retenues dans le classeur. benchmark_weight_pct conserve les poids avant renormalisation.",
    "Le score incorpore 95 points ESG et 5 points de rendement. Le champ Rendement (%) du classeur doit couvrir la période Date 1–Date 2 et tout l'univers pour être utilisé. Si la couverture est incomplète, le modèle utilise les rendements illustratifs du classement ESG pour tout l'univers. La colonne return_source indique la source retenue.",
    "L'intensité de référence est recalculée avec les scopes 1 et 2 et le chiffre d’affaires. ci_provided_source conserve la valeur du classement ESG historique.",
    "Les poids Date 2 sont constants sur toutes les années contraintes. Le passé est un test rétrospectif simulé du portefeuille choisi aujourd'hui, pas son historique réel.",
    "carbon_start_offset=None impose toutes les années disponibles ; 0 limite les contraintes à Date 2 et au futur. Ce choix change la date de départ du plafond récursif.",
    "La règle porte sur le plafond précédent : elle ne garantit pas une baisse de 7 % du WACI effectivement atteint si celui-ci était déjà bien inférieur au plafond.",
    "previous_waci désigne la WACI réalisée en année -1. base_waci se rapporte à l'année -years_since_base. Les deux limites sont prises en compte conjointement.",
    "Le périmètre de la variation sur cinq ans est supposé comparable aux scopes 1 et 2. Les deux scopes suivent le même taux ; les CA passé et futur sont des hypothèses.",
    "Le modèle conserve le filtre ESG historique et vérifie les indicateurs d’exclusion du nouveau classeur ainsi que le seuil de 5 % du chiffre d’affaires lié au tabac.",
    "Le turnover vaut la moitié de la somme des écarts absolus de poids entre Date 1 et Date 2, sorties comprises. Les poids Date 1 représentent les positions avant transaction.",
    "La tracking error est l'écart-type échantillonnal annualisé des rendements actifs à poids constants, calculé sur un historique commun à tout le benchmark.",
    "La liquidité borne chaque achat ou vente par le volume quotidien moyen négocié (ADV) multiplié par le taux de participation et le nombre de séances. Une ligne détenue exige un ADV renseigné. Un nouveau titre sans ADV a une capacité d'achat nulle.",
    "Aucune hypothèse ni limite n'est assouplie automatiquement si l'optimisation est impossible."
]


def annual_waci_table(d, p, panel, scenario=DEFAULT_SCENARIO):
    """Rapport annuel à poids constants et plafond du scénario choisi."""
    selected = prepare_carbon_panel(d, p, panel, scenario)
    limits = carbon_limit(d, p, selected, scenario)
    rows = []
    for offset, block in selected.groupby('year_offset', sort=True):
        key = int(block.year.iloc[0]) if block.year.notna().all() else int(offset)
        intensity = d.id.map(block.set_index('id')[CI]).to_numpy(float)
        row = {'year_offset': int(offset), 'annee': key, 'scenario': scenario, 'waci_max': limits[key]}
        for name, col in [('benchmark', 'benchmark_weight'), ('date1', 'weight_date1'), ('date2', 'weight_date2')]:
            row['waci_'+name] = float(d[col].to_numpy(float) @ intensity)
        row['respectee'] = row['waci_date2'] <= limits[key]+1e-7
        rows.append(row)
    return pd.DataFrame(rows)


def plot_annual_waci(table, output):
    """Trace le WACI simulé des allocations et les plafonds réellement imposés."""
    fig, ax = plt.subplots(figsize=(11, 6))
    for col, label, color in [('waci_benchmark', 'Benchmark', '#88939c'), ('waci_date1', 'Date 1', '#426ba2'), ('waci_date2', 'Date 2', '#16836b'), ('waci_max', 'Plafond imposé', '#111111')]:
        ax.plot(table.annee, table[col], '--' if col=='waci_max' else '-', label=label, color=color, marker='o', markersize=3)
    ax.set(xlabel='Année (relative à Date 2 si non datée)', ylabel='WACI (tCO2e / M€ de CA)', title='GreenInvestment — WACI simulé à poids constants')
    ax.grid(alpha=.2)
    ax.legend()
    return _save_plot(fig, output, 'waci_annuel.png')

def parse_args(argv=None):
    parser = argparse.ArgumentParser(description='Construit le portefeuille GreenInvestment.')
    parser.add_argument('--universe', type=Path, default=universe_path, help='Classeur des entreprises.')
    parser.add_argument('--esg-reference', type=Path, default=reference_path, help='Classement ESG complémentaire.')
    parser.add_argument('--date1', type=Path, default=date1_path, help='Classeur des poids initiaux.')
    parser.add_argument('--output-dir', type=Path, default=output_dir, help='Dossier des rapports et des graphiques.')
    parser.add_argument('--max-turnover', type=float, help='Plafond de turnover depuis Date 1, en décimal.')
    parser.add_argument('--max-tracking-error', type=float, help='Plafond de tracking error annualisée, en décimal.')
    parser.add_argument('--returns-history', type=Path, help='CSV avec une colonne date (AAAA-MM-JJ) et une colonne par ID ou ISIN. Rendements décimaux de fréquence régulière dans une même devise.')
    parser.add_argument('--returns-per-year', type=int, help='Nombre de périodes par an. Par défaut, 252.')
    parser.add_argument('--adv-file', type=Path, help='CSV avec id (ID ou ISIN) et adv_eur_m (volume quotidien moyen négocié en millions d’euros).')
    parser.add_argument('--max-adv-participation', type=float, help='Fraction maximale du volume quotidien moyen négocié par séance, en décimal.')
    parser.add_argument('--liquidity-days', type=int, help='Nombre de séances pour le rééquilibrage. Par défaut, 5.')
    return parser.parse_args(argv)


def main(argv=None):
    args = parse_args(argv)
    p = PARAMETRES | {
        key: value for key, value in vars(args).items()
        if key in PARAMETRES and value is not None
    }
    validate_parameters(p)

    universe = load_data(args.universe, args.date1, p, esg_path=args.esg_reference)
    candidates = prepare_candidates(universe, p)
    panel = extrapolate_company_data(universe)
    output = args.output_dir.resolve()
    output.mkdir(parents=True, exist_ok=True)
    candidates.to_csv(output / 'diagnostic_candidats.csv', index=False)

    result, solver = optimize_portfolio(candidates, p, panel, scenario=DEFAULT_SCENARIO)
    checks = audit_constraints(result, p, panel, scenario=DEFAULT_SCENARIO)
    metrics = portfolio_metrics(result, p)
    comparison = compare_allocations(result, metrics, p)
    annual_waci = annual_waci_table(result, p, panel, scenario=DEFAULT_SCENARIO)

    holdings = result.loc[result['weight_date2'].gt(1e-7)].sort_values('weight_date2', ascending=False).copy()
    holdings['weight_pct'] = holdings['weight_date2'] * 100
    holdings['amount_eur_m'] = holdings['weight_date2'] * p['aum_eur_m']
    identifiers = ['id'] + [col for col in ('isin', 'yahoo_ticker') if col in holdings]
    holdings = holdings[identifiers + [
        'name', 'sector', 'country', 'region', 'weight_pct', 'amount_eur_m',
        'esg_score_95', 'return_score_5', 'final_score_100', 'core',
    ]]

    plot_weights(comparison, output)
    for dimension in ('sector', 'country', 'region'):
        plot_exposures(comparison, output, dimension)
    plot_metrics(metrics, output)
    plot_annual_waci(annual_waci, output)
    plot_extrapolated_evolutions(panel, output, scenario=DEFAULT_SCENARIO)
    available_ids = set(universe['id'])
    examples = [company for company in ('edf', 'apple', 'orange') if company in available_ids]
    if examples:
        plot_extrapolated_evolutions(panel, output, scenario=DEFAULT_SCENARIO, ids=examples)

    parameters = {
        **p,
        'universe_file': args.universe.name,
        'esg_reference': args.esg_reference.name,
        'date1_file': args.date1.name,
        'benchmark_raw_weight_pct': float(universe['benchmark_weight_pct'].sum()),
        'projection': PROJECTION,
    }
    if 'return_source' in universe:
        parameters['return_source'] = universe['return_source'].iat[0]
    settings = pd.DataFrame([
        {'parametre': key, 'valeur': json.dumps(value, ensure_ascii=False, default=str)}
        for key, value in parameters.items()
    ])
    limits = pd.DataFrame(solver['carbon_limits'].items(), columns=['annee', 'waci_max'])
    excel_path = output / 'GreenInvestment_resultats.xlsx'
    with pd.ExcelWriter(excel_path, engine='openpyxl') as writer:
        for sheet, frame in {
            'Projections': panel,
            'Plafonds_WACI': limits,
            'WACI_annuel': annual_waci,
            'Parametres': settings,
            'Notes_methodologiques': pd.DataFrame({'note': REVIEW_NOTES}),
            'Portefeuille_Date2': holdings,
            'Comparaison': comparison,
            'Indicateurs': metrics,
            'Controles': checks,
            'Audit_candidats': candidates,
        }.items():
            frame.to_excel(writer, sheet_name=sheet, index=sheet == 'Indicateurs')

    export_dir = output.parent / 'Green_Investment' if output == output_dir else output
    export_dir.mkdir(parents=True, exist_ok=True)
    metrics.to_excel(export_dir / 'portfolio_metrics.xlsx', sheet_name='Indicateurs', engine='openpyxl')
    comparison.to_excel(export_dir / 'compare_allocations.xlsx', sheet_name='Comparaison', index=False, engine='openpyxl')

    print(f'Univers : {len(universe)} entreprises, {int(candidates.admissible.sum())} admissibles.')
    print(f'Portefeuille Date 2 : {len(holdings)} positions, {len(checks)} contrôles validés.')
    if 'return_source' in parameters:
        print(f'Source des rendements : {parameters["return_source"]}.')
    print(f'Rapport : {excel_path}')
    print(metrics.to_string())


if __name__ == '__main__':
    main()
