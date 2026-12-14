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
SPEC = {
    'int_s12': ('low', 'log', None), 'int_s123': ('low', 'log', None),
    'var_5y': ('low', 'bounds', (-50, 50)),
    'sbti': ('high', 'bounds', (0, 3)), 'netzero': ('low', 'bounds', (2030, 2070)),
    'itr_a': ('low', 'bounds', (1.5, 4)), 'itr_b': ('low', 'bounds', (1.5, 4)),
    'tpi': ('high', 'bounds', (0, 4)), 'plan': ('high', 'bounds', (0, 2)),
    'capex_vert': ('high', 'bounds', (0, 100)), 'tax_ca': ('high', 'bounds', (0, 100)),
    'tax_capex': ('high', 'bounds', (0, 100)), 'fossil_total': ('low', 'bounds', (0, 100)),
    'expansion_any': ('low', 'bounds', (0, 1)),
    'eau_prelev': ('low', 'log', None), 'eau_stress': ('low', 'bounds', (0, 100)),
    'eau_controv': ('low', 'bounds', (0, 5)), 'droits_eng': ('high', 'bounds', (0, 3)),
    'droits_controv': ('low', 'bounds', (0, 5)), 'tabac': ('low', 'bounds', (0, 100)),
    'ungc_proc': ('low', 'bounds', (0, 1)), 'ungc_viol': ('low', 'bounds', (0, 1)),
    'gravite': ('low', 'bounds', (0, 5)), 'maturite': ('high', 'bounds', (0, 1)),
}
PCT = set('var_5y capex_vert tax_ca tax_capex charbon petrole gaz elec_fossile eau_stress tabac'.split())
BIN = set('explo exp_charbon gogel ungc_viol ungc_proc armes pab'.split())
VALID = {c: (0, 100) for c in PCT}
VALID.update({c: (0, 1) for c in BIN})
VALID.update({'var_5y': (-100, np.inf), 'int_s12': (0, np.inf), 'int_s123': (0, np.inf),
              'eau_prelev': (0, np.inf), 'netzero': (1900, 2200), 'itr_a': (0, np.inf),
              'itr_b': (0, np.inf), 'tpi': (0, 4), 'plan': (0, 2), 'eau_controv': (0, 5),
              'droits_eng': (0, 3), 'droits_controv': (0, 5), 'controv_max': (0, 5),
              'controv_sev': (0, 5), 'controv_nb': (0, np.inf), 'maturite': (0, 1)})
NA_TOKENS = {'n/a', 'non applicable', 'not applicable', 'sans objet'}
MISSING_TOKENS = {'', 'nan', 'na', 'nd', 'n.d.', 'non disponible', 'not available', '-', '—'}


def norm_text(v):
    return unicodedata.normalize('NFKC', str(v)).strip().casefold()


def isin_valide(s):
    if not isinstance(s, str) or not re.fullmatch(r'[A-Z]{2}[A-Z0-9]{9}[0-9]', s):
        return False
    digits = ''.join(str(ord(c)-55) if c.isalpha() else c for c in s)
    return sum(int(d)*2-9 if i % 2 and int(d)*2 > 9 else int(d)*2 if i % 2 else int(d)
               for i, d in enumerate(reversed(digits))) % 10 == 0


def numeric(v):
    if pd.isna(v):
        return np.nan
    if isinstance(v, str):
        v = v.strip().replace('\u202f', '').replace('\xa0', '').replace(' ', '')
        v = v.replace('−', '-').removesuffix('%').replace(',', '.')
    try:
        x = float(v)
        return x if np.isfinite(x) else np.nan
    except (ValueError, TypeError):
        return np.nan


def charger(chemin):
    with pd.ExcelFile(chemin, engine='openpyxl') as xf:
        brut = pd.read_excel(xf, sheet_name='Classement_362', keep_default_na=False)
        audit = pd.read_excel(xf, sheet_name='Audit_ISIN') if 'Audit_ISIN' in xf.sheet_names else None
    obligatoire = ['isin', 'nom', 'pays', 'secteur']
    manquants = [COL[c] for c in obligatoire if COL[c] not in brut]
    if manquants:
        raise ValueError(f'Colonnes d’identité manquantes : {manquants}')
    u = pd.DataFrame({c: brut[lib] if lib in brut else pd.Series(np.nan, index=brut.index)
                      for c, lib in COL.items()})
    for c in obligatoire:
        u[c] = u[c].replace('', np.nan).astype('string').str.strip()
    u['isin'] = u['isin'].str.upper()
    if u['isin'].isna().any() or u['isin'].duplicated().any():
        raise ValueError('ISIN absents ou dupliqués : corriger la base avant classement.')
    if u['nom'].isna().any():
        raise ValueError('Noms d’entreprise absents.')
    u['isin_valide'] = u['isin'].map(isin_valide)
    u['secteur'] = u['secteur'].replace('', pd.NA)
    u['statut_isin'] = 'Non contrôlé'
    if audit is not None and {'ISIN retenu', 'Statut du contrôle'} <= set(audit.columns):
        a = audit[['ISIN retenu', 'Statut du contrôle']].dropna().copy()
        a['ISIN retenu'] = a['ISIN retenu'].astype(str).str.strip().str.upper()
        a = a.groupby('ISIN retenu')['Statut du contrôle'].agg(lambda s: ' / '.join(sorted(set(map(str, s)))))
        u['statut_isin'] = u['isin'].map(a).fillna('Non contrôlé')
    # Excel stocke 12 % comme .12 lorsque le format de cellule est un vrai %.
    # On ne devine jamais l'unité d'un nombre non formaté.
    wb = load_workbook(chemin, read_only=True, data_only=True)
    ws = wb['Classement_362']
    positions = {cell.value: i for i, cell in enumerate(next(ws.iter_rows(min_row=1, max_row=1)))}
    for idx, row in enumerate(ws.iter_rows(min_row=2, max_row=len(brut)+1)):
        for c in PCT:
            j = positions.get(COL[c])
            if j is None or j >= len(row):
                continue
            cell = row[j]
            fmt = re.sub(r'"[^"]*"|\\.', '', cell.number_format or '')
            if '%' in fmt and isinstance(cell.value, (float, int)):
                u.at[idx, c] = cell.value * 100
    wb.close()
    absent = [c for c, lib in COL.items() if lib not in brut]
    return u, absent


def nettoyer(u):
    x = u.copy()
    erreurs = []
    etats = pd.DataFrame(index=x.index)
    for c in [*VALID, 'sbti']:
        original = x[c]
        norm = original.map(norm_text)
        vide = original.isna() | norm.isin(MISSING_TOKENS)
        na = norm.isin(NA_TOKENS)
        if c == 'sbti':
            v = norm.map(SBTI).astype(float)
            invalide = v.isna() & ~vide & ~na
        else:
            v = original.map(numeric).astype(float)
            lo, hi = VALID[c]
            invalide = (~v.between(lo, hi)) & ~vide & ~na
            if c in BIN:
                invalide |= v.notna() & ~v.isin([0, 1])
            if c == 'netzero':
                invalide |= v.notna() & (v % 1 != 0)
        for i in x.index[invalide]:
            erreurs.append({'isin': x.at[i, 'isin'], 'indicateur': c, 'valeur': str(original.at[i]),
                            'anomalie': 'Valeur invalide / non reconnue'})
        etats[c] = np.select([na, vide, invalide], ['NA non vérifié', 'Manquant', 'Invalide'], default='Observé')
        x[c] = v.mask(vide | na | invalide)
    # Contrôle de cohérence des deux périmètres d'émissions.
    incoh = x.int_s123.notna() & x.int_s12.notna() & (x.int_s123 < x.int_s12)
    for i in x.index[incoh]:
        erreurs.append({'isin': x.at[i, 'isin'], 'indicateur': 'int_s123', 'valeur': str(x.at[i, 'int_s123']),
                        'anomalie': 'Scope 1+2+3 inférieur à Scope 1+2 ; périmètre à vérifier'})
    x.loc[incoh, 'int_s123'] = np.nan
    etats.loc[incoh, 'int_s123'] = 'Invalide'
    for i in x.index[~x['isin_valide']]:
        erreurs.append({'isin': x.at[i, 'isin'], 'indicateur': 'isin', 'valeur': x.at[i, 'isin'],
                        'anomalie': 'Clé ISIN invalide : non classé'})
    return x, etats, pd.DataFrame(erreurs, columns=['isin', 'indicateur', 'valeur', 'anomalie'])


def deriver(x, fossil_mode='sum'):
    x = x.copy()
    f = x[['charbon', 'petrole', 'gaz', 'elec_fossile']]
    # Les catégories peuvent se recouper. Encadrement si toutes observées :
    # max <= exposition consolidée <= somme plafonnée. Le score central utilise
    # la borne haute (prudence); le scénario max teste le risque de double compte.
    x['fossil_min'] = f.max(axis=1).where(f.notna().all(axis=1))
    x['fossil_max'] = f.sum(axis=1, min_count=4).clip(upper=100)
    x['fossil_total'] = x['fossil_max' if fossil_mode == 'sum' else 'fossil_min']
    flags = x[['explo', 'exp_charbon', 'gogel']]
    x['expansion_any'] = pd.Series(np.nan, index=x.index)
    x.loc[flags.eq(1).any(axis=1), 'expansion_any'] = 1.
    x.loc[flags.eq(0).all(axis=1), 'expansion_any'] = 0.
    # Une seule enveloppe de controverses générales, pas de cumul des deux gravités.
    grav = x[['controv_max', 'controv_sev']]
    x['gravite'] = grav.max(axis=1)
    x['gravite_partielle'] = grav.notna().sum(axis=1).eq(1)
    return x


def normaliser(s, sens, mode, bornes):
    x = s.astype(float)
    if mode == 'log':
        x = np.log1p(x)
        lo, hi = x.quantile([.05, .95])
    else:
        lo, hi = bornes
    if not np.isfinite(lo) or not np.isfinite(hi):
        return pd.Series(np.nan, index=s.index)
    if hi <= lo:
        # Un indicateur relatif constant ne discrimine aucune entreprise.
        return pd.Series(50., index=s.index).where(s.notna())
    v = (x.clip(lo, hi) - lo)/(hi-lo)
    return 100 * (1-v if sens == 'low' else v)


def construire_notes(x, part_secteur=PART_SECTEUR):
    notes = pd.DataFrame(index=x.index)
    meta = {}
    for c, (sens, mode, bornes) in SPEC.items():
        s = x[c]
        # Exclure les identifiants invalides de l'univers de référence.
        s = s.where(x['isin_valide'])
        n_ref = int(x['isin_valide'].sum())
        cov = s.notna().sum()/n_ref if n_ref else 0.
        if cov < MIN_IND:
            meta[c] = (cov, False, 'Couverture univers insuffisante')
            continue
        n = normaliser(s, sens, mode, bornes)
        if mode == 'log' and part_secteur:
            for _, ids in x.groupby('secteur', dropna=True).groups.items():
                local = s.loc[ids]
                if local.notna().sum() >= MIN_SECTEUR and local.nunique() > 1:
                    q = np.log1p(local).quantile([.05, .95])
                    if q.iloc[1] > q.iloc[0]:
                        n.loc[ids] = (1-part_secteur)*n.loc[ids] + part_secteur*normaliser(local, sens, mode, bornes)
        if n.notna().any():
            notes[c] = n
            meta[c] = (cov, True, 'Retenu')
        else:
            meta[c] = (cov, False, 'Normalisation impossible')
    return notes, meta


def poids_indicateurs(notes, themes=THEMES):
    rows = []
    for t, groupes in GROUPES.items():
        p, _, wt = themes[t]
        total_g = sum(wg for wg, cs in groupes.values() if any(c in notes for c in cs))
        for g, (wg, cs) in groupes.items():
            total_c = sum(w for c, w in cs.items() if c in notes)
            for c, w in cs.items():
                nominal = wg*w
                effectif = (wg/total_g)*(w/total_c) if c in notes and total_g and total_c else 0.
                rows.append({'indicateur': c, 'theme': t, 'groupe': g, 'pilier': p,
                             'poids_theme_nominal': nominal, 'poids_theme_effectif': effectif,
                             'poids_ESG_nominal': nominal*wt*POIDS_PILIERS[p],
                             'poids_ESG_effectif': effectif*wt*POIDS_PILIERS[p]})
    return pd.DataFrame(rows).set_index('indicateur')


def imputer(notes, secteurs, q=Q_IMPUTATION):
    filled = notes.copy()
    methode = pd.DataFrame('Observé', index=notes.index, columns=notes.columns)
    for c in notes:
        s = notes[c]
        missing = s.isna()
        if q in (0., 1.):
            filled.loc[missing, c] = q*100
            methode.loc[missing, c] = 'Borne théorique'
            continue
        ref = s.quantile(q)
        filled.loc[missing, c] = ref
        methode.loc[missing, c] = f'Q{q:.0%} univers'
        for _, ids in secteurs.groupby(secteurs, dropna=True).groups.items():
            local = s.loc[ids]
            if local.notna().sum() >= MIN_SECTEUR:
                ii = local.index[local.isna()]
                filled.loc[ii, c] = local.quantile(q)
                methode.loc[ii, c] = f'Q{q:.0%} secteur'
    return filled, methode


def agreger(x, notes, filled, poids, themes=THEMES, eligible=None):
    scores = pd.DataFrame(index=x.index)
    couverture = pd.DataFrame(index=x.index)
    for t in themes:
        w = poids.loc[poids.theme.eq(t), 'poids_theme_effectif']
        w = w[w.gt(0)]
        wn = poids.loc[poids.theme.eq(t), 'poids_theme_nominal']
        # Couverture nominale : les indicateurs écartés ne disparaissent pas du dénominateur.
        obs = notes.reindex(columns=wn.index).notna().astype(float)
        couverture[t] = obs.mul(wn, axis=1).sum(axis=1)
        scores[t] = filled[w.index].mul(w, axis=1).sum(axis=1, min_count=len(w)) if len(w) else np.nan
    piliers = pd.DataFrame(index=x.index)
    for p in POIDS_PILIERS:
        w = pd.Series({t: wt for t, (pp, _, wt) in themes.items() if pp == p})
        piliers[p] = scores[w.index].mul(w, axis=1).sum(axis=1, min_count=len(w))
        couverture[p] = couverture[w.index].mul(w, axis=1).sum(axis=1)
    wp = pd.Series(POIDS_PILIERS)
    couverture['ESG'] = couverture[wp.index].mul(wp, axis=1).sum(axis=1)
    final = piliers[wp.index].mul(wp, axis=1).sum(axis=1, min_count=3)
    if eligible is None:
        eligible = (couverture[wp.index].ge(MIN_PILIER).all(axis=1) &
                    couverture.ESG.ge(MIN_GLOBAL) & x['isin_valide'] & final.notna())
    return scores, piliers, final.where(eligible), couverture, eligible


def calculer(x, themes=THEMES, q=Q_IMPUTATION, part_secteur=PART_SECTEUR, fossil_mode='sum'):
    d = deriver(x, fossil_mode)
    notes, meta = construire_notes(d, part_secteur)
    poids = poids_indicateurs(notes, themes)
    filled, methode = imputer(notes, d.secteur, q)
    th, p, final, cov, ok = agreger(d, notes, filled, poids, themes)
    return dict(x=d, notes=notes, meta=meta, poids=poids, filled=filled, imputation=methode,
                themes=th, piliers=p, final=final, couverture=cov, eligible=ok)


def rang(s):
    return s.rank(ascending=False, method='min').astype('Int64')


def quintiles(s):
    # Rang moyen pour les ex aequo ; pas de départage selon l'ordre du fichier.
    # Les quintiles peuvent être inégaux en présence de nombreux ex aequo.
    n = s.notna().sum()
    if not n:
        return pd.Series(pd.NA, index=s.index, dtype='Int64')
    pct = (s.rank(ascending=False, method='average')-.5)/n
    return (np.floor(5*pct)+1).clip(1, 5).astype('Int64')


def filtre(x):
    f = x[['ungc_viol', 'armes', 'pab']]
    return pd.Series(np.select([f.eq(1).any(axis=1), f.eq(0).all(axis=1)],
                               ['Exclusion signalée', 'Aucun signal détecté'],
                               default='Indéterminé'), index=x.index)


def bornes_score(r):
    vals = []
    for q in (0., 1.):
        filled, _ = imputer(r['notes'], r['x'].secteur, q)
        vals.append(agreger(r['x'], r['notes'], filled, r['poids'], eligible=r['eligible'])[2])
    return vals


def sensibilite(x, base):
    anciens = dict(THEMES)
    for t, w in {'E1': .50, 'E2': .15, 'E3': .25, 'E4': .10}.items():
        p, lib, _ = anciens[t]
        anciens[t] = (p, lib, w)
    configs = {'Pondérations E v1': {'themes': anciens}, 'Imputation médiane': {'q': .50},
               'Imputation basse Q10': {'q': .10}, 'Intensités 100% univers': {'part_secteur': 0.},
               'Intensités 100% secteur si valide': {'part_secteur': 1.},
               'Fossiles borne basse': {'fossil_mode': 'max'}}
    for delta in (-.05, .05):
        v = dict(THEMES)
        for t, d in [('E2', delta), ('E3', -delta)]:
            p, lib, w = v[t]
            v[t] = (p, lib, w+d)
        configs[f'E2 {delta:+.0%} / E3 {-delta:+.0%}'] = {'themes': v}
    detail = pd.DataFrame({'isin': x['isin'], 'rang_v2': rang(base['final'])})
    summary = []
    base_score = base['final']
    for name, cfg in configs.items():
        s = calculer(x, **cfg)['final']
        detail['score | '+name] = s.round(3)
        detail['rang | '+name] = rang(s)
        mask = s.notna() & base_score.notna()
        a, b = base_score[mask], s[mask]
        ra, rb = rang(a), rang(b)
        qa, qb = quintiles(a), quintiles(b)
        top_a, top_b = set(qa.index[qa.eq(1)]), set(qb.index[qb.eq(1)])
        summary.append({'scenario': name, 'classés': int(s.notna().sum()), 'univers_commun': int(mask.sum()),
                        'spearman': a.rank().corr(b.rank()) if len(a)>1 else np.nan,
                        'variation_rang_moy_abs': (ra-rb).abs().mean(),
                        'variation_rang_max_abs': (ra-rb).abs().max(),
                        'quintile_identique_%': 100*qa.eq(qb).mean() if len(a) else np.nan,
                        'top_quintile_conserve_%': 100*len(top_a & top_b)/len(top_a) if top_a else np.nan})
    return detail, pd.DataFrame(summary)


def exporter(r, brut, etats, erreurs, absent, chemin, ancien=None):
    x, p, cov, s = r['x'], r['piliers'], r['couverture'], r['final']
    lo, hi = bornes_score(r)
    res = pd.DataFrame({'rang': rang(s), 'isin': x['isin'],
                        'entreprise': x.nom, 'pays': x.pays, 'secteur': x.secteur,
                        'score_ESG': s.round(2), 'score_E': p.E.where(r['eligible']).round(2),
                        'score_S': p.S.where(r['eligible']).round(2), 'score_G': p.G.where(r['eligible']).round(2),
                        'quintile': quintiles(s), 'rang_dans_secteur': s.groupby(x.secteur).rank(ascending=False, method='min').astype('Int64'),
                        'couverture_ESG_%': (100*cov.ESG).round(2), 'couverture_E_%': (100*cov.E).round(2),
                        'couverture_S_%': (100*cov.S).round(2), 'couverture_G_%': (100*cov.G).round(2),
                        'score_min_manquants': lo.round(2), 'score_max_manquants': hi.round(2),
                        'amplitude_incertitude': (hi-lo).round(2), 'filtre': filtre(x),
                        'violation_UNGC_OCDE': x.ungc_viol, 'armes_controversees': x.armes, 'signal_PAB_source': x.pab,
                        'statut_isin': x.statut_isin, 'isin_valide': x.isin_valide,
                        'rang_fichier_source_info': x.rang_source})
    res['statut_classement'] = np.where(r['eligible'], 'Classé', 'Non classé : données insuffisantes ou ISIN invalide')
    res['niveau_couverture'] = np.select([cov.ESG.ge(.90), cov.ESG.ge(.80), cov.ESG.ge(.70)],
                                       ['Élevée', 'Moyenne', 'Limitée'], default='Insuffisante')
    if ancien:
        v1 = pd.read_excel(ancien, sheet_name='Classement', dtype={'isin': str})
        if not {'isin', 'rang', 'score_ESG'} <= set(v1):
            raise ValueError('Ancien classement : colonnes isin, rang, score_ESG requises.')
        if v1['isin'].duplicated().any():
            raise ValueError('Ancien classement : doublons ISIN.')
        v1 = v1.set_index('isin')
        res['rang_v1'] = res['isin'].map(v1.rang)
        res['score_v1'] = res['isin'].map(v1.score_ESG)
        res['gain_rang_vs_v1'] = res.rang_v1 - res.rang
    res = res.sort_values(['rang', 'entreprise', 'isin'], na_position='last')
    ids = x[['isin', 'nom']].rename(columns={'nom':'entreprise'})
    def avec_ids(df):
        return pd.concat([ids, df], axis=1)
    scores = avec_ids(r['themes'].round(3))
    poids = r['poids'].copy()
    poids['libelle'] = [COL.get(c, {'fossil_total':'CA fossile (borne haute)', 'expansion_any':'Au moins une expansion fossile', 'gravite':'Gravité maximale consolidée'}.get(c,c)) for c in poids.index]
    poids['couverture_univers_%'] = [100*r['meta'][c][0] for c in poids.index]
    poids['statut'] = [r['meta'][c][2] for c in poids.index]
    poids['normalisation'] = [str(SPEC[c]) for c in poids.index]
    for c in ['poids_theme_nominal','poids_theme_effectif','poids_ESG_nominal','poids_ESG_effectif']:
        poids[c] = 100*poids[c]
    poids = poids.rename(columns={c:c+'_%' for c in poids if c.startswith('poids_')})
    sens_d, sens_s = sensibilite(x, r)
    method = [
        ('Objectif','Score climat/éthique sur 100 ; E 50 %, S 20 %, G 30 %. Ni rendement ni ancien score ne participent au calcul.'),
        ('Nature des données','Source initiale qualifiée d’illustrative. La validité syntaxique des valeurs ne prouve pas leur exactitude ni leur actualité.'),
        ('Pondérations','E1 50 %, E2 25 %, E3 15 %, E4 10 % ; S1 100 % ; G1 70 %, G2 30 %. Hypothèses à valider avec les résultats de sensibilité.'),
        ('Sous-groupes','Les mesures redondantes partagent un budget de poids. Un indicateur écarté pour couverture insuffisante est redistribué au sein de son sous-groupe, puis de son thème, pour tout l’univers et non par entreprise.'),
        ('Couverture',f'Indicateur retenu si couverture validée >= {MIN_IND:.0%}. Couverture nominale minimale de chaque pilier {MIN_PILIER:.0%} et de l’ESG {MIN_GLOBAL:.0%}. Si un thème est entièrement indisponible pour l’univers, pas de score global.'),
        ('Imputation',f'Q{Q_IMPUTATION:.0%} des notes observées du secteur si au moins {MIN_SECTEUR} observations, sinon univers. Aucun poids individuel redistribué. Imputation conservatrice relative, pas une garantie qu’une donnée masquée ne puisse améliorer la note.'),
        ('NA','Les mentions non applicable sont conservées comme NA non vérifié. Pas de preuve de matérialité sectorielle dans la base ; aucune exemption automatique. Les valeurs 0 observées restent des 0.'),
        ('Incertitude','Bornes théoriques 0 et 100 sur les notes manquantes retenues, poids constants. Ce ne sont pas des intervalles statistiques ni des bornes intégrant les indicateurs globalement écartés. La couverture ne prouve pas la fiabilité des données.'),
        ('Normalisation','Intensités : log1p, quantiles 5-95 %, 70 % univers + 30 % secteur si >= 10 valeurs et dispersion suffisante ; sinon univers. Valeur relative constante = 50. Autres : bornes fixes documentées dans Indicateurs.'),
        ('Trajectoire','Variation 5 ans : -50 % = 100, 0 % = 50, +50 % = 0. ITR 1,5°C = 100, 4°C = 0. Année cible 2030 = 100, 2050 = 50, 2070 = 0. Bornes conventionnelles et non réglementaires.'),
        ('Fossiles','Si les quatre revenus sont renseignés, max et somme plafonnée encadrent l’exposition consolidée sous hypothèse de catégories couvrant le même périmètre. Borne haute utilisée par prudence, borne basse testée. Si une composante manque, pas de total observé. Expansion = 1 si un signal positif ; 0 seulement si les trois sont 0.'),
        ('Controverses','Gravité générique = max des deux champs disponibles ; couverture partielle signalée. Le nombre de controverses est écarté pour éviter un biais de taille/redondance. Les violations UNGC entrent dans G1 ; pas de pénalité additionnelle. Risque résiduel de recoupement entre controverses générales et spécifiques.'),
        ('Exclusions','PAB source, violation UNGC/OCDE et armes controversées : filtre séparé. Aucun signal détecté uniquement si les trois sont renseignés et nuls. Ce filtre n’est pas une certification réglementaire PAB.'),
        ('Classement','Rang calculé sur les scores non arrondis ; égalités conservées. Quintiles par rang moyen, effectifs éventuellement inégaux. Les entreprises signalées restent classées, mais peuvent être écartées du portefeuille.'),
        ('Limites S/G','S : droits humains, tabac uniquement. G : éthique, controverses et reporting. Pas de données vérifiées sur les salariés, la sécurité, le conseil, les rémunérations ou les droits des actionnaires.'),
        ('Unités','Pourcentages numériques non formatés supposés exprimés en points 0–100. Les cellules Excel réellement formatées en % sont converties ; les textes avec % sont interprétés en points. Les unités sources doivent être confirmées.'),
        ('Comparaison','Le rang du fichier brut est informatif. --ancien compare au précédent export par ISIN ; aucun ancien score n’est réutilisé.'),
        ('Seuils','Les seuils, pondérations et conventions sont des hypothèses de travail et non des paramètres calibrés empiriquement sur des données vérifiées.'),
        ('Colonnes absentes', ', '.join(absent) or 'Aucune'),
    ]
    qual = avec_ids(cov.mul(100).round(3))
    qual['gravite_partielle'] = x.gravite_partielle
    qual['fossile_borne_basse'] = x.fossil_min
    qual['fossile_borne_haute'] = x.fossil_max
    qual['classable'] = r['eligible']
    secteur = res.groupby('secteur', dropna=False).agg(entreprises=('isin','size'), classes=('score_ESG','count'), score_moyen=('score_ESG','mean'), score_median=('score_ESG','median'), couverture_moyenne=('couverture_ESG_%','mean')).reset_index()
    with pd.ExcelWriter(chemin, engine='openpyxl') as w:
        tables = {'Classement':res, 'Scores par thème':scores, 'Indicateurs':poids.reset_index(),
                  'Couverture':qual, 'Notes observées':avec_ids(r['notes'].round(4)),
                  'Notes utilisées':avec_ids(r['filled'].round(4)), 'Imputations':avec_ids(r['imputation']),
                  'Données source':brut, 'Données nettoyées':x, 'État données':avec_ids(etats),
                  'Anomalies':erreurs, 'Sensibilité synthèse':sens_s, 'Sensibilité détail':sens_d,
                  'Secteurs':secteur, 'Méthodologie':pd.DataFrame(method,columns=['Rubrique','Description'])}
        for name, df in tables.items():
            df.to_excel(w, sheet_name=name, index=False)
        for ws in w.book.worksheets:
            ws.freeze_panes = 'A2'
            ws.auto_filter.ref = ws.dimensions
            ws.row_dimensions[1].height = 32
            for c in ws[1]:
                c.font = Font(name='Arial', bold=True, color='FFFFFF', size=10)
                c.fill = PatternFill('solid', fgColor='1F3864')
                c.alignment = Alignment(wrap_text=True, vertical='center')
            for i, col in enumerate(ws.columns, 1):
                width = max((len(str(c.value)) for c in col if c.value is not None), default=10)
                ws.column_dimensions[get_column_letter(i)].width = min(max(width+2, 12), 42)
        ws = w.book['Méthodologie']
        ws.column_dimensions['A'].width = 28
        ws.column_dimensions['B'].width = 105
        for row in ws.iter_rows(min_row=2):
            row[1].alignment = Alignment(wrap_text=True, vertical='top')
            ws.row_dimensions[row[1].row].height = max(30, 15*(len(str(row[1].value))//100+2))
    return res, sens_s


def self_test():
    # Données SYNTHÉTIQUES exclusivement pour tester les invariants de calcul.
    # Elles ne constituent en aucun cas un classement d'entreprises réelles.
    n = 30
    rg = np.random.default_rng(42)
    u = pd.DataFrame(index=range(n))
    u['isin'] = [f'TEST{i:03}' for i in range(n)]
    u['nom'] = u['isin']; u['pays'] = 'Test'; u['secteur'] = ['A']*15+['B']*15
    u['isin_valide'] = True; u['statut_isin'] = 'Test'; u['rang_source'] = np.nan
    for c, (a,b) in VALID.items():
        if c in BIN:
            u[c] = rg.integers(0,2,n).astype(float)
        elif c == 'netzero':
            u[c] = rg.integers(2030,2071,n).astype(float)
        else:
            u[c] = rg.uniform(a, b if np.isfinite(b) else 100,n)
    u['sbti'] = rg.integers(0,4,n).astype(float)
    u['int_s123'] = u['int_s12'] + 10
    r = calculer(u)
    assert r['final'].notna().all()
    assert np.allclose(r['final'], .5*r['piliers'].E+.2*r['piliers'].S+.3*r['piliers'].G)
    assert np.isclose(r['poids']['poids_ESG_effectif'].sum(), 1)
    assert r['final'].between(0,100).all()
    assert r['couverture'].ESG.ge(.999).all()
    # L'absence complète d'E2 pour une entreprise ne transfère pas ses poids.
    a = u.copy(); a.loc[0,['tax_ca','tax_capex','capex_vert']] = np.nan
    z = calculer(a)
    assert np.isclose(z['poids']['poids_ESG_effectif'].sum(),1)
    assert np.isclose(z['couverture'].loc[0,'E'],.75)
    assert z['themes'].loc[0,'E2'] == z['themes'].loc[0,'E2']
    low, high = bornes_score(z)
    assert ((low <= z['final']+1e-8) & (z['final'] <= high+1e-8)).all()
    # Donnée fossile partielle != zéro ; expansion positive connue reste positive.
    a.loc[1,['charbon','explo','exp_charbon','gogel']] = [np.nan,1,np.nan,np.nan]
    a.loc[2,['explo','exp_charbon','gogel']] = [0,np.nan,0]
    d = deriver(a)
    assert pd.isna(d.loc[1,'fossil_total']) and d.loc[1,'expansion_any']==1
    assert pd.isna(d.loc[2,'expansion_any'])
    a.loc[0,['ungc_viol','armes','pab']] = [0,0,np.nan]
    assert filtre(a).loc[0]=='Indéterminé'
    # Le filtre PAB ne change pas le score.
    a=u.copy(); a.loc[0,'pab']=1-a.loc[0,'pab']
    assert np.allclose(calculer(a)['final'],r['final'])
    # Les données insuffisantes donnent un rang vide, pas une note arbitraire.
    a=u.copy(); a.loc[0,['droits_eng','droits_controv','tabac']]=np.nan
    assert pd.isna(calculer(a)['final'].loc[0])
    # Cas où un thème entier est absent de la base : aucune redistribution entre thèmes.
    a=u.copy(); a[['tax_ca','tax_capex','capex_vert']]=np.nan
    assert calculer(a)['final'].isna().all()
    assert isin_valide('US0378331005') and not isin_valide('US0378331006')
    assert rang(pd.Series([80.001,80.002])).tolist()==[2,1]
    assert quintiles(pd.Series([50.,50.])).nunique()==1
    sd,ss = sensibilite(u,r)
    assert len(ss)==8 and len(sd)==n
    # Test de bout en bout avec fichiers temporaires, sans publier un faux classement.
    import tempfile
    with tempfile.TemporaryDirectory() as td:
        source = Path(td)/'source.xlsx'; sortie = Path(td)/'sortie.xlsx'
        raw = u.copy(); raw['isin'] = [f'US{str(i).zfill(9)}0' for i in range(n)]
        # Générer des ISIN syntaxtiquement valides, fictifs, pour le test de chargement.
        raw['isin'] = [next(f'XS{i:09d}{k}' for k in range(10) if isin_valide(f'XS{i:09d}{k}')) for i in range(n)]
        raw['sbti'] = raw.sbti.map({v:k for k,v in SBTI.items()})
        with pd.ExcelWriter(source,engine='openpyxl') as w:
            raw[list(COL)].rename(columns=COL).to_excel(w,sheet_name='Classement_362',index=False)
            ws=w.book['Classement_362']; j=list(COL).index('tax_ca')+1
            ws.cell(2,j,.125).number_format='0.0%'
            ws.cell(3,j,'N/A')
        data, absent = charger(source)
        clean, states, err = nettoyer(data)
        assert clean.loc[0,'tax_ca']==12.5 and pd.isna(clean.loc[1,'tax_ca'])
        assert states.loc[1,'tax_ca']=='NA non vérifié'
        result = calculer(clean)
        res, _ = exporter(result,data,states,err,absent,sortie)
        assert len(res)==n and sortie.exists() and res.score_ESG.notna().all()
        assert len(pd.ExcelFile(sortie).sheet_names)==15
    print('SELF-TEST OK : calcul, couverture, imputation, fossiles, exclusions, rangs, sensibilité et export Excel.')


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument('source', nargs='?', default='GreenInvestment_ISIN_nettoye.xlsx')
    ap.add_argument('sortie', nargs='?', default='classement_esg_greeninvestment_v2.xlsx')
    ap.add_argument('--ancien', help='Ancien export v1, facultatif')
    ap.add_argument('--self-test', action='store_true')
    args = ap.parse_args()
    if args.self_test:
        self_test(); return
    if Path(args.source).resolve()==Path(args.sortie).resolve() or (args.ancien and Path(args.ancien).resolve()==Path(args.sortie).resolve()):
        ap.error('Le fichier de sortie doit être distinct des entrées.')
    if not Path(args.source).is_file():
        ap.error(f'Fichier de données brutes introuvable : {args.source}')
    raw, absent = charger(args.source)
    clean, etats, anomalies = nettoyer(raw)
    r = calculer(clean)
    res, sens = exporter(r,raw,etats,anomalies,absent,args.sortie,args.ancien)
    print(f"Entreprises : {len(res)} | classées : {res.score_ESG.notna().sum()} | indicateurs retenus : {len(r['notes'].columns)}/{len(SPEC)}")
    if absent:
        print('Colonnes absentes :', ', '.join(absent))
    if not res.score_ESG.notna().any():
        print('ATTENTION : aucun score classable. Vérifier la feuille Couverture et les thèmes indisponibles.')
    print(res[['rang','entreprise','score_ESG','score_E','score_S','score_G']].head(15).to_string(index=False))
    print('\nSensibilité :\n',sens.to_string(index=False))
    print(f'\nFichier écrit : {args.sortie}')


if __name__ == '__main__':
    main()
