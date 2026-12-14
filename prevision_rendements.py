#!/usr/bin/env python3
"""Estime par ISIN les rendements totaux à 12 mois, en USD.

FF5 applique aux bêtas récents les primes factorielles historiques moyennes.
Fama-MacBeth estime les primes par régressions mensuelles en coupe sur les
bêtas connus avant le mois testé, puis moyenne ces primes et les constantes.
Le CSV est prévu pour un rapprochement sur la colonne `isin`.
"""

from __future__ import annotations

import argparse
import os
import ssl
import sys
from datetime import date
from io import BytesIO
from pathlib import Path
from tempfile import NamedTemporaryFile
from urllib.request import urlopen

import certifi
import numpy as np
import pandas as pd


ROOT = Path(__file__).resolve().parent
COLLECTION = ROOT / "outputs/collecte_historiques"
OUTPUT = ROOT / "outputs/prevision_rendements/rendements_attendus.csv"
ECB_URL = "https://www.ecb.europa.eu/stats/eurofxref/eurofxref-hist.zip"
FACTORS = ["Mkt-RF", "SMB", "HML", "RMW", "CMA"]
BETA_COLUMNS = ["beta_mkt_rf", "beta_smb", "beta_hml", "beta_rmw", "beta_cma"]
PRICE_COLUMNS = ["Date", "ISIN", "Currency", "AdjClose"]
MINOR_UNITS = {"GBp": "GBP", "GBX": "GBP", "ILA": "ILS", "ZAc": "ZAR", "ZAC": "ZAR"}
MAX_GAP = pd.Timedelta(days=7)
N_COEFFICIENTS = len(FACTORS) + 1


def read_prices(path):
    prices = pd.read_csv(path, usecols=PRICE_COLUMNS, parse_dates=["Date"], dtype={"ISIN": str})
    prices["Date"] = pd.to_datetime(prices["Date"], format="%Y-%m-%d")
    prices["ISIN"] = prices["ISIN"].str.strip().str.upper()
    prices["Currency"] = prices["Currency"].str.strip()
    prices["AdjClose"] = pd.to_numeric(prices["AdjClose"])
    if prices.empty or prices[PRICE_COLUMNS].isna().any().any():
        raise ValueError("Le CSV des prix est vide ou contient des champs requis manquants.")
    if prices["ISIN"].eq("").any() or prices["Currency"].eq("").any():
        raise ValueError("Des lignes de prix sont dépourvues d’ISIN ou de devise.")
    if prices.duplicated(["Date", "ISIN"]).any():
        raise ValueError("Le CSV des prix contient plusieurs clôtures pour une même date et un même ISIN.")
    if not np.isfinite(prices["AdjClose"]).all() or prices["AdjClose"].le(0).any():
        raise ValueError("Les clôtures ajustées doivent être strictement positives et finies.")
    return prices


def read_factors(path, region):
    cols = ["Date", "Region", "Frequency", "Currency", *FACTORS, "RF"]
    frame = pd.read_csv(path, usecols=cols)
    selected = frame.loc[frame["Region"].eq(region)].copy()
    if selected.empty:
        raise ValueError(f"Série de facteurs absente : {region}. Séries disponibles : {', '.join(frame['Region'].unique())}.")
    if not selected["Frequency"].eq("daily").all() or not selected["Currency"].eq("USD").all():
        raise ValueError("Les facteurs sélectionnés doivent être journaliers et en USD.")
    selected["Date"] = pd.to_datetime(selected["Date"], format="%Y-%m-%d")
    if selected["Date"].isna().any() or selected["Date"].duplicated().any():
        raise ValueError("Les dates des facteurs sélectionnés doivent être renseignées et uniques.")
    return selected.set_index("Date")[FACTORS + ["RF"]].apply(pd.to_numeric).sort_index()


def read_fx(path):
    if path is None:
        context = ssl.create_default_context()
        system_ca = Path("/etc/ssl/cert.pem")
        if "SSL_CERT_FILE" not in os.environ:
            context.load_verify_locations(cafile=certifi.where())
            if sys.platform == "darwin" and system_ca.is_file():
                context.load_verify_locations(cafile=str(system_ca))
        with urlopen(ECB_URL, context=context, timeout=30) as response:
            frame = pd.read_csv(BytesIO(response.read()), compression="zip")
    else:
        frame = pd.read_csv(path)
    frame.columns = frame.columns.str.strip()
    if not {"Date", "USD"}.issubset(frame.columns):
        raise ValueError("L’historique BCE doit contenir Date, USD et les devises cotées par EUR.")
    frame["Date"] = pd.to_datetime(frame["Date"], format="%Y-%m-%d")
    if frame["Date"].isna().any() or frame["Date"].duplicated().any():
        raise ValueError("Les dates de l’historique BCE doivent être renseignées et uniques.")
    frame = frame.set_index("Date").sort_index().apply(pd.to_numeric, errors="coerce")
    frame = frame.where(np.isfinite(frame) & frame.gt(0))
    frame["EUR"] = 1.0
    return frame.rdiv(frame["USD"], axis=0)


def monthly_stock_returns(prices, months, fx_file):
    prices = prices.sort_values("Date").copy()
    prices["month"] = prices["Date"].dt.to_period("M")
    closing = prices.groupby(["ISIN", "month"], sort=False).tail(1).copy()
    month_ends = closing["month"].dt.to_timestamp(how="end").dt.normalize()
    closing = closing.loc[(month_ends - closing["Date"]).le(MAX_GAP)].copy()
    closing["price_usd"] = np.nan
    fx = read_fx(fx_file) if closing["Currency"].ne("USD").any() else None
    for currency, block in closing.groupby("Currency"):
        if currency == "USD":
            closing.loc[block.index, "price_usd"] = block["AdjClose"]
            continue
        major = MINOR_UNITS.get(currency, currency)
        if major in fx.columns:
            # Dernier fixing connu à la date du prix, avec un âge maximal de 7 jours.
            rates = fx[major].dropna().reindex(block["Date"], method="ffill", tolerance=MAX_GAP)
            unit = 0.01 if currency in MINOR_UNITS else 1.0
            closing.loc[block.index, "price_usd"] = block["AdjClose"] * unit * rates.to_numpy()
    usd = closing.pivot(index="month", columns="ISIN", values="price_usd")
    isins = sorted(prices["ISIN"].unique())
    usd = usd.reindex(index=months, columns=isins)
    returns = usd.pct_change(fill_method=None)
    return returns.where(np.isfinite(returns)), usd.iloc[-1].notna()


def monthly_factors(daily, months):
    daily = daily.copy()
    daily["market_total"] = daily["Mkt-RF"] + daily["RF"]
    daily = daily.drop(columns="Mkt-RF")
    daily = daily.where(np.isfinite(daily) & daily.gt(-1))
    key = daily.index.to_period("M")
    samples = daily.groupby(key).count()
    # Les facteurs long-short de fréquence mensuelle sont ici des séries
    # synthétiques obtenues en composant les rendements journaliers.
    monthly = (1 + daily).groupby(key).prod(min_count=1) - 1
    monthly = monthly.where(samples.eq(daily.groupby(key).size(), axis=0) & samples.ge(15))
    monthly["Mkt-RF"] = monthly.pop("market_total") - monthly["RF"]
    return monthly.reindex(months)[FACTORS + ["RF"]]


def fit_betas(design, excess, end, window, minimum):
    # end est exclusif, donc les bêtas associés au mois t s'arrêtent en t-1.
    start = max(0, end - window)
    x = design[start:end]
    y = excess[start:end]
    usable_x = np.isfinite(x).all(axis=1)
    beta = np.full((y.shape[1], len(FACTORS)), np.nan)
    observations = np.zeros(y.shape[1], dtype=int)
    for asset, series in enumerate(y.T):
        valid = usable_x & np.isfinite(series)
        observations[asset] = valid.sum()
        if observations[asset] >= minimum:
            coefficients, _, rank, _ = np.linalg.lstsq(x[valid], series[valid], rcond=None)
            if rank == N_COEFFICIENTS:
                beta[asset] = coefficients[1:]
    return beta, observations


def fit_risk_prices(design, excess, args):
    monthly_prices = []
    for month in range(max(args.min_beta_months, len(excess) - args.premium_window), len(excess)):
        beta, _ = fit_betas(design, excess, month, args.beta_window, args.min_beta_months)
        y = excess[month]
        valid = np.isfinite(beta).all(axis=1) & np.isfinite(y)
        if valid.sum() >= args.min_cross_section:
            x = np.column_stack((np.ones(valid.sum()), beta[valid]))
            coefficients, _, rank, _ = np.linalg.lstsq(x, y[valid], rcond=None)
            if rank == N_COEFFICIENTS:
                monthly_prices.append(coefficients)
    return np.asarray(monthly_prices).reshape(-1, N_COEFFICIENTS)


def forecast(monthly_returns, factors, has_latest_price, args):
    factor_values = factors[FACTORS].to_numpy(dtype=float)
    design = np.column_stack((np.ones(len(factors)), factor_values))
    excess = monthly_returns.sub(factors["RF"], axis=0).to_numpy(dtype=float)
    beta, observations = fit_betas(design, excess, len(excess), args.beta_window, args.min_beta_months)
    risk_prices = fit_risk_prices(design, excess, args)
    premium_sample = factors.tail(args.premium_window).dropna()
    rf_sample = factors["RF"].tail(args.premium_window).dropna()
    rf_estimate = rf_sample.mean() if len(rf_sample) >= args.min_premium_months else np.nan

    last_month = factors.index[-1]
    report = pd.DataFrame(beta, columns=BETA_COLUMNS)
    report.insert(0, "isin", monthly_returns.columns)
    report["as_of"] = last_month.end_time.date()
    report["forecast_start"] = (last_month + 1).start_time.date()
    report["forecast_end"] = (last_month + 12).end_time.date()
    report["currency"] = "USD"
    report["factor_region"] = args.factor_region
    report["n_beta_months"] = observations
    report["n_ff5_premium_months"] = len(premium_sample)
    report["n_fama_macbeth_premium_months"] = len(risk_prices)
    report["has_latest_usd_price"] = has_latest_price.to_numpy()

    ff5 = np.full(len(beta), np.nan)
    macbeth = np.full(len(beta), np.nan)
    if len(premium_sample) >= args.min_premium_months:
        ff5 = rf_estimate + beta @ premium_sample[FACTORS].mean().to_numpy()
    if len(risk_prices) >= args.min_premium_months:
        intercept, *premia = risk_prices.mean(axis=0)
        macbeth = rf_estimate + intercept + beta @ premia

    # Rendement brut mensuel attendu, composé sur douze mois à prime constante.
    for name, estimate in (("ff5", ff5), ("fama_macbeth", macbeth)):
        valid = np.isfinite(estimate) & (estimate > -1) & report["has_latest_usd_price"].to_numpy()
        report[f"expected_return_{name}_1m_pct"] = np.where(valid, 100 * estimate, np.nan)
        gross = 1 + np.where(valid, estimate, np.nan)
        report[f"expected_return_{name}_12m_pct"] = 100 * (gross ** 12 - 1)
    return report


def write_report(report, path):
    path.parent.mkdir(parents=True, exist_ok=True)
    with NamedTemporaryFile(dir=path.parent, suffix=".csv", delete=False) as handle:
        temp = Path(handle.name)
    try:
        report.to_csv(temp, index=False)
        temp.replace(path)
    finally:
        temp.unlink(missing_ok=True)


def parse_args():
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--prices", type=Path, default=COLLECTION / "prix_journaliers.csv")
    parser.add_argument("--factors", type=Path, default=COLLECTION / "facteurs_fama_french_daily.csv")
    parser.add_argument("--output", type=Path, default=OUTPUT)
    parser.add_argument("--fx-file", type=Path, help="Fichier historique BCE CSV ou ZIP. À défaut, téléchargement BCE.")
    parser.add_argument("--factor-region", default="Developed", help="Série commune à tous les titres (Developed par défaut).")
    parser.add_argument("--as-of", type=date.fromisoformat, help="Dernière date autorisée, YYYY-MM-DD.")
    parser.add_argument("--beta-window", type=int, default=36, help="Fenêtre des bêtas en mois.")
    parser.add_argument("--min-beta-months", type=int, default=24)
    parser.add_argument("--premium-window", type=int, default=60, help="Fenêtre des primes en mois.")
    parser.add_argument("--min-premium-months", type=int, default=24)
    parser.add_argument("--min-cross-section", type=int, default=20, help="Nombre minimal de titres par régression mensuelle.")
    args = parser.parse_args()
    if not N_COEFFICIENTS < args.min_beta_months <= args.beta_window:
        parser.error("--min-beta-months doit être supérieur à 6 et inférieur ou égal à --beta-window.")
    if not 1 <= args.min_premium_months <= args.premium_window:
        parser.error("--min-premium-months doit être entre 1 et --premium-window.")
    if args.min_cross_section <= N_COEFFICIENTS:
        parser.error("--min-cross-section doit être supérieur à 6.")
    if any(path is not None and path.resolve() == args.output.resolve() for path in (args.prices, args.factors, args.fx_file)):
        parser.error("Le fichier de sortie doit être distinct des entrées.")
    return args


def main():
    args = parse_args()
    try:
        prices = read_prices(args.prices)
        daily = read_factors(args.factors, args.factor_region)
        cutoff = min(prices["Date"].max(), daily.index.max())
        if args.as_of:
            cutoff = min(cutoff, pd.Timestamp(args.as_of))
        last_month = pd.offsets.BMonthEnd().rollback(cutoff).to_period("M")
        first_month = max(prices["Date"].min(), daily.index.min()).to_period("M")
        if first_month > last_month:
            raise ValueError("Aucun mois complet commun aux historiques de prix et de facteurs.")
        months = pd.period_range(first_month, last_month, freq="M")
        prices = prices.loc[prices["Date"].le(cutoff) & prices["Date"].dt.to_period("M").le(last_month)]
        if prices.empty:
            raise ValueError("Aucun prix disponible à la date d’estimation.")
        returns, has_latest_price = monthly_stock_returns(prices, months.insert(0, months[0] - 1), args.fx_file)
        factors = monthly_factors(daily.loc[:cutoff], months)
        report = forecast(returns.loc[months], factors, has_latest_price, args)
        write_report(report, args.output)
    except (OSError, ValueError, np.linalg.LinAlgError) as exc:
        sys.exit(f"Prévision des rendements : {exc}")

    ff5_count = report["expected_return_ff5_12m_pct"].count()
    macbeth_count = report["expected_return_fama_macbeth_12m_pct"].count()
    print(f"Estimation au {report['as_of'].iat[0]} : FF5 {ff5_count}/{len(report)}, "
          f"Fama-MacBeth {macbeth_count}/{len(report)}. CSV : {args.output}")
    return 0 if ff5_count and macbeth_count else 1


if __name__ == "__main__":
    sys.exit(main())
