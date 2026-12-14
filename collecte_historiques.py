#!/usr/bin/env python3
"""Collecte des cours Yahoo Finance et des cinq facteurs Fama-French.

Exemple : python collecte_historiques.py --start 2016-01-01 --end 2025-12-31
Les bornes sont inclusives. Sans dates, le script prend tout l'historique disponible.
Les prix sont journaliers, en unité de cotation Yahoo (GBp, ZAc, etc.).
Les facteurs sont en USD et en rendements décimaux (0,01 = 1 %).
Les deux séries sont exportées séparément, sans conversion de devise.
"""

from __future__ import annotations

import argparse
import csv
import math
import os
import ssl
import sys
import time
from contextlib import contextmanager
from datetime import date, timedelta
from io import BytesIO, StringIO
from pathlib import Path
from tempfile import NamedTemporaryFile
from urllib.request import urlopen
from zipfile import ZipFile

import pandas as pd

ROOT = Path(__file__).resolve().parent
MASTER = ROOT / "outputs/validation_tickers/security_master.csv"
OUTPUT = ROOT / "outputs/collecte_historiques"
FRENCH_FTP = "https://mba.tuck.dartmouth.edu/pages/faculty/Ken.french/ftp/"
REGIONS = ("Developed", "Europe", "North_America", "Japan", "Asia_Pacific_ex_Japan")
FACTOR_COLUMNS = ["Mkt-RF", "SMB", "HML", "RMW", "CMA", "RF"]
PRICE_FIELDS = {
    "Open": "Open",
    "High": "High",
    "Low": "Low",
    "Close": "Close",
    "Adj Close": "AdjClose",
    "Volume": "Volume",
    "Dividends": "Dividends",
    "Stock Splits": "StockSplits",
}
PRICE_COLUMNS = ["Date", "ISIN", "Ticker_Yahoo", "Currency", *PRICE_FIELDS.values()]
AUDIT_COLUMNS = ["Source", "Identifiant", "Ticker_Yahoo", "Statut", "Observations", "Debut", "Fin", "Detail"]


def read_master(path):
    master = pd.read_csv(path, dtype=str, encoding="utf-8-sig", keep_default_na=False)
    required = {"ISIN", "Ticker_Yahoo", "ReadyForPriceCollection", "Currency"}
    missing = required.difference(master.columns)
    if missing:
        raise ValueError(f"Colonnes manquantes dans {path} : {', '.join(sorted(missing))}")
    ready = master["ReadyForPriceCollection"].str.strip().str.lower().isin({"true", "1", "yes", "oui"})
    securities = master.loc[ready, ["ISIN", "Ticker_Yahoo", "Currency"]].apply(lambda col: col.str.strip())
    if securities[["ISIN", "Ticker_Yahoo"]].eq("").any().any():
        raise ValueError("Un titre prêt pour la collecte n'a pas d'ISIN ou de ticker Yahoo.")
    if securities["ISIN"].duplicated().any() or securities["Ticker_Yahoo"].str.upper().duplicated().any():
        raise ValueError("Des ISIN ou des tickers Yahoo sont dupliqués parmi les titres prêts.")
    return securities, len(master) - len(securities)


def retry(fetch):
    for attempt in range(3):
        try:
            return fetch()
        except Exception:
            if attempt == 2:
                raise
            time.sleep(2 ** (attempt + 1))


def filter_dates(frame, start, end):
    if start:
        frame = frame.loc[frame.index >= pd.Timestamp(start)]
    if end:
        frame = frame.loc[frame.index <= pd.Timestamp(end)]
    return frame


def collect_price(yf, isin, symbol, currency, start, end):
    ticker = yf.Ticker(symbol)
    # Avec une borne de début, Yahoo accepte une borne de fin exclusive.
    # Sans début, period=max conserve la profondeur maximale disponible.
    dates = {"period": "max"}
    if start:
        dates = {"start": start.isoformat()}
        if end:
            dates["end"] = (end + timedelta(days=1)).isoformat()
    history = retry(lambda: ticker.history(
        interval="1d", auto_adjust=False, actions=True, timeout=20, **dates
    ))
    if history.empty:
        return pd.DataFrame(columns=PRICE_COLUMNS)
    if not {"Close", "Adj Close"}.issubset(history.columns):
        raise ValueError("Clôture ou clôture ajustée absente de la réponse Yahoo.")
    history.index = pd.DatetimeIndex(history.index).tz_localize(None).normalize()
    history = filter_dates(history, start, end)
    history = history.loc[history["Close"].gt(0) & history["Adj Close"].gt(0)]
    history = history.loc[~history.index.duplicated(keep="last")].sort_index()
    frame = history.reindex(columns=list(PRICE_FIELDS)).rename(columns=PRICE_FIELDS)
    frame = frame.assign(
        Date=frame.index.strftime("%Y-%m-%d"), ISIN=isin, Ticker_Yahoo=symbol,
        Currency=ticker.get_history_metadata().get("currency") or currency,
    )
    return frame[PRICE_COLUMNS]


def factor_datasets(frequency):
    suffix = "_Daily" if frequency == "daily" else ""
    datasets = {region: f"{region}_5_Factors{suffix}" for region in REGIONS}
    datasets["US"] = "F-F_Research_Data_5_Factors_2x3" + suffix.lower()
    if frequency == "monthly":
        datasets["Emerging"] = "Emerging_5_Factors"
    return datasets


def parse_factors(archive, frequency):
    with ZipFile(BytesIO(archive)) as source:
        member = next(name for name in source.namelist() if name.lower().endswith(".csv"))
        raw = source.read(member).decode("utf-8-sig", errors="replace")
    reader = csv.reader(StringIO(raw))
    expected = [name.upper() for name in FACTOR_COLUMNS]
    for row in reader:
        if [field.strip().upper() for field in row[1:]] == expected:
            break
    else:
        raise ValueError("En-tête des cinq facteurs introuvable dans l'archive.")

    daily = frequency == "daily"
    date_length = 8 if daily else 6
    rows = []
    for row in reader:
        tick = row[0].strip() if row else ""
        if not (len(tick) == date_length and tick.isascii() and tick.isdigit()):
            if rows:
                break  # Fin du tableau et éventuelles données annuelles.
            continue
        if len(row) != len(FACTOR_COLUMNS) + 1:
            raise ValueError(f"Nombre de valeurs inattendu pour {tick}.")
        rows.append([tick, *[field.strip() for field in row[1:]]])
    if not rows:
        raise ValueError("Le tableau des facteurs ne contient aucune observation.")

    frame = pd.DataFrame(rows, columns=["Date", *FACTOR_COLUMNS]).set_index("Date")
    dates = pd.to_datetime(frame.index, format="%Y%m%d" if daily else "%Y%m")
    frame.index = dates if daily else dates + pd.offsets.MonthEnd()
    if frame.index.has_duplicates:
        raise ValueError("L'archive de facteurs contient des dates dupliquées.")
    values = frame.replace("", None).astype(float).replace([-99.99, -999, -999.99], float("nan"))
    return (values / 100).sort_index()


def collect_factors(region, dataset, frequency, start, end, ssl_context):
    url = f"{FRENCH_FTP}{dataset}_CSV.zip"

    def download():
        with urlopen(url, timeout=20, context=ssl_context) as response:
            return response.read()

    frame = filter_dates(parse_factors(retry(download), frequency), start, end)
    frame = frame.assign(
        Date=frame.index.strftime("%Y-%m-%d"), Region=region,
        Frequency=frequency, Currency="USD",
    )
    return frame[["Date", "Region", "Frequency", "Currency", *FACTOR_COLUMNS]]


@contextmanager
def csv_output(destination, columns):
    with NamedTemporaryFile(
        mode="w", encoding="utf-8", newline="", dir=destination.parent, delete=False
    ) as handle:
        temp = Path(handle.name)
        try:
            csv.writer(handle, lineterminator="\n").writerow(columns)
            yield handle
            handle.close()
            temp.replace(destination)
        finally:
            temp.unlink(missing_ok=True)


def export_series(handle, audit, source, identifier, ticker, fetch):
    try:
        frame = fetch()
    except Exception as exc:
        audit.append([source, identifier, ticker, "ERREUR", 0, "", "", f"{type(exc).__name__}: {exc}"])
        print(f"{source} {identifier} ({ticker or identifier}) : {exc}", file=sys.stderr)
        return
    if frame.empty:
        audit.append([source, identifier, ticker, "SANS_DONNEES", 0, "", "", "Aucune observation sur la période"])
        return
    frame.to_csv(handle, index=False, header=False)
    audit.append([source, identifier, ticker, "OK", len(frame), frame["Date"].min(), frame["Date"].max(), ""])


def parse_args():
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--security-master", type=Path, default=MASTER)
    parser.add_argument("--output-dir", type=Path, default=OUTPUT)
    parser.add_argument("--start", type=date.fromisoformat, help="Date initiale YYYY-MM-DD")
    parser.add_argument("--end", type=date.fromisoformat, help="Date finale YYYY-MM-DD")
    parser.add_argument("--only", choices=("prices", "factors"))
    parser.add_argument("--limit", type=int, help="Nombre maximum de titres validés à collecter")
    parser.add_argument("--delay", type=float, default=1.5, help="Pause entre tickers Yahoo, en secondes")
    parser.add_argument("--factor-frequency", choices=("daily", "monthly"), default="daily",
                        help="Facteurs journaliers ou mensuels, ces derniers datés de la fin de mois")
    args = parser.parse_args()
    if args.start and args.end and args.end < args.start:
        parser.error("--end doit être supérieur ou égal à --start.")
    if args.end == date.max:
        parser.error("--end doit précéder le 9999-12-31.")
    if (args.limit is not None and args.limit < 1) or not math.isfinite(args.delay) or args.delay < 0:
        parser.error("--limit doit être positif et --delay doit être fini et positif ou nul.")
    return args


def main():
    args = parse_args()
    prices = args.only != "factors"
    factors = args.only != "prices"
    if prices:
        try:
            securities, excluded = read_master(args.security_master)
        except (OSError, ValueError) as exc:
            sys.exit(str(exc))
        if securities.empty:
            sys.exit("Aucun titre prêt pour la collecte dans le référentiel.")
        if args.limit is not None:
            securities = securities.head(args.limit)
        try:
            import yfinance as yf
        except ImportError:
            sys.exit("Installez les dépendances avec python -m pip install -r requirements.txt.")
        yf.config.debug.hide_exceptions = False
        print(f"{len(securities)} titres à collecter, {excluded} non prêts dans le référentiel.")

    frequency = args.factor_frequency
    output = args.output_dir
    audit_name = f"rapport_collecte_{args.only or 'complet'}_{frequency}.csv"
    outputs = [audit_name]
    if prices:
        outputs.append("prix_journaliers.csv")
    if factors:
        outputs.append(f"facteurs_fama_french_{frequency}.csv")
    if any((output / name).resolve() == args.security_master.resolve() for name in outputs):
        sys.exit("Le fichier security_master.csv doit rester distinct des fichiers de sortie.")
    output.mkdir(parents=True, exist_ok=True)
    audit = []

    if prices:
        with csv_output(output / "prix_journaliers.csv", PRICE_COLUMNS) as handle:
            for position, (isin, symbol, currency) in enumerate(securities.itertuples(index=False, name=None)):
                if position:
                    time.sleep(args.delay)
                print(f"[{position + 1}/{len(securities)}] Yahoo Finance {symbol}", flush=True)
                export_series(handle, audit, "Yahoo Finance", isin, symbol,
                              lambda: collect_price(yf, isin, symbol, currency, args.start, args.end))
    if factors:
        columns = ["Date", "Region", "Frequency", "Currency", *FACTOR_COLUMNS]
        ssl_context = ssl.create_default_context()
        system_ca = Path("/etc/ssl/cert.pem")
        if sys.platform == "darwin" and "SSL_CERT_FILE" not in os.environ and system_ca.is_file():
            # Le Python de python.org peut ne pas charger le bundle système de macOS.
            ssl_context.load_verify_locations(cafile=str(system_ca))
        with csv_output(output / f"facteurs_fama_french_{frequency}.csv", columns) as handle:
            for region, dataset in factor_datasets(frequency).items():
                export_series(handle, audit, "Kenneth French Data Library", region, "",
                              lambda: collect_factors(region, dataset, frequency, args.start, args.end, ssl_context))

    with csv_output(output / audit_name, AUDIT_COLUMNS) as handle:
        csv.writer(handle, lineterminator="\n").writerows(audit)
    successful = sum(row[3] == "OK" for row in audit)
    print(f"{successful}/{len(audit)} séries avec des observations. Sorties dans {output}.")
    return 0 if successful == len(audit) else 1


if __name__ == "__main__":
    sys.exit(main())
