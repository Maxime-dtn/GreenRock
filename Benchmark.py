#!/usr/bin/env python3
"""Construit un portefeuille pondéré par capitalisation à partir du classeur GreenInvestment.

Par défaut, le Benchmark inclut toutes les entreprises de l'onglet Classement_362.
Les capitalisations sont reprises du classeur, en milliards d'euros.
"""

from __future__ import annotations

import argparse
from math import isfinite
from pathlib import Path
from tempfile import NamedTemporaryFile

import pandas as pd


ROOT = Path(__file__).resolve().parent
DEFAULT_INPUT = ROOT / "Data" / "GreenInvestment_ISIN_nettoye.xlsx"
DEFAULT_OUTPUT = ROOT / "Resultats_GreenInvestment" / "Benchmark.xlsx"
SOURCE_SHEET = "Classement_362"
OUTPUT_SHEET = "Benchmark"
RANK = "Rang par capitalisation"
ISIN = "ISIN"
NAME = "Nom de l’entreprise"
MARKET_CAP = "Capitalisation boursière (Md€)"
WEIGHT = "Poids dans le benchmark (%)"
UNIVERSE_COLUMNS = [ISIN, NAME, "Pays", "Région", "Secteur d’activité", MARKET_CAP]


def build_benchmark(source: Path, top: int | None = None) -> pd.DataFrame:
    universe = pd.read_excel(source, sheet_name=SOURCE_SHEET, dtype={ISIN: "string", NAME: "string"})
    missing = [column for column in UNIVERSE_COLUMNS if column not in universe.columns]
    if missing:
        raise ValueError(f"Colonnes absentes de l’onglet {SOURCE_SHEET} : {', '.join(missing)}.")

    universe = universe[UNIVERSE_COLUMNS].dropna(how="all").copy()
    universe[ISIN] = universe[ISIN].str.strip().str.upper()
    universe[NAME] = universe[NAME].str.strip()
    empty_identity = universe[[ISIN, NAME]].fillna("").eq("").any(axis=1)
    if empty_identity.any():
        raise ValueError(f"{empty_identity.sum()} ligne(s) sans ISIN ou sans nom d’entreprise.")

    duplicates = universe.loc[universe[ISIN].duplicated(), ISIN].unique()
    if len(duplicates):
        raise ValueError(f"ISIN en double dans l’univers : {', '.join(duplicates)}.")

    capitalisations = pd.to_numeric(universe[MARKET_CAP], errors="coerce").astype(float)
    invalid = capitalisations.isna() | capitalisations.le(0) | capitalisations.eq(float("inf"))
    if invalid.any():
        raise ValueError(f"Capitalisation absente ou invalide : {', '.join(universe.loc[invalid, ISIN])}.")
    if universe.empty:
        raise ValueError(f"Aucune entreprise dans l’onglet {SOURCE_SHEET}.")
    count = len(universe) if top is None else top
    if not 1 <= count <= len(universe):
        raise ValueError(f"Le nombre de positions doit être compris entre 1 et {len(universe)}.")

    universe[MARKET_CAP] = capitalisations
    benchmark = (
        universe.sort_values([MARKET_CAP, ISIN], ascending=[False, True])
        .head(count)
        .reset_index(drop=True)
    )
    total = benchmark[MARKET_CAP].sum()
    if not isfinite(total):
        raise ValueError("Le total des capitalisations dépasse la capacité de calcul.")
    benchmark.insert(0, RANK, range(1, len(benchmark) + 1))
    benchmark[WEIGHT] = 100 * (benchmark[MARKET_CAP] / total)
    return benchmark


def write_benchmark(benchmark: pd.DataFrame, destination: Path) -> None:
    destination.parent.mkdir(parents=True, exist_ok=True)
    with NamedTemporaryFile(dir=destination.parent, suffix=".xlsx", delete=False) as handle:
        temp = Path(handle.name)
    try:
        with pd.ExcelWriter(temp, engine="openpyxl") as writer:
            benchmark.to_excel(writer, sheet_name=OUTPUT_SHEET, index=False)
            sheet = writer.sheets[OUTPUT_SHEET]
            sheet.freeze_panes = "C2"
            sheet.auto_filter.ref = sheet.dimensions
            for column, width in zip("ABCDEFGH", (25, 16, 29, 21, 17, 26, 34, 30)):
                sheet.column_dimensions[column].width = width
            for row in sheet.iter_rows(min_row=2, min_col=7, max_col=8):
                market_cap, weight = row
                market_cap.number_format = "#,##0.00"
                weight.number_format = '0.00"%"'
        temp.replace(destination)
    finally:
        temp.unlink(missing_ok=True)


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--input", type=Path, default=DEFAULT_INPUT, help="Classeur des entreprises.")
    parser.add_argument("--output", type=Path, default=DEFAULT_OUTPUT, help="Classeur Benchmark à écrire.")
    parser.add_argument("--top", type=int, help="Limite facultative. Toutes les entreprises sont incluses par défaut.")
    args = parser.parse_args()
    if args.output.suffix.lower() != ".xlsx":
        parser.error("--output doit désigner un fichier .xlsx.")
    if args.input.resolve() == args.output.resolve():
        parser.error("Le classeur source et le fichier de sortie doivent être distincts.")

    try:
        benchmark = build_benchmark(args.input, args.top)
        write_benchmark(benchmark, args.output)
    except (OSError, ValueError) as exc:
        parser.exit(1, f"Benchmark : {exc}\n")
    print(f"Benchmark de {len(benchmark)} positions généré dans {args.output}.")


if __name__ == "__main__":
    main()
