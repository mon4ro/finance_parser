from __future__ import annotations

import argparse
import sys
from datetime import date
from pathlib import Path

import pandas as pd

from finance_parser.common import normalise_text
from finance_parser.investments.fetch_instrument_prices import (
    DEFAULT_INSTRUMENT_MASTER,
    DEFAULT_INVESTMENTS_WORKBOOK,
    DEFAULT_PRICES_WORKBOOK,
)
from finance_parser.investments.investment_common import load_delisted_instruments, load_instrument_master

PROJECT_ROOT = Path(__file__).resolve().parents[2]
DEFAULT_POSITIONS_WORKBOOK = PROJECT_ROOT / "output" / "investments" / "PortfolioPositions.xlsx"

QUANTITY_EPSILON = 1e-6
DEFAULT_STALE_DAYS = 7

# The four gap classes this checks for, in order of severity:
#
# 1. unclassified - InstrumentMaster has no InstrumentType/Currency for a
#    currently-held instrument. Nothing downstream can price it correctly.
# 2. unpriced - classified, but no PriceSymbol configured (or configured
#    but zero price rows ever fetched). Same practical effect as #1 for net
#    worth purposes, different cause.
# 3. stale - has real price history, but the most recent price is older
#    than --stale-days. Real case this catches: BGF World Technology's
#    dead Yahoo ticker left it "priced" but frozen at an April value for
#    months before being caught by chance, not by any automated check.
# 4. duplicate_instrument_mappings - the same real security (PriceSymbol)
#    maps to more than one NormalizedInstrument spelling in
#    InstrumentMaster.xlsx. Real case this catches: Fortum and Nokia were
#    each silently fragmented into two separate instrument buckets because
#    one broker's raw export included the "Oyj" suffix and another didn't -
#    caught by the user directly asking whether another instrument had the
#    same problem as a just-fixed missing holding, not by any automated
#    check. See find_duplicate_instrument_mappings()'s own docstring.
#
# Gap classes 1-3 are deliberately scoped to ACTIVE positions only
# (CumulativeQuantity > epsilon as of the latest known event per (Broker,
# Portfolio, NormalizedInstrument) in PortfolioPositions.xlsx) - a defunct/
# fully-sold instrument (e.g. OP-Delta A, a real permanent gap accepted
# earlier this project) must not force this check to fail on every single
# run forever. Verified against real data before building this: OP-Delta A
# and the two Pienyhtiot funds all correctly fall out of the active set
# today. Gap class 4 deliberately is NOT scoped to active positions - see
# find_duplicate_instrument_mappings().


def active_instruments(positions_workbook: Path) -> pd.DataFrame:
    df = pd.read_excel(positions_workbook, sheet_name="PortfolioPositions", dtype=object)
    df["Date"] = pd.to_datetime(df["Date"])
    df["CumulativeQuantity"] = pd.to_numeric(df["CumulativeQuantity"])

    latest = (
        df.sort_values("Date")
        .groupby(["Broker", "Portfolio", "NormalizedInstrument"], as_index=False)
        .tail(1)
    )
    return latest[latest["CumulativeQuantity"] > QUANTITY_EPSILON]


def _best_master_row_by_name(master: pd.DataFrame) -> dict[str, dict]:
    """
    InstrumentMaster can have multiple rows sharing the same
    NormalizedInstrument - a real stock's row plus related corporate-action
    rows (SUBSCRIPTION_RIGHT, TEMPORARY_SHARE, CORPORATE_ACTION) that share
    its display name but aren't meant to be looked up for pricing. A plain
    set_index().loc[] breaks on this (returns a DataFrame slice instead of a
    row, which normalise_text() then defensively - and silently - treats as
    blank, making a fully-classified instrument look unclassified: a real
    bug caught testing this exact function against real data). For each
    name, prefer the row with a PriceSymbol set; otherwise the first row
    with InstrumentType and Currency both set; otherwise just the first row.
    """
    best: dict[str, dict] = {}
    for _, row in master.iterrows():
        name = row["NormalizedInstrument"]
        row_dict = row.to_dict()
        current = best.get(name)

        if current is None:
            best[name] = row_dict
            continue

        current_has_symbol = bool(normalise_text(current.get("PriceSymbol", "")))
        row_has_symbol = bool(normalise_text(row_dict.get("PriceSymbol", "")))
        if row_has_symbol and not current_has_symbol:
            best[name] = row_dict
            continue

        current_classified = bool(normalise_text(current.get("InstrumentType", "")) and normalise_text(current.get("Currency", "")))
        row_classified = bool(normalise_text(row_dict.get("InstrumentType", "")) and normalise_text(row_dict.get("Currency", "")))
        if row_classified and not current_classified and not current_has_symbol:
            best[name] = row_dict

    return best


def find_duplicate_instrument_mappings(master: pd.DataFrame) -> dict[str, list[str]]:
    """
    Detect the exact bug class that silently fragmented Fortum and Nokia
    into two separate NormalizedInstrument buckets each - the same real
    security (same PriceSymbol) held under two different spellings, because
    one broker's raw export includes the "Oyj" company suffix and another
    doesn't, and nothing in InstrumentMaster.xlsx unified them. Both
    fragments quietly showed up as fully "valid" (classified, priced) - this
    is a distinct gap class from unclassified/unpriced/stale, since nothing
    about either individual row looks wrong in isolation.

    Deliberately scans the WHOLE InstrumentMaster sheet, not just active
    positions (unlike the other gap classes below) - a duplicate mapping is
    a property of the rules file itself, a latent bug waiting to fragment a
    holding the moment it becomes active again (e.g. re-importing older
    history, or a new purchase), not something that stops mattering just
    because nothing is currently held under it.

    Grouped by PriceSymbol specifically (not ISIN) since ISIN is
    inconsistently populated across real rows in this project - PriceSymbol
    is the strongest available "same real security" signal.
    """
    dupes: dict[str, list[str]] = {}
    with_symbol = master[master["PriceSymbol"].map(normalise_text) != ""].copy()
    with_symbol["_Symbol"] = with_symbol["PriceSymbol"].map(normalise_text)

    for symbol, group in with_symbol.groupby("_Symbol"):
        names = sorted(set(group["NormalizedInstrument"].map(normalise_text)) - {""})
        if len(names) > 1:
            dupes[symbol] = names

    return dupes


def owned_instruments_from_transactions(investments_workbook: Path) -> list[str]:
    """
    Every distinct NormalizedInstrument that appears anywhere in
    InvestmentTransactions - deliberately NOT scoped to active positions
    (unlike active_instruments() above), since this is used right after the
    parser stage, before PortfolioPositions.xlsx exists for this run at all.
    """
    if not investments_workbook.exists():
        return []
    df = pd.read_excel(investments_workbook, sheet_name="InvestmentTransactions", dtype=object)
    if "NormalizedInstrument" not in df.columns:
        raise ValueError(
            f"{investments_workbook.name} sheet InvestmentTransactions has no NormalizedInstrument "
            f"column (found: {', '.join(map(str, df.columns))}) - rerun the investment parser."
        )
    names =sorted(set(df["NormalizedInstrument"].map(normalise_text)) - {""})
    return names


def find_unclassified_before_pricing(
    investments_workbook: Path,
    instrument_master_path: Path,
) -> list[str]:
    """
    A cheap, early version of find_coverage_gaps()'s "unclassified" check -
    run right after the parser stage, before the (slow) price/FX/fund-
    holdings fetches, so a brand-new instrument with no InstrumentMaster
    row at all is caught in seconds instead of after ~1-2 minutes of
    network calls that were never going to matter (the real gate at the end
    would catch it regardless, just much later). Reuses this module's own
    classification logic (_best_master_row_by_name) rather than
    re-implementing it, so "unclassified" means the exact same thing here
    as it does in the final gate - just checked against every instrument
    that has ever traded (InvestmentTransactions), not just currently-
    active ones, since positions don't exist yet to narrow that down.
    """
    owned = owned_instruments_from_transactions(investments_workbook)
    master = load_instrument_master(instrument_master_path)
    master_by_name = _best_master_row_by_name(master)

    unclassified = []
    for instrument in owned:
        master_row = master_by_name.get(instrument)
        instrument_type = normalise_text(master_row.get("InstrumentType", "")) if master_row is not None else ""
        currency = normalise_text(master_row.get("Currency", "")) if master_row is not None else ""
        if not instrument_type or not currency:
            unclassified.append(instrument)

    return unclassified


def find_coverage_gaps(
    positions_workbook: Path,
    instrument_master_path: Path,
    prices_workbook: Path,
    *,
    stale_days: int = DEFAULT_STALE_DAYS,
    as_of: date | None = None,
) -> dict[str, object]:
    active = active_instruments(positions_workbook)
    master = load_instrument_master(instrument_master_path)
    master_by_name = _best_master_row_by_name(master)
    delisted = load_delisted_instruments(instrument_master_path)

    prices = pd.read_excel(prices_workbook, sheet_name="InstrumentPrices", dtype=object) if prices_workbook.exists() else pd.DataFrame(columns=["NormalizedInstrument", "Date"])
    if len(prices) > 0:
        prices["Date"] = pd.to_datetime(prices["Date"])
    last_price_date_by_name = prices.groupby("NormalizedInstrument")["Date"].max().to_dict() if len(prices) > 0 else {}

    today = as_of or date.today()
    stale_cutoff = pd.Timestamp(today) - pd.Timedelta(days=stale_days)

    unclassified: list[str] = []
    unpriced: list[str] = []
    stale: list[tuple[str, str]] = []

    seen: set[str] = set()
    for instrument in active["NormalizedInstrument"].unique():
        if instrument in seen:
            continue
        seen.add(instrument)

        master_row = master_by_name.get(instrument)
        instrument_type = normalise_text(master_row.get("InstrumentType", "")) if master_row is not None else ""
        currency = normalise_text(master_row.get("Currency", "")) if master_row is not None else ""
        price_symbol = normalise_text(master_row.get("PriceSymbol", "")) if master_row is not None else ""

        if not instrument_type or not currency:
            unclassified.append(instrument)
            continue

        # Delisted (InstrumentMaster DelistedDate): still a real holding, but
        # valued at DelistedValue from that date on, so no price symbol or
        # fresh price is expected.
        if normalise_text(instrument).upper() in delisted:
            continue

        if not price_symbol:
            unpriced.append(instrument)
            continue

        last_price_date = last_price_date_by_name.get(instrument)
        if last_price_date is None or pd.isna(last_price_date):
            unpriced.append(instrument)
            continue

        if last_price_date < stale_cutoff:
            stale.append((instrument, last_price_date.strftime("%Y-%m-%d")))

    return {
        "active_instrument_count": len(seen),
        "unclassified": sorted(unclassified),
        "unpriced": sorted(unpriced),
        "stale": sorted(stale),
        "duplicate_instrument_mappings": find_duplicate_instrument_mappings(master),
    }


def has_gaps(gaps: dict[str, object]) -> bool:
    return bool(
        gaps["unclassified"] or gaps["unpriced"] or gaps["stale"]
        or gaps["duplicate_instrument_mappings"]
    )


def build_arg_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Check that every currently-active investment position has complete data "
                    "(classification, price symbol, recent price) before it's trusted for net worth, and "
                    "that InstrumentMaster.xlsx doesn't fragment the same real security into two spellings. "
                    "Exits non-zero if gaps are found, unless --force. Read-only - never writes anything."
    )
    parser.add_argument("--positions-workbook", default=str(DEFAULT_POSITIONS_WORKBOOK))
    parser.add_argument("--instrument-master", default=str(DEFAULT_INSTRUMENT_MASTER))
    parser.add_argument("--prices-workbook", default=str(DEFAULT_PRICES_WORKBOOK))
    parser.add_argument("--investments-workbook", default=str(DEFAULT_INVESTMENTS_WORKBOOK))
    parser.add_argument("--stale-days", type=int, default=DEFAULT_STALE_DAYS, help="Flag a price as stale if older than this many days.")
    parser.add_argument("--force", action="store_true", help="Report gaps but exit 0 anyway - proceed with incomplete data rather than block the pipeline.")
    parser.add_argument(
        "--preflight",
        action="store_true",
        help="Cheap early check (run right after the parser stage, before any price/FX fetch): any "
             "instrument that has ever traded but has no InstrumentMaster classification at all. Does "
             "NOT check price symbols/staleness/duplicates - those need positions+prices to exist yet "
             "and are still caught by the normal (non-preflight) run at the end of the pipeline.",
    )
    return parser


def main() -> None:
    args = build_arg_parser().parse_args()

    instrument_master_path = Path(args.instrument_master).expanduser().resolve()

    if args.preflight:
        investments_workbook = Path(args.investments_workbook).expanduser().resolve()
        unclassified = find_unclassified_before_pricing(investments_workbook, instrument_master_path)

        print("Preflight instrument check complete.")
        if not unclassified:
            print("No new/unclassified instruments found.")
            return

        print()
        print(f"UNCLASSIFIED ({len(unclassified)}) - no InstrumentType/Currency in InstrumentMaster.xlsx:")
        for name in unclassified:
            print(f"  - {name}")
        print()
        print("Run this before continuing, to get a symbol/currency suggestion for each:")
        print(f"  python3 -m finance_parser.investments.suggest_price_symbols --investments-workbook {investments_workbook}")
        print("Then add a row to InstrumentMaster.xlsx for each, or rerun with --force to proceed anyway.")

        if not args.force:
            sys.exit(1)
        return

    positions_workbook = Path(args.positions_workbook).expanduser().resolve()
    prices_workbook = Path(args.prices_workbook).expanduser().resolve()

    gaps = find_coverage_gaps(
        positions_workbook,
        instrument_master_path,
        prices_workbook,
        stale_days=args.stale_days,
    )

    print("Coverage check complete.")
    print(f"Active positions checked: {gaps['active_instrument_count']}")

    if not has_gaps(gaps):
        print("All active positions have complete data (classification, price symbol, recent price, no duplicate mappings).")
        return

    print()
    if gaps["duplicate_instrument_mappings"]:
        print(f"DUPLICATE INSTRUMENT MAPPINGS ({len(gaps['duplicate_instrument_mappings'])}) - same PriceSymbol maps to multiple NormalizedInstrument spellings in InstrumentMaster.xlsx:")
        for symbol, names in gaps["duplicate_instrument_mappings"].items():
            print(f"  - {symbol}: {' / '.join(names)}")
        print()

    if gaps["unclassified"]:
        print(f"UNCLASSIFIED ({len(gaps['unclassified'])}) - no InstrumentType/Currency in InstrumentMaster.xlsx:")
        for name in gaps["unclassified"]:
            print(f"  - {name}")

    if gaps["unpriced"]:
        print()
        print(f"UNPRICED ({len(gaps['unpriced'])}) - no PriceSymbol configured, or no price data ever fetched:")
        for name in gaps["unpriced"]:
            print(f"  - {name}")

    if gaps["stale"]:
        print()
        print(f"STALE ({len(gaps['stale'])}) - price data exists but hasn't updated recently:")
        for name, last_date in gaps["stale"]:
            print(f"  - {name}: last price {last_date}")

    print()
    if args.force:
        print(
            "--force set: proceeding anyway. Net worth figures for the instruments above will be "
            "incomplete or missing until resolved."
        )
        return

    print(
        "Resolve these in rules/investments/InstrumentMaster.xlsx (or fetch fresh prices) before "
        "trusting net worth output, or rerun with --force to proceed anyway."
    )
    sys.exit(1)


if __name__ == "__main__":
    main()
