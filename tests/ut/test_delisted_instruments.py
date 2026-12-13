from datetime import date, timedelta

import pytest
from openpyxl import Workbook

from finance_parser.investments.build_monthly_position_value import build_monthly_values
from finance_parser.investments.check_instrument_coverage import find_coverage_gaps
from finance_parser.investments.fetch_instrument_prices import PRICES_COLUMNS, build_fetch_plan
from finance_parser.investments.investment_common import load_delisted_instruments


MASTER_HEADERS = [
    "Enabled", "NormalizedInstrument", "InstrumentType", "Currency",
    "PriceSource", "PriceSymbol", "DelistedDate", "DelistedValue",
]


def _write(path, sheet, headers, rows):
    wb = Workbook()
    ws = wb.active
    ws.title = sheet
    ws.append(headers)
    for row in rows:
        ws.append([row.get(h, "") for h in headers])
    wb.save(path)


def _master(path, rows):
    _write(path, "InstrumentMaster", MASTER_HEADERS, [{"Enabled": "YES", **r} for r in rows])


LIVE = {"NormalizedInstrument": "LIVECO", "InstrumentType": "STOCK", "Currency": "EUR", "PriceSource": "YAHOO", "PriceSymbol": "LIVECO.HE"}
DEAD = {"NormalizedInstrument": "DEADCO", "InstrumentType": "STOCK", "Currency": "EUR", "PriceSource": "YAHOO", "PriceSymbol": "DEADCO.HE", "DelistedDate": "2025-05-15"}


def test_load_delisted_defaults_value_to_zero_and_ignores_live_rows(tmp_path):
    path = tmp_path / "InstrumentMaster.xlsx"
    _master(path, [LIVE, DEAD, {**DEAD, "NormalizedInstrument": "BOUGHTCO", "DelistedValue": "2,5"}])

    delisted = load_delisted_instruments(path)

    assert set(delisted) == {"DEADCO", "BOUGHTCO"}
    assert delisted["DEADCO"][0].strftime("%Y-%m-%d") == "2025-05-15"
    assert delisted["DEADCO"][1] == 0.0
    assert delisted["BOUGHTCO"][1] == 2.5


def test_load_delisted_without_column_or_file_is_empty(tmp_path):
    path = tmp_path / "InstrumentMaster.xlsx"
    _write(path, "InstrumentMaster", ["Enabled", "NormalizedInstrument"], [{"Enabled": "YES", "NormalizedInstrument": "LIVECO"}])
    assert load_delisted_instruments(path) == {}
    assert load_delisted_instruments(tmp_path / "missing.xlsx") == {}


@pytest.mark.parametrize("bad", [{"DelistedDate": "not a date"}, {"DelistedValue": "abc"}])
def test_load_delisted_rejects_unparseable_values(tmp_path, bad):
    path = tmp_path / "InstrumentMaster.xlsx"
    _master(path, [{**DEAD, **bad}])
    with pytest.raises(ValueError, match="DEADCO"):
        load_delisted_instruments(path)


def test_load_delisted_rejects_conflicting_rows(tmp_path):
    path = tmp_path / "InstrumentMaster.xlsx"
    _master(path, [DEAD, {**DEAD, "DelistedDate": "2025-06-01"}])
    with pytest.raises(ValueError, match="conflicting"):
        load_delisted_instruments(path)


def test_fetch_plan_skips_delisted_instrument(tmp_path):
    master = tmp_path / "InstrumentMaster.xlsx"
    tx = tmp_path / "ParsedInvestments.xlsx"
    _master(master, [LIVE, DEAD])
    _write(tx, "InvestmentTransactions", ["NormalizedInstrument", "TradeDate"], [
        {"NormalizedInstrument": "LIVECO", "TradeDate": "2024-01-01"},
        {"NormalizedInstrument": "DEADCO", "TradeDate": "2024-01-01"},
    ])

    plan, missing = build_fetch_plan(master, tx)

    assert list(plan["NormalizedInstrument"]) == ["LIVECO"]
    assert missing == []


def test_coverage_gate_does_not_flag_delisted_stale_price_but_still_needs_classification(tmp_path):
    master = tmp_path / "InstrumentMaster.xlsx"
    positions = tmp_path / "PortfolioPositions.xlsx"
    prices = tmp_path / "InstrumentPrices.xlsx"
    _master(master, [LIVE, DEAD, {"NormalizedInstrument": "GONECO", "DelistedDate": "2025-05-15"}])
    _write(positions, "PortfolioPositions", ["Broker", "Portfolio", "NormalizedInstrument", "Date", "CumulativeQuantity"], [
        {"Broker": "NORDNET", "Portfolio": "1", "NormalizedInstrument": name, "Date": "2024-01-01", "CumulativeQuantity": 10}
        for name in ["LIVECO", "DEADCO", "GONECO"]
    ])
    old = (date.today() - timedelta(days=60)).isoformat()
    _write(prices, "InstrumentPrices", PRICES_COLUMNS, [
        {"NormalizedInstrument": "LIVECO", "Date": date.today().isoformat(), "Close": 5, "Currency": "EUR"},
        {"NormalizedInstrument": "DEADCO", "Date": old, "Close": 0.01, "Currency": "EUR"},
    ])

    gaps = find_coverage_gaps(positions, master, prices)

    assert gaps["stale"] == []
    assert gaps["unpriced"] == []
    assert gaps["unclassified"] == ["GONECO"]


def test_monthly_value_uses_delisted_value_from_delisted_date_on(tmp_path):
    master = tmp_path / "InstrumentMaster.xlsx"
    positions = tmp_path / "PortfolioPositions.xlsx"
    prices = tmp_path / "InstrumentPrices.xlsx"
    fx = tmp_path / "FXRates.xlsx"
    _master(master, [DEAD])
    _write(positions, "PortfolioPositions", ["Broker", "Portfolio", "NormalizedInstrument", "Date", "CumulativeQuantity", "SplitAdjustedQuantity", "CumulativeNetInvested"], [
        {"Broker": "NORDNET", "Portfolio": "1", "NormalizedInstrument": "DEADCO", "Date": "2025-03-10", "CumulativeQuantity": 20, "SplitAdjustedQuantity": 20, "CumulativeNetInvested": -50},
    ])
    _write(prices, "InstrumentPrices", PRICES_COLUMNS, [
        {"NormalizedInstrument": "DEADCO", "Date": "2025-03-31", "Close": 0.5, "Currency": "EUR"},
        {"NormalizedInstrument": "DEADCO", "Date": "2025-04-30", "Close": 0.25, "Currency": "EUR"},
    ])
    _write(fx, "FXRates", ["Currency", "Date", "Rate"], [])

    result, _ = build_monthly_values(positions, prices, fx, as_of=date(2025, 7, 3), instrument_master=master)
    by_month = result.set_index("MonthEnd")

    assert by_month.loc["2025-04-30", "MarketValueEUR"] == 5.0
    for month_end in ["2025-05-31", "2025-06-30"]:
        assert by_month.loc[month_end, "MarketValueEUR"] == 0.0
        assert by_month.loc[month_end, "PriceDate"] == "2025-05-15"
        assert by_month.loc[month_end, "CumulativeQuantity"] == 20
        assert by_month.loc[month_end, "UnrealizedGainEUR"] == -50.0

    without_master, _ = build_monthly_values(positions, prices, fx, as_of=date(2025, 7, 3))
    assert without_master.set_index("MonthEnd").loc["2025-06-30", "MarketValueEUR"] == 5.0
