from pathlib import Path

import pytest
from openpyxl import Workbook

from finance_parser import settings as settings_module
from finance_parser.settings import AppSettings
from finance_parser.investments.build_portfolio_positions import build_positions


TRANSACTIONS_HEADERS = [
    "Broker", "Portfolio", "PortfolioOwner", "NormalizedInstrument", "InstrumentType", "TransactionType",
    "TradeDate", "Quantity", "CashAmount",
]


def _with_settings(yaml_text: str, tmp_path: Path):
    settings_path = tmp_path / "settings.yaml"
    settings_path.write_text(yaml_text, encoding="utf-8")
    return AppSettings.load(settings_path=settings_path, example_path=Path("does-not-exist.yaml"))


_BASE_SETTINGS_YAML = """
project:
  name: "Test"
  locale: "fi_FI"
  default_currency: "EUR"

paths:
  budgeting_input: "input/budgeting"
  budgeting_output: "output/budgeting/ParsedTransactions.xlsx"
  budgeting_rules: "rules/budgeting/TransactionRules.xlsx"
  investment_input: "input/investments"
  investment_output: "output/investments/ParsedInvestments.xlsx"
  investment_rules: "rules/investments/InstrumentMaster.xlsx"

budgeting:
  default_include: "YES"
  source_bank_aliases: {{}}
  source_account_inference: {{}}

investments:
  portfolio_owners:
    {portfolio_owners}
"""


def _write_transactions(path, rows):
    wb = Workbook()
    ws = wb.active
    ws.title = "InvestmentTransactions"
    ws.append(TRANSACTIONS_HEADERS)
    for row in rows:
        ws.append([row.get(h, "") for h in TRANSACTIONS_HEADERS])
    wb.save(path)


OPENING_POSITIONS_HEADERS = ["Broker", "Portfolio", "NormalizedInstrument", "Date", "Quantity", "CashAmount", "Notes"]


def _write_instrument_master(path, opening_position_rows, master_rows=None):
    wb = Workbook()
    ws = wb.active
    ws.title = "InstrumentMaster"
    master_headers = ["NormalizedInstrument", "CostBasisMethod", "InstrumentType"]
    ws.append(master_headers)
    for row in (master_rows or []):
        ws.append([row.get(h, "") for h in master_headers])
    opening = wb.create_sheet("OpeningPositions")
    opening.append(OPENING_POSITIONS_HEADERS)
    for row in opening_position_rows:
        opening.append([row.get(h, "") for h in OPENING_POSITIONS_HEADERS])
    wb.save(path)


def _no_instrument_master(tmp_path):
    """A path that deliberately doesn't exist, so build_positions() gets no
    opening-position seeding unless a test explicitly writes one - keeps
    tests isolated from the real rules/investments/InstrumentMaster.xlsx,
    which build_positions() would otherwise read by default."""
    return tmp_path / "InstrumentMaster.xlsx"


def test_build_positions_simple_buy_sell_tracks_cumulative_totals(tmp_path):
    path = tmp_path / "ParsedInvestments.xlsx"
    _write_transactions(path, [
        {"Broker": "NORDNET", "Portfolio": "1", "NormalizedInstrument": "SAMPO A", "TransactionType": "BUY", "TradeDate": "2021-01-01", "Quantity": 100, "CashAmount": -1000},
        {"Broker": "NORDNET", "Portfolio": "1", "NormalizedInstrument": "SAMPO A", "TransactionType": "SELL", "TradeDate": "2021-06-01", "Quantity": 40, "CashAmount": 450},
    ])

    positions, stats = build_positions(path, _no_instrument_master(tmp_path))

    rows = positions[positions["NormalizedInstrument"] == "SAMPO A"]
    assert list(rows["CumulativeQuantity"]) == [100.0, 60.0]
    assert list(rows["CumulativeNetInvested"]) == [-1000.0, -550.0]
    assert stats["negative_quantity_instruments"] == {}


def test_build_positions_handles_inconsistent_sell_quantity_sign(tmp_path):
    """
    Real data: NORDNET reports SELL as a positive magnitude, EVLI reports it
    already negative. build_positions() must always derive sign from
    TransactionType via abs(Quantity), never trust the raw sign.
    """
    path = tmp_path / "ParsedInvestments.xlsx"
    _write_transactions(path, [
        {"Broker": "EVLI", "Portfolio": "1", "NormalizedInstrument": "NOKIA", "TransactionType": "BUY", "TradeDate": "2021-01-01", "Quantity": 50, "CashAmount": -500},
        {"Broker": "EVLI", "Portfolio": "1", "NormalizedInstrument": "NOKIA", "TransactionType": "SELL", "TradeDate": "2021-06-01", "Quantity": -20, "CashAmount": 220},
    ])

    positions, _ = build_positions(path, _no_instrument_master(tmp_path))

    rows = positions[positions["NormalizedInstrument"] == "NOKIA"]
    assert list(rows["CumulativeQuantity"]) == [50.0, 30.0]


def test_build_positions_stock_split_resets_to_absolute_quantity(tmp_path):
    """
    A SPLIT AP JÄTTÖ row's Quantity is the real resulting absolute share
    count, not an incremental delta - confirmed against real Finnair/
    Norwegian Air Shuttle data (numbers here are invented, not the real
    ones). build_positions() must land the cumulative total exactly on that
    value, not add it on top of the running total.
    """
    path = tmp_path / "ParsedInvestments.xlsx"
    _write_transactions(path, [
        {"Broker": "NORDNET", "Portfolio": "1", "NormalizedInstrument": "FINNAIR", "TransactionType": "BUY", "TradeDate": "2021-01-01", "Quantity": 1000, "CashAmount": -500},
        {"Broker": "NORDNET", "Portfolio": "1", "NormalizedInstrument": "FINNAIR", "TransactionType": "SELL", "TradeDate": "2023-11-03", "Quantity": 300, "CashAmount": 20},
        {"Broker": "NORDNET", "Portfolio": "1", "NormalizedInstrument": "FINNAIR", "TransactionType": "SPLIT AP JÄTTÖ", "TradeDate": "2024-03-21", "Quantity": 100, "CashAmount": 0},
        {"Broker": "NORDNET", "Portfolio": "1", "NormalizedInstrument": "FINNAIR", "TransactionType": "SPLIT AP OTTO", "TradeDate": "2024-03-21", "Quantity": 700, "CashAmount": 0},
    ])

    positions, stats = build_positions(path, _no_instrument_master(tmp_path))

    rows = positions[positions["NormalizedInstrument"] == "FINNAIR"]
    assert list(rows["CumulativeQuantity"]) == [1000.0, 700.0, 100.0]
    assert stats["negative_quantity_instruments"] == {}


def test_split_ratio_rescales_split_adjusted_quantity_for_prior_dates(tmp_path):
    """
    Real bug: a fetched price series (Yahoo) for a stock that later did a
    reverse split reflects the CURRENT share count for its ENTIRE history,
    not just from the split date forward - confirmed against real Finnair
    and Norwegian Air Shuttle data (no price discontinuity at all around the
    real split date). Multiplying real historical quantity by that
    already-adjusted price overstates value for any date before the split
    by exactly the split ratio - real case: one month showed ~40x its real
    value. SplitAdjustedQuantity must divide the real quantity by the ratio
    for any row before the split, and leave rows at/after it unchanged.
    """
    path = tmp_path / "ParsedInvestments.xlsx"
    _write_transactions(path, [
        {"Broker": "NORDNET", "Portfolio": "1", "NormalizedInstrument": "FINNAIR", "TransactionType": "BUY", "TradeDate": "2021-01-01", "Quantity": 1000, "CashAmount": -500},
        {"Broker": "NORDNET", "Portfolio": "1", "NormalizedInstrument": "FINNAIR", "TransactionType": "SPLIT AP JÄTTÖ", "TradeDate": "2024-03-21", "Quantity": 100, "CashAmount": 0},
        {"Broker": "NORDNET", "Portfolio": "1", "NormalizedInstrument": "FINNAIR", "TransactionType": "SPLIT AP OTTO", "TradeDate": "2024-03-21", "Quantity": 1000, "CashAmount": 0},
    ])

    positions, _ = build_positions(path, _no_instrument_master(tmp_path))

    rows = positions[positions["NormalizedInstrument"] == "FINNAIR"]
    # ratio = 1000 (real pre-split, from the OTTO row) / 100 (post-split) = 10
    assert list(rows["CumulativeQuantity"]) == [1000.0, 100.0]
    assert list(rows["SplitAdjustedQuantity"]) == pytest.approx([100.0, 100.0])


def test_split_ratio_derived_from_paired_rows_not_running_total(tmp_path):
    """
    The ratio must come from the JÄTTÖ/OTTO rows' own raw Quantity, not from
    whatever CumulativeQuantity happens to be immediately before the reset -
    real case: Finnair's running total was off by a real, unrelated handful
    of shares from the broker's own OTTO figure at the time of the split,
    which must not pollute the ratio used to rescale every earlier month.
    """
    path = tmp_path / "ParsedInvestments.xlsx"
    _write_transactions(path, [
        {"Broker": "NORDNET", "Portfolio": "1", "NormalizedInstrument": "FINNAIR", "TransactionType": "BUY", "TradeDate": "2021-01-01", "Quantity": 1000, "CashAmount": -500},
        # An extra +50 the running total picks up but that the OTTO row's own
        # figure (1000, not 1050) doesn't reflect - simulates the real
        # unrelated reconciliation gap.
        {"Broker": "NORDNET", "Portfolio": "1", "NormalizedInstrument": "FINNAIR", "TransactionType": "BUY", "TradeDate": "2021-06-01", "Quantity": 50, "CashAmount": -25},
        {"Broker": "NORDNET", "Portfolio": "1", "NormalizedInstrument": "FINNAIR", "TransactionType": "SPLIT AP JÄTTÖ", "TradeDate": "2024-03-21", "Quantity": 100, "CashAmount": 0},
        {"Broker": "NORDNET", "Portfolio": "1", "NormalizedInstrument": "FINNAIR", "TransactionType": "SPLIT AP OTTO", "TradeDate": "2024-03-21", "Quantity": 1000, "CashAmount": 0},
    ])

    positions, _ = build_positions(path, _no_instrument_master(tmp_path))

    rows = positions[positions["NormalizedInstrument"] == "FINNAIR"]
    assert list(rows["CumulativeQuantity"]) == [1000.0, 1050.0, 100.0]
    # Ratio is still 1000/100=10 (from the paired rows), applied to BOTH
    # pre-split rows uniformly - not derived from 1050.
    assert list(rows["SplitAdjustedQuantity"]) == pytest.approx([100.0, 105.0, 100.0])


def test_no_split_event_leaves_split_adjusted_quantity_unchanged(tmp_path):
    path = tmp_path / "ParsedInvestments.xlsx"
    _write_transactions(path, [
        {"Broker": "NORDNET", "Portfolio": "1", "NormalizedInstrument": "SAMPO A", "TransactionType": "BUY", "TradeDate": "2021-01-01", "Quantity": 100, "CashAmount": -1000},
    ])

    positions, _ = build_positions(path, _no_instrument_master(tmp_path))

    assert list(positions["SplitAdjustedQuantity"]) == [100.0]


def test_finnair_rights_issue_share_delivery_is_counted(tmp_path):
    """
    Real bug: MERKINTÄ AP JÄTTÖ (the real share-delivery leg of a rights
    issue subscription) was previously unhandled - confirmed directly by the
    user (real quantity trail: buy, sell, then two separate real additions
    from the same rights issue, reconciling exactly against the broker's own
    reported pre-split total on the later reverse-split row). The paired
    MERKINNÄN MAKSU row (same event's payment-only leg, no TotalQuantity
    change) must stay neutral so the one real event isn't double-counted.
    """
    path = tmp_path / "ParsedInvestments.xlsx"
    _write_transactions(path, [
        {"Broker": "NORDNET", "Portfolio": "1", "NormalizedInstrument": "FINNAIR", "TransactionType": "BUY", "TradeDate": "2021-01-01", "Quantity": 1000, "CashAmount": -500},
        {"Broker": "NORDNET", "Portfolio": "1", "NormalizedInstrument": "FINNAIR", "TransactionType": "MERKINNÄN MAKSU", "TradeDate": "2023-11-06", "Quantity": 9000, "CashAmount": -270},
        {"Broker": "NORDNET", "Portfolio": "1", "NormalizedInstrument": "FINNAIR", "TransactionType": "MERKINTÄ AP JÄTTÖ", "TradeDate": "2023-11-06", "Quantity": 9000, "CashAmount": -270},
    ])

    positions, stats = build_positions(path, _no_instrument_master(tmp_path))

    rows = positions[positions["NormalizedInstrument"] == "FINNAIR"]
    assert list(rows["CumulativeQuantity"]) == [1000.0, 10000.0]
    assert list(rows["CumulativeNetInvested"]) == [-500.0, -770.0]
    assert "MERKINNÄN MAKSU" not in stats["unhandled_types"]
    assert "MERKINTÄ AP JÄTTÖ" not in stats["unhandled_types"]


def test_build_positions_flags_negative_quantity_as_warning_not_silent(tmp_path):
    path = tmp_path / "ParsedInvestments.xlsx"
    _write_transactions(path, [
        {"Broker": "OP", "Portfolio": "OP", "NormalizedInstrument": "OP-DELTA A", "TransactionType": "BUY", "TradeDate": "2020-01-01", "Quantity": 10, "CashAmount": -100},
        {"Broker": "OP", "Portfolio": "OP", "NormalizedInstrument": "OP-DELTA A", "TransactionType": "VAIHTO AP-OTTO", "TradeDate": "2021-01-01", "Quantity": 64, "CashAmount": 0},
    ])

    positions, stats = build_positions(path, _no_instrument_master(tmp_path))

    assert stats["negative_quantity_instruments"] == {("OP", "OP", "OP-DELTA A"): -54.0}


def test_build_positions_handles_jatto_siirto_transfer_in(tmp_path):
    """
    Real bug found and fixed: JÄTTÖ SIIRTO (a transfer-in event, same
    meaning as VAIHTO - JÄTTÖ but its own distinct raw label) was previously
    unhandled, which silently dropped an entire real holding from every
    downstream output whenever it was the only event establishing that
    holding's quantity - caught by the user directly asking to double-check
    a real position missing from their output.
    """
    path = tmp_path / "ParsedInvestments.xlsx"
    _write_transactions(path, [
        {"Broker": "NORDNET", "Portfolio": "1", "NormalizedInstrument": "SAMPO A", "TransactionType": "JÄTTÖ SIIRTO", "TradeDate": "2021-05-01", "Quantity": 100, "CashAmount": 0},
        {"Broker": "NORDNET", "Portfolio": "1", "NormalizedInstrument": "SAMPO A", "TransactionType": "DIVIDEND", "TradeDate": "2021-08-01", "Quantity": 100, "CashAmount": 25},
    ])

    positions, stats = build_positions(path, _no_instrument_master(tmp_path))

    rows = positions[positions["NormalizedInstrument"] == "SAMPO A"]
    assert list(rows["CumulativeQuantity"]) == [100.0]
    assert list(rows["CumulativeNetInvested"]) == [0.0]
    assert stats["unhandled_types"] == {}


def test_build_positions_handles_osto_hinnaton_free_share_grant(tmp_path):
    """
    Real bug found and fixed: OP's OSTO - HINNATON ("purchase, priceless") is
    a free-share acquisition, same failure pattern as JÄTTÖ SIIRTO above but
    a different broker/label - previously unhandled, silently dropping an
    entire real holding with real ongoing dividends. Unlike JÄTTÖ SIIRTO,
    deliberately NOT in CASH_FLOW_TYPES (matches ALLOCATED/MATCHING: a free
    grant, not a transfer that might later get a manually-corrected cost
    basis).
    """
    path = tmp_path / "ParsedInvestments.xlsx"
    _write_transactions(path, [
        {"Broker": "OP", "Portfolio": "OP", "NormalizedInstrument": "SAMPO A", "TransactionType": "OSTO - HINNATON", "TradeDate": "2021-05-01", "Quantity": 50, "CashAmount": 0},
        {"Broker": "OP", "Portfolio": "OP", "NormalizedInstrument": "SAMPO A", "TransactionType": "DIVIDEND", "TradeDate": "2021-08-01", "Quantity": 50, "CashAmount": 15},
    ])

    positions, stats = build_positions(path, _no_instrument_master(tmp_path))

    rows = positions[positions["NormalizedInstrument"] == "SAMPO A"]
    assert list(rows["CumulativeQuantity"]) == [50.0]
    assert list(rows["CumulativeNetInvested"]) == [0.0]
    assert stats["unhandled_types"] == {}


def test_build_positions_delivery_does_not_double_count_matching(tmp_path):
    """
    Real bug found and fixed: DELIVERY was previously treated as an
    independent quantity-add, double-counting an employer stock plan's
    matched shares. Confirmed against real EVLI data across four
    independent plan cycles: each cycle's MATCHING total matches that same
    cycle's later DELIVERY quantity almost exactly - DELIVERY is the final
    vesting confirmation of shares MATCHING already added, not a second
    batch. Caught by the user's real current holding being off from the
    tracked figure by exactly the sum of several years' DELIVERY
    quantities.
    """
    path = tmp_path / "ParsedInvestments.xlsx"
    _write_transactions(path, [
        {"Broker": "EVLI", "Portfolio": "EVLI", "NormalizedInstrument": "SAMPO A", "TransactionType": "BUY", "TradeDate": "2021-01-01", "Quantity": 100, "CashAmount": -500},
        {"Broker": "EVLI", "Portfolio": "EVLI", "NormalizedInstrument": "SAMPO A", "TransactionType": "MATCHING", "TradeDate": "2021-01-01", "Quantity": 50, "CashAmount": 0},
        {"Broker": "EVLI", "Portfolio": "EVLI", "NormalizedInstrument": "SAMPO A", "TransactionType": "DELIVERY", "TradeDate": "2021-06-01", "Quantity": 50, "CashAmount": 0},
    ])

    positions, stats = build_positions(path, _no_instrument_master(tmp_path))

    rows = positions[positions["NormalizedInstrument"] == "SAMPO A"]
    # 100 (BUY) + 50 (MATCHING) = 150 - DELIVERY confirms the same 50
    # shares, it doesn't add another 50 on top.
    assert rows["CumulativeQuantity"].iloc[-1] == 150.0
    assert stats["unhandled_types"] == {}


def test_build_positions_excludes_known_neutral_types_from_unhandled_report(tmp_path):
    path = tmp_path / "ParsedInvestments.xlsx"
    _write_transactions(path, [
        {"Broker": "NORDNET", "Portfolio": "1", "NormalizedInstrument": "SAMPO A", "TransactionType": "DIVIDEND", "TradeDate": "2021-03-01", "Quantity": 0, "CashAmount": 12.5},
        {"Broker": "NORDNET", "Portfolio": "1", "NormalizedInstrument": "SAMPO A", "TransactionType": "SOME UNKNOWN TYPE", "TradeDate": "2021-04-01", "Quantity": 0, "CashAmount": 0},
    ])

    _, stats = build_positions(path, _no_instrument_master(tmp_path))

    assert stats["unhandled_types"] == {"SOME UNKNOWN TYPE": 1}


def test_build_positions_flags_positive_net_invested_as_warning_not_silent(tmp_path):
    """
    Real case (numbers here invented, not the real ones): OP-Suomi A
    arrived via a VAIHTO - JÄTTÖ transfer with no recorded cost
    (CashAmount=0 - the real cost is unknown, not zero), then a later SELL
    added real proceeds on top of that unknown zero, making
    CumulativeNetInvested go positive - implying a "gain" from investing
    nothing. Must be flagged, not silently reported as if it were correct.
    """
    path = tmp_path / "ParsedInvestments.xlsx"
    _write_transactions(path, [
        {"Broker": "OP", "Portfolio": "OP", "NormalizedInstrument": "OP-SUOMI A", "TransactionType": "VAIHTO - JÄTTÖ", "TradeDate": "2017-09-22", "Quantity": 100, "CashAmount": 0},
        {"Broker": "OP", "Portfolio": "OP", "NormalizedInstrument": "OP-SUOMI A", "TransactionType": "SELL", "TradeDate": "2025-03-05", "Quantity": 60, "CashAmount": 3000},
    ])

    positions, stats = build_positions(path, _no_instrument_master(tmp_path))

    rows = positions[positions["NormalizedInstrument"] == "OP-SUOMI A"]
    assert list(rows["CumulativeNetInvested"]) == [0.0, 3000.0]
    assert stats["positive_net_invested_instruments"] == {("OP", "OP", "OP-SUOMI A"): 3000.0}


def test_build_positions_excludes_blank_normalized_instrument_rows(tmp_path):
    path = tmp_path / "ParsedInvestments.xlsx"
    _write_transactions(path, [
        {"Broker": "NORDNET", "Portfolio": "1", "NormalizedInstrument": "", "TransactionType": "FEE", "TradeDate": "2021-01-01", "Quantity": 0, "CashAmount": -5},
        {"Broker": "NORDNET", "Portfolio": "1", "NormalizedInstrument": "SAMPO A", "TransactionType": "BUY", "TradeDate": "2021-01-01", "Quantity": 10, "CashAmount": -100},
    ])

    positions, stats = build_positions(path, _no_instrument_master(tmp_path))

    assert stats["transactions_scanned"] == 1
    assert len(positions) == 1


def test_build_positions_seeds_opening_balance_before_real_transaction_history(tmp_path):
    """
    A gift/inherited holding with no purchase row in any broker export (real
    case: OP-Eurooppa/OP-Suomi Pienyhtiöt A, received as gifts before
    tracking began) is seeded from InstrumentMaster's OpeningPositions sheet
    as the earliest event for that instrument, so a later SELL doesn't go
    negative.
    """
    investments_path = tmp_path / "ParsedInvestments.xlsx"
    _write_transactions(investments_path, [
        {"Broker": "OP", "Portfolio": "OP", "NormalizedInstrument": "OP-EUROOPPA PIENYHTIÖT A", "TransactionType": "SELL", "TradeDate": "2024-12-27", "Quantity": 0.7761, "CashAmount": 30.0},
    ])

    instrument_master_path = tmp_path / "InstrumentMaster.xlsx"
    _write_instrument_master(instrument_master_path, [
        # Deliberately mixed-case, matching how a human would actually type it
        # into the sheet - NormalizedInstrument matching must be
        # case-insensitive (real bug: it silently failed to join at first).
        {"Broker": "OP", "Portfolio": "OP", "NormalizedInstrument": "OP-Eurooppa Pienyhtiöt A", "Date": "2013-10-10", "Quantity": 0.78},
    ])

    positions, stats = build_positions(investments_path, instrument_master_path)

    rows = positions[positions["NormalizedInstrument"] == "OP-EUROOPPA PIENYHTIÖT A"]
    assert list(rows["TransactionType"]) == ["OPENING BALANCE", "SELL"]
    assert list(rows["CumulativeQuantity"]) == pytest.approx([0.78, 0.0039])
    assert stats["negative_quantity_instruments"] == {}


def test_build_positions_honors_manually_supplied_opening_cost_basis(tmp_path):
    """
    A gift's real cost basis (e.g. its tax-assessed value at the time -
    "I still assume I purchased them") can be manually supplied in
    OpeningPositions' own CashAmount column, treated the same as if that
    amount had actually been paid in cash. Without one, cost basis defaults
    to 0.0 (unknown) - this must not silently stay 0 once a real value is
    given, and must not make CumulativeNetInvested go positive after a
    later profitable-looking sell (real bug this replaced).
    """
    investments_path = tmp_path / "ParsedInvestments.xlsx"
    _write_transactions(investments_path, [
        {"Broker": "OP", "Portfolio": "OP", "NormalizedInstrument": "OP-EUROOPPA PIENYHTIÖT A", "TransactionType": "SELL", "TradeDate": "2024-12-27", "Quantity": 0.7761, "CashAmount": 30.0},
    ])

    instrument_master_path = tmp_path / "InstrumentMaster.xlsx"
    _write_instrument_master(instrument_master_path, [
        {"Broker": "OP", "Portfolio": "OP", "NormalizedInstrument": "OP-Eurooppa Pienyhtiöt A", "Date": "2013-10-10", "Quantity": 0.78, "CashAmount": -100.0},
    ])

    positions, stats = build_positions(investments_path, instrument_master_path)

    rows = positions[positions["NormalizedInstrument"] == "OP-EUROOPPA PIENYHTIÖT A"]
    assert list(rows["CumulativeNetInvested"]) == [-100.0, -70.0]
    assert stats["positive_net_invested_instruments"] == {}


def test_build_positions_without_opening_positions_sheet_is_a_no_op(tmp_path):
    """InstrumentMaster.xlsx existing but lacking an OpeningPositions sheet
    (the common case - most InstrumentMaster.xlsx files predate this
    feature) must not error, just contribute nothing."""
    investments_path = tmp_path / "ParsedInvestments.xlsx"
    _write_transactions(investments_path, [
        {"Broker": "NORDNET", "Portfolio": "1", "NormalizedInstrument": "SAMPO A", "TransactionType": "BUY", "TradeDate": "2021-01-01", "Quantity": 100, "CashAmount": -1000},
    ])

    instrument_master_path = tmp_path / "InstrumentMaster.xlsx"
    wb = Workbook()
    wb.active.title = "InstrumentMaster"
    wb.save(instrument_master_path)

    positions, stats = build_positions(investments_path, instrument_master_path)

    assert stats["transactions_scanned"] == 1
    assert len(positions) == 1


def test_build_positions_carries_portfolio_owner_directly_from_transactions(tmp_path):
    path = tmp_path / "ParsedInvestments.xlsx"
    _write_transactions(path, [
        {"Broker": "NORDNET", "Portfolio": "1", "PortfolioOwner": "PERSON_A", "NormalizedInstrument": "SAMPO A", "TransactionType": "BUY", "TradeDate": "2021-01-01", "Quantity": 100, "CashAmount": -1000},
    ])

    positions, _ = build_positions(path, _no_instrument_master(tmp_path))

    assert list(positions["PortfolioOwner"]) == ["PERSON_A"]


def test_build_positions_backfills_blank_portfolio_owner_from_settings(tmp_path):
    """
    A row parsed before portfolio_owners existed in settings.yaml (or from a
    broker export that never carries owner info at all, e.g. OP) has a blank
    PortfolioOwner. build_positions() should backfill it from settings, same
    as apply_portfolio_ownership() already does on the transactions side.
    """
    loaded = _with_settings(_BASE_SETTINGS_YAML.format(portfolio_owners="NORDNET: PERSON_A"), tmp_path)
    old_cache = settings_module._SETTINGS_CACHE
    try:
        settings_module._SETTINGS_CACHE = loaded

        path = tmp_path / "ParsedInvestments.xlsx"
        _write_transactions(path, [
            {"Broker": "NORDNET", "Portfolio": "1", "PortfolioOwner": "", "NormalizedInstrument": "SAMPO A", "TransactionType": "BUY", "TradeDate": "2021-01-01", "Quantity": 100, "CashAmount": -1000},
        ])

        positions, _ = build_positions(path, _no_instrument_master(tmp_path))

        assert list(positions["PortfolioOwner"]) == ["PERSON_A"]
    finally:
        settings_module._SETTINGS_CACHE = old_cache


def test_build_positions_opening_balance_row_gets_owner_from_settings(tmp_path):
    """OpeningPositions rows are seeded straight from InstrumentMaster, not a
    parsed broker export, so they have no PortfolioOwner of their own -
    settings.yaml is the only place they can get one."""
    loaded = _with_settings(_BASE_SETTINGS_YAML.format(portfolio_owners="OP: PERSON_A"), tmp_path)
    old_cache = settings_module._SETTINGS_CACHE
    try:
        settings_module._SETTINGS_CACHE = loaded

        investments_path = tmp_path / "ParsedInvestments.xlsx"
        _write_transactions(investments_path, [
            {"Broker": "OP", "Portfolio": "OP", "PortfolioOwner": "", "NormalizedInstrument": "OP-EUROOPPA PIENYHTIÖT A", "TransactionType": "SELL", "TradeDate": "2024-12-27", "Quantity": 0.5, "CashAmount": 30.0},
        ])

        instrument_master_path = tmp_path / "InstrumentMaster.xlsx"
        _write_instrument_master(instrument_master_path, [
            {"Broker": "OP", "Portfolio": "OP", "NormalizedInstrument": "OP-Eurooppa Pienyhtiöt A", "Date": "2013-10-10", "Quantity": 0.6},
        ])

        positions, _ = build_positions(investments_path, instrument_master_path)

        rows = positions[positions["NormalizedInstrument"] == "OP-EUROOPPA PIENYHTIÖT A"]
        assert list(rows["PortfolioOwner"]) == ["PERSON_A", "PERSON_A"]
    finally:
        settings_module._SETTINGS_CACHE = old_cache


def test_average_cost_basis_reduces_proportionally_on_partial_sell(tmp_path):
    """
    Real case this fixes (numbers here invented, not the real ones): a fund
    arrives as one lot, then a partial sell for proceeds that exceed the
    original cost. Under the default cash-flow model, CumulativeNetInvested
    goes positive (-1000 + 3000 = 2000), overstating the remaining
    position's unrealized gain. Opted into AVERAGE cost basis, the
    remaining cost basis must instead be reduced proportionally to the
    fraction of units sold: -1000 * (40/100) = -400.
    """
    investments_path = tmp_path / "ParsedInvestments.xlsx"
    _write_transactions(investments_path, [
        {"Broker": "OP", "Portfolio": "OP", "NormalizedInstrument": "OP-SUOMI A", "TransactionType": "VAIHTO - JÄTTÖ", "TradeDate": "2017-09-22", "Quantity": 100, "CashAmount": -1000},
        {"Broker": "OP", "Portfolio": "OP", "NormalizedInstrument": "OP-SUOMI A", "TransactionType": "SELL", "TradeDate": "2025-03-05", "Quantity": 60, "CashAmount": 3000},
    ])

    instrument_master_path = tmp_path / "InstrumentMaster.xlsx"
    _write_instrument_master(
        instrument_master_path, [],
        master_rows=[{"NormalizedInstrument": "OP-SUOMI A", "CostBasisMethod": "AVERAGE"}],
    )

    positions, stats = build_positions(investments_path, instrument_master_path)

    rows = positions[positions["NormalizedInstrument"] == "OP-SUOMI A"]
    assert list(rows["CumulativeQuantity"]) == pytest.approx([100, 40])
    assert rows["CumulativeNetInvested"].iloc[-1] == pytest.approx(-400.0, abs=0.01)
    assert stats["positive_net_invested_instruments"] == {}


def test_average_cost_basis_not_opted_in_keeps_cash_flow_behavior(tmp_path):
    """Same transactions as above but with no CostBasisMethod set - must
    keep today's existing (cash-flow) behavior unchanged."""
    investments_path = tmp_path / "ParsedInvestments.xlsx"
    _write_transactions(investments_path, [
        {"Broker": "OP", "Portfolio": "OP", "NormalizedInstrument": "OP-SUOMI A", "TransactionType": "VAIHTO - JÄTTÖ", "TradeDate": "2017-09-22", "Quantity": 100, "CashAmount": -1000},
        {"Broker": "OP", "Portfolio": "OP", "NormalizedInstrument": "OP-SUOMI A", "TransactionType": "SELL", "TradeDate": "2025-03-05", "Quantity": 60, "CashAmount": 3000},
    ])

    positions, _ = build_positions(investments_path, _no_instrument_master(tmp_path))

    rows = positions[positions["NormalizedInstrument"] == "OP-SUOMI A"]
    assert rows["CumulativeNetInvested"].iloc[-1] == pytest.approx(2000.0, abs=0.01)


def test_average_cost_basis_reaches_exactly_zero_after_full_sell(tmp_path):
    """A full exit under AVERAGE cost basis must land the remaining cost
    basis exactly at 0, not a residual positive/negative rounding value."""
    investments_path = tmp_path / "ParsedInvestments.xlsx"
    _write_transactions(investments_path, [
        {"Broker": "OP", "Portfolio": "OP", "NormalizedInstrument": "OP-AMERIKKA A", "TransactionType": "BUY", "TradeDate": "2020-01-01", "Quantity": 10, "CashAmount": -500},
        {"Broker": "OP", "Portfolio": "OP", "NormalizedInstrument": "OP-AMERIKKA A", "TransactionType": "SELL", "TradeDate": "2021-01-01", "Quantity": 10, "CashAmount": 800},
    ])

    instrument_master_path = tmp_path / "InstrumentMaster.xlsx"
    _write_instrument_master(
        instrument_master_path, [],
        master_rows=[{"NormalizedInstrument": "OP-AMERIKKA A", "CostBasisMethod": "AVERAGE"}],
    )

    positions, _ = build_positions(investments_path, instrument_master_path)

    rows = positions[positions["NormalizedInstrument"] == "OP-AMERIKKA A"]
    assert rows["CumulativeNetInvested"].iloc[-1] == pytest.approx(0.0, abs=1e-9)


def test_average_cost_basis_handles_multiple_buys_then_sell_dca_style(tmp_path):
    """
    Real case: OP-Maltillinen A has 63 monthly BUY rows (dollar-cost
    averaging) then a full sell - average cost basis must correctly sum
    every contribution and reduce it fully to 0 on the full exit, same as a
    single-lot purchase.
    """
    investments_path = tmp_path / "ParsedInvestments.xlsx"
    rows = [
        {"Broker": "OP", "Portfolio": "OP", "NormalizedInstrument": "OP-MALTILLINEN A", "TransactionType": "BUY", "TradeDate": f"2020-0{m}-10", "Quantity": 1, "CashAmount": -50}
        for m in range(1, 4)
    ]
    rows.append({"Broker": "OP", "Portfolio": "OP", "NormalizedInstrument": "OP-MALTILLINEN A", "TransactionType": "SELL", "TradeDate": "2021-01-01", "Quantity": 3, "CashAmount": 180})
    _write_transactions(investments_path, rows)

    instrument_master_path = tmp_path / "InstrumentMaster.xlsx"
    _write_instrument_master(
        instrument_master_path, [],
        master_rows=[{"NormalizedInstrument": "OP-MALTILLINEN A", "CostBasisMethod": "AVERAGE"}],
    )

    positions, _ = build_positions(investments_path, instrument_master_path)

    result_rows = positions[positions["NormalizedInstrument"] == "OP-MALTILLINEN A"]
    assert result_rows["CumulativeNetInvested"].iloc[-1] == pytest.approx(0.0, abs=1e-9)


_PORTFOLIO_TYPE_SETTINGS_YAML = """
project:
  name: "Test"
  locale: "fi_FI"
  default_currency: "EUR"

paths:
  budgeting_input: "input/budgeting"
  budgeting_output: "output/budgeting/ParsedTransactions.xlsx"
  budgeting_rules: "rules/budgeting/TransactionRules.xlsx"
  investment_input: "input/investments"
  investment_output: "output/investments/ParsedInvestments.xlsx"
  investment_rules: "rules/investments/InstrumentMaster.xlsx"

budgeting:
  default_include: "YES"
  source_bank_aliases: {}
  source_account_inference: {}

investments:
  portfolio_owners: {}
  portfolio_types:
    NORDNET:
      "1": "OSAKESAASTOTILI"
"""


def test_build_positions_backfills_blank_portfolio_type_from_settings(tmp_path):
    """Same reasoning as the PortfolioOwner backfill above - a row with no
    PortfolioType (parsed before the column existed, or from a broker export
    that never carries it) should get it from settings.yaml."""
    settings_path = tmp_path / "settings.yaml"
    settings_path.write_text(_PORTFOLIO_TYPE_SETTINGS_YAML, encoding="utf-8")
    loaded = AppSettings.load(settings_path=settings_path, example_path=Path("does-not-exist.yaml"))

    old_cache = settings_module._SETTINGS_CACHE
    try:
        settings_module._SETTINGS_CACHE = loaded

        path = tmp_path / "ParsedInvestments.xlsx"
        _write_transactions(path, [
            {"Broker": "NORDNET", "Portfolio": "1", "PortfolioOwner": "PERSON_A", "NormalizedInstrument": "SAMPO A", "TransactionType": "BUY", "TradeDate": "2021-01-01", "Quantity": 100, "CashAmount": -1000},
        ])

        positions, _ = build_positions(path, _no_instrument_master(tmp_path))

        assert list(positions["PortfolioType"]) == ["OSAKESAASTOTILI"]
    finally:
        settings_module._SETTINGS_CACHE = old_cache


def test_build_positions_carries_instrument_type_from_transactions(tmp_path):
    """
    InstrumentType is already resolved per-row on real InvestmentTransactions
    (via investment_common.apply_instrument_master() at parse time) - it
    should pass straight through to PortfolioPositions.xlsx, enabling a
    stocks/funds/cash split without a separate lookup against
    InstrumentMaster.xlsx.
    """
    path = tmp_path / "ParsedInvestments.xlsx"
    _write_transactions(path, [
        {"Broker": "NORDNET", "Portfolio": "1", "NormalizedInstrument": "SAMPO A", "InstrumentType": "STOCK", "TransactionType": "BUY", "TradeDate": "2021-01-01", "Quantity": 100, "CashAmount": -1000},
        {"Broker": "NORDNET", "Portfolio": "1", "NormalizedInstrument": "OP-SUOMI A", "InstrumentType": "FUND", "TransactionType": "BUY", "TradeDate": "2021-01-01", "Quantity": 10, "CashAmount": -100},
    ])

    positions, _ = build_positions(path, _no_instrument_master(tmp_path))

    by_instrument = positions.set_index("NormalizedInstrument")["InstrumentType"]
    assert by_instrument["SAMPO A"] == "STOCK"
    assert by_instrument["OP-SUOMI A"] == "FUND"


def test_build_positions_backfills_blank_instrument_type_from_master(tmp_path):
    """A transaction row somehow missing InstrumentType (e.g. parsed before
    the column existed) should get it from InstrumentMaster.xlsx by name,
    the same way a blank PortfolioType/PortfolioOwner gets backfilled from
    settings.yaml."""
    path = tmp_path / "ParsedInvestments.xlsx"
    _write_transactions(path, [
        {"Broker": "NORDNET", "Portfolio": "1", "NormalizedInstrument": "SAMPO A", "TransactionType": "BUY", "TradeDate": "2021-01-01", "Quantity": 100, "CashAmount": -1000},
    ])

    instrument_master_path = tmp_path / "InstrumentMaster.xlsx"
    _write_instrument_master(instrument_master_path, [], master_rows=[
        {"NormalizedInstrument": "SAMPO A", "InstrumentType": "STOCK"},
    ])

    positions, _ = build_positions(path, instrument_master_path)

    assert list(positions["InstrumentType"]) == ["STOCK"]


def test_build_positions_backfills_instrument_type_for_opening_positions(tmp_path):
    """Opening-position rows (seeded from InstrumentMaster's OpeningPositions
    sheet, never carrying InstrumentType of their own) must also resolve it
    from the same InstrumentMaster.xlsx, not stay permanently blank."""
    investments_path = tmp_path / "ParsedInvestments.xlsx"
    _write_transactions(investments_path, [
        {"Broker": "OP", "Portfolio": "OP", "NormalizedInstrument": "OP-EUROOPPA PIENYHTIÖT A", "TransactionType": "SELL", "TradeDate": "2024-12-27", "Quantity": 0.7761, "CashAmount": 30.0},
    ])

    instrument_master_path = tmp_path / "InstrumentMaster.xlsx"
    _write_instrument_master(
        instrument_master_path,
        [{"Broker": "OP", "Portfolio": "OP", "NormalizedInstrument": "OP-Eurooppa Pienyhtiöt A", "Date": "2013-10-10", "Quantity": 0.78}],
        master_rows=[{"NormalizedInstrument": "OP-EUROOPPA PIENYHTIÖT A", "InstrumentType": "FUND"}],
    )

    positions, _ = build_positions(investments_path, instrument_master_path)

    rows = positions[positions["NormalizedInstrument"] == "OP-EUROOPPA PIENYHTIÖT A"]
    assert list(rows["InstrumentType"]) == ["FUND", "FUND"]


def test_standalone_subscription_rights_never_become_a_holding(tmp_path):
    """
    Rights kept as their own NormalizedInstrument (every master row
    SUBSCRIPTION_RIGHT) are excluded entirely - otherwise Nordnet's
    "MO OTTO EMISSION YHT" (rights used up) is counted as a share add and
    leaves a phantom rights holding. The new shares, normalised into the
    parent stock via TEMPORARY_SHARE, carry the subscription cost through the
    VAIHTO conversion into the ordinary line.
    """
    path = tmp_path / "ParsedInvestments.xlsx"
    nordnet = {"Broker": "NORDNET", "Portfolio": "1"}
    _write_transactions(path, [
        {**nordnet, "NormalizedInstrument": "TESTCO B", "TransactionType": "BUY", "TradeDate": "2025-01-01", "Quantity": 50, "CashAmount": -1000},
        {**nordnet, "NormalizedInstrument": "TESTCO MO", "TransactionType": "JÄTTÖ IRROTUS", "TradeDate": "2025-02-01", "Quantity": 50, "CashAmount": 0},
        {**nordnet, "NormalizedInstrument": "TESTCO MO", "TransactionType": "MO OTTO EMISSION YHT", "TradeDate": "2025-02-10", "Quantity": 44, "CashAmount": 0},
        {**nordnet, "NormalizedInstrument": "TESTCO MO", "TransactionType": "POISTO AP OTTO", "TradeDate": "2025-02-12", "Quantity": 6, "CashAmount": 0},
        {**nordnet, "NormalizedInstrument": "TESTCO B", "TransactionType": "MERKINNÄN MAKSU", "TradeDate": "2025-02-10", "Quantity": 4, "CashAmount": -40},
        {**nordnet, "NormalizedInstrument": "TESTCO B", "TransactionType": "MERKINTÄ AP JÄTTÖ", "TradeDate": "2025-02-10", "Quantity": 4, "CashAmount": -40},
        {**nordnet, "NormalizedInstrument": "TESTCO B", "TransactionType": "VAIHTO AP-OTTO", "TradeDate": "2025-02-20", "Quantity": 4, "CashAmount": 0},
        {**nordnet, "NormalizedInstrument": "TESTCO B", "TransactionType": "VAIHTO AP-JÄTTÖ", "TradeDate": "2025-02-20", "Quantity": 4, "CashAmount": 0},
    ])
    master = tmp_path / "InstrumentMaster.xlsx"
    _write_instrument_master(master, [], master_rows=[
        {"NormalizedInstrument": "TESTCO B", "InstrumentType": "STOCK"},
        {"NormalizedInstrument": "TESTCO B", "InstrumentType": "TEMPORARY_SHARE"},
        {"NormalizedInstrument": "TESTCO MO", "InstrumentType": "SUBSCRIPTION_RIGHT"},
    ])

    positions, stats = build_positions(path, master)

    assert "TESTCO MO" not in set(positions["NormalizedInstrument"])
    rows = positions[positions["NormalizedInstrument"] == "TESTCO B"]
    assert rows["CumulativeQuantity"].iloc[-1] == 54.0
    assert rows["CumulativeNetInvested"].iloc[-1] == -1040.0
    assert "POISTO AP OTTO" not in stats["unhandled_types"]
    assert stats["negative_quantity_instruments"] == {}


def test_rights_normalised_into_parent_stock_keep_existing_handling(tmp_path):
    """
    Finnair/Faron-style: the rights' master row maps to the parent stock, so
    the name also has a STOCK row and is NOT a standalone right - the
    existing per-TransactionType handling must stay exactly as before.
    """
    path = tmp_path / "ParsedInvestments.xlsx"
    _write_transactions(path, [
        {"Broker": "NORDNET", "Portfolio": "1", "NormalizedInstrument": "TESTAIR", "TransactionType": "BUY", "TradeDate": "2025-01-01", "Quantity": 10, "CashAmount": -100},
        {"Broker": "NORDNET", "Portfolio": "1", "NormalizedInstrument": "TESTAIR", "InstrumentType": "SUBSCRIPTION_RIGHT", "TransactionType": "MO OTTO EMISSION YHT", "TradeDate": "2025-02-01", "Quantity": 7, "CashAmount": 0},
    ])
    master = tmp_path / "InstrumentMaster.xlsx"
    _write_instrument_master(master, [], master_rows=[
        {"NormalizedInstrument": "TESTAIR", "InstrumentType": "STOCK"},
        {"NormalizedInstrument": "TESTAIR", "InstrumentType": "SUBSCRIPTION_RIGHT"},
    ])

    positions, _ = build_positions(path, master)

    rows = positions[positions["NormalizedInstrument"] == "TESTAIR"]
    assert list(rows["CumulativeQuantity"]) == [10.0, 17.0]


def test_op_yhdistely_merges_interim_shares_into_ordinary_line(tmp_path):
    path = tmp_path / "ParsedInvestments.xlsx"
    _write_transactions(path, [
        {"Broker": "OP", "Portfolio": "OP", "NormalizedInstrument": "TESTCO B", "TransactionType": "BUY", "TradeDate": "2025-01-01", "Quantity": 30, "CashAmount": -600},
        {"Broker": "OP", "Portfolio": "OP", "NormalizedInstrument": "TESTCO INTERIM", "TransactionType": "BUY", "TradeDate": "2025-02-10", "Quantity": 3, "CashAmount": -30},
        {"Broker": "OP", "Portfolio": "OP", "NormalizedInstrument": "TESTCO INTERIM", "TransactionType": "YHDISTELY - OTTO", "TradeDate": "2025-02-20", "Quantity": 3, "CashAmount": 0},
        {"Broker": "OP", "Portfolio": "OP", "NormalizedInstrument": "TESTCO B", "TransactionType": "YHDISTELY - JÄTTÖ", "TradeDate": "2025-02-20", "Quantity": 3, "CashAmount": 0},
    ])

    positions, stats = build_positions(path, _no_instrument_master(tmp_path))

    b = positions[positions["NormalizedInstrument"] == "TESTCO B"]
    interim = positions[positions["NormalizedInstrument"] == "TESTCO INTERIM"]
    assert b["CumulativeQuantity"].iloc[-1] == 33.0
    assert interim["CumulativeQuantity"].iloc[-1] == 0.0
    assert "YHDISTELY - JÄTTÖ" not in stats["unhandled_types"]
    assert "YHDISTELY - OTTO" not in stats["unhandled_types"]
