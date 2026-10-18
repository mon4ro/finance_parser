from pathlib import Path

from finance_parser.budgeting.parsers import cash
from finance_parser.common import transaction_type_for_source_bank


FIXTURES = Path(__file__).resolve().parent / "fixtures" / "budgeting"


def test_cash_fixture_parses_expected_fields():
    path = FIXTURES / "cash_sample.xlsx"
    ok, reason = cash.can_parse(path)
    assert ok, reason

    df = cash.parse_file(path, "2026-09-13 12:00:00")
    row = df.iloc[0]

    assert row["SourceBank"] == "CASH"
    assert row["SourceAccount"] == "CASH"
    assert row["Amount"] == -5
    assert row["RawReceiver"] == "Kioski"
    assert row["Currency"] == "EUR"
    assert row["ValueDate"] == "2026-01-15"
    assert row["BookingDate"] == "2026-01-15"
    assert row["ExportDate"] == "2026-01-20"
    assert row["RawID"].startswith("CASH-")

    # Owner (renamed from "Source" 2026-09-23) DOES flow into the canonical
    # raw schema now, unlike most other CashEntries-only metadata - it's a
    # real per-row fact the person entering the row already states, not
    # something that needs inferring.
    assert row["Owner"] == "PERSONAL"


def test_cash_fixture_raw_export_preserves_owner_column():
    path = FIXTURES / "cash_sample.xlsx"
    raw = cash.parse_bank_raw_rows(path, "2026-09-13 12:00:00")
    row = raw.iloc[0]

    assert row["BankRawExportID"].startswith("CASHRAW-")
    assert row["SourceBank"] == "CASH"
    assert row["Owner"] == "PERSONAL"
    assert row["EntryID"] == "CASH-0001"


def test_cash_parses_native_excel_date_cells(tmp_path):
    """
    Manually typed rows in CashEntries.xlsx get auto-converted by Excel into
    real date-typed cells (not text), since Excel recognises the user's
    locale date format on entry. This must parse the same as plain ISO text.
    """
    from datetime import date
    from openpyxl import Workbook

    path = tmp_path / "native_date_cash.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = "CashEntries"
    ws.append(["EntryID", "Date", "Owner", "Amount", "Currency", "Description", "RawReceiver", "ExportDate"])
    ws.append(["CASH-0004", date(2026, 5, 10), "PERSONAL", -3, "EUR", "Kioski snack", "Kioski", date(2026, 9, 13)])
    wb.save(path)

    df = cash.parse_file(path, "2026-09-13 12:00:00")
    row = df.iloc[0]

    assert row["ValueDate"] == "2026-05-10"
    assert row["BookingDate"] == "2026-05-10"
    assert row["ExportDate"] == "2026-09-13"


def test_bank_raw_export_id_stable_across_date_cell_type(tmp_path):
    """
    A cell's date can be typed as plain text or converted by Excel/us into a
    native date - the identity of the audit row must not change just because
    the cell's type changed (this caused a real duplicate row in production:
    fixing CASH-0001's date cell type from text to a real date silently
    produced a second CashRawExport row for the same entry).
    """
    from datetime import date
    from openpyxl import Workbook

    text_path = tmp_path / "text_date.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = "CashEntries"
    ws.append(["EntryID", "Date", "Owner", "Amount", "Currency", "Description", "RawReceiver", "ExportDate"])
    ws.append(["CASH-0001", "2026-05-09", "PERSONAL", -5, "EUR", "Test item", "Yksityishenkilö", "2026-09-13"])
    wb.save(text_path)

    native_path = tmp_path / "native_date.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = "CashEntries"
    ws.append(["EntryID", "Date", "Owner", "Amount", "Currency", "Description", "RawReceiver", "ExportDate"])
    ws.append(["CASH-0001", date(2026, 5, 9), "PERSONAL", -5, "EUR", "Test item", "Yksityishenkilö", date(2026, 9, 13)])
    wb.save(native_path)

    raw_text = cash.parse_bank_raw_rows(text_path, "2026-09-13 12:00:00")
    raw_native = cash.parse_bank_raw_rows(native_path, "2026-09-13 12:00:00")

    assert raw_text.iloc[0]["BankRawExportID"] == raw_native.iloc[0]["BankRawExportID"]


def test_vinted_prefixed_entry_id_gets_vinted_source_bank_and_raw_id(tmp_path):
    from openpyxl import Workbook

    path = tmp_path / "cash_with_vinted_rows.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = "CashEntries"
    ws.append(["EntryID", "Date", "Owner", "Amount", "Currency", "Description", "RawReceiver", "ExportDate"])
    ws.append(["CASH-0001", "2026-05-09", "PERSON_A", -5, "EUR", "Kioski snack", "Kioski", "2026-09-13"])
    ws.append(["VINTED-0001", "2026-03-12", "PERSON_B", 20, "EUR", "Vinted sale: Test jacket", "VINTED", "2026-09-20"])
    ws.append(["VINTED-0002", "2026-03-16", "PERSON_B", -8, "EUR", "Vinted purchase: Test onesie", "VINTED", "2026-09-20"])
    wb.save(path)

    df = cash.parse_file(path, "2026-09-20 12:00:00")
    # EntryID is internal-only (used for hashing) and not part of RAW_COLUMNS,
    # so rows are identified by Description here instead.

    physical = df[df["Description"] == "Kioski snack"].iloc[0]
    assert physical["SourceBank"] == "CASH"
    assert physical["SourceAccount"] == "CASH"
    assert physical["RawID"].startswith("CASH-")

    sale = df[df["Description"] == "Vinted sale: Test jacket"].iloc[0]
    assert sale["SourceBank"] == "VINTED"
    assert sale["SourceAccount"] == "CASH"
    assert sale["RawID"].startswith("VINTED-")

    purchase = df[df["Description"] == "Vinted purchase: Test onesie"].iloc[0]
    assert purchase["SourceBank"] == "VINTED"
    assert purchase["Amount"] == -8


def test_vinted_prefixed_entry_id_reflected_in_bank_raw_export(tmp_path):
    from openpyxl import Workbook

    path = tmp_path / "cash_with_vinted_rows.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = "CashEntries"
    ws.append(["EntryID", "Date", "Owner", "Amount", "Currency", "Description", "RawReceiver", "ExportDate"])
    ws.append(["CASH-0001", "2026-05-09", "PERSON_A", -5, "EUR", "Kioski snack", "Kioski", "2026-09-13"])
    ws.append(["VINTED-0001", "2026-03-12", "PERSON_B", 20, "EUR", "Vinted sale: Test jacket", "VINTED", "2026-09-20"])
    wb.save(path)

    raw = cash.parse_bank_raw_rows(path, "2026-09-20 12:00:00")

    physical = raw[raw["EntryID"] == "CASH-0001"].iloc[0]
    assert physical["SourceBank"] == "CASH"

    sale = raw[raw["EntryID"] == "VINTED-0001"].iloc[0]
    assert sale["SourceBank"] == "VINTED"
    assert sale["BankRawExportID"].startswith("CASHRAW-")


def test_optional_type_column_maps_to_transaction_type_raw(tmp_path):
    from openpyxl import Workbook

    path = tmp_path / "cash_with_type_column.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = "CashEntries"
    ws.append(["EntryID", "Date", "Owner", "Amount", "Currency", "Description", "RawReceiver", "Type"])
    ws.append(["VINTED-0001", "2026-03-12", "PERSON_B", 20, "EUR", "Test jacket", "VINTED", "sale"])
    ws.append(["VINTED-0002", "2026-03-16", "PERSON_B", -8, "EUR", "Test onesie", "VINTED", "purchase"])
    ws.append(["CASH-0001", "2026-05-09", "PERSON_A", -5, "EUR", "Kioski snack", "Kioski", ""])
    wb.save(path)

    df = cash.parse_file(path, "2026-09-20 12:00:00")

    sale = df[df["Description"] == "Test jacket"].iloc[0]
    assert sale["TransactionTypeRaw"] == "SALE"

    purchase = df[df["Description"] == "Test onesie"].iloc[0]
    assert purchase["TransactionTypeRaw"] == "PURCHASE"

    physical = df[df["Description"] == "Kioski snack"].iloc[0]
    assert physical["TransactionTypeRaw"] == ""


def test_missing_type_column_defaults_to_blank_transaction_type_raw(tmp_path):
    from openpyxl import Workbook

    path = tmp_path / "cash_without_type_column.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = "CashEntries"
    ws.append(["EntryID", "Date", "Owner", "Amount", "RawReceiver"])
    ws.append(["CASH-0001", "2026-05-09", "PERSON_A", -5, "Kioski"])
    wb.save(path)

    df = cash.parse_file(path, "2026-09-20 12:00:00")

    assert df.iloc[0]["TransactionTypeRaw"] == ""


def test_transaction_type_for_vinted_source_bank_is_virtual():
    assert transaction_type_for_source_bank("VINTED") == "Virtual"
    assert transaction_type_for_source_bank("vinted") == "Virtual"
    assert transaction_type_for_source_bank("CASH") == "Cash"
    assert transaction_type_for_source_bank("OP") == "Bank"


def test_cash_raw_ids_differ_for_same_content_different_entry_id(tmp_path):
    from openpyxl import Workbook

    path = tmp_path / "two_identical_cash_purchases.xlsx"
    wb = Workbook()
    ws = wb.active
    ws.title = "CashEntries"
    ws.append(["EntryID", "Date", "Owner", "Amount", "Currency", "Description", "RawReceiver", "ExportDate"])
    ws.append(["CASH-0002", "2026-05-10", "PERSONAL", -2, "EUR", "Coffee", "Kioski", "2026-09-13"])
    ws.append(["CASH-0003", "2026-05-10", "PERSONAL", -2, "EUR", "Coffee", "Kioski", "2026-09-13"])
    wb.save(path)

    df = cash.parse_file(path, "2026-09-13 12:00:00")

    # Two genuinely separate transactions with identical date/amount/receiver
    # text must not collapse into a single RawID.
    assert len(df) == 2
    assert df.iloc[0]["RawID"] != df.iloc[1]["RawID"]


def _write_cash_workbook(path, rows, with_transaction_type=True):
    from openpyxl import Workbook

    header = ["EntryID", "Date", "Owner", "Amount", "Currency", "Description", "RawReceiver", "ExportDate"]
    if with_transaction_type:
        header.append("TransactionType")
    wb = Workbook()
    ws = wb.active
    ws.title = "CashEntries"
    ws.append(header)
    for row in rows:
        ws.append(row if with_transaction_type else row[:-1])
    wb.save(path)


def test_explicit_virtual_transaction_type_flows_to_unified(tmp_path):
    from finance_parser.common import raw_to_unified_rows

    path = tmp_path / "cash_virtual.xlsx"
    _write_cash_workbook(path, [
        ["CASH-0010", "2026-04-02", "PERSON_A", 300, "EUR", "Gift: test painting", "Test relative", "2026-04-05", "virtual"],
        ["CASH-0011", "2026-04-02", "PERSON_A", -300, "EUR", "Test painting", "Test art shop", "2026-04-05", "Virtual"],
    ])

    df = cash.parse_file(path, "2026-04-05 12:00:00")
    assert list(df["TransactionType"]) == ["Virtual", "Virtual"]
    assert all(df["SourceBank"] == "CASH")

    unified = raw_to_unified_rows(df)
    assert list(unified["TransactionType"]) == ["Virtual", "Virtual"]


def test_blank_transaction_type_falls_back_to_source_bank_default(tmp_path):
    from finance_parser.common import raw_to_unified_rows

    path = tmp_path / "cash_blank_type.xlsx"
    _write_cash_workbook(path, [
        ["CASH-0012", "2026-04-03", "PERSON_A", -4, "EUR", "Test snack", "Kioski", "2026-04-05", ""],
        ["VINTED-0010", "2026-04-03", "PERSON_B", 12, "EUR", "Vinted sale: Test scarf", "VINTED", "2026-04-05", None],
    ])

    unified = raw_to_unified_rows(cash.parse_file(path, "2026-04-05 12:00:00"))
    assert list(unified["TransactionType"]) == ["Cash", "Virtual"]


def test_disallowed_transaction_type_raises_with_entry_id(tmp_path):
    import pytest

    for bad in ["Bank", "Virtaul"]:
        path = tmp_path / f"cash_bad_{bad}.xlsx"
        _write_cash_workbook(path, [
            ["CASH-0013", "2026-04-04", "PERSON_A", -7, "EUR", "Test item", "Test shop", "2026-04-05", bad],
        ])
        with pytest.raises(ValueError, match="CASH-0013"):
            cash.parse_file(path, "2026-04-05 12:00:00")


def test_transaction_type_does_not_change_row_identity(tmp_path):
    row = ["CASH-0014", "2026-04-06", "PERSON_A", -9, "EUR", "Test item", "Test shop", "2026-04-07", "Virtual"]
    with_path = tmp_path / "with_type.xlsx"
    without_path = tmp_path / "without_type.xlsx"
    _write_cash_workbook(with_path, [row])
    _write_cash_workbook(without_path, [row], with_transaction_type=False)

    imported_at = "2026-04-07 12:00:00"
    assert cash.parse_file(with_path, imported_at).iloc[0]["RawID"] == cash.parse_file(without_path, imported_at).iloc[0]["RawID"]
    assert (
        cash.parse_bank_raw_rows(with_path, imported_at).iloc[0]["BankRawExportID"]
        == cash.parse_bank_raw_rows(without_path, imported_at).iloc[0]["BankRawExportID"]
    )
