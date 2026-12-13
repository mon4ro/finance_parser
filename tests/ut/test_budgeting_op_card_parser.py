from finance_parser.budgeting.parsers import op, op_card
from finance_parser.common import RAW_COLUMNS


HEADER = "Kirjauspäivä;Arvopäivä;Määrä;Kurssi;Selite;Maksaja;Saaja;Arkistointitunnus"


def _write_card_csv(path, rows):
    lines = [HEADER] + [";".join(r) for r in rows]
    path.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return path


def test_op_card_parses_domestic_purchase(tmp_path):
    path = _write_card_csv(tmp_path / "op_card_test.csv", [
        ["2026-03-04", "2026-03-03", "-12,50", "EUR", "Test purchase", "TEST CARDHOLDER", "TEST SHOP", "TESTARCHIVE001"],
    ])

    ok, reason = op_card.can_parse(path)
    assert ok, reason

    df = op_card.parse_file(path, "2026-03-05 12:00:00")
    assert list(df.columns) == RAW_COLUMNS
    row = df.iloc[0]

    assert row["SourceBank"] == "OP"
    assert row["BookingDate"] == "2026-03-04"
    assert row["ValueDate"] == "2026-03-03"
    assert row["Amount"] == -12.5
    assert row["Currency"] == "EUR"
    assert row["Rate"] == 1.0
    # Saaja is the counterparty; Maksaja (the cardholder) must never be used.
    assert row["RawReceiver"] == "TEST SHOP"
    assert row["ArchiveID"] == "TESTARCHIVE001"
    assert row["RawID"].startswith("OPCARD-")
    # Parser layer must leave classification fields blank.
    assert row["Owner"] == ""


def test_op_card_and_op_checking_parsers_do_not_overlap(tmp_path):
    path = _write_card_csv(tmp_path / "op_card_test.csv", [
        ["2026-03-04", "2026-03-03", "-1,00", "EUR", "Test", "TEST CARDHOLDER", "TEST SHOP", "TESTARCHIVE002"],
    ])
    assert op_card.can_parse(path)[0]
    assert not op.can_parse(path)[0]


def test_op_card_untested_currency_shapes_warn(tmp_path, capsys):
    assert op_card.resolve_currency_and_rate("") == ("EUR", 1.0)
    assert op_card.resolve_currency_and_rate("EUR") == ("EUR", 1.0)
    assert capsys.readouterr().out == ""

    currency, rate = op_card.resolve_currency_and_rate("1,2345")
    assert currency == "EUR"
    assert rate == 1.2345
    assert "WARNING" in capsys.readouterr().out

    assert op_card.resolve_currency_and_rate("usd") == ("USD", 1.0)
    assert "WARNING" in capsys.readouterr().out


def test_op_card_raw_export_id_is_stable_across_files(tmp_path):
    row = ["2026-03-04", "2026-03-03", "-7,00", "EUR", "Test", "TEST CARDHOLDER", "TEST SHOP", "TESTARCHIVE003"]
    a = op_card.parse_bank_raw_rows(_write_card_csv(tmp_path / "a.csv", [row]), "2026-03-05 12:00:00")
    b = op_card.parse_bank_raw_rows(_write_card_csv(tmp_path / "b.csv", [row]), "2026-03-06 12:00:00")
    assert a.iloc[0]["BankRawExportID"].startswith("OPCARDRAW-")
    assert a.iloc[0]["BankRawExportID"] == b.iloc[0]["BankRawExportID"]
