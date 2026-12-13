from __future__ import annotations

from pathlib import Path

import pandas as pd

from finance_parser.common import (
    RAW_COLUMNS,
    file_modified_date,
    format_date,
    infer_source_account_from_filename,
    normalise_amount,
    normalise_header,
    normalise_text,
    read_input_file,
    stable_hash,
)


# OP's credit-card statement export - a genuinely different column shape
# from op.py's checking-account export, not just a different filename.
# Reuses SOURCE_BANK="OP" (same institution, same settings.yaml filename/
# owner configuration path as op.py) but keeps its own raw-export sheet and
# RawID prefix since the column shape is incompatible.
SOURCE_BANK = "OP"
BANK_RAW_SHEET = "OPCardRawExport"
# RawID prefix: OPCARD-

OP_CARD_COLUMNS = [
    "Kirjauspäivä",
    "Arvopäivä",
    "Määrä",
    "Kurssi",
    "Selite",
    "Maksaja",
    "Saaja",
    "Arkistointitunnus",
]

REQUIRED_COLUMNS = OP_CARD_COLUMNS


def can_parse(path: Path) -> tuple[bool, str]:
    try:
        df = read_input_file(path, required_columns=REQUIRED_COLUMNS)
        columns = set(normalise_header(c) for c in df.columns)
        missing = [c for c in REQUIRED_COLUMNS if c not in columns]
        if missing:
            return False, f"Missing OP card columns: {', '.join(missing[:6])}"
        return True, "Matched OP card column set"
    except Exception as exc:
        return False, str(exc)


def resolve_currency_and_rate(kurssi_value: object) -> tuple[str, float]:
    """
    "Kurssi" ("rate") is OP's own field name, but on domestic EUR purchases
    it carries the literal text "EUR" rather than a number - i.e. it reports
    the settlement currency directly. Currency here means the currency of
    Amount (as in every other parser), and Määrä is the settled EUR amount.

    Only the domestic case has been seen in real data. Two untested shapes
    are handled best-effort and print a warning so the first real
    occurrence gets checked rather than trusted blindly:
      - a decimal rate (e.g. "1,0325"): Amount assumed still EUR, rate kept;
      - any currency code other than EUR: passed through as-is.
    """
    text = normalise_text(kurssi_value)
    if not text or text.upper() == "EUR":
        return "EUR", 1.0

    if text.replace(",", "").replace(".", "").replace("-", "").isdigit():
        try:
            rate = normalise_amount(text)
        except ValueError:
            rate = 1.0
        print(
            f"WARNING: OP card row has a numeric Kurssi ({text!r}) - foreign-currency "
            "handling is untested; verify Amount/Currency/Rate for this row."
        )
        return "EUR", rate

    print(
        f"WARNING: OP card row has non-EUR Kurssi ({text!r}) - untested; "
        "verify Amount/Currency/Rate for this row."
    )
    return text.upper(), 1.0


def make_raw_id(row: pd.Series) -> str:
    return "OPCARD-" + stable_hash([
        row.get("SourceAccount", ""),
        format_date(row.get("ValueDate", "")),
        normalise_amount(row.get("Amount", 0)),
        row.get("RawReceiver", ""),
        row.get("Description", ""),
        row.get("ArchiveID", ""),
    ])


def parse_file(path: Path, imported_at: str) -> pd.DataFrame:
    df = read_input_file(path, required_columns=REQUIRED_COLUMNS)

    missing = [c for c in REQUIRED_COLUMNS if c not in df.columns]
    if missing:
        available = ", ".join(map(str, df.columns))
        raise ValueError(
            f"{path.name} is missing required OP card column(s): {', '.join(missing)}\n"
            f"Available columns detected: {available}"
        )

    df = df.copy()
    df = df[df["Määrä"].notna()]
    df = df[df["Määrä"].astype(str).str.strip() != ""]
    df = df[df["Arvopäivä"].notna()]
    df = df[df["Arvopäivä"].astype(str).str.strip() != ""]

    out = pd.DataFrame(index=df.index)

    out["SourceAccount"] = infer_source_account_from_filename(path, SOURCE_BANK)
    out["SourceBank"] = SOURCE_BANK
    out["ExportDate"] = file_modified_date(path)
    out["ImportedAt"] = imported_at
    out["BookingDate"] = df["Kirjauspäivä"].map(format_date)
    out["ValueDate"] = df["Arvopäivä"].map(format_date)
    out["Amount"] = df["Määrä"].map(normalise_amount)
    out["TransactionTypeRaw"] = ""
    out["Description"] = df["Selite"].map(normalise_text)
    # Saaja (not Maksaja) is always the real counterparty here: Maksaja is
    # the cardholder, a constant across every row on this card, never a
    # genuine transaction counterparty the way it can be on a checking
    # account - a card refund still shows the same merchant in Saaja, so
    # no sign-based swap is needed (unlike nordea.py's choose_raw_receiver).
    out["RawReceiver"] = df["Saaja"].map(normalise_text)
    out["ReceiverAccount"] = ""
    out["ReceiverBankBIC"] = ""
    out["Reference"] = ""
    out["Message"] = ""
    out["ArchiveID"] = df["Arkistointitunnus"].map(normalise_text)
    out["Balance"] = ""
    out["CurrencyAmount"] = ""

    currency_and_rate = df["Kurssi"].map(resolve_currency_and_rate)
    out["Currency"] = currency_and_rate.map(lambda pair: pair[0])
    out["Rate"] = currency_and_rate.map(lambda pair: pair[1])

    out["MerchantArea"] = ""
    out["MerchantCategory"] = ""
    out["SourceFile"] = path.name
    out["Owner"] = ""
    out["TransactionType"] = ""

    out["RawID"] = out.apply(make_raw_id, axis=1)

    return out[RAW_COLUMNS]


def make_bank_raw_export_id(row: pd.Series, source_file: str = "") -> str:
    """
    Deliberately excludes SourceFile/ExportDate/ImportedAt/inferred
    SourceAccount - same reasoning as op.py's make_bank_raw_export_id - so
    overlapping exports of the same real card statement produce the same ID.
    """
    return "OPCARDRAW-" + stable_hash([
        SOURCE_BANK,
        row.get("Arkistointitunnus", ""),
        row.get("Arvopäivä", ""),
        row.get("Kirjauspäivä", ""),
        row.get("Määrä", ""),
        row.get("Saaja", ""),
    ], length=16)


def parse_bank_raw_rows(path: Path, imported_at: str) -> pd.DataFrame:
    df = read_input_file(path, required_columns=REQUIRED_COLUMNS).copy()
    df.columns = [normalise_header(c) for c in df.columns]

    df = df.loc[
        ~df.apply(lambda r: all(normalise_text(v) == "" for v in r), axis=1)
    ].copy()

    source_account = infer_source_account_from_filename(path, SOURCE_BANK)

    df.insert(0, "BankRawExportID", [
        make_bank_raw_export_id(row, path.name) for _, row in df.iterrows()
    ])
    df.insert(1, "SourceBank", SOURCE_BANK)
    df.insert(2, "SourceAccount", source_account)
    df.insert(3, "SourceFile", path.name)
    df.insert(4, "ExportDate", file_modified_date(path))
    df.insert(5, "ImportedAt", imported_at)

    return df
