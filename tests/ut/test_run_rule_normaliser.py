from pathlib import Path

from openpyxl import Workbook, load_workbook

from finance_parser.budgeting.transaction_normaliser import (
    find_rule_by_id,
    load_rules,
    run_rule_command,
)


RULES_HEADER = [
    "RuleID", "Enabled", "Priority", "RuleName", "RuleGroup",
    "FieldToSearch", "MatchType", "Pattern", "CaseSensitive",
    "SetNormalizedReceiver", "SetInclude", "SetOwner",
    "SetSupercategory", "SetCategory", "SetSubcategory", "SetComments",
    "StopIfMatched", "OverwriteMode", "Notes",
    "SourceBank", "SourceAccount", "ConditionField", "ConditionMatchType", "ConditionPattern",
]


def make_rules_workbook(path: Path) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "TransactionRules"
    ws.append(RULES_HEADER)
    # Higher priority (lower number) rule also targeting NormalizedReceiver
    # for a different, more specific pattern - proves the simulation still
    # respects real priority ordering, not just "the one rule we named".
    ws.append([
        "BR0050", "YES", 50, "Specific override", "TEST",
        "RawReceiver", "EQUALS", "ABC-LATAUS HOK-ELANTO SPECIAL", "NO",
        "SOMETHING_ELSE", None, None,
        None, None, None, None,
        "YES", "BLANK_ONLY", None,
        None, None, None, None, None,
    ])
    ws.append([
        "BR0290", "YES", 100, "S-BONUS receiver normalisation", "RECEIVER",
        "RawReceiver", "EQUALS", "HOK-ELANTO", "NO",
        "S-BONUS", None, None,
        None, None, None, None,
        "YES", "BLANK_ONLY", None,
        None, None, "Description", "REGEX", "^(BONUS|MAKSUTAPAETU)$",
    ])
    ws.append([
        "BR0999", "NO", 100, "Disabled rule", "TEST",
        "RawReceiver", "CONTAINS", "WHATEVER", "NO",
        "SHOULD_NOT_APPEAR", None, None,
        None, None, None, None,
        "YES", "BLANK_ONLY", None,
        None, None, None, None, None,
    ])
    wb.save(path)


def make_transactions_workbook(path: Path, rows: list[list[object]]) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "UnifiedTransactions"
    ws.append([
        "UnifiedID", "RawID", "SourceBank", "SourceAccount", "TransactionType", "Include", "Amount",
        "RawReceiver", "NormalizedReceiver", "Description", "Message",
        "Supercategory", "Category", "Subcategory", "Owner", "Review/Notes",
    ])
    for row in rows:
        ws.append(row)
    wb.save(path)


def base_row(unified_id, raw_receiver, description="BONUS", normalized_receiver=""):
    return [unified_id, f"R{unified_id}", "SPANKKI", "SPANKKI", "Bank", "YES", -5, raw_receiver, normalized_receiver, description, "", "", "", "", "", ""]


def test_run_rule_fills_a_blank_field(tmp_path):
    workbook = tmp_path / "ParsedTransactions.xlsx"
    rules = tmp_path / "TransactionRules.xlsx"
    make_rules_workbook(rules)
    make_transactions_workbook(workbook, [base_row("U1", "HOK-ELANTO")])

    run_rule_command(workbook, rules, "BR0290", apply_all=True, apply_rows=None, dry_run=False)

    wb = load_workbook(workbook)
    assert wb["UnifiedTransactions"]["I2"].value == "S-BONUS"
    wb.close()


def test_run_rule_corrects_a_stale_non_blank_field(tmp_path):
    """
    The actual new capability: this row is genuinely in BR0290's scope
    (RawReceiver=HOK-ELANTO, Description=MAKSUTAPAETU matches its
    condition) but NormalizedReceiver already holds a stale wrong value -
    a normal rerun would never touch this (BLANK_ONLY protects non-blank
    cells). --run-rule must correct it to S-BONUS.
    """
    workbook = tmp_path / "ParsedTransactions.xlsx"
    rules = tmp_path / "TransactionRules.xlsx"
    make_rules_workbook(rules)
    make_transactions_workbook(workbook, [base_row("U1", "HOK-ELANTO", description="MAKSUTAPAETU", normalized_receiver="WRONG_VALUE")])

    run_rule_command(workbook, rules, "BR0290", apply_all=True, apply_rows=None, dry_run=False)

    wb = load_workbook(workbook)
    assert wb["UnifiedTransactions"]["I2"].value == "S-BONUS"
    wb.close()


def test_run_rule_leaves_out_of_condition_row_untouched_rather_than_clearing(tmp_path):
    """
    This mirrors the real ABC-lataus incident: RawReceiver=HOK-ELANTO
    matches BR0290's own MatchField/Pattern, but Description=KORTTIOSTO
    fails its ConditionField/ConditionPattern (BONUS/MAKSUTAPAETU only) -
    so the row is out of scope. The recomputed value would be blank (no
    rule matches), and --run-rule deliberately never proposes clearing a
    field to blank - so a stale wrong value here is left as-is, not wiped.
    """
    workbook = tmp_path / "ParsedTransactions.xlsx"
    rules = tmp_path / "TransactionRules.xlsx"
    make_rules_workbook(rules)
    make_transactions_workbook(workbook, [base_row("U1", "HOK-ELANTO", description="KORTTIOSTO", normalized_receiver="S-BONUS")])

    run_rule_command(workbook, rules, "BR0290", apply_all=True, apply_rows=None, dry_run=False)

    wb = load_workbook(workbook)
    assert wb["UnifiedTransactions"]["I2"].value == "S-BONUS"
    wb.close()


def test_run_rule_dry_run_does_not_write(tmp_path):
    workbook = tmp_path / "ParsedTransactions.xlsx"
    rules = tmp_path / "TransactionRules.xlsx"
    make_rules_workbook(rules)
    make_transactions_workbook(workbook, [base_row("U1", "HOK-ELANTO")])

    run_rule_command(workbook, rules, "BR0290", apply_all=False, apply_rows=None, dry_run=True)

    wb = load_workbook(workbook)
    assert wb["UnifiedTransactions"]["I2"].value in (None, "")
    wb.close()


def test_run_rule_apply_rows_writes_only_the_named_subset(tmp_path):
    workbook = tmp_path / "ParsedTransactions.xlsx"
    rules = tmp_path / "TransactionRules.xlsx"
    make_rules_workbook(rules)
    make_transactions_workbook(workbook, [
        base_row("U1", "HOK-ELANTO"),
        base_row("U2", "HOK-ELANTO"),
    ])

    run_rule_command(workbook, rules, "BR0290", apply_all=False, apply_rows=["U1"], dry_run=False)

    wb = load_workbook(workbook)
    ws = wb["UnifiedTransactions"]
    assert ws["I2"].value == "S-BONUS"  # U1
    assert ws["I3"].value in (None, "")  # U2 left alone
    wb.close()


def test_find_rule_by_id_errors_clearly_for_a_disabled_rule(tmp_path):
    rules = tmp_path / "TransactionRules.xlsx"
    make_rules_workbook(rules)
    all_rules = load_rules(rules)
    try:
        find_rule_by_id("BR0999", all_rules, path=rules)
        assert False, "expected ValueError"
    except ValueError as exc:
        assert "disabled" in str(exc).lower()


def test_find_rule_by_id_errors_clearly_for_a_categoriser_prefixed_rule_id(tmp_path):
    rules = tmp_path / "TransactionRules.xlsx"
    make_rules_workbook(rules)
    all_rules = load_rules(rules)
    try:
        find_rule_by_id("CR0267", all_rules, path=rules)
        assert False, "expected ValueError"
    except ValueError as exc:
        assert "categoriser" in str(exc).lower()


def protected_row(unified_id, raw_receiver, description="MAKSUTAPAETU", normalized_receiver="MANUAL NAME"):
    row = base_row(unified_id, raw_receiver, description=description, normalized_receiver=normalized_receiver)
    row[-1] = "Reviewed by hand"
    return row


def _read_normalized_receivers(workbook):
    wb = load_workbook(workbook)
    ws = wb["UnifiedTransactions"]
    values = [ws.cell(r, 9).value for r in range(2, ws.max_row + 1)]
    wb.close()
    return values


def _no_prompt(prompt=""):
    raise AssertionError(f"unexpected prompt: {prompt!r}")


def test_run_rule_skips_review_notes_protected_rows_by_default(tmp_path, monkeypatch, capsys):
    workbook = tmp_path / "ParsedTransactions.xlsx"
    rules = tmp_path / "TransactionRules.xlsx"
    make_rules_workbook(rules)
    make_transactions_workbook(workbook, [
        protected_row("U1", "HOK-ELANTO"),
        base_row("U2", "HOK-ELANTO", description="MAKSUTAPAETU", normalized_receiver="WRONG_VALUE"),
    ])
    monkeypatch.setattr("builtins.input", _no_prompt)

    run_rule_command(workbook, rules, "BR0290", apply_all=True, apply_rows=None, dry_run=False)

    assert _read_normalized_receivers(workbook) == ["MANUAL NAME", "S-BONUS"]
    assert "Skipped 1 matching row(s) protected by Review/Notes" in capsys.readouterr().out


def test_brute_force_requires_typed_rule_id_even_with_apply(tmp_path, monkeypatch, capsys):
    workbook = tmp_path / "ParsedTransactions.xlsx"
    rules = tmp_path / "TransactionRules.xlsx"
    make_rules_workbook(rules)
    make_transactions_workbook(workbook, [protected_row("U1", "HOK-ELANTO")])
    prompts = []

    def typed(prompt=""):
        prompts.append(prompt)
        return "BR0290"

    monkeypatch.setattr("builtins.input", typed)

    run_rule_command(workbook, rules, "BR0290", apply_all=True, apply_rows=None, dry_run=False, brute_force=True)

    assert len(prompts) == 1 and "BR0290" in prompts[0]
    assert "[PROTECTED]" in capsys.readouterr().out
    assert _read_normalized_receivers(workbook) == ["S-BONUS"]


def test_brute_force_wrong_confirmation_aborts_without_writing(tmp_path, monkeypatch):
    workbook = tmp_path / "ParsedTransactions.xlsx"
    rules = tmp_path / "TransactionRules.xlsx"
    make_rules_workbook(rules)
    make_transactions_workbook(workbook, [protected_row("U1", "HOK-ELANTO")])
    before = workbook.read_bytes()

    for answer in ["y", "", "br0290 "]:
        monkeypatch.setattr("builtins.input", lambda prompt="", a=answer: a)
        run_rule_command(workbook, rules, "BR0290", apply_all=False, apply_rows=["U1"], dry_run=False, brute_force=True)

    assert workbook.read_bytes() == before


def test_brute_force_dry_run_reports_without_prompting(tmp_path, monkeypatch, capsys):
    workbook = tmp_path / "ParsedTransactions.xlsx"
    rules = tmp_path / "TransactionRules.xlsx"
    make_rules_workbook(rules)
    make_transactions_workbook(workbook, [protected_row("U1", "HOK-ELANTO")])
    monkeypatch.setattr("builtins.input", _no_prompt)

    run_rule_command(workbook, rules, "BR0290", apply_all=False, apply_rows=None, dry_run=True, brute_force=True)

    assert "[PROTECTED]" in capsys.readouterr().out
    assert _read_normalized_receivers(workbook) == ["MANUAL NAME"]


def test_brute_force_without_protected_rows_needs_no_confirmation(tmp_path, monkeypatch):
    workbook = tmp_path / "ParsedTransactions.xlsx"
    rules = tmp_path / "TransactionRules.xlsx"
    make_rules_workbook(rules)
    make_transactions_workbook(workbook, [base_row("U1", "HOK-ELANTO")])
    monkeypatch.setattr("builtins.input", _no_prompt)

    run_rule_command(workbook, rules, "BR0290", apply_all=True, apply_rows=None, dry_run=False, brute_force=True)

    assert _read_normalized_receivers(workbook) == ["S-BONUS"]
