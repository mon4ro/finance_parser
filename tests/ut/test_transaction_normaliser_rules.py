import pandas as pd

from finance_parser.budgeting.transaction_normaliser import Rule, apply_rules, rule_matches


def make_rule(**kwargs):
    defaults = dict(
        rule_id="T1",
        enabled=True,
        priority=100,
        rule_name="test",
        rule_group="RECEIVER",
        field_to_search="RawReceiver",
        match_type="CONTAINS",
        pattern="prisma",
        case_sensitive=False,
        set_values={"NormalizedReceiver": "PRISMA"},
        condition_field="",
        condition_match_type="",
        condition_pattern="",
        stop_if_matched=True,
        overwrite_mode="BLANK_ONLY",
    )
    defaults.update(kwargs)
    return Rule(**defaults)


def test_contains_is_case_insensitive_by_default():
    rule = make_rule(pattern="prisma", case_sensitive=False)
    assert rule_matches(rule, "ABC Prisma Espoo")


def test_all_contains_requires_all_parts():
    rule = make_rule(match_type="ALL_CONTAINS", pattern="Alpha|Beta")
    assert rule_matches(rule, "Alpha and Beta")
    assert not rule_matches(rule, "Alpha only")


def test_dynamic_regex_group_from_message_with_condition():
    df = pd.DataFrame([{
        "RawReceiver": "Trustly group AB",
        "Message": "maksu saaja: Example Merchant, viite 123",
        "NormalizedReceiver": "",
        "Include": "",
        "Owner": "",
        "Supercategory": "",
        "Category": "",
        "Subcategory": "",
        "Comments": "",
    }])

    rule = make_rule(
        field_to_search="Message",
        match_type="REGEX",
        pattern=r"saaja:\s*([^,;\n\r]+)",
        set_values={"NormalizedReceiver": "{REGEX_GROUP_1_UPPER}"},
        condition_field="RawReceiver",
        condition_match_type="CONTAINS",
        condition_pattern="Trustly group AB",
    )

    out, stats = apply_rules(df, [rule])
    assert out.loc[0, "NormalizedReceiver"] == "EXAMPLE MERCHANT"
    assert stats["fields_updated"] == 1


def _review_notes_df(notes_values):
    return pd.DataFrame([
        {
            "UnifiedID": f"U{i}",
            "TransactionType": "Bank",
            "RawReceiver": "Prisma Espoo",
            "NormalizedReceiver": "MANUAL NAME",
            "Include": "YES",
            "Review/Notes": notes,
        }
        for i, notes in enumerate(notes_values, start=1)
    ])


def test_force_rule_does_not_override_row_with_review_notes():
    df = _review_notes_df(["Checked by hand", ""])
    rule = make_rule(set_values={"NormalizedReceiver": "PRISMA", "Include": "NO"}, overwrite_mode="FORCE")

    updated, stats = apply_rules(df, [rule])

    assert updated.loc[0, "NormalizedReceiver"] == "MANUAL NAME"
    assert updated.loc[0, "Include"] == "YES"
    assert updated.loc[1, "NormalizedReceiver"] == "PRISMA"
    assert updated.loc[1, "Include"] == "NO"
    assert stats["rows_protected_by_review_notes"] == 1


def test_blank_only_fill_also_skips_row_with_review_notes():
    df = _review_notes_df(["Checked by hand"])
    df.loc[0, "NormalizedReceiver"] = ""

    updated, stats = apply_rules(df, [make_rule()])

    assert updated.loc[0, "NormalizedReceiver"] == ""
    assert stats["rows_protected_by_review_notes"] == 1


def test_whitespace_only_review_notes_counts_as_blank():
    df = _review_notes_df(["   "])

    updated, stats = apply_rules(df, [make_rule(overwrite_mode="FORCE")])

    assert updated.loc[0, "NormalizedReceiver"] == "PRISMA"
    assert stats["rows_protected_by_review_notes"] == 0


def test_respect_review_notes_false_reaches_protected_rows():
    df = _review_notes_df(["Checked by hand"])

    updated, _ = apply_rules(df, [make_rule(overwrite_mode="FORCE")], respect_review_notes=False)

    assert updated.loc[0, "NormalizedReceiver"] == "PRISMA"
