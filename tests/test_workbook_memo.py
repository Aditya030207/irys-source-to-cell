from contextlib import closing
from copy import deepcopy

from docx import Document
from openpyxl import Workbook, load_workbook
import pytest

from scripts.demo_workbook_cells import ORIGINAL
from src.swarm.workbook_memo import check_memo


def inspect(workbook_path, memo, rules):
    with closing(load_workbook(workbook_path, read_only=True)) as workbook:
        return check_memo(workbook, memo, rules)


def field(identifier, kind, workbook_column, memo_column, **options):
    return dict(id=identifier, kind=kind, workbook_column=workbook_column, memo_column=memo_column, **options)


BASE = {
    "id": "reinvestment-base",
    "sheet": "Deviation Register",
    "row": 3,
    "workbook_identity": {"column": "C", "value": "Asset Sale Reinvestment Base Period"},
    "memo": {"paragraph": 911, "identity": {"column": 1, "value": "ISSUE_004"}},
    "fields": [field("baseline", "duration", "D", 3, memo_label="Base"),
               field("draft", "duration", "E", 4, memo_label="Base"),
               field("severity", "severity", "G", 6)],
}
MARGIN = {
    "id": "tlb-margin",
    "sheet": "Deviation Report",
    "row": 2,
    "workbook_identity": {"column": "C", "value": "Term Loan B Interest Rate Margin"},
    "memo": {"paragraph": 99, "identity": {"column": 2, "value": "ISSUE_001"}},
    "fields": [field("baseline", "rate", "D", 3, memo_label="TLB Margin"),
               field("draft", "rate", "E", 4, memo_label="TLB Margin"),
               field("severity", "severity", "H", 5)],
}


def test_published_banking_memo_checks_explicit_fields_and_detects_swapped_values(tmp_path):
    original_memo = ORIGINAL.with_name("executive-summary.docx")
    extension = deepcopy(BASE)
    extension["id"] = "reinvestment-extension"
    extension["row"] = 4
    extension["workbook_identity"]["value"] = "Asset Sale Reinvestment Extension"
    for rule_field in extension["fields"][:2]:
        rule_field["memo_label"] = "Extension"
    rules = [BASE, extension, MARGIN]
    results = inspect(ORIGINAL, original_memo, rules)
    assert [item["status"] for item in results] == ["verified", "verified", "verified"]
    assert results[0]["checks"][0]["locations"] == ["Deviation Register!D3", "executive-summary.docx paragraph 911, column 3"]
    assert results[2]["checks"][1]["evidence"][0]["value"] == "425 bps"

    document = Document(original_memo)
    paragraph = document.paragraphs[910]
    paragraph.text = (paragraph.text.replace("365 days", "PLACEHOLDER")
                      .replace("270 days", "365 days").replace("PLACEHOLDER", "270 days"))
    changed = tmp_path / "memo.docx"
    document.save(changed)
    results = inspect(ORIGINAL, changed, rules)
    assert [item["status"] for item in results] == ["mismatch", "verified", "verified"]
    assert [item["status"] for item in results[0]["checks"]] == ["mismatch", "mismatch", "verified"]


def test_published_banking_memo_preserves_a_scoped_existing_severity_mismatch():
    rule = deepcopy(MARGIN)
    rule["row"] = 3
    rule["workbook_identity"]["value"] = "Revolving Credit Facility SOFR Floor"
    rule["memo"] = {"paragraph": 909, "identity": {"column": 1, "value": "ISSUE_002"}}
    rule["fields"] = [field("severity", "severity", "H", 6)]
    result, = inspect(ORIGINAL, ORIGINAL.with_name("executive-summary.docx"), [rule])
    assert result["status"] == "mismatch"
    assert [item["value"] for item in result["checks"][0]["evidence"]] == ["medium", "high"]


def write_case(tmp_path, memo_content):
    workbook = Workbook()
    workbook.active.title = "Register"
    workbook.active.append(["Issue", "Draft Duration", "Direction", "Draft Rate"])
    workbook.active.append(["Matter A", "10 Days", "Favors Lenders", "4.25%"])
    workbook_path = tmp_path / "register.xlsx"
    workbook.save(workbook_path)

    memo_path = tmp_path / "review.docx"
    document = Document()
    table = document.add_table(rows=2, cols=4)
    for cell, text in zip(table.rows[1].cells, memo_content):
        cell.text = text
    document.save(memo_path)
    return workbook_path, memo_path


def test_native_table_requires_explicit_direction_and_abstains_on_ambiguous_values(tmp_path):
    paths = write_case(tmp_path, ["Matter A", "Draft: 10 days\nDraft: 14 days",
                                 "Favors the Borrower", "425 bps or 5%"])
    rule = dict(id="matter-a", sheet="Register", row=2, workbook_identity=dict(column="A", value="Matter A"),
                memo=dict(table=1, row=2, identity=dict(column=1, value="Matter A")),
                fields=[field("duration", "duration", "B", 2, memo_label="Draft"),
                        field("direction", "direction", "C", 3), field("rate", "rate", "D", 4)])
    result, = inspect(*paths, [rule])
    assert result["status"] == "mismatch"
    assert [check["status"] for check in result["checks"]] == ["unverified", "mismatch", "unverified"]
    assert result["checks"][1]["locations"] == ["Register!C2", "review.docx table 1, row 2, column 3"]


def test_row_identity_must_match_before_value_comparison(tmp_path):
    paths = write_case(tmp_path, ["Matter B", "10 days", "Favors Lenders", "425 bps"])
    rule = dict(id="matter-a", sheet="Register", row=2, workbook_identity=dict(column="A", value="Matter A"),
                memo=dict(table=1, row=2, identity=dict(column=1, value="Matter A")),
                fields=[field("draft", "duration", "B", 2)])
    result, = inspect(*paths, [rule])
    assert result["status"] == "unverified"
    assert not result["checks"]

    rule["memo"]["row"] = 3
    result, = inspect(*paths, [rule])
    assert result["status"] == "missing"
    assert result["locations"] == ["Register!A2", "review.docx table 1, row 3, column 1"]


def test_read_only_workbook_normalizes_a_percentage_cell_and_refuses_a_formula(tmp_path):
    _, memo = write_case(tmp_path, ["Matter A", "10 days", "Favors Lenders", "425 bps"])
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Register"
    sheet.append(["Issue", "Draft Duration", "Direction", "Draft Rate"])
    sheet.append(["Matter A", "10 days", "Favors Lenders", 0.0425])
    sheet["D2"].number_format = "0.00%"
    path = tmp_path / "rate.xlsx"
    workbook.save(path)
    rule = dict(id="matter-a", sheet="Register", row=2, workbook_identity=dict(column="A", value="Matter A"),
                memo=dict(table=1, row=2, identity=dict(column=1, value="Matter A")),
                fields=[field("rate", "rate", "D", 4)])
    match, = inspect(path, memo, [rule])
    assert match["status"] == "verified"
    assert match["checks"][0]["evidence"][0]["value"] == "425 bps"

    sheet["D2"] = "=425/10000"
    workbook.save(path)
    formula, = inspect(path, memo, [rule])
    assert formula["status"] == "unverified"


@pytest.mark.parametrize("written", ["SOFR − 425 bps", "SOFR−425bps", "SOFR-4.25%"])
def test_memo_rate_preserves_a_minus_sign(tmp_path, written):
    paths = write_case(tmp_path, ["Matter A", "10 days", "Favors Lenders", written])
    rule = dict(id="matter-a", sheet="Register", row=2, workbook_identity=dict(column="A", value="Matter A"),
                memo=dict(table=1, row=2, identity=dict(column=1, value="Matter A")),
                fields=[field("rate", "rate", "D", 4)])

    mismatch, = inspect(*paths, [rule])
    assert mismatch["status"] == "mismatch"
    assert [receipt["value"] for receipt in mismatch["checks"][0]["evidence"]] == ["425 bps", "-425 bps"]

    path, memo = paths
    with closing(load_workbook(path)) as workbook:
        workbook["Register"]["D2"] = "-4.25%"
        workbook.save(path)
    match, = inspect(path, memo, [rule])
    assert match["status"] == "verified"


@pytest.mark.parametrize(("workbook_amount", "memo_amount", "status", "value"), [
    ("USD − 50 million", "(USD 50 million)", "verified", "USD -50000000"),
    ("$-50M", "$50 million", "mismatch", "$ -50000000"),
    ("$50M", "($50 million)", "mismatch", "$ 50000000"),
])
def test_memo_amount_compares_explicit_negative_and_accounting_values(
        tmp_path, workbook_amount, memo_amount, status, value):
    path, memo = write_case(tmp_path, ["Matter A", "10 days", "Favors Lenders", memo_amount])
    with closing(load_workbook(path)) as workbook:
        workbook["Register"]["D2"] = workbook_amount
        workbook.save(path)
    rule = dict(id="matter-a", sheet="Register", row=2,
                workbook_identity=dict(column="A", value="Matter A"),
                memo=dict(table=1, row=2, identity=dict(column=1, value="Matter A")),
                fields=[field("amount", "amount", "D", 4)])

    result, = inspect(path, memo, [rule])
    assert result["status"] == status
    assert result["checks"][0]["evidence"][0]["value"] == value
