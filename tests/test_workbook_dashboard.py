from contextlib import closing
from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook

from src.swarm.workbook_dashboard import check_dashboard


def rule(column, header, *, sheet="Summary Dashboard", header_row=15, target_row=28):
    return {"id": header, "sheet": sheet, "header": header, "header_cell": f"{column}{header_row}",
            "target": f"{column}{target_row}", "range": f"{column}{header_row + 1}:{column}{target_row - 1}",
            "label_cell": f"A{target_row}", "label": "TOTAL"}


def test_release_dashboard_reconciles_explicit_columns():
    release = Path(__file__).resolve().parents[1] / "demo/workbook-cells/release-comparison.xlsx"
    rules = [rule("C", "Lender-Favorable Deviations"), rule("D", "Borrower-Favorable Deviations"),
             rule("E", "Conforming / Market Customary")]
    with closing(load_workbook(release, read_only=True)) as book:
        lender, borrower, conforming = check_dashboard(book, rules)

    assert [(item["status"], item["observed"], item["expected"]) for item in
            (lender, borrower, conforming)] == [
        ("verified", "15", "15"), ("mismatch", "0", "3"), ("mismatch", "64", "61")]
    assert borrower["locations"] == ["Summary Dashboard!D28", "Summary Dashboard!D16:D27"]
    assert borrower["terms"][9] == {"location": "Summary Dashboard!D25", "value": "3"}
    assert conforming["locations"] == ["Summary Dashboard!E28", "Summary Dashboard!E16:E27"]


@pytest.fixture
def dashboard(tmp_path):
    path = tmp_path / "dashboard.xlsx"
    book = Workbook()
    book.active.title = "Totals"
    for row in [("Category", "Amount"), ("First", 0.1), ("Second", "0.2"), ("TOTAL", "0.3")]:
        book.active.append(row)
    book.save(path)
    book.close()
    return path


def test_dashboard_adds_numeric_text_and_values_exactly(dashboard):
    check = rule("B", "Amount", sheet="Totals", header_row=1, target_row=4)
    with closing(load_workbook(dashboard, read_only=True)) as book:
        finding, = check_dashboard(book, [check])
    assert finding["status"] == "verified"
    assert finding["expected"] == "0.3"


@pytest.mark.parametrize(("coordinate", "value", "reason"), [
    ("B1", "Different amount", "Expected 'Amount' at Totals!B1"),
    ("B2", None, "Totals!B2 does not contain a literal number"),
    ("B2", True, "Totals!B2 does not contain a literal number"),
    ("B4", "=SUM(B2:B3)", "Totals!B4 does not contain a literal number"),
    ("A4", "Other category", "Expected 'TOTAL' at Totals!A4"),
])
def test_dashboard_leaves_unreliable_evidence_unverified(dashboard, coordinate, value, reason):
    with closing(load_workbook(dashboard)) as book:
        book.active[coordinate] = value
        book.save(dashboard)
    check = rule("B", "Amount", sheet="Totals", header_row=1, target_row=4)
    with closing(load_workbook(dashboard, read_only=True)) as book:
        finding, = check_dashboard(book, [check])
    assert finding["status"] == "unverified"
    assert finding["message"] == reason


def test_dashboard_rejects_range_that_includes_the_total(dashboard):
    check = rule("B", "Amount", sheet="Totals", header_row=1, target_row=4)
    check["range"] = "B2:B4"
    with closing(load_workbook(dashboard, read_only=True)) as book:
        finding, = check_dashboard(book, [check])
    assert finding["status"] == "unverified"


@pytest.mark.parametrize("scope", ["B2:B2", "B3:B3"])
def test_dashboard_cannot_verify_a_total_with_an_omitted_detail_row(dashboard, scope):
    with closing(load_workbook(dashboard)) as book:
        book.active["B4"] = "0.1" if scope == "B2:B2" else "0.2"
        book.save(dashboard)
    check = rule("B", "Amount", sheet="Totals", header_row=1, target_row=4)
    check["range"] = scope
    with closing(load_workbook(dashboard, read_only=True)) as book:
        finding, = check_dashboard(book, [check])
    assert finding["status"] == "unverified"
    assert finding["message"] == "The detail range must include every row between the header and total"
