from io import BytesIO

from openpyxl import Workbook, load_workbook
import pytest

from src.swarm.workbook_requirements import check_requirements


def _rules(fields=None):
    return [{
        "id": "margin",
        "sheet": "Pricing",
        "row": {"column": "Provision", "equals": "Term Loan B — SOFR Margin"},
        "fields": fields or {
            "Baseline": {"type": "bps", "equals": 400},
            "Draft": {"type": "bps", "equals": 425},
        },
    }]


def _check(rows, rules=None, formats=None):
    book = Workbook()
    book.active.title = "Pricing"
    for row in rows:
        book.active.append(row)
    for location, number_format in (formats or {}).items():
        book.active[location].number_format = number_format
    stream = BytesIO()
    book.save(stream)
    stream.seek(0)
    reader = load_workbook(stream, read_only=True)
    try:
        return check_requirements(reader, rules or _rules())[0]
    finally:
        reader.close()


def test_check_follows_moved_header_and_row_and_normalizes_rate_units():
    result = _check([
        ["Prices"],
        ["Draft", "Provision", "Baseline"],
        ["5%", "Other facility", "3%"],
        [0.0425, "**Term Loan B - SOFR Margin**", "SOFR + 4.00% (400 basis points)"],
    ], formats={"A4": "0.00%"})

    assert result["status"] == "verified"
    assert result["locations"] == ["Pricing!C4", "Pricing!A4"]


def test_check_rejects_swapped_values_even_when_the_same_row_contains_both():
    result = _check([
        ["Provision", "Baseline", "Draft", "Comments"],
        ["Term Loan B — SOFR Margin", "425 bps", "400 bps", "Original terms were 400 and 425 bps."],
    ])

    assert result["status"] == "mismatch"
    assert [field["status"] for field in result["fields"]] == ["mismatch", "mismatch"]


def test_check_keeps_a_minus_sign_attached_to_a_benchmark():
    result = _check([
        ["Provision", "Baseline", "Draft"],
        ["Term Loan B — SOFR Margin", "SOFR+400bps", "SOFR−425bps"],
    ])

    assert result["status"] == "mismatch"
    assert [field["normalized_values"] for field in result["fields"]] == [["400"], ["-425"]]


@pytest.mark.parametrize("draft", ["400-425bps", "400 − 425 bps", "400 bps - 425 bps"])
def test_check_does_not_treat_a_rate_range_as_its_negative_endpoint(draft):
    result = _check([
        ["Provision", "Baseline", "Draft"],
        ["Term Loan B — SOFR Margin", "400 bps", draft],
    ], _rules({"Draft": {"type": "bps", "equals": -425}}))

    assert result["status"] == "unverified"


@pytest.mark.parametrize("draft", ["-$50M", "− USD 50 million", "$ − 50,000,000", "($50,000,000)"])
def test_check_does_not_approve_a_negative_usd_amount_as_positive(draft):
    rows = [["Provision", "Draft"], ["Term Loan B — SOFR Margin", draft]]

    wrong = _check(rows, _rules({"Draft": {"type": "usd", "equals": 50_000_000}}))
    assert wrong["status"] == "mismatch"
    assert wrong["fields"][0]["normalized_values"] == ["-50000000"]
    right = _check(rows, _rules({"Draft": {"type": "usd", "equals": -50_000_000}}))
    assert right["status"] == "verified"


def test_check_distinguishes_accounting_parentheses_from_a_prose_aside():
    rows = [["Provision", "Draft"], ["Term Loan B — SOFR Margin", "Available amount ($50M)."]]
    result = _check(rows, _rules({"Draft": {"type": "usd", "equals": 50_000_000}}))
    assert result["status"] == "verified"


@pytest.mark.parametrize("draft", ["-$-50M", "($-50M)", "(-$50M)"])
def test_check_abstains_on_two_usd_signs(draft):
    rows = [["Provision", "Draft"], ["Term Loan B — SOFR Margin", draft]]
    result = _check(rows, _rules({"Draft": {"type": "usd", "equals": -50_000_000}}))
    assert result["status"] == "unverified"


@pytest.mark.parametrize("draft", ["$75M–$50M", "$75 million to USD 50 million"])
def test_check_abstains_on_a_range_with_two_currency_markers(draft):
    rows = [["Provision", "Draft"], ["Term Loan B — SOFR Margin", draft]]
    for endpoint in (50_000_000, 75_000_000):
        result = _check(rows, _rules({"Draft": {"type": "usd", "equals": endpoint}}))
        assert result["status"] == "unverified"


def test_check_distinguishes_missing_row_from_duplicate_row():
    header = ["Provision", "Baseline", "Draft"]
    expected = ["Term Loan B — SOFR Margin", "400 bps", "425 bps"]

    absent = _check([header, ["Other facility", "400 bps", "425 bps"]])
    duplicate = _check([header, expected, header, expected])

    assert absent["status"] == "missing"
    assert duplicate["status"] == "unverified"
    assert duplicate["locations"] == ["Pricing!A2", "Pricing!A4"]


def test_check_requires_scoped_text_and_leverage_inequality():
    fields = {
        "Baseline": {"type": "multiple", "equals": 4.5, "operator": "<=",
                     "contains": ["Total Net Leverage Ratio"]},
        "Draft": {"type": "text", "contains": ["contains no leverage-based carve-out"]},
    }
    header = ["Provision", "Baseline", "Draft", "Notes"]
    row = ["Term Loan B — SOFR Margin", "Total Net Leverage Ratio does not exceed 4.50 to 1.00.",
           "Section 6.04 contains no leverage-based carve-out.", ""]

    assert _check([header, row], _rules(fields))["status"] == "verified"
    opposite = row[:1] + ["Total Net Leverage Ratio > 4.50x."] + row[2:]
    assert _check([header, opposite], _rules(fields))["fields"][0]["status"] == "mismatch"
    assert _check([header, row[:2] + ["", row[2]]], _rules(fields))["status"] == "missing"


def test_check_binds_percentage_qualifier_and_ignores_other_kinds_of_numbers():
    fields = {
        "Baseline": {"type": "bps", "equals": 7500, "suffix": "of Consolidated EBITDA"},
        "Draft": {"type": "usd", "equals": 50000000},
    }
    header = ["Provision", "Baseline", "Draft"]
    label = "Term Loan B — SOFR Margin"
    correct = [label, "Greater of $75M or 75% of Consolidated EBITDA.", "USD 50 million (50% of EBITDA)"]
    wrong_base = [label, "75% of revenue and 65% of Consolidated EBITDA.", "$50,000,000."]

    assert _check([header, correct], _rules(fields))["status"] == "verified"
    disputed = _check([header, wrong_base], _rules(fields))
    assert disputed["status"] == "mismatch"
    assert disputed["fields"][0]["normalized_values"] == ["6500"]
    assert disputed["fields"][1]["status"] == "verified"


def test_check_abstains_on_competing_values_formula_and_shared_column():
    header = ["Provision", "Baseline", "Draft"]
    label = "Term Loan B — SOFR Margin"
    result = _check([header, [label, "400 bps or 450 bps", "=B2"]])

    assert result["status"] == "unverified"
    assert [field["status"] for field in result["fields"]] == ["unverified", "unverified"]
    fields = {"First": {"column": "Baseline", "equals": "400 bps"},
              "Second": {"column": "Baseline", "equals": "400 bps"}}
    assert _check([header, [label, "400 bps"]], _rules(fields))["status"] == "unverified"


def test_check_abstains_when_worksheet_header_is_ambiguous():
    result = _check([
        ["Provision", "Baseline", "Baseline", "Draft"],
        ["Term Loan B — SOFR Margin", "400 bps", "400 bps", "425 bps"],
    ])

    assert result["status"] == "unverified"
    assert result["fields"][0]["locations"] == ["Pricing!B2", "Pricing!C2"]
