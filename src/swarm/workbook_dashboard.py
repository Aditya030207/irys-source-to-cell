from __future__ import annotations

import re
from decimal import Decimal, localcontext

from openpyxl.utils.cell import column_index_from_string, coordinate_from_string


_ADDRESS = re.compile(r"[A-Z]{1,3}[1-9][0-9]{0,6}")
_NUMBER = re.compile(r"[+-]?(?:[0-9]+(?:\.[0-9]*)?|\.[0-9]+)")


def _coordinates(address):
    if not isinstance(address, str) or not _ADDRESS.fullmatch(address):
        raise ValueError("Expected an explicit A1 cell address")
    column, row = coordinate_from_string(address)
    if column_index_from_string(column) > 16_384 or row > 1_048_576:
        raise ValueError("Cell address is outside the workbook grid")
    return column, row


def _number(value, location):
    if type(value) in (int, float) or isinstance(value, Decimal):
        number = Decimal(str(value))
    elif isinstance(value, str) and _NUMBER.fullmatch(value.strip()):
        number = Decimal(value.strip())
    else:
        raise ValueError(f"{location} does not contain a literal number")
    if not number.is_finite():
        raise ValueError(f"{location} does not contain a finite number")
    return number


def _check_label(sheet, address, label):
    if not isinstance(label, str) or not label.strip():
        raise ValueError(f"Expected a label for {sheet.title}!{address}")
    value = sheet[address].value
    if not isinstance(value, str) or value.split() != label.split():
        raise ValueError(f"Expected {label!r} at {sheet.title}!{address}")


def _reconcile(workbook, rule, finding):
    name, header, target, scope = (rule.get(key) for key in ("sheet", "header_cell", "target", "range"))
    if not all(isinstance(value, str) and value for value in (name, header, target, scope)):
        raise ValueError("The rule needs a worksheet, header cell, target cell and detail range")
    target_location = f"{name}!{target}"
    finding["locations"] = [target_location, f"{name}!{scope}"]
    if name not in workbook.sheetnames:
        raise ValueError(f"Worksheet {name!r} is missing")
    if workbook.data_only:
        raise ValueError("Load the workbook with formulas visible to check literal values")

    bounds = scope.split(":")
    if len(bounds) != 2:
        raise ValueError("The detail range needs explicit first and last cell addresses")
    header_col, header_row = _coordinates(header)
    target_col, target_row = _coordinates(target)
    start_col, start_row = _coordinates(bounds[0])
    end_col, end_row = _coordinates(bounds[1])
    if not (header_col == target_col == start_col == end_col
            and header_row < start_row <= end_row < target_row):
        raise ValueError("Use one column with the header above the detail range and the total below it")
    if start_row != header_row + 1 or end_row != target_row - 1:
        raise ValueError("The detail range must include every row between the header and total")

    sheet = workbook[name]
    _check_label(sheet, header, rule.get("header"))
    if "label_cell" in rule or "label" in rule:
        label_cell = rule.get("label_cell")
        label_col, label_row = _coordinates(label_cell)
        if label_row != target_row or label_col == target_col:
            raise ValueError("The total label must be in a different cell on the target row")
        _check_label(sheet, label_cell, rule.get("label"))

    observed = _number(sheet[target].value, target_location)
    column = column_index_from_string(start_col)
    detail = sheet.iter_rows(min_row=start_row, max_row=end_row, min_col=column, max_col=column,
                             values_only=True)
    terms = []
    amounts = []
    for row, (value,) in enumerate(detail, start=start_row):
        location = f"{name}!{start_col}{row}"
        amount = _number(value, location)
        terms.append({"location": location, "value": format(amount, "f")})
        amounts.append(amount)
    if len(amounts) != end_row - start_row + 1:
        raise ValueError(f"{name}!{scope} is missing detail rows")

    # Preserve all place values when summing amounts with different magnitudes.
    places = max(value.adjusted() for value in amounts) - min(value.as_tuple().exponent for value in amounts)
    with localcontext(prec=max(1, places + len(str(len(amounts))) + 1)):
        expected = sum(amounts, Decimal(0))
    measured = format(observed, "f")
    calculated = format(expected, "f")
    finding.update(status="verified" if observed == expected else "mismatch",
                   message=f"{target_location} reports {measured} and {name}!{scope} sums to {calculated}.",
                   observed=measured, expected=calculated, terms=terms)


def check_dashboard(workbook, rules):
    """Reconcile literal totals against explicitly scoped worksheet cells.

    A rule names an id, sheet, header and header_cell, target cell, and range.
    Optional label and label_cell fields pin the wording of the total row.
    The workbook must be opened with formulas visible.
    """
    findings = []
    for rule in rules:
        finding = {"id": rule["id"], "status": "unverified", "locations": []}
        try:
            _reconcile(workbook, rule, finding)
        except ValueError as error:
            finding["message"] = str(error)
        findings.append(finding)
    return findings
