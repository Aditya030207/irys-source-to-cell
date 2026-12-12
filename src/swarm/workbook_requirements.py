"""Check declared findings in the rows and columns that give them meaning."""
from __future__ import annotations

import re
from decimal import Decimal, InvalidOperation

from openpyxl.utils import get_column_letter


_UNSIGNED_NUMBER = r"(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?"
_NUMBER = rf"[+−-]?{_UNSIGNED_NUMBER}"
_BPS = re.compile(
    rf"(?<![\d.,+−-])(?P<value>[+−-]\s*{_UNSIGNED_NUMBER}|(?<!\w){_UNSIGNED_NUMBER})"
    r"\s*(?P<unit>%|percent\b|bps?\b|basis points?\b)", re.I,
)
_USD = r"(?:\$|\bUSD)"
_AMOUNT_SCALE = r"(?:thousand|million|billion|[kmb])\b"
_AMOUNT = re.compile(
    rf"{_USD}\s*(?P<sign>[+−-])?\s*(?P<value>{_UNSIGNED_NUMBER})(?!\d|[.,]\d)"
    rf"(?:\s*(?P<scale>{_AMOUNT_SCALE}))?", re.I,
)
_OPERATOR = r"<=|>=|≤|≥|<|>|=|does not exceed|no more than|at most|less than|at least|greater than"
_MULTIPLE = re.compile(rf"(?<![\w.,])(?:(?P<operator>{_OPERATOR})\s*)?"
                       rf"(?P<value>{_NUMBER})\s*(?:[x×](?!\w)|(?::|\bto\b)\s*1(?:\.0+)?(?!\d|\.\d))", re.I)
_OPERATORS = {
    "≤": "<=", "≥": ">=", "does not exceed": "<=", "no more than": "<=", "at most": "<=",
    "less than": "<", "at least": ">=", "greater than": ">",
}
_SCALES = {"k": 1000, "m": 1000000, "b": 1000000000}
_STATUS_ORDER = ("mismatch", "missing", "unverified", "verified")
_RANGE_START = re.compile(rf"{_NUMBER}\s*(?:%|bps?\b|[kmb]\b)?\s*(?:[−–—-]|\bthrough\b|\bto\b)\s*$", re.I)
_RANGE_END = re.compile(rf"^\s*(?:[−–—-]|\bthrough\b|\bto\b)\s*{_NUMBER}", re.I)
_AMOUNT_RANGE_START = re.compile(rf"{_UNSIGNED_NUMBER}\s*(?:{_AMOUNT_SCALE})?\s*(?:[−–—-]|\bthrough\b|\bto\b)\s*$", re.I)
_AMOUNT_RANGE_END = re.compile(
    rf"^\s*(?:[−–—-]|\bthrough\b|\bto\b)\s*(?:{_USD}\s*)?[+−-]?\s*{_UNSIGNED_NUMBER}", re.I,
)


def _label(value):
    return " ".join(re.findall(r"[^\W_]+", str(value if value is not None else "").casefold()))


def _text(value):
    return re.sub(r"(?i)<br\s*/?>", "\n", str(value)).replace("\u00a0", " ")


def _decimal(value):
    return Decimal(str(value).strip().replace(",", "").replace("−", "-"))


def _number_candidates(cell, kind):
    """Yield each explicit value, its operator and the remaining text in the cell."""
    value = cell.value
    if isinstance(value, (int, float, Decimal)) and not isinstance(value, bool):
        number_format = cell.number_format or ""
        if kind == "bps" and "%" in re.sub(r'"[^"]*"|\\.', "", number_format):
            yield _decimal(value) * 10000, "", ""
        elif kind == "usd" and ("$" in number_format or "USD" in number_format):
            yield _decimal(value), "", ""
        return

    text = _text(value)
    if kind == "bps":
        for match in _BPS.finditer(text):
            literal = match["value"]
            prefix, suffix = text[:match.start()], text[match.end():]
            # A minus matched as part of the value can also be the range separator.
            if literal.startswith(("-", "−")):
                prefix += literal[0]
            if _RANGE_START.search(prefix) or _RANGE_END.match(suffix):
                continue
            scale = 100 if match["unit"].lower() in {"%", "percent"} else 1
            yield _decimal("".join(literal.split())) * scale, "", suffix
    elif kind == "usd":
        for match in _AMOUNT.finditer(text):
            prefix, suffix = text[:match.start()].rstrip(), text[match.end():]
            if _AMOUNT_RANGE_START.search(prefix) or _AMOUNT_RANGE_END.match(suffix):
                continue
            leading_sign = prefix[-1] if prefix.endswith(("+", "-", "−")) else ""
            inner_sign = match["sign"] or ""
            sign = leading_sign or inner_sign
            accounting = prefix.removesuffix(leading_sign).strip() == "(" and suffix.strip() == ")"
            if (leading_sign and inner_sign) or (accounting and sign):
                raise InvalidOperation("conflicting USD signs")
            scale = _SCALES.get((match["scale"] or "")[:1].lower(), 1)
            amount = _decimal(match["value"]) * scale
            if accounting or sign in ("-", "−"):
                amount = -amount
            yield amount, "", suffix
    else:
        for match in _MULTIPLE.finditer(text):
            if _RANGE_START.search(text[:match.start()]) or _RANGE_END.match(text[match.end():]):
                continue
            operator = (match["operator"] or "").lower()
            yield _decimal(match["value"]), _OPERATORS.get(operator, operator), text[match.end():]


def _field(result, spec, cell):
    value = cell.value
    if value is None or isinstance(value, str) and not value.strip():
        return "missing", "required cell is blank"
    if cell.data_type in {"e", "f"}:
        return "unverified", "cell contains a formula or spreadsheet error"

    kind = spec.get("type", "text")
    if kind not in ("text", "bps", "usd", "multiple"):
        return "unverified", f"unsupported field type {kind!r}"
    expected = spec.get("equals")
    contains = spec.get("contains", [])
    suffix = spec.get("suffix", "")
    if not isinstance(contains, list) or any(not isinstance(term, str) or not _label(term) for term in contains):
        return "unverified", "expected a list of phrases for contains"
    if kind == "text" and not _label(expected) and not contains:
        return "unverified", "field has no expected text"
    if kind == "text" and expected is not None and not isinstance(expected, str):
        return "unverified", "expected text must be a string"
    if not isinstance(suffix, str) or suffix and (kind == "text" or not _label(suffix)):
        return "unverified", "suffix requires a non-empty phrase and a numeric field"

    normalized = " " + _label(_text(value)) + " "
    absent = [term for term in contains if f" {_label(term)} " not in normalized]
    if kind == "text":
        if absent or expected is not None and normalized.strip() != _label(expected):
            return "mismatch", "required wording was not found in this cell"
        return "verified", "required wording is present"

    try:
        target = _decimal(expected)
        operator = spec.get("operator", "")
        if not target.is_finite() or operator not in {"", "=", "<", "<=", ">", ">="}:
            return "unverified", "invalid expected value or comparison operator"
        if operator and kind != "multiple":
            return "unverified", "comparison operator is only supported for multiples"
        mentions = list(_number_candidates(cell, kind))
    except (InvalidOperation, TypeError):
        return "unverified", "could not read the expected or cell value as a number"
    if not mentions:
        return "unverified", f"no explicit {kind} value was found in this cell"
    qualifier = _label(suffix)
    candidates = {(number, op if operator else "") for number, op, tail in mentions
                  if not qualifier or (re.match(r"\s*\w", tail)
                                       and (_label(tail) + " ").startswith(qualifier + " "))}
    result["normalized_values"] = [f"{op}{format(number, 'f')}" for number, op in sorted(candidates)]
    if len(candidates) > 1:
        return "unverified", "cell contains competing values for this field"
    if not candidates:
        return "mismatch", "required qualifier does not follow a value in this cell"
    if operator and candidates == {(target, "")}:
        return "unverified", "the expected comparison operator is not explicit"
    if candidates != {(target, operator)} or absent:
        return "mismatch", "cell value or required wording differs from the declared finding"
    return "verified", "cell value matches the declared finding"


def _locations(sheet, row, columns):
    return [f"{sheet}!{get_column_letter(column + 1)}{row}" for column in columns]


def _locate_row(rows, selector_column, selector_value):
    positions = []
    header = ()
    found_header = False
    for number, row in enumerate(rows, 1):
        values = tuple(_label(cell.value) for cell in row)
        if selector_column in values:
            header = values
            found_header = True
            continue
        matches = [idx for idx, label in enumerate(header) if label == selector_column
                   and idx < len(values) and values[idx] == selector_value]
        if matches:
            positions.append((number, row, matches, header))
    return positions, found_header


def _check_rule(rule, sheets, rows_by_sheet):
    result = {"id": rule.get("id", ""), "status": "unverified", "message": "",
              "locations": [], "fields": []}
    sheet_name = _label(rule.get("sheet"))
    row_spec = rule.get("row")
    fields = rule.get("fields")
    if not sheet_name or not isinstance(row_spec, dict) or not isinstance(fields, dict) or not fields:
        return {**result, "message": "rule requires a worksheet, row selector and checked fields"}
    selector_column = _label(row_spec.get("column"))
    selector_value = _label(row_spec.get("equals"))
    if not selector_column or not selector_value:
        return {**result, "message": "row selector requires both column and equals"}
    matches = sheets.get(sheet_name, [])
    if not matches:
        return {**result, "status": "missing", "message": "required worksheet was not found"}
    if len(matches) != 1:
        return {**result, "message": "worksheet name is ambiguous"}
    sheet = matches[0]
    result["sheet"] = sheet
    positions, found_header = _locate_row(rows_by_sheet[sheet], selector_column, selector_value)
    if not found_header:
        return {**result, "message": "row selector column was not found"}
    if not positions:
        return {**result, "status": "missing", "message": "required row was not found"}
    if len(positions) != 1 or positions[0][3].count(selector_column) != 1:
        result["locations"] = [loc for number, _, cols, _ in positions for loc in _locations(sheet, number, cols)]
        return {**result, "message": "required row or its selector column is ambiguous"}

    number, row, _, header = positions[0]
    result["row"] = number
    resolved = set()
    for column, spec in fields.items():
        field = {"column": column, "locations": []}
        if not isinstance(spec, dict):
            status, message = "unverified", "field specification must be an object"
        else:
            field.update(expected=spec.get("equals"), type=spec.get("type", "text"))
            label = _label(spec.get("column", column))
            indices = [idx for idx, heading in enumerate(header) if label and heading == label]
            field["locations"] = _locations(sheet, number, indices)
            if len(indices) != 1 or indices[0] in resolved:
                status, message = "unverified", "required column is missing, duplicated or assigned to multiple roles"
            elif indices[0] >= len(row):
                status, message = "missing", "required cell is blank"
            else:
                index = indices[0]
                resolved.add(index)
                cell = row[index]
                field["observed"] = str(cell.value) if cell.value is not None else None
                status, message = _field(field, spec, cell)
        field.update(status=status, message=message)
        result["fields"].append(field)
        result["locations"].extend(field["locations"])

    statuses = {field["status"] for field in result["fields"]}
    result["status"] = next(status for status in _STATUS_ORDER if status in statuses)
    if result["status"] == "verified":
        result["message"] = "required finding was verified in the declared workbook row"
    else:
        result["message"] = "; ".join(f"{field['column']}: {field['message']}" for field in result["fields"]
                                     if field["status"] != "verified")
    return result


def check_requirements(workbook, rules):
    """Return results for scoped rules. Rows are selected by a named column and value."""
    rules = list(rules)
    if workbook.data_only:
        return [{"id": rule.get("id", ""), "status": "unverified",
                 "message": "load the workbook with formulas visible to check report findings",
                 "locations": [], "fields": []} for rule in rules]
    sheet_names = {}
    for name in workbook.sheetnames:
        sheet_names.setdefault(_label(name), []).append(name)
    needed = {_label(rule.get("sheet")) for rule in rules}
    rows_by_sheet = {name: list(workbook[name].iter_rows()) for name in workbook.sheetnames
                     if _label(name) in needed}
    return [_check_rule(rule, sheet_names, rows_by_sheet) for rule in rules]
