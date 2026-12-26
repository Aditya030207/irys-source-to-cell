"""Compare explicitly selected fields in an XLSX and its companion DOCX."""

import re
from decimal import Decimal
from pathlib import Path

from docx import Document
from openpyxl.utils import column_index_from_string

from .workbook_cells import _LITERAL, _duration


_DECIMAL = r"(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?"
_RATE = re.compile(
    rf"(?<![\d.,+−-])([+−-]\s*{_DECIMAL}|(?<!\w){_DECIMAL})"
    r"\s*(%|bps?\b|basis points?\b)", re.I,
)
_RATE_RANGE = re.compile(r"\d\s*(?:%|bps)?\s*(?:[−–—-]|to\b|through\b)\s*\d", re.I)
_AMOUNT = re.compile(r"(?P<open>\()?\s*(?P<leading_sign>[+−-])?\s*"
                     r"(?P<currency>USD|EUR|GBP|INR|[$€£₹])\s*"
                     r"(?P<currency_sign>[+−-])?\s*(?P<number>" + _DECIMAL
                     + r")\s*(?P<scale>thousand|million|billion|[kmb])?(?![\w.])"
                     r"\s*(?P<close>\))?", re.I)
_SCALES = {"": 1, "k": 1_000, "thousand": 1_000, "m": 1_000_000, "million": 1_000_000,
           "b": 1_000_000_000, "billion": 1_000_000_000}
_SEVERITY = {"critical", "high", "medium", "low"}
_DIRECTIONS = {
    "favors lender": "lender", "favors lenders": "lender", "lender favorable": "lender",
    "favors borrower": "borrower", "favors the borrower": "borrower", "borrower favorable": "borrower",
    "increased": "increase", "raised": "increase", "extended": "increase", "increase": "increase",
    "decreased": "decrease", "reduced": "decrease", "shortened": "decrease", "decrease": "decrease",
    "unchanged": "unchanged",
}
_AMBIGUOUS = re.compile(r"\b(?:not|except|unless|approximately|roughly|at least|at most|up to|or)\b", re.I)
_PART_SEPARATOR = re.compile(r"<br\s*/?>|\r?\n", re.I)
_KINDS = {"duration", "rate", "amount", "severity", "direction", "number"}


def _clean(value):
    if value is None:
        return ""
    return re.sub(r"\s+", " ", str(value).replace("**", "").replace("__", "")).strip()


def _identity(value):
    return _clean(value).casefold()


def _number(text):
    return Decimal(re.sub(r"[\s,]", "", text).replace("−", "-"))


def _decimal_text(number):
    return format(number.normalize(), "f")


def _typed(value, kind):
    text = _clean(value)
    if text.startswith("="):
        return None
    if kind == "severity":
        severity = text.casefold().removesuffix(".")
        return severity if severity in _SEVERITY else None
    if kind == "direction":
        # Use explicit direction labels only. Recommendations or impact prose can
        # mention both parties and cannot establish who benefits.
        label = re.sub(r"\s*\(ref:[^)]*\)$", "", text, flags=re.I).casefold().removesuffix(".")
        return _DIRECTIONS.get(label.replace("-", " "))
    if kind == "duration":
        if match := _LITERAL.fullmatch(text.removesuffix(".")):
            return _duration(match)
        return None
    if kind == "number":
        if re.fullmatch(r"[+-]?" + _DECIMAL, text):
            return _decimal_text(_number(text))
        return None
    if kind == "amount":
        if match := _AMOUNT.fullmatch(text.removesuffix(".")):
            if bool(match["open"]) != bool(match["close"]):
                return None
            if match["leading_sign"] and match["currency_sign"]:
                return None
            if match["open"] and (match["leading_sign"] or match["currency_sign"]):
                return None
            scale = (match["scale"] or "").lower()
            number = _number(match["number"]) * _SCALES[scale]
            if match["open"] or match["leading_sign"] in {"-", "−"} or match["currency_sign"] in {"-", "−"}:
                number = -number
            return f"{match['currency'].upper()} {_decimal_text(number)}"
        return None
    if _AMBIGUOUS.search(text) or _RATE_RANGE.search(text):
        return None
    rates = {_number(amount) * (100 if unit == "%" else 1) for amount, unit in _RATE.findall(text)}
    if len(rates) != 1:
        return None
    return f"{_decimal_text(rates.pop())} bps"


def _workbook_value(cell, kind):
    if cell.data_type == "f":
        return None
    if kind == "rate" and type(cell.value) in (int, float) and re.fullmatch(r"0(?:\.0+)?%", cell.number_format):
        return f"{_decimal_text(Decimal(str(cell.value)) * 10_000)} bps"
    return _typed(cell.value, kind)


def _index(raw, description):
    if isinstance(raw, bool) or not isinstance(raw, int) or raw < 1:
        raise ValueError(f"{description} must be a positive integer")
    return raw


def _column(raw):
    if not isinstance(raw, str) or not re.fullmatch(r"[A-Za-z]{1,3}", raw):
        raise ValueError("workbook columns must be A1 column letters")
    column = raw.upper()
    if column_index_from_string(column) > 16_384:
        raise ValueError("workbook column exceeds the XLSX column limit")
    return column


def _memo_row(document, locator):
    if "paragraph" in locator:
        if "table" in locator or "row" in locator:
            raise ValueError("select either a memo paragraph or a table row")
        number = _index(locator["paragraph"], "memo paragraph")
        location = f"paragraph {number}"
        if number > len(document.paragraphs):
            return location, (), "missing"
        text = document.paragraphs[number - 1].text.strip()
        if text.startswith("|") and text.endswith("|"):
            parts = re.split(r"(?<!\\)\|", text[1:-1])
            return location, tuple(part.replace(r"\|", "|").strip() for part in parts), None
        return location, (text,), None

    number = _index(locator.get("table"), "memo table")
    row = _index(locator.get("row"), "memo row")
    location = f"table {number}, row {row}"
    if number > len(document.tables) or row > len(document.tables[number - 1].rows):
        return location, (), "missing"
    native_row = document.tables[number - 1].rows[row - 1]
    cells = native_row.cells
    if (native_row.grid_cols_before or native_row.grid_cols_after or
            any(cell._tc.grid_span != 1 or cell._tc.vMerge is not None for cell in cells)):
        return location, (), "unverified"
    return location, tuple(cell.text for cell in cells), None


def _memo_cell(row, column):
    return row[column - 1] if column <= len(row) else ""


def _selection(value, label):
    if not label:
        return value, None
    matches = []
    for part in _PART_SEPARATOR.split(value):
        key, separator, content = _clean(part).lstrip("- ").partition(":")
        if separator and _identity(key) == _identity(label):
            matches.append(content.strip())
    if len(matches) == 1:
        return matches[0], None
    return "", "unverified" if matches else "missing"


def _field(sheet, memo_cells, memo_location, row, field):
    column = _column(field.get("workbook_column"))
    memo_column = _index(field.get("memo_column"), "memo column")
    kind = field.get("kind")
    if kind not in _KINDS:
        raise ValueError(f"Unknown comparison kind {kind!r}")
    address = f"{column}{row}"
    cell = sheet[address]
    workbook_location = f"{sheet.title}!{address}"
    location = f"{memo_location}, column {memo_column}"
    memo_cell = _memo_cell(memo_cells, memo_column)
    memo_text, selection_status = _selection(memo_cell, field.get("memo_label"))
    workbook_value = _workbook_value(cell, kind)
    memo_value = _typed(memo_text, kind)
    if selection_status:
        status = selection_status
        message = "Memo label occurs more than once" if status == "unverified" else "Memo label is missing"
    elif not _clean(cell.value) or not _clean(memo_text):
        status, message = "missing", "Required workbook or memo value is missing"
    elif workbook_value is None or memo_value is None:
        status, message = "unverified", f"Could not identify one explicit {kind} on both sides"
    elif workbook_value != memo_value:
        status, message = "mismatch", f"Workbook says {workbook_value} and memo says {memo_value}"
    else:
        status, message = "verified", f"Both files say {workbook_value}"
    return dict(id=field["id"], kind=kind, status=status, message=message,
                locations=[workbook_location, location],
                evidence=[dict(location=workbook_location, quote=_clean(cell.value), value=workbook_value),
                          dict(location=location, quote=memo_cell, value=memo_value)])


def _rule(book, document, memo_name, rule):
    row = _index(rule.get("row"), "workbook row")
    if row > 1_048_576:
        raise ValueError("workbook row exceeds the XLSX row limit")
    sheet_name = rule["sheet"]
    workbook_identity = rule["workbook_identity"]
    memo_identity = rule["memo"]["identity"]
    workbook_column = _column(workbook_identity.get("column"))
    memo_column = _index(memo_identity.get("column"), "memo identity column")
    if not _identity(workbook_identity.get("value")) or not _identity(memo_identity.get("value")):
        raise ValueError("both files require an explicit provision or issue identity")
    if not rule.get("fields"):
        raise ValueError("each memo rule needs at least one field")
    memo_location, memo_cells, memo_status = _memo_row(document, rule["memo"])
    memo_location = f"{memo_name} {memo_location}"
    address = f"{workbook_column}{row}"
    locations = [f"{sheet_name}!{address}", f"{memo_location}, column {memo_column}"]
    result = dict(id=rule["id"], locations=locations, checks=[])
    if sheet_name not in book or memo_status == "missing":
        return dict(result, status="missing", message="Selected worksheet or memo location is missing")
    if memo_status == "unverified":
        return dict(result, status="unverified", message="Selected memo row has merged or displaced cells")

    sheet = book[sheet_name]
    workbook_value = sheet[address].value
    memo_value = _PART_SEPARATOR.split(_memo_cell(memo_cells, memo_column), maxsplit=1)[0]
    result["identity"] = [dict(location=locations[0], quote=_clean(workbook_value)),
                          dict(location=locations[1], quote=memo_value)]
    if not _identity(workbook_value) or not _identity(memo_value):
        return dict(result, status="missing", message="Selected provision or issue label is missing")
    if (_identity(workbook_value) != _identity(workbook_identity["value"]) or
            _identity(memo_value) != _identity(memo_identity["value"])):
        return dict(result, status="unverified", message="Selected rows could not be tied to the configured provision")

    checks = [_field(sheet, memo_cells, memo_location, row, field) for field in rule["fields"]]
    states = {check["status"] for check in checks}
    status = next(state for state in ("mismatch", "missing", "unverified", "verified") if state in states)
    locations = list(dict.fromkeys(location for check in checks for location in check["locations"]))
    message = ". ".join(f"{check['message']} for {check['id']}" for check in checks)
    return dict(result, status=status, message=message, locations=locations, checks=checks)


def check_memo(workbook, memo_path, rules):
    """Check selected rows of an open workbook against scoped DOCX values."""
    memo = Path(memo_path)
    document = Document(memo)
    return [_rule(workbook, document, memo.name, rule) for rule in rules]
