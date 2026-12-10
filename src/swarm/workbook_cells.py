"""Compare duration claims in authored XLSX cells with the named source documents."""
from __future__ import annotations

import re
from collections import Counter, defaultdict
from contextlib import closing
from dataclasses import asdict, dataclass
from pathlib import Path
from xml.etree.ElementTree import ParseError
from zipfile import BadZipFile

from docx import Document as WordDocument
from docx.opc.exceptions import PackageNotFoundError
from docx.text.paragraph import Paragraph
from lxml.etree import XMLSyntaxError
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.utils.exceptions import InvalidFileException

from .models import Document


def _words(text: object) -> str:
    return " ".join(re.findall(r"[a-z0-9]+", str(text or "").lower()))


# Keep units distinct: calendar/business days and months are not interchangeable.
_DURATION = r"(?P<n>\d+)[\s\-–‑]+(?P<unit>(?:(?:business|calendar)\s+)?day|week|month|year)s?\b"
_LITERAL = re.compile(_DURATION, re.I)
_BASE = "asset sale reinvestment base period"
_EXTENSION = "asset sale reinvestment extension"
_ANNUAL = "annual financial statements delivery timeline"
_QUARTERLY = "quarterly financial statements delivery timeline"
_REPORTING_SUBJECT = re.compile(
    r"\b(?:financial statements|(?:annual|quarterly) financials|balance sheet)\b", re.I,
)
_REPORTING_DEADLINE = {
    field: re.compile(
        r"\bwithin\s+" + _DURATION + r"\s+(?:of|after)\s+"
        r"(?:the end of (?:each of the first three |each )?)?fiscal " + period + r"s?\b",
        re.I,
    )
    for field, period in ((_ANNUAL, "year"), (_QUARTERLY, "quarter"))
}
_PRECEDENCE = re.compile(
    r"(?:^|(?<=\. ))in the event of any (?:conflict|inconsistency) between "
    r"(?:this|the) ([a-z][a-z0-9 -]{0,70}?) and (?:this|the) ([a-z][a-z0-9 -]{0,70}?), "
    r"(?:this|the) ([a-z][a-z0-9 -]{0,70}?) shall control\.",
    re.I,
)
_CLAUSES = {
    _BASE: re.compile(
        r"(?:(?<!maximum )(?<!total )reinvestment (?:right for|period of)|with respect to any asset sale, the|"
        r"reinvests?\b[^;.]{0,180}?\bwithin)\s+" + _DURATION, re.I),
    _EXTENSION: re.compile(
        r"(?:additional extension of\s+|extended by an additional\s+|(?P<plus>plus (?:a|an)\s+))"
        + _DURATION + r"(?(plus)\s+extension)", re.I),
}
_FIELD = re.compile(r"^\s*([^:\t|]{2,100})\s*[:\t|]\s*(.*?)\s*$")
_TERM_HEADER = re.compile(r"^(?:provision(?: category)?(?: .*)?|term(?: description)?|field|metric)$")
_SOURCE_SUFFIX = re.compile(r"\s+(?:terms?|baseline|provision)(?:\s+(?:exact |and |with )*(?:text|extract|citation)\b.*)?$")
_ASSET_HEADING = re.compile(r"^(?:[a-z0-9]+\s+)?asset sales?$")
_UNCERTAIN = re.compile(r"\b(?:not (?:to exceed|less than|more than)|instead of|rather than|"
                        r"superseded|formerly|no longer|except (?:if|when))\b", re.I)


def _duration(match: re.Match) -> str:
    number = match["n"].lstrip("0") or "0"
    unit = match["unit"].lower()
    return f"{number} {unit}" if number == "1" else f"{number} {unit}s"


@dataclass(frozen=True)
class Receipt:
    document: str
    location: str
    quote: str
    value: str


@dataclass
class SourceEvidence:
    facts: dict[str, list[Receipt]]
    priority: dict[tuple[str, str], list[Receipt]]


def _clause_values(text: str, field: str) -> set[str]:
    if _UNCERTAIN.search(text) or re.search(r"\b(?:or|through|to)\s+\d+[-\s]+(?:business |calendar )?(?:days?|weeks?|months?|years?)\b", text, re.I):
        return set()
    pattern = _CLAUSES.get(field)
    if field in _REPORTING_DEADLINE and _REPORTING_SUBJECT.search(text):
        pattern = _REPORTING_DEADLINE[field]
    return {_duration(m) for m in pattern.finditer(text)} if pattern else set()


def _source_lines(doc: Document):
    path = doc.metadata.get("path")
    if path and Path(doc.name).suffix.lower() == ".docx":
        # Anchor receipts in the original file, independent of optional Pandoc formatting.
        try:
            word = WordDocument(path)
        except (OSError, PackageNotFoundError, BadZipFile, ValueError, KeyError, XMLSyntaxError):
            return
        paragraph = table = 0
        for block in word.iter_inner_content():
            if isinstance(block, Paragraph):
                paragraph += 1
                yield f"paragraph {paragraph}", block.text
            else:
                table += 1
                for idx, row in enumerate(block.rows, 1):
                    yield f"table {table}, row {idx}", "\t".join(cell.text for cell in row.cells)
    else:
        for number, text in enumerate(doc.text.splitlines(), 1):
            yield f"line {number}", text


def _evidence(doc: Document) -> SourceEvidence:
    facts = defaultdict(list)
    priority = defaultdict(list)
    document_name = _words(Path(doc.name).stem)
    asset_section = False
    for location, raw in _source_lines(doc):
        line = raw.replace("**", "").strip().strip("|").strip()
        if not line:
            continue
        label = _FIELD.fullmatch(line)
        if label:
            field = _words(label[1])
            value = _LITERAL.fullmatch(label[2].strip().removesuffix("."))
            # Retain an unparsable occurrence as conflicting/insufficient evidence.
            facts[field].append(Receipt(doc.name, location, raw, _duration(value) if value else ""))
        for match in _PRECEDENCE.finditer(line):
            first, second, controlling = map(_words, match.groups())
            pair = {first, second}
            if document_name in pair and controlling in pair and len(pair) == 2:
                subordinate, = pair - {controlling}
                priority[controlling, subordinate].append(
                    Receipt(doc.name, location, raw, match[3])
                )
        if _REPORTING_SUBJECT.search(line):
            for field, pattern in _REPORTING_DEADLINE.items():
                if pattern.search(line):
                    values = _clause_values(line, field) or {""}
                    facts[field].extend(Receipt(doc.name, location, raw, value)
                                        for value in sorted(values))
        if len(line) < 100 and not line.endswith((";", ",")) and (
            _ASSET_HEADING.fullmatch(_words(line)) or re.match(r"^(?:#+\s+|[A-Z]\.)", line)
        ):
            asset_section = bool(_ASSET_HEADING.fullmatch(_words(line)))
        if "reinvest" not in line.lower():
            continue
        if not (re.search(r"\basset sales?\b", line, re.I) or
                asset_section and re.match(r"^\(\w+\)\s+a reinvestment right", line, re.I)):
            continue
        for field, pattern in _CLAUSES.items():
            values = _clause_values(line, field)
            if not values and pattern.search(line):
                values = {""}
            for value in sorted(values):
                facts[field].append(Receipt(doc.name, location, raw, value))
    return SourceEvidence(facts, priority)


def _row_fields(label: str) -> list[str]:
    subject = label.removeprefix("mandatory prepayments ")
    if subject in {_BASE, _EXTENSION}:
        return [subject]
    if subject == "asset sale reinvestment period":
        return [_BASE, _EXTENSION]
    return [label]


def _source_names(header: object, sources: dict) -> list[str] | None:
    text = str(header or "").lower().replace("**", "").strip()
    if _words(text) in sources:
        return [_words(text)]
    # References and value columns can sit side-by-side on the same worksheet.
    if re.search(r"\b(?:reference|section|citation)s?\b", text) and not re.search(
            r"\bterms?\s*(?:(?:&|and)\s+citation|\(.*citation)", text):
        return None
    # Remove comparison-column qualifiers before splitting multi-document roles.
    text = re.sub(r"\s+(?:term|terms)\s+(?:&|and)\s+citation$", "", text)
    text = re.sub(r"\s*\((?:exact |with )?(?:extract|text|citation).*\)$", "", text)
    parts = [_words(part) for part in re.split(r"/|&|\band\b", text)]
    roles = [part if part in sources else _SOURCE_SUFFIX.sub("", part) for part in parts]
    if not any(role in sources for role in roles):
        return None
    return roles


def _resolve_priority(receipts, cache, matched_docs):
    """Require a direct, uncontradicted clause for each differing source."""
    values_by_source = defaultdict(set)
    for receipt in receipts:
        values_by_source[_words(Path(receipt.document).stem)].add(receipt.value)
    if any(len(values) != 1 for values in values_by_source.values()):
        return None, []
    candidates = []
    for source, values in values_by_source.items():
        others = {name for name, other_values in values_by_source.items() if values != other_values}
        clauses = []
        for other in sorted(others):
            forward = [
                clause for doc in matched_docs for clause in cache[doc].priority.get((source, other), [])
            ]
            reverse = any(cache[doc].priority.get((other, source)) for doc in matched_docs)
            if not forward or reverse:
                break
            clauses.append(min(forward, key=lambda clause: len(clause.quote)))
        else:
            candidates.append((next(iter(values)), clauses))
    return candidates[0] if len(candidates) == 1 else (None, [])


def _inspect_cell(field, cell, roles, sources, cache, combined):
    receipts = []
    missing = []
    matched_docs = []
    for role in roles:
        matches = sources.get(role, [])
        if len(matches) != 1:
            missing.append(role)
            continue
        doc = matches[0]
        matched_docs.append(doc)
        evidence = cache[doc].facts.get(field, [])
        if not evidence:
            missing.append(role)
        receipts.extend(evidence)
    values = {r.value for r in receipts}
    raw = str(cell if cell is not None else "").strip().strip("*").strip()
    literal = _LITERAL.fullmatch(raw)
    actual = set()
    if literal and not combined:
        actual = {_duration(literal)}
    elif (combined or field in _REPORTING_DEADLINE) and not raw.startswith("="):
        actual = _clause_values(raw, field)
    expected, precedence = None, []
    if values and "" not in values and not missing:
        if len(values) == 1:
            expected = next(iter(values))
        else:
            expected, precedence = _resolve_priority(receipts, cache, matched_docs)
    if expected is None:
        state = "unverified"
        reason = ("conflicting source evidence without a clear precedence clause"
                  if len(values - {""}) > 1 else "missing or ambiguous source evidence")
    elif len(actual) == 1:
        state = "verified" if actual == {expected} else "mismatch"
        reason = "matches source" if state == "verified" else "value or unit differs from source"
    else:
        state, reason = "unverified", "cell does not express one supported duration for this field"
    return dict(field=field, status=state, reason=reason, expected=expected,
                observed=sorted(actual), cell_text=raw, missing_sources=missing,
                evidence=[asdict(r) for r in receipts],
                precedence=[asdict(r) for r in precedence])


def _scan_sheet(sheet, sources, cache):
    findings, issues = [], []
    skipped = 0
    columns = []
    direct_fields = set()
    for row_num, row in enumerate(sheet.values, 1):
        labels = [i for i, value in enumerate(row) if _TERM_HEADER.fullmatch(_words(value))]
        if labels:
            candidates = [(i, roles) for i, value in enumerate(row)
                          if (roles := _source_names(value, sources))]
            if candidates:
                bindings = [role for _, roles in candidates for role in roles]
                columns = []
                identities = [doc for role in bindings for doc in sources.get(role, [])]
                if (len(labels) != 1 or len(candidates) < 2 or len(bindings) != len(set(bindings))
                        or len(identities) != len(set(identities))):
                    issues.append(f"{sheet.title} row {row_num}: ambiguous comparison headers")
                    continue
                columns = candidates
                headers = row
                label_column = labels[0]
                direct_fields = set()
                for role in bindings:
                    for doc in sources.get(role, []):
                        if doc not in cache:
                            cache[doc] = _evidence(doc)
                        direct_fields.update(key for key, items in cache[doc].facts.items()
                                             if any(r.value for r in items))
                continue
        if not columns or not row[label_column]:
            continue
        fields = _row_fields(_words(row[label_column]))
        if not any(field in _CLAUSES or field in _REPORTING_DEADLINE or field in direct_fields
                   for field in fields):
            skipped += 1
            continue
        for i, roles in columns:
            for field in fields:
                item = _inspect_cell(field, row[i], roles, sources, cache, len(fields) > 1)
                findings.append(dict(sheet=sheet.title, cell=f"{get_column_letter(i + 1)}{row_num}",
                                     header=str(headers[i]), sources=roles, **item))
    return findings, issues, skipped


def verify_workbook(path: Path, documents: list[Document], *, reference: str | None = None) -> dict:
    from .workbook_citations import citation_findings, index_sections

    reference_docs = [doc for doc in documents if doc.name == reference]
    if reference and len(reference_docs) != 1:
        raise ValueError("Select one uniquely named reference document in --docs")
    sections = index_sections(reference_docs[0]) if reference else {}
    sources = defaultdict(list)
    for doc in documents:
        if Path(doc.name).suffix.lower() in {".docx", ".txt", ".md"}:
            stem = _words(Path(doc.name).stem)
            sources[stem].append(doc)
            if stem.startswith("draft "):
                sources[stem.removeprefix("draft ")].append(doc)
    findings, issues = [], []
    cache = {}
    skipped = 0
    try:
        with closing(load_workbook(path, read_only=True, data_only=False)) as book:
            for sheet in book:
                items, warnings, outside_scope = _scan_sheet(sheet, sources, cache)
                if reference:
                    findings.extend(citation_findings(sheet, reference_docs[0], sections))
                findings.extend(items)
                issues.extend(warnings)
                skipped += outside_scope
    except (OSError, BadZipFile, InvalidFileException, ParseError, XMLSyntaxError, KeyError, ValueError) as exc:
        issues.append(f"Could not read workbook: {exc}")
    counts = Counter(f["status"] for f in findings)
    status = "verified_scoped"
    if counts["mismatch"]:
        status = "mismatch"
    elif issues or counts["unverified"] or not findings:
        status = "unverified"
    if not findings and not issues:
        issues.append("No supported duration fields with identifiable source columns found.")
    return dict(workbook=path.name, status=status, checks=len(findings),
                counts={s: counts[s] for s in ("verified", "mismatch", "unverified")},
                other_comparison_rows=skipped, issues=issues, findings=findings)


def format_report(report: dict) -> str:
    counts = report["counts"]
    lines = [f"{report['workbook']}  {report['status']}",
             f"{counts['verified']} verified, {counts['mismatch']} mismatched, "
             f"{counts['unverified']} unverified. "
             f"{report['other_comparison_rows']} other comparison rows outside scope."]
    for item in report["findings"]:
        actual = ", ".join(item["observed"]) or "unresolved"
        lines.append(f"{item['status']:10} {item['sheet']}!{item['cell']}  {item['field']}  "
                     f"[{item['header']}]  expected {item['expected'] or 'unresolved'}, observed {actual}")
        for receipt in item["evidence"]:
            lines.append(f"           {receipt['document']}, {receipt['location']}  "
                         f"{receipt['value'] or 'unresolved'}")
        for receipt in item["precedence"]:
            lines.append(f"           Precedence from {receipt['document']}, "
                         f"{receipt['location']}  {receipt['value']} controls")
        if item["status"] == "unverified":
            lines.append(f"           {item['reason']}")
    lines.extend(report["issues"])
    return "\n".join(lines)
