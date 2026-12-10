"""Check explicit topic labels against numbered headings in a selected source."""
import re
from collections import defaultdict

from .workbook_cells import _source_lines, _words


_HEADING = re.compile(r"^Section\s+(\d+(?:\.\d+)+)\s+[—–-]\s+(.+)$", re.I)
_LABEL = re.compile(r"(?P<topic>[\w &/-]{3,90})\s+\(Section\s+(?P<section>\d+(?:\.\d+)+)\)", re.I)


def index_sections(document):
    sections = defaultdict(list)
    section = None
    for location, line in _source_lines(document):
        match = _HEADING.fullmatch(line.strip())
        if match:
            number, title = match.groups()
            section = dict(document=document.name, location=location, quote=line,
                           value=number, title=_words(title), paragraphs=[])
            sections[number].append(section)
        elif section and line.strip():
            section["paragraphs"].append((location, line))
    return sections


def citation_findings(sheet, document, sections):
    for row in sheet.iter_rows():
        for cell in row:
            if not isinstance(cell.value, str):
                continue
            match = _LABEL.fullmatch(cell.value)
            if not match:
                continue
            topic = match["topic"].strip()
            primary, *secondary = map(_words, re.split(r"\s+&\s+", topic))
            candidates = []
            for group in sections.values():
                for heading in group:
                    if heading["title"] != primary:
                        continue
                    excerpts = []
                    for phrase in secondary:
                        support = next(((loc, line) for loc, line in heading["paragraphs"]
                                        if " " + phrase + " " in " " + _words(line) + " "), None)
                        if support is None:
                            break
                        excerpts.append(dict(location=support[0], quote=support[1]))
                    else:
                        receipt = {k: v for k, v in heading.items() if k != "paragraphs"}
                        candidates.append(dict(receipt, supporting_passages=excerpts))
            cited = sections.get(match["section"], [])
            unique = len(candidates) == 1 and len(sections[candidates[0]["value"]]) == 1
            expected = candidates[0]["value"] if unique else None
            status = "unverified"
            replacement = None
            if expected is not None:
                status = "verified" if expected == match["section"] else "mismatch"
                replacement = cell.value[:match.start("section")] + expected + cell.value[match.end("section"):]
            yield dict(sheet=sheet.title, cell=cell.coordinate, field="section heading: " + topic,
                       header=topic, sources=[document.name], status=status, expected=expected,
                       observed=[match["section"]], cell_text=cell.value, missing_sources=[],
                       evidence=candidates, cited_heading=[{k: v for k, v in r.items() if k != "paragraphs"} for r in cited], precedence=[], replacement=replacement,
                       reason="Primary topic compared to section heading" if unique else
                              "No unique source heading matches the primary topic")
