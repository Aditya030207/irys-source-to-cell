"""Check a saved workbook against an explicit release checklist."""
from collections import Counter
from contextlib import closing
from html import escape
from hashlib import file_digest, sha256
import json
from pathlib import Path
import sys
from xml.etree.ElementTree import ParseError
from zipfile import BadZipFile

from docx.opc.exceptions import PackageNotFoundError
from lxml.etree import XMLSyntaxError
from openpyxl import load_workbook
from openpyxl.utils.exceptions import InvalidFileException

from .ingestion import ingest_directory
from .swarm.workbook_cells import verify_workbook
from .workbook_review import publish


GROUPS = {
    "requirements": "Required finding",
    "dashboard": "Dashboard total",
    "memo": "Memo comparison",
}
STATUSES = {
    "mismatch": "Mismatch",
    "missing": "Missing",
    "unverified": "Needs review",
    "verified": "Verified",
}


def read_checklist(path: Path) -> dict:
    checklist = json.loads(path.read_text(encoding="utf-8"))
    if not isinstance(checklist, dict) or type(checklist.get("version")) is not int or checklist["version"] != 1:
        raise ValueError("Expected a release checklist with version 1")
    unknown = checklist.keys() - {"version", *GROUPS}
    if unknown:
        raise ValueError("Unknown checklist groups: " + ", ".join(sorted(unknown)))
    ids = set()
    for name in GROUPS:
        rules = checklist.get(name, [])
        if not isinstance(rules, list):
            raise ValueError(f"{name} must be a list of rules")
        for rule in rules:
            identifier = rule.get("id") if isinstance(rule, dict) else None
            if not isinstance(identifier, str) or not identifier.strip():
                raise ValueError(f"Each {name} rule needs a nonempty id")
            if identifier in ids:
                raise ValueError(f"Duplicate checklist id: {identifier}")
            ids.add(identifier)
    if not ids:
        raise ValueError("The release checklist must contain at least one rule")
    return checklist


def audit_workbook(workbook: Path, checklist: dict, *, memo: Path | None = None,
                   docs: Path | None = None, reference: str | None = None) -> dict:
    from .swarm.workbook_dashboard import check_dashboard
    from .swarm.workbook_memo import check_memo
    from .swarm.workbook_requirements import check_requirements

    if checklist.get("memo") and memo is None:
        raise ValueError("The checklist contains memo rules. Provide --memo.")
    if reference and docs is None:
        raise ValueError("--reference requires --docs")
    if docs is not None and not docs.is_dir():
        raise ValueError("--docs must be a directory containing source documents")

    inputs = []
    for role, path in (("Workbook", workbook), ("Memo", memo)):
        if path is not None:
            with path.open("rb") as stream:
                digest = file_digest(stream, "sha256").hexdigest()
            inputs.append({"role": role, "name": path.name, "sha256": digest})
    configuration = json.dumps(checklist, sort_keys=True, ensure_ascii=False,
                               separators=(",", ":")).encode("utf-8")
    inputs.append({"role": "Checklist", "name": "Configured release rules",
                   "sha256": sha256(configuration).hexdigest()})

    with closing(load_workbook(workbook, read_only=True, data_only=False)) as book:
        required = check_requirements(book, checklist.get("requirements", []))
        dashboard = check_dashboard(book, checklist.get("dashboard", []))
        memo_checks = check_memo(book, memo, checklist["memo"]) if checklist.get("memo") else []
    suites = {"requirements": required, "dashboard": dashboard, "memo": memo_checks}
    findings = [dict(finding, category=GROUPS[group])
                for group, results in suites.items() for finding in results]
    extra_rows = None
    if docs is not None:
        source_report = verify_workbook(workbook, ingest_directory(docs, lazy=True), reference=reference)
        extra_rows = source_report["other_comparison_rows"]
        for index, item in enumerate(source_report["findings"], start=1):
            findings.append(dict(
                id=f"source-{index}", category="Source claim", status=item["status"],
                message=item["field"], locations=[f"{item['sheet']}!{item['cell']}"],
                expected=item["expected"], observed=item["observed"], reason=item["reason"],
                evidence=item["evidence"], precedence=item["precedence"],
            ))
        findings.extend(dict(id=f"source-warning-{index}", category="Source claim", status="unverified",
                             message=message, locations=[])
                        for index, message in enumerate(source_report["issues"], start=1))

    counts = Counter(finding["status"] for finding in findings)
    return {
        "workbook": workbook.name,
        "memo": memo.name if memo else None,
        "status": "passed" if findings and counts["verified"] == len(findings) else "blocked",
        "counts": {status: counts[status] for status in STATUSES},
        "other_comparison_rows": extra_rows,
        "findings": findings,
        "inputs": inputs,
    }


def _show(value) -> str:
    if isinstance(value, (list, tuple)):
        return " · ".join(_show(item) for item in value)
    return "" if value is None else escape(str(value))


def compare_reports(current: dict, baseline: dict) -> dict:
    """Compare declared checks without counting deleted rules as fixes."""
    def indexed(report):
        if not isinstance(report, dict) or not isinstance(report.get("findings"), list):
            raise ValueError("A baseline must be an audit JSON report containing findings")
        result = {}
        for item in report["findings"]:
            if not isinstance(item, dict) or item.get("status") not in STATUSES:
                raise ValueError("Baseline findings need a recognized status")
            key = (item.get("category"), item.get("id"))
            if any(not isinstance(value, str) or not value for value in key) or key in result:
                raise ValueError("Baseline findings need unique category and id pairs")
            result[key] = item
        return result

    before, after = indexed(baseline), indexed(current)
    delta = {name: [] for name in ("new_blockers", "resolved_blockers", "changed_blockers",
                                  "removed_checks", "added_checks")}
    delta["unchanged_checks"] = 0
    for key, item in after.items():
        old = before.get(key)
        if old is None:
            delta["added_checks"].append(item)
        if item["status"] != "verified" and (old is None or old["status"] == "verified"):
            delta["new_blockers"].append(item)
        elif old is not None and old["status"] != "verified" and item["status"] == "verified":
            delta["resolved_blockers"].append(item)
        elif old is not None and item != old and item["status"] != "verified":
            delta["changed_blockers"].append(item)
        elif item == old:
            delta["unchanged_checks"] += 1
    delta["removed_checks"] = [item for key, item in before.items() if key not in after]
    def checklist_digest(report):
        inputs = report.get("inputs", [])
        if not isinstance(inputs, list):
            return None
        matches = [item.get("sha256") for item in inputs
                   if isinstance(item, dict) and item.get("role") == "Checklist"]
        if len(matches) == 1 and isinstance(matches[0], str) and len(matches[0]) == 64:
            return matches[0]
        return None

    previous_digest, current_digest = checklist_digest(baseline), checklist_digest(current)
    delta["checklist_changed"] = (previous_digest != current_digest
                                  if previous_digest and current_digest else None)
    return delta


def _evidence(item: dict) -> str:
    lines = []
    for field in item.get("fields", []):
        heading = f"{_show(field['column'])} · {_show(field['locations'])}"
        lines.append(f"<dt>{heading}</dt><dd>{_show(field['message'])}</dd>")
        if field.get("expected") is not None:
            lines.append(f"<dd>Expected {_show(field['expected'])} ({_show(field['type'])})</dd>")
        if field.get("observed") is not None:
            lines.append(f"<dd>{_show(field['observed'])}</dd>")
    receipts = (item.get("evidence", []) + item.get("precedence", [])
                + [receipt for check in item.get("checks", []) for receipt in check["evidence"]])
    for receipt in receipts:
        heading = " · ".join(_show(receipt[key]) for key in ("document", "location") if receipt.get(key))
        lines.append(f"<dt>{heading}</dt><dd>{_show(receipt.get('quote'))}</dd>")
        for passage in receipt.get("supporting_passages", []):
            lines.append(f"<dd>{_show(passage['location'])} · {_show(passage['quote'])}</dd>")
    for term in item.get("terms", []):
        lines.append(f"<dt>{_show(term['location'])}</dt><dd>{_show(term['value'])}</dd>")
    if item.get("expected") is not None and item["category"] == "Source claim":
        lines.insert(0, f"<dt>Expected</dt><dd>{_show(item['expected'])}</dd>"
                        f"<dt>Observed</dt><dd>{_show(item['observed'])}</dd>")
    if item.get("reason"):
        lines.append(f"<dt>Source check</dt><dd>{_show(item['reason'])}</dd>")
    if not lines:
        return ""
    # Put the reviewer directly on the evidence that blocks release. Verified
    # rows stay compact so a passing report remains easy to scan.
    expanded = " open" if item.get("status") in {"mismatch", "missing", "unverified"} else ""
    return f"<details{expanded}><summary>Evidence and values</summary><dl>{''.join(lines)}</dl></details>"


def render_html(report: dict) -> str:
    metrics = "".join(f"<li><strong>{report['counts'][key]}</strong> {label}</li>"
                      for key, label in STATUSES.items())
    cards = []
    for item in sorted(report["findings"], key=lambda item: tuple(STATUSES).index(item["status"])):
        category, identifier, message = (escape(item[key]) for key in ("category", "id", "message"))
        locations = " · ".join(escape(location) for location in item["locations"])
        status = item["status"]
        cards.append(
            f'<article><p class="meta">{category} · {identifier}</p>'
            f'<h2>{message}</h2><p class="location">{locations}</p>'
            f'<span class="badge {status}">{STATUSES[status]}</span>{_evidence(item)}</article>'
        )
    memo = f" · {escape(report['memo'])}" if report["memo"] else ""
    scope = "Results apply to the configured checks."
    if report["other_comparison_rows"] is not None:
        scope += f" The source checker saw {report['other_comparison_rows']} other comparison rows outside its scope."
    decision = "Checks passed" if report["status"] == "passed" else "Release blocked"
    inputs = "".join(
        f"<dt>{_show(item['role'])} · {_show(item['name'])}</dt><dd><code>{_show(item['sha256'])}</code></dd>"
        for item in report.get("inputs", [])
    )
    receipt = ("<details><summary>Input fingerprints</summary>"
               "<p>SHA-256 identifies the workbook and memo bytes and the normalized checklist. "
               "Source documents are outside this receipt. These values identify inputs and do not certify accuracy.</p>"
               f"<dl>{inputs}</dl></details>") if inputs else ""
    comparison = ""
    if "comparison" in report:
        delta = report["comparison"]
        labels = {"new_blockers": "New blockers", "resolved_blockers": "Resolved blockers",
                  "changed_blockers": "Changed blockers", "removed_checks": "Removed checks",
                  "added_checks": "Added checks"}
        sections = []
        for key, label in labels.items():
            rows = "".join(f"<li>{_show(item['category'])} · {_show(item['id'])} · "
                           f"{_show(item.get('message', ''))}</li>" for item in delta[key])
            sections.append(f"<h3>{label} ({len(delta[key])})</h3><ol>{rows}</ol>")
        warning = ("<p class='badge unverified'>Checklist changed. Resolved findings may reflect changed rules. "
                   "Review the checklist before claiming a repair.</p>"
                   if delta.get("checklist_changed") is True else "")
        comparison = (f"<article><h2>Changes since baseline</h2>{warning}"
                      "<p>Checks match by category and id. Removed checks require review. "
                      "The release decision still uses every current check.</p>"
                      + "".join(sections) + "</article>")
    return f"""<!doctype html>
<html lang="en">
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Workbook release check</title>
<style>
:root {{ color-scheme: light; font: 16px/1.55 system-ui, sans-serif; color: #172b2a; background: #f1f5f3; }}
body {{ margin: 0; }}
header {{ background: #102f2b; color: #f4fbf8; padding: 48px max(24px, calc((100% - 916px) / 2)); }}
h1 {{ font-size: clamp(32px, 5vw, 52px); line-height: 1.1; margin: 4px 0 12px; }}
header p {{ margin: 0; max-width: 70ch; overflow-wrap: break-word; }}
ul {{ padding: 0; display: flex; flex-wrap: wrap; gap: 12px 22px; list-style: none; margin: 24px 0 12px; }}
li strong {{ font-size: 1.45rem; }}
main {{ max-width: 916px; margin: 28px auto; padding: 0 24px 32px; }}
article {{ background: white; border: 1px solid #c5d4d0; border-radius: 12px; padding: 20px; margin-block: 12px; }}
.meta {{ font-size: .8rem; color: #385f57; margin: 0; font-weight: 650; }}
h2 {{ font-size: 1.2rem; margin: 3px 0 5px; overflow-wrap: break-word; }}
.location {{ margin: 0 0 8px; color: #36524d; overflow-wrap: anywhere; }}
.badge {{ display: inline-block; padding: 3px 10px; border-radius: 6px; font-size: .85rem; font-weight: 650; }}
.mismatch,.missing {{ color: #8a2532; background: #fbe5e8; }}
.unverified {{ color: #694908; background: #fff0c4; }}
.verified {{ color: #1b5b3f; background: #dbf0e6; }}
details {{ margin-top: 10px; }}
summary {{ cursor: pointer; color: #255b50; font-weight: 600; }}
dl {{ overflow-wrap: anywhere; background: #f1f5f3; padding: 14px; border-radius: 6px; }}
dt {{ font-weight: 650; }}
dd {{ margin: 0 0 10px; white-space: pre-wrap; }}
</style>
<header><p>Workbook release check</p><h1>{decision}</h1><p>{escape(report['workbook'])}{memo}</p>
<ul>{metrics}</ul><p>{scope}</p></header>
<main>{comparison}{receipt}{''.join(cards)}</main>
</html>
"""


def add_command(sub) -> None:
    parser = sub.add_parser("audit-workbook", help="Check required workbook findings, totals and memo consistency")
    parser.add_argument("workbook", type=Path)
    parser.add_argument("--checklist", type=Path, required=True, help="Versioned JSON release checklist")
    parser.add_argument("--memo", type=Path, help="Executive summary DOCX for memo rules")
    parser.add_argument("--docs", type=Path, help="Include existing source-to-cell checks")
    parser.add_argument("--reference", help="Source filename for section-heading checks")
    parser.add_argument("--html", type=Path, help="Write a new offline HTML review report")
    parser.add_argument("--json", action="store_true", help="Print structured findings")
    parser.add_argument("--baseline", type=Path, help="Compare findings with a prior audit JSON report")


def main(args) -> int:
    try:
        report = audit_workbook(args.workbook, read_checklist(args.checklist), memo=args.memo,
                                docs=args.docs, reference=args.reference)
        if getattr(args, "baseline", None) is not None:
            baseline = json.loads(args.baseline.read_text(encoding="utf-8"))
            report["comparison"] = compare_reports(report, baseline)
        if args.html:
            publish(args.html, lambda staged: staged.write_text(render_html(report), encoding="utf-8"))
    except (OSError, BadZipFile, InvalidFileException, PackageNotFoundError, ParseError,
            XMLSyntaxError, KeyError, TypeError, ValueError) as exc:
        print(f"Audit error: {exc}", file=sys.stderr)
        return 2
    if args.json:
        print(json.dumps(report, indent=2, ensure_ascii=False, default=str))
    else:
        print(f"{report['workbook']} · {report['status']}")
        if "comparison" in report:
            print("Changes since baseline")
            if report["comparison"].get("checklist_changed") is True:
                print("Checklist changed. Resolved findings may reflect changed rules. Review the checklist before claiming a repair.")
            labels = {"new_blockers": "New blockers", "resolved_blockers": "Resolved blockers",
                      "changed_blockers": "Changed blockers", "removed_checks": "Removed checks",
                      "added_checks": "Added checks"}
            for key, label in labels.items():
                items = report["comparison"][key]
                print(f"{label} ({len(items)})")
                for item in items:
                    print(f"  {item['category']} | {item['id']} | {item.get('message', '')}")
            print(f"Unchanged checks ({report['comparison']['unchanged_checks']})")
        for item in report["findings"]:
            location = " · ".join(item["locations"])
            print(f"{STATUSES[item['status']]} | {item['id']} | {item['message']} | {location}")
    return 0 if report["status"] == "passed" else 1
