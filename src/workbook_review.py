"""Offline evidence, review snapshots and regression replay for authored workbooks."""
import hashlib
import json
import os
import posixpath
import re
from collections import defaultdict
from contextlib import closing
from pathlib import Path
from tempfile import NamedTemporaryFile, TemporaryDirectory
from zipfile import BadZipFile, ZipFile

from lxml import etree
from openpyxl import load_workbook

from .ingestion import ingest_directory
from .swarm.workbook_cells import _LITERAL, _source_lines, verify_workbook


def digest(path):
    with path.open("rb") as stream:
        return hashlib.file_digest(stream, "sha256").hexdigest()


def publish(path, write):
    """Stage an entire result before making it visible. Never replace a user's file."""
    with NamedTemporaryFile(dir=path.parent, delete=False) as handle:
        staged = Path(handle.name)
    try:
        write(staged)
        os.link(staged, path)
    finally:
        staged.unlink(missing_ok=True)


def write_lineage(swarm_dir, output_dir, traces, entries):
    by_id = defaultdict(list)
    for entry in entries:
        by_id[entry.id].append(entry)
    books = {}
    for filename, sheets in traces.items():
        ids = {i for rows in sheets.values() for row in rows.values() for i in row["entry_ids"]}
        books[filename] = dict(sha256=digest(output_dir / filename), sheets=sheets,
                               entries={i: [e.to_dict() for e in by_id[i]] for i in sorted(ids)})
    (swarm_dir / "workbook_lineage.json").write_text(json.dumps(books, indent=2))


def select(report, target):
    if "!" not in target:
        raise ValueError("Use a worksheet and address such as 'Deviation Register!D3'")
    sheet, coord = target.rsplit("!", 1)
    if not sheet or not re.fullmatch(r"[A-Za-z]{1,3}[1-9][0-9]{0,6}", coord):
        raise ValueError("Expected a single worksheet cell")
    return [f for f in report["findings"] if f["sheet"] == sheet and f["cell"] == coord.upper()]


def projection(findings):
    # Keep the source passages as well as the decision so a same-value edit reopens review.
    return sorted(findings, key=lambda f: f["field"])


def read_json(path):
    return json.loads(path.read_text(encoding="utf-8"))


def section_observations(entries, findings, docs):
    """Compare recorded section labels with the nearest heading above a source receipt."""
    observations = []
    for doc in docs:
        relevant = [r for f in findings for r in f["evidence"] if r["document"] == doc.name]
        if not relevant:
            continue
        locations = {r["location"] for r in relevant}
        headings = {}
        current = None
        for location, text in _source_lines(doc):
            heading = re.match(r"^(Section|Schedule)\s+(\d+(?:\.\d+)*)\s+[—–-]", text, re.I)
            if heading:
                current = heading.group(1).lower(), heading.group(2)
            if current and location in locations:
                headings[location] = " ".join(current)
        for entry in entries:
            source = entry.get("source") or {}
            if source.get("document") != doc.name:
                continue
            label = re.match(r"(Section|Schedule)\s+(\d+(?:\.\d+)*)\b", source.get("section") or "", re.I)
            if not label:
                continue
            claimed = label[0].lower()
            for location, actual in headings.items():
                observations.append(dict(entry_id=entry.get("id"), document=doc.name,
                    location=location, recorded_section=claimed, receipt_section=actual,
                    agrees=claimed == actual))
    return observations


def trace_cell(workbook, cell, findings, docs, lineage=None, snapshot=None):
    sheet, coord = cell.rsplit("!", 1)
    with closing(load_workbook(workbook, read_only=True)) as book:
        saved = book[sheet][coord.upper()].value
    result = dict(cell=cell, saved_value=saved, findings=findings,
                  writer=None, recorded_entries=[], candidate_entries=[],
                  first_observed_issue="insufficient recorded evidence")
    if lineage:
        signature = digest(workbook)
        records = [b for b in read_json(lineage).values() if b["sha256"] == signature]
        if len(records) != 1:
            raise ValueError("Lineage belongs to another workbook version or is ambiguous")
        book = records[0]
        writer = book["sheets"].get(sheet, {}).get(coord.upper())
        result["writer"] = writer
        if writer:
            for identifier in writer["entry_ids"]:
                matches = book["entries"].get(identifier, [])
                result["recorded_entries"].append(dict(id=identifier, matches=matches,
                    resolution={0: "missing", 1: "unique"}.get(len(matches), "ambiguous")))
            if (saved if saved is not None else "") != writer["writer_value"]:
                result["first_observed_issue"] = "saved value differs from writer input"
            elif any(f["status"] == "mismatch" for f in findings):
                result["first_observed_issue"] = "mismatch already present in writer input"
            elif findings and all(f["status"] == "verified" for f in findings):
                result["first_observed_issue"] = "saved value verified within scope"
    if snapshot:
        entries = read_json(snapshot)["entries"]
        for entry in entries:
            if entry.get("status") != "active":
                continue
            for f in findings:
                matched = any(r["document"] == (entry.get("source") or {}).get("document")
                              and r["value"] and re.search(r"(?<!\w)" + re.escape(r["value"]) + r"(?!\w)",
                                                         entry["content"], re.I)
                              for r in f["evidence"])
                if matched:
                    result["candidate_entries"].append(entry)
                    break
    recorded = [group["matches"][0] for group in result["recorded_entries"]
                if group["resolution"] == "unique"]
    result["recorded_section_checks"] = section_observations(recorded, findings, docs)
    result["candidate_section_checks"] = section_observations(result["candidate_entries"], findings, docs)
    if any(not check["agrees"] for check in result["recorded_section_checks"]):
        result["first_observed_issue"] = "recorded entry section differs from source receipt heading"
    return result


def plan_repair(findings):
    if len(findings) != 1 or findings[0]["status"] != "mismatch":
        raise ValueError("Repair requires one unambiguous mismatched claim in this cell")
    item = findings[0]
    replacement = item.get("replacement")
    if replacement is None and _LITERAL.fullmatch(item["cell_text"]):
        replacement = item["expected"]
    if not replacement:
        raise ValueError("This cell requires a manual edit")
    return dict(sheet=item["sheet"], cell=item["cell"], before=item["cell_text"],
                after=replacement, evidence=item["evidence"], cited_heading=item.get("cited_heading", []),
                precedence=item["precedence"])


def patch_cell(source, output, plan):
    """Edit only the target worksheet part. Preserve styles, formulas and other ZIP parts."""
    with closing(load_workbook(source, read_only=True, rich_text=True)) as book:
        value = book[plan["sheet"]][plan["cell"]].value
        if not isinstance(value, str) or value != plan["before"]:
            raise ValueError("Only an unchanged plain-text cell can be repaired")
    with ZipFile(source) as zin, ZipFile(output, "w") as zout:
        wb = etree.fromstring(zin.read("xl/workbook.xml"))
        sheet, = [s for s in wb.findall(".//{*}sheet") if s.get("name") == plan["sheet"]]
        rel = sheet.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id")
        links = etree.fromstring(zin.read("xl/_rels/workbook.xml.rels"))
        target, = [r.get("Target") for r in links if r.get("Id") == rel]
        member = posixpath.normpath(posixpath.join("xl", target)).lstrip("/")
        if member not in zin.namelist():
            raise ValueError("Workbook worksheet part is missing")
        for part in zin.infolist():
            data = zin.read(part)
            if part.filename == member:
                xml = etree.fromstring(data)
                cell, = xml.xpath(".//*[local-name()='c' and @r=$address]", address=plan["cell"])
                if cell.get("t") not in {"s", "inlineStr"} or cell.find("{*}f") is not None:
                    raise ValueError("Only literal text cells can be repaired")
                if cell.find(".//{*}r") is not None:
                    raise ValueError("Rich text requires a manual edit")
                ns = etree.QName(cell).namespace
                for child in list(cell):
                    if etree.QName(child).localname in {"is", "v"}:
                        cell.remove(child)
                cell.set("t", "inlineStr")
                inline = etree.Element(f"{{{ns}}}is")
                cell.insert(0, inline)
                etree.SubElement(inline, f"{{{ns}}}t").text = plan["after"]
                data = etree.tostring(xml, encoding="utf-8")
            zout.writestr(part, data)
        zout.comment = zin.comment


def values(path):
    with path.open("rb") as stream, closing(load_workbook(stream, read_only=True)) as book:
        return {(s.title, c.coordinate): c.value for s in book for row in s for c in row
                if c.value is not None}


def apply_repair(path, docs, reference, plan, output):
    if output.suffix.lower() != ".xlsx":
        raise ValueError("Choose a new .xlsx output file")
    def write(staged):
        # openpyxl checks path extensions. Use a typed name for the validation pass.
        with TemporaryDirectory(dir=staged.parent) as directory:
            copy = Path(directory) / "repaired.xlsx"
            patch_cell(path, copy, plan)
            before, after = values(path), values(copy)
            key = (plan["sheet"], plan["cell"])
            if before.get(key) != plan["before"] or after.get(key) != plan["after"]:
                raise ValueError("Workbook differs from the repair preview")
            if {k for k in before.keys() | after.keys() if before.get(k) != after.get(k)} != {key}:
                raise ValueError("Additional workbook cells changed")
            checked = verify_workbook(copy, docs, reference=reference)
            items = select(checked, "!".join(key))
            if len(items) != 1 or items[0]["status"] != "verified":
                raise ValueError("The repaired cell did not verify")
            result.update(workbook_status=checked["status"], counts=checked["counts"],
                          changed_cells=["!".join(key)], repaired_finding=items[0])
            os.replace(copy, staged)
    result = {}
    publish(output, write)
    return result


def make_case(path, docs_dir, reference, target, findings, output):
    # Preserve source hierarchies (and duplicate names) inside a portable case.
    def write(staged):
        with ZipFile(staged, "w") as archive:
            archive.write(path, "input.xlsx")
            for doc in sorted(docs_dir.rglob("*")):
                if doc.is_file() and (doc.name == "LICENSE" or doc.suffix.lower() in {".txt", ".docx", ".md"}):
                    archive.write(doc, "docs/" + doc.relative_to(docs_dir).as_posix())
            archive.writestr("case.json", json.dumps(dict(version=1, target=target,
                             reference=reference, expected=projection(findings))))
        if not replay(staged)["passed"]:
            raise ValueError("Case did not reproduce the confirmed finding")
    publish(output, write)


def replay(bundle):
    with TemporaryDirectory() as directory, ZipFile(bundle) as archive:
        root = Path(directory).resolve()
        manifest = json.loads(archive.read("case.json"))
        if manifest["version"] != 1:
            raise ValueError("Unsupported regression case version")
        docs = root / "docs"
        docs.mkdir()
        (root / "input.xlsx").write_bytes(archive.read("input.xlsx"))
        for info in archive.infolist():
            if info.filename.startswith("docs/") and not info.is_dir():
                dest = (root / info.filename).resolve()
                if not dest.is_relative_to(docs):
                    raise ValueError("Invalid source path inside case")
                dest.parent.mkdir(parents=True, exist_ok=True)
                dest.write_bytes(archive.read(info))
        report = verify_workbook(root / "input.xlsx", ingest_directory(docs, lazy=True),
                                 reference=manifest["reference"])
        actual = projection(select(report, manifest["target"]))
        return dict(passed=bool(actual) and actual == manifest["expected"], target=manifest["target"],
                    expected=manifest["expected"], actual=actual)


def add_commands(sub):
    group = sub.add_parser("review-workbook", help="Trace, review, repair or replay workbook findings")
    actions = group.add_subparsers(dest="action", required=True)
    for action, help_text in [
        ("trace", "Inspect a cell and optional Irys lineage"),
        ("preview", "Preview a verified repair and its approval token"),
        ("apply", "Apply a preview to a new workbook and verify its changes"),
        ("approve", "Save a review receipt for a cell"),
        ("changes", "Recheck an approved cell against current evidence"),
        ("capture", "Freeze a confirmed finding with its workbook and sources"),
    ]:
        cmd = actions.add_parser(action, help=help_text)
        cmd.add_argument("workbook", type=Path)
        cmd.add_argument("--docs", type=Path, required=True)
        cmd.add_argument("--reference", help="Source filename for section-heading checks")
        if action != "changes":
            cmd.add_argument("--cell", required=True, help="Sheet!A1")
        if action in {"apply", "approve", "capture"}:
            cmd.add_argument("--out", type=Path, required=True, help="New output path")
        if action == "trace":
            cmd.add_argument("--lineage", type=Path)
            cmd.add_argument("--snapshot", type=Path, help="Search a historical snapshot for candidate entries")
        if action == "apply":
            cmd.add_argument("--token", required=True, help="Approval token from preview")
        if action == "changes":
            cmd.add_argument("--receipt", type=Path, required=True)
    cmd = actions.add_parser("replay", help="Rerun a portable regression case")
    cmd.add_argument("bundle", type=Path)


def raw_cell(workbook, target):
    sheet, coord = target.rsplit("!", 1)
    with closing(load_workbook(workbook, read_only=True)) as book:
        if sheet in book.sheetnames:
            cell = book[sheet][coord.upper()]
            return [cell.data_type, str(cell.value)]


def review_change(receipt, findings, value):
    reasons = []
    old = receipt["findings"]
    if not findings or len(old) != len(findings):
        reasons.append("claim coverage changed")
    for key, reason in [("cell_text", "cell edited"), ("evidence", "source evidence changed"),
                        ("precedence", "controlling clause changed"), ("status", "verification changed")]:
        if [f[key] for f in old] != [f[key] for f in findings]:
            reasons.append(reason)
    if "value" in receipt and receipt["value"] != value and "cell edited" not in reasons:
        reasons.append("cell edited")
    changed = bool(reasons) or old != findings
    return dict(cell=receipt["cell"], review="reopened" if changed else "current",
                reasons=reasons or (["claim metadata changed"] if changed else []),
                previous=old, current=findings)


def run(args):
    if args.action == "replay":
        result = replay(args.bundle)
        return result, 0 if result["passed"] else 1
    if not args.docs.is_dir():
        raise ValueError("--docs must be an existing directory")
    docs = ingest_directory(args.docs, lazy=True)
    if args.action == "changes":
        paths = sorted(args.receipt.glob("*.json")) if args.receipt.is_dir() else [args.receipt]
        if not paths:
            raise ValueError("No review receipts found")
        reports = {}
        changes = []
        for path in paths:
            receipt = read_json(path)
            reference = receipt["reference"]
            if reference and sum(doc.name == reference for doc in docs) != 1:
                changes.append(dict(cell=receipt["cell"], review="reopened",
                                    reasons=["reference document missing or ambiguous"],
                                    previous=receipt["findings"], current=[]))
                continue
            if reference not in reports:
                reports[reference] = verify_workbook(args.workbook, docs, reference=reference)
            current = projection(select(reports[reference], receipt["cell"]))
            changes.append(review_change(receipt, current, raw_cell(args.workbook, receipt["cell"])))
        return {"reviews": changes}, int(any(c["review"] == "reopened" for c in changes))
    reference = args.reference
    target = args.cell
    report = verify_workbook(args.workbook, docs, reference=reference)
    findings = projection(select(report, target))
    if args.action == "trace":
        return trace_cell(args.workbook, target, findings, docs, args.lineage, args.snapshot), 0
    if not findings:
        raise ValueError("No scoped finding for that cell")
    if args.action == "approve":
        saved = dict(cell=target, reference=reference, findings=findings, value=raw_cell(args.workbook, target))
        publish(args.out, lambda p: p.write_text(json.dumps(saved, indent=2)))
        return dict(review="recorded", cell=target, receipt=str(args.out)), 0
    if args.action == "capture":
        make_case(args.workbook, args.docs, reference, target, findings, args.out)
        return dict(case=str(args.out), cell=target, replay="passed"), 0
    plan = plan_repair(findings)
    token = hashlib.sha256(json.dumps([digest(args.workbook), findings, plan],
                                      sort_keys=True).encode()).hexdigest()
    if args.action == "preview":
        return dict(plan=plan, token=token), 0
    if args.token != token:
        raise ValueError("Preview token is stale or belongs to a different repair")
    return apply_repair(args.workbook, docs, reference, plan, args.out), 0


def main(args):
    try:
        result, status = run(args)
    except (ValueError, OSError, KeyError, BadZipFile, etree.XMLSyntaxError) as exc:
        print(json.dumps({"error": str(exc)}))
        return 2
    print(json.dumps(result, indent=2, default=str))
    return status
