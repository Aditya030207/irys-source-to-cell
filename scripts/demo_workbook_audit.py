"""Replay the release checks on original artifacts and controlled edits."""
from contextlib import closing
from pathlib import Path
from tempfile import TemporaryDirectory

from openpyxl import load_workbook

from src.ingestion import ingest_directory
from src.swarm.placement_verifier import evaluate_placements
from src.swarm.survival_trace import extract_artifact_texts
from src.swarm.workbook_cells import verify_workbook
from src.workbook_audit import audit_workbook, read_checklist

from .demo_workbook_cells import DEMO, ORIGINAL


def statuses(report):
    return {finding["id"]: finding["status"] for finding in report["findings"]}


def edited_copy(original, destination, edit):
    with closing(load_workbook(original)) as book:
        edit(book)
        book.save(destination)


def main():
    release = DEMO / "release-comparison.xlsx"
    banking_rules = read_checklist(DEMO / "checklists/banking-release.json")
    memo_rules = read_checklist(DEMO / "checklists/banking-memo.json")
    original = audit_workbook(release, banking_rules)
    expected = {rule["id"]: "verified" for section in ("requirements", "dashboard")
                for rule in banking_rules[section]}
    expected.update({"borrower-favorable-total": "mismatch", "conforming-total": "mismatch"})
    actual = statuses(original)
    if actual != expected:
        raise ValueError(f"Unexpected banking result: {actual}")
    for item in original["findings"]:
        if item["status"] == "mismatch":
            print(item["message"])

    memo = audit_workbook(ORIGINAL, memo_rules, memo=ORIGINAL.with_name("executive-summary.docx"))
    expected_memo = dict.fromkeys((rule["id"] for rule in memo_rules["memo"]), "verified")
    expected_memo["revolver-floor"] = "mismatch"
    if statuses(memo) != expected_memo:
        raise ValueError(f"Unexpected workbook-to-memo result: {statuses(memo)}")
    for item in memo["findings"]:
        if item["status"] == "mismatch":
            print(f"Workbook and memo: {item['message']}")

    with TemporaryDirectory() as directory:
        copy = Path(directory) / "controlled-edit.xlsx"
        docs = ingest_directory(DEMO / "documents", lazy=True)
        covenants = "Negative Covenants & Baskets"
        rule = "C-010-rp-basket"
        edited_copy(release, copy, lambda book: book[covenants].delete_rows(13))
        baseline = verify_workbook(copy, docs)
        result = statuses(audit_workbook(copy, banking_rules))
        if (baseline["status"], baseline["checks"]) != ("verified_scoped", 8) or result != (expected | {rule: "missing"}):
            raise ValueError(f"Omission control failed: {baseline['status']}, {result}")
        print("Deleted a required row: duration checker still passes 8 checks; release check flags the omission.")

        edited_copy(release, copy, lambda book: book[covenants].move_range("A13:G13", rows=20))
        if statuses(audit_workbook(copy, banking_rules)) != expected:
            raise ValueError("The required row move changed the release result")
        print("Moved the intact row: its required finding still verifies.")

        def swap_margins(book):
            sheet = book["Section 2 - Pricing & Fees"]
            sheet["C2"].value, sheet["D2"].value = sheet["D2"].value, sheet["C2"].value

        edited_copy(release, copy, swap_margins)
        packet = [dict(target_file=copy.name, importance="critical", verification_terms=[term])
                  for term in ("400 bps", "425 bps")]
        placements = evaluate_placements(packet, extract_artifact_texts(copy.parent, [copy.name]))
        result = statuses(audit_workbook(copy, banking_rules))
        if (not all(item["found"] for item in placements)
                or result != (expected | {"C-001-rate-comparison": "mismatch"})):
            raise ValueError(f"Role swap control failed: {result}")
        print("Swapped both margins: upstream presence checks find both terms; the release check flags the wrong roles.")

        check_lease(copy)
    return 0


def check_lease(copy):
    lease = DEMO / "lease/negotiation-priority-matrix.xlsx"
    rules = read_checklist(DEMO / "checklists/lease.json")
    expected = dict.fromkeys((rule["id"] for rule in rules["requirements"]), "verified")
    actual = statuses(audit_workbook(lease, rules))
    if actual != expected:
        raise ValueError(f"Second-deal positive control failed: {actual}")

    def swap_lease_role(book):
        sheet = book["LC Burn-Down Trajectory"]
        sheet["D4"] = sheet["F4"].value

    edited_copy(lease, copy, swap_lease_role)
    actual = statuses(audit_workbook(copy, rules))
    if actual != (expected | {"lease-letter-of-credit-years-4-6-section-7-1-h": "mismatch"}):
        raise ValueError(f"Second-deal amount mutation failed: {actual}")
    edited_copy(lease, copy, lambda book: book["TI Allowance & Buildout Model"].insert_rows(4))
    if statuses(audit_workbook(copy, rules)) != expected:
        raise ValueError("A row insertion displaced a valid lease finding")
    print("Independent lease: three claims verify after a row insert; copying the LOI amount into the draft column flags one mismatch.")


if __name__ == "__main__":
    raise SystemExit(main())
