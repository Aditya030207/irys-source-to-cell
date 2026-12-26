"""Exercise the release decision and its offline report with published fixtures."""
import argparse
import json
from hashlib import sha256
from shutil import copyfile
from contextlib import closing

import pytest
from openpyxl import load_workbook

from lxml import html

from scripts.demo_workbook_cells import DEMO
from src.workbook_audit import add_command, audit_workbook, compare_reports, main, read_checklist, render_html


def test_cli_blocks_the_published_dashboard_and_writes_a_review_report(tmp_path, capsys):
    parser = argparse.ArgumentParser()
    add_command(parser.add_subparsers(required=True))
    output = tmp_path / "audit.html"
    args = parser.parse_args([
        "audit-workbook", str(DEMO / "release-comparison.xlsx"),
        "--checklist", str(DEMO / "checklists/banking-release.json"),
        "--html", str(output), "--json",
    ])
    assert main(args) == 1
    report = json.loads(capsys.readouterr().out)
    assert report["status"] == "blocked"
    assert report["counts"] == {"verified": 6, "mismatch": 2, "unverified": 0, "missing": 0}
    tree = html.parse(str(output))
    assert tree.xpath("string(//h1)") == "Release blocked"
    first = tree.xpath("//article")[0].text_content()
    assert "Summary Dashboard!D28 reports 0" in first
    assert "Summary Dashboard!D25" in first
    cards = tree.xpath("//article")
    assert cards[0].xpath("boolean(.//details[@open])")
    assert not cards[-1].xpath("boolean(.//details[@open])")

    args.workbook = DEMO / "lease/negotiation-priority-matrix.xlsx"
    args.checklist = DEMO / "checklists/lease.json"
    args.html = None
    assert main(args) == 0
    assert json.loads(capsys.readouterr().out)["counts"]["verified"] == 3


def test_report_identifies_inputs_and_detects_a_replaced_workbook(tmp_path):
    source = DEMO / "lease/negotiation-priority-matrix.xlsx"
    workbook = tmp_path / source.name
    copyfile(source, workbook)
    checklist = read_checklist(DEMO / "checklists/lease.json")
    first = audit_workbook(workbook, checklist)
    assert first["inputs"][0]["sha256"] == sha256(source.read_bytes()).hexdigest()
    # ZIP readers allow a trailing comment. Different bytes must have a new identity.
    with workbook.open("ab") as stream:
        stream.write(b"changed artifact")
    second = audit_workbook(workbook, dict(reversed(list(checklist.items()))))
    assert first["inputs"][0] != second["inputs"][0]
    assert first["inputs"][1] == second["inputs"][1]
    assert first["findings"] == second["findings"]
    page = html.fromstring(render_html(first))
    assert first["inputs"][0]["sha256"] in page.text_content()
    assert "Source documents are outside this receipt" in page.text_content()


def test_baseline_comparison_tracks_repairs_new_failures_and_removed_rules(tmp_path, capsys):
    workbook = tmp_path / "release.xlsx"
    copyfile(DEMO / "release-comparison.xlsx", workbook)
    checklist = read_checklist(DEMO / "checklists/banking-release.json")
    baseline = audit_workbook(workbook, checklist)
    baseline_path = tmp_path / "baseline.json"
    baseline_path.write_text(json.dumps(baseline))
    with closing(load_workbook(workbook)) as book:
        book["Summary Dashboard"]["D28"] = 3
        book["Summary Dashboard"]["C28"] = 999
        book.save(workbook)
    # Removing the other failing rule must remain visible as a scope change.
    checklist["dashboard"] = [rule for rule in checklist["dashboard"] if rule["id"] != "conforming-total"]
    checklist_path = tmp_path / "rules.json"
    checklist_path.write_text(json.dumps(checklist))
    parser = argparse.ArgumentParser()
    add_command(parser.add_subparsers(required=True))
    output = tmp_path / "comparison.html"
    args = parser.parse_args(["audit-workbook", str(workbook), "--checklist", str(checklist_path),
                              "--baseline", str(baseline_path), "--html", str(output), "--json"])
    assert main(args) == 1
    report = json.loads(capsys.readouterr().out)
    delta = report["comparison"]
    assert [item["id"] for item in delta["new_blockers"]] == ["lender-favorable-total"]
    assert [item["id"] for item in delta["resolved_blockers"]] == ["borrower-favorable-total"]
    assert [item["id"] for item in delta["removed_checks"]] == ["conforming-total"]
    assert delta["unchanged_checks"] == 5
    assert delta["checklist_changed"] is True
    assert "Removed checks (1)" in html.parse(str(output)).getroot().text_content()
    assert "Resolved findings may reflect changed rules" in output.read_text()

    args.json = False
    args.html = None
    assert main(args) == 1
    terminal = capsys.readouterr().out
    assert "New blockers (1)\n  Dashboard total | lender-favorable-total" in terminal
    assert "Resolved blockers (1)\n  Dashboard total | borrower-favorable-total" in terminal
    assert "Removed checks (1)\n  Dashboard total | conforming-total" in terminal
    assert "Changed blockers (0)" in terminal
    assert "Unchanged checks (5)" in terminal
    assert "Added checks (0)" in terminal
    assert "Resolved findings may reflect changed rules" in terminal


@pytest.mark.parametrize("baseline", [{}, {"findings": [{}]}, {"findings": [
    {"id": "a", "category": "test", "status": "verified"},
    {"id": "a", "category": "test", "status": "verified"},
]}])
def test_baseline_comparison_rejects_invalid_or_ambiguous_reports(baseline):
    with pytest.raises(ValueError):
        compare_reports({"findings": []}, baseline)


def test_baseline_comparison_keeps_existing_blockers_visible():
    old = {"category": "Dashboard total", "id": "total", "status": "mismatch", "observed": "0"}
    new = {**old, "observed": "1"}
    delta = compare_reports({"findings": [new]}, {"findings": [old]})
    assert delta["changed_blockers"] == [new]
    assert not delta["resolved_blockers"]


def test_baseline_comparison_reports_passing_and_failing_scope_additions():
    passing = {"category": "Required finding", "id": "added-pass", "status": "verified",
               "message": "New requirement verified", "locations": []}
    failing = {**passing, "id": "added-fail", "status": "missing", "message": "New requirement missing"}
    current = {"findings": [passing, failing]}
    delta = compare_reports(current, {"findings": []})
    assert delta["added_checks"] == [passing, failing]
    assert delta["new_blockers"] == [failing]
    assert delta["unchanged_checks"] == 0
    assert not delta["resolved_blockers"]
    report = {**current, "comparison": delta, "counts": {status: 0 for status in
              ("mismatch", "missing", "unverified", "verified")}, "status": "blocked",
              "memo": None, "workbook": "new.xlsx", "other_comparison_rows": None}
    text = html.fromstring(render_html(report)).text_content()
    assert "Added checks (2)" in text
    assert "New requirement verified" in text


@pytest.mark.parametrize(("before", "after", "changed"), [
    ("a" * 64, "a" * 64, False), ("a" * 64, "b" * 64, True),
    (None, "a" * 64, None), ("a" * 64, None, None),
])
def test_comparison_distinguishes_same_changed_and_unknown_checklists(before, after, changed):
    def report(digest):
        return {"findings": [], "inputs": [{"role": "Checklist", "sha256": digest}] if digest else []}
    assert compare_reports(report(after), report(before))["checklist_changed"] is changed
