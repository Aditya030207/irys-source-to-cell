"""Exercise the release decision and its offline report with published fixtures."""
import argparse
import json
from hashlib import sha256
from shutil import copyfile

from lxml import html

from scripts.demo_workbook_cells import DEMO
from src.workbook_audit import add_command, audit_workbook, main, read_checklist, render_html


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
