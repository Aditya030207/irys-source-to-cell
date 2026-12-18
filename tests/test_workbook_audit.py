"""Exercise the release decision and its offline report with published fixtures."""
import argparse
import json

from lxml import html

from scripts.demo_workbook_cells import DEMO
from src.workbook_audit import add_command, main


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
