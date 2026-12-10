import json
from types import SimpleNamespace
from zipfile import ZipFile

import pytest

from scripts.demo_workbook_cells import DEMO, ORIGINAL
from src.runner import _write_xlsx
from src.swarm.models import Entry, EntrySource
from src import workbook_review as review


LEASE = DEMO / "lease"
TARGET = "Key Economic Variance Analysis!B16"


def invoke(action, path, docs, **kwargs):
    options = dict(action=action, workbook=path, docs=docs, reference=None, lineage=None, snapshot=None)
    return review.run(SimpleNamespace(**(options | kwargs)))


def test_real_lease_preview_copy_approval_and_replay(tmp_path):
    original = LEASE / "negotiation-priority-matrix.xlsx"
    docs = LEASE / "documents"
    options = dict(reference="landlord-second-draft-lease.docx", cell=TARGET)
    before = review.digest(original)
    preview, _ = invoke("preview", original, docs, **options)
    assert preview["plan"]["before"].endswith("(Section 31.4)")
    assert preview["plan"]["after"].endswith("(Section 26.1)")
    output = tmp_path / "repaired.xlsx"
    with pytest.raises(ValueError, match="token"):
        invoke("apply", original, docs, token="obsolete", out=output, **options)
    assert not output.exists()
    receipt = tmp_path / "approval.json"
    invoke("approve", original, docs, out=receipt, **options)
    result, _ = invoke("apply", original, docs, token=preview["token"], out=output, **options)
    assert result["changed_cells"] == [TARGET]
    assert result["repaired_finding"]["status"] == "verified"
    assert review.digest(original) == before
    with ZipFile(original) as left, ZipFile(output) as right:
        changed = [name for name in left.namelist() if left.read(name) != right.read(name)]
        assert len(changed) == 1 and changed[0].startswith("xl/worksheets/sheet")
    with pytest.raises(FileExistsError):
        invoke("apply", original, docs, out=output, token=preview["token"], **options)
    changes, status = invoke("changes", output, docs, receipt=receipt)
    assert status == 1 and "cell edited" in changes["reviews"][0]["reasons"]
    bundle = tmp_path / "case.zip"
    invoke("capture", original, docs, out=bundle, **options)
    assert review.replay(bundle)["passed"]


def test_review_reopens_only_changed_evidence(tmp_path):
    docs = tmp_path / "docs"
    docs.mkdir()
    for name in ("Draft", "Terms"):
        (docs / f"{name}.txt").write_text("Notice period: 7 days")
    path = tmp_path / "test.xlsx"
    _write_xlsx(path, "| Field | Draft | Terms |\n| Notice period | 7 days | 7 days |")
    receipts = tmp_path / "reviews"
    receipts.mkdir()
    for cell in ["B2", "C2"]:
        invoke("approve", path, docs, cell="Analysis!" + cell, out=receipts / (cell + ".json"))
    assert invoke("changes", path, docs, receipt=receipts)[1] == 0
    (docs / "Draft.txt").write_text("Notice period: 9 days")
    result, status = invoke("changes", path, docs, receipt=receipts)
    assert status == 1
    assert [r["review"] for r in result["reviews"]] == ["reopened", "current"]
    assert "source evidence changed" in result["reviews"][0]["reasons"]


def test_recorded_trace_preserves_input_line_and_disambiguates_entries(tmp_path):
    writer = {}
    path = tmp_path / "test.xlsx"
    _write_xlsx(path, "# Sheet: Review\n| Field | Draft | Terms |\n| Notice period | 9 days [[irys:e1,e2]] | 3 days |",
                trace=writer)
    docs = tmp_path / "docs"
    docs.mkdir()
    for name in ("Draft", "Terms"):
        (docs / f"{name}.txt").write_text("Notice period: 3 days")
    entry = Entry(id="e1", content="Notice period: 9 days", source=EntrySource(document="Draft.txt"))
    review.write_lineage(tmp_path, tmp_path, {path.name: writer}, [entry])
    lineage = tmp_path / "workbook_lineage.json"
    trace, _ = invoke("trace", path, docs, cell="Review!B2", lineage=lineage)
    assert trace["writer"] == {"input_line": 3, "writer_value": "9 days", "entry_ids": ["e1", "e2"]}
    assert trace["saved_value"] == "9 days"
    assert [r["resolution"] for r in trace["recorded_entries"]] == ["unique", "missing"]
    assert trace["first_observed_issue"] == "mismatch already present in writer input"
    _write_xlsx(path, "| different | book |")
    with pytest.raises(ValueError, match="another workbook"):
        invoke("trace", path, docs, cell="Analysis!A1", lineage=lineage)


def test_historical_entry_is_a_candidate(tmp_path):
    snapshot = ORIGINAL.parent.parent / "swarm/blackboard_iter_12_final.json"
    trace, _ = invoke("trace", ORIGINAL, DEMO / "documents", cell="Deviation Register!E3", snapshot=snapshot)
    assert trace["writer"] is None and not trace["recorded_entries"]
    assert any(c["entry_id"] == "e677" and c["receipt_section"] == "section 2.09" and not c["agrees"]
               for c in trace["candidate_section_checks"])


def test_regression_replay_fails_when_expectation_changes(tmp_path):
    bundle = tmp_path / "case.zip"
    invoke("capture", ORIGINAL, DEMO / "documents", cell="Deviation Register!E3", out=bundle)
    altered = tmp_path / "changed.zip"
    with ZipFile(bundle) as src, ZipFile(altered, "w") as dst:
        for name in src.namelist():
            data = src.read(name)
            if name == "case.json":
                manifest = json.loads(data)
                manifest["expected"][0]["expected"] = "99 days"
                data = json.dumps(manifest)
            dst.writestr(name, data)
    assert not review.replay(altered)["passed"]
