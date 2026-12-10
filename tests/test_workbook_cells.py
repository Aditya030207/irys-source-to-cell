import json
from types import SimpleNamespace

import pytest
from docx import Document as WordDocument
from openpyxl import load_workbook

from scripts.demo_workbook_cells import DEMO, ORIGINAL
from src import runner
from src.ingestion import ingest_directory
from src.swarm.models import Document
from src.swarm.workbook_cells import verify_workbook


@pytest.fixture(scope="module")
def contracts():
    return ingest_directory(DEMO / "documents")


@pytest.mark.parametrize(("filename", "sheet", "pairs"), [
    (ORIGINAL, "Deviation Register", [("D3", "E3"), ("D4", "E4")]),
    (DEMO / "release-comparison.xlsx", "Deviation Analysis — Section 3 ", [("E13", "F13")]),
])
def test_published_layout_and_swapped_copy(tmp_path, contracts, filename, sheet, pairs):
    original = verify_workbook(filename, contracts)
    assert original["status"] == "verified_scoped"
    assert original["counts"]["verified"] == (4 if filename == ORIGINAL else 8)
    for finding in original["findings"]:
        for receipt in finding["evidence"] + finding["precedence"]:
            source = next(doc for doc in contracts if doc.name == receipt["document"])
            number = int(receipt["location"].removeprefix("paragraph "))
            assert receipt["quote"] == WordDocument(source.metadata["path"]).paragraphs[number - 1].text

    book = load_workbook(filename)
    for left, right in pairs:
        a, b = book[sheet][left], book[sheet][right]
        a.value, b.value = b.value, a.value
    path = tmp_path / "swapped.xlsx"
    book.save(path)
    book.close()
    report = verify_workbook(path, contracts)
    assert report["counts"] == {
        "verified": original["checks"] - 4, "mismatch": 4, "unverified": 0,
    }
    mismatches = [item for item in report["findings"] if item["status"] == "mismatch"]
    assert {f["cell"] for f in mismatches} == {c for pair in pairs for c in pair}


def test_published_deadlines_preserve_disagreeing_sources(contracts):
    report = verify_workbook(DEMO / "release-comparison.xlsx", contracts)
    annual, quarterly = [f for f in report["findings"] if f["precedence"]]
    for item, cell, controlling, other in (
        (annual, "C2", "120 days", "90 days"), (quarterly, "C3", "60 days", "45 days"),
    ):
        assert item["cell"] == cell
        assert item["status"] == "verified"
        assert item["expected"] == controlling
        assert {r["document"]: r["value"] for r in item["evidence"]} == {
            "commitment-letter.docx": controlling, "term-sheet.docx": other,
        }
        assert item["precedence"][0]["value"] == "Commitment Letter"


def test_published_deadlines_reject_values_from_lower_priority_source(tmp_path, contracts):
    book = load_workbook(DEMO / "release-comparison.xlsx")
    sheet = book["Section 7 - Affirmative Covenan"]
    sheet["C2"].value = sheet["C2"].value.replace("120 days", "90 days")
    sheet["C3"].value = sheet["C3"].value.replace("60 days", "45 days")
    path = tmp_path / "lower-priority.xlsx"
    book.save(path)
    book.close()
    report = verify_workbook(path, contracts)
    mismatches = [f for f in report["findings"] if f["status"] == "mismatch"]
    assert [(f["cell"], f["expected"], f["observed"]) for f in mismatches] == [
        ("C2", "120 days", ["90 days"]), ("C3", "60 days", ["45 days"]),
    ]


TEXT = "# Sheet: Renewal\n| Draft Offer | Field | Vendor Terms |\n| 2 weeks | Renewal notice | 7 business days |"
DOCS = [Document("a", "draft-offer.txt", "Renewal notice: 2 weeks"),
        Document("b", "vendor-terms.txt", "Renewal notice: 7 business days")]


@pytest.mark.parametrize(("cell", "source", "status"), [
    ("7 business days", "7 business days", "verified"),
    ("7 days", "7 business days", "mismatch"),
    ("17 business days", "7 business days", "mismatch"),
    ("7 business days", "17 business days", "mismatch"),
    ("", "7 business days", "unverified"),
    ("=7", "7 business days", "unverified"),
    ("7 business days or 9 days", "7 business days", "unverified"),
    ("7 business days", "7 business days\nRenewal notice: 8 days", "unverified"),
    ("7 business days", "7 business days\nRenewal notice: see Schedule B", "unverified"),
])
def test_new_document_pair_and_units(tmp_path, cell, source, status):
    path = tmp_path / "notice.xlsx"
    runner._write_xlsx(path, TEXT.replace("7 business days", cell))
    docs = [DOCS[0], Document("new", "vendor-terms.txt", f"Renewal notice: {source}")]
    report = verify_workbook(path, docs)
    assert report["checks"] == 2
    assert [f["status"] for f in report["findings"]] == ["verified", status]
    assert report["findings"][1]["cell"] == "C2"


def test_partial_multi_document_role(tmp_path):
    path = tmp_path / "missing.xlsx"
    runner._write_xlsx(path, TEXT.replace("Vendor Terms |", "Vendor Terms / Addendum |"))
    report = verify_workbook(path, DOCS)
    assert report["status"] == "unverified"
    assert report["findings"][1]["missing_sources"] == ["addendum"]


def test_duplicate_names_unresolved(tmp_path):
    path = tmp_path / "ambiguous.xlsx"
    runner._write_xlsx(path, TEXT)
    report = verify_workbook(path, [*DOCS, Document("c", "vendor-terms.txt", "Renewal notice: 2 weeks")])
    assert report["status"] == "unverified"
    assert report["findings"][1]["expected"] is None


def test_empty_or_invalid_workbook(tmp_path):
    path = tmp_path / "unrelated.xlsx"
    runner._write_xlsx(path, "| Region | Revenue |\n| North | 1 |")
    assert verify_workbook(path, DOCS)["status"] == "unverified"
    path.write_bytes(b"wrong format")
    assert verify_workbook(path, DOCS)["issues"]


def test_task_runner_writes_post_generation_findings(tmp_path, monkeypatch):
    task = tmp_path / "task"
    inputs = task / "documents"
    inputs.mkdir(parents=True)
    for doc in DOCS:
        (inputs / doc.name).write_text(doc.text)
    (task / "task.json").write_text(json.dumps({
        "instructions": "Compare renewal notice periods", "deliverables": {"report": "notice.xlsx"},
    }))
    monkeypatch.setenv("SWARM_ARCH", "swarm")
    monkeypatch.setattr(runner, "GeminiCaller", lambda **kwargs: None)
    usage = SimpleNamespace(total_tokens_used=0, tokens_input=0, tokens_output=0, cost_by_model={})
    monkeypatch.setattr(runner, "run_swarm", lambda *a, **kw: (TEXT.replace("2 weeks", "3 weeks [[irys:e1]]"), usage))
    out = tmp_path / "results"
    result = runner.run_single_task(task, out, task_id="renewal")
    assert result.error is None
    report, = json.loads((out / "renewal/swarm/workbook_cell_trace.json").read_text())
    lineage = json.loads((out / "renewal/swarm/workbook_lineage.json").read_text())
    assert any(cell["entry_ids"] == ["e1"] and cell["writer_value"] == "3 weeks"
               for cells in lineage["notice.xlsx"]["sheets"].values() for cell in cells.values())
    assert report["counts"]["mismatch"] == 1
    summary, = json.loads((out / "renewal/status.json").read_text())["workbook_cell_checks"]
    assert summary["status"] == "mismatch"


def test_alternative_duration_in_prose_requires_review(tmp_path, contracts):
    path = tmp_path / "conditional.xlsx"
    runner._write_xlsx(path, """
# Sheet: Revision
| Term | Commitment Letter | Draft Credit Agreement |
| Asset Sale Reinvestment Period | Reinvestment period of 365 days or 400 days, plus a 180-day extension | Reinvestment period of 270 days, plus a 90-day extension |
""")
    report = verify_workbook(path, contracts)
    assert report["status"] == "unverified"
    assert [f["status"] for f in report["findings"] if f["cell"] == "B2"] == ["unverified"] * 2


@pytest.mark.parametrize(("clause", "opposing_clause", "actual", "status"), [
    ("", "", "7 days", "unverified"),
    ("", "", "8 days", "unverified"),
    ("the Vendor Terms shall control.", "", "7 days", "verified"),
    ("the Vendor Terms shall control.", "", "8 days", "mismatch"),
    ("the Vendor Terms shall control.", "the Addendum shall control.", "7 days", "unverified"),
    ("the Vendor Terms shall control for fees only.", "", "7 days", "unverified"),
])
def test_conflicting_sources_require_explicit_precedence(tmp_path, clause, opposing_clause, actual, status):
    condition = "In the event of any conflict between this Addendum and the Vendor Terms, "
    addendum = Document("c", "addendum.txt", "Renewal notice: 8 days\n" + condition + clause)
    vendor = Document("b", "vendor-terms.txt",
                      "Renewal notice: 7 days\n" + condition + opposing_clause)
    path = tmp_path / "precedence.xlsx"
    runner._write_xlsx(path, TEXT.replace("Vendor Terms |", "Vendor Terms / Addendum |")
                       .replace("7 business days", actual))

    report = verify_workbook(path, [DOCS[0], vendor, addendum])
    cell = report["findings"][1]
    assert cell["status"] == status
    assert {receipt["value"] for receipt in cell["evidence"]} == {"7 days", "8 days"}
    if status == "unverified":
        assert cell["expected"] is None
        assert cell["precedence"] == []
    else:
        assert cell["expected"] == "7 days"
        assert cell["precedence"][0]["value"] == "Vendor Terms"
