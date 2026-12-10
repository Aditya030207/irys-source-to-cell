"""Replay two published comparisons and a deliberate column swap on a temporary copy."""
from pathlib import Path
from tempfile import TemporaryDirectory

from openpyxl import load_workbook

from src.ingestion import ingest_directory
from src.swarm.placement_verifier import evaluate_placements
from src.swarm.survival_trace import extract_artifact_texts
from src.swarm.workbook_cells import format_report, verify_workbook


ROOT = Path(__file__).resolve().parents[1]
DEMO = ROOT / "demo" / "workbook-cells"
ORIGINAL = ROOT / "examples/compare-credit-agreement-to-commitment-letter/output/deviation-report.xlsx"


def main() -> int:
    docs = ingest_directory(DEMO / "documents")
    original = verify_workbook(ORIGINAL, docs)
    print("Published example\n" + format_report(original))
    if original["status"] != "verified_scoped" or original["checks"] != 4:
        return 1

    # Hold source-derived expectations fixed for the upstream presence check.
    packet = [
        dict(target_file=ORIGINAL.name, importance="high", verification_terms=[item["expected"]])
        for item in original["findings"]
    ]
    with TemporaryDirectory() as temp:
        path = Path(temp) / ORIGINAL.name
        book = load_workbook(ORIGINAL)
        sheet = book["Deviation Register"]
        for row in (3, 4):
            left, right = sheet[f"D{row}"], sheet[f"E{row}"]
            left.value, right.value = right.value, left.value
        book.save(path)
        book.close()
        swapped = verify_workbook(path, docs)
        placements = evaluate_placements(packet, extract_artifact_texts(path.parent, [path.name]))
        found = sum(item["found"] for item in placements)
        print(f"\nDeliberately swapped copy\nUpstream placement found {found}/{len(packet)} terms.")
        print(format_report(swapped))

    release = verify_workbook(DEMO / "release-comparison.xlsx", docs)
    print("\nUntouched release workbook with conflicting source deadlines\n" + format_report(release))
    resolved = [item for item in release["findings"] if item["precedence"]]
    return int(
        found != 4 or swapped["counts"]["mismatch"] != 4
        or release["status"] != "verified_scoped" or release["checks"] != 8
        or {item["expected"] for item in resolved} != {"120 days", "60 days"}
    )


if __name__ == "__main__":
    raise SystemExit(main())
