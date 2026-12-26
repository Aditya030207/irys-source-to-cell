# Verify a contract term in its workbook cell

A reviewer can use this Irys extension to trace a comparison-cell duration back to the document named above its column. The report shows the sheet, address, observed duration, expected duration and source location. JSON output includes the original quotation.

## Replay the failure

From the repository root, use Python 3.12 or 3.13 to install the project with `python -m pip install -e .`. Run the demo in that environment.

```sh
python -m scripts.demo_workbook_cells
```

The demo works offline after installation. It opens the published Irys workbook, checks four claims and swaps two pairs of cells in a temporary copy. The existing placement verifier finds all four expected terms in that copy. The cell verifier flags four mismatches. For the first mismatch, the term-sheet column contains 270 days and both named baseline documents say 365 days.

The final replay opens the separate v2.0 release workbook for the same contract. It checks the base period and extension inside two prose cells, plus four financial reporting deadlines. The unmodified term sheet and commitment letter disagree on two of those deadlines. The term sheet says 90 and 45 days, while the commitment letter says 120 and 60. The verifier shows both values and the term-sheet paragraph that gives the commitment letter priority. The workbook's duration values agree with the controlling document.

The verifier derives the values from the three original DOCX files. The test suite also swaps the two prose cells and exercises a separate synthetic renewal-notice comparison.

## Check a saved workbook

```sh
source-to-cell verify-workbook examples/compare-credit-agreement-to-commitment-letter/output/deviation-report.xlsx --docs demo/workbook-cells/documents
source-to-cell verify-workbook demo/workbook-cells/release-comparison.xlsx --docs demo/workbook-cells/documents --json
```

The command exits with 0 when every scoped check verifies, 1 when a source contradicts a cell, and 2 when evidence or scope is insufficient. On ordinary Irys task runs, generated XLSX files are checked immediately after writing. Review the summary in `status.json` and the evidence in `swarm/workbook_cell_trace.json`. A completed generation can contain a mismatched workbook.

## Check a workbook before handoff

Pass a versioned checklist to `audit-workbook` to verify required findings and summary totals. Add `--docs` to include the original source-to-cell checks. The optional HTML report opens offline and lists blocking findings first.

```sh
audit_dir=$(mktemp -d)
source-to-cell audit-workbook demo/workbook-cells/release-comparison.xlsx \
  --checklist demo/workbook-cells/checklists/banking-release.json \
  --docs demo/workbook-cells/documents --html "$audit_dir/banking.html"
```

The untouched release workbook reports 0 borrower-favorable deviations in `Summary Dashboard!D28`. The configured detail rows add to 3. Cell `E28` reports 64 conforming items and its detail rows add to 61. The report shows the cells that contribute to each total. A discrepancy establishes that the two views disagree and leaves the correct classification for review.

Check a finished XLSX against its companion DOCX by passing a checklist that selects specific issue rows and fields in both files.

```sh
example=examples/compare-credit-agreement-to-commitment-letter/output
source-to-cell audit-workbook "$example/deviation-report.xlsx" \
  --memo "$example/executive-summary.docx" \
  --checklist demo/workbook-cells/checklists/banking-memo.json \
  --html "$audit_dir/memo.html"
```

The selected revolver floor passages both say the draft has a 50-basis-point floor. The workbook's severity cell says Medium and the corresponding memo row says High. The margin and reinvestment checks serve as positive controls.

The command exits 0 when every configured check verifies, 1 for an omission, mismatch or unresolved check, and 2 for an input or usage error. Use `--json` for CI or other tooling. The checks are read-only and require no model API. To run the regression demo in GitHub Actions, copy the [workflow template](workbook-audit.workflow.yml) into `.github/workflows/` with a GitHub credential that can update workflows.

### Create a checklist

- Use `version: 1` and give each rule a unique `id`. The supported groups are `requirements`, `dashboard` and `memo`.
- A required finding names a worksheet, a row label under a named header, and the fields to check under their own headers. Heading and row label comparison ignores case, punctuation and spacing. A uniquely identifiable row can move without changing the result. Field types include literal text, basis points, USD amounts and leverage multiples. An explicit multiple can require an operator such as `<=`. A numeric qualifier can require a phrase immediately after the value. Literal wording checks use configured phrases, so model paraphrases may require a checklist update.
- A dashboard rule names a target cell, an explicit one-column detail range, and the expected header. The range must cover every row between the header and total. An optional label pins the total row. Formulas, missing cells and unclear scopes require review.
- A memo rule pins the workbook and memo locations and verifies the selected issue labels before comparing the named fields. Supported fields include rates, amounts, durations, severity and explicit direction labels. Adding rows to the memo or moving a selected workbook memo row may require updating these locators. The report covers the selected passages and fields.

### Compare release checks across runs

Save an audit JSON report, then pass it as the baseline for the next run. Use the same checklist ids to track each finding.

Comparison also checks the saved checklist fingerprints. If the rules changed, terminal and HTML reports warn that resolved findings may reflect changed rules. JSON exposes `checklist_changed` as true, false, or null when either report lacks a usable checklist fingerprint. A matching check id alone does not establish that its rules stayed the same.

With `--baseline`, the plain terminal output includes change counts and the affected check ids, including removed checks. Newly added checks appear in an added-checks list even when they pass. A newly added failing check also appears among new blockers. JSON and HTML include the same scope additions. Use `--json` for structured output or `--html` for the offline review page.

```sh
source-to-cell audit-workbook demo/workbook-cells/release-comparison.xlsx \
  --checklist demo/workbook-cells/checklists/banking-release.json --json > /tmp/release-baseline.json
source-to-cell audit-workbook demo/workbook-cells/release-comparison.xlsx \
  --checklist demo/workbook-cells/checklists/banking-release.json \
  --baseline /tmp/release-baseline.json --html /tmp/release-comparison.html --json
```

The published workbook exits 1 because it contains blocking totals. Identical reruns show no new or resolved blockers. After editing the workbook, the comparison lists new, resolved and changed blockers. Removed checks remain visible for scope review. Every current check still contributes to the release decision. Renamed ids appear as removed and added checks. Automatically numbered source checks require a stable source-check order.

### Run the regression demo

```sh
python -m scripts.demo_workbook_audit
```

The demo checks the published artifacts and makes temporary copies with a deleted banking finding, swapped banking margin roles, and a lease letter-of-credit amount copied from the wrong column. The current duration checker still passes its eight checks after the deletion. The upstream placement check still finds both margin terms after the swap. The new checks catch each error and pass the harmless row moves. For the lease control, the checklist uses three amounts and rates reviewed against landlord draft paragraphs 186, 206, 226, 553, 563 and 733. These are scoped cases across two deals. The demo measures detection of those cases.

## Review and repair the published lease

Run these commands from the repository root in the installed environment. The published lease matrix cites §31.4 for Force Majeure & Rent Abatement in B16. In the landlord draft, §31.4 is Severability. Paragraph 443 names §26.1 Force Majeure and paragraph 446 supplies the rent-abatement language.

```sh
lease=demo/workbook-cells/lease
book="$lease/negotiation-priority-matrix.xlsx"
cell='Key Economic Variance Analysis!B16'
review_lease() {
  source-to-cell review-workbook "$1" "$book" --docs "$lease/documents" --cell "$cell" \
    --reference landlord-second-draft-lease.docx "${@:2}"
}
```

In Bash or Zsh, preview the proposed edit, save a review receipt and apply the preview to a fresh output path. The apply result lists the changed cell and its verification evidence.

```sh
review_dir=$(mktemp -d)
review_lease preview > "$review_dir/preview.json"
cat "$review_dir/preview.json"
token=$(python -c 'import json,sys; print(json.load(open(sys.argv[1]))["token"])' "$review_dir/preview.json")
review_lease approve --out "$review_dir/receipt.json"
review_lease apply --token "$token" --out "$review_dir/repaired.xlsx"
source-to-cell review-workbook changes "$review_dir/repaired.xlsx" --docs "$lease/documents" --receipt "$review_dir/receipt.json"
```

The last command exits 1 because the prior review now describes an edited cell. Pass a directory of receipts to check several cells together. An edit to a supporting passage or a precedence clause can also reopen a review.

### Inspect the writer and blackboard

`source-to-cell review-workbook trace WORKBOOK --docs DOCUMENTS --cell 'Sheet!A1' --lineage RUN/swarm/workbook_lineage.json` shows the source evidence, writer input line, saved value, and any blackboard IDs cited during synthesis. The lineage file is bound to the saved workbook by SHA-256. Missing or duplicate entry IDs are labeled. For an older run, use its final blackboard snapshot to inspect candidate matches by document and value.

```sh
example=examples/compare-credit-agreement-to-commitment-letter
source-to-cell review-workbook trace "$example/output/deviation-report.xlsx" --docs demo/workbook-cells/documents \
  --cell 'Deviation Register!E3' --snapshot "$example/swarm/blackboard_iter_12_final.json"
```

### Replay a finding offline

```sh
source-to-cell review-workbook replay demo/workbook-cells/cases/lease-citation.zip
source-to-cell review-workbook replay demo/workbook-cells/cases/swapped-column.zip
```

The first case preserves the published lease error. The second uses the deliberate banking column swap described above. Each ZIP contains the workbook, supported source files and the expected result for one cell. Replay exits 0 when it reproduces the finding, including its evidence, and 1 when the result differs. To capture the lease case yourself, run `review_lease capture --out "$review_dir/lease-case.zip"`.

## Current coverage

The verifier recognizes tables with a provision, term, metric or field header and at least two identifiable document columns. It resolves roles using source filenames, including the short form of a draft filename when unique. For combined source headers, it requires agreement across the named files or an explicit, uncontradicted precedence clause for the conflicting sources. The report preserves the competing values and the controlling clause. Conflicts with missing or ambiguous evidence require review.

It supports whole-number durations in days, business days, calendar days, weeks, months and years. It recognizes literal labeled fields in DOCX, Markdown and text sources, plus selected asset-sale reinvestment and financial reporting clauses. Word receipts identify a body paragraph or table row. Text receipts identify a line.

Counts apply to recognized durations. The tool reports additional rows seen in recognized tables. Tables it cannot identify, omitted provisions, formula evaluation, monetary terms, percentages, and deadline conditions beyond the duration are outside the present coverage. Precedence handling covers direct clauses in the supported wording. The two published workbooks use the same underlying transaction. The deliberate swaps measure detection of that failure mode. Its frequency in real work remains unknown.

## Fixture provenance

- [Original Irys example at the development baseline](https://github.com/dl1683/irys-stateful-swarms/tree/df4904836f9132288ecc110192798d59ab00f943/examples/compare-credit-agreement-to-commitment-letter)
- [Irys v2.0 release](https://github.com/dl1683/irys-stateful-swarms/releases/tag/v2.0). The local release fixture is the unmodified `banking-finance/compare-credit-agreement-to-commitment-letter/output/deviation-report.xlsx` member of `banking-finance.zip`.
- [Original Harvey LAB source documents](https://github.com/harveyai/harvey-labs/tree/e92ecd4f7ad9bca5af1dd3ee84880938e0184df9/tasks/banking-finance/compare-credit-agreement-to-commitment-letter/documents). The three Word files are distributed under the [included MIT license](documents/LICENSE).

- The lease matrix comes from the real-estate archive in the [Irys v2.0 release](https://github.com/dl1683/irys-stateful-swarms/releases/tag/v2.0). The landlord draft comes from [Harvey LAB](https://github.com/harveyai/harvey-labs/tree/e92ecd4f7ad9bca5af1dd3ee84880938e0184df9/tasks/real-estate) and includes its [MIT license](lease/documents/LICENSE).
