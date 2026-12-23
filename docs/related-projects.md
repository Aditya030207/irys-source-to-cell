# Related projects and release report receipts

GitHub searches covered Irys hackathon keywords, Prove and Build, spreadsheet auditing, workbook provenance, citation verification, and forks of the organizer's Stateful Swarms repository. The expanded pass inspected 18 unique repositories at different depths, including three source implementations. Forks alone do not establish hackathon participation. Blackboard Doctor and the ytamilboys-code repository explicitly describe hackathon participation in their READMEs. Submission acceptance has not been verified.

| Project | Relevant finding | Decision for Source to Cell |
| --- | --- | --- |
| [Irys Stateful Swarms](https://github.com/dl1683/irys-stateful-swarms) | Organizer-provided document analysis engine and the base of this project. | Keep source-to-cell verification focused on checking its saved outputs. |
| [Stateful Codex](https://github.com/dl1683/stateful-codex) | Persistent project memory with inspectable evidence and explicit uncertainty. Its README describes unresolved integration checks. | Evidence continuity is relevant. Integrating the whole coding environment would add considerable scope. |
| [Spreadsheet Auditor](https://github.com/petehottelet/spreadsheet-auditor) | Existing structural spreadsheet audits, portable HTML and JSON reports, CI support, and finding fingerprints. | Generic spreadsheet auditing already exists. Strengthen the connection between our report and its inputs while retaining source-document comparisons. |
| [xlsx-provenance](https://github.com/jtannahill/xlsx-provenance) | Examines workbook authoring fingerprints. | Authorship signals do not establish whether financial claims match their sources. Keep the current evidence checks. |
| [ClauseGuard Swarm](https://github.com/proxyphreak/clauseguard-swarm) | README describes a contract-risk application, iterative blackboard graph playback, provenance and redline generation. | A graph alone would add little differentiation. Keep the saved-workbook release workflow clear. |
| [Blackboard Doctor](https://github.com/noodlestack/irys-blackboard-doctor) | README and `irys_doctor/analyzer.py` inspected. Code counts cross-references, numeric patterns, truncation risks and signal statistics. | Sign preservation and blackboard health checks already have direct overlap. Avoid presenting those as unique. |
| [Blackboard Guard](https://github.com/LikhithReddy8/blackboard-guard) | README and `src/gates/grounding.ts` inspected. Grounding resolves document names and maps normalized text offsets. README describes arithmetic, taint propagation and convergence checks. | Strong conceptual overlap with deterministic verification. Its published benchmark scores have not been independently reproduced. Our relevant focus remains the saved workbook, selected memo comparisons and release checklist. |
| [State snapshot framework](https://github.com/ytamilboys-code/irys-stateful-swarms) | README describes chained shared state and an SSE dashboard for Challenge 02. | Hashing already exists elsewhere. Input fingerprints are a practical feature rather than a novelty claim. |
| [eroots-swarm](https://github.com/leeraiyan/eroots-swarm) | README describes an energy-domain adaptation of the Irys coordination loop. | Different application domain. No demonstrated benefit to workbook verification. |
| [xlsx-audit](https://github.com/YusufBeratZengin/xlsx-audit) | README documents broken references, missing formula inputs, hidden sheets and SARIF. | Structural spreadsheet linting is established. Our existing missing-row controls should remain explicit and reproducible. |
| [Excel Formula Auditor](https://github.com/chasebuilds/excel-formula-auditor) | README documents browser-local scanning and seeded formula-risk evaluations. | Browser demos are useful, but implementing a second execution environment would require additional validation. |
| [RAG Citation Span Verifier](https://github.com/Govind-Singh999/RAG-Citation-Span-Verifier) | `main.py` and repository tree inspected. Code compares exact Unicode spans, validates source existence and rejects malformed inputs. | Exact quote occurrence is a useful narrow guarantee. It does not prove a financial cell uses the correct contractual role. |
| [OneRAG](https://github.com/notadev-iamaura/OneRAG) | English README and repository tree inspected. Documents configuration comparisons, citation tracing, abstentions and newly failing cases. | Adopt the review principle of comparing runs. Keep release findings and removed checks visible. |
| [touchneedle](https://github.com/nicoleman0/touchneedle) | README and tree inspected. Separates bibliographic identity checks from claim-support review. | Preserve explicit uncertainty when literal evidence cannot establish the claim. |
| [Citation Hallucination Detection](https://github.com/Vikranth3140/Citation-Hallucination-Detection) | README and tree inspected. Describes database lookup, fuzzy retrieval and optional model verification. | Academic metadata validation addresses a different source identity problem. No new external service is needed for our offline release checks. |

The three remaining organizer repositories received description checks only: [moonshot-fractal-embeddings](https://github.com/dl1683/moonshot-fractal-embeddings), [Latent-Space-Reasoning](https://github.com/dl1683/Latent-Space-Reasoning), and [ai-moonshots](https://github.com/dl1683/ai-moonshots). Those descriptions do not establish a tested benefit to this workbook verifier, so they have not been integrated. One additional biomedical audit repository appeared in search but its README was unavailable. It is excluded from the 18 inspected repositories. Initial comparisons of two other forks returned 404 and are excluded as well.

## Implemented addition

Release JSON and offline HTML reports now include SHA-256 input fingerprints for the workbook, optional memo, and normalized checklist. A reviewer can compare these values with a later run to identify a changed artifact or changed rules. Checklist object key order does not change its fingerprint.

The HTML presents this information in a collapsed disclosure to keep findings prominent. Source documents are outside this receipt. Hashes identify inputs and do not certify correctness.

The expanded research led to a second addition. Pass `--baseline prior-audit.json` to compare current findings against a saved JSON report. HTML and JSON show new, resolved and changed blockers, plus removed checks. A check is resolved only when the matching category and id verifies in the current run. Deleted rules remain visible as removed checks. Every current finding still contributes to the release decision.

Comparison relies on stable category and id pairs. Renaming a rule appears as a removal and an addition. The automatically numbered source findings require a stable source-check order. Input fingerprints remain available for manual artifact comparison. The comparison does not establish source-document equivalence or add validation outside configured rules.

## Competitive assessment

Deterministic gates, provenance, dashboards and hashes already exist in related projects. The stronger case for Source to Cell is its combination of source-to-cell role checks, workbook and memo comparisons, release controls, reviewable citation repair, and reproducible failures on published Irys artifacts. No repository review establishes that this project will win. Competitor runtime claims and benchmarks have not been reproduced in this research pass.

The implementation uses the Python standard library and copies no code from the referenced projects. Existing source-to-cell review receipts remain available for individual citation workflows.
