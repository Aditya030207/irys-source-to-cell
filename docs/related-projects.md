# Related projects and release report receipts

GitHub searches covered Irys hackathon keywords, Prove and Build, spreadsheet auditing, workbook provenance, and forks of the organizer's Stateful Swarms repository. Keyword searches returned no confirmed participant entries. Forks alone do not establish hackathon participation.

| Project | Relevant finding | Decision for Source to Cell |
| --- | --- | --- |
| [Irys Stateful Swarms](https://github.com/dl1683/irys-stateful-swarms) | Organizer-provided document analysis engine and the base of this project. | Keep source-to-cell verification focused on checking its saved outputs. |
| [Stateful Codex](https://github.com/dl1683/stateful-codex) | Persistent project memory with inspectable evidence and explicit uncertainty. Its README describes unresolved integration checks. | Evidence continuity is relevant. Integrating the whole coding environment would add considerable scope. |
| [Spreadsheet Auditor](https://github.com/petehottelet/spreadsheet-auditor) | Existing structural spreadsheet audits, portable HTML and JSON reports, CI support, and finding fingerprints. | Generic spreadsheet auditing already exists. Strengthen the connection between our report and its inputs while retaining source-document comparisons. |
| [xlsx-provenance](https://github.com/jtannahill/xlsx-provenance) | Examines workbook authoring fingerprints. | Authorship signals do not establish whether financial claims match their sources. Keep the current evidence checks. |

The other organizer repositories describe hierarchical embeddings, latent-space corpus reasoning, and broader AI experiments. Those descriptions do not establish a tested benefit to this workbook verifier, so they have not been integrated.

## Implemented addition

Release JSON and offline HTML reports now include SHA-256 input fingerprints for the workbook, optional memo, and normalized checklist. A reviewer can compare these values with a later run to identify a changed artifact or changed rules. Checklist object key order does not change its fingerprint.

The HTML presents this information in a collapsed disclosure to keep findings prominent. Source documents are outside this receipt. Hashes identify inputs and do not certify correctness. There is no automatic comparison with a previous report yet.

The implementation uses the Python standard library and copies no code from the referenced projects. Existing source-to-cell review receipts remain available for individual citation workflows.
