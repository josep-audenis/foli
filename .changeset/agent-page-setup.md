---
"@folijs/agent": minor
---

Page setup and untracked edits (43.3, ADR-0024): `session.pageSetup(handle | null, setup)` and the `page_setup` tool set a section's margins, orientation, size, columns, start, line numbers and page borders, or every section's, as one tracked `w:sectPrChange`, and remove a section break as a tracked deletion. The document's settings Word cannot track (mirrored margins, hyphenation, default tab stops, page color, watermark, properties) are refused unless the session is opened with `untracked: true`; then each is made with tracking off for its one transaction and listed in `Changed.untracked` and the answer. `toolsFor` takes `untracked`, and `edit_table`'s refusal of column edits names the option.
