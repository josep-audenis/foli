---
"@folijs/core": minor
---

Compare (42.13), Word's Review ▸ Compare: `compareDocuments(original, revised, { author, date? })`
returns the revised document with how its body differs from the original's as tracked changes
(word-level insertions and deletions, paragraphs and table rows inserted or deleted, run and
paragraph formatting changes), compared as if both documents' own changes were accepted.
Accepting them all gives the revised body; rejecting them all gives the original's text,
paragraphs and tables (not its section breaks, paragraph mark formatting, or the bookmarks,
comment anchors and controls' ends of its deleted text). The work is bounded on huge or wholly
different documents.

Rejecting all changes no longer leaves an empty paragraph where two or more paragraphs were
inserted at the end of the document or a cell, and accepting them removes an empty paragraph
whose mark is deleted between tables that go whole.
