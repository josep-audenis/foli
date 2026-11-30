---
"@folijs/core": minor
---

Compare (42.13), Word's Review ▸ Compare: `compareDocuments(original, revised, { author, date? })`
returns the revised document with how its body differs from the original's as tracked changes
(word-level insertions and deletions, paragraphs and table rows inserted or deleted, run and
paragraph formatting changes), compared as if both documents' own changes were accepted.
Accepting them all gives the revised body, rejecting them all the original's. The work is
bounded on huge or wholly different documents.
