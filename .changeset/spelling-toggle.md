---
"@folijs/core": minor
"@folijs/docx": minor
"@folijs/view": minor
"@folijs/react": minor
---

Review ▸ Spelling (38.3): spelling marks on or off for the document. Core: `spellingShown(state)`
and `setSpellingShown(shown)`, the document's `settings.hideSpellingErrors` (schema 15; a step
other editors receive, kept out of undo). `@folijs/docx` reads and writes
`w:hideSpellingErrors`. View: the host's `spellcheck` is `false` while the document hides them,
its own otherwise. React: the ribbon's Review ▸ Proofing ▸ Spelling toggle
(`toolbarItems.spelling`). New message in `toolbarMessages`: "Check spelling as you type".
