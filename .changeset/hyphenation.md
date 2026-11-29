---
"@folijs/core": minor
"@folijs/docx": minor
"@folijs/view": minor
"@folijs/react": minor
---

Layout ▸ Hyphenation (38.4): None or Automatic for the document. Core: `autoHyphenation(state)`
and `setAutoHyphenation(on)`, the document's `settings.autoHyphenation` (schema 15; kept out of
undo). `@folijs/docx` reads and writes `w:autoHyphenation`. View: the host and
`renderDocument`'s blocks get CSS `hyphens: auto` (in each paragraph's `lang`), and the pages
are measured again with it. React: the ribbon's Layout ▸ Page Setup ▸ Hyphenation menu
(`toolbarItems.hyphenation`). New message in `toolbarMessages`: "Hyphenation".
