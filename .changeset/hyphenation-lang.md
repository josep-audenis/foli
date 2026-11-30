---
"@folijs/core": minor
"@folijs/view": minor
"@folijs/pdf": minor
---

Hyphenation and language everywhere (42.7). `renderDocument` hyphenates headers, footers and
notes as the body when the document's Automatic hyphenation is on (Don't hyphenate stays), and
takes `lang`: the language of text the document gives none, written on its container unless it
has one (the document's default language first). `exportPdf` takes `lang` too, else the page's
`navigator.language`, so text with no language is hyphenated there as in the editor. HTML export
writes `lang`: the document's on `<html>`, a paragraph's or run's own where it differs (a run
wholly East Asian or complex script its script's).
