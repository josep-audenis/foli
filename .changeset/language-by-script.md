---
"@folijs/core": minor
"@folijs/view": minor
---

The language at the caret by script (42.8): `languageAt` reads the language of the script of the
character at the caret (or of the selection's first letter), `w:eastAsia` for East Asian text,
`w:bidi` for complex script, else `w:val`, as Word's status bar and Language dialog show it. The
view's `lang` on a run wholly East Asian or complex script is that script's language.
