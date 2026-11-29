---
"@folijs/core": minor
"@folijs/docx": minor
"@folijs/view": minor
---

A document's languages (schema 15, ADR-0021). Core: run marks `lang` (`value`, `eastAsia`,
`bidi`: Word's `w:lang` for Latin, East Asian and complex-script text) and `noProof` (do not
check spelling or grammar) in runs, paragraph marks, styles, levels and the defaults;
`RunFormat.lang` and `RunFormat.noProof` resolved from the defaults, the styles and the run. A
document that says schema 14 or less holding them is refused; one saved before has the
`w:lang` and `w:noProof` its kept XML says adopted, so export writes them as they were and
never twice. Ctrl+Space (`clearFormatting()`) now takes `noProof` off and keeps the language;
Clear All Formatting takes both off, as Word 16. `@folijs/docx` reads and writes `w:lang` and
`w:noProof`; Word's files now import as schema 15. View: each run and paragraph carries `lang`
(its Latin language, a BCP 47 tag; a paragraph its style's), and text not to be checked
`spellcheck="false"`, so screen readers read each part in its language and browsers that pick a
dictionary by `lang` check it in that one.
