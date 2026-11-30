---
"@folijs/agent": minor
"@folijs/mcp": minor
"@folijs/core": patch
---

`format_text` and `format_paragraph` take the Font and Paragraph dialogs' options, each a tracked
formatting change (Word's `w:rPrChange`, `w:pPrChange`): underline styles, `script`,
`doubleStrike`, `caps`, `smallCaps`, `hidden`, `spacing`, `position`, `language`, `noProof`,
`case` (a tracked deletion and insertion) and `clear`; `indentLeft`, `indentRight`, `firstLine`,
`lineSpacing` exactly and at least, `keepWithNext`, `keepLines`, `widowControl`,
`pageBreakBefore`, `contextualSpacing`, `suppressLineNumbers`, `noHyphenation`, `outlineLevel`,
`tabs`, `borders` and `shading`. `read` with `formatting` shows them.
