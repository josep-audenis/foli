---
"@folijs/core": minor
"@folijs/docx": minor
---

The Outline view's Move Up and Move Down while tracking record a move, as Word does (42.9):
the text and paragraph marks at both ends carry one move name (a paragraph mark's
`revision.insertion.move` / `revision.deletion.move`), accepting or rejecting either end
resolves the whole move, and @folijs/docx writes it as `w:moveFrom`/`w:moveTo` with their
`w:moveFromRangeStart`/`End` and `w:moveToRangeStart`/`End`, reading a moved paragraph mark back
under its move.
