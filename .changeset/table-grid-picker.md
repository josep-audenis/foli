---
"@folijs/core": patch
"@folijs/react": minor
---

Insert ▸ Table: Word's grid picker (ten columns by eight rows of squares, those up to the
pointer or the focus lit, the size shown above them) before Insert table… in the Table menu; a
press inserts that table, one undo step. New message: `{columns}x{rows} Table`. Core's
`insertPageBreak` and `insertColumnBreak` no longer apply in a table's cell (the document then
failed `parseDocument`).
