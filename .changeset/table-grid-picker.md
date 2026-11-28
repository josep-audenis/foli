---
"@folijs/core": patch
"@folijs/react": minor
"@folijs/agent": patch
---

Insert ▸ Table: Word's grid picker (ten columns by eight rows of squares, those up to the
pointer or the focus lit, the size shown above them) before Insert table… in the Table menu; a
press inserts that table, one undo step. New messages: `Insert Table`, `{columns}x{rows} Table`.
Core's `insertPageBreak` and `insertColumnBreak` no longer apply in a table's cell, where Foli's
model holds none (the document then failed `parseDocument`); the toolbar's Page break is disabled
there, and the agent's `insert` of a page break in a cell is refused with where one goes.
