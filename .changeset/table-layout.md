---
"@folijs/core": minor
"@folijs/view": minor
"@folijs/react": minor
"@folijs/agent": minor
"@folijs/mcp": minor
---

The rest of Word's Table Layout (Phase 53, ADR-0029). No new schema version or step: earlier releases stay in a shared session.

- **Sort** a table's rows, paragraphs or a list, by up to three keys, as text, numbers or dates in the document's language; a header row stays.
- **Formula**: `=SUM(ABOVE)` and Word's other functions, cell references and number formats, worked out in the text's language and again when fields are updated. A formula Foli does not follow keeps its result and is reported.
- **Convert Text to Table and Table to Text**, Split Table (Ctrl+Shift+Enter), Split Cells into rows and columns, Insert and Delete Cells with their shift.
- **Draw Table and Eraser**, a "+" between rows and columns under the mouse, a handle that selects or moves the table (Alt+Shift+Up and Down with the table selected), View Gridlines, Select, and boxes for the row's height and the column's width.
- **Two people in one table**: what someone types in a cell goes with it when somebody else sorts, splits, merges, converts or moves the table, and undo takes back one's own change only. A change that cannot be merged is left out whole, with what was typed in it and not sent yet. In a shared document, a sort or a conversion too large for one message is refused with a reason. Between a client of this release and one before it, what the earlier one's user had typed in the table and not sent yet is lost, as until now.
- For an agent, `edit_table` has `formula` (tracked), and `sort`, `text_to_table`, `to_text`, `split_table`, `insert_cell`, `delete_cell` and `split_cell` with `into`, for sessions that allow untracked edits.
