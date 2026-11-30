---
"@folijs/agent": minor
---

Table Design and Layout (43.5): `session.setTableProperties(handle, format, { row?, column? })` sets a table's width, alignment, indent, cell spacing, default cell margins, AutoFit's resize and Table Style Options, its rows' height and breaking and its cells' width, vertical alignment, margins, wrapping and text direction; `session.setCellBorders` draws cells' borders; both tracked as Word tracks them (`w:tblPrChange`, `w:trPrChange`, `w:tcPrChange`). `insertColumns`, `deleteColumns`, `mergeCells`, `splitCell`, `setColumnWidth`, `distributeColumns` and `autoFitTable`, which Word cannot track, are refused unless the session is `untracked`, then made and listed in `Changed.untracked`. The `edit_table` tool's `properties`, `borders`, `insert_columns`, `delete_columns`, `merge_cells`, `split_cell`, `column_width`, `distribute_columns` and `autofit` actions, and code mode's methods.
