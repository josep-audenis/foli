---
"@folijs/core": minor
"@folijs/view": minor
"@folijs/react": minor
---

Table Layout ▸ AutoFit ▸ AutoFit Contents fits the columns in Foli too (42.11), as Word does:
each column as wide as its text unwrapped, narrowed toward its widest word when the table would
not fit the text width, cell margins included. The view's new `storyView.fitColumns(tablePos)`
measures them (the browsers' automatic table layout on a copy of the drawn table), and
`autoFitTable("contents", widths)` sets the grid to them in one undo step; the cells keep no
width of their own, as Word writes them. Without a view, or for a nested table, the grid stays.
