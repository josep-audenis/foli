---
"@folijs/core": minor
"@folijs/view": minor
"@folijs/react": minor
---

Cell borders as Word's (36.5): core's `setCellBorders(preset, pen?)`, `cellsHaveBorder`,
`setCellBorder` (the Border Painter's), `DEFAULT_PEN`, `setTextDirection`/`textDirectionAt`, and
`setTableProperties`' `tableMargins`, `cellSpacing`, `autoResize` (Word's Table Options). The view
draws a cell's diagonal borders and paints edges with the Border Painter
(`storyView.paintBorders`). React: Table Design ▸ Borders (Line Style, Line Weight, Pen Color,
the Borders menu, Border Painter) and Table Layout ▸ Alignment (Text Direction, Cell Margins: the
Table Options dialog). New messages: those names and the menu's entries.
