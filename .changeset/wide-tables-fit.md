---
"@folijs/core": minor
"@folijs/view": minor
"@folijs/pdf": minor
"@folijs/react": patch
---

Wide tables fit the page (Phase 47):

- An autofit table (Word's default) that would be drawn wider than its page's text is laid out as Word does it: its columns are narrowed by Word's rule, and long words and figures break at their cells' edges. This holds in the editor, `renderDocument`, print and `exportPdf`, and for tables in headers, footers, notes, text boxes and cells. The widths saved in the document are not changed. A table with fixed columns, with a preferred width of its own wider than the text, or whose cell margins alone are wider, still runs past the margin, as in Word.
- A fixed table whose own width is narrower than its columns is drawn at that width, its columns in their shares, as in Word.
- AutoFit Contents uses the same rule.
- AutoFit Window and Insert Table use the text width of the section a table of the body is in (its first column, where it has several), and AutoFit Window leaves room for the table's indent. They used the last section's whole text width.
- Dragging a column border of a fitted table starts from the widths drawn. `setColumnWidth` takes them as an optional fourth argument, and `RulerGeometry`'s `table` has `fitted`.
- `EditorView.wideTables()`, `DocumentPages.wideTables()` and the `wideTables` of `exportPdf`'s result name the body's tables drawn more than 12 points past their text: index, page, and how far in points (`WideTable`).
