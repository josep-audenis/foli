---
"@folijs/core": minor
"@folijs/docx": minor
"@folijs/react": minor
---

Table Design as Word's (36.2, ADR-0019, schema 13): Word's 105 table styles built in
(`setTableStyle("Grid Table 4 Accent 1")` adds it made for the document's theme;
`tableStyleGallery()` lists them), Table Style Options (`setTableStyleOptions`,
`tableStyleOptions`; a new table gets Word's), borders' `themeTint`/`themeShade` and shading's
`themeFillTint`/`themeFillShade` in the model (read and written by `@folijs/docx`), a new table
style exported with its conditional formats. React: Table Design's Table Styles gallery
(`toolbarItems.tableStyleGallery`, each style drawn on a sample) and the six Table Style Options
(`styleHeaderRow`, `totalRow`, `bandedRows`, `firstColumn`, `lastColumn`, `bandedColumns`);
Repeat Header Rows moved to Table Layout ▸ Data. New messages: `Table Style Options`, `Header
Row`, `Total Row`, `Banded Rows`, `First Column`, `Last Column`, `Banded Columns`, `Repeat Header
Rows`, `Data`.
Reworded: `Header row` (the ribbon's Repeat as header row button) is now `Repeat Header Rows`.
`@folijs/docx` takes a document saved before schema 13 with the theme tints its elements kept,
so it is written as it was read.
