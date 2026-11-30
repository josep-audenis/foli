---
"@folijs/agent": minor
"@folijs/mcp": minor
"@folijs/core": minor
"@folijs/docx": minor
"@folijs/view": patch
---

`insert` takes page numbers, date fields, tables of contents, captions, tables of figures,
cross-references, column breaks, blank pages, text boxes, shapes and equations (their linear
form), each a tracked insertion Word rejects; bookmarks, content controls and cover pages, and
`fill_control`'s `addItem` and `properties`, untracked with `--untracked`. Core reads an
equation's linear form with no DOM (`unicodeMathToOmml`, `LinearFormError`, re-exported by the
view) and inserts an equation while tracking; `@folijs/docx` writes a tracked equation as Word
does (its runs and structures marked) and reads Word's back as one change; the view shows a tracked
equation as a change, and editing an equation while tracking is recorded.
