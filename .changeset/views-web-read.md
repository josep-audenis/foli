---
"@folijs/core": minor
"@folijs/view": minor
"@folijs/react": minor
---

Word's Web Layout and Read Mode. Core: `viewLayout` and `setViewLayout` (`"print"`, `"web"`,
`"read"`), the editor's setting as the ruler's switch is (nothing to undo). View: the `layout`
option, set when the view is made: Web Layout draws the body in one flow as wide as the view
(no pages, headers, footers or notes); Read Mode is read-only, in columns as high as
`--foli-read-height`, turned a screen at a time by the arrows, Page Up, Page Down and Space;
`view.layout`. React: `FoliCanvas` follows the editor's layout (or its `layout` prop), making
another view on the same editor: the document, undo, the caret and the focus go on.
