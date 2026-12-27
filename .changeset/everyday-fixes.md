---
"@folijs/core": minor
"@folijs/view": minor
"@folijs/react": minor
"@folijs/pdf": patch
---

Everyday fixes (Phase 48):

- **Tables pasted from a web page, a spreadsheet, a mail or Word arrive as tables**: spans, column widths, header rows, borders, shading and vertical alignment read from the HTML. A plain box around a single cell, as pages and mails use for layout, is pasted as its content.
- **Pictures pasted with text arrive.** `data:` images are kept, and pasted from Word, its pictures are read from the RTF beside the HTML. For a picture on another site the app decides: `webImage(url)` (`EditorView`, `FoliCanvas`, `FoliEditor`) returns where it is (a `data:` URL, or an address of the app's own), or `null` for none; then, and without `webImage`, nothing is fetched and the picture is a gray box with its description.
- **Aptos, Word's default font, is drawn in Roboto where it is not installed**, scaled to Aptos's widths, with Word's line height whatever font draws it, so pages end where Word's do. `loadSubstituteFonts` loads the free fonts an app serves, only those the document needs; `substituteFontFaces` gives their `@font-face` rules, and `shownFont` the font a name is shown in. The toolbar's font box says it: "Aptos (Roboto)".
- **`countWords` counts a paragraph once and keeps it until it changes.** The status bar's word count, and a selection's, took 9 of a key's 16 ms on a 61-page document; now under 0.3 ms.
- Fixed: a page wider than its window starts at the left edge, where it can be scrolled to, also with View ▸ Multiple Pages and in the print preview. The toolbar's hidden More button no longer makes the page wider than the window, and the status bar wraps in a narrow one.
- Fixed: `renderDocument` and `exportPdf` end a table row's last line at its paragraph's foot, as the editor does. A row at a page's end could be on one page in the editor and split in the PDF.
