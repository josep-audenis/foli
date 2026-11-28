---
"@folijs/core": minor
"@folijs/view": minor
"@folijs/react": minor
---

Print preview (Word's Print pane): `FoliPrintPreview` shows the pages as they print, one at a
time, scaled to the pane (fields updated on a copy, tracked changes as the editor shows them),
beside Print and the page setup they print with; the printer, pages and copies are the
browser's dialog's. `StoryView.print()` (the view's `print()`: fields updated in one undo step,
then the browser's dialog) is what Print calls by default. New messages:
`printPreviewMessages`.
