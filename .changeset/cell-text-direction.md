---
"@folijs/view": patch
---

A table cell's text direction (`w:textDirection`, Table Layout ▸ Text Direction) is drawn:
top to bottom (`tbRl`) and bottom to top (`btLr`), in the editing view, `renderDocument`, print
and `exportPdf`; the row grows to the text's length, as Word's does.
