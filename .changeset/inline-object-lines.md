---
"@folijs/view": patch
---

A line holding an inline picture, chart or SmartArt graphic is as tall as Word's (42.14), in the
editing view and in `renderDocument`, print and `exportPdf`: with only spaces beside the object
the line ends at its foot, plus Multiple spacing's extra; At least spacing no longer adds the
leading below it; Exactly keeps the line's height and cuts the object off; a drawing's effect
extent (a chart's 1 pt below it) is its room. `renderDocument`'s pages count a picture or graphic
as part of its line and no longer read a SmartArt graphic's words as lines: the corpus's charts
document now has Word's pages.
