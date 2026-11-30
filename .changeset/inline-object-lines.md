---
"@folijs/view": patch
---

A line holding an inline picture, chart or SmartArt graphic is as tall as Word's (42.14), in the
editing view and in `renderDocument`, print and `exportPdf`: a line with no text beside the
object (only spaces, or the object wrapped to a line of its own) ends at its foot, plus Multiple
spacing's extra; beside text the line has the text's descent and all of Multiple's extra; At
least no longer adds leading below it; Exactly keeps the line's height and cuts the object off; a
drawing's effect extent (a chart's 1 pt below it) is its room. `renderDocument`'s pages count a
picture or graphic as part of its line and no longer read a SmartArt graphic's words as lines:
the corpus's charts document now has Word's pages.
