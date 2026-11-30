---
"@folijs/core": patch
---

A table inserted in a document without Word's Normal Table style (as `createDocument()`'s) has
Word's cell margins, 0.19 cm left and right, in Foli and in Word (42.17): adding a gallery table
style such as Table Grid also adds Word's Normal Table and bases the style on it, in the same
undo step. Table Properties' Cell Margins show the margins the table is drawn with (none is 0),
no longer 0.19 cm for a table drawn without any.
