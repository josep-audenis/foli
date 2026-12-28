---
"@folijs/view": patch
---

Fixed: an arrow key was now and then lost in Safari. When the editor told its view of something that changed neither the document nor the selection (a notice, a transaction of metadata alone) in the moment between the browser moving the caret and its `selectionchange`, the view put the caret back where it was.
