---
"@folijs/view": patch
---

Fixed: an arrow key was now and then lost in Safari. When the editor told its view of something else (a notice, a change of neither the text nor the selection) in the moment between the browser moving the caret and its `selectionchange`, the view put the caret back where it was.
