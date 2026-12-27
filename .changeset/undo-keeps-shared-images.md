---
"@folijs/core": patch
"@folijs/collab": patch
---

Fixed, when two people edit together: undoing a paste or an inserted picture no longer takes the image away from someone else's picture that uses it too (the same copy pasted by both, or the picture copied inside the document, a header or a note). Before, theirs became a box without its image and the `.docx` export refused the document. It also holds when both happen at once, and an undo or redo that brings a picture back brings its image if it was gone.

Also fixed:

- A picture copied, then taken away by undo, brings its image when it is pasted again in the same document.
- In a shared document a new picture never gets the resource key of one that was undone: someone else could give the first image back under it, and one of the two was lost. The number in `foli-picture-N` is random there; in a document of one editor nothing changes.
