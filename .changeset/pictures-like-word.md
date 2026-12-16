---
"@folijs/core": minor
"@folijs/view": minor
"@folijs/react": minor
"@folijs/pdf": patch
---

Pictures like Word (Phase 44):

- A selected picture, chart, SmartArt graphic or shape has eight resize handles. The dragged side moves and the opposite side stays. Ctrl (⌘ on Mac) resizes about the center. A corner keeps a picture's ratio, or any object's with Shift. A turned object resizes along its own axes. Core's new `resizeObject` sets the size and the box's corner in one undo step.
- Dragging a floating picture or graphic moves it, and the paragraph it is dropped on becomes its anchor, as in Word. `moveObject` takes a new `ObjectAnchor` argument for this.
- While a float is dragged or resized, Alignment Guides show the page's margins and center, the nearest paragraph's edges and the other floats' edges. The object snaps to them within a few pixels. Alt drags without snapping. To turn them off, uncheck Align ▸ Use Alignment Guides (`toggleAlignmentGuides`, `alignmentGuidesShown`; an editor option, not saved in the file).
- Dragging an in-line picture or graphic moves it into the text, with a caret where it will drop. Ctrl (Alt on Mac) copies it. While tracking changes, the move is recorded as Word records one (`moveInlineObject`).
- Every gesture works with touch as with a mouse, is one undo step, and is cancelled by Escape. While tracking changes, a floating object is not moved or resized.
- A picture whose image cannot be shown is drawn as Word's broken picture, in the editor and in `exportPdf`: its box, an icon and "This image cannot be displayed" in seven languages (English, Catalan, German, Spanish, French, Italian, Portuguese), named by its alt text. This covers a picture with no resource, an address that fails, and a format the browser cannot draw. The console warns once per image. The getting-started guide explains how to pass a Word file's images to the editor.
