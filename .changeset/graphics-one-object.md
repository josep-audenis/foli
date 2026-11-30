---
"@folijs/core": minor
"@folijs/view": minor
"@folijs/react": minor
"@folijs/docx": minor
---

Charts and SmartArt are one object (40.4, ADR-0022): selected by a click, resized freely by their
handle (Shift keeps the ratio, as for a shape) or by the new contextual Format tab (Arrange: Position, Wrap Text, Bring Forward, Send Backward,
Align; Size), moved with the arrow keys, wrapped, deleted and captioned as a picture; their data
and text are not edited. A chart or SmartArt graphic copied and pasted in its document is a second
one: export gives it copies of the parts it owns (Word opens no two drawings of one chart part),
checked with Word 16. Pasted from another document, from a header, footer, note or text box, or
into one, it is left out (its parts are not there), and so it is from the copy a header unlinked
from the previous section gets. The clipboard carries Foli's JSON for them (Firefox pastes
HTML only). New message: "Format" (the tab), in all six languages.
