---
"@folijs/react": patch
---

Ribbon layout fixes: large buttons and dialog launchers keep their size when a page restyles
`.foli-toolbar-button` under its own scope class (they were squashed to the page's button height,
their labels running into the group captions); every group as tall as the row, so all captions sit
on one line and the ribbon is the same height on every tab; the Shapes button is a large button;
Table Design's Line Style, Line Weight and Pen Color boxes are toolbar selects with a gap between them.
