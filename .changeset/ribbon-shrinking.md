---
"@folijs/react": minor
---

Word's group shrinking on the ribbon (39.6): with `overflow="menu"`, after the large buttons are
drawn small and before any group goes under More, a group becomes one button with its icon and
caption that opens the group under it (`.foli-toolbar-collapse`, `.foli-toolbar-collapsed-panel`),
from the row's end. The arrow keys, Escape, a press outside and KeyTips work as in the More panel.
Every tab of `wordRibbonTabs` now fits at 1280, 1440 and 1920 px, in English and in German (Table
Design used to put its last group under More at 1280 px).
