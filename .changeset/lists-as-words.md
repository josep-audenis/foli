---
"@folijs/core": minor
"@folijs/view": minor
"@folijs/react": minor
"@folijs/docx": minor
"@folijs/agent": minor
"@folijs/mcp": minor
"@folijs/collab": minor
---

Lists as Word's (Phase 51, ADR-0027). No new schema version: earlier releases read these documents, alone and in a session.

- **Menus**: the ribbon's Bullets and Numbering have an arrow with Word's libraries, the looks the document uses, None, Change list level and Define new bullet… or Define new number format…. A Multilevel list button (`toolbarItems.multilevelList`) offers lists of nine levels, some on the headings (1, 1.1, 1.1.1; 1., 1.1, (a), (i)), and Define new multilevel list…: each level's number, place, start, restart, legal numbering, and the style it is linked to.
- **Numbers**: Restart at 1, Continue numbering, Set numbering value… and Adjust list indents…, in the right-click menu where they apply. A press on a number selects the numbers of its level, and text formatting then goes to them, until Escape or a move of the caret. A drag from a number selects text.
- **Core**: `setListLook`, `setMultilevelList`, `changeList`, `setListLevel`, `removeList`, `restartNumbering`, `continueNumbering`, `selectNumbers`; `listAt`, `documentLists`, `listValueAt`, `selectedNumbers`; `BULLET_LIBRARY`, `NUMBER_LIBRARY`, `MULTILEVEL_LIBRARY`. A new style made from a numbered item is named by its level, as Word writes it.
- **Drawn as in Word**: a level skipped on the way down counts as there (1.1.1, then 1.2), a list with starts at several levels counts them as Word does, and numbers set to the right or center of their place are drawn so. A list's change draws again only the paragraphs that show it.
- **Some existing documents show other numbers when opened**, those Word shows: with a level skipped on the way down, and with several lists on one definition where one has a start of its own at a level under the first (an item of that list at 1, then one under it of the other list: `1, 1.1` before, `1, 1.5` now, when that start is 5). The file itself is not changed.
- **Collaboration**: two people changing one level's number keep one side's whole, not a bullet of one in the other's font.
- **Export**: a picture bullet given another character is no longer written as the picture.
- **Agent**: `format_paragraph`'s `list` also takes `{ bullet: "–" }`, `{ number: "(a)" }` or `{ levels: ["1.", "1.1", "(a)"], styles: ["Heading 1", …] }`, and `numbering` restarts, continues or starts a list at a number. What changes a list or style that is there is refused unless the session makes untracked edits.
