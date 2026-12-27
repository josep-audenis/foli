---
"@folijs/core": minor
"@folijs/view": minor
"@folijs/react": minor
"@folijs/docx": minor
"@folijs/agent": minor
"@folijs/mcp": minor
---

Styles made, changed, renamed and deleted (Phase 50, ADR-0026).

**In the editor.** Home ▸ Styles opens a Styles pane (Ctrl+Alt+Shift+S): recommended styles, those in use or all, each with a menu: update it to match the selection, modify, in the gallery or not, delete. New Style and Modify Style set the name, base, next style and the formatting through the Font, Paragraph, Tabs, Borders and Language dialogs, with a preview. Shift+F1 shows what comes from a style and what is direct where the selection is, each cleared by itself. A change is one undo step, untracked as in Word. `FoliEditor` includes the panes; in a layout of your own, render `<FoliStyles>` beside the pages. In the six locales.

**Changed: the Styles gallery shows the document's Quick Styles only**, as Word's does (paragraphs' and text's). It showed every paragraph style; the others are in the Styles pane.

**Core.**

- `documentStyles`, `usedStyles`, `styleDefinition`, `styleProblem`, `createStyle`, `changeStyle`, `deleteStyle`; `styleFromSelection`, `updateStyleToSelection`; `applyStyle`, `setCharacterStyle`, `characterStyleAt`; `formattingAt`, `clearFormattingOf`; the switches `toggleStylesPane` and `toggleFormattingPane`, and `openStyleDialog`.
- Schema 19: a style's `quick`, written only once someone changes whether the gallery shows it. Other documents keep their version; a style made here is in the gallery without it, and so is one of your own given in a document's JSON.
- Two people changing one style at once: each one's changes stay, by kind of formatting and by tab stop. Undo takes back one's own change after others changed the same style (it did nothing). Two people can no longer base two styles on each other.

**View.** A change of the styles alone is drawn at once (the page kept the old look until the next edit), and lays out only the blocks that use the style. `paragraphPreview` draws a sample in a state's formatting.

**Docx.** A style made in Foli is written as a custom one (`w:customStyle`), Word's own with Word's priority.

**Agent and MCP.** `edit_style` makes, changes, renames and deletes styles, only where untracked edits are allowed (`--untracked`). `list_styles` with `details` says each one's base, use and look; `format_text` takes a character `style`.
