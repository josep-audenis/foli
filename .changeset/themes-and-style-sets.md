---
"@folijs/core": minor
"@folijs/view": minor
"@folijs/react": minor
"@folijs/docx": minor
"@folijs/pdf": minor
"@folijs/agent": minor
"@folijs/mcp": minor
"@folijs/collab": minor
---

Themes and style sets (Phase 55, ADR-0031): a document's colors and fonts change with one choice, its tables, shapes, charts and SmartArt with them, and Word shows the same after a save.

**In the editor.** The Design tab has Themes, Style Set, Colors, Fonts, Paragraph Spacing and, where the app takes it, Set as Default, with eight themes, six style sets and six spacings of Foli's own. The pages show an entry while the pointer or the arrow keys rest on it (documents of up to 2,000 blocks); nothing of that is sent, saved or undoable. Customize Colors and Customize Fonts set one's own. Each choice is one undo step, untracked as in Word. In the six locales. A color picked from the theme's part of a palette follows the theme from then on; before, it was a plain color.

**Changed: colors taken from the theme are computed from it**, tints and shades included, as Word does. A file whose stored colors do not match its theme (headings colored for another theme, for example) looks different from before: as it does in Word. Where they match, nothing changes.

**Schema 20**: shapes, text boxes, charts, SmartArt, underlines and a run's shading keep their link to the theme. Only a document that holds such a link says 20; others keep their version. **In a shared session, a client of an earlier release** stays connected through a new theme, a style set or the paragraph spacing, but is stopped by the first change that stores such a link (a shape or cover page inserted, a shape colored from the theme), and cannot open or join a document that holds one. Update every client of a session together. Documents saved before keep plain colors in their drawings until the `.docx` is imported again.

**React.** `themes` and `onSetAsDefault` on `FoliToolbar` (`FoliEditor`'s `toolbarProps`), `themes` on `FoliTitleBar`; the toolbar items `themes`, `styleSets`, `themeColors`, `themeFonts`, `documentSpacing`, `setAsDefault`; a `ToolbarColor` may say the theme's color it is (`theme`), which `pick` gets as its second argument.

**Core.** `setTheme`, `THEMES`, `documentTheme`, `isThemeChange`; `applyStyleSet`, `STYLE_SETS`, `styleSetAt`; `setDocumentSpacing`, `DOCUMENT_SPACINGS`, `documentSpacingAt`; `documentLook`, `withDocumentLook`; `setTextColor`, `setPageColor`, `setShapeLook` and `gradientVariation` take a color's link to the theme. Of two people's themes or style sets chosen at once, the later holds whole.

**View.** `storyView.preview(command)`. A change of theme that arrives while an input method composes is drawn when it ends.

**Docx.** The theme part is edited in place, only what changed of it; a new package has one when the document has a theme or takes a color from one. `packageTheme(pkg)` gives a file's own theme by its name.

**Agent and MCP.** `set_look` changes the theme, its colors or fonts, the style set and the spacing, only where untracked edits are allowed (`--untracked`); without arguments it says the look there is.
