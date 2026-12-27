---
"@folijs/core": minor
"@folijs/view": minor
"@folijs/docx": patch
"@folijs/react": minor
---

The top of the window, laid out as Word's (Phase 49).

**`wordRibbonTabs` has its groups in Word's places.** Item keys are unchanged and no command is gone; toolbars built with `items`, an app's own `tabs`, `defaultToolbarItems` and `defaultToolbarTabs` are as they were. What moved:

- Home: Clipboard has Paste (its menu: Keep text only), Cut and Copy before the Format Painter; Editing has Find, Replace and Select in place of the Navigate menu; Underline, Highlight, Text color and Shading are in two halves (Underline style is Underline's arrow).
- Insert: Header and Footer are a button each; Bookmark is in Links; New comment has a group; the content controls and their properties went to the Developer tab; the Fields menu is called Quick Parts and has the date field and Update fields; the horizontal line is in Home ▸ Borders.
- Layout: Paragraph has indents and spacing only (lists' indents and line spacing are on Home); Arrange has the order, Align and Rotate too.
- References: Update Table updates the tables of contents and, in Captions, those of figures.
- Review: Word Count; Delete, Previous, Next, Resolve and Show Comments; Markup is a group; Accept all and Reject all are in the menus of Accept and Reject, in Tracking; Compare, with the toolbar's new `compare` prop.
- View: Focus and Full Screen are in Immersive; field codes went to the Developer tab, formatting marks are on Home only.
- Table Layout: Delete is a menu in Rows & Columns; Alignment has the nine places. Picture Format: Adjust, and Alt Text in Accessibility; the two quarter turns are Rotate's menu.

`developerTab` is off as in Word. To have it before Help: `wordRibbonTabs.flatMap((tab) => (tab.key === "help" ? [developerTab, tab] : [tab]))`. To put any group back as it was, replace its items (code that finds groups by label should know the new ones): [the recipe](https://github.com/josep-audenis/foli/blob/main/docs/components/toolbar.md#groups-before-phase-49).

**New:**

- `FoliTitleBar` and `FoliEditor`'s `titleBar`: quick access the user chooses and the app keeps, the document's name, Saved, Unsaved changes or Saving…, and places for the app's own buttons. The status bar of a `FoliEditor` with one does not say Saved too.
- Buttons in two halves for apps: `menu` on a button or a dialog item (`ToolbarSplitMenu`), `press` on a color menu's `colors`. `keyTip` may have up to three letters.
- `ToolbarGroup.shrink`: a group's turn when an `overflow="menu"` toolbar is too narrow. The ribbon's everyday groups shrink last.
- When the browser refuses the clipboard, a dialog says which keys cut, copy and paste, from the right-click menu too (`openDialog("clipboard")`).
- Core: `commentAt`, `nextComment`, `previousComment`, `toggleCommentsPane` and `commentsPaneShown`. `StoryView.paste` pastes a `DataTransfer` where the caret is.
- Find and the navigation pane's button are on as soon as `FoliNavigation` is there, not after the next change.
- A save that answers after another document was opened, or after a later save, no longer changes what counts as saved.
- The right-click menu's Paste takes pictures too, as the ribbon's.
- docx: `packageImages` shows a part for a picture only when it has the size import recorded, as `exportDocx` and `embedImages` do: after a comparison, no other file's picture under the same part name.
