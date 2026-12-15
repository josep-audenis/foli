# @folijs/react

## 1.12.0

### Minor Changes

- a9e593c: Page setup, Note options and the Layout dialog (Size…, Position, Wrapping) open as cards under the
  button that opened them, as Font and Paragraph do: their launcher pressed again closes them, a
  press outside cancels them. They keep OK and Cancel.
- 52587a0: The Font and Paragraph dialogs are cards under their launcher's group that apply each change as it
  is made (one undo step for all of them). Revert undoes them; Close, Enter, Escape, the launcher
  pressed again or a press outside the card close it with the changes kept. Their previews are gone
  (the document shows the change); new message "Revert".
- 7a816ef: Ribbon groups stack their small and medium buttons as Word does: three to a column, beside the
  large buttons, galleries and boxes that take the group's height (Undo over Redo; View's Outline,
  Focus, Full Screen; Insert's Blank Page, Page Break, Horizontal Line…). Two-row groups (Font,
  Paragraph) are unchanged.

### Patch Changes

- In Focus, the Font and Paragraph cards (Ctrl+D…) show over the document as a bar on top, as the
  dialogs did before they became cards (the card's stacking had put them under it).
- c1287ed: Note options matches the other launcher cards: each label over its box, Apply and Cancel on a row of their own at the end (as Page setup's now are too).
- baefcff: Ribbon layout fixes: large buttons and dialog launchers keep their size when a page restyles
  `.foli-toolbar-button` under its own scope class (they were squashed to the page's button height,
  their labels running into the group captions); every group as tall as the row, so all captions sit
  on one line and the ribbon is the same height on every tab; the Shapes button is a large button;
  Table Design's Line Style, Line Weight and Pen Color boxes are toolbar selects with a gap between them.
- Updated dependencies [6e68876]
  - @folijs/core@1.12.0
  - @folijs/view@1.12.0

## 1.11.0

### Minor Changes

- 4f6d814: Table Layout ▸ AutoFit ▸ AutoFit Contents fits the columns in Foli too (42.11), as Word does:
  each column as wide as its text unwrapped, narrowed toward its widest word when the table would
  not fit the text width, cell margins included. The view's new `storyView.fitColumns(tablePos)`
  measures them (the browsers' automatic table layout on a copy of the drawn table), and
  `autoFitTable("contents", widths)` sets the grid to them in one undo step; the cells keep no
  width of their own, as Word writes them. Without a view, or for a nested table, the grid stays.
- 968e6de: Word's right-click menu: `FoliContextMenu` (clipboard, link, comment, table, tracked changes;
  an app's entries too) and `FoliEditor`'s `contextMenu`.
- 18c157f: Word's Font group: `toggleVerticalAlign`, `stepFontSize`, `clearFormatting`, `changeCase` and
  `setUnderline`, with Word's keys (Ctrl+Shift+=, Ctrl+=, Ctrl+Space, Ctrl+Shift+> and <); `keyName`
  names the =, period and comma keys by their place. The Word ribbon has them in Home's Font group.
- 74a6b51: Crop handles and sizing (33.5): Picture Format ▸ Crop (core's `toggleCrop`, `croppingAt`) puts a
  crop handle on each edge of the selected picture, a drag crops it; text boxes get the resize
  handle too (their sides follow the pointer, Shift keeps the ratio); `setObjectSize` and the
  Layout dialog's Size tab (height, width, scale, lock aspect ratio, rotation), with Size… in
  Picture Format.
- e9ce92d: Design ▸ Page Color and Page Borders: `setPageColor`, `pageColorOf` and `setPageBorders` in core
  (`setSectionSetup` takes `pageBorders` and `lineNumbers`); `toolbarItems.pageColor`, Word's
  Page Borders dialog (`toolbarItems.pageBorders`, the toolbar dialog `"pageBorders"`) and a Design tab in
  `wordRibbonTabs`. New strings: "Page color", "Page Color", "No Color", "Page borders", "Page
  Borders" and the dialog's.
- d05201d: Watermarks (Design ▸ Watermark): Word's text and picture watermarks read from headers (an
  opaque run's `watermark`, schema 9), drawn behind the text of every page, written back as Word
  writes them; `setWatermark` and `watermarkOf` in core; `toolbarItems.watermark` (Word's presets,
  Custom watermark…, Remove) and its dialog in the Design tab. New strings: "Watermark", "Custom
  watermark…", "Remove watermark", the presets' and the dialog's.
- 3ef225a: Equations are edited (schema 12, ADR-0018): an `equation` node holds Word's OMML, read and written
  back as it is by `@folijs/docx`; `insertEquation`, `setEquation`, `selectedEquation`,
  `isDisplayEquation` in core; `unicodeMathToOmml`, `ommlToUnicodeMath` and `equationElement` in
  the view (Word's linear format, own reader and writer); Insert ▸ Equation in React
  (`toolbarItems.equation`: Word's gallery, Insert New Equation…, Edit Equation…; the `"equation"`
  dialog). Documents with an equation need schema 12. New toolbar messages: the gallery's names
  and the dialog's labels.
- 6da5720: Word's File tab. Core: the document's properties (schema 14, `properties`: title, subject,
  creator, keywords, description, category, lastModifiedBy, created, modified) with
  `documentProperties` and `setDocumentProperties` (one undo step, never tracked); a document
  that says schema 13 or less holding them is refused. `@folijs/docx` reads `docProps/core.xml`
  into them and writes back the elements that changed (the rest of the part as it was), or adds
  the part; Word's files now import as schema 14. React: `FoliBackstage` (Back, New, Open, Info
  with the properties and statistics, Save, Save As with what each format leaves out, Print,
  Close; Foli's hooks call the app's) and `FoliToolbar`'s `backstage` prop, which draws Word's
  File button before the ribbon's tabs (KeyTip F). A ribbon menu entry that opens a dialog now
  leaves the focus in the dialog, not on the tab. New messages: `backstageMessages`, and "File"
  in `toolbarMessages`.
- 1ee1aa3: Word's Font dialog: `toolbarItems.fontSettings` (the Word ribbon's Font group launcher), Font… in
  the right-click menu, and Ctrl+D in `wordKeymap()` (`openDialog("font")`). Core adds
  `setVerticalAlign`, an underline color in `setUnderline(style, color?)`, and bold and italic in
  `setRunEffects`. New toolbar strings for the dialog (`toolbarMessages`).
- 95ef3e6: The Font dialog's Advanced tab has Word's Position (42.6): Normal, Raised or Lowered, and By in
  points (3 pt when Raised or Lowered is picked; blank where the selected runs differ). OK sets it
  with the dialog's other changes in one undo step (`setRunPosition`); the preview shows it. New
  strings: "Raised", "Lowered".
- 666b553: Format painter: `copyFormat`, `pasteFormat`, `stopFormatPainter` and `formatPainterState`; the
  view paints a pointer selection while it is on; the Word ribbon's Clipboard group has it.
  `wordKeymap()` gives Word's Ctrl+Shift+C and V, Shift+F3 (change case) and Ctrl+Shift+L.
- 5a26777: Show/Hide ¶: `toggleFormattingMarks` and `formattingMarksShown`; the view draws spaces, tabs,
  breaks and paragraph marks over the text in a layer of its own; the Word ribbon has the button
  and `wordKeymap()` Ctrl+Shift+8.
- b32c3ec: Charts and SmartArt are one object (40.4, ADR-0022): selected by a click, resized freely by their
  handle (Shift keeps the ratio, as for a shape) or by the new contextual Format tab (Arrange: Position, Wrap Text, Bring Forward, Send Backward,
  Align; Size), moved with the arrow keys, wrapped, deleted and captioned as a picture; their data
  and text are not edited. A chart or SmartArt graphic copied and pasted in its document is a second
  one: export gives it copies of the parts it owns (Word opens no two drawings of one chart part),
  checked with Word 16. Pasted from another document, from a header, footer, note or text box, or
  into one, it is left out (its parts are not there), and so it is from the copy a header unlinked
  from the previous section gets. The clipboard carries Foli's JSON for them (Firefox pastes
  HTML only). New message: "Format" (the tab), in all six languages.
- 641afd6: Layout ▸ Hyphenation (38.4): None or Automatic for the document. Core: `autoHyphenation(state)`
  and `setAutoHyphenation(on)`, the document's `settings.autoHyphenation` (schema 15; kept out of
  undo). `@folijs/docx` reads and writes `w:autoHyphenation`. View: the host and
  `renderDocument`'s blocks get CSS `hyphens: auto` (in each paragraph's `lang`), and the pages
  are measured again with it. React: the ribbon's Layout ▸ Page Setup ▸ Hyphenation menu
  (`toolbarItems.hyphenation`). New message in `toolbarMessages`: "Hyphenation".
- 4c3330a: References ▸ Captions: `insertCaption` (Word's Caption style, a `SEQ` field of the label, above
  or below the selected object or table) and `insertTableOfFigures` (`TOC \c "Figure"`, which
  updating fields now lists) in core; Word's Caption and Table of Figures dialogs in React
  (`toolbarItems.caption`, `toolbarItems.tableOfFigures`). New toolbar messages: the dialogs'
  labels.
- 9e77e19: Insert ▸ Pages: `insertCoverPage(design)` (three designs, built as Word's Cover Pages building
  block: shapes, the title, subtitle, author and date as content controls, a page break),
  `removeCoverPage`, `coverPageId` and `insertBlankPage` (Word's page break, empty paragraph, page break) in core; Cover Page and Blank Page in
  React (`toolbarItems.coverPage`, `toolbarItems.blankPage`). New toolbar messages: the designs'
  names and the menu's entries.
- 42245fc: Insert ▸ Date & Time: Word's Date and Time dialog (`toolbarItems.dateTime`, `"dateTime"`): a language's formats, as a `DATE` field or as text. `formatDatePicture` takes a `locale` for month and day names. New toolbar messages: the dialog's labels and languages.
- 0cd96bf: Insert ▸ Symbol: `insertSymbol(text, font?)` in core (a symbol in the font chosen, as Word writes
  it), Word's keys for its special characters (em dash, nonbreaking hyphen and space, ©, ®, ™,
  ellipsis), and `toolbarItems.symbol` in React: Word's recent symbols and its Symbol dialog
  (`"symbol"`; subsets by font, Special Characters). New toolbar messages: the dialog's labels,
  subsets and special characters' names.
- 41971ba: KeyTips for the ribbon's collapsed groups (42.15): a collapsed group's button has a KeyTip of its
  own, a letter its tab's items leave free. Pressing it opens the group with its items' KeyTips
  (the ones they have with the group open), one of which runs its item; Escape steps back from the
  group's KeyTips to its button's, then to the tabs'.
- 1c4d077: Word's Layout dialog for a selected picture or text box (More Layout Options…, 33.4): Position
  (alignment or absolute position and what it is from, move with text, allow overlap, layout in
  table cell) and Text Wrapping (style, sides, distance from text), applied in one undo step by
  core's new `setObjectFloat`.
- 296ce70: Layout Options (33.4): core's `setObjectWrap`, `setObjectMovesWithText`, `setObjectPosition`
  (Word's nine presets), `setObjectLayout` (the Layout dialog's values), `selectedObject`,
  `objectWrap`, `objectPosition`, `objectMovesWithText` for pictures and text boxes; the view's
  `objectPlacement` (`storyView.objectPlacement`) keeps an object where it is drawn when its
  layout changes, and a selected text box is outlined. React: the Wrap Text and Position menus
  (Layout ▸ Arrange, Picture Format ▸ Arrange) and `FoliLayoutOptions`, Word's button beside a
  selected picture or text box (on by default in `FoliEditor`, `layoutOptions={false}` hides it).
- 594617f: The Word ribbon's Layout tab as Word's: Margins, Orientation, Size, Columns and Breaks menus
  (`toolbarItems.margins`, `orientation`, `pageSize`, `columns`, `breaks`) and the Indent and
  Spacing boxes (`indentLeft`, `indentRight`, `spaceBefore`, `spaceAfter`). The Section menu
  leaves the ribbon's Layout tab (it stays in `toolbarItems` and the default toolbar). New toolbar
  strings (`toolbarMessages`).
- ff57a9f: Line numbers: a section's `lineNumbers` drawn in the left margin of its pages (view, print,
  `exportPdf`); a paragraph's `suppressLineNumbers` (schema 9) read and written, in
  `setParagraphFlags` and the Paragraph dialog; `toolbarItems.lineNumbers` (Layout ▸ Line Numbers
  and Word's Line Numbers dialog). New strings: "Line Numbers", "Line numbers", the menu's and the
  dialog's, "Formatting exceptions", "Suppress line numbers".
- d4bdb78: Foli's components in Spanish, Catalan, French, German, Italian and Portuguese (39.1):
  `@folijs/react/locales/<lang>` (es, ca, fr, de, it, pt), each a `FoliLocale` (`{ lang, messages }`)
  in its own entry point, in Word's words for that language. `FoliEditor`'s new `locale` prop, or
  `FoliLocaleProvider` around components an app composes, gives one to every component at once;
  a component's own `messages` win over it. `lang` names languages (Set Proofing Language, the
  status bar) and formats dates and numbers (File tab, Word Count) in that language. KeyTips of a
  translated tab or item come from its translation. Each component's root has the locale's
  `lang` attribute (screen readers); without a locale, numbers and dates follow the browser as before. `foliMessages` lists every message,
  `CompleteLocale` types a locale that has them all.

  `FoliComments`, `FoliNavigation` and `FoliCanvas`'s label are translatable now: `messages` props
  with `commentsMessages` and `navigationMessages` (and `canvasMessages`). New toolbar messages:
  Word's built-in paragraph style names (shown translated in the Styles gallery and box), the
  table style gallery's names and "{style} - Accent {accent}", the shapes gallery's names, and
  "Mini toolbar" (the mini toolbar's accessible name, English before).
  Reworded: the find panel's status and reports are whole sentences per place ("{position} of
  {count}, in a header"), so each language can word them.
- 0b4cd99: Word's mini toolbar: `FoliMiniToolbar` and `miniToolbarItems`, and `FoliEditor`'s `miniToolbar`.
- 01d1aac: Mirrored margins (42.5): with `settings.mirrorMargins` on, an even page (by its number, as Word
  decides it) has its left and right margins swapped, the gutter with them, in the editing view,
  `renderDocument`, print and `exportPdf`; its header, footer, footnotes, line numbers and page
  borders follow and its text keeps its width. With mirrored margins or even and odd headers the
  pages keep their sides as Word's do: a section (next page ones too) restarting its numbers at
  a number of the other kind than the pages reached gets a blank page first. `RulerGeometry.mirrored` tells the ruler, whose
  margin handles then set the section's outside and inside margins. The toolbar's Layout ▸ Margins
  has Word's Mirrored preset (inside 1.25", outside 1"; the other presets turn mirroring off, each
  one undo step) and Page setup has Multiple pages (Normal, Mirror margins), its Left and Right
  margins reading Inside and Outside when mirrored. New strings: "Mirrored", "Multiple pages",
  "Mirror margins", "Inside margin", "Outside margin".
- 82dde28: Word's Outline view. Core: `outlineItems`, `outlineLevelAt`, and the commands
  `changeOutlineLevel` (Promote, Demote: Heading 1 to 9 or the outline level), `demoteToBodyText`
  and `moveOutlineItem` (a heading with what it holds), one undo step each; `"outline"` is one of
  `viewLayout`'s values (a view asked for it draws the pages). React: `FoliOutline`, the body as a
  tree with collapse, expand, Show Level, Promote, Demote, Move Up and Down and Word's Alt+Shift
  keys; `FoliEditor` shows it in place of the pages in the outline layout. New messages:
  `outlineMessages`. Read Mode no longer turns back to the caret after a change or Select All.
- e43ea23: Home ▸ Borders and Shading for paragraphs: `setParagraphBorder` (Word's menu presets),
  `setParagraphBorders`, `setParagraphShading` and `paragraphBordersAt` in core, tracked as
  paragraph formatting; `toolbarItems.borders` (the menu and Word's Borders and Shading dialog)
  and `toolbarItems.shading` in Home's Paragraph group. New strings: "Borders", "Shading", the
  menu's entries and the dialog's.
- 24384ca: Word's Paragraph dialog: `toolbarItems.paragraphSettings` (the launcher of the Word ribbon's
  Paragraph groups), Paragraph… in the right-click menu, and `openDialog("paragraph")` in core to
  open it from code. Mixed values show blank and OK applies only what was changed, in one undo
  step (`chainCommands`). New toolbar strings for the dialog (`toolbarMessages`).
- 2e9a39d: Picture Format as Word's (33.6): Arrange (Position, Wrap Text, Bring Forward and Send Backward
  with Word's entries, Align, rotate) and Size (Crop, Height and Width boxes, Size…), and a Shape
  Format tab for a selected text box. Core's `setObjectOrder` (a float's `zOrder`, schema 10, written
  as `relativeHeight`; floats drawn in that order) and `alignObject`.
- 425ce04: Print preview (Word's Print pane): `FoliPrintPreview` shows the pages as they print, one at a
  time, scaled to the pane (fields updated on a copy, tracked changes as the editor shows them),
  beside Print and the page setup they print with; the printer, pages and copies are the
  browser's dialog's. `StoryView.print()` (the view's `print()`: fields updated in one undo step,
  then the browser's dialog) is what Print calls by default. New messages:
  `printPreviewMessages`.
- a2e4f28: The Word ribbon (`wordRibbonTabs`) draws icons: `toolbarIcons`, one per built-in item (Lucide's
  shapes, ISC), and `size: "medium"` for a button with its icon beside its text. Its groups now
  shrink to icons before going under More.
- a147d1c: Word's group shrinking on the ribbon (39.6): with `overflow="menu"`, after the large buttons are
  drawn small and before any group goes under More, a group becomes one button with its icon and
  caption that opens the group under it (`.foli-toolbar-collapse`, `.foli-toolbar-collapsed-panel`),
  from the row's end. The arrow keys, Escape, a press outside and KeyTips work as in the More panel.
  Every tab of `wordRibbonTabs` now fits at 1280, 1440 and 1920 px, in English and in German (Table
  Design used to put its last group under More at 1280 px).
- 70adf73: `FoliRuler` in a table: each column's border is on the ruler, dragged (or moved with the arrow
  keys) as dragging it in the table, in one undo step.
- abb3750: `FoliRuler`: Word's horizontal ruler over the caret's page, with its margins shaded, numbers in
  inches or centimetres, and the first-line, hanging, left and right indents and the page's left
  and right margins as sliders, dragged (one undo step; Alt for exact values; Escape cancels) or
  moved with the arrow keys. `view.rulerGeometry` now measures a paragraph during a composition
  and takes the gutter of the page's own section.
- 25f4242: `FoliRuler` shows the paragraph's tab stops: a click on the ruler adds one of the kind the tab
  selector shows (left, center, right, decimal, bar), a drag moves one, dragging it off the ruler
  or Delete removes it, and a double-click opens the Tabs dialog.
- a038f56: Word's View tab's Ruler: `toggleRuler`, `setRulerShown` and `rulerShown` in core (a setting, no
  undo step), `toolbarItems.ruler` in the ribbon's View tab (kept on a comment-only toolbar), and
  `FoliEditor` drawing both rulers while it is on (`ruler` turns it on at first, `ruler={false}`
  never draws them).
- 5736a9c: `FoliRuler`'s `orientation="vertical"`: Word's vertical ruler beside the pages, with the caret's
  page's top and bottom margins dragged (or moved with the arrow keys) in one undo step.
- 11a20ae: Saved state (39.3): core's `editor.dirty` (the document changed since it was made, set or last
  marked saved: content, stories, comments, styles, settings, tracking's switch, hyphenation and
  spelling included; not the view's layout, Focus, ruler or zoom) and `editor.markSaved(state?)`.
  `FoliEditor`'s `onSaveRequest` answers Ctrl+S (Cmd+S) and marks the document saved after the
  app's save (unless it answers false or rejects); `FoliBackstage`'s `onSave` does the same; the
  status bar's `saved` shows "Saved" or "Unsaved changes" (on with `onSaveRequest`). `SaveResult`
  types what a save answers. New status bar messages: "Saved", "Unsaved changes".
- 5c65ab7: Schema 17 (42.3, ADR-0023): a paragraph's Don't hyphenate (`suppressAutoHyphens`,
  `w:suppressAutoHyphens`), a run's raised or lowered position (the `position` mark, half-points,
  `w:position`), the document's default tab stop (`settings.defaultTabStop`, `w:defaultTabStop`)
  and mirrored margins (`settings.mirrorMargins`, `w:mirrorMargins`), read and written by
  `@folijs/docx`; a document saved before has the two XML values its kept XML says adopted when
  parsed. Core: `setParagraphFlags({ suppressAutoHyphens })`, `setRunPosition`, `runPositionAt`
  (Ctrl+Space takes a position off), `setDefaultTabStop`, `defaultTabStop`, `setMirrorMargins`,
  `mirrorMargins` (one undo step each, as in Word; Layout ▸ Hyphenation is now one undo step
  too, as Word undoes it). The view does not hyphenate a Don't hyphenate
  paragraph and draws a position raised or lowered, in the editor and `renderDocument`. The
  Paragraph dialog's Line and Page Breaks tab has Don't hyphenate (new message "Don't
  hyphenate"). Word's files now import as schema 17, which earlier releases do not read.
- 1302172: Set Proofing Language (38.2). Core: `setLanguage(tag | null)` (the tag where Word writes it for
  its script, `languageScript(tag)`; none where the styles give it), `languageAt(state)`,
  `setNoProof(on)`, `noProofAt(state)`, and `openDialog("language")`. A `DATE` or `TIME` field
  now names months and days in its own language when updated (its result's `lang`, unless
  `UpdateFieldsOptions.locale` says), and `insertDate(picture, { locale })` marks the field as
  in `locale` where its text shows another. React: Word's Language dialog (Review ▸ Language:
  the language list, Do not check spelling or grammar; one undo step), the ribbon's Review ▸
  Language group (`toolbarItems.language`), and `FoliStatusBar`'s selection language (its
  `language` prop; a click asks the toolbar for the dialog). Insert ▸ Date & Time's language
  box starts at the selection's language. New messages in `toolbarMessages`: "Set proofing
  language", "Mark selected text as:", "Do not check spelling or grammar".
- 27bd28e: Shape Format's gradients and shadows (42.12): a shape's outer shadow (`shadow`, schema 17,
  adopted from what an earlier release kept), `setShapeLook` with `gradient` and `shadow`, and
  `gradientVariation` for Word's light and dark variations. `@folijs/docx` reads and writes a
  shape's own `a:outerShdw` (its other effects kept); `@folijs/view` draws it under the shape;
  `@folijs/react` adds `toolbarItems.shapeGradient` (Shape Fill ▸ Gradient) and `shapeEffects`
  (Shape Effects ▸ Shadow), and action menu headings. A style's shadow (`a:effectRef`) is read
  and drawn too; Word's gallery gradients are `scaled` with the shape. A document is saved with
  the schema its kept XML's adoptions need (9, 15, 17), so a value adopted from it and then taken
  off (a run's position, Don't hyphenate, a language, Suppress line numbers) stays off.
- 6d244b4: Word's Shape Format tab: fill, outline color and weight for a selected shape or text box, and a
  shape's styles, dashes and arrows (a line's) (`setShapeLook` in core; `toolbarItems.shapeStyles`, `shapeFill`,
  `shapeOutline`, `outlineWeight`, `outlineDashes`, `outlineArrows`). `@folijs/docx` writes a
  shape's text color into its style.
- bc067cd: Insert ▸ Shapes: `insertShape` (core), drawing a shape by dragging on the page with Shift for its
  proportions (`EditorView.drawShape`, `storyView.drawShape`), shapes selected and resized as
  pictures are, `SHAPE_GALLERY` and `shapePreview` (view), and the ribbon's Shapes gallery
  (`toolbarItems.shapes`).
- 45ddc97: The keyboard shortcuts' help (39.2): `openDialog("shortcuts")` (core; Ctrl+/ in the base
  keymap, F1 in `wordKeymap()`) asks the toolbar for a dialog listing every key the editor handles
  by what it does, searchable by name or keys, its key names in the locale's words. Word's Help
  tab in `wordRibbonTabs` with `toolbarItems.keyboardShortcuts` (Help ▸ Keyboard Shortcuts); the
  `ToolbarDialogName` "shortcuts". New toolbar messages: the help's sections, actions and key
  names, "Help", "Keyboard Shortcuts", in every shipped locale.
- 2d77c89: Review ▸ Spelling (38.3): spelling marks on or off for the document. Core: `spellingShown(state)`
  and `setSpellingShown(shown)`, the document's `settings.hideSpellingErrors` (schema 15; a step
  other editors receive, kept out of undo). `@folijs/docx` reads and writes
  `w:hideSpellingErrors`. View: the host's `spellcheck` is `false` while the document hides them,
  its own otherwise. React: the ribbon's Review ▸ Proofing ▸ Spelling toggle
  (`toolbarItems.spelling`). New message in `toolbarMessages`: "Check spelling as you type".
- d824bad: Word's status bar: `FoliStatusBar` (page, word count and Word's count dialog, tracking, zoom) and
  `FoliEditor`'s `statusBar`; `countWords` in core; `FieldPage.index`, a page's place among all.
- a6e77cc: Word's Styles gallery (`toolbarItems.styleGallery`) in the ribbon, and two-row groups
  (`ToolbarGroup.wrapBefore`) for Home's Font and Paragraph groups.
- 67e87a3: Tab stops on the pages (42.4): a tab goes to its paragraph's left, center, right or decimal
  stop, the hanging indent's (a list number's tab too), or the document's default stops
  (`settings.defaultTabStop`), measured from the paragraph's left edge as Word measures them, with
  dot, hyphen, underscore, heavy and middle-dot leaders (text in the run's font) and bar tabs drawn, in the editing view,
  `renderDocument`, print and `exportPdf`. The Tabs dialog has Word's Default tab stops box, in six
  languages. A list number's tab now shows in its paragraph's text (`"1.\tText"`).
- 82d4b97: AutoFit, Distribute and sizing by dragging (36.4): core's `autoFitTable(mode)`,
  `distributeColumns`, `distributeRows(heights)`, `setRowHeight` and `resizeTable`; the view drags a
  row's bottom border and the table's corner handle (Word's), and `storyView.rowHeights(tablePos)`
  measures the rows drawn. React: Table Layout ▸ Cell Size's AutoFit menu (AutoFit Contents,
  AutoFit Window, Fixed Column Width), Distribute Rows and Distribute Columns. New messages: those
  names.
- eb551a8: Cell borders as Word's (36.5): core's `setCellBorders(preset, pen?)`, `cellsHaveBorder`,
  `setCellBorder` (the Border Painter's), `DEFAULT_PEN`, `setTextDirection`/`textDirectionAt`, and
  `setTableProperties`' `tableMargins`, `cellSpacing`, `autoResize` (Word's Table Options). The view
  draws a cell's diagonal borders and paints edges with the Border Painter
  (`storyView.paintBorders`). React: Table Design ▸ Borders (Line Style, Line Weight, Pen Color,
  the Borders menu, Border Painter) and Table Layout ▸ Alignment (Text Direction, Cell Margins: the
  Table Options dialog). New messages: those names and the menu's entries.
- 68e5205: Insert ▸ Table: Word's grid picker (ten columns by eight rows of squares, those up to the
  pointer or the focus lit, the size shown above them) before Insert table… in the Table menu; a
  press inserts that table, one undo step. New messages: `Insert Table`, `{columns}x{rows} Table`.
  Core's `insertPageBreak` and `insertColumnBreak` no longer apply in a table's cell, where Foli's
  model holds none (the document then failed `parseDocument`); the toolbar's Page break is disabled
  there, and the agent's `insert` of a page break in a cell is refused with where one goes.
- fc760e0: Word's Table Properties (36.3): core's `setTableProperties(change)` and `tablePropertiesAt(state)`
  (the table's preferred width, alignment and indent; the selected rows' height, header and break;
  the selected columns' width; the selected cells' width, vertical alignment, margins and
  wrapping; one undo step). React: Table Layout ▸ Table ▸ Properties (`toolbarItems.tableProperties`,
  the `"tableProperties"` dialog: Table, Row, Column and Cell tabs), also in the Table menu. Insert
  Caption on selected cells now offers Table, above the table. New messages: the dialog's labels.
- bf8ae2b: Table Design as Word's (36.2, ADR-0019, schema 13): Word's 105 table styles built in
  (`setTableStyle("Grid Table 4 Accent 1")` adds it made for the document's theme;
  `tableStyleGallery()` lists them), Table Style Options (`setTableStyleOptions`,
  `tableStyleOptions`; a new table gets Word's), borders' `themeTint`/`themeShade` and shading's
  `themeFillTint`/`themeFillShade` in the model (read and written by `@folijs/docx`), a new table
  style exported with its conditional formats. React: Table Design's Table Styles gallery
  (`toolbarItems.tableStyleGallery`, each style drawn on a sample) and the six Table Style Options
  (`styleHeaderRow`, `totalRow`, `bandedRows`, `firstColumn`, `lastColumn`, `bandedColumns`);
  Repeat Header Rows moved to Table Layout ▸ Data. New messages: `Table Style Options`, `Header
  Row`, `Total Row`, `Banded Rows`, `First Column`, `Last Column`, `Banded Columns`, `Repeat Header
  Rows`, `Data`.
  Reworded: `Header row` (the ribbon's Repeat as header row button) is now `Repeat Header Rows`.
  `@folijs/docx` takes a document saved before schema 13 with the theme tints its elements kept,
  so it is written as it was read.
- 121745b: Word's Tabs dialog, from the Paragraph dialog's Tabs… or `openDialog("tabs")`: set a stop's
  position, alignment and leader, clear one or all. Core adds `setTabStops({ set?, clear? })`. New
  toolbar strings for the dialog (`toolbarMessages`).
- 2701935: Text boxes are edited where they are drawn (33.3): a click puts the caret in a box, Escape
  leaves it selected; find goes into boxes. `insertTextBox` and `selectedTextBox` in core,
  `storyView.editTextBox`, and the toolbar's Text Box item (Insert ▸ Text). Copies of boxes paste
  as boxes of their own; the word count with notes counts boxes as Word's option does.
- 42c633d: `FoliToolbar`'s `units` (`"in"` or `"cm"`, `LengthUnit`): the unit of Page setup, the column width
  dialog, the Paragraph and Tabs dialogs and the Layout tab's Indent boxes. By default the
  locale's, as Word's: inches where `navigator.language` is in the United States, Liberia or
  Myanmar, centimetres elsewhere. A box also takes a length typed with its unit. Changed strings:
  Page setup's labels and the column width dialog's no longer say "(cm)" ("Page width", "Top
  margin"…, "Set column widths (separated by ;)", "Column width", "Enter a width from {min} to
  {max}.").
  Set column widths in Page setup are separated by `;` only (a width may be typed with its unit,
  `2 cm`), not by spaces. `FoliMiniToolbar` takes `units` too (`FoliEditor` passes its
  `toolbarProps.units`).
- 2922452: Word's View tab: Views (Read Mode, Print Layout, Web Layout, Outline, Focus, Full Screen) and
  Zoom (100%, One Page, Multiple Pages, Page Width) in `wordRibbonTabs`. Core: `focusModeOn` and
  `setFocusMode`, `pagesSideBySide` and `setPagesSideBySide`, the editor's settings as its layout
  is. React: `FoliToolbarProps.zoom` (the pages' zoom for the Zoom group; `FoliEditor` gives its
  own); `FoliEditor` in Focus shows the document alone (Leave Focus, Escape); `FoliCanvas` draws
  the pages side by side for Multiple Pages. New messages for the tab's items and "Leave Focus".
  New style token: `--foli-file-background` (the File button and backstage).
- 6945bc6: Word's Web Layout and Read Mode. Core: `viewLayout` and `setViewLayout` (`"print"`, `"web"`,
  `"read"`), the editor's setting as the ruler's switch is (nothing to undo). View: the `layout`
  option, set when the view is made: Web Layout draws the body in one flow as wide as the view
  (no pages, headers, footers or notes); Read Mode is read-only, in columns as high as
  `--foli-read-height`, turned a screen at a time by the arrows, Page Up, Page Down and Space;
  `view.layout`. React: `FoliCanvas` follows the editor's layout (or its `layout` prop), making
  another view on the same editor: the document, undo, the caret and the focus go on.
- e441dc3: Zoom: the view's `zoom` and `onZoom` options and `fitZoom`; `FoliCanvas` and `FoliEditor` take
  `zoom` and `onZoomChange` (Ctrl+wheel), and their handles have `fitZoom("width" | "page")`.

### Patch Changes

- 1df4638: `move_block` (`session.moveBlock`) moves a block, or a heading with what is under it, before or
  after another block as a tracked move (Word's `w:moveFrom`, `w:moveTo`), through core's new
  `moveBlocks(from, to, at)`. `replace_text` takes `everywhere` (`replaceText(null, …)`: Word's
  Replace All over the body, headers, footers and notes), `matchCase` and `wholeWord`. The MCP
  server's `compare` compares two .docx files as Word's Compare, opening the result as a new
  document, and `save` takes `format` (`html`, `markdown`, `text`) for a copy beside the original.
  Fixes two files Word called damaged: a tracked move of a paragraph holding a footnote's or
  endnote's reference (now refused while tracking, the Outline view's Move Up and Down too), and a
  comparison whose deleted text referred to a note the revised document also has (it gets a copy). While tracking, a comment in moved text is anchored at both ends, the old end's a copy, as Word writes a move; core's `moveBlocksPlan` says why a move is refused, and the Outline view's Move Up and Down say it for a note.
- bc9efb0: The status bar, right-click menu and mini toolbar are no longer printed (no print rule hid
  them; the first two's display rule came after it).
- 8c2c325: The ribbon's Accept and Reject go on to the next change, as Word's do; Next and Previous change
  wrap around at the ends.
- 7ad9aaf: Theme colors with a shade (`a:shade`, and `a:tint` likewise) are read as Word draws them, in
  linear light; new shapes' lines and the shape styles' are shaded so too.
- cde4338: Default theme fixes (#297): Page setup fields are wide again, not tall (the dialog's input rule
  no longer overrides theirs); a group's dialog launcher sits beside its caption instead of over
  it; menu items no longer wrap. New dialog tokens: `--foli-dialog-input-height`,
  `--foli-dialog-radius` and `--foli-dialog-primary-background` / `-color` / `-border` for the
  main button.
- Updated dependencies [2e119e5]
- Updated dependencies [d6f6577]
- Updated dependencies [1df4638]
- Updated dependencies [1b13ebc]
- Updated dependencies [4f6d814]
- Updated dependencies [8ea1509]
- Updated dependencies [471e4f1]
- Updated dependencies [9346e61]
- Updated dependencies [ad58775]
- Updated dependencies [ff283c4]
- Updated dependencies [fdc2c83]
- Updated dependencies [08cb8d2]
- Updated dependencies [18c157f]
- Updated dependencies [74a6b51]
- Updated dependencies [e9ce92d]
- Updated dependencies [d05201d]
- Updated dependencies [3ef225a]
- Updated dependencies [78031d1]
- Updated dependencies [5ba1a83]
- Updated dependencies [6da5720]
- Updated dependencies [1ee1aa3]
- Updated dependencies [666b553]
- Updated dependencies [5a26777]
- Updated dependencies [b32c3ec]
- Updated dependencies [fbac863]
- Updated dependencies [641afd6]
- Updated dependencies [f59c899]
- Updated dependencies [4c3330a]
- Updated dependencies [9e77e19]
- Updated dependencies [42245fc]
- Updated dependencies [0cd96bf]
- Updated dependencies [7488b9a]
- Updated dependencies [357aa28]
- Updated dependencies [d7ecc0c]
- Updated dependencies [1c4d077]
- Updated dependencies [296ce70]
- Updated dependencies [ff57a9f]
- Updated dependencies [01d1aac]
- Updated dependencies [991270c]
- Updated dependencies [82dde28]
- Updated dependencies [efe548d]
- Updated dependencies [e43ea23]
- Updated dependencies [24384ca]
- Updated dependencies [2e9a39d]
- Updated dependencies [425ce04]
- Updated dependencies [8c2c325]
- Updated dependencies [8c2c325]
- Updated dependencies [ad79292]
- Updated dependencies [abb3750]
- Updated dependencies [a038f56]
- Updated dependencies [11a20ae]
- Updated dependencies [5c65ab7]
- Updated dependencies [1302172]
- Updated dependencies
- Updated dependencies [27bd28e]
- Updated dependencies [7ad9aaf]
- Updated dependencies [6318dec]
- Updated dependencies [6d244b4]
- Updated dependencies [78a067b]
- Updated dependencies [bc067cd]
- Updated dependencies [6e42cbc]
- Updated dependencies [45ddc97]
- Updated dependencies [a4da47d]
- Updated dependencies [2d77c89]
- Updated dependencies [d824bad]
- Updated dependencies [67e87a3]
- Updated dependencies [82d4b97]
- Updated dependencies [eb551a8]
- Updated dependencies [68e5205]
- Updated dependencies [d80857e]
- Updated dependencies [fc760e0]
- Updated dependencies [bf8ae2b]
- Updated dependencies [121745b]
- Updated dependencies [08cb66f]
- Updated dependencies [2701935]
- Updated dependencies [a254f86]
- Updated dependencies [2922452]
- Updated dependencies [6945bc6]
- Updated dependencies [e441dc3]
  - @folijs/core@1.11.0
  - @folijs/view@1.11.0

## 1.10.0

### Minor Changes

- bfe5241: Comments pane: resolved threads leave the margin for an Open / Resolved switch (the comment
  history, with Reopen and Delete). `mentions` suggests people after `@` in a comment or reply and
  links the pick to `mailto:` their address; `onMention({ comment, people })` tells the app whom a
  saved comment newly tags. `FoliEditor` passes both. A focused thread's text no longer stays
  outlined after it is resolved, deleted or split across pages.
- 11039d8: `FoliEditor`'s `commentOnly`: the user selects, copies, finds and comments, and changes nothing
  else (a read-only canvas, core's `commentOnly()` plugin, the comments pane writing, only the
  user's own comments editable by default). `FoliToolbar`'s `commentOnly` keeps only the comment
  and review items.

### Patch Changes

- Updated dependencies [bfe5241]
- Updated dependencies [bfe5241]
- Updated dependencies [2896964]
- Updated dependencies [0ca6129]
  - @folijs/core@1.10.0
  - @folijs/view@1.10.0

## 1.9.0

### Minor Changes

- 220d533: Ribbon: an item's `size: "large"` (Word's large buttons), a group's `launcher` (the dialog
  launcher in the caption's corner), and a ribbon that collapses to its tabs (`collapsed`,
  `defaultCollapsed`, `onCollapsedChange`; the button at the end of the tabs, a double-click on
  a tab, Ctrl+F1), a tab's panel then shown over the document. `wordRibbonTabs` uses them. New
  toolbar strings: "Collapse the ribbon", "Pin the ribbon".
- 313e871: Ribbon: KeyTips (Alt, then a tab's letter, then an item's; `keyTips`, and `keyTip` on a tab or
  an item), and with `overflow: "menu"` large buttons drawn small, a group at a time, before
  groups go under More.
- 3eba13f: `wordRibbonTabs`: Word's ribbon (Home, Insert, Layout, References, Review, View) in captioned
  groups, with Table Design, Table Layout and Picture Format tabs that show with the selection.
  `ToolbarTab.contextual` draws a tab of the selection apart (`--foli-ribbon-contextual`), and
  `selectionInTable` is exported. 26 more built-ins in `toolbarItems`, menus' entries as buttons
  of their own (rows and columns, footnotes, table of contents, field codes, page setup…); the
  default toolbar is unchanged. New toolbar strings: "Table Design", "Footnote", "Field codes",
  "Rotate left 90°" and the ribbon's group captions (`toolbarMessages`).

### Patch Changes

- a8db59e: Ribbon: large buttons are drawn small only while that narrows the row (a large button with text
  and no icon wraps its text and is often the narrower).
- 84fa700: Ribbon: the collapse button comes after the panel for Tab (tabs, then the toolbar, then the
  button), drawn at the end of the tabs' row as before.
- @folijs/core@1.9.0
  - @folijs/view@1.9.0

## 1.8.1

### Patch Changes

- Updated dependencies [cbfe172]
  - @folijs/core@1.8.1
  - @folijs/view@1.8.1

## 1.8.0

### Minor Changes

- 04bf62f: `editor.reconfigure({ plugins })` replaces an editor's plugins in place, keeping the document, the selection, undo history and the state of the plugins in both lists; open stories' editors and `editor.commands` follow. React's `plugins` prop now follows changes through it instead of warning (`extensions` are still read once). `useCommand(name)` no longer throws for a command the editor does not have: it is disabled until a plugin gives it (a plugin the parent adds in the same render), and a removed plugin's command goes with it. Starting or leaving a shared session no longer needs a new editor.
- 0ec54a2: The Font box lists the fonts installed on the machine in Chromium browsers (the Local Font Access API): opening the built-in box the first time asks the browser's permission; once allowed, they are listed at once on later visits. Elsewhere, or when refused, the box offers its own fonts as before. `FoliToolbar`'s `localFonts={false}` (or `FoliEditor`'s `toolbarProps`) never asks.

### Patch Changes

- Updated dependencies [27ff32e]
- Updated dependencies [04bf62f]
  - @folijs/core@1.8.0
  - @folijs/view@1.8.0

## 1.7.0

### Minor Changes

- 32d283b: Word's color grid in the toolbar: Text color and Shading show the document's theme colors (Office's theme when it has none) with five shades each, Word's ten standard colors, and "More colors…" for any color. Highlight offers all of Word's highlight colors. A color menu takes `columns` (swatches in a grid) and `options` as a function of the state; a `ToolbarColor` may carry a `shade`. The Font box lists about thirty common fonts. New strings: the theme slot names, the shade names ("Lighter {percent}%", "Darker {percent}%") and the added color names; removed: "Gray", "Light gray", "Light orange", "Light yellow".

  Behavior changes for apps: a copy of a built-in color menu with its own palette now keeps the built-in's grid and "More colors…" (add `columns: undefined, custom: false` for the old list); `toolbarItems.textColor.colors.options` and `toolbarItems.cellShading.colors.options` are now functions of the state, so code that spread or read them as arrays calls them with the state instead.

### Patch Changes

- d4b4d41: The toolbar's Table style box and Shading menu stay enabled while tracking: the changes are tracked (23.2). Column width stays off while tracking.
- Updated dependencies [aaae3e0]
- Updated dependencies [d4b4d41]
  - @folijs/core@1.7.0
  - @folijs/view@1.7.0

## 1.6.0

### Patch Changes

- Updated dependencies [70f9683]
- Updated dependencies [74c437a]
- Updated dependencies [42fae0f]
- Updated dependencies [fdd1ea8]
- Updated dependencies [fb9277f]
- Updated dependencies [eb3818a]
  - @folijs/core@1.6.0
  - @folijs/view@1.6.0

## 1.5.0

### Minor Changes

- b64c398: Comments pane: every comment of a thread has Reply (a reply to a reply goes at the end of its thread, as Word keeps them). New `onlyOwnComments` prop on `FoliComments` and `FoliEditor`: Edit and Delete show only on the comments of the editor's `author` (by name; it hides the buttons, the commands still change any comment).

### Patch Changes

- 75e6c09: `FoliComments` measures nothing while hidden or without threads, and measures once a frame while typing instead of on every change; `FoliCanvas` calls the latest `upload` through one function, so an inline one is no change of the view's options (a new `resource` still draws the pictures again: keep it memoized); a built-in toolbar dialog closed by an edit from elsewhere gives the focus back to where it came from; the font, size and style boxes stepped with the arrow keys (not on Apple platforms, where the arrows open the list) apply on Enter or Tab, one undo step, not one per value passed; Escape or leaving the box another way drops the value.
- Updated dependencies [084bac7]
- Updated dependencies [d05fc3e]
- Updated dependencies [125371e]
- Updated dependencies [836abd3]
- Updated dependencies [7cd3e1e]
- Updated dependencies [b8ea534]
  - @folijs/core@1.5.0
  - @folijs/view@1.5.0

## 1.4.0

### Minor Changes

- 249ccb7: `findInComments` and `replaceInComments` search and replace in comments and replies (one undo
  step, not tracked). The find panel lists the comments a search finds, each going to the text its
  thread is on, and offers Replace in comments.
- 5aa59f0: `insertHorizontalRule` inserts Word's horizontal line (an empty paragraph with a bottom border),
  tracked while tracking; the toolbar's Insert group has a Horizontal line button
  (`horizontalRule`); its new toolbar string is "Horizontal line".
- 5386935: `setPictureRotation` and `setPictureCrop` (the image keeps its scale, as Word's crop does). The
  picture dialog has Rotation (with Rotate left and right 90°) and Crop (%) by side. New toolbar
  strings: "Rotation (degrees)", "Rotate left 90°", "Rotate right 90°", "Crop (%)", "Left", "Top",
  "Right", "Bottom", "Enter a rotation in degrees.", "Enter what to crop in percent, leaving
  some of the picture.", "This picture's crop or rotation is the file's: import it again to change
  it.", "The size, rotation and crop do not change while changes are
  tracked.".
- fce706b: Autofit tables widen a column for content that cannot break (a long word, a picture), as Word
  does, keeping Word's saved widths otherwise, the same on every page a table goes over; fixed
  tables keep their grid. The Table menu has Column width… (`"columnWidth"` dialog) to set the
  selection's column width from the keyboard; core's `columnAt(state)` gives that column and the
  widths it may take. New toolbar strings: "Column width…", "Column width", "Column width (cm)",
  "Enter a width in cm from {min} to {max}.", "This column cannot be made wider or narrower.".

### Patch Changes

- Updated dependencies [4caade0]
- Updated dependencies [401daf8]
- Updated dependencies [532cecd]
- Updated dependencies [249ccb7]
- Updated dependencies [a466188]
- Updated dependencies [5aa59f0]
- Updated dependencies [06fb3e1]
- Updated dependencies [e13f0ef]
- Updated dependencies [5386935]
- Updated dependencies [989af53]
- Updated dependencies [ea3fa4c]
- Updated dependencies [fce706b]
  - @folijs/view@1.4.0
  - @folijs/core@1.4.0

## 1.3.0

### Minor Changes

- 965e315: `FoliEditor`'s ref has `hint(target, options)`: shows a place, or a bookmark by name, for a few seconds without moving the caret (core's `hint`).

### Patch Changes

- 85d54c1: The bugs the earlier sweeps left known and open, each fixed with a regression test.

  **core**
  - Accepting several whole-deleted paragraphs before a table gives the same result in any order: the chain goes after a paragraph that stays, and one paragraph stays where Word's rules need it (at the start, between tables).

  **docx**
  - A document that binds WordprocessingML to another prefix (or none) exports with its `fldSimple` fields and modeled attributes well-formed, instead of being refused.

  **view**
  - With field codes shown, a code holding U+E000 in a header or footer is kept beside a page number.

  **react**
  - A link dialog opened from inside another dialog gives the focus back to the Link button on cancel.
  - A tab removed from `tabs` and added again is not selected by itself.
  - Arrow keys in the toolbar and its tabs follow right-to-left layouts.
  - Mod-K with two toolbars on one editor opens one link dialog: the toolbar holding the focus, else the first mounted.
  - An open menu closes when its item is disabled.

  **mcp**
  - A save's export error is one line, as an open's is.
  - A byte order mark before the first message is ignored, also when it comes split over chunks.
  - The server stops, instead of waiting forever, when its output closes while an answer waits to be taken.
  - Saving a document again under its own file's name in other capitals is allowed.
- Updated dependencies [85d54c1]
- Updated dependencies [753b774]
  - @folijs/core@1.3.0
  - @folijs/view@1.3.0

## 1.2.0

### Minor Changes

- a72d9ec: Toolbar: a color menu with `colors.custom` has a last entry, "More colors…", that opens the
  browser's color field, so `pick` gets any `#rrggbb`
  (`{ ...toolbarItems.textColor, colors: { ...toolbarItems.textColor.colors, custom: true } }`).
- 8b3222f: Toolbar: an app's button can open one of the toolbar's own dialogs by name
  (`ToolbarDialog` with `dialog: "link" | "picture" | "insertTable" | "pageSetup" |
  "crossReference" | "controlProperties" | "noteOptions"`). Types only: `ToolbarDialog["dialog"]`
  is now a function or one of those names, so code that calls an item's `dialog(props)` checks
  `typeof item.dialog === "function"` first.
- edc1930: Toolbar: `messages` translates every string the toolbar shows or announces (items, menus, colors,
  tabs, More, dialogs and their messages), each by its English text; `toolbarMessages` lists them
  and `ToolbarMessages` types a translation.
- 6665c4c: Toolbar: `overflow="menu"` keeps the toolbar on one row and puts the groups that do not fit
  under a More button, reachable with the same arrow keys. The default, `"wrap"`, is as before.
- fce98e5: Toolbar: the app can say which tab shows (`tab`, `onTabChange`, `defaultTab`); a tab can come
  and go with the selection (`ToolbarTab.visible`); a group can have a caption (`ToolbarGroup`:
  `{ label, items }`). `FoliEditor` takes `toolbarProps` for its toolbar's other props.

### Patch Changes

- 4895bc9: A bug sweep of the toolbar's app items and of the MCP server, each fix with a regression test.

  **core**
  - Accepting a paragraph deleted whole before a table no longer removes it when the paragraphs before join into it, or when it is what keeps the table from another: it stays, as the same paragraph.

  **react**
  - A toolbar box's `options(state)` follow the document: they run after every transaction, not only when the toolbar renders again (the Style and Table style boxes kept an old list after `setDocument`).
  - An app dialog's `close` called twice runs once; closing gives the focus back to the item's button as it is now, when the items changed while the dialog was open.
  - A menu whose item left the toolbar does not come back open with it.
  - A color menu without colors is disabled instead of opening empty.

  **mcp**
  - A file is open once whatever capitals or link names it: the second `open` is refused, where two sessions could save over each other.
  - A name that only starts with two dots (`..draft.docx`) is inside its folder, not refused as outside.
  - A change in a header or footer (a field updated, a control filled) counts as unsaved: `close` no longer drops it.
- Updated dependencies [4895bc9]
- Updated dependencies [fc6fdb8]
  - @folijs/core@1.2.0
  - @folijs/view@1.2.0

## 1.1.0

### Minor Changes

- 6e9509e: Toolbar: an app's item can be a box (`ToolbarSelect`) or a color menu (`ToolbarColorMenu`), and
  the built-in ones take other fonts, sizes and colors through a copy
  (`{ ...toolbarItems.textColor, colors: { ...toolbarItems.textColor.colors, options } }`).
  `toolbarItems` now types its boxes and color menus as what they are, not `ToolbarButton` (they
  never had a `command`). Types only, nothing changes at run time: code that annotates one of
  those nine items (`style`, `font`, `size`, `lineSpacing`, `reviewView`, `tableStyle`, `textColor`,
  `highlight`, `cellShading`) as `ToolbarButton` names `ToolbarSelect`, `ToolbarColorMenu` or
  `ToolbarItem` instead.
- 7113da3: Toolbar: an app's item can open the app's own dialog under the toolbar (`ToolbarDialog`: the
  focus goes into it, Escape and `close` bring it back) and can be a control the app renders
  (`ToolbarCustom`: `render` gets what keeps the toolbar's one tab stop).
- 4f74d44: Toolbar tabs: `FoliToolbar` takes `tabs` (and `FoliEditor`'s `toolbar` takes them), each a
  `ToolbarTab` with its own groups of items, as a WAI-ARIA tab list over the toolbar.
  `defaultToolbarTabs` has the built-in items in Word's Home, Insert, Layout and Review.

### Patch Changes

- 617ed0b: A second round of the bug sweep: the suspects the first could not prove, each now shown by a test and fixed (or dismissed).

  **core**
  - Deleting from a paragraph into a table, or the rows of a merge's first cell while tracking, no longer leaves covered cells with no merge above; a tracked row delete leaves the caret in a row not marked deleted.
  - Pasting over cells of one row no longer puts the row's content control around the pasted paragraphs.
  - Renaming a bookmark follows `REF "Name"` and `HYPERLINK \l Name` field codes.
  - `\* Roman` and `\* Alphabetic` (an initial capital) are the uppercase formats; `\* Hex` rounds a fraction.
  - A date control keeps a year under 100 (it was read as 19xx).
  - `history({ depth: 0 })` keeps no undo events; `Fragment.cut` past the end throws a `RangeError`.
  - A style that sets a hanging indent (0 too) clears the first-line indent it inherits.

  **view**
  - A table whose rows are all header rows is no longer repeated whole on each page it runs to.
  - Ctrl+Shift+V that brings no paste event no longer makes the next paste plain.
  - A pasted `<p>&nbsp;</p>` is an empty paragraph.
  - `destroy()` leaves no cursor style on the host.
  - A `PAGE` field reads every `\*` switch (`\* MERGEFORMAT \* roman`), and `Roman` / `Alphabetic` as uppercase.
  - Header and footer text holding U+E000 is kept beside a page number.

  **react**
  - The Bookmarks dialog follows the document while open, and says so when a delete is refused.
  - A comments pane mounted before its canvas positions its threads once the pages are there.

  **docx**
  - Styles, numbering, comments, notes, headers and footers that bind WordprocessingML to another prefix (or none) are written well-formed, as the main document already was.
  - A namespace prefix declared on a hyperlink, a tracked change, a comment or a note no longer makes export throw.
  - A tracked change's `w:date` in a form the model does not hold is kept on export.
  - Move sources (`w:moveFrom`) are written with `w:t`, as Word writes them, not `w:delText`.

  **agent**
  - A block-level control showing its placeholder over several paragraphs reads `[empty: …]` once.
  - A new paragraph takes a style's `next` style only when the document has that paragraph style.
- a4945da: Fixes from a bug sweep of every package, each with a regression test.

  **core**
  - Marks toggled at a caret no longer follow the selection: moving it (or `editor.select()`) drops them.
  - A plugin's change appended to a selection-only transaction is an undo step of its own.
  - `canJoin` and `liftTarget` no longer say yes where `join` and `lift` throw; a structure step out of range fails instead of throwing a `RangeError`.
  - Tables: inserting or deleting a row never leaves the caret in a cell a merge covers; Tab from such a cell goes to the next cell; a row inserted above a header row is a header row, so the header keeps repeating.
  - Fields: `SEQ id bookmark` reads a bookmark after it or around the numbered field; a `MERGEFIELD` date given as `yyyy-mm-dd` is not a day early west of UTC; date pictures take `D` and `Y` in either case.
  - Content controls: a multi-line text control takes CRLF and CR line ends; a date typed in a format with `am/pm` is read; a drop-down given an item's value picks that item before another item's display text.
  - Accepting a paragraph deleted whole before a table removes it, as rejecting an inserted one does.
  - Renaming a bookmark follows links whose anchor differs only in case.
  - The `chicago` number format no longer throws on a large counter.
  - `parseDocument` refuses a custom node its extension is not loaded for when it holds `content` or `text`, instead of dropping them.

  **view**
  - Pasted control characters and lone surrogates are dropped (they made the document unexportable to `.docx`); a vertical tab in plain text ends the paragraph.
  - A rule (`<hr>`) at an end of pasted HTML, or alone, is pasted where it was.
  - A long run of spaces in preformatted pasted text no longer hangs the page.
  - Pasted `details`, `summary`, `center`, `fieldset`, `legend`, `form` and `caption` are blocks of their own.
  - `destroy()` removes `data-foli-cells` from the host.
  - A page break before the first paragraph after a continuous section break starts a page.
  - A deleted break breaks nothing in the `final` and `simple` review views.
  - `renderDocument` (and so PDF export) hides deleted text and draws list numbers in table cells.

  **react**
  - Replace and an open comment form are no longer usable after the editor turns read-only.
  - The control properties dialog leaves unedited list items alone (a value with a `|` was cut).
  - The link dialog closes when another document is set; opening one toolbar dialog closes any other.

  **docx**
  - Export writes well-formed XML for documents that bind WordprocessingML or relationships to another prefix (or none), in the body, the relationships part and the content types.
  - No-break spaces at the ends of a `w:t` are kept on import; a line end inside a `w:t` is read as a space.
  - A comment's start tag (its date with an offset, attributes Foli does not model) is kept on an unedited export.
  - A namespace prefix declared on a paragraph or row no longer makes export throw.

  **agent**
  - `deleteBlock` no longer removes other authors' or untracked text untracked from a paragraph the session's author inserted.
  - A drop-down control's `value` is its display text, as `items` lists and `fillControl` takes.
  - Comment initials of an author whose name starts outside the BMP are well-formed.
- Updated dependencies [617ed0b]
- Updated dependencies [a4945da]
  - @folijs/core@1.1.0
  - @folijs/view@1.1.0

## 1.0.0

### Major Changes

- 7f252a3: **Foli 1.0.** The first stable release: from here the public API and the saved format change only
  as [semver](https://semver.org/) allows. Moving from 0.x:
  [the migration guide](https://foli.josepaudenis.com/docs/guides/migrating-from-0x/) (every
  change since 0.6.0, each older minor's breaks, documents v1 to v5).

  **What 1.0 promises** ([ADR-0008](https://github.com/josep-audenis/foli/blob/main/docs/decisions/ADR-0008-1.0-contract-and-extensions.md),
  [versions and deprecation](https://foli.josepaudenis.com/docs/deprecation/)):
  - **The API.** What each package's entry exports by name, as the
    [API reference](https://foli.josepaudenis.com/docs/api/) lists it and its API report
    (`api-report.d.ts`) records it, is the 1.x API: nothing is removed or changed before 2.0.
    `@folijs/core/internal` is what the other Foli packages use from core, with no promise. The
    `--foli-*` CSS variables and the documented classes are part of it.
  - **Deprecation.** A name that will go is first deprecated in a minor (`@deprecated` naming its
    replacement, a one-time development warning where cheap, listed in the changelog) and stays
    until the next major at least.
  - **One version.** The five packages share one version, and `@folijs/view`, `@folijs/react`,
    `@folijs/docx` and `@folijs/pdf` take `@folijs/core` (React also `@folijs/view`) as a peer at
    exactly that version: install and upgrade them together.
  - **Saved documents.** Every 1.x reads every earlier format without loss: schema v1 to v5 (0.1.0
    to 0.6.0), and any version a 1.x minor adds (only by adding, with a migration). A document is
    saved with the lowest version its content needs: 1.0 saves v5, as 0.6.0 does. An older 1.x
    refuses a document that needs a newer version with a `FoliDocumentError`; it never reads one
    in part. Apps that walk the JSON must ignore node and mark types they do not know.

  **New since 0.6.0** (details in the entries below):
  - Custom nodes and marks (`Extension`: namespaced inline and block leaves and marks on Word's
    schema), validated, saved in the JSON, copied and pasted, found, tracked, and written to `.docx`
    as content controls tagged `foli:` and read back; without their extension they load as foreign
    nodes and are kept.
  - View extensions in `@folijs/view` (`ViewExtension`): node views (block ones laid out and split
    across pages), mark views, decorations and plugin views, through `createEditor({ extensions })`
    or React's `extensions` prop.
  - Named commands from plugins (`PluginSpec.commands`, `editor.commands`, typed by augmenting
    `FoliCommands`); a plugin's keymap overrides the view's own keys, the rest listed as reserved
    ([keyboard](https://foli.josepaudenis.com/docs/keyboard/)).
  - Toolbar items: `FoliToolbar`'s and `FoliEditor`'s `items`, the built-in items by name
    (`toolbarItems`, `defaultToolbarItems`), app buttons and menus, `useCommand`.
  - The public API listed by name, internals stripped from the published types, exact peers.
  - Safer `.docx` import (`maxNodes`, a long paragraph in linear time), pictures copied into another
    document with their images, faster keystrokes in long documents with lists.
  - The docs site, [foli.josepaudenis.com/docs](https://foli.josepaudenis.com/docs/): getting
    started, guides (extensions, theming, migration), the API reference per package, live examples,
    the limitations.

  **Known risks, accepted by the owner for 1.0 (2026-11-20):**
  - The manual checks of ADR-0003 were never run on real devices: IME and dead keys on real
    Windows, macOS, Android and iOS input methods (only Chromium's emulation is automated), screen
    readers (NVDA, VoiceOver), macOS key bindings, spellcheck and autocorrect at a page edge, pastes
    from real Word, Google Docs and LibreOffice, Safari (tests run on Playwright's WebKit on
    Windows). A failure found later is fixed in a 1.x patch.
  - Phase 5's speed targets are missed at 100 pages (104 pages, the owner's laptop, Chromium; Firefox
    in brackets; [benchmarks](https://github.com/josep-audenis/foli/blob/main/docs/benchmarks.md#10-numbers)): the
    first layout takes 118 ms (146; target 60), a full re-flow 148 ms (164; target 100), Enter's
    handler 9.9 ms (14; target 8) and its paint p95 35 ms (49; target 25). Typing meets them in
    Chromium (handler 7.9 ms, paint p95 14 ms), not in Firefox (11 and 28 ms). Every page is in the
    DOM and laid out on load (no virtualization); the incremental redraw is for a 1.x minor.
  - Everything else is a documented known limit:
    [limitations](https://foli.josepaudenis.com/docs/limitations/).

### Minor Changes

- 2fac8e8: The public API is now listed by name (ADR-0008). `@folijs/core`'s entry exports each public name
  explicitly; what the other Foli packages need from core without a promise moved to a second
  entry, `@folijs/core/internal` (the Word context and envelope: `wordContext`, `withEnvelope`,
  `setComments`, `StoryStep`, `CommentStep`, `EnvelopeStep`; the formatting resolver: `Resolver`,
  `formatNumber`, `tableConditions` and their types; clipboard fitting: `copiedDefinitions`,
  `fitPaste`, `fitPastedV2`; layout helpers; `schema`, `checkSection`, `checkControl`,
  `RUN_PROPERTY_MARKS`), and a few helpers left the API (`defaultTextblockType`, `isNote`,
  `storyBody`). Every other module export is tagged `@internal` and left out of the published
  types. `@folijs/view` exports `RenderDocumentOptions`, the type of `renderDocument`'s options
  (`review`, `fieldCodes`, `resource`). The model classes' constructors now appear in the types
  with their parameters (create nodes and marks through `NodeType`, `MarkType` and `Schema`).
  `@folijs/view`, `@folijs/react`, `@folijs/docx` and `@folijs/pdf` now take `@folijs/core` (and
  `@folijs/react` also `@folijs/view`) as a peer dependency at exactly their own version instead of
  a dependency: install the Foli packages together, at one version (npm 7+ and pnpm install peers
  themselves).
- c3559a9: Toolbar items and command hooks (ADR-0008):
  - `FoliToolbar` takes `items`, groups of items (a separator between groups), and `FoliEditor`'s
    `toolbar` takes the same groups in place of `true`. The built-in items are exported by name in
    `toolbarItems` (`toolbarItems.bold`, `toolbarItems.table`…) and the default toolbar as
    `defaultToolbarItems`, so an app adds, removes, reorders and regroups them. Without `items`
    the toolbar is as before.
  - An app's item (`ToolbarItem`) is a `ToolbarButton` that runs a command, enabled by its dry run
    (`editor.can`) or its own `enabled`, a toggle with `pressed`; or a `ToolbarMenu` of `actions`
    (`ToolbarAction`s, `checked(state, editor)` for a checkbox entry) like the built-in menus,
    which take more entries the same way (a menu without entries is disabled). `icon` stands for
    the text. Two items with one `key` log a warning in development. App items keep the toolbar's one tab stop, arrow keys, `aria-pressed`,
    `aria-disabled` and the document's focus and selection on click.
  - `useCommand(command)` gives `{ enabled, run }` for a button of the app's own: a dry run after
    every transaction, and a way to run it, on the header, footer or note open on its page, else
    the editor. `useCommand(name, ...args)` does the same for any named command of
    `editor.commands` (built-in or a plugin's), typed by `FoliCommands`.
  - `plugins` and `extensions` stay read once: changing them after mount now logs one warning
    unless `process.env.NODE_ENV` is `"production"` at run time (a new array of the same plugins is no change). Give the component a new
    `key` to create an editor with them.

  New names: `toolbarItems`, `defaultToolbarItems`, `ToolbarItem`, `ToolbarButton`, `ToolbarMenu`,
  `ToolbarAction`,
  `ToolbarItemName`, `useCommand`, `UseCommandOptions`, `CommandState`.
- 9a4a87f: View extensions (ADR-0008): a `ViewExtension` (from `@folijs/view`) is an `Extension` with view
  hooks, given to `createEditor({ extensions })` or React's new `extensions` prop (`FoliEditor`,
  `useFoliEditor`). The editor keeps its extensions (`editor.extensions`) and every `EditorView` of
  it reads the hooks from there.
  - `nodeViews`: how a custom node is drawn (`NodeView`: `render(node, { document, h })`, `split?`,
    `destroy?(dom)`).
    Inline ones sit in their line as the browser sizes them; block ones are measured and placed by
    the page flow and split between their root element's children across a page end, unless
    `split: false` keeps them whole. `h` makes only content elements, without HTML, and refuses
    event handlers, unsafe links and fetching styles. A node view may change its DOM later (it is
    never read back).
  - A hook that throws is reported (`console.error`) and left out; so is an editor listener that
    throws: the others still get the change.
  - `markViews`: classes and attributes on every run of a custom mark. Runs of custom marks are now
    named for CSS too (`data-foli-mark`), with or without a mark view.
  - `decorations(state)`: classes and attributes on ranges (`{ from, to, attrs }`) or nodes
    (`node: true`), never document content; only the blocks whose decorations changed are drawn
    again.
  - `view(editorView)`: a plugin view with `update(view, previous)` and `destroy()`, made with the
    view and destroyed with it.

  New names: `ViewExtension`, `NodeView`, `NodeViewDOM`, `MarkView`, `Decoration`,
  `DecorationAttrs`, `PluginView` (`@folijs/view`); `Editor.extensions` (`@folijs/core`).

### Patch Changes

- 4f7197a: Faster keystrokes in long documents: list numbers no longer resolve every paragraph's whole
  formatting on each change (only numbered paragraphs are), and `FoliComments` no longer scans the
  document on each change when it has no comments. A third to a half off a keystroke's handler at
  100 pages in Chromium.
- Updated dependencies [0cb49e7]
- Updated dependencies [6e698b3]
- Updated dependencies [4f7197a]
- Updated dependencies [f96c3dc]
- Updated dependencies [c9c227d]
- Updated dependencies [2fac8e8]
- Updated dependencies [7f252a3]
- Updated dependencies [9a4a87f]
  - @folijs/core@1.0.0
  - @folijs/view@1.0.0

## 0.6.0

### Minor Changes

- cd343e4: Sections, headers and footers, notes, fields, content controls, find and replace, and PDF, as Word models them: imported, laid out on pages, edited there and written back to `.docx`.
  - **Schema v5** (`@folijs/core`, ADR-0007): `stories` in the envelope (headers, footers, footnotes and endnotes, each a tree of blocks), `controls` (content controls' properties) and `settings` (even and odd headers, note options, `doNotUseHTMLParagraphAutoSpacing`); field markers (`fieldStart`, `fieldCode`, `fieldSeparator`, `fieldEnd`), content control markers (`controlStart`, `controlEnd`; a `controls` attribute on blocks, rows and cells), `noteReference` and `noteMark` nodes; sections gain `columns`, `pageNumbers`, note properties and a tracked setup change (`change`). `SCHEMA_VERSION` 5: v4 documents migrate on load (the version only: what was opaque stays so until the `.docx` is imported again).
  - **Stories and undo** (`@folijs/core`): `editor.story(id)` gives an editor over a header, footer or note; its changes are `StoryStep`s of the body's history (one undo across the document), `EnvelopeStep` for the last section, settings and controls; accept and reject all reach every story.
  - **Sections** (`@folijs/core`, `@folijs/view`, `@folijs/react`): columns (equal and set widths, the line between, column breaks), continuous, next-column and even and odd page sections with Word's blank page, balanced columns above a continuous break; `insertSectionBreak`, `removeSectionBreak`, `setSectionSetup`, `insertColumnBreak`, tracked as Word records them; a Section menu and Page setup dialog.
  - **Headers and footers**: drawn in their margins on every page (first, even and default variants, linked to the previous section, a taller one pushing the text, page fields filled per page), edited in place (double click or the Header menu, Escape returns) with typing, formatting, pictures, tables, undo and tracking; `setDifferentFirstPage`, `setDifferentEvenPages`, `setStoryLinked`.
  - **Footnotes and endnotes**: at their reference's page foot under a separator, continued on the next page, beneath the text or at the end of a section or the document; numbered in Word's formats with restarts (`noteNumbers`, never stored); `insertNote`, `setNoteProperties`, `convertNotes`; deleted with their reference, tracked, carried on the clipboard; edited in place (double click, Shift+Alt+N, the Notes menu and its options dialog).
  - **Fields**: shown with their results, selected and deleted whole, codes hidden or shown (Alt+F9); `updateFields` (`PAGE`, `NUMPAGES`, `SECTIONPAGES`, `DATE`, `TIME`, `REF`, `PAGEREF`, `SEQ`, `TOC` from heading styles with their pages, `MERGEFIELD` from data; F9, Ctrl+A then F9, `view.updateFields`, `view.print()`) returning what it updated and what it left; `fieldsIn`, `insertField`, `insertPageNumber`, `insertDate`, `insertCrossReference`, `insertTableOfContents`; a Fields menu and cross-reference dialog.
  - **Content controls**: plain and rich text, drop-down, combo box, date, check box, picture, repeating sections, with Word's locks, placeholders and what each kind holds; frames, titles, lists, a date picker and check boxes in the view (Alt+Down, Space); `insertControl`, `setControlValue` and `controlValues` (by id or tag), `setControlProperties`, `addRepeatingItem`; a Controls menu and properties dialog.
  - **Navigation**: `findAll`, `replace`, `replaceAll` over the body and every story (match case, whole words, tracked while tracking, one undo step), `insertBookmark`, `renameBookmark`, `deleteBookmark`, `listBookmarks`, `goTo`, `documentOutline`; matches marked with the CSS Custom Highlight API; `FoliNavigation` (find, replace and go to panel, bookmarks dialog, outline), included in `FoliEditor`, with Word's keys (Ctrl+F, Ctrl+H, Ctrl+G, F3, Shift+F3, Ctrl+Shift+F5) and a Navigate menu.
  - **DOCX** (`@folijs/docx`): headers, footers, footnotes and endnotes read and written as stories (unchanged ones byte for byte, new ones with their parts, relationships and content types), complex and simple fields, content controls at every level (properties patched into the kept `w:sdtPr`), sections' columns, page numbers and note properties, `word/settings.xml`'s even and odd headers and note options. Word reads Foli's sections, headers, notes, fields, controls and replacements back (`scripts/corpus/*-roundtrip.mjs`).
  - **PDF** (`@folijs/pdf`, first released): `exportPdf(document, { page, resources, review, styles })` prints Foli's own pages with a headless Chromium page the app supplies (Playwright 1.42+; Puppeteer's page type fits): each section on its own sheet size, fields updated from the pages first, safe links and bookmark links as PDF links, headings as PDF bookmarks, a tagged PDF. The page loads nothing from the network (images and fonts as `data:` URLs only). Against Word's PDFs of the corpus it scores 0.954 over 24 pages.
  - **Pages against Word**: all 158 paragraphs outside tables that the harness compares on Word's page; headers, footers and notes scored with the rest of the page (0.889 over 24 pages on screen).

  0.5.0 cannot read documents saved by 0.6.0 (schema v5). Known limits are in [Known limitations](https://github.com/josep-audenis/foli/blob/main/docs/limitations.md) (content, finding and going places, print and PDF sections).

  Changed behaviour (pre-1.0 minor):
  - `.docx` headers, footers and notes import as `stories` (0.5.0 kept them as parts, never shown); note references, fields (`w:fldChar`, `w:instrText`, `w:fldSimple`) and content controls (`w:sdt`) that imported as `opaqueInline` or `opaqueBlock` now import as nodes. A v4 document's opaque content stays opaque until the `.docx` is imported again.
  - Layout: between two paragraphs goes the larger of the first's space after and the second's space before, as in Word's PDFs (0.5.0 added them; they still add up with `w:doNotUseHTMLParagraphAutoSpacing`); a line is as tall as its runs and paragraph mark, not the paragraph style's font; a header or footer taller than its margin pushes the text. Pages break differently than in 0.5.0, closer to Word.
  - `FoliEditor` includes `FoliNavigation` and takes Ctrl+F, Ctrl+H, Ctrl+G, F3, Shift+F3 and Ctrl+Shift+F5 while the focus is in the document or its panels (the browser's own find no longer opens there).
  - `FoliToolbar` shows the Section, Header, Fields, Navigate, Notes and Controls menus.
  - `view.print()` updates every field before printing; the print rules are shared with `exportPdf`.
  - Backspace at a field's edge selects the field first, and a selection crossing a field's markers takes the whole field, as in Word; the caret steps over a field's code.
  - `acceptAllChanges` and `rejectAllChanges` also settle the tracked changes in headers, footers and notes.

### Patch Changes

- Updated dependencies [cd343e4]
  - @folijs/core@0.6.0
  - @folijs/view@0.6.0

## 0.5.0

### Minor Changes

- 18f838a: Tables and pictures as Word models them: imported, edited on pages and written back to `.docx`.
  - **Schema v4** (`@folijs/core`, ADR-0006): `table`, `tableRow` and `tableCell` nodes with Word's table, row and cell properties (grid, merges, borders, shading, widths, header rows, `cantSplit`), table styles resolved as Word does (conditional formatting for first and last rows and columns, bands), `picture` nodes (inline or floating: `float` with Word's position and wrapping) and the envelope's `resources` (the pictures' images by key: content type, size, a URL or an opted-in `data:` URL; no base64 by default). `SCHEMA_VERSION` 4: v3 documents migrate on load.
  - **Table editing** (`@folijs/core`, `@folijs/view`): cells isolate edits; typing, Enter, Backspace and Delete in cells; Tab and Shift+Tab between cells (Tab in the last cell adds a row); arrows across rows, pages and out of the table; `CellSelection` (drag, Shift+arrows) with copy, cut, paste and delete; commands `insertTable`, `insertRow`, `deleteRows`, `insertColumn`, `deleteColumns`, `deleteTable`, `mergeCells`, `splitCell`, `toggleHeaderRow`, `setTableStyle`, `setCellShading`, `setColumnWidth`; column borders dragged in the view. Rows inserted and deleted while tracking are tracked as Word records them.
  - **Tables on pages** (`@folijs/view`): tables drawn from the model, rows flowed across pages (split at a line, header rows repeated, `cantSplit` kept whole); 277 of the corpus's 280 cell paragraphs on Word's page.
  - **Pictures** (`@folijs/core`, `@folijs/view`): `insertPicture` (alt text required unless decorative, or `{ requireAlt: false }`: pasted and dropped files go in so and are marked), `setPictureSize`, `setPictureAlt`, `selectedPicture`; pictures drawn at their size, selected by a click, resized by a handle with their aspect ratio kept; image files pasted or dropped go through the app's `upload` hook (`EditorViewOptions.upload`, `view.insertFiles`), images shown through `EditorViewOptions.resource`; floating pictures laid out with the text around them (square, top and bottom, behind and in front of text), where Word places them in the corpus. `measureImageFile`, `textWidthEmu` and `EMU_PER_PX` are exported.
  - **React** (`@folijs/react`): `FoliToolbar` gets a Table menu (insert table dialog, rows, columns, merge, split, header row, delete), a table style box, a cell shading menu and a Picture… dialog (insert from a file with alt text; edit a picture's alt text and size); `FoliEditor` and `FoliCanvas` take `upload` and `resource` props, `FoliToolbar` `upload`. Keyboard-usable and axe-clean in Chromium, Firefox and WebKit.
  - **DOCX** (`@folijs/docx`): tables read into the model and written back (unchanged ones as written, changed ones child by child; tracked row changes); inline (`wp:inline`) and floating (`wp:anchor`) pictures read as picture nodes with their images as resources, written back byte for byte when unchanged, new images as media parts from `data:` URLs or `ExportOptions.resource`; `packageImages(pkg)` gives the view URLs for a package's images; `report.picturesWithoutAlt`. Word opens the corpus's tables and pictures exported unchanged and edited.

  0.4.0 cannot read documents saved by 0.5.0 (schema v4). Known limits are in [Known limitations](https://github.com/josep-audenis/foli/blob/main/docs/limitations.md) (tables and pictures sections).

  Changed behaviour (pre-1.0 minor):
  - `.docx` tables and drawings that imported as `opaqueBlock` and `opaqueInline` now import as `table` and `picture` nodes; a v3 document's opaque tables stay opaque until the `.docx` is imported again.
  - `exportDocx` needs the bytes of a picture added since import: a `data:` URL resource or `ExportOptions.resource(key, resource)`; without them it throws a `DocxError` (never drops the picture).
  - The editor's pages are `position: relative; isolation: isolate; display: flow-root` (pictures behind and in front of text are positioned against them; a floating picture past the page's text makes the page taller).
  - Inserting or deleting a table while tracking is recorded as tracked rows (0.4.0 did not make the edit), and `deleteComment` and `deleteAllComments` remove comments anchored in tables (0.4.0 kept them: tables were opaque).
  - `FoliToolbar` shows the Table menu, table style box, cell shading menu and Picture… button.

### Patch Changes

- Updated dependencies [18f838a]
  - @folijs/core@0.5.0
  - @folijs/view@0.5.0

## 0.4.0

### Minor Changes

- e2a6e23: Review as in Word: tracked changes recorded, shown, accepted and rejected; comments written, answered and resolved; both round-trip with Word.
  - **Tracked changes** (`@folijs/core`): with tracking on (`createEditor({ author, trackChanges })`, `editor.commands.setTrackChanges`), every edit is recorded as Word records it: what is removed stays marked deleted, what is added is marked inserted, paragraph marks removed or added are recorded on the paragraph, formatting changes keep the properties from before the first change (`formatChange`), and deleting your own insertion removes it. Commands need no tracking code: the editor rebuilds each transaction it dispatches (`trackTransaction`). Accept and reject (`acceptChange`, `rejectChange` at the caret or in the selection, `acceptAllChanges(author?)`, `rejectAllChanges(author?)`, `nextChange`, `previousChange`, `trackedChanges(doc)`), each its own undo step; both ends of a move together. A property test checks that accepting everything gives the same document as the edits made untracked and rejecting everything gives the original.
  - **Comments** (`@folijs/core`): `addComment`, `replyToComment`, `editComment`, `resolveComment`, `deleteComment`, `deleteAllComments`, with Word's anchors; comment changes are part of undo history (`CommentStep`); a comment whose text is deleted with its reference goes with it.
  - **Review view** (`@folijs/core` state, drawn by `@folijs/view`): tracked changes shown as all markup (author colors, a bar beside changed paragraphs), simple markup or no markup while editing (`setReviewView`, `createEditor({ reviewView })`); while tracking, or where it is hidden, Backspace and Delete step over deleted text; the caret never goes into hidden text.
  - **React** (`@folijs/react`): a review group in `FoliToolbar` (New comment, Track changes, Show changes as, previous and next change, Accept, Reject, Accept all, Reject all); `FoliComments`, a comments pane beside the pages (threads level with their text; reply, edit, resolve, delete), shown by `FoliEditor` while the document has comments (`comments` prop); `FoliEditor` props `author`, `trackChanges`, `reviewView`.
  - **DOCX** (`@folijs/docx`): `DocxImport.trackRevisions` and `exportDocx(document, package?, { trackRevisions })` read and write Word's tracking setting. Checked with Word on the corpus: files with changes and comments made in Foli open without a repair prompt with those changes, authors and threads; Word's accepted and rejected text equals Foli's (case aside; table paragraphs, fields and content controls aside; one corpus document, with a content control around paragraphs, not compared); Foli reads Word's own changes and replies back.

  No document format change (schema 3): 0.3.0 and 0.4.0 read each other's documents. Known limits are in [Known limitations](https://github.com/josep-audenis/foli/blob/main/docs/limitations.md) (tables are not tracked yet; dates are written in UTC).

  Changed behaviour (pre-1.0 minor):
  - A paragraph left with nothing by a join or by a deletion from its start is removed whole: the next paragraph keeps its own properties (before, the merged paragraph took the first one's).
  - `closeHistory` makes a transaction an undo step of its own on both sides: typing right after a paste, cut or drop is now its own step.
  - `FoliToolbar` shows a review group by default (Track changes, Show changes as, previous and next change, Accept, Reject, Accept all, Reject all); New comment only with its new `comments` prop (`FoliEditor` passes it).
  - Tracked changes in markup are drawn in each author's color (was one fixed red), with a bar beside changed paragraphs; commented text carries `data-foli-comments`.
  - `withEnvelope` ignores comments: change them with `setComments` (or the comment commands).
  - `FoliEditor` puts the canvas inside a `.foli-editor-body` element (beside the comments pane): CSS that relied on `.foli-canvas` being a direct child of the editor's parent needs updating.
  - Imported `w:rPrChange` properties are in canonical form (default attributes left out); inserted and deleted text in `renderDocument` and the editor is titled "Inserted by …" / "Deleted by …".

### Patch Changes

- Updated dependencies [e2a6e23]
  - @folijs/core@0.4.0
  - @folijs/view@0.4.0

## 0.3.0

### Minor Changes

- 8da5b98: Word documents (schema v3): Foli opens a `.docx`, shows it with the file's own styles on real pages, edits it, and saves it back without losing what it does not edit.
  - **Model** (`@folijs/core`, schema v3, Word-shaped): paragraph properties as attributes (style, justification, indentation, spacing, keep and widow rules, page break before, outline level, numbering, tab stops, borders, shading); run properties as marks (character style, bold, italic, underline styles, strike, font, size, color, highlight, shading, vertical alignment, caps); headings as Word's heading styles; lists as Word's numbering (formats, starts, restarts, levels, legal numbering); sections with their own page size, orientation and margins; styles with `basedOn`, document defaults and the theme in the envelope; tracked insertions and deletions and comment anchors, with the comments; content the model does not hold kept as opaque nodes. Effective formatting and list numbers resolved as Word resolves them. Documents saved by 0.1.0 and 0.2.0 load through a migration without content loss.
  - **DOCX** (`@folijs/docx`, new; browser, worker and Node, no third-party dependencies): `importDocx` to schema v3 with a report of what stayed opaque; `exportDocx` rewriting only the parts the editor owns, so a document saved without edits is the original under a canonical comparison, and parts the editor does not own are written back byte for byte. Checked with Word: every corpus document, exported unchanged and edited, opens without a repair prompt.
  - **View** (`@folijs/view`): `renderDocument` lays a document out read-only on Word-like pages (tracked changes as markup or final); `EditorView` edits on the same pages, each section on pages of its own size and margins, and prints one sheet per page with each section's size. A font the machine lacks falls back to a metric-compatible substitute when one is installed (Carlito, Caladea, Liberation…).
  - **React** (`@folijs/react`): `FoliEditor` and `useFoliEditor` take a document of any version and edit and report it as v3; the toolbar has a style box (the document's paragraph styles, headings included), font, size, line spacing and a page break, with Word-numbered bulleted and numbered lists.
  - **Fidelity with Word** (corpus of five Word-written documents; `corpus/README.md`): 106 of 106 paragraphs start on Word's page and 103 on Word's line; pages scored against Word's PDF at 0.544.

  Known risks, besides those of 0.2.0 (manual IME, screen-reader and real-paste checks not run): headers, footers, footnotes and floating pictures are kept and exported but not shown; tables are shown from their XML but are not editable or split across pages; page setups and section breaks cannot be edited yet; tracked changes are shown but not recorded, accepted or rejected (Phase 9). See [Known limitations](https://github.com/josep-audenis/foli/blob/main/docs/limitations.md).

  Breaking (pre-1.0 minor): upgrade every app that reads your documents before saving with 0.3.0, since 0.2.0 cannot read version 3.
  - Documents persist as v3: `FoliChange.document`, `getDocument()` and `useFoliEditor` give v3; `createEditor`, `setDocument` and `FoliEditor`'s `initialContent` take a document of any version (`EditorDocument`) and migrate it.
  - Names: schema v3 takes the plain ones (`FoliDocument`, `parseDocument`, `parseContent`, `schema`, `SCHEMA_VERSION` 3). `createDocument(content?, section?)` makes a v3 document: its content is v3 and its second argument a section in twips (0.2.0's took v2 content and settings in millimetres; both still type-check, so a 0.2.0 call such as `createDocument(htmlToDoc(html))` fails in `createEditor` or gives a wrong page size). v2's are `FoliDocumentV2` and `parseContentV2`, and `htmlToDoc` still returns v2 content; v2's `schema`, `parseDocument` and `SCHEMA_VERSION` are no longer exported (`parseDocument` reads v1 and v2 documents and migrates them). `MARK_TYPES`, `HEADING_LEVELS` and the JSON types such as `DocJSON` still describe v2.
  - Marks follow Word: text color is the `color` mark (`value`), and `highlight` takes a Word color name (the palette is Word's); there is no `textColor` mark. Use `setTextColor`, `setHighlight` and `colorAt(state, "textColor" | "highlight")` rather than `toggleMark` or `isMarkActive` with these marks.
  - Links: `parseDocument` keeps any link target a file has (a `.docx` may hold `file:` links, say), where 0.2.0 rejected unsafe ones. Foli's view only makes a link of a safe target (`isSafeHref`); check it too wherever you turn a document's links into HTML yourself. Commands still refuse an unsafe href.
  - Keyboard: Tab types a tab outside lists, as in Word (in 0.2.0 it moved the focus); Escape, then Tab, moves the focus out of the editor.
  - Lists: `toggleList(kind)` and `wrapInList(kind)` take no attributes; `splitListItem`, `sinkListItem`, `liftListItem` and `liftListItemAtStart` are commands, not factories.
  - On a state without a v3 envelope, `setBlockType` and the list and format commands do not apply.
  - Removed: `insertHorizontalRule` (and `commands.insertHorizontalRule`), `listTypeAt`, the ¶, H1–H3 and rule toolbar buttons (the style box replaces them), and the CSS variables `--foli-font-family`, `--foli-font-size`, `--foli-line-height`, `--foli-link-color`, `--foli-marker-color`, `--foli-rule-color` and `--foli-rule-thickness` (the document's styles set them now).

### Patch Changes

- Updated dependencies [8da5b98]
  - @folijs/core@0.3.0
  - @folijs/view@0.3.0

## 0.2.0

### Minor Changes

- Rich content (schema v2): bulleted and numbered lists (nested, across pages), links, text color, highlight, alignment and horizontal rules, with toolbar controls and keyboard shortcuts; HTML paste from Word, Google Docs and web pages keeps them. Documents saved by 0.1.0 load unchanged; 0.1.0 cannot read documents saved by 0.2.0.

  Known risks, besides those of 0.1.0 (manual IME, screen-reader and real-paste checks not run): Word and Google Docs lists are read from hand-written fixtures; long documents made of lists miss the editing-speed targets (Enter near the top, first layout, full re-flow). See [Known limitations](https://github.com/josep-audenis/foli/blob/main/docs/limitations.md).

  Breaking (pre-1.0 minor): upgrade every app that reads your documents before saving with 0.2.0, since 0.1.0 cannot read version 2. `Transform.split(pos, after)` is now `split(pos, depth, typesAfter)` (`split(pos, 1, [after])`); `StepMap.side` is now `sides`; `MARK_TYPES` now lists every mark, `link`, `textColor` and `highlight` included (for attribute-free toggles use `SIMPLE_MARK_TYPES`); JSON no longer writes attributes equal to their default; `setBlockType` returns false when nothing changes, and `toggleMark` with invalid attributes returns false instead of throwing.

- 069f986: Alignment, colors and horizontal rules. Core: `setAlign`, `setTextColor`, `setHighlight` (null removes; at a caret, for the next typed text), `insertHorizontalRule`, `alignAt`, `colorAt`, `Transform.setBlockAttrs`, and `editor.commands` for each; typing over a selected rule replaces it with a paragraph, Enter adds one after it; arrow keys select a rule from the text beside it and leave it again (`arrowAcrossLeaf`). View: Up/Down onto a rule from a textblock's first or last line. React: toolbar alignment group, text color and highlight menu buttons (accessible menus, fixed palette), horizontal rule button; CSS variables `--foli-link-color`, `--foli-marker-color`, `--foli-rule-color`, `--foli-rule-thickness`; a rule is a taller box (easier to click) with its line in the middle.
- c0290aa: Links. Core: `setLink(href)`, `removeLink`, `insertLink(href, text?)`, `linkAt(state)`, `normalizeHref` (trim, `\` to `/`, spaces percent-encoded, `mailto:` for an email address and `https://` for a host name) and `autolinkHref`; the commands, the dialog and plain-text paste normalize the href, and every entry (including document load and paste) validates it, so unsafe protocols never apply; `editor.commands.setLink` and `removeLink`. Mod-K runs `openLinkEditor`, a request (`linkEditorRequest` transaction metadata, `requestsLinkEditor(tr)`) that a link UI answers. View: Ctrl+click (Cmd+click on Apple platforms) opens a link in a new tab with `noopener,noreferrer`; pasting plain text that is one URL makes a link (over selected text, links it), except paste as plain text; `view.paste(data, autolink?)`. React: a Link toolbar button (pressed in a link) and Mod-K open an accessible link dialog (URL field, Apply, Remove link, Cancel, Escape; an invalid URL is announced and not applied); new CSS variable `--foli-error-color`.
- ed66e43: List editing. Core: `toggleList`, `wrapInList`, `splitListItem`, `sinkListItem`, `liftListItem`, `liftListItemAtStart`, `listTypeAt` and `listKeymap()` (in every editor): Enter splits an item and leaves the list on an empty one, Tab and Shift+Tab nest and lift items (outside a list Tab is left to the browser), Backspace at an item's start lifts it, Ctrl/Cmd+Shift+7 and +8 toggle numbered and bulleted lists; `editor.commands.toggleList`, `wrapInList`, `indentListItem`, `outdentListItem`. Backspace after a list and Delete before one join into it; Delete at the end of a list item pulls in the next item's text (or what follows the list). Toggling a list off takes the selected items out of every list of that type they are in, leaving unselected items of outer lists; a numbered list split by lifting items goes on counting. Enter over a range across items deletes it, then splits. Each list change is its own undo step. View: Ctrl/Cmd+Shift+digit shortcuts work on every layout; `insertParagraph` and one-character delete inputs (keyboards without keydown) go through the same key bindings. React: toolbar buttons for bulleted and numbered lists (pressed inside one, disabled where no list can be made), decrease and increase indent.
- a034e62: The view renders document format v2: bulleted and numbered lists (nested, rebuilt on each page they are on, numbering continued across pages, no repeated marker on an item continued from the previous page), horizontal rules (a click selects one; shown with the class `foli-selected-node`, outlined by the default theme), links (`<a href>` that does not navigate on click), text color, highlight and alignment. Copy writes real nested lists.

### Patch Changes

- Updated dependencies [cb92eb4]
- Updated dependencies [069f986]
- Updated dependencies [c0290aa]
- Updated dependencies [ed66e43]
- Updated dependencies [ef157b2]
- Updated dependencies [f09aefe]
- Updated dependencies [a034e62]
  - @folijs/view@0.2.0
  - @folijs/core@0.2.0

## 0.1.0

### Minor Changes

- First release: a document editor for the web with its own editing engine, on real pages.
  - **Documents** (`@folijs/core`): a versioned JSON format (`schemaVersion: 1`) with page size and margins in millimetres; `parseDocument` validates untrusted input and never drops document content silently. Schema v1: paragraphs, headings 1–6, line breaks, page breaks; bold, italic, underline, strikethrough.
  - **Engine** (`@folijs/core`): immutable state, steps and transactions, undo/redo history, commands, key bindings, a headless `createEditor`. No DOM.
  - **View** (`@folijs/view`): `EditorView` renders the document on A4 or Letter pages in one `contenteditable` host. Paragraphs split across pages at a line, with widow/orphan and keep-with-next rules, explicit page breaks, incremental reflow, and print with one sheet per page (PDF output checked in Chromium). Typing, IME composition, copy, cut and paste (Foli JSON, HTML mapped to the schema, plain text), read-only mode, placeholder.
  - **React** (`@folijs/react`, React 18.2+ and 19): `FoliEditor` with a formatting toolbar and `onChange`; `useFoliEditor`, `FoliEditorProvider`, `FoliCanvas`, `FoliToolbar`, `useCurrentEditor`, `useEditorState`. Server rendering gives the editor's shell; the document appears on hydration. Default theme in `@folijs/react/styles.css` (CSS variables).

  Known risks: real IME and dead keys (Windows, macOS, Android, iOS input methods), NVDA and VoiceOver, macOS key bindings, spellcheck at a page break, and pastes from real Word, Google Docs and LibreOffice have not been checked by hand. Automated tests run in Chromium, Firefox and WebKit on Windows (IME only through Chromium's emulation, paste not in WebKit, no screen-reader tests); Safari on macOS and iOS is not tested. See [Known limitations](https://github.com/josep-audenis/foli/blob/main/docs/limitations.md).

### Patch Changes

- Updated dependencies
  - @folijs/core@0.1.0
  - @folijs/view@0.1.0
