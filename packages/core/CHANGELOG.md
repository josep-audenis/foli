# @folijs/core

## 1.12.0

### Patch Changes

- 6e68876: The resource URL check no longer embeds a placeholder `https://base.invalid/` URL, which supply-chain scanners reported as an external URL. Behaviour is unchanged.

## 1.11.0

### Minor Changes

- d6f6577: `insert` takes page numbers, date fields, tables of contents, captions, tables of figures,
  cross-references, column breaks, blank pages, text boxes, shapes and equations (their linear
  form), each a tracked insertion Word rejects; bookmarks, content controls and cover pages, and
  `fill_control`'s `addItem` and `properties`, untracked with `--untracked`. Core reads an
  equation's linear form with no DOM (`unicodeMathToOmml`, `LinearFormError`, re-exported by the
  view) and inserts an equation while tracking; `@folijs/docx` writes a tracked equation as Word
  does (its runs and structures marked) and reads Word's back as one change; the view shows a tracked
  equation as a change, and editing an equation while tracking is recorded.
- 1df4638: `move_block` (`session.moveBlock`) moves a block, or a heading with what is under it, before or
  after another block as a tracked move (Word's `w:moveFrom`, `w:moveTo`), through core's new
  `moveBlocks(from, to, at)`. `replace_text` takes `everywhere` (`replaceText(null, …)`: Word's
  Replace All over the body, headers, footers and notes), `matchCase` and `wholeWord`. The MCP
  server's `compare` compares two .docx files as Word's Compare, opening the result as a new
  document, and `save` takes `format` (`html`, `markdown`, `text`) for a copy beside the original.
  Fixes two files Word called damaged: a tracked move of a paragraph holding a footnote's or
  endnote's reference (now refused while tracking, the Outline view's Move Up and Down too), and a
  comparison whose deleted text referred to a note the revised document also has (it gets a copy). While tracking, a comment in moved text is anchored at both ends, the old end's a copy, as Word writes a move; core's `moveBlocksPlan` says why a move is refused, and the Outline view's Move Up and Down say it for a note.
- 4f6d814: Table Layout ▸ AutoFit ▸ AutoFit Contents fits the columns in Foli too (42.11), as Word does:
  each column as wide as its text unwrapped, narrowed toward its widest word when the table would
  not fit the text width, cell margins included. The view's new `storyView.fitColumns(tablePos)`
  measures them (the browsers' automatic table layout on a copy of the drawn table), and
  `autoFitTable("contents", widths)` sets the grid to them in one undo step; the cells keep no
  width of their own, as Word writes them. Without a view, or for a nested table, the grid stays.
- 8ea1509: Word's AutoFormat As You Type (38.5): `autoFormat()`, an opt-in plugin beside `wordKeymap()`.
  "1. ", "3) ", "a) ", "iv. " start a numbered list in that format, "* " and "- " a bulleted one,
  "---" (and `___` `===` `***` `~~~` `###`) then Enter a border under the paragraph, straight
  quotes become curly ones, (c), (r), (tm) and (e) their symbols, and hyphens between words a
  dash. Each is its own undo step after the typed character (an appended transaction setting
  `closeHistory` is now an event of its own in history), tracked while tracking. It reacts to
  `typedText`, which the view sets on what the keyboard types through `beforeinput`: IME
  composition, paste and other editors' steps never fire it. In a
  header, footer, note or text box being edited it is its own undo step too.
- 471e4f1: `setCellBorders(preset, pen, toggle)`: `toggle` false draws the edges named even where they are drawn already as the pen draws (Word's menu takes them off), as an agent's "these borders" needs (43.5).
- ff283c4: Charts and SmartArt are read (40.1, ADR-0022, schema 16): a `graphic` node, placed as a picture
  is (inline or floating, alt text, title), read-only. `@folijs/docx` reads a chart's cached values
  from its chart part (type, grouping, title, legend, categories, series, axes, data labels, colors
  and fonts from the theme) and SmartArt's cached drawing (`dsp:drawing`: its shapes and their
  text), and writes the drawing back as it was read, with only its frame, alt text and title
  changed; the chart and diagram parts are never touched, so a graphic is exported with its
  original package only (a copy of one is refused until 40.4 gives it parts of its own: Word does
  not open two drawings of one chart). Until 40.2 and 40.3 draw them, the view draws each as a placeholder of its
  size (its box, border and a chart's title), `role="img"` named by its alt text or title. The agent
  reads one as `[chart: …]` or `[SmartArt: …]`. A document holding one needs schema 16.
- fdc2c83: Compare (42.13), Word's Review ▸ Compare: `compareDocuments(original, revised, { author, date? })`
  returns the revised document with how its body differs from the original's as tracked changes
  (word-level insertions and deletions, paragraphs and table rows inserted or deleted, run and
  paragraph formatting changes), compared as if both documents' own changes were accepted.
  Accepting them all gives the revised body; rejecting them all gives the original's text,
  paragraphs and tables (not its section breaks, paragraph mark formatting, or the bookmarks,
  comment anchors and controls' ends of its deleted text). The work is bounded on huge or wholly
  different documents.

  Rejecting all changes no longer leaves an empty paragraph where two or more paragraphs were
  inserted at the end of the document or a cell, and accepting them removes an empty paragraph
  whose mark is deleted between tables that go whole.
- 08cb8d2: Commands for Word's Paragraph and Font dialogs: `setIndent`, `setParagraphFlags`,
  `setOutlineLevel`, `setCharacterSpacing` and `setRunEffects`; `setLineSpacing` takes Word's line
  rule (`"exact"`, `"atLeast"`) as a second argument. `paragraphFormatAt` and `runFormatAt` give
  what the whole selection shows, leaving out what it differs in.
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
- 5ba1a83: `exportHtml`, `exportMarkdown` and `exportText`: a document as an HTML page, as Markdown
  (CommonMark with GitHub's tables, strikethrough and footnotes, no raw HTML) or as plain text,
  without a DOM. Each returns `{ content, dropped }`, `dropped` naming what the document held that
  the format cannot (`ExportLoss`). Headings, lists (Word's numbers kept where a list cannot show
  them), tables with merged cells, links, bookmarks, emphasis, pictures (from the resource's or the
  app's URL, `picture`), footnotes and endnotes; tracked changes as accepted, rejected or (HTML)
  shown; comments on request (`comments`). The view's Symbol and Wingdings bullets now come from
  core.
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
- fbac863: Hyphenation and language everywhere (42.7). `renderDocument` hyphenates headers, footers and
  notes as the body when the document's Automatic hyphenation is on (Don't hyphenate stays), and
  takes `lang`: the language of text the document gives none, written on its container unless it
  has one (the document's default language first). `exportPdf` takes `lang` too, else the page's
  `navigator.language`, so text with no language is hyphenated there as in the editor. HTML export
  writes `lang`: the document's on `<html>`, a paragraph's or run's own where it differs (a run
  wholly East Asian or complex script its script's).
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
- 357aa28: The language at the caret by script (42.8): `languageAt` reads the language of the script of the
  character at the caret (or of the selection's first letter), `w:eastAsia` for East Asian text,
  `w:bidi` for complex script, else `w:val`, as Word's status bar and Language dialog show it. The
  view's `lang` on a run wholly East Asian or complex script is that script's language.
- d7ecc0c: A document's languages (schema 15, ADR-0021). Core: run marks `lang` (`value`, `eastAsia`,
  `bidi`: Word's `w:lang` for Latin, East Asian and complex-script text) and `noProof` (do not
  check spelling or grammar) in runs, paragraph marks, styles, levels and the defaults;
  `RunFormat.lang` and `RunFormat.noProof` resolved from the defaults, the styles and the run. A
  document that says schema 14 or less holding them is refused; one saved before has the
  `w:lang` and `w:noProof` its kept XML says adopted, so export writes them as they were and
  never twice. Ctrl+Space (`clearFormatting()`) now takes `noProof` off and keeps the language;
  Clear All Formatting takes both off, as Word 16. `@folijs/docx` reads and writes `w:lang` and
  `w:noProof`; Word's files now import as schema 15. View: each run and paragraph carries `lang`
  (its Latin language, a BCP 47 tag; a paragraph its style's), and text not to be checked
  `spellcheck="false"`, so screen readers read each part in its language and browsers that pick a
  dictionary by `lang` check it in that one.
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
- ff57a9f: Line numbers: a section's `lineNumbers` drawn in the left margin of its pages (view, print,
  `exportPdf`); a paragraph's `suppressLineNumbers` (schema 9) read and written, in
  `setParagraphFlags` and the Paragraph dialog; `toolbarItems.lineNumbers` (Layout ▸ Line Numbers
  and Word's Line Numbers dialog). New strings: "Line Numbers", "Line numbers", the menu's and the
  dialog's, "Formatting exceptions", "Suppress line numbers".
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
- 991270c: The Outline view's Move Up and Move Down while tracking record a move, as Word does (42.9):
  the text and paragraph marks at both ends carry one move name (a paragraph mark's
  `revision.insertion.move` / `revision.deletion.move`), accepting or rejecting either end
  resolves the whole move, and @folijs/docx writes it as `w:moveFrom`/`w:moveTo` with their
  `w:moveFromRangeStart`/`End` and `w:moveToRangeStart`/`End`, reading a moved paragraph mark back
  under its move.
- 82dde28: Word's Outline view. Core: `outlineItems`, `outlineLevelAt`, and the commands
  `changeOutlineLevel` (Promote, Demote: Heading 1 to 9 or the outline level), `demoteToBodyText`
  and `moveOutlineItem` (a heading with what it holds), one undo step each; `"outline"` is one of
  `viewLayout`'s values (a view asked for it draws the pages). React: `FoliOutline`, the body as a
  tree with collapse, expand, Show Level, Promote, Demote, Move Up and Down and Word's Alt+Shift
  keys; `FoliEditor` shows it in place of the pages in the outline layout. New messages:
  `outlineMessages`. Read Mode no longer turns back to the caret after a change or Select All.
- efe548d: Page decoration (schema 9): the page color (`settings.background`, Word's `w:background`) and a
  section's page borders and line numbers (`pageBorders`, `lineNumbers`) in the model, read from
  and written to `.docx` (unchanged parts byte for byte); the color and the borders drawn on the
  pages, in print and in `exportPdf` (line numbers are not drawn yet).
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
- 8c2c325: `nextChange` / `previousChange` no longer stop for good at an inserted or deleted paragraph mark:
  they go on to the change after it. New commands for Word's Review buttons: `acceptChangeAndNext`,
  `rejectChangeAndNext` (resolve, then select the next change, in one undo step),
  `nextChangeWrapping`, `previousChangeWrapping` (on from the first or last change past the end),
  and the `revealSelection` meta they set.
- ad79292: `view.rulerGeometry()` (and `editor.storyView.rulerGeometry`): where a ruler's parts are on the
  screen for the caret, in client px at any zoom: its page and margins, its paragraph's indents
  and tab stops, and the columns of the table it is in (`RulerGeometry`, in core).
- a038f56: Word's View tab's Ruler: `toggleRuler`, `setRulerShown` and `rulerShown` in core (a setting, no
  undo step), `toolbarItems.ruler` in the ribbon's View tab (kept on a comment-only toolbar), and
  `FoliEditor` drawing both rulers while it is on (`ruler` turns it on at first, `ruler={false}`
  never draws them).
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
- 78a067b: A selected shape is moved by dragging, turned by its handle, adjusted by its yellow handles and
  written in by typing on it; the arrow keys move any selected floating object. `moveObject`,
  `NUDGE`, `setShapeAdjust` and `addShapeText` (core).
- bc067cd: Insert ▸ Shapes: `insertShape` (core), drawing a shape by dragging on the page with Shift for its
  proportions (`EditorView.drawShape`, `storyView.drawShape`), shapes selected and resized as
  pictures are, `SHAPE_GALLERY` and `shapePreview` (view), and the ribbon's Shapes gallery
  (`toolbarItems.shapes`).
- 6e42cbc: Shapes in the model (schema 11, ADR-0017): a `shape` node, a floating anchor like a picture,
  with DrawingML's geometry (a preset with its adjust values, or a custom geometry's paths), turn,
  flips, fill or gradient, line with dashes and arrow ends, and text as a story of kind `textBox`.
  `@folijs/docx` reads Word's shapes (a theme's style as plain colors) and writes them back:
  unchanged byte for byte, a changed one into its own drawing, a new one as DrawingML. Layout
  Options, Size and Arrange work on shapes. Documents with shapes need this release to be read.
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
- a254f86: Text boxes in the model (schema 10, ADR-0016): a `textBox` node, a floating anchor like a
  picture (size, position, wrapping, fill, line, insets), its text a story of kind `textBox`
  that goes with it. `@folijs/docx` reads Word's DrawingML and VML text boxes and writes them
  back: unchanged byte for byte, edited text into both copies, a changed box into its drawing in
  place. A picture whose position or wrapping changed is now written into its own drawing too,
  keeping its effects and ids. Documents with text boxes need this release to be read.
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

### Patch Changes

- 2e119e5: `format_text` and `format_paragraph` take the Font and Paragraph dialogs' options, each a tracked
  formatting change (Word's `w:rPrChange`, `w:pPrChange`): underline styles, `script`,
  `doubleStrike`, `caps`, `smallCaps`, `hidden`, `spacing`, `position`, `language`, `noProof`,
  `case` (a tracked deletion and insertion) and `clear`; `indentLeft`, `indentRight`, `firstLine`,
  `lineSpacing` exactly and at least, `keepWithNext`, `keepLines`, `widowControl`,
  `pageBreakBefore`, `contextualSpacing`, `suppressLineNumbers`, `noHyphenation`, `outlineLevel`,
  `tabs`, `borders` and `shading`. `read` with `formatting` shows them.
- 1b13ebc: Headers, footers, notes and comments for an agent (43.6). `page_setup` (`pageSetup`) adds a
  header or footer where a section shows none (`header`, `footer` with `variant`), makes a
  section's its own (`linked: false`), and turns on a different first page as a tracked change
  (`differentFirstPage`); linking to the previous section, different odd and even pages, note
  options (`notes`) and `convertNotes` are untracked, behind `untracked` / `--untracked`. `read`
  with `notes` reads the footnotes' and endnotes' text, with handles `n1`… the text tools edit as
  tracked changes; `replace_text` with `find: ""` fills an empty paragraph. `comment` takes an
  `action`: `list` (threads, authors, dates, resolved), `reply`, `edit`, `resolve`, `reopen`,
  `delete`; another author's comment is edited or deleted only by a session that reviews changes
  (`--review`). The session's `comments`, `replyToComment`, `editComment`, `resolveComment` and
  `deleteComment`, also in code mode. `@folijs/docx` writes `w:titlePg w:val="0"` in a tracked
  page setup that turned a different first page on, as Word does, so rejecting it turns it off. It also writes them off in a change
  read from a file. `@folijs/core`: a later page setup change on a section already changed keeps
  the setup first recorded under the latest author, as Word does.
- 78031d1: Word's equations (OMML) are drawn as MathML by the browser: on the editing pages, in
  `renderDocument`'s pages, in print and in `exportPdf`, a display equation centered on its own
  line; a press beside one puts the caret before or after it. Find sees an equation's characters.
- `setShapeAdjust` refuses an adjust value the shape's preset does not have, and writes the
  preset's other values at their defaults (`PRESET_ADJUSTS`, `shapeAdjustNames`): Word could not
  open a shape that named an unknown value, or gave one of a preset's several and not the others.
- 7ad9aaf: Theme colors with a shade (`a:shade`, and `a:tint` likewise) are read as Word draws them, in
  linear light; new shapes' lines and the shape styles' are shaded so too.
- 68e5205: Insert ▸ Table: Word's grid picker (ten columns by eight rows of squares, those up to the
  pointer or the focus lit, the size shown above them) before Insert table… in the Table menu; a
  press inserts that table, one undo step. New messages: `Insert Table`, `{columns}x{rows} Table`.
  Core's `insertPageBreak` and `insertColumnBreak` no longer apply in a table's cell, where Foli's
  model holds none (the document then failed `parseDocument`); the toolbar's Page break is disabled
  there, and the agent's `insert` of a page break in a cell is refused with where one goes.
- d80857e: A table inserted in a document without Word's Normal Table style (as `createDocument()`'s) has
  Word's cell margins, 0.19 cm left and right, in Foli and in Word (42.17): adding a gallery table
  style such as Table Grid also adds Word's Normal Table and bases the style on it, in the same
  undo step. Table Properties' Cell Margins show the margins the table is drawn with (none is 0),
  no longer 0.19 cm for a table drawn without any.

## 1.10.0

### Minor Changes

- bfe5241: `commentMentions(comment)` lists the people a comment tags (`@` text linked to `mailto:`, as
  Word writes mentions), `mentionText(person)` writes one.
- 2896964: Comment-only mode: `commentOnly({ author? })`, a plugin that lets a user comment, reply, resolve and delete
  comments but refuses every other local change, and `onlyCommentSteps(doc, steps, { author? })`, its check.

## 1.9.0

No changes in this release.

## 1.8.1

### Patch Changes

- cbfe172: Collaboration: a client no longer ends with a mark the authority does not have. Taking back an unconfirmed mark step over text partly marked already (two people bolding overlapping text) left the mark on the part of a text node that started before the step.

## 1.8.0

### Minor Changes

- 27ff32e: `receiveBroadcast(state, broadcast)` takes a collaboration broadcast as received and checks it against the editor's version: it applies the part the editor lacks, says `had` for a duplicate and `gap` for one from later, instead of applying it at the wrong version. `receiveTransaction` takes the broadcast's version as an optional fourth argument and throws a `RangeError` naming both versions when it does not fit.
- 04bf62f: `editor.reconfigure({ plugins })` replaces an editor's plugins in place, keeping the document, the selection, undo history and the state of the plugins in both lists; open stories' editors and `editor.commands` follow. React's `plugins` prop now follows changes through it instead of warning (`extensions` are still read once). `useCommand(name)` no longer throws for a command the editor does not have: it is disabled until a plugin gives it (a plugin the parent adds in the same render), and a removed plugin's command goes with it. Starting or leaving a shared session no longer needs a new editor.

## 1.7.0

### Minor Changes

- aaae3e0: `acceptChangesById(ids)` and `rejectChangesById(ids)` (23.8): accept or reject the tracked changes with these ids (`Change.id`) and only those, with a tracked move's other end.
- d4b4d41: While tracking, a table's style, header rows and cells' shading are tracked formatting changes (23.2), as Word records them (`w:tblPrChange`, `w:trPrChange`, `w:tcPrChange`): a `formatChange` on tables, rows and cells (schema 8), listed by `trackedChanges` as `tableFormatting` and accepted or rejected like the others. `setTableStyle`, `setCellShading` and `toggleHeaderRow` now apply while tracking. A link added, changed or taken off while tracking (`setLink`, `removeLink`) is the text deleted and inserted again with the link, so rejecting it takes the link back too (before, the link itself was not tracked). Column commands, merging and splitting cells and column widths are still refused while tracking.

## 1.6.0

### Minor Changes

- 70f9683: The collaboration client (22.7, ADR-0012): `collab({ version, clientID })`, a plugin for `createEditor`, with `sendableSteps(state)`, `receiveTransaction(state, steps, clientIDs)` and `getVersion(state)`. An authority (`@folijs/collab`) orders every step; each editor keeps its unconfirmed steps and rebases them over what it receives (mirrored maps), envelope changes merged entry by entry. Received steps are not undoable: undo takes back only the user's own changes, mapped over everyone else's. A property test runs 2 to 5 clients making random edits (text, marks, lists, styles, tables, comments, tracking, a header, notes, undo) with messages delayed and reordered: 1000 runs end with identical documents the schema accepts (a heavier run found one rare divergence, a known limit: limitations.md).
- 74c437a: Envelope changes are steps (22.3, ADR-0012): `withEnvelope` keeps its signature and makes an `EnvelopeStep` for each entry of the envelope it changes (one style, numbering definition, resource, control's properties or setting; the section, defaults and theme whole), with the value before and after. They travel as JSON to other editors, a transaction whose step no longer finds its `before` is refused, and **undo now takes a style, list definition, resource or control added with an edit back with it** (before, it stayed). The tracking switch is the document's: `settings.trackRevisions` (schema 7, `SCHEMA_VERSION` is 7), written by `setTrackChanges` (kept out of undo) and read by the editor (its `trackChanges` option holds while the document says nothing) and by `exportDocx` when no `trackRevisions` option is given; `importDocx` puts it in for a Word file that tracks changes. A document holding it is saved as schema 7, which 1.5 and earlier refuse; others keep the lowest schema their content needs (5 or 6).
- 42fae0f: The `remote` transaction meta (22.6, ADR-0012): a transaction of steps another editor made, received as they are, is kept out of history and tracking (`tr.addToHistory` is false for it), the locked content controls' filter lets it through, and the comments, controls and notes plugins append nothing to it (the sender already sent what they appended). Ids new revisions, comments, notes, controls, list definitions and generated bookmarks take can be kept apart between editors of one document (22.5, by the collab plugin's client id); a single editor's are as before.
- fdd1ea8: Steps have a JSON form (22.2): `step.toJSON()` and `Step.fromJSON(schema, json)` for every step of `@folijs/core` (`ReplaceStep`, `ReplaceAroundStep`, `AddMarkStep`, `RemoveMarkStep`, `NodeMarkupStep`, `NodeMarkupBatchStep`, `CommentStep`, `EnvelopeStep`, `StoryStep`), and `Step.jsonID(stepType, parse)` for an extension's own. `fromJSON` reads untrusted input (it is what collaboration reads from the network): an unknown step type or key, a position that is not a non-negative integer, a slice, mark, attribute, comment, story or envelope value the schema refuses throws `FoliDocumentError` with the JSON path. `Schema.sliceFromJSON` takes a `gap` position, where a gap replace's slice may hold an unfilled wrapper.
- fb9277f: An edit inside a header, footer or note is now a `StoryEditStep` of the story's own steps (22.4, ADR-0012) instead of a `StoryStep` replacing the story whole: two edits of one story map over each other as edits of the body do, an undo maps over a change of its story made outside history instead of being dropped, and an open story editor keeps its caret where it was when another editor's edit of the story arrives. `StoryStep` stays for creating, removing and replacing a story.
- eb3818a: Presence (22.9): `presenceMessage`, `receivePresence`, `removePresence` and `presence(state)` in `@folijs/core` carry who else edits the document, in what colour and where (their selection mapped through every change, nothing in the document or its undo); `EditorView` marks their selections with the CSS Custom Highlight API and draws their caret and name over the page. Body only for now.

## 1.5.0

### Patch Changes

- 084bac7: What cost a model retries: find (the editor's and the agent's) looks through soft hyphens and zero-width spaces and takes a non-breaking hyphen as `-`; an agent refusal quotes invisible and look-alike characters escaped (`‑`) and never cuts a surrogate pair; `read` gives a table cell's grid column, the columns a merged cell spans and a vertical merge, and a table's grid columns. In the MCP server: a result over 200 000 characters is cut at a block's end and keeps its `(more: …)` line; `null` for an argument that may be left out is taken as leaving it out; a save the system refuses (a file open in Word) says so; a request that is not JSON-RPC 2.0 is answered with its id; `console.log` goes to stderr, never into the protocol.
- d05fc3e: Smaller fixes from the audit of 1.4.0: a new tracked change no longer reuses a table row's revision id (a duplicate `w:id` on export); a `MERGEFIELD` with a date picture (`\@`) reads ISO dates only (a space for the `T` too), not what `Date.parse` guesses (`"12"` was 2001-12-01; `2024-3-5` now shows as written), and a value that is no real day shows as written instead of `NaN`; `SEQ \r` with no number counts on instead of restarting at 0; roman, letter and ordinal numbers of fractions show their digits, and negative ordinals take their size's suffix (`-1st`); a reply whose parent is missing can be resolved; a string `schemaVersion` gets a message saying it must be a number.
- 125371e: A date content control reads typed text with a linear matcher instead of a regular expression built from its format: a hostile format (`hdhdhdhdhdhd`) no longer hangs the editor for seconds on one keystroke.
- 836abd3: Comments that repeat an id (`1, 1, 2`, as 1.4 imported a damaged `.docx`) are each given an id of their own when a document is read (`parseDocument`, so also `importDocx`, `createEditor` and paste): the first keeps it, each later one gets a fresh id with its anchors. Before, editing or resolving one by id changed the other. A reply to a repeated id stays the first's.
- 7cd3e1e: Smaller fixes from the audit of 1.4.0 in the view: `w:widowControl="0"` is honoured by the editor's pages and `renderDocument` (a paragraph splits at any line), and core resolves a `widowControl` set nowhere as on, as Word does; Ctrl+click (Cmd+click) on a link to a bookmark, a table of contents' entry (`HYPERLINK \l`) or a cross-reference with `\h` goes to the bookmark; a `beforeinput` the view does not carry out (`formatJustifyCenter`, `insertTranspose`…) is said once in the console instead of dropped silently, and `formatIndent`, `formatOutdent` and `insertFromYank` are carried out; a header or footer whose view fails to open leaves the body editable; a render that throws draws everything again next time; a drop-down's option ids are unique per view; `renderDocument`'s print rules apply to its own pages only; an editor inside a shadow root reads its focus and selection there (Chromium, Firefox; not WebKit, see limitations).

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
- 989af53: Schema 6: a picture's `rotation` (60 000ths of a degree) and `crop` (`left`, `top`, `right`,
  `bottom`, 1000ths of a percent), read from `.docx`, drawn and written back. Documents are saved
  with the lowest schema their content needs: one without a rotated or cropped picture still says
  5, which 1.0 to 1.3 read; one with them says 6, which they refuse (as a newer document).
  `SCHEMA_VERSION` is 6 and `FoliDocument["schemaVersion"]` is `5 | 6`.
- fce706b: Autofit tables widen a column for content that cannot break (a long word, a picture), as Word
  does, keeping Word's saved widths otherwise, the same on every page a table goes over; fixed
  tables keep their grid. The Table menu has Column width… (`"columnWidth"` dialog) to set the
  selection's column width from the keyboard; core's `columnAt(state)` gives that column and the
  widths it may take. New toolbar strings: "Column width…", "Column width", "Column width (cm)",
  "Enter a width in cm from {min} to {max}.", "This column cannot be made wider or narrower.".

### Patch Changes

- 06fb3e1: The replace algorithm, step maps, steps, structure checks, selections, transactions and history
  helpers are rewritten as Foli's own code, with the same API and saved format. One edge case
  changes: a structure step (split, join, wrap, lift) mapped onto a range that starts inside a text
  node now fails instead of deleting the rest of that text.
  `addMark` also joins the removal of marks the new mark excludes into one step per mark over
  consecutive text (it made one per text node before); the document is the same.
- e13f0ef: Deleting a whole paragraph you inserted yourself while tracking changes now removes it without a trace, at the end of the document or of a cell too (several together included). Before, when the deletion ended at that paragraph's end, the paragraph after it took its "inserted" mark, and rejecting every change then joined that paragraph with the next one. `@folijs/agent` met it as an insert followed by `deleteBlock`.

## 1.3.0

### Minor Changes

- 753b774: A hint: `view.hint(target, { ms })` and core's `hint(editor, target, options)` scroll to a range and mark it for a few seconds (`::highlight(foli-hint)`), then let the mark fade, without changing the document, the selection, undo or the focus. The range follows edits made while it shows. A point shows its paragraph; a header's, footer's or note's range marks its drawn copies; core's `hint` also takes `{ bookmark }`. `StoryView.hint` is optional.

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

## 1.2.0

### Minor Changes

- fc6fdb8: `updateFields` takes `maxWritten`: the most characters the new results may hold together, a table of contents built again included. Past it nothing is changed and it throws a `RangeError`. For documents from someone else, whose fields (a long date picture, a bookmark referred to many times, a merge value in many fields) can write far more than the document holds.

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

## 1.1.0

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

- 0cb49e7: Commands and keymaps (ADR-0008):
  - Plugins add named commands: `PluginSpec.commands` maps names to command factories
    (`(...args) => Command`), run by `editor.commands.<name>(...args)` on the editor (and on a
    story's editor); `editor.run` and `editor.can` take the factory's command as before. Apps type
    them by augmenting the new `FoliCommands` interface (the type of `editor.commands`). A name
    taken twice, or by a built-in command, makes `createEditor` throw a `RangeError`.
  - A user keymap now overrides the keys the view handled before every keymap: Ctrl+Home and
    Ctrl+End (with Shift), F9, Alt+F9, Alt+Down, Ctrl+Alt+F, Ctrl+Alt+D, Shift+Alt+N, Ctrl+F,
    Ctrl+H, Ctrl+G, F3, Shift+F3 and Ctrl+Shift+F5 run after the user's plugins and before the
    built-in keymaps. A binding that returns true takes the key. The reserved keys (caret fixes at
    page splits, Escape out of a story, Tab after Escape, Ctrl+Shift+V, keys of a drag or a pop-up,
    keys while composing) stay the view's.
  - `keyName` names a letter or digit pressed with Alt (Option) by its physical key, as it already
    did with Mod: Option+Shift+N on macOS is `Alt-Shift-n`, not the character it types. A character
    typed with AltGr (Ctrl+Alt on Windows) is named by itself: AltGr+F types `[` on a Hungarian
    layout instead of inserting a footnote as Ctrl+Alt+F (a fix).
  - `docs/keyboard.md` lists every built-in key per platform (Windows and Linux, macOS), its
    command and whether a keymap can take it.

  New names: `FoliCommands`, `BuiltInCommands` (`@folijs/core`).
- 6e698b3: Custom nodes and marks (ADR-0008). An app declares its own types as an `Extension`
  (`{ name, nodes?, marks?, plugins? }`) named `<namespace>:<name>` (`acme:mention`): inline or block
  leaves with `text(attrs)`, the text they stand for, and marks. `createEditor({ extensions })`,
  `parseDocument(document, { extensions })` and `exportDocx(document, package, { extensions })` take
  them; they are stored as ordinary node and mark JSON and never change `schemaVersion`. Without its
  extension a custom type is never dropped: it loads as a foreign node or mark (attributes checked as
  plain JSON, at most 64 KiB), drawn as its type in brackets, and is saved back unchanged.
  - Find matches a custom node's text as one position (replace leaves it, `locked`); inserting or
    deleting one while tracking is a tracked change.
  - `@folijs/view` draws custom nodes as their text (`data-foli-custom`) until node views; plain text
    copies get their text, and a copy holding custom content carries its Foli JSON in the HTML too
    (`data-foli-clipboard`), so pasting in Firefox keeps it.
  - `@folijs/docx` writes a custom node as a locked plain text content control tagged `foli:` with
    its type and attributes (a block node around a paragraph), each run of a custom mark as a rich
    text control, and reads them back with or without the extension (a control holding anything
    more stays a content control). A tag over 255 characters throws a `DocxError`. Checked through Word 16 (open, edit, save, read back).
  - `NodeSpec` takes an optional `text(attrs)`. `parseContent(json, path?, fragment?)` becomes
    `parseContent(json, { path?, fragment?, extensions? })` (`ContentOptions`).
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
- f96c3dc: `Node.descendants`, `Node.nodesBetween` and `Fragment.nodesBetween` take a callback that returns
  nothing (`boolean | void`): TypeScript 5 refused one without a `return` (the decorations pattern
  of the extensions guide), as the callback was typed `boolean | undefined`.
- c9c227d: Pictures copied into another document bring their images: the copy carries the resources its
  pictures use (an image shown from a package part or an object URL as a `data:` URL), and the
  paste adds them to the target under keys of their own (the same image already there is reused).
  Before, the pictures pasted as empty boxes, or showed the target's image of the same key.
  A picture whose image cannot come (only a package part's name, or an object URL of the source
  page) is pasted without it, drawn as a box: a paste never names another package's part or a
  page's object URL.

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

## 0.2.0

### Minor Changes

- Rich content (schema v2): bulleted and numbered lists (nested, across pages), links, text color, highlight, alignment and horizontal rules, with toolbar controls and keyboard shortcuts; HTML paste from Word, Google Docs and web pages keeps them. Documents saved by 0.1.0 load unchanged; 0.1.0 cannot read documents saved by 0.2.0.

  Known risks, besides those of 0.1.0 (manual IME, screen-reader and real-paste checks not run): Word and Google Docs lists are read from hand-written fixtures; long documents made of lists miss the editing-speed targets (Enter near the top, first layout, full re-flow). See [Known limitations](https://github.com/josep-audenis/foli/blob/main/docs/limitations.md).

  Breaking (pre-1.0 minor): upgrade every app that reads your documents before saving with 0.2.0, since 0.1.0 cannot read version 2. `Transform.split(pos, after)` is now `split(pos, depth, typesAfter)` (`split(pos, 1, [after])`); `StepMap.side` is now `sides`; `MARK_TYPES` now lists every mark, `link`, `textColor` and `highlight` included (for attribute-free toggles use `SIMPLE_MARK_TYPES`); JSON no longer writes attributes equal to their default; `setBlockType` returns false when nothing changes, and `toggleMark` with invalid attributes returns false instead of throwing.

- 069f986: Alignment, colors and horizontal rules. Core: `setAlign`, `setTextColor`, `setHighlight` (null removes; at a caret, for the next typed text), `insertHorizontalRule`, `alignAt`, `colorAt`, `Transform.setBlockAttrs`, and `editor.commands` for each; typing over a selected rule replaces it with a paragraph, Enter adds one after it; arrow keys select a rule from the text beside it and leave it again (`arrowAcrossLeaf`). View: Up/Down onto a rule from a textblock's first or last line. React: toolbar alignment group, text color and highlight menu buttons (accessible menus, fixed palette), horizontal rule button; CSS variables `--foli-link-color`, `--foli-marker-color`, `--foli-rule-color`, `--foli-rule-thickness`; a rule is a taller box (easier to click) with its line in the middle.
- c0290aa: Links. Core: `setLink(href)`, `removeLink`, `insertLink(href, text?)`, `linkAt(state)`, `normalizeHref` (trim, `\` to `/`, spaces percent-encoded, `mailto:` for an email address and `https://` for a host name) and `autolinkHref`; the commands, the dialog and plain-text paste normalize the href, and every entry (including document load and paste) validates it, so unsafe protocols never apply; `editor.commands.setLink` and `removeLink`. Mod-K runs `openLinkEditor`, a request (`linkEditorRequest` transaction metadata, `requestsLinkEditor(tr)`) that a link UI answers. View: Ctrl+click (Cmd+click on Apple platforms) opens a link in a new tab with `noopener,noreferrer`; pasting plain text that is one URL makes a link (over selected text, links it), except paste as plain text; `view.paste(data, autolink?)`. React: a Link toolbar button (pressed in a link) and Mod-K open an accessible link dialog (URL field, Apply, Remove link, Cancel, Escape; an invalid URL is announced and not applied); new CSS variable `--foli-error-color`.
- ed66e43: List editing. Core: `toggleList`, `wrapInList`, `splitListItem`, `sinkListItem`, `liftListItem`, `liftListItemAtStart`, `listTypeAt` and `listKeymap()` (in every editor): Enter splits an item and leaves the list on an empty one, Tab and Shift+Tab nest and lift items (outside a list Tab is left to the browser), Backspace at an item's start lifts it, Ctrl/Cmd+Shift+7 and +8 toggle numbered and bulleted lists; `editor.commands.toggleList`, `wrapInList`, `indentListItem`, `outdentListItem`. Backspace after a list and Delete before one join into it; Delete at the end of a list item pulls in the next item's text (or what follows the list). Toggling a list off takes the selected items out of every list of that type they are in, leaving unselected items of outer lists; a numbered list split by lifting items goes on counting. Enter over a range across items deletes it, then splits. Each list change is its own undo step. View: Ctrl/Cmd+Shift+digit shortcuts work on every layout; `insertParagraph` and one-character delete inputs (keyboards without keydown) go through the same key bindings. React: toolbar buttons for bulleted and numbered lists (pressed inside one, disabled where no list can be made), decrease and increase indent.
- ef157b2: Document format v2 (`schemaVersion: 2`): bullet and ordered lists (`bulletList`, `orderedList` with `start`, `listItem`), `horizontalRule`, `align` on paragraphs and headings (`start`, `center`, `end`, `justify`; changing a block's type keeps it), and the marks `link` (`href` limited to relative URLs and http, https, mailto, tel: see `isSafeHref`), `textColor` and `highlight` (lowercase `#rrggbb`: see `isColor`). Documents saved by 0.1.0 (v1) load unchanged through a migration; 0.1.0 cannot read v2 documents. Attributes equal to their default are no longer written to JSON. `MARK_TYPES` now lists every mark (attribute-free ones are `SIMPLE_MARK_TYPES`). `setBlockType` no longer applies (or records undo) when nothing changes; `toggleMark` with invalid attributes (a link with an unsafe href) does not apply instead of throwing.
- f09aefe: Structure editing in the engine (for lists in schema v2): `ReplaceAroundStep`; `Transform.wrap`, `lift`, `split(pos, depth, typesAfter)` and `join(pos, depth)`; the checks `findWrapping`, `liftTarget`, `canSplit`, `canJoin` and `ResolvedPos.blockRange`; `NodeSelection`; the node spec `selectable` and the mark spec `inclusive` (a link does not grow when typing at its end). The node spec `atom` is declared for atoms that are not leaves (no v2 node uses it; a rule is an atom as a leaf). Breaking: `Transform.split(pos, after)` is now `split(pos, depth, typesAfter)` (`split(pos, 1, [after])`); `StepMap.side` is replaced by `sides`.

## 0.1.0

### Minor Changes

- First release: a document editor for the web with its own editing engine, on real pages.
  - **Documents** (`@folijs/core`): a versioned JSON format (`schemaVersion: 1`) with page size and margins in millimetres; `parseDocument` validates untrusted input and never drops document content silently. Schema v1: paragraphs, headings 1–6, line breaks, page breaks; bold, italic, underline, strikethrough.
  - **Engine** (`@folijs/core`): immutable state, steps and transactions, undo/redo history, commands, key bindings, a headless `createEditor`. No DOM.
  - **View** (`@folijs/view`): `EditorView` renders the document on A4 or Letter pages in one `contenteditable` host. Paragraphs split across pages at a line, with widow/orphan and keep-with-next rules, explicit page breaks, incremental reflow, and print with one sheet per page (PDF output checked in Chromium). Typing, IME composition, copy, cut and paste (Foli JSON, HTML mapped to the schema, plain text), read-only mode, placeholder.
  - **React** (`@folijs/react`, React 18.2+ and 19): `FoliEditor` with a formatting toolbar and `onChange`; `useFoliEditor`, `FoliEditorProvider`, `FoliCanvas`, `FoliToolbar`, `useCurrentEditor`, `useEditorState`. Server rendering gives the editor's shell; the document appears on hydration. Default theme in `@folijs/react/styles.css` (CSS variables).

  Known risks: real IME and dead keys (Windows, macOS, Android, iOS input methods), NVDA and VoiceOver, macOS key bindings, spellcheck at a page break, and pastes from real Word, Google Docs and LibreOffice have not been checked by hand. Automated tests run in Chromium, Firefox and WebKit on Windows (IME only through Chromium's emulation, paste not in WebKit, no screen-reader tests); Safari on macOS and iOS is not tested. See [Known limitations](https://github.com/josep-audenis/foli/blob/main/docs/limitations.md).
