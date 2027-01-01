# Agent parity with the UI

What a person changes in a document through Foli's UI, and the tool an agent uses to make the
same change through `@folijs/agent` or `@folijs/mcp`. The MCP server serves the agent's tools
as they are, with a `document` argument added, and adds its own for files (`open`, `save`,
`close`, `list_documents`, `compare`, `run`); code mode (`run`, `--code`) has a `doc` method
for each tool's actions ([ADR-0013](../decisions/ADR-0013-agent-tools.md)).

How to read the last column:

- **`tool` `option`**: the tool, and the option or action that does it.
- **Not yet**: no tool makes it; what an agent does instead.
- **`--untracked`**: Word cannot track this change, so it is refused unless the host allows
  untracked edits (`SessionOptions.untracked` in `@folijs/agent`, `--untracked` in
  `@folijs/mcp`), and the tool's answer lists it as untracked
  ([ADR-0024](../decisions/ADR-0024-untracked-agent-edits.md)). Every other edit is a tracked
  change a person accepts or rejects.
- **Not applicable: why**: a view setting, a gesture or an output, not a change to the
  document.

The mini toolbar, the context menus, the ruler and the status bar reach the commands of the rows
below; they have no rows of their own. The areas are the groups of the ribbon (`wordRibbonTabs`);
"Developer" is Foli's Developer tab, "Keyboard" what has no button. Phase 42's capabilities are marked (42.x).

## Home

| Area             | What a person does                                                                                                          | Core command                                 | Agent tool / MCP tool (option)                                                                           |
| ---------------- | --------------------------------------------------------------------------------------------------------------------------- | -------------------------------------------- | -------------------------------------------------------------------------------------------------------- |
| Undo             | Undo, Redo                                                                                                                  | `undo`, `redo`                               | Not applicable: each call is one change a person rejects; `run` is all or nothing                        |
| Clipboard        | Cut, Copy, Paste, Keep text only                                                                                            | (the browser's clipboard)                    | Not applicable: a gesture; `move_block` moves, the insert tools write                                    |
| Clipboard        | Format Painter (once, sticky), Ctrl+Shift+C / V                                                                             | `copyFormat`, `pasteFormat`                  | Not applicable: a gesture; the agent sets the format with `format_text`, `format_paragraph`              |
| Font             | Font name                                                                                                                   | `setFontFamily`                              | `format_text` `font`                                                                                     |
| Font             | Font size                                                                                                                   | `setFontSize`                                | `format_text` `size`                                                                                     |
| Font             | Grow font, Shrink font                                                                                                      | `stepFontSize`                               | `format_text` `size` (the size it steps to)                                                              |
| Font             | Change case: sentence, lower, upper, capitalize each word, toggle (Shift+F3)                                                | `changeCase`                                 | `format_text` `case`                                                                                     |
| Font             | Clear formatting (Ctrl+Space)                                                                                               | `clearFormatting`                            | `format_text` `clear`                                                                                    |
| Font             | Bold, Italic                                                                                                                | `toggleMark`                                 | `format_text` `bold`, `italic`                                                                           |
| Font             | Underline                                                                                                                   | `toggleMark("underline")`                    | `format_text` `underline: true`                                                                          |
| Font             | Underline style: double, thick, dotted, dashed, wave…                                                                       | `setUnderline`                               | `format_text` `underline: "double"`…                                                                     |
| Font             | Strikethrough                                                                                                               | `toggleMark("strike")`                       | `format_text` `strike`                                                                                   |
| Font             | Superscript, Subscript                                                                                                      | `setVerticalAlign`                           | `format_text` `script`                                                                                   |
| Font             | Text color                                                                                                                  | `setTextColor`                               | `format_text` `color`                                                                                    |
| Font             | Highlight                                                                                                                   | `setHighlight`                               | `format_text` `highlight`                                                                                |
| Font dialog      | Double strikethrough, All caps, Small caps, Hidden                                                                          | `setRunEffects`                              | `format_text` `doubleStrike`, `caps`, `smallCaps`, `hidden`                                              |
| Font dialog      | Character spacing: expanded, condensed                                                                                      | `setCharacterSpacing`                        | `format_text` `spacing`                                                                                  |
| Font dialog      | Position: raised, lowered (42.6)                                                                                            | `setRunPosition`                             | `format_text` `position`                                                                                 |
| Paragraph        | Bulleted list                                                                                                               | `toggleList("bulletList")`                   | `format_paragraph` `list: "bullet"`                                                                      |
| Paragraph        | Bullets menu: library, Define New Bullet (51.1, 51.3)                                                                       | `setListLook`                                | `format_paragraph` `list: { bullet }`; its font and color: none, a bullet takes the text's               |
| Paragraph        | Numbering menu: library, Define New Number Format (51.1, 51.3)                                                              | `setListLook`                                | `format_paragraph` `list: { number: "(a)" }`; its alignment and font: none, rarely asked of an agent     |
| Paragraph        | Multilevel List: library, its dialog, levels linked to styles (51.4)                                                        | `setMultilevelList`, `changeList`            | `format_paragraph` `list: { levels, styles }` (a list or style that is there: untracked)                 |
| Paragraph        | Change List Level                                                                                                           | `setListLevel`                               | `format_paragraph` `indent`                                                                              |
| Paragraph        | Restart at 1, Set Numbering Value, Continue Numbering (51.2)                                                                | `restartNumbering`, `continueNumbering`      | `format_paragraph` `numbering`                                                                           |
| Paragraph        | Adjust List Indents (51.2)                                                                                                  | `changeList`                                 | `format_paragraph` `indentLeft`, `firstLine` on the paragraphs; the level's own: none yet                |
| Paragraph        | A press on a number: its level formatted (51.5)                                                                             | `selectNumbers`                              | Not applicable: a selection; formatting a level: none yet                                                |
| Paragraph        | Numbered list                                                                                                               | `toggleList("orderedList")`                  | `format_paragraph` `list: "numbered"`                                                                    |
| Paragraph        | Decrease, Increase indent                                                                                                   | `changeIndent`                               | `format_paragraph` `indent`                                                                              |
| Paragraph        | Align left, center, right, justify                                                                                          | `setAlign`                                   | `format_paragraph` `align`                                                                               |
| Paragraph        | Line spacing (multiple)                                                                                                     | `setLineSpacing`                             | `format_paragraph` `lineSpacing`                                                                         |
| Paragraph dialog | Line spacing exactly, at least                                                                                              | `setLineSpacing`                             | `format_paragraph` `lineSpacing: { exactly }`, `{ atLeast }`                                             |
| Paragraph dialog | Spacing before, after                                                                                                       | `setParagraphSpacing`                        | `format_paragraph` `spaceBefore`, `spaceAfter`                                                           |
| Paragraph dialog | Indentation left, right, first line, hanging (also the ruler's markers)                                                     | `setIndent`                                  | `format_paragraph` `indentLeft`, `indentRight`, `firstLine`                                              |
| Paragraph dialog | Outline level                                                                                                               | `setOutlineLevel`                            | `format_paragraph` `outlineLevel`                                                                        |
| Paragraph dialog | Keep with next, keep lines together, widow/orphan control, page break before, no space between paragraphs of the same style | `setParagraphFlags`                          | `format_paragraph` `keepWithNext`, `keepLines`, `widowControl`, `pageBreakBefore`, `contextualSpacing`   |
| Paragraph dialog | Don't hyphenate (42.3)                                                                                                      | `setParagraphFlags({ suppressAutoHyphens })` | `format_paragraph` `noHyphenation`                                                                       |
| Paragraph dialog | Tabs: set and clear stops, alignment, leader (also the ruler's stops)                                                       | `setTabStops`                                | `format_paragraph` `tabs`                                                                                |
| Paragraph        | Shading                                                                                                                     | `setParagraphShading`                        | `format_paragraph` `shading`                                                                             |
| Paragraph        | Borders, Borders and Shading dialog                                                                                         | `setParagraphBorders`                        | `format_paragraph` `borders`                                                                             |
| Paragraph        | Show/Hide ¶                                                                                                                 | `toggleFormattingMarks`                      | Not applicable: view only                                                                                |
| Styles           | Style gallery, style box, Styles pane: apply                                                                                | `applyStyle`, `setParagraphStyle`            | `set_style`, `list_styles`; `insert_paragraphs` `style`; a character style: `format_text` `style`        |
| Styles           | New Style, Modify Style, rename, delete, in the gallery or not                                                              | `createStyle`, `changeStyle`, `deleteStyle`  | `edit_style` (untracked); `list_styles` `details` lists them                                             |
| Styles           | Update to match selection                                                                                                   | `updateStyleToSelection`                     | `edit_style` `text`, `paragraph` (what `read` with `formatting` shows)                                   |
| Styles           | Show the Styles pane, applied formatting                                                                                    | `toggleStylesPane`, `toggleFormattingPane`   | Not applicable: view only; `read` with `formatting` tells what is direct                                 |
| Styles           | Applied formatting: clear one of its four                                                                                   | `clearFormattingOf`                          | `format_text` `clear`, `style: null`; `set_style` Normal; `format_paragraph` sets each value             |
| Editing          | Find                                                                                                                        | `findAll`                                    | Not applicable: `read` (and a `run` script) find text                                                    |
| Editing          | Special characters, wildcards, prefix, suffix, where to look, formatting to find and give (Phase 54)                        | `search`, `replaceAll`                       | `replace_text` `codes`, `wildcards`, `format`, `give`; where: `handle` or `everywhere`                   |
| Editing          | Find objects, find text with similar formatting                                                                             | navigation                                   | Not applicable: `read` names objects, `read` with `formatting` tells looks; then `replace_text` `format` |
| Editing          | Replace in a paragraph                                                                                                      | `replace`                                    | `replace_text` (`all` within the block)                                                                  |
| Editing          | Replace All in the document, match case, whole words                                                                        | `replaceAll`                                 | `replace_text` `everywhere`, `matchCase`, `wholeWord`                                                    |
| Editing          | Replace in comments                                                                                                         | `replaceInComments`                          | `comment` `list`, then `edit` on each                                                                    |
| Editing          | Go To                                                                                                                       | navigation                                   | Not applicable: navigation; handles name every block                                                     |
| Editing          | Select all                                                                                                                  | (selection)                                  | Not applicable: a selection                                                                              |

## Insert

| Area            | What a person does                                                                                        | Core command                       | Agent tool / MCP tool (option)                                                                                                      |
| --------------- | --------------------------------------------------------------------------------------------------------- | ---------------------------------- | ----------------------------------------------------------------------------------------------------------------------------------- |
| Pages           | Cover page from the gallery                                                                               | `insertCoverPage`                  | `insert` `cover_page` (`design`) (`--untracked`: Foli does not track a content control's own insertion yet)                         |
| Pages           | Remove current cover page                                                                                 | `removeCoverPage`                  | `insert` `cover_page` `design: null` (`--untracked`)                                                                                |
| Pages           | Blank page                                                                                                | `insertBlankPage`                  | `insert` `blank_page`                                                                                                               |
| Pages           | Page break (Ctrl+Enter)                                                                                   | `insertPageBreak`                  | `insert` `page_break`                                                                                                               |
| Pages           | Horizontal line                                                                                           | `insertHorizontalRule`             | `insert` `horizontal_rule`                                                                                                          |
| Tables          | Insert table (grid, dialog)                                                                               | `insertTable`                      | `edit_table` `insert_table`                                                                                                         |
| Illustrations   | Picture                                                                                                   | `insertPicture`                    | `insert` `picture` (`path`, `alt`, `width`, `height`)                                                                               |
| Illustrations   | Shapes                                                                                                    | `insertShape`                      | `insert` `shape` (`geometry`, `width`, `height`)                                                                                    |
| Links           | Link (Ctrl+K), remove link                                                                                | `setLink`, `removeLink`            | `format_text` `link` (null removes)                                                                                                 |
| Links           | Cross-reference (also References ▸ Captions)                                                              | `insertCrossReference`             | `insert` `cross_reference` (`to`: a heading's handle or a bookmark, `show`)                                                         |
| Links           | Bookmark: add, delete                                                                                     | `insertBookmark`, `deleteBookmark` | `insert` `bookmark` (`name`, `on`, `remove`) (`--untracked`)                                                                        |
| Header & Footer | Edit a header's or footer's text                                                                          | `editTrees`                        | `read` `headers`, then the text tools on `h1`, `f1`…                                                                                |
| Header & Footer | Add a header or footer where there is none                                                                | `ensureStory`                      | `page_setup` `header`, `footer` (`variant`)                                                                                         |
| Header & Footer | Different first page                                                                                      | `setDifferentFirstPage`            | `page_setup` `differentFirstPage` (`w:sectPrChange`)                                                                                |
| Header & Footer | Different odd and even pages                                                                              | `setDifferentEvenPages`            | `page_setup` `differentOddEven` (`--untracked`)                                                                                     |
| Header & Footer | Link to previous                                                                                          | `setStoryLinked`                   | `page_setup` `header`, `footer` `linked` (true: untracked)                                                                          |
| Header & Footer | Page number                                                                                               | `insertPageNumber`                 | `insert` `page_number` (in a header or footer too)                                                                                  |
| Text            | Date & Time: as text, or as a field that updates                                                          | `insertDate`, `insertText`         | As text: `replace_text`, `insert_paragraphs`; as a field: `insert` `date` (`format`)                                                |
| Text            | Text box                                                                                                  | `insertTextBox`                    | `insert` `text_box` (`text`, `width`, `height`; `inline` in a script)                                                               |
| Developer       | Content control: rich text, plain text, drop-down, combo box, date, check box, picture, repeating section | `insertControl`                    | `insert` `content_control` (`control`, `name`: its title, `tag`, `items`; not a picture control) (`--untracked`: as the cover page) |
| Developer       | Add a repeating section's item                                                                            | `addRepeatingItem`                 | `fill_control` `addItem` (`--untracked`: as the cover page)                                                                         |
| Developer       | Content control properties: title, tag, items, locks, date format                                         | `setControlProperties`             | `fill_control` `properties` (`--untracked`)                                                                                         |
| Developer       | Fill a content control: type, tick, pick                                                                  | `setControlValue`                  | `fill_control`                                                                                                                      |
| Text            | Update fields (F9)                                                                                        | `updateFields`                     | `update_fields` (and merge fields' `data`)                                                                                          |
| Developer       | Toggle field codes (Alt+F9)                                                                               | `toggleFieldCodes`                 | Not applicable: view only                                                                                                           |
| Symbols         | Equation: gallery, linear input                                                                           | `insertEquation`                   | `insert` `equation` (`math`, linear form)                                                                                           |
| Symbols         | Edit an equation                                                                                          | `setEquation`                      | Not yet in place; instead `object` `delete`, then `insert` `equation` with the whole linear form                                    |
| Symbols         | Symbol, special characters                                                                                | `insertSymbol`                     | `replace_text`, `insert_paragraphs` (Unicode text)                                                                                  |
| Keyboard        | Line break (Shift+Enter), text wrapping break                                                             | `insertHardBreak`                  | `↵` in the text                                                                                                                     |
| Keyboard        | Tab character                                                                                             | `insertTab`                        | A tab in the text                                                                                                                   |
| Keyboard        | New paragraph (Enter)                                                                                     | `splitBlock`                       | `insert_paragraphs`                                                                                                                 |

## Design

| Area                | What a person does                       | Core command                               | Agent tool / MCP tool (option)           |
| ------------------- | ---------------------------------------- | ------------------------------------------ | ---------------------------------------- |
| Document Formatting | Themes                                   | `setTheme`                                 | `set_look` `theme` (`--untracked`)       |
| Document Formatting | Colors: a theme's, Customize Colors      | `setTheme({ colors })`                     | `set_look` `colors` (`--untracked`)      |
| Document Formatting | Fonts: a theme's, Customize Fonts        | `setTheme({ fonts })`                      | `set_look` `fonts` (`--untracked`)       |
| Document Formatting | Style Set                                | `applyStyleSet`                            | `set_look` `styleSet` (`--untracked`)    |
| Document Formatting | Paragraph Spacing                        | `setDocumentSpacing`                       | `set_look` `spacing` (`--untracked`)     |
| Document Formatting | Set as Default                           | `documentLook`, the app's `onSetAsDefault` | Not applicable: the app's own setting    |
| Page Background     | Watermark: text, custom, picture; remove | `setWatermark`                             | `page_setup` `watermark` (`--untracked`) |
| Page Background     | Page color                               | `setPageColor`                             | `page_setup` `pageColor` (`--untracked`) |
| Page Background     | Page borders                             | `setPageBorders`                           | `page_setup` `pageBorders`               |

## Layout

| Area       | What a person does                                              | Core command                       | Agent tool / MCP tool (option)                                                |
| ---------- | --------------------------------------------------------------- | ---------------------------------- | ----------------------------------------------------------------------------- |
| Page Setup | Margins: presets, custom (also the ruler)                       | `setSectionSetup({ margins })`     | `page_setup` `margins`                                                        |
| Page Setup | Mirrored margins (42.5)                                         | `setMirrorMargins`                 | `page_setup` `mirrorMargins` (`--untracked`)                                  |
| Page Setup | Orientation                                                     | `setSectionSetup({ pageSize })`    | `page_setup` `orientation`                                                    |
| Page Setup | Size: Letter, A4…, custom                                       | `setSectionSetup({ pageSize })`    | `page_setup` `size`                                                           |
| Page Setup | Columns: presets, widths, line between (also the ruler)         | `setSectionSetup({ columns })`     | `page_setup` `columns`                                                        |
| Page Setup | A section's start: next page, continuous, even, odd             | `setSectionSetup({ type })`        | At a new break: `insert` `section_break` `start`; later: `page_setup` `start` |
| Page Setup | Column break                                                    | `insertColumnBreak`                | `insert` `column_break`                                                       |
| Page Setup | Section break: next page, continuous, even page, odd page       | `insertSectionBreak`               | `insert` `section_break` (`start`)                                            |
| Page Setup | Remove a section break                                          | `removeSectionBreak`               | `page_setup` `removeBreak`                                                    |
| Page Setup | Line numbers: continuous, restart each page or section, options | `setSectionSetup({ lineNumbers })` | `page_setup` `lineNumbers`                                                    |
| Page Setup | Suppress line numbers for the paragraph                         | `setParagraphFlags`                | `format_paragraph` `suppressLineNumbers`                                      |
| Page Setup | Hyphenation: none, automatic                                    | `setAutoHyphenation`               | `page_setup` `hyphenation` (`--untracked`)                                    |
| Paragraph  | Tabs dialog: default tab stops (42.3, 42.4)                     | `setDefaultTabStop`                | `page_setup` `defaultTabStop` (`--untracked`)                                 |

The Layout tab's Breaks ▸ Page, its Indent and Spacing, and its Arrange group are the rows of
Insert, Home and the objects' table.

## References

| Area              | What a person does                                    | Core command            | Agent tool / MCP tool (option)                                    |
| ----------------- | ----------------------------------------------------- | ----------------------- | ----------------------------------------------------------------- |
| Table of Contents | Insert a table of contents                            | `insertTableOfContents` | `insert` `table_of_contents` (`levels`; `hyperlinks` in a script) |
| Table of Contents | Update the table                                      | `updateFields`          | `update_fields` `contents`                                        |
| Footnotes         | Insert footnote, endnote (Ctrl+Alt+F, D)              | `insertNote`            | `insert` `footnote`, `endnote` (`text`, `on`)                     |
| Footnotes         | Edit a note's text                                    | the note's story        | `read` `notes`, then the text tools on `n1`…                      |
| Footnotes         | Next footnote, go to a note                           | navigation              | Not applicable: navigation                                        |
| Footnotes         | Convert all to endnotes or footnotes                  | `convertNotes`          | `page_setup` `convertNotes` (`--untracked`)                       |
| Footnotes         | Note options: position, number format, start, restart | `setNoteProperties`     | `page_setup` `notes` (`--untracked`)                              |
| Captions          | Insert caption: label, numbering, above or below      | `insertCaption`         | `insert` `caption` (`label`, `text`, `where`: before is above)    |
| Captions          | Insert table of figures                               | `insertTableOfFigures`  | `insert` `table_of_figures` (`label`)                             |

## Review

| Area          | What a person does                                                      | Core command                             | Agent tool / MCP tool (option)                                                                                         |
| ------------- | ----------------------------------------------------------------------- | ---------------------------------------- | ---------------------------------------------------------------------------------------------------------------------- |
| Proofing      | Show spelling marks                                                     | `setSpellingShown`                       | Not applicable: a display setting                                                                                      |
| Proofing      | Word count                                                              | `countWords`                             | Not applicable: `read` gives the text to count                                                                         |
| Language      | Set the proofing language (also the status bar)                         | `setLanguage`                            | `format_text` `language`                                                                                               |
| Language      | Do not check spelling or grammar                                        | `setNoProof`                             | `format_text` `noProof`                                                                                                |
| Comments      | New comment                                                             | `addComment`                             | `comment` (on a paragraph, or `on` text in it)                                                                         |
| Comments      | Read the comments: threads, authors, resolved                           | `commentAnchors`                         | `comment` `list`; `read` counts each block's comments                                                                  |
| Comments      | Reply to a comment                                                      | `replyToComment`                         | `comment` `reply`                                                                                                      |
| Comments      | Edit a comment                                                          | `editComment`                            | `comment` `edit` (another's only with `--review`)                                                                      |
| Comments      | Resolve, reopen                                                         | `resolveComment`                         | `comment` `resolve`, `reopen`                                                                                          |
| Comments      | Delete a comment, delete all                                            | `deleteComment`, `deleteAllComments`     | `comment` `delete`, each (another's only with `--review`)                                                              |
| Comments      | Previous, next comment, show the pane                                   | `nextComment`, `toggleCommentsPane`      | Not applicable: navigation; `comment` `list` gives them all                                                            |
| Tracking      | Track changes on or off (also the status bar)                           | `setTrackChanges`                        | Not applicable: the agent's edits are always tracked (ADR-0024 names the exceptions)                                   |
| Markup        | Markup: simple, all, none, original                                     | `setReviewView`                          | Not applicable: view only                                                                                              |
| Tracking      | Accept, reject a change (and next; also the context menu)               | `acceptChange`, `rejectChange`           | `review` `accept`, `reject` by id (with `--review`)                                                                    |
| Tracking      | Accept all, reject all                                                  | `acceptAllChanges`, `rejectAllChanges`   | `review` `ids: "all"`, `author` (with `--review`)                                                                      |
| Tracking      | Previous, next change                                                   | `nextChangeWrapping`                     | Not applicable: navigation; `review` `list` gives them all                                                             |
| Compare       | Compare two versions as tracked changes (42.13; Review ▸ Compare, 49.5) | `compareDocuments`                       | MCP `compare` (`path`, `with`): a new document opened; agent: `compareDocuments`, then `openSession` on its result     |
| Compare       | Combine two people's copies (56.3)                                      | `combineDocuments`                       | Agent: `combineDocuments`, then `openSession` on its result; no MCP tool                                               |
| Markup        | Show Markup, balloons, the Reviewing Pane (56.1, 56.2)                  | `setShownMarkup`, `reviewList`           | Not applicable: view only; `review` `list` gives the changes                                                           |
| Protect       | Restrict Editing (56.4)                                                 | `protectDocument`, `unprotectDocument`   | Followed, never started or stopped: what it does not allow is refused, `Session.protection` and `open`'s answer say it |
| Accessibility | Check Accessibility (56.6)                                              | `checkAccessibility`, `fixAccessibility` | Not a tool: an app calls them on `session.editor`; `object` sets alt text, `edit_table` a header row                   |

## View

| Area      | What a person does                                                   | Core command                             | Agent tool / MCP tool (option)         |
| --------- | -------------------------------------------------------------------- | ---------------------------------------- | -------------------------------------- |
| Views     | Read Mode, Print Layout, Web Layout, Outline                         | `setViewLayout`                          | Not applicable: view only              |
| Outline   | Promote, demote a heading, demote to body text                       | `changeOutlineLevel`, `demoteToBodyText` | `set_style` (Heading N, Normal)        |
| Outline   | Move a heading with its content up or down, as a tracked move (42.9) | `moveOutlineItem`                        | `move_block` (`handle`, `to`, `where`) |
| Immersive | Focus, Full Screen                                                   | `setFocusMode`                           | Not applicable: view only              |
| Show      | Ruler, Navigation pane, field codes, formatting marks                | `toggleRuler`, `toggleFieldCodes`…       | Not applicable: view only              |
| Zoom      | 100%, One Page, Multiple Pages, Page Width, the status bar's slider  | (view)                                   | Not applicable: view only              |
| Ribbon    | KeyTips, collapse or pin the ribbon                                  | (view)                                   | Not applicable: view only              |
| Help      | Keyboard shortcuts                                                   | `openDialog("shortcuts")`                | Not applicable: help                   |

## Table Design and Table Layout

| Area           | What a person does                                                        | Core command                     | Agent tool / MCP tool (option)                                  |
| -------------- | ------------------------------------------------------------------------- | -------------------------------- | --------------------------------------------------------------- |
| Style Options  | Header row, total row, banded rows, first and last column, banded columns | `setTableStyleOptions`           | `edit_table` `properties` (`headerRow`, `bandedRows`…)          |
| Table Styles   | Table style gallery                                                       | `setTableStyle`                  | `edit_table` `set_style`                                        |
| Table Styles   | Cell shading                                                              | `setCellShading`                 | `edit_table` `shade` (table, row, column or cell)               |
| Borders        | Border presets, pen style, weight, color, Border Painter                  | `setCellBorders`                 | `edit_table` `borders` (table, row, column or cell)             |
| Table          | Table properties: width, alignment, indent                                | `setTableProperties`             | `edit_table` `properties`                                       |
| Table          | Row height, allow row to break across pages                               | `setTableProperties`             | `edit_table` `properties`                                       |
| Alignment      | Cell vertical alignment, wrap text                                        | `setTableProperties`             | `edit_table` `properties`                                       |
| Alignment      | Cell margins, spacing between cells                                       | `setTableProperties`             | `edit_table` `properties`                                       |
| Rows & Columns | Delete rows                                                               | `deleteRows`                     | `edit_table` `delete_rows`                                      |
| Rows & Columns | Delete columns                                                            | `deleteColumns`                  | `edit_table` `delete_columns` (`--untracked`)                   |
| Rows & Columns | Delete table                                                              | `deleteTable`                    | `delete_block` on the table                                     |
| Rows & Columns | Insert row above, below                                                   | `insertRow`                      | `edit_table` `insert_rows` (`where`)                            |
| Rows & Columns | Insert column left, right                                                 | `insertColumn`                   | `edit_table` `insert_columns` (`--untracked`)                   |
| Merge          | Merge cells                                                               | `mergeCells`                     | `edit_table` `merge_cells` (`--untracked`)                      |
| Merge          | Split cell (a merge undone); Split Cells into rows and columns (53.4)     | `splitCell`, `splitCells`        | `edit_table` `split_cell` (`into`) (`--untracked`)              |
| Merge          | Split Table (53.4)                                                        | `splitTable`                     | `edit_table` `split_table` (`row`) (`--untracked`)              |
| Rows & Columns | Insert Cells, Delete Cells, the others shifted (53.4)                     | `insertCells`, `deleteCells`     | `edit_table` `insert_cell`, `delete_cell` (`--untracked`)       |
| Cell Size      | AutoFit Contents (42.11), AutoFit Window, Fixed Column Width              | `autoFitTable`                   | `edit_table` `autofit` (`mode`) (`--untracked`)                 |
| Cell Size      | Column width, cell width (dialog, ruler, drag)                            | `setColumnWidth`                 | `column_width` (`--untracked`); `properties` `cellWidth`        |
| Cell Size      | Distribute rows                                                           | `distributeRows`                 | `edit_table` `properties` `rowHeight` on the rows               |
| Cell Size      | Distribute columns                                                        | `distributeColumns`              | `edit_table` `autofit` `distribute` (`--untracked`)             |
| Alignment      | Text direction (42.10)                                                    | `setTextDirection`               | `edit_table` `properties` `textDirection`                       |
| Data           | Repeat header rows                                                        | `setTableProperties({ header })` | `edit_table` `header_rows`; `insert_table` `header`             |
| Data           | Sort a table's rows, paragraphs, a list (53.2)                            | `sort`                           | `edit_table` `sort` (`values`, `to`) (`--untracked`)            |
| Data           | Convert Text to Table, Table to Text (53.3)                               | `textToTable`, `tableToText`     | `edit_table` `text_to_table`, `to_text` (`--untracked`)         |
| Data           | Formula (53.5)                                                            | `insertFormula`, `updateFields`  | `edit_table` `formula`; `update_fields`                         |
| Table          | Select a cell, column, row, table; View Gridlines (53.1)                  | `selectTablePart`                | Not applicable: the view's and the selection's                  |
| Draw           | Draw Table, Eraser (53.6)                                                 | `drawTableLine`                  | `split_cell` `into`, `merge_cells`, `insert_table`              |
| Table          | Move the table by its handle (53.7)                                       | `moveBlocks`, `moveTable`        | `move_block`                                                    |
| Cells          | Type in a cell                                                            | (text)                           | `edit_table` `set_cells`; the text tools on a cell's paragraphs |

## Pictures, shapes, text boxes and charts

Picture Format, Shape Format, Chart Design and the Format tab of charts and SmartArt, the Layout Options button and
the Layout dialog. `object` names an object as `read` shows it: `[picture o3: Logo]`.

| Area          | What a person does                                                           | Core command                           | Agent tool / MCP tool (option)                                                  |
| ------------- | ---------------------------------------------------------------------------- | -------------------------------------- | ------------------------------------------------------------------------------- |
| Adjust        | Change picture                                                               | `insertPicture`                        | `object` `picture` (`path`)                                                     |
| Objects       | Delete a picture, shape or text box                                          | (delete)                               | `object` `delete`                                                               |
| Accessibility | Alt text, decorative                                                         | `setPictureAlt`                        | At insertion: `insert` `picture` `alt`; later: `object` `alt` (`--untracked`)   |
| Objects       | Size: height, width, scale (dialog, handles)                                 | `setObjectSize`, `setPictureSize`      | `object` `width`, `height` (`--untracked`)                                      |
| Picture       | Crop                                                                         | `setPictureCrop`                       | `object` `crop` (`--untracked`)                                                 |
| Arrange       | Rotate                                                                       | `setPictureRotation`                   | `object` `rotation` (`--untracked`)                                             |
| Arrange       | Position: presets, More Layout Options, drag, arrow keys                     | `setObjectPosition`, `setObjectLayout` | `object` `position`: a preset or `{ x, y }` (`--untracked`)                     |
| Arrange       | Wrap text: in line, square, tight, through, top and bottom, behind, in front | `setObjectWrap`                        | `object` `wrap` (`--untracked`)                                                 |
| Arrange       | Move with text, fix position on page                                         | `setObjectMovesWithText`               | `object` `movesWithText` (`--untracked`)                                        |
| Arrange       | Distance from text (Layout dialog)                                           | `setObjectLayout`                      | `object` `distance` (`--untracked`)                                             |
| Arrange       | Bring forward, to front; send backward, to back                              | `setObjectOrder`                       | `object` `order` (`--untracked`)                                                |
| Arrange       | Align left, center, right, top, middle, bottom                               | `alignObject`                          | `object` `align` (`--untracked`)                                                |
| Shape Styles  | Shape styles, fill, outline color, weight, dashes, arrows                    | `setShapeLook`                         | `object` `fill`, `outline` (`--untracked`; arrows: not yet)                     |
| Shape Styles  | Gradient fill, shadow (42.12)                                                | `setShapeLook({ gradient, shadow })`   | `object` `gradient`, `shadow` (`--untracked`)                                   |
| Shape         | Adjust handles                                                               | `setShapeAdjust`                       | `object` `adjust` (`--untracked`)                                               |
| Shape         | Add text to a shape                                                          | `addShapeText`                         | `object` `addText` (`--untracked`)                                              |
| Text box      | Type in a text box or a shape                                                | the box's story                        | `read` shows the box's blocks (`t1`…) after the body; the text tools edit them  |
| Chart Design  | Edit Data: categories, series, values; rows and series added, removed (45)   | `setChartData`                         | `read` lists each chart's data after the body; `object` `chart` (`--untracked`) |
| Chart Design  | Chart title: typed, or none (45)                                             | `setChartTitle`                        | `object` `chart` `title` (`--untracked`)                                        |

## File

| Area   | What a person does                                               | Core command                                 | Agent tool / MCP tool (option)                                                                |
| ------ | ---------------------------------------------------------------- | -------------------------------------------- | --------------------------------------------------------------------------------------------- |
| Info   | Properties: title, subject, author, keywords, comments, category | `setDocumentProperties`                      | `page_setup` `properties` (`--untracked`)                                                     |
| Save   | Save, Save As a .docx                                            | (app)                                        | MCP `save` (`path`); agent: `exportDocx(session.document())`                                  |
| Export | HTML, Markdown, plain text                                       | `exportHtml`, `exportMarkdown`, `exportText` | MCP `save` `format`; agent: core's exports on `session.document()`                            |
| Export | PDF                                                              | `exportPdf` (`@folijs/pdf`)                  | Not applicable: needs a headless browser the host brings; `@folijs/pdf` prints the saved file |
| Print  | Print, Print Preview                                             | (view)                                       | Not applicable: an output of the view                                                         |
| Typing | AutoFormat as you type, paste                                    | `autoFormat`, `fitPaste`                     | Not applicable: typing aids; the agent writes the result                                      |

## Counts

On 2026-11-30 (43.1): 162 rows; 43 covered by a tool today, 99 planned in Phase 43 (32 of them
behind `--untracked`), 20 not applicable. Partly covered rows (a part done today, a part planned)
count as planned. After 43.3 (`page_setup`): 57 covered, 85 planned (26 behind `--untracked`).
After 43.5 (`edit_table`): 15 more covered, 7 of them behind `--untracked`.
After 43.6 (headers, footers, notes, comments): 13 more covered, 3 of them behind `--untracked`.
After 43.8 (`move_block`, `replace_text` `everywhere`, `compare`, `save` `format`): four more rows
covered. At Phase 43's close (43.9, checked against `main` on 2026-12-01): 162 rows; 141 covered
by a tool (37 of them behind `--untracked`), 1 not yet (an equation's text edited in place:
`object` `math`, which 43.7 left out), 20 not applicable.
Phase 45 (45.5) adds two rows, a chart's data and its title, both covered behind `--untracked`:
164 rows; 143 covered (39 of them behind `--untracked`).
