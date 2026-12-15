# @folijs/agent

## 0.5.1

### Patch Changes

- Updated dependencies [6e68876]
  - @folijs/core@1.12.0

## 0.5.0

### Minor Changes

- 471e4f1: Table Design and Layout (43.5): `session.setTableProperties(handle, format, { row?, column? })` sets a table's width, alignment, indent, cell spacing, default cell margins, AutoFit's resize and Table Style Options, its rows' height and breaking and its cells' width, vertical alignment, margins, wrapping and text direction; `session.setCellBorders` draws cells' borders; both tracked as Word tracks them (`w:tblPrChange`, `w:trPrChange`, `w:tcPrChange`). `insertColumns`, `deleteColumns`, `mergeCells`, `splitCell`, `setColumnWidth` and `autoFitTable` (Distribute Columns its `distribute` mode), which Word cannot track, are refused unless the session is `untracked`, then made and listed in `Changed.untracked`. The `edit_table` tool's `properties`, `borders`, `insert_columns`, `delete_columns`, `merge_cells`, `split_cell`, `column_width` and `autofit` actions, and code mode's methods.
- 2e119e5: `format_text` and `format_paragraph` take the Font and Paragraph dialogs' options, each a tracked
  formatting change (Word's `w:rPrChange`, `w:pPrChange`): underline styles, `script`,
  `doubleStrike`, `caps`, `smallCaps`, `hidden`, `spacing`, `position`, `language`, `noProof`,
  `case` (a tracked deletion and insertion) and `clear`; `indentLeft`, `indentRight`, `firstLine`,
  `lineSpacing` exactly and at least, `keepWithNext`, `keepLines`, `widowControl`,
  `pageBreakBefore`, `contextualSpacing`, `suppressLineNumbers`, `noHyphenation`, `outlineLevel`,
  `tabs`, `borders` and `shading`. `read` with `formatting` shows them.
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
- 74b3432: `read` names each picture, text box, shape, chart, SmartArt graphic and equation of the body
  with a handle (`[picture o1: Logo]`, `[text box o2]`), and reads a text box's or shape's text
  after the body (its blocks `t1`…, edited by the text tools, tracked). The new `object` tool
  (`session.object`, code mode's `doc.object`) says what an object is, deletes it or changes a
  picture as tracked changes, and, only with `untracked` (`--untracked`), sets what Word cannot
  track: alt text, size, crop, rotation, wrapping, position, moving with text, distance from text,
  order, alignment, a shape's or text box's fill and outline, a shape's gradient, shadow, adjust
  values and new text. Several tools' descriptions are shorter.
- c35986e: Page setup and untracked edits (43.3, ADR-0024): `session.pageSetup(handle | null, setup)` and the `page_setup` tool set a section's margins, orientation, size, columns, start, line numbers and page borders, or every section's, as one tracked `w:sectPrChange`, and remove a section break as a tracked deletion. The document's settings Word cannot track (mirrored margins, hyphenation, default tab stops, page color, watermark, properties) are refused unless the session is opened with `untracked: true`; then each is made with tracking off for its one transaction and listed in `Changed.untracked` and the answer. `toolsFor` takes `untracked`, and `edit_table`'s refusal of column edits names the option.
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

### Patch Changes

- 3bf9f5d: The tools' words cost a model less (43.9): about 24,300 characters with their schemas instead of 27,500, 28,300 instead of 32,600 with `--code`. `format_paragraph`'s `tabs`, `borders` and `lineSpacing` and `edit_table`'s `properties` are described in words and checked by the session (a wrong or missing `properties` is now answered with the properties there are); `object` says how to change an equation's text; a refusal to edit another's comment names `--review`; code mode's `run` lists each tool's methods on one line. `INSTRUCTIONS` now also say how to move a block, replace everywhere, that editing others' comments needs a reviewing session, and what an "Untracked" answer means; the MCP server's say where `document` comes from, what `compare` and `save`'s formats do, and name `--review` and `--untracked`.
- 68e5205: Insert ▸ Table: Word's grid picker (ten columns by eight rows of squares, those up to the
  pointer or the focus lit, the size shown above them) before Insert table… in the Table menu; a
  press inserts that table, one undo step. New messages: `Insert Table`, `{columns}x{rows} Table`.
  Core's `insertPageBreak` and `insertColumnBreak` no longer apply in a table's cell, where Foli's
  model holds none (the document then failed `parseDocument`); the toolbar's Page break is disabled
  there, and the agent's `insert` of a page break in a cell is refused with where one goes.
- Updated dependencies [2e119e5]
- Updated dependencies [d6f6577]
- Updated dependencies [1df4638]
- Updated dependencies [1b13ebc]
- Updated dependencies [4f6d814]
- Updated dependencies [8ea1509]
- Updated dependencies [471e4f1]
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
- Updated dependencies [4c3330a]
- Updated dependencies [9e77e19]
- Updated dependencies [42245fc]
- Updated dependencies [0cd96bf]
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
- Updated dependencies [ad79292]
- Updated dependencies [a038f56]
- Updated dependencies [11a20ae]
- Updated dependencies [5c65ab7]
- Updated dependencies [1302172]
- Updated dependencies
- Updated dependencies [27bd28e]
- Updated dependencies [7ad9aaf]
- Updated dependencies [6d244b4]
- Updated dependencies [78a067b]
- Updated dependencies [bc067cd]
- Updated dependencies [6e42cbc]
- Updated dependencies [45ddc97]
- Updated dependencies [2d77c89]
- Updated dependencies [d824bad]
- Updated dependencies [82d4b97]
- Updated dependencies [eb551a8]
- Updated dependencies [68e5205]
- Updated dependencies [d80857e]
- Updated dependencies [fc760e0]
- Updated dependencies [bf8ae2b]
- Updated dependencies [121745b]
- Updated dependencies [2701935]
- Updated dependencies [a254f86]
- Updated dependencies [2922452]
- Updated dependencies [6945bc6]
  - @folijs/core@1.11.0

## 0.4.4

### Patch Changes

- Updated dependencies [bfe5241]
- Updated dependencies [2896964]
  - @folijs/core@1.10.0

## 0.4.3

### Patch Changes

- @folijs/core@1.9.0

## 0.4.2

### Patch Changes

- Updated dependencies [cbfe172]
  - @folijs/core@1.8.1

## 0.4.1

### Patch Changes

- Updated dependencies [27ff32e]
- Updated dependencies [04bf62f]
  - @folijs/core@1.8.0

## 0.4.0

### Minor Changes

- 8d93bda: Text formatting (23.4): `formatText(handle, format, { on?, all? })` sets bold, italic, underline, strike, font, size, color, highlight and links on a paragraph or text in it, as tracked changes; `read({ formatting: true })` shows each paragraph's own run formatting (`Block.formatting`). The `format_text` tool, `read`'s `formatting` argument and `doc.formatText` in code mode. Table operations of several edits are all or nothing, and act on the row named in a vertically merged table.
- 7aa04b3: Inserting (23.6): `insertItem(handle, item, { where? })` inserts a picture (bytes, alt text, size read from PNG, JPEG or GIF and fitted to the page), a page or section break, a horizontal line, a footnote or an endnote, as tracked insertions; `imageInfo(bytes)`; the `insert` tool and `doc.insert`. `agentTools(session, host)` takes a `ToolHost` whose `picture(path)` gives the tools an image's bytes.
- a49809d: Paragraph formatting and lists (23.5): `formatParagraphs(handles, format)` sets alignment, line spacing, space before and after, indentation and bullet or numbered lists, as tracked formatting changes; `read({ formatting: true })` shows a paragraph's own properties; the `format_paragraph` tool and `doc.formatParagraphs`.
- b10816a: From a fresh model's trial (23.9): `read` shows a picture's alt text (`[picture: Revenue by month]`) and a table's style and header rows on its line (`Block.tableStyle`, `Block.headerRows`); `deleteBlock` says whether it made a tracked deletion or removed one's own insertion; the tools say what `insert_table`'s `header` does and what a new paragraph takes from its neighbour.
- aaae3e0: Review (23.8): `openSession(document, { review: true })` lets a session list (`changes()`), accept and reject (`acceptChanges`, `rejectChanges`, by id or "all") tracked changes, anyone's; `session.reviewing`; the `review` tool, offered only to a reviewing session (`toolsFor`).
- 230f4f4: Headers and footers (23.7): `read({ headers: true })` reads them after the body, each under the sections that use it, with handles `h1`…, `f1`… that the operations take (but `comment`, breaks and notes; their content controls are not filled); the read tool's `headers` argument. The instructions say so.
- 638c7c5: Tables (23.3): `insertTable`, `insertRows`, `deleteRows`, `setCells`, `tableStyles`, `setTableStyle`, `shadeCells` and `setHeaderRows` on a session, a table named by its handle or a cell paragraph's and its rows and columns as `read` numbers them, every edit a tracked change; the `edit_table` tool and their code-mode methods. `read` counts the grid columns a row leaves empty before its first cell (`gridBefore`), and marks a table whose formatting was changed as changed. Columns, merging, splitting and widths are refused: they cannot be recorded as tracked changes.
- f4f6e0b: The tools come with the package (23.1, ADR-0013): `agentTools(session)` gives a model loop each tool's name, description and JSON Schema, and a `run` that checks the arguments and answers in words; `AGENT_TOOLS` are the same over any session, `INSTRUCTIONS` what to tell the model once, `READ_LIMIT` the blocks `read` gives by default. `invalid` and the `JsonSchema` types moved here from `@folijs/mcp`, which re-exports the types.

### Patch Changes

- Updated dependencies [aaae3e0]
- Updated dependencies [d4b4d41]
  - @folijs/core@1.7.0

## 0.3.3

### Patch Changes

- fbd237f: A session tracks its edits whatever the document's own tracking switch says (`settings.trackRevisions`, new in `@folijs/core` 1.6), without changing that setting: a document saved with tracking off still gets the agent's edits as tracked changes, and is saved with tracking off. Works with `@folijs/core` 1.6 (a style or list the session adds is now undone with its edit, as in the editor).
- Updated dependencies [70f9683]
- Updated dependencies [74c437a]
- Updated dependencies [42fae0f]
- Updated dependencies [fdd1ea8]
- Updated dependencies [fb9277f]
- Updated dependencies [eb3818a]
  - @folijs/core@1.6.0

## 0.3.2

### Patch Changes

- 084bac7: What cost a model retries: find (the editor's and the agent's) looks through soft hyphens and zero-width spaces and takes a non-breaking hyphen as `-`; an agent refusal quotes invisible and look-alike characters escaped (`‑`) and never cuts a surrogate pair; `read` gives a table cell's grid column, the columns a merged cell spans and a vertical merge, and a table's grid columns. In the MCP server: a result over 200 000 characters is cut at a block's end and keeps its `(more: …)` line; `null` for an argument that may be left out is taken as leaving it out; a save the system refuses (a file open in Word) says so; a request that is not JSON-RPC 2.0 is answered with its id; `console.log` goes to stderr, never into the protocol.
- Updated dependencies [084bac7]
- Updated dependencies [d05fc3e]
- Updated dependencies [125371e]
- Updated dependencies [836abd3]
- Updated dependencies [7cd3e1e]
  - @folijs/core@1.5.0

## 0.3.1

### Patch Changes

- Updated dependencies [249ccb7]
- Updated dependencies [5aa59f0]
- Updated dependencies [06fb3e1]
- Updated dependencies [e13f0ef]
- Updated dependencies [5386935]
- Updated dependencies [989af53]
- Updated dependencies [fce706b]
  - @folijs/core@1.4.0

## 0.3.0

### Minor Changes

- e722812: `session.target(handle)`: where a block's content is in `session.editor`, as a `DocumentTarget` for core's `hint` or `goTo`, so an app can show an agent's change.

### Patch Changes

- Updated dependencies [85d54c1]
- Updated dependencies [753b774]
  - @folijs/core@1.3.0

## 0.2.0

### Minor Changes

- 4a9f01d: `session.checkpoint()`: marks the document as it is; `rollback()` takes back every edit made since (no tracked change left of them, every handle naming the block it named), `release()` keeps them. For a batch of operations that must all be done or none. One insert now takes 500 paragraphs at most, and one `replaceText` with `all` 500 places, and one replace, `fillControl` or `updateFields` writes 300,000 characters at most, its places together (for `updateFields`, what the fields' results hold: a document's own pictures and references count too): more is refused.

### Patch Changes

- Updated dependencies [4895bc9]
- Updated dependencies [fc6fdb8]
  - @folijs/core@1.2.0

## 0.1.2

### Patch Changes

- 6163844: `updateFields` leaves a table of contents as it is unless `contents: true` is passed. Built without pages, its entries came back with their page numbers empty, and nothing said so; now `text` says a table was left and how to build it, and when one is built, that its entries are new blocks whose page numbers are empty until Word updates the field. A comment's initials are each word's first letter or digit: "Claude (trial)" is `Ct`, not `C(`.

## 0.1.1

### Patch Changes

- d58907d: A read keeps every block on one line whatever the document holds: a carriage return, a line or paragraph separator (U+2028, U+2029) and a next-line character (U+0085) show as `↵`, as a line break does, in a block's text and in everything a document names that is shown (a style, a list number, a control's tag, title, items and value, a field's instruction and a merge field's name in what `updateFields` says; `styles()` and `controls()` give the names that way, and take them back that way). A document could otherwise start a line that reads as another block. A refusal that quotes a block's text quotes at most 2,000 characters of it.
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

## 0.1.0

### Minor Changes

- First release. An LLM agent reads and edits a document without computing positions: `openSession(document, { author })` gives the body as text with a handle per block (`read`), and operations that take handles (`replaceText`, `insertAfter`, `insertBefore`, `deleteBlock`, `setStyle`, `comment`, `controls`, `fillControl`, `updateFields`). Every edit is a tracked change in the author's name, for a person to accept or reject in Foli or in Word. Results are values: the blocks as they read now, or a refusal with a code and a message written for the model. No DOM and no Node built-ins. Unstable (0.x): outside the 1.0 promise of the other packages.
