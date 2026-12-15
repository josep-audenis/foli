# @folijs/mcp

## 0.4.1

### Patch Changes

- Updated dependencies [6e68876]
  - @folijs/core@1.12.0
  - @folijs/agent@0.5.1
  - @folijs/docx@1.12.0

## 0.4.0

### Minor Changes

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
- 471e4f1: `edit_table` sets table, row and cell properties, style options and borders as tracked changes; with `--untracked` it inserts and deletes columns, merges and splits cells, sets column widths, distributes columns and autofits, each listed as untracked (43.5).
- c35986e: `--untracked` (`FoliServerOptions.untracked`, ADR-0024): the tools may make what Word cannot track (the page color, the watermark, the document's properties and settings), each listed as untracked in the answer; off by default, such a change is refused. The new `page_setup` tool sets a section's page as a tracked change. `run` lists a script's untracked changes, and a change beside the body (a setting, the last section's setup) now marks the document unsaved.

### Patch Changes

- 3bf9f5d: The tools' words cost a model less (43.9): about 24,300 characters with their schemas instead of 27,500, 28,300 instead of 32,600 with `--code`. `format_paragraph`'s `tabs`, `borders` and `lineSpacing` and `edit_table`'s `properties` are described in words and checked by the session (a wrong or missing `properties` is now answered with the properties there are); `object` says how to change an equation's text; a refusal to edit another's comment names `--review`; code mode's `run` lists each tool's methods on one line. `INSTRUCTIONS` now also say how to move a block, replace everywhere, that editing others' comments needs a reviewing session, and what an "Untracked" answer means; the MCP server's say where `document` comes from, what `compare` and `save`'s formats do, and name `--review` and `--untracked`.
- Updated dependencies [471e4f1]
- Updated dependencies [2e119e5]
- Updated dependencies [d6f6577]
- Updated dependencies [1df4638]
- Updated dependencies [74b3432]
- Updated dependencies [c35986e]
- Updated dependencies [1b13ebc]
- Updated dependencies [3bf9f5d]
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
- Updated dependencies [297bcd7]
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
- Updated dependencies [51ceecc]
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
  - @folijs/agent@0.5.0
  - @folijs/core@1.11.0
  - @folijs/docx@1.11.0

## 0.3.4

### Patch Changes

- Updated dependencies [bfe5241]
- Updated dependencies [2896964]
  - @folijs/core@1.10.0
  - @folijs/agent@0.4.4
  - @folijs/docx@1.10.0

## 0.3.3

### Patch Changes

- @folijs/core@1.9.0
  - @folijs/docx@1.9.0
  - @folijs/agent@0.4.3

## 0.3.2

### Patch Changes

- Updated dependencies [cbfe172]
  - @folijs/core@1.8.1
  - @folijs/agent@0.4.2
  - @folijs/docx@1.8.1

## 0.3.1

### Patch Changes

- Updated dependencies [27ff32e]
- Updated dependencies [04bf62f]
  - @folijs/core@1.8.0
  - @folijs/agent@0.4.1
  - @folijs/docx@1.8.0

## 0.3.0

### Minor Changes

- 8d93bda: The `format_text` tool and `read`'s `formatting` argument (23.4); `run` counts a table method's changed blocks and deleted rows as they are.
- 7aa04b3: The `insert` tool (23.6): a picture from a .png, .jpg or .gif under the root, page and section breaks, horizontal lines, footnotes and endnotes; `doc.insert` in code mode.
- a49809d: The `format_paragraph` tool (23.5): alignment, spacing, indentation and lists.
- aaae3e0: `--review` (23.8): the `review` tool lists the documents' tracked changes and accepts or rejects them, by id or all; `FoliServerOptions.review`.
- 230f4f4: `read` takes `headers` (23.7): headers and footers, edited with the same tools; the instructions and `run`'s summary say so.
- 638c7c5: The `edit_table` tool (23.3): insert a table from data, insert and delete rows, set cells' text, a table style, shading and header rows, as tracked changes; and `run`'s table methods.

### Patch Changes

- f4f6e0b: The tools and code mode's `doc` methods are built from `@folijs/agent`'s definitions (23.1, ADR-0013). At that step (23.1) what a client lists was the same, to the byte; the new tools came after.
- Updated dependencies [8d93bda]
- Updated dependencies [7aa04b3]
- Updated dependencies [a49809d]
- Updated dependencies [b10816a]
- Updated dependencies [aaae3e0]
- Updated dependencies [230f4f4]
- Updated dependencies [638c7c5]
- Updated dependencies [f4f6e0b]
- Updated dependencies [aaae3e0]
- Updated dependencies [d4b4d41]
- Updated dependencies [d4b4d41]
  - @folijs/agent@0.4.0
  - @folijs/core@1.7.0
  - @folijs/docx@1.7.0

## 0.2.4

### Patch Changes

- Updated dependencies [fbd237f]
- Updated dependencies [70f9683]
- Updated dependencies [74c437a]
- Updated dependencies [42fae0f]
- Updated dependencies [fdd1ea8]
- Updated dependencies [fb9277f]
- Updated dependencies [eb3818a]
  - @folijs/agent@0.3.3
  - @folijs/core@1.6.0
  - @folijs/docx@1.6.0

## 0.2.3

### Patch Changes

- 084bac7: What cost a model retries: find (the editor's and the agent's) looks through soft hyphens and zero-width spaces and takes a non-breaking hyphen as `-`; an agent refusal quotes invisible and look-alike characters escaped (`‑`) and never cuts a surrogate pair; `read` gives a table cell's grid column, the columns a merged cell spans and a vertical merge, and a table's grid columns. In the MCP server: a result over 200 000 characters is cut at a block's end and keeps its `(more: …)` line; `null` for an argument that may be left out is taken as leaving it out; a save the system refuses (a file open in Word) says so; a request that is not JSON-RPC 2.0 is answered with its id; `console.log` goes to stderr, never into the protocol.
- b428204: A save no longer writes over the file another open document came from, or one another document saved since (even after it was closed): a save with a path there is refused, naming the other document, and a save without one takes the next free name. Before, saving a first document beside its file after opening that saved copy as a second document lost the second's saved edits.
- Updated dependencies [084bac7]
- Updated dependencies [d05fc3e]
- Updated dependencies [125371e]
- Updated dependencies [836abd3]
- Updated dependencies [0bc8328]
- Updated dependencies [a73c1e6]
- Updated dependencies [63d7e9a]
- Updated dependencies [5017c9d]
- Updated dependencies [1d7ba63]
- Updated dependencies [bf15217]
- Updated dependencies [7cd3e1e]
- Updated dependencies [4285724]
  - @folijs/core@1.5.0
  - @folijs/agent@0.3.2
  - @folijs/docx@1.5.0

## 0.2.2

### Patch Changes

- 5ed16bc: Code mode: a run's 10 seconds count from when its sandbox is ready, not from when its thread is started. On a busy machine starting the thread and QuickJS alone took seconds, and a short script could fail with "It did not finish in 10 seconds" without having run. The start has a limit of its own, 30 seconds ("The sandbox did not start in 30 seconds.").
- Updated dependencies [249ccb7]
- Updated dependencies [5aa59f0]
- Updated dependencies [06fb3e1]
- Updated dependencies [e13f0ef]
- Updated dependencies [5386935]
- Updated dependencies [989af53]
- Updated dependencies [fce706b]
  - @folijs/core@1.4.0
  - @folijs/docx@1.4.0
  - @folijs/agent@0.3.1

## 0.2.1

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
- Updated dependencies [e722812]
- Updated dependencies [85d54c1]
- Updated dependencies [753b774]
  - @folijs/agent@0.3.0
  - @folijs/core@1.3.0
  - @folijs/docx@1.3.0

## 0.2.0

### Minor Changes

- 4a9f01d: Code mode: started with `--code`, the server has a `run` tool that takes a JavaScript script over an open document, for a task that is the same step on many blocks. The script runs in a sandbox (QuickJS as WebAssembly, in a thread of its own, with limits on time, memory and calls) and sees only `doc`, the operations the other tools have. Every edit is a tracked change; a script that throws or is stopped changes nothing. Off by default.
- cc1527a: An open document may grow about 16 million characters, as it would be saved, past what it was when opened: a tool call or a `run` that would pass it is taken back and refused, so a session cannot make a document too large to save. Before, a document crafted for it could make one `update_fields` call (2,000 cross-references to heavily formatted text) end the server at the next save.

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
- Updated dependencies [4a9f01d]
- Updated dependencies [4895bc9]
- Updated dependencies [fc6fdb8]
  - @folijs/agent@0.2.0
  - @folijs/core@1.2.0
  - @folijs/docx@1.2.0

## 0.1.0

### Minor Changes

- First release: an MCP server over stdio (`npx @folijs/mcp --root <folder>`) through which an MCP client's model reads and edits `.docx` files in one folder, every edit a tracked change and every note a comment. 14 tools over `@folijs/agent`; saves beside the original, never over it unless started with `--overwrite`. Unstable (0.x).

### Patch Changes

- Updated dependencies [6163844]
  - @folijs/agent@0.1.2
