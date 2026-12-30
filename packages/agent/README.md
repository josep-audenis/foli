# @folijs/agent

Agent editing for [Foli](https://github.com/josep-audenis/foli): a session over a document whose
edits are tracked changes in the agent's name, for a person to accept or reject in Foli or in
Word. No DOM and no Node built-ins: runs in Node, browsers, workers and sandboxes. Its only
dependency is `@folijs/core`, a peer at an exact version.

> **Unstable (0.x).** Outside the 1.0 promise of the other packages: its API may change in any
> 0.x release. Changes in `CHANGELOG.md`. `npm install @folijs/agent @folijs/core`
> (and `@folijs/docx` to read and write `.docx`, as below).

```ts
import { openSession } from "@folijs/agent";
import { exportDocx, importDocx } from "@folijs/docx";

const { document, package: pkg } = await importDocx(bytes);
const session = openSession(document, { author: "Agent" });
const read = session.read(); // { ok: true, text, blocks, next }
const out = await exportDocx(session.document(), pkg);
```

## Reading

`session.read()` gives the document's body as text, one block per line, as it would be with
every tracked change accepted:

```
[b1] Title: MUTUAL NON-DISCLOSURE AGREEMENT
[b6] heading 1, 1.: Definitions and interpretation
[b7] Clause, 1.1, changed, 2 comments: In this Agreement the following definitions apply:
[b11] table, 3 rows, 2 columns
[b12]   r1 c1, Normal: Item
[b20] not editable: w:sdt
```

- `[b7]` is the block's **handle**: what every operation takes. It names the same block for the
  whole session, whatever is edited around it. A new block gets a new handle; a block that is
  removed, or joined into the one after it, loses its own. (A paragraph is its paragraph mark,
  as in Word: Enter in the middle of one leaves the handle on the text after the caret.) Undo
  does not bring a lost handle back: read again.
- Then: where the block is in a table (`r1 c1`: row and grid column; `c1-2` a cell spanning two
  grid columns; `merged down` / `merged up` a vertical merge, its text in the top cell), its
  paragraph style, its list number, `changed`
  when it holds tracked changes, how many comments are anchored in it.
- A table's line says when its widths are wider than its page's text: `wider than the page by 2.1
  in` (it runs past the margin), or with `its columns narrowed to fit` (it is drawn in the text,
  words and figures breaking where they must). `session.autoFitTable("b11", "window")` fits it, or
  tracked, `setTableProperties("b11", { width: "100%" })`.
- After the colon, the text. A line break inside a paragraph shows as `↵`. What is not text
  stands in brackets: `[picture o1: Logo]` (an object, by its handle), `[note]`, `[page break]`, `[empty: Offer date]` (a content
  control not filled in yet). Deleted text, hidden text and field codes are left out.
- `read({ from: "b40", limit: 50 })` reads a long document in parts; `next` is the handle to go
  on from. `session.block("b7")` gives one block. `blocks` has the same as data.

`read`, `block` and every operation return a value: `{ ok: true, … }`, or
`{ ok: false, code, message }` with a message written for the model (`There is no block b99.
Handles come from read: [b1], [b2]…`). `styles()`, `controls()` and `document()` return theirs
bare. Only `openSession` throws: on a document that does not validate, or an empty author.

Headers and footers are read with `read({ headers: true })`, footnotes and endnotes with
`read({ notes: true })` (below).

## Editing

Every edit is a tracked change by the session's author. Each operation returns the blocks it
changed as they read now (`blocks`, and `text` in the read format), so there is no need to read
again.

```ts
session.replaceText("b25", "three (3) years", "five (5) years");
session.replaceText("b5", "Party", "Side", { all: true });
session.insertAfter("b11", ["A new clause.", { text: "Schedule", style: "Heading 1" }]);
session.insertBefore("b6", ["Recitals"]);
session.deleteBlock("b17");
session.replaceText(null, "acme", "Globex", { matchCase: false, wholeWord: true }); // everywhere
session.moveBlock("b30", "b12", "before"); // b30, a heading, with what is under it
session.setStyle("b21", "Heading 2");
session.comment("b25", "Why three years?", { on: "three (3) years" });
```

- **`replaceText(handle, find, replacement, { all })`**: `find` is text as `read` shows it,
  capitals and spaces included. It must be in the block exactly once, or `all` replaces every
  place. The replacement takes the formatting of what it replaces; `""` deletes. `↵` or `\n`
  is a line break. What `read` shows in brackets is not text and cannot be in `find`. Find
  looks through soft hyphens and zero-width spaces and takes a non-breaking hyphen as `-`; a
  refusal quotes invisible and look-alike characters escaped (`\u2011`). `matchCase: false`
  finds any capitals, the replacement taking the found text's (Word's Replace); `wholeWord`,
  whole words only. A `null` handle is Word's Replace All: every place in the body, headers,
  footers and notes (500 at most), the body's blocks returned and the others counted.
- **`moveBlock(handle, to, where)`**: a block of the body, or a heading with what is under it
  (to the next heading of its level or above), moved after the block `to` (or `"before"`), as
  Word's Outline view moves it: a tracked move (`w:moveFrom`, `w:moveTo`), or a deletion and an
  insertion when it holds a table. The moved blocks come back under new handles. Refused where
  Word's rules or a sound file forbid it: a block ending a section (an empty one is left behind
  by a heading), half a comment's, bookmark's or field's range, a content control's blocks
  parted, a table after a table; the refusal names which. A footnote's or endnote's reference
  (both ends would hold it) is refused, or moved untracked in a session opened with
  `untracked: true`, and listed. A comment in it is anchored at both ends, the old end's a
  copy, as Word writes a move.
- **`insertAfter` / `insertBefore(handle, paragraphs)`**: one paragraph or a list, next to a
  paragraph, a table or anything else read. A new paragraph is formatted as Enter there gives
  in Word: as the paragraph next to it (style, numbering, indentation), or after a heading as
  body text. One that names a `style` (by the name `read` shows) has that style only. The block
  keeps its handle; the new ones come back with theirs.
- **`deleteBlock(handle)`**: a paragraph, or a table with all its cells. It returns a sentence,
  not blocks. A paragraph that must stay is emptied instead, and the result says why: the last
  one of the document or of a cell, one before a table or other block that is not a paragraph,
  one that ends a section. Already empty, it is refused. A paragraph the session inserted
  itself goes for real.

- **`styles()`** lists the paragraph styles by the names `read` shows. **`setStyle(handle,
  style)`** puts a paragraph in one (by name or id, capitals do not count): a tracked
  formatting change, the paragraph's direct formatting kept.
- **`comment(handle, text, { on })`** comments a paragraph in the author's name: the whole
  block, or `on`, text that is in it once. A line break in `text` starts a new paragraph of the
  comment. Comments are not tracked changes: rejecting the session's changes leaves them.
  A locked content control takes comments, as in Word, and nothing else.
- **`comments()`** lists them, each thread's replies after its first: `[3] resolved, Bob
  (2026-11-20), on [b7] "net 30 days": text`, and `comments` with each one's id, author,
  date, `parent`, `resolved`, `block` and `on`. **`replyToComment(id, text)`** answers a
  thread, **`resolveComment(id, resolved = true)`** resolves or reopens it, anyone's;
  **`editComment(id, text)`** and **`deleteComment(id)`** (with its replies) take the session's
  own comments (a thread holding another's reply too), another's only in a session opened
  with `review: true` (ADR-0024).

Refusals a model can act on: `no-match` (with the block's text), `several-matches` (with how
many), `unknown-style` (with the styles there are), `gone`, `unknown-handle`, `not-a-paragraph`,
`read-only` (a locked content control, content Foli does not edit), `invalid` (an argument of
the wrong kind), `refused` (the document would not take the change). No method of a session
throws.

## Formatting

`formatText` changes a paragraph's text, or `on` text in it (`all`: every place it is), as a
tracked formatting change; what `format` leaves out stays. `read({ formatting: true })` adds a
line under each paragraph with the formatting its text has of its own.

```ts
session.formatText("b7", { bold: true, color: "1F3864" }, { on: "Total due" });
session.formatText("b7", { size: 14, font: "Arial" }); // the whole paragraph
session.formatText("b7", { link: "https://example.com" }, { on: "our site" }); // null: off
session.formatText("b7", { highlight: "yellow" }, { on: "TBD", all: true });
session.formatText("b7", { underline: "double", smallCaps: true, spacing: 1 }, { on: "Total" });
session.formatText("b7", { script: "superscript" }, { on: "2" }); // "baseline": back
session.formatText("b7", { case: "upper" }, { on: "due" }); // tracked: deleted and inserted
session.formatText("b7", { language: "fr-FR", noProof: true }, { on: "à payer" });
// [b7] Normal, changed: Total due: 40.
//        formatting: bold, color 1F3864: "Total due"
```

`formatParagraphs` formats paragraphs: one handle, or several (those next to each other become
one list). `read({ formatting: true })` starts a paragraph's line with its own properties.

```ts
session.formatParagraphs("b2", { align: "center", spaceAfter: 12 });
session.formatParagraphs(["b5", "b6", "b7"], { list: "numbered" }); // null: no numbering
session.formatParagraphs(["b8", "b9"], { list: { number: "(a)" } }); // as the first one looks
session.formatParagraphs("b9", { numbering: "restart" }); // or "continue", or the number
session.formatParagraphs("b6", { indent: "more" }); // in a list: a level deeper
session.formatParagraphs("b8", { indentLeft: 36, firstLine: -18, lineSpacing: { exactly: 14 } });
session.formatParagraphs("b2", { keepWithNext: true, outlineLevel: 1, shading: "D9E2F3" });
session.formatParagraphs("b9", {
  tabs: { set: [{ position: 432, alignment: "right", leader: "dot" }] },
  borders: { sides: ["bottom"], style: "double", width: 1.5 },
});
// [b2] Title, changed: Prices
//        formatting: paragraph centered, space after 12 pt
```

## Headers, footers and notes

`read({ headers: true })` adds the headers and footers after the body, each under a line saying
where it is used (in a read in parts, after its last part). Their blocks' handles are `h1`…,
`f1`…, and the operations take them, but for `comment` (Word keeps no comments there), breaks
and notes; a header's content controls are not listed or filled. `read({ notes: true })` adds
the footnotes' and endnotes' text last, each under its number and the block its reference is
in (`footnote 1, in [b4]:`), with handles `n1`… the operations take as a header's. A header or
footer where there is none comes from `pageSetup` (below).

```ts
session.read({ headers: true });
// …
// header of sections 1–2:
// [h1] header: Quarterly Board Report - Q1 2026
// footer of sections 1–2:
// [f1] footer: Page 1 of 3
session.replaceText("h1", "Q1 2026", "Q2 2026");
session.read({ notes: true });
// footnote 1, in [b4]:
// [n1] footnote text: [note mark] Procedure P-14, issue 3.
session.replaceText("n1", "issue 3", "issue 4");
```

## Review

A session opened with `review: true` may decide the document's tracked changes, its own and
others', as a person does in Word; without it, these refuse (an agent's edits are proposals).

```ts
const session = openSession(document, { author: "Reviewer", review: true });
session.changes();
// [c12] inserted, Bob (2026-11-20), in [b7]: "net 30 days"
// [c13] deleted, Bob (2026-11-20), in [b7]: "net 60 days"
session.acceptChanges([12, 13]);
session.rejectChanges("all", { author: "Bob" }); // every story too
```

## Page setup

`pageSetup` changes the page setup of the section a block is in, or of every section (`null`),
as a tracked change Word reads back (`w:sectPrChange`): margins, orientation, size, columns,
where it starts, line numbers, page borders, a different first page (`differentFirstPage`);
`removeBreak` removes the section break that ends it. Lengths are in points. `header` and
`footer` add one where the section shows none (`{ variant: "first" }`: the first page's; empty,
filled with `replaceText(h, "", text)` as a tracked insertion, as Word records typing there), or
make a section's its own copy (`{ linked: false }`).

```ts
session.pageSetup(null, { size: "a4", margins: { top: 54, bottom: 54 } }); // every section
session.pageSetup("b9", { orientation: "landscape", columns: { count: 2 } }); // b9's section
session.pageSetup("b9", { lineNumbers: { restart: "newPage" }, pageBorders: { color: "1F3864" } });
```

The document's settings Word cannot track either (the page color, the watermark, the
properties, mirrored margins, hyphenation, the default tab stops, different odd and even pages,
the note options `notes`, `convertNotes`), and linking a section's header or footer to the
previous one (`{ linked: true }`: Word drops the section's own without a revision) are
refused, nothing changed,
unless the session is opened with `untracked: true` (ADR-0024). Then each is made with tracking
off for its one transaction and listed in `untracked` and in the text: tell the person, as a
review in Word will not show it.

```ts
const session = openSession(document, { author: "Agent", untracked: true });
session.pageSetup(null, { pageColor: "FFF2CC", watermark: { text: "DRAFT" } });
// { ok: true, untracked: ["the page color", "the watermark"], text: "…Untracked (tell the person: a review will not show it)…" }
```

## Pictures, breaks, fields and objects

`insertItem` inserts what is not text next to or in a paragraph, as tracked insertions Word
reads (rejecting one in Word or Foli takes it out): a picture, a horizontal line, a table of
contents or of figures as a paragraph of its own; a caption below (`where: "before"`: above)
the paragraph's picture, shape or text box, or a cell's table; a page, section or column break
or a blank page at the paragraph's end (or start); a footnote, endnote, page number, date
field, cross-reference, equation (its linear form, Word's UnicodeMath), text box or shape at
its end or after `on` text. A header or footer takes pictures, lines, page numbers, dates and
equations.

```ts
session.insertItem("b4", { kind: "picture", data: bytes, alt: "Sales by region" }); // fitted to the page
session.insertItem("b4", { kind: "caption", label: "Figure", text: "Sales by region" });
session.insertItem("b1", { kind: "tableOfContents", levels: 2 }, { where: "before" });
session.insertItem("b9", { kind: "sectionBreak", start: "continuous" });
session.insertItem("b9", { kind: "footnote", text: "Source: 2025 accounts.", on: "revenue" });
session.insertItem("b9", { kind: "crossReference", to: "b3", show: "page" }); // a heading's handle, or a bookmark
session.insertItem("b9", { kind: "equation", math: "a^2+b^2=c^2" });
session.insertItem("f1", { kind: "pageNumber" });
```

A bookmark (Word cannot track it), a content control and a cover page (Word records a
control's own insertion in a way Foli does not write yet) are refused unless the session is
`untracked`, and then listed in `untracked`:

```ts
session.insertItem("b9", { kind: "bookmark", name: "Totals", on: "revenue" });
session.insertItem("b9", {
  kind: "contentControl",
  control: "dropDown",
  title: "Region",
  items: ["North", "South"],
});
session.insertItem("b1", { kind: "coverPage", design: "Banded" }); // null removes it
```

The tools take a picture by path: `agentTools(session, { picture(path) { … } })` gives them its
bytes (the MCP server reads it under its root); without it, pictures are refused.

## Pictures, shapes, text boxes, charts and equations

`read` names each object of the body with a handle, in its paragraph's text:
`[picture o1: Logo]`, `[text box o2]`, `[shape o3]`, `[chart o4: Sales]`, `[equation o5: x=2]`.
A text box's or shape's text follows the body, under its object, its blocks' handles `t1`…,
which the text tools edit as tracked changes. `object` takes an object's handle: alone, it says
what the object is (`o1: picture, 144 × 72 pt, wrap square, alt "Logo"`); `delete` and
`picture` (Change Picture: the new image keeps the width and layout) are tracked; the rest
Word cannot track, so they need `untracked: true` (ADR-0024): alt text, size, crop, rotation,
wrapping, position, moving with text, distance from text, order, alignment, a shape's or text
box's fill and outline, a shape's gradient, shadow, adjust values and new text, and a chart's
data and title (`chart`: categories, series with their names and values, the title or `null`).
`read` lists each chart's data after the body, a tab-separated row per category under its handle.

```ts
session.object("o1"); // what it is
session.object("o3", { delete: true }); // tracked
const allowed = openSession(document, { author: "Agent", untracked: true });
allowed.object("o1", { width: 120, wrap: "square", align: "center", alt: "Revenue by month" });
allowed.object("o4", { fill: "4472C4", shadow: { direction: 45 }, addText: "Open" });
allowed.object("o5", {
  chart: {
    categories: ["North", "South"],
    series: [{ name: "2024", values: [3, 5] }],
    title: "Sales",
  },
});
```

## Tables

A table is named by its handle (its `table, 3 rows, 2 columns` line), or by a paragraph's in one
of its cells; rows and columns are numbered as `read` prints them (`r2 c1`: rows as with every
change accepted, grid columns; a merged cell by its top cell). Each returns the table as it
reads now.

```ts
session.insertTable(
  "b4",
  [
    ["Item", "Price"],
    ["Tea", "3.50"],
  ],
  { header: true },
); // after b4
session.insertRows("b9", 2, [["Cake", "2.00"]]); // after row 2; "before" as a 4th argument
session.deleteRows("b9", [3]);
session.setCells("b9", [{ row: 2, column: 2, text: "4.00" }]);
session.setTableStyle("b9", "Light List"); // session.tableStyles() lists them; null: none
session.shadeCells("b9", "D9E2F3", { row: 1 }); // a row, a column, a cell, or the table
session.setHeaderRows("b9", 1);
// Table Properties and Style Options, in points: the table's, its rows' and cells' (43.5)
session.setTableProperties("b9", { width: "80%", alignment: "center", bandedRows: false });
session.setTableProperties("b9", { rowHeight: 18, verticalAlign: "center" }, { row: 1 });
session.setCellBorders("b9", { sides: "outside", style: "double", width: 1.5 }); // or "none"
```

`setTableProperties` takes `width`, `alignment`, `indent`, `cellSpacing`, `margins`,
`autoResize` and the style options (`headerRow`, `totalRow`, `bandedRows`, `firstColumn`,
`lastColumn`, `bandedColumns`) of the table; `rowHeight` (at least, or `{ exactly }`; the same
on several rows is Word's Distribute Rows) and `allowBreak` of rows; `cellWidth`,
`verticalAlign`, `cellMargins`, `wrapText` and `textDirection` of cells. Each is tracked as Word
tracks it (`w:tblPrChange`, `w:trPrChange`, `w:tcPrChange`), as are borders; `setCellBorders`
draws the edges named even where they are drawn already (Word's menu would take them off).

An operation of several edits (rows, cells, a new table) is all or nothing: one that is
refused partway takes back what it did. In a vertical merge, a new row's cell the merge goes on
through takes no text (give `""`: the text is the merge's top cell's); a row whose every cell is
merged, and a merge's first row without the rows it covers, are refused.

Inserting and deleting columns, merging and splitting cells, column widths, Distribute Columns
and AutoFit are changes Word does not track as revisions a review can reject (Word 16 marks no
inserted or deleted cell; it records a column's width only as the grid's, which Foli does not
model yet). They are refused unless the session is `untracked` (ADR-0024), and then listed:

```ts
session.insertColumns("b9", 2, 1, "after"); // count, where
session.deleteColumns("b9", 3, 1); // from column 3, count
session.mergeCells("b9", [
  { row: 1, column: 1 },
  { row: 1, column: 2 },
]); // first and last
session.splitCell("b9", 1, 1); // a merged cell back into its grid's cells
session.setColumnWidth("b9", 1, 100); // points; the table widens or narrows
session.autoFitTable("b9", "contents"); // or "window", "fixed"; "distribute": Distribute Columns
// { ok: true, untracked: ["the columns inserted in table b9"], text: "…" }
```

Each call is one undo step. Merging or splitting over rows inserted or deleted as tracked
changes is refused: accept or reject them first. The table keeps its handle; its cells' blocks
get new ones. AutoFit `contents` takes the table's
and its cells' widths off, as Word does: the columns fit their text when Word or Foli's view
next lays the table out (a session measures no text, so until then they keep their widths).

## Templates

A template's blanks are Word's content controls and merge fields. A read shows an unfilled
control as `[empty: Offer date]` and a merge field as `«CandidateFirstName»`.

```ts
session.controls();
// [{ id: "/word/document.xml#0", name: "offer_date", tag: "offer_date", title: "Offer date",
//    kind: "date", value: null, empty: true, readOnly: false, block: "b2" },
//  { name: "position", kind: "dropDown", items: ["Data Engineer", "Senior Data Engineer"], … }]
session.fillControl("offer_date", "2026-12-01");
session.fillControl("position", "Senior Data Engineer");
session.fillControl("remote", true);
session.updateFields({ data: { CandidateFirstName: "Ada" } });
```

- **`controls()`**: the body's content controls with their values, and the handle of the block
  each is in. Not those in a block deleted as a tracked change.
- **`fillControl(name, value)`**: the control with that `id`, else every control with that tag,
  else with that title. Text for a text control, one of its items for a drop-down list, a day
  as `yyyy-mm-dd` for a date (any other text is kept as typed, as Word does), true or false for
  a check box; `null` empties it (not a check box). Refused with what would work: the controls there are, a
  list's items, `read-only` for a locked control. When controls share the name and only some
  take the value, the result is ok and `unfilled` says which did not and why.
- **`addControlItem(name)`**, **`setControlProperties(name, properties)`**: a repeating
  section's new item (a copy of its last), and a control's title, tag, lock, list items, date
  format or line breaks. Untracked, so refused unless the session is `untracked`.
- **`updateFields({ data, contents })`**: updates the document's fields (dates,
  cross-references) and fills its merge fields from `data`, by name, capitals not counting.
  `text` says what was left as it was: merge fields without data, and page numbers, which need
  a page layout the session does not have. A table of contents is left as it is unless
  `contents` is true: built here, its entries follow the headings and their page numbers are
  empty until Word updates the field. It returns no blocks: read again.
- **`target(handle)`**: where a block's content is in `session.editor`, as a `DocumentTarget`:
  what core's `hint` and `goTo` take, to show an agent's change in a view of that editor.
- **`checkpoint()`**: marks the document as it is. `rollback()` on what it returns takes back
  every edit made since, as if none had been: no tracked change is left of them and every
  handle names the block it named; a style they added to the document is gone, and undo is
  as it was at the checkpoint. `release()` keeps them. One or the other, once. For a batch of
  operations that must all be done or none.
- One `insertAfter` or `insertBefore` takes 500 paragraphs at most, and one `replaceText` with
  `all` 500 places; one replace, fill or `updateFields` writes 300,000 characters at
  most, its places together (for `updateFields`, what the fields' results hold, counted as they
  are worked out): more is refused, to be done in parts.

## For the model

The session is a library: an app gives its operations to a model as tools. The tools come with
the package, with the words a model reads (names, descriptions, JSON Schemas): an app that runs
its own model loop writes no schema of its own (ADR-0013).

```ts
import { agentTools, INSTRUCTIONS, openSession } from "@folijs/agent";

const session = openSession(document, { author: "Agent" });
const tools = agentTools(session);
// Give the model INSTRUCTIONS (a system prompt's part) and, for each tool, its name,
// description and inputSchema. Pass each call it makes to the tool's run:
const answer = tools.find((t) => t.name === call.name)?.run(call.arguments);
// answer.text goes back to the model; answer.isError marks a refusal it can act on.
```

| Tool                            | The session's operations                                                                                                                                                                        |
| ------------------------------- | ----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `read`                          | `read` (`formatting`, `headers`, `notes`), `block`                                                                                                                                              |
| `replace_text`                  | `replaceText` (a block, or `everywhere`)                                                                                                                                                        |
| `insert_paragraphs`             | `insertAfter`, `insertBefore`                                                                                                                                                                   |
| `delete_block`, `move_block`    | `deleteBlock`, `moveBlock`                                                                                                                                                                      |
| `set_style`, `list_styles`      | `setStyle`, `styles`                                                                                                                                                                            |
| `edit_style`                    | untracked: `editStyle`; `styleList` (`list_styles` with `details`)                                                                                                                              |
| `set_look`                      | `look`; untracked: `setLook` (theme, colors, fonts, style set, paragraph spacing)                                                                                                               |
| `comment`                       | `comment`, `comments`, `replyToComment`, `editComment`, `resolveComment`, `deleteComment`                                                                                                       |
| `list_controls`, `fill_control` | `controls`, `fillControl`; untracked: `addControlItem`, `setControlProperties`                                                                                                                  |
| `update_fields`                 | `updateFields`                                                                                                                                                                                  |
| `edit_table`                    | `insertTable`, `insertRows`, `deleteRows`, `setCells`, `setTableStyle`, `shadeCells`, `setHeaderRows`, `setTableProperties`, `setCellBorders`; untracked: the columns, merging, widths, AutoFit |
| `format_text`                   | `formatText`                                                                                                                                                                                    |
| `format_paragraph`              | `formatParagraphs`                                                                                                                                                                              |
| `insert`                        | `insertItem`                                                                                                                                                                                    |
| `page_setup`                    | `pageSetup`                                                                                                                                                                                     |
| `object`                        | `object`                                                                                                                                                                                        |
| `review` (`review: true` only)  | `changes`, `acceptChanges`, `rejectChanges`                                                                                                                                                     |

A session's options shape its tools (`toolsFor`): `review` only with `review: true`, which also
lets `comment` edit and delete others' comments; without `untracked: true`, what only it makes
(a bookmark, a content control, a cover page, a control's properties) is left out of the
schemas, and each tool that makes changes Word cannot track says the session refuses them.

`run` checks the arguments against the schema and answers in words when they do not fit.
`AGENT_TOOLS` are the same tools over any session (`run(session, args, host?)`), for an app that holds
several: check a call's arguments with `invalid(args, tool.inputSchema)` first, as `agentTools`
does. Limits on how much a model may add are the app's (the MCP server has its own). `@folijs/mcp` serves these tools to MCP clients, over `.docx` files in a folder, and
its code mode gives a script the same operations.

## Showing what changed

In an app, the person sees the session's editor: give `session.editor` to `FoliCanvas` (or to
an `EditorView`). Once it is shown, core's `hint` marks a block the agent changed for a few
seconds, without moving the caret, from the handles the operations return. A new hint
replaces the one showing, so several changes are shown one after the other:

```tsx
import { hint } from "@folijs/core";
import { FoliCanvas } from "@folijs/react";

<FoliCanvas editor={session.editor} />;

// Later, once the canvas is on the page (before that, `hint` is false):
const result = session.replaceText("b12", "30 days", "45 days");
if (result.ok)
  result.blocks.forEach((block, i) => {
    const where = session.target(block.handle);
    if (where.ok) setTimeout(() => hint(session.editor, where.target, { ms: 2500 }), i * 3000);
  });
```

## Limits

Unstable: the API may change in any 0.x release. What is not there yet, and what rejecting the
agent's changes does not bring back exactly:
[limitations](https://github.com/josep-audenis/foli/blob/main/docs/limitations.md#agent-editing-folijsagent).
Which change a person makes in Foli's UI each tool makes, and which are still to come:
[agent parity](https://github.com/josep-audenis/foli/blob/main/docs/guides/agent-parity.md).
