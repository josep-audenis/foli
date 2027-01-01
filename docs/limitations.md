# Known limitations

What Foli does not do yet, or does with caveats, as of 1.6.0 (`@folijs/agent` 0.3.3,
`@folijs/mcp` 0.2.3, `@folijs/collab` 0.1.0: Phase 21 fixed what an audit of 1.4.0 found, what it
left is marked "Phase 21" below; Phase 22's collaboration has a section of its own). Read it before you ship. The
owner decided on 2026-11-20 that each of these ships in 1.0 as a known limit (the one picked as a
blocker, pictures losing their images when copied into another document, was fixed first, in
12.11); 1.x minors may lift them. Details
and the reasons are in [architecture.md](architecture.md), [pagination.md](pagination.md) and
[ADR-0003](decisions/ADR-0003-rendering-and-input.md); what comes next is in the
[roadmap](roadmap.md).

## Not verified by hand

The editor is tested in Chromium, Firefox and WebKit (Playwright on Windows), but the manual
checks below have not been run yet, and some automated parts cover one engine only (IME
emulation exists only in Chromium; paste is not automated in WebKit). The project owner accepted them as open risks for 0.x
and again for 1.0 on 2026-11-20
([ADR-0003](decisions/ADR-0003-rendering-and-input.md#release-10-with-the-manual-checks-open-decided-2026-11-20);
checklist in [testing/ime.md](testing/ime.md)):

- **IME and dead keys** (Japanese, Chinese, Korean; accented letters): tested only through
  Chromium's emulation, including next to a page break. Not on real Windows, macOS, Android or
  iOS input methods.
- **Screen readers** (NVDA, VoiceOver): not tried, including read-only mode, the placeholder,
  and a paragraph split across two pages (it may be read as two paragraphs).
- **macOS key bindings** (Cmd/Option+arrows, Cmd/Option+Backspace, Ctrl+K/H/D), and Word's keys
  as [keyboard.md](keyboard.md) maps them there (Cmd for Ctrl, Option for Alt): some are the
  system's or the browser's before the page sees them (Cmd+H, Cmd+Option+D, F3).
- **Spellcheck and autocorrect** replacing a word at the end or start of a page.
- **Pastes from other editors and mail programs**: the test fixtures are hand-written
  approximations (a mail's: an invented one, copied from a browser). Word's, a spreadsheet's and a
  web page's are real copies of invented content (48.3), on Windows.
- **Safari**: tests run on Playwright's WebKit on Windows, not Safari on macOS or iOS.

## Content

- The editor holds schema v5 (Word's model, 8.7; tables and pictures, 10.3; stories, fields,
  content controls and notes, 11.3): paragraphs in styles (headings are Word's heading styles),
  lists as Word's numbering, run formatting, line and page breaks, links, tables, inline and
  floating pictures, sections with columns, headers, footers, footnotes and endnotes, fields,
  content controls and bookmarks (see below), charts (their data and title edited, Phase 45) and SmartArt shown (Phase 40);
  everything else Word has (groups of shapes, canvases...) is kept as opaque content, selected
  and deleted whole. Documents saved by 0.1.0 to 0.5.0 are
  migrated when loaded (a v4 document's opaque headers, notes and fields stay so until its
  `.docx` is imported again); 0.5.0 cannot read documents saved by 0.6.0, and 0.6.0 cannot read
  one holding custom node or mark types. Sections are laid out with their own page
  setups and columns (11.6); a continuous section with another page setup starts a new page, and
  a next-column section with another number of columns too. A paragraph split between columns of
  different widths is measured there by its share of the text, so a line can differ, and on
  read-only pages (`renderDocument`) a few words can repeat or go missing where it continues.
  Deleting a selection across a section break does not pass that section's header references to
  the next (Delete, Backspace at the break and `removeSectionBreak` do). The break itself is not
  drawn: an empty paragraph ending a section takes no room, as in Word, and the caret reaches it
  by the keyboard.
- Headers and footers are on the pages and edited there (11.7). While one is open its page fields
  show their stored results (the other pages show theirs). Moving between a header and the body takes a double click or the toolbar (no keyboard
  shortcut of its own). Headers are not dimmed while the body is edited, as they are in Word.
- Content controls (11.9) follow Word's rules for locks, placeholders and what each kind holds. A
  control bound to data shows what the file stores and cannot be edited: bindings are kept, not
  evaluated, and Word replaces such content with the bound value when it opens the file. A date typed
  in a date control is read but not reformatted; picked dates are written in English whatever the
  control's language. A control that removes itself when edited (`w:temporary`) stays; a group's
  fixed text can be edited; a picture control keeps its picture (no way to choose another). The
  placeholder text given to `insertControl` does not survive a save (no glossary entry is written),
  and a control's own tracked deletion is saved as its content's. An empty block control stays
  opaque. A date typed in a Russian or Ukrainian date control is not read as a date: the month
  names the browser gives are the standalone forms, the typed date uses another (Phase 21, found
  in review, not fixed).
- Fields (11.8) show their stored results until updated (F9, the Fields menu, `updateFields`,
  `view.print()`); the browser's own Print menu does not update them. Updated: `PAGE`, `NUMPAGES`,
  `SECTIONPAGES`, `DATE`, `TIME`, `SEQ`, `REF`, `PAGEREF`, `TOC`, `MERGEFIELD`. Any other field
  (`IF`, `STYLEREF`, form fields…), and a switch Foli does not follow (`TOC \c`, `\f`,
  `\l`, `\a`, `\s`, `\d`; `REF \f`, `\d`; the number words of `\* CardText`, `OrdText`,
  `DollarText`; a `\#` picture with backquotes, two points or a comma in its decimals), keeps its
  result and is reported; so does a reference to a missing bookmark or to a bookmark holding the
  field, where Word writes an error into the result, and bookmarks referring to each other, which
  Word lets grow at every update. `REF \p` and `PAGEREF \p` say "above", "below" and "on page" in
  English, whatever Word's language. A numbered table of contents entry's tab is 440 twips a level;
  Word works it out from the number's width. `\* MERGEFORMAT` keeps the old result's first run's look,
  not word by word. A `REF` to text over several paragraphs gets line breaks between them. Table of
  contents entries are plain: a heading's own italics are not carried over. Date names are in
  English. Codes shown cannot be edited there (Word's code editing, Shift+F9 for one field and
  Ctrl+F9 are not built); the last paragraph of a table of contents stays as an empty line under
  its code. A formula (`=`, 53.5) is followed with Word's functions, cell references and a `\#`
  picture; one with an error, with a named table (`Sales A1:B2`) or
  over Foli's limits keeps its result and is reported, where Word writes `!Syntax Error`; see
  [Tables](#tables). A field's own `w:dirty` is kept after an update. A `MERGEFIELD` with a date picture
  (`\@`) reads its value as a date only in ISO form (`2026-03-05`, a time after it or not); a
  date in a language's own numeric form (`5/3/2026`) shows as written (Phase 21: the document's
  language is not known there). A fraction in a roman, letter or ordinal number format shows its
  digits; Word's own output there was not checked (Phase 21).
- Notes: a note's lines take no widow or orphan control and `w:continuationNotice` is not drawn. A
  reference kept verbatim in opaque content takes no number. Footnotes set beneath the text in a
  section with columns go to the foot. Options apply to the whole document, not to one section.
  With columns Word sometimes ends an earlier column sooner than its notes require, and a
  paragraph holding a reference at the end of a column can move to the next page where Word ends
  the column with it. Number formats
  beyond Word's common ones show as decimal numbers. Shift+Alt+N is Foli's: Word has no such key.
- On Android, Backspace at a list paragraph's start removes its number, as on a desktop: the
  keyboard's delete of the boundary before the paragraph is taken as the key at a caret (19.7;
  emulated, untested on a device).
- The toolbar's colors are a palette (seven text colors, Word's highlights; an app gives the
  menus another one, and the browser's color field with `custom`,
  [api.md](api.md#toolbar-items): checked by its tests only, not by hand in each browser; a
  browser that reports every movement in the field makes an undo step of each); the built-in
  menus offer no color picker by default; any
  `#rrggbb` works through `setTextColor` (a highlight outside Word's is written as shading).
- Left and Right next to an opaque block treat Left as backward: in right-to-left text, Left at
  the start of a paragraph selects the block before it (left-to-right is the only direction the
  view handles fully).
- Up and Down next to an opaque block decide "first or last line" from the caret's on-screen
  box: at a position where the browser gives none (beside some line breaks) the browser moves
  the caret instead, past the block.
- Links:
  - A link address without a scheme that looks like a host name gets `https://`
    (`page.html` too): write `./page.html` for a relative link.
  - Links are not followed on touch devices (no Ctrl/Cmd+click), nor with a middle click;
    there is no hover preview of the address.
  - Mod-K opens the dialog only with a `FoliToolbar` for the editor; elsewhere it does
    nothing (the browser's own Ctrl+K is not run inside the document). With two toolbars for
    one editor, each opens its own dialog.
  - Relative links include `//host/path`, which goes to another site over the page's own
    protocol (allowed by the format; the protocol is still http or https).
- HTML paste keeps paragraphs, headings, lists, rules, links, colors, alignment, tables and
  pictures; fonts and sizes only with Keep source formatting (52.4), and spacing not even then: a
  web page's or a mail's is not read. A heading of theirs shows as this document's unless its look is
  written in the HTML. Tables (48.1): rows, header rows, merged cells,
  column widths, shading, borders and vertical alignment where the HTML (or a spreadsheet's own
  sheet) says them; not row heights, cell margins, rotated text or a number's format. A column
  without a width gets its text's, estimated, not measured. A table of more than 63 columns (Word's
  limit) or 5000 cells (those merged cells cover included), one more than 8 tables deep, and a
  plain box around a single cell are read as their text, a paragraph a cell. A spreadsheet's own
  sheet is read for 4 million characters of formatting, more than 5000 cells take: past that, cells
  keep their text but not what the sheet gives their classes. A table pasted alone with the caret in
  a table fills its cells from there: columns past the table's last are left out.
- Paste options (52.4): offered after a paste of formatted text, not for plain text, a picture alone,
  a link made from an address, or text into a content control. The button goes with the user's next
  change, undo included; when somebody changes the pasted text, or a comment, note, text box, style or
  list that came with it; when somebody writes right beside a paste that took the place of selected
  text; and in a header, footer or note when somebody changes anything there. Others see a switched paste taken away and pasted again: a caret
  of theirs inside it goes to its edge. Keep source formatting writes the difference as direct
  formatting, not a second style of the same name; a table style of a name the document has shows as
  the document's. Text dragged inside the document keeps its look whatever the default is.
- Paste Special reads what a page can: formatted text, plain text, a picture; not Word's objects,
  links to a file, or RTF.
- Pictures in pasted HTML (48.2): an image the HTML holds (`data:`) goes to the app's `upload`;
  without one, or when it fails, it is kept in the document up to 3 MB (10 MB in all); one in a format Word does not open
  (WebP, AVIF, SVG) is kept as a PNG. One named by a web address is never fetched: the app's
  `webImage` gives it, else it is a gray box with its alt text, an image like any other (it is
  saved, and Word shows it). An image still on its way when the paste is undone stays a box after
  redo; one that arrives after the view was made read-only still takes its box's place (the paste
  was made while editing was allowed). Word's own HTML holds its pictures or names them as files: those are read from the RTF beside
  it where the browser gives a page that (Chromium; not Firefox) and only when both hold as many
  pictures, all others being boxes; a picture Word gives only as EMF or WMF is a box.
- Word's and other editors' lists are read best effort: nested and numbered ones from hand-written
  fixtures, one bullet list from a real copy of Word's. Pasted text colors equal to black or white and
  highlights equal to white are dropped (defaults, or text from a dark page); colors on block
  containers (a web page's colored sections) and a link's own underline and color are not
  kept. A pasted
  plain-text URL becomes a link.
- Drag and drop of text (19.6): the selection dragged moves where it is dropped (pasted there,
  then deleted where it was: one undo step, tracked while tracking), copies with Ctrl or Option,
  and text dragged from another application is pasted where it lands. Selected cells are not
  dragged. The drop caret is the selection moved under the pointer (the dragged text is not
  highlighted meanwhile). A drop into another view of the same document, or between the body and
  a header, footer or note open on its page, copies rather than moves. Tested with synthetic drag
  events (a real `DataTransfer`), not the browsers' own drag of selected text; not on touch.
- Some Android keyboards split a paragraph without `beforeinput`, the browser changing the DOM:
  a paragraph split inside its text is read back and replayed as Enter (19.7; emulated,
  untested on a device). Such an Enter at a paragraph's very start or end (an empty paragraph
  added) is lost, and any other block or line break the browser adds is discarded with a `Foli:`
  console warning.
## Extensions, keys and the toolbar

Custom nodes and marks, plugins and toolbar items ([extensions](guides/extensions.md)).

- Node and mark views draw in the editor and, given the `extensions` (19.3), in `renderDocument`
  and `exportPdf` (a script setting `globalThis.foliPdfExtensions` in the page) and in headers,
  footers and notes as the pages show them; without them a custom node is its `.docx` text or its
  type in brackets and a custom mark is not drawn. Decorations and plugin views are the editor's
  only. On read-only pages, and in headers, footers and notes, what `render` returned is copied:
  the copies do not follow later changes to it (a chart drawn afterwards, a canvas's pixels) and
  `destroy` is not called; a custom block is kept whole unless taller than a page. In `exportPdf`
  a custom node whose attributes its spec refuses throws inside the page (Node validates without
  the extensions), and a script that fails prints the document without the views, silently. A custom block in a table cell is kept whole (it does not split between pages); a split
  block node view is drawn once per page (its `render` runs per part, each part's `destroy` when
  dropped). A node view's DOM is never read back: what it changes later is not checked, and
  `h`'s checks cover only what `h` makes. Decorations take body
  positions and nothing in tables' own nodes (tables, rows, cells); a decoration changing a
  block redraws and measures that block again. Find's marks and the selected field's shading stay
  on the Custom Highlight API and an attribute: decorations would redraw blocks for each match. Custom types
  are leaves and marks only (no custom containers in 1.x). A custom block node cannot be inserted
  or deleted as a tracked change (block content is tracked through paragraph marks).
  `setControlValue` with rich content holding an unknown custom type is refused.
- A copy holding custom content carries its Foli JSON in the HTML too, on one wrapping `div`
  (`data-foli-clipboard`), read back only when that wrapper is all the pasted HTML holds. An
  application that rewrites the HTML on the way (wrapping it in its own markup) loses the
  custom types: they paste as their text.
- An editor's schema is built once per extensions array and kept for it: do not change an array
  after giving it to `createEditor`, `parseDocument` or `exportDocx`; make a new one.
- `PluginSpec` is frozen for 1.x; the history plugin's state is internal, and collaboration is
  not part of 1.0 (steps, maps and mapping are public, which a later package needs).
- `extensions` (of `FoliEditor` and `useFoliEditor`) are read once: changing them after mount does
  not reconfigure the editor (a warning unless `process.env.NODE_ENV` is `"production"` at run
  time, which a bundle without `process` always shows; a new `key` makes a new editor, losing undo
  history and the selection). `plugins` follow the prop since 24.5 (`editor.reconfigure`).
- A toolbar wider than its place wraps, or with `overflow="menu"` puts whole groups under
  More: a group wider than the toolbar is then in the panel whole (its items are not split),
  and a change of an item's own width (a box showing a longer value, a late font) is not
  measured again. A tab that comes with the
  selection (`visible`) is not selected for the user, as Word's is not.
  People cannot change the toolbar themselves: an app does it over `items` or `tabs`.
- The Word ribbon (`wordRibbonTabs`) has the commands Foli has, in Word's places (Phase 49); Word's
  others have no button (Mailings and Draw no tab). The map in [roadmap.md](roadmap.md) says which
  phase brings which. Home keeps Undo and Redo, which Word shows in the title bar; Previous and
  Next go round the document's open comments; Resolve is a button, not only in the comment; Alt Text
  is for pictures, not shapes; Shape Format has no Text group.
- KeyTips are letters and digits, up to three each. They show on Alt released alone with the focus
  in the ribbon or an editable element, not checked with NVDA or JAWS; the title bar's quick access
  has none (Word's Alt+1, 2…). Ctrl+F1 may be the system's on macOS (the collapse button works
  there).
- Paste from the ribbon, quick access or the right-click menu reads the clipboard through the
  Clipboard API: HTML, plain text and pictures, not Word's RTF, so pictures copied in Word with
  text come with Ctrl+V only. Firefox and Safari ask the person each time; checked with a stand-in
  for the clipboard in those two, the real one in Chromium.
- What is pasted from there goes where it was asked: with another document opened, or the header, footer
  or note opened or closed, while the browser asks, nothing is pasted.
- Quick access holds buttons and menus; the app keeps the choice. Its order is the order they were
  chosen in.
- The list of undo steps (52.2) has this editor's own steps since the document was opened, 100 at
  most, and what an app dispatches without a name by what it did ("Formatting", "Change"). There is no
  list at Redo, as in Word.
- Repeat (52.3) is Ctrl+Y, and F4 with `wordKeymap()`; it has no button. Not repeated: a paste, a
  drag, AutoFormat, and what was done to one object or place (a picture's size, a comment's answer, a
  cross-reference to a heading, a dialog's change of one style or list), nor typing in which somebody
  else has written. When they replaced some of it by as much text of theirs, that is not noticed, and
  Repeat types theirs.
- The search for a command (52.1) has the items of the toolbar on the page and their menus' entries;
  not the File tab's, the symbols' and tables' grids, nor right-click menus'. A box or a gallery is
  shown in its tab, not used from the search; a list's choices are ("Font size: 24"). With a title
  bar alone it has quick access's buttons. The last used are kept while the page is open. Alt+Q
  does not open it on Apple's keyboards, which type a letter with it, nor in a browser or system
  that takes that key.
- One English text is one message wherever the toolbar shows it: a language that would say it in
  two ways has to choose one.
- Toolbar items of an app are buttons, menus of `ToolbarAction`s, boxes, color menus, buttons
  opening the app's dialog and the app's own controls. An app's dialog does not close when the
  document or the selection changes (the built-in ones do), and the toolbar takes
  ArrowLeft, ArrowRight, Home and End from an app's control unless the control stops them. An app item's state without `enabled` is
  a dry run of its command after every transaction, which costs what the command costs (a box
  or a color menu is not dry-run: it is enabled unless its `enabled` says no).
  `useCommand(command)` with a command made anew on each render dry-runs it on each render.
- Keys ([keyboard.md](keyboard.md)): `editor.handleKey` runs the plugins' keymaps only, not the
  view's own keys (they need the pages). A keymap cannot take a reserved key, nor the browser's
  editing commands that arrive without a key name (word and line deletion, the browser's undo
  and bold from its menus): those come through `beforeinput`. Plugin commands are typed only
  through `FoliCommands`: one an app does not declare there is reachable but untyped. Ctrl+Alt
  typing a character other than a–z or 0–9 is taken for AltGr (not every browser reports AltGr),
  so on a non-Latin layout Ctrl+Alt+F and Ctrl+Alt+D do not insert notes.

## Tables

- Autofit tables (Word's default) keep the column widths saved in the file while their content
  fits or wraps, and widen a column for what cannot break (a long word, a picture), taking from
  the others: the browsers' automatic table layout, close to Word's but not its algorithm. One
  that would come out wider than the text is laid out by Word's rule instead (47.2, measured:
  corpus/README.md, "Wide tables"): kept in the text, its columns narrowed and words and figures
  broken at their cells' edges, in the editing view, `renderDocument`, print and `exportPdf`, in
  headers, notes, text boxes and cells too. As in Word, a table still runs past the margin when
  its columns are fixed, when its own preferred width is wider than the text, or when its cell
  margins alone are. Apart from Word: a table that fits keeps its saved widths where Word lays it out
  anew; a merged cell's preferred width and margins are not weighed (its text is); a table is
  fitted to its section's first column, so in a section with columns of unequal widths one in a
  narrower column runs past it; a table with no `w:tblGrid` in its file is not fitted; the column
  beside a nested wide table may be up to 2.5 points wider; in a table fitted so, a
  picture wider than its column runs over the next cell.
  Border conflicts are resolved by the browser's `border-collapse`, close to Word's rules.
- A row splits across pages between its lines; a row in a vertical merge, or (in the editor and its
  print; `renderDocument` and `exportPdf` break it, as Word does) holding a nested table, moves whole
  to the next page.
- A key in a long table draws again only its row (500 rows of four cells: about 35 ms in the
  development build, [benchmarks.md](benchmarks.md#a-key-in-a-long-table)). The whole table is still
  drawn again at each key in an autofit table with a word wider than its column, in one where some row
  has a thicker left or right outer border than the row typed in (a thicker box round the header row:
  400 rows took 113 to 183 ms), in Safari in any autofit table, zoomed in, and in a cell that holds a
  table; and once for a row inserted or deleted, after the zoom changed, or for a change of the table's
  own properties or of most of its rows. (For the borders, the rows with the widest outer ones could be
  put, empty, beside the row that is measured: its columns would then come out as the table's.)
- **Table Layout's commands** (Phase 53, [ADR-0029](decisions/ADR-0029-tables-rearranged.md)): Sort,
  Convert Text to Table and Table to Text, Split Table, Split Cells, Insert and Delete Cells, Draw Table
  and Eraser are off while tracking changes. (Word records some of these and
  makes others without a word.) Insert and Delete Cells open for entire rows, and say why cells do not shift. A formula, a table moved, and rows inserted or deleted from the Insert and Delete
  Cells dialogs are tracked.
  - Sort is refused, with the reason, over cells merged down the table (as Word), when a field, a
    comment or a bookmark runs over several of the things sorted, when a content control holds more than one and not all of them, when a section ends among them, and for paragraphs with a table between them. The order is the browser's for the language
    (`Intl.Collator`): punctuation and hyphens can come out otherwise than in Word. Letters' case does not count, as in Word. A repeated header row
    always stays at the top (Word sorts it too unless told). A date is read in the language's order of day
    and month, with or without its names ("mar" before a date in figures is a Tuesday, else March); what is none comes first, as in Word. There are no Options
    (case sensitive, sort a column only, another separator, sorting language).
  - Text to table makes the table in Word's Table Grid (Word: no style), its columns as wide as each other; there is no AutoFit
    choice in the dialog, and nothing in a content control, over a page or column break or a section's end is
    converted. Both conversions are refused over tracked changes.
  - Split Cells splits a cell merged down several rows only into a number that divides them, as Word.
    Insert and Delete Cells are refused where a merged cell is in the way of the shift. The rows they leave
    of different lengths are drawn and saved so (`w:gridAfter`).
  - A formula reads numbers and writes its result with the separators of its text's language, where Word uses
    the computer's: a document in English updated in a Word on a computer with decimal commas can give
    another total there. Where the comma groups figures, as in English, `=MAX(100,200)` is one number and
    `=IF(1>0,100,200)` has an argument too few: write a space after the comma (the dialog says so). What
    an English Word reads there was not checked. A space between figures parts two numbers in every language, as Word does in Spanish. A percentage counts as its hundredth, as in Word. The dialog changes the formula the caret is in or beside (of two that touch, the one before it), or the one selected with nothing else. Results follow an update of the fields (F9,
    Update Fields), not typing, as in Word. The dialog has no Paste Bookmark box (type the name), and offers six number formats beside what one types.
  - Draw Table and Eraser work with a mouse or a pen on the body's pages, not in a header, footer, note or text box, and
    not across pages; the eraser joins two cells at a time, and where two make no rectangle it only takes
    the border off. A drawn table is inserted in the text where it was drawn, not at the very spot. From the keyboard: Insert Table,
    Split Cells and Merge Cells. In Web Layout they work on its one sheet.
  - The "+" and the table's handle are for a mouse, on the body's tables outside other tables, and are not
    offered to assistive technology: Insert Above, Below, Left and Right, Select Table, and Move table up
    and down (Table Layout ▸ Select; Alt+Shift+Up and Down with all of the table selected) do the same.
    A table is not dragged into a header, a cell or another document. While tracking there is no "+" for columns.
  - Gridlines are off again when the document is opened again (Word remembers).
- Rows pasted into a table fill its cells from the selected one; columns beyond the table's are
  dropped (not reported).
- A column's width is set by dragging its border with a mouse (not by touch) or from the keyboard (Table, Column width…: the
  selection's last column, the next one giving the difference and keeping 0.1 inch, so the
  dialog's range depends on it; a merged cell sets only its last column); a nested table's column
  borders cannot be dragged. Nested tables are drawn whole with their parent's row.
- Table styles: banding, the first and last column and inside borders count cells, not grid
  columns, so a table with merged cells or rows starting late (`gridBefore`) may be formatted
  differently from Word; a style's whole-table conditional format (`wholeTable`) is kept
  and exported but not applied; where Word lets a table style's paragraph properties win over
  the Normal style's, Foli uses Normal's.
- A cell's text direction (36.5, drawn since 42.10): top to bottom (`tbRl`, `tbRlV`) and
  bottom to top (`btLr`) are drawn so, from the cell's own `w:textDirection` (not a table
  style's), in the editing view and in `renderDocument`, print and `exportPdf`; `lrTbV` and
  `tbLrV` (East Asian text turned, which Word's dialog does not set) are drawn horizontal. The
  row grows to the text's length, wrapped into more lines at the page's text height (the
  document's last section's; Word also wraps it at an exact row height, Foli does not); a row
  with vertical text breaks across pages only between rows, in both renderers, so a vertical
  cell's text longer than a page of the cell overflows the page (42.10); a paragraph's
  own alignment does not move it along a row taller than it. In vertical text the arrows and
  Shift+arrows are the browser's (no cell selection grows from there by Shift+arrows): in
  Chromium they follow the text; Firefox moves backwards for the arrow along bottom-to-top
  text; WebKit leaves the cell for the arrow along the text. Typing and clicking to place the
  caret are as elsewhere.
- In WebKit, an automatic-layout table whose cells have left and right margins (every table
  Insert Table makes since 42.17, on Word's Normal Table) is drawn with columns up to about 13
  twips off the grid at 200% zoom (WebKit's automatic table layout): the model's widths are
  right and Word draws them as saved; a ruler handle sits on the border as drawn.
- Cell borders (36.5): diagonal borders are drawn from the cell's own, not a table style's. The pen's
  colors are Word's standard ones and Automatic (no theme colors or More Colors…: a border drawn
  with it does not follow the theme), and its line
  styles nine of Word's; the pen is the page's (every editor's toolbar shares it, as Word's is
  the application's). The Border Painter paints with a mouse press near a cell's edge (not by
  touch, not by dragging along edges), in the body's tables, not in a header's, footer's, note's
  or text box's. Cell spacing is drawn as none.
- AutoFit Contents (36.4, 42.11) fits the columns to their text by Word's rule (47.2; within a
  few points), once: they do not follow
  later typing until it is run again (Word refits an autofit table as its text changes) unless the
  table outgrows the page. The columns of a
  nested table, of a table in a header, footer, note or text box, and of any table without a
  view (`autoFitTable("contents")` alone) are not fitted: Word fits them when it opens the file. Distribute Rows evens out the rows at the heights drawn on the pages in view. The
  corner handle scales the rows drawn on its page only. Row borders and the corner are dragged
  with a mouse, not by touch or from the keyboard (Table Properties sets the same), on top-level
  tables of the body; Distribute Rows measures those, and a table in a header, footer, note or
  cell at the heights its rows set. AutoFit Window scales the grid to the text width of
  its section (the first column's; in a header, footer or note the last section's), less the
  table's indent (Word reckons the 100 % against the table's own place).
- Table Properties (36.3): Text wrapping is shown, not set (a floating table, `w:tblpPr`, is kept
  as read; Foli makes none and draws it in the text's flow), and there is no Positioning… (Phase 64). Cell spacing and default
  margins are in Table Layout ▸ Cell Margins. A column's width is not set while tracking changes (Word records it; Foli does not).
  Preferred widths are lengths or percents, not Word's Auto for a cell. A table's alignment of
  Right uses `right`, not the bidirectional `end`.
- Word's table style gallery (36.2): a style's colors are computed from the theme, within one level per
  channel of Word's own (its rounding is not public), and follow it (55). A built-in style Foli adds (Table Grid,
  Normal Table since 42.17, a gallery style) has no `w:uiPriority` or revision id, so Word's
  Styles pane orders it differently from Word's own copy; conditional formats Word writes with an empty `w:tblPr` are written without
  it; a new style's conditional formats are written from the model (what a condition copied from
  another style kept only in its `ext` is not). The gallery shows the document's own table styles and Word's 105 (not Word's older styles
  it hides, nor Modify, Clear or New Table Style). Its previews are drawn from the styles'
  resolved fills, borders and text colors, not Word's thumbnails. The Table Style Options are
  toggle buttons, not check boxes.
- An exact row height is drawn as a minimum (a cell never clips its content), and contextual
  spacing between paragraphs in a cell is not applied.
- Copying cells: a row with no cell of its own in the selected columns (a gap Word leaves with
  `gridBefore`/`gridAfter`) is left out of the copy, so pasted rows after it land one row
  higher.
- `renderDocument` (read-only) draws a vertically merged cell as an empty cell under the first
  (with any inside border between them); the editing view draws it as one cell.
- Page agreement in cells: 277 of the corpus's 280 cell paragraphs are on Word's page; the
  three others are one row of 02's fee table that Word moves to the next page and Foli keeps on
  the first.
- A text range across cells deleted through the API (not a cell selection) empties the cells in
  document order between its ends, not Word's rectangle.
- While tracking, text in cells is tracked as everywhere; of the table's structure rows are
  (inserted and deleted as Word records them), and so are header rows, table styles and cell
  shading (as Word's `w:trPrChange`, `w:tblPrChange`, `w:tcPrChange`, 23.2). Column commands,
  merging and splitting cells, column widths and what Phase 53 added (above) are refused: Word records them as cells
  inserted and deleted (`w:cellIns`, `w:cellDel`), a grid change (`w:tblGridChange`) and cell
  formatting together, which Foli does not model. A recorded change Word wrote is read, shown in
  the list of changes and accepted or rejected; rejecting one that restores a cell's span or
  vertical merge can leave the row's cells not matching the grid. Its previous properties are
  the ones Foli models: on rejecting, what it does not model stays as it is now. A table style's own definition cannot be changed (a changed one is refused on
  export).
- A table the model cannot hold stays opaque (a page, column or section break in a cell, and
  the other cases in the [docx README](../packages/docx/README.md)).
- IME in table cells is tested in Chromium only, as everywhere else.

## Pictures

- Pictures are inline or floating (wrapped square and top-and-bottom, behind and in front of
  text); tight and through wrapping are shown as square, and text goes on one side of a square
  picture only (the side with more room). Linked images stay opaque, and so do floating
  pictures positioned by `simplePos`, hidden, or sized relative to the page.
- Charts and SmartArt (Phase 40, ADR-0022) are drawn from what Word cached in their parts.
  SmartArt's text is not edited; a chart's data and title are (Phase 45, below). Charts are drawn by Foli's own SVG
  code (40.2): column, bar, line, area (clustered, stacked, 100%), pie, doughnut and scatter, in
  Word's default look whatever style the part names; no axis titles, trendlines, error bars,
  secondary axes, logarithmic scales, per-point bar colors, area charts' data labels, or data
  labels other than values (beside a point, outside a bar's end, in a stacked bar's middle, on a
  doughnut's ring). A pie's data labels go inside a wide slice and outside a narrow one, not
  where Word's best fit puts each. A line breaks at an empty cell whatever `c:dispBlanksAs`
  says; labels too close are skipped and too long cut, roughly as Excel does. Radar, bubble, stock, surface, 3-D and combination charts are drawn as a
  placeholder (their box, border and title). SmartArt is drawn from the drawing Word cached
  (40.3): its shapes through Phase 34's shapes and their text wrapped in their boxes; no shadows,
  glow, 3-D or transparency (a box filled at 90% is drawn solid), and a graphic whose file has
  no cached drawing (some producers write none) is a placeholder. Resized, SmartArt's cached
  drawing is stretched to its box, where Word lays it out anew. Its text is wrapped as Foli
  measures it (justified text is drawn left-aligned, a bullet sits before the text rather than at
  Word's hanging indent, in the shape's font), 20 000 characters at most per graphic; without alt
  text it is named for screen readers by its shapes' words. Word 2016's newer charts (waterfall, treemap…,
  `cx:chart` in `mc:AlternateContent`) and a chart or diagram whose part cannot be read stay
  opaque. A graphic refers to its parts: it is exported with its original package only. A copy
  pasted in its document gets copies of its parts; pasted from another document, from a header,
  footer, note or text box, or into one, a chart or SmartArt graphic is left out (Word would copy
  its parts there), and a header unlinked from the previous section (Link to Previous off) gets a
  copy without its graphics. A graphic is selected, moved, wrapped, ordered and deleted as a
  picture and resized freely as a shape is (Shift keeps its ratio); its Format tab has Arrange and
  Size. It does not turn, and its data and text are not edited.
- A chart's data (Phase 45, ADR-0025): Chart Design ▸ Edit Data edits its categories, series
  names, values and title in a grid in the editor, not in Excel: no formulas, number formats,
  hidden rows or other sheets are shown, and a value is a number (a date category typed as
  `2024-01-31`, as a number, or as the chart already shows one). The embedded workbook's cells are written where the
  chart's formulas point, the ranges grown or shrunk; its other cells, sheets and styles are kept,
  a cell holding a formula is overwritten only when its value changes (and Excel's calculation
  chain is then dropped, which Excel rebuilds). Only the title's text is edited for a chart whose
  data is in a linked workbook, has no workbook, is a kind Foli does not draw, or whose formulas
  span several ranges or filtered series, whose caches count other than their ranges or are
  multi-level, more than 4096 rows or a 1904-dated workbook's dates; a chart in a document
  imported before schema 18 is edited once the file is opened again. A workbook Foli cannot read (an unexpected table, a corrupt part) keeps
  its cells and gets the new cached values only, as before Phase 45: Word shows the new values
  until Edit Data reads the old ones again. The edit is not tracked (Word records none) and is one
  undo step; an agent needs `--untracked` (ADR-0024). A new chart, a chart's kind, style, axis
  titles and the parts Phase 40 does not draw are not edited.
- Pictures, charts and SmartArt graphics are handled as Word's (Phase 44): eight handles, a
  drag that moves a float (and its anchor), Alignment Guides, an in-line object dragged into
  the text, the broken picture. Not as Word:
  - Word's Lock Anchor is not read or kept: a dragged float always takes the paragraph it is
    dropped on as its anchor. A float placed from a character, moved to another paragraph, is
    placed from the column (its first column on a page with several). Dropped on a paragraph that
    runs onto another page, only its offsets change. While tracking changes a float is not moved
    or resized (Word would record a formatting change Foli does not write).
  - An object resizes from 8 px to 2112 px (22 in) a side. A turned object's resize
    and a resize with Alt or Ctrl show no guides. Guides come from the page's margins and center,
    the paragraph nearest the object (not one in a table or a text box) and the other floats; an
    in-line drag has none.
  - An in-line object drops where the schema lets text hold it; the body's objects do not drag
    into an open header, footer or note. A selected object takes the touch (`touch-action:
    none`): a finger on it does not scroll the page.
  - The broken picture's words are in the page's language (`<html lang>`, else the browser's),
    not the editor's `locale`. A header picture whose image fails in an editor inside a shadow
    root shows the browser's broken image (its clone has no listener there). A picture's own
    image fails before Foli knows why: no "the linked file was moved" as Word says.
- Text boxes (Phase 33) are modeled: their text a story, the box a floating anchor (ADR-0016).
  Drawn (33.2) as Word places them, on the editing view's pages, `renderDocument`'s, in print
  and `exportPdf`: their fill, a solid line (its width and color; dashes and effects not
  drawn), their text inside at the insets, cut off at the box's height unless it grows to fit.
  A floating box is laid out as a floating picture is, with the same limits (above). A page
  field in a header's box shows its stored result on every page; custom nodes in a box are
  drawn by their extension in `renderDocument` and print, as their text on the editing view's
  pages; a box deleted as a tracked change is not struck through (as a picture). A copy's HTML
  leaves the box out (Foli's own clipboard format keeps it). Edited (33.3) where it is drawn: a
  press in a body's box opens its story there (the body read-only around it, as a note opens),
  Escape leaves it selected, a press outside puts the caret there. While a box is open it keeps the size it had (a
  box that grows to fit its text grows once closed). A header's or footer's box is drawn but
  not opened from the body (open the header; shortcut), and Insert ▸ Text Box puts a box in the
  body only: a 2 by 1 inch box at its paragraph's top left, wrapped square, white with a thin
  black line, not drawn by dragging. A copy pasted is a box of its own (its text copied, a new
  id); a box pasted into a header, footer, note or box is left out. The word count's "include
  notes" counts the body's text boxes too (not one deleted as a tracked change), as Word's option
  does, and counts them whole when only the selection is counted, as it does notes. A rotated box
  and text in another geometry are shapes (Phase 34). A linked box (text flowing from one box to
  the next), a box in a group or filled with a picture stay opaque, and so does a box in a
  note, a comment or another box (Word allows none of these three). A box's fill and line keep their link to the
  theme (55); a VML-only box's are plain colors. A changed box
  loses its VML copy for Word 2007, and a VML-only box that changed is written as DrawingML.
  The agent reads a body's box's text after the body (43.7); a header's box's text it does not
  read.
- Shapes (Phase 34, ADR-0017) are read from Word's DrawingML (`wps:wsp`) with their geometry,
  turn, flips, fill, gradient, line, dashes and arrow ends, a theme's style as widths and colors that
  follow the theme (55). A shape's outer shadow (42.12: `a:outerShdw` in its own `a:effectLst`, or without one
  its style's, `a:effectRef` into the theme's effect styles; its color an RGB, black, white,
  system or plain theme color at any opacity) is drawn, sized and offset as Word's, not turned
  with the shape whatever its `rotWithShape` says; a skewed (perspective) shadow, a shadow color
  with a tint or shade, and the other effects (inner and preset shadows, glow, soft edges,
  reflections, 3-D) are kept in the file, not drawn. A shadow written by Foli is an RGB color
  with its opacity, not the file's theme or preset color; the effects around it stay. No Shadow
  over a style's writes an empty `a:effectLst` (Word also keeps the shadow hidden in an
  extension; Foli does not). A document saved before 42.12 has its shapes' own shadows read
  from what it kept, not its styles' (core has no theme effect styles): those stay in the file
  and are not drawn until the `.docx` is imported again. A custom dash is drawn solid (and kept in the file while the line's dash is not changed).
  Colors are read without their transparency (`alpha`): a semi-transparent fill is drawn opaque.
  A line that came from the theme's style, once changed, is written without the theme's corner
  join and cap (Word's defaults then). A group, a drawing canvas, a shape filled with a picture or a
  pattern, a linked text box, vertical text in a shape, a VML-only shape (Word 2007), and a shape
  in a note, a comment or a text box stay opaque. A changed shape loses its VML copy for Word
  2007. Shapes are drawn (34.2) as SVG from DrawingML's own definitions for about 50 presets
  (Word's gallery's lines, rectangles, basic shapes, block arrows, stars, callouts and some
  flowchart shapes) and from a file's custom geometry; any other preset (cloud, ribbons, scrolls,
  action buttons, the rest of the flowchart and callout shapes…) is drawn as its bounding
  rectangle with its fill and line. A turned shape turns its text with it; flips mirror the
  drawing, not the text. A path gradient is drawn round from the middle (its fill-to rectangle
  not followed). A line end is never drawn smaller than a 1.5 pt line's. Until 34.4 a shape's
  text is edited as a text box's (34.4: a press in it, or typing on the selected shape). A
  selected shape moves by its body (floating ones; one in line moves with its text), turns by
  its handle (Shift by 15°), resizes by its corner (Shift keeps the ratio) and has its preset's
  yellow adjustment handles (none for a custom geometry); a touch selects it but does not drag
  it. A press on a shape's text selects the shape; a press in the selected shape's text, or
  typing on it, writes there (the first character typed is undone apart from the text made for
  it: two steps). Moving, turning, adjusting and giving a shape text are refused while tracking
  (Word records none of them). Adjustment handles have no keyboard way; turning has the Layout
  dialog's Size tab. Shape Format (34.5) offers Word's first two rows of shape styles (Colored
  Outline, Colored Fill) for the theme's dark color and six accents, plain fill and outline colors,
  Word's line weights and dashes, arrows for lines, and (42.12) Shape Fill ▸ Gradient's No
  Gradient and its light and dark variations of the shape's color (the eight linear directions
  and From Center, a linear one
  scaled with the shape as Word's) and Shape Effects ▸
  Shadow's No Shadow and nine Outer presets. A gradient's other presets, More Gradients, pictures,
  textures, patterns, the Inner and Perspective shadows, Shadow Options, the other effects (glow,
  soft edges, reflection, bevel, 3-D rotation), WordArt styles and the Format Shape pane are not
  offered (a file's gradient is kept until another fill is chosen). The gradient's light and dark
  variations are taken from the shape's fill, which for a gradient read from a file is its first
  stop. A text box takes no gradient or shadow from the ribbon. A style's text color is written into
  the shape's style (`a:fontRef`); a shape without text
  reads none, so a style chosen for it writes its color at each save.
  Insert ▸ Shapes (34.3) offers the shapes Foli draws (Word's
  gallery has more), named in English whatever the toolbar's language, and puts a shape in the
  body only (shortcut, as text boxes), anchored at the start of the paragraph pressed; drawn from
  a paragraph's second page, its offset counts from the paragraph's first. The agent reads a body's
  shape's text after the body (43.7), not a header's.
- A picture whose resource is a web `url` is fetched by the view as soon as it is shown (with
  no referrer) unless the app's `resource` resolver returns `null` for it: for JSON documents
  from untrusted sources, resolve or block such URLs.
- An imported `.docx`'s images stay in its package until `embedImages` or `uploadImages` (46)
  keeps them with the document. They keep the pictures Foli models: an image in content kept
  verbatim (an old VML picture) and a chart's parts need the package, and a
  document that refers to them cannot be exported without it.
- A floating picture is laid out with its paragraph; a square or top-and-bottom picture placed
  against the page or its margins vertically is drawn at its paragraph's top, horizontal
  positions count the paragraph's indents, several floating pictures in a paragraph stack
  instead of sitting side by side, and a picture reaching past the page's text makes the page
  taller instead of moving to the next page. Positions are against the last section's page; a
  horizontal position against a character is drawn against the column. A picture's or text box's wrapping
  and position change through Layout Options (33.4: the button beside it, Layout ▸ Arrange's
  Wrap Text and Position, Picture Format's), written into its drawing, keeping the rest (a new
  tight or through wrapping gets the object's rectangle as its polygon). Made floating from in
  line, it starts where it was drawn; made in line, it goes to its place in the text. Word's
  Position presets align it in the margins, but a square or top-and-bottom object placed
  against the page or its margins vertically is drawn at its paragraph's top (above), so
  Position moves it sideways only on the page; behind and in front of text it goes where
  Word puts it. Not while tracking changes (Foli does not record a layout change, nor Word
  in a way Foli reads).
- Bring Forward and Send Backward (33.6) put the body's floating objects in an order and store it
  on every one of them (`zOrder`, written as `relativeHeight`). Before the first move a file's
  own `relativeHeight` is not read: its objects count in document order, so that first move
  starts from document order, not from how the file stacked them. Objects behind text and in
  front of it share the one order, as in Word; a header's objects are not in it. An object added
  after a move (inserted, pasted) has no place yet and is drawn under the ordered ones until the
  next move. Word's
  Align aligns an object in the margins only (not to the page, nor several objects to each
  other: Foli selects one object at a time). A text box's contextual tab is a Shape Format tab
  with Arrange and Size only (Phase 34 adds the rest).
- A picture or text box behind text cannot be clicked where text covers it (select it with the
  keyboard). A picture or box in an open header, footer or text box changes its layout without
  being measured: made floating, it starts at its paragraph's top left; fixed on the page, it
  keeps its offset. One made floating in a paragraph split across pages is measured from the
  part on its page.
- A floating picture in a table cell is placed against the page, not its cell.
- Screen readers meet a floating picture at the start of its paragraph (or of the part on that
  page, for a paragraph split across pages), where it is drawn, not at its place in the text (not tried with a screen reader; see "Not verified by hand").
- Pictures are inserted, and resized by dragging, no wider than the last section's text, not
  the caret's section or table cell.
- In the editing view a line holding only a picture is measured from its span's box, not the
  image: such a line can end a page a little early. `renderDocument` measures a line by its text
  and its pictures (42.14).
- A line holding an inline picture, chart or SmartArt graphic is as tall as Word's (42.14), within
  about 0.4 pt beside text (the browser rounds the font's descent to a whole pixel). Beside text
  the picture sits the strut's leading below the baseline (half of Multiple's extra, or of At
  least's), so the text is that much higher on it than in Word's. Whether a line holds text is
  read from the layout where pages are laid out (`renderDocument`, the editing view's pages);
  elsewhere (a header, a footer, a text box) from the paragraph's stretch between line breaks,
  where deleted text in the final view, hidden text and shown field codes count as text whatever
  is shown. Exactly cuts the picture off at its line's top; selected, its outline is cut there
  too. Only the top and bottom of a drawing's effect extent are read, not its sides. With At
  least (or Multiple) beside text, the text sits half the extra leading above the picture's foot
  (a CSS limit: Word puts the baseline at the foot). A paragraph measured at more than one width
  (columns of unequal widths) keeps its pictures' alignment from the last width measured; near a
  floating picture, a line's height changed by that alignment can move where lines break.
- Pages settle after an edit near a floating picture (checked with one split across two
  pages); a block that might move back and forth between two pages beside a float is not
  tested.
- Pasting and dropping image files is tested in Chromium only (synthetic events carry no files
  in the other engines).
- A picture's rotation and crop (schema 6, 19.5) are read from `.docx`, shown and written back;
  a rotated picture keeps its unrotated room in the line (Word gives it the rotated box's), and
  so does a float's wrapping. A document saved as JSON by 1.0 to 1.3 kept a file's crop and
  rotation only in the drawing's XML: they are written back to `.docx` as they were, but not
  shown until the file is imported again. They are set in the picture dialog (Rotation, the two
  90° buttons, Crop in percent; core's `setPictureRotation` and `setPictureCrop`, which keeps the
  image's scale as Word does; each change is its own undo step), and on the page (33.5): Picture
  Format ▸ Crop puts a handle on each edge (not Word's corner crop handles), the crop is made when
  the handle is let go (while dragging only the handle moves, not the image), the image
  cannot be moved inside its crop by dragging, and a rotated picture is cropped in the dialog
  only; a crop or rotation only in the drawing's XML (see above) cannot be changed there
  until the file is imported again; cropping a floating picture's left or top keeps its anchor
  offset, so what shows moves. A picture is resized by its handle with a mouse, a pen or a finger
  (19.5c; touch tested with synthetic pointer events, not on a device; on a touch screen the
  handle is 24 px and reaches past the picture, so a tap just beside a selected picture's corner
  can land on it);
  resizing is refused while tracking (Foli does not record a size change yet). Only the bottom
  right corner has a handle (33.5: a picture keeps its ratio, as Word's locked one; a text box's
  sides follow the pointer, Shift keeps its ratio). The Layout dialog's Size tab (33.5) scales
  from the size the object has when it opens, not its image's original size, and rotates
  pictures and shapes (a turned text box is read as a shape). Alt text changes
  are not tracked.
- A picture copied into another document brings its image (12.11): its own `data:` or web URL,
  else the image the source view shows, as a `data:` URL; one shown from an object URL (a
  `.docx` package's JPEG or PNG) is read from the drawn image and comes as PNG, the same pixels
  in another encoding. One whose image lives only in the source (a package part the source view
  does not show, or an object URL not drawn yet) comes without its image: a box with its alt
  text, as Word shows a missing image, which `.docx` export refuses until an image is given; a
  paste never takes another package's part name or a page's object URL. Copying in WebKit is not
  automated (as every clipboard test). The clipboard writes a floating picture inline.
- `renderDocument` measures blocks on one long page: the lines after a floating picture may
  wrap a little differently than on the editing view's pages.
- Word's line numbers count the lines beside a floating picture differently from its own
  layout: `pnpm corpus:pages` reports fewer paragraphs on Word's line there (04: 25 of 35, 33
  in 0.3.0 before the chart was laid out; 101 of 115 for the corpus). Accepted as a known
  limit (2026-11-17).

## Finding and going places

- Find reads the body and the stories, table cells and text boxes included (a match in a text box is
  found, replaced and gone to, the box opened; a header's box is not gone to); comments apart (`findInComments`, a
  list in the find panel): not content kept opaque. Regular expressions are not offered (a pattern could hang the page), nor `^c` (the clipboard), "Sounds
  like" and "Find all word forms". Find
  looks through soft hyphens and zero-width spaces (`cooperate` finds `co-operate` broken by a
  soft hyphen), so a zero-width space does not end a word for "whole word" either, which matters
  in Thai text that separates words with it (Phase 21).
- Replacing keeps bookmarks and comment anchors found inside the match, where Word loses them; text
  already deleted as a tracked change is refused and reported, where Word adds the replacement
  after it. In the review views that hide deleted text a match runs across it, as the reader sees
  the text; Word's does not.
- A search with codes, wildcards or formatting stops after 20 million steps or 100,000 matches
  (ADR-0030). The panel then says there may be more, and Replace All replaces nothing; plain text has no such limit.
- Where Foli differs from Word in finding and replacing: paragraphs joined by a replacement keep the first one's
  formatting (Word's the last one's); a match with a picture or a note the replacement does not
  keep is left and counted (Word deletes them); a paragraph mark that cannot go is counted as left, where Word
  counts it replaced; a page or column break is removed when the query names it (`^m`, `^n`), not when `*`
  ran over it; `^p` works with wildcards; hidden text is not found; a wrong code or pattern is
  named. A page or column break is not written in a cell, a note or a text box. A match over the edge of a
  content control or of a field's result is left.
- Text is not selected in several places at once: the formatting goes to every match through Replace All
  (ADR-0030, 7). "Similar formatting" compares the paragraph's style and the characters' look, not the
  paragraph's own indents and spaces, nor the language.
- A paragraph mark found is counted, gone to and selected, but has no highlight of its own on the page.
- In the panel, a formatting is of the text, the paragraph, a style and a highlight: not of a border, a tab
  stop, a language or a frame, which Word's Format menu has too. Only styles the document has are offered.
- "Selection" in Look in is the text selected when it is chosen, or when "Use the text selected now" is
  pressed; it follows the edits, and is the whole document again when the panel is opened anew.
- A tracked replacement, accepted, is the untracked one, except for a paragraph's formatting in two known cases
  (ADR-0030, 3). Where the text and the end of a paragraph with a comment, or with a bookmark that ends in it, are
  both replaced, the joined text keeps that paragraph's formatting: a heading `Note:` and `body`, `Note:^p` to
  `Note: `, stay a heading, and untracked they take the body's. Parts that change places over empty paragraphs
  in a row (`(^p)(*)(^p)` to `\3\2x\1`) may leave a paragraph with another one's style.
- In a plain-text content control, rejecting a tracked replacement that gave text and character formatting
  together brings the old text back with the new formatting on it.
- Replacing in thousands of places can take seconds, and the page does not answer meanwhile. One match over 15,000
  paragraphs takes about ten seconds tracked (untracked under a tenth of a second). Whole lines replaced with
  their ends, so that all join (`mid^p` to `x`): 5,000 lines 2.6 s, tracked 14.6 s; 15,000 lines 32 s
  untracked.
- While the document is edited with the panel open, the matches are looked for again once typing
  pauses (300 ms): until then only the current match is marked, moved with the text, and none is
  current once an edit touches it or its story.
- Marks need the CSS Custom Highlight API (Chromium 105, Safari 17.2, Firefox 140); without it find
  still counts, goes to and selects matches. Only pages within a screen of the window are marked.
  Matches in a text box that is not open are counted, but have no mark until one goes to them.
  In the drawn copies of a header, footer or note that is not open, a plain text is looked for there; the marks of
  any other query, and a hint's, are counted from the story's own text, a page's number as one
  character whatever its length. Field codes shown in a story and content Foli keeps verbatim
  with text in it are drawn but not counted: such a mark after them in the same paragraph is off by them.
  A hint (`view.hint`) needs the same API to show: without it, it still scrolls. Its fading is
  one lighter colour for 0.4 s, not a smooth fade. A change to a header, footer or note it stands in
  ends it. A point shows its whole paragraph. (Merged cells and the final and simple review views are counted as drawn.)
- A match in a header no page shows (an unused first-page or even-page variant) is found and
  replaced but cannot be gone to. A read-only view does not open stories.
- Go to takes a page's place in the document, not the number printed on it. Renaming a bookmark
  does not reach a reference whose name is split over two `w:instrText` runs. The cross-reference
  dialog offers the body's bookmarks.
- Ctrl+H, Ctrl+G, F3 and Ctrl+Shift+F5 are browser keys too: they are taken only while the focus
  is in the document or in the panels, and only where `FoliNavigation` is mounted.

## Tracked changes and comments

- While tracking, an edit that would delete or insert content Foli keeps verbatim (an opaque
  block) is not made; tables are tracked row by row, and so are their style, header rows and cells' shading (23.2). Moves are kept and shown from imported files; the
  Outline view's Move Up and Move Down record a move as Word does (`w:moveFrom`/`w:moveTo` and
  their ranges, both ends accepted or rejected together; Word 16 shows one Moved From and one
  Moved To), except a heading moved with a table under it, recorded as a deletion and an insertion
  (a table row's insertion or deletion cannot be part of a move). Blocks holding a footnote's or
  endnote's reference are not moved while tracking where the old end stays (both ends would hold
  the reference, a file Word 16 calls damaged; 43.8 found it): the Outline view says so on the
  disabled buttons. A comment in the moved text is anchored at both ends, as Word writes a move:
  the old end's anchors are a copy of the comment and its replies under new ids (one id at both
  ends is a damaged file too), so Word lists it twice until the move is accepted or rejected,
  which keeps one.
  Other ways of moving text (drag
  and drop, cut and paste) record a deletion and an insertion. A field inside moved text is
  written with its characters in one run: Word then lists one more, empty, deletion beside the
  move, and accepting or rejecting gives Word's text.
- Your own inserted paragraph, deleted whole while tracking, goes without a trace, at the end of
  the document or of a cell too, except as the last after a table (a table cannot end the
  document or a cell) or when it holds someone else's text: it stays then, and accepting keeps
  an empty paragraph the same edits made untracked would not have.
- Accepting removes a paragraph whose text and mark are both deleted whole, as Word does; the
  same edits made untracked, one after another, may have kept its properties on the joined
  paragraph. Enter in a paragraph next to a deleted paragraph mark splits that paragraph as it
  is, not the paragraph accepting would make. A paragraph whose mark was deleted while it was
  empty and that was typed into afterwards keeps its own properties when accepting joins it to
  the next; the same edits untracked joined an empty paragraph and kept the next one's (found
  by the tracked-changes property test in 12.11).
- In the simple and no-markup views, a paragraph whose mark is deleted is not shown joined with
  the next while editing (`renderDocument` joins it).
- Changes' and comments' dates are written in UTC; Word writes local time there, so Word shows
  Foli's times shifted by the time zone.
- Comments: the pane (`FoliComments`) is React only (the view marks commented text); a comment
  with formatting other than its paragraph style is not editable there, only replied to,
  resolved or deleted. A comment anchored inside content Foli keeps verbatim (an opaque block)
  stays: its anchors there cannot be removed. In `FoliEditor`, a page wider than its room beside the
  pane starts at the left edge and runs on under the pane (48.6): zoom out, or put the pane below
  the pages in your own CSS as the try page does under 1000 px.
- Mentions (27.3): Foli sends nothing; `onMention` fires only for saves in the pane, so a server
  that must tell people about comments from agents or collab peers reads them with
  `commentMentions`. Word's people part (`people.xml`) is not written, so Word shows a mention
  as a mailto link rather than its contact card. The resolved list is in document order (no
  date of resolving is kept); deleted comments are not kept anywhere. Two people of one name in
  one comment are told apart by name only: every `@Name` links the latest picked. A Word mention
  with other formatting than its link is not editable in the pane (replied to, resolved, deleted).
- Show Markup (56.1): changes show in the line by default (Word's default is formatting in balloons).
  Balloons stand beside the body's pages in Print Layout with all markup shown; headers, footers, notes, text
  boxes, print (the browser's own command too), PDF and the print preview show changes in the line. Those that do not fit beside their page are
  counted in the last (`… +3`), and all are in the Reviewing Pane. A balloon is not a place the keyboard
  or a screen reader reaches: the pane is. With comments off only their shading goes; the
  comments pane has its own switch. An app that makes its own `EditorView` gives `balloonText` for
  another language than English. With balloons shown, a key is painted a frame or so later
  ([benchmarks.md](benchmarks.md)).
- The Reviewing Pane (56.2) lists tracked changes, not comments (Word lists both); those are in the comments pane.
- Comment-only mode (`commentOnly`, 1.10) is enforced in the client by a transaction filter: an
  app that lets untrusted users save checks their changes on its server (`onlyCommentSteps`).
  Comments stay body-only, so a commenter cannot comment in headers, footers or notes. Without
  `author`, the check lets any comment change through (the pane only hides Edit and Delete on
  others'); `FoliEditor` passes its `author`. A commenter cannot delete someone else's reply in
  their thread on its own (only with the thread). Inserted anchors may carry formatting marks
  and kept attributes (an imported comment's, back on undo), never a tracked change.
- Revisions carry no initials (Word has none); comments do.
- Since 1.6, undo takes back a style, list definition, resource or control's properties added with
  an edit, with the edit (before, they stayed; not checked against what Word does). The tracking switch is the
  document's (`settings.trackRevisions`, schema 7): a document with it set, or an imported
  `.docx` that tracks changes, cannot be read by 1.5 or earlier.

## Protection (Phase 56)

A document's protection ([ADR-0032](decisions/ADR-0032-review-and-protection.md)) is a guard against slips, not
security: the document is not encrypted, and who has the file can take the protection out.

- Kept in the file and not followed, each closed in Foli where Word opens it: the ranges some people may edit
  (`w:permStart`, `w:permEnd`), legacy form fields (`w:ffData`), and the headers of a form's open sections.
- Formatting limited to some styles (`w:formatting`, locked styles) is kept and not followed: where the
  protection takes edits, it takes any formatting. Restrict Editing does not offer it.
- A form takes no new comments (Word's object model takes them), a control of a kind Foli does not model stays
  closed, and no protected document but one for tracked changes has its properties edited.
- Tab in a form goes through the body's fields and the text boxes' in it. A header's or a note's fields are their own
  round, entered with a double click or the toolbar.
- A password hashed with MD2, MD4, RIPEMD-128, RIPEMD-160 or WHIRLPOOL, or more than 10,000,000 times, is kept and
  cannot be checked: only Word stops that protection. Word looks at the first 15 characters of a password, and so
  does Foli.
- `editor.can()` does not ask protection (but for accepting, rejecting and turning tracking off): a custom toolbar item
  reads `documentProtection` or `protectionAllowsInput`. Foli's toolbar turns its own items off and leaves an app's
  on; what such an item does is refused all the same.
- "Tracked changes" refuses Foli's commands that accept, reject or turn tracking off. An app that takes a
  change's mark away with steps of its own is not stopped: a server that must hold it checks what it receives.
- A form's field takes no note and no text box, and a table only where the field is a table's cell, also when it is of
  rich text. Lists, alignment, spacing and borders are on where whole paragraphs are in the field, not in one that is
  in a line.
- In a shared session a client of an earlier release does not follow it, and its own `.docx` export leaves it out.

## Check Accessibility (Phase 56)

- It finds eight things: alt text missing, tables without a header row, merged cells, headings skipped, weak contrast,
  links that say nothing, no title, no language. Word's checker has more rules, a picture that
  is not in line with the text among them.
- Contrast: 4.5:1, and 3:1 for text of 18 points, or 14 and bold. Text with the automatic color is taken as readable, as
  Word switches it to white on dark fills; Foli draws it black. Text over a picture, a gradient or an object that stands
  behind it is not judged.
- Only Word's "Repeat as header row" makes a header row. Tables of one row or one column are left out.
- The first heading may be of any level, and only the body's are read. A web address as a link's text is not said to be
  unclear. The link texts that say nothing are known in Foli's seven languages.
- Objects inside a group are not checked, as Foli keeps the group whole. Merged cells, a link's text and a language are explained
  and gone to, not fixed with a press.

## Collaboration

Real-time editing (Phase 22, 1.6; Phase 24; ADR-0012; [the guide](guides/collaboration.md)):

- A central authority over steps, not a CRDT: one process orders each document's steps. No
  peer-to-peer and no long offline editing: a client that was away sends its steps when it comes
  back, rebased over what it missed (or starts again from a snapshot once the authority's log was
  compacted past its version, losing its unsent steps then).
- Foli ships no transport, no store and no server: the app moves the JSON messages, stores the
  snapshot (and the original package beside it), authenticates, and decides who may edit
  (`authorize`). `createHub` and `connect` speak the protocol over any transport; the app still
  carries the text, and rate-limits `catchup` when clients may be hostile (each answers with steps
  or a whole snapshot).
- A picture's image travels in its step only as the resource has it: a `data:` URL or a web URL
  reaches everyone, an image in a `.docx` package or behind a `blob:` URL is seen only where it
  was opened (`embedImages` or `uploadImages` before the session starts). A step over the
  authority's `limits` (a message's size, an image's, all of them) is refused for good, which
  stops that client's sending: with large pictures, have `upload` return a web URL.
- A host in a browser holds the authority: when the host leaves, the session ends. Moving the
  authority to another browser (which needs the document as last confirmed, without the leaving
  host's pending steps) is not done.
- `connect` notices a lost broadcast when the next one arrives (a gap) and catches up; a lost
  last message is found only by `resume` after a reconnect, or by the next broadcast. A transport
  that drops messages without reconnecting should call `resume` itself from time to time.
- The authority validates a step by applying it (the schema, envelope and story steps that no
  longer find what they change); it does not run the locked content controls' rules again, which
  depend on the command that made the edit: an app whose clients may be hostile checks locks in
  `authorize`.
- Two people changing one property of one style at once (its font size, line spacing, one border, one
  tab stop): the last confirmed wins; other envelope entries (other styles, other properties) merge.
- A section's page width, height and orientation are properties of their own there: one person choosing
  another size while another turns the page leaves a size of both.
- **Tables sorted, split, converted, shifted or moved while someone else works in them** (Phase 53,
  [ADR-0029](decisions/ADR-0029-tables-rearranged.md)): what is typed in a cell goes with the cell, and
  undo takes back one's own change only. Not merged, and left out whole, never in half: a sort (or its undo) and a
  row, column or cell that someone else put in, took out or merged at the same moment; an undo that would take away a
  cell someone else has written in; a deletion or a format over several cells that the other's change
  moved apart; the shading of a cell that the other's merge or split makes wider or narrower. What was made in
  something left out goes with it, without a message: a cell or a column put in, the words typed in it before they
  were sent and a comment on them.
- What a table held is compared with what it holds to find what moved. Where several cells beside each other are
  equal, which one was deleted cannot be told, and what someone typed in one of them at that moment can come out in its equal neighbour
  (in 1,512 random deletions of cells and columns in tables full of repeated figures, 38 times). Nor can it be told on which side of a blank cell a new blank one was put, or, when a merge is undone,
  which of the merged cell's equal paragraphs (blank ones above all) came from which cell.
  Two people undoing everything they did do not always end where they began (a paragraph split stays, or a table moved
  is there twice), as before Phase 53.
- A change that moves content carries it. In a shared document, Sort and both conversions are refused when that comes to more than
  two million characters of JSON (some hundred pages of much formatted text), and a block moved past more than that is
  deleted and inserted, so what someone types in it at that moment is lost. The other commands on a whole table
  (columns, merge, split) are not refused: on a table so large the authority can refuse the step as `too-large`, which
  stops the client, as before. A client of a release before Phase 53 takes these changes as a replaced
  table: what its user typed there and had not sent yet is lost, as with every table command until now.
- Two people pasting at once, before either has the other's edit: two bookmarks of one name both
  stay. Styles of one name become one, as when a paste finds the name in use: the definition
  confirmed first stays, for both texts.
- An image, style or list kept at undo because someone else's content uses it stays in the
  document when that content goes too, as a deleted picture's does.
- A style that others' changes would leave based on itself keeps the base it had, or has none when it
  is new (two documents pasted together where Q is based on P, and P on Q).
- Two people changing one level of a list at once: its number (format, text, font, what follows it) is
  one side's whole; its indents, start and style are merged one by one.
- A style deleted by one while another puts the first text in it comes back.
- Undo of a style's change goes by the value: a property that someone else has since set to that same
  value is taken back too.
- Putting a style in the Styles gallery, or taking it out, writes schema 19: in a session, a client of
  a release before it stops there (`unknown key quick`). Making, changing and deleting styles does not.
- A style based on one that someone else deletes at the same moment loses what that one gave it.
- An image given back for a picture that undo or redo shows again counts for the authority's
  `limits` as a new one does: a client whose user added no image can be refused as `too-large`,
  which stops its sending.
- A list's number that undo freed is not taken again by the editors open at the time. A person who
  reloads under the same client id does not know of it: if they then paste a list, and someone
  else's undo or redo brings back items of the first, those show as the new list's.
- Ids of new changes, comments, notes, text boxes, pictures and controls are kept apart by the
  client id's class (`id ≡ clientID mod 256`); two live clients in one class can still take the
  same id. Give the live clients of a document distinct small integers.
- Presence is drawn in the body only, not in an open header, footer or note; a presence message
  sent from an older version than the receiver's is dropped (the next one comes), and the hub drops
  one over 4000 characters.
- Speed: remote steps cost every client a transaction and a redraw each; three others typing
  without pause roughly double to quintuple keystroke-to-paint p95 on a 50-page document
  ([benchmarks](benchmarks.md#typing-while-others-edit-2212)).
- **Convergence is tested, not proven.** The property test (2–5 clients, 10–40 random edits a run,
  1000 runs) passes, and so does 24.2's run over an unreliable channel (2–4 clients, 30–60 edits,
  broadcasts reordered, repeated and lost) across 50 seeds of 300 runs, with catch-ups that end
  inside another client's batch too. The one divergence these runs found (a client left with a
  bold mark the others did not have, about one run in 4000) is fixed: taking back a mark step over
  text partly marked already read the marks outside the step. Its shrunk case stays in
  `collab.property.test.ts`. Passing runs are not a proof: a client that does end apart stays so
  until it loads the authority's snapshot again (a reload).
- The agent library and the MCP server do not edit a shared document.
- Not tried by hand: a document edited together and exported opened in Word (the e2e reads it
  back with `@folijs/docx`).

## Agent editing (`@folijs/agent`)

Unstable (0.x). Details in the [package README](../packages/agent/README.md).

- The body is read and edited, and with `read({ headers: true })` the headers and footers
  (23.7): their blocks have handles `h1`…, `f1`…, each story under a line saying which sections
  use it (a section without its own goes on with the one before's), and the operations take them
  but `comment` (Word keeps no comments there), breaks and notes; their content controls are not
  listed or filled. `read({ notes: true })` (43.6) reads the footnotes' and endnotes' text last,
  with handles `n1`… the operations take as a header's (no comments, breaks or notes there); a
  note whose reference is deleted is not read. A header's or footer's label counts its first-page
  part only for sections with a title page, and its even-page part only with the document's
  even-and-odd setting; the others are "not shown". A header or footer takes pictures,
  lines, page numbers, dates and equations of what `insertItem` inserts. `updateFields`
  updates the fields in every story, as tracked changes it does not report there.
- Tables (23.3): a table is inserted next to a paragraph (next to a table, the paragraph after
  or before it is used; with none, it is refused), rows inserted and deleted, cells' text set,
  table styles, shading and header rows set. A table put after an empty paragraph goes before
  it.
- Table Design and Layout (43.5): properties, style options, borders and text direction are
  tracked; columns inserted or deleted, cells merged or split, column widths, Distribute
  Columns and AutoFit are made only by a session allowing untracked edits. Word 16 does not
  mark inserted or deleted cells (`w:cellIns`, `w:cellDel`) for them either; it records a
  column's width, Distribute Columns and AutoFit as the grid's change (`w:tblGridChange`) with
  the cells', which Foli does not model yet: those stay untracked here. AutoFit `contents` in a
  session measures no text: the columns keep their widths until Word or Foli's view lays the
  table out. Borders are one pen for the edges named; Border Painter's edge by edge is a cell
  at a time (`row` and `column`). A column is named by a cell of its own: one every row's
  merged cells span is refused.
- A table wider than its page (47.3) is said so from the widths the document gives it (its own
  width, else its grid, with its indent), without laying it out: a table over by 0.17 inch or
  less is not mentioned (Word 2010 and before hang cell margins out of the text), one that fits
  by its widths but not by its longest words is not known, nor are nested tables and those of
  headers, footers, notes and text boxes. In a section with columns of unequal widths the first
  is measured against. Laid out, `view.wideTables()`, `DocumentPages.wideTables()` and
  `exportPdf`'s `wideTables` give the body's tables drawn past the margin (the last
  two draw a table without its indent, so one past the margin only by its indent is not among them); a session does not see
  them by itself.
- Page setup (43.3): `pageSetup` (`page_setup`) sets a section's margins, orientation, size (a
  named paper or a size), equal columns, start, line numbers and page borders, tracked as one
  `w:sectPrChange` per section; columns of different widths, Word's page number format, vertical
  alignment are not offered, and unequal columns are not scaled when the page
  changes (the UI scales them). Page borders are a line from the page's edge with one style,
  width, color and space for the sides given: no art borders, shadow or 3-D, and the borders
  before are replaced, not merged. A watermark is text sized as Word's Auto or a picture as wide
  as the first section's text, in every header the pages show; no custom size or scale. Removing
  a break is a tracked deletion of the paragraph mark that holds it. Headers and footers (43.6):
  one is added empty where a section shows none, as Word does without a revision (the text typed
  in it is tracked); `differentFirstPage` is tracked (`w:titlePg` in `w:sectPrChange`, written
  off as Word 16 writes it); unlinking makes the section's own copy. A section's own header
  cannot be removed but by linking it to the previous one, which Word does not track either.
  A page setup change made on a section another author changed joins their recorded change, as
  Word does: one change under the latest author's name, so rejecting it takes back both.
- Comments (43.6): `comments()` lists them with their threads; replies, resolving and
  reopening take anyone's; editing and deleting take the session's own, another author's (or a
  thread holding another's reply) only in a session that reviews changes (`--review`). Deleting
  a note's paragraph keeps its number: a note goes with its reference, which no tool deletes
  alone. A comment's text is plain paragraphs: no
  formatting or mentions are written, and those of an edited comment are replaced. Comments go
  on the body only (Word also takes them in notes).
- Untracked edits (ADR-0024): the page color, the watermark, the document's properties and
  settings (mirrored margins, hyphenation, the default tab stops, different odd and even pages,
  note options, converting notes), a header or footer linked to the previous section's (which
  drops the section's own), a table's columns and merged cells (43.5), bookmarks, content
  controls, repeating sections' items, cover pages and controls' properties (43.4), an object's
  alt text, size, layout and look (43.7) and a moved note reference (43.8) are refused unless the
  session is opened with `untracked: true` (`--untracked`); then each is made with tracking off
  for its one transaction, listed in `Changed.untracked` and the answer, and a review in Word
  does not show it: a reviewer undoes it by hand. Of the 164 changes a person makes in Foli's
  UI ([agent parity](guides/agent-parity.md)), 143 have a tool (39 of them only with
  `--untracked`), 20 are views or gestures; an equation's text is not edited in place.
- Objects (43.7): only the body's pictures, text boxes, shapes, charts, SmartArt and equations
  have handles (`o1`…); a header's or footer's show without one and `object` does not reach
  them, nor text boxes inside a text box. `object` does not edit an equation (`math` waits for
  the linear form's converter in core, 43.4), set a title (a chart's, through `chart`, aside), a line's arrows, a Shape Styles
  preset (fill and outline set the same) or a custom gradient (Word's light and dark variations
  of the fill only); a shadow is Word's Offset kind (black at 40%), its blur, distance,
  direction and color given. Change Picture keeps the old width and layout, its height from the
  new image's proportions. Placing an object in line with text as floating puts it at its
  paragraph's top left (the UI keeps it where it is drawn; a session draws nothing).
- Text formatting (23.4, 43.2): bold, italic, underline and its styles, strike and double
  strike, all caps, small caps, hidden, superscript and subscript, font, size, color,
  highlight, character spacing, position, language, do-not-check, a character style and links, on a paragraph or
  text in it; Change Case (a tracked deletion and insertion, as Word) and Ctrl+Space's clearing.
  Not the underline's own color, text effects (outline, shadow, emboss), shading of text or
  Clear All Formatting (which also takes the paragraph style off: `set_style` does that).
  `read({ formatting: true })` shows a run's own formatting, not what its style gives;
  highlight is one of Word's named colors. `case` and `link` go in separate calls.
- Paragraph formatting (23.5, 43.2): alignment, line spacing as a multiple, exactly or at
  least, space before and after, indents (half-inch steps, a list level in a list, or left,
  right and first line or hanging in points), bullet or numbered lists, of a look of their own too (51.6: a number of figures,
  letters or Roman numerals, a bullet of one character in the text's font), multilevel ones and
  their levels on styles, restarted, continued or started at a number,
  the Line and Page Breaks switches, outline level, tab stops, borders and shading. Borders
  set the sides given in one line (the others none: a paragraph's own bar border goes too);
  shading is a solid fill, not a pattern; more than 64 tab stops in a paragraph (Word's limit)
  are refused. A list's other formats (ordinals, number words, a number's font, position and
  alignment) are not offered, and a list or style that is there changes only in a session with
  untracked edits. A paragraph's own properties are what
  `read({ formatting: true })` shows, not its style's. Numbering
  paragraphs already in two numbered lists leaves two lists; table cells are apart, each its
  own list. A paragraph in a locked content control is refused, and so is the call. Left and
  right are Word's `left` and `right` (not checked in right-to-left text).
- Inserting (23.6): a picture or a horizontal line goes in a paragraph of its own; a page or
  section break at a paragraph's end or start (a section break in the body only, and the
  paragraph splits there as in Word); a footnote or endnote at a paragraph's end or after text in
  it. A picture is inline, its size read from PNG, JPEG and GIF headers (else given), shown at
  96 dpi and fitted to the text width; alt text is required. A picture or line paragraph has no
  properties of its neighbour's. A section break after a paragraph splits it: its text, ending
  the section, gets a new handle, and the old handle names the empty paragraph after the break.
  The MCP server reads a picture from a .png, .jpg or .gif under its root, at most 16 MB, and
  counts its bytes in the session's weight; an app gives bytes. EXIF rotation is not applied to
  the size. A picture is inserted in line (`object` floats it, untracked); none from a URL.
- Inserting fields and objects (43.4): column breaks, blank pages, page numbers, date fields,
  tables of contents (levels 1 to n only, not Word's other switches), captions (Word's label
  and Arabic numbers; the captions after one keep their numbers until fields are updated),
  tables of figures, cross-references (to a heading or a bookmark: not to a caption, note or
  numbered item), text boxes and shapes (floating at the paragraph's top left, Word's default
  look; a header's are not inserted) and equations (inline; their linear form as the equation
  box reads it) are tracked insertions, rejected in Word and Foli. A content control, a
  repeating section's new item and a cover page are made untracked, only with `untracked`
  (`--untracked`): Word records a control's own insertion with `w:customXmlInsRangeStart`
  markers Foli does not model, so a rejection would leave the control, empty; bookmarks and
  a control's properties Word cannot track. A picture content control is not inserted.
- Review (23.8) only in a session opened with `review: true` (the MCP server's `--review`): the
  body's changes are listed (300 at a time) and accepted or rejected by id; "all" reaches every
  story. A header's, footer's or note's changes are counted, not listed one by one. An answer
  names the changes that a locked content control kept, in whole or in part. Accepting or rejecting a change in a
  locked content control follows Word's rule (what leaves the text as it shows goes through). `session.editor` is the
  headless editor for those, by positions.
- Moving (43.8): `moveBlock` moves a body block, or a heading with what is under it, next to
  another body block (not into or out of a table's cell, not in a header or footer), as Word's
  Outline view would; a block that ends a section does not move (a heading leaves an empty one
  behind), nor a footnote's or endnote's reference (Word would need a second note: refused,
  saying so, unless the session allows untracked edits, which then moves it untracked and lists
  it), nor half a comment's, bookmark's or field's range; each refusal names its rule. A
  comment is anchored at both ends, the old end's a copy, as Word writes a move. A
  move holding a table is a deletion and an insertion, as in Word. Moving the document's last
  paragraph leaves an empty one at the end, as Word keeps the last paragraph mark.
- Replace everywhere (43.8): `replaceText(null, …)` reaches the body, headers, footers and
  notes, not comments (as Word's Main document), 500 places at most; only the body's changed
  blocks are returned, the others counted by where read places them. Whole words are not
  checked in Chinese, Japanese or Thai text, as Word offers none there.
- A paragraph whose mark is deleted as a tracked change but that keeps text is read as its own
  block; Word's final view shows it joined with the next paragraph.
- Text is matched with its capitals and spaces as read (unless `matchCase: false`); what stands in brackets in a read
  (`[picture o1]`, `[note]`, `[page break]`, `[empty: …]`) cannot be part of a match, and text is
  not matched across it.
- A new paragraph has no formatting of its own beyond what the paragraph next to it has or the
  style named gives: no bold or links from its text.
- Comments are not tracked changes: rejecting the agent's changes leaves its comments.
- Rejecting the agent's changes gives the document back, with these differences (13.6): a
  content control emptied again shows its placeholder without its run's language and the run
  properties Foli kept verbatim for it, and a date control keeps the date it was given in its
  properties; the entries of a table of contents built again come back with their text and
  style but without what Foli kept of them verbatim (`w14:paraId`, their tab stops) and their
  paragraph mark's `w:noProof`.
- `replaceText` makes one change per place and one undo step. With `codes`, a paragraph whose mark goes
  as a tracked change is still its own block in a read. `format` and `give` take the look of text and
  a style, not a paragraph's indents or spacing (`format_paragraph` sets those).
- A paragraph inserted in a built-in style the document lacks is two changes (the paragraph, then its style).
- One insert takes 500 paragraphs at most and one `replaceText` with `all` 500 places; one
  replace, fill or `updateFields` writes 300,000 characters at most, its places together.
  Comments and notes have no total of their own per document: each call is bounded, many
  calls are not.
- A document may grow 16 million characters, as it would be saved, past what it was when
  opened (`MAX_GROWTH`): a call or a run past that is taken back, and the message says to save,
  close and open the saved file to go on. What it weighs when opened is held only by the
  reader's limits (64 MB unpacked): a document whose fields hold long instructions can need
  several hundred MB to open and to save (a 385 KB file holding 62 MB of field
  instructions: 700 MB open, 1.34 GB for a save; measured on Windows, Node 25).
- `updateFields` returns no blocks, and leaves page numbers as they are: they need a page
  layout the session does not have. It leaves a table of contents as it is unless
  `contents: true`; one built that way has its entries' page numbers empty until Word updates
  the field (F9).
- Core's rules let a paragraph be inserted into a locked block content control; the session
  refuses it itself, the editor under it (`session.editor`) does not.
- A style the session adds to the document stays when its changes are rejected: a built-in
  heading it used, and the styles a rebuilt table of contents or a control's placeholder needs
  (undo takes it back since 1.6; rejecting a tracked change does not).
- A handle lost (its block removed, or joined into the next) does not come back with undo.
- Every operation reads the whole body again; not measured on long documents.
- The tools' words (names, descriptions, schemas) cost a model about 25,700 characters, 29,900
  with code mode's `run`, and the instructions 2,700 (43.9, ADR-0013): a large part of a small
  model's context. Not yet tried with a fresh model over every tool of Phase 43.

- A protected document (56.7) is edited as its protection allows: a form's controls in the body are filled, comments
  are added, or nothing. A session does not start or stop protection, and there is no tool to combine two copies or to check
  accessibility.

## The MCP server (`@folijs/mcp`)

Unstable (0.x). Details in the [package README](../packages/mcp/README.md) and
[ADR-0009](decisions/ADR-0009-mcp-server.md).

- Everything under "Agent editing" above: the tools are that library's operations.
- Not tried with a model calling the tools in a real client; Claude Code connects to it, and
  the official SDK's client drives every tool in the tests.
- Stdio only: no network transport, no authentication, one client a process. Of the protocol
  it speaks tools; no resources, prompts, progress or cancellation. A JSON-RPC batch is
  refused, though the `2025-03-26` version of the protocol has them.
- One message at a time: while a tool runs (an `open` of a large file takes seconds) nothing
  else is answered, a `ping` included.
- Code mode (`run`, with `--code`): not tried with a model in a client of its own. A script is
  plain JavaScript as QuickJS runs it: no `await` that waits for anything, no timers, no
  imports, no `Intl`. 10 seconds, 64 MB, 5,000 calls to the document, 2,000 paragraphs inserted and a million characters given a run, not
  configurable. It works on one open document, and cannot open or save. A run costs about
  55 ms before the script starts, not counted in its 10 seconds. Its answer shows 40 changed blocks at most. `doc` has the
  tools' operations and no more: no reading in parts (`blocks()` is the whole body), nothing
  of the editor under it.
- Documents live in memory: unsaved edits are lost when the server stops, and nothing is saved
  on its own. A file is open once.
- Only `.docx` (and, for `insert`, pictures: `.png`, `.jpg`, `.jpeg`, `.gif` up to 16 MB), up to
  64 MB and 64 MB unpacked; the open documents hold about 3 million
  characters of body together, so a very long document may be refused, or leave no room for
  another. An answer over 200,000 characters is cut: read less at a time.
- A save beside the original takes the first free name up to `.agent-100.docx`; when all are
  taken it refuses, and a path must be given.
- `save` `format` (43.8): HTML, Markdown and text are copies made by core's exports, with the
  tracked changes accepted and the comments and pictures left out (the answer lists what each
  leaves out); the document stays unsaved until a .docx save. No PDF: `@folijs/pdf` needs a
  browser the server does not bring.
- `compare` (43.8) compares two files as they are on disk, not an open document's unsaved
  edits, and is refused while the revised file is open; its result is a new document that saves
  beside the revised file, which cannot then be opened on its own until the result is closed (one
  session a file).
- File links (symlinks) could not be made on the Windows machine it was built on: the tests
  of those rules ran once on Linux (`pnpm check` on `ubuntu-latest`, 2026-11-21) and run in
  every Release workflow. Not tested on macOS.

## .docx (`@folijs/docx`)

Details in the [package README](../packages/docx/README.md).

- Checked over 3 445 external test files ([corpus-report.md](corpus-report.md)): 3 259 import,
  export and read back, 3 204 of them with no difference counted, none crashes. Most of what
  still differs changes the file, not what it shows: an empty `w:hyperlink` dropped, field lock
  and dirty flags normalized, `w:tblPr`/`w:tblGrid` written for a table without them, a
  paragraph added to an empty body, a break's default type left out. Besides: 8 files with two
  `w:pPr` in a paragraph get one, merged as Word merges them; one POI file has its `w:ins` and
  `w:moveFrom` nested the other way round. In Word, of a sample of 150, the 143 Word measured
  measure the same in the export but one: a literal soft hyphen (U+00AD) or non-breaking hyphen
  (U+2011) in `w:t` comes back as `w:softHyphen` / `w:noBreakHyphen`.
- Strict Open XML documents are read and written back Strict (Phase 28, ADR-0014: translated to
  Transitional names and values as they are read, and back as they are written). A Strict
  document saved as JSON and exported without its package comes out Transitional. A part whose
  root is `mc:AlternateContent` is read as Word reads it (Phase 28.4: the branch it understands,
  the documents in it joined); Word's own recovery from other roots (`w:madeUp`, a bare `w:p`
  and the like, 38 docx4j tests) is not imitated: refused, the message naming the root. One
  docx4j test Word cannot open (`rq-31`, a text box's content as the branch) is read, its text
  kept.
- Encrypted zip entries, ZIP64 and compression methods other than stored and deflate are
  refused. A package whose zip entries name one part twice
  (`word/document.xml` and `word/%64ocument.xml`) is refused; a name that is no valid part name
  (a leading `/`, a backslash, a `..` segment) is kept as a part of its own, as Word's own reading
  of such names was not checked (Phase 21).
- A package may hold at most 10 000 entries, 512 MiB uncompressed and 4 000 000 XML nodes in the
  parts read, a paragraph counting four (`maxEntries`, `maxSize`, `maxNodes`; lower them on a
  server). A 659-page document of dense tables counts 1.9 million and takes about 0.8 GB to
  import; at the limit a crafted file can still take about 2.3 GB and 12-28 s depending on heap headroom
  ([security.md](security.md)).
- Keep the imported `package` with the document: a document that refers to parts of its
  original package (headers, footers, pictures, content kept verbatim with relationship ids)
  cannot be exported without it (`DocxError`).
- The theme (55): only its colors and its fonts can be changed; its effects and the fonts it names for
  single scripts stay as the file has them. A new package gets a theme part only when the document has a
  theme or something that takes a color from one; else Word's default theme applies.
- Elements Foli does not model (groups of shapes, canvases, Word 2016's newer charts...) are
  kept verbatim and exported, but are not editable. A value the model cannot hold (out of
  range, a unit such as `1.5cm`) stays in its element and is exported, but is not editable
  (`report.unmodeled`).
- Import does not keep exactly what Word reads as the same: run boundaries (adjacent runs with
  the same properties become one), `w:cr` (read as a line break), non-breaking and soft hyphens
  (read as U+2011 and U+00AD), XML comments, processing instructions and whitespace between
  elements. Spelling marks, rendered page breaks, editing session ids and runs with no content
  are not imported (Word recomputes them or they show nothing).
- Custom nodes and marks are content controls tagged with their type and attributes: a tag holds
  at most 255 characters, so larger attributes are refused at export (`DocxError`), never cut.
  A tagged control is read back as its node or mark only when nothing would be lost: a node's
  control holding anything but text runs formatted alike (a bookmark, a field, a comment anchor),
  a block node's paragraph with properties, a section, a tracked change, formatting or another
  control around it, an empty mark control, or one Word split in two stays an ordinary content
  control, its tag kept.
- A foreign node (its extension not loaded) shows its control's text in the next `.docx` only
  while the document stays in memory: saved as JSON and loaded again it writes `[type]`. Keeping
  the text in the JSON would change the saved format (a key `parseDocument` refuses today, or an
  attribute the extension's own validation would refuse), which ADR-0008 rules out for custom
  types.

## Pages

- Page breaks depend on the fonts the browser has: the same document can paginate differently
  on another machine, or before a web font loads (the editor re-flows when it does).
- Foli ships no font. A font the page and the machine lack is drawn in a free one when Foli knows
  one and it is there (installed, or loaded by the app: `loadSubstituteFonts`), else in the
  browser's; the font box says which. Those for Calibri, Cambria, Arial, Times New Roman, Courier
  New and Georgia have the same widths. Aptos, Word's default, has no such font (48.4): Roboto,
  loaded, is scaled to its widths style by style, so a line comes out within about 1% of Aptos'
  and may break a word sooner or later. On the corpus every document has Word's pages with it, as
  with Aptos itself, and 138 of its 179 paragraphs start on Word's line (160 with Aptos;
  [corpus](../corpus/README.md#the-free-fonts-484)). An installed Roboto the app does not load is
  not scaled: 3% wider. Aptos Mono, Aptos Serif, Aptos Light and every other font have no
  substitute, and other languages were not measured. Safari before 17 does not scale.
- Line measurement assumes left-to-right text and no `vertical-align` offsets: right-to-left
  text may break across pages at the wrong line.
- A split paragraph repeats its padding and border on both pages. Negative block margins are
  not modelled.
- A CSS change that only alters block margins, or rewraps text without changing any block's
  height, is noticed only at the next height change.
- No virtualization: every page is in the DOM and measured on load. Fine up to a few hundred
  pages, but 1.0 misses Phase 5's speed targets at 100 pages ([benchmarks.md](benchmarks.md#10-numbers),
  the owner's laptop on mains; accepted by the owner for 1.0, the incremental redraw left for a
  1.x minor): 104 pages lay out in about 118 ms in Chromium, 146 ms in Firefox and 194 ms in
  WebKit (target 60 ms); a full re-flow takes 148-164 ms in Chromium and Firefox (target 100);
  Enter's paint p95 is 35-49 ms (target 25). Handling a keystroke cost 11-13 ms in 0.6.0 (p50,
  Chromium), 3.3-3.5 times what 0.2.0 took; 1.0 takes 7.9 ms typing (at the 8 ms target) and
  9.9 ms for Enter (Firefox 11 and 14 ms), after 12.11's fix to list numbers: typing meets the
  targets in Chromium (paint p95 14 ms), not in Firefox (28 ms). The first layout
  is mostly the browser's own layout of every page.
- Long documents made of lists were slower in 0.2.0 (schema v2, where lists were nested
  blocks; not measured on schema v3 yet): in a 114-page list document, Enter near the top took
  about 9-24 ms to handle (p50) and up to ~65 ms to paint (p95), and the first layout ~85-95 ms,
  about twice a paragraph document (two runs, [benchmarks.md](benchmarks.md)). An edit there
  moved the last item of every later page to the next one; every render also walks every
  block.
- Formatting thousands of paragraphs at once is slow: bold over 4,000 paragraphs takes about
  0.6 s, the next edit about 0.7 s, its undo about 0.5 s.
- Undo history keeps the last 100 undo steps (a run of typing is one step).
- Page numbers made of digits are taken to be equally wide when a header's height is measured:
  with a font whose digits differ, a header on the verge of wrapping can overlap the text.

## Print and PDF

- One `@page` size per web page: with several editors of different page sizes, the last one's
  sheet size wins.
- Sections with different page setups print on sheets of their own size through named pages;
  engines without named pages print every sheet at the last section's size.
- Print-only CSS must not change text metrics. PDF output is checked in Chromium only.
- Your page's other content prints too; hide it ([styling.md](styling.md#print)).
- `exportPdf` (`@folijs/pdf`) is Chromium's PDF: it needs the app's headless Chromium page
  (Playwright 1.42+ for the outline and tags; Puppeteer's page type fits but is not run in the
  tests) and the document's fonts on that machine or in `styles` as `data:` URLs: a missing font
  prints in a fallback with other line breaks. It replaces the page's content.
- The page `exportPdf` prints in loads nothing from the network (its Content Security Policy
  allows `data:` images and fonts only), so a document cannot make the exporting server request
  an address: a picture known only by a web URL prints as its box, a web font in `styles` is not
  loaded. Give images as bytes and fonts as `data:` URLs. An image not decoded after 10 seconds
  prints without it.
- `exportPdf` lays the document out with the read-only renderer, the editor's `print()` with the
  editing one: the same pages (count, sizes, text), drawn alike but where the two differ. A
  table's header rows repeated on a continuation page are plain text in the editor's print and
  formatted in the PDF; the editor draws change bars beside tracked changes, the PDF does not;
  where a paragraph continues in a column of another width, the PDF can repeat or lose a few
  words there (08 in the corpus repeats two).
- A field's page in `exportPdf` is the page its paragraph (or table) starts on: a `PAGEREF` to a
  bookmark in a paragraph carried over to the next page gives the first page.
- Links: absolute links with a safe target (`https:`, `http:`, `mailto:`, `tel:`) and links to a
  bookmark of the document are PDF links; other targets (relative, `file:`) print as text. Headings (paragraphs with an outline
  level 1-6) are the PDF's bookmarks; a table of contents' dot leaders are not drawn (on screen
  neither).
- Pictures in EMF, WMF or TIFF print as their box. Comments are not printed: with markup their
  text is highlighted, without Word's balloons.

## React and the browser

- Server rendering gives the editor's shell, not its content: the document appears on
  hydration, so it is not indexed from the server HTML.
- `FoliEditor` is uncontrolled: `initialContent` is read once. Load another document with
  `editor.setDocument()` or a new `key`; there is no `value` prop.
- `editor.setDocument()` during an IME composition is not handled: load documents from a click
  or a file picker (which end the composition), not from a timer.
- A Content Security Policy without `'unsafe-inline'` styles hides the placeholder and breaks
  print sheets ([styling.md](styling.md#content-security-policy)).
- An editor inside a shadow root works in Chromium and Firefox but not in WebKit (Safari): WebKit
  gives a shadow root no selection of its own and the document's stops at the shadow host, so
  the caret is not read (typing goes to the start). A same-origin iframe works in all three
  (checked in Phase 21, `e2e/realms.spec.ts`; waiting for the owner's acceptance as a limit).
  In a shadow root, `@folijs/react`'s toolbar and navigation pane do not give the focus back
  where they took it from (they read the document's `activeElement`, the shadow host there).

## Word's look and everyday commands (Phase 29)

- Change Case writes the new text as a deletion and an insertion while tracking (as Word does);
  text of tracked deletions is left as it is. Title and sentence case look at each paragraph on
  its own.
- Ctrl+= and Ctrl+Shift+= (subscript, superscript) are taken from the browser's zoom while the
  document has the focus: Ctrl+minus still zooms the browser out. On a layout without = or the
  period and comma where a US keyboard has them, the keys are those places, not the characters.
- `wordKeymap()` is opt-in: without it Shift+F3 is find's previous result, Ctrl+Shift+8 the
  bulleted list and Ctrl+Shift+V the plain-text paste.
- The format painter is per story: formatting copied in the body is not painted in a header,
  footer or note, and the reverse. A click paints the word under it (no paragraph formatting);
  paragraph properties go to paragraphs a selection covers whole.
- Formatting marks are drawn over the text in a layer of their own (fixed, clipped to the
  editor): when the whole window scrolls, they can paint over an app's sticky toolbar that has no
  `z-index` of its own. Page and column breaks show as labels, not Word's dotted line. Their
  color token is read from `:root` only: in a shadow root the marks keep the default color.
- Zoom is CSS `zoom`: a picture's resize handles and a header or footer edited at a zoom other
  than 100% are not checked by hand yet. A device sending page-mode wheel deltas barely zooms.
- The status bar has no line count, and no proofing icon (Word's book that opens the Editor
  pane). The Language dialog has no Detect language automatically and no Set As Default, and
  offers 63 languages and the selection's (Word lists every one Windows knows). A language is
  set where Word writes it for its script, so the dialog cannot take an East Asian or
  complex-script language off again (pick another of its script): French picked for Japanese
  text is written in `w:val` and the status bar goes on showing Japanese, as Word's. The script
  is read from the letter alone: a run's `w:hint` (kept, not followed: `eastAsia` does not send
  shared letters to the East Asian slot) and `w:rtl`/`w:cs` (not modeled) are not. The
  editor's `lang` for text mixing scripts in one run (formatted alike) is Latin text's: a run
  wholly East Asian or complex script says its own (42.8); so does HTML export's (42.7).
  Markdown export writes no `lang` (CommonMark without raw HTML has no place for it).
  `countWords` counts no text boxes (they are opaque).
- Spelling is the browser's (38.3): no Spelling & Grammar pass (F7, Word's Editor pane), no
  grammar, no custom dictionary of the document. Chromium checks text in the languages the user
  set in the browser, whatever its `lang`; Firefox in the dictionary that matches `lang` when
  installed; WebKit in the system's. Review ▸ Spelling off writes `w:hideSpellingErrors` but
  leaves `w:hideGrammaticalErrors` as the file has it. Whether the browser underlines a word is
  not checked by the e2e tests (no browser reports its marks): the `spellcheck` attributes are.
- Hyphenation (38.4) is the browser's: words break where its dictionary for the paragraph's
  language says, not where Word's would, so lines and pages can break elsewhere than in Word;
  where the browser has no dictionary for the language (Chromium on Windows: Catalan, Polish…),
  nothing is hyphenated. Text with no language (no `w:lang` in its defaults, styles or runs, as
  `createDocument`'s) is hyphenated in the page's own `lang` in the editor (an app's
  `<html lang="en">`) and in `exportPdf` in its `lang` option, else in the exporting browser's
  `navigator.language` (42.7): when the two differ, its pages can differ from the editor's. Word's Manual hyphenation and Hyphenation Options (`w:hyphenationZone`,
  `w:consecutiveHyphenLimit`, `w:doNotHyphenateCaps`, kept as the file has them) are not offered.
  A paragraph's Don't hyphenate (`w:suppressAutoHyphens`, 42.3) is followed by CSS `hyphens:
  manual`: an optional hyphen in it still breaks a line.
- AutoFormat As You Type (38.5, `autoFormat()`) does the rules in [keyboard.md](keyboard.md)
  only: no ordinals (1st), fractions (1/2), hyperlinks from typed addresses, bold and italic from
  `*` and `_`, automatic numbered styles or tables from `+---+`, and none of Word's AutoCorrect
  list beyond (c), (r), (tm) and (e). Its button (52.5) is there for the last change only, until the
  caret leaves the paragraph; Word's shows again when the pointer is over any changed word. A stopped
  rule is off in every document with that plugin, and kept only if the app does (`onChange`). A list starts at the space after
  "1." only (Word also at a tab). The borders' styles and sizes for `___` `***` `###` and the
  dash bullet's character follow Word as far as known, not a file Word saved (its object model
  does not run AutoFormat). Quotes are English curly quotes in every language (Word follows the
  language for some, as « » in French with its option on). A quote typed through a dead key
  (US-International's `'` then a space) comes as a composition, which AutoFormat leaves alone:
  it stays straight (Word curls it).
- Shift+right-click keeps the browser's menu (its spelling suggestions); the page cannot tell
  where the browser saw a misspelling. In read-only and comment-only documents an app's own
  entries of the right-click menu are hidden with the editing ones.
- The mini toolbar is for the pointer, as Word's: the keyboard does not reach it (the ribbon
  has the same commands). It shows after a drag that ends in the editor's body, not outside it.
- The Styles gallery shows the Quick Styles only (`w:qFormat`, in the order of `w:uiPriority`), as
  Word's; the Styles pane has the others.
- The ribbon's icons are Lucide's, not Word's.

## Lists (Phase 51)

Checked against hidden Word 16 through its object model (ADR-0027), not its menus and dialogs, which
only a visible Word shows: how far its Bullets menu changes the list around the caret, which of
several lists Continue Numbering goes on from, and the words of its menus are Foli's reading.

- Not offered: Define New List Style, making a picture bullet (one in a file is kept, shown as its
  character, and gone when the level gets another), the multilevel dialog's "Apply changes to", "Add
  tab stop at", "Set for all levels" and ListNum field name, Set Numbering Value's "Advance value".
- Define New Bullet offers some characters, any one typed, and a font; not Word's grid of a font's
  characters.
- In a file, ordinals (1st) are shown in English and number words (One, First) as figures; Word writes
  both in its own language.
- Changing a list is not tracked, as in Word: rejecting all changes leaves its new look. That
  paragraphs were put in a list, or moved to a restarted one, is tracked, and rejected.
- With the caret in one item the whole list changes at that level; in headings numbered by their
  styles, that is every heading of the level.
- Continue numbering looks for a list before that numbers the level alike (format and text); one that
  numbers otherwise is not joined.
- The numbers selected by a press are not a text selection: copy and delete act on the caret. No key
  selects them: a dialog's Font… formats them from the keyboard.
- A dialog over paragraphs of several lists changes the first one's; a tile of a menu changes all.
- A drag from a number does not scroll the page at the window's edge.
- The menus show at most 24 of the document's own looks: the selection's, then the first in it.
- Define New Multilevel List shows a level linked to the default style as "(no style)", and takes a
  number of a deeper level (`[1][9]` at level 1), which shows where that level starts.
- Linking a level to another style, or to none, takes the number off all the paragraphs of the one it
  had, in headers and notes too, as Word does.
- Two styles made from two items of one level both show their numbers here. In Word they do until the
  file is saved: a level names one style, and Word, opening its own file as Foli's, shows no number for
  the other.
- Two people changing one list at the same moment both have their change when it is of different
  properties, but not when the list shares its definition with another, as any two made with the
  button do until one is changed: the later change stays and the other is lost whole (ADR-0027,
  decision 6). Two linking one style to two levels at once leave both levels naming it; its
  paragraphs are at one of them.
- In a shared session, a client of an earlier release reads all of this, but merges its own change of a
  level part by part: made at the same moment as another person's, the level can keep half of each,
  the same for everyone. It also shows its old numbers where they were not Word's: with a level
  skipped on the way down, and with several lists on one definition where one has a start of its own
  at a level under the first.

## Styles (Phase 50)

Checked against Word 16 through its object model (ADR-0026), not its dialogs, which only a visible
Word shows: what New Style offers first, what Update to Match Selection takes from mixed text, the
order of the pane and the words of its menu are Foli's reading.

- Not offered: Automatically update (a file's setting is kept, and Foli changes no style by itself for
  it), aliases (kept), locked or hidden styles, a keyboard shortcut for a style, a style's numbering
  in its own dialog (Define New Multilevel List's "Link level to style" sets it), making or changing table and list styles, Word's Style Inspector for table and list
  formatting, and importing styles from another document.
- Deleting a style asks nothing: one undo gives it back, with its text. Its paragraphs go on naming it
  and show in the default style, in Word too (which drops the name when it saves).
- Update to match the selection leaves the style's numbering, and its outline level unless the
  selected paragraphs have one of their own. Text that looks as the style now does loses that
  formatting of its own, unless that is more than 1000 stretches of text (one or more in each
  paragraph; text both bold and italic is two): they keep it, look the same, and do not follow a later
  change of the style.
- A new style made from an item of a list takes the list with it: text put in the style joins the
  list, and a number's level names the style, as in Word.
- A character style based on another, or bold text in a bold character style, can give a style made
  or updated from the selection another look than the text shows: bold in both the paragraph's and the
  character style shows as not bold, on Foli's pages as in Word, and only these commands read it as
  bold. Text deleted with tracking counts as text there.
- Pasting a paragraph style whose name a character style of the document has leaves two styles of one
  name.
- The applied-formatting pane is about the word a caret is in; between words, about the text typed next.
  It names formatting for complex-script or East Asian text only as Other formatting.
- One of Word's own added by Foli says no kerning (`w:kern`), which Foli does not model: Title is the
  one that has it.
- TOC Heading is not among the styles offered before the document has it.
- The panes are not shown in read-only and comment-only documents. New Style and Modify Style are the
  toolbar's dialogs: without a toolbar, `FoliStyles` takes `dialogs={false}` and its other entries work.
- A style changed while someone composes text (an input method) is drawn when the composition ends.
- Changing a style most of the document is based on (Normal) lays all of it out again.

## Word's dialogs (Phase 30)

- The Font, Paragraph and Tabs dialogs are the toolbar's: `openDialog`, Ctrl+D and the right-click
  menu's Font… and Paragraph… open nothing without a toolbar on the editor (the entries still
  show), nor on a comment-only toolbar.
- Paragraphs with different special indents (first line on one, hanging on another, or the same
  kind by different amounts) show Special blank: pick First line or Hanging to set By for all.
- The Font dialog has no Scale box (the model has no `w:w`), no kerning and no OpenType
  features; its preview shows a raised or lowered position by moving the sample, not against a
  baseline as Word's does. Font color and Underline color
  list Automatic, the theme's colors and Word's standard ones (no shades, no custom picker:
  the toolbar's color menu has those). With no text selected (empty paragraphs only), the
  dialog shows the paragraph's formatting but OK changes nothing: Word would format the
  paragraph marks, which Foli keeps (`markFormat`) but does not set from the dialog.
- The Layout tab's Margins menu has no Last Custom Setting and no Office 2003 Default; its
  presets are Word's inch values in every locale (Word's metric ones differ slightly). Page
  setup's Multiple pages has Normal and Mirror margins only (no 2 pages per sheet, no Book
  fold), and no gutter position: a gutter is always drawn inside the left margin (inside on a
  mirrored even page); Word's gutter at the top (`w:gutterAtTop`, kept in the file's settings)
  is never drawn. With mirrored margins, on an even page a wrapped floating object (square,
  tight, through, top and bottom) placed against the page moves with the text, by the inside
  margin plus the gutter less the outside one, and one behind or in front of text keeps the odd
  page's place against the page, so one placed against a margin drifts from it by as much;
  Word places both against the even page's own margins and mirrors inside and outside
  positions. Orientation swaps the page's sides but leaves the
  margins as they are (Word turns them with the page); Size checks an entry within a millimetre of its paper. Breaks has Remove
  section break, which Word's has not, for the Section menu it replaces in the ribbon.
- The default unit comes from `navigator.language`, not from the operating system's
  measurement setting (a browser does not expose it). Rendered on the server, the Layout tab's
  Indent boxes show centimetres until the page runs in the browser.
- Tab stops (42.4): the pages put text at left, center, right and decimal stops, at the
  hanging indent and at the document's default stops, with dot, hyphen, underscore, heavy and
  middle-dot leaders and bar tabs. Not as Word: a leader's characters are generated content
  (a constructed stylesheet Foli adopts, which a Content Security Policy without
  `'unsafe-inline'` styles allows; only a browser without `adoptedStyleSheets` falls back to a
  `<style>` element such a policy blocks, and shows no leaders) and fill the gap from the stop
  leftwards, not on
  Word's grid; the decimal separator is the run's language's (`Intl`), not the operating
  system's; stops are measured from the left edge in a right-to-left paragraph too; in a
  justified paragraph the spaces before a tab on a line that wraps are stretched (Word does not
  justify text before a tab); tabs in a centered or right-aligned paragraph, a right or center
  stop past the right indent and text after a tab that wraps are laid out as the browser places
  them, not as Word does; a tab inside content kept opaque (a field result shown from its XML)
  still goes to CSS default stops every half inch. Paragraphs with different stops show none in
  the list (Set and Clear All still work on each).
- The Paragraph dialog has no Mirror indents, no automatic space before or after (Auto) and no
  Asian Typography tab.

## The ruler (Phase 31)

- Right-to-left paragraphs are measured and dragged as left-to-right ones.
- In `FoliEditor`, a page wider than the window (a large zoom) scrolls the document sideways and
  the horizontal ruler with it: its handles are under the pointer where the ruler shows, not
  past the window's edge (an app can scroll the pages in a box of their own, as the
  playground's `?ruler` does).
- A table's columns show on the ruler for a top-level table of the body only (not a nested one,
  nor one in a header, footer or note), and only its grid's borders, not a row's own cell
  edges, and none while cells are selected; while changes are tracked the borders are disabled
  (as in the table). In an autofit table drawn wider or narrower than its grid, a border dragged
  (on the ruler or in the table) sets the width the grid then gives, so the next border may move
  (one fitted to its page keeps the widths it is drawn at; when its words do not fit together a
  border does not stay where it is dragged: the table is fitted again).
  A table as wide as the text puts its last border over the right margin's edge: take the margin
  above or below it.
  A cell's right indent marker sits over the lower half of the border's marker: take the
  border by its top.
- Tab stops added, moved or removed on the ruler are the document's (saved, in the Tabs dialog)
  and the pages lay text out at them (42.4). The tab selector has Word's five stop kinds, not
  its first-line and hanging indent entries, and the ruler draws no marks for the default stops.
- With several paragraphs selected, a stop moved on the ruler is cleared where it was and set
  in every selected paragraph (as the Tabs dialog does). A Word start, end or list (`num`) stop
  is shown as left or right, and moving one writes it back as that kind. A stop a table style
  gives a cell's paragraphs is shown, but moving or removing it leaves the style's in place
  (`setTabStops` reads the paragraph without its table style). Arrows step a stop over another
  rather than onto it; a drag onto one replaces it, as Word's.
- A paragraph with a left or right border draws its text at the border's spacing, not at its
  indent (the border's padding replaces the indent's, `styleParagraph`): its ruler markers show
  the indent the document has, not where the text is drawn.
- In a section with several columns the ruler shows the page's margins and the caret's column as
  the box its indents are measured from; columns are not shown or dragged.
- A header, footer or note open: the margins dragged are those of the body caret's section.
- The vertical ruler shows the top and bottom margins as the section sets them, also where a
  header or footer taller than its margin pushes the text; header and footer distances are not
  on it. It follows the caret's page: with that page scrolled out of view, its marks are too.
  Its Up and Down move a margin the way they point, so Up makes the top margin smaller (a
  slider's Up makes its value larger).
- A margin's edge is taken between the indent markers (Word's layout), a few pixels: hard by
  touch. While the left box or the hanging marker is dragged the other markers stay until the
  release. A drag a section's fixed column widths no longer fit is refused (the margin stays).
- The ruler reads the pages again in the next animation frame: in a hidden browser tab it waits
  until the tab shows.

## Themes and style sets (Phase 55)

[ADR-0031](decisions/ADR-0031-themes-and-style-sets.md) has the table of what keeps its link to the theme.

- **Releases before this one in a shared session.** A new theme, theme colors or fonts, a style set and the
  paragraph spacing do not stop them, but they draw tables and drawings in the colors they had. What does
  stop them (`unknown key`) is a change that stores a link of schema 20: inserting a shape or a cover page,
  coloring a shape, a line or an underline from the theme's part of a palette, adding a chart's series, or
  pasting such content. They cannot open or join a document that already holds one: every imported file
  with a shape, a chart or SmartArt in its theme's colors does.
- **Documents saved by a release before this one** have plain colors in their shapes, text boxes, charts
  and SmartArt: a new theme does not change those in Foli until the `.docx` is imported again. Exported,
  their files still have the links, so Word does draw them in the new theme. Once such a document gets its
  first link of schema 20 (a shape inserted, say), what its drawings, underlines and shadings show is
  written as plain colors, the same ones. If its file has no theme part, a shape colored by its style and a
  text box filled from the theme were shown without a fill, and are then written without one.
- A plain color picked in place of a theme's, the very same color, is written plain. The one exception:
  once the last link of schema 20 is gone that way, the document says an earlier version again, and the file
  keeps its links where the color is still the one they gave. After a change of theme that color comes back
  as the new theme's. In a file without a theme part the same holds for colors taken off: where a shape
  colored by its style was the only thing with links, its fill and outline are there again in the saved file.
- A theme part that cannot be read is replaced whole when the theme changes; until then it stays as it is.
- When someone else changed the theme, or its colors or fonts alone, after your own whole theme, undoing
  yours changes nothing: theirs holds, and the theme of before does not come back.
- Plain, whatever the theme: watermarks, VML text boxes, a pattern's own color, and, in a file whose
  `w:clrSchemeMapping` is not the usual one (a dark page by its theme), its drawings; its text and borders
  follow by the usual mapping.
- A font chosen in the font box, theme fonts among them, is a name: it does not change with the theme.
  Text in the document's own font does.
- An underline whose theme color comes from its style takes that color as a plain one when its line is
  changed.
- Not offered: Word's Effects, a paragraph spacing of one's own (the agent has it), saving a theme, colors,
  fonts or a style set under a name (an app can list its own in `themes`). Customize Fonts sets the Latin
  fonts; those for East Asian and complex scripts stay.
- A style set gives its look to the styles the document has and adds headings 1 to 3, Title, Subtitle and the
  quotes. A heading 4 to 9 or a caption first used later comes with Word's look: choose the set again.
- The look under the pointer is shown on the pages in documents of up to 2,000 blocks; in a longer one, or
  while an input method composes, only the menus' samples show it.
- An agent's own colors (`format_text`, `object`, `edit_table`) are plain RGB: they do not follow the theme.
- Open, for a person: a real input method while someone else changes the theme (tested with a simulated
  one), the menus and dialogs with NVDA, JAWS and VoiceOver and by touch.

## Page decoration (Phase 32)

- The page color is drawn as its color: Fill Effects (a gradient, texture, pattern or picture
  behind the page) are kept in the file while the color stays, not drawn; a new color replaces
  them, as Word's Page Color does. A theme color follows the theme (55).
  The page color is printed and in `exportPdf` (Word prints it only with "Print background
  colors and images" on).
- Page borders are drawn as lines: an art border (apples, stars…) as a solid line of its width,
  a double, triple or thick-thin border as CSS draws `double` (one line when thin), a wave or 3-D
  border as a solid line. A border's shadow (`w:shadow`) and frame are kept in the file, not
  drawn; changing the borders writes them anew without them. Borders measured from the text
  are placed from the section's margins, not around a header or footer (Word's "Surround
  header" and "Surround footer" settings are kept, not applied).
- The Page Borders dialog has None, Box and Custom (not Word's Shadow and 3-D), no art borders
  and no preview; its sides are check boxes and one distance applies to every side.
- Watermarks are Word's VML ones (`PowerPlusWaterMarkObject…`, `WordPictureWatermark…`): a
  DrawingML shape or picture named as a watermark stays opaque, and one positioned other than
  centered on the margins is drawn centered. A text watermark's letters are drawn stretched over
  its box with SVG (`textLength`), close to Word's WordArt but not its exact glyph shapes; a
  picture's washout is a CSS filter. Watermark sizes Foli makes follow Word's proportions for
  Calibri capitals; another font is drawn in the same box. The gallery has Word's diagonal
  presets (Custom watermark… has Horizontal). A picture watermark needs the toolbar's `upload`;
  with no new file picked the dialog keeps the picture, its washout changed, and its Scale
  applies to a new picture only.
- Paragraph borders are drawn on each paragraph alone: Word joins the boxes of neighbouring
  paragraphs with the same borders (one box, the border between them drawn only when set), and
  draws the border between paragraphs; Foli draws each box, and no border between. Shading is
  drawn as its fill color: a pattern (10%, stripes…) and its color are kept and written, not
  drawn. The Borders and Shading dialog has no preview, no Shadow or 3-D setting, and no Page
  Border tab (Design ▸ Page Borders has it); Shading in Home's menu sets a clear fill.
- Line numbers are drawn from the text's line boxes as laid out (a floating picture's box left
  out), each beside its own column: a line of a picture alone may count differently from Word,
  and lines in tables, headers, footers, notes and text boxes are not numbered (as in Word). The
  numbers use the page's font, at most 11 pt, at the bottom of their line (not on its
  baseline), not Word's Line Number style; "From text" Auto is a quarter inch. They are not
  dimmed while a header or footer is open. An `lnNumType` without `w:restart` is continuous, as
  Word 16 writes and reads it (ECMA-376 says each page). An `lnNumType` without `countBy` numbers no line in Word
  and stays in the section's verbatim XML. The Line Numbers menu sets the caret's section (Word
  applies it to the selected sections).
- In the Borders and Shading dialog, None or a side turned off removes the paragraph's own
  borders only: a border its style draws stays (Home ▸ Borders' menu turns one off with a
  `nil` border, as Word does).
- On a dark page color, text in Automatic color stays black (Word draws it white).
- A file whose `w:background` Word hides (no `w:displayBackgroundShape` in its settings) shows
  the color in Foli; its settings stay as they are unless the color is changed.

## Docs and tooling

- The docs site's search matches headings and API names, not body text. The API pages show
  each declaration's `.d.ts` text; code is not highlighted.
- The guides' TypeScript samples are compiled and mostly run by `pnpm test`; their CSS samples
  are not checked, beyond the variable names existing.
- Benchmarks run by hand on the owner's machine against its baseline (`pnpm bench`), not in a
  hosted CI; the browser ones run on the dev server.

## Insert extras (Phase 35)

- Insert ▸ Symbol inserts a character of a font as text in that font (`w:rFonts`), as Word does
  for a Unicode font. A symbol font's own characters (Symbol, Wingdings: Word's `w:sym`) are not
  offered: the dialog's subsets are Unicode blocks, drawn in the font chosen, and a file's
  `w:sym` stays opaque. The fonts are the font box's. The recent symbols are kept while the page
  is open, not across visits (Word keeps them in the user's settings). En Dash, Optional Hyphen
  and the other special characters without a key in the dialog have none in Foli: Word's
  Ctrl+Num - and Ctrl+- are left to the browser (zoom out). A character code outside the
  dialog's 24 subsets is not taken (Word takes any code of the font). A recent symbol inserted in
  a font shows in that font in the menu; its font is in its name.
- Insert ▸ Date & Time offers Word 16's own formats for English (United States); for its other
  languages the formats are the language's own (CLDR's, through the browser's `Intl`) rather
  than Word's list for it (Catalan's genitive "de" is written before every month, also where the
  language says "d’abril"). The language box starts at the selection's language when offered
  (else the browser's). AM and PM are written as
  `AM/PM` in every language's pictures.
- Insert Caption numbers the new caption where it stands; the captions of its label after it
  keep their numbers until fields are updated (Word renumbers them). Its dialog has no Numbering
  "Include chapter number" and no AutoCaption; a new label lasts for the dialog (Word keeps it in
  the user's settings), though the document's own labels are offered again from their `SEQ`
  fields. The Table of Figures dialog has the label and links only (no tab leader, format or
  "Include label and number" choice); a table of figures by style (`\t "Caption" \c`) or by
  entry fields (`\f`) is kept, not updated. A caption of a floating picture, shape or text box
  goes in the text after its anchor paragraph (Word 2013 and later put it in a text box grouped
  with the object), and captions inside text boxes are not listed in a table of figures (Word's
  are).
- Equations (35.4) are drawn by the browser's MathML from Word's OMML: the layout is the
  browser's, close to Word's but not the same (spacing, the size of operators, where a long
  equation breaks: Word breaks one over lines, the browser does not). Delimiters around a matrix
  or cases may not stretch to their height in every engine. A box and a border box are drawn as
  their content (no border); an equation's own run formatting (color, size) inside it is not
  drawn, the paragraph's is; a display equation is centered whatever its `m:oMathParaPr`
  justification says. Text a tracked change deleted inside an equation is not drawn in any
  review view (Word shows it struck through). Bold Greek and sans-serif italic letters in an
  equation are drawn in the plain style.
- Equations are edited in their linear form (Word's UnicodeMath) in a box, not in place as Word
  edits them. The linear form Foli reads is a subset: fractions, scripts, roots, n-ary operators
  with limits, delimiters, binomials, matrices, functions (`sin`, `lim`…), Word's invisible
  brackets and the common `\name` symbols; accents, bars, boxes, equation arrays and text in
  quotes are not read from it, and an equation holding them is written back as its linear form
  shows it. An edited equation loses its runs' own formatting and Word's run properties
  (written anew in Cambria Math), the spaces in its runs, and a delimiter's own separator
  character (written as Word's default). Editing an equation while tracking changes records
  the old one deleted and the new one inserted (one's own insertion is changed in place);
  inserting, deleting or pasting one while tracking marks it whole, written as Word writes it
  (each run and structure marked); an equation Word marked part by part keeps its marks as
  read, not shown as changes in Foli. In the
  linear form, a binomial under a root (`√(n¦k)`) is read as text, a postfix mark before `/`
  (`a!/b!`) is not taken into the numerator, a script after a prime (`x'^2`) goes on the prime,
  an ASCII `|` inside brackets starts an absolute value (Word's separator is `│`), and an
  unclosed bracket is closed at the end.
  Insert ▸ Equation has Word's nine gallery equations, not its Office.com ones or saved ones.
- Insert ▸ Cover Page has three designs of Foli's own, not Word's (Whisp, Banded, Ion…: those are
  Microsoft's content); Word lists Foli's cover as the document's cover (it is Word's Cover Pages
  building block), but its fields are plain content controls, not bound to the document's
  properties as Word's are (filling the title does not set the file's title). A cover Word made
  is kept and replaced or removed as one; its look is drawn as its shapes and text boxes are. The
  cover follows the theme (55); one inserted by a release before does not. Its fields name no glossary placeholder: emptied in Word, one shows Word's generic
  placeholder text.

## Export and views (Phase 37)

- HTML, Markdown and Text exports write an equation as its characters, not its linear form
  (that needs the view's OMML reader in core).
- Word's Draft view is not built: Web Layout is the one view without pages.

## The app shell (Phase 39)

- Languages: six shipped (es, ca, fr, de, it, pt-PT), written in Word's terms from Microsoft's
  published vocabulary, not checked against installed localized Word builds. One English text is
  one message wherever it shows ("Clear" is the Tabs dialog's button and a shading pattern,
  "Normal" a style and a margins preset): a language that needs two words for it has one.
  Messages are not plural-aware. The view's own strings (such as the date picker's OK, a list
  control's "Choose an item", the accessible names of the header and footer areas, a shape or a
  text box) and what commands write into the document (a watermark's "DRAFT", a caption's label
  "Figure", an empty table of contents' text) stay English. No right-to-left language is shipped.
- KeyTips of translated tabs and items come from the translation's letters, not localized Word's
  own (Word's Spanish has its own fixed letters).
- A collapsed group's KeyTip is one letter its tab's items leave free, not Word's two-letter
  "Z…" ones: a tab whose items take all 35 leaves its collapsed groups none (their items'
  letters still press them, unseen). A change of width closes an open group.
- The keyboard shortcuts' help: Ctrl+/ needs / unshifted on the layout (Ctrl+Num / works
  everywhere); F1 is the editor's only with `wordKeymap()`.
- `editor.dirty` counts undoing back to the saved state as a change, as Word does; a document
  never saved shows Saved in the status bar (nothing to save). A collab peer's change makes it
  dirty.
- The try page keeps documents in the browser only (IndexedDB), ten files and twenty versions
  each. Its Compare with current makes the comparison the document (the document as it was kept
  as a version), as Word opens a new one. Review ▸ Compare (49.5) compares the open document with one
  file (Word asks for two) and opens the result as a file of its own; there are no side-by-side
  panes of the original and revised. The result has the revised document's package: a picture that only
  the original's package has is a gray box, unless the app gives both documents with their images in
  them (`embedImages`), as the try page does up to its budget (3 MB an image, 10 MB a document). A
  picture replaced by another under the same part name, with the same size on the page, alt text and
  other properties, is not marked as a change: the revised one shows.
- Compare (`compareDocuments`, 42.13, 56.3) compares the body, headers, footers, notes, text boxes and
  comments. The result's styles, numbering and section setups are the revised document's,
  unmarked, and the result is not protected. Moves are a deletion and an insertion (Word's
  "Moves" is not offered); a table's, row's or cell's properties, a section break and the
  paragraph mark's own formatting are not compared, so Reject All does not bring back the original's
  section breaks, paragraph mark formatting or table, row and cell properties. A header only the
  original has is added with its text deleted: accepting leaves an empty header. Where the two have another
  number of sections, which section a header was of is not known: it is then the revised document's, and the
  original's own are added only where the revised has none. A comment only the
  original has stays beside the revised's, and accepting or rejecting does not take it away. A table whose
  number of columns changed is deleted and inserted whole, with a paragraph between them (Word's
  tables cannot touch) that accepting and rejecting remove. Deleted content keeps the original's
  style ids, read in the revised document's definitions, and its list numbering where the
  revised document has that list (else it is shown unnumbered); its bookmarks, comment anchors
  and content controls (inline and around blocks) are dropped (not restored by Reject All;
  Word keeps a control whose content it accepts away). The original's notes,
  text boxes and pictures it refers to are kept under keys of their own when the revised
  document uses the same key for something else (a note whenever it has that key: a deleted
  reference gets a copy, so Reject All gives a note an equal copy, not itself, 43.8); such a picture's bytes are asked for on export
  (`ExportOptions.resource`), the revised package not holding them. A picture is compared by its
  key and properties, not its bytes. Blocks Foli keeps verbatim (an opaque or foreign block)
  cannot be recorded as changed: one only in the original is left out, unmarked, one only in
  the revised is kept, unmarked. A formatting change is recorded where the run's properties
  differ, even when the text looks the same (Word compares the formatting shown). Accepting all
  where a content control showing its placeholder was inserted whole shows the placeholder again
  with its own formatting: the controls reconcile their placeholder text, which loses its
  language (`lang`) and kept run properties (`runExt`). A content control only in the revised
  document has its content marked inserted, but Word keeps the control itself when rejecting
  (Word does not track controls): Word's Reject All on the comparison keeps an inserted control as
  an empty placeholder. Beyond the bounds,
  large changed regions show as deleted and inserted whole rather than word by word. Rejecting an inserted table row that
  starts a vertical merge leaves that row's text, still marked as inserted, in the row below it; no text of the
  original is lost.
- Combine (`combineDocuments`, 56.3) keeps the first document's controls, bookmarks and sections; the
  second's own are dropped, their text kept. Of two formatting changes of one text it keeps one
  (`formattingFrom`), unmarked; formatting added to text whose formatting change is still pending is part of that change,
  so what the second copy added there is kept only with `"revised"`. At one place the first's insertion comes before the second's (Word puts the second's
  first). Its tracked changes say what each copy did; what one copy had accepted already is nobody's change in it.
  Where that leaves it open (the other copy still has that change, a row was emptied by it, a letter repeats beside
  it), the text can show once more as the user's own change, and is then to be rejected there. What the two have
  different without tracking in a link's address or in a table row's properties (the header row) is not
  marked: the first's stays. Where sections share a header in the first and not in the second, the section
  with another in the second gets a header of its own, which it keeps when the changes are rejected.
