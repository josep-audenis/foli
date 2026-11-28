# ADR-0020: The File tab, HTML, Markdown and text export, and views

- **Status:** Accepted when merged, task 37.1 (2026-11-28), by an agent's review, as the owner
  asked for Phase 37 (one PR per task, reviewed, merged).
- **Context:** Phase 37 adds Word's File tab (the backstage: New, Open, Save, Save As, Print,
  Info, Close), export to the formats an editor of this kind offers (HTML, Markdown, plain text,
  beside `.docx` and `exportPdf`), and the View tab's views (Print Layout, Web Layout, Read Mode,
  Outline, Draft, Focus). Until now opening and saving were the app's (the try page has its own
  buttons), and there was no HTML, Markdown or text export: the clipboard's HTML is the view's,
  built with the DOM in Word's look for pasting into other editors, not a document to keep.

## Decision

1. **The File tab is a `FoliBackstage` component an app fills.** Foli does not read or write
   files: New, Open, Save and Close call the hooks the app gives (`onNew`, `onOpen`, `onSave`,
   `onClose`); Save As lists the formats and calls `onSaveAs(format, exported)`, with what core
   made for HTML, Markdown and text (`ExportResult`; `.docx` and PDF are the app's to make with
   `@folijs/docx` and `@folijs/pdf`, which `@folijs/react` does not depend on), so where they go
   stays the app's. Print and Info are built in. An entry whose hook is missing is not shown.
   A ribbon (`FoliToolbar` with tabs) given `backstage` draws Word's File button before its tab
   list (a button with a popup, not a tab: it shows no groups) that opens the backstage over the
   editor, a modal dialog; it takes the focus (the entry of the page it shows) and gives it back
   to File on Escape or Back; it stays usable in a read-only or comment-only editor, the
   properties then shown, not edited. Built in 37.3.
2. **HTML, Markdown and text export are `@folijs/core` serializers of the model**, with no DOM:
   `exportHtml(document, options)`, `exportMarkdown(document, options)` and
   `exportText(document, options)`, each returning `{ content, dropped }`. `dropped` lists, in a
   fixed order, what the document held that the format cannot (`ExportLoss`: `formatting`,
   `headersFooters`, `pictures`, `drawings`, `equations`, `comments`, `trackedChanges`, `fields`,
   `contentControls`, `breaks`, `bookmarks`, `links`, `tableLayout`, `hiddenText`, `unsupported`,
   `custom`), so an app can say so before the user keeps the file. The input is validated as
   `parseDocument` does. What each format holds:
   - **HTML** (a page, semantic markup, no CSS but alignment): headings `h1`–`h6` from the
     outline level, paragraphs and their alignment, lists (`ul`, `ol` with Word's start and a
     letter or roman type; a number a list cannot show, "1.2" or "(a)", is the paragraph's text),
     tables (header rows in `thead`, merged cells as `colspan` and `rowspan`, cells' blocks),
     links (unsafe targets left out) and bookmarks (ids), bold, italic, underline,
     strikethrough, superscript, subscript, highlight, line breaks (a web page has no pages: a page
     break is a line break, and reported), pictures, notes after the text, comments and tracked changes as asked (`changes: "shown"` writes `ins` and
     `del`). Fonts, sizes, colors, spacing and indents are not written.
   - **Markdown** (CommonMark with GitHub's tables, strikethrough and footnotes; no raw HTML, so
     it can be shown with HTML off): headings, paragraphs, bullet and decimal lists nested by
     their indent (other numbers as text), tables (the first row as the header, a cell's blocks
     on one line), links, bold, italic, strikethrough, line breaks, pictures, notes and comments
     as footnotes. Markdown's characters are escaped; emphasis is closed before a break or a
     reference, and left out where a run's edge is punctuation against a letter, as
     CommonMark would not read it (reported); lists Word numbers apart stay apart.
   - **Text** (as Word's Plain Text save): a line per paragraph and per line break, list numbers
     and bullets as Word shows them, a table's cells parted by tabs, notes and comments after
     the text with `[1]` where each is.
   - In all three: tracked changes as accepted by default (`changes: "original"`: as
     rejected); comments only with `comments: true`; fields as their results; text boxes' and
     shapes' text after the paragraph they are anchored in; equations as their characters
     (their linear form needs the view's OMML reader); content Foli keeps opaque as its text;
     custom nodes as their `text(attrs)`. Pictures need a URL: the resource's own `url` or `data`,
     or the app's `picture(key, resource)` (a `.docx`'s images have neither: the app gives
     object URLs, its own, or `data:` URLs). Headers, footers and page setup have nowhere to go.
3. **Views are a view option, `layout`**, set when the view is made (as `paged`, which much
   of the view is built around); another layout is another view on the same editor, so the
   document, its history and its selection go on across a switch. Which one the app shows is
   the editor's setting, as the ruler's switch is (core's `viewLayout`, `setViewLayout`: a
   built-in plugin's state, no step, nothing to undo), so the View tab's buttons are commands;
   React's `FoliCanvas` makes the view again when it changes (its `layout` prop wins), the focus
   kept in the document. Built in 37.4: `"print"`, the pages (the default); `"web"`, one flow
   without pages at the view's width (the story flow of ADR-0007; no headers, footers or notes);
   `"read"`, read-only, the text in columns of the screen's height that the arrows, Page Up and
   Page Down turn. `"outline"` (37.5) is React's `FoliOutline`, the body as a tree of headings
   and text, in place of the pages (`FoliEditor` swaps them; a view asked for it draws the
   pages), its Promote, Demote and Move commands core's. Focus (37.6) is the editor's setting
   too (`focusModeOn`: `FoliEditor` shows the document alone over the window), full screen the
   browser's (the Fullscreen API); neither is a layout. Word's Draft view is not built (Web
   Layout is the one flow).
4. **Document properties (Info) are the envelope's `properties` (schema 14, 37.3)**: title,
   subject, creator, keywords, description, category, lastModifiedBy, created and modified, as
   `docProps/core.xml` has them; `setDocumentProperties` changes them through an `EnvelopeStep`
   (one undo step, never tracked, shared with collaborators). Left out, a `.docx` keeps the
   part it has, so a document saved before schema 14 exports as before (no earlier release kept
   them in an `ext`: nothing to adopt). Given, export writes each modelled element that differs
   into the part, the rest of it as it was, or adds the part (and its relationship) where the
   package has none. A document that says 13 or less holding them is refused; Word's files,
   which all have `core.xml`, import as 14. Foli does not set `modified` or `lastModifiedBy`
   when it saves (Word does): an app that wants them sets them before `exportDocx`.

## Options rejected

- **Exports in `@folijs/view` from the rendered pages:** they would need a DOM, so not run in
  Node, a worker or the MCP server, and would read Word's look (inline styles of every run)
  instead of the document's structure.
- **A separate `@folijs/export` package:** one more package to version for three functions that
  only need core's model and resolver (about 3 kB gzipped).
- **The backstage reading and writing files itself (`showSaveFilePicker`):** browser support
  differs, and apps keep documents in their own storage; the hooks let each app decide.
- **Views as separate components:** each would need its own editor or a copy of the view's
  wiring; a layout option keeps one editor, one history and one selection.

## Consequences

- An app can save a document as HTML, Markdown or text from Node or the browser, and knows what
  each file lacks. Word's own HTML export keeps far more of the look (`mso-` styles); Foli's is
  for reading and reuse, not for opening again in Word.
- Markdown numbers lists in decimal only, as the format does: legal numbering ("1.2") and
  lettered lists keep their numbers as text, not as lists.
