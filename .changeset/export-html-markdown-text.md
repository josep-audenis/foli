---
"@folijs/core": minor
"@folijs/view": patch
---

`exportHtml`, `exportMarkdown` and `exportText`: a document as an HTML page, as Markdown
(CommonMark with GitHub's tables, strikethrough and footnotes, no raw HTML) or as plain text,
without a DOM. Each returns `{ content, dropped }`, `dropped` naming what the document held that
the format cannot (`ExportLoss`). Headings, lists (Word's numbers kept where a list cannot show
them), tables with merged cells, links, bookmarks, emphasis, pictures (from the resource's or the
app's URL, `picture`), footnotes and endnotes; tracked changes as accepted, rejected or (HTML)
shown; comments on request (`comments`). The view's Symbol and Wingdings bullets now come from
core.
