# Clipboard HTML fixtures

`text/html` (and one `text/rtf`) as each source puts it on the clipboard, used by
`src/clipboard.test.ts`, `src/clipboard-rich.test.ts` and the playground's e2e.

## Captures

`*-capture.*` were copied for real on 2026-12-27, on Windows 11, from content invented for them:

| File                                                                | Copied from                                                                                                                                                                                                     |
| ------------------------------------------------------------------- | --------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `word-capture.html`                                                 | Word (Microsoft 365), a new document made for it: heading, bold, a bullet list, a table with a header row, shading and merged cells, a picture                                                                  |
| `word-capture-picture.rtf`                                          | The picture of the same copy, cut out of its RTF: the PNG and the WMF beside it                                                                                                                                 |
| `spreadsheet-capture.html`                                          | A spreadsheet program, a new sheet: a merged title, shaded headers, borders, numbers                                                                                                                            |
| `web-page-chromium-capture.html`, `web-page-firefox-capture.html`   | An invented page in Playwright's Chromium and Firefox, all of it selected and copied                                                                                                                            |
| `mail-page-chromium-capture.html`, `mail-page-firefox-capture.html` | An invented HTML mail (nested layout tables, inline styles, a tracking pixel) shown as a page in the same browsers. **Not a copy out of a mail program**: none could be used without opening a person's mailbox |

Changed in them, and nothing else: the user's folder in the programs' temporary paths is
`C:/Users/user`, languages are `EN-US`, and Word's list of latent styles (300 lines) is out.
What they showed that the hand-written files did not: Word writes a small picture into the HTML,
a JPEG labeled `data:image/png`; it writes widths as `.5pt` and colors by their CSS names.

To add one: copy content made up for it (never a real document or mail), paste it into a page
that logs `event.clipboardData.getData("text/html")`, and look for names, paths and addresses.

## Hand-written files

The others are **hand-written approximations** of each source's format. They reproduce the
traits the parser must handle: Word's `MsoNormal` classes, `<o:p>`, `mso-list:Ignore` and
conditional comments, and its list paragraphs with levels and number markers (`word-lists.html`);
an online editor's `<b style="font-weight:normal">` wrapper, styled spans, and its lists with a list
nested directly in a list, `start`, links styled by spans, and alignment
(`google-docs-lists.html`); another office suite's `<font>` and `western` classes; a browser copy
with scripts and images. Replace or extend them with real captures while running the manual checks in
[docs/testing/ime.md](../../../../docs/testing/ime.md).
