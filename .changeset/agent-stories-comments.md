---
"@folijs/agent": minor
"@folijs/mcp": minor
"@folijs/docx": patch
"@folijs/core": patch
---

Headers, footers, notes and comments for an agent (43.6). `page_setup` (`pageSetup`) adds a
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
