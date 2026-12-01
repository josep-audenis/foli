# ADR-0024: Agent edits Word cannot track

- **Status:** Accepted when merged, task 43.1 (2026-11-30), by an agent's review, as the owner
  asks for phases (task by task, merged after review).
- **Context:** Phase 43 gives an agent every change a person makes in Foli's UI
  ([the parity table](../guides/agent-parity.md)). `@folijs/agent` and `@folijs/mcp` promise
  that every edit is a tracked change a person accepts or rejects
  ([ADR-0009](ADR-0009-mcp-server.md), [ADR-0013](ADR-0013-agent-tools.md) point 6): a
  session's editor tracks with its track state pinned on. Some changes cannot be tracked, in
  Word either: Word says "This action won't be marked as a change" and makes them, for merging
  and splitting cells, column widths, an object's size, position, wrapping, order, crop and
  rotation, a shape's look, the page color, the watermark, the document's properties and its
  settings (mirrored margins, hyphenation, default tab stop, different odd and even pages, note
  options), bookmarks and alt text. Core refuses most of them while tracking (`mergeCells`,
  `setColumnWidth`, `autoFitTable`, `setObjectSize`, `setShapeLook`…) and makes the others
  untracked (`setPageColor`, `setWatermark`, `setDocumentProperties`). Today `edit_table`'s
  `insert_columns`, `delete_columns`, `merge_cells`, `split_cell` and `column_width` are always
  refused (`UNTRACKED_TABLE_EDIT`), and the rest has no tool. Core also refuses a few
  insertions Word does track: an equation and a cover page.

## Decision

1. **What Word cannot track is refused by default.** Each such change gets its tool or option
   (the parity table marks them `--untracked`), and by default the tool refuses it, saying that
   Word cannot track it and that nothing was changed, and what the model can do instead (tell
   the person, or do what can be tracked: a new table in place of an old one, as now).
2. **The host may allow them.** `SessionOptions.untracked: true` in `@folijs/agent`, and
   `--untracked` in `@folijs/mcp` (as `--review`), let the session make them. Off by default:
   the person who starts the server decides, not the model. The session makes such a change
   with tracking off for that one transaction and on again after it, inside the call's
   checkpoint (a refusal or a `run` that throws takes it back as any other).
3. **The answer lists them.** A tool's result names each untracked change it made ("untracked:
   column widths of table b12"), in its text and in `Changed.untracked`, so the agent can tell
   the person what a review will not show. `run` lists them for the whole script.
4. **What Word tracks as an insertion is inserted tracked.** Equations, cover pages, text
   boxes, shapes, captions, fields (page numbers, dates, cross-references), tables of contents
   and of figures, content controls and breaks are content: inserted as a tracked insertion,
   which rejecting removes. Where core refuses that while tracking (`insertEquation`,
   `insertCoverPage`, `removeCoverPage` today), the Phase 43 task that adds the tool makes core
   record it (an insertion mark on what it adds, as Word writes it); only if that is too large
   for the task does the item go behind `--untracked`, with the reason written in the task's
   "Built:" note and in `limitations.md`.
5. **What changes formatting is tracked as formatting.** Run, paragraph, section, table, row
   and cell properties are recorded as Word records them (`w:rPrChange`, `w:pPrChange`,
   `w:sectPrChange`, `w:tblPrChange`, `w:trPrChange`, `w:tcPrChange`); those tools need no
   option.
6. **Comments are not tracked changes, and stay out of this rule.** Adding, replying to,
   resolving and reopening comments needs no option; editing or deleting another author's
   comment (a thread holding another's reply too, which goes with it) needs `--review`, as
   accepting or rejecting another's change does.

## Consequences

- A host that leaves the option off gets today's promise unchanged: every edit is a change a
  person rejects. One that turns it on accepts that the agent's untracked edits are seen only in
  the tool's answers and the document itself; Word's own users have the same limit.
- `UNTRACKED_TABLE_EDIT` becomes the default refusal of `edit_table`'s untracked actions and
  names the option; `toolsFor` takes `untracked` as it takes `reviewing`, so the tools'
  descriptions say what the session allows.
- The tools grow: `page_setup`, `object` and `move_block` in the agent, `compare` in the server
  (Phase 43's tasks); ADR-0013's aim of 20 tools is passed, and each task records its cost there.
- Core gains tracked insertion of equations and cover pages, or those two wait behind the
  option with a written reason.
- An untracked edit cannot be undone by a reviewer: they undo it by hand, in Foli or Word.

## Alternatives considered

- **Refuse them always** (today's rule for tables). Keeps the promise, but leaves an agent unable
  to do what a person does every day (a column width, a picture's size), which is Phase 43's
  goal; the person would do each by hand.
- **Allow them always, listed in the answer.** Simplest, but breaks the promise every host has
  read in the README without asking it: a model could change a document's properties or
  watermark with no review.
- **Record them as Foli's own tracked changes** (a custom revision). Word would not read it back,
  and the file is Word's; lossless round trip forbids it.
- **A comment on each untracked edit.** A comment cannot hold a watermark or a document
  property, and it clutters the review with notes no one can accept; the tool's answer reaches
  the person through the agent instead.
- **Ask per edit** (the model asks the person before each). An MCP server cannot ask the person;
  the client can, and an option the person sets once is that question asked up front.
