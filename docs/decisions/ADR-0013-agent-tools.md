# ADR-0013: Agent tools: the definitions in `@folijs/agent`, one tool per area

- **Status:** Accepted when merged, task 23.1 (2026-11-23), by an agent's review, as the owner
  asks for phases (task by task, merged after review).
- **Context:** Phase 23 gives the agent what a person does in the editor: tables, text and
  paragraph formatting, lists, pictures, breaks, notes, headers and footers, review. Until
  now the tools' words (names, descriptions, JSON Schemas, the instructions) lived in
  `@folijs/mcp` (`mcp/src/tools.ts`), tied to the server, and code mode's `doc` methods were a
  second list of the same operations (`mcp/src/code.ts`). An app running its own model loop on
  `@folijs/agent` wrote its own schemas from the README's suggested prompt.

## Decision

1. **The definitions are `@folijs/agent`'s.** `AGENT_TOOLS` lists each tool once, over any
   session: `name`, `description`, `inputSchema`, `run(session, args, host?)` (`host`: a picture's bytes by path) and its code-mode
   `methods` (name, the line a script is told, what a run counts of it, the call).
   `agentTools(session)` binds them to one session and checks a call's arguments against the
   schema (`invalid`, moved from the server with the `JsonSchema` types), answering the model in
   words when they do not fit. `INSTRUCTIONS` is what to say once, before the tools. An app
   gives its model these and writes no schema of its own.
2. **The server adds only what is its own.** `@folijs/mcp` serves `AGENT_TOOLS` with a
   `document` argument added to each schema, wraps each call in its checkpoint and weight check,
   and keeps the tools that are about files (`open`, `save`, `close`, `list_documents`) and
   `run`. Its instructions are the library's with where documents come from and go. Code mode's
   method list, its dispatch and the `doc` summary in `run`'s description are built from the
   definitions' `methods`: a method added to a tool is a method of `doc` with no change in the
   server.
3. **One tool per area, an `action` field.** Every tool's description costs the model context
   on every call, so Phase 23 adds few tools: `edit_table`, `format_text`, `format_paragraph`,
   `insert` and, behind an option, the review tool (23.3–23.8; only for a session that reviews, `toolsFor`). Headers and footers (23.7) need
   no tool: their blocks get handles, marked with their story in a read, and the existing tools
   take them. Code mode gets a method per action, where a call costs nothing in descriptions.
4. **How a handle names part of a table.** A table is named by its own handle (the
   `table, 3 rows, 2 columns` line's). A row and a column are 1-based indexes as `read` prints
   them (`r1 c1`, the column being the grid column; a cell spanning two is named by its first).
   A cell is its table's handle with a row and a column, or the handle of a paragraph in it,
   which stands for its cell. A model reads indexes it can see; a handle per row or cell would
   double the lines of a read. The indexes are `read`'s, and the table tools resolve them by the
   same walk: rows as they are with every change accepted (a row deleted as a tracked change is
   not counted), columns of the grid. A column inside a span names the spanning cell; a cell
   merged up names the top cell of its merge, which holds the text. `read` counts a row's
   `gridBefore` (23.3), so that `c` is the grid column core counts.
5. **How `on` names text for formatting.** As `comment` already does: `on` is text of the block
   exactly as `read` shows it, there once, or with `all` every place it is. Without `on` the
   whole block is formatted. Positions are never asked of a model.
6. **What stays refused says why.** Every edit is a tracked change. What core cannot record as
   one that Word reads back (23.2 decides which table commands) is refused with a message the
   tool passes on, naming what the model can do instead.

## Measured (23.1, before and after the move)

The tools a client lists, `@folijs/mcp` with this change and without it: the same bytes
(names, descriptions, schemas, instructions compared as JSON).

| Server        | Tools | Description characters | With schemas | Instructions |
| ------------- | ----: | ---------------------: | -----------: | -----------: |
| Default       |    14 |                  2,978 |        8,273 |        1,522 |
| With `--code` |    15 |                  5,658 |       11,236 |        1,522 |

Each later task records its tools' cost here or in the roadmap; the aim is to stay under 20
tools and about 15,000 characters with schemas, `run` included.

| After task                | Tools | Description characters | With schemas | With `--code` (tools, with schemas) |
| ------------------------- | ----: | ---------------------: | -----------: | ----------------------------------: |
| 23.3 (`edit_table`)       |    15 |                  3,738 |       10,942 |                          16, 14,428 |
| 23.4 (`format_text`)      |    16 |                  4,262 |       12,646 |                          17, 16,262 |
| 23.5 (`format_paragraph`) |    17 |                  4,777 |       14,036 |                          18, 17,702 |
| 23.6 (`insert`)           |    18 |                  5,275 |       15,709 |                          19, 19,579 |
| 23.10 (the phase's end)   |    18 |                      — |       16,960 |                          19, 21,258 |
| 43.3 (`page_setup`)       |    19 |                  5,774 |       19,914 |                          20, 24,395 |
| 43.5 (`edit_table`)       |    19 |                  6,322 |       22,904 |                          20, 27,876 |
| 43.4 (`insert` kinds)     |    19 |                  6,503 |       22,336 |                          20, 26,646 |
| 43.4 with 43.5 merged     |    19 |                  6,384 |       22,494 |                          20, 27,287 |
| 43.7 (`object`)           |    20 |                  5,917 |       23,832 |                          21, 28,604 |
| 43.4 with 43.5, 43.7      |    20 |                  5,979 |       24,431 |                          21, 29,158 |
| 43.6 (after 43.4, 43.7)   |    20 |                  5,850 |       25,844 |                          21, 30,786 |
| 43.8 (after 43.4–43.7)    |    22 |                  6,260 |       27,540 |                          23, 32,613 |
| 43.9 (the phase's end)    |    22 |                  5,725 |       24,260 |                          23, 28,291 |

43.9 trims what the reviewers of 43.3 to 43.8 listed, measured as each row above (each tool's
name, description and schema as JSON, as the server lists them): 3,280 characters with schemas,
4,322 with `--code`. The server's `document` argument is described once in the instructions
(`Its id (d1).` on each of the 20 tools over an open document); `run`'s summary of `doc` folds a tool's methods onto
one line (the 16 table methods onto one, comments', insertions', styles', review's) and its
`Block` line and example are shorter (5,073 to 4,031); `format_paragraph`'s `tabs`, `borders` and
`lineSpacing` are objects said in words and checked by the session, whose refusals give their
fields (3,359 to 2,406), as `edit_table`'s `properties`, whose refusal now lists the properties
(2,886 to 2,622, with what a property set to null does); `format_text` and `format_paragraph` no longer repeat in words the fields their
schemas name (2,526 to 2,226); `read`'s `headers`, `update_fields`' `contents` and the shared
block handle (`A block's handle: b7.`) say less, what the instructions say once. Kept: what a
refusal means, tracked and untracked, handles. The server's instructions grow from 1,982 to 2,657
characters, said once: how to move, replace everywhere, compare and save as HTML, Markdown or text,
others' comments with `--review`, and what an untracked answer means with `--untracked`. With
`--untracked` the tools are 25,496 (29,713 with `--code`), with `--review` 25,204 (29,410). Every
tool but `run` is under 3,000 (`page_setup` the largest, 2,774); `object` says how an equation's
text is changed (delete it, insert a new one), as no option does it. Phase 43's aim was about 32,000 with
`--code` (raised from phase 23's 22,000 in 43.3): it ends at 28,291, 291 past the 26,000–28,000 the
reviewers suggested; the aim for later phases is about 28,000 with `--code` (a new tool pays its way in trims),
a tool kept to 3,000.

43.8 (`move_block`, `compare`, `replace_text`'s and `save`'s options) added 412 description
characters and 1,698 with schemas to 43.5's, counted as each tool's name, description and schema
in JSON as the server lists them; after 43.4 to 43.7, `--code` passes the phase's aim of
about 32,000 by 613: 43.9's trim.

Phase 43 passes the phase-23 aim of about 22,000 with `--code` in 43.3 (24,395): giving an agent
every change of the UI (ADR-0024) adds tools and methods, and the aim is raised to about 32,000
with `--code` for the phase, each task's objects described in words rather than in schemas to
hold it; 43.9 weighs what a fresh model uses. 43.5's row counts 43.2's options too (merged before
it, unrecorded); `edit_table` itself went from 2,640 to 2,922 characters with its schema. 43.3's
review set a trim point of about 28,000 with `--code`: `object` (2,699 with its schema) would
have passed it, so 43.7 cut about 1,050 characters from the other tools' words (`replace_text`,
`insert_paragraphs`, `delete_block`, `set_style`, `list_controls`, `fill_control`,
`update_fields`, `open`, `save`, `run` and its method lines): mostly what they return, which
the answers say themselves. Without 43.5 that held it at 27,999; with 43.5 merged it is 28,604,
about 600 past the trim point, which 43.9 weighs with the rest. 43.4 measured from the server's listed tools
(description and schema as JSON, each tool's): main before it was 21,737 and 26,092 with
`--code`; `insert` grows from 1,673 to 2,192 and `fill_control` from 773 to 853, as a session
that refuses untracked edits lists them: `toolsFor` leaves out what only `--untracked` makes
(`ToolDefinition.untrackedParts`: kinds, options, methods) with one line naming the option.
With `--untracked` they are 2,875 and 1,256 (23,436 in all), under the 3,000 a tool is kept to.
An option whose values say it all (an enum of a kind named in the description) goes without a
description. With 43.5 and 43.7 merged: 24,431, and 29,158 with `--code` (25,667 with
`--untracked`), about 1,150 past the trim point, for 43.9 to weigh.

Phase 50 adds `edit_style`, one tool for a style made, changed, renamed or deleted, its formatting
the objects `format_text` and `format_paragraph` already describe, and only where untracked edits
are allowed; elsewhere the words grow by `list_styles`' `details` and `format_text`'s `style`: about
25,700, and 29,900 with `--code`.

Phase 55 adds `set_look`, one tool for the document's theme, its colors and fonts, a style set and the
paragraph spacing (1,128 characters with its schema), changed only where untracked edits are allowed;
without arguments it says the look there is.

Phase 54 gives `replace_text` Word's codes, wildcards, a formatting to find and one to give, as
options of the tool there was: 1,815 characters with its schema (`format` and `give` are described in
words), the list 28,339, and 32,938 with `--code`.

`run`'s summary of `doc` grows with each method (23.3's eight added about 800 characters): the
later tasks keep their method lines short. With `--code` the 15,000 aim was passed in 23.4, and without it in 23.6: it
is raised to about 22,000 for the phase. At its end: 18 tools and 16,960 characters with schemas; 19 and 21,258 with `--code`; 19 and 17,976 with `--review`; 20 and 22,488 with both, the instructions 1,631 (the four areas still to come cost about 1,500 each),
which is still a small part of a model's context; a tool or method that does not earn its
characters is cut in 23.9, when a fresh model has used them.

## Consequences

- `@folijs/agent` gains a public surface (`AGENT_TOOLS`, `agentTools`, `INSTRUCTIONS`,
  `READ_LIMIT`, `invalid`, the `JsonSchema` types, `AgentTool`, `ToolDefinition`,
  `ScriptMethod`, `ToolAnswer`, `ToolHost`, `toolsFor`): changing a description, or what code mode counts of a method,
  is now a change to the agent package, released with it (0.x).
- `agentTools` has no limit on how much a model adds; the app sets its own, as the server does.
- The server and code mode cannot drift from the library: a tool or a method is added once.
- Rejected: a tool per core command (about 40 tools, several times today's context cost);
  generating schemas from TypeScript types (a dependency or a build step, and descriptions are
  written for a model, not derived).
