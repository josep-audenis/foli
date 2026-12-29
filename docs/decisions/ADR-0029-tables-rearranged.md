# ADR-0029: Steps that know what they move, and Word's formulas

- **Status:** Proposed, tasks 53.1 to 53.7 and 53.9 (2026-12-29); accepted when merged, by an agent's
  review, as the owner asks for phases.
- **Context:** The rest of Word's Table Layout puts what is there somewhere else: rows sorted, text
  made a table and a table text, a table or a cell split, cells shifted, a table moved. Foli's table
  commands replaced the whole table. With two people in one document that loses what the other one
  types in it meanwhile: their letters are in a range that my step deletes. A formula has a second
  question: whose arithmetic, whose decimal separator, and when.

## Decision

1. **One step for one change, and it knows what it only moves.** `rearrange(doc, from, to, content)`
   compares what a range holds with what it is to hold, and finds the blocks and the parts of text
   that are in both. The step is a `ReplaceStep` with that knowledge beside it:
   - a position in moved text goes with the text, so carets, comments, bookmarks and what is typed
     follow a cell to its new place;
   - mapped over what someone else typed in moved text, the step moves the text as it is then;
   - mapped over a change of anything it does not move (a row put in or taken out, a cell merged),
     it does not apply, whole. The same for its undo. Never half of each.
     Every table command that is not row insertion or deletion is this one step now: sort, both
     conversions, Split Table, Split Cells, Insert and Delete Cells, a line drawn or rubbed out, and
     those that were there (merge, split, columns, AutoFit). Moving blocks
     (`moveBlocks`) untracked is one too, so a table dragged by its handle keeps what is typed in it.
2. **On the wire it is an ordinary replace.** No new step type, key or schema version: released
   clients and authorities take it as they take any replace. A client of this release that reads one
   works the moves out again from the two contents, which it has. A client of an earlier release does
   not: what its user has typed and not yet sent inside the range is lost when such a step arrives, as
   with every table command until now. The other way round nothing is lost: the sender has this release.
   A client of this release can only find a move that is really there, so a hostile step can do no more
   than a replace can.
3. **What cannot be merged.** Blank cells are alike: they are told apart by the texts around them, and
   a word typed in one of two that have the same neighbours can come out in the other. A deletion or
   a format over several cells or rows that a step moves apart is left out. A step from
   someone else over more than two million positions is not compared, and a block moved past more than
   400,000 is deleted and inserted, as before. The collaboration guide says it to apps.
4. **The order is decided once, by who sorts.** The texts are read in the document's language there and
   the rows go out in their order. Nobody else sorts, so another language, browser or version of its
   collation tables changes nothing. Ties keep the order they had.
5. **While tracking, none of them.** Word records some of these (a sort as the rows deleted and
   inserted again, cells as `w:cellIns` and `w:cellDel`) and makes others without a word (Split Cells).
   Foli's rule for columns and merges holds: the commands are off and their dialogs say why. A formula,
   a table moved and rows inserted or deleted are recorded as before.
6. **Formulas are read by a parser of Foli's own**, as data, with limits: 4000 characters, 64 levels,
   two million cells for one update. No `eval`, no `Function`. What a formula comes to, how a cell's
   text is read as a number and how the result is written (decimals, brackets, currency) were taken
   from some 250 cases given to Word 16; the tests hold most of them.
   - A formula that reads others has those worked out first; one that reads itself, or a circle, has
     no result.
   - **What is not followed keeps its result**, and the update's report says which and why. Word writes
     `!Syntax Error` into the document there; a figure somebody had is worth more. The dialog says what
     is wrong before anything is inserted.
   - **Separators are the text's language's.** Word takes the computer's, and ignores the ones that a
     file names. In a shared document that would give a total that depends on who updates it. So a
     document in English opened in a Word whose Windows writes decimals with a comma gives another
     total there: that is Word's, and the same as for a document made in Word.
   - Results change when fields are updated (F9, print, export with updates), as in Word, not as one
     types.
7. **Gridlines, the "+", the handle and the pencil are the view's.** Gridlines are backgrounds in
   screen media, so no text moves and no print has them; whether they show is kept in the editor, not in
   the document or the undo list. The rest is drawn beside the page's own nodes, for a mouse, while a table
   is under it: then, and only then, the view listens to the page's pointer. Everything the pointer does
   has a command: rows and columns inserted, Move table up and down (Alt+Shift+Up and Down with the table
   selected), Split Cells, Merge Cells.
8. **Rows of different lengths are Word's**: Insert and Delete Cells leave a row that ends early, written
   as `w:gridAfter`. No empty cells are made up to fill it.

## Alternatives

- **A step type of its own** (`rearrange` in JSON): says the moves in the message, and stops every
  released client in a shared session at the first sort. The moves can be found again from what a
  replace says.
- **A move step for each row** (`ReplaceAroundStep`s): each is mapped alone, so a sort meets another
  person's deletion half done, which is what the reviews of the last phases kept finding.
- **Sorting again on each client**: the same order only if every browser has the same collation data.
- **Word's error texts in the document**: what Word does, and what nobody wants to keep.
- **Recording these commands as tracked**: needs `w:cellIns`, `w:cellDel` and `w:tblGridChange` in the
  model, in review and in both directions of docx. A phase of its own, if asked for.

## Consequences

- `ReplaceStep`s made by table commands map differently: a position in a cell that moved is no longer
  "deleted". Code that treated any position in a rebuilt table as lost gets a better answer.
- A step holds the content it replaces until it is garbage: for a table of 2000 cells, about what the
  undo history already kept.
- Floating tables (Positioning in Table Properties) are not here: the view draws them in the text's
  flow, so a dialog alone would set what nobody sees. They are Phase 64. Cell spacing and default
  margins, named with them in 53.8, have been in Table Layout ▸ Cell Margins since 36.5.
