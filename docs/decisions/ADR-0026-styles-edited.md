# ADR-0026: Styles made, changed and deleted (schema 19)

- **Status:** Accepted when merged, tasks 50.1 and 50.2 (2026-12-27), by an agent's review, as the
  owner asks for phases (task by task, merged after review).
- **Context:** Word documents live by their styles; Foli could only apply them. A style is one entry
  of the document's envelope, changed by an `EnvelopeStep` ([ADR-0012](ADR-0012-collaboration.md)),
  so undo and shared editing already carried one. Four things did not hold once people edit them:
  color changed by one and size by another in one style kept only the last list of formatting; undo
  did nothing after someone else touched the style; two people could base two styles on each other,
  which no editor could open again; a style deleted by one and changed by another came back or not
  depending on who was first.

## What Word does

Word 16.0.20625, hidden, over its object model, on documents made for it (Phase 50.1). What only its
dialogs show was not seen: see the end.

| Question                                  | Word                                                                                                                                                                                  |
| ----------------------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| New paragraph style from the selection    | Based on the paragraph's style, followed by itself, with the selection's direct formatting; the paragraph stays in its old style (through the object model)                           |
| Kinds                                     | Paragraph and character linked (`New1`, `New1 Char`), paragraph alone, character                                                                                                      |
| Linked pair                               | A change of the paragraph style's text look is written to its character style; on part of a paragraph, the text takes the look                                                        |
| A loop in "based on"                      | Refused: an error on itself, silently through others. A file with one opens, one link replaced by Normal                                                                              |
| Wrong base                                | A character style as a paragraph style's base is an error; Normal can be based on nothing                                                                                             |
| Names                                     | One taken or built in is an error; `Case` and `case` are two; trimmed, 253 characters at most; braces and backslash refused; a comma or semicolon starts an alias                     |
| A built-in renamed                        | Keeps its name, the new one is an alias                                                                                                                                               |
| A style in use deleted                    | Its paragraphs are Normal and keep their direct formatting; the styles based on it move to Normal and keep their look; a next style naming it is Normal; its character style goes too |
| A built-in deleted                        | Refused                                                                                                                                                                               |
| Direct formatting when the style changes  | Wins and stays, also when the style takes the same value and leaves it again                                                                                                          |
| Tracked changes                           | None for a style made, changed or deleted                                                                                                                                             |
| A file's paragraph naming a missing style | Normal; the name is dropped at the next save                                                                                                                                          |
| A priority missing in the file            | 0                                                                                                                                                                                     |

## Decision

1. **No new step.** Each command is one transaction of `EnvelopeStep`s, one per style it touches: one
   undo step, read by the clients of earlier releases in the same session. Only putting a style in the
   gallery or taking it out (decision 6) writes something they do not know.
2. **Two people, one style.** What they change merges property by property: formatting by its kind,
   tab stops by position, numbering levels by level. The same property: the last confirmed, whole: a
   line and its rule, one border, a font, a first line's indent are never a part of each. A style one
   deletes stays deleted, whoever was first, but for one with no text in it that the other puts the
   first text in at that moment: it comes back. A base that would close a loop is not taken, the
   rest of that change is. A name two people give at once: the later one's gets a number.
   Undo takes back what the person gave the style where it still is so, and leaves what others changed.
   It tells by the value: what someone else then set to the same value is taken back too.
3. **No loop anywhere.** `styleProblem` says why before; the commands do nothing; a transaction that
   would leave one is refused, by the authority too (`invalid`). A `.docx` that has one opens with one
   link dropped, and the import's report says so.
4. **Deleting does not rewrite the text.** Its paragraphs go on naming the style; Foli and Word both
   show such text in the default style. It is one small step whatever the document's size, nothing in
   it meets what others type, and undo brings every look back everywhere. In return no style made,
   pasted or added later, Word's own included, takes an id that text still names, other than by that
   undo; and one made here never has the id of one of Word's own.
5. **Word's own styles are changed, never renamed or deleted**, told by their name, as Word does. One
   the document lacks is added when it is first applied or changed. A built-in's new name is refused,
   not made an alias.
6. **Schema 19: `quick`**, whether the Styles gallery shows a style, only where someone said other than
   what is so without it: the file's `w:qFormat`; for a style no file gave, what Word says of its own,
   and yes for any other (the character half of a linked style aside). A style made and used in the
   gallery needs no `quick`, so the document keeps its earlier version, and earlier releases go on
   reading it, alone and in a session. Export writes `w:qFormat` for those, `w:customStyle` on a
   style that is not Word's and Word's priority (`w:uiPriority`) on its own.
7. **A style's formatting is set with the text's own commands**, on a small editor holding one
   paragraph in an empty style on the chosen base (`styleDraft`, internal): the Modify Style dialog
   opens the Font, Paragraph, Tabs, Borders and Language dialogs on it, the agent runs `format_text`
   and `format_paragraph` on it, and what they leave as the paragraph's own is the style's.
8. **Drawn again: what uses the style** (`restyled`, view): paragraphs of it and of the styles based on
   it, text in it, and any block drawn from more than its own text. Every block when that cannot be
   told: the defaults, the theme, a list, a table style, or which style is the default changed.
   (A list: since [ADR-0027](ADR-0027-lists-edited.md), only what shows the level that changed.)
9. **Update to match the selection** takes how the selected text looks, from its style and its own
   formatting together. Where the selected paragraphs or texts differ, whatever styles they are in,
   the style keeps what it says. Compared is what shows, over the document's defaults: one paragraph
   that says left and one that says nothing are both left. Its outline level stays, unless the paragraphs have one of their own,
   and its numbering always.
10. **The agent** changes styles only in a session with untracked edits
    ([ADR-0024](ADR-0024-untracked-agent-edits.md)): Word's review does not show it.

## Alternatives

- **Rewriting the paragraphs of a deleted style**, as Word does in memory: thousands of steps in a long
  document, each to merge with what others type, and undo that cannot find them after.
- **A step of its own for styles**: earlier clients of a session could not read it.
- **All of the kept XML of a style in the schema** (priority, hidden, locked, automatic update): nothing
  edits them; they stay in `ext`, read where a list of styles needs them.

## Consequences

- A person's paragraphs in a deleted style show as Normal and get its name nowhere; saved by Word,
  they are Normal.
- A style based on one that someone deletes at the same moment loses what it took from it.
- **Only a visible Word can confirm**, and none was opened: which kind its New Style dialog offers first
  and whether "add to the gallery" is on (Foli: linked, on); whether its list of bases leaves out those
  that would loop (Foli: it does); what Update to Match Selection takes from mixed text (Foli: what all
  of the selection looks like, decision 9); the order and menus of its Styles pane; whether it asks before deleting (Foli
  does not: one undo gives it back).
