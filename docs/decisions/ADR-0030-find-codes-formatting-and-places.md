# ADR-0030: Codes, wildcards and formatting in find; one place selected at a time

- **Status:** Proposed, tasks 54.1 to 54.6 (2026-12-30); accepted when merged, by an agent's
  review, as the owner asks for phases.
- **Context:** Find reads the body, headers, notes and text boxes for plain text, a paragraph at a
  time (ADR-0007, 11.11). Word's also finds special characters, wildcards and formatting, and
  replaces paragraph marks. A pattern a person types can take for ever, a paragraph mark replaced
  joins paragraphs that other things hang from, and Word can select every match at once, which Foli's
  selection cannot say.

What Word does here was asked of a hidden Word 16 (about 230 cases). Where Foli differs it is said.

## Decision

1. **A matcher of Foli's own, with counted work.** What is typed is never made a `RegExp`. A plain
   query stays a search for its characters. Anything else is compiled to a short program that a
   backtracking matcher runs, counting its steps, not time, so every machine stops at the same
   place: 20 million steps and 100,000 matches for a search. A `[…]` costs a step for each of its ranges (`a-z`),
   one without any, however many characters it lists. For each `*`, `@` and open repeat it keeps
   where the rest is known to fail, so `*a*a*a*b` over a long text costs its length once and not to
   the fourth power (not with a `\1` in what is looked for, whose answer depends on the way there: the count bounds that). A search
   that stopped says so (`stopped`), the panel does not show its count as the whole count, and
   **Replace All then replaces nothing**: a part replaced without a word would be worse.
2. **Codes** (`^p`, `^t`, `^s`…) are read when `codes` is on; the panel and Word have it always on, the
   API off, so that callers' queries keep their meaning. Wildcards are Word's, without its slips:
   both `,` and `;` part the numbers of `{2,5}` (Word takes the list separator of the computer), `^p`
   may be used in them (Word asks for `^13`), a code that does not exist or a bracket left open is
   an error with its reason (Word finds nothing, or an error for some). Kept: `*` and `@` take as
   little as they can, `@` after a group as much; groups are not nested; wildcards follow case and
   do not change capitals; `[a-z]` has accented letters by their base letter and no capitals.
   `^&` belongs to the replacement and is an error in what is looked for; `^c` (the clipboard) is not
   offered: a page may not read the clipboard without asking. A page or column break is not
   written in a table's cell, a note or a text box: that match is refused.
3. **Paragraph marks.** A pattern that can cross a mark is searched over the paragraphs that follow
   one another in the same container; a table, a cell's end and a story's end are walls. As in Word,
   `^p` finds the last mark of the body, a story or before a table, does not find a cell's end, and
   a section break is `^b`, not `^p`. Replacing:
   - the first marks of the match stay and only the ones too many are removed; marks are added by a
     split. So `^p^p` → `^p` takes out the empty paragraph and leaves the one before it with its
     formatting, and three marks become two, one pass, as in Word;
   - joined paragraphs keep the **first** one's formatting when it has text left, as Delete does in
     Foli (Word's replace keeps the last one's; two rules for one join would surprise more). Text of its
     own: what the replacement writes is not, nor what the match right before wrote. A heading
     found whole with its mark gives the paragraph after it no heading;
   - matches are changed from the first to the last, each join after its texts are gone and before the new
     one is written. Accepting every tracked change then gives the text and the sections the untracked
     replacement gives, and the formatting too (a random test compares them), except in two known cases, where
     a paragraph may keep another one's: a comment, or a bookmark that ends there, in a paragraph whose text and end
     are both taken, and parts that change places over empty paragraphs in a row (`(^p)(*)(^p)` to
     `\3\2x\1`);
   - a mark that cannot go (the last one, before a table, a section's) leaves the match alone, counted
     with its reason. Word reports those as replaced and leaves them;
   - a join over the edge of a content control or of a field's result is refused.
4. **Nothing is lost unsaid.** What the replacement keeps (`^&`, `\1`) stays in place and is not
   written again, so its formatting, notes, comments, pictures and bookmarks stay. Letters added take
   the first character's formatting. A match that holds a picture, a note or another object the
   replacement does not keep is refused (`object`); Word deletes the note. Bookmarks and comment
   anchors inside a match stay. A page or column break is an object too, but one that has nothing in
   it: looked for by its code (`^m`, `^n`, alone, with text or listed in a `[…]`) it is asked for by
   name and goes, as in Word. When a wildcard ran over it (`*`, `?`, `[!a]`) nobody named it, and the page
   that begins there would close up unseen: that match is refused (Word deletes the break).
5. **Formatting** to find or to give is the document's own shape: paragraph properties and marks, as
   a style's. A match is text whose **effective** formatting, from defaults, table style, styles
   and its own, has the values named, in every character; only the values named are compared. With no text to find,
   each stretch of a paragraph with the formatting is a match. With no replacement text but a formatting,
   the text stays and takes it. A paragraph's formatting goes to the whole paragraph, as in Word: to each one
   the match has text or an end in, not to the one that begins after its last end. While
   tracking, a paragraph that is joined takes it on each side of the join, as either may be the one that stays.
6. **One undo, one step for each match.** Replace All stays one transaction over the body and stories,
   but each match is its own step or steps: none runs from the first match to the last, so what someone
   else types between two matches is not written over, and undo takes back one's own. It is
   tracked as the same edits made by hand are, formatting included; a tree where that is not possible is
   refused, not done untracked.
7. **Several places selected at once: refused.** Word's "Find In" selects every match. In Foli a
   selection is one range:
   - commands, plugins and apps read `selection.from` and `selection.to` (185 places in 33 files of
     the repository alone, and every app's own commands). With several ranges each of them would act
     from the first place to the last, over what is between. Rectangles of table cells already have
     several ranges, and each command had to learn them;
   - the browser has one range too (only Firefox takes more), and typing with an input method, the
     system's copy and what a screen reader says come from it: the other places would be painted, not
     selected;
   - typing over several places, a paste into them and their tracking have no answer that is not a Replace All;
   - other people's cursors are one range in the presence that released clients read.

   So the formatting goes to every match without selecting them: **Replace All with a formatting**, one step
   over all of them, is what "select all of them, press Bold" gives. Select ▸ "Text with similar
   formatting" ("Find text with similar formatting" in Foli) fills the find panel with the formatting at
   the caret, marks every match and counts them; "Find objects" finds pictures, shapes, charts and text boxes one after another, each selected as by a
   click. If a need is left (copying many places at once), it takes a new selection class with
   its own typing and copying, not more ranges in the one there is.
8. **Similar formatting** compares the paragraph's style and what the text looks like: font, size,
   bold, italic, underline (its color too, when it has one), strikes, capitals, color, highlight, shading, raised or lowered, character
   spacing. Not its language or spelling marks, nor the paragraph's own indents and spaces. In a table it
   is what the cell shows, its style's bold header row included. The formatting is the command's, not the
   person's: the next search asked for in the panel's own way (Ctrl+F, Ctrl+H, Find objects) drops it, and keeps what was set by hand.

9. **Where to look.** Everything, or one of: main text, headers and footers, notes, text boxes, the
   selection. "Selection" is what is selected when it is chosen: that range is mapped through every
   change after it, and forgotten when the panel closes. Comments are searched only with the whole
   document and no formatting, as they have neither codes' paragraphs nor a style to compare. The panel
   keeps its query and options and never positions to act on: each press looks again in the
   document as it is then.

## Consequences

- One step for each match makes a long transaction: a `Transform` keeps one document in 64 after its
  first 256 steps and makes the others again when asked (`docBefore`), a fragment starts looking for a
  position near the last one, and a step checks only the blocks it changed. 5,000 matches tracked
  over 15,000 paragraphs ran out of memory before that ([benchmarks](../benchmarks.md)).
- What has no text on the page (a paragraph's end) has no mark there: `^p` is counted, gone to and
  selected, not painted.
- No new key in a step, no new schema version: what a replacement writes is what typing, Delete,
  Enter and the format commands write. Released clients take it.
- `ReplaceRefusal` has two more reasons (`object`, `mark`): an app that lists them all adds two texts.
- The last mark in a run of empties stays when it is the document's: one empty paragraph more or less is
  reported, not hidden.
- Not offered: Word's "Sounds like" and "Find all word forms" (they need a language's dictionary),
  and the rest of Word's match options for East Asian text.
