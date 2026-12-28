# ADR-0027: Lists made and changed

- **Status:** Proposed, tasks 51.1 to 51.6 (2026-12-28); accepted when merged, by an agent's
  review, as the owner asks for phases.
- **Context:** Foli read, numbered and drew Word's lists, all nine levels, and made one kind of
  bulleted and one of numbered list. A list in a `.docx` is three things: a definition of nine levels
  (`w:abstractNum`), a list that uses it (`w:num`, with starts of its own), and the paragraphs or
  styles that name the list and a level. Which of the three a command changes decides what else in
  the document changes with it, what two people can do at once, and what a review shows.

## What Word does

Word 16.0.20625, hidden, over its object model, on documents made for it. What only its menus and
dialogs show was not seen: see the end.

| Question                                         | Word                                                                                                               |
| ------------------------------------------------ | ------------------------------------------------------------------------------------------------------------------ |
| Numbers of 404 paragraphs over levels and starts | As Foli's, but for 7 with ordinals or number words, which Word writes in its own language (here Spanish)           |
| A level skipped on the way down                  | Counts as there: 1.1.1 first, then 1.2. Foli showed another number, and shows Word's since this phase              |
| A list with starts of its own, at several levels | They count where the list is first used at a level that has one, and are all used up there                         |
| 900 paragraphs of 150 lists made at random       | Every number as Foli's, skipped levels and several starts included                                                 |
| Restart at an item whose list has other starts   | A new list with the restart alone: the starts of the levels under it are gone                                      |
| A level linked to another style, or to none      | The style it had numbers nothing any more, in the body and in headers; its paragraphs keep the style               |
| A paragraph put in a list                        | The style List Paragraph, when it was Normal                                                                       |
| A heading list on a plain paragraph              | It becomes Heading 1; the other paragraphs stay as they are                                                        |
| A new style from a list item                     | Takes the list, and its level names the style (`w:pStyle`)                                                         |
| A level's font changed while tracking            | No revision                                                                                                        |
| Its multilevel gallery                           | `1) a) i)`, `1. 1.1. 1.1.1.`, bullets, and four on Heading 1 to 9: Article I, `1 1.1 1.1.1`, `I. A. 1.`, Chapter 1 |

## Decision

1. **No new step, key or schema version.** Each command is one transaction of steps that earlier
   releases read (`EnvelopeStep` and the paragraphs' attributes), so none is disconnected from a
   shared session, and one undo takes it back.
2. **The caret changes the list, a selection makes one.** With the caret in one item, another number
   or bullet of the same kind is that level's, for the whole list. With several paragraphs selected
   they are a new list of that look, and what is around them stays. Another kind (a bullet for a
   number) is the selected paragraphs' only.
3. **Only that list changes.** Files share definitions between lists. A definition only this list
   uses, or that styles number their paragraphs in, is changed in place. Another gets a definition of
   its own, to which the lists whose numbers go on from one another all move. Bullets, which share
   one list across a document, are changed as far as they follow one another.
4. **A restart is a list of the same definition with a start of its own** (`w:startOverride`), for
   the paragraph and those after it in the list; at a level under others, up to the next paragraph
   above it. The starts the old list had at other levels are not taken along, as in Word. Continue takes the paragraphs to the nearest list before that numbers the level alike.
5. **A command writes a level's link on both sides**: the level's `w:pStyle` and the style's
   numbering, and takes the style from the level that had it. The style a level no longer names
   numbers nothing, wherever its paragraphs are, as in Word; a paragraph with numbering of its own
   keeps it. The definition may be reached through a list style (`w:numStyleLink`): it is changed
   there. Other styles that number their paragraphs in the list, though no level names them, stay as
   they are: a file may have several on one level, and Word itself makes one so (a second style
   made from an item of the same level). A deleted style's level names none. A new style made from a
   numbered item takes the list and the link; one from a bullet, the list only. The menus give a list
   of other levels without taking the headings' from the one before: they make another list. Two
   people who link one style to two levels at the same moment leave both levels naming it: the
   style's own numbering, which is one of the two, says where its paragraphs are, and the next change
   of either level's link puts it right.
   **Modify Style has no Numbering part**: the multilevel dialog's "Link level to style" is the one
   place, so the two cannot be told different things.
6. **Two people, one level.** Its number is one side's whole: format, text, font and what follows it,
   else a bullet would be one person's character in the other's font. Its position, start, restart
   and style merge one by one. Two new lists made at once are two. **That holds in one definition.**
   A list that shares its definition with another gets one of its own when it is changed (3): two
   people doing that at the same moment make two, the list keeps the later one's, and the other's
   change is lost whole, whatever it was of. Any two lists made with the button share one. It is the
   same for everyone, and the lost change is made again by hand; after the first change the list has
   its own definition, and changes merge. Merging definitions made at once is not built.
7. **A dialog acts on what it was opened on**, whatever others do meanwhile, and writes only what was
   changed in it. One rule for the five: each keeps the list at opening, none included. When the
   selection is in another one on OK (or, for a dialog about the paragraph itself, at another level
   or kind), it says so and does nothing. It closes when the text being edited becomes another one,
   a header opened or left.
8. **The numbers can be selected** (a press on one): a state of the editor, not of the document. Text
   formatting then goes to the level (`w:lvl`'s `w:rPr`); a change of case is refused, as it would be
   the text's. Someone else's change leaves them selected; one's own edit, a move of the caret or
   Escape does not. It is announced to screen readers. A drag that starts on a number selects text.
9. **What is tracked** is what Word tracks: the numbering of paragraphs. A definition, a style's
   numbering, and where a whole list starts are not, in Word either.
10. **The agent** makes lists of any look, multilevel ones, restarts and continues them with
    `format_paragraph`, a number given as its first one looks (`"(a)"`, `"1.1"`). It is refused where
    a list or style that is there would change, but in a session with untracked edits
    ([ADR-0024](ADR-0024-untracked-agent-edits.md)).
11. **Drawn again: the paragraphs whose level looks otherwise**, and those whose number is another.
    Before, any change of a list drew every block. This replaces "a list" in the last sentence of
    decision 8 of [ADR-0026](ADR-0026-styles-edited.md).

## Alternatives

- **A numbering field in Modify Style**: a second way to say what the level says, and two truths to
  keep the same while two people edit.
- **Always changing the shared definition**, less to write: a person who changes one list would find
  others changed, pages away.
- **A list made by copying the definition at each restart**: every restart then looks alike only until
  one of them is changed.
- **Tracking a definition's change as a revision of each paragraph**: no `.docx` can say it, and Word
  would show none of it.

## Consequences

- In a document where headings are one list, a change at one heading is one of all headings.
- Several paragraphs selected in several lists: a tile of a menu is for all of them, a dialog for the
  list of the first.
- A list changed under an editor of an earlier release is drawn there as the file says it: it knows
  every key, though not the menus.
- Numbers set to the right or center of their place are now drawn so; before, all were drawn left.
- **Only a visible Word can confirm**, and none was opened: how far its Bullets menu changes the list
  around the caret, what its "Continue Numbering" picks when several lists come before, and that a
  press on a number selects it at that level only.
