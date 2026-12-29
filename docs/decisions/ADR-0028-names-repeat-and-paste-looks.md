# ADR-0028: Names for changes, Repeat, and how a paste looks

- **Status:** Proposed, tasks 52.1 to 52.6 (2026-12-29); accepted when merged, by an agent's
  review, as the owner asks for phases.
- **Context:** Word's arrow at Undo lists what each step did, F4 makes the last one again, the button
  after a paste gives it another look, and Alt+Q finds a command by its name. Foli's history kept
  steps without a word about them; a paste had one look; the toolbar's items were known only to the
  toolbar that drew them. All four have to hold with two people in one document, where undo takes back
  one's own changes only, and in documents that earlier releases also have open.

## Decision

1. **A name stays in the editor that made the change.** `changeName` is transaction metadata, like
   `closeHistory`: history keeps it beside its steps, and nothing of it is in what others receive.
   No new step, key or schema version. The names are English, as the toolbar's labels; a UI
   translates them with the same messages. A change without one is named after what its steps do
   (Typing, Delete, Formatting, Change…), so an app's own commands are in the list too.
2. **What ran gives the name, once, outside the command.** `named(name, command)` and the toolbar's
   items name whatever they run, so the commands themselves stay as they were. The change being made
   is kept in one variable for as long as the command runs, which is synchronous: a header's change
   reaches the document's history through two dispatches, and both are that change.
3. **Undo back to a step is one transaction** (`undoTo(id)`), of the same steps that many undos would
   make, and redo gives them back one by one. Steps have an id for as long as the document is open: a
   list open while others change the document, or while one's own steps come and go, still means the
   step that was read. `undoSteps` lists this editor's own history, which never had others' changes.
4. **Repeat runs the command again, not the steps.** Steps belong to their place. A command asks the
   state what applies, as its button does, so read-only and comment-only modes, locked controls and
   tracking need no second rule, and one that cannot run does nothing and leaves no undo step. A
   toggle repeated turns on what was turned on, never back: the toolbar runs every item that shows as
   pressed, and every entry that shows as checked, in one function that remembers how the first run
   left it, and a test repeats each of the ribbon's. Typing is typed again, over the selection as it
   was the first time. What is of one place (a paste, a drag, a picture's size, an answer to a
   comment, a cross-reference to a heading, known by its position) and AutoFormat are not repeated.
5. **Another look for a paste is that paste undone and made again**, at the place where it was, with
   what the clipboard held then. Pasting is the only code that knows how to fit content to the
   document (its styles, lists, notes, images: #474, #476, #477), and it runs whole each time, so a
   switched paste is one that was pasted so. It is one undo step, before and after.
   - The offer lasts until its user changes anything else, undo included, or somebody changes the
     pasted text, or a comment, note, text box, style or list that came with it: pasting again would
     take their work away. What others write elsewhere stays, and the offer with it; so does what
     they write right beside it, unless the paste took the place of selected text: undoing it would
     put that text back, and nothing says on which side of theirs. In a header, footer or note, any
     change made there by somebody else ends it, as its editor is not told where the change was.
   - It is checked once more when it is switched. If undo does not give back the very text that was
     selected, the paste stays as it was and the offer ends: a look less, never a word of theirs.
   - Four looks: as copied (`"source"`), this document's styles (`"styles"`), as the text around it
     with its bold, italic and underlined words (`"merge"`), text only (`"text"`). `"styles"` is what
     Foli did before and stays the default; the app is told of another choice, and keeps it.
   - `"source"` writes direct formatting where this document's styles and defaults show the content
     otherwise than its own did. It does not bring a second style of the same name.
6. **AutoFormat's last change is taken back on its own** (`undoAutoFormat`), with what was typed since
   left as it is: a change with an undo step of its own, not an undo. Each rule can be stopped; the
   app is told which are off.
7. **The search has no list of its own.** It asks the toolbar on the page, when it opens, for its
   items and their menus' entries, and presses them as a click or a KeyTip does. So an app's items are
   in it, by the names shown, and an entry is on when its button is. The toolbar keeps nothing for it
   until then. What two of Foli's menus have is there once; an app's items are all there, whatever
   their keys. A keyboard key is shown only for Foli's own items, by the command it belongs to and not
   by its name. The toolbars that come beside a selection are not asked. The words typed can also be looked for in the document: the last answer.
8. **Keys**: Ctrl+Y repeats when there is nothing to redo, for everybody (it did nothing then). F4 and
   Ctrl+Alt+V are browsers' or keyboards' in places, so they come with `wordKeymap()`. Alt+Q is the
   title bar's, only with the focus in its page and not on Apple's keyboards, where Option+Q types a
   letter. Alt+Shift+F10 opens the button beside a change, and nothing when there is none.

## Alternatives

- **A name as an attribute of steps**: others would receive it, and an earlier release refuse it.
- **Repeat by moving the last steps to the selection**: a step that sets a style on three paragraphs
  says nothing about what to do with one, and would pass the checks a command makes.
- **Changing the pasted content's marks in place** to switch it: every rule for fitting a paste would
  need a second one that takes it back, for two people's documents at once.
- **A paste's look as one transaction that replaces it**: lighter for others to receive, but undo
  would then give back the first look, a second step where Word has one.

## Consequences

- Others receive a switched paste as an undo and a paste. Their carets inside it go to its edge.
- A list of undo steps is as long as the history (100 steps), and starts empty when a document opens.
- A pasted table style of a name the document has shows as the document's in `"source"` too.
- An image a page shows only by its address is asked for once, whatever looks are tried.
- **Not compared with a visible Word**, none was opened: the exact names in its list, which of its
  four looks it offers for which clipboard, and what it repeats after a dialog.
