# ADR-0032: Review and protection

- **Status:** Accepted when merged, tasks 56.1 to 56.7 (2027-01-01), by an agent's review, as the owner asks
  for phases.
- **Context:** A Word document can say what its readers may do to it (`w:documentProtection`): read, comment,
  change with tracking on, or fill in its form. Foli kept it in the file and did not follow it. Word's
  reviewing tools also lacked what a long review needs: changes filtered and in balloons, all of them in one
  list, Compare's options, Combine, and Check Accessibility.

## What Word does

Word 16, hidden, through its object model and the files it saves.

| Question               | Word                                                                                                                                                                                |
| ---------------------- | ----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| Read only              | Nothing changes, comments included                                                                                                                                                  |
| Comments               | Only comments                                                                                                                                                                       |
| Tracked changes        | Every edit, also those it cannot track (a page color). Accepting, rejecting and turning tracking off are refused. Starting it writes `w:trackRevisions` too, which stays afterwards |
| Filling in forms       | Typing in content controls and legacy fields only; a control is not deleted; a repeating section takes new items; headers are closed; sections with `w:formProt w:val="0"` are open |
| Undo                   | Starting and stopping are not undone, and starting empties the undo list                                                                                                            |
| The password           | SHA-512 of a 32-bit key made from it, a 16-byte salt, 100,000 rounds. It accepts Foli's hashes in SHA-512, SHA-384, SHA-256, SHA-1 and MD5                                          |
| A wrong one            | "The password is incorrect."                                                                                                                                                        |
| Compare, an option off | That part is the revised document's, unmarked                                                                                                                                       |
| Combine                | Both people's changes, under their names and dates; text both deleted is deleted once; one of two formattings, by the person's choice                                               |

## Decision

1. **Protection is enforced in core, in one place:** a transaction filter in the body's editor and in every
   header's, footer's, note's and text box's. Typing, an input method, paste, drop, drag, find and replace,
   fields, drawing handles, a command of an app or an agent: each is a transaction, and is made whole or not at
   all. The toolbar, menus and panes read the same state to turn off what it refuses and to say why, but do not
   decide. What passes the filter: changes received from others, undo and redo (the list starts empty when
   protection does, so it holds only what was allowed), starting or stopping protection, and the notes and text
   boxes that go with a reference an allowed edit took away. "Tracked changes" tracks every edit, one kept out of
   the undo list too. It knows accepting and rejecting by Foli's commands for them: an app's own steps that take a
   change's mark away pass, as the marks say nothing of who may (the other three kinds refuse them).
2. **The stricter of the app's mode and the document's protection holds.** An app that makes an editor
   `readOnly` or `commentOnly` keeps that whatever the document allows.
3. **An app sees it.** Opening a document changes nothing in it. Edits of a protected document are refused
   from this release on, where earlier ones made them. So that no app loses edits without knowing:
   - `editor.run` and `editor.commands` return `false` for what was refused.
   - `onRefusedEdit(editor, listener)` tells of each refusal, and `documentProtection(state)` and
     `protectionOf(document)` say what there is.
   - `createEditor({ protection: "ignore" })` (`FoliEditor`'s `protection` prop too) edits as before, for an
     app that fills or rewrites protected documents itself. The protection stays in the document.
   - `editor.can()` is a dry run that does not ask protection, except for accepting, rejecting and turning
     tracking off. `protectionAllowsInput(state)` says whether the selection takes input.
   - `setDocument` is the app's, not an edit: protection does not refuse it.
4. **It is kept as an entry of `controls`**, `"foli:protection"`, of kind `other`, holding the element as Word
   writes it. No text names it. This needs no new schema version. Releases before this one refuse a setting
   they do not know, and would leave a shared session; they take, keep and ignore an unknown control entry.
   Tried with the published 1.12.0. Two limits follow: a client of an earlier release still edits a document
   that is protected, and a `.docx` it exports itself has no protection.
5. **Starting and stopping are not undone**, as in Word. Two people who start at once get one result, the same
   for all. An edit made before the protection arrived is kept whole.
6. **The password is hashed as Word hashes it and then forgotten.** The document, the state, the undo list, what
   is sent and the errors hold the hash, the salt and the count. Hashing runs in slices of 12 ms. A file may ask
   for at most 10,000,000 rounds, the format's limit; with more, or with a hash Foli does not have (MD2, MD4,
   RIPEMD-128, RIPEMD-160, WHIRLPOOL), only Word stops the protection, and Foli says so.
7. **It is a guard against slips, not security**, and the pane says so. The document is not encrypted, the key has
   32 bits, and who has the file can take the element out. A server that must hold a rule checks what it receives.
8. **Show Markup is a way of looking**, kept in the view's state: not in the document, the undo list, what is sent
   or what is exported. A hidden change still counts: it is in the Reviewing Pane, Next goes to it, and Accept All
   accepts it. Accept All Changes Shown is a command of its own. A hidden insertion or deletion is drawn as
   accepted, so Next passes only a deletion that nobody sees.
9. **Balloons stand beside the page** and move no page break. The default is changes in the line; Word's is
   formatting in balloons. Print, PDF and the print preview show changes in the line: the editor's own pages
   are drawn so while the browser prints them.
10. **Compare reads headers, footers, notes, text boxes and comments too.** Accepting all gives the revised
    document and rejecting all the original, in the limits that [limitations.md](../limitations.md) lists. Word's
    "Moves" is not offered: a move is a deletion and an insertion.
11. **Combine** adds the second document's changes to the first. What differs without being tracked shows as the
    user's own change; where the two do not say it all, [limitations.md](../limitations.md) lists it. Of two
    formatting changes of one text, one stays, by `formattingFrom`. The pane's Compare and Combine put their result in
    the open document's place only if that is still as it was when they started.
12. **Check Accessibility is a pure function of the state** (`checkAccessibility`). The pane runs it when it opens
    and a second after the last change. `fixAccessibility` finds the issue again before it fixes it, in one undo step.

## Not followed, and kept in the file

Editable ranges (`w:permStart`, `w:permEnd`), legacy form fields (`w:ffData`), formatting limited to some styles
(`w:formatting`), and open sections' headers. Foli takes less input there than
Word, with one exception: it does not limit formatting, so it lets through formatting that Word would refuse.

## Consequences

- Foli is stricter than Word in three places: a form takes no new comments, controls Foli does not model stay
  closed, and the properties of a protected document are not edited.
- A commenter's or a form filler's editor of an earlier release is not stopped: an app updates all clients of a
  session together where the protection matters.
- No new dependency. Core carries its own hashing, as the browser's has no MD5, takes seconds for 100,000 calls and
  is missing on a page without https.
