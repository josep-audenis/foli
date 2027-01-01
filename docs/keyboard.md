# Keyboard

Every key the editor handles, the command behind it, and whether an app's keymap can take it
(ADR-0008, task 12.5). Keys typed into the browser's own editing (letters, the arrows the view
leaves alone, the clipboard keys) are the browser's and are not listed.

## Key names

A keymap (`PluginSpec.keymap`, `editor.handleKey`) names a key as `keyName(event)` does
(`@folijs/view`): modifiers in the order `Mod-Ctrl-Meta-Alt-Shift-`, then the key; a single
character lower-cased (`Mod-b`, `Mod-Shift-z`), other keys by `KeyboardEvent.key` (`Enter`,
`ArrowDown`, `F9`). With Mod or Alt, when the character is not a–z or 0–9, the key is named by
its physical key instead: `Mod-Shift-7` whatever Ctrl+Shift+7 types on the layout, `Mod-b` for
Ctrl+B on a Cyrillic layout, `Alt-Shift-n` for Option+Shift+N on macOS (which types a character).
A layout's own letters keep their name (Ctrl+A on AZERTY is `Mod-a`). On Windows and Linux, AltGr
(Ctrl+Alt on Windows) typing a character is named by that character (`Mod-Alt-[` for AltGr+F on a
Hungarian layout), so it types. With Mod, the =, period and comma keys are named by their place
as a US keyboard types them, whatever the layout types there: `Mod-=`, `Mod-Shift-+`, `Mod-.`,
`Mod-Shift->`, `Mod-,`, `Mod-Shift-<` (Word's keys for subscript, superscript, grow and shrink).

Option on macOS and AltGr (Ctrl+Alt) on Windows type characters on many layouts (`@`, `[`, `€`,
accented letters): an app should not bind `Alt-` plus a letter or digit, nor `Mod-Alt-` plus one,
or those users cannot type the character. The built-in `Mod-Alt-f`, `Mod-Alt-d`, `Mod-Alt-c`,
`Mod-Alt-r`, `Mod-Alt-t` and `Alt-Shift-n` are Word's; AltGr characters pass them by. Some are
the system's or the browser's first on some machines: Cmd+Option+C (Chrome's Inspect element),
Cmd+Option+R (Safari's reload) and Ctrl+Alt+T (a terminal on GNOME).

| Name          | Windows and Linux         | macOS                                                       |
| ------------- | ------------------------- | ----------------------------------------------------------- |
| `Mod-`        | Ctrl                      | Cmd                                                         |
| `Alt-`        | Alt                       | Option                                                      |
| `Shift-`      | Shift                     | Shift                                                       |
| `Ctrl-`       | (not used: Ctrl is `Mod`) | Ctrl                                                        |
| `Meta-`       | Windows / Super           | (not used: Cmd is `Mod`)                                    |
| `Home`, `End` | Home, End                 | Fn+Left, Fn+Right                                           |
| `F9` …        | F9 …                      | Fn+F9, or F9 when the keyboard sends standard function keys |

## Overriding a key

User plugins (`createEditor({ plugins })`, `FoliEditor`'s `plugins`, an extension's `plugins`)
run before every built-in plugin, and the view runs its own keys where the built-ins start, so a
plugin binding a key's name takes it. A command that returns false passes the key on.

```ts
import { createEditor, Plugin } from "@folijs/core";

const editor = createEditor({
  plugins: [new Plugin({ keymap: { "Mod-f": () => openMySearch(), F9: () => true } })],
});
```

`F9: () => true` swallows the key; returning false leaves it to the built-in. The reserved keys
below are not keymap keys: a binding of them may run but cannot stop what the view does.

## Built-in keys

**Overridable** means a plugin's keymap takes the key first. All of them are.

### Editing (core keymaps)

In order: content controls, tables, lists, then the base keymap (`baseKeymap()`), the first
command that applies wins.

| Windows and Linux          | macOS                    | Name                         | Command                                                                                                                         |
| -------------------------- | ------------------------ | ---------------------------- | ------------------------------------------------------------------------------------------------------------------------------- |
| Backspace, Delete          | Delete, Fn+Delete        | `Backspace`, `Delete`        | in a control: its edge selects its content (controls plugin)                                                                    |
| Enter                      | Return                   | `Enter`                      | in a control: a line break (multi-line text) or nothing (controls plugin)                                                       |
| Space                      | Space                    | `" "`                        | on a check box control: checks or unchecks it (`setControlValue`)                                                               |
| Tab, Shift+Tab             | the same                 | `Tab`, `Shift-Tab`           | in a table: the next or previous cell (`goToCell(1)`, `goToCell(-1)`)                                                           |
| Ctrl+Shift+Enter           | Cmd+Shift+Return         | `Mod-Shift-Enter`            | in a table: `splitTable`, Word's key (outside one Word's column break: not bound)                                               |
| Alt+Shift+Up, Down         | Option+Shift+Up, Down    | `Alt-Shift-ArrowUp`…         | with all of a table selected: `moveTable(-1)`, `moveTable(1)`; else the browser's                                               |
| Enter                      | Return                   | `Enter`                      | in a list: `splitListItem` (an empty item ends the list)                                                                        |
| Backspace                  | Delete                   | `Backspace`                  | at a numbered paragraph's start: `liftListItemAtStart`                                                                          |
| Tab, Shift+Tab             | the same                 | `Tab`, `Shift-Tab`           | in a form protected for filling in: the next or previous field (`nextFormField`, `previousFormField`), before what follows here |
| Tab, Shift+Tab             | the same                 | `Tab`, `Shift-Tab`           | in a list: `sinkListItem`, `liftListItem`                                                                                       |
| Ctrl+Shift+7, Ctrl+Shift+8 | Cmd+Shift+7, Cmd+Shift+8 | `Mod-Shift-7`, `Mod-Shift-8` | `toggleList("orderedList")`, `toggleList("bulletList")`                                                                         |
| Enter                      | Return                   | `Enter`                      | `splitBlock`                                                                                                                    |
| Shift+Enter                | Shift+Return             | `Shift-Enter`                | `insertHardBreak`                                                                                                               |
| Ctrl+Enter                 | Cmd+Return               | `Mod-Enter`                  | `insertPageBreak`                                                                                                               |
| Tab                        | Tab                      | `Tab`                        | `insertTab` (Escape, then Tab, leaves the editor: reserved, below)                                                              |
| Backspace, Delete          | Delete, Fn+Delete        | `Backspace`, `Delete`        | `deleteBackward()`, `deleteForward()`                                                                                           |
| Ctrl+B, Ctrl+I, Ctrl+U     | Cmd+B, Cmd+I, Cmd+U      | `Mod-b`, `Mod-i`, `Mod-u`    | `toggleMark("bold")`, `toggleMark("italic")`, `toggleMark("underline")`                                                         |
| Ctrl+Shift+=, Ctrl+=       | Cmd+Shift+=, Cmd+=       | `Mod-Shift-+`, `Mod-=`       | `toggleVerticalAlign("superscript")`, `toggleVerticalAlign("subscript")`                                                        |
| Ctrl+Space                 | Ctrl+Space               | `Mod- `, `Ctrl- `            | `clearFormatting()`: direct character formatting off                                                                            |
| Ctrl+Shift+>, Ctrl+Shift+< | Cmd+Shift+>, Cmd+Shift+< | `Mod-Shift->`, `Mod-Shift-<` | `stepFontSize(1)`, `stepFontSize(-1)`                                                                                           |
| Ctrl+Alt+Num -             | Cmd+Option+Num -         | `Mod-Alt--`                  | `insertText("—")`: an em dash (Word's special characters, 35.1)                                                                 |
| Ctrl+Shift+\_              | Cmd+Shift+\_             | `Mod-Shift-_`                | `insertText("‑")`: a nonbreaking hyphen                                                                                         |
| Ctrl+Shift+Space           | Cmd+Shift+Space          | `Mod-Shift- `                | `insertText(" ")`: a nonbreaking space                                                                                          |
| Ctrl+Alt+C, R, T           | Cmd+Option+C, R, T       | `Mod-Alt-c`, `-r`, `-t`      | `insertText("©")`, `"®"`, `"™"`                                                                                                 |
| Ctrl+Alt+.                 | Cmd+Option+.             | `Mod-Alt-.`                  | `insertText("…")`: an ellipsis                                                                                                  |
| Ctrl+K                     | Cmd+K                    | `Mod-k`                      | `openLinkEditor` (the app's link dialog: `FoliToolbar` answers it)                                                              |
| Ctrl+/, Ctrl+Num /         | Cmd+/                    | `Mod-/`                      | `openDialog("shortcuts")`: the keyboard shortcuts' help (39.2): Ctrl+/ where / is unshifted, Ctrl+Num / anywhere                |
| Ctrl+Alt+Shift+S           | Cmd+Option+Shift+S       | `Mod-Alt-Shift-s`            | `toggleStylesPane`: Word's Styles pane (50.5), where AltGr+Shift+S types no character                                           |
| Shift+F1                   | Shift+Fn+F1              | `Shift-F1`                   | `toggleFormattingPane`: what is applied where the selection is (50.6)                                                           |
| Ctrl+A                     | Cmd+A                    | `Mod-a`                      | `selectAll`                                                                                                                     |
| Left, Right                | the same                 | `ArrowLeft`, `ArrowRight`    | `arrowAcrossLeaf(±1, "char")`: over a picture or an opaque leaf                                                                 |
| Up, Down                   | the same                 | `ArrowUp`, `ArrowDown`       | `arrowAcrossLeaf(±1, "none")`                                                                                                   |
| Ctrl+Z                     | Cmd+Z                    | `Mod-z`                      | `undo`                                                                                                                          |
| Ctrl+Y, Ctrl+Shift+Z       | Cmd+Y, Cmd+Shift+Z       | `Mod-y`, `Mod-Shift-z`       | `redo`; Ctrl+Y with nothing to redo: `repeat`, the last change made again on the selection (`redoOrRepeat`, 52.3)               |

Word and line deletion (Ctrl+Backspace, Option+Backspace, Cmd+Backspace…) differ per platform and
are not keymap keys: the view takes them from the browser's `beforeinput` (`deleteWordBackward`
and the like), as it takes the browser's undo, redo and bold, italic, underline commands
(`historyUndo`, `formatBold`…). A keymap binding such a key by name (`Mod-Backspace`) runs first.

### Word's keys (`wordKeymap()`, opt-in)

`wordKeymap()` (`@folijs/core`, 1.11) is a plugin giving keys Foli uses for something else
Word's meaning; pass it in `createEditor`'s `plugins`. Its keys run before the view's and the
core keymaps.

| Windows and Linux | macOS        | Name          | Command                                                                                       |
| ----------------- | ------------ | ------------- | --------------------------------------------------------------------------------------------- |
| Shift+F3          | Shift+Fn+F3  | `Shift-F3`    | `changeCase("cycle")` (instead of find's previous result)                                     |
| Ctrl+Shift+L      | Cmd+Shift+L  | `Mod-Shift-l` | `toggleList("bulletList")` (Word's List Bullet)                                               |
| Ctrl+Shift+C      | Cmd+Shift+C  | `Mod-Shift-c` | `copyFormat()`: copies the formatting at the selection                                        |
| Ctrl+Shift+V      | Cmd+Shift+V  | `Mod-Shift-v` | `pasteFormat` while formatting is copied; else passes on (the plain-text paste)               |
| Ctrl+Shift+8      | Cmd+Shift+8  | `Mod-Shift-8` | `toggleFormattingMarks` (Ctrl+*, Show/Hide ¶; instead of the bulleted list)                   |
| Ctrl+D            | Cmd+D        | `Mod-d`       | `openDialog("font")`: the toolbar's Font dialog (instead of the browser's bookmark)           |
| F4                | Fn+F4        | `F4`          | `redoOrRepeat`: redo, else the last change again, on the selection (Word's Repeat, 52.3)      |
| Ctrl+Alt+V        | Cmd+Option+V | `Mod-Alt-v`   | `openDialog("pasteSpecial")`: the toolbar's Paste Special (52.4)                              |
| F1                | Fn+F1        | `F1`          | `openDialog("shortcuts")`: the keyboard shortcuts' help (instead of the browser's help, 39.2) |

### AutoFormat As You Type (`autoFormat()`, opt-in)

`autoFormat()` (`@folijs/core`, 38.5) is a plugin doing what Word's AutoFormat As You Type does
when a character is typed; pass it in `createEditor`'s `plugins`, as `wordKeymap()`. Each change
is its own undo step after the typed character: the next Ctrl+Z puts what was typed back.

| Typed                                                  | Becomes                                                 |
| ------------------------------------------------------ | ------------------------------------------------------- |
| `1. ` `3) ` `a) ` `A. ` `iv. ` at a paragraph's start  | a numbered list in that format, from that number        |
| `* ` or `- ` at a paragraph's start                    | a bulleted list (`-`: a dash bullet)                    |
| `---` `___` `===` `***` `~~~` `###`, then Enter        | the paragraph emptied, a border under it (Word's lines) |
| `"` and `'`                                            | curly quotes, opening or closing, and apostrophes       |
| `(c)` `(r)` `(tm)` `(e)`                               | © ® ™ €                                                 |
| `word -- word ` or `word - word ` (at the space after) | an en dash (–)                                          |
| `word--word ` (at the space after)                     | an em dash (—)                                          |

It reads only what the keyboard typed through `beforeinput` (the view marks those transactions
with `typedText`): IME composition, paste, drops, undo and other editors' steps never fire it.
While tracking, what it changes is a tracked change too.

The format painter (built in, every editor) also takes Escape while it is on
(`stopFormatPainter`), then lets the key go on.

The Layout tab's Indent and Spacing boxes (1.11, the toolbar's): Enter sets what was typed,
ArrowUp and ArrowDown step the value (a tenth of an inch, 6 pt), Escape or leaving the box puts
it back; ArrowLeft, ArrowRight, Home and End move in the box, not between toolbar items.

### The view's keys

They need the pages, the stories or the app's UI, so they are the view's (`@folijs/view`), not
core commands; they run after the user's plugins and before the core keymaps above.

| Windows and Linux                   | macOS                      | Name                                                     | What it does                                                                                                   |
| ----------------------------------- | -------------------------- | -------------------------------------------------------- | -------------------------------------------------------------------------------------------------------------- |
| Ctrl+Home, Ctrl+End (Shift extends) | Cmd+Fn+Left, Cmd+Fn+Right  | `Mod-Home`, `Mod-End`, `Mod-Shift-Home`, `Mod-Shift-End` | to the document's start or end on pages with headers or footers (elsewhere the browser's move)                 |
| F9                                  | Fn+F9                      | `F9`                                                     | `view.updateFields()`: the selection's fields (all with Ctrl+A first)                                          |
| Alt+F9                              | Option+Fn+F9               | `Alt-F9`                                                 | `toggleFieldCodes`                                                                                             |
| Alt+Down                            | Option+Down                | `Alt-ArrowDown`                                          | opens the list or date picker of the content control at the caret                                              |
| Ctrl+Alt+F, Ctrl+Alt+D              | Cmd+Option+F, Cmd+Option+D | `Mod-Alt-f`, `Mod-Alt-d`                                 | `insertNote("footnote")`, `insertNote("endnote")`, then opens the note                                         |
| Shift+Alt+N                         | Shift+Option+N             | `Alt-Shift-n`                                            | from a note reference to its note (`storyView.editNote()`), and back (`storyView.toReference()`)               |
| Ctrl+F, Ctrl+H, Ctrl+G              | Cmd+F, Cmd+H, Cmd+G        | `Mod-f`, `Mod-h`, `Mod-g`                                | `editor.navigation("find" \| "replace" \| "goTo")`: what the app shows (`FoliNavigation`); none, the browser's |
| F3, Shift+F3                        | Fn+F3, Shift+Fn+F3         | `F3`, `Shift-F3`                                         | `editor.navigation("next" \| "previous")`                                                                      |
| Ctrl+Shift+F5                       | Cmd+Shift+Fn+F5            | `Mod-Shift-F5`                                           | `editor.navigation("bookmarks")`                                                                               |

After every keymap (core's included) has passed a key on, the view also moves the caret where
the browser cannot: Up and Down beside a rule or across a table cell's edge (`ArrowUp`,
`ArrowDown`: selects the rule, or the cell above or below with `goToCellVertically`), and
Shift+arrows in a table (`Shift-ArrowUp`, `Shift-ArrowDown`, `Shift-ArrowLeft`, `Shift-ArrowRight`: grows a cell selection, `extendCellSelection`). A
keymap binding those names runs first, so they are overridable too.

`FoliTitleBar`'s search (52.1) hears Alt+Q on its page, from anywhere but a dialog over it: the focus
goes to the box; Up and Down choose, Enter does it, Escape goes back to the document. On macOS
Option+Q types a letter, so there it has no key.

`FoliChangeOptions` (52.4, 52.5) hears Alt+Shift+F10 in the document while its button is there: it
opens Paste options or AutoFormat options; Escape at the button puts it away. With no button the key
is the browser's.

`FoliToolbar` with tabs (a ribbon) also hears Ctrl+F1 (Ctrl on every platform; macOS may keep
it for its own keyboard access, so the collapse button is the way there) anywhere on the page: it collapses the ribbon to its tabs, or pins it again (the
ribbon that has the focus, else the first one mounted). Alt pressed and released alone shows its KeyTips (letters for its
tabs, one or two each as Word's: Alt, H, F, P; then for the shown tab's items and its collapsed groups, then for an opened group's
items, the focus on its first; Escape steps back), unless `keyTips={false}`: Firefox's
menu bar does not open on that Alt, and screen readers that use Alt keep their own Alt chords
(not checked with NVDA or JAWS). On a collapsed ribbon's tab, Enter,
Space or ArrowDown shows its panel over the document (ArrowDown goes into it), Escape puts it
away.

Shift+Alt+N is Foli's (Word has none). On macOS some of these are the system's or the browser's
before the page sees them (Cmd+H hides the browser, Cmd+Option+D the Dock, F3 is often Mission
Control): bind other keys there with a keymap. Not checked on a Mac
([ADR-0003](decisions/ADR-0003-rendering-and-input.md), [limitations](limitations.md)).

### The ruler (`FoliRuler`)

Each handle of the ruler is a slider in the page's Tab order (the document keeps the focus
while one is dragged with the pointer). On a focused handle:

| Key                   | What it does                                                        |
| --------------------- | ------------------------------------------------------------------- |
| Right, Left           | moves it right or left by 1/16 inch or 0.25 cm (the unit's step)    |
| Up, Down              | makes its value larger or smaller by that step                      |
| Page Up, Page Down    | makes its value larger or smaller by half an inch or a centimetre   |
| Delete, Backspace     | removes a tab stop (the focus to the one before, else the document) |
| Escape (while a drag) | cancels the drag: nothing changes                                   |

On the vertical ruler Down and Up move a margin the way they point and Right and Left change
its value (Right larger); Page Up and Page Down as above. Right and Left move a handle the way they point, so on a right-hand handle (the right indent,
the right margin) Right makes its value smaller; on the horizontal ruler Up and Page Up always make it larger, as a slider's. Each key is one change (one undo step), as a drag is. A drag with Alt held does not
snap. A tab stop moved with the keys steps over another (the focus stays on it). The hanging marker's value is the left indent's; it also says the hanging (or first-line)
indent it gives (`aria-valuetext` `1", hanging 0.5"`).

### Reserved

These stay the view's whatever a keymap binds (ADR-0008):

| Keys                                                                                                    | Why                                                                                                                                                |
| ------------------------------------------------------------------------------------------------------- | -------------------------------------------------------------------------------------------------------------------------------------------------- |
| Left, Right (and with Shift) at page splits, list numbers, field parts, a control's edge or placeholder | Caret fixes for the pages' DOM, acting only where the browser would move wrong; a keymap's binding of a plain arrow runs wherever they do not act. |
| Escape in a header, footer, note or text box                                                            | The way out of a nested editing host: no keyboard trap.                                                                                            |
| Escape while drawing a shape (Insert ▸ Shapes)                                                          | Stops drawing; nothing is inserted.                                                                                                                |
| Arrow keys on a selected floating picture, text box or shape                                            | Move it by Word's 0.08" step (Ctrl or Cmd: a pixel), one undo step each, as Word does.                                                             |
| A character typed on a selected shape                                                                   | Writes it in the shape (its text made if it has none), as Word does; Escape leaves the shape selected.                                             |
| Escape while a list's numbers are selected (a press on one)                                             | Leaves them: the caret is in the paragraph, and formatting is the text's again.                                                                    |
| Tab, Shift+Tab after Escape, or when read-only                                                          | The way out of the document: no keyboard trap.                                                                                                     |
| Ctrl+Shift+V (Cmd+Shift+V)                                                                              | Only marks the next paste as plain text; it does not take the key.                                                                                 |
| Ctrl+= and Ctrl+Shift+= in the document (not reserved: a keymap may bind them)                          | Taken from the browser's zoom for subscript and superscript, as in Word on the web: Ctrl+minus still zooms the browser out, Ctrl+0 resets it.      |
| Escape while dragging a column border or resizing a picture                                             | The keys of a gesture, not of the document.                                                                                                        |
| Keys inside a control's list or date pop-up                                                             | The keys of a pop-up widget, not of the document.                                                                                                  |
| Any key while composing (IME)                                                                           | An input method owns the keys until it commits.                                                                                                    |

The React components' own keys (the toolbar's arrows, the find panel, the outline, the comments
pane) are the keys of those widgets, not of the document.
