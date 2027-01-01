# API reference

The public API of the five 1.x packages, as of 1.0.0, and of `@folijs/agent` and `@folijs/mcp`
(0.x), with
the export lists of 12.2 ([ADR-0008](decisions/ADR-0008-1.0-contract-and-extensions.md)).

**Stable or internal.** Every name on this page is **stable** unless marked **internal**: the
package's entry exports it, and in 1.x it changes only as ADR-0008's semver rules allow (nothing
removed or changed before 2.0, a removal deprecated first; changes are listed in each package's
changelog; the rules: [versions and deprecation](deprecation.md)). Internal
names are on `@folijs/core/internal`, the entry the other Foli packages use, with no promise at
all: any release may change them. Each package's exact surface is its API report,
`packages/<name>/api-report.d.ts` ([contributing.md](contributing.md#api-reports)); a module
export that is in neither entry is left out of the published types.

- [`@folijs/react`](#folijsreact): components and hooks
- [`@folijs/core`](#folijscore): documents, the headless editor, commands
- [`@folijs/view`](#folijsview): the editable DOM view without React
- [`@folijs/docx`](#folijsdocx): `.docx` import and export
- [`@folijs/pdf`](#folijspdf): PDF from Foli's pages, through a headless Chromium page

## `@folijs/react`

Peer dependencies: `react` and `react-dom` 18.2+ or 19, and `@folijs/core` and `@folijs/view` at
exactly its own version (since 1.0.0). Stylesheet: `@folijs/react/styles.css`
([styling.md](styling.md)). Stable with the components: their props and handles
(`FoliEditorProps`, `FoliEditorHandle`, `FoliChange`, `FoliCanvasProps`, `FoliCanvasHandle`,
`FoliCommentsProps`, `FoliNavigationProps`, `FoliStylesProps`, `FoliRestrictEditingProps`,
`FoliReviewingPaneProps`, `FoliAccessibilityProps`, `FoliToolbarProps`), the toolbar's items
(`ToolbarItem`, `ToolbarButton`, `ToolbarMenu`, `ToolbarAction`, `ToolbarSelect`, `ToolbarOption`,
`ToolbarColorMenu`, `ToolbarColor`, `ToolbarDialog`, `ToolbarDialogName`, `ToolbarDialogProps`, `ToolbarCustom`,
`ToolbarCustomProps`, `ToolbarItemName`, `toolbarItems`,
`defaultToolbarItems`, `ToolbarGroup`, `ToolbarGroups`, `ToolbarTab`, `defaultToolbarTabs`,
`wordRibbonTabs`, `developerTab`, `ToolbarSplitMenu`, `ToolbarCompare`, `FoliTitleBar`,
`FoliTitleBarProps`, `FoliChangeOptions`, `FoliChangeOptionsProps`, `FoliCommandSearch`,
`FoliCommandSearchProps`, `defaultQuickAccessItems`, `selectionInTable`,
`toolbarMessages`, `ToolbarMessage`, `ToolbarMessages`), the languages (39.1: `FoliLocale`,
`CompleteLocale`, `FoliLocaleProvider`, `foliMessages`, `FoliMessage`, each component's message
list and type, and the shipped `@folijs/react/locales/<lang>`), the
hooks and their options and results (`UseFoliEditorOptions`, `UseEditorStateOptions`,
`UseCommandOptions`, `CommandState`).

### `<FoliEditor>`

An editable document on pages, with a toolbar. Creates its own editor and provides it to its
`children`. Uncontrolled: the editor owns the document. Since 8.7d1 it edits Word's model (with
Word's toolbar; schema v5 since 0.6.0): a document saved by 0.1.0 to 0.5.0 given to it is
migrated (`parseDocument`), and what it reports is v5.

| Prop                | Type                                                                                                     | Default       | Notes                                                                                                                                                                                                                             |
| ------------------- | -------------------------------------------------------------------------------------------------------- | ------------- | --------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `initialContent`    | `EditorDocument`                                                                                         | empty A4      | Read once, on mount; any version (migrated). Later: `editor.setDocument()` or a new `key`.                                                                                                                                        |
| `plugins`           | `readonly Plugin[]`                                                                                      | `[]`          | Other plugins later replace them in place (`editor.reconfigure`): document and undo stay.                                                                                                                                         |
| `extensions`        | `readonly Extension[]`                                                                                   | `[]`          | Read once, on mount: other extensions later are ignored, with a dev warning; use a new `key`.                                                                                                                                     |
| `author`            | `string`                                                                                                 | `"Author"`    | Read once: who edits (tracked changes are made in this name).                                                                                                                                                                     |
| `trackChanges`      | `boolean`                                                                                                | `false`       | Read once: record edits as tracked changes (the toolbar turns it on and off).                                                                                                                                                     |
| `reviewView`        | `ReviewView`                                                                                             | `"markup"`    | Read once: how tracked changes show (the toolbar changes it).                                                                                                                                                                     |
| `onChange`          | `(change: FoliChange) => void`                                                                           | —             | After every content change made through transactions. Not for selection changes or `setDocument`.                                                                                                                                 |
| `onSaveRequest`     | `(editor) => SaveResult`                                                                                 | —             | Ctrl+S (Cmd+S) in the document (39.3): the app saves; then `editor.markSaved` as it was at the key, unless it answers `false` or rejects. Without it Ctrl+S is the browser's. Shows Saved in the status bar, or in the title bar. |
| `toolbar`           | `boolean \| ToolbarGroups \| readonly ToolbarTab[]`                                                      | `true`        | Show `FoliToolbar` above the pages; groups of items in place of the default ones (its `items`), or tabs (its `tabs`, e.g. `defaultToolbarTabs` or `wordRibbonTabs`).                                                              |
| `toolbarProps`      | `FoliToolbarProps` without `editor`, `disabled`, `comments`, `upload`, `onClickCommand`, `items`, `tabs` | —             | More props for that toolbar: `tab`, `onTabChange`, `defaultTab`, `overflow`, `messages`, `label`, `className`, `units`.                                                                                                           |
| `titleBar`          | `boolean \| FoliTitleBarProps`                                                                           | `false`       | Word's title bar over the toolbar (49.7, `FoliTitleBar`): quick access, the name, the saved state, the app's buttons. Its Save is `onSaveRequest` unless it has an `onSave`; the status bar then does not say Saved.              |
| `comments`          | `boolean \| "auto"`                                                                                      | `"auto"`      | The comments pane beside the pages: while the document has comments (`"auto"`), always, never.                                                                                                                                    |
| `statusBar`         | `boolean \| FoliStatusBarProps`                                                                          | `false`       | Word's status bar under the pages (1.11, `FoliStatusBar`); the zoom is then the editor's own unless `zoom` is given.                                                                                                              |
| `ruler`             | `boolean \| Pick<FoliRulerProps, "units" \| "messages">`                                                 | —             | Word's rulers (`FoliRuler`) above and beside the pages while the View tab's Ruler is on (`rulerShown`, off at first); `true` also turns it on when the editor is made, `false` never draws them.                                  |
| `contextMenu`       | `boolean \| { items?, messages? }`                                                                       | `false`       | Word's right-click menu on the document (1.11, `FoliContextMenu`); Shift+right-click keeps the browser's.                                                                                                                         |
| `miniToolbar`       | `boolean \| { items?, messages? }`                                                                       | `false`       | Word's mini toolbar above a selection made with the pointer (1.11, `FoliMiniToolbar`).                                                                                                                                            |
| `locale`            | `FoliLocale`                                                                                             | English       | The language of every component it shows and of its `children` ([Languages](#languages)); a new one changes them all at once. A component's own `messages` win over it.                                                           |
| `layoutOptions`     | `boolean`                                                                                                | `true`        | Word's Layout Options button beside a selected picture or text box (33.4, `FoliLayoutOptions`): its wrapping, moving with text or fixed.                                                                                          |
| `changeOptions`     | `boolean`                                                                                                | `true`        | Word's button beside what was just changed (52.4, 52.5, `FoliChangeOptions`): Paste options, AutoFormat options. Not in the Outline view.                                                                                         |
| `pasteMode`         | `PasteMode`                                                                                              | `"styles"`    | How a paste looks when nothing says: `"source"`, `"styles"`, `"merge"` or `"text"` (52.4). The one the app kept.                                                                                                                  |
| `onPasteModeChange` | `(mode: PasteMode) => void`                                                                              | —             | The user made another one the default ("Use as default"): the app keeps it for next time.                                                                                                                                         |
| `onlyOwnComments`   | `boolean`                                                                                                | `commentOnly` | The comments pane edits and deletes only `author`'s comments (`FoliComments`).                                                                                                                                                    |
| `readOnly`          | `boolean`                                                                                                | `false`       | Read, select, copy; no editing. Disables the toolbar.                                                                                                                                                                             |
| `commentOnly`       | `boolean`                                                                                                | `false`       | Select, copy, find and comment; no other change. Read-only canvas, a toolbar of comment and review items, core's `commentOnly()` plugin. 1.10.                                                                                    |
| `protection`        | `"follow" \| "ignore"`                                                                                   | `"follow"`    | Whether a protected document is edited only as its protection says (56.4, `createEditor`'s). Read once.                                                                                                                           |
| `placeholder`       | `string`                                                                                                 | `""`          | Shown while the document is empty.                                                                                                                                                                                                |
| `label`             | `string`                                                                                                 | `"Document"`  | Accessible name of the editable area.                                                                                                                                                                                             |
| `upload`            | `(file) => Promise<…>`                                                                                   | —             | Where pasted, dropped and inserted image files go (the view's `upload`); the toolbar's Picture too.                                                                                                                               |
| `webImage`          | `(url) => Promise<…>`                                                                                    | —             | What an image pasted HTML names by a web address is shown from (the view's `webImage`); without it, a box with its alt text: the address is never fetched.                                                                        |
| `resource`          | `(key, resource) => string \| null \| undefined`                                                         | —             | The URL to show a picture's image from (`packageImages` for a .docx package); `null` shows the broken picture.                                                                                                                    |
| `zoom`              | `number`                                                                                                 | `1`           | How large the pages are drawn (1.11): 0.1 to 5, Word's 10% to 500%; CSS `zoom`, the layout is not flowed again.                                                                                                                   |
| `onZoomChange`      | `(zoom) => void`                                                                                         | —             | Ctrl+wheel (Cmd+wheel) over the document asks for the next zoom, 10% a notch; without it the wheel is the browser's.                                                                                                              |
| `className`         | `string`                                                                                                 | —             | Added to the `.foli-canvas` element.                                                                                                                                                                                              |
| `children`          | `ReactNode`                                                                                              | —             | Rendered between the toolbar and the pages, inside the editor's context.                                                                                                                                                          |

`ref` → `FoliEditorHandle`: `{ editor: Editor; focus(): void; hint(target, options?): boolean }`
(`hint`, 1.3: core's `hint` on its editor) (`editor.setDocument` takes
a document of any version too).

`FoliChange`:

- `editor: Editor`
- `transactions: readonly Transaction[]`: this change's transactions (several when plugins
  append their own).
- `document: FoliDocument`: the document right after this change (content, styles,
  numbering, comments, page setup), serialized on first read. Read it when you save, not on
  every change. Save `change.document`, never `change`: `JSON.stringify(change)` gives
  `{ editor, transactions, document }`, which `parseDocument` rejects.

### `<FoliCanvas>`

The pages alone, for your own layout. Props: `editor` (default: the nearest
`FoliEditorProvider`'s), `readOnly`, `placeholder`, `label`, `className`, `upload`, `webImage`,
`resource`, `zoom`, `onZoomChange`, `pasteMode`, `onPasteModeChange`, as above (`upload`, `webImage` and `resource` are the view's options, in place from its first render; give
`resource` a stable function: a new one draws every picture again), `layout` (Word's view,
37.4: `"print"` the pages, `"web"` Web Layout, `"read"` Read Mode; default the editor's
`viewLayout`, which `setViewLayout` and the View tab set; another layout makes another view on
the same editor, the document, undo and the caret kept, the focus too if the document had it;
the canvas gets the class `foli-canvas-web` or `foli-canvas-read`).
`ref` → `FoliCanvasHandle`: `{ focus(): void, fitZoom(kind): number }` (`focus` focuses the
document, shows the editor's selection and scrolls it into view; `fitZoom("width" | "page")` is
the zoom that fits a page's width, or the whole page, in the part of the screen the canvas has).
`FoliEditorHandle` has both.

### `<FoliChangeOptions>`

Word's button beside what was just changed (Phase 52, `.foli-change-options`), as `FoliEditor` shows
it: Paste options after a paste (its looks, the one it has checked, and Use as default), AutoFormat
options after an automatic change (Undo automatic formatting, and stop doing it). Alt+Shift+F10 opens
it from the document, Escape puts it away, and it goes with the user's next change. Props: `editor`,
`messages` (the toolbar's), `disabled` (a read-only or comment-only document). For a page of its own
around `FoliCanvas` or an `EditorView`: render it once, anywhere on the page.

### `<FoliCommandSearch>`

Word's search for a command (52.1), a combobox (`.foli-search`), which `FoliTitleBar` has. Type, and it
lists what the toolbar on the page can do: its items and their menus' entries, the app's own too, by
the names shown, each with its tab and group, and Foli's own with their keyboard key; "Not available now" for what is off, all of it in
a read-only document. With nothing
typed, the last ones used. Enter does it, as a press of the button would; the last answer looks for
the words in the document (`editor.navigation`). Alt+Q goes to it (not on macOS). It asks the toolbar
only when it opens. Props: `editor` (else the provider's), `messages` (the toolbar's),
`onClickCommand` (gives the document the focus back; default: the view's).

### `<FoliMiniToolbar>`

Word's mini toolbar (1.11): a `FoliToolbar` of one row named "Mini toolbar" in
`.foli-mini-toolbar`, above a point (the selection's start), faded until the pointer comes to it
(`:hover`, `:focus-within`), gone when a key is pressed outside it, the pointer moves 120 px away
or the selection is gone. It takes no focus, as Word's: the keyboard has the ribbon. Its
`miniToolbarItems` are font, size, grow and shrink, bold, italic, underline, text color,
highlight, styles and New comment, with the ribbon's icons. Props: `editor`, `at`, `items`,
`messages` (the toolbar's), `units` (of the dialogs it opens, 1.11), `commentOnly`, `onClose`,
`onClickCommand`. `FoliEditor`'s
`miniToolbar` shows it after a pointer selection in the document (not in a read-only one).

### `<FoliContextMenu>`

Word's right-click menu (1.11), a WAI-ARIA menu at a point (`.foli-menu.foli-context-menu`):
Cut and Copy (with a selection: the browser's `execCommand` on the document), Paste (through
the Clipboard API, which the browser may ask about first; then pasted as the keyboard's paste
is), Font… and Paragraph… (the toolbar's dialogs, through `openDialog`, 1.11), Link… (the
toolbar's link dialog), New comment; in a table Insert row above or below,
Insert column left or right, Delete rows, columns or the table, Merge cells, Split cell; in a list
(Phase 51) Adjust list indents…, and on a numbered item Restart at 1, Continue numbering and Set
numbering value…, each where it does something; on a tracked change Accept change and Reject change. Only entries that apply now are shown. Arrows,
Home and End move, Enter picks, Escape and Tab close (Escape back to the document). Props:
`editor`, `at` (`{ x, y }` in viewport px), `items` (`ContextMenuItem[]` or a function of
`defaultContextMenuItems`: `{ key, label, run(editor), enabled?(state), separator? }`), `messages`
(by the English label, `contextMenuMessages`), `onClose`, `onFocusDocument`, `readOnly` (only Copy)
and `commentOnly` (Copy and New comment; an app's own entries are hidden then too); `FoliEditor` passes its own and gives the menu the
editor of the header, footer or note open on its page. `FoliEditor`'s
`contextMenu` opens it on the document's `contextmenu` event (the pointer's, or the menu key's
and Shift+F10's, at the caret); Shift+right-click keeps the browser's menu, with its spelling
suggestions. Word's Font… and Paragraph… entries wait for those dialogs.

### `<FoliRuler>`

Word's horizontal ruler (31.2) over the caret's page, placed by the app above the pages: the
page's margins shaded, numbers in the unit counted from the left margin (ticks every 1/8 inch or
0.25 cm), and as sliders the caret's paragraph's first-line indent (the marker pointing down),
hanging indent (the one pointing up: it moves the left indent and keeps the first line where it
is), left indent (the box under it: both), right indent, and the page's left and right margins
(their edges, between the markers), and the paragraph's tab stops (31.3: Word's marks for left,
center, right, decimal and bar stops). A press on the ruler's strip adds a stop of the kind the
tab selector at the ruler's start shows (a button: each click the next kind, left, center,
right, decimal, bar); a stop dragged along moves (`setTabStops`, clear and set in one change),
let go more than 16 px above or below the ruler it goes, and its double-click opens the Tabs
dialog (`openDialog("tabs")`, with a toolbar). In a table (31.4) each grid column's right border
is a slider too ("Column 2 border", its value the column's width): dragged or moved with the
keys it sets the width as dragging the border in the table does (`setColumnWidth`: the next
column gives or takes the difference; the last one widens the table). A drag shows a guide line down the page and changes the
document once on release (`setIndent`, `setSectionSetup({ margins })` on the caret's section,
the gutter apart): one undo step; it snaps to 1/16 inch or 0.25 cm from the left margin (a right or bottom margin from its own page edge) unless
Alt is held, which shows the exact value as it moves; Escape or a lost pointer cancels. The
arrow keys move a focused handle by that step (on the horizontal ruler Up always makes its value larger), Page Up
and Page Down by half an inch or a centimetre (keyboard.md). Positions come from `editor.storyView.rulerGeometry()` (the view's),
read again after each change, scroll, resize and `zoom` change, so the ruler lines up at any
zoom (it is not zoomed itself); without a view it is empty. Changes go to the story open on its
page, else the editor. `orientation="vertical"` (31.5) is Word's vertical ruler, placed beside
the pages: the caret's page from its top, its top and bottom margins shaded and as sliders
("Top margin", "Bottom margin"; `setSectionSetup`, a negative, exact margin keeping its sign),
numbers counted from the top margin; it has none of the horizontal ruler's other parts. All its
parts are placed absolutely: give it a height, or a parent that stretches it (a flex row, as
the pages' column beside it). Props:
`editor`, `orientation`, `units` (`"in"` or `"cm"`; default the browser
language's, as the toolbar's), `zoom` (pass the pages' zoom: the ruler reads them again when it
changes), `disabled` (read-only or comment-only: nothing changes), `messages` (by the English
text, `rulerMessages`), `className`. It is a `role="group"` named "Horizontal ruler" (or "Vertical ruler"); each
handle a `slider` with its value in the unit (`aria-valuetext` `0.5"`, `1.27 cm`). `FoliEditor` puts both rulers around the pages while `rulerShown` (the horizontal one
`.foli-editor-ruler`, sticky at the top while the page scrolls; its `ruler` turns the switch on
at first, `ruler={false}` draws none).

### `<FoliTitleBar>`

Word's title bar (49.7), a `role="group"` named "Title bar" (`.foli-title-bar`): quick access, a
toolbar of its own (`.foli-quick-access`) with Save, Undo, Redo and a menu of checked entries where
the user chooses its buttons; the document's `name` (`.foli-title-name`); Saved, Unsaved changes or
Saving… (`.foli-title-saved`, `role="status"`, from `editor.dirty`), with an `onSave` only; and the
app's `start` and `end`. Props: `editor` (else the provider's), `name`, `onSave` (as
`onSaveRequest`: unless it answers `false` or rejects, what it was asked to save counts as saved),
`quickAccess` (item keys, the app's to keep), `defaultQuickAccess` (default `save`, `undo`, `redo`),
`onQuickAccessChange(keys)`, `search` (52.1: the search for a command, default true), `quickAccessItems` (what the menu offers besides Save, default
`defaultQuickAccessItems`; drawn with `toolbarIcons` when they have no `icon`), `start`, `end`,
`disabled`, `commentOnly`, `comments`, `onlyOwnComments`, `compare`, `upload` (as the toolbar's, for
the items that need them; what cannot be shown is not in the menu either), `onClickCommand`,
`messages`, `className`, `hidden`. The dialogs its
buttons ask for open in the editor's other toolbar when there is one.

### `<FoliStatusBar>`

Word's status bar (1.11): `Page X of Y` at the caret (from the view's pages,
`editor.storyView.fieldLayout`: `pageAt(pos).index`, new in 1.11), the word count (`N words`, or
`N of M words` with a selection; a click opens Word's count: pages, words, characters with and
without spaces, paragraphs, notes on request), the selection's language (38.2: its name, as
"English (United Kingdom)"; none when the text differs or nothing names one; a click asks the
toolbar for Word's Language dialog, `openDialog("language")`: without a toolbar, or with a
read-only or comment-only one, nothing opens), `Track changes: on/off` (a click
switches), and,
with `onZoomChange`, the zoom: Fit page width and Whole page (with `fitZoom`), minus and plus
through Word's steps (10, 25, 50, 75, 100, 125, 150, 200, 300, 400, 500%), a slider and the
percentage. Props: `editor`, `page`, `words`, `language`, `trackChanges` (each part shown by
default), `saved` (39.3, default false: "Saved", or "Unsaved changes" while `editor.dirty`, a
`role="status"` that speaks when it changes; a document never saved yet shows Saved: nothing to
save; `FoliEditor` turns it on with `onSaveRequest`, unless its title bar says it),
`zoom`, `onZoomChange`, `fitZoom` (`FoliCanvasHandle.fitZoom`), `messages` (by the English
text, `statusBarMessages`), `className`. `FoliEditor`'s `statusBar` puts it under the pages.
It is a `role="group"` named "Status bar", not a live region: the count is not announced at
each keystroke. Lines are not shown.

### The View tab's zoom

`FoliToolbarProps.zoom` (37.6): `{ value, onChange, fit? }`, the pages' zoom for the View tab's
Zoom group (100%, One Page and Page Width: `fit("page" | "width")`; Multiple Pages: the pages side
by side at about half a page's width each). `FoliEditor` gives its own (the status bar's) when
it has one. Without it those buttons are disabled. Full Screen asks the browser
(`requestFullscreen` on the page).

### `<FoliBackstage>`

Word's File tab (37.3, [ADR-0020](decisions/ADR-0020-file-tab-exports-views.md)): a modal dialog
over the page (`role="dialog"`, named "File"), Back and the entries on the left, the page of the
one picked beside them. Info (the default page) edits the document's properties (Title, Subject,
Author, Keywords, Comments, Category: `setDocumentProperties` when a box is left or Enter is
pressed, one undo step each) and shows when it was made and last saved and by whom, and its
statistics (pages from the view, words, characters, paragraphs: `countWords`); Save As lists the
formats (`formats`, default `docx`, `pdf`, `html`, `markdown`, `text`), each HTML, Markdown and
text one described by what this document would lose in it (`ExportResult.dropped`); Print is
`FoliPrintPreview`. Foli reads and writes no file: New, Open, Save and Close call `onNew`,
`onOpen`, `onSave`, `onClose` (each entry shown only when its hook is given) after the
backstage closes (after `onSave`, 39.3, the editor is marked saved as it was when Save was
picked, unless it answers `false` or its promise rejects: `SaveResult`), and a format picked
calls `onSaveAs(format, exported)` with the `ExportResult` core made for HTML, Markdown and text (`exportOptions` says how: pictures'
URLs, comments) and nothing for `.docx` and PDF, which the app makes (`exportDocx`,
`exportPdf`). Props also: `editor`, `onBack` (required: Back, Escape and every entry that acts
call it), `page` (the first one shown), `onPrint`, `resource`, `units` (as `FoliPrintPreview`'s),
`messages` (by the English text, `backstageMessages` and `printPreviewMessages`), `className`.
The focus goes to the page's entry when it opens; Tab stays inside; hidden in print.
`FoliToolbar`'s `backstage` (with tabs; `FoliEditor`'s `toolbarProps.backstage`) draws Word's
File button before the tabs (`.foli-ribbon-file`, KeyTip F, `aria-haspopup="dialog"`) that
opens it and takes the focus back when it closes. `SaveFormat`: the five formats' names.

### `<FoliOutline>`

Word's Outline view (37.5): the body's blocks as a tree (`role="tree"` named "Outline", one
`treeitem` per paragraph with its `aria-level`: a heading's outline level, body text one below the
heading before it; a table as "[Table]"), with its toolbar (`role="toolbar"`, "Outlining"):
Promote, Demote, Demote to Body Text, Move Up, Move Down (core's commands below, one undo step
each), Expand, Collapse, Show Level (All Levels or 1 to 9). An item picked (a click, the arrows)
puts the editor's caret in it; the keys are Word's: Alt+Shift+Left and Right promote and demote,
Alt+Shift+Up and Down move, Alt+Shift+Plus and Minus expand and collapse, and the tree's own (Up,
Down, Home, End, Right and Left into and out of a heading), and Ctrl+Z and Ctrl+Y (the document's
view, which has them, is not shown). A collapsed heading stays collapsed when it moves;
Expanding one under Show Level shows all levels again (Word opens that heading only). Props: `editor`, `readOnly` (shown,
not changed), `messages` (by the English text, `outlineMessages`), `className`. `FoliEditor`
shows it in place of the pages while the editor's `viewLayout` is `"outline"`.

### `<FoliPrintPreview>`

Word's Print pane (37.2): the pages as they print, one at a time (Previous page, Next page,
`Page X of Y`), scaled to show a whole page, beside the Print button and the page setup they
print with (the page count, orientation, paper size and margins of the caret's section, shown
as text; the Layout tab's commands change them). The pages are drawn by the read-only renderer
(`renderDocument` of `@folijs/view`) with the tracked changes as the editor shows them and the
fields updated from those pages on a copy (as printing does it: the document stays as it is),
again after each change of the document (its headers, footers, notes, styles and page setup
too). Print calls `onPrint`, by default the editor's view (`editor.storyView.print()`: the
fields updated in the document, one undo step, then the browser's print dialog; without a view
that prints, the window's `print()`): the printer, the pages, the copies and two-sided printing
are the browser's dialog's. Props: `editor`, `onPrint`, `resource` (as `FoliCanvas`'s), `units`,
`messages` (by the English text, `printPreviewMessages`), `className`. A `section` named by its
"Print" heading; the pages are a focusable `region` named "Print preview". Hidden in print: an
app showing it over its page hides its own overlay in print too, so the document's pages print.

### `<FoliComments>`

The comments pane: the document's threads beside the pages, each level with its text and moved
down below the one before when they would overlap. Resolved threads leave the margin (their
text unshaded) for the Open / Resolved switch at the top of the pane, which lists them in
document order with Reopen and Delete: the comment history (deleted comments are gone, undo
brings them back). Reply (on every
comment of a thread; a reply to a reply goes at the end of the thread, as in Word), Edit (comments
of plain text, a line per paragraph), Resolve/Reopen, Delete; a new empty comment (the toolbar's
New comment) opens for writing (Ctrl/Cmd+Enter saves, Escape cancels; one left empty is
deleted). Focusing a thread outlines its text; a caret in commented text marks its thread. Not
printed. Props: `editor` (default: the nearest provider's), `readOnly` (no actions), `label`
(default "Comments"), `messages` (by the English text, `commentsMessages`), `className`, `hidden` (not shown, still following the editor),
`onlyOwnComments` (Edit and Delete only on the comments whose author is the editor's `author`,
by name; it hides buttons, the commands still change any comment), `mentions` (people a comment
can tag, `{ name, email }[]` or a function from the text after `@` to them, sync or a promise:
typing `@` suggests them, a pick writes `@Name` linked to `mailto:` the address, as Word does;
anyone in the list, connected or not), `onMention` (`({ comment, people })` after a save here
that tags people the comment did not tag before: send them an email from your server; comments
made elsewhere, by an agent or a collab peer, do not call it, find their tags with
`commentMentions`). `FoliEditor` passes `mentions` and `onMention` through. Edit keeps
the comment's paragraph style (Word's CommentText); a comment with other formatting is not
editable here. `FoliToolbar`'s `comments` prop shows New comment (only with a pane). Render it beside the pages (`FoliEditor` does, in
`.foli-editor-body`): it finds the commented text (`data-foli-comments` in the view) in the
nearest ancestor that holds them.

### `<FoliNavigation>`

Finding and going places, as in Word (`FoliEditor` includes it; alone, render it next to the view
of the same editor). Props: `editor` (default: the nearest provider's), `readOnly` (no replacing,
no changing bookmarks), `messages` (by the English text, `navigationMessages`), `units` (of its Paragraph
dialog, as the toolbar's; `FoliEditor` passes on `toolbarProps.units`).

- **Find and replace** (`.foli-find-panel`, a dialog that is not modal, with Find, Replace and Go to
  tabs): Ctrl+F, Ctrl+H, Ctrl+G (Cmd on Apple platforms). Typing marks the matches of the body and
  of every story and scrolls to the next one, moving nothing in the document; Enter goes to it and
  on, Shift+Enter back, F3 and Shift+F3 too, with the panel closed as well. Word's special characters
  are read (`^p`), More has wildcards, where to look and a formatting to find and to give (Phase 54;
  [the guide](components/navigation.md#find-and-replace)). A match in a header,
  footer or note opens it where it is, and a match in the body leaves it. Match case, Whole words.
  Replace shows a match first and replaces it on the second press; Replace all is one undo step and
  says what it left and why. Comments are searched apart (`.foli-find-comments`): the panel lists
  the comments holding the query, each a button that selects the text its thread is on, and in
  Replace a Replace in comments button. Go to takes a page, a bookmark or a heading. Escape closes it and
  gives the focus back.
- **Bookmarks** (`.foli-bookmarks`): Ctrl+Shift+F5. Add at the selection (a name in use moves that
  bookmark, as in Word), Go to, Rename, Delete; Hidden bookmarks lists Word's own.
- **Outline** (`.foli-outline`, a `nav` beside the pages): the headings with their pages, the one
  the caret is under marked `aria-current`; Up and Down move, Enter goes there.

**The keys are taken only while the focus is in the document or in these panels.** Elsewhere on the
page Ctrl+F is the browser's, and so it is everywhere when no `FoliNavigation` is mounted. The
toolbar's Navigate menu opens the same panels.

### `<FoliStyles>`

Word's Styles pane and what is applied where the selection is (Phase 50), a column beside the pages
(`FoliEditor` includes it; alone, render it next to the view of the same editor). It renders nothing
until one of the two is shown. Props: `editor` (default: the nearest provider's), `readOnly` (nothing
shows), `dialogs` (default `true`: a toolbar on the editor opens New Style and Modify Style; `false`
leaves them out), `messages` (the toolbar's), `onClickCommand` (after a press applied something).

- **Styles** (`.foli-styles-list`): Ctrl+Alt+Shift+S, the small button of Home's Styles group, or
  `toggleStylesPane`. Recommended styles, those in use or all, each in its own look or not, the
  selection's marked `aria-current`; a press applies one (a linked one to the text, with part of a
  paragraph selected). Its menu, also the gallery's right click: update it to match the selection,
  Modify, in the gallery or not, delete. Up, Down, Home and End move, Right goes to a style's menu
  button, Escape closes the pane.
- **Applied formatting** (`.foli-styles-applied`): Shift+F1 or `toggleFormattingPane`. The paragraph's
  style and its own formatting, the text's style and its own, each with a Clear button of its own.

### `<FoliRestrictEditing>`, `<FoliReviewingPane>`, `<FoliAccessibility>`

Three panes of Word's Review tab (Phase 56), each a column beside the pages. `FoliEditor` includes them; alone,
render each next to the view of the same editor. Each renders nothing until its switch is on (`toggleRestrictPane`,
`toggleReviewingPane`, `toggleAccessibilityPane`, and the toolbar's items). Props: `editor` (default: the nearest
provider's), `readOnly`, `messages` (the toolbar's).

- **Restrict Editing** (`.foli-restrict`): what readers may do, and a password or none; then what is allowed now, and
  Stop Protection. With `readOnly` it does not show.
- **Reviewing Pane** (`.foli-reviewing`): every tracked change of the document, its headers', notes' and text boxes' too,
  in a list with one tab stop. Up, Down, Home and End move, Enter goes to the change; Accept and Reject act on the
  current one and keep the focus in the pane. With `readOnly` it only lists.
- **Accessibility** (`.foli-accessibility`): what `checkAccessibility` finds, by severity, each explained, gone to, and fixed
  where a press can fix it. It checks when it opens and a second after the last change. With `readOnly` it only lists.

### `<FoliToolbar>`

Word's controls: paragraph style (with Word's Heading 1 to 3 when the document has not used
them yet), font and size boxes (the font box: the document's theme fonts, about thirty common
ones, and, in Chromium browsers, the fonts installed on the machine: opening the box the first
time asks the browser's permission to read them, `queryLocalFonts`; once allowed they are
listed at once on later visits; `localFonts={false}` never asks; a font shown in another one has
it in brackets, "Aptos (Roboto)", and the box's tooltip and description say that it is not on
this device; `units` (1.11, `LengthUnit`:
`"in"` or `"cm"`) is the unit of the dialogs' and Layout's boxes' lengths: Page setup, column
width, Paragraph, Tabs, Indent; by default the locale's, as Word's: inches where
`navigator.language` is in the United States, Liberia or Myanmar, centimetres elsewhere and on
the server; points stay points where Word shows them) · bold, italic, underline, strikethrough, link, text color,
highlight · align left, center, align right, justify, line spacing · bulleted list, numbered
list (pressed inside one), decrease and increase indent (list levels, else half-inch stops) ·
New comment (with `comments`: on the selection, written in the pane), Track changes (pressed while on), Show changes as (All markup, Simple markup, No markup),
previous and next change, Accept, Reject (the change at the caret or the selected ones),
Accept all, Reject all ·
undo, redo · Table (a menu), Table style (a box of the document's table styles and Word's Table
Grid), Shading (a menu of cell fills; both in a table, tracked while tracking) · Picture… (a dialog) · page break, horizontal line · Section, Header (menus) · Controls (a menu: rich text, plain text, drop-down list, combo box, date picker, check box, picture around a selected one, repeating section, Add repeating item, Control properties… (a dialog: title, tag, the two locks, list items, date format, line breaks)) · Fields (a menu: page number, date, Cross-reference… (a dialog of the document's headings and bookmarks), table of contents, update the selected fields or all of them, show field codes). A pointer pick in a box calls `onClickCommand`, like a button click.
Up and Down on a closed box apply each value they pass (Chrome and Firefox on Windows), one
undo step each. Text color and highlight are menu buttons (WAI-ARIA menu, `menuitemradio`
items) with a palette, the current color checked: Text color and Shading show Word's grid (the
document's theme colors, the standard ones when it has none, five shades each, then the ten standard
colors, and "More colors…" for any color; a theme color given to text, a cell, a border's fill, a page or a
shape follows the document's theme from then on), Highlight Word's highlight colors; an app gives
another palette ([Toolbar items](#toolbar-items)). Arrow keys (in a grid, Left and Right along
a row, Up and Down along a column),
Home and End move, Enter picks, Escape closes back to the button. The alignment buttons show
the selection's alignment pressed (none when mixed).
A WAI-ARIA toolbar: one Tab stop, arrow keys, Home and End move between buttons; toggle buttons
have `aria-pressed`; buttons stay focusable when disabled (`aria-disabled`). Clicking a button
keeps the document's selection.

Link (pressed in a link) and Mod-K in the document open the link dialog under the toolbar
(`.foli-link-dialog`, `role="dialog"`, "Add link" or "Edit link"): a URL field prefilled with
the link at the selection, Apply (Enter), Remove link (for an existing link), Cancel (Escape).
The URL is normalized (`normalizeHref`) and validated: an unsafe one is not applied, the field
gets `aria-invalid` and an announced message. Closing returns the focus where it was (the
document, or the button). The toolbar opens the dialog for any `openLinkEditor` request, so
Mod-K needs a `FoliToolbar` for the editor; none opens while it is `disabled`.

Picture… (`upload` prop: where the file goes; `FoliEditor` passes its own) opens a dialog under
the toolbar (`.foli-picture-dialog`, `role="dialog"`). With nothing selected, "Insert picture":
an image file, its alt text (required unless "Decorative (no alt text)" is checked), Insert
and Cancel; the file is measured, uploaded and inserted at its natural size no wider than the
page's text (without `upload`, the button is disabled). With a picture selected, "Edit
picture": its alt text, decorative, and its width and height in px with "Keep proportions"
(the size disabled while changes are tracked), Apply and Cancel. A field that is wrong is
marked (`aria-invalid`) with an announced message; Escape cancels; a change to the document or
the selection closes it. This is also the keyboard way to resize a picture.

Section is a menu button of the same kind: Page setup…, section breaks (next page, continuous,
even page, odd page), Remove section break, Column break. Page setup… opens a dialog under the
toolbar (`.foli-setup-dialog`, `role="dialog"`, "Page setup") for the caret's section: how it
starts, orientation (swapping width and height), page size and margins in the toolbar's unit
(`units`, below), Multiple pages (Normal or Mirror margins, 42.5: the left and right margins
then read Inside and Outside; applied with the rest in one undo step), columns,
the space between them, a line between them and set widths. Only what changed is applied; a wrong
value marks its field with an announced message; Apply (Enter), Cancel (Escape).

Header is a menu button: Edit header, Edit footer, Close header and footer, and the checkbox items
Different first page, Different odd and even pages and Link to previous (with a story open). While
a story is open the toolbar's commands go to it.

Notes is a menu button: Insert footnote and Insert endnote (the caret goes into the new note), Go
to note or reference, Convert footnotes to endnotes and back, and Note options…, a dialog
(`.foli-table-dialog`, "Note options"): which notes, position, number format, start (for numbers
that do not restart) and numbering; Apply (Enter), Cancel (Escape). It applies to the whole document.

Table is a menu button (WAI-ARIA menu: `menuitem` items, "Repeat as header row" a
`menuitemcheckbox` checked when the selection's rows are header rows): Word's grid picker first,
ten columns by eight rows of squares (each a `menuitem` named by its table, "3x2 Table": three
columns, two rows; those up to the one under the pointer or the focus lit,
`.foli-table-square-on`, the size shown above them; the arrow keys move in the grid, down from
its last row to the entries; a press, or a drag let go over a square, inserts that table, one undo
step), then Insert table…, insert row
above or below, insert column left or right, delete rows, columns or the table, merge cells,
split cell. An item that cannot apply at the selection is `aria-disabled` (still focusable);
arrow keys, Home and End move, Enter runs, Escape closes back to the button. Insert table… opens
a dialog under the toolbar (`.foli-table-dialog`, `role="dialog"`, "Insert table"): Rows (1 to
1000) and Columns (1 to 63), Insert (Enter), Cancel (Escape). A number out of range marks its
field (`aria-invalid`) with an announced message, as does a caret where no table can go. Insert
closes it and calls `onClickCommand` (the focus goes to the document, where the table is);
Cancel returns the focus to the Table button. A change to the document or the selection closes
it, and only one of the link and insert table dialogs is open at a time.

| Prop                | Type                           | Default               | Notes                                                                                                                                                                                 |
| ------------------- | ------------------------------ | --------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `editor`            | `Editor`                       | context               |                                                                                                                                                                                       |
| `disabled`          | `boolean`                      | `false`               | Pass it whenever the canvas is `readOnly`.                                                                                                                                            |
| `commentOnly`       | `boolean`                      | `false`               | Every item off but the comments' own, Copy, Find, Select, Bookmark, Word Count, Show changes as, previous and next change, Navigate, the navigation pane, the ruler and field codes.  |
| `onlyOwnComments`   | `boolean`                      | `false`               | Delete comment is on for the comments of the editor's `author` only (always so with `commentOnly`; `FoliEditor` passes its own).                                                      |
| `compare`           | `ToolbarCompare`               | —                     | Opens the other document for Review ▸ Compare and Combine and shows the result (49.5, 56.3); without it there is neither.                                                             |
| `themes`            | `readonly NamedTheme[]`        | —                     | Themes that Design ▸ Themes, Colors and Fonts list before Foli's own, by the names given: an organization's, or a file's (`packageTheme`) (55.3).                                     |
| `onSetAsDefault`    | `(look: DocumentLook) => void` | —                     | Design ▸ Set as Default: gets the document's look for the app to keep and give to new documents (`withDocumentLook`). Foli stores nothing; without it there is no such button (55.4). |
| `onClickCommand`    | `() => void`                   | —                     | After a click ran a command (`FoliEditor` focuses its canvas here).                                                                                                                   |
| `label`             | `string`                       | `"Formatting"`        | Accessible name.                                                                                                                                                                      |
| `comments`          | `boolean`                      | `false`               | Show New comment (only with a comments pane; `FoliEditor` passes it).                                                                                                                 |
| `upload`            | `(file) => Promise<…>`         | —                     | Where Picture… puts an inserted image file (`FoliEditor` passes its own).                                                                                                             |
| `items`             | `ToolbarGroups`                | `defaultToolbarItems` | The items, in groups (a separator between groups).                                                                                                                                    |
| `tabs`              | `readonly ToolbarTab[]`        | —                     | Tabs over the toolbar, each with its groups of items, in place of `items` ([Toolbar tabs](#toolbar-tabs)).                                                                            |
| `tab`, `defaultTab` | `string`                       | the first tab         | The tab shown, by key: `tab` when the app decides, `defaultTab` only at first.                                                                                                        |
| `onTabChange`       | `(key: string) => void`        | —                     | Someone picked another tab.                                                                                                                                                           |
| `overflow`          | `"wrap" \| "menu"`             | `"wrap"`              | What happens to items that do not fit: more rows, or one row and a More panel ([Overflow](#toolbar-overflow)).                                                                        |
| `messages`          | `ToolbarMessages`              | English               | The toolbar's strings in another language, each by its English text ([Toolbar messages](#toolbar-messages)).                                                                          |
| `className`         | `string`                       | —                     | Added to `.foli-toolbar`.                                                                                                                                                             |

#### Toolbar items

The built-in items are exported by name in `toolbarItems` (`ToolbarItemName`: `style`, `font`,
`size`, `bold`, `italic`, `underline`, `strike`, `link`, `textColor`, `highlight`, `alignStart`,
`alignCenter`, `alignEnd`, `alignJustify`, `lineSpacing`, `bulletList`, `orderedList`, `outdent`,
`indent`, `newComment`, `trackChanges`, `reviewView`, `previousChange`, `nextChange`,
`acceptChange`, `rejectChange`, `acceptAll`, `rejectAll`, `undo`, `redo`, `table`, `tableStyle`,
`cellShading`, `picture`, `pageBreak`, `horizontalRule`, `section`, `headerFooter`, `fields`, `navigate`, `notes`,
`controls`), and the default toolbar is `defaultToolbarItems`, groups of them. Since 1.9 more
built-ins, menus' entries as buttons of their own for the ribbon, are in `toolbarItems` and not
in the default toolbar: `multilevelList` (Word's Multilevel List menu, [Lists](components/toolbar.md#lists));
the Table menu's `rowAbove`, `rowBelow`, `columnLeft`, `columnRight`,
`deleteRows`, `deleteColumns`, `deleteTable`, `mergeCells`, `splitCell`, since 53 `splitCells`, `splitTable`,
`insertCells`, `deleteCells`, `sort`, `formula`, `textToTable`, `tableToText`, `selectTable`, `gridlines`, `drawTable`,
`eraser`, `tableRowHeight`, `tableColumnWidth`; `columnWidth` (its
dialog), `headerRow` (a toggle); `pageSetup`, `controlProperties`, `noteOptions` and
`crossReference` (their dialogs); `paragraphSettings` (Word's Paragraph dialog, the
launcher of `wordRibbonTabs`' Paragraph groups on Home and Layout, 1.11) and `fontSettings` (the
Font dialog, the Font group's launcher on Home); Word's Layout tab (1.11): the menus `margins`
(Normal, Narrow, Moderate, Wide, Mirrored, Custom margins… to Page setup; Mirrored sets
Word's inside 1.25" and outside 1" and mirrors the margins, the others turn that off, each one
undo step), `orientation` (Portrait,
Landscape: the page's sides swap), `pageSize` (Letter, Legal, A3, A4, A5, Executive, More paper
sizes…), `columns` (One, Two, Three, Left, Right, More columns…) and `breaks` (Page, Column,
Text wrapping, the four section breaks, Remove section break), the page menus' entries checked
where the caret's section already has them; set columns of unequal widths are scaled to the new
text width when the page or its margins change and set with `setSectionSetup` (one undo step, tracked as page
setup is); and the boxes `indentLeft`, `indentRight`, `spaceBefore`, `spaceAfter` (custom items:
the selected paragraphs' value, blank when they differ; Enter sets it, ArrowUp and ArrowDown
step a tenth of an inch or 6 pt, Escape or leaving the box puts it back), which `wordRibbonTabs`' Layout
tab has in its Page Setup and Paragraph groups in place of the Section menu; `footnote`, `endnote` and `goToNote` (as the Notes menu: the
caret goes into the note); `tableOfContents`, `updateFields`, `pageNumber`, `date` and
`fieldCodes` (a toggle), as the Fields menu; Word's Design tab: `themes`, `styleSets`, `themeColors`,
`themeFonts` and `documentSpacing` (Phase 55: menus of Foli's own sets, each entry with a sample, shown on
the pages while the pointer or the arrow keys rest on it; Customize Colors… and Customize Fonts… are
dialogs) and `setAsDefault` (with `onSetAsDefault` only); (Phase 32) `pageColor` (a color
menu: No Color and the theme's colors, More colors…; `setPageColor`) and `pageBorders` (Word's
Page Borders dialog: None, Box or Custom; the line's style, color and width; which sides; Apply
to the whole document, this section, its first page only or all but its first page; measured
from the page's edge or the text, one distance for every side), Layout's Page Setup group (32.5): `lineNumbers` (a menu for the caret's section: None,
Continuous, Restart each page, Restart each section, checked as the section has them; Suppress
for current paragraph, a toggle; Line numbering options…, Word's dialog: on or off, Start at,
From text, Auto or a length, Count by, the restart; all through `setSectionSetup({ lineNumbers
})`, one undo step, tracked as page setup), drawn in the left margin of each page by the view
and `renderDocument`. Home's Paragraph group (32.4): `shading` (a color menu: None and the theme's colors, a clear
fill) and `borders` (a menu: Bottom, Top, Left and Right border, checked where the selection has
them (every selected paragraph shows them, its style's included), No border, All borders,
Outside borders, Inside horizontal border (each checked the same way), Horizontal line,
Borders and Shading…, Word's dialog for the paragraphs' borders and shading: None, Box or
Custom, the line, the sides and the one between paragraphs, the fill, its pattern and pattern
color); and `watermark` (a menu: Word's diagonal Confidential, Do not
copy, Draft, Sample, ASAP and Urgent, checked when the caret's page shows it; Custom watermark…,
Word's Printed Watermark dialog: none, a picture with its scale and washout through `upload`, or
a text with its font, size, color, transparency and layout; Remove watermark), which
`wordRibbonTabs`' Design tab has in its Page Background group; `navigationPane` (the outline of
`FoliNavigation`); `rotateLeft` and `rotateRight` (a selected picture, a quarter turn; not while
tracking). Since Phase 52: `autoFormat` (a menu of its rules, each on or off; shown only with the plugin).
Since Phase 49: `paste` (through the Clipboard API; its menu in the ribbon: the four looks and
Paste Special…), `cut`, `copy`, `find`, `replace`, `selectMenu` (Select all, Find objects, Find text with similar formatting), `bookmark` (Go to's Bookmarks),
`header`, `footer` (each its own menu), `updateTable` (the tables of contents), `updateFigures`,
`wordCount` (the status bar's dialog), `deleteComment`, `previousComment`, `nextComment`,
`resolveComment` (a toggle), `showComments` (a toggle: `toggleCommentsPane`), `compare`,
`cellTopLeft` … `cellBottomRight` (the nine places of a cell's text, toggles), `tableDelete` (a menu),
`altText` (a picture's, a dialog) and `rotate` (a menu). Those the toolbar runs with the pages or a story (`footnote`, `endnote`, `goToNote`,
`tableOfContents`, `updateFields`, `pageNumber`, `navigationPane`) do so only from the toolbar,
a copy included: their `command` is what applies without it. `items` (or
`FoliEditor`'s `toolbar`) takes groups of items to add, remove, reorder and regroup them; an
empty group is left out, and New comment shows only with `comments`. An item's `key` is its
class, `foli-toolbar-<key>` (the alignments' keys are `align-start`, `align-center`, `align-end`,
`align-justify`). Groups are compared item by item, so an inline `items` array of the same items
costs nothing; two items with one `key` log a warning unless `process.env.NODE_ENV` is `"production"` at run time. The
built-in menus (`table`, `section`, `headerFooter`, `fields`, `navigate`, `notes`, `controls`) are
typed `ToolbarMenu`, the boxes (`style`, `font`, `size`, `lineSpacing`, `reviewView`, `tableStyle`)
`ToolbarSelect`, the color menus (`textColor`, `highlight`, `cellShading`) `ToolbarColorMenu`, the
other built-ins `ToolbarButton`.

An app's item is a `ToolbarItem`: a `ToolbarButton` (with `command`), a `ToolbarMenu` (with
`actions`), a `ToolbarSelect` (a box, with `select`), a `ToolbarColorMenu` (with `colors`), a
`ToolbarDialog` (with `dialog`) or a `ToolbarCustom` (with `render`). An item has one of these
fields, not two. A button or a dialog item with a `menu` (`ToolbarSplitMenu`: `label?`, `actions`,
`enabled?`), or a color menu with `colors.press`, is drawn in two halves, as Word's split buttons:
the arrow is a button of its own (key `<key>-menu`).

- `key`: unique in the toolbar. `label`: the tooltip, and the accessible name when `icon` is
  given. `text`: the visible text and accessible name (default `label`). `icon`: a `ReactNode`
  shown instead of the text.
- `command: Command`: what a press runs, on the editor of the story open on its page, else the
  body's. Enabled by its dry run (`editor.can(command)`) after every transaction, unless
  `enabled(state, editor)` says otherwise (keep either cheap). A box or a color menu is
  enabled unless its `enabled` says no: its `pick` is not dry-run. So are a dialog button
  and an app's own control.
- `pressed(state, editor)`: a toggle (`aria-pressed`).
- `actions`: a menu button instead, its entries `ToolbarAction`s (`{ key, label, command,
  checked? }`, a `menuitemcheckbox` with `checked(state, editor)`), or a function of the body's
  editor making them. Each entry is dry-run when the menu opens; `aria-disabled` when it cannot
  apply. A menu without entries is disabled and does not open. A
  built-in menu takes more entries through its own `actions` (a list for Table, Section and
  Controls, a function of the editor for Header, Fields, Navigate and Notes):
  `const fields = toolbarItems.fields.actions as (editor: Editor) => readonly ToolbarAction[]`,
  then `{ ...toolbarItems.fields, actions: (editor) => [...fields(editor), mine] }`.

App items behave as the built-in buttons: one tab stop for the whole toolbar, the focus visible,
a click keeps the document's focus and selection and calls `onClickCommand`, Enter or Space keeps
the focus on the item, ArrowDown opens a menu. A copy of a built-in item with another `label`,
`text` or `icon` does what the built-in does.

- `select: { options(state), value(state), pick(value) }`: a box (a `select`, as Font).
  `options` gives its `ToolbarOption`s (`{ value, label }`) for the state now (it runs after every transaction: keep it cheap),
  `value` the one shown (null or "": a blank entry; one that is not offered shows itself),
  `pick` the command a choice runs. `label` is its accessible name.
- `colors: { options, value(state), pick(color, theme?) }`: a color menu button (as Text color).
  `options` are `ToolbarColor`s (`{ name, color, shade?, theme? }`, `theme` the color of the document's
  theme it is, `{ color, tint?, shade? }`, given to `pick`; `color` a lowercase `#rrggbb`, or
  null for the entry that removes it; `shade` a percent, lighter above 0, darker below, that the
  swatch's name says: "Accent 1, Lighter 80%"), or a function of the state giving them (the
  built-ins' grid follows the document's theme), `value` the color at the selection (checked in
  the menu, shown on the button), `pick` the command a choice runs. `columns: n` shows the
  colors as swatches in a grid n wide, under the null entry, each named by its tooltip and
  accessible name (the built-ins: 10, Highlight 5); without it, a list of named rows. `custom:
  true` adds a last entry, "More
  colors…", that opens the browser's color field (an `input type="color"` kept out of sight,
  `.foli-toolbar-color-input`, opened on the color at the selection): `pick` then gets the
  color chosen, any `#rrggbb`, when the field says it changed (`change`), for the selection
  the field opened on. What that field looks like, and when it says so, is the browser's: on
  closing it, or while the user still drags in it, each time an undo step; never for the color
  it opened on.
- A built-in box or color menu with other entries is a copy:
  `{ ...toolbarItems.textColor, colors: { ...toolbarItems.textColor.colors, options: mine } }`,
  `{ ...toolbarItems.font, select: { ...toolbarItems.font.select, options: () => myFonts } }`.
  The copy keeps the built-in's grid (`columns`) and "More colors…" (`custom`); for a list of
  named rows add `columns: undefined, custom: false`. The built-ins' `options` is a function of
  the state: call it (`options(state)`) to extend their palette. A text color
  goes into the document as it is; one with a `theme` follows the document's theme; a
  highlight outside Word's is written as shading. Keep text colors readable on white (4.5:1).

Since 1.1 `toolbarItems` types its six boxes and three color menus as `ToolbarSelect` and
`ToolbarColorMenu` (1.0 typed them `ToolbarButton`, with a `command` they never had). Types only:
code that annotates one of them as `ToolbarButton` names the new type, or `ToolbarItem`.

- `dialog({ editor, close })`: a button that opens the app's dialog under the toolbar, as
  Picture… does. The toolbar renders a `role="dialog"` named by `label`
  (`.foli-toolbar-dialog.foli-toolbar-<key>-dialog`, styled as the built-in dialogs) around
  what `dialog` returns, moves the focus to its first field or button (to the dialog itself
  when it has none), and closes it on Escape (unless the content prevented the key's default) (the focus back on its button), when
  the toolbar is disabled, when another dialog of the toolbar opens, and when its item leaves
  the toolbar. `close(applied)` closes it (and does nothing once it is closed): with `applied` the toolbar calls `onClickCommand` (`FoliEditor` focuses the
  document), otherwise the focus goes back to the button. It stays open while the document
  or the selection changes: close it yourself if it is about a place. `dialog` runs as a
  component's body, so it may use hooks; `editor` is the story's or the body's, as for
  commands. `pressed(state, editor)` makes the button a toggle.
- `render({ editor, disabled, tabIndex, ref, onFocus })`: the app's own control in the toolbar
  (a field, a slider, a button with its own popover). Put `ref`, `tabIndex` and `onFocus` on
  its one focusable element (required: without it the toolbar's tab stop can land on nothing;
  on a DOM element, or a component that passes them on, since React 18 gives a function
  component no `ref`): the toolbar then keeps its single tab stop and its arrow keys
  reach the control. `label` is not shown: the control names itself. `disabled` is the toolbar's, or the item's `enabled` saying no: show it
  with `aria-disabled` and keep the element focusable. ArrowLeft, ArrowRight, Home and End are
  the toolbar's: a control that needs them (a text field) stops their propagation. `render`
  runs as a component's body (hooks such as `useEditorState` are fine), again when the
  toolbar renders, not on every transaction. Nothing else is done for it: a click takes the
  focus from the document unless the control prevents it on `mousedown`.

- `dialog: "link" | "picture" | "insertTable" | "pageSetup" | "crossReference" |
  "controlProperties" | "noteOptions" | "columnWidth" | "paragraph" | "font" | "tabs"` and the rest of `ToolbarDialogName`
  (a list's: `"bullet"`, `"numberFormat"`, `"multilevelList"`, `"listIndents"`, `"numberingValue"`; a table's, 53: `"sort"`, `"textToTable"`, `"tableToText"`, `"splitCells"`, `"insertCells"`, `"deleteCells"`, `"formula"`): the button opens that dialog of
  the toolbar's own, as its built-in item or menu entry does (`"link"` as Mod-K does); a
  dialog closed without applying gives the focus back to the button (the link dialog, to where
  it was), one that applied calls `onClickCommand`. Without `enabled` it is enabled where the
  dialog applies: link, where a link can be; picture, on a selected picture, or in a paragraph
  with `upload`; insert table, with the caret in a paragraph; control properties, on a content
  control; page setup and note options, in a Word document; cross-reference, where a field can
  be inserted (with no heading or bookmark to refer to, the button opens nothing). What the
  dialogs contain is theirs.

#### Toolbar tabs

`tabs` (or `FoliEditor`'s `toolbar`) puts tabs over the toolbar, as Word's ribbon: each
`ToolbarTab` is `{ key, label, items }`, `items` being groups as above, and the toolbar shows the
selected tab's items (the first tab at first; the tab picked stays while it is among the tabs).
`defaultToolbarTabs` has every built-in item once in Home, Insert, Layout and Review:

```tsx
import { defaultToolbarTabs, FoliEditor } from "@folijs/react";

<FoliEditor toolbar={[...defaultToolbarTabs, { key: "acme", label: "Acme", items: [[mine]] }]} />;
```

With tabs the toolbar is inside a `.foli-ribbon` element, which then takes `className` (the
toolbar itself does not): a WAI-ARIA tab list (`.foli-ribbon-tabs`, `role="tablist"`, named by
`label` as the toolbar is) of `role="tab"` buttons (`.foli-ribbon-tab.foli-ribbon-tab-<key>`),
over a `role="tabpanel"` (`.foli-ribbon-panel`) named by its tab, which holds the toolbar (a tab
whose items all are left out has an empty one, and its panel is then the tab stop). One tab stop for the tabs:
ArrowLeft, ArrowRight, Home and End move between them and show each (the arrows wrap); Tab goes on
into the toolbar. A click on a tab keeps the document's focus and selection. Changing tab closes
the last tab's open menu and any dialog of the toolbar. Mod-K's link dialog opens on any tab, also one
without the Link item. An item's `key` is unique within its tab; the same item may be in two tabs.
An empty `tabs` shows `items`.

- `tab` and `onTabChange(key)`: the app says which tab shows. With `tab`, a pick (a click, the
  arrow keys) only calls `onTabChange`; the tab changes when `tab` does (an app that keeps it
  leaves the focus on the tab picked, which the arrow keys go on from). Whenever another tab
  shows, the last one's open menu and dialogs close. A key that is not among
  the tabs shown gives the first one. Without `tab`, `defaultTab` is the one shown at first.
- `visible(state, editor)` on a tab: it shows only while this says so (Word's Table tab:
  `visible: (state) => inTable(state)` with a check of the app's; `editor` is the story's or
  the body's, as for an item's `enabled`). It runs after every transaction: keep it cheap. A
  tab that comes is not selected for the user (unless it is the `tab` or `defaultTab`); when
  the selected one goes, the first tab shows, without `onTabChange`, and the one that went
  comes back selected unless another was picked meanwhile (the first one included). If the
  focus was on what went, the selected tab takes it.
- A group is an array of items, or a `ToolbarGroup` `{ label, items }`: a `role="group"` named by
  `label` (`.foli-toolbar-group`), its items in `.foli-toolbar-group-items` and the caption under
  them (`.foli-toolbar-group-label`). In `items` and in a tab's `items` alike
  (`ToolbarGroups`).

#### Word ribbon

`wordRibbonTabs` (1.9) is Word's ribbon made of the built-in items, since Phase 49 in Word's tabs,
groups and order ([the list](components/toolbar.md#words-ribbon)):
Home (Undo, Clipboard, Font, Paragraph, Styles, Editing), Insert (Pages, Tables, Illustrations,
Links, Comments, Header & Footer, Text, Symbols), Design (Page Background), Layout (Page Setup,
Paragraph, Arrange), References (Table of Contents, Footnotes, Captions), Review (Proofing, Language,
Comments, Markup, Tracking, Compare: with `compare` only), View (Views: `readMode`,
`printLayout`, `webLayout`, `outlineView`, toggles of the editor's `viewLayout`; Immersive:
`focusMode`, `fullScreen`, the browser's full screen; Show; Zoom: `zoom100`, `onePage`,
`multiplePages`, the pages side by side, `pageWidth`, which set the toolbar's `zoom`: 37.6) and Help
(`keyboardShortcuts`, 39.2), each group captioned; then the tabs of the selection: Table Design (Table Style Options: six toggles,
`toolbarItems.styleHeaderRow`, `totalRow`, `bandedRows`, `firstColumn`, `lastColumn`,
`bandedColumns`; Borders: `toolbarItems.tablePen`, Word's Line Style, Line Weight and Pen
Color boxes, choosing one picking up the Border Painter, `cellBorders`, the Borders menu with
its checked entries, and `borderPainter`, a toggle, Escape putting it down; Table Styles: `toolbarItems.tableStyleGallery`, a listbox of the document's own
table styles and Word's 105, each drawn on a five by five sample with the table's options, named
as Word names it, "Grid Table 4 - Accent 1", Up and Down to move, Enter or a click to apply,
Alt+Down or its arrow to show them all; Shading) and Table Layout (since 53 Select, View Gridlines, Draw Table, Eraser, Split Cells, Split Table, the Height and Width boxes, Sort, Convert to Text and Formula too: [the list](components/toolbar.md#table-layout); Properties, the toolbar's
`"tableProperties"` dialog: Word's Table Properties, its Table, Row, Column and Cell tabs, a value
out of range marked and said with the focus on it; Rows & Columns: Delete's menu, then the
inserts; Cell Size: `toolbarItems.autoFit`, a menu of
AutoFit Contents, AutoFit Window and Fixed Column Width, `distributeRows`, `distributeColumns`;
Alignment: the nine places, `textDirection`, Word's three directions in turn, and `cellMargins`, the
`"tableOptions"` dialog: default cell margins, spacing between cells, automatic resizing;
Repeat Header Rows in its Data group) while it is in a table
(`selectionInTable(state)`), Picture Format while a picture is selected (`selectedPicture` of
`@folijs/core`). An item is in more than one tab where Word has it so (New comment,
cross-reference, the Arrange group). `developerTab` (content controls and their properties, field
codes) is apart, off as Word's is: an app adds it before Help.

```tsx
import { FoliEditor, wordRibbonTabs } from "@folijs/react";

<FoliEditor toolbar={wordRibbonTabs} />;
```

- Styles gallery (1.11): Home's Styles group is `toolbarItems.styleGallery`, Word's gallery: a
  `listbox` of the document's Quick Styles, paragraphs' and text's, each drawn in its own font, size
  (9 to 16 pt), color, weight and slant; a right click or Shift+F10 opens a style's menu; Up, Down, Home and End move, Enter or a click
  applies, Alt+Down or the arrow at its end shows them all (Escape folds it). The style box
  (`toolbarItems.style`) stays for the one-row toolbar. Home's Font and Paragraph groups are in
  two rows, as Word's: `wrapBefore` on a `ToolbarGroup` (an item's key) starts the second row.
- Icons (1.11): the ribbon draws an SVG icon for each built-in item but the boxes, from
  `toolbarIcons` (by the item's `key`; Lucide's shapes, ISC, `LICENSE-lucide` in the package).
  The formatting buttons, Undo and Redo show the icon alone (their label names them); the others
  are `size: "medium"`; the large ones keep `"large"`. `toolbarItems` and `defaultToolbarTabs`
  are unchanged (letters and text): give an item of yours an icon with
  `{ ...toolbarItems.bold, icon: toolbarIcons.bold }`. Each is a 16 px `<svg
  class="foli-toolbar-icon">` in `currentColor` (28 px in a large button).

- `size: "large"` on an item (a button, a menu, a color menu or a dialog button; not a box or
  an app's control) draws it as Word's large buttons (`.foli-toolbar-large`): the group's
  height, its `icon` (if it has one, `.foli-toolbar-large-icon`) over its text, which is then
  its accessible name. `wordRibbonTabs` has copies of Table, Picture, Table of contents,
  Footnote, New comment, Track changes, Accept and Reject at that size. `size: "medium"` (1.11)
  draws Word's small buttons with a label: its `icon` beside its text, which names it
  (`.foli-toolbar-medium`, `.foli-toolbar-medium-icon`, `.foli-toolbar-medium-text`); without an
  icon it is an ordinary button.
- In a captioned group that is not two rows (`wrapBefore`), the buttons that are not large (and
  their menus) stack as Word's: three to a column, 20 px high, beside what takes the group's
  height (large buttons, galleries, boxes and selects, each a column of its own).
- `launcher` on a `ToolbarGroup`: an item shown as Word's dialog launcher, a small button in the
  caption's corner (`.foli-toolbar-launcher`, in `.foli-toolbar-group-foot` with the caption),
  named by its `label`; for the arrow keys and the More panel it is the group's last item.
  `wordRibbonTabs` has Page setup on Layout's Page Setup and Note options on Footnotes. The
  dialogs the launchers open (Font, Paragraph, Page setup, Note options, Layout's Size…) are
  cards over the document under the launcher's group (`.foli-dialog-card`): the launcher pressed
  again closes its card, as does a press outside it (Page setup, Note options and Layout keep OK
  and Cancel: a press outside is Cancel).
- `collapsed`, `defaultCollapsed` and `onCollapsedChange(collapsed)` on the toolbar: a ribbon
  that shows its tabs only (`.foli-ribbon-collapsed`; the panel is `hidden`). A click on a tab,
  or Enter, Space or ArrowDown on it, shows its panel over the document
  (`.foli-ribbon-floating`; ArrowDown moves the focus into it); a command run from it with a
  click, Escape, a press outside the ribbon and its dialogs, or the focus leaving it puts it
  away. A double-click on a tab, Ctrl+F1 and the button at the end of the tabs
  (`.foli-ribbon-collapse`, "Collapse the ribbon" or "Pin the ribbon", `aria-expanded`)
  collapse or pin it. With `collapsed` the app decides: those only call `onCollapsedChange`.
  Without tabs these do nothing.
- With `overflow: "menu"`, a row too narrow first draws its large and medium buttons small (the
  icon alone, named by its `label`), a group at a time from the end of the row, while that
  narrows the row, then puts whole groups under More (groups with a `shrink` first, by its number:
  each small and then folded before the next one's turn, 49.8; `wordRibbonTabs` has Word's turns); a wider row draws them as they were again
  (measured again at each width, not while typing). A large button with text and no icon is
  often narrower than its small form (its text wraps): it then stays large.
- `keyTips` (default true; with tabs): Word's KeyTips. Alt pressed and released alone, with the
  focus in the ribbon or in the document (an editable element of the page, or none; a
  read-only document is not editable, so only the ribbon's own focus counts there; the first
  ribbon mounted's when the focus is not in one), shows a letter under
  each tab (`.foli-keytips`, `.foli-keytip`, `aria-hidden`); a tab's letter shows that tab
  (over the document when collapsed) with a letter under each of its items; an item's letter
  presses it (a box takes the focus; an item in the More panel opens it first). Escape steps
  back; any other key, a press, or the window losing the focus puts them away. A tab's letter is
  its `keyTip` (one to three letters or digits), else Word's (Home H, Insert N, Layout P,
  References S, Review R, View W, Developer L, Table Design JT…), else
  the first free letter of its name; an item's is its `keyTip`, else the first free letter of
  its text (translated), else any free letter or digit. Of two letters, the first leaves only what
  starts with it (Alt H F P). A button in two halves opens its menu. The keys are caught before the
  document's, so the letter is not typed. `keyTips={false}` leaves Alt to the browser.
- `contextual: true` on a `ToolbarTab` draws it as a tab of the selection
  (`.foli-ribbon-tab-contextual`, in `--foli-ribbon-contextual`, apart from the tabs before
  it); give it a `visible` too. It is a tab as any other for the keyboard and screen readers.

#### Toolbar messages

`messages` gives the toolbar's strings in another language. A message's key is its English text,
as gettext does, and `toolbarMessages` lists them all (about 1100: items' names, tooltips and
letters, menu entries, colors, tabs, More, the dialogs' labels, buttons and messages, the
default `label` "Formatting", and the names Word shows in its own language: the built-in
paragraph styles, the table style gallery's styles and the shapes). `ToolbarMessages` types the object, so a key that is not a message
is a type error:

```tsx
import { FoliToolbar, type ToolbarMessages } from "@folijs/react";

const es: ToolbarMessages = {
  Bold: "Negrita",
  B: "N",
  Cancel: "Cancelar",
  "Enter a number of rows from 1 to {max}.": "Escribe un número de filas de 1 a {max}.",
};

<FoliToolbar messages={es} />;
```

- A message not given stays English. `{name}` in a message is a value the toolbar fills in: keep
  it in the translation.
- A label of an app's item, tab, group, menu entry or color, or an entry of an app's box, that
  is a message (a copy of a built-in item, `defaultToolbarTabs`) is translated too; any other is
  the app's own, shown as it is. The entries of the style, font, size, line spacing and table
  style boxes are not translated (they are the document's names, or numbers).
- One English text is one message wherever it is shown ("Insert" is the table dialog's button
  and the picture dialog's): a language that needs two words for it cannot have them.
- `toolbarItems` keeps its English labels: `messages` changes what the toolbar shows, not the
  items.
- A message added or reworded is named in the changelog; in 1.x none is removed (one the
  toolbar no longer shows stays in the list, so a typed translation keeps compiling).
  `pnpm check` fails when the list and the toolbar differ, or when the toolbar shows a literal
  string without `t(…)`. Not translated by it: the document's
  own names (its own styles, fonts, headings, bookmarks; Word's built-in style names are) and
  numbers. Each other component has its own list (`statusBarMessages`, `commentsMessages`,
  `navigationMessages`…); a `FoliLocale` gives them all at once ([Languages](#languages)).

#### Languages

(How-to: [the localisation guide](guides/localization.md).) Foli ships its components in
Spanish, Catalan, French, German, Italian and Portuguese (39.1), each a `FoliLocale` of its own
entry point: an app that does not import one does not load it.

```tsx
import { FoliEditor, wordRibbonTabs } from "@folijs/react";
import { es } from "@folijs/react/locales/es"; // or ca, fr, de, it, pt

<FoliEditor locale={es} toolbar={wordRibbonTabs} statusBar />;
```

- `FoliLocale` is `{ lang, messages }`: `lang` a BCP 47 tag (language names in Set Proofing
  Language and the status bar, dates and numbers in the File tab and Word Count), `messages`
  every component's strings in one object by their English text (`foliMessages` lists them all,
  `FoliMessage` types one). A shipped locale is a `CompleteLocale`: a message missing or extra is
  a type error, and a test checks each keeps its `{values}`.
- `FoliEditor`'s `locale` reaches every component it shows (toolbar and its dialogs, status bar,
  rulers, context menu, mini toolbar, File tab, print preview, outline, comments, find panel,
  canvas) and the ones in its `children`. An app composing the components itself wraps them in
  `<FoliLocaleProvider locale={es}>`. A component's own `messages` win over the locale's, so an
  app can change a few words: `toolbarProps={{ messages: { Bold: "Negreta" } }}`.
- KeyTips follow the translated names: a built-in item or tab whose name is translated takes a
  letter of the translation, not English Word's.
- An app's own language: `const gl: FoliLocale = { lang: "gl", messages: { … } }` (typed
  `CompleteLocale` to be told what is missing). Not translated: the view's own few strings (the
  date picker's OK, a list control's "No items", the header and footer areas' names for screen
  readers), and what goes into the document (a watermark's text stays "DRAFT", the names of the
  styles a command adds).
- Each component's root has the locale's `lang`, so a screen reader reads it in that language
  on a page in another. Without a locale the text is English and numbers and dates follow the
  browser, as before.

#### Toolbar overflow

`overflow="menu"` keeps the toolbar on one row (`.foli-toolbar-overflow`): the groups that do not
fit its width go, whole and in order, into a panel (`.foli-toolbar-more-panel`, a `role="group"`
named "More") under a More button at the row's end (`.foli-toolbar-more`, `aria-expanded`,
`aria-controls`). The toolbar measures its groups once, with all of them in the row, before the
browser first paints, and again when its groups change (they are rendered anew for it: an app's
control in them loses its own state, and the panel closes). When its width changes it counts
again from those measures, a frame later at most. It does not measure again when only an item's
own width changes (a box showing a longer value, a font that loads late).

- The arrow keys, Home and End go through every item as before: moving to one in the panel
  opens it, moving back out closes it. Escape in the panel closes it, the focus on More. More
  itself is not a stop of the arrow keys: it is the pointer's way in.
- A click on More opens and closes the panel; a click on an item in it acts on the document,
  which keeps the focus, and leaves the panel open; a press outside closes it (its open menu
  with it, and the focus goes to More if it was inside). It opens on a disabled toolbar too.
- A dialog of the toolbar opens where the panel is, so the panel closes for it; when the dialog
  closes, More takes the focus if the dialog's button is in the closed panel.
- With tabs, the selected tab's groups overflow the same way.
- Before any group goes under More, Word's group shrinking (39.6): the large buttons of the last
  groups are drawn small (icon only where they have one), one group at a time from the row's
  end; then, still too wide, a captioned group of two items or more, one of them wider than an
  icon (not Undo and Redo), becomes one large button (`.foli-toolbar-collapse`, the group's first
  icon and its caption, `aria-expanded`, `aria-controls`) that opens the group under it as it is,
  its own button sizes (`.foli-toolbar-collapsed-panel`, moved back inside the toolbar's width),
  again from the row's end. Each step is kept only if it narrowed the row; a group whose button
  would not is left open and the one before it tried. A collapsed group behaves as More: the
  arrow keys open it on their way through its items and close it on their way out, Escape in it
  closes it (the focus on its button), a press outside closes it, and so does a command run
  from it; on its button Enter, Space or ArrowDown open it on its first item and Left and Right
  go past it. Its button has a KeyTip of its own, a letter its tab's items leave free: it opens
  the group, the focus on its first item, with its items' letters only (as they are with it
  open), one of which presses its item; the arrow keys go on in it; Escape closes it, the focus
  on its button and its letter showing again; any other key, Alt or the window left closes it
  (42.15). The toolbar's tab stop stays on an item that shows. Groups under More are shown
  whole. A change of width measures again and closes an open group. Every tab of
  `wordRibbonTabs` fits at 1280, 1440 and 1920 px, in English and in German (the longest
  shipped translation).
- On the server, and until the first measure, every group is in the row (cut off, not wrapped).

### Hooks and provider

- `useFoliEditor({ initialContent?, plugins?, extensions?, author?, trackChanges?, reviewView? }): Editor`:
  creates an editor on the first render
  (`initialContent` of any version, migrated; default an empty document) and keeps it for the
  component's lifetime. Later option changes are
  ignored; other `plugins` or `extensions` than the first (compared element by element, so an
  inline array of the same plugins is no change) log one warning unless `process.env.NODE_ENV` is `"production"` at run time
  (read through `globalThis.process`: a bundle that defines no `process` keeps the warning):
  give the component a new `key` to create an editor with them. Throws
  `FoliDocumentError` for invalid content.
- `<FoliEditorProvider editor={editor}>`: makes `editor` the one the components and hooks
  below it use.
- `useCurrentEditor(): Editor`: the nearest provider's (or `FoliEditor`'s) editor. Throws
  outside one.
- `useEditorState(selector, { editor?, isEqual? })`: a slice of the state; the component
  re-renders only when it changes (`isEqual`, default `Object.is`). The selector
  `(state, editor) => T` runs after every transaction: keep it cheap.
- `useCommand(command, { editor? }): CommandState`: `{ enabled, run() }` for a button of the
  app's own: `enabled` is the command's dry run (`editor.can`), again after every transaction
  (the component re-renders when it changes); `run()` runs it and says whether it applied, e.g.
  `useCommand(toggleMark("bold"))`. Both act on the header, footer or note open on its page,
  else on `editor` (default: the context's), as the toolbar's items do. The answer is kept
  across renders with the same command: make the command outside the component (or memoize it).
- `useCommand(name, ...args): CommandState`: a named command of `editor.commands`, built-in or a
  plugin's (`PluginSpec.commands`), typed by `FoliCommands`, on the context's editor (or the
  story open): `useCommand("undo")`, `useCommand("toggleMark", "bold")`,
  `useCommand("insertMention", "u-1", "Ada")`. Kept across renders with the same name and
  arguments. Disabled while the editor has no command of that name (its plugin not added yet, as
  when the parent adds it in the same render, or taken away; it used to throw).

## `@folijs/core`

No DOM: runs in Node, workers and the browser.

### Documents

Documents are schema v5, Word's model with tables, pictures, stories, fields and content controls ([document-model.md](document-model.md)).

- `createDocument(content?, section?): FoliDocument`: a new document: `content` (schema v5;
  default: one empty paragraph) on A4 with 25.4 mm margins, with Normal, Heading 1–6, List
  Paragraph and Hyperlink styles, bullet and number definitions, in 11 pt Georgia with 1.5
  lines (the look a migrated 0.2.0 document has). `section` is in twips (`mmToTwips(mm)`) and
  merged over that page (`pageSize` and `margins` part by part). Not validated. (0.2.0's took
  v2 content and millimetre settings; to start from those, pass
  `{ schemaVersion: 2, settings, content }` to `parseDocument` or the editor.)
- `parseDocument(input: unknown, options?: ParseOptions): FoliDocument`: validates untrusted input (e.g. parsed JSON)
  and returns a copy in canonical form; a document saved by 0.1.0 to 0.5.0 is validated as
  such and migrated (`migrateToV3`, `migrateToV4`, `migrateToV5`). Throws `FoliDocumentError`, whose message
  names the place (`content.content[2].marks[0].type: …`) and says when a newer Foli saved the
  document; never drops content silently. `ParseOptions`: `extensions`, the custom node and
  mark types the document may hold ([below](#custom-nodes-and-marks)); a custom type none of them
  declares is kept as it is. `parseContent(json, { path?, fragment?, extensions? })` parses
  content alone into a `doc` node, with Word's table rules (`ContentOptions`: `ParseOptions` plus
  the path errors name and whether it is content to paste, which a table may end).
- `FoliDocument`: `{ schemaVersion: 5, section, defaults, styles, numbering, theme?, comments,
  resources?, stories?, controls?, settings?, content }` and its parts (`SectionJSON`, `StyleJSON`, `TablePropertiesJSON`,
  `RowPropertiesJSON`, `CellPropertiesJSON`, `TableConditionJSON`, `MeasureJSON`,
  `ResourceJSON`, `StoryJSON`, `ControlJSON`, `WordSettingsJSON`…), in Word's units (twips; EMU
  for pictures). `FoliDocumentV3` and `FoliDocumentV4`: schema 3 and 4 documents.
- `SCHEMA_VERSION` (5), `HIGHLIGHT_COLORS`, `JUSTIFICATIONS`, `TABLE_CONDITIONS`, the unit
  conversions (`twipsToMm`, `mmToTwips`, `twipsToPt`, `ptToTwips`, `twipsToPx`,
  `halfPointsToPt`, `TWIPS_PER_INCH`, `TWIPS_PER_POINT`). Internal: `schema` (the Word content
  schema; an editor's is `state.schema`), `checkSection`, `checkControl`, `RUN_PROPERTY_MARKS`.
- `isSafeHref(href)` and `isColor(color)`: the rules links and colors from outside a document
  must follow.
- `PAGE_SIZES` (`A4`, `Letter`), `DEFAULT_SETTINGS` and `DocumentSettings`: page geometry in
  millimetres, what `editor.settings` gives.
- Schema v2, kept to read 0.2.0 documents and pasted HTML: `FoliDocumentV2`, `parseContentV2`,
  `migrateToV3(document)`, and its JSON types (`DocJSON`, `ParagraphJSON`, `HeadingJSON`,
  `TextJSON`…, with `MARK_TYPES`, `SIMPLE_MARK_TYPES`, `HEADING_LEVELS`, `ALIGNMENTS`).

### Views

37.6: `focusModeOn(state)` and `setFocusMode(on | null)` (Word's Focus: `FoliEditor` hides its
toolbar, rulers and status bar and shows a Leave Focus button, Escape leaving too),
`pagesSideBySide(state)` and `setPagesSideBySide(on | null)` (View ▸ Zoom ▸ Multiple Pages:
`FoliCanvas` gets `foli-canvas-side-by-side`, the pages in rows), settings as the layout is.

37.4. `viewLayout(state): ViewLayout` (`"print" | "web" | "read" | "outline"`; the body's from a story's
editor) and `setViewLayout(layout): Command`: the layout the app shows the document in (Word's
View ▸ Views), a built-in plugin's state as the ruler's switch: no step, nothing to undo; false
when it already is. `FoliCanvas` follows it ([`<FoliCanvas>`](#folicanvas)).

### Outline

37.5. `outlineItems(state): OutlineItem[]` (the body's blocks in order: `pos`, `level` 1 to 9
for a heading, a heading style's level else the paragraph's outline level, null for body text,
`text`, `table`), `outlineLevelAt(state)` (the caret's paragraph's). Commands, Word's Outline
view's, one undo step each: `changeOutlineLevel(-1 | 1)` (Promote and Demote each selected
paragraph from its own level: a heading through Heading 1 to 9, Word's built-in styles added as
needed; a paragraph with a level of its own through its outline level; body text promoted takes
the level of the heading before it, and Demote leaves it); `demoteToBodyText` (the Normal style,
a direct outline level taken away); `moveOutlineItem(-1 | 1)` (the selected blocks, with every
block after a heading among them up to the next heading of its level or above, past their
neighbour: a heading of the first one's level with what that holds, else one block; Word moves
an expanded heading alone, here it always takes what it holds; not across a section's end, not
parting a comment's, bookmark's or field's range, nothing into or out of a field's result or a
block content control, not a footnote's or endnote's reference while tracking (both ends would
hold it), not where a table would follow a table or end the body; the selection, of any kind, moves with what it is in; never throws; while tracking, recorded as one move, Word's `w:moveFrom`/`w:moveTo`, unless all of it is one's own insertion or it holds a table).
`moveBlocks(from, to, at)` (43.8) moves the body's blocks between `from` and `to` (positions
between them) to `at`, with the same rules and record, crossing a section's end but not holding
one; `moveBlocksPlan(state, from, to, at)` says without moving why it refuses (`MoveRefused`:
`place`, `section`, `range`, `note`, `field`, `table`, `control`) or how tracking records it
(`move`, `deletion`, `none`). While tracking, a comment in the moved text is anchored at both
ends, the old end's anchors for a copy of it and its replies under new ids, as Word writes a
move (the outline's moves too); accepting or rejecting keeps one. `outlineItems`
is kept per body tree and styles (its items' `node` is the block itself; a tracked deletion's
text is left out).

### Document properties

37.3, schema 14. `documentProperties(state): DocumentPropertiesJSON` (empty when the document has
none; the body's from a story's editor too) and `setDocumentProperties(changes): Command`: each
given property set to its text, `""` or `null` taking it away, the others kept; one undo step,
never a tracked change; false where nothing changes or for a value the document cannot hold.
`DocumentPropertiesJSON`: `title`, `subject`, `creator` (Word's Author), `keywords`,
`description` (Word's Comments), `category`, `lastModifiedBy`, `created`, `modified` (ISO 8601),
as `docProps/core.xml` has them ([document-model.md](document-model.md#schema-v3-the-word-model)).

### HTML, Markdown and text export

37.1, [ADR-0020](decisions/ADR-0020-file-tab-exports-views.md). No DOM: they run in Node, a
worker or the browser. Each validates its input as `parseDocument` does and returns an
`ExportResult`: `{ content, dropped }`, `dropped` naming (`ExportLoss`, in a fixed order) what
the document held that the format cannot, empty when nothing was left out.

- `exportHtml(document, options?: HtmlExportOptions): ExportResult`: an HTML page. Headings
  `h1`–`h6` (Word's outline levels), paragraphs with their alignment, lists (`ul`, `ol` with the
  start and a letter or roman type; numbers no list can show, "1.2" or "(a)", as the paragraph's
  text), tables (header rows, `colspan`, `rowspan`), links (not unsafe ones) and bookmarks,
  bold, italic, underline, strikethrough, superscript, subscript, highlight, line breaks
  (a page break is one, and reported), pictures, footnotes and endnotes after the text,
  languages (42.7: `lang` on `html` the document's, on a paragraph or run its own where it
  differs, a run wholly East Asian or complex script its script's). `title` sets the `<title>` (default:
  the first heading); `changes: "shown"` writes tracked changes as `ins` and `del`.
- `exportMarkdown(document, options?: ExportOptions): ExportResult`: CommonMark with GitHub's
  tables, strikethrough and footnotes, no raw HTML. Headings, paragraphs, bullet and decimal
  lists nested by their indent, tables (the first row as the header), links, bold, italic,
  strikethrough, line breaks, pictures, notes (and comments) as footnotes.
- `exportText(document, options?: ExportOptions): ExportResult`: plain text, as Word's Plain
  Text: a line per paragraph and line break, list numbers as Word shows them, a table's cells
  parted by tabs, notes (and comments) after the text, `[1]` where each is.
- `ExportOptions`: `changes` (`"final"`, the default: as accepted; `"original"`: as rejected),
  `comments` (listed after the text, a reference where each is; default left out), `picture(key,
  resource)` (the URL a picture is shown from: the app's or a `data:` URL; default the
  resource's own `url` or `data`; `null` leaves it out), `extensions` (as `parseDocument`'s).
- In every format fields are their results, text boxes' and shapes' text comes after the
  paragraph they are in, equations are their characters, and headers, footers and page setup
  are left out.

### Custom nodes and marks

An app adds its own node and mark types to the Word schema with an `Extension` (ADR-0008):
`{ name, nodes?, marks?, plugins? }`, given to `createEditor({ extensions })`,
`parseDocument(document, { extensions })` and `exportDocx(document, package, { extensions })`.

- Type names have a namespace: `<namespace>:<name>`, lowercase letters, digits and `-`
  (`acme:mention`). A name without one, or declared twice, throws a `RangeError` when the editor
  is made. Word's types never have a colon.
- A node (`ExtensionNodeSpec`) is a leaf: inline (`inline: true`, group `inline`) or a block
  (group `block`); no `content`. Its `attrs` are as in `NodeSpec` (`validate` each), and
  `text(attrs)` is the text it stands for: plain text on the clipboard, what find matches, its
  text in `.docx`, how the view draws it without a node view. A mark is a `MarkSpec`.
- Stored as ordinary node and mark JSON by type name ([document-model.md](document-model.md#custom-nodes-and-marks)).
  Custom types never change `SCHEMA_VERSION`.
- **Without its extension** a custom type is never dropped: it loads as a foreign node
  (`foreignInline`, `foreignBlock`, drawn as its type in brackets, selected and deleted whole) or
  a foreign mark, its attributes checked only as plain JSON (64 KiB at most), and is saved back
  by `getDocument`, `parseDocument` and `exportDocx` as it was. Pasted into an editor that has the
  extension, it is the custom type again.
- Find matches a custom node's `text(attrs)` as one position; replace leaves it (`locked`).
  Inserting or deleting one while tracking is a tracked change, accepted or rejected as text is.
- Extensions' `plugins` run after `EditorOptions.plugins`, before the built-ins.
- `editor.extensions` is the list the editor was made with (its stories' editors have it too):
  how a view finds the view hooks of a `ViewExtension` ([`@folijs/view`](#view-extensions)).

### Formatting (internal)

This whole section is internal (`@folijs/core/internal`): the renderers and `.docx` use it.

- `new Resolver(document)`: a document's effective formatting, as Word computes it.
  `paragraph(attrs)` gives a paragraph's properties (`ParagraphFormat`) and the formatting of its
  text (`RunFormat`); `run(paragraphRun, marks)` a run's; `markers(paragraphs)` the list markers
  (`ListMarker`: text, suffix, formatting) of a document's paragraphs in order.
  `table(attrs)` gives a table's properties over its style's (`TableFormat`);
  `cell(table, row, cell, place)` a cell's (`CellFormat`: the table style's parts that apply,
  shading, borders, margins, vertical alignment; `place` is a `CellPlace`), and
  `paragraph(attrs, cellFormat)` a paragraph's in that cell. `tableConditions(look, place)`
  lists the table style's parts that apply to a cell.
  `formatNumber(n, format)` writes a number in a Word number format.

### Editor

`createEditor({ document?, plugins?, extensions?, author?, trackChanges?, reviewView?, protection? }): Editor`: a headless editor (state, commands, undo
history, change notifications) of a Word's model document (schema v5). The document is
validated and, when saved by 0.1.0 to 0.5.0, migrated (`parseDocument`; default:
`createDocument()`); `setDocument` behaves the same way. `editor.reconfigure({ plugins })` (24.5)
replaces the plugins it was made with and keeps the document, the selection, undo and the state of
the plugins in both lists (the same instance); its stories' editors and `commands` follow, and a
command name taken twice throws, changing nothing. `EditorDocument` is what both take:
`FoliDocument | FoliDocumentV2`. The editor keeps its styles, numbering and sections,
`getDocument()` returns a v5 document (a copy) and `settings` are its last section's page (`sectionSettings(section)`; Word's Letter page with
inch margins where the section leaves them out). The commands edit as Word does: Enter
leaves the section break and the paragraph's own attributes on the second paragraph, and at the
end of a paragraph whose style names a next style (a heading: Normal) starts that style;
`toggleMark` and `isMarkActive` for bold, italic, underline, strike, double strike, caps,
small caps and hidden act on what the text shows (turning bold off in a bold heading writes
"not bold"); Backspace and Delete step over bookmarks and comment ranges, and select a field,
content control or table before deleting it; joining paragraphs keeps the second one's section
break, and a paragraph left with nothing by a join or a deletion from its start is removed whole
(the next one keeps its properties, as in Word); typed text never takes a tracked-change mark (except its own `insertion` when tracking).

Tracked changes: `createEditor({ author?, trackChanges?, reviewView? })` (author default "Author"; tracking
off by default). Whether edits are tracked is the document's setting `settings.trackRevisions`
(schema 7, since 1.6): `setTrackChanges(on)` writes it (a step, kept out of undo, which other
editors receive); `trackChanges` holds while the document says nothing; an imported `.docx`
that tracks changes has it on. With tracking on, every
edit the editor dispatches is rebuilt as Word records it (`trackTransaction(state, tr)`): what it
removes stays with a `deletion` mark and what it adds gets an `insertion` mark (author, date,
Word's next free id; typing on joins the change next to it); a paragraph mark removed or
added is recorded on the paragraph (`revision.deletion` / `revision.insertion`); deleting one's
own insertion removes it for real. The caret goes before what Backspace deleted, after what
Delete deleted. Formatting is recorded as Word records it: a run's properties before its first
tracked change on a `formatChange` mark (`previous`: run property marks), a paragraph's on its
`formatChange` attribute (`previous`: its properties, without the mark's look); later changes
keep that record, and one's own insertions record none. An edit that would delete
or insert a block Foli does not model (an opaque block) is not made while tracking; tables are
tracked row by row. Undo and redo, transactions with
`addToHistory: false` and those with the `untracked` meta are not tracked; an edit that cannot
be recorded is not made. `editor.commands.setTrackChanges(on, author?)` (the
`setTrackChanges` command), `editor.trackingChanges`, `trackState(state)` (`{ on, author, view }`).

Review view: how the editor's views show changes, kept in its state (`createEditor({
reviewView })`, `editor.commands.setReviewView(view)`, `setReviewView`, `trackState(state).view`):
`ReviewView` is `"markup"` (inserted text underlined, deleted text struck through, in the
author's color, a bar beside changed paragraphs), `"simple"` (the text as if accepted, with the
bar, in the editor's view; `renderDocument` draws none) or `"final"` (as if accepted). Deleted
text is hidden, not removed, so positions and editing are unchanged; the caret never goes into
it, next and previous change skip it. While tracking, and wherever it is hidden, Backspace and
Delete step over deleted text.

Show Markup (56.1): `setShownMarkup(markup)` (`editor.commands.setShownMarkup`) sets what of the changes and comments
the views show, `trackState(state).markup`. `ShownMarkup`: `changes` (insertions and deletions), `formatting`,
`comments` (each on unless `false`), `hiddenAuthors` (a list of names) and `balloons` (`"inline"`, the default;
`"formatting"`; `"all"`). What is hidden is drawn as accepted. It is not in the document, the undo list, or what is sent
or exported. `acceptShownChanges` and `rejectShownChanges` are Word's Accept and Reject All Changes Shown: `false` while
nothing is hidden. `reviewList(state)` gives the Reviewing Pane's lines (`ReviewEntry`: `kind`, `story`, `part`, `ids`,
`author`, `date`, `from`, `to`) from every part of the document; what one person did in one go is one line.
`acceptEntries(entries)` and `rejectEntries(entries)` are commands on them: each settles its own line, also after
text typed before it moved it (a move at both ends; of a copy of an entry, the line of its first change nearest to its
`from`), `entryText(state, entry)` a line's text and
`changedProperties(state, entry)` what a formatting change changed.

Protection (56.4, [ADR-0032](decisions/ADR-0032-review-and-protection.md)): a document that Word's Restrict Editing protects is
edited only as it says. `documentProtection(state)` gives it (`{ kind, password, formatting }`; `kind` is `"readOnly"`,
`"comments"`, `"trackedChanges"` or `"forms"`; `password` is `"none"`, `"set"` or `"unknown"`, one only Word can check), or `null`;
`protectionOf(document)` reads it from a document. An edit it refuses changes nothing: `editor.run` and the commands return
`false`, and `onRefusedEdit(editor, listener)` calls `listener`. `createEditor({ protection: "ignore" })` does not follow it and
keeps it in the document. `protectionAllowsInput(state, from?, to?)` says whether the selection, or a range, takes typing.
`await protectDocument(editor, kind, password?)` starts it (`false` when the document is protected already, when another one
was opened while the password was hashed, or when the editor takes no such change).
`await unprotectDocument(editor, password?)` stops it: `"stopped"`, `"notProtected"`, `"wrongPassword"`, `"unknownPassword"` or
`"refused"` (another document was opened meanwhile, or the editor takes no such change).
Neither is undone, and starting empties the undo list. The password is hashed as Word hashes it and not kept. In a form,
`nextFormField` and `previousFormField` (Tab, Shift+Tab) go from field to field. It is a guard against slips, not access control.

Accessibility (56.6): `checkAccessibility(state)` gives Word's Check Accessibility's findings (`AccessibilityIssue`: `kind`,
`severity`, where it is, and what it is about) without changing anything. `fixAccessibility(editor, issue, fix?)` fixes one, in one undo
step: a table's header row, a heading's level, the text's color, and with `fix` the alt text (`alt`, or `decorative`) or the
document's `title`. It is `false` when the issue is not there any more, for a document whose protection refuses it, and for merged
cells, link texts and languages. `contrastRatio(a, b)` is WCAG's ratio of two `RRGGBB` colors.

Comments (not tracked changes; each its own undo step): `editor.commands.addComment(content,
{ author?, initials? })` comments the selection (its range around it, the reference mark after
it; at a caret, a point; select-all, the whole text), `replyToComment(id, content, options?)`
(a reply to a reply answers the thread), `editComment(id, content)`, `resolveComment(id, done =
true)` (the whole thread), `deleteComment(id)`
(its replies and anchors too; false for a comment anchored inside content kept verbatim, an
opaque block, which stays), `deleteAllComments()` (threads anchored there kept); the same as commands. `content` is text
(a paragraph per line) or schema v3 blocks; the author defaults to the editor's. A comment whose
reference mark an edit removes goes too, with its replies (a tracked deletion keeps it until
accepted). `commentAnchors(doc)` gives each comment's range and reference positions.
`commentMentions(comment)` lists the people a comment tags (`{ name, email }`, once each: `@`
text linked to `mailto:`), and `mentionText(person)` is that text node, for content written in
code.
Comment-only mode (1.10): `commentOnly()` is a plugin that refuses every local transaction
changing more than comments, so typing, paste, drop and other commands change nothing while
comments, replies, resolving, deleting and their undo work; received (collab) transactions pass.
`onlyCommentSteps(doc, steps, { author? })` is its check: each step a `CommentStep` or a
`ReplaceStep` in one textblock that inserts and removes only comment anchors (inserted ones
without a tracked change, for a comment the steps add; removed ones of a comment they delete).
With `author`, a comment added or deleted must be that author's (or a reply in a thread of
theirs added or deleted with it), and of others' comments only `done` may change
(`commentOnly({ author })` takes it too, `FoliEditor` passes its `author`). A read-only
`EditorView` lets comment changes through to the editor while `commentOnly()` is in the plugins
(undo and redo from the keyboard). Not access control: a server checks what it receives
(`authorize` below).
Accepting and rejecting (not tracked themselves; each its own undo step; undo takes them back):
`editor.commands.acceptChange()` / `rejectChange()` (the changes at the caret, the paragraph's
recorded formatting only when no other is there; in a selection, the selected part of each), `acceptAllChanges(author?)` / `rejectAllChanges(author?)`, `nextChange()` /
`previousChange()` (select the change after or before the selection); the same as commands
(`acceptChange`, `rejectChange`, `acceptAllChanges(author?)`, `rejectAllChanges(author?)`,
`nextChange`, `previousChange`; `acceptChangesById(ids)` and `rejectChangesById(ids)`, 1.7: the changes
with these `Change.id`s and only those, with a move's other end). Word's Review buttons, as
commands (the toolbar's, next release): `acceptChangeAndNext` / `rejectChangeAndNext` resolve
as `acceptChange` / `rejectChange` and select the next change in the same undo step (with none
at the caret, they go to the next one); `nextChangeWrapping` / `previousChangeWrapping` go on
from the first (last) change past the end. A transaction going to a change has the
`revealSelection` meta: the view scrolls to it with room around it. `trackedChanges(doc)` lists the changes (`Change`: `kind`,
`id`, `author`, `date`, `from`, `to`, `move`) in document order: runs with one change mark,
paragraph marks inserted or deleted (their closing token), paragraphs' recorded formatting,
tables', rows' and cells' (`tableFormatting`, 1.7; at a caret only when no other is there).
Accepting removes deleted content (a deleted paragraph mark joins the paragraph with the next,
keeping the first one's properties, or removes it whole when nothing of it is left) and drops records; rejecting removes inserted content (an
inserted paragraph mark joins it with the next, which keeps its own properties: the original
mark's), drops deletion records and restores recorded formatting. Both ends of a move go together.

Compare (42.13), Word's Review ▸ Compare: `compareDocuments(original, revised, { author,
date?, settings?, level? })` returns a `FoliDocument`: the revised one (its styles, settings and sections)
whose body, headers, footers, notes and text boxes show, as tracked changes in `author`'s name
(`date` default now), how they differ from the original's (56.3). `settings` are Word's options, each on unless it is
`false`: `case`, `whiteSpace`, `formatting`, `tables`, `headers`, `notes`, `textBoxes`, `fields`, `comments`; what is
not compared is as the revised document has it, unmarked. `level` is `"word"` (the default) or
`"character"`. Accepting them all gives the revised
document; rejecting them all gives the original's text, paragraphs and tables, without what
compare does not record (its section breaks, its paragraph marks' formatting, the bookmarks,
comment anchors and controls' ends in its deleted text: limitations.md). Both are compared as
if their own changes were accepted. `compareDocumentsAsync(original, revised, { …, signal? })` does it a little at a
time, so a page stays usable, and stops when `signal` is aborted.
`combineDocuments(original, revised, { …, formattingFrom? })` and `combineDocumentsAsync` are Word's Combine: the first
document with the tracked changes of both, each under its author's name and date; what differs untracked shows
as `author`'s. Of two formatting changes of one text, `formattingFrom` (`"original"`, the default, or `"revised"`) says whose stays.
The original's notes, text boxes and pictures the deleted
text refers to are kept, under keys of their own where the revised document uses theirs for
something else (a note, whenever the revised document has its key: one reference a note, as
Word reads it, 43.8); such a picture is not in the revised document's package, so `exportDocx` with
that package asks for its bytes (`ExportOptions.resource`). Paragraphs are matched by their text and style, a changed one compared word by word
(insertions, deletions; a run's or the paragraph's formatting as a formatting change); a
paragraph only in one is a whole paragraph inserted or deleted; a table of the same columns row
by row and cell by cell, else deleted and inserted. Pictures, equations, fields and other
objects are equal or deleted and inserted. The work is bounded (a diff's table of at most 4
million cells, 50 million in all; beyond, the paragraphs or words found once in both anchor
it, and what is left is deleted and inserted whole). Not a command: an app opens the result
(`editor.setDocument`).

Word formatting (these do not apply to a state without a v3 envelope). Run properties,
alignment and line spacing are written directly only where the styles do not already give the
value; space before and after and indents are always written. Built-in styles the document has
not used yet ("heading 1" to "heading 9", "List Paragraph", "Hyperlink") are added with Word's
definitions (the Word 2013 to 2019 template's) the first time they are applied, as Word does:

- Styles: `paragraphStyles(state)` (the document's paragraph styles, the default first, then
  Word's Heading 1 to 3 if missing), `paragraphStyleAt(state)`, `setParagraphStyle(id)` (an id
  the document has, or `Heading1`–`Heading9`, `ListParagraph`). `setBlockType("heading",
  { level })` uses the document's "heading N" style, `setBlockType("paragraph")` the default
  style.
- Styles themselves (Phase 50, ADR-0026), each command one undo step, none a tracked change (as in
  Word), refused in comment-only: `documentStyles(state)` lists the paragraph and character styles, Word's
  own that the document lacks included, as `StyleInfo` (`id`, `name`, `type`, `linked`, `basedOn`,
  `next`, `builtIn`, `isDefault`, `quick`, `priority`, `hidden`, `inDocument`); `usedStyles(state)`
  the ids that text names, stories included; `styleDefinition(state, id)` what one says itself
  (`StyleDefinition`: `name`, `basedOn`, `next`, `quick`, `paragraph`, `run`).
  `createStyle({ type: "paragraph" | "character" | "linked", name, … }, { apply? })`,
  `changeStyle(id, change, { from? })` (with `from`, the definition a dialog opened with, only what
  differs is written; a new `name` renames, the id stays), `deleteStyle(id)`.
  `styleProblem(state, id | null, change)` says why one of these would do nothing: `name-missing`,
  `name-invalid`, `name-taken`, `built-in`, `loop`, `wrong-base`, `unknown`, or null.
  From the selection: `styleFromSelection(state, type)` (what `createStyle` takes) and
  `updateStyleToSelection(id?)`. Applying: `applyStyle(id)` as Word does by the style's type and the
  selection, `setCharacterStyle(id | null)`, `characterStyleAt(state)`. What is applied:
  `formattingAt(state)` (`{ paragraph: { style, direct, several }, text: { style, direct, several } }`:
  `several` names what only some of the selection has; at a caret the text is its word) and
  `clearFormattingOf("paragraphStyle" | "paragraph" | "characterStyle" | "text")`.
  `openStyleDialog(id)` and `openDialog("style")` ask the toolbar for Modify Style and New Style
  (`requestedStyle(tr)` reads which); `toggleStylesPane`, `stylesPaneShown(state)`,
  `toggleFormattingPane` and `formattingPaneShown(state)` are the panes'. `@folijs/view`'s
  `paragraphPreview(state, text)` draws `text` as the first paragraph of `state` looks.
- The look of the whole document (Phase 55, [ADR-0031](decisions/ADR-0031-themes-and-style-sets.md)), each
  command one undo step, none a tracked change (as in Word), refused in comment-only:
  `setTheme({ colors?, fonts? })` changes the theme's colors (`dk1`, `lt1`, `dk2`, `lt2`, `accent1` to
  `accent6`, `hlink`, `folHlink`; RRGGBB) and fonts (`major` for headings, `minor` for text, each
  `latin`, `eastAsia`, `cs`), what is left out staying; `isThemeChange(change)` checks one from anywhere.
  `THEMES` are Foli's own (`NamedTheme`: `id`, `name`, `colors`, `fonts`): `setTheme(THEMES[0])`.
  `documentTheme(state)` is the document's, or what one without shows.
  `applyStyleSet(id)`, `STYLE_SETS`, `styleSetAt(state)`; `setDocumentSpacing({ before, after, lines })`
  (points, and lines as a multiple), `DOCUMENT_SPACINGS`, `documentSpacingAt(state)`.
  For an app's default look: `documentLook(state)` gives the theme, defaults and styles as JSON
  (`DocumentLook`), `withDocumentLook(document, look)` puts one on a new document.
  A color given with its link follows the theme: `setTextColor("#1f6e9c", { color: "accent1" })`,
  `setPageColor(color, theme)`, the `fillTheme`, `theme` and `textColorTheme` of `setShapeLook`,
  `gradientVariation(color, variation, angle, theme)`; without it, it is a color of its own.
- Counting: `countWords(state, { from?, to?, selection?, notes? })` is Word's Word Count without what only
  the pages know: `{ words, characters, charactersWithSpaces, paragraphs }` of the body (a range
  of it, the selection's ranges, or with its footnotes and endnotes, separators left out);
  deleted text, field codes, bookmarks and other markers are not counted. The whole body's count
  is kept by document.
- Text: `setFontFamily(name | null)`, `fontFamilyAt(state)`, `setFontSize(points | null)`,
  `fontSizeAt(state)` (the size applies to complex scripts too, as Word's size box does).
  Word's Font group (1.11): `toggleVerticalAlign("superscript" | "subscript")` and
  `verticalAlignAt(state)`; `stepFontSize(1 | -1)` (Grow Font, Shrink Font: each run one of
  Word's sizes up or down from its own, `nextFontSize(points, direction)`); `clearFormatting()`
  (Ctrl+Space: direct character formatting off, links, the character style and the language
  kept) and `clearFormatting({ all: true })` (Clear All Formatting: the character style and the
  language too and the default paragraph style; the highlight and list numbering stay, as in
  Word); `changeCase(kind)`
  (`"sentence"`, `"lower"`, `"upper"`, `"title"`, `"toggle"`, or `"cycle"`: lowercase →
  Capitalize Each Word → UPPERCASE; the word at a caret; each paragraph on its own, each run
  keeping its formatting; per selected cell in a cell selection; tracked as a deletion
  and an insertion while tracking, deleted text left as it is); `setUnderline(style | null)` and
  `underlineAt(state)` (`UNDERLINE_STYLES`). The ribbon has them in Home's Font group
  (`toolbarItems.superscript`, `subscript`, `growFont`, `shrinkFont`, `clearFormatting`,
  `changeCase`, `underlineStyle`; not in the default toolbar).
  `setTextColor` writes Word's color (null: "Automatic"); `setHighlight` writes one of Word's
  highlight colors (`HIGHLIGHT_HEX`) as a highlight and any other color as a plain shading fill;
  null removes the highlight and a plain fill (patterned shading stays).
- Formatting marks (1.11, built in): `toggleFormattingMarks` and `formattingMarksShown(state)`,
  Word's Show/Hide ¶, a setting of the editor (a story asks its body's), neither a change nor an
  undo step. While on, the view draws a mark over each space (·), non-breaking space (°), tab
  (→), line break (↵), page and column break and paragraph end (¶) of the pages near the
  screen, in `.foli-formatting-marks`: a layer of its own over the page (`aria-hidden`, no
  pointer events, colored by `--foli-formatting-marks`), so copying, find, export and screen
  readers meet the text as it is. Drawn again after each change, scroll and resize. The ribbon
  has `toolbarItems.formattingMarks` in Home's Paragraph group and View's Show group;
  `wordKeymap()` gives it Ctrl+Shift+8.
  `autoFormat()` (38.5) is Word's AutoFormat As You Type, opt-in beside `wordKeymap()`: lists
  from "1. ", "a) ", "* ", "- ", a border from "---" and Enter, curly quotes, © ® ™ €, dashes
  ([keyboard.md](keyboard.md#autoformat-as-you-type-autoformat-opt-in)); each change its own
  undo step after the typed character (history makes an appended transaction that sets
  `closeHistory` an event of its own). It reacts to transactions carrying `typedText` (the
  typed text, or `"\n"` for Enter), which the view sets on what the keyboard types through
  `beforeinput`; never on composition, paste or remote steps.
  Since Phase 52 `autoFormat({ off, onChange })`: the rules that are off (`AutoFormatRule`: `"lists"`,
  `"borders"`, `"quotes"`, `"symbols"`, `"dashes"`), and what to call when the user turns one off or on.
  `autoFormatted(state)` is its last change (`{ rule, from, to }`) while it can be taken back,
  `undoAutoFormat` takes it back and leaves what was typed since, `setAutoFormatRule(rule, on)` and
  `autoFormatRules(state)` set and read the rules, for every editor made with that plugin.
- The comments pane's switch (49.5, built in): `toggleCommentsPane` and `commentsPaneShown(state)`,
  shown at first and again with a comment made here; `FoliEditor` follows it. `commentAt(state)` is
  the id of the thread selected, else at the caret; `nextComment` and `previousComment` select the next open
  thread's text and go round.
- The ruler's switch (31.6, built in): `toggleRuler`, `setRulerShown(on)` and
  `rulerShown(state)`, Word's View tab's Ruler, a setting of the editor as formatting marks are
  (no change, no undo step). The editor only keeps it: `FoliEditor` draws the rulers while it is on
  (unless `ruler={false}`), or an app draws its own `FoliRuler` when `rulerShown` says. The ribbon has
  `toolbarItems.ruler` in View's Show group.
- Format painter (1.11, built in): `copyFormat(armed?)` copies the run formatting where the
  selection starts and its paragraph's properties; `armed` `"once"` gives them to the next
  selection made with the pointer (the view runs `pasteFormat` on mouseup and draws
  `.foli-format-painter`, a copy cursor, meanwhile), `"sticky"` to each one until
  `stopFormatPainter` (Escape). `pasteFormat` replaces the selection's (or the caret's word's)
  run formatting with the copied one, links and review marks kept, and gives paragraphs the
  selection covers whole the paragraph properties: one undo step, tracked while tracking.
  `formatPainterState(state)` is `{ copied, armed }`. The ribbon's Home tab has
  `toolbarItems.formatPainter` (Clipboard group): a click arms it once, a second click puts it
  away, a double-click keeps it on. `wordKeymap()` gives it Ctrl+Shift+C and Ctrl+Shift+V
  ([keyboard.md](keyboard.md)). A click paints the word under it (run formatting only) and
  puts a once-armed painter away even on no word. Each story (a header, a note) has its own
  painter: formatting copied in the body is not painted in a header.
- Paragraphs: `setAlign` writes Word's justification; `setLineSpacing(multiple | null)`,
  `lineSpacingAt(state)`, `setParagraphSpacing({ before?, after? })` in points (turning that
  side's auto spacing off), `changeIndent(1 | -1)` (a list level for a numbered paragraph, only
  to a level its list defines, and a numbered heading takes that level's style; else the next
  half-inch stop), `canOutdent(state)`.
  For Word's Paragraph and Font dialogs (1.11): `setLineSpacing(value, rule?)` takes Word's line
  rule (`LineRule`: `"auto"`, the default, a multiple; `"exact"` and `"atLeast"` in points);
  `setIndent({ left?, right?, firstLine?, hanging? })` in points (negative left and right go
  into the margin; a first line replaces a hanging indent and the other way round; null puts
  back the style's); `setParagraphFlags({ keepNext?, keepLines?, widowControl?,
  pageBreakBefore?, contextualSpacing? })` (`ParagraphFlags`) and `setOutlineLevel(0–8 | null)`
  (Level 1 to 9, null Body Text) write a value only where the style does not give it;
  `setCharacterSpacing(points | null)` expands or condenses the text; `setRunEffects({ strike?,
  doubleStrike?, caps?, smallCaps?, hidden? })` (`RunEffects`) turns effects on or off in one
  step, turning one on turning its pair off (strikethrough and double, all caps and small caps).
  `paragraphFormatAt(state)` (`ParagraphFormatAt`) and `runFormatAt(state)` give what all the
  selected paragraphs or text show, leaving out what they differ in (a dialog's blank box);
  `indent` and `spacing` part by part. Each is tracked while tracking, as other formatting is.
  Languages (38.2): `setLanguage(tag | null)` marks the selected text (or the text typed next)
  as in a language, Word's Set Proofing Language: the tag goes where Word writes it for its
  script (`languageScript(tag)`: `w:val` for Latin text, `w:eastAsia`, `w:bidi`), none where
  the styles give it, null puts the styles' back; `languageAt(state)` (null when it differs; as
  Word's status bar, the language of the script at the caret or of the selection's first letter:
  `w:eastAsia` for East Asian text, `w:bidi` for complex script, else `w:val`, 42.8);
  `setNoProof(on)` and `noProofAt(state)` (Do not check spelling or grammar).
  Spelling (38.3): `spellingShown(state)` and `setSpellingShown(shown)` show or hide spelling
  marks for the document (`settings.hideSpellingErrors`, Word's Hide spelling errors in this
  document only; a step other editors receive, kept out of undo, as tracking's switch); the view
  sets `spellcheck="false"` on its host while they are hidden and gives the host's own back
  otherwise. The checking is the browser's (`toolbarItems.spelling`, Review ▸ Proofing ▸
  Spelling); its suggestions are its own right-click menu, which Shift+right-click keeps over
  Foli's.
  Hyphenation (38.4): `autoHyphenation(state)` and `setAutoHyphenation(on)` (Layout ▸
  Hyphenation ▸ None or Automatic, `settings.autoHyphenation`, Word's `w:autoHyphenation`; one
  undo step, as in Word 16, since 42.3): the view's host and `renderDocument`'s blocks, headers,
  footers and notes (42.7) get CSS `hyphens: auto`, so words
  break in each paragraph's language where the browser has its dictionary, and the pages are
  laid out with it (`exportPdf` too; text with no language in its `lang` option's).
  Schema 17 (42.3, ADR-0023): `setParagraphFlags({ suppressAutoHyphens })` (Don't hyphenate:
  the paragraph is not hyphenated when the document is; the Paragraph dialog's Line and Page
  Breaks tab has it); `setRunPosition(points | null)` and `runPositionAt(state)` (the Font
  dialog's Position: raised or lowered by -1584 to 1584 pt, kept in half-points as the
  `position` mark; Ctrl+Space takes it off); `defaultTabStop(state)` and
  `setDefaultTabStop(twips)` (`settings.defaultTabStop`, 720 when the document says none);
  `mirrorMargins(state)` and `setMirrorMargins(on)` (`settings.mirrorMargins`). Each is one undo step, as
  Word 16's Tabs dialog and Page Setup are; the pages follow the default tab stop and every
  paragraph's tab stops (42.4: the editing view, `renderDocument`, print and `exportPdf`; the
  Tabs dialog has Default tab stops). With mirrored margins (42.5) an even page (by its number, as Word decides it)
  has its left and right margins swapped, the gutter with them, in the editing view,
  `renderDocument`, print and `exportPdf`; its text is as wide. The pages keep their sides as
  Word's do: a section restarting its numbers at one of the other kind than the pages reached
  gets a blank page first (with even and odd headers too).
  `openDialog("language")` asks the toolbar for Word's Language dialog (Review ▸ Language: the
  list, Do not check spelling or grammar; OK in one undo step). A `DATE` or `TIME` field names
  months and days in its own language when updated (its result's `lang`, unless
  `UpdateFieldsOptions.locale` says), and `insertDate(picture, { locale })` marks the field as
  in `locale` where its text shows another; Insert ▸ Date & Time's language box starts at the
  selection's language.
  `openDialog("pasteSpecial")` (52.4; Ctrl+Alt+V in `wordKeymap()`) asks the toolbar for Paste Special:
  the ways to paste what the clipboard holds, a picture included, and Use as default.
  `openDialog("clipboard")` (49.3) asks the toolbar for the keys that cut, copy and paste: what the
  ribbon and the right-click menu show when the browser refuses the clipboard.
  `openDialog("shortcuts")` (39.2; Ctrl+/ in the base keymap, Ctrl+Num / where / is shifted,
  F1 in `wordKeymap()`) asks the
  toolbar for its keyboard shortcuts' help (also Help ▸ Keyboard Shortcuts,
  `toolbarItems.keyboardShortcuts`, a `ToolbarDialogName` "shortcuts"): every key the editor
  handles, by what it does, in sections, searchable by its name or its keys, the keys' names in
  the locale's words (Strg+B in German); Word's keys listed only when the editor has
  `wordKeymap()`. It opens in any document, in comment-only mode too. The list is `docs/keyboard.md`'s
  (a test checks every key it shows is documented there).
  `openDialog("paragraph")` (also `editor.commands.openDialog`) asks the toolbar to open its
  Paragraph dialog, as `openLinkEditor` asks for the link dialog: a transaction carrying
  `dialogRequest` (`requestedDialog(tr)` reads it) that changes nothing; without a toolbar
  nothing opens. The dialog (Indents and Spacing: alignment, outline level, left and right
  indents, first line or hanging, space before and after, line spacing, no space between
  paragraphs of the same style; Line and Page Breaks: widow control, keep with next,
  keep lines together, page break before) shows what all the selected paragraphs share, blank
  (a checkbox mixed) where they differ. It is a card over the document under its launcher's group
  (`.foli-dialog-card`): each change applies as it is made (a moment after the last one, only
  what changed, `chainCommands(commands)`: one transaction), all of them one undo step; a wrong
  value is only marked. Revert undoes them and closes it; Close (or Enter), Escape, its launcher
  pressed again or a press outside it close it with them kept. Lengths are
  in the toolbar's unit (`units`: inches or centimetres, the locale's by default); a box also
  takes `cm`, `mm`, `pt` or `"` after the number. `openDialog("font")` (Ctrl+D in `wordKeymap()`) opens the Font dialog the same way:
  Font (font, font style, size, font color, underline style and color, the effects
  strikethrough, double strikethrough, superscript, subscript, small caps, all caps, hidden) and
  Advanced (character spacing: Normal, Expanded or Condensed by points; Position, 42.6:
  Normal, Raised or Lowered by points, 3 pt when picked, through `setRunPosition`), a card that
  applies as it changes as the Paragraph one. Its commands: `setFontFamily`, `setFontSize`, `setTextColor`,
  `setUnderline(style, color?)` (`color` `#rrggbb` or null for automatic; left out, the text's
  own stays), `setRunEffects` (also `bold` and `italic`, their complex-script half kept),
  `setVerticalAlign("superscript" | "subscript" | "baseline")` (not a toggle) and
  `setCharacterSpacing`. The Paragraph dialog's Tabs… applies what it changed and opens the Tabs
  dialog (also `openDialog("tabs")`): the stops all the selected paragraphs share, a position
  (in the unit, or typed with one), alignment (left, center, right, decimal, bar) and leader
  (none, dots, dashes, underline) to Set, Clear the stop picked, Clear All; OK sets a position
  typed but not Set, as Word's. Its command, `setTabStops({ set?, clear? })` (`TabStop`:
  `{ position, alignment, leader? }`, positions in points; `clear` positions or `"all"`), works
  on each paragraph from the stops it shows: its own stops are written as those its style does
  not give, plus a `clear` stop for each of the style's it no longer has.
- Lists are Word's numbering: `toggleList` / `wrapInList` number the paragraphs (a list of the
  kind right before goes on; otherwise bullets share one definition and a numbered list starts
  at 1 in a new instance; definitions are added to the document's numbering), and put Normal
  paragraphs in "List Paragraph"; `listKindAt(state)` gives `"bulletList"`, `"orderedList"` or
  null. Tab at a list paragraph's start goes a level deeper (over several paragraphs it indents
  them), Shift+Tab a level up (out of the list at the top), Enter in an empty list paragraph a
  level up (at the top it ends the list), Backspace at its start removes the number. Elsewhere
  Tab types a tab (`insertTab`); in the view, Escape then Tab (or Shift+Tab) moves the focus on
  instead, and a read-only view leaves Tab to the browser.
- A list's look and levels (Phase 51, [ADR-0027](decisions/ADR-0027-lists-edited.md)), each command
  one undo step: `listAt(state)` gives the selection's list (`ListAt`: `id`, `level`, its nine
  `levels`). `setListLook(ListLook)` (`{ format, text, run?, justification? }`, as in
  `BULLET_LIBRARY` and `NUMBER_LIBRARY`; `text` has `%1` for the number) changes that level of the
  whole list when the caret is in one of the same kind, else makes the selected paragraphs a list
  of it; `setMultilevelList(levels)` (`MULTILEVEL_LIBRARY`) does the same for nine levels.
  `changeList(levels, { list?, from? })` gives whole levels to a list, writing only what differs
  from `from` (what a dialog opened with), so what someone else changed meanwhile stays; a level's
  `style` links it to a paragraph style, which then numbers its paragraphs. `setListLevel(level)`,
  `removeList` (any list), `documentLists(state)` (the looks the document uses).
  `restartNumbering(value = 1)`, `continueNumbering` and `listValueAt(state)` are a list's numbers.
- `selectNumbers` selects the numbers of the caret's level, as a press on one does (the view marks
  them `[data-foli-numbers-selected]`); `selectedNumbers(state)` is `{ id, level }` or null. While
  they are selected, the commands of text formatting (bold, font, size, color…) format the numbers.
- Links get the document's "Hyperlink" character style, removed with the link.
- Clipboard (internal; the view uses these): `copiedDefinitions(context, content)` gives the styles,
  numbering and comments copied content references, with the document's id
  (`wordContext(state).id`, which tells a copy inside the document from one from another); `fitPaste(state, content, definitions?)`
  validates pasted v3 content and definitions (none: the document's own, but unsafe links are
  dropped) and returns
  `{ doc, envelope }`, the content fitted to the document and its envelope with what it added;
  `fitPastedV2(state, content, images?)` does the same for schema v2 content (pasted HTML, its
  tables and pictures in the document's own form, `images.resources` the pictures'). Apply the
  envelope with `withEnvelope(tr, envelope)` and its comments with
  `setComments(tr, current.comments, envelope.comments)` (`withEnvelope` makes an `EnvelopeStep`
  for each entry that differs, which undo takes back, and ignores comments: they change only
  through `CommentStep`s, which undo and redo take back); `wordContext(state)` gives
  the current one. `WordContext`, `WordEnvelope`, `FittedPaste`, `WordDefinitions`, `Story`,
  `StoryStep` and `EnvelopeStep`, named elsewhere on this page, are internal too.

| Member                         | Notes                                                                                                                                                                                                                                                                                                                                                                                                  |
| ------------------------------ | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------ |
| `state`                        | Current immutable `EditorState` (`state.doc`, `state.selection`).                                                                                                                                                                                                                                                                                                                                      |
| `settings`                     | Page size and margins (mm) of the current document's last section (the view lays each section out with its own).                                                                                                                                                                                                                                                                                       |
| `commands.*`                   | Run a command, return whether it applied: `insertText(text)`, `deleteSelection()`, `deleteBackward(unit?)`, `deleteForward(unit?)`, `joinBackward()`, `joinForward()`, `splitBlock()`, `insertHardBreak()`, `insertPageBreak()`, `toggleMark(type, attrs?)`, `setBlockType(type, attrs?)`, `selectAll()`, `undo()`, `redo()`; and those plugins add ([Plugin commands](#plugin-commands-and-keymaps)). |
| `isMarkActive(type)`           | Whether the mark is active at the selection (or stored for the next typed text).                                                                                                                                                                                                                                                                                                                       |
| `select(anchor, head?)`        | Places a text selection (positions clamped into the document).                                                                                                                                                                                                                                                                                                                                         |
| `run(command)`, `can(command)` | Run any `Command`, or dry-run it. `can` builds the whole transaction: not per keystroke.                                                                                                                                                                                                                                                                                                               |
| `handleKey(key)`               | Runs the first bound command for a key name such as `"Mod-b"`: the plugins' keymaps, not the view's own keys ([keyboard.md](keyboard.md)).                                                                                                                                                                                                                                                             |
| `dispatch(tr)`                 | Applies a transaction (`state.tr`).                                                                                                                                                                                                                                                                                                                                                                    |
| `getDocument()`                | The current document (`FoliDocument`).                                                                                                                                                                                                                                                                                                                                                                 |
| `dirty`                        | Whether the document changed since it was made, set or last marked saved (39.3): content, stories, comments, styles, settings (tracking's switch, hyphenation, spelling though undo skips them), from anyone. Undoing back counts as a change (Word's). The view's settings (layout, Focus, ruler, zoom) never do.                                                                                     |
| `markSaved(state?)`            | The document is saved now, or as it was in `state` (the state read when saving began): `dirty` false until the next change. Tells the listeners.                                                                                                                                                                                                                                                       |
| `setDocument(doc)`             | Replaces the document and settings, clears undo history. Listeners get an empty transaction list.                                                                                                                                                                                                                                                                                                      |
| `story(id)`                    | An `Editor` over a story (header, footer or note), null when there is none: its own selection, every change a step of this editor's history. `getDocument` gives the story as the content; `undo` and `redo` are the document's.                                                                                                                                                                       |
| `storyView`                    | Set by the view showing the pages: `open` (the story open there: `id`, `side`, `variant`, `section`), `edit(side, page?)`, `editNote(id?)`, `editTextBox(id)` (optional), `toReference()`, `close()`, `fieldLayout` and `updateFields(options?, editor?)` (fields, from its pages), `rulerGeometry()` (optional). `storyChanged()` tells listeners it changed.                                         |
| `subscribe(listener)`          | `(state, transactions) => void` after every change (selection included); returns unsubscribe. `transactions.some(tr => tr.docChanged)` tells content changes apart.                                                                                                                                                                                                                                    |
| `extensions`                   | The extensions it was made with (`EditorOptions.extensions`); a view reads its node views, mark views, decorations and plugin views from them.                                                                                                                                                                                                                                                         |

Headers and footers: `ensureStory(side, variant, section)` makes one where none shows,
`setStoryLinked(side, variant, linked, section?)` links a section's to the previous section's or
unlinks it with a copy, `setDifferentFirstPage(on, section?)`, `setDifferentEvenPages(on)`.
`documentSections(state)`, `storyOfSection(sections, index, side, variant)` and
`pageVariant(section, page, evenAndOdd)` say which story a page shows.

Notes: `insertNote(kind = "footnote", { customMark? })` adds the reference and the story (one undo
step, Word's `footnote text` and `footnote reference` styles made when missing; not in a story);
`setNoteProperties(kind, { position, format, start, restart })` sets them for the whole document;
`convertNotes(to, story?)` turns notes into the other kind. `noteNumbers(doc, envelope, { pageOf,
hideDeleted })` gives each reference's number, `noteTexts(numbers)` them by story,
`noteAtSelection(state)` the reference at the selection, `noteProperties(envelope, kind, section?)`
what is in force. Deleting a reference deletes its note in the same transaction; while tracking
both are recorded, as Word does, and settled together.

Symbols (35.1): `insertSymbol(text, font?)` inserts `text` at the selection as typed, in `font`
when given (its `w:ascii` and `w:hAnsi`, the other fonts kept: Word's Symbol dialog's way), one
undo step. `toolbarItems.symbol` is Insert ▸ Symbol: Word's twenty recent symbols (the last
inserted first, for the page's life) and More Symbols…, Word's Symbol dialog (`"symbol"`): a
font, a Unicode subset and its characters, the recent ones, the character code in hex, and
Special Characters with their keys; Insert keeps it open, as Word's.

Date and time (35.2): `formatDatePicture(date, picture, locale?)` writes a date in a Word date
picture with month and day names in `locale` (English without one, or for a language the
platform has no names for); `insertField`'s and `insertDate`'s `locale` option names an inserted
`DATE` or `TIME` result so. `toolbarItems.dateTime` is
Insert ▸ Date & Time, Word's Date and Time dialog (`"dateTime"`): a language, its formats shown
for now (Word 16's own for English (United States); the language's own, CLDR's through `Intl`,
for the others), and Update automatically (a `DATE` field in that picture, `insertDate`) or the
text; one undo step.

Captions (35.3): `insertCaption({ label?, text?, position?, numbering?, excludeLabel?, layout? })`
writes Word's caption, a paragraph in the Caption style (Word 16's definition, added when the
document has none) with the label, `SEQ <label> \* ARABIC` (or `alphabetic`, `ALPHABETIC`,
`roman`, `ROMAN`) numbered where it stands and the text, above (kept with the next paragraph) or
below the selected picture, shape or text box or the caret's table, else after the caret's
paragraph; `sequenceName(label)` is the label as `SEQ` names it (words joined by `_`).
`insertTableOfFigures({ label?, hyperlinks?, layout? })` writes `TOC \h \z \c "Figure"` in a
paragraph of its own, each caption of the label an entry in the Table of Figures style; updating
fields lists them again (`\c` is followed). `toolbarItems.caption` and `toolbarItems.tableOfFigures`
are References ▸ Captions, Word's Caption dialog (`"caption"`: label, New Label…, position,
exclude label, numbering) and Table of Figures dialog (`"tableOfFigures"`: the label, links).

Equations (35.4–35.5, schema 12, ADR-0018): an `equation` node holds Word's OMML (`xml`, an
`m:oMath` or a display `m:oMathPara`), drawn as MathML, found by its characters, written back as
it is. `insertEquation(xml)` puts one at the selection (selected after) and `setEquation(pos,
xml)` changes one, one undo step each; while tracking, `setEquation` changes one's own
tracked insertion in place and records another as deleted and inserted (a deleted one is
refused), and `insertEquation` makes a tracked insertion of the whole equation (43.4: `@folijs/docx` writes it
as Word does, each math run's content in `w:ins` and each structure's in its `m:ctrlPr`, and
reads Word's back as the node's mark); `selectedEquation(state)` and `isDisplayEquation(xml)`.
Core reads an equation's linear form, Word's UnicodeMath, with no DOM (43.4):
`unicodeMathToOmml(text, display = true)`, throwing `LinearFormError` for input nested deeper
than an equation is; `@folijs/view` re-exports both and writes it back:
`ommlToUnicodeMath(xml, doc?)`, and `equationElement(xml, doc?)` (its MathML). `toolbarItems.equation` is Insert ▸ Equation: Word's
gallery, Insert New Equation… and Edit Equation… (the `"equation"` dialog: the linear form, the
equation as it will show, Display).

Pages (35.6): `insertCoverPage(design)` puts a cover (`COVER_PAGES`: Banded, Sidebar, Simple;
Foli's own designs) at the document's start, replacing the current one, as Word's building block
is made: a block content control of the Cover Pages gallery (`w:docPartObj`, `w:docPartUnique`)
holding shapes fixed on the page, the title, subtitle, author and date as content controls and a
page break; `removeCoverPage` removes it, `coverPageId(state)` finds it; one undo step each, not
while tracking, in the body only. `insertBlankPage` puts Word's page break, empty paragraph and
page break at the selection (in the body, not in a table's cell). `toolbarItems.coverPage`
and `toolbarItems.blankPage` are Insert ▸ Pages.

Text boxes (Phase 33, ADR-0016): `insertTextBox({ width?, height?, inline? })` adds a box (2 by 1
inches, floating, wrapped square, white with a thin black line) and its story at the end of the
selection, one undo step, the box selected; not in a story. `selectedTextBox(state)` gives the
selected box node. A box's text is the story its `story` attribute names (`editor.story(id)`);
`storyView.editTextBox(id)` opens it where it is drawn. Deleting a box deletes its story in
the same transaction.

Shapes (Phase 34, ADR-0017): `insertShape(geometry, { width?, height?, horizontal?, vertical?,
flipH?, flipV?, pos? })` adds a shape of DrawingML preset `geometry` (`"rect"`, `"ellipse"`,
`"rightArrow"`…; sizes and offsets in EMU, default an inch square at its paragraph's top left),
in front of the text, filled with the theme's first accent and lined with its dark shade (a line:
the accent, 0.5 pt, an arrow end for `straightConnector1`), anchored at `pos` (default the
selection's end), one undo step, selected; not in a story, and only DrawingML's preset names.
`storyView.drawShape(geometry)` (optional; the view's `drawShape` and `stopDrawing`) lets the next
press and drag on the pages give its box (Shift: a square, a line at 45°; a press without a drag:
an inch square), Escape stopping it. `@folijs/view` exports `SHAPE_GALLERY` (Word's gallery's
groups: each shape's preset and Word's name) and `shapePreview(geometry, size?)` (its paths in a
square, for an icon); `toolbarItems.shapes` is Insert ▸ Shapes.
A selected shape (34.4): `moveObject(pos, dx, dy, placement?)` moves any floating object by EMU
(an aligned axis takes the offset `placement` says it is drawn at), `NUDGE` is what an arrow key
moves it by (`step`, Word's 0.08"; `fine`, a pixel with Ctrl); `setShapeAdjust(pos, { adj: n })`
sets adjust values, only those `shapeAdjustNames(node)` gives (its preset's, `PRESET_ADJUSTS`
with their defaults, the others written at them; else the file's own); `addShapeText(pos)` gives a shape a story (centered, in white), as typing on
a selected shape does; `setObjectSize(pos, width, height, rotation)` turns it. One undo step
each; moving and adjusting are refused while tracking.
Shape Format (34.5): `setShapeLook(pos, { fill?, outline?, textColor?, gradient?, shadow? })` sets a shape's or text
box's fill (RRGGBB or null; a gradient goes), line (null for none, else what changes of it:
`color`, `width`, `dash`, `head`, `tail`, each null to remove; a text box's has a color and a width
only) and a shape's text color (null: as the file has it), one undo step, refused while
tracking. A shape also takes `gradient` (a `ShapeGradient`: `stops`, each `position` 0 to 100 000
and `color`, with `angle` (and `scaled`, its angle in the box made square) or `path`; null for its
color alone) and `shadow` (a `ShapeShadow`:
`color`, `alpha`, `blur`, `distance`, `direction`, `align`, `scaleX`, `scaleY`; null for none)
(42.12). `gradientVariation(color, "light" | "dark", angle)` is Word's Shape Fill ▸ Gradient
variation of a color, linear at `angle` (60 000ths of a degree) or, null, From Center.
`toolbarItems` has
`shapeStyles` (Colored Outline and Colored Fill for the theme's dark and six accents),
`shapeFill`, `shapeGradient` (No Gradient, Light and Dark Variations), `shapeOutline`,
`outlineWeight`, `outlineDashes`, `outlineArrows` and `shapeEffects` (No Shadow and the nine
Outer shadows), in the Shape Format tab with Insert Shapes, Arrange and Size. A built-in action
menu's entries may carry a `heading` (Light Variations), shown over the first of its part.

Layout Options (33.4) for a picture or text box: `selectedObject(state)` gives the selected one
and its position; `objectWrap(node)` (`inline`, `square`, `tight`, `through`, `topAndBottom`,
`behind`, `inFront`), `objectMovesWithText(node)` and `objectPosition(node)` (one of
`OBJECT_POSITIONS`' nine, or null) read it. `setObjectWrap(pos, wrap, placement?)`,
`setObjectMovesWithText(pos, moves, placement?)`, `setObjectPosition(pos, preset)` and
`setObjectLayout(pos, { horizontal?, vertical?, side?, distance?, allowOverlap?, layoutInCell?
})` and `setObjectFloat(pos, float | null)` (the whole layout at once, as the Layout dialog's OK)
change it, one undo step each, refused while tracking. The toolbar's dialogs `"layout"`,
`"layoutWrapping"` and `"layoutSize"` are Word's Layout dialog on its Position, Text Wrapping and
Size tabs. `setObjectSize(pos, width, height, rotation?)` sizes a picture or text box (a
picture's rotation with it) and `setObjectFloat(pos, float, size?)` takes a size too, one step.
`setObjectOrder(pos, "forward" | "front" | "backward" | "back")` moves a floating object among
the others (`float.zOrder`, schema 10: Word's `relativeHeight`; objects without one in document
order) and `alignObject(pos, "left" | "center" | "right" | "top" | "middle" | "bottom")` aligns it
in the margins. `toggleCrop` turns Picture Format ▸ Crop on or off for the selected picture (`croppingAt(state)`:
its position while on): the view then shows a crop handle on each edge. `placement` is where the object is
drawn (`storyView.objectPlacement(pos)`, CSS px from its page's corner, with its paragraph's top
and its column's left): an object made floating, or fixed on the page, stays there.

A chart's data (Phase 45, ADR-0025): `chartData(node)` gives the chart's `categories` (a
scatter's x values as text), `series` (`name`, `values`, null an empty cell), `format`, `title`
(null for none) and `autoTitle`, `scatter`, `numericCategories`, and `locked` when Foli does not
edit its data (`linked`, `cache`, `ranges`, `kind`, `imported`); `chartDataProblem(node, data)`
says why data would be refused. `setChartData(pos, { categories, series })` (Word's Edit Data)
and `setChartTitle(pos, title | null)` change it, untracked (Word records neither), one undo step
each; the title is edited in any chart, the data only when `locked` is missing.

Headings: `setBlockType("heading", { level: 2 })`; back to text: `setBlockType("paragraph")`.
Lists: `commands.toggleList("bulletList" | "orderedList")` (removes the selection's numbering
when it is a list of that kind, else numbers it), `wrapInList(kind)`, `indentListItem()` and
`outdentListItem()` (Tab and Shift+Tab). Links: `commands.setLink(href)` (links the selection, replacing
links there; at a caret in a link, changes that link; elsewhere inserts the href as linked
text) and `removeLink()` (the links in the selection, or the whole link around the caret). Both
normalize then validate: an unsafe href (`javascript:`…) does not apply. Formatting:
`commands.setAlign("start" | "center" | "end" | "justify")` (`start` is the default),
`setTextColor(color | null)` and `setHighlight(color | null)` (`#rrggbb`; null removes; at a
caret, for the next typed text). `toggleMark("link", { href })` refuses an unsafe href too.

### Commands

Commands are `(state, dispatch?) => boolean` and run with `editor.run(command)`:
`insertText(text)`, `deleteSelection`, `deleteBackward(unit?)`, `deleteForward(unit?)` (unit
`"char"` or `"word"`), `joinBackward`, `joinForward`, `splitBlock`, `insertHardBreak`,
`insertPageBreak` (not in a table's cell, as `insertColumnBreak`), `selectAll`, `toggleMark(type, attrs?)`, `setBlockType(type, attrs?)`,
`undo`, `redo`; lists: `toggleList(kind)`, `wrapInList(kind)`, `splitListItem` (Enter in an
empty list paragraph), `sinkListItem` (Tab), `liftListItem` (Shift+Tab), `liftListItemAtStart`
(Backspace at a list paragraph's start), and `listKeymap()` binding them (part of every editor,
before `baseKeymap()`); formatting: `setAlign(align)`, `setTextColor(color)`,
`setHighlight(color)`, and `arrowAcrossLeaf(dir, from)` (arrow keys around an opaque block:
`"char"` from a caret at a paragraph edge, `"line"` when the caret is on its first or last
line, `"none"` only from a selected block); links: `setLink(href)`, `removeLink`,
`insertLink(href, text?)` (replaces the selection with linked text), `openLinkEditor` (Mod-K:
dispatches a transaction that changes nothing and carries `linkEditorRequest`; check it with
`requestsLinkEditor(tr)` to open your own link UI). `normalizeHref(input)` trims, turns `\` into
`/`, percent-encodes spaces, and adds `mailto:` to an email address and `https://` to a host
name (`example.com/page`; a relative file name like `page.html` becomes one too: write
`./page.html`); `autolinkHref(text)` is the href for pasted text that is one URL
(`http(s)://…`, `mailto:…`, `www.…`), or null. Helpers: `isMarkActive(state, type)`,
`listKindAt(state)`, `linkAt(state)` (the href of the link at the selection, or null),
`alignAt(state)` and `colorAt(state, "textColor" | "highlight")` (shared by the whole
selection, else null),
`undoDepth(state)`, `redoDepth(state)`,
`marksAt`. `baseKeymap()` is the default key binding plugin (keys in
[getting-started.md](getting-started.md#keyboard)).

Sections (11.6, schema v3 and later): `insertSectionBreak(kind)` (`nextPage`, `continuous`,
`evenPage`, `oddPage`; at the selection's start, in a body paragraph), `removeSectionBreak` (the
break ending the caret's section; in the last section, the one before it), `setSectionSetup({
pageSize, margins, columns, type })` (the caret's section; `pageSize` and `margins` merge, refused
when no room for text is left), `insertColumnBreak`; `sectionAt(state)` (`setup`, `pos`, `index`,
`count`), `sectionColumns(section)` (widths and spaces in twips). Undo takes all of them back, the
last section's setup through `EnvelopeStep`. While tracking they are recorded as Word records
them: an inserted or deleted paragraph mark, `w:sectPrChange` for a setup; `trackedChanges(doc,
section)` lists those as `sectionFormatting`, and accepting and rejecting resolve them.
`setSectionSetup` also takes `pageBorders` and `lineNumbers` (schema 9), which replace the
section's own (undefined removes them).

Page decoration (Phase 32, schema 9): `setPageColor(color)` (`#`-less RRGGBB, or null for none,
written as `auto`; the document's `settings.background`; a theme color or Fill Effects it had go; not tracked, as
in Word), `pageColorOf(state)`; `setPageBorders(borders, applyTo?)` (`PageBordersJSON` or null;
the caret's section, or `"document"` for every section, one whose setup leaves no room for text
skipped; one undo step, recorded as a page setup
change of each section while tracking); `setWatermark(watermark, image?)` (`WatermarkJSON` or
null; in every header the pages show, each section's default one and its first and even pages'
where it has them, made where missing; null removes every watermark; a picture's new image as
`image`, a `ResourceJSON`; one undo step, not tracked), `watermarkOf(state)` (the caret's page's).
Paragraph borders and shading (32.4, tracked as paragraph formatting, one undo step each):
`setParagraphBorder(preset, line?)` (Home ▸ Borders: `bottom`, `top`, `left`, `right` turn a
side on, or off when every selected paragraph shows it; `all`, `outside`, `inside` (the border
between paragraphs) likewise; `none`; a side a style draws turned off with a `nil` border of the
paragraph's own, as Word does; `paragraphsHaveBorder(state, preset)` says which; `setParagraphFlags` also takes
`suppressLineNumbers` (32.5, the Paragraph dialog's Line and Page Breaks tab has it); `line` by default Word's half-point single line, a point from the
text, four at the sides), `setParagraphBorders(borders)` and `setParagraphShading(shading)`
(the dialog's: replace them, null removes), `paragraphBordersAt(state)` (the selected
paragraphs' own `borders` and `shading` when they share them).

Tables (on the table around the selection: a cell selection's rectangle, or the caret's cell):
`insertTable(rows, columns, size?)` (Word's Table Grid style, up to 1000 rows and 63 columns; `size`:
its `width` and least `height` in twips, else the text's width),
`insertHorizontalRule` (Word's horizontal line, an empty paragraph with a bottom border, where
a table would go),
`insertRow(dir)`, `deleteRows`, `insertColumn(dir)`, `deleteColumns`, `deleteTable`,
`mergeCells`, `splitCell`, `toggleHeaderRow` (`isHeaderRow(state)`), `setTableStyle(name |
null)` (`tableStyles(state)`, `tableStyleAt(state)`; any of Word's 105 gallery styles by its name
as `styles.xml` has it, "Grid Table 4 Accent 1", added made for the document's theme, 36.2:
`tableStyleGallery()` lists them in Word's order with their family and accent),
`setTableStyleOptions(change)` and `tableStyleOptions(state)` (Table Design's Table Style
Options, `headerRow`, `totalRow`, `bandedRows`, `firstColumn`, `lastColumn`, `bandedColumns`:
the table's `look`, `w:tblLook`; a new table has Word's, header row, first column and banded
rows), `setTableProperties(change)` and `tablePropertiesAt(state)` (Word's Table Properties,
36.3: the table's preferred `width`, `justification`, `indent`; the selected rows' `rowHeight`
with its rule, `header`, `allowBreak`; the selected columns' `columnWidth` in the grid, every
row's cells and a table width in twips following, not while tracking; the selected cells'
`cellWidth`, `verticalAlign`, `cellMargins`, `wrapText`; one undo step, tracked as formatting
changes; a value the selected rows or cells differ in reads `undefined`; `wrapping` says whether
the table floats), `autoFitTable("contents" | "window" | "fixed", widths?)` (Word's AutoFit, 36.4: no
preferred widths and an autofit layout, with `widths` the grid set to them, twips per column,
which the view's `storyView.fitColumns(tablePos)` measures from the content, 42.11; 100 % of the
text width, each cell its share in percent; or the columns' widths kept in twips, the layout
fixed), `distributeColumns` and
`distributeRows(heights)` (the selected columns or rows, all for a caret, evened out; rows at
least their average drawn height, which the view's `storyView.rowHeights(tablePos)` measures),
`setRowHeight(tablePos, row, twips)` and `resizeTable(tablePos, width, heights?)` (what dragging a
row's bottom border and the table's corner handle run; the view does both),
`setCellBorders(preset, pen?)` (Word's Borders menu for the selected cells, 36.5: `"bottom"`,
`"top"`, `"left"`, `"right"`, `"none"`, `"all"`, `"outside"`, `"inside"`, `"insideH"`,
`"insideV"`, `"diagonalDown"`, `"diagonalUp"`, drawn with `pen`, a `BorderJSON`, `DEFAULT_PEN`
by default; again takes them off; the neighbour across an edge gets the same; `nil` overrides
the table style), `cellsHaveBorder(state, preset)`, `setCellBorder(cellPos, side, pen | null)`
(the Border Painter's, which `storyView.paintBorders(pen | null, ended?)` runs on a press near a
cell's edge), `setTextDirection("lrTb" | "tbRl" | "btLr")` and `textDirectionAt(state)`, and
`setTableProperties`' `tableMargins`, `cellSpacing` and `autoResize` (Word's Table Options), `setCellShading(fill | null)` (`RRGGBB`),
`setColumnWidth(tablePos, column, twips, columns?)` (`columnAt(state)`: the selection's column, its
table and width, 19.4; `columns`: the widths a table fitted to its page is drawn at, which become its
grid, 47.2); `CellSelection`, `extendCellSelection(axis, dir)`,
`goToCell(dir)`, `goToCellVertically(dir)`, `cellsAsTable(selection)`, `pasteCells(tr, table)`.
Rows inserted and deleted while tracking are tracked, and so are header rows, a table's style
and cells' shading, as formatting changes (`w:trPrChange`, `w:tblPrChange`, `w:tcPrChange`;
schema 8, 1.7; `trackedChanges` lists each as `tableFormatting`, its range the node). Column,
merge, split and width commands do not apply while tracking. Links added, changed or taken off
while tracking (`setLink`, `removeLink`) are the text deleted and inserted again with the link
as it is now (Word records no change of a link); text that is a tracked insertion takes the link
in place, staying its author's. `nextChange` selects a table's, row's or cell's change as the
node, and accepting or rejecting then resolves that change alone; at a caret, the innermost.

Pictures: `insertPicture({ contentType, url? | data?, width, height, alt?, title?,
decorative? }, { requireAlt = true })` (size in EMU; alt text required unless `decorative` or
`requireAlt: false`, which the view uses for pasted and dropped files; the image becomes a new
resource of the document; tracked while tracking), `setPictureSize(pos, width, height)` (not
while tracking), `setPictureRotation(pos, rotation)` (clockwise, 60 000ths of a degree, modulo a
turn) and `setPictureCrop(pos, crop)` (`PictureCrop`: sides in 1000ths of a percent; the image
keeps its scale, so the size follows; `{}` takes the crop off), neither while tracking, 19.5;
`setPictureAlt(pos, alt, decorative?)`, `selectedPicture(state)` (a node
selection of a picture, and its position).

The rest of Table Layout (Phase 53, [ADR-0029](decisions/ADR-0029-tables-rearranged.md)): one undo step each,
none while tracking changes but `moveTable` and `insertFormula`.

- `selectTablePart("cell" | "column" | "row" | "table")`. `moveTable(-1 | 1)`: past the block above or
  below. `toggleGridlines` and `gridlinesShown(state)`: View Gridlines, the editor's own, not in the document or the undo list.
- `sort({ keys, header?, separator?, language? })`: a table's rows, or the paragraphs selected (a list's
  items with those under them), by one to three `SortKey`s `{ field, type: "text" | "number" | "date",
  descending? }` (`field` from 0: a column, or a paragraph's part between `separator`s, a tab).
  `sortTarget(state, separator?)` says what would be sorted (`of`, `fields`, `types` as they look, `header`,
  `language`) or `{ refused }` (`SortRefused`; `size`: more than one change can carry to the others in a shared
  document); `canSort(state)` is cheap, for a button.
- `textToTable({ separator?, columns? })` (the separator guessed: tabs, semicolons, commas, else a
  paragraph a cell) and `tableToText({ separator?, nested? })`; `textToTablePlan(state, options?)` and
  `tableToTextRefused(state)` say what would come of it, or why not (`ConvertRefused`).
- `splitTable` (before the caret's row), `splitCells({ rows, columns, merge? })` with
  `splitCellsRefused(state, options)`, `insertCells("right" | "down")`, `deleteCells("left" | "up")`.
  `drawTableLine(cells, "column" | "row", at?)` parts the cells at those positions, `eraseTableLine(cell, side)` joins
  one with the next: what `storyView.drawTable("draw" | "erase" | null, ended?)` runs for the pointer.
- `insertFormula(formula, format?, locale?)`: Word's Formula, `"=SUM(ABOVE)"`, with a `\#` number format
  (`"#,##0.00"`). With the caret in a formula or beside it (of two, the one before the caret), or just one
  selected and nothing else, that one is changed; not a locked one. `formulaResult(state, formula, format?, locale?)` →
  `{ text }` or `{ error: FormulaProblem }` (`syntax`, `zero-divide`, `no-cell`, `no-table`, `circular`, `size`);
  `formulaAt(state)`, `proposedFormula(state)`, `FORMULA_FUNCTIONS` (`SUM`, `AVERAGE`, `COUNT`, `MAX`,
  `MIN`, `PRODUCT`, `ABS`, `AND`, `DEFINED`, `FALSE`, `IF`, `INT`, `MOD`, `NOT`, `OR`, `ROUND`, `SIGN`,
  `TRUE`). Cells are `A1`, `A1:B3`, `A:A`, `2:2`, `ABOVE`, `BELOW`, `LEFT`, `RIGHT`; a name is a
  bookmark holding a number. Numbers and list separators are those of the text's language, or `locale`'s.

Fields (11.8, ADR-0007; markers in the model, see
[document-model.md](document-model.md)). `updateFields(editor, { layout, data, now, only, maxWritten })` works
results out and writes them in one transaction, one undo step, recorded as tracked changes when
tracking is on (a story's change is a `StoryEditStep` of it; with `maxWritten`, it throws a
`RangeError` and changes nothing when the new results would hold more characters than that), and returns `{ updated, unchanged, rebuilt,
skipped }`. Locked fields stay; a field left as it was is in `skipped`, with its `instruction`, its
`story` and why (`locked`, `unknown`, `no-layout`, `no-data`, `missing-bookmark`,
`unsupported-switch`, `self-reference`, `formula` with the `formula` problem, `failed`, `untrackable`). `layout` is a `FieldLayout` (`pages`, `pageAt(pos)`: `number`,
`sectionPages`, `format`), what `view.updateFields` passes: without one, page fields keep their
results. `data`: `MERGEFIELD` values by name (any case; left alone without it); `now`: for `DATE` and
`TIME`; `only`: a range of the editor's tree (a caret: the field around it) or a function of the
`Field`, else every field of the body and the stories. `PAGE`, `NUMPAGES` and `SECTIONPAGES` in a
story are never written: the view draws them page by page.

| Field                                     | Honours                                                                                                                                                                                                                                                                                                      |
| ----------------------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------ |
| every one                                 | `\*` `MERGEFORMAT` (the old result's first run's look; without it the code's), `CHARFORMAT`, `Arabic`, `ArabicDash`, `ROMAN`, `roman`, `ALPHABETIC`, `alphabetic`, `Ordinal`, `Hex`, `Upper`, `Lower`, `FirstCap`, `Caps`; `\#` numeric pictures (`0`, `#`, `x`, `,`, `.`, `+`, `-`, `'text'`, `;` sections) |
| `PAGE`, `NUMPAGES`, `SECTIONPAGES`        | the section's number format for `PAGE`                                                                                                                                                                                                                                                                       |
| `DATE`, `TIME`                            | `\@` date pictures (English names)                                                                                                                                                                                                                                                                           |
| `SEQ id [bookmark]`                       | `\c`, `\n`, `\r n` (the first written counts), `\s level`, `\h` (shown again by a `\*` number format)                                                                                                                                                                                                        |
| `REF name` (or the bookmark's name alone) | `\h`, `\n`, `\r`, `\w`, `\p`, `\t`; without a number switch, the bookmark's text with its formatting                                                                                                                                                                                                         |
| `PAGEREF name`                            | `\h`, `\p`                                                                                                                                                                                                                                                                                                   |
| `TOC`                                     | `\o`, `\u`, `\t`, `\h`, `\z`, `\n`, `\b`, `\p`, `\w`, `\x`; styles `TOC1`-`TOC9` made as Word's when missing, `_Toc` bookmarks, a right tab with dots, nested `PAGEREF`s                                                                                                                                     |
| `MERGEFIELD name`                         | from `data`: `\b`, `\f` (only around a value), `\@`, `\#`                                                                                                                                                                                                                                                    |

Inserting, each one undo step: `insertField(instruction, { result?, layout?, data?, now? })`,
`insertPageNumber(options?)`, `insertDate(picture = "d MMMM yyyy", options?)`,
`insertCrossReference({ to, show: "text" | "page" | "number", link = true, layout? })` (`to`: a
bookmark's name or a heading's position; a heading gets a `_Ref` bookmark),
`crossReferenceTargets(state)` (`bookmarks`, `headings`), `insertTableOfContents({ from = 1, to = 3,
hyperlinks = true, layout? })` (in a paragraph of its own; not in a story). Reading:
`fieldsIn(tree)` (`from`, `to`, `separator`, `codeEnd`, `resultFrom`, `resultTo`, `instruction`,
`name`, `result`, `locked`, `deleted`, `parent`, `inCode`), `fieldAround(tree, pos)`,
`parseFieldInstruction(text)`, `formatDatePicture(date, picture)`,
`formatNumericPicture(value, picture)`; `fieldDisplay(paragraphs, codes)` (what a renderer hides),
`fieldCodesShown(state)`, `toggleFieldCodes`. A selection crossing a field's markers takes the whole
field; Backspace or Delete at its edge selects it first, as in Word. A caret put at the very start
or end of a result goes just outside the field, so what is typed there is not lost to an update.
A table of contents lists paragraphs by their style's level (a heading style, a style based on one,
a style with an outline level) and, with `\u`, by their own outline level; hidden text is left out.

Content controls (11.9, ADR-0007). `editor.commands.setControlValue(target, value)` fills the
controls with that id or tag, in the body and, from the body's editor, the stories, as one undo
step, tracked when tracking is on; it returns whether any took it. `value`: text; a list item's
value or shown text (a combo box takes any text, a drop-down list only its items); a `Date` or
`yyyy-mm-dd`; `true` or `false` for a check box; `{ content: NodeJSON[] }` for rich text; `null` or
`""` empties it, bringing its placeholder back. A locked or bound control refuses.
`editor.controlValues()` reads them all (`controlValues(state)`: one tree): `id`, `kind`, `tag`,
`title`, `story`, `showingPlaceholder`, `text`, `value`, `content` (rich text).

| Command                                 | Does                                                                                                                                   |
| --------------------------------------- | -------------------------------------------------------------------------------------------------------------------------------------- |
| `insertControl(kind, options?)`         | At the caret, around selected text or paragraphs; `title`, `tag`, `lock`, `items`, `dateFormat`, `placeholder`, `checked`, `multiLine` |
| `setControlValue(target, value, join?)` | The command behind `editor.commands.setControlValue`, for one tree                                                                     |
| `setControlProperties(target, patch)`   | `title`, `tag`, `lock`, `items`, `dateFormat`, `multiLine`; allowed on a locked control                                                |
| `addRepeatingItem(target?)`             | A copy of the caret's (or the last) item of a repeating section                                                                        |
| `insertControlText(text)`               | Text into a plain text, combo box or date control: what paste uses                                                                     |

`controlsIn(tree)`, `controlAt(tree, pos)` (`id`, `level`, `from`, `to`, `contentFrom`, `contentTo`),
`controlProperties(state, id)` and `controlIsReadOnly(control)` find them.

Find and replace (11.11), by the rules Word was seen to follow (ADR-0007):

| Function                                            | Does                                                                                                                                                          |
| --------------------------------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `findAll(editorOrDocument, query, options?)`        | `FindMatch[]` (`story`, null for the body; `from`, `to`; `text`), the body then each story. `matchCase`, `wholeWord`                                          |
| `replace(editor, match, text, options?)`            | One match, the caret after it                                                                                                                                 |
| `replaceAll(editor, query, text, options?)`         | Every match, in every story: one undo step, tracked when tracking is on                                                                                       |
| `nextMatch(editor, matches, backward?)`             | The match after (before) the selection, around the end                                                                                                        |
| `findInText(text, query, options?)`                 | The same matching over a plain string: `[from, to]` pairs                                                                                                     |
| `findInComments(editorOrDocument, query, options?)` | `CommentMatch[]` (`comment`, its id; `from`, `to` in its content; `text`): every comment and reply, not in `findAll` (Word's "Main document" leaves them out) |
| `replaceInComments(editor, query, text, options?)`  | Every match in the comments, one undo step, never tracked: `{ replaced, refused }` (field codes, custom nodes, deleted text stay)                             |

What is found is what shows: a field's code only while codes are shown (its result then not), text
deleted as a tracked change only in the `markup` review view, no control's placeholder, no hidden
text, no page number a story's page draws. A match runs across runs, formatting, field markers,
bookmarks and comment anchors, not across a note reference, a picture or a paragraph end. Both
replacing functions return `{ replaced, refused: [{ match, reason }] }`; nothing is skipped silently.
`reason`: `locked` (a locked or bound control), `control` (what the control's kind does not take, or
over its edge), `field` (over the edge of a field's result), `field-code`, `deleted`, `stale`,
`refused`. The replacement takes the first matched character's formatting and, unless `matchCase`,
its capitals (`hello` over `Hello` gives `World` for `world`, over `HELLO` `WORLD`). A tab and a line
feed in it make a tab and a line break. Bookmarks and comment anchors inside a match stay.
Regular expressions are not offered: a pattern can hang the page.

More of Word's Find and Replace (Phase 54, [ADR-0030](decisions/ADR-0030-find-codes-formatting-and-places.md)):

- `search(editorOrDocument, query, options?)` gives `FindResult`: `matches` as `findAll`, `stopped` (the
  search took too much work: there may be more) and `problem` (`FindProblem`, why the query cannot be
  read: `code`, `bracket`, `range`, `repeat`, `group`, `pattern`; else null). `findAll` gives its `matches`
  alone. `replaceAll` and `replace` report `stopped` or `problem` when set, and then replaced nothing.
- `FindOptions` also takes `matchPrefix`, `matchSuffix`, `ignorePunctuation`, `ignoreSpace`; `codes`;
  `wildcards`; `format` (a `FindFormat`); `in` (a list of `"body"`, `"headers"`, `"notes"`, `"textBoxes"`)
  and `within` (`{ story, ranges }`: only there).
- `FindFormat` is `{ paragraph?, run?, style? }`, in the document's own names, as a style's: compared with the
  text's effective formatting, only by the values named. `{ type: "highlight" }` alone is any highlight.
  With an empty query, each stretch of a paragraph that has it is a match.
- `ReplaceOptions` adds `give`, a `FindFormat` for what comes; with an empty replacement the text found
  stays and takes it. `replace` takes the `query` too, needed for a match of codes, wildcards or
  formatting: the match is looked for again, and is `stale` when it is no longer that.
- `similarFormat(state)` is the formatting at the selection as a `FindFormat`, null where there is none.
- `reason` has two more: `object` (a picture, a note or another object would be lost) and `mark` (a
  paragraph's end that has to stay: the last one, one before a table, a section's).

With `codes` (off unless asked) both texts take Word's codes:

| Code                          | Is                                                                         | In      |
| ----------------------------- | -------------------------------------------------------------------------- | ------- |
| `^p`, `^l`, `^m`, `^n`        | A paragraph's end, a line, page and column break                           | Both    |
| `^t`, `^s`, `^~`, `^-`        | A tab, a non-breaking space, a non-breaking and optional hyphen            | Both    |
| `^+`, `^=`, `^%`, `^v`, `^q`  | An em and en dash, §, ¶, a 1/4 em space                                    | Both    |
| `^^`, `^13`, `^0233`, `^u233` | A `^`; a character by its number                                           | Both    |
| `^?`, `^#`, `^$`, `^w`        | Any character, digit, letter; white space, one or more                     | Find    |
| `^g`, `^f`, `^e`, `^a`, `^d`  | A picture or object, a footnote's and endnote's mark, a comment's, a field | Find    |
| `^b`                          | A section break                                                            | Find    |
| `^&`                          | What was found                                                             | Replace |

With `wildcards` the query is Word's pattern, its capitals counted: `?` one character, `*` any number (as
few as can be), `[abc]`, `[a-z]`, `[!a-z]`, `<` and `>` a word's beginning and end, `@` one or more of what is
before it, `{3}`, `{2,}`, `{2,5}` that many, `( )` a part that `\1` to `\9` names in the query and the
replacement; `\` before a sign is the sign itself. Codes are read in them too, `^p` included.

Bookmarks and the outline:

| Function                                      | Does                                                                                                                                                                               |
| --------------------------------------------- | ---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `insertBookmark(editor, name, range?)`        | Over the selection or `range` of that editor's tree (a caret: a point). A name in use, in any case or story, moves it                                                              |
| `renameBookmark(editor, name, next)`          | With the `REF`, `PAGEREF`, `NOTEREF` and links that point at it                                                                                                                    |
| `deleteBookmark(editor, name)`                | Whichever tree it is in; true when it went                                                                                                                                         |
| `listBookmarks(editorOrState, options?)`      | `name`, `story`, `from`, `to`, `text`, `hidden`; `{ hidden: true }` adds Word's own (`_Toc…`, `_Ref…`)                                                                             |
| `isBookmarkName(name)`                        | A letter, then letters, digits and `_`, 40 at most                                                                                                                                 |
| `goTo(editor, { story, from, to }, options?)` | Selects it and shows it, through the view when there is one (`focus`: the document takes the focus)                                                                                |
| `hint(editor, target, { ms? })`               | Shows `{ story, from, to }` or `{ bookmark }` (by name, capitals not counting) for `ms` (2000) without selecting it, through the view's `hint`; false without a view that shows it |
| `documentOutline(state, layout?)`             | `pos`, `level`, `text`, `number`, `page` (with `editor.storyView.fieldLayout`): the body's headings, by the rule of a table of contents with `\o` and `\u`                         |

The first three return `{ ok: true, bookmark }` or `{ ok: false, reason }` (`invalid-name`,
`no-place`, `missing`, `exists`, `refused`), except `deleteBookmark`. Bookmarks are not tracked, as
in Word; each change is one undo step.

### Plugin commands and keymaps

`PluginSpec` is frozen for 1.x (ADR-0008): `key`, `state` (`init`, `apply`),
`filterTransaction`, `appendTransaction`, `keymap` and `commands`. User plugins
(`createEditor({ plugins })`, then each extension's `plugins`) run before the built-in ones.

- `commands`: names mapped to command factories, `(...args) => Command`. The editor adds each to
  `editor.commands`: `editor.commands.insertMention("u-1", "Ada")` runs
  `insertMention("u-1", "Ada")` on the editor (and on a story's editor, on the story) and returns
  whether it applied; `editor.run(insertMention(…))` and `editor.can(insertMention(…))` take the
  factory's command as for any command. A name taken twice, or by a built-in command
  (`undo`, `toggleMark`…), makes `createEditor` throw a `RangeError`. The names are typed by
  augmenting `FoliCommands`, the interface of `editor.commands`:

  ```ts
  declare module "@folijs/core" {
    interface FoliCommands {
      insertMention(id: string, label: string): boolean;
    }
  }
  ```

- `keymap`: key names (`keyName`, [keyboard.md](keyboard.md)) to commands. A user plugin's
  binding runs before every built-in key, the view's own keys (Ctrl+Home, F9, Ctrl+F…) included;
  a command returning false passes the key on. The keys the view keeps (reserved: the caret fixes
  at page splits, Escape out of a story, Tab after Escape, keys while composing or in a pop-up)
  are listed in [keyboard.md](keyboard.md#reserved).

### Collaboration (client)

Real-time editing by several people through a central authority (1.6, ADR-0012; the authority is
`@folijs/collab`). Headless: the app moves the messages.

- `collab({ version?, clientID })`: the plugin, given to `createEditor({ plugins })`, with the
  authority's version the document was loaded at (default 0) and this editor's client id (unique
  among the live clients of one document; a small integer also gives the editor's new ids a class
  of their own, `id ≡ clientID mod 256`). `CollabOptions`.
- `sendableSteps(state)`: `{ version, steps, clientID }` (`SendableSteps`) to send, or null when
  every step of this editor is confirmed. Send `steps.map((s) => s.toJSON())`.
- `receiveBroadcast(state, broadcast)` (24.2): a broadcast as received (`BroadcastJSON`: its
  `version`, JSON steps and `clientIDs`) checked against this editor's version.
  `ReceivedBroadcast`: `{ status: "applied", transaction }` (dispatch it; a broadcast that
  overlaps what the editor has applies only the part it lacks), `{ status: "had" }` (nothing
  to do) or `{ status: "gap", version, from }` (ask the authority for the steps since
  `version`). Throws a `RangeError` on a broadcast that is not one.
- `receiveTransaction(state, steps, clientIDs, from?)`: the transaction that applies steps the
  authority broadcast from this editor's version (`Step.fromJSON` each); dispatch it. This
  editor's own steps among them are confirmed; the others are applied, its unconfirmed steps
  rebased over them. It is `remote`: not undoable, not tracked; undo maps the user's own changes
  over it. Apply broadcasts in version order (keep a later one until those before it arrive).
  Given `from` (the broadcast's version), it throws a `RangeError` naming both when it is not the
  editor's; `receiveBroadcast` does that check and more.
- `getVersion(state)`: the authority's version this editor has.
- Authorship (22.10): each editor's tracked changes and comments carry its own `author`; a
  received step keeps the author it was made with (it is not tracked again). The tracking switch
  is the document's: one client turning it on turns it on for everyone, each in their own name.
- Presence (22.9): `presenceMessage(state, { name, color })` (`PresenceMessage`: client id,
  name, a `#rgb`/`#rrggbb` colour, the selection mapped back to the authority's version, the
  version) to send the others when the selection changes and after receiving steps;
  `receivePresence(state, message)` (untrusted input: a bad colour, name or id is ignored; one from
  a version not reached yet waits for it, one from an older version is left out) and
  `removePresence(state, clientID)` give transactions to dispatch; `presence(state)` lists the
  others (`Presence`) with their selections mapped through every change since. Nothing goes into
  the document or its undo. `EditorView` marks their selections through the CSS Custom Highlight
  API (`::highlight(foli-peer-<colour>)`) and draws a caret with the name in their colour over the
  page (fixed, `aria-hidden`, redrawn on scroll; no animation). Body only.

### Model, state and plugins

Stable, for plugins and code that edits documents directly:

- Model: `Node` (and `TextNode`), `Fragment`, `Slice`, `Mark`, `ResolvedPos`, `NodeRange`,
  `Schema`, `NodeType`, `MarkType`, `ContentMatch`, `NodeSpec`, `MarkSpec`, `SchemaSpec`,
  `AttributeSpec`, `AttributeSpecs`, `Attrs`, `NodeJSON`, `MarkJSON`, `SliceJSON`,
  `ReplaceError`.
- State: `EditorState`, `EditorStateConfig`, `Transaction`, `Command`, `Plugin`, `PluginKey`,
  `PluginSpec`, `FoliCommands`, `BuiltInCommands`; selections: `Selection`, `TextSelection`, `NodeSelection`, `AllSelection`,
  `CellSelection`, `SelectionJSON`.
- Transforms: `Transform`, `TransformError`, `Step`, `StepResult`, `ReplaceStep`,
  `ReplaceAroundStep`, `AddMarkStep`, `RemoveMarkStep`, `NodeMarkupStep`, `NodeMarkupBatchStep`,
  `StepMap`, `Mapping`, `Mappable`, `MapResult`; `canJoin`, `canSplit`, `findWrapping`,
  `liftTarget`, `NodeTypeWithAttrs`.
- Steps as JSON (1.6): `step.toJSON()` (`StepJSON`: `stepType` and the step's fields) and
  `Step.fromJSON(schema, json)` (a value `JSON.parse` gave), for every step of `@folijs/core`, the Word steps
  (`CommentStep`, `EnvelopeStep`, `StoryStep`, `StoryEditStep`, from `@folijs/core/internal`)
  included. `fromJSON` reads untrusted input: an
  unknown step type or key, a position that is not a non-negative integer, or a slice, mark,
  attribute, comment, story or envelope value the schema refuses throws `FoliDocumentError` with
  the JSON path; whether the step applies is `apply`'s to say. An extension's own step class
  overrides `toJSON` and registers how it is read with `Step.jsonID(stepType, parse)`
  (`StepParser`; a type registered twice throws). `Schema.sliceFromJSON(json, path?, gap?)`:
  `gap` is where a `ReplaceAroundStep` inserts, whose holder may lack what it will receive.
- History: `history(options?)` (`HistoryOptions`: `newGroupDelay`, `depth`), the `closeHistory`
  and `joinHistory` transaction metadata, the `remote` metadata (1.6: steps another editor made,
  received as they are: kept out of history and tracking, let through the filters, and the
  plugins that append transactions add nothing), `undo`, `redo`, `undoDepth`, `redoDepth`; a
  transaction's `addToHistory`. Since Phase 52 `undoSteps(state)` lists what undo would take back, the
  last first (`UndoStep`: `{ id, name }`, this editor's own changes only), and `undoTo(id)` undoes back
  to one, that one included, as one change. A name comes from `named(name, command, { repeat? })`, or
  from `tr.setMeta(changeName, name)`, else from what the steps did; in English, for the UI to
  translate; never sent to others. `repeat` makes the last change again on the selection (a command
  made for one position or id is named with `repeat: false`; a toolbar item with `pressed`, or an
  action with `checked`, is never turned back by it), `redoOrRepeat` redoes first. The
  plugin's state is internal. Of the built-in plugins only
  `history()`, `baseKeymap()` and `listKeymap()` are exported (ADR-0008).
- The option, result and JSON types of the functions on this page are stable with them:
  `EditorOptions`, `Extension`, `ExtensionNodeSpec`, `ParseOptions`, `ContentOptions`, `EditorListener`, `DocumentTarget`, `NavigationRequest`, `FoundMatches`,
  `OpenStory`, `StoryView`, `RulerGeometry`, `DeleteUnit`, `CommentContent`, `CommentOptions`, `ChangeKind`,
  `ChangeFilter`, `ControlInsertOptions`, `ControlPropertiesPatch`, `ControlRange`,
  `ControlValue`, `ControlValueInput`, `CrossReference`, `CrossReferenceTargets`,
  `FieldDisplay`, `FieldInstruction`, `FieldPage`, `FieldSkip`, `FieldSkipReason`,
  `FindOptions`, `FindFormat`, `FindPlace`, `FindRange`, `FindResult`, `FindProblem`, `ReplaceOptions`, `ReplaceRefusal`, `ReplaceReport`, `InsertFieldOptions`,
  `TableOfContentsOptions`, `UpdateFieldsOptions`, `InsertNoteOptions`, `NoteKind`,
  `NoteNumber`, `NoteNumberOptions`, `NewPicture`, `BookmarkInfo`, `BookmarkResult`,
  `OutlineEntry`, `SectionAt`, `SectionBreakKind`, `SectionColumns`, `SectionSetup`,
  `StorySide`, `StoryVariant`, `TrackState`, `ListKind`, `Alignment`, `Justification`,
  `PageSize`, `PageMargins`, `TableCondition`; the document's parts `AbstractNumberingJSON`,
  `BorderJSON`, `CommentJSON`, `NotePropertiesJSON`, `NumberingInstanceJSON`,
  `NumberingLevelJSON`, `ParagraphPropertiesJSON`, `ThemeJSON`; schema v2's `BlockJSON`,
  `InlineJSON`, `BulletListJSON`, `OrderedListJSON`, `ListItemJSON`, `HorizontalRuleJSON`,
  `PageBreakJSON`, `HardBreakJSON`, `TextJSON`, `SimpleMarkJSON`, `LinkMarkJSON`,
  `ColorMarkJSON`, `MarkName`, `MarkNameJSON`, `SimpleMarkName`, `HeadingLevel` and
  `SAFE_LINK_PROTOCOLS`. `addComment` is the command behind `editor.commands.addComment`.

### Internal: `@folijs/core/internal`

What the other Foli packages need from core without a promise (they are installed at one version,
as exact peer dependencies, so each runs with the core it was built with). Not for apps: any
release may change it.

- The Word context and envelope: `wordContext`, `WordContext`, `WordEnvelope`, `withEnvelope`,
  `setComments`, `Story`, `StoryStep`, `StoryEditStep`, `CommentStep`, `EnvelopeStep`, `EnvelopeKey`.
- The formatting resolver: `Resolver`, `ParagraphFormat`, `RunFormat`, `ListMarker`,
  `TableFormat`, `CellFormat`, `CellPlace`, `tableConditions`, `formatNumber`.
- Clipboard fitting: `copiedDefinitions`, `fitPaste`, `fitPastedV2`, `FittedPaste`,
  `WordDefinitions`.
- The view's layout and editing helpers: `caretStop`, `sameSpot`, `controlSpot`,
  `keepTablesApart`, `noteKindOf`, `referencesIn`, `typedMarks`, `deleteSelectionKeepingTables`.
- The Word schema and validation, for `.docx`: `schema`, `checkSection`, `checkControl`, `Check`,
  `RUN_PROPERTY_MARKS`.
- `documentJSON(envelope, doc)`: an editor's document as apps get it (`getDocument`, React's
  `onChange`), foreign types written back.
- Custom types: `CUSTOM_TYPE` (the name pattern), `foreignTextOf` and `withForeignText` (the
  text a `.docx` control showed for a custom node, carried on its JSON in memory, never saved).

## `@folijs/view`

The editable view without a framework. Needs a browser DOM. Peer dependency: `@folijs/core` at
exactly its own version (since 1.0.0). Content controls: it draws the frame
and title of the control the caret is in or the pointer is over; Alt+Down (or its button) opens a
list or date picker, Space or a click changes a check box, Left and Right stop at a control's edges.

```ts
const view = new EditorView(host, editor, { editable: true, placeholder: "" });
```

`EditorViewOptions`: `editable`, `placeholder`, `resource`, `upload`, `webImage`, `paged`, `noteMark`,
`pasteMode`, `onPasteMode`.

- Makes `host` a `contenteditable` textbox (`role="textbox"`, `aria-multiline`) and renders the
  editor's state into it as `section.foli-page` elements sized from their section's page setup.
  Removes the host's children. Give the host an accessible name yourself.
- An editor holding a schema v3 document is shown as Word formats it (the blocks of
  `renderDocument`, list numbers, tracked changes as markup, opaque content shown and not
  editable) and laid out with Word's paragraph spacing and keep rules, each section on pages
  of its own setup (a section starts a new page unless it is continuous with the same setup). Copy writes the HTML as Word formats it (resolved formatting inline, headings, list
  numbers Word reads back) and Foli JSON with the styles, numbering and comments the content
  uses; paste fits Foli JSON, HTML and text to the document (`fitPaste`, `fitPastedV2`: its own
  styles by name, others added, lists of another document as lists of their own, comments
  copied, bookmarks whose names it has left out).
- `view.setOptions({ editable?, placeholder?, resource?, upload?, webImage?, zoom?, onZoom? })`: changes the
  given options. `zoom` (1.11; 0.1 to 5, default 1) draws the pages larger or smaller with CSS
  `zoom` on the view's element (positions, the selection, pointer gestures, comments and
  formatting marks follow; nothing is flowed again; printed at 100%; gone with `destroy`);
  `onZoom(zoom)` is called on Ctrl+wheel (on macOS Cmd+wheel and a trackpad pinch too) over the
  document with the next zoom, 10% for each hundred px the wheel moves: the app sets it. `view.fitZoom(
  "width" | "page")` gives the zoom that fits.
- How a paste looks (52.4): `pasteMode` (`"styles"` by default; also in `setOptions`) is used when
  nothing says, `onPasteMode(mode)` is called when the user makes another the default.
  `editor.storyView` has, for the open story or the body: `paste(data, mode?)`; `pasteOffer`, the last
  paste while it can be switched (`PasteOffer`: `mode`, `modes`, `pos`), else null; `switchPaste(mode)`,
  in place, still one undo step, or false, nothing changed; `dismissPaste()`; `pasteMode` and `setPasteMode(mode)`; and
  `caretRect(pos)`, where a caret is drawn (viewport px).
  `preview(command)` (optional; Phase 55) draws the document as a command of its look (`setTheme`,
  `applyStyleSet`, `setDocumentSpacing`) would leave it, until `preview(null)`, any change of the document,
  fields being updated, the window losing focus or printing; no transaction, nothing sent or in the undo list. False, and nothing
  shown, in a document of over 2,000 blocks, during a composition, or for a command that changes nothing.
- `view.wideTables()` (47.3): the body's tables drawn past their text's edge, as Word draws them
  too (fixed columns, or a width of their own wider than the page), each `{ index, page, by }`:
  its place among the document's top-level nodes, the page it starts on (0-based), and how far it
  goes, in points. To tell whoever made it, a person or an agent.
- `view.rulerGeometry()` (31.1; also `editor.storyView.rulerGeometry`, optional there): where a
  ruler's parts are on the screen for the caret, in client px, read when called (it follows
  scrolling and the zoom; `RulerGeometry`): `pxPerTwip`; `gutter` (its width, inside the left
  margin, or the right one when `mirrored`); `mirrored` (42.5: an even page of a document
  with mirrored margins, whose left margin is the section's right one); `page` (`index` from 0, `left`, `top`, `right`, `bottom`); `margins` (the text area's
  edges as the page's section sets them: the left one after the gutter, the top and bottom ones
  as set even where a taller header or footer pushes the text); `text` (what the caret's
  paragraph lines up in: its column, or its table cell's content); `paragraph` (`left`, the
  hanging marker, `firstLine` and `right` indent positions as drawn, a table style's indents
  included, and `tabs` as `setTabStops` takes them with their `x`: `position` in points from
  `text.left`, `alignment`, `leader`; null when the caret is in no paragraph, as in a node
  selection); `table` (the top-level body table the caret is in: `pos`, `left` and each grid
  column's `right` edge with its `width` in twips as drawn, what `setColumnWidth` takes; `fitted`
  when they are not its grid, narrowed to the page; null
  outside one, in a nested table, and in a header, footer or note). Null with `paged: false` and
  before the first layout.
  `upload(file)`: where pasted and dropped image files go (ADR-0006's upload hook), resolving to
  the URL the app stores the file at (or a `data:` URL, opting in) or `{ src, alt?, decorative? }`;
  without it image files are not pasted or dropped. `view.insertFiles(files)` inserts image files
  where the selection is now through it (that place mapped through changes made during the
  upload), at their natural size no wider than the page's text, and resolves to how many it
  inserted (never rejects: a failed upload is skipped, reported on the console); a picture
  inserted without alt text is marked. The images pasted HTML holds (`data:`) go through it too;
  without it they are kept in the document, up to 3 MB each and 10 MB in all.
  `webImage(url)`: an image pasted HTML names by a web address: resolves to the URL to show it from
  (one the app stored it at, a `data:` URL, or `url` itself: the document then links to it, every
  reader fetches it, and `.docx` export too), to `{ src, alt?, decorative? }`, or to null for none.
  Asked once a paste for an address, however many pictures show it. Without it, or for null or a
  failure, the picture is a box with its alt text; the view never fetches the address itself.
  `resource(key, resource)`: the URL to show a picture's image from (`key` in the document's
  `resources`); undefined for a key: the resource's own image `data:` URL or web/`blob:` URL,
  else a box of the picture's size with its alt text; `null` (or "") for a key: that box. A web
  URL in a JSON document is fetched as soon as it is shown (with no referrer): an app that
  must not fetch them returns `null` for such resources. A new resolver draws every picture
  again (after a running composition, the selection kept); `resource: null` clears it.
- Pictures are drawn in their line at their size (96 px per inch), as `img` (with their alt
  text; a decorative one an empty alt) inside a non-editable span, one position in the text;
  one without alt text and not decorative is named "Picture without alt text" (`NO_ALT_LABEL`)
  and marked (`data-foli-no-alt`, a dashed outline, not printed). A click selects a picture (a
  node selection, outlined); dragging the handle at its corner resizes it with its aspect ratio
  kept (`setPictureSize` on release; Escape cancels). An image pasted alone (no text: a
  screenshot) and image files dropped go in through `upload`.
- A floating picture (`float`) is drawn first in its paragraph and the lines go around it: square
  (tight and through as square) as a CSS float on its side, top and bottom as a float as wide as
  the paragraph, behind and in front of text absolutely positioned on its page (pages are
  `position: relative; isolation: isolate`). A click on it selects it at its place in the text
  (an empty anchor there); its outline and handle are on the picture.
- Every page shows its header and footer (`.foli-region`, `.foli-header`, `.foli-footer`), page
  fields filled. `view.openStory("header" | "footer", page?)` opens one for editing on its page (a
  double click in the page's margin does too; made if the page has none), `view.closeStory()`
  leaves it, as Escape and a press on the page do. Meanwhile the host has the class
  `foli-in-story`, is read-only and the text is dimmed; `view.focus()` focuses the story.
  `paged: false` (when the view is made) gives one flow without pages, what the open story uses.
- `layout` (37.4, when the view is made: `"print"` by default): `"web"` draws the body in one
  flow as wide as the host (Web Layout: no pages, headers, footers or notes; the host gets
  `data-foli-layout="web"`); `"read"` (Read Mode) is read-only whatever `editable` says, the text
  in columns as high as `--foli-read-height` (default the window's less 160px), turned a screen
  at a time by the arrows (as they point), Page Up, Page Down and Space (in reading order), Home
  and End to the ends; going to a place (find, the navigation pane, `reveal`) turns to its
  screen, and a resize keeps a whole screen shown. `view.layout` says which. Without pages,
  headers, footers and notes cannot be opened (Word switches to Print Layout for them; the app
  does: `setViewLayout("print")`). A story's view (`paged: false`) has none.
- Footnotes sit at the foot of their references' pages, endnotes after the text. Double click a
  note or its reference's number, or press Shift+Alt+N at the reference, to edit the note where it
  is (`view.openNote(id?)`); Shift+Alt+N goes back to the reference, Escape to where the caret was.
  Ctrl+Alt+F and Ctrl+Alt+D insert a footnote and an endnote, as in Word.
- Fields show their results; a code range (a field nested in it too) is not drawn and the caret
  does not rest in it. A field the selection is in is shaded (`data-foli-field-selected`, not
  printed). F9 updates the field at the caret or those selected, Ctrl+A then F9 all of them;
  Alt+F9 shows and hides codes for the whole document, headers and footers too (results and
  paragraphs wholly inside them then take no room). `view.updateFields(options?, editor?)` does it
  from code: `updateFields` with this view's pages, then once more for what depends on the pages
  those results moved, in one undo step. `view.print()` (also `editor.storyView.print()`, 37.2) updates every field and opens the browser's
  print dialog, which prints the pages `@folijs/pdf`'s `exportPdf` gives (the same print rules); a
  browser's own Print menu does not update them.
- Finding (11.11): `view.showMatches({ query, matchCase, wholeWord, matches, current, scroll })`
  marks
  matches (null: none) with the CSS Custom Highlight API (`::highlight(foli-find)` and
  `foli-find-current`): nothing is added to the DOM or the document, and it does not print. Only
  pages near the window carry marks. `view.reveal({ story, from, to }, { focus })` selects and
  scrolls there, opening a header, footer or note where it is and leaving it for the body;
  `view.goToPage(n, { focus })`. `view.hint({ story, from, to }, { ms })` (1.3) scrolls there and
  marks the range for `ms` (default 2000) with `::highlight(foli-hint)`, then one lighter step,
  `foli-hint-fading`, for 0.4 s, without touching the document, the selection, undo or the
  focus; the range follows edits and goes with its text; a new hint replaces it; under
  `prefers-reduced-motion` it goes without the fading step. A point (`from === to`) shows its
  paragraph. A header's, footer's or note's range (`story`) marks the copies the pages near the
  window draw, without opening the story (the story being edited hints in its own view), and
  ends when the story changes. An app themes it with `::highlight(foli-hint)` and
  `::highlight(foli-hint-fading)`.
  All four are on `editor.storyView` too (`hint` is optional there). Ctrl+F, Ctrl+H, Ctrl+G,
  F3, Shift+F3 and Ctrl+Shift+F5 go to `editor.navigation` when something has set it, and are
  otherwise left to the browser.
- `view.focus()`: focuses the host, shows the editor's selection, scrolls it into view.
- `view.destroy()`: removes listeners, injected styles and the attributes it added; empties the
  host.
- Clipboard: copy writes Foli JSON (`FOLI_MIME`), HTML and plain text; paste prefers Foli JSON,
  then HTML (`htmlToDoc`, read as schema v2 `DocJSON`, never `innerHTML`: lists at any depth,
  Word's and other editors' lists, rules, safe links, colors, alignment; the paste itself also reads
  tables and pictures, which v2 has no node for; fitted with `fitPastedV2`),
  then text (`textToDoc`: one paragraph per line, fitted with `fitPaste`). Content with an
  opaque block at either end goes in as whole blocks at the caret (or replaces an empty
  paragraph). A copy holding custom nodes or marks also carries its Foli JSON in the HTML (a
  `data-foli-clipboard` attribute on a wrapping `div`, read back before the HTML itself), since
  some browsers (Firefox) give a paste only HTML and text; plain text gets a node's
  `text(attrs)`; the HTML has a custom node's text, not its node view.
  Plain text that is one URL (`autolinkHref`) becomes a link: over selected text inside one
  block that text is linked, otherwise the URL is inserted as linked text; not on paste as
  plain text (Ctrl/Cmd+Shift+V), nor when the clipboard holds Foli JSON.
  `view.paste(data, autolink = true)` pastes clipboard data from code.
- Links: a click places the caret (no navigation, read-only mode too); Ctrl+click (Cmd+click
  on Apple platforms) opens the link's href, read from the document, in a new tab with
  `noopener,noreferrer`, and goes to the bookmark a link to one names (a link's anchor, a table
  of contents' entry, `HYPERLINK \l`, a cross-reference with `\h`).
- The editing host gets `translate="no"` (and so do `renderDocument`'s pages): a browser's page
  translation would rewrite the text, which the view would read back as typing. `destroy()`
  gives the host its own `translate` back.
- `keyName(event)`: the key name `handleKey` expects (`"Mod-b"`, `"Shift-Enter"`); with Mod or Alt
  a letter or digit is named by its physical key when the character is not a–z or 0–9
  (`Alt-Shift-n` for Option+Shift+N on macOS), except a character AltGr types on Windows and Linux
  (`Mod-Alt-[`). With Mod, the =, period and comma keys are named by their place, as a US
  keyboard types them (`Mod-=`, `Mod-Shift-+`, `Mod-Shift->`, `Mod-Shift-<`), for Word's keys.
  Every built-in key: [keyboard.md](keyboard.md).
- Fonts (48.4). Foli ships and loads none. `loadSubstituteFonts(url, doc?)`: adds the free fonts
  that stand in for Word's to the page (Roboto for Aptos, Aptos Display and Aptos Narrow, scaled
  to their widths and with their line height; Carlito for Calibri, Caladea for Cambria, Arimo for
  Arial, Tinos for Times New Roman, Cousine for Courier New, Gelasio for Georgia) and returns what
  takes them away. `url(file)` gives each file's address, or null to leave it out; `file` is named
  as in the `@fontsource` packages, `@fontsource/roboto/files/roboto-latin-400-normal.woff2`. A
  browser gets a file only when text needs it. `substituteFontFaces(url)`: the same as CSS text,
  for an app's own style sheet or `exportPdf`'s `styles`. `shownFont(font, doc?)`: what a font is
  drawn in on the page: its own name, the free font's, or null for one the browser chooses.
- `measureImageFile(file, doc)`: an image file's natural size in CSS px from a local object URL
  (null when the browser cannot show it); `textWidthEmu(state)`: the widest a picture is
  inserted, in EMU (the last section's text width: shortcut, not the caret's section);
  `EMU_PER_PX` (9525). For an app's own picture insert, as the toolbar's dialog does it.
- `renderDocument(document, container, { review?, resource?, fieldCodes?, extensions?, lang? }): DocumentPages` (`extensions`: custom nodes and marks drawn with their views, 19.3; `lang`, 42.7:
  the language of text the document gives none, written as `container`'s `lang` while the pages
  are shown unless it has one, the document's default language first; left out, the web page's;
  a read-only view, no
  editor; `RenderDocumentOptions`): lays a schema v3 document out on
  pages (`.foli-word-page`, `WORD_PAGE_CLASS`) appended to `container`, formatted as Word
  formats it. `review`: `"markup"` (default: insertions underlined, deletions struck through,
  in the author's color, titled "Inserted/Deleted by …, date"), `"simple"` or `"final"` (as if
  accepted; no change bar here: the editor's view draws it). `DocumentPages`: `pages`, `pageOf(index)` and `lineOf(index)`
  (where the top-level node at `index` starts: the page, 0-based, and the line on that page,
  1-based), `fieldLayout` (the pages as `updateFields` takes them: a position's page is the one
  its top-level block starts on), `wideTables()` (47.3: the tables drawn past their text's edge,
  as Word draws them too: `index`, `page`, 0-based, and `by`, in points), `printStyles()` (the editor's print rules for these pages, for a
  web page holding them alone), `destroy()`. Measures as it is called: render after the document's fonts have
  loaded (`document.fonts.ready`), into a container that is laid out and not scaled. See
  [architecture.md](architecture.md#word-pages-packagesviewsrcword-86b).

### View extensions

A `ViewExtension` is an `Extension` with view hooks (ADR-0008, 12.4). Give it to
`createEditor({ extensions })` (React: the `extensions` prop) like any extension; every
`EditorView` of that editor (a header, footer or note open on its page too) reads the hooks from
`editor.extensions`.

```ts
const acme: ViewExtension = {
  name: "acme",
  nodes: { "acme:mention": { inline: true, attrs: { label: {} }, text: (a) => `@${a.label}` } },
  nodeViews: {
    "acme:mention": {
      render: (node, { h }) => h("span", { class: "chip" }, `@${node.attrs.label}`),
    },
  },
  markViews: { "acme:topic": (mark) => ({ class: "topic", title: String(mark.attrs.topic) }) },
  decorations: (state) => [{ from: 1, to: 4, attrs: { class: "hit" } }],
  view: (view) => ({ update(view, previous) {}, destroy() {} }),
};
```

- `nodeViews: Record<type, NodeView>`: `NodeView` is `{ render(node, dom): Node; split?;
  destroy?(dom) }`. `render` is called whenever the node is drawn (again): a changed node, or a
  block split differently; `destroy` gets what `render` returned once the view no longer shows it
  (the node changed, was deleted or split again, or the view was destroyed). The drawing may
  change after `render` (content loaded later, a chart library drawing): the view never reads a
  node view's DOM back, so such changes are not input. The view puts what it returns in an element with `data-foli-custom="<type>"` and
  `contenteditable="false"`: one caret position, selected and deleted whole. Inline: in its line,
  with the run's formatting, and the line wraps around it as the browser sizes it. Block: on the
  pages, measured and placed by the flow; one that does not fit in what is left of a page splits
  between its root element's children (each page's part drawn by `render` again and clipped to its
  rows, the parts after the first `aria-hidden` and `inert`: their links and controls are not
  second tab stops), unless `split: false`, which keeps it whole on
  the next page (one taller than a page is then cut by the page). Without a node view a custom
  node is drawn as its `text(attrs)`.
- `NodeViewDOM` (`dom`): `document` and `h(tag, attrs?, ...children)`, which makes an element with
  attributes and children (strings become text nodes). **Never build a node view from HTML**
  (`innerHTML`, `insertAdjacentHTML`) with the node's attributes: they come from documents and
  pastes. `h` makes only content elements (an allowlist: text-level and flow elements, lists,
  tables, `details`, `figure`, `img`, `picture`, `video`, `audio`, `canvas`, `button`; no
  `script`, `style`, `base`, `meta`, `link`, `form`, frames, `template` or SVG) and refuses (a
  `TypeError`) `on*` handlers, `contenteditable`, `srcdoc`, the view's own `data-foli-*`
  attributes, URL attributes (`href`, `src`, `action`, `formaction`, `poster`, `background`, each
  URL of `srcset` and `ping`) that are not safe links (`isSafeHref`), a `style` that fetches or
  runs anything (`url(`, `image-set`, `expression`, `@import`, backslash escapes) and classes
  starting with `foli-`. What `render` returns is used as it is: a node built another way is not
  checked (extension code is trusted; the node's attributes are not). Do not put attribute values
  in `id` or `name`: an element with a document-chosen `id` or `name` can shadow globals and
  `document` properties (DOM clobbering).
- `markViews: Record<type, MarkView>`: `MarkView` is `(mark) => DecorationAttrs`, put on every run
  of the mark. Without one a run of a custom mark is still named for CSS: `data-foli-mark` holds
  its custom marks' types, space separated (`[data-foli-mark~="acme:topic"]`); a foreign mark's
  original type too.
- `decorations(state): Decoration[]`: asked after every transaction, so keep it cheap (compute in
  a plugin's state, as the playground's `/extension.html` does). `Decoration` is
  `{ from, to, node?, attrs: DecorationAttrs }` in body positions: the text and inline leaves from
  `from` to `to`, split into runs of their own, or with `node: true` the node at `from` (a
  paragraph, on each page it is on, a custom block, or an inline leaf). `DecorationAttrs`:
  `class` (added), `style` (appended) and any other attribute (set), checked as `h` checks them.
  A decoration with a refused attribute is left out and reported. Decorations never change the
  document, the clipboard or what the view reads back. Only the
  blocks whose decorations changed are drawn again (and measured, like an edited block).
- `view(editorView): PluginView`: called when a view of the editor is made, after its first
  render; `PluginView` is `{ update?(view, previous), destroy? }`: `update` after each change the
  view has drawn (`previous` is the state before), `destroy` when the view is destroyed.
- A hook that throws (`render`, a mark view, `decorations`, `view`, `update`, `destroy`) is
  reported with `console.error` and left out (a node view's node is then drawn as its text); the
  editor and the view go on. The same for an editor's `subscribe` listeners: one that throws does
  not keep the others from the change.

## `@folijs/docx`

`.docx` import and lossless export. No DOM: runs in the browser, workers and Node 20.12+. Peer
dependency: `@folijs/core` at exactly its own version (since 1.0.0).
Details (what import keeps, what export writes, limits): the
[package README](../packages/docx/README.md).

- `importDocx(bytes, options?): Promise<DocxImport>`: reads a `.docx` (`Uint8Array`) into a
  schema v5 document. `DocxImport`: `{ document, package, report, trackRevisions }`, the
  validated document, the package it was read from (keep it with the document for export),
  `ImportReport` (`opaque`, `dropped`, `unmodeled`, `unmodeledCount`, `picturesWithoutAlt`) and whether Word tracks
  changes in it (`w:trackRevisions`; since 1.6 also the document's `settings.trackRevisions`,
  which makes it schema 7). `options` are `readPackage`'s.
- `importPackage(pkg): DocxImport`: the same from a package already read.
- `packageTheme(pkg): NamedTheme | undefined`: the theme the file came with, by its own name, for the
  toolbar's `themes` (Phase 55).
- `exportDocx(document, package?, options?): Promise<Uint8Array>`: the document as a `.docx`.
  With the package it was imported from, the parts Foli does not edit come back byte for byte
  and unchanged elements verbatim; without one, a new package is made (a document that refers
  to parts of its original package then fails). `ExportOptions`: `trackRevisions` (whether Word
  tracks changes in the file; left out, as the document's `settings.trackRevisions` says, else
  as the package has it), `resource(key, resource)` (the
  bytes of a picture's image the package does not hold and no `data:` URL gives: an app's
  upload; undefined: in a browser the resource's web or `blob:` `url` is fetched, with no
  referrer, one at a time, each at most 50 MB and 30 s and of an image's type, where the other
  site allows it (CORS) and the page's Content Security Policy does (`connect-src`, not only the
  `img-src` that shows it; `blob:` too); never on a server; with
  no bytes, or `null` (do not fetch it), the export fails rather than drop the picture), `extensions` (the custom types: their `text(attrs)`
  is what a node's control shows), `asDocument` (a `.docm`, `.dotm` or `.dotx` written as a
  plain `.docx`: its main part a document's, its VBA project left out) and `dropped(parts)`
  (the parts `asDocument` left out, to tell the user). The document's `properties` (schema 14)
  are read from `docProps/core.xml` and written back into it where they changed (the rest of
  the part as it was), or into a new part where the package has none; left out, the part stays
  as it is. Custom nodes and marks go out as content controls tagged
  `foli:` and the type and attributes as JSON (ADR-0008): a node a plain text control, contents
  locked, showing its text (a block node one around a paragraph); each run of a mark a rich text
  control. A tag over 255 characters throws a `DocxError` naming the type. `importDocx` turns
  such controls back into the nodes and marks, with or without the extension, when nothing else
  is in them (a node's control: text runs formatted alike; a block node's: one plain paragraph
  with nothing of its own; a mark's: anything, not empty); otherwise they stay content controls.
  A node read without its extension keeps the control's text for the next export while in
  memory; one loaded from JSON writes `[type]`.
- `packageImages(pkg): PackageImages`: URLs for the pictures' images in a package
  (`url(key, resource?)`, of the part `resource` names when it has its recorded `size`, made once each; `revoke()` frees them): `EditorView`'s `resource`
  option for a document imported from that package. Raster images (PNG, JPEG, GIF, WebP, BMP)
  get object URLs; an SVG a `data:` URL (a `blob:` SVG opened on its own would run its scripts
  as the app's origin); EMF, WMF and TIFF none (their box is shown).
- `embedImages(document, pkg, { perImage?, perDocument? }?): KeptImages` (46.1): the document with
  its package's images in it, so its pictures show after a reload, for a collaborator and in an
  export without the package. Each resource without a `url` or `data` gets its part's bytes as a
  `data:` URL (EMF, WMF and TIFF too: browsers show their box, the export writes them). Over
  `perImage` (default 3 000 000 bytes) or past `perDocument` (default 10 000 000, the image data
  the document already has counted), or not in the package, a resource is left as it was and
  listed in `skipped` (`SkippedImage`: `key`, `reason`: `too-large`, `over-budget`, `missing` or
  `invalid`, `size`). The document given is not changed.
- `uploadImages(document, pkg, upload): Promise<KeptImages>` (46.2): the same with the images
  where the app stores them, for large documents and collaboration: `upload(bytes, contentType)`
  gets each image a resource without a `url` or `data` names and returns the `http:` or `https:`
  URL it is served from, written as the resource's `url`. Four at a time. One that fails, or
  gives no such URL, is left as it was and listed in `skipped` (`reason: "failed"`, `error`), the
  others done: call it again with the document returned to try only those. The bytes and type
  come from the file: serve them with `X-Content-Type-Options: nosniff`, SVGs not from your app's
  origin.
- `readPackage(bytes, options?): Promise<DocxPackage>`: the zip, parts, content types and
  relationships (`ReadPackageOptions`: the zip limits `maxEntries` and `maxSize`, `ZipLimits`,
  and `maxDepth`); `DocxPackage`, `DocxPart`, `NewPart`, `Relationship`.
- `parseXml(source, options?): XmlDocument`: the XML reader that keeps every node's offsets in
  the source (`ParseXmlOptions`; `XmlNode`: `XmlElement`, `XmlText` or `XmlOther`, with `XmlName`
  and `XmlAttribute`).
- Errors: `DocxError` (not a WordprocessingML document, the message naming its root; content
  export cannot write), `ZipError` (the container), `XmlError` (with the `offset`).

## `@folijs/agent`

An LLM agent reads and edits a document by block handles; every edit is a tracked change
(Phase 13). **Unstable: 0.x, outside the 1.0 promise of the packages above; its API may change
in any 0.x release.** No DOM and no Node built-ins. Peer dependency: `@folijs/core` at an exact
version. Details, the read format and examples: the
[package README](../packages/agent/README.md).

- `openSession(document, { author, extensions?, review?, untracked? }): Session`: opens a document (validated and
  migrated as `createEditor` does) with tracking on in `author`'s name. Throws on a document
  that does not validate and on an empty author; no method of a `Session` throws (a
  checkpoint's `rollback` and `release` do, when used twice).
- Every `Session` method but `document`, `styles` and `controls` returns a `Result`:
  `{ ok: true, … }` or a `Refusal` `{ ok: false, code, message }`, the message written for the
  model. Codes: `unknown-handle`, `gone`, `not-a-paragraph`, `no-match`, `several-matches`,
  `unknown-style`, `unknown-control`, `read-only`, `invalid`, `refused`.
- Reading: `read({ from?, limit? })` → `ReadResult` `{ text, blocks, next }`: the body as it
  would be with every change accepted, a line per block starting with its handle (`[b7]`);
  `block(handle)` → `{ block, text }`. `Block`: `handle`, `kind` (`paragraph`, `table`,
  `other`), `style`, `number`, `text`, `rows`, `columns`, `cell` (`{ table, row, column }`),
  `depth`, `changed`, `comments`. `formatBlocks(blocks)` makes the text from blocks.
- Editing, each returning `Changed` `{ blocks, text }` for what it changed (`deleteBlock`
  only `{ text }`, a sentence):
  `replaceText(handle, find, replacement, { all? })` (also `replaced`, `refused`),
  `insertAfter` and `insertBefore(handle, paragraphs)` (`NewParagraph`: a string or
  `{ text, style? }`, one or a list), `deleteBlock(handle)`,
  `setStyle(handle, style)`, `comment(handle, text, { on? })` (also `comment`, its id);
  `styles()` lists the paragraph styles' names.
- Templates: `controls()` → `Control[]` (`id`, `name`, `tag`, `title`, `kind`, `value`,
  `empty`, `items`, `readOnly`, `block`); `fillControl(name, value)`, by id, else tag, else
  title (also `controls`, as they are now, and `unfilled`: `Unfilled[]`, those of the name
  that did not take the value); `updateFields({ data?, contents? })` → core's `FieldsReport` and `text`
  (a table of contents is built again only with `contents: true`); `checkpoint()` →
  `Checkpoint` (`rollback()` takes back every edit since, handles included; `release()` keeps
  them); `target(handle)` → `{ target }`, the block's content as a `DocumentTarget` of
  `session.editor`, for core's `hint` or `goTo` in a view of that editor (0.3).
- `session.document()`: the document to save or export. `session.editor`: the headless editor
  under the session, for what it has no operation for; `session.author`.
- Tables (0.4, 23.3): `insertTable(handle, cells, { where?, header?, style? })`,
  `insertRows(table, row, cells, where?)`, `deleteRows(table, rows)`, `setCells(table,
  CellText[])` (`{ row, column, text }`), `tableStyles()`, `setTableStyle(table, style | null)`,
  `shadeCells(table, fill | null, ShadeOptions?)` (`{ row?, column? }`), `setHeaderRows(table,
  count)`; a table by its handle or a cell paragraph's, rows and columns as `read` numbers them.
- Formatting (0.4, 23.4, 43.2): `formatText(handle, TextFormat, { on?, all? })` (`bold`,
  `italic`, `underline` true, false or one of core's `UNDERLINE_STYLES`, `strike`,
  `doubleStrike`, `caps`, `smallCaps`, `hidden`, `noProof`, `script` "superscript",
  "subscript" or "baseline", `font`, `size` in points, `color` RRGGBB, `highlight` by Word's
  name, `spacing` and `position` in points, `language` a BCP 47 tag, `link`, `case` "sentence",
  "lower", "upper", "title" or "toggle" (a tracked deletion and insertion), `clear` true
  (Ctrl+Space, first); null gives font, size, color, spacing, position or language back to the
  style, takes highlight and link off); `read({ formatting: true })` fills `Block.formatting`.
- Paragraphs (0.4, 23.5, 43.2): `formatParagraphs(handles, ParagraphFormat)` (`align` left,
  center, right or justify; `lineSpacing` a multiple, `{ exactly }` or `{ atLeast }` points;
  `spaceBefore`, `spaceAfter` in points; `indent` "more" or "less"; `indentLeft`,
  `indentRight`, `firstLine` in points (negative: hanging); `list` "bullet", "numbered",
  null or a `ListFormat` (`{ bullet: "–" }`, `{ number: "(a)" }`, or `{ levels: ["1.", "1.1", "(a)"],
  styles?: ["Heading 1", …] }`, each number as its first one looks); `numbering` "restart",
  "continue" or the number to start at (both 51.6; a list or a style that is there changes only in
  an `untracked` session); `keepWithNext`, `keepLines`, `widowControl`, `pageBreakBefore`, `contextualSpacing`,
  `suppressLineNumbers`, `noHyphenation`; `outlineLevel` 1 to 9 or null; `tabs` `{ set?: [{
  position, alignment?, leader? }], clear?: positions | "all" }`; `borders` `{ sides, style?,
  width?, color? }` or null; `shading` a fill RRGGBB or null); `Block.formatting` starts with
  the paragraph's own properties.
- Inserting (0.4, 23.6): `insertItem(handle, InsertItem, { where? })` (`picture` with `data`,
  `alt`, `contentType?`, `width?`, `height?` in points; `pageBreak`; `sectionBreak` with
  `start?`; `horizontalRule`; `footnote` and `endnote` with `text`, `on?`); `imageInfo(bytes)`,
  a PNG's, JPEG's or GIF's size and type. `agentTools(session, ToolHost?)`: `picture(path)`
  gives the `insert` tool an image's bytes. 43.4 adds, each tracked: `columnBreak`,
  `blankPage`, `pageNumber`, `date` (`format?`, a Word date picture), `tableOfContents`
  (`levels?`, `hyperlinks?`), `caption` (`label?`, `text?`; `where: "before"` above),
  `tableOfFigures` (`label?`), `crossReference` (`to`: a heading's handle or a bookmark's
  name, `show?` "text", "page" or "number"), `textBox` (`text?`, `width?`, `height?` in
  points, `inline?`), `shape` (`geometry`, a DrawingML preset, `width?`, `height?`),
  `equation` (`math`, its linear form); the inline ones after `on?` text. Untracked, so only
  in an `untracked` session (`Changed.untracked`): `bookmark` (`name`, `on?`, `remove?`),
  `contentControl` (`control`: `ContentControlKind`, `title?`, `tag?`, `items?`) and
  `coverPage` (`design`, one of core's `COVER_PAGES`, or null to remove it); and the
  session's `addControlItem(name)` (a repeating section's item) and
  `setControlProperties(name, ControlPropertiesChange)` (`title`, `tag`, `lock`, `items`,
  `dateFormat`, `multiLine`). A header's or footer's handle takes pictures, lines, page
  numbers, dates and equations. A tool's `untrackedParts` (`kinds` of `what`, `options`,
  `methods`, `on`, `off`) is what `toolsFor` leaves out of a session that refuses untracked
  edits, ending its description with `off` (`insert`'s bookmark, content control and cover
  page; `fill_control`'s `addItem` and `properties`).
- Headers and footers (0.4, 23.7): `read({ headers: true })` appends them (`Block.story`:
  `{ id, kind }`); their handles (`h…`, `f…`) work with the operations but `comment`, breaks and notes (a
  header's content controls are not listed or filled), and `target` gives their story's id.
- Review (0.4, 23.8): `openSession(document, { review: true })`; `session.reviewing`;
  `changes()` → `{ changes: ChangeInfo[], text }` (`id`, `kind`, `author`, `date`, `block`,
  `text`); `acceptChanges(ids | "all", { author? })`, `rejectChanges(…)`; the `review` tool,
  only in `toolsFor(session)` of a reviewing session.
- The read format (0.4, 23.9): a picture with alt text reads `[picture: its alt text]` (43.7:
  `[picture o1: its alt text]`, with its handle); a table's
  line gives its style and header rows (`Block.tableStyle`, `Block.headerRows`), and "wider than
  the page by 2.1 in" when its widths are wider than its section's text (47.3, `Block.wider`); `deleteBlock`
  says whether it was a tracked deletion or one's own insertion removed.
- Moving and replacing everywhere (43.8): `moveBlock(handle, to, where?)` → `Changed`, a body
  block (a heading with what is under it) after or before `to`, through core's `moveBlocks`: a
  tracked move, the moved blocks under new handles, each refusal naming its rule; a note's
  reference is refused, or with `untracked: true` moved untracked (`Changed.untracked`); `replaceText(null, find, replacement,
  ReplaceOptions?)` replaces in the whole document (core's `replaceAll`: the body, headers,
  footers, notes; 500 places at most); `ReplaceOptions` also takes `matchCase` (default true;
  false follows the found text's capitals) and `wholeWord`, and since Phase 54 `codes`, `wildcards`,
  `format` and `give` (`TextLook`: `formatText`'s names, and a paragraph or character `style`).
- Page setup and untracked edits (43.3, ADR-0024): `pageSetup(handle | null, PageSetup)` →
  `Changed`: the section `handle`'s block is in, or every section (null), tracked as
  `w:sectPrChange` (`margins`, `orientation`, `size`, `columns`, `start`, `lineNumbers`,
  `pageBorders`, in points; `removeBreak`); and the document's `mirrorMargins`, `hyphenation`,
  `defaultTabStop`, `pageColor`, `watermark` (`WatermarkSetup`: text, or a picture's bytes),
  `properties`, which Word cannot track: refused (`refused`) unless the session was opened with
  `untracked: true` (`session.untracked`), then made with tracking off for their one
  transaction and named in `Changed.untracked` and its text. `toolsFor(session)` takes
  `untracked` beside `reviewing`; a tool that makes such changes (`page_setup`, `edit_table`, `object`) ends
  its description with what the session does with them.
- Objects (43.7): `read` names each picture, text box, shape, chart, SmartArt graphic and
  equation of the body with a handle (`[picture o1: Logo]`, `[text box o2]`); a text box's or
  shape's text follows the body, its blocks `t1`… (`Block.story.kind` `"textBox"`), edited by
  the text operations. `object(handle, ObjectChange?)` → `Changed`: with no change, the object
  in words; `delete` and `picture` (`{ data, contentType? }`: Change Picture, width and layout
  kept) tracked, each alone; `alt`, `decorative`, `width`, `height` (points; one keeps the
  proportions), `crop` (percentages), `rotation` (degrees), `wrap`, `position` (a preset or
  `{ x, y }`), `movesWithText`, `distance`, `order`, `align`, `fill`, `outline`, `gradient`,
  `shadow`, `adjust`, `addText` untracked (`untracked: true` only), all or nothing.
- Table Design and Layout (43.5): `setTableProperties(handle, TableFormat, { row?, column? })`
  (lengths in points: the table's `width` or a percent `"50%"`, `alignment`, `indent`,
  `cellSpacing`, `margins`, `autoResize` and Table Style Options `headerRow`, `totalRow`,
  `bandedRows`, `firstColumn`, `lastColumn`, `bandedColumns`; rows' `rowHeight` (at least, or
  `{ exactly }`) and `allowBreak`; cells' `cellWidth`, `verticalAlign`, `cellMargins`,
  `wrapText`, `textDirection` horizontal, down or up) and `setCellBorders(handle, CellBorders,
  { row?, column? })` (`sides` as Word's Borders menu, `style`, `width` in points, `color`),
  tracked as `w:tblPrChange`, `w:trPrChange`, `w:tcPrChange`; untracked (refused unless the
  session is `untracked`): `insertColumns(handle, column, count?, where?)`,
  `deleteColumns(handle, column, count?)`, `mergeCells(handle, [CellPlace, CellPlace])`,
  `splitCell(handle, row, column)`, `setColumnWidth(handle, column, width)`,
  `autoFitTable(handle, "contents" | "window" | "fixed" | "distribute")`, each one undo step;
  a merge or split over rows inserted or deleted as tracked changes is refused. The
  `edit_table` tool's actions `borders`, `properties`, `insert_columns`, `delete_columns`,
  `merge_cells`, `split_cell`, `column_width`, `autofit` (Distribute Columns its mode).
- The rest of Table Layout (53.9): `setFormula(table, row, column, formula, format?)`, tracked; untracked:
  `sortTable(table, [{ column, type?, descending? }], { header?, to? })` (columns from 1; `to`: the paragraphs from
  the first handle to that one), `textToTable(first, last, separator?)`, `tableToText(table, separator?)`,
  `splitTable(table, row)`, `insertCell` and `deleteCell(table, row, column, shift?)` (`"row"` or
  `"column"`: what shifts), `splitCell(table, row, column, { rows, columns })`. `edit_table`'s `formula`,
  `sort`, `text_to_table`, `to_text`, `split_table`, `insert_cell`, `delete_cell`. A refusal says what is in the way.
- Core's
  `setCellBorders(preset, pen?, toggle?)`: `toggle` false always draws the edges.
- Headers, footers, notes and comments (43.6): `PageSetup` takes `header` and `footer`
  (`StorySetup` `{ variant?: "default" | "first" | "even", linked? }`: without `linked`, one
  added empty where the section shows none; `linked: false` the section's own copy, `true`
  untracked), `differentFirstPage` (tracked), and the document's `differentOddEven`, `notes`
  (`{ kind?, position?, format?, start?, restart? }`) and `convertNotes` ("footnote" or
  "endnote"), untracked. `read({ notes: true })` appends the notes' text (handles `n…`,
  `Block.story.kind` "footnote" or "endnote"); `replaceText(handle, "", text)` fills an empty
  paragraph. `comments()` → `{ comments: CommentInfo[], text }` (`id`, `author`, `date`,
  `parent`, `resolved`, `block`, `on`, `text`); `replyToComment(id, text)` (also `comment`),
  `resolveComment(id, resolved?)`, `editComment(id, text)`, `deleteComment(id)`, each
  `Changed`; editing or deleting another author's comment needs `review: true`.
- Tools for a model (0.4, ADR-0013): `agentTools(session, host?)` → `AgentTool[]` (`name`,
  `description`, `inputSchema`, `run(args)` → `ToolAnswer` `{ text, isError? }`, arguments
  checked first); `AGENT_TOOLS`: `ToolDefinition[]`, the same over any session
  (`run(session, args, host?)`, and `methods`: `ScriptMethod[]`, code mode's); `toolsFor({
  reviewing, untracked? })`, those a session's options give; `INSTRUCTIONS`, said to the model
  once (43.9: also handles of objects and stories, moving, replacing everywhere, others'
  comments and what an untracked answer means); `READ_LIMIT` (200); `invalid(value, schema)`,
  why arguments do not fit a `JsonSchema`, or null.

## `@folijs/mcp`

An MCP server over `@folijs/agent` (Phase 14, ADR-0009). **Unstable: 0.x.** A program first
(`foli-mcp [--root <folder>] [--author <name>] [--overwrite] [--code] [--review] [--untracked]`, the tools and what it does to
files: the [package README](../packages/mcp/README.md)); Node 20.19+. Its dependencies are
Foli's packages, at exact versions.

- `serve(input, output, options): Promise<void>`: the protocol over any stream of bytes and
  anything with `write` (`Output`): JSON-RPC 2.0, a message a line, `initialize`, `ping`,
  `tools/list`, `tools/call`. Resolves when `input` ends. `ServerOptions`: `name`, `version`,
  `instructions`, `tools`, `onClient(name)`, `log(message)`.
- `Tool`: `name`, `description`, `inputSchema` (`JsonSchema`, `@folijs/agent`'s, the subset the server checks:
  types, `description`, `properties`, `required`, `additionalProperties`, `items`, `enum`,
  `minimum`, `maximum`; `JsonSchemaOrAny` adds `anyOf`), and
  `run(args)` returning a `ToolResult` `{ text, isError? }` or a promise of one. Arguments are
  checked against the schema before `run`.
- `foliServer(options: FoliServerOptions): ServerOptions` (`root`, `overwrite?`, `author?`,
  `code?`, `review?`, `untracked?` (43.3: what Word cannot track made and listed, ADR-0024),
  `version`, `log?`): this server's
  tools over the `.docx` files under `root` (with `compare` and `save`'s `format`, 43.8). Throws when `root` is not a folder or is a whole
  drive, and on an `author` with nothing writable in it.
- `PROTOCOL_VERSIONS`, `MAX_MESSAGE_BYTES` (8 MB), `MAX_RESULT_CHARS` (200,000).

## `@folijs/collab`

The authority of a shared document (0.x, unstable; ADR-0012; [package README](../packages/collab/README.md)).

- `createAuthority({ document, version?, package?, limits?, authorize?, extensions? })`:
  `Authority`. `limits` (`AuthorityLimits`): `messageSize` (characters of a message's JSON
  without the images it carries, default 4 000 000), `steps` (per message, 1000), `log` (steps kept, 10 000), `logSize` (their JSON's characters,
  50 000 000), `imageSize` (an image a step adds as a `data:` URL, in bytes, 3 000 000) and
  `imagesSize` (all its pictures', 10 000 000: a step that adds to them past it is refused, as
  `too-large`; an image at a `url` weighs nothing, a deleted picture's, kept for undo, counts only
  past four times it); `log` in the options restores a stored log ending at `version`. A document nested
  deeper than 250 levels is refused (`too-large`). `authorize(clientID,
  steps, doc)` false refuses a client's steps; `doc` is the authority's document they apply to
  (`onlyCommentSteps(doc, steps, { author })` lets a commenter comment and nothing else, 26.1).
- `authority.receive(message, clientID?)`: a client's `{ version, clientID, steps }`
  (`StepsMessage`, its JSON text or the parsed value) and the client id the app's connection
  authenticated (a message claiming another, or `AUTHORITY`, is refused). `Received`: `{ ok: true, version, broadcast }` (`Broadcast`:
  `{ version, steps, clientIDs }`, for every client, the sender too) or `{ ok: false, reason,
  version, message? }` (`Refusal`: `stale`, `malformed`, `invalid`, `too-large`, `unauthorized`),
  nothing changed.
- `authority.stepsSince(version)`: `CatchUp`, the steps since `version` (a `Broadcast`) or
  `{ snapshot }` when the log no longer has them. `authority.snapshot()`: `Snapshot` (`version`,
  `document`, `package`). `authority.version`, `authority.log`.
- Word's rules concurrent edits can break and the schema does not hold (two tables two people
  inserted at one place meet; a table ends the body) are restored by the authority: a paragraph
  goes between, its steps broadcast after the client's under the client id `AUTHORITY`
  (`"@folijs/collab"`; never give a client that id).
- `createHub(authority)` (24.3): `Hub`, the messages between an authority and its clients, so
  the app only carries them (as JSON text, over any transport). `hub.join(clientID)`,
  `hub.receive(message, clientID)` (a client's text or value, from the connection that
  authenticated `clientID`; never throws on it) and `hub.leave(clientID)` each give `Outgoing[]`:
  `{ to: "everyone" | "sender" | "others", message }`. Messages: `ClientMessage` (`steps`,
  `catchup`, `presence`) and `HubMessage` (`steps`, a `Broadcast`; `refused`; `snapshot`, the
  document without its package; `presence`, relayed under the connection's id; `left`). A joining
  client gets the snapshot and the others' last presence.
- `connect(editor, { send, name, color, onSnapshot?, onError? })` (24.3): `Connection`, the client
  loop for an editor made with `collab` from the hub's snapshot. It sends one batch of steps at a
  time, checks each broadcast (`receiveBroadcast`), catches up after a gap or `stale`, and sends
  and shows presence. `connection.receive(message)` takes each message from the hub;
  `connection.resume()` after the transport reconnects; `connection.destroy()`. A `snapshot`
  (the editor was too far behind) and a refusal for good stop it: `onSnapshot` creates the
  editor again, `onError(reason)` tells the user.

## `@folijs/pdf`

PDF from Foli's own page layout, printed by a headless Chromium page the app supplies (11.12,
ADR-0007). No browser dependency of its own. Peer dependency: `@folijs/core` at exactly its own
version (since 1.0.0). Details: the
[package README](../packages/pdf/README.md).

- `exportPdf(document, options): Promise<ExportedPdf>`: validates `document` (`parseDocument`:
  an invalid one throws before the page is used), replaces `options.page`'s content with the
  package's renderer (`dist/renderer.js`), lays the document out with `renderDocument`, updates
  its fields from those pages (`updateFields`, then again for what depends on the pages), makes
  safe links and links to bookmarks PDF links, adds the editor's print rules and calls
  `page.pdf({ preferCSSPageSize, printBackground, outline, tagged })`: each sheet its section's
  page size, headings as PDF bookmarks. `ExportedPdf`: `{ pdf, pages, fields, wideTables }` (the
  bytes, the page count, the `FieldsReport`, and the tables printed past their text's edge, as
  `DocumentPages.wideTables()` gives them).
- `ExportPdfOptions`: `page` (a `PdfPage`), `resources(key, resource)` (a picture's image:
  `{ data, contentType }`, as a `.docx` package part is, an image `data:` URL, `null` for its
  box, `undefined` for the resource's own `data:` URL; a web URL prints the box), `review`
  (`"markup"`, the default; `"simple"`; `"final"`), `markup` (56.1: a
  `ShownMarkup`, what prints of them, in the line), `lang` (42.7: the language, `en-US`, of
  text the document gives none, which Chromium hyphenates in; default the page's
  `navigator.language`; the document's default language comes first), `styles` (CSS added first, such as
  `@font-face` rules with `data:` URLs; every face declared is loaded before the layout),
  `extensions` (a script of the app's run in the page first, setting
  `globalThis.foliPdfExtensions` to its extensions: custom nodes and marks print with their views;
  it runs with the renderer's rights, so never build it from a document), `signal` (an
  `AbortSignal`) and `timeout` (whole milliseconds from the call): either rejects the call at
  once; the export stops at its next step on the page. Exports given one page run one after
  another, never mixed: give concurrent exports a page each.
- The page loads nothing from the network: its Content Security Policy allows `data:` images and
  fonts, inline scripts and styles only, so a document cannot make the exporting server request
  an address. An image not decoded after 10 seconds prints without it.
- `PdfPage`: `setContent(html)`, `addScriptTag({ content })`, `evaluate(fn, arg)`,
  `pdf(options)`: Playwright's `Page` (1.42+ for the outline and tags) and Puppeteer's fit it;
  run with Playwright only. With it: `PdfPrintOptions`, `PdfImage`, and `RenderInput` and
  `Rendered` (what `evaluate` gives the page's renderer and gets back).
