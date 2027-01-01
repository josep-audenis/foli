# FoliToolbar

`FoliToolbar` is Word's toolbar: the boxes, buttons, menus and dialogs that format and edit the
document. It can be one row of buttons, a set of tabs, or Word's whole ribbon. This page shows
how to pick what it holds, add your own items, and set its language, units and icons. The
reference (every prop, every built-in item, every class) is
[api.md](../api.md#folitoolbar): this page does not repeat it.

## Two ways to show it

`FoliEditor` shows a toolbar above its pages. You change it with two props:

- `toolbar`: what it holds. `true` (the default) is the default toolbar, `false` hides it, an
  array of groups replaces the items, an array of tabs gives a ribbon.
- `toolbarProps`: the toolbar's other props (`tab`, `onTabChange`, `defaultTab`, `overflow`,
  `messages`, `label`, `className`, `units`, `localFonts`, `keyTips`, `collapsed`…).

```tsx
import { FoliEditor, wordRibbonTabs } from "@folijs/react";
import "@folijs/react/styles.css";

export const Editor = () => (
  <FoliEditor toolbar={wordRibbonTabs} toolbarProps={{ overflow: "menu", units: "cm" }} />
);
```

`FoliEditor` keeps some of the toolbar's props for itself: `editor`, `disabled` (from its
`readOnly`), `commentOnly`, `comments`, `upload` and `onClickCommand` (it focuses the document
after a click). `items` and `tabs` come from `toolbar`. `toolbarProps` does not take them.

Use `FoliToolbar` on its own when you lay out the parts yourself: a toolbar in your app's header,
the pages somewhere else. It takes its editor from the nearest `FoliEditorProvider`, or from its
`editor` prop:

```tsx
import { FoliCanvas, FoliEditorProvider, FoliToolbar, useFoliEditor } from "@folijs/react";

export function Layout() {
  const editor = useFoliEditor();
  return (
    <FoliEditorProvider editor={editor}>
      <header className="app-header">
        <FoliToolbar />
      </header>
      <main>
        <FoliCanvas placeholder="Start writing…" />
      </main>
    </FoliEditorProvider>
  );
}
```

A standalone toolbar does nothing on its own that `FoliEditor` does for it. Pass what you need:

- `disabled` whenever the canvas is `readOnly`.
- `comments` to show New comment, only where a `FoliComments` pane lets the comment be written.
- `upload` for Picture… to insert an image file.
- `onClickCommand` to focus the document after a click, so the user sees the result.

See [canvas-and-hooks.md](canvas-and-hooks.md) for the canvas, the provider and the hooks.

## Pick the items

The toolbar shows groups of items, with a separator between groups. Every built-in item is in
`toolbarItems`, by name. Its type, `ToolbarItemName`, lists the names, so your editor completes
them and a typo is a type error.

```tsx
import { FoliEditor, toolbarItems as t } from "@folijs/react";

export const Editor = () => (
  <FoliEditor
    toolbar={[
      [t.undo, t.redo],
      [t.style, t.font, t.size],
      [t.bold, t.italic, t.underline, t.textColor, t.highlight],
      [t.bulletList, t.orderedList],
      [t.table, t.picture, t.link],
    ]}
  />
);
```

The default toolbar is `defaultToolbarItems`: style, font and size; bold to highlight; the
alignments and line spacing; lists and indents; comments and tracked changes; undo and redo;
tables; and the insert menus (Picture…, page break, Section, Header, Fields, Navigate, Notes,
Controls). Start from it to add or remove a few items:

```tsx
import { defaultToolbarItems, FoliEditor, toolbarItems } from "@folijs/react";

// The default toolbar without the review group (the one with Track changes).
const items = defaultToolbarItems.filter((group) => !group.includes(toolbarItems.trackChanges));

export const Editor = () => <FoliEditor toolbar={items} />;
```

Many items are not in the default toolbar. Some are a menu's entries as buttons of their own
(`rowAbove`, `deleteTable`, `pageSetup`, `footnote`…), some are Word's ribbon controls
(`styleGallery`, `margins`, `orientation`, `watermark`, `formatPainter`…). The
[Toolbar items](../api.md#toolbar-items) reference lists what each does.

Things to know:

- An item's `key` is unique in the toolbar (with tabs: in its tab). Two items with one key log a
  warning in development.
- An item's `key` is also its class, `foli-toolbar-<key>`. The alignments' keys are
  `align-start`, `align-center`, `align-end` and `align-justify`, though their names in
  `toolbarItems` are `alignStart`… .
- An empty group is left out. New comment shows only when the toolbar has `comments`.
- Groups are compared item by item, so an inline array of the same items each render costs
  nothing.
- `toolbar={[]}` is a toolbar with no items. To show no toolbar, use `toolbar={false}`.

## Groups with captions

A group can be a plain array, or a `ToolbarGroup`: `{ label, items }`. A captioned group is a
`role="group"` named by its label, with the label shown under its items, as on Word's ribbon.

```tsx
import { FoliEditor, type ToolbarGroups, toolbarItems as t } from "@folijs/react";

const groups: ToolbarGroups = [
  { label: "Undo", items: [t.undo, t.redo] },
  {
    label: "Font",
    items: [t.font, t.size, t.bold, t.italic, t.underline, t.textColor],
    wrapBefore: "bold", // bold starts the group's second row
    launcher: t.fontSettings, // Word's small corner button: the Font dialog
  },
  { label: "Paragraph", items: [t.alignStart, t.alignCenter, t.alignEnd, t.alignJustify] },
];

export const Editor = () => <FoliEditor toolbar={groups} />;
```

- `wrapBefore` is an item's key: the items before it make the first row, the rest the second.
- `launcher` is an item shown as a small button in the caption's corner, named by its `label`.
  It is usually a dialog item (`toolbarItems.pageSetup`, `paragraphSettings`, `fontSettings`).
- `shrink` is the group's turn when the window narrows, 1 the first
  ([Too many items](#too-many-items)).

`ToolbarGroups` is the type of a list of groups, plain or captioned, in `items` and in a tab's
`items` alike.

## Tabs

Give the toolbar tabs and it becomes a ribbon: a tab list over a panel that shows the selected
tab's groups. Each tab is a `ToolbarTab`: `{ key, label, items }`.

Two sets of tabs ship:

- `defaultToolbarTabs`: every item of the default toolbar once, in Home, Insert, Layout and
  Review. Its groups are plain arrays, so you can filter them.
- `wordRibbonTabs`: Word's ribbon, in captioned groups with icons and large buttons. See
  [Word's ribbon](#words-ribbon).

```tsx
import { defaultToolbarTabs, FoliEditor, type ToolbarTab, toolbarItems } from "@folijs/react";

const help: ToolbarTab = {
  key: "help",
  label: "Help",
  items: [[toolbarItems.keyboardShortcuts]],
};

export const Editor = () => <FoliEditor toolbar={[...defaultToolbarTabs, help]} />;
```

The first tab shows at first. `defaultTab` picks another one. The tab the user picks stays while
it is among the tabs.

### Controlled tabs

Pass `tab` to decide which tab shows. A pick (a click, the arrow keys) then only calls
`onTabChange`; the tab changes when `tab` does.

```tsx
import { FoliEditor, wordRibbonTabs } from "@folijs/react";
import { useState } from "react";

export function Editor() {
  const [tab, setTab] = useState("insert");
  return (
    <>
      <button type="button" onClick={() => setTab("review")}>
        Review this document
      </button>
      <FoliEditor toolbar={wordRibbonTabs} toolbarProps={{ tab, onTabChange: setTab }} />
    </>
  );
}
```

A key that is not among the tabs shown gives the first tab. Changing tab closes the last tab's
open menu and any dialog of the toolbar.

### Contextual tabs

A tab with `visible(state, editor)` shows only while that returns true. `contextual: true` draws
it as a tab of the selection, apart from the others, as Word's Table Design. `selectionInTable`
is the check Word's table tabs use:

```tsx
import {
  defaultToolbarTabs,
  FoliEditor,
  selectionInTable,
  type ToolbarTab,
  toolbarItems as t,
} from "@folijs/react";

const tableTab: ToolbarTab = {
  key: "table",
  label: "Table",
  contextual: true,
  visible: selectionInTable,
  items: [
    { label: "Rows & Columns", items: [t.rowAbove, t.rowBelow, t.columnLeft, t.columnRight] },
    { label: "Delete", items: [t.deleteRows, t.deleteColumns, t.deleteTable] },
    { label: "Merge", items: [t.mergeCells, t.splitCell] },
  ],
};

export const Editor = () => <FoliEditor toolbar={[...defaultToolbarTabs, tableTab]} />;
```

- `visible` runs after every transaction. Keep it cheap.
- A tab that comes is not selected for the user. When the selected tab goes, the first one
  shows, without `onTabChange`.
- The same item may be in two tabs. A key is unique within its tab only.

### Collapsing the ribbon

With tabs, the ribbon can show its tabs only, as Word's collapsed ribbon. A double-click on a
tab, Ctrl+F1 and the button at the end of the tabs collapse and pin it. `defaultCollapsed`
starts it collapsed; `collapsed` with `onCollapsedChange` lets your app decide.

## Your own items

An app's item is a `ToolbarItem`. Every kind has `key` and `label`, and may have `text` (the
visible text, `label` by default), `icon` (shown instead of the text; `label` is then its name),
`size` (`"large"` or `"medium"`), `keyTip` and `enabled(state, editor)`. Then it has exactly one
of these:

| Field     | Kind               | What it is                                    |
| --------- | ------------------ | --------------------------------------------- |
| `command` | `ToolbarButton`    | A button that runs a command.                 |
| `actions` | `ToolbarMenu`      | A menu button with entries.                   |
| `select`  | `ToolbarSelect`    | A box, as the font box.                       |
| `colors`  | `ToolbarColorMenu` | A color menu, as Text color.                  |
| `dialog`  | `ToolbarDialog`    | A button that opens a dialog.                 |
| `render`  | `ToolbarCustom`    | Your own control, rendered by your component. |

Your items behave as the built-in ones: one tab stop for the toolbar, the arrow keys reach them, a
click keeps the document's focus and selection. Commands run on the editor of the header, footer
or note open on its page, else the body's.

### A button

A button runs a `Command`. Without `enabled`, it is enabled while its command's dry run
(`editor.can(command)`) says it can apply. `pressed` makes it a toggle (`aria-pressed`).

```tsx
import { insertText, toggleMark } from "@folijs/core";
import type { ToolbarItem } from "@folijs/react";

export const strike: ToolbarItem = {
  key: "myStrike",
  label: "Strikethrough",
  icon: "S",
  command: toggleMark("strike"),
  pressed: (_state, editor) => editor.isMarkActive("strike"),
};

export const today: ToolbarItem = {
  key: "today",
  label: "Insert today's date",
  text: "Today",
  command: (state, dispatch) => insertText(new Date().toLocaleDateString())(state, dispatch),
};
```

`enabled` and `pressed` run after every transaction. Keep them cheap.

### A menu

A menu has `actions`: entries of `{ key, label, command }`. An entry with `checked(state,
editor)` is a checkbox entry. Each entry is dry-run when the menu opens and disabled when it
cannot apply. A menu with no entries is disabled.

```tsx
import { insertText } from "@folijs/core";
import type { ToolbarItem } from "@folijs/react";

const phrases = ["Kind regards,", "Best wishes,", "Yours sincerely,"];

export const closings: ToolbarItem = {
  key: "closings",
  label: "Closing",
  actions: phrases.map((phrase, i) => ({
    key: `closing-${i}`,
    label: phrase,
    command: insertText(phrase),
  })),
};
```

`actions` can also be a function of the body's editor that returns the entries.

To add entries to a built-in menu, copy it. The Table, Section and Controls menus have a list;
Header, Fields, Navigate and Notes have a function:

```tsx
import type { Editor } from "@folijs/core";
import { insertText } from "@folijs/core";
import { type ToolbarAction, type ToolbarItem, toolbarItems } from "@folijs/react";

const mine: ToolbarAction = { key: "draft", label: "DRAFT", command: insertText("DRAFT") };

const fields = toolbarItems.fields.actions as (editor: Editor) => readonly ToolbarAction[];
export const myFields: ToolbarItem = {
  ...toolbarItems.fields,
  actions: (editor) => [...fields(editor), mine],
};
```

### A button in two halves

Word's split button: a press does the usual thing, an arrow beside it (under it when large) opens a
menu. Give a button or a dialog item a `menu`; the arrow is a button of its own for the arrow keys
and for screen readers:

```tsx
import { acceptAllChanges, acceptChangeAndNext } from "@folijs/core";
import type { ToolbarItem } from "@folijs/react";

export const accept: ToolbarItem = {
  key: "accept",
  label: "Accept",
  command: acceptChangeAndNext,
  menu: {
    label: "Accept changes",
    actions: [{ key: "acceptAll", label: "Accept all changes", command: acceptAllChanges() }],
  },
};
```

A color menu is in two halves with `colors.press`, the color a press gives until the user picks
another from the palette.

### A box

A box has `select`: `options(state)` gives its entries (`{ value, label }`), `value(state)` the
one shown, and `pick(value)` the command a choice runs. `null` or `""` from `value` shows a blank
entry (mixed, or nothing to show).

```tsx
import { paragraphStyleAt, setParagraphStyle } from "@folijs/core";
import type { ToolbarItem } from "@folijs/react";

const headings = [
  { value: "Heading1", label: "Title" },
  { value: "Heading2", label: "Section" },
  { value: "Heading3", label: "Subsection" },
];

export const headingBox: ToolbarItem = {
  key: "heading",
  label: "Heading level",
  select: {
    options: () => headings,
    value: (state) => paragraphStyleAt(state),
    pick: (id) => setParagraphStyle(id),
  },
};
```

A box is enabled unless its `enabled` says no: `pick` is not dry-run. `options` runs after every
transaction. Up and Down on a closed box apply each value they pass, one undo step each.

To change a built-in box's entries, copy it:

```tsx
import { toolbarItems } from "@folijs/react";

const fonts = ["Calibri", "Georgia", "Inter"].map((name) => ({ value: name, label: name }));

export const myFont = {
  ...toolbarItems.font,
  select: { ...toolbarItems.font.select, options: () => fonts },
};
```

### A color menu

A color menu has `colors`: `options` (a palette of `{ name, color }`, `color` a lowercase
`#rrggbb` or `null` for the entry that removes it), `value(state)` and `pick(color)`.
`columns: n` shows swatches in a grid; `custom: true` adds "More colors…".

```tsx
import { colorAt, setTextColor } from "@folijs/core";
import type { ToolbarColor, ToolbarItem } from "@folijs/react";

export const brand: readonly ToolbarColor[] = [
  { name: "Automatic", color: null },
  { name: "Ink", color: "#1f2937" },
  { name: "Teal", color: "#0e7490" },
  { name: "Rust", color: "#b45309" },
];

export const brandColor: ToolbarItem = {
  key: "brandColor",
  label: "Brand color",
  text: "Brand",
  colors: {
    options: brand,
    value: (state) => colorAt(state, "textColor"),
    pick: (color) => setTextColor(color),
  },
};
```

To give the built-in Text color another palette, copy it. The copy keeps the grid and "More
colors…"; add `columns: undefined, custom: false` for a list of named rows:

```tsx
import { toolbarItems } from "@folijs/react";
import { brand } from "./brandColor";

export const textColor = {
  ...toolbarItems.textColor,
  colors: { ...toolbarItems.textColor.colors, options: brand, columns: undefined, custom: false },
};
```

The built-ins' `options` is a function of the state: call it (`options(state)`) to extend their
palette rather than replace it.

Keep text colors readable on white (4.5:1).

### A dialog

A dialog item opens a dialog under the toolbar, as Picture… does. `dialog` is a function that
gets `{ editor, close }` and returns the dialog's content. It runs as a component's body, so
hooks are fine. The toolbar renders the `role="dialog"` around it, named by `label`, moves the
focus to its first field, and closes it on Escape.

`close(true)` says it applied: the document takes the focus. `close()` gives the focus back to
the button.

```tsx
import { insertText } from "@folijs/core";
import type { ToolbarDialogProps, ToolbarItem } from "@folijs/react";
import { useState } from "react";

function ReferenceDialog({ editor, close }: ToolbarDialogProps) {
  const [code, setCode] = useState("");
  return (
    <form
      onSubmit={(event) => {
        event.preventDefault();
        if (editor.run(insertText(`[REF ${code}]`))) close(true);
      }}
    >
      <label>
        Reference code <input value={code} onChange={(e) => setCode(e.target.value)} required />
      </label>
      <button type="submit">Insert</button>
      <button type="button" onClick={() => close()}>
        Cancel
      </button>
    </form>
  );
}

export const reference: ToolbarItem = {
  key: "reference",
  label: "Insert reference",
  text: "Reference…",
  dialog: (props) => <ReferenceDialog {...props} />,
};
```

The dialog stays
open while the document or the selection changes: close it yourself if it is about a place.

`dialog` can also be the name of one of the toolbar's own dialogs (`ToolbarDialogName`):
`"link"`, `"picture"`, `"insertTable"`, `"pageSetup"`, `"paragraph"`, `"font"`, `"tabs"`,
`"symbol"`, `"tableProperties"` and more. The button then opens it as the built-in item does,
and is enabled where that dialog applies:

```tsx
import type { ToolbarItem } from "@folijs/react";

export const pageSetup: ToolbarItem = {
  key: "mySetup",
  label: "Page setup",
  dialog: "pageSetup",
};
```

### Your own control

A `render` item is a control you draw: a field, a slider, a button with its own popover. It gets
`{ editor, disabled, tabIndex, ref, onFocus }`. Put `ref`, `tabIndex` and `onFocus` on its one
focusable element. That keeps the toolbar's single tab stop and lets the arrow keys reach it.

```tsx
import { fontSizeAt, setFontSize } from "@folijs/core";
import { type ToolbarItem, useEditorState } from "@folijs/react";
import type { KeyboardEvent } from "react";

export const sizeField: ToolbarItem = {
  key: "sizeField",
  label: "Font size",
  render: function SizeField({ editor, disabled, tabIndex, ref, onFocus }) {
    const size = useEditorState(fontSizeAt, { editor });
    // The toolbar uses these keys to move between items: a text field keeps them.
    const keep = (event: KeyboardEvent) => {
      if (["ArrowLeft", "ArrowRight", "Home", "End"].includes(event.key)) event.stopPropagation();
    };
    return (
      <input
        ref={ref}
        tabIndex={tabIndex}
        onFocus={onFocus}
        aria-label="Font size"
        aria-disabled={disabled}
        type="number"
        min={1}
        value={size ?? ""}
        onKeyDown={keep}
        onChange={(event) => {
          const points = Number(event.target.value);
          if (!disabled && points > 0) editor.run(setFontSize(points));
        }}
      />
    );
  },
};
```

Rules for a control of your own:

- It names itself: `label` is not shown.
- `disabled` is the toolbar's, or the item's `enabled` saying no. Show it with `aria-disabled`
  and keep the element focusable.
- `ref` must reach a DOM element. React 18 does not give a function component a `ref`.
- Nothing else is done for it: a click takes the focus from the document unless the control
  prevents it on `mousedown`.

## A copy of a built-in item

A copy of a built-in item with another `label`, `text`, `icon` or `size` does what the built-in
does:

```tsx
import { toolbarIcons, toolbarItems } from "@folijs/react";

const bold = { ...toolbarItems.bold, icon: toolbarIcons.bold };
const bigTable = { ...toolbarItems.table, size: "large" as const, icon: toolbarIcons.table };
```

## Icons

`toolbarItems` and `defaultToolbarTabs` show letters and text. `wordRibbonTabs` draws an SVG icon
for every built-in item but the boxes. The icons are in `toolbarIcons`, by the item's `key` (so
`toolbarIcons["align-start"]`, not `alignStart`). Each is a 16 px `svg.foli-toolbar-icon` in
`currentColor`, 28 px in a large button.

An icon is any `ReactNode`: your own SVG, a symbol, or an icon from your app's set. Give it to
`icon`. With `icon`, `label` is the item's accessible name, so write a full label.

- `size: "large"` draws Word's large button: the icon over the text, which then names it. For a
  button, menu, color menu or dialog button; a box or your own control stays as it is.
- `size: "medium"` draws the icon beside the text.
- When a row is too narrow, both are drawn small (the icon alone, else the text).

## Word's ribbon

`wordRibbonTabs` has the commands Foli has in the tab, the group and the order Word 16 has them
in, with Foli's own icons and texts. A command Foli does not have is left out: no button stands in
for it.

| Tab            | Groups                                                                          |
| -------------- | ------------------------------------------------------------------------------- |
| Home           | Undo, Clipboard, Font, Paragraph, Styles, Editing                               |
| Insert         | Pages, Tables, Illustrations, Links, Comments, Header & Footer, Text, Symbols   |
| Design         | Page Background                                                                 |
| Layout         | Page Setup, Paragraph, Arrange                                                  |
| References     | Table of Contents, Footnotes, Captions                                          |
| Review         | Proofing, Accessibility, Language, Comments, Markup, Tracking, Compare, Protect |
| View           | Views, Immersive, Show, Zoom                                                    |
| Help           | Help                                                                            |
| Table Design   | In a table: Table Style Options, Table Styles, Borders                          |
| Table Layout   | In a table: Table, Draw, Rows & Columns, Merge, Cell Size, Alignment, Data      |
| Picture Format | On a picture: Adjust, Accessibility, Arrange, Size                              |
| Shape Format   | On a text box or a shape: Insert Shapes, Shape Styles, Arrange, Size            |
| Chart Design   | On a chart: Data                                                                |
| Format         | On a chart or a SmartArt graphic: Arrange, Size                                 |

### Table Layout

Word's groups and order, complete since Phase 53:

| Group          | Items (`toolbarItems`)                                                                                                                                         |
| -------------- | -------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| Table          | `selectTable` (cell, column, row, table; move the table up or down), `gridlines`, `tableProperties`                                                            |
| Draw           | `drawTable`, `eraser`: on until pressed again or Escape; the body's pages only, not while tracking                                                             |
| Rows & Columns | Delete's menu (with Delete cells…), the four inserts; the launcher: `insertCells`                                                                              |
| Merge          | `mergeCells`, `splitCells`, `splitTable`                                                                                                                       |
| Cell Size      | `autoFit`, `tableRowHeight` and `tableColumnWidth` (boxes in the document's unit; empty where the selected ones differ), `distributeRows`, `distributeColumns` |
| Alignment      | the nine places, `textDirection`, `cellMargins`                                                                                                                |
| Data           | `sort` (also Home ▸ Paragraph), `headerRow`, `tableToText`, `formula`                                                                                          |

Convert text to table… is in Insert ▸ Table. The dialogs (`"sort"`, `"textToTable"`, `"tableToText"`,
`"splitCells"`, `"insertCells"`, `"deleteCells"`, `"formula"`) act on the selection as it is when OK is pressed: while one is open
and somebody else changes the document, it follows; it closes when the selection it was opened on is gone. What
cannot be done is said in the dialog, and OK does nothing.

Thirty everyday commands, each in the same tab and group in Word 16 and in Foli, and in the same
order there (`apps/playground/e2e/places.spec.ts` checks Foli's side):

| Tab ▸ group                    | Commands, in order                               |
| ------------------------------ | ------------------------------------------------ |
| Home ▸ Clipboard               | Paste, Cut, Copy, Format Painter                 |
| Home ▸ Font                    | Bold, Italic, Underline, Font Color (Text color) |
| Home ▸ Paragraph               | Bullets, Numbering, Center                       |
| Home ▸ Editing                 | Find, Replace, Select                            |
| Insert ▸ Pages                 | Page Break                                       |
| Insert ▸ Tables                | Table                                            |
| Insert ▸ Illustrations         | Pictures                                         |
| Insert ▸ Links                 | Link                                             |
| Insert ▸ Header & Footer       | Header, Footer, Page Number                      |
| Layout ▸ Page Setup            | Margins, Orientation                             |
| References ▸ Table of Contents | Table of Contents                                |
| References ▸ Footnotes         | Insert Footnote                                  |
| References ▸ Captions          | Insert Caption                                   |
| Review ▸ Proofing              | Word Count                                       |
| Review ▸ Comments              | New Comment                                      |
| Review ▸ Tracking              | Track Changes, Accept                            |

Some things are not where Word has them: Undo and Redo are also in Home (Word shows them in the
title bar only), and Resolve is in Review ▸ Comments (Word has it in the comment).

### The Developer tab

Content controls and field codes are in Word's Developer tab, which Word does not show until it is
turned on. So does Foli: `developerTab` is not among `wordRibbonTabs`. Add it before Help:

```tsx
import { developerTab, FoliEditor, wordRibbonTabs } from "@folijs/react";

const tabs = wordRibbonTabs.flatMap((tab) => (tab.key === "help" ? [developerTab, tab] : [tab]));

export const Editor = () => <FoliEditor toolbar={tabs} />;
```

### Cut, copy and paste

A page cannot always reach the clipboard. Cut and Copy ask the browser as Ctrl+X and Ctrl+C do.
Paste reads it through the Clipboard API, which needs a secure page (https or localhost) and may
ask the user first. When the browser refuses, a small dialog says which keys do it: the keys
always work. Paste's menu has Keep text only.

### Lists

In the ribbon, Bullets and Numbering are in two halves, and Multilevel list is beside them
(`toolbarItems.multilevelList`, not in the default toolbar). A press makes a list, or takes it off;
the arrow opens Word's menu:

| Menu            | In it                                                                                                                      |
| --------------- | -------------------------------------------------------------------------------------------------------------------------- |
| Bullets         | Bullet library, the document's bullets, None, Change list level, Define new bullet…                                        |
| Numbering       | Numbering library, the document's number formats, None, Change list level, Define new number format…, Set numbering value… |
| Multilevel list | List library, the lists in the document, None, Change list level, Define new multilevel list…                              |

With the caret in one item, a look changes that level of the whole list; with several paragraphs
selected, those become a list of it. In Define new multilevel list, each of nine levels has its
number (with those of the levels above it, "1.1"), its place, its start, the level it restarts after
and the style it is linked to: a level linked to Heading 1 numbers every paragraph in Heading 1.

A press on a number in the document selects the numbers of its level: Bold, a color or a size then go
to the numbers, not the text. The [context menu](menus.md) has a list's numbers too: Restart at 1,
Continue numbering, Set numbering value… and Adjust list indents….

### Compare

Review ▸ Compare shows only when the app gives the toolbar a `compare`, since only the app can open
another document and show a new one:

```tsx
<FoliEditor
  toolbar={wordRibbonTabs}
  toolbarProps={{
    compare: {
      // Ask for the other document: null when none is chosen.
      open: async () => {
        const file = await pickFile();
        if (!file) return null;
        const read = await importDocx(await file.bytes());
        return { name: file.name, document: embedImages(read.document, read.package).document };
      },
      // The open document as it is to be compared: with its images in it too.
      current: (document) => embedImages(document, pkg).document,
      // `compared`: the revised document with what changed since the original as tracked changes.
      show: (compared, revised) => openInANewTab(compared),
    },
  }}
/>;
```

The dialog asks for the document, which of the two is the original, and whose name the changes
take. Under More options are Word's: what is compared, and by words or characters. Review ▸ Combine, beside it, puts both
documents' tracked changes in one, and asks whose formatting stays where both changed it. `show` gets
`{ combined, replace }` as its third argument: with `replaces: true` in `compare`, both dialogs ask whether the result
goes in a new document or in place of this one, which the app keeps first (as a version). `revised` is `"current"` or `"other"`: `compared` belongs with that one's `.docx` package.

Two files often have different pictures under one part name (`word/media/image1.png`). `embedImages`
on both, as above, keeps each picture with its document; without it, one that only the original's
package has is a gray box. A picture replaced under the same part name, with the same size on the
page, alt text and other properties, is not marked as a change.

### Groups before Phase 49

Phase 49 moved groups to Word's places; no item's `key` changed and none is gone. To put a group
back as it was, replace its items:

```tsx
import { type ToolbarItem, toolbarIcons, toolbarItems as t, wordRibbonTabs } from "@folijs/react";

/** `tabs` with a group's items replaced. */
const withGroup = (tabs: typeof wordRibbonTabs, tab: string, label: string, items: ToolbarItem[]) =>
  tabs.map((one) =>
    one.key !== tab
      ? one
      : {
          ...one,
          items: one.items.map((group) =>
            "label" in group && group.label === label
              ? {
                  ...group,
                  items: items.map(
                    (item) =>
                      ({ size: "medium", ...item, icon: toolbarIcons[item.key] }) as ToolbarItem,
                  ),
                }
              : group,
          ),
        },
  );

// Insert ▸ Text with the content controls, as it was.
const tabs = withGroup(wordRibbonTabs, "insert", "Text", [
  { ...t.textBox, size: "large" },
  t.controls,
  t.controlProperties,
  t.fields,
  t.dateTime,
]);
```

## Title bar

`FoliTitleBar` is Word's title bar, over the ribbon: quick access, the document's name, whether it
is saved, and places for your own buttons. In `FoliEditor` it is the `titleBar` prop:

```tsx
<FoliEditor
  toolbar={wordRibbonTabs}
  onSaveRequest={save}
  titleBar={{
    name: "Offer.docx",
    start: <a href="/">Acme</a>,
    end: <button type="button">Share</button>,
    quickAccess: keys, // the user's choice, from your storage
    onQuickAccessChange: setKeys,
  }}
/>;
```

- Quick access has Save, Undo and Redo, and a menu where the user chooses what is in it. The choice
  is a list of item keys (`"save"`, `"undo"`…); anything else in your storage counts as none. Without `quickAccess` the bar keeps it while it is
  mounted (`defaultQuickAccess` is the first one); with it, your app keeps it.
- `quickAccessItems` is what the menu offers: built-in items or your own buttons and menus, drawn
  with their icons. The default is `defaultQuickAccessItems`. A key that is not in it is left out,
  and so are New comment without `comments` and Compare without `compare`.
- Save calls `onSave` (in `FoliEditor`, `onSaveRequest`). Without it there is no Save and nothing
  is said about it. The bar says Saved, Unsaved changes or Saving…, from `editor.dirty`; in
  `FoliEditor` the status bar then does not say it too.
- In a narrow window the name is cut first, then `end` goes to a second row.
- Outside `FoliEditor` give it an `editor`, or put it in a `FoliEditorProvider`. Pass `disabled`
  when the document is read-only, and `commentOnly`, `comments`, `onlyOwnComments`, `compare` and
  `upload` as to the toolbar (`FoliEditor` does it for you).

An app with a header of its own leaves it out.

## Too many items

`overflow` says what happens to items that do not fit the toolbar's width:

- `"wrap"` (the default): more rows.
- `"menu"`: one row. The groups that do not fit go, whole, into a panel under a More button at
  the row's end.

With `"menu"`, the toolbar first draws large and medium buttons small, then folds captioned
groups into one button each (Word's group shrinking), and only then moves groups under More.
Groups shrink from the end of the row, unless they have a `shrink`: those go first, 1 before 2,
each one small and then folded before the next one's turn. `wordRibbonTabs` has Word's turns: on
Home, Editing goes first and Clipboard last.
The arrow keys go through every item as before: moving to one in the panel opens it, moving back
out closes it. See [Toolbar overflow](../api.md#toolbar-overflow).

```tsx
<FoliEditor toolbar={wordRibbonTabs} toolbarProps={{ overflow: "menu" }} />;
```

The toolbar measures its groups when they change, not when an item's own width changes (a box
showing a longer value, a font that loads late). On the server every group is in the row.

## Language and labels

The toolbar's strings are English. A `FoliLocale` translates every component at once, the
toolbar included:

```tsx
import { FoliEditor, wordRibbonTabs } from "@folijs/react";
import { es } from "@folijs/react/locales/es"; // or ca, fr, de, it, pt

export const Editor = () => <FoliEditor locale={es} toolbar={wordRibbonTabs} />;
```

To change a few words, give the toolbar `messages`. A message's key is its English text, and
`ToolbarMessages` types the object, so a key that is not a message is a type error. The
toolbar's own `messages` win over the locale's:

```tsx
import { FoliEditor, type ToolbarMessages } from "@folijs/react";
import { ca } from "@folijs/react/locales/ca";

const words: ToolbarMessages = { Bold: "Negreta", B: "N" };

export const Editor = () => <FoliEditor locale={ca} toolbarProps={{ messages: words }} />;
```

- A message not given stays English. Keep `{name}` placeholders in a translation.
- `toolbarMessages` lists every message (about 1100).
- A label that is a message is translated wherever it is: a built-in item, a copy of one, a tab
  of `defaultToolbarTabs`. Your own labels are yours: translate them before you build the item.
- The entries of the style, font, size, line spacing and table style boxes are not translated.
  They are the document's names, or numbers.
- `label` is the toolbar's accessible name (default "Formatting").
- KeyTips follow the translation: a translated item takes a letter of its translated name.

`toolbarProps.messages` reaches `FoliEditor`'s toolbar and the Layout Options button, not the
mini toolbar or the right-click menu: those take their own `messages`
([menus.md](menus.md#messages-and-languages)). A locale reaches all of them.

An app that composes the components itself wraps them in `FoliLocaleProvider`. See
[the localisation guide](../guides/localization.md) for a language of your own.

## Units

The dialogs' and Layout's boxes' lengths (Page setup, Paragraph, Tabs, column width, Indent) are
in `units`: `"in"` or `"cm"` (`LengthUnit`). By default it is the locale's, as Word's: inches
where `navigator.language` is in the United States, Liberia or Myanmar, centimetres elsewhere and
on the server. Points stay points where Word shows them.

```tsx
<FoliEditor toolbarProps={{ units: "cm" }} />;
```

`FoliEditor` passes `toolbarProps.units` on to the rulers, the mini toolbar and Layout Options. A
box also takes a length typed with its unit: `2 cm`, `1"`, `12 pt`.

## Disabled, read-only and comment-only

- `disabled`: every item is off. Pass it whenever the canvas is `readOnly`. `FoliEditor` does
  this from its `readOnly`. Buttons stay focusable (`aria-disabled`), and a toolbar dialog
  closes.
- `commentOnly`: every item is off but the comments' own, undo and redo, Copy, Find, Select,
  Bookmark, Word Count, Show changes as, previous and next change, Navigate, the navigation pane,
  the ruler, field codes and keyboard shortcuts. Delete comment is on for the user's own comments
  only, as with `onlyOwnComments`.
  `FoliEditor` passes its own `commentOnly`.
- **A protected document** (Word's Restrict Editing): the items that its protection refuses are off, and their tip says why.
  Your own items stay on: give them `enabled: (state) => protectionAllowsInput(state)` or ask `documentProtection(state)`, both
  from `@folijs/core`. What they do is refused all the same.
- `hidden`: the toolbar is not shown, but its dialogs and the requests it answers still work.
  `FoliEditor` uses it in Word's Focus mode.

An item of yours that should be off at times has `enabled(state, editor)`. Your `render`
control gets `disabled` and shows it itself.

Mod-K's link dialog, and Font… and Paragraph… from the right-click menu, need a `FoliToolbar` for
the editor: the toolbar answers those requests. Keep one mounted (`hidden` if you must).

## Keyboard

The toolbar is a WAI-ARIA toolbar with one tab stop:

- ArrowLeft, ArrowRight, Home and End move between items. Tab leaves the toolbar.
- Enter or Space presses a button and keeps the focus on it. ArrowDown opens a menu.
- In a menu, the arrow keys, Home and End move, Enter picks, Escape closes back to the button.
- With tabs, the tab list is one more tab stop: ArrowLeft, ArrowRight, Home and End move between
  tabs and show each; Tab goes on into the toolbar.
- With tabs, Alt pressed and released alone shows Word's KeyTips: a letter or two for each tab,
  then for each item (Alt, H, F, P is the Format Painter). `keyTips={false}` leaves Alt to the
  browser. A tab or item takes its letters (one to three) from `keyTip`, else from its name.
- Ctrl+F1 collapses or pins a ribbon.

A click on a button keeps the document's focus and selection. See [keyboard.md](../keyboard.md)
for the document's own keys.

## Recipes

### A minimal formatting bar

Bold, italic, underline, lists and a link, on one row that never wraps:

```tsx
import { FoliEditor, toolbarItems as t } from "@folijs/react";
import "@folijs/react/styles.css";

export const Notes = () => (
  <FoliEditor
    toolbar={[[t.bold, t.italic, t.underline], [t.bulletList, t.orderedList], [t.link]]}
    toolbarProps={{ overflow: "menu", label: "Text formatting" }}
    comments={false}
  />
);
```

### An "Insert signature" button

A button that inserts the signed-in user's name, added to the default toolbar's last group:

```tsx
import { insertText } from "@folijs/core";
import { defaultToolbarItems, FoliEditor, type ToolbarItem } from "@folijs/react";
import { useMemo } from "react";

export function ContractEditor({ userName }: { userName: string }) {
  const toolbar = useMemo(() => {
    const signature: ToolbarItem = {
      key: "signature",
      label: "Insert signature",
      text: "Signature",
      command: insertText(`Signed: ${userName}`),
    };
    const last = defaultToolbarItems.length - 1;
    return defaultToolbarItems.map((group, i) => (i === last ? [...group, signature] : group));
  }, [userName]);
  return <FoliEditor toolbar={toolbar} author={userName} />;
}
```

The button is enabled where `insertText` can apply (its dry run). It runs on the header, footer
or note open on its page, else the body.

For a signature that asks for something first (a date, a role), use a `dialog` item instead and
call `editor.run(insertText(…))` then `close(true)` from its form.

### Word's full ribbon

Word's ribbon, its right-click menu, mini toolbar and status bar, in Spanish, with centimetres:

```tsx
import { FoliEditor, wordRibbonTabs } from "@folijs/react";
import { es } from "@folijs/react/locales/es";
import "@folijs/react/styles.css";

export const Word = () => (
  <FoliEditor
    locale={es}
    toolbar={wordRibbonTabs}
    toolbarProps={{ overflow: "menu", units: "cm" }}
    contextMenu
    miniToolbar
    statusBar
    ruler
  />
);
```

To add a tab of your own, spread it: `toolbar={[...wordRibbonTabs, myTab]}`. To drop one,
filter by key: `wordRibbonTabs.filter((tab) => tab.key !== "help")`. Word's File tab is the
toolbar's `backstage` prop ([backstage-and-print.md](backstage-and-print.md)).

## See also

- [api.md: FoliToolbar](../api.md#folitoolbar), [Toolbar items](../api.md#toolbar-items),
  [Toolbar tabs](../api.md#toolbar-tabs), [Toolbar messages](../api.md#toolbar-messages)
- [editor.md](editor.md) for `FoliEditor`
- [menus.md](menus.md) for the mini toolbar and the right-click menu
- [Theming](../guides/theming.md) for the toolbar's colors
