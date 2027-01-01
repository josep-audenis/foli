# Mini toolbar and context menu

Two small menus that work on the selection, as in Word:

- `FoliMiniToolbar`: a row of formatting buttons above text the user selected with the pointer.
- `FoliContextMenu`: the right-click menu on the document.

Both are off by default. This page shows how to turn them on, change what they hold, translate
them, and use them without `FoliEditor`. The reference is
[api.md: FoliMiniToolbar](../api.md#foliminitoolbar) and
[api.md: FoliContextMenu](../api.md#folicontextmenu).

## Turn them on

`FoliEditor` has a prop for each:

```tsx
import { FoliEditor, wordRibbonTabs } from "@folijs/react";
import "@folijs/react/styles.css";

export const Editor = () => <FoliEditor toolbar={wordRibbonTabs} miniToolbar contextMenu />;
```

- `miniToolbar` shows the mini toolbar after a selection made with the pointer in the document.
  Not in a read-only editor, and not on a selected picture or text box (those have Layout
  Options).
- `contextMenu` opens the menu on a right-click in the document, and on the menu key and
  Shift+F10 at the caret.

Each prop also takes an object, `{ items, messages }`, to change the entries and the words. The
rest is `FoliEditor`'s: the editor, `readOnly`, `commentOnly`, the place, closing, and the
document's focus afterwards.

## The mini toolbar

The mini toolbar is a `FoliToolbar` of one row, named "Mini toolbar", in `.foli-mini-toolbar`.
It shows above the selection's start, faded until the pointer comes to it. It goes when:

- a key is pressed outside it (Escape included),
- the pointer moves more than 120 px away from it,
- the selection becomes empty,
- the page scrolls.

It takes no focus, as Word's: the keyboard has the ribbon. A pick with the pointer gives the
document its focus back.

### Its items

Its default items are `miniToolbarItems`: font, size, grow and shrink font, bold, italic,
underline, text color, highlight, the style box and New comment, with the ribbon's icons.

`items` is a flat list of toolbar items, one row (not groups). Any `ToolbarItem` works, the
built-in ones from `toolbarItems` and your own ([toolbar.md](toolbar.md#your-own-items)):

```tsx
import { toggleMark } from "@folijs/core";
import {
  FoliEditor,
  miniToolbarItems,
  type ToolbarItem,
  toolbarIcons,
  toolbarItems,
} from "@folijs/react";

const strike: ToolbarItem = {
  ...toolbarItems.strike,
  icon: toolbarIcons.strike,
};

// Word's items without New comment, and with strikethrough after underline.
const items = miniToolbarItems
  .filter((item) => item.key !== "newComment")
  .flatMap((item) => (item.key === "underline" ? [item, strike] : [item]));

export const Editor = () => <FoliEditor miniToolbar={{ items }} />;
```

- The mini toolbar always shows New comment (it passes `comments` to its toolbar). Filter it
  out, as above, when your editor has no comments pane.
- Its dialogs (Font…, from a copy of `fontSettings`, say) use `toolbarProps.units`.
- In a `commentOnly` editor its formatting items are off, as the toolbar's are.

## The context menu

The context menu is a WAI-ARIA menu at the pointer (`.foli-menu.foli-context-menu`). Its entries
are `defaultContextMenuItems`:

- Cut, Copy and Paste. Cut and Copy need a selection. Paste goes through the Clipboard API, so
  the browser may ask the user first. When it refuses any of them, the toolbar's dialog says which
  keys do it.
- Font… and Paragraph…: the toolbar's dialogs.
- Link…: the toolbar's link dialog. New comment.
- In a table: insert a row above or below, a column left or right, delete rows, columns or the
  table, merge cells, split cell.
- In a list: Adjust list indents…; on a numbered item, Restart at 1 (when it is not 1), Continue
  numbering (when a list before it numbers the same way) and Set numbering value….
- On a tracked change: Accept change, Reject change.

Only entries that apply now are shown: the table's outside a table, Accept off a change. If none
applies, the menu does not open. In a read-only editor it offers only Copy; in a comment-only one
Copy and New comment. A protected document (Word's Restrict Editing) offers what its protection allows: those same
entries, or in a form's field Cut, Copy, Paste, Font… and Link…, with Paragraph… and the list's where whole paragraphs
are in the field. In all of these your own entries are left out too.

Font…, Paragraph…, Link… and the lists' open dialogs the toolbar draws. They need a `FoliToolbar` for the
same editor (`FoliEditor`'s, or a `hidden` one).

### Shift+right-click

Shift+right-click keeps the browser's own menu, with its spelling suggestions and its other
entries. This is how a user reaches spelling suggestions while the context menu is on. Shift+F10
from the keyboard still opens Foli's menu, at the caret.

### Its entries

An entry is a `ContextMenuItem`:

- `key`: unique in the menu; also its class, `foli-context-<key>`.
- `label`: the text it shows, in English (translated by `messages`).
- `run(editor)`: what a pick does.
- `enabled(state)`: whether it shows now. Default: always. It runs once, when the menu opens.
- `separator`: a line before it.

`items` is a list of entries, or a function of the default ones. Use the function to add, drop
or reorder:

```tsx
import { insertText } from "@folijs/core";
import { type ContextMenuItem, FoliEditor } from "@folijs/react";

const signHere: ContextMenuItem = {
  key: "signHere",
  label: "Insert signature line",
  run: (editor) => {
    editor.run(insertText("Signature: ____________________"));
  },
  enabled: (state) => insertText("x")(state),
  separator: true,
};

export const Editor = () => (
  <FoliEditor
    contextMenu={{
      items: (defaults) => [...defaults.filter((item) => item.key !== "paste"), signHere],
    }}
  />
);
```

Keep `enabled` cheap: it is a dry run over the document. A read-only or comment-only editor
hides your entries too, since only Copy (and New comment) are offered there.

`FoliEditor` gives the menu the editor of the header, footer or note open on the page, so `run`
acts where the user right-clicked.

### Keyboard

The first entry takes the focus when the menu opens. ArrowUp and ArrowDown move (they wrap),
Home and End go to the first and last, Enter picks. Escape closes it and gives the document its
focus back; Tab closes it. It also closes when the focus leaves it.

## Messages and languages

`FoliEditor`'s `locale` translates both menus, with every other component
([toolbar.md](toolbar.md#language-and-labels)):

```tsx
import { FoliEditor } from "@folijs/react";
import { fr } from "@folijs/react/locales/fr";

export const Editor = () => <FoliEditor locale={fr} miniToolbar contextMenu />;
```

To change a few words, give each menu its own `messages`. They win over the locale's:

- The mini toolbar takes `ToolbarMessages`, the toolbar's messages. `toolbarProps.messages`
  does not reach it: pass the same object to both.
- The context menu takes `ContextMenuMessages`, by English label. `contextMenuMessages` lists
  the built-in ones ("Cut", "Paste", "Insert row above"…, and "Document menu", its accessible
  name). Its type takes any string, so it can translate your own entries' labels too.

```tsx
import { FoliEditor, type ToolbarMessages } from "@folijs/react";

const toolbarWords: ToolbarMessages = { Bold: "Negreta", Italic: "Cursiva" };

export const Editor = () => (
  <FoliEditor
    toolbarProps={{ messages: toolbarWords }}
    miniToolbar={{ messages: toolbarWords }}
    contextMenu={{
      messages: { Cut: "Retalla", Copy: "Copia", "Insert signature line": "Línia de signatura" },
    }}
  />
);
```

## Without FoliEditor

Both components can be used on their own, in a layout you compose
([canvas-and-hooks.md](canvas-and-hooks.md)). Then your app does what `FoliEditor` does: decide
where they open, close them, and give the document its focus back. Both need `editor` (they do
not read it from the provider), `at` (`{ x, y }` in viewport pixels) and `onClose`.

```tsx
import {
  FoliCanvas,
  type FoliCanvasHandle,
  FoliContextMenu,
  FoliEditorProvider,
  FoliMiniToolbar,
  FoliToolbar,
  useFoliEditor,
} from "@folijs/react";
import { useRef, useState } from "react";

type Point = { x: number; y: number };

export function Layout() {
  const editor = useFoliEditor();
  const canvas = useRef<FoliCanvasHandle>(null);
  const [menuAt, setMenuAt] = useState<Point | null>(null);
  const [miniAt, setMiniAt] = useState<Point | null>(null);
  return (
    <FoliEditorProvider editor={editor}>
      <FoliToolbar onClickCommand={() => canvas.current?.focus()} />
      <div
        onContextMenu={(event) => {
          if (event.shiftKey) return; // keep the browser's menu
          event.preventDefault();
          setMenuAt({ x: event.clientX, y: event.clientY });
        }}
        onMouseUp={(event) => {
          if (event.button !== 0) return;
          // After the editor has the selection the press made.
          setTimeout(() => {
            const selection = document.getSelection();
            if (!selection || selection.isCollapsed || !selection.rangeCount) return;
            const rect = selection.getRangeAt(0).getClientRects()[0];
            if (rect) setMiniAt({ x: rect.left, y: rect.top });
          });
        }}
      >
        <FoliCanvas ref={canvas} />
      </div>
      {miniAt && (
        <FoliMiniToolbar
          editor={editor}
          at={miniAt}
          onClose={() => setMiniAt(null)}
          onClickCommand={() => canvas.current?.focus()}
        />
      )}
      {menuAt && (
        <FoliContextMenu
          key={`${menuAt.x},${menuAt.y}`}
          editor={editor}
          at={menuAt}
          onClose={() => setMenuAt(null)}
          onFocusDocument={() => canvas.current?.focus()}
        />
      )}
    </FoliEditorProvider>
  );
}
```

Things to know:

- The context menu works out its entries once, when it mounts. Give it a new `key` for each
  place it opens, as above, so a second right-click shows the entries for the new selection.
- Pass `readOnly` or `commentOnly` to the context menu and `commentOnly` to the mini toolbar
  when your canvas is read-only or comment-only, and do not show the mini toolbar in a read-only
  editor.
- `onFocusDocument` is called before Cut and Copy run (they need the document's focus) and on
  Escape.
- With a header, footer or note open, `FoliEditor` passes that story's editor to the context
  menu. The mini toolbar finds it itself.
- Without a locale around (`FoliLocaleProvider`), both are English unless you pass `messages`.

## See also

- [toolbar.md](toolbar.md) for the toolbar items both menus share
- [editor.md](editor.md) for `FoliEditor`'s other props
- [Theming](../guides/theming.md#the-ribbons-parts): both take the toolbar's colors
