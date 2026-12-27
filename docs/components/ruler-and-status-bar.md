# Ruler, status bar and layout options

Word puts a few things around the pages: rulers above and beside them, a status bar under them,
and a small Layout Options button beside a selected picture. Foli has the same, as
`FoliRuler`, `FoliStatusBar` and `FoliLayoutOptions`. This page shows how to turn them on in
`FoliEditor`, how to place them yourself in your own layout, and how the zoom ties them
together. Every prop is in the reference: [`FoliRuler`](../api.md#foliruler),
[`FoliStatusBar`](../api.md#folistatusbar), [the View tab's zoom](../api.md#the-view-tabs-zoom)
and [`FoliEditor`](../api.md#folieditor).

## The quick way: `FoliEditor`

`FoliEditor` draws all three for you. Two props turn the ruler and the status bar on; the Layout
Options button is on by default.

```tsx
import { FoliEditor, wordRibbonTabs } from "@folijs/react";
import "@folijs/react/styles.css";

export function App() {
  return <FoliEditor toolbar={wordRibbonTabs} toolbarProps={{ units: "cm" }} ruler statusBar />;
}
```

With this:

- The horizontal ruler sits above the pages (sticky at the top while the page scrolls) and the
  vertical one beside them.
- The status bar sits under the pages, with the page number, the word count, the track changes
  switch and the zoom controls.
- The pages have a zoom of their own: the status bar, the View tab's Zoom group and
  Ctrl+wheel (Cmd+wheel) all change it.
- Selecting a picture or text box shows the Layout Options button beside it.

`toolbarProps.units` sets the unit of the toolbar's dialogs, and the rulers and the Layout
Options button take it too. Leave it out and Foli picks the unit from the browser's language
(see [Units](#units)).

## The ruler

### Showing and hiding it

The rulers follow a switch kept by the editor: Word's View ▸ Ruler. It is off when the editor is
made, as in Word. The `ruler` prop decides what `FoliEditor` does with it:

| `ruler`               | What happens                                                     |
| --------------------- | ---------------------------------------------------------------- |
| left out              | Rulers drawn while the switch is on; the switch starts off.      |
| `true`                | Same, but the switch is turned on when the editor is made.       |
| `{ units, messages }` | As `true`, with the rulers' own unit or translated strings.      |
| `false`               | Never drawn, whatever the switch says (for an app with its own). |

The switch is a toolbar item, `toolbarItems.ruler`. `wordRibbonTabs` has it in the View tab's
Show group. `defaultToolbarTabs` and the default toolbar do not have a View tab: add the item to
your groups if users should toggle it.

```tsx
import { FoliEditor, toolbarItems } from "@folijs/react";

export const Editor = () => (
  <FoliEditor
    toolbar={[
      [toolbarItems.undo, toolbarItems.redo],
      [toolbarItems.bold, toolbarItems.italic],
      [toolbarItems.ruler],
    ]}
  />
);
```

From code, use core's commands: `toggleRuler`, `setRulerShown(on)`, and `rulerShown(state)` to
read it. The switch is a view setting: it is not saved with the document, takes no undo step and
does not make the document dirty.

```ts
import { rulerShown, setRulerShown } from "@folijs/core";

editor.run(setRulerShown(true));
const on = rulerShown(editor.state);
```

The rulers are not drawn in the Outline view or in Focus.

### What users can do with it

The horizontal ruler covers the page the caret is on. It shades the page's margins and counts
from the left margin. Each marker is a slider:

- First-line indent (the marker pointing down), hanging indent (pointing up) and left indent
  (the box under them, moving both) of the caret's paragraph.
- Right indent.
- The page's left and right margins (the edges between the markers).
- The paragraph's tab stops.
- In a table, each column's right border. Dragging it sets the column's width, as dragging the
  border in the table does.

Tab stops work as in Word. The button at the ruler's start shows the kind of stop to add; each
click picks the next kind (left, center, right, decimal, bar). A click on the ruler adds a stop
of that kind. Drag a stop to move it, or drag it more than 16 px off the ruler to remove it.
Double-click a stop to open the Tabs dialog (this needs a toolbar, which owns the dialogs).

A drag shows a guide line down the page and changes the document once, on release: one undo
step. It snaps to 1/16 inch or 0.25 cm. Hold Alt to move freely and see the exact value. Escape
cancels the drag.

The vertical ruler covers the caret's page from its top. It shades the top and bottom margins
and has those two as sliders, nothing else.

Every handle also works from the keyboard: the arrow keys move it by one snap step, Page Up and
Page Down by half an inch or a centimetre. The full list is in
[keyboard.md](../keyboard.md#the-ruler-foliruler).

When the editor is read-only or comment-only, `FoliEditor` disables the rulers: they show, but
nothing moves.

### Placing the ruler yourself

Build your own layout from `FoliCanvas` and draw `FoliRuler` where you like. Read the switch
with `useEditorState` so the View tab's Ruler still works, and pass the pages' zoom so the ruler
measures them again when it changes.

```tsx
import { rulerShown } from "@folijs/core";
import {
  FoliCanvas,
  FoliEditorProvider,
  FoliRuler,
  FoliToolbar,
  useEditorState,
  useFoliEditor,
  wordRibbonTabs,
} from "@folijs/react";
import "@folijs/react/styles.css";

export function App() {
  const editor = useFoliEditor();
  const shown = useEditorState(rulerShown, { editor });
  const zoom = 1;
  return (
    <FoliEditorProvider editor={editor}>
      <FoliToolbar tabs={wordRibbonTabs} units="in" />
      {shown && <FoliRuler units="in" zoom={zoom} />}
      <div style={{ display: "flex" }}>
        {shown && <FoliRuler orientation="vertical" units="in" zoom={zoom} />}
        <FoliCanvas zoom={zoom} />
      </div>
    </FoliEditorProvider>
  );
}
```

Things to know:

- The ruler places its parts absolutely. The vertical one needs a height: a flex row next to
  the pages gives it one, as above.
- It reads its positions from the editor's view. Without a mounted `FoliCanvas` it is empty.
- The ruler itself is not zoomed. It lines up with the pages at any zoom, as long as you pass
  `zoom`.
- With a read-only or comment-only canvas, pass `disabled` yourself.
- When a header, footer or note is open on the page, the ruler edits that story.
- If you draw your own rulers inside `FoliEditor`'s `children`, set `ruler={false}` so it does
  not draw a second pair.

Colors come from the `--foli-ruler-*` CSS variables ([styling.md](../styling.md#css-variables)).

## The status bar

### What it shows

From left to right:

- **Page X of Y**: the page the caret is on. It comes from the view's layout, so it is empty
  until the pages are drawn.
- **Word count**: `N words`, or `N of M words` with a selection. A click opens Word's Word Count
  popover (pages, words, characters, paragraphs, and notes on request).
- **Language** of the selection, such as "English (United Kingdom)". Hidden when the text mixes
  languages or names none. A click asks the toolbar for the Language dialog; without a toolbar,
  or with a read-only one, nothing opens.
- **Saved** or **Unsaved changes** (off by default, see below).
- **Track changes: on/off**. A click switches it.
- **Zoom**, at the right end: Fit page width, Whole page, minus, a slider, plus and the
  percentage. Minus and plus step through Word's zooms: 10, 25, 50, 75, 100, 125, 150, 200, 300,
  400 and 500%.

Each of the first four parts has a boolean prop (`page`, `words`, `language`, `trackChanges`),
all `true` by default. The zoom part shows only when the bar has `onZoomChange`. The fit buttons
show only when it also has `fitZoom`.

The status bar has no view buttons (Read Mode, Print Layout, Web Layout) and does not show the
line number. The views are on the View tab.

It is a `role="group"` named "Status bar", not a live region: screen readers do not announce the
word count at each keystroke. Only the Saved part is a `role="status"`.

### Turning parts off

`statusBar` takes the bar's props, apart from `editor`, `zoom` and `onZoomChange`, which
`FoliEditor` supplies:

```tsx
<FoliEditor statusBar={{ language: false, trackChanges: false }} />;
```

### Saved and Unsaved changes

Give `FoliEditor` an `onSaveRequest` and three things happen: Ctrl+S (Cmd+S) in the document
calls it, the editor is marked saved after it returns, and the status bar shows Saved or Unsaved
changes.

```tsx
import type { Editor } from "@folijs/core";
import { FoliEditor } from "@folijs/react";

async function save(editor: Editor) {
  const response = await fetch("/api/document", {
    method: "PUT",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(editor.getDocument()),
  });
  // false: not saved, the bar keeps "Unsaved changes".
  return response.ok;
}

export const Editor = () => <FoliEditor statusBar onSaveRequest={save} />;
```

The rules, from `SaveResult`:

- The editor is marked saved as it was when the key was pressed. Edits made while the request
  was in flight still count as unsaved.
- Returning `false`, or a promise that resolves to `false` or rejects, marks nothing.
- Returning nothing (or `true`) marks the document saved.
- A document never saved yet shows Saved: there is nothing to save.

Changes to the document make it dirty: its content, comments, styles and settings, from
anyone, undo included. The view's settings (the layout, Focus, the ruler, the zoom) never do.

If you save another way (an autosave, a Save button of your own), call `editor.markSaved()`
after you write. To show the Saved part without `onSaveRequest`, pass
`statusBar={{ saved: true }}`.

## Zoom

### Who owns the zoom

The pages' zoom is a number: 1 is 100%, from 0.1 to 5. It uses CSS `zoom`, so the text is not
laid out again. There are three ways to run it in `FoliEditor`:

| Props                     | Zoom                                                     |
| ------------------------- | -------------------------------------------------------- |
| `statusBar` on, no `zoom` | `FoliEditor` keeps its own, starting at 100%.            |
| `zoom` and `onZoomChange` | Yours: store it, change it, save it per user.            |
| neither                   | Fixed at 100%. The View tab's Zoom buttons are disabled. |

Whichever owns it, the status bar, the View tab's Zoom group, Ctrl+wheel and the rulers all use
the same value. Ctrl+wheel changes it by 10% a notch; without `onZoomChange` (and without the
status bar's own zoom) the wheel is the browser's.

A controlled zoom, kept per user:

```tsx
import { FoliEditor, wordRibbonTabs } from "@folijs/react";
import { useState } from "react";

export function App() {
  const [zoom, setZoom] = useState(() => Number(localStorage.getItem("zoom")) || 1);
  return (
    <FoliEditor
      toolbar={wordRibbonTabs}
      statusBar
      zoom={zoom}
      onZoomChange={(next) => {
        setZoom(next);
        localStorage.setItem("zoom", String(next));
      }}
    />
  );
}
```

Passing `zoom` without `onZoomChange` fixes the zoom: the status bar then hides its zoom
controls.

### Fitting the page

`fitZoom("width")` and `fitZoom("page")` give the zoom at which a page's width, or a whole page,
fits the space the pages have. They are on `FoliCanvasHandle` and `FoliEditorHandle`:

```tsx
import { FoliEditor, type FoliEditorHandle } from "@folijs/react";
import { useRef, useState } from "react";

export function App() {
  const ref = useRef<FoliEditorHandle>(null);
  const [zoom, setZoom] = useState(1);
  return (
    <>
      <button type="button" onClick={() => setZoom(ref.current?.fitZoom("width") ?? 1)}>
        Page width
      </button>
      <FoliEditor ref={ref} zoom={zoom} onZoomChange={setZoom} />
    </>
  );
}
```

### The View tab's Zoom group

`wordRibbonTabs` has a View tab with a Zoom group: 100%, One Page, Multiple Pages and Page
Width, plus Full Screen in the Immersive group. `FoliEditor` wires them up when it has a zoom. In
your own layout, give `FoliToolbar` a `zoom` prop of type `ToolbarZoom`:

```tsx
<FoliToolbar
  tabs={wordRibbonTabs}
  zoom={{ value: zoom, onChange: setZoom, fit: (kind) => canvas.current?.fitZoom(kind) ?? zoom }}
/>;
```

Without `zoom` those buttons are disabled. Without `fit`, only 100% works. One Page, Multiple
Pages and Page Width work in Print Layout only. Multiple Pages also puts the pages side by side.
Full Screen uses the browser's Fullscreen API on the whole page and needs no zoom.

The same values feed a status bar in your own layout: `zoom`, `onZoomChange` and `fitZoom`.

## Layout Options

`FoliLayoutOptions` is Word's small button beside a selected picture or text box. It opens a
menu with the wrapping (In Line with Text, Square, Tight, Through, Top and Bottom, Behind Text,
In Front of Text) and, for a floating object, Move with Text or Fix Position on Page.

`FoliEditor` shows it by default; `layoutOptions={false}` turns it off. It is hidden when the
editor is read-only or comment-only. In your own layout:

```tsx
<FoliEditorProvider editor={editor}>
  <FoliToolbar />
  <FoliCanvas />
  <FoliLayoutOptions editor={editor} units="cm" />
</FoliEditorProvider>;
```

Things to know:

- `editor` is required here, unlike the other components.
- It is `position: fixed` and follows the object as the pages scroll. It renders nothing while
  no object is selected.
- The wrapping choices are disabled while track changes is on: Word cannot track them.
- `messages` takes the toolbar's messages; `units` is the unit of any dialog it opens.
- Pass `onClickCommand` to put the focus back in the document after a pick, as `FoliEditor`
  does.

The same menu is on the ribbon as `toolbarItems.layoutOptions`.

## Units

`LengthUnit` is `"in" | "cm"`. It sets how the rulers count and the unit of lengths in the
toolbar's dialogs and boxes, the print preview's margins and the Layout Options' dialogs.
Points stay points where Word shows points (font size, spacing).

The default follows Word's rule: inches when the browser's language is from the United States,
Liberia or Myanmar, centimetres everywhere else and on the server. Pass the unit yourself if
your users pick it, or to avoid a different first render between server and browser.

In `FoliEditor`, set it once in `toolbarProps.units`. The rulers, the mini toolbar and Layout
Options take it from there. `ruler={{ units }}` overrides it for the rulers only.

Boxes in the dialogs also accept a length typed with its own unit: `2 cm`, `1"`, `12 pt`, or
`mm`.

## Translating the strings

Each component takes `messages`, keyed by the English text: `rulerMessages` and
`statusBarMessages` list the keys. A `locale` on `FoliEditor` translates them all at once; a
component's own `messages` win over it. See [localization](../guides/localization.md).

## Printing

The stylesheet hides the rulers and the status bar in print. A
wrapper of your own around them may still add an empty sheet: see
[styling.md](../styling.md#print).

## See also

- [Backstage and print preview](backstage-and-print.md): the File tab, Save, Save As and Print.
- [Toolbar](toolbar.md): tabs, items and `units`.
- [Canvas and hooks](canvas-and-hooks.md): `FoliCanvas`, `useFoliEditor`, `useEditorState`.
- [Styling](../styling.md#elements-and-classes): the `.foli-ruler-*` and `.foli-status-*`
  classes.
