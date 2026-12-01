# FoliCanvas, provider and hooks

`FoliEditor` puts the toolbar, pages, comments and status bar in a fixed order. When you need
another layout (a toolbar in your own header, comments in a drawer, buttons of your own), build
it from the same parts:

- `useFoliEditor` creates the editor.
- `FoliEditorProvider` makes it available to everything below.
- `FoliCanvas` draws the document's pages.
- `FoliToolbar`, `FoliComments`, `FoliStatusBar`, `FoliRuler` and the other components go
  wherever you want.
- `useCurrentEditor`, `useEditorState` and `useCommand` connect your own controls.

If the default layout is fine, use [FoliEditor](editor.md) instead: it does the wiring described
below for you. The reference for these APIs is [Hooks and provider](../api.md#hooks-and-provider)
and [FoliCanvas](../api.md#folicanvas).

## A first layout

```tsx
import {
  FoliCanvas,
  FoliComments,
  FoliEditorProvider,
  FoliToolbar,
  useFoliEditor,
} from "@folijs/react";
import "@folijs/react/styles.css";

export function App() {
  const editor = useFoliEditor();
  return (
    <FoliEditorProvider editor={editor}>
      <header className="app-header">
        <h1>Contract</h1>
        <FoliToolbar />
      </header>
      <div className="app-body">
        <FoliCanvas placeholder="Start writing…" />
        <aside className="app-side">
          <FoliComments />
        </aside>
      </div>
    </FoliEditorProvider>
  );
}
```

Every Foli component takes an `editor` prop and, without it, uses the nearest
`FoliEditorProvider`'s. So you can also skip the provider and pass `editor={editor}` to each
component. The provider is simpler once there are more than two or three.

Your CSS arranges the parts. The stylesheet styles each component, not your layout around them.

## useFoliEditor

```tsx
const editor = useFoliEditor({
  initialContent: doc, // any version, migrated; default an empty document
  plugins, // may change later
  extensions, // read once
  author: "Ada Lovelace", // read once
  trackChanges: false, // read once
  reviewView: "markup", // read once
});
```

The editor is created on the first render and kept for the component's lifetime.

- Options are read once, except `plugins`. A list with other plugins later is applied in place
  (`editor.reconfigure`): the document, selection and undo stay. Make the plugins once, outside
  the component or in `useMemo`; new plugin objects every render reconfigure every render.
- A different `extensions` list later is ignored, with a warning in development. Give the
  component that calls `useFoliEditor` a new `key` to create a new editor.
- Invalid `initialContent` throws `FoliDocumentError` during render. Parse untrusted JSON with
  `parseDocument` before, where you can handle the error.

To load another document into the same editor, call `editor.setDocument(doc)`. It clears undo
history.

## FoliCanvas props

`FoliCanvas` is the editable document on real pages. The view owns the DOM inside it; it takes
no children.

| Prop           | Default        | Does                                                                 |
| -------------- | -------------- | -------------------------------------------------------------------- |
| `editor`       | the provider's | The editor to show.                                                  |
| `readOnly`     | `false`        | Read, select and copy; no editing.                                   |
| `placeholder`  | `""`           | Shown while the document is empty.                                   |
| `label`        | `"Document"`   | Accessible name of the editable area.                                |
| `upload`       | none           | Stores a pasted, dropped or inserted image file and returns its URL. |
| `resource`     | none           | The URL to draw a picture's image from. Keep it stable.              |
| `zoom`         | `1`            | How large the pages are drawn, 0.1 to 5.                             |
| `onZoomChange` | none           | Ctrl+wheel (Cmd+wheel) over the pages asks for a new zoom.           |
| `layout`       | the editor's   | `"print"`, `"web"` or `"read"`.                                      |
| `className`    | none           | Added to the `.foli-canvas` element.                                 |

`upload` and `resource` work as in [FoliEditor](editor.md#pictures-upload-and-resource). Without
`upload`, image files are not pasted, dropped or inserted.

### Layout

`layout` is Word's view of the document:

- `"print"`: the pages, with their size, margins, headers and footers.
- `"web"`: one flow at the canvas's width, without pages.
- `"read"`: Read Mode.

Without `layout`, the canvas follows the editor's own setting, which the View tab's buttons set
(`setViewLayout` from `@folijs/core`). Usually leave the prop out and let the toolbar drive it.
To switch from your own control:

```tsx
import { setViewLayout, viewLayout } from "@folijs/core";
import { useCurrentEditor, useEditorState } from "@folijs/react";

function WebLayoutSwitch() {
  const editor = useCurrentEditor();
  const web = useEditorState(viewLayout) === "web";
  return (
    <button
      type="button"
      aria-pressed={web}
      onClick={() => editor.run(setViewLayout(web ? "print" : "web"))}
    >
      Web layout
    </button>
  );
}
```

A new layout makes a new view on the same editor. The document, undo, selection and focus are
kept.

The editor's layout can also be `"outline"`. `FoliCanvas` still draws pages then; the outline is
a separate component, `FoliOutline`. `FoliEditor` swaps them for you. In your own layout, do the
same:

```tsx
function Document() {
  const layout = useEditorState(viewLayout);
  return layout === "outline" ? <FoliOutline /> : <FoliCanvas />;
}
```

### Zoom and fitZoom

The canvas does not keep a zoom of its own. Hold it in state, and pass it to the canvas and to
whichever controls change it:

```tsx
import {
  FoliCanvas,
  type FoliCanvasHandle,
  FoliEditorProvider,
  FoliStatusBar,
  FoliToolbar,
  useFoliEditor,
} from "@folijs/react";
import { useRef, useState } from "react";

export function ZoomableEditor() {
  const editor = useFoliEditor();
  const canvas = useRef<FoliCanvasHandle>(null);
  const [zoom, setZoom] = useState(1);
  const fit = (kind: "width" | "page") => canvas.current?.fitZoom(kind) ?? zoom;

  return (
    <FoliEditorProvider editor={editor}>
      <FoliToolbar zoom={{ value: zoom, onChange: setZoom, fit }} />
      <FoliCanvas ref={canvas} zoom={zoom} onZoomChange={setZoom} />
      <FoliStatusBar zoom={zoom} onZoomChange={setZoom} fitZoom={fit} />
    </FoliEditorProvider>
  );
}
```

- `fitZoom("width")` is the zoom that fits a page's width in the canvas's space; `"page"` fits
  a whole page. It only measures; call `setZoom` with the result.
- Without the toolbar's `zoom` prop, the View tab's zoom buttons are disabled.
- Without `onZoomChange`, Ctrl+wheel stays the browser's page zoom.

More in [ruler and status bar](ruler-and-status-bar.md).

### The canvas ref

`ref` on `FoliCanvas` gives `focus()` and `fitZoom(kind)`. `focus()` focuses the document and
shows the editor's selection. Call it after a button of your own runs a command, if the button
took the focus.

## What FoliEditor wires for you

In your own layout these are yours to do. Each line is what `FoliEditor` does internally:

| Concern                    | In your own layout                                                                                  |
| -------------------------- | --------------------------------------------------------------------------------------------------- |
| Saving on change           | `editor.subscribe` and check `tr.docChanged` (below).                                               |
| Read-only                  | `readOnly` on `FoliCanvas`, `disabled` on `FoliToolbar`, `readOnly` on `FoliComments`.              |
| Pictures from the toolbar  | Pass the same `upload` to `FoliToolbar` and `FoliCanvas`.                                           |
| Focus after toolbar clicks | `onClickCommand={() => canvas.current?.focus()}` on `FoliToolbar`.                                  |
| Zoom                       | State shared by canvas, toolbar and status bar (above).                                             |
| Comment-only mode          | `commentOnly({ author })` from core in `plugins`, `commentOnly` on the toolbar, a read-only canvas. |
| Ctrl+S                     | A plugin keymap for `"Mod-s"` that saves and calls `editor.markSaved`.                              |
| Outline view               | Show `FoliOutline` in place of `FoliCanvas` (above).                                                |
| Language                   | Wrap the tree in `FoliLocaleProvider`.                                                              |

### Saving on change

```tsx
import type { Editor } from "@folijs/core";
import { useEffect } from "react";

function useAutosave(editor: Editor, save: (json: string) => void) {
  useEffect(() => {
    let timer: ReturnType<typeof setTimeout> | undefined;
    const unsubscribe = editor.subscribe((_state, transactions) => {
      if (!transactions.some((tr) => tr.docChanged)) return; // a selection change
      clearTimeout(timer);
      timer = setTimeout(() => save(JSON.stringify(editor.getDocument())), 500);
    });
    return () => {
      clearTimeout(timer);
      unsubscribe();
    };
  }, [editor, save]);
}
```

`editor.getDocument()` serializes the whole document: debounce it. Keep `save` stable
(`useCallback`, or a module function) so the effect does not resubscribe each render.

### Ctrl+S

A keymap goes in `plugins`, which exist before the editor does. Keep the editor in a ref
for the key's handler:

```tsx
import { type Editor, Plugin } from "@folijs/core";
import { FoliCanvas, FoliEditorProvider, FoliStatusBar, useFoliEditor } from "@folijs/react";
import { useRef, useState } from "react";

export function SavingEditor({ save }: { save: (editor: Editor) => Promise<boolean> }) {
  const editorRef = useRef<Editor | null>(null);
  const saveRef = useRef(save);
  saveRef.current = save;
  const [plugins] = useState(() => [
    new Plugin({
      keymap: {
        "Mod-s": () => {
          const editor = editorRef.current;
          if (!editor) return false;
          const began = editor.state;
          void saveRef.current(editor).then((ok) => ok && editor.markSaved(began));
          return true; // the browser's "Save page" does not open
        },
      },
    }),
  ]);
  const editor = useFoliEditor({ plugins });
  editorRef.current = editor;

  return (
    <FoliEditorProvider editor={editor}>
      <FoliCanvas />
      <FoliStatusBar saved />
    </FoliEditorProvider>
  );
}
```

`markSaved(began)` marks the document saved as it was when the key was pressed, so edits typed
during the save stay unsaved. `FoliStatusBar`'s `saved` shows "Saved" or "Unsaved changes".

## useCurrentEditor

```tsx
const editor = useCurrentEditor();
```

The editor of the nearest `FoliEditorProvider` or `FoliEditor`. It throws outside one. It does
not re-render the component when the document changes; use it to run commands, and
`useEditorState` to read state.

## useEditorState

```tsx
const value = useEditorState((state, editor) => /* something small */, { editor?, isEqual? });
```

Selects a slice of the editor's state. The component re-renders only when the selected value
changes (by `Object.is`, or your `isEqual`).

- The selector runs after every transaction, including each keystroke. Keep it cheap.
- Return a primitive when you can. A new object or array every time re-renders every time,
  unless you pass `isEqual`.
- `editor` in the options reads another editor than the provider's.

### A word count

`countWords` from `@folijs/core` is Word's Word Count. The whole document's count is cached per
document, so moving the caret does not count again:

```tsx
import { countWords } from "@folijs/core";
import { useEditorState } from "@folijs/react";

export function WordCount() {
  const words = useEditorState((state) => countWords(state).words);
  const selected = useEditorState((state) =>
    state.selection.empty ? 0 : countWords(state, { selection: true }).words,
  );
  return (
    <span role="status" aria-live="off">
      {selected ? `${selected} of ${words} words` : `${words} words`}
    </span>
  );
}
```

`countWords` also gives `characters`, `charactersWithSpaces` and `paragraphs`. On very large
documents, prefer `FoliStatusBar`'s own count, or debounce your display.

### Several values at once

```tsx
const format = useEditorState(
  (_state, editor) => ({
    bold: editor.isMarkActive("bold"),
    italic: editor.isMarkActive("italic"),
  }),
  { isEqual: (a, b) => a.bold === b.bold && a.italic === b.italic },
);
```

## useCommand

`useCommand` gives a command's state for a button of your own: `{ enabled, run }`. `enabled` is
a dry run (`editor.can`) repeated after every transaction; `run()` runs it and returns whether
it applied. Both act on the header, footer or note open on its page if there is one, else on the
body, as the toolbar's buttons do.

It takes either a command or a command's name:

```tsx
import { toggleMark } from "@folijs/core";
import { useCommand } from "@folijs/react";

const bold = toggleMark("bold"); // made once, outside the component

useCommand(bold); // a command
useCommand(bold, { editor }); // on another editor than the provider's
useCommand("toggleMark", "bold"); // a named command of editor.commands, with its arguments
useCommand("undo");
```

Named commands are typed by `FoliCommands`, and plugins can add their own. A named command
that does not exist yet (its plugin not added) is disabled instead of throwing.

When you pass a command object, keep its identity: `useCommand(toggleMark("bold"))` written in
the render makes a new command every render, and the dry run runs again each time. Make it
outside the component, or use the named form.

### A custom bold button

```tsx
import { toggleMark } from "@folijs/core";
import { useCommand, useEditorState } from "@folijs/react";

const toggleBold = toggleMark("bold");

export function BoldButton() {
  const { enabled, run } = useCommand(toggleBold);
  const active = useEditorState((_state, editor) => editor.isMarkActive("bold"));
  return (
    <button
      type="button"
      aria-pressed={active}
      disabled={!enabled}
      // Keep the selection in the document: a mouse down would move the focus to the button.
      onMouseDown={(event) => event.preventDefault()}
      onClick={run}
    >
      Bold
    </button>
  );
}
```

- `onMouseDown` with `preventDefault` keeps the focus, and so the selection, in the document.
  Without it, the click runs the command on the right selection but leaves the focus on the
  button.
- `aria-pressed` tells screen readers the button is a toggle.
- To add a button to Foli's own toolbar instead, give it a toolbar item; see
  [toolbar](toolbar.md).

## Putting it together

```tsx
import { countWords, toggleMark } from "@folijs/core";
import {
  FoliCanvas,
  type FoliCanvasHandle,
  FoliComments,
  FoliEditorProvider,
  FoliStatusBar,
  FoliToolbar,
  toolbarItems,
  useCommand,
  useEditorState,
  useFoliEditor,
} from "@folijs/react";
import "@folijs/react/styles.css";
import { useRef, useState } from "react";

const toggleBold = toggleMark("bold");

function BoldButton() {
  const { enabled, run } = useCommand(toggleBold);
  const active = useEditorState((_s, editor) => editor.isMarkActive("bold"));
  return (
    <button
      type="button"
      aria-pressed={active}
      disabled={!enabled}
      onMouseDown={(e) => e.preventDefault()}
      onClick={run}
    >
      Bold
    </button>
  );
}

function Words() {
  const words = useEditorState((state) => countWords(state).words);
  return <span>{words} words</span>;
}

export function CustomEditor() {
  const editor = useFoliEditor();
  const canvas = useRef<FoliCanvasHandle>(null);
  const [zoom, setZoom] = useState(1);
  const focus = () => canvas.current?.focus();

  return (
    <FoliEditorProvider editor={editor}>
      <header className="bar">
        <BoldButton />
        <Words />
      </header>
      <FoliToolbar
        items={[[toolbarItems.undo, toolbarItems.redo], [toolbarItems.newComment]]}
        comments
        onClickCommand={focus}
      />
      <main className="split">
        <FoliCanvas ref={canvas} zoom={zoom} onZoomChange={setZoom} />
        <FoliComments />
      </main>
      <FoliStatusBar
        words={false}
        zoom={zoom}
        onZoomChange={setZoom}
        fitZoom={(kind) => canvas.current?.fitZoom(kind) ?? zoom}
      />
    </FoliEditorProvider>
  );
}
```

## Server rendering

The editor needs the browser to draw pages, but the components render on the server without
errors or warnings:

- `useFoliEditor` creates the editor on the server too; it has no DOM dependency.
- `FoliCanvas` renders an empty, labelled textbox. The document appears on hydration; its text
  is not in the server HTML.
- `FoliToolbar` renders its shell.
- The hooks fall back to plain effects on the server, so React 18 does not warn about layout
  effects.

Do not read `localStorage` or `window` while rendering. With the Next.js App Router, put the
editor in a client component (`"use client"`) and the stylesheet in the layout; see
[server rendering](../getting-started.md#server-rendering-nextjs-and-others).

## Gotchas

- Hooks and components without an `editor` prop throw outside a `FoliEditorProvider`.
- `useFoliEditor` options are read once, except `plugins`. Keep `plugins` stable.
- Keep `useEditorState` selectors cheap, and return primitives or pass `isEqual`.
- Keep commands passed to `useCommand` stable.
- A button that should not steal the focus calls `preventDefault()` on mouse down.
- `FoliCanvas` does not show the outline; render `FoliOutline` for that layout.
- The canvas, toolbar and status bar do not share a zoom unless you give them one.
