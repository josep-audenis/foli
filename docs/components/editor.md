# FoliEditor

`FoliEditor` is the all-in-one component: it creates an editor, shows Word's toolbar above the
document's pages and the comments pane beside them, and can add the status bar, rulers,
right-click menu and mini toolbar. Use it when you want a Word-like editor on a page and do not
need to place the parts yourself. To build your own layout from the same parts, see
[FoliCanvas, provider and hooks](canvas-and-hooks.md).

This page shows how to use it, task by task. Every prop with its type and default is in the
[reference](../api.md#folieditor).

## Minimal setup

```tsx
import { FoliEditor } from "@folijs/react";
import "@folijs/react/styles.css";

export function App() {
  return <FoliEditor placeholder="Start writing…" />;
}
```

That is an empty A4 document with the toolbar. Import the stylesheet once, anywhere in the app;
without it the pages and the toolbar have no layout. Installing the packages is in
[getting started](../getting-started.md#install), and changing the look in
[theming](../guides/theming.md).

`FoliEditor` is uncontrolled. The editor owns the document; React does not pass it back in on
every change. You give a document once, observe changes through `onChange`, and reach the editor
through a `ref`.

`FoliEditor` renders no wrapper element of its own. Its toolbar, pages and status bar are
siblings in your markup, so put it inside an element you size and theme.

## Loading a document

### From JSON

`initialContent` takes a saved document of any version (older ones are migrated). It is read
once, on mount:

```tsx
import { parseDocument } from "@folijs/core";
import { FoliEditor } from "@folijs/react";

const doc = parseDocument(JSON.parse(savedJson));

export function App() {
  return <FoliEditor initialContent={doc} />;
}
```

`parseDocument` validates the input and throws `FoliDocumentError` with the path of the problem.
Call it where the JSON enters your app, and decide there what to do when it fails.
[Getting started](../getting-started.md#load-and-save) has a complete example with
`localStorage`.

### From a .docx file

`@folijs/docx` reads a `.docx` into a document. Keep the package it returns: exporting with it
writes back the parts Foli does not edit, unchanged, and `packageImages` gives the pictures'
URLs.

```tsx
import { type DocxPackage, importDocx, packageImages } from "@folijs/docx";
import { FoliEditor, type FoliEditorHandle } from "@folijs/react";
import "@folijs/react/styles.css";
import { useEffect, useMemo, useRef, useState } from "react";

export function DocxEditor() {
  const ref = useRef<FoliEditorHandle>(null);
  const [pkg, setPkg] = useState<DocxPackage | null>(null);

  // One resolver per package: a new function draws every picture again.
  const images = useMemo(() => (pkg ? packageImages(pkg) : null), [pkg]);
  useEffect(() => () => images?.revoke(), [images]);

  async function open(file: File) {
    const imported = await importDocx(new Uint8Array(await file.arrayBuffer()));
    ref.current?.editor.setDocument(imported.document);
    setPkg(imported.package);
  }

  return (
    <>
      <input
        type="file"
        accept=".docx"
        onChange={(e) => e.target.files?.[0] && open(e.target.files[0])}
      />
      <FoliEditor ref={ref} resource={images?.url} />
    </>
  );
}
```

`importDocx` also returns `report` (what it kept as is, or could not read) and `trackRevisions`.
See [the reference](../api.md#folijsdocx) and the
[package README](../../packages/docx/README.md).

### Loading another document later

`initialContent` is not watched. To show another document, either call `setDocument` on the
editor (the example above), or give `FoliEditor` a new `key`:

```tsx
<FoliEditor key={documentId} initialContent={documents[documentId]} />;
```

|                        | `editor.setDocument(doc)`     | a new `key`              |
| ---------------------- | ----------------------------- | ------------------------ |
| Editor                 | the same one                  | a new one                |
| Undo history           | cleared                       | gone with the old editor |
| `plugins`/`extensions` | kept                          | read again               |
| `author`, tracking     | kept                          | read again               |
| `onChange`             | not called (you have the doc) | not called               |

Use a new `key` when the next document needs other `extensions`, another `author` or another
`trackChanges` setting, since those are read only when the editor is made.

## Saving

### onChange

`onChange` runs after every change to the content: typing, commands, undo. It does not run for
selection changes, nor for `setDocument`. It gets a `FoliChange`:

- `editor`: the editor.
- `transactions`: the transactions of this change.
- `document`: the whole document after this change, as JSON. It is a getter, serialized on the
  first read.

Reading `document` serializes the whole document, so do not read it on every keystroke.
Debounce, and read only the last change:

```tsx
import { type FoliChange, FoliEditor } from "@folijs/react";
import { useRef } from "react";

export function AutosavingEditor({ save }: { save: (json: string) => void }) {
  const latest = useRef<FoliChange | undefined>(undefined);
  const timer = useRef<ReturnType<typeof setTimeout> | undefined>(undefined);

  function onChange(change: FoliChange) {
    latest.current = change;
    clearTimeout(timer.current);
    timer.current = setTimeout(() => {
      if (latest.current) save(JSON.stringify(latest.current.document));
    }, 500);
  }

  return <FoliEditor onChange={onChange} />;
}
```

Save `change.document`, never `change`. `JSON.stringify(change)` also walks the editor and gives
an object `parseDocument` rejects.

`onChange` can be a new function on every render: `FoliEditor` always calls the latest one.

### Ctrl+S: onSaveRequest

`onSaveRequest` makes Ctrl+S (Cmd+S on macOS) in the document ask your app to save, instead of
the browser's "Save page". After your save, the editor is marked saved as it was when the key
was pressed:

```tsx
import type { Editor } from "@folijs/core";
import { FoliEditor } from "@folijs/react";

async function save(editor: Editor) {
  const response = await fetch("/api/document", {
    method: "PUT",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(editor.getDocument()),
  });
  if (!response.ok) return false; // nothing saved: the document stays unsaved
}

export function App() {
  return <FoliEditor onSaveRequest={save} statusBar />;
}
```

- Return nothing, `true`, or a promise of them: the document is marked saved.
- Return `false`, or reject: nothing is marked. A rejection is not caught for you.
- Edits made while the save runs stay unsaved: the mark is for the state at the key press.
- With `statusBar`, the status bar shows "Saved" or "Unsaved changes" (`editor.dirty`). With
  `titleBar`, the title bar shows it, and has a Save button that asks the same
  ([Title bar](toolbar.md#title-bar)).

`onSaveRequest` does not save by itself on a timer. Combine it with `onChange` if you want both.
Saving to `.docx` instead of JSON is `exportDocx(editor.getDocument(), pkg)` from
`@folijs/docx` ([reference](../api.md#folijsdocx)).

## The ref handle

A `ref` gives a `FoliEditorHandle`:

| Member          | Does                                                                              |
| --------------- | --------------------------------------------------------------------------------- |
| `editor`        | The `Editor`: `commands`, `setDocument`, `getDocument`, `subscribe`, `dirty`…     |
| `focus()`       | Focuses the document and shows the editor's selection.                            |
| `fitZoom(kind)` | The zoom that fits a page's width (`"width"`) or a whole page (`"page"`).         |
| `hint(target)`  | Shows a range, or a bookmark by name, for a few seconds without moving the caret. |

```tsx
import { FoliEditor, type FoliEditorHandle } from "@folijs/react";
import { useRef } from "react";

export function App() {
  const ref = useRef<FoliEditorHandle>(null);

  function insertSignature() {
    const handle = ref.current;
    if (!handle) return;
    handle.editor.commands.insertText("Kind regards,");
    handle.focus();
  }

  return (
    <>
      <button type="button" onClick={insertSignature}>
        Sign
      </button>
      <button type="button" onClick={() => ref.current?.hint({ bookmark: "Summary" })}>
        Where is the summary?
      </button>
      <FoliEditor ref={ref} />
    </>
  );
}
```

`hint` returns `false` when no page shows the target. The editor's methods and commands are
listed under [Editor](../api.md#editor) and [Commands](../api.md#commands).

## Read-only and comment-only

`readOnly` lets the user read, select and copy. The toolbar is disabled, the mini toolbar does
not open, and the comments pane is read-only:

```tsx
<FoliEditor initialContent={doc} readOnly />;
```

`commentOnly` is for reviewers. The user can select, copy, find and comment (reply, resolve,
delete), but cannot change the text:

```tsx
<FoliEditor initialContent={doc} commentOnly author="Ada Lovelace" />;
```

- The pages are read-only and the toolbar keeps only commenting and review items.
- Core's `commentOnly({ author })` plugin refuses every other local change, including ones made
  through `editor.commands`. Changes received from a collaboration session still apply.
- By default the pane lets the user edit and delete only `author`'s comments, and resolve any.
  `onlyOwnComments` sets that rule separately, also outside comment-only mode.

### Protected documents

A document protected in Word (Review ▸ Restrict Editing) is edited as its protection says: not at all, with comments
only, with tracked changes only, or in its form's fields only. With a mode of yours too, the stricter holds. Review ▸
Restrict Editing starts and stops it. An app that fills or rewrites such documents itself passes
`protection="ignore"`:

```tsx
<FoliEditor initialContent={doc} protection="ignore" />;
```

None of these is access control. A document's protection is a guard against slips: it is not encrypted. Code can still change a read-only document through `editor`,
and a user can change what the browser sends. Check what your server receives.

You can switch either prop at any time; the editor and its undo history stay.

## Author, tracked changes and review view

These three props are read once, when the editor is made:

```tsx
<FoliEditor author="Ada Lovelace" trackChanges reviewView="simple" />;
```

- `author`: the name tracked changes and new comments are made in. Default `"Author"`.
- `trackChanges`: start with Track Changes on. The Review tab turns it on and off later.
- `reviewView`: how tracked changes show at first: `"markup"` (all markup, the default),
  `"simple"` or `"final"`. The Review tab changes it later.

When you open a `.docx`, pass `trackChanges={imported.trackRevisions}` with a new `key` to follow
the file's own setting. To change the author for a signed-in user, give a new `key` as well.

`mentions` and `onMention` let comments tag people after `@`. See [comments](comments.md).

## Choosing the parts

Each part of Word's window is a prop. The defaults show the toolbar, the comments pane while
the document has comments, and the Layout Options button on a selected picture:

| Prop            | Default  | Shows                                                                 | More                                            |
| --------------- | -------- | --------------------------------------------------------------------- | ----------------------------------------------- |
| `toolbar`       | `true`   | Word's toolbar above the pages                                        | [Toolbar](toolbar.md)                           |
| `comments`      | `"auto"` | The comments pane: `"auto"` while there are comments, `true`, `false` | [Comments](comments.md)                         |
| `titleBar`      | `false`  | Quick access, the document's name, whether it is saved, your buttons  | [Toolbar](toolbar.md#title-bar)                 |
| `statusBar`     | `false`  | Page, word count, language, tracking and zoom under the pages         | [Ruler and status bar](ruler-and-status-bar.md) |
| `ruler`         | not set  | The rulers, while the View tab's Ruler is on                          | [Ruler and status bar](ruler-and-status-bar.md) |
| `contextMenu`   | `false`  | Word's right-click menu on the document                               | [Menus](menus.md)                               |
| `miniToolbar`   | `false`  | Word's mini toolbar over a selection made with the mouse              | [Menus](menus.md)                               |
| `layoutOptions` | `true`   | The Layout Options button beside a selected picture or text box       | [Ruler and status bar](ruler-and-status-bar.md) |

The navigation pane (Find, headings, pages) is always there and opens from the toolbar or
Ctrl+F; see [navigation](navigation.md).

### Toolbar

`toolbar` takes `true`, `false`, groups of items, or tabs:

```tsx
import { FoliEditor, toolbarItems, wordRibbonTabs } from "@folijs/react";

// Word's full ribbon, with contextual tabs.
<FoliEditor toolbar={wordRibbonTabs} />;

// A short toolbar of your choice.
<FoliEditor
  toolbar={[
    [toolbarItems.undo, toolbarItems.redo],
    [toolbarItems.bold, toolbarItems.italic, toolbarItems.underline],
  ]}
/>;
```

`toolbarProps` passes more of `FoliToolbar`'s props, such as `tab`, `onTabChange`, `label`,
`className`, `messages` and `units` (`"cm"` or `"in"`). `units` is also used by the rulers, the
Layout Options button and the mini toolbar that `FoliEditor` shows. See [toolbar](toolbar.md).

### Rulers

`ruler` follows Word: the rulers show while the View tab's Ruler is on, which is off at first.

- Not set: the user can turn them on from the View tab.
- `true`, or `{ units, messages }`: also turned on when the editor is made.
- `false`: never drawn, even if the View tab's Ruler is on. Use this when you draw your own
  `FoliRuler`.

### Status bar, context menu and mini toolbar

`true` shows each with its defaults. An object passes options:

```tsx
<FoliEditor statusBar={{ language: false }} contextMenu={{ items: myMenuItems }} miniToolbar />;
```

`statusBar` takes `FoliStatusBar`'s props except `editor`, `zoom` and `onZoomChange`.
`contextMenu` and `miniToolbar` take `items` and `messages`. Shift+right-click keeps the
browser's own menu, for spelling suggestions.

## Zoom

How the zoom works depends on whether you give `zoom`:

- With `statusBar` and no `zoom`: `FoliEditor` keeps the zoom itself. The status bar's slider,
  Ctrl+wheel and the View tab's zoom buttons all work.
- With `zoom` and `onZoomChange`: you own it. Ctrl+wheel and the controls ask for a new value
  through `onZoomChange`; set it.
- Neither: the pages stay at 100%, Ctrl+wheel is the browser's, and the View tab's zoom buttons
  are disabled.

```tsx
import { FoliEditor } from "@folijs/react";
import { useState } from "react";

export function ZoomedEditor() {
  const [zoom, setZoom] = useState(1); // 1 is 100%, from 0.1 to 5
  return (
    <>
      <output>{Math.round(zoom * 100)}%</output>
      <FoliEditor zoom={zoom} onZoomChange={setZoom} statusBar />
    </>
  );
}
```

The zoom scales the drawn pages; the text is not flowed again. `ref.current.fitZoom("width")`
gives the zoom that fits a page's width in the space the pages have.

## Pictures: upload and resource

Without `upload`, pictures cannot be pasted, dropped or inserted. Give a function that stores
the file and returns its URL:

```tsx
async function upload(file: File) {
  const body = new FormData();
  body.append("file", file);
  const response = await fetch("/api/images", { method: "POST", body });
  if (!response.ok) throw new Error("Upload failed");
  const { url } = await response.json();
  return url; // or { src: url, alt: "…" }
}

<FoliEditor upload={upload} />;
```

The toolbar's Picture button uses the same function. Returning a `data:` URL works too, but it
puts the whole image into the document's JSON.

`resource` maps a picture's stored key to the URL to draw it from. You need it for documents
imported from `.docx` (`packageImages(pkg).url`, shown above) or when your images need signed
URLs. Keep the function's identity stable with `useMemo` or `useCallback`: a new function draws
every picture again. Return `null` to show the picture's empty box.

## Language

`locale` sets the language of every component `FoliEditor` shows, and of the Foli components
inside its `children`:

```tsx
import { FoliEditor } from "@folijs/react";
import { es } from "@folijs/react/locales/es";

<FoliEditor locale={es} />;
```

Shipped languages are `ca`, `de`, `es`, `fr`, `it` and `pt`; English is the default. A
`FoliLocaleProvider` higher up works too. A component's own `messages`, such as
`toolbarProps.messages`, win over the locale. See [localisation](../guides/localization.md).

## Children

`children` render between the toolbar and the pages, inside the editor's context. Hooks work
there without passing the editor:

```tsx
import { FoliEditor, useEditorState } from "@folijs/react";

function UnsavedBadge() {
  // Re-renders only when `dirty` flips, not on every keystroke.
  const dirty = useEditorState((_state, editor) => editor.dirty);
  return dirty ? <span className="badge">Unsaved</span> : null;
}

<FoliEditor onSaveRequest={save /* from "Ctrl+S" above */}>
  <UnsavedBadge />
</FoliEditor>;
```

For anything placed elsewhere (a sidebar, a header bar), build the layout yourself with
[the provider and hooks](canvas-and-hooks.md), or reach the editor through a `ref`.

## Plugins and extensions

`plugins` adds behavior: keymaps, commands, collaboration. `extensions` adds custom nodes and
marks.

```tsx
import { autoFormat, wordKeymap } from "@folijs/core";
import { FoliEditor } from "@folijs/react";

// Made once, outside the component.
const plugins = [wordKeymap(), autoFormat()];

<FoliEditor plugins={plugins} />;
```

- `plugins` can change later. A list with other plugins replaces them in place: the document,
  the selection and undo stay. An inline array of the same plugin objects is not a change, but
  `[wordKeymap()]` written in the render makes new plugins every time. Make them once.
- `extensions` is read once. A different list later is ignored, with a warning in development.
  Give `FoliEditor` a new `key` to use it.

`wordKeymap()` gives keys such as Ctrl+Shift+L and Ctrl+D Word's meaning, and `autoFormat()` is
Word's AutoFormat As You Type; see [keyboard](../keyboard.md#words-keys-wordkeymap-opt-in). How to
write your own is in [extensions](../guides/extensions.md).

## Other canvas props

`FoliEditor` passes these to its [FoliCanvas](canvas-and-hooks.md#folicanvas-props):

- `placeholder`: shown while the document is empty.
- `label`: the editable area's accessible name, default "Document". Give each editor on a page
  its own.
- `layout`: `"print"`, `"web"` or `"read"`. Without it the View tab's choice is used, which is
  usually what you want.
- `className`: added to the `.foli-canvas` element.

## Recipe: a Word-like full setup

Everything on, with saving, pictures, `.docx` import and a reviewer name:

```tsx
import { autoFormat, type Editor, wordKeymap } from "@folijs/core";
import { type DocxPackage, exportDocx, importDocx, packageImages } from "@folijs/docx";
import { FoliEditor, type FoliEditorHandle, wordRibbonTabs } from "@folijs/react";
import "@folijs/react/styles.css";
import { useEffect, useMemo, useRef, useState } from "react";

const DOCX = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
const plugins = [wordKeymap(), autoFormat()];

async function upload(file: File): Promise<string> {
  const body = new FormData();
  body.append("file", file);
  const response = await fetch("/api/images", { method: "POST", body });
  if (!response.ok) throw new Error("Upload failed");
  return (await response.json()).url;
}

async function saveJson(editor: Editor) {
  const response = await fetch("/api/document", {
    method: "PUT",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(editor.getDocument()),
  });
  return response.ok;
}

export function WordLikeEditor({ user }: { user: string }) {
  const ref = useRef<FoliEditorHandle>(null);
  const [pkg, setPkg] = useState<DocxPackage>();
  const images = useMemo(() => (pkg ? packageImages(pkg) : undefined), [pkg]);
  useEffect(() => () => images?.revoke(), [images]);

  async function open(file: File) {
    const imported = await importDocx(new Uint8Array(await file.arrayBuffer()));
    ref.current?.editor.setDocument(imported.document);
    setPkg(imported.package);
  }

  async function download() {
    const editor = ref.current?.editor;
    if (!editor) return;
    const bytes = await exportDocx(editor.getDocument(), pkg);
    const url = URL.createObjectURL(new Blob([bytes], { type: DOCX }));
    Object.assign(document.createElement("a"), { href: url, download: "document.docx" }).click();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
  }

  return (
    <div className="word-like">
      <div className="files">
        <input
          type="file"
          accept=".docx"
          onChange={(e) => e.target.files?.[0] && open(e.target.files[0])}
        />
        <button type="button" onClick={download}>
          Download .docx
        </button>
      </div>
      <FoliEditor
        ref={ref}
        author={user}
        plugins={plugins}
        toolbar={wordRibbonTabs}
        toolbarProps={{ units: "cm" }}
        comments
        statusBar
        ruler
        contextMenu
        miniToolbar
        upload={upload}
        resource={images?.url}
        onSaveRequest={saveJson}
        placeholder="Start writing…"
      />
    </div>
  );
}
```

Give the wrapper a height and let the pages scroll inside it; see [styling](../styling.md).

## Gotchas

- Import `@folijs/react/styles.css` once. Without it the layout is broken.
- `initialContent`, `extensions`, `author`, `trackChanges` and `reviewView` are read once. Use a
  new `key` to change them.
- Keep `plugins` and `resource` stable between renders.
- Read `change.document` only when you save.
- `readOnly` and `commentOnly` are not security. Check on the server.
- `FoliEditor` renders in server rendering as an empty shell; the document appears in the
  browser. See [server rendering](../getting-started.md#server-rendering-nextjs-and-others).
