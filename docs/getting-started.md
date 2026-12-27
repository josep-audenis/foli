# Getting started

Foli is a document editor for the web: a document on real pages (A4 or Letter, with margins),
edited in the browser, stored as JSON. This guide uses the React package. Without React, see
[Using the view without React](#using-the-view-without-react).

> **1.x:** the public API and the saved format change only as semver allows; changes are listed
> in each package's `CHANGELOG.md`. What 1.0 promises: [versions and deprecation](deprecation.md);
> upgrading: [migrating from 0.x](guides/migrating-from-0x.md). Read the
> [known limitations](limitations.md) before you ship.

## Install

```bash
npm install @folijs/react @folijs/view @folijs/core react react-dom
```

`@folijs/react` works with React 18.2+ and 19. `@folijs/core` holds the document functions
(`createDocument`, `parseDocument`). Since 1.0.0, `@folijs/react`, `@folijs/view`, `@folijs/docx`
and `@folijs/pdf` take `@folijs/core` (and `@folijs/react` also `@folijs/view`) as peer
dependencies at exactly their own version, so the app has one copy of the engine: install all
`@folijs/*` packages at the same version and upgrade them together (npm 7+ and pnpm install
peers themselves; with other package managers list them as above). `@folijs/agent` is the
exception: it has its own 0.x version, and each of its versions asks for one exact core.

With TypeScript, the published types need 5.7 or later (`exportDocx` gives a
`Uint8Array<ArrayBuffer>`, ready for a `Blob`).

## Show an editor

```tsx
import { FoliEditor } from "@folijs/react";
import "@folijs/react/styles.css";

export function App() {
  return <FoliEditor placeholder="Start writing…" />;
}
```

That gives an empty A4 document with Word's formatting toolbar (paragraph style, font, size,
bold, italic, underline, strikethrough, link, text color, highlight, alignment, line spacing,
bulleted and numbered lists, indent, undo, redo, page break). The stylesheet holds the
default theme; see [styling.md](styling.md) to change it.

## Load and save

A saved document is a schema v5 document (`FoliDocument`, Word's model): its content tree
with the styles, numbering, comments, page setup, headers, footers, notes and content controls'
properties beside it ([document-model.md](document-model.md)). Store it as JSON. Documents saved
by 0.1.0 to 0.5.0 still load: `parseDocument` and `FoliEditor` migrate them. 0.5.0 cannot read
documents saved by 0.6.0.

```tsx
import { createDocument, type EditorDocument, parseDocument } from "@folijs/core";
import { type FoliChange, FoliEditor } from "@folijs/react";
import "@folijs/react/styles.css";

const KEY = "my-document";

/** The saved document, or a new one (also when the saved one no longer parses). */
function load(): EditorDocument {
  const saved = localStorage.getItem(KEY);
  try {
    if (saved) return parseDocument(JSON.parse(saved));
  } catch (error) {
    console.warn("Ignoring the saved document:", error);
  }
  return createDocument();
}

// Save once typing pauses: `change.document` is serialized only when read.
let latest: FoliChange | undefined;
let timer: ReturnType<typeof setTimeout> | undefined;
function save(): void {
  if (latest) localStorage.setItem(KEY, JSON.stringify(latest.document));
  latest = undefined;
}
function onChange(change: FoliChange): void {
  latest = change;
  clearTimeout(timer);
  timer = setTimeout(save, 300);
}
addEventListener("pagehide", save);

const initial = load();

export function App() {
  return <FoliEditor initialContent={initial} onChange={onChange} />;
}
```

This runs in the browser only (module-level `localStorage` and `addEventListener`). With server
rendering, see [Next.js](#server-rendering-nextjs-and-others).

- `parseDocument` is the trust boundary: it validates input (content, styles, numbering,
  comments and page setup; an older document before it is migrated) and throws
  `FoliDocumentError`, whose message names where the problem is
  (`content.content[2]...`), instead of dropping content it does not understand.
- Save `change.document`, never `change` itself: `JSON.stringify(change)` gives
  `{ editor, transactions, document }`, which `parseDocument` rejects.
- `onChange` runs after every change to the content (typing, commands, undo), not for selection
  changes. Read `change.document` when you save, not on every keystroke: it serializes the
  whole document.
- `initialContent` is read once, on mount. To load another document later, call
  `editor.setDocument(doc)` through a ref (below), or give `FoliEditor` a new `key`.

## Images

A document names its pictures' images in `resources`, each by where its bytes are: a `url` your
app serves, a `data:` URL in the document itself, or a part of the Word file it was imported from
(`word/media/image1.png`). The first two go wherever the document goes. The third does not:
`importDocx` gives the document and its package, and only who has the package can show it.

**Opening a Word file.** Hand the editor the package's images with `resource`, or each such
picture is drawn as Word's broken picture (a box at its size, "This image cannot be displayed", a
console warning per resource):

```tsx
import { importDocx, packageImages } from "@folijs/docx";

const { document, package: pkg } = await importDocx(bytes);
const images = packageImages(pkg); // object URLs for the package's images, made when shown

<FoliEditor initialContent={document} resource={images.url} />;
// When this document is closed or another loaded:
images.revoke();
```

These URLs exist in this tab only. That is enough to open, edit and export a file in one sitting.

**Saving, reloading, collaborating.** Keep the images with the document, before the editor or the
session starts:

| Helper                                                                                             | Images go                        | Use it for                                                             |
| -------------------------------------------------------------------------------------------------- | -------------------------------- | ---------------------------------------------------------------------- |
| `embedImages(document, pkg)`                                                                       | in the document, as `data:` URLs | small documents, without image storage                                 |
| `uploadImages(document, pkg, upload)`                                                              | where your `upload` puts them    | large documents, collaboration: the document stays small               |
| neither: the `.docx` bytes saved beside the document, `readPackage` and `packageImages` on loading | in the file, as they came        | one person's documents, with everything else the package holds at hand |

Save the `.docx` bytes too when the document will be exported again: charts and content Foli keeps
verbatim are only in the package, and a document with them cannot be exported without it.

```ts
import { embedImages, importDocx, uploadImages } from "@folijs/docx";

const { document, package: pkg } = await importDocx(bytes);

// In the document, 3 MB each and 10 MB in all at most by default:
const { document: kept, skipped } = embedImages(document, pkg);

// Or in your storage: `upload` returns the http(s) URL each is served from.
const stored = await uploadImages(document, pkg, async (image, contentType) => {
  const response = await fetch("/images", {
    method: "POST",
    headers: { "content-type": contentType },
    body: image,
  });
  if (!response.ok) throw new Error(`Upload failed: ${response.status}`);
  return (await response.json()).url;
});
```

- `skipped` lists what stayed in the package (`key` and `reason`: over the budget, an upload that
  failed): tell the user, or call `uploadImages` with the document `embedImages` gave to store only
  what did not fit. Those images still show in this tab through `resource`.
- A document with embedded images can be over 13 MB of JSON. Store it on your server or in
  IndexedDB: the `localStorage` of the quick start holds about 5 MB and then throws. Or pass a
  smaller `perDocument`.
- Serve uploads with `X-Content-Type-Options: nosniff`, and SVGs from another origin than your
  app's: they are the file's bytes ([security](security.md)).
- A picture pasted, dropped or inserted in the editor goes where the editor's `upload` option puts
  it: return your storage's URL (or a `data:` URL). An object URL (`blob:`) ends with the tab.
- Content copied from a web page names most of its pictures by their address. Foli never fetches
  one on its own: the picture arrives as a gray box with its alt text. Pass `webImage` to show it:

  ```tsx
  <FoliEditor
    webImage={async (url) => {
      // Your server fetches and stores it; the page itself mostly may not (CORS).
      const response = await fetch(`/images/from?url=${encodeURIComponent(url)}`, { method: "POST" });
      return response.ok ? (await response.json()).url : null;
    }}
  />
  ```
- In a collaborative session a picture's image travels with its step, and who joins gets the
  images with the document. A `data:` image over the authority's limits (3 MB each, 10 MB in
  all) is refused and stops that client's sending, so prefer an `upload` that
  returns a URL ([collaboration](guides/collaboration.md)).

**Exporting.** `exportDocx` writes every picture or fails; it never leaves one out. An image comes
from the package when you pass it, else the document's `data:` URL, else `ExportOptions.resource`,
else, in a browser, its `url` fetched: your image server must allow your page (CORS) and your
Content Security Policy must allow it in `connect-src`. On a server nothing is fetched: give the
bytes through `resource`. Export with the package whenever you have it: it holds more than the
pictures. `@folijs/pdf`'s `exportPdf` draws the document's `data:` images by itself and never
fetches a URL: give it the bytes of any other image, at a URL or still in the package, through its
`resources` option.

EMF, WMF and TIFF images are drawn as broken pictures (browsers do not draw EMF or WMF, and most
not TIFF); they are kept, uploaded and exported as the others are.

## Reach the editor from outside

A `ref` on `FoliEditor` gives its `editor` and `focus()`:

```tsx
import { parseDocument } from "@folijs/core";
import { FoliEditor, type FoliEditorHandle } from "@folijs/react";
import { useRef } from "react";

export function App() {
  const ref = useRef<FoliEditorHandle>(null);
  async function open(file: File) {
    const doc = parseDocument(JSON.parse(await file.text()));
    ref.current?.editor.setDocument(doc); // replaces the document and clears undo history
    ref.current?.focus();
  }
  return (
    <>
      <input
        type="file"
        accept=".json"
        onChange={(e) => e.target.files?.[0] && open(e.target.files[0])}
      />
      <FoliEditor ref={ref} />
    </>
  );
}
```

`setDocument` does not call `onChange` (its caller already has the document). Through
`editor.commands` code can also edit: `editor.commands.toggleMark("bold")`,
`editor.commands.setBlockType("heading", { level: 2 })`, `editor.commands.undo()`; see
[api.md](api.md#editor).

## Read-only

```tsx
<FoliEditor initialContent={doc} readOnly />;
```

The text stays selectable and copyable; the toolbar is disabled. Code can still change the
document through `editor`.

## Your own layout and buttons

`FoliEditor` is a shortcut for the parts below. Use them for your own toolbar or layout:

```tsx
import type { Editor } from "@folijs/core";
import {
  FoliCanvas,
  FoliEditorProvider,
  FoliToolbar,
  useCurrentEditor,
  useEditorState,
  useFoliEditor,
} from "@folijs/react";
import { useEffect } from "react";

function BoldButton() {
  const editor = useCurrentEditor();
  // Re-renders this button only when the value changes, not on every keystroke.
  const active = useEditorState((_state, editor) => editor.isMarkActive("bold"));
  return (
    <button
      type="button"
      aria-pressed={active}
      onMouseDown={(e) => e.preventDefault()} // keep the selection in the document
      onClick={() => editor.commands.toggleMark("bold")}
    >
      Bold
    </button>
  );
}

// What FoliEditor's onChange does, for an editor you created yourself.
function useSave(editor: Editor, save: (json: string) => void) {
  useEffect(() => {
    let timer: ReturnType<typeof setTimeout> | undefined;
    const unsubscribe = editor.subscribe((_state, transactions) => {
      if (!transactions.some((tr) => tr.docChanged)) return; // a selection change
      clearTimeout(timer);
      timer = setTimeout(() => save(JSON.stringify(editor.getDocument())), 300);
    });
    return () => {
      clearTimeout(timer);
      unsubscribe();
    };
  }, [editor, save]);
}

const saveToStorage = (json: string) => localStorage.setItem("my-document", json);

export function App() {
  const editor = useFoliEditor(); // or useFoliEditor({ initialContent: doc })
  useSave(editor, saveToStorage);
  return (
    <FoliEditorProvider editor={editor}>
      <BoldButton />
      <FoliToolbar />
      <FoliCanvas placeholder="Start writing…" />
    </FoliEditorProvider>
  );
}
```

`useEditorState`'s selector runs after every transaction: keep it cheap (no `editor.can(...)`
dry runs over a large selection). With `<FoliCanvas readOnly />`, pass `<FoliToolbar disabled />`
too. `FoliEditor` itself takes `children`, rendered between its toolbar and the pages, inside
its context.

To keep Word's toolbar but change what it holds, give it groups of items: the built-in ones by
name from `toolbarItems`, and your own, enabled by their command's dry run. `useCommand` gives a
button of your own the same (`{ enabled, run }`):

```tsx
import { toggleMark } from "@folijs/core";
import { FoliEditor, type ToolbarItem, toolbarItems, useCommand } from "@folijs/react";

const crossOut: ToolbarItem = {
  key: "crossOut",
  label: "Cross out",
  icon: "✗", // `label` is then its accessible name
  command: toggleMark("strike"), // enabled while `editor.can(command)`
  pressed: (_state, editor) => editor.isMarkActive("strike"),
};

function UndoButton() {
  const { enabled, run } = useCommand("undo"); // or useCommand(undo); acts on an open header too
  return (
    <button type="button" disabled={!enabled} onMouseDown={(e) => e.preventDefault()} onClick={run}>
      Undo
    </button>
  );
}

export function App() {
  return (
    <FoliEditor
      toolbar={[
        [toolbarItems.undo, toolbarItems.redo],
        [toolbarItems.bold, toolbarItems.italic, crossOut],
        [toolbarItems.table, toolbarItems.picture],
      ]}
    >
      <UndoButton />
    </FoliEditor>
  );
}
```

Your items keep the toolbar's keyboard use (one tab stop, arrow keys), `aria-pressed`, and the
document's focus and selection on click. A menu of your own is an item with `actions` ([api.md](api.md#toolbar-items)).
`plugins` and `extensions` are read once, when the editor is created: to change them, give
`FoliEditor` a new `key` (a changed list is otherwise ignored, with a warning unless
`process.env.NODE_ENV` is `"production"` at run time).

## Keyboard

| Keys (Ctrl on Windows/Linux, Cmd on macOS)                  | Does                                                        |
| ----------------------------------------------------------- | ----------------------------------------------------------- |
| Ctrl+B, Ctrl+I, Ctrl+U                                      | bold, italic, underline                                     |
| Ctrl+Z; Ctrl+Shift+Z or Ctrl+Y                              | undo; redo                                                  |
| Enter; Shift+Enter                                          | new paragraph; line break                                   |
| Ctrl+Enter                                                  | page break                                                  |
| Ctrl+A                                                      | select all                                                  |
| Ctrl+Shift+V                                                | paste as plain text                                         |
| Ctrl+K                                                      | add or edit a link (the toolbar's link dialog)              |
| Ctrl+click on a link                                        | open it in a new tab                                        |
| Arrows next to a table or other content Foli keeps as it is | select it (a click does too); arrows again: past it         |
| Typing, Backspace on selected content                       | replace it with text; delete it                             |
| Ctrl+Shift+8; Ctrl+Shift+7                                  | bulleted list; numbered list (again: back to paragraphs)    |
| Tab; Shift+Tab at a list paragraph's start                  | one level deeper; one level up (out of the list at the top) |
| Enter on an empty list paragraph                            | one level up; at the top, leave the list                    |
| Backspace at a list paragraph's start                       | remove its number (the text stays where it was)             |
| Tab elsewhere                                               | type a tab, as in Word                                      |
| F9                                                          | update the field at the caret, or those selected            |
| Ctrl+A, then F9                                             | update every field                                          |
| Alt+F9                                                      | show or hide field codes                                    |
| Backspace after, or Delete before, a field                  | select it; the same key again deletes it                    |
| Escape, then Tab or Shift+Tab                               | move the focus on (out of the editor)                       |

Word and line deletion use the platform's own keys (Ctrl+Backspace, Option+Backspace,
Cmd+Backspace…). In a read-only editor, Tab and Shift+Tab move the focus on. In the toolbar,
arrow keys move between controls and Tab leaves it.

## Server rendering (Next.js and others)

The editor needs the browser. On the server, `FoliEditor` renders its shell (toolbar and an
empty editable area); the document appears on hydration. Its content is not in the server HTML.

With the Next.js App Router, put the editor in a client component and the stylesheet in the
layout:

```jsx
// app/Editor.jsx
"use client";
import { createDocument, parseDocument } from "@folijs/core";
import { FoliEditor } from "@folijs/react";
import { useState } from "react";

const KEY = "my-document";

/** The saved document in the browser; a new one on the server, which renders no content. */
function load() {
  // `window`, not `localStorage`: recent Node versions have a server-side `localStorage`.
  const saved = typeof window === "undefined" ? null : window.localStorage.getItem(KEY);
  try {
    if (saved) return parseDocument(JSON.parse(saved));
  } catch (error) {
    console.warn("Ignoring the saved document:", error);
  }
  return createDocument();
}

// Browser-only code (localStorage, addEventListener) runs in onChange, never during render.
let latest;
let timer;
function save() {
  if (latest) localStorage.setItem(KEY, JSON.stringify(latest.document));
  latest = undefined;
}

export function Editor() {
  const [initial] = useState(load);
  return (
    <FoliEditor
      initialContent={initial}
      onChange={(change) => {
        latest = change;
        clearTimeout(timer);
        timer = setTimeout(save, 300);
        addEventListener("pagehide", save, { once: true });
      }}
    />
  );
}
```

```jsx
// app/layout.jsx
import "@folijs/react/styles.css";
```

Complete apps: [examples/vite](../examples/vite) (React 18, TypeScript),
[examples/next](../examples/next) (Next.js 16, React 19) and
[examples/extension](../examples/extension) (a custom node, mark, plugin and toolbar items, saved
to `.docx` and read back).

## Printing

`window.print()` prints one sheet per page at the document's page size; the stylesheet hides
the toolbar and page shadows in print. Hide the rest of your page in print yourself
([styling.md](styling.md#print)). The view's `print()` updates the fields first (page numbers,
tables of contents) and then opens the dialog.

## PDF on a server

`@folijs/pdf` prints a document to PDF from the same pages, with a headless Chromium page you
supply (Playwright 1.42+ or Puppeteer), without a browser dependency of its own:

```bash
npm install @folijs/pdf @folijs/core playwright
```

```ts
import { exportPdf } from "@folijs/pdf";
import { chromium } from "playwright";

const browser = await chromium.launch();
const { pdf } = await exportPdf(document, { page: await browser.newPage() });
await browser.close();
```

The machine that prints needs the document's fonts (or `@font-face` rules with `data:` URLs in
`styles`: the page loads nothing from the network; `substituteFontFaces` of `@folijs/view` writes
those of the free ones), and the
pictures' images come through `resources`: see the
[package README](../packages/pdf/README.md).

## Using the view without React

`@folijs/view` renders an editor into any element:

```ts
import { createDocument, createEditor } from "@folijs/core";
import { EditorView } from "@folijs/view";
import "@folijs/react/styles.css"; // optional, see below

const editor = createEditor({ document: createDocument() });
const host = document.querySelector<HTMLElement>("#editor")!;
host.classList.add("foli-content");
host.setAttribute("aria-label", "Document");
const view = new EditorView(host, editor, { placeholder: "Start writing…" });

editor.subscribe((_state, transactions) => {
  if (!transactions.some((tr) => tr.docChanged)) return; // a selection change
  // Debounce this in a real app: getDocument() serializes the whole document.
  localStorage.setItem("doc", JSON.stringify(editor.getDocument()));
});
// later: view.destroy();
```

The view makes `host` a `contenteditable` textbox and renders `.foli-page` sections into it.
It does not name the textbox: set `aria-label` (or `aria-labelledby`) yourself. The default
theme ships in `@folijs/react` (which lists `react` as a peer dependency); without React, copy its
`styles.css` into your project instead. See [api.md](api.md#folijsview). A complete app with
buttons and JSON save and load: [examples/vanilla](../examples/vanilla).

## Next

- [Components](components/overview.md): how to use each React component, with examples
- [API reference](api.md)
- [Keyboard](keyboard.md): every key per platform, and which a plugin can take
- [Styling](styling.md): CSS variables, classes, print; [theming](guides/theming.md): a complete
  theme, dark, forced colors
- [Localisation](guides/localization.md): the components in Spanish, Catalan, French, German,
  Italian or Portuguese (`locale`), a few words changed, a language of your own.
- [Extensions](guides/extensions.md): custom nodes and marks, plugins, commands, keys, toolbar
  items
- [Migrating from 0.x](guides/migrating-from-0x.md)
- [Known limitations](limitations.md): read before shipping
