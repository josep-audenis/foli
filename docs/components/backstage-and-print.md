# Backstage and print preview

Word's File tab opens the backstage: a full-window page with New, Open, Info, Save, Save As,
Print and Close. Foli has the same as `FoliBackstage`, and its Print page as
`FoliPrintPreview`. This page shows how to add the File tab, how your app supplies the file
handling, and how printing and PDF fit in. Every prop is in the reference:
[`FoliBackstage`](../api.md#folibackstage) and
[`FoliPrintPreview`](../api.md#foliprintpreview).

## Foli reads and writes no file

The backstage is a user interface only. Foli never opens a file picker, uploads, downloads or
stores anything. New, Open, Save, Save As and Close call functions you give it, and each entry
shows only when you give its function. Info and Print are always there: they need nothing from
your app.

| Entry   | Shown when | What it does                                                    |
| ------- | ---------- | --------------------------------------------------------------- |
| New     | `onNew`    | Closes the backstage, then calls `onNew()`.                     |
| Open    | `onOpen`   | Closes the backstage, then calls `onOpen()`.                    |
| Info    | always     | The document's properties and statistics (the default page).    |
| Save    | `onSave`   | Closes the backstage, calls `onSave()`, marks the editor saved. |
| Save As | `onSaveAs` | A page listing the formats; a pick calls `onSaveAs(format, …)`. |
| Print   | always     | The print preview, with a Print button.                         |
| Close   | `onClose`  | Closes the backstage, then calls `onClose()`.                   |

## Adding the File tab

The File button lives on the ribbon, so the toolbar needs tabs. Give `FoliEditor` tabs and pass
the backstage's props in `toolbarProps.backstage`. The toolbar draws a File button before the
tabs (KeyTip F), opens the backstage over the page and puts the focus back on File when it
closes.

```tsx
import { createDocument, type Editor } from "@folijs/core";
import { FoliEditor, type FoliEditorHandle, wordRibbonTabs } from "@folijs/react";
import "@folijs/react/styles.css";
import { useRef } from "react";

async function saveToServer(editor: Editor) {
  const response = await fetch("/api/document", {
    method: "PUT",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(editor.getDocument()),
  });
  return response.ok; // false: the document stays unsaved
}

export function App() {
  const ref = useRef<FoliEditorHandle>(null);
  const editor = () => ref.current?.editor;
  return (
    <FoliEditor
      ref={ref}
      toolbar={wordRibbonTabs}
      statusBar
      onSaveRequest={saveToServer}
      toolbarProps={{
        backstage: {
          onNew: () => editor()?.setDocument(createDocument()),
          onSave: async () => {
            const current = editor();
            return current ? saveToServer(current) : false;
          },
        },
      }}
    />
  );
}
```

`onSave` takes no argument: reach the editor through the ref. Here Ctrl+S and File ▸ Save share
one function, so the status bar's Saved state stays right either way.

Without tabs (`toolbar={true}` or groups of items), `backstage` has no effect: there is no
place for the File button. `defaultToolbarTabs` and `wordRibbonTabs` both work.

## Save and the Saved state

`onSave` returns a `SaveResult`: nothing, a boolean, or a promise of either. After it returns,
the editor is marked saved as it was when Save was picked.

- Return `false`, or reject, and nothing is marked: the status bar keeps "Unsaved changes".
- Edits made while the save was in flight still count as unsaved.
- These are the same rules as `FoliEditor`'s `onSaveRequest` (Ctrl+S). See
  [Saved and Unsaved changes](ruler-and-status-bar.md#saved-and-unsaved-changes).

## Open

`onOpen` is yours to implement: show a file picker, read the file, load it into the editor.
For a `.docx`, import it with `@folijs/docx` and keep the package it came from, so Save As
`.docx` can write it back losslessly.

```tsx
import type { Editor } from "@folijs/core";
import { type DocxPackage, importDocx } from "@folijs/docx";

let original: DocxPackage | undefined;

function openDocx(editor: Editor) {
  const input = document.createElement("input");
  input.type = "file";
  input.accept = ".docx";
  input.onchange = async () => {
    const file = input.files?.[0];
    if (!file) return;
    const { document: doc, package: pkg } = await importDocx(
      new Uint8Array(await file.arrayBuffer()),
    );
    original = pkg;
    editor.setDocument(doc);
  };
  input.click();
}
```

Then `backstage={{ onOpen: () => { const e = editor(); if (e) openDocx(e); } }}`.

## Save As and the formats

`onSaveAs(format, exported)` is called when the user picks a format on the Save As page. The
`format` is a `SaveFormat`: `"docx"`, `"pdf"`, `"html"`, `"markdown"` or `"text"`.

- For HTML, Markdown and plain text, Foli has already made the file: `exported` is core's
  `ExportResult`, `{ content, dropped }`. `content` is the text to write.
- For `.docx` and PDF, `exported` is undefined. Your app makes the file: `exportDocx` from
  `@folijs/docx`, `exportPdf` from `@folijs/pdf`.

Where the file goes (a download, your server, cloud storage) is up to you.

```tsx
import type { Editor } from "@folijs/core";
import { exportDocx } from "@folijs/docx";
import type { SaveFormat } from "@folijs/react";

const TYPES = {
  html: ["text/html", "html"],
  markdown: ["text/markdown", "md"],
  text: ["text/plain", "txt"],
} as const;

function download(data: BlobPart, type: string, name: string) {
  const url = URL.createObjectURL(new Blob([data], { type }));
  const link = document.createElement("a");
  link.href = url;
  link.download = name;
  link.click();
  URL.revokeObjectURL(url);
}

async function saveAs(editor: Editor, format: SaveFormat, content?: string) {
  if (format === "docx") {
    const bytes = await exportDocx(editor.getDocument(), original);
    download(
      bytes,
      "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
      "document.docx",
    );
  } else if (format !== "pdf" && content !== undefined) {
    const [type, extension] = TYPES[format];
    download(content, type, `document.${extension}`);
  }
}
```

Wire it in with
`onSaveAs: (format, exported) => { const e = editor(); if (e) void saveAs(e, format, exported?.content); }`.

Things to know:

- `formats` limits the list, in your order. The default lists all five. Drop `"pdf"` if your app
  cannot make one.
- The Save As page tells the user what each HTML, Markdown and text file would lose for this
  document (`dropped`): comments, tracked changes, headers and footers, and so on. `.docx` keeps
  everything.
- `exportOptions` says how the HTML, Markdown and text files are made: pictures' URLs, whether
  comments are listed, tracked changes as accepted or rejected. See
  [HTML, Markdown and text export](../api.md#html-markdown-and-text-export).
- `exportDocx` without the original package makes a new one. A document imported from a
  `.docx` may refer to parts of its package (pictures, for example), and then needs it. See
  [`@folijs/docx`](../api.md#folijsdocx).
- PDF needs a headless Chromium page (see [PDF](#pdf) below). In the browser, send the
  document to a server that runs `exportPdf`, or point the user to Print and "Save as PDF".

## The Info page

Info is the page the backstage opens on (`page` picks another: `"saveAs"` or `"print"`). It
shows:

- The document's properties: Title, Subject, Author, Keywords, Comments and Category. Each is
  saved into the document when its box is left or Enter is pressed, one undo step each. They are
  written to the `.docx` as Word's core properties.
- When the document was made and last saved, and by whom.
- Statistics: pages (from the view), words, characters and paragraphs.

When the toolbar is read-only or comment-only, the properties are shown but not editable.
Print and Save As still work. On a standalone `FoliBackstage`, pass `readOnly` yourself.

## The Print page and `FoliPrintPreview`

The Print page is `FoliPrintPreview`. It shows the pages as they will print, one at a time
(Previous page, Next page, `Page X of Y`), scaled to fit a whole page. Beside them are the Print
button and the page setup they print with: page count, orientation, paper size and margins of
the caret's section, as text. The Layout tab changes them.

The preview draws the pages with the read-only renderer, with tracked changes as the editor
shows them and the fields (page numbers, tables of contents) updated on a copy. The document
itself does not change until the user prints. It redraws after each change to the document.

The Print button calls `onPrint`. By default it runs the editor view's `print()`: it updates
the fields in the document (one undo step), then opens the browser's print dialog. The printer,
the pages, the number of copies and two-sided printing are the browser dialog's, not Foli's.

Backstage props that reach the preview: `onPrint`, `resource` and `units`. If your pictures
need `resource` on the canvas (a `.docx` package's images, for example), pass the same function
to the backstage, or the preview shows empty picture boxes. The toolbar does not pass it for
you. Here `resource` is the function you give the canvas:

```tsx
<FoliEditor
  toolbar={wordRibbonTabs}
  resource={resource}
  toolbarProps={{ units: "cm", backstage: { resource, units: "cm" } }}
/>;
```

### Using the preview on its own

`FoliPrintPreview` works outside the backstage, for example on a print page of your app. It
needs an editor, from its `editor` prop or the nearest `FoliEditorProvider`.

```tsx
import type { EditorDocument } from "@folijs/core";
import { FoliEditorProvider, FoliPrintPreview, useFoliEditor } from "@folijs/react";
import "@folijs/react/styles.css";

export function PrintPage({ document }: { document: EditorDocument }) {
  const editor = useFoliEditor({ initialContent: document });
  return (
    <FoliEditorProvider editor={editor}>
      <FoliPrintPreview units="in" onPrint={() => window.print()} />
    </FoliEditorProvider>
  );
}
```

Without a mounted `FoliCanvas` the editor has no
view, so the default Print falls back to the window's `print()`. That prints your web page, not
the preview: the preview is hidden in print. Give such a page its own `onPrint`, or print from
an editor with a canvas.

The preview is a `section` named by its "Print" heading, with the pages in a focusable region
named "Print preview".

## A standalone backstage

You can open `FoliBackstage` from your own button instead of the ribbon. It is a modal dialog:
render it while open and close it in `onBack`, which is required. Back, Escape and every entry
that acts call `onBack`.

```tsx
import { FoliBackstage, FoliEditor } from "@folijs/react";
import { useState } from "react";

export function App() {
  const [open, setOpen] = useState(false);
  return (
    <FoliEditor>
      <button type="button" onClick={() => setOpen(true)}>
        File
      </button>
      {open && <FoliBackstage onBack={() => setOpen(false)} page="print" />}
    </FoliEditor>
  );
}
```

Things to know:

- It finds the editor from `FoliEditor`'s context, as above, or from its `editor` prop.
- The focus moves to the open page's entry when it opens, and Tab stays inside. Putting the
  focus back on your button when it closes is your job.
- It is hidden in print.
- `messages` takes both `backstageMessages` and `printPreviewMessages` keys, by their English
  text. A `locale` on `FoliEditor` translates them too.
- Styling hooks: `.foli-backstage`, `.foli-backstage-nav`, `.foli-backstage-entry` and
  `.foli-backstage-<entry>` (`-new`, `-open`, `-save`…), and the File button's
  `.foli-ribbon-file`. See [styling.md](../styling.md#elements-and-classes).

## Printing

Printing goes through the browser. The view's `print()` updates the fields, then opens the
print dialog; the stylesheet prints one sheet per page at the document's page size and hides
the toolbar, rulers, status bar and panes. The rest of your web page still prints: hide it
yourself. See [Printing](../getting-started.md#printing) and
[styling.md](../styling.md#print).

## PDF

`@folijs/pdf`'s `exportPdf` makes a PDF from the same pages and the same print rules, so the
PDF matches what the editor prints. It needs a headless Chromium page that you supply
(Playwright 1.42+ or Puppeteer), so it runs on a server, not in the user's browser. See
[PDF on a server](../getting-started.md#pdf-on-a-server) and the
[package README](../../packages/pdf/README.md) for fonts, pictures and options.

A Save As `"pdf"` handler then posts the document to that server and downloads what comes
back:

```ts
async function savePdf(editor: Editor) {
  const response = await fetch("/api/pdf", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(editor.getDocument()),
  });
  if (response.ok) download(await response.blob(), "application/pdf", "document.pdf");
}
```

## See also

- [Ruler, status bar and layout options](ruler-and-status-bar.md): the Saved state and the
  zoom.
- [Toolbar](toolbar.md): tabs, `wordRibbonTabs` and `toolbarProps`.
- [Editor](editor.md): `FoliEditor`, `onSaveRequest` and the ref.
- [Getting started: load and save](../getting-started.md#load-and-save).
