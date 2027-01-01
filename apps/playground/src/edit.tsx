/**
 * The Word editing page (`/edit.html`, dev server only, 8.7a): a schema v3 document, imported
 * from a .docx or the sample below, edited in `EditorView` with `FoliToolbar` (8.7b) and saved
 * back as a .docx. The editing tests on schema v3 drive it (`e2e/word-editing.spec.ts`,
 * `e2e/word-format.spec.ts`). `?keys=override`: a user plugin binds every key the view handles
 * itself and may give up (`docs/keyboard.md`), recording each it gets (`e2e/keymaps.spec.ts`).
 */
import {
  applyStyleSet,
  autoFormat,
  commentOnly,
  createEditor,
  type Editor,
  type ExportResult,
  type FoliDocument,
  insertControl,
  insertEquation,
  insertPicture,
  insertShape,
  insertTable,
  type NamedTheme,
  Plugin,
  parseDocument,
  rulerShown,
  setRulerShown,
  setSectionSetup,
  setTableStyle,
  setTextColor,
  setViewLayout,
  viewLayout,
  withDocumentLook,
  wordKeymap,
} from "@folijs/core";
import {
  type DocxPackage,
  exportDocx,
  type PackageImages,
  packageImages,
  packageTheme,
} from "@folijs/docx";
import {
  developerTab,
  FoliAccessibility,
  FoliChangeOptions,
  FoliComments,
  FoliContextMenu,
  FoliLayoutOptions,
  type FoliLocale,
  FoliLocaleProvider,
  FoliMiniToolbar,
  FoliNavigation,
  FoliOutline,
  FoliPrintPreview,
  FoliRestrictEditing,
  FoliReviewingPane,
  FoliRuler,
  type FoliRulerProps,
  FoliStatusBar,
  FoliStyles,
  FoliTitleBar,
  FoliToolbar,
  type SaveFormat,
  useEditorState,
  wordRibbonTabs,
} from "@folijs/react";

/** Word's tabs, the Developer one before Help. */
const RIBBON = wordRibbonTabs.flatMap((tab) => (tab.key === "help" ? [developerTab, tab] : [tab]));

/** People a comment can tag after @ (an app gives its own directory). */
const PEOPLE = [
  { name: "Ana García", email: "ana@example.com" },
  { name: "Ben Okafor", email: "ben@example.com" },
  { name: "Chloé Martin", email: "chloe@example.com" },
];

import "@folijs/react/styles.css";
import { EditorView } from "@folijs/view";
import type { ReactNode } from "react";
import { flushSync } from "react-dom";
import { createRoot as createReactRoot } from "react-dom/client";
import { keepDocument, keptDocument, openDocx } from "./keep.js";

/** `?locale=de`: every component in one of the shipped languages (39.1). */
const LOCALES: Record<string, () => Promise<{ default: FoliLocale }>> = {
  es: () => import("@folijs/react/locales/es"),
  ca: () => import("@folijs/react/locales/ca"),
  fr: () => import("@folijs/react/locales/fr"),
  de: () => import("@folijs/react/locales/de"),
  it: () => import("@folijs/react/locales/it"),
  pt: () => import("@folijs/react/locales/pt"),
};
const localeName = new URLSearchParams(location.search).get("locale") ?? "";
const locale = Object.hasOwn(LOCALES, localeName)
  ? (await (LOCALES[localeName] as () => Promise<{ default: FoliLocale }>)()).default
  : undefined;
/** A React root whose components speak `?locale`'s language. */
const createRoot = (element: HTMLElement) => {
  const root = createReactRoot(element);
  return {
    render: (node: ReactNode) =>
      root.render(<FoliLocaleProvider locale={locale}>{node}</FoliLocaleProvider>),
  };
};

/** A short A4 document with Word's Normal and Heading 1 styles. */
export const SAMPLE: FoliDocument = {
  schemaVersion: 5,
  section: {
    pageSize: { width: 11906, height: 16838 },
    margins: { top: 1440, right: 1440, bottom: 1440, left: 1440 },
  },
  defaults: {
    paragraph: { spacing: { after: 160, line: 259, lineRule: "auto" } },
    run: [
      { type: "font", attrs: { ascii: "Calibri", hAnsi: "Calibri" } },
      { type: "fontSize", attrs: { value: 22 } },
    ],
  },
  styles: [
    { id: "Normal", type: "paragraph", name: "Normal", isDefault: true },
    {
      id: "Heading1",
      type: "paragraph",
      name: "heading 1",
      basedOn: "Normal",
      next: "Normal",
      paragraph: { keepNext: true, spacing: { before: 240, after: 0 }, outlineLevel: 0 },
      run: [
        { type: "bold" },
        { type: "fontSize", attrs: { value: 32 } },
        { type: "color", attrs: { value: "2F5496" } },
      ],
    },
  ],
  numbering: { abstracts: [], instances: [] },
  comments: [],
  content: {
    type: "doc",
    content: [
      {
        type: "paragraph",
        attrs: { style: "Heading1" },
        content: [{ type: "text", text: "Editing a Word document" }],
      },
      {
        type: "paragraph",
        content: [
          { type: "text", text: "Open a .docx above, or edit this one. " },
          { type: "text", text: "Bold", marks: [{ type: "bold" }] },
          { type: "text", text: " and " },
          { type: "text", text: "italic", marks: [{ type: "italic" }] },
          { type: "text", text: " work as in Word; Save writes the .docx back." },
        ],
      },
    ],
  },
};

const host = document.getElementById("editor") as HTMLElement;
/** Pasted and dropped images: kept in the document as data: URLs (the playground has no server). */
const upload = (file: File) =>
  new Promise<string>((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(String(reader.result));
    reader.onerror = () => reject(reader.error);
    reader.readAsDataURL(file);
  });
/** The keys `?keys=override` took, in order. */
const overridden: string[] = [];
const OVERRIDABLE = [
  ...["Mod-Home", "Mod-End", "Mod-Shift-Home", "Mod-Shift-End", "F9", "Alt-F9", "Alt-ArrowDown"],
  ...["Mod-Alt-f", "Mod-Alt-d", "Alt-Shift-n", "Mod-f", "Mod-h", "Mod-g", "F3", "Shift-F3"],
  "Mod-Shift-F5",
];
// `?comment-only`: comment-only mode (26.x) put together by hand, as `FoliEditor`'s `commentOnly` does.
const commenting = new URLSearchParams(location.search).has("comment-only");
const plugins = [
  ...(commenting ? [commentOnly({ author: "Foli user" })] : []),
  // `?autoformat`: Word's AutoFormat As You Type (38.5), opt-in as in an app.
  ...(new URLSearchParams(location.search).has("autoformat") ? [autoFormat()] : []),
  // `?keys=word`: Word's keys where a browser has others (`wordKeymap`), opt-in too.
  ...(new URLSearchParams(location.search).get("keys") === "word" ? [wordKeymap()] : []),
  ...(new URLSearchParams(location.search).get("keys") === "override"
    ? [
        new Plugin({
          keymap: Object.fromEntries(
            OVERRIDABLE.map((key) => [key, () => overridden.push(key) > 0] as const),
          ),
        }),
      ]
    : []),
];
let editor: Editor = createEditor({ document: SAMPLE, author: "Foli user", plugins });
if (new URLSearchParams(location.search).has("ruler")) editor.run(setRulerShown(true));
// The zoom (29.6): Ctrl+wheel and the status bar's controls (29.7) set it.
let zoom = 1;
const onZoom = (next: number) => {
  zoom = next;
  view.setOptions({ zoom });
  showStatus();
};
/** The package the document came from: export writes what Foli does not edit back from it. */
let original: DocxPackage | undefined;
/** Object URLs for its pictures' images. */
let images: PackageImages | undefined;
/** The view of the current editor, in the layout it asks for (37.4: Web Layout, Read Mode). */
const makeView = () =>
  new EditorView(host, editor, {
    upload,
    editable: !commenting,
    onZoom,
    layout: viewLayout(editor.state),
    zoom,
    ...(images ? { resource: images.url } : {}),
  });
let view = makeView();
/** Word's Outline view (37.5): `FoliOutline` in place of the pages. */
const outlinePane = createRoot(document.getElementById("outline") as HTMLElement);
const showOutline = () => {
  const on = viewLayout(editor.state) === "outline";
  host.style.display = on ? "none" : "";
  outlinePane.render(on ? <FoliOutline editor={editor} readOnly={commenting} /> : null);
};
/** Another layout asked for (`setViewLayout`): another view, the focus kept where it was. */
let outlineShown = false;
const followLayout = () => {
  // Destroying a view with a story open tells the editor's listeners (this one too): not again.
  let switching = false;
  return editor.subscribe((state) => {
    // The outline is shown beside a view of the pages, hidden.
    const wanted = viewLayout(state) === "outline" ? "print" : viewLayout(state);
    if (outlineShown !== (viewLayout(state) === "outline")) {
      outlineShown = !outlineShown;
      showOutline();
    }
    if (switching || wanted === view.layout) return;
    switching = true;
    try {
      const focused = host.contains(document.activeElement);
      view.destroy();
      view = makeView();
      if (focused) view.focus();
    } finally {
      switching = false;
    }
    showStatus();
  });
};
let unfollow = followLayout();
const toolbar = createRoot(document.getElementById("toolbar") as HTMLElement);
const commentsPane = createRoot(document.getElementById("comments") as HTMLElement);
const navigation = createRoot(document.getElementById("navigation") as HTMLElement);
const status = createRoot(document.getElementById("status") as HTMLElement);
/** Word's rulers while the View tab's Ruler is on (31.6); `?ruler` turns it on. */
function Ruler(props: FoliRulerProps & { editor: Editor }) {
  return useEditorState(rulerShown, { editor: props.editor }) ? <FoliRuler {...props} /> : null;
}
const showsRuler = new URLSearchParams(location.search).has("ruler");
const ruler = createRoot(document.getElementById("ruler") as HTMLElement);
const verticalRuler = createRoot(document.getElementById("vruler") as HTMLElement);
// A page wider than the window (a large zoom) scrolls under the ruler, which stays in view.
if (showsRuler) (document.getElementById("body") as HTMLElement).style.overflowX = "auto";
// Word's mini toolbar (29.9) above a selection made with the pointer.
const mini = createRoot(document.getElementById("mini") as HTMLElement);
host.addEventListener("mouseup", (event) => {
  if (event.button !== 0) return;
  setTimeout(() => {
    const rect = getSelection()?.rangeCount
      ? getSelection()?.getRangeAt(0).getClientRects()[0]
      : null;
    // Text selected: a selected picture or text box has its Layout Options instead.
    if (editor.state.selection.empty || "node" in editor.state.selection || !rect) return;
    mini.render(
      <FoliMiniToolbar
        key={event.timeStamp}
        editor={editor}
        at={{ x: rect.left, y: rect.top }}
        onClose={() => mini.render(null)}
        onClickCommand={() => view.focus()}
      />,
    );
  });
});
// Word's right-click menu (29.8); Shift+right-click keeps the browser's.
const menu = createRoot(document.getElementById("menu") as HTMLElement);
host.addEventListener("contextmenu", (event) => {
  if (event.shiftKey) return;
  event.preventDefault();
  // After the selection a quick press made has reached the editor (`selectionchange`).
  setTimeout(() =>
    menu.render(
      <FoliContextMenu
        key={event.timeStamp}
        editor={editor}
        at={{ x: event.clientX, y: event.clientY }}
        onClose={() => menu.render(null)}
        onFocusDocument={() => view.focus()}
      />,
    ),
  );
});
const showStatus = () => {
  status.render(
    <FoliStatusBar
      editor={editor}
      zoom={zoom}
      onZoomChange={onZoom}
      fitZoom={(kind) => view.fitZoom(kind)}
    />,
  );
  ruler.render(<Ruler editor={editor} zoom={zoom} disabled={commenting} />);
  verticalRuler.render(
    <Ruler editor={editor} zoom={zoom} disabled={commenting} orientation="vertical" />,
  );
};
/** What a download saves: a file of `type` named `name`. */
function download(name: string, type: string, data: BlobPart): void {
  const url = URL.createObjectURL(new Blob([data], { type }));
  const a = document.createElement("a");
  a.href = url;
  a.download = name;
  a.click();
  // Revoked once the download has started (at once, Firefox and Safari may cancel it).
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

/** Design ▸ Set as Default (55.4): Foli gives the look, this app keeps it for new documents. */
const LOOK_KEY = "foli-playground-look";
function newDocument(): FoliDocument {
  try {
    const kept = localStorage.getItem(LOOK_KEY);
    return kept ? parseDocument(withDocumentLook(SAMPLE, JSON.parse(kept))) : SAMPLE;
  } catch {
    // Anyone can change what is stored: a look that cannot be used is as none.
    return SAMPLE;
  }
}
/** The opened file's own theme: on offer in the menus once the document has another. */
let fileThemes: readonly NamedTheme[] = [];

/** Word's File tab (37.3): the playground's own New, Open, Save and Save As. */
const backstageProps = () => ({
  onNew: () => load(newDocument()),
  onOpen: () => (document.getElementById("file") as HTMLInputElement).click(),
  onSave: () => (document.getElementById("save") as HTMLButtonElement).click(),
  // No PDF here: `exportPdf` needs a headless browser (an app's server).
  formats: ["docx", "html", "markdown", "text"] as const,
  resource: (key: string) => images?.url(key),
  onSaveAs: (format: SaveFormat, exported?: ExportResult) => {
    if (format === "docx") (document.getElementById("save") as HTMLButtonElement).click();
    else if (exported) {
      const [extension, type] =
        format === "html"
          ? ["html", "text/html"]
          : format === "markdown"
            ? ["md", "text/markdown"]
            : ["txt", "text/plain"];
      download(`document.${extension}`, `${type};charset=utf-8`, exported.content);
    }
    window.foliEdit.lastSaveAs = { format, content: exported?.content ?? "" };
  },
});

/**
 * The formatting toolbar for the current editor (a click puts the focus back in the document)
 * and the comments pane.
 */
// Word's ribbon (25.x); `?toolbar`: the one-row toolbar most e2e specs drive.
const ribbon = !new URLSearchParams(location.search).has("toolbar");
const titled = new URLSearchParams(location.search).has("title");
const showToolbar = () => {
  toolbar.render(
    <>
      {/* Word's title bar with the search for a command (52.1): `?title`. */}
      {titled && (
        <FoliTitleBar
          editor={editor}
          name="Playground"
          comments
          commentOnly={commenting}
          onClickCommand={() => view.focus()}
        />
      )}
      <FoliToolbar
        editor={editor}
        comments
        commentOnly={commenting}
        upload={upload}
        themes={fileThemes}
        onSetAsDefault={(look) => localStorage.setItem(LOOK_KEY, JSON.stringify(look))}
        onClickCommand={() => view.focus()}
        {...(ribbon
          ? { tabs: RIBBON, overflow: "menu" as const, backstage: backstageProps() }
          : {})}
      />
      {/* Word's Layout Options beside a selected picture or text box (33.4). */}
      <FoliLayoutOptions editor={editor} disabled={commenting} />
      {/* Its Paste Options and AutoCorrect Options, beside what was just changed (Phase 52). */}
      <FoliChangeOptions editor={editor} disabled={commenting} />
    </>,
  );
  commentsPane.render(
    <>
      <FoliStyles editor={editor} readOnly={commenting} onClickCommand={() => view.focus()} />
      {/* Word's Restrict Editing and Reviewing Pane (Phase 56). */}
      <FoliRestrictEditing editor={editor} readOnly={commenting} />
      <FoliReviewingPane editor={editor} readOnly={commenting} />
      <FoliAccessibility editor={editor} readOnly={commenting} />
      <FoliComments
        editor={editor}
        onlyOwnComments={commenting}
        mentions={PEOPLE}
        // An app would email them from its server; the playground logs who was tagged.
        onMention={({ comment, people }) =>
          console.info(`Comment ${comment.id} tags`, people.map((p) => p.email).join(", "))
        }
      />
    </>,
  );
  navigation.render(<FoliNavigation editor={editor} readOnly={commenting} />);
  showStatus();
};
showToolbar();

/** Shows a v3 document in a new editor (and view), with a fresh history. */
function load(document: FoliDocument, from?: DocxPackage, trackChanges = false): void {
  view.destroy();
  images?.revoke();
  images = from ? packageImages(from) : undefined;
  editor = createEditor({
    document: parseDocument(document),
    author: "Foli user",
    trackChanges,
    plugins,
  });
  if (showsRuler) editor.run(setRulerShown(true));
  view = makeView();
  unfollow();
  unfollow = followLayout();
  outlineShown = false;
  original = from;
  const own = from && packageTheme(from);
  fileThemes = own ? [own] : [];
  // At once: React would draw them in a later task, and until then a pick in the toolbar shown
  // would go to the editor of the document before.
  flushSync(() => {
    showOutline();
    showToolbar();
  });
  imagesNotice.textContent = "";
  followKept();
}

/** What was not kept with the document (its images over the budget). */
const imagesNotice = document.getElementById("images") as HTMLOutputElement;

/** Opens a .docx, its images in the document (46.4): a reload (`?keep`) still shows them. */
async function open(bytes: Uint8Array): Promise<void> {
  const opened = await openDocx(bytes);
  load(opened.document, opened.package, opened.trackRevisions);
  imagesNotice.textContent = opened.notice;
}

// `?keep`: the document stays in this browser, as an app saves it, and a reload opens it again.
const keeping = new URLSearchParams(location.search).has("keep");
let keepSoon: ReturnType<typeof setTimeout> | undefined;
function followKept(): void {
  if (!keeping) return;
  const save = () => {
    clearTimeout(keepSoon);
    delete document.body.dataset.kept;
    const timer = setTimeout(async () => {
      await keepDocument(editor.getDocument());
      // Said on the page (the e2e tests wait for it), unless something changed meanwhile.
      if (keepSoon === timer) document.body.dataset.kept = "true";
    }, 300);
    keepSoon = timer;
  };
  save();
  let { doc } = editor.state;
  editor.subscribe((state) => {
    if (state.doc !== doc) save();
    doc = state.doc;
  });
}
if (keeping) keptDocument().then((kept) => (kept ? load(kept) : followKept()));

(document.getElementById("file") as HTMLInputElement).addEventListener("change", async (e) => {
  const file = (e.target as HTMLInputElement).files?.[0];
  if (!file) return;
  try {
    await open(new Uint8Array(await file.arrayBuffer()));
  } catch (error) {
    alert(`Could not open ${file.name}: ${(error as Error).message}`);
  }
});

(document.getElementById("save") as HTMLButtonElement).addEventListener("click", async () => {
  const bytes = await exportDocx(editor.getDocument(), original, {
    trackRevisions: editor.trackingChanges,
  });
  const url = URL.createObjectURL(
    new Blob([bytes], {
      type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    }),
  );
  const a = document.createElement("a");
  a.href = url;
  a.download = "document.docx";
  a.click();
  // Revoked once the download has started (at once, Firefox and Safari may cancel it).
  setTimeout(() => URL.revokeObjectURL(url), 1000);
});

// Word's Print pane (37.2) over the page; Escape or Close gives the focus back to its button.
const previewButton = document.getElementById("preview") as HTMLButtonElement;
const printPane = createRoot(document.getElementById("print") as HTMLElement);
const closePreview = () => {
  printPane.render(null);
  previewButton.setAttribute("aria-expanded", "false");
  previewButton.focus();
};
previewButton.addEventListener("click", () => {
  previewButton.setAttribute("aria-expanded", "true");
  printPane.render(
    // biome-ignore lint/a11y/noStaticElementInteractions: Escape anywhere in the pane closes it.
    <div
      style={{ display: "contents" }}
      onKeyDown={(event) => {
        if (event.key === "Escape") closePreview();
      }}
    >
      <button type="button" onClick={closePreview} style={{ alignSelf: "flex-start" }}>
        Close
      </button>
      <FoliPrintPreview editor={editor} {...(images ? { resource: images.url } : {})} />
    </div>,
  );
  // As Word's Print pane: the focus on Print.
  requestAnimationFrame(() => document.querySelector<HTMLElement>(".foli-print-button")?.focus());
});

declare global {
  interface Window {
    /** For the e2e tests: the editor, and loading a document into it. */
    foliEdit: {
      readonly editor: Editor;
      /** The view, for tests that map DOM points (`posFromDOM`). */
      readonly view: EditorView;
      /** `trackChanges`: tracking on, as a `.docx` with `w:trackRevisions` opens. */
      load(document: FoliDocument, trackChanges?: boolean): void;
      /** Opens a .docx (base64), as the file input does. */
      loadDocx(base64: string): Promise<void>;
      /** The document as Save writes it (base64), over the opened file's package. */
      saveDocx(): Promise<string>;
      sample: FoliDocument;
      /** Whether the editor's document passes validation (throws the error if not). */
      validate(): true;
      /** Commands the tests run on a story's editor. */
      commands: {
        applyStyleSet: typeof applyStyleSet;
        insertPicture: typeof insertPicture;
        insertShape: typeof insertShape;
        setTableStyle: typeof setTableStyle;
        setTextColor: typeof setTextColor;
        insertTable: typeof insertTable;
        insertControl: typeof insertControl;
        insertEquation: typeof insertEquation;
        setSectionSetup: typeof setSectionSetup;
        setViewLayout: typeof setViewLayout;
      };
      /** The keys the `?keys=override` plugin took. */
      overridden: string[];
      /** Sets the zoom as the status bar does (the view, the status bar and the ruler). */
      zoom(zoom: number): void;
      /** What the File tab's Save As gave last (37.3). */
      lastSaveAs?: { format: string; content: string };
    };
  }
}

window.foliEdit = {
  get editor() {
    return editor;
  },
  get view() {
    return view;
  },
  load: (document, trackChanges) => load(document, undefined, trackChanges),
  loadDocx: async (base64) => {
    await open(Uint8Array.from(atob(base64), (c) => c.charCodeAt(0)));
  },
  saveDocx: async () => {
    const bytes = await exportDocx(editor.getDocument(), original);
    let text = "";
    for (const byte of bytes) text += String.fromCharCode(byte);
    return btoa(text);
  },
  sample: SAMPLE,
  validate: () => {
    parseDocument(editor.getDocument());
    return true;
  },
  commands: {
    applyStyleSet,
    insertPicture,
    insertShape,
    setTableStyle,
    setTextColor,
    insertTable,
    insertControl,
    insertEquation,
    setSectionSetup,
    setViewLayout,
  },
  overridden,
  zoom: (next) => onZoom(next),
};
