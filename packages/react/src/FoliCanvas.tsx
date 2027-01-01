import {
  type Editor,
  type EditorState,
  type PasteMode,
  pagesSideBySide,
  type ReviewEntry,
  selectedNumbers,
  type ViewLayout,
  viewLayout,
} from "@folijs/core";
import { EditorView, type EditorViewOptions } from "@folijs/view";
import { forwardRef, useImperativeHandle, useMemo, useRef, useState } from "react";
import {
  useActiveEditor,
  useEditorOrContext,
  useEditorState,
  useIsomorphicLayoutEffect,
} from "./editor.js";
import { translate, translator, useMessages } from "./messages.js";
import { reviewText } from "./review-text.js";

/** The canvas's strings, in English (39.1): its default `label`, and what it announces. */
export const canvasMessages = ["Document", "Numbers or bullets of level {level} selected"] as const;

export interface FoliCanvasProps {
  /** Default: the editor of the nearest `FoliEditorProvider`. */
  editor?: Editor | undefined;
  /** The user can read, select and copy, but not change the document. */
  readOnly?: boolean | undefined;
  /** Shown while the document is empty. */
  placeholder?: string | undefined;
  /** Accessible name of the editable area (default "Document"). */
  label?: string | undefined;
  /**
   * Where pasted, dropped and inserted image files go: the URL the app stores the file at (or a
   * `data:` URL, opting in). Without it, pictures are not pasted, dropped or inserted.
   */
  upload?: EditorViewOptions["upload"] | undefined;
  /**
   * What an image pasted HTML names by a web address is shown from (`EditorViewOptions.webImage`);
   * without it such a picture is a box with its alt text: the address is not fetched.
   */
  webImage?: EditorViewOptions["webImage"] | undefined;
  /**
   * How a paste looks (52.4, Word's Set Default Paste): `"source"` as where it was copied,
   * `"styles"` in this document's styles (the default), `"merge"` as the text around it, `"text"`
   * its text alone. The user's "Use as default" changes it: an app keeps `onPasteModeChange`'s to
   * give it here the next time.
   */
  pasteMode?: PasteMode | undefined;
  /** The user chose how pastes look from now on. */
  onPasteModeChange?: ((mode: PasteMode) => void) | undefined;
  /**
   * The URL to show a picture's image from (`packageImages` for a .docx package's images). A new
   * function draws every picture again: keep it the same between renders (`useMemo`,
   * `useCallback`) and give a new one only with new images.
   */
  resource?: EditorViewOptions["resource"] | undefined;
  /** How large the pages are drawn: 1 is 100%, 0.1 to 5 (Word's 10% to 500%). Default 1. */
  zoom?: number | undefined;
  /**
   * Ctrl+wheel (Cmd+wheel on macOS) over the document asks for this zoom, 10% a notch: set
   * `zoom` to it. Without it the wheel stays the browser's.
   */
  onZoomChange?: ((zoom: number) => void) | undefined;
  /**
   * Word's view of the document (37.4): `"print"` its pages, `"web"` one flow at the canvas's
   * width, `"read"` Read Mode (`"outline"` draws the pages: the outline is `FoliOutline`'s, which
   * `FoliEditor` shows in their place). Default: the editor's (`viewLayout`, which
   * `setViewLayout` sets). Another layout is another view on the same editor: the document, undo
   * and the selection go on, and the focus stays in the document if it was there.
   */
  layout?: ViewLayout | undefined;
  className?: string | undefined;
}

/** What a `ref` on `FoliCanvas` gives. */
export interface FoliCanvasHandle {
  /** Focuses the document and shows the editor's selection in it. */
  focus(): void;
  /** The zoom that fits a page's width, or the whole page, in the space the canvas has. */
  fitZoom(kind: "width" | "page"): number;
}

/**
 * The editable document on real pages (size and margins from the document settings). The view
 * owns the DOM inside it; React never renders children there.
 */
export const FoliCanvas = forwardRef<FoliCanvasHandle, FoliCanvasProps>(function FoliCanvas(
  {
    editor: given,
    readOnly = false,
    placeholder = "",
    label: givenLabel,
    className,
    upload = null,
    webImage = null,
    pasteMode,
    onPasteModeChange,
    resource = null,
    zoom = 1,
    onZoomChange,
    layout: givenLayout,
  },
  ref,
) {
  const messages = useMessages<Partial<Readonly<Record<string, string>>>>(undefined);
  const label = givenLabel ?? translate(messages, "Document");
  const editor = useEditorOrContext(given, "FoliCanvas");
  const editorLayout = useEditorState(viewLayout, { editor });
  const layout = givenLayout ?? editorLayout;
  // View ▸ Zoom ▸ Multiple Pages (37.6): the pages side by side.
  const sideBySide = useEditorState(pagesSideBySide, { editor });
  // A list's numbers are not text: a screen reader is told that they are selected (51.5).
  const numbers = useEditorState(selectedNumbers, {
    editor: useActiveEditor(editor),
    isEqual: (a, b) => a?.id === b?.id && a?.level === b?.level,
  });
  const contentRef = useRef<HTMLDivElement>(null);
  const viewRef = useRef<EditorView | null>(null);

  useImperativeHandle(
    ref,
    () => ({
      focus: () => viewRef.current?.focus(),
      fitZoom: (kind) => viewRef.current?.fitZoom(kind) ?? zoom,
    }),
    [zoom],
  );
  const latestZoom = useRef(onZoomChange);
  latestZoom.current = onZoomChange;
  const zoomOption = onZoomChange ? (next: number) => latestZoom.current?.(next) : null;
  const wheel = useRef(zoomOption);
  if (!wheel.current !== !zoomOption) wheel.current = zoomOption;

  // The app's latest upload, called through one function: an inline one, new each render, is
  // not a change of the view's options. (A new `resource` is: it draws the pictures again, as a
  // new package's images need even when the document came first.)
  const latestUpload = useRef(upload);
  latestUpload.current = upload;
  const stableUpload = useRef<NonNullable<FoliCanvasProps["upload"]>>(
    (file) => latestUpload.current?.(file) ?? Promise.reject(new Error("No upload")),
  ).current;
  const uploadOption = upload ? stableUpload : null;
  const latestWebImage = useRef(webImage);
  latestWebImage.current = webImage;
  const stableWebImage = useRef<NonNullable<FoliCanvasProps["webImage"]>>(
    async (url) => latestWebImage.current?.(url) ?? null,
  ).current;
  const webImageOption = webImage ? stableWebImage : null;
  const resourceOption = resource;
  // What the user chose stays over another layout's view, until the app gives another.
  const [paste, setPaste] = useState({ given: pasteMode, mode: pasteMode ?? "styles" });
  if (paste.given !== pasteMode) setPaste({ given: pasteMode, mode: pasteMode ?? paste.mode });
  const latestPaste = useRef(onPasteModeChange);
  latestPaste.current = onPasteModeChange;
  const onPasteMode = useRef((mode: PasteMode) => {
    setPaste((now) => ({ ...now, mode }));
    latestPaste.current?.(mode);
  }).current;

  const balloonText = useMemo(() => {
    const t = translator(messages);
    return (entry: ReviewEntry, state: EditorState) => reviewText(t, state, entry);
  }, [messages]);

  // The options at the moment the view is made: its first render already uses them (no web
  // image fetched before the app's resolver is in place).
  const options = {
    editable: !readOnly,
    placeholder,
    upload: uploadOption,
    webImage: webImageOption,
    resource: resourceOption,
    pasteMode: paste.mode,
    onPasteMode,
    zoom,
    onZoom: wheel.current,
    balloonText,
  };
  const optionsRef = useRef(options);
  optionsRef.current = options;
  /** Whether the view being replaced had the focus. */
  const focused = useRef(false);

  useIsomorphicLayoutEffect(() => {
    const host = contentRef.current;
    if (!host) return;
    const view = new EditorView(host, editor, { ...optionsRef.current, layout });
    viewRef.current = view;
    // Another layout: the document keeps the focus it had (at the editor's selection).
    if (focused.current) view.focus();
    focused.current = false;
    return () => {
      focused.current = host.contains(host.ownerDocument.activeElement);
      view.destroy();
      viewRef.current = null;
    };
  }, [editor, layout]);

  // Runs after the view is created (effects run in order): for a new view, and when the props change.
  // biome-ignore lint/correctness/useExhaustiveDependencies: a new editor means a new view, which needs the options too.
  useIsomorphicLayoutEffect(() => {
    viewRef.current?.setOptions({
      editable: !readOnly,
      placeholder,
      upload: uploadOption,
      webImage: webImageOption,
      resource: resourceOption,
      pasteMode: paste.mode,
      zoom,
      onZoom: wheel.current,
      balloonText,
    });
  }, [
    editor,
    layout,
    readOnly,
    placeholder,
    uploadOption,
    webImageOption,
    resourceOption,
    paste.mode,
    zoom,
    wheel.current,
    balloonText,
  ]);

  return (
    <div
      className={[
        "foli-canvas",
        layout === "print" || layout === "outline" ? "" : `foli-canvas-${layout}`,
        sideBySide && layout !== "web" && layout !== "read" ? "foli-canvas-side-by-side" : "",
        className ?? "",
      ]
        .filter(Boolean)
        .join(" ")}
    >
      {/* biome-ignore lint/a11y/useSemanticElements: EditorView makes this div a contenteditable rich-text box. */}
      <div
        ref={contentRef}
        className="foli-content"
        role="textbox"
        aria-multiline="true"
        aria-label={label}
        tabIndex={0}
      />
      <div role="status" className="foli-canvas-status">
        {/* Put in anew for another list: the same words are read again. */}
        {numbers && (
          <span key={`${numbers.id}/${numbers.level}`}>
            {translate(messages, "Numbers or bullets of level {level} selected", {
              level: numbers.level + 1,
            })}
          </span>
        )}
      </div>
    </div>
  );
});
