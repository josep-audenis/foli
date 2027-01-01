import {
  commentOnly as commentOnlyPlugin,
  commentsPaneShown,
  type DocumentTarget,
  documentProtection,
  type Editor,
  type EditorDocument,
  type Extension,
  type FoliDocument,
  focusModeOn,
  hint,
  Plugin,
  protectionAllowsInput,
  type ReviewView,
  rulerShown,
  setFocusMode,
  setRulerShown,
  type Transaction,
  viewLayout,
} from "@folijs/core";
import { documentJSON, wordContext } from "@folijs/core/internal";
import {
  forwardRef,
  type ReactNode,
  useContext,
  useEffect,
  useImperativeHandle,
  useMemo,
  useRef,
  useState,
} from "react";
import {
  FoliEditorProvider,
  type SaveResult,
  saveWith,
  useActiveEditor,
  useEditorState,
  useFoliEditor,
  useIsomorphicLayoutEffect,
} from "./editor.js";
import { FoliAccessibility } from "./FoliAccessibility.js";
import { FoliCanvas, type FoliCanvasHandle, type FoliCanvasProps } from "./FoliCanvas.js";
import { FoliChangeOptions } from "./FoliChangeOptions.js";
import { FoliComments, type MentionEvent, type MentionSource } from "./FoliComments.js";
import { FoliContextMenu, type FoliContextMenuProps } from "./FoliContextMenu.js";
import { FoliLayoutOptions } from "./FoliLayoutOptions.js";
import { FoliMiniToolbar, type FoliMiniToolbarProps } from "./FoliMiniToolbar.js";
import { FoliNavigation } from "./FoliNavigation.js";
import { FoliOutline } from "./FoliOutline.js";
import { FoliRestrictEditing, ProtectedNote } from "./FoliRestrictEditing.js";
import { FoliReviewingPane } from "./FoliReviewingPane.js";
import { FoliRuler, type FoliRulerProps } from "./FoliRuler.js";
import { FoliStatusBar, type FoliStatusBarProps } from "./FoliStatusBar.js";
import { FoliStyles } from "./FoliStyles.js";
import { FoliTitleBar, type FoliTitleBarProps } from "./FoliTitleBar.js";
import {
  FoliToolbar,
  type FoliToolbarProps,
  type ToolbarGroups,
  type ToolbarTab,
} from "./FoliToolbar.js";
import { type FoliLocale, LocaleContext, translate } from "./messages.js";
import { LEAVE_FOCUS } from "./ViewTab.js";

/**
 * A change to the document's content, as `FoliEditor` reports it. `document` is a getter:
 * spreading the object or `JSON.stringify(change)` serializes the document (and walks `editor`).
 */
export interface FoliChange {
  readonly editor: Editor;
  /** The transactions of this change (several when plugins append their own). */
  readonly transactions: readonly Transaction[];
  /**
   * The whole document right after this change, serialized on first read (keep reads out of
   * the hot path of typing: a debounced save reads only the last change's). Schema v3.
   */
  readonly document: FoliDocument;
}

export interface FoliEditorProps extends Omit<FoliCanvasProps, "editor"> {
  /**
   * Read once on mount: a document of any version (0.1.0 and 0.2.0 documents are migrated to
   * schema v3). To load another document later: `editor.setDocument()` or a new `key`.
   */
  initialContent?: EditorDocument | undefined;
  /**
   * The editor's plugins: a different list later replaces them in place (`editor.reconfigure`,
   * `useFoliEditor`), keeping the document and undo; joining or leaving a shared session is one.
   */
  plugins?: readonly Plugin[] | undefined;
  /**
   * Read once on mount: custom nodes and marks with their view hooks (`ViewExtension`). A
   * different list later is ignored, with a warning unless `process.env.NODE_ENV` is
   * `"production"` at run time; give `FoliEditor` a new `key` to change them.
   */
  extensions?: readonly Extension[] | undefined;
  /** Read once on mount: who edits (tracked changes are made in this name). */
  author?: string | undefined;
  /** Read once on mount: record edits as tracked changes (the toolbar turns it on and off). */
  trackChanges?: boolean | undefined;
  /**
   * Read once on mount: `"ignore"` lets every edit through in a protected document
   * (`createEditor`'s `protection`). Default: the document's protection is followed.
   */
  protection?: "follow" | "ignore" | undefined;
  /** Read once on mount: how tracked changes show (the toolbar changes it). */
  reviewView?: ReviewView | undefined;
  /**
   * Called after every change to the document's content made through transactions (typing,
   * commands, undo). Not for selection changes, and not for `editor.setDocument()`, whose
   * caller already has the document.
   */
  onChange?: ((change: FoliChange) => void) | undefined;
  /**
   * Ctrl+S (Cmd+S) in the document (39.3): the app saves (writes `editor.getDocument()` where it
   * keeps it), then the editor is marked saved as it was when the key was pressed
   * (`editor.markSaved`), unless it answers false or its promise rejects. Without it, Ctrl+S is
   * the browser's. With it, the status bar (`statusBar`) shows Saved or Unsaved changes.
   */
  onSaveRequest?: ((editor: Editor) => SaveResult) | undefined;
  /**
   * Show `FoliToolbar` above the pages (default true): with `defaultToolbarItems`, with these
   * groups of items (`FoliToolbarProps.items`), or with these tabs (`FoliToolbarProps.tabs`,
   * e.g. `defaultToolbarTabs`).
   */
  toolbar?: boolean | ToolbarGroups | readonly ToolbarTab[] | undefined;
  /**
   * More of `FoliToolbar`'s props for the toolbar shown (`tab`, `onTabChange`, `label`,
   * `className`…). `editor`, `disabled`, `comments`, `upload` and `onClickCommand` stay
   * `FoliEditor`'s; `items` and `tabs` come from `toolbar`.
   */
  toolbarProps?:
    | Omit<
        FoliToolbarProps,
        "editor" | "disabled" | "comments" | "upload" | "onClickCommand" | "items" | "tabs"
      >
    | undefined;
  /**
   * Word's title bar over the toolbar (`FoliTitleBar`, 49.7): quick access, the document's name,
   * whether it is saved (the status bar then does not say it too) and places for the app's own
   * buttons. Its Save is `onSaveRequest` unless it has an `onSave`, its Compare `toolbarProps`'
   * unless it has a `compare`. Default false.
   */
  titleBar?:
    | boolean
    | Omit<
        FoliTitleBarProps,
        | "editor"
        | "disabled"
        | "commentOnly"
        | "comments"
        | "onlyOwnComments"
        | "upload"
        | "onClickCommand"
        | "hidden"
      >
    | undefined;
  /**
   * Show the comments pane (`FoliComments`) beside the pages: `"auto"` (the default) while the
   * document has comments, `true` always, `false` never.
   */
  comments?: boolean | "auto" | undefined;
  /**
   * Word's status bar under the pages (`FoliStatusBar`, 1.11): the page, the word count,
   * tracking and the zoom. With it, the zoom is the editor's own (Ctrl+wheel included) unless
   * `zoom` is given. Default false.
   */
  statusBar?: boolean | Omit<FoliStatusBarProps, "editor" | "zoom" | "onZoomChange"> | undefined;
  /**
   * Word's rulers (`FoliRuler`): the horizontal one above the pages and the vertical one beside
   * them, shown while the View tab's Ruler is on (core's `rulerShown`, `toggleRuler`; off at
   * first, as Word's). `true` (or an object with the rulers' `units` and `messages`) also turns it
   * on when the editor is made; `false` never draws them (an app drawing its own `FoliRuler`).
   */
  ruler?: boolean | Pick<FoliRulerProps, "units" | "messages"> | undefined;
  /**
   * Word's right-click menu on the document (`FoliContextMenu`, 1.11); Shift+right-click keeps
   * the browser's (spelling suggestions). Also the menu key and Shift+F10. Default false.
   */
  contextMenu?: boolean | Pick<FoliContextMenuProps, "items" | "messages"> | undefined;
  /**
   * Word's mini toolbar above a selection made with the pointer (`FoliMiniToolbar`, 1.11).
   * Default false.
   */
  miniToolbar?: boolean | Pick<FoliMiniToolbarProps, "items" | "messages"> | undefined;
  /**
   * Word's Layout Options button beside a selected picture or text box (`FoliLayoutOptions`,
   * 33.4): its wrapping. Default true.
   */
  layoutOptions?: boolean | undefined;
  /**
   * Word's button beside what was just pasted or changed by `autoFormat()` (`FoliChangeOptions`,
   * Phase 52). Default true.
   */
  changeOptions?: boolean | undefined;
  /**
   * The comments pane edits and deletes only `author`'s comments (`FoliComments`). Default:
   * `commentOnly`'s value.
   */
  onlyOwnComments?: boolean | undefined;
  /**
   * Comment-only mode: the user selects, copies, finds and comments (replies, resolves, deletes),
   * but cannot change the text. The canvas is read-only, the toolbar keeps only commenting and
   * review items, and core's `commentOnly({ author })` plugin refuses every other local change
   * (received collab edits still apply): the user changes only their own comments, and resolves
   * any. Not access control: the app's server checks what it receives.
   */
  commentOnly?: boolean | undefined;
  /** People a comment can tag after `@` (`FoliComments`' `mentions`). */
  mentions?: MentionSource | undefined;
  /** A comment saved in the pane newly tags people: tell them (`FoliComments`' `onMention`). */
  onMention?: ((event: MentionEvent) => void) | undefined;
  /**
   * The language of every component it shows, and of the ones inside it (`children`): one of
   * `@folijs/react/locales/<lang>` (`import { es } from "@folijs/react/locales/es"`) or an app's
   * own (39.1). A component's own `messages` (`toolbarProps.messages`…) win over it. A new
   * locale changes every component at once. Default: the `FoliLocaleProvider` around, else
   * English.
   */
  locale?: FoliLocale | undefined;
  /** Rendered between the toolbar and the pages, inside the editor's context. */
  children?: ReactNode | undefined;
}

/** What a `ref` on `FoliEditor` gives: its editor (commands, `setDocument`…) and focus. */
export interface FoliEditorHandle extends FoliCanvasHandle {
  readonly editor: Editor;
  /**
   * Shows a place for a few seconds without moving the caret (core's `hint`): a range, or a
   * bookmark by name. False when no page shows it.
   */
  hint(target: DocumentTarget | { bookmark: string }, options?: { ms?: number }): boolean;
}

/**
 * An editable document on real pages with a toolbar: creates its editor, provides it to
 * `children` and shows it. Uncontrolled: the editor owns the document; React observes it
 * through `onChange`, a parent reaches it through a `ref`.
 */
export const FoliEditor = forwardRef<FoliEditorHandle, FoliEditorProps>(function FoliEditor(
  {
    initialContent,
    plugins,
    extensions,
    author,
    trackChanges,
    protection: givenProtection,
    reviewView,
    onChange,
    toolbar = true,
    toolbarProps,
    titleBar = false,
    comments = "auto",
    onlyOwnComments,
    commentOnly = false,
    mentions,
    onMention,
    onSaveRequest,
    children,
    statusBar = false,
    ruler,
    contextMenu = false,
    miniToolbar = false,
    layoutOptions = true,
    changeOptions = true,
    locale: givenLocale,
    ...canvas
  },
  ref,
) {
  const outerLocale = useContext(LocaleContext);
  const locale = givenLocale ?? outerLocale;
  // One filter per author (read once, as the editor's): the client refuses what a server checking
  // `onlyCommentSteps(doc, steps, { author })` would.
  const [filter] = useState(() => commentOnlyPlugin(author !== undefined ? { author } : {}));
  // A new list only when the mode or the app's plugins change (plugins are applied in place).
  // Ctrl+S asks the app to save (39.3): first of the plugins, as the app's own keys.
  const saveRequest = useRef(onSaveRequest);
  saveRequest.current = onSaveRequest;
  const editorRef = useRef<Editor | null>(null);
  const [savePlugin] = useState(
    () =>
      new Plugin({
        keymap: {
          "Mod-s": () => {
            const save = saveRequest.current;
            const editor = editorRef.current;
            if (!save || !editor) return false;
            void saveWith(editor, save);
            return true;
          },
        },
      }),
  );
  const saving = onSaveRequest !== undefined;
  const allPlugins = useMemo(() => {
    const list = [...(saving ? [savePlugin] : []), ...(plugins ?? [])];
    return commentOnly ? [...list, filter] : saving ? list : plugins;
  }, [commentOnly, plugins, filter, saving, savePlugin]);
  const editor = useFoliEditor({
    initialContent,
    plugins: allPlugins,
    extensions,
    author,
    trackChanges,
    protection: givenProtection,
    reviewView,
  });
  editorRef.current = editor;
  const hasComments = useEditorState(
    (state) => (wordContext(state)?.envelope.comments.length ?? 0) > 0,
    { editor },
  );
  // Review ▸ Show Comments (49.5).
  const commentsShown = useEditorState(commentsPaneShown, { editor });
  const onChangeRef = useRef(onChange);
  const canvasRef = useRef<FoliCanvasHandle>(null);
  const editorLayout = useEditorState(viewLayout, { editor });
  const layout = canvas.layout ?? editorLayout;
  // Word's Focus (37.6): the document alone, until Escape or the button to leave it.
  const focusing = useEditorState(focusModeOn, { editor });
  const bodyRef = useRef<HTMLDivElement>(null);
  // In Focus the document is over the page: the pop-ups (menus, dialogs) go over it (styles.css).
  useEffect(() => {
    if (!focusing) return;
    const root = document.documentElement;
    root.classList.add("foli-focus-mode");
    return () => root.classList.remove("foli-focus-mode");
  }, [focusing]);
  // Into Focus from the ribbon (its button, its KeyTip): the document takes the focus it had.
  useIsomorphicLayoutEffect(() => {
    if (!focusing) return;
    const active = document.activeElement;
    if (!active || active === document.body || !bodyRef.current?.contains(active))
      canvasRef.current?.focus();
  }, [focusing]);
  useEffect(() => {
    if (!focusing) return;
    const leave = (event: globalThis.KeyboardEvent) => {
      if (event.key !== "Escape" || event.defaultPrevented) return;
      // Escape in the document (or nowhere): not one a menu, a pane or the app's own page took.
      const target = event.target as Node | null;
      const own = !target || target === document.body || bodyRef.current?.contains(target);
      if (!own) return;
      event.preventDefault();
      editor.run(setFocusMode(false));
    };
    document.addEventListener("keydown", leave);
    return () => document.removeEventListener("keydown", leave);
  }, [focusing, editor]);

  useImperativeHandle(
    ref,
    () => ({
      editor,
      focus: () => canvasRef.current?.focus(),
      fitZoom: (kind) => canvasRef.current?.fitZoom(kind) ?? 1,
      hint: (target, options) => hint(editor, target, options),
    }),
    [editor],
  );

  useIsomorphicLayoutEffect(() => {
    onChangeRef.current = onChange;
  });

  useIsomorphicLayoutEffect(
    () =>
      editor.subscribe((state, transactions) => {
        const listener = onChangeRef.current;
        if (!listener || !transactions.some((tr) => tr.docChanged)) return;
        // The state is immutable: keeping it makes a later read give this change's document.
        let document: FoliDocument | undefined;
        listener({
          editor,
          transactions,
          get document() {
            const envelope = wordContext(state)?.envelope;
            document ??= envelope
              ? documentJSON(envelope, state.doc)
              : ({ content: state.doc.toJSON() } as FoliDocument);
            return document;
          },
        });
      }),
    [editor],
  );

  // The app's mode and the document's protection: the stricter holds (ADR-0032).
  const appReadOnly = canvas.readOnly === true;
  const protection = useEditorState(documentProtection, { editor })?.kind ?? null;
  const readOnly = appReadOnly || protection === "readOnly";
  const textClosed = readOnly || commentOnly || protection === "comments";
  /** Nothing around a form's fields changes either. */
  const layoutClosed = textClosed || protection === "forms";
  // The rulers: as the View tab's Ruler says, turned on when the editor is made with `ruler`
  // (before the first paint: no shift).
  const rulerOn = ruler !== undefined && ruler !== false;
  // biome-ignore lint/correctness/useExhaustiveDependencies: only for a new editor.
  useIsomorphicLayoutEffect(() => {
    if (rulerOn) editor.run(setRulerShown(true));
  }, [editor]);
  const rulersShown = useEditorState(rulerShown, { editor }) && ruler !== false;
  // (In the outline there are no pages to measure: no rulers, below.)
  // The status bar's zoom, unless the app gives one.
  const [ownZoom, setOwnZoom] = useState(1);
  const zoomed = canvas.zoom === undefined && statusBar !== false;
  const zoom = zoomed ? ownZoom : (canvas.zoom ?? 1);
  const onZoomChange = zoomed ? setOwnZoom : canvas.onZoomChange;
  const rulerProps = {
    units: toolbarProps?.units,
    ...(typeof ruler === "object" ? ruler : {}),
    editor,
    zoom,
    disabled: layoutClosed,
  };
  // The open header's, footer's or note's editor, else the body's: what the menu acts on.
  const activeEditor = useActiveEditor(editor);
  // Where the mini toolbar shows, if it does.
  const [miniAt, setMiniAt] = useState<{ x: number; y: number } | null>(null);
  // Where the right-click menu is open, if it is.
  const [menuAt, setMenuAt] = useState<{ x: number; y: number } | null>(null);
  // Groups are arrays of items or `{ label, items }`; a tab has a `key`.
  const first = typeof toolbar === "object" ? toolbar[0] : undefined;
  const tabbed = first !== undefined && !Array.isArray(first) && "key" in first;
  return (
    <LocaleContext.Provider value={locale}>
      <FoliEditorProvider editor={editor}>
        {titleBar && (
          <FoliTitleBar
            onSave={onSaveRequest}
            compare={toolbarProps?.compare}
            themes={toolbarProps?.themes}
            {...(titleBar === true ? {} : titleBar)}
            editor={editor}
            disabled={appReadOnly}
            commentOnly={commentOnly}
            comments={comments !== false}
            onlyOwnComments={onlyOwnComments}
            upload={canvas.upload}
            hidden={focusing}
            onClickCommand={() => canvasRef.current?.focus()}
          />
        )}
        {toolbar && (
          <FoliToolbar
            // In Focus not shown, but there: its dialogs and the requests it answers go on.
            hidden={focusing}
            {...(onZoomChange
              ? {
                  zoom: {
                    value: zoom,
                    onChange: onZoomChange,
                    fit: (kind: "width" | "page") => canvasRef.current?.fitZoom(kind) ?? zoom,
                  },
                }
              : {})}
            {...toolbarProps}
            editor={editor}
            disabled={appReadOnly}
            commentOnly={commentOnly}
            comments={comments !== false}
            onlyOwnComments={onlyOwnComments}
            upload={canvas.upload}
            // Groups are arrays of items, tabs are objects; an empty array is no items (as in 1.0).
            items={toolbar === true || tabbed ? undefined : (toolbar as ToolbarGroups)}
            tabs={tabbed ? (toolbar as readonly ToolbarTab[]) : undefined}
            onClickCommand={() => canvasRef.current?.focus()}
          />
        )}
        {children}
        {rulersShown && layout !== "outline" && !focusing && (
          <FoliRuler {...rulerProps} className="foli-editor-ruler" />
        )}
        {/* biome-ignore lint/a11y/noStaticElementInteractions: the document's own menu event, from the keyboard too (the menu key, Shift+F10). */}
        <div
          ref={bodyRef}
          className={focusing ? "foli-editor-body foli-editor-focus" : "foli-editor-body"}
          onMouseUp={(event) => {
            if (!miniToolbar || readOnly || event.button !== 0) return;
            const body = event.currentTarget;
            // After the selection the press made has reached the editor (`selectionchange`); from
            // the browser's selection, which a header, footer or note opened by the press has too.
            setTimeout(() => {
              const selection = body.ownerDocument.getSelection();
              const anchor = selection?.anchorNode;
              const element = anchor instanceof Element ? anchor : anchor?.parentElement;
              if (!selection || selection.isCollapsed || !selection.rangeCount) return;
              // A selected picture or text box has its Layout Options instead.
              if ("node" in activeEditor.state.selection) return;
              if (!protectionAllowsInput(activeEditor.state) && protection !== "comments") return;
              if (!element?.closest(".foli-content") || !body.contains(element)) return;
              const rect = selection.getRangeAt(0).getClientRects?.()[0];
              if (rect) setMiniAt({ x: rect.left, y: rect.top });
            });
          }}
          onContextMenu={(event) => {
            const target = event.target as Element;
            // Shift+right-click keeps the browser's menu; Shift+F10 (a key, no button) opens ours.
            const pointer = event.button === 2 && (event.clientX !== 0 || event.clientY !== 0);
            if (!contextMenu || (event.shiftKey && pointer) || !target.closest?.(".foli-content"))
              return;
            event.preventDefault();
            // From the keyboard (the menu key, Shift+F10): at the caret.
            let { clientX: x, clientY: y } = event;
            if (!x && !y) {
              const selection = target.ownerDocument.getSelection();
              const range = selection?.rangeCount ? selection.getRangeAt(0) : null;
              // A caret's box is often empty (an empty paragraph): its first rect, else the
              // focused element's box.
              const rect = range?.getBoundingClientRect?.();
              const box =
                rect && (rect.width || rect.height)
                  ? rect
                  : (range?.getClientRects?.()[0] ?? target.getBoundingClientRect());
              x = box.left;
              y = box.bottom;
            }
            // After the selection a quick press made has reached the editor (`selectionchange`).
            setTimeout(() => setMenuAt({ x, y }));
          }}
        >
          <FoliNavigation editor={editor} readOnly={layoutClosed} units={toolbarProps?.units} />
          {rulersShown && layout !== "outline" && !focusing && (
            <FoliRuler {...rulerProps} orientation="vertical" />
          )}
          {layout === "outline" ? (
            // Word's Outline view (37.5) in place of the pages.
            <FoliOutline editor={editor} readOnly={layoutClosed} />
          ) : (
            <FoliCanvas
              ref={canvasRef}
              editor={editor}
              {...canvas}
              zoom={zoom}
              onZoomChange={onZoomChange}
              // Its protection the view follows itself.
              readOnly={appReadOnly || commentOnly}
            />
          )}
          {/* "auto": mounted while hidden, so a comment made from the toolbar opens for writing. */}
          {focusing && (
            <button
              type="button"
              className="foli-editor-leave-focus"
              onClick={() => {
                editor.run(setFocusMode(false));
                canvasRef.current?.focus();
              }}
            >
              {translate({ ...locale?.messages, ...toolbarProps?.messages }, LEAVE_FOCUS)}
            </button>
          )}
          {!focusing && (
            <FoliStyles
              editor={editor}
              readOnly={layoutClosed}
              dialogs={toolbar !== false}
              messages={toolbarProps?.messages}
              onClickCommand={() => canvasRef.current?.focus()}
            />
          )}
          {!focusing && (
            <FoliRestrictEditing
              editor={editor}
              readOnly={appReadOnly || commentOnly}
              messages={toolbarProps?.messages}
              onClickCommand={() => canvasRef.current?.focus()}
            />
          )}
          {!focusing && (
            <FoliReviewingPane
              editor={editor}
              readOnly={appReadOnly || commentOnly}
              messages={toolbarProps?.messages}
              onClickCommand={() => canvasRef.current?.focus()}
            />
          )}
          {!focusing && (
            <FoliAccessibility
              editor={editor}
              readOnly={appReadOnly || commentOnly}
              messages={toolbarProps?.messages}
              onClickCommand={() => canvasRef.current?.focus()}
            />
          )}
          {comments !== false && !focusing && (
            <FoliComments
              editor={editor}
              readOnly={readOnly || protection === "forms"}
              hidden={(comments === "auto" && !hasComments) || !commentsShown}
              onlyOwnComments={onlyOwnComments ?? commentOnly}
              mentions={mentions}
              onMention={onMention}
            />
          )}
        </div>
        {layoutOptions !== false && (
          <FoliLayoutOptions
            editor={editor}
            units={toolbarProps?.units}
            messages={toolbarProps?.messages}
            disabled={layoutClosed}
            onClickCommand={() => canvasRef.current?.focus()}
          />
        )}
        {changeOptions !== false && layout !== "outline" && (
          <FoliChangeOptions
            editor={editor}
            messages={toolbarProps?.messages}
            disabled={textClosed}
          />
        )}
        {miniAt && (
          <FoliMiniToolbar
            {...(miniToolbar === true || miniToolbar === false ? {} : miniToolbar)}
            units={toolbarProps?.units}
            editor={editor}
            at={miniAt}
            commentOnly={commentOnly}
            onClose={() => setMiniAt(null)}
            onClickCommand={() => canvasRef.current?.focus()}
          />
        )}
        {menuAt && (
          <FoliContextMenu
            {...(contextMenu === true || contextMenu === false ? {} : contextMenu)}
            editor={activeEditor}
            readOnly={appReadOnly}
            commentOnly={commentOnly}
            at={menuAt}
            onClose={() => setMenuAt(null)}
            onFocusDocument={() => canvasRef.current?.focus()}
          />
        )}
        <ProtectedNote editor={editor} messages={toolbarProps?.messages} />
        {statusBar !== false && !focusing && (
          <FoliStatusBar
            saved={saving && !titleBar}
            readOnly={appReadOnly || commentOnly}
            {...(statusBar === true ? {} : statusBar)}
            editor={editor}
            zoom={zoom}
            onZoomChange={onZoomChange}
            fitZoom={(kind) => canvasRef.current?.fitZoom(kind) ?? zoom}
          />
        )}
      </FoliEditorProvider>
    </LocaleContext.Provider>
  );
});
