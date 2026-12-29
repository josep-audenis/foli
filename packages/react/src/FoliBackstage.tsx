import {
  countWords,
  type DocumentPropertiesJSON,
  documentProperties,
  type Editor,
  type EditorState,
  type ExportLoss,
  type ExportOptions,
  type ExportResult,
  exportHtml,
  exportMarkdown,
  exportText,
  named,
  type ResourceJSON,
  setDocumentProperties,
} from "@folijs/core";
import { type KeyboardEvent, type ReactNode, useEffect, useId, useRef, useState } from "react";
import { type SaveResult, saveWith, useEditorOrContext, useEditorState } from "./editor.js";
import { FoliPrintPreview, type PrintPreviewMessages } from "./FoliPrintPreview.js";
import { useLang, useMessages } from "./messages.js";
import type { LengthUnit } from "./units.js";

/** Every string the File tab shows, in English; each is its own key in `messages`. */
export const backstageMessages = [
  "File",
  "Back",
  "New",
  "Open",
  "Info",
  "Save",
  "Save As",
  "Print",
  "Close",
  "Properties",
  "Title",
  "Author",
  "Subject",
  "Keywords",
  "Comments",
  "Category",
  "Created",
  "Last modified",
  "Last modified by",
  "Statistics",
  "Pages",
  "Words",
  "Characters (no spaces)",
  "Characters (with spaces)",
  "Paragraphs",
  "Word Document (*.docx)",
  "PDF (*.pdf)",
  "Web Page (*.html)",
  "Markdown (*.md)",
  "Plain Text (*.txt)",
  "Keeps this document's text and structure.",
  "Leaves out: {list}.",
  "Formatting",
  "Headers and footers",
  "Pictures",
  "The layout of floating objects",
  "Equations' layout",
  "Tracked changes",
  "Field codes",
  "Content controls",
  "Page and column breaks",
  "Bookmarks",
  "Links",
  "Table layout",
  "Hidden text",
  "Content kept as Word wrote it",
  "Custom content",
] as const;

/** Translations of the File tab's strings, by their English text (`backstageMessages`). */
export type BackstageMessages = Partial<
  Readonly<Record<(typeof backstageMessages)[number], string>>
>;

/** What Save As saves as. */
export type SaveFormat = "docx" | "pdf" | "html" | "markdown" | "text";

export interface FoliBackstageProps {
  /** Default: the editor of the nearest `FoliEditorProvider`. */
  editor?: Editor | undefined;
  /** Back to the document (the Back button, Escape, and after each entry that acts). */
  onBack: () => void;
  /** The page shown first (default `"info"`). */
  page?: "info" | "saveAs" | "print" | undefined;
  /** New, Open, Save and Close: each shown when given, called after the File tab closes. */
  onNew?: (() => void) | undefined;
  onOpen?: (() => void) | undefined;
  /**
   * Save: the app writes the document; then the editor is marked saved as it was when Save was
   * picked (`editor.markSaved`, 39.3), unless it answers false or its promise rejects.
   */
  onSave?: (() => SaveResult) | undefined;
  onClose?: (() => void) | undefined;
  /**
   * Save As (shown when given): the format picked, with what Foli made of the document for HTML,
   * Markdown and text (`exportHtml`, `exportMarkdown`, `exportText`); `.docx` and PDF are the
   * app's to make (`exportDocx`, `exportPdf`). Where it goes is the app's.
   */
  onSaveAs?: ((format: SaveFormat, exported?: ExportResult) => void) | undefined;
  /** The formats Save As lists (default all five). */
  formats?: readonly SaveFormat[] | undefined;
  /**
   * The properties are shown, not edited (a read-only or comment-only editor: the document's
   * properties are not a comment).
   */
  readOnly?: boolean | undefined;
  /** How HTML, Markdown and text are made (`ExportOptions`: pictures' URLs, comments…). */
  exportOptions?: ExportOptions | undefined;
  /** Print: as `FoliPrintPreview`'s. */
  onPrint?: (() => void) | undefined;
  resource?: ((key: string, resource: ResourceJSON) => string | null | undefined) | undefined;
  units?: LengthUnit | undefined;
  messages?: (BackstageMessages & PrintPreviewMessages) | undefined;
  className?: string | undefined;
}

type Message = (typeof backstageMessages)[number];

const LOSS_NAMES: Readonly<Record<ExportLoss, Message>> = {
  formatting: "Formatting",
  headersFooters: "Headers and footers",
  pictures: "Pictures",
  drawings: "The layout of floating objects",
  equations: "Equations' layout",
  comments: "Comments",
  trackedChanges: "Tracked changes",
  fields: "Field codes",
  contentControls: "Content controls",
  breaks: "Page and column breaks",
  bookmarks: "Bookmarks",
  links: "Links",
  tableLayout: "Table layout",
  hiddenText: "Hidden text",
  unsupported: "Content kept as Word wrote it",
  custom: "Custom content",
};

const FORMATS: readonly { format: SaveFormat; name: Message }[] = [
  { format: "docx", name: "Word Document (*.docx)" },
  { format: "pdf", name: "PDF (*.pdf)" },
  { format: "html", name: "Web Page (*.html)" },
  { format: "markdown", name: "Markdown (*.md)" },
  { format: "text", name: "Plain Text (*.txt)" },
];

/** The properties the Info page edits, in Word's order. */
const EDITABLE: readonly [keyof DocumentPropertiesJSON, Message][] = [
  ["title", "Title"],
  ["subject", "Subject"],
  ["creator", "Author"],
  ["keywords", "Keywords"],
  ["description", "Comments"],
  ["category", "Category"],
];

const propertiesOf = (state: EditorState) => documentProperties(state);
const countOf = (state: EditorState) => countWords(state);

/**
 * Word's File tab (the backstage): New, Open, Info, Save, Save As, Print and Close beside the
 * page of the one picked. Info edits the document's properties (`docProps/core.xml`: title,
 * author, subject, keywords, comments, category; one undo step each) and shows its statistics;
 * Save As lists the formats and what each leaves out; Print is `FoliPrintPreview`. Foli reads and
 * writes no file: New, Open, Save, Save As and Close call the app's hooks. A modal dialog over the
 * page: the focus goes to its first entry, Escape and Back give it back (`onBack`).
 */
export function FoliBackstage({
  editor: given,
  onBack,
  page: first = "info",
  onNew,
  onOpen,
  onSave,
  onClose,
  onSaveAs,
  formats = FORMATS.map((f) => f.format),
  exportOptions,
  readOnly = false,
  onPrint,
  resource,
  units,
  messages: ownMessages,
  className,
}: FoliBackstageProps) {
  const messages = useMessages(ownMessages);
  const lang = useLang();
  const editor = useEditorOrContext(given, "FoliBackstage");
  const t = (message: Message, values?: Record<string, string | number>) => {
    const text = messages?.[message] ?? message;
    return values
      ? text.replace(/\{(\w+)\}/g, (all, name: string) => String(values[name] ?? all))
      : text;
  };
  const [page, setPage] = useState(first);
  const id = useId();
  const nav = useRef<HTMLElement>(null);
  const dialog = useRef<HTMLDivElement>(null);
  // The focus to its entry when it opens (`page`'s).
  useEffect(() => {
    nav.current?.querySelector<HTMLElement>("[aria-current=page]")?.focus();
  }, []);
  const act = (hook: () => void) => {
    onBack();
    hook();
  };
  const entries: { key: string; label: Message; page?: typeof page; hook?: () => void }[] = [
    ...(onNew ? [{ key: "new", label: "New" as const, hook: onNew }] : []),
    ...(onOpen ? [{ key: "open", label: "Open" as const, hook: onOpen }] : []),
    { key: "info", label: "Info", page: "info" },
    ...(onSave
      ? [{ key: "save", label: "Save" as const, hook: () => void saveWith(editor, onSave) }]
      : []),
    ...(onSaveAs ? [{ key: "saveAs", label: "Save As" as const, page: "saveAs" as const }] : []),
    { key: "print", label: "Print", page: "print" },
    ...(onClose ? [{ key: "close", label: "Close" as const, hook: onClose }] : []),
  ];
  /** Tab stays inside (a modal dialog); Escape goes back. */
  const onKeyDown = (event: KeyboardEvent) => {
    if (event.key === "Escape") {
      event.preventDefault();
      onBack();
      return;
    }
    if (event.key !== "Tab" || !dialog.current) return;
    const focusable = [
      ...dialog.current.querySelectorAll<HTMLElement>(
        "a[href], button, input, textarea, select, [contenteditable=true], [tabindex]",
      ),
    ].filter(
      (e) => e.tabIndex >= 0 && !e.hasAttribute("disabled") && e.getClientRects().length > 0,
    );
    const firstOne = focusable[0];
    const last = focusable[focusable.length - 1];
    const at = focusable.indexOf(document.activeElement as HTMLElement);
    // From the dialog itself (a click on its text) or past an end: round to the other end.
    if (event.shiftKey ? at <= 0 : at < 0 || at === focusable.length - 1) {
      event.preventDefault();
      (event.shiftKey ? last : firstOne)?.focus();
    }
  };
  let content: ReactNode;
  if (page === "print")
    content = (
      <FoliPrintPreview
        editor={editor}
        onPrint={onPrint}
        resource={resource}
        units={units}
        messages={messages}
      />
    );
  else if (page === "saveAs" && onSaveAs)
    content = (
      <SaveAs
        editor={editor}
        formats={formats}
        options={exportOptions}
        t={t}
        onPick={(format, exported) => act(() => onSaveAs(format, exported))}
      />
    );
  else content = <Info editor={editor} t={t} id={id} readOnly={readOnly} />;
  return (
    // biome-ignore lint/a11y/noStaticElementInteractions: the dialog's keys (Escape, Tab kept inside).
    <div
      ref={dialog}
      role="dialog"
      aria-modal="true"
      aria-label={t("File")}
      // A click on its text keeps the focus in it (Tab goes on from there).
      tabIndex={-1}
      lang={lang}
      className={className ? `foli-backstage ${className}` : "foli-backstage"}
      onKeyDown={onKeyDown}
    >
      <nav ref={nav} className="foli-backstage-nav" aria-label={t("File")}>
        <button type="button" className="foli-backstage-back" onClick={onBack}>
          <span aria-hidden="true">← </span>
          {t("Back")}
        </button>
        <ul>
          {entries.map((e) => (
            <li key={e.key}>
              <button
                type="button"
                className={`foli-backstage-entry foli-backstage-${e.key}`}
                aria-current={e.page && e.page === page ? "page" : undefined}
                onClick={() => {
                  if (e.hook) act(e.hook);
                  else if (e.page) setPage(e.page);
                }}
              >
                {t(e.label)}
              </button>
            </li>
          ))}
        </ul>
      </nav>
      <div className="foli-backstage-page">{content}</div>
    </div>
  );
}

type T = (message: Message, values?: Record<string, string | number>) => string;

/** Info: the properties, editable, and the statistics. */
function Info({
  editor,
  t,
  id,
  readOnly,
}: {
  editor: Editor;
  t: T;
  id: string;
  readOnly: boolean;
}) {
  const properties = useEditorState(propertiesOf, { editor });
  const count = useEditorState(countOf, { editor });
  const pages = editor.storyView?.fieldLayout?.pages;
  const lang = useLang();
  const date = (value: string | undefined) =>
    value && !Number.isNaN(Date.parse(value)) ? new Date(value).toLocaleString(lang) : "";
  return (
    <section className="foli-backstage-info" aria-labelledby={`${id}-info`}>
      <h2 id={`${id}-info`}>{t("Info")}</h2>
      <div className="foli-backstage-columns">
        <section aria-labelledby={`${id}-properties`}>
          <h3 id={`${id}-properties`}>{t("Properties")}</h3>
          <div className="foli-backstage-fields">
            {EDITABLE.map(([key, label]) => (
              <Property
                key={key}
                id={`${id}-${key}`}
                label={t(label)}
                value={properties[key] ?? ""}
                multiline={key === "description"}
                readOnly={readOnly}
                onCommit={(value) =>
                  editor.run(
                    named("Properties", setDocumentProperties({ [key]: value }), { repeat: false }),
                  )
                }
              />
            ))}
          </div>
          <dl className="foli-backstage-list">
            {properties.created && (
              <>
                <dt>{t("Created")}</dt>
                <dd>{date(properties.created)}</dd>
              </>
            )}
            {properties.modified && (
              <>
                <dt>{t("Last modified")}</dt>
                <dd>{date(properties.modified)}</dd>
              </>
            )}
            {properties.lastModifiedBy && (
              <>
                <dt>{t("Last modified by")}</dt>
                <dd>{properties.lastModifiedBy}</dd>
              </>
            )}
          </dl>
        </section>
        <section aria-labelledby={`${id}-statistics`}>
          <h3 id={`${id}-statistics`}>{t("Statistics")}</h3>
          <dl className="foli-backstage-list">
            {pages !== undefined && (
              <>
                <dt>{t("Pages")}</dt>
                <dd>{pages.toLocaleString(lang)}</dd>
              </>
            )}
            <dt>{t("Words")}</dt>
            <dd>{count.words.toLocaleString(lang)}</dd>
            <dt>{t("Characters (no spaces)")}</dt>
            <dd>{count.characters.toLocaleString(lang)}</dd>
            <dt>{t("Characters (with spaces)")}</dt>
            <dd>{count.charactersWithSpaces.toLocaleString(lang)}</dd>
            <dt>{t("Paragraphs")}</dt>
            <dd>{count.paragraphs.toLocaleString(lang)}</dd>
          </dl>
        </section>
      </div>
    </section>
  );
}

/**
 * One property's box: the document changes when it is left, or Enter (a line) or Escape pressed;
 * it shows what the document says again after (an undo, a value refused).
 */
function Property({
  id,
  label,
  value,
  multiline,
  readOnly,
  onCommit,
}: {
  id: string;
  label: string;
  value: string;
  multiline: boolean;
  readOnly: boolean;
  onCommit: (value: string) => boolean;
}) {
  const [text, setText] = useState(value);
  const editing = useRef(false);
  // The document's value when it changes (undo, another client), unless the box is being typed in.
  useEffect(() => {
    if (!editing.current) setText(value);
  }, [value]);
  const commit = () => {
    editing.current = false;
    if (text !== value && !onCommit(text)) setText(value);
  };
  return (
    <div className="foli-backstage-field">
      <label htmlFor={id}>{label}</label>
      {multiline ? (
        <textarea
          id={id}
          value={text}
          rows={3}
          readOnly={readOnly}
          onChange={(e) => {
            editing.current = true;
            setText(e.target.value);
          }}
          onBlur={commit}
          onKeyDown={(e) => {
            if (e.key === "Escape") commit();
          }}
        />
      ) : (
        <input
          id={id}
          type="text"
          value={text}
          readOnly={readOnly}
          onChange={(e) => {
            editing.current = true;
            setText(e.target.value);
          }}
          onBlur={commit}
          onKeyDown={(e) => {
            if (e.key === "Enter" || e.key === "Escape") commit();
          }}
        />
      )}
    </div>
  );
}

/** Save As: the formats, each with what it leaves out of this document. */
function SaveAs({
  editor,
  formats,
  options,
  t,
  onPick,
}: {
  editor: Editor;
  formats: readonly SaveFormat[];
  options: ExportOptions | undefined;
  t: T;
  onPick: (format: SaveFormat, exported?: ExportResult) => void;
}) {
  const id = useId();
  const make = (format: SaveFormat): ExportResult | undefined => {
    const document = editor.getDocument();
    if (format === "html") return exportHtml(document, options);
    if (format === "markdown") return exportMarkdown(document, options);
    if (format === "text") return exportText(document, options);
    return undefined;
  };
  // What each loses, when the page shows (a collaborator's later edit is in the file itself:
  // made again when picked).
  const [made] = useState(
    (): Partial<Record<SaveFormat, ExportResult>> =>
      Object.fromEntries(formats.map((f) => [f, make(f)])),
  );
  return (
    <section className="foli-backstage-save-as" aria-labelledby={`${id}-heading`}>
      <h2 id={`${id}-heading`}>{t("Save As")}</h2>
      <ul className="foli-backstage-formats">
        {FORMATS.filter((f) => formats.includes(f.format)).map(({ format, name }) => {
          const exported = made[format];
          const lost = exported?.dropped ?? [];
          return (
            <li key={format}>
              <button
                type="button"
                className={`foli-backstage-format foli-backstage-format-${format}`}
                aria-describedby={exported ? `${id}-${format}` : undefined}
                onClick={() => onPick(format, make(format))}
              >
                {t(name)}
              </button>
              {exported && (
                <p id={`${id}-${format}`} className="foli-backstage-loss">
                  {lost.length
                    ? t("Leaves out: {list}.", {
                        list: lost.map((l) => t(LOSS_NAMES[l])).join(", "),
                      })
                    : t("Keeps this document's text and structure.")}
                </p>
              )}
            </li>
          );
        })}
      </ul>
    </section>
  );
}
