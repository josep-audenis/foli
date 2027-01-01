import {
  type CombineOptions,
  type CompareSettings,
  combineDocumentsAsync,
  compareDocumentsAsync,
  documentProtection,
  type Editor,
  type EditorDocument,
  type FoliDocument,
  named,
  selectedPicture,
  setPictureAlt,
  trackState,
} from "@folijs/core";
import { wordContext } from "@folijs/core/internal";
import {
  createContext,
  type FormEvent,
  useContext,
  useEffect,
  useId,
  useRef,
  useState,
} from "react";
import { WordCount } from "./FoliStatusBar.js";
import type { ToolbarDialogProps } from "./FoliToolbar.js";
import { type ToolbarMessage, useT } from "./messages.js";

/**
 * Word's Review ▸ Compare (49.5): the app gives the other document and shows the result, the
 * toolbar asks which of the two is the original and whose the changes are, and compares them
 * (`compareDocuments`).
 */
export interface ToolbarCompare {
  /** Asks the user for the other document (a file, a version): null when they chose none. */
  readonly open: () => Promise<{
    readonly name: string;
    readonly document: EditorDocument;
  } | null>;
  /**
   * The document open now as it is to be compared: with its images in it (`embedImages`), so the
   * result can show the pictures of both. Default: as it is.
   */
  readonly current?: ((document: FoliDocument) => FoliDocument | Promise<FoliDocument>) | undefined;
  /**
   * Shows what came out: the revised document, what changed since the original as tracked
   * changes. `revised` says which of the two that is: its .docx package has the pictures that are
   * not in the documents themselves (one only the original's package has is a gray box). Combined
   * (`how.combined`), it is the one that the other's changes were added to. The document open now
   * is not touched: put it away (saved, or as a version) first.
   */
  readonly show: (
    compared: FoliDocument,
    revised: "current" | "other",
    how: {
      /** Both documents' tracked changes in one (Word's Combine), rather than what differs. */
      readonly combined: boolean;
      /** The user asked for the result in place of the document open now (`replaces`). */
      readonly replace: boolean;
    },
  ) => void | Promise<void>;
  /**
   * The app can put the result in place of the document open now, which it keeps somewhere first
   * (as a version): the dialogs then ask where to show it. Default: `show` decides.
   */
  readonly replaces?: boolean | undefined;
}

/** @internal What the built-in items' dialogs need of the toolbar beyond `ToolbarDialogProps`. */
export const ToolbarContext = createContext<{
  body: Editor | null;
  compare: ToolbarCompare | null;
}>({ body: null, compare: null });

/** @internal Review ▸ Word Count: the status bar's dialog, of the whole document (or what is selected). */
export function WordCountDialog({ editor, close }: ToolbarDialogProps) {
  const t = useT();
  const { body } = useContext(ToolbarContext);
  const own = !editor.state.selection.empty;
  return (
    <WordCount
      editor={own ? editor : (body ?? editor)}
      t={(message) => t(message as ToolbarMessage)}
      onClose={() => close()}
    />
  );
}

/** @internal Picture Format ▸ Alt Text: the selected picture's description, or that it is decorative. */
export function AltTextDialog({ editor, close }: ToolbarDialogProps) {
  const t = useT();
  const id = useId();
  const picture = selectedPicture(editor.state);
  const [pos] = useState(picture?.pos ?? null);
  const [alt, setAlt] = useState(String(picture?.node.attrs.alt ?? ""));
  const [decorative, setDecorative] = useState(picture?.node.attrs.decorative === true);
  const [missing, setMissing] = useState(false);
  const field = useRef<HTMLTextAreaElement>(null);
  // For the picture it opened on: with another selected, or none, it goes.
  const gone = pos === null || picture?.pos !== pos;
  // biome-ignore lint/correctness/useExhaustiveDependencies: `close` is another one every render.
  useEffect(() => {
    if (gone) close();
  }, [gone]);
  const apply = (event: FormEvent) => {
    event.preventDefault();
    if (!alt.trim() && !decorative) {
      setMissing(true);
      field.current?.focus();
      return;
    }
    // The same as before changes nothing.
    if (pos !== null)
      editor.run(named("Alt text", setPictureAlt(pos, alt, decorative), { repeat: false }));
    close(true);
  };
  return (
    <form onSubmit={apply} noValidate className="foli-alt-text">
      <label htmlFor={`${id}-alt`}>{t("Alt text")}</label>
      <textarea
        ref={field}
        id={`${id}-alt`}
        rows={3}
        value={alt}
        disabled={decorative}
        aria-invalid={missing || undefined}
        aria-describedby={missing ? `${id}-error` : undefined}
        onChange={(event) => {
          setAlt(event.target.value);
          setMissing(false);
        }}
      />
      <label className="foli-setup-check">
        <input
          type="checkbox"
          checked={decorative}
          onChange={(event) => {
            setDecorative(event.target.checked);
            setMissing(false);
          }}
        />{" "}
        {t("Decorative")}
      </label>
      {missing && (
        <p id={`${id}-error`} className="foli-link-error" role="alert">
          {t("Describe the picture, or mark it as decorative.")}
        </p>
      )}
      <button type="submit">{t("OK")}</button>
      <button type="button" onClick={() => close()}>
        {t("Cancel")}
      </button>
    </form>
  );
}

/** What a document is made of: the caret moving changes none of it. */
const partsOf = ({ state }: Editor) => [state.doc, wordContext(state)?.envelope];

/** What the dialogs can leave out, as Word lists it. */
const SETTINGS = [
  ["comments", "Comments"],
  ["formatting", "Formatting"],
  ["case", "Case changes"],
  ["whiteSpace", "White space"],
  ["tables", "Tables"],
  ["headers", "Headers and footers"],
  ["notes", "Footnotes and endnotes"],
  ["textBoxes", "Text boxes"],
  ["fields", "Fields"],
] as const satisfies readonly (readonly [keyof CompareSettings, string])[];

/**
 * @internal Review ▸ Compare: the other document, which one is the original, whose changes they
 * are, what to compare; then the app shows the result. Combine (56.3) is the same dialog, for two
 * copies with tracked changes. Stopped when it closes, also when the document changes under it.
 */
export function CompareDialog({
  close,
  combine = false,
}: ToolbarDialogProps & { combine?: boolean }) {
  const t = useT();
  const id = useId();
  const { body, compare } = useContext(ToolbarContext);
  const [other, setOther] = useState<{ name: string; document: EditorDocument } | null>(null);
  const [older, setOlder] = useState(true);
  const [author, setAuthor] = useState(() => (body && trackState(body.state)?.author) || "");
  const [off, setOff] = useState<readonly (keyof CompareSettings)[]>([]);
  const [level, setLevel] = useState<"word" | "character">("word");
  const [formattingFrom, setFormattingFrom] =
    useState<NonNullable<CombineOptions["formattingFrom"]>>("original");
  const [replace, setReplace] = useState(false);
  const [error, setError] = useState<"other" | "author" | "open" | "failed" | null>(null);
  const [busy, setBusy] = useState(false);
  const [comparing, setComparing] = useState(false);
  // Left while it worked: it stops, and nothing is shown.
  const stop = useRef<AbortController | null>(null);
  useEffect(() => () => stop.current?.abort(), []);
  const choose = useRef<HTMLButtonElement>(null);
  const authorField = useRef<HTMLInputElement>(null);
  // The result has no protection: a protected document is not swapped for one without.
  const replaces = !!compare?.replaces && !!body && !documentProtection(body.state);
  const messages = {
    other: t("Choose the other document."),
    author: t("Enter whose the changes are."),
    open: t("That document could not be opened."),
    failed: combine
      ? t("These documents could not be combined.")
      : t("These documents could not be compared."),
  };
  const pick = async () => {
    setError(null);
    setBusy(true);
    try {
      const picked = await compare?.open();
      if (picked) setOther(picked);
    } catch (cause) {
      console.warn("Foli: the document to compare could not be opened", cause);
      setError("open");
    }
    setBusy(false);
  };
  const apply = async (event: FormEvent) => {
    event.preventDefault();
    if (!body || !compare || busy || comparing) return;
    if (!other || !author.trim()) {
      setError(other ? "author" : "other");
      (other ? authorField : choose).current?.focus();
      return;
    }
    setError(null);
    setComparing(true);
    stop.current = new AbortController();
    const { signal } = stop.current;
    try {
      // What says so is drawn first.
      await new Promise((drawn) => setTimeout(drawn, 50));
      if (signal.aborted) return;
      const asked = partsOf(body);
      const now = body.getDocument();
      const mine = compare.current ? await compare.current(now) : now;
      const [original, revised] = older ? [other.document, mine] : [mine, other.document];
      const options = {
        author: author.trim(),
        level,
        settings: Object.fromEntries(off.map((name) => [name, false])),
        signal,
      };
      const made = combine
        ? await combineDocumentsAsync(original, revised, { ...options, formattingFrom })
        : await compareDocumentsAsync(original, revised, options);
      if (signal.aborted) return;
      // Changed, swapped for another or protected meanwhile: the result is a document of its own.
      const isSame = partsOf(body).every((part, i) => part === asked[i]);
      await compare.show(made, older !== combine ? "current" : "other", {
        combined: combine,
        replace: replaces && replace && isSame,
      });
      close(true);
    } catch (cause) {
      if (signal.aborted) return;
      console.warn("Foli: the documents could not be compared", cause);
      setError("failed");
      setComparing(false);
    }
  };
  const choice = <V extends string | boolean>(
    name: string,
    legend: string,
    value: V,
    set: (value: V) => void,
    values: readonly (readonly [V, string])[],
  ) => (
    <fieldset>
      <legend>{legend}</legend>
      {values.map(([v, label]) => (
        <label key={String(v)} className="foli-setup-check">
          <input
            type="radio"
            name={`${id}-${name}`}
            checked={value === v}
            onChange={() => set(v)}
          />{" "}
          {label}
        </label>
      ))}
    </fieldset>
  );
  return (
    <form onSubmit={apply} noValidate className="foli-compare" aria-busy={comparing || undefined}>
      <div className="foli-compare-other">
        <button ref={choose} type="button" onClick={pick} aria-describedby={`${id}-name`}>
          {t("Choose a document…")}
        </button>
        <span id={`${id}-name`} role="status">
          {other?.name ?? ""}
        </span>
      </div>
      {choice("older", t("The document chosen is"), older, setOlder, [
        [true, t("The original")],
        [false, t("The revised one")],
      ])}
      <label className="foli-setup-field">
        {combine ? t("Label unmarked changes with") : t("Label changes with")}
        <input
          ref={authorField}
          type="text"
          value={author}
          aria-invalid={error === "author" || undefined}
          aria-describedby={error === "author" ? `${id}-error` : undefined}
          onChange={(event) => {
            setAuthor(event.target.value);
            setError(null);
          }}
        />
      </label>
      {combine &&
        choice(
          "formatting",
          t("Where both changed the formatting, keep"),
          formattingFrom,
          setFormattingFrom,
          [
            ["original", t("The original's")],
            ["revised", t("The revised one's")],
          ],
        )}
      <details>
        <summary>{t("More options")}</summary>
        <fieldset className="foli-compare-settings">
          <legend>{t("What to compare")}</legend>
          {SETTINGS.map(([name, label]) => (
            <label key={name} className="foli-setup-check">
              <input
                type="checkbox"
                checked={!off.includes(name)}
                onChange={(event) => {
                  const { checked } = event.target;
                  setOff((was) => (checked ? was.filter((n) => n !== name) : [...was, name]));
                }}
              />{" "}
              {t(label)}
            </label>
          ))}
        </fieldset>
        {choice("level", t("Show changes by"), level, setLevel, [
          ["word", t("Whole words")],
          ["character", t("Characters")],
        ])}
        {replaces &&
          choice("where", t("Show the result in"), replace, setReplace, [
            [false, t("A new document")],
            [true, t("The document open now")],
          ])}
      </details>
      {error && (
        <p id={`${id}-error`} className="foli-link-error" role="alert">
          {messages[error]}
        </p>
      )}
      <p role="status">{comparing ? (combine ? t("Combining…") : t("Comparing…")) : ""}</p>
      <button type="submit" aria-disabled={busy || comparing || undefined}>
        {combine ? t("Combine") : t("Compare")}
      </button>
      <button type="button" onClick={() => close()}>
        {t("Cancel")}
      </button>
    </form>
  );
}

/** @internal What to press when the browser keeps its clipboard from the page (`openDialog("clipboard")`). */
export function ClipboardDialog({ onClose }: { onClose: () => void }) {
  const t = useT();
  const id = useId();
  const button = useRef<HTMLButtonElement>(null);
  useEffect(() => button.current?.focus(), []);
  const apple = typeof navigator !== "undefined" && /Mac|iP(hone|ad|od)/.test(navigator.platform);
  const ctrl = apple ? "⌘" : t("Ctrl");
  return (
    <div
      role="alertdialog"
      aria-labelledby={`${id}-title`}
      aria-describedby={`${id}-text`}
      className="foli-link-dialog foli-word-dialog foli-clipboard-dialog"
      onKeyDown={(event) => {
        if (event.key !== "Escape") return;
        event.preventDefault();
        onClose();
      }}
    >
      <h2 id={`${id}-title`}>{t("Cut, copy and paste")}</h2>
      <p id={`${id}-text`}>
        {t("The browser did not let this page use the clipboard. These keys always work:")}
      </p>
      <dl>
        {(
          [
            [t("Cut"), "X"],
            [t("Copy"), "C"],
            [t("Paste"), "V"],
          ] as const
        ).map(([name, key]) => (
          <div key={key}>
            <dt>{name}</dt>
            <dd>
              <kbd>{`${ctrl}+${key}`}</kbd>
            </dd>
          </div>
        ))}
      </dl>
      <div className="foli-dialog-buttons">
        <button ref={button} type="button" onClick={onClose}>
          {t("Close")}
        </button>
      </div>
    </div>
  );
}
