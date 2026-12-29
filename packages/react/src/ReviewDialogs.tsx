import {
  compareDocuments,
  type Editor,
  type EditorDocument,
  type FoliDocument,
  named,
  selectedPicture,
  setPictureAlt,
  trackState,
} from "@folijs/core";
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
   * not in the documents themselves (one only the original's package has is a gray box). The
   * document open now is not touched: put it away (saved, or as a version) first.
   */
  readonly show: (compared: FoliDocument, revised: "current" | "other") => void | Promise<void>;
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

/** @internal Review ▸ Compare: the other document, which one is the original, and the changes' author. */
export function CompareDialog({ close }: ToolbarDialogProps) {
  const t = useT();
  const id = useId();
  const { body, compare } = useContext(ToolbarContext);
  const [other, setOther] = useState<{ name: string; document: EditorDocument } | null>(null);
  const [older, setOlder] = useState(true);
  const [author, setAuthor] = useState(() => (body && trackState(body.state)?.author) || "");
  const [error, setError] = useState<"other" | "author" | "open" | "failed" | null>(null);
  const [busy, setBusy] = useState(false);
  const [comparing, setComparing] = useState(false);
  // Left while it worked: nothing is shown.
  const left = useRef(false);
  useEffect(() => {
    left.current = false;
    return () => {
      left.current = true;
    };
  }, []);
  const choose = useRef<HTMLButtonElement>(null);
  const authorField = useRef<HTMLInputElement>(null);
  const names = { original: t("The original"), revised: t("The revised one") };
  const messages = {
    other: t("Choose the other document."),
    author: t("Enter whose the changes are."),
    open: t("That document could not be opened."),
    failed: t("These documents could not be compared."),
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
    setComparing(true);
    try {
      // The work holds the page: what says so is drawn first.
      await new Promise((drawn) => setTimeout(drawn, 50));
      const now = body.getDocument();
      const mine = compare.current ? await compare.current(now) : now;
      if (left.current) return;
      const [original, revised] = older ? [other.document, mine] : [mine, other.document];
      const compared = compareDocuments(original, revised, { author: author.trim() });
      await compare.show(compared, older ? "current" : "other");
      close(true);
    } catch (cause) {
      console.warn("Foli: the documents could not be compared", cause);
      setError("failed");
      setComparing(false);
    }
  };
  return (
    <form onSubmit={apply} noValidate className="foli-compare">
      <div className="foli-compare-other">
        <button ref={choose} type="button" onClick={pick} aria-describedby={`${id}-name`}>
          {t("Choose a document…")}
        </button>
        <span id={`${id}-name`} role="status">
          {other?.name ?? ""}
        </span>
      </div>
      <fieldset>
        <legend>{t("The document chosen is")}</legend>
        {([true, false] as const).map((value) => (
          <label key={String(value)} className="foli-setup-check">
            <input
              type="radio"
              name={`${id}-older`}
              checked={older === value}
              onChange={() => setOlder(value)}
            />{" "}
            {value ? names.original : names.revised}
          </label>
        ))}
      </fieldset>
      <label className="foli-setup-field">
        {t("Label changes with")}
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
      {error && (
        <p id={`${id}-error`} className="foli-link-error" role="alert">
          {messages[error]}
        </p>
      )}
      <p role="status">{comparing ? t("Comparing…") : ""}</p>
      <button type="submit" aria-disabled={busy || comparing || undefined}>
        {t("Compare")}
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
