/**
 * Word's Restrict Editing (56.4), beside the pages: what a document's readers may do to it, with a
 * password to stop it, or none. A guard against slips, not security, and it says so.
 */
import {
  documentProtection,
  type Editor,
  onRefusedEdit,
  type ProtectionKind,
  protectDocument,
  restrictPaneShown,
  toggleRestrictPane,
  unprotectDocument,
} from "@folijs/core";
import { type FormEvent, useEffect, useId, useMemo, useRef, useState } from "react";
import { useEditorOrContext, useEditorState } from "./editor.js";
import { Pane } from "./FoliStyles.js";
import {
  type ToolbarMessage,
  type ToolbarMessages,
  type Translate,
  translator,
  useLang,
  useMessages,
} from "./messages.js";
import { PROTECTED } from "./protection.js";

export interface FoliRestrictEditingProps {
  /** Default: the editor of the nearest `FoliEditorProvider`. */
  editor?: Editor | undefined;
  /** The app lets nothing change (or only comments): nothing shows. */
  readOnly?: boolean | undefined;
  /** The toolbar's translations (`FoliToolbarProps.messages`). */
  messages?: ToolbarMessages | undefined;
  /** What takes the focus back when the pane closes: the document (`FoliStyles`). */
  onClickCommand?: (() => void) | undefined;
}

const KINDS: readonly (readonly [ProtectionKind, ToolbarMessage])[] = [
  ["readOnly", "No changes (read only)"],
  ["trackedChanges", "Tracked changes"],
  ["comments", "Comments"],
  ["forms", "Filling in forms"],
];

/** The pane, while its switch is on (`restrictPaneShown`). `FoliEditor` has it beside the pages. */
export function FoliRestrictEditing({ readOnly = false, ...props }: FoliRestrictEditingProps) {
  const body = useEditorOrContext(props.editor, "FoliRestrictEditing");
  const shown = useEditorState(restrictPaneShown, { editor: body });
  const protection = useEditorState(documentProtection, { editor: body });
  const messages = useMessages(props.messages);
  const t = useMemo(() => translator(messages), [messages]);
  const lang = useLang();
  if (readOnly || !shown) return null;
  const close = () => {
    body.run(toggleRestrictPane);
    props.onClickCommand?.();
  };
  return (
    <div className="foli-styles foli-restrict" lang={lang}>
      <Pane t={t} label="Restrict Editing" onClose={close}>
        {protection ? (
          <Stop
            key="stop"
            t={t}
            editor={body}
            kind={protection.kind}
            password={protection.password}
          />
        ) : (
          <Start key="start" t={t} editor={body} />
        )}
      </Pane>
    </div>
  );
}

/** How long a refused edit's reason shows. */
const NOTE_MS = 6000;

/**
 * Why an edit was refused, under the pages for a moment (Word's status bar says it): said once, not
 * again at each key, until it has gone.
 * @internal
 */
export function ProtectedNote({
  editor,
  messages,
}: {
  editor: Editor;
  messages?: ToolbarMessages | undefined;
}) {
  const t = translator(useMessages(messages));
  const lang = useLang();
  const [kind, setKind] = useState<ProtectionKind | null>(null);
  useEffect(() => {
    let timer: ReturnType<typeof setTimeout> | undefined;
    const stop = onRefusedEdit(editor, (protection) => {
      clearTimeout(timer);
      timer = setTimeout(() => setKind(null), NOTE_MS);
      setKind(protection.kind);
    });
    return () => {
      clearTimeout(timer);
      stop();
    };
  }, [editor]);
  return (
    <div role="status" lang={lang} className={kind ? "foli-protected-note" : undefined}>
      {kind && t(PROTECTED[kind])}
    </div>
  );
}

/** What was typed in a password field, which then holds it no more. */
const taken = (input: HTMLInputElement | null) => {
  const value = input?.value ?? "";
  if (input) input.value = "";
  return value;
};

/** The pane's first control, focused when the other form took its place under the focus. */
function useTakenFocus<T extends HTMLElement>() {
  const first = useRef<T>(null);
  useEffect(() => {
    const active = document.activeElement;
    if (!active || active === document.body) first.current?.focus();
  }, []);
  return first;
}

function Start({ t, editor }: { t: Translate; editor: Editor }) {
  const id = useId();
  const [kind, setKind] = useState<ProtectionKind>("readOnly");
  const [error, setError] = useState(false);
  const [busy, setBusy] = useState(false);
  const first = useTakenFocus<HTMLInputElement>();
  const password = useRef<HTMLInputElement>(null);
  const again = useRef<HTMLInputElement>(null);
  const start = async (event: FormEvent) => {
    event.preventDefault();
    if (busy) return;
    if (password.current?.value !== again.current?.value) {
      setError(true);
      again.current?.focus();
      return;
    }
    setBusy(true);
    const given = taken(password.current);
    taken(again.current);
    try {
      await protectDocument(editor, kind, given);
    } finally {
      setBusy(false);
    }
  };
  return (
    <form onSubmit={start} aria-busy={busy || undefined}>
      <fieldset>
        <legend>{t("Allow only this type of editing:")}</legend>
        {KINDS.map(([value, label]) => (
          <label key={value}>
            <input
              ref={value === "readOnly" ? first : undefined}
              type="radio"
              name={`${id}-kind`}
              value={value}
              checked={kind === value}
              onChange={() => setKind(value)}
            />
            {t(label)}
          </label>
        ))}
      </fieldset>
      <label htmlFor={`${id}-password`}>{t("Password (optional)")}</label>
      <input
        ref={password}
        id={`${id}-password`}
        type="password"
        autoComplete="new-password"
        maxLength={255}
        aria-describedby={`${id}-note`}
        onChange={() => setError(false)}
      />
      <label htmlFor={`${id}-again`}>{t("Password again")}</label>
      <input
        ref={again}
        id={`${id}-again`}
        type="password"
        autoComplete="new-password"
        maxLength={255}
        aria-invalid={error || undefined}
        aria-describedby={error ? `${id}-error` : undefined}
        onChange={() => setError(false)}
      />
      {error && (
        <p id={`${id}-error`} role="alert" className="foli-restrict-error">
          {t("The passwords are not the same.")}
        </p>
      )}
      <p id={`${id}-note`}>
        {t(
          "This guards against changes by mistake. It is not encryption: anyone can read the document, and a program can remove the protection.",
        )}
      </p>
      <p>{t("It cannot be undone, and the list of changes to undo starts anew.")}</p>
      <button type="submit" className="foli-styles-new" aria-disabled={busy || undefined}>
        {t("Start protection")}
      </button>
    </form>
  );
}

const ALLOWS: Readonly<Record<ProtectionKind, ToolbarMessage>> = {
  readOnly: "Nobody changes it: it can only be read.",
  trackedChanges: "You may change it, and every change is tracked.",
  comments: "You may add comments to it.",
  forms: "You may fill in its form fields. Tab goes to the next one.",
};

function Stop({
  t,
  editor,
  kind,
  password,
}: {
  t: Translate;
  editor: Editor;
  kind: ProtectionKind;
  password: "none" | "set" | "unknown";
}) {
  const id = useId();
  const [wrong, setWrong] = useState(false);
  const [busy, setBusy] = useState(false);
  const first = useTakenFocus<HTMLInputElement & HTMLButtonElement>();
  const field = useRef<HTMLInputElement | null>(null);
  const stop = async (event: FormEvent<HTMLFormElement>) => {
    event.preventDefault();
    const form = event.currentTarget;
    if (busy) return;
    setBusy(true);
    const given = field.current?.value ?? "";
    try {
      const result = await unprotectDocument(editor, given);
      setWrong(result === "wrongPassword");
      // Refused: another document is open by now, whose password it is not.
      if (result !== "stopped") taken(field.current);
      const active = document.activeElement;
      const isHere = !active || active === document.body || form.contains(active);
      if (result === "wrongPassword" && isHere) field.current?.focus();
    } finally {
      setBusy(false);
    }
  };
  return (
    <form onSubmit={stop} aria-busy={busy || undefined}>
      <p>
        <strong>{t("This document is protected.")}</strong> {t(ALLOWS[kind])}
      </p>
      {password === "unknown" ? (
        <p>{t("Its password is kept in a way only Word checks: stop the protection there.")}</p>
      ) : (
        <>
          {password === "set" && (
            <>
              <label htmlFor={`${id}-password`}>{t("Password")}</label>
              <input
                ref={(element) => {
                  field.current = element;
                  first.current = element as HTMLInputElement & HTMLButtonElement;
                }}
                id={`${id}-password`}
                type="password"
                autoComplete="off"
                maxLength={255}
                aria-invalid={wrong || undefined}
                aria-describedby={wrong ? `${id}-error` : undefined}
                onChange={() => setWrong(false)}
              />
            </>
          )}
          {wrong && (
            <p id={`${id}-error`} role="alert" className="foli-restrict-error">
              {t("The password is incorrect.")}
            </p>
          )}
          <button
            ref={password === "none" ? first : undefined}
            type="submit"
            className="foli-styles-new"
            aria-disabled={busy || undefined}
          >
            {t("Stop protection")}
          </button>
        </>
      )}
    </form>
  );
}
