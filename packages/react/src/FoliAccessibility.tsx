/**
 * Word's Accessibility pane (56.6), beside the pages: what in the document keeps some people from
 * reading it (`checkAccessibility`), by kind, each explained, gone to, and fixed with a press
 * where a press can.
 */
import {
  type AccessibilityFix,
  type AccessibilityIssue,
  type AccessibilityIssueKind,
  type AccessibilitySeverity,
  accessibilityPaneShown,
  checkAccessibility,
  documentProtection,
  type Editor,
  fixAccessibility,
  toggleAccessibilityPane,
} from "@folijs/core";
import { wordContext } from "@folijs/core/internal";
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

export interface FoliAccessibilityProps {
  /** Default: the editor of the nearest `FoliEditorProvider`. */
  editor?: Editor | undefined;
  /** The issues are read, not fixed. */
  readOnly?: boolean | undefined;
  /** The toolbar's translations (`FoliToolbarProps.messages`). */
  messages?: ToolbarMessages | undefined;
  /** What takes the focus back when the pane closes: the document (`FoliStyles`). */
  onClickCommand?: (() => void) | undefined;
}

/** The pane, while its switch is on (`accessibilityPaneShown`). `FoliEditor` has it beside the pages. */
export function FoliAccessibility({ readOnly = false, ...props }: FoliAccessibilityProps) {
  const body = useEditorOrContext(props.editor, "FoliAccessibility");
  const shown = useEditorState(accessibilityPaneShown, { editor: body });
  const messages = useMessages(props.messages);
  const t = useMemo(() => translator(messages), [messages]);
  const lang = useLang();
  if (!shown) return null;
  const close = () => {
    body.run(toggleAccessibilityPane);
    props.onClickCommand?.();
  };
  return (
    <div className="foli-styles foli-accessibility" lang={lang}>
      <Pane t={t} label="Accessibility" onClose={close}>
        <Issues t={t} editor={body} readOnly={readOnly} />
      </Pane>
    </div>
  );
}

const SEVERITY_LABELS: Readonly<Record<AccessibilitySeverity, ToolbarMessage>> = {
  error: "Errors",
  warning: "Warnings",
  tip: "Tips",
};
const ISSUE_LABELS: Readonly<Record<AccessibilityIssueKind, ToolbarMessage>> = {
  altText: "Missing alt text",
  tableHeader: "No header row",
  contrast: "Hard-to-read text contrast",
  mergedCells: "Merged cells",
  skippedHeading: "Skipped heading level",
  linkText: "Unclear link text",
  title: "No document title",
  language: "No language",
};
const WHY_LABELS: Readonly<Record<AccessibilityIssueKind, ToolbarMessage>> = {
  altText:
    "People who cannot see the picture hear its alt text instead. Describe it, or mark it as decorative.",
  tableHeader:
    "A screen reader says the header row's text with each cell. Make the first row a header row.",
  contrast: "The text and what is behind it are too close in color for many people to read.",
  mergedCells:
    "A screen reader can lose its place in a table with merged cells. Split them where you can.",
  skippedHeading:
    "People find their way by the headings. Use the level that follows the heading before.",
  linkText:
    "People who go from link to link hear only its text. Say where it goes, not “click here”.",
  title: "The title is the first thing said of the document, and names it in a browser's tab.",
  language:
    "A screen reader needs the text's language to say it right. Select the text and choose Review, Language.",
};
const OBJECT_LABELS: Readonly<Record<NonNullable<AccessibilityIssue["object"]>, ToolbarMessage>> = {
  picture: "Picture",
  shape: "Shape",
  chart: "Chart",
  smartArt: "Diagram",
};
const PART_LABELS: Readonly<Partial<Record<AccessibilityIssue["part"], ToolbarMessage>>> = {
  header: "Header",
  footer: "Footer",
  footnote: "Footnote",
  endnote: "Endnote",
  textBox: "Text Box",
};
const FIX_LABELS: Readonly<Partial<Record<AccessibilityIssueKind, ToolbarMessage>>> = {
  altText: "Add alt text",
  tableHeader: "Use the first row as header",
  skippedHeading: "Make it Heading {level}",
  contrast: "Make the text readable",
  title: "Add a title",
};

/** After the last change to the document, how long until it is checked again. */
const CHECK_MS = 1000;
/** Issues of one kind listed at a time. */
const LISTED = 50;

/** What a check reads: the caret moving changes none of it. */
const partsOf = (editor: Editor) => [editor.state.doc, wordContext(editor.state)?.envelope];

/** An issue, and what of the document it is about: the same object wherever that moves. */
interface Found {
  readonly issue: AccessibilityIssue;
  readonly node: object | null;
}
const check = ({ state }: Editor): Found[] =>
  checkAccessibility(state).map((issue) => {
    const { story, from } = issue;
    const tree = story === null ? state.doc : wordContext(state)?.stories.get(story)?.doc;
    return { issue, node: tree?.nodeAt(from) ?? null };
  });

/** `asked` among what a new check found: where it is now. */
function again({ issue, node }: Found, found: readonly Found[]): Found | undefined {
  const all = found.filter((f) => f.issue.kind === issue.kind && f.issue.story === issue.story);
  const own = all.filter((f) => f.node === node);
  // A picture that is not there any more: no other one is meant.
  const same =
    own.length || issue.kind === "altText" ? own : all.filter((f) => f.issue.text === issue.text);
  const away = (f: Found) => Math.abs(f.issue.from - issue.from);
  return same.sort((a, b) => away(a) - away(b))[0];
}

const ids = new WeakMap<object, number>();
let nextId = 0;
const idOf = (node: object) => {
  const id = ids.get(node) ?? nextId++;
  ids.set(node, id);
  return id;
};
/**
 * What each line is known by: of alt text the picture, so that what is being written stays with
 * it (and goes with it).
 * shortcut: a picture that is changed meanwhile (resized, moved by a cut) is another, and what was
 * being written for it goes; to be kept by its place once the editor tells what each edit moved.
 */
function keysOf(list: readonly Found[]): string[] {
  const seen = new Map<number, number>();
  return list.map(({ issue, node }, i) => {
    if (issue.kind !== "altText" || !node) return `${issue.story ?? ""} ${issue.text} ${i}`;
    const id = idOf(node);
    const n = seen.get(id) ?? 0;
    seen.set(id, n + 1);
    return `${id} ${n}`;
  });
}

function Issues({ t, editor, readOnly }: { t: Translate; editor: Editor; readOnly: boolean }) {
  const [issues, setIssues] = useState(() => check(editor));
  const status = useRef<HTMLParagraphElement>(null);
  const protection = useEditorState(documentProtection, { editor })?.kind ?? null;
  const closed = protection && protection !== "trackedChanges" ? t(PROTECTED[protection]) : null;

  // Checked again once the document rests, not at each key.
  useEffect(() => {
    let timer: ReturnType<typeof setTimeout> | undefined;
    const read = () => setIssues(check(editor));
    read();
    let seen = partsOf(editor);
    const stop = editor.subscribe(() => {
      const parts = partsOf(editor);
      if (parts.every((part, i) => part === seen[i])) return;
      seen = parts;
      clearTimeout(timer);
      timer = setTimeout(read, CHECK_MS);
    });
    return () => {
      clearTimeout(timer);
      stop();
    };
  }, [editor]);

  /** The issue as the document has it at this moment (the list may be a moment behind). */
  const now = (asked: Found) => {
    const found = check(editor);
    setIssues(found);
    return again(asked, found)?.issue;
  };
  const go = (asked: Found) => {
    const issue = now(asked);
    if (!issue) return;
    // A table: its start, not all of it selected.
    const table = issue.kind === "tableHeader" || issue.kind === "mergedCells";
    const from = table ? issue.from + 3 : issue.from;
    const range = { story: issue.story, from, to: table ? from : issue.to };
    if (editor.storyView?.reveal(range) && !table) editor.storyView.hint?.(range);
  };
  const fix = (asked: Found, how?: AccessibilityFix) => {
    const issue = closed === null ? now(asked) : undefined;
    if (!issue || !fixAccessibility(editor, issue, how)) return;
    setIssues(check(editor));
    // What was pressed goes with what it fixed: the count, which is read.
    status.current?.focus();
  };

  const kinds = [...new Set(issues.map(({ issue }) => issue.kind))];
  return (
    <>
      <p ref={status} role="status" tabIndex={-1} className="foli-accessibility-count">
        {issues.length
          ? t("Accessibility issues: {count}", { count: issues.length })
          : t("No accessibility issues found.")}
      </p>
      <div>
        {(Object.keys(SEVERITY_LABELS) as AccessibilitySeverity[]).map((severity) => {
          const own = kinds.filter((kind) =>
            issues.some(({ issue }) => issue.kind === kind && issue.severity === severity),
          );
          if (!own.length) return null;
          return (
            <section key={severity} className="foli-accessibility-severity">
              <h3>{t(SEVERITY_LABELS[severity])}</h3>
              {own.map((kind) => (
                <Kind
                  key={kind}
                  t={t}
                  kind={kind}
                  issues={issues.filter(({ issue }) => issue.kind === kind)}
                  open={kind === kinds[0] || kinds.length < 4}
                  readOnly={readOnly}
                  closed={closed}
                  go={go}
                  fix={fix}
                />
              ))}
            </section>
          );
        })}
      </div>
    </>
  );
}

function Kind({
  t,
  kind,
  issues,
  open,
  readOnly,
  closed,
  go,
  fix,
}: {
  t: Translate;
  kind: AccessibilityIssueKind;
  issues: readonly Found[];
  open: boolean;
  readOnly: boolean;
  closed: string | null;
  go: (found: Found) => void;
  fix: (found: Found, how?: AccessibilityFix) => void;
}) {
  const [opened] = useState(open);
  const [listed, setListed] = useState(LISTED);
  const shown = issues.slice(0, listed);
  const keys = keysOf(shown);
  return (
    <details open={opened} className="foli-accessibility-kind">
      <summary>{`${t(ISSUE_LABELS[kind])} (${issues.length})`}</summary>
      <p>{t(WHY_LABELS[kind])}</p>
      <ul>
        {shown.map((found, i) => (
          <Issue
            key={keys[i]}
            t={t}
            found={found}
            readOnly={readOnly}
            closed={closed}
            go={go}
            fix={fix}
          />
        ))}
      </ul>
      {issues.length > listed && (
        <button
          type="button"
          className="foli-styles-new"
          onClick={() => setListed(listed + LISTED)}
        >
          {t("Show more")}
        </button>
      )}
    </details>
  );
}

function Issue({
  t,
  found,
  readOnly,
  closed,
  go,
  fix,
}: {
  t: Translate;
  found: Found;
  readOnly: boolean;
  closed: string | null;
  go: (found: Found) => void;
  fix: (found: Found, how?: AccessibilityFix) => void;
}) {
  const id = useId();
  const lang = useLang();
  const [writing, setWriting] = useState(false);
  const field = useRef<HTMLInputElement>(null);
  const opener = useRef<HTMLButtonElement>(null);
  useEffect(() => {
    if (writing) field.current?.focus();
  }, [writing]);
  const { issue } = found;
  const { kind } = issue;
  const label = FIX_LABELS[kind];
  const needsText = kind === "altText" || kind === "title";
  const part = PART_LABELS[issue.part];
  const ratio = new Intl.NumberFormat(lang ?? "en", { minimumFractionDigits: 1 });
  const what = [
    issue.object && t(OBJECT_LABELS[issue.object]),
    issue.text,
    issue.ratio && `${ratio.format(Math.floor(issue.ratio * 10) / 10)}:1`,
    part && t(part),
  ]
    .filter(Boolean)
    .join(" · ");
  const submit = (event: FormEvent) => {
    event.preventDefault();
    const text = field.current?.value.trim();
    if (!text) field.current?.focus();
    else fix(found, kind === "title" ? { title: text } : { alt: text });
  };
  return (
    <li>
      {kind !== "title" && (
        <button
          type="button"
          id={`${id}-what`}
          className="foli-accessibility-go"
          dir="auto"
          onClick={() => go(found)}
        >
          {what || t("Go to")}
        </button>
      )}
      {!readOnly && label && !writing && (
        <button
          ref={opener}
          type="button"
          className="foli-styles-new"
          aria-disabled={closed !== null || undefined}
          aria-describedby={kind === "title" ? undefined : `${id}-what`}
          title={closed ?? undefined}
          onClick={() => {
            if (closed !== null) return;
            if (needsText) setWriting(true);
            else fix(found);
          }}
        >
          {t(label, { level: issue.expected ?? 0 })}
        </button>
      )}
      {!readOnly && writing && closed === null && (
        <form
          onSubmit={submit}
          noValidate
          onKeyDown={(event) => {
            if (event.key !== "Escape") return;
            event.preventDefault();
            event.stopPropagation();
            setWriting(false);
            setTimeout(() => opener.current?.focus());
          }}
        >
          <input
            ref={field}
            type="text"
            aria-label={t(kind === "title" ? "Title" : "Alt text")}
            aria-describedby={kind === "title" ? undefined : `${id}-what`}
          />
          <button type="submit">{t("OK")}</button>
          {kind === "altText" && (
            <button type="button" onClick={() => fix(found, { decorative: true })}>
              {t("Decorative")}
            </button>
          )}
        </form>
      )}
    </li>
  );
}
