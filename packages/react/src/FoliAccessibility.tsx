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
}

/** The pane, while its switch is on (`accessibilityPaneShown`). `FoliEditor` has it beside the pages. */
export function FoliAccessibility({ readOnly = false, ...props }: FoliAccessibilityProps) {
  const body = useEditorOrContext(props.editor, "FoliAccessibility");
  const shown = useEditorState(accessibilityPaneShown, { editor: body });
  const messages = useMessages(props.messages);
  const t = useMemo(() => translator(messages), [messages]);
  const lang = useLang();
  if (!shown) return null;
  return (
    <div className="foli-styles foli-accessibility" lang={lang}>
      <Pane t={t} label="Accessibility" onClose={() => body.run(toggleAccessibilityPane)}>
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

/** `issue` among what a new check found: where it is now. */
function again(issue: AccessibilityIssue, found: readonly AccessibilityIssue[]) {
  const same = found.filter(
    (i) => i.kind === issue.kind && i.story === issue.story && i.text === issue.text,
  );
  const away = (i: AccessibilityIssue) => Math.abs(i.from - issue.from);
  return same.sort((a, b) => away(a) - away(b))[0];
}

function Issues({ t, editor, readOnly }: { t: Translate; editor: Editor; readOnly: boolean }) {
  const [issues, setIssues] = useState(() => checkAccessibility(editor.state));
  const status = useRef<HTMLParagraphElement>(null);
  const protection = useEditorState(documentProtection, { editor })?.kind ?? null;
  const closed = protection && protection !== "trackedChanges" ? t(PROTECTED[protection]) : null;

  // Checked again once the document rests, not at each key.
  useEffect(() => {
    let timer: ReturnType<typeof setTimeout> | undefined;
    const check = () => setIssues(checkAccessibility(editor.state));
    check();
    let seen = partsOf(editor);
    const stop = editor.subscribe(() => {
      const parts = partsOf(editor);
      if (parts.every((part, i) => part === seen[i])) return;
      seen = parts;
      clearTimeout(timer);
      timer = setTimeout(check, CHECK_MS);
    });
    return () => {
      clearTimeout(timer);
      stop();
    };
  }, [editor]);

  /** The issue as the document has it at this moment (the list may be a moment behind). */
  const now = (issue: AccessibilityIssue) => {
    const found = checkAccessibility(editor.state);
    setIssues(found);
    return again(issue, found);
  };
  const go = (asked: AccessibilityIssue) => {
    const issue = now(asked);
    if (!issue) return;
    // A table: its start, not all of it selected.
    const table = issue.kind === "tableHeader" || issue.kind === "mergedCells";
    const from = table ? issue.from + 3 : issue.from;
    const range = { story: issue.story, from, to: table ? from : issue.to };
    if (editor.storyView?.reveal(range) && !table) editor.storyView.hint?.(range);
  };
  const fix = (asked: AccessibilityIssue, how?: AccessibilityFix) => {
    const issue = closed === null ? now(asked) : undefined;
    if (!issue || !fixAccessibility(editor, issue, how)) return;
    setIssues(checkAccessibility(editor.state));
    // What was pressed goes with what it fixed: the count, which is read.
    status.current?.focus();
  };

  const kinds = [...new Set(issues.map((issue) => issue.kind))];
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
            issues.some((issue) => issue.kind === kind && issue.severity === severity),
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
                  issues={issues.filter((issue) => issue.kind === kind)}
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
  issues: readonly AccessibilityIssue[];
  open: boolean;
  readOnly: boolean;
  closed: string | null;
  go: (issue: AccessibilityIssue) => void;
  fix: (issue: AccessibilityIssue, how?: AccessibilityFix) => void;
}) {
  const [opened] = useState(open);
  const [listed, setListed] = useState(LISTED);
  return (
    <details open={opened} className="foli-accessibility-kind">
      <summary>{`${t(ISSUE_LABELS[kind])} (${issues.length})`}</summary>
      <p>{t(WHY_LABELS[kind])}</p>
      <ul>
        {issues.slice(0, listed).map((issue, i) => (
          <Issue
            // biome-ignore lint/suspicious/noArrayIndexKey: two issues may read the same, and a place moves as one types.
            key={`${issue.story ?? ""} ${issue.text} ${i}`}
            t={t}
            issue={issue}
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
  issue,
  readOnly,
  closed,
  go,
  fix,
}: {
  t: Translate;
  issue: AccessibilityIssue;
  readOnly: boolean;
  closed: string | null;
  go: (issue: AccessibilityIssue) => void;
  fix: (issue: AccessibilityIssue, how?: AccessibilityFix) => void;
}) {
  const id = useId();
  const lang = useLang();
  const [writing, setWriting] = useState(false);
  const field = useRef<HTMLInputElement>(null);
  const opener = useRef<HTMLButtonElement>(null);
  useEffect(() => {
    if (writing) field.current?.focus();
  }, [writing]);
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
    else fix(issue, kind === "title" ? { title: text } : { alt: text });
  };
  return (
    <li>
      {kind !== "title" && (
        <button
          type="button"
          id={`${id}-what`}
          className="foli-accessibility-go"
          dir="auto"
          onClick={() => go(issue)}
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
            else fix(issue);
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
            <button type="button" onClick={() => fix(issue, { decorative: true })}>
              {t("Decorative")}
            </button>
          )}
        </form>
      )}
    </li>
  );
}
