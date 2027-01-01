/**
 * Word's Reviewing Pane (56.2), beside the pages: every tracked change of the document, its
 * headers', notes' and text boxes' too, whatever Show Markup shows. A list with one tab stop, of
 * which only what is in sight is drawn; its buttons accept and reject the current one.
 */
import {
  acceptEntries,
  documentProtection,
  type Editor,
  named,
  type ReviewEntry,
  rejectEntries,
  reviewingPaneShown,
  reviewList,
  toggleReviewingPane,
} from "@folijs/core";
import { deletionHidden, inLine, reviewLook, wordContext } from "@folijs/core/internal";
import { type KeyboardEvent, useEffect, useId, useMemo, useRef, useState } from "react";
import { useEditorOrContext, useEditorState, useIsomorphicLayoutEffect } from "./editor.js";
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
import { reviewText } from "./review-text.js";

export interface FoliReviewingPaneProps {
  /** Default: the editor of the nearest `FoliEditorProvider`. */
  editor?: Editor | undefined;
  /** The changes are read, not accepted or rejected. */
  readOnly?: boolean | undefined;
  /** The toolbar's translations (`FoliToolbarProps.messages`). */
  messages?: ToolbarMessages | undefined;
  /** What takes the focus back when the pane closes: the document (`FoliStyles`). */
  onClickCommand?: (() => void) | undefined;
}

/** The pane, while its switch is on (`reviewingPaneShown`). `FoliEditor` has it beside the pages. */
export function FoliReviewingPane({ readOnly = false, ...props }: FoliReviewingPaneProps) {
  const body = useEditorOrContext(props.editor, "FoliReviewingPane");
  const shown = useEditorState(reviewingPaneShown, { editor: body });
  const messages = useMessages(props.messages);
  const t = useMemo(() => translator(messages), [messages]);
  const lang = useLang();
  if (!shown) return null;
  const close = () => {
    body.run(toggleReviewingPane);
    props.onClickCommand?.();
  };
  return (
    <div className="foli-styles foli-reviewing" lang={lang}>
      <Pane t={t} label="Reviewing Pane" onClose={close}>
        <Changes t={t} editor={body} readOnly={readOnly} />
      </Pane>
    </div>
  );
}

const PART_LABELS: Readonly<Partial<Record<ReviewEntry["part"], ToolbarMessage>>> = {
  header: "Header",
  footer: "Footer",
  footnote: "Footnote",
  endnote: "Endnote",
  textBox: "Text Box",
};
const KIND_LABELS: Readonly<
  Record<"insertion" | "deletion" | "move" | "formatting", ToolbarMessage>
> = {
  insertion: "Insertions: {count}",
  deletion: "Deletions: {count}",
  move: "Moves: {count}",
  formatting: "Formatting: {count}",
};
const familyOf = ({ kind }: ReviewEntry): keyof typeof KIND_LABELS =>
  kind === "move"
    ? "move"
    : /insertion$/i.test(kind)
      ? "insertion"
      : /deletion$/i.test(kind)
        ? "deletion"
        : "formatting";

const keyOf = (entry: ReviewEntry) => `${entry.story ?? ""} ${entry.kind} ${entry.ids[0]}`;
/**
 * Where `entry` is in `entries`, -1 when it is gone. In a list read again: the nearest line of its
 * first change, as one change can be on several (another typed in it; a file that repeats ids).
 */
function placeOf(entry: ReviewEntry | null, entries: readonly ReviewEntry[]): number {
  const same = entry ? entries.indexOf(entry) : -1;
  if (!entry || same >= 0) return same;
  const key = keyOf(entry);
  const away = (i: number) => Math.abs((entries[i] as ReviewEntry).from - entry.from);
  let found = -1;
  for (const [i, other] of entries.entries())
    if (keyOf(other) === key && (found < 0 || away(i) < away(found))) found = i;
  return found;
}

/** After the last change to the document, how long until the list is read again. */
const READ_MS = 150;
/** Rows drawn above and below those in sight. */
const SPARE = 8;
/** A row's height before one is measured. */
const ROW = 56;

/** What the list is read from: the caret moving changes none of it. */
const partsOf = (editor: Editor) => {
  const envelope = wordContext(editor.state)?.envelope;
  return [editor.state.doc, envelope?.stories, envelope?.section];
};

function Changes({ t, editor, readOnly }: { t: Translate; editor: Editor; readOnly: boolean }) {
  const id = useId();
  const [entries, setEntries] = useState(() => reviewList(editor.state));
  const [current, setCurrent] = useState<{ entry: ReviewEntry | null; index: number }>({
    entry: null,
    index: 0,
  });
  const [view, setView] = useState({ top: 0, height: 480, row: ROW });
  const list = useRef<HTMLDivElement>(null);
  const count = useRef<HTMLParagraphElement>(null);
  const listFocused = useRef(false);
  const protection = useEditorState(documentProtection, { editor })?.kind ?? null;

  // Read again a moment after the last change, not at each key.
  useEffect(() => {
    let timer: ReturnType<typeof setTimeout> | undefined;
    const read = () => setEntries(reviewList(editor.state));
    read();
    let seen = partsOf(editor);
    const stop = editor.subscribe(() => {
      const parts = partsOf(editor);
      if (parts.every((part, i) => part === seen[i])) return;
      seen = parts;
      clearTimeout(timer);
      timer = setTimeout(read, READ_MS);
    });
    return () => {
      clearTimeout(timer);
      stop();
    };
  }, [editor]);

  // The same line where it is now; gone (accepted, rejected), the one that took its place.
  const found = placeOf(current.entry, entries);
  const at = found >= 0 ? found : Math.min(current.index, entries.length - 1);
  const entry = entries[at];

  const first = Math.max(0, Math.floor(view.top / view.row) - SPARE);
  const last = Math.min(entries.length, Math.ceil((view.top + view.height) / view.row) + SPARE);

  useIsomorphicLayoutEffect(() => {
    const element = list.current;
    if (!element) return;
    const row = element.querySelector<HTMLElement>('[role="option"]')?.offsetHeight || ROW;
    const { clientHeight: height, scrollTop: top } = element;
    setView((was) =>
      was.row === row && was.height === (height || was.height) && was.top === top
        ? was
        : { row, height: height || was.height, top },
    );
  });

  // The last change settled, by this person or another: the list goes, the focus to what is left.
  const isEmpty = entries.length === 0;
  useEffect(() => {
    if (!isEmpty || !listFocused.current) return;
    listFocused.current = false;
    count.current?.focus();
  }, [isEmpty]);

  const select = (index: number, show = true) => {
    const next = entries[index];
    if (!next) return;
    setCurrent({ entry: next, index });
    const element = list.current;
    if (!element || !show) return;
    const top = index * view.row;
    if (top < element.scrollTop) element.scrollTop = top;
    else if (top + view.row > element.scrollTop + element.clientHeight)
      element.scrollTop = top + view.row - element.clientHeight;
  };

  /** The line as the document has it at this moment (the list may be a moment behind). */
  const now = (asked: ReviewEntry) => {
    const fresh = reviewList(editor.state);
    setEntries(fresh);
    return fresh[placeOf(asked, fresh)];
  };

  const go = (asked: ReviewEntry | undefined) => {
    const target = asked && now(asked);
    if (!target) return;
    const shown = reviewLook(editor.state);
    const look = target.story === null ? shown : inLine(shown);
    // A paragraph's mark, or text that is out of sight: the place, not a selection nobody sees.
    const place =
      /^(paragraph|section)/.test(target.kind) && target.kind !== "paragraphFormatting"
        ? true
        : /deletion$/i.test(target.kind) && deletionHidden(look, target.author);
    const { story, from } = target;
    const range = { story, from, to: place ? from : target.to };
    if (editor.storyView?.reveal(range) && !place) editor.storyView.hint?.(range);
  };

  const closed = protection !== null;
  const settle = (accept: boolean) => {
    const target = !closed && entry && now(entry);
    if (!target) return;
    const command = (accept ? acceptEntries : rejectEntries)([target]);
    editor.run(named(accept ? "Accept change" : "Reject change", command, { repeat: false }));
    setCurrent({ entry: null, index: at });
    setEntries(reviewList(editor.state));
  };

  const onKeyDown = (event: KeyboardEvent) => {
    const page = Math.max(1, Math.floor(view.height / view.row) - 1);
    const moves: Record<string, number> = {
      ArrowDown: at + 1,
      ArrowUp: at - 1,
      PageDown: at + page,
      PageUp: at - page,
      Home: 0,
      End: entries.length - 1,
    };
    const to = moves[event.key];
    if (to !== undefined) select(Math.max(0, Math.min(entries.length - 1, to)));
    else if (event.key === "Enter" || event.key === " ") go(entry);
    else return;
    event.preventDefault();
  };

  const counts = useMemo(() => {
    const count = { insertion: 0, deletion: 0, move: 0, formatting: 0 };
    for (const e of entries) count[familyOf(e)]++;
    return count;
  }, [entries]);
  const reason = closed ? t(PROTECTED[protection]) : undefined;

  return (
    <>
      <p ref={count} role="status" tabIndex={-1} className="foli-reviewing-count">
        {t("Changes: {count}", { count: entries.length })}
      </p>
      {entries.length > 0 && (
        <p className="foli-reviewing-counts">
          {(Object.keys(KIND_LABELS) as (keyof typeof KIND_LABELS)[])
            .filter((family) => counts[family])
            .map((family) => t(KIND_LABELS[family], { count: counts[family] }))
            .join(" · ")}
        </p>
      )}
      {!readOnly && (
        <div className="foli-styles-options">
          {([true, false] as const).map((accept) => (
            <button
              key={String(accept)}
              type="button"
              className="foli-styles-new"
              aria-disabled={closed || !entry || undefined}
              aria-describedby={entry ? `${id}-${at}` : undefined}
              title={reason}
              onClick={() => settle(accept)}
            >
              {t(accept ? "Accept" : "Reject")}
            </button>
          ))}
        </div>
      )}
      {entries.length ? (
        <div
          ref={list}
          role="listbox"
          tabIndex={0}
          aria-label={t("Changes")}
          aria-activedescendant={at >= first && at < last ? `${id}-${at}` : undefined}
          className="foli-reviewing-list"
          onKeyDown={onKeyDown}
          onFocus={() => {
            listFocused.current = true;
          }}
          onBlur={() => {
            listFocused.current = false;
          }}
          onScroll={(event) => {
            const { scrollTop: top } = event.currentTarget;
            setView((was) => ({ ...was, top }));
          }}
        >
          <div role="none" style={{ height: first * view.row }} />
          {entries.slice(first, last).map((e, i) => {
            const index = first + i;
            const part = PART_LABELS[e.part];
            return (
              // biome-ignore lint/a11y/useKeyWithClickEvents: the list reads the keys.
              <div
                key={`${keyOf(e)} ${e.from}`}
                id={`${id}-${index}`}
                role="option"
                aria-selected={index === at}
                aria-setsize={entries.length}
                aria-posinset={index + 1}
                tabIndex={-1}
                className="foli-reviewing-entry"
                onClick={() => {
                  select(index, false);
                  go(e);
                }}
              >
                <span className="foli-reviewing-who">
                  {[
                    e.author || t("Unknown author"),
                    e.date?.slice(0, 16).replace("T", " "),
                    part && t(part),
                  ]
                    .filter(Boolean)
                    .join(" · ")}
                </span>
                <span className="foli-reviewing-text" dir="auto">
                  {reviewText(t, editor.state, e)}
                </span>
              </div>
            );
          })}
          <div role="none" style={{ height: (entries.length - last) * view.row }} />
        </div>
      ) : (
        <p>{t("There are no tracked changes in this document.")}</p>
      )}
    </>
  );
}
