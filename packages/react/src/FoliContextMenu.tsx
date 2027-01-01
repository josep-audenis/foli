import {
  acceptChange,
  addComment,
  type Command,
  continueNumbering,
  deleteColumns,
  deleteRows,
  deleteTable,
  documentProtection,
  type Editor,
  type EditorState,
  insertColumn,
  insertRow,
  mergeCells,
  openDialog,
  openLinkEditor,
  protectionAllowsInput,
  rejectChange,
  restartNumbering,
  splitCell,
} from "@folijs/core";
import { making, wordContext } from "@folijs/core/internal";
import { type KeyboardEvent, useEffect, useRef, useState } from "react";
import { cutOrCopy, pasteClipboard } from "./clipboard.js";
import { useLang, useMessages } from "./messages.js";
import { fillsParagraphs } from "./protection.js";

/** One entry of the right-click menu. */
export interface ContextMenuItem {
  /** Unique in the menu; also its class, `foli-context-<key>`. */
  readonly key: string;
  /** What it shows (and its name), in English: `messages` translates it. */
  readonly label: string;
  /** What a press does, on the body's editor. */
  readonly run: (editor: Editor) => void;
  /** Whether it can be used now (default: always). Runs when the menu opens. */
  readonly enabled?: ((state: EditorState) => boolean) | undefined;
  /** A line before it, as between Word's groups of entries. */
  readonly separator?: boolean | undefined;
}

/** Every string of the built-in entries, in English; each is its own key in `messages`. */
export const contextMenuMessages = [
  "Document menu",
  "Cut",
  "Copy",
  "Paste",
  "Font…",
  "Paragraph…",
  "Adjust list indents…",
  "Restart at 1",
  "Continue numbering",
  "Set numbering value…",
  "Link…",
  "New comment",
  "Insert row above",
  "Insert row below",
  "Insert column left",
  "Insert column right",
  "Delete rows",
  "Delete columns",
  "Delete table",
  "Merge cells",
  "Split cell",
  "Accept change",
  "Reject change",
] as const;

/** Translations of the menu's strings (`contextMenuMessages`, or an app's own labels). */
export type ContextMenuMessages = Partial<Readonly<Record<string, string>>>;

const inTable = (state: EditorState) => {
  const { $from } = state.selection;
  for (let d = $from.depth; d > 0; d--) if ($from.node(d).type.name === "tableCell") return true;
  return false;
};
const command = (run: Command) => (editor: Editor) => {
  // Repeat (F4) makes it again; `pick` names it.
  making({ repeat: run }, () => editor.run(run));
};
/**
 * Word's right-click entries that Foli has: the clipboard, Font… and Paragraph… (the toolbar's
 * dialogs, so they open only with a toolbar), a link and a comment; in a list its indents and, on
 * a number, where it starts (51.2); in a table its rows, columns and cells; on a tracked change Accept and Reject. Pass a function to
 * `FoliContextMenu`'s `items` to add, drop or reorder them.
 */
export const defaultContextMenuItems: readonly ContextMenuItem[] = [
  {
    key: "cut",
    label: "Cut",
    run: (editor) => cutOrCopy(editor, "cut"),
    enabled: (s) => !s.selection.empty,
  },
  {
    key: "copy",
    label: "Copy",
    run: (editor) => cutOrCopy(editor, "copy"),
    enabled: (s) => !s.selection.empty,
  },
  {
    key: "paste",
    label: "Paste",
    run: (editor) => void pasteClipboard(editor),
    enabled: () => typeof navigator !== "undefined" && !!navigator.clipboard?.read,
  },
  {
    key: "font",
    label: "Font…",
    run: command(openDialog("font")),
    enabled: (s) => openDialog("font")(s),
    separator: true,
  },
  {
    key: "paragraph",
    label: "Paragraph…",
    run: command(openDialog("paragraph")),
    enabled: (s) => openDialog("paragraph")(s),
  },
  {
    key: "listIndents",
    label: "Adjust list indents…",
    run: command(openDialog("listIndents")),
    enabled: (s) => openDialog("listIndents")(s),
    separator: true,
  },
  {
    key: "restartNumbering",
    label: "Restart at 1",
    run: command(restartNumbering()),
    enabled: (s) => restartNumbering()(s),
  },
  {
    key: "continueNumbering",
    label: "Continue numbering",
    run: command(continueNumbering),
    enabled: (s) => continueNumbering(s),
  },
  {
    key: "numberingValue",
    label: "Set numbering value…",
    run: command(openDialog("numberingValue")),
    enabled: (s) => openDialog("numberingValue")(s),
  },
  {
    key: "link",
    label: "Link…",
    run: command(openLinkEditor),
    enabled: (s) => openLinkEditor(s),
    separator: true,
  },
  {
    key: "newComment",
    label: "New comment",
    run: command(addComment("")),
    enabled: (s) => wordContext(s) !== null && addComment("")(s),
  },
  ...(
    [
      ["rowAbove", "Insert row above", insertRow(-1)],
      ["rowBelow", "Insert row below", insertRow(1)],
      ["columnLeft", "Insert column left", insertColumn(-1)],
      ["columnRight", "Insert column right", insertColumn(1)],
      ["deleteRows", "Delete rows", deleteRows],
      ["deleteColumns", "Delete columns", deleteColumns],
      ["deleteTable", "Delete table", deleteTable],
      ["mergeCells", "Merge cells", mergeCells],
      ["splitCell", "Split cell", splitCell],
    ] as const
  ).map(
    ([key, label, run], i): ContextMenuItem => ({
      key,
      label,
      run: command(run),
      enabled: (s) => inTable(s) && run(s),
      separator: i === 0,
    }),
  ),
  {
    key: "acceptChange",
    label: "Accept change",
    run: command(acceptChange),
    enabled: (s) => acceptChange(s),
    separator: true,
  },
  {
    key: "rejectChange",
    label: "Reject change",
    run: command(rejectChange),
    enabled: (s) => rejectChange(s),
  },
];

export interface FoliContextMenuProps {
  editor: Editor;
  /** Where it opens, in viewport px (the pointer, or the caret for the keyboard). */
  at: { x: number; y: number };
  /**
   * Its entries: the built-in ones (default), or a function of them. Only entries that apply
   * now are shown (a table's out of a table, Accept off a change).
   */
  items?:
    | readonly ContextMenuItem[]
    | ((defaults: readonly ContextMenuItem[]) => readonly ContextMenuItem[])
    | undefined;
  messages?: ContextMenuMessages | undefined;
  /** Its accessible name, in English (default "Document menu"). */
  label?: string | undefined;
  /** It closes: a pick (after it ran), Escape, Tab, or the focus leaving it. */
  onClose: () => void;
  /** Gives the document the focus back (before the clipboard entries run, and on Escape). */
  onFocusDocument?: (() => void) | undefined;
  /** Nothing changes the document: only Copy is offered. */
  readOnly?: boolean | undefined;
  /** Only comments change: Copy and New comment are offered. */
  commentOnly?: boolean | undefined;
}

/** What a read-only and a comment-only document offer. */
const READ_ONLY = new Set(["copy"]);
const COMMENT_ONLY = new Set(["copy", "newComment"]);
/** What a protected form offers in a field: text and how it looks, not what is around it. */
const FILLING = new Set(["cut", "copy", "paste", "font", "link"]);
/** And where whole paragraphs are in the field. */
const FILLING_PARAGRAPHS = new Set([
  ...FILLING,
  ..."paragraph listIndents restartNumbering continueNumbering numberingValue".split(" "),
]);

/**
 * Word's right-click menu for the document: a WAI-ARIA menu at the pointer (`.foli-menu`, as the
 * toolbar's), the arrow keys, Home and End to move, Enter to pick, Escape to close. Entries that
 * do not apply now are left out, Word's way.
 */
export function FoliContextMenu({
  editor,
  at,
  items = defaultContextMenuItems,
  messages: ownMessages,
  label = "Document menu",
  onClose,
  onFocusDocument,
  readOnly = false,
  commentOnly = false,
}: FoliContextMenuProps) {
  const messages = useMessages(ownMessages);
  const lang = useLang();
  const t = (label: string) => messages?.[label] ?? label;
  const all = typeof items === "function" ? items(defaultContextMenuItems) : items;
  const state = editor.state;
  // The app's mode and the document's protection: the stricter holds.
  const kind = documentProtection(state)?.kind;
  const allowed =
    readOnly ||
    kind === "readOnly" ||
    (kind === "forms" && (commentOnly || !protectionAllowsInput(state)))
      ? READ_ONLY
      : commentOnly || kind === "comments"
        ? COMMENT_ONLY
        : kind === "forms"
          ? fillsParagraphs(state)
            ? FILLING_PARAGRAPHS
            : FILLING
          : null;
  // Once, when it opens: the dry runs read the document.
  const [shown] = useState(() =>
    all.filter((item) => (!allowed || allowed.has(item.key)) && (item.enabled?.(state) ?? true)),
  );
  const buttons = useRef<(HTMLButtonElement | null)[]>([]);
  const menu = useRef<HTMLDivElement>(null);
  useEffect(() => {
    buttons.current[0]?.focus();
    // Kept inside the window.
    const element = menu.current;
    if (!element) return;
    const box = element.getBoundingClientRect();
    if (box.right > window.innerWidth) element.style.left = `${Math.max(0, at.x - box.width)}px`;
    if (box.bottom > window.innerHeight) element.style.top = `${Math.max(0, at.y - box.height)}px`;
  }, [at]);
  const pick = (item: ContextMenuItem) => {
    onFocusDocument?.();
    making({ name: item.label }, () => item.run(editor));
    onClose();
  };
  const onKeyDown = (event: KeyboardEvent) => {
    const count = shown.length;
    const here = buttons.current.indexOf(event.target as HTMLButtonElement);
    const moves: Record<string, number> = {
      ArrowDown: (here + 1) % count,
      ArrowUp: (here - 1 + count) % count,
      Home: 0,
      End: count - 1,
    };
    const next = moves[event.key];
    event.stopPropagation();
    if (next !== undefined) {
      event.preventDefault();
      buttons.current[next]?.focus();
    } else if (event.key === "Escape") {
      event.preventDefault();
      onFocusDocument?.();
      onClose();
    } else if (event.key === "Tab") onClose();
  };
  if (!shown.length) return null;
  return (
    <div
      ref={menu}
      role="menu"
      lang={lang}
      aria-label={t(label)}
      className="foli-menu foli-context-menu"
      style={{ position: "fixed", left: at.x, top: at.y }}
      onKeyDown={onKeyDown}
      onContextMenu={(event) => event.preventDefault()}
      onBlur={(event) => {
        if (!event.currentTarget.contains(event.relatedTarget as Node | null)) onClose();
      }}
    >
      {shown.map((item, i) => (
        <div key={item.key} role="none">
          {item.separator && i > 0 && <hr className="foli-menu-separator" />}
          <button
            ref={(element) => {
              buttons.current[i] = element;
            }}
            type="button"
            role="menuitem"
            tabIndex={-1}
            className={`foli-menu-item foli-context-${item.key}`}
            onMouseDown={(event) => event.preventDefault()}
            onClick={() => pick(item)}
          >
            {t(item.label)}
          </button>
        </div>
      ))}
    </div>
  );
}
