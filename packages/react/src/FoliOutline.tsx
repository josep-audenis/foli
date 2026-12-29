import {
  changeOutlineLevel,
  demoteToBodyText,
  type Editor,
  type EditorState,
  moveOutlineItem,
  type Node,
  named,
  type OutlineItem,
  outlineItems,
  TextSelection,
  trackState,
} from "@folijs/core";
import { type KeyboardEvent, useEffect, useId, useRef, useState } from "react";
import { useEditorOrContext, useEditorState, useIsomorphicLayoutEffect } from "./editor.js";
import { useLang, useMessages } from "./messages.js";

/** Every string the outline shows, in English; each is its own key in `messages`. */
export const outlineMessages = [
  "Outline",
  "Outlining",
  "Promote",
  "Demote",
  "Demote to Body Text",
  "Move Up",
  "Move Down",
  "Expand",
  "Collapse",
  "Show Level",
  "All Levels",
  "Level {level}",
  "Table",
  "Footnotes and endnotes do not move while changes are tracked.",
] as const;

/** Translations of the outline's strings, by their English text (`outlineMessages`). */
export type OutlineMessages = Partial<Readonly<Record<(typeof outlineMessages)[number], string>>>;

export interface FoliOutlineProps {
  /** Default: the editor of the nearest `FoliEditorProvider`. */
  editor?: Editor | undefined;
  /** The outline is read, not changed (a read-only or comment-only editor). */
  readOnly?: boolean | undefined;
  messages?: OutlineMessages | undefined;
  className?: string | undefined;
}

const itemsOf = (state: EditorState) => outlineItems(state);
const selectionOf = (state: EditorState) => state.selection.from;

/** An item's depth in the tree: a heading's level, body text one below the heading before it. */
function depths(items: readonly OutlineItem[]): number[] {
  let heading = 0;
  return items.map((item) => {
    if (item.level !== null) heading = item.level;
    return item.level ?? heading + 1;
  });
}

/**
 * Word's Outline view (37.5): the body's paragraphs as a tree, each heading over what it holds,
 * body text under the heading before it. Collapse and expand a heading, show the levels up to
 * one; Promote and Demote (Heading 1 to 9, or the outline level), Demote to Body Text, Move Up and
 * Move Down with what a heading holds (core's `changeOutlineLevel`, `demoteToBodyText`,
 * `moveOutlineItem`: one undo step each). An item picked puts the editor's caret in it. Keys as
 * Word's: Alt+Shift+Left and Right promote and demote, Alt+Shift+Up and Down move, Alt+Shift+Plus
 * and Minus expand and collapse; the tree's own: Up, Down, Home, End, Left and Right.
 */
export function FoliOutline({
  editor: given,
  readOnly = false,
  messages: ownMessages,
  className,
}: FoliOutlineProps) {
  const messages = useMessages(ownMessages);
  const lang = useLang();
  const editor = useEditorOrContext(given, "FoliOutline");
  const t = (message: (typeof outlineMessages)[number], values?: Record<string, number>) => {
    const text = messages?.[message] ?? message;
    return values
      ? text.replace(/\{(\w+)\}/g, (all, name: string) => String(values[name] ?? all))
      : text;
  };
  const items = useEditorState(itemsOf, { editor });
  const from = useEditorState(selectionOf, { editor });
  const id = useId();
  const tree = useRef<HTMLDivElement>(null);
  // Items keyed by their block: one moved stays the same element (and keeps the focus).
  const keys = useRef(new WeakMap<Node, number>());
  const keyOf = (node: Node) => {
    let key = keys.current.get(node);
    if (key === undefined) {
      key = ++lastKey.current;
      keys.current.set(node, key);
    }
    return key;
  };
  const lastKey = useRef(0);
  // The tree had the focus when its keys changed the document: its current item takes it again.
  const hadFocus = useRef(false);
  // Collapsed headings by their node: a heading moved keeps it (one changed, a new node, opens).
  const [collapsed, setCollapsed] = useState<ReadonlySet<Node>>(new Set());
  const isCollapsed = (i: number) => {
    const node = items[i]?.node;
    return node !== undefined && collapsed.has(node);
  };
  const [shownLevel, setShownLevel] = useState(10);
  const level = depths(items);
  // The item the caret is in: the tree's current one.
  let current = 0;
  items.forEach((item, i) => {
    if (item.pos < from) current = i;
  });
  /** Whether item `i` holds the ones after it (a heading over deeper items). */
  const holds = (i: number) =>
    items[i]?.level !== null && i + 1 < items.length && (level[i + 1] ?? 0) > (level[i] ?? 0);
  const shown = items.map(() => true);
  for (let i = 0; i < items.length; i++) {
    const depth = level[i] ?? 0;
    if (depth > shownLevel || (items[i]?.level === null && shownLevel < 10)) shown[i] = false;
    if (!isCollapsed(i) || !holds(i)) continue;
    for (let j = i + 1; j < items.length && (level[j] ?? 0) > depth; j++) shown[j] = false;
  }
  const visible = items.map((_, i) => i).filter((i) => shown[i]);
  /** Where each block is first in the outline. */
  const firstAt = new Map<Node, number>();
  items.forEach((item, i) => {
    if (!firstAt.has(item.node)) firstAt.set(item.node, i);
  });
  // The caret's item hidden in a collapsed heading: the heading shown before it, else the first.
  let active = current;
  while (active > 0 && !shown[active]) active--;
  if (!shown[active]) active = visible[0] ?? 0;
  /** Whether item `i`'s children show (a heading collapsed, or deeper than Show Level, does not). */
  const expanded = (i: number) =>
    holds(i) && !isCollapsed(i) && items[i + 1] !== undefined && shown[i + 1] === true;

  /** Puts the caret in item `i` (the editor's selection; the focus stays in the tree). */
  const pick = (i: number) => {
    const item = items[i];
    if (!item) return;
    const { state } = editor;
    const pos = Math.min(item.pos + 1, state.doc.content.size);
    editor.dispatch(state.tr.setSelection(TextSelection.near(state.doc.resolve(pos))));
  };
  // The focus follows the current item while the tree has it.
  useIsomorphicLayoutEffect(() => {
    const list = tree.current;
    const focused = list?.contains(list.ownerDocument.activeElement);
    if (!list || (!focused && !hadFocus.current)) return;
    hadFocus.current = false;
    list.querySelector<HTMLElement>(`[data-index="${active}"]`)?.focus();
  });
  const toggle = (i: number, open?: boolean) => {
    const node = items[i]?.node;
    if (node === undefined || !holds(i)) return;
    // Opened under Show Level: what it holds shows whatever its level.
    if (open ?? !expanded(i)) setShownLevel(10);
    setCollapsed((now) => {
      const next = new Set(now);
      if (open ?? !expanded(i)) next.delete(node);
      else next.add(node);
      return next;
    });
  };
  const run = (command: Parameters<Editor["run"]>[0]) =>
    !readOnly && editor.run(named("Outline", command));
  const can = (command: Parameters<Editor["run"]>[0]) => !readOnly && editor.can(command);
  const onKeyDown = (event: KeyboardEvent) => {
    // Until what the key does has been drawn (synchronously, in the layout effect above).
    hadFocus.current = true;
    setTimeout(() => {
      hadFocus.current = false;
    });
    const at = visible.indexOf(active);
    // Undo and redo, as in the document (its view is not there in the outline).
    const mod = event.ctrlKey || event.metaKey;
    if (mod && !event.altKey && !readOnly) {
      const key = event.key.toLowerCase();
      const redo = key === "y" || (key === "z" && event.shiftKey);
      if (key === "z" || redo) {
        event.preventDefault();
        if (redo) editor.commands.redo();
        else editor.commands.undo();
        return;
      }
    }
    // Plus and Minus by where they are on the keyboard (Alt+Shift changes what they type).
    const plus = ["Equal", "NumpadAdd"].includes(event.code);
    const minus = ["Minus", "NumpadSubtract"].includes(event.code);
    const word = event.altKey && event.shiftKey && !event.ctrlKey && !event.metaKey;
    // By the key's name in lower case (the arrows' and Plus's and Minus's).
    const keys: Record<string, () => void> = word
      ? {
          arrowleft: () => run(changeOutlineLevel(-1)),
          arrowright: () => run(changeOutlineLevel(1)),
          arrowup: () => run(moveOutlineItem(-1)),
          arrowdown: () => run(moveOutlineItem(1)),
          ...(plus ? { [event.key.toLowerCase()]: () => toggle(active, true) } : {}),
          ...(minus ? { [event.key.toLowerCase()]: () => toggle(active, false) } : {}),
        }
      : event.altKey || event.ctrlKey || event.metaKey
        ? {}
        : {
            arrowup: () => pick(visible[Math.max(0, at - 1)] ?? active),
            arrowdown: () => pick(visible[Math.min(visible.length - 1, at + 1)] ?? active),
            home: () => pick(visible[0] ?? 0),
            end: () => pick(visible[visible.length - 1] ?? 0),
            arrowright: () => {
              if (holds(active) && !expanded(active)) toggle(active, true);
              else if (holds(active)) pick(visible[at + 1] ?? active);
            },
            arrowleft: () => {
              if (expanded(active)) toggle(active, false);
              else {
                // To the heading it is under.
                const depth = level[active] ?? 0;
                for (let j = active - 1; j >= 0; j--)
                  if ((level[j] ?? 0) < depth && shown[j]) return pick(j);
              }
            },
          };
    const act = keys[event.key.toLowerCase()];
    if (!act) return;
    event.preventDefault();
    act();
  };
  // Why Move Up and Down are off for a heading holding a note's reference, while tracking (core's
  // `moveOutlineItem` refuses it: both ends would hold the reference).
  const noteHeld = (() => {
    if (!trackState(editor.state)?.on) return false;
    const depth = level[active] ?? 0;
    for (let j = active; j < items.length && (j === active || (level[j] ?? 0) > depth); j++) {
      let found = false;
      items[j]?.node.descendants((node) => {
        found ||= node.type.name === "noteReference";
        return !found;
      });
      if (found) return true;
    }
    return false;
  })();
  const NOTE_HELD = "Footnotes and endnotes do not move while changes are tracked." as const;
  const button = (
    label: (typeof outlineMessages)[number],
    onClick: () => void,
    can = true,
    why?: (typeof outlineMessages)[number],
  ) => (
    <button
      type="button"
      className="foli-outline-view-button"
      aria-disabled={!can}
      title={!can && why ? t(why) : undefined}
      onClick={() => {
        if (can) onClick();
      }}
    >
      {t(label)}
    </button>
  );
  return (
    <section
      aria-labelledby={`${id}-label`}
      lang={lang}
      className={className ? `foli-outline-view ${className}` : "foli-outline-view"}
    >
      <div role="toolbar" aria-label={t("Outlining")} className="foli-outline-view-toolbar">
        <span id={`${id}-label`} className="foli-outline-view-title">
          {t("Outline")}
        </span>
        {button("Promote", () => run(changeOutlineLevel(-1)), can(changeOutlineLevel(-1)))}
        {button("Demote", () => run(changeOutlineLevel(1)), can(changeOutlineLevel(1)))}
        {button("Demote to Body Text", () => run(demoteToBodyText), can(demoteToBodyText))}
        {button(
          "Move Up",
          () => run(moveOutlineItem(-1)),
          can(moveOutlineItem(-1)),
          noteHeld ? NOTE_HELD : undefined,
        )}
        {button(
          "Move Down",
          () => run(moveOutlineItem(1)),
          can(moveOutlineItem(1)),
          noteHeld ? NOTE_HELD : undefined,
        )}
        {button("Expand", () => toggle(active, true), holds(active) && !expanded(active))}
        {button("Collapse", () => toggle(active, false), expanded(active))}
        <label className="foli-outline-view-level">
          {t("Show Level")}{" "}
          <select
            value={shownLevel}
            onChange={(event) => setShownLevel(Number(event.target.value))}
          >
            <option value={10}>{t("All Levels")}</option>
            {[1, 2, 3, 4, 5, 6, 7, 8, 9].map((n) => (
              <option key={n} value={n}>
                {t("Level {level}", { level: n })}
              </option>
            ))}
          </select>
        </label>
      </div>
      <div
        ref={tree}
        role="tree"
        aria-labelledby={`${id}-label`}
        className="foli-outline-view-tree"
      >
        {visible.map((i) => {
          const item = items[i] as OutlineItem;
          const open = holds(i) ? expanded(i) : undefined;
          return (
            // biome-ignore lint/a11y/useKeyWithClickEvents: the tree's keys are on each item (onKeyDown).
            <div
              // The block's key; its position where one block shows twice (never two the same).
              key={
                keys.current.get(item.node) === undefined || firstAt.get(item.node) === i
                  ? keyOf(item.node)
                  : `at${item.pos}`
              }
              data-index={i}
              role="treeitem"
              aria-level={level[i]}
              aria-expanded={open}
              aria-selected={i === active}
              tabIndex={i === active ? 0 : -1}
              className={
                item.level === null ? "foli-outline-view-body" : "foli-outline-view-heading"
              }
              style={{ paddingInlineStart: `${((level[i] ?? 1) - 1) * 1.5 + 1.5}em` }}
              onClick={() => pick(i)}
              onKeyDown={onKeyDown}
            >
              <span
                aria-hidden="true"
                className="foli-outline-view-symbol"
                onClick={(event) => {
                  event.stopPropagation();
                  toggle(i);
                }}
              >
                {open === undefined ? (item.level === null ? "◦" : "–") : open ? "⊖" : "⊕"}
              </span>
              {item.table ? `[${t("Table")}]` : item.text || " "}
            </div>
          );
        })}
      </div>
    </section>
  );
}
