import {
  changeOutlineLevel,
  demoteToBodyText,
  type Editor,
  type EditorState,
  moveOutlineItem,
  type OutlineItem,
  outlineItems,
  TextSelection,
} from "@folijs/core";
import { type KeyboardEvent, useEffect, useId, useRef, useState } from "react";
import { useEditorOrContext, useEditorState } from "./editor.js";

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
  messages,
  className,
}: FoliOutlineProps) {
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
  const [collapsed, setCollapsed] = useState<ReadonlySet<number>>(new Set());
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
  // shortcut: collapsed headings are kept by position: one moved or edited above them may open or
  // close another; keep them by the node's identity if that matters.
  const shown = items.map(() => true);
  for (let i = 0; i < items.length; i++) {
    const depth = level[i] ?? 0;
    if (depth > shownLevel || (items[i]?.level === null && shownLevel < 10)) shown[i] = false;
    if (!collapsed.has(items[i]?.pos ?? -1) || !holds(i)) continue;
    for (let j = i + 1; j < items.length && (level[j] ?? 0) > depth; j++) shown[j] = false;
  }
  const visible = items.map((_, i) => i).filter((i) => shown[i]);
  // The caret's item hidden in a collapsed heading: the heading is the tree's current one.
  let active = current;
  while (active > 0 && !shown[active]) active--;

  /** Puts the caret in item `i` (the editor's selection; the focus stays in the tree). */
  const pick = (i: number) => {
    const item = items[i];
    if (!item) return;
    const { state } = editor;
    const pos = Math.min(item.pos + 1, state.doc.content.size);
    editor.dispatch(state.tr.setSelection(TextSelection.near(state.doc.resolve(pos))));
  };
  // The focus follows the current item while the tree has it.
  useEffect(() => {
    const list = tree.current;
    if (!list?.contains(list.ownerDocument.activeElement)) return;
    list.querySelector<HTMLElement>(`[data-index="${active}"]`)?.focus();
  });
  const toggle = (i: number, open?: boolean) => {
    const pos = items[i]?.pos;
    if (pos === undefined || !holds(i)) return;
    setCollapsed((now) => {
      const next = new Set(now);
      if (open ?? next.has(pos)) next.delete(pos);
      else next.add(pos);
      return next;
    });
  };
  const run = (command: Parameters<Editor["run"]>[0]) => !readOnly && editor.run(command);
  const can = (command: Parameters<Editor["run"]>[0]) => !readOnly && editor.can(command);
  const onKeyDown = (event: KeyboardEvent) => {
    const at = visible.indexOf(active);
    const word = event.altKey && event.shiftKey && !event.ctrlKey && !event.metaKey;
    // By the key's name in lower case (the arrows' and Plus's and Minus's).
    const keys: Record<string, () => void> = word
      ? {
          arrowleft: () => run(changeOutlineLevel(-1)),
          arrowright: () => run(changeOutlineLevel(1)),
          arrowup: () => run(moveOutlineItem(-1)),
          arrowdown: () => run(moveOutlineItem(1)),
          "+": () => toggle(active, true),
          "=": () => toggle(active, true),
          "-": () => toggle(active, false),
          _: () => toggle(active, false),
        }
      : event.altKey || event.ctrlKey || event.metaKey
        ? {}
        : {
            arrowup: () => pick(visible[Math.max(0, at - 1)] ?? active),
            arrowdown: () => pick(visible[Math.min(visible.length - 1, at + 1)] ?? active),
            home: () => pick(visible[0] ?? 0),
            end: () => pick(visible[visible.length - 1] ?? 0),
            arrowright: () => {
              if (holds(active) && collapsed.has(items[active]?.pos ?? -1)) toggle(active, true);
              else if (holds(active)) pick(visible[at + 1] ?? active);
            },
            arrowleft: () => {
              if (holds(active) && !collapsed.has(items[active]?.pos ?? -1)) toggle(active, false);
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
  const button = (label: (typeof outlineMessages)[number], onClick: () => void, can = true) => (
    <button
      type="button"
      className="foli-outline-button"
      aria-disabled={!can}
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
      className={className ? `foli-outline ${className}` : "foli-outline"}
    >
      <div role="toolbar" aria-label={t("Outlining")} className="foli-outline-toolbar">
        <span id={`${id}-label`} className="foli-outline-title">
          {t("Outline")}
        </span>
        {button("Promote", () => run(changeOutlineLevel(-1)), can(changeOutlineLevel(-1)))}
        {button("Demote", () => run(changeOutlineLevel(1)), can(changeOutlineLevel(1)))}
        {button("Demote to Body Text", () => run(demoteToBodyText), can(demoteToBodyText))}
        {button("Move Up", () => run(moveOutlineItem(-1)), can(moveOutlineItem(-1)))}
        {button("Move Down", () => run(moveOutlineItem(1)), can(moveOutlineItem(1)))}
        {button("Expand", () => toggle(active, true), holds(active))}
        {button("Collapse", () => toggle(active, false), holds(active))}
        <label className="foli-outline-level">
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
      <div ref={tree} role="tree" aria-labelledby={`${id}-label`} className="foli-outline-tree">
        {visible.map((i, n) => {
          const item = items[i] as OutlineItem;
          const open = holds(i) ? !collapsed.has(item.pos) : undefined;
          return (
            // biome-ignore lint/a11y/useKeyWithClickEvents: the tree's keys are on each item (onKeyDown).
            <div
              key={item.pos}
              data-index={i}
              role="treeitem"
              aria-level={level[i]}
              aria-setsize={visible.length}
              aria-posinset={n + 1}
              aria-expanded={open}
              aria-selected={i === active}
              tabIndex={i === active ? 0 : -1}
              className={item.level === null ? "foli-outline-body" : "foli-outline-heading"}
              style={{ paddingInlineStart: `${((level[i] ?? 1) - 1) * 1.5 + 1.5}em` }}
              onClick={() => pick(i)}
              onKeyDown={onKeyDown}
            >
              <span
                aria-hidden="true"
                className="foli-outline-symbol"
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
