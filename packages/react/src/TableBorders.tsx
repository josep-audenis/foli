/**
 * Table Design's Borders group (36.5): Word's pen (line style, weight, color) the Borders menu
 * and the Border Painter draw with, the Border Painter itself, and Table Layout's Cell Margins
 * (Word's Table Options dialog), Draw Table and the Eraser, and the Height and Width boxes (53.6, 53.1).
 */
import {
  type BorderJSON,
  DEFAULT_PEN,
  type Editor,
  named,
  setTableProperties,
  tablePropertiesAt,
  trackState,
} from "@folijs/core";
import { type FormEvent, useEffect, useId, useRef, useState, useSyncExternalStore } from "react";
import { useEditorState } from "./editor.js";
import type { ToolbarCustomProps } from "./FoliToolbar.js";
import { cellAfter, cellOf } from "./followcells.js";
import { toolbarIcons } from "./icons.js";
import { type ToolbarMessage, useT } from "./messages.js";
import { formatLength, type LengthUnit, parseLength } from "./units.js";
import { Field, LengthBox, TriCheck } from "./WordDialogs.js";

/** A message passed on to be shown (`t` shows it): listed by `scripts/toolbar-messages.mjs`. */
const tr = (message: string) => message as ToolbarMessage;

// ---------- the pen ----------

// The pen is the page's, as Word's is the application's; painting is each editor's.
let pen: BorderJSON = DEFAULT_PEN;
const painting = new WeakSet<Editor>();
/** Each editor's one "it ended" callback: a new pen from it is no stop. */
const endings = new WeakMap<Editor, () => void>();
const listeners = new Set<() => void>();
const changed = () => {
  for (const listener of listeners) listener();
};
const subscribe = (listener: () => void) => {
  listeners.add(listener);
  return () => listeners.delete(listener);
};

/** The pen the Borders menu and the Border Painter draw with (Word's: single, ½ pt, automatic). @internal */
export const tablePen = (): BorderJSON => pen;

/** Word's line styles for a cell's edge. */
const STYLES = [
  ["single", "Single line"],
  ["double", "Double line"],
  ["dotted", "Dotted"],
  ["dashed", "Dashed"],
  ["dotDash", "Dot-dash"],
  ["dotDotDash", "Dot-dot-dash"],
  ["triple", "Triple line"],
  ["thick", "Thick line"],
  ["wave", "Wave"],
] as const;
/** Word's weights, eighths of a point, with its names. */
const WEIGHTS = [
  ["2", "0.25 pt"],
  ["4", "0.5 pt"],
  ["6", "0.75 pt"],
  ["8", "1 pt"],
  ["12", "1.5 pt"],
  ["18", "2.25 pt"],
  ["24", "3 pt"],
  ["36", "4.5 pt"],
  ["48", "6 pt"],
] as const;
/** The pen's colors: automatic and Word's standard ones. */
const COLORS = [
  ["auto", "Automatic"],
  ["C00000", "Dark red"],
  ["FF0000", "Red"],
  ["FFC000", "Orange"],
  ["FFFF00", "Yellow"],
  ["92D050", "Light green"],
  ["00B050", "Green"],
  ["00B0F0", "Light blue"],
  ["0070C0", "Blue"],
  ["002060", "Dark blue"],
  ["7030A0", "Purple"],
] as const;

/**
 * Word's pen boxes (Line Style, Line Weight, Pen Color): what the Borders menu and the Border
 * Painter draw with. Choosing one while the Border Painter is off turns it on, as Word's does.
 * @internal `toolbarItems.tablePen` is how apps use it.
 */
export function TablePen({ editor, disabled, tabIndex, ref, onFocus }: ToolbarCustomProps) {
  const t = useT();
  const id = useId();
  const now = useSyncExternalStore(subscribe, tablePen, tablePen);
  const choose = (next: Partial<BorderJSON>) => {
    if (disabled) return;
    pen = { ...pen, ...next };
    changed();
    startPainting(editor);
  };
  const box = (
    key: string,
    label: ToolbarMessage,
    value: string,
    options: readonly (readonly [string | number, string])[],
    set: (value: string) => void,
    first = false,
  ) => (
    <select
      key={key}
      id={`${id}-${key}`}
      className={`foli-toolbar-select foli-table-pen-${key}`}
      ref={first ? ref : undefined}
      tabIndex={first ? tabIndex : -1}
      onFocus={first ? onFocus : undefined}
      aria-label={t(label)}
      aria-disabled={disabled || undefined}
      value={value}
      onChange={(event) => set(event.target.value)}
      // Escape puts the Border Painter down, as in the document.
      onKeyDown={(event) => {
        if (event.key === "Escape" && painting.has(editor)) {
          event.preventDefault();
          event.stopPropagation();
          editor.storyView?.paintBorders?.(null);
        }
      }}
    >
      {options.map(([v, name]) => (
        <option key={v} value={v}>
          {t(name as ToolbarMessage)}
        </option>
      ))}
    </select>
  );
  return (
    <span className="foli-table-pen">
      {box("style", tr("Line Style"), now.style, STYLES, (style) => choose({ style }), true)}
      {box("size", tr("Line Weight"), String(now.size ?? 4), WEIGHTS, (size) =>
        choose({ size: Number(size) }),
      )}
      {box("color", tr("Pen Color"), now.color ?? "auto", COLORS, (color) => choose({ color }))}
    </span>
  );
}

const startPainting = (editor: Editor) => {
  const view = editor.storyView;
  if (!view?.paintBorders) return;
  let ended = endings.get(editor);
  if (!ended) {
    ended = () => {
      painting.delete(editor);
      changed();
    };
    endings.set(editor, ended);
  }
  view.paintBorders(pen, ended);
  painting.add(editor);
  changed();
};

/**
 * Word's Border Painter: a toggle; while on, a press near a cell's edge draws the pen there.
 * Escape, or pressing it again, stops.
 * @internal `toolbarItems.borderPainter` is how apps use it.
 */
export function BorderPainterButton({
  editor,
  disabled,
  tabIndex,
  ref,
  onFocus,
}: ToolbarCustomProps) {
  const t = useT();
  const on = useSyncExternalStore(
    subscribe,
    () => painting.has(editor),
    () => false,
  );
  // A toolbar disabled puts the painter down.
  useEffect(() => {
    if (disabled && painting.has(editor)) editor.storyView?.paintBorders?.(null);
  }, [disabled, editor]);
  return (
    <button
      ref={ref}
      type="button"
      tabIndex={tabIndex}
      onFocus={onFocus}
      className="foli-toolbar-button foli-toolbar-borderPainter"
      aria-pressed={on}
      aria-disabled={disabled || undefined}
      onMouseDown={(event) => event.preventDefault()}
      onKeyDown={(event) => {
        if (event.key === "Escape" && on) {
          event.preventDefault();
          event.stopPropagation();
          editor.storyView?.paintBorders?.(null);
        }
      }}
      onClick={() => {
        if (disabled) return;
        if (on) editor.storyView?.paintBorders?.(null);
        else startPainting(editor);
      }}
    >
      {t("Border Painter")}
    </button>
  );
}

// ---------- Draw Table and Eraser (53.6) ----------

type PenMode = "draw" | "erase";
const modes = new WeakMap<Editor, PenMode>();

/** What the pointer does on the pages now: Draw Table, the Eraser, or neither. @internal */
export const tablePenMode = (editor: Editor): PenMode | null => modes.get(editor) ?? null;
/** Whether `editor` is one on pages (not a header's or a note's), and nothing is tracked. @internal */
export const canDrawTable = (editor: Editor): boolean =>
  !!editor.storyView?.drawTable && trackState(editor.state)?.on !== true;

/** Turns `mode` on until Escape, or off. @internal */
export function toggleTablePen(editor: Editor, mode: PenMode): void {
  const view = editor.storyView;
  if (modes.get(editor) === mode) {
    view?.drawTable?.(null);
    return;
  }
  const ended = () => {
    modes.delete(editor);
    changed();
  };
  if (view?.drawTable?.(mode, ended)) modes.set(editor, mode);
  changed();
}

/** A toggle of what the pointer does on the pages; the keyboard has other ways to the same. */
function PenModeButton({
  editor,
  disabled,
  tabIndex,
  ref,
  onFocus,
  mode,
  label,
}: ToolbarCustomProps & { mode: PenMode; label: ToolbarMessage }) {
  const t = useT();
  const on = useSyncExternalStore(
    subscribe,
    () => modes.get(editor) === mode,
    () => false,
  );
  const off = disabled || !canDrawTable(editor);
  useEffect(() => {
    if (off && modes.get(editor) === mode) editor.storyView?.drawTable?.(null);
  }, [off, editor, mode]);
  const key = mode === "draw" ? "drawTable" : "eraser";
  return (
    <button
      ref={ref}
      type="button"
      tabIndex={tabIndex}
      onFocus={onFocus}
      className={`foli-toolbar-button foli-toolbar-medium foli-toolbar-${key}`}
      aria-pressed={on}
      aria-disabled={off || undefined}
      onMouseDown={(event) => event.preventDefault()}
      onClick={() => {
        if (!off) toggleTablePen(editor, mode);
      }}
    >
      <span className="foli-toolbar-medium-icon" aria-hidden="true">
        {toolbarIcons[key]}
      </span>
      <span className="foli-toolbar-medium-text">{t(label)}</span>
    </button>
  );
}
/** @internal `toolbarItems.drawTable` is how apps use it. */
export const DrawTableButton = (props: ToolbarCustomProps) => (
  <PenModeButton {...props} mode="draw" label={tr("Draw Table")} />
);
/** @internal `toolbarItems.eraser` is how apps use it. */
export const EraserButton = (props: ToolbarCustomProps) => (
  <PenModeButton {...props} mode="erase" label={tr("Eraser")} />
);

// ---------- Cell Size's Height and Width (53.1) ----------

/**
 * Table Layout's Height and Width boxes: the selected rows' height (at least, as Word's box, or
 * the rule they have) and columns' width; blank when they differ. Enter sets, the arrows step a tenth of an
 * inch. @internal
 */
export function TableCellSizeBox({
  editor,
  side,
  ...props
}: ToolbarCustomProps & { side: "height" | "width"; label: ToolbarMessage }) {
  const at = useEditorState(
    (state) => {
      const found = tablePropertiesAt(state);
      return {
        in: found !== null,
        twips: (side === "height" ? found?.rowHeight?.value : found?.columnWidth) ?? null,
        exact: found?.rowHeight?.rule === "exact",
      };
    },
    {
      editor,
      isEqual: (a, b) => a.in === b.in && a.twips === b.twips && a.exact === b.exact,
    },
  );
  // A length typed for a cell someone else deletes is not for the one the caret goes to.
  const [gone, setGone] = useState(0);
  useEffect(() => {
    let was = editor.state;
    return editor.subscribe((state, transactions) => {
      const cell = cellOf(was);
      was = state;
      if (cell !== null && cellAfter(cell, transactions) === null) setGone((n) => n + 1);
    });
  }, [editor]);
  return (
    <LengthBox
      {...props}
      className={`foli-toolbar-table-${side}-box`}
      off={!at.in}
      about={gone}
      twips={at.twips}
      // A row without a height starts at its smallest.
      step={(twips, by) => Math.max(side === "width" ? 144 : 1, (twips ?? 0) + by)}
      onCommit={(twips) =>
        editor.run(
          side === "height"
            ? named(
                "Row height",
                setTableProperties({
                  rowHeight: { value: twips, rule: at.exact ? "exact" : "atLeast" },
                }),
              )
            : named("Column width", setTableProperties({ columnWidth: Math.max(144, twips) })),
        )
      }
    />
  );
}

// ---------- Table Options (Cell Margins) ----------

const SIDES = ["top", "left", "bottom", "right"] as const;
const SIDE_LABELS: Record<(typeof SIDES)[number], ToolbarMessage> = {
  top: tr("Top"),
  left: tr("Left"),
  bottom: tr("Bottom"),
  right: tr("Right"),
};

/**
 * Word's Table Options (Table Layout ▸ Cell Margins, 36.5): the table's default cell margins,
 * the space between cells (Word shows twice what `w:tblCellSpacing` says, its object model's
 * Spacing too: checked with Word 16) and whether it resizes to fit its contents. OK applies what changed, one undo step.
 * @internal
 */
export function TableOptionsDialog({
  editor,
  unit,
  onClose,
}: {
  editor: Editor;
  unit: LengthUnit;
  onClose: (applied: boolean) => void;
}) {
  const t = useT();
  const id = useId();
  const [initial] = useState(() => tablePropertiesAt(editor.state));
  const [shown] = useState(() => ({
    margins: Object.fromEntries(
      SIDES.map((side) => [side, formatLength(initial?.tableMargins[side] ?? 0, unit)]),
    ) as Record<(typeof SIDES)[number], string>,
    spacing: formatLength((initial?.cellSpacing ?? 0) * 2, unit),
  }));
  const [margins, setMargins] = useState(shown.margins);
  const [spacingOn, setSpacingOn] = useState(initial?.cellSpacing != null);
  const [spacing, setSpacing] = useState(shown.spacing);
  const [autoResize, setAutoResize] = useState(initial?.autoResize ?? true);
  const [error, setError] = useState<ToolbarMessage | null>(null);
  const root = useRef<HTMLDivElement>(null);
  useEffect(() => root.current?.querySelector<HTMLElement>("input")?.focus(), []);
  useEffect(() => {
    if (error) root.current?.querySelector<HTMLElement>('[aria-invalid="true"]')?.focus();
  }, [error]);
  if (!initial) return null;

  const apply = (event: FormEvent) => {
    event.preventDefault();
    const change: Parameters<typeof setTableProperties>[0] = {};
    if (SIDES.some((side) => margins[side] !== shown.margins[side])) {
      const next = { ...initial.tableMargins };
      for (const side of SIDES) {
        if (margins[side] === shown.margins[side]) continue;
        const value = parseLength(margins[side], unit);
        if (value === null || value < 0 || value > 31_680) return setError(SIDE_LABELS[side]);
        next[side] = value;
      }
      change.tableMargins = next;
    }
    if (spacingOn !== (initial.cellSpacing != null) || (spacingOn && spacing !== shown.spacing)) {
      if (!spacingOn) change.cellSpacing = null;
      else {
        const value =
          spacing === shown.spacing && initial.cellSpacing
            ? initial.cellSpacing * 2
            : parseLength(spacing, unit);
        if (value === null || value <= 0 || value > 31_680)
          return setError(tr("Spacing between cells"));
        change.cellSpacing = Math.max(Math.round(value / 2), 1);
      }
    }
    if (autoResize !== initial.autoResize) change.autoResize = autoResize;
    if (!Object.keys(change).length) return onClose(false);
    onClose(editor.run(named("Borders", setTableProperties(change))));
  };

  const box = (
    key: string,
    label: ToolbarMessage,
    value: string,
    set: (v: string) => void,
    off = false,
  ) => (
    <Field id={`${id}-${key}`} label={t(label)}>
      <input
        id={`${id}-${key}`}
        type="text"
        inputMode="decimal"
        value={value}
        disabled={off}
        aria-invalid={error === label || undefined}
        aria-describedby={error === label ? `${id}-error` : undefined}
        onChange={(e) => {
          set(e.target.value);
          setError(null);
        }}
      />
    </Field>
  );
  return (
    <div
      ref={root}
      role="dialog"
      aria-label={t("Table Options")}
      className="foli-link-dialog foli-word-dialog foli-table-options-dialog"
      onKeyDown={(event) => {
        if (event.key !== "Escape") return;
        event.preventDefault();
        onClose(false);
      }}
    >
      <form onSubmit={apply} noValidate>
        <div className="foli-dialog-panel">
          <fieldset className="foli-dialog-section">
            <legend>{t("Default cell margins")}</legend>
            {SIDES.map((side) => (
              <div key={side}>
                {box(side, SIDE_LABELS[side], margins[side], (v) =>
                  setMargins({ ...margins, [side]: v }),
                )}
              </div>
            ))}
          </fieldset>
          <fieldset className="foli-dialog-section">
            <legend>{t("Default cell spacing")}</legend>
            <TriCheck
              id={`${id}-spacing-on`}
              label={t("Allow spacing between cells")}
              value={spacingOn}
              onChange={setSpacingOn}
            />
            {box("spacing", tr("Spacing between cells"), spacing, setSpacing, !spacingOn)}
          </fieldset>
          <fieldset className="foli-dialog-section">
            <legend>{t("Options")}</legend>
            <TriCheck
              id={`${id}-auto`}
              label={t("Automatically resize to fit contents")}
              value={autoResize}
              onChange={setAutoResize}
            />
          </fieldset>
        </div>
        <div className="foli-dialog-buttons">
          <button type="submit">{t("OK")}</button>
          <button type="button" onClick={() => onClose(false)}>
            {t("Cancel")}
          </button>
        </div>
        {error && (
          <p id={`${id}-error`} className="foli-link-error" role="alert">
            {t("Check this value: {field}.", { field: t(error) })}
          </p>
        )}
      </form>
    </div>
  );
}
