/**
 * Word's table dialogs (Phase 36): Table Properties, opened by the toolbar as its other built-in
 * dialogs. What the selection shows fills them, a value the selected rows or cells differ in is
 * blank, and OK applies only what was changed, in one transaction (one undo step).
 */
import {
  type Editor,
  type MeasureJSON,
  named,
  setTableProperties,
  type TableProperties,
  type TablePropertiesChange,
  tablePropertiesAt,
  trackState,
} from "@folijs/core";
import { type FormEvent, useEffect, useId, useRef, useState } from "react";
import { type ToolbarMessage, useT } from "./messages.js";
import { formatLength, type LengthUnit, parseLength } from "./units.js";
import { Field, Tabs, TriCheck } from "./WordDialogs.js";

/** A message passed on to be shown (`t` shows it): listed by `scripts/toolbar-messages.mjs`. */
const tr = (message: string) => message as ToolbarMessage;

/** Word's largest measure: 22 inches, in twips. */
const MAX_TWIPS = 31_680;

type Measure = "length" | "percent";

/** A preferred width's box: its text and whether it is a length or a percent. */
function measureText(width: MeasureJSON | null | undefined, unit: LengthUnit): [string, Measure] {
  if (!width) return ["", "length"];
  if (width.type === "pct") return [`${Math.round(width.value / 5) / 10}%`, "percent"];
  return [formatLength(width.value, unit), "length"];
}

/** A width box's value as a measure; null for none, undefined for a value out of range. */
function measureOf(text: string, measure: Measure, unit: LengthUnit): MeasureJSON | undefined {
  if (measure === "percent") {
    const n = Number(text.replace("%", "").replace(",", ".").trim());
    return Number.isFinite(n) && n > 0 && n <= 600
      ? { value: Math.round(n * 50), type: "pct" }
      : undefined;
  }
  const twips = parseLength(text, unit);
  return twips !== null && twips > 0 && twips <= MAX_TWIPS
    ? { value: twips, type: "dxa" }
    : undefined;
}

/** A length box's value in twips (0 to 22 inches); undefined when it is not one. */
function twipsOf(text: string, unit: LengthUnit, min = 0): number | undefined {
  const twips = parseLength(text, unit);
  return twips !== null && twips >= min && twips <= MAX_TWIPS ? twips : undefined;
}

const SIDES = ["top", "bottom", "left", "right"] as const;
const SIDE_LABELS: Record<(typeof SIDES)[number], ToolbarMessage> = {
  top: "Top" as ToolbarMessage,
  bottom: "Bottom" as ToolbarMessage,
  left: "Left" as ToolbarMessage,
  right: "Right" as ToolbarMessage,
};

/**
 * Word's Table Properties dialog (36.3): Table (preferred width, alignment, indent from left;
 * text wrapping shown, a floating table's kept), Row (height and its rule, allow break, repeat as
 * header row), Column (width) and Cell (preferred width, vertical alignment, margins, wrap text).
 * @internal
 */
export function TablePropertiesDialog({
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
  const [initial] = useState(() => tablePropertiesAt(editor.state) as TableProperties);
  // Columns do not change while tracking (Foli does not record them).
  const [fixed] = useState(() => !setTableProperties({ columnWidth: 1440 })(editor.state));
  const [tracked] = useState(() => trackState(editor.state)?.on === true);
  // What each box showed: a box left as it was changes nothing (its text rounds the value).
  const [shown] = useState(() => ({
    tableWidth: measureText(initial.width, unit),
    indent: formatLength(initial.indent, unit),
    height: initial.rowHeight ? formatLength(initial.rowHeight.value, unit) : "",
    columnWidth: initial.columnWidth === undefined ? "" : formatLength(initial.columnWidth, unit),
    cellWidth: measureText(initial.cellWidth, unit),
    // The cells' own margins, a side they do not set the table's (as Word fills them).
    margins: Object.fromEntries(
      SIDES.map((side) => {
        const v = initial.cellMargins?.[side] ?? initial.tableMargins[side];
        return [side, initial.cellMargins === undefined ? "" : formatLength(v, unit)];
      }),
    ) as Record<(typeof SIDES)[number], string>,
  }));
  const [tab, setTab] = useState("table");
  const [tableWidthOn, setTableWidthOn] = useState(initial.width !== null);
  const [tableWidth, setTableWidth] = useState(shown.tableWidth);
  const [justification, setJustification] = useState(initial.justification);
  const [indent, setIndent] = useState(shown.indent);
  const [heightOn, setHeightOn] = useState(
    initial.rowHeight === undefined ? null : initial.rowHeight !== null,
  );
  const [height, setHeight] = useState(shown.height);
  const [rule, setRule] = useState(initial.rowHeight?.rule ?? "atLeast");
  const [allowBreak, setAllowBreak] = useState(initial.allowBreak);
  const [header, setHeader] = useState(initial.header);
  const [columnWidth, setColumnWidth] = useState(shown.columnWidth);
  const [cellWidthOn, setCellWidthOn] = useState(
    initial.cellWidth === undefined ? null : initial.cellWidth !== null,
  );
  const [cellWidth, setCellWidth] = useState(shown.cellWidth);
  const [verticalAlign, setVerticalAlign] = useState(initial.verticalAlign);
  const [sameMargins, setSameMargins] = useState(
    initial.cellMargins === undefined ? null : initial.cellMargins === null,
  );
  const [margins, setMargins] = useState(shown.margins);
  const [wrapText, setWrapText] = useState(initial.wrapText);
  const [error, setError] = useState<ToolbarMessage | null>(null);
  const root = useRef<HTMLDivElement>(null);
  // The focus goes to the first field, as the other dialogs'.
  useEffect(() => root.current?.querySelector<HTMLElement>("input, select")?.focus(), []);
  // A value refused: the focus goes to its field, on its tab.
  useEffect(() => {
    if (error) root.current?.querySelector<HTMLElement>('[aria-invalid="true"]')?.focus();
  }, [error]);

  const apply = (event: FormEvent) => {
    event.preventDefault();
    const change: TablePropertiesChange = {};
    const fail = (field: string, where: string) => {
      setTab(where);
      setError(field as ToolbarMessage);
    };
    // Table
    const widthAsShown =
      tableWidthOn === (initial.width !== null) &&
      tableWidth[0] === shown.tableWidth[0] &&
      tableWidth[1] === shown.tableWidth[1];
    if (!widthAsShown) {
      const width = tableWidthOn ? measureOf(tableWidth[0], tableWidth[1], unit) : null;
      if (width === undefined) return fail("Preferred width", "table");
      change.width = width;
    }
    if (justification !== initial.justification) change.justification = justification;
    if (indent !== shown.indent) {
      const value = parseLength(indent, unit);
      if (value === null || Math.abs(value) > MAX_TWIPS) return fail("Indent from left", "table");
      change.indent = value;
    }
    // Row
    if (heightOn !== null) {
      const asShown =
        heightOn === (initial.rowHeight !== null) &&
        height === shown.height &&
        rule === (initial.rowHeight?.rule ?? "atLeast");
      if (!asShown) {
        if (!heightOn) change.rowHeight = null;
        else {
          const value =
            height === shown.height && initial.rowHeight
              ? initial.rowHeight.value
              : twipsOf(height, unit, 1);
          if (value === undefined) return fail("Specify height", "row");
          change.rowHeight = { value, rule };
        }
      }
    }
    if (allowBreak !== undefined && allowBreak !== initial.allowBreak)
      change.allowBreak = allowBreak;
    if (header !== undefined && header !== initial.header) change.header = header;
    // Column
    if (columnWidth.trim() && columnWidth !== shown.columnWidth) {
      const value = twipsOf(columnWidth, unit, 144);
      if (value === undefined) return fail("Column width", "column");
      change.columnWidth = value;
    }
    // Cell
    if (cellWidthOn !== null) {
      const asShown =
        cellWidthOn === (initial.cellWidth !== null) &&
        cellWidth[0] === shown.cellWidth[0] &&
        cellWidth[1] === shown.cellWidth[1];
      if (!asShown) {
        const next = cellWidthOn ? measureOf(cellWidth[0], cellWidth[1], unit) : null;
        if (next === undefined) return fail("Cell width", "cell");
        change.cellWidth = next;
      }
    }
    if (verticalAlign !== undefined && verticalAlign !== initial.verticalAlign)
      change.verticalAlign = verticalAlign;
    if (sameMargins !== null) {
      const asShown =
        sameMargins === (initial.cellMargins === null) &&
        SIDES.every((side) => margins[side] === shown.margins[side]);
      if (!asShown) {
        if (sameMargins) change.cellMargins = null;
        else {
          const next: Partial<Record<(typeof SIDES)[number], number>> = {};
          for (const side of SIDES) {
            const value =
              margins[side] === shown.margins[side]
                ? (initial.cellMargins?.[side] ?? initial.tableMargins[side])
                : twipsOf(margins[side], unit);
            if (value === undefined) return fail(SIDE_LABELS[side], "cell");
            next[side] = value;
          }
          change.cellMargins = next;
        }
      }
    }
    if (wrapText !== undefined && wrapText !== initial.wrapText) change.wrapText = wrapText;
    if (!Object.keys(change).length) return onClose(false);
    onClose(editor.run(named("Table Properties", setTableProperties(change))));
  };

  const check = (
    key: string,
    label: ToolbarMessage,
    value: boolean | null | undefined,
    set: (v: boolean) => void,
  ) => <TriCheck id={`${id}-${key}`} label={t(label)} value={value ?? null} onChange={set} />;
  const box = (
    key: string,
    label: ToolbarMessage,
    value: string,
    set: (v: string) => void,
    disabled = false,
  ) => (
    <Field id={`${id}-${key}`} label={t(label)}>
      <input
        id={`${id}-${key}`}
        type="text"
        inputMode="decimal"
        value={value}
        disabled={disabled}
        aria-invalid={error === label || undefined}
        aria-describedby={error === label ? `${id}-error` : undefined}
        onChange={(e) => {
          set(e.target.value);
          setError(null);
        }}
      />
    </Field>
  );
  const measureIn = (
    key: string,
    value: [string, Measure],
    set: (v: [string, Measure]) => void,
  ) => (
    <Field id={`${id}-${key}-in`} label={t("Measure in")}>
      <select
        id={`${id}-${key}-in`}
        value={value[1]}
        onChange={(e) => {
          // The box's value in the other measure, against the grid's width (as Word converts it).
          const next = e.target.value as Measure;
          const now = measureOf(value[0], value[1], unit);
          const total = initial.gridWidth || 1;
          const twips = now ? (now.type === "pct" ? (now.value / 5000) * total : now.value) : 0;
          set([
            !now
              ? ""
              : next === "percent"
                ? `${Math.round((twips / total) * 1000) / 10}%`
                : formatLength(twips, unit),
            next,
          ]);
        }}
      >
        <option value="length">{unit === "in" ? t("Inches") : t("Centimeters")}</option>
        <option value="percent">{t("Percent")}</option>
      </select>
    </Field>
  );
  const radios = <V extends string>(
    key: string,
    legend: ToolbarMessage,
    options: readonly (readonly [V, ToolbarMessage])[],
    value: V | undefined,
    set: (v: V) => void,
  ) => (
    <fieldset className="foli-dialog-section">
      <legend>{t(legend)}</legend>
      {options.map(([v, label]) => (
        <div key={v} className="foli-setup-field foli-setup-check">
          <input
            id={`${id}-${key}-${v}`}
            type="radio"
            name={`${id}-${key}`}
            checked={value === v}
            onChange={() => set(v)}
          />
          <label htmlFor={`${id}-${key}-${v}`}>{t(label)}</label>
        </div>
      ))}
    </fieldset>
  );

  const tabs = [
    {
      key: "table",
      label: t("Table"),
      content: (
        <>
          <fieldset className="foli-dialog-section">
            <legend>{t("Size")}</legend>
            {check("table-width-on", tr("Preferred width"), tableWidthOn, setTableWidthOn)}
            {box(
              "table-width",
              "Preferred width",
              tableWidth[0],
              (v) => setTableWidth([v, tableWidth[1]]),
              !tableWidthOn,
            )}
            {measureIn("table-width", tableWidth, setTableWidth)}
          </fieldset>
          {radios(
            "justification",
            "Alignment",
            [
              ["left", "Left"],
              ["center", "Center"],
              ["right", "Right"],
            ] as const,
            justification,
            setJustification,
          )}
          {box("indent", tr("Indent from left"), indent, setIndent, justification !== "left")}
          <fieldset className="foli-dialog-section" disabled>
            <legend>{t("Text wrapping")}</legend>
            {(
              [
                ["none", "None"],
                ["around", "Around"],
              ] as const
            ).map(([v, label]) => (
              <div key={v} className="foli-setup-field foli-setup-check">
                <input
                  id={`${id}-wrapping-${v}`}
                  type="radio"
                  name={`${id}-wrapping`}
                  checked={initial.wrapping === v}
                  readOnly
                />
                <label htmlFor={`${id}-wrapping-${v}`}>{t(label)}</label>
              </div>
            ))}
          </fieldset>
        </>
      ),
    },
    {
      key: "row",
      label: t("Row"),
      content: (
        <>
          <fieldset className="foli-dialog-section">
            <legend>{t("Size")}</legend>
            {check("height-on", tr("Specify height"), heightOn, setHeightOn)}
            {box("height", tr("Specify height"), height, setHeight, heightOn !== true)}
            <Field id={`${id}-rule`} label={t("Row height is")}>
              <select
                id={`${id}-rule`}
                value={rule}
                disabled={heightOn !== true}
                onChange={(e) => setRule(e.target.value as "atLeast" | "exact")}
              >
                <option value="atLeast">{t("At least")}</option>
                <option value="exact">{t("Exactly")}</option>
              </select>
            </Field>
          </fieldset>
          <fieldset className="foli-dialog-section">
            <legend>{t("Options")}</legend>
            {check("break", tr("Allow row to break across pages"), allowBreak, setAllowBreak)}
            {check("header", tr("Repeat as header row at the top of each page"), header, setHeader)}
          </fieldset>
        </>
      ),
    },
    {
      key: "column",
      label: t("Column"),
      content: (
        <fieldset className="foli-dialog-section">
          <legend>{t("Size")}</legend>
          {box("column-width", "Column width", columnWidth, setColumnWidth, fixed)}
          {tracked && (
            <p className="foli-dialog-note">
              {t("Column widths do not change while changes are tracked.")}
            </p>
          )}
        </fieldset>
      ),
    },
    {
      key: "cell",
      label: t("Cell"),
      content: (
        <>
          <fieldset className="foli-dialog-section">
            <legend>{t("Size")}</legend>
            {check("cell-width-on", tr("Cell width"), cellWidthOn, setCellWidthOn)}
            {box(
              "cell-width",
              "Cell width",
              cellWidth[0],
              (v) => setCellWidth([v, cellWidth[1]]),
              cellWidthOn !== true,
            )}
            {measureIn("cell-width", cellWidth, setCellWidth)}
          </fieldset>
          {radios(
            "valign",
            tr("Vertical alignment"),
            [
              ["top", "Top"],
              ["center", "Center"],
              ["bottom", "Bottom"],
            ] as const,
            verticalAlign,
            setVerticalAlign,
          )}
          <fieldset className="foli-dialog-section">
            <legend>{t("Cell margins")}</legend>
            {check("same", tr("Same as the whole table"), sameMargins, (same) => {
              setSameMargins(same);
              // Word's boxes show the table's margins to start from.
              if (!same && SIDES.every((side) => !margins[side]))
                setMargins(
                  Object.fromEntries(
                    SIDES.map((side) => [side, formatLength(initial.tableMargins[side], unit)]),
                  ) as Record<(typeof SIDES)[number], string>,
                );
            })}
            {SIDES.map((side) => (
              <div key={side}>
                {box(
                  `margin-${side}`,
                  SIDE_LABELS[side],
                  margins[side] ?? "",
                  (v) => setMargins({ ...margins, [side]: v }),
                  sameMargins !== false,
                )}
              </div>
            ))}
            {check("wrap", "Wrap text", wrapText, setWrapText)}
          </fieldset>
        </>
      ),
    },
  ];

  return (
    <div
      ref={root}
      role="dialog"
      aria-label={t("Table Properties")}
      className="foli-link-dialog foli-word-dialog foli-table-properties-dialog"
      onKeyDown={(event) => {
        if (event.key !== "Escape") return;
        event.preventDefault();
        onClose(false);
      }}
    >
      <form onSubmit={apply} noValidate>
        <Tabs id={id} tabs={tabs} selected={tab} onSelect={setTab} />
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
