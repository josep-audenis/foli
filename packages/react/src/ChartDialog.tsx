/**
 * Word's Edit Data for a chart (Chart Design ▸ Edit Data, 45.4, ADR-0025): its categories by its
 * series as a grid, rows and series added and removed, a spreadsheet's cells pasted as
 * tab-separated text, and its title. A chart whose data Foli does not edit says why; its title
 * is still edited.
 */
import {
  type ChartLock,
  chartData,
  chartDataProblem,
  type Editor,
  named,
  selectedObject,
  setChartData,
  setChartTitle,
} from "@folijs/core";
import {
  type ClipboardEvent,
  type FormEvent,
  type KeyboardEvent,
  useEffect,
  useId,
  useRef,
  useState,
} from "react";
import { type ToolbarMessage, useT } from "./messages.js";
import { Field, TriCheck } from "./WordDialogs.js";

/** A message passed on to be shown (`t` shows it): listed by `scripts/toolbar-messages.mjs`. */
const tr = (message: string) => message as ToolbarMessage;

const LOCKS: Record<ChartLock, ToolbarMessage> = {
  linked: tr("This chart's data is in a linked workbook: only its title is edited here."),
  cache: tr("This chart has no workbook of its own: only its title is edited here."),
  ranges: tr(
    "This chart's data is not laid out as Word lays it out: only its title is edited here.",
  ),
  kind: tr("Foli does not draw this kind of chart: only its title is edited here."),
  imported: tr("Open the file again to edit this chart's data: only its title is edited here."),
};

interface Grid {
  categories: string[];
  series: { name: string; values: string[] }[];
}

/** A cell typed: a number, null for an empty cell, undefined for text that is not a number. */
const numberOf = (text: string): number | null | undefined => {
  const trimmed = text.trim();
  if (!trimmed) return null;
  // A decimal comma, as a spreadsheet in many languages copies it; not one before three digits,
  // which may be a thousands separator ("1,234"): that is refused rather than guessed.
  const plain = /^[-+]?\d+,(\d{1,2}|\d{4,})$/.test(trimmed) ? trimmed.replace(",", ".") : trimmed;
  if (!/^[-+]?(\d+\.?\d*|\.\d+)(e[-+]?\d+)?$/i.test(plain)) return undefined;
  const n = Number(plain);
  return Number.isFinite(n) ? n : undefined;
};

/** `list` with `remove` items at `at` replaced by `add`. */
function spliced<T>(list: readonly T[], at: number, remove: number, ...add: T[]): T[] {
  const copy = [...list];
  copy.splice(at, remove, ...add);
  return copy;
}

/** A name no series has, whatever its case: `Series N`. */
/** Most rows and series a chart takes (core's budgets). */
const MAX_ROWS = 4096;
const MAX_SERIES = 255;

const freshName = (names: readonly string[], from: number) => {
  const taken = new Set(names.map((n) => n.trim().toLowerCase()));
  let n = from;
  while (taken.has(`series ${n}`)) n++;
  return `Series ${n}`;
};

/**
 * Edit Data for the selected chart. OK applies what changed: the data, then the title (each
 * untracked, one undo step).
 * @internal
 */
export function ChartDataDialog({
  editor,
  onClose,
}: {
  editor: Editor;
  onClose: (applied: boolean) => void;
}) {
  const t = useT();
  const id = useId();
  const [found] = useState(() => {
    const object = selectedObject(editor.state);
    const data = object && chartData(object.node);
    return object && data ? { ...object, data } : null;
  });
  const initial = found?.data;
  const [grid, setGrid] = useState<Grid>(() => ({
    categories: [...(initial?.categories ?? [])],
    series: (initial?.series ?? []).map((s) => ({
      name: s.name,
      values: (initial?.categories ?? []).map((_, i) => {
        const v = s.values[i];
        return v === null || v === undefined ? "" : String(v);
      }),
    })),
  }));
  const [titleOn, setTitleOn] = useState(initial?.title != null);
  const [title, setTitle] = useState(initial?.title ?? "");
  // The cell the row and series buttons act on: row -1 is the names' row, column -1 the categories.
  const [at, setAt] = useState({ row: 0, column: 0 });
  const [tries, setTries] = useState(0);
  const [error, setError] = useState<{ message: ToolbarMessage; cell?: string } | null>(null);
  const root = useRef<HTMLDivElement>(null);
  useEffect(() => root.current?.querySelector<HTMLElement>("input")?.focus(), []);
  useEffect(() => {
    if (error) root.current?.querySelector<HTMLElement>('[aria-invalid="true"]')?.focus();
  }, [error]);
  // Nothing to edit (no chart selected now): closed at once.
  useEffect(() => {
    if (!found) onClose(false);
  }, [found, onClose]);
  if (!found || !initial) return null;
  const locked = initial.locked;
  const pie = (found.node.attrs.chart as { type?: string } | null)?.type === "pie";
  const rows = grid.categories.length;
  const columns = grid.series.length;

  const cellKey = (row: number, column: number) => `${row}:${column}`;
  const focusNow = (row: number, column: number) =>
    root.current?.querySelector<HTMLInputElement>(`[data-cell="${cellKey(row, column)}"]`)?.focus();
  /** After a row or series changed: its cell is there once React has rendered. */
  const focusCell = (row: number, column: number) =>
    requestAnimationFrame(() => focusNow(row, column));
  const textAt = (g: Grid, row: number, column: number) =>
    row < 0
      ? column < 0
        ? ""
        : (g.series[column]?.name ?? "")
      : column < 0
        ? (g.categories[row] ?? "")
        : (g.series[column]?.values[row] ?? "");
  const withText = (g: Grid, row: number, column: number, text: string): Grid => {
    if (row < 0 && column < 0) return g;
    if (row < 0)
      return {
        ...g,
        series: g.series.map((s, i) => (i === column ? { ...s, name: text } : s)),
      };
    if (column < 0) return { ...g, categories: g.categories.map((c, i) => (i === row ? text : c)) };
    return {
      ...g,
      series: g.series.map((s, i) =>
        i === column ? { ...s, values: s.values.map((v, k) => (k === row ? text : v)) } : s,
      ),
    };
  };
  const addRow = (g: Grid, after: number): Grid => ({
    categories: spliced(g.categories, after + 1, 0, ""),
    series: g.series.map((s) => ({ ...s, values: spliced(s.values, after + 1, 0, "") })),
  });
  const addSeries = (g: Grid, after: number): Grid => ({
    ...g,
    series: spliced(g.series, after + 1, 0, {
      name: freshName(
        g.series.map((s) => s.name),
        g.series.length + 1,
      ),
      values: g.categories.map(() => ""),
    }),
  });
  const change = (next: Grid) => {
    setGrid(next);
    setError(null);
  };

  // The buttons act at the focused cell: rows from a category's row, series from a series' column.
  const row = Math.min(at.row, rows - 1);
  const column = Math.min(at.column, columns - 1);
  const insertRow = () => {
    change(addRow(grid, row));
    setAt({ row: row + 1, column: at.column });
    focusCell(row + 1, at.column);
  };
  const deleteRow = () => {
    change({
      categories: spliced(grid.categories, row, 1),
      series: grid.series.map((s) => ({ ...s, values: spliced(s.values, row, 1) })),
    });
    const next = Math.min(row, rows - 2);
    setAt({ row: next, column: at.column });
    focusCell(next, at.column);
  };
  const insertSeries = () => {
    change(addSeries(grid, column));
    setAt({ row: at.row, column: column + 1 });
    focusCell(at.row, column + 1);
  };
  const deleteSeries = () => {
    change({ ...grid, series: spliced(grid.series, column, 1) });
    const next = Math.min(column, columns - 2);
    setAt({ row: at.row, column: next });
    focusCell(at.row, next);
  };

  /** A spreadsheet's cells, tab-separated lines, pasted from the cell: the grid grows to take them. */
  const paste = (event: ClipboardEvent<HTMLInputElement>, row: number, column: number) => {
    const text = event.clipboardData.getData("text/plain");
    if (!/[\t\n]/.test(text)) return;
    event.preventDefault();
    // Within what a chart takes: a pie one series.
    const lines = text
      .replace(/\r\n?/g, "\n")
      .replace(/\n$/, "")
      .split("\n")
      .slice(0, MAX_ROWS - Math.max(row, 0));
    const most = pie ? 1 : MAX_SERIES;
    let next = grid;
    for (const [r, line] of lines.entries()) {
      for (const [c, cell] of line.split("\t").entries()) {
        const at = { row: row + r, column: column + c };
        if (at.column >= most) break;
        while (at.row >= next.categories.length) next = addRow(next, next.categories.length - 1);
        while (at.column >= next.series.length) next = addSeries(next, next.series.length - 1);
        next = withText(next, at.row, at.column, cell);
      }
    }
    change(next);
  };

  /** The arrow keys and Enter move between cells, as in a spreadsheet; Tab goes on as anywhere. */
  const move = (event: KeyboardEvent<HTMLInputElement>, row: number, column: number) => {
    if (event.nativeEvent.isComposing) return;
    const input = event.currentTarget;
    const start = input.selectionStart === 0 && input.selectionEnd === 0;
    const end = input.selectionStart === input.value.length;
    let to: [number, number] | null = null;
    if (event.key === "ArrowUp") to = [row - 1, column];
    else if (event.key === "ArrowDown" || (event.key === "Enter" && !event.shiftKey))
      to = [row + 1, column];
    else if (event.key === "Enter") to = [row - 1, column];
    else if (event.key === "ArrowLeft" && start) to = [row, column - 1];
    else if (event.key === "ArrowRight" && end) to = [row, column + 1];
    if (event.key === "Enter") event.preventDefault();
    if (!to) return;
    const [r, c] = to;
    if (r < -1 || r >= rows || c < -1 || c >= columns || (r < 0 && c < 0)) return;
    event.preventDefault();
    setAt({ row: r, column: c });
    // At once: the next key, if typed within a frame, belongs to the new cell.
    focusNow(r, c);
  };

  const apply = (event: FormEvent) => {
    event.preventDefault();
    // A new alert each time: the same error said again is announced again.
    setTries((n) => n + 1);
    let dataChanged = false;
    const data = {
      // A scatter's x values typed as values are (a decimal comma too); other text as typed.
      categories: initial.scatter
        ? grid.categories.map((c) => {
            const n = numberOf(c);
            return n === null || n === undefined ? c : String(n);
          })
        : grid.categories,
      series: grid.series.map((s) => ({
        name: s.name,
        values: s.values.map((v) => numberOf(v) ?? null),
      })),
    };
    if (!locked) {
      for (const [c, s] of grid.series.entries()) {
        if (!s.name.trim())
          return setError({ message: tr("Each series needs a name."), cell: cellKey(-1, c) });
        const key = s.name.trim().toLowerCase();
        if (grid.series.findIndex((o) => o.name.trim().toLowerCase() === key) < c)
          return setError({
            message: tr("Each series needs a name of its own."),
            cell: cellKey(-1, c),
          });
        const r = s.values.findIndex((v) => numberOf(v) === undefined);
        if (r >= 0) return setError({ message: tr("Type a number."), cell: cellKey(r, c) });
      }
      // Trailing empty values are the same data.
      const trimmed = (values: readonly (number | null)[]) => {
        let n = values.length;
        while (n > 0 && values[n - 1] === null) n--;
        return values.slice(0, n);
      };
      dataChanged =
        JSON.stringify([data.categories, data.series.map((s) => [s.name, trimmed(s.values)])]) !==
        JSON.stringify([
          initial.categories,
          initial.series.map((s) => [s.name, trimmed(s.values)]),
        ]);
      if (dataChanged && chartDataProblem(found.node, data)) {
        const message = initial.scatter
          ? tr("Type a number in each category: a scatter chart's categories are its x values.")
          : initial.numericCategories
            ? tr("Type a number or a date (2024-01-31) in each category.")
            : rows > MAX_ROWS || columns > MAX_SERIES || (pie && columns > 1)
              ? tr("A chart takes at most 4096 categories and 255 series; a pie chart one series.")
              : tr("The chart cannot take this data.");
        return setError({ message });
      }
    }
    const typed = titleOn ? title : null;
    const titleChanged =
      typed === null ? initial.title !== null : typed !== initial.title || initial.autoTitle;
    // An automatic title left as it was follows the data (Word's own).
    const setTitle = titleChanged && !(initial.autoTitle && typed === initial.title);
    if (typed !== null && setTitle && !typed.trim())
      return setError({ message: tr("Type a title.") });
    let applied = false;
    if (dataChanged)
      applied = editor.run(named("Chart", setChartData(found.pos, data), { repeat: false }));
    if (setTitle)
      applied =
        editor.run(named("Chart", setChartTitle(found.pos, typed), { repeat: false })) || applied;
    onClose(applied);
  };

  const cell = (row: number, column: number, label: string) => {
    const key = cellKey(row, column);
    const invalid = error?.cell === key;
    return (
      <input
        type="text"
        data-cell={key}
        aria-label={label}
        value={textAt(grid, row, column)}
        readOnly={locked !== undefined}
        aria-invalid={invalid || undefined}
        aria-describedby={invalid ? `${id}-error` : locked ? `${id}-locked` : undefined}
        inputMode={row >= 0 && column >= 0 ? "decimal" : undefined}
        onFocus={() => setAt({ row, column })}
        onChange={(e) => change(withText(grid, row, column, e.target.value))}
        onKeyDown={(e) => move(e, row, column)}
        onPaste={(e) => (locked ? undefined : paste(e, row, column))}
      />
    );
  };
  const corner = initial.scatter ? t("X values") : t("Categories");
  return (
    <div
      ref={root}
      role="dialog"
      aria-label={t("Edit Data")}
      className="foli-link-dialog foli-word-dialog foli-chart-data-dialog"
      onKeyDown={(event) => {
        if (event.key !== "Escape") return;
        event.preventDefault();
        onClose(false);
      }}
    >
      <form onSubmit={apply} noValidate>
        <fieldset className="foli-dialog-section">
          <legend>{t("Chart title")}</legend>
          <TriCheck
            id={`${id}-title-on`}
            label={t("Show the title")}
            value={titleOn}
            onChange={(on) => {
              setTitleOn(on);
              setError(null);
            }}
          />
          <Field id={`${id}-title`} label={t("Title")}>
            <input
              id={`${id}-title`}
              type="text"
              value={title}
              disabled={!titleOn}
              aria-invalid={(error?.message === "Type a title." && !error.cell) || undefined}
              aria-describedby={error?.message === "Type a title." ? `${id}-error` : undefined}
              onChange={(e) => {
                setTitle(e.target.value);
                setError(null);
              }}
            />
          </Field>
        </fieldset>
        {locked && (
          <p id={`${id}-locked`} className="foli-chart-data-locked" role="note">
            {t(LOCKS[locked])}
          </p>
        )}
        <div className="foli-chart-data-grid">
          <table aria-label={t("Chart data")}>
            <thead>
              <tr>
                <th scope="col">{corner}</th>
                {grid.series.map((_, c) => (
                  // biome-ignore lint/suspicious/noArrayIndexKey: a column is its place
                  <th key={c} scope="col">
                    {cell(-1, c, t("Series {n} name", { n: String(c + 1) }))}
                  </th>
                ))}
              </tr>
            </thead>
            <tbody>
              {grid.categories.map((category, r) => (
                // biome-ignore lint/suspicious/noArrayIndexKey: a row is its place
                <tr key={r}>
                  <th scope="row">
                    {cell(r, -1, t("{corner} row {n}", { corner, n: String(r + 1) }))}
                  </th>
                  {grid.series.map((s, c) => (
                    // biome-ignore lint/suspicious/noArrayIndexKey: a column is its place
                    <td key={c}>
                      {cell(
                        r,
                        c,
                        `${s.name || t("Series {n} name", { n: String(c + 1) })}, ${category || String(r + 1)}`,
                      )}
                    </td>
                  ))}
                </tr>
              ))}
            </tbody>
          </table>
        </div>
        {!locked && (
          <div className="foli-chart-data-actions">
            <button type="button" onClick={insertRow} disabled={row < 0 || rows >= MAX_ROWS}>
              {t("Insert row")}
            </button>
            <button type="button" onClick={deleteRow} disabled={row < 0 || rows < 2}>
              {t("Delete row")}
            </button>
            <button
              type="button"
              onClick={insertSeries}
              disabled={pie || column < 0 || columns >= MAX_SERIES}
            >
              {t("Insert series")}
            </button>
            <button type="button" onClick={deleteSeries} disabled={column < 0 || columns < 2}>
              {t("Delete series")}
            </button>
          </div>
        )}
        <div className="foli-dialog-buttons">
          <button type="submit">{t("OK")}</button>
          <button type="button" onClick={() => onClose(false)}>
            {t("Cancel")}
          </button>
        </div>
        {error && (
          <p key={tries} id={`${id}-error`} className="foli-link-error" role="alert">
            {t(error.message)}
          </p>
        )}
      </form>
    </div>
  );
}
