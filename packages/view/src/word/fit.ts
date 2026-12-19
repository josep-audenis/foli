/**
 * Word's fitting of autofit tables to their page (47.2): the browsers' automatic table layout
 * lets a table grow past the text for what cannot break, where Word keeps it in: it shares the
 * width there is between the columns, and breaks words and numbers at their cells' edges. The
 * rule was measured on Word 16 (limitations.md, Tables). Only a table drawn wider than Word
 * draws it is laid out again: the others keep the widths Word saved.
 */
import type { MeasureJSON } from "@folijs/core";

const PX_PER_TWIP = 96 / 1440;

/** What fitting a table needs of the model, as `FIT_ATTR` holds it (JSON). Twips. @internal */
export interface TableFit {
  readonly grid: readonly number[];
  readonly fixed: boolean;
  /** The table's preferred width. */
  readonly width: MeasureJSON | null;
  /** Its indent from the text's edge (0 when it is centered or at the right). */
  readonly indent: number;
  /** How wide its left and right borders are together, half of each outside the table. */
  readonly border: number;
  /** Per column: its cells' widest left and right margins together, and preferred width. */
  readonly columns: readonly { pad: number; width: MeasureJSON | null }[];
}

/**
 * A `<table>`'s `TableFit`: an attribute, so a copy of the drawing (a header's) keeps it.
 * @internal
 */
export const FIT_ATTR = "data-foli-fit";

/** A cell as `fitAttr` reads it, at its first grid column. @internal */
export interface FitCell {
  column: number;
  span: number;
  width: unknown;
  margins: { left: number; right: number };
  borders: Partial<Record<"left" | "right", { style: string; size?: number }>>;
}

const sum = (widths: readonly number[]) => widths.reduce((a, b) => a + b, 0);

/** `attrs`' preferred width: only a length or a percentage is one. */
function measure(width: unknown): MeasureJSON | null {
  const { value, type } = (width ?? {}) as Partial<MeasureJSON>;
  return value && (type === "dxa" || type === "pct") ? { value, type } : null;
}

/**
 * The `FIT_ATTR` of a table, from its resolved `format` and its cells'.
 * @internal
 */
export function fitAttr(
  grid: readonly number[],
  format: { layout?: unknown; width?: unknown; indent?: unknown; justification?: unknown },
  rows: Iterable<readonly FitCell[]>,
): string {
  const columns = grid.map(() => ({ pad: 0, width: null as MeasureJSON | null }));
  let border = 0;
  // Eighths of a point.
  const size = (edge: { style: string; size?: number } | undefined) =>
    !edge || edge.style === "none" || edge.style === "nil" ? 0 : (edge.size ?? 4) * 2.5;
  for (const cells of rows) {
    border = Math.max(
      border,
      (size(cells[0]?.borders.left) + size(cells[cells.length - 1]?.borders.right)) / 2,
    );
    for (const { column, span, width, margins } of cells) {
      const own = columns[column];
      // shortcut: a merged cell's own width and margins are not weighed, only its text; weigh
      // them when a table made only of merged cells needs it.
      if (!own || span > 1) continue;
      own.pad = Math.max(own.pad, margins.left + margins.right);
      const preferred = measure(width);
      if (preferred && (own.width?.type !== "dxa" || preferred.value > own.width.value))
        own.width = preferred;
    }
  }
  const indent = measure(format.indent);
  const placed = format.justification === "center" || format.justification === "right";
  return JSON.stringify({
    grid,
    fixed: format.layout === "fixed",
    width: measure(format.width),
    indent: !placed && indent?.type === "dxa" ? indent.value : 0,
    border,
    columns,
  } satisfies TableFit);
}

/**
 * An autofit table's columns as Word 16 lays them out in `text` twips (the width its borders
 * leave), from each one's narrowest (its widest word, margins included: `min`) and its text on
 * one line (`max`).
 *
 * The table is as wide as it asks for, or its columns do, up to the text's width; one that asks
 * for more than the text's width gets it, and then grows for its words as well. When the widest
 * words do not fit, every column's content shrinks by the same share, its margins kept (and
 * words break); else the columns grow from their narrowest towards the width they prefer:
 * percentages first, then lengths, then those of no width towards their text.
 * @internal
 */
export function wordColumns(
  columns: readonly { pad: number; width: MeasureJSON | null; min: number; max: number }[],
  own: MeasureJSON | null,
  text: number,
): number[] {
  const least = sum(columns.map((c) => c.min));
  const pads = sum(columns.map((c) => c.pad));
  const asked = own ? (own.type === "pct" ? (own.value / 5000) * text : own.value) : null;
  const whole = asked ?? text;
  // Percentages past 100 in all give the later columns nothing.
  let left = 5000;
  const wanted = columns.map(({ width, min, max }) => {
    if (width?.type === "pct") {
      const share = Math.min(width.value, left);
      left -= share;
      return Math.max((share / 5000) * whole, min);
    }
    return Math.max(width ? width.value : max, min);
  });
  const target =
    asked === null
      ? Math.min(sum(wanted), Math.max(text, pads))
      : asked > text
        ? Math.max(asked, least)
        : Math.max(asked, Math.min(least, Math.max(text, pads)));
  let out: number[];
  if (least > target) {
    const share = (target - pads) / (least - pads);
    out = columns.map(({ min, pad }) => pad + (min - pad) * share);
  } else {
    out = columns.map((c) => c.min);
    let room = target - least;
    for (const kind of ["pct", "dxa", undefined]) {
      const short = columns.map((c, i) =>
        c.width?.type === kind ? (wanted[i] as number) - (out[i] as number) : 0,
      );
      const total = sum(short);
      const share = total ? Math.min(Math.max(room, 0) / total, 1) : 0;
      out = out.map((w, i) => w + (short[i] as number) * share);
      room -= total * share;
    }
    // A table wider than its columns ask for: those of no width of their own take the rest.
    if (room > 0) {
      const open = columns.some((c) => !c.width);
      const takers = wanted.map((w, i) => (open && columns[i]?.width ? 0 : w));
      const total = sum(takers);
      if (total) out = out.map((w, i) => w + (room * (takers[i] as number)) / total);
    }
  }
  // Whole twips that add up to the whole.
  let from = 0;
  let exact = 0;
  return out.map((w) => {
    exact += w;
    const width = Math.round(exact) - from;
    from += width;
    return width;
  });
}

/** The columns `fitTables` gave a `<table>`, in twips. */
const fitted = new WeakMap<Element, readonly number[]>();
/** @internal */
export const fittedColumns = (table: Element | null | undefined) =>
  table ? fitted.get(table) : undefined;

/** Writes a table's columns (px or "" for none), width and layout. */
function write(table: HTMLElement, columns: readonly number[] | null, width: string): void {
  table.querySelectorAll<HTMLElement>(":scope > colgroup > col").forEach((col, i) => {
    col.style.width = columns ? `${(columns[i] as number) * PX_PER_TWIP}px` : "";
  });
  table.style.width = width;
}

/**
 * Each column's width as the browser lays `table` out now, in twips: from a row of empty cells
 * added for it (no cell of the table's own need be one column wide).
 */
function drawn(table: HTMLElement, count: number, scale: number): number[] {
  const doc = table.ownerDocument;
  const row = doc.createElement("tr");
  for (let i = 0; i < count; i++) {
    const cell = doc.createElement("td");
    cell.style.padding = "0";
    row.append(cell);
  }
  table.querySelector(":scope > tbody")?.append(row);
  const widths = [...row.children].map(
    (cell) => cell.getBoundingClientRect().width / scale / PX_PER_TWIP,
  );
  row.remove();
  return widths;
}

/**
 * The columns Word gives `table` in `text` twips (less its borders), from its text as the
 * browser measures it: laid out as narrow as its words let it, then, when a column has no width
 * of its own, with its text on one line. Leaves the table without widths.
 * @internal
 */
export function measureColumns(
  table: HTMLElement,
  fit: Pick<TableFit, "columns" | "width">,
  text: number,
  scale: number,
): number[] {
  const count = fit.columns.length;
  // A nested autofit table is as narrow as its own words while its cell is measured.
  const nested = [...table.querySelectorAll<HTMLElement>(`table[${FIT_ATTR}]`)].filter(
    (inner) => !(JSON.parse(inner.getAttribute(FIT_ATTR) as string) as TableFit).fixed,
  );
  const styles = nested.map(({ style }) => [style.width, style.tableLayout] as const);
  for (const { style } of nested) {
    style.width = "0";
    style.tableLayout = "auto";
  }
  table.style.tableLayout = "auto";
  write(table, null, "0");
  const cols = nested.map((inner) =>
    [...inner.querySelectorAll<HTMLElement>(":scope > colgroup > col")].map((col) => {
      const { width } = col.style;
      col.style.width = "";
      return [col, width] as const;
    }),
  );
  const least = drawn(table, count, scale);
  nested.forEach((inner, i) => {
    [inner.style.width, inner.style.tableLayout] = styles[i] as readonly [string, string];
    for (const [col, width] of cols[i] ?? []) col.style.width = width;
  });
  let most = least;
  if (fit.columns.some((c) => !c.width)) {
    table.style.width = "max-content";
    most = drawn(table, count, scale);
  }
  return wordColumns(
    fit.columns.map((c, i) => ({
      pad: Math.min(c.pad, least[i] as number),
      width: c.width,
      min: least[i] as number,
      max: most[i] as number,
    })),
    fit.width,
    text,
  );
}

/** The width of the text around `table`, in twips: what its parent leaves it. */
function textAround(table: HTMLElement, scale: number): number {
  const parent = table.parentElement as HTMLElement;
  const style = getComputedStyle(parent);
  const px = (value: string) => Number.parseFloat(value) || 0;
  const inside = px(style.paddingLeft) + px(style.paddingRight);
  return (parent.getBoundingClientRect().width / scale - inside) / PX_PER_TWIP;
}

/**
 * The columns of AutoFit Contents: `table`'s, laid out in its place, as Word fits them to their
 * text when neither the table nor its cells ask for a width. Leaves the table without widths.
 * @internal
 */
export function contentColumns(table: HTMLElement, scale: number): number[] | null {
  const { columns, indent, border } = JSON.parse(
    table.getAttribute(FIT_ATTR) as string,
  ) as TableFit;
  if (!columns.length) return null;
  return measureColumns(
    table,
    { columns: columns.map(({ pad }) => ({ pad, width: null })), width: null },
    textAround(table, scale) - indent - border,
    scale,
  );
}

/** A table of the body drawn past its text's edge (47.3): as Word draws it, off the page or not. */
export interface WideTable {
  /** Its place among the document's top-level nodes. */
  index: number;
  /** The page it starts on (0-based). */
  page: number;
  /** How far past the text's edge it goes, in points. */
  by: number;
}

/** Cell margins hanging out of the text, as Word 2010 and before lay tables out, in points. */
const HANGING = 12;

/** How far past its text's edge `table` is drawn, in points; 0 when it is not. @internal */
export function pastText(table: HTMLElement, scale = 1): number {
  const box = table.getBoundingClientRect();
  const around = (table.parentElement as HTMLElement).getBoundingClientRect();
  const past = Math.max(box.right - around.right, around.left - box.left);
  const by = Math.round(past / scale / PX_PER_TWIP) / 20;
  return by > HANGING ? by : 0;
}

/** How much wider than it should be a table may be drawn (twips): a pixel of rounding. */
const SLACK = 20;

/**
 * Lays out again, as Word does, the tables in `roots` (laid out, in their final width) that the
 * browser draws wider than Word would; returns those it did, with their columns in twips
 * (`fittedColumns`). One layout is read for the tables that fit, and that is the one any
 * reading of the page needs; a table laid out again takes up to three.
 *
 * shortcut: a section with columns of unequal widths fits its tables to its first column's.
 * @internal
 */
export function fitTables(roots: Iterable<Element>, scale = 1): HTMLElement[] {
  const out: HTMLElement[] = [];
  // In document order: a table before those nested in it, which get their cell's width.
  for (const root of roots)
    for (const table of root.querySelectorAll<HTMLElement>(`table[${FIT_ATTR}]`)) {
      const width = table.getBoundingClientRect().width / scale / PX_PER_TWIP;
      // Not shown.
      if (!width) continue;
      const fit = JSON.parse(table.getAttribute(FIT_ATTR) as string) as TableFit;
      if (!fit.columns.length) continue;
      const grid = sum(fit.grid);
      const outer = table.parentElement?.closest<HTMLElement>(`table[${FIT_ATTR}]`);
      // Word lets a table in a fixed table's cell run past it.
      if (outer && (JSON.parse(outer.getAttribute(FIT_ATTR) as string) as TableFit).fixed) continue;
      const room = textAround(table, scale) - fit.indent;
      const text = room - fit.border;
      const own = fit.width;
      const asked = own && (own.type === "pct" ? (own.value / 5000) * text : own.value);
      // A document of Word 2010's layout: its tables' cell margins hang out of the text, and
      // are in the widths it saved.
      const margins = ((fit.columns[0]?.pad ?? 0) + (fit.columns.at(-1)?.pad ?? 0)) / 2;
      const saved = grid <= room + margins ? Math.max(room, grid) : room;
      let columns: number[];
      if (fit.fixed) {
        // A fixed table keeps its columns, up to the width it asks for.
        if (!asked || asked >= grid - SLACK) continue;
        columns = fit.grid.map((w) => (w * asked) / grid);
      } else {
        if (width <= Math.max(saved, asked && asked > text ? asked : 0) + SLACK) continue;
        columns = measureColumns(table, fit, text, scale);
        // Word lets it run as wide too.
        if (sum(columns) >= width - SLACK) {
          write(table, fit.grid, grid ? `${grid * PX_PER_TWIP}px` : "");
          continue;
        }
      }
      table.style.tableLayout = "fixed";
      write(table, columns, `${sum(columns) * PX_PER_TWIP}px`);
      fitted.set(table, columns);
      out.push(table);
    }
  return out;
}
