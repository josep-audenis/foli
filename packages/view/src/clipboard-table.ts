/**
 * Tables in pasted HTML (48.1): the HTML table model's grid (rows, cells, spans) as Word's, with
 * what the HTML says of its cells: widths, shading, borders and alignment. Read from an inert
 * document, never inserted.
 */
import type { BorderJSON } from "@folijs/core";
import { parseColor } from "./clipboard.js";

/** Loose block JSON while reading (validated by the schema afterwards). @internal */
export interface BlockNode {
  type: string;
  attrs?: Record<string, unknown>;
  content?: unknown[];
  marks?: unknown[];
}

/** Word's limit; a wider table is read as its cells' paragraphs. */
const MAX_COLUMNS = 63;
/** Past these, as written, a table is read as its cells' paragraphs too: laying it out would freeze the page. */
const MAX_CELLS = 5000;
/** What `inlineSheet` writes at most, in characters: 5000 cells of a spreadsheet take some 3 million. */
const MAX_INLINED = 4_000_000;
/** A page wider than Word's widest (22 inches) is not one. */
const MAX_TWIPS = 31_680;
/** Word's narrowest column when dragged: 0.1 inch. */
const MIN_COLUMN = 144;
const TWIPS_PER_PX = 15;

const SIDES = ["top", "left", "bottom", "right"] as const;
type Side = (typeof SIDES)[number];

/** A length or a share of what is around it. @internal */
export type Measured = { value: number; type: "dxa" | "pct" };

const UNITS: Readonly<Record<string, number>> = {
  "": TWIPS_PER_PX,
  px: TWIPS_PER_PX,
  pt: 20,
  pc: 240,
  in: 1440,
  cm: 1440 / 2.54,
  mm: 144 / 2.54,
  em: 240,
  rem: 240,
};

/** A CSS length or an HTML dimension (`120`, `50%`, `1.5in`) in twips, or in fiftieths of a percent. @internal */
export function lengthOf(value: string | null | undefined): Measured | null {
  const match = /^(\d{0,9}(?:\.\d{1,9})?)([a-z]{0,3}|%)$/i.exec((value ?? "").trim());
  if (!match) return null;
  const number = Number(match[1]);
  const unit = (match[2] as string).toLowerCase();
  if (!number) return null;
  if (unit === "%") return { value: Math.min(Math.round(number * 50), 5000), type: "pct" };
  const twips = UNITS[unit];
  return twips ? { value: Math.min(Math.round(number * twips), MAX_TWIPS), type: "dxa" } : null;
}

const styleOf = (element: Element) => (element as HTMLElement).style;

/** An element's width: its style's, else its attribute's. */
const widthOf = (element: Element) =>
  lengthOf(styleOf(element)?.width) ?? lengthOf(element.getAttribute("width"));

/**
 * Writes the rules spreadsheets give their cells by class (`<style>`: `.xl65 {…}`, `td {…}`) in
 * the elements' own styles, before what those say. Only such selectors: a page's own sheet is not
 * read. Past `MAX_INLINED` the elements left keep only their own. With `look`, also the font, size
 * and color of the rules for one element or one class (Word's `p.MsoNormal, li.MsoNormal {…}`).
 * @internal
 */
export function inlineSheet(parsed: Document, look = false): void {
  const rules = new Map<string, string>();
  for (const sheet of parsed.querySelectorAll("style")) {
    // Split, not matched: a sheet of any length is read once.
    for (const rule of (sheet.textContent ?? "").split("}")) {
      const at = rule.lastIndexOf("{");
      const selector = /(?:^|[\s>/])(td|tr|\.(?:xl|font|style)\d{1,6})\s*$/.exec(
        rule.slice(Math.max(0, at - 40), Math.max(0, at)),
      )?.[1];
      if (selector) rules.set(selector, `${rules.get(selector) ?? ""}${rule.slice(at + 1)};`);
      if (!look || at < 0) continue;
      const own = rule
        .slice(at + 1)
        .split(";")
        .filter((line) => /^\s*(?:font-family|font-size|color)\s*:/i.test(line));
      if (!own.length) continue;
      const list = rule.slice(0, at).split(/\{|\*\/|-->|<!--/);
      for (const name of (list[list.length - 1] as string).split(","))
        if (/^(?:p|li|div|span|h[1-6])?(?:\.[\w-]{1,60})?$/i.test(name.trim()) && name.trim())
          rules.set(name.trim(), `${rules.get(name.trim()) ?? ""}${own.join(";")};`);
    }
  }
  if (!rules.size) return;
  let left = MAX_INLINED;
  const styled = look
    ? "[class], td, tr, p, li, div, span, h1, h2, h3, h4, h5, h6"
    : "[class], td, tr";
  for (const element of parsed.body.querySelectorAll(styled)) {
    const names = [...element.classList].map((name) => `.${name}`);
    const given = [
      element.localName,
      ...names,
      ...(look ? names.map((name) => element.localName + name) : []),
    ].flatMap((name) => rules.get(name) ?? []);
    if (!given.length) continue;
    left -= given.reduce((sum, rule) => sum + rule.length, 0);
    if (left < 0) return;
    element.setAttribute("style", given.join("") + (element.getAttribute("style") ?? ""));
  }
}

const LINES: Readonly<Record<string, string>> = {
  solid: "single",
  dashed: "dashed",
  dotted: "dotted",
  double: "double",
  groove: "single",
  ridge: "single",
  inset: "single",
  outset: "single",
};
const NAMED_WIDTHS: Readonly<Record<string, number>> = { thin: 15, medium: 45, thick: 75 };

/** Word's own borders (`mso-border-alt`), which its HTML draws thicker for browsers. */
function wordBorders(style: string): Partial<Record<Side | "all", number>> {
  const out: Partial<Record<Side | "all", number>> = {};
  for (const [, side, value] of style.matchAll(
    /mso-border(?:-(top|left|bottom|right))?-alt:([^;]{0,100})/gi,
  )) {
    const width = /(\d{0,3}(?:\.\d{1,3})?)pt/i.exec(value as string)?.[1];
    if (width) out[(side?.toLowerCase() as Side | undefined) ?? "all"] = Number(width) * 20;
  }
  return out;
}

/** The borders `element`'s style says, by side: a line, or null for none; a side it does not name is left out. */
function bordersOf(element: Element): Partial<Record<Side, BorderJSON | null>> {
  const style = styleOf(element);
  const out: Partial<Record<Side, BorderJSON | null>> = {};
  const own = element.getAttribute("style") ?? "";
  if (!style || !/border/i.test(own)) return out;
  const word = wordBorders(own);
  for (const side of SIDES) {
    const line = style.getPropertyValue(`border-${side}-style`).toLowerCase();
    if (!line) continue;
    const kind = LINES[line];
    const given = style.getPropertyValue(`border-${side}-width`);
    const twips = word[side] ?? word.all ?? NAMED_WIDTHS[given] ?? lengthOf(given)?.value;
    if (!kind || (twips === undefined && /^0/.test(given))) {
      out[side] = null;
      continue;
    }
    const color = parseColor(style.getPropertyValue(`border-${side}-color`));
    out[side] = {
      style: kind,
      // Eighths of a point; 3px double is three lines of one.
      size: Math.min(
        Math.max(Math.round((twips ?? 15) / 2.5 / (kind === "double" ? 3 : 1)), 2),
        96,
      ),
      space: 0,
      color: color && color !== "#000000" ? color.slice(1).toUpperCase() : "auto",
    };
  }
  return out;
}

const present = (borders: Partial<Record<string, BorderJSON | null>>) =>
  Object.fromEntries(Object.entries(borders).filter(([, border]) => border));

/** The fill the first of `elements` that has a background gives, as `RRGGBB`; none for white. */
function fillOf(elements: readonly (Element | null)[]): string | null {
  for (const element of elements) {
    if (!element) continue;
    const color = parseColor(
      styleOf(element)?.backgroundColor || (element.getAttribute("bgcolor") ?? ""),
    );
    if (color) return color === "#ffffff" ? null : color.slice(1).toUpperCase();
  }
  return null;
}

const VERTICAL: Readonly<Record<string, string>> = {
  top: "top",
  middle: "center",
  center: "center",
  bottom: "bottom",
};

/** A cell of the HTML with its place in the grid. */
interface Placed {
  element: Element;
  row: number;
  column: number;
  span: number;
  rows: number;
}

/** What reading a cell's content needs of it. @internal */
export interface CellContext {
  /** Of a row or a section, where the cell has none of its own. */
  row: Element;
  shaded: boolean;
}

/** The rows of `table` (not of tables in it) as they are drawn: heads first, feet last. */
function rowsOf(table: Element, hidden: (element: Element) => boolean): Element[] {
  const order = { thead: 0, tbody: 1, tr: 1, tfoot: 2 } as Record<string, number>;
  return [...table.children]
    .filter((child) => child.localName in order && !hidden(child))
    .map((child, i) => ({ child, i }))
    .sort((a, b) => (order[a.child.localName] ?? 1) - (order[b.child.localName] ?? 1) || a.i - b.i)
    .flatMap(({ child }) => (child.localName === "tr" ? [child] : [...child.children]))
    .filter((row) => row.localName === "tr" && !hidden(row));
}

/**
 * Places the cells as the HTML table model does: spans clamped to their section (`<tbody>`…), a
 * cell put after the ones that reach down into its row, never over one. Null past the limits.
 */
function place(rows: readonly Element[], hidden: (element: Element) => boolean): Placed[] | null {
  const cells: Placed[] = [];
  let covered = 0;
  // The first row each column is free in.
  const free: number[] = [];
  // Past each row, the end of its section.
  const ends: number[] = [];
  for (let r = rows.length - 1; r >= 0; r--)
    ends[r] =
      rows[r + 1]?.parentElement === rows[r]?.parentElement ? (ends[r + 1] as number) : r + 1;
  for (const [r, row] of rows.entries()) {
    let column = 0;
    for (const element of row.children) {
      if ((element.localName !== "td" && element.localName !== "th") || hidden(element)) continue;
      while ((free[column] ?? 0) > r) column++;
      const wanted = Math.min(Math.max((element as HTMLTableCellElement).colSpan || 1, 1), 1000);
      let span = 1;
      while (span < wanted && (free[column + span] ?? 0) <= r) span++;
      // `rowspan=0`: to the section's end.
      const down = Number.parseInt(element.getAttribute("rowspan") ?? "1", 10);
      const rest = (ends[r] as number) - r;
      const count = down === 0 ? rest : Math.min(Math.max(down || 1, 1), rest);
      covered += count;
      if (covered > MAX_CELLS || column + span > 10_000) return null;
      cells.push({ element, row: r, column, span, rows: count });
      for (let c = column; c < column + span; c++) free[c] = r + count;
      column += span;
    }
  }
  return cells;
}

/** `placed` without the rows no cell starts in, which show nothing: `rows` of them stay. */
function withoutEmptyRows(placed: readonly Placed[]): { cells: Placed[]; rows: Element[] } {
  const kept = [...new Set(placed.map((cell) => cell.row))].sort((a, b) => a - b);
  // How many rows stay before each row.
  const before: number[] = [];
  let next = 0;
  const end = placed.reduce((most, cell) => Math.max(most, cell.row + cell.rows), 0);
  for (let r = 0; r <= end; r++) {
    before[r] = next;
    if (kept[next] === r) next++;
  }
  const rows: Element[] = [];
  const cells = placed.map((cell) => {
    const row = before[cell.row] as number;
    rows[row] = cell.element.parentElement as Element;
    return { ...cell, row, rows: (before[cell.row + cell.rows] as number) - row };
  });
  return { cells, rows };
}

/** How wide a cell's text is on one line, roughly, in twips: 5.5 pt a letter, twice for East Asian ones. */
function textWidth(element: Element): number {
  const text = (element.textContent ?? "").replace(/\s+/g, " ").trim().slice(0, 200);
  const wide = text.replace(/[^\u1100-\u11FF\u2E80-\uD7FF\uF900-\uFAFF\uFF00-\uFF60]/g, "").length;
  return (text.length + wide) * 110 + 240;
}

/**
 * The grid's columns in twips, and each one's width as the HTML says it (null: it does not). A
 * column without one is as wide as its text, within what the others leave of `text` twips.
 */
function columnsOf(
  table: Element,
  cells: readonly (Placed & { at: number; over: number })[],
  starts: readonly number[],
  text: number,
  hidden: (element: Element) => boolean,
): { grid: number[]; widths: (Measured | null)[] } {
  const widths: (Measured | null)[] = starts.map(() => null);
  let raw = 0;
  const cols = [...table.children].flatMap((child) =>
    child.localName === "col"
      ? [child]
      : child.localName === "colgroup"
        ? child.childElementCount
          ? [...child.children]
          : [child]
        : [],
  );
  for (const col of cols) {
    if (hidden(col)) continue;
    const width = widthOf(col);
    const span = Math.min(
      Math.max(Number.parseInt(col.getAttribute("span") ?? "1", 10) || 1, 1),
      1000,
    );
    for (let c = raw; c < raw + span && c <= (starts.at(-1) as number); c++) {
      const at = starts.indexOf(c);
      if (at >= 0) widths[at] = width;
    }
    raw += span;
  }
  const texts = starts.map(() => 0);
  for (const cell of cells) {
    if (cell.over > 1) continue;
    const width = widthOf(cell.element);
    const known = widths[cell.at];
    if (width && (!known || (known.type === width.type && width.value > known.value)))
      widths[cell.at] = width;
    texts[cell.at] = Math.max(texts[cell.at] as number, textWidth(cell.element));
  }
  const own = widthOf(table);
  const whole = own
    ? own.type === "pct"
      ? (own.value / 5000) * text
      : Math.min(own.value, text)
    : 0;
  const grid = widths.map((width) =>
    width ? (width.type === "pct" ? (width.value / 5000) * (whole || text) : width.value) : 0,
  );
  const known = grid.reduce((a, b) => a + b, 0);
  const open = texts.map((width, i) => (widths[i] ? 0 : Math.max(width, 480)));
  const asked = open.reduce((a, b) => a + b, 0);
  const room = Math.max((whole || Math.min(known + asked, text)) - known, 0);
  const shared = share(open, room);
  return {
    grid: grid.map((width, i) =>
      Math.min(Math.max(Math.floor(width || (shared[i] as number)), MIN_COLUMN), MAX_TWIPS),
    ),
    widths,
  };
}

/**
 * `room` shared between columns that ask for `asked` (0: not one of them): more than they ask
 * for in proportion; less, so that the narrow ones keep theirs and the others split the rest.
 */
function share(asked: readonly number[], room: number): number[] {
  const total = asked.reduce((a, b) => a + b, 0);
  if (!total) return [...asked];
  if (room >= total) return asked.map((width) => (width * room) / total);
  let rest = room;
  let open = asked.filter((width) => width > 0).sort((a, b) => a - b);
  // From the narrowest: one that asks for no more than an even share gets it.
  while (open.length && (open[0] as number) <= rest / open.length) {
    rest -= open[0] as number;
    open = open.slice(1);
  }
  const most = open.length ? rest / open.length : 0;
  return asked.map((width) => (open.length ? Math.min(width, most) : width));
}

/** Whether a table is a box around its one cell, drawn as nothing or said to be a page's or a mail's layout. */
function isWrapper(cells: readonly Placed[], table: Element): boolean {
  const [cell] = cells;
  if (cells.length !== 1 || !cell) return false;
  if (/^\s*(?:presentation|none)\s*$/i.test(table.getAttribute("role") ?? "")) return true;
  const row = cell.element.parentElement;
  return (
    !fillOf([cell.element, row, table]) &&
    ![cell.element, row, table].some((e) => e && Object.values(bordersOf(e)).some(Boolean)) &&
    !Number.parseInt(table.getAttribute("border") ?? "0", 10)
  );
}

/** The cells of the table written: those that are there, and empty ones before a row's last. */
function writtenCells(
  cells: readonly (Placed & { at: number; over: number })[],
  rows: number,
): number {
  const filled = Array.from({ length: rows }, () => ({ cells: 0, columns: 0, end: 0 }));
  for (const { row, rows: down, at, over } of cells)
    for (const reached of filled.slice(row, row + down)) {
      reached.cells++;
      reached.columns += over;
      reached.end = Math.max(reached.end, at + over);
    }
  return filled.reduce((sum, row) => sum + row.cells + row.end - row.columns, 0);
}

/**
 * `table` as a table of the document in `text` twips, its cells' blocks read by `content`; null
 * for one to read as its cells' paragraphs: with no cells, more columns than Word's 63 or too
 * many cells, or a plain box around one cell.
 * @internal
 */
export function readTable(
  table: Element,
  text: number,
  hidden: (element: Element) => boolean,
  content: (cell: Element, context: CellContext) => BlockNode[],
): BlockNode | null {
  const all = place(rowsOf(table, hidden), hidden);
  if (!all?.length || isWrapper(all, table)) return null;
  const { cells: placed, rows } = withoutEmptyRows(all);
  // Only where a cell starts is there a column: `colspan=100` over three columns spans three.
  const starts = [...new Set(placed.map((cell) => cell.column))].sort((a, b) => a - b);
  if (starts.length > MAX_COLUMNS) return null;
  const index = new Map(starts.map((column, i) => [column, i]));
  const cells = placed.map((cell) => {
    const at = index.get(cell.column) as number;
    let over = 1;
    while (at + over < starts.length && (starts[at + over] as number) < cell.column + cell.span)
      over++;
    return { ...cell, at, over };
  });
  if (writtenCells(cells, rows.length) > MAX_CELLS) return null;
  const { grid, widths } = columnsOf(table, cells, starts, text, hidden);

  const ruled = Number.parseInt(table.getAttribute("border") ?? "0", 10) > 0;
  const line: BorderJSON = { style: "single", size: 6, space: 0, color: "auto" };
  const attrsOf = (cell: (typeof cells)[number]) => {
    const row = cell.element.parentElement as Element;
    const own = bordersOf(cell.element);
    const across = bordersOf(row);
    const borders = present({
      ...(ruled ? { top: line, left: line, bottom: line, right: line } : {}),
      ...(across.top !== undefined ? { top: across.top } : {}),
      ...(across.bottom !== undefined ? { bottom: across.bottom } : {}),
      ...own,
    });
    const fill = fillOf([cell.element, row, row.parentElement, table]);
    const valign =
      VERTICAL[
        (
          styleOf(cell.element)?.verticalAlign ||
          cell.element.getAttribute("valign") ||
          styleOf(row)?.verticalAlign ||
          row.getAttribute("valign") ||
          ""
        ).toLowerCase()
      ];
    const across0 = widths.slice(cell.at, cell.at + cell.over);
    const width = across0.every((w) => w && w.type === across0[0]?.type)
      ? {
          value: Math.min(
            across0.reduce((sum, w) => sum + (w as Measured).value, 0),
            across0[0]?.type === "pct" ? 5000 : MAX_TWIPS,
          ),
          type: (across0[0] as Measured).type,
        }
      : null;
    return {
      ...(width ? { width } : {}),
      ...(cell.over > 1 ? { gridSpan: cell.over } : {}),
      ...(Object.keys(borders).length ? { borders } : {}),
      ...(fill ? { shading: { pattern: "clear", color: "auto", fill } } : {}),
      ...(valign && valign !== "top" ? { verticalAlign: valign } : {}),
    };
  };

  const out: BlockNode[] = rows.map(() => ({ type: "tableRow", content: [] }));
  const columns = rows.map(() => new Map<number, BlockNode>());
  const spans = rows.map(() => new Map<number, number>());
  for (const cell of cells) {
    const attrs = attrsOf(cell);
    const shaded = "shading" in attrs;
    for (let r = cell.row; r < cell.row + cell.rows; r++) {
      const vMerge = cell.rows > 1 ? { vMerge: r === cell.row ? "restart" : "continue" } : {};
      columns[r]?.set(cell.at, {
        type: "tableCell",
        attrs: { ...attrs, ...vMerge },
        content:
          r === cell.row
            ? content(cell.element, { row: rows[r] as Element, shaded })
            : [{ type: "paragraph" }],
      });
      spans[r]?.set(cell.at, cell.over);
    }
  }
  // Cells in order; where the HTML has none, an empty one, or after the last the row's end.
  out.forEach((row, r) => {
    const last = Math.max(...(columns[r] as Map<number, BlockNode>).keys());
    let c = 0;
    while (c < starts.length) {
      const cell = columns[r]?.get(c);
      if (cell) row.content?.push(cell);
      else if (c > last) {
        row.attrs = { gridAfter: starts.length - c };
        break;
      } else row.content?.push({ type: "tableCell", content: [{ type: "paragraph" }] });
      c += spans[r]?.get(c) ?? 1;
    }
  });
  // Header rows: the head's, or the first ones made of header cells only; never the whole table.
  let headers = 0;
  const isHeader = (row: Element) =>
    row.parentElement?.localName === "thead" ||
    [...row.children].every((cell) => cell.localName === "th" || hidden(cell));
  while (headers < rows.length && isHeader(rows[headers] as Element)) headers++;
  if (headers < rows.length)
    for (const row of out.slice(0, headers)) row.attrs = { ...row.attrs, header: true };

  const own = widthOf(table);
  const style = styleOf(table);
  const align = (table.getAttribute("align") ?? "").toLowerCase();
  const centered =
    align === "center" ||
    (style?.marginLeft === "auto" && style.marginRight === "auto") ||
    table.parentElement?.localName === "center";
  const outer = present(bordersOf(table));
  return {
    type: "table",
    attrs: {
      style: "TableNormal",
      grid,
      // A table that asks for more than the text's width would be given it: its columns are kept,
      // and fitted to the page as an autofit table's are (47.2).
      ...(own && (own.type === "pct" || own.value <= text) ? { width: own } : {}),
      ...(centered
        ? { justification: "center" }
        : align === "right"
          ? { justification: "right" }
          : {}),
      ...(Object.keys(outer).length ? { borders: outer } : {}),
    },
    content: out,
  };
}
