/**
 * Tables in the editable view (10.5, ADR-0006): the document's blocks as the view renders them
 * (top-level paragraphs and opaque blocks, and every block inside table cells, in document
 * order: each a unit with its own position, leaves and fragments), and each table's frame: the
 * table, row and cell elements around its units, built from the model for the rows a page holds.
 * Built with createElement only.
 */
import type { Node as ModelNode, ThemeJSON } from "@folijs/core";
import { type CellFormat, type Resolver, themedBorders } from "@folijs/core/internal";
import {
  borderJsonCss,
  cellBox,
  diagonalCss,
  diagonalStyle,
  floatGeometry,
  PX_PER_TWIP,
  spaceVertically,
  tableLayout,
  VERTICAL_ATTR,
} from "./blocks.js";
import { FIT_ATTR, fitAttr } from "./fit.js";

/**
 * A block the view renders: its node, the position before it, and the cell format it is in.
 * @internal
 */
export interface Unit {
  readonly node: ModelNode;
  readonly pos: number;
  readonly cell: CellFormat | null;
}

/**
 * What a cell holds, in order: units (by index) and nested tables.
 * @internal
 */
export type CellItem = { unit: number } | { frame: Frame };

/** @internal */
export interface FrameCell {
  readonly node: ModelNode;
  /** The first grid column it covers, and how many. */
  readonly column: number;
  readonly span: number;
  readonly vMerge: "restart" | "continue" | null;
  readonly format: CellFormat;
  readonly items: readonly CellItem[];
}

/** @internal */
export interface FrameRow {
  readonly node: ModelNode;
  readonly header: boolean;
  readonly cantSplit: boolean;
  /** Twips; `exact` is drawn as at least (shortcut: cells never clip their content). */
  readonly height: number | null;
  readonly cells: readonly FrameCell[];
  /** The units inside it, nested tables' included: `[first, end)`. */
  readonly first: number;
  readonly end: number;
}

/**
 * A table as the view draws it.
 * @internal
 */
export interface Frame {
  readonly node: ModelNode;
  readonly pos: number;
  readonly rows: readonly FrameRow[];
  /** Twips per grid column. */
  readonly grid: readonly number[];
  /** The leading header rows (repeated on each page the table continues on). */
  readonly headers: number;
  readonly css: { marginLeft: string; justify: string | null };
  /** The units inside it, nested tables' included: `[first, end)`. */
  readonly first: number;
  readonly end: number;
  /** What fitting it to the page needs (`FIT_ATTR`). */
  readonly fit: string;
  /** The page's text height (px): how long a vertical cell's text may be (`cellBox`). */
  readonly textHeight: number;
  /** What its cells' diagonal borders take their colors from (the formats have the others'). */
  readonly theme: ThemeJSON | undefined;
}

/**
 * A top-level item of the page flow: a unit (paragraph, opaque block) or a table.
 * @internal
 */
export type FlowItem = { unit: number; frame?: undefined } | { frame: Frame; unit?: undefined };

/**
 * The units and flow items of `doc`, in document order.
 * @internal
 */
export function collect(
  doc: ModelNode,
  resolver: Resolver,
  /** The page's text height (px); Letter's with Word's margins by default. */
  textHeight = floatGeometry(undefined).textHeight,
): { units: Unit[]; items: FlowItem[] } {
  const units: Unit[] = [];
  const items: FlowItem[] = [];
  doc.forEach((node, offset) => {
    if (node.type.name === "table")
      items.push({ frame: frameOf(node, offset, resolver, units, textHeight) });
    else {
      items.push({ unit: units.length });
      units.push({ node, pos: offset, cell: null });
    }
  });
  return { units, items };
}

/**
 * The formats of a row's cells as last resolved, and for what: a row left as it is in the same
 * place of the same table has the same ones (the same objects: `sameRow`).
 */
const rowFormats = new WeakMap<
  ModelNode,
  { attrs: unknown; resolver: Resolver; r: number; rows: number; formats: readonly CellFormat[] }
>();

function formatsOf(table: ModelNode, r: number, resolver: Resolver): readonly CellFormat[] {
  const row = table.child(r);
  const { attrs } = table;
  const rows = table.childCount;
  const known = rowFormats.get(row);
  if (known?.attrs === attrs && known.resolver === resolver && known.r === r && known.rows === rows)
    return known.formats;
  const formats: CellFormat[] = [];
  row.forEach((cell, _pos, c) => {
    formats.push(
      resolver.cell(attrs, row.attrs, cell.attrs, { row: r, rows, cell: c, cells: row.childCount }),
    );
  });
  rowFormats.set(row, { attrs, resolver, r, rows, formats });
  return formats;
}

function frameOf(
  table: ModelNode,
  pos: number,
  resolver: Resolver,
  units: Unit[],
  textHeight: number,
): Frame {
  const first = units.length;
  const attrs = table.attrs as Record<string, unknown>;
  const format = resolver.table(attrs);
  const rows: FrameRow[] = [];
  let rowPos = pos + 1;
  table.forEach((row, _r, r) => {
    const rowAttrs = row.attrs as Record<string, unknown>;
    let column = (rowAttrs.gridBefore as number | null) ?? 0;
    const cells: FrameCell[] = [];
    const formats = formatsOf(table, r, resolver);
    const firstUnit = units.length;
    let cellPos = rowPos + 1;
    row.forEach((cell, _c, c) => {
      const cellAttrs = cell.attrs as Record<string, unknown>;
      const cellFormat = formats[c] as CellFormat;
      const items: CellItem[] = [];
      cell.forEach((block, offset) => {
        const at = cellPos + 1 + offset;
        if (block.type.name === "table")
          items.push({ frame: frameOf(block, at, resolver, units, textHeight) });
        else {
          items.push({ unit: units.length });
          units.push({ node: block, pos: at, cell: cellFormat });
        }
      });
      const span = (cellAttrs.gridSpan as number | null) ?? 1;
      cells.push({
        node: cell,
        column,
        span,
        vMerge: (cellAttrs.vMerge as FrameCell["vMerge"]) ?? null,
        format: cellFormat,
        items,
      });
      column += span;
      cellPos += cell.nodeSize;
    });
    const height = rowAttrs.height as { value: number } | null;
    rows.push({
      node: row,
      header: !!rowAttrs.header,
      cantSplit: !!rowAttrs.cantSplit,
      height: height?.value ?? null,
      cells,
      first: firstUnit,
      end: units.length,
    });
    rowPos += row.nodeSize;
  });
  let headers = 0;
  while (headers < rows.length && rows[headers]?.header) headers++;
  // Word repeats header rows only while some body row follows them.
  if (headers === rows.length) headers = 0;
  const indent = format.indent?.type === "dxa" ? format.indent.value : 0;
  const grid = (attrs.grid as number[] | undefined) ?? [];
  return {
    node: table,
    pos,
    rows,
    grid,
    fit: fitAttr(
      grid,
      format,
      rows.map((row) =>
        row.cells.map(({ node, column, span, format: { margins, borders } }) => ({
          column,
          span,
          width: node.attrs.width,
          margins,
          borders,
        })),
      ),
    ),
    headers,
    css: {
      marginLeft: `${indent * PX_PER_TWIP}px`,
      justify:
        format.justification === "center" || format.justification === "right"
          ? format.justification
          : null,
    },
    first,
    end: units.length,
    textHeight,
    theme: resolver.theme,
  };
}

/**
 * Marks a table's elements (wrapper, table, rows, cells): they hold blocks, not content.
 * @internal
 */
export const FRAME_ATTR = "data-foli-frame";
/**
 * Marks a repeated header row: shown, not document content.
 * @internal
 */
export const REPEATED_ATTR = "data-foli-repeated";

const tableNodes = new WeakMap<Element, ModelNode>();
/** The table a `<table>` of the view draws. @internal */
export const tableNode = (table: Element) => tableNodes.get(table);

/** What a row element was drawn from: the row, and how its cells merge. */
const drawnRows = new WeakMap<Element, { row: FrameRow; merges: string }>();

/** Whether two rows at one place of a table are drawn alike, but for their blocks. */
const sameRow = (a: FrameRow | undefined, b: FrameRow | undefined) =>
  !!a && !!b && a.node === b.node && a.cells.every((cell, c) => cell.format === b.cells[c]?.format);

/**
 * The rows of `frame` (indexes) in runs that no vertical merge leaves, nor left in `before`: the
 * text of a merged cell makes any of its rows taller, so a run is measured together.
 */
function mergedRuns(frame: Frame, before = frame): number[][] {
  const out: number[][] = [];
  frame.rows.forEach((_, r) => {
    const joined = [before, frame].some(({ rows }) =>
      rows[r]?.cells.some((cell) => cell.vMerge === "continue"),
    );
    const last = out[out.length - 1];
    if (last && joined) last.push(r);
    else out.push([r]);
  });
  return out;
}

/** What the rows next to `run` see of it: half of a border two rows share is in the height of each. */
const edgesOf = (frame: Frame, run: readonly number[]) =>
  JSON.stringify(
    run.map((r) =>
      frame.rows[r]?.cells.map(({ column, span, vMerge, format: { borders } }) => [
        column,
        span,
        vMerge,
        borders.top,
        borders.bottom,
      ]),
    ),
  );

/** `rows` (whole runs of merged rows) and the runs next to them, in order. @internal */
export function withNeighbours(frame: Frame, rows: readonly number[]): number[] {
  const own = new Set(rows);
  const runs = mergedRuns(frame);
  const holds = (run: number[] | undefined) => !!run?.some((r) => own.has(r));
  return runs.filter((run, i) => holds(run) || holds(runs[i - 1]) || holds(runs[i + 1])).flat();
}

/**
 * The rows of `frame` to draw and measure again, `before` being the table as it is drawn: the
 * ones that changed or hold a unit that did (`redrawn`), those merged with them now or before, and
 * those next to them when the borders between them changed. Null when the table is to be drawn
 * whole: something of the table itself changed, or most of its rows, or a row with a table in it
 * (fitted to its cell once drawn whole).
 * @internal
 */
export function changedRows(
  before: Frame,
  frame: Frame,
  redrawn: (unit: number) => boolean,
): number[] | null {
  if (
    before.node.attrs !== frame.node.attrs ||
    before.rows.length !== frame.rows.length ||
    before.headers !== frame.headers ||
    before.fit !== frame.fit ||
    before.textHeight !== frame.textHeight
  )
    return null;
  const { rows } = frame;
  const runs = mergedRuns(frame, before);
  const again = new Set<number[] | undefined>();
  runs.forEach((run, i) => {
    const changed = run.some((r) => {
      const row = rows[r] as FrameRow;
      if (!sameRow(before.rows[r], row)) return true;
      for (let u = row.first; u < row.end; u++) if (redrawn(u)) return true;
      return false;
    });
    if (!changed) return;
    again.add(run);
    if (edgesOf(before, run) !== edgesOf(frame, run)) again.add(runs[i - 1]).add(runs[i + 1]);
  });
  const out = runs.filter((run) => again.has(run)).flat();
  const nested = out.some((r) =>
    rows[r]?.cells.some((cell) => cell.items.some((item) => "frame" in item)),
  );
  return nested || out.length * 2 > rows.length ? null : out;
}

/**
 * What is there of a table drawn before, to draw it (or a part of it) again: rows that would be
 * drawn as they are, are kept.
 * @internal
 */
export interface Redraw {
  /** The elements of a row's blocks that go in this part. */
  readonly shows: (row: number) => readonly Node[];
  /** Its rows as drawn, by index (`rowElements`). */
  readonly rows?: ReadonlyMap<number, readonly HTMLElement[]>;
  /** The part to change, drawn with the same columns; a new one when there is none. */
  readonly wrapper?: HTMLElement | undefined;
}

/** The row elements in `wrappers`, by their row (one per page a row is on). @internal */
export function rowElements(wrappers: readonly HTMLElement[]): Map<number, HTMLElement[]> {
  const out = new Map<number, HTMLElement[]>();
  for (const wrapper of wrappers)
    for (const tr of bodyOf(wrapper).children as Iterable<HTMLElement>) {
      if (tr.hasAttribute(REPEATED_ATTR)) continue;
      const r = Number(tr.dataset.foliRow);
      const known = out.get(r);
      if (known) known.push(tr);
      else out.set(r, [tr]);
    }
  return out;
}

const bodyOf = (wrapper: HTMLElement) =>
  wrapper.querySelector(":scope > table > tbody") as HTMLElement;

/**
 * Makes `list` the children of `parent`, moving as little as possible; `removed` gets the rest.
 * @internal
 */
export function fillElement(
  parent: HTMLElement,
  list: readonly HTMLElement[],
  removed?: WeakSet<Node>,
): void {
  let at = parent.firstChild;
  for (const dom of list) {
    if (dom === at) at = at.nextSibling;
    else parent.insertBefore(dom, at);
  }
  // What is left after the last placed one: strays, and blocks of later pages.
  while (at) {
    const next: ChildNode | null = at.nextSibling;
    at.remove();
    removed?.add(at);
    at = next;
  }
}

/**
 * The wrapper and table for `rows` of `frame` (indexes, in order), with `headers` (indexes of
 * header rows drawn again above them, not editable). `content(row, cell)` gives what a cell
 * shows on this page; a cell a vertical merge covers is drawn by the merge's first cell when
 * that is on the page (spanning the rows it covers here), else as an empty cell of its own.
 * With `redraw`, what was drawn before and has not changed is kept.
 * @internal
 */
export function frameElement(
  frame: Frame,
  rows: readonly number[],
  headers: readonly number[],
  content: (row: number, cell: number) => readonly Node[],
  doc: Document,
  /** The columns as the whole table was drawn (twips; autofit, or fitted): its parts keep them. */
  columns?: readonly number[],
  redraw?: Redraw,
): HTMLElement {
  if (redraw?.wrapper) {
    const { wrapper } = redraw;
    const table = wrapper.querySelector(":scope > table") as HTMLElement;
    tableNodes.set(table, frame.node);
    const body = bodyOf(wrapper);
    // Nothing else in it, as when drawn anew (an element the browser or an extension put there).
    fillElement(wrapper, [table]);
    fillElement(table, [table.querySelector(":scope > colgroup") as HTMLElement, body]);
    const order = (list: Iterable<Element>) =>
      String([...list].map((tr) => (tr as HTMLElement).dataset.foliRow));
    const was = order(body.children);
    const list = partRows(frame, rows, headers, content, doc, redraw, body);
    // Other rows meet: WebKit keeps the borders it worked out for a row with its old neighbours.
    const anew = order(list) !== was;
    if (anew) body.remove();
    fillElement(body, list);
    if (anew) table.append(body);
    return wrapper;
  }
  const wrapper = doc.createElement("div");
  wrapper.setAttribute(FRAME_ATTR, "table");
  wrapper.style.display = "flow-root";
  const table = doc.createElement("table");
  table.setAttribute(FRAME_ATTR, "");
  table.setAttribute(FIT_ATTR, frame.fit);
  tableNodes.set(table, frame.node);
  const { style } = table;
  style.borderCollapse = "collapse";
  const measured = columns?.length === frame.grid.length ? columns : undefined;
  // A part of a measured table: fixed at the columns the whole table drew.
  style.tableLayout = measured ? "fixed" : tableLayout(frame.node.attrs.layout);
  const grid = measured ?? frame.grid;
  const total = grid.reduce((a, b) => a + b, 0);
  if (total) style.width = `${total * PX_PER_TWIP}px`;
  if (frame.css.justify === "center") style.margin = "0 auto";
  else if (frame.css.justify === "right") style.marginLeft = "auto";
  else style.marginLeft = frame.css.marginLeft;
  const colgroup = doc.createElement("colgroup");
  for (const width of grid) {
    const col = doc.createElement("col");
    col.style.width = `${width * PX_PER_TWIP}px`;
    colgroup.append(col);
  }
  const body = doc.createElement("tbody");
  body.setAttribute(FRAME_ATTR, "");
  table.append(colgroup, body);
  body.append(...partRows(frame, rows, headers, content, doc, redraw));
  wrapper.append(table);
  return wrapper;
}

/** The rows of a part of `frame`: the header rows drawn again, then its own. */
function partRows(
  frame: Frame,
  rows: readonly number[],
  headers: readonly number[],
  content: (row: number, cell: number) => readonly Node[],
  doc: Document,
  redraw?: Redraw,
  /** The part they are in now, to keep its header rows. */
  body?: HTMLElement,
): HTMLElement[] {
  const repeated = headers.map((r, i) => {
    const kept = body?.children[i] as HTMLElement | undefined;
    if (kept?.hasAttribute(REPEATED_ATTR) && sameRow(drawnRows.get(kept)?.row, frame.rows[r]))
      return kept;
    return repeatedRow(frame, r, doc);
  });
  const own = rows.map((r) => {
    const shows = redraw?.shows(r) ?? null;
    const merges = mergesOf(frame, r, rows);
    const kept = redraw?.rows?.get(r)?.find((tr) => {
      const drawn = drawnRows.get(tr);
      return (
        sameRow(drawn?.row, frame.rows[r]) &&
        drawn?.merges === String(merges) &&
        !!shows &&
        holdsOnly(tr, shows)
      );
    });
    if (kept) return kept;
    const tr = rowElement(frame, r, merges, content, doc);
    drawnRows.set(tr, { row: frame.rows[r] as FrameRow, merges: String(merges) });
    return tr;
  });
  return [...repeated, ...own];
}

/**
 * Whether the cells of `tr` hold the elements `shows`, in order, and nothing else: one the browser
 * or an extension put there goes when the row is drawn anew, and no text is read back until then.
 */
function holdsOnly(tr: Element, shows: readonly Node[]): boolean {
  let next = 0;
  const holds = (parent: Element): boolean =>
    [...parent.childNodes].every((child) => {
      if (child === shows[next]) return !!++next;
      // The cells, a vertical one's box, a nested table and what it is made of.
      if (child.nodeName === "COLGROUP") return true;
      return (child as Element).hasAttribute?.(FRAME_ATTR) && holds(child as Element);
    });
  return holds(tr) && next === shows.length;
}

/** A header row drawn again on a later page: shown, not editable. */
function repeatedRow(frame: Frame, r: number, doc: Document): HTMLElement {
  const source = frame.rows[r] as FrameRow;
  const repeated = rowElement(frame, r, mergesOf(frame, r, [r]), () => [], doc);
  repeated.setAttribute(REPEATED_ATTR, "");
  repeated.setAttribute("contenteditable", "false");
  repeated.setAttribute("aria-hidden", "true");
  // The header's text, drawn again: copied from the model's cells, not leaves.
  [...repeated.children].forEach((td, c) => {
    // In a vertical cell's box (`cellBox`), if it has one.
    const box = td.querySelector(`[${VERTICAL_ATTR}]`) ?? td;
    box.textContent = source.cells[c]?.node.textContent ?? "";
  });
  drawnRows.set(repeated, { row: source, merges: "" });
  return repeated;
}

/**
 * How many rows each cell of row `r` spans among the `shown` ones; 0 for one that a merge whose
 * first cell is drawn above it covers.
 */
const mergesOf = (frame: Frame, r: number, shown: readonly number[]) =>
  (frame.rows[r] as FrameRow).cells.map((cell) =>
    cell.vMerge === "continue" && mergeStartShown(frame, r, cell.column, shown)
      ? 0
      : covered(frame, r, cell.column, shown),
  );

function rowElement(
  frame: Frame,
  r: number,
  /** `mergesOf` it. */
  merges: readonly number[],
  content: (row: number, cell: number) => readonly Node[],
  doc: Document,
): HTMLElement {
  const row = frame.rows[r] as FrameRow;
  const tr = doc.createElement("tr");
  tr.setAttribute(FRAME_ATTR, "");
  // Its row in the table (a row's bottom border is dragged by it: 36.4).
  tr.dataset.foliRow = String(r);
  if (row.header) tr.dataset.foliHeader = "";
  if (row.height) tr.style.height = `${row.height * PX_PER_TWIP}px`;
  row.cells.forEach((cell, c) => {
    // Covered by a merge whose first cell is drawn on this page: not shown. Its blocks (the
    // empty paragraph Word keeps) stay in document order, in a cell the table does not lay out.
    const rowSpan = merges[c] as number;
    if (!rowSpan) {
      const td = doc.createElement("td");
      td.setAttribute(FRAME_ATTR, "covered");
      td.style.display = "none";
      td.append(...content(r, c));
      tr.append(td);
      return;
    }
    const td = doc.createElement("td");
    td.setAttribute(FRAME_ATTR, "");
    if (cell.span > 1) td.colSpan = cell.span;
    if (rowSpan > 1) td.rowSpan = rowSpan;
    const { format } = cell;
    const s = td.style;
    if (format.shading) s.backgroundColor = `#${format.shading}`;
    const m = format.margins;
    s.padding = `${m.top * PX_PER_TWIP}px ${m.right * PX_PER_TWIP}px ${m.bottom * PX_PER_TWIP}px ${m.left * PX_PER_TWIP}px`;
    s.verticalAlign = format.verticalAlign === "center" ? "middle" : format.verticalAlign;
    for (const side of ["top", "left", "bottom", "right"] as const) {
      const css = borderJsonCss(format.borders[side]);
      if (css) s.setProperty(`border-${side}`, css);
    }
    const diagonals = diagonalCss(themedBorders(cell.node.attrs.borders ?? {}, frame.theme));
    if (diagonals) diagonalStyle(s, diagonals);
    const box = cellBox(
      td,
      cell.node.attrs.textDirection,
      format.verticalAlign,
      frame.textHeight,
      doc,
    );
    // A vertical cell's box holds its blocks too.
    if (box !== td) box.setAttribute(FRAME_ATTR, "");
    box.append(...content(r, c));
    spaceVertically(box);
    tr.append(td);
  });
  return tr;
}

/**
 * Whether a covered cell at (`r`, `column`) is drawn by a cell above it here: the row above is
 * shown and its cell there is part of the merge (its first cell, or one drawn for it because
 * the first is on an earlier page).
 */
function mergeStartShown(frame: Frame, r: number, column: number, shown: readonly number[]) {
  if (!shown.includes(r - 1)) return false;
  const above = frame.rows[r - 1]?.cells.find((x) => x.column === column);
  return above?.vMerge === "restart" || above?.vMerge === "continue";
}

/** How many shown rows from `r` a cell at `column` covers (itself and the merge below it). */
function covered(frame: Frame, r: number, column: number, shown: readonly number[]): number {
  let n = 1;
  for (let below = r + 1; shown.includes(below); below++) {
    const cell = frame.rows[below]?.cells.find((x) => x.column === column);
    if (cell?.vMerge !== "continue") break;
    n++;
  }
  return n;
}

/**
 * The columns of `wrapper`, a table of `frame` drawn whole, as the browser laid them out, in
 * twips: from the edges of its cells (each cell is the grid columns it spans). Undefined when an
 * edge has no cell to read it from (a fixed table's are its grid: the caller does not ask).
 * @internal
 */
export function drawnColumns(
  frame: Frame,
  wrapper: HTMLElement,
  /** CSS px on screen per layout px (the view's zoom). */
  scale = 1,
): number[] | undefined {
  if (!frame.grid.length) return undefined;
  const edges = drawnEdges(frame, wrapper);
  const out: number[] = [];
  for (let k = 0; k < frame.grid.length; k++) {
    const left = edges.get(k);
    const right = edges.get(k + 1);
    if (left === undefined || right === undefined) return undefined;
    out.push(Math.max(Math.round((right - left) / scale / PX_PER_TWIP), 1));
  }
  return out;
}

/** Where each grid column of `frame` starts and the last ends (px on screen), by its cells. */
function drawnEdges(frame: Frame, wrapper: HTMLElement): Map<number, number> {
  const table = wrapper.querySelector(`:scope > table[${FRAME_ATTR}]`) as HTMLElement;
  const edges = new Map<number, number>();
  // The outer edges are the table's: a cell's box holds only half of a collapsed border.
  const box = table.getBoundingClientRect();
  edges.set(0, box.left);
  edges.set(frame.grid.length, box.right);
  for (const tr of bodyOf(wrapper).children as Iterable<HTMLElement>) {
    if (tr.hasAttribute(REPEATED_ATTR)) continue;
    const cells = (frame.rows[Number(tr.dataset.foliRow)] as FrameRow).cells;
    [...tr.children].forEach((td, i) => {
      const cell = cells[i];
      if (!cell || (td as HTMLElement).style.display === "none") return;
      const box = td.getBoundingClientRect();
      if (!edges.has(cell.column)) edges.set(cell.column, box.left);
      if (!edges.has(cell.column + cell.span)) edges.set(cell.column + cell.span, box.right);
    });
  }
  return edges;
}

/**
 * Whether `wrapper`, some rows of an autofit table laid out by themselves, comes to the `columns`
 * (twips) the whole table was drawn at. Not when a word in them makes its column wider, nor when
 * one elsewhere in the table does, nor when a row elsewhere has a thicker left or right outer
 * border: the browser takes part of a pixel from every column for it.
 * @internal
 */
export function keepsColumns(
  frame: Frame,
  wrapper: HTMLElement,
  columns: readonly number[],
  scale = 1,
): boolean {
  const edges = drawnEdges(frame, wrapper);
  let from = 0;
  let twips = 0;
  return columns.every((width, k) => {
    twips += width;
    const right = edges.get(k + 1);
    if (right === undefined) return true;
    const drawn = (right - (edges.get(from) as number)) / scale / PX_PER_TWIP;
    // Each column was rounded to a whole twip, and its edges to the browser's own unit.
    const same = Math.abs(drawn - twips) <= k + 1.5 - from;
    from = k + 1;
    twips = 0;
    return same;
  });
}
