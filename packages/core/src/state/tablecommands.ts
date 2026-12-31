/**
 * Table commands (10.7, ADR-0006): inserting a table, inserting and deleting rows and columns,
 * deleting a table; also inserting a horizontal rule (19.1). They act on the table around the
 * selection: the rectangle of a cell selection, or the cell holding the caret. Rows are inserted
 * and deleted as tracked changes while tracking (the rebuild records them, 10.6a), and so are a
 * table's style, cells' shading and header rows, as formatting changes (23.2). Column changes,
 * merging and splitting cells and column widths are not tracked by Foli, so they do not apply
 * while tracking.
 */
import { FoliDocumentError, Fragment, type Node, type NodeType, Slice } from "../model/index.js";
import { rearrange, tooLargeToCarry } from "../transform/rearrange.js";
import type { BorderJSON, MeasureJSON } from "../v3/document.js";
import { isThemeColor, type ThemeColorJSON, themeFill } from "../v3/themecolor.js";
import { attempt } from "./attempt.js";
import { deleteSelectionKeepingTables } from "./commands.js";
import { closeHistory } from "./history.js";
import { isShared } from "./ids.js";
import { MARK_ATTRS } from "./mark.js";
import { textWidthAt } from "./sections.js";
import { Selection } from "./selection.js";
import type { Command, EditorState, Transaction } from "./state.js";
import {
  CellSelection,
  cellDepth,
  coveringAt,
  coveringCell,
  emptyRowLike,
  type GridCell,
  gridOf,
  keepTablesApart,
  rowRestartingMerges,
} from "./tables.js";
import { trackState } from "./track.js";
import { splitAttrs, withEnvelope, wordContext } from "./word.js";
import { ensureStyle } from "./wordformat.js";

/** Word's limits: 63 columns; rows are bounded here to keep a table insert reasonable. @internal */
export const MAX_COLUMNS = 63;
/** @internal */
export const MAX_ROWS = 1000;

/** @internal */
export const tracking = (state: EditorState) => trackState(state)?.on === true;
/** Word's largest measure in twips (22 inches). @internal */
export const MAX_TWIPS = 31_680;

/** `attempt`, as its own undo step (never joined with the typing or command before it). @internal */
export const apply = (
  state: EditorState,
  dispatch: ((tr: Transaction) => void) | undefined,
  build: (tr: Transaction) => void,
) =>
  attempt(state, dispatch, (tr) => {
    tr.setMeta(closeHistory, true);
    build(tr);
  });

/**
 * An empty paragraph like a cell's last one (a cell always ends with a paragraph): its
 * properties, not what only that paragraph has (its identity, revisions, section).
 * @internal
 */
export function emptyLike(cell: Node, paragraph: NodeType): Node {
  const last = cell.lastChild;
  if (last?.type !== paragraph) return paragraph.create();
  const own = Object.fromEntries(MARK_ATTRS.map((key) => [key, null]));
  return paragraph.create({ ...last.attrs, ...own, attributes: null });
}

/** The table around the selection and the rectangle of grid rows and columns it covers. @internal */
export interface Around {
  table: Node;
  /** The position before the table. */
  pos: number;
  grid: GridCell[];
  top: number;
  bottom: number;
  left: number;
  right: number;
}

/** @internal */
export function around(state: EditorState): Around | null {
  const { selection } = state;
  let cells: number[];
  let $cell: ReturnType<typeof state.doc.resolve>;
  if (selection instanceof CellSelection) {
    cells = [...selection.cells];
    $cell = selection.$anchor;
  } else {
    const depth = cellDepth(selection.$from);
    if (depth < 0) return null;
    const pos = selection.$from.before(depth);
    cells = [pos];
    $cell = state.doc.resolve(pos);
  }
  const tableDepth = $cell.depth - 1;
  const table = $cell.node(tableDepth);
  const pos = $cell.before(tableDepth);
  const grid = gridOf(table, pos);
  const chosen = grid.filter((c) => cells.includes(c.pos));
  // A caret in a cell a merge covers: the merge's cell.
  const covering = chosen.length ? undefined : coveringCell(table, pos, grid, cells[0] as number);
  if (covering) chosen.push(covering);
  if (!chosen.length) return null;
  return {
    table,
    pos,
    grid,
    top: Math.min(...chosen.map((c) => c.row)),
    bottom: Math.max(...chosen.map((c) => c.row + c.rowSpan - 1)),
    left: Math.min(...chosen.map((c) => c.column)),
    right: Math.max(...chosen.map((c) => c.column + c.span - 1)),
  };
}

/**
 * The table around the cell at `pos`, as `around` gives it for a caret in it.
 * @internal
 */
export function aroundCell(doc: Node, pos: number): Around | null {
  if (pos < 0 || pos > doc.content.size || doc.nodeAt(pos)?.type.name !== "tableCell") return null;
  const $cell = doc.resolve(pos);
  const table = $cell.node($cell.depth - 1);
  const start = $cell.before($cell.depth - 1);
  const grid = gridOf(table, start);
  const at = grid.find((c) => c.pos === pos);
  if (!at) return null;
  return {
    table,
    pos: start,
    grid,
    top: at.row,
    bottom: at.row + at.rowSpan - 1,
    left: at.column,
    right: at.column + at.span - 1,
  };
}

/** A row's cells with the grid column each starts at. @internal */
export function placed(row: Node): { cell: Node; column: number; span: number }[] {
  const out: { cell: Node; column: number; span: number }[] = [];
  let column = (row.attrs.gridBefore as number | null) ?? 0;
  row.forEach((cell) => {
    const span = (cell.attrs.gridSpan as number | null) ?? 1;
    out.push({ cell, column, span });
    column += span;
  });
  return out;
}

/** The position before row `index` of the table at `pos`. @internal */
export function rowPos(table: Node, pos: number, index: number): number {
  let at = pos + 1;
  for (let i = 0; i < index; i++) at += table.child(i).nodeSize;
  return at;
}

/** The caret at the start of the first paragraph of the cell at `cellPos`. @internal */
export const caretIn = (tr: Transaction, cellPos: number) =>
  tr.setSelection(Selection.near(tr.doc.resolve(cellPos + 1), 1));

/** The caret in the first cell of the row at `rowPos` that no merge covers (a covered cell is not drawn). */
function caretInRow(tr: Transaction, rowPos: number): void {
  const row = tr.doc.nodeAt(rowPos) as Node;
  let cellPos = rowPos + 1;
  for (let i = 0; i < row.childCount - 1 && row.child(i).attrs.vMerge === "continue"; i++)
    cellPos += row.child(i).nodeSize;
  caretIn(tr, cellPos);
}

/**
 * Inserts a table of `rows` × `columns` empty cells at the caret, as Word does: before the
 * paragraph at its start, after it at its end, else between its two halves; a paragraph
 * follows it where nothing would. Its columns share the text width; it has Word's "Table Grid"
 * style (added to the document when missing) and Word's Table Style Options (header row, first
 * column, banded rows). The caret goes into its first cell. With `size` (twips), as wide and its
 * rows at least as high as that together: Word's Draw Table (53.6).
 */
export function insertTable(
  rows: number,
  columns: number,
  size?: { width: number; height: number },
): Command {
  return (state, dispatch) => {
    const { table, tableRow, tableCell, paragraph } = state.schema.nodes;
    const context = wordContext(state);
    if (!table || !tableRow || !tableCell || !paragraph || !context) return false;
    const valid = (n: number, max: number) => Number.isInteger(n) && n >= 1 && n <= max;
    if (!valid(rows, MAX_ROWS) || !valid(columns, MAX_COLUMNS)) return false;
    if (!state.selection.$from.parent.isTextblock) return false;
    const style = ensureStyle(state, "Table Grid", "table", context.envelope, !!dispatch);
    return apply(state, dispatch, (tr) => {
      if (!tr.selection.empty) deleteSelectionKeepingTables(tr);
      const $pos = tr.selection.$from;
      if (!$pos.parent.isTextblock) throw new RangeError("No paragraph at the caret");
      let at: number;
      if ($pos.parentOffset === 0) at = $pos.before();
      // While tracking, after the paragraph: a tracked split would stay when the table is
      // rejected.
      else if ($pos.parentOffset === $pos.parent.content.size || tracking(state)) at = $pos.after();
      else {
        // As Enter splits: the first half gets a new paragraph mark, the second keeps it.
        const { before, after } = splitAttrs(context, $pos.parent, false);
        tr.split($pos.pos, 1, [{ type: $pos.parent.type, attrs: after }]);
        if (before) tr.setNodeMarkup($pos.before(), $pos.parent.type, before);
        at = $pos.pos + 1;
      }
      // The text width where it goes: after a section's last paragraph, the next section's.
      const text = textWidthAt(state, at, tr.doc);
      const total = size ? Math.min(Math.max(size.width, MIN_COLUMN), MAX_TWIPS) : text;
      const each = Math.max(Math.floor(total / columns), 1);
      const cell = tableCell.create({ width: { value: each, type: "dxa" } }, paragraph.create());
      const height = size && Math.min(Math.max(Math.round(size.height / rows), 1), MAX_TWIPS);
      const row = tableRow.create(
        height ? { height: { value: height, rule: "atLeast" } } : null,
        Array.from({ length: columns }, () => cell),
      );
      const node = table.create(
        {
          style: style?.id ?? null,
          grid: Array.from({ length: columns }, () => each),
          look: { ...WORD_LOOK },
        },
        Array.from({ length: rows }, () => row),
      );
      // A paragraph after it where nothing follows (a cell's last block, the body's end).
      const $at = tr.doc.resolve(at);
      const last = $at.index() === $at.parent.childCount;
      tr.insert(at, last ? Fragment.from([node, paragraph.create()]) : node);
      keepTablesApart(tr);
      if (style && style.envelope !== context.envelope) withEnvelope(tr, style.envelope);
      caretIn(tr, at + 2);
    });
  };
}

/** Word's horizontal rule: an empty paragraph with a bottom border (what typing `---` makes). */
const HORIZONTAL_RULE = { style: "single", size: 6, space: 1, color: "auto" } as const;

/**
 * Inserts a horizontal rule at the caret: an empty paragraph whose bottom border is Word's rule
 * (single, ¾ pt, 1 pt from the text), before the paragraph at its start, else after the caret's text,
 * which goes on in the paragraph after the rule (as Enter twice would split it, so rejecting a
 * tracked rule joins the text again). The caret goes to the block after it.
 */
export const insertHorizontalRule: Command = (state, dispatch) => {
  const { paragraph } = state.schema.nodes;
  const context = wordContext(state);
  if (!paragraph || !context || !state.selection.$from.parent.isTextblock) return false;
  const borders = { bottom: { ...HORIZONTAL_RULE } };
  const controls = state.selection.$from.parent.attrs.controls ?? null;
  return apply(state, dispatch, (tr) => {
    if (!tr.selection.empty) deleteSelectionKeepingTables(tr);
    const $pos = tr.selection.$from;
    if (!$pos.parent.isTextblock) throw new RangeError("No paragraph at the caret");
    if ($pos.parentOffset === 0) {
      tr.insert($pos.before(), paragraph.create({ borders, controls }));
    } else {
      // Two splits, as Enter makes them: the text before and the rule get new paragraph marks,
      // the text after keeps the original one.
      // At the end, the text after is a new paragraph in the style that follows (as Enter).
      const atEnd = $pos.parentOffset === $pos.parent.content.size;
      const { before, after } = splitAttrs(context, $pos.parent, atEnd);
      tr.split($pos.pos, 1, [{ type: $pos.parent.type, attrs: after }]);
      tr.split($pos.pos + 2, 1, [{ type: $pos.parent.type, attrs: after }]);
      if (before) tr.setNodeMarkup($pos.before(), $pos.parent.type, before);
      // The rule's own paragraph: none of the split text's properties, but its controls.
      tr.setNodeMarkup($pos.pos + 1, paragraph, { borders, controls }, []);
    }
    tr.setSelection(Selection.near(tr.doc.resolve(tr.mapping.map($pos.pos, 1)), 1));
  });
};

/**
 * Inserts an empty row above the selection's first row (`dir` -1) or below its last (1), like
 * that row (its cells' properties, no content); a vertical merge running across it goes on
 * through the new row. While tracking, the row is a tracked insertion. `cell`: beside the cell at
 * that position, not the selection.
 */
export function insertRow(dir: -1 | 1, cell?: number): Command {
  return (state, dispatch) => {
    const found = cell === undefined ? around(state) : aroundCell(state.doc, cell);
    if (!found) return false;
    const { table, pos } = found;
    const index = dir < 0 ? found.top : found.bottom;
    const reference = table.child(index);
    const plain = emptyRowLike(reference);
    if (!plain) return false;
    // A merge goes on through the new row where the row past it continues it (below) or the
    // reference row is itself continued (above).
    const beyond = dir > 0 ? table.maybeChild(index + 1) : null;
    const continued = new Set(
      (dir > 0 ? (beyond ? placed(beyond) : []) : placed(reference))
        .filter((p) => p.cell.attrs.vMerge === "continue")
        .map((p) => p.column),
    );
    const cells: Node[] = [];
    const refPlaced = placed(reference);
    plain.forEach((cell, _o, i) => {
      const { column, cell: ref } = refPlaced[i] as (typeof refPlaced)[number];
      const merged = continued.has(column) && ref.attrs.vMerge !== null;
      cells.push(
        merged ? cell.type.create({ ...cell.attrs, vMerge: "continue" }, cell.content) : cell,
      );
    });
    // Header rows are a run from the table's top: a row put above or among them is one too.
    const header = reference.attrs.header && (dir < 0 || beyond?.attrs.header);
    const row = plain.type.create(
      header ? { ...plain.attrs, header: reference.attrs.header } : plain.attrs,
      cells,
    );
    const at = dir < 0 ? rowPos(table, pos, index) : rowPos(table, pos, index + 1);
    return apply(state, dispatch, (tr) => {
      tr.insert(at, row);
      caretInRow(tr, at);
    });
  };
}

/**
 * Deletes the selection's rows (the whole table when they are all its rows). A vertical merge
 * starting in a deleted row goes on from the first row kept, with its content. While tracking,
 * the rows are tracked deletions instead.
 */
export const deleteRows: Command = (state, dispatch) => {
  const found = around(state);
  if (!found) return false;
  const { table, pos, top, bottom } = found;
  if (top === 0 && bottom === table.childCount - 1) return deleteTable(state, dispatch);
  const from = rowPos(table, pos, top);
  const to = rowPos(table, pos, bottom + 1);
  return apply(state, dispatch, (tr) => {
    // Merges cut at their start: the first kept row's covered cell starts them again.
    // While tracking the rows stay: the merge is restarted when their deletion is accepted.
    const next = tracking(state) ? null : rowRestartingMerges(table, top, bottom);
    if (next) {
      const slice = new Slice(Fragment.from(next), 0, 0);
      tr.replace(from, to + table.child(bottom + 1).nodeSize, slice);
    } else tr.delete(from, to);
    // The first row not marked deleted after the deleted ones (while tracking they all stay),
    // or before them when there is none; any row left when every one is marked deleted.
    const rows = [...Array(table.childCount).keys()];
    const others = [...rows.slice(bottom + 1), ...rows.slice(0, top).reverse()];
    const kept = others.find(
      (r) => !(table.child(r).attrs.revision as { deletion?: unknown } | null)?.deletion,
    );
    caretInRow(tr, tr.mapping.map(rowPos(table, pos, kept ?? (others[0] as number)), -1));
  });
};

/** Deletes the table around the selection (while tracking, its rows are tracked deletions). */
export const deleteTable: Command = (state, dispatch) => {
  const found = around(state);
  if (!found) return false;
  const { table, pos } = found;
  return apply(state, dispatch, (tr) => {
    tr.delete(pos, pos + table.nodeSize);
    keepTablesApart(tr);
    tr.setSelection(Selection.near(tr.doc.resolve(tr.mapping.map(pos)), 1));
  });
};

/** The table at `pos` rebuilt with each row passed through `row` (null: the row goes). @internal */
export function rebuild(
  table: Node,
  attrs: Node["attrs"],
  row: (row: Node, index: number) => Node | null,
): Node | null {
  const rows: Node[] = [];
  table.forEach((r, _o, i) => {
    const next = row(r, i);
    if (next) rows.push(next);
  });
  return rows.length ? table.type.create(attrs, rows) : null;
}

/** A cell's `width` in twips set to the grid columns it spans, when it gives one in twips. */
/**
 * A cell's `width` set in twips to the grid columns it spans, whatever it was (a percent or auto
 * width would keep Word from showing a column set by a command: 36.4's review).
 * @internal
 */
export function twipsWidthFor(
  attrs: Node["attrs"],
  grid: readonly number[],
  column: number,
  span: number,
) {
  if (grid.length < column + span) return attrs;
  const value = grid.slice(column, column + span).reduce((a, b) => a + b, 0);
  return { ...attrs, width: { value: Math.min(Math.max(value, 0), MAX_TWIPS), type: "dxa" } };
}

function widthFor(attrs: Node["attrs"], grid: readonly number[], column: number, span: number) {
  const width = attrs.width as { value: number; type: string } | null;
  if (width?.type !== "dxa" || grid.length < column + span) return attrs;
  const value = grid.slice(column, column + span).reduce((a, b) => a + b, 0);
  return { ...attrs, width: { value: Math.min(Math.max(value, 0), MAX_TWIPS), type: "dxa" } };
}

/**
 * Whether `from..to` is too much for one change to carry to the others who edit `state`: their
 * session would refuse it, and this editor would send nothing any more.
 * @internal
 */
export const tooLargeToShare = (state: EditorState, from: number, to: number): boolean =>
  isShared(state) && tooLargeToCarry(state.doc, from, to);

/** Replaces the table at `pos` with `next` and puts the caret in its cell at `row`, `column`. @internal */
export function replaceTable(
  tr: Transaction,
  pos: number,
  old: Node,
  next: Node,
  row: number,
  column: number,
) {
  tr.step(rearrange(tr.doc, pos, pos + old.nodeSize, Fragment.from(next)));
  const grid = gridOf(next, pos);
  const at =
    grid.find(
      (c) =>
        c.row <= row && row < c.row + c.rowSpan && c.column <= column && column < c.column + c.span,
    ) ?? grid[0];
  if (at) caretIn(tr, at.pos);
}

/**
 * Inserts an empty column left of the selection's first column (`dir` -1) or right of its last
 * (1), as wide as that column: a cell spanning the boundary grows by it; the new cells take
 * their neighbour's properties (a vertical merge too). Not while tracking (Foli does not
 * record column changes yet). `cell`: beside the cell at that position, not the selection.
 */
export function insertColumn(dir: -1 | 1, cell?: number): Command {
  return (state, dispatch) => {
    if (tracking(state)) return false;
    const found = cell === undefined ? around(state) : aroundCell(state.doc, cell);
    const paragraph = state.schema.nodes.paragraph;
    if (!found || !paragraph) return false;
    const { table, pos, top } = found;
    const at = dir < 0 ? found.left : found.right + 1;
    const oldGrid = table.attrs.grid as number[];
    const columns = Math.max(oldGrid.length, ...found.grid.map((c) => c.column + c.span));
    if (columns >= MAX_COLUMNS) return false;
    // A table without a grid (widths left to Word) keeps none.
    const width = oldGrid[dir < 0 ? found.left : found.right] ?? 0;
    const grid =
      oldGrid.length >= columns ? [...oldGrid.slice(0, at), width, ...oldGrid.slice(at)] : oldGrid;
    const next = rebuild(table, { ...table.attrs, grid, gridExt: null }, (row) => {
      const cells = placed(row);
      const before = (row.attrs.gridBefore as number | null) ?? 0;
      const end = cells.length
        ? (cells[cells.length - 1] as (typeof cells)[number]).column +
          (cells[cells.length - 1] as (typeof cells)[number]).span
        : before;
      if (at < before)
        return row.type.create({ ...row.attrs, gridBefore: before + 1 }, row.content);
      // Past the row's cells: its empty columns after them widen where they reach the new
      // column's place; a row ending before it stays short (as Word leaves it).
      if (at > end) {
        const after = (row.attrs.gridAfter as number | null) ?? 0;
        return at > end + after
          ? row
          : row.type.create({ ...row.attrs, gridAfter: after + 1 }, row.content);
      }
      const out: Node[] = [];
      // The neighbour on the selection's side: the cell starting at the boundary (left) or
      // ending at it (right).
      const neighbour =
        cells.find((c) => (dir < 0 ? c.column === at : c.column + c.span === at)) ??
        cells.find((c) => c.column === at) ??
        cells[cells.length - 1];
      const fresh = (ref: Node) => {
        const first = ref.firstChild;
        const own =
          first?.type === paragraph ? { ...first.attrs, attributes: null, revision: null } : null;
        const attrs = widthFor({ ...ref.attrs, gridSpan: null }, grid, at, 1);
        return ref.type.create(attrs, paragraph.create(own));
      };
      for (const c of cells) {
        if (c.column < at && at < c.column + c.span) {
          // Spans the boundary: one column wider.
          out.push(
            c.cell.type.create(
              widthFor({ ...c.cell.attrs, gridSpan: c.span + 1 }, grid, c.column, c.span + 1),
              c.cell.content,
            ),
          );
          continue;
        }
        if (c.column === at && neighbour) out.push(fresh(neighbour.cell));
        out.push(c.cell);
      }
      if (at === end && neighbour) out.push(fresh(neighbour.cell));
      return row.type.create(row.attrs, out);
    });
    if (!next) return false;
    return apply(state, dispatch, (tr) => replaceTable(tr, pos, table, next, top, at));
  };
}

/**
 * Deletes the selection's columns (the whole table when they are all its columns): cells in
 * them go, cells spanning into them narrow, a row left with no cell goes. Not while tracking.
 */
export const deleteColumns: Command = (state, dispatch) => {
  if (tracking(state)) return false;
  const found = around(state);
  if (!found) return false;
  const { table, pos, top, left, right } = found;
  const oldGrid = table.attrs.grid as number[];
  const width = Math.max(oldGrid.length, ...found.grid.map((c) => c.column + c.span));
  if (left === 0 && right >= width - 1) return deleteTable(state, dispatch);
  const removed = right - left + 1;
  const grid = [...oldGrid.slice(0, left), ...oldGrid.slice(right + 1)];
  const overlap = (from: number, span: number) =>
    Math.max(0, Math.min(from + span - 1, right) - Math.max(from, left) + 1);
  const next = rebuild(table, { ...table.attrs, grid, gridExt: null }, (row) => {
    const before = (row.attrs.gridBefore as number | null) ?? 0;
    const cells: Node[] = [];
    let column = before - overlap(0, before);
    for (const c of placed(row)) {
      const span = c.span - overlap(c.column, c.span);
      if (span <= 0) continue;
      cells.push(
        c.cell.type.create(
          widthFor({ ...c.cell.attrs, gridSpan: span > 1 ? span : null }, grid, column, span),
          c.cell.content,
        ),
      );
      column += span;
    }
    if (!cells.length) return null;
    const cellsEnd = placed(row).reduce((end, c) => Math.max(end, c.column + c.span), before);
    const after = (row.attrs.gridAfter as number | null) ?? 0;
    const afterLeft = after - overlap(cellsEnd, after);
    return row.type.create(
      {
        ...row.attrs,
        gridBefore: before - overlap(0, before) || null,
        gridAfter: afterLeft || null,
      },
      cells,
    );
  });
  if (!next) return deleteTable(state, dispatch);
  return apply(state, dispatch, (tr) =>
    replaceTable(tr, pos, table, next, top, Math.min(left, width - removed - 1)),
  );
};

// ---- Cells and properties (10.7b) --------------------------------------------------------------

/** A cell holding only one empty paragraph. @internal */
export const blank = (cell: Node) =>
  cell.childCount === 1 && !!cell.firstChild?.isTextblock && !cell.firstChild.content.size;

/**
 * Merges the selected cells into one, as Word does: the rectangle's first cell spans its columns
 * (`gridSpan`) and, over several rows, starts a vertical merge the rows below continue; it holds
 * the text of every selected cell in order. Applies to a cell selection whose rectangle cells
 * fill. Not while tracking.
 */
export const mergeCells: Command = (state, dispatch) => {
  if (tracking(state) || !(state.selection instanceof CellSelection)) return false;
  const found = around(state);
  const next = found && mergedTable(found);
  if (!next) return false;
  const { table, pos, top, left } = found;
  return apply(state, dispatch, (tr) => replaceTable(tr, pos, table, next, top, left));
};

/**
 * The table with the rectangle's cells merged into its first; null where cells do not fill it.
 * @internal
 */
export function mergedTable(found: Around): Node | null {
  const { table, grid, top, bottom, left, right } = found;
  const { paragraph } = table.type.schema.nodes;
  if (!paragraph) return null;
  const width = right - left + 1;
  const inside = grid.filter(
    (c) => c.row >= top && c.row <= bottom && c.column >= left && c.column <= right,
  );
  if (inside.length < 2) return null;
  // Every grid place of the rectangle has a cell (no row starts or ends inside it).
  const area = inside.reduce((sum, c) => sum + c.span * c.rowSpan, 0);
  if (area !== width * (bottom - top + 1)) return null;
  // Every cell's blocks, row by row (a covered cell's own text too: nothing is dropped).
  const content: Node[] = [];
  for (let r = top; r <= bottom; r++)
    for (const c of placed(table.child(r)))
      if (c.column >= left && c.column <= right && !blank(c.cell))
        c.cell.forEach((block) => {
          content.push(block);
        });
  if (!content.length || !content[content.length - 1]?.isTextblock)
    content.push(paragraph.create());
  const tableGrid = table.attrs.grid as number[];
  return rebuild(table, table.attrs, (row, r) => {
    if (r < top || r > bottom) return row;
    const cells: Node[] = [];
    let merged = false;
    for (const c of placed(row)) {
      if (c.column < left || c.column > right) {
        cells.push(c.cell);
        continue;
      }
      if (merged) continue;
      merged = true;
      const attrs = widthFor(
        {
          ...c.cell.attrs,
          gridSpan: width > 1 ? width : null,
          vMerge: bottom > top ? (r === top ? "restart" : "continue") : null,
        },
        tableGrid,
        left,
        width,
      );
      cells.push(
        c.cell.type.create(
          attrs,
          r === top ? Fragment.from(content) : emptyLike(c.cell, paragraph),
        ),
      );
    }
    return row.type.create(row.attrs, cells);
  });
}

/**
 * Splits the selected merged cells back into their grid's cells (a horizontal span into one
 * cell per column, a vertical merge into one cell per row); the text stays in the first.
 * Applies where a selected cell is merged. Not while tracking.
 */
export const splitCell: Command = (state, dispatch) => {
  if (tracking(state)) return false;
  const found = around(state);
  const paragraph = state.schema.nodes.paragraph;
  if (!found || !paragraph) return false;
  const { table, pos, grid, top, bottom, left, right } = found;
  const split = new Set(
    grid
      .filter(
        (c) =>
          (c.span > 1 || c.rowSpan > 1) &&
          c.row >= top &&
          c.row <= bottom &&
          c.column >= left &&
          c.column <= right,
      )
      .map((c) => c.pos),
  );
  if (!split.size) return false;
  const tableGrid = table.attrs.grid as number[];
  const next = rebuild(table, table.attrs, (row, r) => {
    const cells: Node[] = [];
    for (const c of placed(row)) {
      const owner = coveringAt(grid, r, c.column);
      if (!owner || !split.has(owner.pos)) {
        cells.push(c.cell);
        continue;
      }
      for (let i = 0; i < c.span; i++) {
        const attrs = widthFor(
          { ...c.cell.attrs, gridSpan: null, vMerge: null },
          tableGrid,
          c.column + i,
          1,
        );
        // The merge's text stays in its first cell; a covered cell's own text (which Word does
        // not show) stays in its cell.
        const keep = i === 0 && (r === owner.row || !blank(c.cell));
        cells.push(c.cell.type.create(attrs, keep ? c.cell.content : emptyLike(c.cell, paragraph)));
      }
    }
    return row.type.create(row.attrs, cells);
  });
  if (!next) return false;
  return apply(state, dispatch, (tr) => replaceTable(tr, pos, table, next, top, left));
};

/** Whether the selection's rows are all header rows (repeated on each page). */
export function isHeaderRow(state: EditorState): boolean {
  const found = around(state);
  if (!found) return false;
  for (let r = found.top; r <= found.bottom; r++)
    if (found.table.child(r).attrs.header !== true) return false;
  return true;
}

/**
 * Makes the selection's rows header rows, with every row above them (Word repeats only a run of
 * rows from the table's top), or, when they all are, makes them and the header rows below them
 * ordinary rows. While tracking, a tracked formatting change of each row (`w:trPrChange`).
 */
export const toggleHeaderRow: Command = (state, dispatch) => {
  const found = around(state);
  if (!found) return false;
  const { table, pos, top, bottom } = found;
  const on = !isHeaderRow(state);
  return apply(state, dispatch, (tr) => {
    for (let r = 0; r < table.childCount; r++) {
      const row = table.child(r);
      const header = row.attrs.header === true;
      const value = on ? (r <= bottom ? true : header) : r >= top ? false : header;
      if (value !== header)
        tr.setNodeMarkup(rowPos(table, pos, r), row.type, {
          ...row.attrs,
          header: value || null,
        });
    }
  });
};

/**
 * The table styles one can pick: the document's but Normal Table, with Word's Table Grid where
 * it lacks it.
 */
export function tableStyles(state: EditorState): string[] {
  const styles = wordContext(state)?.envelope.styles ?? [];
  // Normal Table is not offered, as in Word's gallery (setTableStyle still takes it).
  const names = styles
    .filter((s) => s.type === "table" && s.name && s.name.toLowerCase() !== "normal table")
    .map((s) => s.name as string);
  return names.some((n) => n.toLowerCase() === "table grid") ? names : [...names, "Table Grid"];
}

/** The name of the style of the table around the selection (null: none, or no table). */
export function tableStyleAt(state: EditorState): string | null {
  // O(depth): the table above the selection's cell, not its grid (runs after every transaction).
  const { selection } = state;
  let table: Node | undefined;
  if (selection instanceof CellSelection)
    table = selection.$anchor.node(selection.$anchor.depth - 1);
  else {
    const depth = cellDepth(selection.$from);
    if (depth >= 0) table = selection.$from.node(depth - 2);
  }
  const id = table?.attrs.style as string | null | undefined;
  if (!id) return null;
  return wordContext(state)?.envelope.styles.find((s) => s.id === id)?.name ?? null;
}

/**
 * Gives the table around the selection the table style named `name` (Word's Table Grid is
 * added when missing; any other must exist), or none. While tracking, a tracked formatting
 * change of the table (`w:tblPrChange`).
 */
export function setTableStyle(name: string | null): Command {
  return (state, dispatch) => {
    const found = around(state);
    const context = wordContext(state);
    if (!found || !context) return false;
    const style =
      name === null ? null : ensureStyle(state, name, "table", context.envelope, !!dispatch);
    if (name !== null && !style) return false;
    // A built-in of another type (a heading's) is not a table style.
    if (style && style.envelope.styles.find((s) => s.id === style.id)?.type !== "table")
      return false;
    const { table, pos } = found;
    return apply(state, dispatch, (tr) => {
      tr.setNodeMarkup(pos, table.type, { ...table.attrs, style: style?.id ?? null });
      if (style && style.envelope !== context.envelope) withEnvelope(tr, style.envelope);
    });
  };
}

/**
 * Table Design's Table Style Options (36.2): which of the table style's conditional formats
 * apply (`w:tblLook`), by Word's names. Without a `w:tblLook` none of the first or last rows and
 * columns apply and both bandings do, as the resolver reads it.
 */
export interface TableStyleOptions {
  headerRow: boolean;
  totalRow: boolean;
  bandedRows: boolean;
  firstColumn: boolean;
  lastColumn: boolean;
  bandedColumns: boolean;
}

/** What Word 16's Insert Table writes (`w:tblLook w:val="04A0"`). @internal */
export const WORD_LOOK = {
  firstRow: true,
  lastRow: false,
  firstColumn: true,
  lastColumn: false,
  noHBand: false,
  noVBand: true,
} as const;

/** The Table Style Options of the table around the selection (null: no table). */
export function tableStyleOptions(state: EditorState): TableStyleOptions | null {
  const { selection } = state;
  let table: Node | undefined;
  if (selection instanceof CellSelection)
    table = selection.$anchor.node(selection.$anchor.depth - 1);
  else {
    const depth = cellDepth(selection.$from);
    if (depth >= 0) table = selection.$from.node(depth - 2);
  }
  if (!table) return null;
  const look = (table.attrs.look ?? {}) as Partial<Record<keyof typeof WORD_LOOK, boolean>>;
  return {
    headerRow: look.firstRow === true,
    totalRow: look.lastRow === true,
    bandedRows: look.noHBand !== true,
    firstColumn: look.firstColumn === true,
    lastColumn: look.lastColumn === true,
    bandedColumns: look.noVBand !== true,
  };
}

/**
 * Turns Table Style Options on or off for the table around the selection (Word writes all six
 * of `w:tblLook`'s attributes, so the table's look says each). While tracking, a tracked
 * formatting change of the table (`w:tblPrChange`).
 */
export function setTableStyleOptions(change: Partial<TableStyleOptions>): Command {
  return (state, dispatch) => {
    const found = around(state);
    const now = tableStyleOptions(state);
    if (!found || !now) return false;
    const next = { ...now, ...change };
    const look = {
      firstRow: next.headerRow,
      lastRow: next.totalRow,
      firstColumn: next.firstColumn,
      lastColumn: next.lastColumn,
      noHBand: !next.bandedRows,
      noVBand: !next.bandedColumns,
    };
    const { table, pos } = found;
    return apply(state, dispatch, (tr) => {
      tr.setNodeMarkup(pos, table.type, { ...table.attrs, look });
    });
  };
}

/**
 * Shades the selected cells with `fill` (`RRGGBB`; `theme`: the color of the theme that it is),
 * or takes their shading off (null). While
 * tracking, a tracked formatting change of each cell (`w:tcPrChange`).
 */
export function setCellShading(fill: string | null, theme?: ThemeColorJSON): Command {
  return (state, dispatch) => {
    if (fill !== null && !/^[0-9A-Fa-f]{6}$/.test(fill)) return false;
    if (theme && !isThemeColor(theme)) return false;
    const found = around(state);
    if (!found) return false;
    const { table, pos, top, bottom, left, right } = found;
    const shading =
      fill === null
        ? null
        : {
            pattern: "clear",
            color: "auto",
            fill: fill.toUpperCase(),
            ...(theme ? themeFill(theme) : {}),
          };
    return apply(state, dispatch, (tr) => {
      // Every cell of the rectangle, the ones a merge covers too: Word paints each row's part of
      // a merged cell from its own properties.
      for (let r = top; r <= bottom; r++) {
        let at = rowPos(table, pos, r) + 1;
        for (const c of placed(table.child(r))) {
          if (c.column >= left && c.column <= right)
            tr.setNodeMarkup(at, c.cell.type, { ...c.cell.attrs, shading });
          at += c.cell.nodeSize;
        }
      }
    });
  };
}

/** The narrowest a column gets by dragging its border, in twips (0.1 inch). @internal */
export const MIN_COLUMN = 144;

/**
 * The grid column whose right border `setColumnWidth` moves for the selection (the last column
 * it covers), with its table's position, its width and the widths it may take (`min`, `max`; the
 * next column keeps 0.1 inch), in twips; null outside a table (19.4: what a keyboard's column
 * width dialog sets). `max` is below `min` when the two columns have no room to give.
 */
export function columnAt(
  state: EditorState,
): { pos: number; column: number; width: number; min: number; max: number } | null {
  const found = around(state);
  if (!found) return null;
  const grid = found.table.attrs.grid as number[];
  const width = grid[found.right];
  if (width === undefined) return null;
  const after = grid[found.right + 1];
  const max = after === undefined ? MAX_TWIPS : width + after - MIN_COLUMN;
  return { pos: found.pos, column: found.right, width, min: MIN_COLUMN, max };
}

/**
 * Sets grid column `column` of the table at `pos` to `width` twips, as dragging its right border
 * does in Word: the column after it gives or takes the difference (the table keeps its width),
 * neither narrower than 0.1 inch; the last column's border widens or narrows the table. The
 * widths in twips of the cells over those columns follow. Not while tracking.
 *
 * `columns`: the widths the columns are drawn at, when that is not the table's grid (a table the
 * view fitted to its page, 47.2): `width` is one of them moved, and they become the grid.
 */
export function setColumnWidth(
  pos: number,
  column: number,
  width: number,
  columns?: readonly number[],
): Command {
  return (state, dispatch) => {
    if (tracking(state)) return false;
    const table = state.doc.nodeAt(pos);
    if (table?.type.name !== "table" || !Number.isFinite(width)) return false;
    const saved = table.attrs.grid as number[];
    const fitted = columns?.length === saved.length && columns.every((w) => w > 0);
    const grid = fitted ? columns.map(Math.round) : [...saved];
    const old = grid[column];
    if (old === undefined) return false;
    const after = grid[column + 1];
    // Two columns too narrow to give each other anything.
    if (after !== undefined && old + after < 2 * MIN_COLUMN) return false;
    let next = Math.min(Math.max(Math.round(width), MIN_COLUMN), MAX_TWIPS);
    if (after !== undefined) next = Math.min(next, old + after - MIN_COLUMN);
    if (next === old) return false;
    if (after !== undefined) grid[column + 1] = after - (next - old);
    grid[column] = next;
    // The last column's border: a table width in twips grows or shrinks with it.
    const tableWidth = table.attrs.width as { value: number; type: string } | null;
    const widthAttr =
      after === undefined && tableWidth?.type === "dxa"
        ? {
            value: Math.min(
              Math.max(fitted ? sum(grid) : tableWidth.value + next - old, 0),
              MAX_TWIPS,
            ),
            type: "dxa",
          }
        : tableWidth;
    let rebuilt: Node | null;
    try {
      rebuilt = rebuild(table, { ...table.attrs, grid, gridExt: null, width: widthAttr }, (row) =>
        row.type.create(
          row.attrs,
          placed(row).map((c) =>
            c.cell.type.create(
              c.column <= column + 1 && column <= c.column + c.span - 1
                ? twipsWidthFor(c.cell.attrs, grid, c.column, c.span)
                : widthFor(c.cell.attrs, grid, c.column, c.span),
              c.cell.content,
            ),
          ),
        ),
      );
    } catch (error) {
      // A grid the schema does not take (a width out of its range): the drag does not apply.
      if (error instanceof FoliDocumentError) return false;
      throw error;
    }
    if (!rebuilt) return false;
    return apply(state, dispatch, (tr) => {
      const selection = tr.selection.toJSON();
      tr.step(rearrange(tr.doc, pos, pos + table.nodeSize, Fragment.from(rebuilt)));
      // The same shape: the selection stays where it was.
      tr.setSelection(Selection.fromJSON(tr.doc, selection));
    });
  };
}

// ---- Table Properties (36.3) -------------------------------------------------------------------

/** A side's measure (`w:tblCellMar`, `w:tcMar`): twips. */
type Margins = Partial<Record<"top" | "left" | "bottom" | "right", number>>;

/**
 * What Word's Table Properties dialog shows for the selection (36.3): the table's, the selected
 * rows' and the selected cells' properties as their own attributes give them; a value the
 * selected rows or cells differ in is `undefined` (Word's blank field). Widths are `MeasureJSON`
 * (twips, or fiftieths of a percent), null for none set.
 */
export interface TableProperties {
  /** Preferred width (`w:tblW`); null: none (auto). */
  width: MeasureJSON | null;
  justification: "left" | "center" | "right";
  /** Indent from left (`w:tblInd`), twips. */
  indent: number;
  /** Word's Text wrapping: around for a floating table (`w:tblpPr`, kept as read). */
  wrapping: "none" | "around";
  /** The rows' height (`w:trHeight`): null for none (as the text needs). */
  rowHeight: { value: number; rule: "atLeast" | "exact" } | null | undefined;
  /** Repeat as header row at the top of each page. */
  header: boolean | undefined;
  /** Allow row to break across pages (not `w:cantSplit`). */
  allowBreak: boolean | undefined;
  /** The selected columns' width in the grid, twips. */
  columnWidth: number | undefined;
  /** The cells' preferred width (`w:tcW`); null: none. */
  cellWidth: MeasureJSON | null | undefined;
  verticalAlign: "top" | "center" | "bottom" | undefined;
  /** The cells' own margins (`w:tcMar`), twips; null: the table's. */
  cellMargins: Margins | null | undefined;
  /** Wrap text (not `w:noWrap`). */
  wrapText: boolean | undefined;
  /**
   * The table's default cell margins, as drawn: the table's `w:tblCellMar` over its style
   * chain's (the default table style when it has none); none is 0.
   */
  tableMargins: Required<Margins>;
  /** The grid's width, twips: what a percent of a cell or the table is reckoned against. */
  gridWidth: number;
  /** Word's Table Options (36.5): space between cells (`w:tblCellSpacing`), twips; null none. */
  cellSpacing: number | null;
  /** Automatically resize to fit contents: the layout autofits (not `w:tblLayout` fixed). */
  autoResize: boolean;
}

/** What `setTableProperties` changes: any of `TableProperties` (undefined: as it is). */
export type TablePropertiesChange = Partial<{
  [K in Exclude<keyof TableProperties, "gridWidth" | "wrapping">]: Exclude<
    TableProperties[K],
    undefined
  >;
}>;

/** The selection's rows and its cells (those a merge covers too), with their positions. */
function selected(found: Around) {
  const rows: { node: Node; pos: number }[] = [];
  const cells: { node: Node; pos: number; column: number; span: number }[] = [];
  for (let r = found.top; r <= found.bottom; r++) {
    const pos = rowPos(found.table, found.pos, r);
    const row = found.table.child(r);
    rows.push({ node: row, pos });
    let at = pos + 1;
    for (const c of placed(row)) {
      if (c.column + c.span - 1 >= found.left && c.column <= found.right)
        cells.push({ node: c.cell, pos: at, column: c.column, span: c.span });
      at += c.cell.nodeSize;
    }
  }
  return { rows, cells };
}

/** The value all `values` share, else undefined. */
function shared<T>(values: readonly T[]): T | undefined {
  const first = JSON.stringify(values[0]);
  return values.every((v) => JSON.stringify(v) === first) ? values[0] : undefined;
}

const SIDES = ["top", "left", "bottom", "right"] as const;

/** The Table Properties of the selection's table, rows and cells (null outside a table). */
export function tablePropertiesAt(state: EditorState): TableProperties | null {
  const found = around(state);
  if (!found) return null;
  const { table } = found;
  const { rows, cells } = selected(found);
  const a = table.attrs;
  const justification = a.justification as string | null;
  const indent = a.indent as MeasureJSON | null;
  const ext = a.ext as string | null;
  const grid = a.grid as number[];
  return {
    width:
      (a.width as MeasureJSON | null)?.type === "auto" ? null : ((a.width as MeasureJSON) ?? null),
    justification:
      justification === "center"
        ? "center"
        : justification === "right" || justification === "end"
          ? "right"
          : "left",
    indent: indent?.type === "dxa" ? indent.value : 0,
    wrapping: ext && /<(?:\w+:)?tblpPr\b/.test(ext) ? "around" : "none",
    rowHeight: shared(
      rows.map(({ node }) => {
        const h = node.attrs.height as { value: number; rule?: string } | null;
        return h && h.rule !== "auto" && h.value > 0
          ? { value: h.value, rule: h.rule === "exact" ? ("exact" as const) : ("atLeast" as const) }
          : null;
      }),
    ),
    header: shared(rows.map(({ node }) => node.attrs.header === true)),
    allowBreak: shared(rows.map(({ node }) => node.attrs.cantSplit !== true)),
    columnWidth: shared(grid.slice(found.left, found.right + 1)),
    cellWidth: shared(
      cells.map(({ node }) => {
        const w = node.attrs.width as MeasureJSON | null;
        return w && (w.type === "dxa" || w.type === "pct") ? w : null;
      }),
    ),
    verticalAlign: shared(
      cells.map(({ node }) => {
        const v = node.attrs.verticalAlign as string | null;
        return v === "center" || v === "bottom" ? v : ("top" as const);
      }),
    ),
    cellMargins: shared(
      cells.map(({ node }) => {
        const m = node.attrs.margins as Record<string, MeasureJSON> | null;
        if (!m) return null;
        const out: Margins = {};
        for (const side of SIDES) {
          const v = m[side] ?? m[side === "left" ? "start" : side === "right" ? "end" : side];
          if (v?.type === "dxa") out[side] = v.value;
        }
        return out;
      }),
    ),
    wrapText: shared(cells.map(({ node }) => node.attrs.noWrap !== true)),
    tableMargins: (() => {
      // As drawn: the table's own over its style's (Normal Table's), none counting as 0 (42.17).
      const m = (wordContext(state)?.resolver.table(a).cellMargins ??
        a.cellMargins ??
        {}) as Record<string, MeasureJSON | undefined>;
      const side = (s: string, alt: string) => {
        const v = m[s] ?? m[alt];
        return v?.type === "dxa" ? v.value : 0;
      };
      return {
        top: side("top", "top"),
        left: side("left", "start"),
        bottom: side("bottom", "bottom"),
        right: side("right", "end"),
      };
    })(),
    gridWidth: grid.reduce((x, y) => x + y, 0),
    cellSpacing: (() => {
      const spacing = a.cellSpacing as MeasureJSON | null;
      return spacing?.type === "dxa" && spacing.value > 0 ? spacing.value : null;
    })(),
    autoResize: a.layout !== "fixed",
  };
}

/**
 * Word's Table Properties (36.3): sets the table's preferred width, alignment and indent, the
 * selected rows' height, header and break, the selected columns' width (the grid, the cells over
 * them and a table width in twips following), and the selected cells' preferred width, vertical
 * alignment, margins and wrapping, in one undo step. While tracking, each is a tracked formatting
 * change of its table, row or cell, but a column's width (not recorded: refused).
 */
export function setTableProperties(change: TablePropertiesChange): Command {
  return (state, dispatch) => {
    const found = around(state);
    if (!found) return false;
    const { table, pos } = found;
    if (change.columnWidth !== undefined) {
      if (tracking(state) || !Number.isFinite(change.columnWidth)) return false;
      // A table without a grid for those columns (widths left to Word): none to set.
      if ((table.attrs.grid as number[]).length <= found.right) return false;
    }
    const { rows, cells } = selected(found);
    const twips = (v: number) => Math.min(Math.max(Math.round(v), 0), MAX_TWIPS);
    return apply(state, dispatch, (tr) => {
      const t: Record<string, unknown> = { ...table.attrs };
      if (change.width !== undefined) t.width = change.width;
      if (change.justification !== undefined)
        t.justification = change.justification === "left" ? null : change.justification;
      if (change.tableMargins !== undefined)
        t.cellMargins = Object.fromEntries(
          Object.entries(change.tableMargins).map(([side, v]) => [
            side,
            { value: twips(v as number), type: "dxa" },
          ]),
        );
      if (change.cellSpacing !== undefined)
        t.cellSpacing = change.cellSpacing
          ? { value: twips(change.cellSpacing), type: "dxa" }
          : null;
      if (change.autoResize !== undefined) t.layout = change.autoResize ? null : "fixed";
      if (change.indent !== undefined)
        // Word's indent may be negative (older files' -108 hangs the cell text in the margin).
        t.indent = change.indent
          ? {
              value: Math.min(Math.max(Math.round(change.indent), -MAX_TWIPS), MAX_TWIPS),
              type: "dxa",
            }
          : null;
      let grid = table.attrs.grid as number[];
      if (change.columnWidth !== undefined && grid.length > found.right) {
        const width = Math.max(twips(change.columnWidth), MIN_COLUMN);
        const before = grid.slice(found.left, found.right + 1).reduce((x, y) => x + y, 0);
        grid = grid.map((w, i) => (i >= found.left && i <= found.right ? width : w));
        t.grid = grid;
        t.gridExt = null;
        const tableWidth = table.attrs.width as MeasureJSON | null;
        if (tableWidth?.type === "dxa" && change.width === undefined)
          t.width = {
            value: twips(tableWidth.value + width * (found.right - found.left + 1) - before),
            type: "dxa",
          };
      }
      tr.setNodeMarkup(pos, table.type, t);
      for (const { node, pos: at } of rows) {
        const r: Record<string, unknown> = { ...node.attrs };
        if (change.rowHeight !== undefined)
          r.height = change.rowHeight
            ? { value: Math.max(twips(change.rowHeight.value), 1), rule: change.rowHeight.rule }
            : null;
        if (change.allowBreak !== undefined) r.cantSplit = change.allowBreak ? null : true;
        tr.setNodeMarkup(at, node.type, r);
      }
      // Header rows are a run from the table's top (as toggleHeaderRow sets them).
      if (change.header !== undefined)
        for (let i = 0; i < table.childCount; i++) {
          const row = tr.doc.nodeAt(rowPos(tr.doc.nodeAt(pos) as Node, pos, i)) as Node;
          const was = row.attrs.header === true;
          const value = change.header ? i <= found.bottom || was : i >= found.top ? false : was;
          if (value !== was)
            tr.setNodeMarkup(rowPos(tr.doc.nodeAt(pos) as Node, pos, i), row.type, {
              ...row.attrs,
              header: value || null,
            });
        }
      // A column's width: every cell over the columns changed follows the grid, in every row.
      if (change.columnWidth !== undefined)
        for (const g of gridOf(tr.doc.nodeAt(pos) as Node, pos))
          if (g.column + g.span - 1 >= found.left && g.column <= found.right) {
            const node = tr.doc.nodeAt(g.pos) as Node;
            tr.setNodeMarkup(g.pos, node.type, twipsWidthFor(node.attrs, grid, g.column, g.span));
          }
      for (const { pos: at } of cells) {
        const node = tr.doc.nodeAt(at) as Node;
        const c: Record<string, unknown> = { ...node.attrs };
        if (change.cellWidth !== undefined) c.width = change.cellWidth;
        if (change.verticalAlign !== undefined)
          c.verticalAlign = change.verticalAlign === "top" ? null : change.verticalAlign;
        if (change.cellMargins !== undefined)
          c.margins = change.cellMargins
            ? Object.fromEntries(
                Object.entries(change.cellMargins).map(([side, v]) => [
                  side,
                  { value: twips(v as number), type: "dxa" },
                ]),
              )
            : null;
        if (change.wrapText !== undefined) c.noWrap = change.wrapText ? null : true;
        tr.setNodeMarkup(at, node.type, c);
      }
    });
  };
}

// ---- AutoFit, Distribute, row heights and the table's size (36.4) -----------------------------

/** The table node at `pos`, or null. */
const tableAt = (state: EditorState, pos: number) => {
  const node = state.doc.nodeAt(pos);
  return node?.type.name === "table" ? node : null;
};

/**
 * Replaces the table at `pos` with it rebuilt: `attrs` over its own, each row's attributes from
 * `row`, each cell's from `cell` (its grid column and span); the selection stays. False when the
 * schema refuses the result.
 */
function rebuilt(
  state: EditorState,
  dispatch: ((tr: Transaction) => void) | undefined,
  pos: number,
  table: Node,
  attrs: Record<string, unknown>,
  cell: (attrs: Node["attrs"], column: number, span: number) => Node["attrs"],
  row: (row: Node, index: number) => Node["attrs"] = (r) => r.attrs,
): boolean {
  let next: Node | null;
  try {
    next = rebuild(table, { ...table.attrs, ...attrs }, (r, i) =>
      r.type.create(
        row(r, i),
        placed(r).map((c) =>
          c.cell.type.create(cell(c.cell.attrs, c.column, c.span), c.cell.content),
        ),
      ),
    );
  } catch (error) {
    if (error instanceof FoliDocumentError) return false;
    throw error;
  }
  if (!next) return false;
  const built = next;
  return apply(state, dispatch, (tr) => {
    const selection = tr.selection.toJSON();
    tr.step(rearrange(tr.doc, pos, pos + table.nodeSize, Fragment.from(built)));
    tr.setSelection(Selection.fromJSON(tr.doc, selection));
  });
}

const sum = (widths: readonly number[]) => widths.reduce((a, b) => a + b, 0);
const twips = (value: number) => ({ value: Math.min(Math.round(value), MAX_TWIPS), type: "dxa" });

/**
 * Word's AutoFit for the table around the selection (36.4): `"contents"` (the table and its
 * cells take no preferred width and the layout autofits: the columns follow their text, as Word
 * lays them out), `"window"` (the table 100 % of the text width, each cell its share of it in
 * percent) or `"fixed"` (Fixed Column Width: the columns keep the widths they have, in twips, the
 * layout fixed). One undo step; not while tracking (the grid changes).
 *
 * With `widths` (twips per grid column, as the view measures the content: 42.11), Contents also
 * sets the grid to them, so the columns fit at once; as Word, the cells keep no width of their
 * own. Without them (no view) the grid stays until Word lays the table out again.
 */
export function autoFitTable(
  mode: "contents" | "window" | "fixed",
  widths?: readonly number[] | null,
): Command {
  return (state, dispatch) => {
    if (tracking(state)) return false;
    const found = around(state);
    if (!found) return false;
    const { table, pos } = found;
    const grid = [...(table.attrs.grid as number[])];
    const total = sum(grid);
    if (!total) return false;
    const share = (c: number, s: number) => sum(grid.slice(c, c + s));
    if (mode === "fixed")
      return rebuilt(
        state,
        dispatch,
        pos,
        table,
        { layout: "fixed", width: twips(total) },
        (a, c, s) => ({
          ...a,
          width: twips(share(c, s)),
        }),
      );
    if (mode === "window") {
      // The text width, shared as the columns share the table now.
      const { justification } = table.attrs;
      const indent = table.attrs.indent as MeasureJSON | null | undefined;
      const aligned = justification === "center" || justification === "right";
      const aside = !aligned && indent?.type === "dxa" ? indent.value : 0;
      const text = Math.max(textWidthAt(state, pos) - aside, 1);
      const scaled = grid.map((w) => Math.max(Math.round((w * text) / total), MIN_COLUMN));
      return rebuilt(
        state,
        dispatch,
        pos,
        table,
        { layout: null, width: { value: 5000, type: "pct" }, grid: scaled, gridExt: null },
        (a, c, s) => ({
          ...a,
          width: { value: Math.round((5000 * share(c, s)) / total), type: "pct" },
        }),
      );
    }
    let fitted = {};
    if (widths?.length === grid.length && widths.every((w) => Number.isFinite(w) && w > 0)) {
      const next = widths.map((w) => Math.min(Math.max(Math.round(w), MIN_COLUMN), MAX_TWIPS));
      // What the 0.1 inch columns gained comes from the widest, so the table keeps its width.
      const widest = next.indexOf(Math.max(...next));
      const over = sum(next) - sum(widths.map((w) => Math.min(Math.round(w), MAX_TWIPS)));
      next[widest] = Math.max((next[widest] as number) - over, MIN_COLUMN);
      fitted = { grid: next, gridExt: null };
    }
    return rebuilt(
      state,
      dispatch,
      pos,
      table,
      { layout: null, width: { value: 0, type: "auto" }, ...fitted },
      (a) => ({ ...a, width: { value: 0, type: "auto" } }),
    );
  };
}

/**
 * Word's Distribute Columns (36.4): the selected columns (all of the table's for a caret) share
 * their width equally, the cells over them following. One undo step; not while tracking.
 */
export const distributeColumns: Command = (state, dispatch) => {
  if (tracking(state)) return false;
  const found = around(state);
  if (!found) return false;
  const { table, pos } = found;
  const grid = [...(table.attrs.grid as number[])];
  const caret = !(state.selection instanceof CellSelection);
  const left = caret ? 0 : found.left;
  const right = caret ? grid.length - 1 : Math.min(found.right, grid.length - 1);
  if (right <= left) return false;
  const span = grid.slice(left, right + 1);
  const each = Math.floor(sum(span) / span.length);
  const next = grid.map((w, i) =>
    i < left || i > right ? w : i === right ? sum(span) - each * (span.length - 1) : each,
  );
  if (next.every((w, i) => w === grid[i])) return false;
  return rebuilt(state, dispatch, pos, table, { grid: next, gridExt: null }, (a, c, s) =>
    twipsWidthFor(a, next, c, s),
  );
};

/**
 * Word's Distribute Rows (36.4): the selected rows (all of the table's for a caret) take the same
 * height, at least the average of their `heights` as drawn (twips, by row index: the view
 * measures them; rows not given count for nothing). One undo step.
 */
export function distributeRows(heights: Readonly<Record<number, number>>): Command {
  return (state, dispatch) => {
    const found = around(state);
    if (!found) return false;
    const { table, pos } = found;
    const caret = !(state.selection instanceof CellSelection);
    const top = caret ? 0 : found.top;
    const bottom = caret ? table.childCount - 1 : found.bottom;
    const rows = [...Array(bottom - top + 1).keys()].map((i) => i + top);
    const known = rows.map((r) => heights[r]).filter((h): h is number => Number.isFinite(h));
    if (rows.length < 2 || !known.length) return false;
    const value = Math.min(Math.max(Math.round(sum(known) / known.length), 1), MAX_TWIPS);
    return apply(state, dispatch, (tr) => {
      for (const r of rows) {
        const row = table.child(r);
        tr.setNodeMarkup(rowPos(table, pos, r), row.type, {
          ...row.attrs,
          height: { value, rule: "atLeast" },
        });
      }
    });
  };
}

/** A row's attributes with `height` twips: at least, or exactly when it was exact. */
function withHeight(row: Node, height: number): Node["attrs"] {
  const old = row.attrs.height as { value: number; rule?: string } | null;
  const value = Math.min(Math.max(Math.round(height), 1), MAX_TWIPS);
  return { ...row.attrs, height: { value, rule: old?.rule === "exact" ? "exact" : "atLeast" } };
}

/**
 * Sets row `row` of the table at `pos` to `height` twips, as dragging its bottom border in Word
 * does (36.4): at least that high, or exactly when its height was exact. One undo step.
 */
export function setRowHeight(pos: number, row: number, height: number): Command {
  return (state, dispatch) => {
    const table = tableAt(state, pos);
    const node = table?.maybeChild(row);
    if (!table || !node || !Number.isFinite(height)) return false;
    const attrs = withHeight(node, height);
    if (JSON.stringify(attrs.height) === JSON.stringify(node.attrs.height)) return false;
    return apply(state, dispatch, (tr) => {
      tr.setNodeMarkup(rowPos(table, pos, row), node.type, attrs);
    });
  };
}

/**
 * Resizes the table at `pos` as dragging its corner handle in Word does (36.4): its columns
 * scaled to `width` twips (each 0.1 inch at least; the table's width then in twips, cells with
 * a width in percent or auto letting the grid decide), and the rows given in `heights` (by
 * index, twips) at least that high. One undo step; not while tracking (the grid changes).
 */
export function resizeTable(
  pos: number,
  width: number,
  heights: Readonly<Record<number, number>> = {},
): Command {
  return (state, dispatch) => {
    if (tracking(state)) return false;
    const table = tableAt(state, pos);
    if (!table || !Number.isFinite(width)) return false;
    const grid = table.attrs.grid as number[];
    const total = sum(grid);
    if (!total) return false;
    const scale = Math.min(Math.max(width, MIN_COLUMN * grid.length), MAX_TWIPS) / total;
    const next = grid.map((w) => Math.max(Math.round(w * scale), MIN_COLUMN));
    // The height alone: the columns and widths stay as they are.
    const same = next.every((w, i) => w === grid[i]);
    return rebuilt(
      state,
      dispatch,
      pos,
      table,
      same ? {} : { grid: next, gridExt: null, width: twips(sum(next)) },
      (a, c, s) => (same ? a : twipsWidthFor(a, next, c, s)),
      (row, r) => {
        const h = heights[r];
        return h === undefined || !Number.isFinite(h) ? row.attrs : withHeight(row, h);
      },
    );
  };
}

// ---- Cell borders, text direction (36.5) -------------------------------------------------------

/** Word's Borders menu for cells: which edges of the selected cells (36.5). */
export type CellBorderPreset =
  | "bottom"
  | "top"
  | "left"
  | "right"
  | "none"
  | "all"
  | "outside"
  | "inside"
  | "insideH"
  | "insideV"
  | "diagonalDown"
  | "diagonalUp";

type CellSide = "top" | "left" | "bottom" | "right" | "tl2br" | "tr2bl";

/** Word's pen: a single line, ½ point, automatic color. */
export const DEFAULT_PEN: BorderJSON = { style: "single", size: 4, space: 0, color: "auto" };

/** A border that draws: not none, nil or missing. */
const drawn = (border: BorderJSON | undefined) =>
  !!border && border.style !== "none" && border.style !== "nil";

/** The selection's cells as the grid places them, each with the edges `preset` gives it. */
function presetSides(found: Around, preset: CellBorderPreset): Map<GridCell, CellSide[]> {
  const out = new Map<GridCell, CellSide[]>();
  const { top, bottom, left, right } = found;
  for (const c of found.grid) {
    const last = c.row + c.rowSpan - 1;
    const end = c.column + c.span - 1;
    if (c.row > bottom || last < top || c.column > right || end < left) continue;
    const at = {
      top: c.row === top,
      bottom: last === bottom,
      left: c.column === left,
      right: end === right,
    };
    const sides: CellSide[] = [];
    const add = (side: CellSide, when: boolean) => {
      if (when) sides.push(side);
    };
    // Outer edges for a side's own entry and the outline; inner ones for the inside entries.
    const outer = preset === "all" || preset === "outside" || preset === "none";
    const innerH =
      preset === "all" || preset === "inside" || preset === "insideH" || preset === "none";
    const innerV =
      preset === "all" || preset === "inside" || preset === "insideV" || preset === "none";
    add("top", ((preset === "top" || outer) && at.top) || (innerH && !at.top));
    add("bottom", ((preset === "bottom" || outer) && at.bottom) || (innerH && !at.bottom));
    add("left", ((preset === "left" || outer) && at.left) || (innerV && !at.left));
    add("right", ((preset === "right" || outer) && at.right) || (innerV && !at.right));
    if (preset === "diagonalDown" || preset === "none") sides.push("tl2br");
    if (preset === "diagonalUp" || preset === "none") sides.push("tr2bl");
    if (sides.length) out.set(c, [...new Set(sides)]);
  }
  return out;
}

/** The cell beside `cell` across `side` that shares that edge, if any (rows overlapping). */
function across(grid: readonly GridCell[], cell: GridCell, side: CellSide) {
  const rows = (g: GridCell) =>
    g.row <= cell.row + cell.rowSpan - 1 && cell.row <= g.row + g.rowSpan - 1;
  const columns = (g: GridCell) =>
    g.column <= cell.column + cell.span - 1 && cell.column <= g.column + g.span - 1;
  if (side === "left") return grid.filter((g) => g.column + g.span === cell.column && rows(g));
  if (side === "right") return grid.filter((g) => g.column === cell.column + cell.span && rows(g));
  if (side === "top") return grid.filter((g) => g.row + g.rowSpan === cell.row && columns(g));
  if (side === "bottom") return grid.filter((g) => g.row === cell.row + cell.rowSpan && columns(g));
  return [];
}

const FACING: Partial<Record<CellSide, CellSide>> = {
  left: "right",
  right: "left",
  top: "bottom",
  bottom: "top",
};

/**
 * Sets `sides` of grid cells to `border` (null: none, `nil` overriding the table's) and the facing
 * edge of each neighbour across them, as Word keeps both cells of an edge alike; one undo step.
 */
function paint(
  state: EditorState,
  dispatch: ((tr: Transaction) => void) | undefined,
  table: Node,
  tablePos: number,
  grid: readonly GridCell[],
  sides: ReadonlyMap<GridCell, readonly CellSide[]>,
  border: BorderJSON | null,
): boolean {
  const value = border ?? { style: "nil" };
  // Each row's cell at each grid column: a vertical merge's rows each have one (Word draws a
  // merged cell's edges on each row from that row's cell, as its shading).
  const at = new Map<string, number>();
  for (let r = 0; r < table.childCount; r++) {
    let pos = rowPos(table, tablePos, r) + 1;
    for (const c of placed(table.child(r))) {
      at.set(`${r}:${c.column}`, pos);
      pos += c.cell.nodeSize;
    }
  }
  const changes = new Map<number, Record<string, BorderJSON>>();
  /** `side` of `cell`, on the rows of it from `from` to `to` (its own by default). */
  const set = (
    cell: GridCell,
    side: CellSide,
    from = cell.row,
    to = cell.row + cell.rowSpan - 1,
  ) => {
    const last = cell.row + cell.rowSpan - 1;
    // A merge's bottom on its first cell too (what Foli draws it from) and on its last row's.
    const rows =
      side === "top" || side === "tl2br" || side === "tr2bl"
        ? [cell.row]
        : side === "bottom"
          ? [...new Set([cell.row, last])]
          : [...Array(cell.rowSpan).keys()]
              .map((i) => cell.row + i)
              .filter((r) => r >= from && r <= to);
    for (const r of rows) {
      const pos = r === cell.row ? cell.pos : at.get(`${r}:${cell.column}`);
      if (pos === undefined) continue;
      const now = changes.get(pos) ?? {};
      now[side] = value;
      changes.set(pos, now);
    }
  };
  for (const [cell, list] of sides)
    for (const side of list) {
      set(cell, side);
      const facing = FACING[side];
      // The neighbour's facing edge beside this cell's rows only (a taller merge keeps the rest).
      if (facing)
        for (const next of across(grid, cell, side))
          set(next, facing, cell.row, cell.row + cell.rowSpan - 1);
    }
  if (!changes.size) return false;
  return apply(state, dispatch, (tr) => {
    for (const [pos, change] of changes) {
      const node = tr.doc.nodeAt(pos) as Node;
      const borders = {
        ...((node.attrs.borders as Record<string, BorderJSON> | null) ?? {}),
        ...change,
      };
      tr.setNodeMarkup(pos, node.type, { ...node.attrs, borders });
    }
  });
}

/**
 * Whether the selected cells all have the edges `preset` names, drawn (Word's checked entries of
 * its Borders menu); "none" when none of their own edges draws.
 */
export function cellsHaveBorder(state: EditorState, preset: CellBorderPreset): boolean {
  const found = around(state);
  if (!found) return false;
  return edgesAsDrawn(state, found, preset, drawn);
}

/** Whether `test` holds for every edge `preset` names of the selected cells, as they are drawn. */
function edgesAsDrawn(
  state: EditorState,
  found: Around,
  preset: CellBorderPreset,
  test: (border: BorderJSON | undefined) => boolean,
): boolean {
  const sides = presetSides(found, preset);
  const resolver = wordContext(state)?.resolver;
  const { table } = found;
  // The edges as drawn (the table's and its style's too, as Word's menu shows them); the
  // diagonals the cell's own.
  const own = (c: GridCell) => {
    const node = state.doc.nodeAt(c.pos) as Node;
    const mine = (node.attrs.borders as Record<string, BorderJSON> | null) ?? {};
    const row = table.child(c.row);
    let index = 0;
    row.forEach((cell, _o, i) => {
      if (cell === node) index = i;
    });
    const drawnEdges = resolver?.cell(table.attrs, row.attrs, node.attrs, {
      row: c.row,
      rows: table.childCount,
      cell: index,
      cells: row.childCount,
    }).borders;
    return { ...mine, ...(drawnEdges ?? {}) } as Record<string, BorderJSON>;
  };
  if (preset === "none")
    return [...sides.keys()].every((c) => !Object.values(own(c)).some((b) => drawn(b)));
  return (
    sides.size > 0 && [...sides].every(([c, list]) => list.every((side) => test(own(c)[side])))
  );
}

/** A border drawn as `pen` draws (its line, width and color). */
const asPen = (pen: BorderJSON) => (border: BorderJSON | undefined) =>
  drawn(border) &&
  border?.style === pen.style &&
  (border.size ?? 4) === (pen.size ?? 4) &&
  (border.color ?? "auto").toUpperCase() === (pen.color ?? "auto").toUpperCase();

/**
 * Word's Borders menu on the selected cells (36.5): the edges `preset` names drawn with `pen`
 * (Word's ½ pt single line by default), or taken off when they are all drawn as the pen draws
 * already, the table style's too (Word's toggle; "none" always takes every edge and diagonal off, `nil` over the table style's). The
 * neighbour across an edge gets the same. One undo step; tracked as the cells' formatting.
 * `toggle` false always draws them (an agent's "these borders", 43.5).
 */
export function setCellBorders(
  preset: CellBorderPreset,
  pen: BorderJSON = DEFAULT_PEN,
  toggle = true,
): Command {
  return (state, dispatch) => {
    const found = around(state);
    if (!found) return false;
    const sides = presetSides(found, preset);
    // Word's toggle: edges already drawn as the pen draws come off; another pen draws over them.
    const off = preset === "none" || (toggle && edgesAsDrawn(state, found, preset, asPen(pen)));
    return paint(state, dispatch, found.table, found.pos, found.grid, sides, off ? null : pen);
  };
}

/**
 * Word's Border Painter (36.5): edge `side` of the cell at `cellPos` (and its neighbour's facing
 * edge) drawn with `pen`, or taken off (null). One undo step.
 */
export function setCellBorder(
  cellPos: number,
  side: "top" | "left" | "bottom" | "right",
  pen: BorderJSON | null,
): Command {
  return (state, dispatch) => {
    const $cell = state.doc.resolve(cellPos);
    const cell = state.doc.nodeAt(cellPos);
    if (cell?.type.name !== "tableCell") return false;
    const table = $cell.parent.type.name === "tableRow" ? $cell.node($cell.depth - 1) : null;
    if (!table) return false;
    const pos = $cell.before($cell.depth - 1);
    const grid = gridOf(table, pos);
    const at = grid.find((g) => g.pos === cellPos);
    if (!at) return false;
    return paint(state, dispatch, table, pos, grid, new Map([[at, [side]]]), pen);
  };
}

/** Word's text directions for a cell: horizontal, top to bottom, bottom to top. */
export type CellTextDirection = "lrTb" | "tbRl" | "btLr";

/** The selected cells' text direction (undefined: they differ). */
export function textDirectionAt(state: EditorState): CellTextDirection | undefined | null {
  const found = around(state);
  if (!found) return null;
  return shared(
    selected(found).cells.map(({ node }) => {
      const v = node.attrs.textDirection as string | null;
      return v === "tbRl" || v === "tbRlV" ? "tbRl" : v === "btLr" ? "btLr" : ("lrTb" as const);
    }),
  );
}

/**
 * Sets the selected cells' text direction (`w:textDirection`; horizontal leaves none), as Word's
 * Text Direction button cycles it (36.5). One undo step.
 */
export function setTextDirection(direction: CellTextDirection): Command {
  return (state, dispatch) => {
    const found = around(state);
    if (!found) return false;
    const { cells } = selected(found);
    return apply(state, dispatch, (tr) => {
      for (const { node, pos } of cells)
        tr.setNodeMarkup(pos, node.type, {
          ...node.attrs,
          textDirection: direction === "lrTb" ? null : direction,
        });
    });
  };
}
