/**
 * The rest of Word's Table Layout (Phase 53): selecting a table's parts, text made a table and a
 * table text, a table split, cells split, put in and taken out with their shift, and a line drawn
 * or rubbed out. Each changes the document with one step that knows what it only moves
 * (`rearrange`), so what someone else types in a cell meanwhile goes where the cell goes. None is
 * recorded as a tracked change, so none applies while tracking.
 */
import { Fragment, type Node } from "../model/index.js";
import { rearrange } from "../transform/rearrange.js";
import { MARK_ATTRS } from "./mark.js";
import { moveBlocks, partsRanges } from "./outline.js";
import { textWidthAt } from "./sections.js";
import { Selection, TextSelection } from "./selection.js";
import { type Command, type EditorState, Plugin, type Transaction } from "./state.js";
import {
  type Around,
  apply,
  around,
  aroundCell,
  blank,
  deleteTable,
  emptyLike,
  MAX_COLUMNS,
  MAX_TWIPS,
  MIN_COLUMN,
  mergedTable,
  placed,
  replaceTable,
  setCellBorder,
  tooLargeToShare,
  tracking,
  WORD_LOOK,
} from "./tablecommands.js";
import {
  CellSelection,
  coveringAt,
  emptyRowLike,
  type GridCell,
  goToCell,
  gridOf,
} from "./tables.js";
import { withEnvelope, wordContext } from "./word.js";
import { ensureStyle } from "./wordformat.js";

// ---- Selecting (53.1) --------------------------------------------------------------------------

/** Word's Select ▸ Cell, Column, Row or Table: the ones the selection is in. */
export function selectTablePart(part: "cell" | "column" | "row" | "table"): Command {
  return (state, dispatch) => {
    const found = around(state);
    if (!found) return false;
    if (dispatch) dispatch(state.tr.setSelection(partSelection(state.doc, found, part)));
    return true;
  };
}

function partSelection(doc: Node, found: Around, part: "cell" | "column" | "row" | "table") {
  const { grid, top, bottom, left, right } = found;
  if (part === "row" || part === "table") {
    const rows = grid.filter(
      (c) => part === "table" || (c.row <= bottom && c.row + c.rowSpan > top),
    );
    const [first, last] = [rows[0] as GridCell, rows[rows.length - 1] as GridCell];
    return CellSelection.create(doc, first.pos, last.pos, true);
  }
  const inside = grid.filter(
    (c) =>
      c.column <= right &&
      c.column + c.span > left &&
      (part === "column" || (c.row <= bottom && c.row + c.rowSpan > top)),
  );
  const [first, last] = [inside[0] as GridCell, inside[inside.length - 1] as GridCell];
  return CellSelection.create(doc, first.pos, last.pos);
}

// ---- Text to table, table to text (53.3) ---------------------------------------------------------

/**
 * Why text does not become a table, or a table text: changes are being tracked, or are left in it
 * to accept or reject; a field reaching out of it; a content control around some of it; a
 * section's end, a page or column break or a table in it; more than 63 columns; nothing to
 * convert; or, where others edit too, more than one change can carry to them.
 */
export type ConvertRefused =
  | "tracking"
  | "changes"
  | "range"
  | "control"
  | "section"
  | "break"
  | "table"
  | "columns"
  | "size"
  | "nothing";

export interface TextToTableOptions {
  /** What parts the cells: one character, or `"\n"` for each paragraph a cell. Guessed without. */
  separator?: string;
  /** The columns: more than a paragraph has parts leaves cells empty, fewer goes on in a new row. */
  columns?: number;
}

/** What a selection of text would become. */
export interface TextToTablePlan {
  separator: string;
  columns: number;
  rows: number;
}

interface Text {
  from: number;
  to: number;
  parent: Node;
  /** Its first block's place in its parent. */
  index: number;
  blocks: Node[];
}

/** The whole paragraphs the selection reaches into. */
function selectedText(state: EditorState): Text | { refused: ConvertRefused } {
  if (tracking(state)) return { refused: "tracking" };
  const { $from, $to, empty } = state.selection;
  if (empty || state.selection instanceof CellSelection) return { refused: "nothing" };
  const depth = Math.min($from.sharedDepth($to.pos), $from.depth - 1, $to.depth - 1);
  if (depth < 0) return { refused: "nothing" };
  const parent = $from.node(depth);
  // Across cells or rows: that is a table already.
  if (parent.type.name === "table" || parent.type.name === "tableRow") return { refused: "table" };
  const index = $from.index(depth);
  let last = $to.index(depth);
  if (last > index && $to.depth === depth + 1 && $to.parentOffset === 0) last--;
  const from = $from.posAtIndex(index, depth);
  const to = $from.posAtIndex(last + 1, depth);
  const blocks: Node[] = [];
  for (let i = index; i <= last; i++) blocks.push(parent.child(i));
  if (blocks.some((b) => !b.isTextblock)) return { refused: "table" };
  if (blocks.some((b) => b.attrs.section)) return { refused: "section" };
  if (blocks.some((b) => (b.attrs.controls as string[] | null)?.length))
    return { refused: "control" };
  if (blocks.some((b) => b.attrs.revision || b.attrs.formatChange)) return { refused: "changes" };
  if (partsRanges(blocks, true)) return { refused: "range" };
  let broken = false;
  for (const block of blocks)
    block.forEach((node) => {
      broken ||= node.type.name === "pageBreak" || node.type.name === "columnBreak";
    });
  if (broken) return { refused: "break" };
  if (tooLargeToShare(state, from, to)) return { refused: "size" };
  return { from, to, parent, index, blocks };
}

/** What stands for a character in a paragraph's content. */
const characterOf = (node: Node) => (node.type.name === "tab" ? "\t" : (node.text ?? "\ufffc"));

/** A paragraph's content cut at `separator`, not inside a field or a content control. */
function cut(paragraph: Node, separator: string): Fragment[] {
  const out: Node[][] = [[]];
  let depth = 0;
  paragraph.forEach((node) => {
    const name = node.type.name;
    if (name === "fieldStart" || name === "controlStart") depth++;
    if (name === "fieldEnd" || name === "controlEnd") depth--;
    const text = characterOf(node);
    if (depth > 0 || !text.includes(separator)) {
      (out[out.length - 1] as Node[]).push(node);
      return;
    }
    let start = 0;
    for (let at = text.indexOf(separator); at >= 0; at = text.indexOf(separator, start)) {
      if (at > start) (out[out.length - 1] as Node[]).push(node.cut(start, at));
      out.push([]);
      start = at + separator.length;
    }
    if (start < text.length) (out[out.length - 1] as Node[]).push(node.cut(start));
  });
  return out.map((nodes) => Fragment.from(nodes));
}

/** The separator the paragraphs look parted by: tabs, else one each of them has as often. */
function guess(blocks: readonly Node[]): string {
  const counts = (separator: string) => blocks.map((b) => cut(b, separator).length - 1);
  if (counts("\t").some((n) => n > 0)) return "\t";
  for (const separator of [";", ","]) {
    const found = counts(separator).filter((_, i) => (blocks[i] as Node).content.size > 0);
    if (found.length > 1 && found[0] && found.every((n) => n === found[0])) return separator;
  }
  return "\n";
}

/** The rows of cells' contents the text gives, each content with the paragraph it was in. */
function cellsFor(
  { blocks }: Text,
  options: TextToTableOptions,
): {
  plan: TextToTablePlan;
  rows: { block: Node; content: Fragment; last: boolean; first: boolean }[][];
} | null {
  const separator = options.separator ?? guess(blocks);
  const parts = blocks.map((block) => {
    const cells = separator === "\n" ? [block.content] : cut(block, separator);
    return cells.map((content, i) => ({
      block,
      content,
      first: i === 0,
      last: i === cells.length - 1,
    }));
  });
  const most = Math.max(...parts.map((p) => p.length));
  const columns = options.columns ?? most;
  if (!Number.isInteger(columns) || columns < 1 || columns > MAX_COLUMNS) return null;
  const rows: typeof parts = [];
  // Each paragraph a cell: they fill the rows one after the other.
  for (const part of separator === "\n" ? [parts.flat()] : parts)
    for (let i = 0; i < part.length; i += columns) rows.push(part.slice(i, i + columns));
  return { plan: { separator, columns, rows: rows.length }, rows };
}

/** What the text selected would become as a table, or why it cannot: for a dialog. */
export function textToTablePlan(
  state: EditorState,
  options: TextToTableOptions = {},
): TextToTablePlan | { refused: ConvertRefused } {
  const found = selectedText(state);
  if ("refused" in found) return found;
  return cellsFor(found, options)?.plan ?? { refused: "columns" };
}

/**
 * Word's Convert Text to Table (53.3): the paragraphs the selection reaches into become a table
 * in Word's Table Grid style, its columns as wide as each other, a paragraph's parts between
 * separators a row. What is in a field or a content control is not parted. The first part of a
 * list's item keeps its number. One undo step; the table is selected after. Refused as
 * `textToTablePlan` says.
 */
export function textToTable(options: TextToTableOptions = {}): Command {
  return (state, dispatch) => {
    const { table, tableRow, tableCell, paragraph } = state.schema.nodes;
    const context = wordContext(state);
    if (!table || !tableRow || !tableCell || !paragraph || !context) return false;
    if (options.separator !== undefined && [...options.separator].length !== 1) return false;
    const found = selectedText(state);
    if ("refused" in found) return false;
    const cells = cellsFor(found, options);
    if (!cells) return false;
    if (!dispatch) return true;
    const { columns } = cells.plan;
    const { from, to, parent, index, blocks } = found;
    const style = ensureStyle(state, "Table Grid", "table", context.envelope, true);
    const each = Math.max(Math.floor(textWidthAt(state, from) / columns), 1);
    const width = { value: each, type: "dxa" };
    const own = Object.fromEntries(MARK_ATTRS.map((key) => [key, null]));
    const rows = cells.rows.map((row) =>
      tableRow.create(
        null,
        Array.from({ length: columns }, (_, i) => {
          const part = row[i];
          const like = part ?? (row[row.length - 1] as (typeof row)[number]);
          const attrs = {
            ...like.block.attrs,
            // The paragraph's mark goes with its last part; the others are new paragraphs.
            ...(part?.last ? {} : own),
            ...(part?.first ? {} : { numbering: null }),
          };
          return tableCell.create({ width }, paragraph.create(attrs, part?.content));
        }),
      ),
    );
    const node = table.create(
      {
        style: style?.id ?? null,
        grid: rows[0]?.content.content.map(() => each),
        look: { ...WORD_LOOK },
      },
      rows,
    );
    // No table right against another, none last where a paragraph must be.
    const before = parent.maybeChild(index - 1)?.type === table;
    const next = parent.maybeChild(index + blocks.length);
    const content = [
      ...(index > 0 && before ? [paragraph.create()] : []),
      node,
      ...(!next || next.type === table ? [paragraph.create()] : []),
    ];
    return apply(state, dispatch, (tr) => {
      tr.step(rearrange(tr.doc, from, to, Fragment.from(content)));
      if (style && style.envelope !== context.envelope) withEnvelope(tr, style.envelope);
      const at = from + (content[0] === node ? 0 : 2);
      const grid = gridOf(node, at);
      const last = grid[grid.length - 1] as GridCell;
      tr.setSelection(CellSelection.create(tr.doc, at + 2, last.pos));
    });
  };
}

/** Whether anything in a table is under a content control, or a change not accepted yet. */
function held(table: Node): ConvertRefused | null {
  let found: ConvertRefused | null = null;
  const check = (node: Node) => {
    if ((node.attrs.controls as string[] | null)?.length) found = "control";
    else if (node.attrs.revision || node.attrs.formatChange) found ??= "changes";
  };
  check(table);
  table.descendants((node) => {
    check(node);
    return !node.isTextblock;
  });
  return found;
}

/** Why the table at the selection does not become text (null: it does), for a dialog. */
export function tableToTextRefused(state: EditorState): ConvertRefused | null {
  if (tracking(state)) return "tracking";
  const found = around(state);
  if (!found) return "nothing";
  const { table, pos } = found;
  return held(table) ?? (tooLargeToShare(state, pos, pos + table.nodeSize) ? "size" : null);
}

/**
 * Word's Convert Table to Text (53.3): the table around the selection becomes paragraphs, each
 * row's cells one after the other with `separator` between (`"\n"`: each cell its own
 * paragraphs). A cell of several paragraphs keeps them: its last goes on with the next cell's
 * first. Tables inside cells stay tables unless `nested`. One undo step; the text is selected
 * after. Refused as `tableToTextRefused` says.
 */
export function tableToText({
  separator = "\t",
  nested = false,
}: {
  separator?: string;
  nested?: boolean;
} = {}): Command {
  return (state, dispatch) => {
    if ([...separator].length !== 1 || tableToTextRefused(state)) return false;
    const found = around(state) as Around;
    const { schema } = state;
    const mark =
      separator === "\t"
        ? schema.nodes.tab?.create()
        : separator === "\n"
          ? null
          : schema.text(separator);
    const convert = (table: Node): Node[] => {
      const out: Node[] = [];
      table.forEach((row) => {
        row.forEach((cell, _o, i) => {
          const blocks = cell.content.content.flatMap((block) =>
            nested && block.type.name === "table" ? convert(block) : [block],
          );
          const last = out[out.length - 1];
          if (i > 0 && mark && last?.isTextblock) {
            const next = blocks[0];
            const joined = last.content.append(Fragment.from(mark));
            if (next?.isTextblock) {
              blocks.shift();
              out[out.length - 1] = last.copy(joined.append(next.content));
            } else out[out.length - 1] = last.copy(joined);
          }
          out.push(...blocks);
        });
      });
      return out;
    };
    const { table, pos } = found;
    if (!dispatch) return true;
    const blocks = convert(table);
    return apply(state, dispatch, (tr) => {
      tr.step(rearrange(tr.doc, pos, pos + table.nodeSize, Fragment.from(blocks)));
      const end = pos + blocks.reduce((size, b) => size + b.nodeSize, 0);
      const from = Selection.near(tr.doc.resolve(pos), 1).from;
      const to = Selection.near(tr.doc.resolve(end), -1).to;
      tr.setSelection(TextSelection.create(tr.doc, from, Math.max(from, to)));
    });
  };
}

// ---- Split Table (53.4) --------------------------------------------------------------------------

/** A table's kept XML (`ext`) without its place on the page: `w:tblpPr`, a floating table's. */
const withoutPlace = (ext: unknown) =>
  typeof ext === "string"
    ? ext.replace(/<((?:\w+:)?tblpPr)\b[^>]*?(?:\/>|>[\s\S]*?<\/\1>)/g, "") || null
    : null;

/**
 * Word's Split Table (53.4): the selection's row begins a table of its own, an empty paragraph
 * before it; in the first row, only the paragraph, above the table. A merge down the table that
 * the split cuts goes on in the second table with cells of its own. Header rows stay with the
 * first. One undo step; not while tracking.
 */
export const splitTable: Command = (state, dispatch) => {
  if (tracking(state)) return false;
  const found = around(state);
  const { paragraph } = state.schema.nodes;
  if (!found || !paragraph) return false;
  const { table, pos, top } = found;
  const between = paragraph.create({ controls: table.attrs.controls ?? null });
  if (top === 0)
    return apply(state, dispatch, (tr) => {
      tr.insert(pos, between);
      tr.setSelection(Selection.near(tr.doc.resolve(pos + 1), 1));
    });
  const rows = table.content.content;
  const cutRow = rows[top] as Node;
  const below = rows[top + 1];
  const goesOn = new Set(
    below
      ? placed(below)
          .filter((c) => c.cell.attrs.vMerge === "continue")
          .map((c) => c.column)
      : [],
  );
  const firstRow = cutRow.type.create(
    cutRow.attrs,
    placed(cutRow).map(({ cell, column }) =>
      cell.attrs.vMerge === "continue"
        ? cell.type.create(
            { ...cell.attrs, vMerge: goesOn.has(column) ? "restart" : null },
            cell.content,
          )
        : cell,
    ),
  );
  const second = { ...table.attrs, ext: withoutPlace(table.attrs.ext) };
  const content = [
    table.type.create(table.attrs, rows.slice(0, top)),
    between,
    table.type.create(second, [firstRow, ...rows.slice(top + 1)]),
  ];
  return apply(state, dispatch, (tr) => {
    tr.step(rearrange(tr.doc, pos, pos + table.nodeSize, Fragment.from(content)));
    tr.setSelection(Selection.near(tr.doc.resolve(pos + (content[0] as Node).nodeSize + 1), 1));
  });
};

// ---- A table by its cells' edges ------------------------------------------------------------------

/** A cell between two edges, in twips from the table's left. */
interface Tile {
  cell: Node;
  left: number;
  right: number;
}
interface Line {
  row: Node;
  tiles: Tile[];
}

/** Where the grid's columns are, in twips: `edges[i]` is where column `i` begins. */
function edgesOf(table: Node, grid: readonly GridCell[]): number[] {
  const widths = table.attrs.grid as number[];
  const count = Math.max(widths.length, ...grid.map((c) => c.column + c.span));
  const rest = widths.length ? Math.round(sum(widths) / widths.length) : 1440;
  const edges = [0];
  for (let i = 0; i < count; i++) edges.push((edges[i] as number) + (widths[i] ?? rest));
  return edges;
}
const sum = (values: readonly number[]) => values.reduce((a, b) => a + b, 0);

const linesOf = (table: Node, edges: readonly number[]): Line[] =>
  table.content.content.map((row) => ({
    row,
    tiles: placed(row).map(({ cell, column, span }) => ({
      cell,
      left: edges[column] as number,
      right: edges[column + span] as number,
    })),
  }));

/** Edges closer than this are one (20 twips are a point). */
const SNAP = 15;

/**
 * The table with `lines` for rows: a grid of the edges they have, each cell over its part of it,
 * rows that begin or end elsewhere with grid columns before and after. Null past 63 columns or
 * with a width Word does not take.
 */
function tableOf(table: Node, lines: readonly Line[], keep: readonly number[]): Node | null {
  const all = [...new Set(lines.flatMap((l) => l.tiles.flatMap((t) => [t.left, t.right])))];
  // The table's own edges first: a new one next to one of them is that one.
  const known = new Set(keep);
  const edges: number[] = [];
  for (const edge of all.filter((e) => known.has(e))) edges.push(edge);
  for (const edge of all.filter((e) => !known.has(e)))
    if (!edges.some((e) => Math.abs(e - edge) < SNAP)) edges.push(edge);
  edges.sort((a, b) => a - b);
  const first = Math.min(0, edges[0] ?? 0);
  if (edges[0] !== first) edges.unshift(first);
  const at = (edge: number) => {
    let best = 0;
    for (const [i, e] of edges.entries())
      if (Math.abs(e - edge) < Math.abs((edges[best] as number) - edge)) best = i;
    return best;
  };
  const columns = edges.length - 1;
  if (columns < 1 || columns > MAX_COLUMNS) return null;
  const grid = edges.slice(1).map((e, i) => e - (edges[i] as number));
  if (grid.some((w) => w < 1 || w > MAX_TWIPS)) return null;
  const twips = (value: number) => ({ value: Math.min(value, MAX_TWIPS), type: "dxa" });
  const rows = lines.map(({ row, tiles }) => {
    const start = at(tiles[0]?.left ?? 0);
    const end = at(tiles[tiles.length - 1]?.right ?? 0);
    const cells = tiles.map((t) => {
      const [a, b] = [at(t.left), at(t.right)];
      const width = (edges[b] as number) - (edges[a] as number);
      const { attrs } = t.cell;
      const was = attrs.width as { value: number; type: string } | null;
      const next = {
        gridSpan: b - a > 1 ? b - a : null,
        // One set by its text or none stays so; a percentage of another width would be wrong.
        width: was && was.type !== "auto" ? twips(width) : was,
      };
      const same =
        (attrs.gridSpan ?? null) === next.gridSpan &&
        (was?.type !== "dxa" || was.value === next.width?.value) &&
        was?.type !== "pct";
      return same ? t.cell : t.cell.type.create({ ...attrs, ...next }, t.cell.content);
    });
    const after = columns - end;
    const attrs = {
      ...row.attrs,
      gridBefore: start || null,
      gridAfter: after || null,
      widthBefore: start ? twips((edges[start] as number) - first) : null,
      widthAfter: after ? twips((edges[columns] as number) - (edges[end] as number)) : null,
    };
    return row.type.create(attrs, cells);
  });
  if (partsControls(rows)) return null;
  const total = sum(grid);
  const width = table.attrs.width as { value: number; type: string } | null;
  const same = grid.join() === (table.attrs.grid as number[]).join();
  return table.type.create(
    same
      ? table.attrs
      : {
          ...table.attrs,
          grid,
          gridExt: null,
          width:
            width?.type === "dxa" && total !== sum(table.attrs.grid as number[])
              ? twips(total)
              : width,
        },
    rows,
  );
}

/** Whether a content control around cells or rows has others among them. */
function partsControls(rows: readonly Node[]): boolean {
  const seen = new Set<string>();
  /** Whether an id comes again after a block without it. */
  const parted = (blocks: readonly Node[]) => {
    let last: readonly string[] = [];
    let found = false;
    for (const block of blocks) {
      const ids = (block.attrs.controls as string[] | null) ?? [];
      found ||= ids.some((id) => !last.includes(id) && seen.has(id));
      for (const id of ids) seen.add(id);
      last = ids;
    }
    return found;
  };
  return parted(rows) || rows.some((row) => parted(row.content.content));
}

/** Runs `build` on the table at the selection, by its lines; what it returns takes its place. */
function relined(
  state: EditorState,
  dispatch: ((tr: Transaction) => void) | undefined,
  found: Around,
  lines: readonly Line[] | null,
  edges: readonly number[],
  row: number,
  column: (next: Node) => number,
): boolean {
  if (!lines) return false;
  const { table, pos } = found;
  const next = tableOf(table, lines, edges);
  if (!next) return false;
  if (!dispatch) return true;
  return apply(state, dispatch, (tr) => replaceTable(tr, pos, table, next, row, column(next)));
}

/** The lines' tiles between two edges; null when they do not fill them from one to the other. */
function between(line: Line | undefined, left: number, right: number): Tile[] | null {
  const inside = line?.tiles.filter((t) => t.left < right && t.right > left) ?? [];
  if (!inside.length || inside[0]?.left !== left || inside[inside.length - 1]?.right !== right)
    return null;
  return inside;
}

const merged = (tile: Tile) => tile.cell.attrs.vMerge !== null;

// ---- Insert and Delete Cells (53.4) ---------------------------------------------------------------

/** Why cells do not split or shift: tracked changes on, merged or uneven cells in the way, too many columns, a number of rows the merged cell cannot be split into, a content control parted; or no table. */
export type CellsRefused = "tracking" | "merged" | "columns" | "rows" | "control" | "nothing";

/**
 * Word's Insert Cells (53.4): as many empty cells as are selected, before them. `"right"`: the
 * selected ones and those after them in their rows shift right, and the other rows end where they
 * did; `"down"`: the cells below them in their columns shift down by as many rows, new ones
 * at the table's bottom. Not where a cell merged down the table is in the way, nor while tracking.
 */
export function insertCells(shift: "right" | "down"): Command {
  return (state, dispatch) => {
    if (tracking(state)) return false;
    const found = around(state);
    const { paragraph } = state.schema.nodes;
    if (!found || !paragraph) return false;
    const { table, top, bottom } = found;
    const edges = edgesOf(table, found.grid);
    const left = edges[found.left] as number;
    const right = edges[found.right + 1] as number;
    const lines = linesOf(table, edges);
    const empty = (tile: Tile): Tile => ({
      ...tile,
      cell: tile.cell.type.create(
        { ...tile.cell.attrs, controls: null, formatChange: null },
        emptyLike(tile.cell, paragraph),
      ),
    });
    let next: Line[] | null = null;
    if (shift === "right") {
      next = shifted(lines, top, bottom, left, right, (tiles, line) => {
        const moved = line.tiles
          .filter((t) => t.left >= left)
          .map((t) => ({ ...t, left: t.left + right - left, right: t.right + right - left }));
        return [...line.tiles.filter((t) => t.left < left), ...tiles.map(empty), ...moved];
      });
    } else {
      const columns = sameColumns(lines, top, left, right);
      if (!columns) return false;
      const by = bottom - top + 1;
      const fresh = emptyRowLike(table.lastChild as Node);
      const last = lines[lines.length - 1] as Line;
      if (!fresh) return false;
      const grown = [
        ...lines,
        ...Array.from({ length: by }, () => ({
          row: fresh,
          tiles: last.tiles.map((t, i) => ({ ...t, cell: fresh.child(i) })),
        })),
      ];
      next = grown.map((line, r) => {
        if (r < top) return line;
        const tiles = columns[r - by - top] ?? (columns[r - top] as Tile[]).map(empty);
        return { ...line, tiles: withTiles(line, left, right, tiles) };
      });
    }
    return relined(state, dispatch, found, next, edges, top, columnAtEdge(left));
  };
}

const columnAtEdge = (left: number) => (next: Node) => {
  let at = 0;
  const grid = next.attrs.grid as number[];
  let column = 0;
  while (column < grid.length && at + SNAP <= left) at += grid[column++] as number;
  return column;
};

/** `line`'s tiles with `tiles` between two edges. */
const withTiles = (line: Line, left: number, right: number, tiles: readonly Tile[]) => [
  ...line.tiles.filter((t) => t.right <= left),
  ...tiles,
  ...line.tiles.filter((t) => t.left >= right),
];

/** Rows `top..bottom` changed by `change`; null where a merged cell is in the way of the shift. */
function shifted(
  lines: readonly Line[],
  top: number,
  bottom: number,
  left: number,
  right: number,
  change: (selected: Tile[], line: Line) => Tile[],
): Line[] | null {
  const out: Line[] = [];
  for (const [r, line] of lines.entries()) {
    if (r < top || r > bottom) {
      out.push(line);
      continue;
    }
    const selected = between(line, left, right);
    if (!selected || line.tiles.some((t) => t.right > left && merged(t))) return null;
    const tiles = change(selected, line);
    if (tiles.length) out.push({ ...line, tiles });
  }
  return out;
}

/** The tiles between two edges in each row from `top`: null when not all parted alike, or merged. */
function sameColumns(lines: readonly Line[], top: number, left: number, right: number) {
  const out: Tile[][] = [];
  for (const line of lines.slice(top)) {
    const tiles = between(line, left, right);
    const first = out[0];
    if (!tiles || tiles.some(merged)) return null;
    if (first && (first.length !== tiles.length || first.some((t, i) => t.left !== tiles[i]?.left)))
      return null;
    out.push(tiles);
  }
  return out;
}

/**
 * Word's Delete Cells (53.4): the selected cells go with their text. `"left"`: those after them
 * in their rows shift left (a row left without cells goes); `"up"`: those below them in their
 * columns shift up, and the last ones stay as empty cells. Not where a cell merged down the
 * table is in the way, nor while tracking.
 */
export function deleteCells(shift: "left" | "up"): Command {
  return (state, dispatch) => {
    if (tracking(state)) return false;
    const found = around(state);
    const { paragraph } = state.schema.nodes;
    if (!found || !paragraph) return false;
    const { table, top, bottom } = found;
    const edges = edgesOf(table, found.grid);
    const left = edges[found.left] as number;
    const right = edges[found.right + 1] as number;
    const lines = linesOf(table, edges);
    let next: Line[] | null;
    if (shift === "left") {
      next = shifted(lines, top, bottom, left, right, (_tiles, line) => [
        ...line.tiles.filter((t) => t.right <= left),
        ...line.tiles
          .filter((t) => t.left >= right)
          .map((t) => ({ ...t, left: t.left - right + left, right: t.right - right + left })),
      ]);
      if (next && !next.length) return deleteTable(state, dispatch);
    } else {
      const columns = sameColumns(lines, top, left, right);
      if (!columns) return false;
      const by = bottom - top + 1;
      next = lines.map((line, r) => {
        if (r < top) return line;
        const tiles =
          columns[r - top + by] ??
          (columns[r - top] as Tile[]).map((t) => ({
            ...t,
            cell: blank(t.cell)
              ? t.cell
              : t.cell.type.create(
                  { ...t.cell.attrs, controls: null },
                  emptyLike(t.cell, paragraph),
                ),
          }));
        return { ...line, tiles: withTiles(line, left, right, tiles) };
      });
    }
    return relined(state, dispatch, found, next, edges, top, columnAtEdge(left));
  };
}

// ---- Split Cells (53.4), Draw Table (53.6) ----------------------------------------------------------

/** How a cell is divided: the edges between its columns, and the parts of a row's height. */
interface Division {
  edges: readonly number[];
  rows: number;
}

/** `cell`'s blocks shared out over `count` cells, each ending with a paragraph; null where one would part a control. */
function sharedOut(cell: Node, count: number): Node[][] | null {
  const groups: Node[][] = [[]];
  cell.forEach((block, _o, i) => {
    (groups[groups.length - 1] as Node[]).push(block);
    if (block.isTextblock && i < cell.childCount - 1) groups.push([]);
  });
  if (count > 1 && cell.content.content.some((b) => (b.attrs.controls as string[] | null)?.length))
    if (groups.length > 1) return null;
  const out: Node[][] = [];
  let next = 0;
  for (let left = count; left > 0; left--) {
    const size = blank(cell) ? (left === count ? 1 : 0) : Math.ceil((groups.length - next) / left);
    out.push(groups.slice(next, next + size).flat());
    next += size;
  }
  return out;
}

/**
 * The table's lines with the cells in `divisions` (by position) divided. A row divided in height
 * becomes as many rows, its other cells merged down them; a cell merged down the table is parted
 * between its rows.
 */
function divided(
  { table, pos, grid }: Around,
  lines: readonly Line[],
  divisions: ReadonlyMap<number, Division>,
  /** Its paragraphs shared out over a cell's parts, or all in the first. */
  share = true,
): Line[] | CellsRefused {
  const { paragraph } = table.type.schema.nodes;
  if (!paragraph) return "nothing";
  const edges = edgesOf(table, grid);
  /** How many rows each becomes. */
  const parts = lines.map(() => 1);
  for (const c of grid) {
    const division = divisions.get(c.pos);
    if (!division || division.rows === 1) continue;
    if (c.rowSpan === 1) parts[c.row] = division.rows;
    else if (c.rowSpan % division.rows) return "rows";
  }
  for (const c of grid) {
    const rows = divisions.get(c.pos)?.rows ?? 1;
    // A cell of several rows to be parted, next to one whose row becomes several: which goes
    // where would be a guess.
    if (rows > 1 && c.rowSpan > 1 && parts.slice(c.row, c.row + c.rowSpan).some((n) => n > 1))
      return "merged";
    if (rows > 1 && c.rowSpan === 1 && rows !== parts[c.row]) return "rows";
  }
  const contents = new Map<number, readonly (readonly Node[])[]>();
  for (const c of grid) {
    const division = divisions.get(c.pos);
    if (!division) continue;
    const cell = table.nodeAt(c.pos - pos - 1) as Node;
    const count = (division.edges.length + 1) * division.rows;
    const shares = share ? sharedOut(cell, count) : [cell.content.content];
    if (!shares) return "control";
    contents.set(c.pos, shares);
  }
  const out: Line[] = [];
  for (const [r, line] of lines.entries()) {
    const count = parts[r] as number;
    for (let part = 0; part < count; part++) {
      const tiles: Tile[] = [];
      for (const { cell, column } of placed(line.row)) {
        const owner = coveringAt(grid, r, column) as GridCell;
        const [left, right] = [
          edges[owner.column] as number,
          edges[owner.column + owner.span] as number,
        ];
        const division = divisions.get(owner.pos);
        const covered = owner.pos !== undefined && r > owner.row;
        if (!division) {
          // Merged down the rows its own became.
          const more = count > 1 || owner.rowSpan > 1;
          const start = !covered && part === 0;
          const attrs = {
            ...cell.attrs,
            vMerge: more ? (start ? "restart" : "continue") : cell.attrs.vMerge,
          };
          tiles.push({
            left,
            right,
            cell:
              part > 0
                ? cell.type.create({ ...attrs, controls: null }, emptyLike(cell, paragraph))
                : attrs.vMerge === cell.attrs.vMerge
                  ? cell
                  : cell.type.create(attrs, cell.content),
          });
          continue;
        }
        const at = [left, ...division.edges, right];
        // Which of the cell's new rows this is, and whether it is the first of it.
        const size = owner.rowSpan > 1 ? owner.rowSpan / division.rows : 1;
        const index = owner.rowSpan > 1 ? Math.floor((r - owner.row) / size) : part;
        const starts = owner.rowSpan > 1 ? (r - owner.row) % size === 0 : true;
        const vMerge = size > 1 ? (starts ? "restart" : "continue") : null;
        for (let i = 0; i + 1 < at.length; i++) {
          const own = starts ? (contents.get(owner.pos)?.[index * (at.length - 1) + i] ?? []) : [];
          // A covered cell's own text, which Word does not show, is not dropped.
          const hidden = covered && i === 0 && !blank(cell) ? cell.content.content : [];
          const blocks = [...own, ...hidden];
          tiles.push({
            left: at[i] as number,
            right: at[i + 1] as number,
            cell: cell.type.create(
              { ...cell.attrs, gridSpan: null, vMerge, ...(part ? { controls: null } : {}) },
              blocks.length
                ? blocks
                : emptyLike(table.nodeAt(owner.pos - pos - 1) as Node, paragraph),
            ),
          });
        }
      }
      let { row } = line;
      if (count > 1) {
        const height = row.attrs.height as { value: number; rule?: string } | null;
        const each = height && { ...height, value: Math.max(Math.round(height.value / count), 1) };
        // The row's own identity stays with its first part.
        const own = part ? { attributes: null, controls: null } : {};
        row = row.type.create({ ...row.attrs, height: each, ...own }, row.content);
      }
      out.push({ row, tiles });
    }
  }
  return out;
}

export interface SplitCellsOptions {
  rows: number;
  columns: number;
  /** With several cells selected: merged first, then the one is split; else each is split. */
  merge?: boolean;
}

function splitPlan(
  state: EditorState,
  { rows, columns, merge }: SplitCellsOptions,
): { found: Around; next: Node; edges: number[] } | CellsRefused {
  if (tracking(state)) return "tracking";
  let found = around(state);
  if (!found) return "nothing";
  const valid = (n: number) => Number.isInteger(n) && n >= 1;
  if (!valid(rows) || !valid(columns) || columns > MAX_COLUMNS) return "columns";
  if (rows > 100) return "rows";
  const original = found;
  if (merge && state.selection instanceof CellSelection && state.selection.cells.length > 1) {
    const table = mergedTable(found);
    if (!table) return "merged";
    found = { ...found, table, grid: gridOf(table, found.pos) };
  }
  const { table, grid, top, bottom, left, right } = found;
  const edges = edgesOf(table, grid);
  const divisions = new Map<number, Division>();
  for (const c of grid) {
    if (c.row > bottom || c.row + c.rowSpan <= top || c.column > right || c.column + c.span <= left)
      continue;
    const [a, b] = [edges[c.column] as number, edges[c.column + c.span] as number];
    const inner = Array.from({ length: columns - 1 }, (_, i) =>
      Math.round(a + ((b - a) * (i + 1)) / columns),
    );
    // Parts no wider than what counts as one edge.
    if ((b - a) / columns < SNAP * 2) return "columns";
    divisions.set(c.pos, { edges: inner, rows });
  }
  const lines = divided(found, linesOf(table, edges), divisions);
  if (typeof lines === "string") return lines;
  const next = tableOf(table, lines, edges);
  return next ? { found: original, next, edges } : "columns";
}

/** Why Split Cells would not split the selection so (null: it would), for a dialog. */
export function splitCellsRefused(
  state: EditorState,
  options: SplitCellsOptions,
): CellsRefused | null {
  const plan = splitPlan(state, options);
  return typeof plan === "string" ? plan : null;
}

/**
 * Word's Split Cells (53.4): each selected cell (or, with `merge`, all of them made one) becomes
 * `rows` × `columns` cells as wide as each other, its paragraphs shared out over them in order.
 * The other cells of a row that becomes several span them. A cell merged down several rows splits
 * into a number that divides them, as Word. One undo step; refused as `splitCellsRefused` says.
 */
export function splitCells(options: SplitCellsOptions): Command {
  return (state, dispatch) => {
    if (options.rows === 1 && options.columns === 1 && !options.merge) return false;
    const plan = splitPlan(state, options);
    if (typeof plan === "string") return false;
    if (!dispatch) return true;
    const { found, next, edges } = plan;
    const column = columnAtEdge(edges[found.left] as number)(next);
    return apply(state, dispatch, (tr) =>
      replaceTable(tr, found.pos, found.table, next, found.top, column),
    );
  };
}

/**
 * Word's Draw Table inside a table (53.6): a line down (`"column"`) or across (`"row"`) the
 * cells at positions `cells` of one table. A line down goes at `at` of the first's width (0 to 1),
 * and parts each it crosses; one across parts the cells' row in two. Their text stays in the first part. One undo step; not while tracking.
 */
export function drawTableLine(
  cells: readonly number[],
  direction: "column" | "row",
  at = 0.5,
): Command {
  return (state, dispatch) => {
    if (tracking(state)) return false;
    const found = cells[0] === undefined ? null : aroundCell(state.doc, cells[0]);
    if (!found) return false;
    const edges = edgesOf(found.table, found.grid);
    const divisions = new Map<number, Division>();
    const [from, to] = [edges[found.left] as number, edges[found.right + 1] as number];
    const line = Math.round(from + (to - from) * at);
    let row = found.top;
    for (const c of found.grid) {
      if (!cells.includes(c.pos)) continue;
      const [a, b] = [edges[c.column] as number, edges[c.column + c.span] as number];
      if (direction === "row") divisions.set(c.pos, { edges: [], rows: 2 });
      else if (line - a >= MIN_COLUMN / 2 && b - line >= MIN_COLUMN / 2)
        divisions.set(c.pos, { edges: [line], rows: 1 });
      else continue;
      row = Math.min(row, c.row);
    }
    if (!divisions.size) return false;
    const lines = divided(found, linesOf(found.table, edges), divisions, false);
    if (typeof lines === "string") return false;
    return relined(state, dispatch, found, lines, edges, row, () => found.left);
  };
}

/**
 * Word's Eraser (53.6): the line at `side` of the cell at `cellPos`. Between two cells that make
 * one rectangle they become one, with both texts; another line, or the table's edge, is no longer
 * drawn. One undo step; merging not while tracking.
 */
export function eraseTableLine(
  cellPos: number,
  side: "top" | "left" | "bottom" | "right",
): Command {
  return (state, dispatch) => {
    const found = aroundCell(state.doc, cellPos);
    if (!found) return false;
    const { grid, table, pos, top, bottom, left, right } = found;
    const other = coveringAt(
      grid,
      side === "top" ? top - 1 : side === "bottom" ? bottom + 1 : top,
      side === "left" ? left - 1 : side === "right" ? right + 1 : left,
    );
    const across = side === "left" || side === "right";
    const alike =
      other &&
      (across
        ? other.row === top && other.row + other.rowSpan - 1 === bottom
        : other.column === left && other.column + other.span - 1 === right);
    if (!alike) return setCellBorder(cellPos, side, null)(state, dispatch);
    if (tracking(state)) return false;
    const next = mergedTable({
      ...found,
      top: Math.min(top, other.row),
      bottom: Math.max(bottom, other.row + other.rowSpan - 1),
      left: Math.min(left, other.column),
      right: Math.max(right, other.column + other.span - 1),
    });
    if (!next) return false;
    return apply(state, dispatch, (tr) =>
      replaceTable(tr, pos, table, next, Math.min(top, other.row), Math.min(left, other.column)),
    );
  };
}

// ---- Moving the table (53.7) ----------------------------------------------------------------------

/**
 * The table around the selection before the block above it (-1) or after the one below (1), as
 * its handle on the page drags it. A table of the body itself (not one in a cell, a header or a
 * note); where `moveBlocks` refuses it goes nowhere. While tracking it is recorded as
 * `moveBlocks` does.
 */
export function moveTable(dir: -1 | 1): Command {
  return (state, dispatch) => {
    const found = around(state);
    if (!found) return false;
    const { doc } = state;
    const { pos, table } = found;
    const $pos = doc.resolve(pos);
    const next = $pos.depth === 0 ? doc.maybeChild($pos.index() + (dir < 0 ? -1 : 1)) : null;
    if (!next) return false;
    const end = pos + table.nodeSize;
    const at = dir < 0 ? pos - next.nodeSize : end + next.nodeSize;
    return moveBlocks(
      pos,
      end,
      at,
    )(
      state,
      dispatch &&
        ((tr) => {
          // Still selected, to move on; tracked, what is selected is the one put in.
          const to = dir < 0 ? at : at - table.nodeSize;
          const moved = tracking(state) ? null : aroundCell(tr.doc, to + 2);
          if (moved?.table.eq(table)) tr.setSelection(partSelection(tr.doc, moved, "table"));
          dispatch(tr);
        }),
    );
  };
}

/** `command` while all of a table is selected; else the key is the text's. */
const whenTableSelected =
  (command: Command): Command =>
  (state, dispatch) => {
    const found = state.selection instanceof CellSelection && around(state);
    return (
      !!found &&
      state.selection.eq(partSelection(state.doc, found, "table")) &&
      command(state, dispatch)
    );
  };

/**
 * Tab and Shift+Tab between cells: before the lists' Tab (in a cell Word moves, numbered or not).
 * Word's Split Table; its Alt+Shift+Up and Down with all of the table selected.
 * @internal
 */
export function tableKeymap(): Plugin {
  return new Plugin({
    keymap: {
      Tab: goToCell(1),
      "Shift-Tab": goToCell(-1),
      "Mod-Shift-Enter": splitTable,
      "Alt-Shift-ArrowUp": whenTableSelected(moveTable(-1)),
      "Alt-Shift-ArrowDown": whenTableSelected(moveTable(1)),
    },
  });
}
