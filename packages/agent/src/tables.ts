/**
 * Table operations (23.3, ADR-0013): a table named by its handle, its rows and columns by the
 * indexes `read` prints (`r1 c1`: rows as with every change accepted, grid columns). Each is a
 * core command run with the selection where it acts, so every edit is tracked as the editor
 * tracks it; what Word cannot track (columns, merging, widths) only untracked, where the session
 * allows it (`untrackedEdit`, ADR-0024).
 */
import {
  autoFitTable as autoFitTableCommand,
  type CellBorderPreset,
  CellSelection,
  type Command,
  type ConvertRefused,
  deleteCells as deleteCellsCommand,
  deleteColumns as deleteColumnsCommand,
  deleteRows as deleteRowsCommand,
  distributeColumns as distributeColumnsCommand,
  type EditorState,
  type FormulaProblem,
  Fragment,
  formulaResult,
  insertCells as insertCellsCommand,
  insertColumn,
  insertFormula,
  insertRow,
  insertTable as insertTableCommand,
  joinHistory,
  type MeasureJSON,
  mergeCells as mergeCellsCommand,
  type Node,
  type ResolvedPos,
  Slice,
  type SortKey,
  type SortType,
  setCellBorders as setCellBordersCommand,
  setCellShading,
  setTableProperties as setTablePropertiesCommand,
  setTableStyle as setTableStyleCommand,
  setTableStyleOptions as setTableStyleOptionsCommand,
  setTextDirection,
  sort as sortCommand,
  sortTarget,
  splitCell as splitCellCommand,
  splitCells as splitCellsCommand,
  splitTable as splitTableCommand,
  type TablePropertiesChange,
  type TableStyleOptions,
  TextSelection,
  tablePropertiesAt,
  tableStyles,
  tableToText as tableToTextCommand,
  tableToTextRefused,
  textToTable as textToTableCommand,
  textToTablePlan,
  toggleHeaderRow,
} from "@folijs/core";
import {
  type Changed,
  type Context,
  changed,
  inline,
  MAX_WRITTEN,
  quote,
  resolve,
} from "./operations.js";
import { LINES } from "./pages.js";
import { readBlocks } from "./read.js";
import { type Refusal, type Result, refuse } from "./result.js";
import { runUntracked, untrackedRefusal, withUntracked } from "./untracked.js";

/** The depth of the innermost cell around `$pos`, or -1. */
function cellDepth($pos: ResolvedPos): number {
  for (let d = $pos.depth; d > 0; d--) if ($pos.node(d).type.name === "tableCell") return d;
  return -1;
}

/** Word's limits: what `insertTable` of core takes. */
const MAX_ROWS = 1000;
const MAX_COLUMNS = 63;

/** A cell where `read` puts it. */
interface Placed {
  pos: number;
  node: Node;
  column: number;
  span: number;
}
/** A row `read` counts: its index among the table's rows, and its cells. */
interface Row {
  index: number;
  pos: number;
  node: Node;
  cells: Placed[];
}

/**
 * The rows of the table at `pos` as `read` numbers them: those not deleted as tracked changes
 * (`all`: those too).
 */
function rowsOf(pos: number, table: Node, all = false): Row[] {
  const rows: Row[] = [];
  table.forEach((row, offset, index) => {
    if (!all && (row.attrs.revision as { deletion?: unknown } | null)?.deletion) return;
    const start = pos + 1 + offset;
    const cells: Placed[] = [];
    let column = 1 + ((row.attrs.gridBefore as number | null) ?? 0);
    row.forEach((cell, cellOffset) => {
      const span = (cell.attrs.gridSpan as number | null) ?? 1;
      cells.push({ pos: start + 1 + cellOffset, node: cell, column, span });
      column += span;
    });
    rows.push({ index, pos: start, node: row, cells });
  });
  return rows;
}

interface Table {
  handle: string;
  pos: number;
  node: Node;
  rows: Row[];
}

/** The table `handle` names: a table's own, or a paragraph's in one of its cells. */
function tableOf(context: Context, handle: string): Table | Refusal {
  const found = resolve(context, handle);
  if ("ok" in found) return found;
  let { pos, node } = found;
  if (node.type.name !== "table") {
    const $pos = context.editor.state.doc.resolve(pos);
    const depth = cellDepth($pos);
    if (depth < 0)
      return refuse(
        "invalid",
        `Block ${handle} is not a table or in one. A table is named by the handle of its "table" line, or of a paragraph in one of its cells.`,
      );
    pos = $pos.before(depth - 2);
    node = $pos.node(depth - 2);
  }
  return { handle: context.handles.at(pos, node), pos, node, rows: rowsOf(pos, node) };
}

const count = (n: number, one: string) => `${n} ${one}${n === 1 ? "" : "s"}`;

/** The row `row` (1-based, as read prints it), or why there is none. */
function rowAt(table: Table, row: unknown): Row | Refusal {
  const found = Number.isInteger(row) ? table.rows[(row as number) - 1] : undefined;
  return (
    found ??
    refuse(
      "invalid",
      `Table ${table.handle} has ${count(table.rows.length, "row")}: row is 1 to ${table.rows.length}.`,
    )
  );
}

/**
 * The cell at `row`, grid column `column`: the one spanning it, or the top of the vertical merge
 * that covers it (where its text is).
 */
function cellAt(table: Table, row: unknown, column: unknown): Placed | Refusal {
  let r = rowAt(table, row);
  if ("ok" in r) return r;
  const columns = Math.max(
    0,
    ...table.rows.map((x) => x.cells.reduce((n, c) => Math.max(n, c.column + c.span - 1), 0)),
  );
  const at = (x: Row) =>
    x.cells.find((c) => (column as number) >= c.column && (column as number) < c.column + c.span);
  let cell = Number.isInteger(column) ? at(r) : undefined;
  if (!cell)
    return refuse(
      "invalid",
      `Row ${row as number} of table ${table.handle} has no cell in column ${String(column)}: columns are 1 to ${columns}.`,
    );
  // Merged up: the text is in the merge's top cell.
  for (let i = table.rows.indexOf(r) - 1; cell.node.attrs.vMerge === "continue" && i >= 0; i--) {
    r = table.rows[i] as Row;
    cell = at(r) ?? cell;
  }
  return cell;
}

/** The table's blocks as they read now: its line and its cells' blocks. */
function tableBlocks(context: Context, handle: string): Changed {
  const blocks = readBlocks(context.editor.state, context.handles);
  const inTable = new Set([handle]);
  const handles = blocks
    .filter((b) => {
      const mine = b.handle === handle || (b.cell && inTable.has(b.cell.table));
      // A table nested in a cell is part of it too.
      if (mine && b.kind === "table") inTable.add(b.handle);
      return mine;
    })
    .map((b) => b.handle);
  return changed(context, handles);
}

/** `command`, its change part of the undo step before it: one call, one undo step. */
const joined =
  (command: Command): Command =>
  (state, dispatch) =>
    command(state, dispatch && ((tr) => dispatch(tr.setMeta(joinHistory, true))));

/** Puts the caret in a cell's first paragraph. */
const caretIn = (context: Context, cell: { pos: number }) => context.editor.select(cell.pos + 2);

/**
 * Puts the caret where core's row commands act on `row` alone: a cell not in a vertical merge
 * (a merged cell stands for every row of its merge). False when every cell of the row is.
 */
function caretInRow(context: Context, row: Row): boolean {
  const cell = row.cells.find((c) => !c.node.attrs.vMerge);
  if (cell) caretIn(context, cell);
  return !!cell;
}
const MERGED = (table: string, row: number) =>
  `Every cell of row ${row} of table ${table} is part of a vertical merge, which runs over rows around it: Foli cannot insert or delete next to it alone. Nothing was changed.`;

/** Handles of the paragraphs in `node` (at `pos`): a row's or a cell's. */
function paragraphsIn(context: Context, pos: number, node: Node): string[] {
  const out: string[] = [];
  node.descendants((child, offset) => {
    if (child.type.name !== "paragraph") return true;
    out.push(context.handles.at(pos + 1 + offset, child));
    return false;
  });
  return out;
}

/**
 * The answer of a table operation: the blocks it changed (their handles; default the table's
 * own line), and the whole table as it reads now.
 */
function answer(context: Context, table: string, changedHandles?: readonly string[]): Changed {
  const whole = tableBlocks(context, table);
  const wanted = new Set(changedHandles ?? [table]);
  return { blocks: whole.blocks.filter((b) => wanted.has(b.handle)), text: whole.text };
}

/** Rows of cell texts as a model gives them, or why they are not. */
function cellTexts(value: unknown, what: string): string[][] | Refusal {
  const rows = Array.isArray(value) ? value : null;
  if (
    !rows?.length ||
    !rows.every((r) => Array.isArray(r) && r.every((c) => typeof c === "string"))
  )
    return refuse(
      "invalid",
      `${what} is a list of rows, each a list of its cells' texts: [["Name", "Price"], ["Tea", "3.50"]].`,
    );
  const written = rows.flat().reduce((n: number, t: string) => n + t.length, 0);
  if (written > MAX_WRITTEN)
    return refuse("invalid", `That is ${written} characters: more than ${MAX_WRITTEN} at once.`);
  return rows as string[][];
}

/** Fills `cells` (positions in the document as it is) with `texts`, in one transaction. */
function fill(
  context: Context,
  cells: readonly { pos: number; node: Node }[],
  texts: readonly string[],
) {
  const { editor } = context;
  const tr = editor.state.tr;
  // From the last: a filled cell moves the ones after it.
  for (let i = Math.min(cells.length, texts.length) - 1; i >= 0; i--) {
    const cell = cells[i] as { pos: number; node: Node };
    // A cell a vertical merge goes on through takes no text: it is the merge's top cell's.
    if (cell.node.attrs.vMerge === "continue") continue;
    const nodes = inline(editor, texts[i] as string);
    if (nodes.length) tr.insert(cell.pos + 2, nodes);
  }
  if (tr.docChanged) editor.dispatch(tr);
}

export interface InsertTableOptions {
  /** Next to the block: after it (default) or before it. */
  where?: "after" | "before";
  /** Make the first row a header row (repeated on each page). */
  header?: boolean;
  /** A table style by name, as `tableStyles` lists them; null: none. Default: Word's Table Grid. */
  style?: string | null;
}

/** The table style named `name` (capitals do not count), or why there is none. */
function tableStyle(context: Context, name: unknown): string | Refusal {
  const names = tableStyles(context.editor.state);
  const found = names.find(
    (n) => typeof name === "string" && n.toLowerCase() === name.trim().toLowerCase(),
  );
  return (
    found ??
    refuse(
      "unknown-style",
      `There is no table style ${quote(String(name))}. The table styles are: ${names.map((n) => quote(n)).join(", ")}.`,
    )
  );
}

/**
 * Where to put the caret for core's `insertTable` to put a table next to the block at `pos`:
 * at a paragraph's end it goes after, at its start before.
 */
function caretFor(
  context: Context,
  pos: number,
  node: Node,
  where: "after" | "before",
): number | null {
  const $pos = context.editor.state.doc.resolve(pos);
  const parent = $pos.parent;
  const index = $pos.index();
  const paragraph = (n: Node | null | undefined) => n?.type.name === "paragraph";
  if (paragraph(node)) {
    if (where === "before") return pos + 1;
    if (node.content.size) return pos + node.nodeSize - 1;
    // After an empty paragraph: before the next one, else at its own start (before it).
    const next = parent.maybeChild(index + 1);
    return paragraph(next) ? pos + node.nodeSize + 1 : pos + 1;
  }
  if (where === "after") {
    const next = parent.maybeChild(index + 1);
    return paragraph(next) ? pos + node.nodeSize + 1 : null;
  }
  const previous = parent.maybeChild(index - 1);
  return paragraph(previous) ? pos - 1 : null;
}

/** @internal */
export function insertTable(
  context: Context,
  handle: string,
  cells: readonly (readonly string[])[],
  options: InsertTableOptions = {},
): Result<Changed> {
  const { editor } = context;
  const texts = cellTexts(cells, "cells");
  if ("ok" in texts) return texts;
  const columns = Math.max(...texts.map((r) => r.length));
  if (texts.length > MAX_ROWS || columns > MAX_COLUMNS || columns < 1)
    return refuse("invalid", `A table has 1 to ${MAX_ROWS} rows and 1 to ${MAX_COLUMNS} columns.`);
  const where = options.where ?? "after";
  if (where !== "after" && where !== "before")
    return refuse("invalid", 'where is "after" or "before".');
  const style =
    options.style === undefined || options.style === null
      ? null
      : tableStyle(context, options.style);
  if (style && typeof style !== "string") return style;
  const found = resolve(context, handle);
  if ("ok" in found) return found;
  const caret = caretFor(context, found.pos, found.node, where);
  if (caret === null)
    return refuse(
      "invalid",
      `A table goes next to a paragraph, and there is none ${where} block ${handle}: insert one there first (insert_paragraphs), then the table next to it.`,
    );
  editor.select(caret);
  const before = editor.state.doc;
  if (!editor.run(insertTableCommand(texts.length, columns)) || editor.state.doc === before)
    return refuse(
      "refused",
      `A table could not be inserted ${where} block ${handle} (a locked content control?). Nothing was changed.`,
    );
  // The caret is in its first cell.
  const $from = editor.state.selection.$from;
  const depth = cellDepth($from);
  const tablePos = $from.before(depth - 2);
  const made = (): Table => {
    const node = editor.state.doc.nodeAt(tablePos) as Node;
    return {
      handle: context.handles.at(tablePos, node),
      pos: tablePos,
      node,
      rows: rowsOf(tablePos, node),
    };
  };
  const table = made();
  fill(
    context,
    table.rows.flatMap((r) => r.cells),
    texts.flatMap((r) => Array.from({ length: columns }, (_, i) => r[i] ?? "")),
  );
  if (options.header) {
    caretIn(context, made().rows[0]?.cells[0] as Placed);
    if (!editor.run(toggleHeaderRow))
      return refuse(
        "refused",
        "The table's first row could not be made a header row. Nothing was changed.",
      );
  }
  if ((style && style !== "Table Grid") || options.style === null) {
    caretIn(context, made().rows[0]?.cells[0] as Placed);
    if (!editor.run(setTableStyleCommand(style ?? null)))
      return refuse("refused", "The table's style could not be set. Nothing was changed.");
  }
  return { ok: true, ...tableBlocks(context, table.handle) };
}

/** @internal */
export function insertRows(
  context: Context,
  handle: string,
  row: number,
  cells: readonly (readonly string[])[],
  where: "after" | "before" = "after",
): Result<Changed> {
  const { editor } = context;
  const table = tableOf(context, handle);
  if ("ok" in table) return table;
  const reference = rowAt(table, row);
  if ("ok" in reference) return reference;
  const texts = cellTexts(cells, "cells");
  if ("ok" in texts) return texts;
  if (where !== "after" && where !== "before")
    return refuse("invalid", 'where is "after" or "before".');
  const most = reference.cells.length;
  const long = texts.findIndex((r) => r.length > most);
  if (long >= 0)
    return refuse(
      "invalid",
      `A new row is made like row ${row}, which has ${count(most, "cell")}: row ${long + 1} of cells gives ${texts[long]?.length}.`,
    );
  if (texts.length > MAX_ROWS) return refuse("invalid", `At most ${MAX_ROWS} rows at once.`);
  if (!caretInRow(context, reference)) return refuse("refused", MERGED(table.handle, row));
  const made: number[] = [];
  for (const [i, rowTexts] of texts.entries()) {
    const before = editor.state.doc;
    // The first next to the reference row; the others after the one just made.
    if (
      !editor.run(insertRow(i === 0 && where === "before" ? -1 : 1)) ||
      editor.state.doc === before
    )
      return refuse(
        "refused",
        `Rows could not be inserted in table ${table.handle} (a locked content control?). Nothing was changed.`,
      );
    const $from = editor.state.selection.$from;
    const depth = cellDepth($from);
    const rows = () => rowsOf(table.pos, editor.state.doc.nodeAt(table.pos) as Node);
    const index = rows().find((r) => r.pos === $from.before(depth - 1))?.index;
    if (index === undefined)
      return refuse(
        "refused",
        `Rows could not be inserted in table ${table.handle}. Nothing was changed.`,
      );
    made.push(index);
    const fresh = rows().find((r) => r.index === index) as Row;
    // A cell a vertical merge goes on through has no text of its own: text for it is refused.
    const merged = fresh.cells.findIndex(
      (c, k) => c.node.attrs.vMerge === "continue" && (rowTexts[k] ?? "") !== "",
    );
    if (merged >= 0)
      return refuse(
        "invalid",
        `Cell ${merged + 1} of a new row (column ${fresh.cells[merged]?.column}) goes on the vertical merge above it, whose text is its top cell's: give "" for it. Nothing was changed.`,
      );
    fill(context, fresh.cells, rowTexts);
    // The caret back in the new row (filling moved it): the next one goes after it.
    caretInRow(context, rows().find((r) => r.index === index) as Row);
  }
  const node = editor.state.doc.nodeAt(table.pos) as Node;
  const handles = rowsOf(table.pos, node)
    .filter((r) => made.includes(r.index))
    .flatMap((r) => paragraphsIn(context, r.pos, r.node));
  return { ok: true, ...answer(context, table.handle, handles) };
}

/** @internal */
export function deleteRows(
  context: Context,
  handle: string,
  rows: readonly number[],
): Result<{ text: string; blocks: Changed["blocks"]; rows: number }> {
  const { editor } = context;
  const table = tableOf(context, handle);
  if ("ok" in table) return table;
  if (!Array.isArray(rows) || !rows.length)
    return refuse("invalid", "rows is a list of row numbers, as read prints them: [2, 3].");
  const picked: Row[] = [];
  for (const r of new Set(rows)) {
    const found = rowAt(table, r);
    if ("ok" in found) return found;
    picked.push(found);
  }
  // A row starting a vertical merge that goes on below it: its text is the merge's, which a
  // tracked deletion would hide. Deleted only with every row the merge covers.
  for (const row of picked) {
    const at = table.rows.indexOf(row);
    for (const cell of row.cells) {
      if (cell.node.attrs.vMerge !== "restart") continue;
      const covered: Row[] = [];
      for (const below of table.rows.slice(at + 1)) {
        const goesOn = below.cells.some(
          (c) => c.column === cell.column && c.node.attrs.vMerge === "continue",
        );
        if (!goesOn) break;
        covered.push(below);
      }
      if (covered.some((r) => !picked.includes(r)))
        return refuse(
          "refused",
          `Row ${at + 1} of table ${table.handle} starts a vertical merge in column ${cell.column} that goes on to row ${table.rows.indexOf(covered[covered.length - 1] as Row) + 1}, and holds its text: delete those rows with it, or set the text of a row that stays first. Nothing was changed.`,
        );
    }
  }
  // From the last: rows deleted as tracked changes stay, and those before keep their place.
  picked.sort((a, b) => b.index - a.index);
  for (const row of picked) {
    const node = editor.state.doc.nodeAt(table.pos);
    if (node?.type.name !== "table") break;
    const now = rowsOf(table.pos, node).find((r) => r.index === row.index);
    if (!now) continue;
    const number = table.rows.indexOf(row) + 1;
    if (!caretInRow(context, now)) return refuse("refused", MERGED(table.handle, number));
    const before = editor.state.doc;
    if (!editor.run(deleteRowsCommand) || editor.state.doc === before)
      return refuse(
        "refused",
        `Row ${number} of table ${table.handle} could not be deleted (a locked content control?). Nothing was changed.`,
      );
  }
  const all = picked.length === table.rows.length;
  const numbers = [...new Set(rows)].sort((a, b) => a - b).join(", ");
  const { text } = all ? { text: "" } : tableBlocks(context, table.handle);
  // A row of one's own insertion goes; any other stays, a tracked deletion.
  const how = "(a tracked deletion; a row you inserted yourself is removed)";
  return {
    ok: true,
    blocks: [],
    rows: picked.length,
    text: all
      ? `Deleted table ${table.handle}, every row of it ${how}.`
      : `Deleted ${picked.length === 1 ? "row" : "rows"} ${numbers} of table ${table.handle} ${how}. The table now reads:\n${text}`,
  };
}

/** A cell's new text: where it is, as read prints it. */
export interface CellText {
  row: number;
  column: number;
  text: string;
}

/** @internal */
export function setCells(
  context: Context,
  handle: string,
  cells: readonly CellText[],
): Result<Changed> {
  const { editor } = context;
  const table = tableOf(context, handle);
  if ("ok" in table) return table;
  if (!Array.isArray(cells) || !cells.length)
    return refuse(
      "invalid",
      'cells is a list of { row, column, text }: [{ "row": 2, "column": 1, "text": "Tea" }].',
    );
  const targets = new Map<number, { cell: Placed; text: string }>();
  let written = 0;
  for (const given of cells) {
    if (typeof given?.text !== "string")
      return refuse("invalid", "Each cell has its text: a string.");
    const cell = cellAt(table, given.row, given.column);
    if ("ok" in cell) return cell;
    if (cell.node.content.content.some((b) => b.type.name !== "paragraph"))
      return refuse(
        "invalid",
        `The cell at row ${given.row}, column ${given.column} of table ${table.handle} holds a table: edit its paragraphs by their handles instead.`,
      );
    written += given.text.length;
    targets.set(cell.pos, { cell, text: given.text });
  }
  if (written > MAX_WRITTEN)
    return refuse("invalid", `That is ${written} characters: more than ${MAX_WRITTEN} at once.`);
  const before = editor.state.doc;
  const tr = editor.state.tr;
  // From the last cell: each replacement moves the ones after it.
  for (const { cell, text } of [...targets.values()].sort((a, b) => b.cell.pos - a.cell.pos)) {
    const from = cell.pos + 2;
    const to = cell.pos + cell.node.nodeSize - 2;
    const marks = cell.node.firstChild?.firstChild?.marks ?? [];
    const nodes = inline(editor, text).map((n) =>
      n.isText
        ? n.mark(
            marks.filter((m) => !["insertion", "deletion", "formatChange"].includes(m.type.name)),
          )
        : n,
    );
    if (from === to && !nodes.length) continue;
    tr.replace(from, to, new Slice(Fragment.from(nodes), 0, 0));
  }
  if (tr.docChanged) editor.dispatch(tr);
  if (tr.docChanged && editor.state.doc === before)
    return refuse(
      "refused",
      `The cells of table ${table.handle} could not be changed (a locked content control?). Nothing was changed.`,
    );
  const now = tableOf(context, table.handle);
  if ("ok" in now) return { ok: true, ...tableBlocks(context, table.handle) };
  const handles = cells.flatMap((c) => {
    const cell = cellAt(now, c.row, c.column);
    return "ok" in cell ? [] : paragraphsIn(context, cell.pos, cell.node);
  });
  return { ok: true, ...answer(context, table.handle, handles) };
}

/** @internal */
export function setTableStyle(
  context: Context,
  handle: string,
  style: string | null,
): Result<Changed> {
  const { editor } = context;
  const table = tableOf(context, handle);
  if ("ok" in table) return table;
  const name = style === null ? null : tableStyle(context, style);
  if (name !== null && typeof name !== "string") return name;
  caretIn(context, table.rows[0]?.cells[0] as Placed);
  if (!editor.run(setTableStyleCommand(name)))
    return refuse("refused", `The style of table ${table.handle} could not be set.`);
  return { ok: true, ...answer(context, table.handle) };
}

export interface ShadeOptions {
  /** Only this row (with `column`: only that cell). */
  row?: number;
  /** Only this column (with `row`: only that cell). */
  column?: number;
}

/**
 * Selects the cells `options` names: a row's, a column's, one cell, or (default) every cell of
 * the table, as Word's Table tools act on a selection. Null when selected, else why not.
 */
function selectCells(context: Context, table: Table, options: ShadeOptions): Refusal | null {
  const { editor } = context;
  const { row, column } = options;
  const last = table.rows.length;
  const rows = row === undefined ? [1, last] : [row, row];
  const firsts = table.rows.map((r) => r.cells[0]?.column ?? 1);
  const ends = table.rows.map((r) =>
    r.cells.reduce((n, c) => Math.max(n, c.column + c.span - 1), 0),
  );
  const columns =
    column === undefined ? [Math.min(...firsts), Math.max(...ends)] : [column, column];
  const pick = (r: number, c: number, side: "first" | "last") => {
    const x = rowAt(table, r);
    if ("ok" in x) return x;
    if (column !== undefined) return cellAt(table, r, c);
    const cell = side === "first" ? x.cells[0] : x.cells[x.cells.length - 1];
    return cell ?? refuse("invalid", `Row ${r} has no cells.`);
  };
  const anchor = pick(rows[0] as number, columns[0] as number, "first");
  if ("ok" in anchor) return anchor;
  const head = pick(rows[1] as number, columns[1] as number, "last");
  if ("ok" in head) return head;
  editor.dispatch(
    editor.state.tr.setSelection(CellSelection.create(editor.state.doc, anchor.pos, head.pos)),
  );
  return null;
}

/** @internal */
export function shadeCells(
  context: Context,
  handle: string,
  fill: string | null,
  options: ShadeOptions = {},
): Result<Changed> {
  const { editor } = context;
  const table = tableOf(context, handle);
  if ("ok" in table) return table;
  const color = typeof fill === "string" ? fill.trim().replace(/^#/, "") : fill;
  if (color !== null && !/^[0-9A-Fa-f]{6}$/.test(color))
    return refuse(
      "invalid",
      'fill is a color as RRGGBB ("D9E2F3"), or null to take the shading off.',
    );
  const selected = selectCells(context, table, options);
  if (selected) return selected;
  if (!editor.run(setCellShading(color)))
    return refuse("refused", `The cells of table ${table.handle} could not be shaded.`);
  return { ok: true, ...answer(context, table.handle) };
}

/**
 * @internal
 * Makes the first `count` rows the header rows (repeated on each page), and no others: each
 * row's own property, tracked as its formatting change (23.2).
 */
export function setHeaderRows(context: Context, handle: string, count: number): Result<Changed> {
  const { editor } = context;
  const table = tableOf(context, handle);
  if ("ok" in table) return table;
  if (!Number.isInteger(count) || count < 0 || count > table.rows.length)
    return refuse(
      "invalid",
      `count is how many rows from the top are header rows: 0 to ${table.rows.length}.`,
    );
  const tr = editor.state.tr;
  table.rows.forEach((row, i) => {
    const header = i < count;
    if ((row.node.attrs.header === true) !== header)
      tr.setNodeMarkup(row.pos, row.node.type, { ...row.node.attrs, header: header || null });
  });
  if (tr.docChanged) {
    const before = editor.state.doc;
    editor.dispatch(tr);
    if (editor.state.doc === before)
      return refuse(
        "refused",
        `The header rows of table ${table.handle} could not be set (a locked content control?).`,
      );
  }
  return { ok: true, ...answer(context, table.handle) };
}

// ---- Table Design and Layout (43.5) -------------------------------------------------------------

/** Table Design's Table Style Options, by Word's names. */
const LOOK = [
  "headerRow",
  "totalRow",
  "bandedRows",
  "firstColumn",
  "lastColumn",
  "bandedColumns",
] as const;

/** Word's Borders menu for cells, by core's names. */
const PRESETS: readonly CellBorderPreset[] = [
  "all",
  "outside",
  "inside",
  "insideH",
  "insideV",
  "top",
  "bottom",
  "left",
  "right",
  "diagonalDown",
  "diagonalUp",
  "none",
];

/** Borders to draw on cells: which edges, and the pen (Word's ½ point single line by default). */
export interface CellBorders {
  sides: CellBorderPreset;
  /** A Word line style: single, double, dotted, dashed, thick… */
  style?: string;
  /** In points, 0.25 to 6. */
  width?: number;
  /** RRGGBB, or "auto". */
  color?: string;
}

/**
 * @internal Draws the edges `borders.sides` names of the cells `where` names (default: every
 * cell), or takes them off ("none"), tracked as the cells' formatting (`w:tcPrChange`).
 */
export function setCellBorders(
  context: Context,
  handle: string,
  borders: CellBorders,
  where: ShadeOptions = {},
): Result<Changed> {
  const table = tableOf(context, handle);
  if ("ok" in table) return table;
  const { sides, style = "single", width = 0.5, color = "auto" } = borders ?? ({} as CellBorders);
  if (!PRESETS.includes(sides))
    return refuse("invalid", `borders sides is one of ${PRESETS.join(", ")}.`);
  if (!LINES.has(style))
    return refuse(
      "invalid",
      "borders style is a Word line style: single, double, dotted, dashed, thick, triple, wave, dotDash…",
    );
  if (typeof width !== "number" || !Number.isFinite(width) || width < 0.25 || width > 6)
    return refuse("invalid", "borders width is in points, 0.25 to 6.");
  if (color !== "auto" && !/^[0-9A-Fa-f]{6}$/.test(color))
    return refuse("invalid", 'borders color is RRGGBB, or "auto".');
  const selected = selectCells(context, table, where);
  if (selected) return selected;
  const pen = {
    style,
    size: Math.round(width * 8),
    space: 0,
    color: color === "auto" ? color : color.toUpperCase(),
  };
  if (!context.editor.run(setCellBordersCommand(sides, pen, false)))
    return refuse(
      "refused",
      sides.startsWith("inside")
        ? `${sides} draws between the cells named, and there is one ${sides === "insideV" ? "column" : sides === "insideH" ? "row" : "row and column"} of them: name more (leave row or column out). Nothing was changed.`
        : `The borders of table ${table.handle} could not be set (a locked content control?).`,
    );
  return { ok: true, ...answer(context, table.handle) };
}

type Side = "top" | "left" | "bottom" | "right";

/**
 * Table Properties, Table Style Options and Text Direction (43.5), lengths in points: the
 * table's `width` (or a percent of the text width, "50%"; null: none), `alignment`, `indent`,
 * `cellSpacing` (null: none), `margins` (its cells' default), `autoResize` (Automatically resize
 * to fit contents) and style options (`headerRow`, `bandedRows`…); the rows' `rowHeight` (at
 * least, or `{ exactly }`; null: as the text needs) and `allowBreak` (across pages); the cells'
 * `cellWidth` (as `width`), `verticalAlign`, `cellMargins` (null: the table's), `wrapText` and
 * `textDirection`.
 */
export interface TableFormat extends Partial<TableStyleOptions> {
  width?: number | string | null;
  alignment?: "left" | "center" | "right";
  indent?: number;
  cellSpacing?: number | null;
  margins?: Partial<Record<Side, number>>;
  autoResize?: boolean;
  rowHeight?: number | { exactly: number } | null;
  allowBreak?: boolean;
  cellWidth?: number | string | null;
  verticalAlign?: "top" | "center" | "bottom";
  cellMargins?: Partial<Record<Side, number>> | null;
  wrapText?: boolean;
  textDirection?: "horizontal" | "down" | "up";
}

/** Word's largest length (22 inches), in points. */
const MOST = 1584;
const points = (v: unknown, least = 0) =>
  typeof v === "number" && Number.isFinite(v) && v >= least && v <= MOST;
const twips = (v: number) => Math.round(v * 20);

/** A preferred width in points or a percent, as core measures it; a string says what is wrong. */
function measure(v: unknown, what: string): MeasureJSON | null | string {
  if (v === null) return null;
  if (points(v) && (v as number) > 0) return { value: twips(v as number), type: "dxa" };
  const percent = typeof v === "string" ? /^(\d+(?:\.\d+)?)\s*%$/.exec(v.trim()) : null;
  const share = Number(percent?.[1]);
  if (share > 0 && share <= 100) return { value: Math.round(share * 50), type: "pct" };
  return `${what} is in points or a percent ("50%"), more than 0; or null.`;
}

/** Margins in points, as twips; a string says what is wrong. */
function margins(v: unknown, what: string): Partial<Record<Side, number>> | string {
  const sides = ["top", "left", "bottom", "right"];
  const entries = v && typeof v === "object" ? Object.entries(v) : [];
  if (!entries.length || entries.some(([k, x]) => !sides.includes(k) || !points(x)))
    return `${what} is { top, left, bottom, right }, each in points.`;
  return Object.fromEntries(entries.map(([k, x]) => [k, twips(x as number)]));
}

const DIRECTIONS = { horizontal: "lrTb", down: "tbRl", up: "btLr" } as const;
const ONE_OF = (what: string, values: readonly string[]) => `${what} is ${values.join(", ")}.`;

/** `format` as core's changes, or what is wrong with it. */
function propertiesChange(
  context: Context,
  format: TableFormat,
): { change: TablePropertiesChange; look: Partial<TableStyleOptions> } | string {
  const known = new Set<string>([
    ...LOOK,
    "width",
    "alignment",
    "indent",
    "cellSpacing",
    "margins",
    "autoResize",
    "rowHeight",
    "allowBreak",
    "cellWidth",
    "verticalAlign",
    "cellMargins",
    "wrapText",
    "textDirection",
  ]);
  const keys = Object.keys(format ?? {});
  const unknown = keys.find((k) => !known.has(k));
  // The tool's description leaves the list to this answer.
  if (unknown || !keys.length)
    return `${unknown ? `properties have no ${unknown}` : "Say which properties to set"}: they are ${[...known].join(", ")}.`;
  const f = format;
  const change: TablePropertiesChange = {};
  const look: Partial<TableStyleOptions> = {};
  for (const key of LOOK)
    if (f[key] !== undefined) {
      if (typeof f[key] !== "boolean") return `${key} is true or false.`;
      look[key] = f[key];
    }
  for (const key of ["width", "cellWidth"] as const)
    if (f[key] !== undefined) {
      const m = measure(f[key], key);
      if (typeof m === "string") return m;
      change[key] = m;
    }
  if (f.alignment !== undefined) {
    if (!["left", "center", "right"].includes(f.alignment))
      return ONE_OF("alignment", ["left", "center", "right"]);
    change.justification = f.alignment;
  }
  if (f.indent !== undefined) {
    if (typeof f.indent !== "number" || !points(Math.abs(f.indent)))
      return "indent is in points (negative: into the margin).";
    change.indent = twips(f.indent);
  }
  if (f.cellSpacing !== undefined) {
    if (f.cellSpacing !== null && !points(f.cellSpacing))
      return "cellSpacing is in points, or null.";
    change.cellSpacing = f.cellSpacing === null ? null : twips(f.cellSpacing);
  }
  if (f.margins !== undefined) {
    const m = margins(f.margins, "margins");
    if (typeof m === "string") return m;
    const now = tablePropertiesAt(context.editor.state)?.tableMargins;
    change.tableMargins = { top: 0, left: 0, bottom: 0, right: 0, ...now, ...m };
  }
  if (f.cellMargins !== undefined) {
    const m = f.cellMargins === null ? null : margins(f.cellMargins, "cellMargins");
    if (typeof m === "string") return m;
    change.cellMargins = m;
  }
  if (f.rowHeight !== undefined) {
    const h = f.rowHeight;
    const exactly = h !== null && typeof h === "object" ? h.exactly : undefined;
    if (h !== null && !points(exactly ?? h, 1))
      return "rowHeight is in points (at least that high), { exactly } (exactly), or null.";
    change.rowHeight =
      h === null
        ? null
        : {
            value: twips((exactly ?? h) as number),
            rule: exactly === undefined ? "atLeast" : "exact",
          };
  }
  if (f.verticalAlign !== undefined) {
    if (!["top", "center", "bottom"].includes(f.verticalAlign))
      return ONE_OF("verticalAlign", ["top", "center", "bottom"]);
    change.verticalAlign = f.verticalAlign;
  }
  for (const key of ["autoResize", "allowBreak", "wrapText"] as const)
    if (f[key] !== undefined) {
      if (typeof f[key] !== "boolean") return `${key} is true or false.`;
      change[key] = f[key];
    }
  if (f.textDirection !== undefined && !Object.hasOwn(DIRECTIONS, f.textDirection))
    return ONE_OF("textDirection", Object.keys(DIRECTIONS));
  return { change, look };
}

/**
 * @internal Sets Table Properties: the table's, and its rows' and cells' (those `where` names;
 * default: every one), tracked as Word tracks them (`w:tblPrChange`, `w:trPrChange`,
 * `w:tcPrChange`). The same `rowHeight` on rows is Word's Distribute Rows.
 */
export function setTableProperties(
  context: Context,
  handle: string,
  format: TableFormat,
  where: ShadeOptions = {},
): Result<Changed> {
  const { editor } = context;
  const table = tableOf(context, handle);
  if ("ok" in table) return table;
  const selected = selectCells(context, table, where);
  if (selected) return selected;
  const changes = propertiesChange(context, format);
  if (typeof changes === "string") return refuse("invalid", changes);
  const { change, look } = changes;
  const before = editor.state.doc;
  // One undo step: each command after the first change joins it.
  const commands = [
    Object.keys(change).length ? setTablePropertiesCommand(change) : null,
    Object.keys(look).length ? setTableStyleOptionsCommand(look) : null,
    format.textDirection ? setTextDirection(DIRECTIONS[format.textDirection]) : null,
  ];
  for (const command of commands)
    if (command && !editor.run(editor.state.doc === before ? command : joined(command)))
      return refuse(
        "refused",
        `The properties of table ${table.handle} could not be set (a locked content control?).`,
      );
  return { ok: true, ...answer(context, table.handle) };
}

// ---- What Word cannot track (ADR-0024) ---------------------------------------------------------

/** What a refused change of columns or cells can be done as instead, tracked. */
const TRACKED_INSTEAD =
  "Or, tracked: insert a new table with the cells you want next to this one, delete this one (delete_rows, every row), and say why in a comment.";

/** A step of an untracked edit: puts the selection where its command acts, and gives it. */
type Step = () => Command | Refusal;

/** How many grid columns the table's rows reach. */
const columnsOf = (table: Table) =>
  Math.max(
    0,
    ...table.rows.map((r) => r.cells.reduce((n, c) => Math.max(n, c.column + c.span - 1), 0)),
  );

/** The cell of grid column `column` that spans no other (its edges are the column's), or null. */
function columnCell(table: Table, column: unknown): Placed | null {
  for (const row of table.rows)
    for (const cell of row.cells)
      if (cell.column === column && cell.span === 1 && cell.node.attrs.vMerge !== "continue")
        return cell;
  return null;
}

const noColumn = (table: Table, column: unknown) =>
  refuse(
    "invalid",
    `Table ${table.handle} has no column ${String(column)} of its own (none, or merged cells span it in every row). Nothing was changed.`,
  );

/**
 * Why cells over the table's rows `from` to `to` (indexes among all its rows, those deleted as
 * tracked changes too) cannot be merged or split, going on down through the vertical merges in
 * grid columns `left` to `right`: a row inserted or deleted as a tracked change among them,
 * whose rejection or acceptance would take the merged cell's text with it. Null when none is.
 */
function rowChangesIn(
  table: Table,
  from: number,
  to: number,
  left: number,
  right: number,
): Refusal | null {
  const all = rowsOf(table.pos, table.node, true);
  let last = to;
  const goesOn = (row: Row | undefined) =>
    row?.cells.some(
      (c) => c.node.attrs.vMerge === "continue" && c.column <= right && c.column + c.span > left,
    );
  while (goesOn(all[last + 1])) last++;
  const changed = all.slice(from, last + 1).some((row) => {
    const r = row.node.attrs.revision as { insertion?: unknown; deletion?: unknown } | null;
    return !!(r?.insertion || r?.deletion);
  });
  return changed
    ? refuse(
        "refused",
        `Those cells of table ${table.handle} run over rows inserted or deleted as tracked changes (a deleted row read leaves out among them): accept or reject the row changes first, or choose other cells. Nothing was changed.`,
      )
    : null;
}

/** `command` with the caret in grid column `column`'s own cell of the table as it is then. */
const inColumn =
  (context: Context, handle: string, column: unknown, command: Command): Step =>
  () => {
    const table = tableOf(context, handle);
    if ("ok" in table) return table;
    const cell = columnCell(table, column);
    if (!cell) return noColumn(table, column);
    caretIn(context, cell);
    return command;
  };

/** `command` with the caret in `cell`. */
const inCell =
  (context: Context, cell: Placed | undefined, command: Command): Step =>
  () => {
    if (cell) caretIn(context, cell);
    return command;
  };

/** The table at `table.pos`, rebuilt by a command, keeps `table.handle` (its cells get new ones). */
function keepHandle(context: Context, table: Table) {
  const node = context.editor.state.doc.nodeAt(table.pos);
  if (node?.type.name !== "table") return;
  const ends = new Map(context.handles.snapshot());
  ends.set(table.handle, table.pos + node.nodeSize);
  context.handles.restore(ends);
}

/**
 * A change Word cannot track (ADR-0024) of the table `handle` names: refused unless the session
 * makes such changes (saying `instead`, what can be done tracked); else the steps `prepare`
 * gives run untracked one after another, one undo step, and the answer lists the change as
 * `what`; `failure` says why a step that does not apply did not. The table keeps its handle.
 * The caller runs it whole.
 */
function untrackedEdit(
  context: Context,
  handle: string,
  what: (table: string) => string,
  prepare: (table: Table) => readonly Step[] | Refusal,
  failure: string | (() => string),
  instead = TRACKED_INSTEAD,
): Result<Changed> {
  const table = tableOf(context, handle);
  if ("ok" in table) return table;
  const label = what(table.handle);
  if (!context.untracked) {
    const refusal = untrackedRefusal([label]);
    return { ...refusal, message: `${refusal.message} ${instead}` };
  }
  const steps = prepare(table);
  if (!Array.isArray(steps)) return steps as Refusal;
  const before = context.editor.state.doc;
  for (const step of steps) {
    const command = step();
    if (typeof command !== "function") return command;
    const changed = context.editor.state.doc !== before;
    if (!runUntracked(context, changed ? joined(command) : command))
      return refuse(
        "refused",
        `${typeof failure === "string" ? failure : failure()} Nothing was changed.`,
      );
    keepHandle(context, table);
  }
  return { ok: true, ...withUntracked(answer(context, table.handle), [label]) };
}

/** @internal Inserts `count` empty columns after (or before) grid column `column`. */
export function insertColumns(
  context: Context,
  handle: string,
  column: number,
  count = 1,
  where: "after" | "before" = "after",
): Result<Changed> {
  return untrackedEdit(
    context,
    handle,
    (t) => `the columns inserted in table ${t}`,
    (table) => {
      const room = MAX_COLUMNS - columnsOf(table);
      if (!Number.isInteger(count) || count < 1 || count > room)
        return refuse(
          "invalid",
          room > 0
            ? `count is 1 to ${room}: a table has at most ${MAX_COLUMNS} columns, and table ${table.handle} has ${columnsOf(table)}.`
            : `Table ${table.handle} has ${MAX_COLUMNS} columns, Word's most: no more can be inserted.`,
        );
      if (!columnCell(table, column)) return noColumn(table, column);
      const step = inColumn(
        context,
        table.handle,
        column,
        insertColumn(where === "before" ? -1 : 1),
      );
      return Array.from({ length: count }, () => step);
    },
    "The columns could not be inserted (a locked content control?).",
  );
}

/**
 * @internal Deletes `count` grid columns from `column` (not every one: `deleteRows` deletes a
 * table, tracked).
 */
export function deleteColumns(
  context: Context,
  handle: string,
  column: number,
  count = 1,
): Result<Changed> {
  return untrackedEdit(
    context,
    handle,
    (t) => `the columns deleted from table ${t}`,
    (table) => {
      const columns = columnsOf(table);
      if (!Number.isInteger(count) || count < 1 || count > columns)
        return refuse(
          "invalid",
          `count is how many columns, 1 to ${columns}: table ${table.handle} has ${columns}.`,
        );
      // From the last: the columns before keep their numbers.
      const wanted = Array.from({ length: count }, (_, i) => column + count - 1 - i);
      const missing = wanted.find((c) => !columnCell(table, c));
      if (missing !== undefined) return noColumn(table, missing);
      const all = new Set(table.rows.flatMap((r) => r.cells.map((c) => c.column)));
      if ([...all].every((c) => wanted.includes(c)))
        return refuse(
          "invalid",
          "That is every column: delete the table with delete_rows, every row (tracked).",
        );
      return wanted.map((c) => inColumn(context, table.handle, c, deleteColumnsCommand));
    },
    "The columns could not be deleted (a locked content control?).",
  );
}

/** A cell's place in a table, as `read` prints it. */
export interface CellPlace {
  row: number;
  column: number;
}

/** The row of `table` (as read numbers them) that holds `cell`. */
const rowOf = (table: Table, cell: Placed) => table.rows.find((r) => r.cells.includes(cell)) as Row;

/** @internal Merges the cells from `cells[0]` to `cells[1]` (its first and last), untracked. */
export function mergeCells(
  context: Context,
  handle: string,
  cells: readonly CellPlace[],
): Result<Changed> {
  const [first, last] = Array.isArray(cells) ? cells : [];
  const where =
    first && last ? `r${first.row} c${first.column} to r${last.row} c${last.column}` : "";
  return untrackedEdit(
    context,
    handle,
    (t) => `the cells merged in table ${t}`,
    (table) => {
      if (!first || !last || cells.length !== 2)
        return refuse(
          "invalid",
          "Merge from the first cell to the last: [{ row: 1, column: 1 }, { row: 2, column: 3 }].",
        );
      const anchor = cellAt(table, first.row, first.column);
      if ("ok" in anchor) return anchor;
      const head = cellAt(table, last.row, last.column);
      if ("ok" in head) return head;
      if (anchor === head)
        return refuse(
          "invalid",
          `${where} is one cell: name the first and the last cell of two or more to merge.`,
        );
      const [top, bottom] = [rowOf(table, anchor).index, rowOf(table, head).index].sort(
        (a, b) => a - b,
      ) as [number, number];
      const left = Math.min(anchor.column, head.column);
      const right = Math.max(anchor.column + anchor.span, head.column + head.span) - 1;
      const changes = rowChangesIn(table, top, bottom, left, right);
      if (changes) return changes;
      const { editor } = context;
      return [
        () => {
          editor.dispatch(
            editor.state.tr.setSelection(
              CellSelection.create(editor.state.doc, anchor.pos, head.pos),
            ),
          );
          return mergeCellsCommand;
        },
      ];
    },
    `The cells from ${where} do not make a rectangle cells fill whole: a merged cell crosses its edge, or a row ends inside it. Take the whole merged cell in, or merge other cells.`,
  );
}

/**
 * @internal Splits a merged cell back into its grid's cells, the text staying in the first; or,
 * with `into`, any cell into so many rows and columns, its paragraphs shared out over them.
 */
export function splitCell(
  context: Context,
  handle: string,
  row: number,
  column: number,
  into?: { rows: number; columns: number },
): Result<Changed> {
  return untrackedEdit(
    context,
    handle,
    (t) => `the cell split in table ${t}`,
    (table) => {
      const cell = cellAt(table, row, column);
      if ("ok" in cell) return cell;
      const whole = (n: unknown) => Number.isInteger(n) && (n as number) >= 1;
      if (into && !(whole(into.rows) && whole(into.columns) && into.rows * into.columns > 1))
        return refuse("invalid", "into is how many: { rows: 1, columns: 2 }, two cells or more.");
      if (
        !into &&
        ((cell.node.attrs.gridSpan as number | null) ?? 1) === 1 &&
        !cell.node.attrs.vMerge
      )
        return refuse(
          "invalid",
          `The cell at row ${row}, column ${column} is not merged: say into how many rows and columns to split it.`,
        );
      const at = rowOf(table, cell).index;
      const changes = rowChangesIn(table, at, at, cell.column, cell.column + cell.span - 1);
      if (changes) return changes;
      return [inCell(context, cell, into ? splitCellsCommand(into) : splitCellCommand)];
    },
    `The cell could not be split${into ? " so: a cell merged down rows splits into rows that divide them, a table has 63 columns at most, and none is split with changes in its rows, or" : ""} (a locked content control?).`,
  );
}

/** @internal Sets grid column `column` to `width` points (the table widens or narrows). */
export function setColumnWidth(
  context: Context,
  handle: string,
  column: number,
  width: number,
): Result<Changed> {
  return untrackedEdit(
    context,
    handle,
    (t) => `the column widths of table ${t}`,
    (table) => {
      if (!points(width, 7.2)) return refuse("invalid", `width is in points, 7.2 to ${MOST}.`);
      if (!columnCell(table, column)) return noColumn(table, column);
      return [
        inColumn(
          context,
          table.handle,
          column,
          setTablePropertiesCommand({ columnWidth: twips(width) }),
        ),
      ];
    },
    "The table keeps no column widths of its own (Word sizes it): autofit fixed gives it them.",
    "Or, tracked: properties cellWidth on the column's cells.",
  );
}

/**
 * @internal Word's AutoFit: `contents` (the table and its cells take no width: the columns
 * follow their text when Word or Foli's view lays it out; a session measures no text, so until
 * then they keep their widths), `window` (the text's width) or `fixed` (the widths they have);
 * and Distribute Columns, `distribute` (the columns as wide as each other).
 */
export function autoFitTable(
  context: Context,
  handle: string,
  mode: "contents" | "window" | "fixed" | "distribute",
): Result<Changed> {
  const modes = ["contents", "window", "fixed", "distribute"];
  return untrackedEdit(
    context,
    handle,
    (t) => `the ${mode === "distribute" ? "column widths" : "AutoFit"} of table ${t}`,
    (table) =>
      modes.includes(mode)
        ? [
            inCell(
              context,
              table.rows[0]?.cells[0],
              mode === "distribute" ? distributeColumnsCommand : autoFitTableCommand(mode),
            ),
          ]
        : refuse("invalid", ONE_OF("mode", modes)),
    mode === "distribute"
      ? "The columns are as wide as each other already, or there is one, or the table keeps no widths of its own."
      : "The table keeps no column widths of its own to fit (Word sizes it).",
    "Or, tracked: properties width and cellWidth.",
  );
}

// ---- The rest of Table Layout (Phase 53) -----------------------------------------------------------

/** What to sort by: a column (or a paragraph's part between tabs) from 1. */
export interface SortBy {
  column: number;
  /** As its texts look when left out. */
  type?: SortType;
  descending?: boolean;
}
export interface SortTableOptions {
  /** The first row (or paragraph) stays: as it looks when left out. */
  header?: boolean;
  /** Of paragraphs, not a table: the last one's handle. */
  to?: string;
}

const SORT_REFUSED: Record<string, string> = {
  merged: "It has cells merged down its rows, which Word does not sort either.",
  range: "A field or a range runs over what would be sorted.",
  control: "A content control holds some of what would be sorted.",
  section: "A section ends in what would be sorted.",
  table: "There is a table among the paragraphs: sort it by its own handle.",
  size: "It is too long for one change of a shared document: sort a part of it at a time.",
  nothing: "There are not two rows or paragraphs to sort.",
};

/** The selection from block `first` to block `last`'s end, two paragraphs of one story. */
function selectBlocks(context: Context, first: string, last: string): Refusal | null {
  const [a, b] = [resolve(context, first), resolve(context, last)];
  if ("ok" in a) return a;
  if ("ok" in b) return b;
  if (!a.node.isTextblock || !b.node.isTextblock || a.pos > b.pos)
    return refuse(
      "invalid",
      `${first} to ${last} are not paragraphs, the first one's handle first.`,
    );
  const { editor } = context;
  const { tr } = editor.state;
  editor.dispatch(
    tr.setSelection(TextSelection.create(tr.doc, a.pos + 1, b.pos + b.node.nodeSize - 1)),
  );
  return null;
}

/** The handles of the blocks the selection reaches into, each table's own line among them. */
function selectedHandles(context: Context): string[] {
  const { doc, selection } = context.editor.state;
  const out: string[] = [];
  doc.nodesBetween(selection.from, selection.to, (node, pos) => {
    if (node.isTextblock || node.type.name === "table") out.push(context.handles.at(pos, node));
    return !node.isTextblock;
  });
  return out;
}

/**
 * A change Word cannot track of the paragraphs `first` to `last`: `command` runs with tracking
 * off, or `why` says, as the document is then, why it cannot.
 */
function untrackedBlocks(
  context: Context,
  first: string,
  last: string,
  what: string,
  why: (state: EditorState) => string | null,
  command: Command,
  instead: string,
): Result<Changed> {
  if (!context.untracked) {
    const refusal = untrackedRefusal([what]);
    return { ...refusal, message: `${refusal.message} ${instead}` };
  }
  const refusal = selectBlocks(context, first, last);
  if (refusal) return refusal;
  let reason: string | null = null;
  const done = runUntracked(context, (state, dispatch) => {
    reason = why(state);
    return reason === null && command(state, dispatch);
  });
  if (!done)
    return refuse(
      "refused",
      `${reason ?? "A locked content control is in the way."} Nothing was changed.`,
    );
  return { ok: true, ...withUntracked(changed(context, selectedHandles(context)), [what]) };
}

/**
 * @internal Word's Sort: a table's rows, or the paragraphs `handle` to `to` (a list's items with
 * those under them), by one to three columns, in the order of the text's language.
 */
export function sortTable(
  context: Context,
  handle: string,
  by: readonly SortBy[],
  { header, to }: SortTableOptions = {},
): Result<Changed> {
  if (
    !Array.isArray(by) ||
    by.length < 1 ||
    by.length > 3 ||
    !by.every(
      (k) =>
        Number.isInteger(k?.column) &&
        k.column >= 1 &&
        (k.type === undefined || ["text", "number", "date"].includes(k.type)),
    )
  )
    return refuse(
      "invalid",
      'Sort by one to three columns: [{ "column": 2, "type": "number", "descending": true }]; type is text, number or date.',
    );
  let reason: string | null = null;
  const why = (state: EditorState) => {
    const target = sortTarget(state);
    if ("refused" in target) return SORT_REFUSED[target.refused] ?? "It cannot be sorted.";
    const missing = by.find(
      (k) => k.column > target.fields.length && k.column > target.types.length,
    );
    return missing ? `There is no column ${missing.column} to sort by.` : null;
  };
  const command: Command = (state, dispatch) => {
    reason = why(state);
    const target = sortTarget(state);
    if (reason !== null || "refused" in target) return false;
    const keys = by.map(
      ({ column, type, descending }): SortKey => ({
        field: column - 1,
        type: type ?? target.types[column - 1] ?? "text",
        ...(descending ? { descending } : {}),
      }),
    );
    return sortCommand({ keys, header: header ?? target.header })(state, dispatch);
  };
  if (to !== undefined)
    return untrackedBlocks(
      context,
      handle,
      to,
      `the paragraphs ${handle} to ${to} sorted`,
      why,
      command,
      "Or, tracked: move the paragraphs one by one.",
    );
  return untrackedEdit(
    context,
    handle,
    (t) => `the rows of table ${t} sorted`,
    (table) => [inCell(context, table.rows[0]?.cells[0], command)],
    () => reason ?? "It is sorted so already.",
  );
}

const CONVERT_REFUSED: Record<ConvertRefused, string> = {
  tracking: "Changes are being tracked.",
  changes: "It holds tracked changes: they are accepted or rejected first.",
  range: "A field reaches out of it.",
  control: "A content control holds some of it.",
  section: "A section ends in it.",
  break: "A page or column break is in it.",
  table: "There is a table among the paragraphs.",
  columns: "That makes more than 63 columns.",
  size: "It is too long for one change of a shared document: convert a part of it at a time.",
  nothing: "There is nothing to convert.",
};
const separatorOf = (separator: unknown) =>
  separator === undefined || (typeof separator === "string" && [...separator].length === 1)
    ? null
    : refuse(
        "invalid",
        'separator is one character: "\\t" (a tab), ";", ",", or "\\n" for a paragraph each cell.',
      );

/** @internal Word's Convert Text to Table: the paragraphs `first` to `last`, a row each. */
export function textToTable(
  context: Context,
  first: string,
  last: string,
  separator?: string,
): Result<Changed> {
  const wrong = separatorOf(separator);
  if (wrong) return wrong;
  const options = separator === undefined ? {} : { separator };
  return untrackedBlocks(
    context,
    first,
    last,
    `the paragraphs ${first} to ${last} made a table`,
    (state) => {
      const plan = textToTablePlan(state, options);
      return "refused" in plan ? CONVERT_REFUSED[plan.refused] : null;
    },
    textToTableCommand(options),
    "Or, tracked: insert_table with the cells you want, and delete the paragraphs.",
  );
}

/** @internal Word's Convert Table to Text: a row's cells one after another, `separator` between. */
export function tableToText(context: Context, handle: string, separator = "\t"): Result<Changed> {
  const wrong = separatorOf(separator);
  if (wrong) return wrong;
  const table = tableOf(context, handle);
  if ("ok" in table) return table;
  const what = `table ${table.handle} made text`;
  if (!context.untracked) return untrackedRefusal([what]);
  const cell = table.rows[0]?.cells[0];
  if (cell) caretIn(context, cell);
  let reason: ConvertRefused | null = null;
  const done = runUntracked(context, (state, dispatch) => {
    reason = tableToTextRefused(state);
    return reason === null && tableToTextCommand({ separator })(state, dispatch);
  });
  if (!done)
    return refuse(
      "refused",
      `${reason ? CONVERT_REFUSED[reason] : "A locked content control is in the way."} Nothing was changed.`,
    );
  return { ok: true, ...withUntracked(changed(context, selectedHandles(context)), [what]) };
}

/** @internal Word's Split Table: the rows from `row` on become a table of their own. */
export function splitTable(context: Context, handle: string, row: number): Result<Changed> {
  const done = untrackedEdit(
    context,
    handle,
    (t) => `table ${t} split in two`,
    (table) => {
      const at = rowAt(table, row);
      if ("ok" in at) return at;
      if (row === 1) return refuse("invalid", "row is the second table's first: 2 or more.");
      return [inCell(context, at.cells[0], splitTableCommand)];
    },
    "The table could not be split there (a locked content control?).",
  );
  if (!done.ok) return done;
  // The caret is between the two.
  const { $from } = context.editor.state.selection;
  const next = $from.after($from.depth);
  const below = context.editor.state.doc.nodeAt(next);
  if (below?.type.name !== "table") return done;
  const second = answer(context, context.handles.at(next, below));
  const [note = "", ...lines] = done.text.split("\n").reverse();
  return {
    ...done,
    blocks: [...done.blocks, ...second.blocks],
    text: [...lines.reverse(), second.text, note].join("\n"),
  };
}

/** @internal Word's Insert Cells or Delete Cells: one cell, the others of its row or column shifted. */
export function shiftCells(
  context: Context,
  handle: string,
  row: number,
  column: number,
  change: "insert" | "delete",
  shift: "row" | "column" = "row",
): Result<Changed> {
  return untrackedEdit(
    context,
    handle,
    (t) => `the cell ${change === "insert" ? "inserted in" : "deleted from"} table ${t}`,
    (table) => {
      if (shift !== "row" && shift !== "column")
        return refuse("invalid", ONE_OF("shift", ["row", "column"]));
      const cell = cellAt(table, row, column);
      if ("ok" in cell) return cell;
      const at = rowOf(table, cell).index;
      const last = shift === "row" ? at : table.node.childCount - 1;
      const changes = rowChangesIn(table, at, last, cell.column, columnsOf(table));
      if (changes) return changes;
      return [
        inCell(
          context,
          cell,
          change === "insert"
            ? insertCellsCommand(shift === "row" ? "right" : "down")
            : deleteCellsCommand(shift === "row" ? "left" : "up"),
        ),
      ];
    },
    "The cells could not be shifted: a merged cell is in the way, or the row would pass Word's 63 columns (or a locked content control).",
  );
}

const FORMULA_PROBLEMS: Record<FormulaProblem, string> = {
  syntax: "That is no formula Word follows: =SUM(ABOVE), =B2*C2, =ROUND(AVERAGE(B2:B5),2).",
  "zero-divide": "The formula divides by zero.",
  "no-cell": "The formula names a cell the table does not have.",
  "no-table": "The formula names a table or a bookmark that is not there.",
  circular: "The formula reads its own cell, or one that reads it.",
  size: "The formula is too long, or reads too many cells.",
};

/**
 * @internal Word's Formula in a cell, in place of its text: `formula` from its `=`, its result
 * written as the `format` picture says (`#,##0.00`). Tracked.
 */
export function setFormula(
  context: Context,
  handle: string,
  row: number,
  column: number,
  formula: string,
  format = "",
): Result<Changed> {
  if (typeof formula !== "string" || typeof format !== "string")
    return refuse("invalid", FORMULA_PROBLEMS.syntax);
  // Where the formula reads from: before the cell's text is taken out.
  const emptied = setCells(context, handle, [{ row, column, text: "" }]);
  if (!emptied.ok) return emptied;
  const table = tableOf(context, handle);
  if ("ok" in table) return table;
  const cell = cellAt(table, row, column);
  if ("ok" in cell) return cell;
  caretIn(context, cell);
  const { editor } = context;
  const result = formulaResult(editor.state, formula, format);
  if ("error" in result)
    return refuse("invalid", `${FORMULA_PROBLEMS[result.error]} Nothing was changed.`);
  if (!editor.run(joined(insertFormula(formula, format))))
    return refuse(
      "refused",
      "The formula could not be inserted (a locked content control?). Nothing was changed.",
    );
  const now = tableOf(context, table.handle);
  const at = "ok" in now ? now : cellAt(now, row, column);
  const handles = "ok" in at ? undefined : paragraphsIn(context, at.pos, at.node);
  return { ok: true, ...answer(context, table.handle, handles) };
}
