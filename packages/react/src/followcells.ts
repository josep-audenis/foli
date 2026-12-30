/** Cells found again after a change: for what was chosen of one while others edit its table. */
import type { EditorState, Transaction } from "@folijs/core";
import { cellDepth, sortedCells } from "@folijs/core/internal";

/** Where the start of the cell at `pos` is after `transactions`; null when that cell went. @internal */
export function cellAfter(pos: number, transactions: readonly Transaction[]): number | null {
  let at = pos + 1;
  for (const { mapping } of transactions) {
    const { pos: next, deleted } = mapping.mapResult(at, 1);
    if (deleted) return null;
    at = next;
  }
  const doc = transactions.at(-1)?.doc;
  return !doc || doc.resolve(at).parent.type.name === "tableCell" ? at - 1 : null;
}

/** The position of the cell the selection starts in, if any. @internal */
export function cellOf({ selection: { $from } }: EditorState): number | null {
  const depth = cellDepth($from);
  return depth < 0 ? null : $from.before(depth);
}

/**
 * Where column `column` of the rows Sort would order in `state` is after `transactions` (its cells
 * as each row counts them, as Sort does): where most of them have it, for a row can change alone.
 * Null when none of its cells is left; `column` when it sorts paragraphs. @internal
 */
export function columnAfter(
  state: EditorState,
  column: number,
  header: boolean,
  transactions: readonly Transaction[],
): number | null {
  const cells = sortedCells(state, column, header);
  const doc = transactions.at(-1)?.doc;
  if (!cells?.length || !doc) return column;
  const rows = new Map<number, number>();
  for (const cell of cells) {
    const after = cellAfter(cell, transactions);
    if (after === null) continue;
    const at = doc.resolve(after).index();
    rows.set(at, (rows.get(at) ?? 0) + 1);
  }
  let most: number | null = null;
  for (const [at, count] of rows) if (count > (rows.get(most ?? -1) ?? 0)) most = at;
  return most;
}
