/** Cells found again after a change: for what was chosen of one while others edit its table. */
import type { EditorState, Transaction } from "@folijs/core";
import { cellDepth } from "@folijs/core/internal";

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
 * Where column `column` of `state`'s table is after `transactions` (its cells as each row counts
 * them, as Sort does); null when none of its cells is left. @internal
 */
export function columnAfter(
  state: EditorState,
  column: number,
  transactions: readonly Transaction[],
): number | null {
  const { $from } = state.selection;
  const depth = cellDepth($from) - 2;
  const doc = transactions.at(-1)?.doc;
  if (depth < 0 || !doc) return column;
  let row = $from.start(depth);
  for (const { content, nodeSize } of $from.node(depth).content.content) {
    let cell = row + 1;
    for (const node of content.content.slice(0, column)) cell += node.nodeSize;
    const after = column < content.childCount ? cellAfter(cell, transactions) : null;
    if (after !== null) return doc.resolve(after).index();
    row += nodeSize;
  }
  return null;
}
