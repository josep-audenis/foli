/**
 * What a step that rearranges a range only moved, found by comparing what was there with what is
 * there now (ADR-0029). The step travels as an ordinary replace, so whoever receives it has nothing
 * else to go by. Every paragraph of the one is paired with one of the other, by the way a change
 * of a table can have gone: text made a table and back is read again cell by cell; else rows in
 * another order, cells moved along their row, or along their column, whichever explains the most.
 * The work is counted, not timed, so it ends at the same point for everybody.
 */
import type { Fragment, Node } from "../model/index.js";
import type { Move } from "./stepmap.js";

/** Content moved: `from` in what was there, `to` in what is there now, from the range's start. @internal */
export interface Piece extends Move {
  /** Part of a paragraph's text: what is typed at its edges is typed in it. */
  readonly inline: boolean;
}

/** How many comparisons at most: past them the step is an ordinary replace. */
const MAX_WORK = 4_000_000;

/** A block of a side: its paragraphs (or blocks without content) are `first..last` of the side's. */
interface Block {
  readonly node: Node;
  readonly pos: number;
  readonly up: Block | null;
  readonly inner: Block[];
  readonly first: number;
  last: number;
}

/** A cell: its paragraphs, and where on the page its left edge is (twips, or columns). */
interface Cell {
  readonly block: Block;
  readonly column: number;
  readonly left: number;
  readonly id: number;
}

/** A table's row, or a block that is in no table: one cell. */
interface Line {
  readonly cells: readonly Cell[];
  readonly table: Node | null;
  readonly id: number;
}

/** One side of the comparison. */
interface Side {
  readonly blocks: Block[];
  readonly leaves: Block[];
  /** What each paragraph holds, as a number: two alike have the same. */
  readonly ids: number[];
  /** The left edge of the cell each one is in. */
  readonly lefts: number[];
  readonly lines: Line[];
}

class TooMuch extends Error {}

class Matcher {
  private readonly names = new Map<string, number>();
  private work = 0;
  /** Which paragraph each one became, and which each one was; -1: none. */
  private became = new Int32Array();
  private came = new Int32Array();
  /** Only blocks that are the very same go together (`same`). */
  private strict = false;

  private pair(old: Side, next: Side, w: number, n: number): void {
    if (this.became[w] !== -1 || this.came[n] !== -1) return;
    if (this.strict && (old.leaves[w] as Block).node !== (next.leaves[n] as Block).node) return;
    this.became[w] = n;
    this.came[n] = w;
  }

  /** Counts work; throws once there was too much. */
  private spend(count: number): void {
    this.work += count;
    if (this.work > MAX_WORK) throw new TooMuch();
  }

  private id(name: string): number {
    const known = this.names.get(name);
    if (known !== undefined) return known;
    this.names.set(name, this.names.size);
    return this.names.size - 1;
  }

  private side(content: Fragment): Side {
    const side: Side = { blocks: [], leaves: [], ids: [], lefts: [], lines: [] };
    const visit = (node: Node, pos: number, up: Block | null, covered: boolean): Block => {
      this.spend(1);
      const first = side.leaves.length;
      const block: Block = { node, pos, up, inner: [], first, last: first };
      if (node.isTextblock || node.isLeaf) {
        side.leaves.push(block);
        // A cell a merge covers holds nothing one sees: never taken for an empty one.
        const kind = `${covered ? "^" : ""}${node.type.name} ${JSON.stringify(node.attrs)}`;
        side.ids.push(this.id(`${kind} ${characters(node)}`));
        side.lefts.push(0);
      } else
        node.forEach((child, offset) => {
          const under = covered || child.attrs.vMerge === "continue";
          block.inner.push(visit(child, pos + 1 + offset, block, under));
        });
      block.last = side.leaves.length - 1;
      return block;
    };
    const cellOf = (block: Block, column: number, left: number): Cell => {
      for (let i = block.first; i <= block.last; i++) side.lefts[i] = left;
      return {
        block,
        column,
        left,
        id: this.id(`cell ${side.ids.slice(block.first, block.last + 1)}`),
      };
    };
    content.forEach((node, offset) => {
      const block = visit(node, offset, null, false);
      side.blocks.push(block);
      if (node.type.name !== "table") {
        const cell = cellOf(block, 0, -1);
        side.lines.push({ cells: [cell], table: null, id: this.id(`block ${cell.id}`) });
        return;
      }
      const grid = Array.isArray(node.attrs.grid) ? (node.attrs.grid as number[]) : [];
      const edges = [0];
      for (const width of grid) edges.push((edges[edges.length - 1] as number) + width);
      for (const row of block.inner) {
        let column = (row.node.attrs.gridBefore as number | null) ?? 0;
        const cells = row.inner.map((cell) => {
          const at = column;
          column += (cell.node.attrs.gridSpan as number | null) ?? 1;
          return cellOf(cell, at, edges[at] ?? at);
        });
        side.lines.push({ cells, table: node, id: this.id(`row ${cells.map((c) => c.id)}`) });
      }
    });
    return side;
  }

  pieces(was: Fragment, now: Fragment): Piece[] {
    const [old, next] = [this.side(was), this.side(now)];
    const read =
      converted(old, next) ??
      converted(next, old)?.map((piece) => ({ ...piece, from: piece.to, to: piece.from }));
    if (read) return joined(read);
    this.became = new Int32Array(old.leaves.length).fill(-1);
    this.came = new Int32Array(next.leaves.length).fill(-1);
    if (!this.same(old, next)) this.read(old, next);
    return joined(this.whole(old, next));
  }

  /**
   * The very same blocks on both sides, as the command that moved them has them: no need to compare.
   * False when there are none, as in a step someone else sent.
   */
  private same(old: Side, next: Side): boolean {
    const places = new Map<Node, number[]>();
    next.leaves.forEach(({ node }, n) => {
      const list = places.get(node);
      if (list) list.push(n);
      else places.set(node, [n]);
    });
    let some = false;
    let twice = false;
    const seen = new Set<Node>();
    for (const { node } of old.leaves) {
      const list = places.get(node);
      if (!list) continue;
      some = true;
      twice ||= seen.has(node) || list.length > 1;
      seen.add(node);
    }
    if (!some) return false;
    // One block that is in several places (cells made alike at once): told apart as others' are.
    if (twice) {
      this.strict = true;
      this.read(old, next);
      this.strict = false;
    }
    old.leaves.forEach(({ node }, w) => {
      for (const n of places.get(node) ?? []) this.pair(old, next, w, n);
    });
    return true;
  }

  // ---- Rows and cells --------------------------------------------------------------------------

  private read(old: Side, next: Side): void {
    const pair = (w: number, n: number) => this.pair(old, next, w, n);
    const cells = (w: Block, n: Block) => {
      for (let i = 0; w.first + i <= w.last && n.first + i <= n.last; i++)
        pair(w.first + i, n.first + i);
    };
    const lines = (w: number, n: number) =>
      (old.lines[w] as Line).cells.forEach((cell, i) => {
        cells(cell.block, ((next.lines[n] as Line).cells[i] as Cell).block);
      });
    const order = this.reordered(old.lines, next.lines);
    if (order) {
      order.forEach((n, w) => {
        lines(w, n);
      });
      return;
    }
    // Each reading as the pairs it makes; the one that makes the most, columns kept before rows.
    const along = this.alongRows(old, next);
    const count = (list: readonly (readonly [Cell, Cell])[]) =>
      list.reduce((sum, [w]) => sum + w.block.last - w.block.first + 1, 0);
    const kept = this.byColumns(old, next);
    const down = this.alongColumns(old, next);
    const best = Math.max(along.length, count(kept));
    if (count(down) > best) for (const [w, n] of down) cells(w.block, n.block);
    else if (kept.length && count(kept) === best)
      for (const [w, n] of kept) cells(w.block, n.block);
    else for (const [w, n] of along) pair(w, n);
    this.leftOver(old, next);
  }

  /** The lines of the one in another order, or the same: where each is; null when they are others. */
  private reordered(old: readonly Line[], next: readonly Line[]): Int32Array | null {
    if (old.length !== next.length) return null;
    const places = new Map<number, number[]>();
    for (let n = next.length - 1; n >= 0; n--) {
      const { id } = next[n] as Line;
      const list = places.get(id);
      if (list) list.push(n);
      else places.set(id, [n]);
    }
    const counts = new Map<number, number>();
    for (const { id } of old) counts.set(id, (counts.get(id) ?? 0) + 1);
    for (const [id, count] of counts) if (places.get(id)?.length !== count) return null;
    const to = new Int32Array(old.length).fill(-1);
    if (old.every(({ id }, i) => id === next[i]?.id)) return to.map((_, i) => i);
    const taken = new Uint8Array(next.length);
    const take = (w: number, n: number) => {
      to[w] = n;
      taken[n] = 1;
    };
    old.forEach(({ id }, w) => {
      const list = places.get(id) as number[];
      if (list.length === 1) take(w, list[0] as number);
    });
    // Lines alike go with the line before them, or after them; else in the order they had.
    const beside = (w: number, dir: -1 | 1) => {
      if (to[w] !== -1 || (to[w - dir] ?? -1) === -1) return;
      const n = (to[w - dir] as number) + dir;
      if (!taken[n] && next[n]?.id === (old[w] as Line).id) take(w, n);
    };
    for (let w = 1; w < old.length; w++) beside(w, 1);
    for (let w = old.length - 2; w >= 0; w--) beside(w, -1);
    old.forEach(({ id }, w) => {
      if (to[w] !== -1) return;
      const list = places.get(id) as number[];
      while (taken[list[list.length - 1] as number]) list.pop();
      take(w, list.pop() as number);
    });
    return to;
  }

  /** The paragraphs that stay in their row, in their order. */
  private alongRows(old: Side, next: Side): (readonly [number, number])[] {
    return this.rowsOf(old, next).flatMap(([w, n]) => {
      const [a, b] = [ends(old.lines[w] as Line), ends(next.lines[n] as Line)];
      return this.inOrder(
        old.ids.slice(a[0], a[1]),
        next.ids.slice(b[0], b[1]),
        old.lefts.slice(a[0], a[1]),
        next.lefts.slice(b[0], b[1]),
      ).map(([i, j]) => [a[0] + i, b[0] + j] as const);
    });
  }

  /** Which row is which, no row passing another. */
  private rowsOf(old: Side, next: Side): (readonly [number, number])[] {
    const [a, b] = [old.lines, next.lines];
    const out: [number, number][] = [];
    let start = 0;
    while (start < a.length && start < b.length && a[start]?.id === b[start]?.id)
      out.push([start, start++]);
    let [endA, endB] = [a.length, b.length];
    while (endA > start && endB > start && a[endA - 1]?.id === b[endB - 1]?.id)
      out.push([--endA, --endB]);
    const [m, n] = [endA - start, endB - start];
    if (m === n) {
      for (let i = 0; i < m; i++) out.push([start + i, start + i]);
      return out;
    }
    const alike = (i: number, j: number): number => {
      const [w, x] = [a[start + i] as Line, b[start + j] as Line];
      if (!w.table !== !x.table) return 0;
      const [s, t] = [ends(w), ends(x)];
      this.spend(s[1] - s[0] + t[1] - t[0]);
      const left = new Map<number, number>();
      for (const id of old.ids.slice(s[0], s[1])) left.set(id, (left.get(id) ?? 0) + 1);
      let same = 0;
      for (const id of next.ids.slice(t[0], t[1])) {
        const count = left.get(id) ?? 0;
        if (count) same++;
        if (count) left.set(id, count - 1);
      }
      return same;
    };
    for (const [i, j] of this.best(m, n, alike)) out.push([start + i, start + j]);
    return out;
  }

  /** The cells of a table whose columns came, went or were parted, each row's in the same way. */
  private byColumns(old: Side, next: Side): (readonly [Cell, Cell])[] {
    if (old.lines.length !== next.lines.length) return [];
    const [a, b] = [columnsOf(old), columnsOf(next)];
    if (!a || !b) return [];
    const lefts = (columns: Map<number, Map<number, Cell>>) =>
      [...columns.keys()].sort((x, y) => x - y);
    const [ka, kb] = [lefts(a), lefts(b)];
    const shared = (c: number, d: number) => {
      const [w, n] = [a.get(c) as Map<number, Cell>, b.get(d) as Map<number, Cell>];
      this.spend(w.size);
      return [...w].flatMap(([row, cell]) => {
        const other = n.get(row);
        return other?.id === cell.id ? [[cell, other] as const] : [];
      });
    };
    const side = (columns: Map<number, Map<number, Cell>>, column: number) =>
      [...(columns.get(column) as Map<number, Cell>).values()][0]?.left;
    return this.best(
      ka.length,
      kb.length,
      (i, j) => shared(ka[i] as number, kb[j] as number).length,
      (i, j) => side(a, ka[i] as number) === side(b, kb[j] as number),
    ).flatMap(([i, j]) => shared(ka[i] as number, kb[j] as number));
  }

  /** The cells that stay in their column, in their order: cells put in or taken out with a shift. */
  private alongColumns(old: Side, next: Side): (readonly [Cell, Cell])[] {
    const [a, b] = [columnsOf(old), columnsOf(next)];
    if (!a || !b) return [];
    const [grid, other] = [old.lines[0]?.table?.attrs.grid, next.lines[0]?.table?.attrs.grid];
    if (JSON.stringify(grid) !== JSON.stringify(other)) return [];
    return [...a].flatMap(([column, cells]) => {
      const [w, n] = [[...cells.values()], [...(b.get(column)?.values() ?? [])]];
      const ids = (list: readonly Cell[]) => list.map((c) => c.id);
      return this.inOrder(ids(w), ids(n)).map(([i, j]) => [w[i] as Cell, n[j] as Cell] as const);
    });
  }

  /** What no reading placed, with a text of its own: cells of several rows merged into one. */
  private leftOver(old: Side, next: Side): void {
    const places = new Map<number, number[]>();
    for (let n = next.leaves.length - 1; n >= 0; n--) {
      if (this.came[n] !== -1 || !(next.leaves[n] as Block).node.content.size) continue;
      const id = next.ids[n] as number;
      const list = places.get(id);
      if (list) list.push(n);
      else places.set(id, [n]);
    }
    old.ids.forEach((id, w) => {
      if (this.became[w] !== -1) return;
      const n = places.get(id)?.pop();
      if (n !== undefined) this.pair(old, next, w, n);
    });
  }

  /**
   * Of `m` things and `n`, those that go together, none passing another, so that `score` is the
   * highest in all; `near` decides between equals. Only as far apart as there are more of the one.
   */
  private best(
    m: number,
    n: number,
    score: (i: number, j: number) => number,
    near: (i: number, j: number) => boolean = () => false,
  ): (readonly [number, number])[] {
    const [low, high] = [Math.min(0, n - m), Math.max(0, n - m)];
    this.spend(m * n);
    const unit = Math.min(m, n) + 1;
    const wide = n + 1;
    const sums = new Float64Array((m + 1) * wide);
    const own = new Float64Array(m * wide);
    for (let i = m - 1; i >= 0; i--)
      for (let j = n - 1; j >= 0; j--) {
        const within = j - i >= low && j - i <= high;
        const value = within ? score(i, j) : 0;
        const both = value ? value * unit + (near(i, j) ? 1 : 0) : 0;
        own[i * wide + j] = both;
        sums[i * wide + j] = Math.max(
          both ? both + (sums[(i + 1) * wide + j + 1] as number) : 0,
          sums[(i + 1) * wide + j] as number,
          sums[i * wide + j + 1] as number,
        );
      }
    const out: [number, number][] = [];
    for (let i = 0, j = 0; i < m && j < n; ) {
      const both = own[i * wide + j] as number;
      const sum = sums[i * wide + j] as number;
      if (both && sum === both + (sums[(i + 1) * wide + j + 1] as number)) out.push([i++, j++]);
      else if (sum === sums[i * wide + j + 1]) j++;
      else i++;
    }
    return out;
  }

  /** The longest run of numbers both lists have in one order, those at the same edge preferred. */
  private inOrder(
    a: readonly number[],
    b: readonly number[],
    edgesA?: readonly number[],
    edgesB?: readonly number[],
  ): (readonly [number, number])[] {
    const near = (i: number, j: number) => edgesA?.[i] === edgesB?.[j];
    const out: [number, number][] = [];
    let start = 0;
    while (start < a.length && start < b.length && a[start] === b[start] && near(start, start))
      out.push([start, start++]);
    let [endA, endB] = [a.length, b.length];
    while (endA > start && endB > start && a[endA - 1] === b[endB - 1] && near(endA - 1, endB - 1))
      out.push([--endA, --endB]);
    const [m, n] = [endA - start, endB - start];
    this.spend(m * n);
    if (!m || !n) return out;
    const unit = Math.min(m, n) + 1;
    const wide = n + 1;
    const sums = new Float64Array((m + 1) * wide);
    const own = (i: number, j: number) =>
      a[start + i] === b[start + j] ? unit + (near(start + i, start + j) ? 1 : 0) : 0;
    for (let i = m - 1; i >= 0; i--)
      for (let j = n - 1; j >= 0; j--) {
        const both = own(i, j);
        sums[i * wide + j] = Math.max(
          both ? both + (sums[(i + 1) * wide + j + 1] as number) : 0,
          sums[(i + 1) * wide + j] as number,
          sums[i * wide + j + 1] as number,
        );
      }
    for (let i = 0, j = 0; i < m && j < n; ) {
      const both = own(i, j);
      const sum = sums[i * wide + j] as number;
      if (both && sum === both + (sums[(i + 1) * wide + j + 1] as number))
        out.push([start + i++, start + j++]);
      else if (sum === sums[i * wide + j + 1]) j++;
      else i++;
    }
    return out;
  }

  /**
   * Blank paragraphs that a merge of their cell with others left out: where what someone typed in
   * them goes, the end of the merged cell's text.
   */
  landings(was: Fragment, now: Fragment): Move[] {
    const [old, next] = [this.side(was), this.side(now)];
    if (old.lines.length !== next.lines.length || converted(old, next)) return [];
    this.became = new Int32Array(old.leaves.length).fill(-1);
    this.came = new Int32Array(next.leaves.length).fill(-1);
    this.read(old, next);
    const at = (row: number, left: number) =>
      next.lines[row]?.cells.filter((cell) => cell.left <= left).pop();
    const merge = (cell: Cell | undefined) => cell?.block.node.attrs.vMerge ?? null;
    const span = (cell: Cell) => (cell.block.node.attrs.gridSpan as number | null) ?? 1;
    return old.lines.flatMap(({ cells, table }, row) =>
      cells.flatMap((cell): Move[] => {
        if (!table || merge(cell) === "continue") return [];
        let up = row;
        let into = at(up, cell.left);
        if (!into || (span(into) <= span(cell) && merge(into) === merge(cell))) return [];
        while (merge(into) === "continue") into = at(--up, cell.left);
        const end = into && next.leaves[into.block.last];
        if (!end?.node.isTextblock) return [];
        const to = end.pos + 1 + end.node.content.size;
        return old.leaves
          .slice(cell.block.first, cell.block.last + 1)
          .filter(({ node, first }) => {
            return node.isTextblock && !node.content.size && this.became[first] === -1;
          })
          .map(({ pos }) => ({ from: pos + 1, to, size: 0 }));
      }),
    );
  }

  /** The pairs as pieces: the largest blocks that are the same in all. */
  private whole(old: Side, next: Side): Piece[] {
    const out: Piece[] = [];
    const visit = (n: Block) => {
      const w = this.came[n.first] ?? -1;
      const count = n.last - n.first;
      let stays = w !== -1 && count >= 0;
      for (let i = 1; stays && i <= count; i++) stays = this.came[n.first + i] === w + i;
      if (stays) {
        for (let at: Block | null = old.leaves[w] as Block; at; at = at.up) {
          if (at.first !== w || at.last > w + count) break;
          if (at.last < w + count || at.node.nodeSize !== n.node.nodeSize) continue;
          if (at.node !== n.node && !at.node.eq(n.node)) continue;
          out.push({ from: at.pos, to: n.pos, size: n.node.nodeSize, inline: false });
          return;
        }
      }
      n.inner.forEach(visit);
    };
    next.blocks.forEach(visit);
    return out;
  }
}

/** `block`'s text, one character for each position in it. */
function characters(block: Node): string {
  let out = "";
  for (const node of block.content.content)
    out += node.isText ? node.textContent : "\ufffc".repeat(node.nodeSize);
  return out;
}

/** The paragraphs of a line: from, to (after the last). */
const ends = ({ cells }: Line): [number, number] => [
  cells[0]?.block.first ?? 0,
  (cells[cells.length - 1]?.block.last ?? -1) + 1,
];

/** The cells by column, then row, when the side is one table. */
function columnsOf({ lines }: Side): Map<number, Map<number, Cell>> | null {
  const table = lines[0]?.table;
  if (!table || lines.some((line) => line.table !== table)) return null;
  const out = new Map<number, Map<number, Cell>>();
  lines.forEach(({ cells }, row) => {
    for (const cell of cells) {
      const column = out.get(cell.column) ?? new Map<number, Cell>();
      out.set(cell.column, column.set(row, cell));
    }
  });
  return out;
}

// ---- A table made of text, or text of a table --------------------------------------------------

/** `table`'s one table read as made of `text`'s lines, or they of it; null when it is not so. */
function converted(table: Side, text: Side): Piece[] | null {
  const found = table.blocks.filter(({ node }) => node.type.name === "table");
  const [one] = found;
  if (!one || found.length > 1) return null;
  const lines = text.blocks;
  if (lines.some(({ node }) => !node.isTextblock && node.type.name !== "table")) return null;
  // Beside a table made of text there may be blank paragraphs, new ones.
  if (table.blocks.some((b) => b !== one && (!b.node.isTextblock || b.node.content.size)))
    return null;
  const made = linesParted(one, lines, true) ?? linesParted(one, lines, false);
  if (made || table.blocks.length > 1) return made;
  for (const nested of [false, true])
    for (const own of [false, true]) {
      const read = cellsJoined(one, lines, nested, own);
      if (read) return read;
    }
  return null;
}

const part = (from: Block, to: Block, at: number, size: number): Piece => ({
  from: from.pos + 1,
  to: to.pos + 1 + at,
  size,
  inline: true,
});

/**
 * Convert Table to Text read again: a row's cells one after the other with a separator between, or
 * (`own`) each its own paragraphs; tables in cells too when `nested`.
 */
function cellsJoined(
  table: Block,
  lines: readonly Block[],
  nested: boolean,
  own: boolean,
): Piece[] | null {
  /** A line as its parts in order; null: the separator. */
  type Parts = (Block | null)[];
  const isText = (line: Parts | undefined) =>
    line !== undefined && (line[0] === null || line[0]?.node.isTextblock);
  const convert = (from: Block): Parts[] => {
    const out: Parts[] = [];
    for (const row of from.inner)
      row.inner.forEach((cell, i) => {
        const blocks = cell.inner.flatMap((block): Parts[] =>
          nested && block.node.type.name === "table" ? convert(block) : [[block]],
        );
        const last = out[out.length - 1];
        // The cells before it in the row end in the last line; this one goes on there.
        if (i > 0 && !own && isText(last))
          last?.push(null, ...(isText(blocks[0]) ? (blocks.shift() as Parts) : []));
        out.push(...blocks);
      });
    return out;
  };
  const parts = convert(table);
  if (parts.length !== lines.length) return null;
  const out: Piece[] = [];
  let separator: string | null = null;
  for (const [i, line] of parts.entries()) {
    const to = lines[i] as Block;
    const [first] = line;
    if (first && !first.node.isTextblock) {
      if (!first.node.eq(to.node)) return null;
      out.push({ from: first.pos, to: to.pos, size: first.node.nodeSize, inline: false });
      continue;
    }
    if (!to.node.isTextblock) return null;
    const text = characters(to.node);
    let at = 0;
    for (const block of line) {
      const here: string = block ? characters(block.node) : (separator ?? characterAt(text, at));
      if (!block) separator = here;
      if (!text.startsWith(here, at) || (!block && !here)) return null;
      if (block) out.push(part(block, to, at, here.length));
      at += here.length;
    }
    if (at !== text.length) return null;
  }
  return out;
}

/**
 * Convert Text to Table read again: a row for each line, cut at a separator, blank cells filling
 * it up and more rows where it has more parts than there are columns; or (`whole`) each line a cell.
 */
function linesParted(table: Block, lines: readonly Block[], whole: boolean): Piece[] | null {
  const rows = table.inner.map((row) => row.inner.map((cell) => cell.inner));
  const columns = rows[0]?.length ?? 0;
  if (!lines.length || rows.some((row) => row.length !== columns)) return null;
  const cells = rows.flat().map((blocks) => (blocks.length === 1 ? blocks[0] : undefined));
  if (cells.some((block) => !block?.node.isTextblock)) return null;
  const out: Piece[] = [];
  let separator: string | null = null;
  let next = 0;
  /** The row's other cells are blank. */
  const fill = () => {
    for (; next % columns; next++) if ((cells[next] as Block).node.content.size) return false;
    return true;
  };
  for (const line of lines) {
    if (!line.node.isTextblock) return null;
    const text = characters(line.node);
    for (let at = 0; ; ) {
      const cell = cells[next++];
      if (!cell) return null;
      const here = characters(cell.node);
      if (!text.startsWith(here, at)) return null;
      out.push(part(cell, line, at, here.length));
      at += here.length;
      if (at === text.length) break;
      separator ??= characterAt(text, at);
      if (whole || !text.startsWith(separator, at)) return null;
      at += separator.length;
    }
    if (!whole && !fill()) return null;
  }
  return fill() && next === cells.length ? out : null;
}

const characterAt = (text: string, at: number) => String.fromCodePoint(text.codePointAt(at) ?? 0);

/** `pieces` in order; blocks that stay side by side one: what is put between them stays there. */
function joined(pieces: readonly Piece[]): Piece[] {
  const out: Piece[] = [];
  for (const piece of [...pieces].sort((x, y) => x.from - y.from || x.size - y.size)) {
    const last = out[out.length - 1];
    if (
      last &&
      !last.inline &&
      !piece.inline &&
      last.from + last.size === piece.from &&
      last.to + last.size === piece.to
    )
      out[out.length - 1] = { ...last, size: last.size + piece.size };
    else out.push(piece);
  }
  return out;
}

/** `find`'s answer; none when that is too much to compare. */
function within<T>(find: () => T[]): T[] {
  try {
    return find();
  } catch (error) {
    if (error instanceof TooMuch) return [];
    throw error;
  }
}

/** What of `was` is in `now`, at another place or the same. @internal */
export const piecesOf = (was: Fragment, now: Fragment): Piece[] =>
  within(() => new Matcher().pieces(was, now));

/** Where what is typed in blank cells of `was` that `now` has merged with others goes. @internal */
export const landingsOf = (was: Fragment, now: Fragment): Move[] =>
  within(() => new Matcher().landings(was, now));
