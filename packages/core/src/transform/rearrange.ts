/**
 * Steps that put content somewhere else in a range (ADR-0029): rows sorted, text made a table and
 * a table text, cells split and shifted. In JSON such a step is an ordinary replace, so every
 * client can take it. In memory it also knows what it moved, and so: a position in moved text goes
 * with the text; mapped over what someone else typed, the step moves the text as it is now; and
 * where someone changed what it does not move, it does not apply at all, rather than half.
 */
import { Fragment, type Node, Slice } from "../model/index.js";
import { type Mappable, type Move, MoveMap, type StepMap } from "./stepmap.js";
import { ReplaceStep, type Step, StepResult } from "./steps.js";

/** Content moved: `from` in what was there, `to` in what is there now, from the range's start. */
interface Piece extends Move {
  /** Part of a paragraph's text: what is typed at its edges is typed in it. */
  readonly inline: boolean;
}

/** `content` in place of the flat range `from..to` of a fragment. */
interface Swap {
  readonly from: number;
  readonly to: number;
  readonly content: Fragment;
}

/** `fragment` with each of `swaps` (sorted, apart) made. */
function swapped(fragment: Fragment, swaps: readonly Swap[]): Fragment {
  if (!swaps.length) return fragment;
  const out: Node[] = [];
  let next = 0;
  let pos = 0;
  /** Up to where the fragment is in `out`. */
  let done = 0;
  const make = (swap: Swap) => {
    out.push(...swap.content.content);
    done = swap.to;
    next++;
  };
  for (const child of fragment.content) {
    const end = pos + child.nodeSize;
    for (let swap = swaps[next]; swap; swap = swaps[next]) {
      if (child.isText ? swap.from >= end : swap.from !== pos) break;
      if (swap.from > done) out.push(child.cut(done - pos, swap.from - pos));
      make(swap);
    }
    if (done < end && child.isText) out.push(done > pos ? child.cut(done - pos) : child);
    else if (done < end) {
      const inner: Swap[] = [];
      for (let swap = swaps[next]; swap && swap.from < end; swap = swaps[++next])
        inner.push({ ...swap, from: swap.from - pos - 1, to: swap.to - pos - 1 });
      out.push(inner.length ? child.copy(swapped(child.content, inner)) : child);
    }
    done = Math.max(done, end);
    pos = end;
  }
  for (let swap = swaps[next]; swap; swap = swaps[next]) make(swap);
  return Fragment.fromArray(out);
}

/** A replace of a closed range that knows what of it only moved. @internal */
export class RearrangeStep extends ReplaceStep {
  constructor(
    from: number,
    to: number,
    slice: Slice,
    readonly pieces: readonly Piece[],
    /** What the range held: with the pieces taken out, what must still be there. */
    private readonly old: Fragment,
    /** Mapped: the pieces where they are now, `slice` still with the text as it was. */
    private readonly pending: readonly Piece[] | null = null,
  ) {
    super(from, to, slice);
  }

  override apply(doc: Node): StepResult {
    if (!this.pending) return super.apply(doc);
    // The first document a mapped step is applied to gives it the text it moves.
    const settled = this.settle(doc);
    if (!settled) return StepResult.fail("What the step rearranges was changed");
    Object.assign(this, settled, { pending: null });
    return super.apply(doc);
  }

  private settle(doc: Node): { slice: Slice; old: Fragment; pieces: readonly Piece[] } | null {
    const now = this.pending as readonly Piece[];
    if (this.to > doc.content.size) return null;
    const range = doc.slice(this.from, this.to);
    if (range.openStart || range.openEnd) return null;
    const contents: Fragment[] = [];
    for (const { from, size } of now) {
      let part: Slice;
      try {
        part = doc.slice(this.from + from, this.from + from + size);
      } catch {
        return null;
      }
      if (part.openStart || part.openEnd) return null;
      contents.push(part.content);
    }
    const out = (pieces: readonly Piece[]) =>
      pieces.map(({ from, size }) => ({ from, to: from + size, content: Fragment.empty }));
    if (!swapped(range.content, out(now)).eq(swapped(this.old, out(this.pieces)))) return null;
    const fill = this.pieces
      .map(({ to, size }, i) => ({ from: to, to: to + size, content: contents[i] as Fragment }))
      .sort((a, b) => a.from - b.from || a.to - b.to);
    const content = swapped(this.slice.content, fill);
    return { slice: new Slice(content, 0, 0), old: range.content, pieces: now };
  }

  override getMap(): StepMap {
    const pieces = this.pending ?? this.pieces;
    const grown = pieces.reduce((sum, p, i) => sum + p.size - (this.pieces[i] as Piece).size, 0);
    const moves = pieces.map(({ from, to, size }) => ({
      from: this.from + from,
      to: this.from + to,
      size,
    }));
    return new MoveMap(this.from, this.to - this.from, this.slice.size + grown, moves);
  }

  override invert(doc: Node): Step {
    const { from, to, slice } = this;
    const pieces = this.pieces
      .map((p) => ({ ...p, from: p.to, to: p.from }))
      .sort((a, b) => a.from - b.from || a.size - b.size);
    return new RearrangeStep(from, from + slice.size, doc.slice(from, to), pieces, slice.content);
  }

  /** Null as well when something was put in or taken out between the pieces, or their order changed. */
  override map(mapping: Mappable): Step | null {
    const start = mapping.mapResult(this.from, 1);
    const end = mapping.mapResult(this.to, -1);
    if (start.deleted || end.deleted || end.pos <= start.pos) return null;
    if (mapping.breaks?.(this.from, this.to)) return null;
    const now: Piece[] = [];
    let was = 0;
    let at = start.pos;
    // A step mapped and not applied since (in a story's edit): from where it was mapped to.
    for (const piece of this.pending ?? this.pieces) {
      const a = this.from + piece.from;
      const b = a + piece.size;
      const from = mapping.map(a, piece.inline ? -1 : 1);
      const to = Math.max(from, mapping.map(b, piece.inline ? 1 : -1));
      if (from - at !== piece.from - was || mapping.breaks?.(a, b)) return null;
      now.push({ ...piece, from: from - start.pos, size: to - from });
      was = piece.from + piece.size;
      at = to;
    }
    if (end.pos - at !== this.to - this.from - was) return null;
    // Where each comes to be, by what those before it there grew or shrank.
    const order = now
      .map((_, i) => i)
      .sort((x, y) => {
        const [a, b] = [this.pieces[x] as Piece, this.pieces[y] as Piece];
        return a.to - b.to || a.size - b.size;
      });
    let grown = 0;
    for (const i of order) {
      const piece = now[i] as Piece;
      const first = this.pieces[i] as Piece;
      now[i] = { ...piece, to: first.to + grown };
      grown += piece.size - first.size;
    }
    return new RearrangeStep(start.pos, end.pos, this.slice, this.pieces, this.old, now);
  }
}

/** A block in a fragment, for matching. */
interface Found {
  node: Node;
  pos: number;
  /** The block it is in. */
  up: Found | null;
  /** The texts around its cell (left, right, above, below): what tells blank ones apart. */
  around: readonly (string | undefined)[];
}

/** The blocks of `content`, by depth. */
function blocksOf(content: Fragment): Found[][] {
  const levels: Found[][] = [];
  const add = (depth: number, found: Found): Found => {
    const list = levels[depth];
    if (list) list.push(found);
    else levels[depth] = [found];
    return found;
  };
  const visit = (
    parent: Fragment,
    start: number,
    depth: number,
    up: Found | null,
    around: Found["around"],
  ) => {
    parent.forEach((node, offset) => {
      if (node.isInline) return;
      const pos = start + offset;
      const own = add(depth, { node, pos, up, around });
      if (node.isTextblock || node.isLeaf) return;
      if (node.type.name !== "table") {
        visit(node.content, pos + 1, depth + 1, own, around);
        return;
      }
      const texts = node.content.content.map((row) =>
        row.content.content.map((cell) => cell.textContent),
      );
      let rowPos = pos + 1;
      node.forEach((row, _o, r) => {
        const inRow = add(depth + 1, { node: row, pos: rowPos, up: own, around: [] });
        let cellPos = rowPos + 1;
        row.forEach((cell, _p, c) => {
          const line = texts[r] as string[];
          const near = [line[c - 1], line[c + 1], texts[r - 1]?.[c], texts[r + 1]?.[c]];
          const inCell = add(depth + 2, { node: cell, pos: cellPos, up: inRow, around: near });
          visit(cell.content, cellPos + 1, depth + 3, inCell, near);
          cellPos += cell.nodeSize;
        });
        rowPos += row.nodeSize;
      });
    });
  };
  visit(content, 0, 0, null, []);
  return levels;
}

/** How many blocks alike are told apart by what is around them; more go in order. */
const MAX_ALIKE = 400;

/** `was` and `now`, blocks that are the same: which is which. In order when as many are there. */
function pairUp(was: readonly Found[], now: readonly Found[]): [Found, Found][] {
  if (was.length === now.length || was.length * now.length > MAX_ALIKE ** 2)
    return was.slice(0, now.length).map((w, i) => [w, now[i] as Found]);
  const free = new Set(now);
  return was.flatMap((w): [Found, Found][] => {
    let best: Found | undefined;
    let most = -1;
    for (const n of free) {
      const same = w.around.reduce((sum, t, i) => sum + (t && t === n.around[i] ? 1 : 0), 0);
      if (same > most) [best, most] = [n, same];
    }
    if (!best) return [];
    free.delete(best);
    return [[w, best]];
  });
}

/** `block`'s text, one character for each position in it. */
function characters(block: Node): string {
  let out = "";
  for (const node of block.content.content)
    out += node.isText ? node.textContent : "\ufffc".repeat(node.nodeSize);
  return out;
}

/** What of `was` is in `now`, at another place or the same: whole blocks, else parts of text. */
function piecesOf(was: Fragment, now: Fragment): Piece[] {
  const pieces: Piece[] = [];
  const olds = blocksOf(was);
  const news = blocksOf(now);
  /** Positions of the blocks matched, in one that is, or (of the old ones) around one. */
  const usedOld = new Set<number>();
  const usedNew = new Set<number>();
  const mark = (used: Set<number>, { node, pos }: Found) => {
    used.add(pos);
    node.content.nodesBetween(
      0,
      node.content.size,
      (child, at) => {
        if (child.isInline) return false;
        used.add(at);
        return true;
      },
      pos + 1,
    );
  };
  const free = (list: readonly Found[], used: Set<number>) => list.filter((f) => !used.has(f.pos));
  const oldAll = olds.flat();
  for (const level of news) {
    for (const same of ["itself", "alike"] as const) {
      const key = ({ node }: Found): unknown =>
        same === "itself" ? node : `${node.type.name}:${node.nodeSize}:${node.textContent}`;
      const groups = new Map<unknown, Found[]>();
      for (const f of free(level, usedNew)) {
        const list = groups.get(key(f));
        if (list) list.push(f);
        else groups.set(key(f), [f]);
      }
      const from = new Map<unknown, Found[]>();
      for (const f of free(oldAll, usedOld)) {
        const k = key(f);
        if (!groups.has(k)) continue;
        const list = from.get(k);
        if (list) list.push(f);
        else from.set(k, [f]);
      }
      for (const [k, list] of from) {
        let left = list;
        let right = groups.get(k) as Found[];
        // Alike by their text: those that are the same in all, kind by kind.
        while (left.length && right.length) {
          const first = left[0] as Found;
          const equal = (f: Found) => f.node === first.node || f.node.eq(first.node);
          for (const [w, n] of pairUp(left.filter(equal), right.filter(equal))) {
            if (usedOld.has(w.pos) || usedNew.has(n.pos)) continue;
            pieces.push({ from: w.pos, to: n.pos, size: w.node.nodeSize, inline: false });
            mark(usedOld, w);
            for (let up = w.up; up; up = up.up) usedOld.add(up.pos);
            mark(usedNew, n);
          }
          left = left.filter((f) => !equal(f));
          right = right.filter((f) => !equal(f));
        }
      }
    }
  }
  pieces.push(...partsOf(olds.flat(), usedOld, news.flat(), usedNew));
  // Blocks that stay side by side are one piece: what someone puts between them stays there.
  const out: Piece[] = [];
  for (const piece of pieces.sort((x, y) => x.from - y.from || x.size - y.size)) {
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

const WORD_CHARACTER = /^[\p{L}\p{N}]/u;

/**
 * The parts of the paragraphs left of `olds` that the paragraphs left of `news` hold, in order:
 * one cut at its separators into several (text made a table), or several joined by them.
 */
function partsOf(
  olds: readonly Found[],
  usedOld: ReadonlySet<number>,
  news: readonly Found[],
  usedNew: ReadonlySet<number>,
): Piece[] {
  const texts = (list: readonly Found[], used: ReadonlySet<number>) =>
    list
      .filter((f) => f.node.isTextblock && !used.has(f.pos))
      .sort((x, y) => x.pos - y.pos)
      .map((f) => ({ pos: f.pos + 1, text: characters(f.node) }));
  const left = texts(olds, usedOld);
  const right = texts(news, usedNew);
  const pieces: Piece[] = [];
  let separator: string | null = null;
  let [i, j, a, b] = [0, 0, 0, 0];
  while (i < left.length && j < right.length) {
    const w = left[i] as { pos: number; text: string };
    const n = right[j] as { pos: number; text: string };
    const size = Math.min(w.text.length - a, n.text.length - b);
    const longer = w.text.length - a > size ? w.text[a + size] : n.text[b + size];
    if (longer !== undefined) {
      const fits: boolean = separator ? longer === separator : !WORD_CHARACTER.test(longer);
      // A blank one that only one of them has: a row's cell past its text's last part.
      if (!fits && !size && !a && n.text === "") {
        j++;
        continue;
      }
      if (!fits && !size && !b && w.text === "") {
        i++;
        continue;
      }
      if (!fits) break;
      separator = longer;
    }
    if (w.text.slice(a, a + size) !== n.text.slice(b, b + size)) break;
    pieces.push({ from: w.pos + a, to: n.pos + b, size, inline: true });
    // One character between two parts: the separator.
    if (w.text.length === a + size) [i, a] = [i + 1, 0];
    else a += size + 1;
    if (n.text.length === b + size) [j, b] = [j + 1, 0];
    else b += size + 1;
  }
  return pieces;
}

/**
 * The step that replaces `from..to` of `doc`, whole blocks, with `content`, blocks of `doc` in
 * another order or another structure among it: what only moves is found, by itself.
 * @internal
 */
export function rearrange(doc: Node, from: number, to: number, content: Fragment): ReplaceStep {
  const slice = new Slice(content, 0, 0);
  const old = doc.slice(from, to);
  if (old.openStart || old.openEnd) return new ReplaceStep(from, to, slice);
  return new RearrangeStep(from, to, slice, piecesOf(old.content, content), old.content);
}

/** The most text a step from another editor may hold for what it moved to be looked for. */
const MAX_LOOKED = 2_000_000;

/**
 * `step`, as another editor sent it, with what it moved found again in `doc`, which it applies to:
 * so this editor's own changes of it, not sent yet, go where it went.
 * @internal
 */
export function recognized(step: Step, doc: Node): Step {
  if (step.constructor !== ReplaceStep) return step;
  const { from, to, slice, structure } = step as ReplaceStep;
  if (structure || slice.openStart || slice.openEnd || to > doc.content.size) return step;
  if (!slice.size || from === to || slice.size + to - from > MAX_LOOKED) return step;
  if (slice.content.firstChild?.isInline) return step;
  const next = rearrange(doc, from, to, slice.content);
  return next instanceof RearrangeStep && next.pieces.length ? next : step;
}
