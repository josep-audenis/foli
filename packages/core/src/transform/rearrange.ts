/**
 * Steps that put content somewhere else in a range (ADR-0029): rows sorted, text made a table and
 * a table text, cells split and shifted. In JSON such a step is an ordinary replace, so every
 * client can take it. In memory it also knows what it moved, and so: a position in moved text goes
 * with the text; mapped over what someone else typed, the step moves the text as it is now; and
 * where someone changed what it does not move, it does not apply at all, rather than half.
 */
import { FoliDocumentError, Fragment, type Node, Slice } from "../model/index.js";
import { landingsOf, type Piece, piecesOf } from "./matching.js";
import { type Mappable, type Move, MoveMap, type StepMap } from "./stepmap.js";
import { ReplaceStep, type Step, StepResult } from "./steps.js";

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
    /** Someone else's step: where what this editor typed in cells it leaves out goes. */
    private readonly landings: readonly Move[] = [],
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
    // Rows or paragraphs it moves may be gone, and a table without any left where they went.
    try {
      content.forEach((node) => {
        node.check();
      });
    } catch (error) {
      if (error instanceof FoliDocumentError) return null;
      throw error;
    }
    return { slice: new Slice(content, 0, 0), old: range.content, pieces: now };
  }

  override getMap(): StepMap {
    const pieces = this.pending ?? this.pieces;
    const grown = pieces.reduce((sum, p, i) => sum + p.size - (this.pieces[i] as Piece).size, 0);
    const moves = [...pieces, ...this.landings].map(({ from, to, size }) => ({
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
  const old = doc.slice(from, to);
  if (old.openStart || old.openEnd) return step;
  const pieces = piecesOf(old.content, slice.content);
  if (!pieces.length) return step;
  const landings = landingsOf(old.content, slice.content);
  return new RearrangeStep(from, to, slice, pieces, old.content, null, landings);
}

/**
 * The most a step that carries what it moves may weigh, in characters of its JSON: half of what an
 * authority takes in one message by default (4 000 000), as other steps go with it.
 */
const MAX_CARRIED = 2_000_000;

/** Whether `from..to` of `doc` is more than one step can carry to others. @internal */
export function tooLargeToCarry(doc: Node, from: number, to: number): boolean {
  if (to - from > MAX_CARRIED) return true;
  // No need to write out what is short: a position is seldom over forty characters.
  if (to - from < MAX_CARRIED / 100) return false;
  return JSON.stringify(doc.slice(from, to).toJSON()).length > MAX_CARRIED;
}
