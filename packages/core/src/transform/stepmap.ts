export interface MapResult {
  /** The mapped position. */
  pos: number;
  /** True when the position was strictly inside replaced content. */
  deleted: boolean;
  /** @internal Lets a mirrored map restore a position inside replaced content. */
  recover: number | null;
}

/** Anything positions can be mapped through. `assoc` < 0 sticks left at insertions, > 0 right. */
export interface Mappable {
  map(pos: number, assoc?: number): number;
  mapResult(pos: number, assoc?: number): MapResult;
  /**
   * The positions of story `id` (a header, footer or note, ADR-0012) mapped through the story
   * steps this mapping holds, when it can tell.
   * @internal
   */
  storyMapping?(id: string): Mapping | undefined;
  /**
   * Whether a change on the way moved the content at `from` and at `to` to different places, so
   * that what lies between them is not what did (`MoveMap`).
   * @internal
   */
  breaks?(from: number, to: number): boolean;
}

/** What a step inside a story did to the story's own positions: its maps, under the story's id. */
export interface StoryMaps {
  readonly id: string;
  readonly maps: readonly StepMap[];
}

// A `recover` value packs which range of a map a position fell in and how far into it.
const RANGE_UNIT = 2 ** 32;
const packRecover = (range: number, offset: number) => range * RANGE_UNIT + offset;

/**
 * How one step moved positions: a sorted flat list of `[start, oldSize, newSize]` triples in the
 * pre-step coordinates. Everything outside the ranges shifts by the accumulated size difference.
 */
export class StepMap implements Mappable {
  static readonly empty = new StepMap([]);

  constructor(
    readonly ranges: readonly number[],
    readonly inverted = false,
    /** @internal A story step's: what it did inside the story. The body's positions do not move. */
    readonly storyMaps: StoryMaps | null = null,
  ) {}

  /**
   * Maps `pos`. `sides` (from `sides()` of a map with the same ranges) overrides `assoc` per
   * range at pure insertions, where the side decides which side of the new content `pos` ends up.
   */
  mapResult(pos: number, assoc = 1, sides?: readonly number[]): MapResult {
    const { ranges, inverted } = this;
    // How far output positions are ahead of input positions after the ranges seen so far.
    let shift = 0;
    for (let i = 0; i < ranges.length; i += 3) {
      const inSize = ranges[i + (inverted ? 2 : 1)] as number;
      const outSize = ranges[i + (inverted ? 1 : 2)] as number;
      // `ranges` use the coordinates before the step: an inverted map's output coordinates.
      const inStart = (ranges[i] as number) - (inverted ? shift : 0);
      if (pos < inStart) break;
      const inEnd = inStart + inSize;
      if (pos > inEnd) {
        shift += outSize - inSize;
        continue;
      }
      // `pos` touches this range: it goes before or after the range's new content.
      let after: boolean;
      if (inSize === 0) after = (sides?.[i / 3] || assoc) >= 0;
      else if (pos === inStart) after = false;
      else if (pos === inEnd) after = true;
      else after = assoc >= 0;
      // The edge `pos` sticks to maps exactly; anywhere else a mirror can restore it.
      const exact = pos === (assoc < 0 ? inStart : inEnd);
      return {
        pos: inStart + shift + (after ? outSize : 0),
        deleted: pos > inStart && pos < inEnd,
        recover: exact ? null : packRecover(i / 3, pos - inStart),
      };
    }
    return { pos: pos + shift, deleted: false, recover: null };
  }

  map(pos: number, assoc = 1): number {
    return this.mapResult(pos, assoc).pos;
  }

  /** Position in this map's output for a `recover` value produced by its mirror. */
  recover(value: number): number {
    const range = Math.floor(value / RANGE_UNIT);
    let start = 0;
    eachRange(this, (index, _inStart, _inEnd, outStart) => {
      if (index === range) start = outStart;
      return index === range;
    });
    return start + (value - range * RANGE_UNIT);
  }

  /** Calls `f` with each changed range in old and new coordinates. */
  forEach(f: (oldStart: number, oldEnd: number, newStart: number, newEnd: number) => void): void {
    eachRange(this, (_index, inStart, inEnd, outStart, outEnd) => {
      f(inStart, inEnd, outStart, outEnd);
    });
  }

  /**
   * Which side of each changed range `pos` (in input coordinates) lies on: -1 at or before the
   * range, 1 at or after it, 0 strictly inside. One entry per range, in order.
   */
  sides(pos: number): (-1 | 0 | 1)[] {
    const sides: (-1 | 0 | 1)[] = [];
    this.forEach((start, end) => {
      sides.push(pos <= start ? -1 : pos >= end ? 1 : 0);
    });
    return sides;
  }

  /** @internal Whether the ends of `from..to` went to different places (`MoveMap`). */
  breaks(_from: number, _to: number): boolean {
    return false;
  }

  invert(): StepMap {
    const story = this.storyMaps;
    return new StepMap(
      this.ranges,
      !this.inverted,
      story && { id: story.id, maps: story.maps.map((m) => m.invert()).reverse() },
    );
  }
}

/** Content a step moved whole: `size` positions from `from` (before the step) to `to` (after it). @internal */
export interface Move {
  readonly from: number;
  readonly to: number;
  readonly size: number;
}

/**
 * The map of a step that replaces a range and moves some of its content to other places in it,
 * in any order (rows sorted, a table made of paragraphs): positions in what moved go with it, and
 * the rest of the range is replaced as any other. One changed range, as for a replace.
 * @internal
 */
export class MoveMap extends StepMap {
  /** `moves` in the order they had, and in the order they have. */
  private readonly before: readonly Move[];
  private readonly after: readonly Move[];

  constructor(
    readonly start: number,
    readonly oldSize: number,
    readonly newSize: number,
    readonly moves: readonly Move[],
  ) {
    super([start, oldSize, newSize]);
    this.before = [...moves].sort((a, b) => a.from - b.from || a.size - b.size);
    this.after = [...moves].sort((a, b) => a.to - b.to || a.size - b.size);
  }

  /** The move `pos` goes with: of two that meet at it, the one on `assoc`'s side. */
  private moveAt(pos: number, assoc: number): Move | undefined {
    const list = this.before;
    let low = 0;
    // The first move starting after `pos`.
    for (let high = list.length; low < high; ) {
      const middle = (low + high) >> 1;
      if ((list[middle] as Move).from > pos) high = middle;
      else low = middle + 1;
    }
    let found: Move | undefined;
    for (let i = low - 1; i >= 0; i--) {
      const move = list[i] as Move;
      if (move.from + move.size < pos) break;
      if (!found || assoc < 0) found = move;
      if (move.from < pos) break;
    }
    return found;
  }

  override mapResult(pos: number, assoc = 1): MapResult {
    const end = this.start + this.oldSize;
    const out = this.start + this.newSize;
    if (pos < this.start || (pos === this.start && assoc < 0))
      return { pos, deleted: false, recover: null };
    if (pos > end || (pos === end && assoc >= 0))
      return { pos: pos - end + out, deleted: false, recover: null };
    const move = this.moveAt(pos, assoc);
    if (move) return { pos: move.to + pos - move.from, deleted: false, recover: null };
    if (pos === this.start) return { pos, deleted: false, recover: null };
    if (pos === end) return { pos: out, deleted: false, recover: null };
    // Between what moved: a mirror (which puts this content back) finds it by the move before it.
    let index = 0;
    while (index < this.before.length && (this.before[index] as Move).from < pos) index++;
    const last = this.before[index - 1];
    const offset = pos - (last ? last.from + last.size : this.start);
    return {
      pos: assoc < 0 ? this.start : out,
      deleted: true,
      recover: packRecover(index, offset),
    };
  }

  override recover(value: number): number {
    const index = Math.floor(value / RANGE_UNIT);
    const last = this.after[index - 1];
    return (last ? last.to + last.size : this.start) + (value - index * RANGE_UNIT);
  }

  override breaks(from: number, to: number): boolean {
    if (from >= to) return false;
    const end = this.start + this.oldSize;
    if (to <= this.start || from >= end || (from <= this.start && to >= end)) return false;
    return this.moveAt(from, 1) !== this.moveAt(to, -1);
  }

  override invert(): StepMap {
    const moves = this.moves.map(({ from, to, size }) => ({ from: to, to: from, size }));
    return new MoveMap(this.start, this.newSize, this.oldSize, moves);
  }
}

/** Visits `map`'s ranges in order with their bounds in input and output coordinates; `true` stops. */
function eachRange(
  map: StepMap,
  f: (index: number, inStart: number, inEnd: number, outStart: number, outEnd: number) => unknown,
): void {
  const { ranges, inverted } = map;
  let shift = 0;
  for (let i = 0; i < ranges.length; i += 3) {
    const inSize = ranges[i + (inverted ? 2 : 1)] as number;
    const outSize = ranges[i + (inverted ? 1 : 2)] as number;
    const inStart = (ranges[i] as number) - (inverted ? shift : 0);
    const outStart = inStart + shift;
    if (f(i / 3, inStart, inStart + inSize, outStart, outStart + outSize) === true) return;
    shift += outSize - inSize;
  }
}

/**
 * A sequence of step maps. A pair of maps can be marked as mirrors (one undoes the other, e.g.
 * an inverted step and its rebased copy): a position deleted by the first is recovered at the
 * second instead of collapsing, which keeps positions inside rebased content exact.
 */
export class Mapping implements Mappable {
  constructor(
    /** Shared with slices; append through `appendMap`, never mutate directly. */
    readonly maps: StepMap[] = [],
    /** Mirror pairs, stored in both directions for O(1) lookup. */
    private readonly mirror = new Map<number, number>(),
    private readonly from = 0,
    private to = maps.length,
  ) {}

  /** A view of maps `from..to` (shares storage; do not append to a slice). */
  slice(from = 0, to = this.maps.length): Mapping {
    return new Mapping(this.maps, this.mirror, from, to);
  }

  appendMap(map: StepMap, mirrors?: number): void {
    const index = this.maps.length;
    this.maps.push(map);
    this.to = index + 1;
    if (mirrors === undefined) return;
    this.mirror.set(index, mirrors);
    this.mirror.set(mirrors, index);
  }

  appendMapping(mapping: Mapping): void {
    const shift = this.maps.length - mapping.from;
    for (let i = mapping.from; i < mapping.to; i++) {
      // Keep a pair only when both maps are in `mapping`'s view: the earlier one is copied by now.
      const partner = mapping.getMirror(i);
      const keep = partner !== undefined && partner >= mapping.from && partner < i;
      this.appendMap(mapping.maps[i] as StepMap, keep ? partner + shift : undefined);
    }
  }

  /**
   * Marks maps `a` and `b` as mirrors (one undoes the other), after they were appended.
   * @internal
   */
  setMirror(a: number, b: number): void {
    this.mirror.set(a, b);
    this.mirror.set(b, a);
  }

  getMirror(n: number): number | undefined {
    return this.mirror.get(n);
  }

  /**
   * Story `id`'s positions through the story steps of this mapping, in order; a mirrored pair of
   * them (a story step taken back and applied again) stays mirrored inside.
   * @internal
   */
  storyMapping(id: string): Mapping {
    const out = new Mapping();
    const starts = new Map<number, number>();
    for (let i = this.from; i < this.to; i++) {
      const story = (this.maps[i] as StepMap).storyMaps;
      if (story?.id !== id) continue;
      starts.set(i, out.maps.length);
      const partner = this.mirror.get(i);
      const count = story.maps.length;
      // Mirrored inside only when both hold the same steps (a mapped one may have dropped some).
      const same =
        partner !== undefined && (this.maps[partner] as StepMap).storyMaps?.maps.length === count;
      const pair = same && partner < i ? starts.get(partner) : undefined;
      story.maps.forEach((map, k) => {
        // An inverted story map lists its inner maps in reverse.
        out.appendMap(map, pair === undefined ? undefined : pair + count - 1 - k);
      });
    }
    return out;
  }

  /** @internal */
  breaks(from: number, to: number): boolean {
    for (let i = this.from; i < this.to; i++) {
      const map = this.maps[i] as StepMap;
      if (!(map instanceof MoveMap)) continue;
      // Taken back and made again: what it put in is where it was.
      const partner = this.mirror.get(i);
      if (partner !== undefined && partner >= this.from && partner < this.to) continue;
      const until = this.slice(this.from, i);
      if (map.breaks(until.map(from, 1), until.map(to, -1))) return true;
    }
    return false;
  }

  map(pos: number, assoc = 1): number {
    return this.mapResult(pos, assoc).pos;
  }

  mapResult(pos: number, assoc = 1): MapResult {
    let deleted = false;
    let current = pos;
    for (let i = this.from; i < this.to; i++) {
      const result = (this.maps[i] as StepMap).mapResult(current, assoc);
      const partner = result.recover === null ? undefined : this.mirror.get(i);
      if (partner !== undefined && partner > i && partner < this.to) {
        // The mirror re-creates what this map removed: continue from the restored position.
        current = (this.maps[partner] as StepMap).recover(result.recover as number);
        i = partner;
        continue;
      }
      deleted ||= result.deleted;
      current = result.pos;
    }
    return { pos: current, deleted, recover: null };
  }
}
