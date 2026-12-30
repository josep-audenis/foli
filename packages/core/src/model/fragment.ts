import { Mark } from "./mark.js";
import type { Node, NodeJSON, TextNode } from "./node.js";

/**
 * An immutable sequence of child nodes with its total size in positions. Adjacent text nodes
 * with equal marks are always merged, so every fragment is in normal form.
 */
export class Fragment {
  static readonly empty = new Fragment([], 0);

  /**
   * The child found last and where it starts. Looking for a position starts here: work goes on near
   * where it was, and a long document's blocks are then not counted from the first each time. A
   * changed copy keeps it when nothing before it changed.
   */
  private nearIndex = 0;
  private nearOffset = 0;

  private constructor(
    readonly content: readonly Node[],
    /** Total size of the children, in positions. */
    readonly size: number,
  ) {}

  /** Builds a fragment, merging adjacent text nodes with equal marks. */
  static fromArray(nodes: readonly Node[]): Fragment {
    if (!nodes.length) return Fragment.empty;
    const out: Node[] = [];
    let size = 0;
    for (const node of nodes) {
      size += node.nodeSize;
      const last = out[out.length - 1];
      if (last?.isText && node.isText && Mark.sameSet(last.marks, node.marks)) {
        out[out.length - 1] = (last as TextNode).withText(last.textContent + node.textContent);
      } else {
        out.push(node);
      }
    }
    return new Fragment(out, size);
  }

  static from(nodes?: Fragment | Node | readonly Node[] | null): Fragment {
    if (!nodes) return Fragment.empty;
    if (nodes instanceof Fragment) return nodes;
    return Fragment.fromArray(Array.isArray(nodes) ? nodes : [nodes as Node]);
  }

  get childCount(): number {
    return this.content.length;
  }

  get firstChild(): Node | null {
    return this.content[0] ?? null;
  }

  get lastChild(): Node | null {
    return this.content[this.content.length - 1] ?? null;
  }

  child(index: number): Node {
    const child = this.content[index];
    if (!child)
      throw new RangeError(`Index ${index} out of range for fragment of ${this.childCount}`);
    return child;
  }

  maybeChild(index: number): Node | null {
    return this.content[index] ?? null;
  }

  /** Calls `f` for each child with its offset inside this fragment and its index. */
  forEach(f: (node: Node, offset: number, index: number) => void): void {
    for (let i = 0, offset = 0; i < this.content.length; i++) {
      const child = this.content[i] as Node;
      f(child, offset, i);
      offset += child.nodeSize;
    }
  }

  /**
   * Calls `f` for every node overlapping `from..to`, depth first, with its absolute position
   * (`nodeStart` is the position of this fragment's start). Return false to skip a node's children.
   */
  nodesBetween(
    from: number,
    to: number,
    // biome-ignore lint/suspicious/noConfusingVoidType: a callback without a return (TypeScript 5 refuses one for `undefined`)
    f: (node: Node, pos: number, parent: Node | null, index: number) => boolean | void,
    nodeStart = 0,
    parent: Node | null = null,
  ): void {
    const start = from > 0 && from < this.size ? this.findIndex(from) : { index: 0, offset: 0 };
    for (let i = start.index, pos = start.offset; pos < to && i < this.content.length; i++) {
      const child = this.content[i] as Node;
      const end = pos + child.nodeSize;
      if (end > from && f(child, nodeStart + pos, parent, i) !== false && child.content.size) {
        const start = pos + 1;
        child.content.nodesBetween(
          Math.max(0, from - start),
          Math.min(child.content.size, to - start),
          f,
          nodeStart + start,
          child,
        );
      }
      pos = end;
    }
  }

  /**
   * Text between two positions; `blockSeparator` goes between textblocks, `leafText` for leaves
   * (a string, or one per leaf).
   */
  textBetween(
    from: number,
    to: number,
    blockSeparator = "",
    leafText: string | ((leaf: Node) => string) = "",
  ): string {
    let text = "";
    let first = true;
    this.nodesBetween(from, to, (node, pos) => {
      if (node.isTextblock) {
        if (!first) text += blockSeparator;
        first = false;
      } else if (node.isText) {
        text += node.textContent.slice(Math.max(from, pos) - pos, to - pos);
      } else if (node.isLeaf) {
        text += typeof leafText === "string" ? leafText : leafText(node);
      }
      return undefined;
    });
    return text;
  }

  /** Concatenates, merging text across the boundary. */
  append(other: Fragment): Fragment {
    if (!other.size) return this;
    if (!this.size) return other;
    return Fragment.fromArray([...this.content, ...other.content]);
  }

  /** The part of this fragment between two offsets; nodes cut in half become open copies. */
  cut(from: number, to = this.size): Fragment {
    if (from <= 0 && to >= this.size) return this;
    if (from >= to) return Fragment.empty;
    if (to > this.size) throw new RangeError(`Position ${to} outside fragment`);
    const result: Node[] = [];
    let size = 0;
    const start = this.findIndex(Math.max(0, from));
    for (let i = start.index, pos = start.offset; pos < to; i++) {
      let child = this.content[i] as Node;
      const end = pos + child.nodeSize;
      if (end > from) {
        if (pos < from || end > to) {
          child = child.isText
            ? child.cut(Math.max(0, from - pos), Math.min(child.nodeSize, to - pos))
            : child.cut(Math.max(0, from - pos - 1), Math.min(child.content.size, to - pos - 1));
        }
        result.push(child);
        size += child.nodeSize;
      }
      pos = end;
    }
    return new Fragment(result, size);
  }

  /** The children from index `from` to `to`. */
  cutByIndex(from: number, to: number): Fragment {
    if (from === to) return Fragment.empty;
    if (from === 0 && to === this.content.length) return this;
    return Fragment.fromArray(this.content.slice(from, to));
  }

  /** A copy with the child at `index` replaced. Does not merge text; callers keep normal form. */
  replaceChild(index: number, node: Node): Fragment {
    const current = this.child(index);
    if (current === node) return this;
    const content = this.content.slice();
    content[index] = node;
    return this.nearby(
      new Fragment(content, this.size - current.nodeSize + node.nodeSize),
      index,
    );
  }

  /**
   * A copy with the children from index `from` to `to` replaced by `nodes`, equal text merged
   * among them and with the children beside them.
   */
  splice(from: number, to: number, nodes: readonly Node[]): Fragment {
    // The one before and the one after come along: text merges with them.
    const start = Math.max(0, from - 1);
    const end = Math.min(this.content.length, to + 1);
    const { content } = this;
    const middle = Fragment.fromArray([
      ...content.slice(start, from),
      ...nodes,
      ...content.slice(to, end),
    ]);
    let size = this.size + middle.size;
    for (let i = start; i < end; i++) size -= (content[i] as Node).nodeSize;
    return this.nearby(
      new Fragment([...content.slice(0, start), ...middle.content, ...content.slice(end)], size),
      start,
    );
  }

  /** `copy`, that has the same children up to `index`, knowing the place found last here. */
  private nearby(copy: Fragment, index: number): Fragment {
    if (this.nearIndex <= index && this.nearIndex <= copy.content.length) {
      copy.nearIndex = this.nearIndex;
      copy.nearOffset = this.nearOffset;
    }
    return copy;
  }

  /** The child containing `pos`, or the child starting at `pos`; `index` = childCount at the end. */
  findIndex(pos: number): { index: number; offset: number } {
    if (pos === 0) return { index: 0, offset: 0 };
    if (pos === this.size) return { index: this.content.length, offset: pos };
    if (pos < 0 || pos > this.size) throw new RangeError(`Position ${pos} outside fragment`);
    const { content } = this;
    let index = 0;
    let offset = 0;
    // Nearer to the place found last than to the start.
    if (pos > this.nearOffset / 2) {
      index = this.nearIndex;
      offset = this.nearOffset;
      while (offset > pos) offset -= (content[--index] as Node).nodeSize;
    }
    for (; ; index++) {
      const end = offset + (content[index] as Node).nodeSize;
      if (end > pos) break;
      offset = end;
    }
    this.nearIndex = index;
    this.nearOffset = offset;
    return { index, offset };
  }

  eq(other: Fragment): boolean {
    if (this === other) return true;
    if (this.content.length !== other.content.length) return false;
    return this.content.every((node, i) => node.eq(other.content[i] as Node));
  }

  toJSON(): NodeJSON[] {
    return this.content.map((node) => node.toJSON());
  }

  toString(): string {
    return `<${this.content.join(", ")}>`;
  }
}
