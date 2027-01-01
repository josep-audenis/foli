/**
 * Combine (56.3), as Word's Review ▸ Compare ▸ Combine: two copies of one document, each with its
 * own tracked changes, made one that has the changes of both, each with who made it and when.
 *
 * What each copy was before its tracked changes (its text without what is inserted) is compared;
 * where both are the same, the copies' insertions are put in at their places, and a text, a
 * paragraph's end or a row is deleted when either copy deletes it. What differs without being
 * tracked becomes a change in `author`'s name: in the first copy alone a deletion, in the second
 * alone an insertion. What is pending in one and accepted in the other stays pending, once.
 *
 * A text holds one formatting change: where both copies have one, `formattingFrom` says whose
 * stays. The result is the first copy's document (styles, settings, sections, controls) with what
 * it lacks of the second's: comments, styles, lists, notes, pictures.
 */
import { type Attrs, deepEqual } from "../model/attrs.js";
import {
  type Mark,
  Mark as Marks,
  type Node,
  type NodeJSON,
  type TextNode,
} from "../model/index.js";
import {
  type FoliDocument,
  parseDocument,
  type ResourceJSON,
  SCHEMA_VERSION,
  type StoryJSON,
} from "../v3/document.js";
import {
  atOnce,
  BUDGET,
  CHARACTER,
  COMMENT_MARKERS,
  type CompareOptions,
  type CompareSettings,
  DEL,
  diff,
  EQ,
  headerPlaces,
  INS,
  inSteps,
  lastKept,
  lcs,
  MARKERS,
  MAX_CELLS,
  maxId,
  mergeComments,
  opened,
  RUN_MARKS,
  runMarks,
  type Steps,
  tablesApart,
  WORD,
  withHeaders,
  withoutProtection,
} from "./compare.js";
import { createEditor, type EditorDocument } from "./editor.js";
import { now, propertiesOf, RECORDED, sameProperties, TABLE_RECORDED } from "./track.js";

export interface CombineOptions extends CompareOptions {
  /** Whose formatting change stays where both have one: the first document's by default. */
  formattingFrom?: "original" | "revised";
}

/**
 * One document with the tracked changes of both, each under its author's name and date. `options`
 * are Compare's: `author` is whose what differs untracked is shown as, a setting that is false
 * leaves that part as the original has it.
 */
export function combineDocuments(
  original: EditorDocument,
  revised: EditorDocument,
  options: CombineOptions,
): FoliDocument {
  return atOnce(combining(original, revised, options));
}

/** `combineDocuments` a little at a time, as `compareDocumentsAsync` is to `compareDocuments`. */
export function combineDocumentsAsync(
  original: EditorDocument,
  revised: EditorDocument,
  options: CombineOptions & { signal?: AbortSignal },
): Promise<FoliDocument> {
  return inSteps(combining(original, revised, options), options.signal);
}

type NumberingJSON = FoliDocument["numbering"];
type Change = { id: number; author: string; date?: string | null };
type Revision = { insertion?: Change; deletion?: Change };

/** A part of a text in order: a text, an inline object or a field, a paragraph's end, a block. */
interface Piece {
  readonly kind: "text" | "inline" | "end" | "block";
  /** What tells it from others, its formatting and changes aside; a text's is the text. */
  readonly key: string;
  /** Characters of a text, 1 for the others. */
  readonly size: number;
  /** Not in what the document was before its changes: inserted, or a marker. */
  readonly loose: boolean;
  readonly marker: boolean;
  /** The inline nodes, the paragraph an end is of, or the block. */
  readonly nodes: readonly Node[];
  /** The change it is inserted by. */
  readonly by: Change | null;
}

const children = (node: Node) => Array.from({ length: node.childCount }, (_, i) => node.child(i));
const markOf = (node: Node, type: string) => node.marks.find((m) => m.type.name === type) ?? null;
const revisionOf = (node: Node) => (node.attrs.revision ?? {}) as Revision;
const sameChange = (a: Change | null, b: Change | null) =>
  !!a && !!b && a.author === b.author && (a.date ?? null) === (b.date ?? null);

/** What an inline node is, without its marks and the key of its story. */
function bare(node: Node): unknown {
  const { marks: _, ...rest } = node.toJSON();
  return rest.attrs && typeof rest.attrs.story === "string"
    ? { ...rest, attrs: { ...rest.attrs, story: "" } }
    : rest;
}

/** The pieces of a list of blocks. */
function piecesOf(blocks: readonly Node[], fields: boolean): Piece[] {
  const out: Piece[] = [];
  const inline = (nodes: readonly Node[], key: string, marker = false) => {
    const insertion = markOf(nodes[0] as Node, "insertion");
    const by = (insertion?.attrs as Change | undefined) ?? null;
    out.push({ kind: "inline", key, size: 1, loose: marker || !!by, marker, nodes, by });
  };
  for (const block of blocks) {
    if (!block.isTextblock) {
      const isTable = block.type.name === "table";
      const rows = isTable ? children(block).map((row) => revisionOf(row).insertion) : [];
      const by = (rows.every(Boolean) && rows[0]) || null;
      out.push({
        kind: "block",
        key: isTable
          ? `T${(block.attrs.grid as unknown[]).length}`
          : `b${JSON.stringify(block.toJSON())}`,
        size: 1,
        loose: !!by,
        marker: false,
        nodes: [block],
        by,
      });
      continue;
    }
    let field: Node[] | null = null;
    let depth = 0;
    const closed = (nodes: readonly Node[]) =>
      inline(nodes, fields ? `f${JSON.stringify(nodes.map(bare))}` : "f");
    block.forEach((node) => {
      const name = node.type.name;
      if (!field && name !== "fieldStart") {
        if (node.isText) {
          const by = (markOf(node, "insertion")?.attrs as Change | undefined) ?? null;
          const key = (node as TextNode).text;
          const nodes = [node];
          out.push({ kind: "text", key, size: key.length, loose: !!by, marker: false, nodes, by });
        } else inline([node], `n${JSON.stringify(bare(node))}`, MARKERS.has(name));
        return;
      }
      field ??= [];
      field.push(node);
      if (name === "fieldStart") depth++;
      else if (name === "fieldEnd" && !--depth) {
        closed(field);
        field = null;
      }
    });
    if (field) closed(field);
    const by = revisionOf(block).insertion ?? null;
    out.push({ kind: "end", key: "¶", size: 1, loose: !!by, marker: false, nodes: [block], by });
  }
  return out;
}

/** Part of a text piece. */
const part = (piece: Piece, from: number, to: number): Piece => {
  if (!from && to === piece.size) return piece;
  const key = piece.key.slice(from, to);
  return { ...piece, key, size: key.length, nodes: [(piece.nodes[0] as TextNode).withText(key)] };
};

/** Goes through the pieces of one copy. */
class Reader {
  private at = 0;
  private offset = 0;
  constructor(private readonly pieces: readonly Piece[]) {}
  /** Those not in the text before the changes that stand here. */
  loose(): Piece[] {
    const from = this.at;
    while (!this.offset && this.pieces[this.at]?.loose) this.at++;
    return this.pieces.slice(from, this.at);
  }
  /** What is left of the piece here. */
  get rest(): number {
    return (this.pieces[this.at] as Piece).size - this.offset;
  }
  take(size: number): Piece {
    const piece = this.pieces[this.at] as Piece;
    const taken = part(piece, this.offset, this.offset + size);
    this.offset += size;
    if (this.offset === piece.size) {
      this.at++;
      this.offset = 0;
    }
    return taken;
  }
}

function* combining(
  original: EditorDocument,
  revised: EditorDocument,
  options: CombineOptions,
): Steps<FoliDocument> {
  const on = (setting: keyof CompareSettings) => options.settings?.[setting] !== false;
  const a = opened(createEditor({ document: original, protection: "ignore" }));
  yield;
  const other = createEditor({ document: revised, protection: "ignore" }).getDocument();
  const comments = mergeComments(other.comments, a.doc.comments);
  const adopted = adopt(other, a.doc, comments.ids);
  const b = opened(createEditor({ document: adopted.document, protection: "ignore" }));
  yield;
  const schema = b.node.type.schema;
  const date = options.date ?? now();
  let id = Math.max(maxId(a.doc), maxId(b.doc)) + 1;
  const record = (): Change => ({ id: id++, author: options.author, date });
  /** What differs untracked, side by side, is one change. */
  let label: { kind: keyof Revision; change: Change } | null = null;
  const labelled = (kind: keyof Revision): Change => {
    if (label?.kind !== kind) label = { kind, change: record() };
    return label.change;
  };
  const budget = { cells: BUDGET };
  const level = options.level === "character" ? CHARACTER : WORD;
  const words = (text: string) => {
    const cased = on("case") ? text : text.toLowerCase();
    return on("whiteSpace") ? cased : cased.replace(/\s+/g, " ");
  };
  const anchored = new Set<number>();
  const pairs: [ours: string, theirs: string][] = [];

  /** The words of the text before the changes, whatever pieces they are in, and the other pieces. */
  const unitsOf = (pieces: readonly Piece[], cutBy = level): Units => {
    const units: Units = {
      keys: [],
      sizes: [],
      deleted: new Set(),
      loose: new Map(),
      partly: new Set(),
      from: [],
    };
    const { keys, sizes, deleted, loose, partly, from } = units;
    // A run of text, and its pieces by where they start in it.
    let text = "";
    let run: { at: number; piece: Piece; index: number }[] = [];
    const flush = () => {
      let next = 0;
      for (const word of text.matchAll(cutBy)) {
        const [start, end] = [word.index, word.index + word[0].length];
        const unit = keys.length;
        let gone = 0;
        // From the piece the word starts in, if it started before it.
        while (next && (run[next - 1] as { at: number }).at === start) next--;
        for (let k = next; k < run.length && (run[k] as { at: number }).at < end; k++) {
          const { at, piece } = run[k] as (typeof run)[number];
          if (piece.loose) {
            if (at === start) {
              loose.set(unit, (loose.get(unit) ?? "") + looseText(piece));
              partly.add(unit - 1);
            }
            if (at >= start) partly.add(unit);
            continue;
          }
          if (at + piece.size <= start) continue;
          if (at <= start) from[unit] = [(run[k] as { index: number }).index, start - at];
          if (isDeleted(piece)) gone += Math.min(end, at + piece.size) - Math.max(start, at);
        }
        if (gone) deleted.add(unit);
        if (gone && gone < end - start) partly.add(unit);
        keys.push(`t${words(word[0])}`);
        sizes.push(word[0].length);
        // The next word may start in the same piece.
        while (next < run.length) {
          const { at, piece } = run[next] as (typeof run)[number];
          if (piece.loose ? at >= end : at + piece.size > end) break;
          next++;
        }
      }
      // What is loose after the last word stands before what follows.
      const after = run.filter(({ at, piece }) => piece.loose && at === text.length);
      if (after.length) {
        loose.set(keys.length, after.map(({ piece }) => looseText(piece)).join(""));
        partly.add(keys.length - 1);
      }
      text = "";
      run = [];
    };
    for (const [index, piece] of pieces.entries()) {
      if (piece.loose || piece.kind === "text") {
        run.push({ at: text.length, piece, index });
        if (!piece.loose) text += piece.key;
        continue;
      }
      flush();
      if (isDeleted(piece)) deleted.add(keys.length);
      from[keys.length] = [index, 0];
      keys.push(piece.key);
      sizes.push(1);
    }
    flush();
    return units;
  };
  const looseText = (piece: Piece) => (piece.kind === "text" ? words(piece.key) : piece.key);

  /** The pieces of some units, with what is loose before and after them. */
  const within = (pieces: readonly Piece[], units: Units, first: number, last: number): Piece[] => {
    let [index, offset] = units.from[first] as [number, number];
    const out: Piece[] = [];
    let size = 0;
    for (let k = first; k < last; k++) size += units.sizes[k] as number;
    if (!offset) while (pieces[index - 1]?.loose) index--;
    for (; size && pieces[index]; index++) {
      const piece = pieces[index] as Piece;
      if (piece.loose) {
        out.push(piece);
        continue;
      }
      const taken = Math.min(size, piece.size - offset);
      out.push(part(piece, offset, offset + taken));
      size -= taken;
      // The piece goes on past them.
      if (!size && offset + taken < piece.size) return out;
      offset = 0;
    }
    while (pieces[index]?.loose) out.push(pieces[index++] as Piece);
    return out;
  };

  /**
   * What the copies share and what only one has, in characters: `[op, of the first, of the second]`.
   * By words; by characters where the tracked changes of one copy, which the other has accepted,
   * go through words and are all there is.
   */
  const shares = (p: readonly Piece[], q: readonly Piece[]): [number, number, number][] => {
    const [m, n] = [unitsOf(p), unitsOf(q)];
    const ops = explained(diff(m.keys, n.keys, budget), m, n);
    const out: [number, number, number][] = [];
    const add = (list: typeof ops, x: Units, y: Units) => {
      for (const [op, i, j] of list)
        out.push([
          op,
          op === INS ? 0 : (x.sizes[i] as number),
          op === DEL ? 0 : (y.sizes[j] as number),
        ]);
    };
    const isGap = (k: number) =>
      !/[\p{L}\p{N}]/u.test(textOf(m.keys[(ops[k] as number[])[1] as number] as string));
    for (let from = 0; from < ops.length; from++) {
      if (ops[from]?.[0] === EQ) {
        add([ops[from] as (typeof ops)[number]], m, n);
        continue;
      }
      // The ends of this difference, and of the next ones with no word between.
      const ends: number[] = [];
      for (let to = from; ops[to] && ends.length < MAX_MET; to++) {
        if (ops[to]?.[0] === EQ) {
          if (!isGap(to)) break;
        } else if (!ops[to + 1] || ops[to + 1]?.[0] === EQ) ends.push(to + 1);
      }
      const first = ends[0] as number;
      // A word put in place of another, the space after it with it.
      if (ops[first]?.[0] === EQ && isGap(first)) {
        const whole = replaced(ops.slice(from, first + 1), m, n);
        if (whole) {
          add(whole, m, n);
          from = first;
          continue;
        }
      }
      let found = 0;
      for (let end = ends.pop(); end && !found; end = ends.pop()) {
        const region = ops.slice(from, end);
        const mine = region.filter(([op]) => op !== INS).map(([, i]) => i);
        const its = region.filter(([op]) => op !== DEL).map(([, , j]) => j);
        if (!mine.length || !its.length) continue;
        if (!mine.some((u) => m.partly.has(u)) && !its.some((u) => n.partly.has(u))) continue;
        const x = unitsOf(within(p, m, mine[0] as number, (mine.at(-1) as number) + 1), CHARACTER);
        const y = unitsOf(within(q, n, its[0] as number, (its.at(-1) as number) + 1), CHARACTER);
        const fine = explained(diff(x.keys, y.keys, budget), x, y);
        // Only where the changes say it all: words that differ are not taken apart.
        if (!allExplained(fine, x, y)) continue;
        add(fine, x, y);
        found = end;
      }
      if (!found) add(ops.slice(from, first), m, n);
      from = (found || first) - 1;
    }
    return out;
  };

  /** Which formatting change stays, and the formatting with it: the second copy's, or ours. */
  const theirs = (ours: Change | null, other_: Change | null) =>
    !!other_ && (!ours || (options.formattingFrom === "revised" && !sameChange(ours, other_)));

  /** One inline node of both. */
  const inlinePair = (x: Node, y: Node): Node => {
    const [fx, fy] = [markOf(x, "formatChange"), markOf(y, "formatChange")];
    const isFormat = (m: Mark) => RUN_MARKS.has(m.type.name) || m.type.name === "formatChange";
    let format = x.marks.filter(isFormat);
    if (theirs(fx?.attrs as Change | null, fy?.attrs as Change | null))
      format = y.marks.filter(isFormat);
    else if (!fx && !fy && on("formatting") && runMarks(x) !== runMarks(y))
      format = [
        ...y.marks.filter(isFormat),
        schema.mark("formatChange", { ...record(), previous: JSON.parse(runMarks(x)) }),
      ];
    const insertion = markOf(x, "insertion");
    // Pending in one and accepted in the other: still pending.
    const inserted = insertion ?? markOf(y, "insertion");
    const deleted = markOf(x, "deletion") ?? markOf(y, "deletion");
    const rest = x.marks.filter(
      (m) => !isFormat(m) && m.type.name !== "insertion" && m.type.name !== "deletion",
    );
    return x.mark(
      [...rest, ...format, inserted, deleted].reduce<readonly Mark[]>(
        (set, mark) => (mark ? mark.addToSet(set) : set),
        Marks.none,
      ),
    );
  };
  const revisionPair = (x: Node, y: Node): Revision | null => {
    const insertion = revisionOf(x).insertion ?? revisionOf(y).insertion;
    const deletion = revisionOf(x).deletion ?? revisionOf(y).deletion;
    return insertion || deletion
      ? { ...(insertion ? { insertion } : {}), ...(deletion ? { deletion } : {}) }
      : null;
  };
  /** The attributes of a paragraph, a table, a row or a cell of both. */
  const attrsPair = (x: Node, y: Node, keys: readonly string[]): Attrs => {
    const [fx, fy] = [x.attrs.formatChange, y.attrs.formatChange] as (Change | null)[];
    const attrs: Record<string, unknown> = { ...x.attrs };
    if (theirs(fx ?? null, fy ?? null)) {
      for (const key of keys) attrs[key] = y.attrs[key] ?? null;
      attrs.formatChange = fy;
    } else if (
      !fx &&
      !fy &&
      x.isTextblock &&
      on("formatting") &&
      !sameProperties(x.attrs, y.attrs)
    ) {
      for (const key of keys) attrs[key] = y.attrs[key] ?? null;
      attrs.formatChange = { ...record(), previous: propertiesOf(x.attrs) };
    }
    if ("revision" in attrs) attrs.revision = revisionPair(x, y);
    return attrs;
  };

  /** What only the second copy has, in this document: no control, section or bookmark of its own. */
  const ownless = (node: Node): Node[] => {
    if (COMMENT_MARKERS.has(node.type.name)) {
      const comment = node.attrs.id as number;
      if (!on("comments") || !comments.isAdded(comment)) return [];
      anchored.add(comment);
      return [node];
    }
    if (MARKERS.has(node.type.name)) return [];
    if (node.isInline) return [node];
    const attrs: Record<string, unknown> = { ...node.attrs };
    for (const key of ["controls", "section"]) if (key in attrs) attrs[key] = null;
    return [node.type.create(attrs, children(node).flatMap(ownless), node.marks)];
  };
  /** An untracked text, object, paragraph or table of one copy, as a change. */
  const asChange = (node: Node, kind: keyof Revision): Node => {
    const change = labelled(kind);
    if (node.isInline)
      return MARKERS.has(node.type.name) || markOf(node, "insertion") || markOf(node, kind)
        ? node
        : node.mark(schema.mark(kind, change).addToSet(node.marks));
    const revision = revisionOf(node);
    const recorded =
      "revision" in node.attrs && !revision.insertion && !revision[kind]
        ? { ...node.attrs, revision: { ...revision, [kind]: change } }
        : node.attrs;
    // A deleted row's text is not marked itself.
    if (node.type.name === "tableRow" && kind === "deletion")
      return node.type.create(recorded, node.content, node.marks);
    return node.type.create(
      recorded,
      children(node).map((child) => asChange(child, kind)),
      node.marks,
    );
  };
  const isDeleted = (piece: Piece) => {
    const node = piece.nodes[0] as Node;
    if (piece.kind === "end") return !!revisionOf(node).deletion;
    if (piece.kind === "block")
      return children(node).every((row) => "revision" in row.attrs && revisionOf(row).deletion);
    return !!markOf(node, "deletion");
  };

  /** The blocks of both copies' text in one place. */
  const blocks = function* (x: readonly Node[], y: readonly Node[]): Steps<Node[]> {
    const out: Node[] = [];
    let line: Node[] = [];
    const end = (paragraph: Node, attrs: Attrs) => {
      out.push(paragraph.type.create(attrs, line, paragraph.marks));
      line = [];
    };
    const block = (node: Node) => {
      // A table stands between paragraphs: what was not ended yet is one of its own.
      if (line.length)
        end(schema.nodes.paragraph?.create() as Node, { revision: { insertion: record() } });
      out.push(node);
    };
    /** A piece only one copy has. */
    const only = (piece: Piece, side: "a" | "b") => {
      const given = piece.nodes[0] as Node;
      let { nodes } = piece;
      if (side === "b" && piece.kind !== "end") nodes = nodes.flatMap(ownless);
      // A deletion the other copy has accepted is still pending, as an insertion is.
      if (piece.loose || isDeleted(piece)) label = null;
      else if (piece.kind !== "end")
        nodes = nodes.map((node) => asChange(node, side === "a" ? "deletion" : "insertion"));
      if (piece.kind === "end") {
        const attrs: Record<string, unknown> = { ...given.attrs };
        if (side === "b") attrs.controls = attrs.section = null;
        if (!piece.loose && !isDeleted(piece)) {
          const kind = side === "a" ? "deletion" : "insertion";
          attrs.revision = { ...revisionOf(given), [kind]: labelled(kind) };
        }
        end(given, attrs);
      } else if (piece.kind === "block") nodes.forEach(block);
      else line.push(...nodes);
    };
    const pair = function* (p: Piece, q: Piece): Steps<void> {
      label = null;
      const [u, v] = [p.nodes[0] as Node, q.nodes[0] as Node];
      if (p.kind === "end") end(u, attrsPair(u, v, RECORDED));
      else if (p.kind === "block")
        block(u.type.name === "table" && on("tables") ? yield* table(u, v) : u);
      else if (p.marker) line.push(...p.nodes);
      else
        for (const [k, node] of p.nodes.entries()) {
          const same = p.nodes.length === q.nodes.length ? (q.nodes[k] as Node) : v;
          if (typeof node.attrs.story === "string" && typeof same.attrs.story === "string")
            pairs.push([node.attrs.story, same.attrs.story]);
          line.push(inlinePair(node, same));
        }
    };

    /** What stands in one place in the two copies, beside the text they share. */
    let ours: Piece[] = [];
    let others: Piece[] = [];
    const gap = function* (): Steps<void> {
      const p = joined(ours).flatMap(cut);
      const q = joined(others).flatMap(cut);
      ours = [];
      others = [];
      // One insertion both have (made before the copies were).
      const shared = (i: number, j: number) => {
        const [s, t] = [p[i] as Piece, q[j] as Piece];
        return (
          s.key === t.key && s.kind === t.kind && (s.marker ? t.marker : sameChange(s.by, t.by))
        );
      };
      const fits = p.length * q.length <= Math.min(MAX_CELLS, budget.cells);
      if (fits) budget.cells -= p.length * q.length;
      const ops = fits
        ? lcs(p.length, q.length, shared)
        : [...p.map((_, i) => [DEL, i, -1]), ...q.map((_, j) => [INS, -1, j])];
      let dels: Piece[] = [];
      let inss: Piece[] = [];
      for (const [op, i, j] of ops) {
        if (op === DEL) dels.push(p[i as number] as Piece);
        else if (op === INS) inss.push(q[j as number] as Piece);
        else {
          yield* apart(dels, inss);
          dels = [];
          inss = [];
          yield* pair(p[i as number] as Piece, q[j as number] as Piece);
        }
      }
      yield* apart(dels, inss);
    };
    /** The same, sharing no insertion: one pending here and accepted there is one all the same. */
    const apart = function* (p: readonly Piece[], q: readonly Piece[]): Steps<void> {
      let [i, j] = [0, 0];
      for (;;) {
        const met = meeting(p, q, i, j);
        if (!met) break;
        for (; i < met.i; i++) only(p[i] as Piece, "a");
        for (; j < met.j; j++) only(q[j] as Piece, "b");
        for (let k = 0; k < met.length; k++) yield* pair(p[i++] as Piece, q[j++] as Piece);
      }
      for (; i < p.length; i++) only(p[i] as Piece, "a");
      for (; j < q.length; j++) only(q[j] as Piece, "b");
    };

    const [p, q] = [piecesOf(x, on("fields")), piecesOf(y, on("fields"))];
    const [left, right] = [new Reader(p), new Reader(q)];
    let steps = 0;
    for (const [op, first, second] of shares(p, q)) {
      if (!(++steps & 1023)) yield;
      let [r, s] = [first, second];
      if (op !== EQ) {
        while (r) {
          ours.push(...left.loose());
          const size = Math.min(r, left.rest);
          ours.push(left.take(size));
          r -= size;
        }
        while (s) {
          others.push(...right.loose());
          const size = Math.min(s, right.rest);
          others.push(right.take(size));
          s -= size;
        }
        continue;
      }
      while (r || s) {
        if (r) ours.push(...left.loose());
        if (s) others.push(...right.loose());
        if (ours.length || others.length) yield* gap();
        if (r && s) {
          const size = Math.min(r, s, left.rest, right.rest);
          yield* pair(left.take(size), right.take(size));
          r -= size;
          s -= size;
        } else if (r) {
          // Spaces not compared: the first copy's.
          const size = Math.min(r, left.rest);
          line.push(...left.take(size).nodes);
          r -= size;
        } else {
          const size = Math.min(s, right.rest);
          right.take(size);
          s -= size;
        }
      }
    }
    ours.push(...left.loose());
    others.push(...right.loose());
    if (ours.length || others.length) yield* gap();
    return tablesApart(out, record);
  };

  /** A table of both, of as many columns: row by row. */
  const table = function* (t: Node, u: Node): Steps<Node> {
    const [x, y] = [children(t), children(u)];
    const isLoose = (row: Node) => !!revisionOf(row).insertion;
    const [p, q] = [x.filter((r) => !isLoose(r)), y.filter((r) => !isLoose(r))];
    const keyOf = (row: Node) => `${row.childCount} ${textBefore(row)}`;
    const rows: Node[] = [];
    const pair = function* (r: Node, s: Node): Steps<void> {
      label = null;
      const cells: Node[] = [];
      for (const [c, cell] of children(r).entries()) {
        const same = s.child(c);
        cells.push(
          cell.type.create(
            attrsPair(cell, same, TABLE_RECORDED.tableCell as readonly string[]),
            yield* blocks(children(cell), children(same)),
            cell.marks,
          ),
        );
      }
      const attrs = attrsPair(r, s, TABLE_RECORDED.tableRow as readonly string[]);
      rows.push(r.type.create(attrs, cells, r.marks));
    };
    let [i, j] = [0, 0];
    /** The rows each has inserted here. */
    const loose = function* (): Steps<void> {
      const from = i;
      while (x[i] && isLoose(x[i] as Node)) i++;
      const mine = x.slice(from, i);
      for (; y[j] && isLoose(y[j] as Node); j++) {
        const row = y[j] as Node;
        const k = mine.findIndex(
          (r) =>
            sameChange(revisionOf(r).insertion ?? null, revisionOf(row).insertion ?? null) &&
            r.childCount === row.childCount &&
            r.textContent === row.textContent,
        );
        if (k < 0) {
          label = null;
          rows.push(...ownless(row));
          continue;
        }
        rows.push(...mine.splice(0, k));
        yield* pair(mine.shift() as Node, row);
      }
      rows.push(...mine);
    };
    let dels: Node[] = [];
    let inss: Node[] = [];
    const flush = function* (): Steps<void> {
      // Those not deleted in either copy, where there are as many: the same rows, changed.
      const isGone = (row: Node) => !!revisionOf(row).deletion;
      const mine = dels.filter((row) => !isGone(row));
      const its = inss.filter((row) => !isGone(row));
      const alike =
        mine.length === its.length &&
        mine.every((row, k) => row.childCount === (its[k] as Node).childCount);
      for (const row of dels) {
        if (isGone(row)) rows.push(row);
        else if (alike) yield* pair(row, its.shift() as Node);
        else rows.push(asChange(row, "deletion"));
      }
      for (const row of inss)
        if (isGone(row) || !alike)
          for (const own of ownless(row)) rows.push(isGone(row) ? own : asChange(own, "insertion"));
      dels = [];
      inss = [];
    };
    for (const [op] of diff(p.map(keyOf), q.map(keyOf), budget)) {
      if (op === EQ) yield* flush();
      yield* loose();
      if (op === DEL) dels.push(x[i++] as Node);
      else if (op === INS) inss.push(y[j++] as Node);
      else yield* pair(x[i++] as Node, y[j++] as Node);
    }
    yield* flush();
    yield* loose();
    return t.type.create(attrsPair(t, u, TABLE_RECORDED.table as readonly string[]), rows, t.marks);
  };

  const body = schema.topNodeType.create(null, yield* blocks(children(a.node), children(b.node)));
  const stories: Record<string, StoryJSON> = { ...a.doc.stories };
  const added: {
    section: number;
    side: "header" | "footer";
    variant: "default" | "first" | "even";
    id: string;
  }[] = [];
  if (on("headers"))
    for (const { section, side, variant, ours, theirs: id_ } of headerPlaces(
      a.sections,
      b.sections,
    )) {
      if (!id_) continue;
      if (ours) pairs.push([ours, id_]);
      else if (section < a.sections.length) added.push({ section, side, variant, id: id_ });
    }
  const done = new Set<string>();
  for (let next = pairs.pop(); next; next = pairs.pop()) {
    const [ours, id_] = next;
    const [x, y] = [a.stories.get(ours), b.stories.get(id_)];
    // shortcut: a header both show, that the second has for two sections, is combined with the
    // first of them met; the other's changes are left out.
    if (!x || !y || done.has(ours)) continue;
    const part_ = { header: "headers", footer: "headers", textBox: "textBoxes" } as const;
    if (!on(x.kind in part_ ? part_[x.kind as keyof typeof part_] : "notes")) continue;
    done.add(ours);
    const content = yield* blocks(children(x.doc), children(y.doc));
    stories[ours] = {
      ...(a.doc.stories?.[ours] as StoryJSON),
      content: schema.topNodeType.create(null, content).toJSON(),
    };
  }
  for (const { id: id_ } of added) {
    const story = b.stories.get(id_);
    label = null;
    const content = lastKept(yield* blocks([], children((story as { doc: Node }).doc)));
    stories[id_] = {
      ...(b.doc.stories?.[id_] as StoryJSON),
      content: schema.topNodeType.create(null, content).toJSON(),
    };
  }
  const content = body.toJSON();
  // What the second copy's content refers to, and its stories' in turn.
  const resources: Record<string, ResourceJSON> = { ...a.doc.resources };
  const lists = new Set<number>();
  const seek = (value: unknown): void => {
    if (!value || typeof value !== "object") return;
    const { story, resource, numbering } = value as Record<string, unknown>;
    const theirStory = typeof story === "string" && b.doc.stories?.[story];
    if (theirStory && !stories[story as string]) {
      stories[story as string] = theirStory;
      seek(theirStory.content);
    }
    const theirResource = typeof resource === "string" && b.doc.resources?.[resource];
    if (theirResource) resources[resource as string] ??= theirResource;
    const list = (numbering as { id?: unknown } | null)?.id;
    if (typeof list === "number") lists.add(list);
    Object.values(value).forEach(seek);
  };
  seek([content, ...Object.values(stories).map((story) => story.content)]);
  const known = new Set(a.doc.styles.map((style) => style.id));
  const styles = adopted.document.styles.filter((style) => !known.has(style.id));
  seek(styles);
  const controls = withoutProtection(a.doc.controls);
  const { controls: _, ...envelope } = a.doc;
  return parseDocument({
    ...envelope,
    ...withHeaders(content, a.doc.section, added),
    schemaVersion: SCHEMA_VERSION,
    styles: [...a.doc.styles, ...styles],
    numbering: withLists(a.doc.numbering, adopted.document.numbering, lists),
    comments: [...a.doc.comments, ...comments.kept(anchored)],
    ...(controls ? { controls } : {}),
    ...(Object.keys(resources).length ? { resources } : {}),
    ...(Object.keys(stories).length ? { stories } : {}),
  });
}

/** The text before the changes, in the units two copies are compared by. */
interface Units {
  readonly keys: string[];
  readonly sizes: number[];
  /** Those a tracked deletion touches. */
  readonly deleted: Set<number>;
  /** What is inserted before each. */
  readonly loose: Map<number, string>;
  /** Those a deletion or an insertion goes through, or touches. */
  readonly partly: Set<number>;
  /** The piece each starts in, and where in it. */
  readonly from: [piece: number, offset: number][];
}

/**
 * Differences and what follows them as one deletion and one insertion, when that is what a copy has
 * tracked and the other accepted.
 */
function replaced(
  ops: ReturnType<typeof diff>,
  a: Units,
  b: Units,
): ReturnType<typeof diff> | null {
  const mine = ops.filter(([op]) => op !== INS).map(([, i]) => i);
  const its = ops.filter(([op]) => op !== DEL).map(([, , j]) => j);
  const explains = (x: Units, gone: readonly number[], y: Units, put: readonly number[]) => {
    const text = put.map((unit) => textOf(y.keys[unit] as string)).join("");
    const [before, after] = [gone[0] as number, (gone.at(-1) as number) + 1];
    return (
      gone.every((unit) => x.deleted.has(unit)) &&
      (x.loose.get(before) === text || x.loose.get(after) === text)
    );
  };
  return explains(a, mine, b, its) || explains(b, its, a, mine)
    ? [
        ...mine.map((i): [number, number, number] => [DEL, i, -1]),
        ...its.map((j): [number, number, number] => [INS, -1, j]),
      ]
    : null;
}

/** Whether each difference is what one copy has deleted or inserted and the other has accepted. */
function allExplained(ops: ReturnType<typeof diff>, a: Units, b: Units): boolean {
  let place = [0, 0];
  for (let from = 0; from < ops.length; ) {
    const [op, i, j] = ops[from] as [number, number, number];
    if (op === EQ) {
      place = [i + 1, j + 1];
      from++;
      continue;
    }
    const [own, other] = op === DEL ? [a, b] : [b, a];
    const at = op === DEL ? i : j;
    let size = 0;
    while (ops[from + size]?.[0] === op) size++;
    const units = Array.from({ length: size }, (_, k) => at + k);
    const text = units.map((unit) => textOf(own.keys[unit] as string)).join("");
    const inserted = other.loose.get(place[op === DEL ? 1 : 0] as number) === text;
    if (!inserted && !units.every((unit) => own.deleted.has(unit))) return false;
    place[op === DEL ? 0 : 1] = at + size;
    from += size;
  }
  return true;
}
const textOf = (key: string) => (key[0] === "t" ? key.slice(1) : key);

/** Differences beside each other tried as one. */
const MAX_MET = 6;
/** As far as a difference is moved to where it is explained. */
const MAX_SLIDE = 64;

/**
 * The same differences where the changes of the copies explain them: in "a b b" and "a b" either
 * "b" can be the one that is gone, and it is the one a copy has deleted (or inserted).
 */
function explained(ops: ReturnType<typeof diff>, a: Units, b: Units): ReturnType<typeof diff> {
  for (let from = 0; from < ops.length; from++) {
    const op = (ops[from] as [number, number, number])[0];
    if (op === EQ) continue;
    let to = from;
    while (ops[to] && ops[to]?.[0] === op) to++;
    const before = from ? ops[from - 1] : undefined;
    if ((ops[to] && ops[to]?.[0] !== EQ) || (before && before[0] !== EQ)) {
      while (ops[to] && ops[to]?.[0] !== EQ) to++;
      from = to;
      continue;
    }
    const side = op === DEL ? 1 : 2;
    const [own, other] = op === DEL ? [a, b] : [b, a];
    const size = to - from;
    const start = (ops[from] as number[])[side] as number;
    /** The other copy's place the difference is at, when it starts at `start + shift`. */
    const place = (before ? (before[3 - side] as number) : -1) + 1;
    const score = (shift: number) => {
      let text = "";
      let gone = 0;
      for (let k = 0; k < size; k++) {
        text += textOf(own.keys[start + shift + k] as string);
        if (own.deleted.has(start + shift + k)) gone++;
      }
      return other.loose.get(place + shift) === text ? size + 1 : gone;
    };
    let best = { shift: 0, score: score(0) };
    const consider = (shift: number) => {
      const found = score(shift);
      if (found > best.score) best = { shift, score: found };
    };
    for (let s = 1; s <= MAX_SLIDE && ops[to + s - 1]?.[0] === EQ; s++) {
      if (own.keys[start + s - 1] !== own.keys[start + s - 1 + size]) break;
      consider(s);
    }
    for (let s = 1; s <= MAX_SLIDE && ops[from - s]?.[0] === EQ; s++) {
      if (own.keys[start - s] !== own.keys[start - s + size]) break;
      consider(-s);
    }
    const { shift } = best;
    if (shift) {
      const [low, high] = [Math.min(from, from + shift), Math.max(to, to + shift)];
      let i = start + Math.min(0, shift);
      let j = place + Math.min(0, shift);
      for (let k = low; k < high; k++) {
        const moved = k >= from + shift && k < to + shift;
        const mine = i++;
        const its = moved ? -1 : j++;
        ops[k] = op === DEL ? [moved ? DEL : EQ, mine, its] : [moved ? INS : EQ, its, mine];
      }
    }
    from = Math.max(to, to + shift);
  }
  return ops;
}

/** Texts beside each other that are alike, as one again. */
function joined(pieces: readonly Piece[]): Piece[] {
  const out: Piece[] = [];
  for (const piece of pieces) {
    const last = out.at(-1);
    const [x, y] = [last?.nodes[0] as TextNode, piece.nodes[0] as TextNode];
    if (last?.kind === "text" && piece.kind === "text" && Marks.sameSet(x.marks, y.marks)) {
      const key = last.key + piece.key;
      out[out.length - 1] = { ...last, key, size: key.length, nodes: [x.withText(key)] };
    } else out.push(piece);
  }
  return out;
}

/** A text piece by its words; the others whole. */
const cut = (piece: Piece): Piece[] =>
  piece.kind === "text"
    ? [...piece.key.matchAll(WORD)].map((word) =>
        part(piece, word.index, word.index + word[0].length),
      )
    : [piece];

/** From `i` and `j` on, the first run one copy has inserted that is the other's plain text. */
function meeting(
  p: readonly Piece[],
  q: readonly Piece[],
  i: number,
  j: number,
): { i: number; j: number; length: number } | null {
  const find = (x: readonly Piece[], y: readonly Piece[], i: number, j: number) => {
    for (let from = i; from < x.length; ) {
      const first = x[from] as Piece;
      let to = from + 1;
      if (!first.by) {
        from = to;
        continue;
      }
      while (to < x.length && sameChange((x[to] as Piece).by, first.by)) to++;
      for (let at = j; at + to - from <= y.length; at++) {
        let k = 0;
        while (
          k < to - from &&
          !(y[at + k] as Piece).loose &&
          (x[from + k] as Piece).key === (y[at + k] as Piece).key &&
          (x[from + k] as Piece).kind === (y[at + k] as Piece).kind
        )
          k++;
        if (k === to - from) return { x: from, y: at, length: k };
      }
      from = to;
    }
    return null;
  };
  const ours = find(p, q, i, j);
  const others = find(q, p, j, i);
  if (ours && (!others || ours.x <= others.y)) return { i: ours.x, j: ours.y, length: ours.length };
  return others && { i: others.y, j: others.x, length: others.length };
}

/** What a row said before its changes. */
function textBefore(row: Node): string {
  let text = "";
  row.descendants((node) => {
    if (node.isText) {
      if (!markOf(node, "insertion")) text += (node as TextNode).text;
    } else if (node.isTextblock && !revisionOf(node).insertion) text += "¶";
    return true;
  });
  return text;
}

/**
 * The second copy's document ready to go into the first's: its changes, comments, lists, stories
 * and pictures under ids the first does not have (or the first's own, for what is the same).
 */
function adopt(
  other: FoliDocument,
  into: FoliDocument,
  comments: ReadonlyMap<number, number>,
): { document: FoliDocument } {
  const offset = maxId(into) + 1;
  const stories = new Map<string, string>();
  const used = new Set([...Object.keys(into.stories ?? {}), ...Object.keys(other.stories ?? {})]);
  let free = 1;
  for (const key of Object.keys(other.stories ?? {})) {
    // A note's key is its kind and a number.
    const colon = key.lastIndexOf(":");
    const prefix = colon < 0 ? `${key}~` : key.slice(0, colon + 1);
    while (used.has(`${prefix}${free}`)) free++;
    used.add(`${prefix}${free}`);
    stories.set(key, `${prefix}${free}`);
  }
  const resources = new Map<string, string>();
  for (const [key, resource] of Object.entries(other.resources ?? {})) {
    const ours = into.resources?.[key];
    let to = key;
    for (let n = 1; ours && !deepEqual(ours, resource) && (to === key || into.resources?.[to]); n++)
      to = `${key}~${n}`;
    resources.set(key, to);
  }
  const { lists, numbering } = adoptLists(other.numbering, into.numbering);
  const key = (map: ReadonlyMap<string, string>, name: unknown) =>
    typeof name === "string" ? (map.get(name) ?? name) : name;
  const walk = (value: unknown): unknown => {
    if (Array.isArray(value)) return value.map(walk);
    if (!value || typeof value !== "object") return value;
    const from = value as Record<string, unknown>;
    const to: Record<string, unknown> = {};
    for (const [name, v] of Object.entries(from)) to[name] = walk(v);
    if (typeof from.id === "number" && typeof from.author === "string") {
      to.id = from.id + offset;
      if (typeof from.move === "string") to.move = `${from.move}~${offset}`;
    }
    if ("story" in from) to.story = key(stories, from.story);
    if ("resource" in from) to.resource = key(resources, from.resource);
    const list = from.numbering as { id?: unknown } | null | undefined;
    if (list && typeof list.id === "number")
      to.numbering = { ...list, id: lists.get(list.id) ?? list.id };
    if (typeof from.type === "string" && COMMENT_MARKERS.has(from.type)) {
      const attrs = from.attrs as { id: number };
      to.attrs = { ...attrs, id: comments.get(attrs.id) ?? attrs.id };
    }
    for (const side of ["headers", "footers"] as const)
      if (from[side] && typeof from[side] === "object")
        to[side] = Object.fromEntries(
          Object.entries(from[side]).map(([variant, name]) => [variant, key(stories, name)]),
        );
    return to;
  };
  return {
    document: {
      ...other,
      content: walk(other.content) as NodeJSON,
      section: walk(other.section) as FoliDocument["section"],
      styles: walk(other.styles) as FoliDocument["styles"],
      numbering,
      comments: other.comments.map((comment) => ({
        ...comment,
        id: comments.get(comment.id) as number,
        ...(comment.parent === undefined
          ? {}
          : { parent: comments.get(comment.parent) ?? comment.parent }),
      })),
      ...(other.stories
        ? {
            stories: Object.fromEntries(
              // Without the start tag it was read from: a note's has its number.
              Object.entries(other.stories).map(([name, { ext: _, ...story }]) => [
                stories.get(name) as string,
                { ...story, content: walk(story.content) as NodeJSON },
              ]),
            ),
          }
        : {}),
      ...(other.resources
        ? {
            resources: Object.fromEntries(
              Object.entries(other.resources).map(([name, r]) => [
                resources.get(name) as string,
                r,
              ]),
            ),
          }
        : {}),
    },
  };
}

/** The second copy's lists under ids of their own, or the first's where they are the same. */
function adoptLists(other: NumberingJSON, into: NumberingJSON) {
  const lists = new Map<number, number>();
  const definitions = new Map<number, number>();
  const ours = {
    abstracts: new Map(into.abstracts.map((a) => [a.id, a])),
    instances: new Map(into.instances.map((n) => [n.id, n])),
  };
  const last = (list: readonly { id: number }[]) =>
    list.reduce((max, { id }) => Math.max(max, id), 0);
  let abstract = Math.max(last(into.abstracts), last(other.abstracts)) + 1;
  let instance = Math.max(last(into.instances), last(other.instances)) + 1;
  for (const a of other.abstracts) {
    const same = ours.abstracts.get(a.id);
    definitions.set(a.id, !same || deepEqual(same, a) ? a.id : abstract++);
  }
  const moved = other.instances.map((n) => {
    const next = { ...n, abstract: definitions.get(n.abstract) ?? n.abstract };
    const same = ours.instances.get(n.id);
    const id = !same || deepEqual(same, next) ? n.id : instance++;
    lists.set(n.id, id);
    return { ...next, id };
  });
  const numbering = {
    ...other,
    abstracts: other.abstracts.map((a) => ({ ...a, id: definitions.get(a.id) as number })),
    instances: moved,
  };
  return { lists, numbering };
}

/** The first copy's lists with those of the second that are `used`. */
function withLists(
  into: NumberingJSON,
  other: NumberingJSON,
  used: ReadonlySet<number>,
): NumberingJSON {
  const known = new Set(into.instances.map((n) => n.id));
  const instances = other.instances.filter((n) => used.has(n.id) && !known.has(n.id));
  const defined = new Set(into.abstracts.map((a) => a.id));
  const wanted = new Set(instances.map((n) => n.abstract));
  const abstracts = other.abstracts.filter((a) => wanted.has(a.id) && !defined.has(a.id));
  return instances.length
    ? {
        ...into,
        abstracts: [...into.abstracts, ...abstracts],
        instances: [...into.instances, ...instances],
      }
    : into;
}
