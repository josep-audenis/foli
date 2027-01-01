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
  /** An insertion both copies have, and this part of it the first alone: the second took it out. */
  readonly gone?: boolean;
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

/** What a field was before its changes: without its markers, however its text is cut. */
function fieldBefore(nodes: readonly Node[]): string {
  const parts: unknown[] = [];
  let text = "";
  for (const node of nodes) {
    if (MARKERS.has(node.type.name) || markOf(node, "insertion")) continue;
    if (node.isText) {
      text += (node as TextNode).text;
      continue;
    }
    parts.push(text, bare(node));
    text = "";
  }
  return `f${JSON.stringify([...parts, text])}`;
}

/** Whether someone has split a paragraph in a field of it: it is then no one piece. */
function cutsField(block: Node): boolean {
  if (!block.isTextblock || !revisionOf(block).insertion) return false;
  let depth = 0;
  block.forEach((node) => {
    if (node.type.name === "fieldStart") depth++;
    else if (node.type.name === "fieldEnd") depth--;
  });
  return depth > 0;
}

/** The pieces of a list of blocks; with `inside` a field's own content, piece by piece. */
function piecesOf(blocks: readonly Node[], fields: boolean, inside = false): Piece[] {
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
    const closed = (nodes: readonly Node[]) => inline(nodes, fields ? fieldBefore(nodes) : "f");
    block.forEach((node) => {
      const name = node.type.name;
      if (inside || (!field && name !== "fieldStart")) {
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
  constructor(
    private readonly pieces: readonly Piece[],
    private readonly isLoose: (piece: Piece) => boolean,
  ) {}
  /** Those not compared that stand here. */
  loose(): Piece[] {
    const from = this.at;
    while (
      !this.offset &&
      this.at < this.pieces.length &&
      this.isLoose(this.pieces[this.at] as Piece)
    )
      this.at++;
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
  const unitsOf = (pieces: readonly Piece[]): Units => {
    const units: Units = { keys: [], sizes: [] };
    let text = "";
    const flush = () => {
      for (const [word] of text.matchAll(level)) {
        units.keys.push(`t${words(word)}`);
        units.sizes.push(word.length);
      }
      text = "";
    };
    for (const piece of pieces) {
      if (piece.loose) continue;
      if (piece.kind === "text") {
        text += piece.key;
        continue;
      }
      flush();
      units.keys.push(piece.key);
      units.sizes.push(1);
    }
    flush();
    return units;
  };
  /** What the texts before the changes share, by words: `[op, of the first, of the second]`. */
  const shares = (p: readonly Piece[], q: readonly Piece[]): Found["list"] => {
    const [x, y] = [unitsOf(p), unitsOf(q)];
    const isSpace = (key: string) => key === "t " || key === TAB;
    return diff(x.keys, y.keys, budget).map(([op, i, j]) => {
      // Spaces not compared are as the first copy has them.
      const key = (op === INS ? y.keys[j] : x.keys[i]) as string;
      return [
        !on("whiteSpace") && isSpace(key) ? EQ : op,
        op === INS ? 0 : (x.sizes[i] as number),
        op === DEL ? 0 : (y.sizes[j] as number),
      ];
    });
  };

  /** Which formatting change stays, and the formatting with it: the second copy's, or ours. */
  const theirs = (ours: Change | null, other_: Change | null, isSame: boolean) =>
    !!other_ &&
    (!ours || (options.formattingFrom === "revised" && !(isSame && sameChange(ours, other_))));

  /** One inline node of both. */
  const inlinePair = (x: Node, y: Node): Node => {
    const [fx, fy] = [markOf(x, "formatChange"), markOf(y, "formatChange")];
    const isFormat = (m: Mark) => RUN_MARKS.has(m.type.name) || m.type.name === "formatChange";
    let format = x.marks.filter(isFormat);
    // What is formatted further while its change is pending stays that change, in one copy alone.
    const isSame = runMarks(x) === runMarks(y);
    if (theirs(fx?.attrs as Change | null, fy?.attrs as Change | null, isSame))
      format = y.marks.filter(isFormat);
    else if (!fx && !fy && on("formatting") && !isSame)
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
    const isSame = keys.every((key) => deepEqual(x.attrs[key] ?? null, y.attrs[key] ?? null));
    if (theirs(fx ?? null, fy ?? null, isSame)) {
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
  const isDeleted = (piece: Piece) => !!deletionOf(piece);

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
    /** The changes of the first copy where the two are being compared. */
    let known: ReadonlySet<string | null> = new Set();
    /** Those both have there: neither copy has accepted them. */
    let both: ReadonlySet<string | null> = new Set();
    /** A piece only one copy has. */
    const only = (piece: Piece, side: "a" | "b") => {
      const given = piece.nodes[0] as Node;
      let { nodes } = piece;
      if (side === "b" && piece.kind !== "end") nodes = nodes.flatMap(ownless);
      // A deletion the other copy has accepted is still pending, as an insertion is; not one the
      // other has too, whose text was then put in beside it.
      const isKnown = side === "b" && !piece.by && !piece.marker && known.has(ownChange(piece));
      const pending = !isKnown && ((piece.by && !piece.gone) || piece.marker || isDeleted(piece));
      const kind = side === "a" ? "deletion" : "insertion";
      if (pending) label = null;
      if (piece.kind === "end") {
        const attrs: Record<string, unknown> = { ...given.attrs };
        if (side === "b") attrs.controls = attrs.section = null;
        if (!pending) attrs.revision = { ...revisionOf(given), [kind]: labelled(kind) };
        end(given, attrs);
        return;
      }
      if (piece.gone && piece.kind !== "block" && !isDeleted(piece))
        nodes = nodes.map((node) =>
          node.mark(schema.mark(kind, labelled(kind)).addToSet(node.marks)),
        );
      else if (!pending) nodes = nodes.map((node) => asChange(node, kind));
      if (piece.kind === "block") nodes.forEach(block);
      else line.push(...nodes);
    };
    const pair = function* (p: Piece, q: Piece): Steps<void> {
      label = null;
      const [u, v] = [p.nodes[0] as Node, q.nodes[0] as Node];
      if (p.kind === "end") end(u, attrsPair(u, v, RECORDED));
      else if (p.kind === "block")
        block(u.type.name === "table" && on("tables") ? yield* table(u, v) : u);
      else if (p.marker) line.push(...p.nodes);
      else if (p.nodes.length + q.nodes.length > 2 && on("fields"))
        // A field: what each has changed in it.
        yield* merge(inField(p), inField(q));
      else
        for (const [k, node] of p.nodes.entries()) {
          const same = p.nodes.length === q.nodes.length ? (q.nodes[k] as Node) : v;
          if (typeof node.attrs.story === "string" && typeof same.attrs.story === "string")
            pairs.push([node.attrs.story, same.attrs.story]);
          line.push(inlinePair(node, same));
        }
    };
    /** What a field holds, without its paragraph's end. */
    const inField = (piece: Piece) =>
      piecesOf([schema.nodes.paragraph?.create(null, piece.nodes) as Node], true, true).slice(
        0,
        -1,
      );

    /**
     * Goes through both as `ops` say, which count what is not loose: what both have as pairs,
     * what stands between two of those to `next`.
     */
    const walk = function* (
      p: readonly Piece[],
      q: readonly Piece[],
      ops: readonly (readonly [op: number, ours: number, theirs: number])[],
      isLoose: readonly [(piece: Piece) => boolean, (piece: Piece) => boolean],
      next: (ours: readonly Piece[], others: readonly Piece[]) => Steps<void>,
    ): Steps<void> {
      const [left, right] = [new Reader(p, isLoose[0]), new Reader(q, isLoose[1])];
      let ours: Piece[] = [];
      let others: Piece[] = [];
      const gap = function* (): Steps<void> {
        if (!ours.length && !others.length) return;
        yield* next(ours, others);
        ours = [];
        others = [];
      };
      let steps = 0;
      for (const [op, first, second] of ops) {
        if (!(++steps & 1023)) yield;
        let [r, s] = [first, second];
        if (op !== EQ) {
          while (r) {
            ours.push(...left.loose());
            const size = Math.min(r, left.rest);
            const taken = left.take(size);
            ours.push(op === GONE ? { ...taken, gone: true } : taken);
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
          yield* gap();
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
      yield* gap();
    };

    /** What stands in one place in the two copies beside the text they share, by `PASSES`. */
    const gap = (pass: number) =>
      function* (p: readonly Piece[], q: readonly Piece[]): Steps<void> {
        const how = PASSES[pass];
        if (!how || !p.length || !q.length) {
          for (const piece of joined(p)) only(piece, "a");
          for (const piece of joined(q)) only(piece, "b");
          return;
        }
        const ops = how(p, q, budget, both);
        if (!ops) yield* gap(pass + 1)(p, q);
        else yield* walk(p, q, ops.list, ops.isLoose, gap(pass + 1));
      };
    const isLoose = (piece: Piece) => piece.loose;
    const isMarker = (piece: Piece) => piece.marker;
    /**
     * Two texts, paragraph by paragraph first, so that one that repeats is not mixed up. Where the
     * changes of both say all that differs, by them; else by words.
     */
    const merge = function* (p: readonly Piece[], q: readonly Piece[]): Steps<void> {
      const around = [known, both] as const;
      const [x, y] = [linesOf(p), linesOf(q)];
      const keys = (lines: readonly Piece[][]) =>
        lines.map((pieces) => unitsOf(pieces).keys.join("\u0001"));
      const isPlain = (pieces: readonly Piece[]) =>
        pieces.every((piece) => !piece.by && !piece.marker && !deletionOf(piece));
      /** Paragraphs side by side, each list up to one that says the same in both. */
      let places: (readonly [Piece[], Piece[]])[] = [];
      const flush = function* (): Steps<void> {
        const [ours, others] = [0, 1].map((side) =>
          places.flatMap((place) => place[side] as Piece[]),
        );
        const all = explained(ours as Piece[], others as Piece[], budget);
        const parts = all ? [[ours, others] as [Piece[], Piece[]]] : places;
        places = [];
        for (const [a, b] of parts) {
          yield;
          const ops = all ?? explained(a, b, budget);
          known = new Set(ops ? [] : a.map(ownChange));
          both = new Set(ops ? [] : b.map(ownChange).filter((change) => known.has(change)));
          if (ops) yield* walk(a, b, ops, [isMarker, isMarker], gap(PASSES.length));
          else yield* walk(a, b, shares(a, b), [isLoose, isLoose], gap(0));
        }
      };
      let [i, j] = [0, 0];
      for (const [op, r, s] of diff(keys(x), keys(y), budget)) {
        if (op !== EQ) continue;
        const [line, other] = [x[r] as Piece[], y[s] as Piece[]];
        if (i === r && j === s && isPlain(line) && isPlain(other)) {
          if (places.length) yield* flush();
          yield* walk(line, other, shares(line, other), [isLoose, isLoose], gap(0));
        } else places.push([x.slice(i, r + 1).flat(), y.slice(j, s + 1).flat()]);
        [i, j] = [r + 1, s + 1];
      }
      places.push([x.slice(i).flat(), y.slice(j).flat()]);
      yield* flush();
      [known, both] = around;
    };
    const isCut = x.some(cutsField) || y.some(cutsField);
    yield* merge(piecesOf(x, on("fields"), isCut), piecesOf(y, on("fields"), isCut));
    return tablesApart(out, record);
  };

  /** A table of both, of as many columns: row by row. */
  const table = function* (t: Node, u: Node): Steps<Node> {
    const [x, y] = [children(t), children(u)];
    const isLoose = (row: Node) => !!revisionOf(row).insertion;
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
    /** A row only one copy has: as it is when it is its change, or has one. */
    const only = (row: Node, side: "a" | "b") => {
      const { insertion, deletion } = revisionOf(row);
      const isKnown =
        side === "b" &&
        x.some((other) => sameChange(revisionOf(other).deletion ?? null, deletion ?? null));
      const pending = !!insertion || (!!deletion && !isKnown);
      if (pending) label = null;
      for (const own of side === "a" ? [row] : ownless(row))
        rows.push(pending ? own : asChange(own, side === "a" ? "deletion" : "insertion"));
    };
    /** The rows of both between two they share, those each has inserted in their places. */
    const region = function* (p: readonly Node[], q: readonly Node[]): Steps<void> {
      let [i, j] = [0, 0];
      for (const [r, s] of rowPairs(p, q, budget)) {
        for (; i < r; i++) only(p[i] as Node, "a");
        for (; j < s; j++) only(q[j] as Node, "b");
        yield* pair(p[i++] as Node, q[j++] as Node);
      }
      for (; i < p.length; i++) only(p[i] as Node, "a");
      for (; j < q.length; j++) only(q[j] as Node, "b");
    };
    let [i, j] = [0, 0];
    let from: [number, number] = [0, 0];
    const keys = (all: readonly Node[]) =>
      all.filter((row) => !isLoose(row)).map((row) => rowText(row, ["insertion"]));
    for (const [op] of diff(keys(x), keys(y), budget)) {
      if (op !== INS) while (isLoose(x[i] as Node)) i++;
      if (op !== DEL) while (isLoose(y[j] as Node)) j++;
      if (op === EQ) {
        yield* region(x.slice(from[0], i), y.slice(from[1], j));
        yield* pair(x[i] as Node, y[j] as Node);
        from = [i + 1, j + 1];
      }
      if (op !== INS) i++;
      if (op !== DEL) j++;
    }
    yield* region(x.slice(from[0]), y.slice(from[1]));
    return t.type.create(attrsPair(t, u, TABLE_RECORDED.table as readonly string[]), rows, t.marks);
  };

  const body = schema.topNodeType.create(null, yield* blocks(children(a.node), children(b.node)));
  const stories: Record<string, StoryJSON> = { ...a.doc.stories };
  interface Head {
    section: number;
    side: "header" | "footer";
    variant: "default" | "first" | "even";
    id: string;
  }
  const added: Head[] = [];
  const heads: (Head & { ours: string })[] = [];
  if (on("headers"))
    for (const { section, side, variant, ours, theirs: id_ } of headerPlaces(
      a.sections,
      b.sections,
    )) {
      if (!id_) continue;
      if (ours) heads.push({ section, side, variant, ours, id: id_ });
      else if (section < a.sections.length) added.push({ section, side, variant, id: id_ });
    }
  const ourStories = new Map(a.stories);
  /** A key like `id` that no story has. */
  const freeKey = (id: string) => {
    let to = id;
    for (let n = 1; stories[to] || b.stories.has(to); n++) to = `${id}_${n}`;
    return to;
  };
  /** The first copy's `node` once more, with text boxes of its own. */
  const copyOf = (node: Node): Node => {
    const attrs: Record<string, unknown> = { ...node.attrs };
    const story = typeof attrs.story === "string" ? ourStories.get(attrs.story) : undefined;
    if (story) {
      const to = freeKey(attrs.story as string);
      stories[to] = stories[attrs.story as string] as StoryJSON;
      ourStories.set(to, story);
      attrs.story = to;
    }
    return node.isText ? node : node.type.create(attrs, children(node).map(copyOf), node.marks);
  };
  /** Both copies' text of a story, as the story `to`. */
  const inBoth = function* (ours: string, id_: string, to = ours): Steps<void> {
    const [x, y] = [ourStories.get(ours), b.stories.get(id_)];
    if (!x || !y) return;
    const own = to === ours ? children(x.doc) : children(x.doc).map(copyOf);
    const content = yield* blocks(own, children(y.doc));
    stories[to] = {
      ...(a.doc.stories?.[ours] ?? (stories[ours] as StoryJSON)),
      content: schema.topNodeType.create(null, content).toJSON(),
    };
  };
  // A header that is one of the first copy's for several sections, and not of the second's: a
  // header of its own in those where the second has another.
  /** What the result has for each of ours, by what the second shows there. */
  const shown = new Map<string, Map<string, string>>();
  const split: Head[] = [];
  for (const { ours, id: id_, ...place } of heads) {
    const made = shown.get(ours) ?? new Map<string, string>();
    shown.set(ours, made);
    if (!made.has(id_)) {
      // A section only the second has is none of the result's.
      if (made.size && place.section >= a.sections.length) continue;
      const to = made.size ? freeKey(id_) : ours;
      made.set(id_, to);
      yield* inBoth(ours, id_, to);
    }
    if (made.size > 1) split.push({ ...place, id: made.get(id_) as string });
  }
  const done = new Set<string>();
  for (let next = pairs.pop(); next; next = pairs.pop()) {
    const [ours, id_] = next;
    const kind = ourStories.get(ours)?.kind;
    if (done.has(ours) || !on(kind === "textBox" ? "textBoxes" : "notes")) continue;
    done.add(ours);
    yield* inBoth(ours, id_);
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
    ...withHeaders(content, a.doc.section, [...added, ...split]),
    schemaVersion: SCHEMA_VERSION,
    styles: [...a.doc.styles, ...styles],
    numbering: withLists(a.doc.numbering, adopted.document.numbering, lists),
    comments: [...a.doc.comments, ...(on("comments") ? comments.kept(anchored) : [])],
    ...(controls ? { controls } : {}),
    ...(Object.keys(resources).length ? { resources } : {}),
    ...(Object.keys(stories).length ? { stories } : {}),
  });
}

/** The text before the changes, in the units two copies are compared by. */
interface Units {
  readonly keys: string[];
  readonly sizes: number[];
}

/** The pieces paragraph by paragraph of the text before the changes, the last one open. */
function linesOf(pieces: readonly Piece[]): Piece[][] {
  const out: Piece[][] = [[]];
  for (const piece of pieces) {
    (out.at(-1) as Piece[]).push(piece);
    if (!piece.loose && (piece.kind === "end" || piece.kind === "block")) out.push([]);
  }
  return out;
}

/** Costs more than all that is only in one copy as its change. */
const UNSAID = 1 << 20;
/** As long as all of two texts being changes costs less. */
const MAX_LENGTH = 200_000;
const MAX_COST = 1 << 30;
/**
 * What is inserted or deleted in one alone, one text that is two changes, and an insertion that the
 * other has as text: accepted there, but not when that is how two insertions beside text that reads
 * the same are told from it.
 */
const COST = { inserted: 4, deleted: 3, other: 2, accepted: 5 };

/** Times a text is tried again with a change held to be wholly in both copies, or in one. */
const MAX_TRIES = 8;

/** A text with its changes, character by character (an object is one). */
interface Said {
  readonly what: number[];
  /** The stretch of one change it is in; -1 for the text both had. */
  readonly run: number[];
  readonly change: number[];
  readonly inserted: boolean[];
  /** What it costs that only this copy has it. */
  readonly cost: number[];
  /** Not in the other copy. */
  readonly alone: boolean[];
}

/**
 * The walk of two texts, what is inserted in them with the rest, when their tracked changes say all
 * that differs: what is in one alone is its change, or one the other has accepted. Null when
 * something differs beside them, or there is too much.
 */
function explained(
  p: readonly Piece[],
  q: readonly Piece[],
  budget: { cells: number },
): Found["list"] | null {
  const ids = new Map<string, number>();
  const intern = (key: string) => {
    const known = ids.get(key);
    if (known !== undefined) return known;
    ids.set(key, ids.size);
    return ids.size - 1;
  };
  const none = intern("");
  const read = (pieces: readonly Piece[]): Said => {
    const said: Said = { what: [], run: [], change: [], inserted: [], cost: [], alone: [] };
    let run = -1;
    let last = none;
    for (const piece of pieces) {
      if (piece.marker) continue;
      const change = intern(ownChange(piece) ?? "");
      // A paragraph's end, or an object, is a change of its own.
      if (piece.kind !== "text" || change !== last) run++;
      last = piece.kind === "text" ? change : none;
      for (let k = 0; k < piece.size; k++) {
        said.what.push(intern(piece.kind === "text" ? `t${piece.key[k]}` : piece.key));
        said.run.push(change === none ? -1 : run);
        said.change.push(change);
        said.inserted.push(!!piece.by);
        // What is deleted goes sooner than what is inserted.
        said.cost.push(
          change === none ? UNSAID : piece.by && !deletionOf(piece) ? COST.inserted : COST.deleted,
        );
        said.alone.push(false);
      }
    }
    return said;
  };
  const [x, y] = [read(p), read(q)];
  // What two people have inserted is there twice, what two have deleted is one text.
  const same = (i: number, j: number) =>
    x.what[i] === y.what[j] &&
    (x.change[i] === y.change[j] || !x.inserted[i] || !y.inserted[j]) &&
    !x.alone[i] &&
    !y.alone[j];
  const other = (i: number, j: number) =>
    x.inserted[i] !== y.inserted[j]
      ? COST.accepted
      : x.run[i] === -1 || y.run[j] === -1 || x.change[i] === y.change[j]
        ? 0
        : COST.other;
  const alike = (i: number, j: number) =>
    x.what[i] === y.what[j] && x.change[i] === y.change[j] && x.inserted[i] === y.inserted[j];
  let [m, n] = [x.what.length, y.what.length];
  let head = 0;
  while (head < m && head < n && alike(head, head)) head++;
  let tail = 0;
  while (tail < m - head && tail < n - head && alike(m - 1 - tail, n - 1 - tail)) tail++;
  [m, n] = [m - head - tail, n - head - tail];
  const w = n + 1;
  if (m + n > MAX_LENGTH || m * n > MAX_CELLS) return null;
  const table = new Int32Array((m + 1) * w);
  const solve = (): Found["list"] | null => {
    if (m * n > budget.cells) return null;
    budget.cells -= m * n;
    table[m * w + n] = 0;
    for (let i = m; i >= 0; i--)
      for (let j = n; j >= 0; j--) {
        if (i === m && j === n) continue;
        const at = i * w + j;
        let least = MAX_COST as number;
        if (i < m)
          least = Math.min(least, (table[at + w] as number) + (x.cost[head + i] as number));
        if (j < n)
          least = Math.min(least, (table[at + 1] as number) + (y.cost[head + j] as number));
        if (i < m && j < n && same(head + i, head + j))
          least = Math.min(least, (table[at + w + 1] as number) + other(head + i, head + j));
        table[at] = least;
      }
    if ((table[0] as number) >= UNSAID) return null;
    const out: Found["list"] = head ? [[EQ, head, head]] : [];
    let [i, j] = [0, 0];
    while (i < m || j < n) {
      const at = i * w + j;
      const here = table[at] as number;
      if (
        i < m &&
        j < n &&
        same(head + i, head + j) &&
        here === (table[at + w + 1] as number) + other(head + i, head + j)
      ) {
        out.push([EQ, 1, 1]);
        i++;
        j++;
      } else if (i < m && here === (table[at + w] as number) + (x.cost[head + i] as number)) {
        out.push([DEL, 1, 0]);
        i++;
      } else {
        out.push([INS, 0, 1]);
        j++;
      }
    }
    if (tail) out.push([EQ, tail, tail]);
    return out;
  };
  /** A stretch of one change of which both have only a part. */
  const half = (ops: Found["list"]): { of: Said; run: number } | null => {
    for (const [side, of] of [x, y].entries()) {
      const met = new Map<number, boolean>();
      let at = 0;
      for (const op of ops)
        for (let k = op[side + 1] as number; k > 0; k--, at++) {
          const run = of.run[at] as number;
          // Inserted and deleted again: gone where both are accepted.
          if (run < 0 || (op[0] !== EQ && of.inserted[at] && of.cost[at] === COST.deleted))
            continue;
          if (met.has(run) && met.get(run) !== (op[0] === EQ)) return { of, run };
          met.set(run, op[0] === EQ);
        }
    }
    return null;
  };
  const tried = new Map<Said, Set<number>>([
    [x, new Set()],
    [y, new Set()],
  ]);
  type Cut = { of: Said; run: number } | null;
  let held: Cut = null;
  for (let tries = 0; tries < MAX_TRIES; tries++) {
    const ops = solve();
    const cut: Cut = ops ? half(ops) : held;
    if (ops && !cut) return ops;
    if (!cut) return null;
    if (ops && tried.get(cut.of)?.has(cut.run)) return null;
    // All of it in both; when that cannot be, none of it.
    const { of, run } = cut;
    for (const [at, other] of of.run.entries()) {
      if (other !== run) continue;
      const again = of.inserted[at] && of.cost[at] === COST.deleted;
      if (!ops) {
        of.alone[at] = true;
        if (of.cost[at] === UNSAID) of.cost[at] = COST.inserted;
      } else if (!again) of.cost[at] = UNSAID;
    }
    tried.get(of)?.add(run);
    held = ops ? cut : null;
  }
  return null;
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

/** An operation of a walk: a part of an insertion both have which the second copy took out. */
const GONE = 3;
const TAB = `n${JSON.stringify({ type: "tab" })}`;

interface Found {
  readonly list: [op: number, ours: number, theirs: number][];
  readonly isLoose: readonly [(piece: Piece) => boolean, (piece: Piece) => boolean];
}
/** What two copies share of some pieces of theirs, or null for nothing. */
type Pass = (
  p: readonly Piece[],
  q: readonly Piece[],
  budget: { cells: number },
  /** Changes both copies have there: neither has accepted them. */
  both: ReadonlySet<string | null>,
) => Found | null;

const changeKey = (change: Change) => JSON.stringify([change.author, change.date ?? null]);
/** The change a table is deleted by: its first row's, when each is. */
const rowsDeleted = (table: Node): Change | undefined => {
  const rows = children(table).map((row) =>
    "revision" in row.attrs ? revisionOf(row).deletion : undefined,
  );
  return rows.every(Boolean) ? rows[0] : undefined;
};
const deletionOf = (piece: Piece): Change | null =>
  (piece.kind === "end"
    ? revisionOf(piece.nodes[0] as Node).deletion
    : piece.kind === "block"
      ? rowsDeleted(piece.nodes[0] as Node)
      : (markOf(piece.nodes[0] as Node, "deletion")?.attrs as Change | undefined)) ?? null;
/** The change a piece is of: who inserted it, else who deletes it. */
const ownChange = (piece: Piece): string | null => {
  if (piece.marker) return null;
  if (piece.by) return `+${changeKey(piece.by)}`;
  const deletion = deletionOf(piece);
  return deletion && `-${changeKey(deletion)}`;
};

/** A word of what some pieces say together, or an object. */
interface Word {
  readonly key: string;
  readonly size: number;
  /** The stretch of one change it is in. */
  readonly run: number;
  readonly inserted: boolean;
}
/** The words of the pieces `of` gives a change for, whatever pieces they are cut in. */
function wordsIn(pieces: readonly Piece[], of: (piece: Piece) => string | null): Word[] {
  const out: Word[] = [];
  let run = -1;
  let last: string | null = null;
  let text = "";
  let inserted = false;
  const flush = () => {
    for (const [word] of text.matchAll(WORD))
      out.push({ key: `${last}t${word}`, size: word.length, run, inserted });
    text = "";
  };
  for (const piece of pieces) {
    const change = of(piece);
    if (change === null) continue;
    if (change !== last || piece.kind !== "text") {
      flush();
      run++;
    }
    last = piece.kind === "text" ? change : null;
    inserted = !!piece.by;
    if (piece.kind === "text") text += piece.key;
    else {
      flush();
      out.push({ key: `${change}${piece.key}`, size: 1, run, inserted });
    }
  }
  flush();
  return out;
}

/**
 * The walk of two lists of words: what is the same in order, where that is at least `share` of a
 * stretch in the copy that has it as a change. What is left of a stretch the first has inserted is
 * taken out by the second.
 */
function shared(
  x: readonly Word[],
  y: readonly Word[],
  share: number,
  budget: { cells: number },
): Found["list"] | null {
  const ops = diff(
    x.map((w) => w.key),
    y.map((w) => w.key),
    budget,
  );
  const weigh = (words: readonly Word[]) => {
    const all = new Map<number, { size: number; met: number }>();
    for (const { run, size } of words) {
      const of = all.get(run) ?? { size: 0, met: 0 };
      of.size += size;
      all.set(run, of);
    }
    return all;
  };
  const [ours, theirs] = [weigh(x), weigh(y)];
  for (const [op, i, j] of ops)
    if (op === EQ) {
      const [v, w] = [x[i] as Word, y[j] as Word];
      (ours.get(v.run) as { met: number }).met += v.size;
      (theirs.get(w.run) as { met: number }).met += w.size;
    }
  const holds = (i: number, j: number) => {
    const [v, w] = [x[i] as Word, y[j] as Word];
    const of = (word: Word, all: typeof ours) => {
      const { met, size } = all.get(word.run) as { met: number; size: number };
      return met >= size * share;
    };
    return (!v.inserted || of(v, ours)) && (!w.inserted || of(w, theirs));
  };
  const met = new Set<number>();
  for (const [op, i, j] of ops) if (op === EQ && holds(i, j)) met.add((x[i] as Word).run);
  if (!met.size) return null;
  return ops.flatMap(([op, i, j]): Found["list"] => {
    const [v, w] = [x[i] as Word, y[j] as Word];
    if (op === EQ && holds(i, j)) return [[EQ, v.size, w.size]];
    return [
      ...(op === INS ? [] : [[v.inserted && met.has(v.run) ? GONE : DEL, v.size, 0] as const]),
      ...(op === DEL ? [] : [[INS, 0, w.size] as const]),
    ].map((found) => [...found]);
  });
}

/**
 * How what stands in one place in the two copies is matched, one way after the other, each on what
 * the one before it left:
 * 1. a change both have (made before the copies were), whatever each has changed in it since;
 * 2. and 3. an insertion pending in one that the other has accepted;
 * 4. a deletion pending in the second of text that differs in the first.
 */
const PASSES: readonly Pass[] = [
  (p, q, budget) => {
    const [ours, theirs] = [new Set(p.map(ownChange)), new Set(q.map(ownChange))];
    const own = (piece: Piece) => {
      const change = ownChange(piece);
      return change !== null && ours.has(change) && theirs.has(change) ? change : null;
    };
    const list = shared(wordsIn(p, own), wordsIn(q, own), 0, budget);
    const isLoose = (piece: Piece) => own(piece) === null;
    return list && { list, isLoose: [isLoose, isLoose] };
  },
  (p, q, budget, both) => {
    const own = insertedBut(both);
    const list = shared(wordsIn(p, own), wordsIn(q, plain), 0.5, budget);
    return (
      list && { list, isLoose: [(piece) => own(piece) === null, (piece) => plain(piece) === null] }
    );
  },
  (p, q, budget, both) => {
    const own = insertedBut(both);
    const list = shared(wordsIn(p, plain), wordsIn(q, own), 0.5, budget);
    return (
      list && { list, isLoose: [(piece) => plain(piece) === null, (piece) => own(piece) === null] }
    );
  },
  (p, q) => {
    const isDeletion = (piece: Piece) => piece.kind === "text" && !piece.by && !!deletionOf(piece);
    const isPlain = (piece: Piece) => piece.kind === "text" && !piece.by && !deletionOf(piece);
    const said = (pieces: readonly Piece[], is: (piece: Piece) => boolean) =>
      pieces.filter(is).map((piece) => piece.key);
    const text = said(p, isPlain).join("");
    const list: Found["list"] = [];
    let at = 0;
    for (const words of said(q, isDeletion)) {
      const found = text.indexOf(words, at);
      if (found < 0) list.push([INS, 0, words.length]);
      else {
        if (found > at) list.push([DEL, found - at, 0]);
        list.push([EQ, words.length, words.length]);
        at = found + words.length;
      }
    }
    if (!at) return null;
    if (at < text.length) list.push([DEL, text.length - at, 0]);
    return { list, isLoose: [(piece) => !isPlain(piece), (piece) => !isDeletion(piece)] };
  },
];
/** For pieces matched whoever's they are. */
const insertedBut = (both: ReadonlySet<string | null>) => (piece: Piece) =>
  piece.by && !piece.marker && !both.has(ownChange(piece)) ? "" : null;
const plain = (piece: Piece) => (piece.loose ? null : "");

/** What a row says, cell by cell, without what is inserted in it, what is deleted, or both. */
function rowText(row: Node, without: readonly (keyof Revision)[]): string {
  const textOf = (node: Node): string => {
    if (node.isText)
      return without.some((kind) => markOf(node, kind)) ? "" : (node as TextNode).text;
    const inside = children(node).map(textOf).join("");
    return node.isTextblock && !without.some((kind) => revisionOf(node)[kind])
      ? `${inside}¶`
      : node.type.name === "tableCell"
        ? `${inside}\u0001`
        : inside;
  };
  return textOf(row);
}

/**
 * The rows of two regions that are the same ones, changed: those that say the same, then those that
 * say about the same, then, where as many are left between two of those, in order.
 */
function rowPairs(
  p: readonly Node[],
  q: readonly Node[],
  budget: { cells: number },
): [number, number][] {
  const can = (r: Node, s: Node) => {
    const [by, other] = [revisionOf(r).insertion, revisionOf(s).insertion];
    return r.childCount === s.childCount && (!by || !other || sameChange(by, other));
  };
  const words = new Map<Node, string[]>();
  const wordsOf = (row: Node) => {
    let list = words.get(row);
    if (!list) {
      list = (row.textContent.match(WORD) ?? []).filter((word) => word.trim());
      words.set(row, list);
    }
    return list;
  };
  const isAlike = (r: Node, s: Node) => {
    const [x, y] = [wordsOf(r), [...wordsOf(s)]];
    let met = 0;
    for (const word of x) {
      const at = y.indexOf(word);
      if (at >= 0) {
        met++;
        y.splice(at, 1);
      }
    }
    return 2 * met >= (x.length + wordsOf(s).length) / 2 && (met > 0 || !(x.length + y.length));
  };
  const isPlain = (row: Node) => !revisionOf(row).insertion && !revisionOf(row).deletion;
  const states = new Map<Node, readonly string[]>();
  /** What a row says with its changes, before and after them. */
  const statesOf = (row: Node) => {
    let list = states.get(row);
    if (!list) {
      list = [[], ["insertion"], ["deletion"], ["insertion", "deletion"]].map((without) =>
        rowText(row, without as (keyof Revision)[]),
      );
      states.set(row, list);
    }
    return list;
  };
  const ways: ((r: Node, s: Node) => boolean)[] = [
    (r, s) => can(r, s) && statesOf(r).some((text) => statesOf(s).includes(text)),
    (r, s) => can(r, s) && isAlike(r, s),
  ];
  const out: [number, number][] = [];
  const between = (i0: number, i1: number, j0: number, j1: number, way: number): void => {
    const [m, n] = [i1 - i0, j1 - j0];
    if (!m || !n) return;
    const same = ways[way];
    if (!same) {
      // As many that nobody has inserted or deleted: the same rows, all of them changed.
      const pick = (rows: readonly Node[], from: number, to: number) =>
        Array.from({ length: to - from }, (_, k) => from + k).filter((k) =>
          isPlain(rows[k] as Node),
        );
      const [mine, its] = [pick(p, i0, i1), pick(q, j0, j1)];
      if (
        mine.length === its.length &&
        mine.every((i, k) => can(p[i] as Node, q[its[k] as number] as Node))
      )
        for (const [k, i] of mine.entries()) out.push([i, its[k] as number]);
      return;
    }
    if (m * n > Math.min(MAX_ROWS, budget.cells)) {
      between(i0, i1, j0, j1, ways.length);
      return;
    }
    budget.cells -= m * n;
    let [i, j] = [i0, j0];
    for (const [op, r, s] of lcs(m, n, (r, s) => same(p[i0 + r] as Node, q[j0 + s] as Node))) {
      if (op !== EQ) continue;
      between(i, i0 + r, j, j0 + s, way + 1);
      out.push([i0 + r, j0 + s]);
      [i, j] = [i0 + r + 1, j0 + s + 1];
    }
    between(i, i1, j, j1, way + 1);
  };
  between(0, p.length, 0, q.length, 0);
  return out;
}
/** Pairs of rows tried as alike. */
const MAX_ROWS = 250_000;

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
    // A note's key is its kind and a number, a header's its relationship's id.
    const colon = key.lastIndexOf(":");
    const prefix = colon < 0 ? `${key}_` : key.slice(0, colon + 1);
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
