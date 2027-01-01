/**
 * Compare (42.13), as Word's Review ▸ Compare: the revised document with what changed since the
 * original shown as tracked changes against it. Both are compared as if their own tracked
 * changes were accepted. Blocks are matched by a diff over paragraphs (their text and style),
 * tables and other blocks (their JSON); a changed paragraph by a diff over its words, a table of
 * the same columns row by row and cell by cell. What is only in the original is a tracked
 * deletion, what is only in the revised one an insertion, a run's or paragraph's formatting
 * changed a formatting change. Atomic content (a picture, an equation, a field) is equal or
 * deleted and inserted whole. Headers, footers, notes and text boxes are compared as the body is
 * (56.3), each with the one in its place; comments of both are kept. The styles, numbering and
 * settings are the revised document's.
 *
 * The work is bounded: a diff fills a table of at most `MAX_CELLS` cells (and all of them
 * together `BUDGET`); beyond, it matches on what appears once in both (patience), then part by
 * part, and what the budget does not reach is deleted and inserted whole.
 */
import { deepEqual } from "../model/attrs.js";
import { Fragment, type Mark, type Node, type NodeJSON, type TextNode } from "../model/index.js";
import {
  type CommentJSON,
  type FoliDocument,
  parseDocument,
  type ResourceJSON,
  SCHEMA_VERSION,
  type SectionJSON,
  type StoryJSON,
} from "../v3/document.js";
import { RUN_PROPERTY_MARKS } from "../v3/schema.js";
import { createEditor, type Editor, type EditorDocument } from "./editor.js";
import { PROTECTION } from "./protecteddoc.js";
import { acceptAllChanges } from "./review.js";
import { documentSections, type StorySide, type StoryVariant, storyOfSection } from "./sections.js";
import { now, propertiesOf, sameProperties } from "./track.js";
import { type WordContext, wordContext } from "./word.js";

/**
 * What Word's Compare dialog asks to compare: each unless it is false. What is not compared is as
 * the revised document has it, its difference unsaid.
 */
export interface CompareSettings {
  /** "Cat" and "cat" are two words. */
  case?: boolean;
  /** Spaces and tabs. */
  whiteSpace?: boolean;
  /** Characters' and paragraphs' formatting. */
  formatting?: boolean;
  tables?: boolean;
  /** Headers and footers. */
  headers?: boolean;
  /** Footnotes and endnotes. */
  notes?: boolean;
  textBoxes?: boolean;
  fields?: boolean;
  /** The comments only the original has are kept beside the revised document's. */
  comments?: boolean;
}

export interface CompareOptions {
  /** Whose changes they are shown as (Word asks: "Label changes with"). */
  author: string;
  /** Their date, as Word writes it (UTC, to the second). Default: now. */
  date?: string;
  settings?: CompareSettings;
  /** What is shown changed in a word that differs: all of it (the default), or its characters. */
  level?: "word" | "character";
}

/** @internal Cells of one diff's table; beyond, patience, then part by part. */
export const MAX_CELLS = 4_000_000;
/** The side of the table moved along what is longer and has nothing that occurs once. */
const WINDOW = 500;
/** @internal Cells of all diffs of one comparison together. */
export const BUDGET = 50_000_000;
/** Region pairs tried as alike before pairing in order. */
const MAX_PAIRS = 2_500;

/** @internal */
export const EQ = 0;
/** @internal */
export const DEL = 1;
/** @internal */
export const INS = 2;
/** An operation: equal, deleted (of `a`) or inserted (of `b`), with the indexes it concerns. */
type Op = [op: number, i: number, j: number];

/** Inline nodes that are no content: the revised document's are kept, the original's dropped. */
/** @internal */
export const MARKERS = new Set([
  "bookmarkStart",
  "bookmarkEnd",
  "commentStart",
  "commentEnd",
  "commentReference",
  "controlStart",
  "controlEnd",
]);
/** @internal */
export const RUN_MARKS = new Set<string>(RUN_PROPERTY_MARKS);
/** @internal Word's comparison granularity: words, runs of spaces, each other character. */
export const WORD = /[\p{L}\p{M}\p{N}_]+|\s+|[^\p{L}\p{M}\p{N}_\s]/gu;
/** As `WORD`, a joined emoji whole. */
const WHOLE = /[\p{L}\p{M}\p{N}_]+|\s+|\P{M}(?:\p{M}|\p{EMod}|\u200d\P{M})*/gu;
/** @internal Each character as read: with its marks, a joined emoji whole. */
export const CHARACTER = /\P{M}(?:\p{M}|\p{EMod}|\u200d\P{M})*|\p{M}+/gsu;
/** @internal */
export const COMMENT_MARKERS = new Set(["commentStart", "commentEnd", "commentReference"]);

/**
 * The revised document showing, as tracked changes in `author`'s name, how it differs from the
 * original: what to accept to get the revised one, to reject to get the original's text back.
 * Either may hold tracked changes: they are compared as if accepted. The result has the revised
 * document's envelope (styles, settings, sections), without its protection, which would keep the
 * changes from being accepted.
 */
export function compareDocuments(
  original: EditorDocument,
  revised: EditorDocument,
  options: CompareOptions,
): FoliDocument {
  return atOnce(comparing(original, revised, options));
}

/**
 * `compareDocuments` a little at a time, for a page that stays usable meanwhile; `signal` stops it
 * (the promise rejects with its reason).
 */
export function compareDocumentsAsync(
  original: EditorDocument,
  revised: EditorDocument,
  options: CompareOptions & { signal?: AbortSignal },
): Promise<FoliDocument> {
  return inSteps(comparing(original, revised, options), options.signal);
}

/** Work that can pause at each `yield`. @internal */
export type Steps<T> = Generator<undefined, T, undefined>;
/** @internal */
export function atOnce<T>(steps: Steps<T>): T {
  for (;;) {
    const { done, value } = steps.next();
    if (done) return value as T;
  }
}
/** At most so long without letting the page go on, in ms. */
const SLICE_MS = 30;
/** @internal */
export async function inSteps<T>(steps: Steps<T>, signal?: AbortSignal): Promise<T> {
  for (;;) {
    signal?.throwIfAborted();
    const until = Date.now() + SLICE_MS;
    do {
      const { done, value } = steps.next();
      if (done) return value as T;
    } while (Date.now() < until);
    await new Promise((next) => setTimeout(next));
  }
}

function* comparing(
  original: EditorDocument,
  revised: EditorDocument,
  options: CompareOptions,
): Steps<FoliDocument> {
  const on = (setting: keyof CompareSettings) => options.settings?.[setting] !== false;
  const ours = accepted(original);
  yield;
  const b = accepted(revised);
  yield;
  const comments = mergeComments(ours.doc.comments, b.doc.comments);
  const a = { ...ours, node: withCommentIds(ours.node, comments.ids) };
  const schema = b.node.type.schema;
  const date = options.date ?? now();
  let id = Math.max(maxId(a.doc), maxId(b.doc)) + 1;
  const record = () => ({ id: id++, author: options.author, date });
  const reviewMark = (type: "insertion" | "deletion") => schema.mark(type, record());
  const budget = { cells: BUDGET };
  const tokensOf = new WeakMap<Node, Token[]>();
  /** The comments of the original alone whose place is in the result, by their id there. */
  const anchored = new Set<number>();
  const cut = {
    word: options.level === "character" ? WHOLE : WORD,
    text: (word: string) => {
      const cased = on("case") ? word : word.toLowerCase();
      return on("whiteSpace") ? cased : cased.replace(/\s+/g, " ");
    },
    fields: on("fields"),
  };
  const tokens = (block: Node) => {
    let list = tokensOf.get(block);
    if (!list) {
      list = tokenize(block, cut);
      tokensOf.set(block, list);
    }
    return list;
  };
  const characters = ({ key, nodes }: Token): Token[] =>
    key[0] === "t"
      ? ((nodes[0] as TextNode).text.match(CHARACTER) ?? []).map((c) => ({
          key: `t${cut.text(c)}`,
          nodes: [(nodes[0] as TextNode).withText(c)],
        }))
      : [{ key, nodes }];
  /** What two paragraphs share, by words; by level, of the words that differ the characters. */
  const shared = (p: Node, q: Node): { x: Token[]; y: Token[]; ops: Op[] } => {
    const [x, y] = [tokens(p), tokens(q)];
    const ops = diff(keys(x), keys(y), budget);
    if (options.level !== "character") return { x, y, ops };
    const fine: { x: Token[]; y: Token[]; ops: Op[] } = { x: [], y: [], ops: [] };
    let [gone, come]: [Token[], Token[]] = [[], []];
    const flush = () => {
      const [i0, j0] = [fine.x.length, fine.y.length];
      for (const token of gone) fine.x.push(token);
      for (const token of come) fine.y.push(token);
      for (const [op, i, j] of diff(keys(gone), keys(come), budget))
        fine.ops.push([op, i + i0, j + j0]);
      [gone, come] = [[], []];
    };
    for (const [op, i, j] of ops) {
      if (op === DEL) gone.push(...characters(x[i] as Token));
      else if (op === INS) come.push(...characters(y[j] as Token));
      else {
        flush();
        fine.ops.push([EQ, fine.x.length, fine.y.length]);
        fine.x.push(x[i] as Token);
        fine.y.push(y[j] as Token);
      }
    }
    flush();
    return fine;
  };
  const wordsOf = new WeakMap<Node, readonly string[]>();
  /** What two blocks are alike by: their words, whatever the level. */
  const words = (block: Node) => {
    let list = wordsOf.get(block);
    if (!list) {
      list = (block.textContent.match(WORD) ?? []).filter((word) => word.trim()).map(cut.text);
      wordsOf.set(block, list);
    }
    return list;
  };
  /** The stories in one place of both, still to compare. */
  const pairs: [ours: string, theirs: string][] = [];
  const compared = new Map<string, Node>();

  // The original's notes, boxes and pictures its deleted content refers to, kept: under a key of
  // their own where the revised document has that key for something else.
  const kept = {
    stories: {} as Record<string, StoryJSON>,
    resources: {} as Record<string, ResourceJSON>,
  };
  const renamed = { stories: new Map<string, string>(), resources: new Map<string, string>() };
  const taken = {
    stories: new Set([...Object.keys(a.doc.stories ?? {}), ...Object.keys(b.doc.stories ?? {})]),
    resources: new Set([
      ...Object.keys(a.doc.resources ?? {}),
      ...Object.keys(b.doc.resources ?? {}),
    ]),
  };
  const keyOf = (kind: "stories" | "resources", key: string): string => {
    const known = renamed[kind].get(key);
    if (known !== undefined) return known;
    const ours = a.doc[kind]?.[key];
    const theirs = b.doc[kind]?.[key];
    let to = key;
    // A note the revised document has too is its references' own: deleted text refers to a copy
    // (two references to one note are a file Word calls damaged). A picture may be shown twice.
    if (ours && theirs && (kind === "stories" || !deepEqual(ours, theirs))) {
      // A note's key is its kind and a number (`footnote:3`); a picture's any text.
      const colon = key.lastIndexOf(":");
      // A header's is a relationship's id.
      const prefix =
        colon < 0 ? `${key}${kind === "stories" ? "_" : "~"}` : key.slice(0, colon + 1);
      let n = 1;
      while (taken[kind].has(`${prefix}${n}`)) n++;
      to = `${prefix}${n}`;
      taken[kind].add(to);
    }
    renamed[kind].set(key, to);
    if (ours && to !== key && kind === "resources") {
      // Not the revised package's part of the same name: its bytes come from the app
      // (`ExportOptions.resource`), as the export says.
      const { size: _, ...rest } = ours as ResourceJSON;
      kept.resources[to] = rest;
    } else if (ours && to !== key) {
      // Not its start tag either: that names the old key's note.
      const { ext: _, ...rest } = ours as StoryJSON;
      kept.stories[to] = { ...rest, content: rekeyed(rest.content) };
    } else if (ours && !theirs)
      (kept[kind] as Record<string, unknown>)[to] =
        kind === "stories" ? { ...ours, content: rekeyed((ours as StoryJSON).content) } : ours;
    return to;
  };
  /** A kept story's content, referring to what the result keeps of the original. */
  const rekeyed = (node: NodeJSON): NodeJSON => {
    const { story, resource } = node.attrs ?? {};
    const attrs = {
      ...node.attrs,
      ...(typeof story === "string" ? { story: keyOf("stories", story) } : {}),
      ...(typeof resource === "string" ? { resource: keyOf("resources", resource) } : {}),
    };
    return {
      ...node,
      ...(node.attrs ? { attrs } : {}),
      ...(node.content ? { content: node.content.map(rekeyed) } : {}),
    };
  };
  /** An inline node of the original's, referring to what the result keeps of the original. */
  const fromOriginal = (node: Node): Node => {
    const attrs = { ...node.attrs };
    if (typeof attrs.story === "string") attrs.story = keyOf("stories", attrs.story);
    if (typeof attrs.resource === "string") attrs.resource = keyOf("resources", attrs.resource);
    return attrs.story === node.attrs.story && attrs.resource === node.attrs.resource
      ? node
      : node.type.create(attrs, node.content, node.marks);
  };
  const numbered = new Set(b.doc.numbering.instances.map((n) => n.id));
  /**
   * A deleted paragraph's attributes: no section break, kept ids, block controls (Word keeps a
   * control whose content is accepted away, as an empty one) or numbering the result lacks.
   */
  const deletedAttrs = (block: Node) => {
    const numbering = block.attrs.numbering as { id: number } | null;
    return {
      ...block.attrs,
      // shortcut: a deleted section break is not recorded (its headers are the original's).
      section: null,
      attributes: null,
      controls: null,
      ...(numbering && numbering.id !== 0 && !numbered.has(numbering.id)
        ? { numbering: null }
        : {}),
    };
  };

  /**
   * Inline content with `mark` added; deleted, the original's: its markers (bookmarks, comment
   * anchors, controls' ends) dropped, what it refers to kept.
   */
  const marked = (nodes: readonly Node[], mark: Mark, deleting: boolean): Node[] =>
    nodes.flatMap((node) =>
      MARKERS.has(node.type.name) && deleting
        ? commentMarker(node)
        : [(deleting ? fromOriginal(node) : node).mark(mark.addToSet(node.marks))],
    );
  /** A marker only the original has: kept for a comment only it has, when those are wanted. */
  const commentMarker = (node: Node): Node[] => {
    if (!COMMENT_MARKERS.has(node.type.name) || !on("comments")) return [];
    const id = node.attrs.id as number;
    if (!comments.isAdded(id)) return [];
    anchored.add(id);
    return [node];
  };
  const children = (node: Node) => Array.from({ length: node.childCount }, (_, i) => node.child(i));

  /** A block only in the original, as deleted (none for blocks a change cannot record). */
  const deleted = (block: Node): Node[] => {
    if (block.isTextblock) {
      const revision = record();
      const attrs = { ...deletedAttrs(block), revision: { deletion: revision } };
      const content = marked(children(block), schema.mark("deletion", revision), true);
      return [block.type.create(attrs, content, block.marks)];
    }
    // shortcut: a block Foli keeps verbatim (opaque, foreign) cannot be recorded as deleted.
    if (block.type.name !== "table") return [];
    const revision = record();
    return [
      block.type.create(
        { ...block.attrs, controls: null },
        children(block).map((row) => deletedRow(row, revision)),
        block.marks,
      ),
    ];
  };
  /** The original's content of a deleted row, unmarked: as `marked` keeps a deletion's. */
  const scrubbed = (node: Node): Node =>
    node.isTextblock
      ? node.type.create(
          deletedAttrs(node),
          children(node).flatMap((c) =>
            MARKERS.has(c.type.name) ? commentMarker(c) : [fromOriginal(c)],
          ),
          node.marks,
        )
      : node.isLeaf
        ? node
        : node.type.create(
            { ...node.attrs, controls: null },
            children(node).map(scrubbed),
            node.marks,
          );
  /** As tracking records a deleted row: the row's deletion, its content as it was. */
  const deletedRow = (row: Node, revision = record()): Node =>
    row.type.create(
      { ...row.attrs, revision: { deletion: revision }, attributes: null, controls: null },
      children(row).map(scrubbed),
      row.marks,
    );

  /** A block only in the revised document, as inserted (kept as it is when none can record). */
  const inserted = (block: Node, revision = record()): Node[] => {
    const mark = schema.mark("insertion", revision);
    if (block.isTextblock)
      return [
        block.type.create(
          { ...block.attrs, revision: { insertion: revision } },
          marked(children(block), mark, false),
          block.marks,
        ),
      ];
    if (!["table", "tableRow", "tableCell"].includes(block.type.name)) return [block];
    const attrs =
      block.type.name === "tableRow"
        ? { ...block.attrs, revision: { insertion: revision } }
        : block.attrs;
    return [
      block.type.create(
        attrs,
        children(block).flatMap((child) => inserted(child, revision)),
        block.marks,
      ),
    ];
  };

  /** A paragraph of both: its words compared, its formatting and its runs'. */
  const paragraph = (p: Node, q: Node): Node => {
    if (p.eq(q) && !refers(q)) return q;
    const attrs = { ...q.attrs };
    if (on("formatting") && !sameProperties(p.attrs, q.attrs))
      attrs.formatChange = { ...record(), previous: propertiesOf(p.attrs) };
    const { x, y, ops } = shared(p, q);
    const out: Node[] = [];
    let deletion: Mark | null = null;
    let insertion: Mark | null = null;
    let format: { previous: string; mark: Mark } | null = null;
    for (const [op, i, j] of ops) {
      if (op !== EQ && !on("whiteSpace")) {
        const { key, nodes } = (op === DEL ? x[i] : y[j]) as Token;
        if (key === "t " || nodes[0]?.type.name === "tab") {
          if (op === INS) out.push(...nodes);
          continue;
        }
      }
      if (op === DEL) {
        format = null;
        deletion ??= reviewMark("deletion");
        out.push(...marked((x[i] as Token).nodes, deletion, true));
        continue;
      }
      if (op === INS) {
        format = null;
        insertion ??= reviewMark("insertion");
        out.push(...marked((y[j] as Token).nodes, insertion, false));
        continue;
      }
      deletion = insertion = null;
      const before = (x[i] as Token).nodes;
      (y[j] as Token).nodes.forEach((node, k) => {
        const was = before[k];
        if (typeof node.attrs.story === "string" && typeof was?.attrs.story === "string")
          pairs.push([was.attrs.story, node.attrs.story]);
        const previous = was ? runMarks(was) : "";
        if (
          !on("formatting") ||
          !was ||
          MARKERS.has(node.type.name) ||
          previous === runMarks(node)
        ) {
          format = null;
          out.push(node);
          return;
        }
        if (format?.previous !== previous)
          format = {
            previous,
            mark: schema.mark("formatChange", { ...record(), previous: JSON.parse(previous) }),
          };
        out.push(node.mark(format.mark.addToSet(node.marks)));
      });
    }
    return q.type.create(attrs, Fragment.fromArray(out), q.marks);
  };

  /** A table of both: row by row when it has the same columns, else deleted and inserted. */
  const table = function* (t: Node, u: Node): Steps<Node[]> {
    if (t.eq(u) && !refers(u)) return [u];
    if ((t.attrs.grid as unknown[]).length !== (u.attrs.grid as unknown[]).length)
      return [...deleted(t), ...inserted(u)];
    const x = children(t);
    const y = children(u);
    const rows = yield* regions(
      diff(x.map(json), y.map(json), budget),
      (i, j) => alike(x[i] as Node, y[j] as Node, words),
      (i) => deletedRow(x[i] as Node),
      (j) => inserted(y[j] as Node)[0] as Node,
      function* (i, j) {
        const row = y[j] as Node;
        const before = x[i] as Node;
        if (before.eq(row) && !refers(row)) return row;
        const cells: Node[] = [];
        for (const [c, cell] of children(row).entries())
          cells.push(
            cell.type.create(
              cell.attrs,
              yield* blocks(children(before.child(c)), children(cell)),
              cell.marks,
            ),
          );
        return row.type.create(row.attrs, cells, row.marks);
      },
    );
    return [u.type.create(u.attrs, rows, u.marks)];
  };

  /** Blocks of both versions compared: the revised ones with what changed tracked. */
  const blocks = function* (all: readonly Node[], y: readonly Node[]): Steps<Node[]> {
    // Tables not compared: the revised document's, as they are.
    const x = on("tables") ? all : all.filter((block) => block.type.name !== "table");
    const key = (block: Node) =>
      block.isTextblock
        ? `p${on("formatting") ? String(block.attrs.style ?? "") : ""}\u0001${keys(tokens(block))
            .filter((k) => k[0] !== "m")
            .join("\u0001")}`
        : json(block);
    const found = yield* regions(
      diff(x.map(key), y.map(key), budget),
      (i, j) => alike(x[i] as Node, y[j] as Node, words),
      (i) => deleted(x[i] as Node),
      (j) => {
        const block = y[j] as Node;
        return block.type.name === "table" && !on("tables") ? [block] : inserted(block);
      },
      function* (i, j) {
        const p = x[i] as Node;
        const q = y[j] as Node;
        if (p.isTextblock && q.isTextblock) return [paragraph(p, q)];
        if (p.type.name === "table" && q.type.name === "table") return yield* table(p, q);
        return p.eq(q) ? [q] : [...deleted(p), ...inserted(q)];
      },
    );
    const out = found.flat();
    return tablesApart(out, record);
  };

  const body = schema.topNodeType.create(null, yield* blocks(children(a.node), children(b.node)));
  // Headers and footers: each section's own with the one the original shows there.
  const gone: { section: number; side: StorySide; variant: StoryVariant; id: string }[] = [];
  if (on("headers"))
    for (const { section, side, variant, ours, theirs, inherits } of headerPlaces(
      a.sections,
      b.sections,
    )) {
      if (theirs && !inherits) {
        pairs.push([ours ?? "", theirs]);
        continue;
      }
      const was = ours && a.stories.get(ours)?.doc;
      // With a section more or less, the one of this number is another: the revised document's.
      if (theirs && a.sections.length !== b.sections.length) continue;
      const is = theirs ? b.stories.get(theirs)?.doc : undefined;
      if (!was || (is && was.eq(is) && !refers(was))) continue;
      // The result has it in this section too: what it says deleted, what shows there now inserted.
      const id = keyOf("stories", ours);
      const content = is
        ? yield* blocks(children(was), children(is))
        : lastKept(children(was).flatMap(deleted));
      kept.stories[id] = {
        ...(kept.stories[id] as StoryJSON),
        content: schema.topNodeType.create(null, content).toJSON(),
      };
      gone.push({ section, side, variant, id });
    }
  // A story compared may hold others (a header's text box).
  const wanted = { header: "headers", footer: "headers", textBox: "textBoxes" } as const;
  for (let pair = pairs.pop(); pair; pair = pairs.pop()) {
    const [ours, theirs] = pair;
    const was = a.stories.get(ours);
    const is = b.stories.get(theirs);
    if (!is || compared.has(theirs)) continue;
    if (!on(is.kind in wanted ? wanted[is.kind as keyof typeof wanted] : "notes")) continue;
    compared.set(theirs, is.doc);
    const content = yield* blocks(was ? children(was.doc) : [], children(is.doc));
    compared.set(theirs, schema.topNodeType.create(null, was ? content : lastKept(content)));
  }
  const stories: Record<string, StoryJSON> = { ...kept.stories, ...b.doc.stories };
  for (const [id, node] of compared)
    stories[id] = { ...(b.doc.stories?.[id] as StoryJSON), content: node.toJSON() };
  const resources = { ...kept.resources, ...b.doc.resources };
  const content = body.toJSON();
  const controls = withoutProtection(b.doc.controls);
  const { controls: _, ...envelope } = b.doc;
  return parseDocument({
    ...envelope,
    ...withHeaders(content, b.doc.section, gone),
    schemaVersion: SCHEMA_VERSION,
    comments: [...b.doc.comments, ...(on("comments") ? comments.kept(anchored) : [])],
    ...(controls ? { controls } : {}),
    ...(Object.keys(resources).length ? { resources } : {}),
    ...(Object.keys(stories).length ? { stories } : {}),
  });
}

/**
 * Word's tables never touch (it would merge them): a deleted one and an inserted one apart, by a
 * paragraph inserted and deleted, which accepting and rejecting both remove. @internal
 */
export function tablesApart(out: Node[], record: () => object): Node[] {
  for (let k = out.length - 1; k > 0; k--)
    if (out[k]?.type.name === "table" && out[k - 1]?.type.name === "table") {
      const revision = { insertion: record(), deletion: record() };
      const { paragraph } = (out[k] as Node).type.schema.nodes;
      out.splice(k, 0, paragraph?.create({ revision }) as Node);
    }
  return out;
}

/** Blocks all inserted or all deleted: the last paragraph's mark is not, as a story keeps one. @internal */
export function lastKept(blocks: Node[]): Node[] {
  const last = blocks.at(-1);
  return last?.isTextblock
    ? [
        ...blocks.slice(0, -1),
        last.type.create({ ...last.attrs, revision: null }, last.content, last.marks),
      ]
    : blocks;
}

/** Whether a block equal in both may still differ: in the notes and boxes it refers to. */
function refers(block: Node): boolean {
  let found = false;
  block.descendants((node) => {
    found ||= typeof node.attrs.story === "string";
    return !found;
  });
  return found;
}

/**
 * Where headers and footers stand in both documents, section by section: where the second has one
 * of its own, with what the first shows there; and where only the first has one of its own, with
 * what the second shows there, from a section before, if anything. @internal
 */
export function* headerPlaces(
  a: readonly SectionJSON[],
  b: readonly SectionJSON[],
): Generator<{
  section: number;
  side: StorySide;
  variant: StoryVariant;
  ours: string | null;
  theirs: string | null;
  /** What the second shows there is not that section's own. */
  inherits: boolean;
}> {
  for (const [section, setup] of b.entries())
    for (const side of ["header", "footer"] as const)
      for (const variant of ["default", "first", "even"] as const) {
        const own = setup[side === "header" ? "headers" : "footers"]?.[variant];
        const ours = storyOfSection(a, section, side, variant);
        const theirs = own ?? storyOfSection(b, section, side, variant)?.id ?? null;
        if (own || ours?.section === section)
          yield { section, side, variant, ours: ours?.id ?? null, theirs, inherits: !own };
      }
}

/** `content` and `section` with a reference to each of `added` in its section's setup. @internal */
export function withHeaders(
  content: NodeJSON,
  section: SectionJSON,
  added: readonly { section: number; side: StorySide; variant: StoryVariant; id: string }[],
): { content: NodeJSON; section: SectionJSON } {
  if (!added.length) return { content, section };
  const add = (setup: SectionJSON, index: number): SectionJSON =>
    added
      .filter((header) => header.section === index)
      .reduce(
        (next, { side, variant, id }) => {
          const key = side === "header" ? "headers" : "footers";
          next[key] = { ...next[key], [variant]: id };
          return next;
        },
        { ...setup },
      );
  let index = 0;
  const blocks = (content.content ?? []).map((block) =>
    block.attrs?.section
      ? {
          ...block,
          attrs: { ...block.attrs, section: add(block.attrs.section as SectionJSON, index++) },
        }
      : block,
  );
  return { content: { ...content, content: blocks }, section: add(section, index) };
}

/** A document's controls without its protection: a comparison's changes are there to be settled. @internal */
export function withoutProtection(controls: FoliDocument["controls"]): FoliDocument["controls"] {
  const { [PROTECTION]: _, ...rest } = controls ?? {};
  return Object.keys(rest).length ? rest : undefined;
}

/** What of two documents' comments is the same, and what the first's are called beside the second's. */
interface MergedComments {
  /** Each comment of the first: its id in the second (one author, date and text), or a free one. */
  readonly ids: ReadonlyMap<number, number>;
  /** Whether an id is that of a comment only the first has. */
  isAdded(id: number): boolean;
  /** Those only the first has whose place was found, or which answer one that is there. */
  kept(anchored: ReadonlySet<number>): CommentJSON[];
}

/** @internal */
export function mergeComments(
  from: readonly CommentJSON[],
  to: readonly CommentJSON[],
): MergedComments {
  const identity = (c: CommentJSON) => JSON.stringify([c.author, c.date ?? "", textOf(c.content)]);
  const there = new Map<string, number[]>();
  for (const comment of to) {
    const key = identity(comment);
    const list = there.get(key);
    if (list) list.push(comment.id);
    else there.set(key, [comment.id]);
  }
  const ids = new Map<number, number>();
  const added = new Set<number>();
  let free = to.reduce((max, c) => Math.max(max, c.id), -1) + 1;
  for (const comment of from) {
    const match = there.get(identity(comment))?.shift();
    if (match === undefined) added.add(free);
    ids.set(comment.id, match ?? free++);
  }
  return {
    ids,
    isAdded: (id) => added.has(id),
    kept: (anchored) => {
      const here = new Set([...anchored, ...to.map((c) => c.id)]);
      return from.flatMap((comment) => {
        const id = ids.get(comment.id) as number;
        const { parent: was, ...rest } = comment;
        const parent = was === undefined ? undefined : ids.get(was);
        if (!added.has(id) || !(here.has(id) || (parent !== undefined && here.has(parent))))
          return [];
        here.add(id);
        return [{ ...rest, id, ...(parent === undefined ? {} : { parent }) }];
      });
    },
  };
}

/** `node` with its comments' markers under their ids of `ids`; one without any as it is. */
function withCommentIds(node: Node, ids: ReadonlyMap<number, number>): Node {
  if (COMMENT_MARKERS.has(node.type.name)) {
    const id = ids.get(node.attrs.id as number);
    return id === undefined || id === node.attrs.id
      ? node
      : node.type.create({ ...node.attrs, id }, null, node.marks);
  }
  let changed = false;
  const content = Array.from({ length: node.childCount }, (_, i) => {
    const child = withCommentIds(node.child(i), ids);
    changed ||= child !== node.child(i);
    return child;
  });
  return changed ? node.type.create(node.attrs, content, node.marks) : node;
}
const textOf = (nodes: readonly NodeJSON[]): string =>
  nodes.map((node) => node.text ?? textOf(node.content ?? [])).join("\n");

/** `document` with its tracked changes accepted, and its body. */
function accepted(document: EditorDocument) {
  // Its protection is for who edits it, not for who compares it.
  const editor = createEditor({ document, protection: "ignore" });
  editor.run(acceptAllChanges());
  return opened(editor);
}
/** What is read of a document to compare it. @internal */
export function opened(editor: Editor): {
  doc: FoliDocument;
  node: Node;
  stories: WordContext["stories"];
  sections: readonly SectionJSON[];
} {
  const { state } = editor;
  return {
    doc: editor.getDocument(),
    node: state.doc,
    stories: (wordContext(state) as WordContext).stories,
    sections: documentSections(state).map(({ setup }) => setup),
  };
}

/** The largest id of a change (anything with an id and an author) in a document, or -1. @internal */
export function maxId(value: unknown): number {
  let max = -1;
  const walk = (v: unknown): void => {
    if (Array.isArray(v)) v.forEach(walk);
    else if (v && typeof v === "object") {
      const o = v as Record<string, unknown>;
      if (typeof o.id === "number" && typeof o.author === "string") max = Math.max(max, o.id);
      Object.values(o).forEach(walk);
    }
  };
  walk(value);
  return max;
}

/** @internal */
export const json = (node: Node) => JSON.stringify(node.toJSON());
/** @internal */
export const runMarks = (node: Node) =>
  JSON.stringify(node.marks.filter((m) => RUN_MARKS.has(m.type.name)).map((m) => m.toJSON()));

/**
 * What a paragraph's content is compared by: words (a text node cut where Word cuts), a field
 * from its start to its end (atomic), each other inline node; with the key telling them apart
 * (`t` text, `f` a field, `n` an object without its formatting, `m` a marker).
 */
interface Token {
  key: string;
  nodes: Node[];
}
const keys = (tokens: readonly Token[]) => tokens.map((t) => t.key);

/** How tokens are cut and told apart. */
interface Cut {
  readonly word: RegExp;
  readonly text: (word: string) => string;
  readonly fields: boolean;
}

function tokenize(block: Node, cut: Cut): Token[] {
  const out: Token[] = [];
  let field: Token | null = null;
  let depth = 0;
  const close = (t: Token) => {
    t.key = cut.fields ? `f${JSON.stringify(t.nodes.map((n) => n.toJSON()))}` : "f";
  };
  block.forEach((node) => {
    const name = node.type.name;
    if (field) {
      field.nodes.push(node);
      if (name === "fieldStart") depth++;
      else if (name === "fieldEnd" && !--depth) {
        close(field);
        field = null;
      }
      return;
    }
    if (name === "fieldStart") {
      field = { key: "", nodes: [node] };
      depth = 1;
      out.push(field);
    } else if (node.isText)
      for (const [word] of (node as TextNode).text.matchAll(cut.word))
        out.push({ key: `t${cut.text(word)}`, nodes: [(node as TextNode).withText(word)] });
    else {
      const { marks: _, ...rest } = node.toJSON();
      // A note or a box is the same by its place: what it says is compared on its own.
      if (rest.attrs && typeof rest.attrs.story === "string")
        rest.attrs = { ...rest.attrs, story: "" };
      out.push({ key: (MARKERS.has(name) ? "m" : "n") + JSON.stringify(rest), nodes: [node] });
    }
  });
  // A field running past the paragraph: what of it is here.
  if (field) close(field);
  return out;
}

/** Whether two blocks of a changed region are one changed block: alike paragraphs, or tables. */
function alike(p: Node, q: Node, wordsOf: (block: Node) => readonly string[]): boolean {
  if (p.type.name === "table" && q.type.name === "table") return true;
  // Rows: of as many cells, and alike in their words as paragraphs are.
  const row = p.type.name === "tableRow" && q.type.name === "tableRow";
  if (row ? p.childCount !== q.childCount : !p.isTextblock || !q.isTextblock) return false;
  // Dice's coefficient over their words: half of them shared.
  const words = (node: Node) => {
    const out: string[] = [];
    const add = (block: Node) => {
      for (const word of wordsOf(block)) out.push(word);
    };
    if (node.isTextblock) add(node);
    else
      node.descendants((child) => {
        if (child.isTextblock) add(child);
        return !child.isTextblock;
      });
    return out;
  };
  const x = words(p);
  const y = words(q);
  if (!x.length && !y.length) return true;
  const count = new Map<string, number>();
  for (const k of x) count.set(k, (count.get(k) ?? 0) + 1);
  let shared = 0;
  for (const k of y) {
    const n = count.get(k);
    if (n) {
      shared++;
      count.set(k, n - 1);
    }
  }
  return (2 * shared) / (x.length + y.length) >= 0.5;
}

/**
 * The output of a diff, its runs of deletions and insertions (a changed region) paired where
 * alike (as many as can be, in order; in order alone when the region is large).
 */
function* regions<T>(
  ops: readonly Op[],
  similar: (i: number, j: number) => boolean,
  del: (i: number) => T,
  ins: (j: number) => T,
  pair: (i: number, j: number) => Steps<T>,
): Steps<T[]> {
  const out: T[] = [];
  let dels: number[] = [];
  let inss: number[] = [];
  const flush = function* (): Steps<void> {
    yield;
    const m = dels.length;
    const n = inss.length;
    if (m && n && m * n <= MAX_PAIRS) {
      const d = dels;
      const s = inss;
      for (const [op, i, j] of lcs(m, n, (i, j) => similar(d[i] as number, s[j] as number)))
        out.push(
          op === EQ
            ? yield* pair(d[i] as number, s[j] as number)
            : op === DEL
              ? del(d[i] as number)
              : ins(s[j] as number),
        );
    } else
      for (let k = 0; k < Math.max(m, n); k++) {
        const i = dels[k];
        const j = inss[k];
        if (i !== undefined && j !== undefined && similar(i, j)) out.push(yield* pair(i, j));
        else {
          if (i !== undefined) out.push(del(i));
          if (j !== undefined) out.push(ins(j));
        }
      }
    dels = [];
    inss = [];
  };
  for (const [op, i, j] of ops) {
    if (op === DEL) dels.push(i);
    else if (op === INS) inss.push(j);
    else {
      if (dels.length || inss.length) yield* flush();
      out.push(yield* pair(i, j));
      if (!(out.length & 63)) yield;
    }
  }
  yield* flush();
  return out;
}

/**
 * A shortest edit of `a` into `b`: what is equal, deleted and inserted, in order. Common ends
 * first; the middle by a longest common subsequence while its table fits the budget, else by
 * patience (the keys found once in each, kept in order) and the gaps between them so, or part by
 * part.
 * @internal
 */
export function diff(a: readonly string[], b: readonly string[], budget = { cells: BUDGET }): Op[] {
  const ids = new Map<string, number>();
  const intern = (k: string) => {
    const n = ids.get(k) ?? ids.size;
    ids.set(k, n);
    return n;
  };
  const x = Int32Array.from(a, intern);
  const y = Int32Array.from(b, intern);
  const out: Op[] = [];
  range(x, y, 0, x.length, 0, y.length, budget, out, true);
  return out;
}

function range(
  x: Int32Array,
  y: Int32Array,
  a0: number,
  a1: number,
  b0: number,
  b1: number,
  budget: { cells: number },
  out: Op[],
  patience: boolean,
): void {
  let head = 0;
  while (a0 + head < a1 && b0 + head < b1 && x[a0 + head] === y[b0 + head]) head++;
  let tail = 0;
  while (a1 - tail > a0 + head && b1 - tail > b0 + head && x[a1 - tail - 1] === y[b1 - tail - 1])
    tail++;
  for (let k = 0; k < head; k++) out.push([EQ, a0 + k, b0 + k]);
  const s = a0 + head;
  const e = a1 - tail;
  const t = b0 + head;
  const f = b1 - tail;
  const m = e - s;
  const n = f - t;
  if (m && n && m * n <= Math.min(MAX_CELLS, budget.cells)) {
    budget.cells -= m * n;
    for (const [op, i, j] of lcs(m, n, (i, j) => x[s + i] === y[t + j]))
      out.push([op, op === INS ? -1 : s + i, op === DEL ? -1 : t + j]);
  } else if (m && n && patience) {
    let i = s;
    let j = t;
    for (const [p, q] of anchors(x, y, s, e, t, f)) {
      range(x, y, i, p, j, q, budget, out, false);
      out.push([EQ, p, q]);
      i = p + 1;
      j = q + 1;
    }
    range(x, y, i, e, j, f, budget, out, false);
  } else {
    // Nothing that occurs once to go by: a table of a part, moved along both by half of it.
    let [i, j] = [s, t];
    while (i < e && j < f) {
      const [w, h] = [Math.min(WINDOW, e - i), Math.min(WINDOW, f - j)];
      if (w * h > budget.cells) break;
      budget.cells -= w * h;
      const [from, to] = [i, j];
      const half = [w < e - i ? i + w / 2 : e, h < f - j ? j + h / 2 : f] as const;
      const ops = lcs(w, h, (r, c) => x[from + r] === y[to + c]);
      // Less than that is what any two texts share: the spaces, and some words in order.
      const isAlike = ops.filter(([op]) => op === EQ).length >= 0.75 * Math.min(w, h);
      for (const [op, r, c] of isAlike ? ops : []) {
        if (i >= half[0] || j >= half[1]) break;
        out.push([op, op === INS ? -1 : from + r, op === DEL ? -1 : to + c]);
        if (op !== INS) i++;
        if (op !== DEL) j++;
      }
      if (isAlike) continue;
      for (; i < half[0]; i++) out.push([DEL, i, -1]);
      for (; j < half[1]; j++) out.push([INS, -1, j]);
    }
    for (; i < e; i++) out.push([DEL, i, -1]);
    for (; j < f; j++) out.push([INS, -1, j]);
  }
  for (let k = 0; k < tail; k++) out.push([EQ, e + k, f + k]);
}

/** The keys found once in `x[s..e)` and once in `y[t..f)`, the longest run of them in order. */
function anchors(
  x: Int32Array,
  y: Int32Array,
  s: number,
  e: number,
  t: number,
  f: number,
): [number, number][] {
  const inX = new Map<number, number>();
  for (let i = s; i < e; i++) inX.set(x[i] as number, inX.has(x[i] as number) ? -1 : i);
  const inY = new Map<number, number>();
  for (let j = t; j < f; j++) inY.set(y[j] as number, inY.has(y[j] as number) ? -1 : j);
  const pairs: [number, number][] = [];
  for (let i = s; i < e; i++) {
    const j = inY.get(x[i] as number);
    if (inX.get(x[i] as number) === i && j !== undefined && j >= 0) pairs.push([i, j]);
  }
  // The longest increasing run of `j` (patience sorting).
  const tops: number[] = [];
  const back = new Int32Array(pairs.length).fill(-1);
  pairs.forEach(([, j], k) => {
    let lo = 0;
    let hi = tops.length;
    while (lo < hi) {
      const mid = (lo + hi) >> 1;
      if ((pairs[tops[mid] as number] as [number, number])[1] < j) lo = mid + 1;
      else hi = mid;
    }
    if (lo) back[k] = tops[lo - 1] as number;
    tops[lo] = k;
  });
  const run: [number, number][] = [];
  for (let k = tops.length ? (tops[tops.length - 1] as number) : -1; k >= 0; k = back[k] as number)
    run.push(pairs[k] as [number, number]);
  return run.reverse();
}

/** A longest common subsequence of `m` and `n` items by `eq`, as operations in order. */
/** @internal */
export function lcs(m: number, n: number, eq: (i: number, j: number) => boolean): Op[] {
  const w = n + 1;
  const table = new Uint32Array((m + 1) * w);
  for (let i = m - 1; i >= 0; i--)
    for (let j = n - 1; j >= 0; j--)
      table[i * w + j] = eq(i, j)
        ? (table[(i + 1) * w + j + 1] as number) + 1
        : Math.max(table[(i + 1) * w + j] as number, table[i * w + j + 1] as number);
  const out: Op[] = [];
  let i = 0;
  let j = 0;
  while (i < m && j < n) {
    if (eq(i, j) && table[i * w + j] === (table[(i + 1) * w + j + 1] as number) + 1)
      out.push([EQ, i++, j++]);
    else if ((table[(i + 1) * w + j] as number) >= (table[i * w + j + 1] as number))
      out.push([DEL, i++, -1]);
    else out.push([INS, -1, j++]);
  }
  while (i < m) out.push([DEL, i++, -1]);
  while (j < n) out.push([INS, -1, j++]);
  return out;
}
