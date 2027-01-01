/**
 * Word's Reviewing Pane (56.2): every tracked change of a document, in the body and in each
 * header, footer, note and text box, as the lines a pane lists. What one person did in one go is
 * one line (several paragraphs typed or deleted together, a move's two ends).
 */
import type { Node } from "../model/index.js";
import { RUN_PROPERTY_MARKS } from "../v3/schema.js";
import { type Change, type ChangeKind, changesOfBlock, trackedChanges } from "./review.js";
import type { EditorState } from "./state.js";
import { RECORDED, TABLE_RECORDED } from "./track.js";
import { type Story, storyBody, wordContext } from "./word.js";

/** What a line of the Reviewing Pane is about. */
export type ReviewEntryKind = ChangeKind | "move";

/** A line of the Reviewing Pane. */
export interface ReviewEntry {
  readonly kind: ReviewEntryKind;
  /** The story it is in; null: the body. */
  readonly story: string | null;
  readonly part: "body" | Story["kind"];
  /** The ids of its changes (`Change.id`). */
  readonly ids: readonly number[];
  readonly author: string;
  readonly date: string | null;
  /** Where it is, in its part's own tree; of a move, where it was moved to. */
  readonly from: number;
  readonly to: number;
}

/** A property a formatting change changed: `value` now (null: taken off). */
export interface ChangedProperty {
  /** The run mark's or attribute's name in the document (`bold`, `fontSize`, `indent`). */
  readonly name: string;
  readonly value: unknown;
}

const PARTS: readonly Story["kind"][] = ["header", "footer", "footnote", "endnote", "textBox"];
const JOINS: Partial<Record<ChangeKind, "insertion" | "deletion">> = {
  insertion: "insertion",
  paragraphInsertion: "insertion",
  deletion: "deletion",
  paragraphDeletion: "deletion",
};
/** To the minute, as Word tells one go from the next. */
const minute = (date: string | null) => date?.slice(0, 16) ?? null;

function entriesOf(
  changes: readonly Change[],
  story: string | null,
  part: ReviewEntry["part"],
): ReviewEntry[] {
  type Open = { -readonly [K in keyof ReviewEntry]: ReviewEntry[K] } & { ids: number[] };
  const out: Open[] = [];
  /** The line each kind's next change may go on, and each move's. */
  const open = new Map<string, Open>();
  const moves = new Map<string, { entry: Open; placed: boolean }>();
  for (const c of changes) {
    const family = JOINS[c.kind] ?? c.kind;
    const moved = c.move === null ? undefined : moves.get(c.move);
    if (moved) {
      if (!moved.entry.ids.includes(c.id)) moved.entry.ids.push(c.id);
      // Where it went, once that is met: the first line found may be where it came from.
      if (family === "insertion") {
        moved.entry.from = moved.placed ? moved.entry.from : c.from;
        moved.entry.to = c.to;
        moved.placed = true;
      } else if (!moved.placed) moved.entry.to = c.to;
      continue;
    }
    const before = open.get(family);
    const goesOn =
      before &&
      c.move === null &&
      before.author === c.author &&
      // The next paragraph's text starts one place after its predecessor's mark (two after its
      // text); a change elsewhere is a line of its own, of one command too (a Replace All's).
      c.from - before.to <= 2 &&
      (before.ids.at(-1) === c.id || (!!JOINS[c.kind] && minute(before.date) === minute(c.date)));
    if (before && goesOn) {
      if (before.ids.at(-1) !== c.id) before.ids.push(c.id);
      before.to = Math.max(before.to, c.to);
      // A paragraph's mark with text in it: a line about text.
      if (c.kind === "insertion" || c.kind === "deletion") before.kind = c.kind;
      continue;
    }
    const entry: Open = {
      kind: c.move === null ? c.kind : "move",
      story,
      part,
      ids: [c.id],
      author: c.author,
      date: c.date,
      from: c.from,
      to: c.to,
    };
    out.push(entry);
    if (c.move !== null) moves.set(c.move, { entry, placed: family === "insertion" });
    else open.set(family, entry);
  }
  return out;
}

/** @internal The lines of a balloon: what left the line, and what was formatted. */
const IN_BALLOONS = new Set<ChangeKind>([
  "deletion",
  "paragraphDeletion",
  "rowDeletion",
  "formatting",
  "paragraphFormatting",
  "sectionFormatting",
  "tableFormatting",
]);

const balloons = new WeakMap<Node, readonly ReviewEntry[]>();

/**
 * @internal What balloons can show of a top-level block, from the block's start: text moved away
 * as a `move`, where it was.
 */
export function balloonEntries(block: Node): readonly ReviewEntry[] {
  let found = balloons.get(block);
  if (!found) {
    const changes = changesOfBlock(block).filter((c) => IN_BALLOONS.has(c.kind));
    found = [
      ...entriesOf(
        changes.filter((c) => c.move === null),
        null,
        "body",
      ),
      ...entriesOf(
        changes.filter((c) => c.move !== null),
        null,
        "body",
      ),
    ];
    balloons.set(block, found);
  }
  return found;
}

/** Each part's lines, kept while it stays as it is. */
const kept = new WeakMap<Node, { section: unknown; entries: readonly ReviewEntry[] }>();

/**
 * Every tracked change of the document, the headers', footers', notes' and text boxes' after the
 * body's, as the lines of Word's Reviewing Pane. From a story's editor too: the whole document's.
 */
export function reviewList(state: EditorState): readonly ReviewEntry[] {
  const body = storyBody(state)?.state ?? state;
  const context = wordContext(body);
  const list = (tree: Node, story: string | null, part: ReviewEntry["part"]) => {
    const section = story === null ? context?.envelope.section : undefined;
    let found = kept.get(tree);
    if (found?.section !== section || found?.entries[0]?.story !== story) {
      found = { section, entries: entriesOf(trackedChanges(tree, section), story, part) };
      kept.set(tree, found);
    }
    return found.entries;
  };
  const stories = [...(context?.stories ?? [])];
  const inStories = PARTS.flatMap((part) =>
    stories.filter(([, s]) => s.kind === part).flatMap(([id, s]) => list(s.doc, id, part)),
  );
  const own = list(body.doc, null, "body");
  return inStories.length ? [...own, ...inStories] : own;
}

const treeOf = (state: EditorState, story: string | null): Node | undefined => {
  const body = storyBody(state)?.state ?? state;
  return story === null ? body.doc : wordContext(body)?.stories.get(story)?.doc;
};

/** The text an entry of `reviewList` covers, at most `limit` characters (paragraphs as spaces). */
export function entryText(
  state: EditorState,
  { story, from, to }: Pick<ReviewEntry, "story" | "from" | "to">,
  limit = 200,
): string {
  const tree = treeOf(state, story);
  if (!tree || to > tree.content.size) return "";
  let text = "";
  tree.nodesBetween(from, to, (node, pos) => {
    if (text.length > limit) return false;
    if (node.isTextblock && text && !text.endsWith(" ")) text += " ";
    if (node.isText) text += node.text?.slice(Math.max(0, from - pos), to - pos);
    else if (node.type.name === "tab" || node.type.name === "hardBreak") text += " ";
    return true;
  });
  return text.length > limit ? `${[...text.slice(0, limit)].join("").trimEnd()}…` : text.trim();
}

const RUN_MARKS: ReadonlySet<string> = new Set(RUN_PROPERTY_MARKS);
const same = (a: unknown, b: unknown) => JSON.stringify(a ?? null) === JSON.stringify(b ?? null);

/** What a formatting entry of `reviewList` changed, as its first text or node has it now. */
export function changedProperties(
  state: EditorState,
  { story, from, to, kind }: Pick<ReviewEntry, "story" | "from" | "to" | "kind">,
): ChangedProperty[] {
  const tree = treeOf(state, story);
  if (!tree || to > tree.content.size) return [];
  if (kind === "formatting") {
    let now: readonly { type: { name: string }; attrs: Record<string, unknown> }[] | null = null;
    tree.nodesBetween(from, to, (node) => {
      if (!now && node.isInline && node.marks.some((m) => m.type.name === "formatChange"))
        now = node.marks;
      return !now;
    });
    const marks = (now ?? []) as readonly {
      type: { name: string };
      attrs: Record<string, unknown>;
    }[];
    const record = marks.find((m) => m.type.name === "formatChange")?.attrs.previous;
    const previous = new Map(
      ((record ?? []) as { type: string; attrs?: unknown }[]).map((m) => [m.type, m.attrs ?? {}]),
    );
    const out: ChangedProperty[] = [];
    for (const { type, attrs } of marks) {
      if (!RUN_MARKS.has(type.name)) continue;
      // The record leaves defaults out, the mark has them: compared as the mark has them.
      const was = previous.get(type.name);
      previous.delete(type.name);
      const full = was && { ...defaultsOf(attrs, was), ...(was as object) };
      if (!was || !sameKeys(attrs, full as Record<string, unknown>))
        out.push({ name: type.name, value: attrs });
    }
    for (const name of previous.keys()) out.push({ name, value: null });
    return out;
  }
  const node =
    kind === "tableFormatting"
      ? tree.nodeAt(from)
      : kind === "paragraphFormatting"
        ? tree.resolve(from).parent
        : null;
  const keys = node && (node.isTextblock ? RECORDED : TABLE_RECORDED[node.type.name]);
  const before = (node?.attrs.formatChange as { previous?: Record<string, unknown> } | null)
    ?.previous;
  if (!node || !keys || !before) return [];
  return keys
    .filter((key) => !same(before[key], node.attrs[key]))
    .map((name) => ({ name, value: node.attrs[name] ?? null }));
}

/** The attributes of `attrs` that `was` does not say, as a mark leaves them out: null. */
const defaultsOf = (attrs: Record<string, unknown>, was: unknown) =>
  Object.fromEntries(
    Object.keys(attrs)
      .filter((key) => !Object.hasOwn(was as object, key))
      .map((key) => [key, key === "value" ? true : null]),
  );
const sameKeys = (a: Record<string, unknown>, b: Record<string, unknown>) =>
  Object.keys(a).every((key) => same(a[key], b[key]));
