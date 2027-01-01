/**
 * Word's Reviewing Pane (56.2): every tracked change of a document, in the body and in each
 * header, footer, note and text box, as the lines a pane lists. What one person did in one go is
 * one line (several paragraphs typed or deleted together, a move's two ends).
 */
import type { Node } from "../model/index.js";
import type { SectionJSON } from "../v3/document.js";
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

/** The list each line was read in, and of each list the line of every change, in order. */
const lists = new WeakMap<ReviewEntry, readonly ReviewEntry[]>();
const linesOf = new WeakMap<readonly ReviewEntry[], readonly ReviewEntry[]>();

function entriesOf(
  changes: readonly Change[],
  story: string | null,
  part: ReviewEntry["part"],
): ReviewEntry[] {
  type Open = { -readonly [K in keyof ReviewEntry]: ReviewEntry[K] } & { ids: number[] };
  const out: Open[] = [];
  const lines: Open[] = [];
  /** The line each kind's next change may go on, and each move's. */
  const open = new Map<string, Open>();
  const moves = new Map<string, { entry: Open; placed: boolean }>();
  for (const c of changes) {
    const family = JOINS[c.kind] ?? c.kind;
    const moved = c.move === null ? undefined : moves.get(c.move);
    if (moved) {
      lines.push(moved.entry);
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
      lines.push(before);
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
    lines.push(entry);
    if (c.move !== null) moves.set(c.move, { entry, placed: family === "insertion" });
    else open.set(family, entry);
  }
  for (const entry of out) lists.set(entry, out);
  linesOf.set(out, lines);
  return out;
}

const indexes = new WeakMap<readonly ReviewEntry[], Map<string, ReviewEntry[]>>();
/** Of each line, which it is of those with the same kind and id. */
const turns = new WeakMap<ReviewEntry, Map<string, number>>();
/** The lines of a list by kind and id. */
function byChange(list: readonly ReviewEntry[]): Map<string, ReviewEntry[]> {
  let index = indexes.get(list);
  if (index) return index;
  index = new Map();
  for (const entry of list) {
    const turn = new Map<string, number>();
    for (const id of new Set(entry.ids)) {
      const key = `${familyOf(entry.kind)} ${id}`;
      const lines = index.get(key) ?? [];
      turn.set(key, lines.length);
      lines.push(entry);
      index.set(key, lines);
    }
    turns.set(entry, turn);
  }
  indexes.set(list, index);
  return index;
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
 * What balloons can show of a top-level block, from the block's start: text moved away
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
/** The lines of one part: `tree` is its. @internal */
export function entriesIn(
  tree: Node,
  section: SectionJSON | undefined,
  story: string | null,
  part: ReviewEntry["part"],
): readonly ReviewEntry[] {
  let found = kept.get(tree);
  if (found?.section !== section || found?.entries[0]?.story !== story) {
    found = { section, entries: entriesOf(trackedChanges(tree, section), story, part) };
    kept.set(tree, found);
  }
  return found.entries;
}

/** An entry to settle: with its place, only what is there. */
export type EntryToSettle = Pick<ReviewEntry, "story" | "ids"> &
  Partial<Pick<ReviewEntry, "kind" | "from" | "to">>;

const familyOf = (kind: ReviewEntryKind): string => JOINS[kind as ChangeKind] ?? kind;

/**
 * The line of `now`, a part's list, that `entry` is by its change `id`. One id can be on several
 * (a text typed in, a file that repeats ids): while they are as many as in the list `entry` was
 * read in, the one whose turn it is, as text typed before them moves them all; else the nearest
 * to where it was.
 */
function lineNow(
  entry: EntryToSettle,
  id: number,
  now: readonly ReviewEntry[],
): ReviewEntry | undefined {
  const { kind, from = 0 } = entry;
  const key = `${kind && familyOf(kind)} ${id}`;
  const list = lists.get(entry as ReviewEntry);
  const was = list && byChange(list).get(key);
  const lines = kind ? (byChange(now).get(key) ?? []) : now.filter((line) => line.ids.includes(id));
  if (was?.length === lines.length) return lines[turns.get(entry as ReviewEntry)?.get(key) ?? -1];
  let nearest = lines[0];
  for (const line of lines)
    if (Math.abs(line.from - from) < Math.abs((nearest as ReviewEntry).from - from)) nearest = line;
  return nearest;
}

/** Where a line read before is in `entries` (`reviewList`) read again; -1: gone. */
export function placeOfEntry(entry: ReviewEntry, entries: readonly ReviewEntry[]): number {
  const same = entries.indexOf(entry);
  const first = same < 0 ? entries.find((e) => e.story === entry.story) : undefined;
  const line = first && lineNow(entry, entry.ids[0] as number, lists.get(first) ?? entries);
  return line ? entries.indexOf(line) : same;
}

/**
 * The changes of one part that `wanted` are about, a move's both ends: `all` its changes, `now`
 * its lines. Of an entry with its place, only those of its own line. @internal
 */
export function changesOfEntries(
  all: readonly Change[],
  now: readonly ReviewEntry[],
  wanted: readonly EntryToSettle[],
): Change[] {
  /** The changes meant wherever they are, and those of each line. */
  const anywhere = new Set<number>();
  const meant = new Map<ReviewEntry, Set<number>>();
  for (const entry of wanted)
    for (const id of entry.ids) {
      if (entry.from === undefined) {
        anywhere.add(id);
        continue;
      }
      const line = lineNow(entry, id, now);
      if (line) meant.set(line, (meant.get(line) ?? new Set()).add(id));
    }
  const lines = linesOf.get(now) ?? [];
  const isMeant = (c: Change, i: number) =>
    anywhere.has(c.id) || !!meant.get(lines[i] as ReviewEntry)?.has(c.id);
  const moves = new Set<string>();
  for (const [i, c] of all.entries()) if (c.move !== null && isMeant(c, i)) moves.add(c.move);
  return all.filter((c, i) => (c.move === null ? isMeant(c, i) : moves.has(c.move)));
}

/**
 * Every tracked change of the document, the headers', footers', notes' and text boxes' after the
 * body's, as the lines of Word's Reviewing Pane. From a story's editor too: the whole document's.
 */
export function reviewList(state: EditorState): readonly ReviewEntry[] {
  const body = storyBody(state)?.state ?? state;
  const context = wordContext(body);
  const stories = [...(context?.stories ?? [])];
  const inStories = PARTS.flatMap((part) =>
    stories
      .filter(([, s]) => s.kind === part)
      .flatMap(([id, s]) => entriesIn(s.doc, undefined, id, part)),
  );
  const own = entriesIn(body.doc, context?.envelope.section, null, "body");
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
