/**
 * Word's Outline view (37.5): the body's paragraphs by their outline level (a heading style's
 * level, else the paragraph's own), promoted, demoted and moved with what they hold.
 */
import type { Node } from "../model/index.js";
import type { Mappable } from "../transform/index.js";
import { rearrange } from "../transform/rearrange.js";
import { chainCommands } from "./dialogs.js";
import { headingLevel } from "./fieldupdate.js";
import { closeHistory } from "./history.js";
import { TextSelection } from "./selection.js";
import type { Command, EditorState } from "./state.js";
import { trackedMove, trackState, trackTransaction, untracked } from "./track.js";
import { setComments, storyBody, type WordContext, wordContext } from "./word.js";
import { setOutlineLevel, setStyleNamed } from "./wordformat.js";

/** A paragraph's level in the outline: 1 to 9, or null for body text. */
function levelOf(word: WordContext, node: Node): number | null {
  if (node.type.name !== "paragraph") return null;
  const heading = headingLevel(word, node);
  if (heading !== null) return heading;
  const outline = word.resolver.paragraph(node.attrs).paragraph.outlineLevel;
  return outline !== null && outline < 9 ? outline + 1 : null;
}

/** One of the body's blocks as the Outline view lists it. */
export interface OutlineItem {
  /** Before the block. */
  pos: number;
  /** The block (the same node while it is unchanged, moved or not). */
  node: Node;
  /** 1 to 9 for a heading (a heading style's level, else the paragraph's outline level); null for body text. */
  level: number | null;
  /** Its text (a tracked deletion's left out); a table's is "", content Foli keeps opaque its label. */
  text: string;
  /** A table (body text, moved with its heading). */
  table: boolean;
}

/** A block's text as it reads with its tracked deletions accepted. */
function shownText(node: Node): string {
  if (node.type.name === "opaqueBlock") return String(node.attrs.label ?? "");
  let text = "";
  node.descendants((child) => {
    if (child.isText && !child.marks.some((m) => m.type.name === "deletion")) text += child.text;
    return true;
  });
  return text;
}

/** The outline by body tree and styles: a selection moving does not list the body again. */
const listed = new WeakMap<Node, { styles: unknown; items: OutlineItem[] }>();

/** The body's blocks in order, each with its outline level (Word's Outline view). */
export function outlineItems(state: EditorState): OutlineItem[] {
  const body = storyBody(state)?.state ?? state;
  const word = wordContext(body);
  if (!word) return [];
  const known = listed.get(body.doc);
  if (known && known.styles === word.envelope.styles) return known.items;
  const items: OutlineItem[] = [];
  body.doc.forEach((node, pos) => {
    const table = node.type.name === "table";
    items.push({
      pos,
      node,
      level: levelOf(word, node),
      text: table ? "" : shownText(node),
      table,
    });
  });
  listed.set(body.doc, { styles: word.envelope.styles, items });
  return items;
}

/** The outline level (1 to 9) of the paragraph the caret is in; null for body text. */
export function outlineLevelAt(state: EditorState): number | null {
  const word = wordContext(state);
  if (!word || storyBody(state)) return null;
  const { $from } = state.selection;
  const block = $from.depth ? $from.node(1) : null;
  return block ? levelOf(word, block) : null;
}

/** The body's top-level blocks the selection touches, with their positions. */
function selectedBlocks(state: EditorState): { node: Node; pos: number }[] {
  const { doc, selection } = state;
  const out: { node: Node; pos: number }[] = [];
  // A caret (an empty selection) is in one block; a range in each it reaches into.
  const end = Math.max(selection.to, selection.from + 1);
  doc.forEach((node, pos) => {
    if (pos + node.nodeSize > selection.from && pos < end) out.push({ node, pos });
  });
  return out;
}

/** `command` only where it changes the document (a chain whose steps all refused does not). */
const changing =
  (command: Command): Command =>
  (state, dispatch) => {
    let made: Parameters<NonNullable<Parameters<Command>[1]>>[0] | null = null;
    if (!command(state, (tr) => (made = tr)) || !made) return false;
    const tr = made as Parameters<NonNullable<Parameters<Command>[1]>>[0];
    if (!tr.docChanged) return false;
    // Each its own undo step, however quickly they follow each other (as Word's).
    dispatch?.(tr.setMeta(closeHistory, true));
    return true;
  };

/** A command that keeps the selection where it is: the first of a chain, so the chain's ends there. */
const keepSelection: Command = (state, dispatch) => {
  dispatch?.(state.tr.setSelection(state.selection));
  return true;
};

/** A command putting the caret in the paragraph at `pos` (mapped through the chain before it). */
const caretIn =
  (pos: number): Command =>
  (state, dispatch) => {
    dispatch?.(state.tr.setSelection(TextSelection.create(state.doc, pos + 1)));
    return true;
  };

/**
 * Word's Promote and Demote (Alt+Shift+Left and Right in its Outline view) on the paragraphs of
 * the selection, each from its own level: a heading (a heading style) one level up or down in
 * Heading 1 to 9 (Word's built-in styles, added when the document has none); a paragraph given
 * its level directly through its outline level; body text promoted becomes a heading of the level
 * of the heading before it (Heading 1 at the start), and is left as it is by Demote. One undo
 * step; false when no paragraph would change.
 */
export function changeOutlineLevel(by: 1 | -1): Command {
  return (state, dispatch) => {
    const word = wordContext(state);
    if (!word || storyBody(state)) return false;
    const blocks = selectedBlocks(state).filter((b) => b.node.type.name === "paragraph");
    if (!blocks.length) return false;
    // The level of the heading before the first selected paragraph (for body text promoted).
    let before = 1;
    state.doc.forEach((node, pos) => {
      const l = pos < (blocks[0]?.pos ?? 0) ? levelOf(word, node) : null;
      if (l !== null) before = l;
    });
    const steps: Command[] = [];
    for (const { node, pos } of blocks) {
      const level = levelOf(word, node);
      let change: Command | null = null;
      if (level === null) {
        if (by < 0) change = setStyleNamed(`heading ${before}`);
      } else if (level + by >= 1 && level + by <= 9) {
        change =
          headingLevel(word, node) !== null
            ? setStyleNamed(`heading ${level + by}`)
            : setOutlineLevel(level + by - 1);
      }
      if (level !== null) before = change ? level + by : level;
      if (change) steps.push(caretIn(pos), change);
    }
    if (!steps.length) return false;
    return changing(chainCommands([keepSelection, ...steps]))(state, dispatch);
  };
}

/**
 * Word's Demote to Body Text: the selected paragraphs in the Normal style, an outline level given
 * them directly taken away. One undo step.
 */
export const demoteToBodyText: Command = (state, dispatch) => {
  const word = wordContext(state);
  if (!word || storyBody(state)) return false;
  const blocks = selectedBlocks(state).filter(
    (b) => b.node.type.name === "paragraph" && levelOf(word, b.node) !== null,
  );
  if (!blocks.length) return false;
  const steps = blocks.flatMap(({ pos }) => [
    caretIn(pos),
    setStyleNamed("Normal"),
    setOutlineLevel(null),
  ]);
  return changing(chainCommands([keepSelection, ...steps]))(state, dispatch);
};

/** How many fields are open at `pos` (a position between the body's blocks). */
function fieldDepth(doc: Node, pos: number): number {
  let depth = 0;
  doc.nodesBetween(0, pos, (node, at) => {
    if (at >= pos) return false;
    if (node.type.name === "fieldStart") depth++;
    if (node.type.name === "fieldEnd" && depth) depth--;
    return true;
  });
  return depth;
}

/** Markers that open and close a range by id, which a move must not part. */
const RANGES: Readonly<Record<string, [string, string]>> = {
  commentStart: ["comment", "start"],
  commentEnd: ["comment", "end"],
  bookmarkStart: ["bookmark", "start"],
  bookmarkEnd: ["bookmark", "end"],
};

/**
 * Whether `blocks` hold a range's start without its end (or the reverse), or half a field;
 * `fieldsOnly`: half a field.
 * @internal
 */
export function partsRanges(blocks: readonly Node[], fieldsOnly = false): boolean {
  const open = new Map<string, number>();
  let fields = 0;
  let fieldEnds = 0;
  for (const block of blocks)
    block.descendants((node) => {
      const range = RANGES[node.type.name];
      if (range && !fieldsOnly) {
        const key = `${range[0]}:${String(node.attrs.id)}`;
        open.set(key, (open.get(key) ?? 0) + (range[1] === "start" ? 1 : -1));
      }
      if (node.type.name === "fieldStart") fields++;
      if (node.type.name === "fieldEnd") {
        if (fields) fields--;
        else fieldEnds++;
      }
      return true;
    });
  return fields > 0 || fieldEnds > 0 || [...open.values()].some((n) => n !== 0);
}

/**
 * Word's Move Up and Move Down (Alt+Shift+Up and Down) in its Outline view: the body's blocks of
 * the selection, with what a heading among them holds (every block after it to the next heading
 * of its level or above), go before the block before them or after the one after them: a
 * heading's neighbour at its level with what that holds, else that one block. (Word moves an
 * expanded heading alone; here a heading always takes what it holds, as a collapsed one does.)
 * Not across a section's end, not parting a comment's, bookmark's or field's range, not a
 * footnote's or endnote's reference while tracking, and not where Word's rules forbid it (a table
 * after a table, a table last). One undo step; the selection moves with what it is in.
 */
export function moveOutlineItem(direction: -1 | 1): Command {
  return (state, dispatch) => {
    try {
      return move(state, direction, dispatch);
    } catch {
      // A selection or document the move cannot work with: no move.
      return false;
    }
  };
}

function move(state: EditorState, direction: -1 | 1, dispatch: Parameters<Command>[1]): boolean {
  const word = wordContext(state);
  if (!word || storyBody(state)) return false;
  const { doc, selection } = state;
  // The levels as the outline has them (kept per tree: a dry run per render is cheap).
  const blocks = outlineItems(state);
  const levelAt = (i: number) => blocks[i]?.level ?? 10;
  /** Where the unit starting at `i` ends (exclusive): a heading's holds what is below it. */
  const unitEnd = (i: number) => {
    const level = blocks[i]?.level;
    if (level === null || level === undefined) return i + 1;
    let j = i + 1;
    while (j < blocks.length && levelAt(j) > level) j++;
    return j;
  };
  const posAt = (i: number) =>
    i < blocks.length ? (blocks[i] as { pos: number }).pos : doc.content.size;
  // The selected blocks, widened to what each heading among them holds.
  const first = blocks.findIndex((b) => b.pos + b.node.nodeSize > selection.from);
  if (first < 0) return false;
  let last = first;
  while (last + 1 < blocks.length && posAt(last + 1) < selection.to) last++;
  let end = last + 1;
  for (let i = first; i <= last; i++) end = Math.max(end, unitEnd(i));
  const here = blocks[first] as { level: number | null };
  let from: number;
  let to: number;
  let insertAt: number;
  if (direction < 0) {
    if (first === 0) return false;
    // The neighbour before: a heading of this one's level with what it holds, else one block.
    let start = first - 1;
    if (here.level !== null) {
      let k = first - 1;
      while (k >= 0 && levelAt(k) > here.level) k--;
      if (k >= 0 && blocks[k]?.level === here.level) start = k;
    }
    from = posAt(first);
    to = posAt(end);
    insertAt = posAt(start);
  } else {
    if (end >= blocks.length) return false;
    const next = end;
    const nextEnd =
      here.level !== null && blocks[next]?.level === here.level ? unitEnd(next) : next + 1;
    from = posAt(first);
    to = posAt(end);
    insertAt = posAt(nextEnd);
  }
  return "recorded" in relocate(state, from, to, insertAt, true, dispatch);
}

/**
 * Moves the body's blocks between `from` and `to` (positions between its blocks) to `at` (such a
 * position outside them), as Move Up and Move Down do (`moveOutlineItem`): one undo step, a
 * tracked move while tracking (a deletion and an insertion when they hold a table, nothing
 * recorded for one's own insertion), the selection moving with what it is in. Refused (false)
 * where those refuse: a section's end, half a comment's, bookmark's or field's range, into or
 * out of a field's result, a content control's blocks parted, a table after a table or last, a
 * note's reference while tracking. Unlike Move Up and Down, the blocks may cross a section's
 * end, but not hold one.
 */
export function moveBlocks(from: number, to: number, at: number): Command {
  return (state, dispatch) => {
    const plan = planned(state, from, to, at, dispatch);
    return !!plan && "recorded" in plan;
  };
}

/** Why `moveBlocks` refuses a move: not between the body's blocks or among the moved ones (`place`), a section's end, half a comment's, bookmark's or field's range, a note's reference while tracking, into or out of a field's result, Word's table rules, a content control parted. */
export type MoveRefused = "place" | "section" | "range" | "note" | "field" | "table" | "control";

/**
 * What `moveBlocks(from, to, at)` would do, without doing it: why it refuses, or how tracking
 * records it (`move`, Word's `w:moveFrom`/`w:moveTo`; `deletion`, a deletion and an insertion,
 * when the blocks hold a table; `none`, tracking off or all of it one's own insertion).
 */
export function moveBlocksPlan(
  state: EditorState,
  from: number,
  to: number,
  at: number,
): { refused: MoveRefused } | { recorded: "move" | "deletion" | "none" } {
  return planned(state, from, to, at, undefined) ?? { refused: "place" };
}

function planned(
  state: EditorState,
  from: number,
  to: number,
  at: number,
  dispatch: Parameters<Command>[1],
): ReturnType<typeof relocate> | null {
  const word = wordContext(state);
  if (!word || storyBody(state) || from >= to || (at >= from && at <= to)) return null;
  try {
    // Between the body's blocks only.
    if ([from, to, at].some((pos) => state.doc.resolve(pos).depth !== 0)) return null;
    return relocate(state, from, to, at, false, dispatch);
  } catch {
    return null;
  }
}

/**
 * shortcut: a move across more than this (about 100 pages) goes out as a deletion and an
 * insertion, which lose what someone types in the moved blocks at that moment, as the one step
 * would send all the text between; a step that names the two places would do for both.
 */
const MAX_REARRANGED = 400_000;

function relocate(
  state: EditorState,
  from: number,
  to: number,
  insertAt: number,
  outline: boolean,
  dispatch: Parameters<Command>[1],
): { refused: MoveRefused } | { recorded: "move" | "deletion" | "none" } {
  const { doc, selection } = state;
  const direction = insertAt < from ? -1 : 1;
  const moved: Node[] = [];
  doc.nodesBetween(from, to, (node, pos) => {
    if (pos >= from) moved.push(node);
    return false;
  });
  const span = direction < 0 ? [insertAt, to] : [from, insertAt];
  const crossed: Node[] = [];
  doc.nodesBetween(span[0] as number, span[1] as number, (node, pos) => {
    if (pos >= (span[0] as number)) crossed.push(node);
    return false;
  });
  // A section's end stays where it is: in the outline, a block ending a section moves no other
  // across it; elsewhere, it does not move.
  if ((outline ? crossed : moved).some((node) => node.attrs.section)) return { refused: "section" };
  if (partsRanges(moved)) return { refused: "range" };
  // Not out of, nor into, a field's result (a table of contents' lines, rebuilt on update).
  if (fieldDepth(doc, from) || fieldDepth(doc, insertAt)) return { refused: "field" };
  const slice = doc.slice(from, to).content;
  const tr = state.tr;
  const [start0, end0] = span as [number, number];
  if (!trackState(state)?.on && end0 - start0 <= MAX_REARRANGED) {
    // One step that knows what moved: what someone types in it meanwhile goes with it.
    const [before, after] = [doc.slice(start0, from).content, doc.slice(to, end0).content];
    const content = direction < 0 ? slice.append(before) : after.append(slice);
    tr.step(rearrange(doc, start0, end0, content));
  } else if (direction < 0) {
    tr.delete(from, to);
    tr.insert(insertAt, slice);
  } else {
    tr.insert(insertAt, slice);
    tr.delete(from, to);
  }
  // Word's rules: no table right after a table, none last.
  const out = tr.doc;
  let tables = out.lastChild?.type.name === "table";
  out.forEach((node, _pos, index) => {
    if (index && node.type.name === "table" && out.child(index - 1).type.name === "table")
      tables = true;
  });
  if (tables) return { refused: "table" };
  // A content control around blocks stays one run of them (no block moved into or out of it).
  const runs = new Map<string, number>();
  let parted = false;
  out.forEach((node, _pos, index) => {
    for (const id of (node.attrs.controls as string[] | null) ?? []) {
      const lastSeen = runs.get(id);
      if (lastSeen !== undefined && lastSeen !== index - 1) parted = true;
      runs.set(id, index);
    }
  });
  if (parted) return { refused: "control" };
  // The selection with what it is in: what moved by the move's shift, the rest as the steps map it.
  const shift = direction < 0 ? insertAt - from : insertAt - to;
  const inside = (pos: number) => pos >= from && pos <= to;
  const mapping: Mappable = {
    map: (pos, assoc) => (inside(pos) ? pos + shift : tr.mapping.map(pos, assoc)),
    mapResult: (pos, assoc) =>
      inside(pos)
        ? { pos: pos + shift, deleted: false, recover: null }
        : tr.mapping.mapResult(pos, assoc),
  };
  tr.setSelection(selection.map(out, mapping));
  // While tracking, a move as Word records it, unless all of it is one's own insertion (which
  // simply moves, nothing recorded at the old place) or it holds a table.
  const records = recordsDeletion(state, moved);
  if (records) tr.setMeta(trackedMove, true);
  tr.setMeta(closeHistory, true);
  // What tracking makes of it, to say how it is recorded: the old end left as deleted, or gone.
  const made = trackState(state)?.on ? trackTransaction(state, tr) : null;
  const start = made ? made.mapping.map(from, 1) : 0;
  const end = made ? made.mapping.map(to, -1) : 0;
  const left: { node: Node; pos: number }[] = [];
  made?.doc.nodesBetween(start, end, (node, pos) => {
    if (pos >= start && (NOTE.has(node.type.name) || COMMENT.has(node.type.name)))
      left.push({ node, pos });
    return true;
  });
  // shortcut: a note's reference is not moved where its old end stays (both ends would hold it,
  // which Word reads as a damaged file); a move giving the new end a copy of the note would.
  if (left.some(({ node }) => NOTE.has(node.type.name))) return { refused: "note" };
  const recorded = records ? "move" : end > start ? "deletion" : "none";
  if (!dispatch) return { recorded };
  if (!made || !left.length) {
    dispatch(tr);
    return { recorded };
  }
  // A comment's anchors at both ends, as Word writes a move: the old end's (left as deleted) for
  // a copy of the comment and its replies under new ids, so that rejecting the move gives it back
  // there (two anchors of one id are a file Word calls damaged). Tracked here, so that the
  // renumbering is not.
  const envelope = wordContext(state)?.envelope;
  if (!envelope) return { refused: "place" };
  let next = Math.max(0, ...envelope.comments.map((c) => c.id)) + 1;
  const ids = new Map<number, number>();
  const anchored = new Set(left.map(({ node }) => node.attrs.id as number));
  for (const c of envelope.comments)
    if (anchored.has(c.id) || (c.parent !== undefined && anchored.has(c.parent)))
      ids.set(c.id, next++);
  for (const { node, pos } of left)
    made.setNodeMarkup(pos, node.type, {
      ...node.attrs,
      id: ids.get(node.attrs.id as number) ?? node.attrs.id,
    });
  const copies = envelope.comments
    .filter((c) => ids.has(c.id))
    .map(({ ext: _, ...c }) => ({
      ...c,
      id: ids.get(c.id) as number,
      ...(c.parent !== undefined ? { parent: ids.get(c.parent) ?? c.parent } : {}),
    }));
  setComments(made, envelope.comments, [...envelope.comments, ...copies]);
  dispatch(made.setMeta(untracked, true));
  return { recorded };
}

const NOTE = new Set(["noteReference"]);
const COMMENT = new Set(["commentStart", "commentEnd", "commentReference"]);
/** Whether `block` holds a node of one of `types`. */
const holds = (block: Node, types: ReadonlySet<string>): boolean => {
  let found = false;
  block.descendants((node) => {
    found ||= types.has(node.type.name);
    return !found;
  });
  return found;
};

/**
 * Whether tracking would record deleting `blocks` as a move: they hold what is not one's own
 * insertion, and no table (rows are inserted and deleted, `w:trPr` has no move: such a move is
 * recorded as a deletion and an insertion).
 */
function recordsDeletion(state: EditorState, blocks: readonly Node[]): boolean {
  const track = trackState(state);
  if (!track?.on || blocks.some((b) => b.type.name === "table")) return false;
  const own = (author: unknown) => author === track.author;
  let recorded = false;
  const visit = (node: Node) => {
    if (node.isTextblock) {
      const revision = node.attrs.revision as { insertion?: { author: string } } | null;
      if (!own(revision?.insertion?.author)) recorded = true;
    } else if (
      // Text, and inline content that is not a marker (a note's reference, a picture).
      (node.isText || (node.isInline && !/^(bookmark|comment|control)/.test(node.type.name))) &&
      !node.marks.some((m) => m.type.name === "insertion" && own(m.attrs.author))
    )
      recorded = true;
    return !recorded;
  };
  for (const block of blocks) {
    // An empty paragraph: its mark is all there is to record.
    if (block.isTextblock && !block.childCount) visit(block);
    else block.descendants(visit);
  }
  return recorded;
}
