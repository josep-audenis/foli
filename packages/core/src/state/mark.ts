/**
 * What Word keeps on a paragraph's mark, and the marks typed text must not take: shared by the
 * transaction (deleting across paragraphs) and the commands. No imports from the state module
 * (it is imported by it).
 */
import type { Mark, Node } from "../model/index.js";
import type { Step } from "../transform/steps.js";
import type { Transform } from "../transform/transform.js";

/**
 * Attributes the paragraph mark carries in Word (schema v3): the section break, the mark's
 * tracked change and the paragraph's own attributes (`w14:paraId`). Whichever paragraph keeps
 * the mark keeps them.
 * @internal
 */
export const MARK_ATTRS = ["section", "revision", "formatChange", "attributes"] as const;

/** Inline nodes that stand between runs: bookmarks and comment ranges. */
const MARKERS = new Set([
  "bookmarkStart",
  "bookmarkEnd",
  "commentStart",
  "commentEnd",
  "controlStart",
  "controlEnd",
]);

/**
 * After a join, or a deletion across paragraphs, the merged paragraph at `pos` ends with the
 * last paragraph's mark, as in Word: it takes that paragraph's mark attributes (deleting a
 * section break merges its section into the next one). When the first paragraph left nothing
 * (it was empty, or deleted from its start), it is gone: the last one stays whole, as in Word.
 * `tail` is where the content kept of the last one starts in it (a deletion into it). Nothing for
 * a schema without them (v2).
 * @internal
 */
export function keepLastMark(tr: Transform, pos: number, last: Node, tail = 0): void {
  const merged = tr.doc.nodeAt(pos);
  if (!merged?.isTextblock || !Object.hasOwn(merged.attrs, "revision")) return;
  // What the first paragraph left, bookmarks and comment ranges aside (headings often start
  // with a bookmark).
  let left = false;
  merged.content.cut(0, merged.content.size - (last.content.size - tail)).forEach((child) => {
    if (!MARKERS.has(child.type.name)) left = true;
  });
  if (!left) {
    if (merged.type !== last.type || JSON.stringify(merged.attrs) !== JSON.stringify(last.attrs))
      tr.setNodeMarkup(pos, last.type, last.attrs);
    return;
  }
  const attrs = { ...merged.attrs };
  let changed = false;
  for (const key of MARK_ATTRS) {
    // Schema v2 has none of them: both sides null, nothing changes.
    const value = last.attrs[key] ?? null;
    if (JSON.stringify(attrs[key] ?? null) === JSON.stringify(value)) continue;
    attrs[key] = value;
    changed = true;
  }
  if (changed) tr.setNodeMarkup(pos, merged.type, attrs);
}

/**
 * Steps that give a paragraph a formatting somebody asked for (find's, 54.3). While tracking, a
 * step on a paragraph just joined is the join's own and is left out; these are not.
 * @internal
 */
export const givenSteps = new WeakSet<Step>();

/** Tracked-change marks: typed or pasted text is not part of someone's recorded change. */
const REVIEW_MARKS = new Set(["insertion", "deletion", "formatChange"]);

/**
 * The marks text typed among `marks` gets: without tracked-change marks, never part of
 * someone's recorded change. While tracking, the typing is recorded as the typist's own
 * insertion afterwards (`track.ts`).
 */
export function typedMarks(marks: readonly Mark[]): readonly Mark[] {
  return marks.some((m) => REVIEW_MARKS.has(m.type.name))
    ? marks.filter((m) => !REVIEW_MARKS.has(m.type.name))
    : marks;
}
