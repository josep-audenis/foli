/**
 * Word's Outline view (37.5): the body's paragraphs by their outline level (a heading style's
 * level, else the paragraph's own), promoted, demoted and moved with what they hold.
 */
import type { Node } from "../model/index.js";
import { headingLevel } from "./fieldupdate.js";
import { TextSelection } from "./selection.js";
import type { Command, EditorState } from "./state.js";
import { storyBody, type WordContext, wordContext } from "./word.js";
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
  /** 1 to 9 for a heading (a heading style's level, else the paragraph's outline level); null for body text. */
  level: number | null;
  /** Its text; "" for a table. */
  text: string;
  /** A table (body text, moved with its heading). */
  table: boolean;
}

/** The body's blocks in order, each with its outline level (Word's Outline view). */
export function outlineItems(state: EditorState): OutlineItem[] {
  const body = storyBody(state)?.state ?? state;
  const word = wordContext(body);
  if (!word) return [];
  const out: OutlineItem[] = [];
  body.doc.forEach((node, pos) => {
    const table = node.type.name === "table";
    out.push({ pos, level: levelOf(word, node), text: table ? "" : node.textContent, table });
  });
  return out;
}

/** The outline level (1 to 9) of the paragraph the caret is in; null for body text. */
export function outlineLevelAt(state: EditorState): number | null {
  const word = wordContext(state);
  if (!word || storyBody(state)) return null;
  const { $from } = state.selection;
  const block = $from.depth ? $from.node(1) : null;
  return block ? levelOf(word, block) : null;
}

/**
 * Word's Promote and Demote (Alt+Shift+Left and Right in its Outline view) on the paragraphs of
 * the selection: a heading (a heading style) goes one level up or down in Heading 1 to 9 (Word's
 * built-in styles, added when the document has none); a paragraph given its level directly
 * changes its outline level; body text promoted becomes a heading of the level of the heading
 * before it (Heading 1 at the start), demoted it stays body text. One undo step.
 */
export function changeOutlineLevel(by: 1 | -1): Command {
  return (state, dispatch) => {
    const word = wordContext(state);
    if (!word || storyBody(state)) return false;
    const { doc, selection } = state;
    const blocks: { node: Node; pos: number }[] = [];
    doc.forEach((node, pos) => {
      if (
        pos + node.nodeSize > selection.from &&
        pos < selection.to &&
        node.type.name === "paragraph"
      )
        blocks.push({ node, pos });
    });
    if (!blocks.length) return false;
    const first = blocks[0] as { node: Node; pos: number };
    const level = levelOf(word, first.node);
    const heading = headingLevel(word, first.node);
    if (level === null) {
      if (by > 0) return false;
      // Body text promoted: the level of the heading before it.
      let before = 1;
      doc.forEach((node, pos) => {
        if (pos >= first.pos) return;
        const l = levelOf(word, node);
        if (l !== null) before = l;
      });
      return setStyleNamed(`heading ${before}`)(state, dispatch);
    }
    const next = level + by;
    if (next < 1 || next > 9) return false;
    if (heading !== null) return setStyleNamed(`heading ${next}`)(state, dispatch);
    return setOutlineLevel(next - 1)(state, dispatch);
  };
}

/** Word's Demote to Body Text: the selected paragraphs in the Normal style, no outline level. */
export const demoteToBodyText: Command = (state, dispatch) => {
  const word = wordContext(state);
  if (!word || storyBody(state) || outlineLevelAt(state) === null) return false;
  return setStyleNamed("Normal")(state, dispatch);
};

/**
 * Word's Move Up and Move Down (Alt+Shift+Up and Down) in its Outline view: the body's block the
 * caret is in, with what it holds when it is a heading (every block after it to the next heading
 * of its level or above), goes before the one before it or after the one after it: a heading's
 * neighbour at its level with what that holds, else the block next to it. Not across a section's
 * end, and not where Word's rules forbid it (a table after a table, a table last). One undo step;
 * the selection moves with it.
 */
export function moveOutlineItem(direction: -1 | 1): Command {
  return (state, dispatch) => {
    const word = wordContext(state);
    if (!word || storyBody(state)) return false;
    const { doc, selection } = state;
    const blocks: { node: Node; pos: number; level: number | null }[] = [];
    doc.forEach((node, pos) => {
      blocks.push({ node, pos, level: levelOf(word, node) });
    });
    const at = blocks.findIndex((b) => b.pos + b.node.nodeSize > selection.from);
    const here = blocks[at];
    if (!here) return false;
    /** Where the unit starting at `i` ends (exclusive): a heading's holds what is below it. */
    const unitEnd = (i: number) => {
      const level = blocks[i]?.level;
      if (level === null || level === undefined) return i + 1;
      let j = i + 1;
      while (j < blocks.length && ((blocks[j] as { level: number | null }).level ?? 10) > level)
        j++;
      return j;
    };
    const end = unitEnd(at);
    let from: number;
    let to: number;
    let insertAt: number;
    if (direction < 0) {
      if (at === 0) return false;
      // The neighbour before: a heading of this one's level with what it holds, else one block.
      let start = at - 1;
      if (here.level !== null) {
        let k = at - 1;
        while (k >= 0 && ((blocks[k] as { level: number | null }).level ?? 10) > here.level) k--;
        if (k >= 0 && blocks[k]?.level === here.level) start = k;
      }
      from = (blocks[at] as { pos: number }).pos;
      to = end < blocks.length ? (blocks[end] as { pos: number }).pos : doc.content.size;
      insertAt = (blocks[start] as { pos: number }).pos;
    } else {
      if (end >= blocks.length) return false;
      const next = blocks[end] as { level: number | null };
      const nextEnd = here.level !== null && next.level === here.level ? unitEnd(end) : end + 1;
      from = (blocks[at] as { pos: number }).pos;
      to = (blocks[end] as { pos: number }).pos;
      insertAt =
        nextEnd < blocks.length ? (blocks[nextEnd] as { pos: number }).pos : doc.content.size;
    }
    const moved = doc.slice(from, to);
    // A section's end stays where it is: a block ending a section moves no other across it.
    const span = direction < 0 ? [insertAt, to] : [from, insertAt];
    let crosses = false;
    doc.nodesBetween(span[0] as number, span[1] as number, (node, pos) => {
      if (pos >= (span[0] as number) && node.attrs.section) crosses = true;
      return false;
    });
    if (crosses) return false;
    const tr = state.tr;
    if (direction < 0) {
      tr.delete(from, to);
      tr.insert(insertAt, moved.content);
    } else {
      tr.insert(insertAt, moved.content);
      tr.delete(from, to);
    }
    // Word's rules: no table right after a table, none last.
    const out = tr.doc;
    let refused = out.lastChild?.type.name === "table";
    out.forEach((node, _pos, index) => {
      if (index && node.type.name === "table" && out.child(index - 1).type.name === "table")
        refused = true;
    });
    if (refused) return false;
    // The selection where its text went.
    const shift = direction < 0 ? insertAt - from : insertAt - to;
    const anchor = selection.anchor + shift;
    const head = selection.head + shift;
    tr.setSelection(TextSelection.create(out, anchor, head));
    dispatch?.(tr);
    return true;
  };
}
