import type { Node, NodeJSON } from "../model/index.js";
import type { EditorState } from "./state.js";
import { wordContext } from "./word.js";

/** What Word's Word Count dialog shows, without what only the pages know (lines, pages). */
export interface WordCount {
  /** Runs of characters between spaces (an em dash does not split a word, as in Word). */
  words: number;
  /** Characters but spaces, tabs and breaks. */
  characters: number;
  /** Characters with spaces and tabs. */
  charactersWithSpaces: number;
  /** Paragraphs with some text. */
  paragraphs: number;
}

export interface CountOptions {
  /** Only this range of the body; default: the whole body. */
  from?: number | undefined;
  to?: number | undefined;
  /** Only the selection (its ranges: a cell selection's selected cells). */
  selection?: boolean | undefined;
  /** Text boxes, footnotes and endnotes too, as Word's "Include textboxes, footnotes and endnotes". */
  notes?: boolean | undefined;
}

/**
 * The count of a paragraph, or of all that a node holds, by node: an edit makes new nodes of its
 * paragraph and what holds it only, so the rest is not read again (48.5).
 */
const counted = new WeakMap<Node, Readonly<WordCount>>();

const none = (): WordCount => ({
  words: 0,
  characters: 0,
  charactersWithSpaces: 0,
  paragraphs: 0,
});
function add(count: WordCount, more: Readonly<WordCount>): void {
  count.words += more.words;
  count.characters += more.characters;
  count.charactersWithSpaces += more.charactersWithSpaces;
  count.paragraphs += more.paragraphs;
}
function countText(count: WordCount, text: string): void {
  if (!text.trim()) return;
  count.paragraphs++;
  count.words += text.split(/\s+/u).filter(Boolean).length;
  count.characters += [...text.replace(/\s+/gu, "")].length;
  count.charactersWithSpaces += [...text.replace(/[\r\n]/gu, "")].length;
}
const deleted = (marks: readonly { type: { name: string } | string }[] | undefined) =>
  marks?.some((m) => (typeof m.type === "string" ? m.type : m.type.name) === "deletion") ?? false;
/** What a leaf that is not text adds: a line break splits words, a tab is a character. */
const leaf = (type: string) => (type === "hardBreak" ? "\n" : type === "tab" ? "\t" : "");

/** The count of `node`'s content between `from` and `to`, positions in it; kept when it is all. */
function countIn(node: Node, from: number, to: number): Readonly<WordCount> {
  const whole = from <= 0 && to >= node.content.size;
  const known = whole ? counted.get(node) : undefined;
  if (known) return known;
  const count = none();
  let text = "";
  node.forEach((child, start) => {
    if (start + child.nodeSize <= from || start >= to) return;
    if (!node.isTextblock) add(count, countIn(child, from - start - 1, to - start - 1));
    else if (!child.isText) text += leaf(child.type.name);
    else if (!deleted(child.marks))
      text += (child.text ?? "").slice(Math.max(0, from - start), to - start);
  });
  countText(count, text);
  if (whole) counted.set(node, Object.freeze(count));
  return count;
}

/**
 * Counts the document's words, characters and paragraphs as Word's Word Count does: the body (or
 * a range of it, or the selection), its notes on request; text of tracked deletions is not
 * counted, insertions are (Word's count with changes shown). Field codes, bookmarks, comment and
 * control ends are not text; a line break separates words, a tab is a character with spaces.
 * Each paragraph is counted once and kept until it changes: cheap to call after every change.
 */
export function countWords(state: EditorState, options: CountOptions = {}): WordCount {
  const { doc } = state;
  if (
    options.from === undefined &&
    options.to === undefined &&
    !options.selection &&
    !options.notes
  )
    return countIn(doc, 0, doc.content.size);
  const count = none();
  const ranges = options.selection
    ? state.selection.ranges
    : [{ from: options.from ?? 0, to: options.to ?? doc.content.size }];
  for (const { from, to } of ranges) add(count, countIn(doc, from, to));
  if (options.notes) {
    const stories = wordContext(state)?.envelope.stories ?? {};
    const walk = (node: NodeJSON): string => {
      if (node.type === "text") return deleted(node.marks) ? "" : (node.text ?? "");
      if (!node.content) return leaf(node.type);
      const inner = node.content.map(walk).join("");
      if (node.type !== "paragraph") return inner;
      countText(count, inner);
      return "";
    };
    // The body's boxes, not one deleted as a tracked change (a header's counts with the header,
    // which the count leaves out).
    const boxes = new Set<string>();
    state.doc.descendants((node) => {
      if ((node.type.name === "textBox" || node.type.name === "shape") && node.attrs.story)
        if (!deleted(node.marks)) boxes.add(String(node.attrs.story));
      return true;
    });
    for (const [id, story] of Object.entries(stories))
      if (
        (story.kind === "textBox" && boxes.has(id)) ||
        ((story.kind === "footnote" || story.kind === "endnote") &&
          (story.noteType ?? "normal") === "normal")
      )
        walk(story.content);
  }
  return count;
}
