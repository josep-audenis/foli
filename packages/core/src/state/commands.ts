import {
  type Attrs,
  FoliDocumentError,
  Fragment,
  type Mark,
  type MarkType,
  type Node,
  type NodeType,
  type ResolvedPos,
  Slice,
} from "../model/index.js";
import { isSafeLink } from "../schema.js";
import { TransformError } from "../transform/index.js";
import type { SectionJSON } from "../v3/document.js";
import { attempt } from "./attempt.js";
import { making } from "./change.js";
import { openDialog } from "./dialogs.js";
import { fieldOfPart, fieldSelection, isFieldPart } from "./fields.js";
import { closeHistory, redo, undo } from "./history.js";
import { openLinkEditor } from "./links.js";
import { keepLastMark, typedMarks } from "./mark.js";
import { formattedState, orNumbers } from "./numbering.js";
import { absorbSection } from "./sections.js";
import { AllSelection, marksAt, NodeSelection, Selection, TextSelection } from "./selection.js";
import {
  type Command,
  defaultTextblockType,
  type EditorState,
  Plugin,
  type Transaction,
} from "./state.js";
import { CellSelection, deleteAcrossTables, emptyCells, keepTablesApart } from "./tables.js";
import { deletionHidden, reviewLook, trackState } from "./track.js";
import { redoOrRepeat } from "./undolist.js";
import {
  isMarker,
  isOpaque,
  isWordToggle,
  selectionAt,
  splitAttrs,
  toggledCaretMarks,
  toggleRanges,
  wordContext,
  wordToggleActive,
} from "./word.js";
import {
  clearFormatting,
  defaultParagraphStyleOf,
  setParagraphStyle,
  setStyleNamed,
  stepFontSize,
  toggleFormattingPane,
  toggleStylesPane,
  toggleVerticalAlign,
} from "./wordformat.js";

export type DeleteUnit = "char" | "word";

/**
 * Stands in for leaf nodes (one position each) in text measurements. A line feed, because
 * grapheme rules never join it with a following combining mark (U+FFFC would be).
 */
const LEAF = "\n";
const graphemes = new Intl.Segmenter(undefined, { granularity: "grapheme" });
const words = new Intl.Segmenter(undefined, { granularity: "word" });

/** `state` with a caret at `pos` (a command then runs as if the caret were there). */
function at(state: EditorState, pos: number): EditorState {
  return pos === state.selection.head
    ? state
    : state.apply(state.tr.setSelection(TextSelection.create(state.doc, pos)));
}

function caret(state: EditorState): ResolvedPos | null {
  const { selection } = state;
  return selection.empty && selection instanceof TextSelection ? selection.$head : null;
}

export const deleteSelection: Command = (state, dispatch) => {
  if (state.selection.empty) return false;
  return attempt(state, dispatch, (tr) => deleteSelectionKeepingTables(tr));
};

/**
 * Deletes `tr`'s selection; across a table's edge it takes whole rows (or empties cells), never
 * joining text across the edge (`deleteAcrossTables`), and Word's table rules hold after it.
 * Selected cells are emptied (`onlyAnchorCell`: just the anchor cell, what typing or pasting
 * over them does), the caret left in the anchor cell.
 */
export function deleteSelectionKeepingTables(tr: Transaction, onlyAnchorCell = false): void {
  const selection = tr.selection;
  if (selection instanceof CellSelection) {
    // Selected cells are emptied (typing empties the anchor cell only), the caret in the anchor.
    const anchor = selection.anchor;
    emptyCells(tr, onlyAnchorCell ? [anchor] : selection.cells);
    tr.setSelection(Selection.near(tr.doc.resolve(tr.mapping.map(anchor, 1) + 1), 1));
    return;
  }
  const { from, to } = selection;
  if (!deleteAcrossTables(tr, from, to)) tr.deleteSelection();
  else tr.setSelection(Selection.near(tr.doc.resolve(tr.mapping.map(from, -1)), 1));
  keepTablesApart(tr);
}

/** Replaces the selection with text, using stored marks or the marks at the selection start. */
export function insertText(text: string): Command {
  return (state, dispatch) => {
    if (!text) return false;
    const { selection } = state;
    if (selectedBlock(state)) {
      // Typing over a selected block (a rule) replaces it with a paragraph of the text.
      return replaceSelectedBlock(
        state,
        dispatch,
        state.schema.text(text, state.storedMarks ?? []),
      );
    }
    if (
      !(selection instanceof AllSelection) &&
      !(selection instanceof CellSelection) &&
      !selection.$from.parent.inlineContent
    )
      return false;
    return attempt(state, dispatch, (tr) => {
      // Over cells, the text typed into the anchor cell keeps that cell's first text's marks.
      const $from =
        selection instanceof CellSelection
          ? Selection.near(state.doc.resolve(selection.anchor + 1), 1).$from
          : selection.$from;
      const marks =
        state.storedMarks ??
        (selection.empty ? marksAt($from) : ($from.nodeAfter?.marks ?? marksAt($from)));
      if (!selection.empty) deleteSelectionKeepingTables(tr, true);
      const $pos = tr.selection.$from;
      if (!$pos.parent.inlineContent) throw new TransformError("No text where the selection was");
      const allowed = typedMarks(marks).filter((mark) =>
        $pos.parent.type.allowsMarkType(mark.type),
      );
      tr.insertText(text, $pos.pos, $pos.pos, allowed);
      tr.setSelection(TextSelection.create(tr.doc, $pos.pos + text.length));
    });
  };
}

/**
 * Insert ▸ Symbol (35.1): `text` at the selection as typed, in `font` when given, as Word's Symbol
 * dialog writes a symbol of a font: its Latin fonts (`w:ascii`, `w:hAnsi`) set to it, the run's
 * other fonts kept. Without a font (Word's "(normal text)") it is the text's own font.
 */
export function insertSymbol(text: string, font?: string | null): Command {
  return (state, dispatch) => {
    const type = font ? state.schema.marks.font : undefined;
    return insertText(text)(
      state,
      dispatch &&
        ((tr) => {
          if (type) {
            const to = tr.selection.from;
            const from = to - text.length;
            const own = tr.doc.nodeAt(from)?.marks.find((m) => m.type === type);
            const attrs = {
              ...own?.attrs,
              ascii: font,
              hAnsi: font,
              hint: null,
              asciiTheme: null,
              hAnsiTheme: null,
            };
            tr.addMark(from, to, type.create(attrs));
          }
          // A step of its own, as Word's: not joined to typing around it.
          dispatch(tr.setMeta(closeHistory, true));
        }),
    );
  };
}

/**
 * Length (in positions) of the last grapheme or word before `$pos` in its textblock. With
 * `textOnly` (schema v3) a word stops at the inline node before it (a tab, a break, a field, a
 * marker): those go one per key, as Word deletes them; the node itself counts as one position.
 */
function backwardExtent($pos: ResolvedPos, unit: DeleteUnit, textOnly = false): number {
  let from = 0;
  if (textOnly && unit === "word")
    $pos.parent.forEach((child, offset) => {
      if (!child.isText && offset < $pos.parentOffset) from = offset + child.nodeSize;
    });
  if (from === $pos.parentOffset && from > 0) return 1;
  const text = $pos.parent.textBetween(from, $pos.parentOffset, "", LEAF);
  if (unit === "char") return [...graphemes.segment(text)].pop()?.segment.length ?? 0;
  const segments = [...words.segment(text)];
  let length = 0;
  while (segments.length && !segments[segments.length - 1]?.isWordLike)
    length += segments.pop()?.segment.length ?? 0;
  return length + (segments.pop()?.segment.length ?? 0);
}

/** Length of the first grapheme or word after `$pos` in its textblock (`textOnly`: as backward). */
function forwardExtent($pos: ResolvedPos, unit: DeleteUnit, textOnly = false): number {
  let to = $pos.parent.content.size;
  if (textOnly && unit === "word")
    $pos.parent.forEach((child, offset) => {
      if (!child.isText && offset >= $pos.parentOffset && offset < to) to = offset;
    });
  if (to === $pos.parentOffset && to < $pos.parent.content.size) return 1;
  const text = $pos.parent.textBetween($pos.parentOffset, to, "", LEAF);
  const segments = [...(unit === "char" ? graphemes : words).segment(text)];
  if (unit === "char") return segments[0]?.segment.length ?? 0;
  let length = 0;
  while (segments.length && !segments[0]?.isWordLike)
    length += segments.shift()?.segment.length ?? 0;
  return length + (segments.shift()?.segment.length ?? 0);
}

/**
 * Content a tracked change deleted (still in the document until accepted) that Backspace and
 * Delete step over: all of it while tracking, else what the view does not show.
 */
function skipsDeleted(state: EditorState): (node: Node) => boolean {
  const track = trackState(state);
  const look = reviewLook(state);
  return (node) => {
    const deletion = node.marks.find((m) => m.type.name === "deletion");
    return !!deletion && (track?.on === true || deletionHidden(look, deletion.attrs.author));
  };
}

/**
 * Backspace or Delete arriving at a field's marker (`node`, at `pos`) selects the field whole, as
 * Word does: the next press deletes it. False for anything else, and a marker without a field.
 */
function selectFieldAt(
  state: EditorState,
  dispatch: ((tr: Transaction) => void) | undefined,
  node: Node | null | undefined,
  pos: number,
): boolean {
  if (!isFieldPart(node)) return false;
  const field = fieldOfPart(state.doc, pos);
  if (!field || field.deleted) return false;
  dispatch?.(state.tr.setSelection(fieldSelection(state.doc, field)));
  return true;
}

/** Backspace: deletes the selection, else the previous character or word, else joins with the previous block. */
export function deleteBackward(unit: DeleteUnit = "char"): Command {
  return (state, dispatch) => {
    if (!state.selection.empty) return deleteSelection(state, dispatch);
    const found = caret(state);
    if (!found) return false;
    // Invisible markers (a bookmark, a comment's range) stay: the character before them goes.
    // While tracking, so does text already deleted: Backspace deletes what is before it.
    const word = wordContext(state);
    const skips = skipsDeleted(state);
    let $pos = found;
    while ($pos.parentOffset > 0) {
      const before = $pos.nodeBefore;
      if (before && skips(before)) $pos = state.doc.resolve($pos.pos - before.nodeSize);
      else if (selectFieldAt(state, dispatch, before, $pos.pos - 1)) return true;
      else if (isMarker(word, before)) $pos = state.doc.resolve($pos.pos - 1);
      else break;
    }
    if ($pos.parentOffset === 0) return joinBackward(at(state, $pos.pos), dispatch);
    if (isOpaque(word, $pos.nodeBefore)) {
      const node = $pos.nodeBefore as Node;
      dispatch?.(state.tr.setSelection(selectionAt(state, $pos.pos - node.nodeSize)));
      return true;
    }
    const size = backwardExtent($pos, unit, word !== null);
    return attempt(state, dispatch, (tr) => tr.delete($pos.pos - size, $pos.pos));
  };
}

/** Delete: deletes the selection, else the next character or word, else joins with the next block. */
export function deleteForward(unit: DeleteUnit = "char"): Command {
  return (state, dispatch) => {
    if (!state.selection.empty) return deleteSelection(state, dispatch);
    const found = caret(state);
    if (!found) return false;
    const word = wordContext(state);
    const skips = skipsDeleted(state);
    let $pos = found;
    while ($pos.parentOffset < $pos.parent.content.size) {
      const after = $pos.nodeAfter;
      if (after && skips(after)) $pos = state.doc.resolve($pos.pos + after.nodeSize);
      else if (selectFieldAt(state, dispatch, after, $pos.pos)) return true;
      else if (isMarker(word, after)) $pos = state.doc.resolve($pos.pos + 1);
      else break;
    }
    if ($pos.parentOffset === $pos.parent.content.size)
      return joinForward(at(state, $pos.pos), dispatch);
    if (isOpaque(word, $pos.nodeAfter)) {
      dispatch?.(state.tr.setSelection(selectionAt(state, $pos.pos)));
      return true;
    }
    const size = forwardExtent($pos, unit, word !== null);
    return attempt(state, dispatch, (tr) => tr.delete($pos.pos, $pos.pos + size));
  };
}

/**
 * `first` was joined with the next paragraph at `pos`: if its mark ended a section, the next one
 * takes over. While tracking the mark stays, recorded as deleted: accepting it does this.
 */
function sectionBreakGone(state: EditorState, tr: Transaction, first: Node, pos: number): void {
  const section = first.attrs.section as SectionJSON | null | undefined;
  if (section && !trackState(state)?.on) absorbSection(state, tr, section, pos);
}

/**
 * At the start of a textblock: merges it into the previous textblock, or selects a previous
 * opaque block (a table), as Word does. Does nothing at the start of the first block.
 */
export const joinBackward: Command = (state, dispatch) => {
  const $pos = caret(state);
  if (!$pos?.parent.isTextblock || $pos.parentOffset > 0 || $pos.depth < 1) return false;
  const index = $pos.index($pos.depth - 1);
  if (index === 0) return false;
  const before = $pos.node($pos.depth - 1).child(index - 1);
  const boundary = $pos.before();
  if (before.isTextblock)
    return attempt(state, dispatch, (tr) => {
      tr.join(boundary);
      // The merged paragraph ends with this one's mark (schema v3: its section break).
      keepLastMark(tr, boundary - before.nodeSize, $pos.parent);
      sectionBreakGone(state, tr, before, boundary - before.nodeSize);
    });
  // A table: the caret goes to the end of its last cell, as Word moves into it.
  if (before.type.name === "table") {
    dispatch?.(state.tr.setSelection(Selection.near(state.doc.resolve(boundary - 1), -1)));
    return true;
  }
  if (isOpaque(wordContext(state), before)) {
    dispatch?.(state.tr.setSelection(selectionAt(state, boundary - before.nodeSize)));
    return true;
  }
  return false;
};

/**
 * At the end of a textblock: merges the next textblock into it, or selects a next opaque block.
 */
export const joinForward: Command = (state, dispatch) => {
  const $pos = caret(state);
  if (!$pos?.parent.isTextblock || $pos.parentOffset < $pos.parent.content.size || $pos.depth < 1) {
    return false;
  }
  const after = $pos.node($pos.depth - 1).maybeChild($pos.index($pos.depth - 1) + 1);
  if (!after) return false;
  const boundary = $pos.after();
  if (after.isTextblock) {
    return attempt(state, dispatch, (tr) => {
      tr.join(boundary);
      keepLastMark(tr, $pos.before(), after);
      sectionBreakGone(state, tr, $pos.parent, $pos.before());
    });
  }
  // A table: the caret goes to the start of its first cell.
  if (after.type.name === "table") {
    dispatch?.(state.tr.setSelection(Selection.near(state.doc.resolve(boundary + 1), 1)));
    return true;
  }
  if (isOpaque(wordContext(state), after)) {
    dispatch?.(state.tr.setSelection(selectionAt(state, boundary)));
    return true;
  }
  return false;
};

/**
 * Enter: splits the textblock at the selection. Splitting at the end of a non-default block
 * (a heading) starts a normal paragraph. Formatting carries over to the new block.
 */
export const splitBlock: Command = (state, dispatch) => {
  const { selection } = state;
  const block = selectedBlock(state);
  if (block) {
    // Enter on a selected block (a rule): a new paragraph after it.
    return attempt(state, dispatch, (tr) => {
      tr.insert(selection.to, defaultTextblockType(state.schema).create());
      tr.setSelection(TextSelection.create(tr.doc, selection.to + 1));
    });
  }
  if (!(selection instanceof AllSelection) && !selection.$from.parent.isTextblock) return false;
  return attempt(state, dispatch, (tr) => {
    const marks = state.storedMarks ?? marksAt(selection.$from);
    if (!selection.empty) deleteSelectionKeepingTables(tr);
    if (!tr.selection.$from.parent.inlineContent)
      throw new TransformError("No text where the selection was");
    const $pos = tr.selection.$from;
    const atEnd = $pos.parentOffset === $pos.parent.content.size;
    const word = wordContext(state);
    if (word && $pos.parent.type.name === "paragraph") {
      // Word: the first paragraph gets a new mark, the second keeps the original one.
      const { before, after } = splitAttrs(word, $pos.parent, atEnd);
      tr.split($pos.pos, 1, [{ type: $pos.parent.type, attrs: after }]);
      if (before) tr.setNodeMarkup($pos.before(), $pos.parent.type, before);
    } else {
      const normal = defaultTextblockType(state.schema);
      tr.split($pos.pos, 1, atEnd && $pos.parent.type !== normal ? [{ type: normal }] : undefined);
    }
    tr.setSelection(TextSelection.create(tr.doc, $pos.pos + 2));
    if (marks.length) tr.setStoredMarks(marks);
  });
};

/** The selected block node (a rule), when the selection is a node selection of a block. */
function selectedBlock(state: EditorState): Node | null {
  const { selection } = state;
  return selection instanceof NodeSelection && selection.node.isBlock ? selection.node : null;
}

/** Replaces the selected block with a default textblock holding `content` (caret at its end). */
function replaceSelectedBlock(
  state: EditorState,
  dispatch: ((tr: Transaction) => void) | undefined,
  content: Node,
): boolean {
  const { from, to } = state.selection;
  const block = defaultTextblockType(state.schema).create(null, content);
  return attempt(state, dispatch, (tr) => {
    tr.replace(from, to, new Slice(Fragment.from(block), 0, 0));
    tr.setSelection(TextSelection.create(tr.doc, from + 1 + content.nodeSize));
  });
}

/**
 * The leaf block or textblock next to `pos` (a position between blocks) in direction `dir`,
 * through container boundaries (the rule ending the list item before), or null at the end.
 */
function blockBeside(doc: Node, pos: number, dir: -1 | 1): { node: Node; pos: number } | null {
  let $pos = doc.resolve(pos);
  for (;;) {
    let node = dir < 0 ? $pos.nodeBefore : $pos.nodeAfter;
    if (node) {
      let start = dir < 0 ? $pos.pos - node.nodeSize : $pos.pos;
      while (!node.isTextblock && !node.isLeaf) {
        const child: Node | null = dir < 0 ? node.lastChild : node.firstChild;
        if (!child) return null;
        start = dir < 0 ? start + node.nodeSize - 1 - child.nodeSize : start + 1;
        node = child;
      }
      return { node, pos: start };
    }
    if ($pos.depth === 0) return null;
    $pos = doc.resolve(dir < 0 ? $pos.before() : $pos.after());
  }
}

/**
 * Arrow keys around a block leaf (a rule, which has no caret stop). From a selected leaf: to the
 * text beside it (the end of the text before, the start of the text after), or the next leaf.
 * From a caret: selects the leaf beside the caret's textblock, when the caret is at its edge
 * (`"char"`: Left/Right at the textblock's first or last position) or the view found it on the
 * first or last line (`"line"`: Up/Down). `"none"` only moves from a selected leaf. `dir` -1 is
 * back (left, up), 1 forward.
 */
export function arrowAcrossLeaf(dir: -1 | 1, from: "char" | "line" | "none"): Command {
  return (state, dispatch) => {
    const { selection, doc } = state;
    if (selectedBlock(state)) {
      const beside = blockBeside(doc, dir < 0 ? selection.from : selection.to, dir);
      // At the document's edge: stay (a native arrow would leave a broken DOM range).
      if (!beside) return true;
      const next = beside.node.isTextblock
        ? TextSelection.create(
            doc,
            dir < 0 ? beside.pos + beside.node.nodeSize - 1 : beside.pos + 1,
          )
        : NodeSelection.isSelectable(beside.node)
          ? NodeSelection.create(doc, beside.pos)
          : Selection.near(doc.resolve(beside.pos), dir);
      dispatch?.(state.tr.setSelection(next));
      return true;
    }
    if (from === "none" || !selection.empty || !(selection instanceof TextSelection)) return false;
    const { $from } = selection;
    if (!$from.parent.isTextblock || $from.depth < 1) return false;
    const atEdge =
      dir < 0 ? $from.parentOffset === 0 : $from.parentOffset === $from.parent.content.size;
    if (from === "char" && !atEdge) return false;
    const beside = blockBeside(doc, dir < 0 ? $from.before() : $from.after(), dir);
    if (!beside || beside.node.isTextblock || !NodeSelection.isSelectable(beside.node))
      return false;
    dispatch?.(state.tr.setSelection(NodeSelection.create(doc, beside.pos)));
    return true;
  };
}

/** Inserts a tab (schema v3) in place of the selection; does not apply where there is none. */
export const insertTab: Command = (state, dispatch) => insertLeaf("tab", state, dispatch);

/** Inserts a hard break (a line break inside the block) in place of the selection. */
export const insertHardBreak: Command = (state, dispatch) =>
  insertLeaf("hardBreak", state, dispatch);

/**
 * Inserts an explicit page break in place of the selection (Mod-Enter); not in a table's cell,
 * where Foli's model holds none (`parseContent` refuses one).
 */
export const insertPageBreak: Command = (state, dispatch) =>
  insertLeaf("pageBreak", state, dispatch);

/** A column break at the selection: what follows it starts the next column (not in a cell). */
export const insertColumnBreak: Command = (state, dispatch) =>
  insertLeaf("columnBreak", state, dispatch);

/** Whether `$pos` is inside a table's cell. */
function inCell($pos: ResolvedPos): boolean {
  for (let d = $pos.depth; d > 0; d--) if ($pos.node(d).type.name === "tableCell") return true;
  return false;
}

/** Replaces the selection with an inline leaf node of `name`, keeping the marks typing gets. */
function insertLeaf(name: string, ...[state, dispatch]: Parameters<Command>): boolean {
  const type = state.schema.nodes[name];
  const { selection } = state;
  if (!type || (!(selection instanceof AllSelection) && !selection.$from.parent.inlineContent)) {
    return false;
  }
  // A cell holds no page or column break (`parseContent` refuses one).
  const breaks = name === "pageBreak" || name === "columnBreak";
  if (breaks && inCell(selection.$from)) return false;
  return attempt(state, dispatch, (tr) => {
    const marks = state.storedMarks ?? marksAt(selection.$from);
    if (!selection.empty) deleteSelectionKeepingTables(tr);
    if (!tr.selection.$from.parent.inlineContent)
      throw new TransformError("No text where the selection was");
    if (breaks && inCell(tr.selection.$from)) throw new TransformError("No break in a cell");
    const pos = tr.selection.from;
    tr.insert(
      pos,
      type.create(
        null,
        null,
        typedMarks(marks).filter((m) => tr.doc.resolve(pos).parent.type.allowsMarkType(m.type)),
      ),
    );
    tr.setSelection(TextSelection.create(tr.doc, pos + 1));
  });
}

export const selectAll: Command = (state, dispatch) => {
  dispatch?.(state.tr.setSelection(new AllSelection(state.doc)));
  return true;
};

function markType(state: EditorState, type: string | MarkType): MarkType | undefined {
  return typeof type === "string" ? state.schema.marks[type] : type;
}

/** True if every inline node in the selection's ranges (in parents that allow the mark) has it. */
function rangeHasMark(state: EditorState, type: MarkType): boolean {
  let all = true;
  let any = false;
  for (const { from, to } of state.selection.ranges)
    state.doc.nodesBetween(from, to, (node, _pos, parent) => {
      if (!all || !node.isInline || !parent?.type.allowsMarkType(type)) return undefined;
      any = true;
      if (!type.isInSet(node.marks)) all = false;
      return false;
    });
  return any && all;
}

/**
 * Toggles a mark. At a caret it toggles the stored marks for the next typed text; on a range it
 * removes the mark if all text has it, else adds it everywhere.
 */
export function toggleMark(type: string | MarkType, attrs?: Attrs | null): Command {
  return turnMark(type, attrs);
}

/** `toggleMark`, or with `turn` the mark turned so and never back: what Repeat does after it. */
function turnMark(type: string | MarkType, attrs?: Attrs | null, turn?: boolean): Command {
  const turning = (on: boolean, change: () => boolean) =>
    making({ repeat: turnMark(type, attrs, on) }, change);
  return orNumbers((state, dispatch) => {
    const mark = markType(state, type);
    if (!mark) return false;
    const { selection } = state;
    const $caret = caret(state);
    if ($caret) {
      if (!$caret.parent.type.allowsMarkType(mark)) return false;
      const marks = state.storedMarks ?? marksAt($caret);
      const word = wordContext(state);
      if (word && isWordToggle(word, mark)) {
        dispatch?.(state.tr.setStoredMarks(toggledCaretMarks(word, $caret.parent, marks, mark)));
        return true;
      }
      const existing = mark.isInSet(marks);
      const created = existing ? null : createMark(mark, attrs);
      if (!existing && !created) return false;
      dispatch?.(
        state.tr.setStoredMarks(
          existing ? existing.removeFromSet(marks) : (created as Mark).addToSet(marks),
        ),
      );
      return true;
    }
    const { ranges } = selection;
    let applicable = false;
    for (const { from, to } of ranges)
      state.doc.nodesBetween(from, to, (node) => {
        if (node.isTextblock && node.type.allowsMarkType(mark)) applicable = true;
        return !applicable;
      });
    if (!applicable) return false;
    const word = wordContext(state);
    if (word && isWordToggle(word, mark)) {
      const active = wordToggleActive(word, state, mark, null);
      const on = turn ?? !active;
      if (on && active) return false;
      return turning(on, () =>
        attempt(state, dispatch, (tr) => {
          for (const { from, to } of ranges)
            for (const range of toggleRanges(word, state, from, to, mark, on)) {
              tr.removeMark(range.from, range.to, mark);
              if (range.mark) tr.addMark(range.from, range.to, range.mark);
            }
        }),
      );
    }
    const remove = turn === undefined ? rangeHasMark(state, mark) : !turn;
    const created = remove ? null : createMark(mark, attrs);
    if (!remove && !created) return false;
    return turning(!remove, () =>
      attempt(state, dispatch, (tr) => {
        for (const { from, to } of ranges)
          if (remove) tr.removeMark(from, to, mark);
          else tr.addMark(from, to, created as Mark);
      }),
    );
  });
}

/** The mark, or null when `attrs` are invalid for it (e.g. a link with an unsafe href). */
function createMark(type: MarkType, attrs?: Attrs | null): Mark | null {
  // Schema v3 keeps any link target a file has (`file:`…); a command adds only safe ones.
  if (type.name === "link" && !isSafeLink(attrs)) return null;
  try {
    return type.create(attrs);
  } catch (error) {
    if (error instanceof FoliDocumentError) return null;
    throw error;
  }
}

/** Whether the mark is active: in stored marks at a caret, or on all selected text. */
export function isMarkActive(at: EditorState, type: string | MarkType): boolean {
  const state = formattedState(at);
  const mark = markType(state, type);
  if (!mark) return false;
  const $caret = caret(state);
  const word = wordContext(state);
  if (word && isWordToggle(word, mark))
    return wordToggleActive(
      word,
      state,
      mark,
      $caret ? (state.storedMarks ?? marksAt($caret)) : null,
    );
  if ($caret) return mark.isInSet(state.storedMarks ?? marksAt($caret)) !== undefined;
  return rangeHasMark(state, mark);
}

/**
 * Gives the selected paragraphs a block type as Word does: `heading` (with its `level`) is
 * Word's heading style of that level, `paragraph` the document's default paragraph style.
 */
export function setBlockType(type: string | NodeType, attrs: Attrs | null = null): Command {
  return (state, dispatch) => {
    const word = wordContext(state);
    if (!word) return false;
    const name = typeof type === "string" ? type : type.name;
    if (name === "heading")
      return setStyleNamed(`heading ${String(attrs?.level ?? 1)}`)(state, dispatch);
    const style = name === "paragraph" ? defaultParagraphStyleOf(word) : null;
    return style !== null && setParagraphStyle(style)(state, dispatch);
  };
}

/**
 * Default key bindings. Key names follow the view's normalization ("Mod" = Ctrl or Cmd). Word and
 * line deletion are not bound: their keys differ per platform (Ctrl+Backspace, Option+Backspace,
 * Cmd+Backspace), so the view takes them from the browser's `beforeinput` types.
 */
export function baseKeymap(): Plugin {
  return new Plugin({
    keymap: {
      Enter: splitBlock,
      "Shift-Enter": insertHardBreak,
      "Mod-Enter": insertPageBreak,
      // Types a tab (a list's Tab runs first); Escape then Tab leaves the editor (the view).
      Tab: insertTab,
      Backspace: deleteBackward(),
      Delete: deleteForward(),
      "Mod-b": toggleMark("bold"),
      "Mod-i": toggleMark("italic"),
      "Mod-u": toggleMark("underline"),
      // Word's: superscript, subscript, clear character formatting, grow and shrink the font.
      // The view names these keys by their place on a US keyboard (`keyName`).
      "Mod-Shift-+": toggleVerticalAlign("superscript"),
      "Mod-=": toggleVerticalAlign("subscript"),
      "Mod- ": clearFormatting(),
      // Ctrl+Space on macOS too, as Word for Mac (Cmd+Space is the system's).
      "Ctrl- ": clearFormatting(),
      "Mod-Shift->": stepFontSize(1),
      "Mod-Shift-<": stepFontSize(-1),
      // Word's special characters (Insert ▸ Symbol ▸ Special Characters, 35.1).
      "Mod-Alt--": insertText("—"),
      "Mod-Shift-_": insertText("‑"),
      "Mod-Shift- ": insertText(" "),
      "Mod-Alt-c": insertText("©"),
      "Mod-Alt-r": insertText("®"),
      "Mod-Alt-t": insertText("™"),
      "Mod-Alt-.": insertText("…"),
      "Mod-k": openLinkEditor,
      // The keyboard shortcuts' help (39.2): what the app's toolbar shows (Word's F1 is in
      // wordKeymap).
      "Mod-/": openDialog("shortcuts"),
      // Word's Styles pane, and what is applied here (`FoliEditor` shows them).
      "Mod-Alt-Shift-s": toggleStylesPane,
      "Shift-F1": toggleFormattingPane,
      "Mod-a": selectAll,
      // Up/Down from a caret need the view's line geometry: it runs arrowAcrossLeaf(dir, "line").
      ArrowLeft: arrowAcrossLeaf(-1, "char"),
      ArrowRight: arrowAcrossLeaf(1, "char"),
      ArrowUp: arrowAcrossLeaf(-1, "none"),
      ArrowDown: arrowAcrossLeaf(1, "none"),
      "Mod-z": undo,
      "Mod-Shift-z": redo,
      "Mod-y": redoOrRepeat,
    },
  });
}
