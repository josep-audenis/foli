/**
 * Equations (35.5, schema 12, ADR-0018): an `equation` node holds Word's OMML. These commands put
 * one in and change one; the view (`@folijs/view`'s `unicodeMathToOmml`) writes the OMML from an
 * equation's linear form.
 */
import type { Node } from "../model/index.js";
import { attempt } from "./attempt.js";
import { closeHistory } from "./history.js";
import { marksAt, NodeSelection } from "./selection.js";
import type { Command, EditorState } from "./state.js";
import { trackState } from "./track.js";
import { wordContext } from "./word.js";

const DISPLAY = /^<(?:[\w.-]+:)?oMathPara[\s>/]/;

/** Whether `xml` is a display equation (`m:oMathPara`, on a line of its own). */
export const isDisplayEquation = (xml: string) => DISPLAY.test(xml);

/** The selected equation and its position, or null. */
export function selectedEquation(state: EditorState): { node: Node; pos: number } | null {
  const { selection } = state;
  return selection instanceof NodeSelection && selection.node.type.name === "equation"
    ? { node: selection.node, pos: selection.from }
    : null;
}

/**
 * Insert ▸ Equation: an equation of OMML `xml` (an `m:oMath`, or an `m:oMathPara` for a display
 * one) in place of the selection, in the selection's run formatting, one undo step, then selected.
 * While tracking, a tracked insertion of the whole equation (43.4), which `@folijs/docx` writes
 * as Word does (each math run and structure marked).
 */
export function insertEquation(xml: string): Command {
  return (state, dispatch) => {
    const type = state.schema.nodes.equation;
    const { $from } = state.selection;
    if (!type || !wordContext(state) || !$from.parent.inlineContent) return false;
    let node: Node;
    try {
      node = type.create({ xml }, null, marksAt($from));
      node.check();
    } catch {
      return false;
    }
    if (!dispatch) return true;
    return attempt(state, dispatch, (tr) => {
      if (!state.selection.empty) tr.deleteSelection();
      const at = tr.selection.from;
      tr.insert(at, node);
      tr.setSelection(NodeSelection.create(tr.doc, at)).setMeta(closeHistory, true);
    });
  };
}

/**
 * The equation at `pos` given new OMML (its edited linear form, written back), one undo step.
 * While tracking (43.4): one's own tracked insertion changes in place, still inserted; another
 * equation becomes a tracked deletion of it and an insertion of the new one, as Word records an
 * equation retyped; a deleted one is not edited.
 */
export function setEquation(pos: number, xml: string): Command {
  return (state, dispatch) => {
    const node = state.doc.nodeAt(pos);
    if (node?.type.name !== "equation" || node.attrs.xml === xml) return false;
    const marked = (name: string) => node.marks.some((m) => m.type.name === name);
    const tracking = trackState(state)?.on === true;
    if (tracking && marked("deletion")) return false;
    let next: Node;
    try {
      next = node.type.create({ ...node.attrs, xml }, null, node.marks);
      next.check();
    } catch {
      return false;
    }
    if (!dispatch) return true;
    return attempt(state, dispatch, (tr) => {
      if (tracking && !marked("insertion")) tr.delete(pos, pos + node.nodeSize).insert(pos, next);
      else tr.setNodeMarkup(pos, node.type, { ...node.attrs, xml });
      tr.setSelection(NodeSelection.create(tr.doc, pos)).setMeta(closeHistory, true);
    });
  };
}
