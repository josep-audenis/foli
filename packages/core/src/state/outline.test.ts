import { describe, expect, it } from "vitest";
import type { NodeJSON } from "../model/index.js";
import { createDocument } from "../v3/document.js";
import { createEditor } from "./editor.js";
import {
  changeOutlineLevel,
  demoteToBodyText,
  moveOutlineItem,
  outlineItems,
  outlineLevelAt,
} from "./outline.js";
import { TextSelection } from "./selection.js";

const h = (level: number, text: string): NodeJSON => ({
  type: "paragraph",
  attrs: { style: `Heading${level}` },
  content: [{ type: "text", text }],
});
const p = (text: string): NodeJSON => ({ type: "paragraph", content: [{ type: "text", text }] });

/** An editor on `blocks`, the caret in the block whose text starts with `at`. */
function editorAt(blocks: NodeJSON[], at: string) {
  const editor = createEditor({ document: createDocument({ type: "doc", content: blocks }) });
  let pos = -1;
  editor.state.doc.forEach((node, offset) => {
    if (pos < 0 && node.textContent.startsWith(at)) pos = offset + 1;
  });
  editor.dispatch(editor.state.tr.setSelection(TextSelection.create(editor.state.doc, pos)));
  return editor;
}
const outline = (editor: ReturnType<typeof editorAt>) =>
  outlineItems(editor.state).map((i) => `${i.level ?? "-"} ${i.text}`);

describe("Outline view (37.5)", () => {
  const doc = [h(1, "A"), p("a text"), h(2, "A.1"), p("a1 text"), h(1, "B"), p("b text")];

  it("lists the body's blocks by outline level", () => {
    const editor = editorAt(doc, "A.1");
    expect(outline(editor)).toEqual(["1 A", "- a text", "2 A.1", "- a1 text", "1 B", "- b text"]);
    expect(outlineLevelAt(editor.state)).toBe(2);
  });

  it("promotes and demotes through Heading 1 to 9; body text promoted takes the level before", () => {
    const editor = editorAt(doc, "A.1");
    expect(editor.run(changeOutlineLevel(-1))).toBe(true);
    expect(outlineLevelAt(editor.state)).toBe(1);
    expect(editor.run(changeOutlineLevel(-1))).toBe(false);
    expect(editor.run(changeOutlineLevel(1))).toBe(true);
    expect(editor.run(changeOutlineLevel(1))).toBe(true);
    expect(outlineLevelAt(editor.state)).toBe(3);
    // Heading 3 was added (Word's built-in), one undo step each.
    editor.commands.undo();
    expect(outlineLevelAt(editor.state)).toBe(2);
    const body = editorAt(doc, "a1 text");
    expect(body.run(changeOutlineLevel(1))).toBe(false);
    expect(body.run(changeOutlineLevel(-1))).toBe(true);
    expect(outlineLevelAt(body.state)).toBe(2);
    expect(body.run(demoteToBodyText)).toBe(true);
    expect(outlineLevelAt(body.state)).toBeNull();
  });

  it("moves a heading with what it holds past its neighbour at its level", () => {
    const editor = editorAt(doc, "B");
    expect(editor.run(moveOutlineItem(-1))).toBe(true);
    expect(outline(editor)).toEqual(["1 B", "- b text", "1 A", "- a text", "2 A.1", "- a1 text"]);
    // The caret went with it.
    expect(outlineLevelAt(editor.state)).toBe(1);
    expect(editor.state.selection.$from.parent.textContent).toBe("B");
    expect(editor.run(moveOutlineItem(-1))).toBe(false);
    editor.commands.undo();
    expect(outline(editor)).toEqual(["1 A", "- a text", "2 A.1", "- a1 text", "1 B", "- b text"]);
    const down = editorAt(doc, "A");
    expect(down.run(moveOutlineItem(1))).toBe(true);
    expect(outline(down)).toEqual(["1 B", "- b text", "1 A", "- a text", "2 A.1", "- a1 text"]);
    expect(down.run(moveOutlineItem(1))).toBe(false);
  });

  it("moves body text one block; a heading without a neighbour at its level moves past one block", () => {
    const editor = editorAt(doc, "a text");
    expect(editor.run(moveOutlineItem(1))).toBe(true);
    expect(outline(editor)).toEqual(["1 A", "2 A.1", "- a text", "- a1 text", "1 B", "- b text"]);
    const sub = editorAt(doc, "A.1");
    expect(sub.run(moveOutlineItem(-1))).toBe(true);
    expect(outline(sub)).toEqual(["1 A", "2 A.1", "- a1 text", "- a text", "1 B", "- b text"]);
  });
});
