import { describe, expect, it } from "vitest";
import type { NodeJSON } from "../model/index.js";
import { createDocument } from "../v3/document.js";
import { createEditor } from "./editor.js";
import {
  changeOutlineLevel,
  demoteToBodyText,
  moveBlocks,
  moveBlocksPlan,
  moveOutlineItem,
  outlineItems,
  outlineLevelAt,
} from "./outline.js";
import { trackedChanges } from "./review.js";
import { AllSelection, TextSelection } from "./selection.js";
import { setOutlineLevel } from "./wordformat.js";

const h = (level: number, text: string): NodeJSON => ({
  type: "paragraph",
  attrs: { style: `Heading${level}` },
  content: [{ type: "text", text }],
});
const p = (text: string): NodeJSON => ({ type: "paragraph", content: [{ type: "text", text }] });

/** An editor on `blocks`, the caret in the block whose text starts with `at`. */
function editorAt(blocks: NodeJSON[], at: string, trackChanges = false) {
  const editor = createEditor({
    document: createDocument({ type: "doc", content: blocks }),
    author: "Me",
    trackChanges,
  });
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
    // Two moves straight after each other: two undo steps.
    const twice = editorAt(doc, "B");
    twice.run(moveOutlineItem(-1));
    twice.run(moveOutlineItem(1));
    twice.commands.undo();
    expect(outline(twice)[0]).toBe("1 B");
  });

  it("promotes and demotes each selected paragraph from its own level; Demote leaves body text", () => {
    const editor = editorAt(doc, "A");
    // From "A.1" to "a1 text": a heading of level 2 and body text.
    let from = -1;
    let to = -1;
    editor.state.doc.forEach((node, pos) => {
      if (node.textContent === "A") from = pos + 1;
      if (node.textContent === "a1 text") to = pos + 3;
    });
    editor.dispatch(editor.state.tr.setSelection(TextSelection.create(editor.state.doc, from, to)));
    expect(editor.run(changeOutlineLevel(1))).toBe(true);
    expect(outline(editor)).toEqual(["2 A", "- a text", "3 A.1", "- a1 text", "1 B", "- b text"]);
    // One undo step; the selection where it was.
    expect(editor.state.selection.from).toBe(from);
    editor.commands.undo();
    expect(outline(editor)).toEqual(["1 A", "- a text", "2 A.1", "- a1 text", "1 B", "- b text"]);
  });

  it("takes away an outline level given directly with Demote to Body Text", () => {
    const editor = editorAt([p("x"), p("y")], "x");
    editor.run(setOutlineLevel(1));
    expect(outlineLevelAt(editor.state)).toBe(2);
    expect(editor.run(demoteToBodyText)).toBe(true);
    expect(outlineLevelAt(editor.state)).toBeNull();
  });

  it("moves every selected block, keeps the selection's ends, and never throws", () => {
    const editor = editorAt(doc, "a text");
    let to = -1;
    editor.state.doc.forEach((node, pos) => {
      if (node.textContent === "a1 text") to = pos + 3;
    });
    const from = editor.state.selection.from;
    editor.dispatch(editor.state.tr.setSelection(TextSelection.create(editor.state.doc, from, to)));
    // a text, A.1 (with its text): past the block after them (as body text first, one block).
    expect(editor.run(moveOutlineItem(1))).toBe(true);
    expect(outline(editor)).toEqual(["1 A", "1 B", "- a text", "2 A.1", "- a1 text", "- b text"]);
    const { $from, $to } = editor.state.selection;
    expect($from.parent.textContent).toBe("a text");
    expect($to.parent.textContent).toBe("a1 text");
    // Select All: nothing to move past, no throw.
    editor.dispatch(editor.state.tr.setSelection(new AllSelection(editor.state.doc)));
    expect(editor.can(moveOutlineItem(1))).toBe(false);
    expect(editor.can(moveOutlineItem(-1))).toBe(false);
  });

  it("does not part a comment's or a bookmark's range", () => {
    const ranged = [
      h(1, "A"),
      {
        type: "paragraph",
        content: [
          { type: "commentStart", attrs: { id: 1 } },
          { type: "text", text: "a text" },
        ],
      },
      h(1, "B"),
      {
        type: "paragraph",
        content: [
          { type: "text", text: "b text" },
          { type: "commentEnd", attrs: { id: 1 } },
          { type: "commentReference", attrs: { id: 1 } },
        ],
      },
    ] as NodeJSON[];
    const editor = editorAt(ranged, "B");
    expect(editor.run(moveOutlineItem(-1))).toBe(false);
  });

  it("moves nothing into or out of a field's result, nor across a content control", () => {
    const toc = [
      p("Title"),
      {
        type: "paragraph",
        content: [
          { type: "fieldStart" },
          { type: "fieldCode", attrs: { text: " TOC " } },
          { type: "fieldSeparator" },
          { type: "text", text: "toc line 1" },
        ],
      },
      { type: "paragraph", content: [{ type: "text", text: "toc line 2" }, { type: "fieldEnd" }] },
      h(1, "Intro"),
      p("intro text"),
    ] as NodeJSON[];
    expect(editorAt(toc, "Intro").run(moveOutlineItem(-1))).toBe(false);
    const controlled = [
      { type: "paragraph", attrs: { controls: ["7"] }, content: [{ type: "text", text: "c one" }] },
      { type: "paragraph", attrs: { controls: ["7"] }, content: [{ type: "text", text: "c two" }] },
      h(1, "H"),
      p("h text"),
    ] as NodeJSON[];
    const editor = createEditor({
      document: {
        ...createDocument({ type: "doc", content: controlled }),
        controls: { "7": { kind: "richText" } },
      },
    });
    let pos = -1;
    editor.state.doc.forEach((node, offset) => {
      if (node.textContent === "H") pos = offset + 1;
    });
    editor.dispatch(editor.state.tr.setSelection(TextSelection.create(editor.state.doc, pos)));
    expect(editor.run(moveOutlineItem(-1))).toBe(false);
  });

  it("says no change where none happens; body text promoted takes the level before", () => {
    const editor = editorAt([h(1, "A"), p("a text")], "A");
    expect(editor.can(changeOutlineLevel(-1))).toBe(false);
    editor.dispatch(
      editor.state.tr.setSelection(
        TextSelection.create(editor.state.doc, 1, editor.state.doc.content.size - 1),
      ),
    );
    // Heading 1 stays; the text after it becomes a heading of its level (not "heading 0").
    expect(editor.run(changeOutlineLevel(-1))).toBe(true);
    expect(outline(editor)).toEqual(["1 A", "1 a text"]);
  });

  it("moves body text one block; a heading without a neighbour at its level moves past one block", () => {
    const editor = editorAt(doc, "a text");
    expect(editor.run(moveOutlineItem(1))).toBe(true);
    expect(outline(editor)).toEqual(["1 A", "2 A.1", "- a text", "- a1 text", "1 B", "- b text"]);
    const sub = editorAt(doc, "A.1");
    expect(sub.run(moveOutlineItem(-1))).toBe(true);
    expect(outline(sub)).toEqual(["1 A", "2 A.1", "- a1 text", "- a text", "1 B", "- b text"]);
  });

  it("records a move while tracking: Word's moveFrom and moveTo under one name (42.9)", () => {
    const blocks = [h(1, "A"), p("a"), h(1, "B"), p("b"), h(1, "C")];
    const editor = editorAt(blocks, "B", true);
    const before = editor.getDocument().content;
    expect(editor.run(moveOutlineItem(-1))).toBe(true);
    const changes = trackedChanges(editor.state.doc);
    const names = new Set(changes.map((c) => c.move));
    // Text and paragraph marks, at both ends, one move.
    expect(names.size).toBe(1);
    const [name] = names;
    expect(name).toMatch(/^move\d+$/);
    expect(changes.map((c) => c.kind).sort()).toEqual([
      "deletion",
      "deletion",
      "insertion",
      "insertion",
      "paragraphDeletion",
      "paragraphDeletion",
      "paragraphInsertion",
      "paragraphInsertion",
    ]);
    // One undo step.
    editor.commands.undo();
    expect(editor.getDocument().content).toEqual(before);
    editor.commands.redo();
    // Accepting one end accepts both: the text at the new place only.
    const accepted = editorAt(blocks, "B", true);
    accepted.run(moveOutlineItem(-1));
    accepted.select(2);
    expect(accepted.commands.acceptChange()).toBe(true);
    expect(trackedChanges(accepted.state.doc)).toEqual([]);
    expect(outline(accepted)).toEqual(["1 B", "- b", "1 A", "- a", "1 C"]);
    // Rejecting: back at the old place.
    expect(editor.commands.rejectAllChanges()).toBe(true);
    expect(editor.getDocument().content).toEqual(before);
  });

  it("moves blocks to any place between the body's blocks, as a tracked move (43.8)", () => {
    const blocks = [h(1, "A"), p("a"), h(1, "B"), p("b"), h(1, "C")];
    const editor = editorAt(blocks, "A", true);
    const at = (i: number) => {
      let pos = editor.state.doc.content.size;
      editor.state.doc.forEach((_node, offset, index) => {
        if (index === i) pos = offset;
      });
      return pos;
    };
    // Inside what moves, at its own edges, inside a block: refused.
    expect(editor.can(moveBlocks(at(0), at(2), at(1)))).toBe(false);
    expect(editor.can(moveBlocks(at(0), at(2), at(2)))).toBe(false);
    expect(editor.can(moveBlocks(at(0), at(2), at(3) + 1))).toBe(false);
    // A, a: after C, as one move.
    expect(editor.run(moveBlocks(at(0), at(2), at(5)))).toBe(true);
    expect(new Set(trackedChanges(editor.state.doc).map((c) => c.move)).size).toBe(1);
    editor.commands.acceptAllChanges();
    expect(outline(editor)).toEqual(["1 B", "- b", "1 C", "1 A", "- a"]);
    // A section's end does not move (it may be crossed).
    const section = [h(1, "A"), { ...p("a"), attrs: { section: {} } }, h(1, "B")] as NodeJSON[];
    const cut = editorAt(section, "A");
    const end = cut.state.doc.content.size;
    expect(cut.can(moveBlocks(0, cut.state.doc.child(0).nodeSize, end))).toBe(true);
    expect(cut.can(moveBlocks(cut.state.doc.child(0).nodeSize, end - 3, end))).toBe(false);
    // A note's reference while tracking: both ends would hold it, a file Word calls damaged.
    const noted = [
      { type: "paragraph", content: [{ type: "noteReference", attrs: { story: "footnote:1" } }] },
      p("x"),
    ] as NodeJSON[];
    const tracked = editorAt(noted, "x", true);
    const second = tracked.state.doc.child(0).nodeSize;
    expect(tracked.can(moveBlocks(0, second, tracked.state.doc.content.size))).toBe(false);
    expect(moveBlocksPlan(tracked.state, 0, second, second + 3)).toEqual({ refused: "note" });
    expect(editorAt(noted, "x").can(moveBlocks(0, second, second + 3))).toBe(true);
    expect(moveBlocksPlan(editorAt(noted, "x").state, 0, second, second + 3)).toEqual({
      recorded: "none",
    });
    expect(moveBlocksPlan(tracked.state, 0, second, second)).toEqual({ refused: "place" });
  });

  it("anchors a comment at both ends of a move, the old end's a copy, as Word writes it (43.8)", () => {
    const commented = () => {
      const editor = createEditor({
        document: {
          ...createDocument({
            type: "doc",
            content: [
              {
                type: "paragraph",
                content: [
                  { type: "commentStart", attrs: { id: 0 } },
                  { type: "commentStart", attrs: { id: 1 } },
                  { type: "text", text: "noted" },
                  { type: "commentEnd", attrs: { id: 0 } },
                  { type: "commentReference", attrs: { id: 0 } },
                  { type: "commentEnd", attrs: { id: 1 } },
                  { type: "commentReference", attrs: { id: 1 } },
                ],
              },
              p("x"),
              p("y"),
            ] as NodeJSON[],
          }),
          comments: [
            {
              id: 0,
              author: "Ann",
              date: "2026-11-01T00:00:00Z",
              content: [p("Why?")],
              done: true,
            },
            { id: 1, author: "Bob", content: [p("Because.")], parent: 0 },
          ],
        },
        author: "Me",
        trackChanges: true,
      });
      const second = editor.state.doc.child(0).nodeSize;
      expect(moveBlocksPlan(editor.state, 0, second, editor.state.doc.content.size)).toEqual({
        recorded: "move",
      });
      expect(editor.run(moveBlocks(0, second, editor.state.doc.content.size))).toBe(true);
      return editor;
    };
    const anchors = (editor: ReturnType<typeof commented>) => {
      const out: string[] = [];
      editor.state.doc.forEach((block, _pos, index) => {
        block.descendants((node) => {
          if (node.type.name === "commentReference") out.push(`${index}:${node.attrs.id}`);
          return true;
        });
      });
      return out;
    };
    const editor = commented();
    // The old end (block 0, deleted) anchors the copies 2 and 3; the new end (last) 0 and 1.
    expect(anchors(editor)).toEqual(["0:2", "0:3", "3:0", "3:1"]);
    expect(
      editor.getDocument().comments.map((c) => [c.id, c.author, c.parent ?? null, !!c.done]),
    ).toEqual([
      [0, "Ann", null, true],
      [1, "Bob", 0, false],
      [2, "Ann", null, true],
      [3, "Bob", 2, false],
    ]);
    expect(new Set(trackedChanges(editor.state.doc).map((c) => c.move)).size).toBe(1);
    // Rejected: the comment at the old place; accepted, at the new one.
    expect(editor.commands.rejectAllChanges()).toBe(true);
    expect(anchors(editor)).toEqual(["0:2", "0:3"]);
    expect(editor.getDocument().comments.map((c) => c.id)).toEqual([2, 3]);
    const accepted = commented();
    expect(accepted.commands.acceptAllChanges()).toBe(true);
    expect(anchors(accepted)).toEqual(["2:0", "2:1"]);
    expect(accepted.getDocument().comments.map((c) => c.id)).toEqual([0, 1]);
    // One undo step gives it all back.
    const undone = commented();
    undone.commands.undo();
    expect(anchors(undone)).toEqual(["0:0", "0:1"]);
    expect(undone.getDocument().comments).toHaveLength(2);
  });

  it("moves one's own insertion as it is, recording no move (42.9)", () => {
    const editor = editorAt([h(1, "A"), p("a"), h(1, "C")], "A", true);
    editor.select(editor.state.doc.content.size - 1);
    editor.commands.splitBlock();
    editor.commands.insertText("new");
    expect(editor.run(moveOutlineItem(-1))).toBe(true);
    const changes = trackedChanges(editor.state.doc);
    expect(changes.length).toBeGreaterThan(0);
    expect(changes.every((c) => c.move === null)).toBe(true);
  });
});
