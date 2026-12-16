import { describe, expect, it } from "vitest";
import type { NodeType } from "../model/index.js";
import { createDocument, parseDocument } from "../v3/document.js";
import { createEditor, type Editor } from "./editor.js";
import { undo } from "./history.js";
import {
  alignObject,
  croppingAt,
  moveInlineObject,
  moveObject,
  objectMovesWithText,
  objectPosition,
  objectWrap,
  resizeObject,
  selectedObject,
  setObjectFloat,
  setObjectLayout,
  setObjectMovesWithText,
  setObjectOrder,
  setObjectPosition,
  setObjectSize,
  setObjectWrap,
  toggleCrop,
} from "./layout.js";
import { NodeSelection, TextSelection } from "./selection.js";
import { setTrackChanges } from "./track.js";
import { alignmentGuidesShown, toggleAlignmentGuides } from "./wordformat.js";

/** A paragraph "ab" holding a picture at 2 (inline), selected. */
function pictured(): Editor {
  const editor = createEditor({
    document: parseDocument({
      ...createDocument({
        type: "doc",
        content: [
          {
            type: "paragraph",
            content: [
              { type: "text", text: "a" },
              { type: "picture", attrs: { resource: "img", width: 952_500, height: 952_500 } },
              { type: "text", text: "b" },
            ],
          },
        ],
      }),
      resources: { img: { contentType: "image/png", url: "https://example.com/a.png" } },
    }),
  });
  editor.dispatch(editor.state.tr.setSelection(NodeSelection.create(editor.state.doc, 2)));
  return editor;
}
const float = (editor: Editor) => selectedObject(editor.state)?.node.attrs.float;
const placement = { left: 196, top: 150, paragraphTop: 100, columnLeft: 96 };

describe("Layout Options (33.4)", () => {
  it("floats an object where it is drawn, wraps it again, puts it back in line", () => {
    const editor = pictured();
    expect(objectWrap(selectedObject(editor.state)?.node as never)).toBe("inline");
    expect(editor.run(setObjectWrap(2, "square", placement))).toBe(true);
    expect(float(editor)).toMatchObject({
      horizontal: { relativeTo: "column", offset: 952_500 },
      vertical: { relativeTo: "paragraph", offset: 476_250 },
      wrap: "square",
      distance: { left: 114_300, right: 114_300 },
    });
    // The object stays selected.
    expect(selectedObject(editor.state)?.pos).toBe(2);
    editor.run(setObjectWrap(2, "behind"));
    expect(float(editor)).toMatchObject({ wrap: "behind", horizontal: { offset: 952_500 } });
    editor.run(setObjectWrap(2, "inline"));
    expect(float(editor) ?? null).toBeNull();
    editor.run(undo);
    expect(float(editor)).toMatchObject({ wrap: "behind" });
  });

  it("moves with its paragraph or stays fixed on the page, where it is drawn", () => {
    const editor = pictured();
    editor.run(setObjectWrap(2, "square", placement));
    const node = () => selectedObject(editor.state)?.node as never;
    expect(objectMovesWithText(node())).toBe(true);
    expect(editor.run(setObjectMovesWithText(2, false, placement))).toBe(true);
    expect(float(editor)).toMatchObject({ vertical: { relativeTo: "page", offset: 1_428_750 } });
    expect(objectMovesWithText(node())).toBe(false);
    editor.run(setObjectMovesWithText(2, true, placement));
    expect(float(editor)).toMatchObject({
      vertical: { relativeTo: "paragraph", offset: 476_250 },
    });
  });

  it("puts it at Word's Position presets, square, against the margins", () => {
    const editor = pictured();
    editor.run(setObjectPosition(2, "topRight"));
    expect(float(editor)).toMatchObject({
      wrap: "square",
      horizontal: { relativeTo: "margin", align: "right" },
      vertical: { relativeTo: "margin", align: "top" },
    });
    expect(objectPosition(selectedObject(editor.state)?.node as never)).toBe("topRight");
  });

  it("sets the Layout dialog's values", () => {
    const editor = pictured();
    expect(editor.run(setObjectLayout(2, { side: "left" }))).toBe(false); // in line
    editor.run(setObjectWrap(2, "square"));
    editor.run(
      setObjectLayout(2, {
        horizontal: { relativeTo: "page", offset: 12.4 },
        side: "left",
        distance: { top: 12_700, left: -5 },
        allowOverlap: false,
      }),
    );
    expect(float(editor)).toMatchObject({
      horizontal: { relativeTo: "page", offset: 12 },
      side: "left",
      distance: { top: 12_700, left: 0, right: 114_300 },
      allowOverlap: false,
    });
  });

  it("changes nothing while tracking", () => {
    const editor = pictured();
    editor.run(setTrackChanges(true));
    expect(editor.run(setObjectWrap(2, "square"))).toBe(false);
  });

  it("sets a whole layout from the dialog in one step, or puts it in line", () => {
    const editor = pictured();
    expect(
      editor.run(
        setObjectFloat(2, {
          horizontal: { relativeTo: "page", offset: 914_400.4 },
          vertical: { relativeTo: "margin", align: "bottom" },
          wrap: "tight",
          side: "largest",
          distance: { left: 0, right: -3 },
        }),
      ),
    ).toBe(true);
    expect(float(editor)).toEqual({
      horizontal: { relativeTo: "page", offset: 914_400 },
      vertical: { relativeTo: "margin", align: "bottom" },
      wrap: "tight",
      side: "largest",
      distance: { top: 0, bottom: 0, left: 0, right: 0 },
      allowOverlap: true,
      layoutInCell: true,
    });
    editor.run(setObjectFloat(2, null));
    expect(float(editor) ?? null).toBeNull();
    editor.run(undo);
    expect(float(editor)).toMatchObject({ wrap: "tight" });
  });

  it("sizes a picture, its rotation with it, and a float with a size in one step (33.5)", () => {
    const editor = pictured();
    const node = () => selectedObject(editor.state)?.node;
    expect(editor.run(setObjectSize(2, 1_905_000, 952_500, 5_400_000))).toBe(true);
    expect(node()?.attrs).toMatchObject({ width: 1_905_000, height: 952_500, rotation: 5_400_000 });
    expect(editor.run(setObjectSize(2, 1_905_000, 952_500))).toBe(false);
    expect(editor.run(setObjectSize(2, 0, 1))).toBe(false);
    editor.run(
      setObjectFloat(
        2,
        {
          horizontal: { relativeTo: "column", offset: 0 },
          vertical: { relativeTo: "paragraph", offset: 0 },
          wrap: "square",
        },
        { width: 100, height: 200 },
      ),
    );
    expect(node()?.attrs).toMatchObject({ width: 100, height: 200, float: { wrap: "square" } });
    editor.run(undo);
    expect(node()?.attrs.width).toBe(1_905_000);
  });

  it("turns crop mode on for the selected picture, off when it is no longer selected", () => {
    const editor = pictured();
    expect(croppingAt(editor.state)).toBeNull();
    expect(editor.run(toggleCrop)).toBe(true);
    expect(croppingAt(editor.state)).toBe(2);
    editor.run(toggleCrop);
    expect(croppingAt(editor.state)).toBeNull();
    editor.run(toggleCrop);
    editor.dispatch(editor.state.tr.insertText("x", 1));
    // Still selected, its position mapped.
    expect(croppingAt(editor.state)).toBe(selectedObject(editor.state)?.pos ?? -1);
    editor.dispatch(editor.state.tr.setSelection(TextSelection.create(editor.state.doc, 1)));
    expect(croppingAt(editor.state)).toBeNull();
  });

  it("leaves crop mode when tracking starts; a rotated picture is cropped in the dialog", () => {
    const editor = pictured();
    editor.run(toggleCrop);
    editor.run(setTrackChanges(true));
    expect(croppingAt(editor.state)).toBeNull();
    editor.run(setTrackChanges(false));
    editor.run(toggleCrop);
    editor.run(setObjectSize(2, 952_500, 952_500, 5_400_000));
    expect(croppingAt(editor.state)).toBeNull();
    expect(toggleCrop(editor.state)).toBe(false);
  });

  it("brings an object forward and sends it back among the floating ones (33.6)", () => {
    const float = (offset: number) => ({
      horizontal: { relativeTo: "column", offset },
      vertical: { relativeTo: "paragraph", offset: 0 },
      wrap: "inFront",
    });
    const pic = (offset: number) => ({
      type: "picture",
      attrs: { resource: "img", width: 9525, height: 9525, float: float(offset) },
    });
    const editor = createEditor({
      document: parseDocument({
        ...createDocument({
          type: "doc",
          content: [{ type: "paragraph", content: [pic(0), pic(10), pic(20)] }],
        }),
        resources: { img: { contentType: "image/png", url: "https://example.com/a.png" } },
      }),
    });
    const z = (pos: number) =>
      (editor.state.doc.nodeAt(pos)?.attrs.float as { zOrder?: number } | undefined)?.zOrder;
    const order = () => [1, 2, 3].sort((a, b) => (z(a) as number) - (z(b) as number));
    // In document order the first is at the back: forward puts it between the other two.
    expect(editor.run(setObjectOrder(1, "forward"))).toBe(true);
    expect(order()).toEqual([2, 1, 3]);
    expect(editor.run(setObjectOrder(1, "front"))).toBe(true);
    expect(order()).toEqual([2, 3, 1]);
    expect(editor.run(setObjectOrder(1, "front"))).toBe(false);
    expect(editor.run(setObjectOrder(1, "back"))).toBe(true);
    expect(order()).toEqual([1, 2, 3]);
    expect(editor.run(setObjectOrder(1, "backward"))).toBe(false);
    // Every float carries its rank: one undo step takes the whole move back.
    editor.run(setObjectOrder(3, "backward"));
    expect(order()).toEqual([1, 3, 2]);
    editor.run(undo);
    expect(order()).toEqual([1, 2, 3]);
    // Saved, it needs schema 10.
    expect(editor.getDocument().schemaVersion).toBe(10);
    editor.run(alignObject(2, "middle"));
    expect(editor.state.doc.nodeAt(2)?.attrs.float).toMatchObject({
      vertical: { relativeTo: "margin", align: "center" },
      horizontal: { relativeTo: "column", offset: 10 },
    });
  });
});

describe("resizeObject (44.1)", () => {
  it("resizes and moves a float in one undo step, an aligned axis made an offset", () => {
    const editor = pictured();
    editor.run(setObjectPosition(2, "topCenter"));
    expect(editor.run(resizeObject(2, 1_905_000, 952_500, -952_500, 0, placement))).toBe(true);
    const node = editor.state.doc.nodeAt(2);
    expect(node?.attrs).toMatchObject({ width: 1_905_000, height: 952_500 });
    // Left by its growth from where it is drawn; the vertical axis, its size unchanged, aligned.
    expect(node?.attrs.float).toMatchObject({
      horizontal: { relativeTo: "column", offset: 0 },
      vertical: { relativeTo: "margin", align: "top" },
    });
    expect(selectedObject(editor.state)?.pos).toBe(2);
    editor.run(undo);
    expect(editor.state.doc.nodeAt(2)?.attrs.width).toBe(952_500);
    expect(float(editor)).toMatchObject({ horizontal: { align: "center" } });
  });

  it("in line only resizes; refuses bad sizes and tracking", () => {
    const editor = pictured();
    expect(editor.run(resizeObject(2, 100, 200, -50, -50))).toBe(true);
    expect(editor.state.doc.nodeAt(2)?.attrs).toMatchObject({
      width: 100,
      height: 200,
      float: null,
    });
    expect(editor.run(resizeObject(2, 0, 200))).toBe(false);
    editor.run(setObjectWrap(2, "square", placement));
    expect(editor.run(resizeObject(2, 300, 200, Number.NaN, 0))).toBe(false);
    editor.run(setTrackChanges(true));
    expect(editor.run(resizeObject(2, 300, 200, 10, 0))).toBe(false);
  });
});

describe("moveObject with an anchor (44.2)", () => {
  /** "ab" holding a floating picture at 2, then "cd" (its start at 6). */
  function floating(): Editor {
    const editor = pictured();
    editor.run(setObjectWrap(2, "square", placement));
    const { tr } = editor.state;
    editor.dispatch(
      tr.insert(
        tr.doc.content.size,
        (editor.state.schema.nodes.paragraph as NodeType).create(
          null,
          editor.state.schema.text("cd"),
        ),
      ),
    );
    editor.dispatch(editor.state.tr.setSelection(NodeSelection.create(editor.state.doc, 2)));
    return editor;
  }

  it("moves the object to the start of the paragraph at its new top, placed from it", () => {
    const editor = floating();
    const anchor = { pos: 7, paragraphTop: 300, top: 320 };
    expect(editor.run(moveObject(2, 9525, 95_250, placement, anchor))).toBe(true);
    const { doc } = editor.state;
    expect(doc.child(0).textContent).toBe("ab");
    expect(doc.child(1).firstChild?.type.name).toBe("picture");
    expect(selectedObject(editor.state)?.pos).toBe(5);
    expect(float(editor)).toMatchObject({
      horizontal: { relativeTo: "column", offset: 952_500 + 9525 },
      vertical: { relativeTo: "paragraph", offset: 20 * 9525 },
    });
    editor.run(undo);
    expect(editor.state.doc.child(0).childCount).toBe(3);
  });

  it("in its own paragraph only moves; from the page, placed on the page it lands on", () => {
    const editor = floating();
    expect(editor.run(moveObject(2, 0, 9525, placement, { pos: 1, paragraphTop: 0, top: 5 }))).toBe(
      true,
    );
    expect(float(editor)).toMatchObject({
      vertical: { relativeTo: "paragraph", offset: 476_250 + 9525 },
    });
    editor.run(setObjectPosition(2, "topLeft"));
    expect(
      editor.run(moveObject(2, 0, 9525, placement, { pos: 7, paragraphTop: 300, top: 400 })),
    ).toBe(true);
    expect(float(editor)).toMatchObject({ vertical: { relativeTo: "page", offset: 400 * 9525 } });
  });

  it("from a character, placed from the column where it is drawn", () => {
    const editor = floating();
    const node = editor.state.doc.nodeAt(2);
    const f = node?.attrs.float as Record<string, unknown>;
    editor.dispatch(
      editor.state.tr.setNodeMarkup(2, node?.type as NodeType, {
        ...node?.attrs,
        float: { ...f, horizontal: { relativeTo: "character", offset: 5 } },
      }),
    );
    expect(
      editor.run(moveObject(2, 9525, 9525, placement, { pos: 7, paragraphTop: 0, top: 5 })),
    ).toBe(true);
    expect(editor.state.doc.nodeAt(5)?.attrs.float).toMatchObject({
      horizontal: { relativeTo: "column", offset: 952_500 + 9525 },
    });
  });

  it("not while tracking", () => {
    const editor = floating();
    editor.run(setTrackChanges(true));
    expect(editor.run(moveObject(2, 0, 9525, placement, { pos: 7, paragraphTop: 0, top: 5 }))).toBe(
      false,
    );
  });
});

describe("Use Alignment Guides (44.3)", () => {
  it("is on by default and switches without an undo step or a document change", () => {
    const editor = pictured();
    const doc = editor.state.doc;
    expect(alignmentGuidesShown(editor.state)).toBe(true);
    expect(editor.run(toggleAlignmentGuides)).toBe(true);
    expect(alignmentGuidesShown(editor.state)).toBe(false);
    expect(editor.state.doc).toBe(doc);
    editor.run(toggleAlignmentGuides);
    expect(alignmentGuidesShown(editor.state)).toBe(true);
  });
});

describe("moveInlineObject (44.4)", () => {
  /** "a[picture]b" then "cd" (its "c" at 6). */
  function two(): Editor {
    const editor = pictured();
    const { tr, schema } = editor.state;
    editor.dispatch(
      tr.insert(
        tr.doc.content.size,
        (schema.nodes.paragraph as NodeType).create(null, schema.text("cd")),
      ),
    );
    return editor;
  }
  const pictureAt = (editor: Editor) => {
    const found: number[] = [];
    editor.state.doc.descendants((n, pos) => {
      if (n.type.name === "picture") found.push(pos);
    });
    return found;
  };

  it("moves the picture into other text, selected there; one undo step", () => {
    const editor = two();
    expect(editor.run(moveInlineObject(2, 7))).toBe(true);
    expect(editor.state.doc.child(0).textContent).toBe("ab");
    expect(pictureAt(editor)).toEqual([6]);
    expect(selectedObject(editor.state)?.pos).toBe(6);
    editor.run(undo);
    expect(pictureAt(editor)).toEqual([2]);
    // Backward too, and never onto itself.
    expect(editor.run(moveInlineObject(2, 1))).toBe(true);
    expect(pictureAt(editor)).toEqual([1]);
    expect(editor.run(moveInlineObject(1, 2))).toBe(false);
  });

  it("copies with Ctrl", () => {
    const editor = two();
    expect(editor.run(moveInlineObject(2, 7, true))).toBe(true);
    expect(pictureAt(editor)).toEqual([2, 7]);
    expect(selectedObject(editor.state)?.pos).toBe(7);
  });

  it("is recorded as Word's move while tracking", () => {
    const editor = two();
    editor.run(setTrackChanges(true));
    expect(editor.run(moveInlineObject(2, 7))).toBe(true);
    const marks: string[] = [];
    editor.state.doc.descendants((n) => {
      if (n.type.name === "picture")
        for (const m of n.marks) marks.push(`${m.type.name}:${m.attrs.move ? "move" : "-"}`);
    });
    expect(marks.sort()).toEqual(["deletion:move", "insertion:move"]);
  });

  it("moves one's own tracked insertion as an insertion; keeps another's; not a deletion", () => {
    const editor = two();
    const marks = () => {
      const out: string[] = [];
      editor.state.doc.descendants((n) => {
        if (n.type.name === "picture")
          for (const m of n.marks) out.push(`${m.type.name}:${m.attrs.move ? "move" : "-"}`);
      });
      return out.sort();
    };
    editor.run(setTrackChanges(true));
    expect(editor.run(moveInlineObject(2, 7, true))).toBe(true);
    expect(marks()).toEqual(["insertion:-"]);
    // The copy (one's own insertion) moved: still just an insertion, no move with one end.
    expect(editor.run(moveInlineObject(7, 9))).toBe(true);
    expect(marks()).toEqual(["insertion:-"]);
    // Untracked, the pending insertion goes with it.
    editor.run(setTrackChanges(false));
    expect(editor.run(moveInlineObject(8, 7))).toBe(true);
    expect(marks()).toEqual(["insertion:-"]);
    // A pending deletion does not move.
    const deleted = two();
    deleted.run(setTrackChanges(true));
    deleted.dispatch(deleted.state.tr.delete(2, 3));
    deleted.run(setTrackChanges(false));
    expect(deleted.state.doc.nodeAt(2)?.marks.map((m) => m.type.name)).toContain("deletion");
    expect(deleted.run(moveInlineObject(2, 7))).toBe(false);
  });

  it("refuses a float and a place outside text", () => {
    const editor = two();
    expect(editor.run(moveInlineObject(2, 0))).toBe(false);
    editor.run(setObjectWrap(2, "square", placement));
    expect(editor.run(moveInlineObject(2, 7))).toBe(false);
  });
});
