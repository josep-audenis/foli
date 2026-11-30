import { describe, expect, it } from "vitest";
import type { NodeJSON } from "../model/index.js";
import type { FoliDocument } from "../v3/document.js";
import { createDocument } from "../v3/document.js";
import { createEditor, type Editor } from "./editor.js";
import { selectedObject } from "./layout.js";
import { setStoryLinked } from "./sections.js";
import { NodeSelection, Selection, type TextSelection } from "./selection.js";
import { wordContext } from "./word.js";
import { copiedDefinitions, fitPaste } from "./wordclip.js";

/** A chart (Phase 40): a `graphic` holding a placeholder's description. */
const chart: NodeJSON = {
  type: "graphic",
  attrs: {
    kind: "chart",
    width: 1_000_000,
    height: 600_000,
    chart: { type: "other", series: [] },
    ext: "<w:drawing/>",
  },
};
const p = (...content: NodeJSON[]): NodeJSON => ({ type: "paragraph", content });
const text = (t: string): NodeJSON => ({ type: "text", text: t });

function documentOf(content: NodeJSON[], header?: NodeJSON[]): FoliDocument {
  const base = createDocument();
  return {
    ...base,
    schemaVersion: 16,
    ...(header
      ? {
          section: { ...base.section, headers: { default: "h1" } },
          stories: { h1: { kind: "header", content: { type: "doc", content: header } } },
        }
      : {}),
    content: { type: "doc", content },
  } as FoliDocument;
}

const graphics = (editor: Editor) => {
  let n = 0;
  editor.state.doc.descendants((node) => {
    if (node.type.name === "graphic") n++;
  });
  return n;
};

/** The selection's content and what a copy carries. */
const copy = (editor: Editor, from: number, to: number) => {
  const context = wordContext(editor.state) as NonNullable<ReturnType<typeof wordContext>>;
  const slice = editor.state.doc.cut(from, to);
  return { content: slice.toJSON(), context, slice };
};

describe("charts and SmartArt as one object (40.4)", () => {
  it("is the selected object Layout Options and Size work on", () => {
    const editor = createEditor({ document: documentOf([p(text("a"), chart)]) });
    editor.dispatch(editor.state.tr.setSelection(NodeSelection.create(editor.state.doc, 2)));
    expect(selectedObject(editor.state)?.node.type.name).toBe("graphic");
  });

  it("is pasted inside its document's body; not from another document, a story, or into one", () => {
    const editor = createEditor({ document: documentOf([p(text("a"), chart)], [p(text("h"))]) });
    const { content, context, slice } = copy(editor, 0, editor.state.doc.content.size);
    const word = copiedDefinitions(context, slice);
    editor.dispatch(
      editor.state.tr.setSelection(Selection.atEnd(editor.state.doc) as TextSelection),
    );
    const here = fitPaste(editor.state, structuredClone(content), word);
    expect(JSON.stringify(here.doc.toJSON())).toContain('"graphic"');
    // Copied from a story: its chart names that story's parts.
    const fromStory = fitPaste(editor.state, structuredClone(content), {
      ...copiedDefinitions(context, slice, true),
    });
    expect(JSON.stringify(fromStory.doc.toJSON())).not.toContain('"graphic"');
    const other = createEditor({ document: documentOf([p(text("x"))]) });
    const elsewhere = fitPaste(other.state, structuredClone(content), word);
    expect(JSON.stringify(elsewhere.doc.toJSON())).not.toContain('"graphic"');
    const header = editor.story("h1") as Editor;
    const intoStory = fitPaste(header.state, structuredClone(content), word);
    expect(JSON.stringify(intoStory.doc.toJSON())).not.toContain('"graphic"');
  });

  it("is left out of the copy a header unlinked from the previous section gets", () => {
    const base = createDocument();
    const editor = createEditor({
      document: {
        ...documentOf([], [p(text("head"), chart)]),
        content: {
          type: "doc",
          content: [
            {
              type: "paragraph",
              attrs: { section: { headers: { default: "h1" } } },
              content: [text("one")],
            },
            p(text("two")),
          ],
        },
        section: base.section,
      } as FoliDocument,
    });
    editor.select(6);
    expect(editor.run(setStoryLinked("header", "default", false))).toBe(true);
    const context = wordContext(editor.state) as NonNullable<ReturnType<typeof wordContext>>;
    const copies = [...context.stories.entries()].filter(([id]) => id !== "h1");
    expect(copies).toHaveLength(1);
    const story = copies[0]?.[1];
    expect(story?.doc.textContent).toBe("head");
    let held = 0;
    story?.doc.descendants((node) => {
      if (node.type.name === "graphic") held++;
    });
    expect(held).toBe(0);
    expect(graphics(editor)).toBe(0);
  });
});
