// @vitest-environment jsdom
import {
  changeStyle,
  createEditor,
  deleteStyle,
  type FoliDocument,
  type NodeJSON,
  type StyleJSON,
} from "@folijs/core";
import { type WordContext, wordContext } from "@folijs/core/internal";
import { afterEach, describe, expect, it } from "vitest";
import { EditorView } from "../index.js";
import { restyled } from "./restyle.js";

let views: EditorView[] = [];
afterEach(() => {
  for (const view of views) {
    view.destroy();
    view.host.remove();
  }
  views = [];
});

const text = (value: string, style?: string): NodeJSON => ({
  type: "text",
  text: value,
  ...(style ? { marks: [{ type: "characterStyle", attrs: { id: style } }] } : {}),
});
const p = (value: string, style?: string, run?: string): NodeJSON => ({
  type: "paragraph",
  ...(style ? { attrs: { style } } : {}),
  content: [text(value, run)],
});
const STYLES: StyleJSON[] = [
  { id: "Normal", type: "paragraph", name: "Normal", isDefault: true },
  { id: "Alone", type: "paragraph", name: "Alone" },
  { id: "Head", type: "paragraph", name: "Head", basedOn: "Alone", run: [{ type: "bold" }] },
  { id: "Sub", type: "paragraph", name: "Sub", basedOn: "Head" },
  { id: "Term", type: "character", name: "Term" },
  { id: "Term2", type: "character", name: "Term2", basedOn: "Term" },
];
const table: NodeJSON = {
  type: "table",
  attrs: { grid: [2000] },
  content: [
    { type: "tableRow", content: [{ type: "tableCell", content: [p("in a cell", "Sub")] }] },
  ],
};
const CONTENT: NodeJSON[] = [
  p("plain"),
  p("a head", "Head"),
  p("a sub", "Sub"),
  p("alone", "Alone"),
  p("lost", "Nowhere"),
  p("term", "Alone", "Term2"),
  table,
  p("end", "Alone"),
];
function setup(content = CONTENT) {
  const document: FoliDocument = {
    schemaVersion: 5,
    section: {},
    defaults: {},
    styles: STYLES,
    numbering: { abstracts: [], instances: [] },
    comments: [],
    content: { type: "doc", content },
  };
  const editor = createEditor({ document });
  return { editor, view: viewOf(editor) };
}
function viewOf(editor: ReturnType<typeof createEditor>) {
  const host = globalThis.document.createElement("div");
  globalThis.document.body.append(host);
  const view = new EditorView(host, editor);
  views.push(view);
  return view;
}
const blocks = (view: EditorView) =>
  new Map([...view.host.querySelectorAll("p, h1")].map((e) => [e.textContent, e]));
/** The blocks drawn again by `act`. */
function redrawn(view: EditorView, act: () => void): (string | null)[] {
  const before = blocks(view);
  act();
  return [...blocks(view)].filter(([key, e]) => before.get(key) !== e).map(([key]) => key);
}
/** What a view drawn anew shows: the kept blocks are as they should be. */
const matchesNew = (editor: ReturnType<typeof createEditor>, view: EditorView) =>
  expect(view.host.innerHTML).toBe(
    viewOf(createEditor({ document: editor.getDocument() })).host.innerHTML,
  );

describe("a style's change draws again only what uses it (50.7)", () => {
  it.each([
    ["Head", ["a head", "a sub", "in a cell"]],
    ["Sub", ["a sub", "in a cell"]],
    // The default style: paragraphs that name none, or one that is not there.
    ["Normal", ["plain", "lost"]],
    ["Alone", ["a head", "a sub", "alone", "term", "in a cell", "end"]],
  ])("the paragraph style %s", (id, expected) => {
    const { editor, view } = setup();
    const change = () => editor.run(changeStyle(id, { paragraph: { justification: "center" } }));
    expect(redrawn(view, change)).toEqual(expected);
    expect((blocks(view).get(expected[0] as string) as HTMLElement).style.textAlign).toBe("center");
    matchesNew(editor, view);
    expect(redrawn(view, () => editor.commands.undo())).toEqual(expected);
    matchesNew(editor, view);
  });

  it("a character style, through the one based on it", () => {
    const { editor, view } = setup();
    const change = () => editor.run(changeStyle("Term", { run: [{ type: "italic" }] }));
    expect(redrawn(view, change)).toEqual(["term"]);
    expect(blocks(view).get("term")?.querySelector("span")?.style.fontStyle).toBe("italic");
    matchesNew(editor, view);
  });

  it("a style deleted, and what cannot change a look", () => {
    const { editor, view } = setup();
    expect(
      redrawn(view, () => editor.run(changeStyle("Head", { name: "Top", quick: true }))),
    ).toEqual([]);
    editor.run(deleteStyle("Head"));
    expect((blocks(view).get("a head") as HTMLElement).style.fontWeight).not.toBe("bold");
    matchesNew(editor, view);
    editor.commands.undo();
    matchesNew(editor, view);
  });

  it("a table style's conditions, or its cells' look: any block", () => {
    const { editor } = setup();
    const { envelope } = wordContext(editor.state) as WordContext;
    const styled = (over: Partial<StyleJSON>) => ({
      ...envelope,
      styles: [
        ...envelope.styles,
        { id: "Grid", type: "table", name: "Grid", ...over } as StyleJSON,
      ],
    });
    const look = { shading: { pattern: "clear", color: "auto", fill: "FF0000" } };
    for (const over of [
      { cell: look },
      { table: { cellSpacing: 20 } },
      { row: { cantSplit: true } },
      { conditions: [{ type: "firstRow", cell: look }] },
    ] as Partial<StyleJSON>[])
      expect(restyled(styled({}), styled(over)), JSON.stringify(over)).toBeNull();
    expect(restyled(styled({}), styled({ name: "Other" }))?.(editor.state.doc.child(0))).toBe(
      false,
    );
  });

  it("waits for a composition to end", () => {
    const { editor, view } = setup();
    const drawn = blocks(view).get("a head");
    view.host.dispatchEvent(new CompositionEvent("compositionstart", { bubbles: true }));
    editor.run(changeStyle("Head", { paragraph: { justification: "center" } }));
    expect(blocks(view).get("a head")).toBe(drawn);
    view.host.dispatchEvent(new CompositionEvent("compositionend", { bubbles: true }));
    expect((blocks(view).get("a head") as HTMLElement).style.textAlign).toBe("center");
    matchesNew(editor, view);
  });
});
