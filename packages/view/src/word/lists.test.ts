// @vitest-environment jsdom
import {
  changeCase,
  changeList,
  createDocument,
  createEditor,
  type Editor,
  listAt,
  MULTILEVEL_LIBRARY,
  type NodeJSON,
  type NumberingLevelJSON,
  selectedNumbers,
  selectNumbers,
  setListLook,
  setMultilevelList,
  setTextColor,
  toggleMark,
} from "@folijs/core";
import { afterEach, describe, expect, it } from "vitest";
import { EditorView } from "../index.js";

let views: EditorView[] = [];
afterEach(() => {
  for (const view of views) {
    view.destroy();
    view.host.remove();
  }
  views = [];
});

const p = (text: string, attrs: NodeJSON["attrs"] = {}): NodeJSON => ({
  type: "paragraph",
  attrs,
  content: [{ type: "text", text }],
});
const item = (text: string, id: number, level = 0) => p(text, { numbering: { id, level } });
const level = (at: number, over: Partial<NumberingLevelJSON> = {}): NumberingLevelJSON => ({
  level: at,
  start: 1,
  format: "decimal",
  text: `%${at + 1}.`,
  paragraph: { indent: { left: 720 * (at + 1), hanging: 360 } },
  ...over,
});
const levels = [level(0), level(1), level(2, { format: "lowerRoman", justification: "right" })];
const CONTENT = [
  p("plain"),
  item("one", 1),
  item("under", 1, 1),
  item("deep", 1, 2),
  item("two", 1),
  item("other", 2),
];

function viewOf(editor: Editor): EditorView {
  const host = document.createElement("div");
  document.body.append(host);
  const view = new EditorView(host, editor);
  views.push(view);
  return view;
}
function setup(content = CONTENT) {
  const editor = createEditor({
    document: {
      ...createDocument({ type: "doc", content }),
      numbering: {
        abstracts: [
          { id: 0, levels },
          { id: 1, levels },
        ],
        instances: [
          { id: 1, abstract: 0 },
          { id: 2, abstract: 1 },
        ],
      },
    },
  });
  return { editor, view: viewOf(editor) };
}
/** Each paragraph by its last word: its number is before it. */
const blocks = (view: EditorView) =>
  new Map(
    [...view.host.querySelectorAll<HTMLElement>("p, h1")].map((e) => [
      e.textContent?.split(/[\s]/).at(-1) ?? "",
      e,
    ]),
  );
function redrawn(view: EditorView, act: () => void): string[] {
  const before = blocks(view);
  act();
  return [...blocks(view)].filter(([key, e]) => before.get(key) !== e).map(([key]) => key);
}
const matchesNew = (editor: Editor, view: EditorView) =>
  expect(view.host.innerHTML).toBe(
    viewOf(createEditor({ document: editor.getDocument() })).host.innerHTML,
  );
/** The caret in the paragraph that ends with `word`. */
const goTo = (editor: Editor, word: string) =>
  editor.state.doc.descendants((node, pos) => {
    if (node.isTextblock && node.textContent === word) editor.select(pos + 1);
    return true;
  });
const marker = (view: EditorView, word: string) =>
  blocks(view).get(word)?.querySelector<HTMLElement>("[data-foli-marker]") as HTMLElement;
const press = (target: Element, init: MouseEventInit = {}) =>
  target.dispatchEvent(
    new MouseEvent("mousedown", { bubbles: true, cancelable: true, detail: 1, ...init }),
  );
const selected = (view: EditorView) =>
  [...blocks(view)].flatMap(([key, e]) =>
    e.querySelector("[data-foli-numbers-selected]") ? [key] : [],
  );

describe("a list's change draws again only what shows it", () => {
  it("a level's indents, and its number's look: that level of that list", () => {
    const { editor, view } = setup();
    goTo(editor, "one");
    const indent = { left: 1000, hanging: 500 };
    const change = () => editor.run(changeList([level(0, { paragraph: { indent } })]));
    expect(redrawn(view, change)).toEqual(["one", "two"]);
    matchesNew(editor, view);
    expect(redrawn(view, () => editor.commands.undo())).toEqual(["one", "two"]);
    matchesNew(editor, view);
  });

  it("a level's text: its numbers, and those that show it", () => {
    const { editor, view } = setup();
    goTo(editor, "one");
    const change = () => editor.run(setListLook({ format: "upperLetter", text: "%1)" }));
    expect(redrawn(view, change)).toEqual(["one", "two"]);
    expect(marker(view, "two").textContent).toContain("B)");
    matchesNew(editor, view);
  });

  it("a list elsewhere, new or changed: nothing but its own", () => {
    const { editor, view } = setup();
    goTo(editor, "plain");
    expect(redrawn(view, () => editor.commands.toggleList("orderedList"))).toEqual(["plain"]);
    matchesNew(editor, view);
  });

  it("headings numbered by their style", () => {
    const { editor, view } = setup([p("title", { style: "Heading1" }), p("text"), item("one", 1)]);
    goTo(editor, "title");
    const contract = MULTILEVEL_LIBRARY[3] as NumberingLevelJSON[];
    expect(redrawn(view, () => editor.run(setMultilevelList(contract)))).toEqual(["title"]);
    const first = listAt(editor.state)?.levels[0] as NumberingLevelJSON;
    const wide = { ...first, paragraph: { indent: { left: 2000, hanging: 700 } } };
    expect(redrawn(view, () => editor.run(changeList([wide])))).toEqual(["title"]);
    matchesNew(editor, view);
  });
});

describe("a press on a number", () => {
  it("selects the numbers of its level, and formatting goes to them", () => {
    const { editor, view } = setup();
    expect(press(marker(view, "two"))).toBe(false);
    expect(selectedNumbers(editor.state)).toEqual({ id: 1, level: 0 });
    expect(selected(view)).toEqual(["one", "two"]);
    expect(editor.state.selection.$from.parent.textContent).toBe("two");
    editor.run(toggleMark("bold"));
    editor.run(setTextColor("#ff0000"));
    // Drawn again, they still show as selected.
    expect(selected(view)).toEqual(["one", "two"]);
    expect(marker(view, "one").style.fontWeight).toBe("700");
    expect(blocks(view).get("one")?.style.fontWeight).not.toBe("bold");
    goTo(editor, "plain");
    expect(selected(view)).toEqual([]);
    matchesNew(editor, view);
  });

  it("Escape leaves the numbers, and Change Case has nothing to change in them", () => {
    const { editor, view } = setup();
    press(marker(view, "two"));
    expect(editor.can(changeCase("upper"))).toBe(false);
    const pressEscape = () =>
      view.host.dispatchEvent(
        new KeyboardEvent("keydown", { key: "Escape", bubbles: true, cancelable: true }),
      );
    expect(pressEscape()).toBe(false);
    expect(selectedNumbers(editor.state)).toBeNull();
    expect(selected(view)).toEqual([]);
    expect(editor.can(changeCase("upper"))).toBe(true);
    // With none selected the key is anyone's.
    expect(pressEscape()).toBe(true);
  });

  it("Escape in a header leaves its numbers first, then the header", () => {
    const story = { kind: "header", content: { type: "doc", content: [item("head", 1)] } };
    const made = createDocument({ type: "doc", content: CONTENT });
    const editor = createEditor({
      document: {
        ...made,
        numbering: { abstracts: [{ id: 0, levels }], instances: [{ id: 1, abstract: 0 }] },
        section: { ...made.section, headers: { default: "h" } },
        stories: { h: story },
      } as never,
    });
    const view = viewOf(editor);
    view.openStory("header");
    const header = editor.story("h") as Editor;
    header.select(1);
    header.run(selectNumbers);
    const box = view.host.querySelector(".foli-story-mount [contenteditable=true]") as Element;
    const pressEscape = () =>
      box.dispatchEvent(
        new KeyboardEvent("keydown", { key: "Escape", bubbles: true, cancelable: true }),
      );
    pressEscape();
    expect(selectedNumbers(header.state)).toBeNull();
    expect(view.host.querySelector(".foli-story-mount")).not.toBeNull();
    pressEscape();
    expect(view.host.querySelector(".foli-story-mount")).toBeNull();
  });

  it("the right button inside several selected items leaves them selected", () => {
    const { editor, view } = setup();
    const at = (word: string) => {
      goTo(editor, word);
      return editor.state.selection.from;
    };
    const [from, to] = [at("one"), at("two")];
    editor.select(from + 1, to + 2);
    expect(press(marker(view, "under"), { button: 2 })).toBe(false);
    press(marker(view, "one"), { button: 2 });
    expect([editor.state.selection.from, editor.state.selection.to]).toEqual([from + 1, to + 2]);
    // Outside them it is a press like any other.
    press(marker(view, "other"), { button: 2 });
    expect(editor.state.selection.$from.parent.textContent).toBe("other");
    expect(selectedNumbers(editor.state)).toEqual({ id: 2, level: 0 });
  });

  it("with the right button too, for its menu; not where nothing can be changed", () => {
    const { editor, view } = setup();
    press(marker(view, "under"), { button: 2 });
    expect(selectedNumbers(editor.state)).toEqual({ id: 1, level: 1 });
    goTo(editor, "plain");
    view.setOptions({ editable: false });
    press(marker(view, "two"));
    expect(selectedNumbers(editor.state)).toBeNull();
  });
});

describe("a drag that starts on a number", () => {
  const cell = (text: string) => ({ type: "tableCell", content: [item(text, 1)] });
  const row = (r: number) => ({
    type: "tableRow",
    content: [0, 1, 2].map((c) => cell(`r${r}c${c}`)),
  });
  /** Presses the number of the item `from`; `over` moves the pointer on to another item's text. */
  function dragFrom(from: string) {
    const { editor, view } = setup([
      { type: "table", content: [row(0), row(1)] },
      item("after", 1),
      item("last", 1),
    ]);
    let at = 0;
    // jsdom has no layout: the place under the pointer is said.
    (view as unknown as { posAtPoint: () => number }).posAtPoint = () => at;
    press(marker(view, from), { buttons: 1 });
    let x = 0;
    const over = async (word: string) => {
      editor.state.doc.descendants((node, pos) => {
        if (node.isTextblock && node.textContent === word) at = pos + 3;
        return true;
      });
      x += 50;
      document.dispatchEvent(new MouseEvent("mousemove", { buttons: 1, clientX: x }));
      // The browser tells of the selection written, and the view reads it back.
      await new Promise((done) => setTimeout(done, 20));
      const { ranges } = editor.state.selection;
      return ranges.map(({ from, to }) => editor.state.doc.textBetween(from, to, "|"));
    };
    return { editor, over };
  }

  it("selects the cells from its own to the pointer's, and text again back in its own", async () => {
    const { over } = dragFrom("r0c1");
    expect(await over("r0c1")).toEqual(["r0"]);
    for (let i = 0; i < 3; i++) expect(await over("r0c2")).toEqual(["r0c1", "r0c2"]);
    expect(await over("r0c1")).toEqual(["r0"]);
  });

  it("the same in another row, forth and back", async () => {
    const { over } = dragFrom("r1c1");
    for (let i = 0; i < 2; i++) expect(await over("r1c2")).toEqual(["r1c1", "r1c2"]);
    expect(await over("r1c1")).toEqual(["r1"]);
    for (let i = 0; i < 2; i++) expect(await over("r1c0")).toEqual(["r1c0", "r1c1"]);
    for (let i = 0; i < 2; i++)
      expect(await over("r0c2")).toEqual(["r0c1", "r0c2", "r1c1", "r1c2"]);
  });

  it("goes on from its paragraph when someone else writes before it, and ends when that goes", async () => {
    const { editor, over } = dragFrom("after");
    expect(await over("last")).toEqual(["after|la"]);
    editor.dispatch(editor.state.tr.insertText("more ", 5).setMeta("addToHistory", false));
    expect(await over("last")).toEqual(["after|la"]);
    const { doc } = editor.state;
    const from = doc.content.size - doc.lastChild!.nodeSize - doc.child(1).nodeSize;
    editor.dispatch(editor.state.tr.delete(from, from + doc.child(1).nodeSize));
    const left = editor.state.selection;
    await over("r0c0");
    expect(editor.state.selection.eq(left)).toBe(true);
  });

  it("ends when another document is set", async () => {
    const { editor, over } = dragFrom("after");
    await over("last");
    editor.setDocument(createDocument({ type: "doc", content: [p("other one"), p("other two")] }));
    const left = editor.state.selection;
    await over("other two");
    expect(editor.state.selection.eq(left)).toBe(true);
  });
});

it("a number set to the right of its place ends there, one centered is on it", () => {
  const { editor, view } = setup();
  const box = marker(view, "deep").firstElementChild as HTMLElement;
  expect(box.style.width).toBe("0px");
  expect(box.style.justifyContent).toBe("flex-end");
  expect(marker(view, "deep").textContent).toBe("i.\t");
  goTo(editor, "deep");
  editor.run(changeList([level(2, { justification: "center", suffix: "space" })]));
  expect((marker(view, "deep").firstElementChild as HTMLElement).style.transform).toBe(
    "translateX(-50%)",
  );
  expect(marker(view, "deep").textContent).toBe("1. ");
});
