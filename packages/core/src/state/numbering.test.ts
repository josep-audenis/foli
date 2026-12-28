import { describe, expect, it } from "vitest";
import type { MarkJSON, NodeJSON } from "../model/index.js";
import { createDocument, type NumberingLevelJSON } from "../v3/document.js";
import {
  BULLET_LIBRARY,
  changeList,
  continueNumbering,
  createEditor,
  createStyle,
  deleteStyle,
  documentLists,
  type Editor,
  fontSizeAt,
  isMarkActive,
  type ListLook,
  listAt,
  listValueAt,
  MULTILEVEL_LIBRARY,
  openDialog,
  removeList,
  restartNumbering,
  selectedNumbers,
  selectNumbers,
  setFontFamily,
  setFontSize,
  setListLevel,
  setListLook,
  setMultilevelList,
  setParagraphStyle,
  setRunEffects,
  setTextColor,
  styleFromSelection,
  toggleMark,
} from "./index.js";
import { sameLevels } from "./numbering.js";
import { wordContext } from "./word.js";

const p = (text: string, attrs?: NodeJSON["attrs"]): NodeJSON => ({
  type: "paragraph",
  ...(attrs ? { attrs } : {}),
  content: [{ type: "text", text }],
});
const editorOf = (...content: NodeJSON[]): Editor =>
  createEditor({ document: createDocument({ type: "doc", content }) });
/** Puts the caret in block `from`, or selects from it to block `to`. */
function select(editor: Editor, from: number, to = from): void {
  const { doc } = editor.state;
  const at = (index: number) => {
    let pos = 0;
    for (let i = 0; i < index; i++) pos += doc.child(i).nodeSize;
    return pos + 1;
  };
  editor.select(at(from), from === to ? at(to) : at(to) + doc.child(to).content.size);
}
/** Every paragraph's number, as it shows (null: none). */
const numbers = (editor: Editor) => {
  const attrs: Record<string, unknown>[] = [];
  editor.state.doc.descendants((node) => {
    if (node.type.name === "paragraph") attrs.push(node.attrs);
    return true;
  });
  const markers = wordContext(editor.state)?.resolver.markers(attrs) ?? [];
  return markers.map((m) => m?.text ?? null);
};
const look = (format: string, text: string): ListLook => ({ format, text });
const contract = MULTILEVEL_LIBRARY[3] as NumberingLevelJSON[];
/** `n` paragraphs, those of `lists` (from, to) in numbered lists of their own. */
const withLists = (n: number, ...lists: [number, number][]): Editor => {
  const editor = editorOf(...Array.from({ length: n }, (_, i) => p(`p${i}`)));
  for (const [from, to] of lists) {
    select(editor, from, to);
    editor.commands.toggleList("orderedList");
  }
  return editor;
};

describe("a library's numbers and bullets", () => {
  it("makes a list of the selected paragraphs, and one right after of the same look goes on", () => {
    const editor = editorOf(p("a"), p("b"), p("c"));
    select(editor, 0, 1);
    expect(editor.run(setListLook(look("upperLetter", "%1.")))).toBe(true);
    select(editor, 2);
    editor.run(setListLook(look("upperLetter", "%1.")));
    expect(numbers(editor)).toEqual(["A.", "B.", "C."]);
    // What it already is changes nothing.
    expect(editor.can(setListLook(look("upperLetter", "%1.")))).toBe(false);
  });

  it("changes the whole list at the caret's level, and no other list, in one step", () => {
    const editor = withLists(5, [0, 1], [3, 4]);
    expect(numbers(editor)).toEqual(["1.", "2.", null, "1.", "2."]);
    select(editor, 1);
    editor.run(setListLook(look("lowerLetter", "%1)")));
    expect(numbers(editor)).toEqual(["a)", "b)", null, "1.", "2."]);
    editor.commands.undo();
    expect(numbers(editor)).toEqual(["1.", "2.", null, "1.", "2."]);
  });

  it("changes the selected items alone when there are several", () => {
    const editor = withLists(4, [0, 3]);
    select(editor, 1, 2);
    editor.run(setListLook(look("upperRoman", "%1.")));
    expect(numbers(editor)).toEqual(["1.", "I.", "II.", "2."]);
  });

  it("changes the bullets that follow one another, not all of the document's", () => {
    const editor = editorOf(p("a"), p("b"), p("c"), p("d"));
    for (const at of [0, 2]) {
      select(editor, at, at === 0 ? 0 : 3);
      editor.commands.toggleList("bulletList");
    }
    select(editor, 3);
    editor.run(setListLook(BULLET_LIBRARY[6] as ListLook));
    expect(numbers(editor)).toEqual(["•", null, "\uf0fc", "\uf0fc"]);
    // Its indents stay.
    expect(listAt(editor.state)?.levels[0]?.paragraph?.indent).toEqual({ left: 720, hanging: 360 });
    editor.commands.undo();
    expect(numbers(editor)).toEqual(["•", null, "•", "•"]);
  });

  it("None takes the selection out of any list, also one its style is in", () => {
    const editor = editorOf(p("a"), p("b"));
    select(editor, 0);
    expect(editor.can(removeList)).toBe(false);
    editor.run(setMultilevelList(contract));
    select(editor, 1);
    editor.commands.toggleList("bulletList");
    select(editor, 0, 1);
    editor.run(removeList);
    expect(numbers(editor)).toEqual([null, null]);
    expect(editor.can(removeList)).toBe(false);
  });

  it("tells the looks the document uses, each once", () => {
    const editor = withLists(6, [0, 1], [3, 3]);
    select(editor, 1);
    editor.run(setListLevel(1));
    select(editor, 5);
    editor.run(setMultilevelList(contract));
    const used = documentLists(editor.state);
    expect(used.numbers).toEqual([look("decimal", "%1.")]);
    expect(used.bullets).toEqual([]);
    expect(used.multilevel).toHaveLength(1);
    expect(sameLevels(used.multilevel[0] ?? [], contract)).toBe(true);
  });
});

describe("a list's level", () => {
  it("Change List Level puts the selected items at a level", () => {
    const editor = withLists(3, [0, 2]);
    select(editor, 1, 2);
    expect(editor.run(setListLevel(2))).toBe(true);
    expect(numbers(editor)).toEqual(["1.", "1.", "2."]);
    expect(editor.can(setListLevel(2))).toBe(false);
    expect(editor.can(setListLevel(9))).toBe(false);
  });

  it("writes only what a dialog changed, over what the list became since", () => {
    const editor = withLists(1, [0, 0]);
    select(editor, 0);
    const from = listAt(editor.state)?.levels as NumberingLevelJSON[];
    editor.run(changeList([{ ...from[0], level: 0, start: 4 }]));
    const indent = { left: 1000, hanging: 400 };
    editor.run(changeList([{ ...from[0], level: 0, paragraph: { indent } }], { from }));
    expect(listAt(editor.state)?.levels[0]).toMatchObject({ start: 4, paragraph: { indent } });
  });

  it("leaves out a restart that only repeats the default: Word would show no number", () => {
    const editor = withLists(1, [0, 0]);
    const level = listAt(editor.state)?.levels[2] as NumberingLevelJSON;
    editor.run(changeList([{ ...level, restart: 2, text: "%3)" }]));
    expect(listAt(editor.state)?.levels[2]).not.toHaveProperty("restart");
  });
});

describe("restart, continue, set the value", () => {
  it("restarts from the paragraph on, and continues again", () => {
    const editor = withLists(4, [0, 3]);
    select(editor, 2);
    expect(editor.run(restartNumbering())).toBe(true);
    expect(numbers(editor)).toEqual(["1.", "2.", "1.", "2."]);
    expect(listValueAt(editor.state)).toEqual({ value: 1, format: "decimal", first: true });
    expect(editor.can(restartNumbering())).toBe(false);
    // Changed again in place: no list more.
    const { length } = editor.getDocument().numbering.instances;
    editor.run(restartNumbering(7));
    expect(numbers(editor)).toEqual(["1.", "2.", "7.", "8."]);
    expect(editor.getDocument().numbering.instances).toHaveLength(length);
    editor.run(continueNumbering);
    expect(numbers(editor)).toEqual(["1.", "2.", "3.", "4."]);
    expect(editor.can(continueNumbering)).toBe(false);
    for (let i = 0; i < 3; i++) editor.commands.undo();
    expect(numbers(editor)).toEqual(["1.", "2.", "3.", "4."]);
  });

  it("at a level under others, up to the next paragraph above it", () => {
    const editor = withLists(6, [0, 5]);
    for (const at of [1, 2, 4, 5]) {
      select(editor, at);
      editor.run(setListLevel(1));
    }
    select(editor, 1);
    editor.run(restartNumbering(5));
    expect(numbers(editor)).toEqual(["1.", "5.", "6.", "2.", "1.", "2."]);
  });

  it("goes on from the list before that numbers alike, whatever is between", () => {
    const editor = withLists(5, [0, 1], [3, 4]);
    select(editor, 3);
    editor.run(continueNumbering);
    expect(numbers(editor)).toEqual(["1.", "2.", null, "3.", "4."]);
  });

  it("restarts headings their style numbers", () => {
    const editor = editorOf(p("a"), p("b"), p("c"));
    select(editor, 0, 2);
    editor.run(setMultilevelList(contract));
    select(editor, 1);
    editor.run(restartNumbering());
    expect(numbers(editor)).toEqual(["1.", "1.", "2."]);
    editor.run(continueNumbering);
    expect(numbers(editor)).toEqual(["1.", "2.", "3."]);
  });

  it("does not apply to a bullet, outside a list, or for a number Word does not take", () => {
    const editor = editorOf(p("a"), p("b"));
    select(editor, 0);
    expect(editor.can(restartNumbering(3))).toBe(false);
    expect(editor.can(openDialog("numberingValue"))).toBe(false);
    editor.commands.toggleList("bulletList");
    expect(editor.can(restartNumbering(3))).toBe(false);
    expect(editor.can(openDialog("numberingValue"))).toBe(false);
    expect(editor.can(openDialog("listIndents"))).toBe(true);
    editor.commands.toggleList("orderedList");
    for (const value of [-1, 1.5, 40_000]) expect(editor.can(restartNumbering(value))).toBe(false);
    expect(editor.can(openDialog("numberingValue"))).toBe(true);
  });
});

describe("a list of several levels", () => {
  it("numbers a contract's clauses on headings, added to an empty document", () => {
    const editor = editorOf(p("a"), p("b"), p("c"), p("d"), p("e"));
    select(editor, 0);
    editor.run(setMultilevelList(contract));
    for (const [at, style] of [
      [1, "Heading2"],
      [2, "Heading3"],
      [3, "Heading4"],
      [4, "Heading2"],
    ] as const) {
      select(editor, at);
      editor.run(setParagraphStyle(style));
    }
    expect(numbers(editor)).toEqual(["1.", "1.1", "(a)", "(i)", "1.2"]);
    const { styles, numbering } = editor.getDocument();
    const id = numbering.instances.at(-1)?.id;
    expect(styles.find((s) => s.id === "Heading3")?.paragraph?.numbering).toEqual({ id, level: 2 });
    // A list level deeper is the next heading.
    select(editor, 4);
    editor.run(setListLevel(2));
    expect(editor.state.doc.child(4).attrs.style).toBe("Heading3");
    expect(numbers(editor)).toEqual(["1.", "1.1", "(a)", "(i)", "(b)"]);
    // The same one again joins it: no definition more.
    const before = editor.getDocument().numbering;
    select(editor, 4);
    expect(editor.can(setMultilevelList(contract))).toBe(false);
    expect(editor.getDocument().numbering).toEqual(before);
  });

  it("links a style to one level, and its old one lets it go, both ways", () => {
    const editor = editorOf(p("a"), p("b"));
    select(editor, 0, 1);
    editor.run(setMultilevelList(contract));
    select(editor, 1);
    editor.run(setParagraphStyle("Heading2"));
    const levels = listAt(editor.state)?.levels as NumberingLevelJSON[];
    const { style: _style, ...second } = levels[1] as NumberingLevelJSON;
    editor.run(changeList([second]));
    // Its paragraph keeps its number, as its own.
    expect(numbers(editor)).toEqual(["1.", "1.1"]);
    const heading2 = () => editor.getDocument().styles.find((s) => s.id === "Heading2");
    expect(heading2()?.paragraph?.numbering).toBeUndefined();
    // Given to the third level instead of Heading 3.
    editor.run(changeList([{ ...(levels[2] as NumberingLevelJSON), style: "Heading2" }]));
    expect(listAt(editor.state)?.levels.map((l) => l.style)).toEqual([
      ...["Heading1", undefined, "Heading2", "Heading4"],
      ...Array(5).fill(undefined),
    ]);
    expect(heading2()?.paragraph?.numbering).toMatchObject({ level: 2 });
    const heading3 = editor.getDocument().styles.find((s) => s.id === "Heading3");
    expect(heading3?.paragraph?.numbering).toBeUndefined();
    // Another list takes it over.
    editor.run(removeList);
    editor.run(setParagraphStyle("Normal"));
    editor.run(setMultilevelList(MULTILEVEL_LIBRARY[2] as NumberingLevelJSON[]));
    const named = editor
      .getDocument()
      .numbering.abstracts.flatMap((a) => a.levels.filter((l) => l.style === "Heading2"));
    expect(named).toHaveLength(1);
  });

  it("changes a plain list whole, and gives it back in one step", () => {
    const editor = withLists(3, [0, 2]);
    select(editor, 1);
    editor.run(setListLevel(1));
    editor.run(setMultilevelList(MULTILEVEL_LIBRARY[1] as NumberingLevelJSON[]));
    expect(numbers(editor)).toEqual(["1", "1.1", "2"]);
    editor.commands.undo();
    expect(numbers(editor)).toEqual(["1.", "1.", "2."]);
  });

  it("a new style from a list item takes the list, and its level names the style", () => {
    const editor = withLists(3, [0, 0], [2, 2]);
    select(editor, 0);
    const made = styleFromSelection(editor.state, "paragraph");
    editor.run(createStyle({ name: "Clause", type: "paragraph", ...made }, { apply: true }));
    expect(numbers(editor)).toEqual(["1.", null, "1."]);
    expect(listAt(editor.state)?.levels[0]?.style).toBe("Clause");
    // The other list, which had the same definition, is not the style's.
    select(editor, 2);
    expect(listAt(editor.state)?.levels[0]?.style).toBeUndefined();
    editor.run(deleteStyle("Clause"));
    expect(
      editor.getDocument().numbering.abstracts.some((a) => a.levels.some((l) => l.style)),
    ).toBe(false);
  });
});

describe("the numbers selected", () => {
  const run = (editor: Editor): MarkJSON[] => listAt(editor.state)?.levels[0]?.run ?? [];

  it("formatting goes to the numbers of the level, not to the text", () => {
    const editor = withLists(2, [0, 1]);
    select(editor, 1);
    expect(editor.can(selectNumbers)).toBe(true);
    editor.run(selectNumbers);
    expect(selectedNumbers(editor.state)).toMatchObject({ level: 0 });
    editor.run(toggleMark("bold"));
    editor.run(setTextColor("#ff0000"));
    editor.run(setFontSize(20));
    editor.run(setFontFamily("Arial"));
    expect(isMarkActive(editor.state, "bold")).toBe(true);
    expect(fontSizeAt(editor.state)).toBe(20);
    expect(
      run(editor)
        .map((m) => m.type)
        .sort(),
    ).toEqual(["bold", "color", "font", "fontSize"]);
    expect(editor.state.doc.child(1).firstChild?.marks).toEqual([]);
    editor.commands.undo();
    expect(
      run(editor)
        .map((m) => m.type)
        .sort(),
    ).toEqual(["bold", "color", "fontSize"]);
    editor.run(toggleMark("bold"));
    expect(isMarkActive(editor.state, "bold")).toBe(false);
    // Several at once are one step.
    editor.run(setRunEffects({ bold: true, italic: true }));
    expect(isMarkActive(editor.state, "italic")).toBe(true);
  });

  it("turns off what the paragraph's mark gives the number", () => {
    const editor = editorOf(p("a", { markFormat: [{ type: "bold", attrs: { value: true } }] }));
    select(editor, 0);
    editor.commands.toggleList("orderedList");
    editor.run(selectNumbers);
    expect(isMarkActive(editor.state, "bold")).toBe(true);
    editor.run(toggleMark("bold"));
    expect(isMarkActive(editor.state, "bold")).toBe(false);
  });

  it("stays on the bullets formatted apart from the document's others", () => {
    const editor = editorOf(p("a"), p("b"), p("c"));
    for (const at of [0, 2]) {
      select(editor, at);
      editor.commands.toggleList("bulletList");
    }
    editor.run(selectNumbers);
    editor.run(setRunEffects({ bold: true, italic: true }));
    expect(
      run(editor)
        .map((m) => m.type)
        .sort(),
    ).toEqual(["bold", "italic"]);
    select(editor, 0);
    expect(run(editor)).toEqual([]);
  });

  it("is over when the caret moves, something is typed or the list is gone", () => {
    const editor = withLists(2, [0, 1]);
    const over = (act: () => void) => {
      select(editor, 0);
      editor.run(selectNumbers);
      expect(selectedNumbers(editor.state)).not.toBeNull();
      act();
      expect(selectedNumbers(editor.state)).toBeNull();
    };
    over(() => select(editor, 1));
    over(() => editor.commands.insertText("x"));
    over(() => editor.run(removeList));
    select(editor, 0);
    expect(editor.can(selectNumbers)).toBe(false);
  });
});
