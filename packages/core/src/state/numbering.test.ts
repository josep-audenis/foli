import { describe, expect, it } from "vitest";
import type { MarkJSON, NodeJSON } from "../model/index.js";
import {
  createDocument,
  type FoliDocument,
  type NumberingLevelJSON,
  type StyleJSON,
} from "../v3/document.js";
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
  type ListAt,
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
    // What only the style numbered has no number now, as in Word.
    expect(numbers(editor)).toEqual(["1.", null]);
    select(editor, 0);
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
    select(editor, 1);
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

describe("a level and its style", () => {
  const nine = (more: Record<number, Partial<NumberingLevelJSON>> = {}): NumberingLevelJSON[] =>
    Array.from({ length: 9 }, (_, level) => ({
      ...{ level, start: 1, format: "decimal", text: `%${level + 1}.`, ...more[level] },
    }));
  const numbered = (id: string, numbering: { id: number; level: number }): StyleJSON => ({
    ...{ id, name: id, type: "paragraph" as const, paragraph: { numbering } },
  });
  const documentOf = (
    content: NodeJSON[],
    numbering: FoliDocument["numbering"],
    styles: StyleJSON[],
    stories?: FoliDocument["stories"],
  ) => {
    const base = createDocument({ type: "doc", content });
    return createEditor({
      document: {
        ...{ ...base, styles: [...base.styles, ...styles], numbering },
        ...(stories ? { stories } : {}),
      },
    });
  };
  const styleOf = (editor: Editor, id: string) =>
    editor.getDocument().styles.find((s) => s.id === id)?.paragraph?.numbering;
  const make = (editor: Editor, at: number, name: string) => {
    select(editor, at);
    const made = styleFromSelection(editor.state, "paragraph");
    return editor.run(createStyle({ name, type: "paragraph", ...made }, { apply: true }));
  };

  it("a new style takes the number off no other style of the list", () => {
    const editor = withLists(4, [0, 3]);
    make(editor, 0, "Clause A");
    make(editor, 1, "Clause B");
    select(editor, 2);
    editor.run(setListLevel(1));
    expect(numbers(editor)).toEqual(["1.", "2.", "1.", "3."]);
    make(editor, 2, "Clause C");
    expect(numbers(editor)).toEqual(["1.", "2.", "1.", "3."]);
  });

  /** The list style Outline (list 4), and list 5 that goes through it. */
  const throughStyle = () =>
    documentOf(
      [
        p("h", { style: "HA" }),
        p("item", { numbering: { id: 4, level: 2 } }),
        p("q", { numbering: { id: 5, level: 0 } }),
        p("r", { numbering: { id: 5, level: 1 } }),
      ],
      {
        abstracts: [
          { id: 2, styleLink: "Outline", levels: nine({ 0: { style: "HA" } }) },
          { id: 3, numStyleLink: "Outline", levels: [] },
        ],
        instances: [
          { id: 4, abstract: 2 },
          { id: 5, abstract: 3 },
        ],
      },
      [
        numbered("HA", { id: 4, level: 0 }),
        { id: "Outline", name: "Outline", type: "numbering", paragraph: { numbering: { id: 4 } } },
        { id: "HC", name: "HC", type: "paragraph" },
      ],
    );

  it("a list style and the lists that go through it keep their numbers", () => {
    const editor = throughStyle();
    const before = numbers(editor);
    make(editor, 1, "Clause");
    expect(numbers(editor)).toEqual(before);
    expect(styleOf(editor, "Outline")).toEqual({ id: 4 });
  });

  it("a level linked from a list that goes through a list style is linked where the levels are", () => {
    const editor = throughStyle();
    const before = numbers(editor);
    select(editor, 3);
    const second = listAt(editor.state)?.levels[1] as NumberingLevelJSON;
    editor.run(changeList([{ ...second, style: "HC" }]));
    expect(numbers(editor)).toEqual(before);
    const { abstracts } = editor.getDocument().numbering;
    expect(abstracts[0]?.levels.slice(0, 3).map((l) => l.style)).toEqual(["HA", "HC", undefined]);
    expect(abstracts[1]?.levels).toEqual([]);
    expect(styleOf(editor, "HA")).toEqual({ id: 4, level: 0 });
    expect(styleOf(editor, "HC")).toEqual({ id: 4, level: 1 });
    expect(styleOf(editor, "Outline")).toEqual({ id: 4 });
    editor.commands.undo();
    expect(numbers(editor)).toEqual(before);
  });

  const withHeader = () =>
    documentOf(
      [p("one", { style: "A" }), p("own", { numbering: { id: 1, level: 0 } })],
      {
        abstracts: [{ id: 0, levels: nine({ 0: { style: "A" } }) }],
        instances: [{ id: 1, abstract: 0 }],
      },
      [numbered("A", { id: 1, level: 0 }), { id: "B", name: "B", type: "paragraph" }],
      { rId90: { kind: "header", content: { type: "doc", content: [p("head", { style: "A" })] } } },
    );
  it("unlinked, takes the number off the style's text everywhere, as Word does", () => {
    for (const from of ["body", "header"]) {
      const editor = withHeader();
      const header = editor.story("rId90") as Editor;
      const here = from === "body" ? editor : header;
      select(here, 0);
      const at = listAt(here.state) as ListAt;
      const { style: _style, ...first } = at.levels[0] as NumberingLevelJSON;
      here.run(changeList([first]));
      expect([numbers(editor), numbers(header)]).toEqual([[null, "1."], [null]]);
      editor.commands.undo();
      expect([numbers(editor), numbers(header)]).toEqual([["1.", "2."], ["1."]]);
    }
  });
  it("linked to another style, numbers that one's text and no more the first one's", () => {
    const editor = withHeader();
    select(editor, 0);
    const first = listAt(editor.state)?.levels[0] as NumberingLevelJSON;
    editor.run(changeList([{ ...first, style: "B" }]));
    expect(editor.state.doc.child(0).attrs.style).toBe("A");
    expect(editor.state.doc.child(1).attrs).toMatchObject({ style: "B", numbering: null });
    expect([numbers(editor), numbers(editor.story("rId90") as Editor)]).toEqual([
      [null, "1."],
      [null],
    ]);
  });

  it("another list from the menu takes no number off headings, here or in a header", () => {
    const editor = withHeader();
    select(editor, 0);
    editor.run(setMultilevelList(MULTILEVEL_LIBRARY[0] as NumberingLevelJSON[]));
    expect(numbers(editor)).toEqual(["1)", "2)"]);
    expect(numbers(editor.story("rId90") as Editor)).toEqual(["1."]);
    expect(styleOf(editor, "A")).toEqual({ id: 1, level: 0 });
    editor.commands.undo();
    expect(numbers(editor)).toEqual(["1.", "2."]);
  });

  it("paragraphs put in a list of fewer levels keep a number", () => {
    const content = [0, 0, 0, 2, 0].map((level, i) =>
      p(`p${i}`, { numbering: { id: i < 2 ? 1 : 2, level } }),
    );
    const open = () =>
      documentOf(
        content,
        {
          abstracts: [
            { id: 0, levels: nine().slice(0, 1) },
            { id: 1, levels: nine() },
          ],
          instances: [
            { id: 1, abstract: 0 },
            { id: 2, abstract: 1 },
          ],
        },
        [],
      );
    let editor = open();
    select(editor, 2);
    editor.run(continueNumbering);
    expect(numbers(editor)).toEqual(["1.", "2.", "3.", "4.", "5."]);
    editor = open();
    select(editor, 0, 3);
    editor.run(setListLook(look("upperRoman", "%1.")));
    expect(numbers(editor)).toEqual(["I.", "II.", "III.", "IV.", "1."]);
  });

  it("refuses text that no file can hold", () => {
    const editor = withLists(2, [0, 0]);
    select(editor, 0);
    const first = listAt(editor.state)?.levels[0] as NumberingLevelJSON;
    for (const text of ["%1\u0001", "\ud800%1", "%1\uffff"]) {
      expect(editor.can(setListLook(look("decimal", text)))).toBe(false);
      expect(editor.can(changeList([{ ...first, text }]))).toBe(false);
      expect(editor.can(setMultilevelList([{ ...first, text }]))).toBe(false);
      select(editor, 1);
      expect(editor.can(setListLook(look("bullet", text)))).toBe(false);
      select(editor, 0);
    }
    expect(editor.can(setListLook(look("decimal", "😀%1")))).toBe(true);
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
