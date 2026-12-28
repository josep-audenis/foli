import {
  changeList,
  createDocument,
  deleteStyle,
  type Editor,
  type FoliDocument,
  insertText,
  type ListLook,
  listAt,
  listValueAt,
  MULTILEVEL_LIBRARY,
  type NodeJSON,
  type NumberingLevelJSON,
  restartNumbering,
  selectedNumbers,
  selectNumbers,
  setListLook,
  setMultilevelList,
  setParagraphStyle,
  toggleMark,
} from "@folijs/core";
import { describe, expect, it } from "vitest";
import { sessionOf } from "./testing/session.js";

/** Lists two people change at once (Phase 51). */

const paragraph = (text: string, attrs: NodeJSON["attrs"] = {}): NodeJSON => ({
  type: "paragraph",
  attrs,
  content: [{ type: "text", text }],
});
const LEVELS: NumberingLevelJSON[] = [
  { level: 0, start: 1, format: "decimal", text: "%1.", paragraph: { indent: { left: 720 } } },
  { level: 1, start: 1, format: "lowerLetter", text: "%2)" },
];
const document = (): FoliDocument => {
  const item = { numbering: { id: 1, level: 0 } };
  const made = createDocument({
    type: "doc",
    content: [paragraph("One", item), paragraph("Two", item), paragraph("Three", item)],
  });
  return {
    ...made,
    styles: [...made.styles, { id: "Clause", type: "paragraph", name: "Clause" }],
    numbering: { abstracts: [{ id: 0, levels: LEVELS }], instances: [{ id: 1, abstract: 0 }] },
  };
};
const session = () => sessionOf(document());
/** The start of the paragraph `text` is in. */
const goTo = (editor: Editor, text: string) => {
  editor.state.doc.descendants((node, pos) => {
    if (node.isTextblock && node.textContent.includes(text)) editor.select(pos + 1);
    return true;
  });
};
const level = (editor: Editor, at = 0) =>
  listAt(editor.state)?.levels.find((l) => l.level === at) as NumberingLevelJSON;
const bullet = (text: string, font: string): ListLook => ({
  format: "bullet",
  text,
  run: [{ type: "font", attrs: { ascii: font, hAnsi: font } }],
});

describe("lists two people change at once", () => {
  it("a number is one side's, whole: its format, text, font and what follows it", () => {
    const { a, b, settle } = session();
    goTo(a, "One");
    goTo(b, "One");
    a.run(changeList([{ ...level(a), format: "bullet", text: "x", suffix: "space" }]));
    b.run(changeList([{ ...level(b), text: "(%1)" }]));
    settle();
    expect(level(a)).toMatchObject({ format: "decimal", text: "(%1)" });
    expect(level(a)).not.toHaveProperty("suffix");
    // Undone, the other's number stays as it is, whole.
    a.commands.undo();
    settle();
    expect(level(b)).toMatchObject({ format: "decimal", text: "(%1)" });
    b.commands.undo();
    settle();
    expect(level(b)).toEqual(LEVELS[0]);
  });

  it("two changes of one level's other properties are both there", () => {
    const { a, b, settle } = session();
    goTo(a, "One");
    goTo(b, "One");
    a.run(changeList([{ ...level(a), paragraph: { indent: { left: 1440 } } }]));
    b.run(setListLook({ format: "upperRoman", text: "%1." }));
    settle();
    const both = { format: "upperRoman", text: "%1.", paragraph: { indent: { left: 1440 } } };
    expect(level(a)).toMatchObject(both);
    b.commands.undo();
    settle();
    expect(level(a)).toMatchObject({ ...both, format: "decimal" });
  });

  it("a bullet of the text's own font does not get the font of the other's", () => {
    const { a, b, settle } = session();
    goTo(a, "One");
    goTo(b, "One");
    a.run(changeList([{ ...level(a), ...bullet("\uf0b7", "Symbol") }]));
    b.run(changeList([{ ...level(b), format: "bullet", text: "–" }]));
    settle();
    expect(level(a)).toMatchObject({ format: "bullet", text: "–" });
    expect(level(a)).not.toHaveProperty("run");
  });

  it("a style deleted while a level is linked to it: the item keeps its number, the level names no style that is not there", () => {
    for (const deleteFirst of [true, false]) {
      const { a, b, settle } = session();
      goTo(b, "One");
      const remove = () => a.run(deleteStyle("Clause"));
      if (deleteFirst) remove();
      b.run(changeList([{ ...level(b), style: "Clause" }]));
      if (!deleteFirst) remove();
      const { numbering, styles } = settle();
      const named = numbering.abstracts.flatMap((x) => x.levels.flatMap((l) => l.style ?? []));
      expect(named.filter((id) => !styles.some((s) => s.id === id))).toEqual([]);
      goTo(b, "One");
      if (deleteFirst) expect(listValueAt(b.state)?.value).toBe(1);
    }
  });

  it("what does not merge (ADR-0027): a shared definition's two changes, one style on two levels", () => {
    const { a, b, settle } = session();
    // "Three" starts again: a list of the same definition.
    goTo(a, "Three");
    a.run(restartNumbering(1));
    settle();
    goTo(a, "One");
    goTo(b, "One");
    a.run(changeList([{ ...level(a), paragraph: { indent: { left: 1440 } } }]));
    b.run(setListLook({ format: "upperRoman", text: "%1." }));
    settle();
    const late = { format: "upperRoman", paragraph: { indent: { left: 720 } } };
    expect(level(a)).toMatchObject(late);
    expect(level(b)).toMatchObject(late);
    a.run(changeList([{ ...level(a), style: "Clause" }]));
    b.run(changeList([{ ...level(b, 1), style: "Clause" }]));
    settle();
    expect([level(a).style, level(a, 1).style]).toEqual(["Clause", "Clause"]);
    // The next change of the link puts it right.
    a.run(changeList([{ ...level(a), style: "Clause", start: 2 }]));
    settle();
    expect([level(b).style, level(b, 1).style]).toEqual(["Clause", undefined]);
  });

  it("two people's new lists at once are two, and each undoes its own", () => {
    const { a, b, settle } = session();
    goTo(a, "One");
    goTo(b, "Three");
    a.run(restartNumbering(5));
    b.run(restartNumbering(9));
    settle();
    goTo(a, "Two");
    expect(listValueAt(a.state)?.value).toBe(6);
    goTo(a, "Three");
    expect(listValueAt(a.state)?.value).toBe(9);
    b.commands.undo();
    settle();
    expect(listValueAt(a.state)?.value).toBe(7);
  });

  it("a heading's list given twice at once numbers the headings of both once", () => {
    const { a, b, settle } = session();
    const contract = MULTILEVEL_LIBRARY[3] as NumberingLevelJSON[];
    goTo(a, "One");
    goTo(b, "One");
    a.run(setMultilevelList(contract));
    b.run(setMultilevelList(contract));
    const { numbering, styles } = settle();
    const id = styles.find((s) => s.id === "Heading1")?.paragraph?.numbering?.id;
    const { abstract } = numbering.instances.find((n) => n.id === id) ?? {};
    const named = numbering.abstracts.find((x) => x.id === abstract)?.levels;
    expect(named?.slice(0, 4).map((l) => l.style)).toEqual([
      ...["Heading1", "Heading2", "Heading3", "Heading4"],
    ]);
    goTo(a, "Two");
    a.run(setParagraphStyle("Heading1"));
    settle();
    goTo(b, "Two");
    expect(listValueAt(b.state)?.value).toBe(2);
  });

  it("the numbers stay selected while someone else types, and not once their list is gone", () => {
    const { a, b, settle } = session();
    goTo(a, "Two");
    a.run(selectNumbers);
    goTo(b, "One");
    b.run(insertText("Before "));
    settle();
    expect(selectedNumbers(a.state)).toEqual({ id: 1, level: 0 });
    a.run(toggleMark("bold"));
    settle();
    expect(level(b).run?.map((m) => m.type)).toEqual(["bold"]);
    goTo(b, "Two");
    b.commands.toggleList("orderedList");
    settle();
    expect(selectedNumbers(a.state)).toBeNull();
  });
});
