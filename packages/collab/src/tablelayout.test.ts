import {
  createDocument,
  type Editor,
  insertFormula,
  insertText,
  type NodeJSON,
  sort,
  splitCells,
  tableToText,
  undo,
  updateFields,
} from "@folijs/core";
import { describe, expect, it } from "vitest";
import { sessionOf } from "./testing/session.js";

/** Tables two people change at once, over the hub (Phase 53). */

const p = (text = ""): NodeJSON => ({
  type: "paragraph",
  ...(text ? { content: [{ type: "text", text }] } : {}),
});
const table = (...rows: string[][]): NodeJSON => ({
  type: "table",
  attrs: { grid: (rows[0] as string[]).map(() => 2000) },
  content: rows.map((cells) => ({
    type: "tableRow",
    content: cells.map((text) => ({ type: "tableCell", content: [p(text)] })),
  })),
});
const session = () =>
  sessionOf(
    createDocument({
      type: "doc",
      content: [table(["Pears", "12"], ["Apples", "9"], ["Total", ""]), p("End")],
    }),
  );
const goTo = (editor: Editor, text: string) => {
  editor.state.doc.descendants((node, pos) => {
    if (node.isTextblock && node.textContent === text) editor.select(pos + 1);
    return true;
  });
};
const rows = (editor: Editor) => {
  const out: string[] = [];
  editor.state.doc.child(0).forEach((row) => {
    const cells: string[] = [];
    row.forEach((cell) => void cells.push(cell.textContent));
    out.push(cells.join("|"));
  });
  return out;
};

describe("Table Layout with two people (Phase 53)", () => {
  it("a sort, its undo and someone's typing in a row it moves", () => {
    const { a, b, settle } = session();
    goTo(a, "Pears");
    expect(a.run(sort({ keys: [{ field: 0, type: "text" }] }))).toBe(true);
    goTo(b, "Apples");
    b.run(insertText("Red "));
    settle();
    expect(rows(b)).toEqual(["Red Apples|9", "Pears|12", "Total|"]);
    a.run(undo);
    settle();
    expect(rows(b)).toEqual(["Pears|12", "Red Apples|9", "Total|"]);
    b.run(undo);
    settle();
    expect(rows(a)).toEqual(["Pears|12", "Apples|9", "Total|"]);
  });

  it("two sorts at once: one of them, every row once", () => {
    const { a, b, settle } = session();
    goTo(a, "Pears");
    goTo(b, "Pears");
    a.run(sort({ keys: [{ field: 0, type: "text", descending: true }] }));
    b.run(sort({ keys: [{ field: 0, type: "text" }] }));
    settle();
    expect([...rows(a)].sort()).toEqual(["Apples|9", "Pears|12", "Total|"]);
  });

  it("a formula beside someone's figure: worked out again by an update, the same for both", () => {
    const { a, b, settle } = session();
    goTo(a, "");
    expect(a.run(insertFormula("=SUM(ABOVE)"))).toBe(true);
    goTo(b, "9");
    b.run(insertText("1"));
    settle();
    // As Word, a result is of when it was worked out.
    expect(rows(b)[2]).toContain("21");
    updateFields(b);
    settle();
    expect(rows(a)).toEqual(
      ["Pears|12", "Apples|19", "Total|31"].map((r) =>
        expect.stringContaining(r.split("|")[1] as string),
      ),
    );
  });

  it("cells split and a table made text while someone types in them", () => {
    const { a, b, settle } = session();
    goTo(a, "Pears");
    a.run(splitCells({ rows: 1, columns: 2 }));
    goTo(b, "Pears");
    b.run(insertText("Two "));
    settle();
    expect(rows(b)[0]).toBe("Two Pears||12");
    goTo(b, "9");
    a.run(tableToText({ separator: ";" }));
    b.run(insertText("1"));
    settle();
    expect(a.state.doc.child(1).textContent).toBe("Apples;19");
    a.run(undo);
    settle();
    expect(rows(b)[1]).toBe("Apples|19");
  });
});
