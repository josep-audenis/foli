import {
  addComment,
  CellSelection,
  type Command,
  createDocument,
  createEditor,
  deleteCells,
  deleteColumns,
  deleteRows,
  deleteSelection,
  deleteTable,
  type Editor,
  insertCells,
  insertColumn,
  insertFormula,
  insertRow,
  insertText,
  mergeCells,
  moveBlocks,
  Node,
  type NodeJSON,
  redo,
  resolveComment,
  setCellShading,
  sort,
  sortTarget,
  splitCells,
  splitTable,
  TextSelection,
  tableToText,
  textToTable,
  textToTablePlan,
  undo,
  updateFields,
} from "@folijs/core";
import { gridOf } from "@folijs/core/internal";
import { describe, expect, it, vi } from "vitest";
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

/** Cells by a comma, rows by `/`, paragraphs in a cell by `|`; `*2`: across two columns. */
const shapeOf = ({ state }: Editor): string => {
  const shape = (node: typeof state.doc): string =>
    node.isTextblock
      ? node.content.content.map((n) => (n.type.name === "tab" ? "→" : n.textContent)).join("")
      : node.type.name === "table"
        ? `[${node.content.content.map((row) => row.content.content.map((cell) => `${cell.attrs.gridSpan ? `*${cell.attrs.gridSpan}` : ""}${cell.content.content.map(shape).join("|")}`).join(", ")).join(" / ")}]`
        : node.content.content.map(shape).join(" ; ");
  return shape(state.doc);
};
const line = (text: string): NodeJSON => ({
  type: "paragraph",
  content: text
    .split(/(\t)/)
    .filter(Boolean)
    .map((t) => (t === "\t" ? { type: "tab" } : { type: "text", text: t })),
});
const sessionWith = (...content: NodeJSON[]) => sessionOf(createDocument({ type: "doc", content }));
/** Selects the cells from the one at `row`, `column` of the table that is the document's `block`. */
const cells = (editor: Editor, block: number, from: [number, number], to = from) => {
  const { doc } = editor.state;
  let pos = 0;
  for (let i = 0; i < block; i++) pos += doc.child(i).nodeSize;
  const grid = gridOf(doc.child(block), pos);
  const at = ([row, column]: [number, number]) =>
    grid.find((c) => c.row === row && c.column === column)?.pos ?? -1;
  editor.dispatch(
    editor.state.tr.setSelection(CellSelection.create(editor.state.doc, at(from), at(to))),
  );
};
const typeIn = (editor: Editor, block: number, at: [number, number], text: string) => {
  cells(editor, block, at);
  editor.select(((editor.state.selection as CellSelection).cells[0] as number) + 2);
  editor.run(insertText(text));
};

describe("changes of one table that meet", () => {
  it("a split at a row someone deletes, and text whose line they delete, give way", () => {
    const table1 = sessionWith(table(["a1", "b1"], ["a2", "b2"]), p("end"));
    cells(table1.b, 0, [1, 0]);
    expect(table1.b.run(deleteRows)).toBe(true);
    cells(table1.a, 0, [1, 0]);
    expect(table1.a.run(splitTable)).toBe(true);
    table1.settle();
    expect(shapeOf(table1.a)).toBe("[a1, b1] ; end");
    // It still sends: the next change arrives.
    typeIn(table1.a, 0, [0, 0], "Z");
    table1.settle();
    expect(shapeOf(table1.b)).toBe("[Za1, b1] ; end");

    const text = sessionWith(line("a\tb"), line("c\td"), p("end"));
    text.b.dispatch(text.b.state.tr.delete(5, 10));
    text.a.dispatch(text.a.state.tr.setSelection(TextSelection.create(text.a.state.doc, 1, 7)));
    expect(text.a.run(textToTable())).toBe(true);
    text.settle();
    text.a.select(1);
    text.a.run(insertText("Z"));
    text.settle();
    expect(shapeOf(text.b)).toContain("Z");
  });

  it.each<[string, Command]>([
    ["merge", mergeCells],
    ["split", splitCells({ rows: 1, columns: 2 })],
  ])("a cell shaded while a %s changes its span keeps the span", (name, command) => {
    for (const first of ["shade", "change"]) {
      const { a, b, settle } = sessionWith(table(["a1", "b1", "c1"], ["a2", "b2", "c2"]), p("end"));
      const shade = () => {
        cells(b, 0, name === "merge" ? [0, 1] : [1, 1]);
        expect(b.run(setCellShading("FF0000"))).toBe(true);
      };
      if (first === "shade") shade();
      cells(a, 0, [0, 1], name === "merge" ? [0, 2] : [0, 1]);
      expect(a.run(command)).toBe(true);
      if (first === "change") shade();
      settle();
      const { doc } = b.state;
      const widths = doc
        .child(0)
        .content.content.map((row) =>
          row.content.content.reduce((sum, c) => sum + ((c.attrs.gridSpan as number) ?? 1), 0),
        );
      const columns = (doc.child(0).attrs.grid as number[]).length;
      expect(widths, `${first} first: ${shapeOf(b)}`).toEqual([columns, columns]);
    }
  });

  it("typing goes on where it was when a table becomes text and text a table, blanks or not", () => {
    const text = sessionWith(
      {
        ...table(["", ""], ["a2", "b2"]),
        content: [
          {
            type: "tableRow",
            content: [
              { type: "tableCell", content: [p()] },
              { type: "tableCell", content: [p("b1"), p()] },
            ],
          },
          ...(table(["a2", "b2"]).content as NodeJSON[]),
        ],
      },
      p("end"),
    );
    cells(text.a, 0, [0, 0]);
    expect(text.a.run(tableToText())).toBe(true);
    typeIn(text.b, 0, [1, 0], "X");
    typeIn(text.b, 0, [1, 1], "Y");
    text.settle();
    expect(shapeOf(text.a)).toBe("→b1 ;  ; Xa2→Yb2 ; end");

    const lines = sessionWith(p(), line("\tJan"), line("Rent\t10"), p("end"));
    const { doc } = lines.a.state;
    lines.a.dispatch(lines.a.state.tr.setSelection(TextSelection.create(doc, 1, 14)));
    expect(lines.a.run(textToTable())).toBe(true);
    goTo(lines.b, "Rent10");
    lines.b.run(insertText("X"));
    lines.settle();
    expect(shapeOf(lines.a)).toBe("[,  / , Jan / XRent, 10] ; end");
  });

  it.each<[string, Command]>([
    ["cells split", splitCells({ rows: 1, columns: 2 })],
    ["cells put in, down", insertCells("down")],
    ["cells put in, right", insertCells("right")],
    ["a table split", splitTable],
  ])("typing stays in its row where figures repeat: %s", (_, command) => {
    // Each row's cells in turn, against typing in each cell of the other row.
    for (const row of [0, 1])
      for (const column of [1, 2])
        for (const other of [1, 2]) {
          const rows = [
            ["Item0", "0", "0"],
            ["Item1", "0", "0"],
          ];
          const { a, b, settle } = sessionWith(table(...rows), p("end"));
          cells(a, 0, [row, column]);
          expect(a.run(command)).toBe(true);
          typeIn(b, 0, [1 - row, other], "Z");
          settle();
          const found = shapeOf(b);
          const [first, second] = found.split("Item1");
          expect((row ? first : second)?.split("Z"), found).toHaveLength(2);
        }
  });

  it("typing in a blank cell that is merged goes on in the merged cell", () => {
    const { a, b, settle } = sessionWith(table(["a", "", "c"]), p("end"));
    cells(a, 0, [0, 0], [0, 2]);
    expect(a.run(mergeCells)).toBe(true);
    typeIn(b, 0, [0, 1], "Z");
    settle();
    expect(shapeOf(b)).toBe("[*3a|cZ] ; end");
  });

  it.each<[string, readonly Command[], string]>([
    ["undone", [undo], "a2"],
    ["undone and made again", [undo, redo], ""],
    ["undone, made again and undone", [undo, redo, undo], "a2"],
  ])("a row's deletion %s, while its cells are merged, is never two rows", (_, then, kept) => {
    for (const command of [mergeCells, deleteCells("left")]) {
      const rows = [
        ["a1", "b1", "c1"],
        ["a2", "b2", "c2"],
        ["a3", "b3", "c3"],
      ];
      const { a, b, settle } = sessionWith(table(...rows), p("end"));
      cells(b, 0, [1, 1], [1, 2]);
      expect(b.run(command)).toBe(true);
      cells(a, 0, [1, 0]);
      expect(a.run(deleteRows)).toBe(true);
      for (const next of then) a.run(next);
      settle();
      const found = shapeOf(a);
      // Merged meanwhile, the row is not the one deleted: it stays.
      expect(found.split("a2"), found).toHaveLength(2);
      if (kept) expect(a.state.doc.child(0).childCount).toBe(3);
    }
  });

  it("a comment on text that goes with a step left out goes too", () => {
    const { a, b, settle } = sessionWith(table(["a1", "b1"], ["a2", "b2"]), p("last"));
    // B's is the first to arrive.
    cells(b, 0, [1, 1]);
    b.run(insertColumn(1));
    cells(a, 0, [1, 1]);
    a.run(insertCells("right"));
    typeIn(a, 0, [1, 1], "MINE");
    const { from } = a.state.selection;
    a.select(from - 4, from);
    expect(a.run(addComment([p("why")]))).toBe(true);
    // Changed too, before it is sent.
    const [comment] = a.getDocument().comments;
    expect(a.run(resolveComment(comment?.id as number, true))).toBe(true);
    settle();
    expect(shapeOf(a)).toBe(shapeOf(b));
    expect(shapeOf(a)).not.toContain("MINE");
    expect(a.getDocument().comments).toEqual([]);
    expect(b.getDocument().comments).toEqual([]);
  });

  /** The text from `from` to the end of the paragraph `to`, deleted. */
  const deleteFrom = (editor: Editor, from: string, to: string) => {
    goTo(editor, from);
    const start = editor.state.selection.from;
    goTo(editor, to);
    const end = editor.state.selection.from + to.length;
    editor.dispatch(
      editor.state.tr.setSelection(TextSelection.create(editor.state.doc, start, end)),
    );
    return editor.run(deleteSelection);
  };

  it.each([1, 2, 3, 4, 5])(
    "text deleted into a table, undone and redone (%i) is there once or not at all",
    (times) => {
      const theirs: [Command, string][] = [
        [insertColumn(1), "x. ; one. ; two. ; [a1., b1.,  / a2., b2., ] ; end"],
        [insertRow(1), "x. ; one. ; two. ; [a1., b1. / ,  / a2., b2.] ; end"],
        [insertText("Z"), "x. ; one. ; two. ; [a1., Zb1. / a2., b2.] ; end"],
      ];
      for (const [command, kept] of theirs) {
        const { a, b, settle } = sessionWith(
          ...[p("x."), p("one."), p("two."), table(["a1.", "b1."], ["a2.", "b2."]), p("end")],
        );
        // Sent first: what the other does waits for it.
        goTo(b, "b1.");
        expect(b.run(command)).toBe(true);
        expect(deleteFrom(a, "one.", "a1.")).toBe(true);
        for (let i = 0; i < times; i++) expect(a.run(i % 2 ? redo : undo)).toBe(true);
        settle();
        expect(shapeOf(b)).toBe(shapeOf(a));
        if (times % 2) expect(shapeOf(a)).toBe(kept);
        else expect(shapeOf(a)).not.toMatch(/one|two/);
        // And one more: "two." was there twice.
        a.run(times % 2 ? redo : undo);
        settle();
        for (const word of ["one.", "two.", "a1.", "b1.", "a2."])
          expect(shapeOf(a).split(word).length, `${word} in ${shapeOf(a)}`).toBeLessThan(3);
      }
    },
  );

  it("what someone did and undid before it was sent changes nothing of the others'", () => {
    const words = ["x0.", "x1.", "a0.", "b0.", "c0.", "a1.", "b1.", "c1.", "a2.", "c2.", "y0."];
    for (let seed = 1; seed <= 150; seed++) {
      let state = seed;
      const int = (n: number) => {
        state = (Math.imul(state, 48271) >>> 0) % 2147483647;
        return state % n;
      };
      const { a, b, settle } = sessionWith(
        p("x0."),
        p("x1."),
        table(["a0.", "b0.", "c0."], ["a1.", "b1.", "c1."], ["a2.", "", "c2."]),
        p("y0."),
      );
      const any = () => words[int(words.length)] as string;
      const commands = [
        ...[mergeCells, deleteRows, deleteColumns, deleteTable, splitTable, tableToText()],
        ...[insertColumn(1), insertRow(1), insertCells("right"), deleteCells("left")],
        ...[setCellShading("FF0000"), splitCells({ rows: 2, columns: 2 }), insertText("Q")],
        sort({ keys: [{ field: 0, type: "text", descending: true }] }),
      ];
      const change = (editor: Editor) => {
        if (!int(4)) return deleteFrom(editor, any(), any());
        goTo(editor, any());
        return editor.run(commands[int(commands.length)] as Command);
      };
      const start = shapeOf(a);
      if (!change(b)) continue;
      const kept = shapeOf(b);
      for (let i = 1 + int(4); i > 0; i--) {
        change(a);
        if (!int(3)) a.run(undo);
        if (!int(4)) a.run(redo);
      }
      while (a.run(undo));
      expect(shapeOf(a), `seed ${seed}`).toBe(start);
      settle();
      expect(shapeOf(a), `seed ${seed}`).toBe(kept);
      expect(shapeOf(b), `seed ${seed}`).toBe(kept);
    }
  }, 60_000);

  it("many changes of a table someone deletes are received without comparing every two", () => {
    const { a, b, settle } = sessionWith(
      p("x"),
      table(...Array.from({ length: 100 }, (_, i) => [`a${i}`, `b${i}`])),
      p("y"),
    );
    cells(b, 1, [0, 0]);
    expect(b.run(deleteTable)).toBe(true);
    for (let i = 0; i < 100; i++) {
      cells(a, 1, [i, 1]);
      expect(a.run(setCellShading("FF0000"))).toBe(true);
    }
    const compared = vi.spyOn(Node.prototype, "eq");
    settle();
    const { length } = compared.mock.calls;
    compared.mockRestore();
    expect(shapeOf(a)).toBe("x ; y");
    expect(length).toBeLessThan(20_000);
  });

  it("a letter typed and undone while another's change arrives: the rest of the document is not read", () => {
    const paragraphs = Array.from({ length: 400 }, (_, i) => p(`Paragraph ${i}`));
    const cells = Array.from({ length: 100 }, (_, i) => [`a${i}`, `b${i}`]);
    for (const place of ["Paragraph 200", "b50"]) {
      const { a, b, settle } = sessionWith(...paragraphs, table(...cells), p("end"));
      goTo(b, "end");
      b.run(insertText("Z"));
      goTo(a, place);
      a.run(insertText("q"));
      a.run(undo);
      const written = vi.spyOn(JSON, "stringify");
      settle();
      const { length } = written.mock.calls;
      written.mockRestore();
      expect(shapeOf(a)).toContain("Zend");
      expect(shapeOf(b)).toBe(shapeOf(a));
      expect(length, place).toBeLessThan(60);
    }
  });

  it("a change too large for one message is made in parts, or refused with the reason", () => {
    const mixed = (n: number): NodeJSON => ({
      type: "paragraph",
      content: Array.from({ length: n }, (_, i) => ({
        type: "text",
        text: "word ",
        ...(i % 2 ? { marks: [{ type: "bold" }] } : {}),
      })),
    });
    const long = Array.from({ length: 48 }, () => mixed(1000));
    const { a, b, settle } = sessionWith(p("first"), ...long, p("last"));
    const { size } = a.state.doc.content;
    expect(a.run(moveBlocks(0, 7, size - 6))).toBe(true);
    settle();
    expect(b.state.doc.child(48).textContent).toBe("first");
    a.dispatch(
      a.state.tr.setSelection(TextSelection.create(a.state.doc, 1, a.state.doc.content.size - 1)),
    );
    expect(sortTarget(a.state)).toEqual({ refused: "size" });
    expect(textToTablePlan(a.state)).toEqual({ refused: "size" });
    expect(a.run(sort({ keys: [{ field: 0, type: "text" }] }))).toBe(false);
    // Alone there is nobody to carry it to.
    const alone = createEditor({ document: a.getDocument() });
    alone.dispatch(alone.state.tr.setSelection(TextSelection.create(alone.state.doc, 1, size - 1)));
    expect(sortTarget(alone.state)).toMatchObject({ of: "paragraphs" });
  }, 30_000);

  it("a step made to take long to compare does not", () => {
    const blank = (left: number): NodeJSON => ({ type: "paragraph", attrs: { indent: { left } } });
    const content = Array.from({ length: 8000 }, (_, i) => blank(i + 1));
    const { a, b, settle } = sessionWith(...content);
    const back = createEditor({
      document: createDocument({ type: "doc", content: [...content].reverse() }),
    });
    const { size } = a.state.doc.content;
    a.dispatch(a.state.tr.replace(0, size, back.state.doc.slice(0, size)));
    const start = performance.now();
    settle();
    expect(performance.now() - start).toBeLessThan(10_000);
    expect(b.state.doc.child(0).attrs.indent).toEqual({ left: 8000 });
  });
});
