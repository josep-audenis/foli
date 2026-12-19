import { describe, expect, it } from "vitest";
import type { NodeJSON } from "../model/index.js";
import type { FoliDocument } from "../v3/document.js";
import { parseContent } from "../v3/document.js";
import { insertColumnBreak, insertPageBreak, insertText } from "./commands.js";
import { createEditor } from "./editor.js";
import {
  acceptAllChanges,
  acceptChange,
  nextChange,
  rejectAllChanges,
  trackedChanges,
} from "./review.js";
import { TextSelection } from "./selection.js";
import {
  autoFitTable,
  cellsHaveBorder,
  columnAt,
  DEFAULT_PEN,
  deleteColumns,
  deleteRows,
  deleteTable,
  distributeColumns,
  distributeRows,
  insertColumn,
  insertHorizontalRule,
  insertRow,
  insertTable,
  isHeaderRow,
  mergeCells,
  resizeTable,
  setCellBorder,
  setCellBorders,
  setCellShading,
  setColumnWidth,
  setRowHeight,
  setTableProperties,
  setTableStyle,
  setTableStyleOptions,
  setTextDirection,
  splitCell,
  tablePropertiesAt,
  tableStyleAt,
  tableStyleOptions,
  tableStyles,
  textDirectionAt,
  toggleHeaderRow,
} from "./tablecommands.js";
import { CellSelection } from "./tables.js";

/** Table commands (10.7, ADR-0006). */
const text = (value: string): NodeJSON => ({ type: "text", text: value });
const p = (value = ""): NodeJSON => ({
  type: "paragraph",
  ...(value ? { content: [text(value)] } : {}),
});
const cell = (...values: string[]): NodeJSON => ({
  type: "tableCell",
  content: (values.length ? values : [""]).map((v) => p(v)),
});
const row = (...cells: NodeJSON[]): NodeJSON => ({ type: "tableRow", content: cells });
const table = (...rows: NodeJSON[]): NodeJSON => ({ type: "table", content: rows });

const TABLE = table(
  row(cell("a1"), cell("b1")),
  row(cell("a2"), cell("b2")),
  row(cell("a3"), cell("b3")),
);

function documentOf(...blocks: NodeJSON[]): FoliDocument {
  return {
    schemaVersion: 5,
    section: {},
    defaults: {},
    styles: [{ id: "Normal", type: "paragraph", name: "Normal", isDefault: true }],
    numbering: { abstracts: [], instances: [] },
    comments: [],
    content: { type: "doc", content: blocks },
  };
}
const editorOf = (blocks: NodeJSON[], tracking = false) =>
  createEditor({
    document: documentOf(...blocks),
    ...(tracking ? { author: "Me", trackChanges: true } : {}),
  });
type Editor = ReturnType<typeof editorOf>;

/** The position at offset `at` in the paragraph whose text is `value`. */
function inside(editor: Editor, value: string, at = 0): number {
  let found = -1;
  editor.state.doc.descendants((node, pos) => {
    if (found < 0 && node.isTextblock && node.textContent === value) found = pos + 1 + at;
  });
  if (found < 0) throw new Error(`no paragraph ${value}`);
  return found;
}
const select = (editor: Editor, from: number, to = from) =>
  editor.dispatch(editor.state.tr.setSelection(TextSelection.create(editor.state.doc, from, to)));
/** Every paragraph's text, depth first, tables' rows as [cells…]. */
function shape(editor: Editor): unknown[] {
  const out: unknown[] = [];
  editor.state.doc.forEach((block) => {
    if (block.type.name !== "table") out.push(block.textContent);
    else {
      const rows: string[][] = [];
      block.forEach((r) => {
        const cells: string[] = [];
        r.forEach((c) => {
          cells.push(c.textContent);
        });
        rows.push(cells);
      });
      out.push(rows);
    }
  });
  return out;
}
const valid = (editor: Editor) => parseContent(editor.state.doc.toJSON());
const cellPos = (editor: Editor, value: string) => inside(editor, value) - 2;
const selectCells = (editor: Editor, from: string, to: string) =>
  editor.dispatch(
    editor.state.tr.setSelection(
      CellSelection.create(editor.state.doc, cellPos(editor, from), cellPos(editor, to)),
    ),
  );
const restart = (value: string): NodeJSON => ({
  type: "tableCell",
  attrs: { vMerge: "restart" },
  content: [p(value)],
});
const covered = (): NodeJSON => ({
  type: "tableCell",
  attrs: { vMerge: "continue" },
  content: [p()],
});
/** The head cell's paragraph text and the table's row and column there. */
const caret = (editor: Editor) => editor.state.selection.$head.parent.textContent;

describe("insertTable", () => {
  it("splits the paragraph at the caret, with Word's Table Grid style and the caret inside", () => {
    const editor = editorOf([p("abcd")]);
    select(editor, 3);
    expect(editor.run(insertTable(2, 3))).toBe(true);
    expect(shape(editor)).toEqual([
      "ab",
      [
        ["", "", ""],
        ["", "", ""],
      ],
      "cd",
    ]);
    const table = editor.state.doc.child(1);
    expect((table.attrs.grid as number[]).length).toBe(3);
    const style = editor.getDocument().styles.find((s) => s.id === table.attrs.style);
    expect(style?.name).toBe("Table Grid");
    expect(editor.state.selection.$head.node(-1).type.name).toBe("tableCell");
    valid(editor);
  });

  it("adds Word's Normal Table under Table Grid when the document has none (42.17)", () => {
    const editor = editorOf([p("abcd")]);
    select(editor, 3);
    expect(editor.run(insertTable(2, 2))).toBe(true);
    const { styles } = editor.getDocument();
    const normal = styles.find((s) => s.name === "Normal Table");
    expect(normal).toMatchObject({ id: "TableNormal", type: "table", isDefault: true });
    expect(normal?.table?.cellMargins?.left).toEqual({ value: 108, type: "dxa" });
    expect(styles.find((s) => s.name === "Table Grid")?.basedOn).toBe("TableNormal");
    // The dialog shows what is drawn: Normal Table's 0.19 cm.
    expect(tablePropertiesAt(editor.state)?.tableMargins).toEqual({
      top: 0,
      left: 108,
      bottom: 0,
      right: 108,
    });
    // Not offered, as in Word's gallery; still set by name.
    expect(tableStyles(editor.state)).toEqual(["Table Grid"]);
    expect(editor.run(setTableStyle("Normal Table"))).toBe(true);
    expect(tableStyleAt(editor.state)).toBe("Normal Table");
    editor.commands.undo();
    // A second table adds neither again; one undo step took both styles in.
    editor.run(insertTable(1, 1));
    expect(editor.getDocument().styles.filter((s) => s.type === "table")).toHaveLength(2);
    editor.commands.undo();
    editor.commands.undo();
    expect(editor.getDocument().styles.filter((s) => s.type === "table")).toHaveLength(0);
    valid(editor);
  });

  it("bases Table Grid on the document's own Normal Table, adding none", () => {
    const document = documentOf(p("abcd"));
    document.styles.push({ id: "Plain", type: "table", name: "Normal Table", isDefault: true });
    const editor = createEditor({ document });
    select(editor, 3);
    editor.run(insertTable(1, 1));
    const tables = editor.getDocument().styles.filter((s) => s.type === "table");
    expect(tables.map((s) => [s.id, s.basedOn])).toEqual([
      ["Plain", undefined],
      ["TableGrid", "Plain"],
    ]);
  });

  it("puts a paragraph after a table inserted at the end of the last paragraph", () => {
    const editor = editorOf([p("end")]);
    select(editor, 4);
    editor.run(insertTable(1, 1));
    expect(shape(editor)).toEqual(["end", [[""]], ""]);
    valid(editor);
  });

  it("refuses sizes past Word's limits", () => {
    const editor = editorOf([p("x")]);
    expect(editor.run(insertTable(0, 2))).toBe(false);
    expect(editor.run(insertTable(2, 64))).toBe(false);
  });

  it("records the inserted rows while tracking; rejecting removes the table", () => {
    const editor = editorOf([p("ab")], true);
    select(editor, 2);
    editor.run(insertTable(2, 2));
    const table = editor.state.doc.child(1);
    expect(table.child(0).attrs.revision).toMatchObject({ insertion: { author: "Me" } });
    editor.commands.rejectAllChanges();
    expect(shape(editor)).toEqual(["ab"]);
    valid(editor);
  });

  it("gives the first half a new paragraph mark, the second the original one", () => {
    const marked = {
      type: "paragraph",
      attrs: { section: {}, attributes: { "w14:paraId": "1234ABCD" } },
      content: [text("abcd")],
    } as NodeJSON;
    const editor = editorOf([marked, p("z")]);
    select(editor, 3);
    editor.run(insertTable(1, 1));
    const first = editor.state.doc.child(0);
    const second = editor.state.doc.child(2);
    expect(first.attrs.section).toBe(null);
    expect(first.attrs.attributes).toBe(null);
    expect(second.attrs.section).toEqual({});
    expect(second.attrs.attributes).toEqual({ "w14:paraId": "1234ABCD" });
  });
});

describe("insertHorizontalRule", () => {
  const rule = { bottom: { style: "single", size: 6, space: 1, color: "auto" } };

  it("splits the paragraph at the caret with Word's rule between, the caret after it", () => {
    const editor = editorOf([p("abcd")]);
    select(editor, 3);
    expect(editor.run(insertHorizontalRule)).toBe(true);
    expect(shape(editor)).toEqual(["ab", "", "cd"]);
    expect(editor.state.doc.child(1).attrs.borders).toEqual(rule);
    expect(caret(editor)).toBe("cd");
    expect(editor.state.selection.$head.parentOffset).toBe(0);
    valid(editor);
  });

  it("adds a paragraph to type in after a rule at the end of the document", () => {
    const editor = editorOf([p("end")]);
    select(editor, 4);
    editor.run(insertHorizontalRule);
    expect(shape(editor)).toEqual(["end", "", ""]);
    expect(editor.state.selection.$head.index(0)).toBe(2);
    valid(editor);
  });

  it("goes before a paragraph whose start holds the caret, in a table cell too", () => {
    const editor = editorOf([p("x"), TABLE, p("y")]);
    select(editor, inside(editor, "a2"));
    editor.run(insertHorizontalRule);
    expect(shape(editor)[1]).toEqual([
      ["a1", "b1"],
      ["a2", "b2"],
      ["a3", "b3"],
    ]);
    const $head = editor.state.selection.$head;
    expect($head.parent.textContent).toBe("a2");
    expect($head.node(-1).child(0).attrs.borders).toEqual(rule);
    valid(editor);
  });

  it("is a tracked insertion while tracking; rejecting removes it", () => {
    const editor = editorOf([p("ab")], true);
    select(editor, 2);
    editor.run(insertHorizontalRule);
    expect(shape(editor)).toEqual(["a", "", "b"]);
    expect(editor.state.doc.child(1).attrs.revision).toMatchObject({ insertion: { author: "Me" } });
    editor.commands.rejectAllChanges();
    expect(shape(editor)).toEqual(["ab"]);
    valid(editor);
  });

  it("stays in the paragraph's content controls", () => {
    const inControl = { ...p("abcd"), attrs: { controls: ["c1"] } } as NodeJSON;
    for (const at of [1, 3]) {
      const editor = editorOf([inControl]);
      select(editor, at);
      editor.run(insertHorizontalRule);
      const all: unknown[] = [];
      editor.state.doc.forEach((b) => {
        all.push(b.attrs.controls);
      });
      // At the start: the rule, then the paragraph; else the two halves around it.
      expect(all).toEqual(Array(at === 1 ? 2 : 3).fill(["c1"]));
    }
  });

  it("at a heading's end, goes on in the style that follows it, as Enter does", () => {
    const heading = { ...p("Title"), attrs: { style: "Heading1" } } as NodeJSON;
    const editor = createEditor({
      document: {
        ...documentOf(heading),
        styles: [
          { id: "Normal", type: "paragraph", name: "Normal", isDefault: true },
          {
            id: "Heading1",
            type: "paragraph",
            name: "heading 1",
            basedOn: "Normal",
            next: "Normal",
          },
        ],
      } as FoliDocument,
    });
    select(editor, 6);
    editor.run(insertHorizontalRule);
    expect(editor.state.doc.child(0).attrs.style).toBe("Heading1");
    expect(editor.state.doc.child(1).attrs.style).toBe(null);
    expect(editor.state.doc.child(2).attrs.style).not.toBe("Heading1");
    expect(editor.state.selection.$head.index(0)).toBe(2);
  });

  it("is one undo step", () => {
    const editor = editorOf([p("abcd")]);
    select(editor, 3);
    editor.run(insertHorizontalRule);
    editor.commands.undo();
    expect(shape(editor)).toEqual(["abcd"]);
  });
});

describe("columnAt", () => {
  it("gives the caret's (or a cell selection's last) grid column, its table and width", () => {
    const sized = {
      ...TABLE,
      attrs: { grid: [1000, 2000] },
    } as NodeJSON;
    const editor = editorOf([p("x"), sized, p("y")]);
    select(editor, inside(editor, "b2"));
    const tablePos = editor.state.doc.child(0).nodeSize;
    // The last column: up to Word's largest measure.
    expect(columnAt(editor.state)).toEqual({
      pos: tablePos,
      column: 1,
      width: 2000,
      min: 144,
      max: 31_680,
    });
    selectCells(editor, "a1", "a3");
    // Another: the next keeps 0.1 inch.
    expect(columnAt(editor.state)).toEqual({
      pos: tablePos,
      column: 0,
      width: 1000,
      min: 144,
      max: 2856,
    });
    select(editor, 1);
    expect(columnAt(editor.state)).toBe(null);
  });
});

describe("rows", () => {
  it("insert above and below the selection, like its row, empty", () => {
    const editor = editorOf([p("x"), TABLE, p("y")]);
    select(editor, inside(editor, "a2"));
    editor.run(insertRow(1));
    select(editor, inside(editor, "a1"));
    editor.run(insertRow(-1));
    expect(shape(editor)[1]).toEqual([
      ["", ""],
      ["a1", "b1"],
      ["a2", "b2"],
      ["", ""],
      ["a3", "b3"],
    ]);
    valid(editor);
  });

  it("apply from a cell a merge covers, as from the merge", () => {
    const merged = table(row(restart("m"), cell("b1")), row(covered(), cell("b2")));
    const editor = editorOf([p("x"), merged, p("y")]);
    // The covered cell's empty paragraph.
    const coveredPos = inside(editor, "b1") + 8;
    expect(editor.state.doc.resolve(coveredPos).node(-1).attrs.vMerge).toBe("continue");
    select(editor, coveredPos);
    expect(editor.run(insertRow(1))).toBe(true);
    expect(editor.state.doc.child(1).childCount).toBe(3);
  });

  it("keep the caret in the table after deleting its last row", () => {
    const editor = editorOf([p("x"), TABLE, p("y")]);
    select(editor, inside(editor, "a3"));
    editor.run(deleteRows);
    expect(caret(editor)).toBe("a2");
  });

  it("continue a vertical merge the new row is inside", () => {
    const merged = table(row(restart("m"), cell("b1")), row(covered(), cell("b2")));
    const editor = editorOf([p("x"), merged, p("y")]);
    select(editor, inside(editor, "b1"));
    editor.run(insertRow(1));
    const rows = editor.state.doc.child(1);
    expect(rows.child(1).child(0).attrs.vMerge).toBe("continue");
    expect(rows.child(2).child(0).attrs.vMerge).toBe("continue");
    valid(editor);
  });

  it("delete the selected rows; a merge starting in one goes on from the next, with its text", () => {
    const merged = table(
      row(cell("a1"), cell("b1")),
      row(restart("m"), cell("b2")),
      row(covered(), cell("b3")),
    );
    const editor = editorOf([p("x"), merged, p("y")]);
    select(editor, inside(editor, "b2"));
    expect(editor.run(deleteRows)).toBe(true);
    expect(shape(editor)[1]).toEqual([
      ["a1", "b1"],
      ["m", "b3"],
    ]);
    expect(editor.state.doc.child(1).child(1).child(0).attrs.vMerge).toBe("restart");
    valid(editor);
  });

  it("deleting every row deletes the table", () => {
    const editor = editorOf([p("x"), TABLE, p("y")]);
    selectCells(editor, "a1", "a3");
    editor.run(deleteRows);
    expect(shape(editor)).toEqual(["x", "y"]);
    valid(editor);
  });

  it("are tracked deletions while tracking", () => {
    const editor = editorOf([p("x"), TABLE, p("y")], true);
    selectCells(editor, "a2", "b2");
    editor.run(deleteRows);
    const rows = editor.state.doc.child(1);
    expect(rows.childCount).toBe(3);
    expect(rows.child(1).attrs.revision).toMatchObject({ deletion: { author: "Me" } });
    editor.commands.acceptAllChanges();
    expect(shape(editor)[1]).toEqual([
      ["a1", "b1"],
      ["a3", "b3"],
    ]);
  });
});

describe("columns", () => {
  const wide = () => ({ ...TABLE, attrs: { grid: [1000, 2000] } }) as NodeJSON;

  it("insert left and right of the selection, as wide as its column", () => {
    const editor = editorOf([p("x"), wide(), p("y")]);
    select(editor, inside(editor, "a1"));
    expect(editor.run(insertColumn(1))).toBe(true);
    expect(shape(editor)[1]).toEqual([
      ["a1", "", "b1"],
      ["a2", "", "b2"],
      ["a3", "", "b3"],
    ]);
    expect(editor.state.doc.child(1).attrs.grid).toEqual([1000, 1000, 2000]);
    select(editor, inside(editor, "a1"));
    editor.run(insertColumn(-1));
    expect(shape(editor)[1]).toEqual([
      ["", "a1", "", "b1"],
      ["", "a2", "", "b2"],
      ["", "a3", "", "b3"],
    ]);
    valid(editor);
  });

  it("widen a cell spanning the new column's place", () => {
    const spanning = table(
      row({ type: "tableCell", attrs: { gridSpan: 2 }, content: [p("wide")] }),
      row(cell("a2"), cell("b2")),
    );
    const editor = editorOf([p("x"), { ...spanning, attrs: { grid: [1000, 1000] } }, p("y")]);
    select(editor, inside(editor, "a2"));
    editor.run(insertColumn(1));
    const rows = editor.state.doc.child(1);
    expect(rows.child(0).child(0).attrs.gridSpan).toBe(3);
    expect(shape(editor)[1]).toEqual([["wide"], ["a2", "", "b2"]]);
    valid(editor);
  });

  it("delete the selected columns; a spanning cell narrows; all of them delete the table", () => {
    const spanning = table(
      row({ type: "tableCell", attrs: { gridSpan: 2 }, content: [p("wide")] }),
      row(cell("a2"), cell("b2")),
    );
    const editor = editorOf([p("x"), { ...spanning, attrs: { grid: [1000, 2000] } }, p("y")]);
    select(editor, inside(editor, "a2"));
    expect(editor.run(deleteColumns)).toBe(true);
    expect(shape(editor)[1]).toEqual([["wide"], ["b2"]]);
    const rows = editor.state.doc.child(1);
    expect(rows.attrs.grid).toEqual([2000]);
    expect(rows.child(0).child(0).attrs.gridSpan).toBe(null);
    valid(editor);
    select(editor, inside(editor, "b2"));
    editor.run(deleteColumns);
    expect(shape(editor)).toEqual(["x", "y"]);
  });

  it("stop at Word's 63 columns; a table without a grid keeps none", () => {
    const many = table(row(...Array.from({ length: 63 }, (_v, i) => cell(`c${i}`))));
    const editor = editorOf([p("x"), many, p("y")]);
    select(editor, inside(editor, "c0"));
    expect(editor.run(insertColumn(1))).toBe(false);
    const gridless = editorOf([p("x"), TABLE, p("y")]);
    select(gridless, inside(gridless, "a1"));
    gridless.run(insertColumn(1));
    expect(gridless.state.doc.child(1).attrs.grid).toEqual([]);
    valid(gridless);
  });

  it("do not apply while tracking", () => {
    const editor = editorOf([p("x"), TABLE, p("y")], true);
    select(editor, inside(editor, "a1"));
    expect(editor.run(insertColumn(1))).toBe(false);
    expect(editor.run(deleteColumns)).toBe(false);
  });
});

describe("deleteTable", () => {
  it("deletes the table around the caret, the caret after it", () => {
    const editor = editorOf([p("x"), TABLE, p("y")]);
    select(editor, inside(editor, "b2", 1));
    expect(editor.run(deleteTable)).toBe(true);
    expect(shape(editor)).toEqual(["x", "y"]);
    expect(caret(editor)).toBe("y");
    expect(editor.run(deleteTable)).toBe(false);
  });
});

describe("merging and splitting cells", () => {
  it("merge a rectangle into its first cell, spanning and merging down, with all its text", () => {
    const editor = editorOf([
      p("x"),
      { ...TABLE, attrs: { grid: [1000, 2000] } } as NodeJSON,
      p("y"),
    ]);
    selectCells(editor, "a1", "b2");
    expect(editor.run(mergeCells)).toBe(true);
    const rows = editor.state.doc.child(1);
    const first = rows.child(0).child(0);
    expect(first.attrs.gridSpan).toBe(2);
    expect(first.attrs.vMerge).toBe("restart");
    expect(rows.child(1).child(0).attrs.vMerge).toBe("continue");
    expect(rows.child(0).childCount).toBe(1);
    const texts: string[] = [];
    first.forEach((block) => {
      texts.push(block.textContent);
    });
    expect(texts).toEqual(["a1", "b1", "a2", "b2"]);
    expect(caret(editor)).toBe("a1");
    valid(editor);
  });

  it("split a merged cell back into its grid's cells, its text in the first", () => {
    const editor = editorOf([
      p("x"),
      { ...TABLE, attrs: { grid: [1000, 2000] } } as NodeJSON,
      p("y"),
    ]);
    selectCells(editor, "a1", "b2");
    editor.run(mergeCells);
    expect(editor.run(splitCell)).toBe(true);
    const rows = editor.state.doc.child(1);
    expect(rows.child(0).childCount).toBe(2);
    expect(rows.child(1).childCount).toBe(2);
    expect(rows.child(1).child(0).attrs.vMerge).toBe(null);
    expect(rows.child(0).child(0).childCount).toBe(4);
    expect(shape(editor)[1]).toEqual([
      ["a1b1a2b2", ""],
      ["", ""],
      ["a3", "b3"],
    ]);
    valid(editor);
    expect(editor.run(splitCell)).toBe(false);
  });

  it("do not merge a single cell, a ragged rectangle, or while tracking", () => {
    const editor = editorOf([p("x"), TABLE, p("y")]);
    selectCells(editor, "a1", "a1");
    expect(editor.run(mergeCells)).toBe(false);
    const ragged = editorOf([
      p("x"),
      table(row(cell("p"), cell("q")), {
        type: "tableRow",
        attrs: { gridAfter: 1 },
        content: [cell("r")],
      }),
      p("y"),
    ]);
    selectCells(ragged, "q", "r");
    // The rectangle reaches q's column, where the second row has no cell.
    expect(ragged.run(mergeCells)).toBe(false);
    const tracked = editorOf([p("x"), TABLE, p("y")], true);
    selectCells(tracked, "a1", "b1");
    expect(tracked.run(mergeCells)).toBe(false);
  });
});

describe("table properties", () => {
  it("make header rows from the top, and take them off", () => {
    const editor = editorOf([p("x"), TABLE, p("y")]);
    select(editor, inside(editor, "a2"));
    editor.run(toggleHeaderRow);
    const headers = () => {
      const out: boolean[] = [];
      editor.state.doc.child(1).forEach((r) => {
        out.push(r.attrs.header === true);
      });
      return out;
    };
    expect(headers()).toEqual([true, true, false]);
    expect(isHeaderRow(editor.state)).toBe(true);
    select(editor, inside(editor, "a2"));
    editor.run(toggleHeaderRow);
    expect(headers()).toEqual([true, false, false]);
    valid(editor);
  });

  it("set a table style by name, adding Word's Table Grid, or none", () => {
    const editor = editorOf([p("x"), TABLE, p("y")]);
    expect(tableStyles(editor.state)).toContain("Table Grid");
    select(editor, inside(editor, "a1"));
    expect(editor.run(setTableStyle("Table Grid"))).toBe(true);
    expect(tableStyleAt(editor.state)).toBe("Table Grid");
    expect(editor.run(setTableStyle("No Such Style"))).toBe(false);
    editor.run(setTableStyle(null));
    expect(tableStyleAt(editor.state)).toBe(null);
  });

  it("shade the selected cells and take it off", () => {
    const editor = editorOf([p("x"), TABLE, p("y")]);
    selectCells(editor, "a1", "a2");
    expect(editor.run(setCellShading("ffcc00"))).toBe(true);
    const fills = () => {
      const out: (string | null)[] = [];
      editor.state.doc.child(1).forEach((r) => {
        out.push((r.child(0).attrs.shading as { fill?: string } | null)?.fill ?? null);
      });
      return out;
    };
    expect(fills()).toEqual(["FFCC00", "FFCC00", null]);
    expect(editor.run(setCellShading("red"))).toBe(false);
    editor.run(setCellShading(null));
    expect(fills()).toEqual([null, null, null]);
    valid(editor);
  });

  it("move a column border: the next column gives the difference, cell widths follow", () => {
    const sized: NodeJSON = {
      type: "table",
      attrs: { grid: [2000, 2000] },
      content: [
        row(
          { type: "tableCell", attrs: { width: { value: 2000, type: "dxa" } }, content: [p("a")] },
          { type: "tableCell", attrs: { width: { value: 2000, type: "dxa" } }, content: [p("b")] },
        ),
      ],
    };
    const editor = editorOf([p("x"), sized, p("y")]);
    select(editor, inside(editor, "b", 1));
    const tablePos = editor.state.doc.child(0).nodeSize;
    expect(editor.run(setColumnWidth(tablePos, 0, 2500))).toBe(true);
    const rows = editor.state.doc.child(1);
    expect(rows.attrs.grid).toEqual([2500, 1500]);
    expect(rows.child(0).child(1).attrs.width).toEqual({ value: 1500, type: "dxa" });
    // The selection stays.
    expect(editor.state.selection.head).toBe(inside(editor, "b", 1));
    // Not narrower than 0.1 inch on either side.
    editor.run(setColumnWidth(tablePos, 0, 99999));
    expect(editor.state.doc.child(1).attrs.grid).toEqual([3856, 144]);
    // The last column's border widens the table.
    editor.run(setColumnWidth(tablePos, 1, 3000));
    expect(editor.state.doc.child(1).attrs.grid).toEqual([3856, 3000]);
    // Drawn at other widths than its grid's (fitted to its page, 47.2): those are moved.
    editor.run(setColumnWidth(tablePos, 0, 1200, [1000.4, 900]));
    expect(editor.state.doc.child(1).attrs.grid).toEqual([1200, 700]);
    valid(editor);
  });
});

describe("table properties while tracking (23.2)", () => {
  const kinds = (editor: Editor) =>
    trackedChanges(editor.state.doc).map(
      (c) => `${c.kind}:${editor.state.doc.nodeAt(c.from)?.type.name}`,
    );

  it("record a table style as the table's formatting change; rejecting restores it", () => {
    const editor = editorOf([p("x"), TABLE, p("y")], true);
    select(editor, inside(editor, "a1"));
    expect(editor.run(setTableStyle("Table Grid"))).toBe(true);
    expect(tableStyleAt(editor.state)).toBe("Table Grid");
    const change = editor.state.doc.child(1).attrs.formatChange as {
      author: string;
      previous: object;
    };
    expect(change).toMatchObject({ author: "Me", previous: {} });
    expect(kinds(editor)).toEqual(["tableFormatting:table"]);
    expect(editor.run(rejectAllChanges())).toBe(true);
    expect(tableStyleAt(editor.state)).toBe(null);
    expect(editor.state.doc.child(1).attrs.formatChange).toBe(null);
    valid(editor);
  });

  it("record shading per cell and keep the first record; accepting keeps the new look", () => {
    const editor = editorOf([p("x"), TABLE, p("y")], true);
    selectCells(editor, "a1", "a2");
    expect(editor.run(setCellShading("ffcc00"))).toBe(true);
    selectCells(editor, "a1", "a1");
    expect(editor.run(setCellShading("00ff00"))).toBe(true);
    expect(kinds(editor)).toEqual(["tableFormatting:tableCell", "tableFormatting:tableCell"]);
    const a1 = editor.state.doc.child(1).child(0).child(0);
    expect(a1.attrs.shading).toMatchObject({ fill: "00FF00" });
    expect(a1.attrs.formatChange).toMatchObject({ previous: {} });
    // Taking it off again is what it was: the record goes.
    selectCells(editor, "a2", "a2");
    editor.run(setCellShading(null));
    expect(kinds(editor)).toEqual(["tableFormatting:tableCell"]);
    expect(editor.run(acceptAllChanges())).toBe(true);
    expect(trackedChanges(editor.state.doc)).toEqual([]);
    expect(editor.state.doc.child(1).child(0).child(0).attrs.shading).toMatchObject({
      fill: "00FF00",
    });
    valid(editor);
  });

  it("record header rows per row, and do not record in one's own inserted rows", () => {
    const editor = editorOf([p("x"), TABLE, p("y")], true);
    select(editor, inside(editor, "a2"));
    editor.run(toggleHeaderRow);
    expect(kinds(editor)).toEqual(["tableFormatting:tableRow", "tableFormatting:tableRow"]);
    editor.run(rejectAllChanges());
    expect(isHeaderRow(editor.state)).toBe(false);

    select(editor, inside(editor, "a3"));
    editor.run(insertRow(1));
    const inserted = editor.state.doc.child(1).lastChild;
    let at = -1;
    editor.state.doc.descendants((node, pos) => {
      if (node === inserted) at = pos + 3;
    });
    select(editor, at);
    expect(editor.run(setCellShading("ffcc00"))).toBe(true);
    // The row and its paragraphs are the insertion; the shading is part of it.
    expect(kinds(editor).filter((k) => k.startsWith("tableFormatting"))).toEqual([]);
    valid(editor);
  });

  it("resolve one table change at a time: the next change's, or the innermost at a caret", () => {
    const editor = editorOf([p("x"), TABLE, p("y")], true);
    select(editor, inside(editor, "a1"));
    editor.run(setTableStyle("Table Grid"));
    selectCells(editor, "b2", "b2");
    editor.run(setCellShading("ffcc00"));
    select(editor, inside(editor, "b2", 1));
    editor.run(insertText("Z"));
    const all = () => trackedChanges(editor.state.doc).map((c) => c.kind);
    expect(all()).toEqual(["tableFormatting", "tableFormatting", "insertion"]);
    // Next change from the start selects the table's: accepting it leaves the others.
    select(editor, 1);
    editor.run(nextChange);
    editor.run(acceptChange);
    expect(all()).toEqual(["tableFormatting", "insertion"]);
    // At a caret in b2 with its text accepted, the cell's shading, not anything around it.
    editor.run(acceptAllChanges());
    select(editor, inside(editor, "a1"));
    expect(editor.run(setTableStyle(null))).toBe(true);
    selectCells(editor, "bZ2", "bZ2");
    editor.run(setCellShading("00ff00"));
    select(editor, inside(editor, "bZ2", 0));
    editor.run(acceptChange);
    expect(all()).toEqual(["tableFormatting"]);
    expect(trackedChanges(editor.state.doc)[0]?.from).toBe(editor.state.doc.child(0).nodeSize);
  });

  it("leave columns, merging and widths refused", () => {
    const editor = editorOf([p("x"), TABLE, p("y")], true);
    selectCells(editor, "a1", "b1");
    expect(editor.run(mergeCells)).toBe(false);
    expect(editor.run(setColumnWidth(editor.state.doc.child(0).nodeSize, 0, 2000))).toBe(false);
  });
});

describe("cell commands: review findings", () => {
  const nested = table(row(cell("in")));
  it("merge and split cells starting with a nested table", () => {
    const editor = editorOf([
      p("x"),
      table(
        row(cell("a1"), cell("b1")),
        row({ type: "tableCell", content: [nested, p("after")] }, cell("b2")),
      ),
      p("y"),
    ]);
    const $after = editor.state.doc.resolve(inside(editor, "after"));
    editor.dispatch(
      editor.state.tr.setSelection(
        CellSelection.create(
          editor.state.doc,
          cellPos(editor, "a1"),
          $after.before($after.depth - 1),
        ),
      ),
    );
    expect(editor.run(mergeCells)).toBe(true);
    valid(editor);
    const wide = editorOf([
      p("x"),
      table(
        row({ type: "tableCell", attrs: { gridSpan: 2 }, content: [nested, p("after")] }),
        row(cell("a2"), cell("b2")),
      ),
      p("y"),
    ]);
    select(wide, inside(wide, "after"));
    expect(wide.run(splitCell)).toBe(true);
    valid(wide);
  });

  it("give split cells empty paragraphs without the paragraph's identity or revision", () => {
    const marked = {
      type: "paragraph",
      attrs: {
        attributes: { "w14:paraId": "1234ABCD" },
        revision: { insertion: { id: 7, author: "A", date: null } },
      },
      content: [text("w")],
    } as NodeJSON;
    const editor = editorOf([
      p("x"),
      table(
        row({ type: "tableCell", attrs: { gridSpan: 2 }, content: [marked] }),
        row(cell("a2"), cell("b2")),
      ),
      p("y"),
    ]);
    select(editor, inside(editor, "w"));
    editor.run(splitCell);
    const fresh = editor.state.doc.child(1).child(0).child(1).firstChild;
    expect(fresh?.attrs.attributes).toBe(null);
    expect(fresh?.attrs.revision).toBe(null);
  });

  it("keep the text a covered cell holds when merging", () => {
    const editor = editorOf([
      p("x"),
      table(
        row(restart("a1"), cell("b1")),
        row(
          { type: "tableCell", attrs: { vMerge: "continue" }, content: [p("hidden")] },
          cell("b2"),
        ),
      ),
      p("y"),
    ]);
    selectCells(editor, "a1", "b2");
    editor.run(mergeCells);
    const texts: string[] = [];
    editor.state.doc
      .child(1)
      .child(0)
      .child(0)
      .forEach((block) => {
        texts.push(block.textContent);
      });
    expect(texts).toEqual(["a1", "b1", "hidden", "b2"]);
  });

  it("refuse column widths a grid cannot take; never narrow a column asked to widen", () => {
    const tiny = editorOf([p("x"), { ...TABLE, attrs: { grid: [0, 0] } } as NodeJSON, p("y")]);
    const at = tiny.state.doc.child(0).nodeSize;
    expect(tiny.run(setColumnWidth(at, 0, 500))).toBe(false);
    const small = editorOf([p("x"), { ...TABLE, attrs: { grid: [100, 50] } } as NodeJSON, p("y")]);
    expect(small.run(setColumnWidth(at, 0, 500))).toBe(false);
    const last = editorOf([
      p("x"),
      { ...TABLE, attrs: { grid: [1000, 1000] } } as NodeJSON,
      p("y"),
    ]);
    expect(last.run(setColumnWidth(at, 1, 50_000))).toBe(true);
    expect(last.state.doc.child(1).attrs.grid).toEqual([1000, 31_680]);
  });

  it("shade every cell of a vertical merge", () => {
    const editor = editorOf([
      p("x"),
      table(row(restart("m"), cell("b1")), row(covered(), cell("b2"))),
      p("y"),
    ]);
    select(editor, inside(editor, "m"));
    editor.run(setCellShading("ff0000"));
    const rows = editor.state.doc.child(1);
    expect((rows.child(0).child(0).attrs.shading as { fill: string }).fill).toBe("FF0000");
    expect((rows.child(1).child(0).attrs.shading as { fill: string }).fill).toBe("FF0000");
    expect(rows.child(0).child(1).attrs.shading).toBe(null);
  });

  it("refuse a built-in style of another type as a table style", () => {
    const editor = editorOf([p("x"), TABLE, p("y")]);
    select(editor, inside(editor, "a1"));
    expect(editor.run(setTableStyle("heading 1"))).toBe(false);
    expect(editor.getDocument().styles.some((s) => s.id === "Heading1")).toBe(false);
  });

  it("are each their own undo step", () => {
    const editor = editorOf([p("x"), TABLE, p("y")]);
    selectCells(editor, "a1", "b1");
    editor.run(mergeCells);
    editor.run(splitCell);
    editor.commands.undo();
    expect(editor.state.doc.child(1).child(0).childCount).toBe(1);
  });
});

describe("breaks in a cell (35.6's finding)", () => {
  it("puts no page or column break in a cell: Word's files hold none there", () => {
    const editor = editorOf([p("before"), TABLE, p("after")]);
    select(editor, inside(editor, "a1", 1));
    expect(editor.run(insertPageBreak)).toBe(false);
    expect(editor.run(insertColumnBreak)).toBe(false);
    // A selection from a cell out of the table: refused too.
    select(editor, inside(editor, "a1", 1), inside(editor, "after", 2));
    expect(editor.run(insertPageBreak)).toBe(false);
    // From the body into a cell: the break goes where the body's text was cut.
    select(editor, inside(editor, "before", 2), inside(editor, "a1", 1));
    expect(editor.run(insertPageBreak)).toBe(true);
    expect(() => valid(editor)).not.toThrow();
    // Outside the table it still breaks.
    select(editor, inside(editor, "after", 2));
    expect(editor.run(insertPageBreak)).toBe(true);
    expect(() => valid(editor)).not.toThrow();
  });
});

describe("Table Style Options and Word's styles (36.2)", () => {
  it("gives a new table Word's options and turns each on or off in one undo step", () => {
    const editor = editorOf([p("x")]);
    select(editor, 1);
    expect(editor.run(insertTable(2, 2))).toBe(true);
    expect(tableStyleOptions(editor.state)).toEqual({
      headerRow: true,
      totalRow: false,
      bandedRows: true,
      firstColumn: true,
      lastColumn: false,
      bandedColumns: false,
    });
    expect(editor.run(setTableStyleOptions({ totalRow: true, bandedRows: false }))).toBe(true);
    const table = editor.getDocument().content.content?.find((b) => b.type === "table");
    expect(table?.attrs?.look).toEqual({
      firstRow: true,
      lastRow: true,
      firstColumn: true,
      lastColumn: false,
      noHBand: true,
      noVBand: true,
    });
    editor.commands.undo();
    expect(tableStyleOptions(editor.state)?.totalRow).toBe(false);
    select(editor, inside(editor, "x"));
    expect(tableStyleOptions(editor.state)).toBe(null);
    expect(setTableStyleOptions({ totalRow: true })(editor.state)).toBe(false);
  });

  it("adds any of Word's gallery styles by its name, in one undo step", () => {
    const editor = editorOf([p("x")]);
    select(editor, 1);
    editor.run(insertTable(2, 2));
    expect(editor.run(setTableStyle("Grid Table 5 Dark Accent 3"))).toBe(true);
    expect(tableStyleAt(editor.state)).toBe("Grid Table 5 Dark Accent 3");
    const style = editor.getDocument().styles.find((s) => s.name === "Grid Table 5 Dark Accent 3");
    expect(style?.id).toBe("GridTable5Dark-Accent3");
    expect(style?.conditions?.some((c) => c.type === "firstRow")).toBe(true);
    expect(() => valid(editor)).not.toThrow();
    editor.commands.undo();
    expect(tableStyleAt(editor.state)).toBe("Table Grid");
    expect(editor.run(setTableStyle("Grid Table 99"))).toBe(false);
    // Names match without case, as Word's do: the style gets Word's own name.
    expect(editor.run(setTableStyle("list table 3 accent 2"))).toBe(true);
    expect(tableStyleAt(editor.state)).toBe("List Table 3 Accent 2");
  });

  it("is a tracked formatting change of the table while tracking", () => {
    const editor = editorOf([TABLE, p("after")], true);
    select(editor, inside(editor, "a1"));
    expect(editor.run(setTableStyleOptions({ headerRow: true }))).toBe(true);
    const table = editor.getDocument().content.content?.[0];
    expect(table?.attrs?.formatChange).toBeTruthy();
  });
});

describe("Table Properties (36.3)", () => {
  const tableOf = (editor: Editor) =>
    editor.getDocument().content.content?.find((b) => b.type === "table");

  it("reads the selection's table, rows and cells; blank where they differ", () => {
    const editor = editorOf([
      table(
        {
          type: "tableRow",
          attrs: { height: { value: 400, rule: "exact" } },
          content: [cell("a1"), cell("b1")],
        },
        row(cell("a2"), {
          type: "tableCell",
          attrs: { verticalAlign: "center" },
          content: [p("b2")],
        }),
      ),
      p("after"),
    ]);
    select(editor, inside(editor, "a1"));
    expect(tablePropertiesAt(editor.state)).toMatchObject({
      width: null,
      justification: "left",
      indent: 0,
      wrapping: "none",
      rowHeight: { value: 400, rule: "exact" },
      header: false,
      allowBreak: true,
      verticalAlign: "top",
      cellMargins: null,
      wrapText: true,
    });
    selectCells(editor, "a1", "b2");
    const both = tablePropertiesAt(editor.state);
    expect(both?.rowHeight).toBeUndefined();
    expect(both?.verticalAlign).toBeUndefined();
    select(editor, inside(editor, "after"));
    expect(tablePropertiesAt(editor.state)).toBe(null);
  });

  it("sets the table's, rows' and cells' properties in one undo step", () => {
    const editor = editorOf([TABLE, p("after")]);
    selectCells(editor, "a1", "a2");
    const before = editor.getDocument();
    expect(
      editor.run(
        setTableProperties({
          width: { value: 2500, type: "pct" },
          justification: "center",
          rowHeight: { value: 600, rule: "atLeast" },
          allowBreak: false,
          header: true,
          cellWidth: { value: 2000, type: "dxa" },
          verticalAlign: "bottom",
          cellMargins: { top: 0, bottom: 0, left: 144, right: 144 },
          wrapText: false,
        }),
      ),
    ).toBe(true);
    const t = tableOf(editor);
    expect(t?.attrs).toMatchObject({
      width: { value: 2500, type: "pct" },
      justification: "center",
    });
    const [r1, r2, r3] = t?.content ?? [];
    expect(r1?.attrs).toMatchObject({
      height: { value: 600, rule: "atLeast" },
      cantSplit: true,
      header: true,
    });
    expect(r2?.attrs).toMatchObject({ header: true, cantSplit: true });
    expect(r3?.attrs?.header ?? null).toBe(null);
    expect(r1?.content?.[0]?.attrs).toMatchObject({
      width: { value: 2000, type: "dxa" },
      verticalAlign: "bottom",
      noWrap: true,
      margins: { left: { value: 144, type: "dxa" } },
    });
    // Only the selected column's cells.
    expect(r1?.content?.[1]?.attrs?.verticalAlign ?? null).toBe(null);
    expect(() => valid(editor)).not.toThrow();
    editor.commands.undo();
    expect(editor.getDocument()).toEqual(before);
  });

  it("keeps a negative indent (Word's -108 hangs the cell text into the margin)", () => {
    const editor = editorOf([TABLE, p("after")]);
    select(editor, inside(editor, "a1"));
    expect(editor.run(setTableProperties({ indent: -108 }))).toBe(true);
    expect(tableOf(editor)?.attrs?.indent).toEqual({ value: -108, type: "dxa" });
    expect(tablePropertiesAt(editor.state)?.indent).toBe(-108);
    // No style, no margins of its own: drawn with none, so the dialog says none (42.17).
    expect(tablePropertiesAt(editor.state)?.tableMargins).toEqual({
      top: 0,
      left: 0,
      bottom: 0,
      right: 0,
    });
  });

  it("sets a column's width in every row, the table's twips width following; not while tracking", () => {
    const grid = {
      type: "table",
      attrs: { grid: [2000, 3000], width: { value: 5000, type: "dxa" } },
    };
    const editor = editorOf([
      { ...grid, content: [row(cell("a1"), cell("b1")), row(cell("a2"), cell("b2"))] },
      p("after"),
    ]);
    select(editor, inside(editor, "a1"));
    expect(editor.run(setTableProperties({ columnWidth: 2500 }))).toBe(true);
    const t = tableOf(editor);
    expect(t?.attrs?.grid).toEqual([2500, 3000]);
    expect(t?.attrs?.width).toEqual({ value: 5500, type: "dxa" });
    const tracked = editorOf(
      [{ ...grid, content: [row(cell("a1"), cell("b1"))] }, p("after")],
      true,
    );
    select(tracked, inside(tracked, "a1"));
    expect(tracked.run(setTableProperties({ columnWidth: 2500 }))).toBe(false);
    expect(tracked.run(setTableProperties({ justification: "right" }))).toBe(true);
    expect(tableOf(tracked)?.attrs?.formatChange).toBeTruthy();
  });
});

describe("AutoFit, Distribute, row heights and the table's size (36.4)", () => {
  const tableOf = (editor: Editor) =>
    editor.getDocument().content.content?.find((b) => b.type === "table");
  const sized = (grid: number[], rows = 2) => ({
    type: "table",
    attrs: { grid, width: { value: grid.reduce((a, b) => a + b, 0), type: "dxa" } },
    content: Array.from({ length: rows }, (_, r) =>
      row(
        ...grid.map((w, c) => ({
          type: "tableCell",
          attrs: { width: { value: w, type: "dxa" } },
          content: [p(`r${r}c${c}`)],
        })),
      ),
    ),
  });

  it("AutoFit Window: 100 % of the page, each cell its share; Contents: no widths; Fixed: twips", () => {
    const editor = editorOf([sized([1000, 3000]), p("after")]);
    select(editor, inside(editor, "r0c0"));
    expect(editor.run(autoFitTable("window"))).toBe(true);
    let t = tableOf(editor);
    expect(t?.attrs?.width).toEqual({ value: 5000, type: "pct" });
    expect(t?.content?.[0]?.content?.map((c) => c.attrs?.width)).toEqual([
      { value: 1250, type: "pct" },
      { value: 3750, type: "pct" },
    ]);
    expect(editor.run(autoFitTable("contents"))).toBe(true);
    t = tableOf(editor);
    expect(t?.attrs?.width).toEqual({ value: 0, type: "auto" });
    expect(t?.content?.[1]?.content?.[1]?.attrs?.width).toEqual({ value: 0, type: "auto" });
    expect(editor.run(autoFitTable("fixed"))).toBe(true);
    t = tableOf(editor);
    expect(t?.attrs?.layout).toBe("fixed");
    expect(t?.content?.[0]?.content?.[0]?.attrs?.width).toMatchObject({ type: "dxa" });
    expect(() => valid(editor)).not.toThrow();
    editor.commands.undo();
    expect(tableOf(editor)?.attrs?.width).toEqual({ value: 0, type: "auto" });
  });

  it("AutoFit Contents with the view's widths sets the grid to them; one undo step (42.11)", () => {
    const editor = editorOf([sized([1000, 3000]), p("after")]);
    select(editor, inside(editor, "r0c0"));
    expect(editor.run(autoFitTable("contents", [2500.4, 50]))).toBe(true);
    const t = tableOf(editor);
    // Each column 0.1 inch at least, as everywhere, taken from the widest (the table's width
    // stays); the cells keep no width, as Word writes.
    expect(t?.attrs?.grid).toEqual([2406, 144]);
    expect(t?.attrs?.width).toEqual({ value: 0, type: "auto" });
    expect(t?.content?.[0]?.content?.[0]?.attrs?.width).toEqual({ value: 0, type: "auto" });
    expect(() => valid(editor)).not.toThrow();
    editor.commands.undo();
    expect(tableOf(editor)?.attrs?.grid).toEqual([1000, 3000]);
    // Widths that do not fit the grid (or none: no view) leave it as it is.
    expect(editor.run(autoFitTable("contents", [2000]))).toBe(true);
    expect(tableOf(editor)?.attrs?.grid).toEqual([1000, 3000]);
  });

  it("Distribute Columns shares the selected columns' width; all of them for a caret", () => {
    const editor = editorOf([sized([1000, 3000, 2000]), p("after")]);
    select(editor, inside(editor, "r0c0"));
    expect(editor.run(distributeColumns)).toBe(true);
    expect(tableOf(editor)?.attrs?.grid).toEqual([2000, 2000, 2000]);
    editor.commands.undo();
    selectCells(editor, "r0c0", "r1c1");
    expect(editor.run(distributeColumns)).toBe(true);
    expect(tableOf(editor)?.attrs?.grid).toEqual([2000, 2000, 2000]);
    expect(tableOf(editor)?.content?.[1]?.content?.[0]?.attrs?.width).toEqual({
      value: 2000,
      type: "dxa",
    });
  });

  it("Distribute Columns after AutoFit Window sets the cells in twips, so Word shows it (review)", () => {
    const editor = editorOf([sized([1000, 3000]), p("after")]);
    select(editor, inside(editor, "r0c0"));
    editor.run(autoFitTable("window"));
    expect(editor.run(distributeColumns)).toBe(true);
    const t = tableOf(editor);
    const [a, b] = t?.content?.[0]?.content ?? [];
    expect(a?.attrs?.width).toMatchObject({ type: "dxa" });
    expect(a?.attrs?.width).toEqual(b?.attrs?.width);
  });

  it("the corner moved only down keeps the columns and their widths", () => {
    const editor = editorOf([sized([2000, 2000]), p("after")]);
    const before = tableOf(editor);
    expect(editor.run(resizeTable(0, 4000, { 0: 900 }))).toBe(true);
    const t = tableOf(editor);
    expect(t?.attrs?.grid).toEqual([2000, 2000]);
    expect(t?.content?.[0]?.content?.[0]?.attrs).toEqual(before?.content?.[0]?.content?.[0]?.attrs);
    expect(t?.content?.[0]?.attrs?.height).toEqual({ value: 900, rule: "atLeast" });
  });

  it("Distribute Rows gives the rows their average drawn height, at least", () => {
    const editor = editorOf([sized([2000, 2000], 3), p("after")]);
    select(editor, inside(editor, "r0c0"));
    expect(editor.run(distributeRows({}))).toBe(false);
    expect(editor.run(distributeRows({ 0: 300, 1: 600, 2: 900 }))).toBe(true);
    expect(tableOf(editor)?.content?.map((r) => r.attrs?.height)).toEqual([
      { value: 600, rule: "atLeast" },
      { value: 600, rule: "atLeast" },
      { value: 600, rule: "atLeast" },
    ]);
  });

  it("a row's border dragged sets its height (exact stays exact); the corner scales the table", () => {
    const editor = editorOf([sized([2000, 2000]), p("after")]);
    expect(editor.run(setRowHeight(0, 1, 720))).toBe(true);
    expect(tableOf(editor)?.content?.[1]?.attrs?.height).toEqual({ value: 720, rule: "atLeast" });
    expect(editor.run(resizeTable(0, 6000, { 0: 500 }))).toBe(true);
    const t = tableOf(editor);
    expect(t?.attrs?.grid).toEqual([3000, 3000]);
    expect(t?.attrs?.width).toEqual({ value: 6000, type: "dxa" });
    expect(t?.content?.[0]?.content?.[1]?.attrs?.width).toEqual({ value: 3000, type: "dxa" });
    expect(t?.content?.[0]?.attrs?.height).toEqual({ value: 500, rule: "atLeast" });
    expect(t?.content?.[1]?.attrs?.height).toEqual({ value: 720, rule: "atLeast" });
    editor.commands.undo();
    expect(tableOf(editor)?.attrs?.grid).toEqual([2000, 2000]);
    const tracked = editorOf([sized([2000, 2000]), p("after")], true);
    expect(tracked.run(resizeTable(0, 6000))).toBe(false);
    expect(tracked.run(setRowHeight(0, 0, 720))).toBe(true);
  });
});

describe("cell borders, text direction and Table Options (36.5)", () => {
  const tableOf = (editor: Editor) =>
    editor.getDocument().content.content?.find((b) => b.type === "table");
  const cellAttrs = (editor: Editor, r: number, c: number) =>
    tableOf(editor)?.content?.[r]?.content?.[c]?.attrs ?? {};
  const GRID3 = table(
    row(cell("a1"), cell("b1"), cell("c1")),
    row(cell("a2"), cell("b2"), cell("c2")),
    row(cell("a3"), cell("b3"), cell("c3")),
  );
  const pen = { style: "double", size: 6, space: 0, color: "FF0000" };

  it("Outside Borders on the selected cells: their outer edges, and the neighbours' facing ones", () => {
    const editor = editorOf([GRID3, p("after")]);
    selectCells(editor, "a1", "b2");
    expect(editor.run(setCellBorders("outside", pen))).toBe(true);
    expect(cellAttrs(editor, 0, 0).borders).toEqual({ top: pen, left: pen });
    expect(cellAttrs(editor, 1, 1).borders).toEqual({ bottom: pen, right: pen });
    // Beside the rectangle: the right neighbour's left edge, the one below's top.
    expect(cellAttrs(editor, 0, 2).borders).toEqual({ left: pen });
    expect(cellAttrs(editor, 2, 0).borders).toEqual({ top: pen });
    expect(cellsHaveBorder(editor.state, "outside")).toBe(true);
    expect(cellsHaveBorder(editor.state, "all")).toBe(false);
    expect(() => valid(editor)).not.toThrow();
    // Again: Word's toggle takes them off (nil over the table style's).
    expect(editor.run(setCellBorders("outside", pen))).toBe(true);
    expect(cellAttrs(editor, 0, 0).borders).toEqual({
      top: { style: "nil" },
      left: { style: "nil" },
    });
    editor.commands.undo();
    editor.commands.undo();
    expect(cellAttrs(editor, 0, 0).borders ?? null).toBe(null);
  });

  it("Inside Horizontal, the diagonals and No Border; the caret's cell for a caret", () => {
    const editor = editorOf([GRID3, p("after")]);
    selectCells(editor, "a1", "a3");
    expect(editor.run(setCellBorders("insideH"))).toBe(true);
    expect(cellAttrs(editor, 0, 0).borders).toEqual({ bottom: DEFAULT_PEN });
    expect(cellAttrs(editor, 1, 0).borders).toEqual({ top: DEFAULT_PEN, bottom: DEFAULT_PEN });
    expect(cellAttrs(editor, 2, 0).borders).toEqual({ top: DEFAULT_PEN });
    select(editor, inside(editor, "b2"));
    expect(editor.run(setCellBorders("diagonalDown"))).toBe(true);
    expect(cellAttrs(editor, 1, 1).borders).toEqual({ tl2br: DEFAULT_PEN });
    expect(editor.run(setCellBorders("none"))).toBe(true);
    const none = cellAttrs(editor, 1, 1).borders as Record<string, { style: string }>;
    for (const side of ["top", "left", "bottom", "right", "tl2br", "tr2bl"])
      expect(none[side]).toEqual({ style: "nil" });
    expect(cellsHaveBorder(editor.state, "none")).toBe(true);
  });

  it("a vertical merge gets its edges on each row's cell, as Word draws them (review)", () => {
    const merged = table(
      row({ type: "tableCell", attrs: { vMerge: "restart" }, content: [p("m")] }, cell("b1")),
      row({ type: "tableCell", attrs: { vMerge: "continue" }, content: [p()] }, cell("b2")),
      row(cell("a3"), cell("b3")),
    );
    const editor = editorOf([merged, p("after")]);
    select(editor, inside(editor, "m"));
    expect(editor.run(setCellBorders("all", pen))).toBe(true);
    expect(cellAttrs(editor, 0, 0).borders).toEqual({
      top: pen,
      left: pen,
      bottom: pen,
      right: pen,
    });
    expect(cellAttrs(editor, 1, 0).borders).toEqual({ left: pen, right: pen, bottom: pen });
    // The neighbours: both rows' right cells, the cell below.
    expect(cellAttrs(editor, 1, 1).borders).toEqual({ left: pen });
    expect(cellAttrs(editor, 2, 0).borders).toEqual({ top: pen });
    // Checked now, and again takes them off (review).
    expect(cellsHaveBorder(editor.state, "all")).toBe(true);
    expect(editor.run(setCellBorders("all", pen))).toBe(true);
    expect(cellAttrs(editor, 0, 0).borders).toMatchObject({ bottom: { style: "nil" } });
    // Without the toggle (43.5): drawn again, whatever is drawn.
    expect(editor.run(setCellBorders("all", pen, false))).toBe(true);
    expect(cellAttrs(editor, 0, 0).borders).toMatchObject({ bottom: pen });
    expect(editor.run(setCellBorders("all", pen, false))).toBe(true);
    expect(cellAttrs(editor, 0, 0).borders).toMatchObject({ bottom: pen });
    editor.commands.undo();
    editor.commands.undo();
    // A single row's edge beside the merge: the merge's facing edge on that row only.
    editor.commands.undo();
    editor.commands.undo();
    expect(editor.run(setCellBorder(cellPos(editor, "b1"), "left", pen))).toBe(true);
    expect(cellAttrs(editor, 0, 0).borders).toEqual({ right: pen });
    expect(cellAttrs(editor, 1, 0).borders ?? null).toBe(null);
  });

  it("checks and toggles the edges as drawn: a Table Grid table's own (review)", () => {
    const editor = editorOf([p("x")]);
    select(editor, 1);
    editor.run(insertTable(2, 2));
    expect(cellsHaveBorder(editor.state, "bottom")).toBe(true);
    expect(cellsHaveBorder(editor.state, "none")).toBe(false);
    // The first press takes the style's edge off, as Word's does.
    expect(editor.run(setCellBorders("bottom"))).toBe(true);
    expect(cellAttrs(editor, 0, 0).borders).toEqual({ bottom: { style: "nil" } });
  });

  it("the Border Painter draws one edge and its neighbour's", () => {
    const editor = editorOf([GRID3, p("after")]);
    expect(editor.run(setCellBorder(cellPos(editor, "b2"), "left", pen))).toBe(true);
    expect(cellAttrs(editor, 1, 1).borders).toEqual({ left: pen });
    expect(cellAttrs(editor, 1, 0).borders).toEqual({ right: pen });
    expect(editor.run(setCellBorder(inside(editor, "after"), "left", pen))).toBe(false);
  });

  it("Text Direction turns the selected cells, one undo step", () => {
    const editor = editorOf([GRID3, p("after")]);
    selectCells(editor, "a1", "b1");
    expect(textDirectionAt(editor.state)).toBe("lrTb");
    expect(editor.run(setTextDirection("tbRl"))).toBe(true);
    expect(cellAttrs(editor, 0, 1).textDirection).toBe("tbRl");
    expect(textDirectionAt(editor.state)).toBe("tbRl");
    expect(editor.run(setTextDirection("lrTb"))).toBe(true);
    expect(cellAttrs(editor, 0, 0).textDirection ?? null).toBe(null);
  });

  it("Table Options: default cell margins, spacing and resizing", () => {
    const editor = editorOf([GRID3, p("after")]);
    select(editor, inside(editor, "a1"));
    expect(
      editor.run(
        setTableProperties({
          tableMargins: { top: 72, left: 144, bottom: 72, right: 144 },
          cellSpacing: 20,
          autoResize: false,
        }),
      ),
    ).toBe(true);
    const t = tableOf(editor);
    expect(t?.attrs?.cellMargins).toEqual({
      top: { value: 72, type: "dxa" },
      left: { value: 144, type: "dxa" },
      bottom: { value: 72, type: "dxa" },
      right: { value: 144, type: "dxa" },
    });
    expect(t?.attrs?.cellSpacing).toEqual({ value: 20, type: "dxa" });
    expect(t?.attrs?.layout).toBe("fixed");
    const read = tablePropertiesAt(editor.state);
    expect(read).toMatchObject({ cellSpacing: 20, autoResize: false });
    expect(read?.tableMargins).toEqual({ top: 72, left: 144, bottom: 72, right: 144 });
  });
});
