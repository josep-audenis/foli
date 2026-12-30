import { describe, expect, it } from "vitest";
import type { Node, NodeJSON } from "../model/index.js";
import { Step } from "../transform/steps.js";
import { createDocument, type FoliDocument, parseContent, SCHEMA_VERSION } from "../v3/document.js";
import { collab, receiveTransaction, sendableSteps } from "./collab.js";
import { createEditor } from "./editor.js";
import { moveBlocks } from "./outline.js";
import { TextSelection } from "./selection.js";
import { canSort, dateReader, type SortKey, sort, sortTarget } from "./sort.js";
import type { Command } from "./state.js";
import {
  autoFitTable,
  deleteColumns,
  deleteRows,
  insertColumn,
  insertTable,
  mergeCells,
  splitCell,
} from "./tablecommands.js";
import {
  deleteCells,
  drawTableLine,
  eraseTableLine,
  insertCells,
  moveTable,
  type SplitCellsOptions,
  selectTablePart,
  splitCells,
  splitCellsRefused,
  splitTable,
  tableToText,
  tableToTextRefused,
  textToTable,
  textToTablePlan,
} from "./tablelayout.js";
import { CellSelection, gridOf } from "./tables.js";

/** The rest of Table Layout (Phase 53). What the figures and shapes are is Word 16's. */

/** `\t` is a tab; `#name` a bookmark's start, `#/name` its end. */
const inline = (value: string): NodeJSON[] =>
  value.split(/(\t|#\/?\w+;)/).flatMap((part): NodeJSON[] => {
    if (!part) return [];
    if (part === "\t") return [{ type: "tab" }];
    if (part.startsWith("#/")) return [{ type: "bookmarkEnd", attrs: { id: 7 } }];
    if (part.startsWith("#"))
      return [{ type: "bookmarkStart", attrs: { id: 7, name: part.slice(1, -1) } }];
    return [{ type: "text", text: part }];
  });
const p = (value = "", attrs?: Record<string, unknown>): NodeJSON => ({
  type: "paragraph",
  ...(attrs ? { attrs } : {}),
  content: inline(value),
});
type Cell = string | { is: string | NodeJSON[]; attrs: Record<string, unknown> };
/** Cells by their text, `¶` between paragraphs. */
const table = (
  rows: (Cell[] | { attrs: Record<string, unknown>; cells: Cell[] })[],
  attrs: Record<string, unknown> = {},
): NodeJSON => {
  const grid = (attrs.grid as number[] | undefined) ?? [];
  return {
    type: "table",
    attrs,
    content: rows.map((row) => {
      const cells = Array.isArray(row) ? row : row.cells;
      return {
        type: "tableRow",
        ...(Array.isArray(row) ? {} : { attrs: row.attrs }),
        content: cells.map((cell, i) => {
          const { is, attrs: own } = typeof cell === "string" ? { is: cell, attrs: {} } : cell;
          const width = grid[i] ? { width: { value: grid[i], type: "dxa" } } : {};
          return {
            type: "tableCell",
            attrs: { ...width, ...own },
            content: typeof is === "string" ? is.split("¶").map((t) => p(t)) : is,
          };
        }),
      };
    }),
  };
};
const GRID = { grid: [2000, 2000, 2000] };
const square = () =>
  table(
    [
      ["a1", "b1", "c1"],
      ["a2", "b2", "c2"],
      ["a3", "b3", "c3"],
    ],
    GRID,
  );
const down = (is: string): Cell => ({ is, attrs: { vMerge: "restart" } });
const covered: Cell = { is: "", attrs: { vMerge: "continue" } };
const wide = (is: string, span = 2): Cell => ({ is, attrs: { gridSpan: span } });

const documentOf = (blocks: NodeJSON[], lang = "en-US"): FoliDocument => ({
  ...createDocument(),
  schemaVersion: SCHEMA_VERSION,
  defaults: { run: [{ type: "lang", attrs: { value: lang } }] },
  numbering: {
    abstracts: [
      {
        id: 1,
        levels: [
          { level: 0, start: 1, format: "decimal", text: "%1." },
          { level: 1, start: 1, format: "lowerLetter", text: "%2." },
        ],
      },
    ],
    instances: [{ id: 1, abstract: 1 }],
  } as FoliDocument["numbering"],
  content: { type: "doc", content: blocks },
});
const editorOf = (blocks: NodeJSON[], lang?: string, options = {}) =>
  createEditor({ document: documentOf(blocks, lang), ...options });
type Editor = ReturnType<typeof editorOf>;

function find(editor: Editor, value: string): number {
  let found = -1;
  editor.state.doc.descendants((node, pos) => {
    if (found < 0 && node.isTextblock && node.textContent === value) found = pos + 1;
  });
  if (found < 0) throw new Error(`no paragraph ${value}`);
  return found;
}
const select = (editor: Editor, from: string, to = from) => {
  const { state } = editor;
  const [a, b] = [find(editor, from), find(editor, to)];
  const end = b + (state.doc.resolve(b).parent.content.size as number);
  editor.dispatch(state.tr.setSelection(TextSelection.create(state.doc, a, from === to ? a : end)));
};
const selectCells = (editor: Editor, from: string, to = from) => {
  const { state } = editor;
  const cells = CellSelection.create(state.doc, find(editor, from) - 2, find(editor, to) - 2);
  editor.dispatch(state.tr.setSelection(cells));
};
/** The body: a table as rows of cells' texts (`|` between a cell's paragraphs, `^` covered, `*n` its span). */
function shape(editor: Editor): unknown[] {
  parseContent(editor.state.doc.toJSON());
  return editor.state.doc.content.content.map((block) => {
    if (block.type.name !== "table") return textOf(block);
    return block.content.content.map((row) =>
      row.content.content
        .map((cell) => {
          const { gridSpan, vMerge } = cell.attrs;
          return `${vMerge === "continue" ? "^" : ""}${cell.content.content
            .map((b) => (b.type.name === "table" ? "[table]" : textOf(b)))
            .join("|")}${gridSpan ? `*${gridSpan}` : ""}`;
        })
        .join(" "),
    );
  });
}
const textOf = (block: Node) => {
  let out = "";
  block.forEach((node) => {
    out += node.type.name === "tab" ? "→" : (node.text ?? "");
  });
  return out;
};
const rowsOf = (editor: Editor) => shape(editor).find(Array.isArray) as string[];
const attrsOf = (editor: Editor) => {
  let found: { grid: number[]; rows: unknown[] } | null = null;
  editor.state.doc.forEach((block) => {
    if (block.type.name === "table")
      found ??= {
        grid: block.attrs.grid as number[],
        rows: block.content.content.map((r) => [r.attrs.gridBefore, r.attrs.gridAfter]),
      };
  });
  return found as unknown as { grid: number[]; rows: unknown[] };
};
const undo = (editor: Editor) => editor.commands.undo?.();

/** `command` runs, gives a valid document, and undo gives back the one before. */
function run(editor: Editor, command: Command): unknown[] {
  const before = editor.state.doc;
  expect(command(editor.state)).toBe(true);
  expect(editor.run(command)).toBe(true);
  const made = shape(editor);
  undo(editor);
  expect(editor.state.doc.toJSON()).toEqual(before.toJSON());
  editor.commands.redo?.();
  expect(shape(editor)).toEqual(made);
  return made;
}
/** Off, and does nothing when run all the same. */
function refused(editor: Editor, command: Command) {
  const before = editor.state.doc;
  expect(command(editor.state)).toBe(false);
  expect(editor.run(command)).toBe(false);
  expect(editor.state.doc).toBe(before);
}

describe("select", () => {
  it("takes the cell, the column, the row or the table", () => {
    const editor = editorOf([square(), p()]);
    const chosen = (part: "cell" | "column" | "row" | "table") => {
      select(editor, "b2");
      editor.run(selectTablePart(part));
      const { selection, doc } = editor.state;
      return (selection as CellSelection).cells.map((c) => doc.nodeAt(c)?.textContent);
    };
    expect(chosen("cell")).toEqual(["b2"]);
    expect(chosen("column")).toEqual(["b1", "b2", "b3"]);
    expect(chosen("row")).toEqual(["a2", "b2", "c2"]);
    expect(chosen("table")).toHaveLength(9);
  });

  it("takes all of a table with rows of different lengths and merged cells", () => {
    const uneven = table([
      ["a", "b"],
      { attrs: { gridBefore: 1 }, cells: ["c", "d", "e"] },
      [wide("f", 3)],
    ]);
    const editor = editorOf([uneven, p()]);
    select(editor, "a");
    editor.run(selectTablePart("table"));
    expect((editor.state.selection as CellSelection).cells).toHaveLength(6);
    select(editor, "d");
    editor.run(selectTablePart("row"));
    expect((editor.state.selection as CellSelection).cells).toHaveLength(3);
  });
});

describe("sort", () => {
  const by = (field: number, type: SortKey["type"] = "text", descending = false): SortKey => ({
    field,
    type,
    descending,
  });
  const column = (
    values: string[],
    options: Partial<Parameters<typeof sort>[0]> = {},
    lang = "es-ES",
  ) => {
    const editor = editorOf([table(values.map((v, i) => [v, String(i)])), p()], lang);
    editor.select(4);
    return (run(editor, sort({ keys: [by(0)], ...options }))[0] as string[]).map((r) =>
      r.replace(/ \d+$/, ""),
    );
  };

  it("texts by the language, empty ones first, whatever their case", () => {
    expect(
      column(["beta", "Alfa", "", "ñu", "nube", "alfa", "Zeta", "10", "9", "-x", "álamo"]),
    ).toEqual(["", "-x", "10", "9", "álamo", "Alfa", "alfa", "beta", "nube", "ñu", "Zeta"]);
    // As Word: ties, for the second key to tell apart.
    const editor = editorOf([
      table([
        ["apple", "2"],
        ["Apple", "1"],
        ["apple", "3"],
        ["APPLE", "0"],
      ]),
      p(),
    ]);
    editor.select(4);
    expect(run(editor, sort({ keys: [by(0), by(1, "number")] }))[0]).toEqual([
      "APPLE 0",
      "Apple 1",
      "apple 2",
      "apple 3",
    ]);
    // Swedish puts ä after z, English with a.
    expect(column(["z", "ä", "b"], {}, "sv-SE")).toEqual(["b", "z", "ä"]);
    expect(column(["z", "ä", "b"], {}, "en-US")).toEqual(["ä", "b", "z"]);
    expect(column(["z", "ä", "b"], { language: "sv" }, "en-US")).toEqual(["b", "z", "ä"]);
  });

  it("numbers as formulas read them, what is none first and in its order", () => {
    const keys = [by(0, "number")];
    expect(column(["10", "9,5", "abc", "1.000", "(3)", "", "5%"], { keys })).toEqual([
      "abc",
      "",
      "(3)",
      "5%",
      "9,5",
      "10",
      "1.000",
    ]);
    expect(column(["2", "abc", "10", "1"], { keys: [by(0, "number", true)] })).toEqual([
      "10",
      "2",
      "1",
      "abc",
    ]);
  });

  it("dates in the language's order of day and month", () => {
    const keys = [by(0, "date")];
    const values = ["3/4/2020", "20/2/2020", "x", "1 marzo 2020"];
    expect(column(values, { keys })).toEqual(["x", "20/2/2020", "1 marzo 2020", "3/4/2020"]);
    expect(column(["3/4/2020", "2/20/2020"], { keys }, "en-US")).toEqual(["2/20/2020", "3/4/2020"]);
  });

  it("three keys, ties as they were, a header left where it is", () => {
    const editor = editorOf([
      table([
        ["Name", "Team", "No"],
        ["c", "x", "2"],
        ["a", "y", "1"],
        ["b", "x", "2"],
        ["a", "x", "10"],
        ["d", "x", "2"],
      ]),
      p(),
    ]);
    select(editor, "Team");
    expect(sortTarget(editor.state)).toMatchObject({
      of: "rows",
      fields: ["Name", "Team", "No"],
      types: ["text", "text", "number"],
      header: true,
    });
    const made = run(
      editor,
      sort({ keys: [by(1), by(2, "number", true), by(0)], header: true }),
    )[0];
    expect(made).toEqual(["Name Team No", "a x 10", "b x 2", "c x 2", "d x 2", "a y 1"]);
    expect(editor.run(sort({ keys: [by(1)], header: true }))).toBe(true);
    // The caret stays in its cell.
    expect(editor.state.selection.$from.parent.textContent).toBe("Team");
  });

  it("only the selected rows; rows repeated as headers stay; merged across is a cell", () => {
    const editor = editorOf([
      table([{ attrs: { header: true }, cells: ["z", "1"] }, ["c", "2"], [wide("a")], ["b", "4"]]),
      p(),
    ]);
    selectCells(editor, "c", "a");
    expect(run(editor, sort({ keys: [by(0)] }))[0]).toEqual(["z 1", "a*2", "c 2", "b 4"]);
    expect(editor.state.selection).toBeInstanceOf(CellSelection);
    select(editor, "z");
    expect(run(editor, sort({ keys: [by(0)] }))[0]).toEqual(["z 1", "a*2", "b 4", "c 2"]);
  });

  it("paragraphs by their parts, a list with what is under its items", () => {
    const editor = editorOf([p("top"), p("b\t2"), p("a\t10"), p("c\t1"), p("end")]);
    select(editor, "b2", "c1");
    expect(sortTarget(editor.state)).toMatchObject({
      of: "paragraphs",
      fields: ["b", "2"],
      types: ["text", "number"],
    });
    expect(run(editor, sort({ keys: [by(1, "number")] }))).toEqual([
      "top",
      "c→1",
      "b→2",
      "a→10",
      "end",
    ]);

    const item = (value: string, level = 0) => p(value, { numbering: { id: 1, level } });
    const list = editorOf([
      p("x"),
      item("b"),
      item("b1", 1),
      item("a"),
      item("a2", 1),
      item("a1", 1),
      p("y"),
    ]);
    select(list, "a");
    expect(canSort(list.state)).toBe(true);
    expect(run(list, sort({ keys: [by(0)] }))).toEqual(["x", "a", "a2", "a1", "b", "b1", "y"]);
    select(list, "x");
    expect(canSort(list.state)).toBe(false);
    refused(list, sort({ keys: [by(0)] }));
  });

  it("is refused where it would part something, with the reason", () => {
    const why = (blocks: NodeJSON[], from: string, to = from, options = {}) => {
      const editor = editorOf(blocks, undefined, options);
      select(editor, from, to);
      refused(editor, sort({ keys: [by(0)] }));
      const target = sortTarget(editor.state);
      return "refused" in target && target.refused;
    };
    expect(
      why(
        [
          table([
            [down("a"), "1"],
            [covered, "2"],
            ["c", "3"],
          ]),
          p(),
        ],
        "1",
      ),
    ).toBe("merged");
    expect(why([table([["#m;b"], ["a#/m;"]]), p()], "b")).toBe("range");
    expect(why([p("b"), table([["x"]]), p("a")], "b", "a")).toBe("table");
    expect(why([p("b"), p("a", { section: {} }), p("c")], "b", "c")).toBe("section");
    expect(why([table([["b"], ["a"]]), p()], "b", "b", { author: "Me", trackChanges: true })).toBe(
      "tracking",
    );
    expect(why([table([["b"]]), p()], "b")).toBe("nothing");
    // A comment or bookmark within a row goes with it.
    const editor = editorOf([table([["#m;b#/m;"], ["a"]]), p()]);
    select(editor, "a");
    expect(run(editor, sort({ keys: [by(0)] }))[0]).toEqual(["a", "b"]);
  });

  it.each(["en-US", "en-GB", "es-ES", "ca-ES", "fr-FR", "de-DE", "it-IT", "pt-BR", "pt-PT"])(
    "reads each date %s writes",
    (language) => {
      const read = dateReader(language);
      for (const dateStyle of ["full", "long", "medium", "short"] as const)
        for (let month = 0; month < 12; month++)
          for (const day of [1, 3, 14, 28]) {
            const date = Date.UTC(2026, month, day);
            const format = new Intl.DateTimeFormat(language, { dateStyle, timeZone: "UTC" });
            expect(read(format.format(date)), format.format(date)).toBe(date);
          }
    },
  );

  it("reads dates as people write them", () => {
    const first: [string, string, number][] = [
      ["fr-FR", "1er janvier 2026", 0],
      ["it-IT", "1º maggio 2026", 4],
      ["pt-BR", "1.º de maio de 2026", 4],
      ["es-ES", "1 de enero del 2026", 0],
      ["ca-ES", "1 d'abril del 2026", 3],
    ];
    for (const [language, text, month] of first)
      expect(dateReader(language)(text), text).toBe(Date.UTC(2026, month, 1));
    // Tuesday and March, in short.
    expect(dateReader("es-ES")("mar, 7 abr 2026")).toBe(Date.UTC(2026, 3, 7));
    expect(dateReader("es-ES")("mar, 3 mar 2026")).toBe(Date.UTC(2026, 2, 3));
    for (const language of ["es-ES", "fr-FR", "it-IT"]) {
      const read = dateReader(language, new Date(2026, 4, 6));
      for (const text of ["mar, 6/1/2026", "mar. 06/01/2026", "mar 6/1"])
        expect(read(text), text).toBe(Date.UTC(2026, 0, 6));
      // March all the same.
      for (const text of ["6 mar 2026", "mar 6 2026", "6-mar-2026", "mar-6-26"])
        expect(read(text), text).toBe(Date.UTC(2026, 2, 6));
    }
  });

  it("reads dates and nothing else", () => {
    const now = new Date(2026, 4, 6);
    const read = (value: string, lang = "es-ES") => {
      const found = dateReader(lang, now)(value);
      return found === null ? null : new Date(found).toISOString().slice(0, 16);
    };
    expect(read("5/3/2020")).toBe("2020-03-05T00:00");
    expect(read("5/3/2020", "en-US")).toBe("2020-05-03T00:00");
    expect(read("5/3")).toBe("2026-03-05T00:00");
    expect(read("mar 2016")).toBe("2016-03-01T00:00");
    expect(read("lunes, 4 de mayo de 2020")).toBe("2020-05-04T00:00");
    expect(read("May 4th, 2020 3:05 PM", "en-US")).toBe("2020-05-04T15:05");
    expect(read("2020-05-04")).toBe("2020-05-04T00:00");
    expect(read("4.5.2020", "de-DE")).toBe("2020-05-04T00:00");
    expect(read("2020年5月4日", "ja-JP")).toBe("2020-05-04T00:00");
    expect(read("2020년 5월 4일", "ko-KR")).toBe("2020-05-04T00:00");
    for (const value of ["1 o 2", "2 o 3", "1 a 2", "2 de 3"]) expect(read(value)).toBeNull();
    expect(read("1 a 2", "pt-PT")).toBeNull();
    expect(read("10:30")).toBe("2026-05-06T10:30");
    expect(read("3/15/2020")).toBe("2020-03-15T00:00");
    for (const no of ["2015", "31/2/2020", "abc", "", "5 kg 3", "25:70", "1/2/3/4"])
      expect(read(no), no).toBeNull();
  });
});

describe("text to table", () => {
  it("guesses the separator, fills short rows and selects the table", () => {
    const editor = editorOf([p("x"), p("a\tb\tc"), p("d"), p("y")]);
    select(editor, "abc", "d");
    expect(textToTablePlan(editor.state)).toEqual({ separator: "\t", columns: 3, rows: 2 });
    expect(run(editor, textToTable())).toEqual(["x", ["a b c", "d  "], "y"]);
    expect(editor.state.selection).toBeInstanceOf(CellSelection);
    expect(new Set(attrsOf(editor).grid).size).toBe(1);
    const semi = editorOf([p("a;b"), p("c;d")]);
    select(semi, "a;b", "c;d");
    // The body does not end with a table.
    expect(run(semi, textToTable())).toEqual([["a b", "c d"], ""]);
  });

  it("goes on in a new row past the columns asked for, or takes each paragraph as a cell", () => {
    const wrapped = editorOf([p("a\tb\tc"), p("d"), p()]);
    select(wrapped, "abc", "d");
    expect(run(wrapped, textToTable({ columns: 2 }))[0]).toEqual(["a b", "c ", "d "]);
    const each = editorOf([p("a"), p("b"), p("c"), p()]);
    select(each, "a", "c");
    expect(textToTablePlan(each.state)).toMatchObject({ separator: "\n" });
    expect(run(each, textToTable({ separator: "\n", columns: 2 }))[0]).toEqual(["a b", "c "]);
  });

  it("keeps a paragraph between tables, fields whole, a list's number once", () => {
    const field: NodeJSON[] = [
      { type: "fieldStart" },
      { type: "fieldCode", attrs: { text: " X " } },
      { type: "fieldSeparator" },
      { type: "text", text: "1;2" },
      { type: "fieldEnd" },
    ];
    const editor = editorOf([
      table([["t"]]),
      {
        type: "paragraph",
        attrs: { numbering: { id: 1, level: 0 }, style: null },
        content: [{ type: "text", text: "a;" }, ...field],
      },
      table([["u"]]),
      p(),
    ]);
    editor.select(find(editor, "a;1;2"), find(editor, "a;1;2") + 3);
    expect(run(editor, textToTable({ separator: ";" }))).toEqual([
      ["t"],
      "",
      ["a 1;2"],
      "",
      ["u"],
      "",
    ]);
    const lists: unknown[] = [];
    editor.state.doc.descendants((n) => {
      if (n.isTextblock && n.childCount) lists.push(n.attrs.numbering);
    });
    expect(lists).toEqual([null, { id: 1, level: 0 }, null, null]);
  });

  it("is refused with the reason", () => {
    const why = (blocks: NodeJSON[], from: string, to: string, options = {}) => {
      const editor = editorOf(blocks, undefined, options);
      select(editor, from, to);
      refused(editor, textToTable());
      const plan = textToTablePlan(editor.state);
      return "refused" in plan && plan.refused;
    };
    expect(why([p("a"), table([["x"]]), p("b")], "a", "b")).toBe("table");
    expect(why([p("a", { section: {} }), p("b")], "a", "b")).toBe("section");
    expect(
      why(
        [
          { type: "paragraph", content: [{ type: "text", text: "a" }, { type: "pageBreak" }] },
          p("b"),
        ],
        "a",
        "b",
      ),
    ).toBe("break");
    expect(why([p("a"), p("b")], "a", "b", { author: "Me", trackChanges: true })).toBe("tracking");
    const many = editorOf([p(`${"\t".repeat(70)}a`), p("b")]);
    select(many, "a", "b");
    expect(textToTablePlan(many.state)).toEqual({ refused: "columns" });
    refused(many, textToTable());
  });
});

describe("table to text", () => {
  it("joins a row's cells with the separator, paragraphs in a cell staying apart", () => {
    const editor = editorOf([
      p("x"),
      table([
        ["a", "b1¶b2", "c"],
        [wide("d"), "e"],
      ]),
      p("y"),
    ]);
    select(editor, "a");
    expect(run(editor, tableToText())).toEqual(["x", "a→b1", "b2→c", "d→e", "y"]);
    undo(editor);
    expect(run(editor, tableToText({ separator: "\n" }))).toEqual([
      "x",
      "a",
      "b1",
      "b2",
      "c",
      "d",
      "e",
      "y",
    ]);
  });

  it("keeps a table inside, or makes it text too, and what a covered cell holds", () => {
    const nested = { is: [p("in"), table([["n1", "n2"]]), p("out")], attrs: {} };
    const make = () => {
      const editor = editorOf([
        table([
          [nested, "z"],
          ["q", { is: "kept", attrs: { vMerge: "continue" } }],
        ]),
        p(),
      ]);
      select(editor, "q");
      return editor;
    };
    expect(run(make(), tableToText({ separator: "," }))).toEqual([
      "in",
      ["n1 n2"],
      "out,z",
      "q,kept",
      "",
    ]);
    expect(run(make(), tableToText({ separator: ",", nested: true }))).toEqual([
      "in",
      "n1,n2",
      "out,z",
      "q,kept",
      "",
    ]);
  });

  it("goes there and back", () => {
    const editor = editorOf([square(), p()]);
    select(editor, "a1");
    editor.run(tableToText());
    editor.run(textToTable());
    expect(shape(editor)).toEqual([["a1 b1 c1", "a2 b2 c2", "a3 b3 c3"], ""]);
  });

  it("is refused with a control or a change not accepted in it, or while tracking", () => {
    const why = (block: NodeJSON, options = {}) => {
      const editor = editorOf([block, p()], undefined, options);
      select(editor, "a");
      refused(editor, tableToText());
      return tableToTextRefused(editor.state);
    };
    const revision = { insertion: { id: 1, author: "x" } };
    expect(why(table([{ attrs: { revision }, cells: ["a"] }]))).toBe("changes");
    expect(why(table([["a"]]), { author: "Me", trackChanges: true })).toBe("tracking");
  });
});

describe("move table (53.7)", () => {
  it("goes past the block above or below, still selected, one undo step each", () => {
    const editor = editorOf([p("One"), square(), p("Two"), p("End")]);
    const order = () =>
      editor.state.doc.content.content.map((n) => (n.type.name === "table" ? "[]" : n.textContent));
    select(editor, "a1");
    expect(editor.run(selectTablePart("table"))).toBe(true);
    const key = (name: string) =>
      editor.state.plugins.some((plugin) => {
        const command = plugin.spec.keymap?.[name];
        return !!command && editor.run(command);
      });
    expect(key("Alt-Shift-ArrowDown")).toBe(true);
    expect(order()).toEqual(["One", "Two", "[]", "End"]);
    expect(key("Alt-Shift-ArrowUp")).toBe(true);
    expect(key("Alt-Shift-ArrowUp")).toBe(true);
    expect(order()).toEqual(["[]", "One", "Two", "End"]);
    // Nothing above.
    expect(key("Alt-Shift-ArrowUp")).toBe(false);
    undo(editor);
    expect(order()).toEqual(["One", "[]", "Two", "End"]);
    // The keys are the text's unless all of it is selected; the command is not.
    select(editor, "a1");
    expect(key("Alt-Shift-ArrowDown")).toBe(false);
    expect(editor.run(moveTable(1))).toBe(true);
    expect(order()).toEqual(["One", "Two", "[]", "End"]);
    // Word's document ends with a paragraph.
    expect(editor.can(moveTable(1))).toBe(false);
  });
});

describe("split table", () => {
  it("begins a table at the row, or puts a paragraph above the first", () => {
    const editor = editorOf([square(), p("y")]);
    select(editor, "b2");
    expect(run(editor, splitTable)).toEqual([["a1 b1 c1"], "", ["a2 b2 c2", "a3 b3 c3"], "y"]);
    undo(editor);
    select(editor, "b1");
    expect(run(editor, splitTable)[0]).toBe("");
  });

  it("gives a merge it cuts cells of its own, and leaves a floating table's place to the first", () => {
    const ext = '<w:tblpPr w:tblpX="100"/><w:tblCaption w:val="t"/>';
    const editor = editorOf([
      table(
        [
          [down("a"), "1"],
          [covered, "2"],
          [covered, "3"],
        ],
        { ext },
      ),
      p(),
    ]);
    select(editor, "2");
    expect(run(editor, splitTable)).toEqual([["a 1"], "", [" 2", "^ 3"], ""]);
    const exts = editor.state.doc.content.content.map((b) => b.attrs.ext);
    expect(exts[0]).toBe(ext);
    expect(exts[2]).toBe('<w:tblCaption w:val="t"/>');
  });
});

describe("insert and delete cells", () => {
  it("shifts right: rows of different lengths, as Word leaves them", () => {
    const editor = editorOf([square(), p()]);
    selectCells(editor, "b2");
    expect(run(editor, insertCells("right"))[0]).toEqual(["a1 b1 c1", "a2  b2 c2", "a3 b3 c3"]);
    expect(attrsOf(editor)).toEqual({
      grid: [2000, 2000, 2000, 2000],
      rows: [
        [null, 1],
        [null, null],
        [null, 1],
      ],
    });
    undo(editor);
    selectCells(editor, "a1", "b2");
    expect(run(editor, insertCells("right"))[0]).toEqual(["  a1 b1 c1", "  a2 b2 c2", "a3 b3 c3"]);
  });

  it("shifts down: the column's cells move, a row is added", () => {
    const editor = editorOf([square(), p()]);
    selectCells(editor, "b2");
    expect(run(editor, insertCells("down"))[0]).toEqual(["a1 b1 c1", "a2  c2", "a3 b2 c3", " b3 "]);
    undo(editor);
    selectCells(editor, "a1", "b2");
    expect(run(editor, insertCells("down"))[0]).toEqual([
      "  c1",
      "  c2",
      "a1 b1 c3",
      "a2 b2 ",
      "a3 b3 ",
    ]);
  });

  it("deletes with a shift left or up", () => {
    const editor = editorOf([square(), p()]);
    selectCells(editor, "a2", "b2");
    expect(run(editor, deleteCells("left"))[0]).toEqual(["a1 b1 c1", "c2", "a3 b3 c3"]);
    expect(attrsOf(editor).rows).toEqual([
      [null, null],
      [null, 2],
      [null, null],
    ]);
    undo(editor);
    selectCells(editor, "a2", "b2");
    expect(run(editor, deleteCells("up"))[0]).toEqual(["a1 b1 c1", "a3 b3 c2", "  c3"]);
    undo(editor);
    // All of a row's cells: the row; all of the table's: the table.
    selectCells(editor, "a2", "c2");
    expect(run(editor, deleteCells("left"))[0]).toEqual(["a1 b1 c1", "a3 b3 c3"]);
    select(editor, "a1");
    editor.run(selectTablePart("table"));
    expect(run(editor, deleteCells("left"))).toEqual([""]);
  });

  it("works on again where rows are of different lengths, columns too", () => {
    const editor = editorOf([square(), p()]);
    selectCells(editor, "b2");
    editor.run(insertCells("right"));
    select(editor, "c2");
    expect(run(editor, insertColumn(1))[0]).toEqual(["a1 b1 c1", "a2  b2 c2 ", "a3 b3 c3"]);
    select(editor, "b2");
    expect(run(editor, deleteColumns)[0]).toEqual(["a1 b1", "a2  c2 ", "a3 b3"]);
    select(editor, "a3");
    expect(run(editor, sort({ keys: [{ field: 0, type: "text", descending: true }] }))[0]).toEqual([
      "a3 b3",
      "a2  c2 ",
      "a1 b1",
    ]);
  });

  it("is refused where a merged or uneven cell is in the way", () => {
    const editor = editorOf([
      table(
        [
          ["x", down("a"), "1"],
          ["y", covered, "2"],
          ["z", "w", "3"],
        ],
        GRID,
      ),
      p(),
    ]);
    selectCells(editor, "x");
    refused(editor, insertCells("right"));
    refused(editor, deleteCells("left"));
    expect(insertCells("down")(editor.state)).toBe(true);
    selectCells(editor, "1");
    expect(insertCells("right")(editor.state)).toBe(true);
    const uneven = editorOf([table([["p", "q"], [wide("r")]], { grid: [1000, 1000] }), p()]);
    selectCells(uneven, "p");
    refused(uneven, insertCells("down"));
    refused(uneven, deleteCells("up"));
  });
});

describe("split cells", () => {
  const split = (editor: Editor, options: SplitCellsOptions) => run(editor, splitCells(options))[0];

  it("into columns and rows, the paragraphs shared out, the row's other cells spanning", () => {
    const editor = editorOf([
      table(
        [
          ["a", "1¶2¶3", "c"],
          ["d", "e", "f"],
        ],
        GRID,
      ),
      p(),
    ]);
    select(editor, "1");
    expect(split(editor, { rows: 1, columns: 2 })).toEqual(["a 1|2 3 c", "d e*2 f"]);
    expect(attrsOf(editor).grid).toEqual([2000, 1000, 1000, 2000]);
    undo(editor);
    expect(split(editor, { rows: 2, columns: 1 })).toEqual(["a 1|2 c", "^ 3 ^", "d e f"]);
    undo(editor);
    expect(split(editor, { rows: 2, columns: 2 })).toEqual(["a 1 2 c", "^ 3  ^", "d e*2 f"]);
  });

  it("several cells each, or merged first", () => {
    const editor = editorOf([square(), p()]);
    selectCells(editor, "a1", "b1");
    expect(split(editor, { rows: 1, columns: 2 })).toEqual([
      "a1  b1  c1",
      "a2*2 b2*2 c2",
      "a3*2 b3*2 c3",
    ]);
    undo(editor);
    selectCells(editor, "a1", "b1");
    expect(split(editor, { rows: 1, columns: 3, merge: true })).toEqual([
      "a1 b1*2  c1",
      "a2*2 b2*2 c2",
      "a3*2 b3*2 c3",
    ]);
    undo(editor);
    selectCells(editor, "a1", "b2");
    expect(split(editor, { rows: 1, columns: 1, merge: true })).toEqual([
      "a1|b1|a2|b2*2 c1",
      "^*2 c2",
      "a3 b3 c3",
    ]);
  });

  it("a cell merged down only into rows that divide it, as Word", () => {
    const editor = editorOf([
      table(
        [
          [down("a¶b"), "1"],
          [covered, "2"],
          ["c", "3"],
        ],
        { grid: [2000, 2000] },
      ),
      p(),
    ]);
    select(editor, "a");
    expect(split(editor, { rows: 2, columns: 1 })).toEqual(["a 1", "b 2", "c 3"]);
    undo(editor);
    expect(split(editor, { rows: 1, columns: 2 })).toEqual(["a b 1", "^ ^ 2", "c*2 3"]);
    undo(editor);
    expect(splitCellsRefused(editor.state, { rows: 3, columns: 1 })).toBe("rows");
    refused(editor, splitCells({ rows: 3, columns: 1 }));
    // Beside it, a row that becomes two goes under the merge.
    select(editor, "2");
    expect(split(editor, { rows: 2, columns: 1 })).toEqual(["a|b 1", "^ 2", "^ ", "c 3"]);
  });

  it("refuses more columns than Word has, or narrower than one can tell", () => {
    const editor = editorOf([table([["a", "b"]], { grid: [300, 2000] }), p()]);
    select(editor, "a");
    expect(splitCellsRefused(editor.state, { rows: 1, columns: 40 })).toBe("columns");
    expect(splitCellsRefused(editor.state, { rows: 1, columns: 64 })).toBe("columns");
    expect(splitCellsRefused(editor.state, { rows: 1, columns: 5 })).toBeNull();
  });
});

describe("draw and rub out lines", () => {
  const cells = (editor: Editor, ...values: string[]) => values.map((v) => find(editor, v) - 2);

  it("draws a table of a size, a line down, a line across", () => {
    const editor = editorOf([p("x")]);
    editor.select(1);
    run(editor, insertTable(1, 1, { width: 3000, height: 900 }));
    expect(attrsOf(editor).grid).toEqual([3000]);
    const made = editorOf([square(), p()]);
    expect(run(made, drawTableLine(cells(made, "b1", "b2"), "column", 0.25))[0]).toEqual([
      "a1 b1  c1",
      "a2 b2  c2",
      "a3 b3*2 c3",
    ]);
    expect(attrsOf(made).grid).toEqual([2000, 500, 1500, 2000]);
    expect(run(made, drawTableLine(cells(made, "a3"), "row"))[0]).toEqual([
      "a1 b1  c1",
      "a2 b2  c2",
      "a3 b3*2 c3",
      " ^*2 ^",
    ]);
    // Too near an edge to be a cell.
    refused(made, drawTableLine(cells(made, "a1"), "column", 0.02));
  });

  it("makes two cells one, and hides a line that cannot go", () => {
    const editor = editorOf([square(), p()]);
    expect(run(editor, eraseTableLine(find(editor, "a1") - 2, "right"))[0]).toEqual([
      "a1|b1*2 c1",
      "a2 b2 c2",
      "a3 b3 c3",
    ]);
    // The cell below is not as wide: only its line goes.
    const at = find(editor, "a1") - 2;
    expect(run(editor, eraseTableLine(at, "bottom"))[0]).toEqual([
      "a1|b1*2 c1",
      "a2 b2 c2",
      "a3 b3 c3",
    ]);
    const borders = editor.state.doc.nodeAt(at)?.attrs.borders as Record<string, { style: string }>;
    expect(["none", "nil"]).toContain(borders.bottom?.style);
  });
});

it("none of it applies while tracking", () => {
  const editor = editorOf([square(), p("t\tu"), p("v")], undefined, {
    author: "Me",
    trackChanges: true,
  });
  selectCells(editor, "a1");
  for (const command of [
    splitTable,
    insertCells("right"),
    insertCells("down"),
    deleteCells("left"),
    deleteCells("up"),
    splitCells({ rows: 2, columns: 2 }),
    tableToText(),
    sort({ keys: [{ field: 0, type: "text" }] }),
    drawTableLine([2], "row"),
    eraseTableLine(2, "right"),
  ])
    refused(editor, command);
  select(editor, "tu", "v");
  refused(editor, textToTable());
});

// ---- Two people at once ----------------------------------------------------------------------------

/** Two editors on one document, and what is agreed between them. */
function pair(blocks: NodeJSON[]) {
  const a = editorOf(blocks, undefined, { plugins: [collab({ clientID: 1 })] });
  const b = editorOf(blocks, undefined, { plugins: [collab({ clientID: 2 })] });
  const log: { json: unknown; client: number }[] = [];
  const read = new Map([
    [a, 0],
    [b, 0],
  ]);
  const receive = (editor: Editor) => {
    const news = log.slice(read.get(editor));
    read.set(editor, log.length);
    if (!news.length) return;
    editor.dispatch(
      receiveTransaction(
        editor.state,
        news.map((s) => Step.fromJSON(editor.state.schema, s.json as never)),
        news.map((s) => s.client),
      ),
    );
  };
  const send = (editor: Editor) => {
    receive(editor);
    const sent = sendableSteps(editor.state);
    // As it goes over the wire: nothing but JSON.
    for (const step of sent?.steps ?? [])
      log.push({ json: JSON.parse(JSON.stringify(step.toJSON())), client: editor === a ? 1 : 2 });
    receive(editor);
  };
  const sync = (first: Editor) => {
    send(first);
    send(first === a ? b : a);
    receive(first);
    expect(a.state.doc.toJSON()).toEqual(b.state.doc.toJSON());
  };
  return { a, b, sync };
}
const type = (editor: Editor, where: string, text: string) => {
  editor.select(find(editor, where) + 1);
  editor.commands.insertText(text);
};

const COMMANDS: [string, (editor: Editor) => void, Command][] = [
  ["sort", (e) => select(e, "b2"), sort({ keys: [{ field: 0, type: "text", descending: true }] })],
  ["split table", (e) => select(e, "b2"), splitTable],
  ["table to text", (e) => select(e, "b2"), tableToText()],
  ["insert cells right", (e) => selectCells(e, "b2"), insertCells("right")],
  ["insert cells down", (e) => selectCells(e, "a2", "b2"), insertCells("down")],
  ["split cells", (e) => select(e, "b2"), splitCells({ rows: 2, columns: 2 })],
  ["merge cells", (e) => selectCells(e, "b2", "c3"), mergeCells],
  ["insert column", (e) => select(e, "b2"), insertColumn(1)],
  ["autofit", (e) => select(e, "b2"), autoFitTable("window")],
  ["rub out", () => undefined, (state, dispatch) => eraseTableLine(2, "right")(state, dispatch)],
];

describe("someone types in a cell while the table is changed", () => {
  describe.each([["the change first"], ["the typing first"]])("%s", (order) => {
    it.each(COMMANDS)(
      "%s keeps the text in its cell, and undo takes back only it",
      (_, place, command) => {
        const { a, b, sync } = pair([p("x"), square(), p("y")]);
        const alone = editorOf([p("x"), square(), p("y")]);
        if (_ === "rub out") {
          // By position: the paragraph before is 3 long.
          command = eraseTableLine(find(a, "a1") - 2, "right");
        }
        place(alone);
        expect(alone.run(command)).toBe(true);
        const want = JSON.stringify(shape(alone));
        place(a);
        expect(a.run(command)).toBe(true);
        type(b, "b2", "Z");
        type(b, "c3", "W");
        sync(order === "the change first" ? a : b);
        expect(JSON.stringify(shape(a))).toBe(want.replace("b2", "bZ2").replace("c3", "cW3"));
        undo(a);
        sync(a);
        expect(shape(a)).toEqual(["x", ["a1 b1 c1", "a2 bZ2 c2", "a3 b3 cW3"], "y"]);
        a.commands.redo?.();
        sync(a);
        expect(JSON.stringify(shape(a))).toBe(want.replace("b2", "bZ2").replace("c3", "cW3"));
        // The other's undo takes their letters out where they are now.
        undo(b);
        undo(b);
        sync(b);
        expect(JSON.stringify(shape(b))).toBe(want);
      },
    );
  });

  it("text made a table, and a table moved", () => {
    for (const first of ["a", "b"] as const) {
      const text = pair([p("one\ttwo"), p("three\tfour"), p()]);
      select(text.a, "onetwo", "threefour");
      expect(text.a.run(textToTable())).toBe(true);
      type(text.b, "threefour", "Z");
      text.sync(text[first]);
      expect(shape(text.a)).toEqual([["one two", "tZhree four"], ""]);
      undo(text.a);
      text.sync(text.a);
      expect(shape(text.a)).toEqual(["one→two", "tZhree→four", ""]);

      const moved = pair([p("x"), square(), p("y"), p("z")]);
      const size = moved.a.state.doc.child(1).nodeSize;
      expect(moved.a.run(moveBlocks(3, 3 + size, 6 + size))).toBe(true);
      type(moved.b, "b2", "Z");
      type(moved.b, "y", "W");
      moved.sync(moved[first]);
      expect(shape(moved.a)).toEqual(["x", "yW", ["a1 b1 c1", "a2 bZ2 c2", "a3 b3 c3"], "z"]);
      undo(moved.a);
      moved.sync(moved.a);
      expect(shape(moved.a)).toEqual(["x", ["a1 b1 c1", "a2 bZ2 c2", "a3 b3 c3"], "yW", "z"]);
    }
  });
});

describe("someone changes the table's rows while it is changed", () => {
  it("one of the two stays whole, never half of each", () => {
    for (const first of ["a", "b"] as const) {
      const { a, b, sync } = pair([square(), p("y")]);
      select(a, "b2");
      a.run(sort({ keys: [{ field: 0, type: "text", descending: true }] }));
      select(b, "b2");
      b.run(deleteRows);
      sync(first === "a" ? a : b);
      const rows = rowsOf(a);
      const texts = rows.join(" ").split(" ");
      // No row twice, none lost but the one deleted, if that was.
      expect(new Set(texts).size).toBe(texts.length);
      for (const row of rows) expect(["a1 b1 c1", "a2 b2 c2", "a3 b3 c3"]).toContain(row);
      expect(rows.length).toBeGreaterThanOrEqual(2);
    }
  });

  it("an undo that would take someone's text with a new cell is left out whole", () => {
    const { a, b, sync } = pair([square(), p("y")]);
    selectCells(a, "b2");
    a.run(insertCells("right"));
    sync(a);
    // In the new empty cell.
    const grid = gridOf(b.state.doc.child(0), 0);
    b.select((grid.find((c) => c.row === 1 && c.column === 1)?.pos ?? 0) + 2);
    b.commands.insertText("mine");
    sync(b);
    undo(a);
    sync(a);
    expect(rowsOf(a)).toEqual(["a1 b1 c1", "a2 mine b2 c2", "a3 b3 c3"]);
  });
});

describe("any change against any typing", () => {
  /** A small generator of the same numbers each time. */
  const random = (seed: number) => () => {
    seed = (seed * 1103515245 + 12345) & 0x7fffffff;
    return seed / 0x7fffffff;
  };
  it("both editors agree, and no letter is lost or doubled", () => {
    for (let seed = 1; seed <= 150; seed++) {
      const next = random(seed);
      const pick = <T>(list: readonly T[]): T => list[Math.floor(next() * list.length)] as T;
      const words = ["a", "b", "", "a", "7", "7", ""];
      const rows = Array.from({ length: 2 + Math.floor(next() * 3) }, () =>
        Array.from({ length: 3 }, () => pick(words)),
      );
      const { a, b, sync } = pair([p("x"), table(rows, GRID), p("y")]);
      const cellAt = (editor: Editor) => {
        const block = editor.state.doc.content.content.findIndex((n) => n.type.name === "table");
        if (block < 0) return null;
        let pos = 0;
        for (let i = 0; i < block; i++) pos += editor.state.doc.child(i).nodeSize;
        return pick(gridOf(editor.state.doc.child(block), pos)).pos;
      };
      const change = (editor: Editor) => {
        const at = cellAt(editor);
        if (at === null) return;
        editor.dispatch(editor.state.tr.setSelection(CellSelection.create(editor.state.doc, at)));
        editor.run(
          pick([
            sort({ keys: [{ field: 0, type: "text", descending: next() < 0.5 }] }),
            splitTable,
            tableToText({ separator: pick(["\t", ";", "\n"]) }),
            insertCells(pick(["right", "down"] as const)),
            splitCells({ rows: pick([1, 2]), columns: pick([1, 2, 3]) }),
            insertColumn(1),
            splitCell,
            eraseTableLine(at, "right"),
          ]),
        );
      };
      const letters = [...rows.flat().join("")].sort().join("");
      const all = (editor: Editor) =>
        [...editor.state.doc.textBetween(0, editor.state.doc.content.size, "", "")]
          .filter((c) => /[a-z\d]/i.test(c) && c !== "x" && c !== "y")
          .sort()
          .join("");
      for (let round = 0; round < 3; round++) {
        change(a);
        const letter = "ZWQ"[round] as string;
        const at = cellAt(b);
        if (at !== null) {
          b.select(at + 2);
          b.commands.insertText(letter);
        }
        if (next() < 0.3) change(b);
        sync(pick([a, b]));
        parseContent(a.state.doc.toJSON());
        if (next() < 0.4) {
          undo(pick([a, a, b]));
          sync(pick([a, b]));
          parseContent(a.state.doc.toJSON());
        }
      }
      const got = all(a);
      expect(got.replace(/[ZWQ]/g, ""), `seed ${seed}`).toBe(letters);
      for (const letter of "ZWQ")
        expect(got.split(letter).length, `seed ${seed}`).toBeLessThanOrEqual(2);
    }
  });
});
