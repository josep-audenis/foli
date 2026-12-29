import { describe, expect, it } from "vitest";
import type { NodeJSON } from "../model/index.js";
import { createDocument, type FoliDocument, SCHEMA_VERSION } from "../v3/document.js";
import { createEditor } from "./editor.js";
import { fieldsIn } from "./fields.js";
import {
  formulaAt,
  formulaResult,
  insertFormula,
  proposedFormula,
  updateFields,
} from "./fieldupdate.js";
import { cellValue, formatFormulaValue, numberStyle } from "./formula.js";

/** Formulas (53.5). The figures are Word 16's, on a computer set to Spanish (Spain). */
const es = numberStyle("es-ES");

const text = (value: string): NodeJSON => ({ type: "text", text: value });
/** A cell's text; `=…` is a formula field that shows `?`. */
const inline = (value: string): NodeJSON[] => {
  if (!value) return [];
  if (!value.startsWith("=")) return [text(value)];
  return [
    { type: "fieldStart" },
    { type: "fieldCode", attrs: { text: ` ${value} ` } },
    { type: "fieldSeparator" },
    text("?"),
    { type: "fieldEnd" },
  ];
};
const paragraph = (value: string): NodeJSON => ({ type: "paragraph", content: inline(value) });
type Cell = string | { attrs?: Record<string, unknown>; is: string };
const table = (rows: Cell[][]): NodeJSON => ({
  type: "table",
  content: rows.map((row) => ({
    type: "tableRow",
    content: row.map((cell) => ({
      type: "tableCell",
      ...(typeof cell === "string" ? {} : { attrs: cell.attrs ?? {} }),
      content: (typeof cell === "string" ? cell : cell.is).split("¶").map(paragraph),
    })),
  })),
});
const editorOf = (rows: Cell[][], lang = "es-ES") => {
  const document: FoliDocument = {
    ...createDocument(),
    schemaVersion: SCHEMA_VERSION,
    defaults: { run: [{ type: "lang", attrs: { value: lang } }] },
    content: { type: "doc", content: [table(rows), paragraph("")] },
  };
  return createEditor({ document });
};
/** What the formulas of `rows` show once updated, in order, and what was not worked out. */
const updated = (rows: Cell[][], lang?: string) => {
  const editor = editorOf(rows, lang);
  const report = updateFields(editor);
  return {
    results: fieldsIn(editor.state.doc).map((f) => f.result),
    skipped: report.skipped.map((s) => s.detail),
    editor,
  };
};
const one = (formula: string, rows: Cell[][] = []) => updated([...rows, [`=${formula}`]]).results;

describe("a cell's number", () => {
  it.each([
    ["5", "5"],
    ["-3", "-3"],
    ["(3)", "(3)"],
    ["(3,5)", "(3,5)"],
    ["1.234,5", "1.234,5"],
    ["1,234.5", "6,234"],
    ["2.5", "7"],
    ["2,50", "2,5"],
    ["5%", "0,05"],
    ["3 kg", "3"],
    ["kg 4", "4"],
    ["$7,50", "7,5"],
    ["7 €", "7,00 €"],
    ["7,5 €", "7,50 €"],
    ["12/3", "4"],
    ["8-2", "6"],
    ["2+2", "4"],
    ["- 4", "-4"],
    ["9 8", "17"],
    ["2024 sales 10", "2034"],
    ["3a4", "3"],
    ["1.000.000", "1.000.000"],
    ["0,005", "0,005"],
    ["-5 €", "(5,00 €)"],
    ["(5 €)", "(5,00 €)"],
    ["=2+3", "5"],
    ["10:30", "40"],
    ["1/2/2020", "0,0"],
    ["1,2,3", "1,5"],
    ["x-3", "-3"],
    ["−3", "3"],
    ["2*3", "6"],
    ["(2)(3)", "(5)"],
    ["n.º 5.", "5"],
  ])("%s is %s", (value, shown) => {
    const found = cellValue(value, es);
    expect(found && formatFormulaValue(found, es)).toBe(shown);
  });

  it.each(["abc", "", "A1", "1e3", "+6", "5-", "€ 8"])("%s is none", (value) => {
    expect(cellValue(value, es)).toBeNull();
  });
});

describe("a formula alone", () => {
  it.each([
    ["(5)+1", "(4)"],
    ["(2+3)", "5"],
    ["1,2345/3", "0,4115"],
    ["1.000+1", "1.001"],
    ["1.000*2,5", "2.500"],
    ["5 €+1", "6,00 €"],
    ["100%", "1"],
    ["1/3*1,0000", "0,3333"],
    ["10/3", "3,33"],
    ["-1/3", "-0,33"],
    ["0/5", "0,0"],
    ["2--1", "3"],
    ["2^3^2", "512"],
    ["-2^2", "4"],
    ["2^0,5", "1,4"],
    ["0,1+0,2", "0,3"],
    ["ROUND(1/3;4)", "0,3333"],
    ["ROUND(1,005;2)", "1,01"],
    ["ROUND(-2,5;0)", "-3"],
    ["ROUND(1234;-2)", "1200"],
    ["INT(7/2)", "3"],
    ["INT(-2,5)", "-2"],
    ["MOD(-7;3)", "-1"],
    ["MOD(7,5;2)", "1,5"],
    ["ABS(-1,5)", "1,5"],
    ["SIGN(-4)", "-1"],
    ["IF(1<>2;1;0)", "1"],
    ["AND(1;0)", "0"],
    ["OR(1;0)", "1"],
    ["NOT(5)", "0"],
    ["TRUE", "1"],
    ["1<2<3", "1"],
    ["SUM (1;2)", "3"],
    ["average(1;2)", "1,5"],
    ["MIN(5;-2)", "-2"],
    ["PRODUCT(2;3)", "6"],
    ["DEFINED(xx)", "0"],
    ["1E+3", "1000"],
    ["12345678901234567", "12345678901235000"],
    ["9^20", "12157665459057000000"],
    ['1234,5 \\# "#.##0,00"', "1.234,50"],
    ['-1234,5 \\# "#.##0,00 €;(#.##0,00 €)"', "(1.234,50 €)"],
    ['1234,5 \\# "0%"', "1235%"],
    ["12 \\* ROMAN", "XII"],
  ])("=%s is %s", (formula, shown) => {
    expect(one(formula)).toEqual([shown]);
  });

  it.each([
    ["1/0", "zero-divide"],
    ["MOD(5;0)", "zero-divide"],
    ["1+", "syntax"],
    ["+5", "syntax"],
    ["1 2", "syntax"],
    ["FOO(1)", "syntax"],
    ["SUM()", "syntax"],
    ["SUM(1;;2)", "syntax"],
    ["1;2", "syntax"],
    ["IF(1;2)", "syntax"],
    ["1.5+1", "syntax"],
    ["$5+1", "syntax"],
    ["A1:B2", "syntax"],
    ["SUM(R1C1)", "syntax"],
    ["Z9", "no-cell"],
    ["constructor", "syntax"],
    ["9^9^9^9", "size"],
  ])("=%s keeps its result: %s", (formula, problem) => {
    const { results, skipped } = updated([[`=${formula}`]]);
    expect(results).toEqual(["?"]);
    expect(skipped).toEqual([problem]);
  });
});

it("a formula nested deep or without end is stopped", () => {
  const nested = `${"(".repeat(500)}1+1${")".repeat(500)}`;
  expect(updated([[`=${nested}`], [`=${"1+".repeat(3000)}1`]]).skipped).toEqual(["size", "size"]);
});

describe("a formula in a table", () => {
  const above =
    (...values: string[]) =>
    (formula: string) =>
      updated([...values.map((v) => [v]), [`=${formula}`]]).results.at(-1);

  it.each([
    [["1", "4", "10", "(3)"], "SUM(ABOVE)", "12"],
    // What stands next to the formula counts, text and gaps as nothing; then numbers go on.
    [["2", "5", "20", "x"], "COUNT(ABOVE)", "4"],
    [["3", "6", "", ""], "SUM(ABOVE)", "9"],
    [["3", "6", "", ""], "MIN(ABOVE)", "0"],
    [["1", "", "2"], "SUM(ABOVE)", "2"],
    [["1", "abc", "2"], "COUNT(ABOVE)", "1"],
    [["Year 2024", "1", "2"], "SUM(ABOVE)", "3"],
    [["Q1 2024", "1", "2"], "SUM(ABOVE)", "3"],
    [["2024", "1", "2"], "SUM(ABOVE)", "2027"],
    [["(5)", "10"], "SUM(ABOVE)", "10"],
    [["10", "(5)"], "SUM(ABOVE)", "5"],
    [["N", "1", "2"], "AVERAGE(ABOVE)", "1,5"],
    [["1", "2"], "SUM(A1:A2)/A2", "1,5"],
    [["2,55", "3"], "A1/A2", "0,85"],
    [["1.250,5", "3"], "A1*A2", "3.751,5"],
    [["5%", "10%"], "A1+A2", "0,15"],
    [["5 €", "7,5 €", "1.234,00 €"], "SUM(ABOVE)", "1.246,50 €"],
    [["1000", "2000"], 'SUM(ABOVE) \\# "#.##0,00 €"', "3.000,00 €"],
  ])("%j =%s is %s", (values, formula, shown) => {
    expect(above(...values)(formula)).toBe(shown);
  });

  it("reads cells, ranges, columns, rows and sides", () => {
    const rows = [
      ["", "", "3"],
      ["4", "5", ""],
      ["10", "20", ""],
      ["(3)", "x", ""],
    ];
    const at = (formula: string) => updated([...rows, ["", "", `=${formula}`]]).results[0];
    expect(at("SUM(A1:B2)")).toBe("9");
    expect(at("SUM(A1;B2;C2)")).toBe("5");
    expect(at("SUM(A:A)")).toBe("11");
    expect(at("SUM(1:2)")).toBe("12");
    expect(at("SUM(A1:A9)")).toBe("11");
    expect(at("SUM(Z9)")).toBe("0");
    expect(at("COUNT(A1:C4)")).toBe("6");
    expect(at("AVERAGE(A1:C4)")).toBe("6,5");
    expect(at("MIN(A1:C4)")).toBe("(3)");
    expect(at("MAX(A1:B3)")).toBe("20");
    expect(updated([["2", "3", "4", "=SUM(LEFT)"]]).results).toEqual(["9"]);
    expect(updated([["2", "", "4", "=COUNT(LEFT)"]]).results).toEqual(["1"]);
    expect(updated([["=SUM(RIGHT)", "2", "3"]]).results).toEqual(["5"]);
    expect(updated([["=SUM(BELOW)"], ["2"], ["3"]]).results).toEqual(["5"]);
  });

  it("counts above by the grid where cells are merged, as Word does", () => {
    const wide = (is: string): Cell => ({ attrs: { gridSpan: 2 }, is });
    const last = (first: Cell[], second: Cell[]) =>
      updated([first, second, ["=SUM(ABOVE)", "=SUM(ABOVE)", "=SUM(ABOVE)"]]).results;
    expect(last([wide("1¶2"), "3"], ["4", "5", "6"])).toEqual(["4", "5", "9"]);
    expect(last(["1", "2", "3"], [wide("4¶5"), "6"])).toEqual(["10", "11", "9"]);
    const down: Cell = { attrs: { vMerge: "restart" }, is: "1¶4" };
    const covered: Cell = { attrs: { vMerge: "continue" }, is: "" };
    expect(last([down, "2", "3"], [covered, "5", "6"])).toEqual(["0", "7", "9"]);
  });

  it("works out first what a formula reads, wherever it stands", () => {
    expect(
      updated([
        ["=B1+1", "=B2*2"],
        ["", "=SUM(4;1)"],
      ]).results,
    ).toEqual(["11", "10", "5"]);
  });

  it("leaves a formula that reads itself as it is, and reports it, the rest worked out", () => {
    const own = updated([["1"], ["=SUM(A1:A2)"], ["=A1+1"]]);
    expect(own.results).toEqual(["?", "2"]);
    expect(own.skipped).toEqual(["circular"]);
    const circle = updated([
      ["1", "=A2"],
      ["=B1+1", "=A1+5"],
    ]);
    expect(circle.results).toEqual(["?", "?", "6"]);
    expect(circle.skipped).toEqual(["circular", "circular"]);
  });

  it("reads numbers in its text's language", () => {
    expect(updated([["1,234.5"], ["2.5"], ["=SUM(ABOVE)"]], "en-US").results).toEqual(["1,237"]);
    expect(updated([["$5"], ["$1.50"], ["=SUM(A1,A2)"]], "en-US").results).toEqual(["$6.50"]);
    expect(updated([["1\u00a0234,5"], ["=SUM(ABOVE)"]], "fr-FR").results).toEqual(["1\u00a0234,5"]);
  });

  it("keeps the digits of a figure with many places: never 0 for a sum there is", () => {
    // As Word: fourteen digits.
    const sum = (...cells: string[]) => updated([...cells.map((c) => [c]), ["=SUM(ABOVE)"]]);
    expect(sum("12345,3", "0,30000000000000004").results).toEqual(["12345,6"]);
    expect(sum("1234567,5", "0,123456789012345").results).toEqual(["1234567,6234568"]);
    expect(sum("0,123456789012345", "0").results).toEqual(["0,12345678901235"]);
    expect(updated([["=ROUND(12,5;20)"], ["=ROUND(2/3;13)"], ["=ROUND(-2,5;0)"]]).results).toEqual([
      "12,5",
      "0,6666666666667",
      "-3",
    ]);
  });

  it("takes a typed space between figures for two numbers, as Word", () => {
    expect(updated([["1 234,50"], ["1 000"], ["=SUM(ABOVE)"]], "fr-FR").results).toEqual(["236,5"]);
  });

  it("works out formulas that each read the next, however many", () => {
    const next = Array.from({ length: 3000 }, (_, i) => [i < 2999 ? `=A${i + 2}+1` : "1"]);
    const chain = updated(next);
    expect(chain.skipped).toEqual([]);
    expect(chain.results[0]).toBe("3000");
    const below = updated([...Array.from({ length: 400 }, () => ["=SUM(BELOW)"]), ["1"]]);
    expect(below.skipped).toEqual([]);
    expect(below.results.slice(-3)).toEqual(["4", "2", "1"]);
    const ring = updated([["=A2"], ["=A3"], ["=A1"], ["=A1+2"]]);
    expect(ring.skipped).toEqual(["circular", "circular", "circular"]);
  }, 20_000);

  it("reads a cell once, however long and however often it is asked for", () => {
    const long = "1 ".repeat(2000);
    const rows = Array.from({ length: 60 }, () => [long, "x"]);
    const formula = `=SUM(${Array.from({ length: 200 }, () => "A:A").join(";")})`;
    const start = performance.now();
    expect(updated([...rows, ["x", formula]]).results).toEqual([String(60 * 2000 * 200)]);
    expect(performance.now() - start).toBeLessThan(5000);
  });

  it("does not take long over a long table of formulas, and stops one that reads too much", () => {
    const rows = Array.from({ length: 600 }, (_, i) => [String(i), "=SUM(A1:A600)"]);
    const { results } = updated(rows);
    expect(results.every((r) => r === "179700")).toBe(true);
    const many = Array.from({ length: 1500 }, () => ["1", "=SUM(A1:A1500)"]);
    expect(updated(many).skipped).toContain("size");
  });
});

describe("the Formula command", () => {
  const at = (editor: ReturnType<typeof editorOf>, value: string) => {
    let pos = -1;
    editor.state.doc.descendants((node, p) => {
      if (node.isTextblock && node.textContent === value) pos = p + 1;
    });
    editor.select(pos);
  };

  it("does not take one that reads the cell it goes in", () => {
    const editor = editorOf([["5"], ["7"]]);
    at(editor, "7");
    expect(formulaResult(editor.state, "=SUM(A1:A2)")).toEqual({ error: "circular" });
    expect(editor.run(insertFormula("=A2"))).toBe(false);
    expect(formulaResult(editor.state, "=SUM(ABOVE)")).toEqual({ text: "5" });
  });

  it("offers the numbers above, else to the left", () => {
    const editor = editorOf([
      ["1", "2", ""],
      ["3", "4", "5"],
      ["", "x", "y"],
    ]);
    const blank = (index: number) => {
      const found: number[] = [];
      editor.state.doc.descendants((node, pos) => {
        if (node.isTextblock && !node.content.size) found.push(pos + 1);
      });
      editor.select(found[index] as number);
    };
    blank(0);
    expect(proposedFormula(editor.state)).toBe("=SUM(LEFT)");
    blank(1);
    expect(proposedFormula(editor.state)).toBe("=SUM(ABOVE)");
    blank(2);
    expect(proposedFormula(editor.state)).toBe("=");
  });

  it("puts a formula in, changes it in place, and refuses one without a result", () => {
    const editor = editorOf([["1,5"], ["2"], ["-"]]);
    at(editor, "-");
    expect(editor.run(insertFormula("=SUM(ABOVE", ""))).toBe(false);
    expect(editor.run(insertFormula('=1 \\* "x"', ""))).toBe(false);
    expect(formulaResult(editor.state, "=1/0")).toEqual({ error: "zero-divide" });
    expect(editor.run(insertFormula("=SUM(ABOVE)", "0,00"))).toBe(true);
    const [field] = fieldsIn(editor.state.doc);
    expect(field?.instruction).toBe('=SUM(ABOVE) \\# "0,00"');
    expect(field?.result).toBe("3,50");
    editor.select((field?.resultFrom ?? 0) + 1);
    expect(formulaAt(editor.state)).toEqual({ formula: "=SUM(ABOVE)", format: "0,00" });
    expect(editor.run(insertFormula("=MAX(ABOVE)"))).toBe(true);
    expect(fieldsIn(editor.state.doc).map((f) => f.result)).toEqual(["2"]);
    editor.commands.undo?.();
    expect(fieldsIn(editor.state.doc).map((f) => f.result)).toEqual(["3,50"]);
  });

  it("keeps the switches the dialog does not show", () => {
    const editor = editorOf([['=2+2 \\# "0" \\* ROMAN'], ["-"]]);
    updateFields(editor);
    const [field] = fieldsIn(editor.state.doc);
    expect(field?.result).toBe("IV");
    editor.select((field?.resultFrom ?? 0) + 1);
    expect(formulaAt(editor.state)).toEqual({ formula: "=2+2", format: "0" });
    expect(formulaResult(editor.state, "=6+3")).toEqual({ text: "IX" });
    expect(editor.run(insertFormula("=2+3"))).toBe(true);
    expect(fieldsIn(editor.state.doc)[0]).toMatchObject({
      instruction: "=2+3 \\* ROMAN",
      result: "V",
    });
  });
});
