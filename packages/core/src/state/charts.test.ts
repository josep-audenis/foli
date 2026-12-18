import { describe, expect, it } from "vitest";
import type { NodeJSON } from "../model/index.js";
import type { FoliDocument } from "../v3/document.js";
import { createDocument, parseDocument, schemaVersionOf } from "../v3/document.js";
import { chartData, chartDataProblem, setChartData, setChartTitle } from "./charts.js";
import { createEditor, type Editor } from "./editor.js";
import { undo } from "./history.js";
import { NodeSelection } from "./selection.js";
import { setTrackChanges } from "./track.js";

type Json = Record<string, unknown>;

/** Word's default column chart: three series over four categories, its data in a workbook. */
const column: Json = {
  type: "column",
  grouping: "clustered",
  title: { text: "Sales by quarter", size: 1400 },
  categories: ["Category 1", "Category 2", "Category 3", "Category 4"],
  series: [
    { name: "Series 1", values: [4.3, 2.5, 3.5, 4.5], color: "156082" },
    { name: "Series 2", values: [2.4, 4.4, 1.8, 2.8], color: "E97132" },
    { name: "Series 3", values: [2, 2, 3, 5], color: "196B24" },
  ],
  data: "workbook",
  format: "General",
};

const graphic = (chart: Json): NodeJSON => ({
  type: "graphic",
  attrs: { kind: "chart", width: 5_486_400, height: 3_200_400, chart, ext: "<w:drawing/>" },
});

function editorWith(chart: Json): Editor {
  const doc: FoliDocument = {
    ...createDocument(),
    schemaVersion: 18,
    content: {
      type: "doc",
      content: [{ type: "paragraph", content: [{ type: "text", text: "a" }, graphic(chart)] }],
    },
  } as FoliDocument;
  return createEditor({ document: doc });
}
/** The chart's position in `editorWith`'s document. */
const AT = 2;
const chartOf = (editor: Editor) => editor.state.doc.nodeAt(AT)?.attrs.chart as Json;
const dataOf = (editor: Editor) => {
  const node = editor.state.doc.nodeAt(AT);
  if (!node) throw new Error("no chart");
  return chartData(node);
};
const run = (editor: Editor, command: ReturnType<typeof setChartData>) =>
  command(editor.state, (tr) => editor.dispatch(tr));

describe("chartData (45.2)", () => {
  it("gives the categories by the series, the format and the title", () => {
    expect(dataOf(editorWith(column))).toEqual({
      categories: ["Category 1", "Category 2", "Category 3", "Category 4"],
      series: [
        { name: "Series 1", values: [4.3, 2.5, 3.5, 4.5] },
        { name: "Series 2", values: [2.4, 4.4, 1.8, 2.8] },
        { name: "Series 3", values: [2, 2, 3, 5] },
      ],
      format: "General",
      title: "Sales by quarter",
      autoTitle: false,
      scatter: false,
      numericCategories: false,
    });
  });

  it("says why a chart is not edited", () => {
    expect(dataOf(editorWith({ ...column, data: "linked" }))?.locked).toBe("linked");
    expect(dataOf(editorWith({ ...column, data: "cache" }))?.locked).toBe("cache");
    expect(dataOf(editorWith({ ...column, data: "ranges" }))?.locked).toBe("ranges");
    const { data: _data, ...imported } = column;
    expect(dataOf(editorWith(imported))?.locked).toBe("imported");
    expect(dataOf(editorWith({ type: "other", series: [], data: "workbook" }))?.locked).toBe(
      "kind",
    );
  });

  it("gives a scatter's x values as its categories", () => {
    const scatter = {
      type: "scatter",
      series: [{ name: "Y-Values", values: [2.7, 3.2, 0.8], x: [0.7, 1.8, 2.6] }],
      data: "workbook",
    };
    const data = dataOf(editorWith(scatter));
    expect(data?.categories).toEqual(["0.7", "1.8", "2.6"]);
    expect(data?.scatter).toBe(true);
  });
});

describe("setChartData (45.2)", () => {
  it("changes a value, a category, a series' name; one undo step; untracked", () => {
    const editor = editorWith(column);
    setTrackChanges(true)(editor.state, (tr) => editor.dispatch(tr));
    const data = dataOf(editor);
    if (!data) throw new Error("no data");
    const next = {
      categories: ["Q1", ...data.categories.slice(1)],
      series: data.series.map((s, i) =>
        i === 0 ? { name: "North", values: [9, ...s.values.slice(1)] } : s,
      ),
    };
    expect(run(editor, setChartData(AT, next))).toBe(true);
    const chart = chartOf(editor);
    expect(chart.categories).toEqual(["Q1", "Category 2", "Category 3", "Category 4"]);
    expect((chart.series as Json[])[0]).toEqual({
      name: "North",
      values: [9, 2.5, 3.5, 4.5],
      color: "156082",
    });
    // Untracked: no change marks on the graphic.
    expect(editor.state.doc.nodeAt(AT)?.marks.length).toBe(0);
    undo(editor.state, (tr) => editor.dispatch(tr));
    expect(chartOf(editor)).toEqual(column);
  });

  it("adds and removes rows and series; a new series takes the next accent", () => {
    const editor = editorWith(column);
    const next = {
      categories: ["A", "B", "C", "D", "E"],
      series: [
        { name: "Series 1", values: [1, 2, 3, 4, 5] },
        { name: "Series 2", values: [1] },
        { name: "Series 3", values: [] },
        { name: "Series 4", values: [5, 4, 3, 2, 1] },
      ],
    };
    expect(run(editor, setChartData(AT, next))).toBe(true);
    const series = chartOf(editor).series as Json[];
    expect(series[1]?.values).toEqual([1, null, null, null, null]);
    expect(series[3]).toEqual({ name: "Series 4", values: [5, 4, 3, 2, 1], color: "0F9ED5" });
    expect(
      run(editor, setChartData(AT, { categories: ["A"], series: [{ name: "Only", values: [1] }] })),
    ).toBe(true);
    expect((chartOf(editor).series as Json[]).length).toBe(1);
  });

  it("refuses what Word's table cannot hold, and a chart Foli does not edit", () => {
    const editor = editorWith(column);
    const node = editor.state.doc.nodeAt(AT);
    if (!node) throw new Error("no chart");
    const s = (name: string) => ({ name, values: [1] });
    expect(chartDataProblem(node, { categories: [], series: [s("a")] })).toMatch(/category/);
    expect(chartDataProblem(node, { categories: ["x"], series: [] })).toMatch(/series/);
    expect(chartDataProblem(node, { categories: ["x"], series: [s(" ")] })).toMatch(/name/);
    expect(chartDataProblem(node, { categories: ["x"], series: [s("A"), s("a")] })).toMatch(
      /two series/,
    );
    expect(chartDataProblem(node, { categories: ["x"], series: [s("a\nb")] })).toMatch(/one line/);
    expect(
      chartDataProblem(node, { categories: ["x"], series: [{ name: "a", values: [1, 2] }] }),
    ).toMatch(/more values/);
    expect(
      chartDataProblem(node, {
        categories: ["x"],
        series: [{ name: "a", values: [Number.NaN] }],
      }),
    ).toMatch(/finite/);
    expect(
      chartDataProblem(node, {
        categories: Array.from({ length: 4097 }, () => "c"),
        series: [s("a")],
      }),
    ).toMatch(/4096/);
    expect(
      chartDataProblem(node, {
        categories: Array.from({ length: 4000 }, () => "c"),
        series: Array.from({ length: 9 }, (_, i) => ({ name: `s${i}`, values: [] })),
      }),
    ).toMatch(/32768/);
    const linked = editorWith({ ...column, data: "linked" });
    expect(run(linked, setChartData(AT, { categories: ["x"], series: [s("a")] }))).toBe(false);
    const pie = editorWith({
      type: "pie",
      categories: ["a", "b"],
      series: [{ name: "Sales", values: [1, 2], colors: ["156082", "E97132"] }],
      data: "workbook",
    });
    const pieNode = pie.state.doc.nodeAt(AT);
    if (!pieNode) throw new Error("no chart");
    expect(chartDataProblem(pieNode, { categories: ["a"], series: [s("a"), s("b")] })).toMatch(
      /pie/,
    );
  });

  it("gives a pie's new slice the next accent, and keeps one color for all", () => {
    const pie = editorWith({
      type: "pie",
      categories: ["a", "b"],
      series: [{ name: "Sales", values: [1, 2], colors: ["156082", "E97132"] }],
      data: "workbook",
      title: { text: "Sales", auto: true },
    });
    run(
      pie,
      setChartData(AT, {
        categories: ["a", "b", "c"],
        series: [{ name: "Rent", values: [1, 2, 3] }],
      }),
    );
    const chart = chartOf(pie);
    expect((chart.series as Json[])[0]?.colors).toEqual(["156082", "E97132", "196B24"]);
    // Word's own title follows the only series' name.
    expect(chart.title).toEqual({ text: "Rent", auto: true });
  });

  it("reads a scatter's categories as its x values", () => {
    const editor = editorWith({
      type: "scatter",
      series: [{ name: "Y", values: [1, 2], x: [1, 2] }],
      data: "workbook",
    });
    const node = editor.state.doc.nodeAt(AT);
    if (!node) throw new Error("no chart");
    expect(
      chartDataProblem(node, { categories: ["a"], series: [{ name: "Y", values: [1] }] }),
    ).toMatch(/numbers/);
    run(
      editor,
      setChartData(AT, {
        categories: ["0.5", "", "3"],
        series: [{ name: "Y", values: [1, 2, 3] }],
      }),
    );
    expect((chartOf(editor).series as Json[])[0]?.x).toEqual([0.5, null, 3]);
  });

  it("reads dates as the text shown, a number or yyyy-mm-dd, shown in their format", () => {
    const editor = editorWith({
      type: "area",
      categories: ["5/1/2002", "6/1/2002"],
      categoryValues: [37377, 37408],
      categoryFormat: "m/d/yyyy",
      series: [{ name: "Series 1", values: [32, 32] }],
      data: "workbook",
    });
    expect(dataOf(editor)?.numericCategories).toBe(true);
    const node = editor.state.doc.nodeAt(AT);
    if (!node) throw new Error("no chart");
    expect(
      chartDataProblem(node, { categories: ["May"], series: [{ name: "S", values: [] }] }),
    ).toMatch(/dates/);
    run(
      editor,
      setChartData(AT, {
        categories: ["5/1/2002", "2002-07-01", "37500"],
        series: [{ name: "Series 1", values: [1, 2, 3] }],
      }),
    );
    const chart = chartOf(editor);
    expect(chart.categoryValues).toEqual([37377, 37438, 37500]);
    expect(chart.categories).toEqual(["5/1/2002", "7/1/2002", "9/1/2002"]);
  });
});

describe("setChartData's checks are core's (45.2 review)", () => {
  const many = (categories: number, series: number) => ({
    categories: Array.from({ length: categories }, (_, i) => String(i)),
    series: Array.from({ length: series }, (_, i) => ({ name: `s${i}`, values: [] })),
  });
  const nodeOf = (editor: Editor) => {
    const node = editor.state.doc.nodeAt(AT);
    if (!node) throw new Error("no chart");
    return node;
  };

  it("counts numeric categories' numbers and a doughnut's colors as the check does", () => {
    const dates = editorWith({
      type: "column",
      categories: ["1"],
      categoryValues: [1],
      categoryFormat: "General",
      series: [{ name: "a", values: [1] }],
      data: "workbook",
    });
    expect(chartDataProblem(nodeOf(dates), many(128, 255))).toMatch(/32768/);
    expect(run(dates, setChartData(AT, many(128, 254)))).toBe(true);
    const doughnut = editorWith({
      type: "doughnut",
      categories: ["a"],
      series: [{ name: "a", values: [1], colors: ["156082"] }],
      data: "workbook",
    });
    expect(chartDataProblem(nodeOf(doughnut), many(2048, 15))).toMatch(/32768/);
    expect(run(doughnut, setChartData(AT, many(2048, 7)))).toBe(true);
  });

  it("takes Excel's dates from 1900-03-01, a slice without fill keeps none", () => {
    const area = editorWith({
      type: "area",
      categories: ["x"],
      categoryValues: [61],
      categoryFormat: "m/d/yyyy",
      series: [{ name: "a", values: [1] }],
      data: "workbook",
    });
    const one = (c: string) => ({ categories: [c], series: [{ name: "a", values: [1] }] });
    expect(chartDataProblem(nodeOf(area), one("1900-02-28"))).toMatch(/dates/);
    expect(chartDataProblem(nodeOf(area), one("1800-01-01"))).toMatch(/dates/);
    run(area, setChartData(AT, one("1900-03-01")));
    expect(chartOf(area).categoryValues).toEqual([61]);
    const pie = editorWith({
      type: "pie",
      categories: ["a", "b"],
      series: [{ name: "a", values: [1, 2], colors: [null, null] }],
      data: "workbook",
    });
    run(
      pie,
      setChartData(AT, { categories: ["a", "b", "c"], series: [{ name: "a", values: [] }] }),
    );
    expect((chartOf(pie).series as Json[])[0]?.colors).toEqual([null, null, "156082"]);
  });
});

describe("setChartTitle (45.2)", () => {
  it("types a title keeping its look, or takes it away; one undo step", () => {
    const editor = editorWith(column);
    expect(run(editor, setChartTitle(AT, "Revenue"))).toBe(true);
    expect(chartOf(editor).title).toEqual({ text: "Revenue", size: 1400 });
    expect(run(editor, setChartTitle(AT, "Revenue"))).toBe(false);
    expect(run(editor, setChartTitle(AT, " "))).toBe(false);
    expect(run(editor, setChartTitle(AT, null))).toBe(true);
    expect(chartOf(editor).title).toBeUndefined();
    expect(run(editor, setChartTitle(AT, null))).toBe(false);
    undo(editor.state, (tr) => editor.dispatch(tr));
    expect(chartOf(editor).title).toEqual({ text: "Revenue", size: 1400 });
  });

  it("makes Word's own title typed, and keeps the chart selected", () => {
    const editor = editorWith({ ...column, title: { text: "Chart Title", auto: true } });
    editor.dispatch(editor.state.tr.setSelection(NodeSelection.create(editor.state.doc, AT)));
    expect(run(editor, setChartTitle(AT, "Chart Title"))).toBe(true);
    expect(chartOf(editor).title).toEqual({ text: "Chart Title" });
    expect(editor.state.selection).toBeInstanceOf(NodeSelection);
  });
});

describe("schema 18 (ADR-0025)", () => {
  const docWith = (chart: Json, schemaVersion: number) =>
    ({
      ...createDocument(),
      schemaVersion,
      content: { type: "doc", content: [{ type: "paragraph", content: [graphic(chart)] }] },
    }) as unknown as FoliDocument;

  it("is what a chart's data needs; a chart without it is 16", () => {
    const { data: _d, format: _f, ...old } = column;
    expect(schemaVersionOf(docWith(column, 18))).toBe(18);
    expect(schemaVersionOf(docWith(old, 18))).toBe(16);
    expect(() => parseDocument(docWith(column, 17))).toThrow(/schema 18/);
    expect(() => parseDocument(docWith(old, 17))).not.toThrow();
    expect(() => parseDocument(docWith({ ...column, data: "excel" }, 18))).toThrow();
  });
});
