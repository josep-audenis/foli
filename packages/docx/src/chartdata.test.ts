import { readFileSync } from "node:fs";
import {
  chartData,
  createEditor,
  type Editor,
  type FoliDocument,
  type NodeJSON,
  setChartData,
  setChartTitle,
} from "@folijs/core";
import { describe, expect, it } from "vitest";
import { exportDocx, importDocx, readPackage } from "./index.js";
import { inflateEntry, readZip } from "./zip.js";

const corpus = () =>
  new Uint8Array(
    readFileSync(new URL("../../../corpus/word/14-charts-smartart.docx", import.meta.url)),
  );

type Attrs = Record<string, unknown>;

/** The charts of a document, in order. */
function charts(doc: FoliDocument): Attrs[] {
  const out: Attrs[] = [];
  const visit = (nodes: readonly NodeJSON[] | undefined) => {
    for (const node of nodes ?? []) {
      if (node.type === "graphic" && node.attrs?.kind === "chart")
        out.push(node.attrs.chart as Attrs);
      visit(node.content);
    }
  };
  visit(doc.content.content);
  return out;
}

/** The positions of the editor's charts, in order. */
function chartPositions(editor: Editor): number[] {
  const out: number[] = [];
  editor.state.doc.descendants((node, pos) => {
    if (node.type.name === "graphic" && node.attrs.kind === "chart") out.push(pos);
  });
  return out;
}

/** The text of a workbook's entry. */
async function entryText(xlsx: Uint8Array, name: string): Promise<string> {
  const entry = readZip(xlsx).find((e) => e.name === name);
  if (!entry) throw new Error(`no ${name}`);
  return new TextDecoder().decode(await inflateEntry(entry));
}

/** Each drawn chart's value, category, series and title changed, as the acceptance asks. */
function editAll(editor: Editor): void {
  for (const pos of chartPositions(editor)) {
    const node = editor.state.doc.nodeAt(pos);
    const data = node && chartData(node);
    if (!data || data.locked) continue;
    const categories = [...data.categories];
    categories[0] = data.scatter ? "0.25" : data.numericCategories ? "2002-04-01" : "First";
    const series = data.series.map((s, i) => ({
      name: i === 0 ? `${s.name} edited` : s.name,
      values: i === 0 ? [42, ...s.values.slice(1)] : s.values,
    }));
    const run = (command: ReturnType<typeof setChartData>) =>
      expect(command(editor.state, (tr) => editor.dispatch(tr))).toBe(true);
    run(setChartData(pos, { categories, series }));
    run(setChartTitle(pos, `Edited ${pos}`));
  }
}

describe("a chart's data written back (45.3)", () => {
  it("reads where each corpus chart's data is (ADR-0025)", async () => {
    const { document } = await importDocx(corpus());
    expect(document.schemaVersion).toBe(18);
    const found = charts(document);
    expect(found.map((c) => c.data)).toEqual([
      "workbook",
      "workbook",
      "workbook",
      "workbook",
      "workbook",
      "workbook",
      "workbook",
      undefined,
      "workbook",
    ]);
    expect(found[4]).toMatchObject({
      categoryValues: [37377, 37408, 37438, 37469, 37500],
      categoryFormat: "m/d/yyyy",
      format: "General",
    });
  });

  it("writes nothing when nothing changed", async () => {
    const bytes = corpus();
    const { document, package: pkg } = await importDocx(bytes);
    const out = await readPackage(await exportDocx(document, pkg));
    const original = await readPackage(bytes);
    for (const part of original.parts.filter((p) => /charts|embeddings/.test(p.name)))
      expect(out.part(part.name)?.data, part.name).toEqual(part.data);
  });

  it("writes each drawn chart's new value, category, series name and title, in its part and workbook", async () => {
    const { document, package: pkg } = await importDocx(corpus());
    const editor = createEditor({ document });
    editAll(editor);
    const edited = editor.getDocument();
    const written = await exportDocx(edited, pkg);
    // Read again, the charts are as edited (their look as read).
    const back = charts((await importDocx(written)).document);
    const wanted = charts(edited);
    for (const [i, chart] of back.entries()) {
      const want = wanted[i] as Attrs;
      expect(chart.title, `chart ${i + 1}`).toEqual(want.title);
      expect(chart.series, `chart ${i + 1}`).toEqual(want.series);
      expect(chart.categories, `chart ${i + 1}`).toEqual(want.categories);
      expect(chart.categoryValues, `chart ${i + 1}`).toEqual(want.categoryValues);
    }
    // The radar chart, not drawn, is as it was.
    const out = await readPackage(written);
    const original = await readPackage(corpus());
    expect(out.part("/word/charts/chart8.xml")?.data).toEqual(
      original.part("/word/charts/chart8.xml")?.data,
    );
    // The column chart's workbook: the new name, category and value in its cells.
    const xlsx = out.part("/word/embeddings/Microsoft_Excel_Worksheet.xlsx")?.data as Uint8Array;
    const sheet = await entryText(xlsx, "xl/worksheets/sheet1.xml");
    const strings = await entryText(xlsx, "xl/sharedStrings.xml");
    expect(sheet).toMatch(/<c r="B2"><v>42<\/v><\/c>/);
    expect(strings).toContain('<t xml:space="preserve">Series 1 edited</t>');
    expect(strings).toContain('<t xml:space="preserve">First</t>');
    expect(await entryText(xlsx, "xl/tables/table1.xml")).toContain('name="Series 1 edited"');
    // The chart part's caches and formulas.
    const part = out.text("/word/charts/chart1.xml");
    expect(part).toContain("<c:v>Series 1 edited</c:v>");
    expect(part).toContain("<c:f>Sheet1!$B$2:$B$5</c:f>");
    expect(part).toContain("<a:t>Edited");
  });

  it("grows and shrinks the grid: rows and series added and removed", async () => {
    const { document, package: pkg } = await importDocx(corpus());
    const editor = createEditor({ document });
    const pos = chartPositions(editor)[0] as number;
    const run = (data: Parameters<typeof setChartData>[1]) =>
      expect(setChartData(pos, data)(editor.state, (tr) => editor.dispatch(tr))).toBe(true);
    run({
      categories: ["A", "B", "C", "D", "E", "F"],
      series: [
        { name: "Series 1", values: [1, 2, 3, 4, 5, 6] },
        { name: "Series 2", values: [6, 5, 4, 3, 2, 1] },
        { name: "Series 3", values: [1, 1, 1, 1, 1, 1] },
        { name: "Series 4", values: [2, 2, null, 2, 2, 2] },
      ],
    });
    let written = await exportDocx(editor.getDocument(), pkg);
    let out = await readPackage(written);
    let part = out.text("/word/charts/chart1.xml");
    expect(part).toContain("<c:f>Sheet1!$E$1</c:f>");
    expect(part).toContain("<c:f>Sheet1!$E$2:$E$7</c:f>");
    expect(part).toContain("<c:f>Sheet1!$A$2:$A$7</c:f>");
    expect(part.match(/<c:ser>/g)?.length).toBe(4);
    expect(part).toMatch(/<c:idx val="3"\/><c:order val="3"\/>/);
    expect(part).toContain('schemeClr val="accent4"');
    let xlsx = out.part("/word/embeddings/Microsoft_Excel_Worksheet.xlsx")?.data as Uint8Array;
    let table = await entryText(xlsx, "xl/tables/table1.xml");
    expect(table).toContain('ref="A1:E7"');
    expect(table).toContain('<tableColumns count="5">');
    expect(table).toContain('<tableColumn id="5" name="Series 4"/>');
    expect(await entryText(xlsx, "xl/worksheets/sheet1.xml")).toContain('<dimension ref="A1:E7"/>');
    expect(charts((await importDocx(written)).document)[0]).toMatchObject({
      categories: ["A", "B", "C", "D", "E", "F"],
      data: "workbook",
    });

    run({ categories: ["A", "B"], series: [{ name: "Only", values: [1, 2] }] });
    written = await exportDocx(editor.getDocument(), pkg);
    out = await readPackage(written);
    part = out.text("/word/charts/chart1.xml");
    expect(part.match(/<c:ser>/g)?.length).toBe(1);
    expect(part).toContain("<c:f>Sheet1!$B$2:$B$3</c:f>");
    xlsx = out.part("/word/embeddings/Microsoft_Excel_Worksheet.xlsx")?.data as Uint8Array;
    table = await entryText(xlsx, "xl/tables/table1.xml");
    expect(table).toContain('ref="A1:B3"');
    expect(table).toContain('<tableColumns count="2">');
    const sheet = await entryText(xlsx, "xl/worksheets/sheet1.xml");
    expect(sheet).not.toMatch(/r="[C-D]\d"|r="A[4-5]"/);
  });

  it("takes a title away", async () => {
    const { document, package: pkg } = await importDocx(corpus());
    const editor = createEditor({ document });
    const pos = chartPositions(editor)[0] as number;
    setChartTitle(pos, null)(editor.state, (tr) => editor.dispatch(tr));
    const out = await readPackage(await exportDocx(editor.getDocument(), pkg));
    const part = out.text("/word/charts/chart1.xml");
    expect(part).not.toContain("<c:title>");
    expect(part).toContain('<c:autoTitleDeleted val="1"/>');
  });

  it("writes a copy's edit into its own parts, the original's as they were", async () => {
    const bytes = corpus();
    const { document, package: pkg } = await importDocx(bytes);
    const copy = structuredClone(document);
    const paragraph = (copy.content.content as NodeJSON[]).find((p) =>
      (p.content ?? []).some((n) => n.type === "graphic" && n.attrs?.kind === "chart"),
    );
    const graphic = paragraph?.content?.find((n) => n.type === "graphic") as NodeJSON;
    const twin = structuredClone(graphic);
    const chart = twin.attrs?.chart as Attrs;
    (chart.series as Attrs[])[0] = { ...(chart.series as Attrs[])[0], values: [7, 7, 7, 7] };
    paragraph?.content?.push(twin);
    const out = await readPackage(await exportDocx(copy, pkg));
    const original = await readPackage(bytes);
    for (const name of [
      "/word/charts/chart1.xml",
      "/word/embeddings/Microsoft_Excel_Worksheet.xlsx",
    ])
      expect(out.part(name)?.data, name).toEqual(original.part(name)?.data);
    const copied = out.parts.find((p) => /charts\/foli-chart1-\d+\.xml$/.test(p.name));
    expect(new TextDecoder().decode(copied?.data)).toContain("<c:v>7</c:v>");
    const book = out.parts.find((p) => /embeddings\/foli-/.test(p.name))?.data as Uint8Array;
    expect(await entryText(book, "xl/worksheets/sheet1.xml")).toMatch(/<c r="B2"><v>7<\/v><\/c>/);
  });
});
