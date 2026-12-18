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
import { deflateEntry, inflateEntry, readZip, writeZip } from "./zip.js";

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

const WORKBOOK = "word/embeddings/Microsoft_Excel_Worksheet.xlsx";

/** The corpus with entry `name` changed by `change` (an inner workbook's entry: `inner`). */
async function patched(
  name: string,
  change: (text: string) => string,
  inner?: string,
): Promise<Uint8Array> {
  const edit = async (
    bytes: Uint8Array,
    entryName: string,
    f: (b: Uint8Array) => Promise<Uint8Array>,
  ) => {
    const out = [];
    for (const e of readZip(bytes))
      out.push(
        e.name === entryName ? await deflateEntry(e.name, await f(await inflateEntry(e)), e) : e,
      );
    return writeZip(out);
  };
  const text = async (b: Uint8Array) => {
    const before = new TextDecoder().decode(b);
    const after = change(before);
    if (after === before) throw new Error(`nothing changed in ${inner ?? name}`);
    return new TextEncoder().encode(after);
  };
  return edit(corpus(), name, inner ? (b) => edit(b, inner, text) : text);
}

/** The corpus with its first chart's workbook's files changed by `change` (added ones too). */
async function patchedWorkbook(change: (files: Map<string, string>) => void): Promise<Uint8Array> {
  const out = [];
  for (const e of readZip(corpus())) {
    if (e.name !== WORKBOOK) {
      out.push(e);
      continue;
    }
    const entries = readZip(await inflateEntry(e));
    const files = new Map<string, string>();
    for (const f of entries) files.set(f.name, new TextDecoder().decode(await inflateEntry(f)));
    change(files);
    const inner = [];
    for (const [name, text] of files) {
      const was = entries.find((f) => f.name === name);
      const data = new TextEncoder().encode(text);
      inner.push(
        was && text === new TextDecoder().decode(await inflateEntry(was))
          ? was
          : await deflateEntry(name, data, was),
      );
    }
    out.push(await deflateEntry(e.name, writeZip(inner), e));
  }
  return writeZip(out);
}

/** The first chart's data set by `edit`, exported. */
async function editedFirst(
  bytes: Uint8Array,
  edit: (data: NonNullable<ReturnType<typeof chartData>>) => Parameters<typeof setChartData>[1],
) {
  const { document, package: pkg } = await importDocx(bytes);
  const editor = createEditor({ document });
  const pos = chartPositions(editor)[0] as number;
  const data = chartData(
    editor.state.doc.nodeAt(pos) as NonNullable<ReturnType<Editor["state"]["doc"]["nodeAt"]>>,
  );
  if (!data) throw new Error("no chart");
  expect(setChartData(pos, edit(data))(editor.state, (tr) => editor.dispatch(tr))).toBe(true);
  return readPackage(await exportDocx(editor.getDocument(), pkg));
}

// Several imports and exports of the corpus each: slow under a full run.
describe("a chart's data written back, as Word and Excel read it (45.3 review)", {
  timeout: 60_000,
}, () => {
  const unchanged = async (bytes: Uint8Array, part: string) => {
    const { document, package: pkg } = await importDocx(bytes);
    const out = await readPackage(await exportDocx(document, pkg));
    const original = await readPackage(bytes);
    expect(out.part(part)?.data).toEqual(original.part(part)?.data);
    return charts(document);
  };

  it("writes a chart as read whatever its caches hold: literals, levels, gaps, text x, no name", async () => {
    const chart1 = "word/charts/chart1.xml";
    // The last category's cell empty: its data not edited (its rows would be lost).
    let read = await unchanged(
      await patched(chart1, (s) => s.replace('<c:pt idx="3"><c:v>Category 4</c:v></c:pt>', "")),
      `/${chart1}`,
    );
    expect(read[0]?.data).toBe("ranges");
    read = await unchanged(
      await patched(chart1, (s) =>
        s.replace(
          /(<c:cat><c:strRef><c:f>[^<]*<\/c:f><c:strCache><c:ptCount val="4"\/>).*?(<\/c:strCache>)/,
          "$1$2",
        ),
      ),
      `/${chart1}`,
    );
    expect(read[0]?.data).toBe("ranges");
    const lit = (kind: string) =>
      `<c:${kind}><c:ptCount val="4"/>${[1, 2, 3, 4].map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join("")}</c:${kind}>`;
    await unchanged(
      await patched(chart1, (s) =>
        s.replace(/<c:cat>.*?<\/c:cat>/, `<c:cat>${lit("strLit")}</c:cat>`),
      ),
      `/${chart1}`,
    );
    await unchanged(
      await patched(chart1, (s) =>
        s.replace(
          /<c:cat>.*?<\/c:cat>/,
          `<c:cat><c:multiLvlStrRef><c:f>Sheet1!$A$2:$A$5</c:f><c:multiLvlStrCache><c:ptCount val="4"/><c:lvl>${lit("x").slice(5, -6)}</c:lvl></c:multiLvlStrCache></c:multiLvlStrRef></c:cat>`,
        ),
      ),
      `/${chart1}`,
    );
    await unchanged(
      await patched(chart1, (s) =>
        s.replace(/<c:val>.*?<\/c:val>/, `<c:val>${lit("numLit")}</c:val>`),
      ),
      `/${chart1}`,
    );
    // A scatter chart's x as text (drawn at 1, 2, 3…).
    await unchanged(
      await patched("word/charts/chart6.xml", (s) =>
        s.replace(
          /<c:xVal>.*?<\/c:xVal>/,
          '<c:xVal><c:strRef><c:f>Sheet1!$A$2:$A$4</c:f><c:strCache><c:ptCount val="3"/><c:pt idx="0"><c:v>a</c:v></c:pt><c:pt idx="1"><c:v>b</c:v></c:pt><c:pt idx="2"><c:v>c</c:v></c:pt></c:strCache></c:strRef></c:xVal>',
        ),
      ),
      "/word/charts/chart6.xml",
    );
    // One series without a name and no title: Word shows none, and none is written.
    await unchanged(
      await patched("word/charts/chart4.xml", (s) =>
        s
          .replace(/<c:title>.*?<\/c:title>/, "")
          .replace(
            /(<c:tx><c:strRef><c:f>[^<]*<\/c:f><c:strCache><c:ptCount val="1"\/>)<c:pt idx="0"><c:v>[^<]*<\/c:v><\/c:pt>/,
            "$1",
          ),
      ),
      "/word/charts/chart4.xml",
    );
  });

  it("writes cells in the sheet's own prefix", async () => {
    const prefixed = (t: string) =>
      t
        .replace(/<(\/?)([a-zA-Z]+)(?=[\s>/])/g, "<$1x:$2")
        .replace(
          'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"',
          'xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main"',
        );
    const body = (t: string) =>
      t.replace(
        /^(<\?xml[^>]*\?>\s*)?([\s\S]*)$/,
        (_, head = "", rest: string) => head + prefixed(rest),
      );
    const bytes = await patchedWorkbook((files) => {
      for (const name of ["xl/worksheets/sheet1.xml", "xl/sharedStrings.xml"])
        files.set(name, body(files.get(name) as string));
    });
    const written = await editedFirst(bytes, (d) => ({
      categories: [...d.categories, "Added"],
      series: d.series.map((s, i) => ({ name: i ? s.name : "New name", values: [...s.values, 9] })),
    }));
    const xlsx = written.part(`/${WORKBOOK}`)?.data as Uint8Array;
    const sheet = await entryText(xlsx, "xl/worksheets/sheet1.xml");
    const strings = await entryText(xlsx, "xl/sharedStrings.xml");
    expect(sheet).not.toMatch(/<(c|v|row) /);
    expect(sheet).toMatch(/<x:c r="B6"[^>]*><x:v>9<\/x:v><\/x:c>/);
    expect(strings).toContain('<x:si><x:t xml:space="preserve">New name</x:t></x:si>');
  });

  it("keeps the cells that hold what they should, formulas included; one overwritten drops the calculation chain", async () => {
    // B3 and C3 as formulas giving the values the chart shows, in Excel's calculation chain.
    const bytes = await patchedWorkbook((files) => {
      const sheet = (files.get("xl/worksheets/sheet1.xml") as string)
        .replace(/<c r="B3"([^>]*)><v>2.5<\/v><\/c>/, '<c r="B3"$1><f>1+1.5</f><v>2.5</v></c>')
        .replace(/<c r="C3"([^>]*)><v>(4.4\d*)<\/v><\/c>/, '<c r="C3"$1><f>2.2*2</f><v>$2</v></c>');
      files.set("xl/worksheets/sheet1.xml", sheet);
      files.set(
        "xl/calcChain.xml",
        '<calcChain xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><c r="B3" i="1"/><c r="C3"/></calcChain>',
      );
      files.set(
        "xl/_rels/workbook.xml.rels",
        (files.get("xl/_rels/workbook.xml.rels") as string).replace(
          "</Relationships>",
          '<Relationship Id="rId99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/calcChain" Target="calcChain.xml"/></Relationships>',
        ),
      );
      files.set(
        "[Content_Types].xml",
        (files.get("[Content_Types].xml") as string).replace(
          "</Types>",
          '<Override PartName="/xl/calcChain.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml"/></Types>',
        ),
      );
    });
    let written = await editedFirst(bytes, (d) => ({
      categories: d.categories,
      series: d.series.map((s, i) => ({
        name: s.name,
        values: i ? s.values : [42, ...s.values.slice(1)],
      })),
    }));
    let xlsx = written.part(`/${WORKBOOK}`)?.data as Uint8Array;
    let sheet = await entryText(xlsx, "xl/worksheets/sheet1.xml");
    expect(sheet).toContain("<f>1+1.5</f>");
    expect(sheet).toContain("<f>2.2*2</f>");
    expect(readZip(xlsx).some((e) => /calcChain/.test(e.name))).toBe(true);
    // C3 typed anew: its formula overwritten, the chain gone with its relationship and type.
    written = await editedFirst(bytes, (d) => ({
      categories: d.categories,
      series: d.series.map((s, i) => ({
        name: s.name,
        values: i === 1 ? s.values.map((v, k) => (k === 1 ? 7 : v)) : s.values,
      })),
    }));
    xlsx = written.part(`/${WORKBOOK}`)?.data as Uint8Array;
    sheet = await entryText(xlsx, "xl/worksheets/sheet1.xml");
    expect(sheet).toContain("<f>1+1.5</f>");
    expect(sheet).not.toContain("<f>2.2*2</f>");
    expect(sheet).toMatch(/<c r="C3"[^>]*><v>7<\/v><\/c>/);
    expect(readZip(xlsx).some((e) => /calcChain/.test(e.name))).toBe(false);
    expect(await entryText(xlsx, "[Content_Types].xml")).not.toContain("calcChain");
    expect(await entryText(xlsx, "xl/_rels/workbook.xml.rels")).not.toContain("calcChain");
  });

  it("writes a large grid at once", async () => {
    const started = Date.now();
    const written = await editedFirst(corpus(), (d) => ({
      categories: Array.from({ length: 4000 }, (_, i) => `c${i}`),
      series: d.series.map((s) => ({
        name: s.name,
        values: Array.from({ length: 4000 }, (_, i) => i),
      })),
    }));
    expect(written.text("/word/charts/chart1.xml")).toContain("Sheet1!$B$2:$B$4001");
    expect(Date.now() - started).toBeLessThan(10_000);
  });
});
