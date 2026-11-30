import { readFileSync } from "node:fs";
import { type FoliDocument, type NodeJSON, parseDocument } from "@folijs/core";
import { describe, expect, it } from "vitest";
import { formatNumber } from "./import/graphics.js";
import { exportDocx, importDocx, readPackage } from "./index.js";

const corpus = (name: string) =>
  new Uint8Array(readFileSync(new URL(`../../../corpus/word/${name}`, import.meta.url)));

type Attrs = Record<string, unknown>;

/** The `graphic` nodes of a document, in order. */
function graphics(doc: FoliDocument): Attrs[] {
  const out: Attrs[] = [];
  const visit = (nodes: readonly NodeJSON[] | undefined) => {
    for (const node of nodes ?? []) {
      if (node.type === "graphic") out.push(node.attrs as Attrs);
      visit(node.content);
    }
  };
  visit(doc.content.content);
  return out;
}

const chartOf = (attrs: Attrs | undefined) => attrs?.chart as Attrs;

describe("charts and SmartArt (Phase 40)", () => {
  it("reads the corpus's charts from their cached values (14)", async () => {
    const { document, report } = await importDocx(corpus("14-charts-smartart.docx"));
    expect(document.schemaVersion).toBe(16);
    expect(report.opaque).toEqual({});
    const found = graphics(document);
    expect(found.map((g) => g.kind)).toEqual([
      ...Array(8).fill("chart"),
      "chart",
      ...Array(4).fill("smartArt"),
    ]);
    const charts = found.filter((g) => g.kind === "chart").map(chartOf);
    expect(charts.map((c) => [c.type, c.grouping])).toEqual([
      ["column", "clustered"],
      ["bar", "clustered"],
      ["line", undefined],
      ["pie", undefined],
      ["area", "stacked"],
      ["scatter", undefined],
      ["doughnut", undefined],
      ["other", undefined],
      ["column", "stacked"],
    ]);
    const column = charts[0] as Attrs;
    expect(column.title).toMatchObject({ text: "Sales by quarter", size: 1400 });
    expect(column.categories).toEqual(["Category 1", "Category 2", "Category 3", "Category 4"]);
    expect(column.series).toEqual([
      expect.objectContaining({ name: "Series 1", values: [4.3, 2.5, 3.5, 4.5] }),
      expect.objectContaining({ name: "Series 2", values: [2.4, 4.4, 1.8, 2.8] }),
      expect.objectContaining({ name: "Series 3", values: [2, 2, 3, 5] }),
    ]);
    expect(column).toMatchObject({ gap: 219, overlap: -27, legend: { position: "b", size: 900 } });
    expect(column.axes).toMatchObject({ size: 900, grid: "D9D9D9" });
    // Word's title for a chart of several series without one; a pie's is its series' name.
    expect((charts[1] as Attrs).title).toMatchObject({ text: "Chart Title" });
    expect((charts[3] as Attrs).title).toMatchObject({ text: "Sales" });
    expect((charts[3] as Attrs).labels).toBeDefined();
    expect(((charts[3] as Attrs).series as Attrs[])[0]?.colors).toHaveLength(4);
    expect((charts[4] as Attrs).categories).toEqual([
      "5/1/2002",
      "6/1/2002",
      "7/1/2002",
      "8/1/2002",
      "9/1/2002",
    ]);
    expect(((charts[5] as Attrs).series as Attrs[])[0]).toMatchObject({
      x: [0.7, 1.8, 2.6],
      values: [2.7, 3.2, 0.8],
      marker: "circle",
    });
    expect((charts[6] as Attrs).hole).toBe(75);
    expect(charts[7]).toMatchObject({ type: "other", title: { text: "Radar" }, series: [] });
    expect(found[0]?.alt).toBe("Column chart of three series over four categories");
    expect(found[8]?.float).toMatchObject({ wrap: "square" });
  });

  it("reads SmartArt's cached drawing as shapes with their text (14)", async () => {
    const { document } = await importDocx(corpus("14-charts-smartart.docx"));
    const [process, hierarchy, cycle, list] = graphics(document).filter(
      (g) => g.kind === "smartArt",
    );
    const drawing = process?.drawing as { width: number; height: number; shapes: Attrs[] };
    expect([drawing.width, drawing.height]).toEqual([process?.width, process?.height]);
    const text = (shape: Attrs) =>
      ((shape.text as { runs: { text: string }[] }[] | undefined) ?? [])
        .flatMap((p) => p.runs.map((r) => r.text))
        .join("");
    expect(drawing.shapes.map((s) => [s.geometry, text(s)])).toEqual([
      ["roundRect", "Plan"],
      ["rightArrow", ""],
      ["roundRect", "Build"],
      ["rightArrow", ""],
      ["roundRect", "Ship"],
    ]);
    expect(drawing.shapes[0]).toMatchObject({ verticalAlign: "center", outline: { width: 12700 } });
    expect(typeof drawing.shapes[0]?.fill).toBe("string");
    for (const graphic of [hierarchy, cycle, list])
      expect(
        (graphic?.drawing as { shapes: Attrs[] } | undefined)?.shapes.length ?? 0,
      ).toBeGreaterThan(3);
    expect(process?.alt).toBe("Basic process: plan, build, ship");
  });

  it("writes the corpus's charts and SmartArt back byte for byte (14)", async () => {
    const bytes = corpus("14-charts-smartart.docx");
    const { document } = await importDocx(bytes);
    const again = parseDocument(structuredClone(document));
    const before = await readPackage(bytes);
    const after = await readPackage(await exportDocx(again, before));
    for (const part of before.parts) {
      if (!/\/(charts|diagrams|embeddings)\//.test(part.name)) continue;
      expect(after.part(part.name)?.data, part.name).toEqual(part.data);
    }
    // Each drawing as read (Word's `w:lastRenderedPageBreak` is all Foli leaves out of the body).
    const drawings = (pkg: typeof before) =>
      pkg.text(pkg.mainDocument).match(/<w:drawing>.*?<\/w:drawing>/gs) ?? [];
    expect(drawings(after)).toHaveLength(13);
    expect(drawings(after)).toEqual(drawings(before));
    const body = (pkg: typeof before) =>
      pkg.text(pkg.mainDocument).replaceAll("<w:lastRenderedPageBreak/>", "");
    expect(body(after)).toBe(body(before));
  });

  it("refuses a graphic in a document of schema 15", async () => {
    const { document } = await importDocx(corpus("14-charts-smartart.docx"));
    expect(() => parseDocument({ ...document, schemaVersion: 15 })).toThrow(
      /graphic is a schema 16 node/,
    );
  });

  it("formats numbers as a chart's number formats do", () => {
    expect(formatNumber(4.4000000000000004, "General")).toBe("4.4");
    expect(formatNumber(3.5, "General", "es-ES")).toBe("3,5");
    expect(formatNumber(0.25, "0%")).toBe("25%");
    expect(formatNumber(1234.5, "#,##0.00")).toBe("1,234.50");
    expect(formatNumber(37377, "m/d/yyyy")).toBe("5/1/2002");
    expect(formatNumber(37377, "mmm-yy")).toBe("May-02");
    expect(formatNumber(-2, "0.0;(0.0)")).toBe("(2.0)");
    expect(formatNumber(1e12, "General")).toBe("1E+12");
  });
});

describe("a graphic's frame written into what was read (Phase 40)", () => {
  it("writes a new size, alt text and float into the drawing, its parts untouched", async () => {
    const bytes = corpus("14-charts-smartart.docx");
    const pkg = await readPackage(bytes);
    const { document } = await importDocx(bytes);
    const copy = structuredClone(document);
    let first: NodeJSON | undefined;
    const visit = (nodes: NodeJSON[] | undefined) => {
      for (const node of nodes ?? []) {
        if (node.type === "graphic" && !first) first = node;
        visit(node.content as NodeJSON[] | undefined);
      }
    };
    visit(copy.content.content as NodeJSON[]);
    const attrs = (first as { attrs: Attrs }).attrs;
    (first as { attrs: Attrs }).attrs = {
      ...attrs,
      width: 2_000_000,
      height: 1_500_000,
      alt: "Sales, four quarters",
      float: {
        horizontal: { relativeTo: "column", offset: 0 },
        vertical: { relativeTo: "paragraph", offset: 0 },
        wrap: "square",
      },
    };
    const out = await readPackage(await exportDocx(parseDocument(copy), pkg));
    const again = graphics((await importDocx(await exportDocx(parseDocument(copy), pkg))).document);
    expect(again[0]).toMatchObject({
      kind: "chart",
      width: 2_000_000,
      height: 1_500_000,
      alt: "Sales, four quarters",
      float: { wrap: "square" },
    });
    expect(again[0]?.chart).toEqual(graphics(document)[0]?.chart);
    for (const part of pkg.parts.filter((p) => /\/charts\//.test(p.name)))
      expect(out.part(part.name)?.data, part.name).toEqual(part.data);
  });
});
