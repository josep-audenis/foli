import { readFileSync } from "node:fs";
import { type FoliDocument, type NodeJSON, parseDocument } from "@folijs/core";
import { describe, expect, it } from "vitest";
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
    // 18 for its charts' data (ADR-0025), 20 for their colors of the theme (ADR-0031).
    expect(document.schemaVersion).toBe(20);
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
    expect((charts[1] as Attrs).title).toMatchObject({ text: "Chart Title", auto: true });
    expect((charts[3] as Attrs).title).toMatchObject({ text: "Sales", auto: true });
    expect((charts[0] as Attrs).title).not.toHaveProperty("auto");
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
    expect(() => parseDocument({ ...document, settings: {}, schemaVersion: 15 })).toThrow(
      /link to the theme is of schema 20/,
    );
    const graphic = {
      type: "graphic",
      attrs: {
        ...graphics(document)[0],
        chart: { type: "other", series: [] },
      },
    };
    const content = { type: "doc", content: [{ type: "paragraph", content: [graphic] }] };
    expect(() =>
      parseDocument({ ...document, settings: {}, content, stories: {}, schemaVersion: 15 }),
    ).toThrow(/graphic is a schema 16 node/);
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

/** Corpus 14 with its parts patched (`edit` on each part's text) and its body's end added to. */
async function patched14(edits: Record<string, (xml: string) => string>): Promise<Uint8Array> {
  const pkg = await readPackage(corpus("14-charts-smartart.docx"));
  const parts = new Map<string, Uint8Array>();
  for (const [name, edit] of Object.entries(edits))
    parts.set(name, new TextEncoder().encode(edit(pkg.text(name))));
  return pkg.write(parts);
}

describe("charts and SmartArt from odd or hostile files (Phase 40)", () => {
  it("takes a chart language Intl refuses as none", async () => {
    const file = await patched14({
      "/word/charts/chart5.xml": (x) => x.replace(/<c:lang val="[^"]*"\/>/, '<c:lang val="a"/>'),
    });
    const charts = graphics((await importDocx(file)).document).map(chartOf);
    expect(charts[4]?.type).toBe("area");
    expect(charts[4]).not.toHaveProperty("lang");
  });

  it("draws a chart past what one may hold as its placeholder, and reads a part once", async () => {
    const ser =
      '<c:ser><c:idx val="0"/><c:order val="0"/><c:val><c:numRef><c:numCache><c:ptCount val="4096"/><c:pt idx="4095"><c:v>1</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser>';
    let first = "";
    const file = await patched14({
      "/word/charts/chart1.xml": (x) => x.replace(/<c:ser>.*<\/c:ser>/s, ser.repeat(40)),
      "/word/document.xml": (x) => {
        first = (x.match(/<w:drawing>.*?<\/w:drawing>/s) as RegExpMatchArray)[0];
        return x.replace("</w:body>", `<w:p><w:r>${first.repeat(20)}</w:r></w:p></w:body>`);
      },
    });
    const found = graphics((await importDocx(file)).document);
    expect(found).toHaveLength(33);
    // 40 series of 4096 points: over a chart's 32 768 values, its title kept.
    expect(chartOf(found[0])).toEqual({
      type: "other",
      series: [],
      title: expect.objectContaining({ text: "Sales by quarter" }),
    });
    expect(found.filter((g) => chartOf(g)?.type === "other").length).toBe(22);
  });

  it("reads a title taken from a cell, gridlines of no line, and a series' own labels", async () => {
    const file = await patched14({
      "/word/charts/chart2.xml": (x) =>
        x
          .replace(
            /<c:title><c:overlay/,
            '<c:title><c:tx><c:strRef><c:f>Sheet1!$A$1</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>Linked title</c:v></c:pt></c:strCache></c:strRef></c:tx><c:overlay',
          )
          .replace(
            /<c:majorGridlines>.*?<\/c:majorGridlines>/s,
            "<c:majorGridlines><c:spPr><a:ln><a:noFill/></a:ln></c:spPr></c:majorGridlines>",
          ),
      "/word/charts/chart4.xml": (x) =>
        x.replace(
          /(<c:ser>.*?)<c:dLbls>.*?<\/c:dLbls>/s,
          '$1<c:dLbls><c:showVal val="0"/></c:dLbls>',
        ),
    });
    const charts = graphics((await importDocx(file)).document).map(chartOf);
    expect(charts[1]?.title).toMatchObject({ text: "Linked title" });
    expect(charts[1]?.title).not.toHaveProperty("auto");
    expect(charts[1]?.axes).toMatchObject({ grid: null });
    expect(charts[3]).not.toHaveProperty("labels");
  });

  it("draws a SmartArt shape of a preset DrawingML does not name as its box", async () => {
    const file = await patched14({
      "/word/diagrams/drawing1.xml": (x) => x.replace('prst="roundRect"', 'prst="madeUp"'),
    });
    const smart = graphics((await importDocx(file)).document).filter((g) => g.kind === "smartArt");
    const shapes = (smart[0]?.drawing as { shapes: Attrs[] } | undefined)?.shapes ?? [];
    expect(shapes[0]).toMatchObject({ geometry: "rect" });
    expect(shapes[0]).not.toHaveProperty("adjust");
  });

  it("gives a copied chart and SmartArt parts of their own (Word opens no shared ones)", async () => {
    const bytes = corpus("14-charts-smartart.docx");
    const pkg = await readPackage(bytes);
    const { document } = await importDocx(bytes);
    const copy = structuredClone(document);
    const body = copy.content.content as NodeJSON[];
    const holding = (kind: string) =>
      body.find((p) =>
        (p.content ?? []).some((n) => n.type === "graphic" && n.attrs?.kind === kind),
      );
    for (const kind of ["chart", "smartArt"]) {
      const paragraph = holding(kind);
      const graphic = paragraph?.content?.find((n) => n.attrs?.kind === kind) as NodeJSON;
      paragraph?.content?.push(structuredClone(graphic));
    }
    const out = await readPackage(await exportDocx(parseDocument(copy), pkg));
    // Two drawings no longer name one part: every relationship id once.
    const xml = out.text("/word/document.xml");
    const ids = [...xml.matchAll(/r:(?:id|dm|lo|qs|cs)="([^"]+)"/g)].map((m) => m[1]);
    expect(new Set(ids).size).toBe(ids.length);
    const added = out.parts.map((p) => p.name).filter((n) => n.includes("/foli-"));
    expect(added.filter((n) => /charts\/foli-chart/.test(n))).toHaveLength(1);
    expect(
      added.filter((n) => /diagrams\/foli-(data|layout|quickStyle|colors|drawing)/.test(n)),
    ).toHaveLength(5);
    expect(added.some((n) => /embeddings\/foli-/.test(n))).toBe(true);
    // Read again: the copies are graphics drawn from the same values and shapes.
    const again = graphics((await importDocx(await exportDocx(parseDocument(copy), pkg))).document);
    expect(again).toHaveLength(15);
    const charts = again.filter((g) => g.kind === "chart").map(chartOf);
    expect(
      charts.filter((c) => c?.title && (c.title as Attrs).text === "Sales by quarter"),
    ).toHaveLength(2);
    const smart = again.filter((g) => g.kind === "smartArt");
    expect(smart.filter((g) => g.alt === "Basic process: plan, build, ship")).toHaveLength(2);
    expect((smart[1]?.drawing as { shapes: Attrs[] } | undefined)?.shapes.length).toBe(5);
  });

  it("writes a chart whose frame links somewhere, and its copy, the link kept", async () => {
    const file = await patched14({
      "/word/document.xml": (x) =>
        x.replace(
          /(<wp:docPr id="\d+" name="Chart 1"[^>]*?)\/>/,
          '$1><a:hlinkClick xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rIdFoliLink"/></wp:docPr>',
        ),
      "/word/_rels/document.xml.rels": (x) =>
        x.replace(
          "</Relationships>",
          '<Relationship Id="rIdFoliLink" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com/" TargetMode="External"/></Relationships>',
        ),
    });
    const pkg = await readPackage(file);
    expect(pkg.text("/word/document.xml")).toContain("rIdFoliLink");
    const { document } = await importDocx(file);
    const linked = graphics(document).find((g) => String(g.ext).includes("rIdFoliLink"));
    expect(linked).toBeDefined();
    const copy = structuredClone(document);
    const paragraph = (copy.content.content as NodeJSON[]).find((b) =>
      (b.content ?? []).some((n) => String(n.attrs?.ext ?? "").includes("rIdFoliLink")),
    );
    paragraph?.content?.push(
      structuredClone(
        paragraph.content.find((n) => String(n.attrs?.ext ?? "").includes("rIdFoliLink")),
      ) as NodeJSON,
    );
    const out = await readPackage(await exportDocx(parseDocument(copy), pkg));
    const xml = out.text("/word/document.xml");
    expect(xml.match(/r:id="rIdFoliLink"/g)).toHaveLength(2);
    expect(out.parts.some((p) => /charts\/foli-chart/.test(p.name))).toBe(true);
  });

  it("refuses a graphic whose parts are another document's", async () => {
    const { document } = await importDocx(corpus("14-charts-smartart.docx"));
    const other = await readPackage(corpus("12-shapes-poster.docx"));
    const { document: poster } = await importDocx(corpus("12-shapes-poster.docx"));
    const body = structuredClone(poster);
    const graphic = graphics(document)[0] as Attrs;
    (body.content.content as NodeJSON[]).push({
      type: "paragraph",
      content: [{ type: "graphic", attrs: graphic }],
    });
    await expect(exportDocx(parseDocument({ ...body, schemaVersion: 20 }), other)).rejects.toThrow(
      /another document/,
    );
  });

  it("writes a floating graphic back in line", async () => {
    const bytes = corpus("14-charts-smartart.docx");
    const pkg = await readPackage(bytes);
    const { document } = await importDocx(bytes);
    const copy = structuredClone(document);
    const visit = (nodes: NodeJSON[] | undefined) => {
      for (const node of nodes ?? []) {
        if (node.type === "graphic" && node.attrs?.float)
          (node as { attrs: Attrs }).attrs = { ...node.attrs, float: null };
        visit(node.content as NodeJSON[] | undefined);
      }
    };
    visit(copy.content.content as NodeJSON[]);
    const out = await exportDocx(parseDocument(copy), pkg);
    const again = graphics((await importDocx(out)).document);
    expect(again.filter((g) => g.float)).toHaveLength(0);
    expect(again[8]).toMatchObject({ kind: "chart", alt: "Stacked column chart, floating" });
    expect((await readPackage(out)).text("/word/document.xml")).not.toMatch(/<wp:anchor/);
  });
});
