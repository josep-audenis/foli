import { describe, expect, it } from "vitest";
import {
  COVER_PAGES,
  chartData,
  createDocument,
  createEditor,
  type FoliDocument,
  insertCoverPage,
  insertShape,
  insertTextBox,
  type NodeJSON,
  parseDocument,
  setCellShading,
  setChartData,
  setPageColor,
  setShapeLook,
  setTextColor,
  setUnderline,
} from "../index.js";
import { themedDrawing } from "../v3/themecolor.js";
import { wordContext } from "./word.js";
import { copiedDefinitions, fitPaste } from "./wordclip.js";

const THEME = {
  fonts: { major: { latin: "Georgia" }, minor: { latin: "Verdana" } },
  colors: { dk1: "1F2430", lt1: "FAFAFA", dk2: "24435C", accent1: "2F6F8F", accent2: "C8553D" },
};
const paragraph = (text: string): NodeJSON => ({
  type: "paragraph",
  content: [{ type: "text", text }],
});
const open = (theme: FoliDocument["theme"] | null = THEME, content = [paragraph("Some text")]) =>
  createEditor({
    document: {
      ...createDocument({ type: "doc", content }),
      ...(theme ? { theme } : {}),
    } as FoliDocument,
  });
const all = (doc: FoliDocument, type: string): Record<string, unknown>[] => {
  const out: Record<string, unknown>[] = [];
  const visit = (node: NodeJSON) => {
    if (node.type === type) out.push(node.attrs as Record<string, unknown>);
    for (const child of node.content ?? []) visit(child);
  };
  visit(doc.content);
  return out;
};
const marksOf = (doc: FoliDocument) => doc.content.content?.[0]?.content?.[0]?.marks ?? [];

describe("what is made with the theme's colors follows the theme (55.1)", () => {
  it("a new shape, its text and its gradient", () => {
    for (const theme of [THEME, null]) {
      const editor = open(theme);
      editor.run(insertShape("ellipse"));
      const doc = editor.getDocument();
      const [shape] = all(doc, "shape");
      expect(shape).toMatchObject({
        fill: theme ? "2F6F8F" : "156082",
        fillTheme: { color: "accent1" },
        outline: { theme: { color: "accent1", mods: [{ type: "shade", value: 15_000 }] } },
      });
      expect(doc.schemaVersion).toBe(20);
      expect(parseDocument(doc)).toEqual(doc);
    }
  });

  it("a cover's text, rule and bands", () => {
    for (const design of COVER_PAGES) {
      const editor = open();
      expect(editor.run(insertCoverPage(design))).toBe(true);
      const text = JSON.stringify(editor.getDocument().content);
      expect(text).toContain('"themeColor":"accent1"');
      for (const band of all(editor.getDocument(), "shape")) expect(band.fillTheme).toBeTruthy();
    }
  });

  it("a chart's new series and slices, where the chart follows the theme", () => {
    const chart = (link: boolean) => ({
      type: "column",
      data: "workbook",
      format: "General",
      categories: ["A"],
      series: [
        {
          name: "One",
          values: [1],
          color: "2F6F8F",
          ...(link ? { theme: { color: "accent1" } } : {}),
        },
      ],
    });
    for (const link of [true, false]) {
      const node = {
        kind: "chart",
        width: 9525,
        height: 9525,
        ext: "<w:drawing/>",
        chart: chart(link),
      };
      const editor = open(THEME, [
        { type: "paragraph", content: [{ type: "graphic", attrs: node }] },
      ]);
      const at = editor.state.doc.nodeAt(1);
      expect(at && chartData(at)?.locked).toBeUndefined();
      const series = [
        { name: "One", values: [1] },
        { name: "Two", values: [2] },
      ];
      expect(editor.run(setChartData(1, { categories: ["A"], series }))).toBe(true);
      const made = all(editor.getDocument(), "graphic")[0]?.chart as { series: object[] };
      expect(made.series[1]).toEqual({
        name: "Two",
        values: [2],
        color: "C8553D",
        ...(link ? { theme: { color: "accent2" } } : {}),
      });
    }
  });

  it("text, an underline, a cell and the page given a color of the theme", () => {
    const editor = open();
    editor.select(1, 5);
    expect(editor.run(setTextColor("#1f2430", { color: "nothing" }))).toBe(false);
    expect(editor.run(setTextColor("#e06f59", { color: "accent2", tint: "99" }))).toBe(true);
    // Text alone needs no newer schema.
    expect(editor.getDocument().schemaVersion).toBe(5);
    editor.run(setUnderline("single", "#2f6f8f", { color: "accent1" }));
    // Another style of line keeps its color of the theme; a color of its own drops it.
    editor.run(setUnderline("double"));
    expect(marksOf(editor.getDocument())).toEqual(
      expect.arrayContaining([
        { type: "color", attrs: { value: "E06F59", themeColor: "accent2", themeTint: "99" } },
        { type: "underline", attrs: { style: "double", color: "2F6F8F", themeColor: "accent1" } },
      ]),
    );
    expect(editor.getDocument().schemaVersion).toBe(20);
    editor.run(setUnderline("double", "#ff0000"));
    editor.run(setTextColor("#ff0000"));
    expect(JSON.stringify(marksOf(editor.getDocument()))).not.toContain("theme");
    editor.run(setPageColor("FAFAFA", { color: "background1" }));
    expect(editor.getDocument().settings?.background).toEqual({
      color: "FAFAFA",
      themeColor: "background1",
    });
    expect(editor.run(setPageColor("FAFAFA", { color: "background1" }))).toBe(false);
    editor.run(setPageColor("FAFAFA"));
    expect(editor.getDocument().settings?.background).toEqual({ color: "FAFAFA" });
    expect(setCellShading("FAFAFA", { color: "accent1", shade: "x" })(editor.state)).toBe(false);
  });

  it("every color set on a shape or a text box alone drops the link it had", () => {
    for (const insert of [insertShape("ellipse"), insertTextBox()]) {
      const editor = open();
      editor.run(insert);
      const pos = editor.state.selection.from;
      const at = () => {
        let found: Record<string, unknown> = {};
        editor.state.doc.descendants((node) => {
          if (["shape", "textBox"].includes(node.type.name)) found = node.attrs;
        });
        return found;
      };
      const where = editor.state.doc.nodeAt(pos) ? pos : 1;
      const link = { color: "accent2" };
      const run = (look: Parameters<typeof setShapeLook>[1]) => {
        let target = where;
        editor.state.doc.descendants((node, p) => {
          if (["shape", "textBox"].includes(node.type.name)) target = p;
        });
        return editor.run(setShapeLook(target, look));
      };
      run({ fill: "C8553D", fillTheme: link, outline: { color: "C8553D", theme: link } });
      expect(at()).toMatchObject({ fillTheme: link, outline: { theme: link } });
      expect(run({ fill: "C8553D", fillTheme: link })).toBe(false);
      // Its width alone: the line's color stays the theme's.
      run({ outline: { width: 19_050 } });
      expect(at()).toMatchObject({ outline: { theme: link, width: 19_050 } });
      run({ fill: "112233", outline: { color: "112233" } });
      expect(at().fillTheme).toBeNull();
      expect(at().outline).not.toHaveProperty("theme");
      run({ fill: "C8553D", fillTheme: link });
      run({ fill: null });
      expect(at().fillTheme).toBeNull();
    }
  });

  it("pasted elsewhere, takes that theme, or keeps its colors as plain ones", () => {
    const source = open();
    source.run(insertShape("ellipse"));
    const context = wordContext(source.state);
    if (!context) throw new Error("no context");
    const copied = copiedDefinitions(context, source.state.doc);
    const content = source.state.doc.content.toJSON();
    const target = open({ ...THEME, colors: { ...THEME.colors, accent1: "00AA00" } });
    const theme = wordContext(target.state)?.envelope.theme;
    const shapeOf = (mode: "source" | "styles") => {
      const { doc } = fitPaste(target.state, { type: "doc", content }, copied, { mode });
      let found: Record<string, unknown> = {};
      doc.descendants((node) => {
        if (node.type.name === "shape") found = node.attrs;
      });
      return found;
    };
    expect(themedDrawing(shapeOf("styles"), theme).fill).toBe("00AA00");
    const kept = shapeOf("source");
    expect(kept.fillTheme ?? null).toBeNull();
    expect(themedDrawing(kept, theme).fill).toBe("2F6F8F");
  });

  it("Keep Source Formatting keeps fills and borders as they were, a table's style with them", () => {
    const border = { style: "single", size: 8, space: 1, color: "2F6F8F", themeColor: "accent1" };
    const shading = {
      pattern: "clear",
      fill: "F4DDD8",
      themeFill: "accent2",
      themeFillTint: "33",
    };
    const content: NodeJSON[] = [
      { ...paragraph("para"), attrs: { shading, borders: { top: border } } },
      { ...paragraph("styled"), attrs: { style: "Boxed" } },
      {
        type: "table",
        attrs: { grid: [2000], style: "Lined", borders: { top: border } },
        content: [
          {
            type: "tableRow",
            attrs: { exceptions: { borders: { left: border } } },
            content: [
              {
                type: "tableCell",
                attrs: { shading, borders: { bottom: border } },
                content: [paragraph("cell")],
              },
            ],
          },
        ],
      },
      paragraph("end"),
    ];
    const other = { ...THEME, colors: { ...THEME.colors, accent1: "0000AA", accent2: "AAAA00" } };
    const source = open(THEME, content).getDocument();
    const from = createEditor({
      document: {
        ...source,
        styles: [
          ...source.styles,
          { id: "Boxed", type: "paragraph", name: "Boxed", paragraph: { shading } },
          { id: "Lined", type: "table", name: "Lined", table: { borders: { bottom: border } } },
        ],
      } as FoliDocument,
    });
    const context = wordContext(from.state);
    if (!context) throw new Error("no context");
    const pastedInto = (theme: FoliDocument["theme"], mode: "source" | "styles") => {
      const { doc, envelope } = fitPaste(
        open(theme).state,
        from.getDocument().content,
        copiedDefinitions(context, from.state.doc),
        { mode },
      );
      const style = envelope.styles.find((s) => s.name === "Lined");
      return JSON.stringify([doc.toJSON(), style]);
    };
    const kept = pastedInto(other, "source");
    expect(kept).not.toMatch(/"theme(Color|Fill)/);
    expect(kept.match(/"color":"2F6F8F"/g)).toHaveLength(5);
    // The styled paragraph too: its style is this document's now.
    expect(kept.match(/"fill":"F4DDD8"/g)).toHaveLength(3);
    // In the same theme, or by this document's look, they follow it.
    for (const linked of [pastedInto(THEME, "source"), pastedInto(other, "styles")]) {
      expect(linked.match(/"themeColor":"accent1"/g)).toHaveLength(5);
      expect(linked.match(/"themeFill":"accent2"/g)).toHaveLength(2);
    }
  });
});

it("a linked underline on a drawing makes a document of schema 20 too", () => {
  const shape = {
    type: "shape",
    attrs: { geometry: "rect", width: 914400, height: 914400, fill: "112233", outline: null },
  };
  const marked = (themeColor?: string) =>
    createEditor({
      document: createDocument({
        type: "doc",
        content: [
          {
            type: "paragraph",
            content: [
              {
                ...shape,
                marks: [
                  {
                    type: "underline",
                    attrs: {
                      style: "single",
                      color: "2F6F8F",
                      ...(themeColor ? { themeColor } : {}),
                    },
                  },
                ],
              },
            ],
          },
        ],
      }),
    }).getDocument().schemaVersion;
  expect(marked()).toBeLessThan(20);
  expect(marked("accent1")).toBe(20);
});
