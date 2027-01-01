import { describe, expect, it } from "vitest";
import type { NodeJSON } from "../model/index.js";
import type { FoliDocument } from "../v3/document.js";
import {
  type AccessibilityIssue,
  type AccessibilityIssueKind,
  checkAccessibility,
  contrastRatio,
  fixAccessibility,
} from "./accessibility.js";
import { createEditor, type Editor } from "./editor.js";
import { undo } from "./history.js";
import { protectDocument } from "./protection.js";

type Json = Record<string, unknown>;
const t = (text: string, ...marks: Json[]): NodeJSON =>
  ({ type: "text", text, ...(marks.length ? { marks } : {}) }) as unknown as NodeJSON;
const p = (attrs: Json, ...content: (NodeJSON | string)[]): NodeJSON => ({
  type: "paragraph",
  attrs,
  content: content.map((c) => (typeof c === "string" ? t(c) : c)),
});
const row = (attrs: Json, ...cells: (NodeJSON | string)[]): NodeJSON => ({
  type: "tableRow",
  attrs,
  content: cells.map((c) =>
    typeof c === "string" ? { type: "tableCell", content: [p({}, c)] } : c,
  ),
});
const table = (attrs: Json, ...rows: NodeJSON[]): NodeJSON => ({
  type: "table",
  attrs,
  content: rows,
});
const color = (value: string): Json => ({ type: "color", attrs: { value } });
const picture = (attrs: Json = {}): NodeJSON => ({
  type: "picture",
  attrs: { resource: "r", width: 914400, height: 914400, ...attrs },
});
const deleted = { id: 5, author: "Ana", date: "2026-01-02T10:00:00Z" };
const heading = (n: number) => ({
  id: `H${n}`,
  type: "paragraph",
  name: `heading ${n}`,
  paragraph: { outlineLevel: n - 1 },
});

const doc = (content: NodeJSON[], more: Json = {}): FoliDocument =>
  ({
    schemaVersion: 20,
    section: {},
    properties: { title: "A title" },
    defaults: { run: [{ type: "lang", attrs: { value: "en-GB" } }] },
    styles: [
      { id: "Normal", type: "paragraph", name: "Normal", isDefault: true },
      heading(1),
      heading(2),
      heading(3),
      {
        id: "Dark",
        type: "table",
        name: "Dark",
        conditions: [{ type: "firstRow", cell: { shading: { pattern: "clear", fill: "202020" } } }],
      },
    ],
    numbering: { abstracts: [], instances: [] },
    comments: [],
    content: { type: "doc", content },
    resources: { r: { contentType: "image/png", url: "x.png" } },
    ...more,
  }) as unknown as FoliDocument;
const open = (content: NodeJSON[], more: Json = {}, options: Json = {}): Editor =>
  createEditor({ document: doc(content, more), ...options });
const found = (editor: Editor, kind?: AccessibilityIssueKind): AccessibilityIssue[] =>
  checkAccessibility(editor.state).filter((i) => !kind || i.kind === kind);
const kinds = (editor: Editor) => found(editor).map((i) => i.kind);

describe("checkAccessibility", () => {
  it("finds nothing in a document that reads well", () => {
    expect(
      found(
        open([
          p({ style: "H1" }, "One"),
          p({ style: "H2" }, "Two"),
          p({}, t("gray", color("595959")), picture({ alt: "A dog" })),
          table({}, row({ header: true }, "Name", "Age"), row({}, "Ana", "3")),
          p({ style: "H1" }, "Three"),
        ]),
      ),
    ).toEqual([]);
  });

  it("finds objects without alt text, but for decorative ones and boxes with text", () => {
    const shape = (attrs: Json): NodeJSON => ({
      type: "shape",
      attrs: { width: 9525, height: 9525, ...attrs },
    });
    const editor = open(
      [
        p({}, picture({ title: "Logo" }), picture({ alt: " " }), picture({ decorative: true })),
        p({}, shape({}), shape({ alt: "Arrow" }), shape({ story: "textbox:1" })),
        p({}, { ...picture(), marks: [{ type: "deletion", attrs: deleted }] }),
      ],
      {
        stories: {
          "textbox:1": {
            kind: "textBox",
            content: { type: "doc", content: [p({}, "In", picture())] },
          },
          h: { kind: "header", content: { type: "doc", content: [p({}, picture())] } },
        },
        section: { headers: { default: "h" } },
      },
    );
    expect(found(editor).map((i) => [i.kind, i.object, i.text, i.part])).toEqual([
      ["altText", "picture", "Logo", "body"],
      ["altText", "picture", "", "body"],
      ["altText", "shape", "", "body"],
      ["altText", "picture", "", "textBox"],
      ["altText", "picture", "", "header"],
    ]);
    for (const issue of found(editor)) expect(issue.severity).toBe("error");
  });

  it("finds tables without a header row, and merged cells", () => {
    const spans = { type: "tableCell", attrs: { gridSpan: 2 }, content: [p({}, "Both")] };
    const editor = open([
      table({}, row({}, "Name", "Age"), row({}, "Ana", "3")),
      p({}, "x"),
      // One row, or one column, places what is in it.
      table({}, row({}, "a", "b")),
      p({}, "x"),
      table({}, row({}, "a"), row({}, "b")),
      p({}, "x"),
      table({}, row({ header: true }, "a", "b"), row({}, spans as NodeJSON)),
      p({}, "x"),
      // The row left once the change is accepted is the first.
      table(
        {},
        row({ revision: { deletion: deleted } }, "a", "b"),
        row({ header: true }, "c", "d"),
        row({}, "e", "f"),
      ),
      p({}, "x"),
    ]);
    expect(found(editor).map((i) => [i.kind, i.text])).toEqual([
      ["tableHeader", "Name Age Ana 3"],
      ["mergedCells", "a b Both"],
    ]);
  });

  it("finds headings that skip a level, in the body only, whatever is between", () => {
    const editor = open([
      p({ style: "H2" }, "Starts here"),
      p({ style: "H3" }, "Next"),
      p({ style: "H1" }, "Up again"),
      p({ style: "H3" }),
      p({}, "Text"),
      p({ style: "H3" }, "Too deep"),
    ]);
    expect(found(editor)).toMatchObject([
      { kind: "skippedHeading", text: "Too deep", level: 3, expected: 2, severity: "tip" },
    ]);
  });

  it("finds weak contrast against what is really behind the text", () => {
    expect(contrastRatio("000000", "FFFFFF")).toBeCloseTo(21);
    const gray = t("gray", color("999999"));
    const white = t("white", color("FFFFFF"));
    const shaded = { shading: { pattern: "clear", fill: "1F3864" } };
    const editor = open([
      p({}, gray, t(" automatic"), t("same", color("999999"))),
      p(shaded, white, t("dark", color("202020"))),
      p({}, t("high", color("FFFF00"), { type: "highlight", attrs: { value: "black" } })),
      p(
        {},
        t("own", color("FFFFFF"), { type: "shading", attrs: { pattern: "clear", fill: "EEEEEE" } }),
      ),
      // Large text needs less, and text nobody sees nothing.
      p({}, t("large", color("888888"), { type: "fontSize", attrs: { value: 36 } })),
      p({}, t("hidden", color("FFFFFF"), { type: "hidden" })),
      table(
        { style: "Dark", look: { firstRow: true } },
        row({ header: true }, { type: "tableCell", content: [p({}, white)] }, "b"),
        row({}, { type: "tableCell", content: [p({}, white)] }, "b"),
      ),
      p({}, "x"),
    ]);
    expect(found(editor).map((i) => [i.kind, i.text, i.color, i.background])).toEqual([
      ["contrast", "gray", "999999", "FFFFFF"],
      ["contrast", "same", "999999", "FFFFFF"],
      ["contrast", "dark", "202020", "1F3864"],
      ["contrast", "own", "FFFFFF", "EEEEEE"],
      ["contrast", "white", "FFFFFF", "FFFFFF"],
    ]);
    expect(found(editor)[0]?.ratio).toBeCloseTo(2.85, 1);
  });

  it("reads a theme's color, the page's and a box's", () => {
    const box: NodeJSON = {
      type: "textBox",
      attrs: { story: "textbox:1", width: 9525, height: 9525, fill: "303030" },
    };
    const inside = [p({}, t("white", color("FFFFFF")), t("dark", color("000000")))];
    const editor = open(
      [
        p({}, box, t("on the page", color("FFFFFF"))),
        p({}, t("themed", { type: "color", attrs: { value: "000000", themeColor: "accent1" } })),
      ],
      {
        settings: { background: { color: "101010" } },
        stories: {
          "textbox:1": { kind: "textBox", content: { type: "doc", content: inside } },
        },
      },
    );
    // Without a theme in the document, the color the file gives.
    expect(found(editor).map((i) => [i.text, i.background])).toEqual([
      ["themed", "101010"],
      ["dark", "303030"],
    ]);
  });

  it("finds links that say nothing, in any of Foli's languages", () => {
    const link = (href: string) => ({ type: "link", attrs: { href } });
    const a = link("https://a.example/");
    const editor = open([
      p({}, "See ", t("click ", a), t("HERE", a, { type: "bold" }), "."),
      p({}, t("haz clic aquí »", a), " ", t("the 2026 report", a), " ", t("https://a.example", a)),
      p({}, t("…", a), { ...picture({ alt: "Report" }), marks: [link("https://b.example/")] }),
    ] as NodeJSON[]);
    expect(found(editor).map((i) => [i.kind, i.text])).toEqual([
      ["linkText", "click HERE"],
      ["linkText", "haz clic aquí »"],
      ["linkText", "…"],
    ]);
    // A bookmark's end in a link does not cut it in two.
    const mark = (type: string) => ({
      type,
      attrs: { id: 0, ...(type.endsWith("Start") ? { name: "b" } : {}) },
    });
    const cut = [t("More ", a), mark("bookmarkStart"), t("on pricing", a), mark("bookmarkEnd")];
    expect(found(open([p({}, ...(cut as NodeJSON[]))]))).toEqual([]);
  });

  it("finds a document without a title, or text in no language, once", () => {
    const editor = open([p({}, "One"), p({}, "Two")], { properties: {}, defaults: {} });
    expect(kinds(editor)).toEqual(["title", "language"]);
  });
});

describe("fixAccessibility", () => {
  const first = (editor: Editor, kind: AccessibilityIssueKind) =>
    found(editor, kind)[0] as AccessibilityIssue;

  it("fixes each with one undo, the selection where it was", () => {
    const editor = open(
      [
        p({}, "Start ", picture()),
        table({}, row({}, "Name", "Age"), row({}, "Ana", "3")),
        p({ style: "H1" }, "One"),
        p({ style: "H3" }, "Deep"),
        p({ shading: { pattern: "clear", fill: "000000" } }, t("dark", color("222222"))),
      ],
      { properties: {} },
    );
    editor.select(3);
    const before = JSON.stringify(editor.getDocument());
    const fixes = {
      title: { title: "Report" },
      altText: { alt: "A dog" },
      tableHeader: {},
      skippedHeading: {},
      contrast: {},
    } as const;
    for (const [kind, fix] of Object.entries(fixes)) {
      expect(
        fixAccessibility(editor, first(editor, kind as AccessibilityIssueKind), fix),
        kind,
      ).toBe(true);
      expect(found(editor, kind as AccessibilityIssueKind), kind).toEqual([]);
      expect(editor.state.selection.from).toBe(3);
      editor.run(undo);
      expect(JSON.stringify(editor.getDocument()), kind).toBe(before);
    }
  });

  it("gives the table its header row, not one in its first cell", () => {
    const inner = table({}, row({}, "in", "side"), row({}, "a", "b"));
    const cell = { type: "tableCell", content: [inner, p({}, "after")] } as unknown as NodeJSON;
    const editor = open([table({}, row({}, cell, "x"), row({}, "1", "2")), p({}, "End")]);
    const [outer, other] = found(editor, "tableHeader");
    expect(fixAccessibility(editor, outer as AccessibilityIssue)).toBe(true);
    expect(editor.state.doc.child(0).child(0).attrs.header).toBe(true);
    expect(found(editor, "tableHeader")).toEqual([other]);
  });

  it("does nothing for what has changed meanwhile, or takes a person", () => {
    const editor = open([p({}, "Start ", picture())]);
    const issue = first(editor, "altText");
    expect(fixAccessibility(editor, issue, { alt: "" })).toBe(false);
    editor.select(1);
    editor.commands.insertText("More ");
    expect(fixAccessibility(editor, issue, { alt: "A dog" })).toBe(false);
    expect(fixAccessibility(editor, first(editor, "altText"), { decorative: true })).toBe(true);
    const text = open([p({}, t("here", { type: "link", attrs: { href: "https://a.example/" } }))]);
    expect(fixAccessibility(text, first(text, "linkText"))).toBe(false);
  });

  it("tracks what Word tracks, in a header too, and obeys protection", async () => {
    const content = [p({}, t("faint", color("DDDDDD")))];
    const editor = open(
      [p({}, "Body")],
      {
        stories: { h: { kind: "header", content: { type: "doc", content } } },
        section: { headers: { default: "h" } },
      },
      { trackChanges: true, author: "Ana" },
    );
    const issue = first(editor, "contrast");
    expect(issue.story).toBe("h");
    expect(fixAccessibility(editor, issue)).toBe(true);
    const header = JSON.stringify(editor.getDocument().stories?.h);
    expect(header).toContain('"formatChange"');
    expect(header).toContain('"000000"');
    editor.run(undo);
    expect(JSON.stringify(editor.getDocument().stories?.h)).not.toContain("formatChange");
    await protectDocument(editor, "readOnly");
    expect(fixAccessibility(editor, first(editor, "contrast"))).toBe(false);
  });
});
