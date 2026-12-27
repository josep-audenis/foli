// @vitest-environment jsdom
/** Tables (48.1) and pictures (48.2) in pasted HTML. */
import {
  collab,
  createEditor,
  type EditorOptions,
  type FoliDocument,
  type NodeJSON,
  parseDocument,
  receiveTransaction,
  Step,
  sendableSteps,
  setTrackChanges,
  undo,
} from "@folijs/core";
import { afterEach, describe, expect, it, vi } from "vitest";
import mailChromium from "../fixtures/clipboard/mail-page-chromium-capture.html?raw";
import mailFirefox from "../fixtures/clipboard/mail-page-firefox-capture.html?raw";
import spreadsheet from "../fixtures/clipboard/spreadsheet-capture.html?raw";
import webChromium from "../fixtures/clipboard/web-page-chromium-capture.html?raw";
import webFirefox from "../fixtures/clipboard/web-page-firefox-capture.html?raw";
import wordHtml from "../fixtures/clipboard/word-capture.html?raw";
import wordRtf from "../fixtures/clipboard/word-capture-picture.rtf?raw";
import { dataType, pictureSize, rtfPictures } from "./clipboard-pictures.js";
import { inlineSheet, lengthOf } from "./clipboard-table.js";
import { EditorView, type EditorViewOptions } from "./view.js";

let view: EditorView | undefined;
const views: EditorView[] = [];
afterEach(() => {
  for (const made of views.splice(0)) {
    made.destroy();
    made.host.remove();
  }
  view = undefined;
});

/** An editor of one paragraph (`text`), Letter pages with 1 inch margins: 9360 twips of text. */
function mount(
  content: NodeJSON[] = [{ type: "paragraph" }],
  options: EditorViewOptions = {},
  more: Partial<EditorOptions> = {},
) {
  const host = document.createElement("div");
  document.body.append(host);
  const editor = createEditor({
    document: parseDocument({
      schemaVersion: 5,
      section: {
        pageSize: { width: 12240, height: 15840 },
        margins: { top: 1440, right: 1440, bottom: 1440, left: 1440 },
      },
      defaults: {},
      styles: [{ id: "Normal", type: "paragraph", name: "Normal", isDefault: true }],
      numbering: { abstracts: [], instances: [] },
      comments: [],
      content: { type: "doc", content },
    }),
    author: "Ada",
    ...more,
  });
  const made = new EditorView(host, editor, options);
  view = made;
  views.push(made);
  made.focus();
  const paste = (html: string, types: Record<string, string> = {}, into = made) =>
    into.paste({
      getData: (type) => (type === "text/html" ? html : (types[type] ?? "")),
    });
  const blocks = () => editor.getDocument().content.content as NodeJSON[];
  return { editor, view: made, paste, blocks };
}

const textOf = (node: NodeJSON): string => node.text ?? (node.content ?? []).map(textOf).join("");
/** A table as its cells' text, a row per line. */
const texts = (table: NodeJSON | undefined) =>
  (table?.content ?? []).map((row) => (row.content ?? []).map(textOf));
const cell = (table: NodeJSON | undefined, row: number, column: number) =>
  table?.content?.[row]?.content?.[column] as NodeJSON;
const table = (blocks: NodeJSON[]) => blocks.find((block) => block.type === "table") as NodeJSON;

/** jsdom loads no images: every one loads, at 40 by 20. Returns what undoes it. */
function loadImages(): () => void {
  vi.stubGlobal("Image", undefined);
  const src = vi.spyOn(HTMLImageElement.prototype, "src", "set").mockImplementation(function (
    this: HTMLImageElement,
    value: string,
  ) {
    this.setAttribute("src", value);
    Object.defineProperty(this, "naturalWidth", { value: 40, configurable: true });
    Object.defineProperty(this, "naturalHeight", { value: 20, configurable: true });
    queueMicrotask(() => this.onload?.(new Event("load")));
  });
  return () => {
    src.mockRestore();
    vi.unstubAllGlobals();
  };
}

const PNG =
  "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAAAAAA6fptVAAAACklEQVR4nGP4DwABAQEAG7buVgAAAABJRU5ErkJggg==";

describe("tables in pasted HTML", () => {
  it("are tables: rows, header row, spans, widths, shading, borders, alignment", () => {
    const { paste, blocks } = mount();
    paste(
      `<p>Before</p><table style="border-collapse:collapse"><colgroup><col width="120"><col style="width:72pt"><col width="1in"></colgroup>
        <thead><tr><th>Item</th><th style="text-align:right">Qty</th><th style="font-weight:normal">Note</th></tr></thead>
        <tbody>
        <tr style="background-color:#eeeeee"><td rowspan="2" valign="middle">A</td><td align="right" style="border:1px solid red">1</td><td bgcolor="yellow">x</td></tr>
        <tr><td colspan="2" style="background:#1f4e79;color:white;border-bottom:2px dashed #000"><b>wide</b></td></tr>
        </tbody></table><p>After</p>`,
    );
    const all = blocks();
    expect(all.map((b) => b.type)).toEqual(["paragraph", "table", "paragraph"]);
    const t = table(all);
    expect(t.attrs).toEqual({ style: "TableNormal", grid: [1800, 1440, 1440] });
    expect(texts(t)).toEqual([
      ["Item", "Qty", "Note"],
      ["A", "1", "x"],
      ["", "wide"],
    ]);
    expect(t.content?.map((row) => row.attrs)).toEqual([{ header: true }, undefined, undefined]);
    // Header cells: bold and centered, unless they say otherwise.
    expect(cell(t, 0, 0).content?.[0]).toMatchObject({
      attrs: { justification: "center" },
      content: [{ text: "Item", marks: [{ type: "bold" }] }],
    });
    expect(cell(t, 0, 1).content?.[0]?.attrs?.justification).toBe("right");
    expect(cell(t, 0, 2).content?.[0]?.content?.[0]?.marks).toBeUndefined();
    expect(cell(t, 1, 0).attrs).toMatchObject({
      vMerge: "restart",
      verticalAlign: "center",
      width: { value: 1800, type: "dxa" },
      shading: { fill: "EEEEEE" },
    });
    expect(cell(t, 2, 0).attrs?.vMerge).toBe("continue");
    const red = { style: "single", size: 6, space: 0, color: "FF0000" };
    expect(cell(t, 1, 1).attrs?.borders).toEqual({ top: red, left: red, bottom: red, right: red });
    expect(cell(t, 1, 2).attrs?.shading).toMatchObject({ fill: "FFFF00" });
    // White text on a color is read; single lines, as Word sets a table's text.
    const wide = cell(t, 2, 1);
    expect(wide.attrs).toMatchObject({
      gridSpan: 2,
      width: { value: 2880, type: "dxa" },
      borders: { bottom: { style: "dashed", size: 12, space: 0, color: "auto" } },
    });
    expect(wide.content?.[0]).toMatchObject({
      attrs: { spacing: { after: 0, line: 240 } },
      content: [{ marks: expect.arrayContaining([{ type: "color", attrs: { value: "FFFFFF" } }]) }],
    });
  });

  it("give columns without a width their text's, within the page's text", () => {
    const { paste, blocks } = mount();
    const long = "word ".repeat(60);
    paste(`<table border=1><tr><td>a</td><td>${long}</td><td>${long}</td></tr></table>`);
    const grid = table(blocks()).attrs?.grid as number[];
    expect(grid).toHaveLength(3);
    expect(grid[0]).toBeLessThan(grid[1] as number);
    expect(grid.reduce((a, b) => a + b, 0)).toBeLessThanOrEqual(9360);
    expect(grid[0]).toBe(480);
    // The old border attribute rules every cell.
    expect(Object.keys(cell(table(blocks()), 0, 0).attrs?.borders as object)).toHaveLength(4);
  });

  it("keep a table's own width only within the text's: a wider one is fitted by its columns", () => {
    for (const [width, expected] of [
      ["1200px", undefined],
      ["300px", { value: 4500, type: "dxa" }],
      ["100%", { value: 5000, type: "pct" }],
    ] as const) {
      const { paste, blocks } = mount();
      paste(`<table style="width:${width}"><tr><td>a</td><td>b</td></tr></table>`);
      expect(table(blocks()).attrs?.width).toEqual(expected);
      view?.destroy();
    }
  });

  it("read a spreadsheet's formats from its sheet's classes, and skip its hidden rows", () => {
    const { paste, blocks } = mount();
    paste(`<html xmlns:x="urn:schemas-microsoft-com:office:excel"><head><style><!--table
      {mso-displayed-decimal-separator:"\\.";}
      tr {mso-height-source:auto;}
      td {padding-top:1px; color:black; font-weight:400; text-align:general; vertical-align:bottom; border:none;}
      .xl65 {font-weight:700; text-align:center; border:.5pt solid windowtext; background:#FFC000; mso-pattern:black none;}
      --></style></head><body><table border=0 width=128 style='width:96pt'>
      <col width=64 span=2 style='width:48pt'>
      <tr height=20><td class=xl65 width=64>Head</td><td class=xl65 width=64>Total</td></tr>
      <tr height=20><td>Rent</td><td align=right>1.200,50</td></tr>
      <![if supportMisalignedColumns]><tr height=0 style='display:none'><td width=64></td><td></td></tr><![endif]>
      </table></body></html>`);
    // The table alone: rows pasted into a table fill its cells.
    const [t, ...rest] = blocks();
    expect(rest.map((b) => b.type)).toEqual(["paragraph"]);
    expect(texts(t)).toEqual([
      ["Head", "Total"],
      ["Rent", "1.200,50"],
    ]);
    expect(t?.attrs?.grid).toEqual([960, 960]);
    expect(cell(t, 0, 0).attrs).toMatchObject({
      shading: { fill: "FFC000" },
      verticalAlign: "bottom",
      borders: { top: { style: "single", size: 4, color: "auto" } },
    });
    expect(cell(t, 0, 0).content?.[0]).toMatchObject({
      attrs: { justification: "center" },
      content: [{ marks: [{ type: "bold" }] }],
    });
    expect(cell(t, 1, 1).content?.[0]?.attrs?.justification).toBe("right");
    expect(cell(t, 1, 0).attrs?.borders).toBeUndefined();
  });

  it("hold lists, headings, line breaks and tables in their cells", () => {
    const { paste, blocks } = mount();
    paste(
      `<table border=1><tr><td><ul><li>one</li><li>two</li></ul></td><td><h2>H</h2>text<br>more</td></tr>
       <tr><td><table border=1><tr><td>in</td><td>ner</td></tr></table><table border=1><tr><td>x</td><td>y</td></tr></table></td>
       <td>a<br style="page-break-before:always">b</td></tr></table>`,
    );
    const t = table(blocks());
    expect(cell(t, 0, 0).content?.map((b) => b.attrs?.numbering)).toEqual([
      expect.objectContaining({ level: 0 }),
      expect.objectContaining({ level: 0 }),
    ]);
    expect(cell(t, 0, 1).content?.map(textOf)).toEqual(["H", "textmore"]);
    // Tables next to each other are kept apart, and a cell ends with a paragraph.
    expect(cell(t, 1, 0).content?.map((b) => b.type)).toEqual([
      "table",
      "paragraph",
      "table",
      "paragraph",
    ]);
    // No page break in a cell: Word has none.
    expect(textOf(cell(t, 1, 1))).toBe("ab");
  });

  it("read what is not a grid as its text: a box around one cell, over 63 columns", () => {
    const one = mount([{ type: "paragraph", content: [{ type: "text", text: "Total: " }] }]);
    one.editor.dispatch(
      one.editor.state.tr.setSelection(
        (
          one.editor.state.selection.constructor as never as {
            create(doc: unknown, at: number): never;
          }
        ).create(one.editor.state.doc, 8),
      ),
    );
    one.paste("<table><tr><td>42</td></tr></table>");
    expect(one.blocks().map(textOf)).toEqual(["Total: 42"]);
    view?.destroy();
    const many = mount();
    many.paste(`<table><tr>${"<td>c</td>".repeat(64)}</tr></table>`);
    expect(many.blocks().filter((b) => b.type === "paragraph")).toHaveLength(64);
  });

  it("bound what the spans say, and read irregular rows", () => {
    const { paste, blocks } = mount();
    const started = performance.now();
    paste(
      `<table border=1><tr><td colspan="1000" rowspan="0">t</td></tr>
       <tr></tr><tr><td colspan=99999>u</td><td>v</td></tr></table>
       <table border=1><tr><td rowspan="65000">a</td><td>b</td><td>c</td></tr><tr><td>d</td></tr></table>`,
    );
    expect(performance.now() - started).toBeLessThan(2000);
    const tables = blocks().filter((b) => b.type === "table");
    expect(tables).toHaveLength(2);
    expect(texts(tables[1])).toEqual([
      ["a", "b", "c"],
      ["", "d"],
    ]);
    expect(tables[1]?.content?.[1]?.attrs).toEqual({ gridAfter: 1 });
  });

  it("are placed as a browser does: empty rows counted, spans ended with their section", () => {
    const read = (html: string) => {
      const { paste, blocks } = mount();
      paste(html);
      return table(blocks());
    };
    const empty = read(
      "<table border=1><tr><td rowspan=2>A<td rowspan=2>B</tr><tr></tr><tr><td>C<td>D</tr></table>",
    );
    expect(empty.attrs?.grid).toHaveLength(2);
    expect(texts(empty)).toEqual([
      ["A", "B"],
      ["C", "D"],
    ]);
    for (const down of ["5", "0"]) {
      const sections = read(
        `<table border=1><thead><tr><th rowspan=${down}>H<th>I</tr></thead><tbody><tr><td rowspan=${down}>A<td>B</tr><tr><td>C</tr></tbody><tfoot><tr><td>D<td>E</tr></tfoot></table>`,
      );
      expect(sections.attrs?.grid).toHaveLength(2);
      expect(texts(sections)).toEqual([
        ["H", "I"],
        ["A", "B"],
        ["", "C"],
        ["D", "E"],
      ]);
      expect(cell(sections, 0, 0).attrs?.vMerge).toBeUndefined();
      expect(cell(sections, 2, 0).attrs?.vMerge).toBe("continue");
    }
  });

  it("are their cells' text past 5000 cells written, however few the HTML has", () => {
    const rows = "<tr><td>x</tr>".repeat(120);
    const tall = "<td rowspan=65000>a".repeat(62);
    // Covered by the first row's cells; and left empty between the first column and the last.
    for (const first of [tall, `${"<td>a".repeat(62)}<td rowspan=65000>b`]) {
      const { paste, blocks } = mount();
      paste(`<table border=1><tr>${first}</tr>${rows}</table>`);
      expect(blocks().some((b) => b.type === "table")).toBe(false);
      expect(blocks().length).toBeGreaterThan(180);
    }
  });

  it("go in after, between and before a cell's text, with what is around them", () => {
    const grid = "<tr><td>NEW1</td><td>NEW2</td></tr>";
    const paragraph = (value: string): NodeJSON => ({
      type: "paragraph",
      content: [{ type: "text", text: value }],
    });
    for (const [html, before] of [
      [`<p>pre</p><table border=1>${grid}</table>`, "pre"],
      [`<table border=1><caption>Cap</caption>${grid}</table>`, "Cap"],
    ] as const)
      for (const tracked of [false, true])
        for (const [offset, around] of [
          [0, ["", "text"]],
          [2, ["te", "xt"]],
          [4, ["text", ""]],
        ] as const) {
          const { editor, paste, blocks } = mount([
            {
              type: "table",
              attrs: { grid: [9000] },
              content: [
                {
                  type: "tableRow",
                  content: [{ type: "tableCell", content: [paragraph("text")] }],
                },
              ],
            },
            { type: "paragraph" },
          ]);
          if (tracked) editor.run(setTrackChanges(true));
          // Past the table, its row, its cell and the paragraph's start.
          editor.select(4 + offset);
          const at = `${before}, ${offset}, ${tracked}`;
          expect(paste(html), at).toBe(true);
          const content = cell(table(blocks()), 0, 0).content ?? [];
          expect(texts(content.find((b) => b.type === "table")), at).toEqual([["NEW1", "NEW2"]]);
          expect(content.map(textOf).join("|"), at).toBe(
            [around[0], before, "NEW1NEW2", around[1]].filter((t, i) => t || i === 3).join("|"),
          );
          expect(content.at(-1)?.type, at).toBe("paragraph");
          const pasted = editor.getDocument();
          editor.run(undo);
          expect(textOf(cell(table(blocks()), 0, 0)), at).toBe("text");
          expect(() => parseDocument(pasted), at).not.toThrow();
        }
  });

  it("fill a table's cells when pasted in one, and are one undo step", () => {
    const { editor, paste, blocks } = mount();
    paste("<table border=1><tr><td>1</td><td>2</td></tr><tr><td>3</td><td>4</td></tr></table>");
    // The caret is after the table: into its first cell.
    const { state } = editor;
    editor.dispatch(
      state.tr.setSelection(
        (state.selection.constructor as never as { near(at: unknown): never }).near(
          state.doc.resolve(3),
        ),
      ),
    );
    paste("<table><tr><td>a</td><td>b</td></tr></table>");
    expect(texts(table(blocks()))).toEqual([
      ["a", "b"],
      ["3", "4"],
    ]);
    editor.run(undo);
    expect(texts(table(blocks()))[0]).toEqual(["1", "2"]);
    editor.run(undo);
    expect(blocks().map((b) => b.type)).toEqual(["paragraph"]);
  });

  it("are inserted rows while tracking", () => {
    const { editor, paste, blocks } = mount([
      { type: "paragraph", content: [{ type: "text", text: "Text" }] },
    ]);
    editor.run(setTrackChanges(true));
    paste("<table border=1><tr><td>1</td><td>2</td></tr></table>");
    const row = table(blocks()).content?.[0];
    expect(row?.attrs?.revision).toMatchObject({ insertion: { author: "Ada" } });
  });
});

describe("pictures in pasted HTML", () => {
  const pictures = (blocks: NodeJSON[]): NodeJSON[] =>
    blocks.flatMap((b) => (b.type === "picture" ? [b] : pictures(b.content ?? [])));

  it("keep an image the HTML holds, its size, alt text and link", () => {
    const { editor, paste, blocks } = mount();
    paste(
      `<p>See <a href="https://example.com/"><img src="${PNG}" width="200" height="100" alt="A chart"></a> and
       <img src="${PNG}" style="width:1500px;height:750px" alt=""></p>`,
    );
    const [first, second] = pictures(blocks());
    expect(first).toMatchObject({
      attrs: { width: 200 * 9525, height: 100 * 9525, alt: "A chart" },
      marks: [{ type: "link", attrs: { href: "https://example.com/" } }],
    });
    // No wider than the text (6.5 inches), its ratio kept; an empty alt text is decorative.
    expect(second?.attrs).toMatchObject({ width: 5943600, height: 2971800, decorative: true });
    const { resources } = editor.getDocument();
    expect(resources?.[String(first?.attrs?.resource)]).toEqual({
      contentType: "image/png",
      data: PNG,
    });
  });

  it("are boxes with their alt text for a web address, which is never fetched", () => {
    const { editor, paste, blocks } = mount();
    paste(
      `<p>a<img src="https://example.com/x.png" alt="Map" width=300 height=200><img src="cid:1"><img src="https://t.test/p.gif" width=1 height=1></p>`,
    );
    const found = pictures(blocks());
    expect(found.map((p) => p.attrs?.alt)).toEqual(["Map", undefined]);
    for (const picture of found) {
      const resource = editor.getDocument().resources?.[String(picture.attrs?.resource)];
      expect(resource?.url).toBeUndefined();
      expect(resource?.data).toMatch(/^data:image\/png/);
    }
    expect(JSON.stringify(editor.getDocument())).not.toContain("example.com");
  });

  it("ask the app for a web image and swap its box, outside the undo steps", async () => {
    const restore = loadImages();
    try {
      const webImage = vi.fn(async (url: string) =>
        url.endsWith("no.png") ? null : { src: `${url}?stored`, alt: "From the app" },
      );
      const { editor, paste, blocks } = mount(undefined, { webImage });
      paste(
        `<p><img src="https://example.com/a.png"><img src="https://example.com/b.png" alt="B" width=80><img src="https://example.com/no.png" alt="No"></p>`,
      );
      expect(webImage.mock.calls.map(([url]) => url)).toEqual([
        "https://example.com/a.png",
        "https://example.com/b.png",
        "https://example.com/no.png",
      ]);
      const urls = () =>
        pictures(blocks()).map(
          (p) => editor.getDocument().resources?.[String(p.attrs?.resource)]?.url,
        );
      expect(urls()).toEqual([undefined, undefined, undefined]);
      const stored = [
        "https://example.com/a.png?stored",
        "https://example.com/b.png?stored",
        undefined,
      ];
      await vi.waitFor(() => expect(urls()).toEqual(stored));
      expect(
        pictures(blocks()).map((p) => [p.attrs?.width, p.attrs?.height, p.attrs?.alt]),
      ).toEqual([
        [40 * 9525, 20 * 9525, "From the app"],
        [80 * 9525, 40 * 9525, "B"],
        [96 * 9525, 96 * 9525, "No"],
      ]);
      editor.run(undo);
      expect(pictures(blocks())).toEqual([]);
      const { redo } = await import("@folijs/core");
      editor.run(redo);
      expect(urls()).toEqual(stored);
    } finally {
      restore();
    }
  });

  /** An answer of the app's given when the test says so, by URL. */
  const pending = () => {
    const answers = new Map<string, (src: string | null) => void>();
    const webImage = vi.fn(
      (url: string) => new Promise<string | null>((resolve) => answers.set(url, resolve)),
    );
    return { webImage, answer: (url: string, src: string | null) => answers.get(url)?.(src) };
  };
  const settled = () => new Promise((resolve) => setTimeout(resolve, 80));
  const img = (name: string) =>
    `<p>x<img src="https://example.com/${name}" width=20 height=10></p>`;
  /** What each picture of a document shows: its URL, else its data. */
  const shown = (doc: FoliDocument, blocks = doc.content.content as NodeJSON[]) =>
    pictures(blocks).map((p) => {
      const resource = doc.resources?.[String(p.attrs?.resource)];
      return resource?.url ?? resource?.data;
    });

  it("stay each editor's own when two paste at once", () => {
    const other = PNG.replace("G7buVg", "G7buWg");
    const make = (clientID: number) =>
      mount(
        [{ type: "paragraph" }, { type: "paragraph" }],
        {},
        { plugins: [collab({ clientID })] },
      );
    const [a, b] = [make(1), make(2)];
    a.paste(`<p>a<img src="${PNG}" width=20 height=10></p>`);
    b.editor.select(3);
    b.paste(`<p>b<img src="${other}" width=20 height=10></p>`);
    const send = (from: typeof a, to: typeof a, id: number) => {
      const steps = (sendableSteps(from.editor.state)?.steps ?? []).map((step) =>
        Step.fromJSON(to.editor.state.schema, step.toJSON()),
      );
      const ids = steps.map(() => id);
      // Confirmed to the one that sent them, applied by the other under its own.
      from.editor.dispatch(receiveTransaction(from.editor.state, steps, ids));
      to.editor.dispatch(receiveTransaction(to.editor.state, steps, ids));
    };
    send(a, b, 1);
    send(b, a, 2);
    for (const { editor } of [a, b]) expect(shown(editor.getDocument())).toEqual([PNG, other]);
  });

  it("take no other paste's image: undone and pasted again, or in another document", async () => {
    const restore = loadImages();
    try {
      const { webImage, answer } = pending();
      const { editor, paste } = mount(undefined, { webImage });
      paste(img("one.png"));
      editor.run(undo);
      paste(img("two.png"));
      const [box] = shown(editor.getDocument());
      answer("https://example.com/one.png", "https://app.test/one");
      await settled();
      expect(shown(editor.getDocument())).toEqual([box]);
      expect(JSON.stringify(editor.getDocument())).not.toContain("app.test/one");
      answer("https://example.com/two.png", "https://app.test/two");
      await vi.waitFor(() => expect(shown(editor.getDocument())).toEqual(["https://app.test/two"]));

      // Another document with a box of its own, opened while an image is on its way.
      const elsewhere = mount();
      elsewhere.paste(img("three.png"));
      const open = elsewhere.editor.getDocument();
      const swap = mount(undefined, { webImage });
      swap.paste(img("four.png"));
      swap.editor.setDocument(open);
      answer("https://example.com/four.png", "https://app.test/four");
      await settled();
      expect(swap.editor.getDocument()).toEqual(open);
    } finally {
      restore();
    }
  });

  it("get their image in a header closed meanwhile, and in the body while a header is open", async () => {
    const restore = loadImages();
    try {
      const { webImage, answer } = pending();
      const { editor, view, paste } = mount(undefined, { webImage });
      paste(img("body.png"));
      expect(view.openStory("header", 0, true)).toBe(true);
      answer("https://example.com/body.png", "https://app.test/body");
      await vi.waitFor(() =>
        expect(shown(editor.getDocument())).toEqual(["https://app.test/body"]),
      );
      const story = (view as unknown as { mount: { view: EditorView } }).mount.view;
      expect(paste(img("header.png"), {}, story)).toBe(true);
      view.closeStory();
      answer("https://example.com/header.png", "https://app.test/header");
      await vi.waitFor(() => {
        const doc = editor.getDocument();
        const [header] = Object.values(doc.stories ?? {});
        expect(shown(doc, header?.content.content)).toEqual(["https://app.test/header"]);
      });
    } finally {
      restore();
    }
  });

  it("get their image after their view closed and the document changed", async () => {
    const restore = loadImages();
    try {
      const { webImage, answer } = pending();
      const { editor, view, paste } = mount(undefined, { webImage });
      const story = () => (view as unknown as { mount: { view: EditorView } }).mount.view;
      view.openStory("header", 0, true);
      paste(img("header.png"), {}, story());
      view.closeStory();
      view.openStory("header", 0, true);
      const [id] = Object.keys(editor.getDocument().stories ?? {});
      editor.story(id as string)?.commands.insertText("typed");
      answer("https://example.com/header.png", "https://app.test/header");
      await settled();
      const header = editor.getDocument().stories?.[id as string]?.content.content;
      expect(shown(editor.getDocument(), header)).toEqual(["https://app.test/header"]);
      expect(header?.map(textOf).join()).toContain("typed");
      view.closeStory();

      // Another view of the same editor in its place, as a change of layout makes.
      paste(img("body.png"));
      paste(img("late.png"));
      view.destroy();
      const host = document.createElement("div");
      document.body.append(host);
      views.push(new EditorView(host, editor, { webImage }));
      editor.commands.insertText("typed");
      answer("https://example.com/body.png", "https://app.test/body");
      await settled();
      expect(shown(editor.getDocument())).toContain("https://app.test/body");

      // Another document in the editor: untouched, and nothing thrown (Vitest fails on an error in a timer).
      const open = mount().editor.getDocument();
      editor.setDocument(open);
      answer("https://example.com/late.png", "https://app.test/late");
      await settled();
      expect(editor.getDocument()).toEqual(open);
    } finally {
      restore();
    }
  });

  it("get their image in a view made read-only since: the paste was allowed", async () => {
    const restore = loadImages();
    try {
      const { webImage, answer } = pending();
      const { editor, view, paste } = mount(undefined, { webImage });
      paste(img("one.png"));
      view.setOptions({ editable: false });
      answer("https://example.com/one.png", "https://app.test/one");
      await vi.waitFor(() => expect(shown(editor.getDocument())).toEqual(["https://app.test/one"]));
    } finally {
      restore();
    }
  });

  it("of the HTML's own without a size are kept once each, at their own size", {
    timeout: 30_000,
  }, async () => {
    const restore = loadImages();
    const warn = vi.spyOn(console, "warn").mockImplementation(() => {});
    try {
      const { editor, paste } = mount();
      // 2.7 MB each: 8.1 of the 10 a document takes.
      const images = ["A", "B", "C"].map((c) => `data:image/png;base64,${c.repeat(3_600_000)}`);
      paste(images.map((src) => `<p>x<img src="${src}"></p>`).join(""));
      const found = () => pictures(editor.getDocument().content.content as NodeJSON[]);
      await vi.waitFor(
        () =>
          expect(found().map((p) => [p.attrs?.width, p.attrs?.height])).toEqual(
            Array(3).fill([40 * 9525, 20 * 9525]),
          ),
        { timeout: 20_000 },
      );
      const { resources = {} } = editor.getDocument();
      expect(Object.keys(resources)).toHaveLength(3);
      // Compared by a boolean: a difference of megabytes is not printed.
      expect(
        found().every((p, i) => resources[String(p.attrs?.resource)]?.data === images[i]),
      ).toBe(true);
      expect(warn).not.toHaveBeenCalled();
    } finally {
      warn.mockRestore();
      restore();
    }
  });

  it("whose address fails are boxes, said once an address", async () => {
    const warn = vi.spyOn(console, "warn").mockImplementation(() => {});
    const webImage = vi.fn(async () => {
      throw new Error("offline");
    });
    const { paste } = mount(undefined, { webImage });
    paste(img("same.png").repeat(3) + img("other.png"));
    await settled();
    expect(warn).toHaveBeenCalledTimes(2);
    warn.mockRestore();
  });

  it("ask the app once for an image shown many times, and keep it once", async () => {
    const restore = loadImages();
    try {
      // Not the pixel a box is where there is no canvas.
      const image = PNG.replace("G7buVg", "G7buWg");
      const webImage = vi.fn(async (_url: string) => image);
      const { editor, paste } = mount(undefined, { webImage });
      paste(img("same.png").repeat(3) + img("other.png"));
      expect(webImage).toHaveBeenCalledTimes(2);
      await vi.waitFor(() => expect(shown(editor.getDocument())).toEqual(Array(4).fill(image)));
      const keys = pictures(editor.getDocument().content.content as NodeJSON[]).map((p) =>
        String(p.attrs?.resource),
      );
      expect(new Set(keys.slice(0, 3)).size).toBe(1);
    } finally {
      restore();
    }
  });

  it("are kept in the document when `upload` fails, as far as it takes them", async () => {
    const restore = loadImages();
    const warn = vi.spyOn(console, "warn").mockImplementation(() => {});
    try {
      const upload = vi.fn(async () => {
        throw new Error("offline");
      });
      const { editor, paste } = mount(undefined, { upload });
      // Not the pixel a box is where there is no canvas.
      const image = PNG.replace("G7buVg", "G7buWg");
      const large = `data:image/png;base64,${"A".repeat(4_100_000)}`;
      paste(
        `<p>x<img src="${image}" width=20 height=10><img src="${large}" width=20 height=10></p>`,
      );
      const [, box] = shown(editor.getDocument());
      await vi.waitFor(() => expect(shown(editor.getDocument())[0]).toBe(image));
      await settled();
      expect(shown(editor.getDocument())).toEqual([image, box]);
      expect(warn).toHaveBeenCalled();
    } finally {
      warn.mockRestore();
      restore();
    }
  });

  it("take Word's from the RTF beside its HTML, when it has as many", () => {
    const bytes = [...atob(PNG.slice(PNG.indexOf(",") + 1))]
      .map((c) => c.charCodeAt(0).toString(16).padStart(2, "0"))
      .join("");
    const pict = `{\\*\\shppict{\\pict{\\*\\picprop\\shplid1025{\\sp{\\sn pib}{\\sv x\\}y}}}\\picscalex100\\picw26\\pich26\\picwgoal15\\pichgoal15\\pngblip\\bliptag-12{\\*\\blipuid 0a0b}${bytes.slice(0, 40)}\r\n${bytes.slice(40)}}}{\\nonshppict{\\pict\\wmetafile8 0100}}`;
    const rtf = `{\\rtf1 Text ${pict} more {\\*\\shppict{\\pict\\emfblip 0100}}}`;
    expect(rtfPictures(rtf)).toEqual([PNG, null]);
    expect(rtfPictures("{\\*\\shppict{\\pict\\pngblip 00")).toEqual([]);
    const html = `<p>x<img width=20 height=10 src="file:///C:/Temp/msohtmlclip1/01/clip_image002.png" alt="Logo"></p>`;
    const { editor, paste } = mount();
    paste(html, { "text/rtf": `{\\rtf1 ${pict}}` });
    expect(Object.values(editor.getDocument().resources ?? {})).toEqual([
      { contentType: "image/png", data: PNG },
    ]);
    view?.destroy();
    // Another number of pictures: none is taken for another.
    const other = mount();
    other.paste(html, { "text/rtf": rtf });
    expect(Object.values(other.editor.getDocument().resources ?? {})[0]?.data).not.toBe(undefined);
    expect(JSON.stringify(other.editor.getDocument())).not.toContain("file:");
  });

  it("are not kept past 3 MB each: a box, said once in the console", () => {
    const warn = vi.spyOn(console, "warn").mockImplementation(() => {});
    const { editor, paste } = mount();
    paste(`<p>x<img width=20 height=10 src="data:image/png;base64,${"A".repeat(4_100_000)}"></p>`);
    expect(JSON.stringify(editor.getDocument()).length).toBeLessThan(20_000);
    expect(warn).toHaveBeenCalledWith(expect.stringContaining("1 pasted image"));
    warn.mockRestore();
  });
});

describe("hostile clipboard content is read in time in proportion to its size", () => {
  const within = (limit: number, run: () => void) => {
    const started = performance.now();
    run();
    expect(performance.now() - started).toBeLessThan(limit);
  };

  it("many rules for one selector, and many cells they are for", { timeout: 30_000 }, () => {
    const html = `<style>${"td{color:red}".repeat(12_000)}</style><table>${"<tr><td>x".repeat(12_000)}</table>`;
    const parsed = new DOMParser().parseFromString(html, "text/html");
    within(10_000, () => inlineSheet(parsed));
    const cells = [...parsed.querySelectorAll("td")];
    const written = cells.reduce((sum, c) => sum + (c.getAttribute("style")?.length ?? 0), 0);
    expect(written).toBeLessThanOrEqual(4_000_000);
  });

  it("many RTF pictures without an image", { timeout: 30_000 }, () => {
    within(10_000, () =>
      expect(rtfPictures(`{\\rtf1 ${"{\\*\\shppict}".repeat(100_000)}}`)).toEqual([]),
    );
  });

  it("a length of many spaces", { timeout: 30_000 }, () => {
    within(5000, () =>
      expect(lengthOf(`${" ".repeat(200_000)}x${" ".repeat(200_000)}y`)).toBe(null),
    );
    expect(lengthOf("  120px  ")).toEqual({ value: 1800, type: "dxa" });
  });
});

describe("clipboard captures", () => {
  const pictures = (blocks: NodeJSON[]): NodeJSON[] =>
    blocks.flatMap((b) => (b.type === "picture" ? [b] : pictures(b.content ?? [])));
  const kinds = (blocks: NodeJSON[]) => blocks.map((b) => [b.type, textOf(b)]);

  it("Word: heading, list, table, picture", () => {
    const { editor, paste, blocks } = mount();
    paste(wordHtml);
    const all = blocks();
    expect(kinds(all).map(([type, text]) => (type === "table" ? type : text))).toEqual([
      "Harbour garden plan",
      "Plant beans in rows, then water them.",
      "Spade",
      "Bucket",
      "table",
      "",
      "",
      "The end.",
    ]);
    expect(all[2]?.attrs?.numbering).toMatchObject({ level: 0 });
    const t = table(all);
    expect(texts(t)).toEqual([
      ["Crop", "Rows", "Notes"],
      ["Beans", "4", "Sun"],
      ["Peas", "12", "Shade"],
      ["Total for the plot"],
    ]);
    // 141.7 pt and 5 cm: Word's own three columns, within its rounding.
    const grid = (t.attrs as { grid: number[] }).grid;
    expect(grid).toHaveLength(3);
    for (const width of grid) expect(Math.abs(width - 2834)).toBeLessThan(3);
    expect(t.content?.[0]?.attrs).toMatchObject({ header: true });
    expect(cell(t, 0, 0).attrs).toMatchObject({
      shading: { fill: "ADD8E6" },
      borders: { top: { style: "single", size: 4, color: "auto" } },
    });
    expect(cell(t, 1, 1).content?.[0]?.attrs?.justification).toBe("right");
    expect(cell(t, 3, 0).attrs?.gridSpan).toBe(3);
    const [picture] = pictures(all);
    expect(picture?.attrs).toMatchObject({ width: 609600, height: 457200, alt: "A green square" });
    // Word calls its JPEG a PNG: kept under what it is.
    const resource = editor.getDocument().resources?.[String(picture?.attrs?.resource)];
    expect(resource?.contentType).toBe("image/jpeg");
    expect(resource?.data).toMatch(/^data:image\/jpeg;base64,\/9j\//);
  });

  it("Word: a picture its HTML only names as a file is read from the RTF beside it", () => {
    const { editor, paste, blocks } = mount();
    paste(
      wordHtml.replace(
        /src="data:[^"]*"/,
        'src="file:///C:/Users/user/AppData/Local/Temp/msohtmlclip1/01/clip_image001.png"',
      ),
      { "text/rtf": wordRtf },
    );
    const resource =
      editor.getDocument().resources?.[String(pictures(blocks())[0]?.attrs?.resource)];
    expect(resource?.contentType).toBe("image/png");
    expect(atob(resource?.data?.split(",")[1] ?? "").slice(16, 24)).toBe("\0\0\0\x08\0\0\0\x06");
  });

  it("a spreadsheet: a merged title, header colors, borders, numbers to the right", () => {
    const { paste, blocks } = mount();
    paste(spreadsheet);
    const t = table(blocks());
    expect(texts(t)).toEqual([
      ["Seed order"],
      ["Crop", "Packets", "Price"],
      ["Beans", "4", "3"],
      ["Peas", "12", "2"],
    ]);
    expect(t.attrs?.grid).toEqual([2240, 960, 960]);
    expect(cell(t, 0, 0).attrs?.gridSpan).toBe(3);
    expect(cell(t, 1, 0).attrs).toMatchObject({
      shading: { fill: "ADD8E6" },
      borders: { top: { style: "single", size: 4 } },
    });
    expect(cell(t, 2, 1).content?.[0]?.attrs?.justification).toBe("right");
  });

  it.each([
    ["Chromium", webChromium],
    ["Firefox", webFirefox],
  ])("a web page, from %s: table, picture, list", (browser, html) => {
    const { paste, blocks } = mount();
    paste(html);
    const all = blocks();
    const t = table(all);
    expect(texts(t)).toEqual([
      ["Crop", "Rows", "Notes"],
      ["Beans", "4", "Sun"],
      ["Peas", "12", ""],
      ["Counted in spring"],
    ]);
    expect(t.content?.[0]?.attrs).toMatchObject({ header: true });
    expect(cell(t, 2, 2).attrs?.vMerge).toBe("continue");
    // Firefox does not copy what the page's style sheet says.
    if (browser === "Chromium")
      expect(cell(t, 0, 0).attrs).toMatchObject({
        shading: { fill: "DDE8F0" },
        borders: { top: { style: "single", color: "999999" } },
      });
    expect(pictures(all).map((p) => [p.attrs?.alt, p.attrs?.width])).toEqual([
      ["A green square", 64 * 9525],
      ["Garden map", 120 * 9525],
    ]);
    expect(all.filter((b) => b.attrs?.numbering).map(textOf)).toEqual(["Spade", "Bucket", "Small"]);
  });

  it.each([
    ["Chromium", mailChromium],
    ["Firefox", mailFirefox],
  ])("a mail read in a browser, from %s: its layout tables are its text", (_, html) => {
    const { paste, blocks } = mount();
    paste(html);
    const all = blocks();
    expect(all.filter((b) => b.type !== "table").map(textOf)).toEqual(
      expect.arrayContaining([
        "Hello gardeners,",
        "Your seed order is ready.",
        "The harbour garden team",
      ]),
    );
    expect(texts(table(all))).toEqual([
      ["Crop", "Packets"],
      ["Beans", "4"],
    ]);
    expect(pictures(all)).toEqual([]);
  });
});

describe("lengths and sizes", () => {
  it("reads CSS and HTML lengths", () => {
    expect(lengthOf("120")).toEqual({ value: 1800, type: "dxa" });
    expect(lengthOf(".5pt")).toEqual({ value: 10, type: "dxa" });
    expect(lengthOf("48pt")).toEqual({ value: 960, type: "dxa" });
    expect(lengthOf("33.3%")).toEqual({ value: 1665, type: "pct" });
    for (const bad of ["", "auto", "calc(1px + 2px)", "0", "-3px", "1e9px", "10vw", null])
      expect(lengthOf(bad)).toBeNull();
  });
  it("sizes a picture from what is known of it", () => {
    const natural = { width: 400, height: 200 };
    expect(pictureSize({ width: 100 }, 9360, natural)).toEqual({ width: 952500, height: 476250 });
    expect(pictureSize({ height: 100 }, 9360, natural)).toEqual({ width: 1905000, height: 952500 });
    expect(dataType("data:image/JPG;base64,x")).toBe("image/jpeg");
  });
});
