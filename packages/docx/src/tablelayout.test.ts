import {
  CellSelection,
  type Command,
  createDocument,
  createEditor,
  deleteCells,
  type Editor,
  insertCells,
  insertFormula,
  type NodeJSON,
  sort,
  splitCells,
  splitTable,
  tableToText,
  textToTable,
} from "@folijs/core";
import { describe, expect, it } from "vitest";
import { exportDocx, importDocx, readPackage } from "./index.js";

/** What Table Layout makes of a table, written to `.docx` and read back (Phase 53). */

const p = (text = "", ...more: NodeJSON[]): NodeJSON => ({
  type: "paragraph",
  content: [...(text ? [{ type: "text", text }] : []), ...more],
});
const CELLS = [
  ["b", "2"],
  ["a", "10"],
  ["c", ""],
];
/** As opened from a file: the commands act on tables that hold their XML too. */
const editorOf = async () => {
  const made = createDocument({
    type: "doc",
    content: [
      p("Before"),
      {
        type: "table",
        attrs: { grid: [3000, 2000] },
        content: CELLS.map((row, r) => ({
          type: "tableRow",
          content: row.map((text, c) => ({
            type: "tableCell",
            attrs: { width: { value: c ? 2000 : 3000, type: "dxa" } },
            content: [
              r === 1 && c === 0
                ? p(
                    "",
                    { type: "bookmarkStart", attrs: { id: 7, name: "Here" } },
                    { type: "text", text, marks: [{ type: "bold" }] },
                    { type: "bookmarkEnd", attrs: { id: 7 } },
                  )
                : p(text),
            ],
          })),
        })),
      },
      p("End"),
    ],
  });
  const { document } = await importDocx(await exportDocx(made));
  return createEditor({ document });
};
/** The model without the XML it came with. */
const plain = (content: NodeJSON): NodeJSON =>
  JSON.parse(
    JSON.stringify(content, (key, value) =>
      key === "ext" || key === "gridExt"
        ? undefined
        : key === "marks"
          ? value.filter((m: { type: string }) => m.type !== "runExt")
          : value,
    ),
  );
/** Selects the cell whose text is `text`. */
function cell(editor: Editor, text: string) {
  editor.state.doc.descendants((node, pos) => {
    if (node.type.name === "tableCell" && node.textContent === text)
      editor.dispatch(editor.state.tr.setSelection(CellSelection.create(editor.state.doc, pos)));
    return true;
  });
}
async function written(editor: Editor) {
  const document = editor.getDocument();
  const bytes = await exportDocx(document);
  const xml = (await readPackage(bytes)).text("/word/document.xml") ?? "";
  const back = await importDocx(bytes);
  expect(plain(back.document.content)).toEqual(plain(document.content));
  return xml;
}
/** The grid columns each `w:tr` covers: those before, its cells', those after. */
const covered = (xml: string) =>
  [...xml.matchAll(/<w:tr[ >].*?<\/w:tr>/gs)].map(([row]) => {
    const cells = (row.match(/<w:tc>/g) ?? []).length;
    const spans = [...row.matchAll(/<w:gridSpan w:val="(\d+)"/g)];
    const sides = [...row.matchAll(/<w:grid(?:Before|After) w:val="(\d+)"/g)];
    const sum = (found: RegExpMatchArray[]) => found.reduce((n, m) => n + Number(m[1]), 0);
    return cells - spans.length + sum(spans) + sum(sides);
  });

describe("Table Layout's commands in .docx", () => {
  it.each<[string, Command]>([
    ["sort", sort({ keys: [{ field: 0, type: "text" }] })],
    ["insert cells right", insertCells("right")],
    ["insert cells down", insertCells("down")],
    ["delete cells left", deleteCells("left")],
    ["delete cells up", deleteCells("up")],
    ["split cells", splitCells({ rows: 2, columns: 3 })],
    ["split table", splitTable],
    ["table to text", tableToText()],
  ])(
    "%s: read back as it is, each row the grid's columns, the bookmark still there",
    async (_, command) => {
      const editor = await editorOf();
      cell(editor, "b");
      if (command === splitTable) cell(editor, "a");
      expect(editor.run(command)).toBe(true);
      const xml = await written(editor);
      expect(xml.match(/w:name="Here"/g)).toHaveLength(1);
      for (const table of xml.match(/<w:tbl>.*?<\/w:tbl>/gs) ?? []) {
        const columns = (table.match(/<w:gridCol /g) ?? []).length;
        expect(covered(table).every((n) => n === columns)).toBe(true);
      }
    },
  );

  it("text made a table in Word's Table Grid", async () => {
    const editor = createEditor({
      document: createDocument({ type: "doc", content: [p("a;1"), p("b;2"), p("End")] }),
    });
    editor.select(1, 8);
    expect(editor.run(textToTable())).toBe(true);
    const xml = await written(editor);
    expect(xml).toContain('<w:tblStyle w:val="TableGrid"/>');
    expect(xml.match(/<w:gridCol /g)).toHaveLength(2);
  });

  it("a formula is Word's field: its code, its number format, its result", async () => {
    const editor = await editorOf();
    editor.state.doc.descendants((node, pos) => {
      if (node.isTextblock && !node.content.size) editor.select(pos + 1);
      return true;
    });
    expect(editor.run(insertFormula("=SUM(ABOVE)", "0.00"))).toBe(true);
    const xml = await written(editor);
    expect(xml).toMatch(
      /fldCharType="begin".*?<w:instrText[^>]*> ?=SUM\(ABOVE\) \\# "0\.00" ?<\/w:instrText>.*?fldCharType="separate".*?<w:t>12\.00<\/w:t>.*?fldCharType="end"/s,
    );
  });
});
