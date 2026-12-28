/**
 * Styles made, changed and deleted (Phase 50, ADR-0026), in the file and read back: a made style
 * is marked as not Word's own, one of Word's gets Word's priority, and the gallery's list
 * (schema 19) is `w:qFormat`.
 */
import {
  applyStyle,
  changeStyle,
  createDocument,
  createEditor,
  createStyle,
  deleteStyle,
  documentStyles,
  type Editor,
  type FoliDocument,
  type MarkJSON,
  styleDefinition,
} from "@folijs/core";
import { describe, expect, it } from "vitest";
import { exportDocx, importDocx } from "./index.js";
import { readPackage } from "./package.js";

const red: MarkJSON = { type: "color", attrs: { value: "FF0000" } };
const paragraph = (text: string, style?: string) => ({
  type: "paragraph",
  attrs: style ? { style } : {},
  content: [{ type: "text", text }],
});
const editorOf = (...content: ReturnType<typeof paragraph>[]): Editor =>
  createEditor({ document: createDocument({ type: "doc", content }) });

/** The file `editor` saves: its styles' XML by name, and the document it is read back as. */
async function saved(editor: Editor) {
  const bytes = await exportDocx(editor.getDocument() as FoliDocument);
  const xml = (await readPackage(bytes)).text("/word/styles.xml") ?? "";
  const styles = xml.match(/<w:style [\s\S]*?<\/w:style>/g) ?? [];
  const { document } = await importDocx(bytes);
  return {
    xml: (name: string) => styles.find((s) => s.includes(`<w:name w:val="${name}"/>`)) ?? "",
    document,
    again: createEditor({ document }),
  };
}

describe("styles in the file (50.2)", () => {
  it("a made style, linked, comes back as it was, and Word's own say what Word says of them", async () => {
    const editor = editorOf(paragraph("One"), paragraph("Two"));
    editor.select(2);
    editor.run(
      createStyle(
        {
          name: "Pull quote & more",
          type: "linked",
          next: "Normal",
          paragraph: { justification: "center" },
          run: [red],
        },
        { apply: true },
      ),
    );
    editor.run(createStyle({ name: "Term", type: "character", quick: false, run: [red] }));
    editor.run(applyStyle("Title"));
    const { xml, document, again } = await saved(editor);
    const made = xml("Pull quote &#38; more");
    expect(made).toContain('w:customStyle="1"');
    expect(made).toContain("<w:qFormat/>");
    expect(made).toMatch(/<w:link w:val="[^"]+"\/>/);
    // Its text's half is not a second style of the gallery.
    expect(xml("Pull quote &#38; more Char")).not.toContain("qFormat");
    expect(xml("Term")).toContain('w:customStyle="1"');
    expect(xml("Term")).not.toContain("qFormat");
    expect(xml("Title")).not.toContain("customStyle");
    expect(xml("Title")).toMatch(/<w:uiPriority w:val="10"\/><w:qFormat\/>/);
    // Read back, what the gallery shows is what the file says: schema 19 is not needed.
    expect(document.schemaVersion).toBeLessThan(19);
    const plain = (e: Editor) => documentStyles(e.state).filter((s) => s.inDocument);
    expect(plain(again)).toEqual(plain(editor));
    for (const { id } of plain(editor))
      expect(styleDefinition(again.state, id), id).toEqual(styleDefinition(editor.state, id));
  });

  it("a file's style put in the gallery or taken out of it, renamed and changed", async () => {
    const editor = editorOf(paragraph("One"));
    editor.run(createStyle({ name: "A", type: "paragraph" }));
    editor.run(createStyle({ name: "B", type: "paragraph", quick: false }));
    const { again } = await saved(editor);
    again.run(changeStyle("A", { quick: false, name: "A2" }));
    again.run(changeStyle("B", { quick: true, run: [red] }));
    const { xml, again: third } = await saved(again);
    expect(xml("A2")).not.toContain("qFormat");
    expect(xml("A")).toBe("");
    expect(xml("B")).toContain("<w:qFormat/>");
    expect(xml("B")).toContain('<w:color w:val="FF0000"/>');
    const quick = documentStyles(third.state).filter((s) => s.id === "A" || s.id === "B");
    expect(quick.map((s) => [s.name, s.quick])).toEqual([
      ["A2", false],
      ["B", true],
    ]);
  });

  it("a deleted style's paragraphs name a style that is not there, and the text stays", async () => {
    const editor = editorOf(paragraph("One"));
    editor.run(createStyle({ name: "A", type: "paragraph", run: [red] }, { apply: true }));
    editor.run(deleteStyle("A"));
    const { xml, again } = await saved(editor);
    expect(xml("A")).toBe("");
    expect(again.state.doc.textContent).toBe("One");
    expect(documentStyles(again.state).some((s) => s.id === "A")).toBe(false);
  });
});
