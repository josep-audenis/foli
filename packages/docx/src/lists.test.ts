/**
 * Lists made and changed (Phase 51, ADR-0027), in the file and read back: a level changed keeps
 * what else Word wrote in it, a restart is an override of its own `w:num`, a level and its style
 * name each other, and what is tracked is each paragraph's numbering.
 */
import { readFileSync } from "node:fs";
import {
  createDocument,
  createEditor,
  type Editor,
  listAt,
  MULTILEVEL_LIBRARY,
  restartNumbering,
  setListLook,
  setMultilevelList,
  setParagraphStyle,
} from "@folijs/core";
import { wordContext } from "@folijs/core/internal";
import { describe, expect, it } from "vitest";
import { exportDocx, importDocx } from "./index.js";
import { type DocxPackage, readPackage } from "./package.js";

const editorOf = (...texts: string[]): Editor =>
  createEditor({
    document: createDocument({
      type: "doc",
      content: texts.map((text) => ({ type: "paragraph", content: [{ type: "text", text }] })),
    }),
    author: "Ana",
  });
/** Puts the caret in block `from`, or selects from it to block `to`. */
function select(editor: Editor, from: number, to = from): void {
  const { doc } = editor.state;
  const start = (index: number) => {
    let pos = 1;
    for (let i = 0; i < index; i++) pos += doc.child(i).nodeSize;
    return pos;
  };
  editor.select(start(from), from === to ? start(to) : start(to) + doc.child(to).content.size);
}
const numbers = (editor: Editor) => {
  const attrs: Record<string, unknown>[] = [];
  editor.state.doc.descendants((node) => {
    if (node.type.name === "paragraph") attrs.push(node.attrs);
    return true;
  });
  const markers = wordContext(editor.state)?.resolver.markers(attrs) ?? [];
  return markers.map((m) => m?.text ?? null);
};
async function saved(editor: Editor, original?: DocxPackage) {
  const bytes = await exportDocx(editor.getDocument(), original);
  const files = await readPackage(bytes);
  const { document } = await importDocx(bytes);
  return {
    numbering: files.text("/word/numbering.xml") ?? "",
    styles: files.text("/word/styles.xml") ?? "",
    document: files.text("/word/document.xml") ?? "",
    again: createEditor({ document }),
  };
}

describe("lists in the file (51.6)", () => {
  it("a level of Word's changed keeps its ids, and the other levels their XML", async () => {
    const bytes = new Uint8Array(
      readFileSync(
        new URL("../../../corpus/word/02-services-agreement-redlined.docx", import.meta.url),
      ),
    );
    const editor = createEditor({ document: (await importDocx(bytes)).document });
    const at = numbers(editor).findIndex((n) => n && /\d/.test(n));
    let index = -1;
    let seen = -1;
    editor.state.doc.descendants((node, pos) => {
      if (node.type.name === "paragraph" && ++seen === at) index = pos;
      return true;
    });
    editor.select(index + 1);
    const level = listAt(editor.state)?.level ?? 0;
    expect(editor.run(setListLook({ format: "upperRoman", text: "%1)" }))).toBe(true);
    const wanted = numbers(editor);
    expect(wanted[at]).toBe("I)");
    const out = await saved(editor, await readPackage(bytes));
    expect(numbers(out.again)).toEqual(wanted);
    const before = (await readPackage(bytes)).text("/word/numbering.xml") ?? "";
    const levels = (xml: string): string[] => xml.match(/<w:lvl [\s\S]*?<\/w:lvl>/g) ?? [];
    const was: string[] = levels(before);
    const changed = levels(out.numbering).filter((l) => !was.includes(l));
    expect(changed).toHaveLength(1);
    expect(changed[0]).toContain(`w:ilvl="${level}"`);
    expect(changed[0]).toContain('<w:numFmt w:val="upperRoman"/>');
    expect(levels(out.numbering)).toHaveLength(was.length);
  });

  it("a contract's levels and its headings name each other", async () => {
    const editor = editorOf("Definitions", "Terms", "Agreement", "Annexes", "Duration");
    for (const [i, heading] of [1, 2, 3, 4, 1].entries()) {
      select(editor, i);
      editor.run(setParagraphStyle(`Heading${heading}`));
    }
    select(editor, 0);
    editor.run(setMultilevelList(MULTILEVEL_LIBRARY[3] ?? []));
    const wanted = ["1.", "1.1", "(a)", "(i)", "2."];
    expect(numbers(editor)).toEqual(wanted);
    const out = await saved(editor);
    expect(numbers(out.again)).toEqual(wanted);
    for (const level of [0, 1, 2, 3]) {
      expect(out.numbering).toMatch(
        new RegExp(
          `<w:lvl w:ilvl="${level}">(?:(?!</w:lvl>).)*<w:pStyle w:val="Heading${level + 1}"/>`,
        ),
      );
      expect(out.styles).toMatch(
        new RegExp(
          `w:styleId="Heading${level + 1}">(?:(?!</w:style>).)*<w:numPr><w:ilvl w:val="${level}"/><w:numId w:val="1"/>`,
        ),
      );
    }
    // The styles number them: no paragraph says it again.
    expect(out.document).not.toContain("<w:numPr>");
  });

  it("a list started again is a w:num of the same definition with a start of its own", async () => {
    const editor = editorOf("One", "Two", "Three");
    select(editor, 0, 2);
    editor.commands.toggleList("orderedList");
    select(editor, 1);
    editor.run(restartNumbering(7));
    expect(numbers(editor)).toEqual(["1.", "7.", "8."]);
    const out = await saved(editor);
    expect(numbers(out.again)).toEqual(["1.", "7.", "8."]);
    const [first, second] = [
      ...out.numbering.matchAll(/<w:num [\s\S]*?<w:abstractNumId w:val="(\d+)"/g),
    ]
      .slice(-2)
      .map((m) => m[1]);
    expect(second).toBe(first);
    expect(out.numbering).toContain('<w:startOverride w:val="7"/>');
  });

  it("a picture bullet given another character is that one, not the picture", async () => {
    const editor = editorOf("One");
    select(editor, 0);
    editor.commands.toggleList("bulletList");
    const document = editor.getDocument();
    const level = document.numbering.abstracts[0]?.levels[0] as { ext?: string };
    const ext = (await saved(editor)).numbering.match(/<w:lvl [\s\S]*?<\/w:lvl>/)?.[0] as string;
    level.ext = ext.replace("<w:lvlJc", '<w:lvlPicBulletId w:val="0"/><w:lvlJc');
    const picture = createEditor({ document });
    expect((await saved(picture)).numbering).toContain("lvlPicBulletId");
    select(picture, 0);
    expect(picture.run(setListLook({ format: "bullet", text: "–" }))).toBe(true);
    const out = await saved(picture);
    expect(out.numbering).toContain('<w:lvlText w:val="–"/>');
    expect(out.numbering).not.toContain("lvlPicBulletId");
  });

  it("while tracking, paragraphs put in a list or restarted say what they were", async () => {
    const editor = editorOf("One", "Two", "Three");
    editor.commands.setTrackChanges(true);
    select(editor, 0, 2);
    expect(editor.run(setListLook({ format: "lowerLetter", text: "%1)" }))).toBe(true);
    select(editor, 1);
    expect(editor.run(restartNumbering())).toBe(true);
    expect(numbers(editor)).toEqual(["a)", "a)", "b)"]);
    const out = await saved(editor);
    expect(out.document.match(/<w:pPrChange /g)).toHaveLength(3);
    expect(numbers(out.again)).toEqual(["a)", "a)", "b)"]);
    out.again.commands.rejectAllChanges();
    expect(numbers(out.again)).toEqual([null, null, null]);
    editor.commands.acceptAllChanges();
    expect(numbers(editor)).toEqual(["a)", "a)", "b)"]);
  });
});
