import { describe, expect, it } from "vitest";
import type { NodeJSON } from "../model/index.js";
import { createDocument, parseDocument, SCHEMA_VERSION } from "../v3/document.js";
import { coverPageId, insertBlankPage, insertCoverPage, removeCoverPage } from "./cover.js";
import { createEditor } from "./editor.js";
import { undo } from "./history.js";
import { setTrackChanges } from "./track.js";

const p = (text: string): NodeJSON => ({ type: "paragraph", content: [{ type: "text", text }] });
const editorOf = () =>
  createEditor({
    document: {
      ...createDocument(),
      schemaVersion: SCHEMA_VERSION,
      styles: [{ id: "Normal", type: "paragraph", name: "Normal", isDefault: true }],
      content: { type: "doc", content: [p("Body")] },
    },
  });
const blocks = (editor: ReturnType<typeof editorOf>) => editor.getDocument().content.content ?? [];

describe("Insert ▸ Cover Page (35.6)", () => {
  it("puts Word's cover building block first: a Cover Pages control, its fields, a page break", () => {
    const editor = editorOf();
    expect(editor.run(insertCoverPage("Banded"))).toBe(true);
    const id = coverPageId(editor.state);
    expect(id).not.toBeNull();
    const doc = editor.getDocument();
    const cover = doc.controls?.[id as string];
    expect(cover?.kind).toBe("other");
    expect(cover?.ext).toContain('<w:docPartGallery w:val="Cover Pages"/><w:docPartUnique/>');
    const inCover = blocks(editor).filter((b) =>
      (b.attrs?.controls as string[] | undefined)?.includes(id as string),
    );
    expect(inCover).toHaveLength(6);
    // A band of the accent fixed on the page, behind the text.
    const band = inCover[0]?.content?.[0];
    expect(band).toMatchObject({
      type: "shape",
      attrs: { float: { wrap: "behind", horizontal: { relativeTo: "page" } } },
    });
    // The fields as content controls showing their placeholders.
    const aliases = Object.values(doc.controls ?? {})
      .map((c) => c.alias)
      .filter(Boolean);
    expect(aliases).toEqual(["Title", "Subtitle", "Author", "Date"]);
    expect(JSON.stringify(inCover)).toContain("[Document title]");
    expect(inCover.at(-1)?.content?.map((n) => n.type)).toEqual(["pageBreak"]);
    expect(blocks(editor).at(-1)).toEqual(p("Body"));
    expect(() => parseDocument(editor.getDocument())).not.toThrow();
    editor.run(undo);
    expect(blocks(editor)).toEqual([p("Body")]);
    expect(coverPageId(editor.state)).toBeNull();
  });

  it("replaces the current cover, as Word's, and removes it", () => {
    const editor = editorOf();
    editor.run(insertCoverPage("Sidebar"));
    editor.run(insertCoverPage("Simple"));
    const doc = editor.getDocument();
    const covers = Object.values(doc.controls ?? {}).filter((c) => c.kind === "other");
    expect(covers).toHaveLength(1);
    expect(Object.values(doc.controls ?? {}).filter((c) => c.alias === "Title")).toHaveLength(1);
    expect(blocks(editor).some((b) => b.content?.some((n) => n.type === "shape"))).toBe(false);
    expect(editor.run(removeCoverPage)).toBe(true);
    expect(blocks(editor)).toEqual([p("Body")]);
    expect(editor.getDocument().controls ?? {}).toEqual({});
    expect(editor.run(removeCoverPage)).toBe(false);
  });

  it("is not inserted while tracking", () => {
    const editor = editorOf();
    editor.run(setTrackChanges(true));
    expect(editor.run(insertCoverPage("Banded"))).toBe(false);
  });
});

describe("Insert ▸ Blank Page (35.6)", () => {
  it("puts Word's page break, empty paragraph, page break at the selection, one undo step", () => {
    const editor = editorOf();
    editor.select(3);
    expect(editor.run(insertBlankPage)).toBe(true);
    expect(blocks(editor).map((b) => (b.content ?? []).map((n) => n.text ?? n.type))).toEqual([
      ["Bo", "pageBreak"],
      [],
      ["pageBreak", "dy"],
    ]);
    // The caret on the blank page.
    expect(editor.state.selection.$from.parent.content.size).toBe(0);
    editor.run(undo);
    expect(blocks(editor)).toEqual([p("Body")]);
  });

  it("leaves the paragraph's mark (its section, its ids) on the last piece only", () => {
    const marked: NodeJSON = {
      type: "paragraph",
      attrs: {
        section: { pageSize: { width: 15840, height: 12240, orientation: "landscape" } },
        attributes: { "w14:paraId": "11112222" },
      },
      content: [{ type: "text", text: "abcd" }],
    };
    const editor = createEditor({
      document: {
        ...createDocument(),
        schemaVersion: SCHEMA_VERSION,
        content: { type: "doc", content: [marked, p("next")] },
      },
    });
    editor.select(3);
    expect(editor.run(insertBlankPage)).toBe(true);
    const all = blocks(editor);
    expect(all.filter((b) => b.attrs?.section)).toHaveLength(1);
    expect(all[2]?.attrs?.section).toBeTruthy();
    expect(
      all.filter((b) => (b.attrs?.attributes as object | undefined) !== undefined),
    ).toHaveLength(1);
    expect(() => parseDocument(editor.getDocument())).not.toThrow();
  });

  it("is refused in a table's cell", () => {
    const cell: NodeJSON = { type: "tableCell", content: [p("x")] };
    const editor = createEditor({
      document: {
        ...createDocument(),
        schemaVersion: SCHEMA_VERSION,
        content: {
          type: "doc",
          content: [
            {
              type: "table",
              attrs: { grid: [2000] },
              content: [{ type: "tableRow", content: [cell] }],
            },
            p("after"),
          ],
        },
      },
    });
    editor.select(4);
    expect(editor.run(insertBlankPage)).toBe(false);
  });
});

describe("cover pages: review cases (35.6)", () => {
  it("removes every control a cover holds: block ones and those in its text boxes", () => {
    const editor = editorOf();
    editor.run(insertCoverPage("Simple"));
    const id = coverPageId(editor.state) as string;
    // An Abstract block control inside the cover, as some of Word's covers have.
    const doc = editor.getDocument();
    const first = doc.content.content?.[1] as NodeJSON;
    first.attrs = { ...first.attrs, controls: [id, "abstract"] };
    doc.controls = { ...doc.controls, abstract: { kind: "richText", alias: "Abstract" } };
    const again = createEditor({ document: doc });
    expect(again.run(removeCoverPage)).toBe(true);
    expect(again.getDocument().controls ?? {}).toEqual({});
  });

  it("removes a cover that is the whole document, leaving a paragraph", () => {
    const editor = createEditor({
      document: {
        ...createDocument(),
        schemaVersion: SCHEMA_VERSION,
        controls: {
          cov: {
            kind: "other",
            ext: '<w:sdt><w:sdtPr><w:docPartObj><w:docPartGallery w:val="Cover Pages"/></w:docPartObj></w:sdtPr></w:sdt>',
          },
        },
        content: { type: "doc", content: [{ ...p("Cover"), attrs: { controls: ["cov"] } }] },
      },
    });
    expect(editor.run(removeCoverPage)).toBe(true);
    expect(blocks(editor)).toEqual([{ type: "paragraph" }]);
  });

  it("is not put in a story's editor", () => {
    const editor = editorOf();
    editor.run(insertCoverPage("Banded"));
    const header = Object.keys(editor.getDocument().stories ?? {});
    expect(header).toEqual([]);
  });
});
