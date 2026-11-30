import { describe, expect, it } from "vitest";
import type { MarkJSON, NodeJSON } from "../model/index.js";
import { createDocument, type FoliDocument, parseDocument } from "../v3/document.js";
import { createEditor } from "./editor.js";
import { clearFormatting, setParagraphFlags, setRunPosition } from "./wordformat.js";

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';

/** A document of `schemaVersion` whose paragraph keeps `pPr` and its run `rPr`, as read. */
const kept = (schemaVersion: number, pPr: string, rPr: string): FoliDocument => ({
  ...createDocument(),
  schemaVersion: schemaVersion as FoliDocument["schemaVersion"],
  content: {
    type: "doc",
    content: [
      {
        type: "paragraph",
        attrs: { ext: `<w:pPr ${W}>${pPr}</w:pPr>` },
        content: [
          {
            type: "text",
            text: "hello",
            marks: [{ type: "runExt", attrs: { xml: `<w:rPr ${W}>${rPr}</w:rPr>` } }],
          },
        ],
      },
    ],
  },
});

const paragraph = (doc: FoliDocument) => doc.content.content?.[0] as NodeJSON;
const marks = (doc: FoliDocument) =>
  (paragraph(doc).content?.[0]?.marks ?? []).filter((m: MarkJSON) => m.type !== "runExt");

/** Saved and read again, as an app stores it. */
const again = (doc: FoliDocument) => parseDocument(JSON.parse(JSON.stringify(doc)));

describe("what an earlier schema kept, adopted and then taken off, stays off", () => {
  it("a run's position and Don't hyphenate (schema 17)", () => {
    const doc = parseDocument(
      kept(16, "<w:suppressAutoHyphens/>", '<w:position w:val="12"/><w:lang w:val="fr-FR"/>'),
    );
    expect(marks(doc).map((m) => m.type)).toContain("position");
    expect(paragraph(doc).attrs?.suppressAutoHyphens).toBe(true);
    const editor = createEditor({ document: doc });
    editor.select(1, 6);
    expect(editor.run(setRunPosition(0))).toBe(true);
    expect(editor.run(setParagraphFlags({ suppressAutoHyphens: false }))).toBe(true);
    const saved = editor.getDocument();
    expect(saved.schemaVersion).toBe(17);
    const read = again(saved);
    expect(marks(read).map((m) => m.type)).not.toContain("position");
    expect(paragraph(read).attrs?.suppressAutoHyphens ?? false).toBe(false);
  });

  it("a run's language (schema 15)", () => {
    const doc = parseDocument(kept(14, "", '<w:lang w:val="fr-FR"/>'));
    expect(marks(doc).map((m) => m.type)).toContain("lang");
    const editor = createEditor({ document: doc });
    editor.select(1, 6);
    expect(editor.run(clearFormatting({ all: true }))).toBe(true);
    const saved = editor.getDocument();
    expect(saved.schemaVersion).toBe(15);
    expect(marks(again(saved)).map((m) => m.type)).not.toContain("lang");
  });

  it("a paragraph's Suppress line numbers (schema 9)", () => {
    const doc = parseDocument(kept(8, "<w:suppressLineNumbers/>", ""));
    expect(paragraph(doc).attrs?.suppressLineNumbers).toBe(true);
    const editor = createEditor({ document: doc });
    editor.select(1, 6);
    expect(editor.run(setParagraphFlags({ suppressLineNumbers: false }))).toBe(true);
    const saved = editor.getDocument();
    expect(saved.schemaVersion).toBe(9);
    expect(paragraph(again(saved)).attrs?.suppressLineNumbers ?? false).toBe(false);
  });
});
