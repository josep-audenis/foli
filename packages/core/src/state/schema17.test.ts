import { describe, expect, it } from "vitest";
import type { NodeJSON } from "../model/index.js";
import { createDocument, parseDocument } from "../v3/document.js";
import { createEditor } from "./editor.js";
import { redo, undo } from "./history.js";
import {
  clearFormatting,
  defaultTabStop,
  mirrorMargins,
  paragraphFormatAt,
  runFormatAt,
  runPositionAt,
  setDefaultTabStop,
  setMirrorMargins,
  setParagraphFlags,
  setRunPosition,
} from "./wordformat.js";

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const paragraphs = (...texts: string[]): NodeJSON => ({
  type: "doc",
  content: texts.map((text) => ({ type: "paragraph", content: [{ type: "text", text }] })),
});

describe("Don't hyphenate (42.3, schema 17)", () => {
  it("is a paragraph switch: set and taken off in one step each, mixed shown as such", () => {
    const editor = createEditor({ document: createDocument(paragraphs("one", "two")) });
    editor.select(1);
    expect(editor.run(setParagraphFlags({ suppressAutoHyphens: true }))).toBe(true);
    expect(editor.getDocument().content.content?.[0]?.attrs?.suppressAutoHyphens).toBe(true);
    expect(paragraphFormatAt(editor.state)?.suppressAutoHyphens).toBe(true);
    expect(editor.getDocument().schemaVersion).toBe(17);
    editor.select(1, 8);
    expect(paragraphFormatAt(editor.state)?.suppressAutoHyphens).toBeUndefined();
    editor.run(undo);
    expect(
      editor.getDocument().content.content?.[0]?.attrs?.suppressAutoHyphens ?? null,
    ).toBeNull();
    expect(editor.getDocument().schemaVersion).toBe(5);
  });

  it("is refused in a document that says schema 16", () => {
    const doc = createDocument({
      type: "doc",
      content: [{ type: "paragraph", attrs: { suppressAutoHyphens: true } }],
    });
    expect(doc.schemaVersion).toBe(17);
    expect(() => parseDocument({ ...doc, schemaVersion: 16 })).toThrow(
      /Don't hyphenate, a run's position, a paragraph mark's move, a shape's shadow or a scaled gradient is of schema 17 \(the document says schema 16\)/,
    );
  });
});

describe("a paragraph mark's tracked move (42.9, schema 17)", () => {
  it("needs schema 17", () => {
    const moved = (move?: string) =>
      createDocument({
        type: "doc",
        content: [
          {
            type: "paragraph",
            attrs: {
              revision: { deletion: { id: 1, author: "A", ...(move ? { move } : {}) } },
            },
          },
        ],
      });
    expect(moved().schemaVersion).toBe(5);
    expect(moved("m1").schemaVersion).toBe(17);
    expect(() => parseDocument({ ...moved("m1"), schemaVersion: 16 })).toThrow(/schema 17/);
  });
});

describe("a run's position (42.3, schema 17)", () => {
  it("raises or lowers by half points; Ctrl+Space takes it off", () => {
    const editor = createEditor({ document: createDocument(paragraphs("hello")) });
    editor.select(1, 3);
    expect(runPositionAt(editor.state)).toBe(0);
    expect(editor.run(setRunPosition(3.5))).toBe(true);
    expect(editor.getDocument().content.content?.[0]?.content?.[0]?.marks).toEqual([
      { type: "position", attrs: { value: 7 } },
    ]);
    expect(runFormatAt(editor.state)?.position).toBe(7);
    expect(runPositionAt(editor.state)).toBe(3.5);
    expect(editor.run(setRunPosition(-2000))).toBe(false);
    editor.run(setRunPosition(-1));
    expect(runPositionAt(editor.state)).toBe(-1);
    editor.run(clearFormatting());
    expect(runPositionAt(editor.state)).toBe(0);
    editor.run(undo);
    expect(runPositionAt(editor.state)).toBe(-1);
    expect(() => parseDocument({ ...editor.getDocument(), schemaVersion: 16 })).toThrow(
      /schema 17/,
    );
  });
});

describe("the default tab stop and mirrored margins (42.3, schema 17)", () => {
  it("are settings of the document, one undo step each as in Word", () => {
    const editor = createEditor({ document: createDocument() });
    expect(defaultTabStop(editor.state)).toBe(720);
    expect(mirrorMargins(editor.state)).toBe(false);
    expect(editor.run(setDefaultTabStop(720))).toBe(false);
    expect(editor.run(setDefaultTabStop(0))).toBe(false);
    expect(editor.run(setMirrorMargins(false))).toBe(false);
    expect(editor.run(setDefaultTabStop(708))).toBe(true);
    expect(editor.run(setMirrorMargins(true))).toBe(true);
    expect(defaultTabStop(editor.state)).toBe(708);
    expect(mirrorMargins(editor.state)).toBe(true);
    expect(editor.run(undo)).toBe(true);
    expect(mirrorMargins(editor.state)).toBe(false);
    expect(defaultTabStop(editor.state)).toBe(708);
    expect(editor.run(undo)).toBe(true);
    expect(defaultTabStop(editor.state)).toBe(720);
    expect(editor.run(redo)).toBe(true);
    expect(editor.run(redo)).toBe(true);
    expect(mirrorMargins(editor.state)).toBe(true);
    const saved = editor.getDocument();
    expect(saved.settings).toEqual({ defaultTabStop: 708, mirrorMargins: true });
    expect(saved.schemaVersion).toBe(17);
    expect(() => parseDocument({ ...saved, schemaVersion: 16 })).toThrow(
      /settings.defaultTabStop: is of schema 17/,
    );
    expect(() => parseDocument({ ...saved, settings: { defaultTabStop: 0 } })).toThrow(
      /defaultTabStop/,
    );
  });
});

describe("a document of schema 16 adopts what its kept XML says (42.3)", () => {
  it("in paragraphs, their tracked changes, runs, styles and conditional formats", () => {
    const plain = createDocument();
    const doc = parseDocument({
      ...plain,
      schemaVersion: 16,
      styles: [
        ...plain.styles,
        {
          id: "X",
          type: "paragraph",
          ext: `<w:style ${W} w:type="paragraph" w:styleId="X"><w:pPr><w:suppressAutoHyphens/></w:pPr><w:rPr><w:position w:val="-4"/></w:rPr></w:style>`,
        },
        {
          id: "T",
          type: "table",
          conditions: [
            {
              type: "firstRow",
              ext: `<w:tblStylePr ${W} w:type="firstRow"><w:pPr><w:suppressAutoHyphens w:val="0"/></w:pPr><w:rPr><w:position w:val="2"/></w:rPr></w:tblStylePr>`,
            },
          ],
          ext: `<w:style ${W} w:type="table" w:styleId="T"><w:tblStylePr w:type="firstRow"><w:rPr><w:position w:val="2"/></w:rPr></w:tblStylePr></w:style>`,
        },
      ],
      content: {
        type: "doc",
        content: [
          {
            type: "paragraph",
            attrs: {
              formatChange: { id: 2, author: "A", previous: {} },
              ext: `<w:pPr ${W}><w:suppressAutoHyphens/><w:rPr><w:position w:val="6"/></w:rPr><w:pPrChange w:id="2" w:author="A"><w:pPr><w:suppressAutoHyphens w:val="0"/></w:pPr></w:pPrChange></w:pPr>`,
            },
            content: [
              {
                type: "text",
                text: "x",
                marks: [
                  { type: "formatChange", attrs: { id: 3, author: "A", previous: [] } },
                  {
                    type: "runExt",
                    attrs: {
                      xml: `<w:rPr ${W}><w:position w:val="12"/><w:rPrChange w:id="3" w:author="A"><w:rPr><w:position w:val="-2"/></w:rPr></w:rPrChange></w:rPr>`,
                    },
                  },
                ],
              },
            ],
          },
        ],
      },
    });
    const style = doc.styles.find((s) => s.id === "X");
    expect(style?.paragraph?.suppressAutoHyphens).toBe(true);
    expect(style?.run).toEqual([{ type: "position", attrs: { value: -4 } }]);
    const table = doc.styles.find((s) => s.id === "T");
    expect(table?.run).toBeUndefined();
    expect(table?.conditions?.[0]?.paragraph?.suppressAutoHyphens).toBe(false);
    expect(table?.conditions?.[0]?.run).toEqual([{ type: "position", attrs: { value: 2 } }]);
    const paragraph = doc.content.content?.[0];
    expect(paragraph?.attrs?.suppressAutoHyphens).toBe(true);
    expect(paragraph?.attrs?.markFormat).toEqual([{ type: "position", attrs: { value: 6 } }]);
    expect(paragraph?.attrs?.formatChange).toMatchObject({
      previous: { suppressAutoHyphens: false },
    });
    const marks = paragraph?.content?.[0]?.marks ?? [];
    expect(marks.find((m) => m.type === "position")).toEqual({
      type: "position",
      attrs: { value: 12 },
    });
    expect(marks.find((m) => m.type === "formatChange")?.attrs?.previous).toEqual([
      { type: "position", attrs: { value: -2 } },
    ]);
    expect(doc.schemaVersion).toBe(17);
    // A schema 16 document without them is read as it is.
    expect(parseDocument({ ...plain, schemaVersion: 16 }).schemaVersion).toBe(5);
  });
});
