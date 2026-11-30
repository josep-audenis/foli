import {
  createEditor,
  type FoliDocument,
  type MarkJSON,
  type NodeJSON,
  parseDocument,
  setParagraphFlags,
  setRunPosition,
} from "@folijs/core";
import { describe, expect, it } from "vitest";
import { exportDocx, importDocx, readPackage } from "./index.js";
import { newSettingsXml, readSettings, withSettings } from "./settings.js";
import { docx } from "./testing/package.js";
import { parseXml } from "./xml.js";

const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const STYLES_REL =
  '<Relationship Id="rIdS" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>';

/** A style not hyphenated and lowered 2 pt; a table style's first row raised 1 pt. */
const STYLES = `<w:styles xmlns:w="${W_NS}"><w:style w:type="paragraph" w:styleId="X"><w:name w:val="X"/><w:pPr><w:suppressAutoHyphens/></w:pPr><w:rPr><w:position w:val="-4"/></w:rPr></w:style><w:style w:type="table" w:styleId="T"><w:name w:val="T"/><w:tblStylePr w:type="firstRow"><w:rPr><w:position w:val="2"/></w:rPr></w:tblStylePr></w:style></w:styles>`;

/** Don't hyphenate, changed while tracking; a run raised 3 pt, its tracked change lowered 1 pt. */
const BODY =
  '<w:p><w:pPr><w:pStyle w:val="X"/><w:suppressAutoHyphens/><w:rPr><w:position w:val="6"/></w:rPr><w:pPrChange w:id="1" w:author="A"><w:pPr><w:suppressAutoHyphens w:val="0"/></w:pPr></w:pPrChange></w:pPr>' +
  '<w:r><w:rPr><w:position w:val="6"/><w:rPrChange w:id="2" w:author="A"><w:rPr><w:position w:val="-2"/></w:rPr></w:rPrChange></w:rPr><w:t>up</w:t></w:r></w:p>';

const file = () => docx(BODY, { rels: STYLES_REL, parts: { "word/styles.xml": STYLES } });
const part = async (bytes: Uint8Array, name: string) => (await readPackage(bytes)).text(name);

/** `doc` as a release before schema 17 saved it: what it did not model taken out. */
function asSchema16(doc: FoliDocument): FoliDocument {
  const strip = (marks: MarkJSON[] | undefined): MarkJSON[] | undefined =>
    marks
      ?.filter((m) => m.type !== "position")
      .map((m) =>
        m.type === "formatChange"
          ? { ...m, attrs: { ...m.attrs, previous: strip(m.attrs?.previous as MarkJSON[]) } }
          : m,
      );
  const visit = (node: NodeJSON): NodeJSON => {
    const attrs = node.attrs && { ...node.attrs };
    if (attrs) {
      delete attrs.suppressAutoHyphens;
      if (attrs.markFormat) attrs.markFormat = strip(attrs.markFormat as MarkJSON[]);
      if (attrs.formatChange) {
        const previous = {
          ...(attrs.formatChange as { previous: Record<string, unknown> }).previous,
        };
        delete previous.suppressAutoHyphens;
        attrs.formatChange = { ...(attrs.formatChange as object), previous };
      }
    }
    return {
      ...node,
      ...(attrs ? { attrs } : {}),
      ...(node.marks ? { marks: strip(node.marks) as MarkJSON[] } : {}),
      ...(node.content ? { content: node.content.map(visit) } : {}),
    };
  };
  const { settings, ...rest } = structuredClone(doc);
  return {
    ...rest,
    schemaVersion: 16,
    content: visit(doc.content),
    styles: doc.styles.map((s) => {
      const paragraph = s.paragraph && { ...s.paragraph };
      delete paragraph?.suppressAutoHyphens;
      return {
        ...s,
        ...(paragraph ? { paragraph } : {}),
        ...(s.run ? { run: strip(s.run) } : {}),
        ...(s.conditions
          ? { conditions: s.conditions.map((c) => ({ ...c, run: strip(c.run) })) }
          : {}),
      };
    }) as FoliDocument["styles"],
  } as FoliDocument;
}

describe("schema 17 in .docx (42.3)", () => {
  it("reads Don't hyphenate and a run's position where Word writes them", async () => {
    const { document } = await importDocx(await file());
    expect(document.schemaVersion).toBe(17);
    const style = document.styles.find((s) => s.id === "X");
    expect(style?.paragraph?.suppressAutoHyphens).toBe(true);
    expect(style?.run).toEqual([{ type: "position", attrs: { value: -4 } }]);
    expect(document.styles.find((s) => s.id === "T")?.conditions?.[0]?.run).toEqual([
      { type: "position", attrs: { value: 2 } },
    ]);
    const paragraph = document.content.content?.[0];
    expect(paragraph?.attrs?.suppressAutoHyphens).toBe(true);
    expect(paragraph?.attrs?.markFormat).toEqual([{ type: "position", attrs: { value: 6 } }]);
    expect(paragraph?.attrs?.formatChange).toMatchObject({
      previous: { suppressAutoHyphens: false },
    });
    const marks = paragraph?.content?.[0]?.marks ?? [];
    expect(marks.find((m) => m.type === "position")?.attrs).toEqual({ value: 6 });
    expect(marks.find((m) => m.type === "formatChange")?.attrs?.previous).toEqual([
      { type: "position", attrs: { value: -2 } },
    ]);
  });

  it("writes them in CT_PPr's and CT_RPr's order, changed ones too", async () => {
    const { document } = await importDocx(await file());
    const paragraph = document.content.content?.[0] as NodeJSON;
    const changed: FoliDocument = structuredClone(document);
    const p = changed.content.content?.[0] as NodeJSON;
    p.attrs = { ...p.attrs, suppressAutoHyphens: false, ext: undefined };
    const run = p.content?.[0] as NodeJSON;
    run.marks = [{ type: "bold" }, { type: "position", attrs: { value: -3 } }];
    const xml = await part(await exportDocx(changed), "/word/document.xml");
    expect(xml).toContain('<w:pStyle w:val="X"/><w:suppressAutoHyphens w:val="0"/>');
    expect(xml).toContain('<w:rPr><w:b/><w:position w:val="-3"/></w:rPr><w:t>up</w:t>');
    // Unchanged: as the file has them.
    const read = await importDocx(await file());
    const same = await part(await exportDocx(read.document, read.package), "/word/document.xml");
    expect(same).toContain(BODY);
    expect(paragraph.attrs?.suppressAutoHyphens).toBe(true);
  });

  it("writes back what a schema 16 document kept in its XML (adopted, not dropped)", async () => {
    const read = await importDocx(await file());
    const out = await exportDocx(asSchema16(read.document), read.package);
    expect(await part(out, "/word/document.xml")).toContain(BODY);
    const styles = await part(out, "/word/styles.xml");
    expect(styles).toContain(
      '<w:pPr><w:suppressAutoHyphens/></w:pPr><w:rPr><w:position w:val="-4"/>',
    );
    expect(styles).toContain('<w:tblStylePr w:type="firstRow"><w:rPr><w:position w:val="2"/>');
  });

  it("does not write back what was adopted and then taken off (saved as 17)", async () => {
    const plain =
      '<w:p><w:pPr><w:suppressAutoHyphens/></w:pPr><w:r><w:rPr><w:position w:val="6"/></w:rPr><w:t>up</w:t></w:r></w:p>';
    const read = await importDocx(await docx(plain));
    const editor = createEditor({ document: parseDocument(asSchema16(read.document)) });
    editor.select(1, 3);
    expect(editor.run(setRunPosition(0))).toBe(true);
    expect(editor.run(setParagraphFlags({ suppressAutoHyphens: false }))).toBe(true);
    const saved = editor.getDocument();
    expect(saved.schemaVersion).toBe(17);
    const body = await part(await exportDocx(saved, read.package), "/word/document.xml");
    expect(body).not.toContain("w:position");
    expect(body).not.toContain("<w:suppressAutoHyphens/>");
  });
});

describe("the default tab stop and mirrored margins in settings.xml (42.3)", () => {
  const settings = (inner: string) => `<w:settings xmlns:w="${W_NS}">${inner}</w:settings>`;
  const change = (source: string, value: Parameters<typeof withSettings>[2]) =>
    withSettings(source, parseXml(source).root, value);

  it("reads and writes them in CT_Settings' order, the rest as it was", () => {
    const plain = settings(
      '<w:zoom w:percent="100"/><w:defaultTabStop w:val="720"/><w:characterSpacingControl w:val="doNotCompress"/>',
    );
    const changed = settings(
      '<w:zoom w:percent="100"/><w:mirrorMargins/><w:defaultTabStop w:val="567"/><w:characterSpacingControl w:val="doNotCompress"/>',
    );
    expect(readSettings(parseXml(plain).root)).toEqual({ defaultTabStop: 720 });
    expect(readSettings(parseXml(changed).root)).toEqual({
      defaultTabStop: 567,
      mirrorMargins: true,
    });
    expect(change(plain, { defaultTabStop: 567, mirrorMargins: true })).toBe(changed);
    expect(change(changed, { defaultTabStop: 567, mirrorMargins: true })).toBe(changed);
    expect(change(changed, { defaultTabStop: 720, mirrorMargins: false })).toBe(plain);
    // What the model does not take stays in the file.
    expect(readSettings(parseXml(settings('<w:defaultTabStop w:val="0"/>')).root)).toBeUndefined();
    const fresh = newSettingsXml(false, { defaultTabStop: 567, mirrorMargins: true });
    expect(fresh).toContain('<w:mirrorMargins/><w:defaultTabStop w:val="567"/>');
  });

  it("goes through .docx", async () => {
    const { document } = await importDocx(await docx("<w:p/>"));
    const out = await exportDocx({
      ...document,
      schemaVersion: 17,
      settings: { ...document.settings, defaultTabStop: 425, mirrorMargins: true },
    });
    expect((await importDocx(out)).document.settings).toMatchObject({
      defaultTabStop: 425,
      mirrorMargins: true,
    });
  });
});
