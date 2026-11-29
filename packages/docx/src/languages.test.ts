import { type FoliDocument, type MarkJSON, type NodeJSON, parseDocument } from "@folijs/core";
import { describe, expect, it } from "vitest";
import { exportDocx, importDocx, readPackage } from "./index.js";
import { docx } from "./testing/package.js";

const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const STYLES_REL =
  '<Relationship Id="rIdS" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>';

/** Word 16's defaults and Normal (a Catalan Word with an English document), as it writes them. */
const STYLES = `<w:styles xmlns:w="${W_NS}"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:asciiTheme="minorHAnsi" w:hAnsiTheme="minorHAnsi"/><w:sz w:val="22"/><w:lang w:val="ca-ES" w:eastAsia="en-US" w:bidi="ar-SA"/></w:rPr></w:rPrDefault><w:pPrDefault/></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/><w:rPr><w:lang w:val="en-GB"/></w:rPr></w:style><w:style w:type="character" w:styleId="Code"><w:name w:val="Code"/><w:rPr><w:noProof/></w:rPr></w:style></w:styles>`;

/** A paragraph in English with a Spanish run, a run not checked, and a paragraph mark in French. */
const BODY =
  '<w:p><w:pPr><w:rPr><w:lang w:val="fr-FR"/></w:rPr></w:pPr><w:r><w:t xml:space="preserve">Hello </w:t></w:r>' +
  '<w:r><w:rPr><w:b/><w:lang w:val="es-ES"/></w:rPr><w:t>hola</w:t></w:r>' +
  '<w:r><w:rPr><w:noProof/><w:lang w:val="x-none" w:eastAsia="ja-JP"/></w:rPr><w:t>npm</w:t></w:r></w:p>';

const languages = () => docx(BODY, { rels: STYLES_REL, parts: { "word/styles.xml": STYLES } });

const part = async (bytes: Uint8Array, name: string) => (await readPackage(bytes)).text(name);

const runs = (doc: FoliDocument) =>
  (doc.content.content?.[0]?.content ?? []).map((n: NodeJSON) => ({
    text: n.text,
    marks: (n.marks ?? []).filter((m) => m.type !== "runExt"),
  }));

/** `doc` as a release before schema 15 saved it: the marks it did not model taken out. */
function asSchema14(doc: FoliDocument): unknown {
  const strip = (marks: MarkJSON[] | undefined) =>
    marks?.filter((m) => m.type !== "lang" && m.type !== "noProof");
  const visit = (node: NodeJSON): NodeJSON => ({
    ...node,
    ...(node.marks ? { marks: strip(node.marks) as MarkJSON[] } : {}),
    ...(node.attrs?.markFormat
      ? { attrs: { ...node.attrs, markFormat: strip(node.attrs.markFormat as MarkJSON[]) } }
      : {}),
    ...(node.content ? { content: node.content.map(visit) } : {}),
  });
  return {
    ...structuredClone(doc),
    schemaVersion: 14,
    content: visit(doc.content),
    styles: doc.styles.map((s) => ({ ...s, run: strip(s.run) })),
    defaults: { ...doc.defaults, run: strip(doc.defaults.run) },
  };
}

describe("languages and proofing (schema 15, 38.1)", () => {
  it("reads w:lang and w:noProof as marks of runs, paragraph marks, styles and the defaults", async () => {
    const { document } = await importDocx(await languages());
    expect(document.schemaVersion).toBe(15);
    expect(document.defaults.run).toContainEqual({
      type: "lang",
      attrs: { value: "ca-ES", eastAsia: "en-US", bidi: "ar-SA" },
    });
    expect(document.styles.find((s) => s.id === "Normal")?.run).toEqual([
      { type: "lang", attrs: { value: "en-GB" } },
    ]);
    expect(document.styles.find((s) => s.id === "Code")?.run).toEqual([{ type: "noProof" }]);
    expect(document.content.content?.[0]?.attrs?.markFormat).toEqual([
      { type: "lang", attrs: { value: "fr-FR" } },
    ]);
    expect(runs(document)).toEqual([
      { text: "Hello ", marks: [] },
      {
        text: "hola",
        marks: [{ type: "bold" }, { type: "lang", attrs: { value: "es-ES" } }],
      },
      {
        text: "npm",
        marks: [
          { type: "noProof" },
          { type: "lang", attrs: { value: "x-none", eastAsia: "ja-JP" } },
        ],
      },
    ]);
  });

  it("writes them back byte for byte when unchanged", async () => {
    const bytes = await languages();
    const read = await importDocx(bytes);
    const out = await exportDocx(read.document, read.package);
    expect(await part(out, "/word/document.xml")).toBe(await part(bytes, "/word/document.xml"));
    expect(await part(out, "/word/styles.xml")).toBe(await part(bytes, "/word/styles.xml"));
  });

  it("writes a changed language once, in its place, keeping the run's other properties", async () => {
    const read = await importDocx(await languages());
    const doc = structuredClone(read.document);
    const hola = doc.content.content?.[0]?.content?.[1] as NodeJSON;
    hola.marks = (hola.marks ?? []).map((m) =>
      m.type === "lang" ? { type: "lang", attrs: { value: "pt-BR" } } : m,
    );
    const npm = doc.content.content?.[0]?.content?.[2] as NodeJSON;
    npm.marks = (npm.marks ?? []).filter((m) => m.type !== "noProof");
    const xml = await part(await exportDocx(doc, read.package), "/word/document.xml");
    expect(xml).toContain('<w:rPr><w:b/><w:lang w:val="pt-BR"/></w:rPr><w:t>hola</w:t>');
    expect(xml).toContain(
      '<w:rPr><w:lang w:val="x-none" w:eastAsia="ja-JP"/></w:rPr><w:t>npm</w:t>',
    );
    expect(xml.match(/<w:lang /g)).toHaveLength(3);
  });

  it("adopts what a document saved before schema 15 kept, writing it as it was", async () => {
    const bytes = await languages();
    const read = await importDocx(bytes);
    const old = parseDocument(asSchema14(read.document));
    expect(old.schemaVersion).toBe(15);
    expect(runs(old)).toEqual(runs(read.document));
    expect(old.styles).toEqual(read.document.styles);
    expect(old.defaults).toEqual(read.document.defaults);
    expect(old.content.content?.[0]?.attrs?.markFormat).toEqual(
      read.document.content.content?.[0]?.attrs?.markFormat,
    );
    const out = await exportDocx(old, read.package);
    expect(await part(out, "/word/document.xml")).toBe(await part(bytes, "/word/document.xml"));
    expect(await part(out, "/word/styles.xml")).toBe(await part(bytes, "/word/styles.xml"));
    // Edited after adoption, a run writes its language once.
    const bold = old.content.content?.[0]?.content?.[1] as NodeJSON;
    bold.marks = (bold.marks ?? []).filter((m) => m.type !== "bold");
    const xml = await part(await exportDocx(old, read.package), "/word/document.xml");
    expect(xml).toContain('<w:rPr><w:lang w:val="es-ES"/></w:rPr><w:t>hola</w:t>');
    expect(xml.match(/<w:lang /g)).toHaveLength(3);
  });

  it("refuses a language in a document that says schema 14", async () => {
    const { document } = await importDocx(await languages());
    expect(() => parseDocument({ ...document, schemaVersion: 14 })).toThrow(/schema 15/);
  });

  it("keeps a language the model cannot hold in the run's XML", async () => {
    const odd = '<w:p><w:r><w:rPr><w:lang w:val="en US"/></w:rPr><w:t>x</w:t></w:r></w:p>';
    const bytes = await docx(odd);
    const read = await importDocx(bytes);
    expect(runs(read.document)[0]?.marks).toEqual([]);
    const doc = structuredClone(read.document);
    const x = doc.content.content?.[0]?.content?.[0] as NodeJSON;
    x.marks = [{ type: "italic" }, ...(x.marks ?? [])];
    const xml = await part(await exportDocx(doc, read.package), "/word/document.xml");
    expect(xml).toContain('<w:rPr><w:i/><w:lang w:val="en US"/></w:rPr>');
  });

  it("adopts a table style's conditional formats' languages apart from its own (review)", async () => {
    const table = `<w:styles xmlns:w="${W_NS}"><w:style w:type="table" w:styleId="T"><w:name w:val="T"/><w:tblPr/><w:tblStylePr w:type="firstRow"><w:rPr><w:b/><w:lang w:val="fr-FR"/></w:rPr></w:tblStylePr></w:style></w:styles>`;
    const bytes = await docx("<w:p><w:r><w:t>x</w:t></w:r></w:p>", {
      rels: STYLES_REL,
      parts: { "word/styles.xml": table },
    });
    const read = await importDocx(bytes);
    const style = read.document.styles.find((s) => s.id === "T");
    expect(style?.run ?? []).toEqual([]);
    expect(style?.conditions?.[0]?.run).toEqual([
      { type: "bold" },
      { type: "lang", attrs: { value: "fr-FR" } },
    ]);
    const old = structuredClone(read.document) as FoliDocument;
    for (const c of old.styles.find((s) => s.id === "T")?.conditions ?? [])
      c.run = (c.run ?? []).filter((m) => m.type !== "lang");
    const adopted = parseDocument({ ...old, schemaVersion: 14 });
    expect(adopted.styles).toEqual(read.document.styles);
    const out = await exportDocx(adopted, read.package);
    expect(await part(out, "/word/styles.xml")).toBe(table);
  });
});
