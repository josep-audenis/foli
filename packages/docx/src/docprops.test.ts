/**
 * The document's properties through `.docx` (37.3): `docProps/core.xml` read into `properties`,
 * written back where they changed, the rest of the part as it was; a new part where there is none.
 */
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { createDocument, createEditor, setDocumentProperties } from "@folijs/core";
import { describe, expect, it } from "vitest";
import { readProperties, withProperties } from "./docprops.js";
import { exportDocx, importDocx } from "./index.js";
import { readPackage } from "./package.js";
import { parseXml } from "./xml.js";

const corpus = (name: string) =>
  new Uint8Array(readFileSync(join(import.meta.dirname, "..", "..", "..", "corpus", "word", name)));
const coreOf = async (bytes: Uint8Array) => (await readPackage(bytes)).text("/docProps/core.xml");

describe("document properties in .docx (37.3)", () => {
  it("reads core.xml: an empty element is no property", async () => {
    const { document } = await importDocx(corpus("04-board-report.docx"));
    // 15 for its languages (38.1); 17 for its default tab stop (42.3).
    expect(document.schemaVersion).toBe(17);
    expect(document.properties).toEqual({
      creator: "Finance Team",
      lastModifiedBy: "Finance Team",
      created: "2026-11-09T20:19:00Z",
      modified: "2026-11-09T20:19:00Z",
    });
  });

  it("writes the part back as it was while unchanged, and only what changed", async () => {
    const bytes = corpus("04-board-report.docx");
    const before = await coreOf(bytes);
    const { document, package: pkg } = await importDocx(bytes);
    expect(await coreOf(await exportDocx(document, pkg))).toBe(before);
    const editor = createEditor({ document });
    editor.run(
      setDocumentProperties({ title: "Q1 & Q2 <report>", creator: null, keywords: "board" }),
    );
    const after = await coreOf(await exportDocx(editor.getDocument(), pkg));
    expect(after).toContain("<dc:title>Q1 &amp; Q2 &lt;report&gt;</dc:title>");
    expect(after).toContain("<dc:creator></dc:creator>");
    expect(after).toContain("<cp:keywords>board</cp:keywords>");
    // What Foli does not model stays.
    expect(after).toContain("<cp:revision>1</cp:revision>");
    expect(after).toContain('<dcterms:created xsi:type="dcterms:W3CDTF">2026-11-09T20:19:00Z');
    const again = await importDocx(await exportDocx(editor.getDocument(), pkg));
    expect(again.document.properties).toMatchObject({
      title: "Q1 & Q2 <report>",
      keywords: "board",
    });
    expect(again.document.properties?.creator).toBeUndefined();
  });

  it("writes a new package's core.xml, and adds one to a package that has none", async () => {
    const doc = { ...createDocument(), properties: { title: "New", creator: "Ann" } };
    const made = await exportDocx({ ...doc, schemaVersion: 14 });
    const pkg = await readPackage(made);
    expect(pkg.relationships("/").map((r) => r.partName)).toContain("/docProps/core.xml");
    expect(pkg.part("/docProps/core.xml")?.contentType).toBe(
      "application/vnd.openxmlformats-package.core-properties+xml",
    );
    expect((await importDocx(made)).document.properties).toEqual({ title: "New", creator: "Ann" });
    // A package without the part (Foli's own, saved without properties) gets it.
    const bare = await importDocx(await exportDocx(createDocument()));
    expect(bare.package.part("/docProps/core.xml")).toBeUndefined();
    const titled = await exportDocx(
      { ...bare.document, schemaVersion: 14, properties: { title: "Later" } },
      bare.package,
    );
    expect((await importDocx(titled)).document.properties).toEqual({ title: "Later" });
  });

  it("reads a date the document cannot hold as none, keeping it; removes an emptied date", () => {
    const source =
      '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dcterms:created xsi:type="dcterms:W3CDTF">2026-11</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">2026-11-28T10:00:00Z</dcterms:modified></cp:coreProperties>';
    const root = parseXml(source).root;
    expect(readProperties(root)).toEqual({ modified: "2026-11-28T10:00:00Z" });
    expect(withProperties(source, root, { modified: "2026-11-28T10:00:00Z" })).toBe(source);
    const out = withProperties(source, root, {});
    expect(out).toContain(">2026-11</dcterms:created>");
    expect(out).not.toContain("dcterms:modified");
  });

  it("exports a part import could not read anew, and one related but missing where it points", async () => {
    const { document, package: pkg } = await importDocx(corpus("05-business-letter.docx"));
    const broken = await readPackage(
      await pkg.write(
        new Map([["/docProps/core.xml", new TextEncoder().encode("<cp:coreProperties><broken>")]]),
      ),
    );
    const read = await importDocx(await broken.write());
    expect(read.document.properties).toBeUndefined();
    const titled = { ...read.document, schemaVersion: 17 as const, properties: { title: "T" } };
    expect((await importDocx(await exportDocx(titled, read.package))).document.properties).toEqual({
      title: "T",
    });
    // The relationship kept, the part gone: made at its target, no second relationship.
    const gone = await readPackage(
      await pkg.write(new Map(), [], { drop: ["/docProps/core.xml"] }),
    );
    const bytes = await exportDocx({ ...document, properties: { title: "U" } }, gone);
    const out = await readPackage(bytes);
    expect(
      out.relationships("/").filter((r) => r.type.endsWith("/metadata/core-properties")),
    ).toHaveLength(1);
    expect((await importDocx(bytes)).document.properties).toEqual({ title: "U" });
  });

  it("adds a missing element with its namespace where the part does not declare it", () => {
    const source =
      '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"><cp:revision>3</cp:revision></cp:coreProperties>';
    const out = withProperties(source, parseXml(source).root, {
      title: "T",
      created: "2026-01-02T03:04:05Z",
    });
    expect(out).toContain('<dc:title xmlns:dc="http://purl.org/dc/elements/1.1/">T</dc:title>');
    expect(out).toContain(
      '<dcterms:created xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance" xsi:type="dcterms:W3CDTF">2026-01-02T03:04:05Z</dcterms:created>',
    );
    expect(out).toContain("<cp:revision>3</cp:revision>");
    expect(() => parseXml(out)).not.toThrow();
  });
});
