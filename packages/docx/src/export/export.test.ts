import { readdirSync, readFileSync } from "node:fs";
import {
  createDocument,
  DEFAULT_SETTINGS,
  type FoliDocument,
  type FoliDocumentV2,
  type MarkJSON,
  type NodeJSON,
  parseDocument,
  type SectionJSON,
} from "@folijs/core";
import fc from "fast-check";
import { describe, expect, it } from "vitest";
import { exportDocx, importDocx, readPackage } from "../index.js";
import { canonical } from "../testing/canonical.js";
import { docx } from "../testing/package.js";
import { deflateEntry, readZip, writeZip } from "../zip.js";

const CORPUS = new URL("../../../../corpus/word/", import.meta.url);
const names = readdirSync(CORPUS).filter((n) => n.endsWith(".docx"));
const load = (name: string) => importDocx(new Uint8Array(readFileSync(new URL(name, CORPUS))));
const OWNED = [
  "/word/document.xml",
  "/word/styles.xml",
  "/word/numbering.xml",
  "/word/comments.xml",
  "/word/commentsExtended.xml",
];

/** The document without what import keeps verbatim (ext, runExt, attribute bags): the model's values. */
function values(json: unknown): unknown {
  return JSON.parse(JSON.stringify(json), (key, value) => {
    if (key === "ext" || key === "attributes") return undefined;
    if (Array.isArray(value))
      return value.filter((m) => !(m && typeof m === "object" && m.type === "runExt"));
    return value;
  });
}

const paragraphs = (d: FoliDocument) =>
  (d.content.content ?? []).filter((b) => b.type === "paragraph");

describe("exporting the corpus without edits", () => {
  for (const name of names) {
    it(`${name}: equals the original after canonicalization; other parts byte for byte`, async () => {
      const original = await load(name);
      const bytes = await exportDocx(original.document, original.package);
      const out = await readPackage(bytes);
      expect(out.parts.map((p) => p.name)).toEqual(original.package.parts.map((p) => p.name));
      for (const part of original.package.parts) {
        const exported = out.part(part.name)?.data as Uint8Array;
        if (OWNED.includes(part.name))
          expect(canonical(new TextDecoder().decode(exported)), part.name).toBe(
            canonical(original.package.text(part.name)),
          );
        else expect(exported, part.name).toEqual(part.data);
      }
      // Styles, numbering and comments untouched: the same bytes.
      for (const part of OWNED.slice(1)) {
        if (original.package.part(part))
          expect(out.text(part), part).toBe(original.package.text(part));
      }
      const again = await importDocx(bytes);
      expect(again.document).toEqual(original.document);
      // Unchanged properties and opaque content come back as written, byte for byte.
      const xml = out.text("/word/document.xml");
      const walk = (node: NodeJSON) => {
        const attrs = (node.attrs ?? {}) as Record<string, unknown>;
        if (typeof attrs.ext === "string") expect(xml).toContain(attrs.ext);
        if (typeof attrs.xml === "string") expect(xml).toContain(attrs.xml);
        for (const m of node.marks ?? [])
          if (m.type === "runExt") expect(xml).toContain(m.attrs?.xml as string);
        for (const c of node.content ?? []) walk(c);
      };
      walk(original.document.content);
      // Entries of parts that did not change keep their compressed bytes.
      const before = readZip(new Uint8Array(readFileSync(new URL(name, CORPUS))));
      const after = readZip(bytes);
      for (const entry of before) {
        if (entry.name === "word/document.xml") continue;
        expect(after.find((e) => e.name === entry.name)?.raw, entry.name).toEqual(entry.raw);
      }
      expect(zipFaults(bytes)).toEqual([]);
    });
  }

  it("the strict zip check sees an entry overlapping the next", async () => {
    const encode = (text: string) => new TextEncoder().encode(text);
    const bytes = writeZip([
      await deflateEntry("a.xml", encode("<a/>")),
      await deflateEntry("b.xml", encode("<b/>")),
    ]);
    const view = new DataView(bytes.buffer);
    const dir = view.getUint32(bytes.length - 22 + 16, true);
    // The first directory record says its data is a byte longer, into b.xml's header.
    view.setUint32(dir + 20, view.getUint32(dir + 20, true) + 1, true);
    expect(zipFaults(bytes)).toContain("a.xml: local CRC or sizes differ from the directory");
    expect(zipFaults(bytes).some((f) => f.startsWith("b.xml: starts at"))).toBe(true);
  });
});

/**
 * What a strict zip reader (Python 3.14's `zipfile`, Java's, .NET's) would object to, read
 * without Foli's own reader: each local header must agree with its directory record, and the
 * entries must follow one another from the start of the file to the directory, none overlapping.
 */
function zipFaults(zip: Uint8Array): string[] {
  const view = new DataView(zip.buffer, zip.byteOffset, zip.byteLength);
  const u16 = (at: number) => view.getUint16(at, true);
  const u32 = (at: number) => view.getUint32(at, true);
  const end = zip.length - 22;
  if (u32(end) !== 0x06054b50) return ["no end record at the end"];
  const dirSize = u32(end + 12);
  const dirOffset = u32(end + 16);
  const faults: string[] = [];
  if (dirOffset + dirSize !== end) faults.push("the directory does not end at the end record");
  const spans: { start: number; end: number; name: string }[] = [];
  for (let at = dirOffset, i = 0; i < u16(end + 10); i++) {
    const nameLength = u16(at + 28);
    const name = new TextDecoder().decode(zip.subarray(at + 46, at + 46 + nameLength));
    const [flags, method, crc, compressed, size] = [
      u16(at + 8),
      u16(at + 10),
      u32(at + 16),
      u32(at + 20),
      u32(at + 24),
    ];
    const local = u32(at + 42);
    at += 46 + nameLength + u16(at + 30) + u16(at + 32);
    if (u32(local) !== 0x04034b50) {
      faults.push(`${name}: no local header`);
      continue;
    }
    const localName = new TextDecoder().decode(
      zip.subarray(local + 30, local + 30 + u16(local + 26)),
    );
    if (localName !== name) faults.push(`${name}: local name differs`);
    if (u16(local + 6) !== flags || u16(local + 8) !== method)
      faults.push(`${name}: local flags or method differ`);
    // With a data descriptor (flag 3) the local header may hold zeros; the descriptor follows.
    const data = local + 30 + u16(local + 26) + u16(local + 28);
    let stop = data + compressed;
    if (flags & 0x08) stop += u32(stop) === 0x08074b50 ? 16 : 12;
    else if (u32(local + 14) !== crc || u32(local + 18) !== compressed || u32(local + 22) !== size)
      faults.push(`${name}: local CRC or sizes differ from the directory`);
    spans.push({ start: local, end: stop, name });
  }
  spans.sort((a, b) => a.start - b.start);
  let next = 0;
  for (const span of spans) {
    if (span.start !== next) faults.push(`${span.name}: starts at ${span.start}, not ${next}`);
    next = span.end;
  }
  if (next !== dirOffset) faults.push(`the last entry ends at ${next}, not ${dirOffset}`);
  return faults;
}

describe("the canonical comparison", () => {
  const p = (inner: string) =>
    `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="urn:w14"><w:body><w:p>${inner}</w:p></w:body></w:document>`;
  it("allows what import does not keep exactly", () => {
    const a = p(
      '<w:r w:rsidR="1"><w:t>a</w:t></w:r><w:proofErr w:type="spellStart"/><w:r><w:t xml:space="preserve"> b</w:t><w:noBreakHyphen/><w:cr/></w:r><!-- x -->',
    );
    const b = p('<w:r><w:t xml:space="preserve">a </w:t></w:r><w:r><w:t>b‑</w:t><w:br/></w:r>');
    expect(canonical(a)).toBe(canonical(b));
    // Without `preserve`, Word drops the ends' whitespace: so does the comparison.
    expect(canonical(p("<w:r><w:t> a </w:t></w:r>"))).toBe(canonical(p("<w:r><w:t>a</w:t></w:r>")));
    const nested = p(
      '<w:hyperlink w:anchor="x"><w:ins w:id="1" w:author="A"><w:r><w:t>t</w:t></w:r></w:ins></w:hyperlink>',
    );
    const reversed = p(
      '<w:ins w:id="1" w:author="A"><w:hyperlink w:anchor="x"><w:r><w:t>t</w:t></w:r></w:hyperlink></w:ins>',
    );
    expect(canonical(nested)).toBe(canonical(reversed));
  });

  it("does not allow anything else", () => {
    const base = p(
      '<w:r><w:rPr><w:b/></w:rPr><w:t>ab</w:t></w:r><w:bookmarkStart w:id="0" w:name="n"/>',
    );
    // Whitespace Word keeps is text; deleted text is not inserted text.
    expect(canonical(p('<w:r><w:t xml:space="preserve"> a</w:t></w:r>'))).not.toBe(
      canonical(p("<w:r><w:t> a</w:t></w:r>")),
    );
    expect(
      canonical(p('<w:del w:id="1" w:author="A"><w:r><w:delText>a</w:delText></w:r></w:del>')),
    ).not.toBe(canonical(p('<w:del w:id="1" w:author="A"><w:r><w:t>a</w:t></w:r></w:del>')));
    for (const other of [
      p('<w:r><w:rPr><w:b/></w:rPr><w:t>ac</w:t></w:r><w:bookmarkStart w:id="0" w:name="n"/>'),
      p('<w:r><w:rPr><w:i/></w:rPr><w:t>ab</w:t></w:r><w:bookmarkStart w:id="0" w:name="n"/>'),
      p('<w:r><w:rPr><w:b/></w:rPr><w:t>ab</w:t></w:r><w:bookmarkStart w:id="0" w:name="m"/>'),
      p(
        '<w:r><w:rPr><w:b/></w:rPr><w:t>ab</w:t></w:r><w:bookmarkStart w:id="0" w:name="n" w14:x="1"/>',
      ),
      p(
        '<w:r><w:rPr><w:b/></w:rPr><w:t>a</w:t></w:r><w:r><w:t>b</w:t></w:r><w:bookmarkStart w:id="0" w:name="n"/>',
      ),
      p('<w:bookmarkStart w:id="0" w:name="n"/><w:r><w:rPr><w:b/></w:rPr><w:t>ab</w:t></w:r>'),
      p(
        '<w:r w:x="1"><w:rPr><w:b/></w:rPr><w:t>ab</w:t></w:r><w:bookmarkStart w:id="0" w:name="n"/>',
      ),
      p(
        '<w:ins w:id="1" w:author="A"><w:r><w:rPr><w:b/></w:rPr><w:t>ab</w:t></w:r></w:ins><w:bookmarkStart w:id="0" w:name="n"/>',
      ),
    ]) {
      expect(canonical(other)).not.toBe(canonical(base));
    }
  });
});

describe("exporting edited documents", () => {
  it("rewrites what changed, keeping the unknown parts of what it rewrites", async () => {
    const { document, package: pkg } = await load("05-business-letter.docx");
    const edited = structuredClone(document);
    const [first, second] = paragraphs(edited) as [NodeJSON, NodeJSON];
    // A paragraph property changed: its w:pPr is rewritten, its other children kept.
    first.attrs = { ...first.attrs, justification: "both", keepNext: true };
    // Text made italic: the run's w:rPr is rewritten around its unknown children.
    const run = (second.content ?? []).find((n) => n.type === "text") as NodeJSON;
    run.marks = [...(run.marks ?? []), { type: "italic" }];
    run.text = `${run.text} edited`;
    const bytes = await exportDocx(edited, pkg);
    const again = await importDocx(bytes);
    expect(values(again.document)).toEqual(values(parseDocument(edited)));
    // The first paragraph's original pPr children the model does not own are still there.
    const before = String(first.attrs?.ext ?? "");
    const after = String(paragraphs(again.document)[0]?.attrs?.ext ?? "");
    expect(after).toContain('<w:jc w:val="both"/>');
    expect(after).toContain("<w:keepNext/>");
    for (const local of before.match(/<w:(?!jc|keepNext|pPr)[A-Za-z]+/g) ?? [])
      expect(after).toContain(local);
    // Untouched paragraphs come back verbatim.
    expect(paragraphs(again.document).slice(2)).toEqual(paragraphs(document).slice(2));
  });

  it("adds hyperlink relationships, numbering and comments a document did not have", async () => {
    const { document, package: pkg } = await load("05-business-letter.docx");
    const edited = structuredClone(document);
    const link = { type: "link", attrs: { href: "https://example.com/terms" } };
    edited.numbering = {
      abstracts: [{ id: 0, levels: [{ level: 0, start: 1, format: "decimal", text: "%1." }] }],
      instances: [{ id: 1, abstract: 0 }],
    };
    edited.comments = [
      {
        id: 0,
        author: "Reviewer",
        content: [{ type: "paragraph", content: [{ type: "text", text: "Check" }] }],
      },
    ];
    (edited.content.content as NodeJSON[]).push({
      type: "paragraph",
      attrs: { numbering: { id: 1, level: 0 } },
      content: [
        { type: "commentStart", attrs: { id: 0 } },
        { type: "text", text: "See the terms", marks: [link] },
        { type: "commentEnd", attrs: { id: 0 } },
        { type: "commentReference", attrs: { id: 0 } },
      ],
    });
    const bytes = await exportDocx(edited, pkg);
    const out = await readPackage(bytes);
    expect(out.part("/word/numbering.xml")?.contentType).toBe(
      "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml",
    );
    expect(out.part("/word/comments.xml")?.contentType).toBe(
      "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml",
    );
    const rels = out.relationships(out.mainDocument);
    expect(rels.some((r) => r.external && r.target === "https://example.com/terms")).toBe(true);
    expect(
      rels.filter(
        (r) => r.partName === "/word/numbering.xml" || r.partName === "/word/comments.xml",
      ),
    ).toHaveLength(2);
    const again = await importDocx(bytes);
    expect(values(again.document)).toEqual(values(parseDocument(edited)));
  });

  it("removes deleted styles and adds new ones, keeping latent styles", async () => {
    const { document, package: pkg } = await load("01-mutual-nda.docx");
    const edited = structuredClone(document);
    const removed = edited.styles.splice(
      edited.styles.findIndex((s) => s.id === "Title"),
      1,
    );
    expect(removed).toHaveLength(1);
    edited.styles.push({
      id: "Mine",
      type: "paragraph",
      name: "Mine",
      basedOn: "Normal",
      run: [{ type: "bold" }],
    });
    const heading = edited.styles.find((s) => s.id === "Heading1") as { run?: MarkJSON[] };
    heading.run = (heading.run ?? []).filter((m) => m.type !== "caps");
    const bytes = await exportDocx(edited, pkg);
    const out = await readPackage(bytes);
    const styles = out.text("/word/styles.xml");
    expect(styles).toContain("<w:latentStyles");
    expect(styles).not.toContain('w:styleId="Title"');
    const again = await importDocx(bytes);
    expect(values(again.document.styles)).toEqual(values(parseDocument(edited).styles));
  });

  it("rewrites comment threads when a comment is resolved", async () => {
    const { document, package: pkg } = await load("02-services-agreement-redlined.docx");
    const edited = structuredClone(document);
    (edited.comments[0] as { done?: boolean }).done = true;
    const bytes = await exportDocx(edited, pkg);
    const again = await importDocx(bytes);
    expect(again.document.comments.map((c) => [c.id, c.parent, c.done])).toEqual([
      [1, undefined, true],
      [2, 1, false],
      [5, undefined, true],
      [6, 5, true],
    ]);
  });
});

describe("exporting what changed, and only that", () => {
  const HYPERLINK = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink";
  const source = (bytes: Uint8Array) =>
    readPackage(bytes).then((p) => p.text("/word/document.xml"));

  it("keeps an unchanged property's element as written inside a rewritten paragraph", async () => {
    const { document, package: pkg } = await importDocx(
      await docx(
        '<w:p><w:pPr><w:ind w:left="720" w:leftChars="100" x:keep="1"/><w:jc w:val="left"/><w:suppressAutoHyphens/></w:pPr><w:r><w:t>a</w:t></w:r></w:p>',
      ),
    );
    const edited = structuredClone(document);
    const p = edited.content.content?.[0] as NodeJSON;
    p.attrs = { ...p.attrs, justification: "center" };
    const xml = await source(await exportDocx(edited, pkg));
    expect(xml).toContain(
      '<w:pPr><w:suppressAutoHyphens/><w:ind w:left="720" w:leftChars="100" x:keep="1"/><w:jc w:val="center"/></w:pPr>',
    );
  });

  it("writes deleted text as w:delText, and changes around runs", async () => {
    const { document, package: pkg } = await load("02-services-agreement-redlined.docx");
    const xml = await source(await exportDocx(document, pkg));
    expect(xml).toMatch(
      /<w:del w:id="\d+" w:author="[^"]*"[^>]*><w:r>(<w:rPr>.*?<\/w:rPr>)?<w:delText/,
    );
    expect(xml).not.toMatch(/<w:del [^>]*>(?:(?!<\/w:del>).)*<w:t[ >]/);
  });

  it("writes tracked moves as moves", async () => {
    const { document, package: pkg } = await importDocx(
      await docx(
        '<w:p><w:moveFromRangeStart w:id="1" w:name="m"/><w:moveFrom w:id="2" w:author="A"><w:r><w:t>x</w:t></w:r></w:moveFrom><w:moveFromRangeEnd w:id="1"/></w:p>' +
          '<w:p><w:moveToRangeStart w:id="3" w:name="m"/><w:moveTo w:id="4" w:author="A"><w:r><w:t>x</w:t></w:r></w:moveTo><w:moveToRangeEnd w:id="3"/></w:p>',
      ),
    );
    const xml = await source(await exportDocx(document, pkg));
    expect(xml).toContain('<w:moveFrom w:id="2" w:author="A"><w:r><w:t>x</w:t></w:r></w:moveFrom>');
    expect(xml).toContain('<w:moveTo w:id="4" w:author="A"><w:r><w:t>x</w:t></w:r></w:moveTo>');
  });

  it("keeps a hyperlink's relationship while its target is unchanged, adds one when it changes", async () => {
    const { document, package: pkg } = await importDocx(
      await docx(
        '<w:p><w:hyperlink r:id="rId7" w:history="1"><w:r><w:t>site</w:t></w:r></w:hyperlink></w:p>',
        {
          rels: `<Relationship Id="rId7" Type="${HYPERLINK}" Target="https://example.com/" TargetMode="External"/>`,
        },
      ),
    );
    const same = await exportDocx(document, pkg);
    expect(await source(same)).toContain('<w:hyperlink r:id="rId7" w:history="1">');
    expect((await readPackage(same)).text("/word/_rels/document.xml.rels")).toBe(
      pkg.text("/word/_rels/document.xml.rels"),
    );
    const edited = structuredClone(document);
    const run = edited.content.content?.[0]?.content?.[0] as NodeJSON;
    run.marks = [
      {
        type: "link",
        attrs: { ...(run.marks?.[0]?.attrs ?? {}), href: "https://example.com/new" },
      },
    ];
    const out = await readPackage(await exportDocx(edited, pkg));
    const added = out
      .relationships("/word/document.xml")
      .find((r) => r.target === "https://example.com/new");
    expect(added?.external).toBe(true);
    expect(out.text("/word/document.xml")).toContain(
      `<w:hyperlink r:id="${added?.id}" w:history="1">`,
    );
  });

  it("leaves parts it does not change byte for byte, and replaces only what differs", async () => {
    const { document, package: pkg } = await load("04-board-report.docx");
    const out = await readPackage(await exportDocx(document, pkg));
    for (const part of pkg.parts) {
      if (part.name !== "/word/document.xml")
        expect(out.part(part.name)?.data, part.name).toEqual(part.data);
    }
  });
});

describe("exporting without a package", () => {
  it("makes a new package from a v2 document", async () => {
    const v2: FoliDocumentV2 = {
      schemaVersion: 2,
      settings: DEFAULT_SETTINGS,
      content: {
        type: "doc",
        content: [
          { type: "heading", attrs: { level: 1 }, content: [{ type: "text", text: "Title" }] },
          {
            type: "orderedList",
            content: [
              {
                type: "listItem",
                content: [
                  {
                    type: "paragraph",
                    content: [
                      {
                        type: "text",
                        text: "one",
                        marks: [{ type: "link", attrs: { href: "https://example.com" } }],
                      },
                    ],
                  },
                ],
              },
            ],
          },
          {
            type: "paragraph",
            content: [{ type: "text", text: "a" }, { type: "hardBreak" }, { type: "pageBreak" }],
          },
        ],
      } as never,
    };
    const document = parseDocument(v2);
    const bytes = await exportDocx(document);
    const again = await importDocx(bytes);
    expect(again.report.opaque).toEqual({});
    // The page margins Word requires but the document leaves out come back as Word's defaults.
    expect(again.document.section.margins).toEqual({
      ...document.section.margins,
      header: 720,
      footer: 720,
      gutter: 0,
    });
    expect(values({ ...again.document, section: undefined })).toEqual(
      values({ ...document, section: undefined }),
    );
  });

  it("round-trips the model's values for any content", async () => {
    const markArb = fc.constantFrom<MarkJSON>(
      { type: "bold" },
      { type: "italic", attrs: { value: false } },
      { type: "underline", attrs: { style: "double" } },
      { type: "color", attrs: { value: "C00000" } },
      { type: "fontSize", attrs: { value: 28 } },
      { type: "link", attrs: { href: "https://example.com/a" } },
      { type: "insertion", attrs: { id: 7, author: "A", date: "2026-01-01T00:00:00Z" } },
      { type: "deletion", attrs: { id: 8, author: "B" } },
    );
    const inline = fc.oneof(
      fc
        .tuple(
          fc.string({
            // A tab is a `tab` node (a tab character in text is written as one: see README).
            unit: fc.constantFrom("a", " ", "&", "<", "é", "‑"),
            minLength: 1,
            maxLength: 4,
          }),
          fc.uniqueArray(markArb, { selector: (m) => m.type, maxLength: 3 }),
        )
        .map(([text, marks]) => ({ type: "text", text, ...(marks.length ? { marks } : {}) })),
      fc.constantFrom<NodeJSON>(
        { type: "tab" },
        { type: "hardBreak" },
        { type: "pageBreak" },
        { type: "bookmarkStart", attrs: { id: 1, name: "b" } },
      ),
    );
    const paragraph = fc
      .tuple(
        fc.array(inline, { maxLength: 5 }),
        fc.record(
          {
            justification: fc.constantFrom("left", "center", "both"),
            indent: fc.constant({ left: 720, hanging: 360 }),
            spacing: fc.constant({ after: 120 }),
            keepNext: fc.boolean(),
          },
          { requiredKeys: [] },
        ),
      )
      .map(([content, attrs]) => ({
        type: "paragraph",
        ...(Object.keys(attrs).length ? { attrs } : {}),
        ...(content.length ? { content } : {}),
      }));
    await fc.assert(
      fc.asyncProperty(fc.array(paragraph, { minLength: 1, maxLength: 4 }), async (blocks) => {
        const document = parseDocument({
          schemaVersion: 3,
          section: { pageSize: { width: 11906, height: 16838 } },
          defaults: {},
          styles: [],
          numbering: { abstracts: [], instances: [] },
          comments: [],
          content: { type: "doc", content: blocks },
        });
        const again = await importDocx(await exportDocx(document));
        expect(values(again.document.content)).toEqual(values(document.content));
      }),
      { numRuns: 100 },
    );
    // 100 zip round trips: about half a second alone, past 5s beside the whole suite and 20s
    // beside the e2e suite (12.11).
  }, 60_000);
});

describe("schema v5 content not written yet", () => {
  const base = createDocument();
  it("is refused, never dropped", async () => {
    await expect(
      exportDocx({
        ...base,
        comments: [
          {
            id: 1,
            author: "A",
            content: [{ type: "paragraph", attrs: { controls: ["c"] } }],
          },
        ],
      }),
    ).rejects.toThrow(/Content control c has no properties/);
  });
});

describe("paragraph spacing that adds up (w:doNotUseHTMLParagraphAutoSpacing)", () => {
  const settings = { doNotUseHTMLParagraphAutoSpacing: true };

  it("is written in a new package and read back", async () => {
    const bytes = await exportDocx({ ...createDocument(), settings });
    expect((await readPackage(bytes)).text("/word/settings.xml")).toContain(
      "<w:compat><w:doNotUseHTMLParagraphAutoSpacing/><w:compatSetting",
    );
    expect((await importDocx(bytes)).document.settings).toEqual(settings);
  });

  it("stays out of documents without it", async () => {
    const { document } = await load("08-newsletter.docx");
    expect(document.settings?.doNotUseHTMLParagraphAutoSpacing).toBeUndefined();
  });

  it("is written beside the other settings", async () => {
    const both = { ...settings, evenAndOddHeaders: true };
    const bytes = await exportDocx({ ...createDocument(), settings: both });
    expect((await importDocx(bytes)).document.settings).toEqual(both);
  });
});

describe("sections: columns, page numbers, note properties, tracked setup", () => {
  const section: SectionJSON = {
    columns: {
      count: 2,
      space: 360,
      equalWidth: false,
      separator: true,
      widths: [{ width: 3000, space: 360 }, { width: 5000 }],
    },
    pageNumbers: { start: 5, format: "lowerRoman" },
    footnotes: { position: "beneathText", format: "upperLetter", start: 2, restart: "eachPage" },
    endnotes: { position: "docEnd", restart: "continuous" },
    change: {
      id: 7,
      author: "Ann",
      date: "2026-11-18T10:00:00Z",
      // Spelled out in the file, as Word needs to see a change (each of them read back).
      previous: {
        type: "nextPage",
        pageSize: { width: 12240, height: 15840 },
        margins: {
          top: 1440,
          right: 1440,
          bottom: 1440,
          left: 1440,
          header: 720,
          footer: 720,
          gutter: 0,
        },
        columns: { count: 1 },
      },
    },
  };
  const main = async (bytes: Uint8Array) => (await readPackage(bytes)).text("/word/document.xml");

  it("writes them where Word's schema has them and reads them back", async () => {
    const bytes = await exportDocx({ ...createDocument(), section });
    const xml = await main(bytes);
    expect(xml).toContain(
      '<w:cols w:num="2" w:sep="1" w:space="360" w:equalWidth="0"><w:col w:w="3000" w:space="360"/><w:col w:w="5000"/></w:cols>',
    );
    expect(xml).toContain('<w:pgNumType w:fmt="lowerRoman" w:start="5"/>');
    expect(xml.indexOf("<w:footnotePr>")).toBeLessThan(xml.indexOf("<w:endnotePr>"));
    expect(xml.indexOf("<w:pgNumType")).toBeLessThan(xml.indexOf("<w:cols"));
    expect(xml.indexOf("<w:cols")).toBeLessThan(xml.indexOf("<w:sectPrChange"));
    const { document } = await importDocx(bytes);
    expect(values(document.section)).toEqual(section);
  });

  it("writes off in the setup before what the change turned on, as Word does (43.3)", async () => {
    const turned: SectionJSON = {
      pageSize: { width: 15840, height: 12240, orientation: "landscape" },
      lineNumbers: { countBy: 1 },
      pageBorders: { offsetFrom: "page", top: { style: "single", size: 4, space: 24 } },
      titlePage: true,
      change: { id: 3, author: "Agent", date: "2026-11-30T10:00:00Z", previous: {} },
    };
    const bytes = await exportDocx({ ...createDocument(), schemaVersion: 9, section: turned });
    const recorded = /<w:sectPrChange[^>]*>([\s\S]*)<\/w:sectPrChange>/.exec(
      await main(bytes),
    )?.[1];
    expect(recorded).toContain('w:orient="portrait"');
    expect(recorded).toContain('<w:lnNumType w:countBy="0"/>');
    expect(recorded).toMatch(/<w:pgBorders w:offsetFrom="text"><w:top w:val="none" w:sz="0"/);
    // A different first page (43.6), as Word 16 records turning it on.
    expect(recorded).toContain('<w:titlePg w:val="0"/>');
    // Read back as none: rejecting the change takes them off.
    const previous = (await importDocx(bytes)).document.section.change?.previous;
    expect(previous?.lineNumbers).toBeUndefined();
    expect(previous?.pageBorders).toBeUndefined();
    expect(previous?.pageSize?.orientation).toBe("portrait");
  });

  it("keeps a section read from a file byte for byte while nothing changes, and only what changed after", async () => {
    const { document, package: pkg } = await load("08-newsletter.docx");
    const sections = (document.content.content ?? []).flatMap((b) =>
      b.attrs?.section ? [b.attrs.section as SectionJSON] : [],
    );
    expect(sections[1]?.columns).toEqual({ count: 2, separator: true, space: 708 });
    expect(sections[3]?.columns?.widths?.map((c) => c.width)).toEqual([4000, 2000, 2306]);
    const before = await main(await exportDocx(document, pkg));
    for (const s of sections) expect(before).toContain(s.ext as string);
    const changed = structuredClone(document);
    const target = (changed.content.content ?? []).filter((b) => b.attrs?.section)[1];
    (target?.attrs?.section as SectionJSON).columns = { count: 3, space: 708 };
    const after = await main(await exportDocx(changed, pkg));
    expect(after).toContain('<w:cols w:num="3" w:space="708"/>');
    expect(after).not.toContain('<w:cols w:num="2" w:sep="1" w:space="708"/>');
    // What did not change stays as written, around the new element.
    expect(after).toContain('<w:docGrid w:linePitch="360"/>');
  });
});
