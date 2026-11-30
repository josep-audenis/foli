import { readFileSync } from "node:fs";
import {
  createDocument,
  createEditor,
  moveOutlineItem,
  type NodeJSON,
  trackedChanges,
} from "@folijs/core";
import { describe, expect, it } from "vitest";
import { exportDocx, importDocx, readPackage } from "./index.js";

const CORPUS = new URL("../../../corpus/word/", import.meta.url);
const REFERENCE = new URL("../../../corpus/reference/word/", import.meta.url);
const NAME = "02-services-agreement-redlined.docx";

/** A paragraph's text as Word's `Range.Text` gives it. */
const textOf = (paragraph: NodeJSON): string =>
  (paragraph.content ?? [])
    .map((n) =>
      n.type === "text" ? n.text : n.type === "tab" ? "\t" : n.type === "hardBreak" ? "\n" : "",
    )
    .join("");
const paragraphs = (content: NodeJSON) =>
  (content.content ?? []).filter((b) => b.type === "paragraph");
const REVIEW = /"type":"(insertion|deletion|formatChange)"|"revision":\{|"formatChange":\{/;

describe("the redlined agreement", () => {
  it("accepting every change gives Word's text with changes accepted", async () => {
    const { document, package: pkg } = await importDocx(
      new Uint8Array(readFileSync(new URL(NAME, CORPUS))),
    );
    expect(JSON.stringify(document.content)).toMatch(REVIEW);
    const editor = createEditor({ document });
    expect(editor.commands.acceptAllChanges()).toBe(true);
    const accepted = editor.getDocument();
    expect(JSON.stringify(accepted.content)).not.toMatch(REVIEW);
    const reference = JSON.parse(
      readFileSync(new URL(NAME.replace(".docx", ".json"), REFERENCE), "utf8"),
    ) as { paragraphs: { text: string; inTable: boolean }[] };
    // Case aside: Word's Range.Text applies the heading styles' all caps.
    expect(paragraphs(accepted.content).map((p) => textOf(p).toLowerCase())).toEqual(
      reference.paragraphs.filter((p) => !p.inTable).map((p) => p.text.toLowerCase()),
    );
    // And it is still a package Foli writes and reads back.
    const again = await importDocx(await exportDocx(accepted, pkg));
    expect(paragraphs(again.document.content).map(textOf)).toEqual(
      paragraphs(accepted.content).map(textOf),
    );
  });

  it("rejecting every change leaves no inserted text and keeps the deleted", async () => {
    const { document } = await importDocx(new Uint8Array(readFileSync(new URL(NAME, CORPUS))));
    // Without inserted text, a paragraph whose mark was inserted joined with the next.
    const original: string[] = [];
    let carried = "";
    for (const p of paragraphs(document.content)) {
      carried += (p.content ?? [])
        .filter((n) => !(n.marks ?? []).some((m) => m.type === "insertion"))
        .map((n) => (n.type === "text" ? n.text : ""))
        .join("");
      if ((p.attrs?.revision as { insertion?: unknown } | undefined)?.insertion) continue;
      original.push(carried);
      carried = "";
    }
    const editor = createEditor({ document });
    editor.commands.rejectAllChanges();
    const rejected = editor.getDocument();
    expect(JSON.stringify(rejected.content)).not.toMatch(REVIEW);
    expect(paragraphs(rejected.content).map((p) => textOf(p))).toEqual(original);
  });
});

describe("the outline's tracked moves (42.9)", () => {
  const h = (text: string): NodeJSON => ({
    type: "paragraph",
    attrs: { style: "Heading1" },
    content: [{ type: "text", text }],
  });
  const p = (text: string): NodeJSON => ({ type: "paragraph", content: [{ type: "text", text }] });
  /** Blocks without what is kept as read (the move ranges, the properties' XML). */
  const withoutVerbatim = (nodes: readonly NodeJSON[]): NodeJSON[] =>
    nodes.map(({ content, attrs, ...rest }) => {
      const { ext: _, ...own } = attrs ?? {};
      const kept = withoutVerbatim((content ?? []).filter((c) => c.type !== "opaqueInline"));
      return {
        ...rest,
        ...(Object.keys(own).length ? { attrs: own } : {}),
        ...(kept.length ? { content: kept } : {}),
      };
    });
  const summary = (doc: Parameters<typeof trackedChanges>[0]) =>
    trackedChanges(doc).map(({ kind, id, author, move }) => ({ kind, id, author, move }));

  it("writes Word's moveFrom and moveTo with their ranges, and reads them back as they were", async () => {
    const editor = createEditor({
      document: createDocument({ type: "doc", content: [h("A"), p("a"), h("B"), p("b"), h("C")] }),
      author: "Me",
      trackChanges: true,
    });
    let at = 0;
    editor.state.doc.forEach((node, offset) => {
      if (node.textContent === "B") at = offset + 1;
    });
    editor.select(at);
    expect(editor.run(moveOutlineItem(-1))).toBe(true);
    const document = editor.getDocument();
    const bytes = await exportDocx(document);
    const xml = (await readPackage(bytes)).text("/word/document.xml");
    const name = /w:moveFromRangeStart [^>]*w:name="(move\d+)"/.exec(xml)?.[1];
    expect(name).toBeDefined();
    // One range a side, under the move's name, around the moved paragraphs.
    for (const side of ["From", "To"]) {
      expect(xml.match(new RegExp(`<w:move${side}RangeStart `, "g"))).toHaveLength(1);
      expect(xml.match(new RegExp(`<w:move${side}RangeEnd `, "g"))).toHaveLength(1);
      expect(xml).toMatch(
        new RegExp(`<w:move${side}RangeStart [^>]*w:author="Me"[^>]*w:name="${name}"`),
      );
    }
    // The text and the paragraph marks moved, nothing deleted or inserted.
    expect(xml.match(/<w:moveFrom /g)).toHaveLength(4);
    expect(xml.match(/<w:moveTo /g)).toHaveLength(4);
    expect(xml).toMatch(/<w:rPr><w:moveFrom [^>]*\/><\/w:rPr>/);
    expect(xml).not.toMatch(/<w:(ins|del) |w:delText/);
    // Read back: the same changes, the same move.
    const again = await importDocx(bytes);
    const reread = createEditor({ document: again.document });
    expect(summary(reread.state.doc)).toEqual(summary(editor.state.doc));
    expect(withoutVerbatim(again.document.content.content ?? [])).toEqual(document.content.content);
    // Written again: the ranges as read, not doubled.
    const twice = (await readPackage(await exportDocx(again.document, again.package))).text(
      "/word/document.xml",
    );
    expect(twice.match(/<w:moveFromRangeStart /g)).toHaveLength(1);
    // Accepting one end accepts both: the text at the new place only.
    reread.select(2);
    expect(reread.commands.acceptChange()).toBe(true);
    expect(trackedChanges(reread.state.doc)).toEqual([]);
    expect(paragraphs(reread.getDocument().content).map(textOf)).toEqual(["B", "b", "A", "a", "C"]);
  });
});
