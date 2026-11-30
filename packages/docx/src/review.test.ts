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
    nodes
      .filter((n) => !n.type.startsWith("opaque"))
      .map(({ content, attrs, ...rest }) => {
        const { ext: _, ...own } = attrs ?? {};
        const kept = withoutVerbatim(content ?? []);
        return {
          ...rest,
          ...(Object.keys(own).length ? { attrs: own } : {}),
          ...(kept.length ? { content: kept } : {}),
        };
      });
  const summary = (doc: Parameters<typeof trackedChanges>[0]) =>
    trackedChanges(doc).map(({ kind, id, author, move }) => ({ kind, id, author, move }));

  /** `text`'s heading (not one moved there) moved up while tracking. */
  const moveUp = (editor: ReturnType<typeof createEditor>, text: string) => {
    let at = 0;
    editor.state.doc.forEach((node, offset) => {
      if (!at && node.textContent === text && !node.attrs.revision) at = offset + 1;
    });
    editor.select(at);
    return editor.run(moveOutlineItem(-1));
  };
  const tracking = (content: NodeJSON[]) =>
    createEditor({
      document: createDocument({ type: "doc", content }),
      author: "Me",
      trackChanges: true,
    });
  const xmlOf = async (bytes: Uint8Array) => (await readPackage(bytes)).text("/word/document.xml");

  it("writes Word's moveFrom and moveTo with their ranges, and reads them back as they were", async () => {
    const editor = tracking([h("A"), p("a"), h("B"), p("b"), h("C")]);
    expect(moveUp(editor, "B")).toBe(true);
    const document = editor.getDocument();
    const bytes = await exportDocx(document);
    const xml = (await readPackage(bytes)).text("/word/document.xml");
    const name = /w:moveFromRangeStart [^>]*w:name="(move\d+)"/.exec(xml)?.[1];
    expect(name).toBeDefined();
    // One range a side, under the move's name: its start in the first paragraph, its end after
    // the last one (Word reads a paragraph mark before the end as deleted, not moved).
    for (const side of ["From", "To"]) {
      expect(xml).toMatch(new RegExp(`</w:p><w:move${side}RangeEnd w:id="\\d+"/><w:p>`));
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
    // Its ranges went with it: a later move is written with ranges of its own, under a new name.
    expect(JSON.stringify(reread.getDocument().content)).not.toMatch(/RangeStart|RangeEnd/);
    reread.commands.setTrackChanges(true, "Me");
    expect(moveUp(reread, "A")).toBe(true);
    const later = await xmlOf(await exportDocx(reread.getDocument(), again.package));
    expect(later.match(/<w:moveFromRangeStart /g)).toHaveLength(1);
    expect(later).not.toContain(`w:name="${name}"`);
  });

  it("keeps a moved paragraph mark read from a file stored before marks named their move", async () => {
    const editor = tracking([h("A"), p("a"), h("B"), p("b"), h("C")]);
    moveUp(editor, "B");
    const { document, package: pkg } = await importDocx(await exportDocx(editor.getDocument()));
    // As schema 16 stored it: the paragraph marks' revisions without `move`.
    const stored = JSON.parse(JSON.stringify(document), (key, value) =>
      (key === "insertion" || key === "deletion") && value && typeof value === "object"
        ? (({ move: _, ...rest }) => rest)(value)
        : value,
    );
    const xml = await xmlOf(await exportDocx(stored, pkg));
    expect(xml.match(/<w:rPr><w:moveFrom /g)).toHaveLength(2);
    expect(xml.match(/<w:rPr><w:moveTo /g)).toHaveLength(2);
    expect(xml).not.toMatch(/<w:(ins|del) /);
  });

  it("records a heading moved with a table under it as a deletion and an insertion", () => {
    const cell = (text: string): NodeJSON => ({ type: "tableCell", content: [p(text)] });
    const table: NodeJSON = {
      type: "table",
      content: [{ type: "tableRow", content: [cell("c")] }],
    };
    const editor = tracking([h("A"), p("a"), h("B"), table, p("b"), h("C")]);
    expect(moveUp(editor, "B")).toBe(true);
    const changes = trackedChanges(editor.state.doc);
    expect(changes.some((c) => c.kind === "rowInsertion")).toBe(true);
    expect(changes.every((c) => c.move === null)).toBe(true);
  });
});
