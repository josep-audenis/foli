import { createDocument, type NodeJSON, trackedChanges } from "@folijs/core";
import { exportDocx, readPackage } from "@folijs/docx";
import { describe, expect, it } from "vitest";
import { agentTools, openSession, type Session } from "./index.js";

const h = (text: string): NodeJSON => ({
  type: "paragraph",
  attrs: { style: "Heading1" },
  content: [{ type: "text", text }],
});
const p = (text: string): NodeJSON => ({ type: "paragraph", content: [{ type: "text", text }] });

const open = (blocks: NodeJSON[]) =>
  openSession(createDocument({ type: "doc", content: blocks }), { author: "Agent" });
const blocksOf = (session: Session) => {
  const read = session.read();
  return read.ok ? read.blocks : [];
};
const handleOf = (session: Session, text: string) =>
  blocksOf(session).find((b) => b.text === text)?.handle as string;
const texts = (session: Session) => blocksOf(session).map((b) => b.text);

describe("move_block (43.8)", () => {
  it("moves a heading with what it holds, as one tracked move Word reads", async () => {
    const session = open([h("A"), p("a"), h("B"), p("b")]);
    const moved = session.moveBlock(handleOf(session, "B"), handleOf(session, "A"), "before");
    expect(moved.ok && moved.blocks.map((b) => b.text)).toEqual(["B", "b"]);
    expect(moved.ok && moved.text).toMatch(
      /^Moved, as a tracked move:\n\[b\d+\] heading 1, changed: B\n/,
    );
    // The document's last paragraph mark stays, as in Word: an empty paragraph at the end.
    expect(texts(session)).toEqual(["B", "b", "A", "a", ""]);
    const moves = new Set(trackedChanges(session.editor.state.doc).map((c) => c.move));
    expect(moves.size).toBe(1);
    const xml =
      (await readPackage(await exportDocx(session.document()))).text("/word/document.xml") ?? "";
    expect(xml).toContain("<w:moveFrom ");
    expect(xml).toContain("<w:moveTo ");
    expect(xml).toContain("w:moveFromRangeStart");
  });

  it("moves body text down, past what it is next to", () => {
    const session = open([p("one"), p("two"), p("three")]);
    const moved = session.moveBlock(handleOf(session, "one"), handleOf(session, "three"));
    expect(moved.ok && moved.blocks.map((b) => b.text)).toEqual(["one"]);
    expect(texts(session)).toEqual(["two", "three", "one"]);
  });

  it("refuses a target among what moves, a cell's block, and Word's rules", () => {
    const session = open([h("A"), p("a"), p("a2"), h("B")]);
    const a = handleOf(session, "a");
    const refused = session.moveBlock(handleOf(session, "A"), a);
    expect(refused.ok).toBe(false);
    expect(!refused.ok && refused.message).toMatch(/among what moves/);
    const still = session.moveBlock(a, handleOf(session, "A"));
    expect(still.ok && still.text).toMatch(/^It is there already/);
    const tool = agentTools(session).find((t) => t.name === "move_block");
    expect(tool?.run({ handle: a, to: "b99" }).isError).toBe(true);
  });
});

describe("replace_text everywhere, matchCase, wholeWord (43.8)", () => {
  it("replaces every place, in any capitals, whole words only", () => {
    const session = open([p("Acme sells acme goods"), p("acmeville"), p("no match")]);
    const tool = agentTools(session).find((t) => t.name === "replace_text");
    expect(tool?.run({ find: "acme", replacement: "x" }).text).toMatch(/needs handle/);
    const done = tool?.run({
      find: "acme",
      replacement: "globex",
      everywhere: true,
      matchCase: false,
      wholeWord: true,
    });
    expect(done?.isError).toBeUndefined();
    expect(done?.text).toMatch(/^Replaced 2 of 2 places\./);
    expect(texts(session)).toEqual(["Globex sells globex goods", "acmeville", "no match"]);
    // Tracked: rejecting gives the text back.
    expect(trackedChanges(session.editor.state.doc).length).toBeGreaterThan(0);
    expect(tool?.run({ find: "nowhere", replacement: "x", everywhere: true }).text).toMatch(
      /is not in the document/,
    );
  });

  it("matches in any capitals in one block", () => {
    const session = open([p("ACME and Acme")]);
    const done = session.replaceText(handleOf(session, "ACME and Acme"), "acme", "globex", {
      all: true,
      matchCase: false,
    });
    expect(done.ok && done.replaced).toBe(2);
    expect(texts(session)).toEqual(["GLOBEX and Globex"]);
  });
});
