import { acceptAllChanges, createDocument, type NodeJSON, trackedChanges } from "@folijs/core";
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

  const noted = (untracked: boolean) => {
    const document = createDocument({
      type: "doc",
      content: [
        p("one"),
        {
          type: "paragraph",
          content: [
            { type: "text", text: "noted" },
            { type: "noteReference", attrs: { story: "footnote:1" } },
          ],
        },
      ],
    });
    document.stories = {
      "footnote:1": {
        kind: "footnote",
        content: { type: "doc", content: [p("the note")] },
      },
    };
    return openSession(document, { author: "Agent", untracked });
  };

  it("refuses a note's reference naming the option; moves it untracked with it (ADR-0024)", async () => {
    const plain = noted(false);
    const refused = plain.moveBlock(
      handleOf(plain, "noted[note]"),
      handleOf(plain, "one"),
      "before",
    );
    expect(!refused.ok && refused.message).toMatch(
      /^Foli cannot track moving a footnote's or endnote's reference yet.*nothing was changed.*--untracked/,
    );
    const allowed = noted(true);
    const moved = allowed.moveBlock(
      handleOf(allowed, "noted[note]"),
      handleOf(allowed, "one"),
      "before",
    );
    expect(moved.ok && moved.untracked).toEqual(["moving a footnote's or endnote's reference"]);
    expect(moved.ok && moved.text).toMatch(/^Moved:\n.*\nUntracked/);
    expect(texts(allowed)).toEqual(["noted[note]", "one"]);
    expect(trackedChanges(allowed.editor.state.doc)).toEqual([]);
    const xml =
      (await readPackage(await exportDocx(allowed.document()))).text("/word/document.xml") ?? "";
    expect(xml.match(/<w:footnoteReference /g)).toHaveLength(1);
  });

  it("anchors a comment at both ends, the old end's a copy, as Word writes a move", async () => {
    const session = open([p("one"), p("Headcount grew"), p("two")]);
    const commented = handleOf(session, "Headcount grew");
    expect(session.comment(commented, "Check.", { on: "Headcount" }).ok).toBe(true);
    const moved = session.moveBlock(commented, handleOf(session, "one"), "before");
    expect(moved.ok && moved.text).toMatch(/^Moved, as a tracked move:/);
    const pkg = await readPackage(await exportDocx(session.document()));
    const xml = pkg.text("/word/document.xml") ?? "";
    const ids = [...xml.matchAll(/<w:commentReference w:id="(\d+)"/g)].map((m) => m[1]);
    expect(new Set(ids).size).toBe(2);
    expect(pkg.text("/word/comments.xml")?.match(/<w:comment /g)).toHaveLength(2);
  });

  it("records an empty paragraph's move as a move", () => {
    const session = open([p("one"), { type: "paragraph" }, p("two")]);
    const empty = blocksOf(session).find((b) => b.text === "")?.handle as string;
    const moved = session.moveBlock(empty, handleOf(session, "one"), "before");
    expect(moved.ok && moved.text).toMatch(/^Moved, as a tracked move:/);
  });

  it("names Word's rule it refuses by", () => {
    const session = open([p("one"), { ...p("ends"), attrs: { section: {} } }, p("two")]);
    const refused = session.moveBlock(handleOf(session, "ends"), handleOf(session, "two"));
    expect(!refused.ok && refused.message).toMatch(/ends a section, which stays where it is/);
  });
});

describe("replace_text everywhere, matchCase, wholeWord (43.8)", () => {
  it("replaces every place, in any capitals, whole words only", () => {
    const session = open([p("Acme sells acme goods"), p("acmeville"), p("no match")]);
    const tool = agentTools(session).find((t) => t.name === "replace_text");
    expect(tool?.run({ find: "acme", replacement: "x" }).text).toMatch(
      /takes handle, or everywhere/,
    );
    expect(
      tool?.run({ handle: "b1", find: "acme", replacement: "x", everywhere: true }).isError,
    ).toBe(true);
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

  it("takes whole words as Word does: not for Chinese, Japanese or Thai", () => {
    const session = open([p("东京大学")]);
    const done = session.replaceText(null, "大学", "学院", { wholeWord: true });
    expect(done.ok && done.replaced).toBe(1);
  });

  it("reads Word's codes and wildcards when asked, in one undo step (54.6)", () => {
    const session = open([p("Lee, Ann"), { type: "paragraph" }, p("Ray, Bob 2^p")]);
    // Without asking, a ^ is a ^.
    const plain = session.replaceText(null, "2^p", "3^p");
    expect(plain.ok && plain.replaced).toBe(1);
    const swapped = session.replaceText(null, "(<[A-Z]*>), (<[A-Z]*>)", "\\2 \\1", {
      wildcards: true,
    });
    expect(swapped.ok && swapped.replaced).toBe(2);
    expect(texts(session)).toEqual(["Ann Lee", "", "Bob Ray 3^p"]);
    const tool = agentTools(session).find((t) => t.name === "replace_text");
    const joined = tool?.run({ everywhere: true, find: "^p^p", replacement: "^p", codes: true });
    expect(joined?.text).toMatch(/^Replaced 1 of 1 places\./);
    session.editor.run(acceptAllChanges());
    expect(texts(session)).toEqual(["Ann Lee", "Bob Ray 3^p"]);
    // In one block, one undo step for all its places; what it splits off is told.
    const split = session.replaceText(handleOf(session, "Ann Lee"), " ", "^p", { codes: true });
    expect(split.ok && split.blocks.map((b) => b.text)).toEqual(["Ann", "Lee"]);
    const each = session.replaceText(handleOf(session, "Ann"), "n", "m", { all: true });
    expect(each.ok && each.replaced).toBe(2);
    session.editor.commands.undo();
    expect(texts(session)[0]).toBe("Ann");
  });

  it("says that a block's end is outside the block", () => {
    const session = open([p("one"), p("two^p")]);
    const said = (find: string, options: object) => {
      const result = session.replaceText(handleOf(session, "one"), find, "", options);
      return result.ok ? "replaced" : result.message;
    };
    expect(said("e^p", { codes: true })).toMatch(/A block's end \(\^p\) is outside it: only a rep/);
    expect(said("one^13", { wildcards: true })).toMatch(/A block's end/);
    expect(said("x^^p", { codes: true })).toMatch(/Capitals and spaces count/);
    expect(said("e^p", {})).toMatch(/Capitals and spaces count/);
  });

  it("says what is wrong with a pattern, and replaces nothing", () => {
    const session = open([p("a (b)"), p("a ".repeat(300))]);
    const said = (find: string, replacement: string, options: object) => {
      const result = session.replaceText(null, find, replacement, options);
      return result.ok ? "replaced" : result.message;
    };
    expect(said("^y", "", { codes: true })).toMatch(/no such \^ code/);
    expect(said("(b", "", { wildcards: true })).toMatch(/bracket/);
    expect(said("[z-a]", "", { wildcards: true })).toMatch(/range/);
    expect(said("(a)", "\\2", { wildcards: true })).toMatch(/parentheses/);
    expect(said("a", "x", { format: { colour: "red" } })).toMatch(/has no "colour"/);
    expect(said("a", "x", { format: { style: "Nope" } })).toMatch(/no style "Nope"/);
    expect(said("", "x", { format: {} })).toMatch(/names nothing/);
    expect(said("a", "x", { give: { highlight: "any" } })).toMatch(/highlight is black/);
    expect(said("a", "x", { give: { bold: null } })).toMatch(/bold needs a value/);
    expect(said("b", "^&".repeat(200_000), { codes: true })).toMatch(/characters: one replace/);
    expect(trackedChanges(session.editor.state.doc)).toEqual([]);
  });

  it("finds by formatting and gives it: every red word bold and black", () => {
    const red = [{ type: "color", attrs: { value: "FF0000" } }];
    const run = (text: string, marks?: object[]) => ({ type: "text", text, marks });
    const session = open([
      { type: "paragraph", content: [run("a "), run("red", red), run(" b")] },
      { type: "paragraph", content: [run("two", red), run(" red")] },
    ] as never);
    const tool = agentTools(session).find((t) => t.name === "replace_text");
    const all = { everywhere: true, find: "", replacement: "" };
    const format = { color: "#ff0000" };
    const done = tool?.run({ ...all, format, give: { bold: true, color: "000000" } });
    expect(done?.text).toMatch(/^Replaced 2 of 2 places\./);
    expect(texts(session)).toEqual(["a red b", "two red"]);
    expect(trackedChanges(session.editor.state.doc)).toHaveLength(2);
    expect(session.read({ formatting: true })).toMatchObject({
      text: expect.stringMatching(/bold/),
    });
    expect(tool?.run({ ...all, format, give: { bold: true } }).text).toMatch(
      /Text so formatted is not in the document/,
    );
    const lit = session.replaceText(null, "two", "", { give: { highlight: "darkBlue" } });
    expect(lit.ok && lit.replaced).toBe(1);
    const found = session.replaceText(null, "", "2", { format: { highlight: "any", bold: true } });
    expect(found.ok && found.replaced).toBe(1);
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
