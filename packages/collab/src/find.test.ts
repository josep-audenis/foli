import {
  createDocument,
  type Editor,
  insertText,
  type NodeJSON,
  replaceAll,
  setTrackChanges,
  trackedChanges,
} from "@folijs/core";
import { describe, expect, it } from "vitest";
import { sessionOf } from "./testing/session.js";

/** Replace All while someone else writes (Phase 54). */

const red = { type: "color", attrs: { value: "FF0000" } };
const p = (text = "", ...marks: NodeJSON[]): NodeJSON => ({
  type: "paragraph",
  content: text ? [{ type: "text", text, ...(marks.length ? { marks } : {}) }] : [],
});
const session = (...content: NodeJSON[]) =>
  sessionOf({
    ...createDocument({ type: "doc", content }),
    stories: { h: { kind: "header", content: { type: "doc", content: [p("cat")] } } },
    section: { headers: { default: "h" } },
  });
const texts = (editor: Editor) =>
  (editor.getDocument().content.content ?? []).map((b) =>
    (b.content ?? []).map((n) => n.text ?? "").join(""),
  );
const write = (editor: Editor, at: number, text: string) => {
  editor.select(at);
  editor.run(insertText(text));
};
const marksOf = (editor: Editor, block: number) =>
  (editor.getDocument().content.content?.[block]?.content ?? []).map((n) => [
    n.text,
    (n.marks ?? []).map((m) => m.type).join(" "),
  ]);

describe("Replace All while someone else writes", () => {
  it("keeps what they write between two matches, and undo takes back only the replacing", () => {
    const { a, b, settle } = session(p("cat one"), p("middle"), p("cat two"));
    replaceAll(a, "cat", "dog");
    // In a paragraph no match is in, in one that has one, and in the match itself.
    write(b, 13, "NEW ");
    write(b, 8, "!");
    settle();
    const both = ["dog one!", "midNEW dle", "dog two"];
    expect(texts(a)).toEqual(both);
    expect(texts(b)).toEqual(both);
    expect(a.getDocument().stories?.h?.content.content?.[0]?.content?.[0]?.text).toBe("dog");
    a.commands.undo();
    settle();
    expect(texts(b)).toEqual(["cat one!", "midNEW dle", "cat two"]);
    expect(b.getDocument().stories?.h?.content.content?.[0]?.content?.[0]?.text).toBe("cat");
    b.commands.undo();
    b.commands.undo();
    settle();
    expect(texts(a)).toEqual(["cat one", "middle", "cat two"]);
  });

  it("^p^p to ^p while they write in an empty paragraph it takes: their text stays", () => {
    const { a, b, settle } = session(p("one"), p(), p("two"), p(), p("three"));
    replaceAll(a, "^p^p", "^p", { codes: true });
    expect(texts(a)).toEqual(["one", "two", "three"]);
    write(b, 6, "between");
    settle();
    expect(texts(a)).toEqual(texts(b));
    expect(texts(a).join("|")).toContain("between");
    expect(
      texts(a)
        .join("|")
        .replace(/between|\|/g, ""),
    ).toBe("onetwothree");
    a.commands.undo();
    settle();
    expect(texts(a)).toEqual(texts(b));
    expect(texts(a).join("|")).toContain("between");
    expect(texts(a).filter((t) => t && t !== "between")).toEqual(["one", "two", "three"]);
  });

  it("formatting goes to the words found, not to what they write beside them", () => {
    const { a, b, settle } = session(p("red", red), p("plain"), p("red too", red));
    replaceAll(a, "", "", { format: { run: [red] }, give: { run: [{ type: "bold" }] } });
    write(b, 9, "!");
    settle();
    expect(marksOf(b, 1)).toEqual([["pla!in", ""]]);
    expect(marksOf(b, 0)).toEqual([["red", expect.stringContaining("bold")]]);
    a.commands.undo();
    settle();
    expect(marksOf(b, 0)).toEqual([["red", "color"]]);
    expect(marksOf(b, 1)).toEqual([["pla!in", ""]]);
  });

  it("tracked, both people's changes are there, and undo takes only one's", () => {
    const { a, b, settle } = session(p("one"), p(), p("two cat"));
    a.run(setTrackChanges(true));
    settle();
    replaceAll(a, "^p^p", "^p", { codes: true });
    replaceAll(a, "cat", "dog");
    write(b, 4, "!");
    settle();
    expect(a.getDocument()).toEqual(b.getDocument());
    const mine = trackedChanges(b.state.doc).length;
    a.commands.undo();
    a.commands.undo();
    settle();
    expect(texts(b)).toEqual(["one!", "", "two cat"]);
    expect(trackedChanges(b.state.doc).length).toBeLessThan(mine);
  });
});
