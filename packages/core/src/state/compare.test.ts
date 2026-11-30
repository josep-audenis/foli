import { describe, expect, it } from "vitest";
import type { MarkJSON, NodeJSON } from "../model/index.js";
import type { FoliDocument } from "../v3/document.js";
import { compareDocuments, diff } from "./compare.js";
import { createEditor } from "./editor.js";
import { acceptAllChanges, rejectAllChanges, trackedChanges } from "./review.js";

const DATE = "2026-11-30T12:00:00Z";
const text = (value: string, marks?: MarkJSON[]): NodeJSON =>
  marks ? { type: "text", text: value, marks } : { type: "text", text: value };
const p = (value: string | NodeJSON[], style?: string): NodeJSON => ({
  type: "paragraph",
  ...(style ? { attrs: { style } } : {}),
  ...(value.length ? { content: typeof value === "string" ? [text(value)] : value } : {}),
});
const table = (...rows: string[][]): NodeJSON => ({
  type: "table",
  attrs: { grid: (rows[0] ?? []).map(() => 2000) },
  content: rows.map((r) => ({
    type: "tableRow",
    content: r.map((c) => ({ type: "tableCell", content: [p(c)] })),
  })),
});
const doc = (...blocks: NodeJSON[]): FoliDocument => ({
  schemaVersion: 5,
  section: {},
  defaults: {},
  styles: [
    { id: "Normal", type: "paragraph", name: "Normal", isDefault: true, next: "Normal" },
    { id: "Heading1", type: "paragraph", name: "heading 1" },
  ],
  numbering: { abstracts: [], instances: [] },
  comments: [],
  content: { type: "doc", content: blocks },
});

const compare = (a: FoliDocument, b: FoliDocument) =>
  compareDocuments(a, b, { author: "Compare", date: DATE });
const changes = (d: FoliDocument) => trackedChanges(createEditor({ document: d }).state.doc);
const resolved = (d: FoliDocument, accept: boolean) => {
  const editor = createEditor({ document: d });
  editor.run(accept ? acceptAllChanges() : rejectAllChanges());
  return editor.getDocument().content;
};
const body = (d: FoliDocument) => createEditor({ document: d }).getDocument().content;
/** Accepting all gives the revised body; rejecting all, the original's. */
function roundTrips(a: FoliDocument, b: FoliDocument): FoliDocument {
  const result = compare(a, b);
  expect(resolved(result, true)).toEqual(body(b));
  expect(resolved(result, false)).toEqual(body(a));
  return result;
}
const kinds = (d: FoliDocument) =>
  changes(d).map((c) => [
    c.kind,
    createEditor({ document: d }).state.doc.textBetween(c.from, c.to),
  ]);

describe("compareDocuments", () => {
  it("finds no change between identical documents", () => {
    const a = doc(p("One"), table(["a", "b"]), p("Two", "Heading1"));
    const result = roundTrips(a, a);
    expect(changes(result)).toEqual([]);
    expect(result.content).toEqual(body(a));
  });

  it("shows a word replaced as a deletion and an insertion, by word", () => {
    const result = roundTrips(doc(p("The quick brown fox.")), doc(p("The slow brown fox jumps.")));
    expect(kinds(result)).toEqual([
      ["deletion", "quick"],
      ["insertion", "slow"],
      ["insertion", " jumps"],
    ]);
    expect(changes(result).every((c) => c.author === "Compare" && c.date === DATE)).toBe(true);
  });

  it("shows paragraphs added and removed whole, at the start, middle and end", () => {
    const a = doc(
      p("First one."),
      p("Keep this."),
      p("Gone in the middle."),
      p("Keep that."),
      p("Last one."),
    );
    const b = doc(
      p("Keep this."),
      p("Keep that."),
      p("Brand new here."),
      p("Last one."),
      p("A new end."),
    );
    const result = roundTrips(a, b);
    expect(changes(result).map((c) => c.kind)).toEqual([
      "deletion",
      "paragraphDeletion",
      "deletion",
      "paragraphDeletion",
      "insertion",
      "paragraphInsertion",
      "insertion",
      "paragraphInsertion",
    ]);
  });

  it("pairs a changed paragraph with its old self beside one inserted", () => {
    const result = roundTrips(
      doc(p("Alpha stays."), p("The second paragraph has several words."), p("End.")),
      doc(
        p("Alpha stays."),
        p("Wholly new."),
        p("The second paragraph has many words."),
        p("End."),
      ),
    );
    expect(kinds(result)).toEqual([
      ["insertion", "Wholly new."],
      ["paragraphInsertion", ""],
      ["deletion", "several"],
      ["insertion", "many"],
    ]);
  });

  it("removes the last paragraph", () => {
    roundTrips(doc(p("Stays."), p("Goes away at the end.")), doc(p("Stays.")));
    roundTrips(doc(p("Stays.")), doc(p("Stays."), p("Comes at the end.")));
  });

  it("compares a table cell by cell", () => {
    const result = roundTrips(
      doc(p("x"), table(["a1", "b1"], ["a2", "b2"]), p("y")),
      doc(p("x"), table(["a1", "b1 changed"], ["a2", "b2"], ["a3", "b3"]), p("y")),
    );
    expect(changes(result).map((c) => c.kind)).toEqual([
      "insertion",
      "rowInsertion",
      "insertion",
      "paragraphInsertion",
      "insertion",
      "paragraphInsertion",
    ]);
  });

  it("deletes and inserts a table whose columns differ, a paragraph between them", () => {
    const result = roundTrips(
      doc(p("x"), table(["a", "b"]), p("y")),
      doc(p("x"), table(["a", "b", "c"]), p("y")),
    );
    expect(changes(result).map((c) => c.kind)).toContain("rowDeletion");
    expect(changes(result).map((c) => c.kind)).toContain("rowInsertion");
    // At the start, and nested in a cell.
    roundTrips(doc(table(["a", "b"]), p("y")), doc(table(["a"]), p("y")));
    const nested = (inner: NodeJSON): NodeJSON => ({
      type: "table",
      attrs: { grid: [4000] },
      content: [{ type: "tableRow", content: [{ type: "tableCell", content: [inner, p("")] }] }],
    });
    roundTrips(doc(nested(table(["a", "b"])), p("y")), doc(nested(table(["a", "b", "c"])), p("y")));
  });

  it("removes what an empty document's comparison inserted, many paragraphs, on reject", () => {
    roundTrips(doc(p("")), doc(p("One."), p("Two."), table(["c"]), p("Three.")));
    roundTrips(doc(p("A.")), doc(p("A."), p("B."), p("C.")));
  });

  it("records formatting: a run's and a paragraph's", () => {
    const bold: MarkJSON = { type: "bold" };
    const result = compare(
      doc(p([text("Plain words here.")]), p("Title")),
      doc(p([text("Plain "), text("words", [bold]), text(" here.")]), p("Title", "Heading1")),
    );
    expect(changes(result).map((c) => c.kind)).toEqual(["formatting", "paragraphFormatting"]);
    expect(resolved(result, true)).toEqual(
      body(doc(p([text("Plain "), text("words", [bold]), text(" here.")]), p("Title", "Heading1"))),
    );
  });

  it("deletes and inserts an atomic object that differs", () => {
    const result = roundTrips(
      doc(p([text("a"), { type: "tab" }, text("b")])),
      doc(p([text("a"), { type: "hardBreak" }, text("b")])),
    );
    expect(changes(result).map((c) => c.kind)).toEqual(["deletion", "insertion"]);
  });

  it("compares as if the inputs' own changes were accepted", () => {
    const ins: MarkJSON = { type: "insertion", attrs: { id: 7, author: "X", date: DATE } };
    const del: MarkJSON = { type: "deletion", attrs: { id: 8, author: "X", date: DATE } };
    const a = doc(p([text("one "), text("two ", [del]), text("three", [ins])]));
    const result = compare(a, doc(p("one three")));
    expect(changes(result)).toEqual([]);
    const later = compare(a, doc(p("one three four")));
    expect(changes(later).map((c) => c.kind)).toEqual(["insertion"]);
  });

  it("stays bounded on huge, wholly different documents", () => {
    const many = (n: number, word: string) =>
      doc(...Array.from({ length: n }, (_, i) => p(`${word} ${i} ${word}`)));
    const start = Date.now();
    const result = compare(many(5_000, "alpha"), many(5_000, "beta"));
    expect(changes(result).length).toBeGreaterThan(5_000);
    // One paragraph of 100,000 words each, none shared: 1e10 cells, never filled.
    const words = (w: string, n: number) =>
      Array.from({ length: n }, (_, i) => `${w}${i}`).join(" ");
    compare(doc(p(words("a", 100_000))), doc(p(words("b", 100_000))));
    expect(Date.now() - start).toBeLessThan(30_000);
  }, 60_000);
});

describe("compareDocuments and notes (43.8)", () => {
  it("gives deleted text's note reference a copy of its note: one reference a note", () => {
    const noted = p([text("Noted"), { type: "noteReference", attrs: { story: "footnote:1" } }]);
    const withNote = (d: FoliDocument): FoliDocument => ({
      ...d,
      stories: {
        "footnote:1": {
          kind: "footnote",
          content: { type: "doc", content: [p([{ type: "noteMark" }, text(" n")])] },
        },
      },
    });
    // Moved: deleted at its old place, inserted at its new one (rejected, the copy's).
    const result = compare(
      withNote(doc(noted, p("one"), p("two"))),
      withNote(doc(p("one"), p("two"), noted)),
    );
    const stories: string[] = [];
    createEditor({ document: result }).state.doc.descendants((node) => {
      if (node.type.name === "noteReference") stories.push(String(node.attrs.story));
    });
    expect(stories).toEqual(["footnote:2", "footnote:1"]);
    expect(Object.keys(result.stories ?? {}).sort()).toEqual(["footnote:1", "footnote:2"]);
  });
});

describe("diff", () => {
  const ops = (a: string, b: string) =>
    diff([...a], [...b])
      .map(([op, i, j]) => (op === 0 ? a[i] : op === 1 ? `-${a[i]}` : `+${b[j]}`))
      .join("");

  it("is a longest common subsequence", () => {
    expect(ops("abcdef", "abxdeyf")).toBe("ab-c+xde+yf");
    expect(ops("", "ab")).toBe("+a+b");
  });

  it("falls back to patience beyond its budget, and to delete and insert", () => {
    const a = Array.from({ length: 3000 }, (_, i) => `k${i}`);
    const b = [...a].reverse().concat("x");
    const out = diff(a, b, { cells: 0 });
    expect(out.filter(([op]) => op === 1).length).toBe(out.filter(([op]) => op === 2).length - 1);
    const kept = diff(["u", ...a, "v"], ["w", ...a, "z"], { cells: 0 });
    expect(kept.filter(([op]) => op === 0).length).toBe(3000);
  });
});
