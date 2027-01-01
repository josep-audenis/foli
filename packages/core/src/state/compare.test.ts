import { describe, expect, it } from "vitest";
import type { MarkJSON, NodeJSON } from "../model/index.js";
import type { FoliDocument } from "../v3/document.js";
import { compareDocuments, compareDocumentsAsync, diff } from "./compare.js";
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

/** A document with a header, a note, a text box and a comment, each with the words given. */
const full = (said: string, more: Partial<FoliDocument> = {}): FoliDocument => {
  const story = (kind: string, content: NodeJSON[]) =>
    ({ kind, content: { type: "doc", content } }) as never;
  return {
    ...doc(
      p([
        { type: "commentStart", attrs: { id: 0 } },
        text("Noted"),
        { type: "commentEnd", attrs: { id: 0 } },
        { type: "commentReference", attrs: { id: 0 } },
        { type: "noteReference", attrs: { story: "footnote:1" } },
        { type: "textBox", attrs: { story: "box", width: 900_000, height: 300_000 } },
        text(" here."),
      ]),
    ),
    schemaVersion: 20,
    section: { headers: { default: "h1" } },
    comments: [{ id: 0, author: said, content: [p(`Comment ${said}`)] }],
    stories: {
      h1: story("header", [p(`Head ${said}`)]),
      "footnote:1": story("footnote", [p(`Foot ${said}`)]),
      box: story("textBox", [p(`Box ${said}`)]),
    },
    ...more,
  };
};
const storyText = (d: FoliDocument, id: string) => JSON.stringify(d.stories?.[id]?.content);
/** Each story's and the body's changes, `+text` and `-text`. */
const all = (d: FoliDocument) =>
  Object.fromEntries(
    [
      ["body", d.content] as const,
      ...Object.entries(d.stories ?? {}).map(([id, s]) => [id, s.content] as const),
    ].map(([id, content]) => {
      const found: string[] = [];
      const walk = (node: NodeJSON) => {
        for (const mark of node.type.startsWith("comment") ? [] : (node.marks ?? []))
          if (mark.type === "insertion") found.push(`+${node.text ?? node.type}`);
          else if (mark.type === "deletion") found.push(`-${node.text ?? node.type}`);
          else if (mark.type === "formatChange") found.push(`~${node.text ?? node.type}`);
        node.content?.forEach(walk);
      };
      walk(content);
      return [id, found];
    }),
  );

describe("rows and replies", () => {
  it("marks the cell that differs in a row of figures, not the row", () => {
    const made = compare(
      doc(table(["1", "100", "3"]), p("x")),
      doc(table(["1", "200", "3"]), p("x")),
    );
    expect(kinds(made).map(([kind]) => kind)).not.toContain("rowDeletion");
    expect(kinds(made).flatMap(([, words]) => words || [])).toEqual(["100", "200"]);
  });

  it("leaves out a reply only the original has with the comments", () => {
    const reply = { id: 1, author: "B", parent: 0, content: [p("reply")] };
    const a = { ...full("old"), comments: [...full("old").comments, reply] } as FoliDocument;
    expect(compare(a, full("old")).comments).toHaveLength(2);
    const off = { author: "C", settings: { comments: false } };
    expect(compareDocuments(a, full("old"), off).comments).toHaveLength(1);
  });
});

describe("headers, notes, text boxes and comments (56.3)", () => {
  it("compares each with the one in its place", () => {
    const result = compare(full("old"), full("new"));
    expect(all(result)).toEqual({
      body: [],
      h1: ["-old", "+new"],
      "footnote:1": ["-old", "+new"],
      box: ["-old", "+new"],
    });
    const editor = createEditor({ document: result });
    editor.run(rejectAllChanges());
    for (const id of ["h1", "footnote:1", "box"])
      expect(storyText(editor.getDocument(), id)).toBe(
        storyText(createEditor({ document: full("old") }).getDocument(), id),
      );
  });

  it("keeps both documents' comments, one they share once", () => {
    const result = compare(full("old"), full("new"));
    expect(result.comments.map((c) => [c.id, c.author])).toEqual([
      [0, "new"],
      [1, "old"],
    ]);
    const ids = JSON.stringify(result.content).match(/"commentReference","attrs":{"id":\d/g);
    expect(ids).toHaveLength(2);
    expect(compare(full("old"), full("old")).comments).toHaveLength(1);
    const without = compareDocuments(full("old"), full("new"), {
      author: "C",
      settings: { comments: false },
    });
    expect(without.comments.map((c) => c.author)).toEqual(["new"]);
  });

  it("shows a header only one of them has", () => {
    const { h1: _, ...stories } = full("new").stories ?? {};
    const none = full("new", { section: {}, stories });
    const added = compare(none, full("new"));
    expect(all(added).h1).toEqual(["+Head new"]);
    const gone = compare(full("old"), none);
    const id = gone.section.headers?.default as string;
    expect(all(gone)[id]).toEqual(["-Head old"]);
  });

  it("keeps the text box of a header only the original has, and its picture", () => {
    const story = (kind: string, content: NodeJSON[]) =>
      ({ kind, content: { type: "doc", content } }) as never;
    const picture = { type: "picture", attrs: { resource: "r", width: 900, height: 900 } };
    const box = { type: "textBox", attrs: { story: "b", width: 900_000, height: 300_000 } };
    const a = {
      ...doc(p("x")),
      schemaVersion: 20,
      section: { headers: { default: "h" } },
      stories: { h: story("header", [p([text("H"), box])]), b: story("textBox", [p([picture])]) },
      resources: { r: { contentType: "image/png", url: "ours.png" } },
    } as FoliDocument;
    const b = {
      ...doc(p([picture])),
      schemaVersion: 20,
      resources: { r: { contentType: "image/png", url: "theirs.png" } },
    } as FoliDocument;
    const result = compare(a, b);
    const kept = result.stories?.b?.content.content?.[0]?.content?.[0];
    expect(result.resources?.[String(kept?.attrs?.resource)]).toMatchObject({ url: "ours.png" });
    expect(result.resources?.r).toMatchObject({ url: "theirs.png" });
  });

  it("shows a section's own header gone for the one of the section before", () => {
    const story = (words: string) =>
      ({ kind: "header", content: { type: "doc", content: [p(words)] } }) as never;
    const first = {
      ...p("One"),
      attrs: { section: { headers: { default: "h1" } } },
    };
    const a = {
      ...doc(first, p("Two")),
      schemaVersion: 20,
      section: { headers: { default: "h2" } },
      stories: { h1: story("Head one"), h2: story("Head two") },
    } as FoliDocument;
    const b = {
      ...doc(first, p("Two")),
      schemaVersion: 20,
      stories: { h1: story("Head one") },
    } as FoliDocument;
    const result = compare(a, b);
    const own = result.section.headers?.default as string;
    expect(all(result)).toEqual({ body: [], h1: [], [own]: ["-two", "+one"] });
    const same = { ...a, stories: { ...a.stories, h2: story("Head one") } } as FoliDocument;
    expect(compare(same, b).section.headers).toBeUndefined();
  });

  it("finds a story changed behind a paragraph that reads the same, renumbered notes too", () => {
    const b = full("old");
    const renamed = JSON.parse(JSON.stringify(b).replaceAll("footnote:1", "footnote:7"));
    expect(all(compare(b, renamed))["footnote:7"]).toEqual([]);
    expect(all(compare(b, renamed)).body).toEqual([]);
  });

  it("gives a result that is not protected", () => {
    const controls = {
      "foli:protection": {
        kind: "other",
        ext: '<w:documentProtection w:edit="readOnly" w:enforcement="1"/>',
      },
    } as never;
    const result = compare(full("old", { controls }), full("new", { controls }));
    expect(result.controls).toBeUndefined();
    expect(all(result).h1).toEqual(["-old", "+new"]);
  });
});

describe("what is compared (56.3)", () => {
  const made = (a: NodeJSON, b: NodeJSON, options: object) =>
    compareDocuments(doc(a), doc(b), { author: "C", date: DATE, ...options });
  const off = (setting: string) => ({ settings: { [setting]: false } });

  it("leaves out what is not wanted, as the revised document has it", () => {
    const [a, b] = [p("The Cat sat  down"), p("The cat sat down")];
    expect(all(made(a, b, {})).body).toEqual(["-Cat", "+cat", "-  ", "+ "]);
    expect(all(made(a, b, off("case"))).body).toEqual(["-  ", "+ "]);
    expect(all(made(a, b, off("whiteSpace"))).body).toEqual(["-Cat", "+cat"]);
    const neither = made(a, b, { settings: { case: false, whiteSpace: false } });
    expect(neither.content).toEqual(body(doc(b)));
    expect(all(made(p("end"), p("end  ."), off("whiteSpace"))).body).toEqual(["+."]);

    const bold = p([text("word", [{ type: "bold" }])], "Heading1");
    expect(all(made(p("word"), bold, {})).body).toEqual(["~word"]);
    expect(made(p("word"), bold, off("formatting")).content).toEqual(body(doc(bold)));

    const [t, u] = [table(["a", "b"]), table(["a", "c"])];
    const end = p("End");
    const tables = (options: object) =>
      compareDocuments(doc(t, end), doc(u, end), { author: "C", ...options });
    expect(all(tables({})).body).toEqual(["-b", "+c"]);
    expect(tables(off("tables")).content).toEqual(body(doc(u, end)));
    expect(
      compareDocuments(doc(t, end), doc(end), { author: "C", ...off("tables") }).content,
    ).toEqual(body(doc(end)));

    for (const [setting, id] of [
      ["headers", "h1"],
      ["notes", "footnote:1"],
      ["textBoxes", "box"],
    ] as const) {
      const result = compareDocuments(full("old"), full("new"), { author: "C", ...off(setting) });
      expect(storyText(result, id)).toBe(
        storyText(createEditor({ document: full("new") }).getDocument(), id),
      );
      expect(Object.values(all(result)).flat()).toHaveLength(4);
    }
  });

  it("compares fields, or only that there is one", () => {
    const field = (result: string) =>
      p([
        { type: "fieldStart" },
        { type: "fieldCode", attrs: { text: " PAGE " } },
        { type: "fieldSeparator" },
        text(result),
        { type: "fieldEnd" },
      ]);
    expect(all(made(field("1"), field("2"), {})).body).toHaveLength(10);
    expect(made(field("1"), field("2"), off("fields")).content).toEqual(body(doc(field("2"))));
    expect(all(made(field("1"), p("x"), off("fields"))).body).toContain("-1");
  });

  it("shows the characters changed, a joined emoji whole", () => {
    const level = { level: "character" };
    const long = Array.from({ length: 500 }, (_, i) => `word${i % 50}`).join(" ");
    expect(all(made(p(`cat ${long} end`), p(`cart ${long} ends`), level)).body).toEqual([
      "+r",
      "+s",
    ]);
    expect(all(made(p("the colour of it"), p("the color of it"), level)).body).toEqual(["-u"]);
    const [family, smaller] = ["👨‍👩‍👧", "👨‍👩‍👦"];
    expect(all(made(p(`same words ${family}`), p(`same words ${smaller}`), level)).body).toEqual([
      `-${family}`,
      `+${smaller}`,
    ]);
  });
});

describe("compareDocumentsAsync", () => {
  it("gives the same, and stops", async () => {
    const many = (word: string) =>
      doc(...Array.from({ length: 3000 }, (_, i) => p(`Line ${i} ${i % 3 ? "same" : word} text.`)));
    const options = { author: "C", date: DATE };
    const [a, b] = [many("old"), many("new")];
    expect(await compareDocumentsAsync(a, b, options)).toEqual(compareDocuments(a, b, options));
    const stop = new AbortController();
    const running = compareDocumentsAsync(a, b, { ...options, signal: stop.signal });
    stop.abort(new Error("stopped"));
    await expect(running).rejects.toThrow("stopped");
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

  it("goes on part by part where nothing occurs once", () => {
    const [a, b] = [5000, 4990].map((n) => Array.from({ length: n }, (_, i) => `k${i % 7}`));
    const out = diff(a as string[], b as string[]);
    expect(out.filter(([op]) => op !== 0).length).toBeLessThan(40);
    expect(out.filter(([op]) => op !== 2).map(([, i]) => i)).toEqual([...(a as string[]).keys()]);
    expect(out.filter(([op]) => op !== 1).map(([, , j]) => j)).toEqual([...(b as string[]).keys()]);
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
