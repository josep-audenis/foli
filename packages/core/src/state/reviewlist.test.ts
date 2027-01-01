import { describe, expect, it } from "vitest";
import { createDocument, type FoliDocument, parseDocument } from "../v3/document.js";
import { deleteBackward } from "./commands.js";
import { createEditor } from "./editor.js";
import { findAll } from "./find.js";
import { undo } from "./history.js";
import { noteNumbers } from "./notes.js";
import { acceptChange, acceptEntries, nextChange, rejectEntries } from "./review.js";
import {
  changedProperties,
  entryText,
  placeOfEntry,
  type ReviewEntry,
  reviewList,
} from "./reviewlist.js";
import { TextSelection } from "./selection.js";
import { trackState } from "./track.js";

const p = (text: string, attrs?: object, marks?: object[]) => ({
  type: "paragraph",
  ...(attrs ? { attrs } : {}),
  content: [{ type: "text", text, ...(marks ? { marks } : {}) }],
});
const by = (id: number, author = "Ana", extra = {}) => ({
  id,
  author,
  date: "2026-01-02T10:00:00Z",
  ...extra,
});
const document = (content: object[], stories: object = {}) =>
  parseDocument({
    ...createDocument(),
    content: { type: "doc", content },
    section: { headers: { default: "h1" } },
    stories: {
      h1: { kind: "header", content: { type: "doc", content: [p("Head ")] } },
      ...stories,
    },
  } as never);
const open = (doc: FoliDocument) => createEditor({ document: doc, author: "Me" });
const lines = (editor: ReturnType<typeof open>) =>
  reviewList(editor.state).map(
    (e) => `${e.part} ${e.kind} ${e.author} ${entryText(editor.state, e)}`,
  );

describe("reviewList", () => {
  it("lists typing over several paragraphs as one line, by person", () => {
    const editor = open(
      document([
        p("one", { revision: { insertion: by(1) } }, [{ type: "insertion", attrs: by(1) }]),
        p("two", undefined, [{ type: "insertion", attrs: by(2) }]),
        p("three", undefined, [{ type: "insertion", attrs: by(3, "Bo") }]),
      ]),
    );
    expect(lines(editor)).toEqual(["body insertion Ana one two", "body insertion Bo three"]);
    const [first] = reviewList(editor.state);
    expect(first?.ids).toEqual([1, 2]);
  });

  it("lists a move once, where it went, and accepts it whole", () => {
    const moved = { move: "move1" };
    const editor = open(
      document([
        p("gone", undefined, [{ type: "deletion", attrs: by(1, "Ana", moved) }]),
        p("middle"),
        p("gone", undefined, [{ type: "insertion", attrs: by(2, "Ana", moved) }]),
      ]),
    );
    const list = reviewList(editor.state);
    expect(list).toHaveLength(1);
    expect(list[0]).toMatchObject({ kind: "move", ids: [1, 2] });
    expect(list[0]?.from).toBeGreaterThan(8);
    expect(editor.run(acceptEntries(list))).toBe(true);
    expect(reviewList(editor.state)).toEqual([]);
    expect(editor.state.doc.textContent).toBe("middlegone");
  });

  it("settles the line meant, not others of the same id", () => {
    const ins = (text: string, id: number, author = "Ana") => ({
      type: "text",
      text,
      marks: [{ type: "insertion", attrs: by(id, author) }],
    });
    const split = () =>
      open(
        document([
          {
            type: "paragraph",
            content: [ins("Hello ", 1), ins("wide ", 2, "Bo"), ins("world", 1)],
          },
          p("-"),
          p("First", undefined, [{ type: "insertion", attrs: by(7) }]),
          p("-"),
          p("Second", undefined, [{ type: "insertion", attrs: by(7) }]),
        ]),
      );
    const editor = split();
    const [hello, , world, , second] = reviewList(editor.state);
    expect(editor.run(rejectEntries([world as never, second as never]))).toBe(true);
    expect(editor.state.doc.textContent).toBe("Hello wide -First-");
    // Its place as it was before the other edit: still that line.
    expect(editor.run(rejectEntries([hello as never]))).toBe(true);
    expect(editor.state.doc.textContent).toBe("wide -First-");
    // By ids alone: wherever they are.
    const all = split();
    expect(all.run(rejectEntries([{ story: null, ids: [1] }]))).toBe(true);
    expect(all.state.doc.textContent).toBe("wide -First-Second");
  });

  it("knows a line read before typing moved it from another of its id", () => {
    const ins = (text: string, id: number, author = "Ana") => ({
      type: "text",
      text,
      marks: [{ type: "insertion", attrs: by(id, author) }],
    });
    const content = [ins("he", 1), ins("ZZ", 2, "Bo"), ins("llo", 1)];
    const left = ["12345ZZllo", "12345hello", "12345heZZ"];
    for (const [i, text] of left.entries()) {
      const editor = open(document([{ type: "paragraph", content }]));
      const line = reviewList(editor.state)[i] as ReviewEntry;
      editor.dispatch(editor.state.tr.insertText("12345", 1));
      const entries = reviewList(editor.state);
      expect(placeOfEntry(line, entries)).toBe(i);
      expect(editor.run(rejectEntries([line]))).toBe(true);
      expect(editor.state.doc.textContent).toBe(text);
    }
  });

  it("leaves a cell its last paragraph when the text of several is rejected", () => {
    const ins = { type: "insertion", attrs: by(1) };
    const cell = (...content: object[]) => ({ type: "tableCell", content });
    const row = (revision: object | null, ...content: object[]) => ({
      type: "tableRow",
      attrs: { revision },
      content,
    });
    const inserted = (text: string) => p(text, { revision: { insertion: by(1) } }, [ins]);
    const rows = [
      row(null, cell(p("a")), cell(p("b"))),
      row({ insertion: by(1) }, cell(inserted("first"), inserted("second")), cell(inserted("new"))),
    ];
    const editor = open(
      document([{ type: "table", attrs: { grid: [2000, 2000] }, content: rows }, p("end")]),
    );
    const line = reviewList(editor.state).find((e) => e.kind === "insertion") as ReviewEntry;
    expect(entryText(editor.state, line)).toBe("first second");
    expect(editor.run(rejectEntries([line]))).toBe(true);
    const cells: string[][] = [];
    editor.state.doc.descendants((node) => {
      if (node.type.name === "tableCell")
        cells.push(Array.from({ length: node.childCount }, (_, i) => node.child(i).textContent));
    });
    expect(cells).toEqual([["a"], ["b"], [""], ["new"]]);
  });

  it("settles a long list in time that grows with it, not with its square", () => {
    const many = (n: number, id = (i: number) => 2 * i) =>
      open(
        document(
          Array.from({ length: n }, (_, i) =>
            p(`a${i}`, undefined, [{ type: "insertion", attrs: by(id(i), i % 2 ? "Ana" : "Bo") }]),
          ),
        ),
      );
    const editor = many(20_000);
    const list = reviewList(editor.state);
    expect(list).toHaveLength(20_000);
    const start = performance.now();
    expect(editor.can(acceptEntries(list))).toBe(true);
    // 10 ms here; over a second when the ids were copied for each.
    expect(performance.now() - start).toBeLessThan(500);
    // As many of one id (a compared table's): 5 seconds when each was looked for among all.
    const one = many(10_000, () => 1);
    const same = reviewList(one.state);
    expect(same).toHaveLength(10_000);
    const from = performance.now();
    expect(one.can(acceptEntries(same))).toBe(true);
    expect(performance.now() - from).toBeLessThan(500);
  }, 30_000);

  it("reads a header's changes and resolves them from the body, as one undo step", () => {
    const editor = open(
      document([p("body", undefined, [{ type: "deletion", attrs: by(1) }]), p("end")], {
        h1: {
          kind: "header",
          content: {
            type: "doc",
            content: [p("Head", undefined, [{ type: "insertion", attrs: by(7, "Bo") }])],
          },
        },
      }),
    );
    expect(lines(editor)).toEqual(["body deletion Ana body", "header insertion Bo Head"]);
    const header = reviewList(editor.state).filter((e) => e.story);
    expect(editor.run(rejectEntries(header))).toBe(true);
    expect(lines(editor)).toEqual(["body deletion Ana body"]);
    editor.run(undo);
    expect(lines(editor)).toHaveLength(2);
    expect(editor.run(acceptEntries(reviewList(editor.state)))).toBe(true);
    expect(lines(editor)).toEqual([]);
    editor.run(undo);
    expect(lines(editor)).toHaveLength(2);
  });

  it("says what a formatting change changed", () => {
    const editor = open(
      document([
        p("bold", undefined, [
          { type: "bold" },
          { type: "fontSize", attrs: { value: 28 } },
          {
            type: "formatChange",
            attrs: {
              ...by(1),
              previous: [{ type: "italic" }, { type: "fontSize", attrs: { value: 28 } }],
            },
          },
        ]),
        p("centred", {
          justification: "center",
          formatChange: { ...by(2), previous: { spacing: { after: 200 } } },
        }),
      ]),
    );
    const [run, paragraph] = reviewList(editor.state);
    expect(changedProperties(editor.state, run as never).map((c) => [c.name, !!c.value])).toEqual([
      ["bold", true],
      ["italic", false],
    ]);
    expect(
      changedProperties(editor.state, paragraph as never)
        .map((c) => c.name)
        .sort(),
    ).toEqual(["justification", "spacing"]);
  });

  it("gives the same list for a document that stayed the same", () => {
    const editor = open(document([p("x", undefined, [{ type: "insertion", attrs: by(1) }])]));
    expect(reviewList(editor.state)).toBe(reviewList(editor.state));
  });
});

describe("setShownMarkup", () => {
  const ins = (id: number, author: string) => [{ type: "insertion", attrs: by(id, author) }];
  const del = (id: number, author: string) => [{ type: "deletion", attrs: by(id, author) }];
  const runs = (...content: [string, object[]?][]) => ({
    type: "paragraph",
    content: content.map(([text, marks]) => ({ type: "text", text, ...(marks ? { marks } : {}) })),
  });
  const changed = () =>
    open(document([runs(["ab"], ["gone", del(1, "Bo")], ["cd"], ["new", ins(2, "Bo")]), p("end")]));
  const at = (editor: ReturnType<typeof open>, pos: number) =>
    editor.dispatch(editor.state.tr.setSelection(TextSelection.create(editor.state.doc, pos)));

  it("is no part of the document, its undo list or what is sent", () => {
    const editor = changed();
    const { doc } = editor.state;
    const json = JSON.stringify(editor.getDocument());
    expect(editor.commands.setShownMarkup({ hiddenAuthors: ["Bo"] })).toBe(true);
    expect(editor.commands.setShownMarkup({ comments: false })).toBe(true);
    expect(trackState(editor.state)?.markup).toEqual({ hiddenAuthors: ["Bo"], comments: false });
    expect(editor.state.doc).toBe(doc);
    expect(JSON.stringify(editor.getDocument())).toBe(json);
    expect(editor.run(undo)).toBe(false);
  });

  it("steps Backspace over deleted text that is not shown, and leaves shown text to it", () => {
    for (const markup of [
      { changes: false },
      { hiddenAuthors: ["Bo"] },
      { balloons: "all" },
    ] as const) {
      const editor = changed();
      editor.commands.setShownMarkup(markup);
      at(editor, 7);
      editor.run(deleteBackward());
      expect(editor.state.doc.firstChild?.textContent).toBe("agonecdnew");
    }
    const editor = changed();
    editor.commands.setShownMarkup({ hiddenAuthors: ["Ana"], formatting: false });
    at(editor, 7);
    editor.run(deleteBackward());
    expect(editor.state.doc.firstChild?.textContent).toBe("abgoncdnew");
  });

  it("finds what shows only", () => {
    const editor = changed();
    expect(findAll(editor, "gone")).toHaveLength(1);
    editor.commands.setShownMarkup({ hiddenAuthors: ["Bo"] });
    expect(findAll(editor, "gone")).toHaveLength(0);
    expect(findAll(editor, "abcdnew")).toHaveLength(1);
  });

  it("goes to hidden changes, but never into deleted text nobody sees", () => {
    const editor = changed();
    editor.commands.setShownMarkup({ hiddenAuthors: ["Bo"] });
    at(editor, 1);
    expect(editor.run(nextChange)).toBe(true);
    expect([editor.state.selection.from, editor.state.selection.to]).toEqual([9, 12]);
    // In a balloon it is seen: the place it was deleted at.
    editor.commands.setShownMarkup({ hiddenAuthors: [], balloons: "all" });
    at(editor, 1);
    expect(editor.run(nextChange)).toBe(true);
    expect([editor.state.selection.from, editor.state.selection.to]).toEqual([3, 3]);
    expect(editor.run(acceptChange)).toBe(true);
    expect(editor.state.doc.firstChild?.textContent).toBe("abcdnew");
  });

  it("lists every change, shown or not", () => {
    const editor = changed();
    editor.commands.setShownMarkup({ changes: false, hiddenAuthors: ["Bo"] });
    expect(lines(editor)).toHaveLength(2);
  });

  it("numbers the notes that show", () => {
    const editor = open(
      document(
        [
          {
            type: "paragraph",
            content: [
              { type: "noteReference", attrs: { story: "footnote:1" }, marks: del(1, "Bo") },
              { type: "noteReference", attrs: { story: "footnote:2" } },
            ],
          },
        ],
        Object.fromEntries(
          ["footnote:1", "footnote:2"].map((id) => [
            id,
            { kind: "footnote", content: { type: "doc", content: [p("note")] } },
          ]),
        ),
      ),
    );
    const envelope = editor.getDocument() as FoliDocument;
    const shown = (hideDeleted: (author: string) => boolean) =>
      noteNumbers(editor.state.doc, envelope, { hideDeleted }).map((n) => n.text);
    expect(shown(() => false)).toEqual(["1", "2"]);
    expect(shown((author) => author === "Bo")).toEqual(["", "1"]);
  });
});
