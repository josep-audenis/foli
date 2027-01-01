import { describe, expect, it } from "vitest";
import type { NodeJSON } from "../model/index.js";
import type { FoliDocument } from "../v3/document.js";
import { combineDocuments, combineDocumentsAsync } from "./combine.js";
import { createEditor, type Editor } from "./editor.js";
import { acceptAllChanges, rejectAllChanges, trackedChanges } from "./review.js";
import { deleteRows, insertRow } from "./tablecommands.js";

const text = (value: string): NodeJSON => ({ type: "text", text: value });
const p = (value: string | NodeJSON[]): NodeJSON => ({
  type: "paragraph",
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
  schemaVersion: 20,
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

/** A copy of `from` with `author`'s tracked changes. */
function by(author: string, from: FoliDocument, edit: (editor: Editor) => void): FoliDocument {
  const editor = createEditor({ document: from });
  editor.commands.setTrackChanges(true, author);
  edit(editor);
  return editor.getDocument();
}
/** Types `value` after the first `after`, or in place of `instead`. */
const type = (editor: Editor, after: string, value: string) => {
  const at = find(editor, after) + after.length;
  editor.select(at);
  editor.commands.insertText(value);
};
const find = (editor: Editor, words: string): number => {
  let found = -1;
  editor.state.doc.descendants((node, pos) => {
    if (found < 0 && node.isTextblock) {
      const at = node.textBetween(0, node.content.size, "", "\ufffc").indexOf(words);
      if (at >= 0) found = pos + 1 + at;
    }
    return found < 0;
  });
  return found;
};
const cut = (editor: Editor, words: string) => {
  const at = find(editor, words);
  editor.dispatch(editor.state.tr.delete(at, at + words.length));
};
const combine = (a: FoliDocument, b: FoliDocument, options: object = {}) =>
  combineDocuments(a, b, { author: "Me", date: "2026-11-30T12:00:00Z", ...options });
/** `who+text`, `who-text`, `who~text` and, for a paragraph's or row's, `who+kind`. */
const changes = (d: FoliDocument) => {
  const { state } = createEditor({ document: d });
  return trackedChanges(state.doc).map(({ kind, author, from, to }) => {
    const sign = /formatting/i.test(kind) ? "~" : /insertion/i.test(kind) ? "+" : "-";
    const words = ["insertion", "deletion", "formatting"].includes(kind)
      ? state.doc.textBetween(from, to)
      : `<${kind}>`;
    return `${author}${sign}${words}`;
  });
};
/** A document's text with no ids or dates of changes. */
const plain = (d: FoliDocument) =>
  JSON.parse(
    JSON.stringify(createEditor({ document: d }).getDocument().content, (key, value) =>
      key === "id" || key === "date" ? undefined : value,
    ),
  );
const settled = (d: FoliDocument, run: (editor: Editor) => void) => {
  const editor = createEditor({ document: d });
  run(editor);
  return editor.getDocument();
};
const rejected = (d: FoliDocument) => settled(d, (e) => e.run(rejectAllChanges()));

describe("combineDocuments", () => {
  const base = doc(p("One two three four."), p("Second para here."), p("End."));

  it("keeps both people's changes, under their names", () => {
    const ana = by("Ana", base, (e) => {
      type(e, "One ", "big ");
      cut(e, "three ");
    });
    const bob = by("Bob", base, (e) => {
      type(e, "One ", "red ");
      cut(e, "three ");
      type(e, "Second ", "extra ");
    });
    const both = combine(ana, bob);
    expect(changes(both)).toEqual(["Ana+big ", "Bob+red ", "Ana-three ", "Bob+extra "]);
    expect(plain(rejected(both))).toEqual(plain(base));
  });

  it("holds one formatting change of a text, whose is asked", () => {
    const word = (e: Editor) => {
      const at = find(e, "Second");
      e.select(at, at + 6);
    };
    const ana = by("Ana", base, (e) => {
      word(e);
      e.commands.toggleMark("bold");
    });
    const bob = by("Bob", base, (e) => {
      word(e);
      e.commands.toggleMark("italic");
    });
    expect(changes(combine(ana, bob))).toEqual(["Ana~Second"]);
    expect(JSON.stringify(combine(ana, bob).content)).toContain('"bold"');
    const theirs = combine(ana, bob, { formattingFrom: "revised" });
    expect(changes(theirs)).toEqual(["Bob~Second"]);
    expect(JSON.stringify(theirs.content)).not.toContain('"bold"');
    expect(changes(combine(base, bob))).toEqual(["Bob~Second"]);
  });

  it("gives a document back with itself, and with what it was", () => {
    const ana = by("Ana", base, (e) => {
      type(e, "On", "XX");
      cut(e, "ond pa");
      e.select(find(e, "here"));
      e.commands.splitBlock();
    });
    expect(plain(combine(ana, ana))).toEqual(plain(ana));
    expect(plain(combine(ana, base))).toEqual(plain(ana));
    expect(plain(combine(base, ana))).toEqual(plain(ana));
  });

  it("shows what differs untracked as the user's, and what one has accepted once", () => {
    const edited = doc(p("One two 3 four."), p("Second para here."), p("End."));
    expect(changes(combine(base, edited))).toEqual(["Me-three", "Me+3"]);
    const ana = by("Ana", base, (e) => {
      type(e, "One ", "big ");
      cut(e, "para ");
    });
    const accepted = settled(ana, (e) => e.run(acceptAllChanges()));
    expect(changes(combine(ana, accepted))).toEqual(["Ana+big ", "Ana-para "]);
    expect(changes(combine(accepted, ana))).toEqual(["Ana+big ", "Ana-para "]);
  });

  it("combines tables cell by cell, with the rows each adds", () => {
    const grid = doc(p("Before"), table(["a one", "b"], ["c", "d"]), p("After"));
    const ana = by("Ana", grid, (e) => {
      type(e, "a one", " more");
      e.run(insertRow(1));
    });
    const bob = by("Bob", grid, (e) => {
      cut(e, "one");
      type(e, "d", "!");
      e.select(find(e, "c"));
      e.run(deleteRows);
    });
    const both = combine(ana, bob);
    expect(changes(both)).toEqual([
      "Bob-one",
      "Ana+ more",
      "Ana+<rowInsertion>",
      "Ana+<paragraphInsertion>",
      "Ana+<paragraphInsertion>",
      "Bob-<rowDeletion>",
      "Bob+!",
    ]);
    expect(plain(rejected(both))).toEqual(plain(grid));
  });

  it("combines headers and notes, and keeps the comments of both", () => {
    const story = (kind: string, words: string) =>
      ({ kind, content: { type: "doc", content: [p(words)] } }) as never;
    const full = {
      ...doc(
        p([text("Noted"), { type: "noteReference", attrs: { story: "footnote:1" } }]),
        p("End."),
      ),
      section: { headers: { default: "h" } },
      stories: { h: story("header", "Head"), "footnote:1": story("footnote", "Foot") },
    } as FoliDocument;
    const edit = (author: string) =>
      by(author, full, (e) => {
        for (const id of ["h", "footnote:1"])
          type(e.story(id) as Editor, id === "h" ? "Head" : "Foot", ` ${author}`);
        e.select(1, 6);
        e.commands.addComment(`From ${author}`, { author });
        type(e, "End", ` ${author}`);
      });
    const both = combine(edit("Ana"), edit("Bob"));
    for (const id of ["h", "footnote:1"])
      expect(JSON.stringify(both.stories?.[id])).toMatch(/ Ana".* Bob"/);
    expect(Object.keys(both.stories ?? {})).toHaveLength(2);
    expect(both.comments.map((c) => [c.id, c.author])).toEqual([
      [0, "Ana"],
      [1, "Bob"],
    ]);
    const anchors = JSON.stringify(both.content).match(/"commentReference"/g);
    expect(anchors).toHaveLength(2);
    expect(
      combine(edit("Ana"), edit("Bob"), { settings: { comments: false } }).comments,
    ).toHaveLength(1);
  });

  it("keeps a header two sections share, and the other copy's own of the second", () => {
    const head = (...words: object[]) =>
      ({ kind: "header", content: { type: "doc", content: [p(words as never)] } }) as never;
    const typed = { type: "insertion", attrs: { id: 7, author: "Bob", date: null } };
    const sections = (second: string | null, stories: object) =>
      ({
        ...doc({ ...p("One"), attrs: { section: { headers: { default: "h0" } } } }, p("Two")),
        section: second ? { headers: { default: second } } : {},
        stories,
      }) as FoliDocument;
    const ana = sections(null, { h0: head(text("Chapter one")) });
    const bob = sections("h1", {
      h0: head(text("Chapter one"), { ...text(" BOB"), marks: [typed] }),
      h1: head(text("Chapter two")),
    });
    /** What each section's header says, with every change accepted or rejected. */
    const says = (d: FoliDocument, settle: typeof acceptAllChanges) => {
      const editor = createEditor({ document: d });
      editor.run(settle());
      const { content, section, stories } = editor.getDocument();
      const first = content.content?.[0]?.attrs?.section as FoliDocument["section"] | undefined;
      return [first?.headers?.default, section.headers?.default ?? first?.headers?.default].map(
        (id) =>
          JSON.stringify(stories?.[id as string]?.content)
            .match(/(?<="text":")[^"]*/g)
            ?.join(""),
      );
    };
    const [one, two] = [combine(ana, bob), combine(bob, ana)];
    // Bob's typing is Bob's still, and no section says what is another's.
    for (const both of [one, two]) expect(JSON.stringify(both.stories)).toMatch(/"Bob"/);
    expect(says(one, acceptAllChanges)).toEqual(["Chapter one BOB", "Chapter two"]);
    expect(says(one, rejectAllChanges)).toEqual(["Chapter one", "Chapter one"]);
    expect(says(two, acceptAllChanges)).toEqual(["Chapter one BOB", "Chapter one"]);
    expect(says(two, rejectAllChanges)).toEqual(["Chapter one", "Chapter two"]);
  });

  it("takes formatting added to a pending formatting change for one of two", () => {
    const pending = (...more: object[]) =>
      doc(
        p([
          {
            ...text("Hello"),
            marks: [
              { type: "bold" },
              ...more,
              { type: "formatChange", attrs: { id: 1, author: "Carol", date: null, previous: [] } },
            ],
          } as never,
        ]),
      );
    const [ana, bob] = [pending(), pending({ type: "italic" })];
    expect(JSON.stringify(combine(ana, bob, { formattingFrom: "revised" }))).toContain("italic");
    expect(JSON.stringify(combine(ana, bob))).not.toContain("italic");
  });

  it("brings the notes, pictures, lists and styles the second has", () => {
    const list = {
      abstracts: [{ id: 1, levels: [] }],
      instances: [{ id: 1, abstract: 1 }],
    };
    const first = { ...base, numbering: list } as unknown as FoliDocument;
    const second = {
      ...doc(
        p("One two three four."),
        {
          type: "paragraph",
          attrs: { style: "Own", numbering: { id: 1, level: 0 } },
          content: [
            text("Mine"),
            { type: "noteReference", attrs: { story: "footnote:1" } },
            { type: "picture", attrs: { resource: "r", width: 900, height: 900 } },
          ],
        },
        p("Second para here."),
        p("End."),
      ),
      numbering: {
        abstracts: [{ id: 1, levels: [], multiLevelType: "multilevel" }],
        instances: [{ id: 1, abstract: 1 }],
      },
      stories: {
        "footnote:1": { kind: "footnote", content: { type: "doc", content: [p("Foot")] } },
      },
      resources: { r: { contentType: "image/png", url: "x.png" } },
    } as unknown as FoliDocument;
    second.styles.push({ id: "Own", type: "paragraph", name: "Own" });
    const both = combine(first, second);
    const added = both.content.content?.[1];
    expect(added?.attrs?.numbering).toEqual({ id: 2, level: 0 });
    expect(both.numbering.instances).toEqual([
      { id: 1, abstract: 1 },
      { id: 2, abstract: 2 },
    ]);
    expect(both.styles.at(-1)?.id).toBe("Own");
    expect(Object.keys(both.stories ?? {})).toHaveLength(1);
    expect(Object.keys(both.resources ?? {})).toEqual(["r"]);
  });

  it("holds an insertion both have once, when one of them edits in a word of it", () => {
    const start = by("Carol", base, (e) => type(e, "One ", "wonderful stuff "));
    const edits: [(e: Editor) => void, string[]][] = [
      [(e) => cut(e, "ful"), ["Carol+wonderful stuff ", "Bob-ful"]],
      [(e) => type(e, "wonder", "X"), ["Carol+wonder", "Bob+X", "Carol+ful stuff "]],
      [
        (e) => {
          e.select(find(e, "ful"));
          e.commands.splitBlock();
        },
        ["Carol+wonder", "Bob+<paragraphInsertion>", "Carol+ful stuff "],
      ],
    ];
    for (const [edit, want] of edits) {
      const bob = by("Bob", start, edit);
      for (const both of [combine(start, bob), combine(bob, start)]) {
        expect(changes(both)).toEqual(want);
        expect(plain(rejected(both))).toEqual(plain(base));
      }
    }
  });

  it("holds a row both have once, when one of them edits in it or takes it out", () => {
    const rows = doc(table(["one two", "b"], ["three four", "d"]), p("End."));
    const start = by("Carol", rows, (e) => {
      e.select(find(e, "three"));
      e.run(insertRow(-1));
      e.commands.insertText("new");
    });
    const typed = by("Bob", start, (e) => type(e, "new", " more"));
    expect(changes(combine(start, typed))).toEqual(changes(typed));
    expect(plain(combine(typed, start))).toEqual(plain(typed));
    const split = by("Ana", rows, (e) => {
      e.select(find(e, " four"));
      e.commands.splitBlock();
    });
    const gone = by("Bob", rows, (e) => {
      e.select(find(e, "three"));
      e.run(deleteRows);
    });
    for (const both of [combine(split, gone), combine(gone, split)]) {
      expect([...changes(both)].sort()).toEqual(["Ana+<paragraphInsertion>", "Bob-<rowDeletion>"]);
      expect(plain(rejected(both))).toEqual(plain(rows));
      expect(JSON.stringify(settled(both, (e) => e.run(acceptAllChanges())))).not.toContain("four");
    }
  });

  it("leaves an inserted row below the row it was put below", () => {
    const rows = (first: string) => doc(table([first, "b"], ["three", "d"]), p("End."));
    const ana = by("Ana", rows("one two"), (e) => {
      e.select(find(e, "one"));
      e.run(insertRow(1));
      e.commands.insertText("NEW");
    });
    for (const both of [combine(ana, rows("one 2")), combine(rows("one 2"), ana)])
      expect(JSON.stringify(both.content)).toMatch(/one .*NEW.*three/);
  });

  it("keeps to what changed where the same text comes again and again", () => {
    const form = doc(...Array.from({ length: 60 }, () => ["Name", "Date", "Sign"].map(p)).flat());
    const edit = (who: string, place: number) =>
      by(who, form, (e) => {
        let pos = 0;
        e.state.doc.forEach((_, offset, index) => {
          if (index === place) pos = offset;
        });
        e.select(pos + 5);
        e.commands.insertText(" full");
      });
    const [ana, bob] = [edit("Ana", 31), edit("Bob", 120)];
    expect(changes(combine(ana, bob))).toEqual(["Ana+ full", "Bob+ full"]);
    const accepted = settled(ana, (e) => e.run(acceptAllChanges()));
    expect(changes(combine(ana, accepted))).toEqual(["Ana+ full"]);
    const lines = (n: number) => doc(...Array.from({ length: n }, () => p("the same line")));
    const both = combine(lines(3000), lines(2990));
    expect(changes(both).filter((change) => !change.startsWith("Me-"))).toEqual([]);
    expect(changes(both).length).toBeLessThanOrEqual(20);
    expect(plain(rejected(both))).toEqual(plain(lines(3000)));
  });

  it("takes a field one has split a paragraph in, or typed in, for the same field", () => {
    const field = doc(
      p([
        text("See "),
        { type: "fieldStart" },
        { type: "fieldCode", attrs: { text: " REF x " } },
        { type: "fieldSeparator" },
        text("Section one"),
        { type: "fieldEnd" },
        text("."),
      ]),
      p("End."),
    );
    const split = by("Ana", field, (e) => {
      e.select(find(e, "one"));
      e.commands.splitBlock();
    });
    const typed = by("Ana", field, (e) => type(e, "one", "!"));
    for (const ana of [split, typed]) {
      expect(plain(combine(ana, field))).toEqual(plain(ana));
      expect(plain(combine(field, ana))).toEqual(plain(ana));
    }
  });

  it("leaves replies out with comments, and spaces when they are not compared", () => {
    const comment = (id: number, author: string, parent?: number) => ({
      id,
      author,
      content: [p("said")],
      ...(parent === undefined ? {} : { parent }),
    });
    const body = p([
      { type: "commentStart", attrs: { id: 0 } },
      text("x"),
      { type: "commentEnd", attrs: { id: 0 } },
      { type: "commentReference", attrs: { id: 0 } },
    ]);
    const one = { ...doc(body), comments: [comment(0, "A")] };
    const two = { ...doc(body), comments: [comment(0, "A"), comment(1, "B", 0)] };
    expect(combine(one, two).comments).toHaveLength(2);
    expect(combine(one, two, { settings: { comments: false } }).comments).toHaveLength(1);
    const off = { settings: { whiteSpace: false } };
    expect(changes(combine(doc(p("end  .")), doc(p("end.")), off))).toEqual([]);
  });

  it("stops when asked", async () => {
    const stop = new AbortController();
    stop.abort(new Error("stopped"));
    const options = { author: "Me", signal: stop.signal };
    await expect(combineDocumentsAsync(base, base, options)).rejects.toThrow("stopped");
    expect(await combineDocumentsAsync(base, base, { author: "Me" })).toEqual(
      combineDocuments(base, base, { author: "Me" }),
    );
  });

  it("holds for random edits of two people", () => {
    let seed = 7;
    const random = (n: number) => {
      seed = (seed * 1103515245 + 12345) % 2147483648;
      return Math.floor((seed / 2147483648) * n);
    };
    const words = "alpha beta gamma delta one two the a and of".split(" ");
    const sentence = () => Array.from({ length: 3 + random(6) }, () => words[random(10)]).join(" ");
    const twice: [number, number] = [0, 0];
    const out: string[][] = [];
    for (let round = 0; round < 150; round++) {
      const start = doc(
        ...Array.from({ length: 1 + random(4) }, () => [
          ...(random(5) ? [] : [table([sentence(), "x"], ["y", sentence()])]),
          p(sentence()),
        ]).flat(),
        p(sentence()),
      );
      const edit = (author: string) =>
        by(author, start, (e) => {
          for (let k = 1 + random(4); k > 0; k--) {
            const size = e.state.doc.content.size;
            const from = 1 + random(size - 1);
            e.select(from);
            // Every other round at the start of a word, as people edit; else anywhere.
            const $from = e.state.selection.$from;
            const before = $from.parent.textBetween(0, $from.parentOffset);
            const at = round % 2 ? $from.pos : $from.start() + before.lastIndexOf(" ") + 1;
            e.select(at);
            const what = random(4);
            if (what === 0) e.commands.insertText(`${words[random(10)]} `);
            else if (what === 1) e.commands.splitBlock();
            else {
              const $at = e.state.doc.resolve(at);
              const rest = $at.parent.textBetween($at.parentOffset, $at.parent.content.size);
              const size = round % 2 ? 1 + random(8) : rest.search(/ |$/) + 1;
              const to = Math.min($at.end(), at + size);
              if (to <= at) continue;
              e.select(at, to);
              if (what === 2) e.commands.deleteSelection();
              else e.commands.toggleMark("bold");
            }
          }
        });
      const [ana, bob] = [edit("Ana"), edit("Bob")];
      const both = combine(ana, bob);
      const where = `round ${round}`;
      expect(plain(rejected(both)), where).toEqual(plain(rejected(ana)));
      expect(plain(combine(ana, ana)), where).toEqual(plain(ana));
      expect(plain(combine(start, bob)), where).toEqual(plain(bob));
      // What one has accepted already is there once.
      const accepted = settled(ana, (e) => e.run(acceptAllChanges()));
      for (const [x, y] of [
        [ana, accepted],
        [accepted, ana],
      ] as const)
        if (changes(combine(x, y)).join("|") !== changes(ana).join("|")) {
          twice[(round % 2) as 0 | 1]++;
          if (!(round % 2)) out.push([changes(ana).join("|"), changes(combine(x, y)).join("|")]);
        }
      // Bob's turned down, Ana's are as they were.
      const hers = settled(both, (e) => e.run(rejectAllChanges("Bob")));
      expect(changes(hers).join("|"), where).toBe(changes(ana).join("|"));
    }
    expect(twice, out.join("\n")).toEqual([0, 0]);
  }, 30_000);
});
