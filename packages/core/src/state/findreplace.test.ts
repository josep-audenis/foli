import fc from "fast-check";
import { describe, expect, it } from "vitest";
import type { NodeJSON } from "../model/index.js";
import type { ControlJSON, FoliDocument, StoryJSON, StyleJSON } from "../v3/document.js";
import { createDocument, SCHEMA_VERSION } from "../v3/document.js";
import { createEditor, type Editor } from "./editor.js";
import { type FindMatch, findAll, nextMatch, replace, replaceAll, search } from "./find.js";
import { type FindFormat, similarFormat } from "./findformat.js";
import { undoDepth } from "./history.js";
import { acceptAllChanges, rejectAllChanges } from "./review.js";
import { draftFormat, formatDraft } from "./styledraft.js";
import { setReviewView } from "./track.js";
import { setFontSize } from "./wordformat.js";

type Attrs = Record<string, unknown>;
const t = (text: string, ...marks: (string | NodeJSON)[]): NodeJSON => ({
  type: "text",
  text,
  ...(marks.length ? { marks: marks.map((m) => (typeof m === "string" ? { type: m } : m)) } : {}),
});
const node = (type: string, attrs?: Attrs, ...content: NodeJSON[]): NodeJSON => ({
  type,
  ...(attrs ? { attrs } : {}),
  ...(content.length ? { content } : {}),
});
const inline = (c: NodeJSON | string) => (typeof c === "string" ? t(c) : c);
const p = (...content: (NodeJSON | string)[]): NodeJSON =>
  node("paragraph", undefined, ...content.map(inline));
const pa = (attrs: Attrs, ...content: (NodeJSON | string)[]): NodeJSON =>
  node("paragraph", attrs, ...content.map(inline));
const table = (...cells: NodeJSON[][]): NodeJSON =>
  node(
    "table",
    { grid: cells.map(() => 2000) },
    node(
      "tableRow",
      undefined,
      ...cells.map((c) => node("tableCell", { width: { type: "dxa", value: 2000 } }, ...c)),
    ),
  );
const color = (value: string) => ({ type: "color", attrs: { value } });
const red = color("FF0000");
const style = (id: string, more: Partial<StyleJSON> = {}): StyleJSON => ({
  id,
  type: "paragraph",
  name: id,
  ...more,
});

const documentOf = (content: NodeJSON[], more: Partial<FoliDocument> = {}): FoliDocument => ({
  ...createDocument(),
  schemaVersion: SCHEMA_VERSION,
  ...more,
  content: node("doc", undefined, ...content),
});
const open = (content: NodeJSON[], more: Partial<FoliDocument> = {}, track = false) =>
  createEditor({ document: documentOf(content, more), trackChanges: track, author: "Me" });

/** Blocks as text: a table in brackets, its cells parted by `|`. */
const written = (nodes: readonly NodeJSON[] = []): string =>
  nodes
    .map((n) =>
      n.type === "table"
        ? `[${(n.content ?? []).map((r) => (r.content ?? []).map((c) => written(c.content)).join("|")).join("/")}]`
        : (n.content ?? []).map((c) => c.text ?? `<${c.type}>`).join(""),
    )
    .join("¶");
const body = (editor: Editor) => editor.getDocument().content.content ?? [];
const text = (editor: Editor) => written(body(editor));
const attrsOf = (editor: Editor, key: string) => body(editor).map((n) => n.attrs?.[key] ?? null);
const codes = { codes: true };
const reasons = (report: ReturnType<typeof replaceAll>) => report.refused.map((r) => r.reason);

describe("paragraph ends (54.1)", () => {
  it("take out the empty paragraph between two, which keep their own formatting", () => {
    const editor = open([
      pa({ justification: "center" }, "a"),
      pa({ justification: "right" }),
      pa({ style: "Heading1" }, "b"),
      p(),
      p(),
      p("c"),
    ]);
    expect(replaceAll(editor, "^p^p", "^p", codes)).toEqual({ replaced: 2, refused: [] });
    expect(text(editor)).toBe("a¶b¶¶c");
    expect(attrsOf(editor, "justification")).toEqual(["center", null, null, null]);
    expect(attrsOf(editor, "style")).toEqual([null, "Heading1", null, null]);
    expect(undoDepth(editor.state)).toBe(1);
    editor.commands.undo();
    expect(text(editor)).toBe("a¶¶b¶¶¶c");
    expect(attrsOf(editor, "justification")[1]).toBe("right");
  });

  it("join under the first one's formatting, and split into two of it", () => {
    const editor = open([pa({ style: "Heading1" }, "ab"), pa({ justification: "right" }, "cd")]);
    replaceAll(editor, "b^pc", "X", codes);
    expect(text(editor)).toBe("aXd");
    expect(attrsOf(editor, "style")).toEqual(["Heading1"]);
    replaceAll(editor, "X", "^p", codes);
    expect(text(editor)).toBe("a¶d");
    // Not the style that follows a heading: that is Enter's, at its end.
    expect(attrsOf(editor, "style")).toEqual(["Heading1", "Heading1"]);
  });

  it("stay where they have to: the last one, one before a table; a cell's is not found", () => {
    const editor = open([p("a"), table([p("b"), p("c")], [p("d")]), p("e")]);
    const report = replaceAll(editor, "^p", "", codes);
    expect(report.replaced).toBe(1);
    expect(reasons(report)).toEqual(["mark", "mark"]);
    expect(text(editor)).toBe("a¶[bc|d]¶e");
    // A paragraph more before the table: the one the replacement ends with is the one that stays.
    replaceAll(editor, "a^p", "x^py^p", codes);
    expect(text(editor)).toBe("x¶y¶[bc|d]¶e");
    // Two before it are one.
    replaceAll(editor, "y", "", codes);
    replaceAll(editor, "x^p^p", "x^p", codes);
    expect(text(editor)).toBe("x¶[bc|d]¶e");
  });

  it("are the section's where one ends, found by ^b and never taken out", () => {
    const section = { pageSize: { width: 12240, height: 15840 } };
    const editor = open([pa({ section }, "a"), p("b"), p()]);
    expect(findAll(editor, "^p", codes)).toHaveLength(2);
    expect(findAll(editor, "^b", codes)).toHaveLength(1);
    for (const to of ["", "^p", "x"])
      expect(reasons(replaceAll(editor, "^b", to, codes))).toEqual(["mark"]);
    // The text beside it can change.
    expect(replaceAll(editor, "a^b", "a^b", codes).problem).toBe("code");
    expect(replaceAll(editor, "a(^b)b", "x\\1y", { wildcards: true }).replaced).toBe(1);
    expect(text(editor)).toBe("x¶y¶");
    expect(attrsOf(editor, "section")[0]).toEqual(section);
  });

  it("keep a list, its items one fewer or one more", () => {
    const item = (...content: string[]) => pa({ numbering: { id: 1, level: 0 } }, ...content);
    const numbering = {
      abstracts: [{ id: 0, levels: [{ level: 0, format: "decimal", text: "%1.", start: 1 }] }],
      instances: [{ id: 1, abstract: 0 }],
    };
    const editor = open([item("one"), item(), item("two; three"), p("after")], { numbering });
    replaceAll(editor, "^p^p", "^p", codes);
    replaceAll(editor, "; ", "^p", codes);
    expect(text(editor)).toBe("one¶two¶three¶after");
    expect(attrsOf(editor, "numbering").map(Boolean)).toEqual([true, true, true, false]);
  });

  it("join in a header, a note and a text box, in one undo with the body", () => {
    const story = (kind: StoryJSON["kind"], ...content: NodeJSON[]): StoryJSON => ({
      kind,
      content: node("doc", undefined, ...content),
    });
    const editor = open([p("a", node("noteReference", { story: "n" })), p(), p("b")], {
      stories: {
        h: story("header", p("h"), p(), p("i")),
        n: story("footnote", p("n"), p(), p("o")),
      },
      section: { headers: { default: "h" } },
    });
    const all = () => {
      const { stories } = editor.getDocument();
      return [
        text(editor),
        written(stories?.h?.content.content),
        written(stories?.n?.content.content),
      ];
    };
    expect(replaceAll(editor, "^p^p", "^p", codes)).toEqual({ replaced: 3, refused: [] });
    expect(all()).toEqual(["a<noteReference>¶b", "h¶i", "n¶o"]);
    expect(undoDepth(editor.state)).toBe(1);
    editor.commands.undo();
    expect(all()).toEqual(["a<noteReference>¶¶b", "h¶¶i", "n¶¶o"]);
  });

  it("are not joined over a content control's edge, nor in a locked one", () => {
    const controls: Record<string, ControlJSON> = {
      c: { kind: "richText" },
      l: { kind: "richText", lock: "contentLocked" },
    };
    const editor = open(
      [
        p("a"),
        pa({ controls: ["c"] }, "b"),
        pa({ controls: ["c"] }, "c"),
        pa({ controls: ["l"] }, "d"),
        pa({ controls: ["l"] }, "e"),
        p("f"),
      ],
      { controls },
    );
    const report = replaceAll(editor, "^p", " ", codes);
    // Between b and c only: a|b and c|d run over an edge, d|e is locked, e|f too, f is the last.
    expect(text(editor)).toBe("a¶b c¶d¶e¶f");
    expect(report.replaced).toBe(1);
    expect(new Set(reasons(report))).toEqual(new Set(["control", "locked", "mark"]));
  });

  it("run through text that a deleted end joins in the final view", () => {
    const revision = { deletion: { id: 1, author: "B", date: null } };
    const editor = open([pa({ revision }, "ab"), p("cd")]);
    expect(findAll(editor, "^p", codes)).toHaveLength(2);
    expect(reasons(replaceAll(editor, "b^p", "x", codes))).toEqual(["deleted"]);
    setReviewView("final")(editor.state, editor.dispatch);
    expect(findAll(editor, "^p", codes)).toHaveLength(1);
    expect(findAll(editor, "bc", codes)).toHaveLength(0);
    expect(findAll(editor, "b*c", { wildcards: true })).toHaveLength(1);
  });
});

describe("what a replacement keeps", () => {
  const notes = {
    stories: {
      n: { kind: "footnote" as const, content: node("doc", undefined, p("note")) },
      e: { kind: "endnote" as const, content: node("doc", undefined, p("end")) },
    },
  };
  const note = node("noteReference", { story: "n" });

  it("refuses to lose a note or a picture, and leaves them where ^& and groups keep them", () => {
    const editor = open([p("see", note, " here"), p(node("noteReference", { story: "e" }))], notes);
    expect(findAll(editor, "^f", codes)).toHaveLength(1);
    expect(findAll(editor, "^e", codes)).toHaveLength(1);
    expect(reasons(replaceAll(editor, "^f", "", codes))).toEqual(["object"]);
    expect(reasons(replaceAll(editor, "see*here", "x", { wildcards: true }))).toEqual(["object"]);
    expect(replaceAll(editor, "^f", "[^&]", codes).replaced).toBe(1);
    expect(text(editor)).toBe("see[<noteReference>] here¶<noteReference>");
    // Kept in its place, not moved past what is before it.
    const wild = { wildcards: true };
    expect(replaceAll(editor, "(see)(*)(here)", "S\\2H", wild).replaced).toBe(1);
    expect(text(editor)).toBe("S[<noteReference>] H¶<noteReference>");
    expect(reasons(replaceAll(editor, "(S)(*)(H)", "\\3\\2", wild))).toEqual(["object"]);
    expect(Object.keys(editor.getDocument().stories ?? {})).toEqual(["n", "e"]);
  });

  it("keeps the found text's own formatting, and gives new letters the first one's", () => {
    const editor = open([p("x", t("a", "bold"), t("b", "italic"), "y")]);
    replaceAll(editor, "ab", "[^&]", codes);
    expect(body(editor)[0]?.content).toEqual([
      t("x"),
      t("[a", "bold"),
      t("b", "italic"),
      t("]", "bold"),
      t("y"),
    ]);
    replaceAll(editor, "(a)(b)", "\\2-\\1", { wildcards: true });
    expect(body(editor)[0]?.content).toEqual([
      t("x"),
      t("[", "bold"),
      t("b", "italic"),
      t("-a]", "bold"),
      t("y"),
    ]);
  });

  it("keeps bookmarks and comments' ends in and beside a match", () => {
    const editor = open([
      p("a", node("bookmarkStart", { id: 1, name: "m" }), "b"),
      p("c", node("bookmarkEnd", { id: 1 }), "d"),
    ]);
    replaceAll(editor, "b^pc", "X", codes);
    expect(text(editor)).toBe("a<bookmarkStart>X<bookmarkEnd>d");
  });

  it("puts breaks only where a document has them", () => {
    const editor = open([p("x"), table([p("x")]), p()]);
    const report = replaceAll(editor, "x", "^m", codes);
    expect(report.replaced).toBe(1);
    expect(reasons(report)).toEqual(["refused"]);
    expect(text(editor)).toBe("<pageBreak>¶[x]¶");
  });
});

describe("tracked", () => {
  const cases: [string, NodeJSON[], string, string, string][] = [
    [
      "empties out",
      [pa({ justification: "center" }, "a"), p(), p("b"), p(), p(), p("c")],
      "^p^p",
      "^p",
      "a¶b¶¶c",
    ],
    ["a join", [pa({ justification: "center" }, "ab"), p("cd")], "b^pc", "X", "aXd"],
    ["a split", [pa({ justification: "center" }, "a b"), p("c")], " ", "^p", "a¶b¶c"],
    ["text and a split", [p("ab"), p("cd")], "b^pc", "X^pY^pZ", "aX¶Y¶Zd"],
    ["groups", [p("ab cd")], "(ab) (cd)", "\\2 \\1", "cd ab"],
  ];
  it.each(cases)(
    "%s: accepted it is the untracked result, rejected what was there",
    (_, content, query, to, result) => {
      const options = query.startsWith("(") ? { wildcards: true } : codes;
      const plain = open(content);
      replaceAll(plain, query, to, options);
      expect(text(plain)).toBe(result);
      const editor = open(content, {}, true);
      const before = editor.getDocument().content;
      const report = replaceAll(editor, query, to, options);
      expect(report.refused).toEqual([]);
      expect(undoDepth(editor.state)).toBe(1);
      const changed = editor.getDocument();
      acceptAllChanges()(editor.state, editor.dispatch);
      expect(editor.getDocument().content).toEqual(plain.getDocument().content);
      const other = createEditor({ document: changed, trackChanges: false });
      rejectAllChanges()(other.state, other.dispatch);
      expect(other.getDocument().content).toEqual(before);
      editor.commands.undo();
      editor.commands.undo();
      expect(editor.getDocument().content).toEqual(before);
    },
  );

  it("records formatting given, of text and of paragraphs", () => {
    const editor = open([p("a red cat")], {}, true);
    const give = { run: [{ type: "bold" }], paragraph: { justification: "center" } };
    expect(replaceAll(editor, "red", "", { give }).replaced).toBe(1);
    const [block] = body(editor);
    expect(block?.attrs?.justification).toBe("center");
    expect(block?.attrs?.formatChange).toBeTruthy();
    expect(block?.content?.[1]?.marks?.map((m) => m.type).sort()).toEqual(["bold", "formatChange"]);
    rejectAllChanges()(editor.state, editor.dispatch);
    expect(body(editor)).toEqual([p("a red cat")]);
  });
});

describe("formatting (54.3)", () => {
  const styles = [
    style("Normal", { isDefault: true }),
    style("Heading1", { basedOn: "Normal", run: [{ type: "bold" }, color("2F5496")] }),
    style("Strong", { type: "character", run: [{ type: "bold" }] }),
    style("Banded", {
      type: "table",
      table: { rowBandSize: 1 },
      conditions: [{ type: "firstRow", run: [red] }],
    }),
  ];
  const run = (...marks: NodeJSON[]) => ({ format: { run: marks } });
  const found = (editor: Editor, query: string, options: object) =>
    findAll(editor, query, options).map((m) => m.text);

  it("finds what looks so, by its style, its defaults or its own", () => {
    const editor = open(
      [
        p("red ", t("red one", red), " red"),
        pa({ style: "Heading1" }, "head ", t("plain", { type: "bold", attrs: { value: false } })),
        p(t("strong", { type: "characterStyle", attrs: { id: "Strong" } })),
      ],
      { styles },
    );
    expect(found(editor, "", run(red))).toEqual(["red one"]);
    expect(found(editor, "red", run(red))).toEqual(["red"]);
    expect(found(editor, "<*>", { ...run(red), wildcards: true })).toEqual(["red", "one"]);
    expect(found(editor, "", run({ type: "bold" }))).toEqual(["head ", "strong"]);
    expect(found(editor, "", run(color("2F5496")))).toEqual(["head plain"]);
    const plain = run({ type: "bold", attrs: { value: false } });
    expect(found(editor, "", plain)).toEqual(["red red one red", "plain"]);
    // Every character, not the first alone.
    expect(found(editor, "red o", run(red))).toEqual(["red o"]);
    expect(found(editor, "one red", run(red))).toEqual([]);
  });

  it("finds by the style named, and by a paragraph's formatting", () => {
    const editor = open(
      [
        pa({ style: "Heading1" }, "one"),
        pa({ justification: "center" }, "two"),
        p("three ", t("four", { type: "characterStyle", attrs: { id: "Strong" } })),
        pa({ style: "Heading1" }),
      ],
      { styles },
    );
    expect(found(editor, "", { format: { style: "Heading1" } })).toEqual(["one", ""]);
    expect(found(editor, "", { format: { style: "Normal" } })).toEqual(["two", "three four"]);
    expect(found(editor, "", { format: { style: "Strong" } })).toEqual(["four"]);
    expect(found(editor, "", { format: { style: "None" } })).toEqual([]);
    expect(found(editor, "", { format: { paragraph: { justification: "center" } } })).toEqual([
      "two",
    ]);
    expect(found(editor, "o", { format: { paragraph: { justification: "left" } } })).toEqual([
      "o",
      "o",
    ]);
    // To the whole paragraph, an empty one too.
    replaceAll(editor, "", "", { format: { style: "Heading1" }, give: { style: "Normal" } });
    expect(attrsOf(editor, "style")).toEqual([null, null, null, null]);
  });

  it("finds what a table's style colors", () => {
    const editor = open(
      [
        node(
          "table",
          { grid: [2000], style: "Banded", look: { firstRow: true } },
          ...["top", "low"].map((word) =>
            node(
              "tableRow",
              undefined,
              node("tableCell", { width: { type: "dxa", value: 2000 } }, p(word)),
            ),
          ),
        ),
        p(),
      ],
      { styles },
    );
    expect(found(editor, "", run(red))).toEqual(["top"]);
  });

  it("finds any highlight, one, and none", () => {
    const yellow = { type: "highlight", attrs: { value: "yellow" } };
    const none = { type: "highlight", attrs: { value: "none" } };
    const editor = open([
      p("a", t("b", yellow), t("c", { type: "highlight", attrs: { value: "red" } })),
    ]);
    expect(found(editor, "", run({ type: "highlight" }))).toEqual(["bc"]);
    expect(found(editor, "", run(yellow))).toEqual(["b"]);
    expect(found(editor, "", run(none))).toEqual(["a"]);
    replaceAll(editor, "", "", { ...run({ type: "highlight" }), give: { run: [none] } });
    expect(found(editor, "", run({ type: "highlight" }))).toEqual([]);
  });

  it("makes every red word bold and black in one step, in every story", () => {
    const editor = open(
      [p("a ", t("red", red), " and ", t("blue", color("0000FF"))), p(t("Red", red, "italic"))],
      {
        stories: { h: { kind: "header", content: node("doc", undefined, p(t("top", red))) } },
        section: { headers: { default: "h" } },
      },
    );
    const give = { run: [{ type: "bold" }, color("000000")] };
    expect(replaceAll(editor, "", "", { ...run(red), give })).toEqual({ replaced: 3, refused: [] });
    expect(undoDepth(editor.state)).toBe(1);
    expect(found(editor, "", run(red))).toEqual([]);
    expect(found(editor, "", run({ type: "bold" }, color("000000")))).toEqual([
      "red",
      "Red",
      "top",
    ]);
    expect(text(editor)).toBe("a red and blue¶Red");
    editor.commands.undo();
    expect(found(editor, "", run(red))).toEqual(["red", "Red", "top"]);
  });

  it("gives formatting to the new text, over what it has", () => {
    const editor = open([
      p(t("cat", "italic", { type: "font", attrs: { ascii: "Arial", cs: "Mangal" } })),
    ]);
    const give = { run: [{ type: "font", attrs: { ascii: "Georgia" } }], style: "Heading2" };
    replaceAll(editor, "cat", "dog", { give });
    const [block] = body(editor);
    const font = block?.content?.[0]?.marks?.find((m) => m.type === "font")?.attrs;
    expect(font).toMatchObject({ ascii: "Georgia", cs: "Mangal" });
    // One of Word's that the document did not have came with it, and goes with an undo.
    expect(block?.attrs?.style).toBe("Heading2");
    expect(editor.getDocument().styles.some((s) => s.id === "Heading2")).toBe(true);
    editor.commands.undo();
    expect(body(editor)[0]?.attrs?.style ?? null).toBeNull();
  });

  it("does not change what is locked, by formatting either", () => {
    const editor = open(
      [p("red ", node("controlStart", { id: "l" }), "red", node("controlEnd", { id: "l" }))],
      { controls: { l: { kind: "text", lock: "contentLocked" } } },
    );
    const report = replaceAll(editor, "red", "", { give: { run: [{ type: "bold" }] } });
    expect(report.replaced).toBe(1);
    expect(reasons(report)).toEqual(["locked"]);
  });

  it("reads the formatting at the selection as something to look for", () => {
    const editor = open(
      [
        p("a ", t("red", red)),
        p(t("other", red)),
        pa({ style: "Heading1" }, t("head", red)),
        p(t("big", red, "italic")),
      ],
      { styles },
    );
    editor.select(4, 5);
    const format = similarFormat(editor.state);
    expect(format?.style).toBe("Normal");
    expect(found(editor, "", { format })).toEqual(["red", "other"]);
  });
});

describe("formatting named in the dialogs", () => {
  const draftOf = (format: FindFormat) => formatDraft(open([p("a")]).state, format);

  it("starts from blank boxes, and is what a command sets", () => {
    const draft = draftOf({});
    expect(draftFormat(draft)).toEqual({});
    draft.commands.setAlign("center");
    draft.commands.setTextColor("#ff0000");
    draft.run(setFontSize(12));
    expect(draftFormat(draft)).toEqual({
      paragraph: { justification: "center" },
      run: [
        { type: "fontSize", attrs: { value: 24 } },
        { type: "color", attrs: { value: "FF0000" } },
      ],
    });
  });

  it("comes back as it was named", () => {
    const formats: FindFormat[] = [
      { run: [{ type: "bold", attrs: { value: true } }] },
      { run: [{ type: "bold", attrs: { value: false } }] },
      { run: [{ type: "color", attrs: { value: "000000" } }] },
      { run: [{ type: "underline", attrs: { style: "none" } }] },
      { run: [{ type: "hidden", attrs: { value: true } }] },
      { paragraph: { indent: { hanging: 360 } } },
      { paragraph: { indent: { firstLine: 360 }, spacing: { after: 0 } } },
      { paragraph: { justification: "left", outlineLevel: 9, keepNext: false } },
    ];
    for (const format of formats) expect(draftFormat(draftOf(format))).toEqual(format);
  });

  it("tells an indent in from one out", () => {
    const editor = open([
      pa({ indent: { firstLine: 360 } }, "in"),
      pa({ indent: { hanging: 360 } }, "out"),
      p("none"),
    ]);
    const words = (indent: Attrs) =>
      findAll(editor, "", { format: { paragraph: { indent } } }).map((m) => m.text);
    expect(words({ firstLine: 360 })).toEqual(["in"]);
    expect(words({ hanging: 360 })).toEqual(["out"]);
    expect(words({ firstLine: 0 })).toEqual(["none"]);
  });
});

describe("where to look (54.4)", () => {
  const editor = () =>
    open([p("cat one cat"), p("cat")], {
      stories: {
        h: { kind: "header", content: node("doc", undefined, p("cat h")) },
        n: { kind: "footnote", content: node("doc", undefined, p("cat n")) },
      },
      section: { headers: { default: "h" } },
    });

  it("looks in the places asked for", () => {
    const e = editor();
    const stories = (...places: ("body" | "headers" | "notes" | "textBoxes")[]) =>
      findAll(e, "cat", { in: places }).map((m) => m.story);
    expect(stories("body")).toEqual([null, null, null]);
    expect(stories("headers", "notes")).toEqual(["h", "n"]);
    expect(stories("textBoxes")).toEqual([]);
  });

  it("looks in a range, whole matches only", () => {
    const e = editor();
    const inRange = (from: number, to: number, query = "cat", options = {}) =>
      findAll(e, query, { ...options, within: { story: null, ranges: [[from, to]] } }).map(
        (m) => m.from,
      );
    expect(inRange(1, 12)).toEqual([1, 9]);
    expect(inRange(2, 12)).toEqual([9]);
    expect(inRange(1, 11)).toEqual([1]);
    expect(inRange(2, 5, "<at", { wildcards: true })).toEqual([]);
    expect(inRange(1, 12, "^p", codes)).toEqual([]);
    expect(inRange(1, 14, "^p", codes)).toEqual([12]);
    const report = replaceAll(e, "cat", "dog", { within: { story: null, ranges: [[5, 17]] } });
    expect(report.replaced).toBe(2);
    expect(text(e)).toBe("cat one dog¶dog");
  });
});

describe("one match", () => {
  it("is looked for again where it was, by what found it", () => {
    const editor = open([p("ab"), p(), p("cd")]);
    const [match] = findAll(editor, "^p^p", codes) as [FindMatch];
    expect(replace(editor, match, "^p", { ...codes, query: "^p^p" }).replaced).toBe(1);
    expect(text(editor)).toBe("ab¶cd");
    // Not there any more.
    expect(replace(editor, match, "^p", { ...codes, query: "^p^p" }).refused[0]?.reason).toBe(
      "stale",
    );
    const [word] = findAll(editor, "(a)(b)", { wildcards: true }) as [FindMatch];
    replace(editor, word, "\\2\\1", { wildcards: true, query: "(a)(b)" });
    expect(text(editor)).toBe("ba¶cd");
  });

  it("goes on from the last paragraph's end, which has no length", () => {
    const editor = open([p("a"), p("b")]);
    const matches = findAll(editor, "^p", codes);
    expect(matches.map((m) => [m.from, m.to])).toEqual([
      [2, 4],
      [5, 5],
    ]);
    editor.select(5);
    expect(nextMatch(editor, matches)).toBe(matches[0]);
    expect(nextMatch(editor, matches, true)).toBe(matches[0]);
  });
});

describe("any document", () => {
  const word = fc.constantFrom("a", "b", "ab", " ", "a b");
  const mark = fc.constantFrom<(string | NodeJSON)[]>([], ["bold"], [red]);
  const line = fc
    .array(fc.tuple(word, mark), { maxLength: 3 })
    .chain((parts) =>
      fc
        .constantFrom({}, { justification: "center" }, { style: "Heading1" })
        .map((attrs) => pa(attrs, ...parts.map(([w, marks]) => t(w, ...marks)))),
    );
  const blocks = fc
    .array(
      fc.oneof(
        { weight: 4, arbitrary: line },
        { weight: 1, arbitrary: line.map((l) => table([l, l], [l])) },
      ),
      {
        minLength: 1,
        maxLength: 6,
      },
    )
    // Two tables have a paragraph between them.
    .map((list) => [...list.flatMap((b) => (b.type === "table" ? [b, p("a")] : [b])), p()]);
  const query = fc.constantFrom("^p^p", "^p", "a^p", "^pb", "a*b", "(a)(*)(b)", "?^p", "a@^p");
  const to = fc.constantFrom("", "^p", "x", "x^py", "^&", "[^&]", "^&^p", "^p^&", "^p^p^p");

  it("stays valid, tracked or not, and undo gives it back", () => {
    fc.assert(
      fc.property(blocks, query, to, fc.boolean(), (content, find, put, track) => {
        const editor = open(content, {}, track);
        const before = editor.getDocument();
        const options = /[*?@(]/.test(find) ? { wildcards: true } : codes;
        const { matches } = search(editor, find, options);
        const report = replaceAll(editor, find, put, options);
        expect(report.replaced + report.refused.length).toBe(matches.length);
        expect(reasons(report).every((r) => r === "mark")).toBe(true);
        const after = editor.getDocument();
        createEditor({ document: after }).state.doc.check();
        if (track) {
          const plain = open(content);
          replaceAll(plain, find, put, options);
          acceptAllChanges()(editor.state, editor.dispatch);
          expect(text(editor)).toBe(text(plain));
          const back = createEditor({ document: after });
          rejectAllChanges()(back.state, back.dispatch);
          expect(text(back)).toBe(written(before.content.content));
          editor.commands.undo();
        }
        while (editor.commands.undo());
        expect(editor.getDocument().content).toEqual(before.content);
      }),
      { numRuns: 300 },
    );
  }, 30_000);
});
