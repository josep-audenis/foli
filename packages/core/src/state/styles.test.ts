import { describe, expect, it, vi } from "vitest";
import type { NodeJSON } from "../model/index.js";
import { createDocument, parseDocument, type StyleJSON } from "../v3/index.js";
import {
  applyStyle,
  CellSelection,
  changeStyle,
  characterStyleAt,
  clearFormattingOf,
  commentOnly,
  createEditor,
  createStyle,
  deleteStyle,
  documentStyles,
  type Editor,
  formattingAt,
  insertCaption,
  type NewStyle,
  setCharacterStyle,
  setParagraphStyle,
  styleDefinition,
  styleFromSelection,
  styleProblem,
  updateStyleToSelection,
  usedStyles,
} from "./index.js";
import { styleLook } from "./styles.js";
import { wordContext } from "./word.js";

type Json = Record<string, unknown>;
const mark = (type: string, attrs?: Json) => ({ type, ...(attrs ? { attrs } : {}) });
const bold = mark("bold");
const red = mark("color", { value: "FF0000" });
const p = (text: string, attrs: Json = {}, marks: Json[] = []): NodeJSON =>
  ({
    type: "paragraph",
    attrs,
    content: text ? [{ type: "text", text, ...(marks.length ? { marks } : {}) }] : [],
  }) as unknown as NodeJSON;

/** An editor on `content`, its document with `styles` beside the default ones. */
const editorOf = (content: NodeJSON[], styles: StyleJSON[] = [], options = {}): Editor => {
  const document = createDocument({ type: "doc", content });
  return createEditor({
    document: { ...document, styles: [...document.styles, ...styles] },
    ...options,
  });
};
const style = (id: string, rest: Partial<StyleJSON> = {}): StyleJSON => ({
  id,
  type: "paragraph",
  name: id,
  ...rest,
});
const styleIn = (editor: Editor, id: string) =>
  editor.getDocument().styles.find((s) => s.id === id);
const named = (editor: Editor, name: string) =>
  editor.getDocument().styles.find((s) => s.name === name) as StyleJSON;
/** What the text of paragraph `i` shows. */
const shows = (editor: Editor, i: number) => {
  const { resolver } = wordContext(editor.state) as NonNullable<ReturnType<typeof wordContext>>;
  const node = editor.state.doc.child(i);
  const { paragraph, run } = resolver.paragraph(node.attrs);
  const marks = node.firstChild?.marks.map((m) => m.toJSON()) ?? [];
  return { paragraph, run: resolver.run(run, marks as never) };
};
/** The document opens again as it is. */
const opens = (editor: Editor) => {
  const saved = JSON.parse(JSON.stringify(editor.getDocument()));
  expect(parseDocument(saved)).toEqual(editor.getDocument());
};
const normal = "Normal";

describe("changing a style (50.2)", () => {
  it("changes every heading at once, and undo takes it back in one step", () => {
    const editor = editorOf([p("One"), p("Two"), p("Three")]);
    editor.commands.selectAll();
    editor.run(setParagraphStyle("Heading1"));
    const before = editor.getDocument();
    const { run, paragraph } = styleDefinition(editor.state, "Heading1") as never as {
      run: Json[];
      paragraph: Json;
    };
    expect(paragraph.outlineLevel).toBe(0);
    expect(
      editor.run(
        changeStyle("Heading1", { run: [...run.filter((m) => m.type !== "color"), red] as never }),
      ),
    ).toBe(true);
    for (const i of [0, 1, 2]) {
      expect(shows(editor, i).run.color).toBe("FF0000");
      expect(shows(editor, i).paragraph.outlineLevel).toBe(0);
    }
    opens(editor);
    editor.commands.undo();
    expect(editor.getDocument()).toEqual(before);
    editor.commands.redo();
    expect(shows(editor, 1).run.color).toBe("FF0000");
  });

  it("adds one of Word's own that the document lacks", () => {
    const editor = editorOf([p("One")]);
    expect(documentStyles(editor.state).find((s) => s.name === "Title")).toMatchObject({
      inDocument: false,
      builtIn: true,
      quick: true,
      priority: 10,
    });
    expect(editor.run(changeStyle("Title", { run: [red] as never }))).toBe(true);
    expect(styleIn(editor, "Title")).toMatchObject({ name: "Title", basedOn: normal, run: [red] });
    editor.commands.undo();
    expect(styleIn(editor, "Title")).toBeUndefined();
  });

  it("writes only what changed since the definition a dialog opened with", () => {
    const editor = editorOf([p("One")], [style("S", { run: [bold] as never })]);
    const from = styleDefinition(editor.state, "S") as never as { run: Json[] };
    editor.run(changeStyle("S", { run: [bold, red] as never }));
    const change = { run: [...from.run, mark("italic")], name: "New name" };
    expect(editor.run(changeStyle("S", change as never, { from: from as never }))).toBe(true);
    expect(styleIn(editor, "S")?.name).toBe("New name");
    expect(
      styleIn(editor, "S")
        ?.run?.map((m) => m.type)
        .sort(),
    ).toEqual(["bold", "color", "italic"]);
  });

  it("keeps the id when it is renamed, and what a style of a file says besides", () => {
    const ext = `<w:style w:type="paragraph" w:customStyle="1" w:styleId="S"><w:name w:val="S"/><w:autoRedefine/></w:style>`;
    const editor = editorOf([p("One", { style: "S" })], [style("S", { ext })]);
    editor.run(changeStyle("S", { name: "  Other  " }));
    expect(styleIn(editor, "S")).toEqual({ id: "S", type: "paragraph", name: "Other", ext });
  });

  it("is of schema 19 only when the gallery's list is changed, and no more once it is back", () => {
    const ext = `<w:style><w:name w:val="S"/><w:uiPriority w:val="5"/><w:qFormat/></w:style>`;
    const editor = editorOf([p("One")], [style("S", { ext })]);
    const version = editor.getDocument().schemaVersion;
    expect(version).toBeLessThan(18);
    expect(documentStyles(editor.state).find((s) => s.id === "S")).toMatchObject({
      quick: true,
      priority: 5,
    });
    editor.run(changeStyle("S", { run: [red] as never }));
    expect(editor.getDocument().schemaVersion).toBe(version);
    editor.run(changeStyle("S", { quick: false }));
    expect(styleIn(editor, "S")?.quick).toBe(false);
    expect(editor.getDocument().schemaVersion).toBe(19);
    opens(editor);
    expect(() => parseDocument({ ...editor.getDocument(), schemaVersion: 18 })).toThrow(
      /schema 19/,
    );
    editor.run(changeStyle("S", { quick: true }));
    expect(styleIn(editor, "S")).not.toHaveProperty("quick");
    expect(editor.getDocument().schemaVersion).toBe(version);
  });

  it("says why it cannot be done, and does nothing then", () => {
    const editor = editorOf(
      [p("One")],
      [
        style("A", { basedOn: normal }),
        style("B", { basedOn: "A" }),
        style("C", { basedOn: "B" }),
        style("T", { type: "character" }),
      ],
    );
    const before = editor.state;
    const cases = [
      ["A", { name: " " }, "name-missing"],
      ["A", { name: "a{b" }, "name-invalid"],
      ["A", { name: "a,b" }, "name-invalid"],
      // What an XML file cannot hold.
      ["A", { name: "a\u0001b" }, "name-invalid"],
      ["A", { name: "a\ud83d" }, "name-invalid"],
      ["A", { name: "a\uffff" }, "name-invalid"],
      ["A", { name: "x".repeat(254) }, "name-invalid"],
      ["A", { name: "b" }, "name-taken"],
      ["A", { name: "Heading 2" }, "built-in"],
      [normal, { name: "Body" }, "built-in"],
      ["A", { basedOn: "A" }, "loop"],
      ["A", { basedOn: "C" }, "loop"],
      ["A", { basedOn: "T" }, "wrong-base"],
      ["A", { basedOn: "Missing" }, "wrong-base"],
      [normal, { basedOn: "A" }, "wrong-base"],
      ["A", { next: "T" }, "unknown"],
      ["Missing", { name: "x" }, "unknown"],
    ] as const;
    for (const [id, change, problem] of cases) {
      expect(styleProblem(editor.state, id, change), JSON.stringify(change)).toBe(problem);
      expect(editor.run(changeStyle(id, change))).toBe(false);
    }
    expect(styleProblem(editor.state, null, { name: "A" })).toBe("name-taken");
    expect(styleProblem(editor.state, null, { name: "x".repeat(253) })).toBeNull();
    expect(styleProblem(editor.state, "A", { name: "A" })).toBeNull();
    expect(editor.state).toBe(before);
  });

  it("a linked character style goes on looking as its paragraph style, and so do those based on it", () => {
    const pair = (id: string, basedOn: string): StyleJSON[] => [
      style(id, { basedOn, link: `${id}Char`, run: [bold] as never }),
      style(`${id}Char`, { type: "character", name: `${id} Char`, link: id, run: [bold] as never }),
    ];
    const editor = editorOf([p("One")], [...pair("A", normal), ...pair("B", "A")]);
    expect(documentStyles(editor.state).filter((s) => /^[AB]$/.test(s.id))).toMatchObject([
      { id: "A", linked: "AChar" },
      { id: "B", linked: "BChar" },
    ]);
    // By either name it is one style.
    editor.run(changeStyle("AChar", { run: [red] as never }));
    expect(styleIn(editor, "A")?.run).toEqual([red]);
    expect(styleIn(editor, "AChar")?.run).toEqual([red]);
    expect(styleIn(editor, "BChar")?.run).toEqual([red, bold]);
    editor.run(changeStyle("A", { name: "New" }));
    expect(styleIn(editor, "AChar")?.name).toBe("New Char");
    editor.commands.undo();
    editor.commands.undo();
    expect(styleIn(editor, "BChar")?.run).toEqual([bold]);
  });

  it("works in a document of thousands of styles, one based on the other", () => {
    const styles = Array.from({ length: 5000 }, (_, i) =>
      style(`S${i}`, { basedOn: i ? `S${i - 1}` : normal }),
    );
    const editor = editorOf([p("One", { style: "S4999" })], styles);
    expect(styleProblem(editor.state, "S0", { basedOn: "S4999" })).toBe("loop");
    expect(editor.run(changeStyle("S0", { run: [red] as never }))).toBe(true);
    expect(shows(editor, 0).run.color).toBe("FF0000");
    expect(documentStyles(editor.state).length).toBeGreaterThan(5000);
  });

  it("is refused where only comments are allowed", () => {
    const editor = editorOf([p("One")], [style("A")], { plugins: [commentOnly()] });
    const before = editor.getDocument();
    editor.run(changeStyle("A", { run: [red] as never }));
    editor.run(deleteStyle("A"));
    editor.run(createStyle({ name: "B", type: "paragraph" }));
    expect(editor.getDocument()).toEqual(before);
  });
});

describe("making a style (50.2, 50.3)", () => {
  it("is based on the default one, follows itself and is in the gallery unless said otherwise", () => {
    const editor = editorOf([p("One")]);
    expect(editor.run(createStyle({ name: "Pull quote", type: "paragraph" }))).toBe(true);
    expect(named(editor, "Pull quote")).toEqual({
      id: "Pullquote",
      type: "paragraph",
      name: "Pull quote",
      basedOn: normal,
    });
    expect(documentStyles(editor.state).find((s) => s.name === "Pull quote")).toMatchObject({
      basedOn: normal,
      next: null,
      builtIn: false,
      quick: true,
      inDocument: true,
    });
    editor.run(createStyle({ name: "Not shown", type: "character", quick: false }));
    // Only said when it is not to be there: releases before schema 19 know no `quick`.
    expect(named(editor, "Not shown").quick).toBe(false);
    opens(editor);
    const plain = editorOf([p("One")]);
    const was = plain.getDocument().schemaVersion;
    plain.run(createStyle({ name: "Lead", type: "linked", run: [red] as never }, { apply: true }));
    expect(plain.getDocument().schemaVersion).toBe(was);
    expect(JSON.stringify(plain.getDocument())).not.toContain('"quick"');
  });

  it("from the selection: its style as the base, what all of it has as the formatting, and the text in it", () => {
    const editor = editorOf(
      [
        p("One", { style: "A", justification: "center", spacing: { before: 240 } }, [bold, red]),
        p("Two", { style: "A", justification: "center" }, [bold]),
      ],
      [style("A")],
    );
    editor.commands.selectAll();
    const made = styleFromSelection(editor.state, "linked");
    expect(made).toEqual({ basedOn: "A", paragraph: { justification: "center" }, run: [bold] });
    const looks = [shows(editor, 0), shows(editor, 1)];
    const create = createStyle({ ...made, name: "Mine", type: "linked" } as NewStyle, {
      apply: true,
    });
    expect(editor.run(create)).toBe(true);
    const mine = named(editor, "Mine");
    expect(named(editor, "Mine Char")).toMatchObject({ link: mine.id, run: [bold] });
    const [one, two] = editor.getDocument().content.content as NodeJSON[];
    expect(one?.attrs).toMatchObject({ style: mine.id, spacing: { before: 240 } });
    expect(one?.attrs?.justification ?? null).toBeNull();
    expect(one?.content?.[0]?.marks?.map((m) => m.type)).toEqual(["color"]);
    expect(two?.content?.[0]?.marks ?? []).toEqual([]);
    // It looks as it did.
    const now = [shows(editor, 0), shows(editor, 1)];
    expect(now.map((l) => l.run)).toEqual(looks.map((l) => l.run));
    expect(now[0]?.paragraph).toEqual({ ...looks[0]?.paragraph, style: mine.id });
    editor.commands.undo();
    expect(named(editor, "Mine")).toBeUndefined();
    expect(shows(editor, 0)).toEqual(looks[0]);
  });

  it("a character style from the selection leaves the paragraph alone", () => {
    const editor = editorOf([p("One two", { justification: "center" }, [bold])]);
    editor.select(1, 4);
    const made = styleFromSelection(editor.state, "character");
    expect(made).toEqual({ basedOn: null, paragraph: {}, run: [bold] });
    editor.run(
      createStyle({ ...made, name: "Term", type: "character" } as NewStyle, { apply: true }),
    );
    const [paragraph] = editor.getDocument().content.content as [NodeJSON];
    const [first, second] = paragraph.content as NodeJSON[];
    expect(first?.marks).toEqual([mark("characterStyle", { id: "Term" })]);
    expect(second?.marks?.[0]?.type).toBe("bold");
    expect(characterStyleAt(editor.state)).toBe("Term");
  });

  it("never takes the id a deleted style's text still names", () => {
    const editor = editorOf(
      [p("One", { style: "Mine" })],
      [style("Mine", { run: [red] as never })],
    );
    editor.run(deleteStyle("Mine"));
    editor.run(createStyle({ name: "Mine", type: "paragraph", run: [bold] as never }));
    expect(named(editor, "Mine").id).not.toBe("Mine");
    expect(shows(editor, 0).run).toMatchObject({ bold: false, color: null });
    editor.commands.undo();
    editor.commands.undo();
    expect(shows(editor, 0).run.color).toBe("FF0000");
  });

  it("nor does one of Word's own, added later", () => {
    // Made here, its id is none of Word's; in a file it may be.
    const made = editorOf([p("One"), p("Two")]);
    made.run(createStyle({ name: "Quote!", type: "paragraph", run: [red] as never }));
    expect(named(made, "Quote!").id).toBe("Quote1");
    const own = style("Quote", { name: "Mine", run: [red] as never });
    const text = style("Strong", { name: "Loud", type: "character", run: [red] as never });
    const marked = mark("characterStyle", { id: "Strong" });
    const file = editorOf([p("One", { style: "Quote" }, [marked]), p("Two")], [own, text]);
    file.run(deleteStyle("Quote"));
    file.run(deleteStyle("Strong"));
    const plain = shows(file, 0);
    file.select(6, 9);
    expect(file.run(applyStyle("Quote"))).toBe(true);
    expect(file.run(applyStyle("Strong"))).toBe(true);
    expect(shows(file, 0)).toEqual(plain);
    expect(shows(file, 1)).toMatchObject({
      paragraph: { justification: "center" },
      run: { bold: true },
    });
    // The list has it once, under its id, and undo gives the deleted one its text back.
    const quotes = documentStyles(file.state).filter((s) => s.name === "Quote");
    expect(quotes).toMatchObject([{ id: file.state.doc.child(1).attrs.style, inDocument: true }]);
    for (let i = 0; i < 4; i++) file.commands.undo();
    expect(shows(file, 0).run.color).toBe("FF0000");
  });

  it("updates from several as they are shown: what is said and what is not, with one look, is one", () => {
    // Heading 1 is centered, spaced and kept with the next; the paragraphs say so differently.
    const editor = editorOf(
      [
        p("One", { justification: "left", keepNext: false, indent: { left: 0 } }, [
          mark("fontSize", { value: 22, complexScript: 22 }),
          mark("bold", { value: false }),
        ]),
        p("Two", { spacing: { line: 360, lineRule: "auto" } }),
        p("Three", { indent: { hanging: 0 } }, [mark("underline", { style: "none" })]),
        p("Other", { style: "S" }),
      ],
      [
        style("S", {
          paragraph: {
            justification: "center",
            keepNext: true,
            indent: { left: 720, firstLine: 300 },
            spacing: { line: 480, lineRule: "exact" },
          },
          run: [bold, mark("underline"), mark("fontSize", { value: 40, complexScript: 40 })],
        } as Partial<StyleJSON>),
      ],
    );
    const { envelope } = wordContext(editor.state) as NonNullable<ReturnType<typeof wordContext>>;
    const size = envelope.defaults.run?.find((m) => m.type === "fontSize")?.attrs?.value;
    expect(size).toBe(22);
    editor.select(1, 12);
    // Null: what Word shows when nothing says it.
    const looks = () =>
      [0, 1, 2].map((i) => {
        const { paragraph, run } = shows(editor, i);
        const { style: _style, justification, spacing, ...rest } = paragraph;
        const { line, lineRule, ...space } = spacing;
        return { ...rest, ...space, run, at: justification ?? "left", line: line ?? 240, lineRule };
      });
    const before = looks();
    expect(editor.run(updateStyleToSelection("S"))).toBe(true);
    expect(looks()).toEqual(before);
    // So the style says none of what it said, and its other paragraph looks as they do.
    expect(shows(editor, 3)).toEqual(shows(editor, 1));
    expect(editor.state.doc.child(0).attrs).toMatchObject({ justification: null, indent: null });
  });

  it("puts many paragraphs in the style in a few steps, and is asked for without the work", () => {
    const many = Array.from({ length: 300 }, (_, i) =>
      p(`Text ${i}`, { justification: "center", ...(i % 2 ? { keepNext: true } : {}) }, [red]),
    );
    const editor = editorOf(many, [style("S")]);
    editor.select(1, editor.state.doc.content.size - 1);
    let steps = 0;
    editor.subscribe((_state, transactions) => {
      for (const tr of transactions) steps += tr.steps.length;
    });
    expect(editor.can(updateStyleToSelection("S"))).toBe(true);
    expect(editor.run(updateStyleToSelection("S"))).toBe(true);
    // The style, the paragraphs, and each one's text: what others put between them is not touched.
    expect(steps).toBe(302);
    expect(styleIn(editor, "S")).toMatchObject({
      paragraph: { justification: "center" },
      run: [red],
    });
    const { attrs } = editor.state.doc.child(299);
    expect([attrs.style, attrs.justification, attrs.keepNext]).toEqual(["S", null, true]);
    expect(editor.state.doc.child(299).child(0).marks).toEqual([]);
    // Undone exactly: the text that lacked it still does.
    const { doc } = editor.state;
    editor.commands.undo();
    expect(editor.getDocument().content.content).toEqual(
      JSON.parse(JSON.stringify(editorOf(many).getDocument().content.content)),
    );
    editor.commands.redo();
    expect(editor.state.doc.eq(doc)).toBe(true);
    editor.select(1, editor.state.doc.content.size - 1);
    // All in it now, and nothing of their own that all have.
    expect(editor.can(updateStyleToSelection("S"))).toBe(false);
    expect(editor.run(updateStyleToSelection("S"))).toBe(false);
  });

  it("leaves text its own formatting, equal to the style's, where that would be too many steps", () => {
    const size = mark("fontSize", { value: 22, complexScript: 22 });
    const editor = editorOf(
      Array.from({ length: 2100 }, (_, i) => p(`Text ${i}`, {}, i % 2 ? [] : [size])),
      [style("S")],
    );
    editor.select(1, editor.state.doc.content.size - 1);
    expect(editor.run(updateStyleToSelection("S"))).toBe(true);
    expect(editor.state.doc.child(2098).attrs.style).toBe("S");
    expect([2098, 2099].map((i) => shows(editor, i).run.size)).toEqual([22, 22]);
    expect(editor.can(updateStyleToSelection("S"))).toBe(false);
  });

  it("makes and updates a character style at a caret in formatted text", () => {
    const editor = editorOf([p("Some words", {}, [bold])], [style("T", { type: "character" })]);
    const { doc } = editor.state;
    const typed = () => editor.state.storedMarks?.map((m) => m.toJSON());
    editor.select(3);
    const made = createStyle(
      { name: "Mine", type: "character", run: [bold] as never },
      { apply: true },
    );
    expect(editor.can(made)).toBe(true);
    expect(editor.run(made)).toBe(true);
    const mine = named(editor, "Mine").id;
    expect(typed()).toEqual([mark("characterStyle", { id: mine })]);
    // Another caret: the update is for the text typed there next.
    editor.select(5);
    expect(editor.can(updateStyleToSelection("T"))).toBe(true);
    expect(editor.run(updateStyleToSelection("T"))).toBe(true);
    expect(styleIn(editor, "T")?.run).toEqual([bold]);
    expect(typed()).toEqual([mark("characterStyle", { id: "T" })]);
    // No text is selected, so none changes.
    expect(editor.state.doc.eq(doc)).toBe(true);
  });

  it("takes formatting off the selected cells' text only", () => {
    const cell = (text: string) => ({ type: "tableCell", content: [p(text, {}, [red])] });
    const row = (...texts: string[]) => ({ type: "tableRow", content: texts.map(cell) });
    const table = { type: "table", content: [row("a1", "b1"), row("a2", "b2")] };
    const editor = editorOf([table as unknown as NodeJSON, p("")], [style("S")]);
    const cellAt = (text: string) => {
      let at = -1;
      editor.state.doc.descendants((node, pos) => {
        if (node.type.name === "tableCell" && node.textContent === text) at = pos;
      });
      return at;
    };
    const { doc, tr } = editor.state;
    editor.dispatch(tr.setSelection(CellSelection.create(doc, cellAt("a1"), cellAt("a2"))));
    expect(editor.run(updateStyleToSelection("S"))).toBe(true);
    const plain: string[] = [];
    editor.state.doc.descendants((node) => {
      if (node.isText && !node.marks.length) plain.push(node.text ?? "");
    });
    expect(plain).toEqual(["a1", "a2"]);
  });

  it("asked only whether it can, does not walk the text for the ids it names", () => {
    const editor = editorOf([p("One"), p("Two")]);
    editor.select(2);
    const commands = [
      insertCaption(),
      applyStyle("Quote"),
      applyStyle("Strong"),
      updateStyleToSelection("Quote"),
    ];
    const asked = (act: () => void) => {
      const walk = vi.spyOn(editor.state.doc, "forEach");
      act();
      const { length } = walk.mock.calls;
      walk.mockRestore();
      return length;
    };
    for (const command of commands) {
      expect(asked(() => expect(editor.can(command)).toBe(true))).toBe(0);
      expect(asked(() => editor.run(command))).toBeGreaterThan(0);
      editor.commands.undo();
    }
    // Nor does showing Word's own in a list.
    expect(asked(() => styleLook(editor.state, "Quote"))).toBe(0);
    expect(asked(() => styleDefinition(editor.state, "Quote"))).toBe(0);
  });

  it("a name of signs only gets an id all the same", () => {
    const editor = editorOf([p("One")]);
    editor.run(createStyle({ name: "***", type: "paragraph" }));
    editor.run(createStyle({ name: "見出し", type: "paragraph" }));
    expect(named(editor, "***").id).toBe("Style");
    expect(named(editor, "見出し").id).toBe("見出し");
    opens(editor);
  });
});

describe("deleting a style (50.2)", () => {
  it("its text is in the default style, those based on it keep their look, one undo brings it back", () => {
    const editor = editorOf(
      [
        p("One", { style: "A", justification: "right" }, [bold]),
        p("Two", { style: "B" }),
        p("Three", { style: "C" }),
      ],
      [
        style("A", {
          basedOn: normal,
          link: "AChar",
          paragraph: { indent: { left: 720, hanging: 360 }, spacing: { before: 120 } },
          run: [red] as never,
        }),
        style("AChar", { type: "character", link: "A" }),
        style("B", {
          basedOn: "A",
          paragraph: { indent: { firstLine: 240 }, spacing: { after: 60 } },
        }),
        style("C", { basedOn: "B", next: "A" }),
      ],
    );
    const before = editor.getDocument();
    const looks = [1, 2].map((i) => shows(editor, i));
    expect(editor.run(deleteStyle("A"))).toBe(true);
    expect(styleIn(editor, "A")).toBeUndefined();
    expect(styleIn(editor, "AChar")).toBeUndefined();
    expect([1, 2].map((i) => shows(editor, i))).toEqual(looks);
    expect(styleIn(editor, "B")).toMatchObject({
      basedOn: normal,
      paragraph: { indent: { left: 720, firstLine: 240 }, spacing: { before: 120, after: 60 } },
    });
    expect(styleIn(editor, "C")).toMatchObject({ basedOn: "B", next: normal });
    expect(shows(editor, 0).paragraph).toMatchObject({ style: normal, justification: "right" });
    expect(shows(editor, 0).run).toMatchObject({ bold: true, color: null });
    expect(usedStyles(editor.state)).toEqual(new Set([normal, "B", "C"]));
    opens(editor);
    editor.commands.undo();
    expect(editor.getDocument()).toEqual(before);
    editor.commands.redo();
    expect(styleIn(editor, "A")).toBeUndefined();
  });

  it("is refused for Word's own, the default one and one that is not there", () => {
    const editor = editorOf([p("One")], [style("Q", { name: "Quote" })]);
    for (const id of [normal, "Q", "Title", "Missing"])
      expect(editor.run(deleteStyle(id)), id).toBe(false);
  });

  it("a list level that numbered it numbers it no more", () => {
    const document = createDocument({ type: "doc", content: [p("One")] });
    const numbering = {
      abstracts: [{ id: 1, levels: [{ level: 0, style: "A" }, { level: 1 }] }],
      instances: [{ id: 1, abstract: 1 }],
    };
    const editor = createEditor({
      document: { ...document, numbering, styles: [...document.styles, style("A")] },
    });
    editor.run(deleteStyle("A"));
    expect(editor.getDocument().numbering.abstracts[0]?.levels).toEqual([
      { level: 0 },
      { level: 1 },
    ]);
    editor.commands.undo();
    expect(editor.getDocument().numbering).toEqual(numbering);
  });
});

describe("the selection and its styles (50.3, 50.6)", () => {
  it("updates its own style to match: every other paragraph in it follows", () => {
    const editor = editorOf(
      [p("One", { style: "A", justification: "center" }, [red]), p("Two", { style: "A" })],
      [style("A", { run: [bold] as never })],
    );
    editor.select(2);
    expect(editor.run(updateStyleToSelection())).toBe(true);
    expect(styleIn(editor, "A")).toMatchObject({
      paragraph: { justification: "center" },
      run: [bold, red],
    });
    expect(shows(editor, 1)).toMatchObject({
      paragraph: { justification: "center" },
      run: { bold: true, color: "FF0000" },
    });
    expect(formattingAt(editor.state)).toEqual({
      paragraph: { style: "A", direct: {}, several: [] },
      text: { style: null, direct: [], several: [] },
    });
    editor.commands.undo();
    expect(shows(editor, 1).run.color).toBeNull();
  });

  it("updates another style: it looks as the selection, also where its base says otherwise", () => {
    const editor = editorOf(
      [p("One", { justification: "center" }, [red]), p("Two", { style: "B" })],
      [
        style("A", {
          basedOn: normal,
          paragraph: { indent: { left: 720 }, keepNext: true, spacing: { before: 480 } },
          run: [bold, mark("highlight", { value: "yellow" })] as never,
        }),
        style("B", { basedOn: "A" }),
      ],
    );
    const look = shows(editor, 0);
    editor.select(1, 4);
    expect(editor.run(updateStyleToSelection("B"))).toBe(true);
    for (const i of [0, 1]) {
      expect(shows(editor, i).run).toEqual(look.run);
      expect(shows(editor, i).paragraph).toMatchObject({
        style: "B",
        justification: "center",
        keepNext: false,
        indent: look.paragraph.indent,
        spacing: { before: look.paragraph.spacing.before, after: look.paragraph.spacing.after },
      });
    }
    opens(editor);
  });

  it("from paragraphs of several styles takes what they all look like, and keeps its own where they differ", () => {
    const georgia = mark("font", { ascii: "Georgia", hAnsi: "Georgia" });
    const big = mark("fontSize", { value: 40 });
    const make = () =>
      editorOf(
        [
          p("One", { style: "H" }, [red]),
          p("Two", { style: "B" }, [red]),
          p("Three", { style: "T" }),
        ],
        [
          style("H", {
            run: [georgia, bold, big] as never,
            paragraph: { spacing: { before: 480, after: 160 }, keepNext: true },
          }),
          style("B", { run: [georgia] as never, paragraph: { spacing: { after: 160 } } }),
          style("T", {
            run: [mark("fontSize", { value: 24 }), mark("italic")] as never,
            paragraph: { spacing: { before: 100, after: 0 }, justification: "center" },
          }),
        ],
      );
    const editor = make();
    editor.select(1, 9);
    const looks = [shows(editor, 0), shows(editor, 1)];
    expect(editor.run(updateStyleToSelection("T"))).toBe(true);
    for (const i of [0, 1, 2]) {
      const { paragraph, run } = shows(editor, i);
      expect(run).toMatchObject({ color: "FF0000", size: 24, italic: false });
      expect(run.font.ascii).toBe("Georgia");
      expect(paragraph.spacing).toMatchObject({ before: 100, after: 160 });
      expect(paragraph.justification).toBe(looks[0]?.paragraph.justification);
    }
    // Bold in one of them only: neither put in the style nor taken off it.
    const strong = editorOf(
      [p("One", { style: "H" }), p("Two"), p("Three", { style: "T" })],
      [style("H", { run: [bold] as never }), style("T", { run: [bold, red] as never })],
    );
    strong.select(1, 9);
    strong.run(updateStyleToSelection("T"));
    expect(styleIn(strong, "T")?.run).toEqual([bold]);
    // The style itself among them: what one of them has otherwise is not taken off it.
    const own = make();
    own.select(1, 9);
    expect(own.run(updateStyleToSelection("B"))).toBe(true);
    expect(styleIn(own, "B")).toMatchObject({
      paragraph: { spacing: { after: 160 } },
      run: [georgia, red],
    });
    opens(own);
  });

  it("keeps its outline level and its numbering, whatever the selection's style and list say", () => {
    const heading = { outlineLevel: 0, keepNext: true };
    const editor = editorOf(
      [
        p("Body", {}, [red]),
        p("Title", { style: "H" }),
        p("Item", { numbering: { id: 1, level: 0 } }),
      ],
      [style("H", { basedOn: normal, paragraph: heading, run: [bold] as never })],
    );
    editor.select(1, 5);
    editor.run(updateStyleToSelection("H"));
    expect(shows(editor, 1).paragraph).toMatchObject({ outlineLevel: 0, keepNext: false });
    // Set on the paragraph itself, it is what the style is to say.
    const direct = editorOf([p("Body", { outlineLevel: 2 })], [style("H", { paragraph: heading })]);
    direct.run(updateStyleToSelection("H"));
    expect(shows(direct, 0).paragraph.outlineLevel).toBe(2);
    // Nor does Normal get a heading's level, or a list's numbers.
    const back = editorOf(
      [p("Title", { style: "H" }), p("Item", { numbering: { id: 1, level: 0 }, keepNext: true })],
      [style("H", { basedOn: normal, paragraph: heading })],
    );
    back.run(updateStyleToSelection(normal));
    expect(styleIn(back, normal)?.paragraph?.outlineLevel).toBeUndefined();
    back.select(9);
    expect(back.run(updateStyleToSelection())).toBe(true);
    expect(styleIn(back, normal)?.paragraph?.numbering).toBeUndefined();
    expect(back.state.doc.child(1).attrs).toMatchObject({ numbering: { id: 1 }, keepNext: null });
  });

  it("applies a character style, and a linked one to part of a paragraph", () => {
    const editor = editorOf(
      [p("One two"), p("Three")],
      [
        style("A", { link: "AChar", run: [red] as never }),
        style("AChar", { type: "character", link: "A", run: [red] as never }),
      ],
    );
    editor.select(1, 4);
    expect(editor.run(applyStyle("A"))).toBe(true);
    expect(characterStyleAt(editor.state)).toBe("AChar");
    expect(editor.state.doc.child(0).attrs.style).toBeNull();
    expect(usedStyles(editor.state).has("A")).toBe(true);
    // All of the paragraph, a caret in it, or several: the paragraphs.
    editor.select(1, 8);
    editor.run(applyStyle("A"));
    expect(editor.state.doc.child(0).attrs.style).toBe("A");
    editor.select(1, 4);
    expect(editor.run(setCharacterStyle(null))).toBe(true);
    expect(characterStyleAt(editor.state)).toBeNull();
    // One of Word's own is added; at a caret, for the text typed next.
    editor.select(11);
    expect(editor.run(applyStyle("Strong"))).toBe(true);
    expect(characterStyleAt(editor.state)).toBe("Strong");
    editor.commands.insertText("x");
    expect(JSON.stringify(editor.state.doc.child(1).toJSON())).toContain('"id":"Strong"');
    expect(styleIn(editor, "Strong")).toBeDefined();
    expect(editor.run(setCharacterStyle(normal))).toBe(false);
  });

  it("clears each of the four alone", () => {
    const make = () => {
      const editor = editorOf(
        [
          p("One", { style: "A", justification: "center" }, [
            bold,
            mark("characterStyle", { id: "T" }),
          ]),
        ],
        [style("A"), style("T", { type: "character" })],
      );
      editor.select(1, 4);
      return editor;
    };
    const all = {
      paragraph: { style: "A", direct: { justification: "center" }, several: [] },
      text: { style: "T", direct: [bold], several: [] },
    };
    expect(formattingAt(make().state)).toEqual(all);
    const after = (level: Parameters<typeof clearFormattingOf>[0]) => {
      const editor = make();
      expect(editor.run(clearFormattingOf(level))).toBe(true);
      expect(editor.can(clearFormattingOf(level))).toBe(false);
      return formattingAt(editor.state);
    };
    expect(after("paragraphStyle")).toEqual({
      ...all,
      paragraph: { ...all.paragraph, style: normal },
    });
    expect(after("paragraph")).toEqual({
      ...all,
      paragraph: { style: "A", direct: {}, several: [] },
    });
    expect(after("characterStyle")).toEqual({ ...all, text: { ...all.text, style: null } });
    expect(after("text")).toEqual({ ...all, text: { style: "T", direct: [], several: [] } });
  });

  it("says what only some of the selection has, or has otherwise; the language is cleared too", () => {
    const t = mark("characterStyle", { id: "T" });
    const u = mark("characterStyle", { id: "U" });
    const lang = mark("lang", { value: "es-ES" });
    const editor = editorOf(
      [
        p("One", { justification: "center", keepNext: true }, [bold, t, red]),
        p("Two", { justification: "right" }, [u, red, lang]),
      ],
      [style("T", { type: "character" }), style("U", { type: "character" })],
    );
    editor.select(1, 9);
    expect(formattingAt(editor.state)).toEqual({
      paragraph: { style: normal, direct: {}, several: ["justification", "keepNext"] },
      text: { style: null, direct: [red], several: ["characterStyle", "bold", "lang"] },
    });
    for (const level of ["characterStyle", "text", "paragraph"] as const)
      expect(editor.run(clearFormattingOf(level))).toBe(true);
    expect(formattingAt(editor.state)).toEqual({
      paragraph: { style: normal, direct: {}, several: [] },
      text: { style: null, direct: [], several: [] },
    });
  });

  it("at a caret is about the word it is in, and between words about the text typed next", () => {
    const t = mark("characterStyle", { id: "T" });
    const editor = editorOf(
      [
        {
          type: "paragraph",
          content: [
            { type: "text", text: "On" },
            { type: "text", text: "ly this", marks: [bold, t] },
          ],
        },
      ],
      [style("T", { type: "character" })],
    );
    const text = () => editor.state.doc.child(0).toJSON().content;
    editor.select(2);
    expect(formattingAt(editor.state)?.text.several).toEqual(["characterStyle", "bold"]);
    expect(editor.run(clearFormattingOf("text"))).toBe(true);
    expect(editor.run(clearFormattingOf("characterStyle"))).toBe(true);
    expect(text()).toEqual([
      { type: "text", text: "Only" },
      { type: "text", text: " this", marks: [t, bold] },
    ]);
    for (const level of ["text", "characterStyle"] as const)
      expect(editor.can(clearFormattingOf(level))).toBe(false);
    editor.commands.undo();
    editor.commands.undo();
    // A word is its digits, accents of their own and apostrophes too.
    for (const word of [
      "2024",
      "v2.1",
      "don't",
      "l\u2019any",
      "caf\u0065\u0301s",
      "1,250.75",
      "x\ud835\udc00y",
    ])
      for (const at of [0, 2, word.length]) {
        const one = editorOf([p(`(${word}) a.`, {}, [bold])]);
        one.select(2 + at);
        expect(formattingAt(one.state)?.text.direct).toEqual([bold]);
        expect(one.run(clearFormattingOf("text"))).toBe(true);
        expect(formattingAt(one.state)?.text.direct, word).toEqual([]);
        const left = one.state.doc.child(0).toJSON().content as NodeJSON[];
        expect(left.map((n) => [n.text, n.marks?.length ?? 0])).toEqual([
          ["(", 1],
          [word, 0],
          [") a.", 1],
        ]);
      }
    // Part of a run: only that part.
    editor.select(1, 4);
    editor.run(clearFormattingOf("text"));
    expect(text()?.map((n: NodeJSON) => [n.text, n.marks?.length ?? 0])).toEqual([
      ["On", 0],
      ["l", 1],
      ["y this", 2],
    ]);
    // No word at the caret.
    const spaces = editorOf([p("a   b", {}, [bold])]);
    spaces.select(3);
    expect(formattingAt(spaces.state)?.text.direct).toEqual([bold]);
    expect(spaces.run(clearFormattingOf("text"))).toBe(true);
    expect(formattingAt(spaces.state)?.text.direct).toEqual([]);
    spaces.commands.insertText("x");
    expect(spaces.state.doc.child(0).maybeChild(1)?.marks).toEqual([]);
  });

  it("while tracking, a style's change is not recorded and applying one is", () => {
    const editor = editorOf([p("One")], [style("A")], { trackChanges: true, author: "Ann" });
    editor.run(changeStyle("A", { run: [red] as never }));
    expect(editor.state.doc.child(0).attrs.formatChange).toBeNull();
    editor.run(applyStyle("A"));
    expect(editor.state.doc.child(0).attrs.formatChange).toMatchObject({ author: "Ann" });
  });
});
