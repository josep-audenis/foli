import { describe, expect, it } from "vitest";
import { createDocument, SCHEMA_VERSION } from "../v3/document.js";
import {
  autoFormat,
  autoFormatRules,
  autoFormatted,
  setAutoFormatRule,
  typedText,
  undoAutoFormat,
} from "./autoformat.js";
import { insertText, splitBlock } from "./commands.js";
import { type Editor as AnyEditor, createEditor } from "./editor.js";
import { undo } from "./history.js";
import { toggleList } from "./lists.js";
import type { Command } from "./state.js";

function editorOf(plugins = [autoFormat()], trackChanges = false) {
  const editor = createEditor({ document: createDocument(), plugins, trackChanges, author: "A" });
  editor.select(1);
  return editor;
}
type Editor = ReturnType<typeof editorOf>;

/** Runs `command` as the view does for what the keyboard types (`typedText`). */
const as = (editor: Editor, command: Command, typed: string) =>
  command(editor.state, (tr) => editor.dispatch(tr.setMeta(typedText, typed)));
/** Types `text` a character at a time ("\n": Enter). */
function type(editor: Editor, text: string) {
  for (const char of text)
    if (char === "\n") as(editor, splitBlock, "\n");
    else as(editor, insertText(char), char);
}
const paragraphs = (editor: Editor) => editor.getDocument().content.content ?? [];
const textOf = (editor: Editor) =>
  paragraphs(editor)
    .map((p) => (p.content ?? []).map((n) => n.text ?? "").join(""))
    .join("\n");
const levelOf = (editor: Editor, index = 0) => {
  const doc = editor.getDocument();
  const id = (paragraphs(editor)[index]?.attrs?.numbering as { id?: number } | undefined)?.id;
  const instance = doc.numbering.instances.find((n) => n.id === id);
  const abstract = doc.numbering.abstracts.find((a) => a.id === instance?.abstract);
  return {
    ...abstract?.levels.find((l) => l.level === 0),
    start: instance?.overrides?.[0]?.start,
  };
};

/** An empty document with an empty footer. */
const withFooter = () =>
  createEditor({
    document: {
      ...createDocument(),
      schemaVersion: SCHEMA_VERSION,
      section: { footers: { default: "f1" } },
      content: { type: "doc", content: [{ type: "paragraph" }] },
      stories: {
        f1: { kind: "footer", content: { type: "doc", content: [{ type: "paragraph" }] } },
      },
    },
    plugins: [autoFormat()],
  });

describe("autoFormat (38.5)", () => {
  it('starts a numbered list at "1. ", "3) ", "a) ", "iv. ", each undone by the next Ctrl+Z', () => {
    const editor = editorOf();
    type(editor, "1. ");
    expect(textOf(editor)).toBe("");
    expect(levelOf(editor)).toMatchObject({ format: "decimal", text: "%1.", start: 1 });
    expect(editor.run(undo)).toBe(true);
    expect(textOf(editor)).toBe("1. ");
    expect(paragraphs(editor)[0]?.attrs?.numbering).toBeUndefined();
    for (const [typed, format, text, start] of [
      ["3) ", "decimal", "%1)", 3],
      ["a) ", "lowerLetter", "%1)", 1],
      ["C. ", "upperLetter", "%1.", 3],
      ["iv. ", "lowerRoman", "%1.", 4],
    ] as const) {
      const other = editorOf();
      type(other, `${typed}Item`);
      expect(textOf(other)).toBe("Item");
      expect(levelOf(other), typed).toMatchObject({ format, text, start });
    }
  });

  it('starts a bulleted list at "* " and a dash one at "- "', () => {
    const star = editorOf();
    type(star, "* x");
    expect(textOf(star)).toBe("x");
    expect(levelOf(star)).toMatchObject({ format: "bullet" });
    const dash = editorOf();
    type(dash, "- x");
    expect(levelOf(dash)).toMatchObject({ format: "bullet", text: "–" });
    expect(levelOf(dash).run).toBeUndefined();
    // Not past the paragraph's start, nor in a list already.
    const mid = editorOf();
    type(mid, "a * b");
    expect(textOf(mid)).toBe("a * b");
  });

  it("curls straight quotes, opening and closing, and apostrophes", () => {
    const editor = editorOf();
    type(editor, `He said "it's (fine)" and 'ok'`);
    expect(textOf(editor)).toBe("He said “it’s (fine)” and ‘ok’");
    editor.run(undo);
    expect(textOf(editor)).toBe("He said “it’s (fine)” and ‘ok'");
  });

  it("writes (c), (r), (tm) and (e) as their symbols", () => {
    const editor = editorOf();
    type(editor, "(c) (R) (tm) (e)");
    expect(textOf(editor)).toBe("© ® ™ €");
    editor.run(undo);
    expect(textOf(editor)).toBe("© ® ™ (e)");
  });

  it("makes dashes of hyphens between words", () => {
    const en = editorOf();
    type(en, "pages 1 -- 5 and");
    expect(textOf(en)).toBe("pages 1 – 5 and");
    const em = editorOf();
    type(em, "well--done ");
    expect(textOf(em)).toBe("well—done ");
    em.run(undo);
    expect(textOf(em)).toBe("well--done ");
  });

  it('draws a border under a paragraph of "---" at Enter, undone by the next Ctrl+Z', () => {
    const editor = editorOf();
    type(editor, "---\nNext");
    expect(textOf(editor)).toBe("\nNext");
    expect(paragraphs(editor)[0]?.attrs?.borders).toEqual({
      bottom: { style: "single", size: 6, space: 1, color: "auto" },
    });
    const doubled = editorOf();
    type(doubled, "===\n");
    expect(paragraphs(doubled)[0]?.attrs?.borders).toMatchObject({ bottom: { style: "double" } });
    doubled.run(undo);
    expect(textOf(doubled)).toBe("===\n");
    expect(paragraphs(doubled)[0]?.attrs?.borders).toBeUndefined();
  });

  it("does nothing for text not typed (composition, paste), nor without the plugin", () => {
    const editor = editorOf();
    for (const char of '1. "x"') editor.run(insertText(char));
    expect(textOf(editor)).toBe('1. "x"');
    const off = editorOf([]);
    type(off, '1. "x"');
    expect(textOf(off)).toBe('1. "x"');
  });

  it("records what it changes as tracked changes while tracking", () => {
    const editor = editorOf([autoFormat()], true);
    type(editor, '"a" (c)');
    const runs = paragraphs(editor)[0]?.content ?? [];
    expect(runs.map((n) => n.text).join("")).toBe("“a” ©");
    // Typed and changed by the same author: insertions all, no deletion left of the typed text.
    expect(runs.every((n) => n.marks?.some((m) => m.type === "insertion"))).toBe(true);
  });

  it("reads past bookmarks and a placeholder, and handles letters of any script (review)", () => {
    const editor = createEditor({
      document: {
        ...createDocument(),
        content: {
          type: "doc",
          content: [
            {
              type: "paragraph",
              content: [{ type: "bookmarkStart", attrs: { id: 0, name: "_Toc1" } }],
            },
          ],
        },
      },
      plugins: [autoFormat()],
    });
    editor.select(2);
    type(editor, "1. Heading");
    expect(levelOf(editor)).toMatchObject({ format: "decimal" });
    expect(textOf(editor)).toBe("Heading");
    const quoted = editorOf();
    type(quoted, `"'x' café--olé `);
    expect(textOf(quoted)).toBe("“‘x’ café—olé ");
    // Not a list: a "0." or a roman number that is none.
    for (const typed of ["0. ", "vix. ", "a.b "]) {
      const other = editorOf();
      type(other, typed);
      expect(textOf(other), typed).toBe(typed);
    }
    // "---" split off the start of a longer paragraph is no line.
    const split = editorOf();
    type(split, "---abc");
    split.select(4);
    type(split, "\n");
    expect(paragraphs(split)[0]?.attrs?.borders).toBeUndefined();
  });

  it("is its own undo step in a footer too (review)", () => {
    const editor = withFooter();
    const story = editor.story("f1") as AnyEditor;
    story.select(1);
    for (const char of 'ab"') as(story as Editor, insertText(char), char);
    expect(story.state.doc.textContent).toBe("ab”");
    expect(editor.run(undo)).toBe(true);
    expect(story.state.doc.textContent).toBe('ab"');
  });
});

describe("the last AutoFormat (52.5)", () => {
  const others = (editor: Editor, text: string, at: number) =>
    editor.dispatch(editor.state.tr.insertText(text, at).setMeta("addToHistory", false));
  const undoIt = (editor: Editor) => editor.run(undoAutoFormat);

  it("goes once its list was taken back, or taken away", () => {
    const list = () => {
      const editor = editorOf();
      type(editor, "* ");
      expect(autoFormatted(editor.state)?.rule).toBe("lists");
      return editor;
    };
    const back = list();
    undoIt(back);
    expect(textOf(back)).toBe("* ");
    expect(autoFormatted(back.state)).toBeNull();
    const off = list();
    off.run(toggleList("bulletList"));
    expect(autoFormatted(off.state)).toBeNull();
  });

  it("is taken back alone, with what was typed since kept; undo gives it again", () => {
    for (const [typed, made, back, rule] of [
      ["(c) next", "© next", "(c) next", "symbols"],
      ['"next', "“next", '"next', "quotes"],
      ["a -- b c", "a – b c", "a -- b c", "dashes"],
    ] as const) {
      const editor = editorOf();
      type(editor, typed);
      expect(textOf(editor)).toBe(made);
      expect(autoFormatted(editor.state)?.rule).toBe(rule);
      expect(undoIt(editor)).toBe(true);
      expect(textOf(editor)).toBe(back);
      expect(autoFormatted(editor.state)).toBeNull();
      editor.run(undo);
      expect(textOf(editor)).toBe(made);
    }
  });

  it("a list and a border too, others' changes kept", () => {
    const editor = editorOf();
    type(editor, "1. Item");
    others(editor, "THEIRS ", 1);
    expect(undoIt(editor)).toBe(true);
    expect(textOf(editor)).toBe("1. THEIRS Item");
    expect(paragraphs(editor)[0]?.attrs?.numbering).toBeUndefined();
    const line = editorOf();
    type(line, "---\nafter");
    expect(paragraphs(line)[0]?.attrs?.borders).toBeDefined();
    expect(undoIt(line)).toBe(true);
    expect(textOf(line)).toBe("---\nafter");
    expect(paragraphs(line)[0]?.attrs?.borders).toBeUndefined();
  });

  it("while tracking leaves what was typed, inserted", () => {
    const editor = editorOf([autoFormat()], true);
    type(editor, "(c) x");
    undoIt(editor);
    expect(textOf(editor)).toBe("(c) x");
    const marks = paragraphs(editor)[0]?.content?.map((n) => n.marks?.map((m) => m.type));
    expect(new Set(marks?.flat())).toEqual(new Set(["insertion"]));
  });

  it("is over when the caret leaves its paragraph, it is changed, or it is undone", () => {
    const after = (then: (editor: Editor) => void) => {
      const editor = editorOf();
      type(editor, "x\n(c) y");
      expect(autoFormatted(editor.state)).toEqual({ rule: "symbols", from: 4, to: 5 });
      then(editor);
      return autoFormatted(editor.state);
    };
    expect(after((editor) => editor.select(6))).not.toBeNull();
    expect(after((editor) => others(editor, "more", 1))).toEqual({
      rule: "symbols",
      from: 8,
      to: 9,
    });
    expect(after((editor) => editor.select(1))).toBeNull();
    expect(after((editor) => type(editor, "\n"))).toBeNull();
    expect(after((editor) => editor.dispatch(editor.state.tr.delete(4, 5)))).toBeNull();
    expect(after((editor) => void (editor.run(undo) && editor.run(undo)))).toBeNull();
  });

  it("in a footer is taken back there, and is over once undone", () => {
    const editor = withFooter().story("f1") as Editor;
    editor.select(1);
    for (const char of "* ") as(editor, insertText(char), char);
    expect(autoFormatted(editor.state)?.rule).toBe("lists");
    editor.run(undo);
    expect(editor.state.doc.textContent).toBe("* ");
    expect(autoFormatted(editor.state)).toBeNull();
    expect(editor.run(undoAutoFormat)).toBe(false);
    for (const char of '"') as(editor, insertText(char), char);
    expect(editor.run(undoAutoFormat)).toBe(true);
    expect(editor.state.doc.textContent).toBe('* "');
  });

  it("stops a rule, tells the app, and goes on with it again; a header's editor too", () => {
    const kept: string[][] = [];
    const plugin = autoFormat({ off: ["quotes"], onChange: (off) => kept.push(off) });
    const editor = editorOf([plugin]);
    type(editor, '"(c)');
    expect(textOf(editor)).toBe('"©');
    expect(editor.run(setAutoFormatRule("symbols", false))).toBe(true);
    expect(editor.run(setAutoFormatRule("symbols", false))).toBe(false);
    type(editor, "(c)");
    expect(textOf(editor)).toBe('"©(c)');
    expect(kept).toEqual([["quotes", "symbols"]]);
    expect(autoFormatRules(editor.state).filter(({ on }) => !on)).toHaveLength(2);
    editor.run(setAutoFormatRule("quotes", true));
    type(editor, ' "');
    expect(textOf(editor)).toBe('"©(c) “');
    expect(autoFormatRules(editorOf([]).state)).toEqual([]);
  });
});
