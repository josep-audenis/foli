import { describe, expect, it } from "vitest";
import { createDocument } from "../v3/document.js";
import { autoFormat, typedText } from "./autoformat.js";
import { insertText, splitBlock } from "./commands.js";
import { createEditor } from "./editor.js";
import { undo } from "./history.js";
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
});
