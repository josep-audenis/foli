import { describe, expect, it } from "vitest";
import type { NodeJSON } from "../model/index.js";
import { createDocument, parseDocument, SCHEMA_VERSION } from "../v3/document.js";
import { deleteBackward } from "./commands.js";
import { createEditor } from "./editor.js";
import { insertEquation, isDisplayEquation, selectedEquation, setEquation } from "./equations.js";
import { findAll } from "./find.js";
import { undo } from "./history.js";
import { rejectAllChanges } from "./review.js";
import { setTrackChanges } from "./track.js";

const OMATH =
  '<m:oMath><m:r><w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/></w:rPr><m:t>x=2</m:t></m:r></m:oMath>';
const DISPLAY = `<m:oMathPara>${OMATH}</m:oMathPara>`;
const p = (...content: NodeJSON[]): NodeJSON => ({ type: "paragraph", content });
const editorOf = (content: NodeJSON[]) =>
  createEditor({
    document: {
      ...createDocument(),
      schemaVersion: SCHEMA_VERSION,
      styles: [{ id: "Normal", type: "paragraph", name: "Normal", isDefault: true }],
      content: { type: "doc", content },
    },
  });

describe("equations (35.5, schema 12)", () => {
  it("are inserted at the selection, selected, in one undo step, found by their characters", () => {
    const editor = editorOf([p({ type: "text", text: "ab" })]);
    editor.select(2);
    expect(editor.run(insertEquation(OMATH))).toBe(true);
    const [, equation] = editor.getDocument().content.content?.[0]?.content ?? [];
    expect(equation).toEqual({ type: "equation", attrs: { xml: OMATH } });
    expect(selectedEquation(editor.state)?.pos).toBe(2);
    expect(findAll(editor, "x=2")).toHaveLength(1);
    expect(editor.getDocument().schemaVersion).toBe(12);
    editor.run(undo);
    expect(editor.getDocument().content.content?.[0]).toEqual(p({ type: "text", text: "ab" }));
  });

  it("change their OMML in one step, and refuse what is not an equation or while tracking", () => {
    const editor = editorOf([p({ type: "equation", attrs: { xml: OMATH } })]);
    expect(isDisplayEquation(DISPLAY)).toBe(true);
    expect(isDisplayEquation(OMATH)).toBe(false);
    expect(editor.run(setEquation(1, DISPLAY))).toBe(true);
    expect(editor.state.doc.nodeAt(1)?.attrs.xml).toBe(DISPLAY);
    expect(editor.run(setEquation(1, "<w:r/>"))).toBe(false);
    expect(editor.run(insertEquation("<w:r><w:t>x</w:t></w:r>"))).toBe(false);
    editor.run(undo);
    expect(editor.state.doc.nodeAt(1)?.attrs.xml).toBe(OMATH);
  });

  it("are edited while tracking: one's own insertion in place, another as deleted and inserted (43.4)", () => {
    const editor = editorOf([p({ type: "equation", attrs: { xml: OMATH } })]);
    editor.run(setTrackChanges(true, "Ann"));
    expect(editor.run(setEquation(1, DISPLAY))).toBe(true);
    const [old, made] = editor.getDocument().content.content?.[0]?.content ?? [];
    expect(old).toMatchObject({ attrs: { xml: OMATH }, marks: [{ type: "deletion" }] });
    expect(made).toMatchObject({ attrs: { xml: DISPLAY }, marks: [{ type: "insertion" }] });
    // The new one is Ann's insertion: edited again in place.
    const at = 1 + (old ? 1 : 0);
    expect(editor.run(setEquation(at, OMATH))).toBe(true);
    expect(editor.getDocument().content.content?.[0]?.content).toHaveLength(2);
    expect(editor.run(setEquation(1, DISPLAY))).toBe(false);
    expect(editor.run(rejectAllChanges())).toBe(true);
    expect(editor.getDocument().content.content?.[0]).toEqual(
      p({ type: "equation", attrs: { xml: OMATH } }),
    );
  });

  it("are inserted as a tracked insertion while tracking, which rejecting removes (43.4)", () => {
    const editor = editorOf([p({ type: "text", text: "ab" })]);
    editor.run(setTrackChanges(true, "Ann"));
    editor.select(2);
    expect(editor.run(insertEquation(OMATH))).toBe(true);
    const equation = editor.getDocument().content.content?.[0]?.content?.[1];
    expect(equation?.type).toBe("equation");
    expect(equation?.marks?.[0]).toMatchObject({ type: "insertion", attrs: { author: "Ann" } });
    expect(editor.run(rejectAllChanges())).toBe(true);
    expect(editor.getDocument().content.content?.[0]).toEqual(p({ type: "text", text: "ab" }));
  });

  it("need schema 12; a document saying 11 holding one is refused", () => {
    const document = {
      ...createDocument(),
      schemaVersion: 11,
      content: { type: "doc", content: [p({ type: "equation", attrs: { xml: OMATH } })] },
    };
    expect(() => parseDocument(document)).toThrow(/equation.*schema 12/);
    expect(() =>
      parseDocument({
        ...document,
        schemaVersion: 12,
        content: { type: "doc", content: [p({ type: "equation", attrs: { xml: "<w:r/>" } })] },
      }),
    ).toThrow(/one m:oMath or m:oMathPara element/);
  });
});

describe("equations: review cases (35.5)", () => {
  it("are selected by Backspace before they are deleted, as Word's", () => {
    const editor = editorOf([p({ type: "equation", attrs: { xml: OMATH } })]);
    editor.select(2);
    expect(editor.run(deleteBackward())).toBe(true);
    expect(selectedEquation(editor.state)?.pos).toBe(1);
    expect(editor.run(deleteBackward())).toBe(true);
    expect(editor.state.doc.child(0).childCount).toBe(0);
  });

  it("hold one equation element, its end tag its start's", () => {
    const parse = (xml: string) => () =>
      parseDocument({
        ...createDocument(),
        schemaVersion: 12,
        content: { type: "doc", content: [p({ type: "equation", attrs: { xml } })] },
      });
    expect(parse("<m:oMath/>")).not.toThrow();
    expect(parse(DISPLAY)).not.toThrow();
    expect(parse("<m:oMath/><w:p/>")).toThrow(/one m:oMath/);
    expect(parse("<m:oMath><m:r/></m:oMathPara>")).toThrow(/one m:oMath/);
    expect(parse(`${OMATH}${OMATH}`)).toThrow(/one m:oMath/);
  });
});
