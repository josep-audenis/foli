import { describe, expect, it } from "vitest";
import {
  addComment,
  createEditor,
  insertText,
  redo,
  setAutoHyphenation,
  setFocusMode,
  setRulerShown,
  setSpellingShown,
  setTrackChanges,
  setViewLayout,
  undo,
} from "../index.js";

describe("editor.dirty and markSaved (39.3)", () => {
  it("is false for a new or set document, true after a change, false once marked saved", () => {
    const editor = createEditor();
    expect(editor.dirty).toBe(false);
    editor.select(1);
    expect(editor.dirty).toBe(false);
    editor.run(insertText("a"));
    expect(editor.dirty).toBe(true);
    let told = 0;
    editor.subscribe(() => told++);
    editor.markSaved();
    expect(editor.dirty).toBe(false);
    expect(told).toBe(1);
    editor.run(insertText("b"));
    expect(editor.dirty).toBe(true);
    // Undone back to what was saved: still changed since the save, as Word's.
    editor.run(undo);
    expect(editor.dirty).toBe(true);
    editor.run(redo);
    editor.setDocument(editor.getDocument());
    expect(editor.dirty).toBe(false);
    // Saved as it was when saving began: what was typed meanwhile still counts.
    const began = editor.state;
    editor.run(insertText("c"));
    editor.markSaved(began);
    expect(editor.dirty).toBe(true);
    editor.markSaved(editor.state);
    expect(editor.dirty).toBe(false);
  });

  it("counts the settings kept out of undo, not the view's", () => {
    const editor = createEditor();
    editor.select(1);
    for (const view of [
      setViewLayout("web"),
      setFocusMode(true),
      setRulerShown(true),
      setViewLayout("print"),
    ]) {
      expect(editor.run(view)).toBe(true);
      expect(editor.dirty).toBe(false);
    }
    for (const setting of [
      setTrackChanges(true),
      setAutoHyphenation(true),
      setSpellingShown(false),
    ]) {
      editor.markSaved();
      expect(editor.run(setting)).toBe(true);
      expect(editor.dirty).toBe(true);
    }
  });

  it("counts a comment", () => {
    const editor = createEditor();
    editor.select(1);
    editor.run(insertText("Hello"));
    editor.markSaved();
    editor.select(1, 6);
    expect(editor.run(addComment("Why?"))).toBe(true);
    expect(editor.dirty).toBe(true);
  });
});
