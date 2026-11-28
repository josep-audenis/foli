import { describe, expect, it } from "vitest";
import { createDocument, parseDocument } from "../v3/document.js";
import { createEditor } from "./editor.js";
import { documentProperties, setDocumentProperties } from "./properties.js";

describe("document properties (37.3, schema 14)", () => {
  it("sets, changes and takes away properties, one undo step each", () => {
    const editor = createEditor({ document: createDocument() });
    expect(documentProperties(editor.state)).toEqual({});
    expect(editor.getDocument().schemaVersion).toBe(5);
    expect(editor.run(setDocumentProperties({ title: "Plan", creator: "Ann" }))).toBe(true);
    expect(documentProperties(editor.state)).toEqual({ title: "Plan", creator: "Ann" });
    const saved = editor.getDocument();
    expect(saved.schemaVersion).toBe(14);
    expect(saved.properties).toEqual({ title: "Plan", creator: "Ann" });
    expect(parseDocument(saved).properties).toEqual({ title: "Plan", creator: "Ann" });
    // The same again changes nothing.
    expect(editor.run(setDocumentProperties({ title: "Plan" }))).toBe(false);
    expect(editor.run(setDocumentProperties({ title: "", keywords: "q1, board" }))).toBe(true);
    expect(documentProperties(editor.state)).toEqual({ creator: "Ann", keywords: "q1, board" });
    editor.commands.undo();
    expect(documentProperties(editor.state)).toEqual({ title: "Plan", creator: "Ann" });
    editor.commands.undo();
    expect(documentProperties(editor.state)).toEqual({});
    // Nothing to take away: no change.
    expect(editor.run(setDocumentProperties({ title: null }))).toBe(false);
  });

  it("takes the last one away, and keeps text as core.xml reads it back", () => {
    const editor = createEditor({ document: createDocument() });
    editor.run(setDocumentProperties({ title: "  Plan\r\nB  " }));
    expect(documentProperties(editor.state)).toEqual({ title: "Plan\nB" });
    expect(editor.run(setDocumentProperties({ title: null }))).toBe(true);
    expect(documentProperties(editor.state)).toEqual({});
    // None at all, said so: a .docx's core.xml is emptied, not kept.
    expect(editor.getDocument().properties).toEqual({});
    expect(editor.getDocument().schemaVersion).toBe(14);
  });

  it("refuses what the document cannot hold", () => {
    const editor = createEditor({ document: createDocument() });
    expect(editor.run(setDocumentProperties({ title: "a\u0001b" }))).toBe(false);
    expect(editor.run(setDocumentProperties({ created: "yesterday" }))).toBe(false);
    expect(editor.run(setDocumentProperties({ created: "2026-11-28T10:00:00Z" }))).toBe(true);
    expect(() => parseDocument({ ...createDocument(), properties: { title: 1 } })).toThrow(
      /properties/,
    );
    expect(() => parseDocument({ ...createDocument(), properties: { author: "x" } })).toThrow(
      /properties/,
    );
  });

  it("is of schema 14: a document saying less holding them is refused", () => {
    const doc = { ...createDocument(), properties: { title: "x" } };
    expect(parseDocument({ ...doc, schemaVersion: 14 }).properties).toEqual({ title: "x" });
    expect(() => parseDocument({ ...doc, schemaVersion: 13 })).toThrow(
      /properties: is of schema 14 \(the document says schema 13\)/,
    );
  });
});
