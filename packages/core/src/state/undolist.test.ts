import { describe, expect, it } from "vitest";
import type { NodeJSON } from "../model/index.js";
import { createDocument, SCHEMA_VERSION } from "../v3/document.js";
import { autoFormat } from "./autoformat.js";
import { changeName, named } from "./change.js";
import { insertText, splitBlock, toggleMark } from "./commands.js";
import { chainCommands } from "./dialogs.js";
import { createEditor, type Editor, type EditorOptions } from "./editor.js";
import { closeHistory, historyKey, joinHistory, redo, undo } from "./history.js";
import { toggleList } from "./lists.js";
import { setSectionSetup } from "./sections.js";
import { type Command, Plugin, type Transaction } from "./state.js";
import { insertTable } from "./tablecommands.js";
import { redoOrRepeat, repeat, undoSteps, undoTo } from "./undolist.js";
import { pasteFormat, setFontSize, setWordAlign } from "./wordformat.js";
import { wordKeymap } from "./wordkeys.js";

const p = (text: string): NodeJSON => ({
  type: "paragraph",
  ...(text ? { content: [{ type: "text", text }] } : {}),
});
function editorOf(options: EditorOptions = {}, ...lines: string[]): Editor {
  return createEditor({
    document: {
      ...createDocument(),
      schemaVersion: SCHEMA_VERSION,
      section: { headers: { default: "h1" } },
      content: { type: "doc", content: (lines.length ? lines : ["one two", "three"]).map(p) },
      stories: { h1: { kind: "header", content: { type: "doc", content: [p("head")] } } },
    },
    ...options,
  });
}
const names = (editor: Editor) => undoSteps(editor.state).map((step) => step.name);
const lines = (editor: Editor) => editor.state.doc.content.content.map((node) => node.textContent);
const marksOf = (editor: Editor) =>
  JSON.stringify(editor.getDocument().content.content?.map((b) => b.content?.map((n) => n.marks)));
/** A change made elsewhere: out of this history, as another editor's is. */
const others = (editor: Editor, change: (tr: Transaction) => void) => {
  const tr = editor.state.tr.setMeta("addToHistory", false);
  change(tr);
  editor.dispatch(tr);
};

describe("the undo steps' names (52.2)", () => {
  it("are what a command, a transaction or the steps themselves say, the last first", () => {
    const editor = editorOf();
    editor.select(8);
    editor.commands.insertText("!");
    editor.select(1, 4);
    editor.handleKey("Mod-b");
    editor.run(setFontSize(20));
    editor.run(named("Alignment", setWordAlign("center")));
    editor.select(9);
    editor.handleKey("Backspace");
    editor.run(named("Table", insertTable(2, 2)));
    editor.dispatch(editor.state.tr.insertText("x", 1).setMeta(changeName, "Stamp"));
    expect(names(editor)).toEqual([
      "Stamp",
      "Table",
      "Delete",
      "Alignment",
      "Font size",
      "Bold",
      "Typing",
    ]);
  });

  it("stay through undo, redo and others' changes, which get no step", () => {
    const editor = editorOf();
    editor.select(1, 4);
    editor.handleKey("Mod-b");
    editor.select(1);
    editor.commands.insertText("a");
    const before = undoSteps(editor.state);
    others(editor, (tr) => tr.insertText("others", 12));
    expect(undoSteps(editor.state)).toEqual(before);
    editor.run(undo);
    editor.run(redo);
    expect(undoSteps(editor.state)).toEqual(before);
  });

  it("while tracking, and of a change in a header, are the same", () => {
    const editor = editorOf({ trackChanges: true });
    editor.select(8);
    editor.commands.insertText("x");
    editor.select(1, 4);
    editor.commands.deleteSelection();
    const head = editor.story("h1") as Editor;
    head.select(1, 5);
    head.handleKey("Mod-i");
    // A page's setup, from the header: the body's own change.
    head.run(named("Orientation", setSectionSetup({ pageSize: { width: 15840, height: 12240 } })));
    expect(names(editor)).toEqual(["Orientation", "Italic", "Delete", "Typing"]);
    expect(undoSteps(head.state)).toEqual(undoSteps(editor.state));
  });

  it("are nowhere in what is sent", () => {
    const editor = editorOf();
    let steps = "";
    editor.subscribe((_state, transactions) => {
      steps += JSON.stringify(transactions.flatMap((tr) => tr.steps.map((step) => step.toJSON())));
    });
    editor.run(named("A name of its own", insertText("x")));
    expect(steps).toContain("replace");
    expect(steps).not.toContain("name");
  });
});

describe("undoTo", () => {
  it("takes back a step and those after it as one change; redo gives them one by one", () => {
    const editor = editorOf();
    const seen = () => lines(editor).join("|");
    const states: string[] = [seen()];
    for (const text of ["1", "2", "3", "4"]) {
      editor.select(1);
      editor.run((state, dispatch) =>
        insertText(text)(state, dispatch && ((tr) => dispatch(tr.setMeta(closeHistory, true)))),
      );
      states.push(seen());
    }
    let changes = 0;
    editor.subscribe(() => changes++);
    const second = undoSteps(editor.state)[2];
    expect(editor.can(undoTo(second?.id ?? 0))).toBe(true);
    expect(editor.run(undoTo(second?.id ?? 0))).toBe(true);
    expect(changes).toBe(1);
    expect(seen()).toBe(states[1]);
    for (const state of states.slice(2)) {
      editor.run(redo);
      expect(seen()).toBe(state);
    }
    expect(editor.can(redo)).toBe(false);
  });

  it("is of its step whatever others change, takes nothing of theirs, and of one gone is nothing", () => {
    const editor = editorOf();
    editor.select(8);
    editor.commands.insertText("!");
    editor.select(1, 4);
    editor.handleKey("Mod-b");
    const [bold, typing] = undoSteps(editor.state);
    others(editor, (tr) => tr.insertText("their ", 1));
    expect(editor.run(undoTo(typing?.id ?? 0))).toBe(true);
    expect(lines(editor)).toEqual(["their one two", "three"]);
    expect(marksOf(editor)).not.toContain("bold");
    const state = editor.state;
    expect(editor.run(undoTo(bold?.id ?? 0))).toBe(false);
    expect(editor.state).toBe(state);
  });

  it("goes over a header's changes too", () => {
    const editor = editorOf();
    const head = editor.story("h1") as Editor;
    editor.select(8);
    editor.commands.insertText("!");
    head.select(5);
    head.commands.insertText("er");
    editor.select(1);
    editor.commands.insertText("?");
    const typed = undoSteps(head.state)[2]?.id ?? 0;
    expect(head.run(undoTo(typed))).toBe(true);
    expect([lines(editor)[0], lines(head)[0]]).toEqual(["one two", "head"]);
    editor.run(redo);
    editor.run(redo);
    expect([lines(editor)[0], lines(head)[0]]).toEqual(["one two!", "header"]);
  });

  it("stops where a filter refuses one", () => {
    let locked = false;
    const guard = new Plugin({ filterTransaction: (tr) => !locked || !tr.docChanged });
    const editor = editorOf({ plugins: [guard] });
    editor.select(1);
    editor.commands.insertText("a");
    locked = true;
    const { state } = editor;
    expect(editor.run(undoTo(undoSteps(state)[0]?.id ?? 0))).toBe(false);
    expect(editor.state).toBe(state);
  });
});

describe("repeat (52.3)", () => {
  const word = (more: Plugin[] = []) => editorOf({ plugins: [...more, wordKeymap()] });

  it("runs the last command on the new selection, as a step of its own", () => {
    const editor = word();
    editor.select(1, 4);
    editor.run(named("Font size", setFontSize(20)));
    editor.select(9, 14);
    expect(editor.handleKey("F4")).toBe(true);
    expect(marksOf(editor).match(/"value":40/g)).toHaveLength(2);
    expect(names(editor)).toEqual(["Font size", "Font size"]);
    editor.run(undo);
    expect(marksOf(editor).match(/"value":40/g)).toHaveLength(1);
  });

  it("turns on what was turned on, and never back; a list the same", () => {
    const editor = word();
    editor.select(1, 4);
    editor.handleKey("Mod-b");
    // All of it bold already: nothing, and no step.
    expect(editor.handleKey("F4")).toBe(false);
    expect(names(editor)).toEqual(["Bold"]);
    editor.select(1, 8);
    editor.handleKey("F4");
    expect(marksOf(editor)).toBe('[[[{"type":"bold"}]],[null]]');
    editor.run(named("Bulleted list", toggleList("bulletList")));
    expect(editor.run(repeat)).toBe(false);
    editor.select(10);
    expect(editor.run(repeat)).toBe(true);
    const items = editor.getDocument().content.content?.map((b) => b.attrs?.numbering);
    expect(items?.[1]).toEqual(items?.[0]);
  });

  it("types what was typed, paragraphs too, in the body and in a header", () => {
    const editor = word();
    editor.select(8);
    for (const char of ["a", "b"]) editor.commands.insertText(char);
    editor.run(splitBlock);
    editor.commands.insertText("c");
    editor.select(1);
    expect(editor.run(repeat)).toBe(true);
    expect(lines(editor)).toEqual(["ab", "cone twoab", "c", "three"]);
    const head = editor.story("h1") as Editor;
    head.select(5);
    head.commands.insertText("er");
    head.select(1);
    head.run(repeat);
    expect(lines(head)).toEqual(["erheader"]);
  });

  it("types over what is selected when that is how it was typed", () => {
    for (const trackChanges of [false, true]) {
      const editor = editorOf({ trackChanges, author: "Ana" }, "one two three");
      editor.select(1, 4);
      editor.commands.insertText("X");
      editor.commands.insertText("Y");
      expect(names(editor)).toEqual(["Typing"]);
      const { doc } = editor.state;
      const at = doc.textBetween(0, doc.content.size).indexOf("three") + 1;
      editor.select(at, at + 5);
      expect(editor.run(repeat)).toBe(true);
      const live = () =>
        editor.state.doc.firstChild?.content.content
          .filter((n) => !n.marks.some((m) => m.type.name === "deletion"))
          .map((n) => n.text)
          .join("");
      expect(live()).toBe("XY two XY");
      editor.run(undo);
      expect(live()).toBe("XY two three");
    }
  });

  it("keeps the command itself, not wrapped once more each time", () => {
    const editor = editorOf();
    const command: Command = (state, dispatch) => {
      dispatch?.(state.tr.insertText("x", 1));
      return true;
    };
    editor.run(named("Stamp", command));
    for (let i = 0; i < 3; i++) editor.run(repeat);
    expect(historyKey.getState(editor.state)?.done.at(-1)?.repeat).toEqual([command]);
    expect(lines(editor)[0]).toBe("xxxxone two");
  });

  it("does not type what someone else wrote inside it", () => {
    const editor = word();
    editor.select(8);
    editor.commands.insertText("abcd");
    others(editor, (tr) => tr.insertText("THEIRS", 10));
    editor.select(1);
    expect(editor.can(repeat)).toBe(false);
    expect(editor.run(repeat)).toBe(false);
  });

  it("does all a dialog did, its changes one by one joined in one step", () => {
    const editor = word();
    editor.select(1, 4);
    const live = (command: Command, meta: string) =>
      editor.run(
        named("Font", (state, dispatch) =>
          command(state, dispatch && ((tr) => dispatch(tr.setMeta(meta, true)))),
        ),
      );
    live(chainCommands([toggleMark("bold")]), closeHistory);
    live(setFontSize(20), joinHistory);
    editor.select(9, 14);
    expect(editor.run(repeat)).toBe(true);
    const [first, second] = JSON.parse(marksOf(editor));
    expect(second[0]).toEqual(first[0]);
    expect(names(editor)).toEqual(["Font", "Font"]);
  });

  it("leaves alone what is of one place, and what cannot run", () => {
    const editor = word();
    editor.select(1);
    editor.run(named("Stamp", insertText("x"), { repeat: false }));
    editor.dispatch(
      editor.state.tr.insertText("y", 1).setMeta(closeHistory, true).setMeta(changeName, "Paste"),
    );
    expect(editor.can(repeat)).toBe(false);
    expect(editor.handleKey("F4")).toBe(false);
    // Nothing copied: the painter's paste cannot run.
    expect(editor.run(pasteFormat)).toBe(false);
  });

  it("goes by filters, and records tracked changes while tracking", () => {
    let locked = false;
    const guard = new Plugin({ filterTransaction: (tr) => !locked || !tr.docChanged });
    const editor = word([guard]);
    editor.select(1, 4);
    editor.handleKey("Mod-i");
    editor.commands.setTrackChanges(true, "Ana");
    const before = names(editor);
    editor.select(9, 14);
    locked = true;
    editor.run(repeat);
    expect(names(editor)).toEqual(before);
    locked = false;
    editor.run(repeat);
    expect(marksOf(editor)).toContain("formatChange");
  });

  it("Ctrl+Y and F4 redo while there is something to redo", () => {
    const editor = word();
    editor.select(1);
    editor.commands.insertText("a");
    editor.run(undo);
    expect(editor.handleKey("F4")).toBe(true);
    expect(lines(editor)[0]).toBe("aone two");
    expect(editor.handleKey("Mod-y")).toBe(true);
    expect(lines(editor)[0]).toBe("aaone two");
    expect(editor.can(redoOrRepeat)).toBe(true);
  });

  it("after AutoFormat is the AutoFormat's, which is not repeated", () => {
    const editor = word([autoFormat()]);
    editor.select(1);
    insertText('"')(editor.state, (tr) => editor.dispatch(tr.setMeta("typedText", '"')));
    expect(names(editor)[0]).toBe("AutoFormat");
    expect(editor.run(repeat)).toBe(false);
  });
});
