// @vitest-environment jsdom
import {
  changeList,
  createEditor,
  type Editor,
  type FoliDocument,
  listAt,
  MULTILEVEL_LIBRARY,
  type NodeJSON,
  NUMBER_LIBRARY,
  openDialog,
  removeList,
  setListLook,
  setMultilevelList,
} from "@folijs/core";
import { wordContext } from "@folijs/core/internal";
import { act, cleanup, fireEvent, render, screen, within } from "@testing-library/react";
import { afterEach, describe, expect, it } from "vitest";
import { defaultContextMenuItems, FoliContextMenu, FoliToolbar, wordRibbonTabs } from "./index.js";
import { es } from "./locales/es.js";

/** Lists from the ribbon's menus, their dialogs and the right-click menu (Phase 51). */

afterEach(cleanup);

const p = (text: string): NodeJSON => ({ type: "paragraph", content: [{ type: "text", text }] });
const word = (...content: NodeJSON[]): FoliDocument => ({
  schemaVersion: 5,
  section: {},
  defaults: {},
  styles: [{ id: "Normal", type: "paragraph", name: "Normal", isDefault: true }],
  numbering: { abstracts: [], instances: [] },
  comments: [],
  content: { type: "doc", content },
});
const editorOf = (...texts: string[]) => createEditor({ document: word(...texts.map(p)) });
const ribbon = (editor: Editor) =>
  render(<FoliToolbar editor={editor} tabs={wordRibbonTabs} label="Tools" units="in" />);
/** The number each paragraph shows. */
const numbers = (editor: Editor) => {
  const attrs: Record<string, unknown>[] = [];
  editor.state.doc.descendants((node) => {
    if (node.type.name === "paragraph") attrs.push(node.attrs);
    return node.type.name !== "paragraph";
  });
  return wordContext(editor.state)
    ?.resolver.markers(attrs)
    .map((m) => m?.text ?? "");
};
/** Puts the caret in paragraph `n`, or selects from it to `to`. */
const select = (editor: Editor, n: number, to = n) => {
  const starts: number[] = [];
  editor.state.doc.descendants((node, pos) => {
    if (node.type.name === "paragraph") starts.push(pos + 1);
  });
  act(() => editor.select(starts[n] as number, (starts[to] as number) + (to === n ? 0 : 1)));
};
const run = (editor: Editor, command: Parameters<Editor["run"]>[0]) =>
  act(() => {
    editor.run(command);
  });
const press = (name: string | RegExp) =>
  fireEvent.click(screen.getByRole("button", { name }), { detail: 1 });
const open = (list: string) => press(list === "Multilevel list" ? list : `${list}, more options`);
const tile = (name: string | RegExp) =>
  screen.getAllByRole("menuitemradio", { name })[0] as HTMLElement;
const pick = (name: string | RegExp) => fireEvent.click(tile(name), { detail: 1 });
const entry = (name: string) =>
  fireEvent.click(screen.getByRole("menuitem", { name }), { detail: 1 });
const field = (name: string) => screen.getByLabelText(name) as HTMLInputElement;
const type = (name: string, value: string) => fireEvent.change(field(name), { target: { value } });

describe("the list menus (51.1, 51.4)", () => {
  it("puts paragraphs in a list of the library, changes the whole list, and takes them out", () => {
    const editor = editorOf("one", "two", "three");
    ribbon(editor);
    select(editor, 0, 2);
    open("Numbered list");
    expect(tile("None").getAttribute("aria-checked")).toBe("true");
    pick("a) b) c)");
    expect(numbers(editor)).toEqual(["a)", "b)", "c)"]);
    expect(screen.queryByRole("menu")).toBeNull();

    select(editor, 1);
    open("Numbered list");
    expect(tile("a) b) c)").getAttribute("aria-checked")).toBe("true");
    pick("I. II. III.");
    expect(numbers(editor)).toEqual(["I.", "II.", "III."]);

    open("Bulleted list");
    pick("Square bullet");
    expect(numbers(editor)).toEqual(["I.", "\uf0a7", "II."]);
    open("Bulleted list");
    pick("None");
    expect(numbers(editor)).toEqual(["I.", "", "II."]);
  });

  it("shows the lists the document uses, and changes a paragraph's level", () => {
    const editor = editorOf("one", "two");
    run(editor, setListLook({ format: "decimal", text: "§ %1" }));
    ribbon(editor);
    select(editor, 1);
    open("Numbered list");
    const used = screen.getByRole("group", { name: "Document number formats" });
    expect(within(used).getAllByRole("menuitemradio")).toHaveLength(1);
    // Out of a list there is no level to change.
    expect(screen.queryByRole("group", { name: "Change list level" })).toBeNull();
    fireEvent.click(within(used).getByRole("menuitemradio"), { detail: 1 });
    expect(numbers(editor)).toEqual(["§ 1", "§ 2"]);
    open("Numbered list");
    pick(/^Level 2:/);
    expect(listAt(editor.state)?.level).toBe(1);
  });

  it("numbers headings from the multilevel gallery", () => {
    const editor = editorOf("Scope", "Terms");
    ribbon(editor);
    select(editor, 0, 1);
    open("Multilevel list");
    pick("1. Heading 1, 1.1 Heading 2, (a) Heading 3, (i) Heading 4");
    expect(numbers(editor)).toEqual(["1.", "2."]);
    expect(editor.state.doc.firstChild?.attrs.style).toBe("Heading1");
    select(editor, 1);
    open("Multilevel list");
    pick("Level 2: 1.1");
    expect(numbers(editor)).toEqual(["1.", "1.1"]);
    expect(editor.state.doc.lastChild?.attrs.style).toBe("Heading2");
  });

  it("moves with the arrow keys over the tiles as they stand", () => {
    const editor = editorOf("one");
    ribbon(editor);
    open("Numbered list");
    const key = (name: string) =>
      fireEvent.keyDown(document.activeElement as Element, { key: name });
    expect(document.activeElement).toBe(tile("None"));
    key("ArrowRight");
    expect(document.activeElement).toBe(tile("1. 2. 3."));
    key("ArrowDown");
    expect(document.activeElement).toBe(tile("a) b) c)"));
    key("End");
    expect(document.activeElement?.textContent).toBe("Set numbering value…");
    // Not a number: there is no value to set.
    expect(document.activeElement?.getAttribute("aria-disabled")).toBe("true");
    key("Escape");
    expect(screen.queryByRole("menu")).toBeNull();
    expect(document.activeElement?.getAttribute("aria-label")).toBe("Numbered list, more options");
  });

  it("opens by its KeyTip, as Word's", () => {
    const editor = editorOf("one");
    ribbon(editor);
    act(() => (document.activeElement as HTMLElement | null)?.blur());
    for (const type of ["keydown", "keyup"])
      act(() => {
        document.dispatchEvent(new KeyboardEvent(type, { key: "Alt", bubbles: true }));
      });
    for (const key of ["H", "U"])
      act(() => {
        document.dispatchEvent(new KeyboardEvent("keydown", { key, bubbles: true }));
      });
    expect(screen.getByRole("menu").getAttribute("aria-label")).toBe("Bulleted list, more options");
  });
});

describe("the list dialogs (51.2 to 51.4)", () => {
  it("defines a bullet: its character, and alignment", () => {
    const editor = editorOf("one");
    ribbon(editor);
    open("Bulleted list");
    entry("Define new bullet…");
    fireEvent.click(field("★"));
    fireEvent.change(field("Alignment"), { target: { value: "right" } });
    press("OK");
    expect(numbers(editor)).toEqual(["★"]);
    expect(listAt(editor.state)?.levels[0]).toMatchObject({ text: "★", justification: "right" });
    expect(listAt(editor.state)?.levels[0]?.run).toBeUndefined();

    open("Bulleted list");
    entry("Define new bullet…");
    type("Other character", "ab");
    press("OK");
    expect(screen.getByRole("alert").textContent).toBe("Enter one character for the bullet.");
    press("Cancel");
    expect(numbers(editor)).toEqual(["★"]);
  });

  it("defines a number format with its text and font, in one undo step", () => {
    const editor = editorOf("one", "two");
    select(editor, 0, 1);
    run(editor, setListLook(NUMBER_LIBRARY[0] as (typeof NUMBER_LIBRARY)[number]));
    select(editor, 1);
    ribbon(editor);
    open("Numbered list");
    entry("Define new number format…");
    expect(field("Number format").value).toBe("[1].");
    type("Number format", "Article");
    press("OK");
    expect(screen.getByRole("alert").textContent).toContain("[1]");
    type("Number format", "Article [1] -");
    fireEvent.change(field("Number style"), { target: { value: "upperRoman" } });
    press("Font…");
    fireEvent.change(field("Font style"), { target: { value: "bold" } });
    press("Close");
    press("OK");
    expect(numbers(editor)).toEqual(["Article I -", "Article II -"]);
    expect(listAt(editor.state)?.levels[0]?.run).toContainEqual(
      expect.objectContaining({ type: "bold" }),
    );
    act(() => {
      editor.commands.undo();
    });
    expect(numbers(editor)).toEqual(["1.", "2."]);
  });

  it("writes only what it changed, wherever others' writing moves the paragraph", () => {
    const editor = editorOf("one", "two");
    select(editor, 0, 1);
    run(editor, setListLook(NUMBER_LIBRARY[0] as (typeof NUMBER_LIBRARY)[number]));
    select(editor, 1);
    ribbon(editor);
    run(editor, openDialog("numberFormat"));
    type("Number format", "([1])");
    // Someone else's: more text before it, and the list's numbers set right.
    act(() => {
      editor.dispatch(editor.state.tr.insertText("more ", 1));
    });
    const levels = listAt(editor.state)?.levels ?? [];
    run(
      editor,
      changeList([{ ...(levels[0] as (typeof levels)[number]), justification: "right" }]),
    );
    press("OK");
    expect(numbers(editor)).toEqual(["(1)", "(2)"]);
    expect(listAt(editor.state)?.levels[0]?.justification).toBe("right");
  });

  it("says so when the selection has left the list it opened on", () => {
    const editor = editorOf("one");
    run(editor, setListLook(NUMBER_LIBRARY[0] as (typeof NUMBER_LIBRARY)[number]));
    ribbon(editor);
    run(editor, openDialog("multilevelList"));
    type("Format of the number", "[1])");
    run(editor, removeList);
    press("OK");
    expect(screen.getByRole("alert").textContent).toBe("The selection is no longer in that list.");
    expect(numbers(editor)).toEqual([""]);
  });

  it("defines a multilevel list: a level's parts, style, start and restart", () => {
    const editor = editorOf("one", "two", "three");
    ribbon(editor);
    select(editor, 0, 2);
    open("Multilevel list");
    entry("Define new multilevel list…");
    fireEvent.change(field("Number style"), { target: { value: "upperRoman" } });
    fireEvent.change(field("Link level to style"), { target: { value: "Heading1" } });
    fireEvent.click(field("Level 2"));
    type("Format of the number", ".[2]");
    field("Format of the number").setSelectionRange(0, 0);
    press("Include level number: 1");
    expect(field("Format of the number").value).toBe("[1].[2]");
    fireEvent.click(field("Legal style numbering (1.1 for I.1)"));
    type("Start at", "3");
    fireEvent.change(field("Restart list after"), { target: { value: "0" } });
    type("Text indent", '1"');
    press("OK");
    expect(numbers(editor)).toEqual(["I)", "II)", "III)"]);
    const at = listAt(editor.state);
    expect(at?.levels[0]).toMatchObject({ format: "upperRoman", style: "Heading1" });
    expect(at?.levels[1]).toMatchObject({ text: "%1.%2", legal: true, start: 3, restart: 0 });
    expect(at?.levels[1]?.paragraph?.indent?.left).toBe(1440);
    select(editor, 1);
    open("Multilevel list");
    pick("Level 2: 1.3");
    expect(numbers(editor)).toEqual(["I)", "1.3", "II)"]);
  });

  it("refuses a level whose number has no place, and shows it", () => {
    const editor = editorOf("one");
    run(editor, setMultilevelList(MULTILEVEL_LIBRARY[1] ?? []));
    ribbon(editor);
    run(editor, openDialog("multilevelList"));
    fireEvent.click(field("Level 3"));
    type("Format of the number", "[1]");
    fireEvent.click(field("Level 1"));
    press("OK");
    expect(screen.getByRole("alert").textContent).toContain("[1]");
    expect(field("Level 3").checked).toBe(true);
  });

  it("sets where a list starts, and its indents, from the right-click menu", () => {
    const editor = editorOf("one", "two", "three");
    select(editor, 0, 2);
    run(editor, setListLook(NUMBER_LIBRARY[0] as (typeof NUMBER_LIBRARY)[number]));
    select(editor, 1);
    ribbon(editor);
    const menu = (name: string) => {
      const shown = render(
        <FoliContextMenu editor={editor} at={{ x: 0, y: 0 }} onClose={() => {}} />,
      );
      const item = shown.queryByRole("menuitem", { name });
      if (item) act(() => item.click());
      shown.unmount();
      return item !== null;
    };
    expect(menu("Restart at 1")).toBe(true);
    expect(numbers(editor)).toEqual(["1.", "1.", "2."]);
    expect(menu("Restart at 1")).toBe(false);
    expect(menu("Continue numbering")).toBe(true);
    expect(numbers(editor)).toEqual(["1.", "2.", "3."]);
    expect(menu("Set numbering value…")).toBe(true);
    type("Set value to", "7");
    press("OK");
    expect(numbers(editor)).toEqual(["1.", "7.", "8."]);
    expect(menu("Adjust list indents…")).toBe(true);
    type("Number position", '0.5"');
    type("Text indent", '1"');
    fireEvent.change(field("Follow number with"), { target: { value: "space" } });
    press("OK");
    expect(listAt(editor.state)?.levels[0]).toMatchObject({
      suffix: "space",
      paragraph: { indent: { left: 1440, hanging: 720 } },
    });
    // Out of a list, none of the four.
    run(editor, removeList);
    const four = ["listIndents", "restartNumbering", "continueNumbering", "numberingValue"];
    const shown = defaultContextMenuItems.filter((i) => four.includes(i.key));
    expect(shown.map((i) => i.enabled?.(editor.state))).toEqual([false, false, false, false]);
  });

  it("speaks the app's language", () => {
    const editor = editorOf("one");
    render(
      <FoliToolbar editor={editor} tabs={wordRibbonTabs} messages={es.messages} label="Tools" />,
    );
    press("Lista multinivel");
    entry("Definir nueva lista multinivel…");
    expect(screen.getByRole("dialog", { name: "Definir nueva lista multinivel" })).toBeTruthy();
    expect(field("Vincular nivel al estilo").textContent).toContain("Título 1");
  });
});
