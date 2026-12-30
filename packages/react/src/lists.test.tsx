// @vitest-environment jsdom
import {
  changeList,
  createEditor,
  documentLists,
  type Editor,
  type FoliDocument,
  listAt,
  MULTILEVEL_LIBRARY,
  type NodeJSON,
  NUMBER_LIBRARY,
  type NumberingLevelJSON,
  openDialog,
  removeList,
  restartNumbering,
  selectNumbers,
  setListLook,
  setMultilevelList,
  setTheme,
  THEMES,
  toggleList,
} from "@folijs/core";
import { wordContext } from "@folijs/core/internal";
import { act, cleanup, fireEvent, render, screen, within } from "@testing-library/react";
import { afterEach, describe, expect, it, vi } from "vitest";
import {
  defaultContextMenuItems,
  FoliCanvas,
  FoliContextMenu,
  FoliToolbar,
  wordRibbonTabs,
} from "./index.js";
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

const CHANGED = "The list has changed since. Close this and open it again.";
const plain = NUMBER_LIBRARY[0] as (typeof NUMBER_LIBRARY)[number];

describe("the list menus (51.1, 51.4)", () => {
  it("checks what all of the selection is, and None where nothing is in a list", () => {
    const editor = editorOf("a", "b", "c", "d");
    select(editor, 1, 2);
    run(editor, setListLook(plain));
    ribbon(editor);
    const checked = () => {
      open("Numbered list");
      const names = screen
        .queryAllByRole("menuitemradio", { checked: true })
        .map((el) => el.getAttribute("aria-label"));
      const none = tile("None").getAttribute("aria-disabled");
      fireEvent.keyDown(tile("None"), { key: "Escape" });
      return [names, none];
    };
    select(editor, 1, 2);
    expect(checked()).toEqual([["1. 2. 3.", "1. 2. 3.", "Level 1: 1."], null]);
    select(editor, 3);
    expect(checked()).toEqual([["None"], "true"]);
    // Plain text first, then items: neither all of it.
    select(editor, 0, 2);
    expect(checked()).toEqual([[], null]);
    open("Numbered list");
    pick("None");
    expect(numbers(editor)).toEqual(["", "", "", ""]);
  });

  it("draws a number in the theme's color", () => {
    const editor = editorOf("a");
    run(editor, setTheme(THEMES[2] as (typeof THEMES)[number]));
    select(editor, 0);
    const color = { type: "color", attrs: { value: "000000", themeColor: "accent1" } };
    run(editor, setListLook({ ...plain, run: [color] }));
    ribbon(editor);
    open("Numbered list");
    const heading = screen.getByRole("menu").querySelectorAll<HTMLElement>("[style*=color]");
    // The document's own format and the level's tile: Clay's first accent.
    expect(new Set([...heading].map((one) => one.style.color))).toEqual(
      new Set(["rgb(168, 80, 46)"]),
    );
  });

  it("moves over the tiles as they stand, also from right to left", () => {
    const editor = editorOf("a");
    const { container } = ribbon(editor);
    const names = () => document.activeElement?.getAttribute("aria-label");
    open("Numbered list");
    fireEvent.keyDown(tile("None"), { key: "ArrowRight" });
    expect(names()).toBe("1. 2. 3.");
    fireEvent.keyDown(tile("1. 2. 3."), { key: "Escape" });
    container.dir = "rtl";
    open("Numbered list");
    fireEvent.keyDown(tile("None"), { key: "ArrowLeft" });
    expect(names()).toBe("1. 2. 3.");
    fireEvent.keyDown(tile("1. 2. 3."), { key: "ArrowRight" });
    expect(names()).toBe("None");
  });

  it("shows some of very many lists, the selection's own among them", () => {
    const count = 400;
    const document = word(
      ...Array.from({ length: count }, (_, i) => ({
        ...p(`${i}`),
        attrs: { numbering: { id: i + 1, level: 0 } },
      })),
    );
    document.numbering = {
      abstracts: Array.from({ length: count }, (_, id) => ({
        id,
        levels: Array.from({ length: 9 }, (_, level) => ({
          ...{ level, start: 1, format: "decimal" },
          text: level ? `${id}-%1.%${level + 1}` : "%1.",
        })),
      })),
      instances: Array.from({ length: count }, (_, i) => ({ id: i + 1, abstract: i })),
    };
    const editor = createEditor({ document });
    // Each level is read some times, not once for every other list: 80,000 pairs of them.
    const { resolver } = wordContext(editor.state) as NonNullable<ReturnType<typeof wordContext>>;
    const list = resolver.list.bind(resolver);
    let reads = 0;
    const counted = (level: NumberingLevelJSON) =>
      new Proxy(level, {
        get: (own, key) => {
          if (key === "text") reads++;
          return Reflect.get(own, key);
        },
      });
    const listed = vi.spyOn(resolver, "list").mockImplementation((id) => {
      const found = list(id);
      return found && { ...found, levels: found.levels.map(counted) };
    });
    expect(documentLists(editor.state).multilevel).toHaveLength(count);
    expect(reads).toBeGreaterThan(count * 8);
    expect(reads).toBeLessThan(count * 9 * 10);
    listed.mockRestore();
    // The last of them is the caret's: it is there all the same, first and checked.
    select(editor, count - 1);
    ribbon(editor);
    open("Multilevel list");
    const group = screen.getByRole("group", { name: "Lists in this document" });
    const tiles = within(group).getAllByRole("menuitemradio");
    expect(tiles).toHaveLength(24);
    expect(tiles.map((e) => e.getAttribute("aria-checked"))).toEqual([
      "true",
      ...Array.from({ length: 23 }, () => "false"),
    ]);
  });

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
    expect(numbers(editor)).toEqual([""]);
    expect(screen.getByRole("alert").textContent).toBe(CHANGED);
  });

  /** The five dialogs, each with a change made in it. */
  const DIALOGS = [
    ["bullet", () => fireEvent.click(field("★"))],
    ["numberFormat", () => type("Number format", "Q[1])")],
    ["multilevelList", () => type("Format of the number", "Q[1])")],
    ["listIndents", () => type("Text indent", '2"')],
    ["numberingValue", () => type("Set value to", "9")],
  ] as const;
  const inList = (editor: Editor) => {
    select(editor, 0, 2);
    run(editor, setListLook(plain));
  };
  it.each(DIALOGS)("%s does nothing to a list its paragraph is no longer in", (name, change) => {
    for (const [leave, id] of [
      [removeList, undefined],
      // Another list, of the same look: from its own start.
      [restartNumbering(5), 2],
    ] as const) {
      const editor = editorOf("a", "b", "mine");
      inList(editor);
      select(editor, 2);
      const shown = ribbon(editor);
      run(editor, openDialog(name));
      change();
      run(editor, leave);
      expect(listAt(editor.state)?.id).toBe(id);
      const before = editor.getDocument();
      press("OK");
      expect(editor.getDocument()).toEqual(before);
      expect(screen.getByRole("alert").textContent).toBe(CHANGED);
      shown.unmount();
    }
  });
  it.each(DIALOGS.slice(0, 3))(
    "%s does nothing to a list its paragraph joined since",
    (name, change) => {
      const editor = editorOf("a", "b", "mine");
      inList(editor);
      select(editor, 2);
      run(editor, removeList);
      ribbon(editor);
      run(editor, openDialog(name));
      change();
      act(() => void editor.commands.undo());
      expect(numbers(editor)).toEqual(["1.", "2.", "3."]);
      press("OK");
      expect(numbers(editor)).toEqual(["1.", "2.", "3."]);
      expect(screen.getByRole("alert").textContent).toBe(CHANGED);
    },
  );
  it("a bullet for a numbered item is not one for all, once someone made them bullets", () => {
    const editor = editorOf("a", "b", "mine");
    inList(editor);
    select(editor, 2);
    ribbon(editor);
    run(editor, openDialog("bullet"));
    fireEvent.click(field("★"));
    const first = listAt(editor.state)?.levels[0] as NumberingLevelJSON;
    run(editor, changeList([{ ...first, format: "bullet", text: "–" }]));
    press("OK");
    expect(numbers(editor)).toEqual(["–", "–", "–"]);
    expect(screen.getByRole("alert").textContent).toBe(CHANGED);
  });
  it.each(DIALOGS)("%s closes when another editor takes the place of its own", (name) => {
    const [editor, other] = [editorOf("a", "b", "c"), editorOf("a", "b", "c")];
    inList(editor);
    inList(other);
    const shown = ribbon(editor);
    run(editor, openDialog(name));
    expect(screen.queryByRole("dialog")).not.toBeNull();
    shown.rerender(<FoliToolbar editor={other} tabs={wordRibbonTabs} label="Tools" units="in" />);
    expect(screen.queryByRole("dialog")).toBeNull();
  });
  it("Set Numbering Value writes nothing when nothing was changed in it", () => {
    const editor = editorOf("a", "b", "c");
    inList(editor);
    select(editor, 2);
    run(editor, restartNumbering(5));
    ribbon(editor);
    run(editor, openDialog("numberingValue"));
    // Someone puts an item before it, in its list.
    act(() => {
      const { state } = editor;
      let at = 0;
      state.doc.forEach((node, pos) => {
        if (node.textContent === "c") at = pos;
      });
      const node = state.doc.resolve(at).nodeAfter;
      if (node) editor.dispatch(state.tr.insert(at, node));
    });
    expect(numbers(editor)).toEqual(["1.", "2.", "5.", "6."]);
    press("OK");
    expect(numbers(editor)).toEqual(["1.", "2.", "5.", "6."]);
  });

  it("asks nothing of what a file has and nobody changed", () => {
    const levels = Array.from({ length: 9 }, (_, level) => ({
      ...{ level, start: 1, format: "decimal", text: level === 3 ? "" : `%${level + 1}.` },
    }));
    const file = (format: string, text: string): Editor =>
      createEditor({
        document: {
          ...word({ ...p("one"), attrs: { numbering: { id: 1, level: 0 } } }),
          numbering: {
            abstracts: [
              { id: 0, levels: [{ ...levels[0], level: 0, format, text }, ...levels.slice(1)] },
            ],
            instances: [{ id: 1, abstract: 0 }],
          },
        },
      });
    const right = (editor: Editor) => {
      fireEvent.change(field("Alignment"), { target: { value: "right" } });
      press("OK");
      expect(screen.queryByRole("alert")).toBeNull();
      expect(listAt(editor.state)?.levels[0]?.justification).toBe("right");
      cleanup();
    };
    for (const [format, text, dialog] of [
      ["decimal", "%1.", "multilevelList"],
      ["decimal", "Annex", "numberFormat"],
      ["bullet", "->", "bullet"],
      ["bullet", "", "bullet"],
    ] as const) {
      const editor = file(format, text);
      ribbon(editor);
      run(editor, openDialog(dialog));
      right(editor);
      expect(listAt(editor.state)?.levels[0]?.text).toBe(text);
    }
    // One character with its variation selector is one.
    const editor = file("bullet", "•");
    ribbon(editor);
    run(editor, openDialog("bullet"));
    type("Other character", "✔\ufe0f");
    press("OK");
    expect(numbers(editor)).toEqual(["✔\ufe0f"]);
  });

  it("a level without a number says so, and gets one with a number style", () => {
    const editor = editorOf("one");
    run(editor, setListLook(plain));
    const first = listAt(editor.state)?.levels[0] as NumberingLevelJSON;
    run(editor, changeList([{ ...first, format: "none", text: "" }]));
    ribbon(editor);
    run(editor, openDialog("numberFormat"));
    expect(field("Number style").value).toBe("none");
    expect(field("Number format").disabled).toBe(true);
    fireEvent.change(field("Number style"), { target: { value: "upperLetter" } });
    expect(field("Number format").value).toBe("[1].");
    press("OK");
    expect(numbers(editor)).toEqual(["A."]);
  });

  it("gives the focus back to Font… when that dialog closes", async () => {
    for (const name of ["bullet", "numberFormat", "multilevelList"] as const) {
      const editor = editorOf("one");
      ribbon(editor);
      run(editor, openDialog(name));
      press("Font…");
      press("Close");
      await act(() => new Promise((done) => requestAnimationFrame(() => done(undefined))));
      expect(document.activeElement?.textContent).toBe("Font…");
      cleanup();
    }
  });

  it("leaves out what no file can hold from what is typed", () => {
    const editor = editorOf("one");
    ribbon(editor);
    run(editor, openDialog("numberFormat"));
    type("Number format", "\u0001[1])\ud800");
    press("OK");
    expect(numbers(editor)).toEqual(["1)"]);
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

  it("the document announces that the numbers are selected", () => {
    const editor = editorOf("one", "two");
    run(editor, toggleList("orderedList"));
    render(<FoliCanvas editor={editor} />);
    const said = () => screen.getByRole("status").textContent;
    expect(said()).toBe("");
    act(() => {
      editor.run(selectNumbers);
    });
    expect(said()).toBe("Numbers or bullets of level 1 selected");
    act(() => {
      editor.handleKey("Escape");
    });
    expect(said()).toBe("");
  });

  it("announces another list's numbers too, though the words are the same", () => {
    const editor = editorOf("one", "two");
    select(editor, 0, 1);
    run(editor, toggleList("orderedList"));
    select(editor, 1);
    run(editor, restartNumbering(5));
    render(<FoliCanvas editor={editor} />);
    // At once, as a press does: there is no moment without the words between the two.
    const on = (n: number) => {
      act(() => {
        select(editor, n);
        editor.run(selectNumbers);
      });
      return screen.getByRole("status").firstChild;
    };
    const first = on(0);
    expect(first?.textContent).toBe("Numbers or bullets of level 1 selected");
    // Words put in anew are read; the same ones left there are not.
    const added: Node[] = [];
    const seen = new MutationObserver(() => {});
    seen.observe(screen.getByRole("status"), { childList: true });
    const second = on(1);
    for (const { addedNodes } of seen.takeRecords()) added.push(...addedNodes);
    expect(second?.textContent).toBe(first?.textContent);
    expect(added).toContain(second);
  });

  it("says which style's paragraphs lose their number, before OK", () => {
    const editor = editorOf("one");
    run(editor, setMultilevelList(MULTILEVEL_LIBRARY[3] as NumberingLevelJSON[]));
    ribbon(editor);
    open("Multilevel list");
    entry("Define new multilevel list…");
    const said = () => screen.queryByText(/no longer numbered/)?.textContent;
    const link = (id: string) =>
      fireEvent.change(field("Link level to style"), { target: { value: id } });
    expect(said()).toBeUndefined();
    link("");
    const lost = "Text in Heading 1 is no longer numbered, in headers and footers too.";
    expect(said()).toBe(lost);
    link("Heading1");
    expect(said()).toBeUndefined();
    // To another level: still numbered.
    fireEvent.click(screen.getByRole("radio", { name: "Level 2" }));
    link("Heading1");
    expect(said()).toBe(lost.replace("Heading 1", "Heading 2"));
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
