// @vitest-environment jsdom
/** The search for a command (52.1). */
import {
  createEditor,
  type Editor,
  type FoliDocument,
  insertTable,
  type NodeJSON,
} from "@folijs/core";
import { act, cleanup, fireEvent, render, screen, waitFor, within } from "@testing-library/react";
import { createRef } from "react";
import { afterEach, describe, expect, it, vi } from "vitest";
import { findCommands } from "./FoliCommandSearch.js";
import { commandsOf } from "./FoliToolbar.js";
import { FoliEditor, type FoliEditorHandle, FoliToolbar, wordRibbonTabs } from "./index.js";
import { es } from "./locales/es.js";

afterEach(cleanup);

const p = (value: string): NodeJSON => ({
  type: "paragraph",
  content: [{ type: "text", text: value }],
});
const word = (...content: NodeJSON[]): FoliDocument => ({
  schemaVersion: 5,
  section: {},
  defaults: {},
  styles: [{ id: "Normal", type: "paragraph", name: "Normal", isDefault: true }],
  numbering: { abstracts: [], instances: [] },
  comments: [],
  content: { type: "doc", content },
});
function open(props: Partial<React.ComponentProps<typeof FoliEditor>> = {}): Editor {
  const ref = createRef<FoliEditorHandle>();
  render(
    <FoliEditor
      ref={ref}
      initialContent={word(p("One two"), p("Three"))}
      toolbar={wordRibbonTabs}
      titleBar={{ name: "Offer.docx" }}
      {...props}
    />,
  );
  return (ref.current as FoliEditorHandle).editor;
}
const content = () => document.querySelector(".foli-content") as HTMLElement;
const box = () => screen.getByRole<HTMLInputElement>("combobox", { name: "Search for a command" });
const altQ = () => {
  const target = document.activeElement as HTMLElement;
  fireEvent.keyDown(target, { key: "q", code: "KeyQ", altKey: true });
};
const type = (text: string) => fireEvent.change(box(), { target: { value: text } });
const key = (name: string) => fireEvent.keyDown(box(), { key: name });
const answers = () =>
  screen
    .queryAllByRole("option")
    .filter((option) => option.closest(".foli-search"))
    .map((option) => option.textContent);
const active = () =>
  document.getElementById(box().getAttribute("aria-activedescendant") ?? "")?.textContent;

describe("the search for a command (52.1)", () => {
  it("turns the page: Alt+Q, landscape, Enter; the document keeps the focus", () => {
    const editor = open();
    act(() => content().focus());
    altQ();
    expect(document.activeElement).toBe(box());
    type("landscape");
    expect(active()).toContain("Layout › Page Setup › Orientation");
    key("Enter");
    const { pageSize } = editor.getDocument().section;
    expect((pageSize?.width ?? 0) > (pageSize?.height ?? 0)).toBe(true);
    expect(document.activeElement).toBe(content());
    expect(answers()).toEqual([]);
    expect(box().value).toBe("");
    // The ribbon stayed where it was.
    expect(screen.getByRole("tab", { name: "Home" }).getAttribute("aria-selected")).toBe("true");
  });

  it("shows the last used first, with the state and the key of each", () => {
    const editor = open();
    act(() => editor.select(1, 4));
    act(() => box().focus());
    expect(answers()).toEqual([]);
    type("bold");
    expect(answers()[0]).toBe("Bold Home › Font Ctrl+B");
    key("Enter");
    act(() => box().focus());
    type("italic");
    key("Enter");
    act(() => box().focus());
    expect(answers()).toEqual(["Italic Home › Font Ctrl+I", "Bold Home › Font Ctrl+B"]);
    expect(screen.getByRole("option", { name: /^Bold/ }).getAttribute("aria-checked")).toBe("true");
    key("ArrowDown");
    key("Enter");
    expect(JSON.stringify(editor.getDocument().content)).not.toContain("bold");
    key("Escape");
  });

  it("says what does not apply now, and does not do it", () => {
    const editor = open();
    act(() => box().focus());
    type("insert row above");
    expect(active()).toContain("Not available now");
    const { doc } = editor.state;
    key("Enter");
    expect(editor.state.doc).toBe(doc);
    expect(document.activeElement).toBe(box());
    // It applies once the selection is in a table, the search still open.
    act(() => {
      editor.run(insertTable(2, 2));
    });
    expect(active()).not.toContain("Not available now");
    key("Enter");
    expect(editor.state.doc.content.content.some((n) => n.childCount === 3)).toBe(true);
  });

  it("opens a dialog as its button does, the focus back in the document after", () => {
    open();
    act(() => box().focus());
    type("page setup");
    key("Enter");
    const dialog = screen.getByRole("dialog", { name: /Page Setup/i });
    fireEvent.keyDown(within(dialog).getAllByRole("button")[0] as HTMLElement, { key: "Escape" });
    expect(document.activeElement).toBe(content());
  });

  it("shows a menu or a box of another tab in its place", async () => {
    open();
    act(() => box().focus());
    type("page color");
    key("Enter");
    await waitFor(() =>
      expect(screen.getByRole("tab", { name: "Design" }).getAttribute("aria-selected")).toBe(
        "true",
      ),
    );
    await waitFor(() => screen.getByRole("menu", { name: "Page color" }));
  });

  it("finds the words in the document as its last answer", async () => {
    open();
    act(() => box().focus());
    type("Three");
    key("ArrowUp");
    expect(active()).toBe("Find “Three” in the document");
    key("Enter");
    const find = await screen.findByLabelText<HTMLInputElement>("Find what");
    expect(find.value).toBe("Three");
  });

  it("has the app's own items, in the language shown", () => {
    const command = vi.fn(() => true);
    open({
      locale: es,
      toolbar: [
        ...wordRibbonTabs,
        {
          key: "own",
          label: "Mine",
          items: [[{ key: "sign", label: "Sign contract", command, enabled: () => true }]],
        },
      ],
    });
    const input = screen.getByRole("combobox", { name: es.messages["Search for a command"] });
    act(() => input.focus());
    fireEvent.change(input, { target: { value: "sign contract" } });
    expect(answers()[0]).toBe("Sign contract Mine ");
    fireEvent.keyDown(input, { key: "Enter" });
    expect(command).toHaveBeenCalled();
    act(() => input.focus());
    fireEvent.change(input, { target: { value: "orientacion" } });
    expect(answers()[0]).toContain(es.messages.Orientation);
  });

  it("offers nothing that changes the text to who only comments", () => {
    open({ commentOnly: true });
    act(() => box().focus());
    type("bold");
    expect(active()).toContain("Not available now");
  });

  it("goes to the box of the editor that has the focus", () => {
    render(
      <>
        <div data-testid="a">
          <FoliEditor titleBar toolbar={wordRibbonTabs} />
        </div>
        <div data-testid="b">
          <FoliEditor titleBar toolbar={wordRibbonTabs} />
        </div>
      </>,
    );
    const second = screen.getByTestId("b");
    act(() => (second.querySelector(".foli-content") as HTMLElement).focus());
    altQ();
    expect(second.contains(document.activeElement)).toBe(true);
    expect((document.activeElement as HTMLElement).className).toBe("foli-search-box");
  });

  it("reads the toolbar only once it opens", () => {
    const actions = vi.fn(() => []);
    const editor = open({
      toolbar: [
        { key: "t", label: "T", items: [[{ key: "m", label: "M", actions, enabled: () => true }]] },
      ],
    });
    const before = actions.mock.calls.length;
    act(() => {
      editor.commands.insertText("x");
    });
    // As often as the toolbar itself asks.
    const plain = actions.mock.calls.length - before;
    act(() => box().focus());
    expect(actions.mock.calls.length).toBeGreaterThan(before + plain);
  });

  it("has every item of the ribbon and every entry of its menus, each once", () => {
    const editor = createEditor({ document: word(p("One")) });
    render(
      <FoliToolbar
        editor={editor}
        tabs={wordRibbonTabs}
        comments
        compare={{ open: async () => null, show: () => {} }}
      />,
    );
    const all = commandsOf(editor);
    const keys = all.map((command) => command.key);
    expect(new Set(keys).size).toBe(keys.length);
    for (const wanted of ["bold", "orientation/landscape", "size/12", "paste/pasteSpecial", "find"])
      expect(keys).toContain(wanted);
    expect(all.every((command) => command.label.trim() !== "")).toBe(true);
    // Each can say whether it applies.
    for (const command of all) expect(typeof command.enabled()).toBe("boolean");
  });
});

describe("findCommands", () => {
  const command = (key: string, label: string, ...where: string[]) => ({ key, label, where });
  const commands = [
    command("a", "Delete table", "Table Layout", "Delete"),
    command("b", "Table", "Insert"),
    command("c", "Insert table of contents", "References"),
    command("d", "Suitable", "Home"),
    command("e", "Delete rows", "Table Layout", "Delete"),
  ];
  const keys = (query: string, recent: string[] = []) =>
    findCommands(commands, query, recent).map((c) => c.key);

  it("ranks the whole name, its start, a word's, inside it, then where it is", () => {
    expect(keys("table")).toEqual(["b", "a", "c", "d", "e"]);
    expect(keys("table del")).toEqual(["a", "e"]);
    expect(keys("TÁBLE")[0]).toBe("b");
    expect(keys("zzz")).toEqual([]);
  });

  it("puts the last used first among equals, and alone with nothing typed", () => {
    expect(keys("delete", ["e"])).toEqual(["e", "a"]);
    expect(keys("", ["c", "a"])).toEqual(["c", "a"]);
    expect(keys("")).toEqual([]);
  });
});
