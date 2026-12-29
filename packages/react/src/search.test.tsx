// @vitest-environment jsdom
/** The search for a command (52.1). */
import {
  createEditor,
  type Editor,
  type FoliDocument,
  insertShape,
  insertTable,
  type NodeJSON,
  wordKeymap,
} from "@folijs/core";
import { act, cleanup, fireEvent, render, screen, waitFor, within } from "@testing-library/react";
import { createRef } from "react";
import { afterEach, describe, expect, it, vi } from "vitest";
import { findCommands } from "./FoliCommandSearch.js";
import { commandsOf } from "./FoliToolbar.js";
import {
  FoliEditor,
  type FoliEditorHandle,
  FoliMiniToolbar,
  FoliToolbar,
  toolbarItems,
  wordRibbonTabs,
} from "./index.js";
import { es } from "./locales/es.js";
import { SHORTCUTS } from "./ShortcutsDialog.js";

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

  it("says so of what a document only read does not allow, and as that changes under it", () => {
    const content = word(p("One two"));
    const of = (more: object) => (
      <FoliEditor
        initialContent={content}
        toolbar={wordRibbonTabs}
        titleBar={{ name: "Offer.docx" }}
        {...more}
      />
    );
    const { rerender } = render(of({ readOnly: true }));
    act(() => box().focus());
    type("bold");
    expect(active()).toMatch(/^Bold.*Not available now/);
    rerender(of({}));
    expect(active()).not.toContain("Not available now");
    rerender(of({ commentOnly: true }));
    expect(active()).toContain("Not available now");
  });

  it("knows a tab that came while it was open", () => {
    const editor = open();
    act(() => box().focus());
    type("distribute rows");
    expect(active()).toContain("Not available now");
    act(() => {
      editor.run(insertTable(2, 2));
    });
    expect(active()).not.toContain("Not available now");
  });

  it("shows the key of what has one, in the words of the ribbon", () => {
    const editor = open({ plugins: [wordKeymap()] });
    act(() => editor.select(1, 4));
    act(() => box().focus());
    const keyOf = (name: string) => {
      type(name);
      return document.querySelector(".foli-search-option kbd")?.textContent;
    };
    expect(keyOf("increase font size")).toBe("Ctrl+Shift+>");
    expect(keyOf("decrease font size")).toBe("Ctrl+Shift+<");
    expect(keyOf("link")).toBe("Ctrl+K");
    expect(keyOf("go to…")).toBe("Ctrl+G");
    expect(keyOf("font settings")).toBe("Ctrl+D");
    expect(keyOf("paste special")).toBe("Ctrl+Alt+V");
    expect(keyOf("keep text only")).toBe("Ctrl+Shift+V");
    expect(keyOf("clear all formatting")).toBeUndefined();
    // Every command the help names is one of the toolbar's.
    const known = new Set(commandsOf(editor).map((c) => c.key.split("/").at(-1)));
    const named = SHORTCUTS.flatMap((s) => s.items.flatMap((i) => i.command ?? []));
    expect(named.filter((command) => !known.has(command))).toEqual([]);
  });

  it("with a title bar alone has what is on it, not the menu that arranges it", () => {
    const editor = open({ toolbar: false });
    act(() => box().focus());
    type("track changes");
    expect(answers()).toEqual(["Find “track changes” in the document"]);
    type("undo");
    expect(answers()[0]).toMatch(/^Undo/);
    expect(commandsOf(editor).some((c) => c.key.startsWith("quickAccessMenu"))).toBe(false);
  });

  it("leaves the Enter that ends a composition alone, Safari's too", () => {
    const editor = open();
    act(() => editor.select(1, 4));
    act(() => box().focus());
    type("bold");
    fireEvent.keyDown(box(), { key: "Enter", keyCode: 229 });
    expect(JSON.stringify(editor.getDocument().content)).not.toContain("bold");
    expect(document.activeElement).toBe(box());
  });

  it("opens by the key's place on a Cyrillic layout, and not by another layout's Q key", () => {
    open();
    act(() => content().focus());
    fireEvent.keyDown(content(), { key: "a", code: "KeyQ", altKey: true });
    expect(document.activeElement).toBe(content());
    fireEvent.keyDown(content(), { key: "й", code: "KeyQ", altKey: true });
    expect(document.activeElement).toBe(box());
  });

  it("finds an app's items without a label, or with one letter", () => {
    open({
      toolbar: [
        {
          key: "own",
          label: "Mine",
          items: [
            [
              { key: "nameless", command: () => true, enabled: () => true } as never,
              {
                key: "sizes",
                label: "Shirt",
                enabled: () => true,
                actions: [{ key: "s", label: "S", command: () => true }],
              },
            ],
          ],
        },
      ],
    });
    act(() => box().focus());
    type("nameless");
    expect(answers()[0]).toContain("nameless");
    type("s");
    expect(answers()[0]).toContain("S Mine › Shirt");
  });

  it("has every command of an app's items, whatever their keys, and Foli's keys on none", () => {
    const ran: string[] = [];
    const does = (name: string) => (_state: unknown, dispatch: unknown) => {
      if (dispatch) ran.push(name);
      return true;
    };
    const always = () => true;
    const button = (key: string, label: string) => ({
      key,
      label,
      enabled: always,
      command: does(label),
    });
    const people = (key: string, label: string) => ({
      key,
      label,
      enabled: always,
      actions: [{ key: "address", label: "Address", command: does(`${label}'s address`) }],
    });
    const stamp = button("stamp", "Stamp it");
    const more = {
      label: "More links",
      actions: [{ key: "find", label: "Find a link", command: does("Find a link") }],
    };
    const editor = open({
      toolbar: [
        {
          key: "own",
          label: "Mine",
          items: [
            [people("sender", "Sender"), people("client", "Client"), stamp],
            [button("find", "Find a client"), button("replace", "Replace the client")],
            [button("link", "Share with client"), button("sign", "Sign here")],
            [
              {
                key: "look",
                label: "Look",
                select: {
                  options: () => [{ value: "bold", label: "Daring" }],
                  value: () => null,
                  pick: () => does("Daring"),
                },
              },
            ],
          ],
        },
        { key: "two", label: "Other", items: [[stamp, button("sign", "Countersign")]] },
        {
          key: "foli",
          label: "Foli's",
          items: [
            [
              { ...toolbarItems.bold, label: "Strong" },
              { ...toolbarItems.italic, command: does("Italic") },
              { ...toolbarItems.link, menu: more },
            ],
          ],
        },
      ],
    });
    const shown = (query: string) => {
      act(() => box().focus());
      type(query);
      return answers().filter((answer) => !answer?.startsWith("Find “"));
    };
    expect(shown("address")).toEqual(["Address Mine › Sender ", "Address Mine › Client "]);
    key("ArrowDown");
    key("Enter");
    expect(ran).toEqual(["Client's address"]);
    // The same item in two tabs is one; two with the same key are two.
    expect(shown("stamp")).toHaveLength(1);
    expect(shown("sign").map((answer) => answer?.split(" ")[0])).toEqual(["Sign", "Countersign"]);
    const keyOf = (query: string) => {
      expect(shown(query)).toHaveLength(1);
      return document.querySelector(".foli-search-option kbd")?.textContent;
    };
    expect(keyOf("find a client")).toBeUndefined();
    expect(keyOf("replace the client")).toBeUndefined();
    expect(keyOf("share with")).toBeUndefined();
    expect(keyOf("daring")).toBeUndefined();
    expect(keyOf("find a link")).toBeUndefined();
    // Foli's under another name has its key; one that does something else has not.
    expect(keyOf("strong")).toBe("Ctrl+B");
    expect(keyOf("italic")).toBeUndefined();
    expect(commandsOf(editor).find((c) => c.label === "Link")?.foli).toBe("link");
    // The last used: that one, not its namesake.
    type("");
    expect(answers()).toEqual(["Address Mine › Client "]);
  });

  it("with a title bar alone goes on when a picture is selected, or a mini toolbar comes", async () => {
    const editor = open({ toolbar: false });
    act(() => {
      editor.run(insertShape("rect"));
    });
    render(<FoliMiniToolbar editor={editor} at={{ x: 5, y: 5 }} onClose={() => {}} />);
    await waitFor(() => screen.getByRole("toolbar", { name: "Mini toolbar" }));
    await waitFor(() => screen.getByRole("toolbar", { name: "Layout Options" }));
    act(() => box().focus());
    type("undo");
    expect(answers()[0]).toMatch(/^Undo/);
    type("wrap text");
    expect(document.querySelector(".foli-search-list [aria-disabled]")).toBeNull();
    expect(answers()).toEqual(["Find “wrap text” in the document"]);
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
    // Every button shown on every tab is among them, by its name.
    const names = new Set(all.flatMap(({ label, text = label }) => [label, text]));
    for (const tab of screen.getAllByRole("tab")) {
      fireEvent.click(tab);
      const panel = screen.getByRole("tabpanel");
      const shown = within(panel).queryAllByRole("button");
      expect(shown.length).toBeGreaterThan(0);
      const missing = shown
        // The arrows of a button in two are found by their menus' entries.
        .filter((button) => !/-menu(\s|$)/.test(button.className))
        .map((button) => button.getAttribute("aria-label") ?? button.textContent ?? "")
        .filter((name) => !names.has(name));
      expect({ tab: tab.textContent, missing }).toEqual({ tab: tab.textContent, missing: [] });
    }
    for (const wanted of ["orientation/landscape", "size/12", "paste/pasteSpecial"])
      expect(keys).toContain(wanted);
    // Of the same deed in two menus, one.
    const deeds = all.map(({ key, label }) => `${key.split("/").at(-1)} ${label.replace("…", "")}`);
    expect(deeds.filter((deed, i) => deeds.indexOf(deed) !== i)).toEqual([]);
    expect(all.every((command) => command.label.trim() !== "")).toBe(true);
    // Each can say whether it applies.
    for (const command of all) expect(typeof command.enabled()).toBe("boolean");
  });
});

describe("findCommands", () => {
  const command = (key: string, label: string, ...where: string[]) => ({ id: key, label, where });
  const commands = [
    command("a", "Delete table", "Table Layout", "Delete"),
    command("b", "Table", "Insert"),
    command("c", "Insert table of contents", "References"),
    command("d", "Suitable", "Home"),
    command("e", "Delete rows", "Table Layout", "Delete"),
  ];
  const keys = (query: string, recent: string[] = []) =>
    findCommands(commands, query, recent).map((c) => c.id);

  it("ranks the whole name, its start, a word's, inside it, then where it is", () => {
    expect(keys("table")).toEqual(["b", "a", "c", "d", "e"]);
    expect(keys("table del")).toEqual(["a", "e"]);
    expect(keys("TÁBLE")[0]).toBe("b");
    expect(keys("zzz")).toEqual([]);
    // Whatever the browser's language makes of a capital I (Turkish: a dotless one).
    const lower = vi.spyOn(String.prototype, "toLocaleLowerCase").mockImplementation(function (
      this: string,
    ) {
      return this.replace(/I/g, "ı").toLowerCase();
    });
    expect(findCommands([command("i", "Italic")], "italic", [])).toHaveLength(1);
    lower.mockRestore();
  });

  it("puts the last used first among equals, and alone with nothing typed", () => {
    expect(keys("delete", ["e"])).toEqual(["e", "a"]);
    expect(keys("", ["c", "a"])).toEqual(["c", "a"]);
    expect(keys("")).toEqual([]);
  });
});
