// @vitest-environment jsdom
import {
  addComment,
  createEditor,
  type Editor,
  type FoliDocument,
  insertTable,
  type NodeJSON,
  parseDocument,
} from "@folijs/core";
import { act, cleanup, fireEvent, render, screen, waitFor, within } from "@testing-library/react";
import { afterEach, describe, expect, it, vi } from "vitest";
import {
  FoliEditor,
  FoliNavigation,
  FoliToolbar,
  type ToolbarCompare,
  type ToolbarItem,
  toolbarItems as t,
  toolbarIcons,
  wordRibbonTabs,
} from "./index.js";

afterEach(() => {
  cleanup();
  vi.unstubAllGlobals();
  Reflect.deleteProperty(navigator, "clipboard");
  Reflect.deleteProperty(document, "execCommand");
});

const p = (text: string): NodeJSON => ({
  type: "paragraph",
  ...(text ? { content: [{ type: "text", text }] } : {}),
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
const hello = () => word(p("Hello world"), p("Second"));
const button = (name: string | RegExp) => screen.getByRole("button", { name });
const press = (name: string | RegExp) => fireEvent.click(button(name), { detail: 1 });
const pick = (name: string) =>
  fireEvent.click(screen.getByRole("menuitem", { name }), { detail: 1 });
const off = (name: string) => button(name).getAttribute("aria-disabled") === "true";

/** A view as far as Paste, Cut and Copy ask for one. */
const viewOf = (editor: Editor) => {
  const view = { open: null, focus: vi.fn(), close: vi.fn(), paste: vi.fn(), fieldLayout: null };
  editor.storyView = view as unknown as NonNullable<Editor["storyView"]>;
  return view;
};
/** jsdom has no DataTransfer: what of it the code uses. */
class Data {
  private readonly texts: Record<string, string> = {};
  readonly files: File[] = [];
  readonly items = { add: (file: File) => this.files.push(file) };
  setData(type: string, value: string) {
    this.texts[type] = value;
  }
  getData(type: string) {
    return this.texts[type] ?? "";
  }
}
const clipboard = (read: () => Promise<unknown>) => {
  vi.stubGlobal("DataTransfer", Data);
  Object.defineProperty(navigator, "clipboard", { configurable: true, value: { read } });
};
const item = (parts: Record<string, string>) => ({
  types: Object.keys(parts),
  getType: async (type: string) => ({ text: async () => parts[type] }),
});

describe("Home ▸ Clipboard (49.3)", () => {
  it("pastes what the Clipboard API holds; its menu, the text only", async () => {
    clipboard(async () => [item({ "text/html": "<b>Hi</b>", "text/plain": "Hi" })]);
    const editor = createEditor({ document: hello() });
    const view = viewOf(editor);
    render(<FoliToolbar editor={editor} tabs={wordRibbonTabs} />);
    press("Paste");
    await waitFor(() => expect(view.paste).toHaveBeenCalledTimes(1));
    const [data, plain] = view.paste.mock.calls[0] as [Data, string | undefined];
    expect(data.getData("text/html")).toBe("<b>Hi</b>");
    expect(plain).toBeUndefined();
    press("Paste options");
    pick("Keep text only");
    await waitFor(() => expect(view.paste).toHaveBeenCalledTimes(2));
    expect(view.paste.mock.calls[1]?.[1]).toBe("text");
  });

  it("says which keys work when the browser refuses, and gives the focus back", async () => {
    clipboard(() => Promise.reject(new DOMException("no", "NotAllowedError")));
    const editor = createEditor({ document: hello() });
    const view = viewOf(editor);
    render(<FoliToolbar editor={editor} tabs={wordRibbonTabs} />);
    act(() => button("Paste").focus());
    press("Paste");
    const dialog = await screen.findByRole("alertdialog", { name: "Cut, copy and paste" });
    expect(dialog.textContent).toContain("Ctrl+V");
    expect(document.activeElement).toBe(within(dialog).getByRole("button", { name: "Close" }));
    fireEvent.keyDown(document.activeElement as Element, { key: "Escape" });
    expect(screen.queryByRole("alertdialog")).toBeNull();
    expect(document.activeElement).toBe(button("Paste"));
    expect(view.paste).not.toHaveBeenCalled();
  });

  it("says so too without a Clipboard API, and when Cut or Copy is refused", async () => {
    vi.stubGlobal("DataTransfer", Data);
    const editor = createEditor({ document: hello() });
    viewOf(editor);
    render(<FoliToolbar editor={editor} tabs={wordRibbonTabs} />);
    press("Paste");
    await screen.findByRole("alertdialog");
    press("Close");
    expect(off("Cut")).toBe(true);
    act(() => editor.select(1, 6));
    const exec = vi.fn(() => false);
    Object.defineProperty(document, "execCommand", { configurable: true, value: exec });
    press("Copy");
    expect(exec).toHaveBeenCalledWith("copy");
    screen.getByRole("alertdialog");
  });

  it.each([
    ["the document was replaced", (editor: Editor) => editor.setDocument(word(p("Other")))],
    [
      "the view went",
      (editor: Editor) => {
        editor.storyView = null;
      },
    ],
  ])("pastes nothing once %s while the browser asked", async (_name, change) => {
    let answer: (items: unknown[]) => void = () => {};
    clipboard(() => new Promise((resolve) => (answer = resolve)));
    const editor = createEditor({ document: hello() });
    const view = viewOf(editor);
    render(<FoliToolbar editor={editor} tabs={wordRibbonTabs} />);
    press("Paste");
    act(() => change(editor));
    await act(async () => answer([item({ "text/plain": "Hi" })]));
    expect(view.paste).not.toHaveBeenCalled();
    expect(screen.queryByRole("alertdialog")).toBeNull();
  });

  it("puts a collapsed ribbon's panel away: Cut, Copy, Paste and a menu's entry", () => {
    clipboard(async () => []);
    Object.defineProperty(document, "execCommand", { configurable: true, value: () => true });
    const editor = createEditor({ document: hello() });
    viewOf(editor);
    editor.select(1, 6);
    render(<FoliToolbar editor={editor} tabs={wordRibbonTabs} defaultCollapsed />);
    const panel = () => !document.querySelector<HTMLElement>(".foli-ribbon-panel")?.hidden;
    for (const name of ["Cut", "Copy", "Paste", "Paste options"]) {
      fireEvent.click(screen.getByRole("tab", { name: "Home" }), { detail: 1 });
      expect(panel()).toBe(true);
      press(name);
      if (name === "Paste options") pick("Keep text only");
      expect(panel(), name).toBe(false);
    }
  });

  it("selects all, and leaves Copy, Find and Select to who only comments", () => {
    const editor = createEditor({ document: hello() });
    const { rerender } = render(<FoliToolbar editor={editor} tabs={wordRibbonTabs} />);
    press("Select");
    pick("Select all");
    expect(editor.state.selection.from).toBe(0);
    expect(editor.state.selection.to).toBe(editor.state.doc.content.size);
    rerender(<FoliToolbar editor={editor} tabs={wordRibbonTabs} commentOnly />);
    expect([off("Copy"), off("Select"), off("Cut"), off("Paste")]).toEqual([
      false,
      false,
      true,
      true,
    ]);
    rerender(<FoliToolbar editor={editor} tabs={wordRibbonTabs} disabled />);
    expect(off("Copy")).toBe(true);
  });
});

describe("Home ▸ Editing (49.3)", () => {
  it("has Find on as soon as the navigation pane is there, and off when it goes", () => {
    const editor = createEditor({ document: hello() });
    const toolbar = <FoliToolbar editor={editor} tabs={wordRibbonTabs} />;
    const { rerender } = render(toolbar);
    expect(off("Find")).toBe(true);
    rerender(
      <>
        {toolbar}
        <FoliNavigation editor={editor} />
      </>,
    );
    expect(off("Find")).toBe(false);
    press("Replace");
    screen.getByRole("textbox", { name: /replace/i });
    rerender(toolbar);
    expect(off("Find")).toBe(true);
  });
});

describe("Review (49.5)", () => {
  /** Two open comments by two people, on "Hello" and "Second". */
  const commented = (author = "Ana") => {
    const editor = createEditor({ document: hello(), author });
    editor.select(1, 6);
    editor.run(addComment("One", { author: "Ana" }));
    editor.run((state, dispatch) => {
      let at = 0;
      state.doc.descendants((node, pos) => {
        if (node.text === "Second") at = pos;
        return true;
      });
      dispatch?.(state.tr);
      return !!at && editor.select(at, at + 6) !== undefined;
    });
    let at = 0;
    editor.state.doc.descendants((node, pos) => {
      if (node.text === "Second") at = pos;
      return true;
    });
    editor.select(at, at + 6);
    editor.run(addComment("Two", { author: "Ben" }));
    editor.select(at + 8, at + 8);
    return editor;
  };
  const ids = (editor: Editor) => (editor.getDocument() as FoliDocument).comments.map((c) => c.id);
  const selected = (editor: Editor) => {
    const { from, to } = editor.state.selection;
    return editor.state.doc.textBetween(from, to);
  };
  const review = (editor: Editor, props = {}) =>
    render(
      <FoliToolbar editor={editor} tabs={wordRibbonTabs} defaultTab="review" comments {...props} />,
    );

  it("goes from comment to comment, resolves and deletes the one there", () => {
    const editor = commented();
    review(editor);
    const { from } = editor.state.selection;
    act(() => editor.select(12, 12));
    // None at the caret: Delete is off, its menu has the whole document's.
    expect([off("Delete"), off("Delete comments")]).toEqual([true, false]);
    act(() => editor.select(from, from));
    press("Next");
    // Tracking's Next has another name.
    expect(selected(editor)).toBe("Hello");
    press("Next");
    expect(selected(editor)).toBe("Second");
    press("Previous");
    expect(selected(editor)).toBe("Hello");
    press("Resolve");
    expect(button("Resolve").getAttribute("aria-pressed")).toBe("true");
    // A resolved one is passed over.
    press("Next");
    press("Next");
    expect(selected(editor)).toBe("Second");
    press("Delete");
    expect(ids(editor)).toHaveLength(1);
    act(() => void editor.commands.undo());
    expect(ids(editor)).toHaveLength(2);
    press("Delete comments");
    pick("Delete all comments in the document");
    expect(ids(editor)).toEqual([]);
    expect([off("Next"), off("Previous"), off("Delete"), off("Resolve")]).toEqual([
      true,
      true,
      true,
      true,
    ]);
  });

  it("deletes only their own for who only comments, and with onlyOwnComments", () => {
    const editor = commented("Ben");
    const { rerender } = review(editor, { commentOnly: true });
    press("Next");
    expect(selected(editor)).toBe("Hello");
    expect([off("Delete"), off("Delete comments"), off("Resolve")]).toEqual([true, true, false]);
    press("Next");
    expect(off("Delete")).toBe(false);
    rerender(
      <FoliToolbar
        editor={editor}
        tabs={wordRibbonTabs}
        defaultTab="review"
        comments
        onlyOwnComments
      />,
    );
    press("Previous");
    expect(off("Delete")).toBe(true);
  });

  it("puts the comments pane away and back; a new comment brings it back", () => {
    let editor: Editor | null = null;
    render(
      <FoliEditor
        ref={(handle) => {
          editor = handle?.editor ?? null;
        }}
        initialContent={commented().getDocument()}
        toolbar={wordRibbonTabs}
        toolbarProps={{ defaultTab: "review" }}
      />,
    );
    const pane = () => screen.queryByRole("complementary", { name: "Comments" });
    expect(pane()).not.toBeNull();
    press("Show Comments");
    expect(button("Show Comments").getAttribute("aria-pressed")).toBe("false");
    expect(pane()).toBeNull();
    act(() => {
      (editor as Editor | null)?.run(addComment("Three"));
    });
    expect(pane()).not.toBeNull();
  });

  it("counts words in a dialog", () => {
    review(createEditor({ document: hello() }));
    press("Word Count");
    const dialog = screen.getByRole("dialog", { name: "Word count" });
    expect(within(dialog).getByRole("row", { name: "Words 3" })).toBeTruthy();
    fireEvent.click(within(dialog).getByRole("button", { name: "Close" }));
    expect(document.activeElement).toBe(button("Word Count"));
  });

  it("accepts and moves on; its menu has the rest", () => {
    const editor = createEditor({ document: hello(), trackChanges: true });
    editor.select(1, 1);
    editor.commands.insertText("A");
    editor.select(15, 15);
    editor.commands.insertText("B");
    editor.select(1, 1);
    review(editor);
    press("Accept");
    expect(JSON.stringify(editor.getDocument()).split('"insertion"')).toHaveLength(2);
    expect(selected(editor)).toBe("B");
    press("Reject changes");
    pick("Reject all changes");
    expect(JSON.stringify(editor.getDocument())).not.toContain('"insertion"');
    expect(editor.state.doc.textContent).toBe("AHello worldSecond");
  });

  it("says it is comparing before the work, with the document as the app gives it", async () => {
    const editor = createEditor({ document: hello(), author: "Ana" });
    const show = vi.fn();
    const current = vi.fn(async (document: FoliDocument) => ({
      ...document,
      content: word(p("Given")).content,
    }));
    const open = async () => ({ name: "old.docx", document: word(p("Given")) });
    review(editor, { compare: { open, show, current } });
    press("Compare");
    const inside = within(screen.getByRole("dialog", { name: "Compare" }));
    await act(async () => press("Choose a document…"));
    const submit = () => fireEvent.click(inside.getByRole("button", { name: "Compare" }));
    submit();
    inside.getByText("Comparing…");
    expect(current).not.toHaveBeenCalled();
    // Pressed twice, once.
    submit();
    await waitFor(() => expect(show).toHaveBeenCalledTimes(1));
    expect(JSON.stringify(show.mock.calls[0]?.[0])).not.toContain('"insertion"');
    // Left meanwhile: nothing is shown.
    press("Compare");
    const again = within(screen.getByRole("dialog", { name: "Compare" }));
    await act(async () => press("Choose a document…"));
    fireEvent.click(again.getByRole("button", { name: "Compare" }));
    fireEvent.click(again.getByRole("button", { name: "Cancel" }));
    await act(() => new Promise((done) => setTimeout(done, 100)));
    expect(show).toHaveBeenCalledTimes(1);
  });

  it("compares with the document the app opens; no button without one", async () => {
    const editor = createEditor({ document: hello(), author: "Ana" });
    const { unmount } = review(editor);
    expect(screen.queryByRole("button", { name: "Compare" })).toBeNull();
    unmount();
    const show = vi.fn();
    const compare: ToolbarCompare = {
      open: vi
        .fn()
        .mockRejectedValueOnce(new Error("not a document"))
        .mockResolvedValueOnce(null)
        .mockResolvedValue({ name: "old.docx", document: word(p("Hello"), p("Second")) }),
      show,
    };
    const warn = vi.spyOn(console, "warn").mockImplementation(() => {});
    review(editor, { compare });
    press("Compare");
    const dialog = screen.getByRole("dialog", { name: "Compare" });
    const inside = within(dialog);
    const choose = () =>
      act(async () => {
        fireEvent.click(inside.getByRole("button", { name: "Choose a document…" }));
      });
    const ok = () =>
      act(async () => {
        fireEvent.click(inside.getByRole("button", { name: "Compare" }));
      });
    await ok();
    expect(inside.getByRole("alert").textContent).toBe("Choose the other document.");
    await choose();
    expect(inside.getByRole("alert").textContent).toBe("That document could not be opened.");
    // Chosen none: nothing changes.
    await choose();
    expect(inside.queryByRole("alert")).toBeNull();
    await choose();
    inside.getByText("old.docx");
    const author = inside.getByRole("textbox", { name: "Label changes with" });
    fireEvent.change(author, { target: { value: " " } });
    await ok();
    expect(document.activeElement).toBe(author);
    fireEvent.change(author, { target: { value: "Reviewer" } });
    const before = JSON.stringify(editor.getDocument());
    await ok();
    await waitFor(() => expect(show).toHaveBeenCalledTimes(1));
    expect(show.mock.calls[0]?.[1]).toBe("current");
    const made = show.mock.calls[0]?.[0] as FoliDocument;
    parseDocument(made);
    expect(JSON.stringify(made)).toContain('"author":"Reviewer"');
    expect(JSON.stringify(made)).toContain('"insertion"');
    expect(JSON.stringify(editor.getDocument())).toBe(before);
    expect(screen.queryByRole("dialog")).toBeNull();
    warn.mockRestore();
  });

  it("compares what is asked for, where it is asked for", async () => {
    const editor = createEditor({ document: hello(), author: "Ana" });
    const show = vi.fn();
    const open = async () => ({
      name: "old.docx",
      document: word(p("HELLO world"), p("Second")),
    });
    review(editor, { compare: { open, show, replaces: true } });
    press("Compare");
    const inside = within(screen.getByRole("dialog", { name: "Compare" }));
    await act(async () => press("Choose a document…"));
    fireEvent.click(inside.getByText("More options"));
    fireEvent.click(inside.getByRole("checkbox", { name: "Case changes" }));
    fireEvent.click(inside.getByRole("radio", { name: "Characters" }));
    fireEvent.click(inside.getByRole("radio", { name: "The document open now" }));
    fireEvent.click(inside.getByRole("button", { name: "Compare" }));
    await waitFor(() => expect(show).toHaveBeenCalledTimes(1));
    const [made, revised, how] = show.mock.calls[0] as [FoliDocument, string, unknown];
    expect(JSON.stringify(made)).not.toContain('"deletion"');
    expect([revised, how]).toEqual(["current", { combined: false, replace: true }]);
  });

  it("leaves a document that changed while it was compared as it is", async () => {
    const editor = createEditor({ document: hello(), author: "Ana" });
    const show = vi.fn();
    const open = async () => ({ name: "old.docx", document: word(p("Old")) });
    // The app's own step is where time goes by: another person types, another document is opened.
    const current = async (document: FoliDocument) => {
      editor.commands.insertText("Meanwhile ");
      return document;
    };
    review(editor, { compare: { open, show, current, replaces: true } });
    press("Compare");
    const inside = within(screen.getByRole("dialog", { name: "Compare" }));
    await act(async () => press("Choose a document…"));
    fireEvent.click(inside.getByText("More options"));
    fireEvent.click(inside.getByRole("radio", { name: "The document open now" }));
    fireEvent.click(inside.getByRole("button", { name: "Compare" }));
    await waitFor(() => expect(show).toHaveBeenCalledTimes(1));
    expect(show.mock.calls[0]?.[2]).toEqual({ combined: false, replace: false });
    expect(JSON.stringify(show.mock.calls[0]?.[0])).not.toContain("Meanwhile");
  });

  it("combines two copies' changes: both people's, and whose formatting stays", async () => {
    const start = word(p("Hello world"));
    const ana = createEditor({ document: start, author: "Ana", trackChanges: true });
    ana.commands.insertText("Well. ");
    const bob = createEditor({ document: start, author: "Bob", trackChanges: true });
    bob.select(12);
    bob.commands.insertText(" again");
    const show = vi.fn();
    const open = async () => ({ name: "bob.docx", document: bob.getDocument() });
    review(ana, { compare: { open, show } });
    press("Combine");
    const inside = within(screen.getByRole("dialog", { name: "Combine" }));
    // No place to choose where the app has one only.
    expect(inside.queryByText("Show the result in")).toBeNull();
    await act(async () => press("Choose a document…"));
    fireEvent.click(inside.getByRole("radio", { name: "The revised one" }));
    fireEvent.click(inside.getByRole("radio", { name: "The revised one's" }));
    fireEvent.click(inside.getByRole("button", { name: "Combine" }));
    await waitFor(() => expect(show).toHaveBeenCalledTimes(1));
    const [made, base, how] = show.mock.calls[0] as [FoliDocument, string, unknown];
    expect([base, how]).toEqual(["current", { combined: true, replace: false }]);
    const json = JSON.stringify(made);
    expect(json).toContain('"author":"Ana"');
    expect(json).toContain('"author":"Bob"');
  });
});

describe("the arrangement before (49.9)", () => {
  it("comes back a group at a time, as docs/components/toolbar.md says", () => {
    const withGroup = (
      tabs: typeof wordRibbonTabs,
      tab: string,
      label: string,
      items: ToolbarItem[],
    ) =>
      tabs.map((one) =>
        one.key !== tab
          ? one
          : {
              ...one,
              items: one.items.map((group) =>
                "label" in group && group.label === label
                  ? {
                      ...group,
                      items: items.map(
                        (item) =>
                          ({
                            size: "medium",
                            ...item,
                            icon: toolbarIcons[item.key],
                          }) as ToolbarItem,
                      ),
                    }
                  : group,
              ),
            },
      );
    const tabs = withGroup(wordRibbonTabs, "insert", "Text", [
      { ...t.textBox, size: "large" },
      t.controls,
      t.controlProperties,
      t.fields,
      t.dateTime,
    ]);
    render(
      <FoliToolbar editor={createEditor({ document: hello() })} tabs={tabs} defaultTab="insert" />,
    );
    const names = within(screen.getByRole("group", { name: "Text" }))
      .getAllByRole("button")
      .map((b) => b.textContent);
    expect(names).toEqual(["Text Box", "Controls", "Properties…", "Fields", "Date & Time"]);
  });
});

describe("Table Layout and Arrange (49.6)", () => {
  it("aligns a cell in one of nine places, in one undo step", () => {
    const editor = createEditor({ document: word(p("")) });
    editor.run(insertTable(2, 2));
    const before = JSON.stringify(editor.getDocument());
    render(<FoliToolbar editor={editor} tabs={wordRibbonTabs} defaultTab="tableLayout" />);
    expect(button("Align top left").getAttribute("aria-pressed")).toBe("true");
    press("Align bottom right");
    expect(button("Align bottom right").getAttribute("aria-pressed")).toBe("true");
    expect(button("Align top left").getAttribute("aria-pressed")).toBe("false");
    const cell = editor.getDocument().content.content?.find((n) => n.type === "table")?.content?.[0]
      ?.content?.[0];
    expect(cell?.attrs).toMatchObject({ verticalAlign: "bottom" });
    act(() => void editor.commands.undo());
    expect(JSON.stringify(editor.getDocument())).toBe(before);
  });
});
