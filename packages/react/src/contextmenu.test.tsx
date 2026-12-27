// @vitest-environment jsdom
import {
  createEditor,
  dialogRequest,
  type Editor,
  type FoliDocument,
  insertTable,
  setTrackChanges,
} from "@folijs/core";
import { act, cleanup, fireEvent, render, screen } from "@testing-library/react";
import { afterEach, describe, expect, it, vi } from "vitest";
import { defaultContextMenuItems, FoliContextMenu, FoliEditor } from "./index.js";

afterEach(cleanup);

const doc: FoliDocument = {
  schemaVersion: 5,
  section: {},
  defaults: {},
  styles: [{ id: "Normal", type: "paragraph", name: "Normal", isDefault: true }],
  numbering: { abstracts: [], instances: [] },
  comments: [],
  content: {
    type: "doc",
    content: [{ type: "paragraph", content: [{ type: "text", text: "one two" }] }],
  },
};
const names = () => screen.getAllByRole("menuitem").map((item) => item.textContent);

describe("FoliContextMenu", () => {
  it("shows what applies: no cut at a caret, a table's entries in a table", () => {
    const editor = createEditor({ document: doc });
    editor.select(2);
    const onClose = vi.fn();
    const { unmount } = render(
      <FoliContextMenu editor={editor} at={{ x: 10, y: 10 }} onClose={onClose} />,
    );
    expect(names()).not.toContain("Cut");
    expect(names()).toContain("New comment");
    expect(names()).not.toContain("Merge cells");
    unmount();
    act(() => {
      editor.run(insertTable(2, 2));
    });
    render(<FoliContextMenu editor={editor} at={{ x: 10, y: 10 }} onClose={onClose} />);
    expect(names()).toContain("Insert row below");
    fireEvent.click(screen.getByRole("menuitem", { name: "Insert row below" }));
    expect(onClose).toHaveBeenCalled();
    let rows = 0;
    editor.state.doc.descendants((node) => {
      if (node.type.name === "tableRow") rows++;
    });
    expect(rows).toBe(3);
  });

  it("offers Accept and Reject on a tracked change; moves with the arrows; Escape closes", () => {
    const editor = createEditor({ document: doc });
    editor.run(setTrackChanges(true));
    editor.select(3);
    editor.commands.insertText("X");
    editor.select(3);
    const onClose = vi.fn();
    const onFocusDocument = vi.fn();
    render(
      <FoliContextMenu
        editor={editor}
        at={{ x: 10, y: 10 }}
        onClose={onClose}
        onFocusDocument={onFocusDocument}
      />,
    );
    expect(names()).toEqual(expect.arrayContaining(["Accept change", "Reject change"]));
    const menu = screen.getByRole("menu", { name: "Document menu" });
    expect(document.activeElement).toBe(screen.getAllByRole("menuitem")[0]);
    fireEvent.keyDown(document.activeElement as Element, { key: "ArrowDown" });
    expect(document.activeElement).toBe(screen.getAllByRole("menuitem")[1]);
    fireEvent.keyDown(menu, { key: "Escape" });
    expect(onClose).toHaveBeenCalled();
    expect(onFocusDocument).toHaveBeenCalled();
  });

  it("takes an app's entries", () => {
    const editor = createEditor({ document: doc });
    const run = vi.fn();
    render(
      <FoliContextMenu
        editor={editor}
        at={{ x: 0, y: 0 }}
        onClose={() => {}}
        items={(defaults) => [...defaults, { key: "mine", label: "Mine", run }]}
        messages={{ Mine: "Meu" }}
      />,
    );
    fireEvent.click(screen.getByRole("menuitem", { name: "Meu" }));
    expect(run).toHaveBeenCalledWith(editor);
    expect(defaultContextMenuItems.length).toBeGreaterThan(5);
  });

  it("opens from FoliEditor's document with contextMenu; Shift keeps the browser's", async () => {
    vi.useFakeTimers();
    const { container } = render(<FoliEditor initialContent={doc} contextMenu toolbar={false} />);
    const content = container.querySelector(".foli-content") as HTMLElement;
    expect(
      fireEvent.contextMenu(content, { shiftKey: true, button: 2, clientX: 5, clientY: 5 }),
    ).toBe(true);
    act(() => vi.runAllTimers());
    expect(screen.queryByRole("menu")).toBeNull();
    expect(fireEvent.contextMenu(content, { clientX: 5, clientY: 5, button: 2 })).toBe(false);
    act(() => vi.runAllTimers());
    expect(screen.getByRole("menu", { name: "Document menu" })).toBeTruthy();
    fireEvent.keyDown(screen.getByRole("menu"), { key: "Escape" });
    // Shift+F10: Shift, no button, no point: ours, at the caret.
    expect(fireEvent.contextMenu(content, { shiftKey: true })).toBe(false);
    act(() => vi.runAllTimers());
    expect(screen.getByRole("menu", { name: "Document menu" })).toBeTruthy();
    vi.useRealTimers();
  });

  it("pastes what the ribbon's Paste does, a picture too (49.3)", async () => {
    const files: File[] = [];
    vi.stubGlobal(
      "DataTransfer",
      class {
        items = { add: (file: File) => files.push(file) };
        setData() {}
      },
    );
    const read = async () => [
      { types: ["image/png"], getType: async () => new Blob(["x"], { type: "image/png" }) },
    ];
    Object.defineProperty(navigator, "clipboard", { configurable: true, value: { read } });
    try {
      const editor = createEditor({ document: doc });
      const paste = vi.fn();
      editor.storyView = { open: null, focus: vi.fn(), paste } as unknown as Editor["storyView"];
      render(<FoliContextMenu editor={editor} at={{ x: 0, y: 0 }} onClose={() => {}} />);
      await act(async () => fireEvent.click(screen.getByRole("menuitem", { name: "Paste" })));
      await vi.waitFor(() => expect(paste).toHaveBeenCalledTimes(1));
      expect(files.map((file) => file.type)).toEqual(["image/png"]);
    } finally {
      vi.unstubAllGlobals();
      Reflect.deleteProperty(navigator, "clipboard");
    }
  });

  describe("Paste with a header open, the menu on its editor (49.3)", () => {
    const withHeader: FoliDocument = {
      ...doc,
      section: { headers: { default: "h" } },
      stories: {
        h: { kind: "header", content: { type: "doc", content: [{ type: "paragraph" }] } },
      },
    };
    const h = { id: "h", side: "header", variant: "default", section: 0 };
    /** Pressed, and what the browser is still to answer. */
    const pressed = () => {
      vi.stubGlobal(
        "DataTransfer",
        class {
          setData() {}
        },
      );
      let allow = () => {};
      let refuse = () => {};
      const read = () =>
        new Promise((resolve, reject) => {
          allow = () =>
            resolve([{ types: ["text/plain"], getType: async () => ({ text: async () => "Hi" }) }]);
          refuse = () => reject(new DOMException("no", "NotAllowedError"));
        });
      Object.defineProperty(navigator, "clipboard", { configurable: true, value: { read } });
      const editor = createEditor({ document: withHeader });
      const view = { open: h as typeof h | null, focus: vi.fn(), paste: vi.fn() };
      editor.storyView = view as unknown as Editor["storyView"];
      const header = editor.story("h") as Editor;
      const asked = vi.fn();
      for (const one of [editor, header])
        one.subscribe((_state, transactions) => {
          if (transactions.some((tr) => tr.getMeta(dialogRequest))) asked();
        });
      render(<FoliContextMenu editor={header} at={{ x: 0, y: 0 }} onClose={() => {}} />);
      fireEvent.click(screen.getByRole("menuitem", { name: "Paste" }));
      const answer = (how: "allow" | "refuse") =>
        act(async () => {
          (how === "allow" ? allow : refuse)();
          await new Promise((done) => setTimeout(done));
        });
      return { editor, view, asked, answer };
    };
    afterEach(() => {
      vi.unstubAllGlobals();
      Reflect.deleteProperty(navigator, "clipboard");
    });

    it("pastes into it, or says which keys do", async () => {
      const allowed = pressed();
      await allowed.answer("allow");
      expect(allowed.view.paste).toHaveBeenCalledTimes(1);
      cleanup();
      const no = pressed();
      await no.answer("refuse");
      expect(no.asked).toHaveBeenCalled();
      expect(no.view.paste).not.toHaveBeenCalled();
    });

    it.each([
      ["another document was opened", ({ editor }) => editor.setDocument(withHeader)],
      [
        "another document was opened, no header open in it",
        ({ editor, view }) => {
          view.open = null;
          editor.setDocument(doc);
        },
      ],
      [
        "the header was closed",
        ({ view }) => {
          view.open = null;
        },
      ],
    ] satisfies [string, (made: ReturnType<typeof pressed>) => void][])(
      "does nothing once %s while the browser asked",
      async (_name, change) => {
        for (const how of ["allow", "refuse"] as const) {
          const made = pressed();
          act(() => change(made));
          await made.answer(how);
          expect(made.view.paste).not.toHaveBeenCalled();
          expect(made.asked).not.toHaveBeenCalled();
          expect(made.editor.dirty).toBe(false);
          cleanup();
        }
      },
    );
  });

  it("offers only Copy in a read-only document, and New comment in a comment-only one", () => {
    const editor = createEditor({ document: doc });
    editor.select(1, 4);
    const { unmount } = render(
      <FoliContextMenu editor={editor} at={{ x: 0, y: 0 }} onClose={() => {}} readOnly />,
    );
    expect(names()).toEqual(["Copy"]);
    unmount();
    render(<FoliContextMenu editor={editor} at={{ x: 0, y: 0 }} onClose={() => {}} commentOnly />);
    expect(names()).toEqual(["Copy", "New comment"]);
  });
});
