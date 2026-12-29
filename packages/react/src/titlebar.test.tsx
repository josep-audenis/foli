// @vitest-environment jsdom
import {
  addComment,
  createEditor,
  type Editor,
  insertText,
  openDialog,
  setFocusMode,
} from "@folijs/core";
import { act, cleanup, fireEvent, render, screen, within } from "@testing-library/react";
import { useState } from "react";
import { afterEach, describe, expect, it, vi } from "vitest";
import {
  FoliEditor,
  type FoliEditorHandle,
  FoliTitleBar,
  FoliToolbar,
  toolbarItems as t,
  toolbarItems,
  wordRibbonTabs,
} from "./index.js";

afterEach(cleanup);

const bar = () => screen.getByRole("group", { name: "Title bar" });
const quick = () => within(screen.getByRole("toolbar", { name: "Quick access" }));
const names = () =>
  quick()
    .getAllByRole("button")
    .map((button) => button.getAttribute("aria-label"));
const saved = () => document.querySelector(".foli-title-saved")?.textContent;
const type = (editor: Editor, text: string) =>
  act(() => {
    editor.run(insertText(text));
  });
const press = (name: string) =>
  fireEvent.click(quick().getByRole("button", { name }), { detail: 1 });
const choose = (name: string) => {
  press("Customize quick access");
  fireEvent.click(screen.getByRole("menuitemcheckbox", { name }), { detail: 1 });
};

/** An app that keeps the choice. */
function App({ editor }: { editor: Editor }) {
  const [keys, setKeys] = useState<readonly string[]>(["bold", "gone", "undo", "undo"]);
  return (
    <FoliTitleBar
      editor={editor}
      quickAccess={keys}
      onQuickAccessChange={setKeys}
      quickAccessItems={[toolbarItems.undo, toolbarItems.bold]}
    />
  );
}

describe("FoliTitleBar (49.7)", () => {
  it("has Save, Undo and Redo, the name, the saved state and the app's own", async () => {
    const editor = createEditor({});
    let answer: (saved: boolean) => void = () => {};
    const onSave = vi.fn(() => new Promise<boolean>((resolve) => (answer = resolve)));
    render(
      <FoliTitleBar
        editor={editor}
        name="Offer.docx"
        onSave={onSave}
        start={<a href="/">Home</a>}
        end={<button type="button">Share</button>}
      />,
    );
    expect(names()).toEqual(["Save", "Undo", "Undo back to", "Redo", "Customize quick access"]);
    within(bar()).getByText("Offer.docx");
    within(bar()).getByRole("link", { name: "Home" });
    within(bar()).getByRole("button", { name: "Share" });
    expect(saved()).toBe("Saved");
    type(editor, "a");
    expect(saved()).toBe("Unsaved changes");
    press("Save");
    expect(onSave).toHaveBeenCalledWith(editor);
    expect(saved()).toBe("Saving…");
    // Typed while it was being saved: not in what was saved.
    type(editor, "b");
    await act(async () => answer(true));
    expect(saved()).toBe("Unsaved changes");
    press("Save");
    await act(async () => answer(false));
    // The app did not save.
    expect(saved()).toBe("Unsaved changes");
    press("Save");
    await act(async () => answer(true));
    expect(saved()).toBe("Saved");
    press("Undo");
    expect(saved()).toBe("Unsaved changes");
  });

  it("shows another editor's state, not the save of the one before", async () => {
    const [one, two] = [createEditor({}), createEditor({})];
    let answer: (saved: boolean) => void = () => {};
    const onSave = () => new Promise<boolean>((resolve) => (answer = resolve));
    const { rerender } = render(<FoliTitleBar editor={one} onSave={onSave} />);
    type(one, "a");
    press("Save");
    expect(saved()).toBe("Saving…");
    rerender(<FoliTitleBar editor={two} onSave={onSave} />);
    expect(saved()).toBe("Saved");
    type(two, "b");
    await act(async () => answer(true));
    expect(saved()).toBe("Unsaved changes");
    act(() => two.setDocument(createEditor({}).getDocument()));
    expect(saved()).toBe("Saved");
  });

  it("lets the user choose what is in quick access, kept by itself or by the app", () => {
    const editor = createEditor({});
    const onChange = vi.fn();
    const { unmount } = render(
      <FoliTitleBar editor={editor} onSave={() => {}} onQuickAccessChange={onChange} />,
    );
    choose("Undo");
    expect(names()).toEqual(["Save", "Redo", "Customize quick access"]);
    choose("Find");
    expect(onChange.mock.calls).toEqual([[["save", "redo"]], [["save", "redo", "find"]]]);
    unmount();
    // Keys it does not know, or twice, are passed over.
    render(<App editor={editor} />);
    expect(names()).toEqual(["Bold", "Undo", "Customize quick access"]);
    choose("Bold");
    expect(names()).toEqual(["Undo", "Customize quick access"]);
    // No onSave: nothing to save, nothing said about it.
    expect(saved()).toBeUndefined();
  });

  it("is off when read-only; who only comments saves", () => {
    const editor = createEditor({});
    const off = () =>
      quick()
        .getAllByRole("button")
        .map((button) => button.getAttribute("aria-disabled") === "true");
    const { rerender } = render(<FoliTitleBar editor={editor} onSave={() => {}} disabled />);
    expect(off()).toEqual([true, true, true, true, true]);
    rerender(<FoliTitleBar editor={editor} onSave={() => {}} commentOnly />);
    expect(off()).toEqual([false, true, true, true, false]);
  });

  it("leaves the dialogs asked for to the ribbon, or opens them when it is alone", () => {
    const editor = createEditor({});
    const { unmount } = render(
      <>
        <FoliTitleBar editor={editor} />
        <FoliToolbar editor={editor} tabs={wordRibbonTabs} />
      </>,
    );
    const ask = () => act(() => void editor.run(openDialog("shortcuts")));
    ask();
    expect(bar().contains(screen.getByRole("dialog"))).toBe(false);
    unmount();
    render(<FoliTitleBar editor={editor} />);
    ask();
    expect(bar().contains(screen.getByRole("dialog"))).toBe(true);
  });

  it("passes on what its items need, and offers none it cannot show", async () => {
    const items = [t.undo, t.newComment, t.compare, t.deleteComment];
    const keys = ["undo", "newComment", "compare", "deleteComment"];
    const editor = createEditor({ author: "Ben" });
    type(editor, "Hello");
    editor.select(1, 6);
    editor.run(addComment("One", { author: "Ana" }));
    const compare = { open: vi.fn(), show: vi.fn() };
    const { rerender } = render(
      <FoliTitleBar editor={editor} quickAccess={keys} quickAccessItems={items} />,
    );
    const offered = () => {
      press("Customize quick access");
      const all = screen.getAllByRole("menuitemcheckbox").map((entry) => entry.textContent);
      press("Customize quick access");
      return all;
    };
    expect(names()).toEqual(["Undo", "Delete comment", "Customize quick access"]);
    expect(offered()).toEqual(["Undo", "Delete comment"]);
    const off = () =>
      quick().getByRole("button", { name: "Delete comment" }).getAttribute("aria-disabled");
    expect(off()).not.toBe("true");
    rerender(
      <FoliTitleBar
        editor={editor}
        quickAccess={keys}
        quickAccessItems={items}
        comments
        onlyOwnComments
        compare={compare}
      />,
    );
    expect(names()).toEqual([
      "Undo",
      "New comment on the selection",
      "Compare",
      "Delete comment",
      "Customize quick access",
    ]);
    expect(offered()).toHaveLength(4);
    expect(off()).toBe("true");
  });

  it("gets them from FoliEditor", () => {
    render(
      <FoliEditor
        comments
        onlyOwnComments
        titleBar={{
          quickAccess: ["newComment", "compare"],
          quickAccessItems: [t.newComment, t.compare],
        }}
        toolbar={wordRibbonTabs}
        toolbarProps={{ compare: { open: vi.fn(), show: vi.fn() } }}
      />,
    );
    expect(names()).toEqual(["New comment on the selection", "Compare", "Customize quick access"]);
  });

  it.each([{}, 5, "save", null])("takes %j, a stored choice gone bad, as none", (bad) => {
    const editor = createEditor({});
    render(<FoliTitleBar editor={editor} quickAccess={bad as unknown as string[]} />);
    expect(names()).toEqual(["Undo", "Undo back to", "Redo", "Customize quick access"]);
    choose("Undo");
    expect(names()).toEqual(["Redo", "Customize quick access"]);
  });

  it("draws a key given twice once", () => {
    const keys = ["save", "quickSave", 7, "undo", "undo"] as string[];
    render(<FoliTitleBar editor={createEditor({})} onSave={() => {}} quickAccess={keys} />);
    expect(names()).toEqual(["Save", "Undo", "Undo back to", "Customize quick access"]);
  });

  it("is FoliEditor's with titleBar: its save, the saved state said once, kept in Focus", async () => {
    const ref = { current: null as FoliEditorHandle | null };
    const onSave = vi.fn();
    render(
      <FoliEditor
        ref={(handle) => {
          ref.current = handle;
        }}
        titleBar={{ name: "Offer.docx" }}
        statusBar
        toolbar={wordRibbonTabs}
        onSaveRequest={onSave}
      />,
    );
    const editor = ref.current?.editor as Editor;
    expect(document.querySelector(".foli-status-saved")).toBeNull();
    type(editor, "a");
    await act(async () => press("Save"));
    expect(onSave).toHaveBeenCalledWith(editor);
    expect(saved()).toBe("Saved");
    choose("Undo");
    act(() => void editor.run(setFocusMode(true)));
    expect(document.querySelector(".foli-title-bar")?.hasAttribute("hidden")).toBe(true);
    act(() => void editor.run(setFocusMode(false)));
    expect(names()).toEqual(["Save", "Redo", "Customize quick access"]);
  });
});
