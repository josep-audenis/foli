// @vitest-environment jsdom
import { createEditor, type Editor, insertText, openDialog, setFocusMode } from "@folijs/core";
import { act, cleanup, fireEvent, render, screen, within } from "@testing-library/react";
import { useState } from "react";
import { afterEach, describe, expect, it, vi } from "vitest";
import {
  FoliEditor,
  type FoliEditorHandle,
  FoliTitleBar,
  FoliToolbar,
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
    expect(names()).toEqual(["Save", "Undo", "Redo", "Customize quick access"]);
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
    expect(off()).toEqual([true, true, true, true]);
    rerender(<FoliTitleBar editor={editor} onSave={() => {}} commentOnly />);
    expect(off()).toEqual([false, true, true, false]);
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
