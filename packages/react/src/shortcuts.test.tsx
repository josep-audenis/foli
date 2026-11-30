// @vitest-environment jsdom
import { createEditor, wordKeymap } from "@folijs/core";
import { cleanup, fireEvent, render, screen, within } from "@testing-library/react";
import { afterEach, describe, expect, it } from "vitest";
import { de } from "./locales/de.js";
import { MessagesContext } from "./messages.js";
import { ShortcutsDialog } from "./ShortcutsDialog.js";

afterEach(cleanup);

describe("the keyboard shortcuts' help (39.2)", () => {
  it("finds a shortcut by its name or its keys, Word's keys only with wordKeymap", () => {
    const closed: number[] = [];
    const editor = createEditor();
    const { rerender } = render(<ShortcutsDialog editor={editor} onClose={() => closed.push(1)} />);
    const dialog = screen.getByRole("dialog", { name: "Keyboard shortcuts" });
    const search = within(dialog).getByRole("searchbox", { name: "Search shortcuts" });
    expect(document.activeElement).toBe(search);
    expect(within(dialog).queryByRole("heading", { name: "Word's keys" })).toBeNull();
    fireEvent.change(search, { target: { value: "bold" } });
    expect(within(dialog).getByRole("rowheader", { name: "Bold" })).toBeTruthy();
    expect(within(dialog).getAllByRole("rowheader")).toHaveLength(1);
    fireEvent.change(search, { target: { value: "ctrl+k" } });
    expect(within(dialog).getByRole("rowheader", { name: "Insert a link" })).toBeTruthy();
    fireEvent.change(search, { target: { value: "zzz" } });
    expect(within(dialog).getByRole("status").textContent).toBe("No shortcut matches.");
    fireEvent.keyDown(search, { key: "Escape" });
    expect(closed).toEqual([1]);

    fireEvent.change(search, { target: { value: "" } });
    const word = createEditor({ plugins: [wordKeymap()] });
    rerender(<ShortcutsDialog editor={word} onClose={() => {}} />);
    expect(screen.getByRole("heading", { name: "Word's keys" })).toBeTruthy();
    // A key Word's keys give another meaning is listed once, with Word's.
    fireEvent.change(screen.getByRole("searchbox"), { target: { value: "ctrl+shift+8" } });
    expect(screen.getAllByRole("rowheader").map((r) => r.textContent)).toEqual([
      "Show formatting marks",
    ]);
  });

  it("names the keys in the locale's words", () => {
    render(
      <MessagesContext.Provider value={de.messages}>
        <ShortcutsDialog editor={createEditor()} onClose={() => {}} />
      </MessagesContext.Provider>,
    );
    const dialog = screen.getByRole("dialog", { name: de.messages["Keyboard shortcuts"] });
    const row = within(dialog).getByRole("rowheader", { name: de.messages.Bold }).closest("tr");
    expect(row?.textContent).toContain(`${de.messages.Ctrl}+B`);
  });
});
