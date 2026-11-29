// @vitest-environment jsdom
import { createEditor, type FoliDocument, languageAt, noProofAt } from "@folijs/core";
import { act, cleanup, fireEvent, render, screen, within } from "@testing-library/react";
import { afterEach, describe, expect, it } from "vitest";
import { FoliStatusBar, FoliToolbar } from "./index.js";

afterEach(cleanup);

const doc: FoliDocument = {
  schemaVersion: 15,
  section: {},
  defaults: { run: [{ type: "lang", attrs: { value: "ca-ES" } }] },
  styles: [
    {
      id: "Normal",
      type: "paragraph",
      name: "Normal",
      isDefault: true,
      run: [{ type: "lang", attrs: { value: "en-GB" } }],
    },
  ],
  numbering: { abstracts: [], instances: [] },
  comments: [],
  content: {
    type: "doc",
    content: [
      {
        type: "paragraph",
        content: [
          { type: "text", text: "hello " },
          { type: "text", text: "hola", marks: [{ type: "lang", attrs: { value: "es-ES" } }] },
        ],
      },
    ],
  },
};

describe("the selection's language (38.2)", () => {
  it("shows in the status bar, and opens Word's Language dialog through the toolbar", () => {
    const editor = createEditor({ document: doc });
    render(
      <>
        <FoliToolbar editor={editor} />
        <FoliStatusBar editor={editor} />
      </>,
    );
    act(() => {
      editor.select(2);
    });
    const button = screen.getByRole("button", { name: "English (United Kingdom)" });
    act(() => {
      editor.select(9);
    });
    expect(button.textContent).toBe("Spanish (Spain)");
    // Over both languages: none shown.
    act(() => {
      editor.select(1, 11);
    });
    expect(screen.queryByRole("button", { name: /English|Spanish/ })).toBeNull();
    act(() => {
      editor.select(1, 6);
    });
    fireEvent.click(screen.getByRole("button", { name: "English (United Kingdom)" }));
    const dialog = screen.getByRole("dialog", { name: "Language" });
    const list = within(dialog).getByRole("listbox", { name: "Mark selected text as:" });
    expect(document.activeElement).toBe(list);
    expect((list as HTMLSelectElement).value).toBe("en-GB");
    fireEvent.change(list, { target: { value: "fr-FR" } });
    fireEvent.click(
      within(dialog).getByRole("checkbox", { name: "Do not check spelling or grammar" }),
    );
    // Enter is OK, as in Word.
    fireEvent.keyDown(list, { key: "Enter" });
    expect(screen.queryByRole("dialog")).toBeNull();
    expect(languageAt(editor.state)).toBe("fr-FR");
    expect(noProofAt(editor.state)).toBe(true);
    // One undo step.
    act(() => {
      editor.commands.undo();
    });
    expect(languageAt(editor.state)).toBe("en-GB");
    expect(noProofAt(editor.state)).toBe(false);
  });
});
