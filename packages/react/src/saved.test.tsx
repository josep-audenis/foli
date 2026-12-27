// @vitest-environment jsdom
import { createEditor, type Editor, insertText, openDialog } from "@folijs/core";
import { act, cleanup, render, screen } from "@testing-library/react";
import { afterEach, describe, expect, it } from "vitest";
import { saveWith } from "./editor.js";
import { FoliBackstage, FoliEditor, type FoliEditorHandle, FoliToolbar } from "./index.js";

afterEach(cleanup);

/** The status bar's saved state. */
const shown = () => document.querySelector(".foli-status-saved")?.textContent;

describe("saved state (39.3)", () => {
  it("Ctrl+S asks the app to save, then the status bar says Saved", async () => {
    const asked: Editor[] = [];
    let answer: boolean | undefined;
    const ref = { current: null as FoliEditorHandle | null };
    render(
      <FoliEditor
        ref={(handle) => {
          ref.current = handle;
        }}
        statusBar
        onSaveRequest={async (editor) => {
          asked.push(editor);
          return answer;
        }}
      />,
    );
    const editor = ref.current?.editor as Editor;
    expect(shown()).toBe("Saved");
    act(() => {
      editor.select(1);
      editor.run(insertText("a"));
    });
    expect(shown()).toBe("Unsaved changes");
    // The app says it did not save: still unsaved.
    answer = false;
    await act(async () => {
      expect(editor.handleKey("Mod-s")).toBe(true);
    });
    expect(asked).toEqual([editor]);
    expect(shown()).toBe("Unsaved changes");
    answer = undefined;
    await act(async () => {
      editor.handleKey("Mod-s");
    });
    expect(shown()).toBe("Saved");
    expect(editor.dirty).toBe(false);
  });

  it("without onSaveRequest Ctrl+S is not the editor's, and the status bar shows no saved state", () => {
    const ref = { current: null as FoliEditorHandle | null };
    render(
      <FoliEditor
        ref={(handle) => {
          ref.current = handle;
        }}
        statusBar
      />,
    );
    expect(ref.current?.editor.handleKey("Mod-s")).toBe(false);
    expect(shown()).toBeUndefined();
  });

  it("the File tab's Save marks the document saved after the app's save", async () => {
    const ref = { current: null as FoliEditorHandle | null };
    let saves = 0;
    const { rerender } = render(
      <FoliEditor
        ref={(handle) => {
          ref.current = handle;
        }}
      />,
    );
    const editor = ref.current?.editor as Editor;
    act(() => {
      editor.select(1);
      editor.run(insertText("a"));
    });
    rerender(
      <FoliBackstage
        editor={editor}
        onBack={() => {}}
        onSave={() => {
          saves++;
        }}
      />,
    );
    await act(async () => {
      screen.getByRole("button", { name: "Save" }).click();
    });
    expect(saves).toBe(1);
    expect(editor.dirty).toBe(false);
  });

  it("a save finishing while a toolbar dialog is open leaves it open", () => {
    const editor = createEditor();
    render(<FoliToolbar editor={editor} />);
    act(() => {
      editor.select(1);
      editor.run(insertText("a"));
      editor.run(openDialog("paragraph"));
    });
    expect(screen.getByRole("dialog", { name: "Paragraph" })).toBeTruthy();
    act(() => editor.markSaved());
    expect(screen.getByRole("dialog", { name: "Paragraph" })).toBeTruthy();
    // Another document closes it, as before.
    act(() => editor.setDocument(editor.getDocument()));
    expect(screen.queryByRole("dialog", { name: "Paragraph" })).toBeNull();
  });
});

describe("a save that answers late (49.7)", () => {
  const make = () => {
    const answers: (() => void)[] = [];
    const editor = createEditor({});
    const save = () => saveWith(editor, () => new Promise<void>((done) => answers.push(done)));
    const type = () => editor.run(insertText("a"));
    return { answers, editor, save, type };
  };

  it("does not mark another document opened meanwhile", async () => {
    const { answers, editor, save, type } = make();
    type();
    const saving = save();
    editor.setDocument(createEditor({}).getDocument());
    expect(editor.dirty).toBe(false);
    answers[0]?.();
    await saving;
    expect(editor.dirty).toBe(false);
  });

  it("does not undo the mark of a newer save", async () => {
    const { answers, editor, save, type } = make();
    type();
    const first = save();
    type();
    const second = save();
    answers[1]?.();
    await second;
    expect(editor.dirty).toBe(false);
    answers[0]?.();
    await first;
    expect(editor.dirty).toBe(false);
  });
});
