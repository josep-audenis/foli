// @vitest-environment jsdom
/** Phase 52 in the UI: the list of undo steps, Repeat, the paste's looks, AutoFormat's button. */
import {
  autoFormat,
  collab,
  createEditor,
  type Editor,
  type FoliDocument,
  insertText,
  type NodeJSON,
  openDialog,
  type PasteMode,
  receiveTransaction,
  repeat,
  Step,
  sendableSteps,
  typedText,
  undoSteps,
  wordKeymap,
} from "@folijs/core";
import { act, cleanup, fireEvent, render, screen, waitFor, within } from "@testing-library/react";
import { createRef } from "react";
import { afterEach, beforeAll, describe, expect, it, vi } from "vitest";
import { FoliEditor, type FoliEditorHandle, FoliToolbar, wordRibbonTabs } from "./index.js";

const p = (value: string): NodeJSON => ({
  type: "paragraph",
  ...(value ? { content: [{ type: "text", text: value }] } : {}),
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

beforeAll(() => {
  // jsdom draws nothing: a caret somewhere on the screen.
  const rect = { left: 50, right: 50, top: 60, bottom: 75, width: 0, height: 15, x: 50, y: 60 };
  Range.prototype.getClientRects = () => [rect] as unknown as DOMRectList;
  Range.prototype.getBoundingClientRect = () => rect as DOMRect;
});
afterEach(() => {
  cleanup();
  vi.unstubAllGlobals();
  Reflect.deleteProperty(navigator, "clipboard");
});

function open(
  props: Partial<React.ComponentProps<typeof FoliEditor>> = {},
  ...content: NodeJSON[]
): Editor {
  const ref = createRef<FoliEditorHandle>();
  render(
    <FoliEditor
      ref={ref}
      initialContent={word(...(content.length ? content : [p("One two"), p("Three")]))}
      toolbar={wordRibbonTabs}
      {...props}
    />,
  );
  return (ref.current as FoliEditorHandle).editor;
}
const run = (editor: Editor, ...commands: Parameters<Editor["run"]>) =>
  act(() => {
    editor.run(...commands);
  });
const select = (editor: Editor, from: number, to: number) => act(() => editor.select(from, to));
const button = (name: string | RegExp) => screen.getByRole("button", { name });
const press = (name: string | RegExp) => fireEvent.click(button(name), { detail: 1 });
const entries = () =>
  [...screen.getByRole("menu").querySelectorAll('[role^="menuitem"]')].map(
    (item) => item.textContent,
  );
const pick = (name: string) =>
  fireEvent.click(within(screen.getByRole("menu")).getByText(name), { detail: 1 });
const texts = (editor: Editor) => editor.state.doc.content.content.map((node) => node.textContent);
const names = (editor: Editor) => undoSteps(editor.state).map((step) => step.name);
const data = (types: Record<string, string>, files: File[] = []) =>
  ({ getData: (type: string) => types[type] ?? "", files, items: [], types: [] }) as never;
const RED = {
  "text/html": '<p><b style="color:#ff0000">Red</b> word</p>',
  "text/plain": "Red word",
};
const paste = (editor: Editor, types: Record<string, string> = RED, mode?: PasteMode) =>
  act(() => editor.storyView?.paste?.(data(types), mode));

describe("the list of undo steps (52.2)", () => {
  it("names what the ribbon did, and undoes back to a step", () => {
    const editor = open();
    select(editor, 1, 4);
    press("Bold");
    press("Center");
    fireEvent.change(screen.getByRole("combobox", { name: "Font size" }), {
      target: { value: "24" },
    });
    fireEvent.click(screen.getByRole("tab", { name: "Layout" }));
    press("Orientation");
    pick("Landscape");
    expect(names(editor)).toEqual(["Orientation", "Font size", "Center", "Bold"]);
    fireEvent.click(screen.getByRole("tab", { name: "Home" }));
    press("Undo back to");
    expect(entries()).toEqual(["Orientation", "Font size", "Center", "Bold"]);
    pick("Center");
    expect(names(editor)).toEqual(["Bold"]);
    expect(document.activeElement?.closest(".foli-content")).not.toBeNull();
  });

  it("names a dialog's change by the dialog", () => {
    const editor = open();
    select(editor, 1, 4);
    run(editor, openDialog("tabs"));
    const dialog = screen.getByRole("dialog", { name: "Tabs" });
    fireEvent.change(within(dialog).getByRole("textbox", { name: /Tab stop position/ }), {
      target: { value: "2" },
    });
    fireEvent.click(within(dialog).getByRole("button", { name: "OK" }));
    expect(names(editor)).toEqual(["Tabs"]);
    // Repeat makes it in another paragraph.
    select(editor, 11, 11);
    run(editor, repeat);
    expect(editor.getDocument().content.content?.[1]?.attrs?.tabs).toEqual(
      editor.getDocument().content.content?.[0]?.attrs?.tabs,
    );
  });

  it("shows only this user's steps, right while others' changes arrive with it open", () => {
    const [a, b] = [1, 2].map((clientID) =>
      createEditor({ document: word(p("One"), p("Two")), plugins: [collab({ clientID })] }),
    ) as [Editor, Editor];
    const send = (from: Editor, to: Editor) => {
      const sent = sendableSteps(from.state);
      if (!sent) return;
      const steps = sent.steps.map((step) =>
        Step.fromJSON(to.state.schema, JSON.parse(JSON.stringify(step.toJSON()))),
      );
      const ids = steps.map(() => sent.clientID);
      from.dispatch(receiveTransaction(from.state, sent.steps, ids));
      to.dispatch(receiveTransaction(to.state, steps, ids));
    };
    render(<FoliToolbar editor={a} tabs={wordRibbonTabs} />);
    act(() => a.select(4));
    run(a, insertText("!"));
    act(() => send(a, b));
    act(() => a.select(1, 4));
    press("Bold");
    act(() => send(a, b));
    press("Undo back to");
    expect(entries()).toEqual(["Bold", "Typing"]);
    b.select(10);
    b.run(insertText(" theirs"));
    act(() => send(b, a));
    expect(entries()).toEqual(["Bold", "Typing"]);
    pick("Typing");
    expect(texts(a)).toEqual(["One", "Two theirs"]);
    expect(names(a)).toEqual([]);
  });

  it("cannot be opened with nothing to undo", () => {
    open();
    expect(button("Undo back to").getAttribute("aria-disabled")).toBe("true");
  });
});

describe("paste options (52.4)", () => {
  it("switches the paste in place from its button, opened by Alt+Shift+F10", async () => {
    const editor = open();
    select(editor, 5, 5);
    paste(editor);
    await waitFor(() =>
      expect(document.querySelector(".foli-change-options button")).not.toBeNull(),
    );
    const steps = names(editor).length;
    const content = document.querySelector(".foli-content") as HTMLElement;
    fireEvent.keyDown(content, { key: "F10", altKey: true, shiftKey: true });
    expect(entries()).toEqual([
      "Keep source formatting",
      "Use destination styles",
      "Merge formatting",
      "Keep text only",
      "Use as default",
    ]);
    expect(
      screen
        .getByRole("menuitemcheckbox", { name: "Use destination styles" })
        .getAttribute("aria-checked"),
    ).toBe("true");
    pick("Keep text only");
    expect(texts(editor)[0]).toBe("One Red wordtwo");
    expect(JSON.stringify(editor.getDocument().content)).not.toContain("bold");
    expect(names(editor).length).toBe(steps);
    expect(names(editor)[0]).toBe("Paste");
    // Repeat has nothing to make again.
    const { doc } = editor.state;
    run(editor, repeat);
    expect(editor.state.doc).toBe(doc);
    // Typing takes the offer away.
    run(editor, insertText("x"));
    expect(document.querySelector(".foli-change-options button")).toBeNull();
  });

  it("goes with Escape, the document focused", async () => {
    const editor = open();
    paste(editor);
    await waitFor(() =>
      expect(document.querySelector(".foli-change-options button")).not.toBeNull(),
    );
    const shown = document.querySelector(".foli-change-options button") as HTMLElement;
    act(() => shown.focus());
    fireEvent.keyDown(shown, { key: "Escape" });
    expect(document.querySelector(".foli-change-options button")).toBeNull();
    expect(document.activeElement?.closest(".foli-content")).not.toBeNull();
  });

  it("makes a look the default, kept by the app and over another layout", async () => {
    const onPasteModeChange = vi.fn();
    const editor = open({ onPasteModeChange });
    paste(editor, RED, "text");
    await waitFor(() =>
      expect(document.querySelector(".foli-change-options button")).not.toBeNull(),
    );
    fireEvent.click(document.querySelector(".foli-change-options button") as HTMLElement, {
      detail: 1,
    });
    pick("Use as default");
    expect(onPasteModeChange).toHaveBeenCalledWith("text");
    paste(editor);
    expect(JSON.stringify(editor.getDocument().content)).not.toContain("bold");
    fireEvent.click(screen.getByRole("tab", { name: "View" }));
    press("Web Layout");
    paste(editor);
    expect(JSON.stringify(editor.getDocument().content)).not.toContain("bold");
  });

  it("pastes as the app's default", () => {
    const editor = open({ pasteMode: "text" });
    paste(editor);
    expect(JSON.stringify(editor.getDocument().content)).not.toContain("bold");
  });

  it("is not there for who cannot change the text, nor when the app has none", async () => {
    const editor = open({ changeOptions: false });
    paste(editor);
    await act(() => new Promise((resolve) => setTimeout(resolve, 40)));
    expect(document.querySelector(".foli-change-options")).toBeNull();
  });
});

describe("Paste Special (52.4)", () => {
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
  const clipboard = (parts: Record<string, string>) => {
    vi.stubGlobal("DataTransfer", Data);
    const item = {
      types: Object.keys(parts),
      getType: async (type: string) =>
        type.startsWith("image/")
          ? new Blob([parts[type] as string], { type })
          : { text: async () => parts[type] },
    };
    Object.defineProperty(navigator, "clipboard", {
      configurable: true,
      value: { read: async () => [item] },
    });
  };
  const special = async (editor: Editor) => {
    fireEvent.keyDown(document.querySelector(".foli-content") as HTMLElement, {
      key: "v",
      code: "KeyV",
      ctrlKey: true,
      altKey: true,
    });
    if (!screen.queryByRole("dialog")) run(editor, openDialog("pasteSpecial"));
    const dialog = screen.getByRole("dialog", { name: "Paste Special" });
    await within(dialog).findByRole("group", { name: "Paste as" });
    return dialog;
  };

  it("offers what the clipboard holds and pastes as picked, by default from now on", async () => {
    clipboard({ ...RED, "image/png": "x" });
    const onPasteModeChange = vi.fn();
    const editor = open({ onPasteModeChange, plugins: [wordKeymap()] });
    select(editor, 5, 5);
    const dialog = await special(editor);
    expect(within(dialog).getAllByRole("radio").length).toBe(5);
    fireEvent.click(within(dialog).getByRole("radio", { name: "Keep text only" }));
    fireEvent.click(within(dialog).getByRole("checkbox", { name: "Use as default" }));
    fireEvent.click(within(dialog).getByRole("button", { name: "OK" }));
    expect(texts(editor)[0]).toBe("One Red wordtwo");
    expect(JSON.stringify(editor.getDocument().content)).not.toContain("bold");
    expect(onPasteModeChange).toHaveBeenCalledWith("text");
    expect(screen.queryByRole("dialog")).toBeNull();
  });

  it("offers the text alone when that is all, and says when there is nothing", async () => {
    clipboard({ "text/plain": "Hi" });
    const editor = open();
    const dialog = await special(editor);
    expect(within(dialog).getAllByRole("radio").length).toBe(1);
    fireEvent.keyDown(dialog, { key: "Escape" });
    clipboard({});
    run(editor, openDialog("pasteSpecial"));
    await screen.findByText("There is nothing to paste.");
    expect(screen.queryByRole("button", { name: "OK" })).toBeNull();
  });

  it("goes with the document it was opened in", async () => {
    clipboard(RED);
    const editor = open();
    await special(editor);
    act(() => editor.setDocument(word(p("Other"))));
    expect(screen.queryByRole("dialog")).toBeNull();
  });
});

describe("AutoFormat's button (52.5)", () => {
  /** As the view does for what the keyboard types. */
  const type = (editor: Editor, text: string) =>
    act(() => {
      for (const char of text)
        insertText(char)(editor.state, (tr) => editor.dispatch(tr.setMeta(typedText, char)));
    });
  const shown = () => document.querySelector<HTMLElement>(".foli-change-options button");

  it("takes the change back, or stops doing it", async () => {
    const onChange = vi.fn();
    const editor = open({ plugins: [autoFormat({ onChange })] }, p(""));
    type(editor, "* ");
    await waitFor(() => expect(shown()).not.toBeNull());
    fireEvent.click(shown() as HTMLElement, { detail: 1 });
    expect(entries()).toEqual(["Undo automatic formatting", "Stop making lists automatically"]);
    pick("Undo automatic formatting");
    expect(texts(editor)).toEqual(["* "]);
    await waitFor(() => expect(shown()).toBeNull());
    fireEvent.click(screen.getByRole("tab", { name: "Review" }));
    press("AutoFormat");
    expect(entries()[0]).toBe("Bulleted and numbered lists");
    pick("Bulleted and numbered lists");
    expect(onChange).toHaveBeenCalledWith(["lists"]);
  });

  it("is on the ribbon only with autoFormat()", () => {
    open();
    fireEvent.click(screen.getByRole("tab", { name: "Review" }));
    expect(screen.queryByRole("button", { name: "AutoFormat" })).toBeNull();
  });
});
