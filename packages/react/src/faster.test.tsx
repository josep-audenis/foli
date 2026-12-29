// @vitest-environment jsdom
/** Phase 52 in the UI: the list of undo steps, Repeat, the paste's looks, AutoFormat's button. */
import {
  autoFormat,
  collab,
  createEditor,
  type Editor,
  type FoliDocument,
  insertShape,
  insertTable,
  insertText,
  type NodeJSON,
  openDialog,
  openLinkEditor,
  type PasteMode,
  receiveTransaction,
  repeat,
  Selection,
  Step,
  sendableSteps,
  typedText,
  undo,
  undoDepth,
  undoSteps,
  wordKeymap,
} from "@folijs/core";
import { act, cleanup, fireEvent, render, screen, waitFor, within } from "@testing-library/react";
import { createRef } from "react";
import { afterEach, beforeAll, describe, expect, it, vi } from "vitest";
import { commandsOf } from "./FoliToolbar.js";
import { FoliEditor, type FoliEditorHandle, FoliToolbar, wordRibbonTabs } from "./index.js";
import { toolbarMessages } from "./messages.js";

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

describe("Repeat from the ribbon (52.3)", () => {
  // Every command of the ribbon the selection allows, not a list of the ones thought of.
  it.each(["text", "table", "shape"])(
    "turns no toggle back, and every step has a name of the interface: in %s",
    (where) => {
      const editor = createEditor({ document: word(p("One two three"), p("Four")) });
      render(<FoliToolbar editor={editor} tabs={wordRibbonTabs} comments />);
      act(() => {
        editor.select(where === "text" ? 1 : 2, where === "text" ? 8 : 2);
        if (where === "table") editor.run(insertTable(3, 3));
        if (where === "shape") editor.run(insertShape("rect"));
      });
      const [start, { selection }] = [undoDepth(editor.state), editor.state];
      const messages = new Set<string>(toolbarMessages);
      const back: string[] = [];
      const unnamed: string[] = [];
      let toggles = 0;
      // The fonts and sizes are one command each: some of them will do. No clipboard here.
      const all = commandsOf(editor).filter(
        ({ key }) => !/^(font|size)\/.*[aeiou0]|^(paste|cut|copy|undo)/i.test(key),
      );
      for (const command of all) {
        act(() => {
          while (undoDepth(editor.state) > start) editor.run(undo);
          const { tr } = editor.state;
          editor.dispatch(tr.setSelection(Selection.fromJSON(tr.doc, selection.toJSON())));
        });
        const on = () => command.on?.();
        const was = on();
        if (!command.enabled()) continue;
        act(() => command.run());
        // A dialog's, or one of the view's: nothing to repeat.
        if (undoDepth(editor.state) === start) continue;
        const [name = ""] = names(editor);
        if (!messages.has(name)) unnamed.push(`${command.key}: ${name}`);
        const made = on();
        if (made === undefined || made === was) continue;
        toggles++;
        run(editor, repeat);
        if (on() !== made) back.push(command.key);
        // Turned the other way by hand, Repeat keeps to that too.
        act(() => command.run());
        const next = on();
        run(editor, repeat);
        if (on() !== next) back.push(`${command.key}, the other way`);
      }
      expect(back).toEqual([]);
      expect(unnamed).toEqual([]);
      expect(toggles).toBeGreaterThan(where === "shape" ? 20 : 40);
    },
    30_000,
  );

  it("does it again elsewhere: a border by Ctrl+Y on another paragraph", () => {
    const editor = open();
    select(editor, 1, 1);
    act(() =>
      commandsOf(editor)
        .find((c) => c.key === "borders/border-bottom")
        ?.run(),
    );
    const borders = () =>
      editor.getDocument().content.content?.map((b) => JSON.stringify(b).includes("bottom"));
    const redo = () =>
      fireEvent.keyDown(document.querySelector(".foli-content") as HTMLElement, {
        key: "y",
        code: "KeyY",
        ctrlKey: true,
      });
    redo();
    expect(borders()).toEqual([true, false]);
    select(editor, 10, 10);
    redo();
    expect(borders()).toEqual([true, true]);
  });

  it("names a break, a cover page, an equation and a date by what they are", () => {
    const editor = open();
    const named = (key: string) => {
      act(() =>
        commandsOf(editor)
          .find((c) => c.key === key)
          ?.run(),
      );
      return names(editor)[0];
    };
    expect(named("breaks/breakContinuous")).toBe("Breaks");
    expect(named("coverPage/cover-Sidebar")).toBe("Cover page");
    expect(named("equation/equation-0")).toBe("Equation");
    expect(named("fields/date")).toBe("Date and time");
    expect(named("header/firstPage")).toBe("Different first page");
    expect(named("coverPage/removeCoverPage")).toBe("Remove Current Cover Page");
  });

  it("leaves a cross-reference to a heading alone: its place is another's by then", () => {
    const heading = { ...p("Costs"), attrs: { style: "Heading1" } };
    const document = word(heading, p("See "), p("And "));
    const editor = createEditor({
      document: {
        ...document,
        styles: [
          ...(document.styles ?? []),
          {
            id: "Heading1",
            type: "paragraph",
            name: "heading 1",
            paragraph: { outlineLevel: 0 },
          },
        ],
      },
    });
    render(<FoliToolbar editor={editor} tabs={wordRibbonTabs} />);
    select(editor, 12, 12);
    act(() =>
      commandsOf(editor)
        .find((c) => c.key === "crossReference")
        ?.run(),
    );
    fireEvent.submit(screen.getByRole("dialog").querySelector("form") as HTMLElement);
    expect(names(editor)).toEqual(["Cross-reference"]);
    const { doc } = editor.state;
    run(editor, repeat);
    expect(editor.state.doc).toBe(doc);
  });
});

/** What someone else wrote, arriving here, once they have what was made here. */
const others = (editor: Editor, change: (tr: Editor["state"]["tr"]) => void) => {
  const sent = sendableSteps(editor.state);
  if (sent) {
    const mine = sent.steps.map(() => sent.clientID);
    act(() => editor.dispatch(receiveTransaction(editor.state, sent.steps, mine)));
  }
  const { tr } = editor.state;
  change(tr);
  act(() =>
    editor.dispatch(
      receiveTransaction(
        editor.state,
        tr.steps,
        tr.steps.map(() => "2"),
      ),
    ),
  );
};
const drawn = () => act(() => new Promise((resolve) => setTimeout(resolve, 40)));
const optionsButton = () => document.querySelector<HTMLElement>(".foli-change-options button");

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
    await drawn();
    expect(document.querySelector(".foli-change-options")).toBeNull();
    cleanup();
    // Shown, then the document may only be commented on, or read.
    for (const props of [{ commentOnly: true }, { readOnly: true }]) {
      const ref = createRef<FoliEditorHandle>();
      const content = word(p("One two"));
      const of = (more: object) => <FoliEditor ref={ref} initialContent={content} {...more} />;
      const { rerender } = render(of({}));
      paste((ref.current as FoliEditorHandle).editor);
      await waitFor(() => expect(optionsButton()).not.toBeNull());
      rerender(of(props));
      await drawn();
      expect(optionsButton()).toBeNull();
      cleanup();
    }
  });

  it("gives the document the focus it had when others end the offer, and takes no one's", async () => {
    const editor = open({ plugins: [collab({ clientID: "1" })] });
    for (const inMenu of [true, false]) {
      select(editor, 5, 5);
      paste(editor);
      await waitFor(() => expect(optionsButton()).not.toBeNull());
      const elsewhere = button("Bold");
      if (inMenu) fireEvent.click(optionsButton() as HTMLElement, { detail: 0 });
      else act(() => elsewhere.focus());
      others(editor, (tr) => tr.insertText("Z", 7));
      await waitFor(() => expect(optionsButton()).toBeNull());
      if (inMenu) expect(document.activeElement?.closest(".foli-content")).not.toBeNull();
      else expect(document.activeElement).toBe(elsewhere);
    }
  });

  it("opens no link dialog of its own where there is no toolbar", async () => {
    const editor = open({ toolbar: false });
    select(editor, 5, 5);
    paste(editor);
    await waitFor(() => expect(optionsButton()).not.toBeNull());
    run(editor, openLinkEditor);
    expect(screen.queryByRole("dialog")).toBeNull();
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

  it("put away stays away while others write above", async () => {
    const editor = open(
      { plugins: [collab({ clientID: "1" }), autoFormat()] },
      p("Top"),
      p(""),
      p("End"),
    );
    select(editor, 6, 6);
    type(editor, "* ");
    await waitFor(() => expect(optionsButton()).not.toBeNull());
    act(() => optionsButton()?.focus());
    fireEvent.keyDown(optionsButton() as HTMLElement, { key: "Escape" });
    expect(optionsButton()).toBeNull();
    others(editor, (tr) => tr.insertText("X", 1));
    await drawn();
    expect(optionsButton()).toBeNull();
    // The next one is offered.
    type(editor, "(c)");
    await waitFor(() => expect(optionsButton()).not.toBeNull());
  });

  it("is on the ribbon only with autoFormat()", () => {
    open();
    fireEvent.click(screen.getByRole("tab", { name: "Review" }));
    expect(screen.queryByRole("button", { name: "AutoFormat" })).toBeNull();
  });
});
