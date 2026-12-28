// @vitest-environment jsdom
import {
  changeStyle,
  createEditor,
  deleteStyle,
  documentStyles,
  type Editor,
  type FoliDocument,
  type NodeJSON,
  openDialog,
  openStyleDialog,
  setParagraphStyle,
  styleDefinition,
  stylesPaneShown,
  toggleFormattingPane,
  toggleStylesPane,
} from "@folijs/core";
import { act, cleanup, fireEvent, render, screen, waitFor, within } from "@testing-library/react";
import { afterEach, describe, expect, it } from "vitest";
import { FoliStyles, FoliToolbar, wordRibbonTabs } from "./index.js";
import { es } from "./locales/es.js";

/** Styles made and changed from the ribbon, the pane and their dialogs (Phase 50). */

afterEach(cleanup);

const p = (text: string, style?: string): NodeJSON => ({
  type: "paragraph",
  ...(style ? { attrs: { style } } : {}),
  content: [{ type: "text", text }],
});
const bold = { type: "bold" };
const word = (...content: NodeJSON[]): FoliDocument => ({
  schemaVersion: 5,
  section: {},
  defaults: {},
  styles: [
    { id: "Normal", type: "paragraph", name: "Normal", isDefault: true },
    { id: "A", type: "paragraph", name: "Alpha", basedOn: "Normal", run: [bold] },
    { id: "T", type: "character", name: "Term", run: [bold] },
  ],
  numbering: { abstracts: [], instances: [] },
  comments: [],
  content: { type: "doc", content },
});
const editorOf = (...content: NodeJSON[]) => createEditor({ document: word(...content) });
const definition = (editor: Editor, id: string) => styleDefinition(editor.state, id);
const button = (name: string | RegExp) => screen.getByRole("button", { name });
const press = (name: string | RegExp) => fireEvent.click(button(name), { detail: 1 });
const field = (name: string) => screen.getByLabelText(name) as HTMLInputElement;
const run = (editor: Editor, command: Parameters<Editor["run"]>[0]) =>
  act(() => {
    editor.run(command);
  });
const ribbon = (editor: Editor) =>
  render(<FoliToolbar editor={editor} tabs={wordRibbonTabs} label="Tools" />);

describe("New Style and Modify Style (50.4)", () => {
  it("changes a style: name, base, next, gallery and formatting, in one undo step", async () => {
    const editor = editorOf(p("One", "A"), p("Two"));
    const before = editor.getDocument();
    ribbon(editor);
    run(editor, openStyleDialog("A"));
    const dialog = screen.getByRole("dialog", { name: "Modify Style" });
    expect(document.activeElement).toBe(field("Name"));
    expect(field("Name").value).toBe("Alpha");
    fireEvent.change(field("Name"), { target: { value: "Beta" } });
    fireEvent.change(field("Style for following paragraph"), { target: { value: "Normal" } });
    fireEvent.click(field("Add to the Styles gallery"));
    // Word's own dialog, on the style's formatting.
    press("Paragraph…");
    expect(dialog.hidden).toBe(true);
    fireEvent.change(field("Alignment"), { target: { value: "center" } });
    press("Close");
    expect(dialog.hidden).toBe(false);
    await waitFor(() => expect(document.activeElement).toBe(button("Paragraph…")));
    const sample = within(dialog).getByRole("img", { name: "Preview" }).firstElementChild;
    expect((sample as HTMLElement).style.textAlign).toBe("center");
    expect(editor.getDocument()).toEqual(before);
    press("OK");
    expect(screen.queryByRole("dialog")).toBeNull();
    expect(definition(editor, "A")).toEqual({
      name: "Beta",
      basedOn: "Normal",
      next: "Normal",
      quick: false,
      paragraph: { justification: "center" },
      run: [bold],
    });
    act(() => {
      editor.commands.undo();
    });
    expect(editor.getDocument()).toEqual(before);
  });

  it("keeps what someone else changed meanwhile, and says so when the style has gone", () => {
    const editor = editorOf(p("One", "A"));
    ribbon(editor);
    run(editor, openStyleDialog("A"));
    fireEvent.change(field("Name"), { target: { value: "Beta" } });
    run(editor, changeStyle("A", { paragraph: { keepNext: true } }));
    press("OK");
    expect(definition(editor, "A")).toMatchObject({ name: "Beta", paragraph: { keepNext: true } });
    run(editor, openStyleDialog("A"));
    fireEvent.change(field("Name"), { target: { value: "Gamma" } });
    run(editor, deleteStyle("A"));
    press("OK");
    expect(screen.getByRole("alert").textContent).toBe("The style is no longer in the document.");
    // Another document: the dialog is not about it.
    act(() => editor.setDocument(word(p("Other"))));
    expect(screen.queryByRole("dialog")).toBeNull();
  });

  it("closes when the app shows another editor: it is not about that document's style", () => {
    const [editor, other] = [editorOf(p("One", "A")), editorOf(p("Other", "A"))];
    const { rerender } = ribbon(editor);
    run(editor, openStyleDialog("A"));
    fireEvent.change(field("Name"), { target: { value: "Beta" } });
    rerender(<FoliToolbar editor={other} tabs={wordRibbonTabs} label="Tools" />);
    expect(screen.queryByRole("dialog")).toBeNull();
    expect(definition(other, "A")?.name).toBe("Alpha");
  });

  it("a new one is for the header it was opened in, and closes with it; a change of one stays", () => {
    const document = {
      ...word(p("One")),
      section: { headers: { default: "h" } },
      stories: {
        h: { kind: "header", content: { type: "doc", content: [p("Head", "A")] } },
      },
    } as FoliDocument;
    for (const [open, name, stays] of [
      [openDialog("style"), "New Style", false],
      [openStyleDialog("A"), "Modify Style", true],
    ] as const) {
      const editor = createEditor({ document });
      const view = { open: { id: "h", side: "header", variant: "default", section: 0 } as unknown };
      editor.storyView = view as unknown as Editor["storyView"];
      ribbon(editor);
      run(editor.story("h") as Editor, open);
      expect(screen.getByRole("dialog", { name })).toBeTruthy();
      act(() => {
        view.open = null;
        editor.markSaved();
      });
      expect(screen.queryByRole("dialog", { name }) !== null).toBe(stays);
      cleanup();
    }
  });

  it("a new one stays open while someone else writes, for the text it was opened on", () => {
    const editor = editorOf(p("One"), p("Two"));
    editor.select(6, 9);
    ribbon(editor);
    run(editor, openDialog("style"));
    fireEvent.change(field("Name"), { target: { value: "Mine" } });
    run(editor, (state, dispatch) => {
      dispatch?.(state.tr.insertText("More ", 1));
      return true;
    });
    expect(field("Name").value).toBe("Mine");
    press("OK");
    const mine = documentStyles(editor.state).find((s) => s.name === "Mine")?.id;
    expect(editor.getDocument().content.content?.map((n) => n.attrs?.style)).toEqual([
      undefined,
      mine,
    ]);
    // Another selection is another start.
    run(editor, openDialog("style"));
    act(() => editor.select(1));
    expect(screen.queryByRole("dialog")).toBeNull();
  });

  it("a new one closes when what it was opened on is not what is selected any more", () => {
    const opened = (at: number) => {
      cleanup();
      const editor = editorOf(p("First one"), p("Second two"), p("Third three"));
      editor.select(1, 10);
      act(() => {
        editor.commands.toggleMark("bold");
      });
      editor.select(at);
      ribbon(editor);
      run(editor, openDialog("style"));
      fireEvent.change(field("Name"), { target: { value: "Mine" } });
      return editor;
    };
    const change = (editor: Editor, build: (tr: Editor["state"]["tr"]) => unknown) =>
      run(editor, (state, dispatch) => {
        const tr = state.tr;
        build(tr);
        dispatch?.(tr);
        return true;
      });
    const open = () => screen.queryByRole("dialog") !== null;
    // First one: 0 to 11, Second two: 11 to 23, Third three: 23 to 36.
    const undone = opened(26);
    press("Undo");
    expect(open()).toBe(false);
    expect(documentStyles(undone.state).some((s) => s.name === "Mine")).toBe(false);
    for (const [from, to] of [
      // Its paragraph, alone and with the one after; its text with the end of the one before.
      [11, 23],
      [11, 36],
      [10, 22],
    ] as const) {
      const editor = opened(14);
      change(editor, (tr) => tr.delete(from, to));
      expect(open(), `${from}-${to}`).toBe(false);
    }
    // Its text, a split, a join: still the paragraph, or its text.
    for (const build of [
      (tr: Editor["state"]["tr"]) => tr.delete(12, 22),
      (tr: Editor["state"]["tr"]) => tr.split(16),
      (tr: Editor["state"]["tr"]) => tr.join(11),
    ]) {
      const editor = opened(14);
      change(editor, build);
      expect(open()).toBe(true);
      press("OK");
      const mine = documentStyles(editor.state).find((s) => s.name === "Mine")?.id;
      expect(editor.state.selection.$from.parent.attrs.style).toBe(mine);
    }
  });

  it("a new one for text of two paragraphs closes when one of them is deleted, in a header too", () => {
    const texts = () => [p("First one"), p("Second two"), p("Third three"), p("Fourth")];
    // First one: 0 to 11, Second two: 11 to 23, Third three: 23 to 36.
    for (const inHeader of [false, true])
      for (const [what, stays, build] of [
        ["deleted whole", false, (tr) => tr.delete(23, 36)],
        ["deleted in part", true, (tr) => tr.delete(24, 30)],
        ["split", true, (tr) => tr.split(16)],
        ["joined", true, (tr) => tr.join(23)],
        ["typed at the end", true, (tr) => tr.insertText(" more", 35)],
      ] as [string, boolean, (tr: Editor["state"]["tr"]) => unknown][]) {
        const body = createEditor({
          document: {
            ...word(...(inHeader ? [p("Body")] : texts())),
            section: { headers: { default: "h" } },
            stories: { h: { kind: "header", content: { type: "doc", content: texts() } } },
          } as FoliDocument,
        });
        if (inHeader)
          body.storyView = {
            open: { id: "h", side: "header", variant: "default", section: 0 },
          } as unknown as Editor["storyView"];
        const editor = inHeader ? (body.story("h") as Editor) : body;
        editor.select(14, 28);
        ribbon(body);
        run(editor, openDialog("style"));
        fireEvent.change(field("Name"), { target: { value: "Mine" } });
        run(editor, (state, dispatch) => {
          const tr = state.tr;
          build(tr);
          dispatch?.(tr);
          return true;
        });
        expect(screen.queryByRole("dialog") !== null, `${what}, header: ${inHeader}`).toBe(stays);
        cleanup();
      }
  });

  it("keeps what was set when the type is another", () => {
    const editor = editorOf(p("One", "A"));
    ribbon(editor);
    run(editor, openDialog("style"));
    const type = (value: string) => fireEvent.change(field("Style type"), { target: { value } });
    fireEvent.change(field("Name"), { target: { value: "Mine" } });
    fireEvent.change(field("Style based on"), { target: { value: "Normal" } });
    fireEvent.change(field("Style for following paragraph"), { target: { value: "A" } });
    press("Paragraph…");
    fireEvent.change(field("Alignment"), { target: { value: "center" } });
    press("Close");
    press("Font…");
    const font = within(screen.getByRole("dialog", { name: "Font" }));
    fireEvent.click(font.getByLabelText("Strikethrough"));
    press("Close");
    type("paragraph");
    expect(field("Style based on").value).toBe("Normal");
    // As a character style its text formatting; back again, the paragraph's too.
    type("character");
    expect(field("Style based on").value).toBe("");
    type("paragraph");
    press("OK");
    const id = documentStyles(editor.state).find((s) => s.name === "Mine")?.id as string;
    expect(definition(editor, id)).toMatchObject({
      basedOn: "Normal",
      next: "A",
      paragraph: { justification: "center" },
      run: [{ type: "strike" }],
    });
  });

  it("makes a style from the selection and puts it there; a name must be free", () => {
    const editor = editorOf(p("One"), p("Two"));
    editor.select(1, 4);
    ribbon(editor);
    run(editor, openDialog("style"));
    expect(screen.getByRole("dialog", { name: "New Style" })).toBeTruthy();
    expect(field("Name").value).toBe("Style1");
    for (const [name, said] of [
      ["", "Give the style a name."],
      ["alpha", "Another style has that name."],
      ["Heading 1", "That name is one of Word's own styles'."],
      ["a;b", /cannot have braces/],
    ] as const) {
      fireEvent.change(field("Name"), { target: { value: name } });
      press("OK");
      expect(screen.getByRole("alert").textContent).toMatch(said);
      expect(field("Name").getAttribute("aria-invalid")).toBe("true");
    }
    fireEvent.change(field("Name"), { target: { value: "Mine" } });
    fireEvent.change(field("Style type"), { target: { value: "character" } });
    expect(screen.queryByLabelText("Style for following paragraph")).toBeNull();
    expect(screen.queryByRole("button", { name: "Paragraph…" })).toBeNull();
    fireEvent.change(field("Style type"), { target: { value: "linked" } });
    press("OK");
    const mine = documentStyles(editor.state).find((s) => s.name === "Mine");
    expect(mine).toMatchObject({ type: "paragraph", basedOn: "Normal", quick: true });
    expect(mine?.linked).toBeTruthy();
    expect(editor.state.doc.child(0).attrs.style).toBe(mine?.id);
  });

  it("does not offer a base that would lead back, nor another name for Word's own", () => {
    const editor = editorOf(p("One", "A"));
    run(editor, changeStyle("Title", { basedOn: "A" }));
    ribbon(editor);
    run(editor, openStyleDialog("A"));
    const bases = [...(field("Style based on") as unknown as HTMLSelectElement).options];
    expect(bases.map((o) => o.text)).toEqual(["(no style)", "Normal"]);
    fireEvent.keyDown(field("Name"), { key: "Escape" });
    run(editor, openStyleDialog("Title"));
    expect(field("Name").readOnly).toBe(true);
    press("Cancel");
    run(editor, openStyleDialog("Normal"));
    expect(field("Style based on").disabled).toBe(true);
  });
});

describe("the Styles pane (50.5)", () => {
  it("opens from the ribbon's corner and its key, and gives the document the focus back", () => {
    const editor = editorOf(p("One"));
    ribbon(editor);
    press("Styles pane");
    expect(stylesPaneShown(editor.state)).toBe(true);
    expect(button("Styles pane").getAttribute("aria-pressed")).toBe("true");
    act(() => {
      expect(editor.handleKey("Mod-Alt-Shift-s")).toBe(true);
    });
    expect(stylesPaneShown(editor.state)).toBe(false);
  });

  it("lists recommended styles, those in use or all, marks the current, applies one", () => {
    const editor = editorOf(p("One", "A"), p("Two"));
    render(<FoliStyles editor={editor} />);
    expect(screen.queryByRole("list")).toBeNull();
    run(editor, toggleStylesPane);
    const names = () =>
      within(screen.getByRole("list", { name: "Styles" }))
        .getAllByRole("button")
        .filter((b) => !b.hasAttribute("aria-haspopup"))
        .map((b) => b.firstElementChild?.textContent);
    expect(names()).toContain("Title");
    expect(names()).not.toContain("Heading 9");
    fireEvent.change(field("Show"), { target: { value: "used" } });
    expect(names()).toEqual(["Alpha", "Normal"]);
    expect(button("Alpha").getAttribute("aria-current")).toBe("true");
    fireEvent.change(field("Show"), { target: { value: "all" } });
    expect(names()).toContain("Heading 9");
    press("Normal");
    expect(editor.state.doc.child(0).attrs.style).toBeNull();
    expect(button("Normal").getAttribute("aria-current")).toBe("true");
    // One tab stop; the arrows move, and go to the row's menu.
    const list = screen.getByRole("list", { name: "Styles" });
    expect(list.querySelectorAll('[tabindex="0"]')).toHaveLength(1);
    fireEvent.keyDown(list, { key: "ArrowDown" });
    expect(document.activeElement?.firstElementChild?.textContent).toBe("Term");
    fireEvent.keyDown(list, { key: "ArrowRight" });
    expect(document.activeElement?.getAttribute("aria-label")).toBe("Term, more options");
  });

  it("a style's menu: update to match, in the gallery or not, delete (not Word's own)", () => {
    const editor = editorOf(p("One", "A"), p("Two"));
    render(<FoliStyles editor={editor} dialogs={false} />);
    run(editor, toggleStylesPane);
    expect(screen.queryByRole("button", { name: "New Style…" })).toBeNull();
    fireEvent.change(field("Show"), { target: { value: "all" } });
    const entries = (name: string) => {
      fireEvent.click(button(`${name}, more options`));
      return within(screen.getByRole("menu", { name: "Style options" }))
        .getAllByRole("menuitem")
        .map((i) => i.textContent);
    };
    expect(entries("Normal")).toEqual([
      "Update Normal to match the selection",
      "Remove from the Styles gallery",
    ]);
    fireEvent.keyDown(document.activeElement as Element, { key: "Escape" });
    // The selection is in it, and has nothing of its own to give it.
    expect(entries("Alpha")).toEqual(["Remove from the Styles gallery", "Delete Alpha"]);
    fireEvent.click(screen.getByRole("menuitem", { name: "Remove from the Styles gallery" }));
    expect(definition(editor, "A")?.quick).toBe(false);
    entries("Alpha");
    fireEvent.click(screen.getByRole("menuitem", { name: "Delete Alpha" }));
    expect(definition(editor, "A")).toBeNull();
    expect(screen.queryByRole("button", { name: "Alpha, more options" })).toBeNull();
    // The focus was on what is gone: the next row has it.
    const rows = [...document.querySelectorAll(".foli-styles-item")];
    expect(rows).toContain(document.activeElement);
    expect((document.activeElement as HTMLElement).tabIndex).toBe(0);
  });

  it("the gallery's right-click menu is the style's, and one taken out of it leaves it", () => {
    const editor = editorOf(p("One"), p("Two"));
    ribbon(editor);
    const title = () => screen.queryByRole("option", { name: "Title" });
    fireEvent.contextMenu(title() as Element, { clientX: 5, clientY: 5 });
    fireEvent.click(screen.getByRole("menuitem", { name: "Remove from the Styles gallery" }));
    expect(title()).toBeNull();
    fireEvent.contextMenu(screen.getByRole("option", { name: "Heading 1" }), {
      clientX: 5,
      clientY: 5,
    });
    fireEvent.click(screen.getByRole("menuitem", { name: "Modify…" }));
    expect(field("Name").value).toBe("Heading 1");
  });

  it("is not there in a document that cannot change, and speaks the locale's language", () => {
    const editor = editorOf(p("One"));
    editor.run(toggleStylesPane);
    const { rerender } = render(<FoliStyles editor={editor} readOnly />);
    expect(screen.queryByRole("region")).toBeNull();
    rerender(<FoliStyles editor={editor} messages={es.messages as never} />);
    expect(screen.getByRole("region", { name: "Estilos" })).toBeTruthy();
    expect(screen.getByRole("button", { name: "Título 1" })).toBeTruthy();
  });
});

describe("what is applied here (50.6)", () => {
  it("says what comes from the styles and what is direct, and clears each alone", () => {
    const editor = createEditor({
      document: word({
        type: "paragraph",
        attrs: { style: "A", justification: "center", keepNext: true },
        content: [
          {
            type: "text",
            text: "One",
            marks: [
              { type: "characterStyle", attrs: { id: "T" } },
              { type: "fontSize", attrs: { value: 28 } },
              { type: "italic" },
            ],
          },
        ],
      }),
    });
    editor.select(1, 4);
    render(<FoliStyles editor={editor} />);
    run(editor, toggleFormattingPane);
    const pane = screen.getByRole("region", { name: "Applied formatting" });
    const said = () => [...pane.querySelectorAll("dd:nth-of-type(1)")].map((e) => e.textContent);
    expect(said()).toEqual(["Alpha", "Alignment, Keep with next", "Term", "Italic, Size: 14 pt"]);
    press("Clear the character style");
    expect(said()[2]).toBe("None");
    expect(button("Clear the character style").getAttribute("aria-disabled")).toBe("true");
    press("Clear the text formatting");
    press("Clear the paragraph formatting");
    expect(said()).toEqual(["Alpha", "None", "None", "None"]);
    press("Clear the paragraph style");
    expect(said()[0]).toBe("Normal");
    run(editor, setParagraphStyle("A"));
    expect(said()[0]).toBe("Alpha");
  });

  it("says what is off, what is for other scripts and what only some of the selection has", () => {
    const paragraph = (attrs: object, ...marks: object[]) =>
      ({
        type: "paragraph",
        attrs,
        content: [{ type: "text", text: "One", marks }],
      }) as NodeJSON;
    const applied = (...content: NodeJSON[]) => {
      cleanup();
      const editor = createEditor({ document: word(...content) });
      editor.select(1, editor.state.doc.content.size - 1);
      render(<FoliStyles editor={editor} />);
      run(editor, toggleFormattingPane);
      const pane = screen.getByRole("region", { name: "Applied formatting" });
      return [...pane.querySelectorAll("dd:nth-of-type(1)")].map((e) => e.textContent);
    };
    expect(
      applied(
        paragraph(
          { numbering: { id: 0, level: 0 }, keepNext: false },
          { type: "underline", attrs: { style: "none" } },
          { type: "highlight", attrs: { value: "none" } },
        ),
      ),
    ).toEqual([
      "Normal",
      "Keep with next: Off, Numbering: Off",
      "None",
      "Underline: Off, Highlight: Off",
    ]);
    expect(
      applied(
        paragraph(
          {},
          { type: "bold", attrs: { value: null, complexScript: true } },
          { type: "fontSize", attrs: { value: null, complexScript: 28 } },
          { type: "font", attrs: { cs: "Arial" } },
        ),
      ),
    ).toEqual(["Normal", "None", "None", "Other formatting"]);
    expect(
      applied(
        paragraph(
          { justification: "center" },
          { type: "bold" },
          { type: "characterStyle", attrs: { id: "T" } },
        ),
        paragraph({ style: "A" }, { type: "italic" }),
      ),
    ).toEqual([
      "(several)",
      "Alignment: (several)",
      "(several)",
      "Bold: (several), Italic: (several)",
    ]);
    // Read aloud when a button here changed it, not at each move of the caret.
    const live = () => document.querySelector(".foli-styles-applied")?.getAttribute("aria-live");
    expect(live()).toBe("off");
    act(() => button("Clear the text formatting").focus());
    expect(live()).toBe("polite");
  });
});
