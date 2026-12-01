// @vitest-environment jsdom
import {
  createEditor,
  defaultTabStop,
  type FoliDocument,
  fontSizeAt,
  type OpenStory,
  openDialog,
  runPositionAt,
  setMirrorMargins,
  setParagraphFlags,
  undo,
} from "@folijs/core";
import { act, cleanup, fireEvent, render, screen, within } from "@testing-library/react";
import { afterEach, describe, expect, it, vi } from "vitest";
import { FoliToolbar, wordRibbonTabs } from "./index.js";
import { defaultUnit, formatLength, parseLength } from "./units.js";

const paragraph = (text: string, attrs?: Record<string, unknown>) => ({
  type: "paragraph",
  ...(attrs ? { attrs } : {}),
  content: [{ type: "text", text }],
});
const documentOf = (...content: object[]): FoliDocument => ({
  schemaVersion: 5,
  section: {},
  defaults: { run: [{ type: "fontSize", attrs: { value: 22 } }] },
  styles: [{ id: "Normal", type: "paragraph", name: "Normal", isDefault: true }],
  numbering: { abstracts: [], instances: [] },
  comments: [],
  content: { type: "doc", content: content as never },
});

afterEach(cleanup);

describe("units", () => {
  it("shows and reads lengths as Word's boxes do", () => {
    expect(formatLength(720, "in")).toBe('0.5"');
    expect(formatLength(567, "cm")).toBe("1 cm");
    expect(formatLength(120, "pt")).toBe("6 pt");
    expect(parseLength("0.5", "in")).toBe(720);
    expect(parseLength('1"', "cm")).toBe(1440);
    expect(parseLength("2,54 cm", "in")).toBe(1440);
    expect(parseLength("12 pt", "in")).toBe(240);
    expect(parseLength("-0.25", "in")).toBe(-360);
    expect(parseLength("", "in")).toBeNull();
    expect(parseLength("abc", "in")).toBeNull();
    expect(parseLength("1 km", "in")).toBeNull();
  });
});

describe("Paragraph dialog", () => {
  const open = (...content: object[]) => {
    const editor = createEditor({ document: documentOf(...content) });
    render(<FoliToolbar editor={editor} tabs={wordRibbonTabs} />);
    return editor;
  };
  const dialog = () => screen.getByRole("dialog", { name: "Paragraph" });
  const submit = () => fireEvent.submit(dialog().querySelector("form") as HTMLFormElement);
  const attrsOf = (editor: ReturnType<typeof open>, i = 0) =>
    editor.state.doc.child(i).attrs as Record<string, unknown>;

  it("opens from the Paragraph group's launcher and sets what was changed, in one undo step", () => {
    const editor = open(paragraph("one", { indent: { left: 720 } }));
    editor.select(2);
    fireEvent.click(
      screen.getAllByRole("button", { name: "Paragraph settings" })[0] as HTMLElement,
    );
    expect((within(dialog()).getByLabelText("Left") as HTMLInputElement).value).toBe('0.5"');
    fireEvent.change(within(dialog()).getByLabelText("Alignment"), { target: { value: "center" } });
    fireEvent.change(within(dialog()).getByLabelText("Special"), { target: { value: "hanging" } });
    fireEvent.change(within(dialog()).getByLabelText("By"), { target: { value: "0.25" } });
    fireEvent.change(within(dialog()).getByLabelText("Line spacing"), {
      target: { value: "exact" },
    });
    fireEvent.change(within(dialog()).getByLabelText("At"), { target: { value: "14 pt" } });
    fireEvent.click(screen.getByRole("tab", { name: "Line and Page Breaks" }));
    fireEvent.click(within(dialog()).getByLabelText("Keep with next"));
    submit();
    expect(screen.queryByRole("dialog")).toBeNull();
    expect(attrsOf(editor)).toMatchObject({
      justification: "center",
      indent: { left: 720, hanging: 360 },
      spacing: { line: 280, lineRule: "exact" },
      keepNext: true,
    });
    editor.run(undo);
    expect(attrsOf(editor)).toMatchObject({ justification: null, indent: { left: 720 } });
  });

  it("shows blank what the paragraphs differ in, and leaves it as it is", () => {
    const editor = open(
      paragraph("one", { indent: { left: 720 }, keepNext: true }),
      paragraph("two", { indent: { left: 1440 } }),
    );
    editor.select(2, 8);
    act(() => {
      editor.run(openDialog("paragraph"));
    });
    expect((within(dialog()).getByLabelText("Left") as HTMLInputElement).value).toBe("");
    const keep = within(dialog()).getByLabelText("Keep with next") as HTMLInputElement;
    expect(keep.indeterminate).toBe(true);
    fireEvent.change(within(dialog()).getByLabelText("Right"), { target: { value: "1 cm" } });
    submit();
    expect(attrsOf(editor, 0)).toMatchObject({ indent: { left: 720, right: 567 }, keepNext: true });
    expect(attrsOf(editor, 1)).toMatchObject({
      indent: { left: 1440, right: 567 },
      keepNext: null,
    });
  });

  it("sets Don't hyphenate on the Line and Page Breaks tab, mixed shown so (42.3)", () => {
    const editor = open(paragraph("one"), paragraph("two"));
    editor.select(2);
    editor.run(setParagraphFlags({ suppressAutoHyphens: true }));
    editor.select(2, 8);
    act(() => {
      editor.run(openDialog("paragraph"));
    });
    fireEvent.click(screen.getByRole("tab", { name: "Line and Page Breaks" }));
    const box = within(dialog()).getByLabelText("Don't hyphenate") as HTMLInputElement;
    expect(box.indeterminate).toBe(true);
    fireEvent.click(box);
    submit();
    expect(attrsOf(editor, 0).suppressAutoHyphens).toBe(true);
    expect(attrsOf(editor, 1).suppressAutoHyphens).toBe(true);
    editor.run(undo);
    expect(attrsOf(editor, 1).suppressAutoHyphens).toBeNull();
    expect(attrsOf(editor, 0).suppressAutoHyphens).toBe(true);
  });

  it("marks a wrong value and keeps the dialog open; Escape cancels", () => {
    const editor = open(paragraph("one"));
    editor.select(2);
    act(() => {
      editor.run(openDialog("paragraph"));
    });
    fireEvent.change(within(dialog()).getByLabelText("Before"), { target: { value: "lots" } });
    submit();
    expect(screen.getByRole("alert").textContent).toBe("Check this value: Before.");
    expect(within(dialog()).getByLabelText("Before").getAttribute("aria-invalid")).toBe("true");
    fireEvent.keyDown(dialog(), { key: "Escape" });
    expect(screen.queryByRole("dialog")).toBeNull();
    expect(attrsOf(editor).spacing).toBeNull();
  });

  it("closes without a change on OK when nothing was changed", () => {
    const editor = open(paragraph("one"));
    editor.select(2);
    act(() => {
      editor.run(openDialog("paragraph"));
    });
    submit();
    expect(screen.queryByRole("dialog")).toBeNull();
    expect(
      editor.state.doc.eq(createEditor({ document: documentOf(paragraph("one")) }).state.doc),
    ).toBe(true);
  });
});

describe("a comment-only toolbar", () => {
  it("opens no Paragraph dialog", () => {
    const editor = createEditor({ document: documentOf(paragraph("one")) });
    render(<FoliToolbar editor={editor} tabs={wordRibbonTabs} commentOnly />);
    editor.select(2);
    act(() => {
      editor.run(openDialog("paragraph"));
    });
    expect(screen.queryByRole("dialog")).toBeNull();
  });
});

describe("Font dialog", () => {
  const open = (...content: object[]) => {
    const editor = createEditor({ document: documentOf(...content) });
    render(<FoliToolbar editor={editor} tabs={wordRibbonTabs} />);
    return editor;
  };
  const dialog = () => screen.getByRole("dialog", { name: "Font" });
  const field = (name: string) => within(dialog()).getByLabelText(name) as HTMLInputElement;
  /** A text box by its accessible name (the spacing's By and Position's By share a word). */
  const box = (name: string) =>
    within(dialog()).getByRole("textbox", { name, hidden: true }) as HTMLInputElement;
  const positionBox = () =>
    within(dialog()).getByRole("combobox", { name: "Position", hidden: true }) as HTMLSelectElement;
  const submit = () => fireEvent.submit(dialog().querySelector("form") as HTMLFormElement);
  const marksOf = (editor: ReturnType<typeof open>) =>
    editor.state.doc.child(0).firstChild?.marks.map((m) => m.toJSON());

  it("opens from the Font group's launcher and sets what was changed, in one undo step", () => {
    const editor = open(paragraph("abc"));
    editor.select(1, 4);
    fireEvent.click(screen.getByRole("button", { name: "Font settings" }));
    expect(field("Size").value).toBe("11");
    expect(field("Font style").value).toBe("regular");
    fireEvent.change(field("Font style"), { target: { value: "boldItalic" } });
    fireEvent.change(field("Size"), { target: { value: "14" } });
    fireEvent.change(field("Font color"), { target: { value: "#ff0000" } });
    fireEvent.change(field("Underline style"), { target: { value: "double" } });
    fireEvent.click(field("Small caps"));
    fireEvent.click(screen.getByRole("tab", { name: "Advanced" }));
    fireEvent.change(field("Spacing"), { target: { value: "expanded" } });
    fireEvent.change(box("By"), { target: { value: "2" } });
    submit();
    expect(screen.queryByRole("dialog")).toBeNull();
    expect(
      marksOf(editor)
        ?.map((m) => m.type)
        .sort(),
    ).toEqual([
      "bold",
      "characterSpacing",
      "color",
      "fontSize",
      "italic",
      "smallCaps",
      "underline",
    ]);
    editor.run(undo);
    expect(marksOf(editor)).toEqual([]);
  });

  it("checks one of a pair, clears the other; mixed effects stay as they are", () => {
    const editor = open({
      type: "paragraph",
      content: [
        { type: "text", text: "ab", marks: [{ type: "caps" }] },
        {
          type: "text",
          text: "cd",
          marks: [{ type: "verticalAlign", attrs: { value: "subscript" } }],
        },
      ],
    });
    editor.select(1, 5);
    act(() => {
      editor.run(openDialog("font"));
    });
    expect(field("All caps").indeterminate).toBe(true);
    expect(field("Size").value).toBe("11");
    fireEvent.click(field("Superscript"));
    expect(field("Subscript").checked).toBe(false);
    submit();
    const runs = editor.state.doc
      .child(0)
      .content.content.map((n) => n.marks.map((m) => [m.type.name, m.attrs.value]));
    expect(runs).toEqual([
      [
        ["caps", true],
        ["verticalAlign", "superscript"],
      ],
      [["verticalAlign", "superscript"]],
    ]);
  });

  it("raises or lowers by points on the Advanced tab, mixed blank, in one undo step (42.6)", () => {
    const editor = createEditor({
      document: {
        ...documentOf({
          type: "paragraph",
          content: [
            { type: "text", text: "ab", marks: [{ type: "position", attrs: { value: 6 } }] },
            { type: "text", text: "cd" },
          ],
        }),
        schemaVersion: 17,
      },
    });
    render(<FoliToolbar editor={editor} tabs={wordRibbonTabs} />);
    editor.select(1, 5);
    fireEvent.click(screen.getByRole("button", { name: "Font settings" }));
    fireEvent.click(screen.getByRole("tab", { name: "Advanced" }));
    expect(positionBox().value).toBe("");
    expect(box("Position By").disabled).toBe(true);
    fireEvent.change(positionBox(), { target: { value: "lowered" } });
    // Word's 3 pt when Lowered is picked.
    expect(box("Position By").value).toBe("3 pt");
    fireEvent.change(field("Size"), { target: { value: "14" } });
    submit();
    expect(runPositionAt(editor.state)).toBe(-3);
    editor.run(undo);
    expect(runPositionAt(editor.state)).toBeNull();
    expect(fontSizeAt(editor.state)).toBe(11);
    editor.select(1, 3);
    fireEvent.click(screen.getByRole("button", { name: "Font settings" }));
    expect(positionBox().value).toBe("raised");
    expect(box("Position By").value).toBe("3 pt");
    fireEvent.change(box("Position By"), { target: { value: "2000" } });
    submit();
    expect(screen.getByRole("alert").textContent).toBe("Check this value: Position.");
    fireEvent.change(positionBox(), { target: { value: "normal" } });
    submit();
    expect(runPositionAt(editor.state)).toBe(0);
    expect(editor.state.doc.child(0).firstChild?.marks).toEqual([]);
  });

  it("applies each change as it is made, one undo step; Revert undoes it; its launcher closes it", () => {
    vi.useFakeTimers();
    try {
      const editor = open(paragraph("abc"));
      editor.select(1, 4);
      const launcher = screen.getByRole("button", { name: "Font settings" });
      fireEvent.click(launcher);
      const revert = () => within(dialog()).getByRole("button", { name: "Revert" });
      expect((revert() as HTMLButtonElement).disabled).toBe(true);
      fireEvent.change(field("Font style"), { target: { value: "bold" } });
      act(() => vi.advanceTimersByTime(250));
      fireEvent.change(field("Size"), { target: { value: "14" } });
      act(() => vi.advanceTimersByTime(250));
      // Applied with the dialog still open.
      expect(fontSizeAt(editor.state)).toBe(14);
      expect(marksOf(editor)?.map((m) => m.type)).toContain("bold");
      // Back to Regular is a change too.
      fireEvent.change(field("Font style"), { target: { value: "regular" } });
      act(() => vi.advanceTimersByTime(250));
      expect(marksOf(editor)?.map((m) => m.type)).not.toContain("bold");
      // The launcher again closes it, the changes kept.
      fireEvent.click(launcher);
      expect(screen.queryByRole("dialog")).toBeNull();
      expect(fontSizeAt(editor.state)).toBe(14);
      // One undo step for all of it.
      editor.run(undo);
      expect(marksOf(editor)).toEqual([]);
      // Revert: what the card applied is undone, and it closes.
      fireEvent.click(launcher);
      fireEvent.change(field("Size"), { target: { value: "20" } });
      act(() => vi.advanceTimersByTime(250));
      expect(fontSizeAt(editor.state)).toBe(20);
      fireEvent.click(revert());
      expect(screen.queryByRole("dialog")).toBeNull();
      expect(fontSizeAt(editor.state)).toBe(11);
    } finally {
      vi.useRealTimers();
    }
  });

  it("marks a wrong size", () => {
    open(paragraph("abc"));
    fireEvent.click(screen.getByRole("button", { name: "Font settings" }));
    fireEvent.change(field("Size"), { target: { value: "0" } });
    submit();
    expect(screen.getByRole("alert").textContent).toBe("Check this value: Size.");
  });
});

describe("Tabs dialog", () => {
  const dialog = () => screen.getByRole("dialog", { name: "Tabs" });
  const field = (name: string) => within(dialog()).getByLabelText(name) as HTMLInputElement;
  const button = (name: string) => within(dialog()).getByRole("button", { name });

  it("opens from the Paragraph dialog's Tabs…, sets and clears stops, in one undo step", () => {
    const editor = createEditor({
      document: documentOf(paragraph("one", { tabs: [{ position: 1440, kind: "left" }] })),
    });
    render(<FoliToolbar editor={editor} tabs={wordRibbonTabs} />);
    editor.select(2);
    act(() => {
      editor.run(openDialog("paragraph"));
    });
    fireEvent.click(screen.getByRole("button", { name: "Tabs…" }));
    expect(screen.queryByRole("dialog", { name: "Paragraph" })).toBeNull();
    const stops = field("Stops") as unknown as HTMLSelectElement;
    expect([...stops.options].map((o) => o.text)).toEqual(['1"']);
    fireEvent.change(stops, { target: { value: "1440" } });
    fireEvent.click(button("Clear"));
    expect(within(dialog()).getByText('Tab stops to be cleared: 1"')).toBeTruthy();
    fireEvent.change(field("Tab stop position"), { target: { value: "2.5" } });
    fireEvent.click(field("Right"));
    fireEvent.click(field("Dots"));
    fireEvent.click(button("Set"));
    fireEvent.change(field("Tab stop position"), { target: { value: "3" } });
    fireEvent.submit(dialog().querySelector("form") as HTMLFormElement);
    expect(screen.queryByRole("dialog")).toBeNull();
    expect(editor.state.doc.child(0).attrs.tabs).toEqual([
      { position: 3600, kind: "right", leader: "dot" },
      { position: 4320, kind: "right", leader: "dot" },
    ]);
    editor.run(undo);
    expect(editor.state.doc.child(0).attrs.tabs).toEqual([{ position: 1440, kind: "left" }]);
  });

  it("marks a wrong position; Clear All clears every stop", () => {
    const editor = createEditor({
      document: documentOf(paragraph("one", { tabs: [{ position: 720, kind: "center" }] })),
    });
    render(<FoliToolbar editor={editor} tabs={wordRibbonTabs} />);
    editor.select(2);
    act(() => {
      editor.run(openDialog("tabs"));
    });
    fireEvent.change(field("Tab stop position"), { target: { value: "far" } });
    fireEvent.click(button("Set"));
    expect(screen.getByRole("alert").textContent).toBe("Check this value: Tab stop position.");
    fireEvent.change(field("Tab stop position"), { target: { value: "" } });
    fireEvent.click(button("Clear All"));
    fireEvent.submit(dialog().querySelector("form") as HTMLFormElement);
    expect(editor.state.doc.child(0).attrs.tabs).toBeNull();
  });

  it("sets the default tab stops (42.4), a wrong one marked", () => {
    const editor = createEditor({ document: documentOf(paragraph("one")) });
    render(<FoliToolbar editor={editor} tabs={wordRibbonTabs} />);
    editor.select(2);
    act(() => {
      editor.run(openDialog("tabs"));
    });
    expect(field("Default tab stops").value).toBe('0.5"');
    fireEvent.change(field("Default tab stops"), { target: { value: "0" } });
    fireEvent.submit(dialog().querySelector("form") as HTMLFormElement);
    expect(screen.getByRole("alert").textContent).toBe("Check this value: Default tab stops.");
    fireEvent.change(field("Default tab stops"), { target: { value: "1.25 cm" } });
    // A stop set too: OK is one undo step.
    fireEvent.change(field("Tab stop position"), { target: { value: "2" } });
    fireEvent.submit(dialog().querySelector("form") as HTMLFormElement);
    expect(screen.queryByRole("dialog")).toBeNull();
    expect(defaultTabStop(editor.state)).toBe(709);
    expect(editor.state.doc.child(0).attrs.tabs).toEqual([{ position: 2880, kind: "left" }]);
    editor.run(undo);
    expect(defaultTabStop(editor.state)).toBe(720);
    expect(editor.state.doc.child(0).attrs.tabs).toBeNull();
  });
});

describe("Tabs dialog review cases", () => {
  const dialog = () => screen.getByRole("dialog", { name: "Tabs" });
  const field = (name: string) => within(dialog()).getByLabelText(name) as HTMLInputElement;
  const openTabs = (tabs: object[]) => {
    const editor = createEditor({ document: documentOf(paragraph("one", { tabs })) });
    render(<FoliToolbar editor={editor} tabs={wordRibbonTabs} />);
    editor.select(2);
    act(() => {
      editor.run(openDialog("tabs"));
    });
    return editor;
  };

  it("clears a picked stop whose position the unit rounds, and one before the margin", () => {
    const editor = openTabs([
      { position: -360, kind: "left" },
      { position: 709, kind: "left" },
    ]);
    const stops = field("Stops") as unknown as HTMLSelectElement;
    for (const value of ["-360", "709"]) {
      fireEvent.change(stops, { target: { value } });
      fireEvent.click(within(dialog()).getByRole("button", { name: "Clear" }));
    }
    fireEvent.submit(dialog().querySelector("form") as HTMLFormElement);
    expect(editor.state.doc.child(0).attrs.tabs).toBeNull();
  });

  it("OK keeps a picked stop's new alignment without Set", () => {
    const editor = openTabs([{ position: 1440, kind: "left" }]);
    fireEvent.change(field("Stops"), { target: { value: "1440" } });
    fireEvent.click(field("Right"));
    fireEvent.submit(dialog().querySelector("form") as HTMLFormElement);
    expect(editor.state.doc.child(0).attrs.tabs).toEqual([{ position: 1440, kind: "right" }]);
  });
});

describe("Layout tab", () => {
  const open = () => {
    const editor = createEditor({ document: documentOf(paragraph("one"), paragraph("two")) });
    render(<FoliToolbar editor={editor} tabs={wordRibbonTabs} tab="layout" />);
    editor.select(2);
    return editor;
  };
  const pick = (menu: string, entry: string) => {
    fireEvent.click(screen.getByRole("button", { name: menu }));
    const item = [...document.querySelectorAll('[role^="menuitem"]')].find(
      (m) => m.textContent === entry,
    );
    fireEvent.click(item as HTMLElement);
  };

  it("sets margins, orientation, size and columns on the caret's section", () => {
    const editor = open();
    pick("Margins", "Narrow");
    expect(editor.getDocument().section.margins).toMatchObject({
      top: 720,
      bottom: 720,
      left: 720,
      right: 720,
    });
    pick("Size", "A4");
    expect(editor.getDocument().section.pageSize).toMatchObject({ width: 11906, height: 16838 });
    pick("Orientation", "Landscape");
    expect(editor.getDocument().section.pageSize).toEqual({
      width: 16838,
      height: 11906,
      orientation: "landscape",
    });
    pick("Size", "Letter");
    expect(editor.getDocument().section.pageSize).toMatchObject({ width: 15840, height: 12240 });
    pick("Columns", "Two");
    expect(editor.getDocument().section.columns).toEqual({ count: 2, space: 720 });
    pick("Columns", "Left");
    const columns = editor.getDocument().section.columns;
    expect(columns?.equalWidth).toBe(false);
    const [a, b] = columns?.widths ?? [];
    expect((a?.width ?? 0) < (b?.width ?? 0)).toBe(true);
    pick("Columns", "One");
    expect(editor.getDocument().section.columns).toEqual({ count: 1 });
    fireEvent.click(screen.getByRole("button", { name: "Margins" }));
    const narrow = screen.getAllByRole("menuitemcheckbox").find((m) => m.textContent === "Narrow");
    expect(narrow?.getAttribute("aria-checked")).toBe("true");
  });

  it("mirrors the margins from Margins ▸ Mirrored and Page setup's Multiple pages (42.5)", () => {
    const editor = open();
    const mirrored = () => editor.getDocument().settings?.mirrorMargins === true;
    pick("Margins", "Mirrored");
    expect(mirrored()).toBe(true);
    expect(editor.getDocument().section.margins).toMatchObject({ left: 1800, right: 1440 });
    fireEvent.click(screen.getByRole("button", { name: "Margins" }));
    const entry = (name: string) =>
      screen.getAllByRole("menuitemcheckbox").find((m) => m.textContent === name);
    expect(entry("Mirrored")?.getAttribute("aria-checked")).toBe("true");
    fireEvent.keyDown(document.activeElement as HTMLElement, { key: "Escape" });
    // The margins and the mirroring: one undo step.
    editor.run(undo);
    expect(mirrored()).toBe(false);
    expect(editor.getDocument().section.margins?.left ?? 1440).toBe(1440);
    pick("Margins", "Mirrored");
    pick("Margins", "Normal");
    expect(mirrored()).toBe(false);
    // Page setup: Inside and Outside while mirrored, Multiple pages sets it with the margins.
    fireEvent.click(screen.getByRole("button", { name: "Page setup…" }));
    let setup = screen.getByRole("dialog", { name: "Page setup" });
    expect(within(setup).queryByLabelText("Inside margin")).toBeNull();
    fireEvent.change(within(setup).getByLabelText("Multiple pages"), {
      target: { value: "mirror" },
    });
    fireEvent.change(within(setup).getByLabelText("Inside margin"), { target: { value: '1.5"' } });
    expect(within(setup).getByLabelText("Outside margin")).toBeTruthy();
    fireEvent.submit(setup.querySelector("form") as HTMLFormElement);
    expect(mirrored()).toBe(true);
    expect(editor.getDocument().section.margins?.left).toBe(2160);
    editor.run(undo);
    expect(mirrored()).toBe(false);
    expect(editor.getDocument().section.margins?.left).toBe(1440);
    editor.run(setMirrorMargins(true));
    fireEvent.click(screen.getByRole("button", { name: "Page setup…" }));
    setup = screen.getByRole("dialog", { name: "Page setup" });
    expect((within(setup).getByLabelText("Multiple pages") as HTMLSelectElement).value).toBe(
      "mirror",
    );
    // A card under its launcher: pressed again, the launcher closes it; so does a press outside.
    expect(setup.closest(".foli-dialog-card")).not.toBeNull();
    fireEvent.click(screen.getByRole("button", { name: "Page setup…" }));
    expect(screen.queryByRole("dialog", { name: "Page setup" })).toBeNull();
    fireEvent.click(screen.getByRole("button", { name: "Page setup…" }));
    expect(screen.getByRole("dialog", { name: "Page setup" })).toBeTruthy();
    fireEvent.pointerDown(document.body);
    expect(screen.queryByRole("dialog", { name: "Page setup" })).toBeNull();
  });

  it("mirrors in one undo step from an open header too (42.5)", () => {
    const editor = createEditor({
      document: {
        ...documentOf(paragraph("one")),
        section: { headers: { default: "h" } },
        stories: {
          h: {
            kind: "header",
            content: { type: "doc", content: [paragraph("Head")] as never },
          },
        },
      },
    });
    let open: OpenStory | null = null;
    editor.storyView = {
      get open() {
        return open;
      },
      edit: () => false,
      close: () => {},
      focus: () => {},
    } as never;
    render(<FoliToolbar editor={editor} tabs={wordRibbonTabs} tab="layout" />);
    act(() => {
      open = { id: "h", side: "header", variant: "default", section: 0 };
      editor.storyChanged();
    });
    const mirrored = () => editor.getDocument().settings?.mirrorMargins === true;
    pick("Margins", "Mirrored");
    expect(mirrored()).toBe(true);
    expect(editor.getDocument().section.margins).toMatchObject({ left: 1800 });
    editor.run(undo);
    expect(mirrored()).toBe(false);
    expect(editor.getDocument().section.margins?.left ?? 1440).toBe(1440);
    fireEvent.click(screen.getByRole("button", { name: "Page setup…" }));
    const setup = screen.getByRole("dialog", { name: "Page setup" });
    fireEvent.change(within(setup).getByLabelText("Multiple pages"), {
      target: { value: "mirror" },
    });
    fireEvent.change(within(setup).getByLabelText("Inside margin"), { target: { value: '1.5"' } });
    fireEvent.submit(setup.querySelector("form") as HTMLFormElement);
    // Applied, and the dialog closed as applied.
    expect(screen.queryByRole("dialog", { name: "Page setup" })).toBeNull();
    expect(mirrored()).toBe(true);
    editor.run(undo);
    expect(mirrored()).toBe(false);
    expect(editor.getDocument().section.margins?.left ?? 1440).toBe(1440);
  });

  it("inserts Word's breaks", () => {
    const editor = open();
    pick("Breaks", "Continuous");
    // A new section starts at the caret, continuous.
    expect(JSON.stringify(editor.getDocument())).toContain('"type":"continuous"');
  });

  it("sets indents and spacing from its boxes, ArrowUp steps", () => {
    const editor = open();
    const left = screen.getByRole("textbox", { name: "Indent left" }) as HTMLInputElement;
    expect(left.value).toBe('0"');
    fireEvent.change(left, { target: { value: "0.5" } });
    fireEvent.keyDown(left, { key: "Enter" });
    expect(editor.state.doc.child(0).attrs.indent).toEqual({ left: 720 });
    const after = screen.getByRole("textbox", { name: "Spacing after" }) as HTMLInputElement;
    fireEvent.keyDown(after, { key: "ArrowUp" });
    expect(editor.state.doc.child(0).attrs.spacing).toMatchObject({ after: 120 });
    expect(after.value).toBe("6 pt");
  });
});

describe("Layout tab review cases", () => {
  const pick = (menu: string, entry: string) => {
    fireEvent.click(screen.getByRole("button", { name: menu }));
    const item = [...document.querySelectorAll('[role^="menuitem"]')].find(
      (m) => m.textContent === entry,
    );
    fireEvent.click(item as HTMLElement);
  };

  it("sets Left columns on a section with a gutter, and scales them when the margins change", () => {
    const editor = createEditor({
      document: { ...documentOf(paragraph("one")), section: { margins: { gutter: 720 } } },
    });
    render(<FoliToolbar editor={editor} tabs={wordRibbonTabs} tab="layout" />);
    editor.select(2);
    pick("Columns", "Left");
    const widths = () => editor.getDocument().section.columns?.widths ?? [];
    expect(widths()).toHaveLength(2);
    const total = () => widths().reduce((sum, c) => sum + c.width + (c.space ?? 0), 0);
    expect(total()).toBe(12240 - 2880 - 720);
    pick("Margins", "Wide");
    expect(editor.getDocument().section.margins).toMatchObject({ left: 2880, right: 2880 });
    expect(total()).toBeLessThanOrEqual(12240 - 5760 - 720);
    expect(widths()[0]?.width).toBeLessThan(widths()[1]?.width ?? 0);
  });

  it("drops what was typed in a box when the focus leaves it", () => {
    const editor = createEditor({ document: documentOf(paragraph("one")) });
    render(<FoliToolbar editor={editor} tabs={wordRibbonTabs} tab="layout" />);
    editor.select(2);
    const left = screen.getByRole("textbox", { name: "Indent left" }) as HTMLInputElement;
    fireEvent.change(left, { target: { value: "2" } });
    fireEvent.blur(left);
    expect(left.value).toBe('0"');
    expect(editor.state.doc.child(0).attrs.indent).toBeNull();
  });
});

describe("units", () => {
  it("follow the locale, or the toolbar's units", () => {
    expect(defaultUnit("en-US")).toBe("in");
    expect(defaultUnit("en")).toBe("in");
    expect(defaultUnit("en-GB")).toBe("cm");
    expect(defaultUnit("es-ES")).toBe("cm");
    expect(defaultUnit("my-MM")).toBe("in");
    expect(defaultUnit("")).toBe("cm");
    expect(defaultUnit("not a locale")).toBe("cm");
    expect(formatLength(1000, "cm", "up")).toBe("1.77 cm");
    expect(formatLength(1000, "cm", "down")).toBe("1.76 cm");
  });

  it("show the Paragraph dialog, the boxes and Page setup in centimetres", () => {
    const editor = createEditor({
      document: documentOf(paragraph("one", { indent: { left: 567 } })),
    });
    render(<FoliToolbar editor={editor} tabs={wordRibbonTabs} tab="layout" units="cm" />);
    editor.select(2);
    expect((screen.getByRole("textbox", { name: "Indent left" }) as HTMLInputElement).value).toBe(
      "1 cm",
    );
    act(() => {
      editor.run(openDialog("paragraph"));
    });
    const dialog = screen.getByRole("dialog", { name: "Paragraph" });
    const left = within(dialog).getByLabelText("Left") as HTMLInputElement;
    expect(left.value).toBe("1 cm");
    fireEvent.change(left, { target: { value: "2" } });
    fireEvent.submit(dialog.querySelector("form") as HTMLFormElement);
    expect(editor.state.doc.child(0).attrs.indent).toEqual({ left: 1134 });
    fireEvent.click(screen.getByRole("button", { name: "Page setup…" }));
    const setup = screen.getByRole("dialog", { name: "Page setup" });
    expect((within(setup).getByLabelText("Page width") as HTMLInputElement).value).toBe("21.59 cm");
    fireEvent.change(within(setup).getByLabelText("Left margin"), { target: { value: '1"' } });
    fireEvent.submit(setup.querySelector("form") as HTMLFormElement);
    expect(editor.getDocument().section.margins?.left).toBe(1440);
  });
});

describe("units review cases", () => {
  it("turns an A4 page in Page setup without rounding it, in inches", () => {
    const editor = createEditor({
      document: {
        ...documentOf(paragraph("one")),
        section: { pageSize: { width: 11906, height: 16838 } },
      },
    });
    render(<FoliToolbar editor={editor} tabs={wordRibbonTabs} tab="layout" units="in" />);
    editor.select(2);
    fireEvent.click(screen.getByRole("button", { name: "Page setup…" }));
    const setup = screen.getByRole("dialog", { name: "Page setup" });
    fireEvent.change(within(setup).getByLabelText("Orientation"), {
      target: { value: "landscape" },
    });
    fireEvent.submit(setup.querySelector("form") as HTMLFormElement);
    expect(editor.getDocument().section.pageSize).toEqual({
      width: 16838,
      height: 11906,
      orientation: "landscape",
    });
  });
});
