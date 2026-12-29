// @vitest-environment jsdom
import {
  CellSelection,
  createEditor,
  type Editor,
  type FoliDocument,
  gridlinesShown,
  type NodeJSON,
  selectTablePart,
  setTrackChanges,
  undo,
} from "@folijs/core";
import { act, cleanup, fireEvent, render, screen, within } from "@testing-library/react";
import { afterEach, describe, expect, it, vi } from "vitest";
import { FoliCanvas, FoliToolbar, wordRibbonTabs } from "./index.js";
import { es } from "./locales/es.js";

/** Table Layout's commands and dialogs (Phase 53). */

afterEach(cleanup);

const p = (...parts: string[]): NodeJSON => ({
  type: "paragraph",
  content: parts.flatMap((text, i): NodeJSON[] => [
    ...(i ? [{ type: "tab" }] : []),
    ...(text ? [{ type: "text", text }] : []),
  ]),
});
const table = (...rows: string[][]): NodeJSON => ({
  type: "table",
  attrs: { grid: (rows[0] as string[]).map(() => 2000) },
  content: rows.map((cells) => ({
    type: "tableRow",
    content: cells.map((text) => ({ type: "tableCell", content: [p(text)] })),
  })),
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
const PRICES = table(["Item", "Price"], ["Pears", "12"], ["Apples", "9"], ["", ""]);

function ribbon(...content: NodeJSON[]) {
  const editor = createEditor({ document: word(...content) });
  render(<FoliToolbar editor={editor} tabs={wordRibbonTabs} units="in" />);
  return editor;
}
/** The start of the paragraph `text` is, or of the `n`th empty one. */
function startOf(editor: Editor, text: string, n = 0): number {
  const found: number[] = [];
  editor.state.doc.descendants((node, pos) => {
    if (node.type.name === "paragraph" && node.textContent === text) found.push(pos + 1);
  });
  return found[n] as number;
}
const caret = (editor: Editor, text: string, n = 0) =>
  act(() => editor.select(startOf(editor, text, n)));
const tab = (name: string) => fireEvent.click(screen.getByRole("tab", { name }), { detail: 1 });
const press = (name: string) =>
  fireEvent.click(screen.getByRole("button", { name }), { detail: 1 });
const dialog = (name: string) => within(screen.getByRole("dialog", { name }));
const rows = (editor: Editor) => {
  const out: string[][] = [];
  editor.state.doc.descendants((node) => {
    if (node.type.name !== "tableRow") return true;
    const cells: string[] = [];
    node.forEach((c) => void cells.push(c.textContent));
    out.push(cells);
    return false;
  });
  return out;
};
const layout = (editor: Editor, text: string, n = 0) => {
  caret(editor, text, n);
  tab("Table Layout");
};

describe("Table Layout (Phase 53)", () => {
  it("sorts by a column as it looks, the header row left where it is, from the keyboard", () => {
    const editor = ribbon(table(["Item", "Price"], ["Pears", "12"], ["Apples", "9"]), p("End"));
    layout(editor, "Pears");
    press("Sort");
    const sort = dialog("Sort");
    // It opens on its first box, a name over figures told as a header.
    expect(document.activeElement).toBe(sort.getByRole("combobox", { name: "Sort by" }));
    expect((sort.getByRole("radio", { name: "Header row" }) as HTMLInputElement).checked).toBe(
      true,
    );
    fireEvent.change(sort.getByRole("combobox", { name: "Sort by" }), { target: { value: "1" } });
    expect(sort.getByRole("option", { name: "Price", selected: true })).toBeTruthy();
    expect((sort.getAllByRole("combobox", { name: "Type" })[0] as HTMLSelectElement).value).toBe(
      "number",
    );
    fireEvent.submit(sort.getByRole("button", { name: "OK" }).closest("form") as HTMLFormElement);
    expect(rows(editor)).toEqual([
      ["Item", "Price"],
      ["Apples", "9"],
      ["Pears", "12"],
    ]);
    expect(screen.queryByRole("dialog")).toBeNull();
    act(() => void editor.run(undo));
    expect(rows(editor)[1]).toEqual(["Pears", "12"]);
  });

  it("sorts what is there when OK is pressed, not what it opened on", () => {
    const editor = ribbon(table(["b", "2"], ["a", "1"]), p("End"));
    layout(editor, "b");
    press("Sort");
    // Someone else writes in the table meanwhile, elsewhere than at the caret.
    act(() => editor.dispatch(editor.state.tr.insertText("0", startOf(editor, "a"))));
    expect(screen.getByRole("dialog", { name: "Sort" })).toBeTruthy();
    press("OK");
    expect(rows(editor)).toEqual([
      ["0a", "1"],
      ["b", "2"],
    ]);
    // The caret put elsewhere: the dialog was not for that.
    layout(editor, "b");
    press("Sort");
    caret(editor, "End");
    expect(screen.queryByRole("dialog")).toBeNull();
  });

  it("says why there is no sort, and does nothing", () => {
    const merged = table(["b", "2"], ["a", "1"]);
    const cells = (i: number) => merged.content?.[i]?.content?.[0] as { attrs?: object };
    cells(0).attrs = { vMerge: "restart" };
    cells(1).attrs = { vMerge: "continue" };
    const editor = ribbon(merged, p("End"));
    layout(editor, "2");
    press("Sort");
    const before = editor.state.doc;
    expect(dialog("Sort").getByRole("alert").textContent).toBe("Merged cells are in the way.");
    press("OK");
    expect(editor.state.doc).toBe(before);
  });

  it("makes text a table and back, the separator guessed", () => {
    const editor = ribbon(p("a", "1"), p("b", "2"), p("End"));
    act(() => editor.select(1, startOf(editor, "End") - 2));
    tab("Insert");
    press("Table");
    fireEvent.click(screen.getByRole("menuitem", { name: "Convert text to table…" }));
    const convert = dialog("Convert Text to Table");
    expect(
      (convert.getByRole("spinbutton", { name: "Number of columns" }) as HTMLInputElement).value,
    ).toBe("2");
    expect((convert.getByRole("radio", { name: "Tabs" }) as HTMLInputElement).checked).toBe(true);
    // No character given for one's own: said, not guessed.
    fireEvent.click(convert.getByRole("radio", { name: "Other" }));
    expect(convert.getByRole("alert").textContent).toMatch(/^Type the character/);
    fireEvent.click(convert.getByRole("radio", { name: "Tabs" }));
    press("OK");
    expect(rows(editor)).toEqual([
      ["a", "1"],
      ["b", "2"],
    ]);
    layout(editor, "a");
    press("Convert to Text");
    fireEvent.click(dialog("Convert Table to Text").getByRole("radio", { name: "Commas" }));
    press("OK");
    expect(editor.state.doc.child(0).textContent).toBe("a,1");
  });

  it("splits cells, the table, and shifts cells", () => {
    const editor = ribbon(table(["a", "b"], ["c", "d"]), p("End"));
    layout(editor, "a");
    press("Split Cells");
    const split = dialog("Split Cells");
    fireEvent.change(split.getByRole("spinbutton", { name: "Number of columns" }), {
      target: { value: "3" },
    });
    press("OK");
    expect(rows(editor)[0]).toEqual(["a", "", "", "b"]);
    act(() => void editor.run(undo));

    layout(editor, "a");
    press("Insert cells…");
    press("OK");
    expect(rows(editor)[0]).toEqual(["", "a", "b"]);
    act(() => void editor.run(undo));

    layout(editor, "a");
    press("Delete");
    fireEvent.click(screen.getByRole("menuitem", { name: "Delete cells…" }));
    fireEvent.click(dialog("Delete Cells").getByRole("radio", { name: "Shift cells up" }));
    press("OK");
    expect(rows(editor)).toEqual([
      ["c", "b"],
      ["", "d"],
    ]);
    act(() => void editor.run(undo));

    layout(editor, "c");
    press("Split Table");
    expect(editor.state.doc.childCount).toBe(4);
  });

  it("puts in a formula with its result, or says what is wrong with it", () => {
    const editor = ribbon(PRICES, p("End"));
    layout(editor, "", 1);
    press("Formula");
    const formula = dialog("Formula");
    const field = formula.getByRole("textbox", { name: "Formula" }) as HTMLInputElement;
    expect(field.value).toBe("=SUM(ABOVE)");
    expect(formula.getByRole("status").textContent).toBe("Result: 21");
    fireEvent.change(field, { target: { value: "=1/0" } });
    // Not while it is typed: when it is asked for.
    expect(formula.queryByRole("alert")).toBeNull();
    press("OK");
    expect(formula.getByRole("alert").textContent).toBe("The formula divides by zero.");
    expect(document.activeElement).toBe(field);
    fireEvent.change(field, { target: { value: "=SUM(ABOVE)*2" } });
    fireEvent.change(formula.getByRole("combobox", { name: "Number format" }), {
      target: { value: "0.00" },
    });
    press("OK");
    expect(rows(editor)[3]?.[1]).toContain("42.00");
    // In the formula: that one opens.
    const end = editor.state.selection.from;
    act(() => editor.select(end - 2));
    press("Formula");
    expect(
      (dialog("Formula").getByRole("textbox", { name: "Formula" }) as HTMLInputElement).value,
    ).toBe("=SUM(ABOVE)*2");
  });

  it("selects the cell, column, row or table, and sets heights and widths", () => {
    const editor = ribbon(table(["a", "b"], ["c", "d"]), p("End"));
    layout(editor, "a");
    press("Select");
    fireEvent.click(screen.getByRole("menuitem", { name: "Select Column" }));
    expect(editor.state.selection).toBeInstanceOf(CellSelection);
    const width = screen.getByRole("spinbutton", { name: "Width" }) as HTMLInputElement;
    fireEvent.change(width, { target: { value: "2" } });
    fireEvent.keyDown(width, { key: "Enter" });
    expect(editor.state.doc.child(0).attrs.grid).toEqual([2880, 2000]);
    const height = screen.getByRole("spinbutton", { name: "Height" }) as HTMLInputElement;
    expect(height.value).toBe("");
    fireEvent.change(height, { target: { value: "0.5" } });
    fireEvent.keyDown(height, { key: "Enter" });
    expect(editor.state.doc.child(0).child(1).attrs.height).toMatchObject({ value: 720 });
  });

  it("shows gridlines or not, nothing of it an undo step", () => {
    const editor = ribbon(table(["a", "b"]), p("End"));
    layout(editor, "a");
    press("View Gridlines");
    expect(gridlinesShown(editor.state)).toBe(true);
    expect(
      screen.getByRole("button", { name: "View Gridlines" }).getAttribute("aria-pressed"),
    ).toBe("true");
    expect(editor.can(undo)).toBe(false);
  });

  it("turns off what is not recorded while tracking; rows still go in and out", () => {
    const editor = ribbon(table(["a", "b"], ["c", "d"]), p("End"));
    act(() => void editor.run(setTrackChanges(true)));
    layout(editor, "a");
    for (const name of ["Split Cells", "Split Table", "Convert to Text", "Draw Table", "Eraser"])
      expect(screen.getByRole("button", { name }).getAttribute("aria-disabled"), name).toBe("true");
    expect(screen.getByRole("button", { name: "Sort" }).getAttribute("aria-disabled")).toBe("true");
    press("Insert cells…");
    const cells = dialog("Insert Cells");
    const radio = (name: string) => cells.getByRole("radio", { name }) as HTMLInputElement;
    expect(radio("Shift cells right").disabled).toBe(true);
    expect(radio("Insert entire row").checked).toBe(true);
    press("OK");
    expect(rows(editor)).toHaveLength(3);
  });

  it("draws tables with the pointer until Escape; its button follows", () => {
    const editor = createEditor({ document: word(table(["a", "b"]), p("End")) });
    render(
      <>
        <FoliToolbar editor={editor} tabs={wordRibbonTabs} />
        <FoliCanvas editor={editor} />
      </>,
    );
    layout(editor, "a");
    const button = (name: string) => screen.getByRole("button", { name });
    press("Draw Table");
    expect(button("Draw Table").getAttribute("aria-pressed")).toBe("true");
    press("Eraser");
    expect(button("Draw Table").getAttribute("aria-pressed")).toBe("false");
    expect(button("Eraser").getAttribute("aria-pressed")).toBe("true");
    fireEvent.keyDown(document.body, { key: "Escape" });
    expect(button("Eraser").getAttribute("aria-pressed")).toBe("false");
    press("Eraser");
    act(() => void editor.run(setTrackChanges(true)));
    expect(button("Eraser").getAttribute("aria-pressed")).toBe("false");
    vi.restoreAllMocks();
  });

  it("is in the app's language", () => {
    const editor = createEditor({ document: word(table(["a", "b"], ["c", "d"]), p("End")) });
    render(<FoliToolbar editor={editor} tabs={wordRibbonTabs} messages={es.messages} />);
    act(() => void editor.run(selectTablePart("cell")));
    tab("Disposición de tabla");
    press("Ordenar");
    expect(dialog("Ordenar").getAllByText("Luego por")).toHaveLength(2);
  });
});
