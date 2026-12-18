// @vitest-environment jsdom
import {
  chartData,
  createDocument,
  createEditor,
  type Editor,
  type FoliDocument,
  NodeSelection,
  undo,
} from "@folijs/core";
import { act, cleanup, fireEvent, render, screen, within } from "@testing-library/react";
import { afterEach, describe, expect, it } from "vitest";
import { FoliToolbar, wordRibbonTabs } from "./index.js";
import { es } from "./locales/es.js";

type Json = Record<string, unknown>;

/** Word's default column chart: two series over three categories, its data in a workbook. */
const column: Json = {
  type: "column",
  grouping: "clustered",
  title: { text: "Sales", size: 1400 },
  categories: ["North", "South", "East"],
  series: [
    { name: "2023", values: [4, 2, 3], color: "156082" },
    { name: "2024", values: [5, 1, null], color: "E97132" },
  ],
  data: "workbook",
  format: "General",
};

/** The chart's position in `editorWith`'s document. */
const AT = 2;

function editorWith(chart: Json): Editor {
  const doc = {
    ...createDocument(),
    schemaVersion: 18,
    content: {
      type: "doc",
      content: [
        {
          type: "paragraph",
          content: [
            { type: "text", text: "a" },
            {
              type: "graphic",
              attrs: { kind: "chart", width: 5_486_400, height: 3_200_400, chart, ext: "<x/>" },
            },
          ],
        },
      ],
    },
  } as FoliDocument;
  const editor = createEditor({ document: doc });
  editor.dispatch(editor.state.tr.setSelection(NodeSelection.create(editor.state.doc, AT)));
  return editor;
}

const dataOf = (editor: Editor) => {
  const node = editor.state.doc.nodeAt(AT);
  if (!node) throw new Error("no chart");
  return chartData(node);
};

function open(chart: Json = column, locale?: typeof es) {
  const editor = editorWith(chart);
  render(<FoliToolbar editor={editor} tabs={wordRibbonTabs} messages={locale?.messages} />);
  return editor;
}
const showDesign = (name = "Chart Design") =>
  fireEvent.click(screen.getByRole("tab", { name }), { detail: 1 });
const openDialog = () => {
  showDesign();
  fireEvent.click(screen.getByRole("button", { name: "Edit Data" }), { detail: 0 });
  return screen.getByRole("dialog", { name: "Edit Data" });
};
const cell = (dialog: HTMLElement, name: string) =>
  within(dialog).getByRole("textbox", { name }) as HTMLInputElement;
const type = (input: HTMLElement, value: string) => fireEvent.change(input, { target: { value } });
const submit = (dialog: HTMLElement) =>
  fireEvent.submit(dialog.querySelector("form") as HTMLFormElement);

describe("Edit Data (45.4)", () => {
  afterEach(cleanup);

  it("shows a Chart Design tab while a chart is selected, its data as a table", () => {
    open();
    const tab = screen.getByRole("tab", { name: "Chart Design" });
    expect(tab.classList.contains("foli-ribbon-tab-contextual")).toBe(true);
    const dialog = openDialog();
    const table = within(dialog).getByRole("table", { name: "Chart data" });
    const rows = within(table).getAllByRole("row");
    expect(rows).toHaveLength(4);
    expect(within(rows[0] as HTMLElement).getAllByRole("columnheader")).toHaveLength(3);
    expect(cell(dialog, "Series 2 name").value).toBe("2024");
    expect(cell(dialog, "Categories row 3").value).toBe("East");
    expect(cell(dialog, "2024, East").value).toBe("");
    expect(cell(dialog, "2023, South").value).toBe("2");
    expect((within(dialog).getByLabelText("Title") as HTMLInputElement).value).toBe("Sales");
  });

  it("sets the values, categories, names and title typed, the data in one undo step", () => {
    const editor = open();
    const dialog = openDialog();
    type(cell(dialog, "2023, North"), "42");
    type(cell(dialog, "Categories row 1"), "West");
    type(cell(dialog, "Series 1 name"), "Last year");
    type(within(dialog).getByLabelText("Title"), "Edited");
    submit(dialog);
    expect(screen.queryByRole("dialog")).toBeNull();
    expect(dataOf(editor)).toMatchObject({
      categories: ["West", "South", "East"],
      series: [
        { name: "Last year", values: [42, 2, 3] },
        { name: "2024", values: [5, 1, null] },
      ],
      title: "Edited",
    });
    act(() => {
      editor.run(undo);
    });
    expect(dataOf(editor)?.title).toBe("Sales");
    expect(dataOf(editor)?.series[0]?.name).toBe("Last year");
    act(() => {
      editor.run(undo);
    });
    expect(dataOf(editor)?.series[0]?.name).toBe("2023");
  });

  it("adds and removes rows and series", () => {
    const editor = open();
    const dialog = openDialog();
    fireEvent.focus(cell(dialog, "2023, South"));
    fireEvent.click(within(dialog).getByRole("button", { name: "Insert row" }));
    type(cell(dialog, "Categories row 3"), "Centre");
    type(cell(dialog, "2023, Centre"), "7");
    fireEvent.focus(cell(dialog, "2024, North"));
    fireEvent.click(within(dialog).getByRole("button", { name: "Insert series" }));
    expect(cell(dialog, "Series 3 name").value).toBe("Series 3");
    type(cell(dialog, "Series 3, North"), "9");
    fireEvent.focus(cell(dialog, "2023, East"));
    fireEvent.click(within(dialog).getByRole("button", { name: "Delete series" }));
    submit(dialog);
    expect(dataOf(editor)).toMatchObject({
      categories: ["North", "South", "Centre", "East"],
      series: [
        { name: "2024", values: [5, 1, null, null] },
        { name: "Series 3", values: [9, null, null, null] },
      ],
    });
  });

  it("takes a spreadsheet's cells pasted, growing to take them", () => {
    const editor = open();
    const dialog = openDialog();
    fireEvent.paste(cell(dialog, "Series 1 name"), {
      clipboardData: {
        getData: () => "A\tB\tC\r\n1\t2\t3\r\n4\t5\t6\r\n7\t8\t9\r\n10\t11\t12\r\n",
      },
    });
    expect(cell(dialog, "Series 3 name").value).toBe("C");
    expect(cell(dialog, "Categories row 4").value).toBe("");
    type(cell(dialog, "Categories row 4"), "West");
    submit(dialog);
    expect(dataOf(editor)).toMatchObject({
      categories: ["North", "South", "East", "West"],
      series: [
        { name: "A", values: [1, 4, 7, 10] },
        { name: "B", values: [2, 5, 8, 11] },
        { name: "C", values: [3, 6, 9, 12] },
      ],
    });
  });

  it("moves between cells with the arrow keys and Enter", () => {
    open();
    const dialog = openDialog();
    const first = cell(dialog, "2023, North");
    first.focus();
    fireEvent.keyDown(first, { key: "ArrowDown" });
    return new Promise<void>((done) =>
      requestAnimationFrame(() => {
        expect(document.activeElement).toBe(cell(dialog, "2023, South"));
        fireEvent.keyDown(document.activeElement as Element, { key: "ArrowUp" });
        fireEvent.keyDown(first, { key: "ArrowUp" });
        requestAnimationFrame(() => {
          expect(document.activeElement).toBe(cell(dialog, "Series 1 name"));
          done();
        });
      }),
    );
  });

  it("says what is wrong: a value that is not a number, a name twice", () => {
    const editor = open();
    const dialog = openDialog();
    type(cell(dialog, "2023, North"), "lots");
    submit(dialog);
    expect(within(dialog).getByRole("alert").textContent).toBe("Type a number.");
    expect(cell(dialog, "2023, North").getAttribute("aria-invalid")).toBe("true");
    type(cell(dialog, "2023, North"), "1,5");
    type(cell(dialog, "Series 2 name"), "2023");
    submit(dialog);
    expect(within(dialog).getByRole("alert").textContent).toBe(
      "Each series needs a name of its own.",
    );
    type(cell(dialog, "Series 2 name"), "2025");
    submit(dialog);
    expect(dataOf(editor)?.series[0]?.values[0]).toBe(1.5);
  });

  it("refuses a value it would have to guess, and writes nothing when nothing changed", () => {
    const editor = open({ ...column, categories: ["North ", "South", "East"] });
    let dialog = openDialog();
    // "1,234" may be a thousand and more: refused, not read as 1.234.
    type(cell(dialog, "2023, North"), "1,234");
    submit(dialog);
    expect(within(dialog).getByRole("alert").textContent).toBe("Type a number.");
    fireEvent.keyDown(dialog, { key: "Escape" });
    const before = editor.state.doc;
    dialog = openDialog();
    submit(dialog);
    // The category's own space kept: nothing changed, nothing written.
    expect(editor.state.doc).toBe(before);
  });

  it("pastes one series into a pie chart, and the buttons act where the focus is", () => {
    const pie = {
      type: "pie",
      categories: ["A", "B"],
      series: [{ name: "S", values: [1, 2], colors: ["156082", "E97132"] }],
      data: "workbook",
      format: "General",
    };
    const editor = open(pie);
    const dialog = openDialog();
    fireEvent.paste(cell(dialog, "S, A"), {
      clipboardData: { getData: () => "5\t6\n7\t8\n9\t10" },
    });
    expect(within(dialog).queryByRole("textbox", { name: "Series 2 name" })).toBeNull();
    fireEvent.focus(cell(dialog, "Series 1 name"));
    expect(
      (within(dialog).getByRole("button", { name: "Delete row" }) as HTMLButtonElement).disabled,
    ).toBe(true);
    submit(dialog);
    expect(dataOf(editor)).toMatchObject({
      categories: ["A", "B", ""],
      series: [{ name: "S", values: [5, 7, 9] }],
    });
  });

  it("removes the title, and leaves a read-only chart's data, saying why", () => {
    const editor = open({ ...column, data: "linked" });
    const dialog = openDialog();
    expect(within(dialog).getByRole("note").textContent).toContain("linked workbook");
    expect(cell(dialog, "2023, North").readOnly).toBe(true);
    expect(within(dialog).queryByRole("button", { name: "Insert row" })).toBeNull();
    fireEvent.click(within(dialog).getByLabelText("Show the title"));
    submit(dialog);
    expect(dataOf(editor)?.title).toBeNull();
  });

  it("speaks the locale's language", () => {
    open(column, es);
    showDesign(es.messages["Chart Design"]);
    fireEvent.click(screen.getByRole("button", { name: es.messages["Edit Data"] as string }), {
      detail: 0,
    });
    const dialog = screen.getByRole("dialog", { name: es.messages["Edit Data"] as string });
    expect(within(dialog).getByRole("table").getAttribute("aria-label")).toBe(
      es.messages["Chart data"],
    );
  });
});
