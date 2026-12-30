import { createDocument, type NodeJSON } from "@folijs/core";
import { exportDocx, importDocx, readPackage } from "@folijs/docx";
import { describe, expect, it } from "vitest";
import { agentTools, openSession, type Session, toolsFor } from "./index.js";

const p = (text: string): NodeJSON => ({ type: "paragraph", content: [{ type: "text", text }] });
const open = (untracked = false) => {
  const session = openSession(createDocument({ type: "doc", content: [p("Prices")] }), {
    author: "Agent",
    untracked,
  });
  const prices = ok(session.read()).blocks[0]?.handle as string;
  const table = ok(
    session.insertTable(prices, [
      ["Item", "Price", "Note"],
      ["Tea", "3.50", ""],
    ]),
  ).blocks[0]?.handle as string;
  // The table's insertion accepted: what follows is a change of a table already there.
  session.editor.commands.acceptAllChanges();
  return { session, table };
};
const ok = <T>(result: ({ ok: true } & T) | { ok: false; message: string }): T => {
  if (!result.ok) throw new Error(result.message);
  return result;
};
const tableNode = (session: Session) =>
  session.document().content.content?.find((b) => b.type === "table") as NodeJSON;
const xml = async (session: Session) =>
  (await readPackage(await exportDocx(session.document()))).text("/word/document.xml") ?? "";

describe("edit_table's Table Design and Layout (43.5)", () => {
  it("sets properties and style options as tracked table, row and cell changes Word reads", async () => {
    const { session, table } = open();
    const before = JSON.stringify(tableNode(session));
    const done = ok(
      session.setTableProperties(table, {
        width: "80%",
        alignment: "center",
        indent: 0,
        cellSpacing: 1,
        margins: { left: 6 },
        bandedRows: false,
        firstColumn: false,
        rowHeight: { exactly: 20 },
        allowBreak: false,
        verticalAlign: "center",
        cellMargins: { top: 2 },
        wrapText: false,
        textDirection: "up",
      }),
    );
    expect(done.untracked).toBeUndefined();
    expect(done.text).toMatch(/table, 2 rows, 3 columns/);
    const t = tableNode(session);
    expect(t.attrs).toMatchObject({
      width: { value: 4000, type: "pct" },
      justification: "center",
      cellSpacing: { value: 20, type: "dxa" },
      look: { noHBand: true, firstColumn: false },
    });
    expect(t.attrs?.formatChange).toMatchObject({ author: "Agent" });
    const row = t.content?.[0];
    expect(row?.attrs).toMatchObject({ height: { value: 400, rule: "exact" }, cantSplit: true });
    expect(row?.attrs?.formatChange).toMatchObject({ author: "Agent" });
    const cell = row?.content?.[0];
    expect(cell?.attrs).toMatchObject({
      verticalAlign: "center",
      noWrap: true,
      textDirection: "btLr",
      margins: { top: { value: 40, type: "dxa" } },
    });
    expect(cell?.attrs?.formatChange).toMatchObject({ author: "Agent" });
    const out = await xml(session);
    for (const record of ["w:tblPrChange", "w:trPrChange", "w:tcPrChange"])
      expect(out).toContain(`<${record}`);
    // Rejecting gives the table back as it was.
    session.editor.commands.rejectAllChanges();
    expect(JSON.stringify(tableNode(session))).toBe(before);
  });

  it("sets a row's height, and a column's cells' properties only", () => {
    const { session, table } = open();
    ok(session.setTableProperties(table, { rowHeight: 30 }, { row: 2 }));
    ok(session.setTableProperties(table, { cellWidth: 72 }, { column: 2 }));
    const t = tableNode(session);
    expect(t.content?.[0]?.attrs?.height).toBeFalsy();
    expect(t.content?.[1]?.attrs?.height).toEqual({ value: 600, rule: "atLeast" });
    expect(t.content?.map((r) => r.content?.[1]?.attrs?.width)).toEqual([
      { value: 1440, type: "dxa" },
      { value: 1440, type: "dxa" },
    ]);
    expect(t.content?.[0]?.content?.[0]?.attrs?.width).not.toEqual({ value: 1440, type: "dxa" });
  });

  it("draws borders without toggling them off, tracked, on the cells named", async () => {
    const { session, table } = open();
    // Table Grid draws a ½ point single line already: Word's menu would take it off; this draws it.
    ok(session.setCellBorders(table, { sides: "all" }));
    type Borders = Record<string, unknown> | undefined;
    const borders = (i: number) =>
      (tableNode(session).content?.flatMap((r) => r.content ?? []) ?? [])[i]?.attrs
        ?.borders as Borders;
    const cells = () => tableNode(session).content?.flatMap((r) => r.content ?? []) ?? [];
    expect(borders(0)?.top).toMatchObject({ style: "single", size: 4 });
    ok(
      session.setCellBorders(
        table,
        { sides: "bottom", style: "double", width: 1.5, color: "ff0000" },
        { row: 1 },
      ),
    );
    expect(borders(0)?.bottom).toEqual({
      style: "double",
      size: 12,
      space: 0,
      color: "FF0000",
    });
    expect(cells()[0]?.attrs?.formatChange).toMatchObject({ author: "Agent" });
    expect(await xml(session)).toMatch(/<w:tcPrChange[\s\S]*?<\/w:tcPrChange>/);
    const wrong = session.setCellBorders(table, { sides: "every" as never });
    expect(!wrong.ok && wrong.message).toMatch(/sides is one of all, outside/);
  });

  it("refuses properties it does not know, and values out of range, changing nothing", () => {
    const { session, table } = open();
    const before = JSON.stringify(tableNode(session));
    for (const format of [
      { colour: "red" },
      { width: "120%" },
      { rowHeight: -1 },
      { alignment: "middle" },
      { textDirection: "sideways" },
      {},
    ]) {
      const refused = session.setTableProperties(table, format as never);
      expect(refused.ok).toBe(false);
    }
    expect(JSON.stringify(tableNode(session))).toBe(before);
    // The tool's description leaves the list to the refusal, with properties or without.
    const tool = agentTools(session).find((t) => t.name === "edit_table");
    for (const given of [{ properties: { colour: "red" } }, {}])
      expect(tool?.run({ handle: table, action: "properties", ...given }).text).toMatch(
        /: they are .*headerRow.*width.*textDirection/,
      );
  });

  it("refuses what Word cannot track by default, saying what can be done tracked", () => {
    const { session, table } = open();
    const before = JSON.stringify(tableNode(session));
    const refused = [
      session.insertColumns(table, 1),
      session.deleteColumns(table, 2),
      session.mergeCells(table, [
        { row: 1, column: 1 },
        { row: 1, column: 2 },
      ]),
      session.splitCell(table, 1, 1),
      session.setColumnWidth(table, 1, 100),
      session.autoFitTable(table, "distribute"),
      session.autoFitTable(table, "window"),
    ];
    for (const r of refused) {
      expect(r.ok).toBe(false);
      expect(!r.ok && r.message).toMatch(/Word cannot track the .* --untracked.*Or, tracked:/);
    }
    expect(JSON.stringify(tableNode(session))).toBe(before);
    const tool = agentTools(session).find((t) => t.name === "edit_table");
    expect(tool?.description).toMatch(/refuses what Word cannot track/);
    const answer = tool?.run({ handle: table, action: "merge_cells", values: [] });
    expect(answer?.isError).toBe(true);
  });

  it("with untracked, inserts, deletes, merges and splits, lists it, and keeps the table's handle", async () => {
    const { session, table } = open(true);
    const inserted = ok(session.insertColumns(table, 1, 2));
    expect(inserted.untracked).toEqual([`the columns inserted in table ${table}`]);
    expect(inserted.text).toMatch(/Untracked \(tell the person: a review will not show it\)/);
    expect(inserted.text).toMatch(/table, 2 rows, 5 columns/);
    expect(inserted.blocks[0]?.handle).toBe(table);
    const deleted = ok(session.deleteColumns(table, 2, 2));
    expect(deleted.text).toMatch(/table, 2 rows, 3 columns/);
    const merged = ok(
      session.mergeCells(table, [
        { row: 1, column: 1 },
        { row: 2, column: 2 },
      ]),
    );
    expect(merged.text).toMatch(/r1 c1-2, merged down/);
    const split = ok(session.splitCell(table, 1, 1));
    expect(split.text).not.toMatch(/merged/);
    // Untracked: no tracked change of the table's.
    expect(await xml(session)).not.toMatch(/w:(?:tblPr|trPr|tcPr)Change|w:cellIns/);
    // Every column deleted is the table: refused, delete_rows says so.
    const all = session.deleteColumns(table, 1, 3);
    expect(!all.ok && all.message).toMatch(/delete_rows/);
  });

  it("with untracked, sets column widths, distributes them and autofits", async () => {
    const { session, table } = open(true);
    const grid = () => tableNode(session).attrs?.grid as number[];
    ok(session.setColumnWidth(table, 1, 100));
    expect(grid()[0]).toBe(2000);
    const even = ok(session.autoFitTable(table, "distribute"));
    expect(even.untracked).toEqual([`the column widths of table ${table}`]);
    expect(new Set(grid().slice(0, 2)).size).toBe(1);
    ok(session.autoFitTable(table, "window"));
    expect(tableNode(session).attrs?.width).toEqual({ value: 5000, type: "pct" });
    // Contents: no width; the grid stays until Word or a view lays the table out.
    const kept = grid();
    ok(session.autoFitTable(table, "contents"));
    expect(tableNode(session).attrs?.width).toEqual({ value: 0, type: "auto" });
    expect(grid()).toEqual(kept);
    const again = await importDocx(await exportDocx(session.document()));
    expect(JSON.stringify(again.document.content)).toContain('"type":"auto"');
  });

  it("is reached through the tool, and code mode's methods", () => {
    const { session, table } = open(true);
    const [tool] = toolsFor({ reviewing: false, untracked: true }).filter(
      (t) => t.name === "edit_table",
    );
    expect(tool?.description).toMatch(/makes what Word cannot track untracked/);
    const run = (args: Record<string, unknown>) => tool?.run(session, args) ?? { text: "" };
    expect(
      run({ handle: table, action: "properties", properties: { headerRow: false } }).isError,
    ).toBeUndefined();
    expect(
      run({ handle: table, action: "borders", borders: { sides: "outside" }, row: 1 }).isError,
    ).toBeUndefined();
    const width = run({ handle: table, action: "column_width", column: 2, width: 90 });
    expect(width.text).toMatch(/Untracked.*column widths/);
    expect(run({ handle: table, action: "autofit" }).text).toBe("autofit needs mode.");
    const method = tool?.methods.find((m) => m.name === "insertColumns");
    expect(method?.call(session, [table, 1] as never)).toMatchObject({
      untracked: [`the columns inserted in table ${table}`],
    });
  });

  it("bounds counts before building anything, and says what is wrong in a refusal", () => {
    const { session, table } = open(true);
    const huge = session.deleteColumns(table, 1, 4e9);
    expect(!huge.ok && huge.message).toMatch(/count is how many columns, 1 to 3/);
    const many = session.insertColumns(table, 1, 61);
    expect(!many.ok && many.message).toMatch(/count is 1 to 60: a table has at most 63 columns/);
    const one = session.mergeCells(table, [
      { row: 1, column: 1 },
      { row: 1, column: 1 },
    ]);
    expect(!one.ok && one.message).toMatch(/is one cell/);
    const inside = session.setCellBorders(table, { sides: "insideH" }, { row: 1 });
    expect(!inside.ok && inside.message).toMatch(/insideH draws between the cells named.*one row/);
    const nan = session.setCellBorders(table, { sides: "all", width: Number.NaN });
    expect(!nan.ok && nan.message).toMatch(/width is in points/);
    for (const width of [0, "0%"]) {
      const zero = session.setTableProperties(table, { width });
      expect(!zero.ok && zero.message).toMatch(/more than 0/);
    }
  });

  it("refuses merging or splitting over rows inserted or deleted as tracked changes", () => {
    const { session, table } = open(true);
    ok(session.insertRows(table, 2, [["Cake", "2.00", ""]]));
    session.editor.commands.acceptAllChanges();
    // Tracked: a row inserted after r1, and r4 (Cake) deleted, which read then leaves out.
    ok(session.insertRows(table, 1, [["New", "", ""]]));
    ok(session.deleteRows(table, [4]));
    const before = JSON.stringify(tableNode(session));
    const over = (rows: [number, number]) =>
      session.mergeCells(table, [
        { row: rows[0], column: 1 },
        { row: rows[1], column: 2 },
      ]);
    // r2 is the inserted row; r3 (Tea) is the last read shows, the deleted row after it.
    for (const rows of [
      [1, 2],
      [2, 3],
    ] as [number, number][]) {
      const refused = over(rows);
      expect(!refused.ok && refused.message).toMatch(/accept or reject the row changes first/);
    }
    expect(JSON.stringify(tableNode(session))).toBe(before);
    // The deleted row between kept rows counts too.
    session.editor.commands.rejectAllChanges();
    ok(session.deleteRows(table, [2]));
    const hidden = over([1, 2]);
    expect(!hidden.ok && hidden.message).toMatch(/a deleted row read leaves out/);
  });

  it("makes each call one undo step", () => {
    const { session, table } = open(true);
    const before = JSON.stringify(tableNode(session));
    ok(session.insertColumns(table, 1, 3));
    session.editor.commands.undo();
    expect(JSON.stringify(tableNode(session))).toBe(before);
    // Undo gives the table back rebuilt: read names it again.
    const again = ok(session.read()).blocks.find((b) => b.kind === "table")?.handle as string;
    ok(session.setTableProperties(again, { width: 300, bandedRows: false, textDirection: "up" }));
    session.editor.commands.undo();
    expect(JSON.stringify(tableNode(session))).toBe(before);
  });
});

describe("a table wider than its page (47.3, #447)", () => {
  /** A table of figures as another program writes it: `columns` of 0.8 inch. */
  const figures = (attrs = {}, columns = 20): NodeJSON => ({
    type: "table",
    attrs: { grid: Array.from({ length: columns }, () => 1152), ...attrs },
    content: [
      {
        type: "tableRow",
        content: Array.from({ length: columns }, () => ({
          type: "tableCell",
          attrs: { width: { value: 1152, type: "dxa" } },
          content: [p("1,241.75")],
        })),
      },
    ],
  });
  const session = (content: NodeJSON[]) =>
    openSession(createDocument({ type: "doc", content }), { author: "Agent", untracked: true });
  const tables = (s: Session) =>
    ok(s.read())
      .text.split("\n")
      .filter((line) => line.includes("] table, "));

  it("says so in read; AutoFit Window, or a tracked width of 100 %, makes it fit", () => {
    const s = session([p("Sites"), figures(), p("End")]);
    const table = ok(s.read()).blocks.find((b) => b.kind === "table");
    // 20 × 0.8 in on an A4 page with 1 inch margins.
    expect(table?.wider).toEqual({ by: (23040 - 9026) / 20, than: "page", narrowed: true });
    expect(tables(s)[0]).toMatch(
      /table, 1 row, 20 columns, wider than the page by 9\.7 in, its columns narrowed to fit$/,
    );
    const done = ok(s.autoFitTable(table?.handle as string, "window"));
    expect(done.text.split("\n")[0]).toMatch(/table, 1 row, 20 columns$/);
    expect(tables(s)[0]).not.toContain("wider");

    const tracked = session([figures({ layout: "fixed" }), p("End")]);
    const handle = ok(tracked.read()).blocks[0]?.handle as string;
    expect(tables(tracked)[0]).toMatch(/wider than the page by 9\.7 in$/);
    ok(tracked.setTableProperties(handle, { width: "100%" }));
    expect(tables(tracked)[0]).not.toContain("wider");
  });

  it("an edit that makes it so says it: a column inserted, the page's setup", () => {
    const s = session([figures({}, 8), p("End")]);
    const handle = ok(s.read()).blocks[0]?.handle as string;
    expect(tables(s)[0]).not.toContain("wider");
    expect(ok(s.insertColumns(handle, 8)).text.split("\n")[0]).toMatch(/wider than the page by/);
    s.editor.commands.undo();
    const setup = ok(s.pageSetup(null, { margins: { left: 144, right: 144 } }));
    expect(setup.text).toMatch(/Tables that no longer fit their page:\n\[b\d+\] table, .*wider/);
    // Not said again by an edit that did not cause it.
    expect(ok(s.pageSetup(null, { margins: { top: 100 } })).text).not.toContain("wider");
  });

  it("measures each table against its own section, and its column", () => {
    const landscape = {
      pageSize: { width: 15840, height: 12240, orientation: "landscape" },
      margins: { left: 1440, right: 1440 },
    };
    const ends = { ...p("Landscape ends"), attrs: { section: landscape } };
    const columns = { ...p("Columns end"), attrs: { section: { columns: { count: 2 } } } };
    const s = session([
      figures({}, 11),
      ends,
      figures({}, 5),
      columns,
      figures({ width: { value: 10800, type: "dxa" } }, 5),
      p("Between"),
      figures({ justification: "center", indent: { value: 4000, type: "dxa" } }, 8),
      p("End"),
    ]);
    expect(tables(s).map((line) => line.split("columns")[1])).toEqual([
      "",
      ", wider than the column by 1.0 in, its ",
      ", wider than the page by 1.2 in",
      "",
    ]);
    // AutoFit Window fits a table to its own section's text.
    const first = ok(s.read()).blocks[0]?.handle as string;
    ok(s.autoFitTable(first, "window"));
    const grid = tableNode(s).attrs?.grid as number[];
    expect(grid.reduce((a, b) => a + b, 0)).toBeGreaterThan(12_900);
  });

  it("an indented table, and one whose style fixes its columns", () => {
    for (const fit of ["autofit", "width"] as const) {
      const s = session([figures({ indent: { value: 720, type: "dxa" } }), p("End")]);
      const handle = ok(s.read()).blocks[0]?.handle as string;
      expect(tables(s)[0]).toContain("wider than the page by 10.2 in");
      if (fit === "autofit") ok(s.autoFitTable(handle, "window"));
      else ok(s.setTableProperties(handle, { width: "100%" }));
      expect(tables(s)[0]).not.toContain("wider");
    }
    const document = createDocument({ type: "doc", content: [figures({ style: "F" }), p("End")] });
    const styled = openSession(
      {
        ...document,
        styles: [
          ...document.styles,
          { id: "F", type: "table", name: "Fixed", table: { layout: "fixed" } },
        ],
      },
      { author: "Agent" },
    );
    expect(tables(styled)[0]).toMatch(/wider than the page by 9\.7 in$/);
  });

  it("a table inserted after a section's last paragraph fits the next section", () => {
    const landscape = {
      pageSize: { width: 15840, height: 12240, orientation: "landscape" },
      margins: { left: 1440, right: 1440 },
    };
    const s = session([{ ...p("Landscape ends"), attrs: { section: landscape } }, p("End")]);
    const handle = ok(s.read()).blocks[0]?.handle as string;
    ok(s.insertTable(handle, [["a", "b"]]));
    expect(tables(s)[0]).not.toContain("wider");
    const grid = tableNode(s).attrs?.grid as number[];
    expect(grid.reduce((a, b) => a + b, 0)).toBe(9026);
  });

  it("a section break removed: the tables that no longer fit are named apart", () => {
    const landscape = {
      pageSize: { width: 16838, height: 11906, orientation: "landscape" },
      margins: { left: 1440, right: 1440 },
    };
    const s = session([
      figures({}, 9),
      { ...p("Landscape ends"), attrs: { section: landscape } },
      p("End"),
    ]);
    const handle = ok(s.read()).blocks.find((b) => b.text === "Landscape ends")?.handle as string;
    const { text } = ok(s.pageSetup(handle, { removeBreak: true }));
    expect(text).toMatch(
      /Tables that no longer fit their page:\n\[b\d+\] table, .*wider.*\n\[b\d+\]/,
    );
  });
});

describe("edit_table's rest of Table Layout (53.9)", () => {
  const PRICES = [
    ["Item", "Price"],
    ["Tea", "12"],
    ["Milk", "9"],
    ["", ""],
  ];
  const priced = (untracked: boolean) => {
    const session = openSession(
      createDocument({ type: "doc", content: [p("Prices"), p("a\tb"), p("c\td"), p("End")] }),
      { author: "Agent", untracked },
    );
    const first = ok(session.read()).blocks[0]?.handle as string;
    const table = ok(session.insertTable(first, PRICES)).blocks[0]?.handle as string;
    session.editor.commands.acceptAllChanges();
    return { session, table };
  };
  const grid = (session: Session, n = 0) =>
    (session.document().content.content?.filter((b) => b.type === "table")[n]?.content ?? []).map(
      (row) =>
        (row.content ?? []).map((cell) => /"text":"([^"]*)"/.exec(JSON.stringify(cell))?.[1]),
    );

  it("puts a formula in a cell, tracked, in place of its text", async () => {
    const { session, table } = priced(false);
    const done = ok(session.setFormula(table, 4, 2, "=SUM(ABOVE)", "0.00"));
    expect(done.text).toContain("21.00");
    expect(done.untracked).toBeUndefined();
    expect(await xml(session)).toMatch(/<w:ins [^>]*>.*=SUM\(ABOVE\) \\# (&quot;|")0\.00/s);
    // Another in its place: the first one's result is not in the sum, nor left behind.
    expect(ok(session.setFormula(table, 4, 2, "=SUM(ABOVE)*2")).text).toContain("42");
    const before = session.document();
    expect(session.setFormula(table, 4, 2, "=1/0")).toMatchObject({
      ok: false,
      message: expect.stringMatching(/divides by zero.*Nothing was changed/),
    });
    expect(session.setFormula(table, 4, 2, "=B4")).toMatchObject({ ok: false });
    expect(session.document()).toEqual(before);
    session.editor.commands.rejectAllChanges();
    expect(grid(session)[3]).toEqual([undefined, undefined]);
  });

  it("sorts, splits, converts and shifts cells, said as untracked; not without the option", () => {
    const { session, table } = priced(true);
    const sorted = ok(session.sortTable(table, [{ column: 2, descending: true }]));
    expect(sorted.untracked).toEqual([`the rows of table ${table} sorted`]);
    expect(grid(session).map((r) => r[1])).toEqual(["Price", "12", "9", undefined]);
    ok(session.sortTable(table, [{ column: 1, type: "text" }], { header: true }));
    expect(grid(session).map((r) => r[0])).toEqual(["Item", undefined, "Milk", "Tea"]);
    expect(session.sortTable(table, [{ column: 5 }])).toMatchObject({
      message: expect.stringContaining("no column 5"),
    });

    ok(session.insertCell(table, 3, 1));
    expect(grid(session)[2]).toEqual([undefined, "Milk", "9"]);
    ok(session.deleteCell(table, 3, 1));
    expect(grid(session)[2]).toEqual(["Milk", "9"]);
    ok(session.splitCell(table, 4, 1, { rows: 1, columns: 2 }));
    expect(grid(session)[3]).toEqual(["Tea", undefined, "12"]);
    expect(session.splitCell(table, 4, 1)).toMatchObject({
      message: expect.stringContaining("say into how many"),
    });

    const split = ok(session.splitTable(table, 3));
    expect(split.blocks.filter((b) => b.kind === "table")).toHaveLength(2);
    expect(split.text.match(/Untracked/g)).toHaveLength(1);
    expect(grid(session, 1)[0]?.[0]).toBe("Milk");

    const text = ok(session.tableToText(table, ";"));
    expect(text.blocks.map((b) => b.text)).toEqual(["Item;Price", ";"]);
    const [a, b] = text.blocks.map((x) => x.handle) as [string, string];
    const again = ok(session.textToTable(a, b));
    expect(again.text).toMatch(/table, 2 rows, 2 columns/);
    // Each is one undo step.
    session.editor.commands.undo();
    expect(session.document().content.content?.[1]?.type).toBe("paragraph");

    const { session: tracked, table: same } = priced(false);
    const before = tracked.document();
    for (const refused of [
      tracked.sortTable(same, [{ column: 1 }]),
      tracked.tableToText(same),
      tracked.splitTable(same, 2),
      tracked.insertCell(same, 1, 1),
      tracked.splitCell(same, 1, 1, { rows: 1, columns: 2 }),
    ])
      expect(refused).toMatchObject({ ok: false, message: expect.stringContaining("--untracked") });
    expect(tracked.document()).toEqual(before);
  });

  it("sorts paragraphs, and says why it cannot", () => {
    const { session, table } = priced(true);
    const at = (text: string) =>
      ok(session.read()).blocks.find((b) => b.text === text)?.handle as string;
    const done = ok(
      session.sortTable(at("a\tb"), [{ column: 2, descending: true }], {
        to: at("c\td"),
        header: false,
      }),
    );
    expect(done.blocks.map((b) => b.text)).toEqual(["c\td", "a\tb"]);
    ok(
      session.mergeCells(table, [
        { row: 1, column: 1 },
        { row: 2, column: 1 },
      ]),
    );
    expect(session.sortTable(table, [{ column: 1 }])).toMatchObject({
      message: expect.stringMatching(/merged down its rows.*Nothing was changed/),
    });
    const edit = toolsFor({ reviewing: false, untracked: true }).find(
      (t) => t.name === "edit_table",
    );
    const run = (input: object) => edit?.run(session, input as never);
    expect(run({ handle: table, action: "sort" })).toMatchObject({ isError: true });
    expect(run({ handle: table, action: "to_text", separator: "--" })).toMatchObject({
      isError: true,
    });
    expect(
      run({ handle: table, action: "formula", row: 4, column: 2, formula: "=SUM(ABOVE)" }),
    ).toMatchObject({ text: expect.stringContaining("21") });
  });
});
