/**
 * Word's table tools on the ribbon (Phase 36): Insert ▸ Table's grid picker; one undo step
 * each; axe.
 */
import AxeBuilder from "@axe-core/playwright";
import { expect, type Page, test } from "@playwright/test";

async function open(page: Page): Promise<void> {
  await page.setViewportSize({ width: 1920, height: 1000 });
  await page.goto("/edit.html");
  await page.waitForFunction(() => "foliEdit" in window);
  await page.evaluate(() => document.fonts.ready);
}

/** The body's tables: each one's rows, each row's number of cells. */
const tables = (page: Page) =>
  page.evaluate(() => {
    const out: number[][] = [];
    window.foliEdit.editor.state.doc.forEach((block) => {
      if (block.type.name !== "table") return;
      const rows: number[] = [];
      block.forEach((row) => {
        rows.push(row.childCount);
      });
      out.push(rows);
    });
    return out;
  });

const axe = async (page: Page, selector: string) =>
  (await new AxeBuilder({ page }).include(selector).analyze()).violations.map(
    (v) => `${v.id}: ${v.nodes.map((n) => n.target).join(", ")}`,
  );

test.describe("Insert ▸ Table (36.1)", () => {
  test("the grid picker inserts the table the pointer lights up; undo takes it away", async ({
    page,
  }) => {
    test.slow(); // axe takes several seconds per run in Firefox
    await open(page);
    await page.getByRole("tab", { name: "Insert" }).click();
    await page.evaluate(() => window.foliEdit.editor.select(1));
    const before = await tables(page);
    await page.getByRole("button", { name: "Table", exact: true }).click();
    const menu = page.getByRole("menu", { name: "Table" });
    await expect(menu.locator(".foli-table-square")).toHaveCount(80);
    await menu.getByRole("menuitem", { name: "3x2 Table" }).hover();
    await expect(menu.locator(".foli-table-square-on")).toHaveCount(6);
    await expect(menu.locator(".foli-table-picker-caption")).toHaveText("3x2 Table");
    expect(await axe(page, ".foli-menu")).toEqual([]);
    await menu.getByRole("menuitem", { name: "3x2 Table" }).click();
    await expect(menu).toHaveCount(0);
    expect(await tables(page)).toEqual([[3, 3], ...before]);
    expect(await page.evaluate(() => window.foliEdit.validate())).toBe(true);
    await page.keyboard.press("ControlOrMeta+z");
    expect(await tables(page)).toEqual(before);
  });

  test("a drag over the grid inserts the table where the button is let go", async ({ page }) => {
    await open(page);
    await page.getByRole("tab", { name: "Insert" }).click();
    await page.evaluate(() => window.foliEdit.editor.select(1));
    const before = await tables(page);
    await page.getByRole("button", { name: "Table", exact: true }).click();
    const menu = page.getByRole("menu", { name: "Table" });
    await menu.getByRole("menuitem", { name: "1x1 Table" }).hover();
    await page.mouse.down();
    await menu.getByRole("menuitem", { name: "4x3 Table" }).hover();
    await expect(menu.locator(".foli-table-square-on")).toHaveCount(12);
    await page.mouse.up();
    await expect(menu).toHaveCount(0);
    expect(await tables(page)).toEqual([[4, 4, 4], ...before]);
  });

  test("from the keyboard: arrows move over the squares, Enter inserts", async ({ page }) => {
    await open(page);
    await page.getByRole("tab", { name: "Insert" }).click();
    await page.evaluate(() => window.foliEdit.editor.select(1));
    const before = await tables(page);
    const button = page.getByRole("button", { name: "Table", exact: true });
    await button.focus();
    await page.keyboard.press("ArrowDown");
    const menu = page.getByRole("menu", { name: "Table" });
    await expect(menu.getByRole("menuitem", { name: "1x1 Table" })).toBeFocused();
    await page.keyboard.press("ArrowRight");
    await page.keyboard.press("ArrowDown");
    await page.keyboard.press("ArrowDown");
    await expect(menu.getByRole("menuitem", { name: "2x3 Table" })).toBeFocused();
    await expect(menu.locator(".foli-table-square-on")).toHaveCount(6);
    await page.keyboard.press("Enter");
    expect(await tables(page)).toEqual([[2, 2, 2], ...before]);
  });
});

test.describe("Table Design ▸ Table Styles and Table Style Options (36.2)", () => {
  const style = (page: Page) =>
    page.evaluate(() => {
      const { doc } = window.foliEdit.editor.state;
      const id = doc.child(0).attrs.style as string;
      return window.foliEdit.editor.getDocument().styles.find((s) => s.id === id)?.name;
    });

  test("the gallery draws Word's styles and applies one; the options turn parts on; undo", async ({
    page,
  }) => {
    test.slow(); // axe takes several seconds per run in Firefox
    await open(page);
    await page.getByRole("tab", { name: "Insert" }).click();
    await page.evaluate(() => window.foliEdit.editor.select(1));
    await page.getByRole("button", { name: "Table", exact: true }).click();
    await page.getByRole("menuitem", { name: "3x3 Table" }).click();
    await page.getByRole("tab", { name: "Table Design" }).click();
    const gallery = page.getByRole("listbox", { name: "Table Styles" });
    await expect(gallery.getByRole("option")).toHaveCount(105);
    await expect(gallery.getByRole("option", { selected: true })).toHaveAccessibleName(
      "Table Grid",
    );
    await page.locator(".foli-table-gallery .foli-style-gallery-more").click();
    expect(await axe(page, ".foli-ribbon")).toEqual([]);
    await gallery.getByRole("option", { name: "Grid Table 4 - Accent 1" }).click();
    expect(await style(page)).toBe("Grid Table 4 Accent 1");
    // The header row drawn in the accent: Word's first row filled.
    const fill = await page.evaluate(
      () => getComputedStyle(document.querySelector("#editor td") as Element).backgroundColor,
    );
    expect(fill).not.toBe("rgba(0, 0, 0, 0)");
    const total = page.getByRole("button", { name: "Total Row" });
    await expect(total).toHaveAttribute("aria-pressed", "false");
    await total.click();
    await expect(total).toHaveAttribute("aria-pressed", "true");
    expect(
      await page.evaluate(() => window.foliEdit.editor.state.doc.child(0).attrs.look),
    ).toMatchObject({
      lastRow: true,
    });
    expect(await page.evaluate(() => window.foliEdit.validate())).toBe(true);
    await page.keyboard.press("ControlOrMeta+z");
    await expect(total).toHaveAttribute("aria-pressed", "false");
    await page.keyboard.press("ControlOrMeta+z");
    expect(await style(page)).toBe("Table Grid");
  });

  test("the gallery from the keyboard: Down moves, Enter applies", async ({ page }) => {
    await open(page);
    await page.getByRole("tab", { name: "Insert" }).click();
    await page.evaluate(() => window.foliEdit.editor.select(1));
    await page.getByRole("button", { name: "Table", exact: true }).click();
    await page.getByRole("menuitem", { name: "2x2 Table" }).click();
    await page.getByRole("tab", { name: "Table Design" }).click();
    const gallery = page.getByRole("listbox", { name: "Table Styles" });
    await gallery.focus();
    await page.keyboard.press("ArrowDown");
    await page.keyboard.press("ArrowDown");
    await page.keyboard.press("Enter");
    expect(await style(page)).toBe("Plain Table 1");
  });
});

test.describe("Table Properties (36.3)", () => {
  /** A 3x3 table at the document's start from Insert ▸ Table, the caret in its first cell. */
  async function withTable(page: Page) {
    await open(page);
    await page.getByRole("tab", { name: "Insert" }).click();
    await page.evaluate(() => window.foliEdit.editor.select(1));
    await page.getByRole("button", { name: "Table", exact: true }).click();
    await page.getByRole("menuitem", { name: "3x3 Table" }).click();
  }
  const attrs = (page: Page) =>
    page.evaluate(() => {
      const table = window.foliEdit.editor.state.doc.child(0);
      return {
        table: table.attrs,
        row: table.child(0).attrs,
        cell: table.child(0).child(0).attrs,
      };
    });

  test("the dialog sets the table, row and cell, in one undo step; axe", async ({ page }) => {
    test.slow(); // axe takes several seconds per run in Firefox
    await withTable(page);
    await page.getByRole("tab", { name: "Table Layout" }).click();
    await page.getByRole("button", { name: "Properties" }).click();
    const dialog = page.getByRole("dialog", { name: "Table Properties" });
    await expect(dialog).toBeVisible();
    expect(await axe(page, ".foli-table-properties-dialog")).toEqual([]);
    await dialog.getByRole("radio", { name: "Center" }).first().check();
    await dialog.getByRole("tab", { name: "Row" }).click();
    await dialog.getByRole("checkbox", { name: "Specify height" }).check();
    await dialog.getByRole("textbox", { name: "Specify height" }).fill('0.5"');
    await dialog.getByLabel("Row height is").selectOption("exact");
    await dialog.getByRole("checkbox", { name: "Allow row to break across pages" }).uncheck();
    await dialog.getByRole("tab", { name: "Cell" }).click();
    expect(await axe(page, ".foli-table-properties-dialog")).toEqual([]);
    await dialog.getByRole("radio", { name: "Bottom" }).check();
    await dialog.getByRole("button", { name: "OK" }).click();
    await expect(dialog).toHaveCount(0);
    const after = await attrs(page);
    expect(after.table.justification).toBe("center");
    expect(after.row).toMatchObject({ height: { value: 720, rule: "exact" }, cantSplit: true });
    expect(after.cell.verticalAlign).toBe("bottom");
    expect(await page.evaluate(() => window.foliEdit.validate())).toBe(true);
    await page.keyboard.press("ControlOrMeta+z");
    const undone = await attrs(page);
    expect(undone.table.justification ?? null).toBe(null);
    expect(undone.row.height ?? null).toBe(null);
    expect(undone.cell.verticalAlign ?? null).toBe(null);
  });

  test("OK with nothing changed changes nothing (the boxes' rounding is no change)", async ({
    page,
  }) => {
    await withTable(page);
    const before = await page.evaluate(() => JSON.stringify(window.foliEdit.editor.getDocument()));
    await page.getByRole("tab", { name: "Table Layout" }).click();
    await page.getByRole("button", { name: "Properties" }).click();
    const dialog = page.getByRole("dialog", { name: "Table Properties" });
    await dialog.getByRole("tab", { name: "Cell" }).click();
    await dialog.getByRole("button", { name: "OK" }).click();
    await expect(dialog).toHaveCount(0);
    expect(await page.evaluate(() => JSON.stringify(window.foliEdit.editor.getDocument()))).toBe(
      before,
    );
  });

  test("a value out of range is marked and said, on its tab", async ({ page }) => {
    await withTable(page);
    await page.getByRole("tab", { name: "Table Layout" }).click();
    await page.getByRole("button", { name: "Properties" }).click();
    const dialog = page.getByRole("dialog", { name: "Table Properties" });
    await dialog.getByRole("tab", { name: "Column" }).click();
    await dialog.getByRole("textbox", { name: "Column width" }).fill("99 cm");
    await dialog.getByRole("button", { name: "OK" }).click();
    await expect(dialog.getByRole("alert")).toContainText("Column width");
    await expect(dialog.getByRole("textbox", { name: "Column width" })).toBeFocused();
    await expect(dialog.getByRole("textbox", { name: "Column width" })).toHaveAttribute(
      "aria-invalid",
      "true",
    );
    await page.keyboard.press("Escape");
    await expect(dialog).toHaveCount(0);
  });

  test("Insert Caption on selected cells offers Table, above the table (35's open point)", async ({
    page,
  }) => {
    await withTable(page);
    const first = page.locator("#editor td").nth(0);
    const second = page.locator("#editor td").nth(1);
    await first.click();
    const a = await first.boundingBox();
    const b = await second.boundingBox();
    if (!a || !b) throw new Error("no cells");
    await page.mouse.move(a.x + 5, a.y + a.height / 2);
    await page.mouse.down();
    await page.mouse.move(b.x + b.width / 2, b.y + b.height / 2, { steps: 5 });
    await page.mouse.up();
    await page.getByRole("tab", { name: "References" }).click();
    await page.getByRole("button", { name: "Insert Caption" }).click();
    const dialog = page.getByRole("dialog", { name: "Caption" });
    await expect(dialog.getByLabel("Label", { exact: true })).toHaveValue("Table");
    await expect(dialog.getByLabel("Position", { exact: true })).toHaveValue("above");
    await dialog.getByRole("button", { name: "OK" }).click();
    const kinds = await page.evaluate(() => {
      const { doc } = window.foliEdit.editor.state;
      return [doc.child(0).type.name, doc.child(0).textContent, doc.child(1).type.name];
    });
    expect(kinds).toEqual(["paragraph", "Table 1", "table"]);
  });
});

test.describe("AutoFit, Distribute and sizing by dragging (36.4)", () => {
  async function withTable(page: Page, size = "3x3 Table") {
    await open(page);
    await page.getByRole("tab", { name: "Insert" }).click();
    await page.evaluate(() => window.foliEdit.editor.select(1));
    await page.getByRole("button", { name: "Table", exact: true }).click();
    await page.getByRole("menuitem", { name: size }).click();
  }
  const table = (page: Page) =>
    page.evaluate(() => {
      const t = window.foliEdit.editor.state.doc.child(0);
      const rows: unknown[] = [];
      t.forEach((r) => {
        rows.push(r.attrs.height);
      });
      return { attrs: t.attrs, rows };
    });

  test("a row's bottom border dragged sets its height; one undo step", async ({ page }) => {
    await withTable(page);
    const row = page.locator("#editor tr[data-foli-row='0']").first();
    const box = await row.boundingBox();
    if (!box) throw new Error("no row");
    // In the first column, away from its borders.
    const x = box.x + box.width / 6;
    await page.mouse.move(x, box.y + box.height);
    await expect
      .poll(() =>
        page.evaluate(() => getComputedStyle(document.querySelector("#editor") as Element).cursor),
      )
      .toBe("row-resize");
    await page.mouse.down();
    await page.mouse.move(x, box.y + box.height + 30, { steps: 4 });
    await page.mouse.up();
    const [height] = (await table(page)).rows as { value: number; rule: string }[];
    expect(height?.rule).toBe("atLeast");
    // 30 px more than it was drawn (15 twips a px at 100 %), within a pixel's rounding.
    expect(Math.abs((height?.value ?? 0) - (box.height + 30) * 15)).toBeLessThanOrEqual(30);
    await page.keyboard.press("ControlOrMeta+z");
    expect((await table(page)).rows[0] ?? null).toBe(null);
  });

  test("the corner handle scales the table", async ({ page }) => {
    await withTable(page);
    const before = (await table(page)).attrs.grid as number[];
    const element = page.locator("#editor table").first();
    const box = await element.boundingBox();
    if (!box) throw new Error("no table");
    await page.mouse.move(box.x + box.width - 1, box.y + box.height - 1);
    await page.mouse.down();
    await page.mouse.move(box.x + box.width / 2, box.y + box.height - 1, { steps: 4 });
    await page.mouse.up();
    const after = (await table(page)).attrs.grid as number[];
    const sum = (g: number[]) => g.reduce((a, b) => a + b, 0);
    expect(sum(after)).toBeLessThan(sum(before) * 0.6);
    expect(after[0]).toBe(after[1]);
    expect(await page.evaluate(() => window.foliEdit.validate())).toBe(true);
  });

  test("AutoFit and Distribute from Table Layout; axe", async ({ page }) => {
    test.slow(); // axe takes several seconds per run in Firefox
    await withTable(page);
    await page.getByRole("tab", { name: "Table Layout" }).click();
    await page.getByRole("button", { name: "AutoFit" }).click();
    expect(await axe(page, ".foli-ribbon")).toEqual([]);
    await page.getByRole("menuitem", { name: "AutoFit Window" }).click();
    expect((await table(page)).attrs.width).toEqual({ value: 5000, type: "pct" });
    await page.getByRole("button", { name: "Distribute Rows" }).click();
    const rows = (await table(page)).rows as { value: number }[];
    expect(new Set(rows.map((r) => r?.value)).size).toBe(1);
    expect(rows[0]?.value).toBeGreaterThan(0);
    await page.getByRole("button", { name: "Distribute Columns" }).click();
    expect(await page.evaluate(() => window.foliEdit.validate())).toBe(true);
  });

  test("AutoFit Contents fits the columns to their text; one undo step; axe (42.11)", async ({
    page,
  }) => {
    test.slow(); // axe takes several seconds per run in Firefox
    await withTable(page);
    // A short word in the first column, one longer than a third of the page in the second.
    await page.keyboard.type("a");
    await page.keyboard.press("Tab");
    await page.keyboard.type("Pneumonoultramicroscopicsilicovolcanoconiosis");
    const before = (await table(page)).attrs.grid as number[];
    await page.getByRole("tab", { name: "Table Layout" }).click();
    await page.getByRole("button", { name: "AutoFit" }).click();
    expect(await axe(page, ".foli-ribbon")).toEqual([]);
    await page.getByRole("menuitem", { name: "AutoFit Contents" }).click();
    const { attrs } = await table(page);
    const grid = attrs.grid as number[];
    expect(attrs.width).toEqual({ value: 0, type: "auto" });
    expect(grid[0]).toBeLessThan((before[0] ?? 0) / 2);
    expect(grid[1]).toBeGreaterThan(before[1] ?? 0);
    // The table draws at the grid: its first column as narrow as the model says.
    const cell = await page.locator("#editor td").first().boundingBox();
    expect(Math.abs((cell?.width ?? 0) * 15 - (grid[0] ?? 0))).toBeLessThanOrEqual(45);
    expect(await page.evaluate(() => window.foliEdit.validate())).toBe(true);
    await page.keyboard.press("ControlOrMeta+z");
    expect((await table(page)).attrs.grid).toEqual(before);
  });

  const autoFitContents = async (page: Page) => {
    await page.getByRole("tab", { name: "Table Layout" }).click();
    await page.getByRole("button", { name: "AutoFit" }).click();
    await page.getByRole("menuitem", { name: "AutoFit Contents" }).click();
    return (await table(page)).attrs.grid as number[];
  };
  const sum = (g: number[]) => g.reduce((a, b) => a + b, 0);

  test("AutoFit Contents breaks a word wider than the page: the table keeps to the text width", async ({
    page,
  }) => {
    await withTable(page);
    await page.keyboard.type("a");
    await page.keyboard.press("Tab");
    await page.keyboard.type("x".repeat(160));
    await page.keyboard.press("Tab");
    await page.keyboard.type("b");
    // The inserted table spans the text width.
    const text = sum((await table(page)).attrs.grid as number[]);
    const grid = await autoFitContents(page);
    expect(sum(grid)).toBeLessThanOrEqual(text + 15);
    // As Word: the short columns keep their text's width, the long word takes the rest.
    expect(grid[1]).toBeGreaterThan(text * 0.8);
    expect(grid[0]).toBeLessThan(text * 0.1);
    expect(grid[2]).toBeLessThan(text * 0.1);
  });

  test("AutoFit Contents fits a table whose row splits across pages", async ({ page }) => {
    test.slow(); // 70 lines typed: WebKit takes over 30 s
    await withTable(page);
    await page.keyboard.type("a");
    await page.keyboard.press("Tab");
    await page.keyboard.type("Pneumonoultramicroscopicsilicovolcanoconiosis");
    await page.keyboard.press("Tab");
    for (let i = 0; i < 70; i++) {
      await page.keyboard.type("line");
      await page.keyboard.press("Enter");
    }
    await expect(page.locator("#editor div[data-foli-frame='table']")).toHaveCount(2);
    const before = (await table(page)).attrs.grid as number[];
    const grid = await autoFitContents(page);
    expect(grid[0]).toBeLessThan((before[0] ?? 0) / 2);
    expect(grid[1]).toBeGreaterThan(before[1] ?? 0);
  });
});

test.describe("Borders, Border Painter, Text Direction and Cell Margins (36.5)", () => {
  async function withTable(page: Page) {
    await open(page);
    await page.getByRole("tab", { name: "Insert" }).click();
    await page.evaluate(() => window.foliEdit.editor.select(1));
    await page.getByRole("button", { name: "Table", exact: true }).click();
    await page.getByRole("menuitem", { name: "3x3 Table" }).click();
  }
  const cell = (page: Page, r: number, c: number) =>
    page.evaluate(
      ([r, c]) =>
        window.foliEdit.editor.state.doc
          .child(0)
          .child(r as number)
          .child(c as number).attrs,
      [r, c],
    );

  test("the pen and the Borders menu; the Border Painter paints an edge; axe", async ({ page }) => {
    test.slow(); // axe takes several seconds per run in Firefox
    await withTable(page);
    await page.getByRole("tab", { name: "Table Design" }).click();
    await page.getByRole("combobox", { name: "Line Style" }).selectOption("double");
    // Choosing a pen picks up the Border Painter, as Word's does.
    const painter = page.getByRole("button", { name: "Border Painter" });
    await expect(painter).toHaveAttribute("aria-pressed", "true");
    // A second box: still painting (review), and Escape there puts it down.
    await page.getByRole("combobox", { name: "Line Weight" }).selectOption("6");
    await expect(painter).toHaveAttribute("aria-pressed", "true");
    await page.getByRole("combobox", { name: "Line Weight" }).press("Escape");
    await expect(painter).toHaveAttribute("aria-pressed", "false");
    await page.getByRole("button", { name: "Borders", exact: true }).click();
    expect(await axe(page, ".foli-ribbon")).toEqual([]);
    await page.getByRole("menuitemcheckbox", { name: "Diagonal Down Border" }).click();
    expect((await cell(page, 0, 0)).borders).toMatchObject({ tl2br: { style: "double", size: 6 } });
    const diagonal = await page.evaluate(
      () => getComputedStyle(document.querySelector("#editor td") as Element).backgroundImage,
    );
    expect(diagonal).toContain("svg");
    // The painter: a press near the second cell's bottom edge.
    await painter.click();
    const td = page.locator("#editor td").nth(1);
    const box = await td.boundingBox();
    if (!box) throw new Error("no cell");
    await page.mouse.click(box.x + box.width / 2, box.y + box.height - 2);
    expect((await cell(page, 0, 1)).borders).toMatchObject({ bottom: { style: "double" } });
    expect((await cell(page, 1, 1)).borders).toMatchObject({ top: { style: "double" } });
    await page.keyboard.press("Escape");
    await expect(painter).toHaveAttribute("aria-pressed", "false");
    expect(await page.evaluate(() => window.foliEdit.validate())).toBe(true);
    await page.keyboard.press("ControlOrMeta+z");
    expect((await cell(page, 0, 1)).borders ?? null).toBe(null);
  });

  test("a cell's text is drawn the way Text Direction turns it; the row grows to it (42.10)", async ({
    page,
    browserName,
  }) => {
    test.slow(); // axe takes several seconds per run in Firefox
    await withTable(page);
    await page.keyboard.type("Vertical words");
    /** The first cell's text (its first paragraph) and its row, as drawn. */
    const drawn = () =>
      page.evaluate(() => {
        const td = document.querySelector(
          ".foli-page table[data-foli-frame] td[data-foli-frame]",
        ) as HTMLElement;
        const box = td.querySelector("div[data-foli-vertical]");
        const text = (box ?? td).firstElementChild?.getBoundingClientRect() as DOMRect;
        const { height } = (td.parentElement as HTMLElement).getBoundingClientRect();
        return {
          mode: box ? getComputedStyle(box).writingMode : "horizontal",
          width: text.width,
          height: text.height,
          row: height,
        };
      });
    const flat = await drawn();
    expect(flat.mode).toBe("horizontal");
    await page.getByRole("tab", { name: "Table Layout" }).click();
    const head = () => page.evaluate(() => window.foliEdit.editor.state.selection.head);
    // The first cell's text starts at 4 (table, row, cell, paragraph).
    for (const [mode, forward] of [
      ["vertical-rl", "ArrowDown"],
      ["sideways-lr", "ArrowUp"],
    ] as const) {
      await page.getByRole("button", { name: "Text Direction" }).click();
      await expect.poll(async () => (await drawn()).mode).toBe(mode);
      const turned = await drawn();
      // Taller than wide, and the row as tall as the words are long.
      expect(turned.height).toBeGreaterThan(turned.width * 2);
      expect(turned.row).toBeGreaterThan(flat.row * 2);
      expect(turned.row).toBeGreaterThanOrEqual(turned.height);
      // A click in the middle of the text puts the caret there ("Vertical words": 4 to 18).
      await page.locator("td div[data-foli-vertical] > *").first().click();
      await expect.poll(head).toBeGreaterThan(6);
      expect(await head()).toBeLessThan(16);
      // The arrow along the text moves the caret on by a character, as the text reads.
      await page.evaluate(() => window.foliEdit.editor.select(6));
      await page.keyboard.press(forward);
      // WebKit moves out of the cell instead, Firefox back in bottom-to-top text (limitations.md).
      const along =
        browserName === "chromium" || (browserName === "firefox" && mode === "vertical-rl");
      if (along) await expect.poll(head).toBe(7);
      for (const key of ["ArrowUp", "ArrowDown", "ArrowLeft", "ArrowRight"])
        await page.keyboard.press(key);
      expect(await page.evaluate(() => window.foliEdit.validate())).toBe(true);
      // The arrows may have left the cell: back in it for the next turn.
      await page.evaluate(() => window.foliEdit.editor.select(6));
    }
    // Typing in the vertical cell goes into it.
    await page.evaluate(() => window.foliEdit.editor.select(4));
    await page.keyboard.type("A ");
    expect(
      await page.evaluate(() => window.foliEdit.editor.state.doc.child(0).child(0).textContent),
    ).toBe("A Vertical words");
    expect(await axe(page, "section.foli-page")).toEqual([]);
    // Back to horizontal.
    await page.getByRole("button", { name: "Text Direction" }).click();
    await expect.poll(async () => (await drawn()).mode).toBe("horizontal");
    expect((await drawn()).row).toBeCloseTo(flat.row, 0);
  });

  test("vertical text longer than the page's wraps into more lines; a nested table's arrows (42.10)", async ({
    page,
  }) => {
    await withTable(page);
    await page.evaluate(() => window.foliEdit.editor.commands.insertText("Long text ".repeat(300)));
    await page.getByRole("tab", { name: "Table Layout" }).click();
    await page.getByRole("button", { name: "Text Direction" }).click();
    const sizes = await page.evaluate(() => {
      const box = document.querySelector("td div[data-foli-vertical]") as HTMLElement;
      const page = box.closest(".foli-page") as HTMLElement;
      const row = (box.closest("tr") as HTMLElement).getBoundingClientRect();
      const line = Number.parseFloat(getComputedStyle(box.firstElementChild as Element).lineHeight);
      return { box: box.getBoundingClientRect(), row: row.height, page: page.clientHeight, line };
    });
    // No taller than the page: the text wrapped into several columns, all on one page.
    expect(sizes.row).toBeLessThan(sizes.page);
    expect(sizes.box.width).toBeGreaterThan(3 * (sizes.line || 15));
    expect(await page.evaluate(() => window.foliEdit.validate())).toBe(true);

    // A table nested in a cell: Down from its first row goes to its second (the view's moves,
    // not those it leaves to the browser in vertical text).
    await page.evaluate(() => window.foliEdit.editor.commands.undo());
    await page.evaluate(() => window.foliEdit.editor.commands.undo());
    await page.getByRole("tab", { name: "Insert" }).click();
    await page.getByRole("button", { name: "Table", exact: true }).click();
    await page.getByRole("menuitem", { name: "2x2 Table" }).click();
    for (const text of ["n00", "n01", "n10"]) {
      await page.keyboard.type(text);
      await page.keyboard.press("Tab");
    }
    const at = (text: string) =>
      page.evaluate((text) => {
        let found = -1;
        window.foliEdit.editor.state.doc.descendants((node, pos) => {
          if (found < 0 && node.isTextblock && node.textContent === text) found = pos + 1;
        });
        return found;
      }, text);
    const n00 = await at("n00");
    expect(n00).toBeGreaterThan(0);
    await page.evaluate((pos) => window.foliEdit.editor.select(pos + 1), n00);
    await page.keyboard.press("ArrowDown");
    const n10 = await at("n10");
    await expect
      .poll(() => page.evaluate(() => window.foliEdit.editor.state.selection.head))
      .toBeGreaterThanOrEqual(n10);
    expect(
      await page.evaluate(() => window.foliEdit.editor.state.selection.$head.parent.textContent),
    ).toBe("n10");
  });

  test("Text Direction turns the cell; Cell Margins sets the table's; axe", async ({ page }) => {
    test.slow();
    await withTable(page);
    await page.getByRole("tab", { name: "Table Layout" }).click();
    await page.getByRole("button", { name: "Text Direction" }).click();
    expect((await cell(page, 0, 0)).textDirection).toBe("tbRl");
    await page.getByRole("button", { name: "Text Direction" }).click();
    expect((await cell(page, 0, 0)).textDirection).toBe("btLr");
    await page.getByRole("button", { name: "Cell Margins" }).click();
    const dialog = page.getByRole("dialog", { name: "Table Options" });
    expect(await axe(page, ".foli-table-options-dialog")).toEqual([]);
    await dialog.getByRole("textbox", { name: "Left" }).fill("0.2");
    await dialog.getByRole("button", { name: "OK" }).click();
    await expect(dialog).toHaveCount(0);
    const margins = await page.evaluate(
      () => window.foliEdit.editor.state.doc.child(0).attrs.cellMargins,
    );
    // 0.2 in the toolbar's unit (inches: 288 twips; centimetres: 113); the others as they were.
    expect([288, 113]).toContain(margins.left.value);
    expect(margins.right).toEqual({ value: 108, type: "dxa" });
  });
});
