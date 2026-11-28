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
