/**
 * Word's Outline view (37.5): `setViewLayout("outline")` shows `FoliOutline` in place of the
 * pages on `edit.html`. The headings as a tree, collapse and expand, promote and demote, move
 * with what a heading holds (one undo step each), the keys; back to the pages at the caret; axe.
 */
import AxeBuilder from "@axe-core/playwright";
import { expect, type Page, test } from "@playwright/test";

const tree = (page: Page) => page.getByRole("tree", { name: "Outline" });
const item = (page: Page, name: string) => tree(page).getByRole("treeitem", { name, exact: true });

async function open(page: Page): Promise<void> {
  await page.goto("/edit.html?toolbar");
  await page.waitForFunction(() => "foliEdit" in window);
  await page.evaluate(() => {
    const sample = window.foliEdit.sample;
    const h = (level: number, text: string) => ({
      type: "paragraph",
      attrs: { style: `Heading${level}` },
      content: [{ type: "text", text }],
    });
    const p = (text: string) => ({ type: "paragraph", content: [{ type: "text", text }] });
    window.foliEdit.load({
      ...sample,
      styles: [
        ...sample.styles,
        {
          id: "Heading2",
          type: "paragraph",
          name: "heading 2",
          basedOn: "Normal",
          paragraph: { outlineLevel: 1 },
        },
      ],
      content: {
        type: "doc",
        content: [
          h(1, "Alpha"),
          p("alpha text"),
          h(2, "Alpha one"),
          p("one text"),
          h(1, "Beta"),
          p("beta text"),
        ],
      },
    });
    const { editor, commands } = window.foliEdit;
    editor.run(commands.setViewLayout("outline"));
  });
}

const titles = (page: Page) =>
  page.evaluate(() =>
    [...document.querySelectorAll(".foli-outline-view-tree [role=treeitem]")].map((li) =>
      li.textContent?.slice(1).trim(),
    ),
  );

test("the body as a tree: collapse, promote, move with what it holds, undo, keys", async ({
  page,
}) => {
  await open(page);
  await expect(tree(page)).toBeVisible();
  await expect(page.locator("#editor")).toBeHidden();
  expect(await titles(page)).toEqual([
    "Alpha",
    "alpha text",
    "Alpha one",
    "one text",
    "Beta",
    "beta text",
  ]);
  await expect(item(page, "Alpha one")).toHaveAttribute("aria-level", "2");
  await expect(item(page, "one text")).toHaveAttribute("aria-level", "3");
  // Collapse Alpha: what it holds goes.
  await item(page, "Alpha").click();
  await expect(item(page, "Alpha")).toHaveAttribute("aria-expanded", "true");
  await page.getByRole("button", { name: "Collapse" }).click();
  await expect(item(page, "Alpha")).toHaveAttribute("aria-expanded", "false");
  expect(await titles(page)).toEqual(["Alpha", "Beta", "beta text"]);
  await page.getByRole("button", { name: "Expand" }).click();
  // Show Level 1: the headings of level 1 only.
  await page.getByLabel("Show Level").selectOption({ label: "Level 1" });
  expect(await titles(page)).toEqual(["Alpha", "Beta"]);
  await page.getByLabel("Show Level").selectOption({ label: "All Levels" });
  // Move Beta up, with its text; one undo step.
  await item(page, "Beta").click();
  await page.getByRole("button", { name: "Move Up" }).click();
  expect(await titles(page)).toEqual([
    "Beta",
    "beta text",
    "Alpha",
    "alpha text",
    "Alpha one",
    "one text",
  ]);
  await page.evaluate(() => window.foliEdit.editor.commands.undo());
  expect((await titles(page))[0]).toBe("Alpha");
  // The keys: Down to Alpha one, Alt+Shift+Left promotes it.
  await item(page, "Alpha").click();
  await item(page, "Alpha").focus();
  await page.keyboard.press("ArrowDown");
  await page.keyboard.press("ArrowDown");
  await expect(item(page, "Alpha one")).toBeFocused();
  await page.keyboard.press("Alt+Shift+ArrowLeft");
  await expect(item(page, "Alpha one")).toHaveAttribute("aria-level", "1");
  await page.keyboard.press("Alt+Shift+ArrowRight");
  await expect(item(page, "Alpha one")).toHaveAttribute("aria-level", "2");
  const results = await new AxeBuilder({ page }).include(".foli-outline-view").analyze();
  expect(results.violations).toEqual([]);
  // Back to the pages, the caret in the heading picked.
  await page.evaluate(() => {
    const { editor, commands } = window.foliEdit;
    editor.run(commands.setViewLayout("print"));
  });
  await expect(page.locator("#editor .foli-page").first()).toBeVisible();
  await expect(tree(page)).toHaveCount(0);
  expect(
    await page.evaluate(() => window.foliEdit.editor.state.selection.$from.parent.textContent),
  ).toBe("Alpha one");
});

test("after Select All; collapsed stays collapsed when moved; Ctrl+Z undoes", async ({ page }) => {
  const errors: Error[] = [];
  page.on("pageerror", (error) => errors.push(error));
  await page.goto("/edit.html?toolbar");
  await page.waitForFunction(() => "foliEdit" in window);
  await page.evaluate(() => window.foliEdit.editor.commands.selectAll());
  await open(page);
  await page.evaluate(() => window.foliEdit.editor.commands.selectAll());
  await expect(tree(page)).toBeVisible();
  await item(page, "Beta").click();
  await page.getByRole("button", { name: "Collapse" }).click();
  await expect(item(page, "Beta")).toHaveAttribute("aria-expanded", "false");
  await page.getByRole("button", { name: "Move Up" }).click();
  expect((await titles(page))[0]).toBe("Beta");
  await expect(item(page, "Beta")).toHaveAttribute("aria-expanded", "false");
  await item(page, "Beta").focus();
  await page.keyboard.press("ControlOrMeta+z");
  expect((await titles(page))[0]).toBe("Alpha");
  // The focus stays in the tree, on the item, after a move by the keys and after undo.
  await expect(item(page, "Beta")).toBeFocused();
  await page.keyboard.press("Alt+Shift+ArrowUp");
  expect((await titles(page))[0]).toBe("Beta");
  await expect(item(page, "Beta")).toBeFocused();
  expect(errors).toEqual([]);
});
