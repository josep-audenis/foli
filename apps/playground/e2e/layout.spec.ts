/**
 * Word's Layout tab (30.5): Margins, Orientation, Size, Columns and Breaks set the caret's
 * section; the Indent and Spacing boxes set the paragraph; axe on the open menu.
 */
import AxeBuilder from "@axe-core/playwright";
import { expect, type Page, test } from "@playwright/test";

async function open(page: Page): Promise<void> {
  await page.goto("/edit.html");
  await page.waitForFunction(() => "foliEdit" in window);
  await page.evaluate(() => document.fonts.ready);
  await page.evaluate(() => window.foliEdit.editor.select(3));
  await page.getByRole("tab", { name: "Layout" }).click();
}
const section = (page: Page) => page.evaluate(() => window.foliEdit.editor.getDocument().section);

test("the page menus set the caret's section", async ({ page }) => {
  await open(page);
  await page.getByRole("button", { name: "Margins" }).click();
  const results = await new AxeBuilder({ page }).include(".foli-toolbar").analyze();
  expect(results.violations).toEqual([]);
  await page.getByRole("menuitemcheckbox", { name: "Wide" }).click();
  expect((await section(page)).margins).toMatchObject({ left: 2880, right: 2880 });
  await page.getByRole("button", { name: "Size" }).click();
  await page.getByRole("menuitemcheckbox", { name: "A4" }).click();
  await page.getByRole("button", { name: "Orientation" }).click();
  await page.getByRole("menuitemcheckbox", { name: "Landscape" }).click();
  expect((await section(page)).pageSize).toEqual({
    width: 16838,
    height: 11906,
    orientation: "landscape",
  });
  await page.getByRole("button", { name: "Columns" }).click();
  await page.getByRole("menuitemcheckbox", { name: "Three" }).click();
  expect((await section(page)).columns).toMatchObject({ count: 3 });
  // The pages follow: wider than tall now.
  const box = await page.locator("section.foli-page").first().boundingBox();
  expect((box?.width ?? 0) > (box?.height ?? 0)).toBe(true);
  await page.keyboard.press("ControlOrMeta+z");
  expect((await section(page)).columns?.count ?? 1).toBe(1);
});

test("Custom margins… opens Page setup; Breaks inserts a page break", async ({ page }) => {
  await open(page);
  await page.getByRole("button", { name: "Margins" }).click();
  await page.getByRole("menuitem", { name: "Custom margins…" }).click();
  await expect(page.getByRole("dialog", { name: "Page setup" })).toBeVisible();
  await page.keyboard.press("Escape");
  await page.getByRole("button", { name: "Breaks" }).click();
  await page.getByRole("menuitem", { name: "Page", exact: true }).click();
  await expect(page.locator("section.foli-page")).toHaveCount(2);
});

test("the Indent and Spacing boxes set the paragraph", async ({ page }) => {
  await open(page);
  const left = page.getByRole("textbox", { name: "Indent left" });
  await left.fill("1");
  await left.press("Enter");
  const after = page.getByRole("textbox", { name: "Spacing after" });
  await after.press("ArrowUp");
  const attrs = await page.evaluate(() => window.foliEdit.editor.state.doc.child(0).attrs);
  expect(attrs.indent).toMatchObject({ left: 1440 });
  expect(attrs.spacing).toMatchObject({ after: expect.any(Number) });
});

test("Margins ▸ Mirrored swaps an even page's margins; Page setup says Inside and Outside", async ({
  page,
}) => {
  await open(page);
  await page.getByRole("button", { name: "Breaks" }).click();
  await page.getByRole("menuitem", { name: "Page", exact: true }).click();
  await expect(page.locator("section.foli-page")).toHaveCount(2);
  /** Where each page's first paragraph is across its page, and how wide it is (client px). */
  const texts = () =>
    page.evaluate(() =>
      [...document.querySelectorAll<HTMLElement>("section.foli-page")].map((sheet) => {
        const block = sheet.querySelector("h1, p") as HTMLElement;
        const at = block.getBoundingClientRect();
        return { left: at.left - sheet.getBoundingClientRect().left, width: at.width };
      }),
    );
  const before = await texts();
  await page.getByRole("button", { name: "Margins" }).click();
  await page.getByRole("menuitemcheckbox", { name: "Mirrored" }).click();
  expect((await section(page)).margins).toMatchObject({ left: 1800, right: 1440 });
  // Before: an inch on both pages (96 px at the zoom shown).
  const inch = before[0]?.left ?? 0;
  const [odd, even] = await texts();
  // Inside 1.25", outside 1": the odd page's text a quarter inch right, the even page's not.
  expect(odd?.left).toBeCloseTo(inch * 1.25, 0);
  expect(even?.left).toBeCloseTo(before[1]?.left ?? 0, 0);
  expect(odd?.width).toBeCloseTo(even?.width ?? 0, 0);
  // One undo step: the margins and the mirroring.
  const mirrored = async () =>
    (await page.evaluate(() => window.foliEdit.editor.getDocument().settings))?.mirrorMargins;
  await page.keyboard.press("ControlOrMeta+z");
  expect(await mirrored()).toBeFalsy();
  expect(await texts()).toEqual(before);
  // Page setup's Multiple pages: Inside and Outside for Left and Right.
  await page.getByRole("button", { name: "Margins" }).click();
  await page.getByRole("menuitem", { name: "Custom margins…" }).click();
  const setup = page.getByRole("dialog", { name: "Page setup" });
  await expect(setup.getByLabel("Left margin")).toBeVisible();
  await setup.getByLabel("Multiple pages").selectOption("mirror");
  await expect(setup.getByLabel("Inside margin")).toBeVisible();
  await expect(setup.getByLabel("Outside margin")).toBeVisible();
  const results = await new AxeBuilder({ page }).include(".foli-setup-dialog").analyze();
  expect(results.violations).toEqual([]);
  await setup.getByRole("button", { name: "Apply" }).click();
  expect(await mirrored()).toBe(true);
  const [, apart] = await texts();
  expect(apart?.left).toBeCloseTo(before[1]?.left ?? 0, 0);
});
