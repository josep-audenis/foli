/**
 * The keyboard shortcuts' help (39.2): Ctrl+/ in the document, or Help ▸ Keyboard Shortcuts,
 * opens a searchable list of every key the editor handles; axe.
 */
import AxeBuilder from "@axe-core/playwright";
import { expect, type Page, test } from "@playwright/test";
import { de } from "../../../packages/react/src/locales/de.js";

async function open(page: Page, query = ""): Promise<void> {
  await page.setViewportSize({ width: 1440, height: 900 });
  await page.goto(`/edit.html${query}`);
  await page.waitForFunction(() => "foliEdit" in window);
  await page.evaluate(() => document.fonts.ready);
}

test("Ctrl+/ opens the help, searchable, and Escape gives the document its focus back (39.2)", async ({
  page,
}) => {
  test.slow(); // axe takes several seconds per run in Firefox
  await open(page);
  const document = page.getByRole("textbox", { name: "Document" });
  await document.click();
  const text = await document.innerText();
  await page.keyboard.press("ControlOrMeta+/");
  const dialog = page.getByRole("dialog", { name: "Keyboard shortcuts" });
  await expect(dialog).toBeVisible();
  const search = dialog.getByRole("searchbox", { name: "Search shortcuts" });
  await expect(search).toBeFocused();
  await expect(dialog.getByRole("rowheader", { name: "Bold", exact: true })).toBeVisible();
  const results = await new AxeBuilder({ page }).include(".foli-shortcuts-dialog").analyze();
  expect(results.violations).toEqual([]);
  await search.fill("footnote");
  await expect(dialog.getByRole("rowheader")).toHaveText(["Insert footnote"]);
  await expect(dialog.getByRole("status")).toHaveText("Shortcuts found: 1");
  await page.keyboard.press("Escape");
  await expect(dialog).toHaveCount(0);
  await expect(document).toBeFocused();
  // Nothing typed into the document.
  expect(await document.innerText()).toBe(text);
});

test("Help ▸ Keyboard Shortcuts opens it, in the locale's words (39.2)", async ({ page }) => {
  await open(page, "?locale=de");
  const t = de.messages;
  await page.getByRole("tab", { name: t.Help }).click();
  await page.getByRole("button", { name: t["Keyboard shortcuts"] }).click();
  const dialog = page.getByRole("dialog", { name: t["Keyboard shortcuts"] });
  await expect(dialog).toBeVisible();
  const bold = dialog
    .getByRole("row")
    .filter({ has: page.getByRole("rowheader", { name: t.Bold, exact: true }) });
  await expect(bold.locator("kbd")).toHaveText(`${t.Ctrl}+B`);
  await dialog.getByRole("button", { name: t.Close }).click();
  await expect(dialog).toHaveCount(0);
});

test("the help opens in comment-only mode too, from the keys and Help (39.2)", async ({ page }) => {
  await open(page, "?comment-only");
  await page.getByRole("textbox", { name: "Document" }).click();
  await page.keyboard.press("ControlOrMeta+/");
  const dialog = page.getByRole("dialog", { name: "Keyboard shortcuts" });
  await expect(dialog).toBeVisible();
  await page.keyboard.press("Escape");
  await page.getByRole("tab", { name: "Help" }).click();
  await page.getByRole("button", { name: "Keyboard shortcuts" }).click();
  await expect(dialog).toBeVisible();
});
