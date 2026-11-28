/**
 * Print preview and Print (37.2): `FoliPrintPreview` on `edit.html` (its Print preview button)
 * shows the pages as they print, fields updated on a copy, one at a time; Print updates the
 * document's fields and opens the browser's dialog (`view.print()`); axe.
 */
import AxeBuilder from "@axe-core/playwright";
import { expect, type Page, test } from "@playwright/test";

const pane = (page: Page) => page.locator(".foli-print-preview");

async function open(page: Page): Promise<void> {
  await page.goto("/edit.html?toolbar");
  await page.waitForFunction(() => "foliEdit" in window);
  await page.evaluate(() => document.fonts.ready);
  // Two pages; a NUMPAGES field whose result says 9 until fields are updated.
  await page.evaluate(() => {
    const sample = window.foliEdit.sample;
    window.foliEdit.load({
      ...sample,
      content: {
        type: "doc",
        content: [
          {
            type: "paragraph",
            content: [
              { type: "text", text: "Pages: " },
              { type: "fieldStart" },
              { type: "fieldCode", attrs: { text: " NUMPAGES " } },
              { type: "fieldSeparator" },
              { type: "text", text: "9" },
              { type: "fieldEnd" },
              { type: "pageBreak" },
            ],
          },
          { type: "paragraph", content: [{ type: "text", text: "The second page." }] },
        ],
      },
    });
  });
}

const bodyText = (page: Page) => page.evaluate(() => window.foliEdit.editor.state.doc.textContent);

test("shows the pages as printed, one at a time, and prints through the view", async ({ page }) => {
  await open(page);
  await page.getByRole("button", { name: "Print preview" }).click();
  const preview = page.getByRole("region", { name: "Print preview" });
  await expect(preview).toBeVisible();
  await expect(pane(page).getByRole("button", { name: "Print", exact: true })).toBeFocused();
  await expect(pane(page).getByText("Page 1 of 2")).toBeVisible();
  await expect(pane(page).locator(".foli-print-setup")).toContainText("A4");
  await expect(pane(page).locator(".foli-print-setup")).toContainText("Portrait");
  // The preview's field is updated (as printing does it), the document's is not.
  await expect(preview).toContainText("Pages: 2");
  expect(await bodyText(page)).toContain("Pages: 9");
  // One page at a time.
  await expect(preview.getByText("The second page.")).toBeHidden();
  const previous = pane(page).getByRole("button", { name: "Previous page" });
  const next = pane(page).getByRole("button", { name: "Next page" });
  await expect(previous).toHaveAttribute("aria-disabled", "true");
  await next.click();
  await expect(pane(page).getByText("Page 2 of 2")).toBeVisible();
  await expect(preview.getByText("The second page.")).toBeVisible();
  await expect(preview.getByText("Pages: 2")).toBeHidden();
  await expect(next).toHaveAttribute("aria-disabled", "true");
  await previous.click();
  await expect(pane(page).getByText("Page 1 of 2")).toBeVisible();

  // Print: the view updates the document's fields, then the browser's dialog.
  await page.evaluate(() => {
    (window as unknown as { printed: number }).printed = 0;
    window.print = () => {
      (window as unknown as { printed: number }).printed++;
    };
  });
  await pane(page).getByRole("button", { name: "Print", exact: true }).click();
  expect(await page.evaluate(() => (window as unknown as { printed: number }).printed)).toBe(1);
  expect(await bodyText(page)).toContain("Pages: 2");
  // One undo step takes the update back.
  await page.evaluate(() => window.foliEdit.editor.commands.undo());
  expect(await bodyText(page)).toContain("Pages: 9");

  const results = await new AxeBuilder({ page }).include("#print").analyze();
  expect(results.violations).toEqual([]);
  // (WebKit does not focus a clicked button: from the keyboard, the focus is in the pane.)
  await pane(page).getByRole("button", { name: "Print", exact: true }).focus();
  await page.keyboard.press("Escape");
  await expect(pane(page)).toHaveCount(0);
  await expect(page.getByRole("button", { name: "Print preview" })).toBeFocused();
});

test("draws the pages again when the document changes", async ({ page }) => {
  await open(page);
  await page.getByRole("button", { name: "Print preview" }).click();
  await expect(pane(page).getByText("Page 1 of 2")).toBeVisible();
  await page.evaluate(() => {
    const { editor } = window.foliEdit;
    editor.commands.selectAll();
    editor.commands.insertText("One page now.");
  });
  await expect(pane(page).getByText("Page 1 of 1")).toBeVisible();
  await expect(page.getByRole("region", { name: "Print preview" })).toContainText("One page now.");
});
