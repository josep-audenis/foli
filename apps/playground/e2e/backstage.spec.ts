/**
 * Word's File tab (37.3): `edit.html`'s ribbon has File before Home, opening `FoliBackstage`:
 * the focus in it and back, Info's properties (one undo step each) and statistics, Save As with
 * what each format leaves out, Print, the KeyTip F; axe.
 */
import AxeBuilder from "@axe-core/playwright";
import { expect, type Page, test } from "@playwright/test";

const file = (page: Page) => page.getByRole("button", { name: "File", exact: true });
const backstage = (page: Page) => page.getByRole("dialog", { name: "File" });

async function open(page: Page): Promise<void> {
  await page.goto("/edit.html");
  await page.waitForFunction(() => "foliEdit" in window);
  await page.evaluate(() => document.fonts.ready);
}

const properties = (page: Page) =>
  page.evaluate(() => window.foliEdit.editor.getDocument().properties ?? {});

test("File opens the backstage on Info and gives the focus back", async ({ page }) => {
  await open(page);
  // File comes first, before the tabs.
  const head = page.locator(".foli-ribbon-head");
  await expect(head.locator(":scope > *").first()).toHaveClass(/foli-ribbon-file/);
  await file(page).click();
  await expect(backstage(page)).toBeVisible();
  const info = backstage(page).getByRole("button", { name: "Info" });
  await expect(info).toHaveAttribute("aria-current", "page");
  await expect(info).toBeFocused();
  await expect(backstage(page).getByRole("heading", { name: "Info" })).toBeVisible();
  await expect(backstage(page).getByRole("heading", { name: "Statistics" })).toBeVisible();
  const results = await new AxeBuilder({ page }).include(".foli-backstage").analyze();
  expect(results.violations).toEqual([]);
  await page.keyboard.press("Escape");
  await expect(backstage(page)).toHaveCount(0);
  await expect(file(page)).toBeFocused();
  // Back does the same.
  await file(page).click();
  await backstage(page).getByRole("button", { name: "Back" }).click();
  await expect(backstage(page)).toHaveCount(0);
  await expect(file(page)).toBeFocused();
});

test("Info edits the document's properties, one undo step each", async ({ page }) => {
  await open(page);
  await file(page).click();
  const title = backstage(page).getByLabel("Title");
  await title.fill("Quarterly plan");
  await title.press("Enter");
  // The focus stays in the box (and in the backstage).
  await expect(title).toBeFocused();
  await backstage(page).getByLabel("Author").fill("Ann Lee");
  await backstage(page).getByLabel("Keywords").focus();
  expect(await properties(page)).toEqual({ title: "Quarterly plan", creator: "Ann Lee" });
  expect(await page.evaluate(() => window.foliEdit.editor.getDocument().schemaVersion)).toBe(14);
  await page.keyboard.press("Escape");
  await page.evaluate(() => window.foliEdit.editor.commands.undo());
  expect(await properties(page)).toEqual({ title: "Quarterly plan" });
  // The box shows what the document says now.
  await file(page).click();
  await expect(backstage(page).getByLabel("Author")).toHaveValue("");
  await expect(backstage(page).getByLabel("Title")).toHaveValue("Quarterly plan");
});

test("Save As lists the formats with what each leaves out, and hands the app the file", async ({
  page,
}) => {
  await open(page);
  await file(page).click();
  await backstage(page).getByRole("button", { name: "Save As" }).click();
  await expect(backstage(page).getByRole("heading", { name: "Save As" })).toBeVisible();
  const markdown = backstage(page).getByRole("button", { name: "Markdown (*.md)" });
  // The sample's heading and bold are Markdown's own; plain text has neither.
  await expect(markdown).toHaveAccessibleDescription("Keeps this document's text and structure.");
  await expect(
    backstage(page).getByRole("button", { name: "Plain Text (*.txt)" }),
  ).toHaveAccessibleDescription("Leaves out: Formatting.");
  // The playground gives no PDF (it needs a headless browser).
  await expect(backstage(page).getByRole("button", { name: "PDF (*.pdf)" })).toHaveCount(0);
  const results = await new AxeBuilder({ page }).include(".foli-backstage").analyze();
  expect(results.violations).toEqual([]);
  const downloaded = page.waitForEvent("download");
  await markdown.click();
  expect((await downloaded).suggestedFilename()).toBe("document.md");
  await expect(backstage(page)).toHaveCount(0);
  const saved = await page.evaluate(() => window.foliEdit.lastSaveAs);
  expect(saved?.format).toBe("markdown");
  expect(saved?.content).toContain("# Editing a Word document");
});

test("the backstage is modal: no KeyTips behind it, Tab stays in after a click on its text", async ({
  page,
}) => {
  await open(page);
  await file(page).click();
  await backstage(page).getByLabel("Subject").focus();
  await page.keyboard.press("Alt");
  await expect(page.locator(".foli-keytip")).toHaveCount(0);
  await page.keyboard.press("n");
  await expect(page.getByRole("tab", { name: "Home" })).toHaveAttribute("aria-selected", "true");
  await backstage(page).getByRole("heading", { name: "Statistics" }).click();
  await page.keyboard.press("Tab");
  expect(await page.evaluate(() => !!document.activeElement?.closest(".foli-backstage"))).toBe(
    true,
  );
});

test("comment-only: the properties show, read-only", async ({ page }) => {
  await page.goto("/edit.html?comment-only");
  await page.waitForFunction(() => "foliEdit" in window);
  await file(page).click();
  const title = backstage(page).getByLabel("Title");
  await expect(title).toHaveAttribute("readonly", "");
  await expect(backstage(page).getByRole("button", { name: "Print" })).toBeVisible();
});

test("Print shows the print preview; the KeyTip F opens the backstage", async ({ page }) => {
  await open(page);
  await page.getByRole("textbox", { name: "Document" }).click();
  await page.keyboard.press("Alt");
  await expect(page.locator(".foli-keytip", { hasText: /^F$/ })).toBeVisible();
  await page.keyboard.press("f");
  await expect(backstage(page)).toBeVisible();
  await backstage(page).getByRole("button", { name: "Print" }).click();
  await expect(backstage(page).getByRole("region", { name: "Print preview" })).toBeVisible();
  await expect(backstage(page).getByText(/^Page 1 of \d+$/)).toBeVisible();
  // Tab stays in the backstage (a modal dialog).
  for (let i = 0; i < 12; i++) await page.keyboard.press("Tab");
  expect(await page.evaluate(() => !!document.activeElement?.closest(".foli-backstage"))).toBe(
    true,
  );
  // In print the backstage is gone: the document's pages print.
  await page.emulateMedia({ media: "print" });
  await expect(backstage(page)).toBeHidden();
});
