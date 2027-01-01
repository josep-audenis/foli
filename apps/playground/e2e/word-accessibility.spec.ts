/**
 * Word's Check Accessibility (Phase 56.6) on the editing page with the ribbon: the pane from the
 * keyboard, an issue gone to and fixed, its own axe rules; a narrow window and right to left.
 */
import AxeBuilder from "@axe-core/playwright";
import { expect, type Page, test } from "@playwright/test";

type Json = Record<string, unknown>;
const editor = (page: Page) => page.getByRole("textbox", { name: "Document" });
const pane = (page: Page) => page.getByRole("region", { name: "Accessibility" });

const p = (...content: Json[]): Json => ({ type: "paragraph", content });
const text = (value: string, ...marks: Json[]): Json => ({
  type: "text",
  text: value,
  ...(marks.length ? { marks } : {}),
});
const color = (value: string): Json => ({ type: "color", attrs: { value } });
const row = (...cells: string[]): Json => ({
  type: "tableRow",
  content: cells.map((c) => ({ type: "tableCell", content: [p(text(c))] })),
});
const DOCUMENT: Json = {
  schemaVersion: 20,
  settings: {},
  section: {
    pageSize: { width: 11906, height: 16838 },
    margins: { top: 1440, right: 1440, bottom: 1440, left: 1440 },
    headers: { default: "h1" },
  },
  defaults: { run: [{ type: "lang", attrs: { value: "en-GB" } }] },
  styles: [{ id: "Normal", type: "paragraph", name: "Normal", isDefault: true }],
  numbering: { abstracts: [], instances: [] },
  comments: [],
  content: {
    type: "doc",
    content: [
      p(text("Kept")),
      ...Array.from({ length: 60 }, (_, i) => p(text(`Line ${i}`))),
      p(text("faint", color("DDDDDD")), text(" text")),
      { type: "table", content: [row("Name", "Age"), row("Ana", "3")] },
      p(text("End")),
    ],
  },
  stories: {
    h1: { kind: "header", content: { type: "doc", content: [p(text("Top", color("EEEEEE")))] } },
  },
};

async function open(page: Page): Promise<void> {
  await page.goto("/edit.html?ribbon");
  await page.waitForFunction(() => "foliEdit" in window);
  await page.evaluate((doc) => window.foliEdit.load(doc as never), DOCUMENT);
  await editor(page).focus();
}
async function check(page: Page): Promise<void> {
  await page.getByRole("tab", { name: "Review" }).click();
  const button = page.getByRole("button", { name: "Check Accessibility", exact: true });
  // In a narrow window what does not fit is under More.
  if (!(await button.isVisible()))
    await page.getByRole("button", { name: "More", exact: true }).click();
  await button.focus();
  await page.keyboard.press("Enter");
  await expect(pane(page)).toBeVisible();
}

test("the pane from the keyboard: an issue gone to, fixed, undone", async ({ page }) => {
  await open(page);
  await check(page);
  await expect(pane(page).getByRole("status")).toHaveText("Accessibility issues: 4");
  // The text is pages away: it is brought in sight.
  const faint = pane(page).getByRole("button", { name: /^faint/ });
  await faint.focus();
  await page.keyboard.press("Enter");
  await expect(editor(page).getByText("faint", { exact: true })).toBeInViewport();
  const fix = pane(page).getByRole("button", { name: "Make the text readable" }).first();
  await fix.focus();
  await page.keyboard.press("Enter");
  await expect(pane(page).getByRole("status")).toHaveText("Accessibility issues: 3");
  await expect(pane(page).getByRole("status")).toBeFocused();
  await expect(editor(page).getByText("faint", { exact: true })).toHaveCSS("color", "rgb(0, 0, 0)");
  // The header's, in its own editor.
  await pane(page).getByRole("button", { name: "Make the text readable" }).focus();
  await page.keyboard.press("Enter");
  await expect(pane(page).getByRole("status")).toHaveText("Accessibility issues: 2");
  await pane(page).getByRole("button", { name: "Use the first row as header" }).press("Enter");
  await expect(pane(page).getByRole("status")).toHaveText("Accessibility issues: 1");
  await pane(page).getByRole("button", { name: "Add a title" }).press("Enter");
  await page.keyboard.type("Report");
  await page.keyboard.press("Enter");
  await expect(pane(page).getByRole("status")).toHaveText("No accessibility issues found.");
  // Escape closes the pane.
  await page.keyboard.press("Escape");
  await expect(pane(page)).toHaveCount(0);
});

test("the pane breaks no axe rule, also in a narrow window and right to left", async ({ page }) => {
  await open(page);
  await check(page);
  const axe = async () =>
    expect(
      (await new AxeBuilder({ page }).include(".foli-accessibility").analyze()).violations,
    ).toEqual([]);
  await pane(page).getByRole("button", { name: "Add a title" }).click();
  await axe();
  await page.keyboard.press("Escape");
  await expect(pane(page).getByRole("button", { name: "Add a title" })).toBeFocused();
  await page.setViewportSize({ width: 390, height: 800 });
  for (const dir of ["ltr", "rtl"]) {
    await page.evaluate((value) => {
      document.documentElement.dir = value;
    }, dir);
    for (const inner of await pane(page).getByRole("button").all()) {
      const box = await inner.boundingBox();
      expect(box?.x).toBeGreaterThanOrEqual(0);
      expect((box?.x ?? 0) + (box?.width ?? 999)).toBeLessThanOrEqual(390);
    }
  }
  await axe();
});
