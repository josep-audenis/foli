/**
 * Word's group shrinking (39.6): before groups go under More, large buttons become small and
 * then a group becomes one button that opens it. Every tab fits at 1280, 1440 and 1920 px, in
 * English and in German (the longest translation).
 */
import { readFileSync } from "node:fs";
import AxeBuilder from "@axe-core/playwright";
import { expect, type Page, test } from "@playwright/test";
import { de } from "../../../packages/react/src/locales/de.js";

const CORPUS = new URL("../../../corpus/word/", import.meta.url);

async function open(page: Page, locale: string): Promise<void> {
  await page.goto(`/edit.html${locale ? `?locale=${locale}` : ""}`);
  await page.waitForFunction(() => "foliEdit" in window);
  // A table, a picture: their tabs show with the selection.
  const base64 = readFileSync(new URL("06-price-schedule.docx", CORPUS)).toString("base64");
  await page.evaluate((data) => window.foliEdit.loadDocx(data), base64);
  await page.waitForFunction(() => document.querySelectorAll("section.foli-page").length >= 1);
  await page.evaluate(() => document.fonts.ready);
}

for (const locale of ["", "de"]) {
  const t = (english: string) =>
    locale ? ((de.messages as Record<string, string>)[english] ?? english) : english;
  test(`every tab fits at 1280, 1440 and 1920 px${locale ? ` in ${locale}` : ""} (39.6)`, async ({
    page,
  }) => {
    test.slow();
    await page.setViewportSize({ width: 1920, height: 1000 });
    await open(page, locale);
    await page.getByRole("textbox", { name: "Document" }).locator("td").first().click();
    const toolbar = page.getByRole("toolbar", { name: t("Formatting") });
    const more = toolbar.getByRole("button", { name: t("More"), exact: true });
    const tabs = await page.getByRole("tab").allTextContents();
    expect(tabs).toContain(t("Table Layout"));
    const over: string[] = [];
    for (const width of [1920, 1440, 1280]) {
      await page.setViewportSize({ width, height: 1000 });
      for (const name of tabs) {
        await page.getByRole("tab", { name, exact: true }).click();
        // Measured again for the tab and the width: settled once More is placed.
        await page.waitForTimeout(150);
        if (await more.isVisible()) over.push(`${name} at ${width}`);
      }
    }
    expect(over).toEqual([]);
  });
}

for (const locale of ["", "de"]) {
  const t = (english: string) =>
    locale ? ((de.messages as Record<string, string>)[english] ?? english) : english;
  test(`a chart's Format tab fits at 1280, 1440 and 1920 px${locale ? ` in ${locale}` : ""} (40.4)`, async ({
    page,
  }) => {
    await page.setViewportSize({ width: 1920, height: 1000 });
    await page.goto(`/edit.html${locale ? `?locale=${locale}` : ""}`);
    await page.waitForFunction(() => "foliEdit" in window);
    const base64 = readFileSync(new URL("14-charts-smartart.docx", CORPUS)).toString("base64");
    await page.evaluate((data) => window.foliEdit.loadDocx(data), base64);
    await page.waitForFunction(() => document.querySelectorAll("[data-foli-graphic]").length >= 13);
    await page.locator("section.foli-page [data-foli-graphic]").first().click();
    const toolbar = page.getByRole("toolbar", { name: t("Formatting") });
    const more = toolbar.getByRole("button", { name: t("More"), exact: true });
    const over: string[] = [];
    for (const width of [1920, 1440, 1280]) {
      await page.setViewportSize({ width, height: 1000 });
      await page.getByRole("tab", { name: t("Format"), exact: true }).click();
      await page.waitForTimeout(150);
      if (await more.isVisible()) over.push(`Format at ${width}`);
    }
    expect(over).toEqual([]);
  });
}

test("a collapsed group opens under its button, with the pointer and the arrow keys (39.6)", async ({
  page,
}) => {
  test.slow(); // axe takes several seconds per run in Firefox
  await page.setViewportSize({ width: 1280, height: 1000 });
  await open(page, "");
  await page.getByRole("textbox", { name: "Document" }).locator("td").first().click();
  await page.getByRole("tab", { name: "Table Design" }).click();
  const toolbar = page.getByRole("toolbar", { name: "Formatting" });
  const button = toolbar.locator(".foli-toolbar-collapse");
  await expect(button).toHaveCount(1);
  const name = (await button.textContent())?.trim() ?? "";
  await expect(button).toHaveAttribute("aria-expanded", "false");
  await page.screenshot({
    path: "test-results/ribbon-fit-table-design-1280.png",
    clip: { x: 0, y: 0, width: 1280, height: 180 },
  });
  // The pointer: open, its items there, a press outside closes it.
  await button.click();
  await expect(button).toHaveAttribute("aria-expanded", "true");
  const group = toolbar.getByRole("group", { name, exact: true });
  await expect(group).toBeVisible();
  const scan = async () =>
    (await new AxeBuilder({ page }).include(".foli-ribbon").analyze()).violations.map(
      (v) => `${v.id}: ${v.nodes.map((n) => n.target).join(", ")}`,
    );
  expect(await scan()).toEqual([]);
  // (In another cell: the table tabs stay.)
  await page.getByRole("textbox", { name: "Document" }).locator("td").nth(1).click();
  await expect(button).toHaveAttribute("aria-expanded", "false");
  await expect(group).toBeHidden();
  // The keyboard: End goes to the last item, the arrows walk back into the collapsed group,
  // which opens on the way; Escape closes it, the focus on its button.
  await page.getByRole("tab", { name: "Table Design" }).focus();
  await page.keyboard.press("Tab");
  await page.keyboard.press("End");
  for (let i = 0; i < 12 && (await button.getAttribute("aria-expanded")) !== "true"; i++)
    await page.keyboard.press("ArrowLeft");
  await expect(button).toHaveAttribute("aria-expanded", "true");
  await expect(group.locator(":focus")).toHaveCount(1);
  await page.keyboard.press("Escape");
  await expect(button).toHaveAttribute("aria-expanded", "false");
  await expect(button).toBeFocused();
  // Wider, it is a group again.
  await page.setViewportSize({ width: 1920, height: 1000 });
  await expect(button).toHaveCount(0);
  await expect(toolbar.getByRole("group", { name, exact: true })).toBeVisible();
});

test("narrow, the ribbon keeps a tab stop that shows, and an open group stays on the page (39.6)", async ({
  page,
}) => {
  await page.setViewportSize({ width: 600, height: 900 });
  await open(page, "");
  const focused = page.locator(".foli-ribbon :focus");
  // Every group of Table Design folds at 600 px: the first one's button is the tab stop.
  await page.getByRole("textbox", { name: "Document" }).locator("td").first().click();
  await page.getByRole("tab", { name: "Table Design" }).focus();
  await page.keyboard.press("Tab");
  await expect(focused).toBeVisible();
  await expect(focused).not.toHaveClass(/foli-ribbon-collapse/);
  await page.getByRole("tab", { name: "Home" }).focus();
  await page.keyboard.press("Enter");
  await page.keyboard.press("Tab");
  await expect(focused).toBeVisible();
  await expect(focused).not.toHaveClass(/foli-ribbon-collapse/);
  for (const button of await page.locator(".foli-toolbar-collapse").all()) {
    await button.click();
    const panel = page.locator(".foli-toolbar-collapsed-panel:not([hidden])");
    const box = await panel.boundingBox();
    expect(box).not.toBeNull();
    expect(box?.x ?? -1).toBeGreaterThanOrEqual(0);
    expect((box?.x ?? 0) + (box?.width ?? 0)).toBeLessThanOrEqual(600);
    // The group as it is in the row: wider than its button.
    expect(box?.width ?? 0).toBeGreaterThan((await button.boundingBox())?.width ?? 0);
    await button.click();
    await expect(panel).toHaveCount(0);
  }
});
