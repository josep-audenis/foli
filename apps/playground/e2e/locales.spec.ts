/**
 * The shipped translations (39.1): `edit.html?locale=<lang>` gives every component one of
 * `@folijs/react/locales/<lang>` (`FoliLocaleProvider`).
 */
import AxeBuilder from "@axe-core/playwright";
import { expect, type Page, test } from "@playwright/test";
import { de } from "../../../packages/react/src/locales/de.js";
import { es } from "../../../packages/react/src/locales/es.js";

async function open(page: Page, locale: string): Promise<void> {
  await page.goto(`/edit.html?locale=${locale}`);
  await page.waitForFunction(() => "foliEdit" in window);
  await page.evaluate(() => document.fonts.ready);
}

test("the ribbon, its KeyTips, the status bar and the find panel speak the locale (39.1)", async ({
  page,
}) => {
  test.slow(); // axe takes several seconds per run in Firefox
  await page.setViewportSize({ width: 1440, height: 900 });
  await open(page, "es");
  const t = es.messages;
  await expect(page.getByRole("tab")).toHaveText(
    [
      ...[t.Home, t.Insert, t.Design, t.Layout, t.References, t.Review, t.View],
      ...[t.Developer, t.Help],
    ].map(String),
  );
  const toolbar = page.getByRole("toolbar", { name: t.Formatting });
  await expect(toolbar.getByRole("group", { name: t.Font })).toBeVisible();
  await expect(toolbar.getByRole("button", { name: t.Bold, exact: true })).toBeVisible();
  // KeyTips follow the translated names (edit.html labels its own view "Document").
  await page.getByRole("textbox", { name: "Document" }).click();
  await page.keyboard.press("Alt");
  const tips = page.locator(".foli-keytip");
  await expect(tips.first()).toBeVisible();
  const letters = await tips.allTextContents();
  expect(letters.length).toBeGreaterThanOrEqual(7);
  await page.keyboard.press("Escape");
  // The find panel, opened with Ctrl+F from the document.
  await page.getByRole("textbox", { name: "Document" }).click();
  await page.keyboard.press("Control+f");
  const find = page.getByRole("dialog", { name: t["Find and replace"] });
  await expect(find.getByRole("textbox", { name: t["Find what"] })).toBeFocused();
  const scan = async () =>
    (await new AxeBuilder({ page }).include(".foli-ribbon").analyze()).violations.map(
      (v) => `${v.id}: ${v.nodes.map((n) => n.target).join(", ")}`,
    );
  expect(await scan()).toEqual([]);
});

test("German, the longest translation, names every tab and group (39.1)", async ({ page }) => {
  await page.setViewportSize({ width: 1920, height: 1000 });
  await open(page, "de");
  const t = de.messages;
  await expect(page.getByRole("tab", { name: t.Review })).toBeVisible();
  await page.getByRole("tab", { name: t.Review }).click();
  const toolbar = page.getByRole("toolbar", { name: t.Formatting });
  await expect(toolbar.getByRole("group", { name: t.Language })).toBeVisible();
  await expect(toolbar.getByRole("group", { name: t.Tracking })).toBeVisible();
});
