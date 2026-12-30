/**
 * Themes (Phase 55, ADR-0031): from the keyboard, a document's colors change with one choice, its
 * text, table, shape and charts with it; the pages show an entry before it is chosen, and go back
 * on Escape. The saved file holds the theme. Axe on the menus and dialogs. With `FOLI_THEME_OUT`
 * set, the file is written there, to read the same colors in Word.
 */
import { readFileSync, writeFileSync } from "node:fs";
import AxeBuilder from "@axe-core/playwright";
import { expect, type Page, test } from "@playwright/test";

/** What the page threw, by test: an entry's click may throw after it changed the document. */
const thrown: string[] = [];
test.beforeEach(({ page }) => {
  thrown.length = 0;
  page.on("pageerror", (error) => thrown.push(String(error)));
});
test.afterEach(() => expect(thrown).toEqual([]));

const CORPUS = new URL("../../../corpus/word/", import.meta.url);

/** The charts' document, with a colored text, a table in a style and a shape before them. */
async function open(page: Page): Promise<void> {
  await page.setViewportSize({ width: 1500, height: 1000 });
  await page.goto("/edit.html");
  await page.waitForFunction(() => "foliEdit" in window);
  const base64 = readFileSync(new URL("14-charts-smartart.docx", CORPUS)).toString("base64");
  await page.evaluate(async (data) => {
    await window.foliEdit.loadDocx(data);
    const { editor, commands } = window.foliEdit;
    editor.select(1, 8);
    editor.run(commands.setTextColor("#4472C4", { color: "accent1" }));
    editor.select(1);
    editor.run(commands.insertShape("rect"));
    editor.select(1);
    editor.run(commands.insertTable(2, 2));
    editor.run(commands.setTableStyle("Grid Table 4 Accent 1"));
  }, base64);
  await page.waitForFunction(
    () => document.querySelectorAll("section.foli-page [data-foli-graphic]").length >= 4,
  );
  await page.evaluate(() => document.fonts.ready);
}

/** What the pages draw in the theme's first accent: the text, the table's first row, the shape, a chart. */
const drawn = (page: Page) =>
  page.evaluate(() => {
    const hex = (css: string) =>
      (css.match(/\d+/g) ?? [])
        .slice(0, 3)
        .map((n) => Number(n).toString(16).padStart(2, "0"))
        .join("")
        .toUpperCase();
    const pages = "section.foli-page";
    const text = [...document.querySelectorAll(`${pages} span`)].find(
      (s) => !s.children.length && s.textContent === "Charts ",
    );
    const cell = document.querySelector(`${pages} td`);
    const fills = (selector: string) =>
      new Set(
        [...(document.querySelector(selector)?.querySelectorAll("rect, path") ?? [])]
          .map((el) => el.getAttribute("fill")?.slice(1).toUpperCase())
          .filter((c) => c && /^[0-9A-F]{6}$/.test(c)),
      );
    const shape = [...fills(`${pages} [data-foli-shape]`)];
    const chart = fills(`${pages} [data-foli-graphic=chart]`);
    return {
      text: text ? hex(getComputedStyle(text).color) : null,
      table: cell ? hex(getComputedStyle(cell).backgroundColor) : null,
      shape: shape[0],
      chart: ["156082", "1F6E9C", "A8502E"].find((c) => chart.has(c)),
    };
  });
const all = (color: string) => ({ text: color, table: color, shape: color, chart: color });
const OFFICE = all("156082");
const HARBOR = all("1F6E9C");

/** The tints and shades of it: the table's band and lines, the shape's outline, the heading. */
const shades = (page: Page) =>
  page.evaluate(() => {
    const css = (el: Element | null | undefined, property: string) =>
      el
        ? (getComputedStyle(el).getPropertyValue(property).match(/\d+/g) ?? [])
            .slice(0, 3)
            .map((n) => Number(n).toString(16).padStart(2, "0"))
            .join("")
            .toUpperCase()
        : null;
    const band = document.querySelectorAll("section.foli-page td")[2];
    const outline = document.querySelector("section.foli-page [data-foli-shape] [stroke^='#']");
    const heading = [...document.querySelectorAll("section.foli-page span")].find(
      (s) => !s.children.length && s.textContent === "Charts",
    );
    return {
      band: css(band, "background-color"),
      line: css(band, "border-bottom-color"),
      outline: outline?.getAttribute("stroke")?.slice(1).toUpperCase(),
      heading: css(heading, "color"),
    };
  });

const button = (page: Page, name: string) => page.getByRole("button", { name, exact: true });
const axe = async (page: Page, within: string) =>
  expect((await new AxeBuilder({ page }).include(within).analyze()).violations).toEqual([]);

test("a document's colors change with one choice, from the keyboard, and are saved", async ({
  page,
}) => {
  await open(page);
  expect(await drawn(page)).toEqual(OFFICE);
  const before = await page.evaluate(() => JSON.stringify(window.foliEdit.editor.getDocument()));

  // Design ▸ Themes by its KeyTips; the file's own theme is first, by its name.
  await page.getByRole("textbox", { name: "Document" }).focus();
  await page.keyboard.press("Alt");
  await page.keyboard.press("g");
  await page.keyboard.press("t");
  await page.keyboard.press("h");
  const menu = page.getByRole("menu");
  await expect(menu).toBeVisible();
  await expect(menu.getByRole("menuitemcheckbox").first()).toHaveAttribute("aria-checked", "true");
  await axe(page, "[role=menu]");
  await page.keyboard.press("ArrowDown");
  await expect(page.locator(":focus")).toContainText("Harbor");
  // The pages show it; the document does not have it.
  await expect.poll(() => drawn(page)).toEqual(HARBOR);
  expect(await page.evaluate(() => JSON.stringify(window.foliEdit.editor.getDocument()))).toBe(
    before,
  );
  await page.keyboard.press("Escape");
  await expect(menu).toHaveCount(0);
  await expect.poll(() => drawn(page)).toEqual(OFFICE);
  await expect(button(page, "Themes")).toBeFocused();

  await page.keyboard.press("Enter");
  await page.keyboard.press("ArrowDown");
  await page.keyboard.press("Enter");
  await expect(menu).toHaveCount(0);
  await expect.poll(() => drawn(page)).toEqual(HARBOR);

  // As Word 16 draws the file saved below (its PDF).
  expect(await shades(page)).toEqual({
    band: "C9E4F4",
    line: "5DAFDE",
    outline: "072A3F",
    heading: "175274",
  });

  // One step of undo, there and back.
  await button(page, "Themes").focus();
  await page.evaluate(() => window.foliEdit.view.focus());
  await page.keyboard.press("ControlOrMeta+z");
  await expect.poll(() => drawn(page)).toEqual(OFFICE);
  await page.keyboard.press("ControlOrMeta+y");
  await expect.poll(() => drawn(page)).toEqual(HARBOR);

  const saved = await page.evaluate(() => window.foliEdit.saveDocx());
  if (process.env.FOLI_THEME_OUT)
    writeFileSync(process.env.FOLI_THEME_OUT, Buffer.from(saved, "base64"));
  await page.evaluate((data) => window.foliEdit.loadDocx(data), saved);
  await expect.poll(() => drawn(page)).toEqual(HARBOR);
});

test("the pointer shows an entry, and leaving the menu ends it", async ({ page }) => {
  await open(page);
  await page.getByRole("tab", { name: "Design", exact: true }).click();
  await button(page, "Colors").click();
  await page.getByRole("menuitemcheckbox", { name: /^Clay/ }).hover();
  await expect.poll(() => drawn(page)).toEqual(all("A8502E"));
  await page.mouse.move(1200, 700);
  await expect.poll(() => drawn(page)).toEqual(OFFICE);
  await page.getByRole("menuitemcheckbox", { name: /^Harbor/ }).hover();
  await expect.poll(() => drawn(page)).toEqual(HARBOR);
  // A press on the document closes the menu, and what it showed with it.
  await page.mouse.click(900, 700);
  await expect(page.getByRole("menu")).toHaveCount(0);
  await expect.poll(() => drawn(page)).toEqual(OFFICE);
  // One picked with it: the caret is where it was, in the text drawn again.
  await page.evaluate(() => window.foliEdit.editor.select(1));
  await button(page, "Colors").click();
  await page.getByRole("menuitemcheckbox", { name: /^Clay/ }).click();
  await expect.poll(() => drawn(page)).toEqual(all("A8502E"));
  const at = () => page.evaluate(() => window.foliEdit.editor.state.selection.from);
  const from = await at();
  await page.keyboard.type("ab");
  expect(await at()).toBe(from + 2);
});

test("colors and fonts of one's own, a style set, spacing and a default; axe", async ({ page }) => {
  await open(page);
  await page.getByRole("tab", { name: "Design", exact: true }).click();
  await button(page, "Colors").click();
  await page.getByRole("menuitem", { name: "Customize Colors…" }).click();
  const colors = page.getByRole("dialog", { name: "Theme Colors" });
  await axe(page, "[role=dialog]");
  await colors.getByLabel("Accent 1").fill("#a8502e");
  await expect.poll(() => drawn(page)).toEqual(all("A8502E"));
  await page.keyboard.press("Escape");
  await expect.poll(() => drawn(page)).toEqual(OFFICE);
  await expect(button(page, "Colors")).toBeFocused();

  await button(page, "Fonts").click();
  await page.getByRole("menuitem", { name: "Customize Fonts…" }).click();
  const fonts = page.getByRole("dialog", { name: "Theme Fonts" });
  await axe(page, "[role=dialog]");
  await fonts.getByLabel("Heading font").fill("Georgia");
  await fonts.getByRole("button", { name: "OK" }).click();
  await expect(fonts).toHaveCount(0);
  const title = page.locator("section.foli-page span", { hasText: /^Charts $/ }).first();
  await expect(title).toHaveCSS("font-family", /^"?Georgia/);

  for (const [name, entry] of [
    ["Style Set", /^Report/],
    ["Paragraph Spacing", /^Airy/],
  ] as const) {
    await button(page, name).click();
    await axe(page, "[role=menu]");
    await page.getByRole("menuitemcheckbox", { name: entry }).click();
    await button(page, name).click();
    await expect(page.getByRole("menuitemcheckbox", { name: entry })).toHaveAttribute(
      "aria-checked",
      "true",
    );
    await page.keyboard.press("Escape");
  }
  await button(page, "Themes").click();
  await page.getByRole("menuitemcheckbox", { name: /^Harbor/ }).click();

  // The app keeps the look, and gives it to a new document.
  await button(page, "Set as Default").click();
  await page.getByRole("button", { name: "File" }).click();
  await page.getByRole("button", { name: "New" }).click();
  const theme = await page.evaluate(() => {
    window.foliEdit.validate();
    return window.foliEdit.editor.getDocument().theme;
  });
  expect(theme?.colors.accent1).toBe("1F6E9C");
});
