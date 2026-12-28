/**
 * Styles made and changed (Phase 50): the Styles pane, New Style and Modify Style, the gallery's
 * menu, what is applied here, and the phase's acceptance: Heading 1 changed once.
 */
import AxeBuilder from "@axe-core/playwright";
import { expect, type Page, test } from "@playwright/test";

const editor = (page: Page) => page.getByRole("textbox", { name: "Document" });
const pane = (page: Page) => page.getByRole("region", { name: "Styles", exact: true });
const applied = (page: Page) => page.getByRole("region", { name: "Applied formatting" });

async function open(page: Page): Promise<void> {
  await page.goto("/edit.html");
  await page.waitForFunction(() => "foliEdit" in window);
  await page.evaluate(() => {
    const p = (text: string, style?: string) => ({
      type: "paragraph",
      attrs: style ? { style } : {},
      content: [{ type: "text", text }],
    });
    const { sample } = window.foliEdit;
    window.foliEdit.load({
      ...sample,
      comments: [],
      content: {
        type: "doc",
        content: [
          p("First chapter", "Heading1"),
          p("Text of the first."),
          p("Second chapter", "Heading1"),
          p("Text of the second."),
          p("Third chapter", "Heading1"),
          p("Text of the third."),
        ],
      },
    } as typeof sample);
  });
  await page.evaluate(() => document.fonts.ready);
}
const settled = (page: Page) =>
  page.evaluate(
    () => new Promise((done) => requestAnimationFrame(() => requestAnimationFrame(done))),
  );
const colorOf = (page: Page, text: string) =>
  page
    .getByText(text, { exact: true })
    .first()
    .evaluate((e) => getComputedStyle(e).color);
const documentNow = (page: Page) =>
  page.evaluate(() => JSON.stringify(window.foliEdit.editor.getDocument()));

test("Heading 1 changed once changes every heading; one undo takes it back", async ({ page }) => {
  await open(page);
  // A table of contents: its levels are the headings' outline levels.
  await editor(page).getByText("First chapter").click();
  await page.keyboard.press("Home");
  await page.getByRole("tab", { name: "References", exact: true }).click();
  await page.getByRole("button", { name: "Table of contents", exact: true }).first().click();
  const automatic = page.getByRole("menuitem").first();
  if (await automatic.isVisible()) await automatic.click();
  const contents = () =>
    page.evaluate(() =>
      window.foliEdit.editor
        .getDocument()
        .content.content?.flatMap((n) => (/^TOC/.test(String(n.attrs?.style)) ? [n] : []))
        .map((n) => [n.attrs?.style, JSON.stringify(n.content).includes("chapter")]),
    );
  const levels = await contents();
  expect(levels?.length).toBeGreaterThanOrEqual(3);
  const before = await documentNow(page);
  await page.getByRole("tab", { name: "Home", exact: true }).click();
  await page.getByRole("option", { name: "Heading 1" }).click({ button: "right" });
  await page.getByRole("menuitem", { name: "Modify…" }).click();
  await page.getByRole("button", { name: "Font…" }).click();
  await page.getByLabel("Size", { exact: true }).last().fill("30");
  await page.getByRole("button", { name: "Close", exact: true }).click();
  await page.getByRole("button", { name: "Paragraph…", exact: true }).click();
  await page.getByLabel("Alignment", { exact: true }).selectOption("center");
  await page.getByRole("button", { name: "Close", exact: true }).click();
  expect(await documentNow(page)).toBe(before);
  await page.getByRole("button", { name: "OK", exact: true }).click();
  await expect(page.getByRole("dialog")).toHaveCount(0);
  await settled(page);
  const look = () =>
    editor(page).evaluate((root) =>
      ["First chapter", "Second chapter", "Third chapter"].map((text) => {
        const found = [...root.querySelectorAll("span")].filter((e) => e.textContent === text);
        const span = found.at(-1) as HTMLElement;
        const { fontSize } = getComputedStyle(span);
        return [fontSize, getComputedStyle(span.closest("h1, p") as Element).textAlign];
      }),
    );
  expect(await look()).toEqual([
    ["40px", "center"],
    ["40px", "center"],
    ["40px", "center"],
  ]);
  expect(await contents()).toEqual(levels);
  await editor(page).getByText("Text of the first.").click();
  await page.keyboard.press("Control+z");
  expect(await documentNow(page)).toBe(before);
  await page.keyboard.press("Control+y");
  expect((await look())[1]).toEqual(["40px", "center"]);
  // Saved and opened again it is the same style.
  await page.evaluate(async () => {
    const { foliEdit } = window;
    await foliEdit.loadDocx(await foliEdit.saveDocx());
  });
  await settled(page);
  expect((await look())[2]).toEqual(["40px", "center"]);
});

test("the pane by keyboard: opened, a style applied, its menu, closed", async ({ page }) => {
  await open(page);
  await editor(page).getByText("Text of the first.").click();
  await page.keyboard.press("Control+Alt+Shift+KeyS");
  await expect(pane(page)).toBeVisible();
  await pane(page).getByRole("button", { name: "Normal", exact: true }).focus();
  await page.keyboard.press("ArrowDown");
  await page.keyboard.press("ArrowDown");
  await expect(pane(page).getByRole("button", { name: "Heading 1", exact: true })).toBeFocused();
  await page.keyboard.press("Enter");
  await expect(pane(page).getByRole("button", { name: "Heading 1", exact: true })).toHaveAttribute(
    "aria-current",
    "true",
  );
  expect(await colorOf(page, "Text of the first.")).toBe(await colorOf(page, "First chapter"));
  await pane(page).getByRole("button", { name: "Heading 1", exact: true }).focus();
  await page.keyboard.press("ArrowRight");
  await page.keyboard.press("Enter");
  const menu = page.getByRole("menu", { name: "Style options" });
  await expect(menu).toBeVisible();
  await page.keyboard.press("Escape");
  await expect(menu).toHaveCount(0);
  await expect(pane(page).getByRole("button", { name: "Heading 1", exact: true })).toBeFocused();
  await page.keyboard.press("Escape");
  await expect(pane(page)).toHaveCount(0);
  await expect(editor(page)).toBeFocused();
});

test("a style from the selection, updated to match, then deleted", async ({ page }) => {
  await open(page);
  await editor(page).getByText("Text of the first.").click({ clickCount: 3 });
  await page.keyboard.press("Control+b");
  await page.getByRole("button", { name: "Styles pane", exact: true }).click();
  await pane(page).getByRole("button", { name: "New Style…" }).click();
  await expect(page.getByLabel("Name", { exact: true })).toBeFocused();
  await page.keyboard.type("Lead");
  await page.keyboard.press("Enter");
  const lead = pane(page).getByRole("button", { name: "Lead", exact: true });
  await expect(lead).toHaveAttribute("aria-current", "true");
  await editor(page).getByText("Text of the second.").click({ clickCount: 3 });
  await lead.click();
  await page.keyboard.press("Control+i");
  await pane(page).getByRole("button", { name: "Lead, more options" }).click();
  await page.getByRole("menuitem", { name: "Update Lead to match the selection" }).click();
  const font = (text: string) =>
    editor(page)
      .getByText(text)
      .first()
      .evaluate((e) => {
        const { fontWeight, fontStyle } = getComputedStyle(e);
        return [fontWeight, fontStyle];
      });
  await expect.poll(() => font("Text of the first.")).toEqual(["700", "italic"]);
  await pane(page).getByRole("button", { name: "Lead, more options" }).click();
  await page.getByRole("menuitem", { name: "Delete Lead" }).click();
  await expect(lead).toHaveCount(0);
  await expect.poll(() => font("Text of the first.")).toEqual(["400", "normal"]);
  await editor(page).getByText("Text of the third.").click();
  await page.keyboard.press("Control+z");
  await expect.poll(() => font("Text of the first.")).toEqual(["700", "italic"]);
  expect(await page.evaluate(() => window.foliEdit.validate())).toBe(true);
});

test("Shift+F1 says what is applied, and clears each part alone", async ({ page }) => {
  await open(page);
  await editor(page).getByText("Second chapter").click({ clickCount: 3 });
  await page.keyboard.press("Control+i");
  await page.keyboard.press("Control+e");
  await page.keyboard.press("Shift+F1");
  await expect(applied(page)).toContainText("Heading 1");
  await expect(applied(page)).toContainText("Italic");
  await applied(page).getByRole("button", { name: "Clear the text formatting" }).click();
  await expect(applied(page)).not.toContainText("Italic");
  await applied(page).getByRole("button", { name: "Clear the paragraph style" }).click();
  await expect(applied(page)).toContainText("Normal");
  await page.keyboard.press("Shift+F1");
  await expect(applied(page)).toHaveCount(0);
});

test("no accessibility faults in the panes and the dialog, wide and narrow", async ({ page }) => {
  await open(page);
  await editor(page).getByText("Text of the first.").click();
  await page.keyboard.press("Control+Alt+Shift+KeyS");
  await page.keyboard.press("Shift+F1");
  for (const width of [1280, 390]) {
    await page.setViewportSize({ width, height: 800 });
    await settled(page);
    await expect(pane(page)).toBeVisible();
    const found = await new AxeBuilder({ page }).include(".foli-styles").analyze();
    expect(found.violations.map((v) => `${v.id}: ${v.nodes[0]?.html}`)).toEqual([]);
    const box = await page.locator(".foli-styles").boundingBox();
    expect((box?.x ?? 0) + (box?.width ?? 0)).toBeLessThanOrEqual(width);
  }
  await page.setViewportSize({ width: 1280, height: 800 });
  await pane(page).getByRole("button", { name: "New Style…" }).click();
  const found = await new AxeBuilder({ page }).include(".foli-style-dialog").analyze();
  expect(found.violations.map((v) => `${v.id}: ${v.nodes[0]?.html}`)).toEqual([]);
});

test("a style changed from an open header changes the body and the header", async ({ page }) => {
  await open(page);
  const size = (text: string) =>
    page
      .getByText(text, { exact: true })
      .first()
      .evaluate((e) => getComputedStyle(e).fontSize);
  await page.evaluate(() => window.foliEdit.editor.storyView?.edit("header", 0));
  await page.keyboard.type("Top of the page");
  await page.getByRole("tab", { name: "Home", exact: true }).click();
  await page.getByRole("option", { name: "Normal" }).click({ button: "right" });
  await page.getByRole("menuitem", { name: "Modify…" }).click();
  await page.getByRole("button", { name: "Font…" }).click();
  await page.getByLabel("Size", { exact: true }).last().fill("30");
  await page.getByRole("button", { name: "Close", exact: true }).click();
  await page.getByRole("button", { name: "OK", exact: true }).click();
  await expect.poll(() => size("Text of the first.")).toBe("40px");
  await expect.poll(() => size("Top of the page")).toBe("40px");
  // Still open, its text as it was typed; undone from there, all go back.
  await page.keyboard.press("Control+z");
  await expect.poll(() => size("Text of the first.")).not.toBe("40px");
  await expect.poll(() => size("Top of the page")).not.toBe("40px");
  expect(await page.evaluate(() => window.foliEdit.validate())).toBe(true);
});
