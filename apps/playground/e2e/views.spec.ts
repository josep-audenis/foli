/**
 * Word's views (37.4): Web Layout (one flow at the window's width, no pages) and Read Mode
 * (read-only, columns of the screen's height, the arrows turning), switched on the same editor:
 * `edit.html` makes another view when `setViewLayout` asks. The document, undo and the caret go
 * on across switches.
 */
import { expect, type Page, test } from "@playwright/test";

const editor = (page: Page) => page.getByRole("textbox", { name: "Document" });

async function open(page: Page): Promise<void> {
  await page.goto("/edit.html?toolbar");
  await page.waitForFunction(() => "foliEdit" in window);
  await page.evaluate(() => document.fonts.ready);
  // Enough text for several pages, and for several columns in Read Mode.
  await page.evaluate(() => {
    const sample = window.foliEdit.sample;
    const words = "The quick brown fox jumps over the lazy dog near the river bank. ".repeat(12);
    window.foliEdit.load({
      ...sample,
      content: {
        type: "doc",
        content: Array.from({ length: 30 }, (_, i) => ({
          type: "paragraph",
          content: [{ type: "text", text: `${i + 1}. ${words}` }],
        })),
      },
    });
  });
}

const layout = (page: Page, to: "print" | "web" | "read") =>
  page.evaluate((next) => {
    const { editor, commands } = window.foliEdit;
    editor.run(commands.setViewLayout(next));
  }, to);
const head = (page: Page) => page.evaluate(() => window.foliEdit.editor.state.selection.head);

test("Web Layout: one flow at the window's width, editing, undo and the caret kept", async ({
  page,
}) => {
  await open(page);
  await editor(page).click();
  await page.keyboard.press("ControlOrMeta+Home");
  await page.keyboard.press("End");
  await page.keyboard.type("XY");
  const caret = await head(page);
  await expect(page.locator("#editor .foli-page").first()).toBeVisible();
  await layout(page, "web");
  await expect(page.locator("#editor .foli-page")).toHaveCount(0);
  const flow = page.locator("#editor > .foli-story-flow");
  await expect(flow).toHaveCount(1);
  // As wide as the view (not a page's width).
  const widths = await page.evaluate(() => {
    const host = document.getElementById("editor") as HTMLElement;
    const flow = host.querySelector(".foli-story-flow") as HTMLElement;
    return { host: host.clientWidth, flow: flow.offsetWidth };
  });
  expect(widths.flow).toBeGreaterThan(widths.host - 80);
  // The focus and the caret stayed: typing goes on where it was.
  await expect(editor(page)).toBeFocused();
  expect(await head(page)).toBe(caret);
  await page.keyboard.type("Z");
  expect(await page.evaluate(() => window.foliEdit.editor.state.doc.textContent)).toContain("XYZ");
  // Undo goes back over the switch.
  await page.evaluate(() => {
    window.foliEdit.editor.commands.undo();
    window.foliEdit.editor.commands.undo();
  });
  expect(await page.evaluate(() => window.foliEdit.editor.state.doc.textContent)).not.toContain(
    "XY",
  );
  await layout(page, "print");
  await expect(page.locator("#editor .foli-page").first()).toBeVisible();
});

test("Read Mode: read-only columns the keys turn; back to the pages at the caret", async ({
  page,
}) => {
  await open(page);
  await editor(page).click();
  await page.keyboard.press("ControlOrMeta+Home");
  await page.keyboard.press("ArrowDown");
  const caret = await head(page);
  const text = await page.evaluate(() => window.foliEdit.editor.state.doc.textContent);
  await layout(page, "read");
  await expect(editor(page)).toHaveAttribute("contenteditable", "false");
  const scroll = () =>
    page.evaluate(
      () => (document.querySelector("#editor > .foli-story-flow") as HTMLElement).scrollLeft,
    );
  expect(await scroll()).toBe(0);
  const columns = await page.evaluate(() => {
    const flow = document.querySelector("#editor > .foli-story-flow") as HTMLElement;
    return flow.scrollWidth / flow.clientWidth;
  });
  expect(columns).toBeGreaterThan(1.5);
  await editor(page).focus();
  await page.keyboard.press("ArrowRight");
  await expect.poll(scroll).toBeGreaterThan(0);
  await page.keyboard.press("ArrowLeft");
  await expect.poll(scroll).toBe(0);
  await page.keyboard.press("End");
  await expect.poll(scroll).toBeGreaterThan(0);
  await page.keyboard.press("Home");
  await expect.poll(scroll).toBe(0);
  // Nothing typed goes in.
  await page.keyboard.type("nope");
  expect(await page.evaluate(() => window.foliEdit.editor.state.doc.textContent)).toBe(text);
  await layout(page, "print");
  await expect(editor(page)).toHaveAttribute("contenteditable", "true");
  expect(await head(page)).toBe(caret);
  await expect(editor(page)).toBeFocused();
});
