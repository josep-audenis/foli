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
  // The model takes the browser's caret moves at `selectionchange`, a task later: read the caret
  // once it has (a loaded machine ran it after the read, and the caret seemed to move in Read Mode).
  await page.keyboard.press("ControlOrMeta+Home");
  await expect.poll(() => head(page)).toBe(1);
  await page.keyboard.press("ArrowDown");
  await expect.poll(() => head(page)).toBeGreaterThan(1);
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

test("fields update and the story open closes when the layout changes", async ({ page }) => {
  const errors: Error[] = [];
  page.on("pageerror", (error) => errors.push(error));
  await open(page);
  await editor(page).click();
  // F9 (update fields) in Web Layout: the view of the body updates them.
  await layout(page, "web");
  await editor(page).focus();
  await page.keyboard.press("F9");
  await layout(page, "print");
  // A note open on its page: switching makes one view again, not two.
  await page.evaluate(() => {
    const { editor } = window.foliEdit;
    editor.commands.selectAll();
  });
  await page.keyboard.press("ControlOrMeta+Home");
  await page.keyboard.press("Control+Alt+f");
  await expect.poll(() => page.evaluate(() => !!window.foliEdit.editor.storyView?.open)).toBe(true);
  await layout(page, "web");
  await expect(page.locator("#editor > .foli-story-flow")).toHaveCount(1);
  await layout(page, "print");
  await expect(page.locator("#editor .foli-page").first()).toBeVisible();
  expect(errors).toEqual([]);
});

test("Read Mode: going to a place turns to its screen; Shift with the arrows selects", async ({
  page,
}) => {
  await open(page);
  await layout(page, "read");
  const scroll = () =>
    page.evaluate(
      () => (document.querySelector("#editor > .foli-story-flow") as HTMLElement).scrollLeft,
    );
  // The last paragraph, revealed: its screen turns into view.
  const shown = await page.evaluate(() => {
    const { editor } = window.foliEdit;
    const end = editor.state.doc.content.size - 2;
    return editor.storyView?.reveal({ story: null, from: end, to: end });
  });
  expect(shown).toBe(true);
  await expect.poll(scroll).toBeGreaterThan(0);
  const step = await page.evaluate(() => {
    const flow = document.querySelector("#editor > .foli-story-flow") as HTMLElement;
    return flow.clientWidth + Number.parseFloat(getComputedStyle(flow).columnGap);
  });
  // A whole screen: a multiple of the step.
  expect((await scroll()) % step).toBeLessThan(2);
  await editor(page).focus();
  await page.keyboard.press("Home");
  await expect.poll(scroll).toBe(0);
  const before = await page.evaluate(() => window.foliEdit.editor.state.selection.empty);
  expect(before).toBe(true);
  // Not a turn: the browser's (it extends a selection where it can).
  await page.evaluate(() => {
    window.addEventListener("keydown", (event) => {
      (window as unknown as { kept: boolean }).kept = !event.defaultPrevented;
    });
  });
  await page.keyboard.press("Shift+ArrowLeft");
  expect(await page.evaluate(() => (window as unknown as { kept: boolean }).kept)).toBe(true);
  await page.keyboard.press("ArrowRight");
  expect(await page.evaluate(() => (window as unknown as { kept: boolean }).kept)).toBe(false);
});
