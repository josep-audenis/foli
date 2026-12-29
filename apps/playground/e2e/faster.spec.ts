/**
 * Phase 52, from the keyboard: the search for a command, the list of undo steps, Repeat, a paste
 * switched in place, AutoFormat taken back or stopped.
 */
import AxeBuilder from "@axe-core/playwright";
import { expect, type Page, test } from "@playwright/test";

const MOD = "ControlOrMeta";
const editor = (page: Page) => page.getByRole("textbox", { name: "Document" });
const search = (page: Page) => page.getByRole("combobox", { name: "Search for a command" });
const chosen = (page: Page) =>
  page.locator(".foli-search-list").getByRole("option", { selected: true });
const menu = (page: Page) => page.getByRole("menu");
const texts = (page: Page) =>
  page.evaluate(() =>
    (window.foliEdit.editor.getDocument().content.content ?? []).map((p) =>
      (p.content ?? []).map((n) => n.text ?? "").join(""),
    ),
  );
const saved = (page: Page) =>
  page.evaluate(() => JSON.stringify(window.foliEdit.editor.getDocument().content));
/** The menu's entries, the one with the focus with a star. */
const entries = (page: Page) =>
  menu(page).evaluate((element) =>
    [...element.querySelectorAll("[role^=menuitem]")].map(
      (item) => `${item === document.activeElement ? "*" : ""}${item.textContent}`,
    ),
  );
const axe = async (page: Page, part: string) => {
  const { violations } = await new AxeBuilder({ page }).include(part).analyze();
  expect(violations).toEqual([]);
};

async function open(page: Page, query = "title&keys=word"): Promise<void> {
  await page.goto(`/edit.html?${query}`);
  await page.waitForFunction(() => "foliEdit" in window);
  await page.evaluate(() =>
    window.foliEdit.load({
      ...window.foliEdit.sample,
      content: {
        type: "doc",
        content: ["One two", "Three"].map((text) => ({
          type: "paragraph",
          content: [{ type: "text", text }],
        })),
      },
    } as never),
  );
  // The toolbar is drawn for the new document.
  await page.evaluate(
    () => new Promise((done) => requestAnimationFrame(() => requestAnimationFrame(done))),
  );
  await editor(page).focus();
  await page.keyboard.press(`${MOD}+Home`);
}
/** A paste of what another app copied: the same in every engine, whose own clipboards differ. */
const paste = (page: Page) =>
  page.evaluate(() => {
    const types: Record<string, string> = {
      "text/html": '<p style="color:#c00000">Red <b>bold</b></p>',
      "text/plain": "Red bold",
    };
    const data = { getData: (type: string) => types[type] ?? "", files: [], items: [], types: [] };
    window.foliEdit.editor.storyView?.paste?.(data as never);
  });

test.describe("the search for a command (52.1)", () => {
  // Apple's keyboards type a letter with Option+Q: Playwright's WebKit says it is a Mac's only
  // there, and here the key is the same in the three engines.
  test("Alt+Q, landscape, Enter turns the page", async ({ page }) => {
    await open(page);
    const wide = () =>
      page.evaluate(() => {
        const box = document.querySelector(".foli-page")?.getBoundingClientRect();
        return !!box && box.width > box.height;
      });
    expect(await wide()).toBe(false);
    await page.keyboard.press("Alt+q");
    await expect(search(page)).toBeFocused();
    // Alt+Q is not Alt: no KeyTips.
    await expect(page.locator(".foli-keytip")).toHaveCount(0);
    await page.keyboard.type("landscape");
    await expect(chosen(page)).toContainText("Landscape");
    await axe(page, ".foli-title-bar");
    await page.keyboard.press("Enter");
    await expect.poll(wide).toBe(true);
    await expect(editor(page)).toBeFocused();
    // Typing goes on in the document; two undos take back both.
    await page.keyboard.type("X");
    await expect.poll(async () => (await texts(page))[0]).toBe("XOne two");
    await page.keyboard.press(`${MOD}+z`);
    await page.keyboard.press(`${MOD}+z`);
    await expect.poll(wide).toBe(false);
  });

  test("goes over the ribbon, says what cannot be done now, and finds words", async ({ page }) => {
    await open(page);
    await page.keyboard.press("Alt+q");
    await page.keyboard.type("merge cells");
    const option = chosen(page);
    await expect(option).toContainText("Not available now");
    await expect(option).toHaveAttribute("aria-disabled", "true");
    await axe(page, ".foli-title-bar");
    // Nothing of the ribbon is over it.
    expect(
      await option.evaluate((element) => {
        const { left, top, width, height } = element.getBoundingClientRect();
        return element.contains(document.elementFromPoint(left + width / 2, top + height / 2));
      }),
    ).toBe(true);
    await page.keyboard.press("Enter");
    await expect(search(page)).toBeFocused();
    await page.keyboard.press("Escape");
    await expect(editor(page)).toBeFocused();
    await page.keyboard.press("Alt+q");
    await page.keyboard.type("Three");
    await page.keyboard.press("ArrowUp");
    await expect(chosen(page)).toHaveText("Find “Three” in the document");
    await page.keyboard.press("Enter");
    await expect(page.getByLabel("Find what")).toHaveValue("Three");
  });

  test("fits a phone's width", async ({ page }) => {
    await page.setViewportSize({ width: 360, height: 640 });
    await open(page);
    await page.keyboard.press("Alt+q");
    await page.keyboard.type("bold");
    const box = await page.locator(".foli-search-list").boundingBox();
    expect(box && box.x >= 0 && box.x + box.width <= 360).toBe(true);
  });
});

test("the list of undo steps goes back to one, F4 makes the last again", async ({ page }) => {
  await open(page);
  await page.keyboard.type("New ");
  await page.keyboard.press(`${MOD}+Shift+ArrowRight`);
  await page.keyboard.press(`${MOD}+b`);
  await page.keyboard.press("ArrowDown");
  await page.keyboard.press("End");
  await page.keyboard.press("Shift+Home");
  await page.keyboard.press("F4");
  expect((await saved(page)).split('"bold"').length - 1).toBe(2);
  const arrow = page
    .getByRole("toolbar", { name: "Formatting" })
    .getByRole("button", { name: "Undo back to" });
  await arrow.focus();
  await page.keyboard.press("Enter");
  await expect.poll(() => entries(page)).toEqual(["*Bold", "Bold", "Typing"]);
  await axe(page, ".foli-menu-of-undo-menu");
  await page.keyboard.press("ArrowDown");
  await page.keyboard.press("Enter");
  await expect.poll(() => saved(page)).not.toContain('"bold"');
  expect((await texts(page))[0]).toBe("New One two");
  // Redo gives them back one by one.
  await editor(page).focus();
  await page.keyboard.press(`${MOD}+y`);
  await expect.poll(async () => (await saved(page)).split('"bold"').length - 1).toBe(1);
});

test("a border found by its name, then Ctrl+Y on another paragraph; never off", async ({
  page,
}) => {
  await open(page);
  await page.keyboard.press("Alt+q");
  await page.keyboard.type("bottom border");
  await page.keyboard.press("Enter");
  const bordered = () =>
    page.evaluate(() =>
      (window.foliEdit.editor.getDocument().content.content ?? []).map((p) =>
        JSON.stringify(p.attrs ?? {}).includes('"bottom"'),
      ),
    );
  await expect.poll(bordered).toEqual([true, false]);
  await page.keyboard.press(`${MOD}+y`);
  await page.keyboard.press("ArrowDown");
  await page.keyboard.press(`${MOD}+y`);
  await expect.poll(bordered).toEqual([true, true]);
});

test("the steps an undo takes back show with forced colors too", async ({ page, browserName }) => {
  test.skip(browserName !== "chromium", "Playwright forces colors as Windows does only there");
  await page.emulateMedia({ forcedColors: "active" });
  await open(page);
  await page.keyboard.type("New ");
  await page.keyboard.press(`${MOD}+Shift+ArrowRight`);
  await page.keyboard.press(`${MOD}+b`);
  await page.keyboard.press(`${MOD}+i`);
  await page
    .getByRole("toolbar", { name: "Formatting" })
    .getByRole("button", { name: "Undo back to" })
    .press("Enter");
  await expect.poll(() => entries(page)).toEqual(["*Italic", "Bold", "Typing"]);
  await page.keyboard.press("ArrowDown");
  const marks = () =>
    menu(page)
      .locator(".foli-menu-item")
      .evaluateAll((all) => all.map((one) => getComputedStyle(one).borderInlineStartWidth));
  await expect.poll(marks).toEqual(["4px", "4px", "0px"]);
});

test("a paste is switched to text only without undoing it", async ({ page }) => {
  await open(page);
  await page.keyboard.press("End");
  await page.keyboard.type("!");
  await paste(page);
  expect(await saved(page)).toContain('"bold"');
  const button = page.locator(".foli-change-options").getByRole("button");
  await expect(button).toBeVisible();
  await page.keyboard.press("Alt+Shift+F10");
  await expect.poll(async () => (await entries(page))[0]).toBe("*Keep source formatting");
  await axe(page, ".foli-change-options");
  await page.keyboard.press("ArrowDown");
  await page.keyboard.press("ArrowDown");
  await page.keyboard.press("ArrowDown");
  await page.keyboard.press("Enter");
  await expect.poll(() => saved(page)).not.toContain('"bold"');
  expect(await texts(page)).toEqual(["One two!Red bold", "Three"]);
  await expect(editor(page)).toBeFocused();
  // One step, as the paste: undo takes it whole.
  await page.keyboard.press(`${MOD}+z`);
  await expect.poll(() => texts(page)).toEqual(["One two!", "Three"]);
  await expect(button).toHaveCount(0);
});

test("the button gone while its menu is open gives the document the focus", async ({ page }) => {
  await open(page);
  await paste(page);
  await expect(page.locator(".foli-change-options").getByRole("button")).toBeVisible();
  await page.keyboard.press("Alt+Shift+F10");
  await expect.poll(async () => (await entries(page))[0]).toBe("*Keep source formatting");
  // Someone else's, inside what was pasted.
  await page.evaluate(() => {
    const { editor } = window.foliEdit;
    editor.dispatch(editor.state.tr.insertText("X", 3).setMeta("addToHistory", false));
  });
  await expect(page.locator(".foli-change-options").getByRole("button")).toHaveCount(0);
  await expect(editor(page)).toBeFocused();
});

test("a paste in a header is switched there; typing puts the button away", async ({ page }) => {
  await open(page);
  await page.evaluate(() => window.foliEdit.editor.storyView?.edit("header"));
  const header = page.locator(".foli-header [contenteditable=true]").first();
  await expect(header).toBeFocused();
  await paste(page);
  await expect(header).toContainText("Red bold");
  const stories = () =>
    page.evaluate(() => JSON.stringify(window.foliEdit.editor.getDocument().stories));
  expect(await stories()).toContain('"bold"');
  await expect(page.locator(".foli-change-options").getByRole("button")).toBeVisible();
  await page.keyboard.press("Alt+Shift+F10");
  await menu(page).getByRole("menuitemcheckbox", { name: "Keep text only" }).press("Enter");
  await expect.poll(stories).not.toContain('"bold"');
  await expect(header).toContainText("Red bold");
  await expect(page.locator(".foli-change-options").getByRole("button")).toBeVisible();
  await page.keyboard.type(" on");
  await expect(header).toContainText("Red bold on");
  await expect(page.locator(".foli-change-options").getByRole("button")).toHaveCount(0);
});

test("Paste Special asks how, from its key", async ({ page }) => {
  await open(page);
  await page.evaluate(() => {
    const types: Record<string, string> = { "text/html": "<b>Bold</b>", "text/plain": "Bold" };
    Object.defineProperty(navigator, "clipboard", {
      configurable: true,
      value: {
        read: async () => [
          {
            types: Object.keys(types),
            getType: async (type: string) => new Blob([types[type] ?? ""], { type }),
          },
        ],
      },
    });
  });
  await page.keyboard.press(`${MOD}+Alt+v`);
  const dialog = page.getByRole("dialog", { name: "Paste Special" });
  await expect(dialog.getByRole("radio", { name: "Use destination styles" })).toBeFocused();
  await axe(page, ".foli-paste-dialog");
  await page.keyboard.press("ArrowDown");
  await page.keyboard.press("ArrowDown");
  await expect(dialog.getByRole("radio", { name: "Keep text only" })).toBeChecked();
  await page.keyboard.press("Enter");
  await expect(dialog).toHaveCount(0);
  await expect.poll(async () => (await texts(page))[0]).toBe("BoldOne two");
  expect(await saved(page)).not.toContain('"bold"');
  await expect(editor(page)).toBeFocused();
});

test("AutoFormat's button takes it back, or stops doing it", async ({ page }) => {
  await open(page, "title&autoformat");
  await page.keyboard.press("End");
  await page.keyboard.press("Enter");
  await page.keyboard.type("* one");
  await expect(editor(page).locator("[data-foli-marker]")).toHaveCount(1);
  await expect(page.locator(".foli-change-options").getByRole("button")).toBeVisible();
  await page.keyboard.press("Alt+Shift+F10");
  await expect
    .poll(() => entries(page))
    .toEqual(["*Undo automatic formatting", "Stop making lists automatically"]);
  await axe(page, ".foli-change-options");
  await page.keyboard.press("Enter");
  await expect.poll(async () => (await texts(page))[1]).toBe("* one");
  await expect(editor(page).locator("[data-foli-marker]")).toHaveCount(0);
  await page.keyboard.press("End");
  await page.keyboard.press("Enter");
  await page.keyboard.type("- two");
  await expect(page.locator(".foli-change-options").getByRole("button")).toBeVisible();
  await page.keyboard.press("Alt+Shift+F10");
  await page.keyboard.press("End");
  await page.keyboard.press("Enter");
  await page.keyboard.press("End");
  await page.keyboard.press("Enter");
  await page.keyboard.press("Enter");
  await page.keyboard.type("* three");
  await expect.poll(async () => (await texts(page)).at(-2)).toBe("* three");
});
