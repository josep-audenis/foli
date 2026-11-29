/**
 * Word's AutoFormat As You Type (38.5): `autoFormat()` on the editing page (`?autoformat`).
 * Each rule fires as Word's and one Ctrl+Z puts the typed text back.
 */
import { expect, type Page, test } from "@playwright/test";

const MOD = "ControlOrMeta";
const editor = (page: Page) => page.getByRole("textbox", { name: "Document" });
const texts = (page: Page) =>
  page.evaluate(() =>
    (window.foliEdit.editor.getDocument().content.content ?? []).map((p) =>
      (p.content ?? []).map((n) => n.text ?? "").join(""),
    ),
  );

async function open(page: Page): Promise<void> {
  await page.goto("/edit.html?toolbar&autoformat");
  await page.waitForFunction(() => "foliEdit" in window);
  await page.evaluate(() =>
    window.foliEdit.load({
      ...window.foliEdit.sample,
      content: { type: "doc", content: [{ type: "paragraph" }] },
    } as never),
  );
  await editor(page).focus();
}

test('"1. " starts a numbered list; Ctrl+Z puts "1. " back', async ({ page }) => {
  await open(page);
  await page.keyboard.type("1. First");
  await expect(editor(page).locator("[data-foli-marker]").first()).toHaveText(/1\./);
  expect(await texts(page)).toEqual(["First"]);
  // Undo the typing after it, then the list: the typed "1. " comes back.
  await page.keyboard.press(`${MOD}+z`);
  await page.keyboard.press(`${MOD}+z`);
  await expect.poll(() => texts(page)).toEqual(["1. "]);
  await expect(editor(page).locator("[data-foli-marker]")).toHaveCount(0);
});

test("curls quotes, writes ©, makes dashes; Ctrl+Z takes the last back", async ({ page }) => {
  await open(page);
  await page.keyboard.type(`"Foli's" (c) 2026 -- ok `);
  await expect.poll(() => texts(page)).toEqual(["“Foli’s” © 2026 – ok "]);
  await page.keyboard.type("(r)");
  await expect.poll(() => texts(page)).toEqual(["“Foli’s” © 2026 – ok ®"]);
  await page.keyboard.press(`${MOD}+z`);
  await expect.poll(() => texts(page)).toEqual(["“Foli’s” © 2026 – ok (r)"]);
});

test('"---" then Enter draws a border under the paragraph', async ({ page }) => {
  await open(page);
  await page.keyboard.type("---");
  await page.keyboard.press("Enter");
  await page.keyboard.type("Below");
  expect(await texts(page)).toEqual(["", "Below"]);
  const first = editor(page).locator(".foli-page > p").first();
  await expect
    .poll(() => first.evaluate((p) => getComputedStyle(p).borderBottomStyle))
    .toBe("solid");
});
