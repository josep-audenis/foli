/**
 * Word's Alignment Guides (44.3): a dragged or resized floating picture snaps to the page's
 * margins (and center, paragraphs, other floats) within a few pixels, a green line showing while
 * it does; Alt drags without snapping; Align ▸ Use Alignment Guides turns them off; Ctrl with an
 * arrow key moves a selected float by one pixel. The corpus's picture report (07).
 */
import { readFileSync } from "node:fs";
import { expect, type Page, test } from "@playwright/test";

const CORPUS = new URL("../../../corpus/word/", import.meta.url);
const LOGO = 'img[alt="Northwind logo"]';

async function open(page: Page): Promise<void> {
  await page.goto("/edit.html");
  await page.waitForFunction(() => "foliEdit" in window);
  const base64 = readFileSync(new URL("07-picture-report.docx", CORPUS)).toString("base64");
  await page.evaluate((data) => window.foliEdit.loadDocx(data), base64);
  await page.waitForFunction(() => document.querySelectorAll("section.foli-page").length >= 1);
  await page.evaluate(() => document.fonts.ready);
  await page.waitForTimeout(300);
  await page.locator(LOGO).click();
}

/** The logo's left and right on the screen, and its page's left margin there. */
const geometry = (page: Page) =>
  page.evaluate((selector) => {
    const img = document.querySelector(selector) as HTMLElement;
    const sheet = img.closest(".foli-page") as HTMLElement;
    const box = sheet.getBoundingClientRect();
    const scale = box.width / sheet.offsetWidth;
    const r = img.getBoundingClientRect();
    return {
      left: r.left,
      right: r.right,
      top: r.top,
      margin: box.left + Number.parseFloat(getComputedStyle(sheet).paddingLeft) * scale,
      marginRight: box.right - Number.parseFloat(getComputedStyle(sheet).paddingRight) * scale,
    };
  }, LOGO);

/** Drags the logo so that its left edge would land at `x`; `during` runs before the release. */
async function dragLeftTo(page: Page, x: number, during?: () => Promise<void>, alt = false) {
  const box = await page.locator(LOGO).boundingBox();
  if (!box) throw new Error("not drawn");
  const cx = box.x + box.width / 2;
  const cy = box.y + box.height / 2;
  await page.mouse.move(cx, cy);
  await page.mouse.down();
  // Alt pressed once the drag has started, as Word allows.
  if (alt) await page.keyboard.down("Alt");
  await page.mouse.move(cx + (x - box.x), cy + 15, { steps: 8 });
  await during?.();
  await page.mouse.up();
  if (alt) await page.keyboard.up("Alt");
}

const near = (a: number, b: number, within = 1) => expect(Math.abs(a - b)).toBeLessThan(within);

test("a dragged picture snaps to the margin, a guide showing while it does", async ({ page }) => {
  await open(page);
  const { margin } = await geometry(page);
  let guides = 0;
  await dragLeftTo(page, margin + 3, async () => {
    guides = await page.locator('[data-foli-guide="x"]').count();
  });
  expect(guides).toBe(1);
  await expect(page.locator("[data-foli-guide]")).toHaveCount(0);
  await expect.poll(async () => (await geometry(page)).left).toBeLessThan(margin + 2);
  near((await geometry(page)).left, margin);
});

test("Alt drags without snapping; Use Alignment Guides off, no guides", async ({ page }) => {
  await open(page);
  const { margin } = await geometry(page);
  await dragLeftTo(page, margin + 3, undefined, true);
  await expect.poll(async () => (await geometry(page)).left).toBeGreaterThan(margin + 2);
  near((await geometry(page)).left, margin + 3);
  // Alt held through a drag shows no KeyTips: the next key is not the ribbon's.
  await expect(page.locator(".foli-keytip")).toHaveCount(0);
  await page.getByRole("tab", { name: "Picture Format" }).click();
  await page.getByRole("button", { name: "Align" }).click();
  const item = page.getByRole("menuitemcheckbox", { name: "Use Alignment Guides" });
  await expect(item).toHaveAttribute("aria-checked", "true");
  await item.click();
  await page.locator(LOGO).click();
  const before = (await geometry(page)).left;
  let guides = -1;
  await dragLeftTo(page, margin - 2, async () => {
    guides = await page.locator("[data-foli-guide]").count();
  });
  expect(guides).toBe(0);
  await expect.poll(async () => (await geometry(page)).left).not.toBe(before);
  near((await geometry(page)).left, margin - 2);
});

test("a side handle snaps to the right margin", async ({ page }) => {
  await open(page);
  const { right, marginRight } = await geometry(page);
  const handle = await page.locator("[data-foli-resize=e]").boundingBox();
  if (!handle) throw new Error("no handle");
  const x = handle.x + handle.width / 2;
  const y = handle.y + handle.height / 2;
  await page.mouse.move(x, y);
  await page.mouse.down();
  await page.mouse.move(x + (marginRight - right) - 4, y, { steps: 6 });
  await page.mouse.up();
  await expect.poll(async () => (await geometry(page)).right).toBeGreaterThan(marginRight - 2);
  near((await geometry(page)).right, marginRight);
});

test("Ctrl with an arrow key moves a selected float by a pixel", async ({ page }) => {
  await open(page);
  const before = await geometry(page);
  await page.keyboard.press("Control+ArrowRight");
  await expect.poll(async () => (await geometry(page)).left).toBeGreaterThan(before.left);
  near((await geometry(page)).left, before.left + 1, 0.5);
});
