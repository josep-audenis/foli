/**
 * A floating picture or graphic dragged to move it (44.2, as a shape moves, 34.4): it follows the
 * pointer, the release writes its place and anchors it to the paragraph at its new top; Escape
 * cancels; a press without a move only selects; one undo step. The corpus's picture report (07,
 * its floating "Northwind logo") and its charts (14).
 */
import { readFileSync } from "node:fs";
import { expect, type Page, test } from "@playwright/test";

const CORPUS = new URL("../../../corpus/word/", import.meta.url);

async function open(page: Page, name: string): Promise<void> {
  await page.goto("/edit.html?toolbar");
  await page.waitForFunction(() => "foliEdit" in window);
  const base64 = readFileSync(new URL(name, CORPUS)).toString("base64");
  await page.evaluate((data) => window.foliEdit.loadDocx(data), base64);
  await page.waitForFunction(() => document.querySelectorAll("section.foli-page").length >= 1);
  await page.evaluate(() => document.fonts.ready);
  await page.waitForTimeout(300);
}

const LOGO = 'img[alt="Northwind logo"]';

/** The object's box on the screen, its model position and the text of its paragraph. */
const where = (page: Page, selector: string) =>
  page.evaluate((s) => {
    const el = document.querySelector(s) as HTMLElement;
    const r = el.getBoundingClientRect();
    const { selection, doc } = window.foliEdit.editor.state;
    const $pos = doc.resolve(selection.from);
    return {
      left: r.left,
      top: r.top,
      pos: selection.from,
      paragraph: $pos.parent.textContent.slice(0, 30),
      float: JSON.stringify(doc.nodeAt(selection.from)?.attrs.float),
    };
  }, selector);

async function drag(page: Page, selector: string, dx: number, dy: number, cancel = false) {
  const box = await page.locator(selector).first().boundingBox();
  if (!box) throw new Error("not drawn");
  const x = box.x + box.width / 2;
  const y = box.y + box.height / 2;
  await page.mouse.move(x, y);
  await page.mouse.down();
  await page.mouse.move(x + dx, y + dy, { steps: 8 });
  if (cancel) await page.keyboard.press("Escape");
  await page.mouse.up();
}

const near = (a: number, b: number) => expect(Math.abs(a - b)).toBeLessThan(2);

test("a floating picture follows the pointer and stays where it is let go; one undo step", async ({
  page,
}) => {
  await open(page, "07-picture-report.docx");
  await page.locator(LOGO).click();
  const before = await where(page, LOGO);
  await drag(page, LOGO, 60, 10);
  await expect.poll(async () => (await where(page, LOGO)).float).not.toBe(before.float);
  const after = await where(page, LOGO);
  near(after.left, before.left + 60);
  near(after.top, before.top + 10);
  expect(after.paragraph).toBe(before.paragraph);
  expect(await page.evaluate(() => window.foliEdit.validate())).toBe(true);
  await page.keyboard.press("Control+z");
  await expect.poll(async () => (await where(page, LOGO)).float).toBe(before.float);
  near((await where(page, LOGO)).left, before.left);
});

test("dragged up, its anchor goes to the paragraph at its new top", async ({ page }) => {
  await open(page, "07-picture-report.docx");
  await page.locator(LOGO).click();
  const before = await where(page, LOGO);
  await drag(page, LOGO, 0, -100);
  await expect.poll(async () => (await where(page, LOGO)).pos).not.toBe(before.pos);
  const after = await where(page, LOGO);
  expect(after.paragraph).not.toBe(before.paragraph);
  near(after.left, before.left);
  near(after.top, before.top - 100);
  // The paragraph's start, selected.
  expect(
    await page.evaluate(() => {
      const { selection, doc } = window.foliEdit.editor.state;
      return selection.from === doc.resolve(selection.from).start();
    }),
  ).toBe(true);
  expect(await page.evaluate(() => window.foliEdit.validate())).toBe(true);
  await page.keyboard.press("Control+z");
  await expect.poll(async () => (await where(page, LOGO)).pos).toBe(before.pos);
});

test("Escape cancels a drag; a press without a move only selects", async ({ page }) => {
  await open(page, "07-picture-report.docx");
  await page.locator(LOGO).click();
  const before = await where(page, LOGO);
  await drag(page, LOGO, 80, 40, true);
  const after = await where(page, LOGO);
  expect(after.float).toBe(before.float);
  near(after.left, before.left);
  await drag(page, LOGO, 1, 1);
  expect((await where(page, LOGO)).float).toBe(before.float);
});

test("a finger drags a selected floating picture", async ({ page }) => {
  await open(page, "07-picture-report.docx");
  await page.locator(LOGO).click();
  const before = await where(page, LOGO);
  const box = await page.locator(LOGO).boundingBox();
  if (!box) throw new Error("not drawn");
  await page.evaluate(
    ({ x, y, alt }) => {
      const at = (dx: number) => ({
        bubbles: true,
        cancelable: true,
        pointerType: "touch",
        isPrimary: true,
        pointerId: 3,
        clientX: x + dx,
        clientY: y,
        button: 0,
        buttons: 1,
      });
      const img = document.querySelector(`img[alt="${alt}"]`) as Element;
      img.dispatchEvent(new PointerEvent("pointerdown", at(0)));
      for (let i = 1; i <= 5; i++)
        document.dispatchEvent(new PointerEvent("pointermove", at(i * 10)));
      document.dispatchEvent(new PointerEvent("pointerup", { ...at(50), buttons: 0 }));
    },
    { x: box.x + box.width / 2, y: box.y + box.height / 2, alt: "Northwind logo" },
  );
  await expect.poll(async () => (await where(page, LOGO)).left).toBeGreaterThan(before.left + 45);
  expect(
    await page
      .locator("[data-foli-picture-selected]")
      .evaluate((e) => getComputedStyle(e).touchAction),
  ).toBe("none");
});

test("a tap selects an unselected float; a mouse moved afterwards does not move it", async ({
  page,
}) => {
  await open(page, "07-picture-report.docx");
  await page.locator(LOGO).scrollIntoViewIfNeeded();
  const box = await page.locator(LOGO).boundingBox();
  if (!box) throw new Error("not drawn");
  const x = box.x + box.width / 2;
  const y = box.y + box.height / 2;
  // A tap: its pointer events, then the mouse events the browser emulates after the finger lifts.
  await page.evaluate(
    ({ x, y, alt }) => {
      const img = document.querySelector(`img[alt="${alt}"]`) as Element;
      const touch = { bubbles: true, cancelable: true, pointerType: "touch", isPrimary: true };
      const at = { clientX: x, clientY: y, button: 0 };
      img.dispatchEvent(new PointerEvent("pointerdown", { ...touch, ...at, buttons: 1 }));
      img.dispatchEvent(new PointerEvent("pointerup", { ...touch, ...at, buttons: 0 }));
      img.dispatchEvent(new MouseEvent("mousedown", { bubbles: true, cancelable: true, ...at }));
      img.dispatchEvent(new MouseEvent("mouseup", { bubbles: true, cancelable: true, ...at }));
    },
    { x, y, alt: "Northwind logo" },
  );
  await expect(page.locator("[data-foli-picture-selected]")).toHaveCount(1);
  const before = await where(page, LOGO);
  await page.mouse.move(x + 5, y + 5);
  await page.mouse.move(x + 60, y + 40, { steps: 5 });
  // No move armed by the tap: the logo does not follow the hovering mouse.
  expect(await page.locator(LOGO).evaluate((e) => (e as HTMLElement).style.translate)).toBe("");
  await page.mouse.down();
  await page.mouse.up();
  // Selected again where it is (the release put no move through).
  await page.locator(LOGO).click();
  const after = await where(page, LOGO);
  expect(after.float).toBe(before.float);
  expect(after.paragraph).toBe(before.paragraph);
});

test("a floating chart moves by dragging", async ({ page }) => {
  await open(page, "14-charts-smartart.docx");
  const chart = "section.foli-page [data-foli-graphic]";
  await page.locator(chart).first().click();
  // Floated where it is (the Format tab's Wrap Text does the same).
  await page.evaluate(() => {
    const { state } = window.foliEdit.editor;
    const pos = state.selection.from;
    const node = state.doc.nodeAt(pos);
    window.foliEdit.editor.dispatch(
      state.tr.setNodeMarkup(pos, node?.type, {
        ...node?.attrs,
        float: {
          horizontal: { relativeTo: "column", offset: 0 },
          vertical: { relativeTo: "paragraph", offset: 0 },
          wrap: "square",
        },
      }),
    );
  });
  await page.waitForTimeout(200);
  const selector = "[data-foli-float] > [data-foli-graphic]";
  await page.locator(selector).first().click();
  const before = await where(page, selector);
  await drag(page, selector, 50, 0);
  await expect
    .poll(async () => (await where(page, selector)).left)
    .toBeGreaterThan(before.left + 45);
  near((await where(page, selector)).top, before.top);
});
