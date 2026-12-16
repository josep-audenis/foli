/**
 * A selected object's eight handles (44.1, as Word's): the handle dragged moves, the opposite
 * side stays; a corner keeps a picture's ratio, a side stretches one dimension, Ctrl resizes about
 * the center; a picture grows past the text's width; a turned object resizes along its own axes.
 * The corpus's picture report (07, its floating "Northwind logo") and its charts (14).
 */
import { readFileSync } from "node:fs";
import AxeBuilder from "@axe-core/playwright";
import { expect, type Page, test } from "@playwright/test";

const CORPUS = new URL("../../../corpus/word/", import.meta.url);
const EMU = 9525;

async function open(page: Page, name: string): Promise<void> {
  await page.goto("/edit.html?toolbar");
  await page.waitForFunction(() => "foliEdit" in window);
  const base64 = readFileSync(new URL(name, CORPUS)).toString("base64");
  await page.evaluate((data) => window.foliEdit.loadDocx(data), base64);
  await page.waitForFunction(() => document.querySelectorAll("section.foli-page").length >= 1);
  await page.evaluate(() => document.fonts.ready);
  await page.waitForTimeout(300);
}

/** The selected object's size (EMU) and its box on the screen (unturned). */
const selected = (page: Page) =>
  page.evaluate(() => {
    const { selection, doc } = window.foliEdit.editor.state;
    const node = doc.nodeAt(selection.from);
    const img = document.querySelector(
      "[data-foli-picture-selected] > [data-foli-picture], [data-foli-picture-selected] > [data-foli-graphic]",
    ) as HTMLElement;
    const turned = img.style.transform;
    img.style.transform = "";
    const r = img.getBoundingClientRect();
    img.style.transform = turned;
    return {
      width: node?.attrs.width as number,
      height: node?.attrs.height as number,
      left: r.left,
      right: r.right,
      top: r.top,
      bottom: r.bottom,
    };
  });

/** Drags the selected object's handle at `point` by `dx`, `dy` (Escape before the release). */
async function drag(
  page: Page,
  point: string,
  dx: number,
  dy: number,
  options: { escape?: boolean } = {},
): Promise<void> {
  const box = await page.locator(`[data-foli-resize=${point}]`).boundingBox();
  if (!box) throw new Error(`no ${point} handle`);
  const x = box.x + box.width / 2;
  const y = box.y + box.height / 2;
  await page.mouse.move(x, y);
  await page.mouse.down();
  await page.mouse.move(x + dx, y + dy, { steps: 5 });
  if (options.escape) await page.keyboard.press("Escape");
  await page.mouse.up();
}

/** A finger pressing at (`x`, `y`) on `target` and moving to (`toX`, `toY`) (pointer events). */
const finger = (page: Page, target: string, x: number, y: number, toX: number, toY: number) =>
  page.evaluate(
    ({ target, x, y, toX, toY }) => {
      const at = (cx: number, cy: number, buttons = 1) => ({
        bubbles: true,
        cancelable: true,
        pointerType: "touch",
        isPrimary: true,
        pointerId: 7,
        clientX: cx,
        clientY: cy,
        button: 0,
        buttons,
      });
      const element = document.querySelector(target) as Element;
      element.dispatchEvent(new PointerEvent("pointerdown", at(x, y)));
      for (let i = 1; i <= 8; i++)
        document.dispatchEvent(
          new PointerEvent("pointermove", at(x + ((toX - x) * i) / 8, y + ((toY - y) * i) / 8)),
        );
      document.dispatchEvent(new PointerEvent("pointerup", at(toX, toY, 0)));
    },
    { target, x, y, toX, toY },
  );

const near = (a: number, b: number, within = 2) => expect(Math.abs(a - b)).toBeLessThan(within);

async function selectLogo(page: Page): Promise<void> {
  await open(page, "07-picture-report.docx");
  await page.locator('img[alt="Northwind logo"]').click();
  await expect(page.locator("[data-foli-resize]")).toHaveCount(8);
}

test("a floating picture's left handle widens it leftward, its right side staying; one undo step", async ({
  page,
}) => {
  await selectLogo(page);
  const before = await selected(page);
  await drag(page, "w", -40, 0);
  await expect.poll(async () => (await selected(page)).width).toBeGreaterThan(before.width);
  const after = await selected(page);
  near(after.width, before.width + 40 * EMU, 3 * EMU);
  expect(after.height).toBe(before.height);
  near(after.right, before.right);
  near(after.left, before.left - 40);
  expect(await page.evaluate(() => window.foliEdit.validate())).toBe(true);
  await page.keyboard.press("Control+z");
  await expect.poll(async () => (await selected(page)).width).toBe(before.width);
  near((await selected(page)).left, before.left);
});

test("a picture's top right corner keeps its ratio, its bottom left corner staying", async ({
  page,
}) => {
  await selectLogo(page);
  const before = await selected(page);
  await drag(page, "ne", 30, -10);
  await expect.poll(async () => (await selected(page)).width).toBeGreaterThan(before.width);
  const after = await selected(page);
  near(after.height / after.width, before.height / before.width, 0.01);
  near(after.left, before.left);
  near(after.bottom, before.bottom);
});

test("a side stretches one dimension; Ctrl about the center; Escape cancels", async ({ page }) => {
  await selectLogo(page);
  const before = await selected(page);
  await drag(page, "s", 0, 30);
  await expect.poll(async () => (await selected(page)).height).toBeGreaterThan(before.height);
  const tall = await selected(page);
  expect(tall.width).toBe(before.width);
  near(tall.height, before.height + 30 * EMU, 3 * EMU);
  near(tall.top, before.top);
  await page.keyboard.down("Control");
  await drag(page, "e", 20, 0);
  await page.keyboard.up("Control");
  await expect.poll(async () => (await selected(page)).width).toBeGreaterThan(before.width);
  const wide = await selected(page);
  near(wide.width, before.width + 40 * EMU, 3 * EMU);
  near((wide.left + wide.right) / 2, (tall.left + tall.right) / 2);
  await drag(page, "w", -50, 0, { escape: true });
  expect((await selected(page)).width).toBe(wide.width);
  near((await selected(page)).left, wide.left);
});

test("a picture grows past the text's width", async ({ page }) => {
  await selectLogo(page);
  const text = await page.evaluate(() => {
    const p = document.querySelector("section.foli-page > p") as HTMLElement;
    return p.getBoundingClientRect().width;
  });
  // Its sides to the window's edges (a pointer outside it is not followed everywhere).
  const edge = (page.viewportSize()?.width ?? 1280) - 5;
  const right = await page.locator("[data-foli-resize=e]").boundingBox();
  if (!right) throw new Error("no handle");
  await drag(page, "e", edge - right.x - right.width / 2, 0);
  await expect.poll(async () => (await selected(page)).right).toBeGreaterThan(edge - 10);
  const left = await page.locator("[data-foli-resize=w]").boundingBox();
  if (!left) throw new Error("no handle");
  await drag(page, "w", 5 - left.x - left.width / 2, 0);
  await expect.poll(async () => (await selected(page)).width).toBeGreaterThan(text * EMU);
});

test("a turned picture resizes along its own axes", async ({ page }) => {
  await selectLogo(page);
  // Turned a quarter: its right side is at the bottom.
  await page.evaluate(() => {
    const { state } = window.foliEdit.editor;
    const pos = state.selection.from;
    const node = state.doc.nodeAt(pos);
    window.foliEdit.editor.dispatch(
      state.tr.setNodeMarkup(pos, node?.type, { ...node?.attrs, rotation: 5_400_000 }),
    );
  });
  await page.locator('img[alt="Northwind logo"]').click();
  const before = await selected(page);
  await drag(page, "e", 0, 30);
  await expect.poll(async () => (await selected(page)).width).toBeGreaterThan(before.width);
  const after = await selected(page);
  near(after.width, before.width + 30 * EMU, 3 * EMU);
  expect(after.height).toBe(before.height);
});

test("a chart's bottom handle makes it taller, its width kept", async ({ page }) => {
  await open(page, "14-charts-smartart.docx");
  await page.locator("section.foli-page [data-foli-graphic]").first().click();
  await expect(page.locator("[data-foli-resize]")).toHaveCount(8);
  const before = await selected(page);
  await drag(page, "s", 0, 25);
  await expect.poll(async () => (await selected(page)).height).toBeGreaterThan(before.height);
  const after = await selected(page);
  expect(after.width).toBe(before.width);
  near(after.height, before.height + 25 * EMU, 3 * EMU);
});

test("a finger on a side handle stretches the picture, which takes the touch", async ({ page }) => {
  await selectLogo(page);
  const before = await selected(page);
  const box = await page.locator("[data-foli-resize=e]").boundingBox();
  if (!box) throw new Error("no e handle");
  const x = box.x + box.width / 2;
  const y = box.y + box.height / 2;
  await finger(page, "[data-foli-resize=e]", x, y, x + 30, y);
  await expect.poll(async () => (await selected(page)).width).toBeGreaterThan(before.width);
  const after = await selected(page);
  near(after.width, before.width + 30 * EMU, 3 * EMU);
  expect(after.height).toBe(before.height);
  near(after.left, before.left);
  expect(
    await page.locator("[data-foli-resize=e]").evaluate((e) => getComputedStyle(e).touchAction),
  ).toBe("none");
});

const HANDLES = {
  nw: [-1, -1],
  n: [0, -1],
  ne: [1, -1],
  e: [1, 0],
  se: [1, 1],
  s: [0, 1],
  sw: [-1, 1],
  w: [-1, 0],
} as const;

for (const [file, name] of [
  ["07-picture-report.docx", "Northwind logo"],
  ["14-charts-smartart.docx", "Stacked column chart, floating"],
  ["14-charts-smartart.docx", "Basic process: plan, build, ship"],
] as const)
  test(`each of the eight handles resizes "${name}" in one undo step`, async ({ page }) => {
    await open(page, file);
    const object = page.locator(`[alt="${name}"], [aria-label="${name}"]`).first();
    await object.scrollIntoViewIfNeeded();
    await object.click();
    await expect(page.locator("[data-foli-resize]")).toHaveCount(8);
    // The handles add no axe violation.
    const axe = await new AxeBuilder({ page }).include("section.foli-page").analyze();
    expect(axe.violations.map((v) => v.id)).toEqual([]);
    const before = await selected(page);
    for (const [point, [x, y]] of Object.entries(HANDLES)) {
      await drag(page, point, x * 12, y * 12);
      await expect
        .poll(async () => {
          const now = await selected(page);
          return [now.width > before.width || !x, now.height > before.height || !y];
        })
        .toEqual([true, true]);
      await page.keyboard.press("Control+z");
      await expect.poll(async () => (await selected(page)).width).toBe(before.width);
      const undone = await selected(page);
      expect(undone.height).toBe(before.height);
      // One step: its place back too (a left or top handle moves the box).
      near(undone.left, before.left);
      near(undone.top, before.top);
    }
  });
