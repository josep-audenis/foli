/**
 * An in-line picture or graphic dragged into the text (44.4, as Word's): a caret shows where it
 * will go, the release moves it there (one undo step; a tracked move while tracking changes),
 * Ctrl copies it, Escape cancels. The corpus's picture report (07, its in-line chart picture)
 * and its charts (14).
 */
import { readFileSync } from "node:fs";
import { expect, type Page, test } from "@playwright/test";

const CORPUS = new URL("../../../corpus/word/", import.meta.url);
const PICTURE = 'img[alt="Bar chart of monthly readings rising from 120 to 240"]';
const COPY = process.platform === "darwin" ? "Alt" : "Control";

async function open(page: Page, name: string): Promise<void> {
  await page.goto("/edit.html");
  await page.waitForFunction(() => "foliEdit" in window);
  const base64 = readFileSync(new URL(name, CORPUS)).toString("base64");
  await page.evaluate((data) => window.foliEdit.loadDocx(data), base64);
  await page.waitForFunction(() => document.querySelectorAll("section.foli-page").length >= 1);
  await page.evaluate(() => document.fonts.ready);
  await page.waitForTimeout(300);
}

/** Each picture or graphic with `alt`: the start of its paragraph's text and its marks. */
const placesOf = (page: Page, alt: string) =>
  page.evaluate((name) => {
    const out: { text: string; marks: string[] }[] = [];
    window.foliEdit.editor.state.doc.descendants((node, _pos, parent) => {
      if (node.attrs.alt === name)
        out.push({
          text: parent?.textContent.slice(0, 20) ?? "",
          marks: node.marks.map((m) => m.type.name),
        });
    });
    return out;
  }, alt);

/** Drags `selector` to the start of the page's first paragraph (`hold`: a key held throughout). */
async function dragToTitle(
  page: Page,
  selector: string,
  options: { hold?: string; cancel?: boolean } = {},
) {
  const box = await page.locator(selector).first().boundingBox();
  const title = await page.locator("section.foli-page > p").first().boundingBox();
  if (!box || !title) throw new Error("not drawn");
  await page.mouse.move(box.x + box.width / 2, box.y + box.height / 2);
  await page.mouse.down();
  if (options.hold) await page.keyboard.down(options.hold);
  await page.mouse.move(title.x + 2, title.y + title.height / 2, { steps: 8 });
  await expect(page.locator("[data-foli-drop-caret]")).toBeVisible();
  if (options.cancel) await page.keyboard.press("Escape");
  await expect(page.locator("[data-foli-drop-caret]")).toHaveCount(options.cancel ? 0 : 1);
  await page.mouse.up();
  if (options.hold) await page.keyboard.up(options.hold);
  await expect(page.locator("[data-foli-drop-caret]")).toHaveCount(0);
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

const ALT = "Bar chart of monthly readings rising from 120 to 240";

test("an in-line picture dragged into the text moves there, selected; one undo step", async ({
  page,
}) => {
  await open(page, "07-picture-report.docx");
  const [before] = await placesOf(page, ALT);
  await page.locator(PICTURE).click();
  await dragToTitle(page, PICTURE);
  await expect.poll(async () => (await placesOf(page, ALT))[0]?.text).not.toBe(before?.text);
  expect((await placesOf(page, ALT)).map((p) => p.text)).toEqual(["Site inspection repo"]);
  expect(
    await page.evaluate(() => {
      const { selection, doc } = window.foliEdit.editor.state;
      return doc.nodeAt(selection.from)?.attrs.alt;
    }),
  ).toBe(ALT);
  expect(await page.evaluate(() => window.foliEdit.validate())).toBe(true);
  await page.keyboard.press("Control+z");
  await expect.poll(async () => (await placesOf(page, ALT))[0]?.text).toBe(before?.text);
});

test("Ctrl copies it; Escape cancels", async ({ page }) => {
  await open(page, "07-picture-report.docx");
  await page.locator(PICTURE).click();
  await dragToTitle(page, PICTURE, { cancel: true });
  expect(await placesOf(page, ALT)).toHaveLength(1);
  await dragToTitle(page, PICTURE, { hold: COPY });
  await expect.poll(async () => (await placesOf(page, ALT)).length).toBe(2);
});

test("while tracking changes, a move as Word records it", async ({ page }) => {
  await open(page, "07-picture-report.docx");
  await page.getByRole("button", { name: "Track changes: off" }).click();
  await expect(page.getByRole("button", { name: "Track changes: on" })).toBeVisible();
  await page.locator(PICTURE).click();
  await dragToTitle(page, PICTURE);
  await expect.poll(async () => (await placesOf(page, ALT)).length).toBe(2);
  const places = await placesOf(page, ALT);
  // Each end its change, the run's own formatting (Word's proofing, its `w:rPr`) with both.
  expect(places.map((p) => p.marks.filter((m) => m.endsWith("tion")).join()).sort()).toEqual([
    "deletion",
    "insertion",
  ]);
  expect(places.every((p) => p.marks.includes("runExt"))).toBe(true);
  const moves = await page.evaluate((name) => {
    const out: unknown[] = [];
    window.foliEdit.editor.state.doc.descendants((node) => {
      if (node.attrs.alt === name)
        for (const m of node.marks) if (m.attrs.move !== undefined) out.push(m.attrs.move);
    });
    return out;
  }, ALT);
  expect(moves).toHaveLength(2);
  expect(moves.every((m) => typeof m === "string" && m.startsWith("move"))).toBe(true);
});

test("an in-line chart drags into the text", async ({ page }) => {
  await open(page, "14-charts-smartart.docx");
  const chart = "section.foli-page [data-foli-graphic]";
  const alt = "Column chart of three series over four categories";
  const before = await placesOf(page, alt);
  await page.locator(chart).first().click();
  await dragToTitle(page, chart);
  await expect.poll(async () => (await placesOf(page, alt))[0]?.text).not.toBe(before[0]?.text);
  expect(await page.evaluate(() => window.foliEdit.validate())).toBe(true);
});

test("a finger drags a selected in-line picture into the text", async ({ page }) => {
  await open(page, "07-picture-report.docx");
  await page.locator(PICTURE).click();
  await expect(page.locator("[data-foli-picture-selected]")).toHaveCount(1);
  const box = await page.locator(PICTURE).boundingBox();
  const title = await page.locator("section.foli-page > p").first().boundingBox();
  if (!box || !title) throw new Error("not drawn");
  await finger(
    page,
    PICTURE,
    box.x + box.width / 2,
    box.y + box.height / 2,
    title.x + 2,
    title.y + title.height / 2,
  );
  await expect
    .poll(async () => (await placesOf(page, ALT)).map((p) => p.text))
    .toEqual(["Site inspection repo"]);
  await expect(page.locator("[data-foli-drop-caret]")).toHaveCount(0);
});
