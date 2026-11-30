/**
 * Tab stops on the pages (42.4): a tab reaches its paragraph's left, centre, right or decimal
 * stop (a leader drawn in its gap), the hanging indent, or the default stops, which the Tabs
 * dialog's Default tab stops changes in one undo step; the caret moves over a tab and typing
 * before or after it keeps the text at its stop; axe.
 */
import AxeBuilder from "@axe-core/playwright";
import { expect, type Page, test } from "@playwright/test";

type Json = Record<string, unknown>;
const text = (value: string): Json => ({ type: "text", text: value });
const TAB: Json = { type: "tab" };
const paragraph = (attrs: Json, ...content: Json[]): Json => ({
  type: "paragraph",
  attrs,
  content,
});
const stop = (position: number, kind: string, leader = "none") => ({ position, kind, leader });

/** Twips from each paragraph's left edge (the text margin), as CSS px. */
const PX = 1 / 15;
const DOCUMENT: Json = {
  schemaVersion: 5,
  section: {
    pageSize: { width: 12240, height: 15840 },
    margins: { top: 1440, right: 1440, bottom: 1440, left: 1440 },
  },
  defaults: {},
  styles: [{ id: "Normal", type: "paragraph", name: "Normal", isDefault: true }],
  numbering: { abstracts: [], instances: [] },
  comments: [],
  content: {
    type: "doc",
    content: [
      paragraph({ tabs: [stop(2880, "left")] }, text("a"), TAB, text("Left")),
      paragraph({ tabs: [stop(4320, "center")] }, text("a"), TAB, text("Centre")),
      paragraph({ tabs: [stop(8640, "right", "dot")] }, text("Contents"), TAB, text("12")),
      paragraph({ tabs: [stop(5760, "decimal")] }, text("x"), TAB, text("123.45")),
      paragraph({}, text("abc"), TAB, text("Default")),
      paragraph({ indent: { left: 1440, hanging: 720 } }, text("1."), TAB, text("Hanging")),
    ],
  },
};

async function open(page: Page): Promise<void> {
  await page.goto("/edit.html");
  await page.waitForFunction(() => "foliEdit" in window);
  await page.evaluate((doc) => window.foliEdit.load(doc as never), DOCUMENT);
  await page.evaluate(() => document.fonts.ready);
}

/**
 * Where `needle`'s first character starts and its last ends in paragraph `index`, in px from
 * the paragraph's left edge.
 */
const place = (page: Page, index: number, needle: string) =>
  page.evaluate(
    ([index, needle]) => {
      const paragraph = document.querySelectorAll<HTMLElement>(
        "section.foli-page [data-foli-tabs]",
      )[index as number] as HTMLElement;
      const walker = document.createTreeWalker(paragraph, NodeFilter.SHOW_TEXT);
      for (let node = walker.nextNode(); node; node = walker.nextNode()) {
        const at = (node as Text).data.indexOf(needle as string);
        if (at < 0) continue;
        const range = document.createRange();
        range.setStart(node, at);
        range.setEnd(node, at + (needle as string).length);
        const box = range.getBoundingClientRect();
        const left = paragraph.getBoundingClientRect().left;
        return { left: box.left - left, right: box.right - left };
      }
      return null;
    },
    [index, needle] as const,
  );

const near = (value: number | undefined, expected: number) =>
  expect(Math.abs((value ?? Number.NaN) - expected)).toBeLessThan(2);

test("text after a tab is at its left, centre, right, decimal or default stop", async ({
  page,
}) => {
  await open(page);
  await expect.poll(async () => (await place(page, 0, "Left"))?.left).toBeGreaterThan(100);
  near((await place(page, 0, "Left"))?.left, 2880 * PX);
  const centre = await place(page, 1, "Centre");
  near(((centre?.left ?? 0) + (centre?.right ?? 0)) / 2, 4320 * PX);
  near((await place(page, 2, "12"))?.right, 8640 * PX);
  near((await place(page, 3, "."))?.left, 5760 * PX);
  near((await place(page, 4, "Default"))?.left, 720 * PX);
  // After a list-like number, the hanging indent's stop: the left indent.
  near((await place(page, 5, "Hanging"))?.left, 1440 * PX);
  // The right stop's dots are text in its gap, generated (not the document's).
  const leader = await page.evaluate(() => {
    const tab = document
      .querySelectorAll<HTMLElement>("section.foli-page [data-foli-tabs]")[2]
      ?.querySelector<HTMLElement>("[data-foli-tab]") as HTMLElement;
    const before = getComputedStyle(tab, "::before");
    return {
      content: before.content,
      width: Number.parseFloat(before.width),
      tab: tab.getBoundingClientRect().width,
      text: tab.textContent,
    };
  });
  expect(leader.content).toContain("....");
  expect(Math.abs(leader.width - leader.tab)).toBeLessThan(1);
  expect(leader.text).toBe("\t");
});

test("the caret moves over a tab; typing beside it keeps the text at the stop", async ({
  page,
}) => {
  await open(page);
  await expect.poll(async () => (await place(page, 0, "Left"))?.left).toBeGreaterThan(100);
  // The caret after "a", before the tab.
  await page.evaluate(() => {
    window.foliEdit.view.focus();
    window.foliEdit.editor.select(2, 2);
  });
  const head = () => page.evaluate(() => window.foliEdit.editor.state.selection.head);
  await page.keyboard.press("ArrowRight");
  await expect.poll(head).toBe(3);
  await page.keyboard.press("ArrowRight");
  await expect.poll(head).toBe(4);
  await page.keyboard.press("ArrowLeft");
  await page.keyboard.press("ArrowLeft");
  await expect.poll(head).toBe(2);
  // Selected, the tab is its "\t".
  await page.keyboard.press("Shift+ArrowRight");
  await expect
    .poll(() =>
      page.evaluate(() => {
        const { anchor, head } = window.foliEdit.editor.state.selection;
        return [anchor, head];
      }),
    )
    .toEqual([2, 3]);
  expect(await page.evaluate(() => getSelection()?.toString())).toBe("\t");
  await page.keyboard.press("ArrowLeft");
  await expect.poll(head).toBe(2);
  await page.keyboard.type("bc");
  await page.keyboard.press("ArrowRight");
  await page.keyboard.type("Z");
  await expect
    .poll(() => page.evaluate(() => window.foliEdit.editor.state.doc.child(0).textContent))
    .toBe("abcZLeft");
  const tabs = await page.evaluate(() => {
    let found = 0;
    window.foliEdit.editor.state.doc.child(0).forEach((child) => {
      if (child.type.name === "tab") found++;
    });
    return found;
  });
  expect(tabs).toBe(1);
  await expect.poll(async () => (await place(page, 0, "ZLeft"))?.left).toBeGreaterThan(100);
  near((await place(page, 0, "ZLeft"))?.left, 2880 * PX);
});

test("the Tabs dialog's Default tab stops moves tabs to other stops, in one undo step", async ({
  page,
}) => {
  await open(page);
  await expect.poll(async () => (await place(page, 4, "Default"))?.left).toBeGreaterThan(40);
  near((await place(page, 4, "Default"))?.left, 720 * PX);
  await page.evaluate(() => {
    let pos = 0;
    window.foliEdit.editor.state.doc.forEach((node, offset) => {
      if (node.textContent.startsWith("abc")) pos = offset + 2;
    });
    window.foliEdit.view.focus();
    window.foliEdit.editor.select(pos, pos);
  });
  await page.getByRole("button", { name: "Paragraph settings" }).click();
  await page
    .getByRole("dialog", { name: "Paragraph" })
    .getByRole("button", { name: "Tabs…" })
    .click();
  const dialog = page.getByRole("dialog", { name: "Tabs" });
  const box = dialog.getByLabel("Default tab stops");
  await expect(box).toHaveValue('0.5"');
  const results = await new AxeBuilder({ page }).include(".foli-tabs-dialog").analyze();
  expect(results.violations).toEqual([]);
  await box.fill("1");
  await dialog.getByRole("button", { name: "OK" }).click();
  await expect(dialog).toHaveCount(0);
  await expect.poll(async () => (await place(page, 4, "Default"))?.left).toBeGreaterThan(90);
  near((await place(page, 4, "Default"))?.left, 1440 * PX);
  await page.keyboard.press("ControlOrMeta+z");
  await expect.poll(async () => (await place(page, 4, "Default"))?.left).toBeLessThan(60);
  near((await place(page, 4, "Default"))?.left, 720 * PX);
});

test("a page with tabs passes axe", async ({ page }) => {
  await open(page);
  const results = await new AxeBuilder({ page }).include("section.foli-page").analyze();
  expect(results.violations).toEqual([]);
});
