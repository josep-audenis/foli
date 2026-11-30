/**
 * Charts and SmartArt as one object (40.4, ADR-0022): the corpus's 14 opened in the editor; a
 * chart selected by a click, its Format tab (Arrange, Size), wrapped square through Wrap Text,
 * moved by the arrow keys, sized through the tab's Height, deleted and brought back by Undo;
 * its data never edited (typing over a selected chart replaces it, as Word does with a picture).
 */
import { readFileSync } from "node:fs";
import AxeBuilder from "@axe-core/playwright";
import { expect, type Page, test } from "@playwright/test";

const CORPUS = new URL("../../../corpus/word/", import.meta.url);

async function open(page: Page): Promise<void> {
  await page.setViewportSize({ width: 1600, height: 1000 });
  await page.goto("/edit.html");
  await page.waitForFunction(() => "foliEdit" in window);
  const base64 = readFileSync(new URL("14-charts-smartart.docx", CORPUS)).toString("base64");
  await page.evaluate((data) => window.foliEdit.loadDocx(data), base64);
  await page.waitForFunction(
    () => document.querySelectorAll("section.foli-page [data-foli-graphic]").length >= 13,
  );
}

/** The graphics of the document: kind, size (EMU) and float's wrapping. */
const graphics = (page: Page) =>
  page.evaluate(() => {
    const out: { kind: string; width: number; height: number; wrap: string | null }[] = [];
    window.foliEdit.editor.state.doc.descendants((node) => {
      if (node.type.name === "graphic")
        out.push({
          kind: node.attrs.kind,
          width: node.attrs.width,
          height: node.attrs.height,
          wrap: (node.attrs.float as { wrap?: string } | null)?.wrap ?? null,
        });
    });
    return out;
  });

const selected = (page: Page) =>
  page.evaluate(() => {
    const s = window.foliEdit.editor.state.selection as unknown as {
      node?: { type: { name: string } };
    };
    return s.node?.type.name ?? null;
  });

test("a chart is selected by a click, shows its Format tab and is wrapped square; axe", async ({
  page,
}) => {
  await open(page);
  const chart = page.locator("section.foli-page [data-foli-graphic]").first();
  await chart.click();
  await expect.poll(() => selected(page)).toBe("graphic");
  await expect(page.locator("[data-foli-picture-selected] [data-foli-graphic]")).toHaveCount(1);
  const tab = page.getByRole("tab", { name: "Format", exact: true });
  await expect(tab).toBeVisible();
  await tab.click();
  await page.getByRole("button", { name: "Wrap Text" }).click();
  await page.getByRole("menuitemcheckbox", { name: "Square" }).click();
  await expect.poll(async () => (await graphics(page))[0]?.wrap).toBe("square");
  // Still one object, now floating, and still selected.
  await expect.poll(() => selected(page)).toBe("graphic");
  const results = await new AxeBuilder({ page }).include("section.foli-page").analyze();
  expect(results.violations).toEqual([]);
});

test("a floating chart moves with the arrow keys; Delete removes a chart, Undo brings it back", async ({
  page,
}) => {
  await open(page);
  // The floating stacked column chart (wrapped square in the file).
  const floating = page.locator("section.foli-page [data-foli-float] [data-foli-graphic]").first();
  await floating.scrollIntoViewIfNeeded();
  await floating.click();
  await expect.poll(() => selected(page)).toBe("graphic");
  const offset = () =>
    page.evaluate(() => {
      let found: number | null = null;
      window.foliEdit.editor.state.doc.descendants((node) => {
        const float = node.attrs.float as { horizontal?: { offset?: number } } | null;
        if (node.type.name === "graphic" && float) found = float.horizontal?.offset ?? null;
      });
      return found;
    });
  const before = await offset();
  await page.keyboard.press("ArrowRight");
  await expect.poll(offset).not.toBe(before);
  const count = (await graphics(page)).length;
  await page.keyboard.press("Delete");
  await expect.poll(async () => (await graphics(page)).length).toBe(count - 1);
  await page.keyboard.press("Control+z");
  await expect.poll(async () => (await graphics(page)).length).toBe(count);
});

test("the Format tab's Height sizes a chart, its drawing laid out anew", async ({ page }) => {
  await open(page);
  await page.locator("section.foli-page [data-foli-graphic]").first().click();
  await page.getByRole("tab", { name: "Format", exact: true }).click();
  const height = page.getByRole("spinbutton", { name: "Height" });
  await height.fill("2.5");
  await height.press("Enter");
  // Inches: Word's boxes in this locale.
  await expect
    .poll(async () => Math.round(((await graphics(page))[0]?.height ?? 0) / 9144) / 100)
    .toBe(2.5);
  // Drawn at its new size: the box and the chart's SVG.
  const box = await page.locator("section.foli-page [data-foli-graphic]").first().boundingBox();
  expect(Math.round(box?.height ?? 0)).toBe(240);
});

test("a chart copied and pasted in its document is a second chart", async ({
  page,
  browserName,
}) => {
  // As clipboard.spec.ts: Playwright's WebKit on Windows gives paste events no contents.
  test.skip(browserName === "webkit", "no clipboard contents in Playwright WebKit paste events");
  await open(page);
  const count = (await graphics(page)).length;
  await page.locator("section.foli-page [data-foli-graphic]").first().click();
  await expect.poll(() => selected(page)).toBe("graphic");
  await page.keyboard.press("Control+c");
  await page.keyboard.press("ArrowRight");
  await page.keyboard.press("Control+v");
  await expect.poll(async () => (await graphics(page)).length).toBe(count + 1);
});
