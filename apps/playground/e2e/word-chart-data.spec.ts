/**
 * A chart's data edited (Phase 45, ADR-0025): the corpus's 14 opened in the editor; each drawn
 * chart selected, Chart Design ▸ Edit Data, its first value, category, series name and its title
 * typed; the exported file read again holds them. Axe on the tab and the dialog. With
 * `FOLI_CHART_DATA_OUT` set, the exported file is written there (for Word: `chart-data-word.ps1`).
 */
import { readFileSync, writeFileSync } from "node:fs";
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

/** The charts' data as the model holds it, in order. */
const charts = (page: Page) =>
  page.evaluate(() => {
    const out: {
      locked: boolean;
      scatter: boolean;
      dates: boolean;
      /** The first category's number (a date's serial), on a date axis. */
      first: unknown;
      title: string | null;
      categories: string[];
      series: { name?: string; values: (number | null)[] }[];
    }[] = [];
    window.foliEdit.editor.state.doc.descendants((node) => {
      if (node.type.name !== "graphic" || node.attrs.kind !== "chart") return;
      const chart = node.attrs.chart as {
        type: string;
        data?: string;
        title?: { text: string };
        categories?: string[];
        categoryValues?: unknown[];
        series: { name?: string; values: (number | null)[]; x?: (number | null)[] }[];
      };
      out.push({
        locked: chart.type === "other" || chart.data !== "workbook",
        scatter: chart.type === "scatter",
        dates: Array.isArray(chart.categoryValues),
        first: chart.categoryValues?.[0] ?? null,
        title: chart.title?.text ?? null,
        categories:
          chart.type === "scatter"
            ? (chart.series[0]?.x ?? []).map((x) => String(x))
            : (chart.categories ?? []),
        series: chart.series.map((s) => ({ name: s.name, values: s.values })),
      });
    });
    return out;
  });

test("each drawn chart's value, category, series and title edited through Edit Data; axe", async ({
  page,
}, info) => {
  // Eight charts, each through the tab and the dialog: slow in WebKit.
  test.setTimeout(120_000);
  await open(page);
  const before = await charts(page);
  const graphics = page.locator("section.foli-page [data-foli-graphic]");
  let n = 0;
  for (const [i, chart] of before.entries()) {
    if (chart.locked) continue;
    n++;
    const graphic = graphics.nth(i);
    await graphic.scrollIntoViewIfNeeded();
    await graphic.click();
    const tab = page.getByRole("tab", { name: "Chart Design" });
    await expect(tab).toBeVisible();
    await tab.click();
    if (n === 1) {
      const results = await new AxeBuilder({ page }).include(".foli-toolbar").analyze();
      expect(results.violations).toEqual([]);
    }
    await page.getByRole("button", { name: "Edit Data" }).click();
    const dialog = page.getByRole("dialog", { name: "Edit Data" });
    await expect(dialog).toBeVisible();
    const table = dialog.getByRole("table", { name: "Chart data" });
    const category = table.locator("tbody tr").first().locator("th input");
    const value = table.locator("tbody tr").first().locator("td input").first();
    const name = table.locator("thead th").nth(1).locator("input");
    await category.fill(chart.scatter ? "0.25" : chart.dates ? "2002-04-01" : "First");
    await value.fill("42");
    await name.fill(`${chart.series[0]?.name ?? "Series 1"} edited`);
    await dialog.getByRole("textbox", { name: "Title", exact: true }).fill(`Edited chart ${i + 1}`);
    if (n === 1) {
      const results = await new AxeBuilder({ page }).include(".foli-chart-data-dialog").analyze();
      expect(results.violations).toEqual([]);
    }
    await dialog.getByRole("button", { name: "OK" }).click();
    await expect(dialog).toBeHidden();
  }
  expect(n).toBe(8);
  // The model holds the edits; exported and read again, so does the file.
  const after = await charts(page);
  for (const [i, chart] of after.entries()) {
    if (before[i]?.locked) {
      expect(chart).toEqual(before[i]);
      continue;
    }
    expect(chart.title).toBe(`Edited chart ${i + 1}`);
    expect(chart.series[0]?.values[0]).toBe(42);
    // The category: a scatter's x, a date's serial (2002-04-01), or the text typed.
    if (chart.scatter) expect(chart.categories[0]).toBe("0.25");
    else if (chart.dates) expect(chart.first).toBe(37347);
    else expect(chart.categories[0]).toBe("First");
    expect(chart.series[0]?.name).toBe(`${before[i]?.series[0]?.name ?? "Series 1"} edited`);
  }
  const base64 = await page.evaluate(() => window.foliEdit.saveDocx());
  await page.evaluate((data) => window.foliEdit.loadDocx(data), base64);
  await page.waitForFunction(
    () => document.querySelectorAll("section.foli-page [data-foli-graphic]").length >= 13,
  );
  expect(await charts(page)).toEqual(after);
  const out = process.env.FOLI_CHART_DATA_OUT;
  if (out && info.project.name.endsWith("chromium"))
    writeFileSync(out, Buffer.from(base64, "base64"));
});

test("a chart's data typed in the grid, a row inserted, by the keyboard; Escape cancels", async ({
  page,
}) => {
  await open(page);
  const graphic = page.locator("section.foli-page [data-foli-graphic]").first();
  await graphic.click();
  await page.getByRole("tab", { name: "Chart Design" }).click();
  await page.getByRole("button", { name: "Edit Data" }).click();
  const dialog = page.getByRole("dialog", { name: "Edit Data" });
  const first = dialog.getByRole("textbox", { name: "Series 1, Category 1" });
  await first.click();
  await first.fill("7");
  await page.keyboard.press("Enter");
  await expect(dialog.getByRole("textbox", { name: "Series 1, Category 2" })).toBeFocused();
  await page.keyboard.press("ArrowUp");
  await page.keyboard.press("ArrowUp");
  await expect(dialog.getByRole("textbox", { name: "Series 1 name" })).toBeFocused();
  await dialog.getByRole("textbox", { name: "Series 1, Category 4" }).focus();
  await dialog.getByRole("button", { name: "Insert row" }).click();
  // The new row's cell, under the focused one.
  await expect(dialog.getByRole("textbox", { name: "Series 1, 5" })).toBeFocused();
  await page.keyboard.type("9");
  await page.keyboard.press("ArrowLeft");
  await page.keyboard.press("ArrowLeft");
  await expect(dialog.getByRole("textbox", { name: "Categories row 5" })).toBeFocused();
  await page.keyboard.press("Escape");
  await expect(dialog).toBeHidden();
  // Cancelled: nothing changed.
  expect((await charts(page))[0]?.series[0]?.values[0]).toBe(4.3);
});
