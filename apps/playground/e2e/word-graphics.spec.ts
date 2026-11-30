/**
 * Charts and SmartArt shown (Phase 40, ADR-0022): the corpus's Word-made charts and SmartArt
 * (14) drawn where they are on the editing pages and in `renderDocument`'s pages (print,
 * exportPdf), sized as their anchor, named by their alt text or title for screen readers; axe.
 */
import { readFileSync } from "node:fs";
import AxeBuilder from "@axe-core/playwright";
import { expect, type Page, test } from "@playwright/test";

const CORPUS = new URL("../../../corpus/word/", import.meta.url);
const NAME = "14-charts-smartart.docx";
const PX_PER_PT = 96 / 72;

async function open(page: Page): Promise<void> {
  await page.goto("/edit.html?toolbar");
  await page.waitForFunction(() => "foliEdit" in window);
  const base64 = readFileSync(new URL(NAME, CORPUS)).toString("base64");
  await page.evaluate((data) => window.foliEdit.loadDocx(data), base64);
  await page.waitForFunction(
    () => document.querySelectorAll("section.foli-page [data-foli-graphic]").length >= 13,
  );
}

/** The graphics drawn under `root`: kind, accessible name and size in px. */
const graphics = (page: Page, root: string) =>
  page.evaluate(
    (selector) =>
      [...document.querySelectorAll<HTMLElement>(`${selector} [data-foli-graphic]`)].map((g) => {
        const r = g.getBoundingClientRect();
        return {
          kind: g.dataset.foliGraphic,
          role: g.getAttribute("role"),
          name: g.getAttribute("aria-label"),
          width: Math.round(r.width),
          height: Math.round(r.height),
          drawn: !!g.querySelector("svg"),
        };
      }),
    root,
  );

test("draws the corpus's charts and SmartArt on the editing pages, named; axe", async ({
  page,
}) => {
  await open(page);
  const found = await graphics(page, "section.foli-page");
  expect(found.map((g) => g.kind)).toEqual([
    ...Array(8).fill("chart"),
    "chart",
    ...Array(4).fill("smartArt"),
  ]);
  expect(found.every((g) => g.role === "img" && g.drawn)).toBe(true);
  // Sized as their anchors: 205 by 140 points; the SmartArt 440 points wide.
  expect(found[0]).toMatchObject({
    width: Math.round(205 * PX_PER_PT),
    height: Math.round(140 * PX_PER_PT),
  });
  expect(found[9]?.width).toBe(Math.round(440 * PX_PER_PT));
  // Their alt text, else a chart's title.
  expect(found[0]?.name).toBe("Column chart of three series over four categories");
  expect(found[2]?.name).toBe("Visitors");
  expect(found[9]?.name).toBe("Basic process: plan, build, ship");
  const results = await new AxeBuilder({ page }).include("section.foli-page").analyze();
  expect(results.violations).toEqual([]);
});

test("renderDocument draws them too (print, exportPdf)", async ({ page }) => {
  await page.goto("/word.html");
  await page.waitForFunction(() => "foliWord" in window);
  const base64 = readFileSync(new URL(NAME, CORPUS)).toString("base64");
  await page.evaluate((data) => window.foliWord.render(data, "final"), base64);
  const found = await graphics(page, "body");
  expect(found).toHaveLength(13);
  expect(found.every((g) => g.drawn)).toBe(true);
  // The charts Foli draws (40.2): bars, lines, slices and their text; the radar a placeholder.
  const drawn = await page.evaluate(() =>
    [...document.querySelectorAll<HTMLElement>('[data-foli-graphic="chart"]')].map((g) => ({
      placeholder: g.hasAttribute("data-foli-placeholder"),
      marks: g.querySelectorAll("svg rect, svg path, svg circle").length,
      text: [...g.querySelectorAll("svg text")].map((t) => t.textContent).join(" "),
    })),
  );
  expect(drawn.map((d) => d.placeholder)).toEqual([
    false,
    false,
    false,
    false,
    false,
    false,
    false,
    true,
    false,
  ]);
  expect(drawn[0]?.text).toContain("Sales by quarter");
  expect(drawn[0]?.text).toContain("Category 4");
  expect(drawn[0]?.marks).toBeGreaterThan(12);
  expect(drawn[7]?.text).toBe("Radar");
  // SmartArt (40.3): Word's cached shapes and their text.
  const smartArt = await page.evaluate(() =>
    [...document.querySelectorAll<HTMLElement>('[data-foli-graphic="smartArt"]')].map((g) => ({
      placeholder: g.hasAttribute("data-foli-placeholder"),
      shapes: g.querySelectorAll("svg svg").length,
      text: [...g.querySelectorAll("svg text")].map((t) => t.textContent).join(" "),
    })),
  );
  expect(smartArt.map((d) => d.placeholder)).toEqual([false, false, false, false]);
  expect(smartArt[0]).toMatchObject({ shapes: 5, text: "Plan Build Ship" });
  expect(smartArt[1]?.text).toContain("Board");
  expect(smartArt[2]?.text).toContain("Publish");
  expect(smartArt[3]?.text).toContain("Drawn from its cached shapes");
});
