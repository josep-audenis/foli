/**
 * Word's table styles against Word (36.2, ADR-0019): Word 16's document of its gallery (one
 * table per style, every Table Style Option on: `corpus/reference/word/table-styles/`, written by
 * `scripts/corpus/table-styles-word.ps1`) laid out by `renderDocument`, and each table's box on
 * Foli's page compared by ink with the same box of Word's PDF of it (rendered by pdf.js at 96 px
 * per inch): an agreement of `TOLERANCE` at least (`src/ink.ts`). The gallery's previews are
 * drawn from the same resolved formats. Part of `pnpm corpus:pages`; the scores go to
 * `test-results/word-table-styles.json`.
 */
import { mkdirSync, readFileSync, writeFileSync } from "node:fs";
import { expect, test } from "@playwright/test";
import { cloudFaces, loadFonts } from "./fonts.js";

const ROOT = new URL("../../../", import.meta.url);
const DIR = "corpus/reference/word/table-styles/";
/**
 * The least ink agreement a table's box has with Word's (36.2). Set at the first run
 * (2026-11-28: the lowest 0.695, List Table 2 - Accent 1; the mean 0.929): the colors, borders and
 * bold parts match; what is left is Foli's rows, about a pixel taller than Word's each, adding up
 * down a seven-row table past the comparison's 2 px.
 */
const TOLERANCE = 0.65;
/** Pixels around a table's box, for its outer borders. */
const PAD = 4;

type Region = [number, number, number, number];

test("Word's table styles are drawn as Word draws them (36.2)", async ({ page }) => {
  test.setTimeout(300_000);
  await page.goto("/word.html");
  await loadFonts(page, cloudFaces());
  const base64 = readFileSync(new URL(`${DIR}table-styles.docx`, ROOT)).toString("base64");
  await page.evaluate((data) => window.foliWord.render(data, "final"), base64);
  const names = (
    JSON.parse(
      readFileSync(new URL(`${DIR}table-styles.json`, ROOT), "utf8").replace(/^\uFEFF/, ""),
    ) as {
      name: string;
    }[]
  ).map((s) => s.name);
  const pages = page.locator(".foli-word-page");
  const shots: { png: string; regions: Region[] }[] = [];
  for (let i = 0; i < (await pages.count()); i++) {
    const element = pages.nth(i);
    const regions = await element.evaluate((e, pad) => {
      const p = e.getBoundingClientRect();
      return [...e.querySelectorAll("table")].map((table) => {
        const r = table.getBoundingClientRect();
        return [
          Math.round(r.left - p.left - pad),
          Math.round(r.top - p.top - pad),
          Math.round(r.right - p.left + pad),
          Math.round(r.bottom - p.top + pad),
        ] as [number, number, number, number];
      });
    }, PAD);
    shots.push({ png: (await element.screenshot({ scale: "css" })).toString("base64"), regions });
  }
  const pdf = readFileSync(new URL(`${DIR}table-styles.pdf`, ROOT)).toString("base64");
  const scores = await page.evaluate(([word, list]) => window.foliWord.compareRegions(word, list), [
    pdf,
    shots,
  ] as const);
  const results = shots.flatMap((shot, i) =>
    shot.regions.map((_, j) => ({
      page: i + 1,
      name: names[i] ?? "",
      score: Math.round((scores[i]?.[j]?.score ?? 0) * 1000) / 1000,
      ink: [scores[i]?.[j]?.word, scores[i]?.[j]?.foli],
    })),
  );
  mkdirSync(new URL("test-results/", ROOT), { recursive: true });
  writeFileSync(
    new URL("test-results/word-table-styles.json", ROOT),
    `${JSON.stringify(results, null, 2)}\n`,
  );
  // One table a page, every style of the gallery.
  expect(results.length).toBe(names.length);
  const below = results.filter((r) => r.score < TOLERANCE);
  expect(below, JSON.stringify(below)).toEqual([]);
});
