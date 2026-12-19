/**
 * Wide tables against Word (47.2): the corpus's `15-wide-tables.docx` laid out by
 * `renderDocument`, and each table's box on Foli's page compared by ink with Word's PDF of it
 * (`corpus/reference/word/15-wide-tables.pdf`, rendered by pdf.js at 96 px per inch), looked for
 * 12 px around: an agreement of `TOLERANCE` at least (`src/ink.ts`). Columns a few pixels off, or
 * a figure broken elsewhere, is another picture. Part of `pnpm corpus:pages`; the scores go to
 * `test-results/word-wide-tables.json`.
 */
import { mkdirSync, readFileSync, writeFileSync } from "node:fs";
import { expect, test } from "@playwright/test";
import { cloudFaces, loadFonts } from "./fonts.js";

const ROOT = new URL("../../../", import.meta.url);
const NAME = "15-wide-tables";
/** The least ink agreement a table's box has with Word's. */
const TOLERANCE = 0.65;

type Region = [number, number, number, number];

test("wide tables are drawn as Word draws them (15)", async ({ page }) => {
  test.setTimeout(120_000);
  const { tables } = JSON.parse(
    readFileSync(new URL(`corpus/reference/word/${NAME}.json`, ROOT), "utf8"),
  ) as { tables: { page: number }[] };
  await page.goto("/word.html");
  await loadFonts(page, cloudFaces());
  const base64 = readFileSync(new URL(`corpus/word/${NAME}.docx`, ROOT)).toString("base64");
  await page.evaluate((data) => window.foliWord.render(data, "final"), base64);
  const found: { png: string; foli: Region; page: number; word: Region; search: number }[] = [];
  const pages = page.locator(".foli-word-page");
  for (let i = 0; i < (await pages.count()); i++) {
    const element = pages.nth(i);
    const boxes = await element.evaluate((e) => {
      const p = e.getBoundingClientRect();
      return [...e.querySelectorAll("table")]
        .filter((table) => !table.closest("[aria-hidden]"))
        .map((table) => {
          const r = table.getBoundingClientRect();
          // What runs off the page is not on it.
          return [r.left, r.top, Math.min(r.right, p.right), r.bottom].map((v, side) =>
            Math.round(v - (side % 2 ? p.top : p.left)),
          ) as [number, number, number, number];
        });
    });
    const png = (await element.screenshot({ scale: "css" })).toString("base64");
    for (const foli of boxes) found.push({ png, foli, page: i + 1, word: foli, search: 12 });
  }
  expect(found.map((t) => t.page)).toEqual(tables.map((t) => t.page));
  const scores = await page.evaluate(([pdf, list]) => window.foliWord.compareBoxes(pdf, list), [
    readFileSync(new URL(`corpus/reference/word/${NAME}.pdf`, ROOT)).toString("base64"),
    found,
  ] as const);
  const results = found.map((table, i) => ({
    table: i + 1,
    page: table.page,
    score: Math.round((scores[i]?.score ?? 0) * 1000) / 1000,
    place: [scores[i]?.dx, scores[i]?.dy],
    ink: [scores[i]?.word, scores[i]?.foli],
  }));
  mkdirSync(new URL("test-results/", ROOT), { recursive: true });
  writeFileSync(
    new URL("test-results/word-wide-tables.json", ROOT),
    `${JSON.stringify(results, null, 2)}\n`,
  );
  const below = results.filter((r) => r.score < TOLERANCE);
  expect(below, JSON.stringify(results)).toEqual([]);
});
