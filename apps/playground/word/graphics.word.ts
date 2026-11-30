/**
 * Charts and SmartArt against Word (Phase 40, ADR-0022): the corpus's `14-charts-smartart.docx`
 * laid out by `renderDocument`, and each graphic's drawing compared by ink with Word's drawing of
 * it in Word's PDF (`corpus/reference/word/14-charts-smartart.pdf`, Word 16's, rendered by pdf.js
 * at 96 px per inch): an agreement of 0.8 at least for a chart, 0.85 for SmartArt, within 2 px
 * (`src/ink.ts`); a placeholder (a kind Foli does not draw) is not compared. Word's box is where
 * Word's reference (`corpus/reference/word/14-charts-smartart.json`) says it is, looked for 12 px
 * around: the drawing is compared in its box, and where Foli places the box is recorded
 * (`place`, px), as a line holding an inline graphic is taller in Foli than in Word
 * (limitations.md). Part of `pnpm corpus:pages`; the scores go to
 * `test-results/word-graphics.json`.
 */
import { mkdirSync, readFileSync, writeFileSync } from "node:fs";
import { expect, test } from "@playwright/test";
import { cloudFaces, loadFonts } from "./fonts.js";

const ROOT = new URL("../../../", import.meta.url);
const NAME = "14-charts-smartart";
/** The least ink agreement a graphic's drawing has with Word's (ADR-0022). */
const TOLERANCE: Record<string, number> = { chart: 0.8, smartArt: 0.85 };
const PX_PER_PT = 96 / 72;
/** The page's margins, in points (the corpus's A4 with 72 pt margins): floats relative to them. */
const MARGIN = 72;

type Region = [number, number, number, number];
interface WordGraphic {
  kind: string;
  float: boolean;
  page: number;
  left: number | null;
  top: number | null;
  width: number;
  height: number;
  horizontalTo?: number;
}

test("the corpus's charts and SmartArt are drawn close to Word's (14)", async ({ page }) => {
  test.setTimeout(120_000);
  const reference = JSON.parse(
    readFileSync(new URL(`corpus/reference/word/${NAME}.json`, ROOT), "utf8").replace(/^﻿/, ""),
  ) as { graphics: WordGraphic[] };
  await page.goto("/word.html");
  await loadFonts(page, cloudFaces());
  const base64 = readFileSync(new URL(`corpus/word/${NAME}.docx`, ROOT)).toString("base64");
  await page.evaluate((data) => window.foliWord.render(data, "final"), base64);
  const pages = page.locator(".foli-word-page");
  const found: {
    png: string;
    foli: Region;
    kind: string;
    name: string;
    float: boolean;
    placeholder: boolean;
  }[] = [];
  for (let i = 0; i < (await pages.count()); i++) {
    const element = pages.nth(i);
    const boxes = await element.evaluate((e) => {
      const p = e.getBoundingClientRect();
      return [...e.querySelectorAll<HTMLElement>("[data-foli-graphic]")].map((graphic) => {
        const r = graphic.getBoundingClientRect();
        return {
          foli: [
            Math.round(r.left - p.left),
            Math.round(r.top - p.top),
            Math.round(r.left - p.left + graphic.offsetWidth),
            Math.round(r.top - p.top + graphic.offsetHeight),
          ] as [number, number, number, number],
          kind: graphic.dataset.foliGraphic ?? "",
          name: graphic.getAttribute("aria-label") ?? "",
          float: !!graphic.closest("[data-foli-float]"),
          placeholder: graphic.hasAttribute("data-foli-placeholder"),
        };
      });
    });
    if (!boxes.length) continue;
    const png = (await element.screenshot({ scale: "css" })).toString("base64");
    for (const box of boxes) found.push({ ...box, png });
  }
  // Word's reference lists inline graphics, then floating ones, each in document order.
  const words = [
    ...reference.graphics.filter((g) => !g.float),
    ...reference.graphics.filter((g) => g.float),
  ];
  const ours = [...found.filter((g) => !g.float), ...found.filter((g) => g.float)];
  expect(ours.map((g) => g.kind)).toEqual(words.map((g) => g.kind));
  const compared = ours
    .map((g, i) => ({ ...g, word: words[i] as WordGraphic }))
    .filter((g) => !g.placeholder);
  const scores = await page.evaluate(([pdf, list]) => window.foliWord.compareBoxes(pdf, list), [
    readFileSync(new URL(`corpus/reference/word/${NAME}.pdf`, ROOT)).toString("base64"),
    compared.map(({ png, foli, word }) => {
      // A float's left from the margin (its top from its paragraph: Foli's box's).
      const left = (word.left ?? 0) + (word.float && word.horizontalTo === 0 ? MARGIN : 0);
      const x = Math.round(left * PX_PER_PT);
      const y = word.float ? foli[1] : Math.round((word.top ?? 0) * PX_PER_PT);
      return {
        png,
        foli,
        page: word.page,
        word: [x, y, x + foli[2] - foli[0], y + foli[3] - foli[1]] as Region,
        search: 12,
      };
    }),
  ] as const);
  const results = compared.map((g, i) => {
    const score = scores[i];
    const x = Math.round(
      ((g.word.left ?? 0) + (g.word.float && g.word.horizontalTo === 0 ? MARGIN : 0)) * PX_PER_PT,
    );
    const y = g.word.float ? g.foli[1] : Math.round((g.word.top ?? 0) * PX_PER_PT);
    return {
      page: g.word.page,
      kind: g.kind,
      name: g.name,
      score: Math.round((score?.score ?? 0) * 1000) / 1000,
      // Where Foli's box is from Word's, px (a float's top not checked here).
      place: [g.foli[0] - x - (score?.dx ?? 0), g.foli[1] - y - (score?.dy ?? 0)],
      ink: [score?.word, score?.foli],
    };
  });
  mkdirSync(new URL("test-results/", ROOT), { recursive: true });
  writeFileSync(
    new URL("test-results/word-graphics.json", ROOT),
    `${JSON.stringify(results, null, 2)}\n`,
  );
  // Every chart Foli draws (the radar is a placeholder).
  expect(results.filter((r) => r.kind === "chart")).toHaveLength(8);
  // And the four SmartArt graphics (40.3).
  expect(results.filter((r) => r.kind === "smartArt")).toHaveLength(4);
  const below = results.filter((r) => r.score < (TOLERANCE[r.kind] ?? 1));
  expect(below, JSON.stringify(below)).toEqual([]);
});
