/**
 * Wide tables fitted to the page as Word fits them (Phase 47, issue #447): the corpus's
 * `15-wide-tables.docx`, each table's columns against the widths Word 16 laid them out at
 * (`corpus/reference/word/15-wide-tables.json`), in the editing view and in `renderDocument`
 * (the pages of print and `exportPdf`).
 */
import { readFileSync } from "node:fs";
import { expect, type Page, test } from "@playwright/test";

const CORPUS = new URL("../../../corpus/", import.meta.url);
const NAME = "15-wide-tables";
const docx = () => readFileSync(new URL(`word/${NAME}.docx`, CORPUS)).toString("base64");
const word = (
  JSON.parse(readFileSync(new URL(`reference/word/${NAME}.json`, CORPUS), "utf8")) as {
    tables: { left: number; columns: number[]; nesting: number; rows: (string | null)[][] }[];
  }
).tables;
const PX_PER_PT = 96 / 72;
/** How far a column may be from Word's, in points: the browser's text and border widths. */
const COLUMN = 2.5;

interface Drawn {
  /** From the page's left edge, and the page's width (px). */
  left: number;
  right: number;
  page: number;
  columns: number[];
}

/** The tables in `pages`, in document order, as drawn (each on one page). */
const drawn = (page: Page, pages: string): Promise<Drawn[]> =>
  page.evaluate(
    (selector) =>
      [...document.querySelectorAll(selector)].flatMap((sheet) => {
        const box = sheet.getBoundingClientRect();
        const scale = box.width / (sheet as HTMLElement).offsetWidth;
        return (
          [...sheet.querySelectorAll<HTMLTableElement>("table[data-foli-fit]")]
            // A table cut across pages is copied whole on each (`renderDocument`): counted once.
            .filter((t) => !t.closest("[aria-hidden]"))
            .map((t) => {
              const { left, right } = t.getBoundingClientRect();
              return {
                left: (left - box.left) / scale,
                right: (right - box.left) / scale,
                page: box.width / scale,
                columns: [...(t.rows[0] as HTMLTableRowElement).cells].map(
                  (cell) => cell.getBoundingClientRect().width / scale,
                ),
              };
            })
        );
      }),
    pages,
  );

/** Every table as Word's: its columns, and how far past the page's text it goes. */
function asWord(tables: Drawn[]) {
  expect(tables).toHaveLength(word.length);
  tables.forEach((table, i) => {
    const { columns, left } = word[i] as (typeof word)[number];
    columns.forEach((width, c) => {
      const drawnWidth = (table.columns[c] as number) / PX_PER_PT;
      expect(Math.abs(drawnWidth - width), `table ${i + 1}, column ${c + 1}`).toBeLessThan(COLUMN);
    });
    const right = left + columns.reduce((a, b) => a + b, 0);
    expect(table.right / PX_PER_PT, `table ${i + 1}, right edge`).toBeLessThan(right + COLUMN);
  });
}

test("the editing view draws wide tables at Word's widths", async ({ page }) => {
  await page.goto("/edit.html?toolbar");
  await page.waitForFunction(() => "foliEdit" in window);
  await page.evaluate((data) => window.foliEdit.loadDocx(data), docx());
  await page.evaluate(() => document.fonts.ready);
  await page.waitForTimeout(300);
  asWord(await drawn(page, "section.foli-page"));
});

test("renderDocument draws wide tables at Word's widths", async ({ page }) => {
  await page.goto("/word.html");
  await page.waitForFunction(() => "foliWord" in window);
  await page.evaluate((data) => window.foliWord.render(data, "final"), docx());
  asWord(await drawn(page, ".foli-word-page"));
});
