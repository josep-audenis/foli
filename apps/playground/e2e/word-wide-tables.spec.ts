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
/** The right edge of the document's text, in points: A4 with margins of 72. */
const TEXT_RIGHT = 595.3 - 72;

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
  // Those Word runs past the margin are reported (47.3): the fixed one, and the one with a wider
  // width of its own.
  const wide = await page.evaluate(() => window.foliEdit.view.wideTables());
  const past = [3, 5].map((i) => {
    const { left, columns } = word[i] as (typeof word)[number];
    return left + columns.reduce((a, b) => a + b, 0) - TEXT_RIGHT;
  });
  expect(wide.map((t) => t.page)).toEqual([0, 0]);
  wide.forEach(({ by }, i) => {
    expect(Math.abs(by - (past[i] as number))).toBeLessThan(COLUMN);
  });
});

test("renderDocument draws wide tables at Word's widths", async ({ page }) => {
  await page.goto("/word.html");
  await page.waitForFunction(() => "foliWord" in window);
  await page.evaluate((data) => window.foliWord.render(data, "final"), docx());
  asWord(await drawn(page, ".foli-word-page"));
});

/** A table of figures as issue #447's: `columns` columns of 0.8 inch, saved far off the page. */
const figures = (
  rows: number,
  columns = 20,
  cell = (r: number, c: number) => `${r},${c}41.75`,
) => ({
  type: "table",
  attrs: { grid: Array.from({ length: columns }, () => 1152) },
  content: Array.from({ length: rows }, (_, r) => ({
    type: "tableRow",
    content: Array.from({ length: columns }, (_, c) => ({
      type: "tableCell",
      attrs: { width: { value: 1152, type: "dxa" } },
      content: [{ type: "paragraph", content: [{ type: "text", text: cell(r, c) }] }],
    })),
  })),
});
const documentOf = (content: object[]) => ({
  schemaVersion: 5,
  section: {
    pageSize: { width: 12240, height: 15840 },
    margins: { top: 1440, right: 1440, bottom: 1440, left: 1440, header: 720, footer: 720 },
    headers: { default: "h1" },
  },
  defaults: {},
  styles: [{ id: "Normal", type: "paragraph", name: "Normal", isDefault: true }],
  numbering: { abstracts: [], instances: [] },
  comments: [],
  content: { type: "doc", content },
  stories: {
    h1: { kind: "header", content: { type: "doc", content: [figures(1), { type: "paragraph" }] } },
  },
});
/** The text's right edge on a Letter page, px. */
const RIGHT = (12240 - 1440) / 15;

async function openFigures(page: Page, content: object[]) {
  await page.goto("/edit.html?toolbar");
  await page.waitForFunction(() => "foliEdit" in window);
  await page.evaluate((doc) => window.foliEdit.load(doc as never), documentOf(content));
  await page.waitForTimeout(300);
}

test("a wide table split across pages has the same columns on each, in the text; so has a header's", async ({
  page,
}) => {
  await openFigures(page, [figures(60), { type: "paragraph" }]);
  const tables = await drawn(page, "section.foli-page");
  const sheets = await page.locator("section.foli-page").count();
  expect(sheets).toBeGreaterThan(1);
  // The body's part and the header's on every page.
  expect(tables).toHaveLength(sheets * 2);
  for (const table of tables) {
    expect(table.right).toBeLessThan(RIGHT + 3);
    expect(table.columns).toHaveLength(20);
  }
  // The text breaks where the columns end, so a header's table and the body's differ.
  const columns = new Set(tables.map((t) => t.columns.map((w) => w.toFixed(1)).join()));
  expect(columns.size).toBeLessThanOrEqual(2);
});

test("a table that stops fitting as it is typed in is fitted, and let go when it fits again", async ({
  page,
}) => {
  await openFigures(page, [figures(2, 8, () => "1"), { type: "paragraph" }]);
  const table = async () =>
    (await drawn(page, "section.foli-page")).find((t) => t.columns.length === 8) as Drawn;
  const before = await table();
  expect(before.right).toBeLessThan(RIGHT + 3);
  await page.locator("#editor tr[data-foli-row='1'] td").last().click();
  await page.keyboard.type("9".repeat(120));
  await expect.poll(async () => (await table()).columns[7]).toBeGreaterThan(300);
  expect((await table()).right).toBeLessThan(RIGHT + 3);
  expect(await page.evaluate(() => window.foliEdit.validate())).toBe(true);
  await page.evaluate(() => {
    while (window.foliEdit.editor.commands.undo());
  });
  await expect.poll(async () => (await table()).columns).toEqual(before.columns);
});

test("a fitted table's column border moves as it is dragged", async ({ page }) => {
  const words = figures(2, 4, () => "abc def");
  words.attrs.grid = [4000, 4000, 4000, 4000];
  for (const row of words.content)
    for (const cell of row.content) cell.attrs.width = { value: 4000, type: "dxa" };
  await openFigures(page, [words, { type: "paragraph" }]);
  const columns = async () =>
    (await drawn(page, "section.foli-page")).find((t) => t.columns.length === 4)
      ?.columns as number[];
  const before = await columns();
  const box = await page.locator("#editor tr[data-foli-row='0'] td").nth(1).boundingBox();
  if (!box) throw new Error("no cell");
  await page.mouse.move(box.x + box.width, box.y + box.height / 2);
  await page.mouse.down();
  await page.mouse.move(box.x + box.width + 40, box.y + box.height / 2, { steps: 4 });
  await page.mouse.up();
  const moved = [0, 40, -40, 0];
  await expect
    .poll(async () =>
      Math.max(
        ...(await columns()).map((w, i) =>
          Math.abs(w - (before[i] as number) - (moved[i] as number)),
        ),
      ),
    )
    .toBeLessThan(3);
});

test("a fixed table is as wide as it asks for, its columns in their shares", async ({ page }) => {
  const fixed = {
    ...figures(2, 2, () => "a"),
    attrs: { layout: "fixed", width: { value: 5000, type: "dxa" }, grid: [2000, 6000] },
  };
  await openFigures(page, [fixed, { type: "paragraph" }]);
  const table = (await drawn(page, "section.foli-page")).find((t) => t.columns.length === 2);
  expect(table?.columns.map((w) => Math.round(w))).toEqual([83, 250]);
});
