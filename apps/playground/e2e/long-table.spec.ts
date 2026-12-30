/**
 * A key in a long table draws again only the row it is in, and what follows from it: the pages must
 * come out as when the whole table is drawn and measured again, whatever was edited.
 */
import { expect, type Page, test } from "@playwright/test";
import { loadTestFont, routeTestFont } from "./fixtures.js";

type Json = Record<string, unknown>;
const WORDS = "the quick brown fox jumps over the lazy dog while seven wizards box ";
const p = (text: string, run: Json[] = []) => ({
  type: "paragraph",
  ...(text ? { content: [{ type: "text", text, ...(run.length ? { marks: run } : {}) }] } : {}),
});
const cell = (text: string, attrs: Json = {}, ...more: Json[]) => ({
  type: "tableCell",
  attrs,
  content: [p(text), ...more],
});
const line = (size: number) => ({ style: "single", size, color: "auto" });

/**
 * 90 rows: a header row repeated, bands, borders of two widths, a category merged down over three rows
 * every twelve, long rows cut across pages, a row that may not split, one inserted as a change.
 */
function table(layout: "fixed" | null) {
  const rows = Array.from({ length: 90 }, (_, r) => {
    const merge = r % 12 === 5 ? "restart" : r % 12 === 6 || r % 12 === 7 ? "continue" : null;
    const thick = r % 10 === 4 ? { borders: { bottom: line(36), top: line(24) } } : {};
    return {
      type: "tableRow",
      attrs: {
        ...(r ? {} : { header: true }),
        ...(r % 9 === 2 ? { cantSplit: true } : {}),
        ...(r % 20 === 3 ? { height: { value: 700, rule: "atLeast" } } : {}),
        ...(r === 13
          ? { revision: { insertion: { id: 9, author: "Ana", date: "2026-01-01T00:00:00Z" } } }
          : {}),
      },
      content: [
        cell(merge === "continue" ? "" : `Row ${r}`, { ...thick, ...(merge && { vMerge: merge }) }),
        cell(WORDS.repeat(r % 7 === 3 ? 6 : 1), thick, ...(r % 11 === 1 ? [p("second")] : [])),
        cell(`${r * 37}`, { ...thick, verticalAlign: "center" }),
      ],
    };
  });
  return {
    type: "table",
    attrs: { grid: [1500, 5000, 2000], style: "Banded", look: { firstRow: true }, layout },
    content: rows,
  };
}

/** Rows of a line each, with what `cells` gives of a row's three cells. */
const lines = (n: number, cells: (r: number) => Json[] = () => [], attrs: Json = {}) => ({
  type: "table",
  attrs: { grid: [1500, 5000, 2000], style: "Banded", layout: "fixed", ...attrs },
  content: Array.from({ length: n }, (_, r) => ({
    type: "tableRow",
    content: [`Row ${r}`, "text", `${r}`].map((text, c) => cell(text, cells(r)[c])),
  })),
});

const font = { type: "font", attrs: { ascii: "Foli Test", hAnsi: "Foli Test" } };
const document_ = (long: Json) => ({
  schemaVersion: 4,
  section: {
    pageSize: { width: 11906, height: 16838 },
    margins: { top: 1440, right: 1440, bottom: 1440, left: 1440, header: 708, footer: 708 },
  },
  defaults: {},
  styles: [
    { id: "Normal", type: "paragraph", isDefault: true, run: [font] },
    {
      id: "Banded",
      type: "table",
      table: {
        borders: Object.fromEntries(
          ["top", "bottom", "left", "right", "insideH", "insideV"].map((side) => [side, line(4)]),
        ),
      },
      conditions: [
        { type: "firstRow", cell: { shading: { pattern: "clear", fill: "336699" } } },
        { type: "band1Horz", cell: { shading: { pattern: "clear", fill: "DDEEFF" } } },
      ],
    },
  ],
  numbering: { abstracts: [], instances: [] },
  comments: [],
  content: { type: "doc", content: [p("Above"), long, p("Below")] },
});

async function open(page: Page, long: Json): Promise<void> {
  await routeTestFont(page);
  await page.goto("/edit.html?toolbar");
  await page.waitForFunction(() => "foliEdit" in window);
  await loadTestFont(page);
  await page.evaluate((json) => window.foliEdit.load(json as never), document_(long));
  await page.waitForFunction(() => document.querySelectorAll("section.foli-page").length > 1);
  await page.waitForTimeout(300);
}

/** Puts the caret in cell `c` of row `r`, at its text's start or end, on whatever page it is. */
const caret = (page: Page, r: number, c: number, end = true) =>
  page.evaluate(
    ([r, c, end]) => {
      const { editor, view } = window.foliEdit;
      const { doc } = editor.state;
      let at = doc.child(0).nodeSize + 1;
      const rows = doc.child(1);
      for (let i = 0; i < r; i++) at += rows.child(i).nodeSize;
      at++;
      for (let i = 0; i < c; i++) at += rows.child(r).child(i).nodeSize;
      const first = rows.child(r).child(c).child(0);
      const pos = at + 2 + (end ? first.content.size : 0);
      const point = view.domFromPos(pos);
      const element = point.node instanceof Element ? point.node : point.node.parentElement;
      element?.scrollIntoView({ block: "center" });
      element?.closest<HTMLElement>("[contenteditable=true]")?.focus({ preventScroll: true });
      document.getSelection()?.collapse(point.node, point.offset);
    },
    [r, c, end] as const,
  );

/** What each page shows of the table: its rows as drawn (a sum of their HTML), and how tall. */
const drawn = (page: Page) =>
  page.evaluate(() => {
    const sum = (text: string) => {
      let n = 0;
      for (let i = 0; i < text.length; i++) n = (n * 31 + text.charCodeAt(i)) | 0;
      return n;
    };
    return [...document.querySelectorAll("section.foli-page")].map((section) =>
      [...section.querySelectorAll(":scope > [data-foli-frame=table]")].map((part) => ({
        children: part.children.length,
        columns: [...part.querySelectorAll("col")].map((col) =>
          // (Kept in whole twips: at a zoom one may round to the next.)
          Math.round(Number.parseFloat((col as HTMLElement).style.width)),
        ),
        rows: [...part.querySelectorAll("tr")].map((tr) => {
          const height = Math.round(tr.getBoundingClientRect().height * 4) / 4;
          const html = tr.outerHTML.replace(/ class="[^"]*"/g, "");
          return `${tr.dataset.foliRow}: ${height} ${[...tr.cells].map((td) => td.textContent?.length)} ${sum(html)}`;
        }),
      })),
    );
  });

/** Its rows' heights and where its blocks start in them, as the pages were made by (layout px). */
const measured = (page: Page) =>
  page.evaluate(() => {
    const view = window.foliEdit.view as unknown as Inner;
    const node = view.state.doc.child(1);
    const { rows, tops } = view.measures.get(node)?.table ?? { rows: [], tops: new Map() };
    return {
      rows: rows.map(({ top, bottom }) => bottom - top),
      tops: [...tops.values()].map((top) => top ?? -1),
    };
  });

interface Inner {
  state: { doc: { child(i: number): object } };
  measures: WeakMap<
    object,
    { table?: { rows: { top: number; bottom: number }[]; tops: Map<number, number | null> } }
  >;
  invalidateLayout(): void;
  render(): void;
  writeSelection(force: boolean): void;
}

/** Marks the rows drawn now; `kept` counts those still there. */
const mark = (page: Page) =>
  page.evaluate(() => {
    for (const tr of document.querySelectorAll("[data-foli-row]")) (tr as never as Json).was = true;
  });
const kept = (page: Page) =>
  page.evaluate(() => {
    const rows = [...document.querySelectorAll("[data-foli-row]")];
    return { all: rows.length, kept: rows.filter((tr) => (tr as never as Json).was).length };
  });

/** Checks the pages, and what they were made by, are those of the table drawn whole again. */
async function same(page: Page, name: string) {
  const now = { drawn: await drawn(page), measured: await measured(page) };
  await page.evaluate(() => {
    const view = window.foliEdit.view as unknown as Inner;
    view.invalidateLayout();
    view.render();
    view.writeSelection(true);
  });
  const whole = await measured(page);
  const off = (is: number[], was: number[]) =>
    is.flatMap((n, i) =>
      Math.abs(n - (was[i] ?? 0)) > 0.3
        ? [`${i}: ${n.toFixed(1)}, whole ${was[i]?.toFixed(1)}`]
        : [],
    );
  expect(now.measured.rows.length, name).toBe(whole.rows.length);
  expect(off(now.measured.rows, whole.rows), `${name}: row heights`).toEqual([]);
  expect(off(now.measured.tops, whole.tops), `${name}: blocks`).toEqual([]);
  expect(now.drawn, name).toEqual(await drawn(page));
}

/** Does `edit`, then checks as `same` does, and how many rows were drawn again. */
async function check(page: Page, name: string, most: number, edit: () => Promise<unknown>) {
  await mark(page);
  await edit();
  const rows = await kept(page);
  // (At rest: a block drawn at another height than measured would flow the pages once more.)
  await page.evaluate(() => new Promise((r) => requestAnimationFrame(() => setTimeout(r, 50))));
  expect(await kept(page), `${name}: drawn once`).toEqual(rows);
  await same(page, name);
  expect(rows.all - rows.kept, `${name}: rows drawn again`).toBeLessThanOrEqual(most);
}

/** One transaction: gives the first cell of rows, or all of them, other attributes. */
const format = (page: Page, rows: Record<number, Json>, all = false) =>
  page.evaluate(
    ([rows, all]) => {
      const { editor } = window.foliEdit;
      const { doc, tr } = editor.state;
      let at = doc.child(0).nodeSize + 1;
      doc.child(1).forEach((row, _offset, r) => {
        const attrs = rows[r];
        let pos = at + 1;
        row.forEach((cell, _at, c) => {
          if (attrs && (all || !c)) tr.setNodeMarkup(pos, cell.type, { ...cell.attrs, ...attrs });
          pos += cell.nodeSize;
        });
        at += row.nodeSize;
      });
      editor.dispatch(tr);
    },
    [rows, all] as const,
  );

/** Rows drawn again: the one edited, those merged with it, and those cut elsewhere by the pages. */
const FEW = 10;
const ALL = 200;

for (const layout of ["fixed", null] as const)
  test(`a long ${layout ?? "autofit"} table edited is as if drawn whole again`, async ({
    page,
  }) => {
    test.setTimeout(90_000);
    await open(page, table(layout));
    const type = (text: string) => () => page.keyboard.type(text);
    await caret(page, 9, 1);
    await check(page, "a letter", 1, type("x"));
    await check(page, "a line more", FEW, type(` ${WORDS}`));
    await caret(page, 6 + 12, 2);
    await check(page, "in a merged group", FEW, type("7"));
    await caret(page, 0, 0);
    // Its copies on the later pages too.
    await check(page, "in the header row", 12, type("s"));
    await caret(page, 9, 1);
    for (let i = 0; i < 12; i++)
      await check(page, `Enter ${i}`, 12, () => page.keyboard.press("Enter"));
    const cut = await page.evaluate(() => {
      const rows = [...document.querySelectorAll("tr:not([data-foli-repeated])")];
      const at = rows.map((tr) => Number((tr as HTMLElement).dataset.foliRow));
      return at.find((r, i) => at.indexOf(r) !== i) ?? -1;
    });
    // There is a row cut across two pages.
    expect(cut).toBeGreaterThan(0);
    await caret(page, cut, 1, false);
    await check(page, "at the start of a cut row", FEW, type("y"));
    await caret(page, cut, 1);
    await check(page, "at the end of a cut row", FEW, type("z"));
    for (let i = 0; i < 4; i++)
      await check(page, `undo ${i}`, 20, () => page.keyboard.press("ControlOrMeta+z"));
    await caret(page, 30, 1);
    await page.keyboard.press("Shift+Home");
    await check(page, "bold", FEW, () => page.keyboard.press("ControlOrMeta+b"));
    // Wider than its column: an autofit table's columns all move.
    await caret(page, 40, 2);
    await check(page, "a long word", layout ? FEW : ALL, type("9".repeat(30)));
    await check(page, "after it", layout ? FEW : ALL, type("9"));
    await page.keyboard.press("Shift+Home");
    await page.keyboard.press("Backspace");
    await check(page, "in the empty cell", FEW, type("5"));
    // The cell itself, its text as it was; its borders are its neighbours' too.
    const own = (attrs: Json) => () =>
      page.evaluate((attrs) => {
        const { editor } = window.foliEdit;
        const { selection, tr } = editor.state;
        const cell = selection.$from.node(3);
        const at = selection.$from.before(3);
        editor.dispatch(tr.setNodeMarkup(at, cell.type, { ...cell.attrs, ...attrs }));
      }, attrs);
    const shading = { pattern: "clear", fill: "FFFF00" };
    await check(page, "a cell shaded", FEW, own({ shading }));
    const borders = { top: line(48), bottom: line(48) };
    await check(page, "a cell with thick borders", FEW, own({ borders }));
    await check(page, "typed in it", FEW, type("b"));
    await check(page, "its borders gone", FEW, own({ borders: null }));
    await caret(page, 89, 2);
    await check(page, "a row more", ALL, () => page.keyboard.press("Tab"));
    await check(page, "in the new row", FEW, type("n"));
    // Above the table: its rows only change pages.
    await page.evaluate(() => {
      const { editor } = window.foliEdit;
      editor.dispatch(editor.state.tr.insertText(` ${"above ".repeat(60)}`, 6));
    });
    await caret(page, 50, 0);
    await check(page, "after a paragraph above it grew", FEW, type("w"));
    await check(page, "a paragraph more above it", FEW, () =>
      page.evaluate(() => {
        const { editor } = window.foliEdit;
        editor.dispatch(editor.state.tr.split(20));
      }),
    );
    expect(await page.evaluate(() => window.foliEdit.validate())).toBe(true);
  });

const thick = { borders: { bottom: line(48) } };
const both = { borders: { top: line(48), bottom: line(48) } };
const MERGE = { 20: "restart", 21: "continue", 22: "continue", 23: "continue" };
/** Merges whose first cell has a thick bottom border, drawn where the merge ends; a thick row. */
const bordered = () =>
  lines(80, (r) => {
    if (r === 10 || r === 14) return [{ ...thick, vMerge: "restart" }];
    if (r === 11 || r === 12 || r === 15 || r === 16) return [{ vMerge: "continue" }];
    return r === 41 ? [both, both, both] : [];
  });
const merge = (page: Page) =>
  format(
    page,
    Object.fromEntries(Object.entries(MERGE).map(([r, vMerge]) => [Number(r), { vMerge }])),
  );
const undo = (page: Page) => page.keyboard.press("ControlOrMeta+z");

test("a row under a merge has the border of the merge's first cell in it", async ({ page }) => {
  await open(page, bordered());
  await caret(page, 13, 0);
  await check(page, "a key between two merges", 1, () => page.keyboard.type("x"));
});

test("a thick border that goes to another row leaves the rows next to it", async ({ page }) => {
  await open(page, bordered());
  await caret(page, 45, 0);
  await check(page, "to row 49", 8, () => format(page, { 41: { borders: null }, 49: both }, true));
  await check(page, "undo", 8, () => undo(page));
});

test("a row left out of a merge has its own height again", async ({ page }) => {
  await open(page, bordered());
  await merge(page);
  await caret(page, 20, 0);
  await check(page, "lines in a merge", 8, () => page.keyboard.type(" one two three".repeat(3)));
  for (const r of [23, 22, 21])
    await check(page, `row ${r} out of it`, 8, () => format(page, { [r]: { vMerge: null } }));
});

test("many edits in a long table come to it drawn whole", async ({ page }) => {
  test.setTimeout(60_000);
  await open(page, bordered());
  // Compared once, at the end: an error in a row would stay, and add to the next one's.
  await merge(page);
  for (const r of [24, 19, 13, 17, 9, 42, 40, 20]) {
    await caret(page, r, 0);
    await page.keyboard.type("y");
  }
  await format(page, { 30: both, 55: both, 56: thick });
  await format(page, { 23: { vMerge: null }, 12: { vMerge: null }, 60: both }, true);
  await caret(page, 56, 1);
  await page.keyboard.type(WORDS.repeat(3));
  for (let i = 0; i < 3; i++) await page.keyboard.press("Enter");
  await format(page, { 55: { borders: null }, 41: { borders: null } }, true);
  for (let i = 0; i < 2; i++) await undo(page);
  await caret(page, 57, 0);
  await page.keyboard.type("z");
  await same(page, "many edits");
});

test("a long table typed in at another zoom is as if drawn whole there", async ({ page }) => {
  await open(page, lines(80, undefined, { layout: null }));
  for (const zoom of [0.5, 0.9]) {
    await page.evaluate((zoom) => window.foliEdit.zoom(zoom), zoom);
    await page.waitForTimeout(100);
    await caret(page, 9, 0);
    await check(page, `at ${zoom}`, ALL, () => page.keyboard.type("x"));
    await check(page, `at ${zoom}, once more`, 1, () => page.keyboard.type("x"));
  }
});

test("a word a pixel wider than its column widens it", async ({ page }) => {
  test.setTimeout(60_000);
  await open(page, lines(60, undefined, { layout: null }));
  await caret(page, 40, 2);
  await page.keyboard.type("9".repeat(16));
  // 18 digits need a column of about 1808 twips: at these it is a part of a pixel too narrow.
  for (const width of [1794, 1798, 1802, 1806]) {
    await page.keyboard.press("Backspace");
    await page.evaluate((width) => {
      const { editor } = window.foliEdit;
      const { doc, tr } = editor.state;
      const table = doc.child(1);
      const attrs = { ...table.attrs, grid: [1500, 5000, width] };
      editor.dispatch(tr.setNodeMarkup(doc.child(0).nodeSize, table.type, attrs));
    }, width);
    await check(page, `a column of ${width}`, ALL, () => page.keyboard.type("9"));
  }
});

test("a long table's gridlines are drawn again with its rows", async ({ page }) => {
  await open(page, lines(60, undefined, { style: null }));
  await page.evaluate(async () => {
    const { toggleGridlines } = (await import(
      "/@id/@folijs/core" as string
    )) as typeof import("@folijs/core");
    window.foliEdit.editor.run(toggleGridlines);
  });
  /** The edges marked in each row's middle cell, by page. */
  const bare = () =>
    page.evaluate(() =>
      [...document.querySelectorAll("section.foli-page")].map((section) =>
        [...section.querySelectorAll<HTMLElement>("tr[data-foli-row]")].map(
          (tr) => `${tr.dataset.foliRow} ${tr.children[1]?.getAttribute("data-foli-bare")}`,
        ),
      ),
    );
  /** Each page's rows have a line above and beside them, its last row one below too. */
  const ruled = async (name: string) => {
    const pages = await bare();
    expect(pages.filter((rows) => rows.length).length, name).toBe(2);
    for (const rows of pages)
      rows.forEach((row, i) => {
        const last = i === rows.length - 1;
        expect(row, name).toBe(`${row.split(" ")[0]} top left${last ? " bottom" : ""}`);
      });
    return pages[0]?.length;
  };
  const first = await ruled("at first");
  await caret(page, 9, 0);
  await mark(page);
  await page.keyboard.type("x");
  await ruled("a key");
  expect((await kept(page)).kept).toBeGreaterThan(55);
  await caret(page, 3, 1);
  await page.keyboard.type(WORDS.repeat(4));
  expect(await ruled("a row grew")).toBeLessThan(first ?? 0);
  for (let i = 0; i < 4; i++) await page.keyboard.press("ControlOrMeta+z");
  await ruled("undone");
});

test("a composition in a long table keeps its text node, and its table after it", async ({
  page,
  browserName,
}) => {
  test.skip(browserName !== "chromium", "compositions are driven over CDP");
  await open(page, table(null));
  await caret(page, 9, 1);
  await page.keyboard.type("x");
  const cdp = await page.context().newCDPSession(page);
  const compose = (text: string) =>
    cdp.send("Input.imeSetComposition", {
      text,
      selectionStart: text.length,
      selectionEnd: text.length,
    });
  const node = () =>
    page.evaluate(() => {
      const was = window as never as { composed?: Node | null };
      const now = document.getSelection()?.anchorNode ?? null;
      const same = was.composed === now && !!now?.isConnected;
      was.composed = now;
      return same;
    });
  await compose("に");
  await node();
  await compose("にほ");
  expect(await node()).toBe(true);
  await compose("にほん");
  expect(await node()).toBe(true);
  await check(page, "composed", 1, () => cdp.send("Input.insertText", { text: "日本" }));
  await expect(page.locator("tr[data-foli-row='9']").first()).toContainText("日本");
});

test("what the browser or an extension put in a kept row goes with the next key", async ({
  page,
  browserName,
}) => {
  test.skip(browserName !== "chromium", "compositions are driven over CDP");
  await open(page, lines(80));
  await page.evaluate(() => {
    const stray = document.createElement("div");
    stray.textContent = "stray";
    document.querySelector("tr[data-foli-row='30'] td")?.append(stray);
  });
  await caret(page, 5, 0);
  await page.keyboard.type("x");
  await expect(page.getByText("stray")).toHaveCount(0);
  const cdp = await page.context().newCDPSession(page);
  for (const text of ["日", "本"]) {
    await cdp.send("Input.imeSetComposition", { text, selectionStart: 1, selectionEnd: 1 });
    await cdp.send("Input.insertText", { text });
  }
  await expect(page.locator("tr[data-foli-row='5'] td").first()).toHaveText("Row 5x日本");
});
