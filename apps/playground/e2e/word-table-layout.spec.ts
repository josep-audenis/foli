/**
 * The rest of Word's Table Layout (Phase 53): a typed list made a table, sorted and totalled from
 * the keyboard; what the pointer has over a table (a "+" between rows and columns, the table's
 * handle, Draw Table and Eraser); gridlines on the screen only; rows of different lengths.
 */
import AxeBuilder from "@axe-core/playwright";
import { expect, type Page, test } from "@playwright/test";

const MOD = "ControlOrMeta";
const editor = (page: Page) => page.getByRole("textbox", { name: "Document" });
const dialog = (page: Page, name: string) => page.getByRole("dialog", { name });

/** The body's blocks: a paragraph's text, a table's rows of cells' texts. */
const body = (page: Page) =>
  page.evaluate(() => {
    const out: (string | string[])[] = [];
    window.foliEdit.editor.state.doc.forEach((block) => {
      if (block.type.name !== "table") {
        out.push(block.textContent);
        return;
      }
      const rows: string[] = [];
      block.forEach((row) => {
        const cells: string[] = [];
        row.forEach((cell) => void cells.push(cell.textContent));
        rows.push(cells.join("|"));
      });
      out.push(rows);
    });
    return out;
  });

const p = (text = "") => ({
  type: "paragraph",
  attrs: { spacing: { after: 0 } },
  ...(text ? { content: [{ type: "text", text }] } : {}),
});
const line = { style: "single", size: 4 };
const table = (rows: string[][], borders = true) => ({
  type: "table",
  attrs: {
    grid: (rows[0] as string[]).map(() => 2000),
    ...(borders
      ? {
          borders: {
            ...{ top: line, bottom: line, left: line },
            ...{ right: line, insideH: line, insideV: line },
          },
        }
      : {}),
  },
  content: rows.map((cells) => ({
    type: "tableRow",
    content: cells.map((text) => ({ type: "tableCell", content: [p(text)] })),
  })),
});
const SQUARE = [
  ["a1", "b1"],
  ["a2", "b2"],
];

async function open(
  page: Page,
  content: unknown[],
  query = "title&keys=word",
  lang = "en-US",
): Promise<void> {
  await page.setViewportSize({ width: 1920, height: 1000 });
  await page.goto(`/edit.html?${query}`);
  await page.waitForFunction(() => "foliEdit" in window);
  await page.evaluate(
    ([blocks, value]) => {
      const { sample } = window.foliEdit;
      const run = [...(sample.defaults.run ?? []), { type: "lang", attrs: { value } }];
      window.foliEdit.load({
        ...sample,
        // The first with languages.
        schemaVersion: 15,
        defaults: { ...sample.defaults, run },
        content: { type: "doc", content: blocks },
      } as never);
    },
    [content, lang] as const,
  );
  await page.evaluate(() => document.fonts.ready);
  // The toolbar is drawn for the new document.
  await page.evaluate(
    () => new Promise((done) => requestAnimationFrame(() => requestAnimationFrame(done))),
  );
}
/** A command by its name, from the keyboard (52.1). */
async function command(page: Page, name: string): Promise<void> {
  await page.keyboard.press("Alt+q");
  await page.keyboard.type(name);
  await expect(
    page.locator(".foli-search-list").getByRole("option", { selected: true }),
  ).toContainText(name, { ignoreCase: true });
  await page.keyboard.press("Enter");
}
const axe = async (page: Page, part: string) => {
  const { violations } = await new AxeBuilder({ page }).include(part).analyze();
  expect(violations).toEqual([]);
};
const cell = (page: Page, text: string) =>
  page.locator("#editor td", { hasText: new RegExp(`^${text}$`) }).first();
const box = async (page: Page, text: string) => {
  const rect = await cell(page, text).boundingBox();
  if (!rect) throw new Error(`no cell ${text}`);
  return rect;
};
const plus = (page: Page) => page.locator("[data-foli-table-plus]");
const handle = (page: Page) => page.locator("[data-foli-table-move]");

/** The figures as each language writes them: a document's numbers are read in its text's own. */
const FIGURES = {
  "en-US": { typed: ["12.50", "9.25", "1,030.00"], total: "1,051.75", after: "1,061.75" },
  "es-ES": { typed: ["12,50", "9,25", "1.030,00"], total: "1.051,75", after: "1.061,75" },
};
for (const [lang, { typed, total, after }] of Object.entries(FIGURES))
  test(`a list typed with tabs becomes a table, is sorted by its second column and totalled, all from the keyboard (${lang})`, async ({
    page,
  }) => {
    test.slow(); // axe takes several seconds per run in Firefox
    await open(page, [p(), p()], undefined, lang);
    await editor(page).focus();
    const lines = [
      ["Item", "Price"],
      ["Pears", typed[0]],
      ["Apples", typed[1]],
      ["Quinces", typed[2]],
      ["Total", ""],
    ];
    for (const [i, [a, b]] of lines.entries()) {
      if (i) await page.keyboard.press("Enter");
      await page.keyboard.type(a as string);
      await page.keyboard.press("Tab");
      await page.keyboard.type(b as string);
    }
    await page.keyboard.press(`${MOD}+Shift+Home`);

    await command(page, "Convert text to table");
    const convert = dialog(page, "Convert Text to Table");
    await expect(convert.getByRole("spinbutton", { name: "Number of columns" })).toHaveValue("2");
    await expect(convert.getByRole("radio", { name: "Tabs" })).toBeChecked();
    await axe(page, ".foli-text-to-table-dialog");
    await page.keyboard.press("Enter");
    await expect(convert).toHaveCount(0);
    const cells = lines.map((l) => l.join("|"));
    await expect.poll(() => body(page)).toEqual([cells, ""]);

    // All but the total's row: from its first cell to the row above the last.
    await page.keyboard.press("Home");
    await page.evaluate(() => {
      let at = 0;
      window.foliEdit.editor.state.doc.descendants((node, pos) => {
        if (node.isTextblock && node.textContent === "Item") at = pos + 1;
      });
      window.foliEdit.editor.select(at);
    });
    await page.keyboard.press("Shift+ArrowDown");
    await page.keyboard.press("Shift+ArrowDown");
    await page.keyboard.press("Shift+ArrowDown");
    await command(page, "Sort");
    const sort = dialog(page, "Sort");
    await expect(sort.getByRole("radio", { name: "Header row", exact: true })).toBeChecked();
    const by = sort.getByRole("combobox", { name: "Sort by" });
    await expect(by).toBeFocused();
    await page.keyboard.type("Price");
    await expect(by.locator("option:checked")).toHaveText("Price");
    await expect(sort.getByRole("combobox", { name: "Type" }).first()).toHaveValue("number");
    await axe(page, ".foli-sort-dialog");
    // Past the type, the order and the two other keys, to "Header row".
    for (let i = 0; i < 5; i++) await page.keyboard.press("Tab");
    await expect(sort.getByRole("radio", { name: "Header row", exact: true })).toBeFocused();
    await page.keyboard.press("Enter");
    await expect(sort).toHaveCount(0);
    await expect
      .poll(() => body(page))
      .toEqual([
        ["Item|Price", `Apples|${typed[1]}`, `Pears|${typed[0]}`, `Quinces|${typed[2]}`, "Total|"],
        "",
      ]);

    // Tab from the last figure's row to the total's second cell.
    await expect(editor(page)).toBeFocused();
    await page.evaluate(() => {
      let at = 0;
      window.foliEdit.editor.state.doc.descendants((node, pos) => {
        if (node.isTextblock && node.textContent === "Total") at = pos + 1;
      });
      window.foliEdit.editor.select(at);
    });
    await page.keyboard.press("Tab");
    await command(page, "Formula");
    const formula = dialog(page, "Formula");
    await expect(formula.getByRole("textbox", { name: "Formula" })).toBeFocused();
    await expect(formula.getByRole("textbox", { name: "Formula" })).toHaveValue("=SUM(ABOVE)");
    await expect(formula.getByRole("status")).toContainText(total);
    await axe(page, ".foli-formula-dialog");
    await page.keyboard.press("Enter");
    await expect(formula).toHaveCount(0);
    await expect(page.locator(".foli-page td").last()).toContainText(total);
    expect(await page.evaluate(() => window.foliEdit.validate())).toBe(true);
    await expect(editor(page)).toBeFocused();
    // The caret beside the total, then Tab into its cell, which selects it: the same one changes.
    for (const keys of [["End"], ["Shift+Tab", "Tab"]]) {
      for (const key of keys) await page.keyboard.press(key);
      await command(page, "Formula");
      await expect(formula.getByRole("textbox", { name: "Formula" })).toHaveValue("=SUM(ABOVE)");
      await page.keyboard.press("Enter");
      await expect(formula).toHaveCount(0);
      await expect(page.locator(".foli-page td").last()).toHaveText(total);
    }

    // `FOLI_ACCEPTANCE_DOCX`: kept as a file, to update its fields in Word.
    // Saved and opened again, a figure changed, the field updated: the total follows.
    const docx = await page.evaluate(() => window.foliEdit.saveDocx());
    if (process.env.FOLI_ACCEPTANCE_DOCX) {
      const { writeFileSync } = await import("node:fs");
      writeFileSync(
        `${process.env.FOLI_ACCEPTANCE_DOCX}-${lang}.docx`,
        Buffer.from(docx, "base64"),
      );
    }
    await page.evaluate((data) => window.foliEdit.loadDocx(data), docx);
    await cell(page, typed[1] as string).click();
    await page.keyboard.press("Home");
    await page.keyboard.type("1");
    await expect(cell(page, `1${typed[1]}`)).toBeVisible();
    await page.keyboard.press(`${MOD}+a`);
    await page.keyboard.press("F9");
    await expect(page.locator(".foli-page td").last()).toContainText(after);
  });

test("a table selected moves with Alt+Shift+Down and Up, and Ctrl+Shift+Enter splits it", async ({
  page,
}) => {
  await open(page, [p("One"), table(SQUARE), p("Two"), p("End")]);
  await cell(page, "a1").click();
  await command(page, "Select Table");
  await page.keyboard.press("Alt+Shift+ArrowDown");
  await expect.poll(() => body(page)).toEqual(["One", "Two", ["a1|b1", "a2|b2"], "End"]);
  await page.keyboard.press("Alt+Shift+ArrowUp");
  await page.keyboard.press("Alt+Shift+ArrowUp");
  await expect.poll(() => body(page)).toEqual([["a1|b1", "a2|b2"], "One", "Two", "End"]);
  await cell(page, "a2").click();
  await page.keyboard.press(`${MOD}+Shift+Enter`);
  await expect.poll(() => body(page)).toEqual([["a1|b1"], "", ["a2|b2"], "One", "Two", "End"]);
});

test.describe("what the pointer has over a table (53.7)", () => {
  test("a + between rows and between columns, one undo step each; gone when the pointer leaves", async ({
    page,
  }) => {
    await open(page, [p("One"), p("Two"), table(SQUARE), p("End")]);
    await expect(plus(page)).toHaveCount(0);
    const a1 = await box(page, "a1");
    await page.mouse.move(a1.x + 40, a1.y + 8);
    await expect(handle(page)).toBeVisible();
    await expect(plus(page)).toHaveCount(0);
    await page.mouse.move(a1.x - 8, a1.y + a1.height, { steps: 4 });
    await expect(plus(page)).toBeVisible();
    await page.mouse.down();
    await page.mouse.up();
    await expect.poll(() => body(page)).toEqual(["One", "Two", ["a1|b1", "|", "a2|b2"], "End"]);
    await page.keyboard.press(`${MOD}+z`);
    await expect.poll(() => body(page)).toEqual(["One", "Two", ["a1|b1", "a2|b2"], "End"]);
    await page.mouse.move(a1.x + 40, a1.y + 8);
    await page.mouse.move(a1.x + a1.width, a1.y - 2, { steps: 4 });
    await expect(plus(page)).toBeVisible();
    await page.mouse.down();
    await page.mouse.up();
    await expect.poll(() => body(page)).toEqual(["One", "Two", ["a1||b1", "a2||b2"], "End"]);
    await page.mouse.move(a1.x + 40, a1.y + 200, { steps: 3 });
    await expect(handle(page)).toHaveCount(0);
    await expect(plus(page)).toHaveCount(0);
  });

  test("the handle selects the table, and drags it where it is let go", async ({ page }) => {
    await open(page, [p("One"), table(SQUARE), p("Two"), p("Three"), p("End")]);
    const a1 = await box(page, "a1");
    await page.mouse.move(a1.x + 40, a1.y + 8);
    await handle(page).click();
    await expect
      .poll(() => page.evaluate(() => "cells" in window.foliEdit.editor.state.selection))
      .toBe(true);
    await page.mouse.move(a1.x + 41, a1.y + 9);
    await handle(page).hover();
    await page.mouse.down();
    const three = await page.getByText("Three", { exact: true }).boundingBox();
    if (!three) throw new Error("no paragraph");
    await page.mouse.move(three.x + 20, three.y + three.height - 3, { steps: 5 });
    await expect(page.locator("[data-foli-table-place]")).toBeVisible();
    await page.mouse.up();
    await expect.poll(() => body(page)).toEqual(["One", "Two", "Three", ["a1|b1", "a2|b2"], "End"]);
    await expect(page.locator("[data-foli-table-place]")).toHaveCount(0);
  });

  test("text above and in the table is selected as before; nothing shows read-only or comment-only", async ({
    page,
  }) => {
    await open(page, [p("One"), table(SQUARE), p("End")]);
    const a1 = await box(page, "a1");
    await page.mouse.move(a1.x + 60, a1.y - 10);
    await page.mouse.down();
    await page.mouse.move(a1.x + 5, a1.y - 6, { steps: 4 });
    await page.mouse.up();
    await expect
      .poll(() =>
        page.evaluate(() => {
          const { doc, selection } = window.foliEdit.editor.state;
          return doc.textBetween(selection.from, selection.to);
        }),
      )
      .toMatch(/^O?ne$/);
    await expect(plus(page)).toHaveCount(0);
    await open(page, [p("One"), table(SQUARE), p("End")], "comment-only");
    const same = await box(page, "a1");
    await page.mouse.move(same.x + 40, same.y + 8);
    await page.mouse.move(same.x - 8, same.y + same.height, { steps: 4 });
    await expect(handle(page)).toHaveCount(0);
    await expect(plus(page)).toHaveCount(0);
  });
});

test("Draw Table and Eraser work in Web Layout, on its one sheet", async ({ page }) => {
  await open(page, [p("One"), table(SQUARE), p("Two"), p("End")]);
  await page.evaluate(() => {
    const { editor, commands } = window.foliEdit;
    editor.run(commands.setViewLayout("web"));
  });
  await expect(page.locator("#editor .foli-page")).toHaveCount(0);
  await cell(page, "a1").click();
  await page.getByRole("tab", { name: "Table Layout" }).click();
  await page.getByRole("button", { name: "Draw Table" }).click();
  const b1 = await box(page, "b1");
  await page.mouse.move(b1.x + b1.width / 2, b1.y + 3);
  await page.mouse.down();
  await page.mouse.move(b1.x + b1.width / 2 + 2, b1.y + b1.height * 2 - 3, { steps: 6 });
  await page.mouse.up();
  await expect.poll(async () => (await body(page))[1]).toEqual(["a1|b1|", "a2|b2|"]);
  await page.getByRole("button", { name: "Eraser" }).click();
  const a1 = await box(page, "a1");
  await page.mouse.click(a1.x + a1.width, a1.y + a1.height / 2);
  await expect.poll(async () => (await body(page))[1]).toEqual(["a1b1|", "a2|b2|"]);
});

test("Draw Table parts cells and draws a table, Eraser joins cells, Escape puts them down", async ({
  page,
}) => {
  await open(page, [p("One"), table(SQUARE), p("Two"), p("End")]);
  await cell(page, "a1").click();
  await page.getByRole("tab", { name: "Table Layout" }).click();
  await axe(page, ".foli-toolbar");
  const pencil = page.getByRole("button", { name: "Draw Table" });
  await pencil.click();
  await expect(pencil).toHaveAttribute("aria-pressed", "true");
  const b1 = await box(page, "b1");
  // Down through the second column.
  await page.mouse.move(b1.x + b1.width / 2, b1.y + 3);
  await page.mouse.down();
  await page.mouse.move(b1.x + b1.width / 2 + 2, b1.y + b1.height * 2 - 3, { steps: 6 });
  await page.mouse.up();
  await expect.poll(async () => (await body(page))[1]).toEqual(["a1|b1|", "a2|b2|"]);

  await page.getByRole("button", { name: "Eraser" }).click();
  await expect(pencil).toHaveAttribute("aria-pressed", "false");
  const a1 = await box(page, "a1");
  await page.mouse.click(a1.x + a1.width, a1.y + a1.height / 2);
  await expect.poll(async () => (await body(page))[1]).toEqual(["a1b1|", "a2|b2|"]);
  await page.keyboard.press("Escape");
  await expect(page.getByRole("button", { name: "Eraser" })).toHaveAttribute(
    "aria-pressed",
    "false",
  );
  // A click is a click again.
  await cell(page, "a2").click();
  expect((await body(page))[1]).toEqual(["a1b1|", "a2|b2|"]);
  expect(await page.evaluate(() => window.foliEdit.validate())).toBe(true);
});

test("gridlines show a borderless table's edges on the screen, not in print", async ({ page }) => {
  await open(page, [p("One"), table(SQUARE, false), p("End")]);
  const image = () =>
    page.evaluate(
      () => getComputedStyle(document.querySelector(".foli-page td") as Element).backgroundImage,
    );
  const before = [await box(page, "b2"), JSON.stringify(await saved(page))];
  const off = await image();
  await cell(page, "a1").click();
  await command(page, "View Gridlines");
  await expect.poll(image).toContain("repeating-linear-gradient");
  // No text moves, and the document is as it was.
  expect([await box(page, "b2"), JSON.stringify(await saved(page))]).toEqual(before);
  await page.emulateMedia({ media: "print" });
  expect(await image()).toBe(off);
  await page.emulateMedia({ media: null });
  await command(page, "View Gridlines");
  await expect.poll(image).toBe(off);
});
const saved = (page: Page) => page.evaluate(() => window.foliEdit.editor.getDocument().content);

test("cells shifted leave rows of their own length, drawn and exported so", async ({ page }) => {
  await open(page, [p("One"), table(SQUARE), p("End")]);
  await cell(page, "a1").click();
  await command(page, "Insert cells");
  await expect(dialog(page, "Insert Cells")).toBeVisible();
  await axe(page, ".foli-shift-cells-dialog");
  await dialog(page, "Insert Cells").getByRole("radio", { name: "Shift cells right" }).check();
  await page.keyboard.press("Enter");
  await expect.poll(async () => (await body(page))[1]).toEqual(["|a1|b1", "a2|b2"]);
  const rights = () =>
    page.evaluate(() =>
      [...document.querySelectorAll<HTMLTableRowElement>(".foli-page tr")].map((row) =>
        [...row.cells].map((c) => Math.round(c.getBoundingClientRect().width)),
      ),
    );
  const drawn = await rights();
  const [w = 0] = drawn[1] as number[];
  expect(drawn.map((r) => r.length)).toEqual([3, 2]);
  for (const width of drawn.flat()) expect(Math.abs(width - w)).toBeLessThanOrEqual(2);
  // Opened from its .docx it is the same.
  const docx = await page.evaluate(() => window.foliEdit.saveDocx());
  await page.evaluate((data) => window.foliEdit.loadDocx(data), docx);
  await expect.poll(rights).toEqual(drawn);
});
