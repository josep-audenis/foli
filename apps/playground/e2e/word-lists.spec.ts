/**
 * Lists as Word's (Phase 51): the menus, a number pressed, the dialogs, and the phase's
 * acceptance: a contract's clauses linked to headings, made with the mouse alone.
 */
import { writeFileSync } from "node:fs";
import AxeBuilder from "@axe-core/playwright";
import { expect, type Page, test } from "@playwright/test";

const editor = (page: Page) => page.getByRole("textbox", { name: "Document" });
const settled = (page: Page) =>
  page.evaluate(
    () => new Promise((done) => requestAnimationFrame(() => requestAnimationFrame(done))),
  );

/** An empty document, then `lines` typed: a paragraph each, no formatting. */
async function open(page: Page, lines: readonly string[]): Promise<void> {
  await page.goto("/edit.html");
  await page.waitForFunction(() => "foliEdit" in window);
  await page.evaluate(() => {
    const { sample } = window.foliEdit;
    window.foliEdit.load({
      ...sample,
      styles: [{ id: "Normal", type: "paragraph", name: "Normal", isDefault: true }],
      numbering: { abstracts: [], instances: [] },
      comments: [],
      content: { type: "doc", content: [{ type: "paragraph" }] },
    } as typeof sample);
  });
  await page.evaluate(() => document.fonts.ready);
  await editor(page).click();
  for (const [i, line] of lines.entries()) {
    if (i) await page.keyboard.press("Enter");
    await page.keyboard.type(line);
  }
  await settled(page);
}
/** The number and text of each paragraph as the page shows them. */
const shown = (page: Page) =>
  editor(page).evaluate((root) =>
    [...root.querySelectorAll<HTMLElement>("p, h1, h2, h3, h4, h5, h6")].map((block) => {
      const marker = block.querySelector("[data-foli-marker]")?.textContent ?? "";
      return `${marker.trim()} ${(block.textContent ?? "").slice(marker.length)}`.trim();
    }),
  );
const line = (page: Page, text: string) => editor(page).getByText(text, { exact: true }).first();
const list = (page: Page, name: string) =>
  page.getByRole("button", {
    name: name === "Multilevel list" ? name : `${name}, more options`,
    exact: true,
  });
/** Drags with the mouse from the start of `from` to the end of `to`. */
async function drag(page: Page, from: string, to: string): Promise<void> {
  const a = await line(page, from).boundingBox();
  const b = await line(page, to).boundingBox();
  if (!a || !b) throw new Error("no such line");
  await page.mouse.move(a.x + 1, a.y + a.height / 2);
  await page.mouse.down();
  await page.mouse.move(b.x + b.width / 2, b.y + b.height / 2, { steps: 4 });
  await page.mouse.move(b.x + b.width - 1, b.y + b.height / 2, { steps: 2 });
  await page.mouse.up();
}

/** The contract: each clause's level, its text and the number Word gives it. */
const CONTRACT = [
  [1, "Definitions", "1."],
  [2, "Terms used", "1.1"],
  [3, "The agreement", "(a)"],
  [4, "Its annexes", "(i)"],
  [4, "Its dates", "(ii)"],
  [3, "The parties", "(b)"],
  [2, "Meaning", "1.2"],
  [3, "In writing", "(a)"],
  [1, "Duration", "2."],
  [2, "Start date", "2.1"],
  [2, "End date", "2.2"],
  [3, "By notice", "(a)"],
  [1, "Payment", "3."],
] as const;

test("a contract's clauses on headings, made with the mouse alone", async ({ page }, info) => {
  await open(
    page,
    CONTRACT.map(([, text]) => text),
  );
  await drag(page, "Definitions", "Payment");
  await list(page, "Multilevel list").click();
  await page
    .getByRole("group", { name: "List library" })
    .getByRole("menuitemradio", { name: /^1\. Heading 1, 1\.1 Heading 2, \(a\)/ })
    .click();
  await expect(line(page, "Payment")).toBeVisible();
  for (const [level, text] of CONTRACT) {
    if (level === 1) continue;
    await line(page, text).click();
    await list(page, "Multilevel list").click();
    await page
      .getByRole("group", { name: "Change list level" })
      .getByRole("menuitemradio", { name: new RegExp(`^Level ${level}:`) })
      .click();
  }
  const wanted = CONTRACT.map(([, text, number]) => `${number} ${text}`);
  await expect.poll(() => shown(page)).toEqual(wanted);
  const styles = () =>
    page.evaluate(() =>
      window.foliEdit.editor.getDocument().content.content?.map((n) => n.attrs?.style),
    );
  expect(await styles()).toEqual(CONTRACT.map(([level]) => `Heading${level}`));
  expect(await page.evaluate(() => window.foliEdit.validate())).toBe(true);

  // Saved as .docx (kept beside the test's results, for a check in Word) and opened again.
  const file = await page.evaluate(async () => {
    const file = await window.foliEdit.saveDocx();
    await window.foliEdit.loadDocx(file);
    return file;
  });
  writeFileSync(info.outputPath("contract.docx"), Buffer.from(file, "base64"));
  await expect.poll(() => shown(page)).toEqual(wanted);
  expect(await styles()).toEqual(CONTRACT.map(([level]) => `Heading${level}`));
});

test("a press on a number selects its level: formatting goes to the numbers", async ({ page }) => {
  await open(page, ["First item", "Second item", "Third item"]);
  await drag(page, "First item", "Third item");
  await page.getByRole("button", { name: "Numbered list", exact: true }).click();
  await expect
    .poll(() => shown(page))
    .toEqual(["1. First item", "2. Second item", "3. Third item"]);
  const number = editor(page).locator("[data-foli-marker]").nth(1);
  const press = async (button: "left" | "right" = "left") => {
    const box = await number.boundingBox();
    if (!box) throw new Error("no number");
    await page.mouse.click(box.x + 4, box.y + box.height / 2, { button });
  };
  await press();
  await expect(editor(page).locator("[data-foli-numbers-selected]")).toHaveCount(3);
  await page.getByRole("button", { name: "Bold", exact: true }).click();
  const weights = () =>
    editor(page).evaluate((root) =>
      [...root.querySelectorAll("[data-foli-marker]")].map((e) => [
        getComputedStyle(e).fontWeight,
        getComputedStyle(e.parentElement as Element).fontWeight,
      ]),
    );
  await expect.poll(weights).toEqual([
    ["700", "400"],
    ["700", "400"],
    ["700", "400"],
  ]);
  // Still selected: the next one goes to them too.
  await expect(page.getByRole("button", { name: "Bold", exact: true })).toHaveAttribute(
    "aria-pressed",
    "true",
  );
  // A right click on it offers what the number can do.
  await press("right");
  await page.getByRole("menuitem", { name: "Restart at 1" }).click();
  await expect
    .poll(() => shown(page))
    .toEqual(["1. First item", "1. Second item", "2. Third item"]);
  // In the text again, formatting is the text's.
  await line(page, "Third item").click({ clickCount: 3 });
  await expect(editor(page).locator("[data-foli-numbers-selected]")).toHaveCount(0);
  await page.keyboard.press("Control+i");
  expect(await number.evaluate((e) => getComputedStyle(e).fontStyle)).toBe("normal");
});

test("a drag that starts on a number selects text, as anywhere", async ({ page }) => {
  await open(page, ["First item", "Second item", "Third item"]);
  await drag(page, "First item", "Third item");
  await page.getByRole("button", { name: "Numbered list", exact: true }).click();
  await expect.poll(() => shown(page)).toContain("3. Third item");
  await line(page, "Third item").click();
  const from = await editor(page).locator("[data-foli-marker]").first().boundingBox();
  const to = await line(page, "Second item").boundingBox();
  if (!from || !to) throw new Error("no item");
  await page.mouse.move(from.x + 4, from.y + from.height / 2);
  await page.mouse.down();
  await page.mouse.move(to.x + to.width / 2, to.y + to.height / 2, { steps: 4 });
  await page.mouse.move(to.x + to.width - 1, to.y + to.height / 2, { steps: 2 });
  await page.mouse.up();
  await settled(page);
  const selected = () =>
    page.evaluate(() => {
      const { doc, selection } = window.foliEdit.editor.state;
      return doc.textBetween(selection.from, selection.to, "|");
    });
  await expect.poll(selected).toBe("First item|Second item");
  await expect(editor(page).locator("[data-foli-numbers-selected]")).toHaveCount(0);
});

test("a drag from a number in a table selects the cells it goes over, forth and back", async ({
  page,
}) => {
  await open(page, ["x"]);
  await page.evaluate(() => {
    const { sample } = window.foliEdit;
    const cell = (text: string) => ({
      type: "tableCell",
      content: [
        {
          type: "paragraph",
          attrs: { numbering: { id: 1, level: 0 } },
          content: [{ type: "text", text }],
        },
      ],
    });
    const row = (r: number) => ({
      type: "tableRow",
      content: [0, 1, 2].map((c) => cell(`r${r}c${c}`)),
    });
    const levels = [{ level: 0, start: 1, format: "decimal", text: "%1." }];
    window.foliEdit.load({
      ...sample,
      styles: [{ id: "Normal", type: "paragraph", name: "Normal", isDefault: true }],
      numbering: { abstracts: [{ id: 0, levels }], instances: [{ id: 1, abstract: 0 }] },
      comments: [],
      content: {
        type: "doc",
        content: [
          { type: "table", attrs: { grid: [3000, 3000, 3000] }, content: [row(0), row(1)] },
          { type: "paragraph" },
        ],
      },
    } as unknown as typeof sample);
  });
  await settled(page);
  const cells = () =>
    page.evaluate(() => {
      const { doc, selection } = window.foliEdit.editor.state;
      return selection.ranges.map(({ from, to }) => doc.textBetween(from, to, "|"));
    });
  const over = async (text: string) => {
    const box = await line(page, text).boundingBox();
    if (!box) throw new Error("no cell");
    const end = [box.x + box.width - 1, box.y + box.height / 2] as const;
    await page.mouse.move(end[0] - 8, end[1], { steps: 4 });
    await page.mouse.move(...end, { steps: 3 });
    await settled(page);
  };
  for (const r of [0, 1]) {
    const number = editor(page)
      .locator("[data-foli-marker]")
      .nth(r * 3 + 1);
    const box = await number.boundingBox();
    if (!box) throw new Error("no number");
    await page.mouse.move(box.x + 4, box.y + box.height / 2);
    await page.mouse.down();
    await over(`r${r}c2`);
    await expect.poll(cells).toEqual([`r${r}c1`, `r${r}c2`]);
    await over(`r${r}c1`);
    await expect.poll(cells).toEqual([`r${r}c1`]);
    await over(`r${r}c0`);
    await expect.poll(cells).toEqual([`r${r}c0`, `r${r}c1`]);
    await over(`r${r}c2`);
    await page.mouse.up();
    await settled(page);
    await expect.poll(cells).toEqual([`r${r}c1`, `r${r}c2`]);
  }
});

test("a bullet and a number format defined, by keyboard too", async ({ page }) => {
  await open(page, ["First item", "Second item"]);
  await drag(page, "First item", "Second item");
  await list(page, "Bulleted list").click();
  await page.getByRole("menuitem", { name: "Define new bullet…" }).click();
  await page.getByRole("radio", { name: "★" }).check();
  await page.getByRole("button", { name: "OK", exact: true }).click();
  await expect.poll(() => shown(page)).toEqual(["★ First item", "★ Second item"]);
  // The numbers' menu by its KeyTip, then the arrows.
  await line(page, "First item").click();
  await page.keyboard.press("Control+a");
  await page.keyboard.press("Alt");
  await page.keyboard.press("h");
  await page.keyboard.press("n");
  const menu = page.getByRole("menu", { name: "Numbered list, more options" });
  await expect(menu).toBeVisible();
  await page.keyboard.press("ArrowRight");
  await page.keyboard.press("Enter");
  await expect.poll(() => shown(page)).toEqual(["1. First item", "2. Second item"]);
  await list(page, "Numbered list").click();
  await page.getByRole("menuitem", { name: "Define new number format…" }).click();
  await page.getByLabel("Number format", { exact: true }).fill("Clause [1]:");
  await page.keyboard.press("Enter");
  await expect.poll(() => shown(page)).toEqual(["Clause 1: First item", "Clause 2: Second item"]);
  expect(await page.evaluate(() => window.foliEdit.validate())).toBe(true);
});

test("no accessibility faults in the menus and dialogs, wide and narrow", async ({ page }) => {
  test.slow(); // about 22 s in WebKit alone, past the timeout under parallel load
  await open(page, ["First item"]);
  const faults = async () =>
    (await new AxeBuilder({ page }).include(".foli-ribbon").analyze()).violations.map((v) => [
      v.id,
      v.nodes.map((n) => n.html.slice(0, 160)),
    ]);
  await list(page, "Multilevel list").click();
  await page.getByRole("menuitemradio", { name: /^1 Heading 1, 1\.1 Heading 2/ }).click();
  for (const name of ["Bulleted list", "Numbered list", "Multilevel list"]) {
    await list(page, name).click();
    await expect(page.getByRole("menu")).toBeVisible();
    expect(await faults()).toEqual([]);
    // Inside the window.
    const box = await page.getByRole("menu").boundingBox();
    expect(box && box.x >= 0 && box.x + box.width <= 1280).toBe(true);
    await page.keyboard.press("Escape");
  }
  for (const [menu, entry] of [
    ["Bulleted list", "Define new bullet…"],
    ["Numbered list", "Define new number format…"],
    ["Numbered list", "Set numbering value…"],
    ["Multilevel list", "Define new multilevel list…"],
  ] as const) {
    await list(page, menu).click();
    await page.getByRole("menuitem", { name: entry }).click();
    await expect(page.getByRole("dialog")).toBeVisible();
    for (const width of [1280, 390]) {
      await page.setViewportSize({ width, height: 900 });
      await settled(page);
      expect(await faults()).toEqual([]);
    }
    await page.setViewportSize({ width: 1280, height: 720 });
    await page.getByRole("dialog").getByRole("button", { name: "Cancel" }).click();
    await settled(page);
  }
});
