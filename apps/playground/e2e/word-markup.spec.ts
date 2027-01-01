/**
 * Show Markup, its balloons and the Reviewing Pane (Phase 56) on the editing page with the ribbon:
 * where balloons stand, at which zooms and pages, that they move no page break and do not print;
 * the pane from the keyboard and under axe; a narrow window and right to left.
 */
import AxeBuilder from "@axe-core/playwright";
import { expect, type Page, test } from "@playwright/test";

type Json = Record<string, unknown>;
const editor = (page: Page) => page.getByRole("textbox", { name: "Document" });
const pane = (page: Page) => page.getByRole("region", { name: "Reviewing Pane" });
const balloons = (page: Page) => page.locator(".foli-balloons > div");

const by = (id: number, author: string) => ({ id, author, date: "2026-01-02T10:00:00Z" });
const text = (value: string, type?: string, id = 0, author = "Ana"): Json => ({
  type: "text",
  text: value,
  ...(type === "formatChange"
    ? { marks: [{ type: "bold" }, { type, attrs: { ...by(id, author), previous: [] } }] }
    : type
      ? { marks: [{ type, attrs: by(id, author) }] }
      : {}),
});
const p = (...content: Json[]): Json => ({ type: "paragraph", content });

const documentOf = (content: Json[]): Json => ({
  schemaVersion: 20,
  settings: {},
  section: {
    pageSize: { width: 11906, height: 16838 },
    margins: { top: 1440, right: 1440, bottom: 1440, left: 1440 },
    headers: { default: "h1" },
  },
  defaults: {},
  styles: [{ id: "Normal", type: "paragraph", name: "Normal", isDefault: true }],
  numbering: { abstracts: [], instances: [] },
  comments: [],
  content: { type: "doc", content },
  stories: {
    h1: { kind: "header", content: { type: "doc", content: [p(text("Top", "insertion", 900))] } },
  },
});
const SHORT = documentOf([
  p(text("Kept "), text("gone", "deletion", 1), text(" and "), text("new", "insertion", 2)),
  p(text("Then "), text("bold", "formatChange", 3, "Bo"), text(" text")),
  p(text("Last "), text("out", "deletion", 4, "Bo")),
  p(text("End")),
]);

async function open(page: Page, document: Json): Promise<void> {
  await page.goto("/edit.html?ribbon");
  await page.waitForFunction(() => "foliEdit" in window);
  await page.evaluate((doc) => window.foliEdit.load(doc as never), document);
  await editor(page).focus();
}
async function review(page: Page, name: string): Promise<void> {
  await page.getByRole("tab", { name: "Review" }).click();
  const button = page.getByRole("button", { name, exact: true });
  // In a narrow window its group is a button that opens it, or under More.
  for (const opener of ["Markup", "More"]) {
    const there = page.getByRole("button", { name: opener, exact: true });
    if (!(await button.isVisible()) && (await there.isVisible())) await there.click();
  }
  await button.click();
}
async function markup(page: Page, name: string | RegExp): Promise<void> {
  await review(page, "Show Markup");
  await page.getByRole("menuitemcheckbox", { name }).click();
}
const pages = (page: Page) =>
  editor(page)
    .locator(".foli-page")
    .evaluateAll((all) => all.map((element) => (element as HTMLElement).innerText.length));

test("balloons stand beside the page, where their changes are", async ({ page }) => {
  await page.setViewportSize({ width: 1400, height: 900 });
  await open(page, SHORT);
  await markup(page, "Show revisions in balloons");
  await expect(balloons(page)).toHaveText(["Deleted: gone", /^Formatted: bold$/i, "Deleted: out"]);
  await expect(editor(page).getByText("gone")).toBeHidden();
  const sheet = await editor(page).locator(".foli-page").first().boundingBox();
  for (const balloon of await balloons(page).all())
    expect((await balloon.boundingBox())?.x).toBeGreaterThan((sheet?.x ?? 0) + (sheet?.width ?? 0));
  // A press goes to the change; typing there goes beside the deleted text.
  const box = await balloons(page).first().boundingBox();
  await page.mouse.click((box?.x ?? 0) + 20, (box?.y ?? 0) + 8);
  await page.keyboard.type("X");
  expect(await page.evaluate(() => window.foliEdit.editor.state.doc.textContent)).toMatch(
    /^Kept (X)?gone(X)? and newThen/,
  );
  // Printed, by the browser's own command too: what was in a balloon is in the line.
  await page.evaluate(() => window.dispatchEvent(new Event("beforeprint")));
  await page.emulateMedia({ media: "print" });
  await expect(balloons(page)).toHaveCount(0);
  await expect(editor(page).getByText("gone")).toBeVisible();
  await page.emulateMedia({ media: "screen" });
  await page.evaluate(() => window.dispatchEvent(new Event("afterprint")));
  await expect(balloons(page)).toHaveCount(3);
  await expect(editor(page).getByText("gone")).toBeHidden();
  await markup(page, "Show all revisions inline");
  await expect(balloons(page)).toHaveCount(0);
  await expect(editor(page).getByText("gone")).toBeVisible();
});

test("many and long balloons stay on their page, at any zoom, and move no page break", async ({
  page,
}) => {
  await page.setViewportSize({ width: 1400, height: 900 });
  const long = "a long formatted line that takes its room ".repeat(6);
  await open(
    page,
    documentOf(
      Array.from({ length: 60 }, (_, i) =>
        p(text(`Line ${i} `), text(i % 9 ? "word" : long, "formatChange", i + 1)),
      ).concat(p(text("End"))),
    ),
  );
  const before = await pages(page);
  await markup(page, "Show only formatting in balloons");
  await expect(balloons(page).first()).toBeVisible();
  expect(await pages(page)).toEqual(before);
  for (const zoom of [0.5, 1, 1.5]) {
    await page.evaluate((value) => window.foliEdit.zoom(value), zoom);
    await expect
      .poll(async () => {
        const boxes = await balloons(page).evaluateAll((all) =>
          all.map((element) => element.getBoundingClientRect().toJSON()),
        );
        const feet = await editor(page)
          .locator(".foli-page")
          .evaluateAll((all) => all.map((element) => element.getBoundingClientRect().bottom));
        return (
          boxes.length > 0 &&
          boxes.every((box, i) => {
            const next = boxes[i + 1];
            return (
              (!next || next.top >= box.bottom - 1 || next.top < box.top) &&
              feet.some((foot) => box.bottom <= foot + 30 * zoom)
            );
          })
        );
      })
      .toBe(true);
  }
});

test("the Reviewing Pane works from the keyboard and under axe", async ({ page }) => {
  await open(page, SHORT);
  await review(page, "Reviewing Pane");
  const list = pane(page).getByRole("listbox", { name: "Changes" });
  await expect(list.getByRole("option")).toHaveCount(5);
  const results = await new AxeBuilder({ page }).include(".foli-reviewing").analyze();
  expect(results.violations).toEqual([]);
  await list.focus();
  await page.keyboard.press("ArrowDown");
  await page.keyboard.press("Enter");
  await expect(list).toBeFocused();
  const chosen = () =>
    page.evaluate(() => {
      const { doc, selection } = window.foliEdit.editor.state;
      return doc.textBetween(selection.from, selection.to);
    });
  expect(await chosen()).toBe("new");
  await page.keyboard.press("Shift+Tab");
  const reject = pane(page).getByRole("button", { name: "Reject" });
  await expect(reject).toBeFocused();
  await page.keyboard.press("Enter");
  await expect(reject).toBeFocused();
  await expect(list.getByRole("option")).toHaveCount(4);
  await expect(list.getByRole("option", { selected: true })).toContainText("Formatted: Bold");
  // The header's, last: gone to and accepted from the pane.
  await list.focus();
  await page.keyboard.press("End");
  await page.keyboard.press("Enter");
  await expect(list).toBeFocused();
  await pane(page).getByRole("button", { name: "Accept" }).press("Enter");
  await expect(list.getByRole("option")).toHaveCount(3);
  await page.keyboard.press("Escape");
  await expect(pane(page)).toHaveCount(0);
});

test("the pane and the menu fit a narrow window, right to left too", async ({ page }) => {
  await page.setViewportSize({ width: 390, height: 700 });
  for (const dir of ["ltr", "rtl"]) {
    await open(page, SHORT);
    await page.evaluate((value) => {
      document.documentElement.dir = value;
    }, dir);
    await review(page, "Show Markup");
    const menu = await page.getByRole("menu", { name: "Show Markup" }).boundingBox();
    expect(menu && menu.x >= 0 && menu.x + menu.width <= 390, `menu ${dir}`).toBe(true);
    await page.keyboard.press("Escape");
    await page.keyboard.press("Escape");
    await review(page, "Reviewing Pane");
    const accept = pane(page).getByRole("button", { name: "Accept" });
    await accept.scrollIntoViewIfNeeded();
    const box = await accept.boundingBox();
    expect(box && box.x >= 0 && box.x + box.width <= 390, `pane ${dir}`).toBe(true);
  }
});
