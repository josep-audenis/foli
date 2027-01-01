/**
 * Themes (Phase 55, ADR-0031): from the keyboard, a document's colors change with one choice, its
 * text, table, shape and charts with it; the pages show an entry before it is chosen, and go back
 * on Escape. The saved file holds the theme. Axe on the menus and dialogs. With `FOLI_THEME_OUT`
 * set, the file is written there, to read the same colors in Word.
 */
import { readFileSync, writeFileSync } from "node:fs";
import AxeBuilder from "@axe-core/playwright";
import { expect, type Locator, type Page, test } from "@playwright/test";

/** What the page threw, by test: an entry's click may throw after it changed the document. */
const thrown: string[] = [];
test.beforeEach(({ page }) => {
  thrown.length = 0;
  page.on("pageerror", (error) => thrown.push(String(error)));
});
test.afterEach(() => expect(thrown).toEqual([]));

const CORPUS = new URL("../../../corpus/word/", import.meta.url);

async function load(page: Page, file: string): Promise<void> {
  await page.setViewportSize({ width: 1500, height: 1000 });
  await page.goto("/edit.html");
  await page.waitForFunction(() => "foliEdit" in window);
  const base64 = readFileSync(new URL(file, CORPUS)).toString("base64");
  await page.evaluate((data) => window.foliEdit.loadDocx(data), base64);
  await page.evaluate(() => document.fonts.ready);
}

/** The charts' document, with a colored text, a table in a style and a shape before them. */
async function open(page: Page): Promise<void> {
  await load(page, "14-charts-smartart.docx");
  await page.evaluate(() => {
    const { editor, commands } = window.foliEdit;
    editor.select(1, 8);
    editor.run(commands.setTextColor("#4472C4", { color: "accent1" }));
    editor.select(1);
    editor.run(commands.insertShape("rect"));
    editor.select(1);
    editor.run(commands.insertTable(2, 2));
    editor.run(commands.setTableStyle("Grid Table 4 Accent 1"));
  });
  await page.waitForFunction(
    () => document.querySelectorAll("section.foli-page [data-foli-graphic]").length >= 4,
  );
  await page.evaluate(() => document.fonts.ready);
}

/** What the pages draw in the theme's first accent: the text, the table's first row, the shape, a chart. */
const drawn = (page: Page) =>
  page.evaluate(() => {
    const hex = (css: string) =>
      (css.match(/\d+/g) ?? [])
        .slice(0, 3)
        .map((n) => Number(n).toString(16).padStart(2, "0"))
        .join("")
        .toUpperCase();
    const pages = "section.foli-page";
    const text = [...document.querySelectorAll(`${pages} span`)].find(
      (s) => !s.children.length && s.textContent === "Charts ",
    );
    const cell = document.querySelector(`${pages} td`);
    const fills = (selector: string) =>
      new Set(
        [...(document.querySelector(selector)?.querySelectorAll("rect, path") ?? [])]
          .map((el) => el.getAttribute("fill")?.slice(1).toUpperCase())
          .filter((c) => c && /^[0-9A-F]{6}$/.test(c)),
      );
    const shape = [...fills(`${pages} [data-foli-shape]`)];
    const chart = fills(`${pages} [data-foli-graphic=chart]`);
    return {
      text: text ? hex(getComputedStyle(text).color) : null,
      table: cell ? hex(getComputedStyle(cell).backgroundColor) : null,
      shape: shape[0],
      chart: ["156082", "1F6E9C", "A8502E"].find((c) => chart.has(c)),
    };
  });
const all = (color: string) => ({ text: color, table: color, shape: color, chart: color });
const OFFICE = all("156082");
const HARBOR = all("1F6E9C");

/** The tints and shades of it: the table's band and lines, the shape's outline, the heading. */
const shades = (page: Page) =>
  page.evaluate(() => {
    const css = (el: Element | null | undefined, property: string) =>
      el
        ? (getComputedStyle(el).getPropertyValue(property).match(/\d+/g) ?? [])
            .slice(0, 3)
            .map((n) => Number(n).toString(16).padStart(2, "0"))
            .join("")
            .toUpperCase()
        : null;
    const band = document.querySelectorAll("section.foli-page td")[2];
    const outline = document.querySelector("section.foli-page [data-foli-shape] [stroke^='#']");
    const heading = [...document.querySelectorAll("section.foli-page span")].find(
      (s) => !s.children.length && s.textContent === "Charts",
    );
    return {
      band: css(band, "background-color"),
      line: css(band, "border-bottom-color"),
      outline: outline?.getAttribute("stroke")?.slice(1).toUpperCase(),
      heading: css(heading, "color"),
    };
  });

const button = (page: Page, name: string) => page.getByRole("button", { name, exact: true });
const axe = async (page: Page, within: string) =>
  expect((await new AxeBuilder({ page }).include(within).analyze()).violations).toEqual([]);

test("a document's colors change with one choice, from the keyboard, and are saved", async ({
  page,
}) => {
  await open(page);
  expect(await drawn(page)).toEqual(OFFICE);
  const before = await page.evaluate(() => JSON.stringify(window.foliEdit.editor.getDocument()));

  // Design ▸ Themes by its KeyTips; the file's own theme is first, by its name.
  await page.getByRole("textbox", { name: "Document" }).focus();
  await page.keyboard.press("Alt");
  await page.keyboard.press("g");
  await page.keyboard.press("t");
  await page.keyboard.press("h");
  const menu = page.getByRole("menu");
  await expect(menu).toBeVisible();
  await expect(menu.getByRole("menuitemcheckbox").first()).toHaveAttribute("aria-checked", "true");
  await axe(page, "[role=menu]");
  await page.keyboard.press("ArrowDown");
  await expect(page.locator(":focus")).toContainText("Harbor");
  // The pages show it; the document does not have it.
  await expect.poll(() => drawn(page)).toEqual(HARBOR);
  expect(await page.evaluate(() => JSON.stringify(window.foliEdit.editor.getDocument()))).toBe(
    before,
  );
  await page.keyboard.press("Escape");
  await expect(menu).toHaveCount(0);
  await expect.poll(() => drawn(page)).toEqual(OFFICE);
  await expect(button(page, "Themes")).toBeFocused();

  await page.keyboard.press("Enter");
  await page.keyboard.press("ArrowDown");
  await page.keyboard.press("Enter");
  await expect(menu).toHaveCount(0);
  await expect.poll(() => drawn(page)).toEqual(HARBOR);

  // As Word 16 draws the file saved below (its PDF).
  expect(await shades(page)).toEqual({
    band: "C9E4F4",
    line: "5DAFDE",
    outline: "072A3F",
    heading: "175274",
  });

  // One step of undo, there and back.
  await button(page, "Themes").focus();
  await page.evaluate(() => window.foliEdit.view.focus());
  await page.keyboard.press("ControlOrMeta+z");
  await expect.poll(() => drawn(page)).toEqual(OFFICE);
  await page.keyboard.press("ControlOrMeta+y");
  await expect.poll(() => drawn(page)).toEqual(HARBOR);

  const saved = await page.evaluate(() => window.foliEdit.saveDocx());
  if (process.env.FOLI_THEME_OUT)
    writeFileSync(process.env.FOLI_THEME_OUT, Buffer.from(saved, "base64"));
  await page.evaluate((data) => window.foliEdit.loadDocx(data), saved);
  await expect.poll(() => drawn(page)).toEqual(HARBOR);
});

test("the pointer shows an entry, and leaving the menu ends it", async ({ page }) => {
  await open(page);
  await page.getByRole("tab", { name: "Design", exact: true }).click();
  await button(page, "Colors").click();
  await page.getByRole("menuitemcheckbox", { name: /^Clay/ }).hover();
  await expect.poll(() => drawn(page)).toEqual(all("A8502E"));
  await page.mouse.move(1200, 700);
  await expect.poll(() => drawn(page)).toEqual(OFFICE);
  await page.getByRole("menuitemcheckbox", { name: /^Harbor/ }).hover();
  await expect.poll(() => drawn(page)).toEqual(HARBOR);
  // A press on the document closes the menu, and what it showed with it.
  await page.mouse.click(900, 700);
  await expect(page.getByRole("menu")).toHaveCount(0);
  await expect.poll(() => drawn(page)).toEqual(OFFICE);
  // One picked with it: the caret is where it was, in the text drawn again.
  await page.evaluate(() => window.foliEdit.editor.select(1));
  await button(page, "Colors").click();
  await page.getByRole("menuitemcheckbox", { name: /^Clay/ }).click();
  await expect.poll(() => drawn(page)).toEqual(all("A8502E"));
  const at = () => page.evaluate(() => window.foliEdit.editor.state.selection.from);
  const from = await at();
  await page.keyboard.type("ab");
  expect(await at()).toBe(from + 2);
});

/** A long document, the toolbar in sight wherever it is scrolled to. */
async function openLong(page: Page): Promise<void> {
  await load(page, "08-newsletter.docx");
  await page.getByRole("tab", { name: "Design", exact: true }).click();
  await page.addStyleTag({
    content: ".foli-toolbar { position: fixed !important; top: 0; left: 0; right: 0; z-index: 99 }",
  });
}
const pages = (page: Page) => page.locator("section.foli-page").count();

test("a preview with fewer pages leaves an open footer, the focus and the menu", async ({
  page,
}) => {
  await openLong(page);
  const count = await pages(page);
  await page.evaluate((last) => window.foliEdit.editor.storyView?.edit("footer", last), count - 1);
  const footerOn = () =>
    page.evaluate(() =>
      [...document.querySelectorAll("section.foli-page")].findIndex((p) =>
        p.querySelector(".foli-story-mount"),
      ),
    );
  expect(await footerOn()).toBe(count - 1);
  await button(page, "Style Set").click();
  await expect(page.getByRole("menu").getByRole("menuitemcheckbox").first()).toBeFocused();
  await page.keyboard.press("End");
  await expect(page.getByRole("menuitemcheckbox", { name: /^Dense/ })).toBeFocused();
  await expect.poll(() => pages(page)).toBeLessThan(count);
  // The next frames would close the menu, had the footer taken the focus.
  await page.waitForTimeout(200);
  await expect(page.getByRole("menuitemcheckbox", { name: /^Dense/ })).toBeFocused();
  await page.keyboard.press("Escape");
  await expect.poll(() => pages(page)).toBe(count);
  expect(await footerOn()).toBe(count - 1);
  expect(await page.evaluate(() => window.foliEdit.editor.storyView?.open?.side)).toBe("footer");
});

test("a preview from code leaves the focus in an open header or footer", async ({ page }) => {
  for (const side of ["footer", "header"] as const) {
    await openLong(page);
    const count = await pages(page);
    await page.evaluate(([at, last]) => window.foliEdit.editor.storyView?.edit(at, last), [
      side,
      count - 1,
    ] as const);
    const focused = () =>
      page.evaluate(() => !!document.activeElement?.closest(".foli-story-mount"));
    expect(await focused()).toBe(true);
    const preview = (on: boolean) =>
      page.evaluate((shown) => {
        const { editor, commands } = window.foliEdit;
        return editor.storyView?.preview?.(shown ? commands.applyStyleSet("dense") : null);
      }, on);
    await preview(true);
    expect(await pages(page)).toBeLessThan(count);
    expect(await focused(), `${side}, shown`).toBe(true);
    await preview(false);
    expect(await pages(page)).toBe(count);
    expect(await focused(), `${side}, over`).toBe(true);
    await page.keyboard.type("Zq");
    await expect(page.locator("section.foli-page .foli-story-mount")).toContainText("Zq");
  }
});

test("the reader's place comes back where the page scrolls smoothly", async ({ page }) => {
  await openLong(page);
  // The pages in a box that scrolls.
  const top = await page.evaluate(async () => {
    const { view, editor, commands } = window.foliEdit;
    const box = document.createElement("div");
    box.style.cssText = "height: 600px; overflow: auto";
    view.host.before(box);
    box.append(view.host);
    const frame = () => new Promise((done) => setTimeout(done, 300));
    await frame();
    box.scrollTop = box.scrollHeight;
    box.style.scrollBehavior = "smooth";
    const before = box.scrollTop;
    editor.storyView?.preview?.(commands.applyStyleSet("dense"));
    await frame();
    const shown = box.scrollTop;
    editor.storyView?.preview?.(null);
    await frame();
    return { before, shown, after: box.scrollTop };
  });
  expect(top.shown).toBeLessThan(top.before);
  // Firefox keeps a part of a pixel.
  expect(Math.abs(top.after - top.before)).toBeLessThan(1);
});

test("the reader stays at their place through a preview, and as far as a choice allows", async ({
  page,
}) => {
  await openLong(page);
  const top = () => page.evaluate(() => Math.round(document.scrollingElement?.scrollTop ?? 0));
  const count = await pages(page);
  await page.evaluate(() => window.scrollTo(0, document.documentElement.scrollHeight));
  const from = await top();
  await button(page, "Style Set").click();
  await expect(page.getByRole("menu").getByRole("menuitemcheckbox").first()).toBeFocused();
  await page.keyboard.press("End");
  await expect(page.getByRole("menuitemcheckbox", { name: /^Dense/ })).toBeFocused();
  await expect.poll(() => pages(page)).toBeLessThan(count);
  expect(await top()).toBeLessThan(from);
  await page.keyboard.press("Escape");
  await expect.poll(() => pages(page)).toBe(count);
  expect(await top()).toBe(from);

  // Chosen: the first block in sight stays about where it was.
  await page.evaluate(() => {
    window.scrollTo(0, document.documentElement.scrollHeight * 0.55);
    const { editor } = window.foliEdit;
    editor.select(1);
  });
  const mark = await page.evaluate(() => {
    const seen = [...document.querySelectorAll("section.foli-page p")].find(
      (p) => p.getBoundingClientRect().top > 0 && (p.textContent ?? "").length > 20,
    );
    return { text: seen?.textContent ?? "", y: seen?.getBoundingClientRect().top ?? 0 };
  });
  await button(page, "Style Set").click();
  await page.getByRole("menuitemcheckbox", { name: /^Dense/ }).hover();
  await expect.poll(() => pages(page)).toBeLessThan(count);
  await page.getByRole("menuitemcheckbox", { name: /^Dense/ }).click();
  await expect(page.getByRole("menu")).toHaveCount(0);
  const y = await page.evaluate(
    (text) =>
      [...document.querySelectorAll("section.foli-page p")]
        .find((p) => p.textContent?.startsWith(text.slice(0, 20)))
        ?.getBoundingClientRect().top ?? Number.NaN,
    mark.text,
  );
  expect(Math.abs(y - mark.y)).toBeLessThan(150);
});

test("the menus stay inside a narrow window", async ({ page }) => {
  await open(page);
  await page.setViewportSize({ width: 390, height: 700 });
  await page.getByRole("tab", { name: "Design", exact: true }).click();
  for (const name of ["Themes", "Style Set", "Colors", "Fonts", "Paragraph Spacing"]) {
    if (!(await button(page, name).isVisible())) continue;
    await button(page, name).click();
    const box = await page.getByRole("menu").boundingBox();
    expect(box?.x, name).toBeGreaterThanOrEqual(0);
    expect((box?.x ?? 0) + (box?.width ?? 0), name).toBeLessThanOrEqual(390);
    await page.keyboard.press("Escape");
  }
});

test("Page Color's menu stays inside a narrow window, right to left too", async ({ page }) => {
  await open(page);
  await page.setViewportSize({ width: 390, height: 700 });
  await page.getByRole("tab", { name: "Design", exact: true }).click();
  for (const dir of ["ltr", "rtl"]) {
    await page.evaluate((value) => {
      document.documentElement.dir = value;
    }, dir);
    await button(page, "Page color").click();
    const box = await page.getByRole("menu").boundingBox();
    expect(box?.x, dir).toBeGreaterThanOrEqual(0);
    expect((box?.x ?? 0) + (box?.width ?? 0), dir).toBeLessThanOrEqual(390);
    await page.keyboard.press("Escape");
  }
});

test("Home's groups and their menus stay inside a narrow window, right to left too", async ({
  page,
}) => {
  await open(page);
  await page.setViewportSize({ width: 390, height: 700 });
  await page.getByRole("tab", { name: "Home", exact: true }).click();
  const groups = page.locator(".foli-toolbar-collapse");
  const panel = page.locator(".foli-toolbar-collapsed-panel:not([hidden])");
  await expect(groups.filter({ hasText: "Paragraph" })).toBeVisible();
  /** Those of `boxes` past the window's edges, by name. */
  const outside = (boxes: Locator) =>
    boxes.evaluateAll((all) =>
      all.flatMap((element) => {
        const { left, right, width } = element.getBoundingClientRect();
        const out = width > 0 && (left < 0 || right > document.documentElement.clientWidth);
        return out
          ? [`${element.getAttribute("aria-label") ?? element.textContent} ${left} to ${right}`]
          : [];
      }),
    );
  for (const dir of ["ltr", "rtl"]) {
    await page.evaluate((value) => {
      document.documentElement.dir = value;
    }, dir);
    const out: string[] = [];
    let menus = 0;
    for (const group of await groups.all()) {
      await group.click();
      out.push(...(await outside(panel.getByRole("button"))));
      for (const arrow of await panel.locator("button[aria-haspopup=menu]:enabled").all()) {
        // By script: a button outside the window takes no click.
        await arrow.evaluate((element: HTMLElement) => element.click());
        await expect(page.getByRole("menu")).toBeVisible();
        out.push(...(await outside(page.getByRole("menu"))));
        menus++;
        await page.keyboard.press("Escape");
        await expect(page.getByRole("menu")).toHaveCount(0);
      }
      await group.click();
      await expect(panel).toHaveCount(0);
    }
    expect(out, dir).toEqual([]);
    expect(menus, dir).toBeGreaterThanOrEqual(8);
  }
});

test("Shapes' menu stays inside a narrow window, right to left too", async ({ page }) => {
  await open(page);
  // Selected, for Shape Format.
  await page.evaluate(() => {
    const { editor, commands } = window.foliEdit;
    editor.select(1);
    editor.run(commands.insertShape("rect"));
  });
  await page.setViewportSize({ width: 390, height: 700 });
  for (const dir of ["ltr", "rtl"]) {
    await page.evaluate((value) => {
      document.documentElement.dir = value;
    }, dir);
    for (const tab of ["Insert", "Shape Format"]) {
      await page.getByRole("tab", { name: tab, exact: true }).click();
      if (tab === "Insert") await button(page, "Illustrations").click();
      await button(page, "Shapes").click();
      const box = await page.getByRole("menu").boundingBox();
      expect.soft(box?.x, `${tab} ${dir}`).toBeGreaterThanOrEqual(0);
      expect.soft((box?.x ?? 0) + (box?.width ?? 0), `${tab} ${dir}`).toBeLessThanOrEqual(390);
      await page.keyboard.press("Escape");
      await expect(page.getByRole("menu")).toHaveCount(0);
    }
  }
});

test("colors and fonts of one's own, a style set, spacing and a default; axe", async ({ page }) => {
  await open(page);
  await page.getByRole("tab", { name: "Design", exact: true }).click();
  await button(page, "Colors").click();
  await page.getByRole("menuitem", { name: "Customize Colors…" }).click();
  const colors = page.getByRole("dialog", { name: "Theme Colors" });
  await axe(page, "[role=dialog]");
  await colors.getByLabel("Accent 1").fill("#a8502e");
  await expect.poll(() => drawn(page)).toEqual(all("A8502E"));
  await page.keyboard.press("Escape");
  await expect.poll(() => drawn(page)).toEqual(OFFICE);
  await expect(button(page, "Colors")).toBeFocused();

  await button(page, "Fonts").click();
  await page.getByRole("menuitem", { name: "Customize Fonts…" }).click();
  const fonts = page.getByRole("dialog", { name: "Theme Fonts" });
  await axe(page, "[role=dialog]");
  await fonts.getByLabel("Heading font").fill("Georgia");
  await fonts.getByRole("button", { name: "OK" }).click();
  await expect(fonts).toHaveCount(0);
  const title = page.locator("section.foli-page span", { hasText: /^Charts $/ }).first();
  await expect(title).toHaveCSS("font-family", /^"?Georgia/);

  for (const [name, entry] of [
    ["Style Set", /^Report/],
    ["Paragraph Spacing", /^Airy/],
  ] as const) {
    await button(page, name).click();
    await axe(page, "[role=menu]");
    await page.getByRole("menuitemcheckbox", { name: entry }).click();
    await button(page, name).click();
    await expect(page.getByRole("menuitemcheckbox", { name: entry })).toHaveAttribute(
      "aria-checked",
      "true",
    );
    await page.keyboard.press("Escape");
  }
  await button(page, "Themes").click();
  await page.getByRole("menuitemcheckbox", { name: /^Harbor/ }).click();

  // The app keeps the look, and gives it to a new document.
  await button(page, "Set as Default").click();
  await page.getByRole("button", { name: "File" }).click();
  await page.getByRole("button", { name: "New" }).click();
  const theme = await page.evaluate(() => {
    window.foliEdit.validate();
    return window.foliEdit.editor.getDocument().theme;
  });
  expect(theme?.colors.accent1).toBe("1F6E9C");
});
