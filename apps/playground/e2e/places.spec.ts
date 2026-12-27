/**
 * Word's places (Phase 49): thirty everyday commands in Word's tab, group and order; the
 * clipboard from the ribbon; two-letter KeyTips; the ribbon from 1600 down to 360 px.
 */
import { readFileSync } from "node:fs";
import AxeBuilder from "@axe-core/playwright";
import { expect, type Page, test } from "@playwright/test";

const CORPUS = new URL("../../../corpus/word/", import.meta.url);
const editor = (page: Page) => page.getByRole("textbox", { name: "Document" });
const toolbar = (page: Page) => page.getByRole("toolbar", { name: "Formatting" });
const button = (page: Page, name: string) =>
  toolbar(page).getByRole("button", { name, exact: true });
const tab = (page: Page, name: string) => page.getByRole("tab", { name, exact: true });

async function open(page: Page, docx?: string): Promise<void> {
  await page.goto("/edit.html");
  await page.waitForFunction(() => "foliEdit" in window);
  if (docx) {
    const base64 = readFileSync(new URL(docx, CORPUS)).toString("base64");
    await page.evaluate((data) => window.foliEdit.loadDocx(data), base64);
  }
  await page.evaluate(() => document.fonts.ready);
}
const settled = (page: Page) =>
  page.evaluate(
    () => new Promise((done) => requestAnimationFrame(() => requestAnimationFrame(done))),
  );

/** The list of docs/components/toolbar.md, checked in Word 16 (docs/roadmap.md, Phase 49). */
const PLACES: Readonly<Record<string, Readonly<Record<string, readonly string[]>>>> = {
  Home: {
    Clipboard: ["Paste", "Cut", "Copy", "Format painter"],
    Font: ["Bold", "Italic", "Underline", "Text color"],
    Paragraph: ["Bulleted list", "Numbered list", "Center"],
    Editing: ["Find", "Replace", "Select"],
  },
  Insert: {
    Pages: ["Page break"],
    Tables: ["Table"],
    Illustrations: ["Picture…"],
    Links: ["Link"],
    "Header & Footer": ["Header", "Footer", "Page number"],
  },
  Layout: { "Page Setup": ["Margins", "Orientation"] },
  References: {
    "Table of Contents": ["Table of contents"],
    Footnotes: ["Footnote"],
    Captions: ["Insert Caption"],
  },
  Review: {
    Proofing: ["Word Count"],
    Comments: ["New comment"],
    Tracking: ["Track changes", "Accept"],
  },
};

test("thirty everyday commands are in Word's tab, group and order", async ({ page }) => {
  await page.setViewportSize({ width: 1920, height: 900 });
  await open(page);
  const all = Object.values(PLACES).flatMap((groups) => Object.values(groups).flat());
  expect(all).toHaveLength(30);
  for (const [name, groups] of Object.entries(PLACES)) {
    await tab(page, name).click();
    await settled(page);
    let left = 0;
    for (const [group, commands] of Object.entries(groups)) {
      const box = toolbar(page).getByRole("group", { name: group, exact: true });
      const x = (await box.boundingBox())?.x ?? 0;
      expect(x, `${name} ▸ ${group}`).toBeGreaterThan(left);
      left = x;
      const names = await box
        .getByRole("button")
        .evaluateAll((all) =>
          all.map((b) => (b.getAttribute("aria-label") ?? b.textContent ?? "").trim()),
        );
      expect(
        names.filter((n) => commands.includes(n)),
        `${name} ▸ ${group}`,
      ).toEqual(commands);
    }
  }
});

test("every tab is axe-clean, wide and narrow", async ({ page }) => {
  test.setTimeout(180_000); // axe takes several seconds per run in Firefox: 20 runs
  await page.setViewportSize({ width: 1600, height: 900 });
  await open(page, "06-price-schedule.docx");
  await editor(page).locator("td").first().click();
  for (const width of [1600, 700]) {
    await page.setViewportSize({ width, height: 900 });
    for (const name of await page.getByRole("tab").allTextContents()) {
      await tab(page, name).click();
      await settled(page);
      const { violations } = await new AxeBuilder({ page }).include(".foli-ribbon").analyze();
      expect(
        violations.map((v) => `${v.id}: ${v.nodes.map((n) => n.target).join(", ")}`),
        `${name} at ${width}`,
      ).toEqual([]);
    }
  }
});

test("KeyTips of two letters: Alt, H, F, D opens Find's menu; N, H the header's", async ({
  page,
}) => {
  await page.setViewportSize({ width: 1920, height: 900 });
  await open(page);
  await editor(page).click();
  const text = await editor(page).innerText();
  const tips = page.locator(".foli-keytip");
  await page.keyboard.press("Alt");
  await page.keyboard.press("h");
  await expect(tips.filter({ hasText: /^FD$/ })).toHaveCount(1);
  // One letter of two: only what starts with it is left.
  await page.keyboard.press("f");
  await expect(tips.filter({ hasText: /^V$/ })).toHaveCount(0);
  await expect(tips.filter({ hasText: /D$/ })).toHaveCount(1);
  await page.keyboard.press("d");
  await expect(tips).toHaveCount(0);
  // Find's own menu, as in Word; its first entry finds.
  await expect(page.getByRole("menu")).toBeVisible();
  await page.keyboard.press("Enter");
  await expect(page.locator(".foli-navigation input").first()).toBeFocused();
  await page.keyboard.press("Escape");
  await editor(page).click();
  await page.keyboard.press("Alt");
  await page.keyboard.press("n");
  await expect(tips.first()).toBeVisible();
  await page.keyboard.press("h");
  await expect(page.getByRole("menu")).toBeVisible();
  await page.keyboard.press("Escape");
  expect(await editor(page).innerText()).toBe(text);
});

/** The body, as JSON. */
const body = (page: Page) =>
  page.evaluate(() => JSON.stringify(window.foliEdit.editor.getDocument().content));

test.describe("Home ▸ Clipboard", () => {
  test.beforeEach(async ({ page, context, browserName }) => {
    // Chromium's own clipboard; the others ask a person first, which no test can answer: there the
    // page reads what the ribbon's Copy put on it from a paste of the browser's own.
    if (browserName === "chromium")
      await context.grantPermissions(["clipboard-read", "clipboard-write"]);
    else
      await page.addInitScript(() => {
        const kept: Record<string, string> = {};
        for (const type of ["copy", "cut"])
          document.addEventListener(type, (event) => {
            for (const name of ["text/html", "text/plain"])
              kept[name] = (event as ClipboardEvent).clipboardData?.getData(name) ?? "";
          });
        Object.defineProperty(navigator, "clipboard", {
          configurable: true,
          value: {
            read: async () => [
              {
                types: Object.keys(kept),
                getType: async (type: string) => new Blob([kept[type] ?? ""], { type }),
              },
            ],
          },
        });
      });
    await page.setViewportSize({ width: 1600, height: 900 });
    await open(page);
    await page.evaluate(() => {
      const { sample } = window.foliEdit;
      const text = (value: string, bold = false) => ({
        type: "text",
        text: value,
        ...(bold ? { marks: [{ type: "bold" }] } : {}),
      });
      window.foliEdit.load({
        ...sample,
        comments: [],
        content: {
          type: "doc",
          content: [
            { type: "paragraph", content: [text("Alpha "), text("beta", true)] },
            { type: "paragraph", content: [text("End")] },
          ],
        },
      });
    });
    await editor(page).click();
  });
  /** The paragraphs' body. */
  const lines = (page: Page) =>
    page.evaluate(() => {
      const { doc } = window.foliEdit.editor.state;
      return Array.from({ length: doc.childCount }, (_, i) => doc.child(i).textContent);
    });
  const select = (page: Page, from: number, to: number) =>
    page.evaluate(([a, b]) => window.foliEdit.editor.select(a as number, b as number), [from, to]);

  test("cuts, copies and pastes with formatting, or the text only", async ({ page }) => {
    await select(page, 7, 11);
    await button(page, "Copy").click();
    await select(page, 16, 16);
    await button(page, "Paste").click();
    await expect.poll(() => lines(page)).toEqual(["Alpha beta", "Endbeta"]);
    const bold = async () => (await body(page)).split('"type":"bold"').length - 1;
    expect(await bold()).toBe(2);
    // The caret is back in the document, after what was pasted; one undo takes it out.
    await page.keyboard.type("!");
    expect(await lines(page)).toEqual(["Alpha beta", "Endbeta!"]);
    await page.keyboard.press("ControlOrMeta+z");
    await page.keyboard.press("ControlOrMeta+z");
    await expect.poll(() => lines(page)).toEqual(["Alpha beta", "End"]);
    await select(page, 7, 11);
    await button(page, "Cut").click();
    await expect.poll(() => lines(page)).toEqual(["Alpha ", "End"]);
    await button(page, "Paste options").click();
    await page.getByRole("menuitem", { name: "Keep text only" }).click();
    await expect.poll(() => lines(page)).toEqual(["Alpha beta", "End"]);
    expect(await bold()).toBe(0);
  });

  test("pastes into the header that is open", async ({ page }) => {
    await select(page, 1, 6);
    await button(page, "Copy").click();
    // Not on the same text: pasted there by mistake, it would not show.
    await select(page, 16, 16);
    await tab(page, "Insert").click();
    await button(page, "Header").click();
    await page
      .getByRole("menuitem", { name: /header/i })
      .first()
      .click();
    await expect
      .poll(() => page.evaluate(() => !!window.foliEdit.editor.storyView?.open))
      .toBe(true);
    await tab(page, "Home").click();
    await button(page, "Paste").click();
    const header = page.locator("section.foli-page .foli-header").first();
    await expect(header).toContainText("Alpha");
    expect(await lines(page)).toEqual(["Alpha beta", "End"]);
    // From the right-click menu too.
    const typed = page.getByRole("textbox", { name: "Header", exact: true });
    await typed.getByText("Alpha").click({ button: "right" });
    await page.getByRole("menuitem", { name: "Paste" }).click();
    await expect(header).toContainText(/Alpha.*Alpha/);
    // Closed while the browser asks: nothing is pasted, not in the body either.
    await page.evaluate(() => {
      const own = navigator.clipboard;
      Object.defineProperty(navigator, "clipboard", {
        configurable: true,
        value: {
          read: async () => {
            // Read first: Chromium refuses a page without the focus, which closing may take.
            const items = await own.read();
            window.foliEdit.editor.storyView?.close();
            // Said once a paste of them would have been made.
            setTimeout(() => (document.body.dataset.answered = ""), 500);
            return items;
          },
        },
      });
    });
    await typed.getByText("Alpha").click({ button: "right" });
    await page.getByRole("menuitem", { name: "Paste" }).click();
    await expect(page.locator("body[data-answered]")).toBeAttached();
    expect(await lines(page)).toEqual(["Alpha beta", "End"]);
  });

  test("copies a table's cells and pastes them in others", async ({ page }) => {
    await open(page, "06-price-schedule.docx");
    const cells = editor(page).locator("tr").nth(1).locator("td");
    const copied = await cells.first().innerText();
    await cells.first().click({ clickCount: 3 });
    await button(page, "Copy").click();
    const target = cells.nth(1);
    await target.click({ clickCount: 3 });
    await button(page, "Paste").click();
    await expect(target).toContainText(copied.trim());
  });

  test("a picture on the clipboard pastes from the right-click menu too", async ({ page }) => {
    await page.evaluate(() => {
      const canvas = document.createElement("canvas");
      canvas.width = canvas.height = 20;
      const png = new Promise<Blob | null>((done) => canvas.toBlob(done, "image/png"));
      Object.defineProperty(navigator, "clipboard", {
        configurable: true,
        value: { read: async () => [{ types: ["image/png"], getType: () => png }] },
      });
    });
    const first = editor(page).locator("p").first();
    await first.click();
    await first.click({ button: "right" });
    await page.getByRole("menuitem", { name: "Paste" }).click();
    await expect(editor(page).locator("[data-foli-picture]")).toHaveCount(1);
  });

  test("a panel shown over the document goes with Cut, Copy and Find", async ({ page }) => {
    // A folded group's.
    await page.setViewportSize({ width: 420, height: 900 });
    await select(page, 7, 11);
    const group = toolbar(page).locator(".foli-toolbar-collapse", { hasText: "Clipboard" });
    await group.click();
    await expect(group).toHaveAttribute("aria-expanded", "true");
    await button(page, "Copy").click();
    await expect(group).toHaveAttribute("aria-expanded", "false");
    // The collapsed ribbon's.
    await page.setViewportSize({ width: 1600, height: 900 });
    await page.keyboard.press("ControlOrMeta+F1");
    const panel = page.locator(".foli-ribbon-panel");
    await expect(panel).toBeHidden();
    await tab(page, "Home").click();
    await expect(panel).toBeVisible();
    await button(page, "Cut").click();
    await expect(panel).toBeHidden();
    await expect.poll(() => lines(page)).toEqual(["Alpha ", "End"]);
    await tab(page, "Home").click();
    await button(page, "Find").click();
    await expect(panel).toBeHidden();
    await expect(page.locator(".foli-navigation input").first()).toBeFocused();
  });

  test("refused, says which keys paste", async ({ page }) => {
    await page.evaluate(() => {
      Object.defineProperty(navigator, "clipboard", {
        configurable: true,
        value: { read: () => Promise.reject(new DOMException("no", "NotAllowedError")) },
      });
    });
    await button(page, "Paste").click();
    const dialog = page.getByRole("alertdialog", { name: "Cut, copy and paste" });
    await expect(dialog).toContainText(/(Ctrl\+|⌘)V/);
    const { violations } = await new AxeBuilder({ page }).include(".foli-ribbon").analyze();
    expect(violations.map((v) => v.id)).toEqual([]);
    await page.keyboard.press("Escape");
    await expect(dialog).toHaveCount(0);
    expect(await lines(page)).toEqual(["Alpha beta", "End"]);
  });
});

test("from 1600 to 360 px no tab is wider than the window, and Home's clipboard folds last", async ({
  page,
}) => {
  test.slow();
  await page.setViewportSize({ width: 1600, height: 900 });
  await open(page, "06-price-schedule.docx");
  await editor(page).locator("td").first().click();
  const tabs = await page.getByRole("tab").allTextContents();
  const wide: string[] = [];
  const turns: string[] = [];
  for (const name of tabs) {
    await page.setViewportSize({ width: 1600, height: 900 });
    await tab(page, name).click();
    for (let width = 1600; width >= 360; width -= 40) {
      await page.setViewportSize({ width, height: 900 });
      await settled(page);
      const at = await toolbar(page).evaluate((bar) => ({
        over: bar.scrollWidth - bar.clientWidth,
        folded: [...bar.querySelectorAll(".foli-toolbar-collapse")].map((b) =>
          b.textContent?.trim(),
        ),
      }));
      if (at.over > 0) wide.push(`${name} at ${width}: ${at.over}`);
      if (name === "Home")
        for (const group of at.folded) if (group && !turns.includes(group)) turns.push(group);
    }
  }
  expect(wide).toEqual([]);
  expect(turns).toEqual(["Paragraph", "Font", "Clipboard"]);
});
