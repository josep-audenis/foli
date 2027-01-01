import AxeBuilder from "@axe-core/playwright";
import type { FoliDocument } from "@folijs/core";
import { exportDocx } from "@folijs/docx";
import { expect, type Page, test } from "@playwright/test";

// The try page (29.11): Word's look, light by default with a theme switch, the status bar, the
// ribbon's Styles gallery; axe in light and dark.

async function open(page: Page): Promise<void> {
  await page.goto("/test/");
  await expect(
    page.getByRole("group", { name: "Status bar" }).getByText(/^Page 1 of \d+$/),
  ).toBeVisible({
    timeout: 20_000,
  });
}
const axe = async (page: Page) =>
  expect((await new AxeBuilder({ page }).analyze()).violations).toEqual([]);

test("opens light, as Word, and switches to dark and back; axe-clean in both", async ({ page }) => {
  test.slow(); // axe on the whole editor takes seconds per run in Firefox
  await page.emulateMedia({ colorScheme: "dark" });
  await open(page);
  // Light though the system is dark: the reader has not picked yet.
  expect(await page.evaluate(() => document.documentElement.dataset.theme)).toBe("light");
  await expect(page.getByRole("listbox", { name: "Styles" })).toBeVisible();
  await axe(page);
  await page.getByLabel("Theme").selectOption("dark");
  expect(await page.evaluate(() => document.documentElement.dataset.theme)).toBe("dark");
  await axe(page);
  // Kept in this browser.
  await page.reload();
  await expect(page.getByLabel("Theme")).toHaveValue("dark");
  await page.getByLabel("Theme").selectOption("system");
  expect(await page.evaluate(() => document.documentElement.hasAttribute("data-theme"))).toBe(
    false,
  );
});

test("the status bar counts the words and zooms the pages", async ({ page }) => {
  await open(page);
  const bar = page.getByRole("group", { name: "Status bar" });
  await expect(bar.getByRole("button", { name: /^[\d,.]+ words$/ })).toBeVisible();
  await bar.getByRole("button", { name: "Zoom in" }).click();
  await expect(bar.getByText("125%")).toBeVisible();
});

// 48.4: Aptos, Word's default, drawn in the free font the site loads for it, and said so.
test("a font that is not here is shown in a free one, and the font box says which", async ({
  page,
}) => {
  const fonts: string[] = [];
  page.on("request", (request) => {
    if (request.resourceType() === "font") fonts.push(request.url());
  });
  await open(page);
  const installed = await page.evaluate(() => {
    const context = document.createElement("canvas").getContext("2d") as CanvasRenderingContext2D;
    const width = (font: string) => {
      context.font = `72px ${font}`;
      return context.measureText("mmmmmmlliW").width;
    };
    return width('"Aptos", monospace') !== width("monospace");
  });
  test.skip(installed, "Aptos is installed here");
  const box = page.getByRole("combobox", { name: "Font", exact: true });
  await expect(box).toHaveValue(/^Aptos/);
  await expect(box.locator("option:checked")).toHaveText(/^Aptos.* \(Roboto\)$/);
  await expect(box).toHaveAttribute("title", /^Aptos.* is not on this device: shown in Roboto$/);
  // The files the text needs, no others (the page's own look names Carlito, Caladea and Cousine).
  expect(fonts.some((url) => url.includes("roboto-latin-400-normal"))).toBe(true);
  expect(fonts.filter((url) => /-(?:greek|cyrillic|latin-ext)-|gelasio/.test(url))).toEqual([]);
  // Scaled each to its own font's widths: Aptos Display is 0.935 as wide as Aptos.
  const drawn = await page.evaluate(() => {
    const context = document.createElement("canvas").getContext("2d") as CanvasRenderingContext2D;
    const width = (font: string) => {
      context.font = `100px ${font}`;
      return context.measureText("The quick brown fox jumps over the lazy dog").width;
    };
    return width('"Foli Aptos"') / width('"Foli Aptos Display"');
  });
  expect(drawn).toBeGreaterThan(1.05);
  expect(drawn).toBeLessThan(1.09);
});

// Phase 37: the File tab (Save As in the formats Foli makes) and the View tab's Views and Zoom.
const tab = (page: Page, name: string) => page.getByRole("tab", { name, exact: true });
const button = (page: Page, name: string) =>
  page.getByRole("toolbar", { name: "Formatting" }).getByRole("button", { name, exact: true });

test("the File tab saves as Markdown, saying what Markdown leaves out", async ({ page }) => {
  await open(page);
  await page.getByRole("button", { name: "File", exact: true }).click();
  const file = page.getByRole("dialog", { name: "File" });
  await expect(file.getByRole("heading", { name: "Info" })).toBeVisible();
  await file.getByRole("button", { name: "Save As" }).click();
  await expect(file.getByRole("button", { name: "PDF (*.pdf)" })).toHaveCount(0);
  const download = page.waitForEvent("download");
  await file.getByRole("button", { name: "Markdown (*.md)" }).click();
  expect((await download).suggestedFilename()).toBe("services-agreement-redlined.md");
  await expect(file).toHaveCount(0);
  await expect(page.getByText(/^Saved services-agreement-redlined\.md\. Left out: /)).toBeVisible();
});

test("the View tab's Views and Zoom: layouts, Focus, pages side by side, page width", async ({
  page,
}) => {
  // Some 45 steps and axe on the whole editor: 20 s alone in Firefox, 27 s in WebKit with six
  // at once, so a full run's load timed it out at whichever step it was on (Read Mode's click).
  test.slow();
  await page.setViewportSize({ width: 1600, height: 900 });
  await open(page);
  const content = page.locator(".foli-content");
  await tab(page, "View").click();
  await button(page, "Web Layout").click();
  await expect(content.locator(".foli-page")).toHaveCount(0);
  await expect(content).toHaveAttribute("data-foli-layout", "web");
  await tab(page, "View").click();
  await button(page, "Read Mode").click();
  await expect(content).toHaveAttribute("contenteditable", "false");
  await tab(page, "View").click();
  await button(page, "Outline").click();
  await expect(page.getByRole("tree", { name: "Outline" })).toBeVisible();
  await tab(page, "View").click();
  await button(page, "Print Layout").click();
  await expect(content.locator(".foli-page").first()).toBeVisible();
  await expect(button(page, "Print Layout")).toHaveAttribute("aria-pressed", "true");
  // Multiple Pages: two pages on one row.
  await tab(page, "View").click();
  await button(page, "Multiple Pages").click();
  await expect(page.locator(".foli-canvas")).toHaveClass(/foli-canvas-side-by-side/);
  const tops = await content
    .locator(".foli-page")
    .evaluateAll((pages) =>
      pages.slice(0, 2).map((p) => Math.round(p.getBoundingClientRect().top)),
    );
  expect(tops[0]).toBe(tops[1]);
  // Page Width: one page a row again, as wide as the canvas lets it.
  await tab(page, "View").click();
  await button(page, "Page Width").click();
  await expect(page.locator(".foli-canvas")).not.toHaveClass(/foli-canvas-side-by-side/);
  await tab(page, "View").click();
  await button(page, "100%").click();
  await expect(page.getByRole("group", { name: "Status bar" }).getByText("100%")).toBeVisible();
  // Web Layout: the pages' zooms do not apply.
  await tab(page, "View").click();
  await button(page, "Web Layout").click();
  await tab(page, "View").click();
  await expect(button(page, "One Page")).toHaveAttribute("aria-disabled", "true");
  await button(page, "Print Layout").click();
  // Focus from the keyboard: the document alone, with the focus; Ctrl+D still opens Font.
  await tab(page, "View").click();
  await button(page, "Focus").focus();
  await page.keyboard.press("Enter");
  await expect(page.getByRole("toolbar", { name: "Formatting" })).toBeHidden();
  await expect(page.getByRole("button", { name: "Leave Focus" })).toBeVisible();
  await expect(content).toBeFocused();
  await page.keyboard.press("ControlOrMeta+d");
  const font = page.getByRole("dialog", { name: "Font" });
  await expect(font).toBeVisible();
  // Over the document, not under it.
  const box = await font.boundingBox();
  expect(
    await page.evaluate(
      ([x, y]) => !!document.elementFromPoint(x as number, y as number)?.closest("[role=dialog]"),
      [(box?.x ?? 0) + 40, (box?.y ?? 0) + 20],
    ),
  ).toBe(true);
  await page.keyboard.press("Escape");
  await expect(page.getByRole("dialog", { name: "Font" })).toHaveCount(0);
  await axe(page);
  await content.focus();
  await page.keyboard.press("Escape");
  await expect(page.getByRole("toolbar", { name: "Formatting" })).toBeVisible();
  // Back on the View tab it was left from.
  await expect(tab(page, "View")).toHaveAttribute("aria-selected", "true");
});

test("a narrow window starts smaller, by the editor's own zoom, and Page Width fits it", async ({
  page,
}) => {
  await page.setViewportSize({ width: 1000, height: 800 });
  await open(page);
  const bar = page.getByRole("group", { name: "Status bar" });
  await expect(bar.getByText("72%")).toBeVisible();
  await page.getByRole("tab", { name: "View", exact: true }).click();
  await page
    .getByRole("toolbar", { name: "Formatting" })
    .getByRole("button", { name: "Page Width", exact: true })
    .click();
  const fits = await page.evaluate(() => {
    const canvas = document.querySelector(".foli-canvas") as HTMLElement;
    const sheet = document.querySelector(".foli-page") as HTMLElement;
    return sheet.getBoundingClientRect().width <= canvas.clientWidth;
  });
  expect(fits).toBe(true);
});

/** Each width from 320 to 1600 px whose page cannot be scrolled to its left edge, or whose window is wider. */
async function cutOff(page: Page): Promise<string[]> {
  const bad: string[] = [];
  for (let width = 1600; width >= 320; width -= 40) {
    await page.setViewportSize({ width, height: 800 });
    // The toolbar has counted its groups for the new width.
    await page.evaluate(
      () => new Promise((done) => requestAnimationFrame(() => requestAnimationFrame(done))),
    );
    const at = await page.evaluate(() => {
      const sheet = document.querySelector(".foli-page") as HTMLElement;
      const desk = document.querySelector(".foli-editor-body") as HTMLElement;
      desk.scrollLeft = 0;
      const { left, top } = sheet.getBoundingClientRect();
      const y = Math.max(top, desk.getBoundingClientRect().top) + 20;
      return {
        // On the desk and on top there: nothing covers it.
        left: left >= 0 && sheet.contains(document.elementFromPoint(left + 1, y)),
        wide: document.documentElement.scrollWidth - innerWidth,
      };
    });
    if (!at.left || at.wide > 0) bad.push(`${width}: left ${at.left}, ${at.wide} px too wide`);
  }
  return bad;
}

test("the page's left edge is reached at every width, comments shown or not (48.6)", async ({
  page,
}) => {
  test.slow();
  // Opened wide, so at 100%: the page is wider than every window under 850 px.
  await page.setViewportSize({ width: 1600, height: 800 });
  await open(page);
  await expect(page.locator(".foli-comments")).toBeVisible();
  expect(await cutOff(page)).toEqual([]);
  await page.addStyleTag({ content: ".foli-comments { display: none; }" });
  expect(await cutOff(page)).toEqual([]);
  // Multiple Pages (View ▸ Zoom): the pages side by side.
  await page.setViewportSize({ width: 1600, height: 800 });
  await page.getByRole("tab", { name: "View", exact: true }).click();
  await page
    .getByRole("toolbar", { name: "Formatting" })
    .getByRole("button", { name: "Multiple Pages", exact: true })
    .click();
  await page.getByRole("group", { name: "Status bar" }).getByRole("slider").fill("100");
  expect(await cutOff(page)).toEqual([]);
});

// Phase 39.4: the try page keeps its documents in this browser (IndexedDB), with a version at each
// save; 39.3's saved state in the status bar.
const page1 = (page: Page) => page.getByRole("textbox", { name: "Document" });
const savedState = (page: Page) => page.locator(".foli-title-saved");

/** Types `text` at the document's start. */
async function typeAtStart(page: Page, text: string) {
  await page1(page).click();
  await page.keyboard.press("ControlOrMeta+Home");
  await page.keyboard.type(text);
}

/** The text of the documents kept in this browser (IndexedDB `foli-try`). */
const kept = (page: Page) =>
  page.evaluate(
    () =>
      new Promise<string>((resolve) => {
        const request = indexedDB.open("foli-try");
        request.onsuccess = () => {
          const all = request.result.transaction("files").objectStore("files").getAll();
          all.onsuccess = () => resolve(JSON.stringify(all.result));
          all.onerror = () => resolve("");
        };
        request.onerror = () => resolve("");
      }),
  );

test("a closed and reopened try page has the document as it was (39.4)", async ({
  page,
  context,
}) => {
  await open(page);
  await typeAtStart(page, "Kept here ");
  await expect(page1(page)).toContainText("Kept here");
  // Kept as typed, once the typing pauses (not only when the page goes).
  await expect.poll(() => kept(page), { timeout: 10_000 }).toContain("Kept here");
  await page.close();
  const again = await context.newPage();
  await open(again);
  await expect(page1(again)).toContainText("Kept here", { timeout: 20_000 });
  await expect(again.locator(".foli-title-name")).toHaveText("services-agreement-redlined.docx");
});

test("Ctrl+S saves, keeps a version; a version shows read-only and comes back (39.3, 39.4)", async ({
  page,
}) => {
  test.slow(); // axe on the whole editor takes seconds per run in Firefox
  await open(page);
  await expect(savedState(page)).toHaveText("Saved");
  await typeAtStart(page, "First ");
  await expect(savedState(page)).toHaveText("Unsaved changes");
  const download = page.waitForEvent("download");
  await page.keyboard.press("ControlOrMeta+s");
  expect((await download).suggestedFilename()).toBe("services-agreement-redlined.docx");
  await expect(savedState(page)).toHaveText("Saved");
  await page.keyboard.type("Second ");
  await expect(savedState(page)).toHaveText("Unsaved changes");

  await page.getByRole("button", { name: "Versions" }).click();
  const versions = page.getByRole("dialog", { name: "Versions" });
  await expect(versions.getByRole("listitem")).toHaveCount(1);
  await axe(page);
  await versions.getByRole("button", { name: "View" }).click();
  await expect(page.locator(".try-viewing")).toContainText("read-only");
  await expect(page1(page)).toContainText("First");
  await expect(page1(page)).not.toContainText("Second");
  await page.getByRole("button", { name: "Back to the document" }).click();
  await expect(page1(page)).toContainText("Second");

  await page.getByRole("button", { name: "Versions" }).click();
  await versions.getByRole("button", { name: "Restore" }).click();
  await expect(page1(page)).toContainText("First");
  await expect(page1(page)).not.toContainText("Second");
  // What was not saved was kept as a version first.
  await page.getByRole("button", { name: "Versions" }).click();
  await expect(versions.getByRole("listitem")).toHaveCount(2);
});

test("a version compared with the document shows what changed since as tracked changes (42.13)", async ({
  page,
}) => {
  await open(page);
  await typeAtStart(page, "First ");
  const download = page.waitForEvent("download");
  await page.keyboard.press("ControlOrMeta+s");
  await download;
  await expect(savedState(page)).toHaveText("Saved");
  await page.keyboard.type("Second ");
  await page.getByRole("button", { name: "Versions" }).click();
  const versions = page.getByRole("dialog", { name: "Versions" });
  await versions.getByRole("button", { name: "Compare with current" }).click();
  await expect(page1(page).locator("ins", { hasText: "Second" })).toBeVisible();
  await expect(page1(page).locator("ins", { hasText: "First" })).toHaveCount(0);
  await expect(page.locator(".try-message")).toContainText("are tracked");
  // The document as it was is kept as a version.
  await page.getByRole("button", { name: "Versions" }).click();
  await expect(versions.getByRole("listitem")).toHaveCount(2);
});

test("the files opened here are listed, the latest first, and open again (39.4)", async ({
  page,
}) => {
  await open(page);
  await page.getByRole("button", { name: "File", exact: true }).click();
  await page.getByRole("dialog", { name: "File" }).getByRole("button", { name: "New" }).click();
  await expect(page.locator(".foli-title-name")).toHaveText("New document");
  const recent = page.getByLabel("Recent");
  await expect(recent.locator("option")).toHaveCount(2);
  await recent.selectOption({ index: 1 });
  await expect(page.locator(".foli-title-name")).toHaveText("services-agreement-redlined.docx");
});

// Phase 49.7: the title bar in place of the page's own row.
test("the title bar: undo from it, a choice kept in this browser, axe-clean at 360 px", async ({
  page,
}) => {
  test.slow();
  await open(page);
  const bar = page.getByRole("group", { name: "Title bar" });
  const quick = bar.getByRole("toolbar", { name: "Quick access" });
  await expect(savedState(page)).toHaveText("Saved");
  await typeAtStart(page, "Quick ");
  await expect(savedState(page)).toHaveText("Unsaved changes");
  await quick.getByRole("button", { name: "Undo", exact: true }).click();
  await expect(page1(page)).not.toContainText("Quick ");
  await quick.getByRole("button", { name: "Customize quick access" }).click();
  await page.getByRole("menuitemcheckbox", { name: "Track changes" }).click();
  await expect(quick.getByRole("button", { name: "Track changes" })).toBeVisible();
  await page.reload();
  await expect(quick.getByRole("button", { name: "Track changes" })).toBeVisible();
  const download = page.waitForEvent("download");
  await quick.getByRole("button", { name: "Save" }).click();
  await download;
  await expect(savedState(page)).toHaveText("Saved");
  await page.setViewportSize({ width: 360, height: 800 });
  await expect(bar.getByRole("button", { name: "Open .docx" })).toBeVisible();
  await axe(page);
});

// Phase 49.5: Review ▸ Compare with a file of this computer.
test("Compare shows what changed since a chosen file, as tracked changes, in a file of its own", async ({
  page,
}) => {
  await open(page);
  await typeAtStart(page, "Added ");
  await page.getByRole("tab", { name: "Review" }).click();
  await page.getByRole("button", { name: "Compare", exact: true }).click();
  const dialog = page.getByRole("dialog", { name: "Compare" });
  const chosen = page.waitForEvent("filechooser");
  await dialog.getByRole("button", { name: "Choose a document…" }).click();
  await (await chosen).setFiles("corpus/word/02-services-agreement-redlined.docx");
  await expect(dialog).toContainText("02-services-agreement-redlined.docx");
  await dialog.getByRole("button", { name: "Compare", exact: true }).click();
  await expect(page.locator(".foli-title-name")).toHaveText(
    "Compared services-agreement-redlined.docx",
  );
  await expect(page1(page).locator("ins", { hasText: "Added" })).toBeVisible();
  // The document as it was is under Recent.
  await expect(page.getByLabel("Recent").locator("option")).toHaveCount(2);
});

// Phase 56.3: two copies' tracked changes in one document, in place of the one open.
test("Combine from the keyboard: the other copy's changes join this one's, kept as a version first", async ({
  page,
}) => {
  test.slow(); // axe on the whole editor takes seconds per run in Firefox
  await open(page);
  await page.getByRole("tab", { name: "Review" }).click();
  const button = page.getByRole("button", { name: "Combine", exact: true });
  await button.focus();
  await page.keyboard.press("Enter");
  const dialog = page.getByRole("dialog", { name: "Combine" });
  const choose = dialog.getByRole("button", { name: "Choose a document…" });
  await expect(choose).toBeFocused();
  const chosen = page.waitForEvent("filechooser");
  await page.keyboard.press("Enter");
  await (await chosen).setFiles("corpus/word/02-services-agreement-redlined.docx");
  await expect(dialog).toContainText("02-services-agreement-redlined.docx");
  await dialog.getByText("More options").focus();
  await page.keyboard.press("Enter");
  await dialog.getByRole("radio", { name: "A new document" }).focus();
  await page.keyboard.press("ArrowDown");
  await expect(dialog.getByRole("radio", { name: "The document open now" })).toBeChecked();
  await axe(page);
  await dialog.getByRole("button", { name: "Combine", exact: true }).focus();
  const name = await page.locator(".foli-title-name").textContent();
  await page.keyboard.press("Enter");
  await expect(dialog).toBeHidden({ timeout: 20_000 });
  await expect(page.getByText("The document as it was is kept as a version.")).toBeVisible();
  await expect(page.locator(".foli-title-name")).toHaveText(name as string);
  await expect(page1(page).locator("ins, del").first()).toBeVisible();
});

test("the Compare dialog fits a narrow window", async ({ page }) => {
  await open(page);
  await page.setViewportSize({ width: 390, height: 800 });
  await page.getByRole("tab", { name: "Review" }).click();
  // What does not fit is under More.
  await page.getByRole("button", { name: "More", exact: true }).click();
  await page.getByRole("button", { name: "Compare", exact: true }).last().click();
  const dialog = page.getByRole("dialog", { name: "Compare" });
  await dialog.getByText("More options").click();
  const box = await dialog.boundingBox();
  expect(box?.x).toBeGreaterThanOrEqual(0);
  expect((box?.x ?? 0) + (box?.width ?? 999)).toBeLessThanOrEqual(390);
  for (const inner of await dialog.locator("fieldset, button").all()) {
    const at = await inner.boundingBox();
    expect((at?.x ?? 0) + (at?.width ?? 999)).toBeLessThanOrEqual(390);
  }
});

test("Compare shows each file's own picture where both have one of the same part name", async ({
  page,
}) => {
  await open(page);
  // Two files with a picture in word/media/foli-image1.png: 30 px wide, and 60.
  const files: { name: string; mimeType: string; buffer: Buffer }[] = [];
  for (const [name, width] of [
    ["signature", 30],
    ["logo", 60],
  ] as const) {
    const data = await page.evaluate((size) => {
      const canvas = document.createElement("canvas");
      canvas.width = size;
      canvas.height = 20;
      canvas.getContext("2d")?.fillRect(0, 0, size, 10);
      return canvas.toDataURL("image/png");
    }, width);
    const document: FoliDocument = {
      schemaVersion: 5,
      section: {},
      defaults: {},
      styles: [{ id: "Normal", type: "paragraph", name: "Normal", isDefault: true }],
      numbering: { abstracts: [], instances: [] },
      comments: [],
      resources: { image: { contentType: "image/png", data } },
      content: {
        type: "doc",
        content: [
          { type: "paragraph", content: [{ type: "text", text: "Signed" }] },
          {
            type: "paragraph",
            content: [
              {
                type: "picture",
                attrs: { resource: "image", width: width * 9525, height: 190500, alt: name },
              },
            ],
          },
        ],
      },
    };
    files.push({
      name: `${name}.docx`,
      mimeType: "",
      buffer: Buffer.from(await exportDocx(document)),
    });
  }
  const [signature, logo] = files as [(typeof files)[0], (typeof files)[0]];
  /** The pictures drawn, by alt text: how many pixels wide each image is. */
  const pictures = () =>
    page1(page)
      .locator("img[data-foli-picture]")
      .evaluateAll((all) =>
        (all as HTMLImageElement[]).map((img) => `${img.alt} ${img.naturalWidth}`).sort(),
      );
  for (const [mine, other, role] of [
    [logo, signature, "The original"],
    [signature, logo, "The revised one"],
  ] as const) {
    await page.locator('input[type="file"]').setInputFiles(mine);
    await expect(page.locator(".foli-title-name")).toHaveText(mine.name);
    await page.getByRole("tab", { name: "Review" }).click();
    await page.getByRole("button", { name: "Compare", exact: true }).click();
    const dialog = page.getByRole("dialog", { name: "Compare" });
    const chosen = page.waitForEvent("filechooser");
    await dialog.getByRole("button", { name: "Choose a document…" }).click();
    await (await chosen).setFiles(other);
    await expect(dialog).toContainText(other.name);
    await dialog.getByRole("radio", { name: role }).check();
    await dialog.getByRole("button", { name: "Compare", exact: true }).click();
    await expect(page.locator(".foli-title-name")).toHaveText("Compared logo.docx");
    await expect.poll(pictures).toEqual(["logo 60", "signature 30"]);
  }
});
