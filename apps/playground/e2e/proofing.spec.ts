/**
 * Phase 38: a document's languages in the DOM (38.1), Set Proofing Language and the status
 * bar's language (38.2), on the editing page (`/edit.html`).
 */
import AxeBuilder from "@axe-core/playwright";
import { expect, type Page, test } from "@playwright/test";

type Json = Record<string, unknown>;

const editor = (page: Page) => page.getByRole("textbox", { name: "Document" });

const lang = (value: string): Json => ({ type: "lang", attrs: { value } });

/** Opens the editing page on `content`, Normal in British English over Catalan defaults. */
async function open(page: Page, content: Json[], ribbon = false): Promise<void> {
  await page.goto(ribbon ? "/edit.html" : "/edit.html?toolbar");
  await page.waitForFunction(() => "foliEdit" in window);
  await page.evaluate(
    ([blocks, english, catalan]) =>
      window.foliEdit.load({
        ...window.foliEdit.sample,
        schemaVersion: 15,
        defaults: {
          ...window.foliEdit.sample.defaults,
          run: [...(window.foliEdit.sample.defaults.run ?? []), catalan],
        },
        styles: window.foliEdit.sample.styles.map((s) =>
          s.id === "Normal" ? { ...s, run: [...(s.run ?? []), english] } : s,
        ),
        content: { type: "doc", content: blocks },
      } as never),
    [content, lang("en-GB"), lang("ca-ES")] as const,
  );
  await editor(page).focus();
}

test("each paragraph and run says its language, and text not checked says so (38.1)", async ({
  page,
}) => {
  await open(page, [
    {
      type: "paragraph",
      content: [
        { type: "text", text: "Good morning, " },
        { type: "text", text: "bon dia", marks: [lang("ca-ES")] },
        { type: "text", text: " npm", marks: [{ type: "noProof" }] },
      ],
    },
  ]);
  const paragraph = editor(page).locator("p").first();
  await expect(paragraph).toHaveAttribute("lang", "en-GB");
  await expect(paragraph.locator("span", { hasText: "Good morning" })).toHaveAttribute(
    "lang",
    "en-GB",
  );
  await expect(paragraph.locator("span", { hasText: "bon dia" })).toHaveAttribute("lang", "ca-ES");
  const npm = paragraph.locator("span", { hasText: "npm" });
  await expect(npm).toHaveAttribute("spellcheck", "false");
  // Typed inside the Catalan run, text stays Catalan.
  await page.keyboard.press("Home");
  for (let i = 0; i < "Good morning, bon".length; i++) await page.keyboard.press("ArrowRight");
  await page.keyboard.type("í");
  await expect(paragraph.locator('span[lang="ca-ES"]')).toHaveText("boní dia");
});

const bar = (page: Page) => page.getByRole("group", { name: "Status bar" });

test("the status bar shows the selection's language; its dialog marks the text (38.2)", async ({
  page,
}) => {
  await open(page, [
    {
      type: "paragraph",
      content: [
        { type: "text", text: "Good morning, " },
        { type: "text", text: "bon dia", marks: [lang("ca-ES")] },
      ],
    },
  ]);
  await page.keyboard.press("Home");
  const language = bar(page).getByRole("button", { name: "English (United Kingdom)" });
  await expect(language).toBeVisible();
  await page.keyboard.press("End");
  await expect(bar(page).getByRole("button", { name: "Catalan (Spain)" })).toBeVisible();
  // "Good" selected, then Word's Language dialog from the status bar.
  await page.keyboard.press("Home");
  await page.keyboard.press("Shift+Control+ArrowRight");
  await bar(page).getByRole("button", { name: "English (United Kingdom)" }).click();
  const dialog = page.getByRole("dialog", { name: "Language" });
  const list = dialog.getByRole("listbox", { name: "Mark selected text as:" });
  await expect(list).toBeFocused();
  await expect(list).toHaveValue("en-GB");
  expect(
    (await new AxeBuilder({ page }).include(".foli-language-dialog").analyze()).violations,
  ).toEqual([]);
  await list.selectOption("fr-FR");
  await dialog.getByRole("checkbox", { name: "Do not check spelling or grammar" }).check();
  await dialog.getByRole("button", { name: "OK" }).click();
  await expect(dialog).toHaveCount(0);
  const good = editor(page).locator('span[lang="fr-FR"]');
  await expect(good).toHaveText(/^Good/);
  await expect(good).toHaveAttribute("spellcheck", "false");
  // One undo step.
  await editor(page).focus();
  await page.keyboard.press("ControlOrMeta+z");
  await expect(editor(page).locator('span[lang="fr-FR"]')).toHaveCount(0);
});

test("East Asian and complex-script text show and say their script's language (42.8)", async ({
  page,
}) => {
  const script = (attrs: Json): Json => ({ type: "lang", attrs });
  await open(page, [
    {
      type: "paragraph",
      content: [
        { type: "text", text: "Hello " },
        { type: "text", text: "日本語", marks: [script({ eastAsia: "ja-JP" })] },
        { type: "text", text: " " },
        { type: "text", text: "שלום", marks: [script({ bidi: "he-IL" })] },
      ],
    },
  ]);
  const paragraph = editor(page).locator("p").first();
  await expect(paragraph.locator("span", { hasText: "日本語" })).toHaveAttribute("lang", "ja-JP");
  await expect(paragraph.locator("span", { hasText: "שלום" })).toHaveAttribute("lang", "he-IL");
  await page.keyboard.press("Home");
  await expect(bar(page).getByRole("button", { name: "English (United Kingdom)" })).toBeVisible();
  for (let i = 0; i < "Hello 日本".length; i++) await page.keyboard.press("ArrowRight");
  await expect(bar(page).getByRole("button", { name: "Japanese (Japan)" })).toBeVisible();
  await page.keyboard.press("End");
  await expect(bar(page).getByRole("button", { name: "Hebrew (Israel)" })).toBeVisible();
  expect((await new AxeBuilder({ page }).include(".foli-status-bar").analyze()).violations).toEqual(
    [],
  );
});

test("Review ▸ Language opens it; the Review tab keeps its groups at Word's widths", async ({
  page,
}) => {
  await open(page, [{ type: "paragraph", content: [{ type: "text", text: "Hello" }] }], true);
  await page.getByRole("tab", { name: "Review" }).click();
  const toolbar = page.getByRole("toolbar", { name: "Formatting" });
  for (const width of [1280, 1440, 1920]) {
    await page.setViewportSize({ width, height: 800 });
    await expect(toolbar.getByRole("button", { name: "More" })).toBeHidden();
  }
  await toolbar.getByRole("group", { name: "Language" }).getByRole("button").click();
  await expect(page.getByRole("dialog", { name: "Language" })).toBeVisible();
  await page.keyboard.press("Escape");
  await expect(page.getByRole("dialog", { name: "Language" })).toHaveCount(0);
});

test("Review ▸ Spelling turns the browser's spelling marks off and on for the document (38.3)", async ({
  page,
}) => {
  await open(page, [{ type: "paragraph", content: [{ type: "text", text: "Helo wrold" }] }], true);
  await page.getByRole("tab", { name: "Review" }).click();
  const spelling = page
    .getByRole("toolbar", { name: "Formatting" })
    .getByRole("button", { name: "Spelling", exact: true });
  await expect(spelling).toHaveAttribute("aria-pressed", "true");
  await expect(editor(page)).not.toHaveAttribute("spellcheck", "false");
  await spelling.click();
  await expect(spelling).toHaveAttribute("aria-pressed", "false");
  await expect(editor(page)).toHaveAttribute("spellcheck", "false");
  expect(
    await page.evaluate(() => window.foliEdit.editor.getDocument().settings?.hideSpellingErrors),
  ).toBe(true);
  await spelling.click();
  await expect(editor(page)).not.toHaveAttribute("spellcheck", "false");
});

test("Layout ▸ Hyphenation ▸ Automatic hyphenates in each paragraph's language, pages measured so (38.4)", async ({
  page,
}) => {
  const words = "Internationalization incomprehensibilities counterrevolutionaries ".repeat(60);
  await open(
    page,
    Array.from({ length: 6 }, () => ({
      type: "paragraph",
      content: [{ type: "text", text: words }],
    })),
    true,
  );
  await page.getByRole("tab", { name: "Layout" }).click();
  const toolbar = page.getByRole("toolbar", { name: "Formatting" });
  // The Layout tab keeps its groups at Word's widths.
  for (const width of [1280, 1440, 1920]) {
    await page.setViewportSize({ width, height: 800 });
    await expect(toolbar.getByRole("button", { name: "More", exact: true })).toBeHidden();
  }
  await toolbar.getByRole("button", { name: "Hyphenation" }).click();
  const height = () =>
    editor(page).evaluate((host) =>
      [...host.querySelectorAll("p")].reduce((sum, p) => sum + p.getBoundingClientRect().height, 0),
    );
  const before = await height();
  await page.getByRole("menuitemcheckbox", { name: "Automatic" }).click();
  await expect
    .poll(() =>
      editor(page).evaluate((host) => getComputedStyle(host.querySelector("p") as Element).hyphens),
    )
    .toBe("auto");
  expect(
    await page.evaluate(() => window.foliEdit.editor.getDocument().settings?.autoHyphenation),
  ).toBe(true);
  // Measured again: hyphenated lines are fuller (where the browser has an English dictionary:
  // Chromium's and Firefox's), and no paragraph runs past its page's text area.
  if (test.info().project.name.includes("webkit"))
    expect(await height()).toBeLessThanOrEqual(before);
  else await expect.poll(height).toBeLessThan(before);
  const overflow = () =>
    editor(page).evaluate((host) =>
      [...host.querySelectorAll<HTMLElement>("section.foli-page")].some((section) => {
        const bottom = section.getBoundingClientRect().bottom;
        return [...section.querySelectorAll("p")].some(
          (p) => p.getBoundingClientRect().bottom > bottom + 1,
        );
      }),
    );
  expect(await overflow()).toBe(false);
  await toolbar.getByRole("button", { name: "Hyphenation" }).click();
  await page.getByRole("menuitemcheckbox", { name: "None" }).click();
  await expect
    .poll(() =>
      editor(page).evaluate((host) => getComputedStyle(host.querySelector("p") as Element).hyphens),
    )
    .toBe("manual");
  expect(await overflow()).toBe(false);
});

test("the Paragraph dialog's Don't hyphenate keeps a paragraph unhyphenated in a hyphenated document (42.3)", async ({
  page,
}) => {
  await open(
    page,
    ["one", "two"].map((text) => ({ type: "paragraph", content: [{ type: "text", text }] })),
    true,
  );
  await page.getByRole("tab", { name: "Layout" }).click();
  await page.getByRole("button", { name: "Hyphenation" }).click();
  await page.getByRole("menuitemcheckbox", { name: "Automatic" }).click();
  await page.evaluate(() => window.foliEdit.editor.select(2));
  await page.getByRole("tab", { name: "Home" }).click();
  await page.getByRole("button", { name: "Paragraph settings" }).click();
  const dialog = page.getByRole("dialog", { name: "Paragraph" });
  await dialog.getByRole("tab", { name: "Line and Page Breaks" }).click();
  await dialog.getByLabel("Don't hyphenate").check();
  await dialog.getByRole("button", { name: "Close" }).click();
  await expect(dialog).toHaveCount(0);
  const hyphens = () =>
    editor(page).evaluate((host) =>
      [...host.querySelectorAll("p")].map((p) => getComputedStyle(p).hyphens),
    );
  await expect.poll(hyphens).toEqual(["manual", "auto"]);
  await page.keyboard.press("ControlOrMeta+z");
  await expect.poll(hyphens).toEqual(["auto", "auto"]);
});
