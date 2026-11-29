/**
 * Phase 38: a document's languages in the DOM (38.1), on the editing page (`/edit.html`).
 */
import { expect, type Page, test } from "@playwright/test";

type Json = Record<string, unknown>;

const editor = (page: Page) => page.getByRole("textbox", { name: "Document" });

const lang = (value: string): Json => ({ type: "lang", attrs: { value } });

/** Opens the editing page on `content`, Normal in British English over Catalan defaults. */
async function open(page: Page, content: Json[]): Promise<void> {
  await page.goto("/edit.html?toolbar");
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
