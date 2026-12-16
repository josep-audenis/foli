/**
 * Broken pictures (44.5): a picture whose image cannot be shown (no resource the editor can
 * reach, an address that fails, a format the browser cannot draw) is Word's broken picture, a
 * box at its size with an icon and "This image cannot be displayed", named by its alt text; the
 * view warns once per resource. `exportPdf` prints the same box (Chromium: `page.pdf()`).
 */
import { exportPdf } from "@folijs/pdf";
import { expect, type Page, test } from "@playwright/test";

const editor = (page: Page) => page.getByRole("textbox", { name: "Document" });

const picture = (resource: string, alt: string) => ({
  type: "picture",
  attrs: { resource, alt, width: 914400, height: 457200 },
});

const DOCUMENT = {
  schemaVersion: 5,
  section: {},
  defaults: {},
  styles: [{ id: "Normal", type: "paragraph", name: "Normal", isDefault: true }],
  numbering: { abstracts: [], instances: [] },
  comments: [],
  resources: {
    fails: { contentType: "image/png", url: "https://foli.test/missing.png" },
    unsupported: { contentType: "image/x-emf", data: "data:image/x-emf;base64,AQAAAGwAAAA=" },
    none: { contentType: "image/png", part: "word/media/image1.png" },
  },
  content: {
    type: "doc",
    content: [
      {
        type: "paragraph",
        content: [
          { type: "text", text: "A " },
          picture("fails", "Sales chart"),
          picture("unsupported", "Old logo"),
          picture("none", "Team photo"),
        ],
      },
    ],
  },
};

test("a picture that cannot be shown is Word's broken picture, warned of once", async ({
  page,
}) => {
  const warnings: string[] = [];
  page.on("console", (message) => {
    if (message.type() === "warning" && message.text().includes("cannot be displayed"))
      warnings.push(message.text());
  });
  await page.route("https://foli.test/**", (route) => route.fulfill({ status: 404 }));
  await page.goto("/edit.html");
  await page.waitForFunction(() => "foliEdit" in window);
  await page.evaluate((document) => window.foliEdit.load(document as never), DOCUMENT);
  const broken = editor(page).locator("[data-foli-broken][data-foli-picture]");
  await expect(broken).toHaveCount(3);
  const boxes = await broken.evaluateAll((elements) =>
    elements.map((element) => {
      const rect = element.getBoundingClientRect();
      return {
        key: element.getAttribute("data-foli-picture"),
        name: element.getAttribute("aria-label"),
        words: element.shadowRoot?.textContent,
        size: [Math.round(rect.width), Math.round(rect.height)],
      };
    }),
  );
  expect(boxes).toEqual([
    { key: "fails", name: "Sales chart", words: "✕This image cannot be displayed", size: [96, 48] },
    {
      key: "unsupported",
      name: "Old logo",
      words: "✕This image cannot be displayed",
      size: [96, 48],
    },
    { key: "none", name: "Team photo", words: "✕This image cannot be displayed", size: [96, 48] },
  ]);
  // A clone (a header, a note, a repeated row is drawn from one) keeps its icon and words.
  expect(
    await broken.first().evaluate((e) => (e.cloneNode(true) as Element).shadowRoot?.textContent),
  ).toBe("✕This image cannot be displayed");
  // Named by its alt text for screen readers.
  await expect(editor(page).getByRole("img", { name: "Sales chart" })).toBeVisible();
  // Not the paragraph's text, and the document unchanged.
  expect(await editor(page).locator("p").first().textContent()).toBe("A ");
  const json = await page.evaluate(() =>
    JSON.stringify(window.foliEdit.editor.getDocument().content),
  );
  expect(json).toContain('"resource":"fails"');
  // Text typed next to them draws the line again: no second warning.
  await editor(page)
    .locator("p")
    .first()
    .click({ position: { x: 2, y: 4 } });
  await page.keyboard.press("Home");
  await page.keyboard.type("B");
  await expect
    .poll(() =>
      editor(page)
        .locator("p")
        .first()
        .evaluate((p) => p.textContent),
    )
    .toBe("BA ");
  await expect(broken).toHaveCount(3);
  expect(warnings).toHaveLength(3);
  // A broken picture still selects and resizes as any picture.
  await broken.first().click();
  await expect(editor(page).locator("[data-foli-picture-selected]")).toHaveCount(1);
});

test("exportPdf prints the same box", async ({ context, browserName }) => {
  test.skip(browserName !== "chromium", "page.pdf() is Chromium's");
  const printing = await context.newPage();
  await printing.route("**/*", (route) => route.abort());
  let pdf: Uint8Array;
  try {
    ({ pdf } = await exportPdf(DOCUMENT as never, { page: printing }));
  } finally {
    await printing.close();
  }
  const reading = await context.newPage();
  await reading.goto("/word.html");
  await reading.waitForFunction(() => "foliWord" in window);
  const contents = await reading.evaluate(
    (data) =>
      (
        window as unknown as {
          foliWord: { readPdf(d: string): Promise<{ pages: { text: string }[] }> };
        }
      ).foliWord.readPdf(data),
    Buffer.from(pdf).toString("base64"),
  );
  const text = contents.pages[0]?.text.replace(/\s+/g, " ") ?? "";
  expect(text.split("This image cannot be displayed").length - 1).toBe(3);
});
