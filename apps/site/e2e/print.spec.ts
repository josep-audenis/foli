import { readFileSync } from "node:fs";
import { expect, test } from "@playwright/test";

// The try page prints the pages only (42.2): a sheet per page at its section's size, nothing of
// the page around them (no title bar's sheet, no window-high clipping). Chromium only:
// `page.pdf()` is Chromium's.

const CORPUS = new URL("../../../corpus/word/", import.meta.url);

/** Each sheet's size in points, as the PDF's page dictionaries give it. */
const sheets = (pdf: Buffer) =>
  [...pdf.toString("latin1").matchAll(/\/MediaBox\s*\[\s*0\s+0\s+([\d.]+)\s+([\d.]+)\s*\]/g)].map(
    ([, width, height]) => [Math.round(Number(width)), Math.round(Number(height))],
  );

for (const name of ["04-board-report.docx", "08-newsletter.docx"])
  test(`${name}: the try page prints one sheet per page, each its section's size`, async ({
    page,
    browserName,
  }) => {
    test.skip(browserName !== "chromium", "page.pdf() is Chromium's");
    await page.goto("/test/");
    await page.locator(".foli-page").first().waitFor();
    await page.locator('input[type="file"]').setInputFiles({
      name,
      mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
      buffer: readFileSync(new URL(name, CORPUS)),
    });
    await page.locator(".foli-title-name", { hasText: name }).waitFor();
    const pages = page.locator(".try-current .foli-page");
    // The pages laid out: the count stops changing.
    let count = 0;
    await expect
      .poll(async () => {
        const now = await pages.count();
        const settled = now === count;
        count = now;
        return settled;
      })
      .toBe(true);
    // Each page's size in points at 100% (96 px to the inch, 72 points).
    const zoom = await page.evaluate(() => {
      const first = document.querySelector<HTMLElement>(".try-current .foli-page");
      return first ? first.getBoundingClientRect().width / first.offsetWidth : 1;
    });
    const expected = await pages.evaluateAll(
      (all, z) =>
        all.map((p) => {
          const r = p.getBoundingClientRect();
          return [Math.round(((r.width / z) * 72) / 96), Math.round(((r.height / z) * 72) / 96)];
        }),
      zoom,
    );
    expect(expected.some(([w, h]) => (w ?? 0) > (h ?? 0))).toBe(true);
    const printed = sheets(await page.pdf({ preferCSSPageSize: true, printBackground: true }));
    expect(printed).toHaveLength(expected.length);
    // Within a point: the page boxes are snapped to whole pixels on screen.
    printed.forEach(([width, height], i) => {
      expect(Math.abs((width ?? 0) - (expected[i]?.[0] ?? 0))).toBeLessThanOrEqual(1);
      expect(Math.abs((height ?? 0) - (expected[i]?.[1] ?? 0))).toBeLessThanOrEqual(1);
    });
  });
