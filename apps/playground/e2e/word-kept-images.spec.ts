/**
 * An imported document's images kept with it (46.4): shown after a reload and to a second
 * person, and exported without the package they came in; over the budget, reported and still
 * shown in the tab that opened the file.
 */
import { readFileSync } from "node:fs";
import { importDocx } from "@folijs/docx";
import { expect, type Locator, type Page, test } from "@playwright/test";

const FILE = new URL("../../../corpus/word/07-picture-report.docx", import.meta.url);
/** Its pictures, in line and floating. */
const PICTURES = 5;

/** The pictures of `host` whose image is drawn. */
const drawn = (host: Locator) =>
  host
    .locator("img[data-foli-picture]")
    .evaluateAll(
      (images) =>
        (images as HTMLImageElement[]).filter((img) => img.complete && img.naturalWidth > 0).length,
    );

async function open(page: Page, url: string): Promise<void> {
  await page.goto(url);
  await page.waitForFunction(() => "foliEdit" in window || "foliCollab" in window);
  await page
    .getByLabel("Open a .docx")
    .setInputFiles({ name: "07.docx", mimeType: "", buffer: readFileSync(FILE) });
}

/** The images of a .docx, as sizes: every one of its pictures', in order. */
async function imagesOf(bytes: Uint8Array): Promise<(number | undefined)[]> {
  const { document } = await importDocx(bytes);
  const out: (number | undefined)[] = [];
  JSON.stringify(document.content, (_key, value) => {
    if (value?.type === "picture") out.push(document.resources?.[value.attrs.resource]?.size);
    return value;
  });
  return out;
}

test("after a reload the pictures show, and export without the package", async ({ page }) => {
  const editor = page.getByRole("textbox", { name: "Document" });
  await open(page, "/edit.html?toolbar&keep");
  await expect.poll(() => drawn(editor)).toBe(PICTURES);
  await expect(page.locator("#images")).toHaveText("");
  // Kept once the edit is: what the reload opens has both.
  await editor.locator("p").first().click();
  await page.keyboard.type("Kept ");
  await expect
    .poll(async () => {
      await page.waitForTimeout(400);
      await page.reload();
      await page.waitForFunction(() => "foliEdit" in window);
      await page.waitForTimeout(200);
      return editor.innerText();
    })
    .toContain("Kept ");
  await expect.poll(() => drawn(editor)).toBe(PICTURES);
  const saved = await page.evaluate(() => window.foliEdit.saveDocx());
  expect(await imagesOf(Buffer.from(saved, "base64"))).toEqual(await imagesOf(readFileSync(FILE)));
});

test("a second person sees an imported document's pictures, and exports them", async ({ page }) => {
  await open(page, "/collab.html");
  for (const id of ["#ann", "#bob"])
    await expect.poll(() => drawn(page.locator(id))).toBe(PICTURES);
  // A picture Ann adds reaches Bob.
  await page.evaluate(async () => {
    const { insertPicture } = (await import(
      "/@id/@folijs/core" as string
    )) as typeof import("@folijs/core");
    const canvas = document.createElement("canvas");
    canvas.width = canvas.height = 4;
    const [ann] = window.foliCollab.editors();
    ann?.select(1);
    ann?.run(
      insertPicture({
        contentType: "image/png",
        data: canvas.toDataURL("image/png"),
        width: 95250,
        height: 95250,
        alt: "A dot",
      }),
    );
  });
  await expect.poll(() => drawn(page.locator("#bob"))).toBe(PICTURES + 1);
  const saved = await page.evaluate(() => window.foliCollab.saveDocx(1));
  const images = await imagesOf(Buffer.from(saved, "base64"));
  expect(images).toHaveLength(PICTURES + 1);
  expect(images.slice(1)).toEqual(await imagesOf(readFileSync(FILE)));
});

test("images over the budget are named, and still show in the tab that opened them", async ({
  page,
}) => {
  await open(page, "/edit.html?toolbar&keep&image-budget=100");
  const editor = page.getByRole("textbox", { name: "Document" });
  await expect(page.locator("#images")).toContainText("over-budget");
  await expect.poll(() => drawn(editor)).toBe(PICTURES);
});
