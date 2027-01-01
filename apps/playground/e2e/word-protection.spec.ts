/**
 * A protected document (Phase 56) on the editing page with the ribbon (`/edit.html?toolbar&ribbon`):
 * a form takes input in its fields alone, from the keyboard, the clipboard and a drop, and Tab
 * goes from one to the next, through text boxes; Restrict Editing starts and stops it from the
 * keyboard; axe on the pane; a narrow window and right to left.
 */
import AxeBuilder from "@axe-core/playwright";
import { expect, type Page, test } from "@playwright/test";

type Json = Record<string, unknown>;
const PROTECTION = "foli:protection";
const editor = (page: Page) => page.getByRole("textbox", { name: "Document" });
const pane = (page: Page) => page.getByRole("region", { name: "Restrict Editing" });

const text = (value: string): Json => ({ type: "text", text: value });
const field = (id: string, value: string): Json[] => [
  { type: "controlStart", attrs: { id } },
  text(value),
  { type: "controlEnd", attrs: { id } },
];
const p = (...content: Json[]): Json => ({ type: "paragraph", content });
const story = (kind: string, ...content: Json[]) => ({ kind, content: { type: "doc", content } });
const edit = (kind: string) =>
  `<w:documentProtection w:edit="${kind}" w:enforcement="1" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>`;

const form = (kind: string | null): Json => ({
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
  content: {
    type: "doc",
    content: [
      p(text("Name: "), ...field("name", "Ann"), text(" here")),
      p(text("Box: "), {
        type: "textBox",
        attrs: { story: "b1", width: 2_000_000, height: 600_000 },
      }),
      p(text("City: "), ...field("city", "Rome")),
      p(text("The end")),
    ],
  },
  stories: {
    h1: story("header", p(text("Head "), ...field("head", "left"))),
    b1: story("textBox", p(text("In "), ...field("box", "the box"))),
  },
  controls: {
    name: { kind: "text", alias: "Name" },
    city: { kind: "text", alias: "City" },
    head: { kind: "text" },
    box: { kind: "text" },
    ...(kind ? { [PROTECTION]: { kind: "other", ext: edit(kind) } } : {}),
  },
});

async function open(page: Page, document: Json, query = "?ribbon"): Promise<void> {
  await page.goto(`/edit.html${query}`);
  await page.waitForFunction(() => "foliEdit" in window);
  await page.evaluate((doc) => window.foliEdit.load(doc as never), document);
  await editor(page).focus();
}
const body = (page: Page) => page.evaluate(() => window.foliEdit.editor.state.doc.textContent);
const boxText = (page: Page) =>
  page.evaluate(() => JSON.stringify(window.foliEdit.editor.getDocument().stories?.b1 ?? {}));
const selected = (page: Page) => page.evaluate(() => String(getSelection()));
const caret = (page: Page, pos: number) =>
  page.evaluate((at) => window.foliEdit.editor.select(at), pos);

test("a form takes typing, pasting and deleting in its fields alone", async ({
  page,
  browserName,
}) => {
  await open(page, form("forms"));
  await caret(page, 2);
  await page.keyboard.type("x");
  await page.keyboard.press("Enter");
  await page.keyboard.press("Delete");
  await page.keyboard.press("ControlOrMeta+b");
  expect(await body(page)).toBe("Name: Ann hereBox: City: RomeThe end");
  // Selecting and copying all of it stays possible.
  await page.keyboard.press("ControlOrMeta+a");
  expect(await selected(page)).toContain("Name: Ann here");
  await page.keyboard.press("Backspace");
  expect(await body(page)).toBe("Name: Ann hereBox: City: RomeThe end");
  // Firefox gives a clipboard event made by a page no data: there the page's own text is copied.
  const copies = browserName === "firefox";
  const word = copies ? "Name:" : "PASTED";
  if (copies) {
    await page.evaluate(() => window.foliEdit.editor.select(1, 6));
    await page.keyboard.press("ControlOrMeta+c");
  }
  const paste = () =>
    copies
      ? page.keyboard.press("ControlOrMeta+v")
      : editor(page).evaluate((host) => {
          const data = new DataTransfer();
          data.setData("text/plain", "PASTED");
          host.dispatchEvent(
            new ClipboardEvent("paste", { clipboardData: data, bubbles: true, cancelable: true }),
          );
        });
  await caret(page, 3);
  await paste();
  expect(await body(page)).toBe("Name: Ann hereBox: City: RomeThe end");
  await caret(page, 9);
  await paste();
  await expect.poll(() => body(page)).toContain(`A${word}nn`);
  await page.keyboard.press("ControlOrMeta+z");
  await page.keyboard.type("bc");
  expect(await body(page)).toContain("Name: Abcnn here");
});

test("Tab and Shift+Tab go through the fields, a text box's too", async ({ page }) => {
  await open(page, form("forms"));
  await caret(page, 1);
  await page.keyboard.press("Tab");
  await expect.poll(() => selected(page)).toBe("Ann");
  await page.keyboard.type("Eve");
  await page.keyboard.press("Tab");
  await expect.poll(() => selected(page)).toBe("the box");
  await page.keyboard.type("a crate");
  await expect.poll(() => boxText(page)).toContain("a crate");
  await page.keyboard.press("Tab");
  await expect.poll(() => selected(page)).toBe("Rome");
  await page.keyboard.press("Tab");
  await expect.poll(() => selected(page)).toBe("Eve");
  await page.keyboard.press("Shift+Tab");
  await expect.poll(() => selected(page)).toBe("Rome");
  await page.keyboard.press("Shift+Tab");
  await expect.poll(() => selected(page)).toBe("a crate");
  await page.keyboard.press("Shift+Tab");
  await expect.poll(() => selected(page)).toBe("Eve");
  expect(await body(page)).toBe("Name: Eve hereBox: City: RomeThe end");
});

test("a drop outside a field changes nothing", async ({ page }) => {
  await open(page, form("forms"));
  const end = await editor(page).getByText("The end").boundingBox();
  await editor(page).evaluate((host, box) => {
    const data = new DataTransfer();
    data.setData("text/plain", "DROPPED");
    const at = { clientX: (box?.x ?? 0) + 4, clientY: (box?.y ?? 0) + 4 };
    const init = { dataTransfer: data, bubbles: true, cancelable: true, ...at };
    host.dispatchEvent(new DragEvent("dragover", init));
    host.dispatchEvent(new DragEvent("drop", init));
  }, end);
  expect(await body(page)).toBe("Name: Ann hereBox: City: RomeThe end");
});

test("read only and comments refuse typing; tracked changes track it", async ({ page }) => {
  for (const kind of ["readOnly", "comments"]) {
    await open(page, form(kind));
    await caret(page, 9);
    await page.keyboard.type("x");
    await page.keyboard.press("Backspace");
    expect(await body(page)).toBe("Name: Ann hereBox: City: RomeThe end");
  }
  await open(page, form("trackedChanges"));
  await caret(page, 9);
  await page.keyboard.type("x");
  await expect(editor(page).locator("ins")).toHaveText("x");
});

test("Restrict Editing starts and stops a form's protection from the keyboard", async ({
  page,
}) => {
  await open(page, form(null));
  await page.getByRole("tab", { name: "Review" }).click();
  await page.getByRole("button", { name: "Restrict Editing" }).press("Enter");
  await expect(pane(page)).toBeVisible();
  const results = await new AxeBuilder({ page }).include(".foli-restrict").analyze();
  expect(results.violations).toEqual([]);
  const first = pane(page).getByRole("radio", { name: "No changes (read only)" });
  await first.focus();
  // Down to the last: WebKit does not go round.
  for (let i = 0; i < 3; i++) await page.keyboard.press("ArrowDown");
  await expect(pane(page).getByRole("radio", { name: "Filling in forms" })).toBeChecked();
  await page.keyboard.press("Tab");
  await page.keyboard.type("Secret1");
  await page.keyboard.press("Tab");
  await page.keyboard.type("Secret2");
  await page.keyboard.press("Enter");
  await expect(pane(page).getByRole("alert")).toHaveText("The passwords are not the same.");
  await pane(page).getByLabel("Password again").fill("Secret1");
  await page.keyboard.press("Enter");
  const password = pane(page).getByLabel("Password", { exact: true });
  await expect(password).toBeFocused({ timeout: 15_000 });
  expect(
    await page.evaluate(() => JSON.stringify(window.foliEdit.editor.getDocument())),
  ).not.toContain("Secret1");
  await password.fill("wrong");
  await page.keyboard.press("Enter");
  await expect(pane(page).getByRole("alert")).toHaveText("The password is incorrect.", {
    timeout: 15_000,
  });
  await password.fill("Secret1");
  await page.keyboard.press("Enter");
  await expect(pane(page).getByRole("button", { name: "Start protection" })).toBeVisible({
    timeout: 15_000,
  });
  await page.keyboard.press("Escape");
  await expect(pane(page)).toHaveCount(0);
});

test("the pane fits a narrow window, right to left too", async ({ page }) => {
  await page.setViewportSize({ width: 390, height: 700 });
  for (const dir of ["ltr", "rtl"]) {
    await open(page, form(null));
    await page.evaluate((value) => {
      document.documentElement.dir = value;
    }, dir);
    await page.getByRole("tab", { name: "Review" }).click();
    const more = page.getByRole("button", { name: "More", exact: true });
    if (await more.isVisible()) await more.click();
    await page.getByRole("button", { name: "Restrict Editing" }).click();
    const start = pane(page).getByRole("button", { name: "Start protection" });
    await start.scrollIntoViewIfNeeded();
    const box = await start.boundingBox();
    expect(box && box.x >= 0 && box.x + box.width <= 390).toBe(true);
  }
});
