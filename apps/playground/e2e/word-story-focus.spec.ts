/**
 * Someone else's edit takes away the page's place of the header, footer, note or text box that is
 * open: who is typing in a field outside the pages stays in it, and who was typing in the story
 * goes on in the document.
 */
import { expect, type Page, test } from "@playwright/test";

type Json = Record<string, unknown>;
const text = (value: string): Json => ({ type: "text", text: value });
const paragraph = (value: string, attrs: Json = {}, ...more: Json[]): Json => ({
  type: "paragraph",
  attrs,
  content: [text(value), ...more],
});
const story = (kind: string, value: string): Json => ({
  kind,
  content: { type: "doc", content: [paragraph(value)] },
});
const PAGE = {
  pageSize: { width: 8391, height: 11906 },
  margins: { top: 1440, right: 1000, bottom: 1440, left: 1000, header: 500, footer: 400 },
};
/** A section with a header and a footer of its own. */
const section = (id: string): Json => ({
  ...PAGE,
  headers: { default: `h${id}` },
  footers: { default: `f${id}` },
});

const anchor = (type: string): Json => ({ type, attrs: { id: 0 } });

/** Three paragraphs, each in a section of its own; the second also holds a note, a text box and a comment. */
const DOCUMENT: Json = {
  schemaVersion: 10,
  section: section("3"),
  defaults: { paragraph: { spacing: { after: 0 } } },
  styles: [{ id: "Normal", type: "paragraph", name: "Normal", isDefault: true }],
  numbering: { abstracts: [], instances: [] },
  comments: [{ id: 0, author: "Ana", content: [paragraph("Which two?")] }],
  content: {
    type: "doc",
    content: [
      paragraph("One", { section: section("1") }),
      paragraph(
        "Two",
        { section: section("2") },
        anchor("commentStart"),
        text("noted"),
        anchor("commentEnd"),
        anchor("commentReference"),
        { type: "noteReference", attrs: { story: "footnote:1" } },
        { type: "textBox", attrs: { story: "textbox:1", width: 1905000, height: 762000 } },
      ),
      paragraph("Three"),
    ],
  },
  stories: {
    ...Object.fromEntries(
      ["1", "2", "3"].flatMap((id) => [
        [`h${id}`, story("header", `Head ${id}`)],
        [`f${id}`, story("footer", `Foot ${id}`)],
      ]),
    ),
    "footnote:1": story("footnote", "Note"),
    "textbox:1": story("textBox", "Boxed"),
  },
};

/** Opens the second paragraph's `kind`. */
async function open(page: Page, kind: string) {
  await page.goto("/edit.html?toolbar");
  await page.waitForFunction(() => "foliEdit" in window);
  const opened = await page.evaluate(
    ([document, what]) => {
      window.foliEdit.load(document as never);
      const { view } = window.foliEdit;
      if (what === "note") return view.openNote("footnote:1");
      if (what === "text box") return view.openTextBox("textbox:1");
      return view.openStory(what as "header" | "footer", 1);
    },
    [DOCUMENT, kind] as const,
  );
  expect(opened).toBe(true);
  await expect(page.locator(".foli-story-mount [contenteditable=true]")).toBeFocused();
}

/** The second paragraph deleted, as when a change of someone else's arrives; the story open then. */
async function takeAway(page: Page): Promise<string | null> {
  await page.evaluate(() => {
    const { editor } = window.foliEdit;
    const from = editor.state.doc.child(0).nodeSize;
    editor.dispatch(editor.state.tr.delete(from, from + editor.state.doc.child(1).nodeSize));
  });
  return page.evaluate(() => window.foliEdit.editor.storyView?.open?.id ?? null);
}
const saved = (page: Page) =>
  page.evaluate(() => JSON.stringify(window.foliEdit.editor.getDocument()));

for (const [kind, next] of [
  ["header", "h3"],
  ["footer", "f3"],
  ["note", null],
  ["text box", null],
] as const) {
  test(`${kind}: typing in the find panel stays there`, async ({ page }) => {
    await open(page, kind);
    // The panel hears its keys once it is drawn for the document just loaded.
    await page.waitForFunction(() => window.foliEdit.editor.navigation !== null);
    await page.keyboard.press("ControlOrMeta+h");
    const query = page.getByLabel("Find what");
    await query.click();
    await page.keyboard.type("ab");
    expect(await takeAway(page)).toBe(next);
    await page.keyboard.type("cd");
    await expect(query).toBeFocused();
    await expect(query).toHaveValue("abcd");
    expect(await saved(page)).not.toContain("cd");
  });

  test(`${kind}: a reply whose comment goes too leaves the focus in the document`, async ({
    page,
  }) => {
    await open(page, kind);
    const pane = page.locator("#comments");
    await pane.getByRole("button", { name: "Reply" }).click();
    await expect(pane.getByRole("textbox")).toBeFocused();
    expect(await takeAway(page)).toBe(next);
    await expect(pane.getByRole("textbox")).toHaveCount(0);
    await expect(
      next
        ? page.locator(".foli-story-mount [contenteditable=true]")
        : page.getByRole("textbox", { name: "Document" }),
    ).toBeFocused();
  });

  test(`${kind}: typing in it goes on in the document`, async ({ page }) => {
    await open(page, kind);
    await page.keyboard.type("ab");
    expect(await takeAway(page)).toBe(next);
    await page.keyboard.type("Zq");
    const story = page.locator(".foli-story-mount");
    await (next
      ? expect(story).toContainText("Zq")
      : expect(page.getByRole("textbox", { name: "Document" })).toBeFocused());
    expect(await saved(page)).toContain("Zq");
  });
}
