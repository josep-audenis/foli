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

/** Opens the second paragraph's `kind`, or the header or footer of page `at` (from 0). */
async function open(
  page: Page,
  kind: string,
  { document = DOCUMENT, url = "?toolbar", tracked = false, at = 1 } = {},
) {
  await page.goto(`/edit.html${url}`);
  await page.waitForFunction(() => "foliEdit" in window);
  const opened = await page.evaluate(
    ([document, what, tracked, at]) => {
      window.foliEdit.load(document as never, tracked);
      const { view } = window.foliEdit;
      if (what === "note") return view.openNote("footnote:1");
      if (what === "text box") return view.openTextBox("textbox:1");
      return view.openStory(what as "header" | "footer", at);
    },
    [document, kind, tracked, at] as const,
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

// With the ribbon: it gives the focus back itself when what had it goes, to the selected tab.
for (const [name, at, item, next] of [
  ["Different first page off", 0, "Different first page", "h1"],
  ["Link to Previous", 1, "Link to previous", "h1"],
] as const) {
  test(`${name}, picked in the ribbon: typing goes on in the header that opens`, async ({
    page,
  }) => {
    const first = section("1") as { headers: Json };
    const document = structuredClone(DOCUMENT) as typeof DOCUMENT & {
      content: { content: { attrs: Json }[] };
      stories: Json;
    };
    if (at === 0) {
      const [paragraph] = document.content.content;
      if (paragraph)
        paragraph.attrs.section = {
          ...first,
          titlePage: true,
          headers: { ...first.headers, first: "hf" },
        };
      document.stories.hf = story("header", "First");
    }
    await open(page, "header", { document, url: "", at });
    await page.keyboard.type("ab");
    await page.getByRole("tab", { name: "Insert", exact: true }).click();
    await page.getByRole("button", { name: "Header", exact: true }).first().click();
    await page.getByRole("menu").getByText(item, { exact: true }).click();
    await expect(page.getByRole("menu")).toHaveCount(0);
    await expect(page.locator(".foli-story-mount [contenteditable=true]")).toBeFocused();
    expect(await page.evaluate(() => window.foliEdit.editor.storyView?.open?.id)).toBe(next);
    await page.keyboard.type("Zq");
    expect(await saved(page)).toContain("Zq");
    await page.keyboard.press("ControlOrMeta+z");
    expect(await saved(page)).not.toContain("Zq");
  });
}

test("No Markup, picked in the ribbon, hides the open note's reference: typing goes on in the document", async ({
  page,
}) => {
  await open(page, "note", { url: "", tracked: true });
  // Tracked: the reference stays, struck.
  expect(await takeAway(page)).toBe("footnote:1");
  await page.getByRole("tab", { name: "Review", exact: true }).click();
  const markup = page.locator("select", { has: page.locator("option[value=final]") }).first();
  // As the pointer picks: the box has the focus while its list is open.
  await markup.dispatchEvent("pointerdown");
  await markup.dispatchEvent("mousedown");
  await markup.focus();
  await markup.selectOption("final");
  await expect(page.locator(".foli-story-mount")).toHaveCount(0);
  await expect(page.getByRole("textbox", { name: "Document" })).toBeFocused();
  await page.keyboard.type("Zq");
  expect(await saved(page)).toContain("Zq");
});

test("a focus the story was owed during a preview is not taken from the find panel later", async ({
  page,
}) => {
  // The footer of the pages after the first, on a second page that the preview does away with.
  const document = {
    ...DOCUMENT,
    section: { ...PAGE, titlePage: true, footers: { first: "f1", default: "f2" } },
    defaults: { paragraph: { spacing: { after: 160, line: 276, lineRule: "auto" } } },
    comments: [],
    content: { type: "doc", content: [paragraph("One")] },
  };
  await open(page, "footer", { document, at: 0 });
  await page.waitForFunction(() => window.foliEdit.editor.navigation !== null);
  await page.keyboard.press("ControlOrMeta+h");
  const query = page.getByLabel("Find what");
  await expect(query).toBeVisible();
  const opened = await page.evaluate(() => {
    const { editor, view, commands } = window.foliEdit;
    view.closeStory();
    const pages = () => window.document.querySelectorAll("section.foli-page").length;
    while (pages() < 2) {
      editor.select(1);
      editor.dispatch(editor.state.tr.split(1));
    }
    view.openStory("footer", 1);
    editor.storyView?.preview?.(commands.applyStyleSet("dense"));
    view.focus();
    return { pages: pages(), open: editor.storyView?.open?.id };
  });
  expect(opened).toEqual({ pages: 1, open: "f2" });
  await expect(page.locator(".foli-story-mount")).toHaveCount(0);
  await query.click();
  await page.keyboard.type("ab");
  await page.evaluate(() => {
    const { editor } = window.foliEdit;
    // All but the first paragraph: no second page any more.
    const { doc, tr } = editor.state;
    editor.dispatch(tr.delete(doc.child(0).nodeSize, doc.content.size));
  });
  await page.keyboard.type("cd");
  await expect(query).toBeFocused();
  await expect(query).toHaveValue("abcd");
  expect(await page.evaluate(() => window.foliEdit.editor.storyView?.open?.id)).toBe("f1");
});
