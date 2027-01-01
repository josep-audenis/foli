/**
 * Pagination benchmarks (Phase 5.7): initial layout, keystroke-to-paint and full re-flow for
 * documents of 1 to 200 pages, in each engine. Not part of `pnpm check` or `pnpm test:e2e`:
 * run with `pnpm bench:layout` (`pnpm bench` runs the 100- and 200-section documents and compares
 * them with a baseline) and read docs/benchmarks.md for the method.
 */

import { expect, type Page, test } from "@playwright/test";
import { benchDocument, loadTestFont, routeTestFont, wordyDocument } from "../e2e/fixtures.js";

const SIZES = [1, 10, 50, 100, 200];
/** Every size with paragraphs; 100 sections also with each section's paragraphs as a list (7.4). */
const CASES = [
  ...SIZES.map((sections) => ({ sections, lists: false, remote: 0 })),
  { sections: 100, lists: true, remote: 0 },
  // Three others typing at once (22.12): four clients, remote steps arriving between the keys.
  { sections: 50, lists: false, remote: 3 },
];
const MOUNTS = 5;
const TYPED = "the quick brown fox jumps over the lazy dog ".repeat(2);
const ENTERS = 40;
/** Even: as many re-flows into the other font as back into the test font. */
const REFLOWS = 6;

const median = (values: number[]) => percentile(values, 50);
function percentile(values: number[], p: number): number {
  const sorted = [...values].sort((a, b) => a - b);
  return sorted[Math.min(sorted.length - 1, Math.ceil((p / 100) * sorted.length) - 1)] ?? NaN;
}
const round = (value: number) => Math.round(value * 10) / 10;

test.describe.configure({ mode: "serial" });

/**
 * Types `count` keys with `press` and gives each one's times.
 */
async function keysOf(page: Page, press: () => Promise<void>, count: number) {
  let last: number | undefined;
  const samples: { seq: number; handlerMs: number; paintMs: number }[] = [];
  for (let i = 0; i < count; i++) {
    // Real keys arrive at any point of a frame; pressed right after a paint they would
    // always wait a whole frame. 40-56 ms apart, about a fast typist's pace.
    await page.waitForTimeout(40 + ((i * 7) % 17));
    await press();
    const sample = await page.evaluate(() => window.foliBench.lastKey());
    // One keydown per press, read after it: not the previous key's sample again.
    if (last !== undefined) expect(sample.seq).toBe(last + 1);
    last = sample.seq;
    samples.push(sample);
  }
  return samples;
}

// 48.5: typing with all that reads the document at each key on the screen: the ribbon and the
// status bar, whose word count took 9 of a key's 16 ms on this document. It has 67 500 words.
test("61-page document in the whole editor", async ({ page, browserName }) => {
  test.setTimeout(120_000);
  await routeTestFont(page);
  await page.goto("/bench.html");
  await loadTestFont(page);
  const json = wordyDocument(67_500);
  const mount = await page.evaluate((doc) => window.foliBench.mount(doc, 0, true), json);
  await expect(page.getByRole("tab", { name: "Home", exact: true })).toBeVisible();
  await expect(page.getByRole("button", { name: /^67[,.\s]?\d{3} words$/ })).toBeVisible();
  await page
    .locator('[role="textbox"] p')
    .first()
    .click({ position: { x: 2, y: 4 } });
  let at = 0;
  const typed = await keysOf(page, () => page.keyboard.type(TYPED[at++] ?? ""), TYPED.length);
  const count = await page.evaluate(() => window.foliBench.wordCount());
  const size = () => page.locator('[role="textbox"]').evaluate((e) => e.textContent?.length ?? 0);
  const before = await size();
  const pastes: number[] = [];
  // Firefox gives a clipboard event made by a page no data.
  if (browserName !== "firefox") {
    for (let i = 0; i < 10; i++) pastes.push(await page.evaluate(() => window.foliBench.paste()));
    // They did arrive (else this measured nothing).
    expect(await size()).toBeGreaterThan(before + 2000);
  }
  const result = {
    bench: "editor",
    browser: browserName,
    pages: mount.pages,
    words: count.words,
    typeHandlerP50: round(median(typed.map((s) => s.handlerMs))),
    typePaintP50: round(median(typed.map((s) => s.paintMs))),
    typePaintP95: round(
      percentile(
        typed.map((s) => s.paintMs),
        95,
      ),
    ),
    wordCountMs: Math.round(count.ms * 1000) / 1000,
    ...(pastes.length ? { pasteP50: round(median(pastes)) } : {}),
  };
  console.log(`BENCH ${JSON.stringify(result)}`);
  test.info().annotations.push({ type: "bench", description: JSON.stringify(result) });
  expect(count.ms).toBeLessThan(1);
});

// 56: a key in a document of 3,000 tracked changes, in the line, in balloons and with the Reviewing Pane
// open; the pane and Check Accessibility opened on it.
test("3,000 tracked changes in the whole editor", async ({ page, browserName }) => {
  test.setTimeout(120_000);
  await page.setViewportSize({ width: 1600, height: 900 });
  await routeTestFont(page);
  await page.goto("/bench.html");
  await loadTestFont(page);
  const date = "2026-12-01T10:00:00Z";
  let id = 0;
  const mark = (type: string, more = {}) => ({
    type,
    attrs: { id: ++id, author: id % 2 ? "Ana" : "Bo", date, ...more },
  });
  const text = (value: string, ...marks: object[]) => ({ type: "text", text: value, marks });
  const words = "the quick brown fox jumps over the lazy dog ".repeat(4);
  const font = { type: "font", attrs: { ascii: "Foli Test", hAnsi: "Foli Test" } };
  const json = {
    schemaVersion: 20,
    settings: {},
    section: {
      pageSize: { width: 11906, height: 16838 },
      margins: { top: 1440, right: 1440, bottom: 1440, left: 1440, header: 708, footer: 708 },
    },
    defaults: {},
    styles: [
      {
        id: "Normal",
        type: "paragraph",
        name: "Normal",
        isDefault: true,
        run: [font, { type: "fontSize", attrs: { value: 22 } }],
      },
    ],
    numbering: { abstracts: [], instances: [] },
    comments: [],
    content: {
      type: "doc",
      content: Array.from({ length: 1000 }, () => ({
        type: "paragraph",
        content: [
          text(words),
          text("added here ", mark("insertion")),
          text("taken out ", mark("deletion")),
          text("bold", { type: "bold" }, mark("formatChange", { previous: [] })),
        ],
      })),
    },
  };
  const mount = await page.evaluate((doc) => window.foliBench.mount(doc, 0, true), json);
  const first = page.locator('[role="textbox"] p').first();
  const keys = async () => {
    await first.click({ position: { x: 2, y: 4 } });
    let at = 0;
    const typed = await keysOf(page, () => page.keyboard.type(TYPED[at++] ?? ""), 44);
    return {
      handlerP50: round(median(typed.map((s) => s.handlerMs))),
      paintP50: round(median(typed.map((s) => s.paintMs))),
    };
  };
  const result: Record<string, unknown> = {
    bench: "review",
    browser: browserName,
    pages: mount.pages,
    changes: id,
    line: await keys(),
  };
  await page.getByRole("tab", { name: "Review" }).click();
  const opened = async (button: string, region: string) => {
    await page.getByRole("button", { name: button, exact: true }).click();
    await expect(page.getByRole("region", { name: region })).toBeVisible();
    return page.evaluate(
      (name) =>
        new Promise<number>((done) => {
          const press = () =>
            [...document.querySelectorAll("button")]
              .find((b) => (b.getAttribute("aria-label") ?? b.textContent) === name)
              ?.click();
          press();
          requestAnimationFrame(() =>
            requestAnimationFrame(() => {
              const start = performance.now();
              press();
              requestAnimationFrame(() => setTimeout(() => done(performance.now() - start)));
            }),
          );
        }),
      button,
    );
  };
  // What the release before this phase has not.
  if (await page.getByRole("button", { name: "Reviewing Pane", exact: true }).count()) {
    result.paneOpen = round(await opened("Reviewing Pane", "Reviewing Pane"));
    result.pane = await keys();
    await page.getByRole("button", { name: "Reviewing Pane", exact: true }).click();
    result.accessibilityOpen = round(await opened("Check Accessibility", "Accessibility"));
    await page.getByRole("button", { name: "Check Accessibility", exact: true }).click();
    await page.getByRole("button", { name: "Show Markup", exact: true }).click();
    await page.getByRole("menuitemcheckbox", { name: "Show revisions in balloons" }).click();
    result.balloons = await keys();
  }
  console.log(`BENCH ${JSON.stringify(result)}`);
  test.info().annotations.push({ type: "bench", description: JSON.stringify(result) });
});

// 52.6: the undo list, a paste given another look and the search for a command, on the same document:
// none reads it.
test("undo list, paste options and search in the whole editor", async ({ page, browserName }) => {
  test.setTimeout(120_000);
  await routeTestFont(page);
  await page.goto("/bench.html");
  await loadTestFont(page);
  const json = wordyDocument(67_500);
  const mount = await page.evaluate((doc) => window.foliBench.mount(doc, 0, "titled"), json);
  await page
    .locator('[role="textbox"] p')
    .first()
    .click({ position: { x: 2, y: 4 } });
  await page.evaluate(() => window.foliBench.steps(100));
  const undo: number[] = [];
  const opened: number[] = [];
  const typed: number[] = [];
  const switched: number[] = [];
  for (let i = 0; i < 10; i++) {
    undo.push(await page.evaluate(() => window.foliBench.menu("Undo back to")));
    const search = await page.evaluate(() => window.foliBench.search("table"));
    expect(search.found).toBeGreaterThan(5);
    opened.push(search.open);
    typed.push(search.type);
  }
  if (browserName !== "firefox") {
    await page.evaluate(() => window.foliBench.paste());
    for (const mode of ["text", "source", "merge", "styles", "text", "source"] as const)
      switched.push(await page.evaluate((to) => window.foliBench.switchPaste(to), mode));
  }
  const result = {
    bench: "faster",
    browser: browserName,
    pages: mount.pages,
    undoListP50: round(median(undo)),
    searchOpenP50: round(median(opened)),
    searchTypeP50: round(median(typed)),
    ...(switched.length ? { switchPasteP50: round(median(switched)) } : {}),
  };
  console.log(`BENCH ${JSON.stringify(result)}`);
  test.info().annotations.push({ type: "bench", description: JSON.stringify(result) });
});

// 50.7: a style changed draws and measures again only the blocks that use it, Heading 2 one in
// fourteen of them; changed back, so its heights and pages are the same ones at every other.
test("a style changed in a 100-section document", async ({ page, browserName }) => {
  test.setTimeout(120_000);
  await routeTestFont(page);
  await page.goto("/bench.html");
  await loadTestFont(page);
  await page.evaluate((doc) => window.foliBench.mount(doc, 0), benchDocument(100));
  const result: Record<string, unknown> = { bench: "restyle", browser: browserName, sections: 100 };
  for (const name of ["Heading2", "Normal"]) {
    const runs: { ms: number; drawn: number }[] = [];
    for (let i = 0; i < 10; i++)
      runs.push(
        await page.evaluate(([style, n]) => window.foliBench.restyle(style, n % 2 === 0), [
          name,
          i,
        ] as const),
      );
    result[name] = { ms: round(median(runs.map((run) => run.ms))), drawn: runs[2]?.drawn };
  }
  console.log(`BENCH ${JSON.stringify(result)}`);
  test.info().annotations.push({ type: "bench", description: JSON.stringify(result) });
});

// 55: a theme or a style set chosen draws the whole document again; shown under the pointer, twice.
for (const sections of [72, 357])
  test(`a theme and a style set, ${sections * 14} paragraphs`, async ({ page, browserName }) => {
    test.setTimeout(300_000);
    await routeTestFont(page);
    await page.goto("/bench.html");
    await loadTestFont(page);
    await page.evaluate((doc) => window.foliBench.mount(doc, 0, true), benchDocument(sections));
    const result: Record<string, unknown> = { bench: "theme", browser: browserName, sections };
    for (const what of ["colors", "fonts", "set"] as const)
      for (const shown of [false, true]) {
        const runs: { ms: number; back: number }[] = [];
        for (let i = 0; i < 6; i++)
          runs.push(
            await page.evaluate(([w, n, s]) => window.foliBench.look(w, n, s), [
              what,
              i,
              shown,
            ] as const),
          );
        result[shown ? `${what}Preview` : what] = round(median(runs.map((run) => run.ms)));
        if (shown) result[`${what}Back`] = round(median(runs.map((run) => run.back)));
      }
    console.log(`BENCH ${JSON.stringify(result)}`);
    test.info().annotations.push({ type: "bench", description: JSON.stringify(result) });
  });

// 51.6: the menus of lists read the document's lists when they open, and a level changed draws again
// only the paragraphs that show it: one of a hundred lists, eleven items and two inside of three.
test("lists changed in the whole editor, 100 sections", async ({ page, browserName }) => {
  test.setTimeout(120_000);
  await page.setViewportSize({ width: 1600, height: 900 });
  await routeTestFont(page);
  await page.goto("/bench.html");
  await loadTestFont(page);
  await page.evaluate((doc) => window.foliBench.mount(doc, 0, true), benchDocument(100, true));
  await page
    .locator('[role="textbox"] p')
    .nth(1)
    .click({ position: { x: 60, y: 4 } });
  const result: Record<string, unknown> = { bench: "lists", browser: browserName, sections: 100 };
  const menus = ["Bulleted list, more options", "Numbered list, more options", "Multilevel list"];
  for (const name of menus) {
    const runs: number[] = [];
    for (let i = 0; i < 10; i++)
      runs.push(await page.evaluate((label) => window.foliBench.menu(label), name));
    result[name.split(",")[0] as string] = round(median(runs));
  }
  const runs: { ms: number; drawn: number }[] = [];
  for (let i = 0; i < 10; i++)
    runs.push(await page.evaluate((letters) => window.foliBench.relist(letters), i % 2 === 0));
  result.level = { ms: round(median(runs.map((run) => run.ms))), drawn: runs[2]?.drawn };
  console.log(`BENCH ${JSON.stringify(result)}`);
  test.info().annotations.push({ type: "bench", description: JSON.stringify(result) });
});

// 53.9: a key in a table of 500 rows with Table Layout's tab shown, whose boxes and buttons ask about the
// table at each key; the same with gridlines shown; and that table sorted from its dialog, until the
// pages are painted.
test("500-row table in the whole editor", async ({ page, browserName }) => {
  test.setTimeout(120_000);
  await page.setViewportSize({ width: 1600, height: 900 });
  await routeTestFont(page);
  await page.goto("/bench.html");
  await loadTestFont(page);
  const cell = (text: string) => ({
    type: "tableCell",
    content: [{ type: "paragraph", content: [{ type: "text", text }] }],
  });
  const rows = Array.from({ length: 500 }, (_, i) => ({
    type: "tableRow",
    content: [`Row ${(i * 7919) % 500}`, "some words", `${(i * 37) % 991}`, "12.50"].map(cell),
  }));
  const table = { type: "table", attrs: { grid: [2200, 2200, 2200, 2200] }, content: rows };
  const font = { type: "font", attrs: { ascii: "Foli Test", hAnsi: "Foli Test" } };
  const size = { type: "fontSize", attrs: { value: 22 } };
  const json = {
    schemaVersion: 4,
    section: {
      pageSize: { width: 11906, height: 16838 },
      margins: { top: 1440, right: 1440, bottom: 1440, left: 1440, header: 708, footer: 708 },
    },
    defaults: {},
    styles: [{ id: "Normal", type: "paragraph", isDefault: true, run: [font, size] }],
    numbering: { abstracts: [], instances: [] },
    comments: [],
    content: { type: "doc", content: [table, { type: "paragraph" }] },
  };
  const mount = await page.evaluate((doc) => window.foliBench.mount(doc, 0, true), json);
  await page
    .locator('[role="textbox"] td')
    .nth(9)
    .click({ position: { x: 20, y: 8 } });
  await page.getByRole("tab", { name: "Table Layout", exact: true }).click();
  await page
    .locator('[role="textbox"] td')
    .nth(9)
    .click({ position: { x: 20, y: 8 } });
  let at = 0;
  const typed = await keysOf(page, () => page.keyboard.type(TYPED[at++] ?? ""), 60);
  const result: Record<string, unknown> = {
    bench: "table",
    browser: browserName,
    pages: mount.pages,
    typeHandlerP50: round(median(typed.map((s) => s.handlerMs))),
    typePaintP50: round(median(typed.map((s) => s.paintMs))),
    typePaintP95: round(
      percentile(
        typed.map((s) => s.paintMs),
        95,
      ),
    ),
  };
  // Each row drawn again has its edges marked again.
  const gridlines = page.getByRole("button", { name: "View Gridlines", exact: true });
  if (await gridlines.isVisible()) {
    await gridlines.click();
    await expect(page.locator("[data-foli-bare]").first()).toBeAttached();
    at = 0;
    const ruled = await keysOf(page, () => page.keyboard.type(TYPED[at++] ?? ""), 60);
    result.gridlinesHandlerP50 = round(median(ruled.map((s) => s.handlerMs)));
    result.gridlinesPaintP50 = round(median(ruled.map((s) => s.paintMs)));
    await gridlines.click();
  }
  const sort = page.getByRole("button", { name: "Sort", exact: true });
  // (Not in the releases this one is compared with.)
  if (await sort.isVisible()) {
    await sort.click();
    const ok = page.getByRole("dialog").getByRole("button", { name: "OK", exact: true });
    await expect(ok).toBeVisible();
    result.sortMs = await ok.evaluate(async (button: HTMLElement) => {
      const start = performance.now();
      button.click();
      await new Promise((done) => requestAnimationFrame(() => setTimeout(done)));
      return Math.round(performance.now() - start);
    });
    await expect(page.locator('[role="textbox"] td').first()).toHaveText("Row 0");
  }
  console.log(`BENCH ${JSON.stringify(result)}`);
  test.info().annotations.push({ type: "bench", description: JSON.stringify(result) });
});

for (const { sections, lists, remote } of CASES) {
  const others = remote ? `, ${remote} others editing` : "";
  test(`${sections}-section document${lists ? " with lists" : ""}${others}`, async ({
    page,
    browserName,
  }) => {
    test.setTimeout(600_000);
    await routeTestFont(page);
    await page.goto("/bench.html");
    await loadTestFont(page);
    const json = benchDocument(sections, lists);

    const mounts: { layoutMs: number; paintMs: number; pages: number }[] = [];
    for (let i = 0; i < MOUNTS; i++) {
      mounts.push(
        await page.evaluate(([doc, n]) => window.foliBench.mount(doc, n), [json, remote] as const),
      );
    }
    const pages = mounts[0]?.pages ?? 0;
    expect(mounts.every((mount) => mount.pages === pages)).toBe(true);

    // Into the first paragraph of page 1: a key that changes its line count moves every later
    // page (each Enter does; a typed character rarely does).
    // The first paragraph of the first section's text (a list item's with lists).
    await page
      .locator('[role="textbox"] p')
      .first()
      .click({ position: { x: 2, y: 4 } });
    let typedChars = 0;
    const typed = await keysOf(
      page,
      () => page.keyboard.type(TYPED[typedChars++] ?? ""),
      TYPED.length,
    );
    const enters = await keysOf(page, () => page.keyboard.press("Enter"), ENTERS);
    // The others' steps did reach the editor while it typed (else this measured one user).
    if (remote) expect(await page.evaluate(() => window.foliBench.version())).toBeGreaterThan(100);

    const reflows: { ms: number; pages: number; font: string }[] = [];
    for (let i = 0; i < REFLOWS; i++) {
      reflows.push(await page.evaluate(() => window.foliBench.reflow()));
    }
    // The text really changed font each time (else the re-flow measures nothing).
    expect(reflows.map((reflow) => reflow.font.includes("sans-serif"))).toEqual(
      reflows.map((_, i) => i % 2 === 0),
    );

    const paint = (samples: { paintMs: number }[]) => samples.map((sample) => sample.paintMs);
    const handler = (samples: { handlerMs: number }[]) => samples.map((s) => s.handlerMs);
    const result = {
      bench: "layout",
      browser: browserName,
      sections,
      lists,
      remote,
      pages,
      layoutMs: round(median(mounts.map((mount) => mount.layoutMs))),
      layoutPaintMs: round(median(mounts.map((mount) => mount.paintMs))),
      typeHandlerP50: round(median(handler(typed))),
      typePaintP50: round(median(paint(typed))),
      typePaintP95: round(percentile(paint(typed), 95)),
      enterHandlerP50: round(median(handler(enters))),
      enterPaintP50: round(median(paint(enters))),
      enterPaintP95: round(percentile(paint(enters), 95)),
      reflowMs: round(median(reflows.map((reflow) => reflow.ms))),
      // Pages in the other font, then in the test font again: the font swap re-flowed.
      reflowPages: [reflows[0]?.pages, reflows[1]?.pages],
    };
    console.log(`BENCH ${JSON.stringify(result)}`);
    test.info().annotations.push({ type: "bench", description: JSON.stringify(result) });
  });
}
