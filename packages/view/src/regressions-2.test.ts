// @vitest-environment jsdom
// Regressions (second sweep): each test failed before its fix.
import {
  createDocument,
  createEditor,
  type FoliDocument,
  type NodeJSON,
  parseDocument,
  type StoryJSON,
} from "@folijs/core";
import { Resolver } from "@folijs/core/internal";
import { afterAll, afterEach, beforeAll, describe, expect, it, vi } from "vitest";
import { htmlToDoc } from "./clipboard.js";
import { EditorView } from "./index.js";
import { headerHeight } from "./word/pages.js";
import { PageRegions } from "./word/regions.js";

const text = (value: string): NodeJSON => ({ type: "text", text: value });
const p = (...content: NodeJSON[]): NodeJSON => ({
  type: "paragraph",
  ...(content.length ? { content } : {}),
});

const views: EditorView[] = [];
afterEach(() => {
  for (const view of views.splice(0)) view.destroy();
  document.body.replaceChildren();
});

function mount(...blocks: NodeJSON[]) {
  const host = document.createElement("div");
  document.body.append(host);
  const editor = createEditor({
    document: parseDocument(createDocument({ type: "doc", content: blocks })),
  });
  const view = new EditorView(host, editor);
  views.push(view);
  view.focus();
  return { host, editor, view };
}

describe("headerHeight", () => {
  /** A table block of rows 20 px tall, the first `headers` of them header rows. */
  const table = (rows: number, headers: number) => {
    const block = document.createElement("div");
    const body = document.createElement("tbody");
    const rect = (top: number, bottom: number) => () => ({ top, bottom }) as DOMRect;
    for (let i = 0; i < rows; i++) {
      const row = document.createElement("tr");
      if (i < headers) row.dataset.foliHeader = "";
      row.getBoundingClientRect = rect(i * 20, (i + 1) * 20);
      body.append(row);
    }
    block.getBoundingClientRect = rect(0, rows * 20);
    block.append(document.createElement("table"));
    block.firstElementChild?.append(body);
    return block;
  };

  it("repeats nothing when every row is a header row (Word: only before a body row)", () => {
    expect(headerHeight(table(3, 1))).toBe(20);
    // Today 60: each continuation would repeat the whole table.
    expect(headerHeight(table(3, 3))).toBe(0);
  });
});

describe("paste as plain text", () => {
  it("does not outlive a Ctrl+Shift+V whose paste event never came", () => {
    const { host, editor } = mount(p());
    const keys = { key: "V", ctrlKey: true, shiftKey: true, cancelable: true };
    host.dispatchEvent(new KeyboardEvent("keydown", keys));
    host.dispatchEvent(new KeyboardEvent("keyup", keys));
    // An ordinary paste later (the menu: no key press).
    const event = new Event("paste", { cancelable: true }) as ClipboardEvent;
    const data: Record<string, string> = { "text/html": "<b>bold</b>", "text/plain": "bold" };
    Object.defineProperty(event, "clipboardData", {
      value: { getData: (type: string) => data[type] ?? "" },
    });
    host.dispatchEvent(event);
    const [block] = editor.getDocument().content.content as NodeJSON[];
    expect(JSON.stringify(block?.content?.[0]?.marks ?? [])).toContain("bold");
  });
});

describe("htmlToDoc", () => {
  it("reads <p>&nbsp;</p> (Outlook's and web editors' empty line) as an empty paragraph", () => {
    const blocks = htmlToDoc("<p>a</p><p>&nbsp;</p><p>b</p>")?.content ?? [];
    expect(blocks.map((block) => (block as NodeJSON).content?.length ?? 0)).toEqual([1, 0, 1]);
  });
});

describe("destroy", () => {
  it("leaves no cursor on the host while the pointer is on a column border", () => {
    const cell: NodeJSON = { type: "tableCell", content: [p(text("A1"))] };
    const table: NodeJSON = {
      type: "table",
      attrs: { grid: [2000, 3000] },
      content: [{ type: "tableRow", content: [cell, cell] }],
    };
    const { host, view } = mount(p(text("a")), table, p(text("z")));
    // jsdom lays nothing out: every edge is at 0, where the pointer is.
    host
      .querySelector('[data-foli-frame="table"]')
      ?.dispatchEvent(new MouseEvent("mousemove", { bubbles: true, clientX: 0 }));
    // The corner handle and the borders all meet there: a resize cursor of some kind.
    expect(host.style.cursor).toMatch(/resize$/);
    views.splice(0);
    view.destroy();
    expect(host.style.cursor).toBe("");
    expect(host.getAttributeNames()).toEqual([]);
  });
});

describe("page fields in a header", () => {
  const field = (code: string): NodeJSON[] => [
    { type: "fieldStart" },
    { type: "fieldCode", attrs: { text: code } },
    { type: "fieldSeparator" },
    text("1"),
    { type: "fieldEnd" },
  ];
  /** What the header of page `number` shows. */
  const header = (content: NodeJSON[], number = 3) => {
    const story: StoryJSON = { kind: "header", content: { type: "doc", content: [p(...content)] } };
    const doc: FoliDocument = {
      schemaVersion: 5,
      section: {},
      defaults: {},
      styles: [{ id: "Normal", type: "paragraph", name: "Normal", isDefault: true }],
      numbering: { abstracts: [], instances: [] },
      comments: [],
      stories: { h: story },
      content: { type: "doc", content: [p(text("body"))] },
    };
    const regions = new PageRegions(document, { measureIn: () => document.body }, new WeakMap());
    regions.setDocument(doc, [{ headers: { default: "h" } }], new Resolver(doc));
    const page = { first: false, number, index: number - 1 };
    return regions.drawing(0, "header", page)?.content.content.textContent;
  };

  it("takes the number format of any `\\*` switch, not only the first", () => {
    expect(header(field(" PAGE "))).toBe("3");
    expect(header(field(" PAGE \\* roman \\* MERGEFORMAT "))).toBe("iii");
    expect(header(field(" PAGE \\* MERGEFORMAT \\* roman "))).toBe("iii");
    expect(header(field(" PAGE \\* MERGEFORMAT \\* Arabic "))).toBe("3");
  });

  it("reads Roman and Alphabetic with an initial capital as the uppercase formats", () => {
    expect(header(field(" PAGE \\* Roman "))).toBe("III");
    expect(header(field(" PAGE \\* Alphabetic "))).toBe("C");
    expect(header(field(" PAGE \\* alphabetic "))).toBe("c");
  });

  it("keeps private-use characters of the text that look like a page field's mark", () => {
    const own = "ab";
    expect(header([text(own), ...field(" PAGE ")])).toBe(`${own}3`);
    expect(header([text(own)])).toBe(own);
  });
});

describe("Ctrl+click on a link to a bookmark (21.8)", () => {
  const target = (): NodeJSON[] => [
    { type: "bookmarkStart", attrs: { id: 1, name: "_Toc1" } },
    text("Target"),
    { type: "bookmarkEnd", attrs: { id: 1 } },
  ];
  const field = (code: string, shown: string): NodeJSON[] => [
    { type: "fieldStart" },
    { type: "fieldCode", attrs: { text: code } },
    { type: "fieldSeparator" },
    text(shown),
    { type: "fieldEnd" },
  ];
  const click = (host: HTMLElement, shown: string, ctrlKey = true) => {
    const span = [...host.querySelectorAll("span")].find((s) => s.textContent === shown);
    span?.dispatchEvent(new MouseEvent("click", { bubbles: true, cancelable: true, ctrlKey }));
  };
  const selected = (editor: ReturnType<typeof createEditor>) =>
    editor.state.doc.textBetween(editor.state.selection.from, editor.state.selection.to);

  it.each([
    [
      "a link's anchor",
      p({ type: "text", text: "Go", marks: [{ type: "link", attrs: { anchor: "_toc1" } }] }),
    ],
    ["a table of contents' HYPERLINK", p(...field(' HYPERLINK \\l "_Toc1" ', "Go"))],
    ["a cross-reference with \\h", p(...field(" REF _Toc1 \\h ", "Go"))],
  ])("goes to the bookmark from %s", (_, link) => {
    const { host, editor } = mount(link, p(text("between")), p(...target()));
    click(host, "Go", false);
    expect(selected(editor)).toBe("");
    click(host, "Go");
    expect(selected(editor)).toBe("Target");
  });

  it("not from a cross-reference without \\h", () => {
    const { host, editor } = mount(p(...field(" REF _Toc1 ", "Go")), p(...target()));
    click(host, "Go");
    expect(selected(editor)).toBe("");
  });
});

describe("beforeinput types the view does not carry out (21.8)", () => {
  const input = (host: HTMLElement, inputType: string, data: string | null = null) => {
    const event = new InputEvent("beforeinput", { inputType, data, cancelable: true });
    host.dispatchEvent(event);
    return event;
  };

  it("are said once each, never silently dropped; the DOM stays the view's", () => {
    const warn = vi.spyOn(console, "warn").mockImplementation(() => {});
    try {
      const { host, editor } = mount(p(text("abc")));
      const before = JSON.stringify(editor.state.doc.toJSON());
      expect(input(host, "formatJustifyCenter").defaultPrevented).toBe(true);
      input(host, "formatJustifyCenter");
      input(host, "insertTranspose");
      expect(warn.mock.calls.map((c) => String(c[0]))).toEqual([
        `Foli: the browser's "formatJustifyCenter" input is not supported; nothing was changed.`,
        `Foli: the browser's "insertTranspose" input is not supported; nothing was changed.`,
      ]);
      // Paste and drop have their own handlers: nothing said.
      input(host, "insertFromPaste");
      expect(warn).toHaveBeenCalledTimes(2);
      expect(JSON.stringify(editor.state.doc.toJSON())).toBe(before);
    } finally {
      warn.mockRestore();
    }
  });

  it("indents, outdents and yanks", () => {
    const { host, editor } = mount(p(text("abc")));
    input(host, "formatIndent");
    const indent = () =>
      (editor.state.doc.firstChild?.attrs.indent as { left?: number } | null)?.left ?? 0;
    expect(indent()).toBeGreaterThan(0);
    input(host, "formatOutdent");
    expect(indent()).toBe(0);
    input(host, "insertFromYank", "Y");
    expect(editor.state.doc.textContent).toContain("Y");
  });
});

describe("a story's view that fails to open (21.8)", () => {
  it("leaves the body editable, with no half-open story", () => {
    const { host, view } = mount(p(text("body")));
    type Renders = { render(this: { paged: boolean }): void };
    const proto = EditorView.prototype as unknown as Renders;
    const original = proto.render;
    const spy = vi.spyOn(proto, "render").mockImplementation(function (this: { paged: boolean }) {
      // Only the story's own view, which is not paged, fails.
      if (!this.paged) throw new Error("broken");
      original.call(this);
    });
    try {
      expect(() => view.openStory("header", 0, true)).toThrow("broken");
    } finally {
      spy.mockRestore();
    }
    expect(host.getAttribute("contenteditable")).toBe("true");
    expect(host.classList.contains("foli-in-story")).toBe(false);
    expect(host.querySelector(".foli-story-mount")).toBeNull();
    // It opens once it can.
    expect(view.openStory("header", 0, true)).toBe(true);
    expect(host.querySelectorAll(".foli-story-mount")).toHaveLength(1);
  });
});

describe("a header closed while the host has the focus", () => {
  it("leaves the body's caret where it was", () => {
    const { host, editor, view } = mount(p(text("one")), p(text("two")), p(text("three")));
    editor.select(13);
    expect(view.openStory("header", 0, true)).toBe(true);
    host.focus(); // Shift+Tab, out of the header
    view.closeStory(false);
    document.dispatchEvent(new Event("selectionchange"));
    expect(editor.state.selection.head).toBe(13);
    expect(document.getSelection()?.focusNode?.textContent).toBe("three");
  });
});

describe("the open story's place taken away by someone else's edit", () => {
  const story = (kind: StoryJSON["kind"], value: string): StoryJSON => ({
    kind,
    content: { type: "doc", content: [p(text(value))] },
  });
  /** Three pages: the first two sections have a header and a footer each, the last its own. */
  const sections = () => {
    const base = createDocument({ type: "doc", content: [] }).section;
    const setup = (id: string) => ({
      ...base,
      headers: { default: `h${id}` },
      footers: { default: `f${id}` },
    });
    const ids = ["1", "2", "3"];
    const stories = Object.fromEntries(
      ids.flatMap((id) => [
        [`h${id}`, story("header", `Head ${id}`)],
        [`f${id}`, story("footer", `Foot ${id}`)],
      ]),
    );
    const content = [
      { ...p(text("one")), attrs: { section: setup("1") } },
      { ...p(text("two")), attrs: { section: setup("2") } },
      p(text("three")),
    ];
    return {
      ...createDocument({ type: "doc", content }),
      section: setup("3"),
      stories,
    };
  };
  /** The second paragraph holds what the story `id` is of. */
  const holding = (id: string, kind: StoryJSON["kind"], node: NodeJSON) => () => ({
    ...createDocument({
      type: "doc",
      content: [p(text("one")), p(text("two"), node), p(text("three"))],
    }),
    stories: { [id]: story(kind, "Story") },
  });
  const box = { story: "textbox:1", width: 1_828_800, height: 914_400 };
  const cases: [string, () => FoliDocument, (view: EditorView) => boolean, string | null][] = [
    ["header", sections, (view) => view.openStory("header", 1), "h3"],
    ["footer", sections, (view) => view.openStory("footer", 1), "f3"],
    [
      "note",
      holding("footnote:1", "footnote", { type: "noteReference", attrs: { story: "footnote:1" } }),
      (view) => view.openNote("footnote:1"),
      null,
    ],
    [
      "text box",
      holding("textbox:1", "textBox", { type: "textBox", attrs: box }),
      (view) => view.openTextBox("textbox:1"),
      null,
    ],
  ];

  /** The story open, then the second paragraph deleted; `field` has the focus meanwhile, if given. */
  async function takenAway(
    make: () => FoliDocument,
    open: (view: EditorView) => boolean,
    field?: HTMLElement,
  ) {
    const host = document.createElement("div");
    document.body.append(host);
    const editor = createEditor({ document: parseDocument(make()) });
    const view = new EditorView(host, editor);
    views.push(view);
    expect(open(view)).toBe(true);
    if (field) {
      document.body.append(field);
      field.focus();
    }
    // By another person: a change of the body, whose view is not where this one types.
    const from = editor.state.doc.child(0).nodeSize;
    editor.dispatch(editor.state.tr.delete(from, from + editor.state.doc.child(1).nodeSize));
    await new Promise((done) => setTimeout(done));
    return { host, view, open: editor.storyView?.open?.id ?? null };
  }

  // jsdom measures no ranges; a note's lines ask for them.
  const { getClientRects } = Range.prototype;
  beforeAll(() => {
    Range.prototype.getClientRects = () => [] as unknown as DOMRectList;
  });
  afterAll(() => {
    Range.prototype.getClientRects = getClientRects;
  });

  it.each(cases)("%s: a field outside the pages keeps the focus", async (_, make, open, next) => {
    const field = document.createElement("input");
    const after = await takenAway(make, open, field);
    expect(after.open).toBe(next);
    expect(document.activeElement).toBe(field);
  });

  it.each(cases)("%s: a story opened meanwhile stays open", async (_, make, open) => {
    const host = document.createElement("div");
    document.body.append(host);
    const editor = createEditor({ document: parseDocument(make()) });
    const view = new EditorView(host, editor);
    views.push(view);
    expect(open(view)).toBe(true);
    const from = editor.state.doc.child(0).nodeSize;
    editor.dispatch(editor.state.tr.delete(from, from + editor.state.doc.child(1).nodeSize));
    await Promise.resolve();
    expect(view.openStory("footer", 0)).toBe(true);
    const opened = host.querySelector(".foli-story-mount");
    await new Promise((done) => setTimeout(done));
    expect(host.querySelector(".foli-story-mount")).toBe(opened);
    expect(opened?.contains(document.activeElement)).toBe(true);
  });

  it.each(cases)("%s: the focus it had stays in the document", async (_, make, open, next) => {
    const after = await takenAway(make, open);
    expect(after.open).toBe(next);
    const mount = after.host.querySelector(".foli-story-mount [contenteditable=true]");
    expect(document.activeElement).toBe(next ? mount : after.host);
  });
});

describe("a drop-down's options (21.8)", () => {
  it("have ids no other view's list has", () => {
    const optionIds = () => {
      const host = document.createElement("div");
      document.body.append(host);
      const editor = createEditor({
        document: parseDocument({
          ...createDocument({
            type: "doc",
            content: [
              p({ type: "controlStart", attrs: { id: "c" } }, text("one"), {
                type: "controlEnd",
                attrs: { id: "c" },
              }),
            ],
          }),
          controls: { c: { kind: "dropDown", items: [{ value: "one" }, { value: "two" }] } },
        }),
      });
      const view = new EditorView(host, editor);
      views.push(view);
      view.focus();
      editor.select(3);
      host.dispatchEvent(
        new KeyboardEvent("keydown", { key: "ArrowDown", altKey: true, bubbles: true }),
      );
      const ids = [...document.querySelectorAll('[role="option"]')].map((o) => o.id);
      view.destroy();
      return ids;
    };
    const first = optionIds();
    const second = optionIds();
    expect(first).toHaveLength(2);
    expect(second).toHaveLength(2);
    expect(second.filter((id) => first.includes(id))).toEqual([]);
  });
});
