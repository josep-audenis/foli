// @vitest-environment jsdom
import {
  applyStyleSet,
  createDocument,
  createEditor,
  type Editor,
  type FoliDocument,
  insertShape,
  insertTable,
  insertText,
  insertTextBox,
  type NodeJSON,
  setDocumentSpacing,
  setPageColor,
  setTableStyle,
  setTheme,
  THEMES,
  undo,
  undoDepth,
} from "@folijs/core";
import { afterEach, describe, expect, it } from "vitest";
import { EditorView } from "../index.js";

/** A theme or a style set chosen is drawn in all that follows it; shown for a moment, on the pages only (55.2, 55.3). */

let views: EditorView[] = [];
afterEach(() => {
  for (const view of views) {
    view.destroy();
    view.host.remove();
  }
  views = [];
});
const viewOf = (editor: Editor) => {
  const host = document.createElement("div");
  document.body.append(host);
  const view = new EditorView(host, editor);
  views.push(view);
  return view;
};

const theme = (i: number) => THEMES[i] as (typeof THEMES)[number];
const linked = (text: string): NodeJSON => ({
  type: "paragraph",
  content: [
    {
      type: "text",
      text,
      marks: [{ type: "color", attrs: { value: "000000", themeColor: "accent1" } }],
    },
  ],
});
const chart: NodeJSON = {
  type: "graphic",
  attrs: {
    kind: "chart",
    width: 952500,
    height: 952500,
    ext: "<w:drawing/>",
    chart: {
      type: "column",
      categories: ["A"],
      series: [{ name: "One", values: [1], color: "000000", theme: { color: "accent1" } }],
    },
  },
};
/** A document with everything that takes a color of the theme. */
function setup() {
  const made = createDocument({
    type: "doc",
    content: [
      linked("Linked"),
      { type: "paragraph", content: [{ type: "text", text: "Plain" }] },
      { type: "paragraph", content: [chart] },
      { type: "paragraph" },
    ],
  });
  const { name: _n, id: _i, ...start } = theme(7);
  const document: FoliDocument = {
    ...made,
    schemaVersion: 20,
    theme: start,
    section: { ...made.section, headers: { default: "h" } },
    stories: { h: { kind: "header", content: { type: "doc", content: [linked("Top")] } } },
  };
  const editor = createEditor({ document });
  editor.run(setPageColor("F0F0F0", { color: "background2" }));
  editor.select(9);
  editor.run(insertShape("ellipse"));
  editor.select(9);
  editor.run(insertTextBox());
  editor.select(editor.state.doc.content.size - 1);
  editor.run(insertTable(3, 2));
  expect(editor.run(setTableStyle("Grid Table 4 Accent 1"))).toBe(true);
  const view = viewOf(editor);
  return { editor, view, before: view.host.innerHTML };
}
/** What a view drawn anew shows: nothing drawn before is left. */
const matchesNew = (editor: Editor, view: EditorView) => {
  const fresh = viewOf(createEditor({ document: editor.getDocument() }));
  expect(view.host.innerHTML).toBe(fresh.host.innerHTML);
};
const rgb = (hex: string) =>
  `rgb(${[0, 2, 4].map((i) => Number.parseInt(hex.slice(i, i + 2), 16)).join(", ")})`;

describe("a theme chosen", () => {
  it("draws all that takes its colors again: text, a header, a table, a shape, a chart, the page", () => {
    const { editor, view, before } = setup();
    const { accent1, lt2 } = theme(3).colors;
    expect(before).not.toContain(rgb(accent1));
    editor.run(setTheme(theme(3)));
    matchesNew(editor, view);
    const { host } = view;
    const text = (what: string) =>
      [...host.querySelectorAll<HTMLElement>("span")].find((e) => e.textContent === what)?.style
        .color;
    expect(text("Linked")).toBe(rgb(accent1));
    expect(text("Top")).toBe(rgb(accent1));
    expect(host.querySelector<HTMLElement>("td")?.style.backgroundColor).toBe(rgb(accent1));
    const drawings = [...host.querySelectorAll("svg")].map((svg) => svg.outerHTML.toUpperCase());
    expect(drawings).toHaveLength(2);
    for (const svg of drawings) expect(svg).toContain(accent1);
    expect(host.querySelector<HTMLElement>(".foli-page")?.style.backgroundColor).toBe(rgb(lt2));
    editor.run(undo);
    expect(view.host.innerHTML).toBe(before);
  });

  it("changes fonts, a style set and spacing too", () => {
    const { editor, view } = setup();
    for (const command of [
      setTheme({ fonts: theme(1).fonts }),
      applyStyleSet("banner"),
      setDocumentSpacing({ before: 0, after: 0, lines: 2 }),
    ]) {
      expect(editor.run(command)).toBe(true);
      matchesNew(editor, view);
    }
  });

  it("reaches a header that is open", () => {
    const { editor, view } = setup();
    expect(view.openStory("header", 0, true)).toBe(true);
    editor.run(setTheme(theme(2)));
    const open = view.host.querySelector(".foli-story-mount span") as HTMLElement;
    expect(open.textContent).toBe("Top");
    expect(open.style.color).toBe(rgb(theme(2).colors.accent1));
  });

  it("waits for a composition to end, as does its font", () => {
    const { editor, view } = setup();
    const block = view.host.querySelector("p");
    view.host.dispatchEvent(new CompositionEvent("compositionstart", { bubbles: true }));
    editor.run(setTheme(theme(3)));
    editor.run(applyStyleSet("press"));
    expect(view.host.contains(block)).toBe(true);
    expect(view.preview(setTheme(theme(4)))).toBe(false);
    view.host.dispatchEvent(new CompositionEvent("compositionend", { bubbles: true }));
    expect(view.host.contains(block)).toBe(false);
    matchesNew(editor, view);
  });
});

describe("a look shown for a moment", () => {
  it("is on the pages only, and goes without a trace", () => {
    const { editor, view, before } = setup();
    const depth = undoDepth(editor.state);
    let told = 0;
    editor.subscribe(() => told++);
    for (const command of [setTheme(theme(3)), applyStyleSet("signal")]) {
      const { state } = editor;
      expect(view.preview(command)).toBe(true);
      const shown = view.host.innerHTML;
      expect(shown).not.toBe(before);
      expect(editor.state).toBe(state);
      expect(view.preview(null)).toBe(false);
      expect(view.host.innerHTML).toBe(before);
      // As it is once chosen.
      editor.run(command);
      expect(view.host.innerHTML).toBe(shown);
      editor.run(undo);
      expect(view.host.innerHTML).toBe(before);
    }
    expect(told).toBe(4);
    expect(undoDepth(editor.state)).toBe(depth);
  });

  it("goes when the document changes, the window is left or the pages are printed", () => {
    const { editor, view, before } = setup();
    view.preview(setTheme(theme(3)));
    editor.run(insertText("More"));
    matchesNew(editor, view);
    editor.run(undo);
    for (const event of ["blur", "beforeprint"]) {
      view.preview(setTheme(theme(3)));
      expect(view.host.innerHTML).not.toBe(before);
      window.dispatchEvent(new Event(event));
      expect(view.host.innerHTML).toBe(before);
    }
  });

  it("shows in a header that is open, one look after another", () => {
    const { view } = setup();
    view.openStory("header", 0, true);
    const color = () =>
      (view.host.querySelector(".foli-story-mount span") as HTMLElement).style.color;
    const was = color();
    for (const i of [2, 3]) {
      view.preview(setTheme(theme(i)));
      expect(color()).toBe(rgb(theme(i).colors.accent1));
    }
    view.preview(null);
    expect(color()).toBe(was);
  });

  it("goes from an open header too when the body changes under it", () => {
    const { editor, view } = setup();
    view.openStory("header", 0, true);
    const color = () =>
      (view.host.querySelector(".foli-story-mount span") as HTMLElement).style.color;
    const was = color();
    view.preview(setTheme(theme(3)));
    expect(color()).not.toBe(was);
    editor.dispatch(editor.state.tr.insertText("More", 1));
    expect(color()).toBe(was);
    expect(view.preview(null)).toBe(false);
  });

  it("leaves nothing on the element when the view goes meanwhile", () => {
    const { view } = setup();
    view.preview(setTheme(theme(3)));
    expect(view.host.style.getPropertyValue("overflow-anchor")).toBe("none");
    view.destroy();
    expect(view.host.style.getPropertyValue("overflow-anchor")).toBe("");
  });

  it("goes before fields are updated from the pages", () => {
    const { view, before } = setup();
    view.preview(setTheme(theme(3)));
    view.updateFields();
    expect(view.host.innerHTML).toBe(before);
  });

  it("is not shown of a long document, nor of a command that changes nothing", () => {
    const content = Array.from({ length: 2001 }, () => linked("x"));
    const view = viewOf(createEditor({ document: createDocument({ type: "doc", content }) }));
    expect(view.preview(setTheme(theme(1)))).toBe(false);
    expect(setup().view.preview(setTheme({}))).toBe(false);
  }, 30_000);
});
