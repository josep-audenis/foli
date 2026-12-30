// @vitest-environment jsdom
import {
  createDocument,
  createEditor,
  type FindOptions,
  type FoliDocument,
  findAll,
  type NavigationRequest,
  type NodeJSON,
  type NodeSelection,
} from "@folijs/core";
import { afterEach, describe, expect, it, vi } from "vitest";
import { EditorView } from "../index.js";
import { MatchMarks, rangesInText } from "./matches.js";

let views: EditorView[] = [];
afterEach(() => {
  for (const view of views) {
    view.destroy();
    view.host.remove();
  }
  views = [];
  document.body.replaceChildren();
  delete (window as unknown as { Highlight?: unknown }).Highlight;
  delete (CSS as unknown as { highlights?: unknown }).highlights;
});

const p = (...content: (string | NodeJSON)[]): NodeJSON => ({
  type: "paragraph",
  content: content.map((c) => (typeof c === "string" ? { type: "text", text: c } : c)),
});

function setup(content = [p("one cat")], more: Partial<FoliDocument> = {}) {
  const host = document.createElement("div");
  document.body.append(host);
  const editor = createEditor({
    document: { ...createDocument({ type: "doc", content }), ...more },
  });
  const view = new EditorView(host, editor);
  views.push(view);
  return { host, editor, view };
}
const press = (host: HTMLElement, init: KeyboardEventInit) => {
  const event = new KeyboardEvent("keydown", { bubbles: true, cancelable: true, ...init });
  host.dispatchEvent(event);
  return event.defaultPrevented;
};

/** The Highlight API, which jsdom has not. */
function fakeHighlights() {
  class FakeHighlight extends Set<Range> {
    priority = 0;
  }
  const registry = new Map<string, FakeHighlight>();
  (window as unknown as { Highlight: unknown }).Highlight = FakeHighlight;
  (CSS as unknown as { highlights: unknown }).highlights = registry;
  return registry;
}

describe("Word's navigation keys", () => {
  it("stay the browser's without a navigation UI, and when it declines", () => {
    const { host, editor } = setup();
    expect(press(host, { key: "f", ctrlKey: true })).toBe(false);
    editor.navigation = () => false;
    expect(press(host, { key: "f", ctrlKey: true })).toBe(false);
  });

  it("go to the navigation UI when there is one", () => {
    const { host, editor } = setup();
    const asked = vi.fn((_: NavigationRequest) => true);
    editor.navigation = asked;
    expect(press(host, { key: "f", ctrlKey: true })).toBe(true);
    expect(press(host, { key: "h", ctrlKey: true })).toBe(true);
    expect(press(host, { key: "g", ctrlKey: true })).toBe(true);
    expect(press(host, { key: "F3" })).toBe(true);
    expect(press(host, { key: "F3", shiftKey: true })).toBe(true);
    expect(press(host, { key: "F5", ctrlKey: true, shiftKey: true })).toBe(true);
    expect(asked.mock.calls.map(([request]) => request)).toEqual([
      "find",
      "replace",
      "goTo",
      "next",
      "previous",
      "bookmarks",
    ]);
    expect(press(host, { key: "F5" })).toBe(false);
  });
});

describe("marks", () => {
  it("are ranges beside the DOM, the view's own, gone when cleared", () => {
    const registry = fakeHighlights();
    const { host, view } = setup();
    const before = host.innerHTML;
    const match = { story: null, from: 5, to: 8, text: "cat" };
    view.showMatches({ query: "cat", matches: [match], current: match });
    expect([...(registry.get("foli-find") ?? [])].map(String)).toEqual(["cat"]);
    expect([...(registry.get("foli-find-current") ?? [])].map(String)).toEqual(["cat"]);
    expect(host.innerHTML).toBe(before);
    view.showMatches(null);
    expect(registry.get("foli-find")?.size).toBe(0);
    expect(registry.get("foli-find-current")?.size).toBe(0);
  });

  it("leave another view's alone", () => {
    const registry = fakeHighlights();
    const first = new MatchMarks(document);
    const second = new MatchMarks(document);
    const range = () => document.createRange();
    first.set([range()], []);
    second.set([range()], []);
    expect(registry.get("foli-find")?.size).toBe(2);
    first.set([], []);
    expect(registry.get("foli-find")?.size).toBe(1);
  });

  it("do nothing without the browser's API", () => {
    const marks = new MatchMarks(document);
    expect(() => marks.set([document.createRange()], [])).not.toThrow();
  });

  it("are found in drawn copies paragraph by paragraph, across runs", () => {
    const root = document.createElement("div");
    root.innerHTML = "<p><span>the c</span><span>at</span></p><p>ca</p><p>t Cat</p>";
    expect(rangesInText(root, "cat", {}).map(String)).toEqual(["c", "at", "Cat"]);
    expect(rangesInText(root, "cat", { matchCase: true }).map(String)).toEqual(["c", "at"]);
  });

  it("cover each paragraph a match runs over", () => {
    const registry = fakeHighlights();
    const { editor, view } = setup([p("one"), p("two"), p("three"), p("four")]);
    const shown = (query: string, options: FindOptions) => {
      const matches = findAll(editor, query, options);
      view.showMatches({ query, ...options, matches, current: matches[0] ?? null });
      return [...(registry.get("foli-find-current") ?? [])].map(String);
    };
    expect(shown("e^ptwo^pt", { codes: true })).toEqual(["e", "two", "t"]);
    // A paragraph's end has nothing to mark.
    expect(shown("^p", { codes: true })).toEqual([]);
  });

  it("are where the match is in a drawn header, for what is no plain text", () => {
    const registry = fakeHighlights();
    const red = { type: "color", attrs: { value: "FF0000" } };
    const { editor, view } = setup([p("a cat")], {
      stories: {
        h: {
          kind: "header",
          content: {
            type: "doc",
            content: [p("cat"), p("a ", { type: "text", text: "cat", marks: [red] }, " cot")],
          },
        },
      },
      section: { headers: { default: "h" } },
    });
    const shown = (query: string, options: FindOptions) => {
      const matches = findAll(editor, query, options);
      view.showMatches({ query, ...options, matches, current: null });
      return [...(registry.get("foli-find") ?? [])].map(
        (range) => `${range.startContainer.parentElement?.closest("p")?.textContent}: ${range}`,
      );
    };
    const all = ["a cat: cat", "cat: cat", "a cat cot: cat"];
    expect(shown("cat", {})).toEqual(all);
    expect(shown("cat", { codes: true })).toEqual(all);
    expect(shown("", { format: { run: [red] } })).toEqual(["a cat cot: cat"]);
    expect(shown("c?t", { wildcards: true })).toEqual([...all, "a cat cot: cot"]);
    // Only the places looked in.
    expect(shown("cat", { in: ["body"] })).toEqual(["a cat: cat"]);
  });

  it("stand where the match is after a page's number of another length", () => {
    const registry = fakeHighlights();
    const red = { type: "color", attrs: { value: "FF0000" } };
    const footer = [
      { type: "text", text: "Page " },
      { type: "fieldStart" },
      { type: "fieldCode", attrs: { text: " PAGE " } },
      { type: "fieldSeparator" },
      { type: "text", text: "1234" },
      { type: "fieldEnd" },
      { type: "text", text: " | " },
      { type: "text", text: "Confidential", marks: [red] },
    ];
    const { editor, view } = setup([p("body")], {
      stories: { f: { kind: "footer", content: { type: "doc", content: [p(...footer)] } } },
      section: { footers: { default: "f" } },
    });
    const shown = (query: string, options: FindOptions) => {
      const matches = findAll(editor, query, options);
      view.showMatches({ query, ...options, matches, current: null });
      return [...(registry.get("foli-find") ?? [])].map(String);
    };
    expect(document.querySelector("[data-foli-page-field]")?.textContent).toBe("1");
    const text = ["Confidential"];
    expect(shown("Confidential", {})).toEqual(text);
    expect(shown("Con*al", { wildcards: true })).toEqual(text);
    expect(shown("", { format: { run: [red] } })).toEqual(text);
    expect(shown("confid", { matchPrefix: true })).toEqual(["Confid"]);
    // A page's number is no text of the story: no match runs over it, but a hint can.
    expect(shown("e*C", { wildcards: true })).toEqual([]);
    const hinted = (from: number, to: number) => {
      expect(view.hint({ story: "f", from, to })).toBe(true);
      return [...(registry.get("foli-hint") ?? [])].map(String);
    };
    expect(hinted(5, 21)).toEqual([" ", "1", " | ", "Conf"]);
    expect(hinted(1, 6)).toEqual(["Page "]);
  });

  it("are gone to, an object selected as one", () => {
    const shape = {
      type: "shape",
      attrs: { geometry: "rect", width: 914400, height: 914400 },
    };
    const { editor, view } = setup([p("one ", shape, " two")]);
    const [match] = findAll(editor, "^g", { codes: true });
    expect(match && view.reveal(match)).toBe(true);
    expect((editor.state.selection as NodeSelection).node?.type.name).toBe("shape");
    const [text] = findAll(editor, "two", {});
    expect(text && view.reveal(text)).toBe(true);
    expect(editor.state.selection).toMatchObject({ from: 7, to: 10 });
  });

  it("leave a page's number alone", () => {
    const root = document.createElement("div");
    root.innerHTML = '<p>Page <span data-foli-page-field="">2</span> of 2</p>';
    expect(rangesInText(root, "2", {}).map((r) => r.startContainer.parentElement?.tagName)).toEqual(
      ["P"],
    );
    expect(rangesInText(root, "e 2", {})).toEqual([]);
  });
});
