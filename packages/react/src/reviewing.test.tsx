// @vitest-environment jsdom
import {
  createDocument,
  type Editor,
  type FoliDocument,
  insertText,
  type NodeJSON,
  parseDocument,
  reviewList,
  toggleReviewingPane,
  trackState,
  undo,
} from "@folijs/core";
import { PROTECTION, protectionEntry } from "@folijs/core/internal";
import { act, cleanup, fireEvent, render, screen, waitFor, within } from "@testing-library/react";
import { createRef } from "react";
import { afterEach, describe, expect, it } from "vitest";
import {
  FoliEditor,
  type FoliEditorHandle,
  type FoliEditorProps,
  wordRibbonTabs,
} from "./index.js";
import { es } from "./locales/es.js";

afterEach(cleanup);

const by = (id: number, author: string) => ({ id, author, date: "2026-01-02T10:00:00Z" });
const p = (text: string, ...marks: object[]): NodeJSON =>
  ({
    type: "paragraph",
    content: [{ type: "text", text, ...(marks.length ? { marks } : {}) }],
  }) as NodeJSON;
const ins = (id: number, author = "Ana") => ({ type: "insertion", attrs: by(id, author) });
const del = (id: number, author = "Ana") => ({ type: "deletion", attrs: by(id, author) });

const changed = (content: NodeJSON[], more: object = {}): FoliDocument =>
  parseDocument({
    ...createDocument({ type: "doc", content }),
    section: { headers: { default: "h1" } },
    stories: {
      h1: { kind: "header", content: { type: "doc", content: [p("Top", ins(90, "Bo"))] } },
    },
    ...more,
  } as FoliDocument);

function open(document: FoliDocument, props: Partial<FoliEditorProps> = {}): Editor {
  const ref = createRef<FoliEditorHandle>();
  render(<FoliEditor ref={ref} initialContent={document} toolbar={wordRibbonTabs} {...props} />);
  return (ref.current as FoliEditorHandle).editor;
}
const BODY = [
  p("one", ins(1)),
  p("plain"),
  p("two", del(2, "Bo")),
  p("bold", { type: "bold" }, { type: "formatChange", attrs: { ...by(3, "Ana"), previous: [] } }),
  p("end"),
];
const review = () => fireEvent.click(screen.getByRole("tab", { name: "Review" }));
const pane = () => screen.getByRole("region", { name: "Reviewing Pane" });
const options = () => within(pane()).getAllByRole("option");
const text = (option: HTMLElement) => option.querySelector(".foli-reviewing-text")?.textContent;

describe("the Reviewing Pane", () => {
  it("opens from the Review tab with every change, a header's too", () => {
    open(changed(BODY));
    review();
    fireEvent.click(screen.getByRole("button", { name: "Reviewing Pane" }));
    expect(options().map(text)).toEqual([
      "Inserted: one",
      "Deleted: two",
      "Formatted: Bold",
      "Inserted: Top",
    ]);
    expect(options()[3]?.textContent).toContain("Bo · 2026-01-02 10:00 · Header");
    expect(within(pane()).getByRole("status").textContent).toBe("Changes: 4");
    expect(pane().textContent).toContain("Insertions: 2 · Deletions: 1 · Formatting: 1");
  });

  it("accepts and rejects from the keyboard, staying in the pane on the next line", () => {
    const editor = open(changed(BODY));
    act(() => void editor.run(toggleReviewingPane));
    const list = within(pane()).getByRole("listbox");
    act(() => list.focus());
    fireEvent.keyDown(list, { key: "ArrowDown" });
    expect(options()[1]?.getAttribute("aria-selected")).toBe("true");
    expect(list.getAttribute("aria-activedescendant")).toBe(options()[1]?.id);
    const reject = within(pane()).getByRole("button", { name: "Reject" });
    act(() => reject.focus());
    fireEvent.click(reject);
    expect(document.activeElement).toBe(reject);
    expect(options().map(text)).toEqual(["Inserted: one", "Formatted: Bold", "Inserted: Top"]);
    expect(options()[1]?.getAttribute("aria-selected")).toBe("true");
    expect(editor.state.doc.textContent).toContain("two");
    // The header's, from the body's pane.
    fireEvent.keyDown(list, { key: "End" });
    fireEvent.click(within(pane()).getByRole("button", { name: "Accept" }));
    expect(reviewList(editor.state).map((e) => e.part)).toEqual(["body", "body"]);
    act(() => void editor.run(undo));
    expect(reviewList(editor.state)).toHaveLength(3);
  });

  it("follows what others change, and acts on the line chosen", async () => {
    const editor = open(changed(BODY));
    act(() => void editor.run(toggleReviewingPane));
    fireEvent.keyDown(within(pane()).getByRole("listbox"), { key: "ArrowDown" });
    // Text typed before it a moment ago: the list has not been read again yet.
    act(() => {
      editor.dispatch(editor.state.tr.insertText("XXXX", 6).setMeta("addToHistory", false));
    });
    fireEvent.click(within(pane()).getByRole("button", { name: "Accept" }));
    expect(editor.state.doc.textContent).toBe("oneXXXXplainboldend");
    act(() => {
      editor.commands.setTrackChanges(true, "Cy");
      editor.run(insertText("new"));
    });
    await waitFor(() => expect(options().some((o) => o.textContent?.includes("Cy"))).toBe(true));
  });

  it("knows lines of one change from one another", () => {
    // One insertion with another person's in it, and a file that gives two changes one id.
    const inside = {
      type: "paragraph",
      content: [
        { type: "text", text: "first ", marks: [ins(1)] },
        { type: "text", text: "mine", marks: [ins(2, "Bo")] },
        { type: "text", text: " last", marks: [ins(1)] },
      ],
    } as NodeJSON;
    const editor = open(changed([inside, p("plain"), p("third", ins(1)), p("end")]));
    act(() => void editor.run(toggleReviewingPane));
    const list = within(pane()).getByRole("listbox");
    const chosen = () => options().findIndex((o) => o.ariaSelected === "true");
    const places = [0, 1, 2, 3].map(() => {
      fireEvent.keyDown(list, { key: "ArrowDown" });
      return chosen();
    });
    expect(places).toEqual([1, 2, 3, 4]);
    fireEvent.click(options()[3] as HTMLElement);
    expect(
      editor.state.doc.textBetween(editor.state.selection.from, editor.state.selection.to),
    ).toBe("third");
    fireEvent.click(within(pane()).getByRole("button", { name: "Reject" }));
    expect(editor.state.doc.textContent).toBe("first mine lastplainend");
  });

  it("stays on the line chosen while text typed before it moves the lines of its change", async () => {
    const piece = (text: string, mark: object) => p(text, mark).content?.[0] as NodeJSON;
    const content = [piece("Hello ", ins(1)), piece("wide ", ins(2, "Bo")), piece("world", ins(1))];
    const editor = open(changed([{ type: "paragraph", content }], { section: {}, stories: {} }));
    act(() => void editor.run(toggleReviewingPane));
    fireEvent.click(options()[2] as HTMLElement);
    for (const letter of "Dear all, ")
      act(() => editor.dispatch(editor.state.tr.insertText(letter, 1).setMeta("remote", true)));
    const chosen = () => options().findIndex((o) => o.getAttribute("aria-selected") === "true");
    await waitFor(() => expect(text(options()[0] as HTMLElement)).toBe("Inserted: Hello"));
    await act(() => new Promise((done) => setTimeout(done, 200)));
    expect(chosen()).toBe(2);
    fireEvent.click(within(pane()).getByRole("button", { name: "Reject" }));
    expect(editor.state.doc.textContent).toMatch(/Hello wide $/);
  });

  it("gives the focus back: to the document when it closes, to the count when its list goes", async () => {
    const editor = open(changed([p("one", ins(1)), p("end")], { stories: {}, section: {} }));
    act(() => void editor.run(toggleReviewingPane));
    act(() => within(pane()).getByRole("listbox").focus());
    act(() => void editor.commands.acceptAllChanges());
    await waitFor(() => expect(within(pane()).queryByRole("listbox")).toBeNull());
    expect(document.activeElement).toBe(within(pane()).getByRole("status"));
    fireEvent.keyDown(document.activeElement as Element, { key: "Escape" });
    expect(document.activeElement?.className).toContain("foli-content");
  });

  it("draws only what is in sight of thousands", () => {
    const many = Array.from({ length: 3000 }, (_, i) =>
      i % 2 ? p("plain") : p(`change ${i}`, ins(i + 100)),
    );
    const editor = open(changed(many.concat(p("end"))));
    act(() => void editor.run(toggleReviewingPane));
    expect(within(pane()).getByRole("status").textContent).toBe("Changes: 1501");
    expect(options().length).toBeLessThan(60);
    expect(options()[0]?.getAttribute("aria-setsize")).toBe("1501");
  }, 30_000);

  it("only reads in a protected document, and says why", () => {
    const editor = open(
      changed(BODY, { controls: { [PROTECTION]: protectionEntry("trackedChanges", null, false) } }),
    );
    act(() => void editor.run(toggleReviewingPane));
    const accept = within(pane()).getByRole("button", { name: "Accept" });
    expect(accept.getAttribute("aria-disabled")).toBe("true");
    expect(accept.title).toContain("protected");
    fireEvent.click(accept);
    expect(reviewList(editor.state)).toHaveLength(4);
  });

  it("speaks the interface's language", () => {
    const editor = open(changed(BODY), { locale: es });
    act(() => void editor.run(toggleReviewingPane));
    const region = screen.getByRole("region", { name: "Panel de revisiones" });
    expect(within(region).getAllByRole("option")[1]?.textContent).toContain("Eliminado: two");
  });
});

describe("Show Markup", () => {
  const menu = () => {
    fireEvent.click(screen.getByRole("button", { name: "Show Markup" }));
    return screen.getByRole("menu", { name: "Show Markup" });
  };
  const pick = (name: string | RegExp) =>
    fireEvent.click(within(menu()).getByRole("menuitemcheckbox", { name }));
  const page = () => document.querySelector(".foli-content") as HTMLElement;

  it("leaves kinds and people out of what the pages mark, not out of the document", () => {
    const editor = open(changed(BODY));
    const before = JSON.stringify(editor.getDocument());
    review();
    expect(page().querySelectorAll("ins, del")).toHaveLength(3);
    pick("Insertions and deletions");
    expect((page().querySelector("del") as HTMLElement).style.display).toBe("none");
    expect((page().querySelector("ins[title*=Ana]") as HTMLElement).style.textDecorationLine).toBe(
      "none",
    );
    pick("Insertions and deletions");
    pick(/^Bo/);
    expect((page().querySelector("del") as HTMLElement).style.display).toBe("none");
    expect((page().querySelector("ins[title*=Ana]") as HTMLElement).style.textDecorationLine).toBe(
      "underline",
    );
    expect(within(menu()).getByRole("menuitemcheckbox", { name: /^Bo/ }).ariaChecked).toBe("false");
    fireEvent.click(screen.getByRole("menuitemcheckbox", { name: /^All reviewers/ }));
    expect(trackState(editor.state)?.markup?.hiddenAuthors).toEqual([]);
    expect(JSON.stringify(editor.getDocument())).toBe(before);
    expect(editor.can(undo)).toBe(false);
  });

  it("takes deletions out of the line into balloons", () => {
    open(changed(BODY));
    review();
    pick(/^Show revisions in balloons/);
    expect((page().querySelector("del") as HTMLElement).style.display).toBe("none");
    expect(page().hasAttribute("data-foli-balloons")).toBe(true);
    pick(/^Show all revisions inline/);
    expect((page().querySelector("del") as HTMLElement).style.display).toBe("");
    expect(page().hasAttribute("data-foli-balloons")).toBe(false);
  });

  it("prints the deletions in the line: paper has no balloons", () => {
    open(changed(BODY));
    review();
    pick(/^Show revisions in balloons/);
    const shown = () => (page().querySelector("del") as HTMLElement).style.display;
    fireEvent(window, new Event("beforeprint"));
    expect([shown(), page().hasAttribute("data-foli-balloons")]).toEqual(["", false]);
    fireEvent(window, new Event("afterprint"));
    expect([shown(), page().hasAttribute("data-foli-balloons")]).toEqual(["none", true]);
  });

  it("accepts all changes shown, leaving the rest", () => {
    const editor = open(changed(BODY));
    review();
    const accept = () => {
      fireEvent.click(screen.getByRole("button", { name: "Accept changes" }));
      return within(screen.getByRole("menu", { name: "Accept changes" })).getByRole("menuitem", {
        name: "Accept all changes shown",
      });
    };
    const off = accept();
    expect(off.getAttribute("aria-disabled")).toBe("true");
    fireEvent.keyDown(off, { key: "Escape" });
    pick(/^Bo/);
    fireEvent.click(accept());
    expect(reviewList(editor.state).map((e) => e.author)).toEqual(["Bo", "Bo"]);
  });
});
