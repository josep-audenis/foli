// @vitest-environment jsdom
import {
  createEditor,
  type Editor,
  type FoliDocument,
  protectDocument,
  toggleAccessibilityPane,
  undo,
} from "@folijs/core";
import { act, cleanup, fireEvent, render, screen, within } from "@testing-library/react";
import { afterEach, describe, expect, it, vi } from "vitest";
import { FoliAccessibility } from "./FoliAccessibility.js";

afterEach(() => {
  cleanup();
  vi.useRealTimers();
});

const p = (...content: unknown[]) => ({
  type: "paragraph",
  content: content.map((c) => (typeof c === "string" ? { type: "text", text: c } : c)),
});
const row = (...cells: string[]) => ({
  type: "tableRow",
  content: cells.map((c) => ({ type: "tableCell", content: [p(c)] })),
});
const picture = {
  type: "picture",
  attrs: { resource: "r", width: 914400, height: 914400 },
};
const faint = {
  type: "text",
  text: "faint",
  marks: [{ type: "color", attrs: { value: "DDDDDD" } }],
};
const document_ = (content: unknown[]): FoliDocument =>
  ({
    schemaVersion: 20,
    section: {},
    defaults: { run: [{ type: "lang", attrs: { value: "en-GB" } }] },
    styles: [{ id: "Normal", type: "paragraph", name: "Normal", isDefault: true }],
    numbering: { abstracts: [], instances: [] },
    comments: [],
    content: { type: "doc", content },
    resources: { r: { contentType: "image/png", url: "x.png" } },
  }) as unknown as FoliDocument;

function open(content: unknown[], readOnly = false): Editor {
  const editor = createEditor({ document: document_(content), author: "Ana" });
  editor.run(toggleAccessibilityPane);
  render(<FoliAccessibility editor={editor} readOnly={readOnly} />);
  return editor;
}
const count = () => screen.getByRole("status").textContent;
const button = (name: string) => screen.getByRole("button", { name });

describe("FoliAccessibility", () => {
  it("lists the issues by severity, each explained; gone to; closed by its switch", () => {
    const editor = open([
      p("Hello ", picture, faint),
      { type: "table", content: [row("Name", "Age"), row("Ana", "3")] },
      p("End"),
    ]);
    expect(count()).toBe("Accessibility issues: 4");
    expect(screen.getAllByRole("heading", { level: 3 }).map((h) => h.textContent)).toEqual([
      "Errors",
      "Warnings",
      "Tips",
    ]);
    screen.getByText("Missing alt text (1)");
    screen.getByText(/hear its alt text instead/);
    const reveal = vi.fn(() => true);
    const hint = vi.fn(() => true);
    Object.assign(editor, { storyView: { reveal, hint } });
    fireEvent.click(button("faint · 1.3:1"));
    expect(reveal).toHaveBeenCalledWith({ story: null, from: 8, to: 13 });
    // A table: its first cell, not all of it selected.
    fireEvent.click(button("Name Age Ana 3"));
    expect(reveal).toHaveBeenLastCalledWith({ story: null, from: 17, to: 17 });
    expect(hint).toHaveBeenCalledTimes(1);
    fireEvent.click(button("Close"));
    expect(screen.queryByRole("region", { name: "Accessibility" })).toBeNull();
  });

  it("fixes with a press, one undo each, the focus kept in the pane", () => {
    const editor = open([p("Hello ", picture, faint)]);
    fireEvent.click(button("Make the text readable"));
    expect(count()).toBe("Accessibility issues: 2");
    expect(document.activeElement).toBe(screen.getByRole("status"));
    act(() => {
      editor.run(undo);
    });
    expect(JSON.stringify(editor.getDocument())).toContain("DDDDDD");
    fireEvent.click(button("Add alt text"));
    const field = screen.getByRole("textbox", { name: "Alt text" });
    expect(document.activeElement).toBe(field);
    // Nothing written: nothing done.
    fireEvent.click(button("OK"));
    expect(document.activeElement).toBe(field);
    fireEvent.change(field, { target: { value: "A dog" } });
    fireEvent.click(button("OK"));
    expect(JSON.stringify(editor.getDocument())).toContain('"alt":"A dog"');
    act(() => {
      editor.run(undo);
    });
    expect(JSON.stringify(editor.getDocument())).not.toContain("A dog");
  });

  it("marks a picture decorative, and titles the document", () => {
    const editor = open([p("Hello ", picture)]);
    fireEvent.click(button("Add alt text"));
    fireEvent.click(button("Decorative"));
    expect(JSON.stringify(editor.getDocument())).toContain('"decorative":true');
    fireEvent.click(button("Add a title"));
    const field = screen.getByRole("textbox", { name: "Title" });
    fireEvent.keyDown(field, { key: "Escape" });
    // The field went, the pane is there.
    expect(screen.queryByRole("textbox")).toBeNull();
    fireEvent.click(button("Add a title"));
    fireEvent.change(screen.getByRole("textbox", { name: "Title" }), { target: { value: "Plan" } });
    fireEvent.click(button("OK"));
    expect(editor.getDocument().properties?.title).toBe("Plan");
    expect(count()).toBe("No accessibility issues found.");
  });

  it("checks again when the document rests, and finds the place where it is now", () => {
    vi.useFakeTimers();
    const editor = open([p("Hello "), p("x", picture)]);
    editor.select(1);
    act(() => {
      editor.commands.insertText("More ");
    });
    // Pressed before the next check: the picture, five places on.
    fireEvent.click(button("Add alt text"));
    fireEvent.click(button("Decorative"));
    expect(JSON.stringify(editor.getDocument())).toContain('"decorative":true');
    act(() => {
      editor.run(undo);
    });
    expect(count()).toBe("Accessibility issues: 1");
    act(() => {
      vi.advanceTimersByTime(1100);
    });
    expect(count()).toBe("Accessibility issues: 2");
  });

  it("keeps alt text being written with its picture, and lets it go with it", () => {
    vi.useFakeTimers();
    const other = { type: "picture", attrs: { ...picture.attrs, width: 457200 } };
    const editor = open([p("Hello "), p("one ", picture, "!")]);
    fireEvent.click(button("Add alt text"));
    fireEvent.change(screen.getByRole("textbox"), { target: { value: "The first" } });
    const wait = () =>
      act(() => {
        vi.advanceTimersByTime(1100);
      });
    // Another person's, before it.
    const node = editor.state.schema.nodeFromJSON(other);
    act(() => editor.dispatch(editor.state.tr.insert(1, node)));
    wait();
    const field = screen.getByRole<HTMLInputElement>("textbox");
    expect(field.value).toBe("The first");
    fireEvent.submit(field.closest("form") as HTMLFormElement);
    const alts: unknown[] = [];
    editor.state.doc.descendants((n) => {
      if (n.type.name === "picture") alts.push(n.attrs.alt ?? null);
    });
    expect(alts).toEqual([null, "The first"]);
    // The other one, taken away while its text is written.
    fireEvent.click(button("Add alt text"));
    act(() => editor.dispatch(editor.state.tr.delete(1, 2)));
    wait();
    expect(screen.queryByRole("textbox")).toBeNull();
  });

  it("only reads where the app or the document's protection says so", async () => {
    open([p(faint)], true);
    button("faint · 1.3:1");
    expect(screen.queryByRole("button", { name: "Make the text readable" })).toBeNull();
    cleanup();
    const editor = open([p(faint)]);
    await act(async () => {
      await protectDocument(editor, "readOnly");
    });
    const fix = button("Make the text readable");
    expect(fix.getAttribute("aria-disabled")).toBe("true");
    expect(fix.title).not.toBe("");
    fireEvent.click(fix);
    expect(JSON.stringify(editor.getDocument())).toContain("DDDDDD");
  });

  it("lists many a part at a time", () => {
    open(Array.from({ length: 120 }, (_, i) => p({ ...faint, text: `faint ${i}` })));
    const list = screen.getByText("Hard-to-read text contrast (120)").closest("details");
    expect(within(list as HTMLElement).getAllByRole("listitem")).toHaveLength(50);
    fireEvent.click(button("Show more"));
    expect(within(list as HTMLElement).getAllByRole("listitem")).toHaveLength(100);
  });
});
