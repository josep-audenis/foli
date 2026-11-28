// @vitest-environment jsdom
import { createDocument, createEditor, setViewLayout, undoDepth, viewLayout } from "@folijs/core";
import { act, cleanup, render } from "@testing-library/react";
import { afterEach, describe, expect, it } from "vitest";
import { FoliCanvas } from "./index.js";

afterEach(cleanup);

const doc = createDocument({
  type: "doc",
  content: [{ type: "paragraph", content: [{ type: "text", text: "Hello" }] }],
});

describe("views (37.4)", () => {
  it("are the editor's setting: no step, nothing to undo", () => {
    const editor = createEditor({ document: doc });
    expect(viewLayout(editor.state)).toBe("print");
    expect(editor.run(setViewLayout("web"))).toBe(true);
    expect(viewLayout(editor.state)).toBe("web");
    expect(editor.run(setViewLayout("web"))).toBe(false);
    expect(undoDepth(editor.state)).toBe(0);
  });

  it("make another view on the same editor: its document, history and selection go on", () => {
    const editor = createEditor({ document: doc });
    const { container, rerender } = render(<FoliCanvas editor={editor} />);
    const content = container.querySelector(".foli-content") as HTMLElement;
    expect(content.querySelector(".foli-page")).not.toBeNull();
    act(() => {
      editor.commands.insertText("Hi ");
    });
    const head = editor.state.selection.head;
    act(() => {
      editor.run(setViewLayout("web"));
    });
    expect(content.getAttribute("data-foli-layout")).toBe("web");
    expect(content.querySelector(".foli-page")).toBeNull();
    expect(content.querySelector(".foli-story-flow")).not.toBeNull();
    expect(container.firstElementChild?.className).toBe("foli-canvas foli-canvas-web");
    expect(editor.state.selection.head).toBe(head);
    expect(undoDepth(editor.state)).toBe(1);
    // Read Mode reads.
    act(() => {
      editor.run(setViewLayout("read"));
    });
    expect(content.getAttribute("contenteditable")).toBe("false");
    // The prop wins over the editor's.
    rerender(<FoliCanvas editor={editor} layout="print" />);
    expect(content.getAttribute("data-foli-layout")).toBeNull();
    expect(content.getAttribute("contenteditable")).toBe("true");
    act(() => {
      editor.commands.undo();
    });
    expect(editor.state.doc.textContent).toBe("Hello");
  });
});
