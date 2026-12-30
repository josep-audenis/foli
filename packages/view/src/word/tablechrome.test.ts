// @vitest-environment jsdom
import {
  CellSelection,
  createDocument,
  createEditor,
  type NodeJSON,
  parseDocument,
  setTrackChanges,
  TextSelection,
  toggleGridlines,
  undo,
} from "@folijs/core";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { EditorView } from "../index.js";

/** Gridlines, the "+", the table's handle, Draw Table and Eraser (Phase 53), over a laid out page. */

const p = (value = ""): NodeJSON => ({
  type: "paragraph",
  ...(value ? { content: [{ type: "text", text: value }] } : {}),
});
const line = { style: "single", size: 4, space: 0, color: "auto" };
const cell = (value: string, attrs?: NodeJSON["attrs"]): NodeJSON => ({
  type: "tableCell",
  ...(attrs ? { attrs } : {}),
  content: [p(value)],
});
const TABLE: NodeJSON = {
  type: "table",
  attrs: { grid: [1500, 1500] },
  content: [
    { type: "tableRow", content: [cell("a1", { borders: { right: line } }), cell("b1")] },
    { type: "tableRow", content: [cell("a2"), cell("b2")] },
  ],
};

const views: EditorView[] = [];
/** Where things are: the table at 100,100, each cell 100 × 20; a paragraph above, one below. */
const box = (left: number, top: number, width: number, height: number) =>
  new DOMRect(left, top, width, height);
beforeEach(() => {
  vi.stubGlobal(
    "DOMRect",
    class {
      constructor(
        readonly left: number,
        readonly top: number,
        readonly width: number,
        readonly height: number,
      ) {}
      get right() {
        return this.left + this.width;
      }
      get bottom() {
        return this.top + this.height;
      }
    },
  );
  vi.spyOn(Element.prototype, "getBoundingClientRect").mockImplementation(function (this: Element) {
    const at = this.textContent ?? "";
    if (this.localName === "td") {
      const column = at.startsWith("b") ? 1 : 0;
      return box(100 + 100 * column, 100 + 20 * (Number(at[1]) - 1), 100, 20);
    }
    if (this.localName === "tr") return box(100, 100 + 20 * (Number(at[1]) - 1), 200, 20);
    if (this.localName === "table") return box(100, 100, 200, 40);
    if (this.localName === "p" && at === "Before") return box(100, 60, 400, 20);
    if (this.localName === "p" && at === "End") return box(100, 180, 400, 20);
    if (this.localName === "p" && at === "After") return box(100, 160, 400, 20);
    if (this.localName === "div" && this.getAttribute("data-foli-frame") === "table")
      return box(100, 100, 400, 40);
    if (this.classList.contains("foli-page") || this.contains(document.body))
      return box(0, 0, 800, 600);
    return box(0, 0, 800, this.closest(".foli-page") ? 20 : 600);
  });
});
afterEach(() => {
  for (const view of views.splice(0)) view.destroy();
  document.body.replaceChildren();
  vi.restoreAllMocks();
  vi.unstubAllGlobals();
});

function mount(
  options: { editable?: boolean; layout?: "web" } = {},
  content = [p("Before"), TABLE, p("After"), p("End")],
) {
  const host = document.createElement("div");
  document.body.append(host);
  const editor = createEditor({
    document: parseDocument(createDocument({ type: "doc", content })),
  });
  const view = new EditorView(host, editor, options);
  views.push(view);
  const td = (text: string) =>
    [...host.querySelectorAll("td")].find((e) => e.textContent === text) as HTMLElement;
  return { host, editor, view, td };
}

/** jsdom has no PointerEvent of its own. */
function pointer(
  target: EventTarget,
  type: string,
  x: number,
  y: number,
  init: { buttons?: number; pointerType?: string } = {},
) {
  const event = new MouseEvent(type, {
    bubbles: true,
    cancelable: true,
    clientX: x,
    clientY: y,
    buttons: init.buttons ?? 0,
  });
  Object.defineProperties(event, {
    pointerType: { value: init.pointerType ?? "mouse" },
    pointerId: { value: 1 },
    isPrimary: { value: true },
  });
  target.dispatchEvent(event);
  return event;
}
const plus = () => document.querySelector<HTMLElement>("[data-foli-table-plus]");
const handle = () => document.querySelector<HTMLElement>("[data-foli-table-move]");
type Mounted = ReturnType<typeof mount>;
const rows = ({ editor }: Mounted) => {
  const out: string[][] = [];
  editor.state.doc.descendants((node) => {
    if (node.type.name !== "tableRow") return true;
    const cells: string[] = [];
    node.forEach((c) => void cells.push(c.textContent));
    out.push(cells);
    return false;
  });
  return out;
};
const order = ({ editor }: Mounted) => {
  const out: string[] = [];
  editor.state.doc.forEach(
    (node) => void out.push(node.type.name === "table" ? "[]" : node.textContent),
  );
  return out;
};

describe("gridlines (53.1)", () => {
  it("marks the edges no border is drawn on, of tables drawn later too, and only while on", async () => {
    const at = mount();
    expect(at.host.querySelector("[data-foli-bare]")).toBeNull();
    at.editor.run(toggleGridlines);
    expect(at.host.hasAttribute("data-foli-gridlines")).toBe(true);
    // Its own right border; the bottom is the cell below's to mark.
    expect(at.td("a1").dataset.foliBare).toBe("top left");
    // The edge it shares with the bordered cell has a line already.
    expect(at.td("b1").dataset.foliBare).toBe("top right");
    expect(at.td("b2").dataset.foliBare).toBe("top left bottom right");
    // Nothing of it in the document, nor an undo step.
    expect(JSON.stringify(at.editor.getDocument())).not.toMatch(/gridlines|bare/);
    expect(at.editor.can(undo)).toBe(false);

    at.editor.dispatch(at.editor.state.tr.insertText("x", at.editor.state.doc.content.size - 1));
    const pos = at.editor.state.doc.child(0).nodeSize + 4;
    at.editor.dispatch(at.editor.state.tr.insertText("z", pos + 2));
    await new Promise((resolve) => setTimeout(resolve));
    for (const table of at.host.querySelectorAll("table"))
      expect(table.querySelector("[data-foli-bare]")).not.toBeNull();
    at.editor.run(toggleGridlines);
    expect(at.host.hasAttribute("data-foli-gridlines")).toBe(false);
  });
});

describe("gridlines of a long table", () => {
  it("are marked on the row typed in, the others kept", async () => {
    const rows = Array.from({ length: 12 }, (_, r) => ({
      type: "tableRow",
      content: [cell(`a${r}`), cell(`b${r}`)],
    }));
    const long = { type: "table", attrs: { grid: [1500, 1500], layout: "fixed" }, content: rows };
    const at = mount({}, [p("Before"), long, p("End")]);
    at.editor.run(toggleGridlines);
    const table = at.host.querySelector("table") as HTMLTableElement;
    const bare = () => [...table.rows].map((tr) => tr.cells[0]?.dataset.foliBare);
    const all = [...Array(11).fill("top left"), "top left bottom"];
    expect(bare()).toEqual(all);
    const row9 = table.rows[9];
    let pos = at.editor.state.doc.child(0).nodeSize + 1;
    for (let r = 0; r < 4; r++) pos += at.editor.state.doc.child(1).child(r).nodeSize;
    at.editor.dispatch(at.editor.state.tr.insertText("x", pos + 3));
    await new Promise((resolve) => setTimeout(resolve));
    expect(at.host.querySelector("table")).toBe(table);
    expect(table.rows[9]).toBe(row9);
    expect(bare()).toEqual(all);
    // Typed in while they are off: all there once they are on again.
    at.editor.run(toggleGridlines);
    at.editor.dispatch(at.editor.state.tr.insertText("y", pos + 3));
    at.editor.run(toggleGridlines);
    expect(at.host.querySelector("table")).toBe(table);
    expect(bare()).toEqual(all);
  });
});

describe('the "+" and the handle (53.7)', () => {
  it("offers a row beside a line between rows, and puts it there", () => {
    const at = mount();
    pointer(at.td("a1"), "pointerover", 110, 105);
    expect(handle()).not.toBeNull();
    expect(plus()).toBeNull();
    pointer(document.body, "pointermove", 95, 120);
    expect(plus()?.dataset.axis).toBe("row");
    pointer(plus() as HTMLElement, "pointerdown", 95, 120, { buttons: 1 });
    expect(rows(at)).toEqual([
      ["a1", "b1"],
      ["", ""],
      ["a2", "b2"],
    ]);
    // The document changed: what showed was of the one before.
    expect(plus() ?? handle()).toBeNull();
    at.editor.run(undo);
    expect(rows(at)).toHaveLength(2);
  });

  it("offers a column above a line between columns, not while tracking", () => {
    const at = mount();
    pointer(at.td("a1"), "pointerover", 110, 105);
    pointer(document.body, "pointermove", 200, 98);
    expect(plus()?.dataset.axis).toBe("column");
    pointer(plus() as HTMLElement, "pointerdown", 200, 98, { buttons: 1 });
    expect(rows(at)[0]).toEqual(["a1", "", "b1"]);
    at.editor.run(undo);
    at.editor.run(setTrackChanges(true));
    pointer(at.td("a1"), "pointerover", 110, 105);
    pointer(document.body, "pointermove", 200, 98);
    expect(plus()).toBeNull();
  });

  it("shows nothing for touch, read-only, a selection being dragged, or away from the table", () => {
    const at = mount();
    pointer(at.td("a1"), "pointerover", 110, 105, { pointerType: "touch" });
    expect(handle()).toBeNull();
    pointer(at.td("a1"), "pointerover", 110, 105, { buttons: 1 });
    expect(handle()).toBeNull();
    pointer(at.td("a1"), "pointerover", 110, 105);
    pointer(document.body, "pointermove", 95, 120, { buttons: 1 });
    expect(plus()).toBeNull();
    pointer(document.body, "pointermove", 500, 400);
    expect(handle()).toBeNull();
    at.view.setOptions({ editable: false });
    pointer(at.td("a1"), "pointerover", 110, 105);
    expect(handle()).toBeNull();
  });

  it("goes when another's change comes in, before it can act on another place", () => {
    const at = mount();
    pointer(at.td("a1"), "pointerover", 110, 105);
    pointer(document.body, "pointermove", 95, 120);
    expect(plus()).not.toBeNull();
    at.editor.dispatch(at.editor.state.tr.insertText("x", 1));
    expect(plus() ?? handle()).toBeNull();
  });

  it("selects the table on a click of the handle, and moves it where it is dragged", () => {
    const at = mount();
    pointer(at.td("a1"), "pointerover", 110, 105);
    pointer(handle() as HTMLElement, "pointerdown", 90, 92, { buttons: 1 });
    pointer(document, "pointerup", 90, 92);
    expect(at.editor.state.selection).toBeInstanceOf(CellSelection);

    pointer(at.td("a1"), "pointerover", 110, 105);
    const after = [...at.host.querySelectorAll("p")].find(
      (e) => e.textContent === "After",
    ) as Element;
    document.elementFromPoint = () => after;
    pointer(handle() as HTMLElement, "pointerdown", 90, 92, { buttons: 1 });
    pointer(document, "pointermove", 95, 178, { buttons: 1 });
    expect(document.querySelector<HTMLElement>("[data-foli-table-place]")?.style.top).toBe("179px");
    pointer(document, "pointerup", 95, 178);
    expect(order(at)).toEqual(["Before", "After", "[]", "End"]);
    expect(document.querySelector("[data-foli-table-place]")).toBeNull();
    at.editor.run(undo);
    expect(order(at)).toEqual(["Before", "[]", "After", "End"]);
  });

  it("lets Escape call the move off", () => {
    const at = mount();
    pointer(at.td("a1"), "pointerover", 110, 105);
    const after = [...at.host.querySelectorAll("p")].find(
      (e) => e.textContent === "After",
    ) as Element;
    document.elementFromPoint = () => after;
    pointer(handle() as HTMLElement, "pointerdown", 90, 92, { buttons: 1 });
    pointer(document, "pointermove", 95, 178, { buttons: 1 });
    document.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", cancelable: true }));
    pointer(document, "pointerup", 95, 178);
    expect(order(at)).toEqual(["Before", "[]", "After", "End"]);
  });
});

describe("Draw Table and Eraser (53.6)", () => {
  const draw = (target: Element, from: [number, number], to: [number, number]) => {
    pointer(target, "pointerdown", ...from, { buttons: 1 });
    pointer(document, "pointermove", ...to, { buttons: 1 });
    pointer(document, "pointerup", ...to);
  };

  it("parts the cells a line is drawn down or across, until Escape", () => {
    const at = mount();
    const ended = vi.fn();
    expect(at.editor.storyView?.drawTable?.("draw", ended)).toBe(true);
    draw(at.td("a1"), [150, 101], [152, 139]);
    expect(rows(at)).toEqual([
      ["a1", "", "b1"],
      ["a2", "", "b2"],
    ]);
    at.editor.run(undo);
    draw(at.td("a1"), [101, 110], [199, 112]);
    expect(rows(at)).toHaveLength(3);
    // A press alone draws nothing.
    const before = rows(at);
    draw(at.td("b2"), [250, 130], [251, 131]);
    expect(rows(at)).toEqual(before);
    document.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", cancelable: true }));
    expect(ended).toHaveBeenCalledOnce();
    expect(at.host.hasAttribute("data-foli-table-mode")).toBe(false);
  });

  it("draws and joins in Web Layout, where there are no pages", () => {
    const at = mount({ layout: "web" });
    expect(at.host.querySelector(".foli-page")).toBeNull();
    expect(at.editor.storyView?.drawTable?.("draw")).toBe(true);
    draw(at.td("a1"), [150, 101], [152, 139]);
    expect(rows(at)[0]).toEqual(["a1", "", "b1"]);
    at.editor.run(undo);
    draw(at.host.querySelector("p") as Element, [120, 62], [420, 142]);
    expect(at.host.querySelectorAll("table").length).toBe(2);
    at.editor.run(undo);
    at.editor.storyView?.drawTable?.("erase");
    draw(at.td("a1"), [199, 110], [199, 110]);
    expect(rows(at)[0]).toEqual(["a1b1"]);
  });

  it("draws a new table where the page has none", () => {
    const at = mount();
    at.editor.storyView?.drawTable?.("draw");
    const before = at.host.querySelector("p") as Element;
    draw(before, [120, 62], [420, 142]);
    expect(at.host.querySelectorAll("table").length).toBe(2);
    expect(document.querySelector("[data-foli-drawn-outline]")).toBeNull();
  });

  it("rubs the line between two cells out: they become one", () => {
    const at = mount();
    expect(at.editor.storyView?.drawTable?.("erase")).toBe(true);
    pointer(at.td("a1"), "pointerdown", 198, 110, { buttons: 1 });
    expect(rows(at)[0]).toEqual(["a1b1"]);
    // Its text is not the caret's meanwhile.
    expect(at.editor.state.selection).toBeInstanceOf(TextSelection);
  });

  it("is not there in a read-only document", () => {
    const at = mount({ editable: false });
    expect(at.editor.storyView?.drawTable?.("draw")).toBeFalsy();
  });
});
