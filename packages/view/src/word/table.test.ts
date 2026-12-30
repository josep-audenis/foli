// @vitest-environment jsdom
import {
  CellSelection,
  createDocument,
  createEditor,
  type NodeJSON,
  NodeSelection,
  parseDocument,
  TextSelection,
} from "@folijs/core";
import { type WordContext, wordContext } from "@folijs/core/internal";
import { afterEach, describe, expect, it } from "vitest";
import { EditorView, FOLI_MIME, renderDocument } from "../index.js";
import type { BlockDesc } from "../render.js";
import { breaksOf, cutTable, type Lines, type Measure } from "../view.js";
import type { WordBlockDesc } from "./edit.js";
import {
  changedRows,
  collect,
  FRAME_ATTR,
  type Frame,
  frameElement,
  REPEATED_ATTR,
  rowElements,
  withNeighbours,
} from "./table.js";

/** Tables in the editable view (10.5): cell paragraphs are blocks with positions of their own. */

const text = (value: string): NodeJSON => ({ type: "text", text: value });
const p = (value = ""): NodeJSON => ({
  type: "paragraph",
  ...(value ? { content: [text(value)] } : {}),
});
const cell = (value: string, attrs?: Record<string, unknown>): NodeJSON => ({
  type: "tableCell",
  ...(attrs ? { attrs } : {}),
  content: [p(value)],
});
const row = (cells: NodeJSON[], attrs?: Record<string, unknown>): NodeJSON => ({
  type: "tableRow",
  ...(attrs ? { attrs } : {}),
  content: cells,
});

/** A header row, a category merged down over two rows, a row spanning two columns. */
const TABLE: NodeJSON = {
  type: "table",
  attrs: { grid: [2000, 3000, 1000] },
  content: [
    row([cell("Category"), cell("Item"), cell("Price")], { header: true }),
    row([cell("Fruit", { vMerge: "restart" }), cell("Apples"), cell("10")]),
    row([cell("", { vMerge: "continue" }), cell("Pears"), cell("20")]),
    row([cell("Total", { gridSpan: 2 }), cell("30")]),
  ],
};

const views: EditorView[] = [];
afterEach(() => {
  for (const view of views.splice(0)) view.destroy();
  document.body.replaceChildren();
});

function mount(content: NodeJSON[] = [p("Before"), TABLE, p("After")]) {
  const host = document.createElement("div");
  document.body.append(host);
  const editor = createEditor({
    document: parseDocument(createDocument({ type: "doc", content })),
  });
  const view = new EditorView(host, editor);
  views.push(view);
  return { host, editor, view };
}

/** The model position at the start of the paragraph whose text is `value`. */
function startOf(editor: ReturnType<typeof createEditor>, value: string): number {
  let at = -1;
  editor.state.doc.descendants((node, pos) => {
    if (at < 0 && node.isTextblock && node.textContent === value) at = pos + 1;
  });
  return at;
}

const settle = () => new Promise((resolve) => setTimeout(resolve));

describe("a table in the editable view", () => {
  it("is drawn from the model: rows, cells, spans and merges", () => {
    const { host } = mount();
    const wrapper = host.querySelector(`[${FRAME_ATTR}="table"]`) as HTMLElement;
    const rows = [...wrapper.querySelectorAll(":scope > table > tbody > tr")];
    expect(rows.length).toBe(4);
    expect(rows[0]?.hasAttribute("data-foli-header")).toBe(true);
    const [fruit] = [...(rows[1]?.children ?? [])] as HTMLTableCellElement[];
    expect(fruit?.rowSpan).toBe(2);
    // The covered cell's paragraph stays in the DOM, in document order, not laid out.
    const covered = rows[2]?.querySelector(`[${FRAME_ATTR}="covered"]`) as HTMLElement;
    expect(covered.style.display).toBe("none");
    expect(rows[3]?.children[0]).toHaveProperty("colSpan", 2);
    expect(wrapper.querySelectorAll("col").length).toBe(3);
  });

  it("maps positions in cells both ways", () => {
    const { editor, view } = mount();
    for (const value of ["Category", "Apples", "30", "After"]) {
      const pos = startOf(editor, value) + 1;
      const point = view.domFromPos(pos);
      expect(point.node.textContent, value).toBe(value);
      expect(view.posFromDOM(point.node, point.offset)).toBe(pos);
    }
    // A point in a cell element (not in a paragraph): before the first block after it, as
    // between top-level blocks (a selection there snaps into the paragraph).
    const td = view.domFromPos(startOf(editor, "Pears")).node.parentElement?.closest("td");
    expect(view.posFromDOM(td as Node, 0)).toBe(startOf(editor, "Pears") - 1);
  });

  it("reads back what the browser typed in a cell", async () => {
    const { editor, view } = mount();
    const point = view.domFromPos(startOf(editor, "Pears") + 5);
    (point.node as Text).data = "Pearsx";
    await settle();
    expect(startOf(editor, "Pearsx")).toBeGreaterThan(0);
    expect(startOf(editor, "Apples")).toBeGreaterThan(0);
    expect(() => parseDocument(editor.getDocument())).not.toThrow();
  });

  it("types into a cell through the model", () => {
    const { editor } = mount();
    const at = startOf(editor, "Apples") + 6;
    editor.dispatch(editor.state.tr.setSelection(TextSelection.create(editor.state.doc, at)));
    editor.commands.insertText(" and plums");
    expect(startOf(editor, "Apples and plums")).toBeGreaterThan(0);
  });

  it("draws a cell's vertical text in a box written that way, in both renderers (42.10)", () => {
    const table: NodeJSON = {
      type: "table",
      attrs: { grid: [2000, 2000, 2000, 2000] },
      content: [
        row([
          cell("Down", { textDirection: "tbRl" }),
          cell("Up", { textDirection: "btLr", verticalAlign: "bottom" }),
          cell("Rotated", { textDirection: "lrTbV" }),
          cell("Plain"),
          // Not a direction, though an object's key.
          cell("Odd", { textDirection: "constructor" }),
        ]),
      ],
    };
    const { host, editor, view } = mount([table, p()]);
    const boxes = (root: ParentNode) =>
      [...root.querySelectorAll("td")].map((td) => {
        const box = td.firstElementChild as HTMLElement;
        return box.localName === "div"
          ? [
              box.style.writingMode,
              box.style.inlineSize,
              box.style.marginLeft,
              box.style.marginRight,
            ]
          : "horizontal";
      });
    expect(boxes(host)).toEqual([
      ["vertical-rl", "max-content", "auto", ""],
      // Bottom aligned, bottom to top: at the right edge (Word's alignment turns with the text).
      ["sideways-lr", "max-content", "auto", ""],
      "horizontal",
      "horizontal",
      "horizontal",
    ]);
    const box = host.querySelector("td > div") as HTMLElement;
    expect(box.hasAttribute(FRAME_ATTR)).toBe(true);
    // No longer than the page's text (where Word wraps it): the editor's page (A4) less its
    // margins, less 2px for the cell's borders.
    expect(Number.parseFloat(box.style.maxInlineSize)).toBeCloseTo(
      ((297 - 50.8) * 96) / 25.4 - 2,
      1,
    );
    // Positions in the vertical cell map both ways.
    const pos = startOf(editor, "Down") + 2;
    const point = view.domFromPos(pos);
    expect(box.contains(point.node)).toBe(true);
    expect(view.posFromDOM(point.node, point.offset)).toBe(pos);
    const printed = document.createElement("div");
    document.body.append(printed);
    renderDocument(editor.getDocument(), printed);
    expect(boxes(printed)).toEqual(boxes(host));
    // On printed pages the row is not cut through its vertical text.
    expect(printed.querySelector("tr")?.hasAttribute("data-foli-cant-split")).toBe(true);
    // The same page (the document's section): the same length.
    expect((printed.querySelector("td > div") as HTMLElement).style.maxInlineSize).toBe(
      box.style.maxInlineSize,
    );
  });

  it("shows a table selected whole around its wrapper, and reads it back so", () => {
    const { host, editor } = mount();
    host.focus();
    const tablePos = editor.state.doc.child(0).nodeSize;
    editor.dispatch(editor.state.tr.setSelection(NodeSelection.create(editor.state.doc, tablePos)));
    const wrapper = host.querySelector(`[${FRAME_ATTR}="table"]`) as HTMLElement;
    expect(wrapper.classList.contains("foli-selected-node")).toBe(true);
    const sel = document.getSelection();
    expect(sel?.anchorNode).toBe(wrapper.parentNode);
    document.dispatchEvent(new Event("selectionchange"));
    expect(editor.state.selection).toBeInstanceOf(NodeSelection);
  });
});

describe("a table's fragment on a later page", () => {
  const context = () => {
    const editor = createEditor({
      document: parseDocument(createDocument({ type: "doc", content: [TABLE, p()] })),
    });
    return { editor, context: wordContext(editor.state) as WordContext };
  };

  it("draws the header rows again, not editable, and a merge continued from the page before", () => {
    const { editor, context: word } = context();
    const { items } = collect(editor.state.doc, word.resolver);
    const frame = items[0]?.frame;
    if (!frame) throw new Error("no table");
    expect(frame.headers).toBe(1);
    // Rows 2 and 3 on this page: the merge started on row 1, on the page before.
    const wrapper = frameElement(frame, [2, 3], [0], () => [], document);
    const rows = [...wrapper.querySelectorAll("tr")];
    expect(rows[0]?.getAttribute(REPEATED_ATTR)).toBe("");
    expect(rows[0]?.getAttribute("contenteditable")).toBe("false");
    expect(rows[0]?.textContent).toBe("CategoryItemPrice");
    // The continued merge gets a cell of its own here (3 cells, none hidden).
    expect(
      [...(rows[1]?.children ?? [])].filter((td) => (td as HTMLElement).style.display !== "none")
        .length,
    ).toBe(3);
    expect(rows[2]?.children.length ?? 0).toBe(2);
  });
});

describe("cutting a table across pages", () => {
  // A header row; a row whose first cell has two lines and second one; a last row.
  const SPLIT: NodeJSON = {
    type: "table",
    attrs: { grid: [2000, 2000] },
    content: [
      row([cell("H1"), cell("H2")], { header: true }),
      row([cell("long text"), cell("short")]),
      row([cell("x"), cell("")]),
    ],
  };
  const setup = (above = 0) => {
    const before = Array.from({ length: above }, () => p("above"));
    const editor = createEditor({
      document: parseDocument(createDocument({ type: "doc", content: [...before, SPLIT, p()] })),
    });
    const word = wordContext(editor.state) as WordContext;
    const { items, units } = collect(editor.state.doc, word.resolver);
    const frame = items[above]?.frame;
    if (!frame) throw new Error("no table");
    // Units: H1 0, H2 1, long text 2, short 3, x 4, empty 5. Fake blocks: lines by index.
    const blocks = units.map((_, u) => ({ u: u - above }) as unknown as WordBlockDesc);
    const LINES: Record<number, Lines> = {
      0: { starts: [0], bottoms: [20] },
      1: { starts: [0], bottoms: [20] },
      2: { starts: [0, 5], bottoms: [20, 40] },
      3: { starts: [0], bottoms: [20] },
      4: { starts: [0], bottoms: [20] },
      // An empty paragraph measured with no line.
      5: { starts: [], bottoms: [] },
    };
    const lines = (desc: BlockDesc) => LINES[(desc as unknown as { u: number }).u] as Lines;
    const measure: Measure = {
      height: 100,
      marginTop: 0,
      marginBottom: 0,
      box: 0,
      table: {
        zoom: [1, 1],
        rows: [
          { top: 0, bottom: 20 },
          { top: 20, bottom: 60 },
          { top: 60, bottom: 80 },
        ],
        tops: new Map([
          [0, 0],
          [1, 0],
          [2, 20],
          [3, 20],
          [4, 60],
          [5, 60],
        ]),
      },
    };
    return { frame, blocks, lines, measure };
  };

  it("breaks after rows and at the line ends inside a row that may split", () => {
    const { frame, blocks, lines, measure } = setup();
    // 40: the end of the first cell's first line and the second cell's only one; the table's
    // last break is its height.
    expect(breaksOf(frame, measure, blocks, 500, lines)).toEqual([20, 40, 60, 100]);
  });

  it("splits a row's cells at their own lines and repeats the header on the next page", () => {
    const { frame, blocks, lines, measure } = setup();
    breaksOf(frame, measure, blocks, 500, lines);
    const cut = cutTable(
      frame,
      measure,
      [
        { fromLine: 0, toLine: 2 },
        { fromLine: 2, toLine: Number.POSITIVE_INFINITY },
      ],
      blocks,
      lines,
    );
    expect(cut.parts).toEqual([
      { rows: [0, 1], headers: [] },
      { rows: [1, 2], headers: [0] },
    ]);
    // "long text": its first line here, its second on the next page, split after it.
    expect(cut.partOf.get(2)).toEqual([0, 1]);
    expect(cut.splits.get(2)).toEqual([5]);
    // "short" fits whole on the first page; the empty paragraph goes with its row.
    expect(cut.partOf.get(3)).toEqual([0]);
    expect(cut.splits.has(3)).toBe(false);
    expect(cut.partOf.get(5)).toEqual([1]);
  });

  it("splits it at the same places with paragraphs inserted above the table", () => {
    const { frame, blocks, lines, measure } = setup(2);
    breaksOf(frame, measure, blocks, 500, lines);
    const fragments = [
      { fromLine: 0, toLine: 2 },
      { fromLine: 2, toLine: Number.POSITIVE_INFINITY },
    ];
    const cut = cutTable(frame, measure, fragments, blocks, lines);
    expect(cut.partOf.get(4)).toEqual([0, 1]);
    expect(cut.splits.get(4)).toEqual([5]);
  });

  it("does not split a row that may not split", () => {
    const { frame, blocks, lines, measure } = setup();
    const kept = {
      ...frame,
      rows: frame.rows.map((r, i) => (i === 1 ? { ...r, cantSplit: true } : r)),
    };
    expect(breaksOf(kept, measure, blocks, 500, lines)).toEqual([20, 60, 100]);
    // Unless it is taller than a page.
    const { breaks: _, ...table } = measure.table as NonNullable<Measure["table"]>;
    expect(breaksOf(kept, { ...measure, table }, blocks, 30, lines)).toEqual([20, 40, 60, 100]);
  });
});

describe("a long table changed", () => {
  const style = {
    id: "Banded",
    type: "table",
    conditions: [{ type: "band1Horz", cell: { shading: { pattern: "clear", fill: "DDEEFF" } } }],
  };
  /** A header row, then `r1` to `r11`; rows 4 to 6 merged down in their first column. */
  const long = (changes: Record<number, NodeJSON> = {}, attrs = {}): NodeJSON => ({
    type: "table",
    attrs: { grid: [2000, 2000], layout: "fixed", style: "Banded", ...attrs },
    content: Array.from({ length: 12 }, (_, r) => {
      const vMerge = r === 4 ? "restart" : r === 5 || r === 6 ? "continue" : undefined;
      const cells = [cell(vMerge === "continue" ? "" : `r${r}`, vMerge && { vMerge }), cell("b")];
      return changes[r] ?? row(cells, r ? undefined : { header: true });
    }),
  });
  const setup = (table: NodeJSON) => {
    const document = createDocument({ type: "doc", content: [table, p("End")] });
    const editor = createEditor({
      document: parseDocument({ ...document, styles: [...document.styles, style] } as never),
    });
    const word = wordContext(editor.state) as WordContext;
    const frame = () => collect(editor.state.doc, word.resolver).items[0]?.frame as Frame;
    return { editor, frame };
  };
  const never = () => false;

  it("draws again the row typed in, and those merged with it", () => {
    const { editor, frame } = setup(long());
    const before = frame();
    expect(changedRows(before, frame(), never)).toEqual([]);
    editor.dispatch(editor.state.tr.insertText("x", startOf(editor, "r2")));
    expect(changedRows(before, frame(), never)).toEqual([2]);
    editor.dispatch(editor.state.tr.insertText("x", startOf(editor, "r4")));
    expect(changedRows(before, frame(), never)).toEqual([2, 4, 5, 6]);
  });

  it("draws again a row whose block is drawn anew though it did not change", () => {
    const { frame } = setup(long());
    const now = frame();
    expect(changedRows(now, now, (u) => u === now.rows[9]?.first)).toEqual([9]);
  });

  it("draws again the rows next to one whose top or bottom border changed", () => {
    const { editor, frame } = setup(long());
    const before = frame();
    const border = (text: string, borders: object) => {
      const { doc, tr } = editor.state;
      const at = startOf(editor, text) - 2;
      editor.dispatch(
        tr.setNodeMarkup(at, doc.type.schema.nodes.tableCell as never, {
          ...doc.nodeAt(at)?.attrs,
          borders,
        }),
      );
    };
    const line = { style: "single", size: 48, color: "auto" };
    border("r9", { bottom: line });
    expect(changedRows(before, frame(), never)).toEqual([8, 9, 10]);
    // All of a merge next to it.
    const thick = frame();
    border("r7", { top: line });
    expect(changedRows(thick, frame(), never)).toEqual([4, 5, 6, 7, 8]);
    // What the others see is as it was.
    const now = frame();
    border("r9", { bottom: line, left: { ...line, size: 4 } });
    expect(changedRows({ ...now, fit: "" }, { ...frame(), fit: "" }, never)).toEqual([9]);
  });

  it("draws again the rows a merge had, and those next to it", () => {
    const { editor, frame } = setup(long());
    const before = frame();
    const { doc, tr } = editor.state;
    let at = 1;
    for (let r = 0; r < 6; r++) at += doc.child(0).child(r).nodeSize;
    editor.dispatch(
      tr.setNodeMarkup(at + 1, doc.type.schema.nodes.tableCell as never, { vMerge: null }),
    );
    expect(changedRows(before, frame(), never)).toEqual([3, 4, 5, 6, 7]);
  });

  it("measures rows between their neighbours, with all of a merge next to them", () => {
    const { frame } = setup(long());
    expect(withNeighbours(frame(), [7])).toEqual([4, 5, 6, 7, 8]);
    expect(withNeighbours(frame(), [0, 10])).toEqual([0, 1, 9, 10, 11]);
  });

  it("draws it whole when its rows, its own properties or most of it changed", () => {
    const { editor, frame } = setup(long());
    const before = frame();
    expect(changedRows(before, before, () => true)).toBeNull();
    const { doc, tr } = editor.state;
    const table = doc.child(0);
    editor.dispatch(tr.setNodeMarkup(0, table.type, { ...table.attrs, look: { noHBand: true } }));
    expect(changedRows(before, frame(), never)).toBeNull();
    const fewer = setup(long());
    fewer.editor.dispatch(fewer.editor.state.tr.delete(1, 1 + table.child(0).nodeSize));
    expect(changedRows(before, fewer.frame(), never)).toBeNull();
  });

  it("draws it whole for a change in a row with a table in it", () => {
    const inner: NodeJSON = {
      type: "table",
      attrs: { grid: [900] },
      content: [row([cell("in")])],
    };
    const nested = row([{ type: "tableCell", content: [inner, p("after")] }, cell("b")]);
    const { editor, frame } = setup(long({ 9: nested }));
    const before = frame();
    editor.dispatch(editor.state.tr.insertText("x", startOf(editor, "r2")));
    expect(changedRows(before, frame(), never)).toEqual([2]);
    editor.dispatch(editor.state.tr.insertText("x", startOf(editor, "in")));
    expect(changedRows(before, frame(), never)).toBeNull();
  });

  it("keeps the rows of a part that stay as they are, and moves the others between parts", () => {
    const { editor, frame } = setup(long());
    const before = frame();
    // A block's element per unit.
    const doms = Array.from({ length: before.end }, () => document.createElement("p"));
    const draw = (
      now: Frame,
      rows: number[],
      headers: number[],
      drawn: ReadonlyMap<number, HTMLElement[]>,
      wrapper?: HTMLElement,
    ) =>
      frameElement(
        now,
        rows,
        headers,
        (r, c) => [doms[(now.rows[r]?.first ?? 0) + c] as Node],
        document,
        undefined,
        {
          shows: (r) => doms.slice(now.rows[r]?.first, now.rows[r]?.end),
          rows: drawn,
          wrapper,
        },
      );
    const rowsOf = (part: HTMLElement) => [...part.querySelectorAll("tr")];
    const one = draw(before, [0, 1, 2, 3], [], new Map());
    const two = draw(before, [4, 5, 6, 7, 8], [0], new Map());
    const drawn = () => rowElements([one, two]);
    const first = rowsOf(one);
    const second = rowsOf(two);

    // Row 2 changed: a new element for it, the others are the same.
    editor.dispatch(editor.state.tr.insertText("x", startOf(editor, "r2")));
    const typed = frame();
    expect(draw(typed, [0, 1, 2, 3], [], drawn(), one)).toBe(one);
    const now = rowsOf(one);
    expect(now.map((tr, i) => tr === first[i])).toEqual([true, true, false, true]);
    expect(now[2]?.contains(doms[4] as Node)).toBe(true);

    // Row 3 to the next page, over the merge: moved, not drawn again.
    const all = drawn();
    draw(typed, [0, 1, 2], [], all, one);
    draw(typed, [3, 4, 5, 6, 7, 8], [0], all, two);
    expect(rowsOf(one).length).toBe(3);
    const after = rowsOf(two);
    expect([after[0], ...after.slice(2)].every((tr, i) => tr === second[i])).toBe(true);
    expect(after[1]).toBe(first[3]);
    expect(after.map((tr) => tr.dataset.foliRow)).toEqual(["0", "3", "4", "5", "6", "7", "8"]);

    // The merge cut after its first row: its cells span other rows, those rows are new.
    draw(typed, [3, 4], [0], drawn(), two);
    const merge = rowsOf(two)[2];
    expect(merge).not.toBe(second[1]);
    expect(merge?.querySelector("td")?.rowSpan).toBe(1);

    // A header row changed: its copy on the later page too.
    editor.dispatch(editor.state.tr.insertText("x", startOf(editor, "r0")));
    draw(frame(), [3, 4], [0], drawn(), two);
    const copy = rowsOf(two)[0];
    expect(copy).not.toBe(second[0]);
    expect(copy?.textContent).toBe("xr0b");
  });

  it("draws again a row whose block was split, or that has another band", () => {
    const { frame } = setup(long());
    const now = frame();
    const doms = Array.from({ length: now.end }, () => document.createElement("p"));
    const redraw = (rows: readonly HTMLElement[]) => ({
      shows: (r: number) => doms.slice(now.rows[r]?.first, now.rows[r]?.end),
      rows: rowElements(rows),
    });
    const content = (r: number, c: number) => [doms[(now.rows[r]?.first ?? 0) + c] as Node];
    const draw = (frame: Frame, old: HTMLElement[]) =>
      frameElement(frame, [7, 8], [], content, document, undefined, redraw(old));
    const part = draw(now, []);
    const [seven, eight] = part.querySelectorAll("tr");
    doms[now.rows[7]?.first ?? 0] = document.createElement("p");
    const again = draw(now, [part]);
    expect(again.querySelectorAll("tr")[0]).not.toBe(seven);
    expect(again.querySelectorAll("tr")[1]).toBe(eight);
    // The same row nodes in a table without bands.
    const plain = setup(long({}, { look: { noHBand: true } })).frame();
    const rows = now.rows.map((r, i) => ({
      ...(plain.rows[i] as (typeof plain.rows)[0]),
      node: r.node,
    }));
    const unbanded = draw({ ...now, rows }, [again]);
    expect(unbanded.querySelectorAll("tr")[1]).not.toBe(eight);
  });

  it("keeps the other rows' elements in the view as one is typed in", () => {
    const { host, editor } = mount([p("Before"), long(), p("After")]);
    const rows = () => [...host.querySelectorAll("tr")];
    const was = rows();
    expect(was.length).toBe(12);
    editor.dispatch(editor.state.tr.insertText("x", startOf(editor, "r9") + 2));
    const kept = rows().map((tr, r) => tr === was[r]);
    expect(kept).toEqual(was.map((_, r) => r !== 9));
    expect(rows()[9]?.textContent).toBe("r9xb");
    // One wrapper, with the table only: what the row was measured in is gone.
    const wrapper = host.querySelector(`[${FRAME_ATTR}="table"]`);
    expect(wrapper?.children.length).toBe(1);
    // A paragraph above moves the units, not the rows.
    editor.dispatch(editor.state.tr.split(3));
    const pos = startOf(editor, "r10");
    editor.dispatch(editor.state.tr.insertText("y", pos));
    expect(rows().map((tr, r) => tr === was[r])).toEqual(was.map((_, r) => r !== 9 && r !== 10));
    expect(rows()[10]?.textContent).toBe("yr10b");
    editor.commands.undo();
    expect(rows()[10]?.textContent).toBe("r10b");
  });
});

describe("an element the view did not draw, in a long table", () => {
  it("goes with the next key in the table, wherever it is, as when it is drawn whole", () => {
    const rows = Array.from({ length: 12 }, (_, r) => row([cell(`r${r}`), cell("b")]));
    const attrs = { grid: [2000, 2000], layout: "fixed" };
    const { host, editor } = mount([p("Before"), { type: "table", attrs, content: rows }, p("")]);
    const stray = (parent: string) => {
      const element = document.createElement("div");
      element.textContent = "stray";
      host.querySelector(parent)?.append(element);
    };
    const row9 = host.querySelector("tr[data-foli-row='9']");
    const pos = startOf(editor, "r2");
    for (const at of ["tr[data-foli-row='5'] td", "tbody", "table", `[${FRAME_ATTR}="table"]`]) {
      stray(at);
      expect(host.textContent, at).toContain("stray");
      editor.dispatch(editor.state.tr.insertText("x", pos));
      expect(host.textContent, at).not.toContain("stray");
    }
    expect(host.querySelector("tr[data-foli-row='9']")).toBe(row9);
  });
});

describe("a composition in a cell, with a paragraph inserted before it", () => {
  it("loses no text when the blocks after the insertion move along", () => {
    const { host, editor, view } = mount();
    view.focus();
    const apples = startOf(editor, "Apples");
    editor.dispatch(
      editor.state.tr.setSelection(TextSelection.create(editor.state.doc, apples + 6)),
    );
    const composed = view.domFromPos(apples + 6).node as Text;
    host.dispatchEvent(new CompositionEvent("compositionstart"));
    // A paragraph inserted at the start of the "Fruit" cell (before every later block).
    const fruit = startOf(editor, "Fruit");
    const schema = editor.state.schema;
    const added = schema.nodes.paragraph?.create(null, schema.text("New")) as never;
    editor.dispatch(editor.state.tr.insert(fruit - 1, added));
    composed.data = "Applesé";
    document.getSelection()?.collapse(composed, 7);
    host.dispatchEvent(new CompositionEvent("compositionend"));
    for (const value of ["New", "Fruit", "Applesé", "10", "Pears", "Before", "After"])
      expect(startOf(editor, value), value).toBeGreaterThan(0);
  });
});

describe("a composition in a cell", () => {
  it("keeps the cell's element in place when another cell changes, and loses no text", () => {
    const { host, editor, view } = mount();
    view.focus();
    const apples = startOf(editor, "Apples");
    editor.dispatch(
      editor.state.tr.setSelection(TextSelection.create(editor.state.doc, apples + 6)),
    );
    const before = view.domFromPos(apples + 6).node as Text;
    const td = before.parentElement?.closest("td");
    host.dispatchEvent(new CompositionEvent("compositionstart"));
    // Another cell changes while the IME composes (a programmatic edit).
    const pears = startOf(editor, "Pears");
    editor.dispatch(editor.state.tr.insertText("!", pears + 5));
    expect(before.isConnected).toBe(true);
    expect(before.parentElement?.closest("td")).toBe(td);
    // The composed text, then the end of the composition.
    before.data = "Applesé";
    document.getSelection()?.collapse(before, 7);
    host.dispatchEvent(new CompositionEvent("compositionend"));
    expect(startOf(editor, "Applesé")).toBeGreaterThan(0);
    expect(startOf(editor, "Pears!")).toBeGreaterThan(0);
    expect(startOf(editor, "Fruit")).toBeGreaterThan(0);
  });
});

describe("copying and pasting cells", () => {
  const PLAIN: NodeJSON = {
    type: "table",
    attrs: { grid: [2000, 2000] },
    content: [row([cell("a1"), cell("b1")]), row([cell("a2"), cell("b2")])],
  };
  /** Copies the cells from the one holding `from` to the one holding `to`. */
  function copyCells(from: string, to: string) {
    const { host, editor } = mount([p("Before"), PLAIN, p("After")]);
    const cellBefore = (value: string) => startOf(editor, value) - 2;
    editor.dispatch(
      editor.state.tr.setSelection(
        CellSelection.create(editor.state.doc, cellBefore(from), cellBefore(to)),
      ),
    );
    const store = new Map<string, string>();
    const event = new Event("copy", { cancelable: true }) as ClipboardEvent;
    Object.defineProperty(event, "clipboardData", {
      value: { setData: (k: string, v: string) => store.set(k, v), getData: () => "" },
    });
    host.dispatchEvent(event);
    return { getData: (type: string) => store.get(type) ?? "" };
  }
  const tables = (editor: ReturnType<typeof createEditor>) => {
    const out: string[][][] = [];
    editor.state.doc.descendants((node) => {
      if (node.type.name !== "table") return true;
      const rows: string[][] = [];
      node.forEach((r) => {
        const cells: string[] = [];
        r.forEach((c) => {
          cells.push(c.textContent);
        });
        rows.push(cells);
      });
      out.push(rows);
      return false;
    });
    return out;
  };

  it("copies selected cells as a table: text with tabs, HTML and Foli JSON", () => {
    const data = copyCells("a1", "b2");
    expect(data.getData("text/plain")).toBe("a1\tb1\na2\tb2");
    const html = document.createElement("div");
    html.innerHTML = data.getData("text/html");
    expect(html.querySelectorAll("td")).toHaveLength(4);
    const json = JSON.parse(data.getData(FOLI_MIME));
    expect(json.open).toBe(false);
    expect(json.content.content[0].type).toBe("table");
  });

  it("pastes copied cells into a cell of another table, filling from there", () => {
    const data = copyCells("a1", "a2");
    const { editor, view } = mount([p("x"), PLAIN, p("y")]);
    editor.dispatch(
      editor.state.tr.setSelection(TextSelection.create(editor.state.doc, startOf(editor, "b1"))),
    );
    expect(view.paste(data)).toBe(true);
    expect(tables(editor)).toEqual([
      [
        ["a1", "a1"],
        ["a2", "a2"],
      ],
    ]);
  });

  it("pastes copied cells into text as a table, splitting the paragraph", () => {
    const data = copyCells("b1", "b2");
    const { editor, view } = mount([p("before after"), p("end")]);
    editor.dispatch(
      editor.state.tr.setSelection(
        TextSelection.create(editor.state.doc, startOf(editor, "before after") + 6),
      ),
    );
    expect(view.paste(data)).toBe(true);
    const blocks: string[] = [];
    editor.state.doc.forEach((node) => {
      blocks.push(node.type.name === "table" ? "table" : node.textContent);
    });
    expect(blocks).toEqual(["before", "table", " after", "end"]);
    expect(tables(editor)).toEqual([[["b1"], ["b2"]]]);
  });

  it("puts a paragraph after cells pasted into the document's last, empty paragraph", () => {
    const data = copyCells("a1", "a1");
    const { editor, view } = mount([p("x"), p()]);
    editor.dispatch(
      editor.state.tr.setSelection(
        TextSelection.create(editor.state.doc, startOf(editor, "x") + 3),
      ),
    );
    expect(view.paste(data)).toBe(true);
    const names: string[] = [];
    editor.state.doc.forEach((node) => {
      names.push(node.type.name);
    });
    expect(names).toEqual(["paragraph", "table", "paragraph"]);
    expect(() => parseDocument(editor.getDocument())).not.toThrow();
  });
});
